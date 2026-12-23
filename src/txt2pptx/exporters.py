"""Export generated decks to PDF, PNG images and a simple HTML handout.

PDF conversion uses Microsoft PowerPoint (Windows, via COM) when available and LibreOffice (``soffice``)
everywhere else. Slide images are rendered from the PDF with pypdfium2 (no Poppler needed).
"""

from __future__ import annotations

import contextlib
import html
import logging
import os
import re
import shutil
import signal
import subprocess
import sys
import tempfile
import threading
import time
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any, Literal

from txt2pptx.loaders import chart_rows, iter_shapes

logger = logging.getLogger(__name__)

ExportFormat = Literal["pdf", "html", "images"]
EXPORT_FORMATS: tuple[ExportFormat, ...] = ("pdf", "html", "images")

_SOFFICE_CANDIDATES = (
    r"C:\Program Files\LibreOffice\program\soffice.exe",
    r"C:\Program Files (x86)\LibreOffice\program\soffice.exe",
    "/Applications/LibreOffice.app/Contents/MacOS/soffice",
)
_COM_LOCK = threading.Lock()


class ExportError(RuntimeError):
    pass


@dataclass
class ExportResult:
    files: dict[str, list[Path]] = field(default_factory=dict)
    errors: dict[str, str] = field(default_factory=dict)

    def all_files(self) -> list[Path]:
        return [p for paths in self.files.values() for p in paths]


def find_soffice() -> str | None:
    for name in ("soffice", "libreoffice"):
        found = shutil.which(name)
        if found:
            return found
    return next((c for c in _SOFFICE_CANDIDATES if Path(c).exists()), None)


def powerpoint_available() -> bool:
    if sys.platform != "win32":
        return False
    try:
        import win32com.client  # noqa: F401
    except ImportError:
        return False
    import winreg

    try:
        winreg.OpenKey(winreg.HKEY_CLASSES_ROOT, "PowerPoint.Application").Close()
        return True
    except OSError:
        return False


class PresentationExporter:
    def __init__(self, output_dir: Path, *, timeout: int = 180):
        self.output_dir = output_dir
        self.timeout = timeout
        self._soffice = find_soffice()
        self._powerpoint = powerpoint_available()

    @property
    def can_export_pdf(self) -> bool:
        return bool(self._soffice or self._powerpoint)

    def capabilities(self) -> dict[str, bool]:
        return {"pdf": self.can_export_pdf, "images": self.can_export_pdf, "html": True}

    def export(self, pptx_path: Path, formats: list[str] | tuple[str, ...]) -> ExportResult:
        result = ExportResult()
        if not pptx_path.is_file():
            raise FileNotFoundError(pptx_path)
        wanted = [f for f in EXPORT_FORMATS if f in set(formats)]
        unknown = set(formats) - set(EXPORT_FORMATS)
        for fmt in sorted(unknown):
            result.errors[fmt] = "unknown format"

        if "pdf" in wanted or "images" in wanted:
            self._export_pdf_based(pptx_path, wanted, result)
        if "html" in wanted:
            try:
                result.files["html"] = [self.to_html(pptx_path)]
            except Exception as exc:
                logger.warning("HTML export failed: %s", exc)
                result.errors["html"] = str(exc)
        return result

    def _export_pdf_based(self, pptx_path: Path, wanted: list[ExportFormat], result: ExportResult) -> None:
        # An intermediate PDF goes to a temp dir, so it can neither replace nor delete an exported one.
        with tempfile.TemporaryDirectory(prefix="txt2pptx-pdf-") as tmp:
            target_dir = self.output_dir if "pdf" in wanted else Path(tmp)
            try:
                pdf_path = self.to_pdf(pptx_path, target_dir / f"{pptx_path.stem}.pdf")
            except Exception as exc:
                logger.warning("PDF export failed: %s", exc)
                result.errors.update({fmt: str(exc) for fmt in wanted if fmt in ("pdf", "images")})
                return
            if "pdf" in wanted:
                result.files["pdf"] = [pdf_path]
            if "images" in wanted:
                try:
                    result.files["images"] = self.to_images(pdf_path, pptx_path.stem)
                except Exception as exc:
                    logger.warning("Image export failed: %s", exc)
                    result.errors["images"] = str(exc)

    # --------------------------------------------------------------------------------------- PDF --
    def to_pdf(self, pptx_path: Path, output: Path | None = None) -> Path:
        output = output or self.output_dir / f"{pptx_path.stem}.pdf"
        errors: list[str] = []
        if self._powerpoint:
            try:
                return self._pdf_via_powerpoint(pptx_path, output)
            except Exception as exc:
                errors.append(f"PowerPoint: {exc}")
        if self._soffice:
            try:
                return self._pdf_via_soffice(pptx_path, output)
            except Exception as exc:
                errors.append(f"LibreOffice: {exc}")
        if not errors:
            raise ExportError("PDF export needs LibreOffice (soffice) or Microsoft PowerPoint (Windows).")
        raise ExportError("; ".join(errors))

    def _pdf_via_soffice(self, pptx_path: Path, output: Path) -> Path:
        assert self._soffice
        with tempfile.TemporaryDirectory(prefix="txt2pptx-soffice-") as tmp:
            tmp_dir = Path(tmp)
            profile = (tmp_dir / "profile").as_uri()  # isolated profile => safe concurrent conversions
            cmd = [
                self._soffice,
                f"-env:UserInstallation={profile}",
                "--headless",
                "--norestore",
                "--convert-to",
                "pdf",
                "--outdir",
                str(tmp_dir),
                str(pptx_path.resolve()),
            ]
            returncode, stderr = _run_process_tree(cmd, self.timeout)
            produced = tmp_dir / f"{pptx_path.stem}.pdf"
            if returncode != 0 or not produced.exists():
                raise ExportError(f"soffice failed (exit {returncode}): {stderr.strip()[-500:]}")
            output.parent.mkdir(parents=True, exist_ok=True)
            shutil.move(str(produced), output)
        return output

    def _pdf_via_powerpoint(self, pptx_path: Path, output: Path) -> Path:
        import pythoncom
        import win32com.client

        pp_save_as_pdf = 32
        with _COM_LOCK:
            pythoncom.CoInitialize()
            app = deck = None
            try:
                app = win32com.client.Dispatch("PowerPoint.Application")
                deck = app.Presentations.Open(str(pptx_path.resolve()), ReadOnly=True, WithWindow=False)
                output.parent.mkdir(parents=True, exist_ok=True)
                deck.SaveAs(str(output.resolve()), pp_save_as_pdf)
            finally:
                if deck is not None:
                    deck.Close()
                # Only quit PowerPoint if we didn't interrupt the user's own open presentations.
                if app is not None and app.Presentations.Count == 0:
                    app.Quit()
                pythoncom.CoUninitialize()
        if not output.exists():
            raise ExportError("PowerPoint did not produce a PDF")
        return output

    # ------------------------------------------------------------------------------------ images --
    def to_images(self, pdf_path: Path, stem: str, *, dpi: int = 150) -> list[Path]:
        import pypdfium2 as pdfium

        image_dir = self.output_dir / f"{stem}_images"
        image_dir.mkdir(parents=True, exist_ok=True)
        paths: list[Path] = []
        pdf = pdfium.PdfDocument(str(pdf_path))
        try:
            for i in range(len(pdf)):
                page = pdf[i]
                image = page.render(scale=dpi / 72).to_pil()
                target = image_dir / f"slide_{i + 1:03d}.png"
                image.save(target, "PNG", optimize=True)
                paths.append(target)
                page.close()
        finally:
            pdf.close()
        if not paths:
            raise ExportError("PDF has no pages")
        return paths

    # -------------------------------------------------------------------------------------- HTML --
    def to_html(self, pptx_path: Path) -> Path:
        from pptx import Presentation
        from pptx.shapes.picture import Picture

        prs = Presentation(str(pptx_path))
        title = prs.core_properties.title or pptx_path.stem
        language = prs.core_properties.language or "en"
        out: list[str] = [
            "<!DOCTYPE html>",
            f'<html lang="{html.escape(language)}"><head><meta charset="utf-8">',
            '<meta name="viewport" content="width=device-width, initial-scale=1">',
            f"<title>{html.escape(title)}</title>",
            "<style>",
            "body{font-family:system-ui,-apple-system,Segoe UI,Roboto,sans-serif;max-width:960px;"
            "margin:2rem auto;padding:0 1rem;color:#1f2937;line-height:1.5}",
            "section{border:1px solid #e5e7eb;border-radius:12px;padding:1.25rem 1.5rem;margin:1.25rem 0}",
            "h1{font-size:1.8rem}h2{margin-top:0}.n{color:#6b7280;font-size:.85rem}",
            "table{border-collapse:collapse;margin:.75rem 0}",
            "td,th{border:1px solid #d1d5db;padding:.35rem .6rem}caption{text-align:left;font-weight:600}",
            "th{background:#f3f4f6}.notes{color:#4b5563;font-style:italic;border-top:1px dashed #d1d5db;"
            "margin-top:1rem;padding-top:.5rem}@media print{section{break-inside:avoid}}",
            "</style></head><body>",
            f"<h1>{html.escape(title)}</h1>",
        ]
        for number, slide in enumerate(prs.slides, start=1):
            title_shape = slide.shapes.title
            out.append(f'<section><div class="n">Slide {number}</div>')
            if title_shape is not None and title_shape.text.strip():
                out.append(f"<h2>{html.escape(title_shape.text)}</h2>")
            for shape in iter_shapes(slide.shapes):
                if shape == title_shape:
                    continue
                if shape.name == "Title" and title_shape is None and shape.has_text_frame:
                    out.append(f"<h2>{html.escape(shape.text_frame.text)}</h2>")
                    continue
                if getattr(shape, "has_table", False):
                    out.append(_html_table([[c.text for c in row.cells] for row in shape.table.rows]))
                elif getattr(shape, "has_chart", False):
                    chart = shape.chart
                    name = chart.chart_title.text_frame.text if chart.has_title else "Chart"
                    out.append(_html_table(chart_rows(chart), caption=name))
                elif isinstance(shape, Picture):
                    alt = shape._element.xpath(".//p:cNvPr")[0].get("descr", "")
                    out.append(f"<p><em>[Image: {html.escape(alt or shape.name)}]</em></p>")
                elif shape.has_text_frame and shape.text_frame.text.strip():
                    items = [p for p in shape.text_frame.paragraphs if p.text.strip()]
                    out.append("<ul>")
                    out += [
                        f'<li style="margin-left:{p.level * 1.25}rem">{html.escape(p.text)}</li>'
                        for p in items
                    ]
                    out.append("</ul>")
            notes_frame = slide.notes_slide.notes_text_frame if slide.has_notes_slide else None
            if notes_frame is not None:
                notes = notes_frame.text.strip()
                if notes:
                    out.append(f'<div class="notes">{html.escape(notes)}</div>')
            out.append("</section>")
        out.append("</body></html>")
        target = self.output_dir / f"{pptx_path.stem}.html"
        target.write_text("\n".join(out), encoding="utf-8")
        return target


def _html_table(rows: list[list[str]], caption: str = "") -> str:
    parts = ["<table>", f"<caption>{html.escape(caption)}</caption>" if caption else ""]
    for index, row in enumerate(rows):
        tag = "th" if index == 0 else "td"
        parts.append("<tr>" + "".join(f"<{tag}>{html.escape(cell)}</{tag}>" for cell in row) + "</tr>")
    return "".join([*parts, "</table>"])


def _run_process_tree(cmd: list[str], timeout: float) -> tuple[int, str]:
    """Run *cmd*; on timeout, stop it and everything it started.

    ``soffice`` is only a launcher. Killing it alone would leave ``soffice.bin`` running in the background.
    """
    options: dict[str, Any] = (
        {"creationflags": subprocess.CREATE_NO_WINDOW}
        if sys.platform == "win32"
        else {"start_new_session": True}
    )
    proc = subprocess.Popen(
        cmd,
        stdin=subprocess.DEVNULL,
        stdout=subprocess.DEVNULL,
        stderr=subprocess.PIPE,
        text=True,
        errors="replace",
        **options,
    )
    try:
        _, stderr = proc.communicate(timeout=timeout)
    except subprocess.TimeoutExpired as exc:
        if sys.platform == "win32":
            subprocess.run(["taskkill", "/F", "/T", "/PID", str(proc.pid)], capture_output=True, check=False)
        else:
            with contextlib.suppress(ProcessLookupError):
                os.killpg(proc.pid, signal.SIGKILL)
        proc.kill()
        proc.communicate()
        raise ExportError(f"{Path(cmd[0]).stem} timed out after {timeout:g}s") from exc
    return proc.returncode, stderr


# Names produced by PresentationService._new_output_path(): <slug>_<YYYYMMDD-HHMMSS>_<6 hex>
GENERATED_NAME = re.compile(r"^[\w-]+_\d{8}-\d{6}_[0-9a-f]{6}(?:\.(?:pptx|pdf|html)|_images)$", re.ASCII)
_SLIDE_IMAGE = re.compile(r"^slide_\d{3,}\.png$")


def cleanup_old_files(directory: Path, max_age_hours: float) -> int:
    """Delete files *txt2pptx generated* in *directory* that are older than *max_age_hours*.

    Only top-level entries whose names match :data:`GENERATED_NAME` are touched (decks, PDFs, HTML handouts
    and ``*_images`` folders containing nothing but ``slide_NNN.png``). Anything else - including files a user
    keeps in the same folder - is never deleted, so pointing the output directory at e.g. ``~/Documents`` is
    safe. ``max_age_hours <= 0`` disables cleanup. Returns the number of files removed.
    """
    if max_age_hours <= 0 or not directory.is_dir():
        return 0
    cutoff = time.time() - max_age_hours * 3600
    removed = 0
    for entry in directory.iterdir():
        if not GENERATED_NAME.match(entry.name) or entry.is_symlink():
            continue
        try:
            if entry.is_file() and entry.stat().st_mtime < cutoff:
                entry.unlink()
                removed += 1
            elif entry.is_dir() and entry.name.endswith("_images"):
                children = list(entry.iterdir())
                if not all(
                    c.is_file() and not c.is_symlink() and _SLIDE_IMAGE.match(c.name) for c in children
                ):
                    continue  # someone put other things in there: leave the whole folder alone
                if all(c.stat().st_mtime < cutoff for c in children):
                    for child in children:
                        child.unlink()
                        removed += 1
                    entry.rmdir()
        except OSError as exc:
            logger.debug("Cleanup skipped %s: %s", entry, exc)
    if removed:
        logger.info("Removed %d export file(s) older than %.0fh from %s", removed, max_age_hours, directory)
    return removed
