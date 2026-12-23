import sys
import time

import pytest

from tests.helpers import write_text_pdf
from txt2pptx import exporters
from txt2pptx.analyzers import ContentAnalyzer
from txt2pptx.exporters import PresentationExporter
from txt2pptx.schemas import PresentationOutline


def test_analyzer_clean_outline(sample_outline):
    report = ContentAnalyzer().analyze(PresentationOutline.model_validate(sample_outline))
    assert report.warnings == []
    assert report.to_markdown() == "No issues found." or report.suggestions


def test_analyzer_flags_problems():
    outline = PresentationOutline.model_validate(
        {
            "slides": [
                {"title": "A very long title that goes on and on and on forever and ever", "content_elements": []},
                {
                    "title": "Dense",
                    "content_elements": [
                        {"element_type": "text", "bullet_points": [f"point {i}" for i in range(9)]},
                        {"element_type": "text", "bullet_points": ["word " * 30]},
                        {"element_type": "chart", "chart_type": "pie", "categories": list("abcdefgh"),
                         "series": [{"name": "s", "values": [1, 2]}]},
                        {"element_type": "table", "headers": ["h"], "rows": [[i] for i in range(12)]},
                    ],
                },
                {"title": "Dense", "content_elements": []},
                {"title": "End", "content_elements": []},
            ]
        }
    )  # fmt: skip
    report = ContentAnalyzer().analyze(outline)
    text = report.to_markdown()
    assert "start with a title slide" in text
    assert "end with a closing" in text
    assert "9 bullets" in text or "10 bullets" in text
    assert "4 content elements" in text
    assert "pie slices" in text
    assert "2 values for 8 categories" in text
    assert "12 rows" in text
    assert "same title as slide 2" in text
    assert "title has" in text


@pytest.fixture
def no_pdf_tools(monkeypatch):
    monkeypatch.setattr(exporters, "find_soffice", lambda: None)
    monkeypatch.setattr(exporters, "powerpoint_available", lambda: False)


def test_export_without_pdf_tools_reports_errors(no_pdf_tools, service, sample_outline):
    deck = service.build(sample_outline).pptx_path
    exporter = PresentationExporter(service.output_dir)
    assert exporter.capabilities() == {"pdf": False, "images": False, "html": True}
    result = exporter.export(deck, ["pdf", "images", "html", "gif"])
    assert set(result.errors) == {"pdf", "images", "gif"}
    assert "LibreOffice" in result.errors["pdf"]
    assert result.files["html"][0].exists()


def test_images_rendered_from_pdf_without_poppler(tmp_path):
    pdf = write_text_pdf(tmp_path / "deck.pdf", ["Slide one"])
    paths = PresentationExporter(tmp_path).to_images(pdf, "deck")
    assert [p.name for p in paths] == ["slide_001.png"]
    from PIL import Image

    with Image.open(paths[0]) as img:
        assert img.width > 1000


def test_html_export_escapes_and_includes_notes(service):
    deck = service.build(
        {"slides": [{"title": "<script>x</script>", "speaker_notes": "say <b>hi</b>",
                     "content_elements": [{"element_type": "text", "bullet_points": ["a & b"]}]}]}
    ).pptx_path  # fmt: skip
    html = PresentationExporter(service.output_dir).to_html(deck).read_text(encoding="utf-8")
    assert "<script>x</script>" not in html
    assert "&lt;script&gt;" in html
    assert "a &amp; b" in html
    assert 'class="notes"' in html


def test_html_export_contains_chart_data_images_and_language(service, tmp_path):
    from PIL import Image

    photo = tmp_path / "p.png"
    Image.new("RGB", (10, 10)).save(photo)
    deck = service.build(
        {
            "metadata": {"title": "Zahlen", "language": "de"},
            "slides": [
                {
                    "title": "Umsatz",
                    "content_elements": [
                        {"element_type": "chart", "title": "Mio. EUR", "categories": ["2025", "2026"],
                         "series": [{"name": "DACH", "values": [1.5, None]}]},
                        {"element_type": "image", "source": "p.png", "alt_text": "Team <Berlin>"},
                    ],
                }
            ],
        },
        images=[photo],
    ).pptx_path  # fmt: skip
    html = PresentationExporter(service.output_dir).to_html(deck).read_text(encoding="utf-8")
    assert '<html lang="de">' in html
    assert "<caption>Mio. EUR</caption>" in html and "<th>DACH</th>" in html and "<td>1.5</td>" in html
    assert "Team &lt;Berlin&gt;" in html


@pytest.fixture
def fake_pdf(monkeypatch, service):
    """PDF conversion without LibreOffice."""

    def convert(self, pptx_path, output):
        return write_text_pdf(output, ["Slide"])

    monkeypatch.setattr(service.exporter, "_soffice", "soffice")
    monkeypatch.setattr(PresentationExporter, "_pdf_via_soffice", convert)


def test_image_export_keeps_an_earlier_pdf(service, sample_outline, fake_pdf):
    """Regression: exporting images afterwards deleted the PDF exported before."""
    deck = service.build(sample_outline, export_formats=["pdf"])
    pdf = deck.exports["pdf"][0]
    result = service.export(deck.pptx_path, ["images"])
    assert pdf.exists() and "pdf" not in result.exports
    assert [p.name for p in result.exports["images"]] == ["slide_001.png"]


def test_images_only_leave_no_pdf_behind(service, sample_outline, fake_pdf):
    service.build(sample_outline, export_formats=["images"])
    assert not list(service.output_dir.glob("*.pdf"))


def test_timeout_stops_child_processes(tmp_path):
    """Regression: only the launcher was killed and LibreOffice itself kept running."""
    beat = tmp_path / "beat"
    child = (
        "import pathlib, time\n"
        f"while True: pathlib.Path({str(beat)!r}).write_text(str(time.time())); time.sleep(0.05)"
    )
    parent = f"import subprocess, sys; subprocess.run([sys.executable, '-c', {child!r}])"
    with pytest.raises(exporters.ExportError, match="timed out"):
        exporters._run_process_tree([sys.executable, "-c", parent], timeout=3)
    assert beat.exists()
    time.sleep(0.3)
    last = beat.read_text()
    time.sleep(0.4)
    assert beat.read_text() == last


def test_failing_converter_reports_its_message():
    code, stderr = exporters._run_process_tree(
        [sys.executable, "-c", "import sys; sys.exit('no such filter')"], timeout=30
    )
    assert code == 1 and "no such filter" in stderr
