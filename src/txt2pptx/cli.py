"""Command-line interface: ``txt2pptx {ui,mcp,generate,build,export,templates,schema}``.

Exit codes: 0 success, 1 failure, 2 wrong usage or configuration, 3 deck created but an export failed.
Results go to stdout, everything else (progress, notes, errors) to stderr.
"""

from __future__ import annotations

import argparse
import io
import json
import logging
import shutil
import sys
from collections.abc import Sequence
from pathlib import Path
from typing import Any

from pydantic import ValidationError

from txt2pptx import __version__
from txt2pptx.config import ConfigurationError, Settings, get_settings
from txt2pptx.images import IMAGE_EXTENSIONS
from txt2pptx.loaders import ALLOWED_EXTENSIONS, decode_text
from txt2pptx.logging_config import setup_logging
from txt2pptx.schemas import PresentationOutline, describe_validation_error

logger = logging.getLogger(__name__)

EXIT_FAILURE, EXIT_USAGE, EXIT_EXPORT_FAILED = 1, 2, 3
_FORMATS = ("pdf", "html", "images")


class UsageError(ValueError):
    pass


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(prog="txt2pptx", description="Turn text into PowerPoint decks.")
    parser.add_argument("--version", action="version", version=f"%(prog)s {__version__}")
    sub = parser.add_subparsers(dest="command", required=True)

    ui = sub.add_parser("ui", help="Start the web UI.")
    ui.add_argument("--host")
    ui.add_argument("--port", type=int)

    mcp = sub.add_parser("mcp", help="Start the MCP server.")
    mcp.add_argument("--transport", choices=["stdio", "streamable-http"], default="stdio")
    mcp.add_argument("--host")
    mcp.add_argument("--port", type=int)

    output = argparse.ArgumentParser(add_help=False)
    output.add_argument("--json", action="store_true", help="Print the result as JSON.")
    output.add_argument("-v", "--verbose", action="store_true", help="Show log messages and tracebacks.")

    render = argparse.ArgumentParser(add_help=False, parents=[output])
    render.add_argument("-t", "--template", default="professional", help="Visual template (see `templates`).")
    render.add_argument(
        "--customize",
        metavar="JSON",
        help='Template changes as JSON or a .json file, e.g. \'{"colors": {"accent1": "#FF5500"}}\'.',
    )
    render.add_argument(
        "-i",
        "--images",
        action="append",
        type=Path,
        default=[],
        metavar="PATH",
        help="Image file or folder the deck may use (repeatable).",
    )
    render.add_argument("-e", "--export", action="append", choices=_FORMATS, default=[], help="Extra format.")
    render.add_argument(
        "-o",
        "--output",
        type=Path,
        metavar="FILE",
        help="Save the deck as FILE, with exports next to it (default: a new file in the exports folder).",
    )
    render.add_argument("-n", "--name", help="Base file name in the exports folder.")

    gen = sub.add_parser("generate", parents=[render], help="Generate a deck from a document with an LLM.")
    gen.add_argument("input", help=f"Input file ({' '.join(ALLOWED_EXTENSIONS)}) or '-' for stdin.")
    gen.add_argument("-s", "--style", default="Professional")
    gen.add_argument("-a", "--audience", default="General audience")
    gen.add_argument("-p", "--provider", choices=["openai", "anthropic"])
    gen.add_argument("-m", "--model", help="Override the model name.")
    gen.add_argument("--max-slides", type=int, default=12)
    gen.add_argument("--review", action="store_true", help="Add an AI quality review.")
    gen.add_argument("--save-outline", type=Path, help="Also write the generated outline JSON here.")
    gen.add_argument("--no-rag", action="store_true", help=argparse.SUPPRESS)  # no effect, for old scripts

    build = sub.add_parser("build", parents=[render], help="Render an outline JSON file (no LLM).")
    build.add_argument("outline", help="Outline file or '-' for stdin. See `txt2pptx schema`.")

    export = sub.add_parser("export", parents=[output], help="Convert a .pptx to other formats.")
    export.add_argument("deck", type=Path)
    export.add_argument("-e", "--export", action="append", choices=_FORMATS, required=True, help="Format.")

    sub.add_parser("templates", parents=[output], help="List available templates.")
    sub.add_parser("schema", help="Print the JSON schema of outlines.")
    return parser


# --------------------------------------------------------------------------------------------- input --
def _read_input(name: str) -> str:
    """Read a file or stdin. Windows shells write UTF-16 or a BOM, so the encoding is detected."""
    raw = sys.stdin.buffer.read() if name == "-" else Path(name).read_bytes()
    return decode_text(raw)


def _parse_json(text: str, source: str) -> Any:
    try:
        return json.loads(text)
    except json.JSONDecodeError as exc:
        raise UsageError(f"{source} is not valid JSON: {exc}") from exc


def _overrides(value: str | None) -> dict[str, Any] | None:
    if not value:
        return None
    inline = value.lstrip().startswith("{")
    data = _parse_json(value if inline else _read_input(value), "--customize" if inline else value)
    if not isinstance(data, dict):
        raise UsageError("--customize must be a JSON object")
    return data


def _image_files(paths: Sequence[Path]) -> list[Path]:
    files: list[Path] = []
    for path in paths:
        if path.is_dir():
            files += sorted(p for p in path.iterdir() if p.suffix.lower() in IMAGE_EXTENSIONS and p.is_file())
        elif path.is_file():
            files.append(path)
        else:
            raise FileNotFoundError(f"Image not found: {path}")
    return files


# -------------------------------------------------------------------------------------------- output --
def _move_to(result: Any, target: Path) -> None:
    """Move a finished deck and its exports from the exports folder to where the user wants them."""
    if target.suffix.lower() != ".pptx":
        target = target.with_name(f"{target.name}.pptx")
    target = target.resolve()
    target.parent.mkdir(parents=True, exist_ok=True)

    def move(source: Path, destination: Path) -> Path:
        try:
            return Path(shutil.move(source, destination))
        except OSError as exc:  # typically because the old version is open in PowerPoint
            raise OSError(
                f"Could not write {destination} ({exc.strerror or exc}). It is at {source}"
            ) from exc

    result.pptx_path = move(result.pptx_path, target)
    for fmt, files in result.exports.items():
        if fmt == "images":
            folder = target.with_name(f"{target.stem}_images")
            folder.mkdir(exist_ok=True)
            result.exports[fmt] = [move(f, folder / f.name) for f in files]
            files[0].parent.rmdir()
        else:
            result.exports[fmt] = [move(f, target.with_suffix(f.suffix)) for f in files]


def _print_result(result: Any, as_json: bool) -> int:
    if as_json:
        # ASCII-only JSON survives every console code page.
        print(json.dumps(result.model_dump(mode="json", exclude={"outline"}), indent=2))
    else:
        template = f", template {result.template}" if result.template else ""
        verb = "Exported" if result.method == "export" else "Created"
        print(f"{verb} {result.pptx_path} ({result.slide_count} slides{template})")
        for fmt, paths in result.exports.items():
            print(f"  {fmt}: {paths[0] if len(paths) == 1 else f'{len(paths)} files in {paths[0].parent}'}")
        if result.usage:
            print(f"  used {result.usage}")
        if result.analysis and (result.analysis.warnings or result.analysis.suggestions):
            print("\nContent analysis\n" + result.analysis.to_markdown())
        if result.review:
            print("\nAI review\n" + result.review.to_markdown())
    for warning in result.warnings:
        print(f"note: {warning}", file=sys.stderr)
    for fmt, err in result.export_errors.items():
        print(f"error: {fmt} export failed: {err}", file=sys.stderr)
    return EXIT_EXPORT_FAILED if result.export_errors else 0


def _progress(fraction: float, message: str) -> None:
    print(f"[{fraction:4.0%}] {message}", file=sys.stderr, flush=True)


# ------------------------------------------------------------------------------------------ commands --
def _run_ui(args: argparse.Namespace, settings: Settings) -> int:
    try:
        from txt2pptx.ui import launch
    except ImportError as exc:
        print(f"The web UI needs the 'ui' extra ({exc}): pip install 'txt2pptx[ui]'", file=sys.stderr)
        return EXIT_USAGE
    setup_logging(settings.log_level, settings.log_path)
    launch(settings, host=args.host, port=args.port)
    return 0


def _run_command(args: argparse.Namespace, settings: Settings) -> int:
    from txt2pptx.pipeline import GenerationOptions, PresentationService

    setup_logging(settings.log_level, settings.log_path, console_level=None if args.verbose else "ERROR")
    service = PresentationService(settings)

    if args.command == "templates":
        infos = service.templates.list_templates()
        if args.json:
            print(json.dumps([info.model_dump() for info in infos], indent=2))
        else:
            for info in infos:
                print(f"{info.name:<14} {info.aspect_ratio:<5} {info.description}")
        return 0
    if args.command == "export":
        if args.deck.suffix.lower() != ".pptx" or not args.deck.is_file():
            raise UsageError(f"{args.deck} is not an existing .pptx file")
        return _print_result(service.export_local_file(args.deck, args.export), args.json)

    images = _image_files(args.images)
    overrides = _overrides(args.customize)
    if args.command == "build":
        result = service.build(
            _parse_json(_read_input(args.outline), args.outline),
            template=args.template,
            template_overrides=overrides,
            export_formats=args.export,
            output_name=args.name,
            images=images,
        )
    else:
        options = GenerationOptions(
            style=args.style,
            audience=args.audience,
            template=args.template,
            template_overrides=overrides,
            provider=args.provider,
            model=args.model,
            max_slides=args.max_slides,
            export_formats=args.export,
            ai_review=args.review,
            output_name=args.name,
            images=images,
        )
        report = _progress if args.verbose or sys.stderr.isatty() else (lambda _fraction, _message: None)
        if args.input == "-":
            result = service.generate(_read_input("-"), options, report)
        else:
            result = service.generate_from_file(args.input, options, report)
        if args.save_outline and result.outline:
            outline = result.outline.model_dump_json(indent=2, exclude_none=True)
            args.save_outline.write_text(outline, encoding="utf-8")
    if args.output:
        _move_to(result, args.output)
    return _print_result(result, args.json)


def main(argv: Sequence[str] | None = None) -> int:
    # Redirected output uses the ANSI code page on Windows, which cannot represent every title.
    for stream in (sys.stdout, sys.stderr):
        if isinstance(stream, io.TextIOWrapper):
            stream.reconfigure(errors="backslashreplace")
    args = build_parser().parse_args(argv)

    if args.command == "schema":
        print(json.dumps(PresentationOutline.model_json_schema(), indent=2))
        return 0
    if args.command == "mcp":
        forwarded = ["--transport", args.transport]
        forwarded += ["--host", args.host] if args.host else []
        forwarded += ["--port", str(args.port)] if args.port is not None else []
        return mcp_main(forwarded)

    try:
        settings = get_settings()
        return _run_ui(args, settings) if args.command == "ui" else _run_command(args, settings)
    except KeyboardInterrupt:
        return 130
    except (ConfigurationError, UsageError) as exc:
        print(f"error: {exc}", file=sys.stderr)
        return EXIT_USAGE
    except ValidationError as exc:
        print(f"error: the outline is not valid\n{describe_validation_error(exc)}", file=sys.stderr)
    except Exception as exc:
        logger.info("Command failed", exc_info=True)  # shown with --verbose, otherwise only in the log file
        print(f"error: {exc or type(exc).__name__}", file=sys.stderr)
    return EXIT_FAILURE


def mcp_main(argv: Sequence[str] | None = None) -> int:
    """Entry point of ``txt2pptx-mcp``."""
    try:
        from txt2pptx.mcp_server import main as serve
    except ImportError as exc:
        print(f"The MCP server needs the 'mcp' extra ({exc}): pip install 'txt2pptx[mcp]'", file=sys.stderr)
        return EXIT_USAGE
    try:
        serve(list(argv) if argv is not None else None)
    except KeyboardInterrupt:
        return 130
    except ConfigurationError as exc:
        print(f"error: {exc}", file=sys.stderr)
        return EXIT_USAGE
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
