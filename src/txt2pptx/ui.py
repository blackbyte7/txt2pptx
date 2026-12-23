"""Gradio web interface."""

from __future__ import annotations

import json
import logging
import shutil
import tempfile
from collections.abc import Iterator
from contextlib import contextmanager
from pathlib import Path
from typing import Any

import gradio as gr
from pydantic import ValidationError

from txt2pptx import __version__
from txt2pptx.chains import GenerationError
from txt2pptx.config import ConfigurationError, Settings, get_settings
from txt2pptx.exporters import EXPORT_FORMATS
from txt2pptx.images import IMAGE_EXTENSIONS
from txt2pptx.loaders import ALLOWED_EXTENSIONS
from txt2pptx.pipeline import GenerationOptions, PresentationResult, PresentationService
from txt2pptx.schemas import describe_validation_error

logger = logging.getLogger(__name__)

STYLES = [
    "Professional",
    "Executive summary",
    "Educational",
    "Technical",
    "Sales pitch",
    "Creative",
    "Minimalist",
]
METHOD_OUTLINE = "Structured outline (recommended)"
METHOD_CODE = "Direct python-pptx code (experimental)"
MAX_OUTLINE_JSON_CHARS = 2_000_000
# Gradio keeps copies of uploads and downloads. Check hourly and delete those older than a day.
_CACHE_LIFETIME = (3600, 86_400)
_JOB_QUEUE = "decks"  # generating and rebuilding share one concurrency limit


def _result_markdown(result: PresentationResult) -> str:
    lines = [f"### ✅ {result.slide_count} slides · template `{result.template}`"]
    if result.export_errors:
        lines.append(
            "**Export problems:** " + "; ".join(f"{k}: {v}" for k, v in result.export_errors.items())
        )
    if result.warnings:
        lines.append("**Rendering notes**\n" + "\n".join(f"- {w}" for w in result.warnings))
    if result.analysis is not None:
        lines.append("#### Content analysis\n" + result.analysis.to_markdown())
    if result.review is not None:
        lines.append("#### AI review\n" + result.review.to_markdown())
    if result.usage is not None:
        lines.append(f"<small>Used {result.usage}</small>")
    return "\n\n".join(lines)


@contextmanager
def _downloads(result: PresentationResult) -> Iterator[list[str]]:
    """Copies of the generated files for Gradio to serve.

    Gradio only serves files from the temp directory without further configuration. Allowing the output
    directory instead would let every visitor download everything in it, including other users' decks.
    """
    with tempfile.TemporaryDirectory(prefix="txt2pptx-ui-") as tmp:
        yield [shutil.copy2(path, tmp) for path in result.all_files() if path.exists()]


def _parse_overrides(raw: str | None) -> dict[str, Any] | None:
    if not raw or not raw.strip():
        return None
    try:
        data = json.loads(raw)
    except json.JSONDecodeError as exc:
        raise gr.Error(f"Template customization is not valid JSON: {exc}") from exc
    if not isinstance(data, dict):
        raise gr.Error("Template customization must be a JSON object.")
    return data


@contextmanager
def _readable_errors(action: str) -> Iterator[None]:
    """Turn exceptions into messages for the user; unexpected ones are also logged."""
    try:
        yield
    except gr.Error:
        raise
    except ValidationError as exc:
        raise gr.Error(
            f"{action} failed: the outline is not valid.\n{describe_validation_error(exc)}"
        ) from exc
    except (GenerationError, ValueError, PermissionError, FileNotFoundError) as exc:
        raise gr.Error(str(exc)) from exc
    except Exception as exc:
        logger.exception("%s failed", action)
        raise gr.Error(f"{action} failed ({type(exc).__name__}). See the server log for details.") from exc


def create_app(service: PresentationService | None = None) -> gr.Blocks:
    service = service or PresentationService()
    settings = service.settings
    template_choices = [(f"{t.name} - {t.description}", t.name) for t in service.templates.list_templates()]
    default_template = (
        "professional" if "professional" in service.templates.names() else template_choices[0][1]
    )
    openai_label = "OpenAI-compatible server" if settings.openai_base_url else "OpenAI"
    provider_choices = [(openai_label, "openai"), ("Anthropic", "anthropic")]
    caps = service.exporter.capabilities()
    export_choices = [
        (label + ("" if caps[value] else " (unavailable)"), value)
        for label, value in (("PDF", "pdf"), ("Slide images (PNG)", "images"), ("HTML handout", "html"))
    ]
    methods = [METHOD_OUTLINE] + ([METHOD_CODE] if settings.enable_code_execution else [])

    def generate(
        upload: str | None,
        pasted: str,
        style: str,
        audience: str,
        template: str,
        provider: str,
        api_key: str,
        method: str,
        max_slides: float,
        exports: list[str],
        analyze: bool,
        ai_review: bool,
        use_rag: bool,
        overrides_raw: str,
        images: list[str] | None,
        progress: gr.Progress = gr.Progress(),  # noqa: B008 - Gradio injects progress via default
    ) -> Iterator[tuple[list[str], str, dict[str, Any] | None]]:
        if not upload and not (pasted or "").strip():
            raise gr.Error("Upload a document or paste some text first.")
        options = GenerationOptions(
            style=style,
            audience=audience or "General audience",
            template=template,
            template_overrides=_parse_overrides(overrides_raw),
            provider=provider,
            api_key=(api_key or "").strip() or None,
            method="code" if method == METHOD_CODE else "outline",
            max_slides=int(max_slides),
            export_formats=[f for f in exports if f in EXPORT_FORMATS],
            analyze=analyze,
            ai_review=ai_review,
            use_rag=use_rag,
            images=[Path(p) for p in images or []],
        )

        def report(fraction: float, message: str) -> None:
            progress(fraction, desc=message)

        with _readable_errors("Generation"):
            if upload:
                result = service.generate_from_file(upload, options, report)
            else:
                result = service.generate(pasted, options, report)

        for fmt, err in result.export_errors.items():
            gr.Warning(f"{fmt.upper()} export failed: {err}")
        outline = result.outline.model_dump(mode="json", exclude_none=True) if result.outline else None
        with _downloads(result) as files:
            yield files, _result_markdown(result), outline

    def rebuild(
        outline_json: str | None,
        template: str,
        exports: list[str],
        overrides_raw: str,
        images: list[str] | None,
    ) -> Iterator[tuple[list[str], str]]:
        if not outline_json or not outline_json.strip():
            raise gr.Error("Paste or generate an outline first.")
        if len(outline_json) > MAX_OUTLINE_JSON_CHARS:
            raise gr.Error(f"Outline JSON is too large (limit {MAX_OUTLINE_JSON_CHARS // 1_000_000} MB).")
        try:
            data = json.loads(outline_json)
        except json.JSONDecodeError as exc:
            raise gr.Error(f"The outline is not valid JSON: {exc}") from exc
        with _readable_errors("Building the deck"):
            result = service.build(
                data,
                template=template,
                template_overrides=_parse_overrides(overrides_raw),
                export_formats=[f for f in exports if f in EXPORT_FORMATS],
                images=[Path(p) for p in images or []],
            )
        with _downloads(result) as files:
            yield files, _result_markdown(result)

    code_mode = settings.enable_code_execution
    with gr.Blocks(title="txt2pptx", analytics_enabled=False, delete_cache=_CACHE_LIFETIME) as app:
        gr.Markdown(
            f"# txt2pptx <small>v{__version__}</small>\n"
            "Turn documents or notes into a polished PowerPoint deck. "
            "Upload a file (" + ", ".join(ALLOWED_EXTENSIONS) + ") or paste text."
        )
        with gr.Row(equal_height=False):
            with gr.Column(scale=5):
                with gr.Tab("Upload"):
                    upload = gr.File(label="Document", file_types=list(ALLOWED_EXTENSIONS), type="filepath")
                with gr.Tab("Paste text"):
                    pasted = gr.Textbox(
                        label="Content", lines=12, placeholder="Paste notes, an article, a report…"
                    )
                with gr.Row():
                    template = gr.Dropdown(template_choices, value=default_template, label="Visual template")
                    style = gr.Dropdown(STYLES, value="Professional", label="Tone", allow_custom_value=True)
                with gr.Row():
                    audience = gr.Textbox(label="Audience", value="General audience")
                    max_slides = gr.Slider(
                        3, settings.max_slides, value=min(12, settings.max_slides), step=1, label="Max slides"
                    )
                with gr.Row():
                    provider = gr.Dropdown(
                        provider_choices, value=settings.default_provider() or "openai", label="AI provider"
                    )
                    api_key = gr.Textbox(
                        label="API key (optional if configured on the server)", type="password", max_lines=1
                    )
                images = gr.File(
                    label="Images for the deck (optional, clear file names help the AI place them)",
                    file_count="multiple",
                    file_types=list(IMAGE_EXTENSIONS),
                    type="filepath",
                    height=120,
                )
                exports = gr.CheckboxGroup(export_choices, value=[], label="Also export as")
                with gr.Accordion("Advanced", open=False):
                    method = gr.Radio(
                        methods, value=METHOD_OUTLINE, label="Generation method", visible=code_mode
                    )
                    with gr.Row():
                        analyze = gr.Checkbox(True, label="Content analysis")
                        ai_review = gr.Checkbox(False, label="AI review (extra LLM call)")
                        use_rag = gr.Checkbox(
                            True, label="Code mode: use reference docs (OpenAI only)", visible=code_mode
                        )
                    overrides = gr.Code(
                        label='Template customization (JSON), e.g. {"colors": {"accent1": "#FF5500"}}',
                        language="json",
                        lines=5,
                    )
                go = gr.Button("Generate presentation", variant="primary", size="lg")
            with gr.Column(scale=4):
                files = gr.Files(label="Download", interactive=False)
                summary = gr.Markdown()
                with gr.Accordion("Outline (edit & rebuild without the AI)", open=False):
                    outline = gr.JSON(label="Outline")
                    outline_edit = gr.Code(label="Edit outline JSON", language="json", lines=14)
                    with gr.Row():
                        load_btn = gr.Button("Copy outline into editor")
                        rebuild_btn = gr.Button("Rebuild deck", variant="secondary")

        go.click(
            generate,
            inputs=[
                upload,
                pasted,
                style,
                audience,
                template,
                provider,
                api_key,
                method,
                max_slides,
                exports,
                analyze,
                ai_review,
                use_rag,
                overrides,
                images,
            ],
            outputs=[files, summary, outline],
            concurrency_limit=settings.max_concurrent_jobs,
            concurrency_id=_JOB_QUEUE,
            api_visibility="private",
        )
        load_btn.click(
            lambda o: json.dumps(o, indent=2, ensure_ascii=False) if o else "",
            inputs=outline,
            outputs=outline_edit,
            api_visibility="private",
        )
        rebuild_btn.click(
            rebuild,
            inputs=[outline_edit, template, exports, overrides, images],
            outputs=[files, summary],
            concurrency_limit=settings.max_concurrent_jobs,
            concurrency_id=_JOB_QUEUE,
            api_visibility="private",
        )
    return app


def launch(settings: Settings | None = None, *, host: str | None = None, port: int | None = None) -> None:
    settings = settings or get_settings()
    service = PresentationService(settings)
    host = host or settings.server_name
    auth = None
    if settings.ui_auth:
        user, _, password = settings.ui_auth.get_secret_value().partition(":")
        if not password:
            raise ConfigurationError("TXT2PPTX_UI_AUTH must look like 'user:password'")
        auth = (user, password)
    elif host not in {"127.0.0.1", "localhost", "::1"}:
        logger.warning("Web UI is exposed on %s without authentication (set TXT2PPTX_UI_AUTH).", host)
    app = create_app(service)
    system_fonts = ["ui-sans-serif", "system-ui", "sans-serif"]  # the theme's default loads Google Fonts
    app.launch(
        server_name=host,
        server_port=settings.server_port if port is None else port,
        auth=auth,
        max_file_size=f"{settings.max_upload_mb}mb",
        theme=gr.themes.Soft(font=system_fonts, font_mono=["ui-monospace", "Consolas", "monospace"]),
        show_error=True,
        footer_links=["gradio"],
    )
