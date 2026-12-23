import os
import time

import pytest
from langchain_core.messages import AIMessage
from pptx import Presentation

from txt2pptx import pipeline as pipeline_module
from txt2pptx.chains import GenerationError, generate_code, generate_outline, review_code
from txt2pptx.draft import DraftOutline
from txt2pptx.exporters import cleanup_old_files
from txt2pptx.pipeline import (
    CodeExecutionDisabledError,
    GenerationOptions,
    PresentationResult,
    PresentationService,
    slugify,
)
from txt2pptx.schemas import CodeSafetyReview, GeneratedCode, PresentationOutline, QualityReview

REVIEW = {
    "overall_score": 88,
    "strengths": ["clear"],
    "areas_for_improvement": ["shorten slide 2"],
    "clarity_flow_feedback": "Good flow.",
    "engagement_feedback": "",
    "visual_suggestions": ["Add a photo"],
    "timing_feedback": "About 10 minutes.",
}
SAFE_VERDICT = CodeSafetyReview(is_safe=True, warnings=[], assessment="fine")


@pytest.fixture
def patch_llm(monkeypatch):
    def _patch(fake):
        monkeypatch.setattr(pipeline_module, "create_chat_model", lambda *a, **k: fake)
        return fake

    return _patch


# ------------------------------------------------------------------------------------------ chains --


def test_generate_outline_prompt_and_result(fake_llm_factory, draft):
    llm = fake_llm_factory({DraftOutline: draft})
    result = generate_outline(llm, "Some source text", style="Technical", audience="Engineers", max_slides=8)
    assert isinstance(result, PresentationOutline)
    assert [s.title for s in result.slides] == [s.title for s in draft.slides]
    prompt = llm.prompts[0]
    assert "Some source text" in prompt and "Technical" in prompt and "Engineers" in prompt
    assert "4-8 slides" in prompt
    assert llm.methods == ["json_schema"]


def test_generate_outline_accepts_dict(fake_llm_factory, draft):
    llm = fake_llm_factory({DraftOutline: draft.model_dump()})
    assert isinstance(generate_outline(llm, "x"), PresentationOutline)


def test_function_calling_mode_asks_for_the_call(fake_llm_factory, draft):
    """Current Claude models reject forced tool calls, so without this sentence they may just answer in text."""
    llm = fake_llm_factory({DraftOutline: draft})
    generate_outline(llm, "x", method="function_calling")
    assert llm.methods == ["function_calling"]
    assert "calling the `DraftOutline` tool" in llm.prompts[0]


def test_malformed_answer_is_requested_once_more(fake_llm_factory, draft):
    llm = fake_llm_factory({DraftOutline: [AIMessage("not json"), draft]})
    assert generate_outline(llm, "x").slides
    assert len(llm.prompts) == 2
    llm = fake_llm_factory({DraftOutline: [AIMessage("no"), {"title": "t"}, draft]})
    with pytest.raises(GenerationError, match="no valid DraftOutline"):
        generate_outline(llm, "x")
    assert len(llm.prompts) == 2


@pytest.mark.parametrize(
    ("message", "expected"),
    [
        (AIMessage("{", response_metadata={"stop_reason": "max_tokens"}), "LLM_MAX_TOKENS"),
        (AIMessage("{", response_metadata={"finish_reason": "length"}), "LLM_MAX_TOKENS"),
        (
            AIMessage("{", response_metadata={"incomplete_details": {"reason": "max_output_tokens"}}),
            "LLM_MAX_TOKENS",
        ),
        (AIMessage("", response_metadata={"stop_reason": "refusal"}), "declined"),
        (AIMessage([{"type": "refusal", "refusal": "no"}]), "declined"),
    ],
)
def test_truncated_and_refused_answers_are_not_repeated(fake_llm_factory, message, expected):
    llm = fake_llm_factory({DraftOutline: message})
    with pytest.raises(GenerationError, match=expected):
        generate_outline(llm, "x")
    assert len(llm.prompts) == 1


def test_available_images_are_offered_and_checked(fake_llm_factory, draft):
    draft.slides[2].elements[1].source = "map.png"
    llm = fake_llm_factory({DraftOutline: draft})
    outline = generate_outline(llm, "x", images=["map.png", "team.jpg"])
    assert "- map.png\n- team.jpg" in llm.prompts[0]
    assert outline.slides[2].content_elements[1].element_type == "image"
    # An invented file name becomes a placeholder instead of a broken slide.
    outline = generate_outline(fake_llm_factory({DraftOutline: draft}), "x", images=["team.jpg"])
    assert outline.slides[2].content_elements[1].element_type == "image_placeholder"


def test_review_code_fails_closed(fake_llm_factory):
    verdict = review_code(fake_llm_factory({CodeSafetyReview: RuntimeError("boom")}), "x=1")
    assert verdict.is_safe is False
    assert "boom" in verdict.warnings[0]


def test_retriever_context_is_injected_without_leaking_the_document(fake_llm_factory):
    from langchain_core.documents import Document
    from langchain_core.runnables import RunnableLambda

    queries = []

    def search(query):
        queries.append(query)
        return [Document(page_content="use add_chart for charts")]

    llm = fake_llm_factory({GeneratedCode: GeneratedCode(python_code="x=1")})
    generate_code(llm, "secret text", style="s", template_data={}, retriever=RunnableLambda(search))
    assert "use add_chart for charts" in llm.prompts[0]
    assert "secret" not in queries[0]  # queries go to the embedding provider


# ---------------------------------------------------------------------------------------- service --


def test_build_creates_file_with_analysis_and_html(service, sample_outline):
    result = service.build(
        sample_outline, template="minimal", export_formats=["html"], output_name="My Deck!"
    )
    assert result.pptx_path.is_file()
    assert result.pptx_path.parent == service.output_dir.resolve()
    assert result.pptx_path.name.startswith("my-deck_")
    assert result.slide_count == 5
    assert result.analysis is not None
    html = result.exports["html"][0].read_text(encoding="utf-8")
    assert "Q1 sales by region" in html and "<table>" in html
    assert len(Presentation(str(result.pptx_path)).slides) == 5


def test_build_names_are_unique(service, sample_outline):
    a = service.build(sample_outline).pptx_path
    b = service.build(sample_outline).pptx_path
    assert a != b


def test_build_rejects_bad_outline(service):
    with pytest.raises(ValueError):
        service.build({"slides": []})


def test_generate_end_to_end(service, patch_llm, fake_llm_factory, draft):
    review = QualityReview.model_validate(REVIEW)
    patch_llm(fake_llm_factory({DraftOutline: draft, QualityReview: review}))
    steps = []
    result = service.generate(
        "Text " * 50,
        GenerationOptions(template="dark", ai_review=True, provider="openai"),
        progress=lambda f, m: steps.append((f, m)),
    )
    assert result.review.overall_score == 88
    assert "Add a photo" in result.review.to_markdown() and "10 minutes" in result.review.to_markdown()
    assert result.template == "dark"
    assert steps[-1] == (1.0, "Done")
    assert [f for f, _ in steps] == sorted(f for f, _ in steps)


def test_generate_truncates_long_input(service, patch_llm, fake_llm_factory, draft):
    service.settings.max_input_chars = 2000
    llm = patch_llm(fake_llm_factory({DraftOutline: draft}))
    result = service.generate("y" * 5000, GenerationOptions(provider="openai"))
    assert any("truncated" in w for w in result.warnings)
    assert "y" * 2001 not in llm.prompts[0]


def test_generate_empty_content(service):
    with pytest.raises(ValueError, match="empty"):
        service.generate("   ")


def test_bad_template_fails_before_the_llm_is_paid(service, patch_llm, fake_llm_factory, draft):
    llm = patch_llm(fake_llm_factory({DraftOutline: draft}))
    with pytest.raises(ValueError, match="Unknown template"):
        service.generate("text", GenerationOptions(provider="openai", template="nope"))
    with pytest.raises(ValueError, match="Invalid template customization"):
        service.generate(
            "text", GenerationOptions(provider="openai", template_overrides={"colors": {"text": "red"}})
        )
    assert llm.prompts == []


def test_failed_review_does_not_lose_the_deck(service, patch_llm, fake_llm_factory, draft):
    patch_llm(fake_llm_factory({DraftOutline: draft, QualityReview: RuntimeError("busy")}))
    result = service.generate("text", GenerationOptions(provider="openai", ai_review=True))
    assert result.pptx_path.exists() and result.review is None
    assert any("AI review skipped" in w for w in result.warnings)


def test_generate_from_file(service, patch_llm, fake_llm_factory, draft, tmp_path):
    patch_llm(fake_llm_factory({DraftOutline: draft}))
    src = tmp_path / "Quarterly Notes.md"
    src.write_text("# Notes\nRevenue up", encoding="utf-8")
    result = service.generate_from_file(src, GenerationOptions(provider="anthropic"))
    assert result.pptx_path.name.startswith("quarterly-notes_")


def test_code_method_disabled_by_default(service, patch_llm, fake_llm_factory):
    patch_llm(fake_llm_factory({}))
    with pytest.raises(CodeExecutionDisabledError):
        service.generate("content", GenerationOptions(method="code", provider="openai"))


def test_code_method_when_enabled(service, patch_llm, fake_llm_factory):
    service.settings.enable_code_execution = True
    code = (
        "from pptx import Presentation\nprs = Presentation()\n"
        "s = prs.slides.add_slide(prs.slide_layouts[1])\ns.shapes.title.text = 'Generated'\nprs.save('x.pptx')"
    )
    patch_llm(
        fake_llm_factory({GeneratedCode: GeneratedCode(python_code=code), CodeSafetyReview: SAFE_VERDICT})
    )
    result = service.generate("content", GenerationOptions(method="code", provider="openai"))
    assert result.method == "code" and result.slide_count == 1


def test_code_method_rejected_by_reviewer(service, patch_llm, fake_llm_factory):
    service.settings.enable_code_execution = True
    patch_llm(
        fake_llm_factory(
            {
                GeneratedCode: GeneratedCode(python_code="x=1"),
                CodeSafetyReview: CodeSafetyReview(is_safe=False, warnings=["sketchy"], assessment=""),
            }
        )
    )
    with pytest.raises(PermissionError, match="sketchy"):
        service.generate("content", GenerationOptions(method="code", provider="openai"))


def test_resolve_output_file_blocks_traversal(service, sample_outline, tmp_path):
    secret = tmp_path / "secret.txt"
    secret.write_text("x")
    with pytest.raises(FileNotFoundError):
        service.resolve_output_file("../secret.txt")
    with pytest.raises(FileNotFoundError):
        service.resolve_output_file(secret)
    built = service.build(sample_outline).pptx_path
    assert service.resolve_output_file(built.name) == built
    assert service.resolve_output_file(built) == built
    # The output directory may be shared with the user's own files.
    own = service.output_dir / "salaries.pptx"
    own.write_bytes(built.read_bytes())
    nested = service.output_dir / "private" / built.name
    nested.parent.mkdir()
    nested.write_bytes(built.read_bytes())
    for foreign in (own, own.name, nested, f"private/{built.name}"):
        with pytest.raises(FileNotFoundError):
            service.resolve_output_file(foreign)


def test_export_existing_deck(service, sample_outline):
    built = service.build(sample_outline)
    result = service.export(built.pptx_path.name, ["html"])
    assert result.exports["html"][0].exists()
    assert result.slide_count == 5


def test_rag_skipped_without_openai_key(service, tmp_path):
    from tests.helpers import write_text_pdf

    service.settings.docs_path = write_text_pdf(tmp_path / "docs.pdf", ["python-pptx docs"])
    assert service._retriever(GenerationOptions(provider="anthropic", api_key="ak")) is None


def test_slugify():
    assert slugify("Ünïcode Déck: 2026/Q1!") == "unicode-deck-2026q1"
    assert slugify("!!!") == "presentation"


def _age(path, hours):
    past = time.time() - hours * 3600
    os.utime(path, (past, past))


def test_cleanup_only_deletes_generated_files(tmp_path):
    """Regression: the output dir may be shared with user files (e.g. ~/Documents) - never delete those."""
    gen = "q1-review_20261101-120000_a1b2c3"
    old_deck, old_pdf, new_deck = (
        tmp_path / f"{gen}.pptx",
        tmp_path / f"{gen}.pdf",
        tmp_path / ("q1-review_20261207-090000_ffffff.pptx"),
    )
    user_files = [tmp_path / "Thesis.docx", tmp_path / "budget.pptx", tmp_path / "photos" / "img.png"]
    images = tmp_path / f"{gen}_images"
    images.mkdir()
    (images / "slide_001.png").write_bytes(b"png")
    mixed = tmp_path / "other_20261101-120000_abcdef_images"
    mixed.mkdir()
    (mixed / "slide_001.png").write_bytes(b"png")
    (mixed / "keep-me.txt").write_text("user note")
    for path in [old_deck, old_pdf, new_deck, *user_files]:
        path.parent.mkdir(exist_ok=True)
        path.write_text("x")
    for path in [old_deck, old_pdf, *user_files, images / "slide_001.png", *mixed.iterdir()]:
        _age(path, 1000)

    assert cleanup_old_files(tmp_path, 5) == 3
    assert not old_deck.exists() and not old_pdf.exists() and not images.exists()
    assert new_deck.exists()
    assert all(p.exists() for p in user_files)
    assert (mixed / "keep-me.txt").exists() and (mixed / "slide_001.png").exists()
    assert cleanup_old_files(tmp_path, 0) == 0


def test_service_output_names_are_recognised_by_cleanup(service, sample_outline):
    from txt2pptx.exporters import GENERATED_NAME

    result = service.build(sample_outline, export_formats=["html"], output_name="Überblick 2026: Q1/Q2!")
    for path in result.all_files():
        assert GENERATED_NAME.match(path.name), path.name


def test_generate_from_file_reads_only_needed_text(service, patch_llm, fake_llm_factory, draft, tmp_path):
    service.settings.max_input_chars = 5_000
    llm = patch_llm(fake_llm_factory({DraftOutline: draft}))
    src = tmp_path / "huge.txt"
    src.write_text("z" * 100_000)
    result = service.generate_from_file(src, GenerationOptions(provider="openai"))
    assert any("truncated" in w for w in result.warnings)
    assert "z" * 5_001 not in llm.prompts[0]


def test_generate_from_file_without_text_mentions_ocr(service, tmp_path):
    from tests.helpers import write_text_pdf

    with pytest.raises(ValueError, match="OCR"):
        service.generate_from_file(write_text_pdf(tmp_path / "scan.pdf", [""]))


def test_retention_is_applied_while_the_service_runs(service, sample_outline, monkeypatch):
    """Regression: files were only cleaned up when the process started."""
    service.settings.export_retention_hours = 5
    old = service.build(sample_outline).pptx_path
    _age(old, 6)
    service.build(sample_outline)
    assert old.exists()  # at most one directory scan per interval
    monkeypatch.setattr(service, "_next_cleanup", 0.0)
    service.build(sample_outline)
    assert not old.exists()


def test_list_images(service):
    assert service.list_images() == []
    service.settings.images_path.mkdir()
    (service.settings.images_path / "b.PNG").write_bytes(b"x")
    (service.settings.images_path / "notes.txt").write_text("x")
    assert service.list_images() == ["b.PNG"]


def test_result_lists_all_files(tmp_path):
    result = PresentationResult(
        pptx_path=tmp_path / "a.pptx", slide_count=1, template="t", method="outline",
        exports={"pdf": [tmp_path / "a.pdf"], "images": [tmp_path / "1.png", tmp_path / "2.png"]},
    )  # fmt: skip
    assert [p.name for p in result.all_files()] == ["a.pptx", "a.pdf", "1.png", "2.png"]


def test_invalid_user_template_is_skipped(settings, tmp_path):
    settings.templates_dir = tmp_path / "templates"
    settings.templates_dir.mkdir()
    (settings.templates_dir / "list.json").write_text("[]")  # used to crash at startup
    (settings.templates_dir / "bom.json").write_text('{"description": "ok"}', encoding="utf-8-sig")
    names = PresentationService(settings).templates.names()
    assert "bom" in names and "list" not in names
