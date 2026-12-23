"""The response format requested from LLM providers, and its conversion to the renderer's outline."""

import json

import pytest

from txt2pptx.draft import DraftOutline
from txt2pptx.schemas import CodeSafetyReview, GeneratedCode, QualityReview


def _walk(schema):
    yield schema
    for value in schema.values():
        for item in value if isinstance(value, list) else [value]:
            if isinstance(item, dict):
                yield from _walk(item)


@pytest.mark.parametrize("model", [DraftOutline, QualityReview, GeneratedCode, CodeSafetyReview])
def test_schemas_respect_provider_limits(model):
    """OpenAI strict mode requires every property; Claude allows 24 optional and 16 union-typed parameters."""
    schema = model.model_json_schema()
    objects = [node for node in _walk(schema) if isinstance(node.get("properties"), dict)]
    assert objects
    for node in objects:
        assert set(node["required"]) == set(node["properties"])
    unions = sum("anyOf" in node or isinstance(node.get("type"), list) for node in _walk(schema))
    assert unions <= 16
    assert '"default"' not in json.dumps(schema)


def test_conversion(draft):
    outline = draft.to_outline()
    assert outline.metadata.title == "AI Testing 2026" and outline.metadata.language == "en"
    cover, content, numbers, closing = outline.slides
    assert cover.slide_type == "title" and cover.subtitle == "Reliability for ML systems"
    assert content.subtitle is None and content.speaker_notes == "Set the stage."
    text, chart = content.content_elements
    assert text.title is None and text.bullet_points == ["Outputs vary", "Huge input space"]
    assert chart.series[0].values == [12, None]
    table, image = numbers.content_elements
    assert table.rows == [["North", "1500"]]
    assert image.element_type == "image_placeholder" and image.description == "Map of the regions"
    assert closing.content_elements == []


def _slide(**changes):
    slide = {"slide_type": "content", "title": "t", "subtitle": "", "elements": [], "speaker_notes": ""}
    return {**slide, **changes}


def _outline(*slides):
    return DraftOutline.model_validate({"title": "", "language": "", "slides": list(slides)})


def test_empty_elements_are_dropped():
    elements = [
        {"type": "text", "heading": " ", "bullets": ["", " "]},
        {"type": "table", "title": "", "headers": ["a"], "rows": []},
        {"type": "chart", "chart_type": "bar", "title": "", "categories": ["a"],
         "series": [{"name": "s", "values": [None]}]},
        {"type": "text", "heading": "", "bullets": ["kept"]},
    ]  # fmt: skip
    outline = _outline(_slide(elements=elements)).to_outline()
    assert [e.bullet_points for e in outline.slides[0].content_elements] == [["kept"]]


def test_oversized_answers_are_trimmed_instead_of_rejected():
    """The answer is already paid for, so exceeding a limit must not discard it."""
    text = {"type": "text", "heading": "h", "bullets": ["x" * 5000] * 100}
    table = {"type": "table", "title": "", "headers": ["h"] * 50, "rows": [["c"] * 50] * 500}
    outline = _outline(*[_slide(elements=[text, table] * 6, speaker_notes="n" * 50_000)] * 210).to_outline()
    assert len(outline.slides) == 200
    assert len(outline.slides[0].content_elements[0].bullet_points) == 30


def test_outline_without_slides_is_an_error():
    with pytest.raises(ValueError, match="no slides"):
        _outline().to_outline()
