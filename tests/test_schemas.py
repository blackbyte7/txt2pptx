import pytest
from pydantic import ValidationError

from txt2pptx.schemas import (
    ChartElement,
    CodeSafetyReview,
    ImagePlaceholderElement,
    PresentationOutline,
    SlideOutline,
    TableElement,
    TextElement,
)


def test_valid_outline(sample_outline):
    outline = PresentationOutline.model_validate(sample_outline)
    assert len(outline.slides) == 5
    assert isinstance(outline.slides[2].content_elements[1], ChartElement)
    assert isinstance(outline.slides[3].content_elements[0], TableElement)


def test_legacy_outline_format_is_accepted():
    legacy = {
        "metadata": {"presentation_style": "Professional"},
        "slides": [
            {
                "slide_number": 1,
                "slide_type": "opening",
                "title": "Intro",
                "design_elements": {"layout": "title_slide"},
                "content_elements": [{"element_type": "text", "bullet_points": ["a"]}],
            },
            {
                "slide_number": 2,
                "slide_type": "section_header",
                "title": "Data",
                "design_elements": {"layout": "something_unknown"},
                "content_elements": [
                    {
                        "element_type": "chart",
                        "chart_type": "BAR_CLUSTERED",
                        "categories": ["x", "y"],
                        "series": {"S1": [1, "2,500"], "S2": ["3.5", None]},
                    },
                    {"headers": ["h"], "rows": [["v"]]},
                    {"description": "logo"},
                ],
            },
        ],
    }
    outline = PresentationOutline.model_validate(legacy)
    first, second = outline.slides
    assert first.slide_type == "title"
    assert first.layout == "title_slide"
    assert second.slide_type == "section"
    assert second.layout is None  # unknown layouts fall back to automatic choice
    chart, table, image = second.content_elements
    assert chart.chart_type == "bar"
    assert [s.name for s in chart.series] == ["S1", "S2"]
    assert chart.series[0].values == [1.0, 2500.0]
    assert chart.series[1].values == [3.5, None]
    assert isinstance(table, TableElement)
    assert isinstance(image, ImagePlaceholderElement)


def test_element_type_defaults_to_text():
    slide = SlideOutline.model_validate({"title": "t", "content_elements": [{"bullet_points": ["x"]}]})
    assert isinstance(slide.content_elements[0], TextElement)


@pytest.mark.parametrize(
    "bad",
    [
        {"slides": []},
        {"slides": [{"content_elements": []}]},  # missing title
        {"slides": [{"title": "t", "content_elements": [{"element_type": "chart", "categories": [], "series": []}]}]},
        {"slides": [{"title": "t", "content_elements": [{"element_type": "chart", "chart_type": "radar",
                                                          "categories": ["a"], "series": [{"name": "s", "values": [1]}]}]}]},
        {"slides": [{"title": "t", "content_elements": [{"element_type": "table", "headers": [], "rows": []}]}]},
    ],
)  # fmt: skip
def test_invalid_outlines_rejected(bad):
    with pytest.raises(ValidationError):
        PresentationOutline.model_validate(bad)


def test_unsafe_review_gets_default_warning():
    review = CodeSafetyReview(is_safe=False, warnings=[], assessment="nope")
    assert review.warnings


def test_outline_json_schema_is_generated():
    schema = PresentationOutline.model_json_schema()
    assert "slides" in schema["properties"]


@pytest.mark.parametrize(
    "outline",
    [
        {"slides": [{"title": "t"}] * 201},
        {"slides": [{"title": "x" * 2001}]},
        {
            "slides": [
                {"title": "t", "content_elements": [{"element_type": "text", "bullet_points": ["b"] * 31}]}
            ]
        },
        {"slides": [{"title": "t", "content_elements": [{"element_type": "text"}] * 9}]},
        {
            "slides": [
                {
                    "title": "t",
                    "content_elements": [{"element_type": "table", "headers": ["h"] * 21, "rows": [["c"]]}],
                }
            ]
        },
        {
            "slides": [
                {
                    "title": "t",
                    "content_elements": [{"element_type": "table", "headers": ["h"], "rows": [["c"]] * 201}],
                }
            ]
        },
        {
            "slides": [
                {
                    "title": "t",
                    "content_elements": [
                        {
                            "element_type": "chart",
                            "categories": [str(i) for i in range(101)],
                            "series": [{"name": "s", "values": [1]}],
                        }
                    ],
                }
            ]
        },
        {"slides": [{"title": "t", "speaker_notes": "n" * 20_001}]},
    ],
)
def test_size_limits_enforced(outline):
    with pytest.raises(ValidationError):
        PresentationOutline.model_validate(outline)


def test_limits_allow_realistic_content():
    outline = PresentationOutline.model_validate(
        {
            "slides": [
                {
                    "title": "t",
                    "speaker_notes": "n" * 15_000,
                    "content_elements": [
                        {"element_type": "table", "headers": ["h"] * 20, "rows": [["c"] * 20] * 200}
                    ],
                }
            ]
            * 50
        }
    )
    assert len(outline.slides) == 50
    assert PresentationOutline.model_json_schema()["properties"]["slides"]["maxItems"] == 200


@pytest.mark.parametrize(
    ("raw", "expected"),
    [
        ("1,234", 1234), ("1,234.5", 1234.5), ("1.234,5", 1234.5), ("1.234.567", 1234567), ("3,5", 3.5),
        ("12 500", 12500), ("1\u2019234.50", 1234.5), ("1'234", 1234), ("CHF 12", 12), ("12 SEK", 12), ("NAN", None), ("(250)", -250), ("-3.5%", -3.5), ("$1.2", 1.2), ("n/a", None), ("", None),
        (float("nan"), None), (7, 7),
    ],
)  # fmt: skip
def test_number_parsing(raw, expected):
    chart = ChartElement(categories=["a"], series=[{"name": "s", "values": [raw]}])
    assert chart.series[0].values == [expected]


def test_control_characters_are_removed():
    slide = SlideOutline(title="A\x0bB\x00C\ud800", speaker_notes="line 1\nline\x07 2")
    assert "\x00" not in slide.title and "\ud800" not in slide.title and "\x0b" not in slide.title
    assert slide.speaker_notes == "line 1\nline 2"
