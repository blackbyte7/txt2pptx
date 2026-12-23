"""Pydantic models shared by the LLM chains, the PPTX generator, the web UI and the MCP server.

The :class:`PresentationOutline` is the central contract: an LLM (server-side, or the MCP client itself)
produces it and :class:`~txt2pptx.pptx_generator.PPTXGenerator` renders it deterministically.
"""

from __future__ import annotations

import math
import re
from typing import Annotated, Any, Literal, get_args

from pydantic import BaseModel, ConfigDict, Field, ValidationError, field_validator, model_validator

ChartType = Literal["bar", "column", "stacked_bar", "stacked_column", "line", "pie", "doughnut", "area"]
SlideType = Literal["title", "section", "content", "closing"]
LayoutName = Literal[
    "title_slide",
    "title_content",
    "section_header",
    "two_content",
    "comparison",
    "title_only",
    "blank",
]

# Legacy / python-pptx enum names the LLM (or older outlines) may still produce.
_CHART_TYPE_ALIASES: dict[str, str] = {
    "bar_clustered": "bar",
    "bar_stacked": "stacked_bar",
    "column_clustered": "column",
    "column_stacked": "stacked_column",
    "line_markers": "line",
    "pie_exploded": "pie",
    "doughnut_exploded": "doughnut",
    "area_stacked": "area",
    "clustered_bar": "bar",
    "clustered_column": "column",
}
_SLIDE_TYPE_ALIASES: dict[str, str] = {
    "opening": "title",
    "intro": "title",
    "title_slide": "title",
    "section_header": "section",
    "conclusion": "closing",
    "summary": "closing",
}


# Hard limits that keep a single request from exhausting memory/CPU (also published in the JSON schema).
MAX_SLIDES = 200
MAX_ELEMENTS_PER_SLIDE = 8
MAX_BULLETS = 30
MAX_TABLE_COLUMNS = 20
MAX_TABLE_ROWS = 200
MAX_CHART_CATEGORIES = 100
MAX_CHART_SERIES = 20
MAX_TEXT_CHARS = 2_000
MAX_NOTES_CHARS = 20_000


class _Model(BaseModel):
    model_config = ConfigDict(extra="ignore", str_strip_whitespace=True)


# Not allowed in XML, and therefore in a .pptx: C0 controls except tab/newline, surrogates, non-characters.
_XML_ILLEGAL = re.compile("[\x00-\x08\x0e-\x1f\x7f\ud800-\udfff\ufffe\uffff]")


def clean_text(value: str) -> str:
    """Make *value* safe for Office XML; text extracted from PDFs often contains control characters."""
    value = value.replace("\r\n", "\n").replace("\r", "\n").replace("\v", "\n").replace("\f", "\n")
    return _XML_ILLEGAL.sub("", value)


class _OutlineModel(_Model):
    """Base for everything inside an outline: strings are XML-safe and capped at MAX_TEXT_CHARS by default."""

    model_config = ConfigDict(str_max_length=MAX_TEXT_CHARS)

    @model_validator(mode="before")
    @classmethod
    def _xml_safe(cls, data: Any) -> Any:
        if not isinstance(data, dict):
            return data
        cleaned = {key: _clean_nested(value) for key, value in data.items()}
        for key in _SINGLE_LINE_FIELDS & cleaned.keys():
            if isinstance(cleaned[key], str):  # a line break in a title or label is an artefact of the source
                cleaned[key] = " ".join(cleaned[key].split())
        return cleaned


_SINGLE_LINE_FIELDS = frozenset({"title", "name", "author", "target_audience", "language", "source"})


def _clean_nested(value: Any) -> Any:
    """Clean strings in (nested) lists; nested models clean themselves."""
    if isinstance(value, str):
        return clean_text(value)
    return [_clean_nested(v) for v in value] if isinstance(value, list) else value


class ElementPosition(_OutlineModel):
    """Explicit placement in inches, measured from the slide's top-left corner."""

    left_inches: float = Field(ge=0, le=20)
    top_inches: float = Field(ge=0, le=20)
    width_inches: float = Field(gt=0, le=20)
    height_inches: float = Field(gt=0, le=20)


class TextElement(_OutlineModel):
    element_type: Literal["text"] = "text"
    title: str | None = Field(None, description="Optional bold heading above the bullets.")
    bullet_points: list[str] = Field(
        default_factory=list, max_length=MAX_BULLETS, description="Concise bullet points (max ~15 words)."
    )
    level: int = Field(0, ge=0, le=4, description="Indentation level of the bullets (0 = top level).")
    position: ElementPosition | None = None


Cell = str | int | float | None


class TableElement(_OutlineModel):
    element_type: Literal["table"] = "table"
    title: str | None = None
    headers: list[str] = Field(min_length=1, max_length=MAX_TABLE_COLUMNS, description="Column headers.")
    rows: list[Annotated[list[Cell], Field(max_length=MAX_TABLE_COLUMNS)]] = Field(
        min_length=1, max_length=MAX_TABLE_ROWS, description="Data rows; one value per header."
    )
    position: ElementPosition | None = None


class ChartSeries(_OutlineModel):
    name: str
    values: list[float | None] = Field(max_length=MAX_CHART_CATEGORIES, description="One value per category.")

    @field_validator("values", mode="before")
    @classmethod
    def _coerce_numbers(cls, values: Any) -> Any:
        if not isinstance(values, list):
            return values
        return [_to_number(v) for v in values]


class ChartElement(_OutlineModel):
    element_type: Literal["chart"] = "chart"
    chart_type: ChartType = "column"
    title: str | None = None
    categories: list[str] = Field(
        min_length=1, max_length=MAX_CHART_CATEGORIES, description="Category labels (x-axis or pie slices)."
    )
    series: list[ChartSeries] = Field(
        min_length=1, max_length=MAX_CHART_SERIES, description="Data series; pie/doughnut use only the first."
    )
    position: ElementPosition | None = None

    @field_validator("chart_type", mode="before")
    @classmethod
    def _normalise_chart_type(cls, value: Any) -> Any:
        if isinstance(value, str):
            key = value.strip().lower().replace(" ", "_").replace("-", "_")
            return _CHART_TYPE_ALIASES.get(key, key)
        return value

    @field_validator("categories", mode="before")
    @classmethod
    def _stringify_categories(cls, value: Any) -> Any:
        return [str(v) for v in value] if isinstance(value, list) else value

    @field_validator("series", mode="before")
    @classmethod
    def _accept_mapping_series(cls, value: Any) -> Any:
        # Legacy format: {"Series A": [1, 2], "Series B": [3, 4]}
        if isinstance(value, dict):
            return [{"name": str(k), "values": v} for k, v in value.items()]
        return value


class ImageElement(_OutlineModel):
    """A real picture. Files come from the images directory or from the files supplied with the request."""

    element_type: Literal["image"] = "image"
    source: str = Field(description="File name of an available image, e.g. 'team.jpg'. Never a URL.")
    alt_text: str = Field("", description="What the image shows (for screen readers).")
    caption: str | None = Field(None, description="Optional short caption below the image.")
    position: ElementPosition | None = None


class ImagePlaceholderElement(_OutlineModel):
    element_type: Literal["image_placeholder"] = "image_placeholder"
    description: str = Field(
        description="What image belongs here, e.g. 'team photo' or 'product screenshot'."
    )
    position: ElementPosition | None = None


ContentElement = Annotated[
    TextElement | TableElement | ChartElement | ImageElement | ImagePlaceholderElement,
    Field(discriminator="element_type"),
]


class SlideOutline(_OutlineModel):
    title: str = Field(description="Short, specific slide title (max ~10 words).")
    subtitle: str | None = Field(None, description="Line below the title; best on title/section slides.")
    slide_type: SlideType = "content"
    layout: LayoutName | None = Field(
        None, description="Override the layout derived from slide_type/content."
    )
    content_elements: list[ContentElement] = Field(
        default_factory=list,
        max_length=MAX_ELEMENTS_PER_SLIDE,
        description="At most 2 elements per slide renders best.",
    )
    speaker_notes: str | None = Field(
        None, max_length=MAX_NOTES_CHARS, description="What the presenter should say."
    )

    @model_validator(mode="before")
    @classmethod
    def _legacy_fields(cls, data: Any) -> Any:
        if not isinstance(data, dict):
            return data
        data = dict(data)
        design = data.pop("design_elements", None)
        if isinstance(design, dict) and design.get("layout") and not data.get("layout"):
            data["layout"] = design["layout"]
        if data.get("layout") not in (None, *get_args(LayoutName)):
            data["layout"] = None  # unknown layout keys fall back to automatic selection
        slide_type = data.get("slide_type")
        if isinstance(slide_type, str):
            normalised = slide_type.strip().lower()
            normalised = _SLIDE_TYPE_ALIASES.get(normalised, normalised)
            data["slide_type"] = normalised if normalised in get_args(SlideType) else "content"
        # Elements without a discriminator default to text.
        elements = data.get("content_elements")
        if isinstance(elements, list):
            data["content_elements"] = [
                {**e, "element_type": e.get("element_type") or _guess_element_type(e)}
                if isinstance(e, dict)
                else e
                for e in elements
            ]
        return data


class PresentationMetadata(_OutlineModel):
    title: str | None = Field(None, description="Deck title (used for file properties).")
    author: str | None = None
    target_audience: str | None = None
    estimated_duration_minutes: int | None = Field(None, ge=0)
    language: str | None = Field(None, description="Language of the slide text, e.g. 'en'.")


class PresentationOutline(_OutlineModel):
    """A complete, render-ready description of a slide deck."""

    metadata: PresentationMetadata = Field(default_factory=PresentationMetadata)
    slides: list[SlideOutline] = Field(min_length=1, max_length=MAX_SLIDES)


# ---------------------------------------------------------------------------------------- reviews ----


class QualityReview(_Model):
    """LLM-generated review of an outline. Strict structured output has no defaults, so all are required."""

    overall_score: int = Field(ge=0, le=100, description="0 (unusable) to 100 (excellent).")
    strengths: list[str]
    areas_for_improvement: list[str]
    clarity_flow_feedback: str
    engagement_feedback: str
    visual_suggestions: list[str]
    timing_feedback: str = Field(description="Empty string if there is nothing to say about timing.")

    def to_markdown(self) -> str:
        parts = [f"**Score: {self.overall_score}/100**"]
        for heading, items in (
            ("Strengths", self.strengths),
            ("Improve", self.areas_for_improvement),
            ("Visuals", self.visual_suggestions),
        ):
            if items:
                parts.append(f"**{heading}**\n" + "\n".join(f"- {item}" for item in items))
        for heading, text in (
            ("Flow", self.clarity_flow_feedback),
            ("Engagement", self.engagement_feedback),
            ("Timing", self.timing_feedback),
        ):
            if text:
                parts.append(f"**{heading}:** {text}")
        return "\n\n".join(parts)


def describe_validation_error(exc: ValidationError, limit: int = 5) -> str:
    """One line per problem, without Pydantic's input dumps and documentation links."""
    errors = exc.errors(include_url=False, include_input=False)
    lines = [f"{'.'.join(map(str, e['loc'])) or 'top level'}: {e['msg']}" for e in errors[:limit]]
    if len(errors) > limit:
        lines.append(f"... and {len(errors) - limit} more")
    return "\n".join(lines)


class TokenUsage(_Model):
    """Tokens billed by the provider for one request, summed over all LLM calls."""

    input_tokens: int = 0
    output_tokens: int = 0

    def __str__(self) -> str:
        return f"{self.input_tokens:,} input + {self.output_tokens:,} output tokens"


class AnalysisReport(_Model):
    """Heuristic (non-LLM) content analysis."""

    warnings: list[str] = Field(default_factory=list)
    suggestions: list[str] = Field(default_factory=list)

    def to_markdown(self) -> str:
        if not self.warnings and not self.suggestions:
            return "No issues found."
        parts: list[str] = []
        if self.warnings:
            parts.append("**Warnings**\n" + "\n".join(f"- {w}" for w in self.warnings))
        if self.suggestions:
            parts.append("**Suggestions**\n" + "\n".join(f"- {s}" for s in self.suggestions))
        return "\n\n".join(parts)


# ----------------------------------------------------------------------------- code generation ----


class GeneratedCode(_Model):
    python_code: str = Field(
        description="python-pptx code that builds the deck in a variable named `prs`. Do NOT call prs.save()."
    )


class CodeSafetyReview(_Model):
    is_safe: bool
    warnings: list[str]
    assessment: str

    @model_validator(mode="after")
    def _explain_unsafe(self) -> CodeSafetyReview:
        if not self.is_safe and not self.warnings:
            self.warnings.append("Code marked as unsafe; no specific reasons provided.")
        return self


# ------------------------------------------------------------------------------------- helpers ----


# Spaces, currency signs and codes ("CHF 12", "3 eur"), percent signs, Swiss thousands separators.
_NUMBER_NOISE = re.compile(
    r"[\s\u00a0\u202f$€£¥₹%'\u2019]|(?i:usd|eur|gbp)|(?<![A-Za-z])[A-Z]{3}(?![A-Za-z])"
)


def _to_number(value: Any) -> float | None:
    """Best-effort number parsing for chart values; anything that is not a finite number becomes a gap."""
    if value is None:
        return None
    if isinstance(value, bool | int | float):
        number = float(value)
        return number if math.isfinite(number) else None
    if not isinstance(value, str):
        return None
    text = _NUMBER_NOISE.sub("", value).replace("\u2212", "-")
    if text.startswith("(") and text.endswith(")"):  # accounting notation for negatives
        text = f"-{text[1:-1]}"
    try:
        number = float(_normalise_separators(text))
    except ValueError:
        return None
    return number if math.isfinite(number) else None


def _normalise_separators(text: str) -> str:
    """``1,234.5`` / ``1.234,5`` / ``1,234`` / ``3,5`` -> a string :func:`float` understands."""
    if "," in text and "." in text:
        decimal = max(text.rfind(","), text.rfind("."))  # the last separator is the decimal one
        return re.sub(r"[.,]", "", text[:decimal]) + "." + text[decimal + 1 :]
    if re.fullmatch(r"[-+]?\d{1,3}(,\d{3})+", text) or re.fullmatch(r"[-+]?\d{1,3}(\.\d{3}){2,}", text):
        return re.sub(r"[.,]", "", text)  # thousands separators only
    return text.replace(",", ".")


def _guess_element_type(element: dict[str, Any]) -> str:
    if "headers" in element or "rows" in element:
        return "table"
    if "series" in element or "categories" in element:
        return "chart"
    if "source" in element:
        return "image"
    if "description" in element and "bullet_points" not in element:
        return "image_placeholder"
    return "text"
