"""The outline format requested from the LLM, and its conversion to a :class:`PresentationOutline`.

Providers compile the response schema into a grammar and limit its complexity: Claude (5.5 and earlier) allows
at most 24 optional and 16 union-typed parameters, and OpenAI's strict mode requires every property. The full
:class:`PresentationOutline` exceeds that because it also covers manual positioning, legacy fields and
tolerant input. The draft therefore only contains what a model should decide, and every field is required: an
empty string means "not needed".
"""

from __future__ import annotations

from collections.abc import Collection
from typing import Any, Literal

from pydantic import BaseModel, ConfigDict, Field

from txt2pptx.schemas import (
    MAX_BULLETS,
    MAX_CHART_CATEGORIES,
    MAX_CHART_SERIES,
    MAX_ELEMENTS_PER_SLIDE,
    MAX_NOTES_CHARS,
    MAX_SLIDES,
    MAX_TABLE_COLUMNS,
    MAX_TABLE_ROWS,
    MAX_TEXT_CHARS,
    ChartType,
    PresentationOutline,
    SlideType,
)


class _Draft(BaseModel):
    model_config = ConfigDict(extra="ignore")


class DraftText(_Draft):
    type: Literal["text"]
    heading: str = Field(description="Bold heading above the bullets, or an empty string.")
    bullets: list[str] = Field(description="Concise bullet points (max ~15 words each).")


class DraftTable(_Draft):
    type: Literal["table"]
    title: str = Field(description="Table caption, or an empty string.")
    headers: list[str]
    rows: list[list[str]] = Field(description="Data rows with exactly one value per header.")


class DraftSeries(_Draft):
    name: str
    values: list[float | None] = Field(description="One number per category; null where the source has none.")


class DraftChart(_Draft):
    type: Literal["chart"]
    chart_type: ChartType
    title: str = Field(description="Chart title including the unit, or an empty string.")
    categories: list[str]
    series: list[DraftSeries]


class DraftImage(_Draft):
    type: Literal["image"]
    source: str = Field(
        description="Exact file name from the list of available images, or an empty string for a placeholder."
    )
    description: str = Field(description="What the image shows or should show.")


class DraftSlide(_Draft):
    slide_type: SlideType
    title: str = Field(description="Short, specific slide title (max ~8 words).")
    subtitle: str = Field(description="Line below the title on title/section slides, else an empty string.")
    elements: list[DraftText | DraftTable | DraftChart | DraftImage] = Field(
        description="At most two per slide; empty on title and section slides."
    )
    speaker_notes: str = Field(description="What the presenter should say, or an empty string.")


class DraftOutline(_Draft):
    """A slide deck outline."""

    title: str = Field(description="Deck title.")
    language: str = Field(description="BCP 47 language tag of the slide text, e.g. 'en' or 'de'.")
    slides: list[DraftSlide]

    def to_outline(self, available_images: Collection[str] = ()) -> PresentationOutline:
        """Convert to the renderer's format, trimming anything beyond its hard limits."""
        if not self.slides:
            raise ValueError("the outline contains no slides")
        return PresentationOutline.model_validate(
            {
                "metadata": {"title": _clip(self.title), "language": _clip(self.language)},
                "slides": [_slide(slide, available_images) for slide in self.slides[:MAX_SLIDES]],
            }
        )


def _clip(text: str, limit: int = MAX_TEXT_CHARS) -> str | None:
    return text.strip()[:limit] or None


def _slide(slide: DraftSlide, images: Collection[str]) -> dict[str, Any]:
    elements = [e for e in (_element(e, images) for e in slide.elements) if e is not None]
    return {
        "slide_type": slide.slide_type,
        "title": _clip(slide.title) or "",
        "subtitle": _clip(slide.subtitle),
        "content_elements": elements[:MAX_ELEMENTS_PER_SLIDE],
        "speaker_notes": _clip(slide.speaker_notes, MAX_NOTES_CHARS),
    }


def _element(
    element: DraftText | DraftTable | DraftChart | DraftImage, images: Collection[str]
) -> dict[str, Any] | None:
    """The renderer's version of *element*, or ``None`` if it is empty."""
    if isinstance(element, DraftText):
        bullets = [b[:MAX_TEXT_CHARS] for b in element.bullets if b.strip()][:MAX_BULLETS]
        heading = _clip(element.heading)
        if not bullets and not heading:
            return None
        return {"element_type": "text", "title": heading, "bullet_points": bullets}
    if isinstance(element, DraftTable):
        if not element.headers or not element.rows:
            return None
        return {
            "element_type": "table",
            "title": _clip(element.title),
            "headers": [h[:MAX_TEXT_CHARS] for h in element.headers[:MAX_TABLE_COLUMNS]],
            "rows": [
                [cell[:MAX_TEXT_CHARS] for cell in row[:MAX_TABLE_COLUMNS]]
                for row in element.rows[:MAX_TABLE_ROWS]
            ],
        }
    if isinstance(element, DraftChart):
        series = [s for s in element.series if any(v is not None for v in s.values)]
        if not element.categories or not series:
            return None
        return {
            "element_type": "chart",
            "chart_type": element.chart_type,
            "title": _clip(element.title),
            "categories": [c[:MAX_TEXT_CHARS] for c in element.categories[:MAX_CHART_CATEGORIES]],
            "series": [
                {"name": s.name[:MAX_TEXT_CHARS], "values": s.values[:MAX_CHART_CATEGORIES]}
                for s in series[:MAX_CHART_SERIES]
            ],
        }
    description = _clip(element.description) or ""
    if element.source in images:
        return {"element_type": "image", "source": element.source, "alt_text": description}
    return {"element_type": "image_placeholder", "description": description or element.source or "image"}
