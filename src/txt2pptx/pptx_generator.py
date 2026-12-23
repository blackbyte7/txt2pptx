"""Deterministic rendering of a :class:`PresentationOutline` into a ``.pptx`` file."""

from __future__ import annotations

import copy
import logging
import re
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any

from lxml import etree
from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.dml.color import RGBColor
from pptx.enum.chart import XL_CHART_TYPE, XL_DATA_LABEL_POSITION, XL_LEGEND_POSITION
from pptx.enum.dml import MSO_LINE_DASH_STYLE
from pptx.enum.shapes import MSO_AUTO_SHAPE_TYPE, PP_PLACEHOLDER
from pptx.enum.text import MSO_AUTO_SIZE, MSO_VERTICAL_ANCHOR, PP_PARAGRAPH_ALIGNMENT
from pptx.oxml import parse_xml
from pptx.oxml.ns import nsdecls, qn
from pptx.util import Inches, Pt

from txt2pptx.colors import contrast
from txt2pptx.images import ImageError, ImageLibrary
from txt2pptx.layout import (
    ACCENT_BAR_TOP,
    CONTENT_TOP,
    CONTENT_TOP_WITH_SUBTITLE,
    MARGIN_BOTTOM,
    MARGIN_X,
    SUBTITLE_TOP,
    TITLE_HEIGHT,
    TITLE_TOP,
    Box,
    fit_font_size,
    grid_boxes,
    layout_table,
)
from txt2pptx.schemas import (
    ChartElement,
    ImageElement,
    ImagePlaceholderElement,
    PresentationOutline,
    SlideOutline,
    TableElement,
    TextElement,
)
from txt2pptx.templates import Template
from txt2pptx.theme import (
    BODY_FONT,
    COVER_BAR_TOP,
    COVER_CONTENT_TOP,
    HEADING_FONT,
    THEME_COLORS,
    apply_theme,
)

logger = logging.getLogger(__name__)

SLIDE_SIZES = {"16:9": (Inches(13.333), Inches(7.5)), "4:3": (Inches(10), Inches(7.5))}
MAX_RENDERED_SLIDES = 400  # outline slides plus continuation slides for long tables

DEFAULT_LAYOUT_INDEX = {
    "title_slide": 0,
    "title_content": 1,
    "section_header": 2,
    "two_content": 3,
    "comparison": 4,
    "title_only": 5,
    "blank": 6,
}
COVER_LAYOUTS = {"title_slide", "section_header"}
_TEXT_INSET = Inches(0.1)  # default left/right margin inside text boxes

CHART_TYPES = {
    "bar": XL_CHART_TYPE.BAR_CLUSTERED,
    "column": XL_CHART_TYPE.COLUMN_CLUSTERED,
    "stacked_bar": XL_CHART_TYPE.BAR_STACKED,
    "stacked_column": XL_CHART_TYPE.COLUMN_STACKED,
    "line": XL_CHART_TYPE.LINE_MARKERS,
    "pie": XL_CHART_TYPE.PIE,
    "doughnut": XL_CHART_TYPE.DOUGHNUT,
    "area": XL_CHART_TYPE.AREA,
}
_COVER_TEXT_TYPES = {PP_PLACEHOLDER.SUBTITLE, PP_PLACEHOLDER.BODY}
_LANGUAGE_TAG = re.compile(r"[A-Za-z]{2,3}(-[A-Za-z0-9]{2,8})*")
_NUMERIC_CELL = re.compile(r"[-+(]?[$€£¥]?\s?[-+]?\d[\d.,\s]*\s?(%|[kKmMbB]|[$€£¥])?\)?")

AnyElement = TextElement | TableElement | ChartElement | ImageElement | ImagePlaceholderElement


@dataclass
class RenderResult:
    presentation: Any
    warnings: list[str] = field(default_factory=list)


@dataclass
class _Font:
    """Text style: *name* is a theme font reference, *color* a template color role. ``None`` = inherited."""

    name: str | None
    size: float | None
    color: str | None = "text"
    bold: bool | None = False
    italic: bool | None = False


class PPTXGenerator:
    """Render outlines with a :class:`~txt2pptx.templates.Template`.

    :func:`txt2pptx.master_generator.create_generator` also supports templates that are PowerPoint files.
    """

    def __init__(self, template: Template | None = None, images: ImageLibrary | None = None):
        self.template = template or Template(name="default")
        self.images = images or ImageLibrary()
        self.colors = self.template.colors
        self.fonts = self.template.fonts
        self.theme_colors = THEME_COLORS
        self.heading_font = HEADING_FONT
        self.body_font = BODY_FONT
        self.element_title_color = "title"
        self.warnings: list[str] = []
        self._language: str | None = None

    # ----------------------------------------------------------------------------------- public --
    def build(self, outline: PresentationOutline) -> RenderResult:
        self.warnings = []
        prs = self._open_presentation()
        meta = outline.metadata
        props = prs.core_properties
        props.title = (meta.title or outline.slides[0].title)[:255]
        props.author = (meta.author or "txt2pptx")[:255]
        self._language = None
        if meta.language and _LANGUAGE_TAG.fullmatch(meta.language):
            self._language = props.language = meta.language

        for slide in outline.slides:
            pending: SlideOutline | None = slide
            part = 1
            while pending is not None:
                if len(prs.slides) >= MAX_RENDERED_SLIDES:
                    self.warnings.append(
                        f"Deck limited to {MAX_RENDERED_SLIDES} slides, the rest was dropped"
                    )
                    return RenderResult(prs, list(self.warnings))
                number = len(prs.slides) + 1
                overflow: list[TableElement] = []
                try:
                    overflow = self._add_slide(prs, pending, number)
                except Exception as exc:  # keep going; report instead of corrupting the deck
                    logger.exception("Slide %d failed", number)
                    self._warn(number, f"could not be rendered completely ({exc})")
                part += 1
                pending = _continuation(slide, overflow, part) if overflow else None
        return RenderResult(prs, list(self.warnings))

    def save(self, outline: PresentationOutline, path: Path) -> RenderResult:
        result = self.build(outline)
        path.parent.mkdir(parents=True, exist_ok=True)
        result.presentation.save(str(path))
        return result

    def _open_presentation(self) -> Any:
        """An empty presentation with the template's design."""
        if self.template.master is not None:
            raise TypeError("This template is a PowerPoint file; use create_generator() to render it")
        prs = Presentation()
        prs.slide_width, prs.slide_height = SLIDE_SIZES[self.template.aspect_ratio]
        apply_theme(prs, self.template)
        return prs

    # ----------------------------------------------------------------------------------- slides --
    def _warn(self, slide_number: int, message: str) -> None:
        text = f"Slide {slide_number}: {message}"
        logger.info(text)  # returned to the caller, which decides how to show it
        self.warnings.append(text)

    def _choose_layout(self, slide: SlideOutline) -> str:
        if slide.layout:
            return slide.layout
        if slide.slide_type == "title":
            return "title_slide"
        if slide.slide_type == "section":
            return "section_header"
        elements = slide.content_elements
        if elements and all(isinstance(e, TextElement) and e.position is None for e in elements):
            return {1: "title_content", 2: "two_content"}.get(len(elements), "title_only")
        return "title_only"

    def _find_layout(self, prs: Any, kind: str, number: int) -> Any:
        layouts = prs.slide_layouts
        reference = self.template.layouts.get(kind, DEFAULT_LAYOUT_INDEX[kind])
        for index, layout in enumerate(layouts):
            if reference in (index, layout.name):
                return layout
        self._warn(number, f"layout {reference!r} unavailable; using 'title_only'")
        return layouts[DEFAULT_LAYOUT_INDEX["title_only"]]

    def _add_slide(self, prs: Any, data: SlideOutline, number: int) -> list[TableElement]:
        """Add one slide; returns the table rows that did not fit, as tables for continuation slides."""
        layout_name = self._choose_layout(data)
        slide = prs.slides.add_slide(self._find_layout(prs, layout_name, number))
        is_cover = layout_name in COVER_LAYOUTS
        used: set[int] = set()

        title = slide.shapes.title
        if title is not None:
            used.add(title.placeholder_format.idx)
        else:
            title = slide.shapes.add_textbox(
                MARGIN_X, TITLE_TOP, prs.slide_width - 2 * MARGIN_X, TITLE_HEIGHT
            )
            title.name = "Title"
            title.text_frame.vertical_anchor = MSO_VERTICAL_ANCHOR.BOTTOM
        self._fill_title(title, data.title, extra_size=8 if layout_name == "title_slide" else 0)

        elements: list[AnyElement] = list(data.content_elements)
        subtitle = data.subtitle
        if is_cover:
            subtitle, elements = cover_content(data)
            target = next(
                (ph for ph in slide.placeholders if ph.placeholder_format.type in _COVER_TEXT_TYPES), None
            )
            if subtitle and target is not None:
                self._fill_subtitle(target, subtitle, self.fonts.body.size + 2)
                used.add(target.placeholder_format.idx)
            top = COVER_CONTENT_TOP
        else:
            top = CONTENT_TOP
            if subtitle:
                box = slide.shapes.add_textbox(
                    MARGIN_X, SUBTITLE_TOP, prs.slide_width - 2 * MARGIN_X, Inches(0.45)
                )
                box.name = "Subtitle"
                self._fill_subtitle(box, subtitle, 16)
                top = CONTENT_TOP_WITH_SUBTITLE
        self._add_accent_bar(prs, slide, layout_name)

        area = Box(MARGIN_X, top, prs.slide_width - 2 * MARGIN_X, prs.slide_height - top - MARGIN_BOTTOM)
        overflow: list[TableElement] = []
        if elements:
            bodies = [ph for ph in slide.placeholders if ph.placeholder_format.type == PP_PLACEHOLDER.OBJECT]
            texts = [e for e in elements if isinstance(e, TextElement) and e.position is None]
            if not is_cover and len(texts) == len(elements) and len(bodies) >= len(texts):
                for element, ph in zip(texts, bodies, strict=False):
                    if top != CONTENT_TOP:
                        ph.left, ph.top, ph.width, ph.height = ph.left, top, ph.width, area.height
                    self._fill_text(ph.text_frame, element, Box(ph.left, ph.top, ph.width, ph.height), True)
                    used.add(ph.placeholder_format.idx)
            else:
                overflow = self._render_free_form(slide, elements, number, area)

        self._finish_slide(slide, data, number, used, is_cover=is_cover)
        return overflow

    def _finish_slide(
        self, slide: Any, data: SlideOutline, number: int, used: set[int], *, is_cover: bool
    ) -> None:
        for ph in list(slide.placeholders):
            if ph.placeholder_format.idx not in used:
                ph._element.getparent().remove(ph._element)
        if data.speaker_notes:
            notes = slide.notes_slide.notes_text_frame
            if notes is None:
                self._warn(number, "speaker notes skipped (the template's notes page has no text field)")
            else:
                notes.text = data.speaker_notes
        if not is_cover:
            self._add_slide_number(slide, number)

    # ------------------------------------------------------------------------------- decoration --
    def _add_accent_bar(self, prs: Any, slide: Any, layout_name: str) -> None:
        width = Inches(1.1)
        left = int((prs.slide_width - width) / 2) if layout_name == "title_slide" else MARGIN_X + _TEXT_INSET
        top = COVER_BAR_TOP if layout_name in COVER_LAYOUTS else ACCENT_BAR_TOP
        bar = slide.shapes.add_shape(MSO_AUTO_SHAPE_TYPE.RECTANGLE, left, top, width, Inches(0.06))
        bar.name = "Accent Bar"
        _remove_effects(bar)
        bar.fill.solid()
        self._paint(bar.fill.fore_color, "accent1")
        bar.line.fill.background()
        _mark_decorative(bar)

    def _add_slide_number(self, slide: Any, number: int) -> None:
        """Copy the layout's slide-number placeholder, so PowerPoint keeps the number up to date."""
        source = next(
            (
                ph
                for ph in slide.slide_layout.placeholders
                if ph.placeholder_format.type == PP_PLACEHOLDER.SLIDE_NUMBER
            ),
            None,
        )
        if source is None:
            return
        element = copy.deepcopy(source._element)
        fields = [f for f in element.txBody.iter(qn("a:fld")) if f.get("type") == "slidenum"]
        for text in (t for f in fields for t in f.findall(qn("a:t"))):
            text.text = str(number)  # keeps what is around the number, e.g. "Page 3"
        if not fields:
            for paragraph in element.txBody.findall(qn("a:p")):
                element.txBody.remove(paragraph)
            element.txBody.append(
                parse_xml(
                    f'<a:p {nsdecls("a")}><a:fld id="{{B6F15528-21DE-4FAA-801E-634DDDAF4B2B}}" '
                    f'type="slidenum"><a:rPr/><a:t>{number}</a:t></a:fld></a:p>'
                )
            )
        element.xpath(".//p:cNvPr")[0].set("id", str(max(s.shape_id for s in slide.shapes) + 1))
        slide.shapes._spTree.append(element)

    # -------------------------------------------------------------------------------------- text --
    def _paint(self, color: Any, role: str) -> None:
        """Set a python-pptx color to a template role, as a theme color where one exists."""
        if role in self.theme_colors:
            color.theme_color = self.theme_colors[role]
        else:
            color.rgb = RGBColor.from_string(getattr(self.colors, role).lstrip("#").upper())

    def _style(self, font: Any, spec: _Font) -> None:
        font.name = spec.name
        font.size = None if spec.size is None else Pt(spec.size)
        font.bold = spec.bold
        font.italic = spec.italic
        if spec.color is not None:
            self._paint(font.color, spec.color)

    def _write(self, paragraph: Any, text: str, spec: _Font) -> None:
        for i, line in enumerate(text.split("\n")):
            if i:
                paragraph.add_line_break()
            run = paragraph.add_run()
            run.text = line
            self._style(run.font, spec)
            if self._language:
                run._r.get_or_add_rPr().set("lang", self._language)

    def _body_font(self, size: float, **overrides: Any) -> _Font:
        body = self.fonts.body
        return _Font(
            **{"name": self.body_font, "size": size, "bold": body.bold, "italic": body.italic, **overrides}
        )

    def _fill_title(self, shape: Any, text: str, *, extra_size: float) -> None:
        heading = self.fonts.heading
        tf = shape.text_frame
        tf.word_wrap = True
        tf.auto_size = MSO_AUTO_SIZE.TEXT_TO_FIT_SHAPE
        # Headings are bold and therefore wider than the estimate for regular text.
        width = int(shape.width * (0.92 if heading.bold else 1.0))
        size = fit_font_size(
            [(text, 0)],
            width,
            shape.height,
            heading.size + extra_size,
            min_pt=18,
            line_spacing=1.1,
            font=heading.name,
        )
        spec = _Font(self.heading_font, size, "title", heading.bold, heading.italic)
        self._write(tf.paragraphs[0], text, spec)

    def _fill_subtitle(self, shape: Any, text: str, size: float) -> None:
        tf = shape.text_frame
        tf.word_wrap = True
        tf.auto_size = MSO_AUTO_SIZE.TEXT_TO_FIT_SHAPE
        lines = [line for line in text.splitlines() if line.strip()] or [text]
        size = self._fit_body([(line, 0) for line in lines], shape.width, shape.height, size, min_pt=12)
        for i, line in enumerate(lines):
            p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
            _set_bullet(p, None)
            self._write(p, line, self._body_font(size, color="text_light"))

    def _fit_body(
        self, lines: list[tuple[str, int]], width: int, height: int, base: float, *, min_pt: float
    ) -> float:
        return fit_font_size(lines, width, height, base, min_pt=min_pt, font=self.fonts.body.name)

    def _text_size(self, box: Box) -> float:
        """Preferred size of body text in *box*."""
        return self.fonts.body.size

    def _fill_text(self, tf: Any, element: TextElement, box: Box, in_placeholder: bool) -> None:
        tf.word_wrap = True
        tf.auto_size = MSO_AUTO_SIZE.TEXT_TO_FIT_SHAPE
        if not in_placeholder:
            tf.vertical_anchor = MSO_VERTICAL_ANCHOR.TOP

        bullets = [b for b in element.bullet_points if b.strip()]
        lines = ([(element.title, 0)] if element.title else []) + [(b, element.level + 1) for b in bullets]
        size = self._fit_body(lines, box.width, box.height, self._text_size(box), min_pt=11)
        paragraphs = iter([tf.paragraphs[0]])

        def next_paragraph() -> Any:
            return next(paragraphs, None) or tf.add_paragraph()

        if element.title:
            p = next_paragraph()
            _set_bullet(p, None)
            p.space_after = Pt(6)
            self._write(
                p, element.title, self._body_font(size + 2, color=self.element_title_color, bold=True)
            )

        for text in bullets:
            p = next_paragraph()
            p.level = min(element.level, 4)
            p.space_before = Pt(4)
            _set_bullet(p, "accent1", level=p.level, size_pt=size)
            self._write(p, text, self._body_font(max(10, size - 2 * p.level)))

    # ------------------------------------------------------------------------------- free form --
    def _render_free_form(
        self, slide: Any, elements: list[AnyElement], number: int, area: Box
    ) -> list[TableElement]:
        overflow: list[TableElement] = []
        boxes = iter(grid_boxes(area, [e for e in elements if e.position is None]))
        for element in elements:
            box = Box.from_position(element.position) if element.position else next(boxes)
            overflow += self._render_element(slide, element, box, number)
        return overflow

    def _render_element(self, slide: Any, element: AnyElement, box: Box, number: int) -> list[TableElement]:
        """Draw *element* into *box*; returns the rest of a table that did not fit."""
        try:
            if isinstance(element, TextElement):
                shape = slide.shapes.add_textbox(box.left, box.top, box.width, box.height)
                self._fill_text(shape.text_frame, element, box, in_placeholder=False)
            elif isinstance(element, TableElement):
                rest = self._add_table(slide, element, box, number)
                return [] if rest is None else [rest]
            elif isinstance(element, ChartElement):
                self._add_chart(slide, element, box, number)
            elif isinstance(element, ImageElement):
                self._add_image(slide, element, box, number)
            else:
                self._add_image_placeholder(slide, element.description, box)
        except Exception as exc:
            logger.exception("Element rendering failed on slide %d", number)
            self._warn(number, f"{element.element_type} element skipped ({exc})")
        return []

    def _add_caption(self, slide: Any, text: str, box: Box) -> Box:
        height = Inches(0.42)
        tb = slide.shapes.add_textbox(box.left, box.top, box.width, height)
        tb.text_frame.word_wrap = True
        size = self._fit_body([(text, 0)], box.width, height, self.fonts.body.size, min_pt=11)
        self._write(tb.text_frame.paragraphs[0], text, self._body_font(size, bold=True))
        return box.shrink_top(height + Inches(0.05))

    # ------------------------------------------------------------------------------------ tables --
    def _add_table(self, slide: Any, element: TableElement, box: Box, number: int) -> TableElement | None:
        """Render as many rows as fit; returns the remaining rows as a new table."""
        if element.title:
            box = self._add_caption(slide, element.title, box)
        if element.position is None:  # line up with text, which has an inner margin
            box = Box(box.left + _TEXT_INSET, box.top, box.width - 2 * _TEXT_INSET, box.height)
        n_cols = len(element.headers)
        if any(len(r) > n_cols for r in element.rows):
            self._warn(number, "table rows had more cells than the header; extra cells dropped")
        values = [list(r[:n_cols]) + [None] * (n_cols - len(r)) for r in element.rows]
        rows = [[_format_cell(v) for v in row] for row in values]
        base = min(self.fonts.body.size - 2, 16)
        plan = layout_table(element.headers, rows, box.width, box.height, base, font=self.fonts.body.name)
        rows = rows[: plan.rows_that_fit]

        height = sum(plan.row_heights)
        shape = slide.shapes.add_table(len(rows) + 1, n_cols, box.left, box.top, box.width, height)
        shape.name = "Table"
        _set_alt_text(shape, element.title or "Table: " + ", ".join(element.headers))
        table = shape.table
        table.first_row = True
        table.horz_banding = False
        for column, width in zip(table.columns, plan.column_widths, strict=True):
            column.width = width
        for table_row, row_height in zip(table.rows, plan.row_heights, strict=True):
            table_row.height = row_height

        # A column counts as numeric (right-aligned) when every filled cell looks like a number.
        right = [
            any(row[c] for row in rows) and all(not row[c] or _NUMERIC_CELL.fullmatch(row[c]) for row in rows)
            for c in range(n_cols)
        ]
        header_font = self._body_font(plan.font_size, color="on_accent", bold=True, italic=False)
        body_font = self._body_font(plan.font_size)
        for c, header in enumerate(element.headers):
            self._fill_cell(table.cell(0, c), header, header_font, "accent1", right=bool(right[c]))
        for r, row in enumerate(rows, start=1):
            fill = "surface" if r % 2 else "surface_alt"
            for c, text in enumerate(row):
                self._fill_cell(table.cell(r, c), text, body_font, fill, right=bool(right[c]))

        if plan.rows_that_fit >= len(values):
            return None
        self._warn(number, f"table continues on the next slide ({plan.rows_that_fit} of {len(values)} rows)")
        return element.model_copy(update={"rows": values[plan.rows_that_fit :], "position": None})

    def _fill_cell(self, cell: Any, text: str, font: _Font, fill: str, *, right: bool) -> None:
        cell.fill.solid()
        self._paint(cell.fill.fore_color, fill)
        cell.vertical_anchor = MSO_VERTICAL_ANCHOR.MIDDLE
        cell.margin_left = cell.margin_right = Inches(0.08)
        cell.text_frame.word_wrap = True
        p = cell.text_frame.paragraphs[0]
        p.alignment = PP_PARAGRAPH_ALIGNMENT.RIGHT if right else PP_PARAGRAPH_ALIGNMENT.LEFT
        self._write(p, text, font)

    # ------------------------------------------------------------------------------------ charts --
    def _add_chart(self, slide: Any, element: ChartElement, box: Box, number: int) -> None:
        kind = element.chart_type
        is_pie = kind in {"pie", "doughnut"}
        series = element.series[:1] if is_pie else element.series
        if is_pie and len(element.series) > 1:
            self._warn(number, f"{kind} charts show one series; extra series dropped")

        n = len(element.categories)
        padded: list[tuple[str, list[float | None]]] = []
        for s in series:
            if len(s.values) != n:
                self._warn(number, f"series '{s.name}' had {len(s.values)} values for {n} categories")
            padded.append((s.name, (list(s.values) + [None] * n)[:n]))
        numbers = [v for _, values in padded for v in values if v is not None]
        if not numbers:
            self._warn(number, "chart has no numeric values")
        integral = all(v.is_integer() for v in numbers)
        data = CategoryChartData(number_format="#,##0" if integral else "#,##0.0#")
        data.categories = element.categories
        for name, values in padded:
            data.add_series(name, values)

        graphic = slide.shapes.add_chart(CHART_TYPES[kind], box.left, box.top, box.width, box.height, data)
        graphic.name = "Chart"
        names = ", ".join(s.name for s in series)
        _set_alt_text(graphic, f"{element.title or names} ({kind.replace('_', ' ')} chart: {names})")
        chart = graphic.chart
        self._style(chart.font, _Font(self.body_font, 12))

        chart.has_title = bool(element.title)
        if element.title:
            title = chart.chart_title.text_frame
            title.text = element.title
            self._style(title.paragraphs[0].runs[0].font, _Font(self.body_font, 16, bold=True))

        chart.has_legend = is_pie or len(series) > 1
        if chart.has_legend:
            chart.legend.position = XL_LEGEND_POSITION.BOTTOM
            chart.legend.include_in_layout = False

        plot = chart.plots[0]
        if is_pie:
            self._style_pie(plot, kind)
            return
        for i, s in enumerate(plot.series):
            if kind == "line":
                self._paint_series(s.format.line.color, i)
                s.format.line.width = Pt(2.5)
                s.marker.format.fill.solid()
                self._paint_series(s.marker.format.fill.fore_color, i)
                self._paint_series(s.marker.format.line.color, i)
                s.smooth = False
            else:
                s.format.fill.solid()
                self._paint_series(s.format.fill.fore_color, i)
                s.invert_if_negative = False  # otherwise negative bars are drawn white
        if kind in {"bar", "column"}:
            plot.gap_width = 80
            if len(series) <= 2 and n <= 8:
                plot.has_data_labels = True
                labels = plot.data_labels
                labels.font.size = Pt(10)
                labels.number_format = data.number_format
                labels.number_format_is_linked = False
                labels.position = XL_DATA_LABEL_POSITION.OUTSIDE_END
        if kind in {"bar", "stacked_bar"}:
            chart.category_axis.reverse_order = True  # first category on top, as people read
        value_axis = chart.value_axis
        if kind != "line" and numbers and min(numbers) >= 0:
            value_axis.minimum_scale = 0  # bars and areas must start at zero to be proportional
        value_axis.has_major_gridlines = True
        self._paint(value_axis.major_gridlines.format.line.color, "surface_alt")
        value_axis.format.line.fill.background()
        self._paint(value_axis.tick_labels.font.color, "text_light")
        self._paint(chart.category_axis.tick_labels.font.color, "text")

    def _style_pie(self, plot: Any, kind: str) -> None:
        series = plot.series[0]
        n = len(list(plot.categories))
        for i in range(n):
            point = series.points[i]
            point.format.fill.solid()
            self._paint_series(point.format.fill.fore_color, i)
            self._paint(point.format.line.color, "background")
        labels = series.data_labels
        labels.show_percentage = True
        labels.show_value = False
        labels.number_format = "0%"
        labels.number_format_is_linked = False
        labels.font.size = Pt(12)
        self._paint(labels.font.color, "text")
        if kind == "pie":  # outside labels stay readable regardless of slice color
            labels.position = XL_DATA_LABEL_POSITION.OUTSIDE_END
            return
        for i in range(n):  # the labels of a doughnut are on the slices
            label = series.points[i].data_label
            role = max(("text", "background"), key=lambda r: self._contrast_to_series(r, i))
            label.font.size = Pt(12)
            self._paint(label.font.color, role)
            _show_only_percentage(label)

    def _contrast_to_series(self, role: str, index: int) -> float:
        return contrast(getattr(self.colors, role), self._series_color(index))

    def _series_color(self, index: int) -> str:
        palette = self.colors.series_palette()
        return palette[index % len(palette)]

    def _paint_series(self, color: Any, index: int) -> None:
        if index < 6:
            self._paint(color, f"accent{index + 1}")
            return
        color.rgb = RGBColor.from_string(self._series_color(index).lstrip("#"))

    # ------------------------------------------------------------------------------------ images --
    def _add_image(self, slide: Any, element: ImageElement, box: Box, number: int) -> None:
        try:
            image = self.images.load(element.source)
        except ImageError as exc:
            self._warn(number, f"{exc}; a placeholder was used")
            self._add_image_placeholder(slide, element.alt_text or element.source, box)
            return
        caption_height = Inches(0.4) if element.caption else 0
        available = box.height - caption_height
        scale = min(box.width / image.width, available / image.height)
        width, height = int(image.width * scale), int(image.height * scale)
        left, top = box.left + (box.width - width) // 2, box.top + (available - height) // 2
        picture = slide.shapes.add_picture(image.data, left, top, width, height)
        picture.name = "Image"
        _set_alt_text(picture, element.alt_text or element.caption or Path(element.source).stem)
        if element.caption:
            tb = slide.shapes.add_textbox(box.left, top + height, box.width, caption_height)
            tb.text_frame.word_wrap = True
            p = tb.text_frame.paragraphs[0]
            p.alignment = PP_PARAGRAPH_ALIGNMENT.CENTER
            size = self._fit_body([(element.caption, 0)], box.width, caption_height, 13, min_pt=10)
            self._write(p, element.caption, self._body_font(size, color="text_light"))

    def _add_image_placeholder(self, slide: Any, description: str, box: Box) -> None:
        shape = slide.shapes.add_shape(
            MSO_AUTO_SHAPE_TYPE.ROUNDED_RECTANGLE, box.left, box.top, box.width, box.height
        )
        shape.name = "Image Placeholder"
        _remove_effects(shape)
        shape.adjustments[0] = 0.04
        shape.fill.solid()
        self._paint(shape.fill.fore_color, "surface_alt")
        self._paint(shape.line.color, "accent2")
        shape.line.dash_style = MSO_LINE_DASH_STYLE.DASH
        shape.line.width = Pt(1.25)
        tf = shape.text_frame
        tf.word_wrap = True
        tf.vertical_anchor = MSO_VERTICAL_ANCHOR.MIDDLE
        p = tf.paragraphs[0]
        p.alignment = PP_PARAGRAPH_ALIGNMENT.CENTER
        self._write(p, f"Image: {description}", self._body_font(14, color="text_light", italic=True))


# --------------------------------------------------------------------------------------- helpers ----


def cover_content(slide: SlideOutline) -> tuple[str | None, list[AnyElement]]:
    """Subtitle of a title or section slide (its first text, if none is set), and the remaining elements."""
    elements: list[AnyElement] = list(slide.content_elements)
    if slide.subtitle is not None or not elements or not isinstance(elements[0], TextElement):
        return slide.subtitle, elements
    first = elements[0]
    return "\n".join(filter(None, [first.title, *first.bullet_points])), elements[1:]


def _continuation(slide: SlideOutline, tables: list[TableElement], part: int) -> SlideOutline:
    return SlideOutline(title=f"{slide.title} ({part})", content_elements=tables)


def _show_only_percentage(label: Any) -> None:
    """Labels of single points do not inherit what to show from the series."""
    element = label._dLbl
    element.find(qn("c:showVal")).set("val", "0")
    element.find(qn("c:showPercent")).set("val", "1")
    number_format = parse_xml(f'<c:numFmt {nsdecls("c")} formatCode="0%" sourceLinked="0"/>')
    element.find(qn("c:idx")).addnext(number_format)


def _set_alt_text(shape: Any, text: str) -> None:
    shape._element.xpath(".//p:cNvPr")[0].set("descr", text[:500])


def _remove_effects(shape: Any) -> None:
    """No shadow: neither from the shape's own properties nor from the theme style it refers to."""
    shape.shadow.inherit = False
    for reference in shape._element.iter(qn("a:effectRef")):
        reference.set("idx", "0")


def _mark_decorative(shape: Any) -> None:
    """Tell screen readers to skip *shape* (Office 2019+ extension)."""
    shape._element.xpath(".//p:cNvPr")[0].append(
        parse_xml(
            f'<a:extLst {nsdecls("a")}><a:ext uri="{{C183D7F6-B498-43B3-948B-1728B52AA6E4}}">'
            '<adec:decorative xmlns:adec="http://schemas.microsoft.com/office/drawing/2017/decorative" '
            'val="1"/></a:ext></a:extLst>'
        )
    )


def _format_cell(value: Any) -> str:
    if value is None:
        return ""
    if isinstance(value, float):
        return f"{int(value):,}" if value.is_integer() else f"{value:,.2f}".rstrip("0").rstrip(".")
    if isinstance(value, int) and not isinstance(value, bool):
        return f"{value:,}"
    return str(value)


def _set_bullet(paragraph: Any, color: str | None, *, level: int = 0, size_pt: float = 18) -> None:
    """Give *paragraph* a bullet glyph in a theme color (or explicitly none when *color* is ``None``)."""
    pPr = paragraph._p.get_or_add_pPr()
    for tag in ("a:buClr", "a:buSzPct", "a:buFont", "a:buNone", "a:buChar", "a:buAutoNum"):
        for el in pPr.findall(qn(tag)):
            pPr.remove(el)
    insert_at = _bullet_insert_index(pPr)
    if color is None:
        pPr.set("indent", "0")
        pPr.set("marL", "0")
        pPr.insert(insert_at, etree.Element(qn("a:buNone")))
        return
    indent = int(Pt(size_pt * 0.9))
    pPr.set("marL", str(indent + level * int(Inches(0.3))))
    pPr.set("indent", str(-indent))
    bu_clr = etree.Element(qn("a:buClr"))
    etree.SubElement(bu_clr, qn("a:schemeClr"), val=color)
    bu_font = etree.Element(qn("a:buFont"), typeface="Arial")
    bu_char = etree.Element(qn("a:buChar"), char="•" if level == 0 else "–")
    for offset, el in enumerate((bu_clr, bu_font, bu_char)):
        pPr.insert(insert_at + offset, el)


def _bullet_insert_index(pPr: Any) -> int:
    """Bullet elements must follow lnSpc/spcBef/spcAft and precede tabLst/defRPr/extLst."""
    preceding = {qn("a:lnSpc"), qn("a:spcBef"), qn("a:spcAft")}
    index = 0
    for i, child in enumerate(pPr):
        if child.tag in preceding:
            index = i + 1
    return index
