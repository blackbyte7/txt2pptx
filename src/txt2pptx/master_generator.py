"""Rendering into a company's own PowerPoint file (see :mod:`txt2pptx.master`).

The slide master decides about positions, fonts, sizes, colors and bullets. Text goes into its placeholders
and inherits their style. Charts, tables and pictures take the place of a content placeholder.
"""

from __future__ import annotations

import copy
from dataclasses import dataclass
from datetime import UTC, datetime
from typing import Any

from pptx.enum.dml import MSO_THEME_COLOR
from pptx.enum.shapes import PP_PLACEHOLDER
from pptx.oxml.ns import qn
from pptx.util import Inches

from txt2pptx.images import ImageLibrary
from txt2pptx.layout import MARGIN_BOTTOM, MARGIN_X, TITLE_HEIGHT, TITLE_TOP, Box, fit_font_size, grid_boxes
from txt2pptx.master import (
    FALLBACK_LAYOUTS,
    TITLES,
    MasterFile,
    all_layouts,
    content_placeholders,
    font_size,
    has_bullet,
    placeholder_box,
    run_attribute,
    scheme_colors,
    text_fill,
    text_placeholders,
    title_placeholder,
)
from txt2pptx.pptx_generator import (
    COVER_LAYOUTS,
    PPTXGenerator,
    _Font,
    _set_bullet,
    cover_content,
)
from txt2pptx.schemas import SlideOutline, TableElement, TextElement
from txt2pptx.templates import Template
from txt2pptx.theme import THEME_COLORS, apply_overrides

_COVER_KINDS = {"title": "title_slide", "section": "section_header"}
_SUBTITLE_HEIGHT = Inches(0.45)
_GAP = Inches(0.1)


def create_generator(template: Template, images: ImageLibrary | None = None) -> PPTXGenerator:
    """The generator for *template*, whether its design comes from JSON or from a PowerPoint file."""
    if template.master is None:
        return PPTXGenerator(template, images)
    return MasterGenerator(template, template.master, images)


@dataclass
class _Line:
    text: str
    level: int = 0
    bold: bool | None = None  # None = as in the slide master
    bullet: bool = True  # False removes a bullet that the slide master would add


class MasterGenerator(PPTXGenerator):
    def __init__(self, template: Template, master: MasterFile, images: ImageLibrary | None = None):
        super().__init__(template, images)
        self.master = master
        self.element_title_color = "text"  # the color of slide titles may only be readable on a title bar
        if self.fonts.heading.name == master.fonts["heading"].get("name"):
            self.heading_font = master.font_references["heading"]
        if self.fonts.body.name == master.fonts["body"].get("name"):
            self.body_font = master.font_references["body"]
        chosen = {kind: master.layout_index(ref) for kind, ref in template.layouts.items()}
        self.layouts = {**master.layouts, **chosen}
        self._reported: set[str] = set()

    # ------------------------------------------------------------------------------------- setup --
    def _open_presentation(self) -> Any:
        prs = self.master.open()
        original = scheme_colors(prs.slide_masters[0])
        apply_overrides(prs, self.template, self.master)
        self.theme_colors = self._theme_references(original, scheme_colors(prs.slide_masters[0]))
        self._reported = set()
        self._title_box, self._content_box = self._default_boxes(prs)
        props = prs.core_properties  # the deck is new, although the file is not
        props.created = props.modified = datetime.now(UTC).replace(tzinfo=None)
        props.last_modified_by = "txt2pptx"
        props.revision = 1
        return prs

    def _theme_references(
        self, original: dict[str, str], current: dict[str, str]
    ) -> dict[str, MSO_THEME_COLOR]:
        """Roles that can be written as theme colors, because the theme has exactly the wanted color."""
        accents = [role for role in THEME_COLORS if role.startswith("accent")]
        references = {role: THEME_COLORS[role] for role in accents}
        for role in ("text", "background", "title", "surface_alt", "surface", "on_accent", "text_light"):
            wanted = (getattr(self.colors, role) or self.colors.text).upper()
            # Titles in the text color stay in the text color when a request changes that color.
            follows = role in ("title", "surface") and wanted == self.master.colors[role]
            theme = original if follows else current
            for source in (role, "text", "background", *accents):
                if theme.get(source) == wanted:
                    references[role] = THEME_COLORS[source]
                    break
        return references

    def _default_boxes(self, prs: Any) -> tuple[Box, Box]:
        """Where title and content go on layouts without placeholders for them."""
        width, height = prs.slide_width, prs.slide_height
        layouts = all_layouts(prs)
        usual = [
            layouts[self.layouts[k]]
            for k in ("title_content", "two_content", "title_only")
            if k in self.layouts
        ]
        titles = [ph for layout in [*usual, prs.slide_masters[0]] if (ph := title_placeholder(layout))]
        title = next(filter(None, map(placeholder_box, titles)), None)
        title = title or Box(MARGIN_X, TITLE_TOP, width - 2 * MARGIN_X, TITLE_HEIGHT)
        for source in [*usual, prs.slide_masters[0]]:
            boxes = _boxes(content_placeholders(source, width, height))
            if boxes:
                return title, _union(boxes)
        top = title.bottom + _GAP
        return title, Box(title.left, top, title.width, max(height - top - MARGIN_BOTTOM, height // 4))

    # ----------------------------------------------------------------------------------- layouts --
    def _choose_layout(self, slide: SlideOutline) -> str:
        kind = slide.layout or _COVER_KINDS.get(slide.slide_type)
        if kind in COVER_LAYOUTS and any(e.position is None for e in cover_content(slide)[1]):
            kind = None  # the design of a cover leaves no room for charts or tables
        if kind:
            return kind
        count = sum(e.position is None for e in slide.content_elements)
        return {1: "title_content", 2: "two_content"}.get(count, "title_only")

    def _find_layout(self, prs: Any, kind: str, number: int) -> Any:
        layouts = all_layouts(prs)
        if kind in self.layouts:
            return layouts[self.layouts[kind]]
        substitute = next((k for k in FALLBACK_LAYOUTS[kind] if k in self.layouts), None)
        layout = layouts[self.layouts[substitute] if substitute else 0]
        if kind not in self._reported:
            self._reported.add(kind)
            self._warn(
                number, f"{self.master.filename} has no {kind!r} layout; using {layout.name!r} instead"
            )
        return layout

    # ------------------------------------------------------------------------------------ slides --
    def _add_slide(self, prs: Any, data: SlideOutline, number: int) -> list[TableElement]:
        kind = self._choose_layout(data)
        wanted = data.layout or _COVER_KINDS.get(data.slide_type)
        if wanted in COVER_LAYOUTS and kind != wanted:
            self._warn(number, f"has more content than a {wanted!r} layout can hold; using {kind!r}")
        slide = prs.slides.add_slide(self._find_layout(prs, kind, number))
        used: set[int] = set()

        title = slide.shapes.title
        if title is not None:
            used.add(title.placeholder_format.idx)
            self._fill_placeholder(title, [_Line(data.title)], min_pt=18, line_spacing=1.1)
            title_box = placeholder_box(title) or self._title_box
        else:
            title_box = self._title_box
            title = slide.shapes.add_textbox(title_box.left, title_box.top, title_box.width, title_box.height)
            title.name = "Title"
            self._fill_title(title, data.title, extra_size=0)

        overflow: list[TableElement] = []
        if kind in COVER_LAYOUTS:
            subtitle, elements = cover_content(data)
            if subtitle:
                self._add_cover_subtitle(prs, slide, subtitle, title_box, used)
            for element in elements:  # all of them have a position, see _choose_layout()
                if element.position:
                    overflow += self._render_element(
                        slide, element, Box.from_position(element.position), number
                    )
        else:
            overflow = self._add_content(prs, slide, data, title_box, number, used)
        self._finish_slide(slide, data, number, used, is_cover=kind in COVER_LAYOUTS)
        return overflow

    def _add_cover_subtitle(self, prs: Any, slide: Any, text: str, title_box: Box, used: set[int]) -> None:
        fields = [ph for ph in text_placeholders(slide) if ph.placeholder_format.idx not in used]
        fields.sort(
            key=lambda ph: (ph.placeholder_format.type != PP_PLACEHOLDER.SUBTITLE, -ph.width * ph.height)
        )
        fields += content_placeholders(slide, prs.slide_width, prs.slide_height)
        lines = [line for line in text.splitlines() if line.strip()] or [text]
        if fields:
            used.add(fields[0].placeholder_format.idx)
            self._fill_placeholder(fields[0], [_Line(line, bullet=False) for line in lines], min_pt=12)
            return
        height = Inches(0.9)
        top = min(title_box.bottom + _GAP, prs.slide_height - height)
        box = slide.shapes.add_textbox(title_box.left, top, title_box.width, height)
        box.name = "Subtitle"
        self._fill_subtitle(box, text, 20)
        # Covers are often dark or have a picture, so use the color that is readable there: the title's.
        source = title_placeholder(slide.slide_layout)
        fill = text_fill(source) if source is not None else None
        if fill is not None:
            for paragraph in box.text_frame.paragraphs:
                for run in paragraph.runs:
                    _copy_fill(fill, run)

    def _add_content(
        self, prs: Any, slide: Any, data: SlideOutline, title_box: Box, number: int, used: set[int]
    ) -> list[TableElement]:
        areas = content_placeholders(slide, prs.slide_width, prs.slide_height)
        region = _union(_boxes(areas)) if areas else self._content_box
        if title_box.top < region.top < title_box.bottom and _overlap(title_box, region):
            region = _below(region, title_box.bottom)
        texts = [ph for ph in text_placeholders(slide) if all(ph.shape_id != a.shape_id for a in areas)]
        top = self._add_content_subtitle(slide, data.subtitle, title_box, region, texts, used)

        flow = [e for e in data.content_elements if e.position is None]
        targets: list[tuple[Box, Any | None]]
        if len(flow) <= len(areas):
            targets = [(_below(box, top), ph) for ph, box in zip(areas, _boxes(areas), strict=True)]
        else:
            targets = [(box, None) for box in grid_boxes(_below(region, top), flow)]
        remaining = iter(targets)
        overflow: list[TableElement] = []
        for element in data.content_elements:
            if element.position is not None:
                overflow += self._render_element(slide, element, Box.from_position(element.position), number)
                continue
            box, placeholder = next(remaining)
            if placeholder is None or not isinstance(element, TextElement):
                overflow += self._render_element(slide, element, box, number)
                continue
            heading = _heading_field(texts, box, used)
            if element.title and heading is not None:
                used.add(heading.placeholder_format.idx)
                self._fill_placeholder(heading, [_Line(element.title, bullet=False)], min_pt=11)
                element = element.model_copy(update={"title": None})
            if box != placeholder_box(placeholder):
                placeholder.left, placeholder.top = box.left, box.top
                placeholder.width, placeholder.height = box.width, box.height
            used.add(placeholder.placeholder_format.idx)
            self._fill_placeholder(placeholder, _text_lines(placeholder, element), min_pt=11)
        return overflow

    def _add_content_subtitle(
        self, slide: Any, text: str | None, title_box: Box, region: Box, texts: list[Any], used: set[int]
    ) -> int:
        """Put the subtitle into the layout's field for it or above the content; returns the content's top."""
        if not text:
            return region.top
        for ph in texts:
            fits_width = ph.width >= region.width * 0.6
            if fits_width and ph.top >= title_box.top and ph.top + ph.height <= region.top + _GAP:
                used.add(ph.placeholder_format.idx)
                self._fill_placeholder(ph, [_Line(text, bullet=False)], min_pt=11)
                return region.top
        has_room = title_box.bottom + _SUBTITLE_HEIGHT <= region.top
        top = title_box.bottom if has_room else region.top
        box = slide.shapes.add_textbox(region.left, top, region.width, _SUBTITLE_HEIGHT)
        box.name = "Subtitle"
        self._fill_subtitle(box, text, 16)
        return max(region.top, top + _SUBTITLE_HEIGHT)

    # -------------------------------------------------------------------------------------- text --
    def _text_size(self, box: Box) -> float:
        """Slide masters often use large text, which is meant for the full width and not for columns."""
        size = self.fonts.body.size
        return min(size, max(16.0, round(size * 1.5 * box.width / self._content_box.width)))

    def _fill_placeholder(
        self, placeholder: Any, lines: list[_Line], *, min_pt: float, line_spacing: float = 1.25
    ) -> None:
        """Write *lines* in the placeholder's own style; only the size is reduced if the text is too long."""
        layout_ph = placeholder._base_placeholder
        sizes = {line.level: font_size(layout_ph, line.level) for line in lines}
        base = sizes[lines[-1].level]
        size = base
        box = placeholder_box(placeholder)
        if box is not None:
            wide = lines[0].bold or run_attribute(layout_ph, 0, "b") in ("1", "true")
            uppercase = run_attribute(layout_ph, lines[-1].level, "cap") == "all"
            measured = [(line.text.upper() if uppercase else line.text, line.level) for line in lines]
            width = int(box.width * (0.92 if wide else 1.0))
            is_title = layout_ph.placeholder_format.type in TITLES
            size = fit_font_size(
                measured,
                width,
                box.height,
                base,
                min_pt=min(min_pt, base),
                line_spacing=line_spacing,
                font=(self.fonts.heading if is_title else self.fonts.body).name,
            )
        tf = placeholder.text_frame
        for i, line in enumerate(lines):
            p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
            if line.level:
                p.level = line.level
            if not line.bullet and has_bullet(layout_ph, line.level):
                _set_bullet(p, None)
            reduced = None if size >= base else max(8, round(sizes[line.level] * size / base))
            self._write(p, line.text, _Font(None, reduced, None, line.bold, None))


# --------------------------------------------------------------------------------------- helpers ----


def _text_lines(placeholder: Any, element: TextElement) -> list[_Line]:
    """Heading and bullets. Some masters use the first level for plain text, so bullets start below it."""
    layout_ph = placeholder._base_placeholder
    first = next((level for level in range(5) if has_bullet(layout_ph, level)), 0)
    lines = [_Line(element.title, bold=True, bullet=False)] if element.title else []
    lines += [_Line(b, min(element.level + first, 4)) for b in element.bullet_points if b.strip()]
    return lines or [_Line("")]


def _heading_field(texts: list[Any], box: Box, used: set[int]) -> Any | None:
    """The small text field directly above a content area, as in PowerPoint's "Comparison" layout."""
    for ph in texts:
        center = ph.left + ph.width // 2
        above = box.top - Inches(0.5) <= ph.top + ph.height <= box.top + _GAP
        if above and box.left <= center <= box.right and ph.placeholder_format.idx not in used:
            return ph
    return None


def _copy_fill(fill: Any, run: Any) -> None:
    properties = run._r.get_or_add_rPr()
    current = properties.find(qn("a:solidFill"))
    if current is not None:
        properties.replace(current, copy.deepcopy(fill))


def _boxes(placeholders: list[Any]) -> list[Box]:
    return [box for ph in placeholders if (box := placeholder_box(ph))]


def _union(boxes: list[Box]) -> Box:
    left, top = min(b.left for b in boxes), min(b.top for b in boxes)
    return Box(left, top, max(b.right for b in boxes) - left, max(b.bottom for b in boxes) - top)


def _overlap(a: Box, b: Box) -> bool:
    return a.left < b.right and b.left < a.right


def _below(box: Box, top: int) -> Box:
    return box.shrink_top(top - box.top) if top > box.top else box
