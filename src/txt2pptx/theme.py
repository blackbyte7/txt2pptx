"""Writes a template into the PowerPoint theme, slide master and layouts.

Slides then inherit colors, fonts, background and geometry instead of repeating them. That keeps decks
editable: "Design > Variants" recolors them, and slides added in PowerPoint match the generated ones.
"""

from __future__ import annotations

from typing import Any

from lxml import etree
from pptx.enum.dml import MSO_THEME_COLOR
from pptx.opc.constants import RELATIONSHIP_TYPE as RT
from pptx.oxml import parse_xml
from pptx.oxml.ns import qn
from pptx.util import Inches

from txt2pptx.layout import (
    CONTENT_TOP,
    GUTTER,
    MARGIN_BOTTOM,
    MARGIN_X,
    TITLE_HEIGHT,
    TITLE_TOP,
    Box,
)
from txt2pptx.master import SCHEME_COLORS, TITLES, MasterFile, color_slots
from txt2pptx.templates import FontSpec, Template

HEADING_FONT = "+mj-lt"  # "the theme's heading font"
BODY_FONT = "+mn-lt"

# Template color role -> theme slot. Roles without a slot are written as RGB.
THEME_COLORS = {
    "text": MSO_THEME_COLOR.TEXT_1,
    "background": MSO_THEME_COLOR.BACKGROUND_1,
    "title": MSO_THEME_COLOR.TEXT_2,
    "surface_alt": MSO_THEME_COLOR.BACKGROUND_2,
    "accent1": MSO_THEME_COLOR.ACCENT_1,
    "accent2": MSO_THEME_COLOR.ACCENT_2,
    "accent3": MSO_THEME_COLOR.ACCENT_3,
    "accent4": MSO_THEME_COLOR.ACCENT_4,
    "accent5": MSO_THEME_COLOR.ACCENT_5,
    "accent6": MSO_THEME_COLOR.ACCENT_6,
}

_THEME_FONTS = {"heading": "a:majorFont", "body": "a:minorFont"}
_TEXT_STYLES = {"heading": "p:titleStyle", "body": "p:bodyStyle"}

COVER_BAR_TOP = Inches(4.02)
COVER_CONTENT_TOP = Inches(5.3)
_LAYOUT_TITLE, _LAYOUT_SECTION, _LAYOUT_TWO, _LAYOUT_COMPARISON = 0, 2, 3, 4


def apply_theme(prs: Any, template: Template) -> None:
    """Style *prs* (python-pptx's default 4:3 presentation, already resized) with *template*."""
    master = prs.slide_master
    _write_theme(master.part.part_related_by(RT.THEME), template)
    _scale(master, prs.slide_width / Inches(10))
    for layout in prs.slide_layouts:
        _scale(layout, prs.slide_width / Inches(10))
    _style_master(master, template)
    _place_layouts(prs)


def apply_overrides(prs: Any, template: Template, master: MasterFile) -> None:
    """Write the values that were changed in *template* into a presentation opened from *master*.

    Everything else stays as the company's designers made it.
    """
    colors = {
        role: value
        for role in SCHEME_COLORS
        if (value := getattr(template.colors, role)) and value.upper() != master.colors.get(role)
    }
    fonts: dict[str, tuple[FontSpec, FontSpec]] = {}
    for role in ("heading", "body"):
        original = FontSpec.model_validate(master.fonts[role])
        if (font := getattr(template.fonts, role)) != original:
            fonts[role] = (original, font)
    if not colors and not fonts:
        return
    for slide_master in prs.slide_masters:
        part = slide_master.part.part_related_by(RT.THEME)
        root = parse_xml(part.blob)
        slots = color_slots(slide_master)
        for role, color in colors.items():
            _set_color(root, slots[SCHEME_COLORS[role]], color)
        for role, (original, font) in fonts.items():
            if font.name != original.name:
                _set_font(root, _THEME_FONTS[role], font.name)
            _change_text_style(slide_master, role, original, font)
        if "title" in colors:
            _color_titles(slide_master)
        part._blob = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)


def _change_text_style(slide_master: Any, role: str, original: FontSpec, font: FontSpec) -> None:
    style = slide_master._element.find(f"{qn('p:txStyles')}/{qn(_TEXT_STYLES[role])}")
    for run in style.iter(qn("a:defRPr")) if style is not None else ():
        if font.size != original.size:
            size = int(run.get("sz", original.size * 100)) * font.size / original.size
            run.set("sz", str(round(size / 50) * 50))  # keeps the proportions of the levels
        if font.bold != original.bold:
            run.set("b", str(int(font.bold)))
        if font.italic != original.italic:
            run.set("i", str(int(font.italic)))
    if font.name != original.name:  # it is in the theme now, so replace explicit fonts by references to it
        styles = [style]
        for container in (slide_master, *slide_master.slide_layouts):
            for ph in container.placeholders:
                if (ph.placeholder_format.type in TITLES) == (role == "heading"):
                    styles.append(ph._element.find(f"{qn('p:txBody')}/{qn('a:lstStyle')}"))
        for latin in (la for s in styles if s is not None for la in s.iter(qn("a:latin"))):
            latin.set("typeface", HEADING_FONT if role == "heading" else BODY_FONT)


def _color_titles(slide_master: Any) -> None:
    run = slide_master._element.find(
        f"{qn('p:txStyles')}/{qn('p:titleStyle')}/{qn('a:lvl1pPr')}/{qn('a:defRPr')}"
    )
    fill = run.find(qn("a:solidFill")) if run is not None else None
    if fill is not None:
        for child in list(fill):
            fill.remove(child)
        etree.SubElement(fill, qn("a:schemeClr"), val=SCHEME_COLORS["title"])


def _write_theme(part: Any, template: Template) -> None:
    colors = template.colors
    palette = colors.series_palette(6)
    slots = {
        "dk1": colors.text,
        "lt1": colors.background,
        "dk2": colors.title or colors.text,
        "lt2": colors.surface_alt,
        **{f"accent{i}": color for i, color in enumerate(palette, start=1)},
        "hlink": colors.accent1,
        "folHlink": colors.accent2,
    }
    root = parse_xml(part.blob)
    root.set("name", template.name)
    scheme = root.find(f".//{qn('a:clrScheme')}")
    scheme.set("name", template.name)
    for slot, color in slots.items():
        _set_color(root, slot, color)
    fonts = root.find(f".//{qn('a:fontScheme')}")
    fonts.set("name", template.name)
    _set_font(root, "a:majorFont", template.fonts.heading.name)
    _set_font(root, "a:minorFont", template.fonts.body.name)
    part._blob = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)


def _set_color(theme: Any, slot: str, color: str) -> None:
    element = theme.find(f".//{qn('a:clrScheme')}/{qn(f'a:{slot}')}")
    for child in list(element):
        element.remove(child)
    etree.SubElement(element, qn("a:srgbClr"), val=color.lstrip("#").upper())


def _set_font(theme: Any, tag: str, name: str) -> None:
    theme.find(f".//{qn('a:fontScheme')}/{qn(tag)}/{qn('a:latin')}").set("typeface", name)


def _scale(container: Any, factor: float) -> None:
    """Stretch explicitly positioned shapes horizontally; everything else inherits."""
    for shape in container.shapes:
        if shape._element.spPr.find(qn("a:xfrm")) is not None:
            shape.left, shape.width = int(shape.left * factor), int(shape.width * factor)


def _style_master(master: Any, template: Template) -> None:
    styles = master._element.find(qn("p:txStyles"))
    title = styles.find(qn("p:titleStyle")).find(qn("a:lvl1pPr"))
    title.set("algn", "l")
    run = title.find(qn("a:defRPr"))
    run.set("sz", str(int(template.fonts.heading.size * 100)))
    run.set("b", str(int(template.fonts.heading.bold)))
    fill = run.find(qn("a:solidFill"))
    if fill is not None:
        fill.find(qn("a:schemeClr")).set("val", "tx2")
    body = styles.find(qn("p:bodyStyle"))
    for level in range(1, 6):
        paragraph = body.find(qn(f"a:lvl{level}pPr"))
        size = max(10.0, template.fonts.body.size - 2 * (level - 1))
        paragraph.find(qn("a:defRPr")).set("sz", str(int(size * 100)))
        bullet_color = etree.Element(qn("a:buClr"))
        etree.SubElement(bullet_color, qn("a:schemeClr"), val="accent1")
        paragraph.find(qn("a:buFont")).addprevious(bullet_color)


def _place_layouts(prs: Any) -> None:
    width, height = prs.slide_width, prs.slide_height
    inner = width - 2 * MARGIN_X
    content_height = height - CONTENT_TOP - MARGIN_BOTTOM
    column = int((inner - GUTTER) / 2)
    columns = [
        Box(MARGIN_X, CONTENT_TOP, column, content_height),
        Box(MARGIN_X + column + GUTTER, CONTENT_TOP, column, content_height),
    ]

    for ph in prs.slide_master.placeholders:
        if ph.placeholder_format.idx == 0:
            _place(ph, Box(MARGIN_X, TITLE_TOP, inner, TITLE_HEIGHT), anchor="b")
        elif ph.placeholder_format.idx == 1:
            _place(ph, Box(MARGIN_X, CONTENT_TOP, inner, content_height))

    layouts = prs.slide_layouts
    title, subtitle = _by_index(layouts[_LAYOUT_TITLE], 0, 1)
    _place(title, Box(MARGIN_X, Inches(2.1), inner, Inches(1.75)), anchor="b", align="ctr")
    _place(subtitle, Box(MARGIN_X, Inches(4.25), inner, Inches(1.0)), anchor="t", align="ctr")

    title, subtitle = _by_index(layouts[_LAYOUT_SECTION], 0, 1)
    _place(title, Box(MARGIN_X, Inches(2.1), inner, Inches(1.75)), anchor="b", align="l")
    _place(subtitle, Box(MARGIN_X, Inches(4.25), inner, Inches(1.0)), anchor="t", align="l")
    for run in title._element.iter(qn("a:defRPr")):
        run.attrib.pop("cap", None)

    for layout, indexes in ((layouts[_LAYOUT_TWO], (1, 2)), (layouts[_LAYOUT_COMPARISON], (2, 4))):
        for ph, box in zip(_by_index(layout, *indexes), columns, strict=True):
            _place(ph, box)
    # The comparison layout positions its own title; let it follow the master like the others do.
    comparison_title = _by_index(layouts[_LAYOUT_COMPARISON], 0)[0]
    _place(comparison_title, Box(MARGIN_X, TITLE_TOP, inner, TITLE_HEIGHT), anchor="b")


def _by_index(layout: Any, *indexes: int) -> list[Any]:
    found = {ph.placeholder_format.idx: ph for ph in layout.placeholders}
    return [found[i] for i in indexes]


def _place(ph: Any, box: Box, *, anchor: str | None = None, align: str | None = None) -> None:
    ph.left, ph.top, ph.width, ph.height = box.left, box.top, box.width, box.height
    if anchor:
        ph._element.txBody.find(qn("a:bodyPr")).set("anchor", anchor)
    if align:
        styles = ph._element.txBody.find(qn("a:lstStyle"))
        level = styles.find(qn("a:lvl1pPr"))
        if level is None:
            level = etree.Element(qn("a:lvl1pPr"))
            styles.insert(0, level)
        level.set("algn", align)
