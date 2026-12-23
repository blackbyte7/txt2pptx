"""A company's own PowerPoint file (``.potx``/``.pptx``) as a visual template.

:func:`load_master` checks the file, reads its theme and works out which layout suits which kind of slide.
:meth:`MasterFile.open` returns the file as an empty presentation, ready for new slides.
"""

from __future__ import annotations

import io
import itertools
import re
from collections.abc import Callable, Iterable, Iterator
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any

from lxml import etree
from pptx.enum.shapes import PP_PLACEHOLDER
from pptx.opc.constants import CONTENT_TYPE as CT
from pptx.opc.constants import RELATIONSHIP_TYPE as RT
from pptx.oxml import parse_xml
from pptx.oxml.ns import qn
from pptx.package import Package

from txt2pptx.colors import contrast, mix
from txt2pptx.layout import Box
from txt2pptx.loaders import UnsupportedFileError, check_zip_container

MASTER_EXTENSIONS = (".potx", ".pptx")
DEFAULT_MAX_BYTES = 25 * 1024 * 1024

# Template color role -> name of the theme color, as slides refer to it.
SCHEME_COLORS = {
    "text": "tx1",
    "background": "bg1",
    "title": "tx2",
    "surface_alt": "bg2",
    **{f"accent{i}": f"accent{i}" for i in range(1, 7)},
}
_READABLE = 4.5  # WCAG AA contrast for text
_DISTINCT = 3.0  # less than that cannot be the background the designers had in mind
_ASPECT_RATIOS = {"16:9": 16 / 9, "4:3": 4 / 3, "16:10": 16 / 10}

# Kind of slide -> values of PowerPoint's own layout "type" attribute. It is independent of the language, but
# layouts that were added by hand do not have one.
_LAYOUT_TYPES = {
    "title_slide": ("title",),
    "title_content": ("obj", "tx"),
    "section_header": ("secHead",),
    "two_content": ("twoObj", "twoColTx"),
    "comparison": ("twoTxTwoObj",),
    "title_only": ("titleOnly",),
    "blank": ("blank",),
}
# Usual names in English, German, French and Spanish.
_LAYOUT_NAMES = {
    kind: re.compile(rf"\b({words})\b")
    for kind, words in {
        "title_slide": "title slide|cover|titelfolie|titelseite|startfolie|deckblatt|diapositive de titre"
        "|diapositiva de título",
        "title_content": "title and content|titel und inhalt|titre et contenu|título y (objetos|contenido)",
        "section_header": r"section|chapter|divider|abschnitt\w*|kapitel\w*|trenn\w*|sección",
        "two_content": "(two|2) (content|columns?)|(zwei|2) (inhalte|spalten)|(deux|2) contenus"
        "|(dos|2) (objetos|contenidos)",
        "comparison": "comparison|vergleich|comparaison|comparación",
        "title_only": "title only|nur titel|titre seul|s[oó]lo el título",
        "blank": "blank|empty|leer|vide|en blanco",
    }.items()
}
LAYOUT_KINDS = tuple(_LAYOUT_TYPES)
_CONTENT_AREAS = {
    "title_content": 1,
    "two_content": 2,
    "comparison": 2,
}  # what a layout has to offer at least
# What to use instead of a kind of layout that the master does not have, best choice first.
FALLBACK_LAYOUTS = {
    "title_slide": ("section_header", "title_only", "title_content"),
    "title_content": ("title_only", "two_content"),
    "section_header": ("title_slide", "title_only", "title_content"),
    "two_content": ("comparison", "title_content", "title_only"),
    "comparison": ("two_content", "title_content", "title_only"),
    "title_only": ("title_content", "two_content"),
    "blank": ("title_only", "title_content"),
}

TITLES = {PP_PLACEHOLDER.TITLE, PP_PLACEHOLDER.CENTER_TITLE}
_FURNITURE = {
    PP_PLACEHOLDER.DATE,
    PP_PLACEHOLDER.FOOTER,
    PP_PLACEHOLDER.SLIDE_NUMBER,
    PP_PLACEHOLDER.HEADER,
}
_TEXT_TYPES = {PP_PLACEHOLDER.BODY, PP_PLACEHOLDER.SUBTITLE}
_CONTENT_TYPES = {PP_PLACEHOLDER.OBJECT, PP_PLACEHOLDER.BODY}

# Parts of the presentation that describe the sample slides or the last editing session, not the design.
_OBSOLETE_RELATIONSHIPS = ("commentAuthors", "authors", "changesInfo", "revisionInfo", "viewProps")


class MasterError(ValueError):
    """The PowerPoint file cannot be used as a template."""


@dataclass(frozen=True)
class MasterFile:
    """A checked PowerPoint file, kept in memory so that changes on disk cannot break a running service."""

    filename: str
    data: bytes = field(repr=False)
    aspect_ratio: str
    colors: dict[str, str]
    fonts: dict[str, dict[str, Any]]
    # "heading"/"body" -> font name to write into slides: a theme font reference or an explicit font
    font_references: dict[str, str]
    layout_names: tuple[str, ...]
    layouts: dict[str, int]  # kind of slide -> index in `all_layouts`; only kinds that were recognized

    def open(self) -> Any:
        """A new presentation with this design and without the slides the file came with."""
        return _open_empty(self.data)

    def layout_index(self, reference: int | str) -> int:
        """Resolve a layout given by name (or position) in the user's configuration."""
        if isinstance(reference, int):
            if 0 <= reference < len(self.layout_names):
                return reference
            raise MasterError(f"{self.filename} has no layout number {reference}")
        wanted = reference.strip().casefold()
        for index, name in enumerate(self.layout_names):
            if name.strip().casefold() == wanted:
                return index
        available = ", ".join(f"{index} = {name!r}" for index, name in enumerate(self.layout_names))
        raise MasterError(f"{self.filename} has no layout {reference!r}. Available: {available}")


def load_master(path: Path, max_bytes: int = DEFAULT_MAX_BYTES) -> MasterFile:
    """Check and analyze *path*. Raises :class:`MasterError` with a readable reason if it cannot be used."""
    size = path.stat().st_size
    if size > max_bytes:
        raise MasterError(f"{path.name} is too large ({size / 1e6:.1f} MB; limit {max_bytes / 1e6:.0f} MB)")
    try:
        check_zip_container(path)
    except UnsupportedFileError as exc:
        raise MasterError(str(exc)) from exc
    data = path.read_bytes()
    try:
        prs = _open_empty(data)
        layouts = all_layouts(prs)
        if not prs.slide_masters or not prs.slide_masters[0].slide_layouts:
            raise MasterError(f"{path.name} has no slide layouts")
        matches = _match_layouts(prs)
        sample = _ContentLayout(prs, matches)
        fonts, references = _template_fonts(prs, sample)
        return MasterFile(
            filename=path.name,
            data=data,
            aspect_ratio=_aspect_ratio(prs.slide_width / prs.slide_height),
            colors=_template_colors(prs, sample),
            fonts=fonts,
            font_references=references,
            layout_names=tuple(layout.name for layout in layouts),
            layouts=matches,
        )
    except MasterError:
        raise
    except Exception as exc:  # damaged XML, missing parts, ...
        raise MasterError(f"Could not read {path.name}: {exc}") from exc


def all_layouts(prs: Any) -> list[Any]:
    """The layouts of all slide masters, in the order PowerPoint shows them."""
    return [layout for master in prs.slide_masters for layout in master.slide_layouts]


# ----------------------------------------------------------------------------------- opening the file ----


def _open_empty(data: bytes) -> Any:
    part = Package.open(io.BytesIO(data)).main_document_part
    if part._content_type not in (CT.PML_PRESENTATION_MAIN, CT.PML_TEMPLATE_MAIN):
        raise MasterError("only .potx and .pptx files without macros are supported")
    part._content_type = CT.PML_PRESENTATION_MAIN  # a deck, not a template
    prs = part.presentation
    _remove_slides(prs)
    for layout in all_layouts(prs):
        _number_placeholders(layout)
    return prs


def _number_placeholders(layout: Any) -> None:
    """Make placeholder indexes unique, with 0 for the title. LibreOffice writes 0 for all of them.

    Slides find the placeholder they inherit from by this index.
    """
    fields = [ph._element.ph for ph in layout.placeholders]
    present = {f.idx for f in fields}
    free = (i for i in itertools.count(1) if i not in present)
    title = next((f for f in fields if f.type in TITLES), None)
    if title is not None:
        title.idx = 0
    used = {0}
    for f in fields:
        if f is title:
            continue
        if f.idx in used:
            f.idx = next(free)
        used.add(f.idx)


def _remove_slides(prs: Any) -> None:
    """Remove the sample slides and everything that refers to them.

    A slide that is still referenced somewhere would be saved under the same name as a new one, and PowerPoint
    reports such files as damaged.
    """
    root = prs.part._element
    for element in root.findall(qn("p:custShowLst")):
        root.remove(element)
    for extension in root.findall(f"{qn('p:extLst')}/{qn('p:ext')}"):
        if any(etree.QName(child).localname == "sectionLst" for child in extension):
            extension.getparent().remove(extension)
    extensions = root.find(qn("p:extLst"))
    if extensions is not None and len(extensions) == 0:
        root.remove(extensions)

    slide_ids = root.find(qn("p:sldIdLst"))
    if slide_ids is not None:
        for slide_id in list(slide_ids):
            slide_ids.remove(slide_id)
    _drop_relationships(
        prs.part, lambda reltype: reltype == RT.SLIDE or _name(reltype) in _OBSOLETE_RELATIONSHIPS
    )

    for master in prs.slide_masters:  # buttons that jump to a sample slide
        for part in (master.part, *(layout.part for layout in master.slide_layouts)):
            dropped = _drop_relationships(part, lambda reltype: reltype == RT.SLIDE)
            for link in part._element.xpath(".//a:hlinkClick | .//a:hlinkHover"):
                if link.get(qn("r:id")) in dropped:
                    link.getparent().remove(link)

    # The preview picture and the statistics (which contain the slide titles) also show the sample slides.
    _drop_relationships(prs.part.package, lambda reltype: reltype in (RT.THUMBNAIL, RT.EXTENDED_PROPERTIES))


def _drop_relationships(source: Any, matches: Callable[[str], bool]) -> set[str]:
    relationships = source._rels
    dropped = {rel_id for rel_id, rel in relationships.items() if matches(rel.reltype)}
    for rel_id in dropped:
        relationships.pop(rel_id)
    return dropped


def _name(reltype: str) -> str:
    return reltype.rsplit("/", 1)[-1]


# -------------------------------------------------------------------------------------------- theme ----


def color_slots(master: Any) -> dict[str, str]:
    """Theme color as slides refer to it (``tx1``) -> slot in the theme (``dk1``); dark designs swap them."""
    mapping = master._element.find(qn("p:clrMap"))
    default = {"bg1": "lt1", "tx1": "dk1", "bg2": "lt2", "tx2": "dk2"}
    return {
        name: (mapping.get(name) if mapping is not None else None) or default.get(name, name)
        for name in SCHEME_COLORS.values()
    }


def scheme_colors(master: Any) -> dict[str, str]:
    """The theme's colors (``#RRGGBB``) by template role."""
    scheme = _theme(master).find(f".//{qn('a:clrScheme')}")
    slots = color_slots(master)
    return {
        role: value
        for role, name in SCHEME_COLORS.items()
        if (value := _hex(scheme.find(qn(f"a:{slots[name]}"))))
    }


class _ContentLayout:
    """The layout of ordinary content slides. It shows which styles the designers really use for them."""

    def __init__(self, prs: Any, matches: dict[str, int]):
        kind = next((k for k in ("title_content", "two_content", "title_only") if k in matches), None)
        self.layout = prs.slide_masters[0].slide_layouts[matches[kind] if kind else 0]
        self.title = title_placeholder(self.layout)
        areas = content_placeholders(self.layout, prs.slide_width, prs.slide_height)
        self.body = areas[0] if areas else None


def _template_colors(prs: Any, sample: _ContentLayout) -> dict[str, str]:
    """The colors that a content slide really has. Those the theme does not define are derived from them."""
    master = prs.slide_masters[0]
    colors = scheme_colors(master)
    text = _text_color(sample.body, colors) or colors.get("text", "#000000")
    background = _background_color(sample.layout, colors) or _background_color(master, colors)
    muted = mix(text, background or text, 0.35)
    if background is None or contrast(text, background) < _DISTINCT:
        # A picture, or a shape behind the text. The text is made to be readable there, so go by its color.
        background = _most_readable(("#FFFFFF", "#000000"), text)
        muted = text
    heading = _text_color(sample.title, colors) or text
    if contrast(text, colors.get("surface_alt", text)) < _READABLE:
        colors["surface_alt"] = mix(background, text, 0.07)
    return colors | {
        "text": text,
        "background": background,
        "title": heading if contrast(heading, background) >= _DISTINCT else text,
        "text_light": muted if contrast(muted, background) >= _READABLE else text,
        "surface": background,
        "on_accent": _most_readable((background, text, "#FFFFFF", "#000000"), colors.get("accent1", text)),
    }


def _text_color(placeholder: Any | None, colors: dict[str, str]) -> str | None:
    fill = text_fill(placeholder) if placeholder is not None else None
    return _resolve(fill, colors)


def _background_color(container: Any, colors: dict[str, str]) -> str | None:
    """Plain background of a layout or slide master; ``None`` for pictures, gradients and inherited ones."""
    background = container._element.find(f"{qn('p:cSld')}/{qn('p:bg')}")
    if background is None or len(background) == 0:
        return None
    if background[0].tag == qn("p:bgRef"):
        return _resolve(background[0], colors)
    return _resolve(background[0].find(qn("a:solidFill")), colors)


def _resolve(fill: Any | None, colors: dict[str, str]) -> str | None:
    """``#RRGGBB`` for an element that contains a color, which may refer to the theme."""
    if fill is None or len(fill) == 0:
        return None
    name = fill[0].get("val")
    role = next((role for role, scheme_name in SCHEME_COLORS.items() if scheme_name == name), None)
    return colors.get(role) if role else _hex(fill)


def _most_readable(candidates: Iterable[str], background: str) -> str:
    """The first candidate that is readable on *background*, or else the best one."""
    options = list(candidates)
    readable = (c for c in options if contrast(c, background) >= _READABLE)
    return next(readable, max(options, key=lambda c: contrast(c, background)))


def _hex(slot: Any) -> str | None:
    if slot is None or len(slot) == 0:
        return None
    value = slot[0].get("lastClr") or slot[0].get("val") or ""  # lastClr: a system color such as "windowText"
    return f"#{value.upper()}" if re.fullmatch(r"[0-9A-Fa-f]{6}", value) else None


def _theme(master: Any) -> Any:
    return parse_xml(master.part.part_related_by(RT.THEME).blob)


def _template_fonts(prs: Any, sample: _ContentLayout) -> tuple[dict[str, dict[str, Any]], dict[str, str]]:
    """Fonts by role, and the names to write into slides: a theme font reference or an explicit font."""
    scheme = _theme(prs.slide_masters[0]).find(f".//{qn('a:fontScheme')}")
    fonts: dict[str, dict[str, Any]] = {}
    references: dict[str, str] = {}
    for role, placeholder, theme_font, reference in (
        ("heading", sample.title, "a:majorFont", "+mj-lt"),
        ("body", sample.body, "a:minorFont", "+mn-lt"),
    ):
        explicit = _explicit_font(placeholder) if placeholder is not None else None
        name = explicit or scheme.find(f"{qn(theme_font)}/{qn('a:latin')}").get("typeface")
        fonts[role] = {"name": name} if name else {}
        references[role] = explicit or reference
        if placeholder is not None:
            fonts[role] |= {
                "size": min(max(font_size(placeholder, 0), 5), 120),
                "bold": run_attribute(placeholder, 0, "b") in ("1", "true"),
                "italic": run_attribute(placeholder, 0, "i") in ("1", "true"),
            }
    return fonts, references


def _explicit_font(placeholder: Any) -> str | None:
    """The font of a placeholder, if it is not one of the theme fonts (``+mn-lt``)."""
    for style in level_styles(placeholder, 0):
        latin = style.find(f"{qn('a:defRPr')}/{qn('a:latin')}")
        if latin is not None and (name := latin.get("typeface")):
            return None if name.startswith("+") else str(name)
    return None


def _aspect_ratio(ratio: float) -> str:
    for name, value in _ASPECT_RATIOS.items():
        if abs(ratio / value - 1) < 0.01:
            return name
    return f"{ratio:.2f}:1"


# ----------------------------------------------------------------------------------- reading layouts ----


def placeholder_box(placeholder: Any) -> Box | None:
    """Position of a layout or slide placeholder, inherited if necessary."""
    values = (placeholder.left, placeholder.top, placeholder.width, placeholder.height)
    return None if None in values else Box(*values)


def title_placeholder(layout: Any) -> Any | None:
    return next((ph for ph in layout.placeholders if ph.placeholder_format.type in TITLES), None)


def content_placeholders(layout: Any, slide_width: int, slide_height: int) -> list[Any]:
    """The main content areas from left to right, without small text fields such as subtitles or sources."""
    large = [
        ph
        for ph in layout.placeholders
        if ph.placeholder_format.type in _CONTENT_TYPES
        and not _is_vertical(ph)
        and (box := placeholder_box(ph)) is not None
        and box.width >= slide_width * 0.2
        and box.height >= slide_height * 0.25
    ]
    objects = [ph for ph in large if ph.placeholder_format.type == PP_PLACEHOLDER.OBJECT]
    return sorted(objects or large, key=lambda ph: (ph.left, ph.top))


def text_placeholders(layout: Any) -> list[Any]:
    """Placeholders that only hold text, e.g. for a subtitle or a column heading."""
    return [
        ph
        for ph in layout.placeholders
        if ph.placeholder_format.type in _TEXT_TYPES
        and not _is_vertical(ph)
        and placeholder_box(ph) is not None
    ]


def _is_vertical(placeholder: Any) -> bool:
    return bool(placeholder._element.ph.orient == "vert")


def _match_layouts(prs: Any) -> dict[str, int]:
    """Find the layouts of the first slide master to use for each kind of slide.

    PowerPoint's own layout type is the most reliable sign, then the layout's name, then its placeholders.
    """
    width, height = prs.slide_width, prs.slide_height
    candidates = [_Candidate(i, la, width, height) for i, la in enumerate(prs.slide_masters[0].slide_layouts)]
    # Layouts with e.g. a picture placeholder come last, because it would stay empty.
    candidates.sort(key=lambda c: c.has_special_fields)
    found: dict[str, int] = {}
    for matches in (_Candidate.matches_type, _Candidate.matches_name, _Candidate.matches_structure):
        for kind in LAYOUT_KINDS:
            if kind in found:
                continue
            suitable = [c for c in candidates if c.index not in found.values() and matches(c, kind)]
            if suitable:  # the first one, unless others have much more room for the content
                enough = max(c.room for c in suitable) * 0.6 if kind in _CONTENT_AREAS else 0
                found[kind] = next(c.index for c in suitable if c.room >= enough)
    return {kind: found[kind] for kind in LAYOUT_KINDS if kind in found}


class _Candidate:
    """What is known about a layout when looking for the best one."""

    def __init__(self, index: int, layout: Any, slide_width: int, slide_height: int):
        self.index = index
        self.type = layout._element.get("type")
        # "1_Title Slide" is what PowerPoint calls a copy.
        self.name = re.sub(r"[\W_]+", " ", layout.name).casefold()
        types = [ph.placeholder_format.type for ph in layout.placeholders]
        self.types = [t for t in types if t not in _FURNITURE]
        self.has_title = title_placeholder(layout) is not None
        self.areas = [
            box
            for ph in content_placeholders(layout, slide_width, slide_height)
            if (box := placeholder_box(ph))
        ]
        self.room = sum(box.width * box.height for box in self.areas)
        self.has_special_fields = any(t not in TITLES | _TEXT_TYPES | _CONTENT_TYPES for t in self.types)

    def _suits(self, kind: str) -> bool:
        """Layouts are often changed after they were copied, so type and name alone are not enough."""
        return (self.has_title or kind == "blank") and len(self.areas) >= _CONTENT_AREAS.get(kind, 0)

    def matches_type(self, kind: str) -> bool:
        return self.type in _LAYOUT_TYPES[kind] and self._suits(kind)

    def matches_name(self, kind: str) -> bool:
        return _LAYOUT_NAMES[kind].search(self.name) is not None and self._suits(kind)

    def matches_structure(self, kind: str) -> bool:
        if kind == "blank":
            return not self.types
        if not self._suits(kind):
            return False
        if kind == "title_slide":
            return PP_PLACEHOLDER.CENTER_TITLE in self.types or (
                PP_PLACEHOLDER.SUBTITLE in self.types and not self.areas
            )
        if kind == "title_content":
            return len(self.areas) == 1
        if kind == "two_content":
            return len(self.areas) == 2 and self.areas[0].right <= self.areas[1].left
        if kind == "title_only":
            return len(self.types) == 1
        return False  # nothing else tells a section header or a comparison apart


# ------------------------------------------------------------------------------------- text styles ----


def level_styles(layout_placeholder: Any, level: int) -> Iterator[Any]:
    """The ``lvlNpPr`` elements that apply to text in a layout placeholder, most specific first."""
    tag = qn(f"a:lvl{level + 1}pPr")
    master = layout_placeholder.part.slide_master
    is_title = layout_placeholder.placeholder_format.type in TITLES
    lists = [
        ph._element.find(f"{qn('p:txBody')}/{qn('a:lstStyle')}")
        for ph in (layout_placeholder, layout_placeholder._base_placeholder)
        if ph is not None
    ]
    style = "p:titleStyle" if is_title else "p:bodyStyle"
    lists.append(master._element.find(f"{qn('p:txStyles')}/{qn(style)}"))
    for styles in lists:
        found = styles.find(tag) if styles is not None else None
        if found is not None:
            yield found


def run_attribute(layout_placeholder: Any, level: int, name: str) -> str | None:
    """An inherited character property such as ``sz`` (size) or ``b`` (bold)."""
    for style in level_styles(layout_placeholder, level):
        run = style.find(qn("a:defRPr"))
        if run is not None and run.get(name) is not None:
            return str(run.get(name))
    return None


def font_size(layout_placeholder: Any, level: int) -> float:
    return int(run_attribute(layout_placeholder, level, "sz") or 1800) / 100


def text_fill(layout_placeholder: Any) -> Any | None:
    """The inherited text color of a placeholder as XML, or ``None`` for the default."""
    for style in level_styles(layout_placeholder, 0):
        fill = style.find(f"{qn('a:defRPr')}/{qn('a:solidFill')}")
        if fill is not None:
            return fill
    return None


def has_bullet(layout_placeholder: Any, level: int) -> bool:
    for style in level_styles(layout_placeholder, level):
        if style.find(qn("a:buNone")) is not None:
            return False
        if any(style.find(qn(tag)) is not None for tag in ("a:buChar", "a:buAutoNum", "a:buBlip")):
            return True
    return False
