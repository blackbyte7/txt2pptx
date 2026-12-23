"""Test helpers that build small real documents."""

from __future__ import annotations

import io
import socket
from collections.abc import Collection, Mapping
from pathlib import Path
from typing import Any

from lxml import etree
from PIL import Image
from pptx import Presentation
from pptx.opc.constants import CONTENT_TYPE as CT
from pptx.opc.constants import RELATIONSHIP_TYPE as RT
from pptx.oxml import parse_xml
from pptx.oxml.ns import nsdecls, qn
from pptx.util import Inches


def write_text_pdf(path: Path, lines: list[str]) -> Path:
    """Write a minimal but valid single-page PDF containing *lines* of text."""
    ops = ["BT", "/F1 18 Tf", "72 720 Td", "22 TL"]
    for line in lines:
        escaped = line.replace("\\", "\\\\").replace("(", "\\(").replace(")", "\\)")
        ops.append(f"({escaped}) Tj T*")
    ops.append("ET")
    stream = "\n".join(ops).encode("latin-1")
    objects = [
        b"<< /Type /Catalog /Pages 2 0 R >>",
        b"<< /Type /Pages /Kids [3 0 R] /Count 1 >>",
        b"<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Contents 4 0 R "
        b"/Resources << /Font << /F1 5 0 R >> >> >>",
        b"<< /Length %d >>\nstream\n" % len(stream) + stream + b"\nendstream",
        b"<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>",
    ]
    out = bytearray(b"%PDF-1.4\n")
    offsets = []
    for number, body in enumerate(objects, start=1):
        offsets.append(len(out))
        out += b"%d 0 obj\n" % number + body + b"\nendobj\n"
    xref = len(out)
    out += b"xref\n0 %d\n0000000000 65535 f \n" % (len(objects) + 1)
    out += b"".join(b"%010d 00000 n \n" % o for o in offsets)
    out += b"trailer\n<< /Size %d /Root 1 0 R >>\nstartxref\n%d\n%%%%EOF\n" % (len(objects) + 1, xref)
    path.write_bytes(bytes(out))
    return path


def free_port() -> int:
    with socket.socket() as s:
        s.bind(("127.0.0.1", 0))
        return s.getsockname()[1]


MASTER_COLORS = {
    "dk1": "222222", "lt1": "FFFFFF", "dk2": "5B2A86", "lt2": "F1ECF6", "accent1": "5B2A86", "accent2": "E4572E",
    "accent3": "17BEBB", "accent4": "FFC914", "accent5": "2E282A", "accent6": "76B041",
}  # fmt: skip
# Layout -> placeholder index -> left, top, width, height in inches. Deliberately unlike the built-in templates.
_TITLE = (1.2, 0.5, 9.4, 0.9)
MASTER_BOXES: dict[str, dict[int, tuple[float, float, float, float]]] = {
    "Title Slide": {0: (1.2, 2.6, 9.0, 1.5), 1: (1.2, 4.3, 9.0, 0.9)},
    "Title and Content": {0: _TITLE, 1: (1.2, 2.0, 11.2, 4.3)},
    "Section Header": {0: (4.0, 2.6, 8.0, 1.5), 1: (4.0, 4.3, 8.0, 0.9)},
    "Two Content": {0: _TITLE, 1: (1.2, 2.0, 4.4, 4.3), 2: (6.0, 2.0, 6.4, 4.3)},
    "Comparison": {
        0: _TITLE,
        1: (1.2, 1.7, 5.4, 0.5),
        2: (1.2, 2.3, 5.4, 4.0),
        3: (7.0, 1.7, 5.4, 0.5),
        4: (7.0, 2.3, 5.4, 4.0),
    },
    "Title Only": {0: _TITLE},
    "Blank": {},
}


def write_master(
    path: Path,
    *,
    drop: Collection[str] = (),
    rename: Mapping[str, str] | None = None,
    samples: int = 2,
    colors: Mapping[str, str] | None = None,
) -> Path:
    """Write a small company master: logo, colors, fonts, own positions and sample slides.

    Layouts listed in *drop* are missing. Those in *rename* get another name and lose PowerPoint's layout type,
    like layouts that somebody added by hand.
    """
    prs = Presentation()
    prs.slide_width, prs.slide_height = Inches(13.333), Inches(7.5)
    master = prs.slide_master
    _write_company_theme(master.part.part_related_by(RT.THEME), {**MASTER_COLORS, **(colors or {})})
    title_style = master._element.find(f"{qn('p:txStyles')}/{qn('p:titleStyle')}/{qn('a:lvl1pPr')}")
    title_style.set("algn", "l")
    title_style.find(qn("a:defRPr")).set("sz", "3000")
    for level in master._element.find(f"{qn('p:txStyles')}/{qn('p:bodyStyle')}"):
        run = level.find(qn("a:defRPr"))
        run.set("sz", str(int(int(run.get("sz")) * 0.75)))  # 24, 21, 18, ... points

    logo = io.BytesIO()
    Image.new("RGB", (300, 100), "#E4572E").save(logo, "PNG")
    logo.seek(0)
    master.shapes._spTree.append(_logo(master, logo))
    for layout in list(prs.slide_layouts):
        if layout.name not in MASTER_BOXES or layout.name in drop:
            prs.slide_layouts.remove(layout)
            continue
        for ph in layout.placeholders:
            idx = ph.placeholder_format.idx
            if idx in MASTER_BOXES[layout.name]:
                _move(ph, MASTER_BOXES[layout.name][idx])
            elif idx == 12:  # slide number
                _move(ph, (11.4, 6.8, 1.0, 0.4))
    for ph in master.placeholders:
        if ph.placeholder_format.idx in (0, 1):
            _move(ph, MASTER_BOXES["Title and Content"][ph.placeholder_format.idx])
    for name, new_name in (rename or {}).items():
        layout = next(la for la in prs.slide_layouts if la.name == name)
        layout.name = new_name
        layout._element.attrib.pop("type", None)

    _add_samples(prs, samples)
    if path.suffix == ".potx":
        prs.part._content_type = CT.PML_TEMPLATE_MAIN
        prs.part.__dict__.pop("content_type", None)  # cached
    prs.save(str(path))
    return path


def _write_company_theme(part: Any, colors: Mapping[str, str]) -> None:
    root = parse_xml(part.blob)
    scheme = root.find(f".//{qn('a:clrScheme')}")
    for slot, color in colors.items():
        element = scheme.find(qn(f"a:{slot}"))
        element.clear()
        etree.SubElement(element, qn("a:srgbClr"), val=color)
    for tag, name in (("a:majorFont", "Georgia"), ("a:minorFont", "Verdana")):
        root.find(f".//{qn(tag)}/{qn('a:latin')}").set("typeface", name)
    part._blob = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)


def _logo(master: Any, image: io.BytesIO) -> Any:
    _, rel_id = master.part.get_or_add_image_part(image)
    return parse_xml(
        f'<p:pic {nsdecls("p", "a", "r")}><p:nvPicPr><p:cNvPr id="90" name="Company Logo"/><p:cNvPicPr/><p:nvPr/>'
        f'</p:nvPicPr><p:blipFill><a:blip r:embed="{rel_id}"/><a:stretch><a:fillRect/></a:stretch></p:blipFill>'
        f'<p:spPr><a:xfrm><a:off x="{Inches(11.2)}" y="{Inches(0.4)}"/><a:ext cx="{Inches(1.5)}" '
        f'cy="{Inches(0.5)}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:pic>'
    )


def _move(ph: Any, box: tuple[float, float, float, float]) -> None:
    ph.left, ph.top, ph.width, ph.height = map(Inches, box)


def _add_samples(prs: Any, count: int) -> None:
    """Sample slides in a section, one of which is the target of a button in the first layout."""
    for i in range(count):
        slide = prs.slides.add_slide(prs.slide_layouts[1])
        slide.shapes.title.text = f"Sample slide {i + 1}"
        slide.notes_slide.notes_text_frame.text = "Sample notes"
    if not count:
        return
    ids = "".join(f'<p14:sldId id="{s.slide_id}"/>' for s in prs.slides)
    extensions = parse_xml(
        f'<p:extLst {nsdecls("p")}><p:ext uri="{{521415D9-36F7-43E2-AB2F-B90AF26B5E84}}">'
        '<p14:sectionLst xmlns:p14="http://schemas.microsoft.com/office/powerpoint/2010/main">'
        '<p14:section name="Samples" id="{6A3C9A7C-2F0B-4F4A-9B57-0B2B7B0B1F11}">'
        f"<p14:sldIdLst>{ids}</p14:sldIdLst></p14:section></p14:sectionLst></p:ext></p:extLst>"
    )
    for old in prs.part._element.findall(qn("p:extLst")):
        prs.part._element.remove(old)
    prs.part._element.append(extensions)

    layout = prs.slide_layouts[0]
    rel_id = layout.part.relate_to(prs.slides[0].part, RT.SLIDE)
    title = next(ph for ph in layout.placeholders if ph.placeholder_format.idx == 0)
    title._element.xpath("./p:nvSpPr/p:cNvPr")[0].append(
        parse_xml(f'<a:hlinkClick {nsdecls("a", "r")} r:id="{rel_id}" action="ppaction://hlinksldjump"/>')
    )
