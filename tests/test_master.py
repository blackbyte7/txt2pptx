"""Templates that are PowerPoint files: a company's own slide master."""

import json
import logging
import zipfile

import pytest
from lxml import etree
from pptx import Presentation
from pptx.enum.dml import MSO_THEME_COLOR
from pptx.enum.shapes import PP_PLACEHOLDER
from pptx.oxml.ns import qn
from pptx.util import Inches, Pt

from tests.helpers import MASTER_BOXES, MASTER_COLORS, write_master
from txt2pptx import loaders
from txt2pptx.cli import main
from txt2pptx.master import MasterError, load_master
from txt2pptx.master_generator import create_generator
from txt2pptx.pipeline import GenerationOptions, PresentationService
from txt2pptx.pptx_generator import PPTXGenerator
from txt2pptx.schemas import PresentationOutline
from txt2pptx.templates import TemplateManager, UnknownTemplateError

BULLETS = {"element_type": "text", "bullet_points": ["First", "Second"]}
CHART = {
    "element_type": "chart",
    "title": "Units",
    "categories": ["a", "b"],
    "series": [{"name": "s", "values": [1, 2]}],
}


@pytest.fixture
def templates(tmp_path):
    path = tmp_path / "templates"
    path.mkdir()
    return path


@pytest.fixture
def render(templates, tmp_path):
    """Render *slides* with the template "acme" and return the saved deck and the warnings."""

    def _render(*slides, overrides=None):
        if not any(templates.iterdir()):
            write_master(templates / "acme.potx")
        template = TemplateManager(templates).customize("acme", overrides)
        outline = PresentationOutline.model_validate({"slides": list(slides)})
        path = tmp_path / "deck.pptx"
        result = create_generator(template).save(outline, path)
        return Presentation(str(path)), result.warnings

    return _render


def _slide(*elements, **values):
    return {"title": "Title", "content_elements": list(elements), **values}


def _inches(shape):
    return tuple(round(v / 914400, 2) for v in (shape.left, shape.top, shape.width, shape.height))


def _edit(path, change):
    """Apply *change* to a master file, keeping its content type."""
    data = {}
    with zipfile.ZipFile(path) as archive:
        for name in archive.namelist():
            data[name] = change(name, archive.read(name))
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as archive:
        for name, content in data.items():
            archive.writestr(name, content)


# ---------------------------------------------------------------------------------- finding files ----


def test_master_is_listed_with_its_own_design(templates):
    write_master(templates / "acme.potx")
    manager = TemplateManager(templates)
    assert {"professional", "acme"} <= set(manager.names())
    info = next(t for t in manager.list_templates() if t.name == "acme")
    assert info.aspect_ratio == "16:9" and "acme.potx" in info.description
    assert info.colors["accent2"] == "#" + MASTER_COLORS["accent2"]
    assert info.colors["surface_alt"] == "#" + MASTER_COLORS["lt2"]
    fonts = manager.get("acme").fonts
    assert (fonts.heading.name, fonts.heading.size, fonts.body.name, fonts.body.size) == (
        "Georgia",
        30,
        "Verdana",
        24,
    )


def test_pptx_works_and_other_files_are_ignored(templates, caplog):
    write_master(templates / "acme.pptx")
    write_master(templates / "both.potx")
    write_master(templates / "both.pptx")
    (templates / "~$acme.pptx").write_bytes(b"lock file of PowerPoint")
    (templates / "notes.txt").write_text("x")
    with caplog.at_level(logging.WARNING):
        names = set(TemplateManager(templates).names())
    assert names - set(TemplateManager().names()) == {"acme", "both"}
    assert "both.pptx" in caplog.text and "~$acme" not in caplog.text


def test_unusable_files_are_skipped_with_a_reason(templates, monkeypatch):
    (templates / "text.potx").write_text("not a zip file")
    write_master(templates / "macros.potx")
    _edit(
        templates / "macros.potx",
        lambda name, data: data.replace(
            b"vnd.openxmlformats-officedocument.presentationml.template.main",
            b"vnd.ms-powerpoint.presentation.macroEnabled.main",
        ),
    )
    write_master(templates / "damaged.potx")
    _edit(
        templates / "damaged.potx", lambda name, data: b"<broken" if name == "ppt/presentation.xml" else data
    )
    write_master(templates / "large.potx")
    with (templates / "large.potx").open("ab") as file:
        file.write(bytes(200_000))
    manager = TemplateManager(templates, max_master_bytes=150_000)
    assert manager.names() == TemplateManager().names()
    for name, reason in {
        "text": "not a valid Office document",
        "macros": "without macros",
        "damaged": "Could not read damaged.potx",
        "large": "too large",
    }.items():
        with pytest.raises(UnknownTemplateError, match=reason) as error:
            manager.get(name)
        assert str(templates) not in str(error.value)  # shown to MCP clients


def test_decompression_bombs_are_rejected(templates, monkeypatch):
    path = write_master(templates / "acme.potx")
    monkeypatch.setattr(loaders, "MAX_UNCOMPRESSED_BYTES", 10_000)
    with pytest.raises(MasterError, match="decompression bomb"):
        load_master(path)


def test_requests_cannot_choose_the_file(templates, tmp_path):
    write_master(templates / "acme.potx")
    manager = TemplateManager(templates)
    other = str(write_master(tmp_path / "other.potx"))
    for key in ("master", "_master"):
        assert manager.customize("professional", {key: other}).master is None
        assert manager.customize("acme", {key: other}).master.filename == "acme.potx"


# ---------------------------------------------------------------------------------------- mapping ----


def _mapping(path):
    master = load_master(path)
    return {kind: master.layout_names[index] for kind, index in master.layouts.items()}


def test_layouts_are_recognized_by_type(templates):
    assert _mapping(write_master(templates / "a.potx")) == {
        "title_slide": "Title Slide",
        "title_content": "Title and Content",
        "section_header": "Section Header",
        "two_content": "Two Content",
        "comparison": "Comparison",
        "title_only": "Title Only",
        "blank": "Blank",
    }


def test_layouts_are_recognized_by_name_or_placeholders(templates):
    names = {
        "Title Slide": "1_Titelfolie",
        "Section Header": "Kapiteltrenner blau",
        "Title and Content": "Purple",  # only the placeholders tell what the following are
        "Two Content": "Orange",
        "Title Only": "Green",
        "Blank": "Yellow",
        "Comparison": "Vergleich",
    }
    found = _mapping(write_master(templates / "a.potx", rename=names))
    assert found == {
        "title_slide": "1_Titelfolie",
        "section_header": "Kapiteltrenner blau",
        "title_content": "Purple",
        "two_content": "Orange",
        "title_only": "Green",
        "blank": "Yellow",
        "comparison": "Vergleich",
    }


def test_json_file_overrides_the_mapping(templates, render):
    write_master(templates / "acme.potx")
    settings = {"description": "Our look", "layouts": {"section_header": "title slide ", "title_only": 0}}
    (templates / "acme.json").write_text(json.dumps(settings))
    assert TemplateManager(templates).get("acme").description == "Our look"
    deck, warnings = render({"title": "Part", "slide_type": "section"}, _slide(layout="title_only"))
    assert [s.slide_layout.name for s in deck.slides] == ["Title Slide", "Title Slide"]
    assert warnings == []


@pytest.mark.parametrize(
    ("settings", "reason"),
    [
        ('{"layouts": {"title_only": "Nope"}}', "no layout 'Nope'. Available: 0 = 'Title Slide'"),
        ('{"layouts": {"title_only": 99}}', "no layout number 99"),
        ('{"layouts": {"chapter": 1}}', "unknown kind 'chapter'"),
        ('{"aspect_ratio": "4:3"}', "defined by acme.potx"),
        ('{"colors": {"accent1": "red"}}', "invalid color"),
        ("{", "not valid JSON"),
        ("[1]", "top level"),
    ],
)
def test_mistakes_in_the_json_file_are_explained(templates, settings, reason):
    write_master(templates / "acme.potx")
    (templates / "acme.json").write_text(settings)
    with pytest.raises(UnknownTemplateError) as error:
        TemplateManager(templates).get("acme")
    assert reason in str(error.value)
    if settings.startswith('{"'):  # the same as an override in a request
        (templates / "acme.json").unlink()
        with pytest.raises(ValueError, match="Invalid template customization"):
            TemplateManager(templates).customize("acme", json.loads(settings))


def test_missing_layouts_are_replaced_with_one_warning(templates, render):
    write_master(templates / "acme.potx", drop=["Section Header", "Two Content", "Comparison"])
    section = {"title": "Part", "slide_type": "section", "subtitle": "One"}
    deck, warnings = render(section, section, _slide(BULLETS, CHART))
    assert [s.slide_layout.name for s in deck.slides] == ["Title Slide", "Title Slide", "Title and Content"]
    assert len(warnings) == 2
    assert "Slide 1: acme.potx has no 'section_header' layout; using 'Title Slide'" in warnings[0]
    assert "two_content" in warnings[1]


# -------------------------------------------------------------------------------------- rendering ----


def test_sample_slides_leave_no_traces(render, tmp_path):
    deck, _ = render(_slide(BULLETS))
    assert len(deck.slides) == 1
    with zipfile.ZipFile(tmp_path / "deck.pptx") as archive:
        names = archive.namelist()
        content = {name: archive.read(name) for name in names}
    assert len(names) == len(set(names))  # PowerPoint calls such files damaged
    assert [n for n in names if n.startswith("ppt/slides/slide")] == ["ppt/slides/slide1.xml"]
    assert not any(b"Sample" in data for data in content.values())
    assert b"sectionLst" not in content["ppt/presentation.xml"]
    assert b"presentation.main+xml" in content["[Content_Types].xml"]
    assert "docProps/thumbnail.jpeg" not in names
    assert deck.core_properties.last_modified_by == "txt2pptx"


def test_text_goes_into_placeholders_and_inherits_their_style(render):
    deck, warnings = render(
        {"title": "Cover", "subtitle": "Sub", "slide_type": "title"},
        _slide(BULLETS),
        _slide(BULLETS, BULLETS),
    )
    assert warnings == []
    for slide, layout, texts in zip(
        deck.slides,
        ("Title Slide", "Title and Content", "Two Content"),
        (["Cover", "Sub"], ["Title", "First\nSecond"], ["Title", "First\nSecond", "First\nSecond"]),
        strict=True,
    ):
        assert slide.slide_layout.name == layout
        text = {
            ph.placeholder_format.idx: ph
            for ph in slide.placeholders
            if ph.placeholder_format.idx in range(10)
        }
        assert [ph.text_frame.text for ph in text.values()] == texts
        for idx, ph in text.items():
            assert _inches(ph) == MASTER_BOXES[layout][idx]
            assert ph._element.spPr.find(qn("a:xfrm")) is None  # inherited, so it follows the master
            for run in (r for p in ph.text_frame.paragraphs for r in p.runs):
                assert (run.font.size, run.font.name, run.font.bold) == (None, None, None)
                assert run._r.rPr is None or run._r.rPr.find(qn("a:solidFill")) is None
        assert not any(shape.name == "Accent Bar" for shape in slide.shapes)


def test_slide_number_appears_on_content_slides(render):
    deck, _ = render({"title": "Cover", "slide_type": "title"}, _slide(BULLETS))
    numbers = [
        [ph for ph in slide.placeholders if ph.placeholder_format.type == PP_PLACEHOLDER.SLIDE_NUMBER]
        for slide in deck.slides
    ]
    assert [len(n) for n in numbers] == [0, 1]
    assert _inches(numbers[1][0]) == (11.4, 6.8, 1.0, 0.4)
    assert numbers[1][0]._element.find(f".//{qn('a:fld')}/{qn('a:t')}").text == "2"


def test_charts_and_tables_take_the_place_of_a_placeholder(render):
    table = {"element_type": "table", "headers": ["k", "v"], "rows": [[f"row {i}", i] for i in range(40)]}
    deck, warnings = render(_slide(BULLETS, CHART), _slide(table))
    chart = next(s for s in deck.slides[0].shapes if s.has_chart)
    assert _inches(chart) == MASTER_BOXES["Two Content"][2]
    assert chart.chart.plots[0].series[0].format.fill.fore_color.theme_color == MSO_THEME_COLOR.ACCENT_1
    assert len(deck.slides) > 2 and "continues on the next slide" in warnings[0]
    left, top, width, height = MASTER_BOXES["Title and Content"][1]
    for slide in list(deck.slides)[1:]:
        shape = next(s for s in slide.shapes if s.has_table)
        x, y, w, h = _inches(shape)
        assert x >= left and y >= top and x + w <= left + width and y + h <= top + height + 0.01
        assert slide.slide_layout.name == "Title and Content"
        for ph in slide.placeholders:
            assert ph.text_frame.text.strip()  # no empty "Click to add text"


def test_three_elements_share_the_content_area(render):
    deck, _ = render(_slide(BULLETS, CHART, {"element_type": "image_placeholder", "description": "x"}))
    slide = deck.slides[0]
    assert slide.slide_layout.name == "Title Only"
    left, top, width, height = MASTER_BOXES["Title and Content"][1]
    for shape in (s for s in slide.shapes if not s.is_placeholder):
        x, y, w, h = _inches(shape)
        assert x >= left and y >= top and x + w <= left + width + 0.02 and y + h <= top + height + 0.02


def test_long_text_is_reduced_to_fit(render):
    long = {"element_type": "text", "bullet_points": ["A long bullet point with many words " * 3] * 9}
    deck, _ = render(_slide(long, title="A title that is far too long for one line " * 4))
    title, body = deck.slides[0].shapes.title, deck.slides[0].placeholders[1]
    assert Pt(18) <= title.text_frame.paragraphs[0].runs[0].font.size < Pt(30)
    assert Pt(8) <= body.text_frame.paragraphs[0].runs[0].font.size < Pt(24)


def test_comparison_headings_use_their_fields(render):
    left, right = ({**BULLETS, "title": title} for title in ("Pro", "Con"))
    deck, _ = render(_slide(left, right, layout="comparison"))
    texts = {ph.placeholder_format.idx: ph.text_frame.text for ph in deck.slides[0].placeholders}
    assert {k: v for k, v in texts.items() if k < 10} == {
        0: "Title",
        1: "Pro",
        2: "First\nSecond",
        3: "Con",
        4: "First\nSecond",
    }


def test_content_subtitle_and_blank_layout(render):
    deck, _ = render(_slide(BULLETS, subtitle="In EUR"), _slide(CHART, layout="blank"))
    subtitle = next(s for s in deck.slides[0].shapes if s.name == "Subtitle")
    title, body = deck.slides[0].shapes.title, deck.slides[0].placeholders[1]
    assert title.top + title.height <= subtitle.top
    assert subtitle.top + subtitle.height <= body.top + 1
    box = next(s for s in deck.slides[1].shapes if s.name == "Title")
    assert box.text_frame.text == "Title" and _inches(box) == MASTER_BOXES["Title and Content"][0]


def test_covers_with_charts_use_a_content_layout(render):
    deck, warnings = render(_slide(CHART, slide_type="section", subtitle="Sub"))
    assert deck.slides[0].slide_layout.name == "Title and Content"
    assert "more content than a 'section_header' layout" in warnings[0]


def test_cover_without_a_field_for_the_subtitle(templates, render):
    write_master(templates / "acme.potx")
    (templates / "acme.json").write_text('{"layouts": {"title_slide": "Title Only"}}')
    deck, _ = render({"title": "Cover", "subtitle": "Sub", "slide_type": "title"})
    subtitle = next(s for s in deck.slides[0].shapes if s.name == "Subtitle")
    title = deck.slides[0].shapes.title
    assert subtitle.text_frame.text == "Sub" and subtitle.top >= title.top + title.height


def test_bullets_start_at_the_first_level_that_has_them(templates, render):
    """Many company masters use level 1 for plain text and level 2 for bullets."""
    path = write_master(templates / "acme.potx")

    def plain_first_level(name, data):
        if name != "ppt/slideMasters/slideMaster1.xml":
            return data
        root = etree.fromstring(data)
        level = root.find(f".//{qn('p:bodyStyle')}/{qn('a:lvl1pPr')}")
        level.replace(level.find(qn("a:buChar")), etree.Element(qn("a:buNone")))
        return etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)

    _edit(path, plain_first_level)
    deck, _ = render(_slide({**BULLETS, "title": "Heading"}))
    paragraphs = deck.slides[0].placeholders[1].text_frame.paragraphs
    assert [(p.text, p.level) for p in paragraphs] == [("Heading", 0), ("First", 1), ("Second", 1)]


def test_explicit_colors_of_a_dark_design_are_respected(templates, render):
    """Some masters set colors directly and leave the theme at black on white."""
    path = write_master(templates / "acme.potx", colors={"dk1": "000000", "lt1": "FFFFFF"})

    def dark(name, data):
        if name != "ppt/slideMasters/slideMaster1.xml":
            return data
        root = etree.fromstring(data)
        background = root.find(f"{qn('p:cSld')}/{qn('p:bg')}")
        background.clear()
        properties = etree.SubElement(background, qn("p:bgPr"))
        etree.SubElement(etree.SubElement(properties, qn("a:solidFill")), qn("a:srgbClr"), val="102030")
        etree.SubElement(properties, qn("a:effectLst"))
        for fill in root.iterfind(f"{qn('p:txStyles')}//{qn('a:solidFill')}"):
            fill.clear()
            etree.SubElement(fill, qn("a:srgbClr"), val="F0F0F0")
        return etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)

    _edit(path, dark)
    colors = TemplateManager(templates).get("acme").colors
    assert (colors.background, colors.text, colors.title) == ("#102030", "#F0F0F0", "#F0F0F0")
    deck, _ = render(_slide(CHART, CHART, BULLETS))
    box = next(s for s in deck.slides[0].shapes if s.has_text_frame and "First" in s.text_frame.text)
    assert str(box.text_frame.paragraphs[0].runs[0].font.color.rgb) == "F0F0F0"


def test_files_saved_by_libreoffice(templates, render):
    """LibreOffice gives all placeholders of a layout the index 0."""
    path = write_master(templates / "acme.potx", samples=0)

    def without_indexes(name, data):
        if not name.startswith("ppt/slideLayouts/slideLayout"):
            return data
        root = etree.fromstring(data)
        for ph in root.iter(qn("p:ph")):
            ph.attrib.pop("idx", None)
        return etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)

    _edit(path, without_indexes)
    deck, warnings = render(_slide(BULLETS, BULLETS))
    slide = deck.slides[0]
    assert warnings == [] and slide.shapes.title.text_frame.text == "Title"
    boxes = [_inches(ph) for ph in slide.placeholders if "First" in ph.text_frame.text]
    assert boxes == [MASTER_BOXES["Two Content"][1], MASTER_BOXES["Two Content"][2]]


def test_overrides_change_the_theme(render):
    overrides = {"colors": {"accent1": "#0A0B0C", "title": "#123456"}, "font": {"body": "Tahoma"}}
    deck, _ = render(_slide(CHART), overrides=overrides)
    from pptx.opc.constants import RELATIONSHIP_TYPE as RT

    theme = etree.fromstring(deck.slide_master.part.part_related_by(RT.THEME).blob)
    assert theme.find(f".//{qn('a:accent1')}/{qn('a:srgbClr')}").get("val") == "0A0B0C"
    assert theme.find(f".//{qn('a:accent2')}/{qn('a:srgbClr')}").get("val") == MASTER_COLORS["accent2"]
    assert theme.find(f".//{qn('a:minorFont')}/{qn('a:latin')}").get("typeface") == "Tahoma"
    assert theme.find(f".//{qn('a:majorFont')}/{qn('a:latin')}").get("typeface") == "Georgia"
    title_style = deck.slide_master._element.find(f".//{qn('p:titleStyle')}")
    assert title_style.find(f".//{qn('a:schemeClr')}").get("val") == "tx2"


def test_font_size_override_keeps_the_proportions_of_the_levels(render):
    deck, _ = render(_slide(BULLETS), overrides={"fonts": {"body": {"size": 12, "bold": True}}})
    styles = deck.slide_master._element.find(f".//{qn('p:bodyStyle')}")
    runs = [level.find(qn("a:defRPr")) for level in styles][:3]
    assert [r.get("sz") for r in runs] == ["1200", "1050", "900"]
    assert {r.get("b") for r in runs} == {"1"}


def test_shapes_have_unique_ids(render):
    deck, _ = render(_slide(BULLETS, CHART), _slide(BULLETS, subtitle="x"))
    for slide in deck.slides:
        ids = [s.shape_id for s in slide.shapes]
        assert len(ids) == len(set(ids))


def test_plain_generator_refuses_masters(templates):
    write_master(templates / "acme.potx")
    generator = PPTXGenerator(TemplateManager(templates).get("acme"))
    with pytest.raises(TypeError, match="create_generator"):
        generator.build(PresentationOutline.model_validate({"slides": [_slide()]}))


# ------------------------------------------------------------------------------------- interfaces ----


def test_command_line(templates, tmp_path, sample_outline, monkeypatch, capsys):
    write_master(templates / "acme.potx")
    monkeypatch.setenv("TXT2PPTX_TEMPLATES_DIR", str(templates))
    monkeypatch.setenv("TXT2PPTX_LOG_DIR", "")
    assert main(["templates"]) == 0
    assert "acme" in capsys.readouterr().out
    outline = tmp_path / "outline.json"
    outline.write_text(json.dumps(sample_outline))
    assert main(["build", str(outline), "-t", "acme", "-o", "review.pptx"]) == 0
    assert "template acme" in capsys.readouterr().out
    deck = Presentation("review.pptx")
    assert len(deck.slides) == 5
    assert any(s.name == "Company Logo" for s in deck.slide_master.shapes)
    assert deck.slide_width == Inches(13.333)


@pytest.fixture
def service(settings, templates):
    write_master(templates / "acme.potx")
    settings.templates_dir = templates
    return PresentationService(settings)


@pytest.mark.anyio
async def test_mcp_server(service, sample_outline, templates):
    from mcp import Client

    from txt2pptx.mcp_server import create_server

    async with Client(create_server(service)) as client:
        listed = await client.call_tool("list_templates", {})
        assert "acme" in {t["name"] for t in listed.structured_content["result"]}
        result = await client.call_tool(
            "create_presentation", {"outline": sample_outline, "template": "acme"}
        )
        assert result.structured_content["template"] == "acme"
        resource = await client.read_resource("txt2pptx://templates/acme")
    definition = resource.contents[0].text
    assert json.loads(definition)["fonts"]["heading"]["name"] == "Georgia"
    assert templates.name not in definition


def test_web_ui(service, sample_outline):
    pytest.importorskip("gradio")
    from txt2pptx.ui import create_app

    app = create_app(service)
    choices = [c for b in app.blocks.values() for c in getattr(b, "choices", None) or []]
    assert "acme" in {value for _, value in choices}


def test_size_limit_is_the_upload_limit(settings, templates, monkeypatch):
    seen = []
    monkeypatch.setattr("txt2pptx.pipeline.TemplateManager", lambda directory, **kwargs: seen.append(kwargs))
    settings.max_upload_mb = 3
    PresentationService(settings)
    assert seen == [{"max_master_bytes": 3 * 1024 * 1024}]


def test_code_mode_says_that_layouts_are_not_used(service, monkeypatch, tmp_path):
    from txt2pptx import pipeline

    service.settings.enable_code_execution = True
    monkeypatch.setattr(service, "_llm", lambda options: None)
    code = type("Code", (), {"python_code": ""})()
    review = type("Review", (), {"is_safe": True, "warnings": []})()
    monkeypatch.setattr(pipeline, "generate_code", lambda *a, **k: code)
    monkeypatch.setattr(pipeline, "review_code", lambda *a, **k: review)
    monkeypatch.setattr(
        pipeline, "execute_presentation_code", lambda code, path, timeout: Presentation().save(str(path))
    )
    result = service.generate("text", GenerationOptions(template="acme", method="code"))
    assert any("not its layouts" in w for w in result.warnings)
