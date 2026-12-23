"""Generator tests against real python-pptx output (re-opened from disk)."""

import pytest
from pptx import Presentation
from pptx.enum.chart import XL_CHART_TYPE
from pptx.enum.dml import MSO_COLOR_TYPE, MSO_THEME_COLOR
from pptx.enum.shapes import PP_PLACEHOLDER
from pptx.oxml.ns import qn
from pptx.shapes.picture import Picture
from pptx.util import Inches

from txt2pptx.colors import contrast
from txt2pptx.images import ImageLibrary
from txt2pptx.layout import Box, count_lines, fit_font_size, grid_boxes, layout_table
from txt2pptx.pptx_generator import PPTXGenerator
from txt2pptx.schemas import ChartElement, PresentationOutline, TextElement
from txt2pptx.templates import TemplateManager


@pytest.fixture
def render(tmp_path):
    def _render(outline_dict, template="professional", images=(), **overrides):
        manager = TemplateManager()
        tpl = manager.customize(template, overrides or None)
        path = tmp_path / "deck.pptx"
        generator = PPTXGenerator(tpl, ImageLibrary(files=images))
        result = generator.save(PresentationOutline.model_validate(outline_dict), path)
        return Presentation(str(path)), result

    return _render


def _one_slide(*elements, **slide):
    return {"slides": [{"title": "x", **slide, "content_elements": list(elements)}]}


def _theme_colors(prs):
    """Slot name -> RGB hex of the deck's theme."""
    from lxml import etree
    from pptx.opc.constants import RELATIONSHIP_TYPE as RT

    theme = etree.fromstring(prs.slide_master.part.part_related_by(RT.THEME).blob)
    scheme = theme.find(f".//{qn('a:clrScheme')}")
    return {slot.tag.split("}")[1]: slot[0].get("val") for slot in scheme}


def _shapes_by_kind(slide):
    return {
        "charts": [s for s in slide.shapes if s.has_chart],
        "tables": [s for s in slide.shapes if s.has_table],
        "text": [s for s in slide.shapes if s.has_text_frame],
    }


def test_deck_structure(render, sample_outline):
    prs, result = render(sample_outline)
    assert result.warnings == []
    assert len(prs.slides) == 5
    assert prs.slide_width == Inches(13.333)
    assert prs.core_properties.title == "AI Testing 2026"
    assert prs.core_properties.author == "QA Team"

    title_slide = prs.slides[0]
    assert title_slide.shapes.title.text == "AI Testing in Practice"
    assert any("Reliability" in s.text_frame.text for s in title_slide.shapes if s.has_text_frame)

    assert prs.slides[1].notes_slide.notes_text_frame.text == "Set the stage."


def test_no_empty_placeholders_left(render, sample_outline):
    prs, _ = render(sample_outline)
    for slide in prs.slides:
        for ph in slide.placeholders:
            assert ph.has_text_frame and ph.text_frame.text.strip(), f"empty placeholder on {slide.slide_id}"


def test_placeholders_scaled_to_widescreen(render, sample_outline):
    prs, _ = render(sample_outline)
    for slide in prs.slides:
        for shape in slide.shapes:
            assert shape.left + shape.width <= prs.slide_width + Inches(0.01)


def test_template_is_written_into_the_theme(render, sample_outline):
    """Slides reference theme colors and fonts, so "Design > Variants" and new slides work in PowerPoint."""
    prs, _ = render(sample_outline, template="dark", colors={"accent1": "#FF5500"})
    theme = _theme_colors(prs)
    assert theme["lt1"] == "111827" and theme["accent1"] == "FF5500"
    assert prs.slides[1].follow_master_background
    run = prs.slides[1].placeholders[1].text_frame.paragraphs[0].runs[0]
    assert run.font.color.theme_color == MSO_THEME_COLOR.TEXT_1
    assert run.font.name == "+mn-lt"
    assert run._r.rPr.get("lang") == "en"


def test_chart_and_text_side_by_side(render, sample_outline):
    prs, _ = render(sample_outline)
    kinds = _shapes_by_kind(prs.slides[2])
    assert len(kinds["charts"]) == 1
    chart_shape = kinds["charts"][0]
    chart = chart_shape.chart
    assert chart.chart_type == XL_CHART_TYPE.COLUMN_CLUSTERED
    assert chart.has_legend  # two series
    assert [s.name for s in chart.plots[0].series] == ["Product A", "Product B"]
    bullet_box = next(s for s in kinds["text"] if "East leads A" in s.text_frame.text)
    assert bullet_box.left < chart_shape.left


def test_free_textbox_bullets_have_glyphs(render, sample_outline):
    prs, _ = render(sample_outline)
    box = next(s for s in prs.slides[2].shapes if s.has_text_frame and "East leads A" in s.text_frame.text)
    paragraphs = [p for p in box.text_frame.paragraphs if p.text in {"East leads A", "South leads B"}]
    assert paragraphs
    for p in paragraphs:
        assert p._p.pPr.find(qn("a:buChar")) is not None
    heading = next(p for p in box.text_frame.paragraphs if p.text == "Highlights")
    assert heading._p.pPr.find(qn("a:buNone")) is not None
    assert box.text_frame.paragraphs[0].text == "Highlights"  # no leading empty paragraph


def test_single_text_uses_body_placeholder(render, sample_outline):
    prs, _ = render(sample_outline)
    slide = prs.slides[1]
    bodies = [ph for ph in slide.placeholders if ph.placeholder_format.idx == 1]
    assert bodies and "non-deterministic" in bodies[0].text_frame.text
    assert bodies[0].text_frame.paragraphs[0].level == 0


def test_table_styling(render, sample_outline):
    prs, _ = render(sample_outline)
    table = _shapes_by_kind(prs.slides[3])["tables"][0].table
    header = table.cell(0, 0)
    assert header.text == "Region"
    assert header.fill.fore_color.theme_color == MSO_THEME_COLOR.ACCENT_1
    assert str(header.text_frame.paragraphs[0].runs[0].font.color.rgb) == "FFFFFF"
    assert table.cell(1, 1).text == "1,500"
    assert table.cell(2, 2).text == "950.5"


@pytest.mark.parametrize(
    "chart_type", ["bar", "column", "stacked_bar", "stacked_column", "line", "pie", "doughnut", "area"]
)
def test_every_chart_type_renders(render, chart_type):
    outline = {
        "slides": [{
            "title": "Chart",
            "content_elements": [{
                "element_type": "chart", "chart_type": chart_type, "categories": ["a", "b", "c"],
                "series": [{"name": "s1", "values": [1, 2.5, 3]}, {"name": "s2", "values": [3, 2, 1]}],
            }],
        }]
    }  # fmt: skip
    prs, result = render(outline)
    charts = _shapes_by_kind(prs.slides[0])["charts"]
    assert len(charts) == 1
    if chart_type in {"pie", "doughnut"}:
        assert len(charts[0].chart.plots[0].series) == 1
        assert any("one series" in w for w in result.warnings)
    else:
        assert not result.warnings


@pytest.mark.parametrize("template", ["professional", "creative", "minimal", "dark"])
def test_doughnut_labels_are_readable_on_their_slices(render, template):
    """Regression: dark labels on dark slices."""
    values = [40, 30, 15, 10, 5]
    chart = {"element_type": "chart", "chart_type": "doughnut", "categories": list("abcde"),
             "series": [{"name": "s", "values": values}]}  # fmt: skip
    prs, _ = render(_one_slide(chart), template=template)
    series = _shapes_by_kind(prs.slides[0])["charts"][0].chart.plots[0].series[0]
    colors = TemplateManager().get(template).colors
    roles = {MSO_THEME_COLOR.TEXT_1: colors.text, MSO_THEME_COLOR.BACKGROUND_1: colors.background}
    for i, slice_color in enumerate(colors.series_palette()[: len(values)]):
        label = series.points[i].data_label
        assert contrast(roles[label.font.color.theme_color], slice_color) >= 3
        assert label._dLbl.find(qn("c:showPercent")).get("val") == "1"
        assert label._dLbl.find(qn("c:showVal")).get("val") == "0"


def test_mismatched_series_is_padded_with_warning(render):
    outline = {"slides": [{"title": "x", "content_elements": [{
        "element_type": "chart", "categories": ["a", "b", "c"], "series": [{"name": "s", "values": [1]}]}]}]}  # fmt: skip
    prs, result = render(outline)
    assert any("had 1 values for 3 categories" in w for w in result.warnings)
    assert _shapes_by_kind(prs.slides[0])["charts"]


def test_long_table_continues_on_further_slides(render):
    """Regression: rows after the 14th were dropped."""
    table = {"element_type": "table", "headers": ["k", "v"], "rows": [[f"row {i}", i] for i in range(40)]}
    prs, result = render(_one_slide(table, speaker_notes="Only once."))
    tables = [_shapes_by_kind(slide)["tables"][0] for slide in prs.slides]
    seen = [row.cells[0].text for shape in tables for row in list(shape.table.rows)[1:]]
    assert seen == [f"row {i}" for i in range(40)]
    assert all(shape.table.cell(0, 0).text == "k" for shape in tables)  # header repeated
    assert all(shape.top + shape.height <= prs.slide_height for shape in tables)
    assert len(prs.slides) == len(tables) > 1
    assert prs.slides[1].shapes.title.text != prs.slides[0].shapes.title.text
    assert not prs.slides[1].has_notes_slide or not prs.slides[1].notes_slide.notes_text_frame.text
    assert "continues on the next slide" in result.warnings[0]


def test_wide_table_fits_the_slide(render):
    text = "a fairly long cell text that has to wrap"
    table = {"element_type": "table", "headers": [f"Column {i}" for i in range(8)], "rows": [[text] * 8] * 4}
    prs, _ = render(_one_slide(table))
    for slide in prs.slides:
        shape = _shapes_by_kind(slide)["tables"][0]
        assert shape.left + shape.width <= prs.slide_width
        assert shape.top + sum(r.height for r in shape.table.rows) <= prs.slide_height


def test_charts_start_at_zero_and_have_distinct_colors(render):
    """Regression: truncated axes exaggerate differences, and colors repeated after the fourth series."""
    bars = {"element_type": "chart", "chart_type": "column", "categories": ["a", "b"],
            "series": [{"name": str(i), "values": [98, 100]} for i in range(8)]}  # fmt: skip
    pie = {"element_type": "chart", "chart_type": "pie", "categories": list("abcdefgh"),
           "series": [{"name": "s", "values": [1] * 8}]}  # fmt: skip
    prs, _ = render(_one_slide(bars, pie))
    column, pie_chart = (s.chart for s in _shapes_by_kind(prs.slides[0])["charts"])
    assert column.value_axis.minimum_scale == 0

    def fill(formatted):
        color = formatted.format.fill.fore_color
        return color.theme_color if color.type == MSO_COLOR_TYPE.SCHEME else str(color.rgb)

    assert len({fill(s) for s in column.plots[0].series}) == 8
    assert len({fill(pie_chart.plots[0].series[0].points[i]) for i in range(8)}) == 8


def test_negative_values_keep_an_automatic_axis(render):
    chart = {"element_type": "chart", "categories": ["a"], "series": [{"name": "s", "values": [-5]}]}
    prs, _ = render(_one_slide(chart))
    assert _shapes_by_kind(prs.slides[0])["charts"][0].chart.value_axis.minimum_scale is None


@pytest.fixture
def photo(tmp_path):
    from PIL import Image

    path = tmp_path / "team photo.jpg"
    exif = Image.Exif()
    exif[0x0112] = 6  # stored sideways, as phones do
    exif[0x010E] = "secret location"
    Image.new("RGB", (400, 100), "#336699").save(path, exif=exif)
    return path


def test_image_is_embedded_upright_with_alt_text(render, photo):
    image = {"element_type": "image", "source": photo.name, "alt_text": "Our team", "caption": "Berlin 2026"}
    prs, result = render(_one_slide(image), images=[photo])
    assert result.warnings == []
    picture = next(s for s in prs.slides[0].shapes if isinstance(s, Picture))
    assert picture.height / picture.width == pytest.approx(4, rel=0.02)  # 100x400 after rotation
    assert picture._element.xpath(".//p:cNvPr")[0].get("descr") == "Our team"
    assert b"secret location" not in picture.image.blob
    assert any(s.has_text_frame and s.text_frame.text == "Berlin 2026" for s in prs.slides[0].shapes)


def test_missing_image_becomes_a_placeholder(render):
    prs, result = render(_one_slide({"element_type": "image", "source": "../../secret.png"}))
    assert any(s.name == "Image Placeholder" for s in prs.slides[0].shapes)
    assert "Slide 1" in result.warnings[0] and "secret.png" in result.warnings[0]


def test_slide_number_is_a_live_field(render, sample_outline):
    prs, _ = render(sample_outline)
    numbers = [
        [ph for ph in slide.placeholders if ph.placeholder_format.type == PP_PLACEHOLDER.SLIDE_NUMBER]
        for slide in prs.slides
    ]
    assert [len(n) for n in numbers][:2] == [0, 1]  # not on the cover
    field = numbers[1][0]._element.find(f".//{qn('a:fld')}")
    assert field.get("type") == "slidenum" and numbers[1][0].text_frame.text in ("", "2")


def test_shape_ids_are_unique(render, sample_outline):
    """PowerPoint offers to "repair" files with duplicate ids."""
    prs, _ = render(sample_outline)
    for slide in prs.slides:
        ids = [s.shape_id for s in slide.shapes]
        assert len(ids) == len(set(ids))


def test_subtitle_on_content_slides_is_rendered(render):
    text = {"element_type": "text", "bullet_points": ["a"]}
    prs, _ = render(_one_slide(text, subtitle="In EUR million"))
    slide = prs.slides[0]
    subtitle = next(s for s in slide.shapes if s.name == "Subtitle")
    assert subtitle.text_frame.text == "In EUR million"
    assert slide.placeholders[1].top >= subtitle.top + subtitle.height


def test_control_characters_do_not_break_the_file(render):
    prs, result = render({
        "metadata": {"title": "A\x0bB\x00"},
        "slides": [{"title": "T\x07itle", "speaker_notes": "n\x1f", "content_elements": [
            {"element_type": "chart", "title": "c\x02", "categories": ["x\x03"],
             "series": [{"name": "s\x04", "values": [1]}]}]}],
    })  # fmt: skip
    assert result.warnings == []
    assert prs.slides[0].shapes.title.text == "Title"


def test_broken_slide_does_not_lose_the_others(render, sample_outline, monkeypatch):
    original = PPTXGenerator._render_free_form

    def fail_once(self, slide, elements, number, area):
        if number == 3:
            raise RuntimeError("boom")
        return original(self, slide, elements, number, area)

    monkeypatch.setattr(PPTXGenerator, "_render_free_form", fail_once)
    prs, result = render(sample_outline)
    assert len(prs.slides) == 5
    assert any(w.startswith("Slide 3") and "boom" in w for w in result.warnings)


def test_four_elements_form_a_grid():
    boxes = grid_boxes(Box(0, 0, 1000, 1000), [TextElement()] * 5)
    assert len(boxes) == 5 and boxes[4].width == 1000


def test_count_lines():
    assert count_lines("one two", 100) == 1
    assert count_lines("a\nb", 100) == 2
    assert count_lines("word " * 10, 10) > 2
    assert count_lines("\u65e5" * 30, 10) == 3  # CJK text has no spaces to wrap at


def test_layout_table_gives_short_columns_what_they_need():
    rows = [["Q1 2027", "word " * 30], ["Q2 2027", "word " * 30]]
    table = layout_table(["Quarter", "Notes"], rows, Inches(10), Inches(5), 16)
    assert table.rows_that_fit == 2
    assert sum(table.column_widths) == pytest.approx(Inches(10), rel=0.001)
    assert table.column_widths[0] < Inches(2) < table.column_widths[1]
    tiny = layout_table(["h"], [["x"]] * 50, Inches(3), Inches(0.5), 16)
    assert tiny.rows_that_fit == 1  # always makes progress


def test_wide_fonts_get_more_room():
    """Regression: "Stations" was broken inside the word in Verdana."""
    rows = [["42", "word " * 30]]
    normal = layout_table(["Stations", "Plan"], rows, Inches(8), Inches(3), 14, font="Calibri")
    wide = layout_table(["Stations", "Plan"], rows, Inches(8), Inches(3), 14, font="Verdana")
    assert wide.column_widths[0] > normal.column_widths[0] * 1.1
    lines = [("some words " * 12, 0)]
    box = (Inches(4), Inches(2))
    assert fit_font_size(lines, *box, 28, font="Verdana") < fit_font_size(lines, *box, 28)


def test_explicit_position_and_image_placeholder(render):
    outline = {"slides": [{"title": "x", "layout": "blank", "content_elements": [{
        "element_type": "image_placeholder", "description": "logo",
        "position": {"left_inches": 1, "top_inches": 2, "width_inches": 3, "height_inches": 1.5}}]}]}  # fmt: skip
    prs, _ = render(outline)
    slide = prs.slides[0]
    image = next(s for s in slide.shapes if s.name == "Image Placeholder")
    assert (image.left, image.top, image.width) == (Inches(1), Inches(2), Inches(3))
    assert any(
        s.name == "Title" and s.text_frame.text == "x" for s in slide.shapes
    )  # blank layout => manual title


def test_four_by_three_template(render, sample_outline):
    prs, _ = render(sample_outline, aspect_ratio="4:3")
    assert prs.slide_width == Inches(10)


def test_layouts_can_be_chosen_by_name(render):
    slide = {"title": "x", "slide_type": "section"}
    prs, result = render({"slides": [slide]}, layouts={"section_header": "Title Slide"})
    assert prs.slides[0].slide_layout.name == "Title Slide" and result.warnings == []
    prs, result = render({"slides": [slide]}, layouts={"section_header": "Nope"})
    assert prs.slides[0].slide_layout.name == "Title Only" and "'Nope' unavailable" in result.warnings[0]


def test_every_template_renders(render, sample_outline):
    for name in TemplateManager().names():
        _, result = render(sample_outline, template=name)
        assert result.warnings == []


def test_fit_font_size_shrinks_long_text():
    short = fit_font_size([("Hello", 0)], Inches(6), Inches(3), 24)
    long = fit_font_size([("word " * 60, 0)] * 6, Inches(6), Inches(3), 24, min_pt=10)
    assert short == 24
    assert 10 <= long < 24


def test_grid_boxes():
    area = Box(0, 0, Inches(12), Inches(5))
    assert grid_boxes(area, []) == []
    assert grid_boxes(area, [TextElement()]) == [area]
    text_chart = grid_boxes(
        area, [TextElement(), ChartElement(categories=["a"], series=[{"name": "s", "values": [1]}])]
    )
    assert text_chart[0].width < text_chart[1].width
    assert len(grid_boxes(area, [TextElement()] * 3)) == 3


def test_widescreen_placeholders_keep_their_height(render, sample_outline):
    """Regression: scaling must not collapse inherited placeholder geometry to zero height."""
    prs, _ = render(sample_outline)
    for slide in prs.slides:
        for ph in slide.placeholders:
            if ph.placeholder_format.type != PP_PLACEHOLDER.SLIDE_NUMBER:
                assert ph.height > Inches(0.5), f"placeholder {ph.name} collapsed"
            assert ph.top > 0
