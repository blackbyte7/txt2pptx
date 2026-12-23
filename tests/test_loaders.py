import codecs

import docx
import pytest
from pptx import Presentation

from tests.helpers import write_text_pdf
from txt2pptx.loaders import UnsupportedFileError, load_documents, load_text


def test_txt_with_legacy_encoding(tmp_path):
    path = tmp_path / "notes.txt"
    path.write_bytes("Café prices – up 5%".encode("cp1252"))
    assert load_text(path) == "Café prices – up 5%"


def test_markdown_with_bom(tmp_path):
    path = tmp_path / "a.md"
    path.write_bytes("﻿# Title\n\nBody".encode())
    assert load_text(path).startswith("# Title")


def test_html_strips_scripts_and_styles(tmp_path):
    path = tmp_path / "page.html"
    path.write_text(
        "<html><head><style>p{color:red}</style><script>alert('x')</script></head>"
        "<body><h1>Heading</h1><p>First &amp; second</p><ul><li>One</li><li>Two</li></ul></body></html>",
        encoding="utf-8",
    )
    text = load_text(path)
    assert "alert" not in text and "color" not in text
    assert text.splitlines() == ["Heading", "First & second", "One", "Two"]


def test_docx_paragraphs_headings_and_tables(tmp_path):
    document = docx.Document()
    document.add_heading("Quarterly report", level=1)
    document.add_paragraph("Revenue grew.")
    table = document.add_table(rows=2, cols=2)
    table.cell(0, 0).text, table.cell(0, 1).text = "Region", "Sales"
    table.cell(1, 0).text, table.cell(1, 1).text = "North", "100"
    path = tmp_path / "report.docx"
    document.save(path)
    text = load_text(path)
    assert "# Quarterly report" in text
    assert "Revenue grew." in text
    assert "North | 100" in text


def test_pptx_slides_and_notes(tmp_path):
    prs = Presentation()
    slide = prs.slides.add_slide(prs.slide_layouts[1])
    slide.shapes.title.text = "Agenda"
    slide.placeholders[1].text_frame.text = "Point one"
    slide.notes_slide.notes_text_frame.text = "Say hello"
    path = tmp_path / "deck.pptx"
    prs.save(path)
    docs = load_documents(path)
    assert docs[0].metadata["slide"] == 1
    assert "Agenda" in docs[0].page_content and "Notes: Say hello" in docs[0].page_content


def test_pdf_pages(tmp_path):
    path = write_text_pdf(tmp_path / "doc.pdf", ["Hello PDF", "Second line"])
    docs = load_documents(path)
    assert docs[0].metadata["page"] == 1
    assert "Hello PDF" in docs[0].page_content


def test_unsupported_extension(tmp_path):
    path = tmp_path / "x.exe"
    path.write_bytes(b"MZ")
    with pytest.raises(UnsupportedFileError, match="Unsupported"):
        load_text(path)


def test_size_limit(tmp_path):
    path = tmp_path / "big.txt"
    path.write_text("x" * 2000)
    with pytest.raises(UnsupportedFileError, match="too large"):
        load_text(path, max_bytes=1000)


def test_missing_file(tmp_path):
    with pytest.raises(FileNotFoundError):
        load_text(tmp_path / "nope.txt")


def test_corrupt_file_wrapped(tmp_path):
    path = tmp_path / "bad.docx"
    path.write_bytes(b"not a zip")
    with pytest.raises(UnsupportedFileError, match="Could not read"):
        load_text(path)


def test_zip_bomb_rejected(tmp_path):
    import zipfile

    path = tmp_path / "bomb.docx"
    with zipfile.ZipFile(path, "w", compression=zipfile.ZIP_DEFLATED) as archive:
        archive.writestr("word/document.xml", b"\0" * (20 * 1024 * 1024))  # ~1000:1 compression
    with pytest.raises(UnsupportedFileError, match="decompression bomb"):
        load_text(path)


def test_not_a_zip_office_file(tmp_path):
    path = tmp_path / "fake.pptx"
    path.write_bytes(b"plain text, not a zip")
    with pytest.raises(UnsupportedFileError, match="not a valid Office document"):
        load_text(path)


def test_max_chars_stops_extraction(tmp_path):
    path = tmp_path / "long.txt"
    path.write_text("a" * 10_000)
    assert len(load_text(path, max_chars=1234)) == 1234


def test_pdf_page_cap(tmp_path, monkeypatch):
    from txt2pptx import loaders

    pdf = write_text_pdf(tmp_path / "doc.pdf", ["Page text"])
    monkeypatch.setattr(loaders, "MAX_PDF_PAGES", 0)
    assert load_documents(pdf) == []


@pytest.mark.parametrize("encoding", ["utf-16", "utf-16-le", "utf-32", "utf-8-sig"])
def test_text_with_byte_order_mark(tmp_path, encoding):
    """Windows PowerShell writes UTF-16 for `command > file.txt`."""
    bom = codecs.BOM_UTF16_LE if encoding == "utf-16-le" else b""
    path = tmp_path / "notes.txt"
    path.write_bytes(bom + "Zürich 日本".encode(encoding))
    assert load_text(path) == "Zürich 日本"


def test_csv(tmp_path):
    path = tmp_path / "sales.csv"
    path.write_text("Region,Units\nNorth,5", encoding="utf-8")
    assert "North,5" in load_text(path)


def test_html_table_cells_are_separated(tmp_path):
    path = tmp_path / "t.html"
    path.write_text("<table><tr><th>Region</th><th>Units</th></tr><tr><td>North</td><td>5</td></tr></table>")
    assert load_text(path).splitlines() == ["Region | Units", "North | 5"]


def test_docx_merged_cells_are_not_repeated(tmp_path):
    document = docx.Document()
    table = document.add_table(rows=1, cols=3)
    table.cell(0, 0).merge(table.cell(0, 1)).text = "Total"
    table.cell(0, 2).text = "7"
    document.save(tmp_path / "m.docx")
    assert "Total | 7" in load_text(tmp_path / "m.docx")
    assert "Total | Total" not in load_text(tmp_path / "m.docx")


def test_pptx_groups_charts_and_tables(service, sample_outline, tmp_path):
    built = service.build(sample_outline).pptx_path
    prs = Presentation(str(built))
    group = prs.slides[1].shapes.add_group_shape()
    group.shapes.add_textbox(0, 0, 100, 100).text_frame.text = "Inside a group"
    path = tmp_path / "in.pptx"
    prs.save(str(path))
    text = load_text(path)
    assert "Inside a group" in text
    assert "Chart: Units sold" in text and "North | 1500 | 800" in text
    assert "Region | Product A | Product B" in text
    assert "\n2\n" not in text  # slide numbers are not content


def test_encrypted_pdf_is_explained(tmp_path):
    from pypdf import PdfReader, PdfWriter

    writer = PdfWriter(clone_from=PdfReader(write_text_pdf(tmp_path / "a.pdf", ["Hello"])))
    writer.encrypt("secret", algorithm="AES-256")
    writer.write(tmp_path / "locked.pdf")
    with pytest.raises(UnsupportedFileError, match="protected with a password"):
        load_text(tmp_path / "locked.pdf")
    writer = PdfWriter(clone_from=PdfReader(tmp_path / "a.pdf"))
    writer.encrypt("", owner_password="owner", algorithm="AES-256")  # readable by everyone, printing locked
    writer.write(tmp_path / "restricted.pdf")
    assert "Hello" in load_text(tmp_path / "restricted.pdf")
