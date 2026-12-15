import asyncio
from zipfile import ZipFile

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH

from word_document_server.tools.content_tools import add_heading, add_paragraph, add_table


def test_inserted_headings_paragraphs_and_table_text_default_to_black(tmp_path):
    path = tmp_path / "black-default.docx"
    Document().save(path)

    assert "added" in asyncio.run(add_heading(str(path), "Heading")).lower()
    assert "added" in asyncio.run(add_paragraph(str(path), "Body text")).lower()
    assert "added" in asyncio.run(
        add_table(str(path), 2, 2, [["Header A", "Header B"], ["1", "2"]])
    ).lower()

    doc = Document(path)
    paragraphs = [*doc.paragraphs]
    paragraphs.extend(
        paragraph
        for table in doc.tables
        for row in table.rows
        for cell in row.cells
        for paragraph in cell.paragraphs
    )
    text_runs = [run for paragraph in paragraphs for run in paragraph.runs if run.text]

    assert text_runs
    assert all(str(run.font.color.rgb) == "000000" for run in text_runs)


def test_explicit_paragraph_color_remains_available(tmp_path):
    path = tmp_path / "explicit-color.docx"
    Document().save(path)

    result = asyncio.run(add_paragraph(str(path), "Blue note", color="0000FF"))

    assert "added" in result.lower()
    doc = Document(path)
    assert str(doc.paragraphs[0].runs[0].font.color.rgb) == "0000FF"


def test_unknown_style_fallback_still_uses_black(tmp_path):
    path = tmp_path / "unknown-style.docx"
    Document().save(path)

    result = asyncio.run(
        add_paragraph(str(path), "Fallback text", style="MissingStyle")
    )

    assert "style 'missingstyle' not found" in result.lower()
    doc = Document(path)
    assert str(doc.paragraphs[0].runs[0].font.color.rgb) == "000000"


def test_footnote_style_defaults_to_ten_pt_with_first_line_indent(tmp_path):
    path = tmp_path / "footnote-style.docx"
    Document().save(path)

    from word_document_server.tools.footnote_tools import customize_footnote_style

    result = asyncio.run(
        customize_footnote_style(
            str(path),
            font_name="Times New Roman",
            font_size=10,
            first_line_indent_pt=18,
        )
    )

    assert "customized" in result.lower()
    doc = Document(path)
    style = doc.styles["Footnote Text"]
    assert style.font.name == "Times New Roman"
    assert style.font.size.pt == 10
    assert style.paragraph_format.alignment == WD_ALIGN_PARAGRAPH.JUSTIFY
    assert style.paragraph_format.first_line_indent.pt == 18
    assert style.paragraph_format.line_spacing == 1.0


def test_bibliography_paragraphs_use_hanging_indent(tmp_path):
    path = tmp_path / "bibliography.docx"
    doc = Document()
    doc.add_paragraph("Author, Name. 2026. \"Article Title.\" Journal Name.")
    doc.save(path)

    from word_document_server.tools.format_tools import format_bibliography_paragraphs

    result = asyncio.run(
        format_bibliography_paragraphs(
            str(path),
            start_paragraph_index=0,
            end_paragraph_index=0,
            font_name="Times New Roman",
            font_size=10,
            hanging_indent_pt=18,
        )
    )

    assert "hanging indent" in result.lower()
    formatted = Document(path)
    paragraph = formatted.paragraphs[0]
    assert paragraph.paragraph_format.left_indent.pt == 18
    assert paragraph.paragraph_format.first_line_indent.pt == -18
    assert paragraph.paragraph_format.line_spacing == 1


def test_added_paragraph_is_justified_with_first_line_indent(tmp_path):
    path = tmp_path / "justified.docx"
    Document().save(path)

    assert "added" in asyncio.run(
        add_paragraph(str(path), "First paragraph")
    ).lower()

    paragraph = Document(path).paragraphs[0]
    assert paragraph.paragraph_format.alignment == WD_ALIGN_PARAGRAPH.JUSTIFY
    assert paragraph.paragraph_format.first_line_indent.pt == 18
    assert paragraph.paragraph_format.line_spacing == 1.5


def test_format_document_paragraphs_updates_existing_body_text(tmp_path):
    path = tmp_path / "format-all.docx"
    doc = Document()
    doc.add_paragraph("Existing paragraph")
    table = doc.add_table(rows=1, cols=1)
    table.cell(0, 0).text = "Table text"
    doc.save(path)

    from word_document_server.tools.format_tools import format_document_paragraphs

    result = asyncio.run(format_document_paragraphs(str(path), 18))
    assert "all document paragraphs" in result.lower()

    formatted = Document(path)
    assert formatted.paragraphs[0].paragraph_format.alignment == WD_ALIGN_PARAGRAPH.JUSTIFY
    assert formatted.paragraphs[0].paragraph_format.first_line_indent.pt == 18
    assert formatted.paragraphs[0].paragraph_format.line_spacing == 1.5
    table_paragraph = formatted.tables[0].cell(0, 0).paragraphs[0]
    assert table_paragraph.paragraph_format.alignment == WD_ALIGN_PARAGRAPH.JUSTIFY
    assert table_paragraph.paragraph_format.first_line_indent.pt == 18


def test_add_university_logo_to_cover(tmp_path):
    path = tmp_path / "cover.docx"
    doc = Document()
    doc.add_paragraph("COVER TITLE")
    doc.save(path)

    from word_document_server.tools.format_tools import add_university_logo_to_cover

    result = asyncio.run(
        add_university_logo_to_cover(str(path), width_inches=1.5)
    )
    assert "university logo added" in result.lower()

    formatted = Document(path)
    assert len(formatted.inline_shapes) == 1
    assert formatted.paragraphs[0].alignment == WD_ALIGN_PARAGRAPH.CENTER


def test_academic_page_number_sections(tmp_path):
    path = tmp_path / "academic-page-numbers.docx"
    doc = Document()
    doc.add_paragraph("COVER")
    doc.add_paragraph("KATA PENGANTAR")
    doc.add_paragraph("BAB I")
    doc.save(path)

    from word_document_server.tools.format_tools import format_academic_page_numbers

    result = asyncio.run(
        format_academic_page_numbers(
            str(path),
            cover_break_after_paragraph_index=0,
            chapter_heading_text="BAB I",
        )
    )

    assert "academic page numbering applied" in result.lower()
    formatted = Document(path)
    assert len(formatted.sections) >= 3
    with ZipFile(path) as package:
        document_xml = package.read("word/document.xml")
        footer_xml = b"".join(
            package.read(name)
            for name in package.namelist()
            if name.startswith("word/footer")
        )
    assert b"lowerRoman" in document_xml
    assert b'decimal' in document_xml
    assert b"PAGE" in footer_xml


def test_academic_heading_hierarchy(tmp_path):
    path = tmp_path / "headings.docx"
    doc = Document()
    doc.add_heading("KATA PENGANTAR", level=1)
    doc.add_heading("A. Latar Belakang", level=2)
    doc.add_heading("BAB I PENDAHULUAN", level=1)
    doc.save(path)

    from word_document_server.tools.format_tools import format_academic_headings

    result = asyncio.run(format_academic_headings(str(path)))
    assert "main headings" in result.lower()

    formatted = Document(path)
    main_paragraph = formatted.paragraphs[0]
    sub_paragraph = formatted.paragraphs[1]
    chapter_paragraph = formatted.paragraphs[2]

    assert main_paragraph.paragraph_format.alignment == WD_ALIGN_PARAGRAPH.CENTER
    assert main_paragraph.paragraph_format.page_break_before is True
    assert main_paragraph.runs[0].font.size.pt == 14
    assert main_paragraph.runs[0].font.bold is True

    assert sub_paragraph.paragraph_format.alignment == WD_ALIGN_PARAGRAPH.LEFT
    assert sub_paragraph.runs[0].font.size.pt == 12
    assert sub_paragraph.runs[0].font.bold is True

    assert chapter_paragraph.paragraph_format.alignment == WD_ALIGN_PARAGRAPH.CENTER
    assert chapter_paragraph.runs[0].font.size.pt == 14


def test_arabic_text_uses_traditional_arabic_18(tmp_path):
    path = tmp_path / "arabic.docx"
    doc = Document()
    doc.add_paragraph("الْحَمْدُ لِلَّهِ رَبِّ الْعَالَمِينَ")
    doc.save(path)

    from word_document_server.tools.format_tools import format_arabic_text

    result = asyncio.run(format_arabic_text(str(path)))
    assert "traditional arabic" in result.lower()
    assert "need a verified source" in result.lower()

    formatted = Document(path)
    paragraph = formatted.paragraphs[0]
    assert paragraph.runs[0].font.name == "Traditional Arabic"
    assert paragraph.runs[0].font.size.pt == 18
    assert paragraph.paragraph_format.line_spacing == 1


def test_academic_margins_are_applied(tmp_path):
    path = tmp_path / "margins.docx"
    doc = Document()
    doc.add_paragraph("Body")
    doc.save(path)

    from word_document_server.tools.format_tools import format_academic_margins

    result = asyncio.run(format_academic_margins(str(path)))
    assert "academic margins applied" in result.lower()

    formatted = Document(path)
    section = formatted.sections[0]
    assert round(section.left_margin.cm, 2) == 4
    assert round(section.top_margin.cm, 2) == 3
    assert round(section.right_margin.cm, 2) == 3
    assert round(section.bottom_margin.cm, 2) == 3


def test_academic_document_uses_a4_paper(tmp_path):
    path = tmp_path / "a4.docx"

    from word_document_server.tools.document_tools import create_document

    result = asyncio.run(create_document(str(path)))
    assert "created successfully" in result.lower()

    doc = Document(path)
    section = doc.sections[0]
    assert round(section.page_width.cm, 1) == 21.0
    assert round(section.page_height.cm, 1) == 29.7


def test_native_table_of_contents_field(tmp_path):
    path = tmp_path / "toc.docx"
    doc = Document()
    doc.add_heading("DAFTAR ISI", level=1)
    doc.add_heading("BAB I PENDAHULUAN", level=1)
    doc.add_heading("A. Latar Belakang", level=2)
    doc.save(path)

    from word_document_server.tools.content_tools import add_table_of_contents

    result = asyncio.run(add_table_of_contents(str(path), "DAFTAR ISI", 3))
    assert "native word" in result.lower()

    formatted = Document(path)
    with ZipFile(path) as package:
        document_xml = package.read("word/document.xml")
    assert b"TOC" in document_xml
    assert len(formatted.paragraphs) >= 4


def test_academic_elements_formatting(tmp_path):
    path = tmp_path / "elements.docx"
    doc = Document()
    doc.add_heading("ABSTRAK", level=1)
    doc.add_paragraph("Ringkasan abstrak.")
    doc.add_paragraph("Tabel 1. Ringkasan Data")
    doc.add_paragraph("Gambar 1. Alur Penelitian")
    doc.save(path)

    from word_document_server.tools.format_tools import format_academic_elements

    result = asyncio.run(format_academic_elements(str(path)))
    assert "abstract paragraphs" in result.lower()

    formatted = Document(path)
    assert formatted.paragraphs[1].paragraph_format.line_spacing == 1
    assert formatted.paragraphs[1].runs[0].font.italic is True
    assert formatted.paragraphs[2].paragraph_format.alignment == WD_ALIGN_PARAGRAPH.CENTER
