import asyncio

from docx import Document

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
    assert style.paragraph_format.first_line_indent.pt == 18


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
