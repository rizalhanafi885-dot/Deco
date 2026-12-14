---
name: Indonesian Academic Writing
description: "Draft, format, and review Indonesian makalah, scientific articles, skripsi, tesis, and disertasi using verified institutional guidance, black text, trustworthy sources, citations, tables, and charts."
---

# Academic writing: Indonesia

## One-command academic workflow

If the user asks to create or continue an academic work, run the workflow without asking setup questions:

1. Determine the topic, document type, page length, and level from the request or attached files.
2. If the topic is missing, ask only for the topic. For everything else, use reasonable academic defaults.
3. Read the local guidance files and search for reliable references using available web or research tools.
4. Prefer scholarly, official, and recent sources. Preserve URLs, DOI values, authors, publication years, and page numbers exactly.
5. Build a structured manuscript and create/update a `.docx` file immediately.
6. Add real footnotes and a bibliography, then apply the default text, footnote, and bibliography styles.
7. Verify every citation and bibliography entry by source. Remove or flag unverifiable entries instead of inventing them.
8. Finish with the document path and a source/assumption summary.

Do not require the user to describe MCP setup or manually call tools. Use the available Word MCP tools directly.

## Before editing

1. Read `../../../PEDOMAN_UIN_RIL_FEBI.md` and `../../../profiles/uin-ril-febi.yml`.
2. Confirm the document type, study level/program, language, and stage (course draft, supervision, defense, or journal submission).
3. Apply only a profile whose scope and status match. If the setting is marked as needing confirmation, ask for the newest official guide or lecturer instruction; do not guess margins, paper size, font, spacing, or section order.
4. The existing `Dokumen/Makalah_Ekonomi_Syariah.docx` is a sample only. Do not treat it as the project's canonical paper or continue editing it unless asked.
5. Official PDF pages may block automated access. If the PDF cannot be read directly, ask the user to upload the latest official PDF and do not infer missing values from an older or unofficial copy.

## Formatting

- Set all textual content to black (`#000000`): body, headings, captions, table text, references, and headers/footers. Use other colors only for chart data series where useful; keep chart labels/text black and readable.
- For a verified profile, apply its exact page size, margins, fonts, spacing, and pagination. Journal submission follows the target journal's current template.
- Use Word styles for headings and real Word tables/charts rather than visual text approximations.
- KitchenSink4Word supports `word_structure.create_table` and native editable `word_media.insert_chart` charts: `bar`, `column`, `line`, `pie`, and `scatter`. Check the tool help for the accepted data shape and document-open constraints.
- Never invent data, chart values, table entries, or source notes. Label units, date ranges, definitions, and sources when supplied.

## Footnotes

- Prefer real Word footnotes through `footnotes.xml`-based tools rather than fake superscript text at the end of a paragraph.
- Place the footnote immediately after the cited claim or quotation.
- Use verified source data only; do not fabricate author names, years, titles, pages, or URLs.
- Default footnote formatting for this project: Times New Roman 10 pt, numeric numbering, and 18 pt first-line indentation.
- The 2020 historical UIN RIL skripsi guide mentions 9 pt footnotes. The 10 pt value is a project-wide working choice and must still be confirmed against the latest FEBI/prodi guide.
- For Chicago/footnote style, add the source as a numbered footnote and record the full source consistently in the bibliography.

## Bibliography

- Default reference style: Chicago Notes and Bibliography.
- Use hanging indent of 18 pt for continuation lines in bibliography entries.
- Use single spacing within entries unless the official guide says otherwise.
- Separate entries consistently, do not mix APA and Chicago citation forms.
- In Chicago Notes and Bibliography, verify whether a second citation is shortened and whether the bibliography entry needs to be added or retained.

## Structure

Adapt the outline to the assignment and guide:

- Makalah: introduction, organized discussion, conclusion, and cited references; include method/results only if it is a research assignment.
- Research article: title/author details, abstract/keywords, introduction, method, results/discussion, conclusion, references; use the destination journal template for publication.
- Skripsi/tesis/disertasi: apply the program's current guide. Common chapter patterns are not a substitute for the required institutional order. For a dissertation, make the original contribution explicit when supported by the author's research.

## Sources and integrity

- Verify claims against reliable sources; cite sources in the text and include only works actually used. For journal references, confirm the DOI resolves to the cited publication.
- Preserve the author's data, meaning, quotations, and findings. Never fabricate sources, citations, results, or research.
- Do not target a Turnitin AI score or alter prose to evade AI detectors. Help improve clarity, structure, and originality through the author's own analysis; follow institutional rules on disclosure of AI assistance.
