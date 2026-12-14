# Project behavior

This project is an end-to-end Indonesian academic-writing workspace.

When a user asks to create, write, continue, review, or format an academic document, follow this workflow automatically:

1. Infer the document type and intended academic level from the request.
2. Read `PEDOMAN_UIN_RIL_FEBI.md` and `profiles/uin-ril-febi.yml`.
3. Search for relevant, reliable, and recent references when the topic is supplied or can be inferred.
4. Use only sources that can be verified. Do not fabricate titles, authors, quotations, statistics, journal metadata, pages, or DOI values.
5. Ask at most only for missing information that prevents a safe result, such as the exact topic, title, or attached source file.
6. Create or update a real `.docx` document.
7. Apply the default project formatting:
   - all text black;
   - Times New Roman;
   - 12 pt body text;
   - 10 pt footnotes;
   - 18 pt footnote and bibliography indent;
   - Chicago Notes and Bibliography;
   - single-spaced bibliography entries with hanging indent;
   - real Word footnotes and a real bibliography section.
8. Validate the document structure, footnotes, bibliography, and source list before finishing.
9. Report the created file and a short summary of verified sources and assumptions.

Do not stop after producing an outline when the user asked to create a complete academic work. Continue through drafting and Word formatting unless the user pauses or requests a draft-only result.

For institution-specific rules that are not confirmed, mark the uncertainty in the final response and ask the user to provide the latest official PDF before final submission.
