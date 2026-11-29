# Real-world fixture documents

Documents written by other applications (most of them by Microsoft Word), run through the core promises by `tests/fixtures.spec.js`:
everything shown; no edits (or an edit undone) gives back every part byte for byte; a second save
changes nothing; typing in each kind of place (paragraph, heading, list item, table cell, header,
footer, text box, note), Enter and bold change only that block; the saved package stays sound; no
errors in the page. Add a `.docx` here and it is tested automatically.

The generated fixtures are rebuilt from `sources/` with `sources/make.sh` (fictional content only).
The files in git are the ones tested: other versions of these applications write other files.

The repository is public, so fixtures must contain nothing personal or identifying: replace names
(of people and organizations), phone numbers, e-mail and postal addresses and web sites (including text
split across runs), the author and "last modified by" in `docProps/core.xml` (Word writes the current
user there on every save), and local file paths such as an attached template in
`word/_rels/settings.xml.rels`; swap pictures for blank ones of the same size. Keep everything else as
the application wrote it.

| File | Written by | Features | Notes |
|---|---|---|---|
| `word-letter-id.docx` | Microsoft Word (Japanese UI) | Indonesian letter from a `.dotx` template: header with logo, footer with address, four pictures, numbering part, footnote/endnote parts, theme fonts | Contributed and re-saved in Word by the maintainer; anonymized (people's and organization's names, web site, phone numbers, e-mail, address, author, template path; pictures blanked). |
| `pandoc-report.docx` | pandoc 3.1 (from `sources/report.md`) | Title block, headings, nested and numbered lists, footnotes, a table with a caption, a picture, a block quote, code, a definition list, strikeout, sub/superscript, a line break, links | Generated |
| `python-docx-memo.docx` | python-docx (`sources/memo.py`) | Two sections (one landscape), different first-page header, footer, title and heading styles, numbered and bulleted lists, a table with merged cells, a page break | Generated |
| `libreoffice-minutes.docx` | LibreOffice Writer 24.2 (from `sources/minutes.fodt`) | Track Changes on, tracked insertion and deletion, a comment, a table of contents, page and page-count fields, a bookmark and cross-reference, a text frame, a two-column section, a footnote and an endnote, a header row, merged cells | Generated |
| `libreoffice-report.docx` | LibreOffice Writer 24.2 (the report via ODT) | As the pandoc report, written the LibreOffice way | Generated |
| `libreoffice-memo.docx` | LibreOffice Writer 24.2 (the memo re-saved) | As the python-docx memo, with every header and footer variant written out | Generated |
| `libreoffice-letter.docx` | LibreOffice Writer 24.2 (the Word letter re-saved) | As the Word letter; LibreOffice puts the footer's picture and text box in one run | Generated from the anonymized letter |
| `libreoffice-structures.docx` | LibreOffice Writer 24.2, through its UNO API (`sources/structures.py`) | An embedded chart (`word/charts/chart1.xml`), an embedded spreadsheet as an OLE object (`word/embeddings/oleObject1.xlsx`, with its EMF picture), a table nested in a table's cell, numbering in upper Roman from IV with letters in brackets below, a drawing shape with text (`mc:AlternateContent` with a VML fallback), three page styles with headers of their own (first page, body, a landscape annex) | Generated |
| `python-docx-customxml.docx` | python-docx 1.2 (`sources/customxml.py`) | A custom XML part with its properties (`customXml/item2.xml`, as a records system adds metadata), and a content control bound to it (`w:dataBinding`) | Generated |

## Written by Microsoft Word, from public test corpora

Most documents people come to fix were written by Word, so most of the fixtures should be. These
thirteen were: real files that people attached to bug reports, kept as test files by two other
projects that read `.docx` — LibreOffice (`sw/qa/`, MPL 2.0, as Intact) and Apache POI
(`test-data/document/`, Apache 2.0) — at the commits below. "Written by" is what the file's
`docProps/app.xml` says (12 is Word 2007, 14 Word 2010, or Word 2011 on a Mac, 16 Word 2016 and
later, Microsoft 365 among them).

They are anonymized by `sources/anonymize.py`, the same way for every file, so no judgment of what
is personal is needed: all the text is scrambled (each letter x or X, each digit 0, as LibreOffice's
own test files are), comment and revision authors are "Reviewer A", links go to example.com, and
pictures are blank ones of the same size. Every run, paragraph, field, table and part keeps its shape,
and a part with nothing to scramble is byte for byte as Word wrote it. The ZIP container is
rewritten (by Python's `zipfile`), not Word's own. To rebuild one:

```sh
python3 -I tests/fixtures/sources/anonymize.py <source file> tests/fixtures/<name>.docx
```

LibreOffice at `ea13a92b008ac0ae7806f4eccc605659261fed3b` (github.com/LibreOffice/core), Apache POI at
`52401ba0d834014c098a60873f24022ee401df3f` (github.com/apache/poi).

| File | Written by | Source | Features | Kind |
|---|---|---|---|---|
| `word-review-tracked-comments.docx` | Microsoft Office Word 16 | LibreOffice `sw/qa/extras/ooxmlexport/data/tdf154481.docx` | Twelve comments with replies and their extended parts (`commentsExtended`, `commentsIds`), a tracked insertion and deletion, a table of contents in a content control, captions (`SEQ`) and cross-references, text boxes, links | A reviewed report, back from a reviewer |
| `word-contract-restricted.docx` | Microsoft Office Word 12 (2007) | LibreOffice `tdf168017.docx` | Restrict Editing to tracked changes, enforced with a password hash; Track Changes on; nine sections; 21 legacy form fields (text and check boxes); 49 numbered clauses; tables; smart tags; links | A long services agreement sent for changes |
| `word-contract-schedule-comments.docx` | Microsoft Office Word 14 (2010) | LibreOffice `tdf61000.docx` | Comments, `ASK` and `REF` fields to a schedule's number and date, legacy form fields, [placeholders], header and footer, custom properties | A contract schedule to fill in |
| `word-form-content-controls.docx` | Microsoft Office Word 16 | LibreOffice `tdf158349_SDTstreamStateStack.docx` | 80 content controls (text, dates, 18 check boxes; locked, placeholders from the glossary part), Restrict Editing to forms (not enforced), footnotes, tables, a logo in the header, a page-count footer in a text box | A government application form |
| `word-form-legacy-fields.docx` | Microsoft Office Word 12 (2007) | Apache POI `form_footnotes.docx` | 69 legacy form fields (40 text, 29 check boxes), Symbol check boxes (`w:sym`), smart tags, a footnote, a picture, tables | A visa application form |
| `word-cv-template.docx` | Microsoft Office Word 16 | Apache POI `60316.docx` | A résumé template: block content controls with placeholder text from the glossary, a repeating section's items nested in a control, text boxes, headers and footers with a page number | A CV, from Word's own template |
| `word-thesis-toc.docx` | Microsoft Office Word 12 (2007) | LibreOffice `tdf170602_exportContext.docx` | A table of contents and lists of figures and tables (`TOC`, 60 `PAGEREF` links), three sections numbered in Roman and Arabic, headers with `STYLEREF` | A student's thesis |
| `word-memo-in-confidence.docx` | Microsoft Office Word 14 (2010) | LibreOffice `sw/qa/extras/ww8export/data/tdf121111_fillStyleNone.docx` | A memo's heading block ("In Confidence"), headings and paragraphs numbered by their own style (`Numbering - First level`), headers and footers with page numbers | A memo |
| `word-press-release-logo.docx` | Microsoft Office Word 16 | LibreOffice `tdf38575_fullWidthLine.docx` | A logo and a full-width line (a drawing shape) in the header, a table, twelve links, explicit "no underline" beside them (`w:u w:val="none"`) | A press release on letterhead |
| `word-sections-paper.docx` | Microsoft Office Word 14 (2010) | LibreOffice `fdo74605.docx` | Two sections on different paper: a landscape A4 page and a portrait Letter one, text boxes, headers and footers | A document with a landscape attachment |
| `word-mac-incident-form.docx` | Microsoft Macintosh Word 14 (Word 2011 for Mac) | LibreOffice `tdf123705.docx` | Written on a Mac: a tracked insertion and its author in `people.xml`, Wingdings check boxes (`w:sym`), a form in a table, mail links, a glossary part | An incident report |
| `word-tracked-insertions.docx` | Microsoft Office Word 16 | LibreOffice `tdf123054.docx` | 105 tracked insertions (bullets and line breaks inserted into existing text) and a deletion, in a table and lists | A heavily edited draft |
| `word-smartart.docx` | Microsoft Office Word 16 | LibreOffice `tdf135906.docx` | SmartArt: the diagram's data, layout, colours, quick style and drawing parts (`word/diagrams/`), kept as they are; Restrict Editing to comments (not enforced); two sections, a picture in the header | A document with a diagram |

Still wanted: documents exported from Google Docs, a file saved by Word for the web, and an HR
letter (an offer or a reference). None is in a public corpus with a licence we could find; a real
file of any, anonymized, is welcome.

## Encrypted with a password (`encrypted/`)

Kept apart from the fixtures above (which `tests/fixtures.spec.js` opens without a password), and
tested by `tests/encryption.spec.js`. Each is a fixture above, encrypted by another program, so the
decryption is checked against other implementations than Intact's own:

| File | Encrypted by | Encryption | Password |
|---|---|---|---|
| `encrypted/report-password.docx` | msoffcrypto-tool 5 (`OOXMLFile.encrypt`) | Agile (4.4): AES-256, SHA-512, 100,000 rounds, as Word 2010 and later | `Rahasia 2026!` |
| `encrypted/libreoffice-memo-password.docx` | LibreOffice Writer 24.2 (Save with password, Word 2007–365) | Standard (3.2): AES-128, SHA-1, as Office 2007 | `Memo-Pass 7` |
