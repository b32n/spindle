# DOCX real-app checks (D8)

Filled by the maintainer for Spindle exports opened in Word and Google Docs, and for real documents imported into Spindle. This is manual testing, not library behaviour. **Nothing here has been opened in Word or Google Docs, and no real Word or Docs file has been imported by an agent** (none is on the box): those columns say `pending: Bharat`; no script or agent fills them, and none is waived. LibreOffice is the only second opinion this repository can run (the column filled by X10).

## How Bharat fills this

This is launch-bar row **L3** (eight Spindle-exported DOCX open in Word and Google Docs with no repair prompt; eight real Word or Docs files import with a loss report within the accepted list of the DOCX plan, D7).

### A. The eight exports

1. In the checkout: `npm run build`, then `npm run launch:export-docx -- ~/spindle-docx-checks`. It writes `<id>.docx` for each fixture of `fixtures/docx` that the importer reads (21 files; `edge-no-body` and `edge-zip-bomb` are refused on purpose and listed). Each fixture is read by the editor and **written again by Spindle**, so it is the exporter's output that is checked.
2. Open the eight files of the table below in **Word** (note the version). In the row of that file fill: *Word: app and version*; *opens cleanly* (y if no dialog); *repair prompt* (y if Word says it found unreadable content and offers to recover: copy the text into *Notes*); *looks as the source* (y if it looks as `fixtures/docx/<id>.docx` opened in Word: compare, and say in *Notes* what differs).
3. Upload them to **Google Docs** (a test account of your own: File, Open, Upload) and fill *Google Docs: opens (y/n)*.
4. Replace each `pending: Bharat` you have answered; leave the rest. Do not write `waived` unless that is your own decision.

| # | File | What it is | LibreOffice 26.8 (local, filled by X10): opens; pages | Word: app and version | Word: opens cleanly (y/n) | Word: repair prompt (y/n) | Word: looks as the source (y/n) | Google Docs: opens (y/n) | Notes |
|---|------|------------|------|------|------|------|------|------|-------|
| 1 | `kitchen-sink.docx` | Kitchen sink | opens; 15 page(s) | pending: Bharat | pending: Bharat | pending: Bharat | pending: Bharat | pending: Bharat | |
| 2 | `styles-lists.docx` | Styles and lists | opens; 5 page(s) | pending: Bharat | pending: Bharat | pending: Bharat | pending: Bharat | pending: Bharat | |
| 3 | `tables-advanced.docx` | Advanced tables | opens; 3 page(s) | pending: Bharat | pending: Bharat | pending: Bharat | pending: Bharat | pending: Bharat | |
| 4 | `images-wrap-crop.docx` | Images | opens; 2 page(s) | pending: Bharat | pending: Bharat | pending: Bharat | pending: Bharat | pending: Bharat | |
| 5 | `notes-toc-fields.docx` | Fields, notes and navigation | opens; 3 page(s) | pending: Bharat | pending: Bharat | pending: Bharat | pending: Bharat | pending: Bharat | |
| 6 | `revisions-authors.docx` | Revision review: quarterly harbour report | opens; 2 page(s) | pending: Bharat | pending: Bharat | pending: Bharat | pending: Bharat | pending: Bharat | |
| 7 | `sections-headers.docx` | Sections and headers | opens; 6 page(s) | pending: Bharat | pending: Bharat | pending: Bharat | pending: Bharat | pending: Bharat | |
| 8 | `content-controls-forms.docx` | Content controls and forms | opens; 1 page(s) | pending: Bharat | pending: Bharat | pending: Bharat | pending: Bharat | pending: Bharat | |

### B. Eight real documents imported (the second half of L3)

Spindle's import of a file that Word or Google Docs wrote is not something a generated fixture can show. Take eight documents of your own that you do not mind opening in an editor (a contract, a report with tracked changes and comments, a document with a table of contents, a list-heavy one, one with a chart or text boxes, one saved from Google Docs as `.docx`...). For each: open it in the Docs editor, read the import dialog (what it says it cannot keep) and compare the result with the original. Fill one row; *loss within the accepted list* is y when every item of the dialog is on the accepted list (D7: confirm that list first; the compatibility page, `documentation/compatibility.md`, lists the ids and what they mean).

| # | Document (what it is, no name needed) | Written by (Word version, Google Docs...) | Items the import dialog lists | Within the accepted list (y/n) | Text and structure as the original (y/n) | Notes |
|---|------|------|------|------|------|-------|
| 1 | pending: Bharat | pending: Bharat | pending: Bharat | pending: Bharat | pending: Bharat | |
| 2 | pending: Bharat | pending: Bharat | pending: Bharat | pending: Bharat | pending: Bharat | |
| 3 | pending: Bharat | pending: Bharat | pending: Bharat | pending: Bharat | pending: Bharat | |
| 4 | pending: Bharat | pending: Bharat | pending: Bharat | pending: Bharat | pending: Bharat | |
| 5 | pending: Bharat | pending: Bharat | pending: Bharat | pending: Bharat | pending: Bharat | |
| 6 | pending: Bharat | pending: Bharat | pending: Bharat | pending: Bharat | pending: Bharat | |
| 7 | pending: Bharat | pending: Bharat | pending: Bharat | pending: Bharat | pending: Bharat | |
| 8 | pending: Bharat | pending: Bharat | pending: Bharat | pending: Bharat | pending: Bharat | |

## What the LibreOffice column is (filled by X10, local, not in CI)

`npm run launch:export-docx -- <dir>` and then `node scripts/fidelity-core/lo-check.mjs --out <out> <dir>/*.docx` with LibreOffice 26.8.3.1: **21 of 21 exports opened and converted to PDF, 0 failed** (the 21 files the importer reads, edge files included). This is not an opening in Word: Word is stricter, and the repair prompt is the failure LibreOffice and CI cannot see.
