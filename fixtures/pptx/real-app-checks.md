# PPTX real-app checks (D8)

Filled by the maintainer for Spindle exports opened in PowerPoint and Google Slides. This is manual testing, not library behaviour. **Nothing here has been opened in PowerPoint, Google Slides or Keynote**: those columns say `pending: Bharat`; no script or agent fills them, and none is waived. LibreOffice is the only second opinion this repository can run (the column filled by X10).

## How Bharat fills this

This is launch-bar rows **L15** (PowerPoint opens without repair, Google Slides imports, LibreOffice page count = slide count) and **L16** (you sign off the ten decks side by side with the LibreOffice render).

1. In the checkout: `npm run build`, then

   ```
   cd fixtures/pptx
   node ../../scripts/fidelity-core/lo-check.mjs --export-pptx --png --out ~/spindle-pptx-checks text-basic.pptx text-rich.pptx shapes-presets.pptx images.pptx tables.pptx groups-connectors.pptx layouts-masters.pptx notes.pptx charts.pptx kitchen-sink.pptx
   ```

   Each file is read by `importPptx` and written again by `exportPptx`: **`~/spindle-pptx-checks/exported/<name>.pptx` are the ten Spindle exports to check**, `~/spindle-pptx-checks/<name>.pdf` and `<name>-<n>.png` are the LibreOffice render of each (the second opinion for L16). The command prints the writer's own "not exported yet" notes too.
2. Open each of the ten `exported/` decks in **PowerPoint** (note the version). In the row of that deck fill: *PowerPoint: app and version*; *opens cleanly* (y if no dialog); *repair prompt* (y if PowerPoint says it found a problem and offers to repair: copy the text into *Notes*); and compare with the source deck named in *File* (`fixtures/pptx/<name>.pptx` opened in PowerPoint) and with the LibreOffice PNGs: say in *Notes* what differs.
3. Import each `exported/` deck into **Google Slides** (a test account of your own: File, Import slides, Upload) and fill *Google Slides: imports (y/n)*.
4. L16: look at each exported deck beside its LibreOffice PNGs and note in *Notes* whether it is acceptable or what is listed. There is no pixel threshold at launch.
5. Replace each `pending: Bharat` you have answered; leave the rest. L15 is met when all ten rows say: opens cleanly y, repair prompt n, imports y, and the LibreOffice column's pages equal the slides (two rows of the longer run below do not, for a reason that is not a defect). L16 is met when you have signed off ten of ten as acceptable or listed. Never write `waived` unless that is your own decision.

## The ten decks (L15 and L16)

| # | File | What it is | LibreOffice 26.8 (local, filled by X10): opens; pages for slides | PowerPoint: app and version | PowerPoint: opens cleanly (y/n) | PowerPoint: repair prompt (y/n) | PowerPoint: looks as the source deck (y/n) | Google Slides: imports (y/n) | Notes |
|---|------|------------|------|------|------|------|------|------|-------|
| 1 | `text-basic.pptx` | Basic text | opens; 4 pages for 4 slides | pending: Bharat | pending: Bharat | pending: Bharat | pending: Bharat | pending: Bharat | |
| 2 | `text-rich.pptx` | Rich text | opens; 2 pages for 2 slides | pending: Bharat | pending: Bharat | pending: Bharat | pending: Bharat | pending: Bharat | |
| 3 | `shapes-presets.pptx` | Every preset geometry | opens; 9 pages for 9 slides | pending: Bharat | pending: Bharat | pending: Bharat | pending: Bharat | pending: Bharat | |
| 4 | `images.pptx` | Images | opens; 4 pages for 4 slides | pending: Bharat | pending: Bharat | pending: Bharat | pending: Bharat | pending: Bharat | |
| 5 | `tables.pptx` | Tables | opens; 3 pages for 3 slides | pending: Bharat | pending: Bharat | pending: Bharat | pending: Bharat | pending: Bharat | |
| 6 | `groups-connectors.pptx` | Groups and connectors | opens; 2 pages for 2 slides | pending: Bharat | pending: Bharat | pending: Bharat | pending: Bharat | pending: Bharat | |
| 7 | `layouts-masters.pptx` | Masters and layouts | opens; 5 pages for 5 slides | pending: Bharat | pending: Bharat | pending: Bharat | pending: Bharat | pending: Bharat | |
| 8 | `notes.pptx` | Notes | opens; 3 pages for 3 slides | pending: Bharat | pending: Bharat | pending: Bharat | pending: Bharat | pending: Bharat | |
| 9 | `charts.pptx` | Charts | opens; 4 pages for 4 slides | pending: Bharat | pending: Bharat | pending: Bharat | pending: Bharat | pending: Bharat | |
| 10 | `kitchen-sink.pptx` | Kitchen sink | opens; 7 pages for 8 slides (LibreOffice leaves the hidden slide out of the PDF) | pending: Bharat | pending: Bharat | pending: Bharat | pending: Bharat | pending: Bharat | |

## What the LibreOffice column is (filled by X10, local, not in CI)

LibreOffice 26.8.3.1 opened **37 of 37 decks, 0 failed**: every deck of `fixtures/pptx` and `e2e/fixtures` that the importer reads (35 of the 39 corpus files, the four others being the files it refuses on purpose) and the two e2e decks, each written again with `exportPptx` and converted to PDF (`lo-check.mjs --export-pptx`). The page count equals the slide count of the deck in 35 of them; in `hidden-sections` (5 slides, 1 hidden) and `kitchen-sink` (8 slides, 1 hidden) LibreOffice leaves the hidden slide out of the PDF, which gives 4 and 7 pages. This is not an opening in PowerPoint: PowerPoint is stricter, and the repair prompt is the failure CI and LibreOffice cannot see.

## What each export feature should show (look at these while the ten are open)

Checks per kind of export, as the exporter pull requests listed them. They are read against the ten decks above (a deck shows the feature only if its source has it).

| Fixture | Producer | App + version | Opens cleanly | Repair prompt | Notes |
| --- | --- | --- | --- | --- | --- |
| any `exportPptx` output with charts, SmartArt, OLE objects, audio or video, ink, transitions and animations (K14) | Spindle | pending: Bharat | pending: Bharat | pending: Bharat | Check that charts open and show their data (Edit Data opens the embedded workbook), SmartArt shows its graphic (PowerPoint regenerates it from the data part when the cached drawing is out of date), embedded objects open in their application, audio and video play from the poster frame, ink strokes show, transitions play, and animations run on the same shapes in the same order; none may prompt for repair. |
| any `exportPptx` output with pictures, tables, groups and connectors (K13) | Spindle | pending: Bharat | pending: Bharat | pending: Bharat | Check that pictures (crop, transparency, outline) and their media parts open without repair, tables keep spans, borders and fills (the table style is named but its definition is not written), rotated and flipped groups place their children where the source deck does, and connectors stay glued to their shapes when a shape is moved. |
| any `exportPptx` output with notes and comments (K13) | Spindle | pending: Bharat | pending: Bharat | pending: Bharat | Check that the notes master and notes slides show the speaker notes in Notes Page view with the formatting of the source, and that the legacy comments (with replies, from `p15:threadingInfo`) open in the comments pane under the right authors; modern comments arrive as legacy ones. |
| any `exportPptx` output with text and shapes (K12b) | Spindle | pending: Bharat | pending: Bharat | pending: Bharat | Check that text boxes, placeholders, fills, outlines, bullets, fields and hyperlinks look as in the source deck, and that the list style `a:lstStyle` written on each shape gives the right default size and colour. |
| any `exportPptx` output (K12a) | Spindle | pending: Bharat | pending: Bharat | pending: Bharat | Check that the master written without `p:bg` and with a single empty `a:lvl1pPr` in `p:txStyles` opens without a repair prompt and shows the layouts' placeholders. |
