# Changelog

All notable changes to Spindle are documented here. The format follows
[Keep a Changelog](https://keepachangelog.com/en/1.1.0/), and the project
follows [Semantic Versioning](https://semver.org/) (pre-1.0: minor versions may
contain breaking changes). All `@b32nio/spindle-*` packages are versioned in
lockstep.

## [Unreleased]

### Added

- **`@b32nio/spindle-io`: new optional package for XLSX and DOCX import/export.** The readers/writers
  (`exportXlsx`/`importXlsx`/`detectXlsxLoss`, `exportDocx`/`importDocx`/`detectDocxLoss`) and their
  dependencies (`exceljs`, `docx`, `jszip`, `fast-xml-parser`) moved out of `@b32nio/spindle-shared`, so
  Phase 1 fidelity work grows there instead of in shared's always-on path. Subpaths `@b32nio/spindle-io/xlsx`
  and `/docx` load one format only; the root re-exports both plus the CSV helpers. See `packages/io/README.md`.
- **Full DOCX loss report.** `detectDocxLoss(bytes, { detail: 'full' })` (`@b32nio/spindle-io/docx`) and
  `inspectDocx(bytes, { detail: 'full' })` (`@b32nio/spindle-docs-core`) additionally report ten new ids for
  content the importer flattens or ignores: `docx.sections`, `docx.namedStyles`, `docx.tableFormatting`,
  `docx.tableStructure`, `docx.paragraphFormatting`, `docx.listFormatting`, `docx.bookmarks`,
  `docx.headerFooterVariants` and `docx.sectionProperties`, plus a long tail (`docx.trackedMoves`,
  `docx.formattingRevisions`, `docx.dropCaps`, `docx.watermarks`, `docx.pageBorders`, `docx.lineNumbers`,
  `docx.hyphenation`, `docx.tabStops`, `docx.rtl`, `docx.ruby`, `docx.embeddedFonts`,
  `docx.altChunk`, `docx.legacyForms`), and `docx.fields` lists its field kinds in `where`.
  The default report (`detail: 'summary'`), and so the import-confirmation dialog, is unchanged apart from the
  count fixes below. The new detectors parse the XML instead of matching text.

- **Section breaks in the ProseMirror document and in collaboration.** `docsSchema` gains a top-level
  `section_break` node (attribute `sectionId`) that ends a section; the last section has none, so a document without
  breaks is one section as before. `documentToProseMirror` and the new `sectionsToPmDoc` write the breaks, and
  `proseMirrorToDocument` reads them back into `sections` (a document without breaks still gives
  `existingDoc.sections[0]`). The shared Yjs document now carries every section: `hydrateYDocFromData` no longer
  rejects more than one section, and `serializeYDocToData`/`getData` under collaboration return them with their page
  setup, header, footer, numbering and vertical alignment. Existing single-section Y documents need no migration.
  The editor still draws one flow, so a multi-section document attached to a room shows as one run until the section
  editing work lands.
- **`getCollabBlockers(document)`** (`@b32nio/spindle-docs-core`) lists content the shared layout cannot hold (no
  sections, duplicate section ids, unknown block or inline types), and `attachCollab` now rejects such a document
  with a `CollabBlockedError` that carries the list, so nothing is dropped silently. It is empty for the documents
  the importers produce today.
- **Collaboration schema version.** The shared document records `meta.schemaVersion` (`COLLAB_SCHEMA_VERSION`, now 2;
  a missing value means 1). `attachCollab` rejects with a `CollabSchemaVersionError` when the room was written with a
  newer version than the client supports, before seeding or editing anything.
- **Layout across sections (engine).** `computeSectionedLayout` (`@b32nio/spindle-docs-react`) paginates a document of
  several sections: each section is laid out with its own page size, orientation and margins, starts on a new page, on
  the same page (continuous, when the page setup is the same) or on the next even or odd page (a blank page is added
  when needed), restarts or continues the page number and carries its number format, and each page records which header
  and footer variant (first page, even page, default) it shows. `PageLayout` gains the optional `sectionIndex`,
  `pageConfig`, `top`, `pageNumber`, `pageNumberFormat`, `headerFooterVariant` and `isBlank`, `getPageY` and
  `findPageAtY` follow pages of different heights, and `formatPageNumber`, `resolveInheritedContent` (a section with no
  header or footer shows the previous section's) and `proseMirrorToSectionedFlowBlocks` are exported. A layout of one
  section is the same as before. The editor does not use it yet.
- **DOCX: how a section starts is kept.** `w:type` of a section (continuous, even page, odd page; a new page is the
  default and is not kept) is imported into the additive `DocSection.breakType` / `Section.breakType` and written back,
  and travels through `getData`/`setData` and the shared document.
- **Editor: every section of a document is shown.** `DocumentEditor` passes all sections to `TrueLayoutEditor`
  (new `sections` and `onSectionsChange` props, `TrueLayoutSection`), which lays them out with
  `computeSectionedLayout`: each page has its own size, orientation and margins (pages of different widths are centred),
  each section is measured at its own content width, and headers and footers follow the section (a section with none
  shows the previous one's) including first-page and even-page variants and the page number restart and format. Edits in
  any section are written back to that section, and deleting a section break merges the section into the next one. The
  rulers and page setup act on the section of the active page, and editing a header or footer edits the section that owns
  it (`onHeaderChange`/`onFooterChange` get the section id as a second argument). Not laid out yet: columns, vertical
  alignment, and per-fragment margins for continuous sections.
- **Sections can be inserted, removed and set up in the editor.** The toolbar has a Section break menu (next page,
  continuous, remove): a break ends the section before it (the content before it becomes a new section with a copy of the
  setup, the section after keeps its own and starts the way the break says and inherits the header and footer). New
  `insertSectionBreak(sectionId)` and `removeSectionBreak()` commands (`createCommands`) and
  `DocumentImpl.splitSection(sectionId, newSectionId, breakType?)`, which also adds the new section to the shared document
  while collaboration is attached. Page setup asks whether it applies to this section or the whole document (the modal's
  `onConfirm` gets the scope as a second argument), and the header/footer editor of a later section has "Link to
  previous" (`onHeaderFooterLinkChange`). `docx.sections` is removed from the full loss report, since sections are now
  shown and editable.
- **DOCX comments are imported.** `importDocx` reads `word/comments.xml`, `commentsExtended.xml` (replies and the
  resolved state) and `people.xml` (author ids), anchors each thread to its commented text across runs, links,
  paragraphs and table cells, and returns the threads in the additive `DocumentImportResult.comments`
  (`DocCommentThread`, `DocComment` in `@b32nio/spindle-shared/export/docx`); the anchored runs carry the additive
  `commentThreadId` on `DocRunBase`. `importFromDocx` fills the document's comment store, so threads appear in the
  existing comments sidebar with author, initials (additive `Comment.authorInitials`), date, replies and resolved
  state. Overlapping comments are tagged with the innermost thread (all threads keep their anchor quote), a comment
  with no surviving anchor stays as a thread without one, and damaged comment parts import what they hold plus a
  warning.
- **DOCX comments are exported.** `exportDocx` accepts the additive `DocumentExportInput.comments` and writes
  `word/comments.xml`, the range markers and reference runs, `commentsExtended.xml` (reply parentage and the
  resolved state, on every comment of a resolved thread) and `people.xml`, with content types and relationships.
  `exportToDocx` passes the document's threads and the runs' `commentThreadId`. Author, initials, date and reply order
  survive a round trip, and a thread with no surviving anchor is written as a collapsed range at the start of the
  first body paragraph so it is not lost. Comment dates are written without fractional seconds; the placeholder date of
  an undated comment is omitted. LibreOffice reads the result (comments, replies, resolved state).

- **DOCX styles are resolved into the formatting you see.** `importDocx` now reads `word/styles.xml` fully:
  `docDefaults`, the default paragraph style, `basedOn` chains (loops and missing bases are survived), paragraph and
  character styles (`pStyle`/`rStyle`, including the `Hyperlink` style on links), toggle properties (bold, italic,
  small caps, strike: overridden inside one chain, XOR-ed between the paragraph and character style, set outright by
  direct formatting), numbering carried by a paragraph style (`numId` 0 switches it off), and paragraph alignment,
  spacing and indents through the chain. The effective values are written into the existing run and paragraph fields,
  so runs and paragraphs gain formatting they previously lost (paragraph spacing from the defaults, heading sizes and
  colours, link colour and underline, callout styles). A heading is recognised by its `Heading N` name, else by an
  outline level in its style chain (level 10 means body text), else through a `Heading N` ancestor; a heading numbered
  through its style stays a heading.
- **DOCX theme fonts and colours are resolved.** `importDocx` reads `word/theme/theme1.xml` (major/minor Latin fonts and
  the colour scheme) and resolves `asciiTheme` fonts, `themeColor` text colours and `themeFill` shading with their
  `themeTint`/`themeShade` modifiers, in `docDefaults`, styles and direct formatting. A theme reference takes precedence
  over the literal value next to it; the literal is kept when there is no theme or the slot is missing, and when Word's
  recorded colour is within a few steps of the computed tint/shade it is used as the exact value.

- **DOCX paragraph, run and list properties.** Import and export now carry line spacing (single, 1.5, double,
  any multiple, at least, exactly), left, right, first-line and hanging indents, keep-with-next, keep-lines-together
  and page-break-before, all capitals (`w:caps`), hidden text (`w:vanish`), the high-ANSI font as a fallback for the
  Latin font, and East Asian and complex-script fonts (kept only where they differ from the Latin font). Numbered lists
  keep their first number, continue counting after an interruption and restart where Word restarts them (the
  additive `listItem.start`); every separate numbered list in an exported file now restarts instead of carrying on
  counting from the previous list. Interchange additions (all optional): `DocParagraphStyle.rightIndentPt`,
  `lineSpacingCustom`, `keepWithNext`, `keepTogether`, `pageBreakBefore`, `DocRunBase.allCaps`, `hidden`,
  `fontFamilyEastAsia`, `fontFamilyComplex`, `listItem.start`.
- **Editor: paragraph formatting is part of the editor document.** `ParagraphBlock`, `HeadingBlock` and
  `ListItemBlock` share the new `ParagraphFormat` fields (`lineSpacing`, `spaceBefore`, `spaceAfter`, `leftIndent`,
  `rightIndent`, `firstLineIndent`, `keepWithNext`, `keepTogether`, `pageBreakBefore`), `TextStyle`/`TextRun` gain
  `allCaps`, `hidden`, `fontFamilyEastAsia` and `fontFamilyComplex`. The ProseMirror schema carries them as optional
  attrs on `paragraph` and `heading` and as new `allCaps` and `hidden` marks, so they survive editing and collaboration
  (they are shared through the Yjs document like every other attr and mark). The layout honours left, right and
  first-line indents, spacing, multiple line spacing, small caps, all caps and numbered-list start values; keep-with-next,
  keep-lines, page-break-before and `atLeast`/`exactly` line heights are stored and exported but not laid out yet, and hidden
  text is shown dimmed rather than removed (the caret and selection mapping needs every character painted).

- **DOCX named styles are kept and exported.** Import keeps the ids, names, `basedOn`/`next`/`link`, default flag,
  outline level and own run/paragraph properties of the paragraph and character styles a document uses (and the styles
  they refer to) in the additive `DocumentImportResult.namedStyles` (`DocNamedStyle`), and tags blocks and runs with
  the additive `namedStyleId` (`DocParagraphStyle`, `DocRunBase`). `exportDocx` accepts
  `DocumentExportInput.namedStyles` and writes the styles into `styles.xml` (a built-in style of the same id, such as
  `Heading1` or `Hyperlink`, is replaced by the document's definition) with `pStyle`/`rStyle` references, so Word shows
  "Callout", "Accent Word" and the like in its style list. A reference to a style the document no longer defines is
  left out of the file. Word's implicit `ListParagraph` on list items and `Hyperlink` on links are not kept as named
  styles (the writer applies them again).
- **Editor: named styles in the document model.** Additive `DocumentData.namedStyles` (`NamedStyle`),
  `DocumentImpl.getNamedStyles()` / `setNamedStyles()`, `namedStyleId` on `ParagraphFormat` (paragraph, heading and
  list-item blocks), `TextRun` and `InlineLink` (distinct from the existing style-pool `styleId`). In ProseMirror the
  paragraph and heading nodes gain a `namedStyleId` attr and there is a new `namedStyle` mark, and in the Yjs
  document a new `namedStyles` map, so styles and references sync in collaboration (a late joiner receives the room's
  styles; no migration is needed). There is no style gallery or style editing UI yet.

- **DOCX table formatting is imported and exported.** Import keeps table and cell borders (line style, width, colour), cell
  shading, vertical alignment, repeating header rows (`w:tblHeader`), `w:cantSplit`, column widths (`w:tblGrid` and `w:tcW`),
  the table style id and `w:tblLook`. A table style's conditional formatting (header and total rows, first and last column,
  banded rows and columns, corner cells, resolved through the style's `basedOn` chain and the table's `tblLook`) is applied to
  the cells it reaches: shading, borders, vertical alignment and text properties land on the cells and their runs, below the
  paragraph and run formatting. Table styles are kept in `namedStyles` (`kind: 'table'`, with the additive `table` member holding
  borders, whole-table and per-`tblStylePr` formatting) and written back to `styles.xml`; the export writes borders, shading,
  header rows, `cantSplit`, vertical alignment, widths, the table style and `tblLook`. `docx.tableFormatting` is removed from the
  full loss report.
- **Editor: table formatting in the document model.** Additive `TableBorders`, `TableLook` and `CellVerticalAlign` types;
  `borders`, `look` and `namedStyleId` on `TableBlock`, `borders` and `verticalAlign` on `TableCell`, `repeatHeader` and
  `cantSplit` on `TableRow` (matching attributes on the ProseMirror table nodes, so they sync over Yjs), and
  `NamedStyle.table`. The page painter and the measurer draw cell borders, vertical alignment and cell widths; a table with no
  `borders` keeps the default grid and a table whose `borders` is `{}` shows no lines. Repeating header rows and `cantSplit` are
  stored and exported; tables are not split across pages yet, so the editor does not act on them.
- **DOCX bookmarks and internal links are imported and exported.** A `w:bookmarkStart` becomes the additive `DocBookmarkRun`
  interchange member (`{ type: 'bookmark', name }`; `_Toc` and `_Ref` names kept, Word's `_GoBack` marker dropped), a
  `w:hyperlink` with `w:anchor` becomes a link whose `href` is `#name` (`url#name` with a target too), and the export writes
  `w:bookmarkStart`/`w:bookmarkEnd` and an internal hyperlink. A bookmark is kept as a point where it starts (its range is
  not preserved). Clicking an internal link in the editor scrolls to its bookmark. `docx.bookmarks` is removed from the full
  loss report.
- **Editor: bookmark in the document model.** Additive `InlineBookmark` in `InlineContent` and a `bookmark` inline atom in the
  ProseMirror schema (attr `name`) that syncs over Yjs. It takes no space on the page but counts as one position. Code that
  switches exhaustively over `InlineContent` or `DocInline` needs a `bookmark` case.
- **DOCX fields are kept with their cached result.** Import keeps every field other than `PAGE`/`NUMPAGES` (still page-number
  fields), `HYPERLINK`, tables of contents and legacy form fields as the additive `DocFieldRun` interchange member
  (`{ type: 'field', instruction, kind, result, dirty? }`): `REF`, `PAGEREF`, `SEQ`, `STYLEREF`, `DATE`, `TIME`, `TITLE`,
  `AUTHOR`, `NUMWORDS`, `IF`, `MERGEFIELD`, `SECTIONPAGES` and the rest, complex and `fldSimple`. The result is the text (or
  formatted runs) Word last computed; it is displayed as is and never recalculated, and the export writes it back as a
  complex field (begin, instruction, separate, result, end, `w:dirty` kept) so Word can refresh it. A field inside another
  field's result is part of that result. `HYPERLINK "url"` fields become links. A table of contents or index keeps its text as
  static paragraphs (the field itself is not kept), legacy form fields (`FORMTEXT`, `FORMCHECKBOX`, `FORMDROPDOWN`) still lose
  their value, and fields in headers and footers other than the page-number ones are still dropped with a warning.
- **Editor: generic field in the document model.** Additive `InlineField` in `InlineContent` (`DocumentData` blocks and table
  cells), a new `field` inline atom in the ProseMirror schema (attrs `instruction`, `kind`, `result`, `dirty`) that syncs
  over Yjs, and `docx.fields` now counts only what is not kept as a field (tables of contents, indexes, legacy form
  fields). Code that switches exhaustively over `InlineContent` or `DocInline` needs a `field` case.

- **DOCX table structure is imported and exported.** A table cell keeps all of its content: several paragraphs, lists,
  headings, images and tables nested in the cell (to a depth of 20; the corpus goes three deep) are read into the additive
  `DocTableCell.blocks`, with `content` still holding the cell's first paragraph that has text for code that does not read
  `blocks` (a cell of one plain paragraph has no `blocks`). The export writes the blocks back, ends a cell that finishes with a
  nested table with an empty paragraph as the file format requires, and numbers a list in a cell on its own. Merged cells are read
  more carefully: a vertical merge is extended once per row however many continuation cells sit under it, ends in a row that
  does not continue it, and a continuation cell with no merge above it keeps its content as an ordinary cell; a row that begins
  after skipped grid columns (`w:gridBefore`) gets an empty cell without lines in front so its cells stay in their columns. A
  rotated cell (`w:textDirection` `btLr` or `tbRl`) is recorded as the additive `textDirection` and written back (the editor
  still shows the text horizontally). The conditional text formatting of a table style no longer reaches a table nested in one
  of its cells. `docx.tableStructure` is removed from the full loss report.
- **Editor: cells of several blocks and nested tables.** Additive `TableCell.blocks` and `TableCell.textDirection` and a
  `textDirection` attribute on the ProseMirror cell nodes; they sync over Yjs like the other cell attributes (the cell nodes
  already held any block). The page painter and the measurer draw the paragraphs, list items (with a bullet or number),
  images and nested tables of a cell, with the document positions of each so clicking and selecting work inside a nested table.
  The table resize handles and the context menu act on the table under the pointer, not on the tables nested in it.

- **DOCX header/footer variants and section properties are imported and exported.** A section's headers and footers are
  chosen by `w:type` (default, first, even) instead of taking whichever reference comes first: `w:titlePg` becomes
  `differentFirstPage` with `firstPageParagraphs`, and the document's `w:evenAndOddHeaders` setting becomes the additive
  `DocHeaderFooter.differentOddEven` with `evenPageParagraphs`. Each section also keeps its page number restart and format
  (`w:pgNumType`, the additive `DocSection.pageNumbering`), vertical alignment (`w:vAlign`, `verticalAlign`) and text columns
  (`w:cols`, `columns`: count, spacing, separator, unequal widths). The export writes all of these, including first-page and
  even-page header and footer parts and the even/odd setting (a document written with a first-page header used to get no first-page
  part). `docx.headerFooterVariants` is removed from the full loss report, `docx.sectionProperties` now only counts chapter
  numbers in page numbers, and the effect of `docx.columns` reads "kept for export; laid out as a single column".
- **Editor: header/footer variants and section properties in the document model.** Additive `HeaderFooterContent.differentOddEven`
  and `evenPageBlocks`, `PageConfig.columns` (`PageColumns`), `Section.pageNumbering` (`PageNumbering`) and
  `Section.verticalAlign`, kept by `getData`/`setData` and by the shared Yjs document (`sectionsMeta`), so collaboration carries them.
  Nothing is laid out from them yet: the editor draws the first-page header and footer as before, and even-page headers, page
  number restarts and formats, vertical alignment and columns are stored and exported only.

- **DOCX content controls are kept, edited (check boxes) and written back.** A Word content control (`w:sdt`) of type rich
  text, plain text, drop-down list, combo box, date, check box, picture or building block (cover page, table of contents
  wrapper) is imported as a wrapper around the content it holds, at the block level (around paragraphs, lists, tables and
  other controls) and inside a paragraph, nested to any depth, with its title (`w:alias`), tag, lock, placeholder, list
  items, date format and value, and check box state. The export writes it back as a `w:sdt` with its properties. Additive
  interchange types `DocContentControl`, `DocContentControlRun` (a `DocInline` member, `type: 'contentControl'`) and a
  `DocBlock` member of the same type, and in docs-core `ContentControl`, `InlineContentControl` and `ContentControlBlock`
  (block type `'content-control'`). `getPlainText` reads through inline controls. Widening these unions can break a host's
  exhaustive `switch` at compile time.
- **Content controls in the ProseMirror document and in collaboration.** `docsSchema` gains a block node `content_control`
  (top level, table cells and other controls) and an inline node `content_control_inline`, with the control's properties as
  attributes; both are plain ProseMirror nodes, so they sync over Yjs like any other content and
  `getCollabBlockers` knows them (it looks inside them for types it does not know). The collaboration `schemaVersion`
  (`COLLAB_SCHEMA_VERSION`) is now 3: a client from before this change refuses to join a room written with it, and rooms
  written before it need no migration. Pasted HTML that carries a control (`data-content-control`) is validated, not trusted.
  New commands `toggleCheckboxControl(pos?)` and `findCheckboxControl`.
- **Editor: content controls.** The editor draws the content of a control as before, with a title chip in the left margin
  next to the first line of a block control (its title, tag or kind) and a faint tint and tooltip on the content of an inline
  one; placeholder text is grey. Clicking the glyph of a check box control toggles it (its state and glyph). Other control
  types are shown but have no picker yet, and a control's lock is kept and written back but not enforced.
- **DOCX legacy form fields keep their text.** `FORMTEXT`, `FORMCHECKBOX` and `FORMDROPDOWN` fields now import the text they
  display as plain text (it was dropped, with a warning). The form behaviour is still lost and is reported as
  `docx.legacyForms`.

- **DOCX footnotes and endnotes are imported, shown and written back.** A footnote or endnote reference becomes
  an inline reference that holds the text of its note (formatting, links, pictures, line breaks and fields), with the
  note's custom mark if it has one; the note parts (`footnotes.xml`, `endnotes.xml`, their relationships and the
  separator settings) are written on export, with Word's separator notes. Additive interchange type `DocNoteRefRun`
  (a `DocInline` member, `type: 'noteRef'`) and, in docs-core, `InlineNoteRef` (inline content `'noteRef'`). A note of
  several paragraphs is read as one paragraph with line breaks between them, and a table, list or picture-only structure
  in a note is not kept (reported as a warning for tables). Widening these unions can break a host's exhaustive `switch`
  at compile time. The loss report no longer counts the notes it imports: `docx.footnotes` and `docx.endnotes` now only
  count notes that nothing in the body refers to (or whose only reference is in a text box), and notes in a part that
  cannot be read.
- **Note references in the ProseMirror document and in collaboration.** `docsSchema` gains an inline atom `note_ref`
  (attributes `kind`, `noteId`, `customMark`) whose content is the note's text (only content a note can hold, so notes
  do not nest). It is a plain ProseMirror node, so it syncs over Yjs and `getCollabBlockers` knows it. The collaboration
  `schemaVersion` (`COLLAB_SCHEMA_VERSION`) is now 4: a client from before this change refuses to join a room written
  with it, and rooms written before it need no migration.
- **Editor: notes.** A reference is drawn as its number, a superscript (digits for footnotes, lower-case roman
  numerals for endnotes, numbered per kind in document order, or the custom mark). Footnotes are laid out at the
  bottom of the page their reference is on, under a separator; endnotes are collected in an area after the last block of
  each section. Clicking a reference scrolls to its note and clicking a note's number goes back to its reference.
- **Footnotes at the bottom of the page (layout).** The True Layout engine places a line (or a block that is not split,
  such as a table) on a page only if it fits together with the footnotes the page then carries; the line moves to the next
  page with its notes when it does not. A page gives at most half of its content height to notes: a note that does not fit
  continues on the next page, under a full-width separator, and notes still waiting after the last page get pages of
  their own. New in `@b32nio/spindle-docs-react`: `LayoutOptions.footnotes` / `SectionedLayoutOptions.footnotes`
  (`FootnoteHooks`) and `initialNotes`, `PageLayout.notes` / `.footnotes` / `.notesOnly`, `createFootnoteHooks`,
  `footnoteRefs`, `applyPageNotes` and `FootnotePlan`; a layout made without the hooks is unchanged. A continuous section
  that shares a page also shares its notes. `TrueLayoutEditor` has a `footnotesAtPageBottom` prop (default true; false
  puts the footnotes in the notes area at the end of each section as before).
- **Editor: insert and edit notes.** The toolbar has a Footnote menu (Insert footnote, Insert endnote, shown when the host
  `Toolbar` gets `onInsertNote`; `DocumentEditor` wires it) that puts a reference at the caret and opens a small editor
  over the new note's entry in the notes area; clicking a note's text edits it the same way, keeping its formatting, links
  and line breaks (Enter is a line break; Escape or clicking away ends the edit, as one undoable step). Deleting a
  reference removes its note and renumbers the rest, since numbers follow from where the references are. New
  `TrueLayoutEditorHandle.insertNote(kind)` and, in docs-core, `insertNoteReference`, `findNoteRef`, `noteOrdinalAt`,
  `nextNoteId` and `noteTextFragment`.

- **Table of contents.** The editor has a Table of contents menu in the toolbar (Insert, Update, Remove; shown when
  `Toolbar` gets `onTableOfContents`, which `DocumentEditor` wires). Insert puts a table of contents after the block the caret is
  in; it lists the headings of the levels its instruction asks for (`TOC \o "1-3" \h \z \u` by default: levels 1 to 3, with
  links, page numbers shown) with a dotted leader and the page number at the right, an entry per heading, each linking to a
  `_Toc` bookmark that the heading gets when it has none (an imported heading keeps the bookmark it has). The page numbers are
  the ones the layout gives, in the format of the page (so a section with roman page numbers lists roman numerals). Update writes
  every table again from the headings and the pages they are on, as one undoable step; nothing changes a table on its own, so a
  table in a file keeps its numbers until it is updated. Remove deletes the table at the caret (the nearest one). Clicking an
  entry goes to its heading (the internal link of the bookmark). Not acted on yet: switches other than `\o`, `\h` and `\n`
  (`\t` styles, `\b`, `\f`, `\p`) stay in the instruction, headings are the only source (not paragraphs with an outline level
  or custom styles), and nothing lists headings of levels 7 to 9.
- **Table of contents in the model, in the ProseMirror document and in collaboration.** Additive block type `TocBlock`
  (`type: 'toc'`: `instruction` and the entries as `blocks`, one paragraph each, with the style `TOC1` to `TOC6`) and `docsSchema`
  gains a `toc` node (an atom holding its entry paragraphs; at the top level and in content controls, not in cells or list
  items), plain ProseMirror content that syncs over Yjs; `getCollabBlockers` knows it. The collaboration `schemaVersion` is now 5.
  New commands `insertTableOfContents`, `updateTableOfContents` and `removeTableOfContents`, `parseTocInstruction`, and
  `TrueLayoutEditorHandle.tableOfContents(action)`.
- **DOCX tables of contents are read and written back as fields.** A Word table of contents (a `TOC` field that starts in the first
  entry paragraph and ends after the last, in the body or inside a content control such as Word's Table of Contents building
  block) is imported as a table of contents block with the entries it showed, unchanged: links to the `_Toc` bookmarks, tabs, the
  `PAGEREF` fields with their cached page numbers, and the entry paragraph styles. Nothing recomputes them until the user updates
  the table. The export writes the field again: begin, instruction and separator in the first entry, each entry with a right tab
  and dotted leader at the margin, and the end in a paragraph of its own; an entry made in the editor (a link to a heading, a tab
  and a number) gets its number as a `PAGEREF` field of the heading's `_Toc` bookmark so Word can refresh the table (F9, or
  Update Field). No `updateFields` setting is written (it makes Word ask on open). Additive interchange block member
  `DocBlock` `{ type: 'toc'; instruction; blocks }`. A table of contents whose field does not end in the same body or control,
  has a table or a section break inside it, or is a simple field stays static text and is still reported. Entry paragraphs are read
  as plain paragraphs whatever their style; a link around the tab and the number is split at the tab.
- **Layout: a tab with a leader, and measuring a tab.** A paragraph can ask for a tab to be drawn as a dotted leader up to the text
  after it at the right (`ParagraphAttrs.tabLeader`; used by the entries of a table of contents), and `LinkRun.plain` draws a link
  like the text around it. The measurer treated a tab and the text after it as two pieces on the same line and gave the text twice;
  it is one piece now (this also affects tabs in imported text).

- **Tracked changes (insertions and deletions) are kept, shown and written back.** `w:ins` and `w:del` around runs and links
  (also inside table cells, content controls, smart tags and hyperlinks) are imported as the same text carrying the change, not
  applied: inserted text stays in the text, deleted text (`w:delText`) stays too, struck through, until the change is accepted
  or rejected (the review panel and suggesting mode are the next steps of this milestone). A run can be both inserted by one
  author and deleted by another. The export writes `w:ins`, `w:del` and `w:delText` with the author, date and id (the runs of a
  change share one element; ids that are not numbers, or are taken, get new ones), the link of a changed link inside the
  hyperlink. Additive: `DocRevision` / `DocRevisionMeta` and `revision?` on the interchange runs (`DocRunBase`), `RunRevision` /
  `RevisionMeta` and `revision?` on `TextRun` and `InlineLink`, and `docsSchema` gains the `insertion` and `deletion` marks
  (attributes `revisionId`, `author`, `date`; not inclusive), plain ProseMirror marks that sync over Yjs, so the collaboration
  `schemaVersion` is now 6; `getCollabBlockers` is unchanged (runs with a change are ordinary text). The editor draws insertions
  underlined and deletions struck through in the author's colour (like Word's All Markup; deleted text takes part in the
  layout) and shows a legend of the authors above the page (`RevisionLegend`). New helpers in docs-core: `authorColor`,
  `assignAuthorColors` (a colour per author of the document, the same on every client, nothing stored), `collectRevisions`,
  `revisionAuthors`, `documentRevisionAuthors`. Marked text takes the author's colour over its own (a link, a content-control
  placeholder), as in All Markup. Editing around changes: copying tracked text and pasting it gives the copy change ids of its own
  (author and date stay), so accepting or rejecting one place never touches the other (`freshRevisionIds`); text typed in the
  middle of a deleted run is live text, not part of the deletion (also through the editor's own input path and IME composition, dead keys and other browser-reported input, which never take the deletion; text typed inside someone else's insertion in Editing mode becomes part of that insertion, as it grows the change; typing over a selection that lies wholly inside a deletion replaces the struck-through text, as any edit in Editing mode that is not recorded; pasting plain text into a deleted run is live text too, while pasted HTML keeps its own marks; cut and paste, and drag and drop, also count as a paste, so a moved tracked range gets a new id); the plain text copied to the clipboard, `getPlainText` and `getPmPlainText` leave deleted text out (the final text; pass `includeDeleted` to keep it); a line break typed in tracked
  text (Shift+Enter) is a newline in the text, so its change survives collaboration. The DOCX writer no longer uses a regular
  expression look-behind (older Safari cannot parse one), writes a `w:date` without seconds with `:00` added (the file format requires the seconds) and a deleted run counts as content
  when a page break follows it. Copied tracked text now keeps its changes when pasted in the browser (the clipboard HTML was parsed as plain text style before: the parse rules of the change marks have a priority of their own). Updating a table of contents lists the final text of a heading (words in a tracked
  deletion are left out). The authors of the changes are collected when typing pauses, not on every key. The paragraph break between the paragraphs of a note no longer becomes part of a tracked change at the end of the paragraph before it, and the same change id from two authors counts as two changes in the list of changes.

- **Tracked moves, formatting changes, paragraph-mark and table-row changes are kept, shown and written back.** The two ends
  of a move (`w:moveFrom` / `w:moveTo` with their range markers) are read as a deletion and an insertion that share the name of
  the move (`moveId`) and written back with the range markers; a change of a run's formatting (`w:rPrChange`) keeps what the
  formatting was before (`formatChange`: the effective formatting, in the same fields as a run) next to the formatting now;
  likewise `w:pPrChange` for a paragraph (with the heading level it had); an inserted or deleted paragraph mark
  (`w:pPr/w:rPr/w:ins|w:del|w:moveFrom|w:moveTo`; a move of a paragraph mark is written as an insertion or deletion, as the writer's
  library has no move there) and an inserted or deleted table row (`w:trPr`). Additive: `DocRevisionMeta.moveId`,
  `DocFormatChange`, `DocRunFormat`, `DocParagraphFormat`, `DocBlockRevision`, `DocRevision.formatChange`,
  `DocParagraphStyle.revision` and `DocTableRow.revision` in the interchange types; `RevisionMeta.moveId`, `FormatChange`,
  `RunFormat`, `PreviousParagraphFormat`, `BlockRevision`, `RunRevision.formatChange`, `ParagraphFormat.revision` and
  `TableRow.revision` in docs-core. `docsSchema` gains the `formatChange` mark (attributes `revisionId`, `author`, `date`,
  `previous`; the formatting read back from pasted HTML is limited to known fields), a `moveId` attribute on the `insertion` and
  `deletion` marks, and the attributes `revisionInsertion`, `revisionDeletion` and `revisionFormat` on paragraphs, headings and table rows (one per kind of change, so two people suggesting different things on the same paragraph mark or row at once both keep theirs; the same kind from two people is last-writer-wins; after a concurrent split a record made on the whole paragraph stays with the first half, next to the insertion the split recorded there, not on the half that holds the original mark; a record read from another client is rebuilt from the fields it should have, and one without a usable id is ignored); all are plain ProseMirror content that
  syncs over Yjs; the collaboration `schemaVersion` is now 7 (a client at 6 would drop the `formatChange` mark and the new attributes, so it refuses to join such a room). A move that spans several paragraphs (what Word writes for a moved block) loses its shared name on import: its two ends are read as an ordinary deletion and insertion, with a warning, and are no longer paired in the editor. Pressing Shift+Enter in text that only has a formatting change inserts a newline character in the text (a `hard_break` node would not sync its change). The font names kept as the formatting before a change may contain any letter, digit or space (CJK names included). The editor draws the two ends of a move with a
  double line, a change of formatting alone with a dotted underline (the text keeps its colour), a bar in the margin beside a
  paragraph with a change, and a tint on the cells of an inserted or deleted row. `documentRevisionAuthors` also lists the authors of changes recorded on paragraphs and rows and of formatting changes, so they share out the palette like the others.

- **Review panel: accept and reject tracked changes.** `DocumentEditor` has a Review changes button in the toolbar that opens a
  panel listing the changes (author, date, what it did, the text) with Accept and Reject for each, for all of them and for all of
  one author's (a filter), a next and a previous change (the caret goes there and the page scrolls to it), and a choice of how
  changes show: **All markup**, **Final** (as if every change were accepted: deleted text left out, no markup) and **Original**
  (as if every change were rejected: inserted text left out, the formatting before a change back). In a read-only editor
  the panel has Accept and Reject disabled (see Changed). **The Final and Original views are read-only**: a banner ("Showing final text: switch to All markup to edit" / "Showing original text: ...") offers a one-click switch back to All markup (`RevisionViewBanner`), and the toolbar and rulers are hidden while a view is showing, as in a read-only editor; Accept and Reject in the panel still work there (they are explicit commands). The colours in the panel and the legend are shared out among every author of the document, as on the page (also for the author of the other end of a move). New prop `DocumentEditor.revisionView` (the view to begin with, of the type `RevisionView`, exported) and `TrueLayoutEditor.revisionView`;
  `proseMirrorToFlowBlocks` takes `revisionView` in its options (text a view leaves out keeps its length as zero-width spaces,
  so positions stay in step; in the Final and Original views rows and paragraph formatting are not shown as they were, only text and
  character formatting, a paragraph whose text a view hides stays as an empty line, and paragraph breaks are not hidden: a deleted mark still splits paragraphs in Final, an inserted one in Original). New optional `TrueLayoutEditorHandle.goTo(pos)` (optional, so code that implements or mocks the handle keeps compiling). The Next and Previous buttons of the panel step through the changes in document order, also through changes that start at one position or a move whose old place is above its new one; a move with several ends covers all of them; a settle that changes nothing no longer puts an empty step on the undo history. Accepting the deletion of the mark of an empty paragraph keeps the first paragraph's type.
  `ReviewPanel` and `RevisionViewBanner` (with `ReviewPanelProps`, `RevisionViewBannerProps`). In docs-core: `listChanges` (the changes of a document, runs of one change joined, the two
  ends of a move as one), `changeUnits`, and the commands `resolveChange`, `resolveAll` (all, or one author's) and
  `resolveSelection`, plus `settle`. Accepting keeps an inserted run, drops a deleted one, keeps new formatting, keeps an inserted
  paragraph mark or row and joins away a deleted one; rejecting does the reverse (the old formatting of a run, and the old
  formatting and heading level of a paragraph, come back; in a list item a former heading comes back as a paragraph). Joining two
  paragraphs (a paragraph mark that goes) keeps the first one's formatting and the second one's mark with its changes (a deletion of somebody else on the first mark moves to the joined mark, so rejecting a concurrent split keeps the other person's suggestion; the same happens when somebody deletes a mark that somebody else inserted earlier and the insertion is rejected: the deletion stays on the joined mark). A move
  is settled whole, also for one author (it belongs to the author of the end it went to). Everything one action does is one
  transaction, so one undo takes it back. Known limits: the Original view restores character formatting only (not links or the
  character style from before a change); a change mark on an inline object (an image, a field, a note reference) is still drawn in the Final and Original views, while the placeholder of a hidden link is plain text; rejecting all with an inserted paragraph mark before a table whose only row is also rejected joins the paragraph with the one after the table, while rejecting that mark alone leaves them apart; deleting text with a comment on it removes the comment's anchor and leaves the thread
  in the document; the legend counts changes the way the panel lists them (a move once, the runs of one change as one), not runs.
  The list of changes is kept only while the panel is open. Switching between editable and read-only (these views, a host's `readOnly`) no longer rebuilds the editor from the document it was mounted with: the editor reads `editable` live, so edits and accepted or rejected changes made before the switch stay.

- **Suggesting mode: typing creates tracked changes.** `DocumentEditor` has an Editing / Suggesting / Viewing mode switch
  above the page (props `mode`, `onModeChange`, `showModeSwitch`; uncontrolled by default; Viewing is read-only; never shown with
  `readOnly`). In Suggesting mode the author is the current user (`currentUser`). The new `suggestingPlugin` of docs-core (also
  `suggestChanges`, `suggestingKey`) puts what the user does into the state a suggestion would have left it in, in a transaction
  that joins the user's in the undo history: typed or pasted text gets an insertion mark (consecutive typing is one change), deleted
  text is put back with a deletion mark (text the same author inserted themselves is just removed; backspaces and deletes move
  the caret over the kept text), Enter marks the paragraph break inserted, joining paragraphs keeps the break marked deleted
  (a pasted paragraph does not bring the formatting-change record of its source; Enter then Backspace leaves no trace, also after typing in the new paragraph, and the records another person had on the paragraph mark are kept; the first Backspace
  at the start of a paragraph moves the caret before the deleted break, so the second one deletes the character before),
  text typed in the middle of another author's deletion is an insertion of its own, never part of the deletion, a change of character formatting records the formatting before, on text only (`formatChange`; an image, field, bookmark or other object in the range keeps the formatting without a record and the notice says so; none
  when it is put back, or on the author's own insertion), a change of a paragraph's formatting or type records the old formatting.
  What cannot be recorded (a list, table, image or other structure inserted or deleted, wrapping blocks in a list, an inline image, field, bookmark, note reference or content control, which would lose a mark in collaboration because marks sync on text only; a paragraph pasted with such an object is inserted directly) is left as
  the user made it and `TrueLayoutEditor.onSuggestionNotice` / a notice above the page says so. (A transaction that a host plugin appends is recorded like the user's own edit.) Changes from collaborators, undo
  and redo, and accepting or rejecting in the review panel are never suggested. New `TrueLayoutEditor` props `suggesting`,
  `suggestAuthor` and `onSuggestionNotice`; new `ModeSwitch` component and `EditorMode` type. Formatting several marks in one
  transaction (clear formatting) records the formatting before the first of them, the selection stays a range after a format,
  a line break typed or deleted is kept as text of the tracked run (so it syncs with its change), and notices go out after the
  transaction was applied. Limits: only the body text is suggested (an edit in a header or footer is made directly, and a notice
  says so once per mode; a note edited in place is recorded as a replacement of its whole text: the old text deleted, the new
  text inserted; a change to the properties of a list, table, image, form control or other structure, and Increase / Decrease indent, are made directly, with a notice; Enter in a list item is recorded as an inserted paragraph mark, lifting an item out of its list with Backspace is made directly; a link or
  a comment added inside someone's change is not recorded; text composed with an IME is recorded like typing but has not been tried with a real input method), and a change is continued by the same author name, with no time limit, so two people with one display name
  share a change. `RevisionLegend` keeps its own band unless drawn with the new `bare` prop (which `DocumentEditor` uses). Formatting text that carries another person's formatting change is applied directly, with a notice (rejecting their change brings back the formatting from before it). The mode switch group is labelled "Editor mode", and the notice is announced through a live region that is always present.

- **Tracked changes between collaborators.** In a shared document the author of a suggestion is the name the user joined under
  (`CollabIdentity.displayName`, before the provider's `currentUser`), and people who are in the room are drawn in the colour of
  their cursor: new `collabAuthorColors(handle)` (docs-core, also from `@b32nio/spindle-docs-core/collab`) reads it from the
  presence (awareness), `assignAuthorColors`, `revisionAuthors` take a `preferred` map of such colours (the others share out the
  palette, never a taken colour), `ConversionOptions.authorColors`, `TrueLayoutEditor.authorColors` and `ReviewPanel.authorColors`
  carry it, and the legend, the panel and the markup agree. The collaboration `schemaVersion` is not raised again (7, for the
  tracked-change marks and attributes): a client from before them refuses to join such a room. Suggestions, and accepting and
  rejecting them, are ordinary edits of marks and attributes, so they merge, converge and survive being made offline like other
  edits (tests with three and four clients, concurrent accepts and rejects of one change, and a person who was never part of
  the suggestions settling them all; two people splitting and deleting the mark of one paragraph at once keep both suggestions
  and settle them one by one, also in the browser, with the two offline). Limits: two people suggesting the *same* kind of change on one
  paragraph mark or row at once leave one of the two (the same everywhere), and when one splits a paragraph while another marks
  its mark, the other's record lands on the first half; text a person adds to a change while someone else settles it is settled
  with it; two people with one display name are one author, in the smallest of their cursor colours (and a blank joined name falls
  back to the current user). Comments still carry the provider's `currentUser`, not the name the user joined under.

### Changed

- **A read-only `DocumentEditor` shows a Review-only toolbar.** With `readOnly` (or `mode="viewing"`) the toolbar used to be
  hidden, so reviewers had no way to open the review panel. It now shows the Review changes button alone (nothing else is
  offered, and nothing in the document can be edited); the button is there as in an editable editor (whenever `showToolbar` is
  not `false`). In the panel opened from a read-only editor the Accept / Reject buttons (one change, all, all of one author's)
  are shown but disabled (`disabled` and `aria-disabled`) and do nothing, while the next and previous change and the All markup /
  Final / Original switch work; the document stays read-only. New optional `ReviewPanel` prop `resolveDisabled`, and a
  `ReviewToolbar` component (the Review button alone) for hosts that build their own toolbar. Before, such a panel hid Accept and
  Reject. Scenario D-REV-11.

- **DOCX loss report: `docx.trackedInsertions`, `docx.trackedDeletions` and `docx.trackedMoves` are gone, and `docx.formattingRevisions`
  counts only what is still lost**: insertions, deletions and moves of text, of paragraph marks (also in a table cell of one
  paragraph, which keeps its block when its paragraph has a change, like the export does) and of table rows are kept. What
  is left: the formatting change of a paragraph mark's own formatting, a paragraph change of numbering, tab stops, borders or
  shading (the old value is not kept, so rejecting cannot restore it) and changes of tables, table rows, cells and sections (`w:tblPrChange`,
  `w:trPrChange`, `w:tcPrChange`, `w:sectPrChange`, and the cell changes `w:cellIns`, `w:cellDel`, `w:cellMerge`, whose cell is imported as an ordinary cell), and `docx.trackedBlockChanges` / `docx.trackedHeaderFooterChanges`. A change inside a field result is not kept, and neither is a formatting change on a run with no text of its own (a field result, an image, a note reference); each adds a warning. A paragraph whose only content is an image keeps its paragraph (and the change of its mark); a tracked change of the mark of a page-break or rule paragraph is reported as lost (`docx.trackedStructureChanges`, plus a warning). A formatting change (`w:pPrChange`) in a header or footer is counted with the other changes there. Text moved away (`w:moveFrom`) is skipped in a comment's text and counts as content before a page break. The `w:id` of a change is no longer renumbered when a move's range markers are written, and pasting renews a numeric record id too.
- **Tracked insertions and deletions are no longer applied on import.** Before, `w:ins` text came in as ordinary text and
  `w:del` text was dropped. Now both are in the document, as marked text (see above), so the text of a document with
  deletions is longer than before. A change around a field is not kept as a change (an inserted field stays as it is, a deleted
  one is dropped, with a warning), as are a deleted image and a deleted note reference (dropped, with a warning); an inserted
  image or note reference stays as ordinary content, with a warning. Headers and footers keep no tracked changes: deleted text is
  dropped, inserted text stays as ordinary text (warnings, and `docx.trackedHeaderFooterChanges` in the loss report). Changes
  around whole paragraphs or tables are counted as `docx.trackedBlockChanges` (their content is not imported). A change without
  an id gets a number that is unique in the import. A line break inside changed text keeps the change (it stays in the text node
  in the editor, because the collaboration binding keeps marks on text only), and the export drops characters XML cannot carry
  from an author and a date that is not a date (a date out of range is dropped too, and two authors' changes with the same id get two `w:id`s). The still-lost changes around a field, an
  image or a note reference, and deleted text in a field result, are counted as `docx.trackedChangesNotKept` in the loss report (a `w:moveFrom` or `w:moveTo` around them too, and a change inside another one counts once); a deleted image in `mc:AlternateContent` is dropped like a plain one.
- **DOCX loss report: `docx.contentControls` counts only what is still lost** (repeating sections, data-bound, equation,
  citation, bibliography and group controls, and controls wrapping table rows or cells, whose content is kept without the
  control), by reason in `where`, in both detail levels; it counted every `w:sdt` before. `docx.fields` no longer counts the
  legacy form fields (see `docx.legacyForms`), and no longer counts a table of contents the importer reads as a block (it counts one that stays static text, and indexes). The DOCX fidelity harness now counts the text inside content controls.
- `@b32nio/spindle-sheets-core` and `@b32nio/spindle-docs-core` now depend on `@b32nio/spindle-io` and load it
  lazily on first XLSX/DOCX open or save (public APIs unchanged).
- `@b32nio/spindle-shared` no longer depends on `exceljs`, `docx`, `jszip` or `fast-xml-parser`.
- All packages bumped to 0.4.1 (lockstep; 0.4.1 is the first release containing `@b32nio/spindle-io`).

### Deprecated

- `@b32nio/spindle-shared/export/xlsx` and `/export/docx` functions: they keep working as async shims that
  load `@b32nio/spindle-io` on demand (now an optional peer dependency, so install it if you use them).
  Import from `@b32nio/spindle-io/xlsx` / `/docx` instead. Types and import-loss helpers stay in shared;
  `@b32nio/spindle-shared/export/csv` is unchanged.

### Fixed

- **Rejecting an inserted paragraph mark that somebody else later deleted no longer leaves a deletion nobody suggested.** When Ada
  presses Enter in Suggesting mode and Bo then deletes that break, Bo's deletion record now says which insertion it was made on top
  of (`onInsertion`, an optional field of the free-form record; the collaboration schema stays at version 7). Rejecting Ada's
  insertion joins the paragraphs and drops that deletion, so a later Accept all no longer merges two paragraphs that nobody suggested
  merging. Accepting Ada's insertion keeps Bo's deletion as an ordinary pending change. A deletion record without the field (a split
  and a deletion made at the same time by two people, or a DOCX that has both records on one paragraph mark) still moves to the
  joined mark when the insertion is rejected, so both stay open and can be settled one by one; that is the remaining known limit
  (`documentation/collaboration.md`). The DOCX reader never sets the field and the writer does not write it, so files are unchanged.

- **Editing no longer lays the document out with the settings the editor first rendered with.** After a keystroke the editor used
  the layout function from its first render, so later changes of `footnotesAtPageBottom`, `revisionView` or `authorColors` were
  undone as soon as the user typed (the Final view showed its markup again). It uses the current one now.
- **Switching an editor to read-only and back no longer resets the document.** `TrueLayoutEditor` rebuilt its ProseMirror view (and
  seeded it again from the initial content) whenever `editable` changed, so the edits made before the switch were lost on screen.
  It now reads `editable` live. (Needed by the Viewing mode.)
- **DOCX loss report: `docx.namedStyles` is gone** (the style names are now imported and exported).
- **A paragraph's `indent` is a level of 24 px, not pixels.** The DOCX importer stored pixels in `indent` (the editor's
  indent command stores levels), so an imported indent of 48 px was laid out as 48 levels. The importer now sets
  `leftIndent` (pixels), and the exporter writes `leftIndent` plus 24 px per `indent` level.
- **Spacing of 0 survives editing.** An explicit zero space before/after a paragraph was dropped when the editor wrote
  its document back (and in collaboration), so it came back as the default.
- **DOCX loss report: `docx.paragraphFormatting` is gone and `docx.listFormatting` reports number formats only** (line
  spacing, indents, keep-with-next, page-break-before, hidden text, custom list starts and restarts are imported).
- **DOCX export keeps list item spacing and indents** (they were written for paragraphs and headings only).
- **DOCX import: a paragraph with `numId` 0 is not a list item** (it used to be treated as a numbered one).
- **DOCX loss report: `docx.namedStyles` effect narrowed.** The style's formatting is now applied to the text; only the
  style name is not kept.
- **DOCX loss report: `docx.comments` is reported only for comments that could not be read** (a damaged comments
  part), since readable comments are now imported.
- **DOCX import no longer drops text.** Tabs (`w:tab`, `w:ptab`) are imported as `\t`, line breaks (`w:br`
  other than page breaks, `w:cr`) as `\n`, soft and non-breaking hyphens as U+00AD and U+2011, and the text inside
  `w:smartTag`, `w:customXml`, content controls (`w:sdt`: inline, block, in table rows, cells and cell content, and
  in headers and footers), tracked insertions (`w:ins`) and `w:ruby` base text is kept. The wrappers themselves
  are still lost (tracked changes are kept as such since the tracked-changes entry above), content controls lose their type, tag, placeholder and lock, and ruby reading marks are dropped.
  `exportDocx` writes `\t` as `w:tab` and `\n` as `w:br`. Placeholder text of content controls is now imported
  as ordinary text. The editor measures text with `white-space: pre-wrap`, like the pages it paints, so tabs get
  a visible width (default tab stops; custom tab stops are still not imported), and header/footer text keeps tabs
  and line breaks.
- **DOCX loss report: effects narrowed.** `docx.trackedInsertions` and `docx.contentControls` keep their counts but
  now say the text is kept and what is lost, and `docx.ruby` says only the reading marks are lost. Tabs, line
  breaks and smart tags are no longer reported because nothing of them is dropped.
- **DOCX loss report: `docx.charts` and `docx.floatingImages` count what their labels say.** `docx.charts`
  counted XML parts under `word/charts` and `word/diagrams` (one SmartArt is several parts) and now counts chart
  and SmartArt objects referenced from the document; `docx.floatingImages` counted every `wp:anchor`, including
  anchored shapes and text boxes, and now counts anchored pictures only.
- **DOCX loss report: `docx.fields` counts a complex field once** even when its instruction is split across
  several runs (for example `IF 1 > 0 ...`, which was counted twice).
- **DOCX: landscape sections no longer lose their orientation on a round trip.** `exportDocx` handed the `docx`
  library an already-swapped page size and the library swapped it again, so a landscape section was written
  as 8.5x11in with `w:orient="landscape"` and re-imported as portrait-shaped. The writer now emits the on-page
  size (width larger than height for landscape), and the reader also accepts landscape written with
  `w:w` < `w:h` or with `w:w` > `w:h` and no `w:orient`. `PageConfig.size` keeps its natural-size convention.
- **DOCX import: accurate warnings for drawings that are not pictures.** `importDocx` reported every `w:drawing`
  without a picture as "An embedded image could not be resolved". Drawings are now classified by their
  `graphicData` URI: charts, SmartArt diagrams, shapes/text boxes/groups and embedded-object previews each get
  their own warning, linked (`r:link`) pictures get "A linked picture was skipped" and are never fetched, and the
  "could not be resolved" warning is kept only for real pictures. Warning text is observable by hosts; no content
  or loss-report change. Anchored non-picture drawings now carry the kind-specific warning instead of the
  floating-image one.

### Security

- **XLSX, PPTX and DOCX import: a zip entry whose name has a `..` or `.` segment, an empty segment (`a//b`), a name another entry has, or a name that is not valid UTF-8, is refused.** The importers' part-name check ran on the names the zip library (JSZip) hands back, and JSZip resolves `..`, `.` and empty segments when it loads an archive (`xl/../xl/workbook.xml` becomes `xl/workbook.xml`, `./x` becomes `x`), so the check never saw them. An entry so named was read through: `../evil.xml` read as a stray part, and an entry that resolved to the name of a real part replaced it when it came later in the archive (the last entry of a name wins): `xl/../xl/worksheets/sheet1.xml`, `word/../word/document.xml`, `ppt/slides/../slides/slide1.xml`, `./_rels/.rels`, `xl//workbook.xml`; one that replaced `xl/_rels/workbook.xml.rels` made the XLSX import throw a plain `Error`. Nothing was written outside the package. The library also loads an entry under the name in its local header (not the central directory's) or under a Unicode-path extra field, so those were read through too. `openSafeZip` (`packages/io/src/common/safe-zip.ts`) now reads the end-of-central-directory record, the central directory and the local headers itself (`zip-names.ts`, no zip library, the zip64 records and data in front of the archive followed as the library does) before the library loads anything, and refuses the whole archive with the same error as the other unsafe names (`ImportError` `corrupt`, "The file is damaged or unsafe (it contains a part with an invalid path)") when any name an entry can be loaded under has a `.` or `..` segment or an empty inner one, or when two entries can be loaded under one name; and after the load it refuses a listed name the scan did not read from the file and a listing whose number of names differs from the number of entries the scan read (the load creates no folder for the parents of a name, so every name it lists is an entry of the file), so a library that changed would not open the gap again. A name that is not strictly valid UTF-8 is refused as well, in the central directory, the local header or the Unicode-path field: the zip library decodes names with its own decoder where there is no `Buffer` (a browser), and that decoder reads an overlong form as the character it spells (`C0 AE` as `.`, `C0 AF` as `/`, `C1 B8` as `x`) where Node makes U+FFFD of it, so one file listed other parts in a browser than in Node, and the scan, which saw no dot segment in the bytes, let an overlong `xl/<C0 AE C0 AE>/xl/workbook.xml` or an overlong duplicate of a real part through to replace it (in all three formats). Every name the scan reads is now decoded strictly, so the two decoders agree on every name that is let through; an entry whose name is an overlong form, an encoded surrogate, a stray byte or a legacy code-page name without the UTF-8 flag is refused. Valid non-ASCII names open as before, with and without the UTF-8 flag. **Deliberate refusals** (master opened each of these, this change refuses them with the same `corrupt` error): a repeated entry name (the python-pptx recipe that deletes a slide and adds one writes `ppt/slides/slide2.xml` and its `.rels` twice; PowerPoint offers to repair such a file), a name with a `./` prefix or a `.` segment, an empty segment (`xl//workbook.xml`), the same folder entry twice, and a name that is not strictly valid UTF-8. A file whose only entry is `../evil.xml` now ends `corrupt` where it ended `not-a-package`. Names that only contain dots inside a segment (`a..b.xml`, `..hidden`, `x..`) stay valid, as does every file of the corpora (129 files: 124 open and 5 refused, the DOCX bomb, the encrypted XLSX and PPTX and the truncated XLSX and PPTX, the same on master and on this change). The scan is one pass over at most 20,000 entries and their names, with no inflating, and linear in the bytes of the names: measured on a loaded box, median of five runs, 20,000 entries with 30-character names 32 ms, one 64 KB name of 32,000 slashes 0.4 ms, 100 such names (12.8 MB of names) 177 ms. A first version added every folder prefix of a name to a set and was quadratic in a long name (0.36 s for one such name, 4.5 s for ten, about 45 s for a hundred): the prefixes are not names of their own and are not collected. The L11 matrix gains kinds for each shape: a dot segment, a dot segment and an empty segment that each shadow a part, a dot segment that shadows the root relationships, a name only the local header gives, a repeated name, four overlong-name shapes (an overlong `..` that shadows the main part, an overlong duplicate of it, one with a letter and the slash overlong, and one beside a valid non-ASCII entry) each run in both decode paths (the probes child switches the zip library to its own decoder for the browser twin and checks that it took), a part over the part limit, an XML part over the XML limit and a file over the package limit (each with a forged header or size), and a package with exactly 20,000 entries (read): 37 kinds, 108 applicable cells, every one ends as expected in both decode paths, and row L11 reads `not met` for its second clause only: 7 of the 35 shipped import limits are exceeded by a probe (the package, entry, total, part, XML part and ratio limits and the ratio floor), so what an import over the other 28 (the reader budgets: cells, rows, columns, ranges, sheets, formulas, comments, rules, opaque parts, objects, images by bytes and pixels) allocates is not measured. The scoreboard counts the limits from the built importers' `DEFAULT_IMPORT_LIMITS` and lists the unprobed ones on `docs/launch/safety-probes.md`; the row reads `met` by itself once every limit has a probe. The remaining gap is L11-READER-BUDGET-PROBES (one over-limit probe per reader-budget family, with a bound derived from the limit); the traversal, shadowing and decoder findings are fixed and evidenced; the tally is 8 met, 6 not met, 0 not measured, 6 pending.

### Sheets and slides fidelity

- **Opening a workbook of a million cells: the worker reads the sheet and hands its cells to the page while it scans, in bounded chunks with back-pressure (import worker protocol 2; at this change launch row L10 stays `not met`). Merge-heavy sheets use more peak memory than before (598 MB to 711 MB with one merge over the whole sheet, 581 MB to 739 MB with 50,000 merges; figures below).** The reader no longer holds a worksheet's cells until the sheet is finished. `readSheetStreamed` (`@b32nio/spindle-io`) gives each `chunkCells` cells to the worker's sink as the scan reads them and stops the scan (`scanXml` takes a `ScanCursor` and is halted and resumed where it was) while the sink has not taken the chunk: the worker posts at most `credit` `cells` or `patch` messages ahead of the page's `ack` and holds the one chunk it is filling, so neither side holds the sheet twice and the page's hand-over overlaps the parse. What the sheet's own map did after the cells are sent as `patch` messages that name the cells by their ordinal: a cell reference that comes again replaces the cell that has it (first place, last value), the cells a merge covers but its first are dropped, and the cells a hyperlink covers get their link; the worker keeps only the row and column of each cell (6 bytes) for the merge and link sweeps, and a sheet of fewer cells than a chunk is patched where it is and sent with no patch message. The cell budget, the scan budget, the order and wording of the warnings and loss items, the counts and the order of every key are those of the calling thread's read (`importXlsx` without a worker is unchanged): a differential suite over 55 named shapes (merges and links over cells already sent, a cell reference sent twice, cells out of order, a cut in the middle of a chunk, filters and rules after `sheetData`, a sheet that is not well-formed), 150 seeded random packages and the whole corpus, in chunks of 1 to 2,000 cells with 1 chunk in flight, compares the whole result as one digest with the calling thread's and with the digests recorded from master's reader before the change. The protocol version is 2 (a `patch` message; `ack` counts `cells` and `patch` messages); a worker of version 1 is refused as not speaking the protocol. No golden changed. The page holds the worker to the protocol's patch limits (`worker-failed`): at most `chunkCells` entries in a patch, a cell replaced or linked once, no `replace` or `link` after the first `drop`, no `drop` of a linked cell; and it applies each `drop` patch as the patch arrives, in work bounded by the patch (`patchWorkBound`), so a merge over a million cells is not one long task when the sheet's head arrives. Measured on the compiled build in Node (3 runs each, master control in the same session, load 1.7 to 2.1 for the worker runs): on the million-cell file the editor's open in the worker 5,173 ms on master to 4,082 ms (median), longest task 34 to 44 ms before and 34 to 35 ms after, peak process RSS 744 MB to 718 MB (median; under tsx 4,770 ms to 3,886 ms and 774 MB to 749 MB), the model checksum equal in every run. A sheet with one merge over the whole million cells opens in 3,306 ms on master and 3,252 ms here with a longest task of 38 to 39 ms and 33 to 50 ms, and its peak RSS is higher here, 598 MB on master against 711 MB, because the page now receives the cells master dropped in the worker before it drops them; a sheet of 50,000 merges (each over two rows) is 4,038 ms and 3,766 ms, longest task 102 to 119 ms and 100 to 104 ms (the editor's merges, in both), RSS 581 MB and 739 MB. The peak RSS stays above the 600 MB bar and the row stays `not met` at this change, until every part is evidenced in CI.
- **Opening a workbook of a million cells: the page builds the model's cells from the worker's chunks as they arrive, for a sheet with no merge, filter or array formula (import worker protocol 3; launch row L10 stays `not met`).** The worker says before the first chunk of a sheet whether it is *plain* (`plan` message, asked for with the request's `direct` option: the part's text has no `mergeCell`, no `autoFilter`, no `array` and no character reference, a test that is cautious and never wrong the other way), and `importFromXlsx` gives the chunks of a plain sheet to a builder (`StreamedSheet`, through the new `cells` option of `importXlsxInWorker`, which returns a `CellBuilder` or `undefined`) instead of holding them. Each cell goes into the store of the sheet the model will have, under the ids of its row and column, in the order it came; neither the chunk nor a `SpreadsheetCell` map nor a wrapper array is kept, so the page never holds the file's cells and the model's together, and the build overlaps the worker's read. What depends on more than the cell is done when the sheet is whole, in the order of the cells and with the code the held cells go through: the formats (their ids are made in the order the cells use them, so a cell that is replaced leaves none in the pools) and the formulas (the text the model keeps depends on the workbook's names, which the page knows at the end; `modelFormula` is the one function for both ways). `replace` and `link` patches are applied to the store at once, a plain sheet has no `drop`, so no built cell is taken out again. A sheet that is not plain is held as chunks and converted when whole, as before (so is every sheet when the worker does not start); the page refuses (`worker-failed`) a patch that drops cells of a sheet that was said to be plain, a key that is not `row:col` in plain digits and a key sent twice. `loadSteps` (which `setData` runs too) takes a prebuilt sheet's store as it is (`SheetImpl.adoptCells`) and is otherwise unchanged. The protocol version is 3. The model is the one master built: a new differential (`open-model.test.ts`) compares, for 289 packages (the 58 named shapes and 150 random packages of the streaming differential, the 68 files of the corpus, and 13 shapes of the model: a cell replaced, merges over formatted cells, links over formulas, a filter, names and a legacy array, a cell limit, a format limit, an extent far from the data, cells out of order, a calculation on load, a plain sheet of several slices, a recalculation on load), the digest of everything `getData()` holds (every cell with the order of its properties, the order of the cells, the order maps, the settings, the pools with their ids, the names), of the warnings and loss, and of the file written back, between the open on the calling thread, the open through the worker in chunks of 1 to 2,000 cells, and the digests recorded from master before the change. No golden changed. The formulas that use a name are collected as the sheet is made and applied after it in a loop, not spread into one call (a plain sheet of 126,000 or more of them would have refused with `RangeError`, a call with more than about 125,000 arguments); `open-many-names.test.ts` opens such a sheet in the worker, held and on the calling thread to one model. The differential covers the 68 files of the fidelity corpus on disk and of the e2e and oracle folders (the `.xlsm` and `.xls` of the harness's 63 are in it), 289 packages in all; the fidelity harness itself reads on the calling thread (Node has no `Worker`), so its 63 of 63 says nothing about the built path: the differential does. Measured on the compiled build in Node (master control built in its own worktree, alternating, one process at a time; median and range; box load 1.9 to 2.5): on the million-cell file (5 runs each) the open in the worker is 4,482 ms on master (4,249 to 4,721) and 3,332 ms here (3,033 to 3,664), the main thread's heap at its peak 371 MB (368 to 380) and 257 MB (252 to 275), the model checksum equal in every run, and the **peak process RSS 707 MB (698 to 715) and 712 MB (681 to 728): the difference is inside the run-to-run noise, it is not lower** (the worker's thread and the page's heap are alive together while the cells arrive, where the page used to build after the worker was gone; under the tsx loader 735 MB (686 to 743) and 728 MB (722 to 791)), so the 600 MB bar is not met and the row stays `not met`. The longest task of the page is 35 to 40 ms in most runs of both builds and one run in a few is far longer on either (13 runs each: master 35 to 152 ms, median 41; here 33 to 141 ms, median 38), so it is a range, not a gain. A file of 100,000 rows of 3 columns opens in 1,544 and 1,231 ms (3 runs each), with a peak RSS of 405 and 394 MB. A file of 25,000 rows of 4 styled columns is **not faster** (2,073 and 2,189 ms) and its peak RSS is a little higher (412 and 442 MB). The sheets with merges (one over all a million cells, and 50,000 over two rows each) take the held path and measure as master does within the noise.
- **Opening a workbook of a million cells: the worker hands a plain sheet's cells to the page as columns in a moved buffer, and the page builds the model's cells straight from them (import worker protocol 4; launch row L10 stays `not met`: the figure below is the bench on one box, not yet a CI-evidenced record).** For a sheet the worker has said is plain and a page that builds as the chunks arrive, a chunk is no longer a list of `[key, cell]` pairs cloned across: it is a `columns` message, one `ArrayBuffer` of 27 bytes a cell (numbers `Float64`, rows `Int32`, the ends of two texts a cell `Uint32`, columns, style places and number-format places `Uint16`, kinds `Uint8`) **moved** with the message (`WorkerPort.postMessage(message, transfer)`), the chunk's texts in one string, the chunk's own short lists of styles and number formats, and the links of its cells. A value is a number, a text, `false`, `true` or empty, and a formula (its text beside the value), a style, a number format and a link are carried, so a sheet with formulas in every chunk still goes as columns; a chunk with an array formula, a key that is not `row:col` of a row and column that fit the types, a text or formula of 1,024 characters or more (long strings go once through the table), or more than 65,535 different styles or number formats goes as pairs, and the next chunk is columns again. Replacements, links and drops by ordinal, the credit and acknowledgements (a `columns` message is one chunk), the cell limit, cancellation and truncation are those of the pairs. `ResultAssembler` checks every `columns` message as untrusted input before the builder sees a cell of it, each refusal named (`worker-failed`): columns before the plan or for a sheet not said to be plain, a count that is not a count or over a chunk or over the cell limit, a buffer that is not exactly `columnBytes(count)` long (too short, too long, detached, shared, not a buffer), a text that is not a string, lists of styles and number formats that are not lists of objects or longer than 65,535, a kind that is not a kind, a row at or past 1,048,576 or a column at or past 16,384, a place that is not in its list, ends of texts that go down or do not end at the text, a text where the value has none, a formula that does not match its kind, links out of order or out of the chunk, and a stand-in for a string that is not in the table. `StreamedSheet.addColumns` builds the cells and the stable keys straight from the columns (no `row:col` string to read, no cell to copy); a builder without `addColumns`, and a sheet the host gives no builder for, are given the cells as pairs made from the columns (value, formula, style, number format and link: what the builder reads). The protocol version is 4: a worker of version 3 and a page of version 3 are refused as any other version is (`worker-failed`). The model is the one master built: `columns-differential.test.ts` compares what a builder is given as columns (with the replacements and links applied) with the calling thread's cells for the 58 named shapes of the streaming differential in chunks of 1 to 5 and 2,000 cells, 150 random packages and the 68 files of the corpus (the 63 of the fidelity harness's `fixtures/xlsx`, the e2e files and the oracle files, in chunks of 1 and 2,000 cells; at least 40 of them go as columns), and `open-model.test.ts` (the editor's whole open in a worker against the calling thread and against the digests recorded from master, 289 packages, which now go through columns) is unchanged. No golden changed; the fidelity harness itself reads on the calling thread (Node has no `Worker`), so its 63 of 63 does not see this path: the differentials do. Measured on the compiled build in Node (master control built in its own worktree, alternating, one process at a time, box load 1.2 to 2.8; median and range): the 1,000,000-cell file (10 runs each, five on each of two heads that differ in one number conversion) opens in **2,540 ms (2,387 to 2,940) against 3,250 ms (3,105 to 4,988)**, the peak process RSS is **556 MB (543 to 558) against 695 MB (629 to 750)**, the main thread's heap at its peak 242 MB (233 to 244) against 252 MB (238 to 259), the longest task 41 ms (35 to 67) against 36 ms (34 to 97), the model checksum equal in every run; under the tsx loader 573 MB (544 to 583) against 722 MB (702 to 744) and 2,783 ms (2,609 to 3,393) against 3,428 ms (3,358 to 3,604). **The bench figure on this box is below the 600 MB bar, but the L10 row is not edited here: it is met only when the figure is CI-evidenced (the CI runner's Node version and memory may size the young generation differently), which a later change with the CI bench record does.** The 5 s bar and the 200 ms bar are met. A file of 100,000 rows of 3 columns: 893 ms and 291 MB against 1,084 ms and 376 MB (3 runs each). A file of 1,000,000 cells with a formula in two of every ten cells and a link on every tenth row is **not materially faster** (13,878 ms against 14,773 ms, RSS 799 against 810 MB, 3 runs: the open is dominated by the formulas, not the transfer). A styled file of 25,000 rows of 4 columns is not faster or slower beyond the noise (2,202 ms (2,102 to 2,425) against 2,096 ms (2,011 to 2,980), 446 MB in both, 6 runs; one run of the earlier 3 stalled for 54 s on a box that was otherwise busy and did not repeat). The held path (a merge over all of a million cells, and 50,000 merges) is as before within the noise (3,239 ms and 732 MB against 3,471 ms and 749 MB; 4,111 ms and 732 MB against 4,208 ms and 746 MB; 3 and 5 runs). Not measured: a browser, the CI runner's Node. A whole number that fits 32 bits is read from the columns as an integer (not as the boxed double a typed-array read gives, which the engine would hold on the heap for each such cell): the heap kept after a collection by the open of a file of 1,000,000 cells with styles, formulas and texts is 437 MB against 434 MB on master (441 to 445 before this).
- **Opening a workbook of a million cells: the loss scan reads the cell data of a sheet in slices of 128 KiB (it was 1 MiB), so the worker thread's heap, and with it the whole process, stays smaller.** The scan parses each slice of a sheet that has styles or formulas as a tree; the trees of a 1 MiB slice outlived the young generation and left the worker's heap near 300 MB when the read began, memory the process kept to the end of the open. With slices of 128 KiB the peak size of the process for the open of a file of 1,000,000 cells with styles, formulas and texts (the file `open-memory.test.ts` opens, settled runs, 5 alternated runs of each mode) is, worker against the legacy open: Node 22.24, 644 (642 to 673) against 723 (717 to 734) MB, 0.89 (it was 797 (786 to 808) against 741 (730 to 750), 1.08, with the worker's runs in two groups near 790 and 810 on this box, and 803 against 723 on the CI runner); Node 24.22, 733 (726 to 735) against 794 (782 to 795) MB, 0.92. The spread of the worker's runs narrowed and its median fell: locally 5 runs of 641 to 642 MB against 725 to 740 MB for the legacy open on Node 22; on the CI runner (Node 22, run 49863518360) the worker ran 645 to 723 MB (median 676, still in two groups near 647 and 718) against a legacy median of 727 (ratio 0.93), the highest worker run (723) about equal to the legacy median, against the limit of 1.1. The heap kept after a collection is unchanged (439 MB), and so are the model, the loss report and the scan's limits (a sheet is scanned up to the same 48 MiB of cell data, to the end of the row in which a slice ends). Slices of 512 KiB gave 752 MB, of 256 KiB 718 MB, of 64 KiB the same as 128 KiB (638 MB, Node 22, 3 runs each). The scan itself (a streaming pass without the tree) was not needed and is not part of this change. L10 stays not met: the row, `benchmark-record.json` and the release notes are not edited.
- **Opening a workbook of a million cells: the cell keys are read by char codes, the worker's chunks are not put in a second map, and a sheet with no formula skips the formula-graph walk (launch row L10 stays `not met`).** `parseCellKeyInto` (`@b32nio/spindle-sheets-core`) reads `row:col` without a split, an array or a `Number` for the keys a file has and gives every other key (an empty part, a sign, an exponent, `0x`, a third part, more than 15 digits) the numbers `Number` gave, so the cells that were skipped still are; the open (`toSheetData`) and `setData` (`loadSteps`) use it. `generateId` takes its bytes from a 4 KiB pool filled by one `getRandomValues` call (same alphabet and length, a byte used once). The load skips the graph walk of a sheet whose store never took a formula (`CellMap.maybeFormulas`). The import worker's page side (`ResultAssembler`) keeps the cells of a sheet as the chunks they came in (`holdCellChunks`, `takeCellChunks`, `cellCountOf` in `@b32nio/spindle-shared`): `sheet.cells` is still a `Map`, made on the first read, and the editor's open reads the chunks and lets each go as it is done (a sheet with an autofilter, which the filter reads by key, has its map filled in the open's own slices as the chunks are taken, so the first read of `sheet.cells` never makes it whole in one task: on the million-cell file with a filter that read was a 500 ms task). A key sent twice, a missing cell and a wrong count are still refused (rising keys cannot repeat; the first key out of order moves the check to a set). No model, file or golden changes: the model's checksum over every cell is the same before and after for the million-cell file and for a file with styles, shared strings, formulas, merges and links. On the loaded shared box (compiled build, the worker open, three runs each, medians) the million-cell open goes from 7,698 to 5,838 ms with the longest task unchanged (a median of 37 ms on both, single runs 36 to 54 ms; the same file with an autofilter over its 100,000 rows, a median of 37 ms on master and 38 ms here) and the peak resident size from 758 to 750 MB (the same open under the tsx loader, which the bench prints alongside, goes from 8,269 to 6,108 ms and from 791 to 775 MB): the 5 s, 200 ms and 600 MB bars are still not all met, and the L10 row does not change. The benchmark gains `scripts/xlsx-fidelity/bench-open-compiled.mjs` (the same bench without the tsx loader, against the built `dist/`) and a `SPINDLE_BENCH_CHECKSUM=1` option that prints a checksum of the built model.
- **Opening a workbook of a million cells: a CI job measures it and launch row L10 reads `met`.** The job "L10 bench" of `ci.yml` builds the packages, generates the 1,000,000-cell file (`perf-100k-x-10`, 5.3 MB) and runs the compiled bench five times in fresh processes on Node 22 and Node 24, checking the model's checksum on every run; it writes the median and range of the open time, the longest task and the peak process RSS to the job summary and to a JSON artifact with the runner's description, and fails when a median is over its bar (5,000 ms, 200 ms, 600 MB: `L10_TARGETS`) or a run's checksum differs (`scripts/launch/l10-ci.ts`). On GitHub Actions runners (four runs, 49924582604, 49939552734, 49990867009 and 50005083300, the same code under test, on different runner CPUs) the medians of the jobs ranged from 1,797 to 3,138 ms, 30 to 55 ms and 480 to 559 MB; `benchmark-record.json` records each figure as the worst median of the eight jobs (3,138 ms, 55 ms, 559 MB; the worst single run is 567 MB, 33 MiB under the bar, 5 MiB under it if the bar is read as 600 decimal MB) with the four run ids, as the worst of the cited runs (runs of later heads are not in it, and the release rule governs), and a record figure with no CI runs keeps the row at `not met`. The record is a snapshot of the cited runs, not a live status: the job shows red when a median misses a bar, is not a required check on pull requests, 0.6.0 cannot be released unless it is green on the release commit on master on Node 22 and Node 24 (a red job on master blocks the release), and `l10-ci.ts` refuses fewer than five runs. Not measured: a browser, and sheets with merges, filters or array formulas.
- **Launch rows L7 and L14: colour filters and sorts by colour, icon or custom list are written back to XLSX, and modern comments are written back to PPTX as modern ones.** *L7:* a filter by the colour of a cell fill or of a font is read with the colour of the differential format it names and written as a `colorFilter` whose `dxfId` points to a `dxf` of that colour (none when the file named no colour: no style is made up); a sort by cell colour, font colour, icon or a custom list is kept whole over its range as inert data of the sheet (`Sheet.getSortExtra`; a sort run in the editor replaces it) and written back with its `dxfId`, icon set and id, or list; a sort across columns is still not written. The shared collab layout is version 11 (`sortExtra`, `color` in the spec of a colour filter); the corpus has a new file, `filters-colour`, whose filters and sorts name differential formats of its styles, and the round trip of the XLSX corpus has 0 differences (the row reads `met`: see the entry below on the files the importer refuses by design). *L14:* modern comments are written as `ppt/authors.xml` and one `ppt/comments/modernComment_*.xml` per slide (ids, status, replies, the anchor slide or shape), and the round trip of `comments-modern` has 0 differences (the corpus file gained a resolved comment anchored to a shape); the macro-action link `ppaction://macro?name=...` is now written back unchanged, as inert data: the importer already kept it, the editor never runs, follows or offers it (a link policy that allows only http, https, mailto and tel, and no click handler), and the macro project is still never kept (`pptx.macros` stays `lost`; a macro-enabled file opens as a presentation without macros and is saved as `.pptx`). The round trip of the PPTX corpus has 0 differences (the two macro links were the last ones) and the export warning for hyperlinks the editor does not allow no longer fires for it. What PowerPoint does on a click on such a link in a presentation without the macro is not verified.
- **Launch row L5: 133 conformance cases for the 34 registered functions that had none, and the row reads `met`.** `fixtures/xlsx/generators/conformance_cases_c.py` (batch C) covers `AVERAGEIFS`, `CELL`, `CHAR`, `CODE`, `CONCATENATE`, `COVAR`, `ERROR.TYPE`, `FALSE`, `HOUR`, `HYPERLINK`, `IFNA`, `IPMT`, `ISERR`, `ISFORMULA`, `ISLOGICAL`, `ISREF`, `LOG10`, `MINUTE`, `NA`, `NOT`, `NOW`, `OR`, `PPMT`, `RAND`, `RANDBETWEEN`, `REPLACE`, `SECOND`, `STDEVP`, `TIME`, `TIMEVALUE`, `TODAY`, `TRUE`, `VAR` and `VARP`, and the generator has an append mode (`build_conformance_oracle.py --append batch-c`) that recalculates only those cases in LibreOffice and writes them after the 776 existing rows, which stay byte for byte as committed. The new rows were computed by LibreOffice 26.8.3.1 and carry `oracleVersion`; the original rows keep 25.2.3.2 (recomputing all 776 under 26.8 changed no value). Eleven rows where LibreOffice differs from Excel carry Excel's documented value, tagged `excel` and `unverified`, and no function rests on such a row alone; the volatile functions have property rows only. Four rows fail against the oracle and are listed in `KNOWN_FAILING` (`NOT("x")`, `IPMT` with period 0, `PPMT` with a period above `nper`, `HYPERLINK` with a number as label). The row of `docs/launch/launch-readiness.md` goes from 769 of 776 cases over 194 functions (`not met`) to 898 of 909 (98.8%) over 228 functions (`met`). The plain run of the generator does not work on this checkout (probe columns of the dynamic-array formulas); the docs say so. Cases only: no product code changed.
- **Launch row L11 reads `met`: every one of the 35 shipped import limits has an over-limit probe, and the memory of each is held to a bound derived from its limit.** The 28 budgets of the XLSX reader (`ImportLimits`: cells, scanned elements, sheets, rows, columns, merged ranges and hyperlinks, extension lists, expanded formulas, the elements of a workbook part, relationships, comments, filter items, conditional format rules, ranges and raw text, data validation rules and ranges, kept parts by size, total size and count, drawing objects, and pictures by count, bytes and pixels) were the ones the matrix did not exercise (7 of 35 were). Each now has a workbook that goes over its limit by a small margin, built at run time with a streaming zip writer of the harness's own (a part of hundreds of MB is deflated a block at a time; nothing hostile is committed) and read by the reader (`importXlsx`) with the shipped limits in a process of its own, so its memory growth (the kernel's high-water mark, restarted at the start of the read) is not the heap another probe left. The reader degrades by design at these limits, so the end judged is the documented one: the file is read, what is over the limit is cut and reported as a loss item (`xlsx.package.sizeLimit`, the label of the cut), the result holds no more than the limit allows (cells, sheets, comments and their characters, objects, pictures drawn, kept parts and their bytes), and the growth stays within the limit times the weight of one unit of it times an allowance for the part being read; a refusal, an error that is not an `ImportError`, or a file read without the cut is a finding. The presentation and document importers do not read these limits, so their cells are not applicable (a test reads their sources for every name). Added with it: a list of no limits reads `not measured` and never `met`; a probe that names a limit the importers do not ship fails the run; the safety page marks a limit whose probe ended other than expected as `probed, cell failing`; and the timeout of the real-importers test is derived from the bound of the probes child, which is now 600 s (the matrix takes about two minutes on an idle machine). No product code changed.
- **Launch row L19: the scenario map has no `S-GAP-01` or `D-GAP-01` for file I/O, each item is checked against a named scenario, and one end to end scenario is added.** The two placeholder entries listed items that the XLSX and DOCX harnesses and the e2e specs cover now (data validation `S-DV-01` to `S-DV-08`, charts and images `S-FIO-30` and `S-FIO-33` to `S-FIO-39`, conditional formats in the corpus `cf-*` and the unit tests of the reader, writer and evaluator (in the browser only as kept, not lost: `S-FIO-16` and `S-FIO-18` assert the dialog and the loss count, so the painted result on the grid is recorded as `S-GAP-07`, not covered), comments `D-CMT-03`, tracked changes `D-REV-*`, sections `D-SEC-*`, footnotes `D-NOT-*`). The scenario `D-FIO-11` is new: it opens the corpus files with floating images and with text boxes and asserts that the dialog lists them and that Import anyway reports them. Tracked changes and footnotes are kept on download by `D-REV-*` and `D-NOT-*`; `D-FIO-07` asserts only that the dialog lists the tracked changes and footnotes the importer does not keep. Two items are not features of the product, and the map says so as `n/a` entries: `S-GAP-06` (CSV export writes stored values, not the text a cell shows) and `D-GAP-06` (floating images and text boxes are not imported). Tests and docs only; no product code changed.
- **Launch rows L6 and L11 are measured: the round trip of the number-format codes, and a matrix of hostile files built at run time.** *L6:* each of the 151 codes of the number-format conformance table is put on a cell of a workbook written by the harness, read by the importer, written by the exporter, read again and written again (`scripts/launch/roundtrip.ts`, through the harness API); the code is read back from each export's `styles.xml`. A code survives when it comes back identical and stays the same on the second round trip; a pair of spellings counts as a normalisation only when the editor's own formatter shows the same text for both on the sample values, and a display change is a change (`mm-dd-yy`, a custom code, comes back as `m/d/yyyy`: the editor shows 45000.5 as `03-15-23` before and `3/15/2023` after). The row prints both halves: display 1023 of 1023; round trip 149 of 151 (98.7%, rounded to a tenth as on every other row), 149 identical and 0 normalised, and names the two that do not survive: 37 `mm-dd-yy` comes back `m/d/yyyy`, and 105 `\$0.00` comes back `$0.00`. It compares the share to 95 as integers and links the generated page `docs/launch/number-format-roundtrip.md`. *L11:* nineteen hostile kinds (a zip bomb by ratio, a bomb with a forged header, a bomb by total size, too many entries, an XML entity bomb, an external entity, five forms of path-traversal name (`../x`, a nested climb, an absolute path, a drive letter, a backslash), three cases of a `..` entry that shadows a part (the main part, the root relationships, the relationships of the main part), an encrypted container and an encrypted entry, a legacy binary file, a binary workbook, a truncated zip) are built at run time with a zip and a compound-file writer of the harness's own (`scripts/launch/probe-zip.ts`, `safety.ts`; nothing hostile is committed) and read through the real importer of each format with the shipped limits: 54 applicable cells over XLSX, PPTX and DOCX (the binary workbook is listed as not applicable to PPTX and DOCX, and the relationships of the main part to DOCX). A refused file must end in a named `ImportError` with a non-empty message, a code and a message of its kind; the entity files must be refused or read with nothing of the entity in the model; each probe is held to 30 s and to a memory bound, and a control package of each format must be read. The memory bound of a probe that exceeds a shipped limit (or sits at one) is derived from that limit, read from the built importers: a bomb by ratio to the ratio floor, a forged header to the size it declares, a bomb by total size, a part over the part limit, an XML part over the XML limit and an entity bomb to a stated fraction of the limit they go past, a file over the package limit to nothing beyond itself, 20,001 entries to 1 KB each and a package at the entry limit to 4 KB each, each plus 32 MB for the runtime; the other probes (small files that exceed no limit) are held to a constant 64 MB. The page `docs/launch/safety-probes.md` lists each bound and what it comes from; the measured peaks vary from run to run and are not printed. The memory of a probe is the peak of its resident size over its start, read from the kernel's high-water mark restarted for each probe (a garbage collection runs before each, and where the mark cannot be restarted the largest of samples taken every 5 ms is used). The reader budgets (28 of the 35 shipped limits: cells, rows, ranges, columns, formulas, comments, rules, opaque parts, objects, images) are not exceeded by any probe, so what an import over one of them allocates is not measured, and the row reads `not met` for that (clause 2 of its bar); the count is made from the built importers' limits and listed on the safety page. Files the bar does not name (a symbolic link, a nested zip, 20,000 nested elements, a lone `..` entry) are listed on the page as observed, not judged, and do not change the row. As first written (nineteen kinds, 54 applicable cells) the matrix found that the zip reader resolves a `..` in an entry name before the importer's check sees it, so an entry such as `xl/../xl/worksheets/sheet1.xml` replaced the real part before it and one that shadowed `xl/_rels/workbook.xml.rels` made the XLSX import throw a plain `Error`; that is fixed (see the entry on part names above) and the matrix has grown since: its current state (37 kinds, 108 applicable cells, 108 as expected, row L11 `not met` for the reader budgets only, tally 9 met (with L19 from the scenario-map change), 5 not met, 6 pending) is the one in that entry. The probes child of the scoreboard is bounded at 300 s (its temporary files live under a directory the scoreboard removes, even when the child is killed): one that does not finish makes both rows read `not measured` with the reason. The harness rows L6 (XLSX) and L11 (PPTX) of the compatibility page now say which command measures them. No importer or exporter code changed in the change that added the matrix.
- **Launch row L8: every loss id that occurs in the inspect report or the import report of the corpus has evidence, and the row reads `met`.** The per-item loss report check of the XLSX harness (`scripts/xlsx-fidelity/loss-claims.ts`) had claims for 32 of the 70 loss ids and left 24 ids that occur on the corpus without one (41 of the 92 report items), so the row read `not measured`. Each of the 24 now has one of two kinds of evidence, and the row prints which, per id. *Corpus claim (22 ids):* a rule of the harness's own that reads the construct from the package (`scripts/xlsx-fidelity/source-facts.ts`) and looks it up in the report of its file: `xlsx.formulas.array` and `.dynamicArray` (`t="array"` without and with cell metadata), `.externalRef` (`[1]Sheet!A1`), `.structuredRefs` (`Table[Col]`, `[@Col]`, `[#This Row]`), `.volatile` (NOW, TODAY, RAND, RANDBETWEEN, RANDARRAY, OFFSET, INDIRECT, INFO), `.unsupported` (a function that is not in the editor's function catalogue, `getAllFunctionDocs`: the engine's table, not the importer's report), `.cachedOnly` (an unknown function, a table reference or another workbook); `xlsx.richText` (a shared or inline string with a run that has its own `rPr`); `xlsx.links.unsafeScheme` and `.addressEncoded` (the address of each hyperlink relationship read by the catalogue's rule); `xlsx.objects.shapes` (`sp` and `cxnSp` of the drawings that are not text boxes and that no control or embedded object owns); `xlsx.styles.patternFill`, `.gradientFill`, `.diagonalBorder`, `.borderStyles`, `.shrinkToFit` and `.namedStyles` (read from `styles.xml` for the cell formats that a cell, a row or a column uses); `xlsx.conditionalFormatting` (a colour scale of four stops or more, a rule over a pivot table, an Excel 2010 rule that is not a data bar or an icon set, a formula the editor cannot calculate), `xlsx.dataValidation` (a formula the editor cannot calculate), `xlsx.dv.messageCut` (a title over 32 characters or a message over 255), `xlsx.definedNames` (a name that is not valid, a repeat, an empty or too long definition, a scope that is no sheet, a definition the editor cannot calculate) and `xlsx.package.sizeLimit` (a rule formula over 2,048 characters, a part over 64 MiB, a package over 100 MiB: the limits the catalogue documents, held equal to the code's by a test; a package of exactly the limit is no item, one byte over is). The claims for rules the editor judges by calculation read the cases the file shows and the other items only as 'the package has a candidate' (a formula nested deeper than the parser reads, as in `cf-hostile`, is one). *Cited unit test (2 ids):* `xlsx.images.svgOverBudget` and `xlsx.charts.overBudget` are decided by a paint cost model the package cannot show; the corpus check still tells an item whose package has no SVG or chart part, and the decision is covered by the named tests of `packages/io/src/xlsx/loss.test.ts`, which the scoreboard looks up in the file (a renamed or deleted test leaves the id without evidence and the row `not measured`). *Both reports are read.* The check read only the `inspectXlsx` report (the goldens), but the report a user gets at import (`importFromXlsx`: the detector's dialog items and what only the import tells) has ids that never reach a golden. The harness now runs the claims against the import report as well, and adds four claims made for it, from rules of the harness's own that do not call the importer: `xlsx.hiddenSheets` (every worksheet of the workbook is hidden or only chart sheets are visible, read from the sheets and the type of their relationships), `xlsx.package.invalidParts` (a kept part no relationship names, a relationship to a part the package lacks, a drawing two parts claim, a kept part that is not well-formed, an unsafe address of a drawing, a table with a query table, an ActiveX control), `xlsx.package.keptAnchor` (a form control or an embedded object) and `xlsx.package.sizeLimit` at import (also a formula over 8,192 characters), each read both ways (a construct must be in the import report, an item must have a construct or a candidate); every other item of the import report is read one way (its construct and its state word), because the import report does not carry the ids the full-detail inspect report adds: 29 loss ids (5 of them with a lost item, such as `xlsx.objects.activeX`) occur only in the inspect reports, and for the ids the import report does carry only the 4 with import claims are checked in both directions, so a dropped item of any other is not caught; the row states this. A cited unit test inside a skipped or disabled wrapper (`describe.skip`, `if (false)`) reads as not found. The forms detected are `describe`/`it`/`test` with `.skip`, `.todo`, `.skipIf` or `.runIf`, `xdescribe`/`xit`/`xtest`, an `if` whose condition is not `true` or `1` (braced or not, any callback form) and an `else`; the others (`describe.concurrent.skip`, `describe.each(…).skip`, `describe?.skip`, bracket access, `while (false)`, `false && it(…)`, a ternary, an early `return`, an uncalled wrapper, an aliased wrapper) are documented limits in the docstring, and the two cited tests are live because CI runs them. The comparison against the cited tests is now exact: `hasTest` skips comments and the text of strings, and a title must be the whole title of an `it` or `test` call (a commented-out, skipped, todo or renamed test leaves the id uncovered and the row `not measured`). The row prints how many report items are read only against a candidate in the package and not against an exact construct (11: the two cited-test ids on their files, `xlsx.conditionalFormatting` in `cf-hostile`, `xlsx.formulas.cachedOnly` in `names-scopes`, `xlsx.images` on the three files with SVG pictures and `xlsx.print.setup` on the three openpyxl files). Result: 130 of 130 constructs found in 62 files (inspect and import reports) are in their report with a state word, 0 missing, 0 with another state, 0 items without a construct: no real miss was found; 59 of the 70 loss ids are covered, 58 occur in the 92 items of the inspect reports and the 59 items of the import reports (151 report items), 56 by a corpus claim and 2 by a cited unit test. The harness takes the editor's function names through the new `functionNames()` of its `XlsxEditorApi`. **L8 reads `met`.** No importer, writer, reader or golden changed. The tally of `docs/launch/launch-readiness.md` is 7 met (L2, L4, L8, L12, L13, L17, L20), 5 not met (L5, L7, L10, L14, L19), 2 not measured (L6, L11), 6 pending: Bharat (of 20).
- **DOCX round trip: two named, reviewed exceptions, everything else a difference (launch-bar row L2).** The three differences the DOCX round trip showed (`edge-malformed`: a link run gets `{underline: true, color: '#0563c1'}` after export and re-import; `edge-odd-valid`: a table with an empty column grid gets a derived `colWidths` and cell `colwidth` of `[624]`) are the two semantically neutral additions of the writer, now a committed list in `scripts/docx-fidelity/exceptions.ts`. The harness report and the scoreboard print the raw differences, each exception with its files and hit count, the invalid hits and the differences that remain; a difference counts as an instance only when it is an *added* entry of exactly that shape (a link run for the style; a table that had no grid for the widths), so a changed or removed entry, another style value or any new kind of difference stays a difference. Row L2 reads `met` only with 0 remaining and 0 invalid hits. The reader was not changed to give a link the style on the first read: `edge-malformed` has no styles part, and it would be imported as blue and underlined, formatting its source does not define. No change to the DOCX reader, writer or goldens. Launch tally: 5 met (L2, L4, L12, L17, L20), 5 not met (L5, L7, L10, L14, L19), 4 not measured (L6, L8, L11, L13), 6 pending.
- **Fidelity ledgers: a package the importer refuses by design is counted as `refused`, reported apart from `unaccounted` (launch-bar rows L8 and L13).** The package ledger of the XLSX and PPTX harnesses has a fifth part status, `refused`, for the parts of a package whose manifest entry expects the import error (`edge-no-workbook`: 4 parts, `edge-no-presentation`: 26 parts). A file that fails to import without that expectation still counts its parts as `unaccounted`. The scoreboard rows print both counts and the file names (`0 of 715 parts unaccounted in 0 of 62 files ...; refused 4 parts in 1 file (edge-no-workbook, refused by design)`), so nothing is hidden. Rows L8 and L13 now read `not measured`, because each has a part of its bar the harness does not measure: for L8, that every lost or kept item appears in the loss report (the scoreboard prints the 0 unaccounted figure and that all 92 reported items start with their state word); for L13, element mapping >= 95% (the ledger counts package parts, not slide elements, so the row prints the parts figure as `parts mapped`: 1127 of 1130 parts with the refused parts left out, 1127 of 1156 counting them as not mapped) while the text parity (631 of 631 source runs) is now read from the harness output. A row reads `met` only when every part of its bar is measured and met. The tally of `docs/launch/launch-readiness.md` is 4 met, 6 not met, 4 not measured, 6 pending: Bharat (of 20). Only two ledger goldens changed (a status and a total); no importer, writer or product code changed.
- **Launch rows L7 and L14: a file the importer refuses by design is counted as `refused`, named in the row, and every other skip still blocks the row.** The round-trip rows of the XLSX and PPTX harnesses counted the corpus files the importer refuses (the manifest entry has `expectImportError`: `edge-truncated-zip`, `edge-no-workbook`, `edge-encrypted`, `edge-legacy-xls` for XLSX; `edge-truncated-zip`, `edge-no-presentation`, `edge-encrypted`, `edge-legacy-ppt` for PPTX) as skipped, so L7 could not read `met` with 0 differences. A skipped file is now refused by design only when the manifest expects the error, the table of designed refusals (`scripts/xlsx-fidelity/refusals.ts`, `scripts/pptx-fidelity/refusals.ts`) names the file, and the import threw an `ImportError` with that code and a message holding that fragment (the harness result carries the code as `importErrorCode`, not a snapshot, so no golden changed). A file refused for another reason, a refused file the table does not name and an import the manifest did not expect to fail still count as skipped, and `skipped === 0`, `failed === 0` and 0 differences on the files that import stay the bar (L14 gets the `skipped === 0` clause too). The rows print the refused files by name with a separate count and the inclusive figure (`0 differences over all 63 files with 4 refused`). The test of each corpus (`xlsx-fidelity.test.ts`, `pptx-fidelity.test.ts`) opens every such file with the importer and asserts the code and the message fragment against the table, and `scoreboard.test.ts` covers the accounting (expected code, another code, a file not in the table, an unexpected skip). L7 reads `met`; the tally is 12 met, 2 not met (with the L11 row of the merged probes).
- **Launch rows L8 and L13: the two checks that were missing are measured (an element mapping figure for PPTX, a per-item loss report check for XLSX).** *L13:* the PPTX harness counts the elements of every slide of the source package with a walker of its own (`scripts/pptx-fidelity/elements.ts`: `p:sp`, `p:pic`, `p:cxnSp`, `p:graphicFrame` as a table, chart, SmartArt, OLE object or other content, `p:contentPart`, and each `p:grpSp` and every element in it at any depth; `mc:AlternateContent` once, by the branch the importer takes; slides only, not layouts, masters or notes) and sets them against the elements of the imported model, slide by slide: an element of the same kind is editable, a kept `opaque` element is opaque (a picture, chart, SmartArt, OLE object or content part may become one), anything else is unmapped. The row prints the share over the files that have a model (a package the importer refuses is left out of the denominator and listed with its source elements), the unmapped elements by kind with the file names, and the worst file; the bar is 95% (compared in integers, exactly 95% meets). The match is per slide by the count of each element kind, not per element (a dropped shape and an invented one of the same kind balance), and a picture counts as editable or opaque interchangeably; the alternate content branch is the one the importer's own tree walk takes, so for that choice the count is not independent of the importer (2 alternate content blocks on the corpus, 1 with a fallback). Today: 813 of 815 slide elements of 35 files (99.8%), 798 editable and 15 opaque; the 2 unmapped are the two shapes of the damaged slide of `edge-invalid-xml` (the importer keeps that slide as an empty placeholder and warns on import; the warning is not an item of the loss report); worst file `edge-invalid-xml` at 66.7%; the four files that end in an import error by the manifest (`edge-encrypted`, `edge-truncated-zip`, `edge-legacy-ppt` with 0 source elements, `edge-no-presentation` with 6) have no model and are outside the share. *L8:* the XLSX harness finds, in the source package of each file, 32 constructs of the loss catalogue by rules of its own (`scripts/xlsx-fidelity/loss-claims.ts`: part names, element and attribute names; macros, external links, pivot tables, tables, slicers, charts, pictures the editor cannot draw, embedded objects, form controls, ActiveX, threaded comments, data connections, protection, sparklines, outlines, right-to-left sheets, custom views, page breaks, headers and footers, print setup, Excel 2010 validations, data bars and icon sets, rule and validation types the file format does not define, internal links, filters by colour, icon, top 10 or date rule, text boxes, calculation settings, encrypted and legacy packages) and looks each up in that file's loss report: it must be there with a state word the catalogue gives it, and an item of an exact claim with no construct behind it is a finding too. Today: 32 of the 70 loss ids of the code are checked, with 45 of 45 constructs found in 62 files in their report with their state, 0 missing, 0 with another state, 0 items without a construct; but 24 loss ids occur on the corpus without a claim (41 of the 92 report items), so the report items of those ids are not checked item by item against their source and **L8 reads `not measured`**: it reads `met` only when every loss id that occurs in the loss goldens has a claim (a claim that finds a miss still makes it `not met`), and the row prints the ids. Claims for the source-detectable ids are the next step (a separate change). L13 reads `met`. Neither measure has a golden (they are measured on every run); no importer, writer or reader code and no golden changed. The tally of `docs/launch/launch-readiness.md` is 6 met (L2, L4, L12, L13, L17, L20), 5 not met (L5, L7, L10, L14, L19), 3 not measured (L6, L8, L11), 6 pending: Bharat (of 20).
- **Launch verification pack: the launch-bar scoreboard, the real-app ledgers, the benchmarks and the licence audit (X10).** `npm run launch:scoreboard` prints the launch bar of the fidelity plan (rows L1 to L20) from what the repository measures: the three fidelity harnesses, the timings of rows L10 and L17 (read from `scripts/launch/benchmark-record.json`, recorded by hand from the benchmark commands on a shared box; rerun them to refresh it; orders of magnitude only), the two conformance tables of sheets-core (776 formula cases and 1,023 number-format cases against LibreOffice values), the safety probes of the corpora, the CI settings and the licence audit (`npm ls` of every published workspace against the licences each package gives, `exceljs` absent, `jszip` under MIT, no runtime package that the S14 audit did not have), and `--write` / `--check` keep `docs/launch/launch-readiness.md` current (CI checks it). A row that needs Excel, PowerPoint, Word or a Google app, or the maintainer's decision, prints `pending: Bharat`; a row the command cannot measure prints `not measured`; a missed row says so with its number. `fixtures/{xlsx,pptx,docx}/real-app-checks.md` say how to fill them, list the files (`npm run launch:export-docx -- <dir>` writes the DOCX exports) and carry the LibreOffice column (LibreOffice 26.8 opened 93 of 93 XLSX (`lo-check.mts --artifacts <dir> --edge`), 37 of 37 PPTX and 21 of 21 DOCX exports of the corpora); the Excel, PowerPoint, Word and Google columns stay `pending: Bharat`. `docs/launch/release-notes-draft.md` records the benchmarks (a million-cell workbook opens with a longest task of 57 ms in the browser and 64 ms in Node, in 6.2 s end to end and with a 739 to 790 MB process peak: row L10 is not met: the open time (6.2 s against 5 s) and the peak process RSS (739 to 790 MB against 600 MB) are over their bars, and it is a known launch blocker, follow-up PERF-L10-MILLION-CELL; the 100 and 200-slide decks import in 268 and 428 ms, inside the budget of row L17), `docs/launch/release-checklist.md` is the list of what Bharat checks, bumps, tags and publishes (none of it done), and `documentation/import-loss.md` now names the three DOCX loss ids (`docx.textBoxes`, `.equations`, `.embeddedObjects`) it only described, with a script check that every loss id of the code is in the page and the other way round. No product code, no dependency, no version change.
- **Docs: the claims are reworded to what is measured, and a compatibility page is generated from the fidelity harness (X9).** The README, the website and the docs no longer promise the full editing experience of a commercial suite; they say which files open and save, what is kept, approximated or lost, and that macros are never run, external links never fetched and encrypted or legacy binary files not supported. `documentation/compatibility.md` is written by `npm run compat` (`scripts/compat-page`) from the three harness reports (corpus sizes, round trip, ledger and value totals, the launch-bar rows, every loss id with its state and counts), the code (accepted files, CSV and TSV delimiters and encodings, import limits) and the formula engine's registry (229 functions, listed); `npm run compat:check` fails in CI when the committed page is stale. `documentation/slides/overview.md` no longer lists PDF export (there is none in the packages); `import-loss.md` and the package READMEs no longer say the PPTX reader and the editor's Open are still to come.
- **Sheets: CSV and TSV import and export, hardened (S21).** Open reads a file's bytes by their byte order mark (UTF-8, UTF-16 little and big endian), reads UTF-16 without a mark when its ASCII shows (NUL bytes at one parity), and otherwise reads UTF-8 with U+FFFD for bad bytes; the mark is never part of the text. A `.tsv` opens split at tabs. A semicolon- or tab-separated `.csv` still asks first (`csv.delimiter`), and the dialog now offers **Split at semicolons / tabs**: accepting it imports into columns and the report that comes back has no `csv.delimiter` item; **Import anyway** keeps the one column as before. `importWorkbookFile` takes `csvDelimiter` and a `confirmLoss` that may answer `{ delimiter }`; `importFromCSV` and `importCsv` take `delimiter`. Download offers semicolon-separated, tab-separated (`.tsv`) and every-field-quoted files beside the comma one (`exportToCSV` and `exportCsv` take `delimiter` and `quoteAll`; the formula guard applies to all of them), and a field with a carriage return is quoted. The size cap is unchanged (100 MB, a clear `size-limit` error), and the parser copies runs of text instead of one character at a time, so a single line at the cap no longer runs out of memory.
- **Sheets: the first paint of a pie, a clip or a long line chart is no longer the slow one on WebKit (S-FIO-36-MARGIN).** The page's warm-up (`SvgRasters.warmUp`) painted a 16 px picture, which the browser's first paint of a long arc at the size of a chart does not share: in the probes of the WebKit gate the first paint of a pie of 12 slices was 150 ms or more in 820 of 4,036 first paints, and the first clip of one path and the first long polyline paid a smaller share. The warm-up is now one picture of the content of a chart, painted at half the chart size (400 x 250 px from 800 x 500 units, admitted at that raster size: two long arcs, a clip of one path of eight segments, a clip of three circles, a polyline of 107 points), painted once when the page is idle through the same queue; the stages of a paint were measured (the time is in the raster of the drawn image, not in the decode or the PNG encode, and a warm-up of 16 px or of 100 x 62 px does not remove it); the warm-up removes most of that tail, not all of it. The admission weights are unchanged. Charts, the 250 ms bound of S-FIO-35, S-FIO-36 and S-FIO-38 and the goldens are unchanged.
- **Sheets: opening an .xlsx no longer holds the page's thread for 200 ms, and the worker is the default (L10-IMPORT-MAIN-THREAD).** The editor's Open now reads in a worker unless the host opts out (`createImportWorker={null}`; a function is the host's own factory, which must start `@b32nio/spindle-sheets-core/import-worker`; with none given the editor makes its own, `dist/import-worker.js` of `@b32nio/spindle-sheets-react`, and reads on the page's thread where there is no `Worker` or it cannot start, as before). The loss scan (`detectXlsxLoss` with the editor's formula engine) runs in that worker beside the read, **once**: its report is the one the dialog shows and the import uses (`importFromXlsx` takes `confirmLoss`, asked before anything is read; no is an `ImportError` with code `declined`), where the page scanned twice. The model is built in slices of 5 ms (`toWorkbookData` and `setData` are generators; `sliceMs` tunes it) on a workbook of its own that replaces the live one in one step, so a cancel, a failure or a worker that dies leaves the editor as it was, and Cancel works until that step (the notice shows the build's percent). The package bytes are moved to the worker (`transferBytes`; copied for a view of a larger buffer, a shared buffer or a caller that keeps its buffer), the worker posts at most `credit` (4) cell chunks ahead of what the page has acknowledged and lets each cell go as it queues it, the chunk is 2,000 cells (was 20,000: a task of about 10 ms on the page), the file's cells are dropped as the editor's are made, the editor asks for a slim result (no style tables, shared strings or theme: `slim`), and the reader is loaded, and the editor's own worker started once and stopped when it says it is ready (`warmImportWorker`: the first load of a worker's script held the page's thread for 100 to 300 ms in WebKit, which is now spent while the page is idle), when the toolbar offers Open. The protocol gained `scan`, `loss`, `go` and `ack`; the `import` request is sent after `ready`; `ImportProgress` has a `scan` phase, `importFromXlsx` reports `build`. The longest gap of the page's thread while the 100,000-row file and a file of a million cells open is asserted at 200 ms in Chromium, Firefox and WebKit (a timer-based meter, calibrated; the Long Tasks API is not in WebKit); the open of a file of a million cells holds less of the page's heap at its peak than the editor did before the worker (at most 90% of the legacy open's; the legacy open is an emulation of the open as it shipped, not the shipped code: this tree's reader with its release of cells switched off through an internal hook, which holds the file's cells and the built data until the model is made; the benchmark keeps it as `bench-open.mts legacy` and measures it in the same run, alternated, five of each, with a forced collection before every reading, so the number does not depend on the collector). Only the page's heap is shown lower: the whole process's peak is asserted at most 110% of the legacy open's (the worker thread's heap is included) and is not lower than it: from run to run, and from one Node version to the other, it is a few percent under to about 8 percent above the legacy open's, always inside the asserted 110 percent. Both are asserted in `open-memory.test.ts` (skipped, with a console note, on a machine below 6 GB, and a failing test on a CI run that skips it), and the open stays under a ceiling per cell in both modes. The cells of a sheet past 8,192 are kept in blocks (`BlockedMap` of `@b32nio/spindle-shared`, a `Map` subclass with the same methods, `instanceof Map`, insertion order, and an iteration that survives sets, deletes and `clear` during it, including the one that passes the 8,192 threshold; its iterators are plain objects, not native `Map` iterators (no iterator helpers), `structuredClone` of a split map is not a copy of its entries, one that is started and never finished holds nothing up, `getOrInsert` and `getOrInsertComputed` are overridden where the engine has them, and a lookup cost more than a `Map`'s, which the entry below (L10c) cut; `Sheet.cells` stays a `Map`), both the page's copy of the cells the worker hands over and the model's own table, so the growth of a table of a million cells is no longer one task of 40 ms or more (the longest step is a few milliseconds). The default worker starts at mount (and its idle warm-up), which a strict `worker-src` blocks: `createImportWorker={null}` opts out. New public surface: `BlockedMap` (shared), `preloadXlsxImport`, `IMPORT_DECLINED`, the `./import-worker` exports of sheets-core and sheets-react, and the options `confirmLoss`, `sliceMs`, `credit`, `slim`, `transferBytes` and `onSheet`. `documentation/import-worker.md` says what runs where, how the bytes are moved, how this is measured, and what is left (the steps after the swap, the sheet built whole in the worker: `documentation/sheets/TODO.md`). The benchmark scripts had been reading on the calling thread when they said they used a worker (the parent's loader stopped the thread from starting); they start it without the parent's options and report `usedWorker`. Results are the calling thread's (the differential over every fixture and hostile shape still passes); loss ids, loss reports and goldens are unchanged; no new loss id.
- **Sheets: a cell of a big sheet is found without hashing its key (L10c).** `BlockedMap`, which keeps the cells of a sheet past 8,192 cells, picked the table a key is in by a hash over twelve characters of it, which made a `has` cost up to about twice a `Map`'s on a sheet of a million cells; the table is now read off four of those characters (no loop), so `getCell` and `cells.has` cost about what a `Map`'s do (measured at no more than 1.5 and 2 times in `scripts/xlsx-fidelity/bench-store.mts`, which reads the editor's cell store on a million cells against a bare `Map`), `setCell` of a new and of an existing cell and a walk of the cells cost what they did, and the longest step of the table's growth stays about a millisecond (a plain `Map`'s is tens). The `Map` contract is unchanged, and so is a sheet of 8,192 cells or fewer. What the choice of a table assumes about keys (a cell's key is its row's id, then its column's; a key that does not fit fills one table, which past 32,768 entries is shared out over 64 more by a hash of the whole key, so that keys a room peer chooses cannot make one growth step big, and is answered as a `Map` answers) is in `documentation/import-worker.md`, which also says how the lookups are measured; the differential tests run the store against a native `Map` for twelve families of keys, and a test in a child process adds a million hostile keys under a heap and a time bound. What is left (the value is two array reads from the table's entry; the iterators have no helpers) is an item of `documentation/sheets/TODO.md`. No new public surface (`blockedMapPart` of shared is internal, for the tests).
- **Sheets: the places of a big sheet's cells are kept in typed arrays, about 17 bytes a cell instead of about 40 (L10-D1; L10 stays not met).** `BlockedMap` (the store of every sheet's cells past 8,192, which documents, collaboration, undo, export, find, filters and formulas all read) kept where each key is in 64 native `Map<string, number>` tables; the tables are now pairs of typed arrays (open addressing, a slot holds the entry's place and 32 bits of the hash of its key; the key is read from the blocks to compare, so a table holds no key of its own), sized by doubling and halved when an eighth of their slots are in use, and a key of more than 64 characters is kept in a native `Map` inside its table so that no step of a table is a pass over long keys. The hash of a table is of the whole key from a 32-bit seed chosen at random when the table is made; every bit of the seed changes which keys agree in the hash (tested: keys that agree at one seed do not agree, but for a pair or two, at any seed that differs from it in any one bit, or in the high or the low half), so a peer who does not know the seed cannot choose keys that agree in it. Keys that agree in the hash anyway cost probes, at most a pass over the keys of their table (the 32,768 at which a table spills), seconds in all, and change no answer. The API, the iteration order (insertion order, a deleted key set again at the end), `size`, the answers for every string key and the spill for hostile keys are unchanged, and the growth-step bounds are unchanged (`blocked-map-hostile.test.ts`, now also with keys of 64 and 65 characters: steps of 2 to 5 ms against the bound of 10); a seeded model test against a `Map` (3,000 short and 66 long sequences over eleven key families, with iterators held open) and `blocked-map-tables.test.ts` (slots a key, give-back after deletes, the shrink at an eighth, the counts of a table against its slots, no growth under churn, the seed, two keys that agree in all 32 bits of the hash) were added. Measured on a loop of a million sets, hits, misses, updates and deletes of cell keys (five runs each, medians): the store keeps about 15 MB less, and the loop is faster (set 353 ms against 637, get 186 against 274, has of absent keys 177 against 600, set of present keys 153 against 205, delete 311 against 439); keys of exactly 64 characters are about 30% slower to delete than on master, and keys of 65 and more are as on master. In the open of the 1,000,000-cell file in a worker, in the Node bench process, compiled build, five alternating runs each (load 3.3 to 4.4): main-thread peak heap 243 MB (234 to 255) against 254 MB (250 to 279), open 3,134 ms (3,079 to 4,681) against 3,128 ms (3,074 to 3,469), longest task 41 ms (35 to 113) against 36 ms (35 to 77), **peak process RSS 700 MB (634 to 730) against 709 MB (696 to 733): not distinguishable** (the ranges overlap; the saving is smaller than the run-to-run noise of the peak). The checksum is equal. **L10 stays NOT MET** (peak RSS above 600 MB): the spike measured the columnar hand-back alone at about 558 MB, under the bar, and this change adds margin (about 525 MB combined) and faster store operations; the row, the benchmark record and the release notes are not edited here.
- **Sheets: an .xlsx can be read in a Web Worker, with progress, Cancel and a memory budget (S20).** `importXlsxInWorker` (`@b32nio/spindle-io/xlsx`) runs the same reader with the same limits in a worker and hands the result back in chunks (a documented, structured-cloneable protocol), with a progress callback, an `AbortSignal` (new `ImportError` code `cancelled`), a start timeout (the file is read on the calling thread when the worker does not start) and a stall timeout (`worker-failed`: a told failure, never a frozen page). The worker script is the `@b32nio/spindle-io/xlsx/import-worker` export (opt-in, no inline code, no network). In the editor the `createImportWorker` prop of `WorkbookCanvas` turns it on: a polite status with the words and a Cancel button shows while a file opens. `memoryBudget` (bytes, 512 per cell) lowers the cell limit and is told as `xlsx.package.sizeLimit`. The result is the one the calling thread gives (a differential test over every fixture and hostile shape); the loss scan and the model build stayed on the page's thread in this entry (the entry above moved them). Loss ids and goldens are unchanged.
- **Sheets: a chart paints cheaper, and the caps go back up (pie of 12 slices, chart paint cost 60, a clip of one path of 8 segments).** The geometry a chart's bitmap is painted from draws the boundaries of the slices of a pie once, as one line for each from the centre to the rim after all the slices, and not the outline of each slice (the pie looks the same except that the 1 px outline along the rim is not drawn; the markup form that slides draw is unchanged), which is what a pie costs most to paint on WebKit. With it `MAX_PIE_SLICES` is 12 (was 5), `MAX_CHART_PAINT_COST` is 60, the bound of a picture (was 40), so the line charts of up to 107 categories (one series) and 34 (three) are drawn again, and a clip of one path used three times is admitted up to 8 segments (`clipSegment` 1.4, was 2 for 4 segments; `clipEvenodd` 0.95). The page also paints one tiny picture with an arc and a clip once, when it is idle, through the paint queue (`SvgRasters.warmUp`, in every engine), so the first pie or clip pays less of the browser's first paint of curved edges and of a clip. A chart or clip over them is the placeholder as before (`xlsx.charts.overBudget`, `xlsx.images.svgOverBudget`; the effect text names the caps, goldens regenerated). The scenario of the paint gate no longer paints the radial gradient the budget refuses: it asserts the refusal. Nothing is lost: the chart part is kept and written back as the file had it. Not Excel-verified (D8).
- **Sheets: charts drawn tighter (pie of at most 5 slices, chart paint cost 40; superseded by the entry above: 12 slices, cost 60).** A sheet draws a pie of at most 5 slices (`MAX_PIE_SLICES`, was 12): a pie of more is kept, shown as the labelled placeholder and told once for its part as `xlsx.charts.overBudget` (reason cap) on import and export, as before. A chart is admitted up to a paint cost of 40 (`MAX_CHART_PAINT_COST`, a paint weight of 100 at 800 x 500 px; a picture's is 60), so a line chart of many points or many series that was admitted above that cost is a placeholder (`xlsx.charts.overBudget`, reason paint). The first cold paint of a chart in WebKit is the slow one; 5 slices is a measured safe size (pies of 6 to 11 slices were not measured) and a few line charts that would have passed at the old bound are placeholders too. A clip of one path used three times is admitted up to a path of four segments (`clipSegment` 2, was 0.9 and fourteen): its first cold paint in WebKit was the slow one at the larger sizes; four is a measured size, not a maximum, and a larger clip is a placeholder (`xlsx.images.svgOverBudget`, told as before). The editor, the import and the export all ask the one predicate (`chartPaintOver`), so a chart is drawn exactly when it is not told. Nothing is lost: the chart part is kept and written back as the file had it. The effect text of `xlsx.charts` names 5 slices; goldens of the charts regenerated. Not Excel-verified (D8).
- **Sheets: data validation, enforced and written back (S18).** The rules of an .xlsx file's `dataValidations` are imported (lists typed in or from a range, a name or another sheet; whole, decimal, date, time, text length and custom formula; every operator, `allowBlank`, the hidden arrow, prompts and error messages, the three error styles, the IME mode and the attributes of the list), kept in a per-sheet collaborative map keyed by stable-id ranges that move and shrink with row and column edits (collab schema 10), enforced when a cell is edited (an entry a rule does not allow asks first with the rule's own title and message and the buttons of its style) and when text is pasted from outside the grid (a stop rule leaves the cell out and says how many), offered in an accessible dropdown (a button or Alt+Down, arrows, Home, End, Enter, Escape, type-ahead, options and messages as text) and written back through the strict writer with its own validator. A fill and a paste of cells copied inside the grid are not judged (documented). Typing a time (`9:00`, `10:00 PM`) into any cell, with or without a rule, now stores the day fraction with a time format, as a typed date stores its serial (the way Excel stores it; UNVERIFIED); a text length rule counts the characters of that number, as for a typed date, not of the text typed. Formulas run in the bounded rule context of the conditional formats, with a cost model and a told state for a rule that is too big. A rule whose formula the engine cannot calculate is kept as written and not enforced (`xlsx.dataValidation`, `kept`), the Excel 2010 form in the extension list is kept and not read (`xlsx.dv.crossSheet`), and what cannot be kept is told (`xlsx.dv.unsupported`, `xlsx.dv.messageCut`, `xlsx.package.sizeLimit`, `xlsx.dv.dropped` on export). Nothing has been opened in Excel (D8): `documentation/sheets/data-validation.md`.
- **Slides and documents: a .pptx download has the same bytes every time, and every entry of a .docx is dated 1980-01-01 (determinism fix).** The .pptx writer no longer writes folder entries (`_rels/`, `ppt/`, ...), which the zip library dated with the wall clock, so two exports of the same deck a few seconds apart could differ; every entry of a .pptx is dated 1980-01-01 and the parts and their order are unchanged. Every entry of a .docx (the `word/` and `word/_rels/` folder entries too) is now dated 1980-01-01 as well (the `docx` library dated them with the clock), but the bytes of a .docx can still differ from one export to the next in `docProps/core.xml` (the time the library writes) and in generated ids (a counter-assigned id such as `wp:docPr id`); see `DOCX-ZIP-IDS` in the docs TODO.
- **Sheets: conditional formatting, applied read only and written back (S17).** The rules of an .xlsx file's `conditionalFormatting` blocks are imported, drawn on the grid and saved back: cell value (all eight operators), formula (relative and absolute references, names, other sheets), top / bottom (items and percent), above / below average (standard deviation, the equal form), duplicate and unique values, the four text rules, blanks and errors, dates occurring (the ten periods), colour scales of two and three stops, data bars and all 17 icon sets, with priority, `stopIfTrue` and the differential format (bold, italic, underline, strike, font colour, fill, borders, number format). A rule's ranges are stable-id rectangles like a merged region (they follow inserted and deleted rows and columns, and a sort keeps them on their rows, with the references in its formulas and its anchor), and its formulas are trees in stable ids built relative to an anchor cell (the top left cell of the rule's first range in the file, held as ids). The grid evaluates only the cells in view, read only and bounded (a rule over more than 250,000 stored cells is not applied, a frame gives at most 30,000 cells and 20 ms to it; the statistics of a rule are walked in steps charged to the frame, shared by rules with the same ranges and not made again for an edit outside them, and a formula that would cost more than about 2,500 cells of a range for each cell is not applied; the counters are on `workbook.getCfPainter(sheetId).status`), and paints the format over the cell's own style: fill or colour scale, data bar, vector icon, borders, number format. There is no manager UI or toolbar control. The Excel 2010 form of a data bar or icon set (`x14:conditionalFormatting`) stays in the sheet's kept extension list and is saved back linked to its main rule; negative bars, the axis and custom icons are not drawn. What a rule does is the editor's reading, not checked in Excel (`documentation/sheets/conditional-formatting.md`, D8 pack rows 41 to 47). Collab schema 9: one flat key `cf:<id>` of the sheet's `meta` for each rule (at most 5,000 a sheet and 20,000 over the room; a file opened into a room is cut to them and says so), a v8 client is refused from the first write of a rule, every value from a peer is rebuilt. The writer (`exportXlsx`) writes the blocks, the `dxfs` it allocates and the x14 link, validated against the schema (`xsd-check.mts`, 0 errors). Loss delta: `xlsx.conditionalFormatting` (`kept`) is now only for rules kept as written and not applied (a colour scale of four stops, a formula the engine cannot calculate, a pivot block); `xlsx.cf.unsupported` (`lost`) is new for a rule the file format does not define (not kept), a rule of a block with no range of the sheet and an extension list inside a block; `xlsx.cf.dataBarExt` and `.iconSetExt` stay (`approximated`); `xlsx.cf.formulaRule` and `xlsx.cf.stopIfTrue` are gone; `xlsx.package.sizeLimit` has three new kinds (rules, ranges and raw text over `maxCfRules`, `maxCfRanges`, `maxCfRawChars`); export: `xlsx.cf.dropped` (a rule or range the writer cannot write). For consumers of `@b32nio/spindle-sheets-core`: the `Sheet` interface gained three REQUIRED methods, `getCfRules()`, `getConditionalFormats()` and `getCfVersion()` (a BREAKING change for a host that implements `Sheet` itself, which must add them; nothing changes for the callers of a sheet the package makes), and the optional `getCellsVersion()` and `getCellChangesSince()`. Fixtures `cf-rules`, `cf-kept` and `cf-hostile`, whose model goldens now carry the rules; the model dump of every file with conditional formatting changes (`cf-basic`, `cf-x14`, `libreoffice-rich`, `xlsxwriter-rich`).
- **Sheets: the SVG paint budget is tighter for gradients and clip paths (S16 follow-up).** An SVG gradient of more than two stops is a placeholder (`xlsx.images.svgOverBudget`, told on import and export as before): its first paint in a WebKit process costs far more than that of two stops, whatever the shapes. A gradient that strokes a shape is a placeholder (a stroke with a gradient costs far more to paint than a fill), a gradient fill admits one painted shape at 600 x 400 (it was two), a clip path of one path three uses of 14 segments (it was 21) and of circles four (it was six). The weights (`gradient`, `clipElement`, `clipSegment`) and `SVG_RICH_STOPS` are in `packages/shared/src/svg-allowlist.ts`; no new loss id, no new dependency. A part that was drawn and is over the budget now is kept and saved back as the file had it (`fixtures/xlsx/grid-svg-gradient.xlsx`, with its goldens, shows a gradient of three stops and a gradient stroke told on import and on export).
- **Sheets: bar, column, line and pie charts drawn read only from their cached values (X11c).** A chart object whose kept chart part holds cached values (`c:numCache`, `c:strCache`, literals) and is a bar, column, line or single-series pie chart is drawn over the grid instead of its placeholder, by the shared reader and renderer of X11a/X11b: as an image (the chart's geometry, painted once into a bitmap through the S16 raster path, its allow-list parse and its paint budget) with the chart's text (title, ticks, categories, legend) laid over it as text nodes, so a title with an accent, a euro sign or CJK is drawn too and no markup is ever put into the page. The image's accessible name is the chart's title, kind and series, and says it is as saved in the file: the chart shows its cache, never the cells. It moves with its anchor like every object, takes no pointer or focus, and the part is written back byte for byte (no change to the writer, the model or the room's schema). Every other chart (scatter, area, stacked, combined, 3-D, no cache, over the caps) stays the labelled placeholder; a chart over the paint budget is a placeholder told once for its part as `xlsx.charts.overBudget` on import and export. The text of `xlsx.charts` now says what is drawn. New fixture `grid-charts.xlsx`, scenarios S-FIO-38 (cold paints of each chart kind) and S-FIO-39 (open, drawn, download keeps the parts). Not compared with Excel (D8).
- **Sheets: images and objects on the grid, read only (S16).** The pictures, charts, shapes, text boxes and controls of a sheet's drawing are read into the sheet's objects (kind, anchor in the stable ids of rows and columns with offsets, extent, name, the alternative text of the file, the kept parts they show) and drawn over the grid as a DOM overlay that takes no pointer events and no focus: a picture of a format a browser draws (PNG, JPEG, GIF, WebP, BMP, SVG, by the signature of its bytes, within injectable limits `maxObjects`, `maxImages`, `maxImageBytes`, `maxImageTotalBytes`, `maxImagePixels`) is an `<img>` with a data URL (an SVG is an image, never markup in the page), anything else is a labelled placeholder (`Chart (kept, not editable)`...). Objects move with their cells on insert, delete, resize and hidden rows, read from the converged order maps like every kept range (no second mechanism), so every peer of a room agrees; the export writes the corners of the anchors that moved into the drawing part and leaves every other byte as it was. Collab schema 8 (flat `object:<id>` keys and `objectsRest` in the sheet's `meta`; v7 clients are refused once a room holds an object; `getCollabBlockers`: `collab.objectsOverCap`, `collab.keptPartsOverCap`). Loss: `xlsx.images` no longer reports a picture that is drawn; `xlsx.charts`, `xlsx.objects.shapes` and `.textBoxes` stay `kept` with the new text; new `kept` items under `xlsx.package.sizeLimit` for objects and pictures over a limit; `xlsx.package.keptAnchor` now means the anchors that are not modelled. A picture whose part reaches a joining peer after its objects is drawn when it arrives; rows an autofilter hides count for nothing in the distance of an object for `twoCell`, `oneCell` and `absolute` alike (the same set in the editor, the import and the export, so an object reopens where the grid drew it), and a `oneCell` object whose rows were all deleted is at the first row after them at its size and follows later inserts (told as moved); pictures the reader does not model (a negative offset, the `Choice` of `mc:AlternateContent`, another prefix, a one-cell anchor with no extent...) are read or told under `xlsx.images`, never dropped silently; a corner span must be exactly one corner element; limits that are not numbers fall back to the defaults; a room reads at most 20,000 objects over all its sheets; one view holds at most 32 Mi characters of picture data URLs (about 24 MiB of picture bytes, each picture counted once however many objects show it) and has the browser decode at most 64 million pixels (the `pixelLimit` prop), and shows the rest as `kept, not drawn`; the pictures drawn together have an import bound in pixels too (`maxImageTotalPixels`, 64,000,000, each part once, an SVG as 1,000,000, told under `xlsx.package.sizeLimit`); an SVG is drawn only when a real, bounded parse of the document accepts it against an allow-list (within 256 KiB, 5,000 elements and 32 levels; well-formed; the two exact namespace addresses; purely graphical elements and plain attributes only; no filter, `use`, `mask`, `style`, `script`, `image`, link, entity or character reference, CDATA, document type or processing instruction; comments are never read; filters are refused because their cost is not bounded by the size of the file), otherwise it is a placeholder told under `xlsx.images` (a picture the file hides is the one exception: it is not drawn and not told); the reader records, when the file is opened, the exact spans of the anchor and the corners of every object it models, by the hash of the drawing part (in the graph of the kept parts), and a drawing is written over only the spans that are that record for that object (an anchor the reader did not model, over the cap or in a `Fallback`, is in no record, so no peer's value can name it; an anchor that holds another anchor or a second corner is not modelled); on top of that the spans of all the objects of a drawing are checked together (a corner of the object's own anchor, no two overlapping), and every object involved in a span that is not stays where the file had it and is told; frozen rows and columns are panes as on the canvas, each clipping its own part of an object; a picture the file did not describe has an empty alt, never its name; a picture inside a group is reported under `xlsx.images`; a drawing that was read and has no anchors left is recorded as such (`objectsRest` 0) and is not told as an anchor that stays. A raster picture whose header gives no pixels the editor can read is not drawn (a placeholder, counted under the picture limit item), and the JPEG header is read past padding between segments as libjpeg does. A two-cell anchor follows its `editAs` (ECMA-376 `ST_EditAs`): `twoCell`, and a missing attribute, moves and sizes with the cells, `oneCell` moves with its top left cell and keeps the size the file gave (in distance, so a covered row or column made taller or wider does not resize it), `absolute` keeps its distance from the top left of the sheet (rows or columns inserted, deleted, hidden or resized above or before it neither move nor resize it, and the cells at that distance are written); the same on every peer, from the converged order maps and sizes; a peer's span for an anchor corner must be a `from` or `to` element. The picture cache is bounded by the characters it holds (twice one render's 32 MiB), not by 64 pictures. An SVG is painted once into a bitmap for each picture and size (drawn into a canvas from its safe data URL and shown as the bitmap, at most 400,000 px, at most two painted at a time; the cache is least-recently-used and never evicts a bitmap in view, so a view larger than the cache is painted once at a smaller size and then left alone, and a size no longer asked for is not painted) and charged by the weight of its geometry (path segments, polyline points, text runs, gradient, clip and opacity uses, counted while the file is read, calibrated on Chromium, Firefox and WebKit so that any SVG the budget admits paints in under 250 ms, with a margin of 1.5; text that holds a glyph at or above U+0080 (an emoji, a symbol, CJK, accented Latin) is a placeholder because the first one a WebKit process paints costs a large part of the 250 ms bound whatever it is, and so is text larger than a tenth of its picture or with more than 24 distinct glyphs, and a gradient of more than two stops: the weights and these caps are set from the medians of the cold paints of each family on the CI runner's slowest engine, WebKit, and S-FIO-36 asserts that five cold paints of each family on a fresh context are all under 250 ms on every engine) times the pixels of its bitmap, at most 0.4 MP so a large SVG is drawn softer, at each object that draws it (60 units for one picture, 600 for a view): over the budget it is a labelled placeholder, told as `xlsx.images.svgOverBudget` on import and on export, and an object the file hides is told on export as `xlsx.objects.hidden` as well as on import. Not Excel-verified (D8). No editing of objects (build plan 3.5).
- **Sheets: opaque sheet and workbook parts, kept and written back (S15).** The editor keeps what it neither edits nor draws and saves it as the file had it, in the new `Download`: drawings with charts, shapes, text boxes and pictures, pivot tables with their caches and records, slicers, sparklines and the other extensions of a sheet (Excel 2010 conditional formats and validation), tables (the definition; the cells stay plain cells), external links, custom XML, printer settings, form controls with their legacy drawing, embedded objects, page setup (orientation, paper, scale, fit to page, print options, margins, headers and footers), sheet and workbook protection flags (stored, **not enforced**), phonetic settings, custom views, protected ranges and the OLE size. The parts are stored once each in the content-addressed opaque store (`@b32nio/spindle-shared/opaque`, X5) and written back **byte for byte**, with their relationships under the ids the file gave (nothing inside a kept part or element is rewritten; a part is renamed only when the writer makes a part of the same name for that workbook). Manual page breaks, ranges whose errors are ignored and every plain range inside kept content (sparklines, x14 conditional formats and validations, protected ranges, custom views, tables, pivot tables and caches, chart series) are anchored by row and column ids, so they move when rows or columns are inserted or deleted; a range whose corner row or column is deleted shrinks onto the line that stays (worked out when the range is read, from the shared order maps and the heirs the deleting peer wrote, so every peer works out the same range from the same state; an insert and a delete at one index can leave different results depending on which came first, as the grid itself does, but peers always agree with each other; not Excel-verified); what cannot follow (a range of which every row or column was deleted, a name or formula, a table that would change size) and the anchors inside drawings (plan S16) stay where the file put them and are told, on import and in the save, with the new id `xlsx.package.keptAnchor`; the new **Preserved content** button in the grid (a real button: Tab, Enter, Space, Escape) lists what is kept and the same lines. A file opened into a shared workbook now replaces the room's whole document for everyone, kept content included, in one transaction through the room's channel (before, a file open replaced the opener's copy only and the next change by a collaborator discarded it); the import dialog says so before it opens (new id `xlsx.package.roomReplaced`, also for a .csv), every peer's undo stack is cleared and the replacement is not an undo step; two files opened at the same moment leave exactly one of them, the same on every peer (the content lives under a generation key; the other and edits made against the old content are replaced); the dialog of a shared workbook says what is replaced for everyone, with the buttons "Replace the shared workbook" / "Cancel", and `importWorkbookFile` refuses a shared workbook unless `replaceSharedWorkbook: true` is passed; a part with a DOCTYPE, an entity declaration or a processing instruction, and an external target other than http, https, mailto and tel, are left out and told (`xlsx.package.invalidParts`); the import dialog says "Nothing in this file is lost" and offers Import when the report lists only kept items. Macros are never kept (`.xlsm` is saved as `.xlsx`, `xlsx.macros` stays lost), nor are ActiveX controls (new loss id `xlsx.objects.activeX`), data connections and what needs them; parts nothing names, elements that are not valid, an address with an unsafe scheme and form controls on a sheet that has notes are left out and told (new loss id `xlsx.package.invalidParts`, `lost`, one item for each reason); a part over 16 MiB, all over 64 MiB or 10,000 parts, are left out whole and counted as `xlsx.package.sizeLimit` (new limits `maxOpaquePartBytes`, `maxOpaqueTotalBytes`, `maxOpaqueParts`). The loss ids `xlsx.charts`, `.images`, `.tables`, `.pivotTables`, `.slicers`, `.sparklines`, `.externalLinks`, `.sheetProtection`, `.workbookProtection`, `.sheet.customViews`, `.print.setup`, `.print.breaks`, `.print.headersFooters`, `.cf.dataBarExt`, `.cf.iconSetExt`, `.objects.shapes`, `.textBoxes`, `.formControls` and `.embeddedObjects` change state from `lost` or `approximated` to `kept` (the import dialog groups them under "Kept, not editable"); a chart, image, control or embedded object that nothing names is `lost`. A table whose header cells were edited is left out of the saved file (Excel repairs the file otherwise) and the save says so (`xlsx.tables`). Collaboration schema 7: the bytes of the parts are the top-level `opaqueParts` map (verified against their SHA-256 on the reading side, over-size parts refused), the graph and each sheet's elements are the flat key `opaque` of the `meta` maps; a v6 client is refused. `SpreadsheetSheet.opaque`, `SpreadsheetExportInput.opaque` / `opaqueParts`, `SpreadsheetImportResult.opaque` / `opaqueParts` / `opaqueDropped`, `WorkbookData.opaque` / `opaqueParts`, `WorkbookImpl.getPreservedContent()`, `ImportLimits.maxOpaque*` and `PreservedContent` are additive. Not verified in Excel (D8: files 12 to 21 of `fixtures/xlsx/real-app-checks.md`); the structural validator, the ECMA-376 schemas (`xsd-check`, 0 errors) and LibreOffice (42 of 42 files) accept what is written. Two new fixtures (`opaque-extras`, `edge-opaque-hostile`).
- **Sheets: the own XLSX package writer, `exceljs` removed (S14).** Download writes the whole package itself, on `jszip` (no new dependency; `exceljs` is out of `package.json`, `package-lock.json` and every test and script):
  `[Content_Types].xml`, relationships, `workbook.xml` (sheets in order with their visibility, defined names with print areas and titles and the hidden `_xlnm._FilterDatabase` of each filter, `calcPr` with the S7 rule, the 1904 date system,
  the active tab), `styles.xml` (fonts, fills, borders, number formats, cell formats, `dxfs`), `sharedStrings.xml` (shared strings, not inline), each sheet with its children in the order of ECMA-376 (`sheetPr`, `dimension`, `sheetViews`,
  `sheetFormatPr`, `cols`, `sheetData`, `autoFilter`, `sortState`, `mergeCells`, `hyperlinks`, `pageMargins`, `legacyDrawing`), cell types `n s b e str`, formulas with their cached values (`_xlfn.` prefixes, array and dynamic-array formulas with
  `cm` and the metadata part, the S8b `@` rules, formulas kept as the file had them), notes, **threaded comments with their persons** (the S9 limit ends: a thread with replies, its dates and its resolved state are written as a threaded comment with the
  placeholder note Excel keeps beside it), and `docProps` that say `Application` is `Spindle` (never "Microsoft Excel") and carry no clock: the dates are the ones a host passes in the new `metadata` option of `exportToXlsx`. The same workbook gives the same bytes
  (fixed zip dates and order, GUIDs made from what they name). What the file format cannot hold is cut, left out and told through `onWarning` (texts over 32,767 characters, formulas over 8,192 (the same limit the importer applies: `xlsx.package.sizeLimit` on import; on Download written as the value, with a warning for each of the first ten, naming the id, the sheet and the cell, to a host that sets `onExportWarning`: the editor shows nothing itself, and without the prop the formula is written as its value silently), numbers outside Excel's range (0 under 2.2251E-308, `#NUM!` over 9.99999999999999E+307), a lone surrogate half, more than 64,000 cell formats or 200 number formats,
  overlapping merges and array ranges, a workbook with every sheet hidden). A structural validator (`packages/io/src/xlsx/validate-package.ts`, the S9 and S10 checks unified, run on every package the writer tests, every fixture
  round trip and 120 seeded hostile models make) checks the package, and an allow-list of the elements, attributes and values each element may have, made from the ECMA-376 schemas, checks every part (it is a check against the schema as data: it does not check the order or the number of most children, and it is not Excel); `scripts/xlsx-fidelity/lo-check.mts` opens the re-export of every fixture in LibreOffice and compares what it shows. Nothing is Excel-verified: the ten files to open are in `fixtures/xlsx/real-app-checks.md` (D8).
  The rules for the names of sheets (1 to 31 characters, none of `[ ] : * ? / \`, no apostrophe at either end, not "History", twins apart in the upper and the lower case) are one function now, `fileSheetNames` (with `foldSheetName`, `withSuffix` and `SHEET_NAME_MAX`: new, additive exports of `@b32nio/spindle-shared`), used by the editor's export, the reader and the writer, so the names in the formulas of a file are the names in its `workbook.xml`. A comment's date with no zone is read as UTC, so the same model gives the same bytes in every time zone, and only ISO 8601 dates of the years 1 to 9999 are written. Round trips: the diff of `roundtrip.json` is empty for every fixture but one (`filters-sort`: a colour filter the editor does not model). The reader's differential test now runs against the frozen results of the `exceljs` reader (`packages/io/src/xlsx/oracle/`).
  A filter by an icon set of Excel 2010 (`3Stars`, `3Triangles`, `5Boxes`) or the `NoIcons` ("No icon set") record, none among the 17 sets of the base `iconFilter`, is written in the form [MS-XLSX] 2.2.4 Worksheet extensions (https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/07d607af-5618-4ca2-b683-6a78dc0d9627), 2.4.29 iconFilter (https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/1938fcf8-d1c5-4e18-972d-54c3a7511a77) and ST_IconSetType (https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/bfdf00a5-4e49-4b00-8803-32250e1683c2) give, an `mc:AlternateContent` in the `filterColumn` (the Choice Requires the x14 namespace and holds the x14 `iconFilter`, the Fallback holds `customFilters`; for `NoIcons`, a record the specification says to ignore, the `Choice` stands alone with no Fallback, the editor keeps it as preserved, inert data and never as a criterion, and it is not counted in `xlsx.autoFilter`; UNVERIFIED in Excel), read back as the same filter (the `Choice` is taken only when its `Requires` prefix stands for the x14 namespace, else the `Fallback` is read; an `AlternateContent` with nothing readable makes the filter `incomplete` and is counted in `xlsx.autoFilter`; an `iconId` is read as any unsigned int and written only as an id the set has), and never put in the base `iconFilter`; the form is hand-authored from that text and its schema, not saved by Excel (the check is in `fixtures/xlsx/real-app-checks.md`). The validator also refuses a repeated attribute, a DOCTYPE and an entity declaration in any part.
  Licence audit: `documentation/dependency-licences.md`. Loss delta: `xlsx.comments.threaded` is `kept`.
- **Sheets: filters, sort state and hyperlinks (S10).** An .xlsx file's `autoFilter` is imported as the sheet's filter (its range, header row first, anchored to the rows, and a column filter for each `filterColumn`) and its `sortState` as the sort order and the range it was applied to. The editor evaluates a list of values (with blanks), one comparison (equal, not equal, contains, begins with, ends with, the ordered comparisons) and between; other criteria (top 10, colour, icon, date rules and groups, other wildcards) are kept as the file had them, written back and reported as `xlsx.autoFilter` (`approximated`), and a sort by colour, icon or list is not kept. The rows a filter hides are hidden by the filter (so clearing it shows them), not by hand, when every criteria of the sheet is evaluated; otherwise the file's hidden rows stay hidden. Download writes the filter, its criteria, the sort and the hidden rows. A filter checks at most 5,000,000 cells per pass (data rows times filtered columns); rows past that stay unfiltered and are reported (`xlsx.package.sizeLimit`) and shown in a status line. Text in filters compares with an upper-case fold per code point (Greek final sigma and `İ` fold; `ß` and `SS`, `ı` and `i` stay apart; Excel's behaviour unverified), and a sort in the editor writes the rows it sorted as the `sortState` range. Hyperlinks: an external address (`http`, `https`, `mailto`, `tel`), an internal one (`location`: a cell, a range or a defined name), its tooltip, and a formula cell with a link keep all of it; every other address (`javascript:`, `file:`, `data:`, a relative path, a scheme hidden by blanks, control characters, mixed case or percent escapes, a blank inside an `http` or `https` address such as `https://a b`, over 2,083 characters) stays plain text and is reported as `xlsx.links.unsafeScheme`, by the same check on import, export, display and follow. A plain space inside a `mailto:` or `tel:` address (a phone number as typed) is kept as `%20`, in the stored and the written address, and reported as `xlsx.links.addressEncoded` (`approximated`; any other blank there is refused as above; Excel was not run on such an address, so that it reads the encoded form the same is unverified). A linked cell is drawn blue and underlined; Ctrl/Cmd+click, the link bar's button and Alt+Enter follow the link (an internal one moves the selection, switching the sheet; one that is not there says so; an external one opens in a new tab with `rel="noopener noreferrer"`), and the link dialog accepts `#Sheet2!A1`. The filter's rows are now hidden rows for the grid (headers, selection and hit tests skip them). Reading is bounded (`maxFilterItems` 100,000 filter values, date groups, comparisons and sort conditions per package; 65,530 links a sheet), every cut is a counted `xlsx.package.sizeLimit` item, and a structural check of the written package covers the filter, the sort and the links. **Collaboration schema 6:** a cell's `hyperlink` may be an object, a sheet's `meta` has the flat keys `autoFilter` and `sortRegion`, and a multi-select filter is stored with an array of values (a Set did not survive the shared document); a version 5 client is refused a room that holds them, and every value a peer writes is rebuilt before it is used.
- **Sheets: notes and threaded comments (S9).** The notes (`comments*.xml`) and the threaded comments (`threadedComments/*.xml` with their `persons`) of an .xlsx file are imported as the
  editor's comment threads (author, date, replies, resolved from `done`): a note is a thread of one comment with no date, a reply joins the thread of the root its `parentId` chain ends at (a
  missing parent makes a comment a thread of its own, a loop is opened at one comment), a date the calendar does not have is no date, a person the file does not list is `Unknown author`, and the placeholder note Excel keeps for each threaded comment is left out.
  Download writes each thread as a legacy note (comments part, VML drawing, `legacyDrawing`, relationships, content types): a thread with replies becomes one note holding every comment, and
  a resolved thread is no longer marked, both reported as warnings until the package writer can write threaded parts (S14). Reading is bounded (`maxComments` 100,000 and `maxCommentChars`
  16 Mi per package, a comment cut at Excel's 32,767 characters, each part read once; every cut is an `xlsx.package.sizeLimit` loss item) and so is writing (at most 100,000 notes, text cleaned of
  characters XML cannot hold). The comments panel is a labelled region with named buttons, opening it by the keyboard puts the keyboard in it, Escape closes it (the first Escape over an unsent comment keeps the comment and says so)
  and the grid gets the keyboard back. No change to the collab schema (the `threads` map is used as it is): a comment action now writes only its own thread to the shared document (it rewrote every
  thread of the sheet), and a file opened into a shared workbook keeps in the opener's copy at most 10,000 threads, 20,000 comments and 4,000,000 characters (a thread its first 100 comments), what is left out reported as `xlsx.package.sizeLimit` with its count. A file open writes nothing to the shared state (as for its cells): its notes are in the opener's copy only, not shared with the others, and the next change by another collaborator replaces that copy with the shared state; the keys of a deleted sheet's threads are removed. The notes the writer produces are checked
  structurally (element order, ids, relationships, content types) by a check run over every writer test and every fixture round trip, and the writer refuses to overwrite a part of the package. Loss delta: `xlsx.comments` removed; `xlsx.comments.threaded` and `.richFormatting` now say `approximated` (imported, written as notes without replies' structure and formatting).

- **Sheets: implicit intersection inside calls of legacy formulas, and blank cells in a range spill (S8b).** A formula an .xlsx file saved without the array or dynamic-array mark is intersected by
  Excel wherever it works a range out for one value, not only for a range outside every call: `=LEN(A1:A3)` is the length of the cell in the formula's row (`#VALUE!` outside the range's rows),
  `=IF(A1:A3>1,1,0)` the result for that cell, `=ABS(A1:A3)` its absolute value, `=SUM(A1:A3*2)` the sum of that one cell's double, and `=ROUND(Col,0)` the same through a name. The import now
  writes the `@` Excel 365 shows (`=LEN(@A1:A3)`, `=SUM(@A1:A3*2)`, `=ROUND(@Col,0)`) by a table of how each of the 229 catalog functions takes each argument (`arg-classes.ts`: a value,
  a reference, an array, or passed through, each class taken from the parameter tables of LibreOffice's Excel filters and cited per function in the tests; where those tables do not settle a position, as for most dynamic-array era functions, nothing is intersected and the position is listed as unverified in `documentation/sheets/core/formulas.md`). A range a
  function takes whole (`SUM(A1:A3)`) and everything inside an array parameter (`SUMPRODUCT(A1:A3*2)`, `INDEX`, `LOOKUP`) stay as they were. The export drops the `@` the rule added (the file keeps its bare range;
  no `_xlfn.SINGLE` is written for it) and keeps `_xlfn.SINGLE` for any other. A formula typed in the editor is not changed. The S8 comparison with the saved result stays as a net for what the table does not reach
  and the S8 TODO items for a name or a literal range in a one-value call are closed. A file formula that fits the parser's 10,000 characters as saved but not with its `@` is kept as saved (cachedOnly, in the existing `xlsx.formulas.cachedOnly` item), not recalculated with array semantics. A range reference that spills (`=A1:A3`, a name that is a range) now shows a blank source cell as 0, as the plan's Excel values have it
  (`=B2&"x"` on that spill gives `"0x"`); `=A1:A3*1`, `SORT`, `UNIQUE` and `FILTER` are as before. New fixture `implicit-intersection` (results hand-authored from the plan's Excel values, not saved by Excel); no existing golden changes; no new loss
  item; no collaboration change (no new Y data, schema version stays 5). Details: `documentation/import-loss.md`, `documentation/sheets/core/formulas.md`, `documentation/sheets/TODO.md`.
- **Sheets: defined names (S8).** Named ranges, constants and formulas, workbook-scoped and sheet-scoped (the sheet's own name wins), print areas and print titles. The engine
  resolves a name in a formula (`=Total+1`, `=SUM(Rates)`, `Sheet1!Local`), a name may refer to other names and to 3D references (a cycle, a chain deeper than 32 names or more than
  256 expansions in one formula is `#NAME?`, never a hang), a rename of a sheet rewrites the names that refer to it, deleting a sheet removes the names local to it and turns the others'
  references into `#REF!`, inserted and deleted rows move them, and everything is undoable. The XLSX reader and writer keep `definedNames` (names valid by ECMA-376 and Excel's rules,
  at most 20,000, none repeated in a scope in any case; hostile input is bounded and tested in a child process), names the engine cannot calculate are kept as text and written back, and a
  formula that uses such a name keeps its saved value. A name manager dialog (toolbar button or Ctrl+F3; list, add, edit, delete, keyboard access) and the name box showing the name of the
  selected block. Collab schema 5: a top-level `names` map with flat keys, stamped idempotently on attach and before the first write of a name. New API: `WorkbookImpl.getDefinedNames`,
  `addDefinedName`, `updateDefinedName`, `deleteDefinedName`, `getPrintArea`/`setPrintArea`, `getPrintTitles`/`setPrintTitles`, `getNameForRange`, `WorkbookData.names`; in shared,
  `definedNameProblem` and friends. Loss delta: `xlsx.definedNames` now only for names kept as text or left out; `xlsx.print.areas` and `.titles` removed. A formula that uses a defined name
  is now calculated instead of kept as saved when the name is one the engine can calculate.
  Round 1 of the review: a formula without the array mark that uses a name that can be more than one cell intersects it like a literal range (`=Col*2` is `=@Col*2`, no spill); a name with a
  relative reference (`Sheet1!A1`) is kept as text, never made absolute, and reported as `approximated`; a name that refers to a sheet that is not there is `#REF!` (typed: refused) on
  every peer, whatever the order of a concurrent rename; `INDIRECT("Name")` reads a name that is a reference; the export reports (`onWarning`) a name or comment it leaves out; the built-in names
  are read as `_xlnm.Print_Area` / `_xlnm.Print_Titles`; closing the name manager gives the keyboard back to the grid, and its list shows at most 200 names with a filter.
  Rounds 2 and 3: a name in a file that refers to a sheet the file does not have is reported under `xlsx.definedNames` as `approximated` (it is read, and written back, as `#REF!`); a formula that
  uses a name that can be more than one cell inside a call that takes one value (`=ROUND(Col,0)`) keeps the value the file saved, as a cached-only formula reported under
  `xlsx.formulas.cachedOnly`, instead of showing `#VALUE!` after a recalculation (`=SUM(Col)` stays calculated; the same formula with a literal range is unchanged, see the Sheets TODO).
  Round 4: a name defined with `OFFSET` (deterministic) is held to the saved value like any other name (`=ROUND(Dyn,0)`), only a name or formula with `RAND`, `RANDBETWEEN`, `NOW`, `TODAY` or `INDIRECT`
  is left live; past 2,000 such formulas in a file the rest are not compared with their saved value (they stay calculated, as before, and the count is reported under `xlsx.package.sizeLimit`).
- **Thick cell borders are no longer partly covered by neighbouring fills and grid lines (fix of S6, S6b).** The canvas painted each cell's fill and borders row by row and the grid lines after every cell, so the next cell's fill and the grid line covered the right half and the middle pixel of a 3 px border (and the bottom edge): only 1 px of it showed. A frame is now painted in passes: every background, the grid lines, merged backgrounds, content, then every border. Found by the painting-order assertions the recording-context tests of the canvas now make (the order of the calls; every pixel of a border visible). The wiring guard of `CanvasGrid` ignores comments and pins the arguments of `canvasLineFormats`, and the header sizes and visible-range margins come from `CanvasGrid`'s own constants (`widenedVisibleRange`, behaviour unchanged). Because every background is now painted before any content, text that does not fit its cell (a long unbreakable word, more lines than the cell is tall, a column narrower than an ellipsis, a row lower than a line, a comment marker larger than the cell) is clipped to the cell, and the merged regions in view are resolved once per frame instead of once per pass, with their bounds from one offset table per axis when many are in view (a sheet with thousands of merges no longer pays for the ones that are off screen, nor for a walk from the origin per merge). The covered-cell lookup holds only the cells a region can show, so a merge of a million rows no longer throws.
- **Shared read-only chart renderer, first part (X11a).** `@b32nio/spindle-shared/chart` holds the `ChartData` model, axis
  scale helpers and a deterministic, DOM-free SVG renderer for bar, column, line and pie charts (axes, gridlines, ticks,
  legend, title; all text escaped, only `#rrggbb` colours, `role="img"` with an `aria-label`). `@b32nio/spindle-io/chart`
  adds `parseChartXml`, which reads a DrawingML chart part from its cached values only, with the importer's safe XML
  parser and series/point caps, and says why a chart is not drawn (scatter, area, combo, 3-D, stacked, log or reversed value axis). Fixed value-axis bounds are honoured; the drawn point count is bounded (every n-th category above 2000 elements). Honours `c:dispBlanksAs` `span`/`zero` for lines (absent is drawn as gap) and the automatic single-series title. Known limitations: numeric (date) category caches show raw serials; bar and column axes always include zero (Excel's rule for them is undocumented). Nothing draws
  charts yet: slides and sheets still show the "kept, not editable" placeholder until the wiring parts land.
- **Slides: charts drawn read-only (X11b).** An imported chart (an opaque `chart` element) whose cached chart part is in the
  opaque store is drawn as an SVG in the stage, the filmstrip thumbnails and present mode, instead of the labelled
  placeholder, when the reader draws it (bar, column, line and single-series pie charts, from their cached values only; never
  the embedded workbook). Scatter, area, 3-D, combination, stacked and multi-series pie charts, a log or reversed value axis, an
  empty or oversized cache and a missing part keep the placeholder. The element is unchanged otherwise (select, move, resize,
  delete; "kept, not editable"), the chart parts are never rewritten and export re-emits them byte for byte. Parsing is lazy and
  cached per part hash. `slides-core` exports `opaqueChartDrawing`. The `pptx.charts` loss item stays `kept`; its effect text and
  `documentation/import-loss.md` now say charts are drawn read-only only where the cache is usable.
- **Slides: rich speaker notes editing and comment display polish (K8).** The notes pane is a rich text editor (bold,
  italic, underline, bulleted and numbered paragraphs, with Mod-B, Mod-I, Mod-U, Mod-Shift-7 (numbered) and
  Mod-Shift-8 (bulleted) and a small format bar that shows while the notes have focus), commits to `Slide.notes` as
  one undo step after a pause, on blur and on slide switch, follows engine undo and remote edits when not being typed
  in, and the presenter panel (`S`) draws the formatting. `Slide.notes` was already synced in the room as JSON, so no
  collaboration key is added and `COLLAB_SCHEMA_VERSION` stays at 10. Comments: a slide-level thread (the empty
  element id of an imported slide comment, which an export writes back as a slide comment) is attached to its slide,
  not "no longer attached", and `deck.isThreadOrphaned` follows that; the panel groups threads by slide, shows the
  author's initials as the file gave them, the time of each comment, `(edited)` and `Resolved`, lists replies oldest
  first, and a click on a slide-level thread opens its slide. An imported element comment whose shape is not on the
  slide also keeps the empty element id, so it now shows as a slide comment (as an export already wrote it) rather
  than under "No longer attached". `pptx.notes` keeps its count and `approximated` state (the notes master's styles
  still apply only where the notes state none); its text now says the formatting is editable in the notes pane and
  other formatting is kept, not editable.
- **Slides: PPTX round trip to zero on modelled constructs (KC-gap).** The 41 differences of the corpus round trip are down to 5: modern
  comments written as legacy (3) and macro actions dropped on purpose (2), accepted. EMF and WMF pictures are kept as opaque content (the image part
  in the opaque store, a placeholder in the editor) and written back as `p:pic` with the original part; a linked picture keeps its address inert (never
  fetched) and is written back as the same external relationship when its scheme is http, https, mailto or tel (any other is dropped and reported). The
  `images` fixture's linked picture now points at an `https://example.invalid` address instead of a `file:` path, which the link policy drops. `exportPptx` writes every slide master with its own layouts, theme part, name and ids instead of merging
  them into one (the "masters were merged" warning is gone); picture fills (shapes, table cells, slide backgrounds) are read with their image
  (`PptxFill.dataUrl`) and written back as `a:blipFill`, stretched or tiled, with transparency; custom geometry the reader cannot evaluate (guide
  formulas, too many paths) keeps its source `a:custGeom` (`PptxGeometry.xml`, rebuilt as DrawingML only) and is written back as it was. The
  round-trip harness now compares without `fonts` (derived from every typeface the package names, including paragraph-end run properties and master and theme
  parts the model does not carry) and without the content of slides that failed at import (written empty, reported). Kept pictures reuse the opaque element
  kind `ole` (`props.picture`: `emf`, `wmf` or `linked`): no slides-core field and no collab schema change.
- **Slides: local review pack and benchmark (K17).** Two opt-in scripts, outside CI and the jest runs: `npm run slides:review-pack` writes a
  side-by-side PNG per slide (Spindle in the demo beside LibreOffice via `soffice` and `pdftoppm`) for every non-edge file of the PPTX corpus,
  with a sign-off ledger, into the git-ignored `review-pack-output/`; `npm run slides:bench` imports and shows 100- and 200-slide decks
  (written by `fixtures/pptx/generators/build_bench.py`) and reports import time, peak memory, filmstrip time and the longest main-thread task.
  Launch-bar row L17 budget: for 100 slides, median import at most 1,500 ms, filmstrip at most 5,000 ms, peak memory at most 400 MiB, linear for
  larger decks. Measured on the build box: 100 slides 281 ms, 605 ms, 242 MiB; 200 slides 414 ms, 865 ms, 273 MiB. No library change.
- **Styles, defaults and column and row formats (S6).** A column's or a row's default format (`<col style>`, `<row s customFormat>`) is imported, shown (fill and borders of empty
  cells), written back, kept through insert and delete, and a cell typed there starts with it (the row's wins). A sheet's default column width and row height
  (`sheetFormatPr`) are imported and written when they are not the editor's. All thirteen border line styles are kept per side with their colour and drawn on the canvas (double
  as two lines, each dash pattern its own; `hair` and `slantDashDot` approximated and reported as `xlsx.styles.borderStyles`); pattern fills are drawn as a flat colour and
  written back as the pattern, gradient fills as their first stop; underline variants, strike next to underline, indent and shrink-to-fit are kept. The loss id
  `xlsx.styles.columnRowStyles` is removed; `patternFill`, `gradientFill`, `namedStyles` are `approximated`, new `xlsx.styles.borderStyles` and `.shrinkToFit`. The style pool is capped at 65,536 styles
  and formats per import (reported as `xlsx.package.sizeLimit`). The `maxStyles` import option (`importFromXlsx`, `importWorkbookFile`, the `maxStyles` prop of `WorkbookCanvas`) raises or lowers that cap (a fraction is cut down, a negative number is 0, NaN and Infinity leave the default). Styles read from and written to a file keep to the values ECMA-376 allows (the 19 pattern names, indent 0..250, font size 1..409, rgb colours, the 13 line styles): anything else is read as no fill or left out, so a saved file is never one Excel repairs. A default row height under one point is ignored (counted in the sheet's warning), and a row that has only a format is written without a height of its own. Collaboration schema version 3: the formats of columns and rows are flat keys of each sheet's `meta` map (`colFormat:<id>`, `rowFormat:<id>`); a version 2 client refuses a version 3 room. A column's or a row's format holds only a style id and a number format id, whatever a collaborator or a file writes into it (a typed cell takes only those two). A column's width and hidden state and a row's height and hidden state are kept past the last cell, as the formats are (they were dropped there); what lies past the editor's sheet (its first 100 columns and 1,000 rows, or more where it has cells) is counted in the import report once for each distinct size that no column or row within the sheet has (a size past the sheet that equals one within it is not counted).

- **Sheet and workbook properties (S7).** A sheet's state (`visible`, `hidden`, `veryHidden`), tab colour, zoom (10 to 400 percent), grid lines and right-to-left view, and the workbook's 1904 date
  system and calculation settings (`calcPr`: mode, iteration, precision, reference style, calculate on save and on load) are imported, kept in the model (`SheetConfig.visibility`,
  `tabColor`, `zoom`, `rtl`; `WorkbookImpl.date1904`, `calcSettings`) and written back. Hidden sheets have no tab (a very hidden one is never listed); the tab context menu has Hide and
  Unhide (it lists hidden sheets only), the tab colour is drawn on the tab, a zoom control sits at the end of the tab strip and the grid is scaled to the sheet's zoom (the canvas is drawn at the
  zoomed pixel ratio, so text stays sharp; the ratio is cut back only past 16 million canvas pixels or 16384 on a side, so a 2560 x 1250 area on a display with a device ratio of 2 keeps its ratio), and turned-off grid lines are not drawn. `WorkbookImpl.setSheetVisibility`, `getVisibleSheetIds`, `getHiddenSheetIds`, `setDate1904` and `setCalcSettings`
  are new; the last sheet with a tab cannot be hidden or deleted, an active sheet that is hidden falls to the next one with a tab, and a file that hides every worksheet shows the first (reported as
  `xlsx.hiddenSheets`). The 1904 system is faithful: the reader no longer moves 1904 serials by 1462 days, the engine's date functions (`DATE`, `YEAR`, `WEEKDAY`, `EDATE`, `EOMONTH`, `DATEDIF`,
  `NETWORKDAYS`, `WORKDAY` and their `.INTL` forms, `DATEVALUE`, `TODAY`, `NOW`, `TEXT`, `XNPV`, ...), the number formats, typed dates, the date picker and date autofill work in it (serial 0 is
  1904-01-01 and there is no 29 February 1900), and the file's serials are written back untouched. `EvaluationContext.dateSystem`, the `dateSystem` option of `formatNumber`, `parseDateString`, `excelDateToJS`
  and the autofill functions, and `CanvasRenderer.setPixelRatio` are new. Loss ids removed: `xlsx.sheet.tabColor`, `.zoom`, `.gridlines`, `.veryHidden`, `xlsx.workbook.date1904`; `xlsx.sheet.rtl` stays, now `approximated` (the view is kept and written back, the grid is not mirrored);
  `xlsx.hiddenSheets` is only reported when no worksheet would have a tab; `xlsx.workbook.calcSettings` is now `approximated` (stored and written back, not applied: no manual mode, no iterative calculation).
  `calcPr fullCalcOnLoad` is kept as the file said it, true and false (`setCalcSettings({ fullCalcOnLoad: true })` reads back true) and written exactly (`1` or `0`); when the model says nothing, the export asks for a calculation on open (`fullCalcOnLoad="1"`) only if the workbook holds a formula the engine could not compute (a cached-only one: the value in the file is the saved one) and the calculation is not manual (a manual workbook is never overridden); any other workbook is written as before, with none (exceljs's `calcId` only). One case is not kept on import: an explicit `fullCalcOnLoad="1"` in a workbook with such formulas that is not manual is what the export writes anyway, so it reads back without the setting (the first open and the re-open are the same model, and `workbook.xml` is byte-identical on re-export).
  Every property is validated against ECMA-376 on read and on write (zoom outside 10 to 400, a state outside the three words, a colour that does not resolve, `iterateCount` outside 1 to 32767,
  a negative or NaN `iterateDelta` are left out), and so are the values a collaborator writes. Collaboration schema version 4: the properties are flat keys of the existing sheet and workbook `meta` Y maps; a version 3
  client refuses a version 4 room. Behaviour change: a workbook with `date1904` now shows the file's serials as they are in the 1904 system (the dates are the same, the numbers differ by 1462 from what 0.4 showed).
  The date functions refuse a date outside the range with `#NUM!` as Excel does, in both systems (`EDATE(0,-1)` in the 1904 system was -31; `YEAR(-1)`, `WEEKDAY(-1)`, `WORKDAY`, `NETWORKDAYS`,
  `DATEDIF`, `DATE(10000,1,1)` and the like), and a text date the system has no serial for is `#VALUE!`; `HOUR`, `MINUTE` and `SECOND` of a negative serial are `#NUM!` too (they took the clock part of it before: `HOUR(-0.5)` was 12; Excel returns `#NUM!`), `TIME` cuts its arguments to whole numbers and refuses
  one above 32767, and `TIMEVALUE` ignores the date of a text that has one (the oracle in `date-range-oracle.test.ts` is from Microsoft's documentation, not measured in Excel); an ISO date (`t="d"`) of a 1904 workbook is read as a serial of that system. The tab strip and
  the tab and zoom menus work from the keyboard (arrows, Home, End, Enter, Space, Shift+F10 or the Context Menu key, Escape, Tab). Known limit: cells copied between two workbooks with different date
  systems keep their serial, not their date (`documentation/sheets/TODO.md`).
  Sheet names are unique without regard to case: the **+** button names the new sheet the first unused `SheetN` over every sheet (hidden ones too: with `Sheet2` hidden it made a second `Sheet2`),
  `addSheet` gives a taken name ` (2)`, ` (3)`, ... (as the importer does), `renameSheet` throws for a name another sheet has and the tab strip keeps the old name, and a load (a document, a file, or a collaborator that
  added or renamed a sheet to a taken name at the same time) gives the later sheet of the shared order the suffix. The names formulas and tabs use are a pure function of the typed names and the sheet order, recomputed after every add, rename, delete, undo and remote change (the shared document holds only the typed names, a repair is never written back), so a rename or a delete that frees a name gives it to the sheet that was suffixed for it on every peer, and the references to the suffixed name follow in the rewrite of the rename; every peer ends with the same names and values. `nextDefaultSheetName` is new.
  A formula that points at a cell nobody has written (`=B9`, `=Sheet2!B9`, `=SUM(B9:C12)`) or at a sheet that is added after it (`=Later!A1`) no longer shows `=#REF!` on the other collaborators and for everyone who joins later (the row and column ids the reference was given are now shared with the formula, and a reference to a sheet that was not there is recomputed on every pass, so it follows the target on every peer); a peer's sheet name or sheet field that is not the right type is read as empty or unset instead of making every client fail.
  Sheet names are compared as Excel does, by upper-casing (`ß` and `SS`, `σ` and `ς` are one name; `İ` and `i̇` are two; trailing spaces count), by the editor, the formula engine and the importer alike; a name the repair numbers is cut to leave room for ` (2)` within 31 characters. Adding a sheet no longer recomputes every name (20,000 `addSheet` calls of one name took 71 s, now 0.08 s). The XLSX export never fails for a name the model holds: it replaces `[ ] : * ? / \` by `_`, drops apostrophes at the ends, gives an empty name `Sheet` and `History` `History_`, cuts a name to 31 characters and numbers a repeat (in upper and lower case), reports each rename to `onWarning` and writes the formulas with the names the file has.

- **The nine remaining values-golden mismatches are gone (SA-gap).** (1) A circular reference met while a workbook is calculated on load (`recalculateOnLoad`, the
  values harness) is settled like one met by a full recalculation: the cells on the cycle take the circular value, 0 by default, instead of `#VALUE!`.
  (2) A formula an .xlsx file saved without the array mark is intersected, as Excel does, where it uses a multi-cell range as an operand of its own operators
  (`=A1:A3*2` in row 152 is `#VALUE!`, in row 2 it is `A2*2`); it is shown with the `@` Excel 365 shows and saved back as the bare range the file had (`A1:A3*2`, not `_xlfn.SINGLE(A1:A3)*2`, which Excel 2016 reads as `#NAME?`); an `@` before a call, a name or a spill reference, and in a dynamic array, still writes `_xlfn.SINGLE`. A range inside a call's arguments is still not intersected (`LEN(A1:A3)`, `IF(A1:A3>1,...)`, `SUM(A1:A3*2)` can return a value where Excel gives `#VALUE!`; documented and pinned as known divergences). A formula whose result is an error now keeps its reference text in step with row and column insert and delete (it stayed stale, and was exported so). (3) The
  `formulas-core` and `xlsxwriter-rich` fixtures were wrong, not the engine: the dynamic-array probes sat one under the other, so every spill was blocked
  by the next probe (Excel recalculating the file gives `#SPILL!` too), and a SORT spill carried xlsxwriter's placeholder 0. The generators now give each spill room,
  its true range and its results. Values golden: 195 of 204 matched before, 204 of 204 now (cached-only 21, unchanged).
- **References inside cached-only formulas follow inserted and deleted rows and columns (S4b).** A formula the engine cannot evaluate
  (`cachedOnly`) keeps no parsed form, so inserting or deleting rows or columns used to leave the cell references in its text where they were.
  They are now rewritten in the text, using the formula tokenizer, with the outcome of a normal formula's: `A1`, `$A$1`, `A1:B2`, `A:A`, `1:1`,
  `Sheet2!A1` and `'My Sheet'!A1` move with their cells, a reference into deleted rows or columns becomes
  `#REF!`, a range keeps the rows or columns of it that survive (and is `#REF!` only when all of them are deleted), a reference to another sheet only changes when that sheet is edited, and everything else in the text (whitespace, case, string
  literals, function names, structured references, fragments the grammar rejects) is kept byte for byte. 3D references, references to sheets
  that do not exist and external workbook references are left as they are, as for a normal formula. Undo restores the text, and with
  collaboration the shifted text is the cell's new value. The saved value stays, and the note's "does not recalculate when the cells it uses
  change" caveat stays. The wording everywhere now says: the saved value and the formula are kept; the formula's cell references follow row and column insert and delete (they do not follow anything else, and the value does not update when the cells it refers to change); the S4 phrases "written back unchanged" and "saved unchanged" for these cells are gone from the note, the loss effect, the docs and the goldens. New exports of `@b32nio/spindle-sheets-core`: `shiftFormulaRefs`, `shiftIndex`, `shiftSpan`, `shiftPair` and `StructuralEdit`. The
  `xlsx.formulas.cachedOnly` effect text and `documentation/import-loss.md` changed accordingly.
- **A range keeps its surviving rows and columns when part of it is deleted (fix, found in the S4b review).** Deleting the first or last row or
  column of a range, or a column or row that is a boundary of it, made the whole range `#REF!` (`=SUM(A2:A5)` without row 5), although deleting
  one in the middle shrank it: the engine disagreed with itself and with Excel. A range now keeps the rows and columns of it that survive
  (`A2:A5` without row 5 or without row 2 is `A2:A4`, `2:4` without row 2 is `2:3`, `B:D` without `B` is `B:C`) and is `#REF!` only when all of
  them are deleted; a single cell into deleted rows or columns is still `#REF!`. Inserting before the first row shifts a range, after its last
  row leaves it, inside it extends it. It applies to normal formulas (stable ids: the range boundary moves onto the nearest surviving row or
  column before the delete; undo restores it) and to the text of cached-only formulas alike. Sheet names in references are case-insensitive
  (`sheet2!A1` points at `Sheet2` and follows its rename and edits). A workbook saved with such a `#REF!` keeps it; only new deletes change.
- **Slides: deck <-> PPTX (K15a).** New additive exports from `@b32nio/spindle-slides-core`: `importFromPptx(bytes, deck, options?)`
  (replaces the deck with the file: slide size, theme, layouts with their text levels, shapes, text with marks and paragraph
  attributes, pictures, tables, connectors glued to their shapes, groups, notes, comments, and charts, diagrams, objects and media
  kept byte for byte), `exportToPptx(deck, options?)` and `inspectPptx(bytes, { detail? })` (the loss report, with the "kept, not
  editable" group). `@b32nio/spindle-io/pptx` loads on first use, like the sheets and docs cores, and `@b32nio/spindle-io` becomes a
  dependency of `slides-core` (a workspace package, as in sheets and docs). `@b32nio/spindle-shared/export/io-loader` gains
  `loadIoPptx`. Type sizes and spacing in points become px at 4/3 (18 pt is 24 px) and back. Slide-level comments are kept as threads
  with no element (listed as "no longer attached", written back as slide comments). No model fields were added, so the slides
  collaboration schema version stays at 10. The Open and Download buttons follow in K15b.
- **Slides: Open and Download .pptx in the toolbar (K15b).** `SlidesEditor` gets the same host contract as the docs and sheets editors: `fileActions` (opt-in, default off, so the default toolbar is unchanged) shows Open (a `.pptx` file picker) and Download (`Microsoft PowerPoint (.pptx)`) in the toolbar, with `importConfirmation` (`'dialog'` default, `'never'` or a host function), `fileName`, `onFileOpened({ fileName, warnings, loss })`, `onFileError(error, 'open' | 'download')` and `onExportWarning(warnings)`. A file whose import loses or only keeps something is confirmed first by the import dialog, which now has its "Kept, not editable (saved back unchanged)" group filled by charts, diagrams, objects, media, transitions and animations. New exports of `@b32nio/spindle-slides-react`: `exportDeckFile`, `importDeckFile`, `inspectDeckFile`, `openDeckFile`, `downloadDeckFile`, `SLIDES_EXPORT_FORMATS`, `SLIDES_IMPORT_ACCEPT`, `FileActions` and the types `SlidesExportFormat`, `ImportConfirmation`. The website demo has the buttons. The slides demo shows them by default, like the docs and sheets demos. E2E `SL-FIO-01` to `SL-FIO-06` replace the `SL-GAP-01` gap row.
- **Sheets collaboration gate.** Sheets rooms now record `meta.schemaVersion` (missing key = 1; no migration), and
  `attachCollab` refuses a room written by a newer client with a `CollabSchemaVersionError` instead of editing it.
  New additive exports from `@b32nio/spindle-sheets-core`: `getCollabBlockers(workbook)` (empty for now) and
  `CollabBlockedError`; the `/collab` subpath also exports `COLLAB_SCHEMA_VERSION`, `CollabSchemaVersionError`,
  `readSchemaVersion` and `assertSchemaVersion`.
- **Opaque part store and loss state (X5).** New additive subpath `@b32nio/spindle-shared/opaque`: a
  content-addressed, size-capped store for package parts kept byte for byte (`createOpaqueStore`, `hashBytes`
  (SHA-256 via SubtleCrypto), `OpaquePart`, `OpaqueRef`, defaults 25 MiB per part and 200 MiB per store), a
  Yjs-free helper for a per-document `Y.Map<hash, Uint8Array>` (`writeOpaqueParts`, `readOpaqueParts`, which
  re-hashes every entry from a peer) and loss-item builders (`keptLossItem`, `droppedLossItem`). A part over a cap
  is refused and reported as a `lost: too large` item, never dropped silently. `ImportLossItem` gains an optional
  `state: 'lost' | 'approximated' | 'kept'` (absent = lost; new `ImportLossState` type and `groupImportLoss`),
  and `ImportConfirmDialog` lists "Kept, not editable" apart from "Will be lost" when any item has a state. A
  report without states renders exactly as before. No importer emits `state` yet.
- **Own XLSX package reader, foundation (S2a).** New internal reader layer in `packages/io/src/xlsx/read/` on `jszip` +
  `fast-xml-parser` through the safe-import modules: package open, `[Content_Types]`, relationships (absolute and
  relative targets, backslash and percent-encoded forms, case-insensitive types), `workbook.xml` (sheets with state,
  `definedNames`, `calcPr`, `date1904`), shared strings (rich runs kept), styles (fonts, pattern and gradient fills,
  borders with colours, `numFmts`, `cellXfs`, `cellStyleXfs`, `dxfs`) with theme, indexed and tint colours resolved, and
  comment parts located. Additive types in `@b32nio/spindle-shared/export/xlsx` (`XlsxWorkbookInfo`, `XlsxStyles`, ...) and
  optional `workbook`, `styles`, `sharedStrings` and `theme` fields on `SpreadsheetImportResult`; nothing populates them yet. Not wired into
  `importXlsx` (the `exceljs` path is unchanged and import output is identical); the sheet reader and the switch are S2b.
- **XLSX import uses the own reader (S2b).** `importXlsx` now reads a workbook with the own package reader (`jszip` and its own
  forward-only XML scanner, `sax.ts`, for the workbook-level parts, `sheetData` and the small sheet elements; `fast-xml-parser` is left to
  the loss detector; no new dependency) instead of `exceljs`; export is unchanged (still `exceljs`). New sheet reader:
  `sheetData` read as forward-only events with no tree (the part's text is still held as one string; shared formulas
  expanded, array formulas kept with their range, inline and shared strings, ISO dates), `sheetPr`, `dimension`, `sheetViews`, `sheetFormatPr`, `cols` (with default styles), row
  attributes, `mergeCells`, `hyperlinks` and `extLst` (raw). Theme, indexed and tinted colours now reach cell styles as
  `#rrggbb` (plain black text is left to the editor), so the loss id `xlsx.styles.themeColors` is removed. Workbooks
  from openpyxl with an image, a chart or a comment now import (they made the old reader throw), as do files with a
  shared-string or format index past the table, a damaged worksheet part (read as far as the damage, with a warning) and
  sheets whose names clash (later ones are renamed `Name (2)` with a warning). A shared formula the old reader read as a
  plain value now has its formula, and a saved result of 0 or FALSE is kept. A binary `.xlsb` is refused with a message
  that says to save as `.xlsx`. Additive fields on the result: `workbook`, `styles`, `sharedStrings`, `theme`,
  per-sheet `details` and per-cell `styleIndex`, `sharedString` and `formulaInfo`. Limits against hostile files (what each
  costs is in `documentation/import-loss.md`): a formula over 8192 characters is dropped and shared formulas stop expanding
  past `ImportLimits.maxSheetFormulaChars` (32 Mi per sheet) and `maxFormulaChars` (64 Mi for the whole workbook; the cells
  keep their value, one warning), a workbook is cut off past `maxTotalCells` (5,000,000) and `maxSheets` (1,000, with the
  `<sheet>` entries read capped at four times that), a worksheet part is read once, `<col>` ranges are applied in one sweep
  and capped, merges and hyperlinks are read as events and applied in one sweep (thousands of huge ranges stay fast), at
  most 1,048,576 merges and 65,530 hyperlinks per sheet and `maxRanges` (1,048,576) over the workbook, the per-item
  warnings (a link without its relationship, a repeated sheet) are given for the first twenty and then counted, and the
  small elements cut out of a sheet part are read up to a size (64 KiB each, 8 MiB for the raw `extLst`). The workbook-level
  parts are bounded by what they keep: shared strings, relationships and content types are read as events, and the styles,
  theme and workbook are element trees under a budget (`maxPartElements`, 1,000,000 elements: a part over it is not read, with
  one warning); rows with settings are bounded by `maxRows` (2,097,152); entity-dense text is decoded in windows; a sheet name
  is cut at 255 characters and warnings quote the file's text at 64. A cell or row
  without an address follows the previous one; only a position past the sheet's last row or column is clamped, with a
  warning. A number text over 64 characters is not a number, and the 1900 date quirk (serial 60) is honoured for `t="d"`
  dates. Number format codes a file defines lose the backslash only before a character Excel shows without quotes
  (a LibreOffice `\$#,##0.00` is `$#,##0.00` in the editor); an escape that keeps a letter, digit or `. , @ * _ % # ? " \`
  literal stays (`0\ \d`, `0.0\"`), as does the one that keeps `/` from being a fraction or an AM/PM token (`0\/0`,
  `AM\/PM`) and `+`/`-` from being an exponent sign (`0.00E\+00`); nothing in quotes is touched, an escaped letter is no date
  token, and a date format is recognised in either case (`DD`, `YYYY`). The `exceljs`
  reader dropped every escape; the differential names each code where the two now differ. Numbers are plain decimals only (no
  `Infinity` or hex), `t="d"` dates are validated, `_xHHHH_` escapes are decoded in inline and formula strings, `<f/>`
  without text is no formula, shared-formula names may use letters of any script, `frozenSplit` panes freeze, and
  `activeSheetIndex` follows the sheets that were read. The `exceljs` reader stays in the tree,
  unused, until S14; `reader-differential.test.ts` runs both over the corpus and over generated workbooks. S2 is
  complete with this entry. Review round 5: what a limit cuts is also a loss item (`xlsx.package.sizeLimit`, in `SpreadsheetImportResult.limitLoss`
  and appended by `importFromXlsx` to the `loss` it returns: cells past `maxTotalCells`, sheets, rows, ranges, columns, extension lists,
  formulas, parts and defined names past `maxPartElements`, relationships; each names the option that raises it); new `ImportLimits`
  `maxColumns`, `maxExtensionChars`, `maxRelationships` and `maxScannedElements` (package-wide budgets for `<col>`, `extLst` text,
  relationship entries read and cell, row and column elements scanned); only the relationships the reader uses are kept; defined names are read
  as a list under `maxPartElements` instead of refusing the workbook (a workbook over the element budget says it has too many
  elements); a number format code over 255 characters is kept as written and never scanned (it was rescanned for every cell
  format); every string the result keeps is a copy of its own, so a short `dimension` no longer keeps a 100 MB sheet part alive; the
  workbook part is read once; the cells-over-limit warning names the limit and the `limits` option; a sheet after the cell budget is
  spent is kept if it is empty. The hostile-shape tests run in a child process with a limited heap (skipped below 6 GB or with
  `XLSX_SKIP_HOSTILE`) instead of reading the test process's heap. Review round 6: an element with more than 1,024 attributes
  (`MAX_ATTRIBUTES` in `sax.ts`; Excel writes fewer than 30) is damage like any other (a sheet is read as far as it, a workbook-level part
  skipped with a warning, the workbook part refused as corrupt) where nine million attributes made the engine stop answering; sheets-core
  `importFromXlsx` applies the merges of a sheet in one pass (`WorkbookImpl.mergeCellsBulk` / `SheetImpl.mergeCellsBulk`, the same regions
  and cleared cells as `mergeCells` one by one, one notification, and no undo step per merge: opening a file leaves nothing to undo), 20,000
  merges in under a second where one by one took 51 s and 200,000 in a few seconds; merges that overlap (Excel writes none) are resolved as one by one
  would resolve them, however many (100,000 blocks and one overlap lose only the two it overlaps), also over regions that already overlap each other;
  the loss detector
  finds the relationship of each hyperlink by id instead of by a search (120,000 external links took 45 s); the React editor can raise the
  limits: `importWorkbookFile(workbook, file, { limits })` and the `importLimits` prop of `WorkbookCanvas`.
  Known limitation: the reader is bounded, but loading a result with very many formulas into the editor's model is not (20,000 array formulas over
  blocks took 110 s, 1,000,000 formulas 82 s and 2.1 GB, 1,000 chained sheets 33 s; the reader 0.1 to 0.2 s of each, and a table of two million shared
  strings peaked at 2.8 GB): hosts should lower `maxTotalCells` and/or import in a worker; follow-up in `documentation/sheets/TODO.md`.
- **DOCX reader adopts the safe-import limits (X8).** `importDocx(bytes, { limits })` opens the package through
  the shared `openSafeZip` (entry, size and compression-ratio limits, unsafe part names, encrypted, legacy and
  other-office files recognised) and throws only an `ImportError` (`@b32nio/spindle-io`, also exported from
  `/docx`); `detectDocxLoss` takes the same `limits` and no longer inflates a package over them. The XML parser is
  the shared one (depth cap, DOCTYPE removed, so declared and external entities never expand; the five predefined
  entities are decoded as before). A `.docx` without `[Content_Types].xml` is now refused as `not-a-package`. All
  DOCX goldens are unchanged; two new edge fixtures (`edge-zip-bomb`, `edge-entity-bomb`) cover the bomb and the
  entity expansion. Known gap: docs-core `importFromDocx` does not forward `limits` yet (follow-up).
- **DOCX fidelity harness re-pointed to the shared core.** `scripts/docx-fidelity/` now keeps only the DOCX adapter
  and imports the generic runner, snapshot, manifest, matrix, diff and report modules from `scripts/fidelity-core/`;
  the duplicated copies are deleted. The DOCX goldens and README coverage matrix are byte-identical. The markdown
  report lists the block counts as part of one line ("1 sections, 1 heading, 10 paragraph, 589 textChars") and a
  per-file run is limited to 60 seconds (`--timeout`). No library or runtime behaviour changes.
- **Slides fills (K1).** `Fill` gains `gradient` (linear, radial and path gradients, stops with per-stop alpha),
  `picture` (stretch or tile, alpha, data URLs only; any other source paints nothing) and `pattern` (kept in the
  model, painted as the solid blend of its two colours) on shapes, text boxes, table cells and slide backgrounds
  (layout backgrounds are carried the same way). They are stored in the existing element and slide JSON, so
  collaboration carries them with no Y change. New slides-core exports: `GradientFill`, `GradientStop`, `PictureFill`,
  `PatternFill`, `colorChannels`, `fillToPaint`, `fillToCss`, `paintToCss`, `linearGradientVector`,
  `cssGradientAngle`, `patternBlend`, `patternCoverage`, `isSafePictureSrc`, `GRADIENT_PRESETS`. The shape,
  table-cell and slide-background controls get gradient presets and an image fill. **Compile-time note:** widening
  `Fill` can break a host's exhaustive `switch (fill.kind)`; `resolveFill` now returns the first stop for a gradient,
  the blend for a pattern and `null` for a picture.
- **Slides image crop (K2).** `ImageElement` gains `crop { l, t, r, b }`: the percent (0 to 100) of the source trimmed
  from each edge, kept in the element JSON so collaboration carries it with no Y change. A cropped picture is clipped
  by the element box, and `fit` (stretch, fit, crop to fill) applies to the cropped region; an omitted or all-zero crop
  renders exactly as before. An axis can never be cropped to less than 1 percent. The image format bar gets a "Crop
  image" popover with four percent fields and a reset. New slides-core exports: `ImageCrop`, `normalizeCrop`,
  `isCropped`, `setCropEdge`, `cropLayout`, `NO_CROP`, `MIN_CROP_VISIBLE`, `CropLayout`, `PctRect`. Additive.
- **Slides text body fidelity, part 1 (K3a).** `BodyStyle` gains `insets` (px per side; `padding` still works and
  `insets` wins), `anchorCtr` (centre the text block), `autofit { mode: none | shrink | resize, fontScale, lnSpcReduction }`,
  `vert: horz | vert | eaVert` and `columns { count, gap }`, all in the element JSON so collaboration carries them with no
  Y change. A `shrink` body applies the **stored** scales (as PowerPoint's `normAutofit` does) and recomputes them only
  when the user edits the text (a 2.5 percent step search against the live layout); a `resize` body grows or shrinks its
  height to the text on commit; a body that declares autofit is no longer clipped (an unset body keeps clipping, so
  existing decks render as before). Text and shape bodies render all of it, and the live editor lays text out the same
  way. New "Text box options" toolbar control (popover, or a row and modal in the overflow menu). New slides-core
  exports: `Autofit`, `BodyInsets`, `TextVert`, `resolveInsets`, `insetsToCss`, `autofitMode`, `autofitScales`,
  `isScaled`, `hasAutofit`, `textVert`, `writingModeCss`, `resolveColumns`, `fitShrinkScale`, `lineReductionFor`,
  `mergeBodyStyle`. The editor schema's font sizes and line heights are now `calc(... * var(--spindle-fs / --spindle-ls))`
  expressions (same computed values at scale 1). Additive; paragraph, run and field attributes follow in K3b and K3c.
- **Slides paragraph fidelity, part 2 (K3b).** Paragraphs gain `bullet { kind: none | char | auto, char, startAt, scheme,
  color, sizePct }` (overrides `listType`; schemes arabic, alpha and roman in both cases), `lineHeightPx` (exact line
  height; `lineHeight` stays the multiple), `spaceBeforePct` / `spaceAfterPct` (percent of the text size; `spaceBefore` /
  `spaceAfter` stay px), `marginLeft` and `firstLineIndent` (px; a negative first-line indent hangs the marker) and
  `tabStops` (stored and synced, laid out with default tabs). Editor and static render share one resolver, so edit mode
  and idle mode agree; untrusted values are coerced or allowlisted before they reach CSS, and the bullet glyph is only
  ever an attribute. The "Text box options" panel gets a "Paragraph options" section (bullet, numbering, size, colour,
  line height, spacing, margins). **Collaboration:** the new attributes ride on the paragraph elements of the rich-text
  Y fragment, so slides `COLLAB_SCHEMA_VERSION` is now 2 and an older client refuses a room written by this one
  (`CollabSchemaVersionError`) instead of dropping them. New slides-core exports: `Bullet`, `BulletKind`, `BulletScheme`,
  `TabStop`, `LevelStyles`, `resolveParagraph`, `flattenLevelStyles`, `formatOrdinal`, `normalizeTabStops`,
  `safeBulletChar`, `INDENT_PX`, `DEFAULT_BULLET_CHAR`, `SCHEME_COUNTER_STYLE`. Additive.
- **Slides run marks and fields (K3c).** Text runs gain four marks: `baseline` (percent raised or lowered, drawn as a
  smaller shifted run that does not change the line height), `caps` (`all` or `small`), `charSpacing` (px) and `lang`
  (a BCP 47 tag). A new inline node `field` (slide number, date and time in three layouts, footer text) holds its last
  shown text, which carries the run's formatting; the renderer shows the live slide number (the slide's place in the
  deck, also in the filmstrip and present mode) or the current date. The "Text box options" panel gets a "Run options"
  section (baseline, capitals, character spacing, language, insert field while editing). Every value is coerced,
  clamped or allowlisted before it reaches CSS or the DOM. **Collaboration:** the marks and the field node ride on the
  rich-text Y fragment, so slides `COLLAB_SCHEMA_VERSION` is now 3 and an older client refuses the room
  (`CollabSchemaVersionError`). New slides-core exports: `RichTextText`, `RichTextField`, `FieldKind`, `FieldAttrs`,
  `DateFieldFormat`, `FieldContext`, `ResolvedRun`, `CapsKind`, `inlineText`, `resolveRun`, `runCss`, `baselineCss`,
  `resolveFieldText`, `initialFieldText`, `fieldMarks`, `safeLang`, `safeFieldKind`, `BASELINE_SCALE`,
  `SLIDENUM_PLACEHOLDER`. `RichTextInline` is now the union `RichTextText | RichTextField` (hosts that read
  `inline.text` should narrow on `type`). Additive otherwise.
- **Slides layouts, slide size and hidden slides (K4).** `LayoutData` gains `elements` (static, non-placeholder content
  from the layout and its master: logos, rules, footers, drawn under the slide's own elements and never selectable),
  `textStyles` (per placeholder type, per paragraph level 0 to 8, with level-to-level inheritance via
  `resolveLevelStyle`; level 0 is baked into a placeholder when a slide is created from the layout) and `masterName`.
  `Slide.hidden` (PPTX `show="0"`): a hidden slide stays in the deck, is dimmed with a badge in the filmstrip (right-click
  menu: Hide slide / Show slide) and is skipped by present mode (`PresentMode` takes `includeHidden`). The "Theme"
  popover (and its overflow modal) gains a **Slide size** section: presets 16:9, 16:10, 4:3, A4 landscape and portrait,
  portrait 9:16, plus custom width and height; `DeckImpl.setSlideSize(size, { scaleContent: true })` scales every
  element, line end point and layout per axis (one undo step) so content keeps its relative position. Importers still
  flatten master to layout to slide inheritance into effective values (decision SD6); there is no master editor.
  **Collaboration:** `meta.layouts` (one LWW JSON blob, so two users editing layouts at once keep one edit) now carries the
  new fields and slide maps carry `hidden`, so slides `COLLAB_SCHEMA_VERSION` is now 4 and an older client refuses the
  room. New slides-core exports: `LevelTextStyle`, `LayoutTextStyles`, `resolveLevelStyle`, `SLIDE_SIZE_PRESETS`,
  `SlideSizePreset`, `SlideSizePresetId`, `detectSlideSizePreset`, `clampSlideSize`, `scaleElementPatch`, `scaleLayout`,
  `MIN_SLIDE_SIDE`, `MAX_SLIDE_SIDE`. Additive.
- **Slides collaboration gate.** Slides rooms now record `meta.schemaVersion` (missing key = 1; no migration), and
  `attachCollab` refuses a room written by a newer client with a `CollabSchemaVersionError` instead of editing it.
  New additive exports from `@b32nio/spindle-slides-core`: `getCollabBlockers(deck)` (empty for now) and
  `CollabBlockedError`; the `/collab` subpath also exports `COLLAB_SCHEMA_VERSION`, `CollabSchemaVersionError`,
  `readSchemaVersion` and `assertSchemaVersion`.
- **XLSX fidelity corpus, first part (`fixtures/xlsx/`).** 26 committed files: eight hand-authored construct
  workbooks (cell types, 1900 and 1904 dates, basic styles, layout, sheet properties, names, conditional
  formatting, data validation), the 159-formula, 33-code number-format and 23-form formula-syntax probe
  workbooks, producer-variety files from openpyxl, xlsxwriter and LibreOffice (including three valid openpyxl
  files that make the importer throw), ten edge files (truncated zip, no workbook, broken relationships, XML
  entities, malformed XML, encrypted and legacy `.xls` OLE stubs, duplicate sheet names, indexes out of range,
  empty workbook) and three never-committed run-time generators (zip bomb, huge dimension, 100,000 x 10 rows).
  A manifest records the producer, licence and claimed constructs of each file; `scripts/xlsx-fidelity/`
  holds the construct probes and manifest checks; the Jest suite in `packages/sheets-core/src/fidelity/`
  verifies every claim against the package XML. No importer or runtime behaviour changes; goldens come with
  the XLSX runner.
- **XLSX fidelity corpus, second part.** 17 more files complete the planned construct list: theme colours, named
  styles, gradient and pattern fills and all 13 border styles; 60 number formats; modern formulas (`_xlfn`,
  LET and LAMBDA, dynamic and legacy arrays, shared formulas); references (whole row and column, 3D, circular,
  external link); comments (notes and threads); links (including a `javascript:` target); images (PNG, JPEG, GIF,
  SVG with fallback, EMF, three anchor kinds, crop); charts (bar, line, pie, scatter, combo); tables; filters and
  sort; a pivot table with a slicer; sparklines; x14 conditional formatting; sheet and workbook protection with
  password hashes; print setup; rich-text cells; and an `.xlsm` with an inert dummy macro part. The construct
  registry grows from 85 to 128 probes.
- **Generic fidelity core and the XLSX runner.** `scripts/fidelity-core/` holds the format-neutral modules (CLI
  arguments and runner, snapshot compare with orphan detection, structured diff with a cap, report model with
  markdown and JSON and a launch-bar scoreboard, manifest schema, claims, coverage matrix); the DOCX harness is
  untouched. `npm run sheets:xlsx-fidelity[:update]` and `npm run fidelity` (DOCX, then XLSX) run the 43 committed
  files against the built sheets-core and record five goldens each in `fixtures/xlsx/goldens/`: `model`, `loss`,
  `roundtrip`, `ledger` (every package part as mapped, opaque, dropped or unaccounted) and `values` (engine
  recalculation against the file's cached values). The goldens record today's behaviour, including the ten files
  whose import throws. CI gains an "XLSX fidelity corpus" step in the `packages` job (job summary plus a
  `xlsx-fidelity-report-node<version>` artifact). The cached values of `formulas-core.xlsx` are now the
  LibreOffice-computed results instead of zeros. No importer, exporter or runtime behaviour changes.
- **XLSX loss detector, round 2 (XML-based, `full` detail).** `detectXlsxLoss(bytes, options)`
  (`@b32nio/spindle-io/xlsx`) and `inspectXlsx(bytes, options)` (`@b32nio/spindle-sheets-core`) now parse the
  package XML instead of matching text and file names. `options.detail` is `'summary'` (default, the import
  dialog) or `'full'` (the fidelity harness); `options.knownFunctions` and `options.isNumberFormatExact` are
  optional (additive `DetectXlsxLossOptions` in `@b32nio/spindle-shared/export/xlsx`), and `inspectXlsx` passes the
  formula catalog and the number-format mapping. The summary report gains three ids: `xlsx.formulas.unsupported`
  (functions the editor does not have, `_xlfn.`/`_xlws.` removed before matching), `xlsx.formulas.structuredRefs`
  and `xlsx.numberFormats.approximated`, so the confirmation dialog now also appears for files with those. The
  full report adds 46 ids (formulas, styles, sheet, print, conditional formatting, validation, comments, links,
  objects, workbook and package: see `documentation/import-loss.md`), including `xlsx.package.encrypted` and
  `xlsx.package.legacyBinary` for OLE containers. Counts now count objects, not parts (a chart is one chart; a
  picture is one picture; a sheet with notes and threaded comments is one sheet), so some existing counts change
  (`xlsx.images`, `xlsx.outline`, `xlsx.comments`) and `xlsx.richText` finds rich strings whose first run is plain.
  Effect texts start with `lost:`, `approximated:` or `kept:`. The detector never expands XML entities, skips parts
  over a size limit (reported as `xlsx.package.sizeLimit`) and never throws. The XLSX fidelity loss goldens and the
  package-ledger rules are regenerated.
- **PPTX fidelity corpus, first part (`fixtures/pptx/`).** 22 committed files made by a stdlib `zipfile`
  PresentationML builder (fixed timestamps, normalised core properties, no third-party content): basic and rich text
  (levels, bullets, numbering, links, spacing, tab stops, columns, vertical text, `normAutofit` with `fontScale`),
  two masters with every placeholder type, themes with colour maps, font schemes and effect styles, all 187
  `ST_ShapeType` presets (generated from the list), custom geometry, fills (gradient, pattern, picture, alpha),
  lines (dashes, arrowheads, caps, joins, compound), effects (shadow, glow, reflection, soft edge, blur, 3-D), five
  slide sizes, and nine edge files (truncated zip, no `presentation.xml`, missing slide part, relationships to missing
  parts, malformed slide XML, 60 nested groups, relationship cycles, encrypted and legacy `.ppt` OLE stubs); a
  1000-slide deck is generated at run time and never committed. A manifest records producer, licence and claimed
  constructs; `scripts/pptx-fidelity/` holds the 83-construct registry and its probes on the generic
  `scripts/fidelity-core` modules; the Jest suite in `packages/slides-core/src/fidelity/` verifies every claim
  against the package XML, the structure of each deck and the byte-for-byte rebuild of the generated files
  (`npm run test:fidelity:coverage -w @b32nio/spindle-slides-core` reports coverage of the scripts). No importer or
  runtime behaviour changes; there is no PPTX importer yet, so goldens come with the PPTX loss detector and runner.
- **PPTX fidelity corpus, second part.** 17 more files complete the planned construct list: images (PNG, JPEG,
  GIF, SVG with a PNG fallback, EMF, WMF, crops, flips, recolouring, a linked picture), audio and video stubs, tables
  (merges, banding, borders, a custom table style), groups and connectors (nested, scaled, attached through
  connection sites), charts with embedded workbooks, SmartArt, transitions and animations (including the PowerPoint
  2010 forms and builds), notes, comments (legacy and modern with a reply), hidden slides, sections and custom shows,
  right-to-left and CJK text, WordArt, ink, an OLE object, an equation and action hyperlinks, a python-pptx deck and
  its LibreOffice conversion (tool and version recorded, normalised so that they rebuild byte for byte), a
  kitchen-sink deck and an `.pptm` with an inert placeholder macro part. The construct registry grows from 83 to
  148 probes.
- **PPTX loss detector and fidelity runner (`@b32nio/spindle-io/pptx`, `scripts/pptx-fidelity`).** New subpath
  `@b32nio/spindle-io/pptx` (also re-exported from the package root) with `detectPptxLoss(bytes, { detail })`: an
  XML-based, never-throwing scan of a `.pptx` with the same safety measures as the XLSX detector (no entity
  expansion, DOCTYPE cut out, nesting capped, per-part and total limits counted on the bytes that actually inflate,
  a limit on package entries) that returns 16 summary ids (`pptx.charts`, `smartArt`, `media`, `embeddedObjects`,
  `transitions`, `animations`, `comments`, `macros`, `hiddenSlides`, `notes`, `fonts.unavailable`,
  `shapes.unsupportedGeometry`, `images.unsupportedFormat`, `encrypted`, `legacyBinary`, `sizeLimit`) and 43 finer
  ones at `detail: 'full'` (masters, theme, text, shapes, images, tables, sections, zoom, ink, equations,
  signatures, links, actions, unaccounted parts; see `documentation/import-loss.md`). Counts are of objects, not
  parts. **There is no PPTX importer yet**: every effect says `lost: not imported` and that no `.pptx` can be opened
  today. `@b32nio/spindle-shared` gains the `'pptx'` member of `ImportLossFormat` (additive at runtime; a host with an
  exhaustive `switch` over it needs a new case) and a `./export/pptx` subpath with the `DetectPptxLossOptions`
  type. `npm run slides:pptx-fidelity[:update]` runs the 39 committed decks against the built package and records
  four goldens each in `fixtures/pptx/goldens/` (`model` and `roundtrip` record `importError: "no importer"` and a
  skipped round trip until the importer lands; `loss` and `ledger` are real, today 1,113 of 1,156 parts
  unaccounted because nothing is mapped), `npm run fidelity` now runs DOCX, XLSX and PPTX, and CI gains a "PPTX
  fidelity corpus" step in the `packages` job (job summary plus a `pptx-fidelity-report-node<version>` artifact).
  The Jest suite in `packages/slides-core/src/fidelity/` also checks the detector against the manifest claims. No
  runtime behaviour of any editor changes.
- **Formula engine: whole-column and whole-row references, `%`, array constants, 3D references, range operators
  over computed references, union, intersection, `@`, `#` and `#NULL!` (`@b32nio/spindle-sheets-core`).** The
  formula parser is now a tokenizer plus a precedence-climbing parser (`formula-parser/tokenizer.ts`,
  `syntax.ts`) with Excel's operator order, replacing the text-splitting one. New forms: `A:A`, `A:C`, `1:1`, `1:3`
  (stored unbounded in the AST, bounded to the sheet's used range when evaluated so that `A:A*B:B` lines up and a
  span of over 1,024 columns or rows is trimmed too, one dependency rectangle instead of a
  cell per row, so `SUM(A:A)` over a million rows takes about two seconds and an edit recomputes only the formulas
  of that column), postfix `%` (`50%`, `A1+50%`, `10%^2`), array constants (`{1,2;3,4}`, `,` across and `;` down, a
  ragged array is a parse error), 3D references (`Sheet1:Sheet3!A1`, `!A1:B2`, `!A:A`; sheet order from the workbook;
  valid as a function argument), ranges ending in a computed reference (`A1:INDEX(A1:A5,3)`, `OFFSET`, `INDIRECT`,
  `INDEX(..):INDEX(..)`; `INDEX` is now a reference function and `ROW`, `COLUMN`, `ROWS`, `COLUMNS`, `ISREF`, `CELL`
  accept all of these), union `(A1:A2,C1)`, intersection (a space), `@` implicit intersection, the spill operator
  `A1#` and the `#NULL!` error literal (all error literals are now literals). The sheet-edit rules are documented in
  `documentation/sheets/core/formulas.md`: insert/delete rows never touch a whole-column reference, a whole-row
  reference follows its row and is `#REF!` once the row is deleted, a 3D reference is positional, follows renames
  and the sheet order, and shrinks inward when an end sheet is deleted. A formula that does not parse now shows
  `#ERROR! <what and where>` (and stops being the previous formula) instead of being read as text (a chain deeper than 500 levels is `#ERROR! Formula is too complex`); an imported
  formula the engine cannot parse keeps its saved value and text through recalculation and export never writes an
  error message as a result; unquoted sheet names of words or digits (`Q1 Data!A1`, `2024!A1`) are still read and
  printed quoted; array-constant errors are tagged (`{#N/A}` is not `{"#N/A"}`); a bare name is
  `#NAME?` but keeps its text; a deleted reference prints as `#REF!` and parses back. `MAX`, `MIN`, `SUBTOTAL(4|5)`
  and every range function no longer overflow the stack on a column of hundreds of thousands of values. Public
  types are widened, additively: `ParsedFormulaNode.type`/`StableFormulaNode.type` gain `error`, `array`,
  `percent`, `implicit`, `spillref`, `ref3d` (new `FormulaNodeType`), `RangeReference`/`StableRangeRef` gain
  `whole`, `RangeDependency` gains `axis`, `StableFormulaNode`/`ParsedFormulaNode` gain `sheetEnd`,
  `EvaluationContext` gains the optional `getSheetNames` and `getSpillRegion`, and `MAX_SHEET_ROWS`,
  `MAX_SHEET_COLS`, `WHOLE_AXIS_ID`, `WorkbookImpl.getSheetNames()` are exported. The XLSX loss id
  `xlsx.formulas.wholeColumn` is gone (the engine now calculates these), the 23-form formula-syntax probe goes from
  11 to 20 matching values, and the XLSX `values` goldens from 134 to 147 of 214 engine-evaluated values matching (the harness now counts
  the 11 formulas the engine cannot parse, which keep the file's value, separately as `passthrough`); the 4 left in that probe
  are the `_xlfn.` prefixed forms (`SINGLE`, `ANCHORARRAY`, `SEQUENCE`) that wait for the prefix mapping.
- **Excel number-format engine and `TEXT()` date codes (S3, engine part).** New module
  `packages/sheets-core/src/number-format/` implements the ECMA-376 format-code grammar: sections and conditions,
  colours, locale and currency tokens, digit placeholders, thousands and scaling commas, percent, exponent,
  fractions (variable and fixed denominators), literals, `_x` padding and `*x` fill, `@`, Excel's General
  (11 characters, E notation), dates and times (`[h]` elapsed, fractional seconds, minutes versus months,
  `[$-F800]`) in the 1900 system (with its 29 February 1900) and the 1904 system, negative dates as `####`, rounding
  half away from zero on 15 digits, Excel's 255-character, five-denominator-digit and three-fractional-second limits. `formatValue`, `formatDisplay`, `formatGeneral`,
  `compileFormat`, `isValidFormatCode`, `isDateTimeFormatCode`, `serialToDate` and `dateToSerial` are exported
  (additive); codes are compiled once and cached. It replaces the `formatCustomPattern` stub: the custom, scientific,
  fraction, date, time, datetime and duration format types and unformatted cells now render through it (unformatted
  numbers use General, so `0.1+0.2` shows `0.3`; the duration types show `[hh]:mm:ss`, `[mm]:ss`, `[ss]` and
  `[ss].000` of a value in days instead of `5h`; scientific shows `1.23E+03` instead of `1.23e+3`).
  `TEXT(value, code)` uses it: `TEXT(date,"yyyy-mm-dd")`, `"dddd"`, `"mmm d, yyyy"`, `[h]:mm`, sections, conditions,
  scaling and fractions work; an empty code gives `""` and an invalid code `#VALUE!`. A conformance table of 1,023
  (code, value) rows with LibreOffice's display strings (`fixtures/xlsx/generators/build_numfmt_oracle.py`, the
  33-code probe first, then the 60-code corpus, ECMA-style examples, conditions, literals, General, dates, times and 1904
  dates) is checked by Jest. The engine agrees with LibreOffice alone on 802 rows (78.4%); the other 221 rows carry a
  correction where Excel is believed to differ (negative dates `####`, the 1900 calendar before March 1900, `-0.00`
  keeping its sign, General's width, ...) with the reason, and 51 of them (time rounding, `am/pm` case) plus 9 condition
  rows are tagged `unverified` pending real Excel files; the Excel strings are self-authored, not an independent oracle.
  `TEXT(x,"General")` gives 15 significant digits and `TEXT` reads `"$5"`, `"1,234"`, `"50%"`, `"(5)"` and date text like Excel.
  The `formulas-core` XLSX goldens record the two `TEXT` formulas that now match (probe values 110 to 112 of 159).
  Mapping imported codes onto the model follows in the next change.
- **Number formats survive XLSX import and export exactly (S3, mapping part).** An imported number-format code that maps
  exactly onto a structured type (the type writes the very same code back) keeps it; every other code is stored verbatim as
  `custom` with the original text, so `d-mmm-yy`, `dddd, mmmm d, yyyy`, `0.0,,"M"`, `# ?/?`, `[h]:mm:ss`, `[$€-407] #,##0.00`,
  `[>100]"big";"small"`, `0.0 "kg"` and the rest of the 60-code corpus now round-trip unchanged (probe 5: 16 of 33 codes survived,
  now 33 of 33; corpus 60 of 60). The old fallback of any date-looking code to `MM/DD/YYYY` (and of `#,##0.0" kg"` to a plain number)
  is removed. `fromExcelNumberFormatCode`, `toExcelNumberFormatCode`, `normalizeExcelNumberFormatCode` and the en-US table of the
  built-in ids (`BUILTIN_NUMBER_FORMAT_CODES`, 0 to 22, 27 to 58) are exported; `CellFormat` and the collab format pool are unchanged.
  The loss predicate behind `xlsx.numberFormats.approximated` now means "the engine cannot read the code or would show another
  language's month names", so the id drops from 66 occurrences in 3 corpus files to 0 (`number-formats` 46 to 0, the probe 19 to 0,
  `cell-types` 1 to 0). The XLSX model goldens of those three files show `custom` formats with the original codes, and their
  round-trip goldens lose the `currencyCode` differences. The Format Cells dialog gains accessible markup, test ids,
  Excel codes as common patterns and an inline message plus a disabled Apply for a code Excel would reject; autofill treats a custom
  code with a year, month or day as a date (`isDateFormat`; not `h:mm` or `[h]:mm`), and the dialog applies the code untrimmed. The
  loss label and effect for `xlsx.numberFormats.approximated` now say the code is kept and saved unchanged but shown in General or
  with English names (`packages/io/src/xlsx/loss.ts`, text only). E2E `S-FMC-06` opens a workbook with currency, date, time, elapsed, scaled and conditional
  formats and reads the dialog's sample; `S-FMC-04b` (custom suffix, issue 83) is no longer `fixme`, and `S-FIO-01` now expects the
  verbatim `$#,##0.00` and `#,##0.0" kg"` codes.
- **Formula conformance suite and function batch A (S11).** `formula-conformance-oracle.json` (generated by
  `fixtures/xlsx/generators/build_conformance_oracle.py` from LibreOffice 25.2 recalculation) lists the 159-formula
  probe and 279 new batch-A rows; `formula-conformance-oracle.test.ts` runs them all through the engine and keeps an
  explicit allow-list of the rows that still fail, each with a reason. The engine gains 47 functions (146 to 193):
  `SIN`, `COS`, `TAN`, `ASIN`, `ACOS`, `ATAN`, `ATAN2`, the hyperbolic set, `PI`, `RADIANS`, `DEGREES`, `FACT`,
  `FACTDOUBLE`, `COMBIN`, `PERMUT`, `SUMSQ`, `EVEN`, `ODD`, `ISEVEN`, `ISODD`, `CEILING.MATH`, `FLOOR.MATH`,
  `MAXIFS`, `MINIFS`, `AGGREGATE` (functions 1-19, reference and array forms, error-ignoring options),
  `STDEV.S/.P`, `VAR.S/.P`, `PERCENTILE.INC/.EXC`, `QUARTILE.INC/.EXC`, `RANK.EQ`, `MODE.SNGL`, `SLOPE`,
  `INTERCEPT`, `RSQ`, `FORECAST`, `FORECAST.LINEAR`, `GEOMEAN` and `FREQUENCY`. Scalar functions of the batch lift
  over ranges and arrays. `MODE` now returns the first of equally frequent values and `CORREL`/`COVAR` propagate
  error values, as Excel does. The XLSX `values` golden for `formulas-core` improves from 112 to 125 of 159
  matching and `xlsx.formulas.unsupported` shrinks (34 to 15 formulas there); `_xlfn.`-prefixed spellings still
  wait for S4.
- **Function batch B, text and date (S12a).** 18 new functions (193 to 211): `CLEAN`, `NUMBERVALUE`, `UNICHAR`, `UNICODE`, `T`,
  `FIXED`, `DOLLAR`, `BASE`, `DECIMAL`, `ROMAN` (five forms), `ARABIC`, `ISNONTEXT`, `DAYS`, `DAYS360`
  (US and European), `YEARFRAC` (all five bases), `ISOWEEKNUM`, `WORKDAY.INTL` and `NETWORKDAYS.INTL` (weekend codes,
  seven-character strings, holidays, constant time). `TEXTBEFORE`, `TEXTAFTER` and `TEXTSPLIT` are deferred until Excel-computed
  files exist (no trustworthy oracle; plan D8). `INDEX(range,0,col)`, `INDEX(range,row,0)`, `INDEX(range,,col)` and
  `INDEX(table,row)` return a whole column or row (also as a range endpoint); a negative index is `#VALUE!`. The parser keeps an empty
  argument in place for the functions that take one (`INDEX(a,,2)`, `NUMBERVALUE(a,,",")`). Date functions now follow Excel's 1900
  calendar (29 February 1900 is serial 60, `DATE(1900,1,1)` is 1, overflow such as `DATE(1900,3,0)` and `EDATE`/`EOMONTH`/`DATEDIF` follow it). 220 new conformance rows
  (LibreOffice 25.2; the rows where it differs from Excel carry Excel's documented value, tagged unverified until real Excel files confirm it). The published list is `documentation/sheets/core/functions.md`. The XLSX `values` golden for
  `formulas-core` improves from 125 to 127 of 159 matching and `xlsx.formulas.unsupported` shrinks (15 to 10 formulas there; the
  `_xlfn.`-prefixed ones wait for S4).
- **Function batch B, finance, math and TRANSPOSE (S12b).** 18 new functions (211 to 229): `TRANSPOSE` (spilled; a blank cell that passes
  through reads 0), `XNPV`, `XIRR` (Newton from the guess, bracketed search as the fallback: a deliberate superset of Excel), `MIRR`, `SLN`,
  `SYD`, `DDB`, `EFFECT`, `NOMINAL`, `RRI`, `PDURATION`, `ISPMT`, `FVSCHEDULE`, `QUOTIENT`, `SQRTPI`, `SUMX2MY2`, `SUMX2PY2` and `SUMXMY2`.
  118 new conformance rows (LibreOffice 25.2 computes them; where it reports `#VALUE!` for an argument Excel calls `#NUM!` or `#DIV/0!`, the
  row carries Excel's documented value, tagged unverified). `LET` and `LAMBDA` stay post-launch. The XLSX `values` golden for `formulas-core`
  improves from 127 to 130 of 159 matching and `xlsx.formulas.unsupported` shrinks again (10 to 6 formulas there); `=TRANSPOSE(A1:B2)` in that
  fixture evaluates but its spill range is blocked by the next probe row (`#SPILL!`).
- **Safe import: limits and a named error (X4).** `importXlsx` (`@b32nio/spindle-io/xlsx`) now opens a workbook through
  `common/safe-zip.ts` and only ever throws an `ImportError` with a stable `code`: `encrypted` (an OLE container
  holding an encrypted package, or an encrypted zip entry), `legacy-binary` (`.xls`, `.ppt`, `.doc`, `.xlsb`),
  `not-a-package` (empty, another format, OpenDocument, Apple iWork), `size-limit` or `corrupt` (truncated, unreadable,
  unsafe part name). Limits are checked from the zip's metadata before anything is inflated and again while every part
  is inflated (a forged header cannot hide a bomb): package 100 MB, 20,000 entries, 1 GB in total, 500 MB per part
  (256 MB for XML), compression ratio 200:1 for anything over 16 MB; all are options (`importXlsx(bytes, { limits })`,
  `importFromXlsx(bytes, workbook, { limits })`). The XML parser settings (entities never expanded, DOCTYPE removed,
  depth cap 256; the loss detector's nesting cap rises from 100 to 256 with it) moved to `common/safe-xml.ts`. CSV import drops a leading byte order mark and refuses text over 100 MB
  (`importFromCSV(csv, sheet, { maxChars })`; the Open action checks the file size before reading it); The CSV refusal is an error with `name` `ImportError` and `code` `size-limit`
  but not an instance of the io package's class (CSV is synchronous and core does not load it): use `isImportError(e)`
  (`@b32nio/spindle-sheets-core`) or match on `code`. `.xls` handed
  to Open now gets the legacy-binary message instead of "unsupported type". Loss ids are the ones that already exist
  (`xlsx.package.encrypted`, `.legacyBinary`, `.sizeLimit`, the last now also for a file over the package limit). The
  `importError` text of six edge fixtures and three openpyxl fixtures in the XLSX goldens changes (nothing else does).
  **Behavioural:** `importXlsx` / `importFromXlsx` used to fail with whatever error JSZip or exceljs raised; hosts that
  matched on those messages should read `error.code` instead. The DOCX reader is not changed here.
- **Slides: preset geometry library (K5).** `ShapePreset` grows from 18 to 76 presets named after OOXML `prst`
  values: snipped, rounded and folded rectangles, frame, plaque, bevel, can, cube, donut, no-symbol, teardrop, pie,
  chord, block arc, moon, smiley, lightning bolt, heptagon to dodecagon, block arrows, 4/6/8/12-point stars, three
  callouts, eleven flowchart shapes, brackets and braces, plus/minus and the inverted line. Adjustments are fractions
  (OOXML `adj` / 100000), defaulted and clamped per preset (`resolveAdjustments`). A preset outside the library is
  kept as an `unknown:<prst>` shape (`ShapeKind`, `unknownShape`, `isUnknownShape`, `shapePrst`, `shapeFromPrst`) with
  its adjustments, drawn as a rounded rectangle and left intact for re-export. The Shapes menu groups the presets into
  categories with labelled buttons. Additive exports from `@b32nio/spindle-slides-core`; `ShapeElement.shape` widens
  from `ShapePreset` to `ShapeKind`. Slides collaboration schema version 5 (a v4 client refuses a v5 room). The PPTX
  loss id `pptx.shapes.unsupportedGeometry` now counts only presets outside the library.
- **Slides shape adjustment handles (K5b).** A single selected shape with adjustable guides (rounded and snipped
  corners, arrows, stars, callouts, brackets, pie, chord, block arc, moon, can, cube and more) shows yellow diamond
  handles on the canvas; dragging one changes the guides live and commits one undo entry. The handles are drawn in
  the selection overlay (labelled "Adjust shape"), so the toolbar is unchanged. Guides are already stored in
  `props.adjustments`, so there is no new collaboration key and the schema version stays 5. New additive slides-core
  exports `adjustmentHandles` and `adjustmentsAfterDrag`; presets without a handle for a guide (the block arc
  thickness) keep editing it through the data only.
- **Slides nested groups (K6a).** A group can sit inside another group: Group on a selection that includes a group
  wraps the whole group, Ungroup dissolves the outermost group and leaves the inner ones, and a click selects the
  outermost group. Elements carry `parentGroupId` beside `groupId` (additive; `groupChain`, `groupParents`,
  `rootGroupOf` in `scene/group-tree.ts`, `DeckImpl.getGroupChain` / `getRootGroupId`, and `getGroupMembers` now
  includes nested members). Duplicating a slide or elements and copy/paste keep the nesting under fresh group ids.
  `childFrameInParent` and `composeGroupChain` compose DrawingML group transforms (scale, flips, rotation) for the
  PPTX reader. Slides collaboration schema version 6 (a v5 client refuses a v6 room).
- **Slides elbow and curved connectors (K6b).** A line can be routed as an elbow (right-angle legs, middle leg at
  `adjustments[0]`, default 0.5) or a curve: new optional `LineElement.connector` (`'straight' | 'elbow' | 'curved'`,
  type `ConnectorKind`) and `adjustments`. Bound ends leave their shape perpendicular to the bound side (`anchorDirection`,
  `routeConnector`, `lineRoute`, `routePathD`). Connection sites follow the shape: an ellipse's diagonal sites sit on
  the outline, a diamond offers its four edge midpoints and a triangle its apex, slanted-side midpoints and base
  points (`connectionAnchors`, `connectionFrame`, `ConnectionFrame`; the eight anchor ids are unchanged, so existing
  bindings keep working; sites mirror with a shape's or picture's flip, so a connector bound to a flipped rectangle's `nw` now attaches at its `ne` corner, matching how it is drawn and OOXML). Choose the routing from the right-click menu of a selected line. Slides collaboration schema
  version 7 (a v6 client refuses a v7 room).
- **Slides custom geometry (K6c).** A shape can carry an arbitrary outline: `ShapeElement.shape` may be `path` (type
  `PathShape`, part of `ShapeKind`) with `ShapeElement.path` (`CustomGeometry`: one or more `CustomPath`s of
  move/line/cubic/quad/arc/close commands, per-path size, `norm`/`none`/`lighten`/`darken` fill modes and a stroke
  flag). It is drawn scaled onto the box (arcs, several paths, shaded fills) and survives collab and copy/paste.
  New slides-core `scene/custom-geometry.ts`: `parseCustGeom` and `serializeCustGeom` read and write `a:custGeom`
  on a plain element tree (for the PPTX reader and writer), `normalizeCustomGeometry` validates untrusted data with caps
  on paths and commands. Guide formulas are not evaluated: a geometry using them stays an `unknown:custGeom`
  passthrough. Slides collaboration schema version 8 (a v7 client refuses a v8 room).
- **Slides tables: merge, per-cell borders, style flags (K7).** `TableCell` gains `gridSpan`, `rowSpan`, `hMerge`,
  `vMerge` (OOXML `a:tc` semantics: the grid stays rows x cols, the top-left cell of a merged region is its origin, the
  cells it covers are not drawn) and `borders` (`l`/`t`/`r`/`b`, a `Stroke`, `null` for no line, absent to inherit the
  grid line); `TableElement` gains `styleFlags` (first/last row and column, banded rows and columns, kept for re-export;
  the resolved fill and borders live on each cell). Cell margins and vertical anchor are `bodyStyle.insets` and
  `bodyStyle.vAlign`, now honoured in the cell. New slides-core `scene/table.ts` exports `mergeCells`, `splitCell`,
  `setCellBorders`, `resolveCellEdges`, `spanRects`, `spanAt`, `expandRange`, `normalizeSpans`; the deck gains
  `mergeTableCells`, `splitTableCell` and `setTableCellBorders`, and row/column insert and delete keep merged regions
  intact. The cell right-click menu gains Merge cells, Split cell and border commands. Slides collaboration schema
  version 9 (a v8 client refuses a v9 room); table cell text stays last-writer-wins, not CRDT-merged.
- **PPTX reader, step 1 (K9a): package, presentation and theme.** New `importPptx(bytes, { limits })` in
  `@b32nio/spindle-io/pptx` (also from the package root): opens the package through `openSafeZip`, finds the main part
  through the package relationships (falling back to the content type and to `ppt/presentation.xml`), and returns a
  `PresentationImportResult` (new additive types in `@b32nio/spindle-shared/export/pptx`: `PptxSlide`, `PptxTheme`,
  `PptxColorMap`, `PptxColor`, `PptxSection`). It reads the slide size (EMU to px, 1 px = 9525 EMU), the slide list in
  presentation order (`pptxId`, name, hidden flag, layout part), sections, the first master's theme (12 colours, major and
  minor fonts) and colour map. A slide that is missing or unreadable stays in the list as an error placeholder with a
  warning; the only error thrown is an `ImportError`. Slide content, layouts and the editor's `importFromPptx` follow
  (K9b, K9c, K15), so nothing in the editor opens a `.pptx` yet and the loss report is unchanged. The XML tree
  (`xlsx/xml.ts`) gains `rattrs` (attributes in the relationships namespace) so `r:id` is no longer hidden by `id`. The
  fidelity harness (`npm run slides:pptx-fidelity`) now records the imported model and `ledger` mapped counts; the four
  files that are not presentations carry `expectImportError`, and the run is strict about it.
- **PPTX reader, step 2 (K9b): masters and layouts.** `importPptx` now also returns `layouts` (`PptxLayout`, new additive
  types `PptxLayout`, `PptxPlaceholder`, `PptxFrame`, `PptxLevelStyle`, `PptxLevelStyles` and `PptxBullet` in
  `@b32nio/spindle-shared/export/pptx`): every layout of every master, flattened per decision SD6. Each layout placeholder
  carries its effective frame (the layout's own, else the matching master placeholder's), vertical anchor and the nine
  paragraph levels merged down the chain (presentation default text style, master `titleStyle` / `bodyStyle` /
  `otherStyle`, master placeholder `lstStyle`, layout `lstStyle`: size, bold, italic, colour, font, alignment, margins,
  line height, spacing, bullets). Also read: layout and master names, the layout type, a solid or referenced background
  (layout, else master, with the layout's colour map override applied), `showMasterSp`, and a count of the static shapes
  the layout and master draw (their content comes with the shape reader, K9c). A second master with a different theme is
  reported. An internal `matchLayoutPlaceholder` resolves a slide placeholder to its layout placeholder for K9c. No editor change and
  the loss report is unchanged; only the `model` goldens grew.
- **PPTX reader, step 3 (K9c): slide shapes and text.** `importPptx` now reads the `p:sp` shapes of every slide
  (`PptxSlide.elements`, new additive types `PptxShape`, `PptxFill`, `PptxLine`, `PptxGeometry`, `PptxBodyProps`,
  `PptxTextBody`, `PptxParagraph`, `PptxRun`, `PptxFonts`): element id (`pptxId`), name, alt text, hidden flag, frame
  (px, rotation, flips; a placeholder without its own position takes the layout's), preset geometry with its adjustments
  (a preset outside the library is marked `known: false`, per K5) and `custGeom` marked as custom, fills (none, solid,
  gradient, pattern, picture reference) and outlines (width, dash, cap, join, line ends), `p:style` fill, line and font
  colour references, the slide background, and text bodies with all K3 attributes (insets, anchor, vertical text, columns,
  stored `fontScale` / `lnSpcReduction`, bullets with colour, size and font, tab stops, spacing, baseline, caps, character
  spacing, language, fields and breaks), each paragraph carrying its effective level style (layout placeholder or default
  text style, shape list style, own properties). Layouts gain `elements`: the static shapes of master and layout in drawing
  order. The result reports its fonts (`fonts`, with a warning for those outside the editor's list: `pptx.fonts.unavailable`),
  and a slide with an unclosed element is now a damaged slide instead of a partly read one (`OoxmlPackage.xmlChecked`).
  The fidelity harness gains the automated text parity check (every source `a:t` run of the shapes read so far appears
  in the model, as a multiset; 536 of 536 in the corpus) in the `model` goldens. Pictures, tables, groups, connectors and
  custom geometry paths follow (K10). No editor change; the loss report effects of the ids now read say `kept` or `approximated`
  and the rest stay `lost: not imported` until the editor can open a `.pptx` (K15), so the `loss` goldens changed
  along with the `model` goldens.
- **PPTX reader, step 4a (K10a): pictures, tables and hyperlinks.** `importPptx` now reads `p:pic` pictures
  (`PptxPicture`: the embedded image as a data URL typed from its bytes, crop in percent, transparency, frame, outline,
  placeholder frame; an SVG with a PNG fallback reads as the PNG; EMF/WMF and linked pictures become labelled
  placeholders, never fetched) and table `p:graphicFrame`s (`PptxTable`, `PptxTableCell`: spans and merge markers,
  per-cell borders, margins and anchors, with the table style of `ppt/tableStyles.xml` resolved into each cell), and
  hyperlinks on runs, shapes and pictures (`PptxLink`): only `http`, `https`, `mailto` and `tel` addresses are kept,
  `ppaction://` and `file:` targets are kept inert, any other scheme is dropped with a warning. New additive types
  `PptxElement`, `PptxPicture`, `PptxTable`, `PptxTableCell`, `PptxCellBorders` and `PptxLink` in
  `@b32nio/spindle-shared/export/pptx`; `PptxSlide.elements` widens to `PptxElement[]`; `OoxmlPackage.bytes`. The text
  parity check now covers pictures and table cells (603 of 603 runs in the corpus). The loss effects of
  `pptx.images.crop`, `.svg`, `.linked`, `.unsupportedFormat`, `pptx.tables.merge`, `.styles`, `.banding`, `pptx.actions`
  and `pptx.externalLinks` now say what the reader does. Groups, connectors, custom geometry paths, notes and comments
  follow (K10b, K10c). No editor change.
- **PPTX reader, step 4b (K10b): groups, connectors and custom geometry.** `importPptx` now reads `p:grpSp` groups
  (`PptxGroup`: a `children` tree whose frames are already composed through the group transforms (`a:chOff` and
  `a:chExt` scale, rotation, flips, nested groups) into slide space), `p:cxnSp` connectors (`PptxConnector`: the
  straight, bent or curved route with its adjustments, outline and arrow heads, and the shapes the ends are glued to
  with `stCxn` and `endCxn`) and `a:custGeom` paths (`PptxGeometry` custom gains `paths`: move, line, cubic and quad
  curves, arcs, close, several paths, fill modes; a path that needs guide formulas stays without paths). A `grpFill`
  shape now takes the fill of its group. The group composition (`childFrameInParent`, `composeGroupChain`,
  `GroupXfrm`) moved to `@b32nio/spindle-shared` and `slides-core` re-exports it unchanged. New additive types
  `PptxGroup`, `PptxConnector`, `PptxConnection`, `PptxCustomPath` and `PptxPathCommand`; `PptxElement` widens. The text
  parity check now covers groups at any depth (614 of 614 runs in the corpus; one `mc:Fallback`
  copy and the two runs of the damaged slide are set aside). The loss effects of `pptx.shapes.custGeom`, `.groups.nested`
  and `.connectors.elbowCurved` now say what the reader does. The box guides `ss` and `ls` and the angle constants
  (`cd2`, `cd4`, `cd8`, `3cd4`...) are read in custom geometry. Notes and comments follow (K10c). No editor change.
- **PPTX reader, step 4c (K10c): speaker notes and comments.** `importPptx` now reads the body placeholder of each slide's
  notes page into `PptxSlide.notes` (a text body with the notes' run and paragraph formatting, its styles inherited from the
  notes master's `p:notesStyle` and body placeholder) and comments into `PptxSlide.threads` (`PptxCommentThread` and
  `PptxComment`, new additive types): legacy `ppt/comments/*.xml` (author list, position, replies by `p15:parentCm`) and
  modern comments (authors part, replies, `resolved` and `closed` status, anchored to the slide or to the shape a
  `*MkLst` marks). `pptx.comments` now counts only comments parts no slide points at (`lost`), `pptx.notes` narrows
  to notes with formatting in the notes body (`approximated`) and `pptx.masters.notesMaster` is `approximated`; the summary ids
  stay 16. Notes or comments of a slide that cannot be read are dropped with a warning, not the whole slide. The text parity
  check covers the notes body runs (a notes page shared by several slides once for each). No editor change.
- **PPTX reader C: opaque content (K11a).** `importPptx` now keeps charts (with their embedded workbook and style parts), SmartArt
  diagrams, OLE objects and ActiveX controls, audio and video clips, and ink as opaque elements, and a slide's transition and timing XML,
  and stores the parts byte for byte in the opaque part store (`PresentationImportResult.opaqueParts`; new `PptxOpaque`, `PptxOpaqueKind`,
  `PptxSlideOpaque`; `PptxElement` gains `PptxOpaque` and `PptxSlide` gains `opaque`; `ImportPptxOptions.opaqueLimits`). A part over the
  cap is dropped with a warning and reported as a `lost` item under its own id (`pptx.media` for a clip, likewise `pptx.charts`, `.smartArt`, `.embeddedObjects`, `.ink`); the loss ids `pptx.charts`, `.smartArt`, `.media`,
  `.embeddedObjects`, `.transitions`, `.animations` and `.ink` now say `kept`. An equation is read from its `mc:Fallback` when there is one (the text it holds, or a picture). In
  `@b32nio/spindle-slides-core`: new `OpaqueElement` (`type: 'opaque'`, added to `SlideElement`), `ElementBase.pptxId`, `Slide.opaque`,
  `DeckData.opaqueParts`, `DeckImpl.getOpaqueParts()` / `getOpaquePart(hash)`, `createOpaqueElement`, `opaqueLabel`, `pruneTiming`;
  deleting an element prunes the timing that animates it. `@b32nio/spindle-slides-react` draws an opaque element as a labelled placeholder
  ("Chart: <title> (kept, not editable)"). Slides collaboration schema version 10 (`opaque` slide key, `opaqueParts` map, opaque elements):
  older clients refuse such rooms. Hosts that switch exhaustively on `SlideElement['type']` need an `'opaque'` case.
- **XLSX formula interchange and cached values (S4).** Behaviour change: an opened .xlsx now shows the results the file saved and
  recalculates a formula when a cell it refers to changes or it is edited, not wholesale on load (formulas without a saved result,
  volatile ones and array formulas that spill are still evaluated on load); the host option `recalculateOnLoad` (default off; an
  `importFromXlsx` option, an `importWorkbookFile` option and a `WorkbookCanvas` prop) evaluates every formula the engine can on load.
  `_xlfn.`, `_xlfn._xlws.` and `_xlpm.` prefixes are read as the plain function names the engine knows (`_xlfn.IFS`, `_xlfn.XLOOKUP`,
  `_xlfn.STDEV.S`...) and written back on export; `_xlfn.SINGLE(x)` and `_xlfn.ANCHORARRAY(A1)` are read as `@x` and `A1#` and
  written back as the calls (`fromFileFormula`, `toFileFormula` and `FUTURE_FUNCTIONS` are new exports of `@b32nio/spindle-io/xlsx`).
  A formula the engine cannot evaluate (a function it lacks, text it cannot parse, a table, defined-name or external reference) is
  never shown as `#NAME?`: the cell keeps the file's formula text and the saved result (`cachedOnly`), shows a small "Saved value" note
  in the formula bar (the cell keeps its saved value and its formula text: the value does not follow the cells it refers to; Excel recalculates it
  when the file is reopened, possibly to a different result; the note, its tooltip, the loss effect and `documentation/import-loss.md` say so; the
  references in the text follow inserted and deleted rows and columns since S4b below), and is written back with the saved value and the formula kept (S4 wrote it back unchanged; since S4b the references in its text follow insert and delete). The note's colours are the CSS variables `--spindle-note-fg`, `--spindle-note-bg` and `--spindle-note-border` (defaults: at least 4.5:1 contrast, about 6.4:1 for the text and background pair, and 4.5:1 for the border), so a dark host theme can set its own. Array formulas keep their range: a legacy array formula keeps its extent, a dynamic-array one
  spills, a one-cell one stays an array formula, and export writes `t="array"` with the range and the cell metadata for dynamic arrays.
  A legacy (CSE) array formula whose engine result differs from the results the file saved (a blank source cell reads 0 in the result, as in Excel, so it is the same as a saved 0 and only that; numbers are held to a relative 1e-9) becomes cached-only and keeps the file's values, counted in
  `xlsx.formulas.cachedOnly`; with `recalculateOnLoad` the formulas that read it are recalculated from those values. A dynamic array is not
  compared: the engine's spill replaces the saved one (known divergence: it spills a blank source cell as blank where Excel shows 0, so `=C2&"x"` over it gives `"x"` instead of `"0x"`; recorded in the sheets TODO). Array results are cut by the export's budget in a fixed order (sheet, then row, then
  column; a cut array keeps its anchor), an error in a spilled result is written as an error cell (`t="e"`), and so is an error saved with a
  legacy array's members, found within the same `maxTotalArrayCells` budget (past it they stay the text of the error).
  New loss id `xlsx.formulas.cachedOnly` (state `kept`); `xlsx.formulas.unsupported`, `.structuredRefs` and `.externalRef` now say the
  value is kept. Additive: `Cell.cachedOnly` and `Cell.arraySpan`, `SpreadsheetCell.cachedOnly`, `.arrayRef` and `.dynamicArray`,
  `XlsxFormulaInfo.dynamic`, `DetectXlsxLossOptions.isFormulaEvaluable`, `ImportFromXlsxOptions`, `WorkbookImpl.getSpillRegion`. The sheets
  collaboration layout is now version 2 (a client at version 1 refuses a version 2 room); `documentation/collaboration.md` has the rules.
  The values golden counts `cachedOnly` formulas where it counted `passthrough` ones, and measures the engine with a recalculating import.
  A formula whose result is an error (`#DIV/0!`, `#N/A`, `#NAME?`, `#SPILL!`, `#CALC!`...) is written as an error value (`t="e"`), not as text,
  for cached-only and ordinary formulas alike. A legacy array formula whose range does not start at its own cell is read as a one-cell
  formula, with a warning; a one-row or one-column result is repeated across a bigger array-entered range, as Excel does. The `_xlfn.` table gains
  `ENCODEURL`, `VALUETOTEXT`, `IMAGE`, `STOCKHISTORY`, `GROUPBY`, `PIVOTBY` and `PERCENTOF` and loses `QUERYSTRING` (not an Excel function).
  The array formulas of one sheet may cover 1,000,000 cells on load (`maxArrayCells` option of `importFromXlsx`; past it a formula is kept as a
  saved value and reported as `xlsx.package.sizeLimit`), and `exportToXlsx(workbook, { maxArrayCells, onWarning })` writes at most 1,000,000 cells
  of one spilled result (the first rows, the range cut to match, reported to `onWarning`): a file of 1.7 KB with `ref="A1:J400000"` took 44 s and 3 GB to write back.
  A formula whose text result is an error literal (`="#N/A"`) is written as an error value: the model cannot tell them apart.
  The array budget of an import is settable where a host opens files: `maxArrayCells` in `SheetsFileImportOptions` (`importWorkbookFile`) and a
  `maxArrayCells` prop of `WorkbookCanvas`; the `xlsx.package.sizeLimit` effect names them.
  An imported legacy (Ctrl+Shift+Enter) array formula is no longer written back as a dynamic array when the engine spills it: it stays `{=...}` in
  Excel (no `cm`, no metadata part); only a dynamic array and a formula typed in the editor that spills are written as dynamic arrays.
  `exportToXlsx` also has a budget for the whole workbook, `maxTotalArrayCells` (default 1,000,000 cells of array formula results over all formulas
  and sheets), and reports the first 20 cuts one by one and the others as a count. The in-app download hands them to the host: the
  `onExportWarning` prop of `WorkbookCanvas` and the `onWarning` option (`SheetsFileExportOptions`, fourth argument) of `exportWorkbookFile`.
- **PPTX writer A: package, theme, master and layouts (K12a).** New `exportPptx(presentation, options?)` in `@b32nio/spindle-io/pptx`
  (`jszip` and string builders, no new dependency) writes what `importPptx` returns as a .pptx: `[Content_Types].xml`, relationships,
  `presentation.xml` (slide size, slide list with kept or allocated ids, hidden slides, sections), the deck theme (twelve colours,
  major and minor fonts with east Asian and complex-script faces), one master with the standard placeholders and the deck's colour map,
  the deck's layouts with their placeholders stated in full, empty slide shells and `docProps` (the application is "Spindle"; no clock
  unless `options.metadata.modified` is given). The same deck gives the same bytes. It returns `{ bytes, warnings }`: the warnings say
  what is not exported yet (slide shapes and text, K12b; pictures, tables, groups, connectors, notes and comments, K13; opaque parts,
  transitions and timing, K14), so nothing is dropped silently. New `lintPptxPackage(bytes)`: the structural lints of the plan (content
  types, relationship ids and targets, unique shape ids, `p:spTree` child order, slide, master and layout id ranges). The PPTX fidelity
  harness now runs import, export, import for every readable deck (`roundtrip` goldens hold real differences; the scoreboard row L14 is measured),
  and `scripts/fidelity-core/lo-check.mjs` is a local LibreOffice open-and-render check (not run in CI).
- **PPTX writer A: slides with text boxes and shapes (K12b).** `exportPptx` now writes each slide's `p:sp` shapes and text boxes: preset geometry
  by its name with its adjustments (`unknown:<prst>` written as the preset name), placeholders, solid, gradient and pattern fills,
  outlines (width, dash, cap, join, arrow heads), text bodies with the body properties, paragraph levels and spacing, bullets, tab stops,
  run marks, fields and line breaks, hyperlinks (shape and run, `http`, `https`, `mailto` and `tel` only, plus the slide-jump and file actions without a target; slide jumps point at the slide's new
  number), slide backgrounds and the layouts' static shapes. `pptxId`s are kept when usable and unique, else allocated. The level style
  every paragraph of a level shares goes into the shape's list style, so PowerPoint (which ignores run defaults on a paragraph) shows the same text.
  Custom geometry, picture fills and custom dash patterns are not written yet and the warnings say so. The PPTX round-trip report now aligns
  elements by kind and name and allows half a pixel on frames; decks of shapes and text read back with no differences, and the
  round-trip differences over the corpus fall from 846 to 140, all of them content still to come (K13, K14) or macro actions dropped on purpose.
- **PPTX writer B: pictures, tables, groups, connectors, notes, comments, custom geometry (K13).** `exportPptx` now writes `p:pic` pictures
  (media parts with their content types, shared between pictures with the same image and keeping their part name when that is a usable
  `ppt/media` name; crop, transparency, outline, geometry and link), tables (`a:tbl` with column and row sizes, spans, per-cell borders,
  margins, anchors, fills and the style flags, the style named in `tableStyles.xml`), groups (the group's box is its child space, so
  each child's slide-space frame is mapped back through the group's rotation and flips, nested groups included), connectors with
  `a:stCxn` and `a:endCxn` glued to the shapes' new ids, custom geometry paths, speaker notes (a notes master and a notes slide per slide that has notes)
  and comments (legacy format with authors and replies; modern comments are written as legacy ones and the warnings say so). Pictures with no
  embedded image PowerPoint can show (linked, missing, EMF, WMF, WebP, AVIF, an SVG without a PNG) are left out and reported. Opaque parts, transitions and
  timing stay K14. The PPTX round-trip differences over the corpus fall further: pictures, tables, groups, connectors, notes, comments and custom
  geometry now read back with no differences; what is left is opaque content (K14), picture fills, dropped pictures and the modern-comment conversion.
  The outer shadow of a shape is now a model property (`PptxShape.shadow`, new additive type `PptxShadow`: colour with alpha, blur, distance,
  direction, anchor, rotation flag): the reader reads an effect list that holds one `a:outerShdw` and the writer writes it back. `pptx.shapes.effects` no longer
  counts a plain shape whose effect list is only that shadow; glow, reflection, soft edges, inner and preset shadows, two shadows, and
  shadows with a scale or skew, the effects of groups, pictures, connectors and runs are still reported.
- **PPTX writer C: opaque content, transitions and timing (K14).** `exportPptx` now re-emits what the reader keeps in the opaque part store:
  charts with their embedded workbook and style and colour parts, SmartArt (data, layout, quick style, colours and the cached drawing, which keeps
  the relationship id the data part names), OLE objects with their preview picture, audio and video with their poster frame (under both the
  clip's and the `p14:media` relationships) and ink, each as the frame that names its parts and each part byte for byte (hash equal). A part keeps
  its name unless the package has another use for it (then it moves under `ppt/opaque/` or gets a number) and the relationship parts are
  rewritten only where a target changed or points at a part that was not kept. Transitions (with their `mc:AlternateContent` fallback) and the
  timing tree are written as read, after `p:clrMapOvr`; a timing that names a shape the slide does not hold under the same id, a malformed
  fragment and a sound the file does not carry are left out and reported. Linked media and objects, ActiveX controls and extended
  charts (`chartEx`) are not written and are reported (no link to linked media is written on the slide; the external relationships inside a
  kept part's own relationship part, such as a chart's linked workbook, are kept as they were, inert). The lints of the writer now also report a part no relationship targets, and accept the id 0
  of an OLE preview picture and an empty relationship id (`r:blip=""`). The PPTX round-trip differences for opaque content, transitions and
  animations fall to zero over the corpus. No collab schema change (no new model fields).
- **Sheets: the comments panel call sites of `WorkbookCanvas` run by jest (follow-up to S9).** Tests only, no change in behaviour: `workbookCanvasComments.test.tsx` mounts `WorkbookCanvas` and runs the Shift+F2 branch of its key handler (opens the panel, puts the keyboard in an open one, and leaves plain F2, a read-only workbook and a text field alone) and the `onClose` it gives the panel (hides it and puts the keyboard back on the grid), so the coverage report counts both lines.

## [0.4.0] - 2026-10-26

### Added

- **CSV, XLSX and DOCX import/export.**
  - `@b32nio/spindle-shared` gains the subpaths `./export/csv`, `./export/xlsx`
    and `./export/docx`: format-level readers/writers (`exportCsv`/`importCsv`,
    `exportXlsx`/`importXlsx`, `exportDocx`/`importDocx`) independent of any
    editor model (#36, #37, #38, #39, #40).
  - `@b32nio/spindle-sheets-core`: `exportToXlsx` / `importFromXlsx`; CSV
    import/export now runs on the shared CSV module (#36, #37, #38).
  - `@b32nio/spindle-docs-core`: `exportToDocx` / `importFromDocx` (#39, #40).
- **Open / Download in the editor toolbars** (opt-in, files are read from a local
  file input only; no network):
  - `WorkbookCanvas` (`sheets-react`): `fileActions`, `exportFormats`,
    `fileName`, `onFileOpened`, `onFileError`. Open accepts `.xlsx` and `.csv`;
    Download offers XLSX and CSV. Also exported: `exportWorkbookFile`,
    `importWorkbookFile`, `SHEETS_EXPORT_FORMATS`, and the `Toolbar` props
    `onOpenFile` / `onDownload` / `downloadFormats`.
  - `DocumentEditor` (`docs-react`): the same props for `.docx`. Also exported:
    `exportDocumentFile`, `importDocumentFile`, `DOCS_EXPORT_FORMATS`.
  - `@b32nio/spindle-shared/react`: `downloadFile`, `fileExtension`,
    `stripExtension`, `sanitizeFileName`.
  - The sheets and docs demos in `examples/` enable the new buttons.
- Dependabot configuration (weekly, grouped updates) for npm and GitHub Actions.
- `.nvmrc` (Node 22).
- **Import loss report.** `ImportLossReport` (in `@b32nio/spindle-shared`) lists what an .xlsx / .docx / .csv import cannot
  preserve (conditional formats, validation, named ranges, charts, comments, tracked changes, footnotes, floating images…).
  `inspectWorkbookFile` / `inspectDocumentFile` (react packages) and `inspectXlsx` / `inspectCsv` / `inspectDocx` (core) check a file
  without importing it; `importWorkbookFile` / `importDocumentFile` / `importFromXlsx` / `importFromDocx` now also return `loss`, and
  `onFileOpened` receives it. See `documentation/import-loss.md`.
- **Import confirmation.** Opening a file that would lose something now shows an *Import anyway / Cancel* dialog
  (`ImportConfirmDialog`) in the sheets and docs editors; `importConfirmation` selects `'dialog'` (default), `'never'` or a host callback.

### Changed

- **Minimum Node.js is now 22** (`engines.node` is `>=22.0.0` in every package);
  Node 20 reached end of life. CI runs the package job on Node 22 and 24; the
  website, deploy and publish jobs run on Node 22.
- Internal dependency ranges bumped to `^0.4.0`.
- **Privacy: image hooks on the docs and slides editors.** The editors no longer fetch typed image URLs themselves.
  `resolveImage(url) => Promise<Blob | dataURL>` enables insert-by-URL (otherwise the By-URL UI is hidden and only
  local files can be inserted); `uploadImage(file) => Promise<url>` stores local files with the host;
  `maxImageBytes` bounds embedded images. See `documentation/images.md`.
- **Privacy: `fontSource` option on the sheets, docs and slides editors.** The hard-coded Google Fonts
  loader in the sheets toolbar is gone. Web fonts now come from the Spindle font mirror
  (`https://fonts.b32n.io/css2`) by default and fall back to system fonts if it is unreachable.
  `fontSource={{ kind: 'local' }}` makes zero font requests; `{ kind: 'css', url }` and
  `{ kind: 'custom', load }` let hosts bring their own source. See `documentation/fonts.md`.

### Security

- `prosemirror-view` updated to 1.42.x, fixing an XSS in paste handling
  (GHSA-c8x8-7fp4-3x9w).
- `brace-expansion` updated, fixing a recursion DoS (GHSA-qhr7-859c-m2p7,
  GHSA-6j4f-fj2g-mc7p).
- `uuid` forced to `^11.1.1` through npm `overrides` (used only by `exceljs`,
  which only calls `v4()`), resolving GHSA-w5hq-g745-h8pq.
- `npm audit --omit=dev` reports no vulnerabilities for the library packages.

### Documentation

- Removed stale claims that XLSX/DOCX import/export were missing from the
  READMEs and TODO lists; documented the new APIs and subpaths.

## [0.3.1] - 2026-09-17

### Added

- `readOnly` mode for the sheets and docs editors, matching the existing
  `SlidesEditor` prop (#31).
- Filmstrip mutations are gated behind `readOnly` in the slides editor (#34).

### Changed

- Slides title bar folded into the toolbar; sheets toolbar edge-bleed fixed;
  demos renamed to "Spindle" (#32).
- Publishing switched to `npm stage publish` with a manual 2FA approval step
  (#33).
- Fixed Rollup build warnings across all packages (#30); `@b32nio/spindle-shared`
  added to the docs-core / sheets-core Rollup externals (#35).
- Repository and npm scope moved to `b32n` / `@b32nio` (#29).

> Note: 0.3.1 was published to npm but has no `v0.3.1` git tag.

## [0.3.0] - 2026-07-14

### Added

- Responsive (overflowing) toolbars for docs, sheets and slides, via
  `ResponsiveToolbar` in `@b32nio/spindle-shared/react` (#11).
- Slides on the website; npm Trusted Publishing (OIDC) workflow (#14);
  Cloudflare Pages deploy for the website (#13).

### Fixed

- A series of review rounds (#18–#28) hardening formula-engine, collaboration,
  rendering, packaging and security issues (including ReDoS and data-loss
  fixes), plus docs-core and pagination test coverage.

## [0.2.0] - 2026-05-20

### Added

- Comments (threads, replies, resolve, @mentions) for docs and sheets, with the
  shared comment types in the `shared` package.

### Changed

- Manifests fixed for publishing: `shared` declared as a dependency of the
  cores and React layers, `publishConfig.access: public`, and internal ranges
  pinned.

## [0.1.0] - 2026-01-07

### Added

- Initial release: docs, sheets and slides editors (React layers over
  framework-free cores) with Yjs-based real-time collaboration primitives.

[Unreleased]: https://github.com/b32n/spindle/compare/v0.4.0...HEAD
[0.4.0]: https://github.com/b32n/spindle/compare/v0.3.1...v0.4.0
[0.3.1]: https://github.com/b32n/spindle/commit/d04923d
[0.3.0]: https://github.com/b32n/spindle/releases/tag/v0.3.0
[0.2.0]: https://github.com/b32n/spindle/commits/cfaefac
[0.1.0]: https://github.com/b32n/spindle/commit/012b8a9
