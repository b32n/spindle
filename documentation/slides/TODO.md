# Spindle Slides — remaining work & manual QA

Gaps between the current slides editor and a full-featured presentation tool.
The scene model already carries what most deferred items need, so several are
"UI/renderer only" rather than model changes.

> **Recently shipped** (so this list stays honest): **tables** are now a
> first-class element type — per-cell rich text, row/column/range **cell
> selection**, multi-cell formatting, content-driven row heights, and
> **paste-a-spreadsheet-range-as-a-table**. **Presenter view** also ships
> (elapsed timer, speaker notes, next-slide preview, toggled with `S`).
> Neither is a TODO anymore.

## Remaining features

Not in the current scope; verified absent in code.

- [ ] **PPTX import / export** — Open and Download (`fileActions`, off by default) are in the toolbar: Open
      inspects the file (`inspectPptx`), shows the import dialog with a "Kept, not editable" group, then replaces the
      deck (`importFromPptx`); Download writes a `.pptx` (`exportToPptx`). A corpus of test decks with a construct
      manifest (`fixtures/pptx/`) and a golden runner (`npm run slides:pptx-fidelity`) record what each deck holds;
      loss ids are in `documentation/import-loss.md`. Still open: Open fails while collaboration is attached, and
      constructs the editor cannot edit (charts, transitions, …) are kept for saving back; transitions are not shown, and a
      chart is drawn read-only (bar, column, line, single-series pie, from its cached values) where the cache is usable,
      otherwise as a labelled placeholder; none is editable.
- [ ] **Charts** as a first-class, editable element type. Imported charts are only drawn read-only (bar / column /
      line / single-series pie, from the cached values); there is no chart element to create or edit.
- [ ] **Video / audio** elements — absent from the `SlideElement` union.
- [ ] **Element animations & a slide-transition library** — present mode ships
      only a single 150 ms cross-fade; there are no per-element animations and
      no transition variety.
- [x] **Gradient fills & image/picture fills** (model, rendering, presets and file picker; see "Still open") — `Fill` has `gradient` (linear, radial, path; stops with alpha),
      `picture` (stretch or tile, alpha; data URLs only) and `pattern` (rendered as a solid blend of its two colours)
      next to `none` and `solid`, on shapes, text boxes, table cells and slide backgrounds. The fill controls offer
      gradient presets and an image fill from a file picker. Still open: a gradient stop editor, a pattern picker,
      layout backgrounds in the UI, tile offset/mirroring and picture-fill cropping (`a:srcRect`).
- [x] **Nested groups** — a group nests in another through `parentGroupId` (`scene/group-tree.ts`); clicking selects
      the outermost group, Group wraps whole groups and Ungroup dissolves the outermost one. Still open: drilling into
      an inner group with a double-click, and a group frame of its own (a group is still the union of its members).
- [ ] **Master-slide editing UI** — the model supports masters/layouts and
      materializes placeholders, but there's no surface to edit a master/layout.
- [ ] **Image host-upload hook** — images inline as data URLs (size-unbounded);
      no callback for a host to upload and swap in a CDN URL
      (`ImageFormatBar.tsx`, `Toolbar.tsx`).
- [x] **Free-form image crop** — `ImageElement.crop { l, t, r, b }` (percent of the source trimmed from each edge)
      clips the picture and the fit (fill/contain/cover) applies to what is left. Edited from the "Crop image" popover
      in the image format bar (four percent fields and a reset). Still open: drag handles on the canvas, crop to an
      aspect ratio or to a shape.
- [x] **Text autofit / shrink-to-fit** — `bodyStyle.autofit` (`none`, `shrink` with the stored `fontScale` and
      `lnSpcReduction`, `resize`), per-side `insets`, `anchorCtr`, `vert` (rotated and stacked text) and `columns`
      render in text boxes and shapes and in the live editor. `shrink` recomputes only when the user edits (a
      2.5 percent step search); `resize` fits the box height on commit. Edited from the "Text box options" control.
      Still open: shrink-to-fit with several columns measures the balanced column height (text can still overflow),
      `resize` does not grow vertical text or shapes (the option is offered for text boxes only), table cells have no autofit, and paragraph attributes (bullets, exact line
      height, percent spacing, margins) are done in K3b (tab stops stored but not laid out); run attributes (baseline,
      caps, character spacing, language) and slide-number/date/footer fields are done in K3c (the editor shows a
      field's stored text; a date follows the viewer's locale; footer fields have no insert control yet).
- [x] **Rich speaker notes** — `NotesPanel.tsx` edits bold, italic, underline, bullets and numbering (K8); colour, size, links and spacing in imported notes are kept but have no controls.
- [ ] **Notes list editing** — in the notes pane, Enter on an empty list item adds another item instead of leaving the list, and Backspace at the start of an item does not un-list it; the toggle button or Mod-Shift-7/8 is the way out.
- [ ] **Add a comment to a slide** — the comments panel shows and groups slide-level threads (as imported from PPTX) but its add-comment control is element-only, so a thread attached to a slide cannot be created in the editor. Left out of K8 to keep default controls (and the a11y and visual baselines) unchanged.
- [ ] **Real PDF / PNG export backend** — intentionally **not** in these
      packages; PDF/PNG export is delegated to the host app (`SlidesEditor.tsx`); `.pptx` Download is built in. A
      shared, headless export backend is a possible follow-up.

## Collaboration gaps

- [ ] **Table-cell text is not collaborative** — element rich text binds to the
      CRDT, but table **cell** rich text commits via snapshot with no Yjs
      binding (`RichTextEditor.tsx`). Concurrent edits to different cells of the
      same table are not CRDT-merged.
- [ ] **In-text remote carets** — presence is element-level only; per-character
      remote cursors need per-fragment cursor handling that `y-prosemirror`'s
      `yCursorPlugin` doesn't support with per-element fragments
      (`RemotePresenceOverlay.tsx`).

## Known limitations (accepted v1 constraints)

- Scalar element props sync last-write-wins (`collab/y-schema.ts`).
- No negative / flipped sizes in transforms (`scene/transform.ts`).
- Uniform inner text padding, not per-side (`scene/types.ts`).

## Manual QA checklist

No React test infrastructure exists in this repo by design; `examples/slides-demo`
and the website demo are the smoke tests. Run through this before shipping
editor changes:

- [ ] **Drag performance** — with ~50 elements, dragging stays at 60 fps with no
      React commits mid-move (transforms update on the DOM nodes; the tree
      doesn't re-render until pointerup).
- [ ] **Resize / rotate** — the opposite anchor stays fixed at several rotations;
      Shift aspect-locks; rotation snaps near 45° steps.
- [ ] **Snapping** — smart guides appear against other elements' edges/centres
      and the slide centre; the box snaps within threshold.
- [ ] **Rich text** — double-click / Enter enters edit with no visual jump;
      bold/italic/color/size/align/list work live and on an idle selection;
      **IME** composition is never interrupted; test the caret at
      **25 / 50 / 100 / 200 / 400 %** zoom.
- [ ] **Tables** — cell / row / column / range selection; multi-cell formatting;
      add/remove row·col; paste a spreadsheet range as a table (HTML and TSV
      clipboard); content-driven row heights.
- [ ] **Z-order / align / group** — front/back/forward/backward, align &
      distribute, group/ungroup, and undo of each.
- [ ] **Layouts & themes** — the new-slide gallery materializes placeholders; the
      theme picker recolors accents live; slide backgrounds apply.
- [ ] **Present mode** — fullscreen, letterboxed at 16:9, arrow/space/home/end/
      number-jump nav, cross-fade; **presenter view** (`S`) shows timer, notes,
      next-slide preview.
- [ ] **PDF export** — exercised in the **host/website** demo (export lives
      there, not in this package): one page per slide at the correct size; fonts
      and images render (test Chrome and Firefox — Firefox has `@page size`
      quirks).
- [ ] **Collaboration** — run the demo in two-pane and `?ws=` modes: concurrent
      moves/reorders/text-in-different-elements converge; undo reverts only the
      local user's edits; remote presence outlines appear; comments sync;
      orphaned threads survive element deletion. (Note: table **cell** text is
      not yet CRDT-merged — see Collaboration gaps.)
