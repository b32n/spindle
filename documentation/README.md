# Spindle Documentation

Spindle is a suite of productivity components for React, for documents, spreadsheets and presentations that open and save Word, Excel and PowerPoint files. What was measured is on the [compatibility page](compatibility.md).

## Packages

| Package | Description |
|---------|-------------|
| `@b32nio/spindle-docs-core` | Framework-agnostic document engine |
| `@b32nio/spindle-docs-react` | React document editor with page-based layout |
| `@b32nio/spindle-sheets-core` | Framework-agnostic spreadsheet engine |
| `@b32nio/spindle-sheets-react` | React spreadsheet with canvas rendering |
| `@b32nio/spindle-slides-core` | Framework-agnostic presentation engine |
| `@b32nio/spindle-slides-react` | React slides editor with DOM rendering |
| `@b32nio/spindle-shared` | Shared utilities, types, and React UI |
| `@b32nio/spindle-io` | XLSX, DOCX and PPTX import/export (own XLSX and PPTX readers and writers on jszip + fast-xml-parser; docx for DOCX) |
| `@b32nio/spindle-transport-websocket` | WebSocket `CollabProvider` for real-time collaboration |

---

## 🤝 Real-Time Collaboration

Documents and spreadsheets sync live between users via Yjs CRDTs.

- **[Collaboration Guide](collaboration.md)** — `attachCollab`, transports, offline persistence, connection status, and an example encrypting provider

---

## 🔤 Fonts and privacy

By default the editors request web fonts from one host, the Spindle font mirror (`fonts.b32n.io`); choose another source, or `{ kind: 'local' }` for no font requests.

- **[Fonts Guide](fonts.md)** — the `fontSource` option (`local`, `css`, custom loader), the default mirror, and self-hosting

---

## 🖼️ Images and privacy

Inserting an image by URL is off unless the host passes `resolveImage`, and `uploadImage` hands a local file to your callback. `npm run check:network` scans the library for network APIs (`fetch`, `XMLHttpRequest`, `WebSocket` and the like), not for `<img src>`: an http(s) image already inside a document is loaded by the browser (see [images](images.md)).

- **[Images Guide](images.md)** — `resolveImage`, `uploadImage`, `maxImageBytes`

---

## 📥 Import loss report

Find out what an .xlsx / .docx / .pptx / .csv / .tsv import cannot preserve before it replaces the open document. The [compatibility page](compatibility.md) is generated from the fidelity harness and lists the corpus sizes, the loss counts per feature, the limits and the function list.

- **[Import Loss Guide](import-loss.md)** — `inspectWorkbookFile`, `inspectDocumentFile`, `ImportLossReport`
- **[Opening an .xlsx off the page's thread](import-worker.md)** — the worker that is the editor's default, `createImportWorker` (and its opt-out), the scan and the read in the worker, the model built in slices, the chunk protocol, `memoryBudget`, how the 200 ms bar and the memory are measured

---

## 💬 Comments

Comment threads on spreadsheet cells and document text — replies, resolve, and @-mentions.

- **[Comments Guide](comments.md)** — the comment model, cell/text anchoring, @-mentions, and the `onCommentEvent` notification callback

---

## 📄 Document Editor (Docs)

A document editor with page-based layout and line-level pagination.

### Documentation

- **[Overview](docs/overview.md)** - High-level tour of the two packages and design principles
- **[Architecture](docs/architecture.md)** - Core and React package internals, extension points
- **[Components](docs/components.md)** - Guide to the React components
- **[Data Structures](docs/data-structures.md)** - Type definitions and interfaces

### Quick Start

```typescript
import { DocumentImpl } from '@b32nio/spindle-docs-core';
import { DocumentProvider, DocumentEditor } from '@b32nio/spindle-docs-react';

// Create document
const doc = new DocumentImpl('doc_1', 'My Document');

function App() {
  return (
    <DocumentProvider document={doc}>
      <DocumentEditor showToolbar={true} showRuler={true} />
    </DocumentProvider>
  );
}
```

### Key Features

- **Page Layout**: Line-level pagination
- **Rich Text Editing**: formatting with ProseMirror-powered editing
- **Headers & Footers**: Dynamic fields (page numbers, date, title)
- **Tables**: with cell formatting
- **Images**: Block and inline images with resizing
- **Undo/Redo**: history

---

## 📊 Spreadsheet (Sheets)

A spreadsheet with canvas rendering.

### Documentation

- **[Overview](sheets/overview.md)** - High-level architecture and design principles
- **[Architecture](sheets/core/architecture.md)** - Workbook & Sheet models, sparse storage, and the React layer
- **[Rendering](sheets/core/rendering.md)** - Canvas rendering, drawing the visible range plus a small margin
- **[Formula Engine](sheets/core/formulas.md)** - Formula parser, dependency graph, 229 functions ([the list](sheets/core/functions.md))
- **[Features](sheets/core/features.md)** - Sorting, filtering, freeze panes
- **[Collaboration](sheets/core/collaboration.md)** - Sheet-specific real-time sync internals
- **[Components](sheets/components.md)** - All React components
- **[Data Structures](sheets/data-structures.md)** - Type definitions

### Quick Start

```typescript
import { WorkbookImpl } from '@b32nio/spindle-sheets-core';
import { WorkbookProvider, WorkbookCanvas } from '@b32nio/spindle-sheets-react';

// Create workbook
const workbook = new WorkbookImpl('workbook_1', 'My Workbook');

function App() {
  return (
    <WorkbookProvider workbook={workbook}>
      <WorkbookCanvas width={800} height={600} />
    </WorkbookProvider>
  );
}
```

### Key Features

- **Canvas Rendering**: the grid draws the visible range plus a small margin
- **Formula Engine**: 229 functions ([the list](sheets/core/functions.md)), dynamic arrays, topological recalculation, autocomplete
- **Sparse Storage**: only non-empty cells are stored
- **Freeze Panes**: Lock rows/columns while scrolling
- **Sorting & Filtering**: Column operations
- **CSV, TSV & XLSX Export/Import**: Data interchange, with Open / Download in the toolbar (`fileActions`)

See the [issue tracker](https://github.com/b32n/spindle/issues) for planned work.

---

## 🖼️ Presentations (Slides)

A collaborative presentation editor with DOM rendering, a scene/element model,
and present mode.

### Documentation

- **[Overview](slides/overview.md)** - High-level tour and design principles
- **[Architecture](slides/core/architecture.md)** - Scene model, geometry, and the React layer
- **[Collaboration](slides/core/collaboration.md)** - Slides-specific real-time sync
- **[Data Structures](slides/data-structures.md)** - Type definitions
- **[Components](slides/components.md)** - React components

### Quick Start

```typescript
import { DeckImpl } from '@b32nio/spindle-slides-core';
import { DeckProvider, SlidesEditor } from '@b32nio/spindle-slides-react';

// Create a deck
const deck = new DeckImpl('deck_1', 'My Deck');

function App() {
  return (
    <DeckProvider deck={deck}>
      <SlidesEditor />
    </DeckProvider>
  );
}
```

### Key Features

- **Element Model**: text, shapes (76 SVG presets), images, lines/connectors, and **tables**
- **Tables**: per-cell rich text, cell/row/column/range selection, paste a spreadsheet range as a table
- **Interactions**: drag/resize/rotate, smart-guide snapping, align/distribute, groups, z-order
- **Themes & Layouts**: symbolic PPTX color slots, layout gallery with placeholder materialization
- **Present Mode**: fullscreen 16:9, keyboard nav, cross-fade, and presenter view (timer, notes, next-slide preview)
- **Comments & Collaboration**: element-anchored threads and Yjs real-time sync

See the [issue tracker](https://github.com/b32n/spindle/issues) for planned work.

---

## Architecture Overview

```
spindle/
├── packages/
│   ├── docs-core/          # Document engine
│   │   ├── document.ts     # Document model
│   │   ├── blocks/         # Block types
│   │   └── prosemirror/    # PM integration
│   │
│   ├── docs-react/         # Document React components
│   │   ├── components/     # UI components
│   │   ├── context/        # React context
│   │   └── core/           # Layout engine
│   │
│   ├── sheets-core/        # Spreadsheet engine
│   │   ├── workbook.ts     # Workbook model
│   │   ├── canvas/         # Rendering
│   │   └── formula-parser/ # Formulas
│   │
│   ├── sheets-react/       # Spreadsheet React components
│   │   ├── components/     # UI components
│   │   └── context/        # React context
│   │
│   ├── slides-core/        # Presentation engine
│   │   ├── scene/          # Element/scene model
│   │   ├── theme/          # Themes & layouts
│   │   └── collab/         # Yjs collaboration
│   │
│   ├── slides-react/       # Slides React components
│   │   ├── components/     # UI components
│   │   └── interactions/   # Gestures & stores
│   │
│   ├── shared/             # Shared utilities + React UI
│   └── transport-websocket/ # WebSocket CollabProvider
│
├── examples/
│   ├── docs-demo/          # Document editor demo
│   ├── sheets-demo/        # Spreadsheet demo
│   ├── slides-demo/        # Presentation demo
│   └── collab-server/      # Local collaboration relay
│
└── documentation/          # This documentation
    ├── docs/               # Document editor docs
    ├── sheets/             # Spreadsheet docs
    └── slides/             # Presentation docs
```

---

## Design Principles

### Design choices
These are design choices; no benchmark is published for them.

- Canvas rendering for spreadsheets
- Virtual rendering for documents
- Sparse storage: cells are stored only where non-empty

### Framework-Agnostic Core
- Core packages work without React
- No other framework binding is provided
- Clear separation of concerns

### Type Safety
- TypeScript with strict mode

### Extending
- The ProseMirror schema and plugins of the document editor are exported (`docsSchema`, `createPlugins`, `createCommands` from `@b32nio/spindle-docs-core`)
- There is no registration API for formula functions or block types: new formula functions are added in the source (see Contributing)

---

## Development Setup

```bash
# Install dependencies
npm install

# Build all packages
npm run build

# Run tests
npm run test

# Type checking
npm run type-check

# Start dev server
npm run dev
```

---

## Examples

- **[Docs Demo](../examples/docs-demo/)** - A document editor
- **[Sheets Demo](../examples/sheets-demo/)** - A spreadsheet
- **[Slides Demo](../examples/slides-demo/)** - A presentation editor

---

## Contributing

- **[Extending the Library](sheets/contributing/extending.md)** - Add new features

---

**Last Updated**: July 2026  
**Version**: 0.4.1
