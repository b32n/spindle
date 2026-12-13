# Spindle Docs — Overview

Spindle Docs is a document editor library for React, with page-based layout and line-level pagination, and Open / Download of `.docx` files (what it keeps and what it loses is on the [compatibility page](../compatibility.md)).

## Architecture

The library is structured as two packages with a clear separation of concerns:

```mermaid
graph TD
    A[Spindle Docs] --> B[@b32nio/spindle-docs-core]
    A --> C[@b32nio/spindle-docs-react]
    B --> D[Document Model]
    B --> E[ProseMirror Integration]
    B --> F[Block Types]
    C --> G[TrueLayoutEditor]
    C --> H[Selection Overlay]
    C --> I[Input Bridge]
    C --> J[DOM Painter]
```

### Core Package (`@b32nio/spindle-docs-core`)

The framework-agnostic document engine:

- **Document model** — the root container with title, sections, and page configuration
- **ProseMirror integration** — schema, plugins, and editing commands
- **Block types** — paragraphs, headings, lists, tables, images, and more
- **True Layout paginator** — line-level pagination

### React Package (`@b32nio/spindle-docs-react`)

The React editor built on the core engine:

- **TrueLayoutEditor** — the paginated editing surface
- **Toolbar, ruler, and dialogs** — the document UI chrome
- **Selection overlay & input bridge** — the cursor and the text input over a hidden editor

## Design Principles

### Separation of Concerns

The core package does not depend on React and holds the document logic; the React package supplies the interface. This keeps the UI and the engine apart and lets the core be tested without a browser UI.

### Pagination

The paginator lays text out line by line:

- **Line-level pagination** — content flows across page boundaries
- **Live repagination** — the pages are laid out again after an edit
- **Headers and footers** — per-section configuration that survives layout

### Type Safety

TypeScript strict mode is on (`tsconfig.json`).

## Next Steps

- **[Architecture](architecture.md)** — core and React package internals, extension points, and implementation notes
- **[Component Reference](components.md)** — the React components and their props
- **[Data Structures](data-structures.md)** — the document model and type definitions
