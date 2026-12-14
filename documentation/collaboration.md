# Real-Time Collaboration

Spindle documents, spreadsheets, and slide decks can sync live between users.
The collaboration layer is built on [Yjs](https://yjs.dev) (a CRDT). You
connect a document with a small transport interface and an `attachCollab`
call; the handle `attachCollab` returns also exposes the `Y.Doc` itself
(`ydoc`, see below).

What the repository tests: the Playwright scenarios S-COL-01 to S-COL-08
(sheets), D-COL-01 to D-COL-07 and D-COL-10 to D-COL-14 (docs) and
SL-COL-01 to SL-COL-07 (slides) in `e2e/*/collab.spec.ts` and
`e2e/docs/revisions-collab.spec.ts` (two browsers in one room: edits appear on
the other side; for the sheets, separate rooms are isolated (S-COL-07); for the
slides, concurrent moves of different elements converge (SL-COL-06); the
scenario table in `docs/testing/scenarios.md` lists what each id covers), and the unit tests in each core's `src/collab/` folder. Those are the evidence; nothing here is a proof of the
merge rules beyond them.

## Design in one paragraph

Every collaborative session has a **Y.Doc** (the shared state, a Yjs CRDT)
and a **`CollabProvider`** (a transport that moves opaque bytes
between peers). The library owns the Y.Doc; you supply the provider. The
provider never inspects payloads, so a host can wrap a provider to encrypt
them (see [An example encrypting provider](#an-example-encrypting-provider)).

```
DocumentImpl / WorkbookImpl
        │  attachCollab(provider, identity, options)
        ▼
   Y.Doc  ⇄  CollabProvider  ⇄  (network / memory / encryption wrapper)
        │
        ├── 'doc'        channel — durable state (Yjs sync protocol)
        └── 'awareness'  channel — ephemeral presence (cursors, selections)
```

## Quick start

```ts
import { WorkbookImpl } from '@b32nio/spindle-sheets-core';
import { WebSocketProvider } from '@b32nio/spindle-transport-websocket';

const workbook = new WorkbookImpl('wb_1', 'Quarterly Plan');
workbook.setData(savedJson); // your persisted WorkbookData

const provider = new WebSocketProvider({ url: 'wss://collab.example.com' });

await workbook.attachCollab(
  provider,
  { userId: 'u_42', displayName: 'Bharat', color: '#4ecdc4' },
  { roomId: 'quarterly-plan' },
);
```

Documents are identical — `new DocumentImpl()`, `document.setData(...)`,
`document.attachCollab(provider, identity, options)`.

`attachCollab` returns a **handle** (`{ ydoc, awareness, undoManager,
detach, ... }`). Call `detach()` when the session ends. The React editors
(`<WorkbookCanvas>`, `<DocumentEditor>`) pick the handle up automatically
via `getCollabHandle()` — remote cursors and selections render with no
extra wiring.

## The `CollabProvider` interface

```ts
interface CollabProvider {
  connect(roomId: string): Promise<void>;
  disconnect(): void;
  send(channel: 'doc' | 'awareness', payload: Uint8Array): void;
  onMessage(channel: 'doc' | 'awareness', handler): () => void;
  // optional:
  getStatus?(): 'connecting' | 'connected' | 'offline';
  onStatusChange?(handler): () => void;
}
```

That is the entire contract. Anything that can shuttle `Uint8Array`s
between peers can be a provider.

### Provided transports

| Provider | Package | Use |
|---|---|---|
| `InMemoryProvider` | `@b32nio/spindle-shared` | Tests / in-process demos. Rooms are a module-level registry. |
| `WebSocketProvider` | `@b32nio/spindle-transport-websocket` | Real cross-tab / cross-machine sync via a relay server. |

A reference relay server lives in `examples/collab-server` — a dumb
per-room broadcast hub. **It has no auth or persistence by design.** A
production deployment supplies those (see that folder's README).

## Offline persistence

Pass `persistenceKey` to mirror the Y.Doc into the browser's IndexedDB:

```ts
await workbook.attachCollab(provider, identity, {
  roomId: 'quarterly-plan',
  persistenceKey: 'wb:quarterly-plan',
});
```

On the next attach the Y.Doc is restored from IndexedDB *before* deciding
whether to hydrate from `setData` — so edits survive a refresh or an
offline period, and reconcile with peers on reconnect. Browser-only;
leave it unset for server-side rendering.

## Connection status

```ts
const off = provider.onStatusChange?.((status) => {
  // 'connecting' | 'connected' | 'offline'
  updateBadge(status);
});
```

`WebSocketProvider` reports status across its exponential-backoff
reconnect cycle. The demos render this as a colored dot in the header.

## What syncs and what doesn't

| Kind | Examples | Where it lives |
|---|---|---|
| **Document state** (shared) | cells, formulas, row/col structure, styles, block content, sheet existence & names | the Y.Doc |
| **Presence** (ephemeral) | a user's cursor / cell selection | the `awareness` channel |
| **View state** (per-user, local) | which sheet is active, scroll position, zoom | never synced |

If two users would reasonably want different values for something at the
same time, it's view state — keep it local.

## An example encrypting provider

A `CollabProvider` only ever handles opaque `Uint8Array` payloads, and the
relay passes them on without reading them (see the `connect` comment in
`packages/shared/src/collaboration/types.ts`). A host that encrypts before
`send` and decrypts in `onMessage` therefore keeps the relay from reading
the content it carries.

The packages do **not** ship an encrypting provider, and the example below
is **not tested**: it is a sketch using the WebCrypto AES-GCM primitives
that browsers provide, to adapt and review before any use. Key derivation,
exchange, and rotation are application concerns.

### `EncryptingProvider`

```ts
import type {
  CollabChannel,
  CollabMessageHandler,
  CollabProvider,
  CollabStatus,
  CollabStatusHandler,
} from '@b32nio/spindle-shared';

/**
 * Wraps any CollabProvider, encrypting every payload with AES-GCM before
 * it leaves the process and decrypting every payload on the way in.
 *
 * Wire frame produced: [ 12-byte random IV | ciphertext+tag ].
 *
 * send() and the inbound handler are async (WebCrypto is async), so each
 * direction is funneled through a promise chain to preserve ordering.
 * Yjs tolerates reordering, but in-order delivery keeps behavior obvious.
 */
export class EncryptingProvider implements CollabProvider {
  private sendChain: Promise<unknown> = Promise.resolve();

  constructor(
    private readonly inner: CollabProvider,
    private readonly key: CryptoKey, // an AES-GCM CryptoKey, 128 or 256-bit
  ) {}

  connect(roomId: string): Promise<void> {
    return this.inner.connect(roomId);
  }

  disconnect(): void {
    this.inner.disconnect();
  }

  getStatus(): CollabStatus | undefined {
    return this.inner.getStatus?.();
  }

  onStatusChange(handler: CollabStatusHandler): () => void {
    return this.inner.onStatusChange?.(handler) ?? (() => {});
  }

  send(channel: CollabChannel, payload: Uint8Array): void {
    // Serialize encrypts so frames leave in the order send() was called.
    this.sendChain = this.sendChain
      .then(async () => {
        const iv = crypto.getRandomValues(new Uint8Array(12));
        const ct = await crypto.subtle.encrypt(
          { name: 'AES-GCM', iv },
          this.key,
          payload,
        );
        const framed = new Uint8Array(12 + ct.byteLength);
        framed.set(iv, 0);
        framed.set(new Uint8Array(ct), 12);
        this.inner.send(channel, framed);
      })
      .catch((err) => {
        console.error('[EncryptingProvider] encrypt failed:', err);
      });
  }

  onMessage(channel: CollabChannel, handler: CollabMessageHandler): () => void {
    let recvChain: Promise<unknown> = Promise.resolve();
    return this.inner.onMessage(channel, (framed, from) => {
      recvChain = recvChain
        .then(async () => {
          if (framed.length < 13) return; // too short to contain IV + tag
          const iv = framed.slice(0, 12);
          const ct = framed.slice(12);
          const pt = await crypto.subtle.decrypt(
            { name: 'AES-GCM', iv },
            this.key,
            ct,
          );
          handler(new Uint8Array(pt), from);
        })
        .catch((err) => {
          // A decrypt failure means a wrong key or a tampered frame —
          // drop it rather than crashing the session.
          console.error('[EncryptingProvider] decrypt failed:', err);
        });
    });
  }
}
```

### Using it

```ts
// Derive a key however your app manages secrets. A passphrase example:
async function deriveKey(passphrase: string, salt: Uint8Array) {
  const base = await crypto.subtle.importKey(
    'raw',
    new TextEncoder().encode(passphrase),
    'PBKDF2',
    false,
    ['deriveKey'],
  );
  return crypto.subtle.deriveKey(
    { name: 'PBKDF2', salt, iterations: 200_000, hash: 'SHA-256' },
    base,
    { name: 'AES-GCM', length: 256 },
    false,
    ['encrypt', 'decrypt'],
  );
}

const key = await deriveKey(userPassphrase, perDocumentSalt);
const provider = new EncryptingProvider(
  new WebSocketProvider({ url: 'wss://collab.example.com' }),
  key,
);
await workbook.attachCollab(provider, identity, { roomId: 'quarterly-plan' });
```

### Key management is yours

The example covers only encryption of the payloads in transit. These parts
remain the application's responsibility:

- **Key derivation** — from a passphrase (as above), or a per-document key
  unwrapped from the user's key.
- **Key exchange** — how a second user obtains the document key (key
  wrapping with each member's public key, an invite link fragment, etc.).
- **Rotation & membership** — revoking access means re-keying.

Awareness payloads (cursors) flow through the same wrapper, so presence
is encrypted too, since a cursor position can leak structure.

## Undo / redo

When collab is attached, undo/redo route through Yjs's `UndoManager`
(exposed on the handle as `undoManager`). Each user undoes **their own**
edits, and the inverse operations broadcast to peers like any other edit.
`workbook.undo()` / `document.undo()` do the right thing automatically.

## Known limitations (v1)

- **Multi-section documents attach.** The shared document carries every
  section (a `section_break` node ends each section but the last, and
  `sectionsMeta` holds each section's page setup, header and footer) and the
  editor shows them section by section. A section's setup is read from the
  local document, so changing page setup in one client is not propagated to
  peers yet; the Insert → Section break UI comes with the section editing work.
- **Content the shared layout cannot hold blocks attach.** `getCollabBlockers(document)`
  lists it (no sections, two sections with one id, block or inline types this
  version does not know) and `attachCollab` rejects with a `CollabBlockedError`
  carrying that list, instead of silently dropping it. The list is empty for
  every document the importers produce today.
- **Slides: version gate and blockers.** A slides room records the layout version in `meta.schemaVersion`
  (a room without the key reads as 1, so existing rooms keep working). `attachCollab` refuses a room written by a
  newer client with a `CollabSchemaVersionError` that names both versions, before it seeds or edits anything.
  `getCollabBlockers(deck)` and `CollabBlockedError` mirror the documents API; the list is empty today, and a later
  deck construct either gets its own Y keys or registers a blocker. Version 4 added layout `elements`, `textStyles` and
  `masterName` (inside the `meta.layouts` JSON, last writer wins: two users editing layouts at the same moment keep one
  edit) and the per-slide `hidden` key. Version 5 added the shape presets of the preset geometry library and
  `unknown:<prst>` shapes (inside the element `props` JSON). Version 6 added nested groups: an element map carries a
  `parentGroupId` key beside `groupId`, so a v5 client (which would flatten the nesting) refuses a v6 room. Version 7 added elbow and curved
  connectors: a line's `props` carry `connector` and `adjustments`, so a v6 client (which would draw them straight)
  refuses a v7 room. Version 8 added custom geometry: a shape's `props` carry `shape: 'path'` and `path`, so a v7 client
  (which would draw a plain rectangle) refuses a v8 room. Version 9 added table merges and per-cell borders (`gridSpan`, `rowSpan`,
  `hMerge`, `vMerge`, `borders` on the cells, `styleFlags` on the table, all inside the element `props` JSON), so a v8 client
  (which would draw covered cells and ignore the spans) refuses a v9 room. A table's cells, text included, are one
  `props` JSON value: two users editing cells of one table at the same moment keep one edit (last writer wins; the
  text is not CRDT-merged). That limit predates version 9 and is unchanged. Version 10 added opaque content from an imported PPTX:
  elements with `type: 'opaque'` (a chart, SmartArt diagram, OLE object, clip or ink kept but not editable, drawn as a labelled
  placeholder; a chart is drawn read-only where its cache is usable), a `pptxId` in an element's `props`, a per-slide `opaque` key (the transition and timing XML; deleting a shape
  prunes the timing that animates it), and a top-level `opaqueParts` map from hash to part (content-addressed, so a part is
  carried once however many elements refer to it, and every entry a peer sends is re-hashed against its key before it is
  used). A v9 client would draw nothing for such an element and leave the timing pointing at a deleted shape, so it refuses a v10 room.
- **Sheets: version gate and blockers.** A sheets room records the layout version in `meta.schemaVersion`
  (a room without the key reads as 1, so existing rooms keep working). `attachCollab` refuses a room written by a
  newer client with a `CollabSchemaVersionError` that names both versions, before it seeds or edits anything.
  `getCollabBlockers(workbook)` and `CollabBlockedError` mirror the documents and slides API; the list is empty
  today, and a later workbook construct either gets its own Y keys or registers a blocker. Version 2 added the formula
  interchange marks on a cell's JSON: `cachedOnly: true` (an imported formula the engine cannot evaluate: `formula` is the
  file's text and `value` the result the file saved; no client recalculates it) and `arraySpan` (`{ rows, cols, spill? }`, the extent
  of an array formula; `spill: true` marks a dynamic-array one). A v1 client would recalculate such a cell to `#NAME?` and drop the marks on its next write, so it
  refuses a v2 room. The marks live in the cell JSON, which is last writer wins per cell like the rest of the cell; the
  spilled cells of an evaluable array formula are not stored (every client re-evaluates the anchor), the plain result cells
  of a cached-only array formula are ordinary cells. An insert or delete of rows or columns rewrites the references in a cached-only
  cell's `formula` text, so the structural edit writes that cell as well (the new text is its new value, last writer wins like any other). An imported workbook shows the file's saved results on the client that
  imported it; a client that joins the room recalculates the formulas the engine can evaluate (cached-only cells are the same
  everywhere). Version 3 (S6) added the default format of a column or row (`{ styleId?, formatId? }`, so a cell typed there starts with it) as flat keys of the
  sheet's existing `meta` Y map, `colFormat:<colId>` and `rowFormat:<rowId>`, and the style fields `underlineKind`, `strikethrough`, `indent`,
  `shrinkToFit`, `fillPattern`, `patternColor` and `border*Kind`. A v2 client is blind to the column and row formats (it only sets individual `meta` keys, so it neither
  reads nor removes the `colFormat:`/`rowFormat:` ones: they are not dropped, but its users would never see or keep them, and a cell typed in a formatted column would start without the format, so two clients would disagree on what a new cell looks like), and
  it has no code for the new style fields either. The schema gate refuses it for that reason (silently diverging looks, not lost data): a v3 client raises `meta.schemaVersion` to 3 when it joins a room and before it writes its first format, and a v2 client
  is refused from then on (a v2 client already in the room keeps editing: it is refused when it next joins). The formats are flat keys of a map every
  sheet already has (no nested map is created lazily, which would lose one of two first writes made at the same time), so two clients setting
  formats on a room written before version 3 at the same time both keep theirs; two writes of the same column's format are last writer wins per
  key, and all clients converge. The styles and number formats they name travel in the shared pools like a cell's. Style and format ids are
  allocated per client, so two clients that create different styles at the same moment can pick the same id (the same limit applies to cells).
  Version 4 (S7) added the sheet and workbook properties as flat keys of maps every room already has: in each sheet's `meta` map `visibility` (`hidden` or
  `veryHidden`; absent is visible), `tabColor` (`#rrggbb`), `zoom` (10 to 400) and `rtl`, and in the workbook's `meta` map `date1904` and `calcSettings`
  (the `calcPr` fields). A v3 client would show a hidden sheet as a tab and read the dates of a 1904 workbook in the wrong system, so a v4 client raises
  `meta.schemaVersion` to 4 when it joins and before its first write of one of these keys, and a v3 client is refused from then on (one already in the
  room keeps editing until it next joins). Two clients writing the first properties of a version 3 room at the same time both keep theirs (no nested map is
  created lazily); two writes of the same key are last writer wins. Every value read from the room is validated (a state outside `visible|hidden|veryHidden`,
  a colour that is not `#rrggbb`, a zoom outside 10 to 400 or not a number, a `calcSettings` field outside its range) and dropped otherwise. A room in which peers
  have hidden every sheet at once shows the first one: a workbook always has a sheet to show. The date system and the calculation settings are not part of
  the collaborative undo stack (the visibility, tab colour, zoom and `rtl` of a sheet are).
  Version 5 (S8) added defined names: the workbook has a top-level `names` Y.Map (like `threads`, every peer has the type and none creates it lazily) with one flat key
  per name, `w:<NAME>` for the workbook and `s:<sheetId>:<NAME>` for a name local to a sheet (`<NAME>` in upper case, the fold sheet names use, so two peers adding
  `Rate` and `RATE` write the same key: last writer wins and all converge), and as value `{ name, scope?, refersTo, hidden?, comment? }`; `refersTo` is the text of the
  definition, and every peer reads it again when it loads (names hold no ids that peers must share). A v4 client would evaluate a formula that uses a name to `#NAME?`,
  write the cell back with that result and export the workbook without its names, so a v5 client stamps `meta.schemaVersion` 5 when it joins and in the same transaction as
  its first write of a name, and a v4 client is refused from then on. The map is under the collaborative undo manager. Deleting a sheet removes the names local to it and
  rewrites the other names that referred to it to `#REF!` in one transaction; inserting or deleting rows and renaming a sheet rewrite the text of the names that follow. Every
  value read from the room is validated (a valid name, the key its own name and scope give, a text definition of at most 8,192 characters, a scope that is a sheet of the
  workbook), at most 20,000 names are read (in key order, the same on every peer), and the text of definitions read is bounded; anything else is left out.
  A name is read again from its text on every peer, so a rename of a sheet and a name added at the same moment that uses the old sheet name converge on `#REF!` in either order of arrival (the room keeps the text, every peer derives the same: a reference to a sheet that is not in the workbook is `#REF!`, and a formula that uses the name shows `#REF!` too); a rename that writes the name's own key at the same time as an edit of that name is last-writer-wins, and converges. A sheet deleted while another peer adds a name local to it leaves the key `s:<sheetId>:<NAME>` in the room (nobody reads it: its sheet is gone); it is removed by the next write of a name by any peer and when a client joins (under the seed origin, out of the undo stack; peers that both remove it converge, nothing is created). The races are tested in both orders of arrival (`names-collab.test.ts`).
- **Sheets: kept content (schema 7, S15).** What the workbook keeps as written (drawings, pivot tables, page setup, custom XML...: see `import-loss.md`) is in the room as: a top-level `opaqueParts` Y.Map (hash to the part, `encodeOpaqueEntry`: content type and bytes; only ever added to, outside the undo scope, a part used twice carried once), the flat key `opaque` of the workbook's `meta` (the graph of kept parts with their relationships and the workbook's own kept elements, JSON) and the flat key `opaque` of each sheet's `meta` (the sheet's elements and its page breaks and ignored errors anchored by stable row and column ids, JSON). No nested map is created lazily. A v6 client would not read any of it and would save the file without it, so it must not join: a v7 client stamps the version when it attaches and in the transaction that seeds a room, and a v6 client is refused from then on (`CollabSchemaVersionError`). The content is written when the room is seeded (or when a file replaces the room, below); a structural edit never rewrites it: an insert or a delete moves the page breaks, the ignored-error ranges and every plain range inside the kept text (`anchors` of a sheet's elements, `partAnchors` of the workbook's graph: the ids of the rows and columns at the corners of each range and where it stands in its text) because they are ids, so the text stays the same bytes on every peer. What a structural edit writes is two small things, each its own key of the sheet's meta, so two peers editing at once never overwrite each other: a count, the flat key `opaqueEdits` (a whole number, bounded, written in the same transaction as the order maps, stamped 7 before the first write, outside the content, so it is undone with the edit), and, for a delete, the HEIRS of each deleted line that a kept range stands on at a corner: the flat keys `keptHeir:r:<id>` and `keptHeir:c:<id>` (`{ a, b }`: up to 8 lines after the deleted block, nearest first, and up to 8 before it, as ids, bounded at 4,096 corners a sheet, rebuilt from whatever a peer wrote). The heirs are written in a transaction of their own just before the delete, under an origin the undo manager does not track, so an undo of the delete leaves them (they matter again if another peer's delete of the next line kept the corner's line out of the order maps) and a peer that has the delete has them. A range is never edited: where a corner is NOW is worked out each time it is read (the export, the indicator, a late joiner, a reload), from the converged order maps and the heirs: a corner whose line is gone is the first of its heirs that stays (a top or left corner looks at the lines after the block, a bottom or right corner at the ones before it; an heir that is gone follows its own heirs, bounded), so the range shrinks onto the lines that stay as a range of the sheet does in Excel (Excel is not the oracle here; nothing of this is verified in Excel), and the result is a pure function of the shared state, whatever the order two peers' deletes arrived in (tested: adjacent columns and rows at every kind of corner, both release orders, three peers, a delete with an insert, a late joiner, an undo and a redo, with the expected ranges derived from the grid the peers converged on). A delete of any size by one peer is exact (the heirs are the lines after the whole block), later deletes next to a corner keep its heirs full, and several deletes by different peers at the same moment are exact up to 8 lines. A range of which nothing stays (every column of it deleted, or a corner with no heir that stays) is kept where the file had it and told (`xlsx.package.keptAnchor`, from the order maps and the count, which every peer and a late joiner has, never from a flag of one peer). Concurrent structural edits themselves are the existing rule: a sheet's order maps are one value rewritten whole by the peer that edits them, so of two edits at once the grid is made of both in part (the same on every peer, which one wins a key is the document's choice), and the kept ranges are what that grid says; a range cannot be better than the grid it follows. Two lines at one index (two edits at once, or an undo of an edit that another peer edited after it) are told apart by the code units of their ids, never by `localeCompare` (its collation follows the ICU of the runtime), and the grid holds one of them, so the grid is the same on every peer whatever runtime it runs on; a corner that is not in the grid is told as deleted when a delete of it left its heirs (`keptHeir:` keys), and otherwise as **no longer in the sheet** (its own `keptAnchor` reason codes `absent` and `absentDropped`: "none of them was deleted: two peers changed the same place at once, and the order of the lines kept one change"), never as deleted when nobody deleted it; a sparkline whose cell's column is not in the grid is not written and told the same way. What is the same on every peer is the STATE (the grid, the heirs, and so the ranges every peer writes and tells), not the OUTCOME of two operations made at once: an insert and a delete at the same index by two peers, in either release order and with random ids, can leave different kept ranges (all six sparklines of `sparklines.xlsx` not written, or a data range `C2:F2` or `B2:D2`), and a column of CELL values can vanish with them (row 2 reading `North,20,_,30`), because the order maps that hold the lines are the existing hole of S9 (a sheet's order maps are one value rewritten whole, and of two edits at the same index one change is lost); the peers always agree with each other, and what a kept range could not follow is told, never lost silently. The loss of a column of cell values is that hole, not S15's, and is in `documentation/sheets/TODO.md`. Tested: an undo of either of two deletes next to each other, sequential or at once in both release orders, with a third peer and a late joiner, the export on every peer equal to the range the converged order maps and the heirs give, three random-id rounds each. A peer that joins a version 6 room that has it stamps 7 in either order (tested, both release orders). Every part a peer wrote is verified against its SHA-256 before the workbook holds it (asynchronously: the parts arrive after the graph, and a host without SubtleCrypto joins without them, the export then says so), one over 16 MiB or past 64 MiB in all is not loaded, and every value read from `meta` is rebuilt by `sanitizeWorkbookOpaque` / `sanitizeSheetOpaque` (nothing is spread; `__proto__`, non-strings and huge counts tested). The total mirrored into the room is bounded by the room's caps (`maxOpaquePartBytes` 16 MiB, `maxOpaqueTotalBytes` 64 MiB, `maxOpaqueParts` 10,000, the import's defaults): with the default limits an element over them is not kept and is a counted `xlsx.package.sizeLimit` loss; a host that raised the import limits above them does not change what a peer holds, so the caps are authoritative at the open (`capPartsForRoom` in `_mirrorLoadToRoom`): a part over them is not written to the room, the report of the open counts it (its own `xlsx.package.sizeLimit` item, with the names and bytes), and a peer's export says a part its copy lacks was left out of the shared workbook; `getCollabBlockers` has no entry for it (the opener's model may hold it until the next change by another peer, which makes the room's content the workbook's). A file opened into a workbook that is already in a room replaces the room's whole document (`replaceYDocFromData`, called by `importFromXlsx` and the .csv open through `WorkbookImpl._mirrorLoadToRoom`): in ONE transaction, under an origin the undo manager does not track (the opener's undo stack is cleared, and every peer's when it sees the replacement: a replacement is not undoable), the opened workbook is written with the same code that seeds a room (`hydrateYDocFromData`: the sheets with their ids, cells, names, notes, kept content, the schema 7 stamp, which is idempotent) under a NEW GENERATION: the flat key `generation` of the base `meta` map (`{ n, id }`: n is one more than the generation the opener had seen, id a random tiebreak; validated on every read, anything else is generation 0) names the roots that hold the room's content (`sheets@<n>.<id>`, `names@...`, and so on for the eight roots of the workbook; generation 0 is the plain names, so a room that was never replaced is as before), and the roots of every other generation are emptied in the same transaction. Readers and writers resolve the roots of the current generation on each use (`getWorkbookYTypes`), the undo manager and the parts observer of each peer follow the key when it changes. The room holds the sheets the kept content is anchored to and every peer's export keeps it. Flat keys only; no nested map is created lazily; Yjs cannot remove a root name, so each replacement leaves the eight root names of its generation (with their emptied content, about 0.3 KB) in the shared document on every peer: measured over 256 replacements of a one-cell workbook as 0.9 KB to 70.8 KB of state and 2,049 root names (60 replacements of a larger workbook: 27 KB to 70 KB, 489 names), so a room can be replaced 256 times (`MAX_ROOM_GENERATIONS`) and the 257th open is refused before anything is read or changed (an error with `code` `room-generation-limit`; tested, also for a .csv); the parts of the new content are all written again under the new generation (the room never holds the old content's parts beside them, so `opaqueParts` of a generation is only added to by edits). A peer that sees the generation change starts a new verified store, drops the parts the new content does not have and verifies the new ones against their hashes (the caps count what the room holds now, tested; a read that was in flight is dropped). The import dialog says before the file is opened that the shared workbook is replaced for everyone (`xlsx.package.roomReplaced`). Two peers that open different files at the same moment: exactly ONE of the two wins, the same one on every peer, and the other file's content and any edit made against the old content in the meantime (a sheet a third peer added, a name, a note) are replaced, not merged: both write the same `generation` key, the document keeps one value, and what the other wrote sits in roots nobody reads (emptied by every peer that sees the switch). A peer that edits after it has seen the new generation keeps its edit. Tested (both release orders, with a third peer adding a sheet at the same moment, a late joiner, a peer that reloads, the export of the converged room equals the winner's file alone, with no invalid part). Which of the two wins is the document's last-writer choice for the key, not the one that opened first. Measured on the head (InMemoryProvider, one process, median of 3; the wire cost of an edit is its Y update, 100 bytes with or without kept content): seed 4 ms for 1 MiB, 50 ms for 16 MiB, 142 to 166 ms for 64 MiB, 63 ms for 10,000 parts of 100 bytes; Y state as large as the parts (64.0 MiB for 64 MiB, 3.0 MiB for 10,000 small parts); a late joiner has everything (parts verified) after 9, 54, 174 to 225 and 301 ms; one edit shows on a peer after 0.2 to 0.4 ms with up to 64 MiB of parts (the parts are not read again) and after 13 ms with 10,000 parts (the graph is rebuilt on each change). Measured for the open of a file in a room (Node 24.22.1, InMemoryProvider, one process, median of 3; round 2, `measure-open`): replacing the room takes 1 ms with no kept content, 7 ms for 1 MiB, 84 ms for 16 MiB (one part) and 185 to 207 ms for 64 MiB, 156 ms for 10,000 parts of 100 bytes; the update sent is the size of the parts (64.0 MiB for 64 MiB, 3.0 MiB for 10,000 small parts), a peer has the file with its parts verified 2, 12, 71 to 78 and 226 ms after; the Y state is as large as the parts; a late joiner has everything after 10, 58, 158 to 194 and 312 ms; one cell edit shows on a peer after 0.3 to 0.9 ms (28.8 ms with 10,000 parts: the graph is rebuilt on each change). The caps are unchanged. The caps stay at the import's (16 MiB a part, 64 MiB in all, 10,000 parts): the numbers do not ask for lower ones, and the cost that grows with the content is the seed and the join, once. The parts of a deleted sheet stay in `opaqueParts` until a file open replaces the room (within a generation parts are only ever added); the wire cost of a replacement includes the parts of the new content again, also the ones the old content had; undo and redo restore a structural edit, with the ranges, and do not touch the content itself.
- **Sheets: objects on the grid (schema 8, S16).** The objects of a sheet's kept drawing (pictures, charts, shapes, text boxes, controls) are flat keys of the sheet's `meta`: `object:<id>` (one object, the id a zero-padded number so the keys sort in the order the objects are drawn: kind, anchor in the stable ids of rows and columns with offsets, size, name, alternative text, the kept parts it names by name and hash, the verdict on its picture, its crop, and the places in the drawing's text its corners are written at) and `objectsRest` (how many anchors of the drawing are not objects: 0 means the drawing was read and nothing is left over, a missing key that it was never read, as in a v7 room, and all of it stays where the file had it; a peer's value is read only as a whole number from 0 up to a bound). No nested map is created lazily. A v7 client would not read them, and would write the drawing back with the anchors where the file had them whatever the rows and columns did, so it must not join: a v8 client stamps the version when it attaches, in the transaction that seeds or replaces a room (`replaceYDocFromData`) and before it writes an object again, and a v7 client is refused from then on. An object is written when a file is opened (it is under the room's generation like the rest of the content: a file opened at the same moment as another leaves exactly one of the two whole) and again only to follow a sort (a sort exchanges the ids of rows and an object is a place), never edited in place; where it is now is read from the order maps and the heirs of deleted corners (the S15 keys `keptHeir:*`), so an insert, a delete, a resize and a hidden row need no write and two peers cannot lose each other's edits. What a two-cell anchor does when cells change under it is a function of its `editAs` (kept in the object, read as the file gave it): `twoCell` follows both corners, `oneCell` follows its top left corner and keeps the extent in distance the file gave, `absolute` keeps the distance from the top left of the sheet the file gave: both are worked out when read from the order maps and the heights and widths of the rows and columns (shared by every peer: `rowHeights`, `colWidths`, the hidden sets), so a row or column inserted, deleted, hidden or resized gives the same corners on every peer whatever the order the edits arrive in (the fuzz in `objects-collab.test.ts` makes random concurrent edits of all those kinds on two peers, in both release orders, and compares the corners and the written drawing with a late joiner's); the distance is a field of the anchor (`box`, written with the object when a file is opened, rebuilt on read) and nothing else is written or agreed for any of them. Every value read from the room is rebuilt (`sanitizeSheetObject`: the id must be the key's, kinds, anchors, corners, spans and sizes validated, at most 20,000 objects a sheet read, in the order of the keys by code unit so every peer reads the same ones; a span must be a corner element, `from` for the top left and `to` for the bottom right, with any prefix, or the object is not read, and the export writes only over such an element); the page draws a picture only after reading its format again from the bytes. `getCollabBlockers` lists `collab.objectsOverCap` (over 20,000 objects) and `collab.keptPartsOverCap` (kept parts over what a room carries); a file opened into a room is cut to the caps instead and says so (`xlsx.package.sizeLimit`). **Size:** a room at the 20,000-object cap holds about 26.5 MB of Y state (about 2.6 MB for each 2,000 objects, measured in the S16 review), so the first sync of a joiner is that size; one `insertRows` writes about 293 bytes, because the objects are not rewritten per edit.
- **Sheets: conditional formatting (schema 9, S17).** The conditional format rules of a sheet are flat keys of the sheet's `meta`: `cf:<id>` (one rule, the id `r00001`, `r00002`... in the order of the file so the keys sort in that order: its kind and the fields of that kind, its ranges in the stable ids of rows and columns, its priority, its differential format, and its formulas as trees in stable ids with the file's text beside them). No nested map is created lazily. A v8 client would not read them: it would draw no conditional format, its export would leave the rules out of the file it saves, and a delete of rows by it would leave the ids in the formulas of the rules where they were, so it must not join: a v9 client stamps the version when it attaches, in the transaction that seeds or replaces a room (`replaceYDocFromData`) and before it writes a rule again, and a v8 client is refused from then on; a v8 room loads (it has no rules). A rule is written when a file is opened (under the room's generation like the rest of the content: a file opened at the same moment as another leaves exactly one of the two whole, and the keys of the rules that were there are gone with the old generation), and again only to follow an edit of what its formulas name (a delete of rows or columns that a formula's range ends in, a rename or a delete of a sheet a formula names) or a sort (a sort exchanges the ids of rows and a rule is a place: the ids at its corners and at its anchor, and the row ids inside its formulas, are the ids now at those places, written in the transaction of the sort), or a delete of the row or column a relative reference of its formulas is on (the reference moves to the line that takes its place), never edited in place by anything else: where its ranges are now is read from the order maps and the heirs of deleted corners (the S15 keys `keptHeir:*`), so an insert, a delete, a resize and a hidden row need no write of them and two peers cannot lose each other's edits. A rule has its anchor (`anchor`: the ids of the row and column of the cell its formulas are relative to, taken once when a file is opened, registered as a heir corner like the corners of its ranges, so its place is the same on every peer after a delete). A rule is one value, so two peers rewriting the formulas of the same rule at once keep the last write (as two peers writing the same cell do; the ids a lost write held that the other peer deleted read as `#REF!`), and two peers rewriting different rules keep both. **Known limit (unowned: no later plan entry covers it; `documentation/sheets/TODO.md`, Open items):** when two peers delete, at the same moment, lines that each hold an id of the same rule's formulas, the two rewrites are each made from the rule the peer had, and the last write of the key wins: the formula keeps the other peer's retarget of a range or of a reference and not its own, so it may read a different (or a deleted) line than a single peer deleting both would give. Every peer converges to the same rule, and the text is order dependent; this is not redesigned. Every value read from the room is rebuilt (`sanitizeCfRule`: the id must be the key's, every enumeration checked against the file format's lists, every number finite and in range, every colour `#rrggbb`, ranges at most 1,024 for a rule and 50,000 for a sheet, formula text at most 2,048 characters, every tree rebuilt by `sanitizeStableAst`: node types and operators from lists, function names from the engine's catalog, ids bounded, at most 256 nodes and 32 levels, nothing spread; a tree that is not valid is dropped and the rule is kept with its text, not applied; at most 5,000 rules a sheet and 20,000 over the room are read, in the order of the keys by code unit so every peer reads the same ones). `getCollabBlockers` lists `collab.cfRulesOverCap` (over 20,000 rules) and `collab.cfRawOverCap` (the original text the rules keep, over 8 Mi characters in all: `MAX_CF_RAW_ROOM`, the import limit `maxCfRawChars`); a file opened into a room is cut to the caps instead (the first rules of each sheet that fit both, in the order of the sheets) and says so (`xlsx.package.sizeLimit`).
- **Sheets: data validation (schema 10, S18).** The data validation rules of a sheet are flat keys of the sheet's `meta`: `dv:<id>` (one rule, the id `v00001`, `v00002`... in the order of the file so the keys sort in that order, and the first by id is the rule of a cell that two cover: its type and operator, its ranges in the stable ids of rows and columns, its bounds or list source as formulas in stable ids with the file's text beside them, or the items of a list typed in, its flags, messages and error style) and `dvSettings` (the attributes of the file's `dataValidations` element beside its list). No nested map is created lazily. A v9 client would not read them: it would judge no entry and offer no list, its export would leave the rules out of the file it saves, and a delete of rows by it would leave the ids in the formulas of the rules where they were, so it must not join: a v10 client stamps the version when it attaches, in the transaction that seeds or replaces a room (`replaceYDocFromData`) and before it writes a rule again, and a v9 client is refused from then on; a v9 room loads (it has no rules). The rules are written, kept in place, rewritten and shifted exactly as the conditional format rules are (`documentation/sheets/data-validation.md`): when a file is opened under the room's generation, again only to follow an edit of what the formulas name (a delete of rows or columns that a formula's range ends in or a relative reference is on, a rename or delete of a sheet) or a sort, never edited in place by anything else; where the ranges are now is read from the order maps and the heirs of deleted corners (the S15 keys `keptHeir:*`), and the anchor is registered as a heir corner. A rule is one value, so two peers rewriting the formulas of the same rule at once keep the last write and two peers rewriting different rules keep both (the same known limit as the conditional formats', unowned, `documentation/sheets/TODO.md`). Every value read from the room is rebuilt (`sanitizeDvRule`: the id must be the key's, type, operator, error style and IME mode from the file format's lists, titles at most 32 characters and messages 255, a list typed in at most 255 characters and 128 items, ranges at most 1,024 for a rule and 50,000 for a sheet, formula text at most 2,048 characters, every tree rebuilt by `sanitizeStableAst`, nothing spread; a rule without what its type needs is not read; at most 5,000 rules a sheet and 20,000 over the room are read, in the order of the keys by code unit). `getCollabBlockers` lists `collab.dvRulesOverCap` (over 20,000 rules); a file opened into a room is cut to the cap instead and says so (`xlsx.package.sizeLimit`).
- **Sheets: the sort the editor does not run, and the colour of a colour filter (schema 11, L7).** A sort a file records by cell or font colour, by an icon or by a custom list is kept whole as the flat key `sortExtra` of the sheet's `meta` (`{ caseSensitive?, conditions: [...] }`, each condition with its column and the fields of its kind: the colour as `#rrggbb`, the icon set and id, the list's text), over the range of `sortRegion`; it is inert data, never a sort order, and a sort run in the editor (or a cleared sort, or a deleted corner of its range) replaces it. The spec of an `extra` column filter of colour may carry `color` (`#rrggbb`). A v10 client would not read the key (it would write the sheet back without the sort) and would rebuild the spec of a colour filter without its colour on its next write of the filter, so it must not join: a v11 client stamps the version when it attaches and in the same transaction as its first write of a filter or a sort range, and a v10 client is refused from then on; a v10 room loads. The key is flat in a map every sheet already has, so no nested map is created lazily, and each value read from a peer is rebuilt by `sanitizeSortExtra` (nothing is spread, at most 64 conditions).
- **Content controls.** A Word content control is a ProseMirror node
  (`content_control` around blocks, `content_control_inline` in a paragraph), so it
  syncs like any other content and does not block attach. Concurrent edits merge as
  for text and attributes (two people toggling the same check box is
  last-writer-wins). A control's lock is not enforced against a collaborator.
- **Footnotes and endnotes.** A note reference is a ProseMirror node holding the
  text of its note (`note_ref`), so it syncs like other content and does not block
  attach. The footnotes at the bottom of the pages and the endnotes area are drawn from the references, not stored. A note's text is
  edited in a small editor of its own and written back into the reference when the edit
  ends, so two people editing the same note at once is last-writer-wins on its text.
- **Table of contents.** A table of contents is a ProseMirror node (`toc`) holding its entries, so it syncs like
  other content and does not block attach. Updating it writes the entries and adds bookmarks to the headings in one
  transaction; two people updating it at once is last-writer-wins on its entries.
- **Tracked changes.** An insertion, deletion or formatting change is a ProseMirror mark (`insertion`, `deletion`,
  `formatChange`: revision id, author, date; a move's name; the formatting before) on the text, and a paragraph's or table
  row's change is an attribute of the node, so they sync like other content and do not block attach. Two people editing
  inside the same change merge as for text; text a person adds to a change while someone else settles it is settled with it.
  A line break inside tracked text is a newline character in the text (a marked `hard_break` node would lose its change,
  because marks sync on text only); the editor inserts that for Shift+Enter in tracked text, and the DOCX reader makes the same.
  - *Settling.* Accepting or rejecting a change in the review panel is an ordinary edit (text deleted, marks removed,
    attributes set) that syncs like any other; the coordination of two people settling the same change at once is not done
    yet (one of two concurrent settlements wins, the same for everybody), and the Final / Original view is local to each
    client. A change in the panel is found by its position, so a remote edit that moves it between rendering the panel and
    clicking Accept makes that click do nothing (the panel shows the new list right after).
  - *Paragraph marks and rows.* A mark or row keeps one attribute per kind of change (`revisionInsertion`,
    `revisionDeletion`, `revisionFormat`), each a Yjs key of its own, so two people suggesting different things on the same
    paragraph mark or row at once (one presses Enter, the other deletes the mark) both keep theirs, and each can be accepted
    or rejected alone. Two people suggesting the same kind on the same mark at once is last-writer-wins on that attribute:
    one stays, the same on every client.
  - *Sequential and concurrent (the `onInsertion` field).* When Suggesting mode deletes a paragraph mark that carries a pending
    insertion (Ada pressed Enter, Bo then deletes the break), it writes the id of that insertion into the deletion record
    (`onInsertion`, an optional field of the free-form record, so the schema version is unchanged). Rejecting that insertion joins
    the paragraphs and drops the deletions that were made on top of it, so nothing is left open on the joined mark; accepting it
    keeps the deletion as an ordinary pending one. The field is only in the document the collaborators share: the DOCX reader never
    sets it, the writer does not write it, and the painter ignores it.
  - *Concurrent split (residual limit).* When one person splits a paragraph while another marks its mark, Yjs keeps the
    original element for the first half, so the other person's record lands on the first half (next to the insertion that the
    split recorded there), not on the second half that holds the original mark. The deletion was made without knowing of the
    insertion, so it has no `onInsertion`. Accepted together the two cancel (the paragraphs are joined again), and each can still
    be rejected alone: rejecting the split joins the paragraphs and moves the other person's deletion record to the joined mark
    (the original one), where it is still open. A record without the field is carried over like that wherever it came from: a DOCX
    that has an insertion and a deletion on one paragraph mark (Word does not say which came first) keeps the same behaviour, and
    so does a deletion made on a mark by a client that is older than this field. Pressing Enter in a paragraph
    that carries a record copies the record to both halves (ProseMirror copies a node's attributes on a split): both halves
    then show the same change, which is accepted or rejected as one.
  - *Colours.* Two people under one display name are one author, drawn in the smallest of their cursor colours (the name is
    trimmed, as on a suggestion). A person in the room who has no change in the document keeps their cursor colour, which can
    equal the colour an author of a change was given from the palette, so two people can be drawn alike.
- **Suggesting mode** records the local user's own edits only: changes that arrive from a collaborator, and undo and redo, are
  never turned into suggestions. A collaborator's suggestions are ordinary marks and attributes that sync as such, also when they
  were made offline. The author on a suggestion is the name the user joined the room under (`CollabIdentity.displayName`; comments still use the provider's `currentUser`), and
  people who are in the room are drawn in the colour of their cursor (`collabAuthorColors`); once they leave, their changes are
  drawn in a colour the document's authors share out, so a colour can change when somebody joins or leaves. Two people accepting
  the same change both succeed; one accepting and the other rejecting it at the same time ends in one of the two, the same for
  everybody (it is two ordinary edits of the same text). For an inserted run the rejection always wins (removing the text outweighs removing the mark); for a deleted run, which of the two wins is not specified, only that every client ends in the same state. People who suggest in one room need distinct display names: a change is attributed by the author's name, so two people with the same name are one author to each other, and one's Backspace over the other's insertion removes the text outright.
- **Mixed-version rooms.** Rooms record a `schemaVersion` (a missing value means
  1, the layout without section breaks; 2 adds section breaks; 3 adds content
  controls; 4 adds footnote and endnote references; 5 adds the table of contents; 6 adds tracked insertions and deletions; 7 adds formatting changes, moves, and changes of paragraph marks and table rows). A client that finds a newer version
  than it supports rejects `attachCollab` with a `CollabSchemaVersionError`
  instead of editing a document whose newer nodes it would drop. Clients from
  before this check have no such guard: do not open a multi-section room with
  them. Existing single-section rooms need no migration.
- **Same-cell concurrent edits are last-writer-wins.** Edits to
  *different* cells always merge cleanly.
- The reference relay server keeps room state only in connected peers'
  memory — if everyone disconnects, add server-side persistence to retain
  the room.
