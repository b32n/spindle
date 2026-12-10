# Reading an .xlsx in a Web Worker (S20)

`importXlsxInWorker` (`@b32nio/spindle-io/xlsx`) is `importXlsx` with the parsing off the calling thread: the same reader, the same limits, the same result,
and a page that keeps painting while a large file is read. In the editor it is the `createImportWorker` prop of `WorkbookCanvas` (and the `createWorker`
option of `importWorkbookFile` and `importFromXlsx`). **It is opt-in**: without a worker factory the file is read on the calling thread exactly as before,
which is also what happens on a server, in a test, and when the worker cannot start.

## Using it

With Vite the worker script is a package export, bundled for you:

```ts
import ImportWorker from '@b32nio/spindle-io/xlsx/import-worker?worker';

<WorkbookCanvas fileActions createImportWorker={() => new ImportWorker()} />
```

Pass a stable reference (a module-level function): the open handler depends on it. The script is one ES module (`dist/xlsx/import-worker.js`,
the `./xlsx/import-worker` export) whose bare imports (`jszip`, `fast-xml-parser`, `@b32nio/spindle-shared`) are left for the bundler, as in every other entry of the
package; nothing is inlined and nothing is fetched at run time, so it needs no `blob:` or `unsafe-eval` allowance, only a `worker-src` that allows your own origin.
Other bundlers: build `import-worker.js` as a worker entry with whatever your bundler offers (module workers); this was checked with Vite only. The sheets demo
(`examples/sheets-demo`) turns it on with `?importWorker=1`; it stays off by default there so the e2e specs of the import dialog and the round trips keep reading on the page's thread.

Outside the editor:

```ts
import { importXlsxInWorker } from '@b32nio/spindle-io/xlsx';

const result = await importXlsxInWorker(bytes, {
  createWorker: () => new ImportWorker(),
  onProgress: ({ phase, cells, sheetsDone, sheetsTotal }) => {},
  signal: controller.signal, // aborting ends the import at once
  limits: { maxTotalCells: 2_000_000 },
  memoryBudget: 600 * 1024 * 1024,
});
```

| Option | Meaning |
| --- | --- |
| `createWorker` | Makes the worker. Absent, or it throws, or the worker does not start (its script fails to load; no sign of life within `startTimeoutMs`): the file is read on the calling thread, with the same result. |
| `onProgress` | `{ phase, sheetsDone, sheetsTotal, cells, mainThread }`: `start`, `cells` (a chunk arrived), `finish`; `mainThread` is `true` when the calling thread reads. A throw from it is ignored. |
| `signal` | An `AbortSignal`: aborting rejects with an `ImportError` `cancelled` and terminates the worker. On the calling thread it is checked when the read is over. |
| `limits` | The reader's `ImportLimits`: the worker applies exactly the ones the calling thread would (it runs the same function). |
| `memoryBudget` | Bytes the import may spend on cells; see below. |
| `chunkCells` | Cells in one message: a whole number from 1 to 1,000,000 (default 20,000). |
| `startTimeoutMs` / `stallTimeoutMs` | 10 s for the worker to start (then the calling thread reads); 60 s of silence from a started worker before the import fails. Every message from the worker starts the wait again. |

## Errors

Only an `ImportError` is thrown, as for `importXlsx`: the reader's own codes (`encrypted`, `legacy-binary`, `not-a-package`, `size-limit`, `corrupt`) arrive from the
worker with the same message, and two codes belong to the worker: `cancelled` (the `signal`) and `worker-failed` (the worker died, stopped answering for `stallTimeoutMs`, or sent something the
protocol does not allow). `worker-failed` says nothing against the file: nothing was read to the end. The worker is terminated however the import ends, and the callbacks
are cleared first, so a late message does nothing. In the editor a cancel is not an error (`onFileError` is not called; a notice says the workbook is unchanged).

## The chunk protocol

Every message is a plain, structured-cloneable object (objects, arrays, `Map`, `Set`, `Uint8Array`, strings, numbers, booleans: no function and no class instance) with `v: 1` and a `type`. A test
walks every message of every fixture and refuses anything else.

| Direction | `type` | Carries |
| --- | --- | --- |
| page to worker | `import` | the package bytes (a view of a larger buffer is copied alone; the bytes are cloned, not transferred, so the file is held twice for the length of the import: a transfer would detach the caller's buffer) and `{ limits, memoryBudget, chunkCells }`; one per worker |
| worker to page | `ready` | the script has loaded (before any other message): an error before it means "no worker", after it means "the import failed" |
| | `begin` | the zip is open and the workbook is read: the most worksheets that follow |
| | `strings` | long strings (1,024 characters or more), each sent once: the messages after it carry `{ "\0s": n }` where such a string was, and the page puts the one string back in each place. A table of any length crosses in several messages of at most 4,194,304 characters each (one string longer than that goes alone), and the page takes a table of up to 1,048,576 strings. Without it a string that many places share (a number format code of megabytes that 900 cell formats name; a shared string that a million cells name) costs the page its length times the places, where on the calling thread it costs it once: a hostile file of a few KB made a worker result of several GB |
| | `cells` | one sheet's next chunk of cells, as `[key, cell]` pairs in the reader's order; sent as soon as the sheet is read, so the worker holds one sheet's cells at a time |
| | `sheet` | one worksheet without its cells and how many it had; all of them follow the last `cells`, because a sheet is final only when the whole package has been read |
| | `done` | everything that is not a sheet (workbook, styles, strings, theme, warnings, loss, kept parts) and the totals |
| | `error` | an `ImportError`'s code and message |

The page side puts the messages back together (`ResultAssembler`) and checks each against what may come next: the sheet index (never down), the total of cells against the cell limit
the import ran with, the shape of every pair, the cells each head declares, the totals in `done`. A worker that breaks a rule fails the import with `worker-failed`: a worker the host
supplied is not trusted with the editor's model. The result is the one `importXlsx` gives, key for key and `Map` entry for entry; a differential test over every file of `fixtures/xlsx`,
`e2e/fixtures` and the oracle files, and over every hostile shape of the reader tests (in child processes), compares one digest of the whole result (loss items and warnings included) for the two paths.

Two differences are by design. The digest is of values, key order and map order: it does not see object identity or frozenness, so an object the reader shares between two places (or freezes, as it does the
parsed relationships) arrives as separate, unfrozen copies, because a message goes through structured clone; nothing in the editor depends on either. And the chunks are posted without waiting for the page to take the
earlier ones, so the page's queue can hold the whole result: it is bounded by the cell limit and the memory budget below, not by a credit scheme (an open item in `documentation/sheets/TODO.md`).

## The memory budget

`memoryBudget` (bytes) is turned into a cell limit at `BYTES_PER_CELL` (512) bytes a cell and applied as `maxTotalCells` when that is the lower of the two (never raised): 600 MiB is 1,228,800 cells.
What it cuts is reported as `xlsx.package.sizeLimit` (`sheet(s) cut at the cell limit`, `lost`) and the item names the option (`the memoryBudget option (N bytes at 512 bytes a cell, M cells)`; raise it, or leave it out), as the
cell limit item names `maxTotalCells` when that is what cut. 512 is a design constant, not a measurement of a run; `scripts/xlsx-fidelity/bench-import.mts` records what a given file costs on a given machine.
It bounds the cells and the shared strings (which the cell limit bounds); the styles, kept parts and the other budgets have their own limits (see `import-loss.md`).

## What does not move

The reader and the safe zip run in the worker. What the host does with the result runs on the page's thread: in the editor, the loss scan (`detectXlsxLoss`: it takes functions of the formula
engine, which a worker does not have), building the workbook's model and loading it (`setData`). Their cost grows with the cells, and none of them yields, so the launch bar of a longest main-thread task of at most 200 ms (L10) is not met by the worker alone: `documentation/sheets/TODO.md` (L10-IMPORT-MAIN-THREAD) names what must move off the thread.
