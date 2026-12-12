# Opening an .xlsx off the page's thread (S20, L10)

The editor opens an .xlsx so that the page keeps painting and answering while a big file loads: **no task of the open holds the page's thread for more than 200 ms** (the launch bar L10), and Cancel works until
the workbook is replaced. The work is cut three ways:

| Step | Where it runs | How it is kept short |
| --- | --- | --- |
| The loss scan (`detectXlsxLoss`: what the file holds that the editor cannot take) and the read (the zip, the XML, the cells) | **in a Web Worker** | off the page's thread; the scan asks the editor's formula engine, so the worker is the script of `@b32nio/spindle-sheets-core` that carries it |
| Putting the cells back together from the worker's chunks | the page, one chunk to a task | a chunk is 2,000 cells (a task of some milliseconds on a desktop, tens on a slow runner) |
| Building the editor's model (`toWorkbookData`, `setData`: the cells, the formula graph) | the page, **in slices** | the loops are generators that `yield` every 1,024 cells; the work stops for the event loop when a slice has used 5 ms; it is built on a workbook of its own and swapped in in one step |

**The worker is the default** for a host that does not opt out. `importXlsxInWorker` (`@b32nio/spindle-io/xlsx`) is the part that runs `importXlsx` in a worker (the same reader, the same limits, the same result);
`importFromXlsx` (`@b32nio/spindle-sheets-core`) adds the scan, the question and the build; the editor's Open (`openFile` in `@b32nio/spindle-sheets-react`) is the flow around them.

## Using it

Nothing is needed: `WorkbookCanvas` with `fileActions` makes its own worker (`dist/import-worker.js` of `@b32nio/spindle-sheets-react`, which is the script of sheets-core, started by `new Worker(new URL('./import-worker.js', import.meta.url), { type: 'module' })`
so a bundler that understands that form (Vite, webpack 5, Parcel) builds the worker and what it imports). Where there is no `Worker` (a server render, a test) or the worker cannot start (its script does not load, a
policy forbids it, no sign of life within `startTimeoutMs`), the file is read on the page's thread, with the same result, the scan and the build as before. `createImportWorker` changes it:

| `createImportWorker` | Meaning |
| --- | --- |
| absent | the editor's own worker, as above |
| `null` | **the opt-out**: no worker, the scan and the read run on the page's thread (the build is still in slices) |
| a function | the host's own factory: `() => new Worker(...)`. It must start the script of `@b32nio/spindle-sheets-core/import-worker`; io's plain `@b32nio/spindle-io/xlsx/import-worker` reads but cannot scan, so the scan stays on the page's thread (it says so in its `ready`) |

With Vite a host that owns the worker can write:

```ts
import ImportWorker from '@b32nio/spindle-sheets-core/import-worker?worker';

<WorkbookCanvas fileActions createImportWorker={() => new ImportWorker()} />
```

Pass a stable reference (a module-level function) or `null`: the open handler depends on it. The script is one ES module whose bare imports (`jszip`, `fast-xml-parser`, `@b32nio/spindle-shared`, `@b32nio/spindle-io`) are left for the
bundler, as in every other entry of the packages; nothing is inlined and nothing is fetched at run time, so it needs no `blob:` or `unsafe-eval` allowance, only a `worker-src` that allows your own origin. This was checked with Vite only. The
sheets demo (`examples/sheets-demo`) uses the default; `?importWorker=0` is its opt-out and `?importWorker=explicit` makes the worker itself with `?worker`.

**A strict content security policy.** The default worker, and the warm-up below, start a worker from the editor's own script when the editor mounts its toolbar (not only when a file is opened), so a host with a `worker-src` that does not allow its own origin sees a blocked worker at mount (the editor then reads on the page's thread, as before, and the console shows the refusal). A host that cannot allow it passes `createImportWorker={null}`: nothing is started, at mount or later.

**The warm-up.** When the toolbar offers Open, the editor loads the reader and, when no `createImportWorker` was given, starts its own worker once and stops it as soon as it says it is ready (`warmImportWorker`; nothing is started for a host's factory, for `null` or where there is no `Worker`). A browser can hold the page's thread for a noticeable time (hundreds of milliseconds in WebKit) the first time a page loads a worker's script (measured in WebKit with the sheets demo's development server, where the script's modules are fetched one by one; a worker made from a blob costs nothing and the second start of the same script costs the page nothing), so that cost is paid while the page is idle and not in the middle of the first Open of a big file. A host that makes its own worker may call its factory once at idle for the same effect. It is one more worker thread for a moment, not a standing one.

Outside the editor:

```ts
import { importFromXlsx } from '@b32nio/spindle-sheets-core';

const { warnings, loss } = await importFromXlsx(bytes, workbook, {
  createWorker: () => new ImportWorker(),
  confirmLoss: async (report) => askThePerson(report), // after the scan, before anything is read: false ends it with code 'declined'
  onProgress: (p) => {}, // { phase: 'scan' | 'start' | 'cells' | 'finish', ... } then { phase: 'build', stage: 'model' | 'load', done, total }
  signal: controller.signal, // aborting ends the open at once; the workbook is unchanged
  transferBytes: true, // you will not use `bytes` again: they are moved to the worker, not copied
  limits: { maxTotalCells: 2_000_000 },
  memoryBudget: 600 * 1024 * 1024,
});
```

| Option | Meaning |
| --- | --- |
| `createWorker` | Makes the worker. Absent, or it throws, or the worker does not start: the file is read on the calling thread, with the same result. |
| `confirmLoss` | Asked once the scan has found what the file would lose, before anything is read (with the shared-workbook note when the workbook is in a room). `false` ends the import with an error whose `code` is `declined`. The scan runs **once**: the dialog and the import use the same report. |
| `onProgress` | The worker's phases, `{ phase, sheetsDone, sheetsTotal, cells, mainThread }`: `scan` (the sheets scanned of the sheets in all), `start` (the read begins), `cells` (a chunk arrived), `finish`; then the build, `{ phase: 'build', stage, done, total }`. `mainThread` is `true` when the calling thread does that work (reads, or for `scan` scans). A throw from it is ignored. |
| `signal` | An `AbortSignal`: aborting rejects with an `ImportError` `cancelled`, terminates the worker, and stops the build between two slices; nothing of the workbook has been touched until the last step. |
| `transferBytes` | See "The bytes". Default `false`: the caller's buffer is left as it is. |
| `limits` | The reader's `ImportLimits`: the worker applies exactly the ones the calling thread would. |
| `memoryBudget` | Bytes the import may spend on cells; see below. |
| `chunkCells` | Cells in one message: a whole number from 1 to 1,000,000 (default 2,000). |
| `credit` | Cell chunks the worker may have posted that the page has not taken (1 to 1,024, default 4). |
| `sliceMs` | How long the build may hold the thread before it returns to the event loop (default 5; a negative or non-finite value is the default). The time is checked every 1,024 cells, so a slice is this long plus a few milliseconds of work. |
| `startTimeoutMs` / `stallTimeoutMs` | 10 s for the worker to start (then the calling thread reads); 60 s of silence from a started worker before the import fails. Every message from the worker starts the wait again; **the wait is not running while the person is asked** (or while the page scans itself). |

## The bytes: moved or copied

The worker gets the file in the `import` request, which is sent once the worker has said `ready` (so the read can still fall back to the calling thread if it never starts). The file is **moved** (transferred: the worker has it and the
caller's buffer becomes empty, `byteLength` 0) when all of this holds, and **copied** in every other case:

- the caller said `transferBytes: true` (the editor does: it reads the bytes from the `File` itself and uses them for nothing else; a caller that needs its buffer afterwards leaves it `false`);
- `bytes` is a view of a whole `ArrayBuffer` (offset 0, the buffer's whole length) and the buffer is a plain `ArrayBuffer`, not a `SharedArrayBuffer` (a shared buffer is shared, not moved).

A view of a larger buffer (a Node `Buffer` from the pool, a slice of a bigger file) is copied alone, whatever `transferBytes` says: the copy is the worker's to keep (it is moved, so it is made once) and the caller's buffer is untouched. A worker that cannot scan has been
answered by the page's own scan first, so the bytes are free to move after that. Nothing is moved before `ready`: a worker that never starts leaves the caller's bytes whole for the read on the calling thread.

## Errors

Only an `ImportError` is thrown, as for `importXlsx`: the reader's own codes (`encrypted`, `legacy-binary`, `not-a-package`, `size-limit`, `corrupt`) arrive from the worker with the same message, and two codes belong to the worker: `cancelled` (the `signal`) and `worker-failed` (the worker
died, stopped answering for `stallTimeoutMs`, or sent something the protocol does not allow). `worker-failed` says nothing against the file: nothing was read to the end. The worker is terminated however the import ends, and the callbacks are cleared first, so a late message does nothing. A
worker that dies in the middle of the scan fails the import the same way, the workbook untouched. `importFromXlsx` adds `declined` (`confirmLoss` said no). In the editor a cancel or a decline is not an error (`onFileError` is not called): a cancel says in a notice that the workbook is unchanged, and the Open button is ready for the next file whatever happened.

## The chunk protocol

Every message is a plain, structured-cloneable object (objects, arrays, `Map`, `Set`, `Uint8Array`, strings, numbers, booleans: no function and no class instance) with `v: 1` and a `type`. A test walks every message of every fixture and refuses anything else.

| Direction | `type` | Carries |
| --- | --- | --- |
| worker to page | `ready` | the script has loaded (before any other message), and whether it can run the loss scan (`scan`): an error before it means "no worker", after it means "the import failed" |
| page to worker | `import` | the package bytes (see above) and `{ limits, memoryBudget, chunkCells, credit, scan, hold, slim }`; one per worker, sent after `ready` |
| worker to page | `scan` | progress of the loss scan: the sheets done of the sheets in all |
| | `loss` | the loss report of the scan; with `hold` the worker then waits for `go` |
| page to worker | `go` | the person said yes: read the file |
| worker to page | `begin` | the zip is open and the workbook is read: the most worksheets that follow |
| | `strings` | long strings (1,024 characters or more), each sent once: the messages after it carry `{ "\0s": n }` where such a string was, and the page puts the one string back in each place. A table of any length crosses in several messages of at most 4,194,304 characters each (one string longer than that goes alone), and the page takes a table of up to 1,048,576 strings. Without it a string that many places share (a number format code of megabytes that 900 cell formats name; a shared string that a million cells name) costs the page its length times the places, where on the calling thread it costs it once |
| | `cells` | one sheet's next chunk of cells, as `[key, cell]` pairs in the reader's order |
| page to worker | `ack` | how many `cells` messages the page has taken (a count that never goes down) |
| worker to page | `sheet` | one worksheet without its cells and how many it had; all of them follow the last `cells`, because a sheet is final only when the whole package has been read |
| | `done` | everything that is not a sheet (workbook, warnings, loss, kept parts and, unless the request said `slim`, the style tables, the shared strings and the theme) and the totals |
| | `error` | an `ImportError`'s code and message |

**Back-pressure.** The worker posts at most `credit` chunks beyond what the page has acknowledged, and waits (it does not read on) until an `ack` comes: the page's queue holds a few chunks, not the whole result. The worker also lets each cell go from its map as it queues it, so a sheet
drains as the page's copy fills. A sheet is still built whole in the worker before the first chunk leaves (the reader applies a sheet's shared formulas, links and merges to its whole cell map; see `documentation/sheets/TODO.md`).

**`slim`.** The editor reads the sheets and the workbook's facts, never the file's three tables of styles, shared strings and theme (every cell carries its own style, number format and text), so its request says `slim` and the worker leaves them out of `done`: the result is `importXlsx`'s without
`styles`, `sharedStrings` and `theme`. Without `slim` the result is the reader's, key for key.

The page side puts the messages back together (`ResultAssembler`) and checks each against what may come next: the sheet index (never down), the total of cells against the cell limit the import ran with, the shape of every pair, the cells each head declares, the totals in `done`, the shape of a loss report. A worker
that breaks a rule fails the import with `worker-failed`: a worker the host supplied is not trusted with the editor's model. The result is the one `importXlsx` gives, key for key and `Map` entry for entry; a differential test over every file of `fixtures/xlsx`, `e2e/fixtures` and the oracle files, and over every hostile
shape of the reader tests (in child processes), compares one digest of the whole result (loss items and warnings included) for the two paths, another test compares the workbook the staged build makes with the one `setData` makes, and a third compares the editor's whole open in a worker (the scan in it, the file moved, a slim result, the build in slices of every check) with the open on the calling thread for every one of those files: the same loss report, the same warnings and the same bytes written by the workbook.

Two differences are by design. The digest is of values, key order and map order: it does not see object identity or frozenness, so an object the reader shares between two places (or freezes, as it does the parsed relationships) arrives as separate, unfrozen copies, because a message goes through structured clone; nothing in the editor depends on either. And the result the editor
asks for is `slim`.

## The build of the model, in slices

`importFromXlsx` turns the read result into the editor's model on the page's thread, as work that can pause: `toWorkbookData` and `WorkbookImpl.setData` are written once, as generators with a `yield` in the loops that grow with the cells (the conversion of each cell, the restoring of each cell into its sheet, the registering of each formula in the
dependency graph and the evaluation of the ones that must be). `setData` runs them to the end; the open runs them with a pace (`slices.ts`): after 5 ms of work the loop returns to the event loop through a `MessageChannel` message (a task of its own, with no timer clamp), so painting, input and the progress notice get their turn, and a Cancel is seen
between two slices. The model is built on a **workbook of its own** (`_loadStaged`) and replaces the live one in one step (`_adoptStaged`: the sheets, the formula graph, the names, the pools and the settings are taken over, the listeners are the live workbook's, the changes are announced; the swap starts a task of its own, after a pause that also looks for a cancel, so it is not the tail of the build's last slice), so a cancel, a failure or a worker that dies leaves the editor exactly as it was, and the person can keep working in the old
workbook while the new one is built. The file's cells are let go as the editor's are made (the reader's result, then the model's data), so the build does not hold them twice.

## What still runs in one task

After the swap, the steps that need the workbook as it is (and, in a room, the room) run on the page's thread, each in one task: the merges (`mergeCellsBulk`), the filters' ranges, the conditional formats and data validations, the notes, the kept objects and the room's mirror. Their cost grows with the number of merges, rules, comments and

What the swap itself costs is small (the sheets, pools and names are taken over by reference); the one visible cost of the end of the open is the first state update the grid's listeners make when the change is announced, which is where the engine's collection of the data the open let go of tends to land. The swap and the steps after it start a task of their own (above), so what remains at the end is that one update, which no slice of Spindle's can cut.
kept objects the file has (each bounded by the import limits), not with the cells; a file with hundreds of thousands of merges or comments still holds the page's thread for those steps. `documentation/sheets/TODO.md` says so. The browser's own work (making the copy of a chunk, a garbage collection) is outside what the page can slice. The growth of a `Map` of a million cells used to be one too (a table rebuilt in one step when it passes half a million entries, tens of milliseconds in V8, more in other engines, once for the file's cells the page has taken and once for the model it builds); the two tables are now kept in blocks (below), and the longest step of their growth is a few milliseconds.

## The cells of a big sheet, kept in blocks

`BlockedMap` (`packages/shared/src/blocked-map.ts`) is a `Map<string, V>` that does not grow in one step. Up to 8,192 entries it is the `Map` it extends, untouched; past that its entries live in blocks of 4,096 (keys and values, in the order they were added), and 64 small tables say where a key is. The table of a key is not hashed: it is read off four of the key's first twelve characters (the first, the fourth, the seventh and the twelfth of them; a key of fewer than twelve characters reads four of its own, and one of fewer than three is in the table of its length), which costs four reads where a hash costs a loop over the key. What this assumes about keys: nothing for the answers, which are a `Map`'s for every string (the empty one, a lone surrogate, a key of a hundred thousand characters); for the speed, that the characters that are read differ from key to key, which the key of a cell does (the id of its row, twelve random characters or the row's number, then the id of its column), and, with ids of twelve characters, the cells of a row share a table, so a row that is filled or read in order stays in one. A key that does not fit (a set of keys that agree in all four characters, as a hostile peer could choose, or a naming scheme that fixes them) fills one table, and a table that passes 32,768 entries (twice a fair share of a million cells) spills: it stays as it is (moving its entries would be a step of its own) and the keys added after it go to one of 64 further tables picked by a hash of the whole key, seeded with a number chosen at random when the table spills, so a peer cannot choose keys that agree in it. Each of those grows by a step as small as the tables of the cells do, so for any keys, up to the million cells the import allows, no single `set` is a big step; a lookup in a spilled table is one native lookup in the old table and, for a key that is not there, a pass over the key and one native lookup, never a scan. Cell keys do not spill in a sheet of up to about a thousand columns; a sheet with many columns may (the cells of a row share a table, so with the model's 16,384 columns three rows in one table pass 32,768), which costs nothing measurable: a sheet of 62 rows and 16,384 columns spills, answers as a `Map` does, and its growth step is as small as that of a sheet of a thousand columns. A lookup of a key that is not in the old table of a spilled one hashes the whole key each time (the hash is not cached, as the engine's own string hash is), and `pack` of a block hashes every key of it that is in a spilled table, so a block of 4,096 keys of length L costs 4,096 x L character steps; both are bounded by the length of the key. A table that spilled goes back to one when the map is cleared.
A table grows by one small part at a time (the longest step of a million entries is a few milliseconds, where a plain `Map` rebuilds in one step of tens of milliseconds), a block is filled once and does not move, and an iteration walks the blocks, so it costs about what a `Map`'s does. What is kept: `instanceof Map`, the same methods and `size` (`getOrInsert` and `getOrInsertComputed` too, in the engines that have them: they put the entry in through `get` and `set`), iteration in insertion order (a key set again keeps its place, one deleted and set again goes to the end), and an iteration that is under way (`keys`, `values`, `entries`, `for...of`, `forEach`) when the map changes: a key added during it is visited, one deleted during it is not, it goes on over the entries added when the map passes the 8,192 threshold in the middle of it, and a `clear` ends it (it then visits what is added after, as the iterator of a `Map` does). An iteration is known to nobody: it keeps its own place, so one that is started and never finished (the code that stops at the first entry it wants) pins nothing and holds nothing up. Past the threshold the map keeps the keys of the `Map` it was (not the values, and a key deleted from the map is deleted from it, so it holds at most 8,192 slots until the map is cleared), which the iterations that began on that `Map` go on over, taking each value from the blocks. What is not: the iterators are plain objects, not the engine's native `Map` iterators (`Object.prototype.toString` and any check of that kind tell them apart, and they have none of the iterator helpers such as `.map` or `.toArray`; Spindle's code uses `for...of` and spread), a split map is not an entry-for-entry copy under `structuredClone` (it copies the engine's own store, which holds only the keys of the `Map` it was, with no values), and a method taken from `Map.prototype` and called on it (`Map.prototype.get.call(map, key)`) reads that store as well; nothing in Spindle does either (the members of a `Map` that the blocks answer for are `get`, `has`, `set`, `delete`, `clear`, `forEach`, `keys`, `values`, `entries`, the iterator, `size`, `getOrInsert` and `getOrInsertComputed`; `Map.groupBy` is static and gives a plain `Map`), and a map below the threshold hands out a little more work for each entry than a bare `Map` does. A block whose entries are all gone is let go (a caller that takes the cells and deletes them as it goes, as the open's build does, does not hold the keys longer than the cells), and a block of which half is gone is packed again at once, in order (an iteration that is in the block follows its entry to the new place; the old arrays stay as they were for as long as an iteration holds them).
The contract is tested against a native `Map` by a differential test: random runs of sets, deletes and clears with iterations of every kind started and stepped in between them, around the threshold and the block ends, step by step the same. The keys are of twelve families (cell keys, numbers, keys that agree in the characters that are read, a common prefix, one repeated character, very long keys, lone surrogates, the empty key, and the families that agree in those characters past the size of a table, so that it spills). A test in a child process with a heap and a time limit (`blocked-map-hostile.test.ts`) sets a million keys of cells, of keys that agree in the four characters, and of keys with one prefix and a different tail, a sheet 16,384 columns wide (where tables spill), and a hundred thousand very long ones, and asserts that no single `set` is a big step. Two tables use it: the page's copy of the cells the worker hands over (`ResultAssembler`) and the model's own cell table (`CellMap`). A lookup in a big sheet is the arithmetic on four characters, one native lookup in a table that holds a sixty-fourth of the cells, and two reads of an array for the value. The store before this one hashed twelve characters of every key, which made a `has` cost up to about twice a `Map`'s; now `getCell` and `has` on a sheet of a million cells cost about what a `Map`'s do in the benchmark (a `getCell` is measured at no more than 1.5 times a `Map`'s and a `has` at no more than 2; nothing enforces either), a `setCell` of a new cell and of an existing one and a walk of the cells cost about what they cost on a `Map`, and a `delete` costs about two to two and a half times a `Map`'s. The memory is a pointer to the key and one more number for each cell. A sheet of 8,192 cells or fewer is a `Map` and is as it was. What is left, and why, is in `documentation/sheets/TODO.md`.

## The memory budget

`memoryBudget` (bytes) is turned into a cell limit at `BYTES_PER_CELL` (512) bytes a cell and applied as `maxTotalCells` when that is the lower of the two (never raised): 600 MiB is 1,228,800 cells.
What it cuts is reported as `xlsx.package.sizeLimit` (`sheet(s) cut at the cell limit`, `lost`) and the item names the option (`the memoryBudget option (N bytes at 512 bytes a cell, M cells)`; raise it, or leave it out), as the
cell limit item names `maxTotalCells` when that is what cut. 512 is a design constant, not a measurement of a run; `scripts/xlsx-fidelity/bench-import.mts` (the read) and `scripts/xlsx-fidelity/bench-open.mts` (the whole open) record what a given file costs on a given machine.
It bounds the cells and the shared strings (which the cell limit bounds); the styles, kept parts and the other budgets have their own limits (see `import-loss.md`).

## What is measured, and how

- **The longest task** is asserted in the end-to-end specs (S-IMP-06 and S-IMP-07: the 100,000-row file and a file of a million cells) in Chromium, Firefox and WebKit: at most 200 ms. The meter is a timer in the page (`e2e/support/gap-meter.ts`, its function `installGapMeter` is tested by jest): it asks for the next turn of the event loop at once and records the longest time between two
  of its calls, which is at least the length of any task and, with an idle page between tasks, at most a few milliseconds more. The Long Tasks API is not used (WebKit has none). The meter starts when a file is chosen in the page, not at the click on Open (the test harness decodes a file it is given inside the page, which is a task of its own), and stops after two painted frames. Its resolution is a turn of the timer
  (1 to 4 ms); S-IMP-05 calibrates it in each engine on an idle page and on a busy loop of 120 ms before the readings are trusted.
  On a runner that is itself busy (CPU contention) the meter's gap includes the time the scheduler takes the page's thread away and the pauses of the engine's collector (a scavenge of the cells the open has just built, which every cell table pays, a plain `Map` included, and which is slower when the collector's helper threads are starved of CPU), so it is also read against the time Spindle's own callbacks take: a page that wraps the listeners, timers and frame callbacks of the open and records the longest one, which is the longest task of Spindle's code, the one a slice or a step can cut. That reading is an attribution, not a gate: on a busy runner the collector and the scheduler lengthen the callbacks of Spindle's code as well, so it is read beside the gap and never in place of the 200 ms assertion.
- **The cell store** is measured by `scripts/xlsx-fidelity/bench-store.mts` (the glue; the measuring is `packages/sheets-core/src/bench-store.ts`, which jest runs): the editor's cell store (`CellMap`) on a sheet of a million cells (a thousand columns) against the same store on a bare `Map`, each in a process of its own, three runs: `setCell` of every cell new and again, `getCell` over the sheet in a jumping order and in row order and over a few thousand cells that the caches hold, `cells.has` over the same, a walk of the cells, `delete`, and the longest single `set` while a table grows from empty (`growthStepMs`: each set read at its fastest over five runs, which leaves out the collector's pauses that land in a different set each run; the step of a plain `Map` doubling is tens of milliseconds, the step of the blocked store about a millisecond). It reads ratios on one machine; no figure from another run is kept here. It takes another checkout's store through `SPINDLE_STORE_ROOT` to read two stores in one sitting.
- **The same in Node**, with the worker as a `worker_threads` thread whose messages reach the page one to a task (`node-adapter.ts`), in `open-memory.test.ts`: the longest block of the calling thread is at most 150 ms with a worker, and more than a second without one (the scan alone).
- **Memory** is measured by running the open of a file of a million cells in a process of its own (a process's peak size is not undone) and comparing the open with a worker against the editor as it was before the worker became the default. That baseline
  is kept in the benchmark as `legacy` in `bench-open.mts` (the dialog's pre-check scan, then the import with its own scan and its own copy of the file's bytes, all on the calling thread, and, through an internal option of the import that is not part of the package's public surface, the file's cells and the built data held until the model
  is made, as the open held them before it let them go as it took them), and **is measured in the same run, on the same machine, alternated with the worker's open, five of each** (`open-memory.test.ts`): no number from any other run is kept in the repository. The baseline is an emulation of the open as it shipped, not the shipped code: it is this tree's reader with its release of cells switched off through a hook that is internal to the packages (`Symbol.for('spindle.sheets.import.holdCells')`, not part of the public API), and the test is skipped on a machine with less than 6 GB or little free memory (a console note says so; on a CI run, which sets `CI`, a skip fails a test of its own). The children run with
  `--expose-gc` and force a collection before every reading: at the start, at the first event of each phase of the open, at each quarter million cells of the read, at each quarter of the build, **at the moment the model is whole and the data it was made from is not yet let go** (where the legacy open holds the cells,
  the data and the model together, and the worker's open holds the model), and at the end. Per run: the heap the calling thread holds after a collection at the largest of those readings (`peakRetainedMb`: `heapUsed` and `external`, the buffers included; it does not depend on when the collector runs, so the runs of a mode
  agree closely), the heap sampled every 5 ms while the open goes (printed, not asserted: it moves with the collector), and the whole process as the OS counts it (`maxRSS`, the worker thread's heap included). Asserted on the medians of the five of each, with the factors in the test (tightened from the runs, never loosened):
  what the calling thread holds at its peak with a worker is at most 90% of the legacy open's, and the process at most 110% of the legacy open's; the ceiling of 1.1 KB a cell for the whole process and the longest block of the calling thread (above) are asserted too.
  **What is shown**: the heap the calling thread holds at its peak is lower with the worker, by the factor asserted. The process's peak is only asserted not to be above the legacy open's by more than a tenth: it is not lower than the legacy open's (the worker thread's heap is counted in it; from run to run, and from one Node version to the other, it is a few percent under to about 8 percent above it, inside the asserted tenth), so it is not shown lower and is not claimed to be. The model the open leaves on the page is the same size in both; what the worker takes off the page is the transient: the scan's working set, the second copy of the file, the reader's cells held beside the model being built.
  The worker lets each cell go as it queues it, and the build drops the file's cells as the editor's are made, so the page never holds both. A file below some hundreds of thousands of cells costs the process a little more with a worker than without (the worker's own heap is a fixed cost).
- The benchmark scripts start their worker thread without the options of the parent process (a `--import tsx` of the parent is otherwise loaded in the thread, which then does not start, and the benchmark reads on the calling thread without saying so); both report `usedWorker`.
