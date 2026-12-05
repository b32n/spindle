# Licences of the runtime dependencies (L20 of the fidelity plan)

The published packages (`@b32nio/spindle-*`) are MIT. This is the audit of what they pull in at runtime, taken when S14 removed `exceljs` (the
own XLSX writer and reader are on `jszip` and `fast-xml-parser`, both already dependencies). **No runtime dependency is GPL-only, and none is new.**

| Licence (as the package says it) | Runtime packages | Notes |
|---|---|---|
| MIT | 46 | `docx`, `fast-xml-parser`, `fflate`, `yjs`, `lib0`, `prosemirror-*`, `react`, `react-dom`, ... |
| ISC | 2 | `inherits`, `lucide-react` |
| (MIT OR GPL-3.0-or-later) | 1 | `jszip` 3.10.2: dual-licensed, **used under MIT** (the licence is elected, the GPL option is not taken) |
| (MIT AND Zlib) | 1 | `pako` 1.0.11, `jszip`'s deflate: both are permissive (the zlib licence asks only that the notice stays and the origin is not misrepresented) |

50 packages in all (the 9 `@b32nio/spindle-*` packages themselves excluded; counted again on the S14 head with the command below). Before S14 `package-lock.json` held 761 package entries, 148 of them not flagged `dev`; after it, 685 and 59: `exceljs` and what only it pulled in
(`archiver`, `unzipper`, `fast-csv`, `dayjs`, `saxes`, `tmp`, `uuid`, `bluebird`, the `lodash.*` helpers and so on: the 76 entries the lock lost, among them `big-integer` (Unlicense),
`crc-32` and `readdir-glob` (Apache-2.0), `duplexer2` and `ieee754` (BSD-3-Clause), `chainsaw` and `traverse` (MIT/X11) and `buffers`, whose package.json has no licence field) is gone from
the runtime tree and from `package-lock.json`.

Development tools (jest, eslint, playwright, rollup, python libraries that author fixtures, LibreOffice as a second opinion) are not shipped and are not in this table.

## How it was taken

For each published workspace: `npm ls --omit=dev --all --long --json -w <workspace>`, then the `license` field of each package's own `package.json`
(the union over the workspaces, one line for each `name@version`). A package that gives no licence in its `package.json` shows as `?` and is read by hand.
