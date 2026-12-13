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

## Checked again for the launch (X10)

`npm run launch:scoreboard` takes the audit below with a script (`scripts/launch/licences.ts`) and prints it as row L20 of the launch bar (`docs/launch/launch-readiness.md`, an internal page that is not part of these docs). On the head of the X10 pull request it finds:

- **50 runtime packages**, as at the S14 audit, with the same licences: MIT 46, ISC 2, `(MIT AND Zlib)` 1 (`pako`), `(MIT OR GPL-3.0-or-later)` 1 (`jszip` 3.10.2).
- **No GPL-only runtime dependency** (the one GPL option is `jszip`'s, an `OR` with MIT: the licence is elected, MIT, and the GPL option is not taken). Every package gives a licence in its own `package.json`.
- **`exceljs` is in no published package's dependencies** (not `dependencies`, `optionalDependencies` or `peerDependencies` of any of the nine `@b32nio/spindle-*` packages) and not in the runtime tree.
- **No new runtime dependency since the S14 audit**: the names in `package-lock.json` that are not `dev`, at the S14 commit (`70858187`) and now, are the same 50 (none added, none removed); `scripts/launch/runtime-dependencies.json` holds those names, and the audit fails when a runtime package appears that is not in it (update the file in the pull request that adds the dependency, with the reason).

The `jszip` election is the maintainers' reading of its dual licence; this audit records it and checks that MIT is among the licences the package states. It is not legal advice.

## How it was taken

For each published workspace: `npm ls --omit=dev --all --long --json -w <workspace>`, then the `license` field of each package's own `package.json`
(the union over the workspaces, one line for each `name@version`). A package that gives no licence in its `package.json` shows as `?` and is read by hand.
