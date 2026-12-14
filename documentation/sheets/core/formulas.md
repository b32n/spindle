# Formula System

The formula system gives `@b32nio/spindle-sheets-core` spreadsheet calculation:
a parser, a library of **229 built-in functions** (the [published list](functions.md)), a dependency graph with
**topological recalculation**, **dynamic arrays (spill)**, and the metadata
that powers **formula autocomplete**. Everything lives under
`packages/sheets-core/src/formula-parser/` (plus `formula-graph.ts` and
`spill.ts` alongside `workbook.ts`). The syntax it understands, and what each
form does under structural edits, is described in [Formula syntax](#formula-syntax).

## Function library

Functions are organised by category, one module per category under
`formula-parser/functions/`:

| Module | Category | Count |
|---|---|---|
| `math.ts` | math & aggregation | 37 |
| `math-ext.ts` | trigonometry, factorials, parity, `CEILING.MATH` / `FLOOR.MATH` (batch A), `QUOTIENT`, `SQRTPI`, `SUMX2MY2` family (batch B) | 32 |
| `aggregate.ts` | `MAXIFS`, `MINIFS`, `AGGREGATE` (batch A) | 3 |
| `logical.ts` | logical | 11 |
| `text.ts` | text | 21 |
| `text-ext.ts` | `CLEAN`, `NUMBERVALUE`, `FIXED`, `DOLLAR`, `BASE`, `ROMAN`, ... (batch B) | 11 |
| `lookup.ts` | lookup & reference | 12 |
| `stats.ts` | statistical | 13 |
| `stats-ext.ts` | dotted statistics names, regression, `GEOMEAN`, `FREQUENCY` (batch A) | 17 |
| `date.ts` | date & time | 19 |
| `date-ext.ts` | `DAYS`, `DAYS360`, `YEARFRAC`, `ISOWEEKNUM`, `WORKDAY.INTL`, `NETWORKDAYS.INTL` (batch B) | 6 |
| `information.ts` | information | 12 |
| `financial.ts` | financial | 9 |
| `financial-ext.ts` | `XNPV`, `XIRR`, `MIRR`, `SLN`, `SYD`, `DDB`, `EFFECT`, `NOMINAL`, `RRI`, `PDURATION`, `ISPMT`, `FVSCHEDULE` (batch B) | 12 |
| `reference.ts` | reference-aware | 11 |
| `array.ts` | dynamic arrays | 6 |
| `array-ext.ts` | `TRANSPOSE` (batch B) | 1 |

`functions/index.ts` is the registry. It exposes three maps, by how the
evaluator must call the function:

- **`eagerFunctions`** — arguments are fully evaluated before the function
  runs. The default; most functions are eager.
- **`lazyFunctions`** — the function receives argument *thunks* so it can
  short-circuit and catch errors from a branch it does not take
  (`IF`, `IFS`, `SWITCH`, `IFERROR`, `IFNA`, the `IS*` predicates).
- **`refFunctions`** — the function receives the argument's *AST* rather than
  its value, because it needs the reference itself (`ROW`, `COLUMN`, `ROWS`,
  `COLUMNS`, `COUNTBLANK`, `OFFSET`, `INDIRECT`, `INDEX`, `ISREF`, `ISFORMULA`,
  `CELL`). `INDEX` is registered here (over a computed array it falls back to the
  ordinary lookup `INDEX`) so that `INDEX(...)` can end a range.

`volatileFunctions` is the set of functions whose result can change with no
input change (`RAND`, `RANDBETWEEN`, `NOW`, `TODAY`, `OFFSET`, `INDIRECT`).

### Function-metadata catalog

`functions/catalog.ts` holds a `FunctionDoc` for every function — its
signature, argument names (with optional/variadic flags), category and a
one-line description:

```typescript
interface FunctionDoc {
  name: string;
  category: FunctionCategory;
  args: { name: string; optional?: boolean; variadic?: boolean }[];
  description: string;
}
```

A test enforces two-way completeness: every registered function has a
catalog entry and vice-versa. The catalog is exported from the package's
public API and drives formula autocomplete in the React editors.

## Parser

`FormulaParser` (`parser.ts`) turns a formula string into a
`ParsedFormulaNode` AST and collects a best-effort set of the cells it reads.
Syntax is handled by two modules: `tokenizer.ts` (references are recognised
as single tokens, because their meaning depends on their neighbours: `A:A`,
`1:1`, `Sheet1:Sheet3!`, `A1#`) and `syntax.ts` (a precedence-climbing parser
with the operator order described there, see [Formula syntax](#formula-syntax)). A formula
that does not parse is reported with an `#ERROR! <message>` value that names the
offending token and its position; the engine no longer reads unparseable text
as a string.

The workbook then converts the numeric AST into a **stable AST**
(`stable-ast.ts`) in which every reference is a `(rowId, colId)` stable-ID pair
instead of a numeric coordinate. Because inserts, deletes and sorts only
renumber the sheet's order maps, stable-ID references keep pointing at the same
logical cells; the displayed `A1` text is regenerated from the AST on each
evaluation (so the text you typed is normalised: spacing, case of function
names and column letters, quoting of sheet names).

Evaluation walks the AST and dispatches each function call down one of the
three paths above (reference → lazy → eager).

## Formula syntax

Operators, loosest to tightest binding:

| Level | Operators | Notes |
|---|---|---|
| comparison | `=` `<>` `<` `>` `<=` `>=` | |
| concatenation | `&` | |
| additive | `+` `-` | |
| multiplicative | `*` `/` | |
| power | `^` | left-associative: `2^3^2` is 64 |
| percent | postfix `%` | `50%`, `10%^2` is 0.01, `A1+50%`; applies to a number, a range or an array element-wise |
| sign | prefix `-` `+` | binds tighter than `^`: `-2^2` is 4 |
| intersection | a space between two references | `A1:C3 B2:D4` |
| range | `:` | `A1:B2`, `A1:INDEX(A1:A5,3)` |

Reference and literal forms:

| Form | Example | Meaning |
|---|---|---|
| Whole column / row | `A:A`, `$A:$C`, `1:1`, `$2:$4`, `Sheet2!A:A` | See [whole-column and whole-row references](#whole-column-and-whole-row-references) |
| 3D reference | `Sheet1:Sheet3!A1`, `Sheet1:Sheet3!A1:B2`, `'Sheet 1:Sheet 3'!A:A` | The same cells on every sheet from the first to the last, in workbook order; valid as a function argument only (`SUM`, `AVERAGE`, `COUNT`, `MAX`, …): anywhere else it is `#VALUE!` |
| Range between computed references | `A1:INDEX(A1:A5,3)`, `INDEX(…):INDEX(…)`, `OFFSET(A1,1,0):C5`, `INDIRECT("A1"):INDIRECT("B3")` | The bounding box of both ends; both must be on the same sheet (else `#VALUE!`) |
| Union | `(A1:A2,C1)` | A `,` inside parentheses; valid as a function argument (`SUM((A1:A2,C1))`), otherwise `#VALUE!` |
| Intersection | `A1:A3 A2:A4` | The overlap; a single cell collapses to a value, no overlap is `#NULL!` |
| Implicit intersection | `@A1:A3` | The cell of the range in the formula's own row (vertical range) or column (horizontal range), both for a 2-D range; `#VALUE!` when the formula lies outside the range; the top-left value of a computed array |
| Spill reference | `A1#`, `Sheet2!B2#` | The whole spill range anchored at that cell (`SUM(A1#)`, `ROWS(A1#)`); `#REF!` when the cell anchors no spill |
| Array constant | `{1,2,3}`, `{1,2;3,4}`, `{"a",TRUE,#N/A,-1.5}` | `,` separates columns and `;` rows; numbers (optionally signed), text, `TRUE`/`FALSE` and errors only; every row must have the same length, otherwise a parse error (`#ERROR! Array constant at position 0 is ragged: row 2 has 1 elements, row 1 has 2`) |
| Error literal | `#NULL!` `#DIV/0!` `#VALUE!` `#REF!` `#NAME?` `#NUM!` `#N/A` `#SPILL!` `#CALC!` | Evaluates to that error; `ISERROR`, `IFERROR`, `ISNA`, `ERROR.TYPE` see it as one |
| Defined name | `Quarter1` | Not resolved yet: evaluates to `#NAME?` (the text is kept as typed, so a save does not corrupt it) |

An unquoted sheet name is read as words of letters, digits, `_` and `.` joined by
single spaces (`Q1 Data!A1`, `My Sheet!A1`, `2024!A1`), as earlier versions did, but
only where an operand starts (not after an operand, `:` or a sheet prefix) and never
inside a span; the engine prints them
quoted (`'Q1 Data'!A1`). `A1 Sheet2!B2` at the start of an operand is therefore the
sheet "A1 Sheet2", and a span of such sheets needs quotes (`'Q1 Data:Q2 Data'!A1`).
Array-constant errors are tagged in the AST, so `{#N/A}` (an error) and `{"#N/A"}`
(text) stay different through printing.

A formula the engine cannot parse (an imported `Sales[Q1]`) keeps the value the file
saved and its text through recalculation and edits elsewhere; on export that value is
written back, and the `#ERROR! ...` of a formula typed in that does not parse is never
written as a result. A formula whose tree is deeper than 500 levels (a flat chain of
thousands of `+`, `%` or spaces) is rejected as `#ERROR! Formula is too complex`.

Malformed input is rejected with a message, never read as text: `A:` (a
half-open range), `1:A`, `Sheet1:!A1`, `{1,2;3}` (ragged array), `{}`,
`{A1}` (an array constant holds no references), `SUM(1`, `1+`, `(A1,2)` (a union
needs references), `2 A1` (an intersection needs references), `Sales[Q1]`
(table references are not supported yet), and nesting deeper than 256 levels.

### Whole-column and whole-row references

`A:A`, `A:C`, `1:1` and `1:3` are stored **unbounded** in the AST: a
whole-column range holds the ids of its columns and the sentinel id `*` for the
row axis, a whole-row range the ids of its rows and `*` for the column axis. For
evaluation the unbounded axis is **bounded to the sheet's used range**: the last
row (or column) anywhere on the sheet that holds a value, a formula or a spilled
value. Every whole column on a sheet therefore has the same height, so
`SUMPRODUCT(A:A*B:B)` and `SUM(A:A+B:B)` line up whatever the columns hold, and an
empty column gives blanks, not an error. The bounded axis keeps its nominal size
(`A:C` is three columns), except that a span of more than 1,024 columns or rows
(`A:XFD`, `1:1048576`) is trimmed to the used range as well, so such a range costs
what the data costs. `COUNTIF(A:A,"")` counts the
blanks inside the used range only, not the whole column (Excel is believed to count the whole column; not checked in Excel). Shape functions use the
nominal size: `ROWS(A:A)` is 1,048,576, `COLUMNS(1:1)` is 16,384, `COUNTBLANK`
counts blanks out of the nominal size, and `INDEX(A:A,500)` indexes the full
column (a blank, not `#REF!`, past the data).

**Dependencies.** A whole-column range is one rectangle bounded on one axis
(`RangeDependency.axis`); it is never expanded into cells. An edit anywhere in
the referenced columns, and only there, dirties the formula. `SUM(A:A)` over a
column of a million rows evaluates in about two seconds on a laptop (one pass
over the stored cells), and an edit recomputes only the formulas whose columns
it touches.

### What a structural edit does to each form

| Edit | `A:A` / `A:C` | `1:1` / `1:3` | `A1:B2`, `A1`, `@`, `A1#`, `:` over refs | 3D (`Sheet1:Sheet3!A1`) |
|---|---|---|---|---|
| Insert rows | unchanged (text and value stay valid; new rows count) | follows its rows (`1:1` becomes `3:3` after two rows are inserted above); grows when rows are inserted inside `1:3` | follow their ids as before | not moved: it names positions |
| Delete rows | unchanged | keeps its surviving rows (`1:3` with row 2 deleted is `1:2`); `#REF!` only when every row of the range is deleted | keep their surviving rows (`A2:A5` with row 5 deleted is `A2:A4`); a single cell in a deleted row, or a range whose rows are all deleted, is `#REF!` | not moved |
| Insert columns | follows its columns (`A:A` becomes `C:C`); grows when inserted inside `A:C` | unchanged | follow their ids | not moved |
| Delete columns | keeps its surviving columns (`A:C` with column C deleted is `A:B`); `#REF!` only when every column of the range is deleted | unchanged | keep their surviving columns; a single cell in a deleted column, or a range whose columns are all deleted, is `#REF!` | not moved |
| Copy / fill | relative columns move (`A:A` one column right is `B:B`), `$A:$A` stays, rows never change | relative rows move (`1:1` one row down is `2:2`), `$1:$1` stays | as before (`@` and `#` operands move with the cell) | relative positions move with the copy; sheets stay |
| Rename a sheet | the prefix follows | the prefix follows | the prefix follows | both end names follow; the span is quoted when needed (`'First one:Last'!A1`) |
| Delete a sheet | `#REF!` if it is the referenced sheet | `#REF!` | `#REF!` | an end sheet moves **inward** (a self-authored expectation, not checked in Excel); deleting a sheet inside the span just drops it from the total; a span left with only the deleted sheet is `#REF!` |
| Reorder sheets | | | | the span is read from the live order |
| Add a sheet | | | | included only if it lands between the end sheets (a new sheet is appended after the last) |

Deleting rows or columns that overlap a range keeps the surviving rows or
columns (the engine's rule, not checked in Excel: `A2:A5` with row 5 deleted is `A2:A4`, with row 2
deleted `A2:A4`, with rows 4 to 9 deleted `A2:A3`); the range is `#REF!` only
when every one of its rows (or columns) is deleted, and a single-cell reference
into a deleted row or column is always `#REF!`. Inserting before the first row
shifts the range, inserting after its last row leaves it, inserting inside it
extends it. The rule is one shared function used by both the engine's stable-id
path and the text shifter of cached-only formulas (S4b), and it applies to
`A:C` and `1:3` as well. A formula saved with `#REF!` already in it keeps it.

A 3D reference is **positional**: it stores the cell positions (not ids) and the
two end sheet names, so inserting or deleting rows on one sheet of the span does
not move it, and its span follows the workbook sheet order. Its formula is
**volatile** (recomputed on every pass), as is any formula with a `:` between
computed references (`A1:INDEX(…)`), because the cells either depend on are only
known when the formula is evaluated. A formula with a deleted reference prints
it as the single token `#REF!` (`=SUM(#REF!)`), which parses back.

## Dependency graph and recalculation

`FormulaGraphImpl` (`formula-graph.ts`) tracks which formulas depend on
which cells:

- **`cellDependents`** — a reverse index from *any* referenced cell key
  (a value cell or a formula cell) to the formulas that read it. Because it
  covers value cells too, changing a plain value correctly recalculates the
  formulas above it.
- **Range dependencies** are stored as **rectangles** of two stable corner
  keys, not expanded cell-by-cell (a whole-column or whole-row range is a
  rectangle bounded on one axis). Containment is tested at recalc time, so
  a cell that is empty when the formula is entered — or a row/column
  inserted into the range later — is still tracked.

On a change, `collectDirty` walks the transitive dependents (plus every
volatile cell) and records the dependency edges among them.
`topologicalOrder` (Kahn's algorithm) then orders that set so each cell is
recomputed **exactly once**, dependencies before dependents; any cell in, or
downstream of, a cycle: the cells on the cycle evaluate to `0` (not checked against Excel), and the workbook emits a `circularReference` event listing the cells on the cycle. `workbook.setCircularReferenceMode('ref')` makes them `#REF!` instead; `'error'` shows the diagnostic `#CIRCULAR!` token. `#CIRCULAR!` is never written to XLSX.

## Dynamic arrays (spill)

A formula that returns a 2D array — `SEQUENCE`, `FILTER`, `SORT`, `SORTBY`,
`UNIQUE`, `SPLIT` — **spills** into a rectangular block of cells. The anchor
cell holds the formula and the array's top-left value; the rest of the array
is a **derived overlay** held in a per-sheet `SpillIndex` (`spill.ts`). The
overlay is never written to `sheet.cells` and never synced over the
collaboration CRDT — each client recomputes it from the anchor formula. A
target cell that already holds content yields `#SPILL!`.

**Legacy formulas and `@`.** A formula an .xlsx file saved without the array or dynamic-array mark is a legacy one: where it uses a range of several
cells as an operand of its own operators (`=A1:A3*2`, `=-A1:A3`, `=A1:A3&"x"`), Excel is believed to take (not checked in Excel) the one cell of the range in the formula's row (a column
range) or column (a row range), and `#VALUE!` when the formula is outside the range. The import does the same by writing the `@` that Excel 365 is believed to show (not checked in Excel)
(`=@A1:A3*2`; in a shared formula each cell gets its own range, `G3` reading `A2:A4` shows `=@A2:A4`). The export takes that `@` out again: a formula written without
`t="array"` and `cm` has the bare range in the file (`A1:A3*2`), because Excel is believed to apply the same intersection to it (not checked in Excel), and the old
`_xlfn.SINGLE(A1:A3)` is believed to show `#NAME?` in Excel 2016. The same holds for a formula typed in the editor as `=@A1:A3*2`. A TYPED `@` before anything else keeps `_xlfn.SINGLE(...)`
(`@INDEX(...)`, `@A1#`, a name or a table reference, a typed `@` where the rule would not intersect, and any `@` in a formula that is written as a dynamic array, where a bare range would spill); an `@` the import added never does.
Structural edits shift the references inside `@A1:A3*2` like any other (the `@` stays).

A range inside a call is intersected too (S8b), by the class of the parameter it is given to (`formula-parser/functions/arg-classes.ts`, one entry for each of the
229 catalog functions; the classes come from the parameter tables of LibreOffice's Excel filters, see "Argument classes: sources" below): a parameter that takes a value
(`LEN`, `ABS`, `ROUND`, `IF`'s test, `VLOOKUP`'s lookup value, `ISNUMBER`) intersects a range given to it and every range operand inside it (`LEN(A1:A3)` is `LEN(@A1:A3)`,
`IF(A1:A3>1,1,0)` is `IF(@A1:A3>1,1,0)`); a parameter that reads references (`SUM`, `AVERAGE`, `MATCH`'s array, `LARGE`, `AND`) lets a bare range through, but works an expression over it out
for one value (`SUM(A1:A3)` is as it was, `SUM(A1:A3*2)` is `SUM(@A1:A3*2)`); an array parameter (`SUMPRODUCT`, `INDEX`'s array, `LOOKUP`'s vectors, `CORREL`, `FREQUENCY`) works out everything inside it as an
array (nothing is intersected); the branches of `IF` and the values of `CHOOSE` (functions that return a reference) take the class of the place of the call, while `IFERROR` and `IFNA` take a value first and a reference second (LibreOffice's `{ VO, RO }`: `SUM(IFERROR(A1:A3,0))` is `SUM(IFERROR(@A1:A3,0))`, and `IFERROR(0,A1:A3)` is as it was). A group is part of the place it stands in. A formula longer than the parser's limit (10,000 characters) is left as it is, on import (the engine does not evaluate it: it keeps its saved value; a formula under the limit that the `@` would take to it or over it is kept as saved too, see below) and on export (a collab peer's long formula costs an export nothing); the rewrite builds its result from pieces and is linear. In a formula that
has a union (a comma in a group), an intersection (space), a spill reference or text the tokenizer rejects, only the other operands are read (a union group is skipped) or, for the last three, the formula is left as it is.
**Argument classes: sources.** Each class is the one of the function's entry in the parameter tables of LibreOffice's Excel filters (`sc/source/filter/excel/xlformula.cxx` and `sc/source/filter/oox/formulabase.cxx`),
which carry a token class per parameter (LibreOffice's, for the Excel file format; not checked against Excel here): the third field of the macros `VO VV VA VR VX` (value: the class LibreOffice's table gives; a range there is intersected on import, not checked in Excel) and `RO RA RR RX` (reference: taken whole; `VA` and `RA` convert to an array). Every
function and argument has a row in `arg-classes.test.ts` with the table entry it comes from (for example `formulabase.cxx:679 IFERROR { VO, RO }`), checked through what the import does with a range. Where LibreOffice's entry disagreed with the
first version of the table, LibreOffice's is used: the second argument of `IFERROR` and `IFNA` (a reference), the Analysis functions (`EDATE`, `EOMONTH`, `WEEKNUM`, `YEARFRAC`, `MROUND`, `QUOTIENT`, `RANDBETWEEN`, `FACTDOUBLE`, `SQRTPI`, `ISEVEN`, `ISODD`, `EFFECT`, `NOMINAL`,
`NETWORKDAYS`, `WORKDAY`, `XNPV`, `XIRR`, `FVSCHEDULE`: a reference class, so a bare range passes through), `N` and `T` (a reference), the third argument of `VLOOKUP`, `HLOOKUP` and `MATCH` (a reference), the first of `IRR` and `MIRR`
(an array), and `MODE` and `MODE.SNGL` (an array). `IF` and `CHOOSE` pass their branches through: that reading follows from their return class (`R`) and is not an entry of the table.

**Unverified.** LibreOffice maps the functions Excel added after 2007 with its own classes (`FuncFlags::MACROCALL_NEW`, with the comment "BIFF12 function identifiers available? Where to obtain?" in `formulabase.cxx`), so they are not a source for
Excel's reading of a legacy formula; they are used only where they leave the entry as it was, and for `IFNA` and `MODE.SNGL`, the twins of `IFERROR` and `MODE`. For these positions no `@` is added (behaviour as before S8b), and a test pins it:
`AGGREGATE` (arguments 2 and on), `CONCAT`, `TEXTJOIN`, `IFS`, `SWITCH`, `MAXIFS`, `MINIFS`, `SEQUENCE`, `UNIQUE`, `SORT`, `SORTBY` (every argument), `FILTER` (1st and 3rd), `XLOOKUP` and `XMATCH` (all but the 2nd), `TRANSPOSE` (LibreOffice's row `TRANSPOSE { VO }` says a value; the first S8b round used it, and it is reverted to the safe side: a legacy array formula `{=TRANSPOSE(A1:A3)}` always has `t="array"` and is never rewritten, so only a cell without the array mark is affected, where nothing is added, as before S8b), and `SPLIT` (not an Excel function and not in LibreOffice's table). The list is
`UNVERIFIED` in `arg-classes.ts`.

**Unverified positions: project decision.** In PR #278 (S8b, option a; the map and its test are `arg-classes.ts` and `arg-classes.test.ts`), the `UNVERIFIED` positions above are left as before S8b (no `@`), and they are PENDING a check in real Excel: nothing here has been run in Excel. A follow-up PR adjusts the classes if Excel shows an `@` at any of them. Two sourced groups (and `TRANSPOSE`, above) are doubtful and are to be checked in Excel too: the add-in `{ RR }` functions that now let a bare range through (`EDATE`, `EOMONTH`, `WEEKNUM`, `YEARFRAC`, `MROUND`, `QUOTIENT`, `RANDBETWEEN`, `FACTDOUBLE`, `SQRTPI`, `ISEVEN`, `ISODD`, `EFFECT`, `NOMINAL`, `NETWORKDAYS`, `WORKDAY`, `XNPV` first, `XIRR` third, `FVSCHEDULE` first), and the `IF` branches and `CHOOSE` values (derived from their return class, not a table entry).

**What the import marks as a legacy formula**: a cell of the file's `<f>` that is not `t="array"` (so not a legacy array formula, and not a dynamic array: those have `cm`
and `t="array"`), after its text is read in the editor's form; the `@` is written into the formula text of the cell, once, on import. A formula typed in the editor is not changed: it keeps dynamic-array
semantics (`=LEN(A1:A3)` is the engine's array result, `=@A1:A3` is typed to intersect). On export the same rule decides which `@` goes: only an `@` on an operand the rule intersects is dropped
(`LEN(@A1:A3)` is `LEN(A1:A3)` in the file). An `@` the import added is always dropped and never becomes `_xlfn.SINGLE` (a formula over the parser's limit is not read on import, so it gets no `@`, and neither does one that the `@` would take to the limit: a file formula of 8,172 characters that the `@` makes 10,212 is imported **cachedOnly** (SD4: it keeps the text and the value the file saved, as a formula over the limit does, and is counted in the import report's `xlsx.formulas.cachedOnly` item). It is not left to the engine because the engine would calculate it with array semantics after an edit, where Excel's legacy rule intersects each operand (a silent wrong value); on export the limit is measured on the text without the `@` that goes, so an import-added `@` is dropped at any length). Only an `@` the user TYPED, at a place where the rule would not intersect (`SUM(@A1:A3)`, or `@` inside an array parameter), keeps `_xlfn.SINGLE(...)`, because a bare range there would not mean the same; so does a typed `@` in a formula over the limit, which the export does not rewrite. Where LibreOffice's Excel-filter table does not settle a
parameter (the `UNVERIFIED` positions above, a map in `arg-classes.ts`, and nothing else) nothing is intersected, as before S8b; they wait for a check in real Excel.
A call that returns a range (`INDEX(A1:A3,0)`, `OFFSET`) is not intersected where its result is given to a value (see the sheets TODO). A name that can be more than one cell is
an operand like a range (`ROUND(Col,0)` is `ROUND(@Col,0)`); structured (table) references are not evaluated by the engine, so a formula that uses one keeps its saved value. The cases are the tables in
`xlsx-implicit-intersection.test.ts` and `implicit-intersection.test.ts`, and the `implicit-intersection` fixture (`fixtures/xlsx`, values hand-authored from the plan's Excel values, not saved by Excel: all 15 formula cells match).

An array formula read from an .xlsx file carries `arraySpan` (`{ rows, cols, spill? }`): a legacy (CSE) array formula keeps that
extent (its result is cut to it or padded with `#N/A`), a dynamic one (`spill: true`) spills freely and keeps `arraySpan` at the extent
it spilled. A blank source cell inside the result of a legacy array reads 0 (the values of the `=A1:A3` case are hand-authored, not checked in Excel), and so does one in a dynamic array whose whole result is a plain
reference (S8b: `=A1:A3`, `=Data!A:A`, a name that is a range): `=A1:A3` over a blank cell spills 0 there and `=C2&"x"` on that spill gives `"0x"`. A range inside an operator or a call keeps blank as the
engine returns it (`=A1:A3*1` is 0 for the blank cell by arithmetic; `SORT` and `UNIQUE` spill it blank; `TRANSPOSE` already gave 0): Excel's rule for those is not established here (see the sheets TODO). See [import-loss](../../import-loss.md#formula-interchange-and-cached-values-s4) for how files are read and written.

Recalculation runs to a fixed point: when a recomputed formula spills (or
stops spilling), its footprint cells are fed back as recalc seeds, so a
formula that reads a spilled cell stays in sync.

## Autocomplete and parameter help

`analyzeFormula` (`formula-context.ts`) is a backward scanner —
not the full parser — that inspects the in-progress formula text and the
caret position to report the partial function-name token and/or the
enclosing function call and argument index. Combined with the catalog, it
drives the autocomplete dropdown and the signature tooltip in the React
in-cell editor and formula bar.

## Reference adjustment

When formulas are copied or filled, `formula-adjust.ts` rewrites their
references — relative references shift with the copy offset, absolute
(`$`-marked) references stay put, mixed references shift only their relative
part. Structural edits (insert/delete/sort) need no formula rewriting: the
stable AST already references cells by ID.

## Conformance suite

`packages/sheets-core/src/formula-conformance-oracle.json` holds one row per
formula (the 159-formula probe of `fixtures/xlsx/formulas-core.xlsx` plus the
batch-A cases of `fixtures/xlsx/generators/conformance_cases.py`, the batch-B cases of `conformance_cases_b.py` and the 133 batch-C cases of
`conformance_cases_c.py`, the 34 registered functions that had no case) with the value LibreOffice computes when it recalculates the authored
workbook: 25.2.3.2 for the probe and batches A and B (the top-level `libreoffice`), 26.8.3.1 for batch C (the row's `oracleVersion`; the
top-level `libreofficeAdded` lists it). Recomputing all 776 original rows under 26.8 changed no value. The generator runs locally (CI never runs LibreOffice):
`python3 -I fixtures/xlsx/generators/build_conformance_oracle.py --append batch-c` recalculates the batch-C cases only and writes them back
after the other rows, which are kept exactly as committed (re-running it replaces the batch-C rows with the same values).
The plain run (no argument) rewrites the whole table from the probe workbook, and does **not** work on this checkout: since the probe workbook
moved its dynamic-array formulas into columns of their own, it stops at probe row 126, and it would label every row with the LibreOffice it runs on; it also
refuses to run once the table holds batch-C rows. The append mode does not read the probe workbook, does not regenerate older rows and cannot add a row for a
function LibreOffice lacks. Where LibreOffice differs from Excel
(for example it reports an invalid argument as `#VALUE!` where Excel is
believed to give `#NUM!`) the row carries the documented Excel value, tagged `excel: true,
unverified: true`, with LibreOffice's value and the reason in `note`.
`formula-conformance-oracle.test.ts` runs every row through the engine (numbers
to a relative 1e-9, text exactly, errors by code); rows the engine cannot pass yet
sit in an explicit `KNOWN_FAILING` list with a reason, and the suite asserts that
they still fail, so the list shrinks as functions land.

Where LibreOffice differs from Excel the row carries Excel's documented value, tagged `excel: true, unverified: true`, until real Excel files (plan D8) confirm it.
`TEXTBEFORE`, `TEXTAFTER` and `TEXTSPLIT` are not registered yet (LibreOffice 26.8 computes them, and the array family `HSTACK`, `VSTACK`, `TAKE`, `DROP`, `CHOOSECOLS`, `CHOOSEROWS`,
`EXPAND`, `TOCOL`, `TOROW`, `WRAPROWS`, `WRAPCOLS`, and `LET`; 25.2 did not, so their probe rows 066, 067 and 132 to 135 still carry the Excel-documented values); those probe rows are in `KNOWN_FAILING`,
and no batch-C row names a function the engine lacks, so the percentage is not lowered by functions that do not exist. Four batch-C rows are in `KNOWN_FAILING` because the engine is wrong against the
oracle: `NOT("x")` (`#VALUE!`), `IPMT` with period 0 and `PPMT` with a period above `nper` (`#NUM!` in Excel, `#VALUE!` in LibreOffice: the Excel-documented rows), and `HYPERLINK` with a number as its friendly name (the number); the follow-up is L5-ENGINE-FIXES.
"Verified" means LibreOffice computed the value, not Excel: the Excel-documented rows (125 of 909) are unverified. A row tagged `unverified` without `excel` keeps LibreOffice's value but flags that Excel's behaviour is not known to agree.

### Omitted arguments

The parser skips an empty argument (`F(1,,2)`) for most functions. For the ones where Excel is believed (not checked in Excel) to give an omitted argument its default and
the position matters (`INDEX(A1:C3,,2)`, `NUMBERVALUE(a,,",")`, `WORKDAY.INTL(a,b,,holidays)`, `XIRR(v,d,)`), the names in
`functions/omittable.ts` keep a placeholder node (a `number` node whose value is `undefined`) so that the later arguments keep their
places; the function sees `undefined`, as for an argument left off the end, and the stable AST writes it back as nothing. A leading `_xlfn.` is
ignored when matching the name.

### `INDEX` with a row or column of 0

`INDEX(range, 0, col)` and `INDEX(range, row, 0)` (or with the argument left blank, `INDEX(range,,col)`) select a whole column or row, as
an array that spills and feeds aggregates (`SUM(INDEX(A1:C3,0,2))`); a single index into a table (`INDEX(A1:C3,2)`) selects the whole row.
`functions/lookup.ts` `indexWindow` does the arithmetic for both the value form and the reference form, so these are also range
endpoints (`INDEX(A1:C3,0,2):INDEX(A1:C3,0,3)`). A negative index is `#VALUE!`, one past the range `#REF!`; an omitted `area_num` is 1.

### Array and finance, batch B

`TRANSPOSE` (`array-ext.ts`) is the one dynamic-array shaper registered with a LibreOffice oracle; an empty cell passing through reads 0 (the LibreOffice oracle row; Excel not checked). In the
`formulas-core` fixture each dynamic-array probe sits in a column of its own, so its spill has room (the first version put them in one column, where each
spill was blocked by the next probe and the values golden counted that as a mismatch).

`XIRR` runs Newton's method from the guess (default 10%); when that fails to converge, leaves the domain or stops on a flat tail
(a root a hair above -100% is `#NUM!`), it scans rates `e^s - 1` from -100% to 10^10 for a sign change (compared as signs) and bisects the
bracket nearest the guess. This is a deliberate superset of what Excel is believed to do (a Newton iteration that gives up with `#NUM!` or a near-zero rate in some
cases where a root exists; not checked in Excel); with several roots the answer depends on the guess. `XNPV` and `XIRR` need dates that are not negative
and do not precede the first one and, for `XIRR`, a positive and a negative cash flow (`#NUM!` otherwise). `DDB` uses the closed form
`max(cost*(1-factor/life)^k, salvage)` per period.

### The 1900 calendar

Date functions follow the ECMA-376 1900 date system, in which 29 February 1900 exists (serial 60), 1900-01-01 is serial 1 and serial 0 is
"1900-01-00": `DATE` (including overflow, `DATE(1900,2,30)` is 61 and `DATE(1900,3,0)` is 60), `EDATE`, `EOMONTH`, `DATEDIF`, `YEAR`, `MONTH`, `DAY` (`DAY(60)` is 29,
`DAY(0)` is 0) and the batch-B date functions read and write serials through `number-format/dates.ts`, so
`DAYS(DATE(1900,3,1),DATE(1900,2,28))` is 2 (a self-authored expectation, not checked in Excel; LibreOffice has no such day and says 1; those rows are tagged in the oracle).
`YEARFRAC` basis 1 counts 1900 as a leap year for consistency with that calendar; Excel's own behaviour there is unverified (tagged row).

## Function Reference

The full list, by category, with each function's signature and its oracle evidence, is [functions.md](functions.md).
