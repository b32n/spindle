# Data validation: what the editor does (S18)

This is the exact reading the editor has of the data validations of a sheet: what a rule is, what is judged and what is not, what a list offers, what the user is asked, and what is bounded. It is the contract of
`packages/sheets-core/src/data-validation.ts` (the model), `dv-check.ts` (the checker), `collab/y-schema.ts` (the shared layout), the XLSX reader, writer and validator of `packages/io/src/xlsx` (`dv-values.ts`,
`read/data-validation.ts`, `write/data-validation.ts`, `validate-data-validation.ts`), and the editor's `DataValidationOverlay`, `DataValidationAlert`, `dvEntry` and `dvDropdown` (`packages/sheets-react`). `dvDocs.test.ts` pins the
figures below to the constants in the code.

**Nothing here is verified against Excel (D8).** The shape of a rule (the types, the operators, the attributes) is that of ECMA-376 as `sml.xsd` defines it (CT_DataValidations, CT_DataValidation, ST_DataValidationType,
ST_DataValidationOperator, ST_DataValidationErrorStyle, ST_DataValidationImeMode); it is the only text of the standard on hand, so clause numbers are not quoted and what the standard's prose says about the meaning of an
attribute is not available. Every sentence below about what a rule DOES is the editor's own reading, UNVERIFIED, and the limits of a title (32 characters), a message (255) and a list typed in (255) are the ones the dialog of
Excel is understood to have, taken from memory. The check files of `fixtures/xlsx/real-app-checks.md` (48 to 53) are to be opened in Excel by someone who has it.

## What a rule is

A rule of the model (`DvRule`) is one `dataValidation` of the file: the cells it covers, what it allows, and its words.

| Field | What it holds |
| --- | --- |
| `id` | `v00001`, `v00002`... in the order of the file, zero padded so that the keys of a shared workbook (`dv:<id>`) sort in that order; when two rules cover a cell the first by id (code unit order) is the rule of the cell. |
| `ranges` | The cells, as the stable ids of the rows and columns at their corners (like a conditional format, a merged region or a drawing object): where a rule is now is read from the converged order maps and, for a corner whose line was deleted, from the heirs every peer has, so an insert, a delete and a hidden row move and shrink it with no write and the same on every peer. A rule whose lines were all deleted is not there (an undo brings it back). |
| `anchor` | The ids of the cell the formulas are relative to: the top left cell of the first range, taken once when a file is opened. |
| `type` | `none`, `whole`, `decimal`, `list`, `date`, `time`, `textLength`, `custom` (`ST_DataValidationType`; the file's default, `none`, is a rule that is only its messages). |
| `operator` | Of the five comparing types (whole, decimal, date, time, text length): the eight of `ST_DataValidationOperator`; `between`, the schema's default, when the file has none. Not held by the other types. |
| `formula1`, `formula2` | The bounds, the list source, or the custom formula, as trees in stable ids with the text of the file beside them (`CfFormula`, as a conditional format's). `formula2` only for `between` and `notBetween`. A formula the engine cannot calculate has only its text: the rule is kept, written back as it came, and not enforced (`xlsx.dataValidation`, kept). |
| `items` | A list typed into the rule: the file's `"Yes,No,Maybe"`, as the items between its quotes cut at the commas (a doubled quote stands for one); at most `MAX_DV_INLINE_CHARS` characters in all and `MAX_DV_INLINE_ITEMS` items, else the formula text is a formula. Written back as `"a,b"` with a quote doubled. |
| `allowBlank`, `showInputMessage`, `showErrorMessage` | The flags of the file. |
| `hideDropDown` | The file's `showDropDown="1"`, which HIDES the arrow of a list (the attribute is inverted in the file format; the schema's default, false, shows it). The editor names it for what it does. |
| `errorStyle` | `warning` or `information`; absent is the file's default, `stop`. |
| `errorTitle`, `error`, `promptTitle`, `prompt` | The words, at most 32 and 255 characters. Text, never markup. |
| `imeMode` | `ST_DataValidationImeMode`, kept and written back; the editor has no input method to set. |

The attributes of the file's `dataValidations` element beside its list (`disablePrompts`, `xWindow`, `yWindow`) are kept on the sheet (`DvSettings`, one flat key `dvSettings` in a shared workbook); `disablePrompts` hides the
prompts of every rule of the sheet, the two positions are kept and written back.

## What is judged, and when

| What | Judged? |
| --- | --- |
| A typed entry in the cell editor | Yes (Enter, Tab, or leaving the cell commits it). |
| An entry typed in the formula bar | Yes (when it loses the focus). |
| A value chosen from the list | It is one of the list's own, written as a typed entry (through the same code); it is not judged again. |
| The text of a paste from outside the grid (a table of cells) | Yes, cell by cell: a cell a `stop` rule does not allow is not written, and the notice says how many were left out and the message of the first; a cell that a `warning` or `information` rule would ask about is written and counted (a paste cannot ask about each cell), and the notice says so. |
| A paste of cells copied inside the grid | **No.** The cells bring their content as it was; the rules are not copied with them (a rule is a place, not a property of the cell). The same is understood of Excel (UNVERIFIED). |
| A fill by the handle (and `Ctrl+D`) | **No.** Documented and unowned (`documentation/sheets/TODO.md`). |
| A cleared cell (Delete, an empty entry) | No: clearing is never stopped. `allowBlank` is kept and written back; the editor does not read more into it. |
| A formula typed in (`=...`) | No: the entry is not calculated before it is written, and a value a formula calculates is never judged. |
| An undo, a redo, a peer's edit, a value set by a host | No. |

A rule whose `showErrorMessage` is off allows what it would stop (the file's meaning of the flag).

## What an entry has to be

The entry is what the cell would hold: blank is nothing, text that is a number is a number, a date typed in a form the editor reads (`yyyy-mm-dd`, `mm/dd/yyyy`, `dd-mm-yyyy`) is its serial in the workbook's date system, anything else is text.
These are the editor's readings, UNVERIFIED in Excel.

| Type | The entry is allowed when |
| --- | --- |
| `none` | Always (the rule is its messages). |
| `whole` | It is an integer (a number that is a whole number: `2.0` and `1e2` are). |
| `decimal` | It is a finite number. |
| `date` | It is a number from 0 to the last date of the system (a date typed in is its serial). |
| `time` | It is a number from 0 up to, not including, 1 (a day fraction). A time typed as `h:mm`, `h:mm:ss`, with `AM` or `PM` (read the same in every locale, and `25:00` or `10:60` is text) is stored as its day fraction, as a typed date is its serial, with a time number format in the style typed when the cell shows no time yet: so what the rule allows is what the cell holds. Text that is not a time is not allowed. This is how every cell takes a typed time, not only the cells of a rule (the way Excel stores a typed time; UNVERIFIED, no Excel was available), and a `textLength` rule counts the characters of the number stored, as it does for a typed date (a typed `10:00` is `0.4166666666666667`, 18 characters, not the five of the text; UNVERIFIED in Excel). |
| `textLength` | The number of characters of the entry (of a number, of its text: `007` is the number 7, one character) compares as the operator says. |
| `list` | It is one of the items. A list typed in is compared exactly after trimming (so `Yes` and `yes` differ); a list read from cells without regard to case, and a number by value. |
| `custom` | The formula, run with the entry in the cell, is true (a true boolean or a number that is not 0; text and an error are false). |

The bounds are the numbers the formulas give (a bound may be a cell, a name, `TODAY()`; text that is a number or a date is read as one); `between` and `notBetween` include their ends. A bound that is not a number, is an error,
cannot be run, or a list that is an error, makes the rule **not applicable**: the entry is allowed and it is counted (`DvStatus.unevaluable`). A rule whose formula the engine cannot calculate is the same.

### The question

An entry that is not allowed asks first, with the rule's own title and message (the editor's own words, "Invalid entry" and "This value does not match the data validation rule for this cell.", when the file has none):

| Style | Buttons (the first has the focus) | What they do |
| --- | --- | --- |
| `stop` | Retry, Cancel | Retry leaves the editor open on the cell; Cancel gives the entry up. |
| `warning` | No, Yes, Cancel | No leaves the editor open; Yes writes the entry; Cancel gives it up. |
| `information` | OK, Cancel | OK writes the entry; Cancel gives it up. |

The question is a modal alert dialog (`role="alertdialog"`, named by its title, described by its message, the focus on its first button and kept among its buttons by Tab, Escape is Cancel, the focus goes back when it closes);
its title and message are text nodes.

## The list

A cell with a list rule that does not hide its arrow shows a button at the right edge of the cell (`aria-haspopup="listbox"`, `aria-expanded`, named "Show the list of values for A2"), a click on which, or Alt and the down arrow on
the grid, opens the list under the cell. The list is an ARIA listbox (`role="listbox"` named "Values for A2" with `aria-activedescendant`, each option `role="option"` with `aria-selected`, `aria-posinset` and `aria-setsize`)
that has the focus while it is open: the arrows, Home, End, Page up and Page down move the active option, Enter chooses it (the cell is written as a typed entry, the list closes, the grid has the focus again), Escape closes without choosing,
Tab closes and goes on, and typing finds an option (a letter goes to the next that starts with it, more letters narrow it, a pause of 800 milliseconds (`DV_TYPE_AHEAD_MS`) starts again). Alt and the down arrow are taken from the grid
whole when there is a list to open (the selection does not move). The list is DOM over the canvas, like the remote selections and the objects: no `innerHTML`, every option and note is a text node, nothing takes a pointer
event outside the button and the list, and keyboard movement of the grid is as it was when the list is closed.

The items of a list read from cells are their values as text (a number is its text; the number format of the source cells is not applied: unowned, `TODO.md`), blank cells are no item, in the reading order of the range;
the dropdown shows a window of eight options (`DV_VISIBLE_OPTIONS`) at a time, at most `MAX_DV_DROPDOWN_OPTIONS` of the list (each cut at `MAX_DV_OPTION_CHARS` characters) and says in a note, as text, how many it shows of how many
(a list the checker reads only up to `MAX_DV_LIST_ITEMS` says "more than"); the wheel of the mouse moves the window by three options (`DV_WHEEL_OPTIONS`) so that any option can be reached and clicked, and a key brings the active option back into it; every item of the list up to that is still judged, shown or not.

The prompt of a rule that shows it (`showInputMessage` with a title or a message, and the sheet's `disablePrompts` off) shows under the selected cell as text in a status element.

## What is bounded

The formulas of a rule (bounds, a source, a custom formula) run in the same read-only rule context as a conditional format rule: a formula cell is the value stored in it, nothing is written, marked in the graph or emitted,
and everything a run may produce is bounded (`MAX_CF_RUN_OUTPUT`). What is added here is per operation, not per frame: one edit, or one paste, is one operation, with its budgets filled again (`begin`). What is over a bound
is allowed and counted (`DvStatus`), and the editor tells it (`dvToldOf`: "a data validation rule on this sheet is too large to check...").

| Bound | Value | What it bounds |
| --- | --- | --- |
| `MAX_DV_FORMULA_COST` | 200,000 | The estimate (`cf-cost.ts`, units of work, not a time) of one run of a formula of a rule; a formula over it is not run (`tooExpensive`). |
| `MAX_DV_WORK_PER_OP` | 4,000,000 | The units of work all the formulas of one operation (an edit, a paste of many cells) may cost together (`overBudget`). A list or a bound that does not depend on the cell is run once for the operation. |
| `MAX_DV_PROBES_PER_OP` | 5,000,000 | The looks at the ranges of rules one operation may make (a cell tested against a range is one). |
| `MAX_DV_LIST_ITEMS` | 32,768 | The items read from a source. |
| `MAX_DV_DROPDOWN_OPTIONS` | 1,000 | The options a dropdown shows. |
| `MAX_DV_OPTION_CHARS` | 255 | The characters of an option shown. |
| `MAX_DV_RULES_PER_SHEET` | 5,000 | The rules of a sheet (a file's rules past it are cut in file order and told). |
| `MAX_DV_RANGES_SHEET` | 50,000 | The ranges of all the rules of a sheet. |
| `MAX_DV_RANGES_PER_RULE` | 1,024 | The ranges of one rule. |
| `MAX_DV_RULES_ROOM` | 20,000 | The rules of a shared workbook over all its sheets. |
| `MAX_DV_FORMULA_CHARS` | 2,048 | The characters of a formula of a rule (the reader reads 8,192: a rule between is not kept, `xlsx.package.sizeLimit`). |
| `MAX_DV_INLINE_CHARS` | 255 | The characters of a list typed in. |
| `MAX_DV_INLINE_ITEMS` | 128 | The items of a list typed in. |
| `MAX_DV_TITLE` | 32 | The characters of a title. |
| `MAX_DV_MESSAGE` | 255 | The characters of a message. |

An entry is never rejected for an internal reason: the checker catches whatever a rule, a formula or a value does (`status.errors`), and an entry it could not judge is written. The hostile-value matrix (every type against
errors, `NaN`, `Infinity`, blank, booleans, text, dates, huge numbers, `__proto__`) is `dv-matrix.test.ts`; the expensive formulas, the lists over 90,000 and 200,000 cells, a paste under 5,000 rules, a peer's hostile rules and a file's rules by the hundred thousand run in child processes with a limited heap (`dv-hostile.test.ts`, `export/dv-hostile-model.test.ts`, the reader's `read/dv-hostile.test.ts` and the writer's `write/writer-memory.test.ts`).

## Collaboration (schema 10)

A sheet's `meta` map carries a flat key `dv:<id>` for each rule and `dvSettings` for the attributes of the list (`documentation/collaboration.md`). A version 9 client is refused once a room holds one (the stamp is written
when a client attaches, when a file replaces a room, and before a rule is written again), a rule is written when a file is opened and again only to follow an edit of the lines or sheets its formulas name or a sort, every
value read from a peer is rebuilt (`sanitizeDvRule`), and `getCollabBlockers` lists `collab.dvRulesOverCap`.

## Import and export

Every attribute of CT_DataValidation and CT_DataValidations is read, kept and written: `type`, `operator`, `errorStyle`, `imeMode`, `allowBlank`, `showDropDown`, `showInputMessage`, `showErrorMessage`, `errorTitle`, `error`,
`promptTitle`, `prompt`, `sqref`, `formula1`, `formula2`, and `disablePrompts`, `xWindow`, `yWindow`. The writer does not write what is the schema's default (`type="none"`, `operator="between"`, `errorStyle="stop"`, a flag that
is off) and checks every value again (`write/data-validation.ts`: a rule it cannot write is left out and told `xlsx.dv.dropped`); the package validator (`validate-data-validation.ts`) checks the element on top of the schema
allow-list. The loss ids are in `documentation/import-loss.md`.

The Excel 2010 form (`x14:dataValidations` in the sheet's `extLst`) is **not read**: it stays in the kept extension list, is written back with it, is not enforced and offers no list, and is told on import and on export as
`xlsx.dv.crossSheet` (kept). A list that refers to another sheet is read in its main form (`Sheet2!$A$1:$A$5`, a name, a reference), which the formula engine resolves.

## What the editor does not do

- No manager to make, edit or delete a rule: rules come from a file (or a host), and are replaced whole when a file is opened (the plan has no later entry for a manager: unowned, `TODO.md`).
- No marker on cells that hold a value a rule does not allow ("circle invalid data"; optional in the plan, not done).
- No fill or paste of cells copied inside the grid is judged, and a formula typed in or calculated is not.
- The number format of the cells of a list's source is not applied to its options.
- The Excel 2010 form is kept, not read (above).
- `allowBlank` and `imeMode` have no effect in the editor.
