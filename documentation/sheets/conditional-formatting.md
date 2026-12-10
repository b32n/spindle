# Conditional formatting: what the editor does (S17)

This is the exact reading the editor has of the rules of a sheet's conditional formatting: how a rule is evaluated for a cell, which rule wins where two apply, what is drawn, and what is bounded. It is the contract of
`packages/sheets-core/src/cf-eval.ts`, `cf-style.ts`, `cf-icons.ts` and the canvas renderer, and `cfEvalDocs.test.ts` pins the figures below to the constants in the code.

**Nothing here is verified against Excel (D8).** The shape of the rules (the kinds, their attributes, the thresholds, the icon sets) is that of ECMA-376 as `sml.xsd` defines it (CT_CfRule, CT_ColorScale, CT_DataBar,
CT_IconSet, CT_Cfvo, ST_CfType, ST_ConditionalFormattingOperator, ST_TimePeriod, ST_CfvoType, ST_IconSetType); it is the only text of the standard on hand, so clause numbers are not quoted and what the standard's prose says
about the meaning of an attribute is not available. Every sentence below about what a rule DOES is the editor's own reading, UNVERIFIED. Where a table says "decided", the editor chose a reading and Excel may differ.

## What the schema defines, and what the editor makes of it

The text of ECMA-376 is not on hand; `sml.xsd` (transitional) is, and what follows is its definitions, quoted from the element and attribute declarations. Clause numbers are not given (unverified), and the schema says nothing of what a rule MEANS: the rest of this page is the editor's reading, UNVERIFIED in Excel.

| Definition (sml.xsd) | What it says | What the editor does |
| --- | --- | --- |
| `CT_ConditionalFormatting` | One or more `cfRule` and an optional `extLst`; attributes `sqref` and `pivot` (default false) | A block is its ranges and its rules; one rule is one `CfRule` with the block's ranges. `pivot="1"`: the rules are kept as written, not applied. |
| `CT_CfRule` | Children in order: `formula` (0 to 3), `colorScale`, `dataBar`, `iconSet`, `extLst`. Attributes `type` (`ST_CfType`), `dxfId`, `priority` (required, `xsd:int`), `stopIfTrue` (default false), `aboveAverage` (default true), `percent` (default false), `bottom` (default false), `operator`, `text`, `timePeriod`, `rank` (unsigned int), `stdDev` (int), `equalAverage` (default false) | The 18 `type`s become 12 kinds; every attribute is checked against its type; an attribute the editor does not model keeps the rule's element (`raw`), the rule is still applied. |
| `ST_CfType` and `ST_ConditionalFormattingOperator` | The type names (`expression`, `cellIs`, `colorScale`, `dataBar`, `iconSet`, `top10`, `uniqueValues`, `duplicateValues`, `containsText`, `notContainsText`, `beginsWith`, `endsWith`, `containsBlanks`, `notContainsBlanks`, `containsErrors`, `notContainsErrors`, `timePeriod`, `aboveAverage`) and the eight operators | A `type` or an `operator` outside the lists is a rule the format does not define: not kept (`xlsx.cf.unsupported`). |
| `ST_TimePeriod` | `today`, `yesterday`, `tomorrow`, `last7Days`, `thisMonth`, `lastMonth`, `nextMonth`, `thisWeek`, `lastWeek`, `nextWeek` | All ten are evaluated (below). |
| `CT_ColorScale` | `cfvo` two or more, `color` two or more | Two or three stops are applied; four or more are kept as written, not applied (`xlsx.conditionalFormatting`). |
| `CT_DataBar` | `cfvo` exactly two, `color` one; `minLength` (default 10), `maxLength` (default 90), `showValue` (default true) | As the schema; a data bar whose `cfvo` are not two is not valid (not kept). The lengths are percentages in the editor: a value over 100 keeps the element as written. |
| `CT_IconSet` | `cfvo` two or more; `iconSet` (`ST_IconSetType`, default `3TrafficLights1`), `showValue` (default true), `percent` (default true), `reverse` (default false) | The 17 names of `ST_IconSetType` are applied. The schema allows any number of `cfvo` from two; the editor requires the number of icons the name gives (3, 4 or 5) and does not keep a set with another (`xlsx.cf.unsupported`): this check is the editor's, not the schema's. |
| `CT_Cfvo` | `type` (`ST_CfvoType`: `num`, `percent`, `max`, `min`, `formula`, `percentile`), `val`, `gte` (default true), an `extLst` | A `val` of a number type is a finite number; of `formula`, a formula relative to the anchor cell. |
| `CT_Dxf` (the `dxfs` of `styles.xml`) | font, number format, fill, alignment, border, protection and an `extLst`, in that order, each optional | Read: font flags and colour, number format code, fill, borders. Alignment and protection are not part of what the editor applies. |

The Excel 2010 form of a rule (`x14:conditionalFormatting`, `x14:cfRule`, `x14:dataBar`, `x14:iconSet`, `x14:cfvo`) is not in `sml.xsd` (it is defined by Microsoft's [MS-XLSX], whose text is not on hand either); it is kept as written, never interpreted.

## What is evaluated, and when

The canvas asks the workbook for a painter of the sheet (`workbook.getCfPainter(sheetId, options?)`) and, for each cell it shows, calls `painter.resolve(row, col, cell?)`. The painter works out what the rules do to THAT cell and
nothing else (a sheet of a million rows costs what its screen costs), and keeps the result until a cell, a sheet, a name, the rules or the day changes. It reads the workbook and never writes it: a rule's formula is not a cell,
so it is run by the engine with the shown cell as the current cell by a runner that reads the stored value of a formula cell, writes no cell, marks nothing in the formula graph and emits no event. A rule that reads cells
formatted by the same rule is therefore no cycle.

| What | Reading |
| --- | --- |
| Which cells a rule is about | The cells in its ranges. The ranges follow insert, delete and sort of rows and columns (stable ids, resolved when read); a range whose lines were all deleted is gone and the rule is not applied there. |
| The anchor of a rule's formulas | The top left cell of the first range of the rule's block in the file, held as the ids of its row and column (taken once, when the file is opened) and read where those lines are now: a relative reference in a formula is relative to the cell being evaluated as it was relative to the anchor in the file. When the anchor's row or column is deleted it is the line after it (as the top left corner of a range is); a rule from a peer without one uses the top left cell of its first range that is left. So a rule's formulas do not change meaning when the first range is deleted or moves. |
| A sort | The rules stay over the rows that were sorted: the ids at their corners, at their anchor and inside their formulas are the ids now at those places (a rule is a place on the sheet, its formulas read the places they were written for), in the transaction of the sort. |
| A delete of the line a relative reference is on | A relative reference to a single cell whose row (or column) is deleted moves to the line that takes its place (the first one after the deleted block, the last before it when none is after), so `$B5>6` over `A5:A10` goes on reading its own row's `B` when row 5 is deleted; an absolute reference to a deleted line is `#REF!`, as in a cell's formula (UNVERIFIED in Excel). The ranges inside a formula shrink as they do in a cell's. |
| A formula the engine cannot calculate, or over the bounds of a tree | The rule is kept as written and is not applied (`xlsx.conditionalFormatting`). |
| An error, a `#REF!` or a thrown error in a rule's formula | The value of the formula is the error value; the rule is false for that cell (counted in `status.errors`). |
| Names and other sheets in a formula | Work as in a cell: names are replaced by what they refer to, `Sheet2!A1` reads that sheet. |
| A volatile function in a rule's formula or in a name it uses | The rule's results are made again for each frame (never inside the loop over cells of one frame), so `RAND()` gives one value per cell per frame; a frame that goes on where a cut one stopped keeps what it made. A threshold that is a formula with a volatile function (`TODAY()`, `RAND()`) is made again for each frame too, and when the day changes: the statistics' numbers it gives are never older than the frame. |
| A formula that costs too much | The cost of one run of a formula is estimated from its tree (below). A rule with a formula over `MAX_CF_FORMULA_COST` is NOT applied (`status.tooExpensive`): it is never run, nothing throws and nothing is painted again for it; the other rules are applied. The estimate is made again when the number of cells the sheet stores doubles or halves, so a rule that was too expensive for a big sheet is applied when the sheet is small again. |

## Which rule wins

The rules of a sheet are sorted by priority (a lower number first), then by id in code-unit order. A cell goes through the rules whose ranges contain it, in that order.

| What | Reading |
| --- | --- |
| A rule that is true | It formats the cell. For a colour scale, a data bar and an icon set "true" means the cell is a number and the rule has all it needs (the thresholds are numbers). |
| `stopIfTrue` | When a rule that has it is true of the cell, the rules after it (of a lower priority) are not looked at for that cell. |
| The same property from several true rules | The rule of the higher priority wins it. The properties it does not set come from the next rule that sets them. |
| The properties | Bold. Italic. The decoration (underline, its kind and strike-through, as one: a rule that sets any wins all three). The font colour. The fill (the background colour, the pattern and its colour, and a colour scale's colour: they compete as one). Each of the four borders. The number format. The data bar. The icon. |
| A flag that is `false` in a rule's format | It switches the cell's own off (`bold: false` makes a bold cell plain). A strike-through that is switched off alone leaves a cell that was struck through with no decoration. |
| One data bar and one icon per cell | The rule of the highest priority that has one. |

## Over the cell's own look (S6)

| What | Reading |
| --- | --- |
| The cell's style | The conditional format is laid over it, field by field: the cell's own style, or the default format of its row or its column for an empty cell, is what is under it. |
| The number format | A rule's number format REPLACES the cell's for what is shown (its Excel code is read with the function a file import uses for a cell's). The stored value is never changed. |
| The borders | A rule's border lines are drawn as the cell's own are (the same line kinds), in the pass that draws all borders. |
| The text | `showValue` false on the data bar or icon set that is drawn hides the cell's text; the icon or the bar stays. |

## The kinds

"Value" is the value stored in the cell (a formula cell's calculated value). "Blank" is a cell that holds nothing. The comparisons are the engine's own (`compareValues`, `excelEqual`).

### cellIs

| Operator | True when |
| --- | --- |
| `equal` | The engine's equality: numbers by value, text without regard to case, a boolean with a boolean; text never equals a number (`"1"` is not `1`, `""` is not 0). |
| `notEqual` | Not that. |
| `lessThan`, `lessThanOrEqual`, `greaterThan`, `greaterThanOrEqual` | The engine's ordering, the one `=A1>5` has in a cell: both numbers (or text that reads as one, TRUE and FALSE as 1 and 0) by value, otherwise the two as text without regard to case. A rule and the formula `=A1>5` mark the same cells. This is not Excel's order (numbers, then text, then booleans, no reading of text as a number): Excel marks TRUE for `greaterThan 5` and not the text `'10'`; here it is the other way round, as the engine's own `=A1>5` has it. A blank takes the zero value of the other side (0, `""` or FALSE): decided, a blank cell is less than 1 and equal to 0. |
| `between` | The value is at or above the first operand and at or below the second (both ends included). |
| `notBetween` | Not that. |

The operands are formulas: a constant, a reference (relative to the anchor), anything. An operand that is an error makes the rule false, and so does a cell whose value is an error (`#N/A`, `#DIV/0!`, ...), for every operator, `notEqual` and `notBetween` too: an error has no place in the order of values. A rule that throws in a frame for any other reason is not applied, not tried again until the rules are made again, and counted once in `status.errors`; the canvas never sees the exception.

### expression, and the four file types that are only a formula

`expression` is true when its formula's value is a number other than 0 or the boolean TRUE (the engine's `IF`); text, a blank and an error are false; the first value of an array stands for it. The rules the file calls
`containsBlanks`, `notContainsBlanks`, `containsErrors` and `notContainsErrors` are evaluated through the formula the file gives them (the editor does not rewrite them), as an `expression`.

### top10

| Attribute | Reading |
| --- | --- |
| Which cells count | The numbers in the rule's ranges (text, blanks, booleans and errors do not). A cell that is not a number is false. |
| `rank` | The number of values that are top (or bottom). A rank over the count is all of them. |
| `percent` | The number is `max(1, floor(count * rank / 100))`: rounded down, and at least one. Decided. |
| `bottom` | The lowest values instead of the highest. |
| Ties | Included: every cell equal to the last value in the top (or bottom) is in it, so more than `rank` cells can be. |

### aboveAverage

| Attribute | Reading |
| --- | --- |
| Which cells count | As in top10: the numbers in the ranges. |
| (none) | The value is above the mean of the numbers. |
| `aboveAverage="0"` | Below the mean. |
| `equalAverage` | The mean itself counts (at or above, at or below). |
| `stdDev` | The edge is the mean plus (above) or minus (below) `stdDev` standard deviations; the standard deviation is the sample one (n - 1; 0 for fewer than two numbers). Decided. |

### duplicateValues and uniqueValues

A value is counted with the other cells of the rule's ranges that have the same value: numbers by value, text without regard to case, booleans. A blank (and the empty text) is not counted and is never formatted. `duplicateValues`
is true when the value occurs more than once, `uniqueValues` when it occurs once.

### containsText, notContainsText, beginsWith, endsWith

The cell's value as text (a number or a boolean as the engine writes it, a blank as the empty text) is compared with the rule's text, without regard to case: `containsText` when it contains it, `notContainsText` when it does
not (a blank cell does not contain it, so it is true), `beginsWith`, `endsWith`. The characters `?` and `*` are NOT wildcards (decided; the formula the file writes for the rule is `SEARCH`, which treats them as such). An error cell (`#N/A`) holds no text to find: `containsText`, `beginsWith` and `endsWith` are false for it and `notContainsText` is true, as the file's own `ISERROR(SEARCH())` formulas say (not checked in Excel).

### timePeriod

The cell's value must be a date serial (a number; its whole-day part is used); any other value is false. "Today" is the date of the clock the host gave (`now`, default the system's), in the workbook's date system.

| Period | True when the day is |
| --- | --- |
| `today`, `yesterday`, `tomorrow` | Today, the day before, the day after. |
| `last7Days` | From six days before today to today (seven days, today included). |
| `thisMonth`, `lastMonth`, `nextMonth` | In the calendar month of today, the one before, the one after. |
| `thisWeek`, `lastWeek`, `nextWeek` | In the week (Sunday to Saturday) of today, the one before, the one after. Weeks begin on Sunday: decided. |

### colorScale

A scale has two or three stops, each a threshold and a colour. The cell must be a number; the colour is the linear interpolation, in each of red, green and blue, between the two stops its value is between. A value at or
below the first stop has the first colour, at or above the last the last (the colours are clamped; when the stops are the same number, a value at or below it has the first colour). Stops whose numbers are not in order are put in order by taking the highest so far. The colour is the cell's background
and competes for the fill with a rule's own fill by priority.

| Threshold | Its number |
| --- | --- |
| `min`, `max` | The lowest and the highest number in the rule's ranges. |
| `num` | The value. |
| `percent` | `min + (max - min) * value / 100`. |
| `percentile` | The value-th percentile of the numbers (linear between the two nearest, as `PERCENTILE.INC`). |
| `formula` | The formula's value, evaluated once for the anchor; one that is not a number makes the rule not apply. |

### dataBar

One solid colour (the rule's `color`); only the main rule is drawn (the Excel 2010 extension: negative bars, gradient, axis, border, own colours, is kept and saved back and is NOT drawn: `xlsx.cf.dataBarExt`). The cell must be a number. The
thresholds are those of a colour scale (the first the left end of the scale, the second the right end).

| What | Reading |
| --- | --- |
| The length | `minLength + (maxLength - minLength) * t`, as a percentage of the cell's width inside a margin of one pixel on each side, with `t` = (value - first) / (second - first) cut to 0..1. |
| The defaults | `minLength` 10 and `maxLength` 90, as `sml.xsd` gives them for CT_DataBar (`default="10"` and `default="90"`). |
| Both ends the same | The bar is the longest. |
| A negative value | Drawn as any value between the two ends: the bar is longer the higher the value is, from the left edge. There is no axis and no second colour (an approximation, not what Excel draws for negative values, UNVERIFIED). |
| `showValue` false | The cell's text is not drawn. |

### iconSet

All 17 sets of ST_IconSetType are drawn as vector shapes (`cf-icons.ts`: arrows, flags, circles, traffic lights with a rim, signs, symbols with and without a circle, signal bars, quarters, red to black). What each icon looks like is the editor's own
drawing, UNVERIFIED; the order of the icons of a set is from the lowest bucket to the highest.

| What | Reading |
| --- | --- |
| The icon of a cell | The highest threshold the value reaches: the value is at or above it (`gte`, the default) or above it (`gte="0"`). The first threshold is the lowest icon whatever the value is. The cell must be a number. |
| The thresholds | As in a colour scale: `min`, `max`, `num`, `percent`, `percentile`, `formula`. |
| `reverse` | The icons in the opposite order (the highest bucket gets the first icon). |
| `percent` (the attribute of the icon set) | Not interpreted beyond the type of each threshold (`percent` as the type of a threshold is read as a percent of the range). The attribute is kept and written back. |
| `showValue` false | The cell's text is not drawn. |
| Custom icons and "no icon" of the Excel 2010 extension | Kept and saved back, not drawn (`xlsx.cf.iconSetExt`). |

## What is drawn

| Pass of the canvas | What |
| --- | --- |
| Background | The rule's fill or the colour scale's colour, then the data bar (a rectangle at the left of the cell: x + 1, y + 2, the length of the bar, the cell's height less 4). A merged region has the conditional format of its anchor cell. |
| Content | The icon, at the left of the cell, 2 pixels from its edge and centred on its height, `min(cell height - 4, 16)` pixels square; the text starts after it. Nothing is drawn when the cell has no room for it. Then the text, with the number format a rule gave. |
| Borders | The rule's borders with the cell's own. |

## What is bounded

The constants are in `cf-eval.ts` and `cf-cost.ts`. Past a bound a rule or a cell gets no conditional format and the painter counts it in its `status`; none of this is a loss item (the file is kept as it is).

| Constant | Value | What |
| --- | --- | --- |
| `MAX_CF_SCAN_CELLS` | 250,000 | The most stored cells the walk of one set of ranges (for the statistics of top 10, average, repeats, the ends of a scale, a bar or an icon set) visits. A rule over it is not applied: `status.overScan`. |
| `MAX_CF_STATS_RETAINED` | 4,000,000 | The most numbers and counted values the finished walks of one painter hold in all (32 MB of numbers). A walk that would take it over is treated as one over `MAX_CF_SCAN_CELLS`. |
| `MAX_CF_CELLS_PER_RESOLVE` | 30,000 | The most cells a frame gives conditional formatting to. |
| `MAX_CF_WORK_PER_FRAME` | 500,000 | The most units of work in a frame: one for a rule tried on a cell, what the estimate below gives for a formula run, `CF_SCAN_CELL_COST` for a cell walked for statistics. The clock (`MAX_CF_FRAME_MS`) is the bound that works first; the units are a cap of last resort. |
| `CF_FORMULA_BASE_COST` | 10 | The cost of running a formula, before its nodes. |
| `CF_RANGE_CELL_COST` | 2 | The cost of one cell of a range that a formula reads. |
| `CF_OVERSIZED_RANGE_CELLS` | 100,000 | A range of more cells than this is read by the engine with one pass over the cells the sheet stores (as a whole column is), not cell by cell. |
| `CF_UNKNOWN_SIZE` | 1,000 | The size of an array or text that a function works on when the formula does not write it as a number (`SEQUENCE(A1)`). |
| `MAX_CF_RUN_OUTPUT` | 200,000 | The most characters and array elements the calls of a rule's run may make beyond the largest argument of each call, whichever function it is (`SUBSTITUTE`, `REPLACE`, `CONCAT`, `CONCATENATE`, `TEXTJOIN`, `REPT`, `TEXT`, `SEQUENCE`, `FIXED`, `DOLLAR`, `BASE`, `ROMAN`, `TRANSPOSE`, the others of the array and element-wise ones, and the operators `&` and the element-wise operators): the size is worked out from the arguments and asked before the call allocates, so a chain pays at every link. The run that asks for more is a `#NUM!`, nothing was allocated for it, and the rule is blocked (counted in `tooExpensive`). What a function reads from a cell is not counted: it exists already (a function that joins a range of long texts makes a text as long as the range). A cell's own formula has no such bound. |
| `MAX_CF_SLOW_REMEMBERED` | 256 | The most formulas a painter remembers to have been measured slow (see below), oldest forgotten first. |
| `CF_SPAN_FACTOR` | 4 | How many times a reference over several sheets (`Sheet1:Sheet5!A1`) is costed: the number of sheets it spans is not known to the estimate. |
| `MAX_CF_FORMULA_COST` | 5,000 | The most units one run of a formula may cost for its rule to be applied: about 2,500 cells of a range for each cell the rule formats. |
| `CF_SCAN_CELL_COST` | 6 | The cost of a cell walked for statistics. |
| `CF_SCAN_CHUNK` | 256 | The cells walked between two looks at the work done and the clock. A walk always goes on by at least this many cells in a frame it is asked in. |
| `MAX_CF_FRAME_MS` | 20 | The most milliseconds a frame spends (by the clock the host gave, looked at every `CF_CLOCK_STRIDE` steps, before each formula and every `CF_SCAN_CHUNK` cells of a walk). |
| `CF_CLOCK_STRIDE` | 32 | The steps between two looks at the clock. |
| `MAX_CF_CELL_CACHE` | 100,000 | The most cell results kept for one generation of the values; past it the cache is cleared. |
| `CF_DEFAULT_BAR_MIN` | 10 | A data bar's `minLength` when the rule gives none. |
| `CF_DEFAULT_BAR_MAX` | 90 | A data bar's `maxLength` when the rule gives none. |

### What the frame bound is, and what it is not

A frame (what is between two calls of `painter.begin()`, which the canvas makes once for each frame it paints) takes at most `MAX_CF_FRAME_MS` by the clock, checked often: every `CF_SCAN_CHUNK` cells of a statistics walk, before each
formula run and every `CF_CLOCK_STRIDE` steps otherwise. A cell the frame has no room for is painted without conditional formatting in that frame, `status.overBudget` counts it and `onInvalidate` is called once, so the host paints
again; what was resolved is kept, so the next frame goes on where the last stopped. What a frame can overrun by is ONE uninterruptible step: a single call of the engine (a formula run: it is what the cost estimate keeps short), or the
sort of the numbers of a finished walk (up to 250,000 of them: a few tens of milliseconds on the machine this was measured on). Nothing else is unbounded.

The statistics of a rule (the numbers of its ranges for top 10, above average, the ends and percentiles of a scale, a bar or an icon set, the counts of repeats) are made by WALKING the cells inside its ranges, which is charged to the frame
(`CF_SCAN_CELL_COST` units a cell) and RESUMABLE: when the frame has no room left the walk stops where it is and the cells that need it wait (`status.overBudget`, `onInvalidate`); the next frame goes on from there, and the rule is
applied once the walk is complete and never before. A big range therefore takes some frames to appear (a walk of 200,000 cells takes about twenty frames on the machine this was measured on; the figure is not a guarantee) and the
canvas stays usable meanwhile. Rules with the same ranges share one walk (the rules about repeats keep their own, as they count values). A walk is kept while the cells inside its ranges are as they were: the sheet keeps a log of
the last cells that changed (512 of them, `getCellChangesSince`), and an edit of a cell outside the ranges, a change of a name or of the sheets, does not walk again; an edit inside, a change of the rules or of the order of rows and
columns does, and so does an edit when the log no longer reaches back. A rule whose thresholds are formulas makes its thresholds again whenever anything changed (the formula may read a cell outside the ranges), without walking again.

The COST of a formula is estimated before it is run, from the engine's own tree (`cf-cost.ts`): `CF_FORMULA_BASE_COST` for the run, one unit for each node, and `CF_RANGE_CELL_COST` for each cell of each range it reads. The engine reads
the cells of an ordinary range one by one (the area), a whole column or row and a range of more than `CF_OVERSIZED_RANGE_CELLS` cells by one pass over the cells the sheet stores and then a grid of the sheet's used extent (so the estimate is the stored cells and the rows or columns
of the extent: a sheet that stores a hundred cells and one at row 1,000,000 costs a million for a whole column; the spill regions of formulas are not in the extent), and `INDIRECT` and `OFFSET` read a range that is known only when they run
(costed as a whole column). The functions that make an array of a size they are given (`SEQUENCE`, `RANDARRAY`, `REPT`) are costed by the size when it is a number written in the formula, and those that work on all of an array
(`UNIQUE`, `SORT`, `FILTER`, `TEXTJOIN`, `MMULT`...) by the largest array they are given; a size that is not a number written in the formula is `CF_UNKNOWN_SIZE`. A range with one corner relative and one absolute is as big for the first and the last cell of the rule as `$A$1:A1` grows, and the larger counts. The
units are an estimate of work, NOT a time: they were chosen from measurements of the engine on the machine this was written on (a simple comparison about 4 microseconds; a cell of a range about half a microsecond; a column of a sheet
that stores 200,000 cells about a tenth of a second), so a unit is about a third of a microsecond there, and a slower machine takes longer for the same units. A formula that costs more than `MAX_CF_FORMULA_COST` is not run and its
rule is not applied; one that costs less is charged to the frame by its estimate, so a frame holds as much work as it has room for. A single call of the engine cannot be interrupted, which is why a formula that would take a hundred
milliseconds for each cell is refused rather than run and cut. The estimate has a backstop: a formula whose run is measured to take longer than a frame (`MAX_CF_FRAME_MS`) blocks its rule from then on (counted in `tooExpensive`) for as long
as the painter lives, not only until the rules are made again: a painter remembers the formulas (rule id, anchor and text of the trees) it measured slow, at most `MAX_CF_SLOW_REMEMBERED`, and a rebuild of the same rules does not give
them another run. What a formula makes beyond its arguments, by any function or by `&`, is bounded inside the run by `MAX_CF_RUN_OUTPUT` whatever size it reads from a cell, so the size of what a run makes cannot make it slow or take the memory of the tab (the text and array a function reads from the sheet are not made by the run and are not counted). What stays: a function the
estimate has no weight for, or a formula that reads a cell holding a very long text many times (each read of a cell is one unit however long its text), costs one slow run before it is refused, and one more each time the painter is made
again (a new sheet, a new grid).

A practical limit: a duplicate-count rule written as a formula over a long absolute range, such as `COUNTIF($A$1:$A$3000,A1)>1`, costs more than `MAX_CF_FORMULA_COST` (3,000 cells at 2 units each, with the base cost and nodes, is over 5,000) and is not applied (`tooExpensive`). A range of up to about 2,500 cells is the most such a formula can read; for a longer column use the "duplicate values" rule, which is walked in steps and has no such limit.

The results are kept for a "generation" of the values: the workbook's counter of changes of any cell of any sheet, of the sheets and of the names (any edit that could change a rule's result moves it: coarse and correct), the structure
of the rules (the rules, the order of rows and columns, the heirs of deleted corners) and the day (a rule about time). The counters of `status` (`overScan`, `overBudget`, `errors`, `tooExpensive`) count since the painter was made, and
`version` changes whenever what `resolve` gives could. A canvas calls `onInvalidate` from inside a frame: it queues one more paint, and must not invalidate unconditionally from that callback.

Formulas are bounded where they are made (256 nodes, 32 levels, 2,048 characters, see `conditional-format.ts`) and again where they are run.
