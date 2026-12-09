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
| The anchor of a rule's formulas | The top left cell of the FIRST range of the rule where it is now: a relative reference in a formula is relative to the cell being evaluated as it was relative to the anchor in the file. |
| A formula the engine cannot calculate, or over the bounds of a tree | The rule is kept as written and is not applied (`xlsx.conditionalFormatting`). |
| An error, a `#REF!` or a thrown error in a rule's formula | The value of the formula is the error value; the rule is false for that cell (counted in `status.errors`). |
| Names and other sheets in a formula | Work as in a cell: names are replaced by what they refer to, `Sheet2!A1` reads that sheet. |
| A volatile function in a rule's formula or in a name it uses | The rule's results are made again for each frame (never inside the loop over cells of one frame), so `RAND()` gives one value per cell per frame; a frame that goes on where a cut one stopped keeps what it made. |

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
| `lessThan`, `lessThanOrEqual`, `greaterThan`, `greaterThanOrEqual` | The engine's ordering: both numbers (or text that reads as one) by value, otherwise the two as text without regard to case. A blank takes the zero value of the other side (0, `""` or FALSE): decided, a blank cell is less than 1 and equal to 0. |
| `between` | The value is at or above the first operand and at or below the second (both ends included). |
| `notBetween` | Not that. |

The operands are formulas: a constant, a reference (relative to the anchor), anything. An operand that is an error makes the rule false.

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
not (a blank cell does not contain it, so it is true), `beginsWith`, `endsWith`. The characters `?` and `*` are NOT wildcards (decided; the formula the file writes for the rule is `SEARCH`, which treats them as such).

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

The constants are in `cf-eval.ts`. Past a bound a rule or a cell gets no conditional format and the painter counts it in its `status`; none of this is a loss item (the file is kept as it is).

| Constant | Value | What |
| --- | --- | --- |
| `MAX_CF_SCAN_CELLS` | 250,000 | The most stored cells one rule's statistics (top 10, average, repeats, the ends of a scale, a bar or an icon set) visit. A rule over it is not applied: `status.overScan`. |
| `MAX_CF_CELLS_PER_RESOLVE` | 30,000 | The most cells a frame gives conditional formatting to. |
| `MAX_CF_WORK_PER_FRAME` | 500,000 | The most units of work in a frame: one for a rule tried on a cell, `CF_FORMULA_BASE_COST` plus one for each node of the tree for a formula run. |
| `CF_FORMULA_BASE_COST` | 10 | The cost of running a formula, before its nodes. |
| `MAX_CF_FRAME_MS` | 20 | The most milliseconds a frame spends (by the clock the host gave, looked at every `CF_CLOCK_STRIDE` steps). |
| `CF_CLOCK_STRIDE` | 32 | The steps between two looks at the clock. |
| `MAX_CF_CELL_CACHE` | 100,000 | The most cell results kept for one generation of the values; past it the cache is cleared. |
| `CF_DEFAULT_BAR_MIN` | 10 | A data bar's `minLength` when the rule gives none. |
| `CF_DEFAULT_BAR_MAX` | 90 | A data bar's `maxLength` when the rule gives none. |

A cell the frame has no room for is painted without conditional formatting in that frame, `status.overBudget` counts it and `onInvalidate` is called once, so the host paints again; what was resolved is kept, so the next frame
goes on where the last stopped. A frame is what is between two calls of `painter.begin()` (the canvas calls it once for each frame it paints); the counters of `status` (`overScan`, `overBudget`, `errors`) count since the painter was
made, and `version` changes whenever what `resolve` gives could. The deadline is looked at before each formula is run and every `CF_CLOCK_STRIDE` steps otherwise, so a frame ends within one formula of it: a formula that takes
longer than the frame still gets one cell for each frame. The results are kept for a "generation" of the values: the workbook's counter of changes of any cell of any sheet, of the sheets and of the names (any edit that could change a rule's result
moves it: coarse and correct), the structure of the rules (the rules, the order of rows and columns, the heirs of deleted corners) and the day (a rule about time).

Formulas are bounded where they are made (256 nodes, 32 levels, 2,048 characters, see `conditional-format.ts`) and again where they are run.
