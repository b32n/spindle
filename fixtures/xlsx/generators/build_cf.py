"""Conditional formatting fixtures (S17): cf-rules (every kind the editor applies), cf-kept (what it keeps as written, and a rule the file format does not define) and cf-hostile (small, valid, awkward shapes).

Hand-authored from the schema (sml.xsd: CT_ConditionalFormatting, CT_CfRule, CT_ColorScale, CT_DataBar, CT_IconSet, CT_Cfvo, CT_Dxf), NOT saved by Excel (D8): the spellings of the formulas of the text and
date rules are the usual ones from memory, not a text of the standard. Everything is deterministic (no randomness, fixed timestamps from xlsxbuilder).
"""
import xlsxbuilder as X
from build_objects import EXT

X14_URI = "{B025F937-C7B1-47D3-B67F-A62EFF666E3E}"
ICON_SETS = [("3Arrows", 3), ("3ArrowsGray", 3), ("3Flags", 3), ("3TrafficLights1", 3), ("3TrafficLights2", 3), ("3Signs", 3), ("3Symbols", 3), ("3Symbols2", 3),
             ("4Arrows", 4), ("4ArrowsGray", 4), ("4RedToBlack", 4), ("4Rating", 4), ("4TrafficLights", 4), ("5Arrows", 5), ("5ArrowsGray", 5), ("5Rating", 5), ("5Quarters", 5)]


def dxf(st, font="", fill="", border="", fmt=None):
    """A `dxf` in the child order of CT_Dxf (font, numFmt, fill, border); `fill` holds the colour elements of a solid pattern fill."""
    xml = f"<font>{font}</font>" if font else ""
    if fmt:
        xml += f'<numFmt numFmtId="{fmt[0]}" formatCode="{X.esc(fmt[1])}"/>'
    if fill:
        xml += f'<fill><patternFill patternType="solid">{fill}</patternFill></fill>'
    if border:
        xml += f"<border>{border}</border>"
    return st.dxf(xml)


def rgb(v):
    return f'<color rgb="FF{v}"/>'


def block(sqref, *rules, pivot=False):
    attr = ' pivot="1"' if pivot else ""
    return f'<conditionalFormatting{attr} sqref="{sqref}">{"".join(rules)}</conditionalFormatting>'


def cfvo(t, v=None, extra=""):
    val = f' val="{X.esc(v)}"' if v is not None else ""
    return f'<cfvo type="{t}"{val}{extra}/>'


def numbers(sh, col, values, top=2):
    for i, v in enumerate(values):
        if v != "":
            sh.set(top + i, col, v)


def style_book(title, theme=False):
    b = X.Book(title=title)
    if theme:
        b.add("xl/theme/theme1.xml", X.theme_xml(), "theme")
        b.wbrels.add("theme", "theme/theme1.xml")
    return b


def cf_rules(path):
    b = style_book("Conditional formatting: every kind the editor applies", theme=True)
    st = b.styles
    red = dxf(st, rgb("9C0006"), '<bgColor rgb="FFFFC7CE"/>')
    green = dxf(st, "<b/>" + rgb("006100"), '<bgColor rgb="FFC6EFCE"/>')
    amber = dxf(st, "<i/>" + rgb("9C5700"), '<bgColor rgb="FFFFEB9C"/>')
    data = [3, 8, 1, 12, 5, 9, 5, 2, 14, 7, 10, 6]

    # 1. cell values: each operator, a text operand, a number operand, a cell operand
    sh = b.sheet("Cell values")
    sh.row(1, ["Greater", "Between", "Not between", "Equal", "Not equal", "At most", "Text", "Cell operand", "Limit"])
    for col in range(1, 7):
        numbers(sh, col, data)
    for i, t in enumerate(["apple", "banana", "cherry", "apple", "fig", "grape", "apple", "kiwi", "lime", "mango", "nut", "olive"]):
        sh.set(2 + i, 7, t)
    numbers(sh, 8, data)
    sh.set(2, 9, 6)
    ops = [("A2:A13", "greaterThan", ["7"], red), ("B2:B13", "between", ["4", "9"], green), ("C2:C13", "notBetween", ["4", "9"], amber), ("D2:D13", "equal", ["5"], red),
           ("E2:E13", "notEqual", ["5"], amber), ("F2:F13", "lessThanOrEqual", ["2"], green), ("G2:G13", "equal", ['"apple"'], green), ("H2:H13", "greaterThanOrEqual", ["$I$2"], red)]
    sh.x["conditionalFormatting"] = "".join(block(r, f'<cfRule type="cellIs" dxfId="{d}" priority="{i + 1}" operator="{o}">' + "".join(f"<formula>{f}</formula>" for f in fs) + "</cfRule>")
                                            for i, (r, o, fs, d) in enumerate(ops))

    # 2. formulas: relative references, an absolute one, a defined name, a reference to another sheet
    sh = b.sheet("Formulas")
    sh.row(1, ["Value", "Row test", "Absolute", "Name", "Other sheet", "Fixed"])
    for col in range(1, 7):
        numbers(sh, col, data)
    sh.set(2, 7, 50)
    b.names = ['<definedName name="Threshold">Formulas!$G$2</definedName>']
    other = b.sheet("Lookup")
    other.row(1, ["Limit"]).set(2, 1, 6)
    sh.x["conditionalFormatting"] = "".join([
        block("A2:A13", f'<cfRule type="expression" dxfId="{red}" priority="1"><formula>MOD(ROW(A2),2)=0</formula></cfRule>'),
        block("B2:B13", f'<cfRule type="expression" dxfId="{green}" priority="2"><formula>AND(B2&gt;A2,A2&lt;&gt;"")</formula></cfRule>'),
        block("C2:C13", f'<cfRule type="expression" dxfId="{amber}" priority="3"><formula>C2&gt;AVERAGE($C$2:$C$13)</formula></cfRule>'),
        block("D2:D13", f'<cfRule type="expression" dxfId="{red}" priority="4"><formula>D2*5&gt;Threshold</formula></cfRule>'),
        block("E2:E13", f'<cfRule type="expression" dxfId="{green}" priority="5"><formula>E2&gt;Lookup!$A$2</formula></cfRule>'),
        block("F2:F13", f'<cfRule type="expression" dxfId="{amber}" priority="6"><formula>$A2&gt;7</formula></cfRule>'),
    ])

    # 3. ranking: top / bottom (items and percent) and above / below average with the standard deviation and the equal form
    sh = b.sheet("Ranking")
    sh.row(1, ["Top 3", "Bottom 20%", "Above", "Below or equal", "Two sigma", "Top 1"])
    for col in range(1, 7):
        numbers(sh, col, data)
    sh.x["conditionalFormatting"] = "".join([
        block("A2:A13", f'<cfRule type="top10" dxfId="{green}" priority="1" rank="3"/>'),
        block("B2:B13", f'<cfRule type="top10" dxfId="{red}" priority="2" percent="1" bottom="1" rank="20"/>'),
        block("C2:C13", f'<cfRule type="aboveAverage" dxfId="{green}" priority="3"/>'),
        block("D2:D13", f'<cfRule type="aboveAverage" dxfId="{amber}" priority="4" aboveAverage="0" equalAverage="1"/>'),
        block("E2:E13", f'<cfRule type="aboveAverage" dxfId="{red}" priority="5" stdDev="1"/>', f'<cfRule type="aboveAverage" dxfId="{amber}" priority="6" aboveAverage="0" stdDev="2"/>'),
        block("F2:F13", f'<cfRule type="top10" dxfId="{red}" priority="7" rank="1"/>'),
    ])

    # 4. text: duplicates and unique values, the four text matches, blanks and errors
    sh = b.sheet("Text")
    sh.row(1, ["Duplicates", "Unique", "Contains", "Not contains", "Begins with", "Ends with", "Blanks", "Errors", "Not blank, no error"])
    words = ["apple", "banana", "apple", "cherry", "fig", "banana", "grape", "apple", "kiwi", "lime", "fig", "olive"]
    for col in range(1, 7):
        for i, w in enumerate(words):
            sh.set(2 + i, col, w)
    numbers(sh, 7, ["x", "", "y", "", "z", "x", "", "w", "", "v", "u", "t"])
    for i in range(12):
        sh.set(2 + i, 8, ("e", "#N/A") if i % 4 == 1 else ("e", "#DIV/0!") if i % 4 == 3 else i)
    numbers(sh, 9, [1, "", 2, "", 3, 4, "", 5, 6, "", 7, 8])
    sh.x["conditionalFormatting"] = "".join([
        block("A2:A13", f'<cfRule type="duplicateValues" dxfId="{red}" priority="1"/>'),
        block("B2:B13", f'<cfRule type="uniqueValues" dxfId="{green}" priority="2"/>'),
        block("C2:C13", f'<cfRule type="containsText" dxfId="{red}" priority="3" operator="containsText" text="an"><formula>NOT(ISERROR(SEARCH("an",C2)))</formula></cfRule>'),
        block("D2:D13", f'<cfRule type="notContainsText" dxfId="{amber}" priority="4" operator="notContains" text="an"><formula>ISERROR(SEARCH("an",D2))</formula></cfRule>'),
        block("E2:E13", f'<cfRule type="beginsWith" dxfId="{green}" priority="5" operator="beginsWith" text="b"><formula>LEFT(E2,LEN("b"))="b"</formula></cfRule>'),
        block("F2:F13", f'<cfRule type="endsWith" dxfId="{green}" priority="6" operator="endsWith" text="e"><formula>RIGHT(F2,LEN("e"))="e"</formula></cfRule>'),
        block("G2:G13", f'<cfRule type="containsBlanks" dxfId="{amber}" priority="7"><formula>LEN(TRIM(G2))=0</formula></cfRule>'),
        block("H2:H13", f'<cfRule type="containsErrors" dxfId="{red}" priority="8"><formula>ISERROR(H2)</formula></cfRule>'),
        block("I2:I13", f'<cfRule type="notContainsBlanks" dxfId="{green}" priority="9"><formula>LEN(TRIM(I2))&gt;0</formula></cfRule>', f'<cfRule type="notContainsErrors" dxfId="{green}" priority="10"><formula>NOT(ISERROR(I2))</formula></cfRule>'),
    ])

    # 5. dates occurring: the ten periods of ST_TimePeriod (the cells hold fixed dates, so the file is the same whatever day it is opened)
    sh = b.sheet("Dates")
    periods = ["today", "yesterday", "tomorrow", "last7Days", "thisMonth", "lastMonth", "nextMonth", "thisWeek", "lastWeek", "nextWeek"]
    sh.row(1, periods)
    formulas = {
        "today": "FLOOR({a},1)=TODAY()", "yesterday": "FLOOR({a},1)=TODAY()-1", "tomorrow": "FLOOR({a},1)=TODAY()+1",
        "last7Days": "AND(TODAY()-FLOOR({a},1)&lt;=6,FLOOR({a},1)&lt;=TODAY())", "thisMonth": "AND(MONTH({a})=MONTH(TODAY()),YEAR({a})=YEAR(TODAY()))",
        "lastMonth": "AND(MONTH({a})=MONTH(EDATE(TODAY(),0-1)),YEAR({a})=YEAR(EDATE(TODAY(),0-1)))", "nextMonth": "AND(MONTH({a})=MONTH(EDATE(TODAY(),0+1)),YEAR({a})=YEAR(EDATE(TODAY(),0+1)))",
        "thisWeek": "AND(TODAY()-ROUNDDOWN({a},0)&lt;=WEEKDAY(TODAY())-1,ROUNDDOWN({a},0)-TODAY()&lt;=7-WEEKDAY(TODAY()))",
        "lastWeek": "AND(TODAY()-ROUNDDOWN({a},0)&gt;=(WEEKDAY(TODAY())),TODAY()-ROUNDDOWN({a},0)&lt;(WEEKDAY(TODAY())+7))",
        "nextWeek": "AND(ROUNDDOWN({a},0)-TODAY()&gt;(7-WEEKDAY(TODAY())),ROUNDDOWN({a},0)-TODAY()&lt;(15-WEEKDAY(TODAY())))",
    }
    dates = st.xf(fmt="yyyy-mm-dd")
    parts = []
    for c, p in enumerate(periods, 1):
        for i in range(12):
            sh.set(2 + i, c, 46000 + i * 9, dates)
        parts.append(block(f"{X.col(c)}2:{X.col(c)}13", f'<cfRule type="timePeriod" dxfId="{green if c % 2 else amber}" priority="{c}" timePeriod="{p}"><formula>{formulas[p].format(a=f"{X.col(c)}2")}</formula></cfRule>'))
    sh.x["conditionalFormatting"] = "".join(parts)

    # 6. colour scales: two and three stops, every cfvo type
    sh = b.sheet("Scales")
    sh.row(1, ["Min/max 2", "Min/mid/max 3", "Percent", "Percentile", "Number", "Formula", "Mixed"])
    for col in range(1, 8):
        numbers(sh, col, data)
    sh.set(14, 7, 12)
    sh.x["conditionalFormatting"] = "".join([
        block("A2:A13", f'<cfRule type="colorScale" priority="1"><colorScale>{cfvo("min")}{cfvo("max")}{rgb("FFFFFF")}{rgb("F8696B")}</colorScale></cfRule>'),
        block("B2:B13", f'<cfRule type="colorScale" priority="2"><colorScale>{cfvo("min")}{cfvo("percentile", "50")}{cfvo("max")}{rgb("F8696B")}{rgb("FFEB84")}{rgb("63BE7B")}</colorScale></cfRule>'),
        block("C2:C13", f'<cfRule type="colorScale" priority="3"><colorScale>{cfvo("percent", "10")}{cfvo("percent", "90")}{rgb("FFFFFF")}{rgb("5A8AC6")}</colorScale></cfRule>'),
        block("D2:D13", f'<cfRule type="colorScale" priority="4"><colorScale>{cfvo("percentile", "10")}{cfvo("percentile", "50")}{cfvo("percentile", "90")}{rgb("F8696B")}{rgb("FFFFFF")}{rgb("5A8AC6")}</colorScale></cfRule>'),
        block("E2:E13", f'<cfRule type="colorScale" priority="5"><colorScale>{cfvo("num", "3")}{cfvo("num", "10")}{rgb("FFFFFF")}{rgb("63BE7B")}</colorScale></cfRule>'),
        block("F2:F13", f'<cfRule type="colorScale" priority="6"><colorScale>{cfvo("formula", "AVERAGE($F$2:$F$13)")}{cfvo("max")}{rgb("FFFFFF")}{rgb("F8696B")}</colorScale></cfRule>'),
        block("G2:G13", f'<cfRule type="colorScale" priority="7"><colorScale>{cfvo("num", "0")}{cfvo("percent", "50")}{cfvo("formula", "$G$14")}<color theme="4"/><color indexed="13"/><color theme="5" tint="0.39997558519241921"/></colorScale></cfRule>'),
    ])

    # 7. data bars: a plain bar, lengths, values hidden, and a bar with its Excel 2010 pair (the main rule links the extension by a GUID, the sheet's kept extension list holds it)
    sh = b.sheet("Bars")
    sh.row(1, ["Min/max", "Number", "Lengths", "Hidden values", "With x14"])
    for col in range(1, 6):
        numbers(sh, col, data)
    guid = "{C1B1C2D3-0001-4A00-8000-0000000000A1}"
    link = f'<extLst><ext uri="{X14_URI}" xmlns:x14="{X.X14}"><x14:id>{guid}</x14:id></ext></extLst>'
    sh.x["conditionalFormatting"] = "".join([
        block("A2:A13", f'<cfRule type="dataBar" priority="1"><dataBar>{cfvo("min")}{cfvo("max")}{rgb("638EC6")}</dataBar></cfRule>'),
        block("B2:B13", f'<cfRule type="dataBar" priority="2"><dataBar>{cfvo("num", "0")}{cfvo("num", "20")}{rgb("63BE7B")}</dataBar></cfRule>'),
        block("C2:C13", f'<cfRule type="dataBar" priority="3"><dataBar minLength="20" maxLength="80">{cfvo("min")}{cfvo("max")}{rgb("F8696B")}</dataBar></cfRule>'),
        block("D2:D13", f'<cfRule type="dataBar" priority="4"><dataBar showValue="0">{cfvo("percentile", "10")}{cfvo("percentile", "90")}{rgb("FFB628")}</dataBar></cfRule>'),
        block("E2:E13", f'<cfRule type="dataBar" priority="5"><dataBar>{cfvo("min")}{cfvo("max")}{rgb("638EC6")}</dataBar>{link}</cfRule>'),
    ])
    bar = (f'<x14:conditionalFormatting><x14:cfRule type="dataBar" id="{guid}"><x14:dataBar minLength="0" maxLength="100" gradient="0" negativeBarColorSameAsPositive="0"><x14:cfvo type="autoMin"/><x14:cfvo type="autoMax"/>'
           '<x14:negativeFillColor rgb="FFFF0000"/><x14:axisColor rgb="FF000000"/></x14:dataBar></x14:cfRule><xm:sqref>E2:E13</xm:sqref></x14:conditionalFormatting>')
    sh.x["extLst"] = EXT % ("78C0D931-6437-407d-A8EE-F0AAD7539E65", f"<x14:conditionalFormattings>{bar}</x14:conditionalFormattings>")

    # 8. icon sets: all seventeen names of ST_IconSetType, then the options (reverse, showValue, gte, percent, threshold types)
    sh = b.sheet("Icons")
    parts = []
    for c, (name, n) in enumerate(ICON_SETS, 1):
        sh.set(1, c, name)
        numbers(sh, c, [i * 10 for i in range(12)])
        thresholds = "".join(cfvo("percent", str(round(100 * k / n))) for k in range(n))
        parts.append(block(f"{X.col(c)}2:{X.col(c)}13", f'<cfRule type="iconSet" priority="{c}"><iconSet iconSet="{name}">{thresholds}</iconSet></cfRule>'))
    base = len(ICON_SETS)
    sh.row(1, ["Reverse", "Hidden values", "Greater than", "Percent off", "Num and formula"], c=base + 1)
    for k in range(5):
        numbers(sh, base + 1 + k, [i * 10 for i in range(12)])
    last = X.col(base + 5)
    opts = [
        '<iconSet iconSet="3Arrows" reverse="1">' + cfvo("percent", "0") + cfvo("percent", "33") + cfvo("percent", "67") + "</iconSet>",
        '<iconSet iconSet="4Rating" showValue="0">' + cfvo("percent", "0") + cfvo("percent", "25") + cfvo("percent", "50") + cfvo("percent", "75") + "</iconSet>",
        '<iconSet iconSet="3TrafficLights1">' + cfvo("percent", "0") + cfvo("percent", "33", ' gte="0"') + cfvo("percent", "67", ' gte="0"') + "</iconSet>",
        '<iconSet iconSet="5Quarters" percent="0">' + "".join(cfvo("num", str(v)) for v in (0, 20, 40, 60, 80)) + "</iconSet>",
        '<iconSet iconSet="3Symbols">' + cfvo("min") + cfvo("formula", f"AVERAGE(${last}$2:${last}$13)") + cfvo("percentile", "90") + "</iconSet>",
    ]
    for k, o in enumerate(opts):
        col = X.col(base + 1 + k)
        parts.append(block(f"{col}2:{col}13", f'<cfRule type="iconSet" priority="{base + 1 + k}">{o}</cfRule>'))
    sh.x["conditionalFormatting"] = "".join(parts)

    # 9. formats and priorities: the parts of a dxf (theme / indexed / tint colours, font styles, fills, borders, number formats), stop if true, overlapping and multi-range blocks
    sh = b.sheet("Formats")
    sh.row(1, ["Fonts", "Fills", "Borders", "Number formats", "Priority", "Overlap", "Multi"])
    for col in range(1, 8):
        numbers(sh, col, data)
    fonts = dxf(st, "<b/><i/><strike/><u/>" + '<color theme="4" tint="-0.249977111117893"/>', '<bgColor theme="5" tint="0.79998168889431442"/>')
    double = dxf(st, '<u val="double"/>' + '<color indexed="10"/>')
    bgs = dxf(st, "", '<fgColor rgb="FFFFFF00"/><bgColor rgb="FFFFFF00"/>')
    borders = dxf(st, "", "", '<left style="thin"><color rgb="FF000000"/></left><right style="medium"><color rgb="FFFF0000"/></right><top style="dashed"><color theme="1"/></top><bottom style="double"><color indexed="12"/></bottom>')
    money = dxf(st, "", "", "", (170, '#,##0.00 "EUR"'))
    pct = dxf(st, "", "", "", (171, "0.0%"))
    sh.x["conditionalFormatting"] = "".join([
        block("A2:A13", f'<cfRule type="cellIs" dxfId="{fonts}" priority="1" operator="greaterThan"><formula>7</formula></cfRule>', f'<cfRule type="cellIs" dxfId="{double}" priority="2" operator="lessThan"><formula>3</formula></cfRule>'),
        block("B2:B13", f'<cfRule type="cellIs" dxfId="{bgs}" priority="3" operator="greaterThan"><formula>6</formula></cfRule>'),
        block("C2:C13", f'<cfRule type="cellIs" dxfId="{borders}" priority="4" operator="greaterThan"><formula>6</formula></cfRule>'),
        block("D2:D13", f'<cfRule type="cellIs" dxfId="{money}" priority="5" operator="greaterThan"><formula>6</formula></cfRule>', f'<cfRule type="cellIs" dxfId="{pct}" priority="6" operator="lessThanOrEqual"><formula>6</formula></cfRule>'),
        # stop if true: the first rule, where it holds, hides the second from the cell
        block("E2:E13", f'<cfRule type="cellIs" dxfId="{green}" priority="7" stopIfTrue="1" operator="greaterThan"><formula>8</formula></cfRule>', f'<cfRule type="cellIs" dxfId="{red}" priority="8" operator="greaterThan"><formula>4</formula></cfRule>'),
        # overlapping blocks: F5:F9 is under both, and the higher priority (the lower number) is the second block's
        block("F2:F13", f'<cfRule type="cellIs" dxfId="{amber}" priority="10" operator="greaterThan"><formula>4</formula></cfRule>'),
        block("F5:F9", f'<cfRule type="cellIs" dxfId="{green}" priority="9" operator="greaterThan"><formula>2</formula></cfRule>'),
        block("G2:G5 G8:G9 G12", f'<cfRule type="cellIs" dxfId="{red}" priority="11" operator="greaterThan"><formula>5</formula></cfRule>'),
    ])
    b.write(path)


def cf_kept(path):
    b = style_book("Conditional formatting: kept as written")
    st = b.styles
    red = dxf(st, rgb("9C0006"), '<bgColor rgb="FFFFC7CE"/>')
    green = dxf(st, "<b/>" + rgb("006100"), '<bgColor rgb="FFC6EFCE"/>')
    sh = b.sheet("Kept")
    sh.row(1, ["Applied", "Four stops", "Icon count", "Unknown ext", "Cannot calculate", "Pivot", "Not a type"])
    for col in range(1, 8):
        numbers(sh, col, [3, 8, 1, 12, 5, 9, 5, 2])
    ext = '<extLst><ext uri="{11111111-2222-3333-4444-555555555555}" xmlns:z="urn:example:cf"><z:note value="kept"/></ext></extLst>'
    sh.x["conditionalFormatting"] = "".join([
        # applied, so that the file has both
        block("A2:A9", f'<cfRule type="cellIs" dxfId="{red}" priority="1" operator="greaterThan"><formula>7</formula></cfRule>'),
        # a colour scale of four stops (the editor models two or three), kept as written and not applied
        block("B2:B9", f'<cfRule type="colorScale" priority="2"><colorScale>{cfvo("min")}{cfvo("percentile", "33")}{cfvo("percentile", "67")}{cfvo("max")}{rgb("F8696B")}{rgb("FFEB84")}{rgb("63BE7B")}{rgb("5A8AC6")}</colorScale></cfRule>'),
        # an icon set whose number of thresholds is not the number of icons of its set
        block("C2:C9", f'<cfRule type="iconSet" priority="3"><iconSet iconSet="3Arrows">{cfvo("percent", "0")}{cfvo("percent", "25")}{cfvo("percent", "50")}{cfvo("percent", "75")}</iconSet></cfRule>'),
        # an extension the editor does not know, inside a rule it applies otherwise: applied, and written back with the extension
        block("D2:D9", f'<cfRule type="cellIs" dxfId="{green}" priority="4" operator="lessThan"><formula>4</formula>{ext}</cfRule>'),
        # a formula the engine cannot calculate (a function it does not have)
        block("E2:E9", f'<cfRule type="expression" dxfId="{red}" priority="5"><formula>SPINDLE_NO_SUCH_FUNCTION(E2)&gt;1</formula></cfRule>'),
        # a block over a pivot table area
        block("F2:F9", f'<cfRule type="top10" dxfId="{green}" priority="6" rank="2"/>', pivot=True),
        # a type the file format does not define: not kept
        block("G2:G9", f'<cfRule type="spindleInvented" dxfId="{red}" priority="7"><formula>G2&gt;1</formula></cfRule>'),
    ])
    b.write(path)


def cf_hostile(path):
    """Small and valid, but awkward: 2,000 overlapping ranges (two blocks of 1,000), 207 rules each referencing a differential format (200 distinct formats; 200 of the rules over a cell of their own), a 500-range sqref, a deep formula, names that are `__proto__` and `constructor`, the whole sheet as a range, many dxfs (the heavy shapes run in child processes in the tests)."""
    b = style_book("Conditional formatting: awkward but valid")
    st = b.styles
    sh = b.sheet("Hostile")
    sh.row(1, ["Value"])
    numbers(sh, 1, list(range(1, 31)))
    dxfs = [dxf(st, rgb(f"{(i * 37) % 256:02X}0000"), f'<bgColor rgb="FF{(i * 53) % 256:02X}{(i * 29) % 256:02X}FF"/>') for i in range(200)]
    b.names = ['<definedName name="__proto__">Hostile!$A$2</definedName>', '<definedName name="constructor">Hostile!$A$3</definedName>']
    parts = []
    # 2,000 overlapping ranges, in two blocks of 1,000 (a block keeps at most 1,024): windows of six rows that overlap their neighbours
    for k, colname in enumerate("AE"):
        windows = " ".join(f"{colname}{2 + i % 20}:{colname}{7 + i % 20}" for i in range(1000))
        parts.append(block(windows, f'<cfRule type="cellIs" dxfId="{dxfs[k]}" priority="{k + 1}" operator="greaterThan"><formula>{10 * k}</formula></cfRule>'))
    # 200 rules over their own cell, one differential format each
    for i in range(200):
        parts.append(block(f"G{2 + i % 30}", f'<cfRule type="cellIs" dxfId="{dxfs[i]}" priority="{i + 3}" operator="greaterThan"><formula>{i % 30}</formula></cfRule>'))
    n = 203
    # a sqref of 500 single cells in one block
    cells = " ".join(f"B{r}" for r in range(1, 501))
    parts.append(block(cells, f'<cfRule type="expression" dxfId="{dxfs[0]}" priority="{n}"><formula>ISNUMBER(B1)</formula></cfRule>'))
    # a formula nested 28 deep (the editor's bound is 32 levels)
    deep = "A2" + "".join(f"+ABS({i}" for i in range(28)) + ")" * 28
    parts.append(block("C1:C30", f'<cfRule type="expression" dxfId="{dxfs[1]}" priority="{n + 1}"><formula>{deep}&gt;0</formula></cfRule>'))
    # defined names that are `__proto__` and `constructor`, used in rules
    parts.append(block("D1:D30", f'<cfRule type="expression" dxfId="{dxfs[2]}" priority="{n + 2}"><formula>D1&gt;__proto__</formula></cfRule>', f'<cfRule type="expression" dxfId="{dxfs[3]}" priority="{n + 3}"><formula>D1&lt;constructor</formula></cfRule>'))
    # the whole sheet as one range
    parts.append(block("A1:XFD1048576", f'<cfRule type="cellIs" dxfId="{dxfs[4]}" priority="{n + 4}" operator="equal"><formula>13</formula></cfRule>'))
    sh.x["conditionalFormatting"] = "".join(parts)
    b.write(path)
