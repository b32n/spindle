"""Data validation fixtures (S18): dv-rules (every type the editor enforces, with its messages), dv-kept (what it keeps as written and does not enforce, and the Excel 2010 form) and dv-hostile (small, valid and
invalid, awkward).

Hand-authored from the schema (sml.xsd: CT_DataValidations, CT_DataValidation), NOT saved by Excel (D8): which spellings Excel writes for each rule (the inverted `showDropDown`, a list typed in as `"a,b"`, a list
from another sheet in the main form) is from memory, not a text of the standard. Everything is deterministic (no randomness, fixed timestamps from xlsxbuilder).
"""
import xlsxbuilder as X

X14 = 'xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main" xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main"'
X14_URI = "{CCE6A557-97BC-4b89-ADB6-D9C93CAAB3DF}"


def rule(attrs, *formulas):
    kids = "".join(f"<formula{i + 1}>{X.esc(f)}</formula{i + 1}>" for i, f in enumerate(formulas))
    return f"<dataValidation {attrs}>{kids}</dataValidation>"


def dv_list(rules, attrs=""):
    return f'<dataValidations count="{len(rules)}"{attrs}>' + "".join(rules) + "</dataValidations>"


def dv_rules(path):
    b = X.Book(title="Data validation: every type the editor enforces")
    sh = b.sheet("Rules")
    heads = ["Typed list", "Range list", "Name list", "Other sheet", "Whole", "Decimal", "Date", "Time", "Text length", "Custom", "Unique", "Hidden arrow", "Not between", "Prompt only", "Two ranges"]
    sh.row(1, heads)
    for i, v in enumerate(["Apple", "Banana", "Cherry", "Date", "Elderberry"]):
        sh.set(2 + i, 17, v)  # Q2:Q6, the range list's source
    sh.set(20, 1, "taken")
    sh.set(21, 1, "free")
    rules = [
        rule('type="list" allowBlank="1" showInputMessage="1" showErrorMessage="1" errorTitle="Not in the list" error="Pick Yes, No or Maybe." promptTitle="Answer" prompt="Pick one of the three." sqref="A2:A5"', '"Yes,No,Maybe"'),
        rule('type="list" showErrorMessage="1" sqref="B2:B5"', "$Q$2:$Q$6"),
        rule('type="list" showErrorMessage="1" sqref="C2:C5"', "Fruit"),
        rule('type="list" showErrorMessage="1" sqref="D2:D5"', "Lists!$A$1:$A$3"),
        rule('type="whole" operator="between" allowBlank="1" showErrorMessage="1" errorTitle="Whole number" error="Enter a whole number from 1 to 10." sqref="E2:E5"', "1", "10"),
        rule('type="decimal" operator="greaterThanOrEqual" errorStyle="warning" showErrorMessage="1" errorTitle="Check" error="Under 0.5: continue?" sqref="F2:F5"', "0.5"),
        rule('type="date" operator="greaterThan" errorStyle="information" showErrorMessage="1" error="Before 2024: fine." sqref="G2:G5"', "45292"),
        rule('type="time" operator="lessThan" showErrorMessage="1" sqref="H2:H5"', "0.5"),
        rule('type="textLength" operator="lessThanOrEqual" showErrorMessage="1" sqref="I2:I5"', "8"),
        rule('type="custom" showErrorMessage="1" sqref="J2:J5"', "ISNUMBER(J2)"),
        rule('type="custom" showErrorMessage="1" error="Already used." sqref="K2:K5"', "COUNTIF($A$20:$A$22,K2)=0"),
        rule('type="list" showDropDown="1" showErrorMessage="1" sqref="L2:L5"', '"One,Two"'),
        rule('type="whole" operator="notBetween" imeMode="off" errorStyle="information" showErrorMessage="1" sqref="M2:M5"', "5", "7"),
        rule('showInputMessage="1" promptTitle="Note" prompt="Anything goes here." sqref="N2:N5"'),
        rule('type="list" allowBlank="1" showErrorMessage="1" sqref="O2:O3 O6:O7"', '"x,y"'),
    ]
    sh.x["dataValidations"] = dv_list(rules, ' xWindow="12" yWindow="34"')
    other = b.sheet("Lists")
    other.set(1, 1, "Red")
    other.set(2, 1, "Green")
    other.set(3, 1, "Blue")
    quiet = b.sheet("Quiet")
    quiet.row(1, ["Prompts are off"])
    quiet.x["dataValidations"] = dv_list([rule('type="whole" operator="equal" showInputMessage="1" showErrorMessage="1" promptTitle="Hidden" prompt="Not shown." sqref="A2:A3"', "7")], ' disablePrompts="1"')
    b.names = ['<definedName name="Fruit">Rules!$Q$2:$Q$6</definedName>']
    b.write(path)


def dv_kept(path):
    b = X.Book(title="Data validation: kept as written")
    sh = b.sheet("Kept")
    sh.row(1, ["Enforced", "Unknown function", "Custom unknown", "Excel 2010 form"])
    ext = (
        f'<extLst><ext uri="{X14_URI}" {X14}><x14:dataValidations count="1"><x14:dataValidation type="list" allowBlank="1" showErrorMessage="1">'
        "<x14:formula1><xm:f>Elsewhere!$A$1:$A$3</xm:f></x14:formula1><xm:sqref>D2:D5</xm:sqref></x14:dataValidation></x14:dataValidations></ext></extLst>"
    )
    sh.x["dataValidations"] = dv_list(
        [
            rule('type="list" showErrorMessage="1" sqref="A2:A5"', '"Yes,No"'),
            rule('type="list" showErrorMessage="1" sqref="B2:B5"', "SPINDLE_NO_SUCH_FUNCTION($A$1)"),
            rule('type="custom" showErrorMessage="1" sqref="C2:C5"', "SPINDLE_NO_SUCH_FUNCTION(C2)>1"),
        ]
    )
    sh.x["extLst"] = ext
    other = b.sheet("Elsewhere")
    for i, v in enumerate(["One", "Two", "Three"]):
        other.set(1 + i, 1, v)
    b.write(path)


def dv_hostile(path):
    """Small, and awkward: rules the schema does not allow (not kept), messages over Excel's limits (cut), a formula over the editor's bound, a 500-range sqref, 300 rules, names `__proto__` and `constructor`."""
    b = X.Book(title="Data validation: awkward")
    sh = b.sheet("Hostile")
    sh.row(1, ["Value"])
    for i in range(1, 31):
        sh.set(1 + i, 1, i)
    b.names = ['<definedName name="__proto__">Hostile!$A$2:$A$6</definedName>', '<definedName name="constructor">Hostile!$A$2:$A$4</definedName>']
    rules = [
        # not valid for the file format: not kept
        rule('type="wholeNumber" sqref="B2"', "1"),
        rule('type="whole" operator="near" sqref="B3"', "1"),
        rule('type="list" errorStyle="loud" sqref="B4"', "A1"),
        rule('type="list" allowBlank="yes" sqref="B5"', "A1"),
        rule('type="whole" sqref="B6"', "1"),
        rule('type="list" sqref="B7"'),
        rule('type="none"'),
        # valid, with messages over Excel's limits: cut
        rule(f'type="none" errorTitle="{"t" * 40}" error="{"e" * 300}" promptTitle="{"p" * 40}" prompt="{"q" * 300}" showErrorMessage="1" showInputMessage="1" sqref="C2"'),
        # a formula over the editor's bound (2,048) and under the reader's (8,192): not kept, counted
        rule('type="custom" sqref="C3"', "1" + "+1" * 1500),
        # a name that is `__proto__` and one that is `constructor` as list sources
        rule('type="list" showErrorMessage="1" sqref="D2:D5"', "__proto__"),
        rule('type="list" showErrorMessage="1" sqref="D6:D9"', "constructor"),
        # a sqref of 500 single cells
        rule('type="whole" operator="greaterThan" showErrorMessage="1" sqref="' + " ".join(f"E{r}" for r in range(1, 501)) + '"', "0"),
        # the whole sheet as one range
        rule('type="none" showInputMessage="1" prompt="Everywhere" sqref="A1:XFD1048576"'),
    ]
    # 300 rules over their own cell
    for i in range(300):
        rules.append(rule(f'type="whole" operator="lessThan" showErrorMessage="1" sqref="G{2 + i % 30}"', str(i + 10)))
    sh.x["dataValidations"] = dv_list(rules)
    b.write(path)
