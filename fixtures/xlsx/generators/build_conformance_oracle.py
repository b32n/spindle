"""Regenerate the formula conformance oracle that the sheets-core engine tests check against (plan S11, L5).

    python3 -I fixtures/xlsx/generators/build_conformance_oracle.py                  # the probe and batches A and B (rewrites the file)
    python3 -I fixtures/xlsx/generators/build_conformance_oracle.py --append batch-c  # only the rows of conformance_cases_c.py

Two groups of rows are recalculated by LibreOffice headless (a throwaway profile with OOXMLRecalcMode = 0, "always
recalculate on load"), the same method as build_syntax_oracle.py:

  * the 159-formula probe (fixtures/xlsx/formulas-core.xlsx, formulas from probe_data.FORMULAS, formula in column I of
    sheet "Data" next to its data), and
  * the cases of conformance_cases.py (batch A) and conformance_cases_b.py (batch B), each authored with xlsxwriter (`use_future_functions`, so Excel's `_xlfn.`
    prefixes are written) on a sheet of its own with the formula in AA1.

A row's `expected` is LibreOffice's value (`oracle: "libreoffice"`). Where LibreOffice differs from Excel the row
carries the documented Excel value instead, tagged `excel: true, unverified: true`, with LibreOffice's value in
`libreoffice` and the reason in `note`. An unexplained LibreOffice error, or a probe row whose recalculated value
disagrees with probe_data.FORMULA_EXPECTED, stops the script.

`--append batch-c` recalculates only the cases of conformance_cases_c.py, keeps every other row of the committed file as it is
(they are written back unchanged), replaces any batch-c rows already there, and tags each new row with `oracleVersion` (the
LibreOffice that computed it; the top-level `libreoffice` stays the build of the original rows and `libreofficeAdded` lists the
later ones). It does not read the probe workbook. The plain run does, and stops on this checkout at probe row 126: since
fixtures/xlsx/build_probes.py moved the dynamic-array formulas into columns of their own, column I of those rows is empty, and
the plain run would also relabel every row with the host's LibreOffice version. Fixing that is not part of the append mode.

LibreOffice, openpyxl and xlsxwriter are authoring tools only: the output is committed, nothing here runs in CI.
"""
import datetime
import json
import os
import re
import subprocess
import sys
import tempfile

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(os.path.dirname(os.path.dirname(HERE)))
sys.path.insert(0, HERE)

import openpyxl  # noqa: E402
import xlsxwriter  # noqa: E402
from openpyxl.utils.datetime import to_excel  # noqa: E402
from xlsxwriter.utility import xl_cell_to_rowcol  # noqa: E402

import conformance_cases_b  # noqa: E402,F401  (appends the batch-B cases to CASES)
from conformance_cases import CASES  # noqa: E402
from probe_data import FORMULAS, FORMULA_EXPECTED  # noqa: E402

PROBE = os.path.join(ROOT, "fixtures", "xlsx", "formulas-core.xlsx")
OUT = os.path.join(ROOT, "packages", "sheets-core", "src", "formula-conformance-oracle.json")

PROFILE = """<?xml version="1.0" encoding="UTF-8"?>
<oor:items xmlns:oor="http://openoffice.org/2001/registry" xmlns:xs="http://www.w3.org/2001/XMLSchema" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">
<item oor:path="/org.openoffice.Office.Calc/Formula/Load"><prop oor:name="OOXMLRecalcMode" oor:op="fuse"><value>0</value></prop></item>
</oor:items>
"""

# How an error literal in a case's input cells is authored (the cell then holds that error in LibreOffice).
ERROR_CELLS = {"#DIV/0!": "=1/0", "#N/A": "=NA()", "#VALUE!": '=1+"a"', "#NUM!": "=SQRT(-1)"}

# The probe values LibreOffice cannot give: its 25.2 build has no TEXTBEFORE, TEXTSPLIT, HSTACK, VSTACK or TAKE (it
# returns #NAME?), and MODE of all-distinct numbers is #VALUE! there but #N/A in Excel.
PROBE_EXCEL = {
    "TEXTBEFORE": "LibreOffice 25.2 has no TEXTBEFORE; value from Excel's documentation",
    "TEXTSPLIT": "LibreOffice 25.2 has no TEXTSPLIT; first cell of the spilled result as Excel gives it",
    "HSTACK": "LibreOffice 25.2 has no HSTACK; first cell of the spilled result as Excel gives it",
    "VSTACK": "LibreOffice 25.2 has no VSTACK; first cell of the spilled result as Excel gives it",
    "TAKE": "LibreOffice 25.2 has no TAKE; first cell of the spilled result as Excel gives it",
    "MODE": "MODE of all-distinct numbers is #N/A in Excel; LibreOffice gives #VALUE!",
}


def recalculate(path, tmp):
    """Recalculate a workbook in LibreOffice; return the recalculated workbook (values only)."""
    profile = os.path.join(tmp, "profile", "user")
    os.makedirs(profile, exist_ok=True)
    with open(os.path.join(profile, "registrymodifications.xcu"), "w") as f:
        f.write(PROFILE)
    out = os.path.join(tmp, "out")
    subprocess.run(
        ["soffice", f"-env:UserInstallation=file://{os.path.join(tmp, 'profile')}", "--headless", "--convert-to", "xlsx", "--outdir", out, path],
        check=True, capture_output=True, timeout=540,
    )
    return openpyxl.load_workbook(os.path.join(out, os.path.basename(path)), data_only=True)


def clean(value):
    """A cell value as JSON: no blank (a formula never yields one), floats as written."""
    if isinstance(value, datetime.time):  # a time-formatted result: the day fraction
        return (value.hour * 3600 + value.minute * 60 + value.second + value.microsecond / 1e6) / 86400
    if isinstance(value, datetime.datetime):  # openpyxl reads date-formatted results as dates: back to the serial number
        serial = to_excel(value)
        return int(serial) if serial == int(serial) else serial
    return "" if value is None else value


def close(a, b):
    if isinstance(a, list) and isinstance(b, list):
        return len(a) == len(b) and all(close(x, y) for x, y in zip(a, b))
    if isinstance(a, bool) or isinstance(b, bool):
        return isinstance(a, bool) == isinstance(b, bool) and a == b  # 1 is not TRUE
    if not isinstance(a, (int, float)) or not isinstance(b, (int, float)):
        return a == b
    return abs(a - b) <= 1e-9 * max(abs(a), abs(b)) or abs(a - b) < 1e-12


def probe_rows(tmp):
    """The 159 formulas of the probe workbook: LibreOffice's value in column I, the file's data in A1:E10."""
    data = openpyxl.load_workbook(PROBE, data_only=False)["Data"]
    cells = {}
    for row in data.iter_rows(min_row=1, max_row=10, max_col=5):
        for c in row:
            if c.value is not None:
                cells[c.coordinate] = c.value
    sheet = recalculate(PROBE, tmp)["Data"]
    rows = []
    for i, formula in enumerate(FORMULAS):
        lo = clean(sheet.cell(row=i + 1, column=9).value)
        wanted = FORMULA_EXPECTED[i]
        name = re.match(r"[A-Z][A-Z0-9.]*", formula)
        fn = name.group(0) if name and formula[len(name.group(0)):len(name.group(0)) + 1] == "(" else "(operator)"
        row = {"id": f"probe-{i + 1:03d}", "function": fn, "formula": formula, "sheet": "Data", "cell": f"I{i + 1}", "cells": {}, "group": "probe"}
        if close(lo, wanted):
            row.update(expectation=kind(lo), expected=lo, oracle="libreoffice")
        elif fn in PROBE_EXCEL:
            row.update(expectation=kind(wanted), expected=wanted, oracle="libreoffice", excel=True, unverified=True, libreoffice=lo, note=PROBE_EXCEL[fn])
        else:
            raise SystemExit(f"probe row {i + 1} {formula}: LibreOffice says {lo!r}, probe_data says {wanted!r}")
        rows.append(row)
    return cells, rows


def kind(value):
    if isinstance(value, list):
        return "array"
    return "error" if isinstance(value, str) and re.fullmatch(r"#[A-Z0-9/?!]+", value) else "value"


def author_cases(path, cases):
    wb = xlsxwriter.Workbook(path, {"use_future_functions": True})
    for n, c in enumerate(cases):
        ws = wb.add_worksheet(f"c{n:03d}")
        for ref, v in c["cells"].items():
            row, col = xl_cell_to_rowcol(ref)
            if v is None:
                continue
            if isinstance(v, bool):
                ws.write_boolean(row, col, v)
            elif isinstance(v, (int, float)):
                ws.write_number(row, col, v)
            elif v in ERROR_CELLS:
                ws.write_formula(row, col, ERROR_CELLS[v], None, 0)
            elif v.startswith("="):
                ws.write_formula(row, col, v, None, 0)
            else:
                ws.write_string(row, col, v)
        if "spill" in c:
            rows, cols = c["spill"]
            ws.write_array_formula(0, 26, rows - 1, 26 + cols - 1, "{=" + c["formula"] + "}", None, 0)
        elif c.get("array"):
            ws.write_array_formula(0, 26, 0, 26, "{=" + c["formula"] + "}", None, 0)
        else:
            ws.write_formula(0, 26, "=" + c["formula"], None, 0)
    wb.set_properties({"title": "Conformance oracle", "created": datetime.datetime(2026, 1, 15, 9, 0, 0)})
    wb.close()


def case_rows(tmp, cases=CASES):
    path = os.path.join(tmp, "conformance-cases.xlsx")
    author_cases(path, cases)
    book = recalculate(path, tmp)
    rows = []
    for n, c in enumerate(cases):
        ws = book[f"c{n:03d}"]
        if "spill" in c:
            r, k = c["spill"]
            lo = [[clean(ws.cell(row=i + 1, column=27 + j).value) for j in range(k)] for i in range(r)]
        else:
            lo = clean(ws.cell(row=1, column=27).value)
        row = {"id": c["id"], "function": c["function"], "formula": c["formula"], "sheet": None, "cell": "AA1", "cells": c["cells"], "group": c.get("group", "batch-a")}
        if "spill" in c:
            row["spill"] = list(c["spill"])
        if "excel" in c:
            if not c.get("note"):
                raise SystemExit(f"{c['id']}: an excel override needs a note")
            if close(lo, c["excel"]):
                raise SystemExit(f"{c['id']}: LibreOffice already gives the Excel value {lo!r}; drop the override")
            row.update(expectation=kind(c["excel"]), expected=c["excel"], oracle="libreoffice", excel=True, unverified=True, libreoffice=lo, note=c["note"])
        else:
            flat = [v for r in lo for v in r] if isinstance(lo, list) else [lo]
            if any(isinstance(v, str) and v.startswith("#NAME") for v in flat):
                raise SystemExit(f"{c['id']} {c['formula']}: LibreOffice has no such function (#NAME?)")
            row.update(expectation="array" if isinstance(lo, list) else kind(lo), expected=lo, oracle="libreoffice")
            if c.get("note"):
                row["note"] = c["note"]
            if "unverified" in c:  # LibreOffice's value is kept, but Excel's behaviour is not known to agree
                row["unverified"] = True
                row["note"] = c["unverified"]
        rows.append(row)
    return rows


def append_batch(group):
    """Recalculate the cases of one group in LibreOffice and append them to the committed table, every other row untouched."""
    if group != "batch-c":
        raise SystemExit(f"--append: unknown group {group!r} (only batch-c)")
    import conformance_cases_c  # noqa: F401  (appends the batch-C cases to CASES)

    with open(OUT) as f:
        table = json.load(f)
    cases = [c for c in CASES if c.get("group") == group]
    with tempfile.TemporaryDirectory() as tmp:
        rows = case_rows(tmp, cases)
    version = subprocess.run(["soffice", "--version"], capture_output=True, text=True, check=True).stdout.split()[1]
    for row in rows:
        row["oracleVersion"] = version
    kept = [r for r in table["rows"] if r["group"] != group]
    added = sorted(set(table.get("libreofficeAdded", [])) | {version})
    # the new key sits next to `libreoffice`; the other keys keep their order and values
    table = {k: v for key, value in table.items() for k, v in ((key, value), ("libreofficeAdded", added) if key == "libreoffice" else (key, value))}
    table["rows"] = kept + rows
    write(table)
    print(f"kept {len(kept)} rows, appended {len(rows)} {group} rows (LibreOffice {version}) to {os.path.relpath(OUT, ROOT)}")


def write(table):
    with open(OUT, "w") as f:
        json.dump(table, f, indent=1, ensure_ascii=False)
        f.write("\n")


def main():
    if sys.argv[1:2] == ["--append"]:
        return append_batch(sys.argv[2] if len(sys.argv) == 3 else "")
    if len(sys.argv) > 1:
        raise SystemExit(__doc__)
    with open(OUT) as f:
        if any(r["group"] == "batch-c" for r in json.load(f)["rows"]):
            raise SystemExit("the table holds batch-c rows, which a plain run would drop: use --append batch-c")
    with tempfile.TemporaryDirectory() as tmp_probe, tempfile.TemporaryDirectory() as tmp_cases:
        probe_cells, probe = probe_rows(tmp_probe)
        cases = case_rows(tmp_cases)
    lo = subprocess.run(["soffice", "--version"], capture_output=True, text=True, check=True).stdout.split()[1]
    table = {
        "generator": "fixtures/xlsx/generators/build_conformance_oracle.py",
        "libreoffice": lo,
        "probeData": {"sheet": "Data", "cells": probe_cells},
        "rows": probe + cases,
    }
    write(table)
    print(f"wrote {len(probe)} probe rows and {len(cases)} batch rows to {os.path.relpath(OUT, ROOT)}")


if __name__ == "__main__":
    main()
