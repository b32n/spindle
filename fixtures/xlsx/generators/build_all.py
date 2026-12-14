"""Regenerate the XLSX corpus and manifest.json (everything here is deterministic; rerunning leaves files byte-identical).

    python3 fixtures/xlsx/generators/build_all.py                 # every committed fixture + manifest.json
    python3 fixtures/xlsx/generators/build_all.py cell-types      # one fixture (manifest untouched)
    python3 fixtures/xlsx/generators/build_all.py --out DIR --stdlib   # the hand-authored and edge files only, elsewhere
    python3 fixtures/xlsx/generators/build_all.py --manifest      # write manifest.json only (no fixture is rebuilt)
    python3 fixtures/xlsx/generators/build_all.py --check         # exit 1 when manifest.json is not what the catalog gives

Run-time fixtures (zip bomb, huge dimension, 100k x 10 perf) are not written here: see build_runtime.py.
The producer-variety files need openpyxl, xlsxwriter and LibreOffice (`soffice`) installed locally; they are
authoring tools only and are committed as binaries, never rebuilt in CI.
"""
import argparse
import json
import os
import subprocess
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
OUT = os.path.dirname(HERE)
sys.path.insert(0, HERE)

import build_cf as CF  # noqa: E402
import build_dv as DV  # noqa: E402
import build_core as C  # noqa: E402
import build_edge as E  # noqa: E402
import build_objects as O  # noqa: E402
import build_opaque as OP  # noqa: E402
import build_probes as P  # noqa: E402
import build_producers as PR  # noqa: E402
import build_styles_formulas as SF  # noqa: E402
from catalog import CATALOG, LICENSE, OS, RECORDED_VERSIONS, RUNTIME  # noqa: E402

BUILDERS = {
    "cell-types": C.cell_types, "dates-1904": C.dates_1904, "dates-1904-formulas": C.dates_1904_formulas, "all-sheets-hidden": C.all_sheets_hidden, "styles-basic": C.styles_basic, "layout": C.layout, "sheet-properties": C.sheet_properties,
    "formula-too-long": C.formula_too_long, "names": C.names, "names-scopes": C.names_scopes, "implicit-intersection": C.implicit_intersection, "cf-basic": C.cf_basic, "data-validation": C.data_validation,
    "formulas-core": P.formulas_core, "number-format-probe": P.numfmt_probe, "formula-syntax": P.formula_syntax,
    "openpyxl-image": PR.openpyxl_image, "openpyxl-chart": PR.openpyxl_chart, "openpyxl-comment": PR.openpyxl_comment, "xlsxwriter-rich": PR.xlsxwriter_rich,
    "libreoffice-rich": PR.libreoffice_rich,
    "edge-truncated-zip": E.truncated_zip, "edge-no-workbook": E.no_workbook, "edge-bad-rels": E.bad_rels, "edge-xml-entities": E.xml_entities,
    "edge-encrypted": E.encrypted, "edge-legacy-xls": E.legacy_xls, "edge-duplicate-sheet-names": E.duplicate_sheet_names,
    "edge-index-out-of-range": E.index_out_of_range, "edge-invalid-xml": E.invalid_xml, "edge-empty-workbook": E.empty_workbook,
    "styles-theme": SF.styles_theme, "number-formats": SF.number_formats, "formulas-modern": SF.formulas_modern, "references": SF.references,
    "images": O.images, "charts": O.charts, "grid-charts": O.grid_charts, "grid-objects": O.grid_objects, "grid-hostile-svg": O.grid_hostile_svg, "grid-svg-budget": O.grid_svg_budget, "grid-svg-gradient": O.grid_svg_gradient, "comments": O.comments, "links": O.links, "tables": O.tables, "filters-sort": O.filters_sort, "filters-icons-x14": O.filters_icons_x14, "filters-colour": O.filters_colour,
    "pivots-slicers": O.pivots_slicers, "sparklines": O.sparklines, "cf-x14": O.x14_cf, "cf-rules": CF.cf_rules, "cf-kept": CF.cf_kept, "dv-rules": DV.dv_rules, "dv-kept": DV.dv_kept, "dv-hostile": DV.dv_hostile, "cf-hostile": CF.cf_hostile, "protection": O.protection, "print-setup": O.print_setup,
    "rich-text": O.rich_text, "macro-enabled": O.macro_enabled, "opaque-extras": OP.opaque_extras, "edge-opaque-hostile": OP.hostile,
}


def tool_versions():
    """The authoring tools installed here (for the person who rebuilds a producer file: `--tools` prints them). Never read by `manifest()`: the manifest records what the committed binaries were made with."""
    import openpyxl
    import xlsxwriter

    lo = subprocess.run(["soffice", "--version"], capture_output=True, text=True, check=True).stdout.split()
    return {"openpyxl": openpyxl.__version__, "xlsxwriter": xlsxwriter.__version__, "libreoffice": lo[1]}


def manifest():
    v = RECORDED_VERSIONS
    tools = {
        "programmatic": ("programmatic: hand-authored OOXML (Python 3 zipfile via fixtures/xlsx/generators/xlsxbuilder.py)", None),
        "openpyxl": ("openpyxl (Python), written by the library", v["openpyxl"]),
        "xlsxwriter": ("xlsxwriter (Python), written by the library", v["xlsxwriter"]),
        "libreoffice": ("openpyxl workbook converted by LibreOffice headless (soffice --convert-to xlsx)", f"{v['libreoffice']}, openpyxl {v['openpyxl']}"),
    }
    entries = []
    for e in [dict(x) for x in CATALOG + RUNTIME]:
        tool, version = tools[e.pop("tool")]
        src = {"tool": tool, **({"version": version} if version else {}), "os": OS}
        entries.append({"id": e.pop("id"), "filename": e.pop("filename"), "title": e.pop("title"), "source": src, "license": LICENSE, **e})
    return {"version": 1, "fixtures": entries}


def manifest_text():
    return json.dumps(manifest(), indent=2, ensure_ascii=False) + "\n"


def main(argv):
    ap = argparse.ArgumentParser(description=__doc__.split("\n")[0])
    ap.add_argument("ids", nargs="*")
    ap.add_argument("--out", default=OUT, help="directory to write into (default: fixtures/xlsx; the manifest is only written there)")
    ap.add_argument("--manifest", action="store_true", help="write manifest.json only")
    ap.add_argument("--check", action="store_true", help="exit 1 when manifest.json is not byte-identical to what the catalog gives")
    ap.add_argument("--tools", action="store_true", help="print the authoring tools installed here")
    ap.add_argument("--stdlib", action="store_true", help="only the files built without openpyxl, xlsxwriter or LibreOffice (these must rebuild byte-identically)")
    args = ap.parse_args(argv)
    if args.tools:
        print(json.dumps(tool_versions()))
        return
    if args.manifest or args.check:
        text = manifest_text()
        path = os.path.join(OUT, "manifest.json")
        if args.check:
            with open(path) as f:
                if f.read() != text:
                    raise SystemExit("manifest.json is not what catalog.py gives: run build_all.py --manifest and review the diff")
            return
        with open(path, "w") as f:
            f.write(text)
        return
    files = {e["id"]: e["filename"] for e in CATALOG}
    wanted = args.ids or [e["id"] for e in CATALOG if not args.stdlib or e["tool"] == "programmatic"]
    os.makedirs(args.out, exist_ok=True)
    for name in wanted:
        if name not in BUILDERS:
            raise SystemExit(f"unknown fixture {name!r}; known: {', '.join(sorted(BUILDERS))}")
        path = os.path.join(args.out, files[name])
        BUILDERS[name](path)
        print(f"wrote {path} ({os.path.getsize(path)} bytes)")
    if not args.ids and not args.stdlib and args.out == OUT:
        with open(os.path.join(OUT, "manifest.json"), "w") as f:
            f.write(manifest_text())


if __name__ == "__main__":
    main(sys.argv[1:])
