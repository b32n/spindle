"""Validates the XML parts of .xlsx files against the ECMA-376 transitional schemas, with lxml (a LOCAL check, not part of CI: no dependency is added,
python3 with lxml is an authoring tool). Run by `xsd-check.mts`, or by hand:

    python3 -I scripts/xlsx-fidelity/xsd-validate.py <folder with transitional/ and opc/> <folder of .xlsx files> [--list]

What it checks: workbook, worksheets, styles, shared strings, comments and metadata against `sml.xsd`; `[Content_Types].xml` and the relationships
against the OPC schemas; `docProps/app.xml` against the extended-properties schema. NOT checked here (the schemas they need are not in the set):
threaded comments, persons, VML, `docProps/core.xml` (the jest allow-list `packages/io/src/xlsx/schema` covers them).
Counted apart, not errors: `xml:space` on `<t>` (the schema declares no such attribute; Excel writes it) and the three icon sets (`3Stars`, `3Triangles`, `5Boxes`) the writer writes in `iconFilter` that `ST_IconSetType` does not list (on the list of what is unverified in Excel).
Exit status 1 when any other error is found.
"""
import os
import re
import sys
import zipfile
from collections import Counter

from lxml import etree

ROOTS = [
    (r'^xl/workbook\.xml$', 'sml'),
    (r'^xl/worksheets/[^/]+\.xml$', 'sml'),
    (r'^xl/styles\.xml$', 'sml'),
    (r'^xl/sharedStrings\.xml$', 'sml'),
    (r'^xl/comments[^/]*\.xml$', 'sml'),
    (r'^xl/metadata\.xml$', 'sml'),
    (r'^\[Content_Types\]\.xml$', 'ct'),
    (r'\.rels$', 'rel'),
    (r'^docProps/app\.xml$', 'app'),
]
XML_SPACE = re.compile(r"attribute '\{http://www\.w3\.org/XML/1998/namespace\}space'")
# the three icon sets the editor keeps and the schema's ST_IconSetType does not list (a divergence, on the list of what is unverified in Excel: `fixtures/xlsx/real-app-checks.md`)
ICON_SETS = re.compile(r"iconFilter'.*attribute 'iconSet'.*The value '(3Stars|3Triangles|5Boxes)'")


def main(argv):
    if len(argv) < 3:
        print(__doc__)
        return 2
    schemas, folder = argv[1], argv[2]
    load = lambda name: etree.XMLSchema(etree.parse(os.path.join(schemas, name)))
    validators = {
        'sml': load('transitional/sml.xsd'),
        'ct': load('opc/opc-contentTypes.xsd'),
        'rel': load('opc/opc-relationships.xsd'),
        'app': load('transitional/shared-documentPropertiesExtended.xsd'),
    }
    files = sorted(f for f in os.listdir(folder) if f.endswith('.xlsx'))
    errors, known, icons, parts = Counter(), 0, 0, 0
    bad_files = set()
    for name in files:
        with zipfile.ZipFile(os.path.join(folder, name)) as z:
            for part in z.namelist():
                kind = next((k for pattern, k in ROOTS if re.search(pattern, part)), None)
                if kind is None:
                    continue
                parts += 1
                doc = etree.fromstring(z.read(part))
                if validators[kind].validate(doc):
                    continue
                for e in validators[kind].error_log:
                    if XML_SPACE.search(e.message):
                        known += 1
                        continue
                    if ICON_SETS.search(e.message):
                        icons += 1
                        continue
                    errors[re.sub(r'\b\d+\b', 'N', f'{part.split("/")[-1] if kind == "sml" else part}: {e.message}')[:300]] += 1
                    bad_files.add(name)
    print(f'{len(files)} files, {parts} parts checked, {sum(errors.values())} errors in {len(bad_files)} files, {known} xml:space on <t> (not in the schema), {icons} icon sets beyond ST_IconSetType (listed as unverified)')
    for message, count in errors.most_common(25):
        print(f'  {count:6d}  {message}')
    return 1 if errors else 0


sys.exit(main(sys.argv))
