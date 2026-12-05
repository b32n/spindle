"""Validates the XML parts of .xlsx files against the ECMA-376 transitional schemas, with lxml (a LOCAL check, not part of CI: no dependency is added,
python3 with lxml is an authoring tool). Run by `xsd-check.mts`, or by hand:

    python3 -I scripts/xlsx-fidelity/xsd-validate.py <folder with transitional/ and opc/> <folder of .xlsx files> [--list]

What it checks: workbook, worksheets, styles, shared strings, comments and metadata against `sml.xsd`; `[Content_Types].xml` and the relationships
against the OPC schemas; `docProps/app.xml` against the extended-properties schema. NOT checked here (the schemas they need are not in the set):
threaded comments, persons, VML, `docProps/core.xml` (the jest allow-list `packages/io/src/xlsx/schema` covers them).
A worksheet's `mc:AlternateContent` ([ISO/IEC 29500-3] 7.5; the writer has it in a `filterColumn` for an icon filter by an Excel 2010 set, [MS-XLSX] 2.2.4) is
processed as a reader that does not know x14 does before the schema is applied (the Fallback replaces it, so `sml.xsd` sees the `customFilters`; a `NoIcons` Choice has none and is simply removed), and each
Choice is checked on its own: it must Require a prefix of the x14 namespace and hold one `iconFilter`, valid against `ST_IconSetType` and `CT_IconFilter` taken from
`microsoft/xlsx/sml-2009-9-main.xsd` of the schemas folder (that file imports schemas that are not in the set, so only those two types and the element are used).
Counted apart, not errors: `xml:space` on `<t>` (the schema declares no such attribute; Excel writes it). An icon set outside `ST_IconSetType` is an error like any other.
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
MC = 'http://schemas.openxmlformats.org/markup-compatibility/2006'
X14 = 'http://schemas.microsoft.com/office/spreadsheetml/2009/9/main'
XS = 'http://www.w3.org/2001/XMLSchema'


def load_x14_icon_filter(schemas):
    """A validator for the x14 `iconFilter` element only, made from the types of Microsoft's schema file (which cannot be loaded whole: it imports files not in the set)."""
    source = etree.parse(os.path.join(schemas, 'microsoft/xlsx/sml-2009-9-main.xsd')).getroot()
    wanted = {('simpleType', 'ST_IconSetType'), ('complexType', 'CT_IconFilter'), ('element', 'iconFilter')}
    small = etree.Element(f'{{{XS}}}schema', nsmap={'xsd': XS, None: X14}, targetNamespace=X14, elementFormDefault='qualified')
    for child in source:
        if (etree.QName(child).localname, child.get('name')) in wanted:
            small.append(child)
    return etree.XMLSchema(small)


def process_alternate_content(doc, x14_icon_filter, problems):
    """Replace each `mc:AlternateContent` by its Fallback's children (as a reader that does not know x14 does) and check each Choice; returns how many there were."""
    found = list(doc.iter(f'{{{MC}}}AlternateContent'))
    for ac in found:
        kids = [k for k in ac if isinstance(k.tag, str)]
        names = [etree.QName(k).localname if etree.QName(k).namespace == MC else '?' for k in kids]
        # `NoIcons` is a record the specification says to ignore, so the writer gives its Choice alone (no Fallback: a reader that does not know x14 then sees no filter)
        alone = names == ['Choice'] and [k.get('iconSet') for k in kids[0] if isinstance(k.tag, str)] == ['NoIcons']
        if names != ['Choice', 'Fallback'] and not alone:
            problems.append(f'AlternateContent holds {names}, not Choice then Fallback')
            continue
        choice, fallback = kids[0], (kids[1] if len(kids) > 1 else None)
        requires = (choice.get('Requires') or '').split()
        if len(requires) != 1 or choice.nsmap.get(requires[0]) != X14:
            problems.append(f'Choice Requires {requires}, which is not one prefix of the x14 namespace in scope')
        inner = [k for k in choice if isinstance(k.tag, str)]
        if len(inner) != 1 or inner[0].tag != f'{{{X14}}}iconFilter':
            problems.append('Choice does not hold one x14 iconFilter')
        elif not x14_icon_filter.validate(inner[0]):
            problems.extend(f'x14 iconFilter: {e.message}' for e in x14_icon_filter.error_log)
        parent, at = ac.getparent(), ac.getparent().index(ac)
        for offset, node in enumerate(list(fallback) if fallback is not None else []):
            parent.insert(at + offset, node)
        parent.remove(ac)
    return len(found)


XML_SPACE = re.compile(r"attribute '\{http://www\.w3\.org/XML/1998/namespace\}space'")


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
    x14_icon_filter = load_x14_icon_filter(schemas)
    alternates = 0
    files = sorted(f for f in os.listdir(folder) if f.endswith('.xlsx'))
    errors, known, parts = Counter(), 0, 0
    bad_files = set()
    for name in files:
        with zipfile.ZipFile(os.path.join(folder, name)) as z:
            for part in z.namelist():
                kind = next((k for pattern, k in ROOTS if re.search(pattern, part)), None)
                if kind is None:
                    continue
                parts += 1
                doc = etree.fromstring(z.read(part))
                if kind == 'sml':
                    mce_problems = []
                    alternates += process_alternate_content(doc, x14_icon_filter, mce_problems)
                    for problem in mce_problems:
                        errors[f'{part.split("/")[-1]}: {problem}'[:300]] += 1
                        bad_files.add(name)
                if validators[kind].validate(doc):
                    continue
                for e in validators[kind].error_log:
                    if XML_SPACE.search(e.message):
                        known += 1
                        continue
                    errors[re.sub(r'\b\d+\b', 'N', f'{part.split("/")[-1] if kind == "sml" else part}: {e.message}')[:300]] += 1
                    bad_files.add(name)
    print(f'{len(files)} files, {parts} parts checked, {sum(errors.values())} errors in {len(bad_files)} files, {known} xml:space on <t> (not in the schema), {alternates} mc:AlternateContent')
    for message, count in errors.most_common(25):
        print(f'  {count:6d}  {message}')
    return 1 if errors else 0


sys.exit(main(sys.argv))
