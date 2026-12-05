# The schema allow-list of the structural validator

`attributes.json` is DATA made from the ECMA-376 schemas by `xsd-attributes.ts` (the logic, run and measured by jest on small schemas) through
`scripts/xlsx-fidelity/gen-schema-attributes.mts` (the glue that reads the schema files and writes the result). `check-schema.ts` walks an XML part
against it; `validate-package.ts` runs that walk on every XML part of a package, so every test of the writer, every fixture round trip and the
seeded hostile models (`write/hostile/fuzz.ts`) are checked for the elements and attributes the schema gives each element.

What it holds, for every element reachable from the roots (`worksheet`, `workbook`, `styleSheet`, `sst`, `comments`, `metadata`, the content types,
the relationships, the app and core properties, the threaded comments and persons, and the VML shapes of the notes): the attributes the element may
carry, which are required, the values the schema allows for each (an enumeration, an integer range, a pattern, a boolean, a number), and the child
elements it may hold. It does NOT hold the order of the children (the validator checks that for the workbook and the worksheet), their number, or
the references between parts.

## Where the schemas come from, and what is not in the repository

The schema files are NOT committed: ECMA publishes them for anyone to download; only the data made from them is committed here (names of elements and
attributes and the values they allow, which are facts of the file format).

- ECMA-376, the Transitional schemas (also ISO/IEC 29500-4): `sml.xsd`, `shared-commonSimpleTypes.xsd`, `shared-relationshipReference.xsd`,
  `shared-documentPropertiesExtended.xsd`, `vml-main.xsd`, `vml-officeDrawing.xsd`, `vml-spreadsheetDrawing.xsd`, `vml-presentationDrawing.xsd`,
  `vml-wordprocessingDrawing.xsd` and the Open Packaging Conventions' `opc-contentTypes.xsd`, `opc-relationships.xsd`, `opc-coreProperties.xsd`.
- Microsoft's schemas of the threaded comments: `sml-2018-threadedcomments.xsd` and `sml-2020-threadedcomments2.xsd`; and of the x14 namespace `sml-2009-9-main.xsd` ([MS-XLSX]), of which only the element `iconFilter` is walked.
- The files the data was made from, by the first 16 hex digits of their SHA-256 (the files do not name their edition):

  | file | SHA-256 (first 16) |
  |------|--------------------|
  | `sml.xsd` | `beffeed56945c22a` |
  | `shared-commonSimpleTypes.xsd` | `8df6a1d927bbefb0` |
  | `shared-relationshipReference.xsd` | `12264f3c03d73831` |
  | `shared-documentPropertiesExtended.xsd` | `bc92e36ccd233722` |
  | `vml-main.xsd` | `f5ee623b08b6a669` |
  | `vml-officeDrawing.xsd` | `585bedc1313b4088` |
  | `vml-spreadsheetDrawing.xsd` | `6bdeb169c3717eb0` |
  | `vml-presentationDrawing.xsd` | `133c9f64a5c5d573` |
  | `vml-wordprocessingDrawing.xsd` | `475dcae1e7d1ea46` |
  | `opc-contentTypes.xsd` | `9e0b7209fc69ab11` |
  | `opc-relationships.xsd` | `f565adfef5a50204` |
  | `opc-coreProperties.xsd` | `451958454e8588df` |
  | `sml-2018-threadedcomments.xsd` | `e33ed1e6f302a6c4` |
  | `sml-2020-threadedcomments2.xsd` | `b72616f313be866d` |
  | `sml-2009-9-main.xsd` (only `iconFilter`) | `b1e7eb12a7f52aca` |

## How to regenerate

```
npx tsx scripts/xlsx-fidelity/gen-schema-attributes.mts <folder with transitional/, opc/ and microsoft/xlsx/ holding the files above>
npx tsx scripts/xlsx-fidelity/gen-schema-attributes.mts <folder> --check      # exit 1 when the committed file differs
```

The folder layout is the one the script names in `SCHEMA_SOURCES`. The namespaces of the drawing (`xdr`, `a`), of the word-processing text boxes inside
VML (`w`), of the variant types (`vt`) and of Dublin Core (`dc`, `dcterms`) are `OPAQUE` in the script: the writer emits none of them (or only
elements that carry no attribute), so an element of one is accepted with whatever it holds and is not looked into.

## What the check is and is not

- It is a check against what the SCHEMA allows, as data. It is not Excel: nothing here says Excel opens a file (`fixtures/xlsx/real-app-checks.md`).
- It finds what element order and counts cannot: `<col customFormat="1"/>` (only `<row>` has `customFormat`), an attribute that is misspelt, a value
  outside an enumeration or a range, an element in the wrong parent.
- The schema is stricter than Excel in places and Excel is stricter than the schema in others. Four icon sets (`3Stars`, `3Triangles`, `5Boxes`, `NoIcons`)
  that the editor model keeps are NOT in the schema's base `ST_IconSetType` (17 values; the first three are Excel 2010's, `NoIcons` is "No icon set"): this check refuses them in the base `iconFilter`,
  like any other value outside an enumeration. The writer writes a filter by one of them in the form of [MS-XLSX] 2.2.4 (an `mc:AlternateContent` in the
  `filterColumn`, the `Choice` with the x14 `iconFilter`, the `Fallback` with `customFilters`), and the allow-list knows two things for it: the x14 `iconFilter`
  (`x14:CT_IconFilter`, whose `ST_IconSetType` has the three and `NoIcons` besides the 17; made by `gen-schema-attributes.mts` from `microsoft/xlsx/sml-2009-9-main.xsd`)
  and ONE named allowance in `check-schema.ts` (`MC_PARENTS`): `mc:AlternateContent` is markup compatibility ([ISO/IEC 29500-3] 7.5), not a
  schema element, so it is allowed only as a child of `filterColumn`, with one `mc:Choice` (its `Requires` must be one prefix in scope that stands for the x14 namespace; it holds the
  x14 `iconFilter` and nothing else) and then one `mc:Fallback` (it holds what a `filterColumn` may hold), and no other attribute; the one exception is an x14 `iconFilter` of `NoIcons` (a record the specification says to ignore): its `Choice` stands alone, with no `Fallback`, and a `Fallback` after it is refused (UNVERIFIED in Excel).
- `xml:space` on a text element is no attribute of the schema; it is the one `xml:` attribute let through.
- The local, full-schema run (not part of CI, needs `python3` with `lxml` and the schema files): `scripts/xlsx-fidelity/xsd-check.mts`.
