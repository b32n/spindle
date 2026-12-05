// Makes `packages/io/src/xlsx/schema/attributes.json`, the allow-list of elements, children and attributes that the structural validator checks
// every package against, from the ECMA-376 transitional schemas (and Microsoft's threaded-comments schema): see `schema/README.md` there.
// The schema files are NOT in the repository (ECMA publishes them for anyone to download): give the folder that holds them.
//
//   npx tsx scripts/xlsx-fidelity/gen-schema-attributes.mts <schemas-folder> [--check]
//
// `--check` regenerates in memory and exits 1 when the committed file differs. What decides anything is `schema/xsd-attributes.ts`, run and
// measured by jest on small schemas; this file is the glue that reads the files and writes the result.
import { readFileSync, writeFileSync } from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import { buildSchemaData, schemaDataToJson } from '../../packages/io/src/xlsx/schema/xsd-attributes';

/** The schema files (relative to the folder given), the namespace code each gets in the data and the elements the walk starts from. */
const SCHEMA_SOURCES = [
  { file: 'transitional/sml.xsd', code: 'm', roots: ['worksheet', 'workbook', 'styleSheet', 'sst', 'comments', 'metadata'] },
  { file: 'transitional/shared-commonSimpleTypes.xsd', code: 's', roots: [] },
  { file: 'transitional/shared-relationshipReference.xsd', code: 'r', roots: [] },
  { file: 'opc/opc-coreProperties.xsd', code: 'cp', roots: ['*'] },
  { file: 'opc/opc-contentTypes.xsd', code: 'ct', roots: ['*'] },
  { file: 'opc/opc-relationships.xsd', code: 'rel', roots: ['*'] },
  { file: 'transitional/shared-documentPropertiesExtended.xsd', code: 'ep', roots: ['*'] },
  { file: 'microsoft/xlsx/sml-2018-threadedcomments.xsd', code: 'tc', roots: ['*'] },
  { file: 'microsoft/xlsx/sml-2020-threadedcomments2.xsd', code: 'tc2', roots: [] },
  // [MS-XLSX] x14 namespace: only `iconFilter` (CT_IconFilter, whose ST_IconSetType has the Excel 2010 sets), the child of a `filterColumn`'s mc:Choice
  { file: 'microsoft/xlsx/sml-2009-9-main.xsd', code: 'x14', roots: ['iconFilter'] },
  { file: 'transitional/vml-main.xsd', code: 'v', roots: ['*'] },
  { file: 'transitional/vml-officeDrawing.xsd', code: 'o', roots: ['*'] },
  { file: 'transitional/vml-presentationDrawing.xsd', code: 'pvml', roots: [] },
  { file: 'transitional/vml-wordprocessingDrawing.xsd', code: 'w10', roots: [] },
  { file: 'transitional/vml-spreadsheetDrawing.xsd', code: 'x', roots: ['*'] },
];

const root = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '../..');
const target = path.join(root, 'packages/io/src/xlsx/schema/attributes.json');
const folder = process.argv[2];
if (folder === undefined) {
  console.error('usage: gen-schema-attributes.mts <folder with the ECMA-376 schemas> [--check]');
  process.exit(2);
}
// the namespaces of the drawing, the word-processing text boxes of VML, the variant types and Dublin Core (its schemas are not part of the set): the writer emits none of them, so they are not walked
const OPAQUE = [
  { code: 'xdr', ns: 'http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing' },
  { code: 'a', ns: 'http://schemas.openxmlformats.org/drawingml/2006/main' },
  { code: 'w', ns: 'http://schemas.openxmlformats.org/wordprocessingml/2006/main' },
  { code: 'dc', ns: 'http://purl.org/dc/elements/1.1/' },
  { code: 'dcterms', ns: 'http://purl.org/dc/terms/' },
  { code: 'vt', ns: 'http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes' },
];
const data = buildSchemaData(
  SCHEMA_SOURCES.map((s) => ({ code: s.code, roots: s.roots, text: readFileSync(path.join(folder, s.file), 'utf8') })),
  OPAQUE
);
const json = schemaDataToJson(data);
if (process.argv.includes('--check')) {
  const same = readFileSync(target, 'utf8') === json;
  console.log(same ? 'schema/attributes.json is what the schemas give' : 'schema/attributes.json differs from what the schemas give');
  process.exit(same ? 0 : 1);
}
writeFileSync(target, json);
console.log(`wrote ${path.relative(root, target)} (${Object.keys(data.types).length} types, ${json.length} bytes)`);
