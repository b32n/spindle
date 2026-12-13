/** What the compatibility page reads from the code rather than from a harness report: the formats, the text encodings, the import limits and the function list. */
import { readFileSync } from 'node:fs';
import path from 'node:path';
import { DEFAULT_IMPORT_LIMITS } from '../../packages/io/src/common/safe-zip';
import { getAllFunctionDocs } from '../../packages/sheets-core/src/formula-parser/functions/catalog';
import { CSV_DELIMITERS, decodeCsvBytes } from '../../packages/shared/src/export/csv';
import type { AppFormats, CompatInput } from './render';

const DELIMITER_NAMES: Record<string, string> = { ',': 'comma', ';': 'semicolon', '\t': 'tab' };

const utf16 = (text: string, littleEndian: boolean, mark: boolean): Uint8Array => {
  const units = [...(mark ? '﻿' : ''), ...text].map((c) => c.charCodeAt(0));
  const out = new Uint8Array(units.length * 2);
  units.forEach((u, i) => {
    out[i * 2 + (littleEndian ? 0 : 1)] = u & 0xff;
    out[i * 2 + (littleEndian ? 1 : 0)] = u >> 8;
  });
  return out;
};

/** The probe: a text with a non-ASCII letter, written in each encoding; the encodings the decoder reads back are the ones it supports. */
export function csvEncodings(): { read: string[]; notRead: string[] } {
  const text = 'a,é\n1,2\n';
  const utf8 = new TextEncoder().encode(text);
  const probes: Array<[string, Uint8Array]> = [
    ['UTF-8, with or without a byte order mark', utf8],
    ['UTF-8 with a byte order mark', new Uint8Array([0xef, 0xbb, 0xbf, ...utf8])],
    ['UTF-16 little endian with a byte order mark', utf16(text, true, true)],
    ['UTF-16 big endian with a byte order mark', utf16(text, false, true)],
    [
      'UTF-16 little endian without a mark, when the text is mostly ASCII',
      utf16(text, true, false),
    ],
    ['UTF-16 big endian without a mark, when the text is mostly ASCII', utf16(text, false, false)],
    [
      'Windows-1252 and other legacy code pages',
      new Uint8Array([0x61, 0x2c, 0xe9, 0x0a, 0x31, 0x2c, 0x32, 0x0a]),
    ],
    [
      'UTF-32',
      new Uint8Array([
        0xff, 0xfe, 0, 0, 0x61, 0, 0, 0, 0x2c, 0, 0, 0, 0xe9, 0, 0, 0, 0x0a, 0, 0, 0,
      ]),
    ],
  ];
  const read: string[] = [];
  const notRead: string[] = [];
  for (const [name, bytes] of probes)
    (decodeCsvBytes(bytes).text.replace(/^﻿/, '') === text ? read : notRead).push(name);
  return { read: read.filter((n) => n !== 'UTF-8 with a byte order mark'), notRead };
}

const PACKAGES = path.resolve(__dirname, '../../packages');

/**
 * What an editor's Open takes and its Download writes, read from the text of its `file-io.ts` (the React packages cannot be loaded here: the
 * constants are not exported from their entry points): the `*_IMPORT_ACCEPT` string and the `label` of each entry of `*_EXPORT_FORMATS`.
 */
export function editorFormats(app: string, pkg: string, prefix: string): AppFormats {
  const text = readFileSync(path.join(PACKAGES, pkg, 'src/file-io.ts'), 'utf8');
  const open = new RegExp(`export const ${prefix}_IMPORT_ACCEPT = '([^']*)'`).exec(text);
  const list = new RegExp(
    `export const ${prefix}_EXPORT_FORMATS[^=]*= \\[([\\s\\S]*?)\\n\\];`
  ).exec(text);
  if (!open || !list)
    throw new Error(
      `${pkg}/src/file-io.ts: no ${prefix}_IMPORT_ACCEPT or ${prefix}_EXPORT_FORMATS found`
    );
  return {
    app,
    open: open[1],
    download: [...list[1].matchAll(/label: '([^']*)'/g)].map((m) => m[1]),
  };
}

/** Everything but the harness reports. */
export function codeSources(): Omit<CompatInput, 'reports'> {
  const encodings = csvEncodings();
  const formats = [
    editorFormats('Sheets', 'sheets-react', 'SHEETS'),
    editorFormats('Slides', 'slides-react', 'SLIDES'),
    editorFormats('Docs', 'docs-react', 'DOCS'),
  ];
  return {
    formats,
    csv: {
      delimiters: CSV_DELIMITERS.map((d) => DELIMITER_NAMES[d]),
      encodings: encodings.read,
      notRead: encodings.notRead,
    },
    limits: { ...DEFAULT_IMPORT_LIMITS },
    functions: getAllFunctionDocs().map((d) => ({ name: d.name, category: d.category })),
  };
}
