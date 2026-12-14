/**
 * A zip writer of the tests' own, for archives JSZip's generator cannot make: it writes every name exactly as given (`../x`, `a/./b`,
 * `a//b`), keeps the central and the local copy of a name apart, adds a Unicode-path field, writes zip64 records and puts bytes in front
 * of the archive. Stored entries only, built on nothing but this file, so a test of the safe zip is not judged by the library under it.
 */

const CRC_TABLE = Uint32Array.from({ length: 256 }, (_, n) => {
  let c = n;
  for (let k = 0; k < 8; k++) c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1;
  return c >>> 0;
});

export function crc32(data: Uint8Array): number {
  let c = 0xffffffff;
  for (const b of data) c = CRC_TABLE[(c ^ b) & 0xff] ^ (c >>> 8);
  return (c ^ 0xffffffff) >>> 0;
}

export interface RawEntry {
  /** The name in the central directory. */
  name: string;
  /** The name in the local header, when it is to differ. */
  localName?: string;
  /** The name's bytes in the central directory, as they are (an overlong or otherwise invalid UTF-8 form); `name` is not used for them. */
  nameBytes?: number[];
  /** The name's bytes in the local header, as they are. */
  localNameBytes?: number[];
  /** Set the UTF-8 name flag (bit 11) in both headers. */
  utf8Flag?: boolean;
  /** A Unicode-path extra field (id 0x7075) holding this name, in the central record. */
  unicodePath?: string;
  /** The content; empty by default. */
  data?: string;
  /** Write the local header offset as a zip64 extra field (the record carries 0xFFFFFFFF). */
  wideOffset?: boolean;
  /** Write the sizes as zip64 extra fields too (the record carries 0xFFFFFFFF for each): they come before the offset in the field. */
  wideSizes?: boolean;
  /** Extra field bytes to put in the central record as they are. */
  extra?: number[];
}

export interface RawZipOptions {
  /** Write the zip64 end-of-central-directory record and its locator (the end record carries 0xFFFF and 0xFFFFFFFF). */
  zip64?: boolean;
  /** Bytes in front of the archive (every offset in it stays relative to the archive's own start). */
  prefix?: Uint8Array;
  /** The archive comment. */
  comment?: Uint8Array;
}

const enc = new TextEncoder();

/** The bytes of `text` with every ASCII character written as the two-byte (overlong) form a strict UTF-8 decoder refuses: `.` is `C0 AE`, `x` is `C1 B8`. */
export const overlong = (text: string): number[] => [...text].flatMap((c) => [0xc0 | (c.charCodeAt(0) >> 6), 0x80 | (c.charCodeAt(0) & 0x3f)]);
const u16 = (n: number): number[] => [n & 0xff, (n >>> 8) & 0xff];
const u32 = (n: number): number[] => [n & 0xff, (n >>> 8) & 0xff, (n >>> 16) & 0xff, (n >>> 24) & 0xff];
const u64 = (n: number): number[] => [...u32(n >>> 0), ...u32(Math.floor(n / 2 ** 32))];

export function rawZip(entries: RawEntry[], options: RawZipOptions = {}): Uint8Array {
  const out: number[] = [];
  const central: number[] = [];
  for (const entry of entries) {
    const body = enc.encode(entry.data ?? '');
    const crc = crc32(body);
    const offset = out.length;
    const local = Uint8Array.from(entry.localNameBytes ?? enc.encode(entry.localName ?? entry.name));
    const flags = entry.utf8Flag ? 0x800 : 0;
    out.push(0x50, 0x4b, 3, 4, ...u16(20), ...u16(flags), ...u16(0), ...u16(0), ...u16(0x21), ...u32(crc), ...u32(body.length), ...u32(body.length), ...u16(local.length), ...u16(0), ...local, ...body);

    const name = Uint8Array.from(entry.nameBytes ?? enc.encode(entry.name));
    const extra: number[] = [];
    if (entry.unicodePath !== undefined) {
      const path = enc.encode(entry.unicodePath);
      extra.push(...u16(0x7075), ...u16(5 + path.length), 1, ...u32(crc32(name)), ...path);
    }
    if (entry.wideOffset || entry.wideSizes) {
      const wide = [...(entry.wideSizes ? [...u64(body.length), ...u64(body.length)] : []), ...(entry.wideOffset ? u64(offset) : [])];
      extra.push(...u16(0x0001), ...u16(wide.length), ...wide);
    }
    extra.push(...(entry.extra ?? []));
    central.push(
      ...[0x50, 0x4b, 1, 2, ...u16(20), ...u16(20), ...u16(flags), ...u16(0), ...u16(0), ...u16(0x21), ...u32(crc), ...u32(entry.wideSizes ? 0xffffffff : body.length), ...u32(entry.wideSizes ? 0xffffffff : body.length)],
      ...[...u16(name.length), ...u16(extra.length), ...u16(0), ...u16(0), ...u16(0), ...u32(0), ...u32(entry.wideOffset ? 0xffffffff : offset)],
      ...name,
      ...extra
    );
  }
  const directoryAt = out.length;
  for (const byte of central) out.push(byte); // not a spread: a long directory overflows the call stack
  const comment = options.comment ?? new Uint8Array(0);
  if (options.zip64) {
    const recordAt = out.length;
    out.push(0x50, 0x4b, 6, 6, ...u64(44), ...u16(45), ...u16(45), ...u32(0), ...u32(0), ...u64(entries.length), ...u64(entries.length), ...u64(central.length), ...u64(directoryAt));
    out.push(0x50, 0x4b, 6, 7, ...u32(0), ...u64(recordAt), ...u32(1));
    out.push(0x50, 0x4b, 5, 6, ...u16(0xffff), ...u16(0xffff), ...u16(0xffff), ...u16(0xffff), ...u32(0xffffffff), ...u32(0xffffffff), ...u16(comment.length), ...comment);
  } else {
    out.push(0x50, 0x4b, 5, 6, ...u16(0), ...u16(0), ...u16(entries.length), ...u16(entries.length), ...u32(central.length), ...u32(directoryAt), ...u16(comment.length), ...comment);
  }
  const prefix = options.prefix ?? new Uint8Array(0);
  const all = new Uint8Array(prefix.length + out.length);
  all.set(prefix);
  all.set(out, prefix.length);
  return all;
}

// ---- the smallest valid package of each format ---------------------------------------------------------------------------

export type PackageFormat = 'xlsx' | 'pptx' | 'docx';

const XML = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>';
const NS_REL = 'http://schemas.openxmlformats.org/package/2006/relationships';
const NS_OD = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const NS_CT = 'http://schemas.openxmlformats.org/package/2006/content-types';

const types = (part: string, type: string): string =>
  `${XML}<Types xmlns="${NS_CT}"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/${part}" ContentType="${type}"/></Types>`;
const rels = (type: string, target: string): string => `${XML}<Relationships xmlns="${NS_REL}"><Relationship Id="rId1" Type="${NS_OD}/${type}" Target="${target}"/></Relationships>`;
const emptyRels = `${XML}<Relationships xmlns="${NS_REL}"/>`;

/** The main part of a format's package, holding `text` (what a test looks for in the model to see which entry was read). */
export function mainPart(format: PackageFormat, text: string): string {
  if (format === 'xlsx')
    return `${XML}<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row r="1"><c r="A1" t="inlineStr"><is><t>${text}</t></is></c></row></sheetData></worksheet>`;
  if (format === 'pptx')
    return `${XML}<p:sld xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"><p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/><p:sp><p:nvSpPr><p:cNvPr id="2" name="Title"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr/><p:txBody><a:bodyPr/><a:p><a:r><a:t>${text}</a:t></a:r></a:p></p:txBody></p:sp></p:spTree></p:cSld></p:sld>`;
  return `${XML}<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p><w:r><w:t>${text}</w:t></w:r></w:p></w:body></w:document>`;
}

/** The entries of the smallest package an importer reads whole; the main part is the last one. */
export function minimalPackage(format: PackageFormat, text = 'hello'): RawEntry[] {
  const main = mainPart(format, text);
  if (format === 'xlsx')
    return [
      { name: '[Content_Types].xml', data: types('xl/workbook.xml', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml') },
      { name: '_rels/.rels', data: rels('officeDocument', 'xl/workbook.xml') },
      { name: 'xl/workbook.xml', data: `${XML}<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="${NS_OD}"><sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets></workbook>` },
      { name: 'xl/_rels/workbook.xml.rels', data: rels('worksheet', 'worksheets/sheet1.xml') },
      { name: 'xl/worksheets/sheet1.xml', data: main },
    ];
  if (format === 'pptx')
    return [
      { name: '[Content_Types].xml', data: types('ppt/presentation.xml', 'application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml') },
      { name: '_rels/.rels', data: rels('officeDocument', 'ppt/presentation.xml') },
      { name: 'ppt/presentation.xml', data: `${XML}<p:presentation xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="${NS_OD}" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"><p:sldIdLst><p:sldId id="256" r:id="rId1"/></p:sldIdLst><p:sldSz cx="9144000" cy="5143500"/></p:presentation>` },
      { name: 'ppt/_rels/presentation.xml.rels', data: rels('slide', 'slides/slide1.xml') },
      { name: 'ppt/slides/slide1.xml', data: main },
    ];
  return [
    { name: '[Content_Types].xml', data: types('word/document.xml', 'application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml') },
    { name: '_rels/.rels', data: rels('officeDocument', 'word/document.xml') },
    { name: 'word/document.xml', data: main },
  ];
}

/** A relationships part with no relationship in it (what a shadow of one leaves). */
export const EMPTY_RELS = emptyRels;
