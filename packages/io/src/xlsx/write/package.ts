import JSZip from 'jszip';
import { NS_CT, NS_PKG_REL, XML_DECLARATION, xmlAttr } from './xml';

// ---------------------------------------------------------------------------
// The package the writer fills: parts in a fixed order, the relationships of each, and from them `[Content_Types].xml` and the `.rels`
// parts. Nothing in it reads the clock or a random number, so the same parts give the same bytes: every entry has the same fixed date and
// the order is the order the parts were added (`[Content_Types].xml` first, then the package relationships).
// ---------------------------------------------------------------------------

/** DOS time of every entry: the zip format cannot go earlier, and a fixed value keeps the bytes the same from one run to the next. */
const ZIP_DATE = new Date(Date.UTC(1980, 0, 1));
/** Options of every entry: the one date, and no folder entries (a folder entry made on the way would carry the time of the machine). */
const FILE = { date: ZIP_DATE, createFolders: false };

export const REL_TYPE = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
export const CT_ROOT = 'application/vnd.openxmlformats-officedocument.spreadsheetml';

export const TYPE = {
  workbook: `${CT_ROOT}.sheet.main+xml`,
  worksheet: `${CT_ROOT}.worksheet+xml`,
  styles: `${CT_ROOT}.styles+xml`,
  sharedStrings: `${CT_ROOT}.sharedStrings+xml`,
  comments: `${CT_ROOT}.comments+xml`,
  metadata: `${CT_ROOT}.sheetMetadata+xml`,
  threadedComments: 'application/vnd.ms-excel.threadedcomments+xml',
  person: 'application/vnd.ms-excel.person+xml',
  core: 'application/vnd.openxmlformats-package.core-properties+xml',
  app: 'application/vnd.openxmlformats-officedocument.extended-properties+xml',
  vml: 'application/vnd.openxmlformats-officedocument.vmlDrawing',
} as const;

export interface Relationship {
  id: string;
  type: string;
  target: string;
  external: boolean;
}

/** The relationships of one part: ids are `rId1`, `rId2`, ... in the order they were added, so they are unique and stable (a kept part or element's own ids are `reserve`d first and skipped). */
export class Relationships {
  readonly list: Relationship[] = [];
  private readonly taken = new Set<string>();
  private next = 1;

  /** Add a relationship and give its id (the next `rIdN` that is not one of a kept element's). */
  add(type: string, target: string, external = false): string {
    while (this.taken.has(`rId${this.next}`)) this.next++;
    const id = `rId${this.next++}`;
    this.taken.add(id);
    this.list.push({ id, type, target, external });
    return id;
  }

  /** Add a relationship under the id the file gave it (the kept elements name it in their own text). False when the id is already taken: the first stays. */
  reserve(rel: Relationship): boolean {
    if (this.taken.has(rel.id)) return false;
    this.taken.add(rel.id);
    this.list.push(rel);
    return true;
  }

  xml(): string {
    return (
      `${XML_DECLARATION}<Relationships xmlns="${NS_PKG_REL}">` +
      this.list.map((r) => `<Relationship Id="${r.id}" Type="${xmlAttr(r.type)}" Target="${xmlAttr(r.target)}"${r.external ? ' TargetMode="External"' : ''}/>`).join('') +
      '</Relationships>'
    );
  }
}

interface Part {
  name: string;
  data: string | Uint8Array;
  /** Content type of an `Override`; a part whose extension has a `Default` has none. */
  type?: string;
}

/** The `.rels` part of a part (`xl/workbook.xml` is `xl/_rels/workbook.xml.rels`, the package itself `_rels/.rels`). */
export const relsPartOf = (part: string): string => {
  const slash = part.lastIndexOf('/');
  return `${part.slice(0, slash + 1)}_rels/${part.slice(slash + 1)}.rels`;
};

/** Digits compare as numbers (`sheet2` before `sheet10`), everything else by code unit: the same order on every machine (no locale). */
function naturalCompare(a: string, b: string): number {
  const x = a.split(/(\d+)/);
  const y = b.split(/(\d+)/);
  for (let i = 0; i < Math.min(x.length, y.length); i++) {
    if (x[i] === y[i]) continue;
    if (i % 2 === 1) return Number(x[i]) - Number(y[i]) || (x[i] < y[i] ? -1 : 1);
    return x[i] < y[i] ? -1 : 1;
  }
  return x.length - y.length;
}

const rank = (name: string): number =>
  name.startsWith('docProps/') ? 0 : name === 'xl/workbook.xml' ? 1 : name.startsWith('xl/worksheets/') ? 2 : name === 'xl/styles.xml' ? 3 : name === 'xl/sharedStrings.xml' ? 4 : 5;

/** The order of the parts in the zip: the document properties, the workbook, the sheets, the styles and strings, then the rest by name. */
const partOrder = (a: Part, b: Part): number => rank(a.name) - rank(b.name) || naturalCompare(a.name, b.name);

export class PackageBuilder {
  private readonly parts: Part[] = [];
  private readonly names = new Set<string>();
  private readonly relationships = new Map<string, Relationships>();
  /** Default content types by extension (`rels` and `xml` always). */
  private readonly defaults = new Map<string, string>([
    ['rels', 'application/vnd.openxmlformats-package.relationships+xml'],
    ['xml', 'application/xml'],
  ]);

  /** Whether a part of that name is in the package (names are compared as they are written: a package never names a part twice). */
  has(name: string): boolean {
    return this.names.has(name);
  }

  /** Add a part. A part that is already there is not written over: that is a bug of the writer, and the package would have a part twice. */
  add(name: string, data: string | Uint8Array, type?: string): void {
    if (this.names.has(name)) throw new Error(`the package already has the part ${name}`);
    this.names.add(name);
    this.parts.push({ name, data, ...(type === undefined ? {} : { type }) });
  }

  /** Say that every part with this extension has this content type (the VML drawings of the notes). */
  addDefault(extension: string, type: string): void {
    this.defaults.set(extension, type);
  }

  /** The relationships of `source` (a part name, or `''` for the package). Created on first use; the `.rels` part is written with the package. */
  rels(source: string): Relationships {
    let rels = this.relationships.get(source);
    if (rels === undefined) {
      rels = new Relationships();
      this.relationships.set(source, rels);
    }
    return rels;
  }

  contentTypes(): string {
    return (
      `${XML_DECLARATION}<Types xmlns="${NS_CT}">` +
      [...this.defaults].map(([extension, type]) => `<Default Extension="${xmlAttr(extension)}" ContentType="${xmlAttr(type)}"/>`).join('') +
      this.parts.filter((p) => p.type !== undefined).map((p) => `<Override PartName="/${xmlAttr(p.name)}" ContentType="${xmlAttr(p.type as string)}"/>`).join('') +
      '</Types>'
    );
  }

  /** The zip: `[Content_Types].xml`, the package relationships, then the parts in a fixed order (`partOrder`), each followed by its own relationships. */
  async toBytes(): Promise<Uint8Array> {
    const zip = new JSZip();
    zip.file('[Content_Types].xml', this.contentTypes(), FILE);
    const root = this.relationships.get('');
    if (root !== undefined) zip.file('_rels/.rels', root.xml(), FILE);
    for (const part of [...this.parts].sort(partOrder)) {
      zip.file(part.name, part.data, FILE);
      const rels = this.relationships.get(part.name);
      if (rels !== undefined && rels.list.length > 0) zip.file(relsPartOf(part.name), rels.xml(), FILE);
    }
    return zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE', compressionOptions: { level: 6 } });
  }
}
