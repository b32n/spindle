import JSZip from 'jszip';

// Reads a downloaded .xlsx and builds small ones, with jszip and the XML text of the parts: the specs assert on what the file says, not on
// what a library makes of it. The reader knows what the specs ask of a file (cells, their style, merges, panes, widths, defined names), not
// the format; the builder writes the shared strings, the styles and the sheets a spec lists, and nothing else.

const MAIN = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const PKG_REL = 'http://schemas.openxmlformats.org/package/2006/relationships';
const XML = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n';

const unescapeXml = (t: string): string =>
  t
    .replace(/&lt;/g, '<')
    .replace(/&gt;/g, '>')
    .replace(/&quot;/g, '"')
    .replace(/&apos;/g, "'")
    .replace(/&#(\d+);/g, (_, d: string) => String.fromCodePoint(Number(d)))
    .replace(/&#x([0-9a-f]+);/gi, (_, h: string) => String.fromCodePoint(parseInt(h, 16)))
    .replace(/&amp;/g, '&');
const escapeXml = (t: string): string =>
  t.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');

const attr = (xml: string, name: string): string | undefined =>
  new RegExp(`\\s${name}="([^"]*)"`).exec(xml)?.[1];
/** The elements `<tag ...>...</tag>` or `<tag .../>` of `xml`, in order (no nesting of the same tag). */
const elements = (xml: string, tag: string): string[] =>
  [
    ...xml.matchAll(new RegExp(`<${tag}(?=[\\s/>])(?:\\s[^>]*?)?(?:/>|>[\\s\\S]*?</${tag}>)`, 'g')),
  ].map((m) => m[0]);
/** The inner XML of the first `<tag>` of `xml`. */
const inner = (xml: string, tag: string): string =>
  new RegExp(`<${tag}(?:\\s[^>]*)?>([\\s\\S]*?)</${tag}>`).exec(xml)?.[1] ?? '';

export interface XlsxCell {
  /** The value of a cell that holds no formula: a number, a boolean, a string; `undefined` for an empty or formula cell. */
  value: string | number | boolean | undefined;
  formula?: string;
  /** The saved result of a formula cell. */
  result?: string | number | boolean;
  /** The number format code of the cell's style (`undefined` for General and for a built-in id the file does not spell out). */
  numFmt?: string;
  bold: boolean;
  italic: boolean;
  underline: boolean;
  /** The ARGB of the font colour, lower-cased. */
  fontColor?: string;
  /** The ARGB of the solid fill, lower-cased. */
  fillColor?: string;
  horizontal?: string;
  borderTop?: string;
}

export interface XlsxSheet {
  name: string;
  state: string;
  /** The XML of the sheet part, as written. */
  xml: string;
  cell(ref: string): XlsxCell;
  merges: string[];
  /** The split of a frozen pane (`xSplit` columns, `ySplit` rows), if the sheet has one. */
  frozen?: { xSplit: number; ySplit: number };
  /** The width of a column (1-based) as the file gives it. */
  colWidth(col: number): number | undefined;
  /** The number of the last row the sheet writes. */
  rowCount: number;
}

export interface XlsxFile {
  sheetNames: string[];
  /** The index of the sheet the file opens on. */
  activeTab: number;
  /** The `<definedName>` elements: name, the sheet it is local to (an index) and its text. */
  definedNames: Array<{ name: string; localSheetId?: number; value: string }>;
  sheet(name: string): XlsxSheet;
  /** The sheets, in the order of the workbook. */
  sheets: XlsxSheet[];
}

/** Read a .xlsx the way the specs need it. */
export async function readXlsx(bytes: Uint8Array): Promise<XlsxFile> {
  const zip = await JSZip.loadAsync(bytes);
  const text = async (name: string): Promise<string> =>
    (await zip.file(name)?.async('string')) ?? '';
  const workbook = await text('xl/workbook.xml');
  const rels = await text('xl/_rels/workbook.xml.rels');
  const styles = await text('xl/styles.xml');
  const sst = elements(await text('xl/sharedStrings.xml'), 'si').map((si) =>
    unescapeXml(
      elements(si, 't')
        .map((t) => inner(t, 't'))
        .join('')
    )
  );

  const numFmts = new Map(
    elements(styles, 'numFmt').map((n) => [
      attr(n, 'numFmtId')!,
      unescapeXml(attr(n, 'formatCode') ?? ''),
    ])
  );
  const group = (tag: string, item: string): string[] => elements(inner(styles, tag), item);
  const [xfs, fonts, fills, borders] = [
    group('cellXfs', 'xf'),
    group('fonts', 'font'),
    group('fills', 'fill'),
    group('borders', 'border'),
  ];
  const argb = (xml: string): string | undefined => attr(xml, 'rgb')?.toLowerCase();

  const sheets: XlsxSheet[] = await Promise.all(
    elements(workbook, 'sheet').map(async (s): Promise<XlsxSheet> => {
      const target = elements(rels, 'Relationship').find((r) => attr(r, 'Id') === attr(s, 'r:id'));
      const xml = await text(
        `xl/${(attr(target ?? '', 'Target') ?? '').replace(/^\/?(xl\/)?/, '')}`
      );
      return {
        name: unescapeXml(attr(s, 'name')!),
        state: attr(s, 'state') ?? 'visible',
        xml,
        cell: () => {
          throw new Error('set below');
        },
        merges: [],
        colWidth: () => undefined,
        rowCount: 0,
      };
    })
  );
  for (const sheet of sheets) {
    const xml = sheet.xml;
    const cellXml = (ref: string): string =>
      elements(xml, 'c').find((c) => attr(c, 'r') === ref) ?? '';
    sheet.cell = (ref) => {
      const c = cellXml(ref);
      const t = attr(c, 't');
      const raw = inner(c, 'v');
      const parse = (): string | number | boolean | undefined => {
        if (c === '' || (raw === '' && t !== 'inlineStr')) return undefined;
        if (t === 's') return sst[Number(raw)];
        if (t === 'inlineStr')
          return unescapeXml(
            elements(c, 't')
              .map((x) => inner(x, 't'))
              .join('')
          );
        if (t === 'b') return raw === '1';
        if (t === 'str' || t === 'e') return unescapeXml(raw);
        return Number(raw);
      };
      const formulaXml = elements(c, 'f')[0];
      const xf = xfs[Number(attr(c, 's') ?? 0)] ?? '';
      const font = fonts[Number(attr(xf, 'fontId') ?? 0)] ?? '';
      const fill = fills[Number(attr(xf, 'fillId') ?? 0)] ?? '';
      const border = borders[Number(attr(xf, 'borderId') ?? 0)] ?? '';
      const fmt = attr(xf, 'numFmtId');
      const parsed = parse();
      return {
        value: formulaXml === undefined ? parsed : undefined,
        formula: formulaXml === undefined ? undefined : unescapeXml(inner(formulaXml, 'f')),
        result: formulaXml === undefined ? undefined : parsed,
        numFmt: fmt === undefined ? undefined : numFmts.get(fmt),
        bold: /<b(?:\s[^>]*)?\/>/.test(font) && !/<b val="(0|false)"/.test(font),
        italic: /<i(?:\s[^>]*)?\/>/.test(font) && !/<i val="(0|false)"/.test(font),
        underline: /<u(?:\s[^>]*)?\/>/.test(font) && !/<u val="none"/.test(font),
        fontColor: argb(elements(font, 'color')[0] ?? ''),
        fillColor: argb(elements(fill, 'fgColor')[0] ?? ''),
        horizontal: attr(elements(xf, 'alignment')[0] ?? '', 'horizontal'),
        borderTop: attr(elements(border, 'top')[0] ?? '', 'style'),
      };
    };
    sheet.merges = elements(xml, 'mergeCell').map((m) => attr(m, 'ref')!);
    const pane = elements(xml, 'pane')[0];
    if (pane && attr(pane, 'state') === 'frozen') {
      sheet.frozen = {
        xSplit: Number(attr(pane, 'xSplit') ?? 0),
        ySplit: Number(attr(pane, 'ySplit') ?? 0),
      };
    }
    const cols = elements(xml, 'col');
    sheet.colWidth = (col) => {
      const hit = cols.find((c) => Number(attr(c, 'min')) <= col && col <= Number(attr(c, 'max')));
      return hit && attr(hit, 'width') !== undefined ? Number(attr(hit, 'width')) : undefined;
    };
    sheet.rowCount = Math.max(0, ...elements(xml, 'row').map((r) => Number(attr(r, 'r'))));
  }

  return {
    sheetNames: sheets.map((s) => s.name),
    activeTab: Number(attr(elements(workbook, 'workbookView')[0] ?? '', 'activeTab') ?? 0),
    definedNames: elements(workbook, 'definedName').map((d) => ({
      name: attr(d, 'name')!,
      localSheetId:
        attr(d, 'localSheetId') === undefined ? undefined : Number(attr(d, 'localSheetId')),
      value: unescapeXml(inner(d, 'definedName')),
    })),
    sheets,
    sheet(name) {
      const found = sheets.find((s) => s.name === name);
      if (!found)
        throw new Error(`no sheet "${name}" in ${JSON.stringify(sheets.map((s) => s.name))}`);
      return found;
    },
  };
}

export type XlsxCellSpec =
  | string
  | number
  | { value?: string | number; formula?: string; result?: string | number; numFmt?: string };

export interface XlsxSheetSpec {
  name: string;
  /** Cells by reference (`A1`): a string, a number, or a formula (without `=`) with its saved result and/or a number format. */
  cells?: Record<string, XlsxCellSpec>;
  hidden?: boolean;
  /** ARGB of the tab colour. */
  tabColor?: string;
}

export interface XlsxSpec {
  sheets: XlsxSheetSpec[];
  /** The index of the sheet the file opens on. */
  activeTab?: number;
  definedNames?: Array<{ name: string; value: string; localSheetId?: number }>;
}

const colNumber = (letters: string): number =>
  [...letters].reduce((n, ch) => n * 26 + ch.charCodeAt(0) - 64, 0);
const splitRef = (ref: string): { col: number; row: number } => {
  const m = /^([A-Z]+)(\d+)$/.exec(ref)!;
  return { col: colNumber(m[1]), row: Number(m[2]) };
};

/** A minimal .xlsx package (shared strings, styles for the number formats asked for, one part per sheet), as bytes. */
export async function buildXlsx(spec: XlsxSpec): Promise<Buffer> {
  const strings: string[] = [];
  const formats: string[] = []; // custom number formats, in the order first used (id 164 + index)
  const styleOf = (code: string | undefined): number => {
    if (code === undefined) return 0;
    if (!formats.includes(code)) formats.push(code);
    return 1 + formats.indexOf(code);
  };
  const sheetXml = spec.sheets.map((sheet) => {
    const byRow = new Map<number, Array<[number, string]>>();
    for (const [ref, raw] of Object.entries(sheet.cells ?? {})) {
      const { col, row } = splitRef(ref);
      const cell = typeof raw === 'object' ? raw : { value: raw };
      const s = styleOf(cell.numFmt);
      const sAttr = s ? ` s="${s}"` : '';
      const result = cell.formula === undefined ? cell.value : cell.result;
      let body: string;
      if (cell.formula !== undefined) {
        const f = `<f>${escapeXml(cell.formula)}</f>`;
        body =
          typeof result === 'string'
            ? `<c r="${ref}"${sAttr} t="str">${f}<v>${escapeXml(result)}</v></c>`
            : `<c r="${ref}"${sAttr}>${f}${result === undefined ? '' : `<v>${result}</v>`}</c>`;
      } else if (typeof result === 'string') {
        if (!strings.includes(result)) strings.push(result);
        body = `<c r="${ref}"${sAttr} t="s"><v>${strings.indexOf(result)}</v></c>`;
      } else {
        body = `<c r="${ref}"${sAttr}>${result === undefined ? '' : `<v>${result}</v>`}</c>`;
      }
      byRow.set(row, [...(byRow.get(row) ?? []), [col, body]]);
    }
    const rows = [...byRow.entries()]
      .sort(([a], [b]) => a - b)
      .map(
        ([r, cells]) =>
          `<row r="${r}">${cells
            .sort(([a], [b]) => a - b)
            .map(([, body]) => body)
            .join('')}</row>`
      );
    const pr = sheet.tabColor ? `<sheetPr><tabColor rgb="${sheet.tabColor}"/></sheetPr>` : '';
    return `${XML}<worksheet xmlns="${MAIN}">${pr}<sheetData>${rows.join('')}</sheetData></worksheet>`;
  });

  const defined = (spec.definedNames ?? [])
    .map(
      (d) =>
        `<definedName name="${escapeXml(d.name)}"${d.localSheetId === undefined ? '' : ` localSheetId="${d.localSheetId}"`}>${escapeXml(d.value)}</definedName>`
    )
    .join('');
  const sheetEntries = spec.sheets
    .map(
      (s, i) =>
        `<sheet name="${escapeXml(s.name)}" sheetId="${i + 1}"${s.hidden ? ' state="hidden"' : ''} r:id="rId${i + 1}"/>`
    )
    .join('');
  const n = spec.sheets.length;
  const files: Record<string, string> = {
    '[Content_Types].xml':
      `${XML}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>` +
      '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>' +
      spec.sheets
        .map(
          (_, i) =>
            `<Override PartName="/xl/worksheets/sheet${i + 1}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>`
        )
        .join('') +
      '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>' +
      '<Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/></Types>',
    '_rels/.rels': `${XML}<Relationships xmlns="${PKG_REL}"><Relationship Id="rId1" Type="${REL}/officeDocument" Target="xl/workbook.xml"/></Relationships>`,
    'xl/workbook.xml':
      `${XML}<workbook xmlns="${MAIN}" xmlns:r="${REL}"><bookViews><workbookView activeTab="${spec.activeTab ?? 0}"/></bookViews>` +
      `<sheets>${sheetEntries}</sheets>${defined ? `<definedNames>${defined}</definedNames>` : ''}</workbook>`,
    'xl/_rels/workbook.xml.rels':
      `${XML}<Relationships xmlns="${PKG_REL}">` +
      spec.sheets
        .map(
          (_, i) =>
            `<Relationship Id="rId${i + 1}" Type="${REL}/worksheet" Target="worksheets/sheet${i + 1}.xml"/>`
        )
        .join('') +
      `<Relationship Id="rId${n + 1}" Type="${REL}/styles" Target="styles.xml"/><Relationship Id="rId${n + 2}" Type="${REL}/sharedStrings" Target="sharedStrings.xml"/></Relationships>`,
    'xl/styles.xml':
      `${XML}<styleSheet xmlns="${MAIN}">` +
      (formats.length
        ? `<numFmts count="${formats.length}">${formats.map((f, i) => `<numFmt numFmtId="${164 + i}" formatCode="${escapeXml(f)}"/>`).join('')}</numFmts>`
        : '') +
      '<fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts><fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills>' +
      '<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>' +
      `<cellXfs count="${1 + formats.length}"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>` +
      formats
        .map(
          (_, i) =>
            `<xf numFmtId="${164 + i}" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>`
        )
        .join('') +
      '</cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>',
    'xl/sharedStrings.xml': `${XML}<sst xmlns="${MAIN}" count="${strings.length}" uniqueCount="${strings.length}">${strings.map((s) => `<si><t xml:space="preserve">${escapeXml(s)}</t></si>`).join('')}</sst>`,
  };
  sheetXml.forEach((xml, i) => (files[`xl/worksheets/sheet${i + 1}.xml`] = xml));
  const zip = new JSZip();
  for (const [name, data] of Object.entries(files)) zip.file(name, data);
  return Buffer.from(await zip.generateAsync({ type: 'uint8array' }));
}
