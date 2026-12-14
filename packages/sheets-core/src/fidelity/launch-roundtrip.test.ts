import { loadBuiltApi } from '../../../../scripts/xlsx-fidelity/api';
import type { WorkbookLike, XlsxEditorApi } from '../../../../scripts/xlsx-fidelity/api';
import { numberFormatCodes } from '../../../../scripts/launch/conformance';
import {
  NORMALISATIONS,
  SAMPLE_VALUES,
  sameDisplay,
  ROUNDTRIP_BAR_PERCENT,
  classify,
  codesOf,
  codesWorkbook,
  renderRoundtripPage,
  roundtripCodes,
  roundtripStats,
  type CodeResult,
  type RoundtripStatus,
} from '../../../../scripts/launch/roundtrip';
import { formatValue } from '../number-format';
import { buildZip, readZipText } from '../../../../scripts/launch/probe-zip';

const result = (id: number, status: RoundtripStatus, over: Partial<CodeResult> = {}): CodeResult => ({ id, code: `c${id}`, after: `c${id}`, again: `c${id}`, status, ...over });
/** `n` results of which the first `survived` are identical and the rest changed. */
const share = (n: number, survived: number, status: RoundtripStatus = 'identical'): CodeResult[] =>
  Array.from({ length: n }, (_v, i) => (i < survived ? result(i + 1, status) : result(i + 1, 'changed', { after: 'other' })));

describe('codesWorkbook and codesOf', () => {
  it('writes one cell per code with its own format, and reads the codes back from the package', () => {
    const codes = ['0.00', '"a" & <b>', 'General', "it's"];
    const bytes = codesWorkbook(codes);
    const styles = readZipText(bytes).get('xl/styles.xml') as string;
    expect(styles).toContain('<numFmts count="4">');
    expect(styles).toContain('formatCode="&quot;a&quot; &amp; &lt;b&gt;"');
    expect(styles).toContain('<cellXfs count="5">');
    expect(codesOf(bytes, 4)).toEqual(codes);
  });

  it('reads a built-in id from the ECMA table, an unknown id as no code, and a cell without a format as none', () => {
    const write = (xfs: string, cells: string, formats = ''): Uint8Array =>
      buildZip([
        { name: 'xl/styles.xml', data: `<styleSheet><numFmts count="1">${formats}</numFmts><cellXfs count="3"><xf numFmtId="0"/>${xfs}</cellXfs></styleSheet>` },
        { name: 'xl/worksheets/sheet1.xml', data: `<worksheet><sheetData>${cells}</sheetData></worksheet>` },
      ]);
    const bytes = write('<xf numFmtId="2" applyNumberFormat="1"/><xf numFmtId="150"/><xf fontId="0"/>', '<c r="A1" s="1"/><c r="A2" s="2"/><c r="A3"/><c r="A4" s="9"/><c r="B1" s="1"/><c r="A6" s="3"/>');
    expect(codesOf(bytes, 6)).toEqual(['0.00', null, 'General', null, null, 'General']);
    const decoded = write('<xf numFmtId="164"/>', '<c r="A1" s="1"/>', '<numFmt numFmtId="164" formatCode="&#x24;0&#46;0 &apos;x&apos;"/>');
    expect(codesOf(decoded, 1)).toEqual(["$0.0 'x'"]);
    const upper = write('<xf numFmtId="164"/>', '<c r="A1" s="1"/>', '<numFmt numFmtId="164" formatCode="&#X24;&#x30;"/>');
    expect(codesOf(upper, 1)).toEqual(['$0']);
  });

  it('gives no code for a package with no styles or no sheet', () => {
    expect(codesOf(buildZip([{ name: 'a', data: 'x' }]), 2)).toEqual([null, null]);
  });
});

describe('classify', () => {
  it.each<[string, string | null, string | null, RoundtripStatus]>([
    ['0.00', '0.00', '0.00', 'identical'],
    // a display change is a change: the editor shows 45000.5 as 03-15-23 before and 3/15/2023 after
    ['mm-dd-yy', 'm/d/yyyy', 'm/d/yyyy', 'changed'],
    ['\\$0.00', '$0.00', '$0.00', 'changed'],
    ['mm-dd-yy', 'm/d/yy', 'm/d/yy', 'changed'],
    ['0.00', null, null, 'lost'],
    ['0.00', '0.00', '0.0', 'unsettled'],
    ['0.00', '0.00', null, 'unsettled'],
  ])('%s -> %s -> %s is %s', (code, after, again, status) => {
    expect(classify(code, after, again)).toBe(status);
  });

  it('lists one candidate, and the formatter, not the list, decides whether it is a normalisation', () => {
    expect(NORMALISATIONS).toEqual([{ from: 'mm-dd-yy', to: 'm/d/yyyy' }]);
    expect(classify('m/d/yyyy', 'm/d/yyyy', 'm/d/yyyy')).toBe('identical');
    // a candidate whose two spellings show the same on every sample is a normalisation (both are a literal dollar sign)
    const same = [{ from: '\\$0.00', to: '$0.00' }];
    expect(classify('\\$0.00', '$0.00', '$0.00', same)).toBe('normalised');
    expect(classify('\\$0.00', '$0.00', '$0.000', same)).toBe('unsettled');
    // one that shows differently is a change, whatever the list says
    expect(classify('mm-dd-yy', 'm/d/yyyy', 'm/d/yyyy', [{ from: 'mm-dd-yy', to: 'm/d/yyyy' }])).toBe('changed');
    // and a pair that is not listed is a change even if it shows the same
    expect(classify('\\$0.00', '$0.00', '$0.00', [])).toBe('changed');
  });

  it("asks the editor's own formatter, on representative values", () => {
    expect(SAMPLE_VALUES).toContain(45000.5);
    expect(formatValue(45000.5, 'mm-dd-yy').text).toBe('03-15-23');
    expect(formatValue(45000.5, 'm/d/yyyy').text).toBe('3/15/2023');
    expect(sameDisplay('mm-dd-yy', 'm/d/yyyy')).toBe(false);
    expect(sameDisplay('\\$0.00', '$0.00')).toBe(true);
    expect(sameDisplay('0.00', '0.00')).toBe(true);
    expect(sameDisplay('0.00', '0.0')).toBe(false);
  });
});

describe('roundtripStats', () => {
  it('counts the identical and the normalised apart, and lists what did not survive', () => {
    const s = roundtripStats([result(1, 'identical'), result(2, 'normalised'), result(3, 'changed'), result(4, 'lost', { after: null }), result(5, 'unsettled'), result(6, 'identical')]);
    expect([s.total, s.identical, s.normalised]).toEqual([6, 2, 1]);
    expect(s.failed.map((f) => f.id)).toEqual([3, 4, 5]);
    expect(s.percent).toBe('50.0%');
    expect(s.percentIdentical).toBe('33.3%');
  });

  it('reads the bar by an integer comparison, met at exactly 95% and not at 94', () => {
    expect(ROUNDTRIP_BAR_PERCENT).toBe(95);
    expect(roundtripStats(share(100, 95)).met).toBe(true);
    expect(roundtripStats(share(100, 94)).met).toBe(false);
    expect(roundtripStats(share(20, 19)).met).toBe(true);
    expect(roundtripStats(share(20, 18)).met).toBe(false);
    expect(roundtripStats(share(151, 144)).met).toBe(true); // 95.36%
    expect(roundtripStats(share(151, 143)).met).toBe(false); // 94.70%
    expect(roundtripStats(share(1, 1)).met).toBe(true);
    expect(roundtripStats(share(100, 100)).met).toBe(true);
  });

  it('counts a normalised code as surviving for the bar, and not as identical', () => {
    const s = roundtripStats([...share(19, 19), result(20, 'normalised')]);
    expect([s.identical, s.normalised, s.met, s.percent, s.percentIdentical]).toEqual([19, 1, true, '100.0%', '95.0%']);
    const edge = roundtripStats([...share(18, 17), result(19, 'normalised'), result(20, 'normalised')]);
    expect([edge.identical, edge.normalised, edge.met, edge.percent, edge.percentIdentical]).toEqual([17, 2, true, '95.0%', '85.0%']);
    const below = roundtripStats([...share(17, 16), result(18, 'normalised'), result(19, 'normalised'), result(20, 'changed')]);
    expect([below.identical, below.normalised, below.met]).toEqual([16, 2, false]);
  });

  it('is not met with nothing measured, and prints the shared one-decimal rounding', () => {
    const none = roundtripStats([]);
    expect([none.met, none.percent, none.percentIdentical]).toEqual([false, 'n/a', 'n/a']);
    expect(roundtripStats(share(3000, 2999)).percent).toBe('100.0%');
    expect(roundtripStats(share(3000, 2999)).met).toBe(true);
  });
});

describe('roundtripCodes', () => {
  /** An editor whose export writes the codes the way `rewrite` says, from what the import was given. */
  const editor = (rewrite: (code: string | null) => string | null | 'drop'): XlsxEditorApi => {
    const api = {
      createWorkbook: () => ({ bytes: new Uint8Array(), getData: () => ({}) }) as WorkbookLike & { bytes: Uint8Array },
      importFromXlsx: async (bytes: Uint8Array, workbook: WorkbookLike & { bytes?: Uint8Array }) => {
        workbook.bytes = bytes;
        return { warnings: [], loss: {} as never };
      },
      exportToXlsx: async (workbook: WorkbookLike & { bytes?: Uint8Array }) => {
        const bytes = workbook.bytes as Uint8Array;
        const codes = codesOf(bytes, 4);
        return codesWorkbook(codes.map((c) => rewrite(c)).map((c) => (c === 'drop' || c === null ? 'General' : c)));
      },
      inspectXlsx: async () => ({}) as never,
      functionNames: () => new Set<string>(),
    };
    return api as unknown as XlsxEditorApi;
  };
  const codes = ['0.00', 'mm-dd-yy', '#,##0', '@'];

  it('reads an editor that keeps every code as every code surviving', async () => {
    const r = await roundtripCodes(editor((c) => c), codes);
    expect(r.map((x) => [x.id, x.code, x.after, x.again, x.status])).toEqual([
      [1, '0.00', '0.00', '0.00', 'identical'],
      [2, 'mm-dd-yy', 'mm-dd-yy', 'mm-dd-yy', 'identical'],
      [3, '#,##0', '#,##0', '#,##0', 'identical'],
      [4, '@', '@', '@', 'identical'],
    ]);
  });

  it('reads an editor that rewrites a code as the code changed, one that rewrites mm-dd-yy as m/d/yyyy as changed (it shows differently), and one that drops the format as General', async () => {
    const changed = await roundtripCodes(editor((c) => (c === '0.00' ? '0.0' : c)), codes);
    expect(changed.map((x) => x.status)).toEqual(['changed', 'identical', 'identical', 'identical']);
    const norm = await roundtripCodes(editor((c) => (c === 'mm-dd-yy' ? 'm/d/yyyy' : c)), codes);
    expect(norm.map((x) => x.status)).toEqual(['identical', 'changed', 'identical', 'identical']);
    const dropped = await roundtripCodes(editor((c) => (c === '#,##0' ? 'drop' : c)), codes);
    expect(dropped[2]).toMatchObject({ after: 'General', status: 'changed' });
  });

  it('reads a code that moves again on the second round trip as unsettled', async () => {
    let calls = 0;
    const r = await roundtripCodes(editor((c) => (c === '0.00' ? (calls++ % 2 === 0 ? '0.00' : '0.000') : c)), codes);
    expect(r[0]).toMatchObject({ after: '0.00', again: '0.000', status: 'unsettled' });
  });

  it('puts the codes through the exporter and importer of the editor: the real ones keep the table', async () => {
    const api = await loadBuiltApi();
    const table = numberFormatCodes();
    const r = await roundtripCodes(api, table);
    const s = roundtripStats(r);
    expect(s.total).toBe(table.length);
    expect(s.total).toBeGreaterThanOrEqual(150);
    // the table's codes pass the bar today; a regression of the editor that loses codes turns this red
    expect(s.met).toBe(true);
    // the codes that do not survive, by name: `mm-dd-yy` shows 03-15-23 before and 3/15/2023 after; `\$0.00` is written as `$0.00`
    expect(r.filter((x) => x.status !== 'identical').map((x) => [x.code, x.after, x.status])).toEqual([
      ['mm-dd-yy', 'm/d/yyyy', 'changed'],
      ['\\$0.00', '$0.00', 'changed'],
    ]);
    expect([s.total, s.identical, s.normalised, s.percent]).toEqual([151, 149, 0, '98.7%']);
  });
});

describe('renderRoundtripPage', () => {
  it('prints the definition, the counts, the codes that did not survive and the normalised ones', () => {
    const page = renderRoundtripPage([result(1, 'identical'), result(2, 'normalised', { code: 'mm-dd-yy', after: 'm/d/yyyy', again: 'm/d/yyyy' }), result(3, 'changed', { code: 'a|b', after: 'ab' }), result(4, 'lost', { code: 'x', after: null, again: null })]);
    expect(page).toContain('# Launch readiness: number-format codes through a round trip');
    expect(page).toContain('4 codes: 1 identical (25.0%), 1 by normalisation, 2 did not survive. Survived: 2 of 4 (50.0%); the bar is 95%.');
    expect(page).toContain('`mm-dd-yy` shows 03-15-23 and `m/d/yyyy` shows 3/15/2023 for 45000.5');
    expect(page).toContain('| 3 | `a\\|b` | `ab` | `c3` | changed |');
    expect(page).toContain('| 4 | `x` | (none) | (none) | lost |');
    expect(page).toContain('| 2 | `mm-dd-yy` | `m/d/yyyy` | `m/d/yyyy` | normalised |');
  });

  it('says none when every code survives identically', () => {
    const page = renderRoundtripPage([result(1, 'identical')]);
    expect(page.match(/None\./g)).toHaveLength(2);
  });
});
