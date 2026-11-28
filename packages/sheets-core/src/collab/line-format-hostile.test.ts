import { InMemoryProvider, __resetInMemoryRooms, type CollabIdentity } from '@b32nio/spindle-shared';
import { WorkbookImpl } from '../workbook';
import { MAX_LINE_ID_LENGTH, isLineId, sanitizeLineFormat } from '../line-format';
import { getSheetYTypes, getWorkbookYTypes, readLineFormats, syncLineFormats } from './y-schema';
import * as Y from 'yjs';

const identity = (name: string): CollabIdentity => ({ userId: name, displayName: name, color: '#123456' });

const hostile: Array<[string, unknown]> = [
  ['extra keys', { styleId: 'zz', hyperlink: { url: 'javascript:alert(1)' }, formula: '=1+1', value: 'pwn' }],
  ['__proto__ own key', JSON.parse('{"styleId":"zz","__proto__":{"formula":"=2"}}')],
  ['non-string values', { styleId: 5, formatId: { a: 1 } }],
  ['huge strings', { styleId: 'x'.repeat(100_000), formatId: 'y'.repeat(MAX_LINE_ID_LENGTH + 1) }],
  ['an array', ['zz', 'ff']],
  ['a string', 'zz'],
  ['null', null],
  ['empty strings', { styleId: '', formatId: '' }],
];

describe('column and row formats from a peer or a file carry nothing but a style id and a format id', () => {
  afterEach(() => __resetInMemoryRooms());

  it('sanitizeLineFormat keeps only bounded string styleId and formatId', () => {
    expect(sanitizeLineFormat({ styleId: 'zz', hyperlink: { url: 'x' }, formula: '=1' })).toEqual({ styleId: 'zz' });
    expect(Object.keys(sanitizeLineFormat({ styleId: 'a', formatId: 'b', extra: 1 })!)).toEqual(['styleId', 'formatId']);
    expect(sanitizeLineFormat({ formatId: 'b' })).toEqual({ formatId: 'b' });
    expect(sanitizeLineFormat({ styleId: 'x'.repeat(MAX_LINE_ID_LENGTH) })).toEqual({ styleId: 'x'.repeat(MAX_LINE_ID_LENGTH) });
    for (const [, v] of hostile.slice(3)) expect(sanitizeLineFormat(v)).toBeUndefined();
    expect(sanitizeLineFormat({ styleId: 'ok', formatId: 'y'.repeat(MAX_LINE_ID_LENGTH + 1) })).toEqual({ styleId: 'ok' });
    expect(sanitizeLineFormat(undefined)).toBeUndefined();
  });

  it('isLineId accepts bounded strings other than the keys that poison an object', () => {
    expect(isLineId('ABC123')).toBe(true);
    for (const bad of ['', '__proto__', 'constructor', 'prototype', 'x'.repeat(MAX_LINE_ID_LENGTH + 1), 5, null, undefined]) expect(isLineId(bad)).toBe(false);
  });

  it('readLineFormats drops hostile payloads and keys, and strips extra fields', () => {
    const meta = new Y.Doc().getMap<unknown>('m');
    hostile.forEach(([, v], i) => meta.set(`colFormat:c${i}`, v));
    meta.set(`colFormat:${'k'.repeat(MAX_LINE_ID_LENGTH + 1)}`, { styleId: 's' });
    meta.set('colFormat:constructor', { styleId: 's' });
    meta.set('colFormat:prototype', { styleId: 's' });
    meta.set('rowFormat:r1', { styleId: 'only-row' });
    const cols = readLineFormats(meta, 'col');
    expect(cols.map(([id]) => id).sort()).toEqual(['c0', 'c1']);
    expect(cols.find(([id]) => id === 'c0')![1]).toEqual({ styleId: 'zz' });
    expect(cols.find(([id]) => id === 'c1')![1]).toEqual({ styleId: 'zz' });
    expect(readLineFormats(meta, 'row')).toEqual([['r1', { styleId: 'only-row' }]]);
  });

  it('syncLineFormats writes a clean copy, rewrites a stored one that carries more, and skips what is no format', () => {
    const meta = new Y.Doc().getMap<unknown>('m');
    meta.set('colFormat:c1', { styleId: 's', formula: '=1' });
    syncLineFormats(meta, 'col', new Map<string, never>([['c1', { styleId: 's' } as never], ['c2', { styleId: 5 } as never], ['__proto__', { styleId: 's' } as never]]));
    expect(meta.get('colFormat:c1')).toEqual({ styleId: 's' });
    expect(meta.has('colFormat:c2')).toBe(false);
    expect(meta.has('colFormat:__proto__')).toBe(false);
  });

  it('two documents: a peer that plants hostile formats never gets anything but styleId and formatId into a cell the victim types', async () => {
    const victim = new WorkbookImpl('room', 'WB');
    victim.setCellValue(undefined, 0, 0, 'x');
    victim.setCellValue(undefined, 0, 2, 'col');
    victim.setCellValue(undefined, 4, 0, 'row');
    const hv = await victim.attachCollab(new InMemoryProvider(), identity('V'), { roomId: 'hostile' });
    const peer = new WorkbookImpl('peer', 'P');
    const hp = await peer.attachCollab(new InMemoryProvider(), identity('P'), { roomId: 'hostile' });
    const sheet = victim.getSheet(undefined)!;
    const colId = sheet.ensureColId(2);
    const rowId = sheet.ensureRowId(4);
    const style = victim.getStylePool().getOrCreate({ bold: true });
    const meta = getSheetYTypes(getWorkbookYTypes(hp.ydoc).sheets.get(sheet.id)!).meta;
    // the peer writes straight into the shared map
    hp.ydoc.transact(() => {
      meta.set(`colFormat:${colId}`, { styleId: style, hyperlink: { url: 'javascript:alert(1)' }, formula: '=1+1', value: 'pwn', __proto__: { x: 1 } });
      meta.set(`rowFormat:${rowId}`, { formatId: 'format_x', comment: 'c', styleId: ['a'] });
      meta.set('colFormat:__proto__', { styleId: 'p' });
      meta.set(`colFormat:${'k'.repeat(500)}`, { styleId: 'p' });
    });
    const s = victim.getSheet(undefined)!;
    expect(s.getColFormat(2)).toEqual({ styleId: style });
    expect(s.getRowFormat(4)).toEqual({ formatId: 'format_x' });
    victim.setCellValue(undefined, 9, 2, 'typed');
    const col = victim.getCell(undefined, 9, 2)!;
    expect(Object.keys(col).filter((k) => (col as unknown as Record<string, unknown>)[k] !== undefined).sort()).toEqual(['styleId', 'value']);
    expect(col).toEqual({ value: 'typed', styleId: style });
    victim.setCellValue(undefined, 4, 7, 'typed');
    expect(victim.getCell(undefined, 4, 7)).toEqual({ value: 'typed', formatId: 'format_x' });
    // a format already stored with more fields (from a document saved before) still gives a cell only the two
    s.config.colStyles!.set(colId, { styleId: style, hyperlink: { url: 'javascript:alert(1)' }, formula: '=1+1' } as never);
    victim.setCellValue(undefined, 11, 2, 'again');
    expect(victim.getCell(undefined, 11, 2)).toEqual({ value: 'again', styleId: style });
    hv.detach();
    hp.detach();
  });

  it('setColFormat, setRowFormat and setData store only the two fields and drop hostile entries', () => {
    const wb = new WorkbookImpl('wb', 'WB');
    const sheet = wb.getSheet(undefined)!;
    sheet.setColFormat(1, { styleId: 's', formula: '=1' } as never);
    sheet.setRowFormat(1, { formatId: 'f', hyperlink: {} } as never);
    expect(sheet.getColFormat(1)).toEqual({ styleId: 's' });
    expect(sheet.getRowFormat(1)).toEqual({ formatId: 'f' });
    sheet.setColFormat(2, { styleId: 5 } as never);
    expect(sheet.getColFormat(2)).toBeUndefined();

    const data = wb.getData();
    const sd = data.sheets[0]!;
    sd.config.colStyles = [['AAA', { styleId: 's', formula: '=1' } as never], ['__proto__', { styleId: 's' }], ['BBB', 'str' as never]];
    sd.config.rowStyles = [['RRR', { formatId: 'f', hyperlink: 1 } as never], ['x'.repeat(200), { styleId: 's' }]];
    const copy = new WorkbookImpl('c', 'C');
    copy.setData(data);
    const cs = copy.getSheet(undefined)!;
    expect([...cs.config.colStyles!.values()]).toEqual([{ styleId: 's' }]);
    expect([...cs.config.rowStyles!.values()]).toEqual([{ formatId: 'f' }]);
    expect([...cs.config.colStyles!.keys()]).toContain('AAA');
  });
});
