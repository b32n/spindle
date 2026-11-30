import { InMemoryProvider, __resetInMemoryRooms, type CollabIdentity } from '@b32nio/spindle-shared';
import { WorkbookImpl } from './workbook';
import { SheetNames, nextDefaultSheetName } from './sheet-names';
import type { WorkbookData } from './types';

// Sheet names are unique without regard to case (Excel): addSheet repairs a clash with ` (2)`, renameSheet refuses one, a load repairs
// the later sheet of the order, and the "+" button's default name counts every sheet, hidden and very hidden ones too.

const identity = (name: string): CollabIdentity => ({ userId: name, displayName: name, color: '#123456' });

class GatedProvider extends InMemoryProvider {
  private held: Array<['doc' | 'awareness', Uint8Array]> = [];
  private open = true;
  send(channel: 'doc' | 'awareness', payload: Uint8Array): void {
    if (this.open) super.send(channel, payload);
    else this.held.push([channel, payload]);
  }
  gate(): void {
    this.open = false;
  }
  release(): void {
    this.open = true;
    for (const [channel, payload] of this.held.splice(0)) super.send(channel, payload);
  }
}

describe('SheetNames and nextDefaultSheetName', () => {
  it('claims a free name unchanged, then the first free numbered one, in any case', () => {
    const names = new SheetNames(['Sheet1']);
    expect(names.claim('Data')).toBe('Data');
    expect(names.claim('sheet1')).toBe('sheet1 (2)');
    expect(names.claim('SHEET1')).toBe('SHEET1 (3)');
    expect(names.claim('Data')).toBe('Data (2)');
    // a numbered name that is already taken is stepped over
    const stepped = new SheetNames(['A', 'A (2)']);
    expect(stepped.claim('A')).toBe('A (3)');
  });

  it('claims many alike names, each one different', () => {
    const names = new SheetNames();
    const out = new Set<string>();
    for (let i = 0; i < 20000; i++) out.add(names.claim('Same').toLowerCase());
    expect(out.size).toBe(20000);
  });

  it('proposes the first unused SheetN over every name', () => {
    expect(nextDefaultSheetName([])).toBe('Sheet1');
    expect(nextDefaultSheetName(['Sheet1'])).toBe('Sheet2');
    expect(nextDefaultSheetName(['Sheet1', 'Sheet3'])).toBe('Sheet2');
    expect(nextDefaultSheetName(['sheet1', 'SHEET2', 'Data'])).toBe('Sheet3');
    for (const hostile of ['__proto__', 'constructor', 'toString']) expect(nextDefaultSheetName([hostile, 'Sheet1'])).toBe('Sheet2');
  });
});

describe('WorkbookImpl sheet names', () => {
  it('addSheet suffixes a name a hidden, very hidden or differently cased sheet already has', () => {
    const wb = new WorkbookImpl('w', 'W');
    wb.setSheetVisibility(wb.addSheet('Sheet2').id, 'hidden');
    wb.setSheetVisibility(wb.addSheet('Sheet3').id, 'veryHidden');
    expect(wb.addSheet('Sheet2').name).toBe('Sheet2 (2)');
    expect(wb.addSheet('sheet3').name).toBe('sheet3 (2)');
    expect(wb.addSheet('SHEET1').name).toBe('SHEET1 (2)');
    expect(wb.addSheet(nextDefaultSheetName(wb.getSheetNames())).name).toBe('Sheet4');
    const lower = wb.getSheetNames().map((n) => n.toLowerCase());
    expect(new Set(lower).size).toBe(lower.length);
  });

  it('renameSheet refuses a name another sheet has, in any case, and keeps the name', () => {
    const wb = new WorkbookImpl('w', 'W');
    const one = wb.getSheet(undefined).id;
    wb.setSheetVisibility(wb.addSheet('Hidden').id, 'veryHidden');
    expect(() => wb.renameSheet(one, 'hidden')).toThrow('Sheet name already in use: hidden');
    expect(() => wb.renameSheet(one, 'Hidden')).toThrow('already in use');
    expect(wb.getSheet(one).name).toBe('Sheet1');
    // the sheet's own name in another case is a rename, a free name is a rename
    wb.renameSheet(one, 'SHEET1');
    expect(wb.getSheet(one).name).toBe('SHEET1');
    wb.renameSheet(one, 'Free');
    expect(wb.getSheetNames()).toEqual(['Free', 'Hidden']);
  });

  it('a load repairs a name held twice: the later sheet of the order gets the suffix, the same way every time', () => {
    const source = new WorkbookImpl('w', 'W');
    source.addSheet('Other');
    source.addSheet('Third');
    const data = JSON.parse(JSON.stringify(source.getData())) as WorkbookData;
    data.sheets[1].name = 'sheet1';
    data.sheets[2].name = 'SHEET1';
    const names = (): string[] => {
      const wb = new WorkbookImpl('x', 'X');
      wb.setData(JSON.parse(JSON.stringify(data)) as WorkbookData);
      return wb.getSheetNames();
    };
    expect(names()).toEqual(['Sheet1', 'sheet1 (2)', 'SHEET1 (3)']);
    expect(names()).toEqual(names());
  });
});

describe('two peers adding or renaming to the same name at once', () => {
  afterEach(() => __resetInMemoryRooms());

  for (const order of ['B then C', 'C then B'] as const) {
    it(`add: every peer converges on unique names (${order})`, async () => {
      const a = new WorkbookImpl('room', 'WB');
      const ha = await a.attachCollab(new InMemoryProvider(), identity('A'), { roomId: `add-${order}` });
      const pb = new GatedProvider();
      const pc = new GatedProvider();
      const b = new WorkbookImpl('b', 'B');
      const c = new WorkbookImpl('c', 'C');
      const hb = await b.attachCollab(pb, identity('B'), { roomId: `add-${order}` });
      const hc = await c.attachCollab(pc, identity('C'), { roomId: `add-${order}` });
      pb.gate();
      pc.gate();
      b.addSheet('Sheet2');
      c.addSheet('sheet2');
      const [first, second] = order === 'B then C' ? [pb, pc] : [pc, pb];
      first.release();
      second.release();
      const seen = [a, b, c].map((wb) => wb.getSheetNames());
      for (const names of seen) {
        const lower = names.map((n) => n.toLowerCase());
        expect(new Set(lower).size).toBe(names.length);
        expect(names.length).toBe(3);
      }
      expect(seen[1]).toEqual(seen[0]);
      expect(seen[2]).toEqual(seen[0]);
      ha.detach();
      hb.detach();
      hc.detach();
    });

    it(`rename: every peer converges on unique names (${order})`, async () => {
      const a = new WorkbookImpl('room', 'WB');
      const s1 = a.getSheet(undefined).id;
      const s2 = a.addSheet('Two').id;
      const ha = await a.attachCollab(new InMemoryProvider(), identity('A'), { roomId: `rename-${order}` });
      const pb = new GatedProvider();
      const pc = new GatedProvider();
      const b = new WorkbookImpl('b', 'B');
      const c = new WorkbookImpl('c', 'C');
      const hb = await b.attachCollab(pb, identity('B'), { roomId: `rename-${order}` });
      const hc = await c.attachCollab(pc, identity('C'), { roomId: `rename-${order}` });
      pb.gate();
      pc.gate();
      b.renameSheet(s1, 'Same');
      c.renameSheet(s2, 'same');
      const [first, second] = order === 'B then C' ? [pb, pc] : [pc, pb];
      first.release();
      second.release();
      const seen = [a, b, c].map((wb) => wb.getSheetNames());
      for (const names of seen) expect(new Set(names.map((n) => n.toLowerCase())).size).toBe(2);
      expect(seen[1]).toEqual(seen[0]);
      expect(seen[2]).toEqual(seen[0]);
      ha.detach();
      hb.detach();
      hc.detach();
    });
  }
});
