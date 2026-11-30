import { InMemoryProvider, __resetInMemoryRooms, type CollabIdentity } from '@b32nio/spindle-shared';
import { WorkbookImpl } from './workbook';

// A formula that points at a cell nobody has written, or at a sheet that is added later, gets the row and column ids of its target when it
// is entered. They go to the shared document with the formula: a peer that did not receive them read the reference as `=#REF!` and kept
// that text, so the formula was destroyed for every peer that joined later (it reproduced on master without any sheet-name clash).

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

async function join(roomId: string, name: string): Promise<{ wb: WorkbookImpl; provider: GatedProvider }> {
  const wb = new WorkbookImpl(name, name);
  const provider = new GatedProvider();
  await wb.attachCollab(provider, identity(name), { roomId });
  return { wb, provider };
}

const shown = (wb: WorkbookImpl, row = 0, col = 0): string => {
  const cell = wb.getSheet(wb.getSheetIdByName('Sheet1')).getCell(row, col);
  return `${cell?.formula} -> ${JSON.stringify(cell?.value)}`;
};

afterEach(() => __resetInMemoryRooms());

describe('a formula that names a sheet added after it keeps its text on every peer', () => {
  for (const order of ['A first', 'B first'] as const) {
    it(`B types =Later!A1, A adds Later (both offline, released ${order}): A, B and a late joiner C agree`, async () => {
      const a = await join(`later-${order}`, 'A');
      const b = await join(`later-${order}`, 'B');
      a.provider.gate();
      b.provider.gate();
      b.wb.setFormula(b.wb.getSheetIdByName('Sheet1'), 0, 0, '=Later!A1');
      a.wb.addSheet('Later');
      for (const p of order === 'A first' ? [a, b] : [b, a]) p.provider.release();
      const c = await join(`later-${order}`, 'C');
      for (const peer of [a, b, c]) {
        expect(peer.wb.getSheetNames()).toEqual(['Sheet1', 'Later']);
        expect(shown(peer.wb)).toBe('=Later!A1 -> 0');
      }
      // the target gets a value on any peer: the formula follows on every peer
      c.wb.setCellValue(c.wb.getSheetIdByName('Later'), 0, 0, 7);
      for (const peer of [a, b, c]) expect(shown(peer.wb)).toBe('=Later!A1 -> 7');
    });
  }

  it('the reviewer repro with the peers online all the time', async () => {
    const a = await join('later-online', 'A');
    const b = await join('later-online', 'B');
    b.wb.setFormula(b.wb.getSheetIdByName('Sheet1'), 0, 0, '=Later!A1');
    a.wb.addSheet('Later');
    const c = await join('later-online', 'C');
    for (const peer of [a, b, c]) expect(shown(peer.wb)).toBe('=Later!A1 -> 0');
  });
});

describe('a formula that points at a cell nobody has written keeps its text on every peer', () => {
  it.each(['=B9', '=SUM(B9:C12)', '=Sheet2!B9', '=SUM(Sheet2!B9:C12)', '=Sheet2!B:B', '=Sheet2!9:9', '=SUM(Sheet1:Sheet2!B9)'])('%s', async (formula) => {
    const room = `empty-${formula}`;
    const a = await join(room, 'A');
    const b = await join(room, 'B');
    a.wb.addSheet('Sheet2');
    b.wb.setFormula(b.wb.getSheetIdByName('Sheet1'), 0, 0, formula);
    const c = await join(room, 'C');
    const mine = shown(b.wb);
    expect(mine).toContain(formula);
    for (const peer of [a, b, c]) expect(shown(peer.wb)).toBe(mine);
    // a value written in the target is seen through the formula everywhere
    if (formula === '=B9') {
      a.wb.setCellValue(a.wb.getSheetIdByName('Sheet1'), 8, 1, 5);
      for (const peer of [a, b, c]) expect(shown(peer.wb)).toBe('=B9 -> 5');
    }
  });

  it('a formula copied by fill or paste carries the ids of what it points at', async () => {
    const a = await join('fill', 'A');
    const b = await join('fill', 'B');
    a.wb.addSheet('Sheet2');
    b.wb.setFormula(b.wb.getSheetIdByName('Sheet1'), 0, 0, '=Sheet2!A1');
    b.wb.setFormula(b.wb.getSheetIdByName('Sheet1'), 1, 0, '=Sheet2!A2');
    const c = await join('fill', 'C');
    for (const peer of [a, b, c]) {
      expect(shown(peer.wb, 0, 0)).toBe('=Sheet2!A1 -> 0');
      expect(shown(peer.wb, 1, 0)).toBe('=Sheet2!A2 -> 0');
    }
  });
});
