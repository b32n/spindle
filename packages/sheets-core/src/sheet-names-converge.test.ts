import { InMemoryProvider, __resetInMemoryRooms, type CollabIdentity } from '@b32nio/spindle-shared';
import { WorkbookImpl } from './workbook';
import type { WorkbookData } from './types';

// The names formulas and tabs use are a pure function of the shared state (the typed names and the order): they are recomputed after
// every change, so a rename or a delete that frees a name gives it to the sheet that was suffixed for it on every peer alike, and the
// formulas that referenced the suffixed name follow.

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

interface Peer {
  wb: WorkbookImpl;
  provider: GatedProvider;
  detach: () => void;
}

async function join(roomId: string, name: string, seed?: (wb: WorkbookImpl) => void): Promise<Peer> {
  const wb = new WorkbookImpl(name, name);
  seed?.(wb);
  const provider = new GatedProvider();
  const handle = await wb.attachCollab(provider, identity(name), { roomId });
  return { wb, provider, detach: () => handle.detach() };
}

/** What a peer shows: the names, and for each sheet the text and value of every formula (by effective sheet name). */
function view(wb: WorkbookImpl): { names: string[]; cells: string[] } {
  const names = wb.getSheetNames();
  const cells: string[] = [];
  for (const sheet of wb.getData().sheets) {
    for (const { key, cell } of sheet.cells) {
      const at = wb.getSheet(sheet.id).stableKeyToIndices(key);
      const value = cell.value;
      cells.push(`${sheet.name}!${at?.row},${at?.col}=${cell.formula ?? ''}=>${JSON.stringify(value)}`);
    }
  }
  return { names, cells: cells.sort() };
}

afterEach(() => __resetInMemoryRooms());

describe('a name freed by a rename or a delete goes to the sheet that was suffixed for it, on every peer', () => {
  /** A room with Sheet1, and `Data` and `data` added by two peers offline: all three show `Sheet1|Data|data (2)` (or the other way round). */
  async function room(id: string) {
    const a = await join(id, 'A');
    const b = await join(id, 'B');
    const c = await join(id, 'C');
    b.provider.gate();
    c.provider.gate();
    b.wb.addSheet('Data');
    c.wb.addSheet('data');
    b.provider.release();
    c.provider.release();
    const peers = [a, b, c];
    const names = a.wb.getSheetNames();
    expect(names).toHaveLength(3);
    for (const p of peers) expect(p.wb.getSheetNames()).toEqual(names);
    const [, first, second] = names;
    expect(second.toLowerCase()).toBe(`${first.toLowerCase()} (2)`);
    return { peers, a, first, second };
  }

  it('rename of the first (the reviewer repro): the suffixed sheet takes the plain name on A, B and C, and `=data!A1` finds it everywhere', async () => {
    const { peers, a, first, second } = await room('freed-rename');
    const sheet1 = a.wb.getSheetIdByName('Sheet1') as string;
    const firstId = a.wb.getSheetIdByName(first) as string;
    const secondId = a.wb.getSheetIdByName(second) as string;
    a.wb.setCell(firstId, 0, 0, { value: 1 });
    a.wb.setCell(secondId, 0, 0, { value: 2 });
    a.wb.setFormula(sheet1, 0, 0, `='${second}'!A1`);
    expect(a.wb.getCell(sheet1, 0, 0)?.value).toBe(2);
    a.wb.renameSheet(firstId, 'Foo');
    for (const p of peers) {
      expect(p.wb.getSheetNames()).toEqual(['Sheet1', 'Foo', second.replace(' (2)', '')]);
      const cell = p.wb.getCell(sheet1, 0, 0);
      expect(cell?.formula).toBe(`=${second.replace(' (2)', '')}!A1`);
      expect(cell?.value).toBe(2);
    }
    // the sheet that is now `data` is found by `=data!A1` on every peer, not the one renamed to Foo
    for (const p of peers) {
      p.wb.setFormula(sheet1, 1, 0, '=data!A1');
      expect(p.wb.getCell(sheet1, 1, 0)?.value).toBe(2);
    }
    peers.forEach((p) => p.detach());
  });

  it('delete of the first: the same', async () => {
    const { peers, a, first, second } = await room('freed-delete');
    const sheet1 = a.wb.getSheetIdByName('Sheet1') as string;
    const firstId = a.wb.getSheetIdByName(first) as string;
    const secondId = a.wb.getSheetIdByName(second) as string;
    a.wb.setCell(secondId, 0, 0, { value: 2 });
    a.wb.setFormula(sheet1, 0, 0, `='${second}'!A1`);
    a.wb.deleteSheet(firstId);
    const plain = second.replace(' (2)', '');
    for (const p of peers) {
      expect(p.wb.getSheetNames()).toEqual(['Sheet1', plain]);
      expect(p.wb.getCell(sheet1, 0, 0)?.formula).toBe(`=${plain}!A1`);
      expect(p.wb.getCell(sheet1, 0, 0)?.value).toBe(2);
    }
    peers.forEach((p) => p.detach());
  });

  it('a peer that joins afterwards derives the same names and values', async () => {
    const { peers, a, first } = await room('freed-late');
    a.wb.renameSheet(a.wb.getSheetIdByName(first) as string, 'Foo');
    const late = await join('freed-late', 'D');
    expect(view(late.wb)).toEqual(view(a.wb));
    [...peers, late].forEach((p) => p.detach());
  });
});

describe('a local workbook (undo and redo, a load with a clash)', () => {
  const clash = (): WorkbookImpl => {
    const source = new WorkbookImpl('w', 'W');
    source.addSheet('Data');
    source.addSheet('Third');
    const data = JSON.parse(JSON.stringify(source.getData())) as WorkbookData;
    data.sheets[2].name = 'data';
    const wb = new WorkbookImpl('x', 'X');
    wb.setData(data);
    return wb;
  };

  it('a load keeps the typed names: freeing the first gives the plain name to the suffixed one, also after undo and redo', () => {
    const wb = clash();
    expect(wb.getSheetNames()).toEqual(['Sheet1', 'Data', 'data (2)']);
    const ids = wb.getData().sheets.map((s) => s.id);
    wb.setFormula(ids[0], 0, 0, "='data (2)'!A1");
    wb.renameSheet(ids[1], 'Foo');
    expect(wb.getSheetNames()).toEqual(['Sheet1', 'Foo', 'data']);
    expect(wb.getCell(ids[0], 0, 0)?.formula).toBe('=data!A1');
    wb.deleteSheet(ids[1]);
    expect(wb.getSheetNames()).toEqual(['Sheet1', 'data']);
  });

  it('undo and redo restore the typed names and recompute the shown ones', async () => {
    const wb = clash();
    const ids = wb.getData().sheets.map((s) => s.id);
    wb.recordHistory(); // the state before the rename
    wb.renameSheet(ids[1], 'Foo');
    await Promise.resolve(); // (edits of one tick are one undo step)
    wb.recordHistory(); // the state with the new names
    expect(wb.getSheetNames()).toEqual(['Sheet1', 'Foo', 'data']);
    expect(wb.undo()).toBe(true);
    expect(wb.getSheetNames()).toEqual(['Sheet1', 'Foo', 'data']);
    expect(wb.undo()).toBe(true);
    expect(wb.getSheetNames()).toEqual(['Sheet1', 'Data', 'data (2)']);
    expect(wb.redo()).toBe(true);
    expect(wb.redo()).toBe(true);
    expect(wb.getSheetNames()).toEqual(['Sheet1', 'Foo', 'data']);
  });

  it('a rename is refused when it collides with another sheet\'s shown name, and allowed when it only collides with a typed one that is shown suffixed', () => {
    const wb = clash();
    const ids = wb.getData().sheets.map((s) => s.id);
    expect(() => wb.renameSheet(ids[0], 'DATA (2)')).toThrow('already in use');
    expect(() => wb.renameSheet(ids[0], 'data')).toThrow('already in use');
    // the suffixed sheet is renamed to the name it is shown with: the typed name becomes that one
    wb.renameSheet(ids[2], 'data (2)');
    wb.renameSheet(ids[1], 'Foo');
    expect(wb.getSheetNames()).toEqual(['Sheet1', 'Foo', 'data (2)']);
    // a chain: three sheets with one name
    const chain = new WorkbookImpl('c', 'C');
    const data = JSON.parse(JSON.stringify(chain.getData())) as WorkbookData;
    const copy = (id: string, name: string) => ({ ...data.sheets[0], id, name });
    data.sheets = [copy('a', 'x'), copy('b', 'X'), copy('c', 'x')];
    chain.setData(data);
    expect(chain.getSheetNames()).toEqual(['x', 'X (2)', 'x (3)']);
    chain.setFormula('a', 0, 0, "='x (3)'!A1+'X (2)'!A1");
    chain.renameSheet('a', 'y');
    expect(chain.getSheetNames()).toEqual(['y', 'X', 'x (2)']);
    // references moved once each: the (3) went to (2), the (2) to the plain name
    expect(chain.getCell('a', 0, 0)?.formula).toBe("='x (2)'!A1+X!A1");
  });
});
