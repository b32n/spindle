import fs from 'node:fs';
import path from 'node:path';
import * as Y from 'yjs';
import JSZip from 'jszip';
import { InMemoryProvider, __resetInMemoryRooms, type CollabIdentity } from '@b32nio/spindle-shared';
import { exportToXlsx, importFromXlsx } from '../export/xlsx';
import { KEPT_ANCHOR_ID } from '../kept-resolve';
import type { SheetObject } from '../objects';
import type { SheetImpl } from '../sheet';
import { WorkbookImpl } from '../workbook';
import { OBJECT_KEY_PREFIX, getSheetYTypes, getWorkbookYTypes } from './y-schema';
import { converge } from '../test-support/wait-for';

// A span a peer points at the anchor of an object the reader did not model (over the room's cap, or the `Fallback` of a markup compatibility block): the export writes an object's corners only
// over the spans the reader recorded for that object when the file was read, so such an anchor is byte for byte what the file had, whatever the peer's value says (S16 review 6).

const identity = (name: string): CollabIdentity => ({ userId: name, displayName: name, color: '#123456' });
const FIXTURES = path.resolve(__dirname, '../../../../fixtures/xlsx');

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

const MC = 'xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"';
const shape = (id: number, name: string, row: number): string =>
  `<xdr:twoCellAnchor><xdr:from><xdr:col>11</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>${row}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:to><xdr:col>13</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>${row + 2}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to><xdr:sp macro="" textlink=""><xdr:nvSpPr><xdr:cNvPr id="${id}" name="${name}"/><xdr:cNvSpPr/></xdr:nvSpPr><xdr:spPr/></xdr:sp><xdr:clientData/></xdr:twoCellAnchor>`;

/** grid-objects.xlsx with a block of markup compatibility added to its drawing: an anchor in the `Choice` (the ninth, over the cap of eight objects a test reads) and one in the `Fallback` (never read). */
async function withNeighbours(): Promise<{ bytes: Uint8Array; text: string }> {
  const zip = await JSZip.loadAsync(fs.readFileSync(path.join(FIXTURES, 'grid-objects.xlsx')));
  const text = (await (zip.file('xl/drawings/drawing1.xml') as JSZip.JSZipObject).async('string')).replace(
    '</xdr:wsDr>',
    `<mc:AlternateContent ${MC}><mc:Choice Requires="x">${shape(40, 'Choice shape', 23)}</mc:Choice><mc:Fallback>${shape(41, 'Fallback shape', 26)}</mc:Fallback></mc:AlternateContent></xdr:wsDr>`
  );
  zip.file('xl/drawings/drawing1.xml', text);
  return { bytes: await zip.generateAsync({ type: 'uint8array' }), text };
}

const sheetOf = (wb: WorkbookImpl): SheetImpl => wb.getSheet() as SheetImpl;
async function opened(bytes: Uint8Array): Promise<WorkbookImpl> {
  const wb = new WorkbookImpl('room', 'WB');
  await importFromXlsx(bytes, wb, { limits: { maxObjects: 8 } });
  return wb;
}
const edit = (wb: WorkbookImpl, run: (sheet: SheetImpl) => void): void => {
  wb.recordHistory();
  run(sheetOf(wb));
};

interface Piece {
  name: string;
  start: number;
  end: number;
  tag: string;
  from: { start: number; end: number; tag: string };
  to?: { start: number; end: number; tag: string };
}
/** Every anchor element of a drawing's text, the unread ones too: where it is, and where its corners are. */
function anchorsOf(text: string): Piece[] {
  return [...text.matchAll(/<(xdr:(?:one|two)CellAnchor|xdr:absoluteAnchor)\b[^>]*>.*?<\/\1>/g)].map((m) => {
    const start = m.index as number;
    const corner = (tag: 'from' | 'to'): Piece['from'] | undefined => {
      const at = m[0].indexOf(`<xdr:${tag}>`);
      return at < 0 ? undefined : { start: start + at, end: start + m[0].indexOf(`</xdr:${tag}>`) + `</xdr:${tag}>`.length, tag: `xdr:${tag}` };
    };
    return { name: /<xdr:cNvPr [^>]*name="([^"]*)"/.exec(m[0])![1], start, end: start + m[0].length, tag: m[1], from: corner('from') as Piece['from'], to: corner('to') };
  });
}
/** The drawing with the contents of every corner removed: what must never change, whatever moved. */
const skeleton = (text: string): string => text.replace(/<xdr:(from|to)>.*?<\/xdr:\1>/g, '<$1/>');

const exported = async (wb: WorkbookImpl): Promise<{ text: string; told: string[]; zip: JSZip }> => {
  const told: string[] = [];
  const zip = await JSZip.loadAsync(await exportToXlsx(wb, { onWarning: (m) => told.push(m) }));
  return { text: await (zip.file('xl/drawings/drawing1.xml') as JSZip.JSZipObject).async('string'), told: told.filter((m) => m.startsWith(KEPT_ANCHOR_ID) && !/part xl\/charts/.test(m)), zip };
};
const slice = (text: string, p: Piece): string => text.slice(p.start, p.end);
/** The text of an anchor element of the export, found by its name. */
const elementOf = (text: string, name: string): string => {
  const p = anchorsOf(text).find((a) => a.name === name) as Piece;
  return slice(text, p);
};

afterEach(() => __resetInMemoryRooms());

describe('an object whose spans a peer pointed at an anchor the reader did not model', () => {
  it('reads eight objects and leaves the anchors of the Choice (over the cap) and of the Fallback where they are', async () => {
    const { bytes, text } = await withNeighbours();
    const wb = await opened(bytes);
    expect(sheetOf(wb).getObjects().map((o) => o.name)).toEqual(['Red square', 'Cropped photo', 'Hostile SVG', 'Metafile', 'Corner GIF', 'Sales chart', 'Callout', 'Note box']);
    expect(anchorsOf(text).map((a) => a.name).slice(-2)).toEqual(['Choice shape', 'Fallback shape']);
  });

  it.each([
    ['Choice shape (over the cap)', 'A then B', 'Choice shape', [0, 1]],
    ['Choice shape (over the cap)', 'B then A', 'Choice shape', [1, 0]],
    ['Fallback shape (an anchor that is never read)', 'A then B', 'Fallback shape', [0, 1]],
    ['Fallback shape (an anchor that is never read)', 'B then A', 'Fallback shape', [1, 0]],
  ] as Array<[string, string, string, number[]]>)('a peer\'s anchor span for the Note box (the last one read, next to them) that covers its own anchor and the %s, with the neighbour\'s from corner, while another peer inserts rows, released %s: the neighbour is byte for byte what the file had, on every peer and on one that joins late', async (_label, _order, neighbour, release) => {
    const { bytes, text } = await withNeighbours();
    const pieces = anchorsOf(text);
    const chart = pieces.find((a) => a.name === 'Note box') as Piece;
    const next = pieces.find((a) => a.name === neighbour) as Piece;
    const room = `o-neigh-${neighbour}-${release.join('')}`;
    const gates = [new GatedProvider(), new GatedProvider()];
    const a = await opened(bytes);
    const ha = await a.attachCollab(gates[0], identity('A'), { roomId: room });
    const b = new WorkbookImpl('b', 'B');
    const hb = await b.attachCollab(gates[1], identity('B'), { roomId: room });
    await converge('b holds the objects of a', [a, b], (w) => sheetOf(w).getObjects().map((o) => o.name));
    const target = sheetOf(a).getObjects().find((o) => o.name === 'Note box') as SheetObject;
    const metaB = getSheetYTypes(getWorkbookYTypes(hb.ydoc).sheets.get(sheetOf(b).id) as Y.Map<unknown>).meta;
    gates.forEach((g) => g.gate());
    // (every field of the peer's value is well formed: an anchor span from the Note box's to the end of the neighbour, and the neighbour's own from element)
    hb.ydoc.transact(() => metaB.set(`${OBJECT_KEY_PREFIX}${target.id}`, { ...target, spans: { ...target.spans, anchor: { start: chart.start, end: next.end, tag: chart.tag }, from: next.from } }));
    edit(a, (s) => s.insertRows(0, 3));
    release.forEach((i) => gates[i].release());
    await converge('a and b hold the same exported drawing', [a, b], async (w) => (await exported(w)).text);
    const late = new WorkbookImpl('c', 'C');
    const hc = await late.attachCollab(new InMemoryProvider(), identity('C'), { roomId: room });
    await converge('the late joiner exports the same drawing', [a, late], async (w) => (await exported(w)).text);
    const [fromA, fromB, fromC] = [await exported(a), await exported(b), await exported(late)];
    for (const out of [fromA, fromB, fromC]) {
      expect(out.text).toBe(fromA.text);
      expect(out.told).toEqual(fromA.told);
      // (the neighbour and the Note box are as the file had them, character for character; nothing of the text but corners differs; the others moved)
      expect(elementOf(out.text, neighbour)).toBe(slice(text, next));
      expect(elementOf(out.text, 'Note box')).toBe(slice(text, chart));
      expect(skeleton(out.text)).toBe(skeleton(text));
      expect(elementOf(out.text, 'Red square')).not.toBe(slice(text, pieces.find((p) => p.name === 'Red square') as Piece));
    }
    expect(fromA.told.some((m) => m.includes('text box "Note box"'))).toBe(true);
    [ha, hb, hc].forEach((h) => h.detach());
  });
});

describe('forged spans, whatever they are, write nothing over an anchor that is not the object’s own', () => {
  it('holds over a seeded stream of forged span sets: every anchor of the file that no moved object owns is byte for byte as it was, and only corners ever change', async () => {
    const { bytes, text } = await withNeighbours();
    const pieces = anchorsOf(text);
    const modelled = new Set(['Red square', 'Cropped photo', 'Hostile SVG', 'Metafile', 'Corner GIF', 'Sales chart', 'Callout', 'Note box']);
    let seed = 0x16f;
    const next = (m: number): number => {
      seed = (Math.imul(seed, 1664525) + 1013904223) >>> 0;
      return seed % m;
    };
    const pick = <T,>(list: readonly T[]): T => list[next(list.length)];
    const anchorSpans = pieces.map((p) => ({ start: p.start, end: p.end, tag: p.tag }));
    const corners = pieces.flatMap((p) => [...(p.from ? [p.from] : []), ...(p.to ? [p.to] : [])]);
    let moved = 0;
    let forgedCount = 0;
    for (let k = 0; k < 120; k++) {
      const wb = await opened(bytes);
      const sheet = sheetOf(wb);
      const forged = new Set<string>();
      const objects = sheet.getObjects().map((o): SheetObject => {
        if (next(3) !== 0) return o;
        const own = pieces.find((p) => p.name === o.name) as Piece;
        const spans: SheetObject['spans'] = {};
        const mode = next(3);
        if (mode === 0) {
          // anywhere in the text: an anchor, and corners of any anchor
          spans.anchor = pick(anchorSpans);
          const [f, t] = [pick(corners.filter((c) => c.tag === 'xdr:from')), pick(corners.filter((c) => c.tag === 'xdr:to'))];
          if (o.spans.from) spans.from = next(2) === 0 ? f : o.spans.from;
          if (o.spans.to) spans.to = next(2) === 0 ? t : o.spans.to;
        } else if (mode === 1) {
          // from the start of its own anchor to the end of a later one (the unread ones included), with a corner that lies in the window
          const reach = pick(pieces.filter((p) => p.start >= own.start));
          spans.anchor = { start: own.start, end: Math.max(own.end, reach.end), tag: own.tag };
          const inside = pieces.filter((p) => p.start >= own.start && p.end <= (spans.anchor as { end: number }).end);
          if (o.spans.from) spans.from = pick(inside.map((p) => p.from).filter((c) => c !== undefined));
          if (o.spans.to) spans.to = pick(inside.flatMap((p) => (p.to ? [p.to] : [])));
        } else {
          // the very spans of another anchor, the unread ones included
          const other = pick(pieces);
          spans.anchor = { start: other.start, end: other.end, tag: other.tag };
          if (o.spans.from) spans.from = other.from;
          if (o.spans.to) spans.to = other.to ?? o.spans.to;
        }
        // (a value that is the object's own is not a forgery)
        if (JSON.stringify(spans) === JSON.stringify(o.spans)) return o;
        forged.add(o.name as string);
        return { ...o, spans };
      });
      sheet.setObjects(objects);
      forgedCount += forged.size;
      edit(wb, (s) => s.insertRows(0, 1 + next(3)));
      const out = await exported(wb);
      const after = anchorsOf(out.text);
      expect(after.map((p) => p.name)).toEqual(pieces.map((p) => p.name));
      expect(skeleton(out.text)).toBe(skeleton(text));
      for (const p of pieces) {
        const own = modelled.has(p.name) && !forged.has(p.name);
        const now = elementOf(out.text, p.name);
        if (!own) expect({ name: p.name, forged: [...forged], text: now === slice(text, p) }).toEqual({ name: p.name, forged: [...forged], text: true });
        else if (now !== slice(text, p)) moved++;
      }
    }
    // (the stream forges objects and moves the others, so the invariant is asked about something)
    expect(forgedCount).toBeGreaterThan(50);
    expect(moved).toBeGreaterThan(100);
  });
});

describe('the record of what the reader found', () => {
  it('is kept with the graph of the parts, by the hash of the drawing: one that is gone, or is for another part, leaves every object where the file had it, and tells each', async () => {
    const { bytes, text } = await withNeighbours();
    const wb = await opened(bytes);
    const record = wb.opaque?.drawingSpans ?? [];
    expect(record.map((r) => [r.name, r.objects.length])).toEqual([['xl/drawings/drawing1.xml', 8]]);
    expect(record[0].hash).toBe(wb.opaque?.parts.find((p) => p.name === 'xl/drawings/drawing1.xml')?.hash);
    edit(wb, (s) => s.insertRows(0, 2));
    const moved = await exported(wb);
    expect(skeleton(moved.text)).toBe(skeleton(text));
    expect(moved.text).not.toBe(text);
    for (const records of [[], [{ ...record[0], hash: 'f'.repeat(64) }], [{ ...record[0], sheet: 'elsewhere' }]]) {
      wb.setDrawingSpans(records);
      const out = await exported(wb);
      // (nothing is written: the drawing is as the file had it, and the objects that would have moved are told)
      expect(out.text).toBe(text);
      expect(out.told.filter((m) => /stays|stay where/.test(m) || /kept/.test(m)).length).toBeGreaterThan(0);
    }
    wb.setDrawingSpans(record);
    expect((await exported(wb)).text).toBe(moved.text);
  });

  it('is nothing to set on a workbook that keeps no parts, and it is the same for the room after it is written and read back', async () => {
    const bare = new WorkbookImpl('bare', 'Bare');
    bare.setDrawingSpans([{ sheet: 's', name: 'd', hash: 'a'.repeat(64), objects: [{ id: 'o00001', spans: {} }] }]);
    expect(bare.opaque).toBeUndefined();
    const { bytes } = await withNeighbours();
    const wb = await opened(bytes);
    const again = new WorkbookImpl('again', 'Again');
    again.setData(wb.getData());
    expect(again.opaque?.drawingSpans).toEqual(wb.opaque?.drawingSpans);
    expect(again.opaque?.drawingSpans).toHaveLength(1);
  });
});
