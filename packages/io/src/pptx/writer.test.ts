import { createHash } from 'node:crypto';
import { readFileSync, readdirSync } from 'node:fs';
import path from 'node:path';
import JSZip from 'jszip';
import type { PptxLayout, PptxPlaceholder, PptxSlide, PresentationImportResult } from '@b32nio/spindle-shared/export/pptx';
import { DEFAULT_COLOR_MAP } from './color';
import { importPptx } from './reader';
import { FALLBACK_THEME } from './theme';
import { exportPptx } from './writer';
import { lintPptxPackage } from './writer-lint';

const FIXTURES = path.resolve(__dirname, '../../../../fixtures/pptx');
const fixture = (name: string): Uint8Array => new Uint8Array(readFileSync(path.join(FIXTURES, name)));

/** The (name, DOS time, DOS date) of every central-directory entry, read from the bytes, so a folder entry or a header the zip library added shows. */
function zipEntries(bytes: Uint8Array): Array<{ name: string; time: number; date: number }> {
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  let end = bytes.length - 22;
  while (view.getUint32(end, true) !== 0x06054b50) end--;
  const count = view.getUint16(end + 10, true);
  let at = view.getUint32(end + 16, true);
  const out: Array<{ name: string; time: number; date: number }> = [];
  for (let i = 0; i < count; i++) {
    const nameLength = view.getUint16(at + 28, true);
    out.push({ name: new TextDecoder().decode(bytes.subarray(at + 46, at + 46 + nameLength)), time: view.getUint16(at + 12, true), date: view.getUint16(at + 14, true) });
    at += 46 + nameLength + view.getUint16(at + 30, true) + view.getUint16(at + 32, true);
  }
  return out;
}
const DOS_1980_01_01 = (1 << 5) | 1;

/** Only the clock is faked: the zip library schedules its work with timers and promises, which must keep running. */
const fakeClock = (iso: string): void => {
  jest.useFakeTimers({
    now: new Date(iso),
    doNotFake: ['nextTick', 'setImmediate', 'clearImmediate', 'setTimeout', 'clearTimeout', 'setInterval', 'clearInterval', 'queueMicrotask', 'performance', 'hrtime'],
  });
};

const level = (extra: Record<string, unknown> = {}) => ({ fontSize: 24, ...extra });
const placeholder = (over: Partial<PptxPlaceholder> = {}): PptxPlaceholder => ({
  type: 'title',
  frame: { x: 10, y: 20, w: 300, h: 80 },
  levels: [level(), {}, {}, {}, {}, {}, {}, {}, {}],
  ...over,
});
const layout = (over: Partial<PptxLayout> = {}): PptxLayout => ({
  partName: 'ppt/slideLayouts/slideLayout1.xml',
  name: 'Title',
  masterPart: 'ppt/slideMasters/slideMaster1.xml',
  placeholders: [placeholder()],
  elements: [],
  staticShapes: 0,
  ...over,
});
const slide = (over: Partial<PptxSlide> = {}): PptxSlide => ({ pptxId: '256', partName: 'ppt/slides/slide1.xml', layoutPart: 'ppt/slideLayouts/slideLayout1.xml', ...over });
const deck = (over: Partial<PresentationImportResult> = {}): PresentationImportResult => ({
  slideSize: { w: 1280, h: 720 },
  theme: FALLBACK_THEME,
  colorMap: DEFAULT_COLOR_MAP,
  slides: [slide()],
  layouts: [layout()],
  fonts: { used: [], unavailable: [] },
  opaqueParts: [],
  warnings: [],
  ...over,
});

const read = async (bytes: Uint8Array) => {
  const zip = await JSZip.loadAsync(bytes);
  return { zip, text: (name: string) => zip.file(name)?.async('string') as Promise<string> };
};

describe('exportPptx: the package', () => {
  it('writes a package that passes every lint and that the reader opens again', async () => {
    const { bytes, warnings } = await exportPptx(deck({ slides: [slide(), slide({ pptxId: '300', name: 'Second' })] }));
    expect(warnings).toEqual([]);
    expect(await lintPptxPackage(bytes)).toEqual([]);
    const back = await importPptx(bytes);
    expect(back.slideSize).toEqual({ w: 1280, h: 720 });
    expect(back.slides.map((s) => [s.pptxId, s.name])).toEqual([['256', undefined], ['300', 'Second']]);
    expect(back.layouts[0]).toMatchObject({ name: 'Title', placeholders: [{ type: 'title', frame: { x: 10, y: 20, w: 300, h: 80 } }] });
    expect(back.theme).toEqual(FALLBACK_THEME);
    expect(back.warnings).toEqual([]);
  });

  it('is deterministic: the same deck gives the same bytes, and the entries carry the fixed zip date', async () => {
    const a = (await exportPptx(deck())).bytes;
    const b = (await exportPptx(deck())).bytes;
    expect(Buffer.from(a).equals(Buffer.from(b))).toBe(true);
    const { zip } = await read(a);
    expect(Object.keys(zip.files)[0]).toBe('[Content_Types].xml');
    // the DOS date of the first entry's local header (offset 12): 1980-01-01
    expect(Buffer.from(a).readUInt16LE(12)).toBe(0x21);
  });

  it('has the same bytes across a 2-second clock boundary, and no entry (file or folder) carries a wall-clock date', async () => {
    fakeClock('2022-02-02T02:02:01.900Z');
    try {
      const first = (await exportPptx(deck({ slides: [slide({ notes: { props: {}, paragraphs: [] } })] }))).bytes;
      jest.setSystemTime(new Date('2022-02-02T02:02:04Z'));
      const second = (await exportPptx(deck({ slides: [slide({ notes: { props: {}, paragraphs: [] } })] }))).bytes;
      expect(Buffer.from(first).equals(Buffer.from(second))).toBe(true);
      const entries = zipEntries(first);
      expect(entries.length).toBeGreaterThan(8);
      expect(entries[0].name).toBe('[Content_Types].xml');
      for (const e of entries) {
        expect(e.date).toBe(DOS_1980_01_01);
        expect(e.time).toBe(0);
        expect(e.name.endsWith('/')).toBe(false);
      }
      expect(new Set(entries.map((e) => e.name)).size).toBe(entries.length);
    } finally {
      jest.useRealTimers();
    }
  });

  it('claims no producer it is not: the application is Spindle, and the clock only appears when the host passes one', async () => {
    const plain = await read((await exportPptx(deck())).bytes);
    expect(await plain.text('docProps/app.xml')).toContain('<Application>Spindle</Application>');
    expect(await plain.text('docProps/app.xml')).not.toMatch(/Microsoft|PowerPoint/);
    expect(await plain.text('docProps/core.xml')).not.toContain('dcterms:');
    const meta = await read((await exportPptx(deck(), { metadata: { title: 'A & B', creator: 'Ada <a>', description: 'd', modified: new Date('2026-03-04T05:06:07.890Z') } })).bytes);
    const core = await meta.text('docProps/core.xml');
    expect(core).toContain('<dc:title>A &amp; B</dc:title>');
    expect(core).toContain('<dc:creator>Ada &lt;a&gt;</dc:creator>');
    expect(core).toContain('<dc:description>d</dc:description>');
    expect(core).toContain('<dcterms:created xsi:type="dcterms:W3CDTF">2026-03-04T05:06:07Z</dcterms:created>');
    expect(core).toContain('<dcterms:modified xsi:type="dcterms:W3CDTF">2026-03-04T05:06:07Z</dcterms:modified>');
  });

  it('sets the slide size in EMU, the hidden flag and the slide name, and escapes names', async () => {
    const out = await read((await exportPptx(deck({ slideSize: { w: 960, h: 720 }, slides: [slide({ hidden: true, name: 'A "q" <b> & c\u0001' })] }))).bytes);
    expect(await out.text('ppt/presentation.xml')).toContain('<p:sldSz cx="9144000" cy="6858000"/>');
    const s = await out.text('ppt/slides/slide1.xml');
    expect(s).toContain('show="0"');
    expect(s).toContain('name="A &quot;q&quot; &lt;b&gt; &amp; c"');
    const back = await importPptx((await exportPptx(deck({ slides: [slide({ hidden: true, name: 'x' })] }))).bytes);
    expect(back.slides[0]).toMatchObject({ hidden: true, name: 'x' });
  });

  it('keeps usable slide ids and allocates the rest: no id twice, none below 256, none above the limit', async () => {
    const ids = ['256', '256', 'abc', '10', '2147483648', '400', '0257'];
    const { bytes } = await exportPptx(deck({ slides: ids.map((id) => slide({ pptxId: id })) }));
    const back = await importPptx(bytes);
    // 256 kept; the second 256 -> next free (257 is taken by '0257' which is kept as 257 only if it comes first: it comes later) ...
    const got = back.slides.map((s) => s.pptxId);
    expect(new Set(got).size).toBe(got.length);
    expect(got.every((id) => Number(id) >= 256 && Number(id) <= 2147483647)).toBe(true);
    expect(got[0]).toBe('256');
    expect(got[5]).toBe('400');
    expect(await lintPptxPackage(bytes)).toEqual([]);
  });

  it('writes sections with the final slide ids and leaves out slides the deck does not have', async () => {
    const { bytes } = await exportPptx(
      deck({ slides: [slide({ pptxId: '256' }), slide({ pptxId: '5' }), slide({ pptxId: '300' })], sections: [{ name: 'One & two', slideIds: ['256', '5', '999'] }, { name: 'Three', slideIds: ['300'] }, { name: 'Empty', slideIds: [] }] })
    );
    const back = await importPptx(bytes);
    const final = back.slides.map((s) => s.pptxId);
    expect(back.sections).toEqual([
      { name: 'One & two', slideIds: [final[0], final[1]] },
      { name: 'Three', slideIds: [final[2]] },
      { name: 'Empty', slideIds: [] },
    ]);
  });

  it('writes a blank layout when the deck has none, and gives a slide with an unknown layout the first one', async () => {
    const none = await exportPptx(deck({ layouts: [], slides: [slide({ layoutPart: undefined })] }));
    expect(await lintPptxPackage(none.bytes)).toEqual([]);
    expect((await importPptx(none.bytes)).layouts).toMatchObject([{ name: 'Blank', layoutType: 'blank', placeholders: [] }]);
    const odd = await exportPptx(deck({ layouts: [layout({ partName: 'x/y.xml', name: 'First' }), layout({ partName: 'ppt/slideLayouts/slideLayout1.xml', name: 'Second' })], slides: [slide({ layoutPart: 'nowhere.xml' }), slide({ layoutPart: 'ppt/slideLayouts/slideLayout1.xml' })] }));
    expect(await lintPptxPackage(odd.bytes)).toEqual([]);
    const back = await importPptx(odd.bytes);
    // the layout whose part name is not the usual one is renumbered, the other keeps its own
    expect(back.layouts.map((l) => [l.partName, l.name])).toEqual([['ppt/slideLayouts/slideLayout2.xml', 'First'], ['ppt/slideLayouts/slideLayout1.xml', 'Second']]);
    expect(back.slides.map((s) => s.layoutPart)).toEqual(['ppt/slideLayouts/slideLayout2.xml', 'ppt/slideLayouts/slideLayout1.xml']);
  });

  it('renumbers two layouts that claim the same part name', async () => {
    const { bytes } = await exportPptx(deck({ layouts: [layout({ name: 'A' }), layout({ name: 'B' }), layout({ partName: 'ppt/slideLayouts/slideLayout2.xml', name: 'C' })] }));
    const back = await importPptx(bytes);
    expect(back.layouts.map((l) => l.name)).toEqual(['A', 'B', 'C']);
    expect(new Set(back.layouts.map((l) => l.partName)).size).toBe(3);
    expect(await lintPptxPackage(bytes)).toEqual([]);
  });

  it('keeps the first of two layouts that claim the same part name for the slides that name it', async () => {
    const dup = 'ppt/slideLayouts/slideLayout1.xml';
    const { bytes } = await exportPptx(deck({ layouts: [layout({ name: 'A' }), layout({ name: 'B' })], slides: [slide({ layoutPart: dup })] }));
    const back = await importPptx(bytes);
    expect(back.layouts.map((l) => l.name)).toEqual(['A', 'B']);
    expect(back.slides[0].layoutPart).toBe(back.layouts[0].partName);
  });

  it('keeps the first slide of a repeated source id in the sections', async () => {
    const { bytes } = await exportPptx(deck({ slides: [slide({ name: 'One' }), slide({ name: 'Two', partName: 'ppt/slides/slide2.xml' })], sections: [{ name: 'S', slideIds: ['256'] }] }));
    const back = await importPptx(bytes);
    expect(back.sections).toEqual([{ name: 'S', slideIds: [back.slides[0].pptxId] }]);
    expect(back.slides[1].pptxId).not.toBe(back.slides[0].pptxId);
  });

  it('keeps the colour map and the theme with its east Asian and complex fonts', async () => {
    const colorMap = { ...DEFAULT_COLOR_MAP, bg1: 'dk1' as const, tx1: 'lt1' as const };
    const theme = { ...FALLBACK_THEME, name: 'Mine & "yours"', fonts: { major: 'Georgia', minor: 'Verdana', majorEastAsian: 'MS Mincho', minorEastAsian: 'SimSun', majorComplex: 'Arial', minorComplex: 'Tahoma' } };
    const back = await importPptx((await exportPptx(deck({ colorMap, theme }))).bytes);
    expect(back.colorMap).toEqual(colorMap);
    expect(back.theme).toEqual(theme);
  });
});

describe('exportPptx: layouts', () => {
  it('states a placeholder in full: levels, body properties, anchor, prompt, type, idx and name', async () => {
    const ph: PptxPlaceholder[] = [
      {
        type: 'body',
        idx: 1,
        name: 'Content',
        frame: { x: 1, y: 2, w: 3, h: 4, rot: 10, flipH: true, flipV: true },
        anchor: 'middle',
        bodyProps: { insets: { l: 1, t: 2, r: 3, b: 4 }, anchorCtr: true, vert: 'vert', wrap: 'none', columns: 2, columnSpacing: 12, rot: 5, autofit: { kind: 'shrink', fontScale: 0.625, lnSpcReduction: 0.2 } },
        levels: [
          level({ bold: true, italic: false, color: { kind: 'theme', slot: 'accent1', lumMod: 0.5, lumOff: 0.25, alpha: 0.5 }, font: 'major', align: 'justify', marginLeft: 20, indent: -10, lineHeight: 1.2, spaceBefore: 6, spaceAfter: 3, bullet: { kind: 'char', char: '•' }, bulletColor: { kind: 'rgb', hex: '#FF0000' }, bulletSizePct: 0.8, bulletFont: 'Arial', tabStops: [{ pos: 50, align: 'l' }, { pos: 99, align: 'dec' }] }),
          level({ font: 'minor', align: 'center', lineSpacingPts: 14, spaceBeforePct: 0.2, spaceAfterPct: 0.1, bullet: { kind: 'auto', scheme: 'arabicPeriod', startAt: 3 } }),
          level({ font: 'Calibri', align: 'right', bullet: { kind: 'none' } }),
          { align: 'left' },
          {}, {}, {}, {}, {},
        ],
        prompt: 'Click & edit\n\nsecond <line>',
      },
      { type: 'obj', levels: [] },
      { type: 'sldNum', idx: 12, levels: [{}, {}, {}, {}, {}, {}, {}, {}, {}], bodyProps: { autofit: { kind: 'none' } } },
      { type: 'dt', levels: [], bodyProps: { autofit: { kind: 'resize' } } },
      { type: 'ftr', levels: [], bodyProps: { autofit: { kind: 'shrink' } }, anchor: 'bottom' },
      { type: 'pic', levels: [], bodyProps: { anchor: 'top' } },
    ];
    const { bytes } = await exportPptx(deck({ layouts: [layout({ placeholders: ph })] }));
    expect(await lintPptxPackage(bytes)).toEqual([]);
    const back = (await importPptx(bytes)).layouts[0].placeholders;
    // a placeholder's own anchor reads back as a body property too
    expect(back[0]).toEqual({ ...ph[0], bodyProps: { ...ph[0].bodyProps, anchor: 'middle' } });
    // the unnamed ones get a name; the rest is as stated
    expect(back[1]).toMatchObject({ type: 'obj' });
    expect(back[1].levels).toEqual(Array.from({ length: 9 }, () => ({})));
    expect(back[2]).toMatchObject({ type: 'sldNum', idx: 12, bodyProps: { autofit: { kind: 'none' } } });
    expect(back[3].bodyProps).toEqual({ autofit: { kind: 'resize' } });
    expect(back[4]).toMatchObject({ anchor: 'bottom', bodyProps: { autofit: { kind: 'shrink' }, anchor: 'bottom' } });
    expect(back[5]).toMatchObject({ type: 'pic', anchor: 'top' });
  });

  it('keeps the layout type, the hidden master shapes and a solid background, and drops a layout type the schema does not know', async () => {
    const { bytes } = await exportPptx(
      deck({ layouts: [layout({ layoutType: 'titleOnly', hideMasterShapes: true, background: { kind: 'theme', slot: 'accent2', lumMod: 0.6 }, masterName: 'M & N' }), layout({ partName: 'ppt/slideLayouts/slideLayout2.xml', layoutType: 'bogus' })] })
    );
    const back = (await importPptx(bytes)).layouts;
    expect(back[0]).toMatchObject({ layoutType: 'titleOnly', hideMasterShapes: true, background: { kind: 'theme', slot: 'accent2', lumMod: 0.6 }, masterName: 'M & N' });
    expect(back[1].layoutType).toBeUndefined();
    expect(back[1].background).toBeUndefined();
    expect(back[1].masterName).toBe('M & N');
  });

  it('puts the five standard placeholders on the master, scaled to the slide', async () => {
    const out = await read((await exportPptx(deck({ slideSize: { w: 960, h: 720 } }))).bytes);
    const master = await out.text('ppt/slideMasters/slideMaster1.xml');
    expect(master.match(/<p:ph /g)).toHaveLength(5);
    expect(master).toContain('<p:sldLayoutId id="2147483649" r:id="rId1"/>');
    expect(master).toContain('<p:clrMap bg1="lt1" tx1="dk1"');
  });
});

describe('exportPptx: what is not exported yet', () => {
  const shape = { kind: 'shape' as const, pptxId: '2', name: 's' };
  it('says so for every kind the writer leaves out, so a deck is never reported clean when it was emptied', async () => {
    const slides = [
      slide({
        elements: [
          shape,
          { kind: 'group', pptxId: '6', name: 'g', children: [shape, { kind: 'group', pptxId: '8', name: 'g2', children: [{ kind: 'opaque', opaqueKind: 'ink', pptxId: '9', name: 'i', parts: [] }] }] },
          { kind: 'opaque', opaqueKind: 'chart', pptxId: '7', name: 'o', parts: [] },
        ],
        background: { kind: 'picture' },
        notes: { props: {}, paragraphs: [] },
        threads: [{ id: '1', format: 'legacy', anchor: { kind: 'slide' }, comments: [] }, { id: '2', format: 'modern', anchor: { kind: 'slide' }, comments: [] }],
        opaque: { transition: '<p:transition/>', timing: '<p:timing/>' },
      }),
      slide({ pptxId: '257', error: 'the part is damaged' }),
    ];
    const { warnings } = await exportPptx(deck({ slides, layouts: [layout({ elements: [shape] })] }));
    expect(warnings).toEqual([
      '1 slide could not be read at import and is written empty.',
      'Changed on export: modern comments written as legacy comments on the slide (status and the shape a comment was anchored to are not kept) (1).',
      'Changed on export: charts, diagrams, objects, media and ink left out because the parts they are made of are missing (2).',
      'Changed on export: picture fills left out (no embedded image PowerPoint can show, or an outline, which has no picture fill) (1).',
    ]);
    const two = await exportPptx(deck({ slides: [slide({ error: 'e' }), slide({ pptxId: '257', error: 'e' })], layouts: [layout({ elements: [shape, shape] })] }));
    expect(two.warnings).toEqual(['2 slides could not be read at import and are written empty.']);
  });
});

describe('exportPptx: several masters', () => {
  const two = () =>
    deck({
      slides: [slide(), slide({ pptxId: '257', partName: 'ppt/slides/slide2.xml', layoutPart: 'ppt/slideLayouts/slideLayout2.xml' })],
      layouts: [
        layout({ masterName: 'First master', placeholders: [placeholder({ prompt: 'one' })] }),
        layout({ partName: 'ppt/slideLayouts/slideLayout2.xml', name: 'Second', masterPart: 'ppt/slideMasters/slideMaster2.xml', masterName: 'Second master' }),
        layout({ partName: 'ppt/slideLayouts/slideLayout3.xml', name: 'Third', masterPart: 'ppt/slideMasters/slideMaster2.xml', masterName: 'Second master' }),
      ],
    });

  it('writes every master with its own layouts, theme, name and ids, and the reader gets the same masters back', async () => {
    const { bytes, warnings } = await exportPptx(two());
    expect(warnings).toEqual([]);
    expect(await lintPptxPackage(bytes)).toEqual([]);
    const { zip, text } = await read(bytes);
    expect(Object.keys(zip.files).filter((n) => /^ppt\/(slideMasters|theme)\/[^/]+$/.test(n))).toEqual(['ppt/theme/theme1.xml', 'ppt/slideMasters/slideMaster1.xml', 'ppt/theme/theme2.xml', 'ppt/slideMasters/slideMaster2.xml']);
    expect(await text('ppt/slideMasters/slideMaster2.xml')).toContain('<p:cSld name="Second master">');
    const ids = [...(await text('ppt/presentation.xml')).matchAll(/<p:sldMasterId id="(\d+)"/g)].map((m) => m[1]);
    expect(ids).toEqual(['2147483648', '2147483650']);
    expect([...(await text('ppt/slideMasters/slideMaster1.xml')).matchAll(/<p:sldLayoutId id="(\d+)"/g)].map((m) => m[1])).toEqual(['2147483649']);
    expect([...(await text('ppt/slideMasters/slideMaster2.xml')).matchAll(/<p:sldLayoutId id="(\d+)"/g)].map((m) => m[1])).toEqual(['2147483651', '2147483652']);
    expect(await text('ppt/slideLayouts/_rels/slideLayout3.xml.rels')).toContain('../slideMasters/slideMaster2.xml');
    const back = await importPptx(bytes);
    expect(back.layouts.map((l) => [l.name, l.masterPart, l.masterName])).toEqual([
      ['Title', 'ppt/slideMasters/slideMaster1.xml', 'First master'],
      ['Second', 'ppt/slideMasters/slideMaster2.xml', 'Second master'],
      ['Third', 'ppt/slideMasters/slideMaster2.xml', 'Second master'],
    ]);
    expect(back.slides.map((s) => s.layoutPart)).toEqual(['ppt/slideLayouts/slideLayout1.xml', 'ppt/slideLayouts/slideLayout2.xml']);
  });

  it('keeps the master part names that are usual and unique, and numbers the others, and puts the notes theme after the masters', async () => {
    const odd = deck({
      slides: [slide({ notes: { props: {}, paragraphs: [] } })],
      layouts: [
        layout({ masterPart: 'ppt/slideMasters/slideMaster7.xml' }),
        layout({ partName: 'ppt/slideLayouts/slideLayout2.xml', masterPart: 'weird/master.xml' }),
        layout({ partName: 'ppt/slideLayouts/slideLayout3.xml', masterPart: '' }),
      ],
    });
    const { bytes, warnings } = await exportPptx(odd);
    expect(warnings).toEqual([]);
    expect(await lintPptxPackage(bytes)).toEqual([]);
    const { zip } = await read(bytes);
    expect(Object.keys(zip.files).filter((n) => /^ppt\/slideMasters\/[^/]+\.xml$/.test(n))).toEqual(['ppt/slideMasters/slideMaster7.xml', 'ppt/slideMasters/slideMaster1.xml', 'ppt/slideMasters/slideMaster2.xml']);
    expect(zip.file('ppt/theme/theme4.xml')).not.toBeNull();
  });
});

describe('exportPptx over the corpus', () => {
  const decks = readdirSync(FIXTURES).filter((f) => /^(?!edge-(?:encrypted|legacy|no-presentation|truncated)).*\.(pptx|pptm)$/.test(f));

  it.each(decks)('%s: the written package passes every lint and reads back with the same slides, layout names and theme', async (name) => {
    const first = await importPptx(fixture(name));
    const { bytes } = await exportPptx(first);
    expect(await lintPptxPackage(bytes)).toEqual([]);
    const second = await importPptx(bytes);
    expect(second.slides).toHaveLength(first.slides.length);
    expect(second.slides.map((s) => [s.hidden, s.name])).toEqual(first.slides.map((s) => [s.hidden, s.name]));
    expect(second.slideSize).toEqual(first.slideSize);
    expect(second.theme).toEqual(first.theme);
    expect(second.colorMap).toEqual(first.colorMap);
    expect(second.sections).toEqual(first.sections?.map((s) => ({ ...s, slideIds: s.slideIds.map((id) => second.slides[first.slides.findIndex((x) => x.pptxId === id)].pptxId) })));
    // every layout comes back with the same placeholders
    expect(second.layouts.map((l) => l.placeholders.map((p) => ({ ...p, name: p.name })))).toEqual(first.layouts.map((l) => l.placeholders));
  });

  it.each(decks)('%s: every opaque part is in the written package byte for byte, its elements and slide fragments read back equal, and nothing is reported as not written', async (name) => {
    const first = await importPptx(fixture(name));
    const { bytes, warnings } = await exportPptx(first);
    const zip = await JSZip.loadAsync(bytes);
    const second = await importPptx(bytes);
    const sha = (b: Uint8Array) => createHash('sha256').update(b).digest('hex');
    const written = new Set<string>();
    for (const n of Object.keys(zip.files)) if (!zip.files[n].dir) written.add(sha(await zip.files[n].async('uint8array')));
    for (const part of first.opaqueParts) expect(written.has(part.hash)).toBe(true);
    expect(second.opaqueParts.map((p) => p.hash).sort()).toEqual(first.opaqueParts.map((p) => p.hash).sort());
    const opaque = (r: typeof first) => r.slides.map((sl) => [sl.opaque, JSON.stringify((sl.elements ?? []).filter((e) => e.kind === 'opaque'))]);
    expect(opaque(second)).toEqual(opaque(first));
    expect(warnings.filter((w) => /opaque|charts, diagrams|animation|transition|linked from outside|ActiveX/.test(w))).toEqual([]);
  });
});
