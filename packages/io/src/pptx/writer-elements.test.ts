import JSZip from 'jszip';
import { composeGroupChain } from '@b32nio/spindle-shared';
import type { PptxCommentThread, PptxElement, PptxFrame, PptxGroup, PptxLayout, PptxPicture, PptxShape, PptxSlide, PptxTable, PptxTableCell, PptxTextBody, PresentationImportResult } from '@b32nio/spindle-shared/export/pptx';
import { DEFAULT_COLOR_MAP } from './color';
import { importPptx } from './reader';
import { FALLBACK_THEME } from './theme';
import { exportPptx } from './writer';
import { toChildSpace } from './writer-elements';
import { lintPptxPackage } from './writer-lint';

const layout: PptxLayout = { partName: 'ppt/slideLayouts/slideLayout1.xml', name: 'Blank', layoutType: 'blank', masterPart: 'ppt/slideMasters/slideMaster1.xml', placeholders: [], elements: [], staticShapes: 0 };
const slide = (over: Partial<PptxSlide> = {}): PptxSlide => ({ pptxId: '256', partName: 'ppt/slides/slide1.xml', layoutPart: layout.partName, ...over });
const deck = (slides: PptxSlide[]): PresentationImportResult => ({ slideSize: { w: 1280, h: 720 }, theme: FALLBACK_THEME, colorMap: DEFAULT_COLOR_MAP, slides, layouts: [layout], fonts: { used: [], unavailable: [] }, opaqueParts: [], warnings: [] });
const PNG = 'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==';
const JPEG = 'data:image/jpeg;base64,/9j/4AA=';
const rgb = (hex: string) => ({ kind: 'rgb' as const, hex });
const body = (t: string): PptxTextBody => ({ props: {}, paragraphs: [{ level: 0, style: {}, runs: [{ kind: 'text', text: t }] }] });
const shape = (over: Partial<PptxShape> = {}): PptxShape => ({ kind: 'shape', pptxId: '2', name: 'Shape', frame: { x: 10, y: 20, w: 300, h: 100 }, ...over });
const picture = (over: Partial<PptxPicture> = {}): PptxPicture => ({ kind: 'picture', pptxId: '3', name: 'Pic', frame: { x: 5, y: 6, w: 100, h: 50 }, part: 'ppt/media/photo.png', mime: 'image/png', dataUrl: PNG, ...over });

/** Write one slide holding `elements` (and `extra`); returns the zip, the parts' text, the warnings and the model read back. */
async function write(elements: PptxElement[], extra: Partial<PptxSlide> = {}, more: PptxSlide[] = []) {
  const { bytes, warnings } = await exportPptx(deck([slide({ elements, ...extra }), ...more]));
  expect(await lintPptxPackage(bytes)).toEqual([]);
  const zip = await JSZip.loadAsync(bytes);
  const part = async (n: string) => (await zip.file(n)?.async('string')) as string;
  const back = await importPptx(bytes);
  return { zip, part, xml: await part('ppt/slides/slide1.xml'), rels: await part('ppt/slides/_rels/slide1.xml.rels'), warnings, back, els: (back.slides[0].elements ?? []) as PptxElement[] };
}

describe('pictures', () => {
  it('writes the image as a media part and reads back equal: crop, transparency, outline, link, geometry and alternative text', async () => {
    const pic = picture({
      altText: 'a <photo>',
      crop: { l: 10, t: 0, r: 25.5, b: 5 },
      alpha: 0.5,
      geometry: { kind: 'preset', prst: 'ellipse', known: true },
      line: { width: 2, fill: { kind: 'solid', color: rgb('#FF0000') } },
      link: { kind: 'url', href: 'https://example.com/' },
      hidden: true,
    });
    const { zip, xml, rels, els, part } = await write([pic]);
    expect(await zip.file('ppt/media/photo.png')?.async('base64')).toBe(PNG.split(',')[1]);
    expect(await part('[Content_Types].xml')).toContain('<Default Extension="png" ContentType="image/png"/>');
    expect(rels).toContain('Target="../media/photo.png"');
    expect(xml).toContain('<a:srcRect l="10000" r="25500" b="5000"/>');
    expect(xml).toContain('<a:alphaModFix amt="50000"/>');
    expect(els).toEqual([pic]);
  });

  it('shares one media part between pictures with the same image, and names parts it cannot keep', async () => {
    const { zip, els } = await write([
      picture(),
      picture({ pptxId: '4', name: 'Again' }),
      picture({ pptxId: '5', name: 'Other part', part: 'ppt/media/photo.png', dataUrl: JPEG, mime: 'image/jpeg' }),
      picture({ pptxId: '6', name: 'Wrong type', part: 'ppt/media/x.gif', dataUrl: JPEG, mime: 'image/jpeg' }),
      picture({ pptxId: '7', name: 'No part', part: undefined, dataUrl: 'data:image/jpeg;base64,/9j/4AAA' }),
      picture({ pptxId: '8', name: 'Elsewhere', part: 'ppt/other/p.png', dataUrl: PNG.replace('ggg=', 'ggA=') }),
    ]);
    const media = Object.keys(zip.files).filter((n) => /^ppt\/media\/.+\./.test(n));
    expect(media.sort()).toEqual(['ppt/media/image1.jpeg', 'ppt/media/image2.jpeg', 'ppt/media/image1.png', 'ppt/media/photo.png'].sort());
    expect(els.map((e) => (e as PptxPicture).part)).toEqual(['ppt/media/photo.png', 'ppt/media/photo.png', 'ppt/media/image1.jpeg', 'ppt/media/image1.jpeg', 'ppt/media/image2.jpeg', 'ppt/media/image1.png']);
  });

  it('does not let two part names differ only by case', async () => {
    const { zip } = await write([picture({ part: 'ppt/media/Photo.png' }), picture({ pptxId: '4', part: 'ppt/media/photo.png', dataUrl: PNG.replace('ggg=', 'ggA=') })]);
    expect(Object.keys(zip.files).filter((n) => /^ppt\/media\/.+\./.test(n)).sort()).toEqual(['ppt/media/Photo.png', 'ppt/media/image1.png']);
  });

  it('keeps a jpg part name and writes its content type', async () => {
    const { zip, part } = await write([picture({ part: 'ppt/media/photo.JPG', dataUrl: JPEG, mime: 'image/jpeg' })]);
    expect(zip.file('ppt/media/photo.JPG')).not.toBeNull();
    expect(await part('[Content_Types].xml')).toContain('Extension="jpg" ContentType="image/jpeg"');
  });

  it('writes a picture placeholder', async () => {
    const { els, xml } = await write([picture({ placeholder: { type: 'pic', idx: 13 } }), picture({ pptxId: '4', placeholder: { type: 'obj' } })]);
    expect(xml).toContain('<p:ph type="pic" idx="13"/>');
    expect((els[0] as PptxPicture).placeholder).toEqual({ type: 'pic', idx: 13 });
  });

  it('leaves out a picture without an image PowerPoint can show, and says so once per picture', async () => {
    const { els, warnings } = await write([
      picture({ pptxId: '4', dataUrl: undefined, unsupported: 'emf' }),
      picture({ pptxId: '5', dataUrl: 'data:image/svg+xml;base64,PHN2Zy8+', mime: 'image/svg+xml' }),
      picture({ pptxId: '6', dataUrl: 'data:image/png;base64,@@@' }),
      picture({ pptxId: '8', dataUrl: 'data:image/png;base64,AAAAA' }),
      picture({ pptxId: '7', dataUrl: 'not a data url' }),
    ]);
    expect(els).toEqual([]);
    expect(warnings).toEqual(['Changed on export: pictures with no embedded image PowerPoint can show (linked, missing, EMF, WMF, WebP, AVIF or SVG without a PNG) left out (5).']);
  });

  it('writes a picture with no frame, geometry or outline', async () => {
    const { els } = await write([{ kind: 'picture', pptxId: '3', name: '', dataUrl: PNG, mime: 'image/png', part: 'ppt/media/a.png' }]);
    expect(els).toEqual([{ kind: 'picture', pptxId: '3', name: '', part: 'ppt/media/a.png', mime: 'image/png', dataUrl: PNG }]);
  });
});

describe('picture formats and crops', () => {
  it('leaves out WebP and AVIF pictures as dropped, and keeps the four formats every PowerPoint displays', async () => {
    const { els, warnings } = await write([
      picture({ pptxId: '4', dataUrl: 'data:image/webp;base64,UklGRg==', mime: 'image/webp', part: 'ppt/media/a.webp' }),
      picture({ pptxId: '5', dataUrl: 'data:image/avif;base64,AAAA', mime: 'image/avif', part: 'ppt/media/a.avif' }),
      picture({ pptxId: '6', dataUrl: 'data:image/gif;base64,R0lGODlh', mime: 'image/gif', part: 'ppt/media/a.gif' }),
      picture({ pptxId: '7', dataUrl: 'data:image/bmp;base64,Qk0AAA==', mime: 'image/bmp', part: 'ppt/media/a.bmp' }),
    ]);
    expect(els.map((e) => e.pptxId)).toEqual(['6', '7']);
    expect(warnings.some((w) => /picture/i.test(JSON.stringify(w)))).toBe(true);
  });

  it('writes a negative crop (the picture grown outward) as it is', async () => {
    const { xml } = await write([picture({ crop: { l: -5, t: 0, r: 2.5, b: -0.5 } })]);
    expect(xml).toContain('<a:srcRect l="-5000" r="2500" b="-500"/>');
  });
});

describe('tables', () => {
  const CUSTOM = '{00000000-0000-4000-8000-000000000001}';
  const cell = (t: string, over: Partial<PptxTableCell> = {}): PptxTableCell => ({ text: body(t), ...over });
  const table = (over: Partial<PptxTable> = {}): PptxTable => ({
    kind: 'table',
    pptxId: '4',
    name: 'Table',
    altText: 'numbers',
    frame: { x: 10, y: 20, w: 300, h: 80 },
    columns: [100, 200],
    rows: [
      { height: 40, cells: [cell('a', { gridSpan: 2, fill: { kind: 'solid', color: rgb('#112233') }, anchor: 'middle', margins: { l: 4, t: 2, r: 4, b: 2 } }), cell('', { hMerge: true })] },
      { height: 40, cells: [cell('c', { rowSpan: 2, vert: 'vert270', borders: { l: { width: 1, fill: { kind: 'solid', color: rgb('#FF0000') }, dash: 'dash' }, r: null, t: { width: 2 }, b: { width: 3 } } }), cell('d', { anchor: 'bottom' })] },
    ],
    flags: { firstRow: true, bandRow: true },
    styleId: '{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}',
    styleName: 'Medium Style 2 - Accent 1',
    ...over,
  });

  it('writes spans, borders, margins, anchors, fills, flags and the style, and reads back equal', async () => {
    const t = table();
    const { els, xml, part } = await write([t]);
    // a built-in style has no definition in the file, so its name is not read back
    expect(els).toEqual([{ ...t, styleName: undefined }]);
    expect(xml).toContain('gridSpan="2"');
    expect(xml).toContain('<a:lnR><a:noFill/></a:lnR>');
    expect(xml).toContain('<a:tableStyleId>{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}</a:tableStyleId>');
    expect(await part('ppt/tableStyles.xml')).not.toContain('<a:tblStyle ');
  });

  it('registers no definition for a built-in style id (any case) that PowerPoint resolves itself, and keeps one for a custom style', async () => {
    const { part } = await write([table({ styleId: '{5c22544a-7ee6-4342-b048-85bdc9fd1c3a}' }), table({ pptxId: '5', styleId: '{00000000-0000-4000-8000-000000000001}', styleName: 'Mine' })]);
    const styles = await part('ppt/tableStyles.xml');
    expect(styles).not.toContain('5c22544a');
    expect(styles).not.toContain('5C22544A-7EE6-4342-B048-85BDC9FD1C3A}" styleName');
    expect(styles).toContain('<a:tblStyle styleId="{00000000-0000-4000-8000-000000000001}" styleName="Mine"/>');
    const unnamed = await write([table({ styleId: CUSTOM, styleName: undefined })]);
    expect(await unnamed.part('ppt/tableStyles.xml')).toContain(`<a:tblStyle styleId="${CUSTOM}" styleName=""/>`);
  });

  it('writes a table without a frame, a style or flags at the size of its grid, and a style without a name', async () => {
    const t = table({ frame: undefined, flags: undefined, styleId: undefined, styleName: undefined, altText: undefined, hidden: true });
    const { els, xml } = await write([t, table({ pptxId: '5', frame: { x: 0, y: 0, w: 1, h: 1 }, styleId: '{X}', styleName: undefined, flags: undefined }), table({ pptxId: '6', frame: { x: 0, y: 0, w: 1, h: 1 }, styleId: '{X}', styleName: 'Named' })]);
    expect(xml).toContain('<a:ext cx="2857500" cy="762000"/>');
    expect(els[0]).toMatchObject({ frame: { x: 0, y: 0, w: 300, h: 80 }, hidden: true });
  });

  it('keeps the first name of a table style several tables use', async () => {
    const { part } = await write([table({ styleId: CUSTOM, styleName: undefined }), table({ pptxId: '5', styleId: CUSTOM, styleName: 'Named' }), table({ pptxId: '6', styleId: CUSTOM, styleName: 'Later' })]);
    expect(await part('ppt/tableStyles.xml')).toContain('styleName="Named"');
  });

  it('writes a table with no rows', async () => {
    const { els } = await write([table({ columns: [], rows: [] })]);
    expect(els).toHaveLength(1);
  });
});

describe('connectors', () => {
  it('glues the ends to the new ids of the shapes, and leaves an end free when its shape is not on the slide', async () => {
    const a = shape({ pptxId: 'first', name: 'A' });
    const b = shape({ pptxId: 'first', name: 'B (same id)' });
    const c = shape({ pptxId: 'x', name: 'C' });
    const cxn = { kind: 'connector' as const, pptxId: '7', name: 'Elbow', altText: 'link', frame: { x: 1, y: 2, w: 30, h: 40, flipV: true }, geometry: { kind: 'preset' as const, prst: 'bentConnector3', adjustments: { adj1: 50000 }, known: false }, line: { width: 2, tail: { type: 'triangle' } }, start: { id: 'first', idx: 3 }, end: { id: '99', idx: 0 } };
    const { els, xml } = await write([a, b, c, cxn]);
    const written = els.find((e) => e.kind === 'connector');
    expect(written).toEqual({ ...Object.fromEntries(Object.entries(cxn).filter(([k]) => k !== 'end')), start: { id: '2', idx: 3 } });
    expect(xml).toMatch(/<a:stCxn id="2" idx="3"\/>/);
    expect(xml).not.toContain('endCxn');
    const free = (await write([{ kind: 'connector', pptxId: '7', name: 'Free' }])).els;
    expect(free).toEqual([{ kind: 'connector', pptxId: '7', name: 'Free' }]);
  });
});

describe('connectors glued to elements that are not written', () => {
  const cxn = (over: Record<string, unknown> = {}): PptxElement => ({ kind: 'connector', pptxId: '7', name: 'C', start: { id: '9', idx: 1 }, end: { id: '2', idx: 0 }, ...over }) as PptxElement;

  it('leaves the end free for an opaque element and for pictures with no embeddable image, and glues to the written one that shares the id', async () => {
    const opaque: PptxElement = { kind: 'opaque', opaqueKind: 'chart', pptxId: '9', name: 'chart', parts: [] };
    const emf = picture({ pptxId: '10', dataUrl: undefined, unsupported: 'emf' });
    const noUrl = picture({ pptxId: '11', dataUrl: 'data:image/webp;base64,UklGRg==', mime: 'image/webp' });
    const kept = shape({ pptxId: '9', name: 'same id, written' });
    const { xml } = await write([opaque, emf, noUrl, cxn({ start: { id: '9', idx: 1 }, end: { id: '10', idx: 2 } }), cxn({ pptxId: '8', start: { id: '11', idx: 0 }, end: { id: '2', idx: 4 } }), kept, shape({ pptxId: '2', name: 'S' })]);
    expect(xml.match(/<a:stCxn id="(\d+)" idx="1"\/>/)).not.toBeNull();
    expect(xml).not.toMatch(/<a:endCxn id="\d+" idx="2"/);
    expect(xml).not.toMatch(/<a:stCxn id="\d+" idx="0"/);
    expect(xml).toMatch(/<a:endCxn id="\d+" idx="4"\/>/);
    const only = await write([opaque, emf, cxn({ start: { id: '9', idx: 1 }, end: { id: '10', idx: 2 } })]);
    expect(only.xml).not.toContain('Cxn id');
  });
});

describe('groups', () => {
  const group = (over: Partial<PptxGroup> = {}): PptxGroup => ({ kind: 'group', pptxId: '20', name: 'Group', altText: 'g', frame: { x: 100, y: 100, w: 200, h: 100 }, children: [shape({ pptxId: '21', name: 'In', frame: { x: 120, y: 110, w: 50, h: 30 } })], ...over });
  const close = (a: PptxFrame | undefined, b: PptxFrame | undefined) => {
    expect(a).toBeDefined();
    for (const k of ['x', 'y', 'w', 'h', 'rot'] as const) expect(Math.abs((a?.[k] ?? 0) - (b?.[k] ?? 0))).toBeLessThan(0.01);
    expect(!!a?.flipH).toBe(!!b?.flipH);
    expect(!!a?.flipV).toBe(!!b?.flipV);
  };

  it('writes a group with its children in the group space and reads the same slide-space frames back, rotated, flipped and nested', async () => {
    const inner = group({ pptxId: '30', name: 'Inner', frame: { x: 150, y: 120, w: 80, h: 40, rot: 30, flipH: true }, children: [shape({ pptxId: '31', name: 'Deep', frame: { x: 160, y: 125, w: 20, h: 10, rot: 10, flipV: true } })] });
    const outer = group({ frame: { x: 100, y: 100, w: 200, h: 100, rot: 45, flipV: true }, children: [shape({ pptxId: '21', name: 'In', frame: { x: 120, y: 110, w: 50, h: 30, rot: 15 } }), inner] });
    const { els } = await write([outer]);
    const g = els[0] as PptxGroup;
    close(g.frame, outer.frame);
    close(g.children[0].frame, outer.children[0].frame);
    const i = g.children[1] as PptxGroup;
    close(i.frame, inner.frame);
    close(i.children[0].frame, inner.children[0].frame);
    expect(g).toMatchObject({ name: 'Group', altText: 'g', pptxId: '20' });
  });

  it('writes a hidden group with no frame: its children keep the space they are in, also inside a group with a frame', async () => {
    const loose = group({ frame: undefined, hidden: true, children: [shape({ pptxId: '21', frame: { x: 120, y: 110, w: 50, h: 30 } })] });
    const nested = group({ pptxId: '40', children: [group({ pptxId: '41', frame: undefined, children: [shape({ pptxId: '42', frame: { x: 110, y: 105, w: 10, h: 10 } })] })] });
    const { els } = await write([loose, nested]);
    expect((els[0] as PptxGroup).frame).toBeUndefined();
    expect((els[0] as PptxGroup).hidden).toBe(true);
    expect((els[0] as PptxGroup).children[0].frame).toEqual({ x: 120, y: 110, w: 50, h: 30 });
    const deep = ((els[1] as PptxGroup).children[0] as PptxGroup).children[0];
    close(deep.frame, { x: 110, y: 105, w: 10, h: 10 });
  });

  it('writes an empty group and children without a frame', async () => {
    const { els } = await write([group({ children: [] }), group({ pptxId: '50', children: [{ kind: 'shape', pptxId: '51', name: 'none' }] })]);
    expect((els[0] as PptxGroup).children).toEqual([]);
    expect((els[1] as PptxGroup).children[0].frame).toBeUndefined();
  });

  it('gives every element of a group its own id and leaves out opaque children', async () => {
    const { xml, els } = await write([group({ children: [shape({ pptxId: '2', name: 'dup' }), { kind: 'opaque', opaqueKind: 'chart', pptxId: '9', name: 'chart', parts: [] }] })]);
    expect((els[0] as PptxGroup).children).toHaveLength(1);
    expect(xml.match(/<p:cNvPr id="\d+"/g)).toHaveLength(3);
  });

  it('maps a frame through chains of 1 to 3 nested groups so the reader composes it back, for any rotations and flips of the groups and the child', () => {
    let seed = 7;
    const rnd = () => (seed = (seed * 16807) % 2147483647) / 2147483647;
    const flag = (): { flipH?: true; flipV?: true } => ({ ...(rnd() > 0.5 ? { flipH: true as const } : {}), ...(rnd() > 0.5 ? { flipV: true as const } : {}) });
    const frame = (min: number, spread: number): PptxFrame => ({ x: rnd() * 300, y: rnd() * 300, w: min + rnd() * spread, h: min + rnd() * spread, rot: [0, 30, 90, 135, 270, 359, rnd() * 360][Math.floor(rnd() * 7)], ...flag() });
    const turns = (a: number, b: number) => Math.abs((((a - b) % 360) + 540) % 360 - 180);
    for (let n = 0; n < 300; n++) {
      const chain = Array.from({ length: 1 + (n % 3) }, () => frame(50, 200));
      const f = frame(10, 100);
      const c = chain.reduce(toChildSpace, f);
      const xfrms = chain.map((g) => ({ off: { x: g.x, y: g.y }, ext: { w: g.w, h: g.h }, chOff: { x: g.x, y: g.y }, chExt: { w: g.w, h: g.h }, rotation: g.rot ?? 0, flipH: g.flipH ?? false, flipV: g.flipV ?? false }));
      const back = composeGroupChain({ x: c.x, y: c.y, w: c.w, h: c.h, rotation: c.rot ?? 0, flipH: c.flipH ?? false, flipV: c.flipV ?? false }, xfrms.reverse());
      expect(back.x).toBeCloseTo(f.x, 5);
      expect(back.y).toBeCloseTo(f.y, 5);
      expect(back.w).toBeCloseTo(f.w, 5);
      expect(back.h).toBeCloseTo(f.h, 5);
      expect(turns(back.rotation, f.rot ?? 0)).toBeLessThan(1e-6);
      expect(back.flipH).toBe(f.flipH ?? false);
      expect(back.flipV).toBe(f.flipV ?? false);
    }
  });
});

describe('custom geometry', () => {
  it('writes every path command, the fill mode and the stroke flags, and reads back equal', async () => {
    const geometry: PptxShape['geometry'] = {
      kind: 'custom',
      paths: [
        { w: 1000, h: 500, commands: [{ op: 'move', x: 0, y: 0 }, { op: 'line', x: 1000, y: 0 }, { op: 'cubic', x1: 1, y1: 2, x2: 3, y2: 4, x: 5, y: 6 }, { op: 'quad', x1: 7, y1: 8, x: 9, y: 10 }, { op: 'arc', wR: 100, hR: 50, stAng: 90, swAng: -45.5 }, { op: 'close' }] },
        { w: 10, h: 10, fill: 'darken', stroke: false, extrusionOk: true, commands: [{ op: 'move', x: 1, y: 1 }] },
      ],
    };
    const { els, warnings } = await write([shape({ geometry })]);
    expect((els[0] as PptxShape).geometry).toEqual(geometry);
    expect(warnings).toEqual([]);
  });

  it('writes whole numbers for coordinates that are not, and 0 for those that are not numbers', async () => {
    const geometry: PptxShape['geometry'] = { kind: 'custom', paths: [{ w: 0, h: 99.6, commands: [{ op: 'move', x: 1.4, y: Number.NaN }] }] };
    const { els } = await write([shape({ geometry })]);
    expect((els[0] as PptxShape).geometry).toEqual({ kind: 'custom', paths: [{ w: 1, h: 100, commands: [{ op: 'move', x: 1, y: 0 }] }] });
  });
});

describe('outer shadow', () => {
  it('writes an explicit rotWithShape="0" and reads it back; an unset flag is left out', async () => {
    const off: PptxShape['shadow'] = { color: { kind: 'rgb', hex: '#000000' }, rotWithShape: false };
    const a = await write([shape({ shadow: off })]);
    expect(a.xml).toContain('rotWithShape="0"');
    expect((a.els[0] as PptxShape).shadow).toEqual(off);
    const b = await write([shape({ shadow: { color: { kind: 'rgb', hex: '#000000' } } })]);
    expect(b.xml).not.toContain('rotWithShape');
  });

  it('writes the effect list after the outline and reads back equal', async () => {
    const shadow: PptxShape['shadow'] = { color: { kind: 'rgb', hex: '#112233', alpha: 0.4 }, blur: 4, dist: 2, dir: 45, algn: 'tl', rotWithShape: true };
    const { xml, els, warnings } = await write([shape({ shadow, line: { width: 1 } })]);
    expect(xml).toContain('<a:ln w="9525"/><a:effectLst><a:outerShdw blurRad="38100" dist="19050" dir="2700000" algn="tl" rotWithShape="1">');
    expect((els[0] as PptxShape).shadow).toEqual(shadow);
    expect(warnings).toEqual([]);
  });

  it('writes a bare shadow with a theme colour, and leaves out a shape anchor that is not one of the nine', async () => {
    const { xml, els } = await write([shape({ shadow: { color: { kind: 'theme', slot: 'dk1' }, algn: 'nope' } })]);
    expect(xml).toContain('<a:effectLst><a:outerShdw><a:schemeClr val="dk1"/></a:outerShdw></a:effectLst>');
    expect((els[0] as PptxShape).shadow).toEqual({ color: { kind: 'theme', slot: 'dk1' } });
  });

  it('writes no effect list for a shape without a shadow', async () => {
    expect((await write([shape()])).xml).not.toContain('effectLst');
  });
});

describe('notes', () => {
  it('writes the notes master and a notes slide per slide with notes, and reads the text and its formatting back', async () => {
    const notes: PptxTextBody = {
      props: {},
      paragraphs: [
        { level: 0, style: { fontSize: 12 }, runs: [{ kind: 'text', text: 'Say ' }, { kind: 'text', text: 'this', bold: true, link: { kind: 'url', href: 'https://example.com/n' } }] },
        { level: 1, style: { fontSize: 12 }, runs: [{ kind: 'text', text: 'then that' }] },
      ],
    };
    const { zip, part, rels, back } = await write([shape()], { notes }, [slide({ pptxId: '257', elements: [] }), slide({ pptxId: '258', elements: [], notes: body('second') })]);
    expect(Object.keys(zip.files).filter((n) => /notes(Slide|Master)\d/.test(n) && !n.includes('_rels'))).toEqual(['ppt/notesSlides/notesSlide1.xml', 'ppt/notesSlides/notesSlide2.xml', 'ppt/notesMasters/notesMaster1.xml']);
    expect(rels).toContain('relationships/notesSlide" Target="../notesSlides/notesSlide1.xml"');
    expect(await part('ppt/presentation.xml')).toContain('<p:notesMasterIdLst><p:notesMasterId r:id="');
    expect(await part('ppt/notesSlides/_rels/notesSlide2.xml.rels')).toContain('Target="../slides/slide3.xml"');
    expect(back.slides[0].notes).toEqual(notes);
    expect(back.slides[1].notes).toBeUndefined();
    expect(back.slides[2].notes?.paragraphs[0].runs[0].text).toBe('second');
  });

  it('writes no notes master for a deck without notes', async () => {
    const { zip, part } = await write([shape()]);
    expect(Object.keys(zip.files).some((n) => /notes/i.test(n))).toBe(false);
    expect(await part('ppt/presentation.xml')).not.toContain('notesMaster');
  });
});

describe('comments', () => {
  it('writes the authors once and each slide\'s threads with their replies, positions and times', async () => {
    const t1 = { id: '256-0.1', format: 'legacy' as const, anchor: { kind: 'slide' as const }, position: { x: 12.5, y: 40 }, comments: [{ author: 'Ana', initials: 'AB', body: 'First <&>', createdAt: '2024-03-01T10:20:30.000Z' }, { author: 'Bo', body: 'Reply\nline', createdAt: '2024-03-02T08:00:00.000Z' }, { author: 'Ana', initials: 'AB', body: 'Again' }] };
    const t2 = { id: '257-1.1', format: 'legacy' as const, anchor: { kind: 'slide' as const }, position: { x: 1, y: 2 }, comments: [{ author: 'Bo', body: 'Other slide' }] };
    const { part, back } = await write([shape()], { threads: [t1] }, [slide({ pptxId: '257', elements: [], threads: [t2] })]);
    const authors = await part('ppt/commentAuthors.xml');
    expect(authors).toContain('name="Ana" initials="AB" lastIdx="2"');
    expect(authors).toContain('name="Bo" initials="" lastIdx="2"');
    expect(await part('ppt/comments/comment1.xml')).toContain('p15:parentCm authorId="0" idx="1"');
    expect(back.slides[0].threads).toMatchObject([{ format: 'legacy', position: { x: 12.5, y: 40 }, comments: t1.comments }]);
    expect(back.slides[1].threads).toMatchObject([{ position: { x: 1, y: 2 }, comments: t2.comments }]);
  });

  const GUID1 = '{00000000-0000-4000-8000-0000000000C1}';
  const modernThreads = (): PptxCommentThread[] => [
    {
      id: `256-${GUID1}`,
      format: 'modern',
      anchor: { kind: 'element', pptxId: '2' },
      resolved: true,
      comments: [
        { author: 'Cy', initials: 'C', body: 'Hi\n\nthere <&> "q"', createdAt: '2026-01-15T09:00:00.000Z' },
        { author: 'Di', body: 'Reply', createdAt: '2026-01-16T10:30:00.000Z' },
        { author: 'Cy', initials: 'C', body: 'Again' },
      ],
    },
    { id: '256-x', format: 'modern', anchor: { kind: 'slide' }, comments: [{ author: 'Di', body: 'On the slide' }] },
    { id: '256-{00000000-0000-4000-8000-0000000000C9}', format: 'modern', anchor: { kind: 'element', pptxId: '3' }, comments: [{ author: 'Cy', initials: 'C', body: 'On the picture', createdAt: '2026-02-01T00:00:00.000Z' }] },
  ];

  it('writes modern comments as modern ones (authors part, a comments part for the slide, relationships, content types, anchor, status, replies) and reads them back equal', async () => {
    const threads = modernThreads();
    const { zip, part, back, warnings } = await write([shape(), picture()], { threads });
    expect(warnings).toEqual([]);
    expect(Object.keys(zip.files).filter((n) => /comment|authors/i.test(n)).sort()).toEqual(['ppt/authors.xml', 'ppt/comments/modernComment_100_0.xml']);
    const types = await part('[Content_Types].xml');
    expect(types).toContain('<Override PartName="/ppt/authors.xml" ContentType="application/vnd.ms-powerpoint.authors+xml"/>');
    expect(types).toContain('<Override PartName="/ppt/comments/modernComment_100_0.xml" ContentType="application/vnd.ms-powerpoint.comments+xml"/>');
    expect(await part('ppt/_rels/presentation.xml.rels')).toMatch(/<Relationship Id="rId\d+" Type="http:\/\/schemas.microsoft.com\/office\/2018\/10\/relationships\/authors" Target="authors.xml"\/>/);
    expect(await part('ppt/slides/_rels/slide1.xml.rels')).toMatch(/<Relationship Id="rId\d+" Type="http:\/\/schemas.microsoft.com\/office\/2018\/10\/relationships\/comments" Target="..\/comments\/modernComment_100_0.xml"\/>/);
    const authors = await part('ppt/authors.xml');
    expect(authors).toMatch(/^<\?xml[^>]*\?>\n?<p188:authorLst [^>]*xmlns:p188="http:\/\/schemas.microsoft.com\/office\/powerpoint\/2018\/8\/main">/);
    const ids = [...authors.matchAll(/<p188:author id="(\{[0-9A-F-]{36}\})" name="([^"]*)"(?: initials="([^"]*)")? userId="([^"]*)" providerId="None"\/>/g)];
    expect(ids.map((m) => [m[2], m[3], m[4]])).toEqual([['Cy', 'C', 'Cy'], ['Di', undefined, 'Di']]);
    const xml = await part('ppt/comments/modernComment_100_0.xml');
    expect(xml).toContain(`<p188:cm id="${GUID1}" authorId="${ids[0][1]}" status="resolved" created="2026-01-15T09:00:00.000">`);
    expect(xml).toContain('<ac:deMkLst xmlns:pc="http://schemas.microsoft.com/office/powerpoint/2013/main/command" xmlns:ac="http://schemas.microsoft.com/office/drawing/2013/main/command"><pc:docMk/><pc:sldMk cId="0" sldId="256"/><ac:spMk id="2"/></ac:deMkLst>');
    expect(xml).toContain('<ac:picMk id="3"/>');
    expect(xml).toContain('<pc:sldMkLst xmlns:pc="http://schemas.microsoft.com/office/powerpoint/2013/main/command"><pc:docMk/><pc:sldMk cId="0" sldId="256"/></pc:sldMkLst>');
    expect(xml).toContain('<a:p><a:endParaRPr lang="en-US"/></a:p>');
    expect(xml).toContain('<a:t>there &lt;&amp;&gt; &quot;q&quot;</a:t>');
    // a comment with no time has no `created`; the order of the children is the one the format has: the anchor, the replies, the text
    expect(xml).toMatch(/<p188:reply id="\{[0-9A-F-]{36}\}" authorId="\{[0-9A-F-]{36}\}"><p188:txBody>/);
    expect(xml.indexOf('<ac:deMkLst') < xml.indexOf('<p188:replyLst>') && xml.indexOf('<p188:replyLst>') < xml.indexOf('</p188:replyLst><p188:txBody>')).toBe(true);
    const read = back.slides[0].threads as PptxCommentThread[];
    expect(read).toHaveLength(3);
    expect(read[0]).toEqual(threads[0]);
    expect(read[1]).toEqual({ ...threads[1], id: expect.stringMatching(/^256-\{[0-9A-F-]{36}\}$/) });
    expect(read[2]).toEqual(threads[2]);
  });

  it('keeps legacy and modern threads of one deck apart: a part and an authors part of each, on the slides they belong to', async () => {
    const legacy: PptxCommentThread = { id: '256-0.1', format: 'legacy', anchor: { kind: 'slide' }, position: { x: 3, y: 4 }, comments: [{ author: 'Ana', body: 'Old' }] };
    const modern: PptxCommentThread = { id: '257-{00000000-0000-4000-8000-0000000000C2}', format: 'modern', anchor: { kind: 'slide' }, comments: [{ author: 'Bo', body: 'New' }] };
    const { zip, back } = await write([shape()], { threads: [legacy, { ...modern, id: '256-{00000000-0000-4000-8000-0000000000C3}' }] }, [slide({ pptxId: '257', elements: [], threads: [modern] })]);
    expect(Object.keys(zip.files).filter((n) => /comment|authors/i.test(n)).sort()).toEqual(['ppt/authors.xml', 'ppt/commentAuthors.xml', 'ppt/comments/comment1.xml', 'ppt/comments/modernComment_100_0.xml', 'ppt/comments/modernComment_101_0.xml']);
    expect(back.slides[0].threads?.map((t) => [t.format, t.comments[0].body])).toEqual([['legacy', 'Old'], ['modern', 'New']]);
    expect(back.slides[1].threads).toEqual([modern]);
    // one author of the deck is written once, for the slides that name them
    const authors = (await zip.file('ppt/authors.xml')?.async('string')) as string;
    expect(authors.match(/<p188:author /g)).toHaveLength(1);
  });

  it('writes a deck with only modern comments with no legacy authors part, and one with only legacy comments with no modern one', async () => {
    const only = await write([shape()], { threads: [modernThreads()[1]] });
    expect(only.zip.file('ppt/commentAuthors.xml')).toBeNull();
    expect(only.zip.file('ppt/authors.xml')).not.toBeNull();
    const legacy = await write([shape()], { threads: [{ id: '256-0.1', format: 'legacy', anchor: { kind: 'slide' }, comments: [{ author: 'Ana', body: 'Old' }] }] });
    expect(legacy.zip.file('ppt/authors.xml')).toBeNull();
    expect(Object.keys(legacy.zip.files).some((n) => /modernComment/.test(n))).toBe(false);
  });

  it('anchors a modern comment to the shape as it is written: a shape whose id is renumbered keeps its comment', async () => {
    const thread: PptxCommentThread = { id: '256-{00000000-0000-4000-8000-0000000000C4}', format: 'modern', anchor: { kind: 'element', pptxId: 'shape-a' }, comments: [{ author: 'Cy', body: 'x' }] };
    const { back, els, part } = await write([shape({ pptxId: 'shape-a' }), shape({ pptxId: '2' })], { threads: [thread] });
    const written = els[0].pptxId;
    expect(written).not.toBe('shape-a');
    expect(await part('ppt/comments/modernComment_100_0.xml')).toContain(`<ac:spMk id="${written}"/>`);
    expect(back.slides[0].threads?.[0].anchor).toEqual({ kind: 'element', pptxId: written });
  });

  it('writes the mark of each kind of element, and one of a group\'s children', async () => {
    const ink: PptxElement = { kind: 'opaque', opaqueKind: 'ink', pptxId: '7', name: 'ink', parts: [] };
    const elements: PptxElement[] = [
      shape({ pptxId: '2' }),
      { kind: 'connector', pptxId: '4', name: 'c' } as PptxElement,
      { kind: 'group', pptxId: '5', name: 'g', children: [shape({ pptxId: '6' })] } as PptxElement,
      { kind: 'table', pptxId: '8', name: 't', columns: [10], rows: [] } as PptxElement,
      ink,
    ];
    const at = (pptxId: string): PptxCommentThread => ({ id: `256-{00000000-0000-4000-8000-00000000${pptxId.padStart(4, '0')}}`, format: 'modern', anchor: { kind: 'element', pptxId }, comments: [{ author: 'Cy', body: pptxId }] });
    const { part } = await write(elements, { threads: ['2', '4', '5', '6', '8'].map(at) });
    const xml = await part('ppt/comments/modernComment_100_0.xml');
    expect([...xml.matchAll(/<ac:(\w+Mk) id="(\d+)"\/>/g)].map((m) => `${m[1]} ${m[2]}`)).toEqual(['spMk 2', 'cxnSpMk 4', 'grpSpMk 5', 'spMk 6', 'graphicFrameMk 8']);
  });

  it('says so when a modern comment is anchored to a shape the slide does not write (it is anchored to the slide) or holds a position the format has no place for', async () => {
    const lost: PptxCommentThread = { id: '256-{00000000-0000-4000-8000-0000000000C5}', format: 'modern', anchor: { kind: 'element', pptxId: '3' }, comments: [{ author: 'Cy', body: 'a' }] };
    const missing: PptxCommentThread = { id: '256-{00000000-0000-4000-8000-0000000000C6}', format: 'modern', anchor: { kind: 'element', pptxId: '99' }, position: { x: 1, y: 2 }, comments: [{ author: 'Cy', body: 'b' }] };
    const { back, warnings, part } = await write([shape(), picture({ dataUrl: undefined })], { threads: [lost, missing] });
    expect(warnings).toEqual([
      'Changed on export: modern comments on a shape that is not written, anchored to the slide (2).',
      'Changed on export: the position of a modern comment, which a modern comment is not written with (the comment is written anchored to the slide or its shape) (1).',
      'Changed on export: pictures with no embedded image PowerPoint can show (linked, missing, EMF, WMF, WebP, AVIF or SVG without a PNG) left out (1).',
    ]);
    expect(await part('ppt/comments/modernComment_100_0.xml')).not.toContain('ac:deMkLst');
    expect(back.slides[0].threads?.map((t) => t.anchor)).toEqual([{ kind: 'slide' }, { kind: 'slide' }]);
  });

  it('gives a thread whose id is not the file\'s GUID, or repeats one, an id of its own, and writes no thread with no comment', async () => {
    const same = '256-{00000000-0000-4000-8000-0000000000C7}';
    const threads: PptxCommentThread[] = [
      { id: same, format: 'modern', anchor: { kind: 'slide' }, comments: [{ author: 'Cy', body: 'one' }] },
      { id: same, format: 'modern', anchor: { kind: 'slide' }, comments: [{ author: 'Cy', body: 'two' }] },
      { id: 'other-slide-{00000000-0000-4000-8000-0000000000C8}', format: 'modern', anchor: { kind: 'slide' }, comments: [{ author: 'Cy', body: 'three' }] },
      { id: '256-{00000000-0000-4000-8000-0000000000CA}', format: 'modern', anchor: { kind: 'slide' }, comments: [] },
    ];
    const { part, back } = await write([shape()], { threads });
    const ids = [...(await part('ppt/comments/modernComment_100_0.xml')).matchAll(/<p188:cm id="(\{[0-9A-F-]{36}\})"/g)].map((m) => m[1]);
    expect(ids).toHaveLength(3);
    expect(new Set(ids).size).toBe(3);
    expect(ids[0]).toBe('{00000000-0000-4000-8000-0000000000C7}');
    expect(back.slides[0].threads?.map((t) => t.comments[0].body)).toEqual(['one', 'two', 'three']);
  });

  it('writes the authors of a name once, and one of the same name with other initials as another', async () => {
    const t = (body: string, initials?: string): PptxCommentThread => ({ id: `256-{00000000-0000-4000-8000-0000000000D${body}}`, format: 'modern', anchor: { kind: 'slide' }, comments: [{ author: 'Cy', ...(initials ? { initials } : {}), body }] });
    const { part, back } = await write([shape()], { threads: [t('1', 'A'), t('2', 'A'), t('3', 'B'), t('4')] });
    const authors = [...(await part('ppt/authors.xml')).matchAll(/<p188:author id="([^"]+)" name="Cy"(?: initials="(\w)")?/g)].map((m) => m[2]);
    expect(authors).toEqual(['A', 'B', undefined]);
    expect(back.slides[0].threads?.map((x) => x.comments[0].initials)).toEqual(['A', 'A', 'B', undefined]);
  });

  it('writes no part for a modern thread with no comment, and no authors part when that is all there is', async () => {
    const empty: PptxCommentThread = { id: '256-{00000000-0000-4000-8000-0000000000CB}', format: 'modern', anchor: { kind: 'slide' }, comments: [] };
    const { zip, part } = await write([shape()], { threads: [empty] });
    expect(Object.keys(zip.files).filter((n) => /comment|authors/i.test(n))).toEqual([]);
    expect(await part('ppt/_rels/presentation.xml.rels')).not.toContain('authors');
  });

  it('names the part and the mark for the slide id the file gets, which is not the model\'s when that is not a usable one', async () => {
    const thread: PptxCommentThread = { id: '7-{00000000-0000-4000-8000-0000000000CC}', format: 'modern', anchor: { kind: 'slide' }, comments: [{ author: 'Cy', body: 'x' }] };
    const { zip, part, back } = await write([shape()], { pptxId: '7', threads: [thread] });
    expect(Object.keys(zip.files).filter((n) => /modernComment/.test(n))).toEqual(['ppt/comments/modernComment_100_0.xml']);
    const xml = await part('ppt/comments/modernComment_100_0.xml');
    expect(xml).toContain('<pc:sldMk cId="0" sldId="256"/>');
    // (the id the model gave the thread is the model's slide id, a hyphen and the GUID: the GUID is kept)
    expect(xml).toContain('<p188:cm id="{00000000-0000-4000-8000-0000000000CC}"');
    expect(back.slides[0].threads?.[0].id).toBe('256-{00000000-0000-4000-8000-0000000000CC}');
  });

  it('writes no comment parts for slides without threads, or with an empty list', async () => {
    const { zip } = await write([shape()], { threads: [] });
    expect(Object.keys(zip.files).some((n) => /comment/i.test(n))).toBe(false);
  });
});
