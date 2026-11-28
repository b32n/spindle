import type { PptxElement, PptxFill, PptxLayout, PptxSlide } from '@b32nio/spindle-shared/export/pptx';
import type { OoxmlPackage } from '../common/ooxml-package';
import { embedFillImages } from './fill-images';

const PNG = new Uint8Array([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a]);
const calls: string[] = [];
const pkg = {
  bytes: async (part: string) => {
    calls.push(part);
    return part === 'ppt/media/a.png' ? PNG : undefined;
  },
} as unknown as OoxmlPackage;

const pic = (part: string): PptxFill => ({ kind: 'picture', part });
const slide = (over: Partial<PptxSlide>): PptxSlide => ({ pptxId: '256', partName: 'ppt/slides/slide1.xml', ...over });
const DATA = 'data:image/png;base64,iVBORw0KGgo=';

describe('embedFillImages', () => {
  it('embeds the image of every picture fill: shape, outline, group, table cell and border, connector, picture, background and layout shape', async () => {
    const shape = (id: string): PptxElement => ({ kind: 'shape', pptxId: id, name: id, fill: pic('ppt/media/a.png'), line: { fill: pic('ppt/media/a.png') } });
    const elements: PptxElement[] = [
      shape('1'),
      { kind: 'group', pptxId: '2', name: 'g', children: [shape('3')] },
      { kind: 'table', pptxId: '4', name: 't', columns: [1], rows: [{ height: 1, cells: [{ text: { props: {}, paragraphs: [] }, fill: pic('ppt/media/a.png'), borders: { l: { fill: pic('ppt/media/a.png') }, r: null, t: {} } }, { text: { props: {}, paragraphs: [] } }] }] },
      { kind: 'connector', pptxId: '5', name: 'c', line: { fill: pic('ppt/media/a.png') } } as PptxElement,
      { kind: 'picture', pptxId: '6', name: 'p', line: { fill: pic('ppt/media/a.png') } } as PptxElement,
      { kind: 'opaque', opaqueKind: 'ink', pptxId: '7', name: 'o', parts: [] },
    ];
    const slides = [slide({ background: pic('ppt/media/a.png'), elements }), slide({ error: 'damaged' })];
    const layouts = [{ elements: [shape('8')] } as unknown as PptxLayout];
    calls.length = 0;
    await embedFillImages({ slides, layouts }, pkg);
    const filled: PptxFill[] = [];
    const collect = (e: PptxElement) => {
      if (e.kind === 'shape') filled.push(e.fill as PptxFill, (e.line as { fill: PptxFill }).fill);
      if (e.kind === 'group') e.children.forEach(collect);
      if (e.kind === 'table') filled.push(e.rows[0].cells[0].fill as PptxFill, (e.rows[0].cells[0].borders?.l as { fill: PptxFill }).fill);
      if (e.kind === 'connector' || e.kind === 'picture') filled.push((e.line as { fill: PptxFill }).fill);
    };
    [...elements, ...layouts[0].elements].forEach(collect);
    filled.push(slides[0].background as PptxFill);
    expect(filled).toHaveLength(11);
    for (const f of filled) expect(f).toEqual({ kind: 'picture', part: 'ppt/media/a.png', dataUrl: DATA });
    expect(calls).toEqual(['ppt/media/a.png']);
  });

  it('leaves a fill without an image part, or whose image is missing, linked or an EMF, as it is, and other fills alone', async () => {
    const missing = pic('ppt/media/gone.png');
    const emf = pic('ppt/media/old.emf');
    const linked: PptxFill = { kind: 'picture' };
    const solid: PptxFill = { kind: 'solid', color: { kind: 'rgb', hex: '#000000' } };
    const slides = [slide({ background: missing, elements: [{ kind: 'shape', pptxId: '1', name: 's', fill: emf, line: { fill: linked } }, { kind: 'shape', pptxId: '2', name: 's', fill: solid }] })];
    await embedFillImages({ slides, layouts: [] }, pkg);
    expect(missing).toEqual({ kind: 'picture', part: 'ppt/media/gone.png' });
    expect(emf).toEqual({ kind: 'picture', part: 'ppt/media/old.emf' });
    expect(linked).toEqual({ kind: 'picture' });
    expect(solid).toEqual({ kind: 'solid', color: { kind: 'rgb', hex: '#000000' } });
  });
});
