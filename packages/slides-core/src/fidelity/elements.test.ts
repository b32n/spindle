import { readFileSync } from 'node:fs';
import path from 'node:path';
import type { OoxmlParts } from '../../../../scripts/fidelity-core/ooxml-package';
import { readParts } from '../../../../scripts/fidelity-core/ooxml-package';
import type { Json } from '../../../../scripts/fidelity-core/types';
import { PPTX_FIXTURES_DIR, loadPptxManifest } from '../../../../scripts/pptx-fidelity';
import { elementMapping, modelElementCounts, sourceElements } from '../../../../scripts/pptx-fidelity/elements';

const parts = (xml: Record<string, string>): OoxmlParts => ({ kind: 'zip', raw: new Uint8Array(), names: Object.keys(xml), xml, sizes: {}, oversized: [] });
const slide = (tree: string): string => `<?xml version="1.0"?><p:sld xmlns:p="p"><p:cSld><p:spTree><p:nvGrpSpPr/><p:grpSpPr/>${tree}</p:spTree></p:cSld></p:sld>`;
const frame = (uri: string): string => `<p:graphicFrame><p:nvGraphicFramePr/><a:graphic><a:graphicData uri="${uri}"/></a:graphic></p:graphicFrame>`;
const TABLE = 'http://schemas.openxmlformats.org/drawingml/2006/table';
const CHART = 'http://schemas.openxmlformats.org/drawingml/2006/chart';
const DIAGRAM = 'http://schemas.openxmlformats.org/drawingml/2006/diagram';
const OLE = 'http://schemas.openxmlformats.org/presentationml/2006/ole';
const model = (...slides: Array<{ part?: string; elements?: unknown }>): Json => ({ slides: slides.map((s) => ({ partName: s.part ?? 'ppt/slides/slide1.xml', elements: s.elements ?? [] })) }) as unknown as Json;
const els = (...kinds: string[]) => kinds.map((kind) => ({ kind }));

describe('sourceElements: what one source element is', () => {
  it('counts each kind of shape-tree child once', () => {
    const xml = slide(`<p:sp/><p:sp></p:sp><p:pic/><p:cxnSp/><p:contentPart r:id="x"/>${frame(TABLE)}${frame(CHART)}${frame(DIAGRAM)}${frame(OLE)}${frame('urn:other')}`);
    expect(sourceElements(xml).sort()).toEqual(['chart', 'connector', 'contentPart', 'graphicFrameOther', 'ole', 'picture', 'shape', 'shape', 'smartArt', 'table']);
  });

  it('counts a group and every element it holds, at any depth', () => {
    const xml = slide('<p:grpSp><p:nvGrpSpPr/><p:sp/><p:grpSp><p:sp/><p:pic/><p:grpSp/></p:grpSp></p:grpSp><p:sp/>');
    expect(sourceElements(xml).sort()).toEqual(['group', 'group', 'group', 'picture', 'shape', 'shape', 'shape']);
  });

  it('does not count what is inside a shape, a picture, a table or a frame, nor properties named like an element', () => {
    const xml = slide(`<p:sp><p:txBody><a:p/></p:txBody><p:sp/></p:sp><p:pic><p:blipFill/><p:sp/></p:pic>${frame(TABLE).replace('<a:graphicData uri="' + TABLE + '"/>', `<a:graphicData uri="${TABLE}"><a:tbl><p:sp/></a:tbl></a:graphicData>`)}<p:nvGrpSpPr><p:cNvPr/></p:nvGrpSpPr><p:grpSpPr/>`);
    expect(sourceElements(xml)).toEqual(['shape', 'picture', 'table']);
  });

  it('counts alternate content once, by the branch the reader takes', () => {
    const alt = (choice: string, fallback = '', requires = 'p14') => `<mc:AlternateContent><mc:Choice Requires="${requires}">${choice}</mc:Choice>${fallback === '' ? '' : `<mc:Fallback>${fallback}</mc:Fallback>`}</mc:AlternateContent>`;
    // a Choice with its Fallback copy: the Choice, once
    expect(sourceElements(slide(alt('<p:sp/>', '<p:pic/>')))).toEqual(['shape']);
    // an a14 (math) Choice goes to the Fallback when there is one, and is read when there is none
    expect(sourceElements(slide(alt('<p:sp/>', '<p:pic/>', 'a14')))).toEqual(['picture']);
    expect(sourceElements(slide(alt('<p:sp/>', '', 'a14')))).toEqual(['shape']);
    expect(sourceElements(slide(alt('<p:sp/>', '<p:pic/>', "p14 a14")))).toEqual(['picture']);
    expect(sourceElements(slide(alt('<p:sp/>', '<p:pic/>', "'x'")))).toEqual(['shape']);
    // a Choice that requires nothing is read whatever the Fallback is
    expect(sourceElements(slide('<mc:AlternateContent><mc:Choice><p:sp/></mc:Choice><mc:Fallback><p:pic/></mc:Fallback></mc:AlternateContent>'))).toEqual(['shape']);
    // a Fallback alone is read; alternate content with neither is nothing; alternate content in a group and in alternate content
    expect(sourceElements(slide('<mc:AlternateContent><mc:Fallback><p:cxnSp/></mc:Fallback></mc:AlternateContent>'))).toEqual(['connector']);
    expect(sourceElements(slide('<mc:AlternateContent/>'))).toEqual([]);
    expect(sourceElements(slide(`<p:grpSp>${alt('<p:sp/>', '<p:sp/>')}</p:grpSp>`)).sort()).toEqual(['group', 'shape']);
    expect(sourceElements(slide(alt(alt('<p:sp/><p:sp/>', '<p:pic/>'), '<p:cxnSp/>')))).toEqual(['shape', 'shape']);
  });

  it('classifies a graphic frame by the URI of its graphic data, and a frame with none as other content', () => {
    expect(sourceElements(slide(frame('http://schemas.microsoft.com/office/drawing/2014/chartex')))).toEqual(['chart']);
    expect(sourceElements(slide('<p:graphicFrame/>'))).toEqual(['graphicFrameOther']);
    expect(sourceElements(slide('<p:graphicFrame><a:graphic><a:graphicData/></a:graphic></p:graphicFrame>'))).toEqual(['graphicFrameOther']);
    expect(sourceElements(slide(`<p:graphicFrame><a:graphic><a:graphicData uri='${OLE}'/></a:graphic></p:graphicFrame>`))).toEqual(['ole']);
  });

  it('reads any namespace prefix and skips comments and CDATA', () => {
    const xml = '<s:sld><s:cSld><s:spTree><!-- <s:sp/> --><s:sp/><![CDATA[<s:pic/>]]><s:cxnSp/></s:spTree></s:cSld></s:sld>';
    expect(sourceElements(xml)).toEqual(['shape', 'connector']);
    expect(sourceElements('<sld><cSld><spTree><sp a=">"/><pic note=\'<sp/>\'/></spTree></cSld></sld>')).toEqual(['shape', 'picture']);
  });

  it('finds nothing without a shape tree, and survives unbalanced tags', () => {
    expect(sourceElements('')).toEqual([]);
    expect(sourceElements('<p:sld><p:sp/></p:sld>')).toEqual([]);
    expect(sourceElements('<p:sld><p:cSld><p:other><p:spTree><p:sp/></p:spTree></p:other></p:cSld></p:sld>')).toEqual([]);
    expect(sourceElements('</p:x><p:sld><p:cSld><p:spTree><p:sp><p:pic></p:sp><p:sp/></p:nope><p:cxnSp>')).toEqual(['shape', 'shape', 'connector']);
  });

  it('follows a very deep group nesting without a stack of its own', () => {
    const depth = 20000;
    const xml = slide('<p:grpSp>'.repeat(depth) + '<p:sp/>' + '</p:grpSp>'.repeat(depth));
    expect(sourceElements(xml)).toHaveLength(depth + 1);
  });
});

describe('the alternate content blocks of the source', () => {
  it('counts the blocks walked and those with a fallback, over every slide, and leaves a block outside the shape tree out', () => {
    const alt = (fallback: boolean) => `<mc:AlternateContent><mc:Choice Requires="p14"><p:sp/></mc:Choice>${fallback ? '<mc:Fallback><p:pic/></mc:Fallback>' : ''}</mc:AlternateContent>`;
    const mapping = elementMapping(parts({ 'ppt/slides/slide1.xml': slide(alt(true) + alt(false)), 'ppt/slides/slide2.xml': slide(`<p:grpSp>${alt(true)}</p:grpSp>`) }), model());
    expect(mapping.alternate).toEqual({ blocks: 3, withFallback: 2 });
    const counted = { blocks: 5, withFallback: 1 };
    sourceElements(slide(alt(false)), counted);
    expect(counted).toEqual({ blocks: 6, withFallback: 1 });
    expect(elementMapping(parts({ 'ppt/slides/slide1.xml': '<p:sld><mc:AlternateContent/></p:sld>' }), model()).alternate).toEqual({ blocks: 0, withFallback: 0 });
  });
});

describe('modelElementCounts', () => {
  it('counts each kind, following groups at any depth', () => {
    const tree = [{ kind: 'shape' }, { kind: 'group', children: [{ kind: 'picture' }, { kind: 'group', children: [{ kind: 'shape' }, { kind: 'opaque' }] }] }, { kind: 'table' }, { kind: 'connector' }];
    expect(modelElementCounts(tree)).toEqual({ shape: 2, group: 2, picture: 1, opaque: 1, table: 1, connector: 1 });
  });

  it('ignores what is not an element list or an element', () => {
    expect(modelElementCounts(undefined)).toEqual({});
    expect(modelElementCounts({ kind: 'shape' })).toEqual({});
    expect(modelElementCounts([null, {}, { kind: 'group' }, { kind: 'group', children: 'x' }])).toEqual({ group: 2 });
  });
});

describe('elementMapping', () => {
  const one = (tree: string, ...held: string[]) => elementMapping(parts({ 'ppt/slides/slide1.xml': slide(tree) }), model({ elements: els(...held) }));

  it('maps each element the model holds as an element of its kind to editable', () => {
    expect(one('<p:sp/><p:cxnSp/><p:grpSp/>' + frame(TABLE) + '<p:pic/>', 'shape', 'connector', 'group', 'table', 'picture')).toEqual({ source: 5, editable: 5, opaque: 0, unmapped: {}, extra: 0, alternate: { blocks: 0, withFallback: 0 } });
  });

  it('maps a chart, SmartArt, OLE object, content part and a picture the model keeps to opaque', () => {
    const tree = frame(CHART) + frame(DIAGRAM) + frame(OLE) + '<p:contentPart/><p:pic/>';
    expect(one(tree, 'opaque', 'opaque', 'opaque', 'opaque', 'opaque')).toEqual({ source: 5, editable: 0, opaque: 5, unmapped: {}, extra: 0, alternate: { blocks: 0, withFallback: 0 } });
    // a picture is editable when the model has a picture for it
    expect(one(tree, 'opaque', 'opaque', 'opaque', 'opaque', 'picture')).toMatchObject({ editable: 1, opaque: 4, unmapped: {} });
  });

  it('counts an element the model lacks as unmapped, by the source kind', () => {
    expect(one('<p:sp/><p:sp/><p:cxnSp/><p:grpSp/>' + frame(TABLE), 'shape')).toEqual({
      source: 5,
      editable: 1,
      opaque: 0,
      unmapped: { shape: 1, connector: 1, group: 1, table: 1 },
      extra: 0,
      alternate: { blocks: 0, withFallback: 0 },
    });
    // the picture has the first of the opaque elements, so the chart and the OLE object are the ones left
    expect(one(frame(CHART) + frame(OLE) + '<p:pic/>', 'opaque')).toEqual({ source: 3, editable: 0, opaque: 1, unmapped: { chart: 1, ole: 1 }, extra: 0, alternate: { blocks: 0, withFallback: 0 } });
  });

  it('never counts an element as editable that is of another kind than the source', () => {
    // a source shape against a model picture, and a source table against a model shape: nothing maps
    expect(one('<p:sp/>' + frame(TABLE), 'picture', 'shape')).toEqual({ source: 2, editable: 1, opaque: 0, unmapped: { table: 1 }, extra: 1, alternate: { blocks: 0, withFallback: 0 } });
    // the table's one is the shape (the exact pool), the source shape has none
    expect(one(frame(TABLE), 'shape')).toMatchObject({ editable: 0, unmapped: { table: 1 }, extra: 1, alternate: { blocks: 0, withFallback: 0 } });
    expect(one('<p:cxnSp/>', 'group')).toMatchObject({ editable: 0, unmapped: { connector: 1 }, extra: 1 });
  });

  it('leaves content the reader never keeps (another graphic frame) unmapped, whatever the model holds', () => {
    expect(one(frame('urn:other'), 'shape', 'opaque', 'picture')).toMatchObject({ source: 1, editable: 0, opaque: 0, unmapped: { graphicFrameOther: 1 }, extra: 3, alternate: { blocks: 0, withFallback: 0 } });
  });

  it('counts model elements beyond the source as extra, not as mapped', () => {
    expect(one('<p:sp/>', 'shape', 'shape', 'picture', 'opaque')).toEqual({ source: 1, editable: 1, opaque: 0, unmapped: {}, extra: 3, alternate: { blocks: 0, withFallback: 0 } });
  });

  it('matches slides by part name and counts a slide the model lacks as unmapped', () => {
    const pkg = parts({ 'ppt/slides/slide1.xml': slide('<p:sp/>'), 'ppt/slides/slide2.xml': slide('<p:sp/><p:sp/>'), 'ppt/slideLayouts/slideLayout1.xml': slide('<p:sp/><p:sp/><p:sp/>'), 'ppt/slides/slideX.xml': slide('<p:sp/>') });
    const m = model({ part: 'ppt/slides/slide2.xml', elements: els('shape', 'shape') }, { part: 'ppt/slides/slide9.xml', elements: els('shape') });
    // (a model slide with no source slide has no source elements to count)
    expect(elementMapping(pkg, m)).toEqual({ source: 3, editable: 2, opaque: 0, unmapped: { shape: 1 }, extra: 0, alternate: { blocks: 0, withFallback: 0 } });
  });

  it('adds the slides of a deck, each against its own model slide', () => {
    const pkg = parts({ 'ppt/slides/slide1.xml': slide('<p:sp/>'), 'ppt/slides/slide2.xml': slide('<p:sp/><p:pic/>') });
    const m = model({ part: 'ppt/slides/slide1.xml', elements: els('shape') }, { part: 'ppt/slides/slide2.xml', elements: els('picture') });
    // one slide's spare model element does not pay for the other slide's missing one
    expect(elementMapping(pkg, m)).toEqual({ source: 3, editable: 2, opaque: 0, unmapped: { shape: 1 }, extra: 0, alternate: { blocks: 0, withFallback: 0 } });
  });

  it('treats a missing or empty model as nothing mapped, and an error slide as having no elements', () => {
    const pkg = parts({ 'ppt/slides/slide1.xml': slide('<p:sp/><p:pic/>') });
    expect(elementMapping(pkg, null)).toEqual({ source: 2, editable: 0, opaque: 0, unmapped: { shape: 1, picture: 1 }, extra: 0, alternate: { blocks: 0, withFallback: 0 } });
    expect(elementMapping(pkg, {} as Json).source).toBe(2);
    expect(elementMapping(pkg, { slides: [{ partName: 'ppt/slides/slide1.xml', error: 'damaged' }, { elements: els('shape') }, null] } as Json)).toMatchObject({ editable: 0, unmapped: { shape: 1, picture: 1 } });
    expect(elementMapping(parts({}), model())).toEqual({ source: 0, editable: 0, opaque: 0, unmapped: {}, extra: 0, alternate: { blocks: 0, withFallback: 0 } });
  });

  it('counts the elements of a group and the group itself against the model groups children', () => {
    const tree = '<p:grpSp><p:sp/><p:grpSp><p:pic/></p:grpSp></p:grpSp>';
    const held = [{ kind: 'group', children: [{ kind: 'shape' }, { kind: 'group', children: [{ kind: 'picture' }] }] }];
    expect(elementMapping(parts({ 'ppt/slides/slide1.xml': slide(tree) }), model({ elements: held }))).toEqual({ source: 4, editable: 4, opaque: 0, unmapped: {}, extra: 0, alternate: { blocks: 0, withFallback: 0 } });
    // a group the importer drops (too deep) takes its children with it
    expect(elementMapping(parts({ 'ppt/slides/slide1.xml': slide(tree) }), model({ elements: [{ kind: 'group', children: [{ kind: 'shape' }] }] }))).toMatchObject({ editable: 2, unmapped: { group: 1, picture: 1 } });
  });
});

describe('the committed corpus', () => {
  it('maps every element of every deck with a model but the two shapes of the damaged slide', async () => {
    const unmapped: Record<string, unknown> = {};
    let source = 0;
    for (const f of loadPptxManifest().fixtures.filter((x) => !x.generatedAtRuntime)) {
      const p = await readParts(new Uint8Array(readFileSync(path.join(PPTX_FIXTURES_DIR, f.filename))));
      const golden = JSON.parse(readFileSync(path.join(PPTX_FIXTURES_DIR, 'goldens', `${f.id}.model.json`), 'utf8')) as { presentation: Json | null };
      const m = elementMapping(p, golden.presentation);
      if (golden.presentation) {
        source += m.source;
        if (Object.keys(m.unmapped).length > 0) unmapped[f.id] = m.unmapped;
        expect(m.extra).toBe(0);
      } else expect(m.editable + m.opaque).toBe(0);
    }
    expect(unmapped).toEqual({ 'edge-invalid-xml': { shape: 2 } });
    expect(source).toBe(815);
  });
});
