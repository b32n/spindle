import { MAX_OBJECT_ALT, MAX_OBJECT_NAME, readDrawing } from './drawings';

const XDR = 'xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:a14="http://schemas.microsoft.com/office/drawing/2010/main"';
const wrap = (inner: string): string => `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><xdr:wsDr ${XDR}>${inner}</xdr:wsDr>`;
const corner = (tag: string, c: number | string, r: number | string, co: number | string = 0, ro: number | string = 0): string => `<xdr:${tag}><xdr:col>${c}</xdr:col><xdr:colOff>${co}</xdr:colOff><xdr:row>${r}</xdr:row><xdr:rowOff>${ro}</xdr:rowOff></xdr:${tag}>`;
const PIC = (rid: string, extra = '', attrs = 'id="2" name="Picture 1" descr="A red square"'): string => `<xdr:pic><xdr:nvPicPr><xdr:cNvPr ${attrs}/><xdr:cNvPicPr/></xdr:nvPicPr><xdr:blipFill><a:blip r:embed="${rid}"/>${extra}</xdr:blipFill><xdr:spPr/></xdr:pic><xdr:clientData/>`;
const CHART = (rid: string): string => `<xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="3" name="Chart 1"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm><a:off x="0" y="0"/><a:ext cx="4000000" cy="2000000"/></xdr:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart r:id="${rid}"/></a:graphicData></a:graphic></xdr:graphicFrame><xdr:clientData/>`;
const oneCell = (from: string, ext: string, content: string, attrs = ''): string => `<xdr:oneCellAnchor${attrs}>${from}${ext}${content}</xdr:oneCellAnchor>`;
const twoCell = (from: string, to: string, content: string, attrs = ''): string => `<xdr:twoCellAnchor${attrs}>${from}${to}${content}</xdr:twoCellAnchor>`;
const EXT = '<xdr:ext cx="609600" cy="304800"/>';
const rels = new Map([['rId1', 'xl/media/image1.png'], ['rId2', 'xl/charts/chart1.xml'], ['__proto__', 'xl/media/proto.png']]);

const read = (inner: string, room = 100) => readDrawing(wrap(inner), 'xl/drawings/drawing1.xml', rels, room);

describe('the kinds of anchor', () => {
  it('reads a one-cell picture: corner, extent, name, alternative text, the image it shows', () => {
    const text = wrap(oneCell(corner('from', 1, 2, 100, 200), EXT, PIC('rId1')));
    const { objects, rest } = readDrawing(text, 'xl/drawings/drawing1.xml', rels, 10);
    expect(rest).toBe(0);
    expect(objects).toEqual([
      {
        kind: 'image',
        anchor: 'oneCell',
        from: { col: 1, row: 2, colOff: 100, rowOff: 200 },
        size: { cx: 609600, cy: 304800 },
        name: 'Picture 1',
        alt: 'A red square',
        drawing: 'xl/drawings/drawing1.xml',
        parts: ['xl/media/image1.png'],
        spans: { from: { start: expect.any(Number), end: expect.any(Number), tag: 'xdr:from' }, anchor: { start: expect.any(Number), end: expect.any(Number), tag: 'xdr:oneCellAnchor' } },
      },
    ]);
    const span = objects[0].spans.from as { start: number; end: number };
    // (the anchor span is the whole element: its start tag to its end tag, with the corner inside it)
    const anchor = objects[0].spans.anchor as { start: number; end: number };
    expect(text.slice(anchor.start, anchor.end)).toMatch(/^<xdr:oneCellAnchor[ >].*<\/xdr:oneCellAnchor>$/s);
    expect(anchor.start).toBeLessThan(span.start);
    expect(anchor.end).toBeGreaterThan(span.end);
    expect(text.slice(span.start, span.end)).toBe(corner('from', 1, 2, 100, 200));
  });

  it('reads a two-cell chart with both corners and the extent of its transform, and the chart part', () => {
    const text = wrap(twoCell(corner('from', 0, 0), corner('to', 8, 15, 5, 6), CHART('rId2'), ' editAs="oneCell"'));
    const { objects } = readDrawing(text, 'd', rels, 10);
    expect(objects[0]).toMatchObject({ kind: 'chart', anchor: 'twoCell', editAs: 'oneCell', from: { col: 0, row: 0 }, to: { col: 8, row: 15, colOff: 5, rowOff: 6 }, size: { cx: 4000000, cy: 2000000 }, name: 'Chart 1', parts: ['xl/charts/chart1.xml'] });
    const to = objects[0].spans.to as { start: number; end: number; tag: string };
    expect(text.slice(to.start, to.end)).toBe(corner('to', 8, 15, 5, 6));
  });

  it('reads an absolute anchor by its position and extent, with no cell and no span', () => {
    const { objects } = read(`<xdr:absoluteAnchor><xdr:pos x="381000" y="1905000"/>${EXT}${PIC('rId1')}</xdr:absoluteAnchor>`);
    expect(objects[0]).toMatchObject({ kind: 'image', anchor: 'absolute', pos: { x: 381000, y: 1905000 }, size: { cx: 609600, cy: 304800 }, spans: {} });
    expect(objects[0].from).toBeUndefined();
  });

  it('tells a shape, a text box, a group, a connector, a content part and a graphic frame that is not a chart', () => {
    const sp = (nv: string): string => `<xdr:sp macro="" textlink=""><xdr:nvSpPr><xdr:cNvPr id="4" name="S"/><xdr:cNvSpPr${nv}/></xdr:nvSpPr><xdr:spPr/></xdr:sp><xdr:clientData/>`;
    const frame = '<xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="5" name="Table"/></xdr:nvGraphicFramePr><a:graphic><a:graphicData uri="x"/></a:graphic></xdr:graphicFrame>';
    const kinds = [sp(''), sp(' txBox="1"'), sp(' txBox="true"'), '<xdr:grpSp><xdr:nvGrpSpPr><xdr:cNvPr id="6" name="G"/></xdr:nvGrpSpPr><xdr:pic><xdr:nvPicPr><xdr:cNvPr id="9" name="inner"/></xdr:nvPicPr></xdr:pic></xdr:grpSp>', '<xdr:cxnSp><xdr:nvCxnSpPr><xdr:cNvPr id="7" name="C"/></xdr:nvCxnSpPr></xdr:cxnSp>', '<xdr:contentPart r:id="rId9"/>', frame, '<xdr:clientData/>'];
    const { objects } = read(kinds.map((k, i) => twoCell(corner('from', i, 0), corner('to', i + 1, 1), k)).join(''));
    expect(objects.map((o) => o.kind)).toEqual(['shape', 'textbox', 'textbox', 'shape', 'shape', 'other', 'other', 'other']);
    expect(objects[3].name).toBe('G');
    expect(objects[3].parts).toEqual([]);
  });

  it('tells a control (a form control or a slicer) by what its content carries, including inside markup compatibility around the content', () => {
    const control = `<mc:AlternateContent><mc:Choice Requires="a14"><xdr:sp macro="" textlink=""><xdr:nvSpPr><xdr:cNvPr id="8" name="Button 1" descr="Press"/><xdr:cNvSpPr/><xdr:nvPr><a:extLst><a:ext uri="{x}"><a14:compatExt spid="_x0000_s1025"/></a:ext></a:extLst></xdr:nvPr></xdr:nvSpPr></xdr:sp></mc:Choice><mc:Fallback><xdr:sp><xdr:nvSpPr><xdr:cNvPr id="1" name="Fallback"/></xdr:nvSpPr></xdr:sp></mc:Fallback></mc:AlternateContent><xdr:clientData/>`;
    const slicer = '<xdr:graphicFrame><xdr:nvGraphicFramePr><xdr:cNvPr id="3" name="Slicer 1"/></xdr:nvGraphicFramePr><a:graphic><a:graphicData uri="s"><sle:slicer xmlns:sle="x" name="Slicer 1"/></a:graphicData></a:graphic></xdr:graphicFrame>';
    const { objects } = read(twoCell(corner('from', 0, 0), corner('to', 2, 2), control) + twoCell(corner('from', 3, 0), corner('to', 5, 2), slicer));
    expect(objects.map((o) => [o.kind, o.name, o.alt])).toEqual([['control', 'Button 1', 'Press'], ['control', 'Slicer 1', undefined]]);
  });

  it('tells a content inside markup compatibility that holds a picture, a chart or a plain shape by that element, and takes the first one it names', () => {
    const inside = (e: string): string => `<mc:AlternateContent><mc:Choice Requires="x">${e}</mc:Choice><mc:Fallback>${e}</mc:Fallback></mc:AlternateContent>`;
    const { objects } = read(twoCell(corner('from', 0, 0), corner('to', 1, 1), inside(PIC('rId1').replace('<xdr:clientData/>', ''))) + twoCell(corner('from', 0, 0), corner('to', 1, 1), inside('<xdr:sp><xdr:nvSpPr><xdr:cNvPr id="1" name="A"/><xdr:cNvSpPr/></xdr:nvSpPr></xdr:sp>')));
    expect(objects.map((o) => o.kind)).toEqual(['image', 'shape']);
    expect(objects[0].parts).toEqual(['xl/media/image1.png']);
  });

  it('reads a drawing without prefixes (the default namespace)', () => {
    const text = '<wsDr xmlns="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"><twoCellAnchor><from><col>1</col><colOff>0</colOff><row>1</row><rowOff>0</rowOff></from><to><col>2</col><colOff>0</colOff><row>2</row><rowOff>0</rowOff></to><sp><nvSpPr><cNvPr id="1" name="S"/><cNvSpPr/></nvSpPr></sp></twoCellAnchor></wsDr>';
    const { objects } = readDrawing(text, 'd', rels, 5);
    expect(objects[0]).toMatchObject({ kind: 'shape', from: { col: 1, row: 1 }, to: { col: 2, row: 2 } });
    expect((objects[0].spans.from as { tag: string }).tag).toBe('from');
  });
});

describe('what a picture says', () => {
  it('reads a crop and keeps only one that trims something and leaves something', () => {
    const crop = (a: string): string => `<a:srcRect ${a}/>`;
    const at = (c: string): { objects: ReturnType<typeof read>['objects'] } => read(oneCell(corner('from', 0, 0), EXT, PIC('rId1', c)));
    expect(at(crop('l="10000" t="20000" r="10000" b="5000"')).objects[0].crop).toEqual({ l: 0.1, t: 0.2, r: 0.1, b: 0.05 });
    expect(at(crop('')).objects[0].crop).toBeUndefined();
    expect(at(crop('l="60000" r="40000"')).objects[0].crop).toBeUndefined();
    expect(at(crop('t="100000"')).objects[0].crop).toBeUndefined();
    expect(at(crop('l="-5" t="x" r="50000" b="1"')).objects[0].crop).toEqual({ l: 0, t: 0, r: 0.5, b: 0.00001 });
    expect(at(crop('l="999999999" t="1"')).objects[0].crop).toBeUndefined();
    expect(at(crop('l="1" ') + crop('l="90000"')).objects[0].crop).toEqual({ l: 0.00001, t: 0, r: 0, b: 0 });
  });

  it('keeps no part for a picture whose relationship is not in the drawing, or that has no blip', () => {
    expect(read(oneCell(corner('from', 0, 0), EXT, PIC('rId77'))).objects[0].parts).toEqual([]);
    expect(read(oneCell(corner('from', 0, 0), EXT, '<xdr:pic><xdr:nvPicPr><xdr:cNvPr id="1" name="n"/></xdr:nvPicPr></xdr:pic>')).objects[0].parts).toEqual([]);
  });

  it('looks relationship ids up in a table, so an id named like an Object property is an id like any other', () => {
    expect(read(oneCell(corner('from', 0, 0), EXT, PIC('__proto__'))).objects[0].parts).toEqual(['xl/media/proto.png']);
    expect(read(oneCell(corner('from', 0, 0), EXT, PIC('constructor'))).objects[0].parts).toEqual([]);
    expect(read(oneCell(corner('from', 0, 0), EXT, PIC('toString'))).objects[0].parts).toEqual([]);
  });

  it('uses the first blip and the first name of the anchor, falls back to the title for the alternative text, and cuts long text', () => {
    const two = PIC('rId1', '', 'id="1" name="first" title="the title"').replace('<xdr:spPr/>', '<xdr:spPr/><xdr:pic><xdr:nvPicPr><xdr:cNvPr id="2" name="second" descr="d2"/></xdr:nvPicPr><xdr:blipFill><a:blip r:embed="rId2"/></xdr:blipFill></xdr:pic>');
    expect(read(oneCell(corner('from', 0, 0), EXT, two)).objects[0]).toMatchObject({ name: 'first', alt: 'the title', parts: ['xl/media/image1.png'] });
    const long = read(oneCell(corner('from', 0, 0), EXT, PIC('rId1', '', `id="1" name="${'n'.repeat(400)}" descr="${'d'.repeat(5000)}"`))).objects[0];
    expect(long.name).toHaveLength(MAX_OBJECT_NAME);
    expect(long.alt).toHaveLength(MAX_OBJECT_ALT);
  });

  it('marks an object the file hides (hidden on its properties, 1 or true) and no other', () => {
    const at = (attrs: string) => read(oneCell(corner('from', 0, 0), EXT, PIC('rId1', '', `id="1" ${attrs}`))).objects[0].hidden;
    expect(at('hidden="1"')).toBe(true);
    expect(at('hidden="true"')).toBe(true);
    expect(at('hidden="0"')).toBeUndefined();
    expect(at('')).toBeUndefined();
  });

  it('has no name or alternative text when the file gives none', () => {
    const o = read(oneCell(corner('from', 0, 0), EXT, PIC('rId1', '', 'id="1"'))).objects[0];
    expect(o.name).toBeUndefined();
    expect(o.alt).toBeUndefined();
  });
});

describe('anchors that are not read', () => {
  const bad = (inner: string): ReturnType<typeof read> => read(inner);

  it('counts an anchor whose corner is missing, not whole numbers, past the sheet or negative', () => {
    const shape = '<xdr:sp><xdr:nvSpPr><xdr:cNvPr id="1" name="S"/><xdr:cNvSpPr/></xdr:nvSpPr></xdr:sp>';
    const cases = [
      oneCell('', EXT, shape),
      oneCell('<xdr:from><xdr:col>1</xdr:col><xdr:row>1</xdr:row></xdr:from>', EXT, shape),
      oneCell(corner('from', 'x', 0), EXT, shape),
      oneCell(corner('from', -1, 0), EXT, shape),
      oneCell(corner('from', 16384, 0), EXT, shape),
      oneCell(corner('from', 0, 1048576), EXT, shape),
      oneCell(corner('from', 0, 0, 2147483648, 0), EXT, shape),
      oneCell(corner('from', 0, 0, 0, 2147483648), EXT, shape),
      oneCell(corner('from', '1e3', 0), EXT, shape),
      oneCell(corner('from', 0, 0), '', shape),
      oneCell(corner('from', 0, 0), '<xdr:ext cx="-1" cy="5"/>', shape),
      oneCell(corner('from', 0, 0), '<xdr:ext cx="2147483648" cy="5"/>', shape),
      oneCell(corner('from', 0, 0), '<xdr:ext cx="5"/>', shape),
      twoCell(corner('from', 0, 0), '', shape),
      twoCell(corner('from', 3, 0), corner('to', 2, 5), shape),
      twoCell(corner('from', 0, 4), corner('to', 2, 3), shape),
      twoCell('', corner('to', 2, 3), shape),
      `<xdr:absoluteAnchor>${EXT}${shape}</xdr:absoluteAnchor>`,
      `<xdr:absoluteAnchor><xdr:pos x="1" y="x"/>${EXT}${shape}</xdr:absoluteAnchor>`,
      `<xdr:absoluteAnchor><xdr:pos x="1" y="2147483648"/>${EXT}${shape}</xdr:absoluteAnchor>`,
      `<xdr:absoluteAnchor><xdr:pos x="1" y="1"/>${shape}</xdr:absoluteAnchor>`,
    ];
    const r = bad(cases.join(''));
    expect(r.objects).toEqual([]);
    expect(r.rest).toBe(cases.length);
    expect(r.overRoom).toBe(0);
  });

  it('keeps the valid anchors around invalid ones, in order', () => {
    const sp = (n: string): string => `<xdr:sp><xdr:nvSpPr><xdr:cNvPr id="1" name="${n}"/><xdr:cNvSpPr/></xdr:nvSpPr></xdr:sp>`;
    const r = bad(oneCell(corner('from', 0, 0), EXT, sp('a')) + oneCell(corner('from', 'x', 0), EXT, sp('b')) + oneCell(corner('from', 1, 1), EXT, sp('c')));
    expect(r.objects.map((o) => o.name)).toEqual(['a', 'c']);
    expect(r.rest).toBe(1);
  });

  it('stops at room: the anchors past it are counted, with how many were only over room', () => {
    const anchors = Array.from({ length: 5 }, (_, i) => oneCell(corner('from', i, 0), EXT, PIC('rId1'))).join('') + oneCell(corner('from', 'x', 0), EXT, PIC('rId1'));
    const r = read(anchors, 2);
    expect(r.objects).toHaveLength(2);
    expect(r.rest).toBe(4);
    expect(r.overRoom).toBe(3);
    expect(read(anchors, 0).objects).toEqual([]);
  });

  it('reads the anchors of a Choice inside markup compatibility at the top, not the Fallback that repeats them, and the Fallback of a block that has no Choice anchor', () => {
    const chart = (c: number): string => twoCell(corner('from', c, 0), corner('to', c + 1, 1), CHART('rId2'));
    const wrapped = `<mc:AlternateContent><mc:Choice Requires="sle15">${chart(0)}${chart(2)}</mc:Choice><mc:Fallback>${chart(4)}</mc:Fallback></mc:AlternateContent>`;
    const r = read(wrapped + oneCell(corner('from', 0, 0), EXT, PIC('rId1')) + '<xdr:unknown/>');
    expect(r.rest).toBe(0);
    expect(r.objects.map((o) => [o.kind, o.from?.col])).toEqual([['chart', 0], ['chart', 2], ['image', 0]]);
    // a block with only a Fallback: the Fallback is the anchor, and a later block counts its own Choice
    const only = `<mc:AlternateContent><mc:Fallback>${chart(7)}</mc:Fallback></mc:AlternateContent><mc:AlternateContent><mc:Choice Requires="x">${chart(8)}</mc:Choice><mc:Fallback>${chart(9)}</mc:Fallback></mc:AlternateContent>`;
    expect(read(only).objects.map((o) => o.from?.col)).toEqual([7, 8]);
    // an invalid anchor of a Choice is counted (it stays), and its Fallback is not read in its place
    const invalid = `<mc:AlternateContent><mc:Choice Requires="x">${twoCell(corner('from', 'x', 0), corner('to', 1, 1), CHART('rId2'))}</mc:Choice><mc:Fallback>${chart(1)}</mc:Fallback></mc:AlternateContent>`;
    expect(read(invalid)).toMatchObject({ objects: [], rest: 1 });
  });

  it('reads the offsets of a corner and a position that are negative (ST_Coordinate is signed), and refuses ones past the largest coordinate', () => {
    const text = wrap(oneCell(corner('from', 1, 2, -100, -200), EXT, PIC('rId1')) + `<xdr:absoluteAnchor><xdr:pos x="-381000" y="-1905000"/>${EXT}${PIC('rId1')}</xdr:absoluteAnchor>` + twoCell(corner('from', 1, 1, -5, 0), corner('to', 2, 2, 0, -7), PIC('rId1')));
    const { objects, rest } = readDrawing(text, 'd', rels, 10);
    expect(rest).toBe(0);
    expect(objects[0].from).toEqual({ col: 1, row: 2, colOff: -100, rowOff: -200 });
    expect(objects[1].pos).toEqual({ x: -381000, y: -1905000 });
    expect(objects[2]).toMatchObject({ from: { colOff: -5 }, to: { rowOff: -7 } });
    const span = objects[0].spans.from as { start: number; end: number };
    expect(text.slice(span.start, span.end)).toBe(corner('from', 1, 2, -100, -200));
    const far = read(oneCell(corner('from', 1, 2, -2147483648, 0), EXT, PIC('rId1')) + `<xdr:absoluteAnchor><xdr:pos x="-2147483648" y="0"/>${EXT}${PIC('rId1')}</xdr:absoluteAnchor>` + oneCell(corner('from', 1, 2, '--1', 0), EXT, PIC('rId1')));
    expect(far).toMatchObject({ objects: [], rest: 3 });
  });

  it('knows an anchor by its namespace, not by its prefix: any prefix of the drawing namespace (and the strict one) is an anchor, one of another namespace is not', () => {
    const body = (p: string): string => `<${p}:from><${p}:col>1</${p}:col><${p}:colOff>0</${p}:colOff><${p}:row>1</${p}:row><${p}:rowOff>0</${p}:rowOff></${p}:from><${p}:ext cx="5" cy="5"/><xdr:sp><xdr:nvSpPr><xdr:cNvPr id="1" name="S"/></xdr:nvSpPr></xdr:sp>`;
    const other = `<foo:oneCellAnchor xmlns:foo="urn:x">${body('foo')}</foo:oneCellAnchor>`;
    const same = `<foo:oneCellAnchor xmlns:foo="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing">${body('foo')}</foo:oneCellAnchor>`;
    const strict = `<s:oneCellAnchor xmlns:s="http://purl.oclc.org/ooxml/drawingml/spreadsheetDrawing">${body('s')}</s:oneCellAnchor>`;
    const r = read(other + same + strict);
    expect(r.objects).toHaveLength(2);
    expect(r.objects[0].spans.from?.tag).toBe('foo:from');
    expect(r.rest).toBe(0);
    // a block of another namespace is not markup compatibility, and an anchor in its Choice is not read
    const fakeBlock = `<foo:AlternateContent xmlns:foo="urn:x"><foo:Choice>${twoCell(corner('from', 0, 0), corner('to', 1, 1), CHART('rId2'))}</foo:Choice></foo:AlternateContent>`;
    expect(read(fakeBlock)).toMatchObject({ objects: [], rest: 0 });
  });

  it('never reads an anchor inside another anchor’s content as one, and does not model the anchor that holds it; an element that is not an anchor at the top is ignored', () => {
    const nested = oneCell(corner('from', 0, 0), EXT, `<xdr:grpSp><xdr:nvGrpSpPr><xdr:cNvPr id="1" name="G"/></xdr:nvGrpSpPr>${oneCell(corner('from', 5, 5), EXT, PIC('rId1'))}</xdr:grpSp>`);
    const r = read(nested + '<xdr:something><xdr:oneCellAnchor/></xdr:something>');
    expect(r.objects).toHaveLength(0);
    expect(r.rest).toBe(1);
  });

  it('does not model an anchor that holds another anchor element or a second from or to: a span written over it would not be one corner of one anchor, so the anchor stays as the file has it and is counted as not read', () => {
    const inner = twoCell(corner('from', 1, 1), corner('to', 2, 2), PIC('rId1'));
    const nested = twoCell(corner('from', 3, 3), corner('to', 4, 4), `${oneCell(corner('from', 5, 5), EXT, PIC('rId1'))}<xdr:clientData/>`);
    const twoFroms = twoCell(`${corner('from', 6, 6)}${corner('from', 7, 7)}`, corner('to', 8, 8), PIC('rId1'));
    const twoTos = twoCell(corner('from', 6, 6), `${corner('to', 7, 7)}${corner('to', 8, 8)}`, PIC('rId1'));
    const r = read(`${inner}${nested}${twoFroms}${twoTos}${inner}`);
    expect(r.objects.map((o) => o.from?.col)).toEqual([1, 1]);
    expect(r.rest).toBe(3);
    // (a one-cell anchor with a second from is not read either)
    expect(read(oneCell(`${corner('from', 1, 1)}${corner('from', 2, 2)}`, EXT, PIC('rId1')))).toMatchObject({ objects: [], rest: 1 });
  });

  it('reads nothing of markup that is not balanced, and counts what it had found as not read', () => {
    const r = readDrawing(`<xdr:wsDr ${XDR}>${oneCell(corner('from', 0, 0), EXT, PIC('rId1'))}<xdr:oneCellAnchor>${corner('from', 1, 1)}</xdr:wsDr>`, 'd', rels, 10);
    expect(r.objects).toEqual([]);
    expect(r.rest).toBe(2);
    const closed = readDrawing(`<xdr:wsDr ${XDR}>${oneCell(corner('from', 0, 0), EXT, PIC('rId1'))}</xdr:other>`, 'd', rels, 10);
    expect(closed).toEqual({ objects: [], rest: 1, overRoom: 0 });
  });

  it('ignores an editAs that is not one of the three values', () => {
    expect(read(twoCell(corner('from', 0, 0), corner('to', 1, 1), PIC('rId1'), ' editAs="sideways"')).objects[0].editAs).toBeUndefined();
    expect(read(twoCell(corner('from', 0, 0), corner('to', 1, 1), PIC('rId1'), ' editAs="absolute"')).objects[0].editAs).toBe('absolute');
  });

  it('reads the text of a corner value however it is spread, and ignores text elsewhere in the anchor', () => {
    const odd = '<xdr:from><xdr:col> 2 </xdr:col>junk<xdr:colOff>0</xdr:colOff><xdr:row>3<!-- c --></xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>';
    const r = read(twoCell(odd, corner('to', 3, 4), PIC('rId1')));
    expect(r.objects[0].from).toEqual({ col: 2, row: 3, colOff: 0, rowOff: 0 });
    const long = read(oneCell(`<xdr:from><xdr:col>${'1'.repeat(40)}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>0</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>`, EXT, PIC('rId1')));
    expect(long.objects).toEqual([]);
  });
});
