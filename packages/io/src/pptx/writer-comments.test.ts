import type { PptxCommentThread, PptxElement } from '@b32nio/spindle-shared/export/pptx';
import { guidOf, ModernAuthors, modernCommentsXml } from './writer-comments';

// The pieces of the modern comments writer: the GUIDs it makes, the authors part, and the mark of each kind of element (the export itself is in writer-elements.test.ts).

describe('guidOf', () => {
  it('is a version 4 GUID in upper case, the same for the same text and another for another', () => {
    const a = guidOf('a');
    expect(a).toMatch(/^\{[0-9A-F]{8}-[0-9A-F]{4}-4[0-9A-F]{3}-8[0-9A-F]{3}-[0-9A-F]{12}\}$/);
    expect(guidOf('a')).toBe(a);
    expect(guidOf('b')).not.toBe(a);
    expect(guidOf('')).toMatch(/^\{[0-9A-F-]{36}\}$/);
    const many = new Set(Array.from({ length: 2000 }, (_, i) => guidOf(`cm:${i}:x`)));
    expect(many.size).toBe(2000);
    // (the 128 bits are four different hashes, not one repeated)
    for (const seed of ['a', 'cm:0:x', 'author:0:Ana\u0000']) {
      const hex = guidOf(seed).replace(/[^0-9A-F]/g, '');
      expect(new Set([hex.slice(0, 8), hex.slice(8, 16), hex.slice(16, 24), hex.slice(24, 32)]).size).toBe(4);
    }
  });
});

describe('ModernAuthors', () => {
  it('gives a name with its initials one id, another pair another, in order of first use, and writes the part', () => {
    const authors = new ModernAuthors();
    expect(authors.size).toBe(0);
    const ana = authors.idOf('Ana', 'AB');
    expect(authors.idOf('Ana', 'AB')).toBe(ana);
    const plain = authors.idOf('Ana', undefined);
    const other = authors.idOf('Ana', 'XY');
    expect(new Set([ana, plain, other]).size).toBe(3);
    expect(authors.size).toBe(3);
    const xml = authors.xml();
    expect(xml).toContain(`<p188:author id="${ana}" name="Ana" initials="AB" userId="Ana" providerId="None"/>`);
    expect(xml).toContain(`<p188:author id="${plain}" name="Ana" userId="Ana" providerId="None"/>`);
    expect(xml.indexOf(ana) < xml.indexOf(plain) && xml.indexOf(plain) < xml.indexOf(other)).toBe(true);
  });

  it('escapes what an author is called', () => {
    const authors = new ModernAuthors();
    authors.idOf('A "<b>" & \u0001c', 'x"');
    expect(authors.xml()).toContain('name="A &quot;&lt;b&gt;&quot; &amp; c" initials="x&quot;" userId="A &quot;&lt;b&gt;&quot; &amp; c"');
  });
});

describe('modernCommentsXml: the status, the order and the times', () => {
  const slide = { sldId: '256', pptxId: '256', anchorOf: () => undefined };
  const thread = (over: Partial<PptxCommentThread>): PptxCommentThread => ({ id: '256-{00000000-0000-4000-8000-0000000000C1}', format: 'modern', anchor: { kind: 'slide' }, comments: [{ author: 'A', body: 'b' }], ...over });

  it('writes status="resolved" for a resolved thread only: an open one, and one that says it is not resolved, have none', () => {
    const xml = modernCommentsXml([thread({ resolved: true }), thread({ resolved: false }), thread({})], slide, new ModernAuthors()).xml;
    expect(xml.match(/status="resolved"/g)).toHaveLength(1);
    expect(xml).toContain('authorId="{');
    expect(xml.indexOf('status="resolved"')).toBeLessThan(xml.indexOf('</p188:cm>'));
  });

  it('writes nothing for a thread with no comment, and does not number its id', () => {
    const empty = thread({ id: '256-{00000000-0000-4000-8000-0000000000CB}', comments: [] });
    const out = modernCommentsXml([empty, thread({})], slide, new ModernAuthors());
    expect(out.xml.match(/<p188:cm /g)).toHaveLength(1);
    expect(out.xml).toContain('<p188:cm id="{00000000-0000-4000-8000-0000000000C1}"');
    expect(modernCommentsXml([empty], slide, new ModernAuthors()).xml).not.toContain('<p188:cm ');
  });

  it('writes the time of a comment as the file does (UTC, no zone, no Z), and none when the comment has none', () => {
    const xml = modernCommentsXml([thread({ comments: [{ author: 'A', body: 'b', createdAt: '2026-01-15T09:00:00.000Z' }, { author: 'B', body: 'c', createdAt: '2026-01-16T09:00:00.000Z' }, { author: 'B', body: 'd' }] })], slide, new ModernAuthors()).xml;
    expect(xml.match(/created="[^"]*"/g)).toEqual(['created="2026-01-15T09:00:00.000"', 'created="2026-01-16T09:00:00.000"']);
  });
});

describe('modernCommentsXml: the mark of the shape a thread is anchored to', () => {
  const elements: Record<string, PptxElement> = {
    sp: { kind: 'shape', pptxId: '1', name: 's' },
    pic: { kind: 'picture', pptxId: '2', name: 'p', mime: 'image/png' } as PptxElement,
    cxn: { kind: 'connector', pptxId: '3', name: 'c' } as PptxElement,
    grp: { kind: 'group', pptxId: '4', name: 'g', children: [] },
    table: { kind: 'table', pptxId: '5', name: 't', columns: [], rows: [] } as PptxElement,
    ink: { kind: 'opaque', opaqueKind: 'ink', pptxId: '6', name: 'i', parts: [] },
    ole: { kind: 'opaque', opaqueKind: 'ole', pptxId: '7', name: 'o', parts: [], props: { picture: 'emf' } },
    chart: { kind: 'opaque', opaqueKind: 'chart', pptxId: '8', name: 'c', parts: [] },
    media: { kind: 'opaque', opaqueKind: 'media', pptxId: '9', name: 'm', parts: [] },
  };
  it.each([
    ['sp', 'spMk'],
    ['pic', 'picMk'],
    ['cxn', 'cxnSpMk'],
    ['grp', 'grpSpMk'],
    ['table', 'graphicFrameMk'],
    ['ink', 'inkMk'],
    ['ole', 'picMk'],
    ['chart', 'graphicFrameMk'],
    ['media', 'graphicFrameMk'],
  ])('%s is %s, with the id the slide gives it', (key, mark) => {
    const element = elements[key];
    const thread: PptxCommentThread = { id: '256-x', format: 'modern', anchor: { kind: 'element', pptxId: element.pptxId }, comments: [{ author: 'A', body: 'b' }] };
    const { xml, unanchored } = modernCommentsXml([thread], { sldId: '256', pptxId: '256', anchorOf: () => ({ id: 41, element }) }, new ModernAuthors());
    expect(xml).toContain(`<ac:${mark} id="41"/>`);
    expect(unanchored).toBe(0);
  });

  it('anchors to the slide, and counts it, when the slide does not write the shape; a thread with no position counts none', () => {
    const t = (pptxId: string, position?: { x: number; y: number }): PptxCommentThread => ({ id: '256-x', format: 'modern', anchor: { kind: 'element', pptxId }, ...(position ? { position } : {}), comments: [{ author: 'A', body: 'b' }] });
    const out = modernCommentsXml([t('1'), t('2', { x: 1, y: 2 })], { sldId: '300', pptxId: '256', anchorOf: () => undefined }, new ModernAuthors());
    expect(out.unanchored).toBe(2);
    expect(out.positioned).toBe(1);
    expect(out.xml).not.toContain('ac:deMkLst');
    expect(out.xml.match(/<pc:sldMk cId="0" sldId="300"\/>/g)).toHaveLength(2);
  });
});
