import type { PptxCommentThread, PptxElement } from '@b32nio/spindle-shared/export/pptx';
import { attrs, esc, XML_DECLARATION } from './writer-xml';

// Comments (plan K13), in the legacy format: `ppt/commentAuthors.xml` and one `ppt/comments/commentN.xml` per slide with threads.
// A reply is a comment with the `p15:parentCm` threading extension, as PowerPoint 2013 writes them. The inverse of `readThreads` for legacy comments.
// Modern comments are written as modern ones: `ppt/authors.xml` (`p188:authorLst`) and one `ppt/comments/modernComment_<slide id>_<creation id>.xml`
// (`p188:cmLst`) per slide, each `p188:cm` with its anchor (the slide, or the shape by its id), its status, its replies and its text, as the
// inverse of `readThreads` for modern comments.

export const NS_P15 = 'http://schemas.microsoft.com/office/powerpoint/2012/main';
const THREADING_EXT = '{C676402C-5697-4E1C-873F-D02D1690AC5C}';
/** Legacy positions are in 1/576 inch; a px is 1/96 inch. */
const LEGACY_PER_PX = 6;

/** The authors of a deck's comments, numbered in the order they first comment. */
export class CommentAuthors {
  private readonly list: { name: string; initials: string; last: number }[] = [];
  private readonly byKey = new Map<string, number>();
  /** The id of the author, adding them on first use, and the next comment index they have. */
  next(name: string, initials: string | undefined): { author: number; idx: number } {
    const key = `${name}\u0000${initials ?? ''}`;
    let author = this.byKey.get(key);
    if (author === undefined) {
      author = this.list.length;
      this.list.push({ name, initials: initials ?? '', last: 0 });
      this.byKey.set(key, author);
    }
    return { author, idx: ++this.list[author].last };
  }
  xml(): string {
    const items = this.list.map((a, i) => `<p:cmAuthor${attrs({ id: i, name: a.name, initials: a.initials, lastIdx: a.last, clrIdx: i })}/>`).join('');
    return `${XML_DECLARATION}<p:cmAuthorLst xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">${items}</p:cmAuthorLst>`;
  }
}

/** `dt` of a comment: the UTC time without a zone, the way the files write it (the reader takes a zoneless time as UTC). */
const stamp = (iso: string | undefined): string | undefined => (iso !== undefined ? iso.replace(/Z$/, '') : undefined);

/** `ppt/comments/commentN.xml` for the threads of one slide. */
export function commentsXml(threads: PptxCommentThread[], authors: CommentAuthors): string {
  const items: string[] = [];
  for (const thread of threads) {
    const pos = `<p:pos x="${Math.round((thread.position?.x ?? 0) * LEGACY_PER_PX)}" y="${Math.round((thread.position?.y ?? 0) * LEGACY_PER_PX)}"/>`;
    let root: { author: number; idx: number } | undefined;
    for (const c of thread.comments) {
      const at = authors.next(c.author, c.initials);
      root ??= at;
      const threading = at === root ? '' : `<p:extLst><p:ext uri="${THREADING_EXT}"><p15:threadingInfo xmlns:p15="${NS_P15}" timeZoneBias="0"><p15:parentCm authorId="${root.author}" idx="${root.idx}"/></p15:threadingInfo></p:ext></p:extLst>`;
      items.push(`<p:cm${attrs({ authorId: at.author, dt: stamp(c.createdAt), idx: at.idx })}>${pos}<p:text>${esc(c.body)}</p:text>${threading}</p:cm>`);
    }
  }
  return `${XML_DECLARATION}<p:cmLst xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">${items.join('')}</p:cmLst>`;
}

export const NS_P188 = 'http://schemas.microsoft.com/office/powerpoint/2018/8/main';
const NS_PC = 'http://schemas.microsoft.com/office/powerpoint/2013/main/command';
const NS_AC = 'http://schemas.microsoft.com/office/drawing/2013/main/command';
const GUID = /^\{[0-9A-F]{8}-[0-9A-F]{4}-[0-9A-F]{4}-[0-9A-F]{4}-[0-9A-F]{12}\}$/i;

/** A GUID made from a text, the same every time (the package carries no clock or random number): the 128 bits are four FNV-1a hashes of it, as a version 4 GUID. */
export function guidOf(seed: string): string {
  const words: number[] = [];
  for (let salt = 0; salt < 4; salt++) {
    let h = (0x811c9dc5 ^ (salt * 0x9e3779b1)) >>> 0;
    for (let i = 0; i < seed.length; i++) h = Math.imul(h ^ seed.charCodeAt(i), 0x01000193) >>> 0;
    words.push(h);
  }
  const hex = words.map((w) => w.toString(16).padStart(8, '0')).join('');
  return `{${hex.slice(0, 8)}-${hex.slice(8, 12)}-4${hex.slice(13, 16)}-8${hex.slice(17, 20)}-${hex.slice(20, 32)}}`.toUpperCase();
}

/** The authors of a deck's modern comments: a GUID for each name with its initials (`ppt/authors.xml`), in the order they first comment. */
export class ModernAuthors {
  private readonly list: { id: string; name: string; initials: string }[] = [];
  private readonly byKey = new Map<string, string>();
  /** The GUID of the author, adding them on first use. */
  idOf(name: string, initials: string | undefined): string {
    const key = `${name}\u0000${initials ?? ''}`;
    let id = this.byKey.get(key);
    if (id === undefined) {
      // (the number of authors so far is in the text hashed, so no two authors share an id)
      id = guidOf(`author:${this.list.length}:${key}`);
      this.list.push({ id, name, initials: initials ?? '' });
      this.byKey.set(key, id);
    }
    return id;
  }
  get size(): number {
    return this.list.length;
  }
  xml(): string {
    const items = this.list.map((a) => `<p188:author${attrs({ id: a.id, name: a.name, initials: a.initials || undefined, userId: a.name, providerId: 'None' })}/>`).join('');
    return `${XML_DECLARATION}<p188:authorLst xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p188="${NS_P188}">${items}</p188:authorLst>`;
  }
}

/** The `*Mk` element that marks a shape of the slide: its kind and its id (the creation id of a shape is not one the editor keeps). */
function markOf(element: PptxElement): string {
  switch (element.kind) {
    case 'shape':
      return 'spMk';
    case 'picture':
      return 'picMk';
    case 'connector':
      return 'cxnSpMk';
    case 'group':
      return 'grpSpMk';
    case 'opaque':
      return element.opaqueKind === 'ink' ? 'inkMk' : element.props?.picture !== undefined ? 'picMk' : 'graphicFrameMk';
    default:
      return 'graphicFrameMk';
  }
}

const modernBody = (text: string): string =>
  `<p188:txBody><a:bodyPr/><a:lstStyle/>${text
    .split('\n')
    .map((line) => (line === '' ? '<a:p><a:endParaRPr lang="en-US"/></a:p>' : `<a:p><a:r><a:rPr lang="en-US"/><a:t>${esc(line)}</a:t></a:r></a:p>`))
    .join('')}</p188:txBody>`;

/**
 * What a slide's modern threads are written with: its id in the file, the id the model gave it (the prefix of its threads' ids), and the element a thread was anchored to
 * as it is written (`anchorOf` takes the element's `pptxId` of the model: its id in the file and the element, `undefined` for one the slide does not write).
 */
export interface ModernSlide {
  sldId: string;
  pptxId: string;
  anchorOf: (pptxId: string) => { id: number; element: PptxElement } | undefined;
}

/**
 * `ppt/comments/modernComment_*.xml` for the modern threads of one slide, and how many threads had a position the format has no place for (`positioned`) and how many were anchored to
 * a shape the slide does not write, so are anchored to the slide (`unanchored`). The id of a thread is the one the
 * file gave its `p188:cm` (the model's id is the slide's id, a hyphen and that) when it is a GUID, else made from the model's id. A reply is written with an id made from its thread's.
 * `status` is `resolved` for a resolved thread (`closed` is read as resolved too). A comment with no time has no `created` (the model has none to write).
 */
export function modernCommentsXml(threads: PptxCommentThread[], slide: ModernSlide, authors: ModernAuthors): { xml: string; positioned: number; unanchored: number } {
  const items: string[] = [];
  const used = new Set<string>();
  let positioned = 0;
  let unanchored = 0;
  const prefix = `${slide.pptxId}-`;
  const sldMk = `<pc:docMk/><pc:sldMk cId="0" sldId="${esc(slide.sldId)}"/>`;
  for (const thread of threads.filter((t) => t.comments.length > 0)) {
    if (thread.position !== undefined) positioned++;
    const own = thread.id.startsWith(prefix) ? thread.id.slice(prefix.length) : '';
    // (the number of threads so far is in the text hashed, so a repeated id of the model still gets an id of its own)
    const id = GUID.test(own) && !used.has(own.toUpperCase()) ? own : guidOf(`cm:${used.size}:${thread.id}`);
    used.add(id.toUpperCase());
    const [first, ...rest] = thread.comments;
    const shape = thread.anchor.kind === 'element' ? slide.anchorOf(thread.anchor.pptxId) : undefined;
    if (thread.anchor.kind === 'element' && shape === undefined) unanchored++;
    const anchor =
      shape === undefined
        ? `<pc:sldMkLst xmlns:pc="${NS_PC}">${sldMk}</pc:sldMkLst>`
        : `<ac:deMkLst xmlns:pc="${NS_PC}" xmlns:ac="${NS_AC}">${sldMk}<ac:${markOf(shape.element)}${attrs({ id: shape.id })}/></ac:deMkLst>`;
    // (the first comment's author is written first: the authors are numbered in the order the comments are)
    const firstAuthor = authors.idOf(first.author, first.initials);
    const replies = rest
      .map((c, i) => `<p188:reply${attrs({ id: guidOf(`reply:${id}:${i}`), authorId: authors.idOf(c.author, c.initials), created: stamp(c.createdAt) })}>${modernBody(c.body)}</p188:reply>`)
      .join('');
    items.push(
      `<p188:cm${attrs({ id, authorId: firstAuthor, status: thread.resolved === true ? 'resolved' : undefined, created: stamp(first.createdAt) })}>${anchor}${replies === '' ? '' : `<p188:replyLst>${replies}</p188:replyLst>`}${modernBody(first.body)}</p188:cm>`,
    );
  }
  return {
    xml: `${XML_DECLARATION}<p188:cmLst xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p188="${NS_P188}">${items.join('')}</p188:cmLst>`,
    positioned,
    unanchored,
  };
}
