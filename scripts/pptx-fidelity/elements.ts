/**
 * The element mapping check (launch row L13: "element mapping >= 95% editable or opaque"). The source side is counted from the
 * slide parts of the package by a small walker of its own, not by the reader, so a reader bug cannot hide itself; the model side
 * is read from the imported presentation. Slides only: layouts, masters and notes pages are not slide elements and are not counted.
 *
 * What one source element is (the rule is the model's, written down here once):
 * - every `p:sp`, `p:pic`, `p:cxnSp`, `p:graphicFrame`, `p:grpSp` and `p:contentPart` that is a child of the shape tree
 *   (`p:spTree`) or of a group, at any depth, is one element;
 * - a group is one element and so is each element it holds (the model has the group and its children);
 * - `mc:AlternateContent` is not an element: the branch the reader takes is walked in its place, so the content counts once. The
 *   branch is the `mc:Choice`, except for a Choice that requires the `a14` math extension when a `mc:Fallback` exists (the Fallback then).
 *   That is the branch the reader's own tree walk takes, so for the choice of branch this count is not independent of the reader (a Choice
 *   that PowerPoint would skip for its Fallback is counted as the reader reads it); `alternate` counts the blocks, so the weight is visible;
 * - a `p:graphicFrame` is a table, a chart, a SmartArt diagram, an OLE object (by the URI of its `a:graphicData`) or `graphicFrameOther`
 *   (any other content): the last is never kept by the reader, so it is always unmapped.
 *
 * What the model holds for it: editable = an element of the kind itself (`shape`, `connector`, `group`, `table`, and a `picture` for
 * a `p:pic`); opaque = a kept `opaque` element (a chart, SmartArt, OLE object, media clip, ink or an image the editor does not draw), which a
 * `p:pic`, a chart, SmartArt, OLE or `p:contentPart` may become. The match is per slide (found by part name) by the counts of each
 * element kind, not per element: a dropped shape and an invented one of the same kind on a slide balance. The pool of `p:pic` and the
 * opaque frames is mapped against the model's `picture` and `opaque` elements together, so a picture counts as editable or opaque
 * interchangeably. Anything the model has fewer of than the source is unmapped, by the source kind.
 */
import type { OoxmlParts } from '../fidelity-core/ooxml-package';
import type { Json } from '../fidelity-core/types';

export type SourceKind =
  | 'shape'
  | 'picture'
  | 'connector'
  | 'group'
  | 'table'
  | 'chart'
  | 'smartArt'
  | 'ole'
  | 'contentPart'
  | 'graphicFrameOther';

export interface ElementMapping {
  /** Elements in the source slides. */
  source: number;
  /** Source elements the model holds as an element of the same kind. */
  editable: number;
  /** Source elements the model holds as a kept opaque element. */
  opaque: number;
  /** Source elements the model holds neither way, by source kind. */
  unmapped: Partial<Record<SourceKind, number>>;
  /** Model elements beyond the source's count (an invented element); not part of the share. */
  extra: number;
  /** The `mc:AlternateContent` blocks walked in the slides, and how many of them have a `mc:Fallback`. */
  alternate: { blocks: number; withFallback: number };
}

const SLIDE = /^ppt\/slides\/slide\d+\.xml$/;
const TAG = /<(\/?)(?:[\w.-]+:)?([A-Za-z_][\w.-]*)((?:"[^"]*"|'[^']*'|[^>"'])*?)(\/?)>|<!--[\s\S]*?-->|<!\[CDATA\[[\s\S]*?\]\]>/g;
const LEAF: Record<string, SourceKind> = { sp: 'shape', pic: 'picture', cxnSp: 'connector', grpSp: 'group', graphicFrame: 'graphicFrameOther', contentPart: 'contentPart' };

interface Node {
  name: string;
  attrs: string;
  children: Node[];
}

/** The element tree of a part by local names (text is ignored); a close tag with no open one is skipped and a tag left open closes at the end. */
function parse(xml: string): Node {
  const root: Node = { name: '', attrs: '', children: [] };
  const stack: Node[] = [root];
  TAG.lastIndex = 0;
  for (let m = TAG.exec(xml); m; m = TAG.exec(xml)) {
    const name = m[2];
    if (name === undefined) continue;
    if (m[1] === '/') {
      // the open element it closes: the top one for well-formed markup, so a deep nesting stays linear
      let at = stack.length - 1;
      while (at > 0 && stack[at].name !== name) at--;
      if (at > 0) stack.length = at;
      continue;
    }
    const node: Node = { name, attrs: m[3], children: [] };
    stack[stack.length - 1].children.push(node);
    if (m[4] !== '/') stack.push(node);
  }
  return root;
}

const child = (n: Node | undefined, name: string): Node | undefined => n?.children.find((c) => c.name === name);
const attr = (n: Node, name: string): string | undefined => new RegExp(`\\b${name}\\s*=\\s*(?:"([^"]*)"|'([^']*)')`).exec(n.attrs)?.slice(1).find((v) => v !== undefined);

/** The kind of a `p:graphicFrame` by the URI of its graphic data. */
function frameKind(frame: Node): SourceKind {
  const data = child(child(frame, 'graphic'), 'graphicData');
  const uri = (data && attr(data, 'uri')) ?? '';
  if (/chart/i.test(uri)) return 'chart';
  if (/\/diagram$/i.test(uri)) return 'smartArt';
  if (/\/ole$/i.test(uri)) return 'ole';
  if (/\/table$/i.test(uri)) return 'table';
  return 'graphicFrameOther';
}

/** The branch of alternate content that is walked: the Choice, or the Fallback for a Choice that requires the `a14` math extension. */
function branchOf(alt: Node): Node | undefined {
  const choice = child(alt, 'Choice');
  const fallback = child(alt, 'Fallback');
  return choice && !(fallback && /\ba14\b/.test(attr(choice, 'Requires') ?? '')) ? choice : fallback;
}

/** The kinds of the elements of one slide part, in document order of discovery; the alternate content blocks met are added to `alternate`. */
export function sourceElements(xml: string, alternate = { blocks: 0, withFallback: 0 }): SourceKind[] {
  const out: SourceKind[] = [];
  const tree = child(child(parse(xml).children[0], 'cSld'), 'spTree');
  const containers: Node[] = tree ? [tree] : [];
  for (let c = containers.pop(); c; c = containers.pop()) {
    for (const e of c.children) {
      if (e.name === 'AlternateContent') {
        alternate.blocks++;
        if (child(e, 'Fallback')) alternate.withFallback++;
        const branch = branchOf(e);
        if (branch) containers.push(branch);
      } else if (e.name in LEAF) {
        out.push(e.name === 'graphicFrame' ? frameKind(e) : LEAF[e.name]);
        if (e.name === 'grpSp') containers.push(e);
      }
    }
  }
  return out;
}

type ModelKind = 'shape' | 'picture' | 'connector' | 'group' | 'table' | 'opaque';

/** The count of each kind of element a list of model elements holds, groups followed at any depth. */
export function modelElementCounts(elements: unknown): Partial<Record<ModelKind, number>> {
  const counts: Partial<Record<ModelKind, number>> = {};
  const lists: unknown[] = [elements];
  for (let list = lists.pop(); list !== undefined; list = lists.pop()) {
    if (!Array.isArray(list)) continue;
    for (const e of list as Array<{ kind?: string; children?: unknown }>) {
      const kind = e?.kind as ModelKind | undefined;
      if (kind === undefined) continue;
      counts[kind] = (counts[kind] ?? 0) + 1;
      if (kind === 'group') lists.push(e.children);
    }
  }
  return counts;
}

const EXACT: Array<[SourceKind, ModelKind]> = [
  ['shape', 'shape'],
  ['connector', 'connector'],
  ['group', 'group'],
  ['table', 'table'],
];
/** The sources that may become a `picture` or an `opaque` element, in the order the model's elements are given to them. */
const POOL: SourceKind[] = ['picture', 'chart', 'smartArt', 'ole', 'contentPart'];

/** One slide: the source kinds against the model's counts. */
function mapSlide(source: SourceKind[], held: Partial<Record<ModelKind, number>>, into: ElementMapping): void {
  const n = (k: SourceKind): number => source.filter((s) => s === k).length;
  const unmap = (k: SourceKind, count: number): void => {
    if (count > 0) into.unmapped[k] = (into.unmapped[k] ?? 0) + count;
  };
  into.source += source.length;
  for (const [src, model] of EXACT) {
    const mapped = Math.min(n(src), held[model] ?? 0);
    into.editable += mapped;
    into.extra += (held[model] ?? 0) - mapped;
    unmap(src, n(src) - mapped);
  }
  let pictures = held.picture ?? 0;
  let opaque = held.opaque ?? 0;
  for (const src of POOL) {
    let left = n(src);
    // a picture first becomes a model picture (editable); every kind then becomes an opaque element
    const asPicture = src === 'picture' ? Math.min(left, pictures) : 0;
    pictures -= asPicture;
    left -= asPicture;
    const asOpaque = Math.min(left, opaque);
    opaque -= asOpaque;
    left -= asOpaque;
    into.editable += asPicture;
    into.opaque += asOpaque;
    unmap(src, left);
  }
  into.extra += pictures + opaque;
  unmap('graphicFrameOther', n('graphicFrameOther'));
}

/**
 * The mapping of a package against its model (`null`: no model, as for a file the importer refuses: every source element is
 * then unmapped and the caller leaves the file out of the share). Slides are matched by part name; a source slide the model lacks has
 * nothing mapped.
 */
export function elementMapping(parts: OoxmlParts, model: Json | null): ElementMapping {
  const mapping: ElementMapping = { source: 0, editable: 0, opaque: 0, unmapped: {}, extra: 0, alternate: { blocks: 0, withFallback: 0 } };
  const slides = new Map<string, unknown>();
  for (const s of ((model as { slides?: unknown[] } | null)?.slides ?? []) as Array<{ partName?: string; elements?: unknown }>)
    if (s?.partName) slides.set(s.partName, s.elements);
  for (const name of Object.keys(parts.xml).sort())
    if (SLIDE.test(name)) mapSlide(sourceElements(parts.xml[name], mapping.alternate), modelElementCounts(slides.get(name)), mapping);
  return mapping;
}
