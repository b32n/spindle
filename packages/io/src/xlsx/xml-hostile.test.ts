import { mkdtempSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join, resolve } from 'node:path';
import { runChild, SURVIVED, survived } from './read/hostile/child';
import { NS_X14, parseXml, type XmlElement } from './xml';

// The parsed tree keeps no namespace map: an element with a `Requires` attribute (an `mc:Choice`) holds one flag, whatever the part declares
// (review round 10: a map copy per such element, with 1,500 declarations above it, kept 181 MB alive for a 115 KB part).

const MC = 'http://schemas.openxmlformats.org/markup-compatibility/2006';
const PROBE = resolve(__dirname, 'read/hostile/xml-probe.ts');

/** `declared` prefixes on the root, then `count` children each with a `Requires` attribute and a declaration of their own (a fresh map for each in the old reader). */
const hostile = (declared: number, count: number): string => {
  const decls = Array.from({ length: declared }, (_, i) => ` xmlns:p${i}="urn:p${i}"`).join('');
  return `<root${decls}>${'<c Requires="x" xmlns:a="b"/>'.repeat(count)}</root>`;
};

describe('a Requires attribute retains no namespace scope', () => {
  it('stores a flag and no map: x14 only where every prefix named stands for the x14 namespace there', () => {
    const root = parseXml(
      `<r xmlns:z="${NS_X14}" xmlns:q="urn:q"><c Requires="z"/><c Requires="z q"/><c Requires="nope"/><c Requires=""/><c/><c Requires="z" xmlns:z="urn:other"/></r>`,
    ) as XmlElement;
    expect(root.children.map((c) => c.x14)).toEqual([true, undefined, undefined, undefined, undefined, undefined]);
    for (const c of root.children) expect(Object.keys(c).sort()).toEqual(c.x14 ? ['attrs', 'children', 'name', 'ns', 'text', 'x14'] : ['attrs', 'children', 'name', 'ns', 'text']);
    expect(root.x14).toBeUndefined();
  });

  it('holds nothing per declaration: the reviewer shape (1,500 declarations, 3,000 elements) gives each element the same keys as with none', () => {
    const root = parseXml(hostile(1500, 3000)) as XmlElement;
    expect(root.children).toHaveLength(3000);
    for (const c of root.children) {
      expect(c.x14).toBeUndefined();
      expect(Object.keys(c)).toEqual(['name', 'ns', 'attrs', 'text', 'children']);
    }
  });

  it('in a child process with a 96 MB heap, the same shape is parsed and walked (the map copies took 181 MB)', () => {
    const dir = mkdtempSync(join(tmpdir(), 'xml-hostile-'));
    try {
      const file = join(dir, 'part.xml');
      writeFileSync(file, hostile(1500, 3000));
      const run = runChild<{ elements: number; x14: number; maxKeys: number }>(PROBE, [file], { heapMb: 96, timeoutMs: 60_000 });
      expect(survived(run)).toEqual(SURVIVED);
      expect(run.out).toEqual({ elements: 3001, x14: 0, maxKeys: 5 });
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  }, 120_000);

  it('keeps the flag where it is true, bounded by the Requires value', () => {
    const root = parseXml(`<r xmlns:m="${MC}" xmlns:z="${NS_X14}"><m:Choice Requires="z"/></r>`) as XmlElement;
    expect(root.children[0]).toMatchObject({ name: 'Choice', ns: 'mc', x14: true });
  });
});
