import fs from 'node:fs';
import path from 'node:path';

// `@b32nio/spindle-io/chart` is imported by slides too, which has no use for the XLSX reader: the entry's own source reaches no xlsx code, no zip library and no barrel. The graph of its relative imports is walked (type-only
// imports and tests left out) and every bare import it makes is named.

const SRC = path.resolve(__dirname, '..');
const IMPORT = /^\s*(?:import|export)\s+(type\s+)?[^;]*?from\s+'([^']+)'/gm;

function walk(file: string, seen: Set<string>, bare: Set<string>): void {
  if (seen.has(file)) return;
  seen.add(file);
  const text = fs.readFileSync(file, 'utf8');
  for (const m of text.matchAll(IMPORT)) {
    if (m[1] !== undefined) continue;
    const target = m[2];
    if (!target.startsWith('.')) bare.add(target);
    else walk(fs.existsSync(path.resolve(path.dirname(file), `${target}.ts`)) ? path.resolve(path.dirname(file), `${target}.ts`) : path.resolve(path.dirname(file), target, 'index.ts'), seen, bare);
  }
}

describe('the entry @b32nio/spindle-io/chart', () => {
  it('reaches no xlsx code and imports only the chart entry of shared and the XML parser: no zip library, no barrel', () => {
    const seen = new Set<string>();
    const bare = new Set<string>();
    walk(path.join(SRC, 'chart', 'index.ts'), seen, bare);
    expect([...bare].sort()).toEqual(['@b32nio/spindle-shared/chart', 'fast-xml-parser']);
    const files = [...seen].map((f) => path.relative(SRC, f));
    expect(files.filter((f) => f.startsWith(`xlsx${path.sep}`) && !/^xlsx[\\/](xml|read[\\/]capped)\.ts$/.test(f))).toEqual([]);
  });
});
