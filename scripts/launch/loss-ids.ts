/**
 * Reconcile the loss ids the code can report with the ids `documentation/import-loss.md` names (plan X10): every id in the code is in the
 * page and every id in the page is in the code. The page writes a long list of ids in a short form (`xlsx.sheet.tabColor`, `.zoom`): a
 * short id is read against the parent of the full id before it in the same line, and against the format's root, and counts for the
 * candidates that exist in the code.
 */
import { readdirSync, readFileSync, statSync } from 'node:fs';
import path from 'node:path';

export const LOSS_DOC_PATH = 'documentation/import-loss.md';
const FORMATS = 'xlsx|pptx|docx|csv';
/** A loss id as the code writes it: a quoted string of a format prefix and dotted words. */
const CODE_ID = new RegExp(`['"\`]((?:${FORMATS})\\.[A-Za-z0-9]+(?:\\.[A-Za-z0-9]+)*)['"\`]`, 'g');
const DOC_TOKEN = new RegExp(
  `(?<![\\w.])((?:${FORMATS})(?:\\.[A-Za-z0-9]+)+)|(?<![\\w.])(\\.[A-Za-z][A-Za-z0-9]*(?:\\.[A-Za-z0-9]+)*)(?![\\w(])`,
  'g'
);

const isSource = (file: string): boolean =>
  /\.(ts|tsx)$/.test(file) && !/\.(test|spec)\.tsx?$/.test(file) && !file.endsWith('.d.ts');

/** The files under `dir` that are product source (no tests, no declarations, no build output). */
export function sourceFiles(dir: string): string[] {
  const out: string[] = [];
  for (const entry of readdirSync(dir).sort()) {
    if (entry === 'node_modules' || entry === 'dist') continue;
    const full = path.join(dir, entry);
    if (statSync(full).isDirectory()) out.push(...sourceFiles(full));
    else if (isSource(full)) out.push(full);
  }
  return out;
}

/** Every loss id written as a string literal in the given sources. */
export function codeIds(texts: string[]): Set<string> {
  const ids = new Set<string>();
  for (const text of texts) for (const m of text.matchAll(CODE_ID)) ids.add(m[1]);
  return ids;
}

/** File extensions that follow a format word in prose (`x.csv`, `a .xlsx.xls`): not ids. */
const EXTENSIONS = new Set(['csv', 'tsv', 'xls', 'xlsb', 'xlsm', 'xml', 'ppt', 'pptm', 'doc', 'docm']);
const isId = (token: string): boolean => !EXTENSIONS.has(token.slice(token.lastIndexOf('.') + 1));

/**
 * The ids the page names, with each short id resolved against the full id before it in the same block (a block ends at a blank line):
 * to the candidates the code knows, or to the nearest parent when none exists.
 */
export function docIds(page: string, known: Set<string>): Set<string> {
  const ids = new Set<string>();
  let last = '';
  for (const line of page.split('\n')) {
    if (line.trim() === '') last = '';
    for (const m of line.matchAll(DOC_TOKEN)) {
      if (m[1] !== undefined) {
        if (!isId(m[1])) continue;
        // `pptx.text.bullets.*` names a family, not an id: it only sets the parent of the short ids after it
        if (!line.startsWith('.*', m.index + m[0].length)) ids.add(m[1]);
        last = m[1];
      } else if (last !== '' && isId(m[2])) {
        const parts = last.split('.');
        const candidates = parts.slice(0, -1).map((_, i) => `${parts.slice(0, i + 1).join('.')}${m[2]}`).reverse();
        const real = candidates.filter((c) => known.has(c));
        for (const id of real.length > 0 ? real : [candidates[0]]) ids.add(id);
        last = real[0] ?? candidates[0];
      }
    }
  }
  return ids;
}

/**
 * Whether a sentence that names `id` (in full or as a short id) says it is gone: the page keeps the names of retired ids, as history.
 * The test is of the sentence, so a sentence that lists several ids and says "gone" clears all of them.
 */
export function isRetired(page: string, id: string): boolean {
  const named = new RegExp(`${id.slice(id.lastIndexOf('.')).replace(/\./g, '\\.')}(?![A-Za-z0-9])`);
  return page.split('\n').some((line) =>
    line.split(/(?<=[.;:])\s|\s\|\s/).some((sentence) => named.test(sentence) && /\b(gone|no longer|any more)\b/.test(sentence))
  );
}

export interface LossReconciliation {
  /** Ids the code reports that the page does not name. */
  missingFromPage: string[];
  /** Ids the page names that the code never reports. */
  missingFromCode: string[];
  codeCount: number;
  pageCount: number;
}

export function reconcileLossIds(sources: string[], page: string): LossReconciliation {
  const code = codeIds(sources);
  const doc = docIds(page, code);
  return {
    missingFromPage: [...code].filter((id) => !doc.has(id)).sort(),
    missingFromCode: [...doc].filter((id) => !code.has(id) && !isRetired(page, id)).sort(),
    codeCount: code.size,
    pageCount: doc.size,
  };
}

/** The product sources of every package of the repository, as text. */
function productSources(root: string): string[] {
  const packages = path.join(root, 'packages');
  return readdirSync(packages)
    .filter((p) => statSync(path.join(packages, p)).isDirectory() && p !== 'node_modules')
    .flatMap((p) => (statSync(path.join(packages, p, 'src'), { throwIfNoEntry: false })?.isDirectory() ? sourceFiles(path.join(packages, p, 'src')) : []))
    .map((f) => readFileSync(f, 'utf8'));
}

/** Read the repository: the product sources of every package and the page. */
export function reconcileRepository(root: string): LossReconciliation {
  return reconcileLossIds(productSources(root), readFileSync(path.join(root, LOSS_DOC_PATH), 'utf8'));
}

/** The loss ids of one format that the product code can report, sorted (the catalogue a per-item check is set against). */
export function formatLossIds(root: string, format: string): string[] {
  return [...codeIds(productSources(root))].filter((id) => id.startsWith(`${format}.`)).sort();
}
