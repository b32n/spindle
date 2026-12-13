/**
 * The licence audit of the runtime dependencies of the published packages (launch-bar row L20; method in documentation/dependency-licences.md):
 * every package `npm ls --omit=dev --all --long --json` finds under a published workspace, with the licence its own package.json gives.
 */
import { readFileSync, readdirSync } from 'node:fs';
import path from 'node:path';

export interface RuntimePackage {
  name: string;
  version: string;
  /** The licence as the package says it; an empty string when it says none. */
  license: string;
}

/** The part of an `npm ls --json --long` node that the audit reads. */
export interface LsNode {
  version?: string;
  license?: string | { type?: string };
  dependencies?: Record<string, LsNode>;
}

export interface PublishedManifest {
  name: string;
  /** `dependencies`, `optionalDependencies` and `peerDependencies` together. */
  dependencies: string[];
}

export type LicenceKind = 'permissive' | 'dual-elected' | 'copyleft-only' | 'unread';

const OWN = '@b32nio/spindle-';
const COPYLEFT = /GPL/i;

const licenceText = (node: LsNode): string =>
  typeof node.license === 'string' ? node.license : (node.license?.type ?? '');

/** The union over the workspaces of the packages below them, one entry for each `name@version`, the repository's own packages left out. */
export function collectRuntime(trees: Array<Record<string, LsNode>>): RuntimePackage[] {
  const seen = new Map<string, RuntimePackage>();
  const walk = (deps: Record<string, LsNode> | undefined): void => {
    for (const [name, node] of Object.entries(deps ?? {})) {
      if (name.startsWith(OWN) || node.version === undefined) continue;
      const key = `${name}@${node.version}`;
      if (!seen.has(key)) seen.set(key, { name, version: node.version, license: licenceText(node) });
      walk(node.dependencies);
    }
  };
  for (const tree of trees) walk(tree);
  return [...seen.values()].sort((a, b) => (a.name + a.version).localeCompare(b.name + b.version));
}

/**
 * `permissive` (no copyleft term), `dual-elected` (an `OR` with a copyleft option and a permissive one: the permissive one is taken),
 * `copyleft-only` (every option is a GPL-family licence), `unread` (no licence given, to be read by hand).
 */
export function classifyLicence(license: string): LicenceKind {
  const options = license
    .replace(/[()]/g, '')
    .split(/\s+OR\s+/i)
    .map((o) => o.trim())
    .filter((o) => o !== '');
  if (options.length === 0) return 'unread';
  const copyleft = options.map((o) => o.split(/\s+AND\s+/i).some((term) => COPYLEFT.test(term)));
  if (copyleft.every(Boolean)) return 'copyleft-only';
  return copyleft.some(Boolean) ? 'dual-elected' : 'permissive';
}

export interface AuditCheck {
  id: 'noCopyleftOnly' | 'allRead' | 'exceljsAbsent' | 'jszipMit' | 'noNewDependency';
  ok: boolean;
  text: string;
}

export interface LicenceAudit {
  packages: number;
  /** Licence text to the number of packages that give it, most common first. */
  byLicence: Array<[string, number]>;
  checks: AuditCheck[];
}

const list = (names: string[]): string => (names.length === 0 ? 'none' : names.join(', '));

/** `baseline`: the package names of the last audit (`scripts/launch/runtime-dependencies.json`). */
export function auditLicences(
  packages: RuntimePackage[],
  published: PublishedManifest[],
  baseline: string[]
): LicenceAudit {
  const counts = new Map<string, number>();
  for (const p of packages) counts.set(p.license || '(none)', (counts.get(p.license || '(none)') ?? 0) + 1);
  const copyleftOnly = packages.filter((p) => classifyLicence(p.license) === 'copyleft-only');
  const unread = packages.filter((p) => classifyLicence(p.license) === 'unread');
  const declaring = published.filter((m) => m.dependencies.includes('exceljs')).map((m) => m.name);
  const inTree = packages.filter((p) => p.name === 'exceljs').map((p) => `${p.name}@${p.version}`);
  const jszip = packages.filter((p) => p.name === 'jszip');
  const jszipMit =
    jszip.length > 0 && jszip.every((p) => /\bMIT\b/.test(p.license) && classifyLicence(p.license) !== 'copyleft-only');
  const names = [...new Set(packages.map((p) => p.name))];
  const added = names.filter((n) => !baseline.includes(n));
  const removed = baseline.filter((n) => !names.includes(n));
  return {
    packages: packages.length,
    byLicence: [...counts].sort((a, b) => b[1] - a[1] || a[0].localeCompare(b[0])),
    checks: [
      {
        id: 'noCopyleftOnly',
        ok: copyleftOnly.length === 0,
        text: `no GPL-only runtime dependency (GPL-only: ${list(copyleftOnly.map((p) => `${p.name}@${p.version}`))})`,
      },
      {
        id: 'allRead',
        ok: unread.length === 0,
        text: `every runtime package gives a licence (without one: ${list(unread.map((p) => `${p.name}@${p.version}`))})`,
      },
      {
        id: 'exceljsAbsent',
        ok: declaring.length === 0 && inTree.length === 0,
        text: `exceljs is in no published package's dependencies (declared by: ${list(declaring)}) and not in the runtime tree (${list(inTree)})`,
      },
      {
        id: 'jszipMit',
        ok: jszipMit,
        text: `jszip ${jszip.map((p) => `${p.version} is "${p.license}"`).join('; ') || 'is not in the runtime tree'}: MIT is among its licences`,
      },
      {
        id: 'noNewDependency',
        ok: added.length === 0,
        text: `no runtime package that the last audit did not have (new: ${list(added)}; gone since: ${list(removed)})`,
      },
    ],
  };
}

/** The published workspaces (not `private`) and what each declares as a dependency. */
export function readPublished(root: string): PublishedManifest[] {
  const out: PublishedManifest[] = [];
  const dir = path.join(root, 'packages');
  for (const entry of readdirSync(dir).sort()) {
    let manifest: Record<string, unknown>;
    try {
      manifest = JSON.parse(readFileSync(path.join(dir, entry, 'package.json'), 'utf8'));
    } catch {
      continue;
    }
    if (manifest.private === true) continue;
    const field = (key: string): string[] => Object.keys((manifest[key] as object | undefined) ?? {});
    out.push({
      name: manifest.name as string,
      dependencies: [...field('dependencies'), ...field('optionalDependencies'), ...field('peerDependencies')],
    });
  }
  return out;
}

/** `npm ls --omit=dev --all --long --json -w <name>` of each published workspace, through `run` (which gives the standard output). */
export function readRuntime(published: PublishedManifest[], run: (args: string[]) => string): RuntimePackage[] {
  const trees = published.map((m) => {
    const json = JSON.parse(run(['ls', '--omit=dev', '--all', '--long', '--json', '-w', m.name])) as {
      dependencies?: Record<string, LsNode>;
    };
    return json.dependencies?.[m.name]?.dependencies ?? {};
  });
  return collectRuntime(trees);
}
