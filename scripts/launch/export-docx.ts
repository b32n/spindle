/**
 * Write what Spindle exports for the DOCX corpus into a directory, for the real-application check (D8, launch-bar row L3) and for the local
 * LibreOffice check (`node scripts/fidelity-core/lo-check.mjs <dir>/*.docx`). Each fixture of `fixtures/docx` is read by the built editor
 * (`npm run build` first) and written again with `exportToDocx` as `<dir>/<id>.docx`; a fixture the importer refuses (the edge files) is listed, not written.
 *
 *   npm run launch:export-docx -- <dir>
 */
import { mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import path from 'node:path';

/** The parts of `@b32nio/spindle-docs-core` the export needs. */
export interface DocsCore {
  DocumentImpl: new (id: string, name: string) => unknown;
  importFromDocx(bytes: Uint8Array, document: never): Promise<unknown>;
  exportToDocx(document: never): Promise<{ bytes: Uint8Array; warnings: string[] }>;
}

export interface ExportDocxIo {
  log(line: string): void;
  error(line: string): void;
  readFile(file: string): Uint8Array;
  writeFile(file: string, bytes: Uint8Array): void;
  mkdir(dir: string): void;
  loadCore(): Promise<DocsCore>;
}

export interface ExportResult {
  written: string[];
  /** Fixtures the importer refused, with its message. */
  refused: Array<{ id: string; message: string }>;
  /** The exported files for which the export gave notes: the number of notes. */
  warnings: Record<string, number>;
}

export async function exportCorpus(
  fixtures: Array<{ id: string; filename: string }>,
  core: DocsCore,
  io: Pick<ExportDocxIo, 'readFile' | 'writeFile'>,
  fixtureDir: string,
  outDir: string
): Promise<ExportResult> {
  const result: ExportResult = { written: [], refused: [], warnings: {} };
  for (const { id, filename } of fixtures) {
    const document = new core.DocumentImpl(id, id);
    try {
      await core.importFromDocx(io.readFile(path.join(fixtureDir, filename)), document as never);
    } catch (e) {
      result.refused.push({ id, message: (e as Error).message });
      continue;
    }
    const exported = await core.exportToDocx(document as never);
    io.writeFile(path.join(outDir, `${id}.docx`), exported.bytes);
    result.written.push(`${id}.docx`);
    if (exported.warnings.length > 0) result.warnings[`${id}.docx`] = exported.warnings.length;
  }
  return result;
}

export function realIo(): ExportDocxIo {
  return {
    log: (l) => console.log(l),
    error: (l) => console.error(l),
    readFile: (f) => new Uint8Array(readFileSync(f)),
    writeFile: (f, b) => writeFileSync(f, b),
    mkdir: (d) => mkdirSync(d, { recursive: true }),
    loadCore: async () => (await import('@b32nio/spindle-docs-core')) as unknown as DocsCore,
  };
}

/** Returns the process exit code. */
export async function main(argv: string[], root: string, io: ExportDocxIo): Promise<number> {
  if (argv.length !== 1 || argv[0].startsWith('--')) {
    io.error('usage: npm run launch:export-docx -- <output directory>');
    return 2;
  }
  const outDir = path.resolve(argv[0]);
  const fixtureDir = path.join(root, 'fixtures/docx');
  let result: ExportResult;
  try {
    const manifest = JSON.parse(Buffer.from(io.readFile(path.join(fixtureDir, 'manifest.json'))).toString('utf8')) as {
      fixtures: Array<{ id: string; filename: string }>;
    };
    io.mkdir(outDir);
    result = await exportCorpus(manifest.fixtures, await io.loadCore(), io, fixtureDir, outDir);
  } catch (e) {
    io.error((e as Error).message);
    return 2;
  }
  for (const name of result.written) io.log(`wrote ${name}${name in result.warnings ? ` (${result.warnings[name]} export note(s))` : ''}`);
  for (const r of result.refused) io.log(`refused ${r.id}: ${r.message}`);
  io.log(`${result.written.length} written, ${result.refused.length} refused, in ${outDir}`);
  return 0;
}

/* istanbul ignore next -- process bootstrap: runs only when the file is executed (tsx), not when Jest imports it */
if (require.main === module) {
  void main(process.argv.slice(2), path.resolve(__dirname, '../..'), realIo()).then((code) => process.exit(code));
}
