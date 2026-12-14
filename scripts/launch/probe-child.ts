/**
 * One reader-budget probe in a process of its own (`SafetyKind.isolated`): reads the package in the file it is given through the reader
 * with the shipped limits and prints what happened as one line of JSON, with how long the import took and how far resident memory grew over
 * its start at the peak (the kernel's high-water mark, restarted at the start). A fresh process, so the growth is what the import allocated and
 * not what an earlier probe left in the heap.
 *
 *   node --import tsx scripts/launch/probe-child.ts <package file>
 */
import { readFileSync } from 'node:fs';
import { builtReader } from './probe-reader';
import { describeThrown, measure, type Importer, type IsolatedRun } from './safety';

/** Read `bytes` through `importer`, as the isolated process does: the end, the time and the growth. */
export async function runProbe(importer: Importer, bytes: Uint8Array): Promise<IsolatedRun> {
  const run = await measure(async () => {
    try {
      return { outcome: await importer(bytes) };
    } catch (e) {
      return { threw: describeThrown(e) };
    }
  });
  return { value: run.value, elapsedMs: run.elapsedMs, growthBytes: run.growthBytes };
}

/** Returns the exit code; the result goes to standard output. */
export async function main(argv: string[], importer: () => Promise<Importer>): Promise<number> {
  if (argv[0] === undefined) {
    console.error('usage: probe-child.ts <package file>');
    return 2;
  }
  const bytes = new Uint8Array(readFileSync(argv[0]));
  console.log(JSON.stringify(await runProbe(await importer(), bytes)));
  return 0;
}

/* istanbul ignore next -- process bootstrap: runs only when the file is executed (tsx), not when Jest imports it */
if (require.main === module) {
  main(process.argv.slice(2), builtReader).then(
    (code) => process.exit(code),
    (e: unknown) => {
      console.error(e instanceof Error ? e.message : String(e));
      process.exit(1);
    }
  );
}
