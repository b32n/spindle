// Which of the repository's real SVG pictures the paint budget admits, before and after a change of `SVG_WEIGHTS` (for a weights change, as TIGHTEN-OPACITY-GROUPS in the sheets TODO). The pictures are every tracked `.svg` file and every `.svg` part inside a tracked OOXML file
// (xlsx, xlsm, pptx, docx: the fixtures, the files the e2e specs open and the golden inputs); a picture is counted at the worst box the editor paints (the bitmap of `MAX_SVG_RASTER_PX`) and at the box of an object that has no extent.
//
//   node --import tsx scripts/svg-admission-corpus.mts <svg-allowlist.ts of the earlier weights>
//
// Prints each picture whose admission changes and the totals; deterministic (sorted, no clock). The earlier weights come from `git show <rev>:packages/shared/src/svg-allowlist.ts > /tmp/old/svg-allowlist.ts`.
import { execFileSync } from 'node:child_process';
import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';
import { pathToFileURL } from 'node:url';
import JSZip from 'jszip';
import { svgIsDrawable as drawableNow } from '../packages/shared/src/svg-allowlist';
import { MAX_SVG_RASTER_PX, svgOverBudget } from '../packages/shared/src/image-sniff';

const earlierPath = process.argv[2];
if (!earlierPath) throw new Error('usage: svg-admission-corpus.mts <earlier svg-allowlist.ts>');
const earlier = (await import(pathToFileURL(resolve(earlierPath)).href)) as { svgIsDrawable: typeof drawableNow };

const files = execFileSync('git', ['ls-files'], { encoding: 'utf8' }).split('\n').filter(Boolean).sort();
const pictures: { name: string; text: string }[] = [];
for (const f of files) {
  if (f.endsWith('.svg')) pictures.push({ name: f, text: readFileSync(f, 'utf8') });
  else if (/\.(xlsx|xlsm|pptx|docx)$/.test(f)) {
    // (a hostile fixture that is not a zip holds no picture)
    const zip = await JSZip.loadAsync(readFileSync(f)).catch(() => undefined);
    if (zip === undefined) continue;
    for (const part of Object.keys(zip.files).sort()) if (part.endsWith('.svg')) pictures.push({ name: `${f}!${part}`, text: await zip.files[part].async('string') });
  }
}

const boxes = [MAX_SVG_RASTER_PX, 96 * 32];
const weightOf = (fn: typeof drawableNow, text: string): number | undefined => {
  const stats = { elements: 0, weight: 0 };
  return fn(text, {}, stats) ? stats.weight : undefined;
};
let drawn = 0;
let changed = 0;
for (const p of pictures) {
  const before = weightOf(earlier.svgIsDrawable, p.text);
  const after = weightOf(drawableNow, p.text);
  if (after === undefined) continue;
  drawn++;
  const flips = boxes.filter((px) => before !== undefined && !svgOverBudget(before, px) && svgOverBudget(after, px));
  if (flips.length > 0) {
    changed++;
    console.log(`rendered -> placeholder: ${p.name} (weight ${before?.toFixed(2)} -> ${after.toFixed(2)}; at ${flips.join(', ')} px)`);
  }
}
console.log(`pictures found ${pictures.length}, drawn (allow-list) ${drawn}, rendered -> placeholder ${changed}`);
