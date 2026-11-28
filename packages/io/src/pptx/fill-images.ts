import type { PptxElement, PptxFill, PptxLine, PresentationImportResult } from '@b32nio/spindle-shared/export/pptx';
import type { OoxmlPackage } from '../common/ooxml-package';
import { imageDataUrl, type PictureContext } from './pictures';

// The images of picture fills (`a:blipFill` in a shape, a group, a table cell, a border or a slide background): `parseFill`
// reads the part a fill points at and this pass, run once the deck is read, embeds the image as a data URL like a picture does
// (one read per part, shared with the pictures). A fill whose image is missing, linked or in a format browsers cannot show keeps
// its part name and has no `dataUrl`.

type Images = Pick<PictureContext, 'pkg' | 'images'>;

async function embed(fill: PptxFill | undefined, ctx: Images): Promise<void> {
  if (fill?.kind !== 'picture' || fill.part === undefined) return;
  const dataUrl = await imageDataUrl(fill.part, ctx);
  if (dataUrl !== undefined) fill.dataUrl = dataUrl;
}

const embedLine = (line: PptxLine | null | undefined, ctx: Images): Promise<void> => embed(line?.fill, ctx);

async function embedElement(e: PptxElement, ctx: Images): Promise<void> {
  switch (e.kind) {
    case 'shape':
      await embed(e.fill, ctx);
      await embedLine(e.line, ctx);
      return;
    case 'picture':
    case 'connector':
      await embedLine(e.line, ctx);
      return;
    case 'group':
      for (const child of e.children) await embedElement(child, ctx);
      return;
    case 'table':
      for (const row of e.rows) {
        for (const cell of row.cells) {
          await embed(cell.fill, ctx);
          for (const border of Object.values(cell.borders ?? {})) await embedLine(border, ctx);
        }
      }
      return;
  }
}

/** Embeds the image of every picture fill of the slides (backgrounds and elements) and layouts' shapes. */
export async function embedFillImages(result: Pick<PresentationImportResult, 'slides' | 'layouts'>, pkg: OoxmlPackage): Promise<void> {
  const ctx: Images = { pkg, images: new Map() };
  for (const slide of result.slides) {
    await embed(slide.background, ctx);
    for (const e of slide.elements ?? []) await embedElement(e, ctx);
  }
  for (const layout of result.layouts) for (const e of layout.elements) await embedElement(e, ctx);
}
