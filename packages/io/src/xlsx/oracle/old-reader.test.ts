import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';
import JSZip from 'jszip';
import { packageKey, oldReader } from './old-reader';

// The frozen oracle (S14): what the removed `exceljs` reader gave for a package is looked up by what is in the package.

const pack = async (parts: Record<string, string>, order: string[] = Object.keys(parts)): Promise<Uint8Array> => {
  const zip = new JSZip();
  for (const name of order) zip.file(name, parts[name]);
  return zip.generateAsync({ type: 'uint8array' });
};

describe('the frozen oracle of the removed reader', () => {
  it('keys a package by the names and contents of its parts, not by the order or dates of its zip', async () => {
    const parts = { 'a.xml': '<a/>', 'b/c.xml': '<c/>' };
    expect(await packageKey(await pack(parts))).toBe(await packageKey(await pack(parts, ['b/c.xml', 'a.xml'])));
    expect(await packageKey(await pack(parts))).not.toBe(await packageKey(await pack({ ...parts, 'a.xml': '<a />' })));
    expect(await packageKey(await pack(parts))).not.toBe(await packageKey(await pack({ 'a.xml': '<a/>', 'd.xml': '<c/>' })));
  });

  it('refuses a package it has no entry for, saying so, and does the same for bytes that are no zip', async () => {
    await expect(oldReader(await pack({ 'unknown.xml': '<not-in-the-oracle/>' }))).rejects.toThrow(/frozen oracle has no entry for this package \([0-9a-f]{64}\)/);
    await expect(oldReader(new Uint8Array([1, 2, 3]))).rejects.toThrow(/frozen oracle has no entry/);
  });

  it('gives an entry of the oracle: a result for a package it was run on', async () => {
    const result = await oldReader(new Uint8Array(readFileSync(resolve(__dirname, 'e2e-formats.xlsx'))));
    expect(result.sheets.length).toBeGreaterThan(0);
  });
});
