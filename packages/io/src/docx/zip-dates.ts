import JSZip from 'jszip';

/** DOS time of every entry: the zip format cannot go earlier, and a fixed value keeps the bytes the same from one run to the next. */
const ZIP_DATE = new Date(Date.UTC(1980, 0, 1));

/**
 * The package with every entry (file or folder) dated 1980-01-01. The `docx` library and the zip post-processing give each entry the time of
 * the machine, so two exports of the same document a few seconds apart differ; this is the last step of the export and nothing else changes
 * (same entries, same order, same compression).
 */
export async function withFixedZipDates(bytes: Uint8Array): Promise<Uint8Array> {
  const zip = await JSZip.loadAsync(bytes);
  zip.forEach((_path, entry) => {
    entry.date = ZIP_DATE;
  });
  // A loaded entry keeps its own compression method; `compression` only applies to entries that have none.
  return new Uint8Array(await zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' }));
}
