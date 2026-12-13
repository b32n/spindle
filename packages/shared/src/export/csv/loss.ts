import { createLossReport, type ImportLossReport } from '../loss';
import { CSV_DELIMITERS, type CsvDelimiter } from './delimiter';

const NAMES: Record<CsvDelimiter, string> = { ',': 'comma', ';': 'semicolon', '\t': 'tab' };

/** What a delimiter is called to the person ("semicolon"). */
export const csvDelimiterName = (delimiter: CsvDelimiter): string => NAMES[delimiter];

/**
 * The delimiter a file seems to use when it does not use `chosen` (default comma): one that has the same number of
 * occurrences, at least one, on each of the first 20 non-blank lines outside quotes, while `chosen` has no such
 * count. Decimal commas ("2,5") make the comma count uneven, so the test is "no consistent `chosen`, but a consistent
 * other", not "no `chosen` at all". With two candidates the one that splits into more columns wins (semicolon over
 * tab on a tie, comma over both). `null` when `chosen` fits the file or no other delimiter does.
 */
export function detectCsvDelimiter(text: string, chosen: CsvDelimiter = ','): { delimiter: CsvDelimiter; lines: number } | null {
  const lines = text.split(/\r?\n/).filter((l) => l.trim() !== '').slice(0, 20);
  const countOutsideQuotes = (line: string, ch: string) => {
    let n = 0;
    let quoted = false;
    for (const c of line) {
      if (c === '"') quoted = !quoted;
      else if (c === ch && !quoted) n++;
    }
    return n;
  };
  // A delimiter "is" the file's delimiter when every line has the same number of it (≥ 1).
  const consistent = (ch: string): number => {
    const counts = lines.map((l) => countOutsideQuotes(l, ch));
    return counts.length > 0 && counts[0] >= 1 && counts.every((c) => c === counts[0]) ? counts[0] : 0;
  };
  if (lines.length === 0 || consistent(chosen) > 0) return null;
  let best: CsvDelimiter | null = null;
  let bestCount = 0;
  // (the order is comma, semicolon, tab, and a later one must beat the earlier on count: the order breaks ties)
  for (const candidate of CSV_DELIMITERS) {
    const n = candidate === chosen ? 0 : consistent(candidate);
    if (n > bestCount) {
      best = candidate;
      bestCount = n;
    }
  }
  return best === null ? null : { delimiter: best, lines: lines.length };
}

/**
 * CSV carries no formatting, so nothing is lost by importing one. The one thing worth warning about is a delimiter the
 * import does not split on: with comma (or the `chosen` delimiter) a semicolon- or tab-separated file imports as a single
 * column per line. The item names the delimiter found (`delimiter`) so the import can offer to use it.
 */
export function detectCsvLoss(text: string, chosen: CsvDelimiter = ','): ImportLossReport {
  const found = detectCsvDelimiter(text, chosen);
  if (found === null) return createLossReport('csv', []);
  return createLossReport('csv', [
    {
      id: 'csv.delimiter',
      label: `${csvDelimiterName(found.delimiter)}-separated line(s)`,
      count: found.lines,
      effect: `only ${csvDelimiterName(chosen)}s split columns, so each line imports into a single column`,
      delimiter: found.delimiter,
    },
  ]);
}
