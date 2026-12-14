import type { DesignedRefusals } from '../fidelity-core/scoreboard';

/**
 * The corpus files the importer refuses by design (the manifest entry has `expectImportError`), each with the `ImportError` code and
 * the message fragment that is the reason. Launch row L7 counts such a file as refused, and only for this reason: a file refused
 * with another code or message is a skip. The test `xlsx-refusals.test.ts` opens each file with the importer and asserts both.
 */
export const DESIGNED_REFUSALS: DesignedRefusals = {
  'edge-truncated-zip': { code: 'corrupt', fragment: 'not a complete zip archive' },
  'edge-no-workbook': { code: 'corrupt', fragment: 'no workbook part' },
  'edge-encrypted': { code: 'encrypted', fragment: 'password-protected' },
  'edge-legacy-xls': { code: 'legacy-binary', fragment: 'legacy binary Office file' },
};
