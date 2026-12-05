import type { PreservedContent } from '@b32nio/spindle-sheets-core';
import { KEPT_IN_PLACE_TEXT, summarizePreserved } from './preservedNotice';

const content: PreservedContent = {
  workbook: [{ label: 'external links', count: 1 }],
  sheets: [
    { sheetId: 'a', name: 'Data', items: [{ label: 'drawing (charts, shapes, images)', count: 2 }, { label: 'page setup', count: 1 }], keptInPlace: true, told: ['xlsx.package.keptAnchor: sheet "Data", extensions: F2: x.'] },
    { sheetId: 'b', name: 'Other', items: [{ label: 'tables', count: 1 }], keptInPlace: false, told: [] },
  ],
  parts: 4,
  bytes: 100,
  told: ['xlsx.package.keptAnchor: part p, chart: x.'],
};

describe('summarizePreserved', () => {
  it('counts the kinds kept, lists the workbook\'s, the sheet shown with whether it stayed in place, and the other sheets by name', () => {
    expect(summarizePreserved(content, 'a')).toEqual({
      label: 'Preserved content (4)',
      workbook: ['external links'],
      workbookTold: ['xlsx.package.keptAnchor: part p, chart: x.'],
      sheet: { name: 'Data', items: ['drawing (charts, shapes, images) (2)', 'page setup'], keptInPlace: true, told: ['xlsx.package.keptAnchor: sheet "Data", extensions: F2: x.'] },
      others: ['Other: tables'],
    });
  });
  it('has no sheet of its own when the sheet shown keeps nothing', () => {
    expect(summarizePreserved(content, 'zzz')).toMatchObject({ others: ['Data: drawing (charts, shapes, images) (2), page setup', 'Other: tables'] });
    expect(summarizePreserved(content, 'zzz')?.sheet).toBeUndefined();
  });
  it('is nothing for a workbook that keeps nothing; the workbook\'s own content alone is enough', () => {
    expect(summarizePreserved({ workbook: [], sheets: [], parts: 0, bytes: 0, told: [] }, 'a')).toBeUndefined();
    expect(summarizePreserved({ workbook: [{ label: 'custom XML', count: 1 }], sheets: [], parts: 1, bytes: 1, told: [] }, 'a')).toMatchObject({ label: 'Preserved content (1)', others: [] });
  });
  it('says in a sentence that content stayed where it was', () => {
    expect(KEPT_IN_PLACE_TEXT).toMatch(/did not follow the rows or columns/);
  });
});
