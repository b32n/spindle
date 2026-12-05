import { BARE_SHEET_KINDS, BARE_WORKBOOK_KINDS, isDefaultMargins, isXmlContent, KEPT_SHEET_ELEMENTS, KEPT_WORKBOOK_ELEMENTS, LEGACY_DRAWING_GROUP, MAX_EXTERNAL_TARGET, neverKept, safeExternalTarget, vmlHoldsControls, WRAPPED_SHEET_ELEMENTS } from './policy';

describe('the tables', () => {
  it('keep what the plan lists and leave what the editor models to its own readers', () => {
    for (const kept of ['pageSetup', 'headerFooter', 'sheetProtection', 'phoneticPr', 'customSheetViews', 'drawing', 'controls', 'tableParts', 'extLst', 'pageMargins', 'printOptions']) expect(KEPT_SHEET_ELEMENTS.has(kept)).toBe(true);
    // the editor models these (or keeps them in a form that moves with the rows), so they are not kept as text
    for (const own of ['dimension', 'sheetViews', 'sheetFormatPr', 'cols', 'sheetData', 'mergeCells', 'autoFilter', 'sortState', 'hyperlinks', 'conditionalFormatting', 'dataValidations', 'rowBreaks', 'colBreaks', 'ignoredErrors', 'sheetPr'])
      expect(KEPT_SHEET_ELEMENTS.has(own)).toBe(false);
    expect([...WRAPPED_SHEET_ELEMENTS].sort()).toEqual(['controls', 'oleObjects']);
    expect([...LEGACY_DRAWING_GROUP].sort()).toEqual(['controls', 'legacyDrawing', 'oleObjects']);
    expect([...KEPT_WORKBOOK_ELEMENTS].sort()).toEqual(['customWorkbookViews', 'extLst', 'externalReferences', 'oleSize', 'pivotCaches', 'workbookProtection']);
    expect([...BARE_WORKBOOK_KINDS]).toEqual(['customxml']);
    expect([...BARE_SHEET_KINDS]).toEqual(['pivottable']);
  });
});

describe('neverKept', () => {
  it.each([
    ['vbaProject', 'xl/vbaProject.bin', '', 'macro project'],
    ['vbaProjectSignature', 'xl/vbaProjectSignature.bin', '', 'macro project'],
    ['', 'xl/anything.bin', 'application/vnd.ms-office.vbaProject', 'macro project'],
    ['', 'xl/vbaData.xml', 'application/xml', 'macro project'],
    ['', 'xl/x.xml', 'application/vnd.ms-excel.sheet.macroEnabled.main+xml', 'macro project'],
    ['control', 'xl/activeX/activeX1.xml', '', 'ActiveX control'],
    ['activeXControlBinary', 'xl/activeX/activeX1.bin', '', 'ActiveX control'],
    ['', 'xl/activeX/activeX2.xml', 'application/xml', 'ActiveX control'],
    ['', 'xl/other.bin', 'application/vnd.ms-office.activeX+xml', 'ActiveX control'],
    ['connections', 'xl/connections.xml', '', 'data connection'],
    ['queryTable', 'xl/queryTables/queryTable1.xml', '', 'data connection'],
    ['', 'xl/model/item.data', 'application/octet-stream', 'data connection'],
    ['', 'xl/connections.xml', 'application/vnd.openxmlformats-officedocument.spreadsheetml.connections+xml', 'data connection'],
  ])('%s %s %s is a %s', (kind, name, type, what) => {
    expect(neverKept(kind, name, type)).toEqual({ what });
  });
  it.each([
    ['drawing', 'xl/drawings/drawing1.xml', 'application/vnd.openxmlformats-officedocument.drawing+xml'],
    ['chart', 'xl/charts/chart1.xml', 'application/vnd.openxmlformats-officedocument.drawingml.chart+xml'],
    ['ctrlProp', 'xl/ctrlProps/ctrlProp1.xml', 'application/vnd.ms-excel.controlproperties+xml'],
    ['oleObject', 'xl/embeddings/oleObject1.bin', 'application/vnd.openxmlformats-officedocument.oleObject'],
    ['printerSettings', 'xl/printerSettings/printerSettings1.bin', 'application/vnd.openxmlformats-officedocument.spreadsheetml.printerSettings'],
    ['customXml', 'customXml/item1.xml', 'application/xml'],
    // a name that merely has the letters in it
    ['image', 'xl/media/vbascript.png', 'image/png'],
  ])('%s %s is kept', (kind, name, type) => {
    expect(neverKept(kind, name, type)).toBeUndefined();
  });
});

describe('safeExternalTarget', () => {
  it.each(['http://example.com/a', 'https://example.com', 'HTTPS://EXAMPLE.COM', 'mailto:a@b.c', 'tel:+1555', 'Book2.xlsx', '../other/Book2.xlsx', 'C:\\Users\\a\\Book2.xlsx', '\\\\server\\share\\Book2.xlsx', 'C:/x.xlsx', '[1]Sheet1', '  https://example.com  '])('keeps %p', (target) => {
    expect(safeExternalTarget(target)).toBe(true);
  });
  it.each(['ftp://h/x', 'FTP://h/x', 'file:///C:/Users/a/Book2.xlsx', ' \u00a0File:///C:/x', '\ufefffile:///x', 'file:x', 'javascript:alert(1)', 'JaVaScRiPt:alert(1)', 'data:text/html,x', 'vbscript:x', 'ms-excel:ofe|u|http://x', 'blob:x', 'java\tscript:alert(1)', 'java\u0000script:x', 'http://a\u0085b', 'http://a\u2028b', 'x'.repeat(MAX_EXTERNAL_TARGET + 1)])('refuses %p', (target) => {
    expect(safeExternalTarget(target)).toBe(false);
  });
  it('takes a path of exactly the longest length', () => {
    expect(safeExternalTarget('x'.repeat(MAX_EXTERNAL_TARGET))).toBe(true);
  });
});

describe('isXmlContent', () => {
  it.each([
    ['application/xml', 'x.bin', true],
    ['text/xml', 'x.bin', true],
    ['application/vnd.openxmlformats-officedocument.drawing+xml', 'x.bin', true],
    ['application/octet-stream', 'xl/customXml/item1.xml', true],
    ['application/octet-stream', 'x.rels', true],
    ['image/png', 'xl/media/image1.png', false],
    ['application/vnd.openxmlformats-officedocument.spreadsheetml.printerSettings', 'xl/printerSettings/p1.bin', false],
    // VML is HTML-like markup of its own, not XML
    ['application/vnd.openxmlformats-officedocument.vmlDrawing', 'xl/drawings/vmlDrawing1.vml', false],
    ['application/xml', 'xl/drawings/legacy.vml', false],
    ['application/vnd.openxmlformats-officedocument.vmlDrawing', 'x.xml', false],
  ])('%s %s is XML: %s', (type, name, xml) => {
    expect(isXmlContent(type, name)).toBe(xml);
  });
});

describe('vmlHoldsControls', () => {
  it('is true for a shape that is not a note, in either quote style, and false for notes alone or no shapes', () => {
    expect(vmlHoldsControls('<x:ClientData ObjectType="Note"/><x:ClientData ObjectType="Button"/>')).toBe(true);
    expect(vmlHoldsControls("<x:ClientData ObjectType = 'Checkbox'/>")).toBe(true);
    expect(vmlHoldsControls('<x:ClientData ObjectType="Note"/><x:ClientData ObjectType="Note"/>')).toBe(false);
    expect(vmlHoldsControls('<xml/>')).toBe(false);
  });
});

describe('isDefaultMargins', () => {
  const margins = { left: '0.7', right: '0.7', top: '0.75', bottom: '0.75', header: '0.3', footer: '0.3' };
  it('is true for Excel\'s margins (numbers, not text), false for any other value, and false when one is missing', () => {
    expect(isDefaultMargins(margins)).toBe(true);
    expect(isDefaultMargins({ ...margins, left: '0.70' })).toBe(true);
    expect(isDefaultMargins({ ...margins, left: '0.5' })).toBe(false);
    expect(isDefaultMargins({ ...margins, footer: 'x' })).toBe(false);
    const { header: _h, ...partial } = margins;
    expect(isDefaultMargins(partial)).toBe(false);
  });
});
