import JSZip from 'jszip';
import { importXlsx } from './reader';
import { exportXlsx } from './writer';
import { MAIN_NS, workbookZip } from './read/test-support';
import { FILL_PATTERNS, LINE_STYLES } from './style-values';

// A hostile styles part (names that are no pattern, indents and sizes out of range, colours that are no colours, kinds the file format does
// not have) is opened and saved: what comes out must be a styles part that holds only what the file format allows (ECMA-376 18.18).

const STYLES =
  `<styleSheet ${MAIN_NS}>` +
  '<fonts><font/><font><b/><sz val="1e9"/><name val="x&quot;&lt;y"/><color rgb="bogus&quot;&lt;x"/><u val="wavy"/></font><font><sz val="-3"/><color rgb="FF11223"/></font><font><sz val="NaN"/></font></fonts>' +
  '<fills><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill>' +
  '<fill><patternFill patternType="bogus&quot;&lt;x"><fgColor rgb="FF112233"/><bgColor rgb="FF445566"/></patternFill></fill>' +
  '<fill><patternFill patternType="__proto__"><fgColor rgb="nope"/></patternFill></fill></fills>' +
  '<borders><border/><border><left style="zigzag"><color rgb="&lt;&lt;"/></left><top style="bogus&quot;"/></border></borders>' +
  '<cellXfs><xf/>' +
  '<xf fontId="1" fillId="2" borderId="1" applyAlignment="1"><alignment indent="1000000000" horizontal="justify" vertical="bogus" textRotation="1e9"/></xf>' +
  '<xf fontId="2" fillId="3"><alignment indent="-5"/></xf>' +
  '<xf fontId="3"><alignment indent="NaN" textRotation="255"/></xf>' +
  '</cellXfs></styleSheet>';

describe('open then save of a hostile styles part', () => {
  it('writes a styles part with only values ECMA-376 allows, for cells, columns and rows', async () => {
    const sheet =
      `<worksheet ${MAIN_NS}><cols><col min="1" max="1" width="10" style="1" customWidth="1"/><col min="2" max="2" width="10" style="2"/></cols>` +
      '<sheetData><row r="1"><c r="A1" s="1"><v>1</v></c><c r="B1" s="2"><v>2</v></c><c r="C1" s="3"><v>3</v></c></row>' +
      '<row r="3" s="1" customFormat="1"/></sheetData></worksheet>';
    const bytes = await workbookZip(
      '<sheets><sheet name="S" sheetId="1" r:id="rId1"/></sheets>',
      [['rId1', 'worksheet', 'worksheets/sheet1.xml'], ['rId2', 'styles', 'styles.xml']],
      { 'xl/worksheets/sheet1.xml': sheet, 'xl/styles.xml': STYLES }
    );
    const opened = await importXlsx(bytes);
    const saved = await exportXlsx({ sheets: opened.sheets });
    const xml = await (await JSZip.loadAsync(saved)).file('xl/styles.xml')!.async('string');

    expect(xml).not.toContain('bogus');
    expect(xml).not.toContain('zigzag');
    expect(xml).not.toContain('wavy');
    expect(xml).not.toContain('justify');
    expect(xml).not.toContain('NaN');
    for (const m of xml.matchAll(/patternType="([^"]*)"/g)) expect(FILL_PATTERNS.has(m[1])).toBe(true);
    for (const m of xml.matchAll(/<(?:left|right|top|bottom) style="([^"]*)"/g)) expect(LINE_STYLES.has(m[1])).toBe(true);
    for (const m of xml.matchAll(/rgb="([^"]*)"/g)) expect(m[1]).toMatch(/^[0-9A-F]{8}$/);
    for (const m of xml.matchAll(/indent="([^"]*)"/g)) expect(Number(m[1])).toBeLessThanOrEqual(250);
    for (const m of xml.matchAll(/<sz val="([^"]*)"/g)) expect(Number(m[1])).toBeLessThanOrEqual(409);
    for (const m of xml.matchAll(/textRotation="([^"]*)"/g)) expect(Number(m[1])).toBeLessThanOrEqual(180);
    // and a second read of it gives the same styles: nothing was repaired on the way
    const again = await importXlsx(saved);
    expect([...again.sheets[0].cells.values()].map((c) => c.style)).toEqual([...opened.sheets[0].cells.values()].map((c) => c.style));
    expect(again.sheets[0].columnStyles).toEqual(opened.sheets[0].columnStyles);
  });

  it('keeps a pattern fill that names no foreground colour (the automatic colour) through open, save and open', async () => {
    const styles =
      `<styleSheet ${MAIN_NS}><fills><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill>` +
      '<fill><patternFill patternType="darkUp"><bgColor rgb="FFEEDDCC"/></patternFill></fill></fills><cellXfs><xf/><xf fillId="2"/></cellXfs></styleSheet>';
    const bytes = await workbookZip(
      '<sheets><sheet name="S" sheetId="1" r:id="rId1"/></sheets>',
      [['rId1', 'worksheet', 'worksheets/sheet1.xml'], ['rId2', 'styles', 'styles.xml']],
      { 'xl/worksheets/sheet1.xml': `<worksheet ${MAIN_NS}><sheetData><row r="1"><c r="A1" s="1"><v>1</v></c></row></sheetData></worksheet>`, 'xl/styles.xml': styles }
    );
    const opened = await importXlsx(bytes);
    const expected = { fillPattern: 'darkUp', patternColor: '#000000', backgroundColor: '#eeddcc' };
    expect(opened.sheets[0].cells.get('0:0')?.style).toEqual(expected);
    const again = await importXlsx(await exportXlsx({ sheets: opened.sheets }));
    expect(again.sheets[0].cells.get('0:0')?.style).toMatchObject(expected);
  });
});
