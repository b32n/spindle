import { LEDGER_RULES, buildLedger, classifyPart, notesDrawings, unreferencedComments } from '../../../../scripts/xlsx-fidelity/ledger';

const base = { lossIds: [] as string[], importFailed: false };

describe('classifyPart', () => {
  it.each([
    ['[Content_Types].xml', 'package.contentTypes'],
    ['_rels/.rels', 'package.relationships'],
    ['xl/_rels/workbook.xml.rels', 'package.relationships'],
    ['xl/worksheets/_rels/sheet1.xml.rels', 'package.relationships'],
    ['xl/workbook.xml', 'workbook'],
    ['xl/worksheets/sheet1.xml', 'worksheet'],
    ['xl/sharedStrings.xml', 'sharedStrings'],
    ['xl/styles.xml', 'styles'],
    ['docProps/core.xml', 'docProps'],
    ['docProps/app.xml', 'docProps'],
    ['xl/calcChain.xml', 'calcChain'],
    ['xl/comments1.xml', 'comments'],
    ['xl/threadedComments/threadedComment1.xml', 'comments'],
    ['xl/persons/person.xml', 'comments'],
    ['xl/comments/comment1.xml', 'comments'],
  ])('%s is mapped by rule %s', (name, rule) => {
    expect(classifyPart(name, base)).toEqual({ name, status: 'mapped', rule });
  });

  it.each([
    ['xl/chartsheets/sheet1.xml', 'chartsheet', 'xlsx.charts'],
    ['xl/drawings/drawing1.xml', 'drawing', 'xlsx.images'],
    ['xl/media/image1.png', 'media', 'xlsx.images'],
    ['xl/charts/chart1.xml', 'chart', 'xlsx.charts'],
    ['xl/charts/style1.xml', 'chart', 'xlsx.charts'],
    ['xl/drawings/vmlDrawing2.vml', 'vmlDrawing', 'xlsx.objects.formControls'],
    ['xl/drawings/vmlDrawing3.vml', 'vmlDrawing', 'xlsx.images'],
    ['xl/drawings/drawing1.xml', 'drawing', 'xlsx.objects.shapes'],
    ['xl/drawings/drawing1.xml', 'drawing', 'xlsx.objects.textBoxes'],
    ['xl/drawings/drawing1.xml', 'drawing', 'xlsx.objects.formControls'],
    ['xl/drawings/drawing1.xml', 'drawing', 'xlsx.objects.embeddedObjects'],
    ['xl/media/image1.png', 'media', 'xlsx.objects.cellImages'],
    ['xl/printerSettings/printerSettings1.bin', 'printerSettings', 'xlsx.print.setup'],
    ['xl/metadata.xml', 'metadata', 'xlsx.formulas.dynamicArray'],
    ['xl/ctrlProps/ctrlProp1.xml', 'controls', 'xlsx.objects.formControls'],
    ['xl/activeX/activeX1.xml', 'activeX', 'xlsx.objects.activeX'],
    ['xl/embeddings/oleObject1.bin', 'embedding', 'xlsx.objects.embeddedObjects'],
    ['xl/richData/rdrichvalue.xml', 'richData', 'xlsx.workbook.richData'],
    ['xl/richData/rdrichvalue.xml', 'richData', 'xlsx.objects.cellImages'],
    ['xl/cellimages.xml', 'richData', 'xlsx.images'],
    ['xl/connections.xml', 'externalData', 'xlsx.workbook.externalData'],
    ['xl/queryTables/queryTable1.xml', 'externalData', 'xlsx.workbook.externalData'],
    ['xl/model/item.data', 'externalData', 'xlsx.workbook.externalData'],
    ['customXml/item1.xml', 'customXml', 'xlsx.package.invalidParts'],
    ['something/else.bin', 'unknownPart', 'xlsx.package.unaccountedParts'],
    ['xl/tables/table1.xml', 'table', 'xlsx.tables'],
    ['xl/pivotTables/pivotTable1.xml', 'pivot', 'xlsx.pivotTables'],
    ['xl/pivotCache/pivotCacheDefinition1.xml', 'pivot', 'xlsx.pivotTables'],
    ['xl/slicers/slicer1.xml', 'slicer', 'xlsx.slicers'],
    ['xl/slicerCaches/slicerCache1.xml', 'slicer', 'xlsx.slicers'],
    ['xl/externalLinks/externalLink1.xml', 'externalLink', 'xlsx.externalLinks'],
    ['xl/vbaProject.bin', 'macro', 'xlsx.macros'],
    ['xl/vbaProjectSignature.bin', 'macro', 'xlsx.macros'],
  ])('%s is dropped when the loss report has %s', (name, rule, loss) => {
    expect(classifyPart(name, { ...base, lossIds: [loss] })).toEqual({
      name,
      status: 'dropped',
      rule,
      loss: [loss],
    });
  });

  it('maps the VML drawing of a sheet that has notes, and drops any other legacy drawing under the controls or pictures it is reported with (or is unaccounted when the import failed)', () => {
    const notes = new Set(['xl/drawings/vmlDrawing1.vml', 'xl/drawings/commentsDrawing1.vml']);
    for (const name of notes) expect(classifyPart(name, { ...base, notesDrawings: notes })).toEqual({ name, status: 'mapped', rule: 'vmlDrawing' });
    expect(classifyPart('xl/drawings/vmlDrawing1.vml', { lossIds: [], importFailed: true, notesDrawings: notes }).status).toBe('unaccounted');
    // a legacy drawing the notes do not use: its controls or pictures are what it is dropped under
    expect(classifyPart('xl/drawings/vmlDrawing2.vml', { ...base, notesDrawings: notes, lossIds: ['xlsx.images', 'xlsx.objects.formControls'] })).toEqual({ name: 'xl/drawings/vmlDrawing2.vml', status: 'dropped', rule: 'vmlDrawing', loss: ['xlsx.objects.formControls'] });
    expect(classifyPart('xl/drawings/vmlDrawing2.vml', { ...base, lossIds: [] }).status).toBe('unaccounted');
    // one that is kept as written is opaque whoever names it
    expect(classifyPart('xl/drawings/vmlDrawing2.vml', { ...base, isOpaque: () => true })).toEqual({ name: 'xl/drawings/vmlDrawing2.vml', status: 'opaque', rule: 'opaque' });
  });

  it('finds the legacy drawings of the sheets that have notes or threaded comments', () => {
    const rel = (type: string, target: string, i: number) => `<Relationship Id="r${i}" Type="http://x/relationships/${type}" Target="${target}"/>`;
    const names = ['xl/worksheets/_rels/sheet1.xml.rels', 'xl/worksheets/_rels/sheet2.xml.rels', 'xl/worksheets/_rels/sheet3.xml.rels', 'xl/worksheets/_rels/sheet4.xml.rels', 'xl/worksheets/sheet1.xml'];
    const xml = {
      // notes and their drawing
      'xl/worksheets/_rels/sheet1.xml.rels': `<Relationships>${rel('comments', '../comments1.xml', 1)}${rel('vmlDrawing', '../drawings/vmlDrawing1.vml', 2)}</Relationships>`,
      // threaded comments only, and an external relationship (no target)
      'xl/worksheets/_rels/sheet2.xml.rels': `<Relationships>${rel('threadedComment', '../threadedComments/t1.xml', 1)}${rel('vmlDrawing', '../drawings/vmlDrawing2.vml', 2)}<Relationship Id="x" Type="http://x/relationships/hyperlink" Target="http://x" TargetMode="External"/></Relationships>`,
      // controls with no notes: not the notes' drawing
      'xl/worksheets/_rels/sheet3.xml.rels': `<Relationships>${rel('vmlDrawing', '../drawings/vmlDrawing3.vml', 1)}</Relationships>`,
    };
    expect([...notesDrawings({ names, xml })].sort()).toEqual(['xl/drawings/vmlDrawing1.vml', 'xl/drawings/vmlDrawing2.vml']);
  });

  it('a notes or threaded comments part that no sheet names is never read: dropped under the catch-all when it is reported, unaccounted when not', () => {
    const unreferenced = new Set(['xl/comments2.xml', 'xl/threadedComments/t9.xml']);
    expect(classifyPart('xl/comments2.xml', { ...base, unreferenced })).toEqual({ name: 'xl/comments2.xml', status: 'unaccounted', rule: 'comments' });
    expect(classifyPart('xl/comments2.xml', { ...base, unreferenced, lossIds: ['xlsx.package.unaccountedParts'] })).toEqual({ name: 'xl/comments2.xml', status: 'dropped', rule: 'comments', loss: ['xlsx.package.unaccountedParts'] });
    // one that a sheet names stays mapped, as does a persons part (the workbook names it)
    expect(classifyPart('xl/comments1.xml', { ...base, unreferenced })).toMatchObject({ status: 'mapped' });
    expect(classifyPart('xl/persons/person.xml', { ...base, unreferenced })).toMatchObject({ status: 'mapped' });
  });

  it('finds the comments parts no worksheet relationship names', () => {
    const rels = (...targets: string[]) => `<Relationships>${targets.map((t, i) => `<Relationship Id="r${i}" Type="x/comments" Target="${t}"/>`).join('')}</Relationships>`;
    const names = ['xl/worksheets/_rels/sheet1.xml.rels', 'xl/worksheets/_rels/sheet2.xml.rels', 'xl/comments1.xml', 'xl/comments2.xml', 'xl/comments/c3.xml', 'xl/threadedComments/t1.xml', 'xl/persons/person.xml', 'xl/worksheets/sheet1.xml'];
    const xml = { 'xl/worksheets/_rels/sheet1.xml.rels': rels('../comments1.xml', '../threadedComments/t1.xml', 'http://x'), 'xl/worksheets/_rels/sheet2.xml.rels': '<Relationships><Relationship Id="r" Type="x/hyperlink" Target="http://x" TargetMode="External"/></Relationships>' };
    expect([...unreferencedComments({ names, xml })].sort()).toEqual(['xl/comments/c3.xml', 'xl/comments2.xml']);
    // a rels part that was not read (over the size cap) names nothing
    expect([...unreferencedComments({ names: ['xl/worksheets/_rels/sheet1.xml.rels', 'xl/comments1.xml'], xml: {} })]).toEqual(['xl/comments1.xml']);
  });

  it('is unaccounted when no reported loss covers a part a rule knows about', () => {
    expect(classifyPart('xl/charts/chart1.xml', base)).toEqual({
      name: 'xl/charts/chart1.xml',
      status: 'unaccounted',
      rule: 'chart',
    });
    expect(
      classifyPart('xl/drawings/drawing1.xml', { ...base, lossIds: ['xlsx.macros'] }).status
    ).toBe('unaccounted');
  });

  it('uses the first reported loss id of a rule that lists several', () => {
    expect(
      classifyPart('xl/drawings/drawing1.xml', { ...base, lossIds: ['xlsx.charts'] })
    ).toMatchObject({ status: 'dropped', loss: ['xlsx.charts'] });
    expect(
      classifyPart('xl/drawings/drawing1.xml', { ...base, lossIds: ['xlsx.charts', 'xlsx.images'] })
    ).toMatchObject({ loss: ['xlsx.images'] });
  });

  it.each([
    'xl/printerSettings/printerSettings1.bin',
    'xl/metadata.xml',
    'customXml/item1.xml',
    'something/else.bin',
  ])('%s is unaccounted while the loss report does not cover it', (name) => {
    expect(classifyPart(name, { ...base, lossIds: ['xlsx.charts'] })).toMatchObject({
      name,
      status: 'unaccounted',
    });
  });

  it('maps the theme: its colours are resolved into the cell styles on import', () => {
    expect(classifyPart('xl/theme/theme1.xml', { ...base, lossIds: [] })).toMatchObject({ status: 'mapped', rule: 'theme' });
  });

  it('has no rule for an empty part name, so it is unaccounted', () => {
    expect(classifyPart('', base)).toEqual({ name: '', status: 'unaccounted', rule: 'none' });
  });

  it('does not map a worksheet in a sub-folder or a drawing relationship part by the sheet rules', () => {
    expect(classifyPart('xl/worksheets/sub/sheet.xml', base).status).toBe('unaccounted');
    expect(
      classifyPart('xl/worksheets/sub/sheet.xml', { ...base, lossIds: ['xlsx.package.unaccountedParts'] })
    ).toMatchObject({ status: 'dropped', rule: 'unknownPart' });
    expect(classifyPart('xl/drawings/_rels/drawing1.xml.rels', base)).toMatchObject({
      status: 'mapped',
      rule: 'package.relationships',
    });
  });

  it('counts mapped parts as unaccounted when the import failed, but not dropped ones', () => {
    expect(classifyPart('xl/workbook.xml', { ...base, importFailed: true })).toEqual({
      name: 'xl/workbook.xml',
      status: 'unaccounted',
      rule: 'workbook',
    });
    expect(
      classifyPart('xl/media/a.png', { lossIds: ['xlsx.images'], importFailed: true }).status
    ).toBe('dropped');
  });

  it('lets the opaque hook claim a part first', () => {
    expect(
      classifyPart('xl/charts/chart1.xml', { ...base, isOpaque: (n) => n.startsWith('xl/charts/') })
    ).toEqual({ name: 'xl/charts/chart1.xml', status: 'opaque', rule: 'opaque' });
    expect(classifyPart('xl/workbook.xml', { ...base, isOpaque: () => false }).status).toBe(
      'mapped'
    );
  });

  it('has unique rule ids per outcome kind', () => {
    const ids = LEDGER_RULES.map((r) => r.id);
    expect(new Set(ids).size).toBe(ids.length);
  });
});

describe('buildLedger', () => {
  it('sorts parts and totals the statuses', () => {
    const ledger = buildLedger({
      parts: {
        kind: 'zip',
        names: [
          'xl/worksheets/sheet1.xml',
          'docProps/app.xml',
          '[Content_Types].xml',
          'xl/media/i.png',
          'xl/charts/c.xml',
        ],
      },
      lossIds: ['xlsx.images'],
      importFailed: false,
      isOpaque: (n) => n === 'xl/charts/c.xml',
    });
    expect(ledger.package).toBe('zip');
    expect(ledger.importError).toBe(false);
    expect(ledger.parts.map((p) => `${p.name}=${p.status}`)).toEqual([
      '[Content_Types].xml=mapped',
      'docProps/app.xml=mapped',
      'xl/charts/c.xml=opaque',
      'xl/media/i.png=dropped',
      'xl/worksheets/sheet1.xml=mapped',
    ]);
    expect(ledger.totals).toEqual({ mapped: 3, opaque: 1, dropped: 1, unaccounted: 0, total: 5 });
  });

  it('is empty for packages that cannot be read', () => {
    expect(
      buildLedger({ parts: { kind: 'ole', names: [] }, lossIds: [], importFailed: true })
    ).toEqual({
      package: 'ole',
      importError: true,
      totals: { mapped: 0, opaque: 0, dropped: 0, unaccounted: 0, total: 0 },
      parts: [],
    });
  });
});

describe('notesDrawings with a relationship that has no type', () => {
  it('reads a relationship whose type is missing as no kind at all', () => {
    const names = ['xl/worksheets/_rels/sheet1.xml.rels'];
    const xml = { 'xl/worksheets/_rels/sheet1.xml.rels': '<Relationships><Relationship Id="a" Target="../comments1.xml"/><Relationship Id="b" Type="http://x/relationships/vmlDrawing" Target="../drawings/vmlDrawing1.vml"/></Relationships>' };
    expect([...notesDrawings({ names, xml })]).toEqual([]);
  });
});

describe('refused parts (the manifest expects the import error)', () => {
  it('counts a mapped part as refused when the import failed and the refusal is by design, as unaccounted when it is not', () => {
    expect(classifyPart('xl/workbook.xml', { ...base, importFailed: true, refusedByDesign: true })).toEqual({
      name: 'xl/workbook.xml',
      status: 'refused',
      rule: 'workbook',
    });
    expect(classifyPart('xl/workbook.xml', { ...base, importFailed: true, refusedByDesign: false }).status).toBe('unaccounted');
    expect(classifyPart('xl/workbook.xml', { ...base, importFailed: true }).status).toBe('unaccounted');
  });

  it('leaves a part alone when the import did not fail, whatever the manifest expects', () => {
    expect(classifyPart('xl/workbook.xml', { ...base, refusedByDesign: true }).status).toBe('mapped');
  });

  it('refuses the VML drawing of notes with the package, and still drops or leaves unaccounted what a rule needs a loss id for', () => {
    const notes = new Set(['xl/drawings/vmlDrawing1.vml']);
    expect(classifyPart('xl/drawings/vmlDrawing1.vml', { lossIds: [], importFailed: true, refusedByDesign: true, notesDrawings: notes }).status).toBe('refused');
    expect(classifyPart('xl/media/a.png', { lossIds: ['xlsx.images'], importFailed: true, refusedByDesign: true }).status).toBe('dropped');
    // nothing covers it: refused is for the parts a successful import would have read, not a way to hide the rest
    expect(classifyPart('xl/media/a.png', { lossIds: [], importFailed: true, refusedByDesign: true }).status).toBe('unaccounted');
    expect(classifyPart('', { ...base, importFailed: true, refusedByDesign: true }).status).toBe('unaccounted');
  });

  it('totals the refused parts, and leaves the key out of a ledger that has none', () => {
    const names = ['[Content_Types].xml', '_rels/.rels', 'docProps/app.xml'];
    const refused = buildLedger({ parts: { kind: 'zip', names }, lossIds: [], importFailed: true, refusedByDesign: true });
    expect(refused.totals).toEqual({ mapped: 0, opaque: 0, dropped: 0, unaccounted: 0, refused: 3, total: 3 });
    expect(refused.parts.every((p) => p.status === 'refused')).toBe(true);
    const unexpected = buildLedger({ parts: { kind: 'zip', names }, lossIds: [], importFailed: true });
    expect(unexpected.totals).toEqual({ mapped: 0, opaque: 0, dropped: 0, unaccounted: 3, total: 3 });
    expect('refused' in unexpected.totals).toBe(false);
  });
});
