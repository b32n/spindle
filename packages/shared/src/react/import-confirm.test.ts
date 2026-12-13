import { createElement as h } from 'react';
import { renderToStaticMarkup } from 'react-dom/server';
import type { ImportLossItem, ImportLossReport } from '../export/loss';

// The dialog portals into document.body; render it in place for static markup.
jest.mock('react-dom', () => ({
  ...jest.requireActual('react-dom'),
  createPortal: (node: unknown) => node,
}));
import { ImportConfirmDialog, ROOM_REPLACED_REPORT_ID, skipsConfirmation, useImportConfirm } from './import-confirm';

(globalThis as { document?: unknown }).document = { body: {} }; // only the portal target; effects do not run in static markup

const item = (id: string, state?: ImportLossItem['state']): ImportLossItem => ({
  id,
  label: id,
  count: 2,
  effect: 'because',
  ...(state && { state }),
});
const render = (items: ImportLossItem[]) =>
  renderToStaticMarkup(
    h(ImportConfirmDialog, {
      fileName: 'f.pptx',
      report: { format: 'pptx', items } as ImportLossReport,
      onConfirm() {},
      onCancel() {},
    })
  );

describe('ImportConfirmDialog', () => {
  it('renders a report without states as one "will be lost" list (unchanged)', () => {
    const html = render([item('a'), item('b')]);
    expect(html).toContain('and the following will be lost:');
    expect(html).toContain('data-testid="import-loss-list"');
    expect(html).not.toContain('import-loss-kept-list');
    expect(html.match(/<li/g)).toHaveLength(2);
    expect(html).toContain('2 × a — because');
  });

  it('groups kept and lost items separately once any item has a state', () => {
    const html = render([item('chart', 'kept'), item('macro'), item('fmt', 'approximated')]);
    expect(html).toContain('Will be lost:');
    expect(html).toContain('Kept, not editable (saved back unchanged):');
    expect(html).toContain('Imported approximately:');
    const lost = html.slice(
      html.indexOf('data-testid="import-loss-list"'),
      html.indexOf('Imported approximately')
    );
    expect(lost).toContain('macro');
    expect(lost).not.toContain('chart');
    const kept = html.slice(html.indexOf('data-testid="import-loss-kept-list"'));
    expect(kept).toContain('2 × chart — because');
    expect(kept).not.toContain('macro');
    expect(html).toContain('Import anyway');
    expect(html).toContain('can’t be fully imported');
  });

  it('with only kept items says nothing is lost and offers Import, not Import anyway (also with an unstated item or an approximated one it does not)', () => {
    const html = render([item('chart', 'kept'), item('table', 'kept')]);
    expect(html).toContain('Nothing in this file is lost.');
    expect(html).not.toContain('Import anyway');
    expect(html).not.toContain('can’t be fully imported');
    expect(html).toMatch(/>Import<\/button>/);
    expect(html).toContain('import-loss-kept-list');
    expect(render([item('chart', 'kept'), item('fmt', 'approximated')])).toContain('Import anyway');
    expect(render([item('chart', 'kept'), item('macro')])).toContain('Import anyway');
  });

  it('omits the empty groups', () => {
    const html = render([item('chart', 'kept')]);
    expect(html).not.toContain('Will be lost:');
    expect(html).not.toContain('import-loss-list"');
    expect(html).not.toContain('approximated');
    expect(html).toContain('import-loss-kept-list');
  });
});

describe('ImportConfirmDialog for a shared workbook (S15)', () => {
  const room = (...others: ImportLossItem[]) => [...others, { ...item(ROOM_REPLACED_REPORT_ID, 'lost'), label: 'the shared workbook' }];

  it('says in the room’s words what is replaced for everyone, as a list, and offers Replace the shared workbook / Cancel', () => {
    const html = render(room());
    expect(html).toContain('Replace the shared workbook with “f.pptx”?');
    expect(html).toContain('data-testid="import-room-list"');
    expect(html).toContain('Undo cannot bring them back');
    expect(html).toContain('only one of the two files stays');
    expect(html).toContain('Nothing in this file is lost.');
    expect(html).toContain('Replace the shared workbook</button>');
    expect(html).toContain('Cancel');
    // (not the dialog of a file that cannot be fully imported, and the room's own line is not one of the file's losses)
    expect(html).not.toContain('can’t be fully imported');
    expect(html).not.toContain('Will be lost:');
    expect(html).not.toContain('Import anyway');
  });

  it('lists what the file itself loses, kept and approximated after the room’s list', () => {
    const html = render(room(item('macro', 'lost'), item('chart', 'kept')));
    expect(html).toContain('This file contains things that can’t be fully imported:');
    expect(html).toContain('Will be lost:');
    expect(html).toContain('macro');
    expect(html).toContain('Kept, not editable');
    expect(html).not.toContain('Nothing in this file is lost.');
    expect(html.indexOf('import-room-list')).toBeLessThan(html.indexOf('Will be lost:'));
  });

  it('never skips the question for a shared workbook, whatever the mode; it skips it for an empty report and, with never, for a workbook that is not shared', () => {
    const report = (items: ImportLossItem[]) => ({ format: 'xlsx', items } as ImportLossReport);
    expect(skipsConfirmation(report([]), 'dialog')).toBe(true);
    expect(skipsConfirmation(report([item('a')]), 'never')).toBe(true);
    expect(skipsConfirmation(report([item('a')]), 'dialog')).toBe(false);
    expect(skipsConfirmation(report(room()), 'never')).toBe(false);
    expect(skipsConfirmation(report(room()), () => true)).toBe(false);
  });
});

describe('useImportConfirm (the Open flow)', () => {
  /** Renders a component that calls the hook, and returns the `confirm` it handed out. */
  function confirmOf(mode: Parameters<typeof useImportConfirm>[0]) {
    let confirm: ReturnType<typeof useImportConfirm>['confirm'] | undefined;
    function Harness() {
      confirm = useImportConfirm(mode).confirm;
      return null;
    }
    renderToStaticMarkup(h(Harness));
    return confirm as NonNullable<typeof confirm>;
  }
  const file = { name: 'f.xlsx' } as File;
  const report = (items: ImportLossItem[]) => ({ format: 'xlsx', items } as ImportLossReport);
  const room = { ...item(ROOM_REPLACED_REPORT_ID, 'lost') };

  it('goes ahead without asking for an empty report, and for a loss with never; asks the host for a shared workbook even with never being a function', async () => {
    expect(await confirmOf('dialog')(file, report([]))).toBe(true);
    expect(await confirmOf('never')(file, report([item('a')]))).toBe(true);
    const asked: ImportLossReport[] = [];
    expect(await confirmOf((r) => (asked.push(r), false))(file, report([item('a'), room]))).toBe(false);
    expect(await confirmOf(() => true)(file, report([item('a')]))).toBe(true);
    expect(asked).toHaveLength(1);
  });
});

describe('ImportConfirmDialog: the offer to split a CSV at the delimiter it found', () => {
  const csvReport = (delimiter: ';' | '\t'): ImportLossReport => ({
    format: 'csv',
    items: [{ id: 'csv.delimiter', label: `${delimiter === ';' ? 'semicolon' : 'tab'}-separated line(s)`, count: 3, effect: 'only commas split columns', delimiter }],
  });
  const dialog = (report: ImportLossReport, onUseDelimiter?: (d: ',' | ';' | '\t') => void) =>
    renderToStaticMarkup(h(ImportConfirmDialog, { fileName: 'f.csv', report, onConfirm() {}, onCancel() {}, onUseDelimiter }));

  it('adds a Split at <delimiter>s button, and keeps Import anyway beside it', () => {
    const semi = dialog(csvReport(';'), () => {});
    expect(semi).toContain('Split at semicolons');
    expect(semi).toContain('Import anyway');
    expect(dialog(csvReport('\t'), () => {})).toContain('Split at tabs');
  });

  it('shows no offer without a handler, for a report that has no csv.delimiter item, or one that names no delimiter', () => {
    expect(dialog(csvReport(';'))).not.toContain('Split at');
    expect(dialog({ format: 'csv', items: [item('a')] }, () => {})).not.toContain('Split at');
    const bare = { format: 'csv', items: [{ ...item('csv.delimiter'), delimiter: undefined }] } as ImportLossReport;
    expect(dialog(bare, () => {})).not.toContain('Split at');
  });
});
