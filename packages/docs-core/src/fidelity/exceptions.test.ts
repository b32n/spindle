import {
  DERIVED_TABLE_GRID,
  HYPERLINK_RUN_STYLE,
  HYPERLINK_STYLE_VALUE,
  ROUNDTRIP_EXCEPTIONS,
  exceptionStats,
  hitIsValid,
  matchException,
  nodeAt,
  roundtripExceptions,
} from '../../../../scripts/docx-fidelity/exceptions';
import { diffModels } from '../../../../scripts/docx-fidelity/diff';
import type { ReportFile } from '../../../../scripts/fidelity-core/report';
import type { DiffEntry, Json } from '../../../../scripts/fidelity-core/types';

const text = (t: string): Json => ({ type: 'text', text: t });
const link = (t: string, extra: Json = {}): Json => ({ type: 'link', text: t, href: 'https://example.com', ...(extra as object) });
const cell = (extra: Json = {}): Json => ({ type: 'cell', content: [text('c')], ...(extra as object) });
const table = (rows: Json[][], extra: Json = {}): Json => ({ type: 'table', rows: rows.map((cells) => ({ cells })), ...(extra as object) });
const doc = (...blocks: Json[]): Json => ({ sections: [{ blocks }] });
const para = (...content: Json[]): Json => ({ type: 'paragraph', content });

const added = (path: string, after: string): DiffEntry => ({ path, kind: 'added', after });
const styleEntry = (path = 'sections[0].blocks[0].content[1].style', after = HYPERLINK_STYLE_VALUE): DiffEntry => added(path, after);

describe('the named round-trip exceptions', () => {
  it('lists exactly two, each with its description', () => {
    expect(ROUNDTRIP_EXCEPTIONS.map((e) => e.name)).toEqual([HYPERLINK_RUN_STYLE, DERIVED_TABLE_GRID]);
    for (const e of ROUNDTRIP_EXCEPTIONS) expect(e.description.length).toBeGreaterThan(20);
  });

  it('walks a path through arrays and objects', () => {
    const m = doc(para(text('a'), link('b')));
    expect(nodeAt(m, 'sections[0].blocks[0].content[1]')).toMatchObject({ type: 'link' });
    expect(nodeAt(m, 'sections[0].blocks[3].content')).toBeUndefined();
    expect(nodeAt(m, 'sections[0].blocks[0].content[1].text.deeper')).toBeUndefined();
    expect(nodeAt(m, '')).toBe(m);
  });

  describe('hyperlink-run-style', () => {
    const before = doc(para(text('see '), link('this')));
    it('accepts an added style of exactly the hyperlink value on a link run with no style', () => {
      expect(matchException(styleEntry(), before, [])).toBe(HYPERLINK_RUN_STYLE);
    });
    it('does not accept a changed entry, a different value, a removed entry, a text run, a link that had a style or a missing run', () => {
      expect(matchException({ ...styleEntry(), kind: 'changed', before: '{}' }, before, [])).toBeNull();
      expect(matchException({ path: styleEntry().path, kind: 'removed', before: HYPERLINK_STYLE_VALUE }, before, [])).toBeNull();
      expect(matchException(styleEntry(undefined, '{"underline":true,"color":"#ff0000"}'), before, [])).toBeNull();
      expect(matchException(styleEntry(undefined, '{"underline":true}'), before, [])).toBeNull();
      expect(matchException(styleEntry(undefined, '{"color":"#0563c1","underline":true}'), before, [])).toBeNull();
      expect(matchException(styleEntry('sections[0].blocks[0].content[0].style'), before, [])).toBeNull();
      expect(matchException(styleEntry(), doc(para(text('see '), link('this', { style: { bold: true } }))), [])).toBeNull();
      expect(matchException(styleEntry('sections[0].blocks[0].content[5].style'), before, [])).toBeNull();
      expect(matchException(styleEntry('sections[0].blocks[0].style'), before, [])).toBeNull();
      expect(matchException({ path: styleEntry().path, kind: 'added' }, before, [])).toBeNull();
    });
  });

  describe('derived-table-grid', () => {
    const before = doc(para(text('x')), table([[cell()]]));
    const tablePath = 'sections[0].blocks[1]';
    const grid = added(`${tablePath}.colWidths`, '[624]');
    const cellEntry = added(`${tablePath}.rows[0].cells[0].colwidth`, '[624]');
    it('accepts the derived grid of a table that had none, and the widths of its cells', () => {
      expect(matchException(grid, before, [grid, cellEntry])).toBe(DERIVED_TABLE_GRID);
      expect(matchException(cellEntry, before, [grid, cellEntry])).toBe(DERIVED_TABLE_GRID);
    });
    it('accepts a table of several columns and a spanning cell', () => {
      const wide = doc(table([[cell(), cell({ colspan: 2 })]]));
      const g = added('sections[0].blocks[0].colWidths', '[208,208,208]');
      const c0 = added('sections[0].blocks[0].rows[0].cells[0].colwidth', '[208]');
      const c1 = added('sections[0].blocks[0].rows[0].cells[1].colwidth', '[208,208]');
      expect(matchException(g, wide, [g, c0, c1])).toBe(DERIVED_TABLE_GRID);
      expect(matchException(c0, wide, [g, c0, c1])).toBe(DERIVED_TABLE_GRID);
      expect(matchException(c1, wide, [g, c0, c1])).toBe(DERIVED_TABLE_GRID);
      const wrongSpan = added('sections[0].blocks[0].rows[0].cells[1].colwidth', '[208]');
      expect(matchException(wrongSpan, wide, [g, wrongSpan])).toBeNull();
      const oversized = added('sections[0].blocks[0].rows[0].cells[0].colwidth', '[208,208]');
      expect(matchException(oversized, wide, [g, oversized])).toBeNull();
      const elsewhere = added('sections[0].blocks[0].rows[0].cells[0].colwidth', '[300]');
      expect(matchException(elsewhere, wide, [g, elsewhere])).toBeNull();
    });
    it('does not accept a changed or removed grid, a grid the table had, the wrong widths, or a grid of another block', () => {
      expect(matchException({ ...grid, kind: 'changed', before: '[300]' }, before, [grid])).toBeNull();
      expect(matchException({ path: grid.path, kind: 'removed', before: '[624]' }, before, [])).toBeNull();
      expect(matchException({ ...cellEntry, kind: 'changed', before: '[1]' }, before, [grid])).toBeNull();
      const had = doc(para(text('x')), table([[cell()]], { colWidths: [100] }));
      expect(matchException(grid, had, [grid])).toBeNull();
      expect(matchException(added(grid.path, '[100]'), before, [])).toBeNull();
      expect(matchException(added(grid.path, '[624,0]'), before, [])).toBeNull();
      expect(matchException(added(grid.path, '[312,312]'), before, [])).toBeNull();
      expect(matchException(added(grid.path, '[]'), before, [])).toBeNull();
      expect(matchException(added(grid.path, '["a"]'), before, [])).toBeNull();
      expect(matchException(added(grid.path, '{'), before, [])).toBeNull();
      expect(matchException({ path: grid.path, kind: 'added' }, before, [])).toBeNull();
      expect(matchException(added('sections[0].blocks[0].colWidths', '[624]'), before, [])).toBeNull();
      expect(matchException(added('sections[0].blocks[9].colWidths', '[624]'), before, [])).toBeNull();
    });
    it('does not accept the width of a cell whose table grid is not itself an accepted entry, or a cell that had a width', () => {
      expect(matchException(cellEntry, before, [])).toBeNull();
      expect(matchException(cellEntry, before, [added(grid.path, '[100]')])).toBeNull();
      expect(matchException(cellEntry, before, [{ ...grid, kind: 'changed' }])).toBeNull();
      expect(matchException(cellEntry, doc(para(text('x')), table([[cell({ colwidth: [5] })]])), [grid])).toBeNull();
      expect(matchException(added(`${tablePath}.rows[0].cells[0].colwidth`, '[1,2]'), before, [grid])).toBeNull();
      expect(matchException(added(`${tablePath}.rows[0].cells[4].colwidth`, '[624]'), before, [grid])).toBeNull();
    });
    it('counts no columns for a node that is not a table with rows', () => {
      const odd = doc({ type: 'table' }, { type: 'table', rows: [{}, { cells: [{ colspan: 0 }] }] });
      expect(matchException(added('sections[0].blocks[0].colWidths', '[624]'), odd, [])).toBeNull();
      expect(matchException(added('sections[0].blocks[1].colWidths', '[624]'), odd, [])).toBe(DERIVED_TABLE_GRID);
    });
  });

  it('matches nothing else', () => {
    const before = doc(para(text('a')));
    expect(matchException(added('sections[0].blocks[0].content[0].bold', 'true'), before, [])).toBeNull();
    expect(matchException(added('sections[0].blocks[1]', '{}'), before, [])).toBeNull();
  });

  describe('on a real diff', () => {
    it('finds the hits of a round trip, and only those', () => {
      const before = doc(para(text('see '), link('this')), table([[cell()]]));
      const after = doc(para(text('see '), link('this', { style: { underline: true, color: '#0563c1' } })), table([[cell({ colwidth: [624] })]], { colWidths: [624] }));
      const diff = diffModels(before, after);
      expect(diff.total).toBe(3);
      expect(roundtripExceptions(diff, before)).toEqual([
        { name: HYPERLINK_RUN_STYLE, path: 'sections[0].blocks[0].content[1].style' },
        { name: DERIVED_TABLE_GRID, path: 'sections[0].blocks[1].colWidths' },
        { name: DERIVED_TABLE_GRID, path: 'sections[0].blocks[1].rows[0].cells[0].colwidth' },
      ]);
    });
    it('does not except a differing style, a changed run or an extra difference beside the exceptions', () => {
      const before = doc(para(text('see '), link('this')));
      const bold = diffModels(before, doc(para(text('see '), link('this', { style: { bold: true } }))));
      expect(roundtripExceptions(bold, before)).toEqual([]);
      const changed = diffModels(before, doc(para(text('see '), link('that', { style: { underline: true, color: '#0563c1' } }))));
      expect(roundtripExceptions(changed, before)).toHaveLength(0);
      expect(changed.total).toBe(2);
    });
    it('has no hits without a diff or a model', () => {
      expect(roundtripExceptions(null, doc())).toEqual([]);
      expect(roundtripExceptions(diffModels(doc(), doc()), null)).toEqual([]);
    });
  });

  describe('hitIsValid', () => {
    const grid = added('sections[0].blocks[1].colWidths', '[624]');
    const cellEntry = added('sections[0].blocks[1].rows[0].cells[0].colwidth', '[624]');
    const style = styleEntry();
    it('accepts the shapes of the two exceptions', () => {
      expect(hitIsValid({ name: HYPERLINK_RUN_STYLE, path: style.path }, [style])).toBe(true);
      expect(hitIsValid({ name: DERIVED_TABLE_GRID, path: grid.path }, [grid])).toBe(true);
      expect(hitIsValid({ name: DERIVED_TABLE_GRID, path: cellEntry.path }, [grid, cellEntry])).toBe(true);
    });
    it('rejects an unknown name, a missing or non-added entry, a wrong value or path, and a cell without its grid entry', () => {
      expect(hitIsValid({ name: 'anything-else', path: style.path }, [style])).toBe(false);
      expect(hitIsValid({ name: HYPERLINK_RUN_STYLE, path: 'x' }, [style])).toBe(false);
      expect(hitIsValid({ name: HYPERLINK_RUN_STYLE, path: style.path }, [{ ...style, kind: 'changed' }])).toBe(false);
      expect(hitIsValid({ name: HYPERLINK_RUN_STYLE, path: style.path }, [styleEntry(undefined, '{"bold":true}')])).toBe(false);
      expect(hitIsValid({ name: HYPERLINK_RUN_STYLE, path: grid.path }, [grid])).toBe(false);
      expect(hitIsValid({ name: DERIVED_TABLE_GRID, path: style.path }, [style])).toBe(false);
      expect(hitIsValid({ name: DERIVED_TABLE_GRID, path: grid.path }, [added(grid.path, '[]')])).toBe(false);
      expect(hitIsValid({ name: DERIVED_TABLE_GRID, path: cellEntry.path }, [cellEntry])).toBe(false);
      expect(hitIsValid({ name: DERIVED_TABLE_GRID, path: cellEntry.path }, [{ ...grid, kind: 'changed' }, cellEntry])).toBe(false);
      expect(hitIsValid({ name: DERIVED_TABLE_GRID, path: cellEntry.path }, [grid, added(cellEntry.path, 'x')])).toBe(false);
    });
  });

  describe('exceptionStats', () => {
    const diff = (entries: DiffEntry[], total = entries.length) => ({ total, added: total, removed: 0, changed: 0, byField: {}, before: {}, after: {}, entries, truncated: total > entries.length });
    const file = (id: string, entries: DiffEntry[], hits: Array<{ name: string; path: string }> | undefined, total?: number, status = 'ok'): ReportFile =>
      ({
        id,
        roundtrip: { status, diff: diff(entries, total) },
        ...(hits && { roundtripExceptions: hits }),
      }) as unknown as ReportFile;
    const grid = added('sections[0].blocks[1].colWidths', '[624]');
    const cellEntry = added('sections[0].blocks[1].rows[0].cells[0].colwidth', '[624]');
    const style = styleEntry();

    it('splits the raw differences into the covered and the remaining, by exception and file', () => {
      const s = exceptionStats([
        file('a', [style], [{ name: HYPERLINK_RUN_STYLE, path: style.path }]),
        file('b', [grid, cellEntry], [
          { name: DERIVED_TABLE_GRID, path: grid.path },
          { name: DERIVED_TABLE_GRID, path: cellEntry.path },
        ]),
        file('c', [], undefined),
      ]);
      expect(s).toEqual({
        raw: 3,
        hits: 3,
        invalid: 0,
        remaining: 0,
        byName: [
          { name: HYPERLINK_RUN_STYLE, hits: 1, files: [{ id: 'a', hits: 1 }] },
          { name: DERIVED_TABLE_GRID, hits: 2, files: [{ id: 'b', hits: 2 }] },
        ],
      });
    });
    it('leaves a difference nothing covers as remaining, also beside the exceptions', () => {
      const other: DiffEntry = { path: 'sections[0].blocks[0].text', kind: 'changed', before: '"a"', after: '"b"' };
      const s = exceptionStats([file('a', [style, other], [{ name: HYPERLINK_RUN_STYLE, path: style.path }])]);
      expect(s).toMatchObject({ raw: 2, hits: 1, remaining: 1, invalid: 0 });
      const truncated = exceptionStats([file('a', [style], [{ name: HYPERLINK_RUN_STYLE, path: style.path }], 5)]);
      expect(truncated.remaining).toBe(4);
    });
    it('counts an invalid hit as no cover, and a path listed twice once', () => {
      const s = exceptionStats([file('a', [style], [{ name: 'made-up', path: style.path }])]);
      expect(s).toMatchObject({ raw: 1, hits: 0, invalid: 1, remaining: 1, byName: [] });
      const twice = exceptionStats([
        file('a', [style], [
          { name: HYPERLINK_RUN_STYLE, path: style.path },
          { name: HYPERLINK_RUN_STYLE, path: style.path },
        ]),
      ]);
      expect(twice).toMatchObject({ raw: 1, hits: 1, invalid: 1, remaining: 0 });
    });
    it('counts only the files that round-tripped, and a file with no diff as clean', () => {
      const s = exceptionStats([file('a', [style], [{ name: HYPERLINK_RUN_STYLE, path: style.path }], 1, 'export-error'), { id: 'b', roundtrip: { status: 'ok', diff: null } } as unknown as ReportFile]);
      expect(s).toMatchObject({ raw: 0, hits: 0, remaining: 0 });
    });
    it('adds the hits of one exception in several files', () => {
      const s = exceptionStats([
        file('a', [style], [{ name: HYPERLINK_RUN_STYLE, path: style.path }]),
        file('b', [style], [{ name: HYPERLINK_RUN_STYLE, path: style.path }]),
      ]);
      expect(s.byName).toEqual([{ name: HYPERLINK_RUN_STYLE, hits: 2, files: [{ id: 'a', hits: 1 }, { id: 'b', hits: 1 }] }]);
    });
  });
});
