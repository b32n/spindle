import { readFileSync } from 'fs';
import { join } from 'path';

// Source-level guards (jest here runs in node without a DOM, so WorkbookCanvas and CanvasGrid cannot be mounted). Comments are stripped first,
// so a line that is commented out does not count.

/** The source without its `//` and `/* *\/` comments (string and template literals are kept whole, so a `//` in a URL is not a comment). */
function stripComments(source: string): string {
  return source.replace(/('(?:[^'\\\n]|\\.)*'|"(?:[^"\\\n]|\\.)*"|`(?:[^`\\]|\\.)*`)|\/\*[\s\S]*?\*\/|\/\/[^\n]*/g, (all, literal) => literal ?? ' ');
}
const squash = (text: string) => text.replace(/\s+/g, ' ').trim();

/** The text between the parenthesis after `open` and its match, whitespace squashed; `undefined` when `open` or the match is missing. */
function callArguments(source: string, open: string): string | undefined {
  const at = source.indexOf(open);
  if (at < 0) return undefined;
  let depth = 0;
  for (let i = at + open.length - 1; i < source.length; i++) {
    if (source[i] === '(') depth++;
    else if (source[i] === ')' && --depth === 0) return squash(source.slice(at + open.length, i));
  }
  return undefined;
}
const read = (name: string) => stripComments(readFileSync(join(__dirname, name), 'utf8'));
const count = (text: string, part: string) => text.split(part).length - 1;

describe('the helpers of this guard', () => {
  it('strip comments and read call arguments', () => {
    expect(squash(stripComments("a(); // b();\n/* c(); */ e('//x');"))).toBe("a(); e('//x');");
    expect(callArguments('x(\n a,\n f(b),\n c\n)', 'x(')).toBe('a, f(b), c');
    expect(callArguments('x(a, (b', 'x(')).toBeUndefined();
  });
});

describe('WorkbookCanvas wires the link following', () => {
  const source = read('WorkbookCanvas.tsx');
  const flat = squash(source);

  it('calls useLinkFollow(workbook, activeCell, navigateRef, ...) once', () => {
    expect(count(source, 'useLinkFollow(')).toBe(1);
    expect(source).toMatch(/import\s*\{\s*useLinkFollow\s*\}\s*from\s*'\.\/useLinkFollow'/);
    expect(callArguments(source, 'useLinkFollow(')?.startsWith('workbook, activeCell, navigateRef,')).toBe(true);
    expect(flat).toContain('const links = useLinkFollow(workbook, activeCell, navigateRef,');
  });

  it('calls the stable followFromKey of the links in the global key handler before the Shift+F2 comments call', () => {
    expect(count(source, 'followLinkKey(e)')).toBe(1);
    expect(flat).toContain('const followLinkKey = links.followFromKey;');
    expect(flat).toContain('if (followLinkKey(e)) return;');
    const follow = source.indexOf('followLinkKey(e)');
    const comments = source.indexOf('openCommentsFromKey(');
    expect(comments).toBeGreaterThan(0);
    expect(follow).toBeGreaterThan(0);
    expect(follow).toBeLessThan(comments);
  });

  it('attaches onClick={links.followFromClick} to the grid area div', () => {
    expect(count(source, 'onClick={links.followFromClick}')).toBe(1);
    const at = source.indexOf('onClick={links.followFromClick}');
    const open = source.lastIndexOf('<div', at);
    expect(source.slice(open, at)).toContain('ref={canvasGridRef}');
  });

  it('renders the filter limit notice once, always in the page, from the active sheet', () => {
    expect(count(source, '<FilterLimitNotice')).toBe(1);
    expect(flat).toContain('<FilterLimitNotice text={filterLimitNotice(workbook.getSheet())} />');
  });

  it('renders <LinkBar only when links.link is defined and the cell is not being edited', () => {
    expect(count(source, '<LinkBar')).toBe(1);
    expect(flat).toContain('{links.link !== undefined && !editingCell && <LinkBar link={links.link} message={links.message} idBase={`link-bar-${linkBarId}`} onFollow={links.follow} />}');
    // (the base is the editor's own useId: two editors on a page share no id)
    expect(flat).toContain('const linkBarId = useId();');
  });

  it('onHyperlink spreads nextLink(url, cell) into setCell', () => {
    expect(callArguments(source, 'nextLink(')).toBe('url, cell');
    const at = source.indexOf('...nextLink(url, cell)');
    expect(at).toBeGreaterThan(0);
    const before = source.slice(Math.max(0, at - 250), at);
    expect(before).toMatch(/workbook\.setCell\(undefined, minRow, minCol, \{\s*\.\.\.cell,\s*$/);
  });
});

describe('CanvasGrid hides the rows the filters hide', () => {
  const source = read('CanvasGrid.tsx');

  it('adds the cached filterHiddenRows(sheet, workbook) to the hidden rows set handed to the renderer state', () => {
    expect(squash(source)).toContain('for (const r of filterHiddenRows(sheet, workbook)) hiddenRows.add(r);');
    expect(squash(source)).toContain('const hiddenRows = new Set<number>();');
    const state = source.match(/const renderState: RenderState = \{([\s\S]*?)\n\s*\};/);
    expect(state).not.toBeNull();
    expect(state![1]).toMatch(/^\s*hiddenRows,$/m);
    expect(state![1]).toMatch(/^\s*filters,$/m);
  });

  it('no longer passes filteredRows', () => {
    expect(source).not.toContain('filteredRows');
  });
});

describe('useLinkFollow', () => {
  const source = read('useLinkFollow.ts');

  it('returns functions made with useCallback (stable)', () => {
    expect(count(source, 'useCallback(')).toBe(4);
    for (const name of ['follow', 'followFromKey', 'followFromClick']) expect(source).toMatch(new RegExp(`const ${name} = useCallback\\(`));
    expect(source).toContain('return { link, message, follow, followFromKey, followFromClick };');
  });

  it('keeps the pending jump in a ref, not in state, and only one useState (the message)', () => {
    expect(source).toContain('const pending = useRef<CellPosition | null>(null);');
    expect(source).toContain('pending.current = cell;');
    expect(count(source, 'useState')).toBe(2); // the import and the one call
    expect(source).not.toMatch(/setPending|\[pending,/);
  });

  it('does not set state inside an effect (react-hooks/set-state-in-effect)', () => {
    const effects = [...source.matchAll(/useEffect\(\(\) => \{([\s\S]*?)\n {2}\}\);/g)].map((m) => m[1]);
    expect(effects).toHaveLength(2);
    for (const body of effects) expect(body).not.toMatch(/\bset[A-Z]\w*\(/);
  });
});

describe('styleToggles', () => {
  it('hands hyperlinkText(cell?.hyperlink) to the toolbar', () => {
    const source = read('styleToggles.ts');
    expect(source).toMatch(/import\s*\{\s*hyperlinkText\s*\}\s*from\s*'@b32nio\/spindle-sheets-core'/);
    expect(squash(source)).toContain('hyperlink: hyperlinkText(cell?.hyperlink),');
  });
});

describe('CanvasGrid leaves Alt+Enter over a link to the link follower', () => {
  it('starts editing on Enter only when the key does not follow a link of the active cell', () => {
    const grid = stripComments(readFileSync(join(__dirname, 'CanvasGrid.tsx'), 'utf8'));
    expect(grid).toContain("if (key === 'Enter' && !editingCell && !readOnly && !keyFollowsLink(e, sheet, activeCell)) {");
    expect(grid).toContain("import { keyFollowsLink } from './linkActions';");
  });
});


describe('the filter dropdown lists, and a list filter keeps, the text the cells show', () => {
  it('WorkbookCanvas hands the display (formats and date system) to the FilterModal, which lists display texts and makes an immutable list', () => {
    const canvas = squash(read('WorkbookCanvas.tsx'));
    expect(canvas).toContain('display={filterDisplayOf(workbook)}');
    const modal = squash(read('FilterModal.tsx'));
    expect(modal).toContain('FilterManager.getUniqueColumnValues(sheet, column, undefined, display)');
    expect(modal).toContain("values: frozenValues(Array.from(selectedValues).filter(");
  });
});
