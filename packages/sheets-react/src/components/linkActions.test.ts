import { WorkbookImpl } from '@b32nio/spindle-sheets-core';
import type { CellHyperlink } from '@b32nio/spindle-sheets-core';
import { describeLink, enterStartsEditing, followCellLink, followLabel, followLinkFromKey, isLinkClick, keyFollowsLink, linkOf, nextLink, openExternalLink } from './linkActions';

function fakeHost() {
  const anchors: Array<{ href: string; rel: string; target: string; clicks: number; click(): void }> = [];
  return {
    anchors,
    createElement: () => {
      const a = { href: '', rel: '', target: '', clicks: 0, click() { a.clicks++; } };
      anchors.push(a);
      return a;
    },
  };
}

describe('openExternalLink', () => {
  it.each(['http://example.com/a', 'https://example.com/b?q=1'])('%s opens in a new tab with rel noopener noreferrer', (url) => {
    const host = fakeHost();
    expect(openExternalLink(url, host)).toBe(true);
    expect(host.anchors).toHaveLength(1);
    expect(host.anchors[0].target).toBe('_blank');
    expect(host.anchors[0].rel).toBe('noopener noreferrer');
    expect(host.anchors[0].clicks).toBe(1);
    expect(host.anchors[0].href.startsWith(url.slice(0, 12))).toBe(true);
  });

  it.each(['mailto:a@b.com', 'tel:+15551234'])('%s is clicked without a target (the page stays)', (url) => {
    const host = fakeHost();
    expect(openExternalLink(url, host)).toBe(true);
    expect(host.anchors[0].target).toBe('');
    expect(host.anchors[0].rel).toBe('noopener noreferrer');
    expect(host.anchors[0].clicks).toBe(1);
  });

  const refused: Array<[string, unknown]> = [
    ['javascript:', 'javascript:alert(1)'],
    ['file:', 'file:///etc/passwd'],
    ['data:', 'data:text/html,<script>1</script>'],
    ['relative', '/path/only'],
    ['relative dots', '../x'],
    ['empty', ''],
    ['object', { url: 'https://x.com', tooltip: 't' }],
    ['null', null],
    ['leading space javascript', ' javascript:alert(1)'],
    ['tab inside scheme', 'java\tscript:alert(1)'],
    ['leading tab', '\tjavascript:alert(1)'],
    ['newline inside scheme', 'java\nscript:alert(1)'],
    ['mixed case', 'JaVaScRiPt:alert(1)'],
    ['percent encoded', '%6aavascript:alert(1)'],
    ['percent encoded colon', 'javascript%3Aalert(1)'],
    ['a space inside an http address', 'https://a b'],
    ['an ideographic space inside', 'https://a\u3000b'],
    ['too long', 'https://example.com/' + 'a'.repeat(2100)],
  ];
  it.each(refused)('refuses %s: no anchor is created or clicked', (_n, url) => {
    const host = fakeHost();
    expect(openExternalLink(url as string, host)).toBe(false);
    expect(host.anchors).toHaveLength(0);
  });
});

describe('linkOf, describeLink, followLabel', () => {
  it('linkOf checks the stored value again', () => {
    expect(linkOf(undefined)).toBeUndefined();
    expect(linkOf({})).toBeUndefined();
    expect(linkOf({ hyperlink: 'https://a.com' })).toBe('https://a.com');
    expect(linkOf({ hyperlink: 'javascript:alert(1)' as never })).toBeUndefined();
    expect(linkOf({ hyperlink: 'https://a b' as never })).toBeUndefined();
    // a plain space of a phone number is shown as the encoded address
    expect(linkOf({ hyperlink: 'tel:+1 555 1234' as never })).toBe('tel:+1%20555%201234');
    expect(linkOf({ hyperlink: { location: "'My Sheet'!A1" } })).toEqual({ location: "'My Sheet'!A1" });
    expect(linkOf({ hyperlink: { location: 'Sheet2!A1', tooltip: 'tip' } })).toEqual({ location: 'Sheet2!A1', tooltip: 'tip' });
  });

  it('describeLink gives the target, tooltip and whether it is internal', () => {
    expect(describeLink('https://a.com')).toEqual({ target: 'https://a.com', tooltip: undefined, internal: false });
    expect(describeLink({ url: 'https://a.com', tooltip: 't' })).toEqual({ target: 'https://a.com', tooltip: 't', internal: false });
    expect(describeLink({ location: 'B2', tooltip: 'u' })).toEqual({ target: 'B2', tooltip: 'u', internal: true });
    expect(describeLink({ location: 'B2' })).toEqual({ target: 'B2', tooltip: undefined, internal: true });
  });

  it('followLabel says Open for an address and Go to for a place', () => {
    expect(followLabel('https://a.com')).toBe('Open https://a.com');
    expect(followLabel({ url: 'mailto:a@b.c' })).toBe('Open mailto:a@b.c');
    expect(followLabel({ location: 'Sheet2!A1' })).toBe('Go to Sheet2!A1');
  });
});

describe('followCellLink', () => {
  function book() {
    const wb = new WorkbookImpl('b', 'B');
    const s1 = wb.activeSheetId;
    const s2 = wb.addSheet('Other').id;
    const s3 = wb.addSheet('Secret').id;
    wb.setSheetVisibility(s3, 'hidden');
    wb.addDefinedName({ name: 'Target', refersTo: 'Other!$C$4:$D$5' });
    const opened: string[] = [];
    const jumps: Array<[string, { row: number; col: number }]> = [];
    let openResult = true;
    const deps = {
      open: (u: string) => (opened.push(u), openResult),
      jump: (id: string, cell: { row: number; col: number }) => void jumps.push([id, cell]),
    };
    return { wb, s1, s2, s3, opened, jumps, deps, refuseOpen: () => { openResult = false; } };
  }

  it('an external string or object link is opened', () => {
    const { wb, s1, opened, jumps, deps } = book();
    expect(followCellLink(wb, s1, { hyperlink: 'https://a.com' }, deps)).toBe('');
    expect(followCellLink(wb, s1, { hyperlink: { url: 'mailto:a@b.c', tooltip: 't' } }, deps)).toBe('');
    expect(opened).toEqual(['https://a.com', 'mailto:a@b.c']);
    expect(jumps).toEqual([]);
  });

  it('a phone address with plain spaces is opened as the encoded address, and one with a space in an http address is refused', () => {
    const { wb, s1, opened, deps } = book();
    expect(followCellLink(wb, s1, { hyperlink: 'tel:+1 555 1234' as never }, deps)).toBe('');
    expect(opened).toEqual(['tel:+1%20555%201234']);
    expect(followCellLink(wb, s1, { hyperlink: 'https://a b' as never }, deps)).toBe('There is no link in this cell.');
    expect(opened).toHaveLength(1);
  });

  it('an internal link jumps to the top-left cell of its place', () => {
    const { wb, s1, s2, opened, jumps, deps } = book();
    expect(followCellLink(wb, s1, { hyperlink: { location: 'B3' } }, deps)).toBe('');
    expect(followCellLink(wb, s1, { hyperlink: { location: 'Other!D5:C4' } }, deps)).toBe('');
    expect(followCellLink(wb, s1, { hyperlink: { location: 'Target' } }, deps)).toBe('');
    expect(jumps).toEqual([
      [s1, { row: 2, col: 1 }],
      [s2, { row: 3, col: 2 }],
      [s2, { row: 3, col: 2 }],
    ]);
    expect(opened).toEqual([]);
  });

  it('a place that is not there is a message and nothing moves', () => {
    const { wb, s1, jumps, opened, deps } = book();
    const say = (location: string) => followCellLink(wb, s1, { hyperlink: { location } }, deps);
    expect(say('Nowhere!A1')).toMatch(/not in this workbook/);
    expect(say('NoSuchName')).toMatch(/not a cell, a range or a name/);
    expect(say('Secret!A1')).toBe('The sheet is hidden.');
    expect(say('A9999999')).toBe('That place is outside the sheet.');
    expect(jumps).toEqual([]);
    expect(opened).toEqual([]);
  });

  it('a cell with no link says so', () => {
    const { wb, s1, jumps, opened, deps } = book();
    expect(followCellLink(wb, s1, undefined, deps)).toBe('There is no link in this cell.');
    expect(followCellLink(wb, s1, {}, deps)).toBe('There is no link in this cell.');
    expect(jumps).toEqual([]);
    expect(opened).toEqual([]);
  });

  it('a hostile hyperlink in the cell is a message and nothing is called', () => {
    const { wb, s1, jumps, opened, deps } = book();
    expect(followCellLink(wb, s1, { hyperlink: 'javascript:alert(1)' as never }, deps)).toBe('There is no link in this cell.');
    expect(followCellLink(wb, s1, { hyperlink: { url: 'data:text/html,x' } as never }, deps)).toBe('There is no link in this cell.');
    expect(jumps).toEqual([]);
    expect(opened).toEqual([]);
  });

  it('an address the page refuses to open is a message', () => {
    const { wb, s1, deps, refuseOpen } = book();
    refuseOpen();
    expect(followCellLink(wb, s1, { hyperlink: 'https://a.com' }, deps)).toBe('This address cannot be opened.');
  });
});

describe('followLinkFromKey', () => {
  const key = (over: Partial<{ key: string; altKey: boolean; ctrlKey: boolean; metaKey: boolean; shiftKey: boolean }> = {}) => {
    const e = { key: 'Enter', altKey: true, ctrlKey: false, metaKey: false, shiftKey: false, prevented: 0, preventDefault() { e.prevented++; }, ...over };
    return e;
  };

  it('Alt+Enter with a link follows it and prevents the default once', () => {
    const e = key();
    let followed = 0;
    expect(followLinkFromKey(e, true, () => followed++)).toBe(true);
    expect(followed).toBe(1);
    expect(e.prevented).toBe(1);
  });

  it.each([
    ['ctrl', { ctrlKey: true }],
    ['meta', { metaKey: true }],
    ['shift', { shiftKey: true }],
    ['no alt', { altKey: false }],
    ['other key', { key: 'a' }],
    ['Escape', { key: 'Escape' }],
  ])('%s: not used, default not prevented', (_n, over) => {
    const e = key(over);
    let followed = 0;
    expect(followLinkFromKey(e, true, () => followed++)).toBe(false);
    expect(followed).toBe(0);
    expect(e.prevented).toBe(0);
  });

  it('without a link the key is not used', () => {
    const e = key();
    let followed = 0;
    expect(followLinkFromKey(e, false, () => followed++)).toBe(false);
    expect(followed).toBe(0);
    expect(e.prevented).toBe(0);
  });
});

describe('isLinkClick', () => {
  const click = (over: Record<string, unknown> = {}) => ({ button: 0, ctrlKey: true, metaKey: false, shiftKey: false, altKey: false, target: { tagName: 'CANVAS' } as object | null, ...over });

  it('is the primary button with ctrl or meta on the canvas', () => {
    expect(isLinkClick(click())).toBe(true);
    expect(isLinkClick(click({ ctrlKey: false, metaKey: true }))).toBe(true);
  });

  it.each([
    ['no modifier', { ctrlKey: false }],
    ['shift', { shiftKey: true }],
    ['alt', { altKey: true }],
    ['middle button', { button: 1 }],
    ['right button', { button: 2 }],
    ['other element', { target: { tagName: 'DIV' } }],
    ['null target', { target: null }],
    ['target without tag', { target: {} }],
    ['lowercase tag', { target: { tagName: 'canvas' } }],
  ])('is not a link click: %s', (_n, over) => {
    expect(isLinkClick(click(over))).toBe(false);
  });
});

describe('nextLink', () => {
  const existing: CellHyperlink = 'https://old.com';

  it('an empty text removes the link and keeps the value', () => {
    expect(nextLink('', { hyperlink: existing, value: 'x' })).toEqual({ hyperlink: undefined, value: 'x' });
    expect(nextLink('   ', { hyperlink: existing, value: 5 })).toEqual({ hyperlink: undefined, value: 5 });
    expect(nextLink('', undefined)).toEqual({ hyperlink: undefined, value: null });
  });

  it('a valid address replaces the link', () => {
    expect(nextLink('https://new.com', { hyperlink: existing, value: 'x' })).toEqual({ hyperlink: 'https://new.com', value: 'x' });
  });

  it('a phone number typed with spaces is kept encoded, and shown as the link text', () => {
    expect(nextLink('tel:+1 555 1234', undefined)).toEqual({ hyperlink: 'tel:+1%20555%201234', value: 'tel:+1%20555%201234' });
    expect(nextLink('https://a b', { value: 'x' })).toEqual({ hyperlink: undefined, value: 'x' });
  });

  it('#Sheet2!A1 becomes an internal link', () => {
    expect(nextLink('#Sheet2!A1', { value: 'x' }).hyperlink).toEqual({ location: 'Sheet2!A1' });
  });

  it('an invalid text keeps the existing link (checked again), or none', () => {
    expect(nextLink('javascript:alert(1)', { hyperlink: existing, value: 'x' })).toEqual({ hyperlink: existing, value: 'x' });
    expect(nextLink('javascript:alert(1)', { hyperlink: 'javascript:1' as never, value: 'x' })).toEqual({ hyperlink: undefined, value: 'x' });
    expect(nextLink('not a link', undefined)).toEqual({ hyperlink: undefined, value: null });
  });

  it('an empty cell shows the link text; a cell with text keeps it', () => {
    expect(nextLink('https://new.com', undefined).value).toBe('https://new.com');
    expect(nextLink('https://new.com', { value: null }).value).toBe('https://new.com');
    expect(nextLink('https://new.com', { value: '' }).value).toBe('https://new.com');
    expect(nextLink('#Sheet2!A1', undefined).value).toBe('#Sheet2!A1');
    expect(nextLink('https://new.com', { value: 'Label' }).value).toBe('Label');
    expect(nextLink('https://new.com', { value: 0 }).value).toBe(0);
  });
});

describe('keyFollowsLink', () => {
  const sheet = { getCell: (row: number, col: number) => (row === 1 && col === 2 ? { hyperlink: 'https://a.com' as const } : row === 3 ? { hyperlink: 'javascript:alert(1)' as never } : undefined) };
  const key = (over: Record<string, unknown> = {}) => ({ key: 'Enter', altKey: true, ctrlKey: false, metaKey: false, shiftKey: false, ...over });

  it('is Alt+Enter over a cell that has a link, and nothing else', () => {
    expect(keyFollowsLink(key(), sheet, { row: 1, col: 2 })).toBe(true);
    expect(keyFollowsLink(key({ altKey: false }), sheet, { row: 1, col: 2 })).toBe(false);
    expect(keyFollowsLink(key({ ctrlKey: true }), sheet, { row: 1, col: 2 })).toBe(false);
    expect(keyFollowsLink(key({ key: 'a' }), sheet, { row: 1, col: 2 })).toBe(false);
    expect(keyFollowsLink(key(), sheet, { row: 0, col: 0 })).toBe(false);
    expect(keyFollowsLink(key(), sheet, { row: 3, col: 0 })).toBe(false);
    expect(keyFollowsLink(key(), sheet, null)).toBe(false);
    expect(keyFollowsLink(key(), sheet, undefined)).toBe(false);
  });
});

describe('enterStartsEditing', () => {
  const sheet = { getCell: (row: number, col: number) => (row === 1 && col === 2 ? { hyperlink: 'https://a.com' as const } : undefined) };
  const key = (over: Record<string, unknown> = {}) => ({ key: 'Enter', altKey: false, ctrlKey: false, metaKey: false, shiftKey: false, ...over });
  const at = { row: 1, col: 2 };

  it('is a plain Enter on a grid that is not being edited and not read-only', () => {
    expect(enterStartsEditing(key(), null, false, sheet, at)).toBe(true);
    expect(enterStartsEditing(key(), null, undefined, sheet, at)).toBe(true);
    expect(enterStartsEditing(key({ key: 'a' }), null, false, sheet, at)).toBe(false);
    expect(enterStartsEditing(key(), { row: 0, col: 0 }, false, sheet, at)).toBe(false);
    expect(enterStartsEditing(key(), null, true, sheet, at)).toBe(false);
  });

  it('is not Alt+Enter over a link (the link follower takes it), but is Alt+Enter over a cell with none', () => {
    expect(enterStartsEditing(key({ altKey: true }), null, false, sheet, at)).toBe(false);
    expect(enterStartsEditing(key({ altKey: true }), null, false, sheet, { row: 0, col: 0 })).toBe(true);
    expect(enterStartsEditing(key({ altKey: true }), null, false, sheet, null)).toBe(true);
  });
});
