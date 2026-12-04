import { hyperlinkText, linkWorldOf, parseHyperlinkInput, resolveLink, sanitizeHyperlink } from '@b32nio/spindle-sheets-core';
import type { Cell, CellHyperlink, CellPosition, WorkbookImpl } from '@b32nio/spindle-sheets-core';

// Following a link (S10), as plain functions (the canvas and its overlay are not mounted under Jest). The rules:
//   - an external link opens in a new tab through an anchor with `rel="noopener noreferrer"`: the page it opens cannot reach this one and
//     learns nothing of where it was opened from. `mailto:` and `tel:` hand the address to the system and leave the page where it is. The address is
//     checked again here (`sanitizeHyperlink`): only http, https, mailto and tel ever reach the anchor;
//   - an internal link moves the selection to its place (the sheet is switched first when it is another), or says what is missing;
//   - the keyboard follows the link of the active cell with Alt+Enter, a click with Ctrl or Cmd held follows the one it lands on, and the
//     link bar (a real button) shows where the link goes and what its tooltip says, for a person with a keyboard or a screen reader.

/** What the page needs to open an anchor: a stand-in for `document` in tests. */
export interface AnchorHost {
  createElement(tag: 'a'): { href: string; rel: string; target: string; click(): void };
}

/** Open an external address; `false` when it is not one the editor opens (nothing is done then). */
export function openExternalLink(url: string, host: AnchorHost): boolean {
  const link = sanitizeHyperlink(url);
  if (typeof link !== 'string') return false;
  const a = host.createElement('a');
  a.href = link;
  a.rel = 'noopener noreferrer';
  // (mail and phone links leave the page where it is)
  if (/^https?:/i.test(link)) a.target = '_blank';
  a.click();
  return true;
}

/** The link of a cell as the editor accepts it (a value from a peer or a file is checked again), or `undefined`. */
export const linkOf = (cell: Pick<Cell, 'hyperlink'> | undefined): CellHyperlink | undefined => sanitizeHyperlink(cell?.hyperlink);

/** What a link bar says: where the link goes, and its tooltip. */
export function describeLink(link: CellHyperlink): { target: string; tooltip: string | undefined; internal: boolean } {
  if (typeof link === 'string') return { target: link, tooltip: undefined, internal: false };
  if ('url' in link) return { target: link.url, tooltip: link.tooltip, internal: false };
  return { target: link.location, tooltip: link.tooltip, internal: true };
}

/** The name of the button that follows a link. */
export const followLabel = (link: CellHyperlink): string => {
  const { target, internal } = describeLink(link);
  return internal ? `Go to ${target}` : `Open ${target}`;
};

export interface FollowDeps {
  open(url: string): boolean;
  /** Move the selection to a place (the sheet is made the active one first when it is not). */
  jump(sheetId: string, cell: CellPosition): void;
}

/**
 * Follow the link of `cell` (on the sheet `sheetId`). Returns what to tell the person: `''` when it went (an external link says nothing: the
 * browser shows it), else why it could not.
 */
export function followCellLink(workbook: WorkbookImpl, sheetId: string, cell: Pick<Cell, 'hyperlink'> | undefined, deps: FollowDeps): string {
  const link = linkOf(cell);
  if (link === undefined) return 'There is no link in this cell.';
  const destination = resolveLink(linkWorldOf(workbook), sheetId, link);
  if (destination.kind === 'missing') return destination.message;
  if (destination.kind === 'external') return deps.open(destination.url) ? '' : 'This address cannot be opened.';
  deps.jump(destination.sheetId, { row: destination.range.startRow, col: destination.range.startCol });
  return '';
}

interface KeyLike {
  key: string;
  altKey: boolean;
  ctrlKey: boolean;
  metaKey: boolean;
  shiftKey: boolean;
}

/** The key that follows a link: Alt+Enter (as in other spreadsheets), with no other modifier. */
export const isFollowKey = (e: KeyLike): boolean => e.key === 'Enter' && e.altKey && !e.ctrlKey && !e.metaKey && !e.shiftKey;

/** Whether this key press, on the active cell of `sheet`, follows a link (so the grid does not also start editing the cell with it). */
export const keyFollowsLink = (e: KeyLike, sheet: { getCell(row: number, col: number): Pick<Cell, 'hyperlink'> | undefined }, at: CellPosition | null | undefined): boolean =>
  isFollowKey(e) && at != null && linkOf(sheet.getCell(at.row, at.col)) !== undefined;

/** Whether Enter on the grid starts editing the active cell: not while a cell is edited, not read-only, and not when the key follows a link (Alt+Enter over one). */
export const enterStartsEditing = (e: KeyLike, editingCell: unknown, readOnly: boolean | undefined, sheet: Parameters<typeof keyFollowsLink>[1], at: CellPosition | null | undefined): boolean =>
  e.key === 'Enter' && !editingCell && !readOnly && !keyFollowsLink(e, sheet, at);

/** Alt+Enter over a cell with a link follows it (and does not start editing the cell); `true` when the key was used. */
export function followLinkFromKey(e: KeyLike & { preventDefault(): void }, hasLink: boolean, follow: () => void): boolean {
  if (!isFollowKey(e) || !hasLink) return false;
  e.preventDefault();
  follow();
  return true;
}

/** A click that follows the link of the cell it lands on: the primary button with Ctrl or Cmd, on the grid's canvas. */
export function isLinkClick(e: { button: number; ctrlKey: boolean; metaKey: boolean; shiftKey: boolean; altKey: boolean; target: object | null }): boolean {
  return e.button === 0 && (e.ctrlKey || e.metaKey) && !e.shiftKey && !e.altKey && (e.target as { tagName?: string } | null)?.tagName === 'CANVAS';
}

/**
 * The cell's link after the link dialog was confirmed with `input`: an empty text removes it, a valid one (`#Sheet2!A1` is an internal link, anything
 * else must be an http, https, mailto or tel address) replaces it, an invalid one changes nothing. A cell with no text shows the link's text.
 */
export function nextLink(input: string, cell: Pick<Cell, 'hyperlink' | 'value'> | undefined): { hyperlink: CellHyperlink | undefined; value: Cell['value'] } {
  const current = cell?.value ?? null;
  if (input.trim() === '') return { hyperlink: undefined, value: current };
  const parsed = parseHyperlinkInput(input);
  if (parsed === undefined) return { hyperlink: sanitizeHyperlink(cell?.hyperlink), value: current };
  return { hyperlink: parsed, value: current === null || current === '' ? (hyperlinkText(parsed) as string) : current };
}
