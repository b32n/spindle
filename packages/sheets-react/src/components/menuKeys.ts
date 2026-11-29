// The keyboard side of the tab strip and its menus, as plain functions (the WAI-ARIA menu and roving-tabindex patterns), so they are tested
// without a DOM: what a key means, where it moves, and the focus calls on whatever element objects they are given.

export type MenuAction = 'next' | 'prev' | 'first' | 'last' | 'activate' | 'close' | 'leave';

/** What a key does in an open menu: arrows, Home and End move, Enter and Space choose, Escape closes, Tab leaves. */
export function menuKeyAction(key: string): MenuAction | null {
  switch (key) {
    case 'ArrowDown': return 'next';
    case 'ArrowUp': return 'prev';
    case 'Home': return 'first';
    case 'End': return 'last';
    case 'Enter':
    case ' ': return 'activate';
    case 'Escape': return 'close';
    case 'Tab': return 'leave';
    default: return null;
  }
}

export type TabAction = 'next' | 'prev' | 'first' | 'last' | 'activate' | 'menu';

/** What a key does on a focused sheet tab: left and right move between tabs, Enter and Space show the sheet, Shift+F10 and the Context Menu key open its menu. */
export function tabKeyAction(key: string, shiftKey: boolean): TabAction | null {
  switch (key) {
    case 'ArrowRight': return 'next';
    case 'ArrowLeft': return 'prev';
    case 'Home': return 'first';
    case 'End': return 'last';
    case 'Enter':
    case ' ': return 'activate';
    case 'ContextMenu': return 'menu';
    case 'F10': return shiftKey ? 'menu' : null;
    default: return null;
  }
}

/** The index a move lands on in a list of `count` (wrapping at both ends); -1 for an empty list. From no current item (-1), next is the first and prev the last. */
export function stepIndex(action: 'next' | 'prev' | 'first' | 'last', index: number, count: number): number {
  if (count <= 0) return -1;
  if (action === 'first') return 0;
  if (action === 'last') return count - 1;
  if (action === 'next') return (index + 1) % count;
  return index < 0 ? count - 1 : (index - 1 + count) % count;
}

export interface FocusItem { focus(): void; click(): void }
export interface MenuHost { querySelectorAll(selector: string): ArrayLike<FocusItem> }

/** The items of a menu that can be chosen (a disabled one is skipped). */
export const ENABLED_ITEMS = '[role^="menuitem"]:not([aria-disabled="true"])';
const CHECKED_ITEM = '[role^="menuitem"][aria-checked="true"]';

/** Move focus into a menu that has just opened: the checked item, else the first enabled one, else the menu itself (it can take focus, so Escape and Tab still reach it). */
export function focusInitial(menu: (MenuHost & { focus(): void }) | null): void {
  if (menu === null) return;
  const first = menu.querySelectorAll(CHECKED_ITEM)[0] ?? menu.querySelectorAll(ENABLED_ITEMS)[0];
  (first ?? menu).focus();
}

/** What a key did in the menu: it moved or chose (the caller stops the browser's own action), Tab left it (the caller closes it and lets Tab go on), or nothing. */
export type MenuKeyResult = 'handled' | 'leave' | null;

/** Act on a key in a menu: `active` is the element that has focus now. Escape is not handled here (it closes from anywhere: see `menuKeyAction`). */
export function runMenuKey(key: string, menu: MenuHost | null, active: unknown): MenuKeyResult {
  const action = menuKeyAction(key);
  if (action === 'leave') return 'leave';
  if (action === null || action === 'close' || menu === null) return null;
  const items = Array.from(menu.querySelectorAll(ENABLED_ITEMS));
  if (action === 'activate') {
    items.find((item) => item === active)?.click();
    return 'handled';
  }
  items[stepIndex(action, items.indexOf(active as FocusItem), items.length)]?.focus();
  return 'handled';
}

export interface TabElement { focus(): void; getAttribute(name: string): string | null }

/** Focus the tab of a sheet in a tab strip (the first tab when that sheet has none). */
export function focusTab(strip: { querySelectorAll(selector: string): ArrayLike<TabElement> } | null, sheetId: string): void {
  if (strip === null) return;
  const tabs = Array.from(strip.querySelectorAll('.sheet-tab'));
  (tabs.find((tab) => tab.getAttribute('data-sheet-id') === sheetId) ?? tabs[0])?.focus();
}
