import type { ReactElement } from 'react';
import type { ImportLossReport } from '../export/loss';

// `useImportConfirm` called outside a renderer, with the hooks it uses replaced by a single cell of state: enough to see the dialog it
// hands out after a question, and what each of its buttons answers.
const store: { state: unknown } = { state: null };
jest.mock('react', () => ({
  ...jest.requireActual('react'),
  useState: (initial: unknown) => [store.state ?? initial, (next: unknown) => (store.state = next)],
  useRef: (initial: unknown) => ({ current: initial }),
  useEffect: () => undefined,
  useCallback: (fn: unknown) => fn,
}));
jest.mock('react-dom', () => ({ ...jest.requireActual('react-dom'), createPortal: (node: unknown) => node }));
import { ImportConfirmDialog, useImportConfirm, type ImportDecision } from './import-confirm';

// (called outside a component on purpose, with the hooks it uses replaced: under another name the rule about hooks does not apply)
const confirmHook = useImportConfirm;

(globalThis as { document?: unknown }).document = { body: {} }; // only the portal target
const file = { name: 'f.csv' } as File;
const report: ImportLossReport = { format: 'csv', items: [{ id: 'csv.delimiter', label: 'semicolon-separated line(s)', count: 2, effect: 'only commas split columns', delimiter: ';' }] };
type Props = { onConfirm: () => void; onCancel: () => void; onUseDelimiter: (d: ';') => void };

async function ask(): Promise<{ answer: Promise<ImportDecision>; props: Props; confirmed: Promise<boolean> }> {
  store.state = null;
  const first = confirmHook('dialog');
  const answer = first.decide(file, report);
  const confirmed = first.confirm(file, { format: 'csv', items: [] });
  await Promise.resolve();
  const shown = confirmHook('dialog').dialog as ReactElement<Props>;
  return { answer, props: shown.props, confirmed };
}

describe('useImportConfirm: decide', () => {
  it('answers { delimiter } when the dialog’s Split button is used, true for Import anyway, false for Cancel', async () => {
    let flow = await ask();
    flow.props.onUseDelimiter(';');
    expect(await flow.answer).toEqual({ delimiter: ';' });
    flow = await ask();
    flow.props.onConfirm();
    expect(await flow.answer).toBe(true);
    flow = await ask();
    flow.props.onCancel();
    expect(await flow.answer).toBe(false);
    expect(await flow.confirmed).toBe(true);
    expect(store.state).toBeNull();
  });

  it('confirm is a plain yes or no: a delimiter answer is a yes', async () => {
    store.state = null;
    const hook = confirmHook(() => ({ delimiter: ';' }));
    expect(await hook.confirm(file, report)).toBe(true);
    expect(await hook.decide(file, report)).toEqual({ delimiter: ';' });
    const silent = confirmHook(() => undefined as unknown as boolean);
    expect(await silent.decide(file, report)).toBe(false);
    expect(await silent.confirm(file, report)).toBe(false);
  });
});

describe('ImportConfirmDialog buttons', () => {
  type Node = { type?: unknown; props?: { children?: unknown; onClick?: () => void } } | string | null;
  const buttons = (node: unknown, out: Array<{ text: string; click: () => void }> = []): Array<{ text: string; click: () => void }> => {
    const n = node as Node;
    if (Array.isArray(node)) node.forEach((c) => buttons(c, out));
    else if (n && typeof n === 'object') {
      const text = (c: unknown): string => (Array.isArray(c) ? c.map(text).join('') : typeof c === 'string' ? c : '');
      if (n.type === 'button' && n.props?.onClick) out.push({ text: text(n.props.children), click: n.props.onClick });
      buttons(n.props?.children, out);
    }
    return out;
  };

  it('the Split button answers with the delimiter of the report', () => {
    const used: string[] = [];
    const tree = ImportConfirmDialog({ fileName: 'f.csv', report, onConfirm() {}, onCancel() {}, onUseDelimiter: (d) => used.push(d) });
    const all = buttons(tree);
    expect(all.map((b) => b.text)).toEqual(['Cancel', 'Split at semicolons', 'Import anyway']);
    all[1].click();
    expect(used).toEqual([';']);
  });
});
