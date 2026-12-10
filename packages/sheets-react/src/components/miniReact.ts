// A minimal stand-in for React's hooks, so a function component can be called as a plain function under node (no DOM here, and no test renderer
// among the dependencies): `useState`, `useId`, `useRef`, `useCallback`, `useMemo`, `useEffect`, `useLayoutEffect` and `memo` work for one instance of each component, a state setter
// marks the tree dirty, and `render` walks the element tree, calling component functions and returning the host elements. Test support only.

type Hook = { value?: unknown; deps?: unknown[]; cleanup?: () => void };
export interface MiniElement { type: unknown; props: Record<string, unknown> & { children?: unknown } }

let current: { hooks: Hook[]; index: number; effects: Array<() => void>; dirty: boolean } | null = null;
const instances = new Map<unknown, { hooks: Hook[]; index: number; effects: Array<() => void>; dirty: boolean }>();

function slot(): Hook {
  const c = current as NonNullable<typeof current>;
  const h = (c.hooks[c.index] ??= {});
  c.index++;
  return h;
}

let ids = 0;
const sameDeps = (a?: unknown[], b?: unknown[]): boolean => a !== undefined && b !== undefined && a.length === b.length && a.every((x, i) => Object.is(x, b[i]));

export const mockHooks = {
  useState<T>(initial: T | (() => T)): [T, (v: T | ((p: T) => T)) => void] {
    const c = current as NonNullable<typeof current>;
    const h = slot();
    if (!('value' in h)) h.value = typeof initial === 'function' ? (initial as () => T)() : initial;
    return [
      h.value as T,
      (v) => {
        h.value = typeof v === 'function' ? (v as (p: T) => T)(h.value as T) : v;
        c.dirty = true;
      },
    ];
  },
  useId(): string {
    const h = slot();
    if (!('value' in h)) h.value = `:m${++ids}:`;
    return h.value as string;
  },
  useRef<T>(initial: T): { current: T } {
    const h = slot();
    if (!('value' in h)) h.value = { current: initial };
    return h.value as { current: T };
  },
  useCallback<T>(fn: T, deps: unknown[]): T {
    const h = slot();
    if (!sameDeps(h.deps, deps)) {
      h.value = fn;
      h.deps = deps;
    }
    return h.value as T;
  },
  useMemo<T>(compute: () => T, deps: unknown[]): T {
    const h = slot();
    if (!sameDeps(h.deps, deps)) {
      h.value = compute();
      h.deps = deps;
    }
    return h.value as T;
  },
  useEffect(effect: () => void | (() => void), deps?: unknown[]): void {
    const c = current as NonNullable<typeof current>;
    const h = slot();
    if (deps !== undefined && sameDeps(h.deps, deps)) return;
    h.deps = deps;
    c.effects.push(() => {
      h.cleanup?.();
      h.cleanup = effect() ?? undefined;
    });
  },
  /** (the current snapshot: no subscription here, a render reads the store as it is) */
  useSyncExternalStore<T>(_subscribe: (listener: () => void) => () => void, getSnapshot: () => T): T {
    return getSnapshot();
  },
  /** (no layout/paint distinction here: the effects of a render run after it, in order) */
  useLayoutEffect(effect: () => void | (() => void), deps?: unknown[]): void {
    mockHooks.useEffect(effect, deps);
  },
  memo: <T>(component: T): T => component,
};

/** Call a component function with its hooks; the elements it returns, with every component element below it rendered too. */
export function render(node: unknown): unknown {
  if (node === null || typeof node !== 'object') return node;
  if (Array.isArray(node)) return node.map(render);
  const el = node as MiniElement;
  if (typeof el.type === 'function') {
    let inst = instances.get(el.type);
    if (!inst) instances.set(el.type, (inst = { hooks: [], index: 0, effects: [], dirty: false }));
    inst.index = 0;
    current = inst;
    const out = (el.type as (p: unknown) => unknown)(el.props);
    current = null;
    return render(out);
  }
  const children = el.props.children;
  return { ...el, props: { ...el.props, children: children === undefined ? undefined : render(children) } };
}

/** Run the effects that are due (after a render), like React does after commit. */
export function flushEffects(): void {
  for (const inst of instances.values()) for (const run of inst.effects.splice(0)) run();
}

/** True while some state setter has been called since the last `settle` render. */
export const isDirty = (): boolean => [...instances.values()].some((i) => i.dirty);

/** Render `root` until no state changes are pending, running effects each time; returns the final host tree. */
export function settle(root: unknown): unknown {
  let tree: unknown;
  for (let i = 0; i < 10; i++) {
    for (const inst of instances.values()) inst.dirty = false;
    tree = render(root);
    flushEffects();
    if (!isDirty()) return tree;
  }
  return tree;
}

/** Forget every component instance (state, effects). Runs the cleanups of effects first. */
export function reset(): void {
  for (const inst of instances.values()) for (const h of inst.hooks) h.cleanup?.();
  instances.clear();
}

/** All host elements below `tree` that satisfy `test`. */
export function findAll(tree: unknown, test: (el: MiniElement) => boolean): MiniElement[] {
  const out: MiniElement[] = [];
  const walk = (n: unknown): void => {
    if (n === null || typeof n !== 'object') return;
    if (Array.isArray(n)) return n.forEach(walk);
    const el = n as MiniElement;
    if (test(el)) out.push(el);
    walk(el.props.children);
  };
  walk(tree);
  return out;
}

/** The text of a host tree (strings and numbers, in order). */
export function textOf(tree: unknown): string {
  if (tree === null || tree === undefined || typeof tree === 'boolean') return '';
  if (typeof tree === 'string' || typeof tree === 'number') return String(tree);
  if (Array.isArray(tree)) return tree.map(textOf).join('');
  return textOf((tree as MiniElement).props.children);
}
