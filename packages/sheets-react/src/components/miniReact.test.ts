import { findAll, flushEffects, isDirty, mockHooks, reset, settle, textOf } from './miniReact';

// The hook stand-in is test support, but the flow suites rely on it: its own behaviour is pinned here.
afterEach(() => reset());

function counter(): unknown {
  const [n, setN] = mockHooks.useState(() => 5);
  const [m] = mockHooks.useState(7);
  if (n < 8) setN((p) => p + 1);
  return { type: 'p', props: { children: [`n=${n} m=${m}`] } };
}

describe('miniReact', () => {
  it('useState takes an initial value or a function, a setter takes a value or an updater, and settle renders until nothing is dirty', () => {
    const tree = settle({ type: counter, props: {} });
    expect(textOf(tree)).toBe('n=8 m=7');
    expect(isDirty()).toBe(false);
  });

  it('a state that never settles stops after ten renders and returns the last tree', () => {
    let renders = 0;
    const forever = (): unknown => {
      const [n, setN] = mockHooks.useState(0);
      renders++;
      setN(n + 1);
      return { type: 'p', props: { children: `n=${n}` } };
    };
    expect(textOf(settle({ type: forever, props: {} }))).toBe('n=9');
    expect(renders).toBe(10);
  });

  it('an effect without a dependency list runs after every render, with the cleanup of the one before; with a list only when it changes', () => {
    const log: string[] = [];
    let dep = 1;
    const comp = (): unknown => {
      mockHooks.useEffect(() => {
        log.push('always');
        return () => log.push('cleanup');
      });
      mockHooks.useEffect(() => {
        log.push(`dep${dep}`);
      }, [dep]);
      return null;
    };
    settle({ type: comp, props: {} });
    settle({ type: comp, props: {} });
    expect(log).toEqual(['always', 'dep1', 'cleanup', 'always']);
    dep = 2;
    settle({ type: comp, props: {} });
    expect(log.slice(4)).toEqual(['cleanup', 'always', 'dep2']);
    reset();
    expect(log[log.length - 1]).toBe('cleanup');
  });

  it('useCallback keeps the function while its dependencies are the same; render walks arrays and finds host elements', () => {
    const fns: unknown[] = [];
    const comp = (p: { k: number }): unknown => {
      fns.push(mockHooks.useCallback(() => p.k, [p.k]));
      return [{ type: 'a', props: { id: 'x', children: 'one' } }, 'text', { type: 'b', props: { children: ['two', 3, null, true] } }];
    };
    settle({ type: comp, props: { k: 1 } });
    const tree = settle({ type: comp, props: { k: 1 } });
    settle({ type: comp, props: { k: 2 } });
    expect(fns[0]).toBe(fns[1]);
    expect(fns[2]).not.toBe(fns[1]);
    expect(textOf(tree)).toBe('onetexttwo3');
    expect(findAll(tree, (el) => el.type === 'a')).toHaveLength(1);
    flushEffects();
  });

  it('useRef keeps one object per instance, and memo returns its component', () => {
    const refs: Array<{ current: number }> = [];
    const comp = (): unknown => {
      const ref = mockHooks.useRef(1);
      refs.push(ref);
      ref.current++;
      return null;
    };
    settle({ type: comp, props: {} });
    settle({ type: comp, props: {} });
    expect(refs[0]).toBe(refs[1]);
    expect(refs[1].current).toBe(3);
    expect(mockHooks.memo(comp)).toBe(comp);
  });

  it('useSyncExternalStore gives the snapshot as it is at each render', () => {
    let value = 'a';
    const view = (): unknown => ({ type: 'p', props: { children: mockHooks.useSyncExternalStore(() => () => undefined, () => value) } });
    expect(textOf(settle({ type: view, props: {} }))).toBe('a');
    value = 'b';
    expect(textOf(settle({ type: view, props: {} }))).toBe('b');
  });

  it('useId gives one id per instance, kept across renders, and another to another component', () => {
    const seen: string[] = [];
    const a = (): unknown => {
      seen.push(mockHooks.useId());
      return null;
    };
    const b = (): unknown => {
      seen.push(mockHooks.useId());
      return null;
    };
    settle({ type: a, props: {} });
    settle({ type: a, props: {} });
    settle({ type: b, props: {} });
    expect(seen[0]).toBe(seen[1]);
    expect(seen[2]).not.toBe(seen[0]);
  });
});
