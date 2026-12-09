import { converge, quiesce, waitFor } from './wait-for';

describe('waitFor', () => {
  it('resolves as soon as the condition holds, not at the deadline', async () => {
    let ready = false;
    setTimeout(() => (ready = true), 30);
    const started = Date.now();
    await waitFor('ready', () => ready, { timeoutMs: 4000, intervalMs: 2 });
    expect(ready).toBe(true);
    expect(Date.now() - started).toBeLessThan(2000);
  });

  it('takes a block of expectations as the condition, and an async check', async () => {
    let n = 0;
    const tick = setInterval(() => n++, 3);
    try {
      await waitFor('n reaches 3', () => expect(n).toBeGreaterThanOrEqual(3), { intervalMs: 1 });
      await waitFor('n reaches 6, async', async () => n >= 6, { intervalMs: 1 });
    } finally {
      clearInterval(tick);
    }
  });

  it('resolves at once for a condition that already holds, with the default options', async () => {
    await waitFor('true', () => true);
    await waitFor('undefined is not false', () => undefined);
  });

  it('rejects at the deadline naming the condition and the last state: a thrown expectation', async () => {
    await expect(waitFor('b holds the parts', () => expect(1).toBe(2), { timeoutMs: 40, intervalMs: 2 })).rejects.toThrow(/^waitFor: "b holds the parts" did not hold within 40 ms; the last state: .*toBe/s);
  });

  it('rejects at the deadline: a false result, and a thrown value that is not an Error', async () => {
    await expect(waitFor('never', () => false, { timeoutMs: 20, intervalMs: 2 })).rejects.toThrow('waitFor: "never" did not hold within 20 ms; the last state: the check returned false');
    await expect(
      waitFor('odd throw', () => {
        throw 'plain string';
      }, { timeoutMs: 20, intervalMs: 2 }),
    ).rejects.toThrow('the last state: plain string');
  });

  it('with the default deadline fails with its own message, inside the default timeout of a jest test', async () => {
    await expect(waitFor('never true', () => false)).rejects.toThrow('waitFor: "never true" did not hold within 3000 ms; the last state: the check returned false');
  });

  it('polls once even when the deadline is zero', async () => {
    let polls = 0;
    await expect(waitFor('zero', () => (++polls, false), { timeoutMs: 0 })).rejects.toThrow('did not hold');
    expect(polls).toBe(1);
  });
});

describe('quiesce', () => {
  it('returns once the observed state has not changed for the given polls, after changes that came late (driven by the polls, not by the clock)', async () => {
    let polls = 0;
    const observe = (): number => (++polls < 5 ? polls : 5);
    await quiesce('state', observe, { stablePolls: 6, intervalMs: 1 });
    expect(polls).toBe(5 + 6);
  });

  it('returns for a state that never changes, with the default options', async () => {
    const started = Date.now();
    await quiesce('constant', async () => ({ a: 1 }));
    expect(Date.now() - started).toBeLessThan(2000);
  });

  it('rejects at the deadline, naming what was observed, for a state that keeps changing', async () => {
    let n = 0;
    await expect(quiesce('counter', () => n++, { timeoutMs: 40, intervalMs: 2, stablePolls: 3 })).rejects.toThrow(/^quiesce: "counter" kept changing for 40 ms; the last state: \d+$/);
  });
});

describe('converge', () => {
  it('returns when every peer shows what the first shows and none changes any more', async () => {
    const peers = [{ v: 1 }, { v: 0 }, { v: 0 }];
    let polls = 0;
    const view = (p: { v: number }): unknown => {
      if (++polls > 12) peers[1].v = peers[2].v = 1;
      return p.v;
    };
    await converge('same v', peers, view);
    expect(peers.map((p) => p.v)).toEqual([1, 1, 1]);
  });

  it('takes a view that is a promise', async () => {
    await converge('async view', [3, 3], async (p) => p);
  });

  it('rejects at the deadline naming the peer that differed and both views', async () => {
    await expect(converge('never', [{ v: 1 }, { v: 2 }], (p) => p.v, { timeoutMs: 20, intervalMs: 2 })).rejects.toThrow('waitFor: "never" did not hold within 20 ms; the last state: peer 1 shows 2, peer 0 shows 1');
  });

  it('rejects when the peers agree but never stop changing', async () => {
    let n = 0;
    await expect(converge('moving', [0], () => n++, { timeoutMs: 30, intervalMs: 2 })).rejects.toThrow(/^quiesce: "moving" kept changing for 30 ms/);
  });

  it('does not return while the peers that agreed differ again, and returns when they agree once more', async () => {
    let polls = 0;
    // peer 1 agrees with peer 0 for a few polls, differs for a while, then agrees for good
    const view = (p: number): number => {
      if (p === 0) return ++polls && 7;
      return polls >= 4 && polls < 30 ? 8 : 7;
    };
    await converge('flapping', [0, 1], view, { intervalMs: 1 });
    expect(polls).toBeGreaterThanOrEqual(30 + 12);
  });

  it('rejects when the peers agreed and then settle on different views', async () => {
    let polls = 0;
    const view = (p: number): number => (p === 0 ? ++polls && 7 : polls >= 4 ? 8 : 7);
    await expect(converge('diverged', [0, 1], view, { timeoutMs: 60, intervalMs: 2 })).rejects.toThrow(/^quiesce: "diverged" kept changing for 60 ms; the last state: "\d+: peer 1 shows 8, peer 0 shows 7"$/);
  });

  it('spends one deadline on both phases, not one each', async () => {
    let now = 0;
    const clock = jest.spyOn(Date, 'now').mockImplementation(() => ++now);
    try {
      // the peers agree only after 40 ms of this virtual clock (one tick per read), and never stop changing after that
      const view = (p: number): number => (now < 40 ? p : now);
      await expect(converge('late and moving', [0, 1], view, { timeoutMs: 100, intervalMs: 1 })).rejects.toThrow('quiesce: "late and moving" kept changing for 100 ms');
      expect(now).toBeLessThan(125);
    } finally {
      clock.mockRestore();
    }
  });
});
