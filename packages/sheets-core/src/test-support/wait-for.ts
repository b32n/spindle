import { isDeepStrictEqual } from 'node:util';

// Polling waits for tests whose condition arrives from an async path (the hash check of a joiner's kept parts, the provider's delivery): a fixed sleep is a timing flake on a loaded runner, a poll returns as soon as the condition holds and fails with the last state at a generous deadline.

export interface WaitOptions {
  /** The deadline; below jest's own 5 s per-test timeout, so a wait that never holds fails with this module's message and not with "Exceeded timeout". */
  timeoutMs?: number;
  intervalMs?: number;
}

export interface QuiesceOptions extends WaitOptions {
  /** How many polls in a row must see the same state. */
  stablePolls?: number;
}

const DEFAULT_TIMEOUT_MS = 3000;
const DEFAULT_INTERVAL_MS = 5;
// 12 polls of 5 ms are a window of at least 60 ms, the longest of the fixed sleeps these waits replaced
const DEFAULT_STABLE_POLLS = 12;

const sleep = (ms: number): Promise<void> => new Promise((resolve) => setTimeout(resolve, ms));

/** What a failed check says: the message of what it threw (an `expect`), or that it returned false. */
function describe(error: unknown): string {
  return error instanceof Error ? error.message : String(error);
}

/**
 * Polls `check` until it holds: it returns (anything but `false`) without throwing, so a block of `expect` calls is a condition as it stands.
 * Rejects at the deadline with the name of the condition and what the last poll said.
 */
export async function waitFor(condition: string, check: () => unknown, { timeoutMs = DEFAULT_TIMEOUT_MS, intervalMs = DEFAULT_INTERVAL_MS }: WaitOptions = {}): Promise<void> {
  const deadline = Date.now() + timeoutMs;
  let last = 'it was not polled';
  for (;;) {
    try {
      if ((await check()) !== false) return;
      last = 'the check returned false';
    } catch (error) {
      last = describe(error);
    }
    if (Date.now() >= deadline) throw new Error(`waitFor: "${condition}" did not hold within ${timeoutMs} ms; the last state: ${last}`);
    await sleep(intervalMs);
  }
}

/**
 * Waits until `observe` (a version, a size, a serialised state) has not changed for `stablePolls` polls in a row: for the assertions that nothing more arrives (a refusal, two peers that converged), where there is no value to wait for.
 * Rejects at the deadline, naming what was observed, if the state never settles.
 */
export async function quiesce(what: string, observe: () => unknown, { timeoutMs = DEFAULT_TIMEOUT_MS, intervalMs = DEFAULT_INTERVAL_MS, stablePolls = DEFAULT_STABLE_POLLS }: QuiesceOptions = {}): Promise<void> {
  await quiesceUntil(what, observe, Date.now() + timeoutMs, timeoutMs, intervalMs, stablePolls);
}

async function quiesceUntil(what: string, observe: () => unknown, deadline: number, timeoutMs: number, intervalMs: number, stablePolls: number): Promise<void> {
  let seen = JSON.stringify(await observe());
  let stable = 0;
  while (stable < stablePolls) {
    if (Date.now() >= deadline) throw new Error(`quiesce: "${what}" kept changing for ${timeoutMs} ms; the last state: ${seen}`);
    await sleep(intervalMs);
    const now = JSON.stringify(await observe());
    stable = now === seen ? stable + 1 : 0;
    seen = now;
  }
}

/**
 * Waits until every peer shows what the first one shows (`view` reads a peer as plain data, or a promise of it), then until none of them changes any more and they still all agree on every poll of that quiet window: the `await settle()` of a test that goes on from "the peers converged".
 * Both phases share one deadline. Rejects at it naming the peer that differed and both views.
 */
export async function converge<T>(what: string, peers: readonly T[], view: (peer: T) => unknown, { timeoutMs = DEFAULT_TIMEOUT_MS, intervalMs = DEFAULT_INTERVAL_MS, stablePolls = DEFAULT_STABLE_POLLS }: QuiesceOptions = {}): Promise<void> {
  const deadline = Date.now() + timeoutMs;
  const disagreement = async (): Promise<{ views: unknown[]; differs?: string }> => {
    const [first, ...rest] = await Promise.all(peers.map(view));
    const at = rest.findIndex((v) => !isDeepStrictEqual(v, first));
    return { views: [first, ...rest], differs: at >= 0 ? `peer ${at + 1} shows ${JSON.stringify(rest[at])}, peer 0 shows ${JSON.stringify(first)}` : undefined };
  };
  await waitFor(
    what,
    async () => {
      const { differs } = await disagreement();
      if (differs) throw new Error(differs);
    },
    { timeoutMs, intervalMs },
  );
  // a poll on which the peers differ is a state of its own (never equal to the one before), so a quiet window is a window of agreement
  let disagreed = 0;
  await quiesceUntil(
    what,
    async () => {
      const { views, differs } = await disagreement();
      return differs ? `${++disagreed}: ${differs}` : views;
    },
    deadline,
    timeoutMs,
    intervalMs,
    stablePolls,
  );
}
