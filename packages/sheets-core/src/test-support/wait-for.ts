import { isDeepStrictEqual } from 'node:util';

// Polling waits for tests whose condition arrives from an async path (the hash check of a joiner's kept parts, the provider's delivery): a fixed sleep is a timing flake on a loaded runner, a poll returns as soon as the condition holds and fails with the last state at a generous deadline.

export interface WaitOptions {
  /** The deadline; generous, because a passing run never waits for it. */
  timeoutMs?: number;
  intervalMs?: number;
}

export interface QuiesceOptions extends WaitOptions {
  /** How many polls in a row must see the same state. */
  stablePolls?: number;
}

const DEFAULT_TIMEOUT_MS = 5000;
const DEFAULT_INTERVAL_MS = 5;
const DEFAULT_STABLE_POLLS = 8;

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
  const deadline = Date.now() + timeoutMs;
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
 * Waits until every peer shows what the first one shows (`view` reads a peer as plain data, or a promise of it), then until none of them changes any more: the `await settle()` of a test that goes on from "the peers converged".
 * Rejects at the deadline naming the peer that differed and both views.
 */
export async function converge<T>(what: string, peers: readonly T[], view: (peer: T) => unknown, options: QuiesceOptions = {}): Promise<void> {
  await waitFor(
    what,
    async () => {
      const [first, ...rest] = await Promise.all(peers.map(view));
      const differs = rest.findIndex((v) => !isDeepStrictEqual(v, first));
      if (differs >= 0) throw new Error(`peer ${differs + 1} shows ${JSON.stringify(rest[differs])}, peer 0 shows ${JSON.stringify(first)}`);
    },
    options,
  );
  await quiesce(what, () => Promise.all(peers.map(view)), options);
}
