import { createHash } from 'node:crypto';
import { MessageChannel } from 'node:worker_threads';
import type { ImportWorker } from './client';
import { isMap } from './protocol';
import { serveImport, type WorkerPort } from './serve';

// Helpers of the worker tests: a canonical form of an import result (so "the same result" is one digest, key order and map order included), a check
// that a message holds nothing structured clone would change, and a stand-in worker on a real `MessageChannel` (real structured clone, an event
// loop turn between the two sides, one thread).

const tag = (value: unknown): string => Object.prototype.toString.call(value).slice(8, -1);

/**
 * Feeds `write` the canonical text of `value`: every type tagged (`undefined`, `Map`, `Set`, `Uint8Array`, `Date`, numbers including `-0` and `NaN`), object keys in
 * the order they have (the property order of a result is part of it), map and set entries in their order. Never builds the whole text, so a result
 * of millions of cells is hashed without being held twice.
 */
export function canonicalInto(value: unknown, write: (piece: string) => void): void {
  if (value === undefined) return write('u;');
  if (value === null) return write('n;');
  switch (typeof value) {
    case 'string':
      return write(`s${value.length}:${value};`);
    case 'number':
      return write(Object.is(value, -0) ? 'n-0;' : `d${value};`);
    case 'boolean':
      return write(value ? 't;' : 'f;');
    case 'bigint':
      return write(`i${value};`);
    case 'object':
      break;
    default:
      throw new Error(`not a plain value: ${typeof value}`);
  }
  if (Array.isArray(value)) {
    write(`A${value.length}[`);
    for (const item of value) canonicalInto(item, write);
    return write(']');
  }
  if (isMap(value)) {
    write(`M${value.size}{`);
    for (const [k, v] of value) {
      canonicalInto(k, write);
      canonicalInto(v, write);
    }
    return write('}');
  }
  if (tag(value) === 'Set') {
    write(`S${(value as Set<unknown>).size}{`);
    for (const item of value as Set<unknown>) canonicalInto(item, write);
    return write('}');
  }
  if (ArrayBuffer.isView(value)) return write(`B${value.byteLength}:${Buffer.from(value.buffer, value.byteOffset, value.byteLength).toString('base64')};`);
  if (tag(value) === 'Date') return write(`D${(value as Date).getTime()};`);
  const keys = Object.keys(value);
  write(`O${keys.length}{`);
  for (const key of keys) {
    write(`k${key.length}:${key}`);
    canonicalInto((value as Record<string, unknown>)[key], write);
  }
  write('}');
}

/** SHA-256 of the canonical text of `value`. */
export function digestOf(value: unknown): string {
  const hash = createHash('sha256');
  canonicalInto(value, (piece) => hash.update(piece));
  return hash.digest('hex');
}

/** The canonical text of a small value. */
export function canonicalText(value: unknown): string {
  let text = '';
  canonicalInto(value, (piece) => (text += piece));
  return text;
}

/**
 * The path of the first thing in `value` that is not what the chunk protocol carries as itself (a function, a symbol, a class instance, a cycle):
 * structured clone would drop it or change it, so the two sides would not see the same thing. `undefined` when there is none.
 */
export function wireProblem(value: unknown, path = '$', seen: Set<unknown> = new Set()): string | undefined {
  if (value === null || ['string', 'number', 'boolean', 'undefined', 'bigint'].includes(typeof value)) return undefined;
  if (typeof value !== 'object') return `${path} is a ${typeof value}`;
  if (seen.has(value)) return `${path} is a cycle or a shared object`;
  seen.add(value);
  let problem: string | undefined;
  if (Array.isArray(value)) value.some((item, i) => (problem = wireProblem(item, `${path}[${i}]`, seen)) !== undefined);
  else if (isMap(value)) [...value].some(([k, v], i) => (problem = wireProblem(k, `${path}<key ${i}>`, seen) ?? wireProblem(v, `${path}<${String(k)}>`, seen)) !== undefined);
  else if (tag(value) === 'Set') [...(value as Set<unknown>)].some((item, i) => (problem = wireProblem(item, `${path}<${i}>`, seen)) !== undefined);
  else if (ArrayBuffer.isView(value) || tag(value) === 'Date' || tag(value) === 'ArrayBuffer') problem = undefined;
  else if (!isPlain(value)) problem = `${path} is an instance of ${(value as object).constructor?.name}`;
  else Object.keys(value).some((key) => (problem = wireProblem((value as Record<string, unknown>)[key], `${path}.${key}`, seen)) !== undefined);
  // (an object may appear in two places of a tree without being a cycle: only the ones on the way down count)
  seen.delete(value);
  return problem;
}

/** An object made by `Object` or `Object.create(null)` of any realm: its prototype is the end of the chain. */
const isPlain = (value: object): boolean => {
  const proto = Object.getPrototypeOf(value);
  return proto === null || Object.getPrototypeOf(proto) === null;
};

export interface ChannelWorker extends ImportWorker {
  /** Messages the worker side received and sent, in order (what crossed the channel). */
  readonly sent: unknown[];
  readonly received: unknown[];
  terminated: number;
}

/**
 * A worker on a `MessageChannel`: `serveImport` runs on one port (as the worker's script would on `self`), the returned `ImportWorker` is the other. A message
 * goes through structured clone and arrives on a later turn of the event loop, as between threads. `terminate` closes both ports, so nothing keeps the process open.
 */
export function channelWorker(serve: (port: WorkerPort) => void = serveImport): ChannelWorker {
  const { port1, port2 } = new MessageChannel();
  const worker: ChannelWorker = {
    sent: [],
    received: [],
    terminated: 0,
    postMessage: (message, transfer) => {
      worker.sent.push(message);
      port1.postMessage(message, (transfer ?? []) as unknown as ArrayBuffer[]);
    },
    terminate: () => {
      worker.terminated++;
      port1.close();
      port2.close();
    },
    onmessage: null,
    onerror: null,
    onmessageerror: null,
  };
  // (a message that arrives before anyone listens waits for the listener, as it would for a worker made inside `createWorker`, whose handlers are set in the same turn)
  const waiting: unknown[] = [];
  let handler: ChannelWorker['onmessage'] = null;
  Object.defineProperty(worker, 'onmessage', {
    get: () => handler,
    set: (next: ChannelWorker['onmessage']) => {
      handler = next;
      for (const data of next === null ? [] : waiting.splice(0)) next?.({ data });
    },
  });
  port1.on('message', (data) => {
    worker.received.push(data);
    if (handler === null) waiting.push(data);
    else handler({ data });
  });
  const scope = {
    // (a buffer in `transfer` is moved, as a worker's own scope moves it)
    postMessage: (message: unknown, transfer?: ArrayBuffer[]) => port2.postMessage(message, transfer ?? []),
    onmessage: null as WorkerPort['onmessage'],
  };
  port2.on('message', (data) => scope.onmessage?.({ data }));
  serve(scope);
  return worker;
}
