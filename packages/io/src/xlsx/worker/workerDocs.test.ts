import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';
import { BYTES_PER_CELL } from '../read/limit-loss';
import { DEFAULT_START_TIMEOUT_MS, DEFAULT_STALL_TIMEOUT_MS } from './client';
import { MAX_CHARS_PER_MESSAGE, MAX_TABLE_STRINGS, MIN_INTERNED_CHARS } from './intern';
import { DEFAULT_CHUNK_CELLS, DEFAULT_CREDIT, MAX_CHUNK_CELLS, MAX_CREDIT, MIN_CHUNK_CELLS, PROTOCOL_VERSION } from './protocol';

// The constants the worker's documentation quotes are the code's (a document that quotes a number the code has changed is wrong): pinned here.
const DOC = readFileSync(resolve(__dirname, '../../../../../documentation/import-worker.md'), 'utf8');
const LOSS = readFileSync(resolve(__dirname, '../../../../../documentation/import-loss.md'), 'utf8');
const group = (n: number): string => n.toLocaleString('en-US');

describe('documentation/import-worker.md quotes the code', () => {
  it('has the chunk size and its bounds, the timeouts, the protocol version and the bytes a cell', () => {
    expect(DOC).toContain(`(default ${group(DEFAULT_CHUNK_CELLS)})`);
    expect(DOC).toContain(`from ${MIN_CHUNK_CELLS} to ${group(MAX_CHUNK_CELLS)}`);
    expect(DOC).toContain(`${DEFAULT_START_TIMEOUT_MS / 1000} s for the worker to start`);
    expect(DOC).toContain(`${DEFAULT_STALL_TIMEOUT_MS / 1000} s of silence`);
    expect(DOC).toContain(`\`v: ${PROTOCOL_VERSION}\``);
    expect(DOC).toContain(`(${BYTES_PER_CELL}) bytes a cell`);
    expect(DOC).toContain(`600 MiB is ${group(Math.floor((600 * 1024 * 1024) / BYTES_PER_CELL))} cells`);
    expect(LOSS).toContain(`${BYTES_PER_CELL} bytes a cell`);
  });

  it('has the credit of the cell chunks, its bounds, and the chunk the page takes in a task', () => {
    expect(DOC).toContain(`(1 to ${group(MAX_CREDIT)}, default ${DEFAULT_CREDIT})`);
    expect(DOC).toContain(`a chunk is ${group(DEFAULT_CHUNK_CELLS)} cells`);
  });

  it('says from how long a string goes through the table', () => {
    expect(DOC).toContain(`(${group(MIN_INTERNED_CHARS)} characters or more)`);
  });

  it('says how large one table message is and how many strings the table holds', () => {
    expect(DOC).toContain(`at most ${group(MAX_CHARS_PER_MESSAGE)} characters each`);
    expect(DOC).toContain(`up to ${group(MAX_TABLE_STRINGS)} strings`);
  });

  it('names every message type of the protocol and every error code the worker adds', () => {
    for (const type of ['import', 'ready', 'scan', 'loss', 'go', 'begin', 'strings', 'cells', 'patch', 'ack', 'sheet', 'done', 'error']) expect(DOC).toContain(`| \`${type}\``);
    for (const code of ['cancelled', 'worker-failed']) {
      expect(DOC).toContain(`\`${code}\``);
      expect(LOSS).toContain(`| \`${code}\``);
    }
  });
});
