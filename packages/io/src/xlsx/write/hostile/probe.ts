import { probeMain } from './probe-run';

// The child process of `../writer-memory.test.ts`: `probe-run.ts` has the logic (measured in this process by `probe-run.test.ts`, which also loads this file);
// this is the call that reads `process.argv`, prints, and sets the exit status.
void probeMain(process.argv.slice(2), (line) => console.log(line), (status) => process.exit(status));
