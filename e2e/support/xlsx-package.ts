// The reader and the builder of .xlsx packages the specs use are in `packages/io/src/xlsx/e2e-support/xlsx-package.ts`, where jest runs and measures them
// (`xlsx-package.test.ts`): the specs assert through them, so they are tested like code. Playwright takes them from here.
export * from '../../packages/io/src/xlsx/e2e-support/xlsx-package';
