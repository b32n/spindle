/** @type {import('jest').Config} */
module.exports = {
  preset: 'ts-jest',
  testEnvironment: 'node',
  roots: ['<rootDir>/src'],
  // The fidelity runner (scripts/xlsx-fidelity) imports the built package by name; tests bind the source instead.
  moduleNameMapper: {
    '^@b32nio/spindle-sheets-core$': '<rootDir>/src/index.ts',
    '^@b32nio/spindle-io/chart$': '<rootDir>/../io/src/chart/index.ts',
    '^@b32nio/spindle-shared/chart$': '<rootDir>/../shared/src/chart/index.ts',
  },
  transform: {
    '^.+\\.ts$': [
      'ts-jest',
      {
        tsconfig: {
          module: 'commonjs',
          moduleResolution: 'node',
          esModuleInterop: true,
          verbatimModuleSyntax: false,
          composite: false,
          declaration: false,
          noUnusedLocals: false,
          noUnusedParameters: false,
          // Classic 'node' resolution above doesn't understand package.json
          // "exports" maps, so it can't find a subpath import like
          // @b32nio/spindle-shared/export/csv (only real for type-checking —
          // ts-jest emits a plain `require(...)` either way, which Jest's own
          // resolver finds fine via that same exports map at runtime).
          paths: {
            '@b32nio/spindle-shared/export/csv': ['../shared/src/export/csv/index.ts'],
            '@b32nio/spindle-shared/export/xlsx': ['../shared/src/export/xlsx/index.ts'],
            '@b32nio/spindle-shared/opaque': ['../shared/src/opaque/index.ts'],
            '@b32nio/spindle-io/xlsx': ['../io/src/xlsx/index.ts'],
            '@b32nio/spindle-io/pptx': ['../io/src/pptx/index.ts'],
            '@b32nio/spindle-shared': ['../shared/src/index.ts'],
            '@b32nio/spindle-shared/export/pptx': ['../shared/src/export/pptx/index.ts'],
            '@b32nio/spindle-io/chart': ['../io/src/chart/index.ts'],
            '@b32nio/spindle-shared/chart': ['../shared/src/chart/index.ts'],
            '@b32nio/spindle-sheets-core': ['./src/index.ts'],
          },
        },
      },
    ],
  },
};
