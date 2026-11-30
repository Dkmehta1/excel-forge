import js from '@eslint/js'
import globals from 'globals'
import reactHooks from 'eslint-plugin-react-hooks'
import reactRefresh from 'eslint-plugin-react-refresh'
import tseslint from 'typescript-eslint'
import { defineConfig, globalIgnores } from 'eslint/config'

export default defineConfig([
  globalIgnores(['dist', 'dist-lib', 'tests/output']),

  // Playground app (React)
  {
    files: ['src/**/*.{ts,tsx}'],
    ignores: ['src/lib/**'],
    extends: [
      js.configs.recommended,
      tseslint.configs.recommended,
      reactHooks.configs.flat.recommended,
      reactRefresh.configs.vite,
    ],
    languageOptions: { globals: globals.browser },
  },

  // The library: zero dependencies, no React, no Node built-ins outside platform/node,
  // CSP-safe, no unbounded spreads (master plan §7.1 #5, #23, #25; §9.5).
  {
    files: ['src/lib/**/*.ts'],
    extends: [js.configs.recommended, tseslint.configs.recommended],
    languageOptions: { globals: globals['shared-node-browser'] },
    rules: {
      '@typescript-eslint/no-explicit-any': 'error',
      '@typescript-eslint/ban-ts-comment': 'error',
      'no-eval': 'error',
      'no-new-func': 'error',
      'no-implied-eval': 'error',
      'no-restricted-imports': ['error', {
        patterns: [
          { group: ['node:*', 'fs', 'path', 'zlib', 'stream', 'buffer'], message: 'Node built-ins are only allowed in src/lib/platform/node.' },
          { group: ['react', 'react-dom', 'react/*'], message: 'The library must not depend on React.' },
          { regex: '^[^./]', message: 'The library has zero runtime dependencies: relative imports only.' },
        ],
      }],
      'no-restricted-syntax': ['error',
        { selector: 'CallExpression > SpreadElement', message: 'Spreading arrays into calls overflows the stack on large data (RangeError).' },
      ],
    },
  },
  {
    files: ['src/lib/platform/node/**/*.ts'],
    rules: { 'no-restricted-imports': 'off' },
  },

  // Tests and tooling
  {
    files: ['tests/**/*.ts', 'scripts/**/*.{js,mjs}', '*.config.{js,ts}'],
    extends: [js.configs.recommended, tseslint.configs.recommended],
    languageOptions: { globals: globals.node },
  },
])
