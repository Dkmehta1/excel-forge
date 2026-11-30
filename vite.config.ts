import { fileURLToPath } from 'node:url'
import react from '@vitejs/plugin-react'
import { defineConfig } from 'vitest/config'

const entries = fileURLToPath(new URL('./src/lib/entries/', import.meta.url))

// Playground app + tests. `excel-forge` / `excel-forge/<subpath>` resolve to the library source,
// exactly as an app would import the published package.
// https://vite.dev/config/
export default defineConfig({
  plugins: [react()],
  resolve: {
    alias: [
      { find: /^excel-forge$/, replacement: `${entries}index.ts` },
      { find: /^excel-forge\/(.+)$/, replacement: `${entries}$1.ts` },
    ],
  },
  worker: { format: 'es' },
  test: {
    include: ['tests/**/*.test.ts'],
    environment: 'node',
    testTimeout: 60_000,
  },
})
