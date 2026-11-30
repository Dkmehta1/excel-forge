import { fileURLToPath } from 'node:url'
import react from '@vitejs/plugin-react'
import { defineConfig } from 'vitest/config'

const entries = fileURLToPath(new URL('./src/lib/entries/', import.meta.url))

// Playground app + tests. `our-excel` / `our-excel/<subpath>` resolve to the library source,
// exactly as an app would import the published package.
// https://vite.dev/config/
export default defineConfig({
  plugins: [react()],
  resolve: {
    alias: [
      { find: /^our-excel$/, replacement: `${entries}index.ts` },
      { find: /^our-excel\/(.+)$/, replacement: `${entries}$1.ts` },
    ],
  },
  worker: { format: 'es' },
  test: {
    include: ['tests/**/*.test.ts'],
    environment: 'node',
    testTimeout: 60_000,
  },
})
