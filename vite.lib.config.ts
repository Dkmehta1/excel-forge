import { defineConfig } from 'vite'

// Library build (master plan §9.4): ESM only, one output file per source module so consumer
// bundlers tree-shake at module granularity. Declarations come from `tsc -p tsconfig.lib.json`.
export const LIB_ENTRIES = ['index', 'writer', 'reader', 'rows', 'validation', 'tables', 'protection', 'print', 'conditional-formatting', 'comments', 'images', 'cell-images', 'charts', 'chartex', 'shapes', 'sparklines', 'filters', 'passthrough', 'pivots', 'crypto', 'styles', 'streaming', 'csv', 'number-format', 'formula', 'legacy', 'browser', 'node'] as const

export default defineConfig({
  publicDir: false,
  build: {
    outDir: 'dist-lib',
    emptyOutDir: true,
    target: 'es2022',
    minify: false, // consumers minify; keeps output readable and size checks honest
    sourcemap: true,
    lib: {
      entry: Object.fromEntries(LIB_ENTRIES.map((e) => [e, `src/lib/entries/${e}.ts`])),
      formats: ['es'],
    },
    rolldownOptions: {
      external: [/^node:/],
      output: {
        preserveModules: true,
        preserveModulesRoot: 'src/lib',
        entryFileNames: '[name].js',
        // Keep the maps (stack traces still resolve to our file/line) but not a second copy of every source file.
        sourcemapExcludeSources: true,
      },
    },
  },
})
