// Writes dist-lib/package.json (the publishable manifest) and enforces the zero-dependency rule:
// every import in the built JavaScript must be relative, except `node:*` inside the node entry.
import { copyFileSync, readdirSync, readFileSync, statSync, writeFileSync } from 'node:fs'
import { join, relative, sep } from 'node:path'

const root = new URL('..', import.meta.url).pathname.replace(/^\/([A-Za-z]:)/, '$1')
const dist = join(root, 'dist-lib')
const entries = ['index', 'writer', 'reader', 'rows', 'validation', 'tables', 'protection', 'print', 'conditional-formatting', 'comments', 'images', 'cell-images', 'charts', 'chartex', 'shapes', 'sparklines', 'filters', 'passthrough', 'pivots', 'crypto', 'styles', 'streaming', 'csv', 'number-format', 'formula', 'legacy', 'browser', 'node']

function* walk(dir) {
  for (const name of readdirSync(dir)) {
    const p = join(dir, name)
    if (statSync(p).isDirectory()) yield* walk(p)
    else yield p
  }
}

const problems = []
const importRe = /(?:^|[\s;])(?:import|export)\b[^'"]*?from\s*['"]([^'"]+)['"]|import\(\s*['"]([^'"]+)['"]\s*\)/g
for (const file of walk(dist)) {
  if (!file.endsWith('.js')) continue
  const rel = relative(dist, file).split(sep).join('/')
  const code = readFileSync(file, 'utf8')
  for (const m of code.matchAll(importRe)) {
    const spec = m[1] ?? m[2]
    if (spec.startsWith('.')) continue
    if (spec.startsWith('node:') && rel.startsWith('platform/node/')) continue
    problems.push(`${rel}: imports "${spec}"`)
  }
  if (/\bnew Function\b|\beval\(/.test(code)) problems.push(`${rel}: uses eval/new Function (not CSP-safe)`)
}
if (problems.length) {
  console.error('Library build violates the zero-dependency / CSP rules:\n  ' + problems.join('\n  '))
  process.exit(1)
}

const exportsMap = Object.fromEntries(
  entries.map((e) => {
    const key = e === 'index' ? '.' : `./${e}`
    const target =
      e === 'node'
        ? { types: `./types/entries/${e}.d.ts`, node: `./${e}.js` }
        : { types: `./types/entries/${e}.d.ts`, default: `./${e}.js` }
    return [key, target]
  }),
)
exportsMap['./package.json'] = './package.json'

const repo = 'https://github.com/Dkmehta1/excel-forge'

// Keywords drive npm search ("excel", "xlsx", "spreadsheet", ...) - keep the common search terms first.
const keywords = [
  'excel', 'xlsx', 'spreadsheet', 'workbook', 'worksheet', 'sheet', 'xls', 'csv', 'office', 'openxml', 'ooxml',
  'excel-export', 'excel-import', 'export-excel', 'read-excel', 'write-excel', 'excel-parser', 'excel-generator',
  'xlsx-parser', 'xlsx-writer', 'xlsx-reader', 'excel-to-json', 'json-to-excel', 'formula', 'charts', 'pivot-table',
  'conditional-formatting', 'data-validation', 'styles', 'streaming', 'zero-dependency', 'tree-shakeable',
  'typescript', 'browser', 'nodejs', 'exceljs-alternative', 'sheetjs-alternative',
]

const manifest = {
  name: 'excel-forge',
  version: '0.0.0',
  description: 'Fast, tiny, zero-dependency Excel (XLSX) library: read, write, style, chart and calculate spreadsheets in browsers and Node.js',
  keywords,
  homepage: `${repo}#readme`,
  repository: { type: 'git', url: `git+${repo}.git` },
  bugs: { url: `${repo}/issues` },
  license: 'MIT',
  type: 'module',
  sideEffects: false,
  engines: { node: '>=20.19' },
  dependencies: {},
  // Whitelist: only the built library ships. Templates, tests, scripts, docs and demos never enter the tarball.
  files: ['**/*.js', '**/*.js.map', 'types/**/*.d.ts', '!**/*.xlsx', '!**/*.xls', '!**/*.csv'],
  exports: exportsMap,
}
writeFileSync(join(dist, 'package.json'), JSON.stringify(manifest, null, 2) + '\n')

// README/LICENSE go into the package; relative links (templates, demo code, banner) point at GitHub instead,
// because those files are deliberately not published.
copyFileSync(join(root, 'LICENSE'), join(dist, 'LICENSE'))
const readme = readFileSync(join(root, 'README.md'), 'utf8')
  .replace(/(src=")\.\/([^"]+)/g, `$1${repo}/raw/main/$2`)
  .replace(/\]\(\.\/([^)]+)\)/g, `](${repo}/blob/main/$1)`)
writeFileSync(join(dist, 'README.md'), readme)
console.log(`dist-lib/package.json written (${entries.length} subpaths, 0 dependencies, ${keywords.length} keywords)`)
