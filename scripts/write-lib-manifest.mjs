// Writes dist-lib/package.json (the publishable manifest) and enforces the zero-dependency rule:
// every import in the built JavaScript must be relative, except `node:*` inside the node entry.
import { readdirSync, readFileSync, statSync, writeFileSync } from 'node:fs'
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

const manifest = {
  name: 'our-excel',
  version: '0.0.0',
  description: 'Zero-dependency, tree-shakeable, TypeScript-first XLSX library for browsers and Node.js',
  license: 'MIT',
  type: 'module',
  sideEffects: false,
  engines: { node: '>=20.19' },
  dependencies: {},
  exports: exportsMap,
}
writeFileSync(join(dist, 'package.json'), JSON.stringify(manifest, null, 2) + '\n')
console.log(`dist-lib/package.json written (${entries.length} subpaths, 0 dependencies)`)
