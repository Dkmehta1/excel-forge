// Measures what `npm install <pkg>` puts on disk (package + all dependencies) for each library,
// plus the published tarball/unpacked size from the registry. Writes install-sizes.json.
import { execSync } from 'node:child_process'
import { mkdirSync, readdirSync, rmSync, statSync, writeFileSync } from 'node:fs'
import { join } from 'node:path'
import { tmpdir } from 'node:os'

const root = new URL('../..', import.meta.url).pathname.replace(/^\/([A-Za-z]:)/, '$1')
const pkgs = ['exceljs', 'xlsx', 'xlsx-js-style', 'xlsx-populate', 'write-excel-file', 'read-excel-file', '@office-kit/xlsx', 'excel-bridge', 'hucre']

function dirStats(dir) {
  let bytes = 0
  let files = 0
  const stack = [dir]
  while (stack.length) {
    const d = stack.pop()
    for (const name of readdirSync(d)) {
      const p = join(d, name)
      const s = statSync(p)
      if (s.isDirectory()) stack.push(p)
      else {
        bytes += s.size
        files++
      }
    }
  }
  return { bytes, files }
}

const out = []
for (const name of pkgs) {
  const meta = JSON.parse(execSync(`npm view ${name} --json`, { encoding: 'utf8' }))
  const dir = join(tmpdir(), `oe-install-${name.replace(/[^a-z0-9]/gi, '_')}`)
  rmSync(dir, { recursive: true, force: true })
  mkdirSync(dir, { recursive: true })
  writeFileSync(join(dir, 'package.json'), '{"name":"probe","version":"1.0.0","private":true}')
  execSync(`npm install ${name}@${meta.version} --no-audit --no-fund --ignore-scripts --loglevel=error`, { cwd: dir, stdio: 'ignore' })
  const nm = join(dir, 'node_modules')
  const packages = readdirSync(nm).flatMap((n) => (n.startsWith('@') ? readdirSync(join(nm, n)).map((m) => `${n}/${m}`) : n.startsWith('.') ? [] : [n]))
  const { bytes, files } = dirStats(nm)
  const row = {
    name,
    version: meta.version,
    tarballKb: meta.dist?.tarball ? null : null,
    unpackedKb: meta.dist?.unpackedSize ? +(meta.dist.unpackedSize / 1024).toFixed(1) : null,
    fileCount: meta.dist?.fileCount ?? null,
    installedPackages: packages.length,
    installedKb: +(bytes / 1024).toFixed(0),
    installedFiles: files,
  }
  out.push(row)
  console.log(`${name.padEnd(18)} published ${String(row.unpackedKb).padStart(8)} KB   installed ${String(row.installedKb).padStart(7)} KB in ${String(row.installedPackages).padStart(3)} packages`)
  rmSync(dir, { recursive: true, force: true })
}
writeFileSync(join(root, 'scripts/compare/install-sizes.json'), JSON.stringify(out, null, 2))
