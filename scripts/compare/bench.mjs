// Runs every library at each size in a fresh process, 3 runs (median), writes results.json.
// Usage: node scripts/compare/bench.mjs [sizes=1000,10000,100000] [runs=3]
import { spawnSync } from 'node:child_process'
import { copyFileSync, mkdirSync, writeFileSync } from 'node:fs'
import { join } from 'node:path'
import { readers, writers } from './adapters.mjs'

const root = new URL('../..', import.meta.url).pathname.replace(/^\/([A-Za-z]:)/, '$1')
const outDir = join(root, 'node_modules', '.tmp', 'compare')
mkdirSync(outDir, { recursive: true })
const sizes = (process.argv[2] ?? '1000,10000,100000').split(',').map(Number)
const runs = Number(process.argv[3] ?? 5)
const TIMEOUT = 240_000

function once(mode, lib, n) {
  const p = spawnSync(process.execPath, ['--expose-gc', join(root, 'scripts/compare/run-one.mjs'), mode, lib, String(n), outDir], {
    encoding: 'utf8',
    timeout: TIMEOUT,
    maxBuffer: 1 << 20,
  })
  if (p.error?.code === 'ETIMEDOUT' || p.signal) return { error: `timeout > ${TIMEOUT / 1000}s` }
  const line = p.stdout.trim().split('\n').pop()
  try {
    return JSON.parse(line)
  } catch {
    return { error: (p.stderr || p.stdout || 'no output').trim().split('\n').slice(-1)[0].slice(0, 160) }
  }
}

function median(results) {
  const ok = results.filter((r) => !r.error)
  if (!ok.length) return results[0]
  ok.sort((a, b) => a.ms - b.ms)
  const m = ok[Math.floor(ok.length / 2)]
  return { ...m, runs: ok.length, peakRssMb: Math.max(...ok.map((r) => r.peakRssMb)) }
}

// Tiny warm-up input for readers (written by ExcelJS).
{
  const p = spawnSync(process.execPath, [join(root, 'scripts/compare/run-one.mjs'), 'write', 'exceljs', '200', outDir], { encoding: 'utf8' })
  if (p.status !== 0) throw new Error('could not create warm-up file')
  copyFileSync(join(outDir, 'exceljs-200.xlsx'), join(outDir, 'reference-warm.xlsx'))
}

const results = { node: process.version, platform: `${process.platform} ${process.arch}`, date: new Date().toISOString(), runs, write: {}, read: {} }
// Interleaved: every run visits every library before the next run starts, so transient machine
// load spreads across all libraries instead of penalising whichever ran at that moment.
for (const n of sizes) {
  for (const mode of ['write', 'read']) {
    if (mode === 'read') copyFileSync(join(outDir, `exceljs-${n}.xlsx`), join(outDir, `reference-${n}.xlsx`))
    const libs = Object.keys(mode === 'write' ? writers : readers)
    const all = Object.fromEntries(libs.map((l) => [l, []]))
    for (let i = 0; i < runs; i++) {
      for (const lib of libs) {
        if (all[lib].some((r) => r.error)) continue
        all[lib].push(once(mode, lib, n))
      }
    }
    for (const lib of libs) {
      const m = median(all[lib])
      ;(results[mode][lib] ??= {})[n] = m
      const info = m.error ?? (mode === 'write'
        ? `${m.ms.toFixed(0)} ms  ${(m.sizeBytes / 1024).toFixed(0)} KB  +${m.peakRssMb.toFixed(0)} MB`
        : `${m.ms.toFixed(0)} ms  rows=${m.rows} ${m.check}  +${m.peakRssMb.toFixed(0)} MB`)
      console.log(`${mode.padEnd(5)} ${lib.padEnd(18)} ${String(n).padStart(7)}  ${info}`)
    }
  }
}writeFileSync(join(root, 'scripts/compare/results.json'), JSON.stringify(results, null, 2))
console.log('\nresults written to scripts/compare/results.json')
