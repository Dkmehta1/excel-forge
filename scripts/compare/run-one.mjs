// Child process: node --expose-gc run-one.mjs <write|read> <library> <rows> <outDir>
// Prints one JSON line: { ms, sizeBytes, peakRssMb, rows, check, error? }
import { mkdirSync, writeFileSync } from 'node:fs'
import { join } from 'node:path'
import { makeRows, readBytes, readers, writers } from './adapters.mjs'

const [mode, lib, rowsArg, outDir] = process.argv.slice(2)
const n = Number(rowsArg)
const safe = lib.replace(/[^a-z0-9]+/gi, '_')

let peak = process.memoryUsage().rss
const sampler = setInterval(() => {
  peak = Math.max(peak, process.memoryUsage.rss())
}, 10)

function cellText(v) {
  if (v instanceof Date) return v.toISOString().slice(0, 10)
  if (v && typeof v === 'object') return String(v.result ?? v.text ?? v.value ?? JSON.stringify(v))
  return String(v)
}

try {
  if (mode === 'write') {
    // Warm-up: loads the library (timed separately as cold start) and lets the JIT settle.
    const c0 = performance.now()
    await writers[lib](makeRows(20))
    const coldMs = performance.now() - c0
    await writers[lib](makeRows(200))
    const rows = makeRows(n)
    globalThis.gc?.()
    const base = process.memoryUsage().rss
    peak = base
    const t0 = performance.now()
    const bytes = await writers[lib](rows)
    const ms = performance.now() - t0
    peak = Math.max(peak, process.memoryUsage().rss)
    mkdirSync(outDir, { recursive: true })
    writeFileSync(join(outDir, `${safe}-${n}.xlsx`), bytes)
    console.log(JSON.stringify({ ms, coldMs, sizeBytes: bytes.length, peakRssMb: (peak - base) / 1048576 }))
  } else {
    const warm = await readBytes(join(outDir, 'reference-warm.xlsx'))
    const c0 = performance.now()
    await readers[lib](warm)
    const coldMs = performance.now() - c0
    await readers[lib](warm)
    const bytes = await readBytes(join(outDir, `reference-${n}.xlsx`))
    globalThis.gc?.()
    const base = process.memoryUsage().rss
    peak = base
    const t0 = performance.now()
    const data = await readers[lib](bytes)
    const ms = performance.now() - t0
    peak = Math.max(peak, process.memoryUsage().rss)
    // Verify: header + n data rows, and the last row's order id and region survived.
    const rows = data.filter((r) => r && r.length).length
    const expected = makeRows(n)[n]
    const last = data[data.length - 1] ?? []
    const check = cellText(last[0]) === expected[0] && cellText(last[3]) === expected[3] ? 'ok' : `mismatch: ${cellText(last[0])}`
    console.log(JSON.stringify({ ms, coldMs, rows, check, peakRssMb: (peak - base) / 1048576 }))
  }
} catch (e) {
  console.log(JSON.stringify({ error: `${e?.name ?? 'Error'}: ${String(e?.message ?? e).slice(0, 160)}` }))
} finally {
  clearInterval(sampler)
}
