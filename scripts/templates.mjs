// Generates every demo template at full size into examples/templates/ (+ REPORT.md).
import { spawnSync } from 'node:child_process'

const result = spawnSync('npx', ['vitest', 'run', 'tests/templates.test.ts'], {
  stdio: 'inherit',
  shell: true,
  env: { ...process.env, EXCEL_FORGE_TEMPLATES: '1' },
})
process.exit(result.status ?? 1)
