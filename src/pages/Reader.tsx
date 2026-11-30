import { useState } from 'react';
import type { ChangeEvent, DragEvent } from 'react';
import { readFileBytes } from 'excel-forge/browser';
import { SAFE_LIMITS } from 'excel-forge/reader';
import type { ReaderLimits } from 'excel-forge/reader';
import type { WorkbookPreview } from '../demos/preview';
import { Preview } from '../components/Preview';
import { formatBytes, ms, runInWorker } from '../workerClient';

type Mode = 'full' | 'fast';
type Preset = 'none' | 'safe' | 'custom';
interface CustomLimits {
  readonly partMb: string;
  readonly totalMb: string;
  readonly ratio: string;
}

const MB = 1024 * 1024;

/** Only the limits the user actually set; anything left empty stays unlimited. */
function limitsFor(preset: Preset, custom: CustomLimits): Partial<ReaderLimits> {
  if (preset === 'none') return {};
  if (preset === 'safe') return SAFE_LIMITS;
  const out: { -readonly [K in keyof ReaderLimits]?: number } = {};
  const num = (s: string): number | undefined => {
    const n = Number(s);
    return s.trim() !== '' && Number.isFinite(n) && n > 0 ? n : undefined;
  };
  const part = num(custom.partMb);
  const total = num(custom.totalMb);
  const ratio = num(custom.ratio);
  if (part !== undefined) out.maxEntryBytes = Math.round(part * MB);
  if (total !== undefined) out.maxUncompressedBytes = Math.round(total * MB);
  if (ratio !== undefined) {
    out.maxCompressionRatio = ratio;
    out.ratioThresholdBytes = MB;
  }
  return out;
}

function describeLimits(preset: Preset, limits: Partial<ReaderLimits>): string {
  if (preset === 'none' || Object.keys(limits).length === 0) return 'no limits';
  if (preset === 'safe') return 'safe limits';
  const parts: string[] = [];
  if (limits.maxEntryBytes !== undefined) parts.push(`≤ ${formatBytes(limits.maxEntryBytes)} per part`);
  if (limits.maxUncompressedBytes !== undefined) parts.push(`≤ ${formatBytes(limits.maxUncompressedBytes)} total`);
  if (limits.maxCompressionRatio !== undefined) parts.push(`ratio ≤ ${limits.maxCompressionRatio}:1`);
  return parts.join(', ');
}

function hintFor(message: string, mode: Mode): string {
  if (/LimitExceeded/i.test(message)) return ' Raise or remove the limit under “Safety limits” and read again.';
  if (mode === 'full' && /out of memory|crashed|allocation|Invalid (string|array) length/i.test(message)) {
    return ' The browser ran out of memory building the whole workbook. Try “Fast · values only”, which streams rows instead.';
  }
  return '';
}

export function ReaderPage() {
  const [status, setStatus] = useState<{ text: string; error?: boolean } | null>(null);
  const [preview, setPreview] = useState<{ title: string; data: WorkbookPreview } | null>(null);
  const [busy, setBusy] = useState(false);
  const [drag, setDrag] = useState(false);
  const [mode, setMode] = useState<Mode>('full');
  const [preset, setPreset] = useState<Preset>('none');
  const [custom, setCustom] = useState<CustomLimits>({ partMb: '', totalMb: '', ratio: '' });
  const [lastFile, setLastFile] = useState<File | null>(null);

  const limits = limitsFor(preset, custom);

  const open = async (file: File) => {
    setLastFile(file);
    setBusy(true);
    setStatus({ text: `Reading ${file.name} (${formatBytes(file.size)}, ${mode === 'fast' ? 'values only' : 'full workbook'}, ${describeLimits(preset, limits)})…` });
    try {
      const res = await runInWorker({ kind: 'read', bytes: await readFileBytes(file), name: file.name, mode, limits });
      if (res.preview) setPreview({ title: file.name, data: res.preview });
      setStatus({
        text: `${file.name}: ${formatBytes(res.size)}, ${res.cells.toLocaleString()} cells, read in ${ms(res.timings.readMs)} (${mode === 'fast' ? 'values only' : 'full workbook'}, ${describeLimits(preset, limits)})`,
      });
    } catch (e) {
      const message = e instanceof Error ? e.message : String(e);
      setPreview(null);
      setStatus({ text: message + hintFor(message, mode), error: true });
    } finally {
      setBusy(false);
    }
  };

  const onFile = (e: ChangeEvent<HTMLInputElement>) => {
    const f = e.target.files?.[0];
    e.target.value = '';
    if (f) void open(f);
  };
  const onDrop = (e: DragEvent) => {
    e.preventDefault();
    setDrag(false);
    const f = e.dataTransfer.files[0];
    if (f) void open(f);
  };
  const setField = (key: keyof CustomLimits) => (e: ChangeEvent<HTMLInputElement>) => setCustom((c) => ({ ...c, [key]: e.target.value }));

  return (
    <>
      <header className="page-head">
        <h1>Read an XLSX file</h1>
        <p className="muted">
          Parsed in a Web Worker. Sheets and shared strings are streamed in blocks, so a worksheet larger than the browser&apos;s
          maximum string length still reads. By default nothing is size-limited, like Excel; set limits below when reading files you
          don&apos;t trust. XXE/DTD, path traversal and CRC checks always apply. The file never leaves this tab.
        </p>
      </header>

      <div className="toolbar">
        <div className="segmented" role="radiogroup" aria-label="Read mode">
          <button role="radio" aria-checked={mode === 'full'} className={mode === 'full' ? 'seg active' : 'seg'} onClick={() => setMode('full')} disabled={busy}>
            Full workbook
          </button>
          <button role="radio" aria-checked={mode === 'fast'} className={mode === 'fast' ? 'seg active' : 'seg'} onClick={() => setMode('fast')} disabled={busy}>
            Fast · values only
          </button>
        </div>
        <span className="muted small">
          {mode === 'full'
            ? 'Styles, merges, tables, validation and every cell in memory.'
            : 'Streams rows; memory stays flat. Best for very large files.'}
        </span>
      </div>

      <fieldset className="sizes limits">
        <legend>Safety limits</legend>
        <div className="segmented" role="radiogroup" aria-label="Safety limits">
          {(['none', 'safe', 'custom'] as const).map((p) => (
            <button key={p} role="radio" aria-checked={preset === p} className={preset === p ? 'seg active' : 'seg'} onClick={() => setPreset(p)} disabled={busy}>
              {p === 'none' ? 'No limits' : p === 'safe' ? 'Safe preset' : 'Custom'}
            </button>
          ))}
        </div>
        {preset === 'safe' && (
          <p className="muted small">256 MB per part, 1 GB total, compression ratio ≤ 1000:1, XML depth 256, 10M shared strings.</p>
        )}
        {preset === 'custom' && (
          <div className="limit-fields">
            <label className="field">
              Max part size
              <input type="number" min={1} inputMode="numeric" placeholder="no limit" value={custom.partMb} onChange={setField('partMb')} disabled={busy} />
              MB
            </label>
            <label className="field">
              Max total
              <input type="number" min={1} inputMode="numeric" placeholder="no limit" value={custom.totalMb} onChange={setField('totalMb')} disabled={busy} />
              MB
            </label>
            <label className="field">
              Max compression ratio
              <input type="number" min={1} inputMode="numeric" placeholder="no limit" value={custom.ratio} onChange={setField('ratio')} disabled={busy} />
              : 1
            </label>
          </div>
        )}
      </fieldset>

      <div
        className={drag ? 'drop active' : 'drop'}
        onDragOver={(e) => { e.preventDefault(); setDrag(true); }}
        onDragLeave={() => setDrag(false)}
        onDrop={onDrop}
      >
        <p>Drop an .xlsx here, or</p>
        <div className="row center">
          <label className={busy ? 'file disabled' : 'file'}>
            <input type="file" accept=".xlsx,.xlsm,application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" onChange={onFile} disabled={busy} />
            Choose a file…
          </label>
          {lastFile && (
            <button className="secondary" onClick={() => void open(lastFile)} disabled={busy}>
              Read {lastFile.name} again
            </button>
          )}
        </div>
        <p className="muted small">Try one of the downloaded demo templates, or a file saved from Excel, LibreOffice or Google Sheets.</p>
      </div>
      {status && <p className={status.error ? 'status error' : 'status'} role="status" aria-live="polite">{status.text}</p>}
      {preview && <Preview key={preview.title} title={preview.title} preview={preview.data} />}
    </>
  );
}
