import { useState } from 'react';
import { downloadWorkbook } from 'excel-forge/browser';
import { formatBytes, ms, runInWorker } from '../workerClient';
import type { WorkbookPreview } from '../demos/preview';
import { Preview } from '../components/Preview';

const SIZES = [100, 1_000, 10_000, 50_000, 100_000, 500_000, 1_000_000];

interface Run {
  readonly rows: number;
  readonly profile: 'orders' | 'styled';
  readonly cells: number;
  readonly buildMs?: number;
  readonly writeMs?: number;
  readonly readMs?: number;
  readonly readError?: string;
  readonly size: number;
  readonly bytes?: Uint8Array;
  readonly error?: string;
}

export function LargeDataPage() {
  const [profile, setProfile] = useState<'orders' | 'styled'>('orders');
  const [selected, setSelected] = useState<readonly number[]>([100, 1_000, 10_000, 100_000]);
  const [runs, setRuns] = useState<readonly Run[]>([]);
  const [busy, setBusy] = useState<string | null>(null);
  const [preview, setPreview] = useState<{ title: string; data: WorkbookPreview } | null>(null);
  const [previewError, setPreviewError] = useState<string | null>(null);

  const show = async (r: Run): Promise<void> => {
    if (!r.bytes) return;
    const title = `benchmark-${r.profile}-${r.rows}.xlsx`;
    setPreviewError(null);
    setBusy(`preview of ${r.rows.toLocaleString()} rows…`);
    try {
      // Copy: the read request transfers its buffer to the worker, and this run keeps its bytes for Download.
      const res = await runInWorker({ kind: 'read', bytes: r.bytes.slice(), name: title, mode: 'full' });
      if (res.preview) setPreview({ title, data: res.preview });
    } catch (e) {
      setPreview(null);
      setPreviewError(e instanceof Error ? e.message : String(e));
    } finally {
      setBusy(null);
    }
  };

  const toggle = (n: number) => setSelected((s) => (s.includes(n) ? s.filter((x) => x !== n) : [...s, n].sort((a, b) => a - b)));

  const start = async () => {
    for (const rows of selected) {
      setBusy(`${rows.toLocaleString()} rows…`);
      try {
        const r = await runInWorker({ kind: 'bench', profile, rows });
        setRuns((all) => [{ rows, profile, cells: r.cells, size: r.size, ...r.timings, ...(r.bytes ? { bytes: r.bytes } : {}) }, ...all]);
      } catch (e) {
        setRuns((all) => [{ rows, profile, cells: 0, size: 0, error: e instanceof Error ? e.message : String(e) }, ...all]);
      }
    }
    setBusy(null);
  };

  return (
    <>
      <header className="page-head">
        <h1>Large data benchmark</h1>
        <p className="muted">
          Builds an order dataset (12 columns), writes it to XLSX, then reads it back — all in a Web Worker, measured with
          <code> performance.now()</code> in this browser. Results depend on your machine; nothing is pre-recorded.
        </p>
      </header>
      <div className="toolbar">
        <div className="segmented" role="radiogroup" aria-label="Dataset">
          <button role="radio" aria-checked={profile === 'orders'} className={profile === 'orders' ? 'seg active' : 'seg'} onClick={() => setProfile('orders')}>Plain values</button>
          <button role="radio" aria-checked={profile === 'styled'} className={profile === 'styled' ? 'seg active' : 'seg'} onClick={() => setProfile('styled')}>Every cell styled + formula</button>
        </div>
      </div>
      <fieldset className="sizes">
        <legend>Row counts</legend>
        {SIZES.map((n) => (
          <label key={n} className="check">
            <input type="checkbox" checked={selected.includes(n)} onChange={() => toggle(n)} disabled={busy !== null} />
            {n.toLocaleString()}
          </label>
        ))}
      </fieldset>
      <p className="muted small">Writes use <code>compactRefs</code> (omits the optional cell reference on consecutive cells: about half the file size, faster write and read; some third-party readers such as ExcelJS need the default). 500k and 1M rows build the whole workbook in memory, so they take tens of seconds and a lot of memory. The read-back streams the sheet XML in blocks, so a ~440 MB sheet part is fine; use excel-forge/streaming for constant memory.</p>
      <div className="row">
        <button onClick={start} disabled={busy !== null || selected.length === 0}>{busy ? `Running ${busy}` : 'Run benchmark'}</button>
        {runs.length > 0 && <button className="secondary" onClick={() => setRuns([])} disabled={busy !== null}>Clear results</button>}
      </div>

      {runs.length > 0 && (
        <div className="grid-wrap results">
          <table className="grid">
            <thead>
              <tr><th>Rows</th><th>Dataset</th><th>Cells</th><th>Build</th><th>Write</th><th>Read back</th><th>File size</th><th>Write rate</th><th /></tr>
            </thead>
            <tbody>
              {runs.map((r, i) => (
                <tr key={i}>
                  <td className="num">{r.rows.toLocaleString()}</td>
                  <td>{r.profile === 'styled' ? 'styled' : 'plain'}</td>
                  {r.error ? (
                    <td colSpan={7} className="error">{r.error}</td>
                  ) : (
                    <>
                      <td className="num">{r.cells.toLocaleString()}</td>
                      <td className="num">{ms(r.buildMs)}</td>
                      <td className="num">{ms(r.writeMs)}</td>
                      <td className={r.readError ? 'error' : 'num'} title={r.readError}>{r.readError ? 'failed (hover)' : ms(r.readMs)}</td>
                      <td className="num">{formatBytes(r.size)}</td>
                      <td className="num">{r.writeMs ? `${Math.round(r.cells / (r.writeMs / 1000)).toLocaleString()} cells/s` : '—'}</td>
                      <td>
                        {r.bytes && (
                          <>
                            <button className="link" onClick={() => r.bytes && downloadWorkbook(r.bytes, `benchmark-${r.profile}-${r.rows}.xlsx`)}>Download</button>
                            {' · '}
                            <button className="link" onClick={() => void show(r)} disabled={busy !== null}>Preview</button>
                          </>
                        )}
                      </td>
                    </>
                  )}
                </tr>
              ))}
            </tbody>
          </table>
        </div>
      )}
      {previewError && <p className="status error" role="status">{previewError}</p>}
      {preview && <Preview key={preview.title} title={preview.title} preview={preview.data} />}
    </>
  );
}
