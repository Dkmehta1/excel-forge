import { memo, useDeferredValue, useState, useTransition } from 'react';
import { downloadWorkbook } from 'excel-forge/browser';
import { CATALOG } from '../demos/templates/catalog';
import type { Category, TemplateMeta } from '../demos/templates/catalog';
import type { WorkbookPreview } from '../demos/preview';
import { Preview } from '../components/Preview';
import { formatBytes, ms, runInWorker } from '../workerClient';

type SizeFilter = 'all' | 'small' | 'huge';
type Shown = { readonly title: string; readonly data: WorkbookPreview };

const CATEGORIES: readonly ('All' | Category)[] = ['All', ...new Set(CATALOG.map((t) => t.category))];
const HUGE_OPTIONS = [1_000, 10_000, 50_000, 100_000, 250_000, 500_000, 1_000_000];

/** One card owns its own async action state (React 19 async transitions). */
const TemplateCard = memo(function TemplateCard({ t, onPreview }: { t: TemplateMeta; onPreview: (p: Shown) => void }) {
  const [rows, setRows] = useState(t.rows);
  const [result, setResult] = useState<{ text: string; error?: boolean } | null>(null);
  const [isPending, startTransition] = useTransition();

  const run = (mode: 'download' | 'preview'): void =>
    startTransition(async () => {
      try {
        const n = t.size === 'huge' ? rows : undefined;
        const res = await runInWorker({ kind: 'template', templateId: t.id, preview: true, ...(n !== undefined ? { rows: n } : {}) });
        if (mode === 'download' && res.bytes) await downloadWorkbook(res.bytes, n !== undefined && n !== t.rows ? t.file.replace('.xlsx', `-${n}.xlsx`) : t.file);
        if (res.preview) onPreview({ title: t.file, data: res.preview });
        const tm = res.timings;
        setResult({ text: `${res.cells.toLocaleString()} cells · build ${ms(tm.buildMs)} · write ${ms(tm.writeMs)}${tm.readMs !== undefined ? ` · read ${ms(tm.readMs)}` : ''} · ${formatBytes(res.size)}` });
      } catch (e) {
        setResult({ text: e instanceof Error ? e.message : String(e), error: true });
      }
    });

  return (
    <article className="card" aria-busy={isPending}>
      <div className="card-top">
        <span className="badge">{t.id}</span>
        <span className={`size ${t.size}`}>{t.size === 'huge' ? 'Huge data' : 'Small data'}</span>
      </div>
      <h2>{t.title}</h2>
      <p className="muted">{t.description}</p>
      <p className="chips">{t.features.map((f) => <span key={f} className="chip">{f}</span>)}</p>
      {t.size === 'huge' ? (
        <label className="field">
          Rows
          <select value={rows} onChange={(e) => setRows(Number(e.target.value))} disabled={isPending}>
            {[...new Set([t.rows, ...HUGE_OPTIONS])].sort((a, b) => a - b).map((n) => <option key={n} value={n}>{n.toLocaleString()}</option>)}
          </select>
        </label>
      ) : (
        <p className="muted small">{t.rows.toLocaleString()} data rows</p>
      )}
      <div className="row">
        <button onClick={() => run('download')} disabled={isPending}>{isPending ? 'Working…' : 'Download .xlsx'}</button>
        <button className="secondary" onClick={() => run('preview')} disabled={isPending}>Preview</button>
      </div>
      {result && <p className={result.error ? 'result error' : 'result'} role="status">{result.text}</p>}
    </article>
  );
});

export function TemplatesPage({ initialSize }: { initialSize: SizeFilter }) {
  const [size, setSize] = useState<SizeFilter>(initialSize);
  const [category, setCategory] = useState<'All' | Category>('All');
  const [preview, setPreview] = useState<Shown | null>(null);
  // Filtering re-renders many cards; deferring keeps the toggles instant.
  const deferredSize = useDeferredValue(size);
  const deferredCategory = useDeferredValue(category);
  const list = CATALOG.filter((t) => (deferredSize === 'all' || t.size === deferredSize) && (deferredCategory === 'All' || t.category === deferredCategory));

  return (
    <>
      <header className="page-head">
        <h1>Demo templates</h1>
        <p className="muted">
          {CATALOG.length} workbooks built with our package from realistic, seeded data. Small ones show features; huge ones scale to
          1,000,000 rows. Building and writing run in a Web Worker in this tab.
        </p>
      </header>

      <div className="toolbar" role="group" aria-label="Filters">
        <div className="segmented" role="radiogroup" aria-label="Data size">
          {(['all', 'small', 'huge'] as const).map((s) => (
            <button key={s} role="radio" aria-checked={size === s} className={size === s ? 'seg active' : 'seg'} onClick={() => setSize(s)}>
              {s === 'all' ? 'All data sizes' : s === 'small' ? 'Small data' : 'Huge data'}
            </button>
          ))}
        </div>
        <select value={category} onChange={(e) => setCategory(e.target.value as 'All' | Category)} aria-label="Category">
          {CATEGORIES.map((c) => <option key={c}>{c}</option>)}
        </select>
        <span className="muted small">{list.length} shown</span>
      </div>

      <div className="cards">
        {list.map((t) => <TemplateCard key={t.id} t={t} onPreview={setPreview} />)}
      </div>

      {preview && <Preview key={preview.title} title={preview.title} preview={preview.data} />}
    </>
  );
}
