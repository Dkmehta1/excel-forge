import { Activity, Suspense, lazy, useEffect, useState, useTransition } from 'react';
import type { ReactNode } from 'react';
import { CATALOG } from './demos/templates/catalog';
import './App.css';

// Pages are code-split: the first load only ships the shell + overview.
const TemplatesPage = lazy(() => import('./pages/Templates').then((m) => ({ default: m.TemplatesPage })));
const LargeDataPage = lazy(() => import('./pages/LargeData').then((m) => ({ default: m.LargeDataPage })));
const ReaderPage = lazy(() => import('./pages/Reader').then((m) => ({ default: m.ReaderPage })));

interface Route {
  readonly path: string;
  readonly label: string;
  readonly title: string;
  readonly render: () => ReactNode;
}

const ROUTES: readonly Route[] = [
  { path: '/', label: 'Overview', title: 'excel-forge demo', render: () => <Overview /> },
  { path: '/small', label: 'Small data demos', title: 'Small data demos · excel-forge', render: () => <TemplatesPage initialSize="small" /> },
  { path: '/huge', label: 'Huge data demos', title: 'Huge data demos · excel-forge', render: () => <TemplatesPage initialSize="huge" /> },
  { path: '/large-data', label: 'Benchmark', title: 'Benchmark · excel-forge', render: () => <LargeDataPage /> },
  { path: '/reader', label: 'Reader', title: 'Reader · excel-forge', render: () => <ReaderPage /> },
];

const readHash = (): string => window.location.hash.replace(/^#/, '') || '/';

/** Hash routing; route changes run in a transition so the old page stays while the next chunk loads. */
function useHashRoute(): readonly [string, boolean] {
  const [route, setRoute] = useState(readHash);
  const [pending, startTransition] = useTransition();
  useEffect(() => {
    const on = (): void => startTransition(() => setRoute(readHash()));
    window.addEventListener('hashchange', on);
    return () => window.removeEventListener('hashchange', on);
  }, []);
  return [route, pending];
}

const STATUS: readonly string[] = [
  'Write & read XLSX — zero runtime dependencies',
  'Every cell type, rich text, hyperlinks, formulas (+ shared / array)',
  'Styles with deduplication, named cell styles, number-format renderer',
  'Merges, freeze panes, filters with criteria, outline, protection, printing',
  'Tables, data validation, conditional formatting (incl. data bars, icon sets)',
  'Notes and threaded comments, checkbox cells',
  'Images (PNG/JPEG/GIF/SVG, in-cell), shapes, charts (incl. radar, combo, waterfall…)',
  'Pivot tables (create + preserve), external links and unknown parts preserved',
  'Streaming writer & reader, rows API, CSV, ODS, legacy .xls/.xlsb reading',
  'Password-protected (encrypted) workbooks, ZIP64',
  'Formula evaluation engine',
];

function Overview() {
  const small = CATALOG.filter((t) => t.size === 'small').length;
  return (
    <>
      <title>excel-forge demo</title>
      <header className="page-head">
        <h1>excel-forge demo dashboard</h1>
        <p className="muted">Zero-dependency, tree-shakeable XLSX for the browser and Node. Every button creates or reads a real file with our package only.</p>
      </header>
      <div className="stats">
        <a className="stat" href="#/small"><strong>{small}</strong><span>small-data templates</span></a>
        <a className="stat" href="#/huge"><strong>{CATALOG.length - small}</strong><span>huge-data templates (up to 1M rows)</span></a>
        <a className="stat" href="#/large-data"><strong>7</strong><span>benchmark sizes, 100 → 1,000,000 rows</span></a>
        <a className="stat" href="#/reader"><strong>4</strong><span>input formats: xlsx/xlsm, xls, xlsb, ods</span></a>
      </div>
      <section className="card wide">
        <h2>What the package does</h2>
        <ul className="status-list">
          {STATUS.map((label) => <li key={label}><span className="dot done" aria-hidden="true" />{label}</li>)}
        </ul>
      </section>
    </>
  );
}

export default function App() {
  const [route, pending] = useHashRoute();
  const current = ROUTES.find((r) => r.path === route) ?? (ROUTES[0] as Route);
  // Pages stay mounted once visited (<Activity> hides them), so a running benchmark or an open
  // preview survives switching tabs; hidden pages pause their effects.
  const [visited, setVisited] = useState<ReadonlySet<string>>(() => new Set([current.path]));
  if (!visited.has(current.path)) setVisited(new Set(visited).add(current.path));

  return (
    <div className="layout">
      <title>{current.title}</title>
      <nav className="nav" aria-label="Demo pages" aria-busy={pending}>
        <a className="brand" href="#/">excel-forge</a>
        {ROUTES.map((r) => (
          <a key={r.path} href={`#${r.path}`} aria-current={current.path === r.path ? 'page' : undefined}>{r.label}</a>
        ))}
        {pending && <span className="muted small" role="status">Loading…</span>}
      </nav>
      <main className="page">
        <Suspense fallback={<p className="muted">Loading…</p>}>
          {ROUTES.filter((r) => visited.has(r.path)).map((r) => (
            <Activity key={r.path} mode={r.path === current.path ? 'visible' : 'hidden'}>
              {r.render()}
            </Activity>
          ))}
        </Suspense>
      </main>
    </div>
  );
}
