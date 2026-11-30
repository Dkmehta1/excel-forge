import { useEffect, useRef, useState } from 'react';
import type { CSSProperties, UIEvent } from 'react';
import type { PreviewCell, SheetPreview, WorkbookPreview } from '../demos/preview';

/** Fixed row height lets the grid render only the rows in view (virtualised), so 100k+ rows scroll smoothly. */
const ROW_H = 21;
const OVERSCAN = 20;
const VIEW_H = 560;
const HEADER_W = 52;

function colLetters(n: number): string {
  let s = '';
  for (let x = n + 1; x > 0; x = Math.floor((x - 1) / 26)) s = String.fromCharCode(65 + ((x - 1) % 26)) + s;
  return s;
}

function cellStyle(c: PreviewCell): CSSProperties {
  const deco = [c.u ? 'underline' : '', c.s ? 'line-through' : ''].filter(Boolean).join(' ');
  return {
    fontWeight: c.b ? 700 : undefined,
    fontStyle: c.i || c.nc ? 'italic' : undefined,
    textDecoration: deco || undefined,
    fontSize: c.sz ? `${Math.round(c.sz * (12.5 / 11) * 10) / 10}px` : undefined,
    background: c.bg,
    color: c.nc ? 'var(--muted)' : (c.fg ?? (c.bg ? '#1c2026' : undefined)),
    textAlign: c.al,
  };
}

function SheetGrid({ sheet }: { sheet: SheetPreview }) {
  const [top, setTop] = useState(0);
  const ref = useRef<HTMLDivElement>(null);
  const cols = sheet.widths.length;
  const total = sheet.rows.length;
  const start = Math.max(0, Math.floor(top / ROW_H) - OVERSCAN);
  const end = Math.min(total, Math.ceil((top + VIEW_H) / ROW_H) + OVERSCAN);
  const tableW = HEADER_W + sheet.widths.reduce((a, b) => a + b, 0);

  const onScroll = (e: UIEvent<HTMLDivElement>): void => {
    const t = e.currentTarget.scrollTop;
    // Only re-render when the window of rendered rows actually moves.
    if (Math.abs(t - top) >= ROW_H * (OVERSCAN / 2) || t < ROW_H * OVERSCAN) setTop(t);
  };

  const rowsOut = [];
  for (let ri = start; ri < end; ri++) {
    const row = sheet.rows[ri] ?? [];
    const tds = [];
    for (let ci = 0; ci < cols; ci++) {
      const c = row[ci];
      if (c?.cov !== undefined) {
        // Covered by a merge: skip if its anchor is rendered (it spans over us), else draw an empty cell.
        if (c.cov >= start && c.cov < end) continue;
        tds.push(<td key={ci} />);
        continue;
      }
      if (!c) {
        tds.push(<td key={ci} />);
        continue;
      }
      tds.push(
        <td
          key={ci}
          title={c.f}
          colSpan={c.cs && c.cs > 1 ? c.cs : undefined}
          rowSpan={c.rs && c.rs > 1 ? Math.min(c.rs, end - ri) : undefined}
          style={cellStyle(c)}
        >
          {c.t}
        </td>,
      );
    }
    rowsOut.push(
      <tr key={ri} style={{ height: ROW_H }}>
        <th className="rowhead">{sheet.firstRow + ri}</th>
        {tds}
      </tr>,
    );
  }

  return (
    <div className="grid-wrap sheet-view" ref={ref} onScroll={onScroll} style={{ maxHeight: VIEW_H }}>
      <table className="grid excel" style={{ width: tableW }}>
        <colgroup>
          <col style={{ width: HEADER_W }} />
          {sheet.widths.map((w, i) => <col key={i} style={{ width: w }} />)}
        </colgroup>
        <thead>
          <tr>
            <th className="corner" />
            {sheet.widths.map((w, c) => <th key={c} style={w === 0 ? { padding: 0, border: 0 } : undefined}>{w === 0 ? '' : colLetters(c)}</th>)}
          </tr>
        </thead>
        <tbody>
          {start > 0 && <tr style={{ height: start * ROW_H }} aria-hidden="true"><td colSpan={cols + 1} className="spacer" /></tr>}
          {rowsOut}
          {end < total && <tr style={{ height: (total - end) * ROW_H }} aria-hidden="true"><td colSpan={cols + 1} className="spacer" /></tr>}
        </tbody>
      </table>
    </div>
  );
}

export function Preview({ title, preview }: { title: string; preview: WorkbookPreview }) {
  const [active, setActive] = useState(0);
  const sectionRef = useRef<HTMLElement>(null);
  const sheet = preview.sheets[active] ?? preview.sheets[0];

  // Bring the preview into view when it opens, wherever the button was.
  useEffect(() => {
    sectionRef.current?.scrollIntoView({ behavior: 'smooth', block: 'start' });
  }, [preview]);

  if (!sheet) return null;
  const truncated = sheet.rowCount > sheet.rows.length;
  const hasUncached = sheet.rows.some((r) => r.some((c) => c.nc));
  return (
    <section className="preview" aria-label={`Preview of ${title}`} ref={sectionRef}>
      <div className="preview-head">
        <strong>{title}</strong>
        <span className="muted">
          {preview.sheets.length} sheet(s) · {preview.styleRecords} style records
          {preview.protectedStructure ? ' · structure locked' : ''}
        </span>
      </div>
      <p className="chips">
        <span className="chip">{sheet.rowCount.toLocaleString()} rows × {sheet.columnCount} cols</span>
        {sheet.features.map((f) => <span key={f} className="chip">{f}</span>)}
      </p>
      {/* Keyed per sheet: switching tabs remounts the grid at the top-left, like Excel. */}
      <SheetGrid key={active} sheet={sheet} />
      <div className="tabs sheet-tabs" role="tablist">
        {preview.sheets.map((s, i) => (
          <button key={s.name} role="tab" aria-selected={i === active} className={i === active ? 'tab active' : 'tab'} onClick={() => setActive(i)}>
            {s.name}
            {s.state !== 'visible' ? ` (${s.state})` : ''}
          </button>
        ))}
      </div>
      {(truncated || hasUncached) && (
        <p className="muted small">
          {truncated && `Showing ${sheet.rows.length.toLocaleString()} of ${sheet.rowCount.toLocaleString()} rows (preview is capped to keep the tab responsive; the download has every row). `}
          {hasUncached && 'Grey italic cells are formulas with no saved result; Excel shows their value after it recalculates. Hover a cell to see its formula.'}
        </p>
      )}
      {preview.names.length > 0 && (
        <details>
          <summary>Defined names ({preview.names.length})</summary>
          <ul className="names">{preview.names.map((n) => <li key={n}><code>{n}</code></li>)}</ul>
        </details>
      )}
    </section>
  );
}
