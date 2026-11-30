/// <reference lib="webworker" />
/**
 * All heavy work happens here: building templates, writing XLSX, reading files, benchmarks.
 * Results (bytes + timings + a small preview) are transferred back to the page.
 */
import { readXlsx } from 'excel-forge/reader';
import type { ReaderLimits } from 'excel-forge/reader';
import { writeXlsx } from 'excel-forge/writer';
import { ALL_READERS, TEMPLATES } from '../demos/templates/index';
import { largeOrders, largeStyledReport } from '../demos/templates/huge';
import { previewStreamed, previewWorkbook } from '../demos/preview';
import type { WorkbookPreview } from '../demos/preview';

export type WorkerRequest =
  | { readonly id: number; readonly kind: 'template'; readonly templateId: string; readonly rows?: number; readonly preview: boolean }
  | {
      readonly id: number;
      readonly kind: 'read';
      readonly bytes: Uint8Array;
      readonly name: string;
      /** 'full' builds the workbook model; 'fast' streams values only (constant memory per sheet). */
      readonly mode: 'full' | 'fast';
      /** Only the limits the user set; everything else is unlimited. */
      readonly limits?: Partial<ReaderLimits>;
    }
  | { readonly id: number; readonly kind: 'bench'; readonly profile: 'orders' | 'styled'; readonly rows: number };

export interface Timings {
  readonly buildMs?: number;
  readonly writeMs?: number;
  readonly readMs?: number;
  /** Set when writing succeeded but reading the result back failed (e.g. a limit). */
  readonly readError?: string;
}

export type WorkerResponse =
  | {
      readonly id: number;
      readonly ok: true;
      readonly bytes?: Uint8Array;
      readonly size: number;
      readonly timings: Timings;
      readonly cells: number;
      readonly preview?: WorkbookPreview;
    }
  | { readonly id: number; readonly ok: false; readonly error: string };

const scope = self as unknown as DedicatedWorkerGlobalScope;

scope.onmessage = async (e: MessageEvent<WorkerRequest>) => {
  const req = e.data;
  try {
    if (req.kind === 'template') {
      const def = TEMPLATES.find((t) => t.id === req.templateId);
      if (!def) throw new Error(`Unknown template ${req.templateId}`);
      const t0 = performance.now();
      const wb = def.build ? def.build(req.rows) : undefined;
      const t1 = performance.now();
      const bytes = wb ? await writeXlsx(wb) : await (def.stream as (rows?: number) => Promise<Uint8Array>)(req.rows);
      const t2 = performance.now();
      let preview: WorkbookPreview | undefined;
      let readMs: number | undefined;
      if (req.preview) {
        // Preview what a *reader* sees: parse the bytes we just wrote.
        const back = await readXlsx(bytes, { features: ALL_READERS });
        readMs = performance.now() - t2;
        preview = previewWorkbook(back);
      }
      const cells = wb ? wb.worksheets.reduce((n, s) => n + s.rowCount * s.columnCount, 0) : (req.rows ?? def.rows) * 12;
      const res: WorkerResponse = {
        id: req.id, ok: true, bytes, size: bytes.length, cells,
        timings: { buildMs: t1 - t0, writeMs: t2 - t1, ...(readMs !== undefined ? { readMs } : {}) },
        ...(preview ? { preview } : {}),
      };
      scope.postMessage(res, [bytes.buffer as ArrayBuffer]);
    } else if (req.kind === 'read') {
      const t0 = performance.now();
      const limits = req.limits ?? {};
      let preview: WorkbookPreview;
      let cells: number;
      if (req.mode === 'fast') {
        ({ preview, cells } = await previewStreamed(req.bytes, limits));
      } else {
        const wb = await readXlsx(req.bytes, { features: ALL_READERS, limits });
        cells = wb.worksheets.reduce((n, s) => n + s.rowCount * s.columnCount, 0);
        preview = previewWorkbook(wb);
      }
      const readMs = performance.now() - t0;
      const res: WorkerResponse = { id: req.id, ok: true, size: req.bytes.length, cells, timings: { readMs }, preview };
      scope.postMessage(res);
    } else {
      const t0 = performance.now();
      const wb = req.profile === 'styled' ? largeStyledReport(req.rows) : largeOrders(req.rows, 'Benchmark');
      const t1 = performance.now();
      const cells = wb.worksheets.reduce((n, s) => n + s.rowCount * s.columnCount, 0);
      const bytes = await writeXlsx(wb, { compactRefs: true });
      const t2 = performance.now();
      let timings: Timings = { buildMs: t1 - t0, writeMs: t2 - t1 };
      try {
        await readXlsx(bytes); // no limits by default; sheets are streamed, so huge parts are fine
        timings = { ...timings, readMs: performance.now() - t2 };
      } catch (err) {
        timings = { ...timings, readError: err instanceof Error ? `${err.name}: ${err.message}` : String(err) };
      }
      const res: WorkerResponse = { id: req.id, ok: true, bytes, size: bytes.length, cells, timings };
      scope.postMessage(res, [bytes.buffer as ArrayBuffer]);
    }
  } catch (err) {
    const res: WorkerResponse = { id: req.id, ok: false, error: err instanceof Error ? `${err.name}: ${err.message}` : String(err) };
    scope.postMessage(res);
  }
};
