/** Promise wrapper around the shared Excel worker. */
import type { WorkerRequest, WorkerResponse } from './workers/excel.worker';

type Ok = Extract<WorkerResponse, { ok: true }>;
type DistributiveOmit<T, K extends PropertyKey> = T extends unknown ? Omit<T, K> : never;

let worker: Worker | undefined;
let nextId = 1;
const pending = new Map<number, { resolve: (r: Ok) => void; reject: (e: Error) => void }>();

function getWorker(): Worker {
  if (!worker) {
    worker = new Worker(new URL('./workers/excel.worker.ts', import.meta.url), { type: 'module' });
    worker.onmessage = (e: MessageEvent<WorkerResponse>) => {
      const p = pending.get(e.data.id);
      if (!p) return;
      pending.delete(e.data.id);
      if (e.data.ok) p.resolve(e.data);
      else p.reject(new Error(e.data.error));
    };
    worker.onerror = (e) => {
      for (const p of pending.values()) p.reject(new Error(e.message || 'Worker crashed (out of memory?)'));
      pending.clear();
      worker?.terminate();
      worker = undefined;
    };
  }
  return worker;
}

export function runInWorker(req: DistributiveOmit<WorkerRequest, 'id'>): Promise<Ok> {
  const id = nextId++;
  const full = { ...req, id } as WorkerRequest;
  return new Promise<Ok>((resolve, reject) => {
    pending.set(id, { resolve, reject });
    const transfer = full.kind === 'read' ? [full.bytes.buffer as ArrayBuffer] : [];
    getWorker().postMessage(full, transfer);
  });
}

export function formatBytes(n: number): string {
  if (n < 1024) return `${n} B`;
  if (n < 1024 * 1024) return `${(n / 1024).toFixed(1)} KB`;
  return `${(n / 1024 / 1024).toFixed(2)} MB`;
}

export function ms(n: number | undefined): string {
  if (n === undefined) return '—';
  return n >= 1000 ? `${(n / 1000).toFixed(2)} s` : `${Math.round(n)} ms`;
}
