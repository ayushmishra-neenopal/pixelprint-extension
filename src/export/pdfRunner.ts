import type { ReportContext } from '../report/context';
import type { SheetData } from '../tableau/sheets';
import type { PdfOptions, PdfResult } from './pdf';
import type { PlacedPlan } from './placed';

// Phase 6c: run buildPdf in a Web Worker when the browser allows it, otherwise in the page
// as before. Either way the result is the same PDF; the worker only keeps the panel
// responsive (progress keeps ticking, the menu stays usable) during long builds.

export async function buildPdfOffThread(ctx: ReportContext, sheets: SheetData[], options: PdfOptions, placed?: PlacedPlan): Promise<PdfResult & { where: 'worker' | 'page' }> {
  try {
    const result = await inWorker(ctx, sheets, options, placed);
    return { ...result, where: 'worker' };
  } catch (err) {
    console.warn('[PixelPrint] PDF worker unavailable, building in the page:', err);
    const { buildPdf } = await import('./pdf');
    return { ...(await buildPdf(ctx, sheets, options, placed)), where: 'page' };
  }
}

// One worker is kept for the session: a fresh one downloads and compiles the 1.66 MB pdfmake +
// fonts chunk again (about 0.2-0.6 s per export). buildPdf keeps nothing between jobs, so the
// PDF is the same. It is let go after a few idle minutes, or right after a big job, to give its
// memory back. A second export while it is busy gets its own one-off worker, as before, so
// exports never wait on each other.
const IDLE_MS = 3 * 60 * 1000;
const BIG_BYTES = 5 * 1024 * 1024;
const BIG_PAGES = 100;
let shared: Worker | undefined;
let sharedBusy = false;
let idleTimer: ReturnType<typeof setTimeout> | undefined;

const newWorker = () => new Worker(new URL('./pdf.worker.ts', import.meta.url), { type: 'module' });

function dropShared(worker: Worker) {
  worker.terminate();
  if (shared === worker) {
    shared = undefined;
    sharedBusy = false;
  }
}

function inWorker(ctx: ReportContext, sheets: SheetData[], options: PdfOptions, placed?: PlacedPlan): Promise<PdfResult> {
  return new Promise((resolve, reject) => {
    const reuse = !sharedBusy;
    let worker: Worker;
    try {
      if (reuse) {
        if (idleTimer !== undefined) clearTimeout(idleTimer);
        idleTimer = undefined;
        shared ??= newWorker();
        worker = shared;
        sharedBusy = true;
      } else {
        worker = newWorker();
      }
    } catch (err) {
      reject(err);
      return;
    }
    worker.onmessage = (e: MessageEvent<{ ok: boolean; buffer?: ArrayBuffer; pageCount?: number; error?: string }>) => {
      if (e.data.ok && e.data.buffer) {
        if (!reuse) worker.terminate();
        else if (e.data.buffer.byteLength > BIG_BYTES || (e.data.pageCount ?? 0) > BIG_PAGES) dropShared(worker);
        else {
          worker.onmessage = null;
          worker.onerror = null;
          sharedBusy = false;
          idleTimer = setTimeout(() => {
            idleTimer = undefined;
            if (shared === worker && !sharedBusy) dropShared(worker);
          }, IDLE_MS);
        }
        resolve({ blob: new Blob([e.data.buffer], { type: 'application/pdf' }), pageCount: e.data.pageCount ?? 0 });
      } else {
        if (reuse) dropShared(worker);
        else worker.terminate();
        reject(new Error(e.data.error ?? 'PDF worker failed'));
      }
    };
    worker.onerror = (e) => {
      if (reuse) dropShared(worker);
      else worker.terminate();
      reject(new Error(e.message || 'PDF worker could not start'));
    };
    try {
      worker.postMessage({ ctx, sheets, options, placed });
    } catch (err) {
      // e.g. a job that can't be cloned: don't leave the shared worker marked busy
      if (reuse) dropShared(worker);
      else worker.terminate();
      reject(err);
    }
  });
}
