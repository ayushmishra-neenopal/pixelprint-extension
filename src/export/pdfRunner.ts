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

function inWorker(ctx: ReportContext, sheets: SheetData[], options: PdfOptions, placed?: PlacedPlan): Promise<PdfResult> {
  return new Promise((resolve, reject) => {
    let worker: Worker;
    try {
      worker = new Worker(new URL('./pdf.worker.ts', import.meta.url), { type: 'module' });
    } catch (err) {
      reject(err);
      return;
    }
    worker.onmessage = (e: MessageEvent<{ ok: boolean; buffer?: ArrayBuffer; pageCount?: number; error?: string }>) => {
      worker.terminate();
      if (e.data.ok && e.data.buffer) resolve({ blob: new Blob([e.data.buffer], { type: 'application/pdf' }), pageCount: e.data.pageCount ?? 0 });
      else reject(new Error(e.data.error ?? 'PDF worker failed'));
    };
    worker.onerror = (e) => {
      worker.terminate();
      reject(new Error(e.message || 'PDF worker could not start'));
    };
    worker.postMessage({ ctx, sheets, options, placed });
  });
}
