import { buildPdf, type PdfOptions } from './pdf';
import type { ReportContext } from '../report/context';
import type { SheetData } from '../tableau/sheets';
import type { PlacedPlan } from './placed';

// Phase 6c: builds the PDF off the panel's main thread, so a 176-page report no longer
// freezes the panel. Same code as before (buildPdf); only where it runs changes.
// (No `lib: webworker` reference: it clashes with the DOM types the project uses.)

export interface PdfJob {
  ctx: ReportContext;
  sheets: SheetData[];
  options: PdfOptions;
  placed?: PlacedPlan; // the report builder's pages
}

const scope = self as unknown as {
  onmessage: ((e: MessageEvent<PdfJob>) => void) | null;
  postMessage(message: unknown, transfer?: Transferable[]): void;
};

scope.onmessage = async (e) => {
  try {
    const { blob, pageCount } = await buildPdf(e.data.ctx, e.data.sheets, e.data.options, e.data.placed);
    const buffer = await blob.arrayBuffer();
    scope.postMessage({ ok: true, buffer, pageCount }, [buffer]);
  } catch (err) {
    scope.postMessage({ ok: false, error: err instanceof Error ? err.message : String(err) });
  }
};
