import type { ChartModel, SheetChart } from '../charts/model';

// Office exports (PowerPoint, Word, Excel) write NATIVE charts: editable, with their numbers in
// an embedded/linked sheet (right-click → Edit Data). When a native chart can't be written —
// the library refuses it, its XML can't be built, or the finished file fails to write — the
// same chart goes in as a picture instead (the PDF's ECharts drawing, as a PNG), so the
// reader never loses a chart. A chart that can't even be drawn as a picture keeps the text note.
//
// How: each exporter builds once natively and records the charts that failed. If any did (or
// the whole file failed to write), those charts (or, after a file failure, every chart) are
// drawn as PNGs and the file is built again with pictures in their place.

export interface ChartPng {
  base64: string; // PNG bytes, base64 (no data: prefix)
  data: Uint8Array;
  width: number; // px at 96 dpi (the PNG itself is drawn at 2× for print)
  height: number;
}

/** Charts to draw as pictures, by model. */
export type ChartImages = Map<ChartModel, ChartPng>;

/** SVG text → PNG (2×). Default: the browser's canvas; Node scripts can set their own. */
export type SvgRasterizer = (svg: string, width: number, height: number) => Promise<Uint8Array>;

const settings: { rasterize?: SvgRasterizer; forceImages: boolean } = { forceImages: false };

/** Tests and scripts: a rasterizer for Node, or every chart as a picture (to check the fallback). */
export function setChartImageOptions(o: { rasterize?: SvgRasterizer; forceImages?: boolean }): void {
  if (o.rasterize) settings.rasterize = o.rasterize;
  if (o.forceImages !== undefined) settings.forceImages = o.forceImages;
}

/** How big each exporter wants its pictures: px wide, and optionally the plot's height in px. */
export type ImageSize = (m: ChartModel) => { width: number; plotHeight?: number };

/**
 * Build natively; when charts fail, draw them as pictures and build again. `build` gets the
 * pictures to use (charts in this map go in as pictures) and a set to add each chart to whose
 * native form failed. A failure of the whole build turns every chart into a picture.
 */
export async function withChartImageFallback<T>(
  models: ChartModel[],
  size: ImageSize,
  build: (images: ChartImages, failed: Set<ChartModel>) => Promise<T>,
): Promise<T> {
  let failed = new Set<ChartModel>(settings.forceImages ? models : []);
  if (failed.size === 0) {
    try {
      const out = await build(new Map(), failed);
      if (failed.size === 0) return out;
      warn(`${failed.size} chart(s) couldn't be written as native charts; adding them as pictures`);
    } catch (err) {
      if (models.length === 0) throw err;
      warn(`The file failed with native charts (${err instanceof Error ? err.message : String(err)}); adding every chart as a picture`);
      failed = new Set(models);
    }
  }
  const images: ChartImages = new Map();
  for (const m of failed) {
    const png = await chartPng(m, size(m)).catch((err) => {
      warn(`Chart "${m.title}" couldn't be drawn as a picture either: ${err instanceof Error ? err.message : String(err)}`);
      return undefined;
    });
    if (png) images.set(m, png);
  }
  return build(images, new Set());
}

/** The chart drawn as in the PDF (ECharts), as a PNG `width` px wide. */
export async function chartPng(m: ChartModel, s: { width: number; plotHeight?: number }): Promise<ChartPng> {
  const { chartSvg, CHART_FONTS } = await import('../charts/render');
  // a plot height of the box it fills (panels keep their own: their height is per panel)
  const model = s.plotHeight && !m.panels ? { ...m, height: s.plotHeight } : m;
  const fontSize = Math.max(11, Math.round(s.width / 90));
  const r = chartSvg(model, { width: s.width, fontSize, fontFamily: CHART_FONTS });
  const data = await (settings.rasterize ?? browserRasterize)(r.svg, r.width, r.height);
  return { data, base64: toBase64(data), width: r.width, height: r.height };
}

/**
 * "Tableau visual from the sheet": Tableau's drawings (SVG) as PNGs for Office, which can't take
 * SVG everywhere. A drawing that can't be converted is dropped and the chart says so.
 */
export async function preparePictures(sheets: Array<{ chart?: SheetChart }>): Promise<void> {
  for (const s of sheets) {
    const p = s.chart?.picture;
    if (!p || p.png) continue;
    try {
      const data = await (settings.rasterize ?? browserRasterize)(p.svg, p.width, p.height);
      p.png = { data, base64: toBase64(data), width: p.width, height: p.height };
    } catch (err) {
      warn(`Tableau's picture of "${p.title}" couldn't be converted: ${err instanceof Error ? err.message : String(err)}`);
      s.chart = { placement: s.chart!.placement, problem: `Tableau's picture of the chart couldn't be added: ${err instanceof Error ? err.message : String(err)}` };
    }
  }
}

/** Fit a w × h picture inside a box, keeping its proportions, centred. */
export function fitInBox(png: { width: number; height: number }, box: { x: number; y: number; w: number; h: number }): { x: number; y: number; w: number; h: number } {
  const k = Math.min(box.w / png.width, box.h / png.height);
  const w = png.width * k;
  const h = png.height * k;
  return { x: box.x + (box.w - w) / 2, y: box.y, w, h };
}

async function browserRasterize(svg: string, width: number, height: number): Promise<Uint8Array> {
  if (typeof Image === 'undefined' || typeof document === 'undefined') throw new Error('no canvas to draw the picture on');
  const img = new Image(width, height);
  img.src = `data:image/svg+xml;charset=utf-8,${encodeURIComponent(svg)}`;
  await img.decode();
  const canvas = Object.assign(document.createElement('canvas'), { width: width * 2, height: height * 2 });
  const g = canvas.getContext('2d');
  if (!g) throw new Error('no 2D canvas');
  g.fillStyle = '#FFFFFF';
  g.fillRect(0, 0, canvas.width, canvas.height);
  g.drawImage(img, 0, 0, canvas.width, canvas.height);
  const blob = await new Promise<Blob | null>((ok) => canvas.toBlob(ok, 'image/png'));
  if (!blob) throw new Error('the canvas gave no PNG');
  return new Uint8Array(await blob.arrayBuffer());
}

function toBase64(bytes: Uint8Array): string {
  let s = '';
  for (let i = 0; i < bytes.length; i += 0x8000) s += String.fromCharCode(...bytes.subarray(i, i + 0x8000));
  return btoa(s);
}

function warn(message: string): void {
  console.warn(`[PixelPrint] ${message}`);
}
