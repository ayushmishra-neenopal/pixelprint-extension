// Tableau's own image of a worksheet, through PixelPrint's local helper (helper/server.mjs), which
// calls Tableau Desktop's External Client API. An extension can't take a picture of a sheet by
// itself; with the helper running next to Tableau Desktop 2026.3.1+, a visual Office can't edit
// (a map, a density map, packed bubbles …) goes into the report exactly as Tableau draws it.
// Without the helper (Tableau Cloud, an older Desktop, the helper not started) this returns
// undefined and the report falls back to Tableau's redraw, PixelPrint's drawing or the table.

const HELPER = 'http://localhost:4179';
/** After the helper fails to answer, don't ask again for this long (each export would wait for it). */
const RETRY_AFTER = 30_000;
let downSince = 0;

export interface SheetImage {
  base64: string;
  data: Uint8Array;
  width: number; // px
  height: number;
}

function warn(message: string): void {
  console.warn(`[PixelPrint] ${message}`);
}

/**
 * Whether PixelPrint's helper answers on this computer (the dashboard's picture needs it). Asked at most every
 * 10 seconds; a helper that isn't running answers at once (connection refused), so this is quick.
 */
let helperSeen: { at: number; up: Promise<boolean> } | undefined;
export function helperRunning(): Promise<boolean> {
  if (helperSeen && Date.now() - helperSeen.at < 10_000) return helperSeen.up;
  const up = fetch(`${HELPER}/api/status`, { headers: { 'X-PixelPrint-Request': '1' }, signal: AbortSignal.timeout(3000) })
    .then((r) => r.ok)
    .catch(() => false);
  helperSeen = { at: Date.now(), up };
  return up;
}

/**
 * The open workbook's name, from Tableau Desktop through the helper (the Extensions API has no
 * workbook name). undefined when the helper isn't running or Tableau doesn't answer in time.
 */
export async function workbookName(): Promise<string | undefined> {
  try {
    const response = await fetch(`${HELPER}/api/status`, { headers: { 'X-PixelPrint-Request': '1' }, signal: AbortSignal.timeout(4000) });
    if (!response.ok) return undefined;
    const data = (await response.json()) as { workbook?: string };
    return data.workbook?.trim() || undefined;
  } catch {
    return undefined;
  }
}

/**
 * Tableau's pictures, kept until the dashboard changes (forgetImages: filters, parameters, Refresh):
 * each one is Tableau drawing the view, which takes seconds. A picture Tableau couldn't give is
 * asked again only after a while, not on every redraw.
 */
const MISS_FOR = 30_000;
const recent = new Map<string, { until: number; image: Promise<SheetImage | undefined> }>();

/** The dashboard changed: its pictures are drawn again when next asked for. */
export function forgetImages(): void {
  recent.clear();
}

/** The worksheet as Tableau draws it, or undefined when the helper isn't running or can't get it. */
export const captureSheet = (sheet: string) => capture(`/api/sheet-image?sheet=${encodeURIComponent(sheet)}`, `"${sheet}"`);

/** The whole dashboard as Tableau draws it (a full-page picture in the report), or undefined. */
export const captureDashboard = (dashboard: string, fresh = false) => capture(`/api/dashboard-image?dashboard=${encodeURIComponent(dashboard)}`, `dashboard "${dashboard}"`, fresh);

/** `fresh`: always ask Tableau now (the export, right after hiding PixelPrint). */
function capture(path: string, what: string, fresh = false): Promise<SheetImage | undefined> {
  const hit = recent.get(path);
  if (hit && !fresh && Date.now() < hit.until) return hit.image;
  const image = fetchImage(path, what);
  const entry = { until: Infinity, image };
  recent.set(path, entry);
  void image.then((img) => {
    if (!img) entry.until = Date.now() + MISS_FOR; // a miss is asked again after a while
  });
  return image;
}

async function fetchImage(path: string, what: string): Promise<SheetImage | undefined> {
  if (Date.now() - downSince < RETRY_AFTER) return undefined;
  let response: Response;
  try {
    response = await fetch(`${HELPER}${path}`, {
      headers: { 'X-PixelPrint-Request': '1' },
      signal: AbortSignal.timeout(180_000), // a scrolling sheet needs Tableau's whole-workbook export
    });
  } catch {
    downSince = Date.now(); // not running (connection refused): fall back quietly
    return undefined;
  }
  try {
    const body = (await response.json()) as { png?: string; width?: number; height?: number; error?: string };
    if (!response.ok || !body.png || !body.width || !body.height) {
      warn(`Tableau's image of ${what} isn't available: ${body.error ?? response.status}`);
      return undefined;
    }
    const bin = atob(body.png);
    const data = new Uint8Array(bin.length);
    for (let i = 0; i < bin.length; i++) data[i] = bin.charCodeAt(i);
    return { base64: body.png, data, width: body.width, height: body.height };
  } catch (err) {
    warn(`Tableau's image of ${what} couldn't be read: ${err instanceof Error ? err.message : String(err)}`);
    return undefined;
  }
}

/** An SVG that shows the image (the previews and anything that expects the picture's SVG). */
export function imageSvg(img: SheetImage): string {
  return `<svg xmlns="http://www.w3.org/2000/svg" width="${img.width}" height="${img.height}" viewBox="0 0 ${img.width} ${img.height}"><image width="${img.width}" height="${img.height}" href="data:image/png;base64,${img.base64}"/></svg>`;
}
