// The dashboard picture without PixelPrint in it. Tableau draws the whole dashboard, PixelPrint's
// own zone included (its toolbar and recent files); a report must not show that.
//  - PixelPrint floating: it's hidden for the moment of the picture, then shown again (nothing
//    else on the dashboard moves when a floating object hides).
//  - PixelPrint tiled (hiding it would re-flow the other zones): its strip is cut off the
//    picture when it runs along an edge, else its area is blanked.

import type { Dashboard, DashboardObject } from '@tableau/extensions-api-types';
import { captureDashboard, type SheetImage } from './viewImage';

/** PixelPrint's zones on the dashboard: the one that opened this window, and any extension named PixelPrint. */
export function pixelprintZones(dashboard: Dashboard, knownIds: number[]): DashboardObject[] {
  return dashboard.objects.filter((o) => String(o.type) === 'extension' && (knownIds.includes(o.id) || /pixel\s*print/i.test(o.name ?? '')));
}

/**
 * Tableau's picture of the dashboard without PixelPrint. `forExport`: a floating PixelPrint is
 * hidden while the picture is taken (previews don't flicker it: they blank it instead).
 */
export async function cleanDashboardImage(dashboard: Dashboard, knownIds: number[], forExport: boolean): Promise<SheetImage | undefined> {
  const zones = pixelprintZones(dashboard, knownIds).filter((z) => z.isVisible !== false);
  const floating = forExport ? zones.filter((z) => z.isFloating) : [];
  let shot: SheetImage | undefined;
  if (floating.length) {
    const vis = (tableau as unknown as { DashboardObjectVisibilityType: { Hide: string; Show: string } }).DashboardObjectVisibilityType;
    try {
      await dashboard.setDashboardObjectVisibilityAsync(new Map(floating.map((z) => [z.id, vis.Hide])) as never);
      await new Promise((r) => setTimeout(r, 350)); // Tableau redraws without it
      shot = await captureDashboard(dashboard.name, true);
    } catch (err) {
      console.warn('[PixelPrint] could not hide PixelPrint for the dashboard picture:', err);
    } finally {
      await dashboard.setDashboardObjectVisibilityAsync(new Map(floating.map((z) => [z.id, vis.Show])) as never).catch(() => undefined);
    }
  }
  const hidden = new Set(shot ? floating.map((z) => z.id) : []);
  shot ??= await captureDashboard(dashboard.name, forExport);
  if (!shot) return undefined;
  const rest = zones.filter((z) => !hidden.has(z.id));
  return rest.length ? withoutZones(shot, rest, dashboard.size) : shot;
}

/** The picture with these zones cut off its edges, or blanked where they sit inside it. */
async function withoutZones(shot: SheetImage, zones: DashboardObject[], size: { width: number; height: number } | undefined): Promise<SheetImage> {
  if (!size?.width || !size?.height) return shot;
  const sx = shot.width / size.width;
  const sy = shot.height / size.height;
  let crop = { x0: 0, y0: 0, x1: shot.width, y1: shot.height };
  const blanks: Array<{ x: number; y: number; w: number; h: number }> = [];
  for (const z of zones) {
    const r = { x: z.position.x * sx, y: z.position.y * sy, w: z.size.width * sx, h: z.size.height * sy };
    const near = (a: number, b: number, total: number) => Math.abs(a - b) <= total * 0.02;
    const fullWidth = r.w >= shot.width * 0.95;
    const fullHeight = r.h >= shot.height * 0.95;
    if (fullWidth && near(r.y, 0, shot.height)) crop = { ...crop, y0: Math.max(crop.y0, r.y + r.h) };
    else if (fullWidth && near(r.y + r.h, shot.height, shot.height)) crop = { ...crop, y1: Math.min(crop.y1, r.y) };
    else if (fullHeight && near(r.x, 0, shot.width)) crop = { ...crop, x0: Math.max(crop.x0, r.x + r.w) };
    else if (fullHeight && near(r.x + r.w, shot.width, shot.width)) crop = { ...crop, x1: Math.min(crop.x1, r.x) };
    else blanks.push(r);
  }
  const w = Math.round(crop.x1 - crop.x0);
  const h = Math.round(crop.y1 - crop.y0);
  if (w < 20 || h < 20) return shot; // nothing sensible left: keep Tableau's picture
  const bitmap = await createImageBitmap(new Blob([shot.data as BlobPart], { type: 'image/png' }));
  const canvas = Object.assign(document.createElement('canvas'), { width: w, height: h });
  const g = canvas.getContext('2d')!;
  g.drawImage(bitmap, -Math.round(crop.x0), -Math.round(crop.y0));
  g.fillStyle = '#FFFFFF';
  for (const b of blanks) g.fillRect(b.x - crop.x0, b.y - crop.y0, b.w, b.h);
  const base64 = canvas.toDataURL('image/png').split(',')[1];
  const bin = atob(base64);
  const data = new Uint8Array(bin.length);
  for (let i = 0; i < bin.length; i++) data[i] = bin.charCodeAt(i);
  return { base64, data, width: w, height: h };
}
