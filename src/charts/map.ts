import { cleanColumnName } from '../report/columns';
import type { SheetData } from '../tableau/sheets';
import { isNumberType, TABLEAU_10 } from './model';
import { matchColumn, type SheetSpec } from './suggest';

// "Tableau visual from the sheet" for a MAP: Latitude on Rows, Longitude on Columns (Tableau's
// generated ones, or the data's own), as points, circles sized by a measure, or a density map.
// Tableau can't redraw a map for an extension (createVizImageAsync has no map marks: it drew the
// points as a scatter plot of two numbers, a missing location at 0,0) and its map tiles are on
// Tableau's servers, which the extension doesn't call. PixelPrint draws its own: the countries
// (and US states) bundled with the extension, the sheet's points over them (mapSvg.ts). Filled
// maps (shapes by state, county …) are drawn as a point per location, at the location's centre.

export interface MapPoint {
  lat: number;
  lon: number;
  r: number; // radius, px at the picture's size
  color: string;
}

export interface MapData {
  points: MapPoint[];
  density: boolean; // a density mark: soft, overlapping glows
  sizeBy?: { name: string; min: number; max: number; rMin: number; rMax: number };
  colorBy?: { name: string; categories?: Array<{ label: string; color: string }>; scale?: { min: number; max: number; from: string; to: string } };
  skipped: number; // locations without coordinates (Tableau's "unknown" locations)
  notes: string[];
}

const LAT = /latitude/i;
const LON = /longitude/i;
const R_MIN = 4;
const R_MAX = 17;
const R_PLAIN = 5;
const SCALE = { from: '#C6DBEF', to: '#08519C' };

/** Whether the sheet's design is a map (Latitude on Rows, Longitude on Columns). */
export const isMap = (spec: SheetSpec): boolean => spec.rows.some((f) => LAT.test(f.name) && f.continuous) && spec.columns.some((f) => LON.test(f.name) && f.continuous);

/** The sheet as a map, or undefined. */
export function buildMap(spec: SheetSpec, raw: SheetData): MapData | undefined {
  if (!isMap(spec)) return undefined;
  const columns = raw.columns.map((c, i) => ({ ...c, i }));
  const latC = matchColumn(columns, spec.rows.find((f) => LAT.test(f.name))!);
  const lonC = matchColumn(columns, spec.columns.find((f) => LON.test(f.name))!);
  if (!latC || !lonC) return undefined;

  // the first Marks card with encodings (a map's other layers are left out)
  const card = spec.marks.find((m) => m.encodings.length > 0) ?? spec.marks[0];
  const enc = (type: string) => card?.encodings.find((e) => e.type.toLowerCase() === type);
  const sizeC = (() => {
    const e = enc('size');
    const c = e ? matchColumn(columns, e.field) : undefined;
    return c && isNumberType(c.dataType) ? c : undefined;
  })();
  const colorE = enc('color');
  const colorC = colorE ? matchColumn(columns, colorE.field) : undefined;
  // Tableau's API names the density mark 'heatmap' (MarkType.Heatmap); older designs say 'density'
  const density = /density|heatmap/.test((card?.type ?? '').toLowerCase());

  const num = (v: unknown) => (typeof v === 'number' && Number.isFinite(v) ? v : undefined);
  const located: Array<{ lat: number; lon: number; size?: number; color?: number | string }> = [];
  let skipped = 0;
  for (const r of raw.rows) {
    const lat = num(r[latC.i]?.value);
    const lon = num(r[lonC.i]?.value);
    // an unknown location: no coordinates (Tableau's redraw put it at 0,0)
    if (lat === undefined || lon === undefined || (lat === 0 && lon === 0) || Math.abs(lat) > 90 || Math.abs(lon) > 180) {
      skipped++;
      continue;
    }
    located.push({
      lat,
      lon,
      size: sizeC ? num(r[sizeC.i]?.value) : undefined,
      color: colorC ? (isNumberType(colorC.dataType) ? num(r[colorC.i]?.value) : r[colorC.i]?.text || '(blank)') : undefined,
    });
  }
  if (located.length === 0) return undefined;

  // sizes: by area, as Tableau sizes its circles
  const sizes = located.map((p) => p.size).filter((v): v is number => v !== undefined && v >= 0);
  const sMin = sizes.length ? Math.min(...sizes) : 0;
  const sMax = sizes.length ? Math.max(...sizes) : 0;
  const radius = (v: number | undefined) => (v === undefined || !sizeC ? R_PLAIN : sMax === sMin ? (R_MIN + R_MAX) / 2 : R_MIN + (R_MAX - R_MIN) * Math.sqrt(Math.max(0, v - sMin) / (sMax - sMin)));

  // colours: a colour per value (Tableau 10), or a blue scale for a measure
  let colorBy: MapData['colorBy'];
  let colorOf: (v: number | string | undefined) => string = () => TABLEAU_10[0];
  if (colorC && isNumberType(colorC.dataType)) {
    const vs = located.map((p) => p.color).filter((v): v is number => typeof v === 'number');
    const min = Math.min(...vs);
    const max = Math.max(...vs);
    colorOf = (v) => (typeof v === 'number' ? mix(SCALE.from, SCALE.to, max === min ? 1 : (v - min) / (max - min)) : '#BAB0AC');
    if (vs.length) colorBy = { name: cleanColumnName(colorC.name), scale: { min, max, ...SCALE } };
  } else if (colorC) {
    const labels = [...new Set(located.map((p) => String(p.color)))];
    const at = new Map(labels.map((l, k) => [l, TABLEAU_10[k % TABLEAU_10.length]]));
    colorOf = (v) => at.get(String(v)) ?? TABLEAU_10[0];
    colorBy = { name: cleanColumnName(colorC.name), categories: labels.slice(0, 12).map((label) => ({ label, color: at.get(label)! })) };
  }

  const notes = ["Drawn by PixelPrint from the sheet's locations, over a plain map. A picture: Office can't edit maps."];
  if (skipped) notes.push(`${skipped.toLocaleString()} location${skipped === 1 ? '' : 's'} without coordinates (unknown to Tableau) left out.`);
  return {
    points: located.map((p) => ({ lat: p.lat, lon: p.lon, r: radius(p.size), color: colorOf(p.color) })),
    density,
    ...(sizeC && sizes.length ? { sizeBy: { name: cleanColumnName(sizeC.name), min: sMin, max: sMax, rMin: R_MIN, rMax: R_MAX } } : {}),
    ...(colorBy ? { colorBy } : {}),
    skipped,
    notes,
  };
}

/** a → b at t (0…1), as #RRGGBB. */
function mix(a: string, b: string, t: number): string {
  const p = (h: string) => [1, 3, 5].map((k) => parseInt(h.slice(k, k + 2), 16));
  const [x, y] = [p(a), p(b)];
  return `#${x.map((v, k) => Math.round(v + (y[k] - v) * Math.max(0, Math.min(1, t))).toString(16).padStart(2, '0')).join('')}`;
}
