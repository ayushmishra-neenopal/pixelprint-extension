import { feature } from 'topojson-client';
import type { GeometryCollection, Topology } from 'topojson-specification';
import world from 'world-atlas/countries-110m.json';
import usStates from 'us-atlas/states-10m.json';
import type { MapData } from './map';

// A map sheet drawn by PixelPrint (map.ts): Web Mercator like Tableau's maps, fitted to the
// sheet's points; the countries of the world (Natural Earth 1:110m, world-atlas) and, when the
// points are in the United States, its states (US Census 1:10m, us-atlas), bundled with the
// extension (its CSP allows no map tiles). Plain SVG (paths, circles, text) for pdfmake's
// svg-to-pdfkit and for the PNG Office gets: no filters, no gradients.

const FONT = 'Roboto, Helvetica, Arial, sans-serif';
const WATER = '#E9EFF4';
const LAND = '#F8F8F6';
const BORDER = '#C5CCD3';
const STATE = '#D5DAE0';
const INK = '#1F2933';
const MUTED = '#7B8794';

type Ring = number[][];
type Geometry = { type: string; coordinates: unknown };
type Feature = { geometry: Geometry | null };

const shapes = (topo: unknown, object: string): Feature[] => {
  const t = topo as Topology;
  return (feature(t, t.objects[object] as GeometryCollection) as unknown as { features: Feature[] }).features;
};
let maps = 0;
let worldShapes: Feature[] | undefined;
let stateShapes: Feature[] | undefined;

const rad = Math.PI / 180;
/** Web Mercator y (unitless), latitude clamped as the tiles are. */
const mercY = (lat: number) => Math.log(Math.tan(Math.PI / 4 + (Math.max(-85, Math.min(85, lat)) * rad) / 2));

export function mapSvg(map: MapData, size: { width: number; height: number }): { svg: string; width: number; height: number } {
  const { width, height } = size;
  worldShapes ??= shapes(world, 'countries');
  const legendW = map.sizeBy || map.colorBy ? Math.min(170, Math.round(width * 0.24)) : 0;
  const plot = { x: 0, y: 0, w: width - legendW, h: height };

  // the view: the points' extent with a margin, at least ~4° across, the plot's shape
  const lons = map.points.map((p) => p.lon);
  const ys = map.points.map((p) => mercY(p.lat));
  let [x0, x1] = [Math.min(...lons) * rad, Math.max(...lons) * rad];
  let [y0, y1] = [Math.min(...ys), Math.max(...ys)];
  const minSpan = 4 * rad;
  const grow = (a: number, b: number, span: number): [number, number] => {
    const m = (a + b) / 2;
    const s = Math.max(span, (b - a) * 1.18 + 2 * rad);
    return [m - s / 2, m + s / 2];
  };
  [x0, x1] = grow(x0, x1, minSpan);
  [y0, y1] = grow(y0, y1, minSpan);
  const k = Math.min(plot.w / (x1 - x0), plot.h / (y1 - y0));
  const cx = (x0 + x1) / 2;
  const cy = (y0 + y1) / 2;
  const px = (lon: number) => plot.x + plot.w / 2 + (lon * rad - cx) * k;
  const py = (lat: number) => plot.y + plot.h / 2 - (mercY(lat) - cy) * k;
  const view = { w: plot.w, h: plot.h };

  // the outlines: rings as path data, points rounded to 0.1 px, repeats dropped, rings off the view skipped
  const ringPath = (ring: Ring): string => {
    let d = '';
    let last = '';
    let prevLon: number | undefined;
    let shift = 0; // a ring crossing the date line goes on past ±180° (the clip cuts it), not back across the map
    let minX = Infinity, maxX = -Infinity, minY = Infinity, maxY = -Infinity;
    for (const [rawLon, lat] of ring) {
      if (prevLon !== undefined && Math.abs(rawLon - prevLon) > 180) shift += rawLon < prevLon ? 360 : -360;
      prevLon = rawLon;
      const lon = rawLon + shift;
      const x = px(lon);
      const y = py(lat);
      minX = Math.min(minX, x); maxX = Math.max(maxX, x); minY = Math.min(minY, y); maxY = Math.max(maxY, y);
      const at = `${x.toFixed(1)} ${y.toFixed(1)}`;
      if (at === last) continue;
      d += `${d === '' ? 'M' : 'L'}${at}`;
      last = at;
    }
    if (maxX < -2 || minX > view.w + 2 || maxY < -2 || minY > view.h + 2) return '';
    if ((maxX - minX) * (maxY - minY) < 0.5) return ''; // smaller than a dot here
    return `${d}Z`;
  };
  const geomPath = (g: Geometry | null): string => {
    if (!g) return '';
    const polys = g.type === 'Polygon' ? [g.coordinates as Ring[]] : g.type === 'MultiPolygon' ? (g.coordinates as Ring[][]) : [];
    return polys.map((rings) => rings.map(ringPath).join('')).join('');
  };

  const inUS = map.points.some((p) => p.lon > -170 && p.lon < -60 && p.lat > 15 && p.lat < 72);
  const clip = `pp-map-clip-${++maps}`; // several maps in one page's SVG keep their own
  const parts: string[] = [];
  parts.push(`<defs><clipPath id="${clip}"><rect x="0" y="0" width="${plot.w}" height="${plot.h}"/></clipPath></defs>`);
  parts.push(`<rect x="0" y="0" width="${plot.w}" height="${plot.h}" fill="${WATER}"/>`);
  parts.push(`<g clip-path="url(#${clip})">`);
  const land = worldShapes.map((f) => geomPath(f.geometry)).filter(Boolean).join('');
  if (land) parts.push(`<path d="${land}" fill="${LAND}" stroke="${BORDER}" stroke-width="0.6" stroke-linejoin="round"/>`);
  if (inUS) {
    stateShapes ??= shapes(usStates, 'states');
    const states = stateShapes.map((f) => geomPath(f.geometry)).filter(Boolean).join('');
    if (states) parts.push(`<path d="${states}" fill="none" stroke="${STATE}" stroke-width="0.5" stroke-linejoin="round"/>`);
  }
  // the marks: biggest first, so small ones stay visible on top
  const ordered = [...map.points].sort((a, b) => b.r - a.r);
  for (const p of ordered) {
    const x = px(p.lon).toFixed(1);
    const y = py(p.lat).toFixed(1);
    parts.push(
      map.density
        ? `<circle cx="${x}" cy="${y}" r="${(p.r * 1.8).toFixed(1)}" fill="${p.color}" fill-opacity="0.22"/><circle cx="${x}" cy="${y}" r="${(p.r * 0.9).toFixed(1)}" fill="${p.color}" fill-opacity="0.3"/>`
        : `<circle cx="${x}" cy="${y}" r="${p.r.toFixed(1)}" fill="${p.color}" fill-opacity="0.78" stroke="#FFFFFF" stroke-width="0.8"/>`,
    );
  }
  parts.push('</g>');
  parts.push(`<rect x="0.5" y="0.5" width="${plot.w - 1}" height="${plot.h - 1}" fill="none" stroke="${BORDER}" stroke-width="1"/>`);

  // the legend, on the right: colour, then size
  if (legendW) {
    const lx = plot.w + 14;
    let ly = 16;
    const text = (x: number, y: number, s: string, size = 11, color = INK) =>
      `<text x="${x}" y="${y}" font-family="${FONT}" font-size="${size}" fill="${color}">${esc(fit(s, Math.floor((legendW - (x - lx) - 6) / (size * 0.55))))}</text>`;
    if (map.colorBy) {
      parts.push(text(lx, ly, map.colorBy.name, 11, MUTED));
      ly += 16;
      if (map.colorBy.categories) {
        for (const c of map.colorBy.categories) {
          parts.push(`<circle cx="${lx + 5}" cy="${ly - 4}" r="5" fill="${c.color}"/>`, text(lx + 16, ly, c.label));
          ly += 16;
        }
      } else if (map.colorBy.scale) {
        const s = map.colorBy.scale;
        const steps = 6;
        const w = Math.max(60, legendW - 30);
        for (let i = 0; i < steps; i++) parts.push(`<rect x="${(lx + (i * w) / steps).toFixed(1)}" y="${ly - 9}" width="${(w / steps + 0.5).toFixed(1)}" height="10" fill="${mixHex(s.from, s.to, i / (steps - 1))}"/>`);
        ly += 14;
        parts.push(text(lx, ly, short(s.min), 10, MUTED), `<text x="${lx + w}" y="${ly}" text-anchor="end" font-family="${FONT}" font-size="10" fill="${MUTED}">${esc(short(s.max))}</text>`);
        ly += 18;
      }
      ly += 8;
    }
    if (map.sizeBy) {
      const s = map.sizeBy;
      parts.push(text(lx, ly, s.name, 11, MUTED));
      ly += 10;
      const marks = [s.min, (s.min + s.max) / 2, s.max];
      for (const v of marks) {
        const r = s.max === s.min ? (s.rMin + s.rMax) / 2 : s.rMin + (s.rMax - s.rMin) * Math.sqrt((v - s.min) / (s.max - s.min));
        ly += r + 4;
        parts.push(`<circle cx="${lx + s.rMax}" cy="${ly.toFixed(1)}" r="${r.toFixed(1)}" fill="#BAC4CE" stroke="#FFFFFF" stroke-width="0.8"/>`, text(lx + 2 * s.rMax + 8, ly + 4, short(v)));
        ly += r;
      }
    }
  }
  return { svg: `<svg xmlns="http://www.w3.org/2000/svg" width="${width}" height="${height}" viewBox="0 0 ${width} ${height}">${parts.join('')}</svg>`, width, height };
}

const esc = (s: string) => s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
const fit = (s: string, chars: number) => (s.length > chars && chars > 3 ? `${s.slice(0, chars - 1)}…` : s);

/** Short number: 1.2M, 45.3K, 812. */
function short(v: number): string {
  const a = Math.abs(v);
  const [d, u] = a >= 1e9 ? [1e9, 'B'] : a >= 1e6 ? [1e6, 'M'] : a >= 1e3 ? [1e3, 'K'] : [1, ''];
  return `${(v / d).toFixed(d === 1 ? (Number.isInteger(v) ? 0 : 2) : 1).replace(/\.0$/, '')}${u}`;
}

function mixHex(a: string, b: string, t: number): string {
  const p = (h: string) => [1, 3, 5].map((k) => parseInt(h.slice(k, k + 2), 16));
  const [x, y] = [p(a), p(b)];
  return `#${x.map((v, k) => Math.round(v + (y[k] - v) * t).toString(16).padStart(2, '0')).join('')}`;
}
