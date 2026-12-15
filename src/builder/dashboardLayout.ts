// "Dashboard layout": the dashboard PixelPrint sits on, rebuilt on a report page. Each worksheet
// zone becomes an ordinary sheet block at the same relative place and size, on the builder's snap
// grid. Pure functions: no DOM, no Tableau (the panel reads the zones, the builder places blocks).

export interface DashboardZone {
  id: number;
  sheet: string;
  x: number;
  y: number;
  width: number;
  height: number;
  floating?: boolean;
}

export interface FittedBlock {
  sheet: string;
  zoneId: number;
  col: number;
  span: number;
  row: number;
  rows: number;
}

export interface DashboardFit {
  blocks: FittedBlock[];
  dropped: Array<{ sheet: string; why: 'overlap' | 'too-small' | 'outside' }>;
  portrait: boolean /* the dashboard is taller than wide */;
}

type Axis = 'x' | 'y';
/** A zone in dashboard pixels (cut at the top and left edges), with its area (the smaller one gives way). */
interface Rect {
  zone: DashboardZone;
  x0: number;
  y0: number;
  x1: number;
  y1: number;
  area: number;
}
/**
 * Tableau's tiled layout as nested containers: a leaf is one zone; a split lays its parts side by side
 * (`axis` 'x') or one above the other ('y'), in that order. Its box: the extent of its zones.
 */
interface Node {
  rect?: Rect;
  axis?: Axis;
  kids: Node[];
  x0: number;
  y0: number;
  x1: number;
  y1: number;
}
/**
 * A stretch of one direction: pixels p0–p1 of the dashboard on grid lines a0–a1, and how a pixel there maps
 * to a (fractional) grid line. Where nothing had to move, that's the whole dashboard's scale, so edges that
 * line up in Tableau line up on the grid even in different containers.
 */
interface Span {
  p0: number;
  p1: number;
  a0: number;
  a1: number;
  f: (p: number) => number;
}

const finite = (...n: number[]) => n.every((v) => typeof v === 'number' && Number.isFinite(v));
const clampInt = (v: number, lo: number, hi: number) => Math.min(hi, Math.max(lo, Math.round(Number.isFinite(v) ? v : lo)));
/** Rounded to a grid line (the 1e6 rounding keeps float noise from tipping a half). */
const round6 = (v: number) => Math.round(Math.round(v * 1e6) / 1e6);
/** Reading order in the dashboard: top to bottom, left to right (the zone id settles ties). */
const byReading = (a: DashboardZone, b: DashboardZone) => a.y - b.y || a.x - b.x || a.id - b.id;
/** Edges this close (pixels) count as shared: Tableau's own rounding. */
const EPS = 1;
/**
 * Zones that overlap by no more than this count as touching (a shared edge, snapped to one line): a few pixels,
 * or a small share of the smaller zone, so a layout off by a pixel or two (padding, rounding) still reads as rows
 * and columns instead of zones over each other.
 */
const touchTol = (a: number, b: number) => Math.max(4, 0.02 * Math.min(a, b));
/** A gap between zones narrower than this share of a grid cell is padding: their edges snap to one line. */
const GAP_CELLS = 0.5;

/**
 * Fit a dashboard's worksheet zones (dashboard pixels, origin top-left; the caller has already removed PixelPrint's
 * zone, non-worksheet and invisible zones) onto a page grid of `cols` × `rows` cells whose cells are `cellW` × `cellH`
 * points (so the grid's aspect is cols*cellW : rows*cellH). The dashboard is scaled uniformly to fit the grid
 * (keeping its proportions), anchored top-left. Zone EDGES are snapped to grid lines (so zones that share an edge in
 * Tableau share it on the grid: no gaps, no overlaps for tiled layouts). Every block is at least minSpan × minRows.
 * Never overlapping, always inside 0..cols / 0..rows. Order of blocks = reading order (top to bottom, left to right).
 * Zones with zero/negative size or entirely outside the dashboard size are dropped as 'outside'.
 *
 * How: the tiled zones are read back into Tableau's containers (rows and columns of zones, nested). Each
 * container knows the least room its zones need (side by side: the sum; one above the other: the most).
 * Grid lines start where the dashboard's scale puts them; where a zone would be under the minimum, the lines
 * of its row or column move as little as they can to make room (its neighbours shrink, or slide along when
 * there is free room further on). When the minimums don't fit in the dashboard's scaled width (or height) the
 * fit stretches that way, up to the whole grid, before anything is left out; only when the grid itself can't
 * hold them are the fewest, smallest zones taken out. Zones that overlap by a few pixels (or a small share of
 * the smaller one) count as touching, and a gap under half a cell between zones is padding: one grid line
 * either way. Zones no cut separates (over each other, or interlocking) are taken out too, smallest first.
 * Zones taken out, then floating zones, keep their own spot: the whole of it when it is free, else the largest
 * free part of it (at least the minimum), or the minimum centred on a smaller spot. One with no free room
 * there is left out: 'too-small' for a zone taken out for room, 'overlap' for the others.
 */
export function fitDashboard(
  zones: DashboardZone[],
  dashboard: { width: number; height: number },
  grid: { cols: number; rows: number; cellW: number; cellH: number; minSpan: number; minRows: number },
): DashboardFit {
  const cols = Number.isFinite(grid.cols) ? Math.max(1, Math.round(grid.cols)) : 12;
  const rows = Number.isFinite(grid.rows) ? Math.max(1, Math.round(grid.rows)) : 24;
  const minSpan = clampInt(grid.minSpan, 1, cols);
  const minRows = clampInt(grid.minRows, 1, rows);
  const cellW = grid.cellW > 0 ? grid.cellW : 1;
  const cellH = grid.cellH > 0 ? grid.cellH : 1;
  const dropped: DashboardFit['dropped'] = [];

  // a zone without numbers can't be placed; one without size is nothing to show
  const sized = zones.filter((z) => {
    const ok = finite(z.x, z.y, z.width, z.height) && z.width > 0 && z.height > 0;
    if (!ok) dropped.push({ sheet: z.sheet, why: 'outside' });
    return ok;
  });
  // the dashboard's size as Tableau gives it; without one, the zones' extent stands in for it
  const given = finite(dashboard.width, dashboard.height) && dashboard.width > 0 && dashboard.height > 0;
  const portrait = given ? dashboard.height > dashboard.width : false;
  const base = given ? dashboard : { width: Infinity, height: Infinity };
  // a zone that starts beyond the dashboard (or ends before it) isn't on it
  const usable = sized.filter((z) => {
    const ok = z.x < base.width && z.y < base.height && z.x + z.width > 0 && z.y + z.height > 0;
    if (!ok) dropped.push({ sheet: z.sheet, why: 'outside' });
    return ok;
  });
  // one reaching past the dashboard's edge (floating) widens it to the zones' bounding box
  const width = Math.max(given ? dashboard.width : 0, ...usable.map((z) => z.x + z.width));
  const height = Math.max(given ? dashboard.height : 0, ...usable.map((z) => z.y + z.height));
  if (!usable.length || !(width > 0 && height > 0)) return { blocks: [], dropped, portrait: given ? portrait : height > width };

  // a zone hanging over the top or left edge is cut there
  const rects: Rect[] = usable
    .map((z) => {
      const x0 = Math.max(0, z.x);
      const y0 = Math.max(0, z.y);
      const x1 = z.x + z.width;
      const y1 = z.y + z.height;
      return { zone: z, x0, y0, x1, y1, area: (x1 - x0) * (y1 - y0) };
    })
    .sort((a, b) => byReading(a.zone, b.zone));
  const lo = (r: Rect | Node, axis: Axis) => (axis === 'x' ? r.x0 : r.y0);
  const hi = (r: Rect | Node, axis: Axis) => (axis === 'x' ? r.x1 : r.y1);
  const minOf = (axis: Axis) => (axis === 'x' ? minSpan : minRows);
  /** Whether two zones cross each other along `axis` (more than Tableau's rounding; `loose`: more than the tolerance). */
  const crosses = (a: Rect, b: Rect, axis: Axis, loose: boolean) => {
    const over = Math.min(hi(a, axis), hi(b, axis)) - Math.max(lo(a, axis), lo(b, axis));
    return over > (loose ? touchTol(hi(a, axis) - lo(a, axis), hi(b, axis) - lo(b, axis)) : EPS);
  };

  // ---- Tableau's containers, read back from where the tiled zones are
  /**
   * The zones in runs along `axis` that no zone crosses (a column / row cut between each two). `loose`: a zone
   * reaching into the next run by no more than the tolerance doesn't cross it (they touch).
   */
  const runs = (set: Rect[], axis: Axis, loose: boolean): Rect[][] => {
    const out: Rect[][] = [];
    for (const r of [...set].sort((a, b) => lo(a, axis) - lo(b, axis) || byReading(a.zone, b.zone))) {
      // the first run it crosses (it and every run after it become one); none: a run of its own
      const j = out.findIndex((run) => run.some((m) => hi(m, axis) > lo(r, axis) && crosses(m, r, axis, loose)));
      if (j < 0) out.push([r]);
      else out.splice(j, out.length - j, [...out.slice(j).flat(), r]);
    }
    return out;
  };
  /** The containers of a set of tiled zones, or the zones no cut separates (they overlap, or interlock). */
  const slice = (set: Rect[]): Node | Rect[] => {
    const box = { x0: Math.min(...set.map((r) => r.x0)), y0: Math.min(...set.map((r) => r.y0)), x1: Math.max(...set.map((r) => r.x1)), y1: Math.max(...set.map((r) => r.y1)) };
    if (set.length === 1) return { rect: set[0], kids: [], ...box };
    // exact cuts first (Tableau's own containers); cuts through a few pixels of overlap only when there are none
    const cut = (loose: boolean): [Axis, Rect[][]] => {
      const ys = runs(set, 'y', loose);
      const xs = runs(set, 'x', loose);
      // rows first (reading order); columns when they cut it finer
      return xs.length > ys.length ? ['x', xs] : ['y', ys];
    };
    const exact = cut(false);
    const [axis, parts] = exact[1].length > 1 ? exact : cut(true);
    if (parts.length < 2) return set;
    const kids: Node[] = [];
    for (const part of parts) {
      const k = slice(part);
      if (Array.isArray(k)) return k;
      kids.push(k);
    }
    return { axis, kids, ...box };
  };
  /** The least grid cells a container's zones need along `axis`, `gone` left out. */
  const need = (n: Node, axis: Axis, gone?: Set<Rect>): number => {
    if (n.rect) return gone?.has(n.rect) ? 0 : minOf(axis);
    const each = n.kids.map((k) => need(k, axis, gone));
    return n.axis === axis ? each.reduce((a, b) => a + b, 0) : Math.max(0, ...each);
  };
  const leaves = (n: Node): Rect[] => (n.rect ? [n.rect] : n.kids.flatMap(leaves));

  /**
   * The zones to leave out so the container needs at most `budget` cells along `axis`, losing as little
   * dashboard area as can be (then as few zones as can be; the earlier ones in reading order kept).
   */
  const trim = (root: Node, axis: Axis, budget: number): Rect[] => {
    type Plan = { cost: number; drop: Rect[] };
    const better = (a: Plan, b: Plan) => a.cost < b.cost - 1e-9 || (Math.abs(a.cost - b.cost) <= 1e-9 && a.drop.length < b.drop.length);
    const memo = new Map<Node, Plan[]>();
    const plans = (n: Node): Plan[] => {
      const known = memo.get(n);
      if (known) return known;
      let out: Plan[];
      if (n.rect) {
        const r = n.rect;
        out = Array.from({ length: budget + 1 }, (_, b) => (b >= minOf(axis) ? { cost: 0, drop: [] } : { cost: r.area, drop: [r] }));
      } else if (n.axis !== axis) {
        // one above the other (for this direction): each part gets the whole budget
        const each = n.kids.map(plans);
        out = Array.from({ length: budget + 1 }, (_, b) => ({ cost: each.reduce((a, p) => a + p[b].cost, 0), drop: each.flatMap((p) => p[b].drop) }));
      } else {
        // side by side: the budget shared out between the parts (the first parts served first on a tie)
        out = Array.from({ length: budget + 1 }, () => ({ cost: 0, drop: [] as Rect[] }));
        for (const k of [...n.kids].reverse()) {
          const p = plans(k);
          out = out.map((_, b) => {
            let best: Plan | undefined;
            for (let t = b; t >= 0; t--) {
              const c = { cost: out[b - t].cost + p[t].cost, drop: [...p[t].drop, ...out[b - t].drop] };
              if (!best || better(c, best)) best = c;
            }
            return best!;
          });
        }
      }
      memo.set(n, out);
      return out;
    };
    return plans(root)[budget].drop;
  };

  // read the containers; zones that won't fit even on the whole grid are left out (and the rest read again).
  // Zones taken out of the containers get a second chance later, in their own spot, like floating ones.
  let tiled = rects.filter((r) => !r.zone.floating);
  let tree: Node | undefined;
  const later: Array<{ rect: Rect; why: 'overlap' | 'too-small' }> = [];
  while (tiled.length) {
    const t = slice(tiled);
    if (Array.isArray(t)) {
      // zones no cut separates (tiled zones over each other, or interlocking ones, which Tableau doesn't make):
      // the smallest steps out (placed later in its own spot, if that is free)
      const victim = [...t].sort((a, b) => a.area - b.area || byReading(b.zone, a.zone))[0];
      later.push({ rect: victim, why: 'overlap' });
      tiled = tiled.filter((r) => r !== victim);
      continue;
    }
    const axis: Axis | undefined = need(t, 'x') > cols ? 'x' : need(t, 'y') > rows ? 'y' : undefined;
    if (!axis) {
      tree = t;
      break;
    }
    const gone = new Set(trim(t, axis, axis === 'x' ? cols : rows));
    if (!gone.size) gone.add([...leaves(t)].sort((a, b) => a.area - b.area)[0]); // can't happen; keeps the loop finite
    for (const r of rects) if (gone.has(r)) later.push({ rect: r, why: 'too-small' });
    tiled = tiled.filter((r) => !gone.has(r));
  }

  // ---- the whole dashboard on the grid: one scale for both directions (it keeps its proportions), as
  // large as the grid allows; stretched one way only when the minimum sizes need more room than that
  const scale = Math.min((cols * cellW) / width, (rows * cellH) / height);
  const rootSpan = (extent: number, cells: number, cell: number, needed: number): Span => {
    const scaled = Math.min(cells, round6((extent * scale) / cell));
    if (needed <= scaled) return { p0: 0, p1: extent, a0: 0, a1: scaled, f: (p) => (p * scale) / cell };
    const a1 = Math.min(cells, needed);
    return { p0: 0, p1: extent, a0: 0, a1, f: (p) => (p * a1) / extent };
  };
  const sx = rootSpan(width, cols, cellW, tree ? need(tree, 'x') : 0);
  const sy = rootSpan(height, rows, cellH, tree ? need(tree, 'y') : 0);
  const at = (s: Span, p: number) => Math.min(s.a1, Math.max(s.a0, round6(s.f(p))));
  /** The part p0–p1 of a span, on grid lines a0–a1: the span's own scale when those are where it puts them. */
  const sub = (s: Span, p0: number, p1: number, a0: number, a1: number): Span =>
    round6(s.f(p0)) === a0 && round6(s.f(p1)) === a1 ? { p0, p1, a0, a1, f: s.f } : { p0, p1, a0, a1, f: p1 > p0 ? (p) => a0 + ((p - p0) * (a1 - a0)) / (p1 - p0) : () => a0 };

  /**
   * Grid lines for edges in a row: `t` where the scale puts the inner ones, `mins` the least cells of each
   * stretch between them (0 for a gap), the ends fixed at a0 and a1 (which leave room for every minimum).
   * The lines move as little as they can in all (L1, by pool-adjacent-violators on the lines less the
   * minimums before them, which must not go down): a zone that grows takes room from its neighbours, and
   * they slide along when there is free room further on.
   */
  const solve = (t: number[], mins: number[], a0: number, a1: number): number[] => {
    const before: number[] = [];
    let acc = 0;
    for (let i = 0; i < t.length; i++) before.push((acc += mins[i]));
    const top = a1 - acc - mins[mins.length - 1];
    const pools: Array<{ vals: number[]; v: number }> = [];
    for (let i = 0; i < t.length; i++) {
      const v = Math.min(top, Math.max(a0, t[i] - before[i]));
      pools.push({ vals: [v], v });
      while (pools.length > 1 && pools[pools.length - 2].v > pools[pools.length - 1].v) {
        const b = pools.pop()!;
        const a = pools.pop()!;
        const vals = [...a.vals, ...b.vals].sort((p, q) => p - q);
        const n = vals.length;
        pools.push({ vals, v: n % 2 ? vals[(n - 1) / 2] : Math.round((vals[n / 2 - 1] + vals[n / 2]) / 2) });
      }
    }
    const lines = pools.flatMap((p) => p.vals.map(() => p.v));
    return [a0, ...lines.map((v, i) => v + before[i]), a1];
  };
  /**
   * Grid lines for things in a row along a span (with the gaps between them): each one's from–to. A gap of
   * less than half a cell (padding) or a slight overlap is no gap: the two edges become one line, halfway.
   */
  const lay = (s: Span, items: Array<{ from: number; to: number; min: number }>): Array<[number, number]> => {
    const pos: number[] = [s.p0];
    const mins: number[] = [];
    const seg: number[] = [];
    const wide = (a: number, b: number) => b - a > EPS && s.f(b) - s.f(a) >= GAP_CELLS;
    let cur = s.p0;
    items.forEach((it, i) => {
      if (wide(cur, it.from)) {
        mins.push(0);
        pos.push(it.from);
      } else if (i > 0) pos[pos.length - 1] = (cur + it.from) / 2;
      seg.push(mins.length);
      mins.push(it.min);
      pos.push(it.to);
      cur = it.to;
    });
    if (wide(cur, s.p1)) {
      mins.push(0);
      pos.push(s.p1);
    }
    const lines = solve(pos.slice(1, -1).map((p) => at(s, p)), mins, s.a0, s.a1);
    return seg.map((i) => [lines[i], lines[i + 1]]);
  };

  type Placed = { zone: DashboardZone; c0: number; c1: number; r0: number; r1: number };
  const placed: Placed[] = [];
  const put = (n: Node, x: Span, y: Span) => {
    if (n.rect) {
      const [c0, c1] = lay(x, [{ from: n.rect.x0, to: n.rect.x1, min: minSpan }])[0];
      const [r0, r1] = lay(y, [{ from: n.rect.y0, to: n.rect.y1, min: minRows }])[0];
      placed.push({ zone: n.rect.zone, c0, c1, r0, r1 });
      return;
    }
    const axis = n.axis!;
    const s = axis === 'x' ? x : y;
    const got = lay(s, n.kids.map((k) => ({ from: lo(k, axis), to: hi(k, axis), min: need(k, axis) })));
    n.kids.forEach((k, i) => {
      const part = sub(s, lo(k, axis), hi(k, axis), got[i][0], got[i][1]);
      put(k, axis === 'x' ? part : x, axis === 'x' ? y : part);
    });
  };
  if (tree) put(tree, sx, sy);

  // ---- zones not in the containers: those taken out of them (in reading order), then the floating ones (over
  // the tiled ones in Tableau). Each keeps its own spot: the whole of it when that is free, else the largest
  // free part of it at least the minimum, or (a spot under the minimum) the minimum centred on it as far as the
  // grid allows. One with no free room there is left out.
  const hits = (a: Omit<Placed, 'zone'>, b: Placed) => a.c0 < b.c1 && b.c0 < a.c1 && a.r0 < b.r1 && b.r0 < a.r1;
  /** Where a block can go along one direction in its spot a–b: from–to, and how far off centre. */
  const spots = (a: number, b: number, cells: number, min: number): Array<{ from: number; to: number; off: number }> => {
    const out: Array<{ from: number; to: number; off: number }> = [];
    const mid = (a + b) / 2;
    if (b - a >= min) {
      for (let f = a; f + min <= b; f++) for (let t = f + min; t <= b; t++) out.push({ from: f, to: t, off: Math.abs((f + t) / 2 - mid) });
      return out;
    }
    for (let f = clampInt(b - min, 0, cells - min); f <= clampInt(a, 0, cells - min); f++) out.push({ from: f, to: f + min, off: Math.abs(f + min / 2 - mid) });
    return out;
  };
  const place = (r: Rect): boolean => {
    const c0 = Math.min(cols, round6(sx.f(r.x0)));
    const c1 = Math.min(cols, round6(sx.f(r.x1)));
    const r0 = Math.min(rows, round6(sy.f(r.y0)));
    const r1 = Math.min(rows, round6(sy.f(r.y1)));
    const across = spots(c0, c1, cols, minSpan);
    const down = spots(r0, r1, rows, minRows);
    const box = down
      .flatMap((d) => across.map((c) => ({ c0: c.from, c1: c.to, r0: d.from, r1: d.to, area: (c.to - c.from) * (d.to - d.from), off: c.off + d.off })))
      .sort((p, q) => q.area - p.area || p.off - q.off || p.r0 - q.r0 || p.c0 - q.c0)
      .find((k) => !placed.some((p) => hits(k, p)));
    if (box) placed.push({ zone: r.zone, c0: box.c0, c1: box.c1, r0: box.r0, r1: box.r1 });
    return !!box;
  };
  for (const { rect, why } of later.sort((a, b) => byReading(a.rect.zone, b.rect.zone))) if (!place(rect)) dropped.push({ sheet: rect.zone.sheet, why });
  for (const r of rects.filter((q) => q.zone.floating)) if (!place(r)) dropped.push({ sheet: r.zone.sheet, why: 'overlap' });

  const blocks = placed
    .sort((a, b) => a.r0 - b.r0 || a.c0 - b.c0 || byReading(a.zone, b.zone))
    .map((p) => ({ sheet: p.zone.sheet, zoneId: p.zone.id, col: p.c0, span: p.c1 - p.c0, row: p.r0, rows: p.r1 - p.r0 }));
  return { blocks, dropped, portrait };
}

/**
 * The zones' own area: moved to the top-left corner and the dashboard's size cut to them. What the
 * report leaves out (PixelPrint's strip, a title, legends along an edge, outer padding) leaves no
 * empty band on the page.
 */
export function contentBox(zones: DashboardZone[]): { zones: DashboardZone[]; size: { width: number; height: number } } {
  const ok = zones.filter((z) => finite(z.x, z.y, z.width, z.height) && z.width > 0 && z.height > 0);
  if (!ok.length) return { zones, size: { width: 0, height: 0 } };
  const x0 = Math.min(...ok.map((z) => z.x));
  const y0 = Math.min(...ok.map((z) => z.y));
  const x1 = Math.max(...ok.map((z) => z.x + z.width));
  const y1 = Math.max(...ok.map((z) => z.y + z.height));
  return { zones: zones.map((z) => ({ ...z, x: z.x - x0, y: z.y - y0 })), size: { width: x1 - x0, height: y1 - y0 } };
}

/**
 * When Tableau doesn't say where the sheets are: an even grid of them over an area of this size,
 * in the dashboard's order (about as many across as the area's shape suggests).
 */
export function evenZones(sheets: string[], size: { width: number; height: number }): DashboardZone[] {
  const n = sheets.length;
  if (!n) return [];
  const across = Math.max(1, Math.min(n, Math.round(Math.sqrt((n * size.width) / size.height))));
  const down = Math.ceil(n / across);
  const w = size.width / across;
  const h = size.height / down;
  return sheets.map((sheet, i) => ({ id: i, sheet, x: (i % across) * w, y: Math.floor(i / across) * h, width: w, height: h }));
}

/**
 * "Dashboard layout", readable: `need[i]` is how many rows blocks[i]'s content needs to be read (a bar chart with many
 * bars, a text table with many rows; 0 or less: unknown, it keeps its size). A block short of rows grows to its need
 * (at most `maxRows`); what is under it moves down, an empty gap taking up the push first. If that runs past the
 * page's last row, blocks with more rows than they need give some up (evenly, never below their need or `minRows`)
 * until it fits. Only when even that is not enough do blocks go on to the next page: one at the page's foot keeps
 * the room left if that is at least its size on the dashboard; the others move, in the same order and columns.
 */
export function growToFit<T extends { col: number; span: number; row: number; rows: number }>(
  blocks: T[],
  need: number[],
  rows: number,
  maxRows = rows,
  minRows = 1,
): { here: T[]; next: T[] } {
  const want = blocks.map((b, i) => (need[i] > b.rows ? Math.max(b.rows, Math.min(maxRows, Math.round(need[i]))) : b.rows));
  const least = blocks.map((b, i) => (need[i] > 0 && need[i] < b.rows ? Math.max(minRows, Math.round(need[i])) : b.rows));
  const at = (t: number) => stackBlocks(blocks, want.map((w, i) => (w > blocks[i].rows ? w : w - Math.floor(t * (w - least[i])))), rows);
  let out = at(0);
  for (let k = 1; k <= 10 && out.some((b) => b.row + b.rows > rows); k++) out = at(k / 10);
  const over = out.filter((b) => b.row + b.rows > rows);
  if (!over.length) return { here: out, next: [] };
  const here = out.filter((b) => b.row + b.rows <= rows);
  const top = Math.min(...over.map((b) => b.row));
  return { here, next: over.map((b) => ({ ...b, row: b.row - top, rows: Math.min(rows, b.rows) })) };
}

/**
 * Blocks at `target[i]` rows, each moved by as much as the blocks above it (sharing columns) changed: down by their
 * growth less the empty gap between (a gap of a row stays), up by their shrinking. One at the page's foot short of
 * room keeps what is left if that is at least its own size.
 */
function stackBlocks<T extends { col: number; span: number; row: number; rows: number }>(blocks: T[], target: number[], rows: number): T[] {
  const order = blocks.map((_, i) => i).sort((a, b) => blocks[a].row - blocks[b].row || blocks[a].col - blocks[b].col);
  const out = blocks.map((b) => ({ ...b }));
  const across = (a: { col: number; span: number }, b: { col: number; span: number }) => a.col < b.col + b.span && b.col < a.col + a.span;
  for (const i of order) {
    const b = blocks[i];
    let move: number | undefined;
    for (const j of order) {
      const a = blocks[j];
      if (j === i || !across(a, b) || a.row + a.rows > b.row) continue;
      const shift = out[j].row + out[j].rows - (a.row + a.rows);
      const gap = b.row - (a.row + a.rows);
      const eff = shift > 0 ? Math.max(0, shift - Math.max(0, gap - 1)) : shift;
      move = move === undefined ? eff : Math.max(move, eff);
    }
    const row = Math.max(0, b.row + (move ?? 0));
    out[i].row = row;
    const want = target[i];
    out[i].rows = row + want <= rows || rows - row < Math.min(want, b.rows) ? want : rows - row;
  }
  return out;
}
