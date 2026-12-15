// QA: fitDashboard (src/builder/dashboardLayout.ts), the pure function behind the builder's
// "Dashboard layout" card: a Tableau dashboard's worksheet zones fitted onto one report page grid.
//
//   npx vite build --ssr scripts/qa/dashboard-layout.test.ts --outDir .qa-build-dash --emptyOutDir && node .qa-build-dash/dashboard-layout.test.js
//
// Every case runs on A4 landscape and A4 portrait (12 × 24 grid over the usable area, min block 2 × 2).
// Checks for EVERY case: no overlaps; inside the grid; integer cells; at least minSpan × minRows;
// every input zone exactly once (in blocks or dropped); blocks in reading order; deterministic;
// left/right and above/below order preserved; portrait flag.
// Extra checks for "clean" cases (every zone at least (min + 1) cells once scaled, so no minimum-size
// adjustment is needed): each block within one cell of its zone scaled to the grid; zones that touch in
// Tableau share the grid line (no gaps); aligned edges snap to the same line; bounding box within one
// cell of the dashboard scaled to the grid (proportions kept, anchored top-left); a tiled dashboard
// fully covered (no holes).
// Plus per-case expectations (what must be dropped and why, what must be kept).
// Soft checks (reported as warnings, not failures): same blocks when the zones come in another order.
import { fitDashboard, type DashboardFit, type DashboardZone } from '../../src/builder/dashboardLayout';
import { pageGeometry } from '../../src/builder/model';

type Grid = { cols: number; rows: number; cellW: number; cellH: number; minSpan: number; minRows: number };
type Why = 'overlap' | 'too-small' | 'outside';

interface Case {
  name: string;
  dashboard: { width: number; height: number };
  zones: DashboardZone[];
  tiled?: boolean; // the zones tile the dashboard completely (no floating, no holes)
  minRows?: number; // the builder's own minimum on a landscape page (room for the heading and a KPI's number)
  expect?: (fit: DashboardFit, grid: Grid, check: (ok: boolean, msg: string) => void) => void;
}

const MIN = 2;
function gridFor(orientation: 'landscape' | 'portrait'): Grid {
  const g = pageGeometry('A4', orientation);
  return { cols: 12, rows: 24, cellW: g.usable.width / 12, cellH: g.usable.height / 24, minSpan: MIN, minRows: MIN };
}
const GRIDS: Array<[string, Grid]> = [
  ['A4 landscape', gridFor('landscape')],
  ['A4 portrait', gridFor('portrait')],
];

let nextId = 1;
const z = (sheet: string, x: number, y: number, width: number, height: number, floating = false): DashboardZone =>
  floating ? { id: nextId++, sheet, x, y, width, height, floating: true } : { id: nextId++, sheet, x, y, width, height };

// ---- cases ---------------------------------------------------------------------------------------

function across(n: number, W: number, H: number, prefix = 'Sheet'): DashboardZone[] {
  const out: DashboardZone[] = [];
  for (let i = 0; i < n; i++) {
    const x0 = Math.round((i * W) / n);
    const x1 = Math.round(((i + 1) * W) / n);
    out.push(z(`${prefix} ${i + 1}`, x0, 0, x1 - x0, H));
  }
  return out;
}

const dropsOf = (fit: DashboardFit, sheet: string) => fit.dropped.filter((d) => d.sheet === sheet);
const placed = (fit: DashboardFit, sheet: string) => fit.blocks.some((b) => b.sheet === sheet);

const CASES: Case[] = [
  {
    name: 'tiled 2x2 (1200x800)',
    dashboard: { width: 1200, height: 800 },
    tiled: true,
    zones: [z('NW', 0, 0, 600, 400), z('NE', 600, 0, 600, 400), z('SW', 0, 400, 600, 400), z('SE', 600, 400, 600, 400)],
    expect: (fit, _g, check) => {
      check(fit.dropped.length === 0, 'nothing dropped');
      check(fit.blocks.map((b) => b.sheet).join(',') === 'NW,NE,SW,SE', `reading order NW,NE,SW,SE (got ${fit.blocks.map((b) => b.sheet).join(',')})`);
    },
  },
  {
    name: '3 across (1200x800)',
    dashboard: { width: 1200, height: 800 },
    tiled: true,
    zones: across(3, 1200, 800),
    expect: (fit, _g, check) => check(fit.dropped.length === 0, 'nothing dropped'),
  },
  {
    name: '5 across (1500x600, 12/5 not an integer)',
    dashboard: { width: 1500, height: 600 },
    tiled: true,
    zones: across(5, 1500, 600),
    expect: (fit, g, check) => {
      check(fit.dropped.length === 0, 'nothing dropped');
      const used = Math.max(...fit.blocks.map((b) => b.col + b.span));
      check(used >= g.cols - 1, `uses (nearly) the full width: right edge ${used} of ${g.cols}`);
    },
  },
  {
    name: 'KPI row of 4 tiles over 2 charts (1200x800)',
    dashboard: { width: 1200, height: 800 },
    tiled: true,
    zones: [
      z('KPI Sales', 0, 0, 300, 130), z('KPI Profit', 300, 0, 300, 130), z('KPI Orders', 600, 0, 300, 130), z('KPI Margin', 900, 0, 300, 130),
      z('Trend', 0, 130, 700, 670), z('By Region', 700, 130, 500, 670),
    ],
    expect: (fit, _g, check) => {
      check(fit.dropped.length === 0, `nothing dropped (dropped ${JSON.stringify(fit.dropped)})`);
      const kpis = fit.blocks.filter((b) => b.sheet.startsWith('KPI'));
      check(new Set(kpis.map((b) => b.row)).size === 1 && new Set(kpis.map((b) => b.rows)).size === 1, 'the 4 KPI tiles share one row band');
      check(fit.blocks.slice(0, 4).every((b) => b.sheet.startsWith('KPI')), 'KPIs come first in reading order');
    },
  },
  {
    name: 'sidebar + main area (1200x800)',
    dashboard: { width: 1200, height: 800 },
    tiled: true,
    zones: [z('Sidebar list', 0, 0, 300, 800), z('Main chart', 300, 0, 900, 500), z('Detail table', 300, 500, 900, 300)],
    expect: (fit, _g, check) => {
      check(fit.dropped.length === 0, 'nothing dropped');
      const side = fit.blocks.find((b) => b.sheet === 'Sidebar list');
      const main = fit.blocks.find((b) => b.sheet === 'Main chart');
      const det = fit.blocks.find((b) => b.sheet === 'Detail table');
      if (side && main && det) check(side.rows === main.rows + det.rows, `sidebar as tall as main + detail (${side.rows} vs ${main.rows}+${det.rows})`);
    },
  },
  {
    name: 'nested splits (1200x800)',
    dashboard: { width: 1200, height: 800 },
    tiled: true,
    zones: [
      z('L1', 0, 0, 400, 267), z('L2', 0, 267, 400, 266), z('L3', 0, 533, 400, 267),
      z('R top-left', 400, 0, 400, 500), z('R top-right', 800, 0, 400, 500),
      z('R bottom', 400, 500, 800, 300),
    ],
    expect: (fit, _g, check) => check(fit.dropped.length === 0, 'nothing dropped'),
  },
  {
    name: 'nested splits, tall (1000x1600)',
    dashboard: { width: 1000, height: 1600 },
    tiled: true,
    zones: [
      z('K1', 0, 0, 333, 200), z('K2', 333, 0, 334, 200), z('K3', 667, 0, 333, 200),
      z('Mid left', 0, 200, 600, 700), z('Mid right', 600, 200, 400, 700),
      z('Bottom left A', 0, 900, 500, 350), z('Bottom left B', 0, 1250, 500, 350), z('Bottom right', 500, 900, 500, 700),
    ],
    expect: (fit, _g, check) => check(fit.portrait === true, 'portrait flag set for a tall dashboard'),
  },
  {
    name: 'single sheet filling the dashboard (1200x800)',
    dashboard: { width: 1200, height: 800 },
    tiled: true,
    zones: [z('Only', 0, 0, 1200, 800)],
    expect: (fit, _g, check) => {
      check(fit.blocks.length === 1, 'one block');
      const b = fit.blocks[0];
      if (b) check(b.col === 0 && b.row === 0, `anchored top-left (got col ${b.col}, row ${b.row})`);
    },
  },
  {
    name: 'single sheet, square dashboard (800x800)',
    dashboard: { width: 800, height: 800 },
    tiled: true,
    zones: [z('Square', 0, 0, 800, 800)],
    expect: (fit, _g, check) => check(fit.portrait === false, 'a square dashboard is not portrait'),
  },
  {
    name: 'floating zone on top of a tiled one',
    dashboard: { width: 1200, height: 800 },
    zones: [z('Left', 0, 0, 600, 800), z('Right', 600, 0, 600, 800), z('Floating KPI', 100, 100, 300, 200, true)],
    expect: (fit, _g, check) => {
      check(placed(fit, 'Left') && placed(fit, 'Right'), 'both tiled zones kept');
      const d = dropsOf(fit, 'Floating KPI');
      check(placed(fit, 'Floating KPI') || (d.length === 1 && d[0].why === 'overlap'), `floating zone placed without overlap or dropped as 'overlap' (dropped: ${JSON.stringify(d)})`);
    },
  },
  {
    name: 'floating zone in empty space',
    dashboard: { width: 1200, height: 800 },
    zones: [z('Tiled left', 0, 0, 600, 800), z('Floating right', 700, 100, 400, 500, true)],
    expect: (fit, _g, check) => {
      check(fit.dropped.length === 0, `nothing dropped (dropped ${JSON.stringify(fit.dropped)})`);
    },
  },
  {
    name: 'two floating zones overlapping each other',
    dashboard: { width: 1200, height: 800 },
    zones: [z('Float A', 100, 100, 500, 400, true), z('Float B', 400, 300, 500, 400, true)],
    expect: (fit, _g, check) => {
      check(fit.blocks.length >= 1, 'at least one kept');
      check(fit.dropped.every((d) => d.why === 'overlap'), `any drop is 'overlap' (got ${JSON.stringify(fit.dropped)})`);
      // B's spot is only partly under A: B keeps the free part of it (at least the minimum) instead of being dropped
      check(placed(fit, 'Float A') && placed(fit, 'Float B'), `both kept, B on the free part of its spot (got ${JSON.stringify(fit)})`);
    },
  },
  {
    name: 'tiny isolated zone (smaller than a cell)',
    dashboard: { width: 1200, height: 800 },
    zones: [z('Big', 0, 0, 1200, 600), z('Tiny', 50, 650, 20, 15, true)],
    expect: (fit, g, check) => {
      check(placed(fit, 'Big'), 'big zone kept');
      const t = fit.blocks.find((b) => b.sheet === 'Tiny');
      check(!!t, `tiny zone with room around it is kept at the minimum size (dropped ${JSON.stringify(dropsOf(fit, 'Tiny'))})`);
      if (t) check(t.span === g.minSpan && t.rows === g.minRows, `tiny zone is minSpan x minRows (got ${t.span}x${t.rows})`);
    },
  },
  {
    name: 'thin tiled zone between two wide ones (neighbours shrink)',
    dashboard: { width: 1200, height: 800 },
    tiled: true,
    zones: [z('Left', 0, 0, 595, 800), z('Thin', 595, 0, 10, 800), z('Right', 605, 0, 595, 800)],
    expect: (fit, _g, check) => {
      check(fit.dropped.length === 0, `all three kept: the neighbours have room to shrink (dropped ${JSON.stringify(fit.dropped)})`);
    },
  },
  {
    name: 'short KPI band (30px) over a chart (rows shrink)',
    dashboard: { width: 1200, height: 800 },
    tiled: true,
    zones: [z('KPI band', 0, 0, 1200, 30), z('Chart', 0, 30, 1200, 770)],
    expect: (fit, _g, check) => check(fit.dropped.length === 0, `both kept (dropped ${JSON.stringify(fit.dropped)})`),
  },
  {
    name: '8 equal zones across (cannot all reach the minimum width)',
    dashboard: { width: 1200, height: 800 },
    tiled: true,
    zones: across(8, 1200, 800, 'Col'),
    expect: (fit, g, check) => {
      check(fit.blocks.length >= 1 && fit.blocks.length <= Math.floor(g.cols / g.minSpan), `between 1 and ${Math.floor(g.cols / g.minSpan)} kept (got ${fit.blocks.length})`);
      check(fit.dropped.every((d) => d.why === 'too-small' || d.why === 'overlap'), `drops are 'too-small' or 'overlap' (got ${JSON.stringify(fit.dropped)})`);
    },
  },
  {
    name: 'zero-size and negative-size zones',
    dashboard: { width: 1200, height: 800 },
    zones: [z('Chart', 0, 0, 1200, 800), z('Zero width', 100, 100, 0, 200, true), z('Zero both', 300, 300, 0, 0, true), z('Negative', 400, 400, -50, 100, true)],
    expect: (fit, _g, check) => {
      check(placed(fit, 'Chart'), 'chart kept');
      for (const s of ['Zero width', 'Zero both', 'Negative']) {
        const d = dropsOf(fit, s);
        check(d.length === 1 && d[0].why === 'outside', `'${s}' dropped as 'outside' (got ${JSON.stringify(d)})`);
      }
    },
  },
  {
    name: 'zone entirely outside the dashboard',
    dashboard: { width: 1200, height: 800 },
    zones: [z('Chart', 0, 0, 1200, 800), z('Off to the right', 1300, 100, 300, 300, true), z('Off below', 100, 900, 300, 300, true)],
    expect: (fit, g, check) => {
      check(placed(fit, 'Chart'), 'chart kept');
      for (const s of ['Off to the right', 'Off below']) {
        const d = dropsOf(fit, s);
        check(d.length === 1 && d[0].why === 'outside', `'${s}' dropped as 'outside' (got ${JSON.stringify(d)})`);
      }
      const b = fit.blocks.find((x) => x.sheet === 'Chart');
      if (b) check(b.col + b.span >= g.cols - 1 || b.row + b.rows >= g.rows - 1, 'the outside zone does not shrink the fit (chart still fills one dimension)');
    },
  },
  {
    name: 'zones extending beyond dashboard.size (bounding box used)',
    dashboard: { width: 1000, height: 800 },
    zones: [z('Left', 0, 0, 600, 800), z('Right overflow', 600, 0, 600, 800)],
    expect: (fit, g, check) => {
      check(fit.dropped.length === 0, `nothing dropped (dropped ${JSON.stringify(fit.dropped)})`);
      const l = fit.blocks.find((b) => b.sheet === 'Left');
      const r = fit.blocks.find((b) => b.sheet === 'Right overflow');
      if (l && r) check(Math.abs(l.span - r.span) <= 1, `equal-width zones get (nearly) equal spans when the bounding box (1200x800) is used (got ${l.span} and ${r.span})`);
      // proportions against the bounding box 1200x800
      const s = Math.min((g.cols * g.cellW) / 1200, (g.rows * g.cellH) / 800);
      const expW = (1200 * s) / g.cellW;
      const expH = (800 * s) / g.cellH;
      const right = Math.max(...fit.blocks.map((b) => b.col + b.span));
      const bottom = Math.max(...fit.blocks.map((b) => b.row + b.rows));
      check(Math.abs(right - expW) <= 1 && Math.abs(bottom - expH) <= 1, `bounding box ${right}x${bottom} within one cell of ${expW.toFixed(2)}x${expH.toFixed(2)}`);
    },
  },
  {
    name: 'empty input',
    dashboard: { width: 1200, height: 800 },
    zones: [],
    expect: (fit, _g, check) => {
      check(fit.blocks.length === 0 && fit.dropped.length === 0, 'no blocks, nothing dropped');
      check(fit.portrait === false, 'portrait false for a wide dashboard');
    },
  },
  {
    name: 'empty input, tall dashboard',
    dashboard: { width: 800, height: 1200 },
    zones: [],
    expect: (fit, _g, check) => check(fit.portrait === true, 'portrait true for a tall dashboard'),
  },
  {
    name: 'six thin KPIs over a chart (1200x800, min 3 rows): every sheet kept',
    dashboard: { width: 1200, height: 800 },
    tiled: true,
    minRows: 3,
    zones: [...across(6, 1200, 60, 'KPI'), z('Main', 0, 60, 1200, 740)],
    expect: (fit, _g, check) => {
      check(fit.dropped.length === 0, `nothing dropped: 6 x 2 columns fit in 12 (dropped ${JSON.stringify(fit.dropped)})`);
      const kpis = fit.blocks.filter((b) => b.sheet.startsWith('KPI'));
      check(new Set(kpis.map((b) => b.row)).size === 1 && new Set(kpis.map((b) => b.rows)).size === 1, 'the KPI tiles share one row band');
    },
  },
  {
    name: 'stacked sidebar of 5 small sheets beside a main chart (1200x800, min 3 rows): every sheet kept',
    dashboard: { width: 1200, height: 800 },
    minRows: 3,
    zones: [...Array.from({ length: 5 }, (_, i) => z(`Side ${i + 1}`, 0, i * 80, 250, 80)), z('Main', 250, 0, 950, 800)],
    expect: (fit, _g, check) => {
      check(fit.dropped.length === 0, `nothing dropped: 5 x 3 rows fit in 24 (dropped ${JSON.stringify(fit.dropped)})`);
      const side = fit.blocks.filter((b) => b.sheet.startsWith('Side'));
      check(side.every((b) => b.col === 0) && new Set(side.map((b) => b.span)).size === 1, 'the sidebar sheets stay one column');
    },
  },
  {
    name: 'tall dashboard (800x1400) with 5 KPI tiles across: stretched to fit, nothing dropped',
    dashboard: { width: 800, height: 1400 },
    tiled: true,
    minRows: 3,
    zones: [
      ...across(5, 800, 120, 'KPI'),
      z('Chart A', 0, 120, 800, 500), z('Chart B', 0, 620, 400, 400), z('Chart C', 400, 620, 400, 400), z('Table', 0, 1020, 800, 380),
    ],
    expect: (fit, _g, check) => {
      check(fit.dropped.length === 0, `nothing dropped: the grid has room for 5 x 2 columns (dropped ${JSON.stringify(fit.dropped)})`);
      const right = (s: string) => fit.blocks.filter((b) => b.sheet.startsWith(s)).map((b) => b.col + b.span);
      const kr = Math.max(...right('KPI'));
      check(right('Chart A')[0] === kr && right('Table')[0] === kr, `the KPI row and the charts under it are as wide (right edges KPI ${kr}, Chart A ${right('Chart A')}, Table ${right('Table')})`);
    },
  },
  {
    name: '12 equal zones across: the ones left out are too small, not covered',
    dashboard: { width: 1200, height: 800 },
    tiled: true,
    zones: across(12, 1200, 800, 'Narrow'),
    expect: (fit, g, check) => {
      check(fit.blocks.length === Math.floor(g.cols / g.minSpan), `as many kept as the grid holds (${fit.blocks.length})`);
      check(fit.dropped.every((d) => d.why === 'too-small'), `drops are 'too-small' (got ${JSON.stringify(fit.dropped)})`);
    },
  },
  {
    name: 'dashboard offset: zones not starting at 0,0 (blank/text zones removed above and left)',
    dashboard: { width: 1200, height: 800 },
    tiled: false,
    zones: [z('A', 200, 100, 500, 700), z('B', 700, 100, 500, 700)],
    expect: (fit, _g, check) => check(fit.dropped.length === 0, 'nothing dropped'),
  },
  // ---- regressions from the second review
  {
    name: 'tiled 2x2 whose zones overlap by 2 px: still a 2x2, nothing dropped',
    dashboard: { width: 1200, height: 800 },
    minRows: 3,
    zones: [z('NW', 0, 0, 602, 402), z('NE', 600, 0, 600, 402), z('SW', 0, 400, 602, 400), z('SE', 600, 400, 600, 400)],
    expect: (fit, _g, check) => {
      check(fit.dropped.length === 0, `nothing dropped (got ${JSON.stringify(fit.dropped)})`);
      const b = (s: string) => fit.blocks.find((q) => q.sheet === s)!;
      check(fit.blocks.length === 4 && b('NW').col + b('NW').span === b('NE').col && b('NW').row + b('NW').rows === b('SW').row, 'the overlapping edges are one grid line');
    },
  },
  {
    name: 'two zones side by side overlapping by 2 px',
    dashboard: { width: 1200, height: 800 },
    minRows: 3,
    zones: [z('L', 0, 0, 602, 800), z('R', 600, 0, 600, 800)],
    expect: (fit, _g, check) => check(fit.blocks.length === 2 && fit.dropped.length === 0, `both kept (got ${JSON.stringify(fit)})`),
  },
  {
    name: '3x3 grid of zones overlapping by 2 px each way',
    dashboard: { width: 1200, height: 800 },
    minRows: 3,
    zones: [0, 1, 2].flatMap((i) => [0, 1, 2].map((j) => z(`G${i}${j}`, j * 400, i * 266, 402, 268))),
    expect: (fit, _g, check) => check(fit.blocks.length === 9 && fit.dropped.length === 0, `all 9 kept (got ${fit.blocks.length}, dropped ${JSON.stringify(fit.dropped)})`),
  },
  {
    name: 'a 2 px padding gap between two columns is no empty grid column',
    dashboard: { width: 1250, height: 1422 },
    zones: [z('A', 0, 0, 988, 1422), z('B', 990, 0, 260, 1422)],
    expect: (fit, _g, check) => {
      const [a, b] = ['A', 'B'].map((s) => fit.blocks.find((q) => q.sheet === s)!);
      check(!!a && !!b && a.col + a.span === b.col, `A and B share a grid line (A ${a && a.col + a.span}, B ${b?.col})`);
    },
  },
  {
    name: '4 px padding gaps between three rows are no empty grid rows',
    dashboard: { width: 1200, height: 800 },
    minRows: 3,
    zones: [z('Top', 0, 0, 1200, 248), z('Mid', 0, 252, 1200, 296), z('Bot', 0, 552, 1200, 248)],
    expect: (fit, _g, check) => {
      const [t, m, b] = ['Top', 'Mid', 'Bot'].map((s) => fit.blocks.find((q) => q.sheet === s)!);
      check(!!t && !!m && !!b && t.row + t.rows === m.row && m.row + m.rows === b.row, `rows share their lines (${JSON.stringify(fit.blocks)})`);
    },
  },
  {
    name: 'floating zone half over a tiled one: kept on the free part of its spot',
    dashboard: { width: 1200, height: 800 },
    minRows: 3,
    zones: [z('T', 0, 0, 600, 800), z('F', 500, 100, 500, 300, true)],
    expect: (fit, _g, check) => {
      check(fit.dropped.length === 0, `nothing dropped (got ${JSON.stringify(fit.dropped)})`);
      const t = fit.blocks.find((q) => q.sheet === 'T');
      const f = fit.blocks.find((q) => q.sheet === 'F');
      check(!!t && !!f && f.col >= t.col + t.span, 'F right of T, where its spot is free');
    },
  },
  {
    name: 'floating zone reaching past the dashboard, over a full-size tiled zone: kept where there is room',
    dashboard: { width: 1200, height: 800 },
    minRows: 3,
    zones: [z('in', 0, 0, 1200, 800), z('partial', 1100, 600, 400, 400, true)],
    expect: (fit, _g, check) => check(fit.dropped.length === 0 && fit.blocks.length === 2, `both kept (got ${JSON.stringify(fit)})`),
  },
  {
    name: 'pinwheel (no cut separates the zones): every zone kept in its own spot',
    dashboard: { width: 1200, height: 800 },
    minRows: 3,
    zones: [z('PW-N', 0, 0, 800, 300), z('PW-E', 800, 0, 400, 500), z('PW-S', 400, 500, 800, 300), z('PW-W', 0, 300, 400, 500), z('PW-C', 400, 300, 400, 200)],
    expect: (fit, _g, check) => check(fit.blocks.length === 5 && fit.dropped.length === 0, `all 5 kept (got ${JSON.stringify(fit)})`),
  },
  {
    name: 'a zone taken out for room goes back into a free hole in its own spot (rand#21)',
    dashboard: { width: 2160, height: 906 },
    zones: [
      z('S21.1', 1463, 0, 697, 291), z('S21.2', 1188, 731, 972, 175), z('S21.3', 827, 559, 355, 347), z('S21.4', 1671, 506, 489, 219), z('S21.5', 0, 595, 569, 163),
      z('S21.6', 288, 354, 454, 199), z('S21.7', 575, 559, 246, 347), z('S21.8', 288, 168, 454, 180), z('S21.9', 1768, 297, 392, 203), z('S21.10', 1188, 0, 269, 291),
      z('S21.11', 0, 764, 569, 142), z('S21.12', 288, 0, 454, 162), z('S21.13', 1416, 297, 346, 203), z('S21.14', 862, 0, 320, 208), z('S21.15', 748, 0, 108, 553),
      z('S21.16', 1188, 297, 222, 203), z('S21.17', 0, 559, 569, 30), z('S21.18', 0, 0, 282, 98), z('S21.19', 0, 104, 282, 84), z('S21.20', 0, 194, 282, 359),
    ],
    expect: (fit, g, check) => {
      // on a landscape page the grid lines of S21.16's column have a free hole under S21.14 (portrait has fewer cells across)
      if (g.cellW > g.cellH * 2) check(placed(fit, 'S21.16'), `S21.16 kept (dropped ${JSON.stringify(fit.dropped)})`);
    },
  },
];

// ---- invariants ----------------------------------------------------------------------------------

const overlaps = (a: { col: number; span: number; row: number; rows: number }, b: typeof a) =>
  a.col < b.col + b.span && b.col < a.col + a.span && a.row < b.row + b.rows && b.row < a.row + a.rows;

const EPS = 1; // pixels: edges this close count as shared
const validZone = (zn: DashboardZone, d: { width: number; height: number }) =>
  zn.width > 0 && zn.height > 0 && zn.x < d.width && zn.y < d.height && zn.x + zn.width > 0 && zn.y + zn.height > 0;

let passed = 0;
let failed = 0;
const failures: string[] = [];
const warnings: string[] = [];

function run(c: Case, gridName: string, grid: Grid): void {
  if (c.minRows) grid = { ...grid, minRows: c.minRows };
  const label = `${c.name} [${gridName}]`;
  const local: string[] = [];
  const check = (ok: boolean, msg: string) => {
    if (ok) passed++;
    else {
      failed++;
      local.push(msg);
    }
  };

  const input = JSON.parse(JSON.stringify(c.zones)) as DashboardZone[];
  let fit: DashboardFit;
  try {
    fit = fitDashboard(input, { ...c.dashboard }, { ...grid });
  } catch (e) {
    failed++;
    failures.push(`${label}: threw ${(e as Error).stack ?? e}`);
    console.log(`FAIL  ${label}\n      threw ${(e as Error).message}`);
    return;
  }
  check(JSON.stringify(input) === JSON.stringify(c.zones), 'input zones not mutated');
  check(!!fit && Array.isArray(fit.blocks) && Array.isArray(fit.dropped) && typeof fit.portrait === 'boolean', 'result has blocks[], dropped[], portrait');
  if (!fit || !Array.isArray(fit.blocks) || !Array.isArray(fit.dropped)) {
    failures.push(`${label}: ${local.join('; ')}`);
    return;
  }

  // deterministic
  const again = fitDashboard(JSON.parse(JSON.stringify(c.zones)), { ...c.dashboard }, { ...grid });
  check(JSON.stringify(again) === JSON.stringify(fit), 'deterministic: same input gives the same output');

  const byId = new Map(c.zones.map((zn) => [zn.id, zn]));

  // cells: integers, inside, minimum size
  for (const b of fit.blocks) {
    const ints = [b.col, b.span, b.row, b.rows].every(Number.isInteger);
    check(ints, `${b.sheet}: integer cells (${JSON.stringify(b)})`);
    check(b.col >= 0 && b.row >= 0 && b.col + b.span <= grid.cols && b.row + b.rows <= grid.rows, `${b.sheet}: inside the grid (${JSON.stringify(b)})`);
    check(b.span >= grid.minSpan && b.rows >= grid.minRows, `${b.sheet}: at least ${grid.minSpan}x${grid.minRows} (got ${b.span}x${b.rows})`);
    const zn = byId.get(b.zoneId);
    check(!!zn && zn.sheet === b.sheet, `${b.sheet}: zoneId ${b.zoneId} is an input zone with that sheet`);
  }
  // no overlaps
  for (let i = 0; i < fit.blocks.length; i++)
    for (let j = i + 1; j < fit.blocks.length; j++)
      check(!overlaps(fit.blocks[i], fit.blocks[j]), `no overlap: ${fit.blocks[i].sheet} ${JSON.stringify(fit.blocks[i])} vs ${fit.blocks[j].sheet} ${JSON.stringify(fit.blocks[j])}`);
  // every zone exactly once
  const ids = fit.blocks.map((b) => b.zoneId);
  check(new Set(ids).size === ids.length, `each zone placed at most once (zoneIds ${ids.join(',')})`);
  check(fit.blocks.length + fit.dropped.length === c.zones.length, `every zone accounted for: ${fit.blocks.length} placed + ${fit.dropped.length} dropped = ${c.zones.length} zones`);
  const want = c.zones.map((zn) => zn.sheet).sort();
  const got = [...fit.blocks.map((b) => b.sheet), ...fit.dropped.map((d) => d.sheet)].sort();
  check(JSON.stringify(want) === JSON.stringify(got), `placed + dropped sheets = input sheets (got ${JSON.stringify(got)})`);
  for (const d of fit.dropped) check((['overlap', 'too-small', 'outside'] as Why[]).includes(d.why), `dropped '${d.sheet}' has a known reason (${d.why})`);
  // tiled zones that don't overlap in Tableau are never left out as 'overlap' (only floating ones are)
  const floatingSheets = new Set(c.zones.filter((zn) => zn.floating).map((zn) => zn.sheet));
  for (const d of fit.dropped) if (d.why === 'overlap') check(floatingSheets.has(d.sheet), `'${d.sheet}' is tiled but dropped as 'overlap'`);
  // invalid zones must be dropped as outside; valid ones never as outside
  for (const zn of c.zones) {
    if (!validZone(zn, c.dashboard)) check(!ids.includes(zn.id), `invalid/outside zone '${zn.sheet}' is not placed`);
  }
  const validSheets = new Set(c.zones.filter((zn) => validZone(zn, c.dashboard)).map((zn) => zn.sheet));
  for (const d of fit.dropped) if (d.why === 'outside') check(!validSheets.has(d.sheet), `'${d.sheet}' dropped as 'outside' although it is inside the dashboard`);
  // reading order
  for (let i = 1; i < fit.blocks.length; i++) {
    const a = fit.blocks[i - 1];
    const b = fit.blocks[i];
    check(a.row < b.row || (a.row === b.row && a.col <= b.col), `reading order: ${a.sheet} (row ${a.row}, col ${a.col}) before ${b.sheet} (row ${b.row}, col ${b.col})`);
  }
  // portrait flag
  check(fit.portrait === c.dashboard.height > c.dashboard.width, `portrait flag = ${c.dashboard.height > c.dashboard.width} (got ${fit.portrait})`);

  // relative order preserved: hard for neighbours (zones that share rows / columns in Tableau) and for every pair in
  // a clean case; for far-apart pairs after minimum-size adjustments, a warning only (growing a tiny zone may slide
  // it past a zone in another band without any overlap)
  const placedPairs = fit.blocks.map((b) => ({ b, zn: byId.get(b.zoneId)! })).filter((p) => p.zn);
  const orderIssues: Array<{ neighbours: boolean; msg: string }> = [];
  for (const p of placedPairs)
    for (const q of placedPairs) {
      if (p === q) continue;
      const vShare = Math.min(p.zn.y + p.zn.height, q.zn.y + q.zn.height) - Math.max(p.zn.y, q.zn.y) > EPS;
      const hShare = Math.min(p.zn.x + p.zn.width, q.zn.x + q.zn.width) - Math.max(p.zn.x, q.zn.x) > EPS;
      if (p.zn.x + p.zn.width <= q.zn.x + EPS && !(p.b.col + p.b.span <= q.b.col)) orderIssues.push({ neighbours: vShare, msg: `left/right kept: ${p.zn.sheet} is left of ${q.zn.sheet} in Tableau (cols ${p.b.col}+${p.b.span} vs ${q.b.col})` });
      if (p.zn.y + p.zn.height <= q.zn.y + EPS && !(p.b.row + p.b.rows <= q.b.row)) orderIssues.push({ neighbours: hShare, msg: `above/below kept: ${p.zn.sheet} is above ${q.zn.sheet} in Tableau (rows ${p.b.row}+${p.b.rows} vs ${q.b.row})` });
      else passed++;
    }

  // ---- clean-case checks (no minimum-size adjustment needed) ----
  const valid = c.zones.filter((zn) => validZone(zn, c.dashboard));
  const W = Math.max(c.dashboard.width, ...valid.map((zn) => zn.x + zn.width));
  const H = Math.max(c.dashboard.height, ...valid.map((zn) => zn.y + zn.height));
  const s = Math.min((grid.cols * grid.cellW) / W, (grid.rows * grid.cellH) / H);
  const gx = (px: number) => (px * s) / grid.cellW;
  const gy = (px: number) => (px * s) / grid.cellH;
  const clean = valid.length > 0 && valid.every((zn) => gx(zn.width) >= grid.minSpan + 1 && gy(zn.height) >= grid.minRows + 1) && fit.dropped.every((d) => d.why === 'outside');
  // a floating zone over another one is dropped, or kept on the free part of its spot: not where its zone scales to
  const meets = (p: DashboardZone, q: DashboardZone) => p.x < q.x + q.width && q.x < p.x + p.width && p.y < q.y + q.height && q.y < p.y + p.height;
  const floatingOverlap = c.zones.some((zn) => zn.floating && c.zones.some((o) => o !== zn && meets(zn, o)));
  for (const o of orderIssues) {
    if (o.neighbours || clean) check(false, o.msg);
    else warnings.push(`${label}: (far-apart pair, after minimum sizes) ${o.msg}`);
  }
  if (clean && !floatingOverlap) {
    for (const { b, zn } of placedPairs) {
      const e = { l: gx(zn.x), r: gx(zn.x + zn.width), t: gy(zn.y), btm: gy(zn.y + zn.height) };
      check(
        Math.abs(b.col - e.l) <= 1 && Math.abs(b.col + b.span - e.r) <= 1 && Math.abs(b.row - e.t) <= 1 && Math.abs(b.row + b.rows - e.btm) <= 1,
        `${zn.sheet}: block within one cell of its scaled zone (block cols ${b.col}..${b.col + b.span} rows ${b.row}..${b.row + b.rows}; scaled cols ${e.l.toFixed(2)}..${e.r.toFixed(2)} rows ${e.t.toFixed(2)}..${e.btm.toFixed(2)})`,
      );
    }
    for (const p of placedPairs)
      for (const q of placedPairs) {
        if (p === q) continue;
        const vOverlap = Math.min(p.zn.y + p.zn.height, q.zn.y + q.zn.height) - Math.max(p.zn.y, q.zn.y) > EPS;
        const hOverlap = Math.min(p.zn.x + p.zn.width, q.zn.x + q.zn.width) - Math.max(p.zn.x, q.zn.x) > EPS;
        if (vOverlap && Math.abs(p.zn.x + p.zn.width - q.zn.x) <= EPS) check(p.b.col + p.b.span === q.b.col, `no gap: ${p.zn.sheet} touches ${q.zn.sheet} on the right in Tableau (grid ${p.b.col + p.b.span} vs ${q.b.col})`);
        if (hOverlap && Math.abs(p.zn.y + p.zn.height - q.zn.y) <= EPS) check(p.b.row + p.b.rows === q.b.row, `no gap: ${p.zn.sheet} touches ${q.zn.sheet} below in Tableau (grid ${p.b.row + p.b.rows} vs ${q.b.row})`);
        if (p.zn.id < q.zn.id) {
          if (Math.abs(p.zn.x - q.zn.x) <= EPS) check(p.b.col === q.b.col, `aligned left edges snap together: ${p.zn.sheet}/${q.zn.sheet} (${p.b.col} vs ${q.b.col})`);
          if (Math.abs(p.zn.x + p.zn.width - (q.zn.x + q.zn.width)) <= EPS) check(p.b.col + p.b.span === q.b.col + q.b.span, `aligned right edges snap together: ${p.zn.sheet}/${q.zn.sheet}`);
          if (Math.abs(p.zn.y - q.zn.y) <= EPS) check(p.b.row === q.b.row, `aligned top edges snap together: ${p.zn.sheet}/${q.zn.sheet} (${p.b.row} vs ${q.b.row})`);
          if (Math.abs(p.zn.y + p.zn.height - (q.zn.y + q.zn.height)) <= EPS) check(p.b.row + p.b.rows === q.b.row + q.b.rows, `aligned bottom edges snap together: ${p.zn.sheet}/${q.zn.sheet}`);
        }
      }
    // proportions: bounding box of the placed blocks vs the zones' bounding box scaled to the grid
    if (fit.blocks.length) {
      const bl = Math.min(...fit.blocks.map((b) => b.col));
      const bt = Math.min(...fit.blocks.map((b) => b.row));
      const br = Math.max(...fit.blocks.map((b) => b.col + b.span));
      const bb = Math.max(...fit.blocks.map((b) => b.row + b.rows));
      const pz = placedPairs.map((p) => p.zn);
      const el = gx(Math.min(...pz.map((zn) => zn.x)));
      const et = gy(Math.min(...pz.map((zn) => zn.y)));
      const er = gx(Math.max(...pz.map((zn) => zn.x + zn.width)));
      const eb = gy(Math.max(...pz.map((zn) => zn.y + zn.height)));
      check(
        Math.abs(bl - el) <= 1 && Math.abs(bt - et) <= 1 && Math.abs(br - er) <= 1 && Math.abs(bb - eb) <= 1,
        `proportions/anchoring: blocks span cols ${bl}..${br} rows ${bt}..${bb}; dashboard scaled to the grid gives cols ${el.toFixed(2)}..${er.toFixed(2)} rows ${et.toFixed(2)}..${eb.toFixed(2)}`,
      );
      const expAspect = ((er - el) * grid.cellW) / ((eb - et) * grid.cellH);
      const gotAspect = ((br - bl) * grid.cellW) / ((bb - bt) * grid.cellH);
      const lo = ((er - el - 1) * grid.cellW) / ((eb - et + 1) * grid.cellH);
      const hi = ((er - el + 1) * grid.cellW) / ((eb - et - 1) * grid.cellH);
      check(gotAspect >= lo - 1e-9 && gotAspect <= hi + 1e-9, `aspect ${gotAspect.toFixed(3)} within one cell of the dashboard's ${expAspect.toFixed(3)} (allowed ${lo.toFixed(3)}..${hi.toFixed(3)})`);
      check(br >= grid.cols - 1 || bb >= grid.rows - 1, `fitted to the grid: fills (nearly) the width or the height (right ${br}/${grid.cols}, bottom ${bb}/${grid.rows})`);
    }
    // full coverage for a tiled dashboard
    if (c.tiled && fit.blocks.length) {
      const br = Math.max(...fit.blocks.map((b) => b.col + b.span));
      const bb = Math.max(...fit.blocks.map((b) => b.row + b.rows));
      const area = fit.blocks.reduce((a, b) => a + b.span * b.rows, 0);
      check(area === br * bb, `tiled: blocks cover their bounding box with no holes (area ${area} vs ${br}x${bb} = ${br * bb})`);
    }
  } else if (c.tiled && fit.dropped.length === 0 && fit.blocks.length) {
    // minimum sizes were applied: still no holes expected in a tiled layout (soft)
    const br = Math.max(...fit.blocks.map((b) => b.col + b.span));
    const bb = Math.max(...fit.blocks.map((b) => b.row + b.rows));
    const area = fit.blocks.reduce((a, b) => a + b.span * b.rows, 0);
    if (area !== br * bb) warnings.push(`${label}: tiled layout after minimum sizes has holes (area ${area} vs ${br * bb}) ${JSON.stringify(fit.blocks)}`);
  }

  // soft: zone order independence (tiled only)
  if (c.tiled && c.zones.length > 1) {
    const rev = fitDashboard(JSON.parse(JSON.stringify([...c.zones].reverse())), { ...c.dashboard }, { ...grid });
    if (JSON.stringify(rev.blocks) !== JSON.stringify(fit.blocks)) warnings.push(`${label}: blocks differ when the zones come in reverse order`);
  }

  // case expectations
  c.expect?.(fit, grid, check);

  const summary = fit.blocks.map((b) => `${b.sheet}@${b.col},${b.row} ${b.span}x${b.rows}`).join(' | ') + (fit.dropped.length ? `  dropped: ${fit.dropped.map((d) => `${d.sheet}(${d.why})`).join(', ')}` : '');
  if (local.length) {
    failures.push(`${label}\n      input: ${JSON.stringify({ dashboard: c.dashboard, zones: c.zones })}\n      got:   ${JSON.stringify(fit)}\n      - ${local.join('\n      - ')}`);
    console.log(`FAIL  ${label}${clean ? ' (clean)' : ''}\n      ${summary}\n      - ${local.join('\n      - ')}`);
  } else console.log(`ok    ${label}${clean ? ' (clean)' : ''}\n      ${summary}`);
}

for (const [gridName, grid] of GRIDS) {
  console.log(`\n== ${gridName}: cell ${grid.cellW.toFixed(2)} x ${grid.cellH.toFixed(2)} pt ==`);
  for (const c of CASES) run(c, gridName, grid);
}

// ---- fuzz: random tiled layouts (recursive splits, like Tableau's containers) plus random floating zones ----
// Seeded, so a failure is reproducible. All the invariants above apply (and the clean-case checks when a layout is clean).
function rng(seed: number): () => number {
  let s = seed >>> 0;
  return () => {
    s = (s + 0x6d2b79f5) >>> 0;
    let t = s;
    t = Math.imul(t ^ (t >>> 15), t | 1);
    t ^= t + Math.imul(t ^ (t >>> 7), t | 61);
    return ((t ^ (t >>> 14)) >>> 0) / 4294967296;
  };
}
const FUZZ = 150;
const fuzzCases: Case[] = [];
for (let n = 0; n < FUZZ; n++) {
  const r = rng(1000 + n);
  const dash = [{ width: 1200, height: 800 }, { width: 1000, height: 1600 }, { width: 1366, height: 768 }, { width: 800, height: 800 }][n % 4];
  const target = 1 + Math.floor(r() * 10);
  let rects = [{ x: 0, y: 0, width: dash.width, height: dash.height }];
  while (rects.length < target) {
    rects.sort((a, b) => b.width * b.height - a.width * a.height);
    const big = rects.shift()!;
    const f = 0.15 + r() * 0.7;
    if (big.width >= big.height ? r() < 0.8 : r() < 0.2) {
      const w = Math.round(big.width * f);
      rects.push({ ...big, width: w }, { ...big, x: big.x + w, width: big.width - w });
    } else {
      const h = Math.round(big.height * f);
      rects.push({ ...big, height: h }, { ...big, y: big.y + h, height: big.height - h });
    }
  }
  const zones = rects.map((q, i) => z(`T${n}.${i}`, q.x, q.y, q.width, q.height));
  const floats = r() < 0.4 ? 1 + Math.floor(r() * 2) : 0;
  for (let i = 0; i < floats; i++) {
    const w = 50 + Math.round(r() * 400);
    const h = 30 + Math.round(r() * 300);
    zones.push(z(`F${n}.${i}`, Math.round(r() * (dash.width - w)), Math.round(r() * (dash.height - h)), w, h, true));
  }
  fuzzCases.push({ name: `fuzz #${n} (${dash.width}x${dash.height}, ${rects.length} tiled, ${floats} floating)`, dashboard: dash, zones, tiled: floats === 0 });
}
const before = failed;
const log = console.log;
for (const [gridName, grid] of GRIDS) {
  console.log = () => {}; // quiet per-case lines; failures are collected below
  for (const c of fuzzCases) run(c, gridName, grid);
  console.log = log;
}
console.log(`\n== fuzz: ${FUZZ} random layouts x ${GRIDS.length} orientations: ${failed - before === 0 ? 'all invariants held' : `${failed - before} checks failed`} ==`);

// a grid without numbers (NaN everywhere) still gives whole cells
{
  const zs = [0, 1, 2, 3].flatMap((i) => [0, 1, 2, 3].map((j) => z(`N${i}${j}`, j * 300, i * 200, 300, 200)));
  const f = fitDashboard(zs, { width: 1200, height: 800 }, { cols: NaN, rows: NaN, cellW: NaN, cellH: NaN, minSpan: NaN, minRows: NaN });
  const ok = f.blocks.length > 0 && f.blocks.every((b) => [b.col, b.span, b.row, b.rows].every(Number.isInteger));
  if (ok) passed++;
  else {
    failed++;
    failures.push(`NaN grid: blocks without whole cells ${JSON.stringify(f.blocks.slice(0, 3))}`);
  }
  console.log(`${ok ? 'ok   ' : 'FAIL '} NaN grid: ${f.blocks.length} blocks, all in whole cells`);
}

console.log(`\n${passed} checks passed, ${failed} failed, over ${CASES.length} cases + ${FUZZ} fuzz layouts x ${GRIDS.length} page orientations.`);
if (warnings.length) console.log(`\nWarnings (soft checks):\n  ${warnings.join('\n  ')}`);
if (failures.length) {
  console.log(`\nFailures:\n${failures.map((f) => `  ${f}`).join('\n')}`);
  process.exit(1);
}
console.log('\nALL PASSED');
