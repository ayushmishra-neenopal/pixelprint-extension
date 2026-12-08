import type { Worksheet } from '@tableau/extensions-api-types';
import { cleanColumnName } from '../report/columns';
import type { SheetSetting } from '../report/template';
import type { SheetData } from '../tableau/sheets';
import { buildChartModel, isDateType, type ChartBuildOptions, type SheetChart } from './model';
import { matchColumn, readSheetSpec, suggestFromSpec, type SheetSpec, type SpecField } from './suggest';
import { normaliseTableauSvg } from './svg';
import { buildCrossTable } from './crossTable';
import { buildTreemap } from './treemap';
import { buildPie, buildScatter } from './shapes';
import { captureSheet, imageSvg } from '../tableau/viewImage';
import { buildKpi, kpiSvg, kpiValueText } from './kpi';
import { buildMap } from './map';
import { unpivotMeasureNames } from './measureNames';

// "Tableau visual from the sheet": instead of a chart set up in PixelPrint, the export uses the
// sheet's own visual. Tableau's Extensions API can't hand over a sheet's rendered picture, but
// it does tell how the sheet is built (getVisualSpecificationAsync: Rows, Columns, each Marks
// card's mark type and encodings) and it can draw a chart with Tableau's own engine
// (createVizImageAsync). So, read when exporting:
//   - bars, lines, areas → rebuilt from the sheet's design (Suggest from the sheet, strict) as a
//     ChartModel: an EDITABLE chart in PowerPoint, Word and Excel, the same drawing in the PDF;
//   - any other visual (pie, scatter, map, heat map …) → Tableau draws it from the sheet's
//     design and data, and it goes in as a PICTURE (Office can't edit those chart types).
// Tableau redraws the visual from its design and data, so sheet formatting (custom colours,
// reference lines, annotations) may differ from the dashboard.

/** Picture size by the chart's height setting, px (≈ the PDF's proportions at 10 in wide). */
const PICTURE_SIZE = { S: { width: 960, height: 320 }, M: { width: 960, height: 420 }, L: { width: 960, height: 560 } } as const;
/** A map's picture: less wide than a chart's, so a map isn't mostly sea. */
const MAP_SIZE = { S: { width: 760, height: 380 }, M: { width: 800, height: 480 }, L: { width: 840, height: 600 } } as const;

/** Whether a sheet's chart is "Tableau visual from the sheet". */
export const fromTableauVisual = (setting: SheetSetting | undefined): boolean => setting?.chart?.source === 'tableau' && setting.chart.placement !== 'none';

/** The sheet's own visual: an editable chart when it's bars/lines/areas, else Tableau's picture of it. */
export async function buildTableauVisual(w: Worksheet, raw: SheetData, setting: SheetSetting, opts: ChartBuildOptions): Promise<SheetChart | undefined> {
  const chart = setting.chart;
  if (!chart || chart.placement === 'none') return undefined;
  const placement = chart.placement;
  const spec = await readSheetSpec(w);
  if (!spec) return { placement, problem: "Tableau didn't say how this sheet is built (it needs Tableau 2023.3 or later)" };
  const title = chart.title?.trim() || setting.title?.trim() || raw.sheet;

  // 0. a KPI card (one value on Text, nothing on Rows or Columns): a KPI tile
  const kpi = buildKpi(spec, raw);
  if (kpi) {
    const format = setting.columns.find((c) => c.name === kpi.field);
    const valueColor = chart.kpiColor === 'brand' ? opts.brandColor : chart.kpiColor;
    return { placement, picture: { title, ...kpiSvg({ ...kpi, value: kpiValueText(kpi, format) }, { change: chart.kpiChange, valueColor }), notes: [] } };
  }

  // 1. bars, lines, areas: the same chart, editable in Office (a Measure Names / Measure Values
  //    sheet: its measures as rows first, one bar each)
  const long = unpivotMeasureNames(spec, raw);
  const found = suggestFromSpec(long?.spec ?? spec, (long?.raw ?? raw).columns, long?.raw ?? raw, { strict: true });
  if (found) {
    const built = buildChartModel(long?.raw ?? raw, { ...found.chart, placement, height: chart.height, title: chart.title, legend: chart.legend, labels: chart.labels }, opts);
    if ('model' in built) return { placement, model: built.model, fromTableau: true };
  }

  // 1b. a map: Tableau's own image of it (the helper, Tableau Desktop), else PixelPrint's map.
  //     Not Tableau's redraw: it has no map, only the coordinates as a scatter plot
  const map = buildMap(spec, raw);
  if (map) {
    const shot = await captureSheet(raw.sheet);
    if (shot) return { placement, picture: { title, svg: imageSvg(shot), width: shot.width, height: shot.height, png: shot, captured: true, notes: ["Tableau's image of the sheet. A picture: Office can't edit maps."] } };
    const { mapSvg } = await import('./mapSvg');
    return { placement, picture: { title, ...mapSvg(map, MAP_SIZE[chart.height]), notes: map.notes } };
  }

  // 2. a text table or highlight table: an editable table
  const table = buildCrossTable(spec, raw, title);
  if (table) return { placement, table };

  // 3. a treemap, a pie or a scatter plot: Office draws its own, editable chart. Anything else:
  //    Tableau draws it, as a picture
  const treemap = buildTreemap(spec, raw);
  const pie = treemap ? undefined : buildPie(spec, raw);
  const scatter = treemap || pie ? undefined : buildScatter(spec, raw);
  const native = !!(treemap || pie || scatter);
  // the picture (the PDF's, the previews', Office's fallback), best first:
  //  a. Tableau's own image of the sheet, exactly as the dashboard shows it (PixelPrint's local
  //     helper + Tableau Desktop's External Client API; not on Tableau Cloud);
  //  b. Tableau redrawing the sheet from its design and data (createVizImageAsync; refuses some
  //     mark types: "Invalid mark type" for pies, density, maps …);
  //  c. PixelPrint's own drawing (pie, scatter plot, treemap).
  let picture: { svg: string; width: number; height: number; png?: { base64: string; data: Uint8Array; width: number; height: number }; captured?: boolean } | undefined;
  let failure: unknown;
  const shot = await captureSheet(raw.sheet);
  if (shot) picture = { svg: imageSvg(shot), width: shot.width, height: shot.height, png: shot, captured: true };
  if (!picture) {
    try {
      picture = normaliseTableauSvg(await drawWithTableau(spec, raw, PICTURE_SIZE[chart.height]));
    } catch (err) {
      failure = err;
    }
  }
  let drawnHere = false;
  if (!picture && native) {
    try {
      const { shapeSvg } = await import('./shapeSvg');
      picture = shapeSvg({ treemap, pie, scatter }, PICTURE_SIZE[chart.height]);
      drawnHere = true;
    } catch (err) {
      console.warn(`[PixelPrint] "${title}": ${err instanceof Error ? err.message : String(err)}`);
    }
  }
  if (!picture) {
    const why = failure instanceof Error ? failure.message : String(failure);
    // Tableau's redraw refuses some mark types; only its own image (the helper) can show them
    return /Invalid mark type/i.test(why)
      ? { placement, problem: "Office can't edit this kind of visual and Tableau can't redraw it. Its picture needs PixelPrint's helper running next to Tableau Desktop (npm run helper)" }
      : { placement, problem: `Tableau couldn't draw this sheet's visual: ${why}` };
  }

  const palette = (field: string) => `Colours by ${field} follow Tableau's default palette; a custom colour palette in the workbook isn't copied.`;
  const notes = treemap
    ? treemap.colorBy && treemap.rows.some((r) => r.fill)
      ? [palette(treemap.colorBy)]
      : []
    : pie
      ? [palette(pie.colorBy)]
      : scatter
        ? [...(scatter.colorBy ? [palette(scatter.colorBy)] : []), ...scatter.notes]
        : [picture.captured ? "Tableau's image of the sheet. A picture: this kind of chart can't be edited in Office." : "Drawn by Tableau from the sheet's design. A picture: this kind of chart can't be edited in Office."];
  if (drawnHere) console.info(`[PixelPrint] "${title}": Tableau couldn't draw it (${failure instanceof Error ? failure.message : String(failure)}); drawn by PixelPrint for the PDF and previews`);
  return { placement, picture: { title, ...picture, notes, ...(treemap ? { treemap } : {}), ...(pie ? { pie } : {}), ...(scatter ? { scatter } : {}) } };
}

/**
 * The sheet redrawn by Tableau (createVizImageAsync, spec version 2): its Rows and Columns, each
 * Marks card's mark type, and the colour / size / shape / label / angle fields, over the rows the
 * sheet sends. Tries the full design first, then a plainer one (some encodings may not be
 * accepted by every Tableau version).
 */
async function drawWithTableau(spec: SheetSpec, raw: SheetData, size: { width: number; height: number }): Promise<string> {
  const fields = new Map<string, { f: SpecField; col: number }>();
  const use = (f: SpecField): boolean => {
    if (/^(Measure Names|Measure Values)$/.test(f.name)) return false;
    if (fields.has(f.name)) return true;
    const c = matchColumn(raw.columns.map((x, i) => ({ ...x, i })), f);
    if (!c) return false;
    fields.set(f.name, { f, col: c.i });
    return true;
  };
  const shelf = (list: SpecField[]) =>
    list.filter(use).map((f) => ({ field: f.name, type: f.continuous ? tableau.VizImageEncodingType.Continuous : tableau.VizImageEncodingType.Discrete }));
  const rows = shelf(spec.rows);
  const columns = shelf(spec.columns);

  // the Marks cards: a dual-axis sheet's first card is "All" (no encodings of its own)
  let cards = spec.marks;
  if (cards.length > 1 && cards[0].encodings.length === 0) cards = cards.slice(1);
  const ENCODINGS = ['color', 'size', 'shape', 'text', 'label', 'angle'];
  const encodingsOf = (card: SheetSpec['marks'][number], full: boolean) => {
    const out: Record<string, unknown> = { mark: markType(card.type) };
    for (const e of card.encodings) {
      const kind = e.type.toLowerCase();
      if (!ENCODINGS.includes(kind) || (!full && kind !== 'color') || !use(e.field)) continue;
      out[kind === 'label' ? 'text' : kind] = {
        field: e.field.name,
        type: e.field.continuous ? tableau.VizImageEncodingType.Continuous : tableau.VizImageEncodingType.Discrete,
        ...(kind === 'color' && !e.field.continuous ? { palette: { name: 'tableau10_10_0' } } : {}),
      };
    }
    return out;
  };
  // every field the Marks cards use must be in the data too (colour, size, angle …), so register them first
  for (const card of cards) for (const e of card.encodings) if (ENCODINGS.includes(e.type.toLowerCase())) use(e.field);
  if (fields.size === 0) throw new Error('none of its fields are in the data it sends');

  const values = raw.rows.map((r) => {
    const o: Record<string, unknown> = {};
    for (const [name, { col }] of fields) {
      const cell = r[col];
      const v = cell?.value ?? null;
      o[name] = v instanceof Date ? v.toISOString().slice(0, 10) : isDateType(raw.columns[col].dataType) && v !== null ? String(v) : v;
    }
    return o;
  });
  // several Marks cards (a dual axis): Tableau wants exactly one per continuous field on the axis
  // shelf ("Field 'encodings' should be an array of encoding objects one for each of the
  // continuous fields on 'encodingaxis' shelf"). A measure that isn't in the data leaves the shelf
  // shorter than the cards: then the cards whose measure is there, else the first card for all.
  const continuous = tableau.VizImageEncodingType.Continuous;
  const axis: 'rows' | 'columns' = rows.some((r) => r.type === continuous) ? 'rows' : 'columns';
  const onAxis = (axis === 'rows' ? spec.rows : spec.columns).filter((f) => f.continuous && fields.has(f.name));
  const axisCards = cards.length > 1 ? cardsFor(onAxis, cards) : undefined;
  const vizSpec = (full: boolean) => ({
    version: 2,
    data: { values },
    vizlayout: { size: { ...size, setting: tableau.VizImageSizeSettingType.Fixed }, showcolorlegend: true, showrowsgridline: true },
    rows,
    columns,
    defaultencoding: encodingsOf(axisCards?.[0] ?? cards[0], full),
    ...(axisCards && axisCards.length > 1 ? { encodingaxis: axis, encodings: axisCards.map((c) => encodingsOf(c, full)) } : {}),
  });
  try {
    return await tableau.extensions.createVizImageAsync(vizSpec(true));
  } catch (first) {
    try {
      return await tableau.extensions.createVizImageAsync(vizSpec(false));
    } catch {
      throw first;
    }
  }
}

/**
 * The Marks card of each continuous field on the axis shelf, in shelf order. A card names its
 * measure only through one of its encodings (the same field or a copy of it); cards that name none
 * are handed out in order. Undefined when the cards and fields don't pair up one to one.
 */
function cardsFor(onAxis: SpecField[], cards: SheetSpec['marks']): SheetSpec['marks'] | undefined {
  if (onAxis.length < 2) return undefined;
  const core = (id: string) => id.replace(/^\[[^\]]*\]\./, '').replace(/:\d+\]$/, ']');
  if (cards.length === onAxis.length) return cards; // Tableau lists them in shelf order
  const free = [...cards];
  const out: SheetSpec['marks'] = [];
  for (const f of onAxis) {
    const named = free.find((k) => k.encodings.some((e) => core(e.field.id) === core(f.id)));
    const card = named ?? free[0];
    if (!card) return undefined;
    out.push(card);
    free.splice(free.indexOf(card), 1);
  }
  return out;
}

/** The sheet's mark type as createVizImageAsync's MarkType (automatic → bar, as a safe default). */
function markType(type: string): string {
  const t = type.toLowerCase();
  const all = Object.values(tableau.MarkType as unknown as Record<string, string>);
  return all.find((m) => m.toLowerCase() === t) ?? all.find((m) => m.toLowerCase() === t.replace(/[^a-z]/g, '')) ?? tableau.MarkType.Bar;
}

/** What the export will do with a sheet's visual, for the Configure dialog. */
export function describeTableauVisual(spec: SheetSpec | undefined, columns: Array<{ name: string; id?: string; dataType?: string }>, sample?: SheetData): string {
  if (!spec) return "Tableau didn't say how this sheet is built, so it can't be used (Tableau 2023.3 or later is needed).";
  if (sample && buildKpi(spec, sample)) return 'A KPI tile: the value large, the other fields on Text under it, as Tableau formats them. A picture in every format.';
  const long = sample ? unpivotMeasureNames(spec, sample) : undefined;
  const found = long ? suggestFromSpec(long.spec, long.raw.columns, long.raw, { strict: true }) : suggestFromSpec(spec, columns, sample, { strict: true });
  if (found) return `Editable chart in PowerPoint, Word and Excel, rebuilt from the sheet: ${found.why.join('; ')}.`;
  if (sample && buildMap(spec, sample)) return "A map: Tableau's image of it with PixelPrint's helper (Tableau Desktop), else drawn by PixelPrint from the sheet's locations over a plain map. A picture in every format.";
  if (sample) {
    const t = buildCrossTable(spec, sample, '');
    const pie = buildPie(spec, sample);
    if (pie) return `Editable pie chart in PowerPoint, Word and Excel, rebuilt from the sheet: ${pie.measure} by ${pie.colorBy} (${pie.slices.length} slices). The PDF has Tableau's picture.`;
    const sc = buildScatter(spec, sample);
    if (sc) return `Editable scatter chart in PowerPoint, Word and Excel, rebuilt from the sheet: ${sc.yTitle} against ${sc.xTitle}${sc.colorBy ? `, a series per ${sc.colorBy}` : ''}. The PDF has Tableau's picture.`;
    const tm = buildTreemap(spec, sample);
    if (tm) return `Editable Treemap chart in PowerPoint, Word and Excel (Office 2016 or later; older versions show Tableau's picture), rebuilt from the sheet: ${tm.levels.join(' › ')} sized by ${tm.measure}${tm.colorBy ? `, coloured by ${tm.colorBy}` : ''}. The PDF has Tableau's picture.`;
    if (t) return `Editable ${t.highlight ? 'highlight table (cells coloured by value)' : 'table'} in PowerPoint, Word and Excel, rebuilt from the sheet: ${t.rowFields.join(', ') || 'one row'} down the side${t.colField ? `, ${t.colField} across` : ''}.`;
  }
  const marks = [...new Set(spec.marks.filter((m) => m.encodings.length > 0 || spec.marks.length === 1).map((m) => m.type.toLowerCase()))];
  const what = marks.length ? marks.map((m) => cleanColumnName(m)).join(' + ') : 'this';
  return `A ${what} visual can't be an editable Office chart: Tableau draws it and it goes in as a picture.`;
}
