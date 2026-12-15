import * as echarts from 'echarts/core';
import { BarChart, LineChart } from 'echarts/charts';
import { GridComponent, LegendComponent, TitleComponent } from 'echarts/components';
import { LabelLayout } from 'echarts/features';
import { SVGRenderer } from 'echarts/renderers';
import { axisNumber, dayLabel, labelText, panelScales, type ChartModel, type ChartSeries, type SheetChart } from './model';

// Phase 5c: a ChartModel drawn by Apache ECharts as an SVG string. Lazy-loaded (its own
// chunk, ~180 KB gzip) only when a sheet has a chart. Server-side rendering mode: no DOM
// and no canvas are touched, so the same code runs in the panel, the dialog and Node.
//
// pdfmake draws SVGs with svg-to-pdfkit, which has limits this file works around (doc 22):
//  - ECharts paints a white halo behind labels with paint-order="stroke"; svg-to-pdfkit
//    ignores paint-order and paints the halo OVER the text → textBorderColor 'transparent'
//    (textBorderWidth 0 doesn't help).
//  - bold text inside an SVG comes out regular in the browser build → all chart text is
//    regular; the chart title is drawn by the report outside the SVG.
//  - CSS is ignored → animation off (it would only add CSS keyframes).
//  - pdfmake passes it a font FILE NAME, which pdfkit's browser build can't open (it refuses
//    every font string, data URLs included, and pdfmake 0.3.13 accepts only strings): SVG text
//    uses the font drawn just before the SVG. The PDF puts a regular Roboto character there
//    (src/export/pdf.ts, G31), so 'Roboto' here is for browsers (preview, Proof) and measuring.
//
// 5c-5 small multiples: one image with a grid of panels (one ECharts grid each), all on the
// same scale (panelScales), the legend once on top, each panel's value as its title.

// LabelLayout: without it the trimmed-down build silently ignores labelLayout.hideOverlap and
// every value label is drawn, on top of each other (5c-1 Tableau test, monthly columns; G34)
echarts.use([BarChart, LineChart, GridComponent, LegendComponent, TitleComponent, LabelLayout, SVGRenderer]);

export interface ChartDrawOptions {
  width: number; // px (= pt in the PDF)
  fontSize: number; // axis labels; the legend is the same size
  fontFamily?: string;
  maxHeight?: number; // the whole image (legend included) shrinks to this, never below MIN_PLOT
  minPlot?: number; // a smaller floor than MIN_PLOT (placed blocks: the image must fit its block)
}

const MIN_PLOT = 110;
const MIN_PANEL_PLOT = 60;
/** Title, caption, the space above the image and the block's bottom margin (src/export/pdf.ts). */
export const CHART_BLOCK_EXTRA = 1.17 * 10 + 1 + 1.17 * 1 + 5 + 12;
const CAPTION_LINE = 1.17 * 8 + 2;

/** Roboto (the PDF's only font), then what a browser has instead. */
export const CHART_FONTS = "Roboto, 'Segoe UI', Arial, sans-serif";
const INK = '#1F2933';
const MUTED = '#52606D';
const RULE = '#CBD2D9';
const GRID = '#E4E7EB';

/** The chart as an SVG string, `width` wide and model.height (+ legend rows) high. */
export function chartSvg(m: ChartModel, o: ChartDrawOptions): { svg: string; width: number; height: number } {
  if (m.panels?.length) return panelSvg(m, o);
  const fs = o.fontSize;
  const font = o.fontFamily ?? CHART_FONTS;
  const legendH = legendHeight(m, o.width, fs);
  const plot = o.maxHeight ? Math.max(o.minPlot ?? MIN_PLOT, Math.min(m.height, o.maxHeight - legendH)) : m.height;
  const height = Math.round(plot + legendH);
  return render(option(m, o.width, legendH, fs, font), o.width, height);
}

function render(opt: Record<string, unknown>, width: number, height: number): { svg: string; width: number; height: number } {
  const chart = echarts.init(null as unknown as HTMLElement, null, { renderer: 'svg', ssr: true, width, height });
  try {
    chart.setOption(opt);
    return { svg: chart.renderToSVGString(), width, height };
  } finally {
    chart.dispose();
  }
}

/** PDF text sizes; the Proof uses the same so it shows what the PDF prints. */
export const PDF_CHART_FONT_SIZE = 7.5;

/**
 * The tallest a chart image may be on its sheet's first page (placement above / chart only),
 * so it shares the page with the heading and filters instead of moving to the next page.
 */
export function firstPageChartHeight(model: ChartModel, room: number): number {
  return room - CHART_BLOCK_EXTRA - (model.caption ? CAPTION_LINE : 0) - model.notes.length * CAPTION_LINE;
}

/**
 * Render every chart of these sheets for the PDF, at the page's usable width (points).
 * `room(sheet)` = height left on the sheet's first page (chartRoomOnFirstPage).
 */
export function renderSheetCharts(sheets: Array<{ sheet: string; chart?: SheetChart }>, width: number, room?: (sheet: string) => number): void {
  for (const s of sheets) {
    if (!s.chart?.model) continue;
    const first = s.chart.placement !== 'below' && room;
    const r = chartSvg(s.chart.model, { width, fontSize: PDF_CHART_FONT_SIZE, maxHeight: first ? firstPageChartHeight(s.chart.model, room(s.sheet)) : undefined });
    s.chart.svg = r.svg;
    s.chart.width = r.width;
    s.chart.height = r.height;
  }
}

/** Legend entries: one per split value when the chart is split (colour = value), else one per series. */
function legendNames(m: ChartModel): string[] {
  return [...new Set(m.series.map((s) => s.split ?? s.name))];
}

function legendHeight(m: ChartModel, width: number, fs: number): number {
  const names = legendNames(m);
  const rows = m.legend && names.length > 1 ? legendLines(names, width, fs) : 0;
  return rows ? rows * (fs + 7) + 4 : 0;
}

/** For an <img>: the panel's CSP allows data: images (not inline SVG scripts, which ECharts doesn't write anyway). */
export function svgDataUrl(svg: string): string {
  return `data:image/svg+xml;charset=utf-8,${encodeURIComponent(svg)}`;
}

type Text = { fontFamily: string; fontSize: number; color: string; fontWeight: string };
type Scale = { min: number; max: number; step: number };

/** The category or time axis. */
function categoryAxisOf(m: ChartModel, text: Text, gridIndex?: number): Record<string, unknown> {
  const many = m.categories.length;
  const time = m.xType === 'time';
  const withYear = time && new Date(m.categories[0] as number).getUTCFullYear() !== new Date(m.categories[many - 1] as number).getUTCFullYear();
  const hasColumns = (m.panels ? m.panels.flatMap((p) => p.series) : m.series).some((s) => s.kind === 'column');
  let pad = 0;
  if (time && hasColumns && many > 1) {
    // bars sit on their date: leave half a step at both ends so the first and last aren't cut
    const nums = m.categories as number[];
    pad = Math.min(...nums.slice(1).map((t, i) => t - nums[i])) * 0.6;
  }
  const grid = gridIndex === undefined ? {} : { gridIndex };
  return time
    ? {
        ...grid,
        type: 'time',
        min: (m.categories[0] as number) - pad,
        max: (m.categories[many - 1] as number) + pad,
        axisLabel: { ...text, hideOverlap: true, showMinLabel: pad === 0, showMaxLabel: pad === 0, formatter: (v: number) => dayLabel(v, withYear) },
        axisLine: { lineStyle: { color: RULE } },
        axisTick: { lineStyle: { color: RULE } },
        splitLine: { show: false },
      }
    : {
        ...grid,
        type: 'category',
        data: m.categoryLabels,
        inverse: m.horizontal, // horizontal bars: the first category at the top, as in the table
        axisLabel: { ...text, hideOverlap: true, interval: 'auto' },
        axisLine: { lineStyle: { color: RULE } },
        axisTick: { lineStyle: { color: RULE }, alignWithLabel: true },
      };
}

/** The value axes: one per model axis. Panels pass a shared scale and say which names to show. */
function valueAxesOf(m: ChartModel, text: Text, panel?: { gridIndex: number; scales?: Scale[]; names: boolean[] }): Array<Record<string, unknown>> {
  const twoAxes = m.axes.length > 1;
  return m.axes.map((a, i) => ({
    ...(panel ? { gridIndex: panel.gridIndex, ...(panel.scales ? { min: panel.scales[i].min, max: panel.scales[i].max, interval: panel.scales[i].step } : {}) } : {}),
    type: 'value',
    scale: false,
    name: panel && !panel.names[i] ? '' : a.title,
    nameLocation: 'middle',
    nameGap: 0, // ECharts 6 moves the name clear of the labels (nameMoveOverlap)
    nameTextStyle: { ...text, color: MUTED },
    axisLabel: { ...text, formatter: (v: number) => axisNumber(v, a.style, m.negatives), hideOverlap: true },
    axisLine: { show: false },
    axisTick: { show: false },
    // gridlines from the first axis only; two sets of lines that don't line up read as noise
    splitLine: { show: i === 0, lineStyle: { color: GRID } },
    // a fixed shared scale sets its own ticks; otherwise the right axis follows the left one's gridlines
    ...(twoAxes && !panel?.scales ? { alignTicks: i === 1 } : {}),
  }));
}

/** ECharts series for these model series; `axes` maps the category axis and each value axis to ECharts axis indexes. */
function seriesOf(m: ChartModel, list: ChartSeries[], fs: number, font: string, axes?: { category: number; values: number[] }): Array<Record<string, unknown>> {
  const many = m.categories.length;
  const time = m.xType === 'time';
  const columnSeries = list.filter((s) => s.kind === 'column').length;
  const areas = list.filter((x) => x.kind === 'area').length;
  return list.map((s) => {
    const valueKey = m.horizontal ? 'xAxisIndex' : 'yAxisIndex';
    const categoryKey = m.horizontal ? 'yAxisIndex' : 'xAxisIndex';
    const index = axes ? { [valueKey]: axes.values[s.axis], [categoryKey]: axes.category } : { [valueKey]: s.axis };
    const style = s.style; // labels in the measure's own format (the axis may have dropped a symbol)
    const data = time ? m.categories.map((c, i) => [c, s.values[i]]) : s.values;
    const label = m.labels
      ? {
          show: true,
          position: s.kind === 'column' ? (m.horizontal ? 'right' : 'top') : 'top',
          fontFamily: font,
          fontSize: Math.max(6, fs - 1),
          color: INK,
          textBorderColor: 'transparent', // pdfmake paints the halo over the text (see top)
          textBorderWidth: 0,
          formatter: (p: { value: number | [number, number] }) => {
            const v = Array.isArray(p.value) ? p.value[1] : p.value;
            return typeof v === 'number' ? labelText(v, style, m.negatives) : '';
          },
        }
      : { show: false };
    // split: every measure of one value shares its name, so the legend lists each value once
    const common = { name: s.split ?? s.name, ...index, color: s.color, data, label, labelLayout: { hideOverlap: true }, emphasis: { disabled: true } };
    if (s.kind === 'column') {
      // stacked: one stack per axis; the bar as wide as a single one
      if (m.stacked) return { ...common, type: 'bar', stack: `stack${s.axis}`, barMaxWidth: 32, itemStyle: { color: s.color }, label: m.labels ? { ...label, position: 'inside' } : label };
      return { ...common, type: 'bar', barMaxWidth: columnSeries > 1 ? 18 : 32, barGap: '15%', itemStyle: { color: s.color } };
    }
    const dots = many <= 40;
    return {
      ...common,
      type: 'line',
      showSymbol: dots,
      symbol: 'circle',
      symbolSize: 3.5,
      connectNulls: false,
      lineStyle: { width: 1.5, color: s.color },
      itemStyle: { color: s.color },
      ...(s.kind === 'area' ? { areaStyle: { color: s.color, opacity: areas > 1 ? 0.18 : 0.3 } } : {}),
    };
  });
}

function legendOf(m: ChartModel, width: number, legendH: number, text: Text): Record<string, unknown> {
  if (!legendH) return { show: false };
  const all = m.panels ? m.panels.flatMap((p) => p.series) : m.series;
  return {
    show: true,
    top: 0,
    left: 0,
    width,
    itemWidth: 12,
    itemHeight: 7,
    itemGap: 12,
    textStyle: { ...text, color: INK },
    data: legendNames(m).map((name) => ({ name, icon: (all.find((s) => (s.split ?? s.name) === name) ?? m.series.find((s) => (s.split ?? s.name) === name))?.kind === 'column' ? 'rect' : 'roundRect' })),
  };
}

function option(m: ChartModel, width: number, legendH: number, fs: number, font: string): Record<string, unknown> {
  const text: Text = { fontFamily: font, fontSize: fs, color: MUTED, fontWeight: 'normal' };
  const categoryAxis = categoryAxisOf(m, text);
  const valueAxes = valueAxesOf(m, text);
  return {
    animation: false,
    useUTC: true, // dates are UTC calendar days (toExcelDate), so ticks never shift a day
    textStyle: { fontFamily: font, fontSize: fs, color: INK, fontWeight: 'normal' },
    color: m.series.map((s) => s.color),
    legend: legendOf(m, width, legendH, text),
    grid: {
      left: 0,
      // value labels right of horizontal bars aren't counted by outerBounds: leave them room
      right: m.labels && m.horizontal ? fs * 0.56 * 8 : 0,
      top: legendH + fs * 0.8,
      bottom: 0,
      // ECharts 6: shrink the plot so axis labels and names stay inside the image
      outerBoundsMode: 'same',
      outerBoundsContain: 'all',
    },
    xAxis: m.horizontal ? valueAxes : categoryAxis,
    yAxis: m.horizontal ? categoryAxis : valueAxes,
    series: seriesOf(m, m.series, fs, font),
  };
}

/**
 * 5c-5 small multiples: panels in rows of 1–3 (by width), each with its own axes on the shared
 * scale (or its own), its value as a title; no value axis names (the caption says them). A first-page limit
 * (maxHeight) shrinks the panels, never below MIN_PANEL_PLOT.
 */
function panelSvg(m: ChartModel, o: ChartDrawOptions): { svg: string; width: number; height: number } {
  const fs = o.fontSize;
  const font = o.fontFamily ?? CHART_FONTS;
  const text: Text = { fontFamily: font, fontSize: fs, color: MUTED, fontWeight: 'normal' };
  const panels = m.panels!;
  const cols = Math.min(panels.length, o.width >= 640 ? 3 : o.width >= 380 ? 2 : 1);
  const rows = Math.ceil(panels.length / cols);
  const gapX = fs * 2;
  const gapY = fs * 1.2;
  const titleH = fs * 1.3 + 4;
  const legendH = legendHeight(m, o.width, fs);
  const top0 = legendH + (legendH ? fs * 0.4 : 0);
  const fit = o.maxHeight ? (o.maxHeight - top0) / rows - titleH - gapY : m.height;
  const plotH = Math.max(MIN_PANEL_PLOT, Math.min(m.height, fit));
  const panelW = (o.width - (cols - 1) * gapX) / cols;
  const height = Math.round(top0 + rows * (titleH + plotH + gapY));
  const scales = m.panelOwnScale ? undefined : panelScales(m);
  const nAxes = m.axes.length;

  const grids: unknown[] = [];
  const titles: unknown[] = [];
  const categoryAxes: unknown[] = [];
  const valueAxes: unknown[] = [];
  const series: unknown[] = [];
  panels.forEach((p, k) => {
    const row = Math.floor(k / cols);
    const col = k % cols;
    const left = col * (panelW + gapX);
    const top = top0 + row * (titleH + plotH + gapY) + titleH;
    grids.push({ left, top, width: panelW, height: plotH, outerBoundsMode: 'same', outerBoundsContain: 'all' });
    titles.push({ text: p.title, left, top: top - titleH, textStyle: { fontFamily: font, fontSize: fs + 1, color: INK, fontWeight: 'normal' } });
    categoryAxes.push(categoryAxisOf(m, text, k));
    // no axis names: a rotated name longer than the panel is tall would shrink it (the caption names the axes)
    valueAxes.push(...valueAxesOf(m, text, { gridIndex: k, scales, names: m.axes.map(() => false) }));
    series.push(...seriesOf(m, p.series, fs, font, { category: k, values: m.axes.map((_, i) => k * nAxes + i) }));
  });

  return render(
    {
      animation: false,
      useUTC: true,
      textStyle: { fontFamily: font, fontSize: fs, color: INK, fontWeight: 'normal' },
      legend: legendOf(m, o.width, legendH, text),
      title: titles,
      grid: grids,
      xAxis: m.horizontal ? valueAxes : categoryAxes,
      yAxis: m.horizontal ? categoryAxes : valueAxes,
      series,
    },
    o.width,
    height,
  );
}

/** How many lines ECharts' legend takes at this width (it wraps on its own; the plot must start below it). */
function legendLines(names: string[], width: number, fs: number): number {
  let lines = 1;
  let x = 0;
  for (const n of names) {
    const w = 12 + 5 + n.length * fs * 0.56 + 12;
    if (x > 0 && x + w > width) {
      lines++;
      x = 0;
    }
    x += w;
  }
  return lines;
}
