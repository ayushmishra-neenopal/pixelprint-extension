import { chartExXml, REL_CHARTEX, treemapAnchorXlsx, treemapRanges, treemapStyleParts, TYPE_CHARTEX } from './officeTreemap';
import type { Treemap } from '../charts/treemap';
import { axisMaxAbs, officeLabelFormat, officeNumberFormat, scaleTop, type ChartModel, type ChartSeries } from '../charts/model';

// Phase 5c-4: native Excel charts. ExcelJS (4.4) can't write charts, so the workbook is built as
// usual, with each chart's numbers in cells on its tab ("Chart data"), and the chart is then
// added to the file: a DrawingML chart part (xl/charts/chartN.xml) whose series point at those
// cells, a drawing that anchors it on the tab, and their relationships and content types.
// Excel reads the cells, so changing a number changes the chart. Research: doc 22 §5, prototype 4.
//
// Excel checks every chart part against the schema's element ORDER: an element out of place
// and Excel "finds a problem" with the file (G20). The order below follows the CT_* sequences.

/** Where the chart tab put the chart and its numbers (rows and columns 1-based, as in Excel). */
export interface ChartJob {
  sheetId: number; // ExcelJS writes the tab as xl/worksheets/sheet{id}.xml
  tab: string; // the tab's name, for the cell references
  model: ChartModel;
  labelled: boolean; // value labels drawn (on, and few enough points)
  at: { row: number; col: number; colOff?: number }; // the chart's top-left cell, 0-based (drawing anchors are); colOff in px
  title?: string; // 5c-5 small multiples: the panel's value, drawn as the chart's title
  legend?: boolean; // false: no legend (panels share one line of legend on the tab)
  scales?: Array<{ min: number; max: number; step: number }>; // 5c-5: the panels' shared value axis ranges
  width: number; // px
  height: number; // px
  /** "Borders around visuals": a light line with rounded corners round the chart */
  framed?: boolean;
  headerRow: number; // "Chart data": the series names
  firstRow: number;
  lastRow: number;
  xCol: number;
  xFormat?: string; // number format of the x cells when they're dates; absent = text
  seriesCols: number[]; // one per model series
  valueFormats: string[]; // the cells' number format, one per series
}

const EMU_PER_PX = 9525;
const NS_C = 'http://schemas.openxmlformats.org/drawingml/2006/chart';
const NS_A = 'http://schemas.openxmlformats.org/drawingml/2006/main';
const NS_R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const MUTED = '7B8794';
const INK = '1F2933';
// axis ids: primary category/value, secondary category/value
const AX = { cat: [5001, 5003], val: [5002, 5004] } as const;

const esc = (s: string) => s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
const hex = (color: string) => color.replace('#', '').toUpperCase();
const fill = (color: string, alpha?: number) => `<a:solidFill><a:srgbClr val="${color}">${alpha ? `<a:alpha val="${alpha}"/>` : ''}</a:srgbClr></a:solidFill>`;
const txPr = (size: number, color: string) =>
  `<c:txPr><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr sz="${size}">${fill(color)}</a:defRPr></a:pPr><a:endParaRPr lang="en-US"/></a:p></c:txPr>`;
const excelSerial = (utcMs: number) => (utcMs - Date.UTC(1899, 11, 30)) / 86_400_000;

/** Column number (1-based) → letters: 1 → A, 27 → AA. */
export function colLetter(n: number): string {
  let s = '';
  for (; n > 0; n = Math.floor((n - 1) / 26)) s = String.fromCharCode(65 + ((n - 1) % 26)) + s;
  return s;
}

/**
 * The chart part. Series are grouped by how they're drawn and by axis (a combo chart is one
 * chart group per type and axis), columns first so lines and areas sit on top. Dates per day
 * get a date axis (Excel spaces them by date); weeks and months are dates on a text axis (one
 * slot each); quarters, years and other categories are text. Horizontal bars run top to
 * bottom like the table: the category axis is reversed and the value axis sits at its end.
 */
export function chartXml(job: ChartJob): string {
  const m = job.model;
  const n = m.categories.length;
  const horizontal = m.horizontal;
  const time = m.xType === 'time';
  const dated = job.xFormat !== undefined;
  const areas = m.series.filter((s) => s.kind === 'area').length;
  const names = new Set(m.series.map((s) => s.name));
  const legend = job.legend !== false && m.legend && names.size > 1;
  const legendRight = names.size > 6;
  const twoAxes = m.series.some((s) => s.axis === 1);
  const maxAbs = (axis: number) => axisMaxAbs(m, axis);

  // ---- references to the tab's cells, with the values as Excel's cache ----
  const sheet = `'${job.tab.replace(/'/g, "''")}'`;
  const range = (col: number) => `${sheet}!$${colLetter(col)}$${job.firstRow}:$${colLetter(col)}$${job.lastRow}`;
  const pts = (values: Array<number | string | null>) => values.map((v, i) => (v === null ? '' : `<c:pt idx="${i}"><c:v>${esc(String(v))}</c:v></c:pt>`)).join('');
  const cat = dated
    ? `<c:cat><c:numRef><c:f>${esc(range(job.xCol))}</c:f><c:numCache><c:formatCode>${esc(job.xFormat!)}</c:formatCode><c:ptCount val="${n}"/>${pts(m.categories.map((t) => excelSerial(t as number)))}</c:numCache></c:numRef></c:cat>`
    : `<c:cat><c:strRef><c:f>${esc(range(job.xCol))}</c:f><c:strCache><c:ptCount val="${n}"/>${pts(m.categoryLabels)}</c:strCache></c:strRef></c:cat>`;

  // ---- column width: about as wide as the PDF's (≈ 0.45 in alone, 0.25 in side by side) ----
  // Office sizes columns by the gap between clusters (% of one column). On a date axis every
  // day is a slot, including the days without data.
  const slots = time && n > 1 ? Math.round(((m.categories[n - 1] as number) - (m.categories[0] as number)) / 86_400_000) + 1 : n;
  const plotIn = horizontal ? job.height / 96 - 0.6 - (legend && !legendRight ? 0.3 : 0) : job.width / 96 - 1.6 - (legend && legendRight ? 2.6 : 0);
  const gapWidth = (bars: number) => {
    const slot = plotIn / Math.max(1, slots);
    return Math.round(Math.min(500, Math.max(30, (slot / (bars > 1 ? 0.25 : 0.45) - bars) * 100)));
  };

  // ---- series ----
  const ser = (s: ChartSeries, i: number): string => {
    const col = job.seriesCols[i];
    const color = hex(s.color);
    const tx = `<c:tx><c:strRef><c:f>${esc(`${sheet}!$${colLetter(col)}$${job.headerRow}`)}</c:f><c:strCache><c:ptCount val="1"/><c:pt idx="0"><c:v>${esc(s.name)}</c:v></c:pt></c:strCache></c:strRef></c:tx>`;
    const look =
      s.kind === 'line'
        ? `<c:spPr><a:ln w="19050" cap="rnd">${fill(color)}<a:round/></a:ln></c:spPr>` +
          (n <= 40 ? `<c:marker><c:symbol val="circle"/><c:size val="4"/><c:spPr>${fill(color)}<a:ln w="9525">${fill(color)}</a:ln></c:spPr></c:marker>` : '<c:marker><c:symbol val="none"/></c:marker>')
        : s.kind === 'area'
          ? // see-through, so a split area chart doesn't hide the areas behind (as in Word, G38)
            `<c:spPr>${fill(color, areas > 1 ? 35000 : 50000)}<a:ln><a:noFill/></a:ln></c:spPr>`
          : `<c:spPr>${fill(color)}</c:spPr><c:invertIfNegative val="0"/>`;
    // Office allows a label position on columns and lines, NOT on areas (G36)
    const position = s.kind === 'column' ? (m.stacked ? '<c:dLblPos val="ctr"/>' : '<c:dLblPos val="outEnd"/>') : s.kind === 'line' ? '<c:dLblPos val="t"/>' : '';
    const labels = job.labelled
      ? `<c:dLbls><c:numFmt formatCode="${esc(officeLabelFormat(s.style, s.values, m.negatives))}" sourceLinked="0"/><c:spPr><a:noFill/><a:ln><a:noFill/></a:ln></c:spPr>${txPr(800, INK)}${position}` +
        '<c:showLegendKey val="0"/><c:showVal val="1"/><c:showCatName val="0"/><c:showSerName val="0"/><c:showPercent val="0"/><c:showBubbleSize val="0"/></c:dLbls>'
      : '';
    const val = `<c:val><c:numRef><c:f>${esc(range(col))}</c:f><c:numCache><c:formatCode>${esc(job.valueFormats[i])}</c:formatCode><c:ptCount val="${n}"/>${pts(s.values)}</c:numCache></c:numRef></c:val>`;
    return `<c:ser><c:idx val="${i}"/><c:order val="${i}"/>${tx}${look}${labels}${cat}${val}${s.kind === 'line' ? '<c:smooth val="0"/>' : ''}</c:ser>`;
  };

  // ---- chart groups: one per (kind, axis), columns first ----
  const groups: Array<{ kind: ChartSeries['kind']; axis: 0 | 1; series: Array<{ s: ChartSeries; i: number }> }> = [];
  m.series.forEach((s, i) => {
    const g = groups.find((x) => x.kind === s.kind && x.axis === s.axis);
    if (g) g.series.push({ s, i });
    else groups.push({ kind: s.kind, axis: s.axis, series: [{ s, i }] });
  });
  groups.sort((a, b) => Number(b.kind === 'column') - Number(a.kind === 'column'));
  const plot = groups
    .map((g) => {
      const body = g.series.map(({ s, i }) => ser(s, i)).join('');
      const ids = `<c:axId val="${AX.cat[g.axis]}"/><c:axId val="${AX.val[g.axis]}"/>`;
      if (g.kind === 'column') {
        return `<c:barChart><c:barDir val="${horizontal ? 'bar' : 'col'}"/><c:grouping val="${m.stacked ? 'stacked' : 'clustered'}"/><c:varyColors val="0"/>${body}<c:gapWidth val="${gapWidth(m.stacked ? 1 : g.series.length)}"/>${m.stacked ? '<c:overlap val="100"/>' : ''}${ids}</c:barChart>`;
      }
      if (g.kind === 'line') return `<c:lineChart><c:grouping val="standard"/><c:varyColors val="0"/>${body}<c:marker val="1"/>${ids}</c:lineChart>`;
      return `<c:areaChart><c:grouping val="standard"/><c:varyColors val="0"/>${body}${ids}</c:areaChart>`;
    })
    .join('');

  // ---- axes ----
  const firstYear = time || dated ? new Date(m.categories[0] as number).getUTCFullYear() : 0;
  const withYear = (time || dated) && new Date(m.categories[n - 1] as number).getUTCFullYear() !== firstYear;
  const catFormat = dated ? (m.grain === 'month' ? 'mmm yyyy' : withYear ? 'dd-mmm-yy' : 'dd-mmm') : 'General';
  // horizontal bars: as many labels as fit down the plot (a 9 pt label needs ~12 pt), so they don't pile up
  const labelSkip = horizontal && !time ? Math.ceil(n / Math.max(2, Math.floor((plotIn * 72) / 12))) : 1;
  const catAxis = (a: 0 | 1): string => {
    const common =
      `<c:axId val="${AX.cat[a]}"/><c:scaling><c:orientation val="${horizontal ? 'maxMin' : 'minMax'}"/></c:scaling><c:delete val="${a}"/><c:axPos val="${horizontal ? 'l' : 'b'}"/>` +
      `<c:numFmt formatCode="${catFormat}" sourceLinked="${dated ? 0 : 1}"/><c:majorTickMark val="none"/><c:minorTickMark val="none"/><c:tickLblPos val="low"/>` +
      `<c:spPr><a:ln w="9525">${fill('CBD2D9')}</a:ln></c:spPr>${txPr(900, MUTED)}<c:crossAx val="${AX.val[a]}"/><c:crosses val="autoZero"/>`;
    // auto 0 = the axis type is chosen, not guessed from the data (a text axis stays text)
    return time
      ? `<c:dateAx>${common}<c:auto val="0"/><c:lblOffset val="100"/><c:baseTimeUnit val="days"/></c:dateAx>`
      : `<c:catAx>${common}<c:auto val="0"/><c:lblAlgn val="ctr"/><c:lblOffset val="100"/>${labelSkip > 1 ? `<c:tickLblSkip val="${labelSkip}"/>` : ''}<c:noMultiLvlLbl val="0"/></c:catAx>`;
  };
  const title = (text: string, rotate: boolean) =>
    `<c:title><c:tx><c:rich><a:bodyPr${rotate ? ' rot="-5400000" vert="horz"' : ''}/><a:lstStyle/><a:p><a:pPr><a:defRPr sz="900" b="0">${fill(MUTED)}</a:defRPr></a:pPr>` +
    `<a:r><a:rPr lang="en-US" sz="900" b="0">${fill(MUTED)}</a:rPr><a:t>${esc(text)}</a:t></a:r></a:p></c:rich></c:tx><c:overlay val="0"/></c:title>`;
  const valAxis = (a: 0 | 1): string => {
    const axis = m.axes[a] ?? m.axes[0];
    // the right axis (and a horizontal chart's value axis) sits at the far end of the categories
    const crosses = a === 1 || horizontal ? 'max' : 'autoZero';
    // CT_Scaling: orientation, max, min; the step (majorUnit) comes after crossBetween
    const sc = job.scales?.[a];
    const range = sc ? `<c:max val="${sc.max}"/><c:min val="${sc.min}"/>` : '';
    return (
      `<c:valAx><c:axId val="${AX.val[a]}"/><c:scaling><c:orientation val="minMax"/>${range}</c:scaling><c:delete val="0"/><c:axPos val="${horizontal ? 'b' : a === 1 ? 'r' : 'l'}"/>` +
      (a === 0 ? `<c:majorGridlines><c:spPr><a:ln w="6350">${fill('E4E7EB')}</a:ln></c:spPr></c:majorGridlines>` : '') +
      // panels: no axis titles (the caption names the axes)
      (axis.title && !job.title ? title(axis.title, !horizontal) : '') +
      `<c:numFmt formatCode="${esc(officeNumberFormat(axis.style, sc ? scaleTop(sc) : maxAbs(a), m.negatives))}" sourceLinked="0"/><c:majorTickMark val="none"/><c:minorTickMark val="none"/><c:tickLblPos val="nextTo"/>` +
      `<c:spPr><a:ln><a:noFill/></a:ln></c:spPr>${txPr(900, MUTED)}<c:crossAx val="${AX.cat[a]}"/><c:crosses val="${crosses}"/><c:crossBetween val="between"/>${sc ? `<c:majorUnit val="${sc.step}"/>` : ''}</c:valAx>`
    );
  };
  const axes = catAxis(0) + valAxis(0) + (twoAxes ? catAxis(1) + valAxis(1) : '');
  const legendXml = legend ? `<c:legend><c:legendPos val="${legendRight ? 'r' : 't'}"/><c:overlay val="0"/>${txPr(900, INK)}</c:legend>` : '';

  return (
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<c:chartSpace xmlns:c="${NS_C}" xmlns:a="${NS_A}" xmlns:r="${NS_R}">` +
    `<c:date1904 val="0"/><c:lang val="en-US"/><c:roundedCorners val="${job.framed ? 1 : 0}"/>` +
    // CT_Chart: title, autoTitleDeleted, plotArea …
    `<c:chart>${job.title ? chartTitle(job.title) : ''}<c:autoTitleDeleted val="${job.title ? 0 : 1}"/><c:plotArea><c:layout/>${plot}${axes}<c:spPr><a:noFill/><a:ln><a:noFill/></a:ln></c:spPr></c:plotArea>` +
    `${legendXml}<c:plotVisOnly val="1"/><c:dispBlanksAs val="gap"/></c:chart>` +
    `<c:spPr>${fill('FFFFFF')}${job.framed ? `<a:ln w="9525">${fill('C3CCD6')}</a:ln>` : '<a:ln><a:noFill/></a:ln>'}</c:spPr>${txPr(900, MUTED)}</c:chartSpace>`
  );
}

/** A chart title (5c-5 panels: the panel's value), 10 pt, not bold. */
function chartTitle(text: string): string {
  return (
    `<c:title><c:tx><c:rich><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr sz="1000" b="0">${fill(INK)}</a:defRPr></a:pPr>` +
    `<a:r><a:rPr lang="en-US" sz="1000" b="0">${fill(INK)}</a:rPr><a:t>${esc(text)}</a:t></a:r></a:p></c:rich></c:tx><c:overlay val="0"/></c:title>`
  );
}

// ---------- adding the parts to the workbook file ----------

const REL_DRAWING = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing';
const REL_CHART = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart';
const TYPE_DRAWING = 'application/vnd.openxmlformats-officedocument.drawing+xml';
const TYPE_CHART = 'application/vnd.openxmlformats-officedocument.drawingml.chart+xml';
const EMPTY_RELS = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>';
const EMPTY_DRAWING = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="${NS_A}"></xdr:wsDr>`;

const relsOf = (part: string) => part.replace(/([^/]+)$/, '_rels/$1.rels');
const nextRid = (rels: string) => `rId${Math.max(0, ...[...rels.matchAll(/Id="rId(\d+)"/g)].map((x) => Number(x[1]))) + 1}`;
const addRel = (rels: string, id: string, type: string, target: string) => rels.replace('</Relationships>', `<Relationship Id="${id}" Type="${type}" Target="${target}"/></Relationships>`);

/** The chart's frame on the tab: anchored at one cell, sized in EMU (rows below it are blank). */
function anchor(job: ChartJob, rid: string, no: number): string {
  return (
    `<xdr:oneCellAnchor><xdr:from><xdr:col>${job.at.col}</xdr:col><xdr:colOff>${Math.round((job.at.colOff ?? 0) * EMU_PER_PX)}</xdr:colOff><xdr:row>${job.at.row}</xdr:row><xdr:rowOff>${4 * EMU_PER_PX}</xdr:rowOff></xdr:from>` +
    `<xdr:ext cx="${job.width * EMU_PER_PX}" cy="${job.height * EMU_PER_PX}"/>` +
    `<xdr:graphicFrame macro="" xmlns:a="${NS_A}"><xdr:nvGraphicFramePr><xdr:cNvPr id="${1000 + no}" name="Chart ${no}" descr="${esc(job.model.title)}"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr>` +
    '<xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm>' +
    `<a:graphic><a:graphicData uri="${NS_C}"><c:chart xmlns:c="${NS_C}" xmlns:r="${NS_R}" r:id="${rid}"/></a:graphicData></a:graphic></xdr:graphicFrame><xdr:clientData/></xdr:oneCellAnchor>`
  );
}

/** A treemap on a chart tab (Excel 2016+): a chartex part over the level and measure cells. */
export interface TreemapJob {
  sheetId: number;
  tab: string;
  treemap: Treemap;
  at: { row: number; col: number };
  width: number; // px
  height: number;
  headerRow: number; // "Chart data": the level and measure names (1-based)
  firstCol: number; // the outermost level's column (1-based)
}

/** A chart whose part is already written (a pie or a scatter plot, src/export/xlsxShapes.ts), anchored on a tab. */
export interface PlainChartJob {
  sheetId: number;
  tab: string;
  xml: string;
  title: string;
  at: { row: number; col: number };
  width: number; // px
  height: number;
}

/**
 * Add one native chart per job to the workbook ExcelJS wrote (and one treemap per treemap job).
 * A tab that already has a drawing (the logo) gets the chart in that drawing; otherwise a new
 * drawing is added and linked from the tab, at the place the worksheet schema wants it.
 */
export async function injectCharts(file: Uint8Array, jobs: ChartJob[], treemaps: TreemapJob[] = [], plain: PlainChartJob[] = []): Promise<Uint8Array<ArrayBuffer>> {
  const { default: JSZip } = await import('jszip');
  const zip = await JSZip.loadAsync(file);
  const read = async (part: string) => zip.file(part)?.async('string');
  let types = (await read('[Content_Types].xml')) ?? '';
  const override = (part: string, type: string) => (types = types.replace('</Types>', `<Override PartName="/${part}" ContentType="${type}"/></Types>`));

  /** The tab's drawing part, made and linked when the tab has none yet. */
  const drawingOf = async (sheetId: number, tab: string, no: number): Promise<string> => {
    const sheetPart = `xl/worksheets/sheet${sheetId}.xml`;
    const sheetXml = await read(sheetPart);
    if (!sheetXml) throw new Error(`The chart tab "${tab}" is missing from the workbook`);
    const sheetRels = (await read(relsOf(sheetPart))) ?? EMPTY_RELS;
    const existing = /<drawing r:id="([^"]+)"/.exec(sheetXml);
    if (existing) {
      const rel = [...sheetRels.matchAll(/<Relationship\b[^>]*>/g)].map((x) => x[0]).find((r) => r.includes(`Id="${existing[1]}"`));
      const target = rel ? /Target="([^"]+)"/.exec(rel)?.[1] : undefined;
      if (!target) throw new Error(`The drawing of tab "${tab}" is missing`);
      return 'xl/drawings/' + target.split('/').pop();
    }
    const drawingPart = `xl/drawings/chartdrawing${no}.xml`;
    zip.file(drawingPart, EMPTY_DRAWING);
    override(drawingPart, TYPE_DRAWING);
    const rid = nextRid(sheetRels);
    zip.file(relsOf(sheetPart), addRel(sheetRels, rid, REL_DRAWING, `../drawings/chartdrawing${no}.xml`));
    // CT_Worksheet: … headerFooter, rowBreaks, colBreaks, customProperties, cellWatches,
    // ignoredErrors, smartTags, drawing, legacyDrawing, legacyDrawingHF, drawingHF, picture,
    // oleObjects, controls, webPublishItems, tableParts, extLst
    const at = sheetXml.search(/<legacyDrawing|<drawingHF|<picture|<oleObjects|<controls|<webPublishItems|<tableParts|<extLst|<\/worksheet>/);
    zip.file(sheetPart, sheetXml.slice(0, at) + `<drawing r:id="${rid}"/>` + sheetXml.slice(at));
    return drawingPart;
  };
  const place = async (drawingPart: string, relType: string, target: string, anchorXml: (rid: string) => string) => {
    const drawingRels = (await read(relsOf(drawingPart))) ?? EMPTY_RELS;
    const rid = nextRid(drawingRels);
    zip.file(relsOf(drawingPart), addRel(drawingRels, rid, relType, target));
    const drawing = (await read(drawingPart)) ?? EMPTY_DRAWING;
    zip.file(drawingPart, drawing.replace('</xdr:wsDr>', anchorXml(rid) + '</xdr:wsDr>'));
  };

  for (const [k, job] of jobs.entries()) {
    const no = k + 1;
    const chartPart = `xl/charts/chart${no}.xml`;
    zip.file(chartPart, chartXml(job));
    override(chartPart, TYPE_CHART);
    await place(await drawingOf(job.sheetId, job.tab, no), REL_CHART, `../charts/chart${no}.xml`, (rid) => anchor(job, rid, no));
  }
  for (const [k, job] of plain.entries()) {
    const no = jobs.length + k + 1;
    const chartPart = `xl/charts/chart${no}.xml`;
    zip.file(chartPart, job.xml);
    override(chartPart, TYPE_CHART);
    await place(await drawingOf(job.sheetId, job.tab, no), REL_CHART, `../charts/chart${no}.xml`, (rid) =>
      anchor({ ...job, model: { title: job.title } } as unknown as ChartJob, rid, no),
    );
  }
  // a treemap's ranges are hidden workbook names (_xlchart.v1.N), as Excel writes them
  const definedNames: string[] = [];
  for (const [k, job] of treemaps.entries()) {
    const no = k + 1;
    const part = `xl/charts/chartEx${no}.xml`;
    const cells = { tab: job.tab, headerRow: job.headerRow, firstCol: job.firstCol };
    const r = treemapRanges(job.treemap, cells);
    const name = (ref: string) => {
      const id = `_xlchart.v1.${definedNames.length}`;
      definedNames.push(`<definedName name="${id}" hidden="1">${ref.replace(/&/g, '&amp;').replace(/'/g, '&apos;')}</definedName>`);
      return id;
    };
    const names = { cat: name(r.cat), tx: name(r.tx), size: name(r.size) };
    zip.file(part, chartExXml(job.treemap, cells, undefined, names));
    override(part, TYPE_CHARTEX);
    // its chart style and colour parts: Excel won't open a treemap without them
    const style = treemapStyleParts('xl/charts', no);
    for (const [name, xml] of Object.entries(style.files)) zip.file(name, xml);
    let partRels = EMPTY_RELS;
    style.rels.forEach(([type, target], i) => (partRels = addRel(partRels, `rId${i + 1}`, type, target)));
    zip.file(relsOf(part), partRels);
    style.types.forEach(([name, type]) => override(name.slice(1), type));
    const drawingPart = await drawingOf(job.sheetId, job.tab, jobs.length + plain.length + no);
    // the drawing must declare mc as ignorable-aware markup: Excel reads AlternateContent in a drawing
    await place(drawingPart, REL_CHARTEX, `../charts/chartEx${no}.xml`, (rid) => treemapAnchorXlsx(job.at, job.width, job.height, rid, no, job.treemap.measure));
  }
  if (definedNames.length > 0) {
    let book = (await read('xl/workbook.xml')) ?? '';
    // CT_Workbook: … sheets, functionGroups, externalReferences, definedNames, calcPr …
    if (book.includes('</definedNames>')) book = book.replace('</definedNames>', definedNames.join('') + '</definedNames>');
    else if (book.includes('<definedNames/>')) book = book.replace('<definedNames/>', `<definedNames>${definedNames.join('')}</definedNames>`);
    else {
      const at = book.search(/<calcPr|<oleSize|<customWorkbookViews|<pivotCaches|<smartTagPr|<smartTagTypes|<webPublishing|<fileRecoveryPr|<webPublishObjects|<extLst|<\/workbook>/);
      book = book.slice(0, at) + `<definedNames>${definedNames.join('')}</definedNames>` + book.slice(at);
    }
    zip.file('xl/workbook.xml', book);
  }
  zip.file('[Content_Types].xml', types);
  return new Uint8Array(await zip.generateAsync({ type: 'arraybuffer', compression: 'DEFLATE' }));
}
