import type JSZip from 'jszip';
import type { Treemap } from '../charts/treemap';
import type { SheetData } from '../tableau/sheets';
import { TREEMAP_CHART_COLORS, TREEMAP_CHART_STYLE } from './treemapStyle';

// Native Office TREEMAP charts (PowerPoint, Word and Excel 2016 and later). A treemap isn't a
// classic DrawingML chart (c:chart): Office keeps it in a "chartex" part (cx:chartSpace), which
// neither pptxgenjs nor docx can write. So the exporters first place Tableau's picture of the
// treemap with a marker in its alt text; this module then turns that picture into
//   <mc:AlternateContent>
//     <mc:Choice Requires="cx1"> a frame holding the chartex treemap (editable: Edit Data) </mc:Choice>
//     <mc:Fallback> the picture, unchanged </mc:Fallback>
//   </mc:AlternateContent>
// which is how Office itself writes these charts: an Office without treemaps shows the picture.
// In PowerPoint and Word the chart's numbers live in an embedded workbook (Edit Data opens it);
// in Excel they are cells on the chart's tab.

export const NS_CX = 'http://schemas.microsoft.com/office/drawing/2014/chartex';
const NS_CX1 = 'http://schemas.microsoft.com/office/drawing/2015/9/8/chartex';
const NS_MC = 'http://schemas.openxmlformats.org/markup-compatibility/2006';
const NS_A = 'http://schemas.openxmlformats.org/drawingml/2006/main';
const NS_R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
export const REL_CHARTEX = 'http://schemas.microsoft.com/office/2014/relationships/chartEx';
const REL_PACKAGE = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/package';
export const TYPE_CHARTEX = 'application/vnd.ms-office.chartex+xml';
const TYPE_XLSX = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';
const REL_STYLE = 'http://schemas.microsoft.com/office/2011/relationships/chartStyle';
const REL_COLORS = 'http://schemas.microsoft.com/office/2011/relationships/chartColorStyle';
const TYPE_STYLE = 'application/vnd.ms-office.chartstyle+xml';
const TYPE_COLORS = 'application/vnd.ms-office.chartcolorstyle+xml';
const EMPTY_RELS = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>';

/** The report's treemaps, numbered in sheet order (the numbers are the placeholder pictures' markers). */
export function treemapsOf(sheets: SheetData[]): Treemap[] {
  const out = sheets.flatMap((s) => (s.chart?.picture?.png && s.chart.picture.treemap ? [s.chart.picture.treemap] : []));
  out.forEach((t, k) => (t.key = k));
  return out;
}

/** The marker in a placeholder picture's alt text: which treemap it stands for. */
export const treemapMarker = (key: number) => `[pp-treemap-${key}]`;
const MARKER = /\s*\[pp-treemap-(\d+)\]/;

const esc = (s: string) => s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
const hex = (c: string) => c.replace('#', '').toUpperCase();
const colLetter = (n: number) => {
  let s = '';
  for (; n > 0; n = Math.floor((n - 1) / 26)) s = String.fromCharCode(65 + ((n - 1) % 26)) + s;
  return s;
};
const sheetRef = (tab: string) => `'${tab.replace(/'/g, "''")}'`;

/** Where the treemap's numbers are: the level columns (outermost first) then the measure, under a header row. */
export interface TreemapCells {
  tab: string;
  headerRow: number; // 1-based
  firstCol: number; // 1-based: the outermost level
}

const txPr = (size: number, color: string, bold = false) =>
  `<cx:txPr><a:bodyPr spcFirstLastPara="1" vertOverflow="ellipsis" horzOverflow="overflow" wrap="square" lIns="0" tIns="0" rIns="0" bIns="0" anchor="ctr" anchorCtr="1"/><a:lstStyle/><a:p><a:pPr algn="ctr"><a:defRPr sz="${size}" b="${bold ? 1 : 0}"><a:solidFill><a:srgbClr val="${color}"/></a:solidFill></a:defRPr></a:pPr><a:endParaRPr lang="en-US"/></a:p></cx:txPr>`;

/** The three ranges a treemap reads: categories (all levels), the series name, the sizes. */
export function treemapRanges(t: Treemap, cells: TreemapCells): { cat: string; tx: string; size: string } {
  const first = cells.headerRow + 1;
  const last = cells.headerRow + t.rows.length;
  const tab = sheetRef(cells.tab);
  const valueCol = colLetter(cells.firstCol + t.levels.length);
  return {
    cat: `${tab}!$${colLetter(cells.firstCol)}$${first}:$${colLetter(cells.firstCol + t.levels.length - 1)}$${last}`,
    tx: `${tab}!$${valueCol}$${cells.headerRow}`,
    size: `${tab}!$${valueCol}$${first}:$${valueCol}$${last}`,
  };
}

/**
 * The chartex part (cx:chartSpace) of a treemap. Element order follows the chartex schema's
 * sequences. Excel names its ranges (`names`: hidden workbook names "_xlchart.v1.N", as Excel
 * itself writes them, with no cached values); PowerPoint and Word give the ranges of the
 * embedded workbook and cache the values.
 */
export function chartExXml(t: Treemap, cells: TreemapCells, externalRid?: string, names?: { cat: string; tx: string; size: string }): string {
  const n = t.rows.length;
  const ranges = treemapRanges(t, cells);
  const refs = names ?? ranges;
  const cache = !names;
  // levels: the innermost (leaf) first, as Office writes them
  const lvls = t.levels
    .map((_, k) => `<cx:lvl ptCount="${n}">${t.rows.map((r, i) => `<cx:pt idx="${i}">${esc(r.path[k])}</cx:pt>`).join('')}</cx:lvl>`)
    .reverse()
    .join('');
  const values = `<cx:lvl ptCount="${n}" formatCode="${esc(t.numberFormat)}">${t.rows.map((r, i) => `<cx:pt idx="${i}">${r.value}</cx:pt>`).join('')}</cx:lvl>`;
  // Office numbers the points depth first over the whole tree, parents included: a parent,
  // then its children (rows are kept grouped by buildTreemap)
  const leafIdx: number[] = [];
  let node = 0;
  t.rows.forEach((r, i) => {
    const prev = t.rows[i - 1];
    const same = prev ? r.path.findIndex((p, k) => p !== prev.path[k]) : 0; // first level that differs
    node += (same < 0 ? r.path.length : r.path.length - same) - 1; // the new parent nodes before this leaf
    leafIdx.push(node++);
  });
  const points = t.rows.map((r, i) => (r.fill ? `<cx:dataPt idx="${leafIdx[i]}"><cx:spPr><a:solidFill><a:srgbClr val="${hex(r.fill)}"/></a:solidFill><a:ln w="12700"><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill></a:ln></cx:spPr></cx:dataPt>` : '')).join('');
  // white labels on dark rectangles, dark ones on light
  // Office's treemap style writes labels white whatever the series says: each label gets its colour
  const labelFor = t.rows.map((r, i) => `<cx:dataLabel idx="${leafIdx[i]}">${txPr(900, hex(r.ink ?? '#FFFFFF'))}<cx:visibility seriesName="0" categoryName="1" value="1"/></cx:dataLabel>`).join('');
  return (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' +
    `<cx:chartSpace xmlns:a="${NS_A}" xmlns:r="${NS_R}" xmlns:cx="${NS_CX}">` +
    '<cx:chartData>' +
    (externalRid ? `<cx:externalData r:id="${externalRid}" cx:autoUpdate="0"/>` : '') +
    '<cx:data id="0">' +
    `<cx:strDim type="cat"><cx:f>${esc(refs.cat)}</cx:f>${cache ? lvls : ''}</cx:strDim>` +
    `<cx:numDim type="size"><cx:f>${esc(refs.size)}</cx:f>${cache ? values : ''}</cx:numDim>` +
    '</cx:data></cx:chartData>' +
    '<cx:chart><cx:plotArea><cx:plotAreaRegion>' +
    `<cx:series layoutId="treemap" uniqueId="{7C3A9E21-5B4D-4F0A-9E61-0000000000${String((cells.firstCol % 90) + 10)}}">` +
    `<cx:tx><cx:txData><cx:f>${esc(refs.tx)}</cx:f><cx:v>${esc(t.measure)}</cx:v></cx:txData></cx:tx>` +
    points +
    `<cx:dataLabels pos="inEnd"><cx:numFmt formatCode="${esc(t.numberFormat)}" sourceLinked="0"/>${txPr(900, '1F2933')}<cx:visibility seriesName="0" categoryName="1" value="1"/>${labelFor}</cx:dataLabels>` +
    '<cx:dataId val="0"/>' +
    '<cx:layoutPr><cx:parentLabelLayout val="overlapping"/></cx:layoutPr>' +
    '</cx:series></cx:plotAreaRegion></cx:plotArea></cx:chart>' +
    '</cx:chartSpace>'
  );
}

/** The workbook behind a PowerPoint / Word treemap (Edit Data): levels and the measure on Sheet1. */
export async function treemapWorkbook(t: Treemap): Promise<Uint8Array> {
  const { default: ExcelJS } = await import('exceljs');
  const wb = new ExcelJS.Workbook();
  const ws = wb.addWorksheet('Sheet1');
  ws.addRow([...t.levels, t.measure]).font = { bold: true };
  for (const r of t.rows) ws.addRow([...r.path, r.value]);
  ws.getColumn(t.levels.length + 1).numFmt = t.numberFormat;
  t.levels.forEach((_, i) => (ws.getColumn(i + 1).width = 22));
  ws.getColumn(t.levels.length + 1).width = 14;
  return new Uint8Array(await wb.xlsx.writeBuffer());
}

const relsOf = (part: string) => part.replace(/([^/]+)$/, '_rels/$1.rels');
const nextRid = (rels: string) => `rId${Math.max(0, ...[...rels.matchAll(/Id="rId(\d+)"/g)].map((x) => Number(x[1]))) + 1}`;
const addRel = (rels: string, id: string, type: string, target: string) => rels.replace('</Relationships>', `<Relationship Id="${id}" Type="${type}" Target="${target}"/></Relationships>`);

/**
 * A treemap's chart style and colour parts, next to its chartex part (Office won't open a
 * chartex chart without them): the files, and the relationships and content types to add.
 */
export function treemapStyleParts(chartsDir: string, no: number): { files: Record<string, string>; rels: Array<[string, string]>; types: Array<[string, string]> } {
  const style = `ppTreemapStyle${no}.xml`;
  const colors = `ppTreemapColors${no}.xml`;
  return {
    files: { [`${chartsDir}/${style}`]: TREEMAP_CHART_STYLE, [`${chartsDir}/${colors}`]: TREEMAP_CHART_COLORS },
    rels: [
      [REL_STYLE, style],
      [REL_COLORS, colors],
    ],
    types: [
      [`/${chartsDir}/${style}`, TYPE_STYLE],
      [`/${chartsDir}/${colors}`, TYPE_COLORS],
    ],
  };
}

/** The chartex part, its style parts, its embedded workbook and their content types, in a PowerPoint or Word package. */
async function addChartExPart(zip: JSZip, root: 'ppt' | 'word', no: number, t: Treemap): Promise<string> {
  const part = `${root}/charts/chartEx${no}.xml`;
  const book = `${root}/embeddings/PixelPrint_Treemap${no}.xlsx`;
  zip.file(book, await treemapWorkbook(t));
  const style = treemapStyleParts(`${root}/charts`, no);
  for (const [name, xml] of Object.entries(style.files)) zip.file(name, xml);
  let rels = addRel(EMPTY_RELS, 'rId1', REL_PACKAGE, `../embeddings/PixelPrint_Treemap${no}.xlsx`);
  style.rels.forEach(([type, target], i) => (rels = addRel(rels, `rId${i + 2}`, type, target)));
  zip.file(relsOf(part), rels);
  zip.file(part, chartExXml(t, { tab: 'Sheet1', headerRow: 1, firstCol: 1 }, 'rId1'));
  let types = (await zip.file('[Content_Types].xml')!.async('string')) ?? '';
  if (!/<Default Extension="xlsx"/.test(types)) types = types.replace('</Types>', `<Default Extension="xlsx" ContentType="${TYPE_XLSX}"/></Types>`);
  for (const [name, type] of [[`/${part}`, TYPE_CHARTEX], ...style.types]) types = types.replace('</Types>', `<Override PartName="${name}" ContentType="${type}"/></Types>`);
  zip.file('[Content_Types].xml', types);
  return part;
}

/** The highest chartex part number already in the package. */
const chartExCount = (zip: JSZip) => Math.max(0, ...Object.keys(zip.files).map((n) => Number(/chartEx(\d+)\.xml$/.exec(n)?.[1] ?? 0)));

/** PowerPoint: each marked picture → an editable treemap, with the picture as the fallback. */
export async function placeTreemapsPptx(zip: JSZip, treemaps: Treemap[]): Promise<void> {
  if (treemaps.length === 0) return;
  let no = chartExCount(zip);
  for (const name of Object.keys(zip.files).filter((n) => /^ppt\/slides\/slide\d+\.xml$/.test(n))) {
    let xml = await zip.file(name)!.async('string');
    if (!MARKER.test(xml)) continue;
    let rels = (await zip.file(relsOf(name))?.async('string')) ?? EMPTY_RELS;
    const pics = [...xml.matchAll(/<p:pic>[\s\S]*?<\/p:pic>/g)].map((m) => m[0]).filter((p) => MARKER.test(p));
    for (const pic of pics) {
      const t = treemaps[Number(MARKER.exec(pic)![1])];
      if (!t) continue;
      const clean = pic.replace(MARKER, '');
      const off = /<a:off x="(\d+)" y="(\d+)"\/>/.exec(pic);
      const ext = /<a:ext cx="(\d+)" cy="(\d+)"\/>/.exec(pic);
      const id = Number(/<p:cNvPr id="(\d+)"/.exec(pic)?.[1] ?? 2);
      const descr = /descr="([^"]*)"/.exec(clean)?.[1] ?? '';
      if (!off || !ext) continue;
      const part = await addChartExPart(zip, 'ppt', ++no, t);
      const rid = nextRid(rels);
      rels = addRel(rels, rid, REL_CHARTEX, `../charts/${part.split('/').pop()}`);
      const frame =
        `<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="${id + 1000}" name="Treemap ${no}" descr="${descr}"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr>` +
        `<p:xfrm><a:off x="${off[1]}" y="${off[2]}"/><a:ext cx="${ext[1]}" cy="${ext[2]}"/></p:xfrm>` +
        `<a:graphic><a:graphicData uri="${NS_CX}"><cx:chart xmlns:cx="${NS_CX}" xmlns:r="${NS_R}" r:id="${rid}"/></a:graphicData></a:graphic></p:graphicFrame>`;
      xml = xml.replace(pic, `<mc:AlternateContent xmlns:mc="${NS_MC}"><mc:Choice xmlns:cx1="${NS_CX1}" Requires="cx1">${frame}</mc:Choice><mc:Fallback>${clean}</mc:Fallback></mc:AlternateContent>`);
    }
    zip.file(name, xml);
    zip.file(relsOf(name), rels);
  }
}

/** Word: each marked picture → an editable treemap, with the picture as the fallback. */
export async function placeTreemapsDocx(zip: JSZip, treemaps: Treemap[]): Promise<void> {
  if (treemaps.length === 0) return;
  const name = 'word/document.xml';
  let xml = await zip.file(name)!.async('string');
  let rels = (await zip.file(relsOf(name))?.async('string')) ?? EMPTY_RELS;
  let no = chartExCount(zip);
  const drawings = [...xml.matchAll(/<w:drawing>[\s\S]*?<\/w:drawing>/g)].map((m) => m[0]).filter((d) => MARKER.test(d));
  for (const drawing of drawings) {
    const t = treemaps[Number(MARKER.exec(drawing)![1])];
    if (!t) continue;
    const clean = drawing.replace(MARKER, '');
    const graphic = /<a:graphic\b[\s\S]*<\/a:graphic>/.exec(clean)?.[0];
    if (!graphic) continue;
    const part = await addChartExPart(zip, 'word', ++no, t);
    const rid = nextRid(rels);
    rels = addRel(rels, rid, REL_CHARTEX, `charts/${part.split('/').pop()}`);
    const chart = clean
      .replace(graphic, `<a:graphic xmlns:a="${NS_A}"><a:graphicData uri="${NS_CX}"><cx:chart xmlns:cx="${NS_CX}" xmlns:r="${NS_R}" r:id="${rid}"/></a:graphicData></a:graphic>`)
      .replace(/(<wp:docPr\b[^>]*\bid=")(\d+)"/, (_, a, d) => `${a}${Number(d) + 1000}"`)
      .replace(/<wp:cNvGraphicFramePr>[\s\S]*?<\/wp:cNvGraphicFramePr>|<wp:cNvGraphicFramePr\/>/, '<wp:cNvGraphicFramePr/>');
    xml = xml.replace(drawing, `<mc:AlternateContent xmlns:mc="${NS_MC}"><mc:Choice xmlns:cx1="${NS_CX1}" Requires="cx1">${chart}</mc:Choice><mc:Fallback>${clean}</mc:Fallback></mc:AlternateContent>`);
  }
  zip.file(name, xml);
  zip.file(relsOf(name), rels);
}

/** Excel: the anchor of a treemap on its tab, with a note as the fallback (Excel 2016 has treemaps). */
export function treemapAnchorXlsx(at: { row: number; col: number }, width: number, height: number, rid: string, no: number, title: string): string {
  const EMU = 9525;
  const anchorOpen = `<xdr:oneCellAnchor><xdr:from><xdr:col>${at.col}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>${at.row}</xdr:row><xdr:rowOff>${4 * EMU}</xdr:rowOff></xdr:from><xdr:ext cx="${width * EMU}" cy="${height * EMU}"/>`;
  const frame =
    `<xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="${2000 + no}" name="Treemap ${no}" descr="${esc(title)}"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr>` +
    '<xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm>' +
    `<a:graphic><a:graphicData uri="${NS_CX}"><cx:chart xmlns:cx="${NS_CX}" xmlns:r="${NS_R}" r:id="${rid}"/></a:graphicData></a:graphic></xdr:graphicFrame>`;
  const note =
    `<xdr:sp macro="" textlink=""><xdr:nvSpPr><xdr:cNvPr id="${3000 + no}" name="Treemap ${no} note"/><xdr:cNvSpPr><a:spLocks noTextEdit="1"/></xdr:cNvSpPr></xdr:nvSpPr>` +
    `<xdr:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${width * EMU}" cy="${height * EMU}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill><a:ln w="9525"><a:solidFill><a:srgbClr val="D9E2EC"/></a:solidFill></a:ln></xdr:spPr>` +
    '<xdr:txBody><a:bodyPr vertOverflow="clip" horzOverflow="clip" anchor="ctr"/><a:lstStyle/><a:p><a:pPr algn="ctr"/><a:r><a:rPr lang="en-US" sz="1100"/><a:t>This treemap needs Excel 2016 or later. Its numbers are under Chart data.</a:t></a:r></a:p></xdr:txBody></xdr:sp>';
  // as Excel writes it: the AlternateContent inside the anchor, around the frame
  return `${anchorOpen}<mc:AlternateContent xmlns:mc="${NS_MC}"><mc:Choice xmlns:cx1="${NS_CX1}" Requires="cx1">${frame}</mc:Choice><mc:Fallback>${note}</mc:Fallback></mc:AlternateContent><xdr:clientData/></xdr:oneCellAnchor>`;
}
