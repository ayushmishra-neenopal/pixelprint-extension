import type { PieData, ScatterData } from '../charts/shapes';

// "Tableau visual from the sheet" in Excel: a pie or a scatter plot as Excel's own chart (a
// DrawingML chart part, like src/export/xlsxChart.ts writes for bars and lines) over cells on the
// chart's tab, so changing a number changes the chart. Element order follows the CT_* sequences
// (Excel refuses a chart part with an element out of place, G20).

const NS_C = 'http://schemas.openxmlformats.org/drawingml/2006/chart';
const NS_A = 'http://schemas.openxmlformats.org/drawingml/2006/main';
const NS_R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const MUTED = '7B8794';
const INK = '1F2933';

const esc = (s: string) => s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
const hex = (c: string) => c.replace('#', '').toUpperCase();
const fill = (c: string) => `<a:solidFill><a:srgbClr val="${c}"/></a:solidFill>`;
const txPr = (size: number, color: string) => `<c:txPr><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr sz="${size}">${fill(color)}</a:defRPr></a:pPr><a:endParaRPr lang="en-US"/></a:p></c:txPr>`;
const col = (n: number) => {
  let s = '';
  for (; n > 0; n = Math.floor((n - 1) / 26)) s = String.fromCharCode(65 + ((n - 1) % 26)) + s;
  return s;
};
const ref = (tab: string, c: number, r1: number, r2 = r1) => `'${tab.replace(/'/g, "''")}'!$${col(c)}$${r1}${r2 !== r1 ? `:$${col(c)}$${r2}` : ''}`;
const strRef = (f: string, values: string[]) =>
  `<c:strRef><c:f>${esc(f)}</c:f><c:strCache><c:ptCount val="${values.length}"/>${values.map((v, i) => `<c:pt idx="${i}"><c:v>${esc(v)}</c:v></c:pt>`).join('')}</c:strCache></c:strRef>`;
const numRef = (f: string, values: number[], format: string) =>
  `<c:numRef><c:f>${esc(f)}</c:f><c:numCache><c:formatCode>${esc(format)}</c:formatCode><c:ptCount val="${values.length}"/>${values.map((v, i) => `<c:pt idx="${i}"><c:v>${v}</c:v></c:pt>`).join('')}</c:numCache></c:numRef>`;

const wrap = (plot: string, legend: string) =>
  `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<c:chartSpace xmlns:c="${NS_C}" xmlns:a="${NS_A}" xmlns:r="${NS_R}">` +
  '<c:date1904 val="0"/><c:lang val="en-US"/><c:roundedCorners val="0"/>' +
  `<c:chart><c:autoTitleDeleted val="1"/><c:plotArea><c:layout/>${plot}<c:spPr><a:noFill/><a:ln><a:noFill/></a:ln></c:spPr></c:plotArea>` +
  `${legend}<c:plotVisOnly val="1"/><c:dispBlanksAs val="gap"/></c:chart>` +
  `<c:spPr>${fill('FFFFFF')}<a:ln><a:noFill/></a:ln></c:spPr>${txPr(900, MUTED)}</c:chartSpace>`;
const legendXml = (pos: 'r' | 't') => `<c:legend><c:legendPos val="${pos}"/><c:overlay val="0"/>${txPr(900, INK)}</c:legend>`;

/** Where a pie's numbers are on the tab: labels in `labelCol`, values in `labelCol + 1`, under `headerRow`. */
export function pieXml(p: PieData, tab: string, headerRow: number, labelCol: number): string {
  const first = headerRow + 1;
  const last = headerRow + p.slices.length;
  const points = p.slices
    .map((s, i) => `<c:dPt><c:idx val="${i}"/><c:bubble3D val="0"/><c:spPr>${fill(hex(s.color))}<a:ln w="12700">${fill('FFFFFF')}</a:ln></c:spPr></c:dPt>`)
    .join('');
  const labels =
    `<c:dLbls><c:numFmt formatCode="0%" sourceLinked="0"/><c:spPr><a:noFill/><a:ln><a:noFill/></a:ln></c:spPr>${txPr(900, 'FFFFFF')}<c:dLblPos val="bestFit"/>` +
    '<c:showLegendKey val="0"/><c:showVal val="0"/><c:showCatName val="0"/><c:showSerName val="0"/><c:showPercent val="1"/><c:showBubbleSize val="0"/><c:showLeaderLines val="1"/></c:dLbls>';
  const ser =
    `<c:ser><c:idx val="0"/><c:order val="0"/><c:tx>${strRef(ref(tab, labelCol + 1, headerRow), [p.measure])}</c:tx>${points}${labels}` +
    `<c:cat>${strRef(ref(tab, labelCol, first, last), p.slices.map((s) => s.label))}</c:cat>` +
    `<c:val>${numRef(ref(tab, labelCol + 1, first, last), p.slices.map((s) => s.value), p.numberFormat)}</c:val></c:ser>`;
  return wrap(`<c:pieChart><c:varyColors val="1"/>${ser}<c:firstSliceAng val="0"/></c:pieChart>`, legendXml('r'));
}

/**
 * Where a scatter plot's numbers are on the tab: one row per point under `headerRow`, the groups
 * one after the other (`firstRows[g]` is group g's first row), x in `xCol`, y in `xCol + 1`.
 */
export function scatterXml(s: ScatterData, tab: string, headerRow: number, xCol: number, firstRows: number[], groupCol?: number): string {
  const series = s.groups
    .map((g, i) => {
      const r1 = firstRows[i];
      const r2 = r1 + g.points.length - 1;
      const color = hex(g.color);
      // the series' name: its colour value (in the group column), else the y measure's header
      const tx = groupCol ? strRef(ref(tab, groupCol, r1), [g.name]) : strRef(ref(tab, xCol + 1, headerRow), [g.name]);
      return (
        `<c:ser><c:idx val="${i}"/><c:order val="${i}"/><c:tx>${tx}</c:tx><c:spPr><a:ln w="19050"><a:noFill/></a:ln></c:spPr>` +
        `<c:marker><c:symbol val="circle"/><c:size val="7"/><c:spPr>${fill(color)}<a:ln w="9525">${fill('FFFFFF')}</a:ln></c:spPr></c:marker>` +
        `<c:xVal>${numRef(ref(tab, xCol, r1, r2), g.points.map((p) => p.x), s.xFormat)}</c:xVal>` +
        `<c:yVal>${numRef(ref(tab, xCol + 1, r1, r2), g.points.map((p) => p.y), s.yFormat)}</c:yVal><c:smooth val="0"/></c:ser>`
      );
    })
    .join('');
  const title = (text: string, rotate: boolean) =>
    `<c:title><c:tx><c:rich><a:bodyPr${rotate ? ' rot="-5400000" vert="horz"' : ''}/><a:lstStyle/><a:p><a:pPr><a:defRPr sz="900" b="0">${fill(MUTED)}</a:defRPr></a:pPr>` +
    `<a:r><a:rPr lang="en-US" sz="900" b="0">${fill(MUTED)}</a:rPr><a:t>${esc(text)}</a:t></a:r></a:p></c:rich></c:tx><c:overlay val="0"/></c:title>`;
  const axis = (id: number, cross: number, pos: 'b' | 'l', text: string, format: string, grid: boolean) =>
    `<c:valAx><c:axId val="${id}"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="${pos}"/>` +
    (grid ? `<c:majorGridlines><c:spPr><a:ln w="6350">${fill('E4E7EB')}</a:ln></c:spPr></c:majorGridlines>` : '') +
    title(text, pos === 'l') +
    `<c:numFmt formatCode="${esc(format)}" sourceLinked="0"/><c:majorTickMark val="none"/><c:minorTickMark val="none"/><c:tickLblPos val="${pos === 'b' ? 'low' : 'nextTo'}"/>` +
    `<c:spPr><a:ln w="6350">${fill('D9E2EC')}</a:ln></c:spPr>${txPr(900, MUTED)}<c:crossAx val="${cross}"/><c:crosses val="autoZero"/><c:crossBetween val="midCat"/></c:valAx>`;
  const plot = `<c:scatterChart><c:scatterStyle val="lineMarker"/><c:varyColors val="0"/>${series}<c:axId val="6001"/><c:axId val="6002"/></c:scatterChart>` + axis(6001, 6002, 'b', s.xTitle, s.xFormat, false) + axis(6002, 6001, 'l', s.yTitle, s.yFormat, true);
  return wrap(plot, s.groups.length > 1 ? legendXml('r') : '');
}
