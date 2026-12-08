// Live previews of a sheet: its rows as a table, and its chart (PixelPrint's or the Tableau
// visual) as a picture. Used by the export panel and by the report builder's blocks.

import type { SheetChart } from '../charts/model';
import { errorText, log } from '../log';
import { cleanColumnName } from '../report/columns';
import { cellStyle, rowStyle } from '../report/conditional';
import type { SheetData } from '../tableau/sheets';
import type { TableGrid } from '../export/placedTable';
import { themeOf } from '../report/theme';
import type { ReportThemeId } from '../report/theme';
import { brandTextColor, contrastText } from '../report/template';

/**
 * 5c: the sheet's chart in the panel, drawn at the panel's width with the same model as the
 * PDF. The chart library loads on first use.
 */
export function chartPreview(chart: SheetChart, size: { width?: number; maxHeight?: number; fontSize?: number } = {}): HTMLElement {
  const figure = document.createElement('figure');
  figure.className = 'preview-chart';
  if (!chart.model && chart.table) {
    // "Tableau visual from the sheet": a text / highlight table
    const t = chart.table;
    const caption = document.createElement('figcaption');
    caption.append(Object.assign(document.createElement('b'), { textContent: t.title }));
    figure.append(caption);
    void import('../charts/crossTable').then(({ crossTableElement }) => figure.append(crossTableElement(t), ...t.notes.map((n) => Object.assign(document.createElement('p'), { className: 'hint', textContent: n }))));
    return figure;
  }
  if (!chart.model && chart.picture) {
    // "Tableau visual from the sheet": Tableau's own drawing
    const p = chart.picture;
    const caption = document.createElement('figcaption');
    caption.append(Object.assign(document.createElement('b'), { textContent: p.title }));
    const src = p.captured && p.png ? `data:image/png;base64,${p.png.base64}` : `data:image/svg+xml;charset=utf-8,${encodeURIComponent(p.svg)}`;
    const img = Object.assign(document.createElement('img'), { alt: `Chart: ${p.title}`, src });
    img.style.maxWidth = '100%';
    figure.append(caption, img, ...p.notes.map((n) => Object.assign(document.createElement('p'), { className: 'hint', textContent: n })));
    return figure;
  }
  if (!chart.model) {
    figure.appendChild(Object.assign(document.createElement('p'), { className: 'hint warn', textContent: `Chart not drawn: ${chart.problem ?? 'it could not be built'}. The PDF prints the table instead.` }));
    return figure;
  }
  const m = chart.model;
  const caption = document.createElement('figcaption');
  caption.append(Object.assign(document.createElement('b'), { textContent: m.title }));
  if (m.caption) caption.append(Object.assign(document.createElement('small'), { textContent: m.caption }));
  const img = Object.assign(document.createElement('img'), { alt: `Chart: ${m.title}` });
  figure.append(caption, img, ...m.notes.map((n) => Object.assign(document.createElement('p'), { className: 'hint', textContent: n })));
  void import('../charts/render')
    .then(({ chartSvg, svgDataUrl }) => {
      // by now the figure is on the page and has a width
      const width = size.width ?? Math.max(280, Math.min(900, figure.clientWidth || 480));
      // panels (5c-5) keep their own height: the preview scrolls
      const { svg } = chartSvg(m, { width, fontSize: size.fontSize ?? 11, maxHeight: size.maxHeight ?? (m.panels ? undefined : Math.round(m.height * 1.1)) });
      img.src = svgDataUrl(svg);
    })
    .catch((err: unknown) => {
      log(`Chart preview failed: ${errorText(err)}`, 'error');
      img.replaceWith(Object.assign(document.createElement('p'), { className: 'hint warn', textContent: "The chart preview couldn't be drawn (Details has the log)." }));
    });
  return figure;
}

export function tablePreview(data: SheetData, negativeRed = false): HTMLElement {
  const wrap = document.createElement('div');
  wrap.className = 'table-wrap';
  const table = document.createElement('table');
  table.className = 'preview';
  const thead = table.createTHead().insertRow();
  for (const c of data.columns) {
    const th = document.createElement('th');
    th.textContent = c.label ?? cleanColumnName(c.name);
    th.title = `Tableau field: ${c.name} (${c.dataType})`;
    thead.appendChild(th);
  }
  const tbody = table.createTBody();
  for (const r of data.rows) {
    const tr = tbody.insertRow();
    const rs = rowStyle(data.columns, r); // 5b: same rules as the PDF/Excel
    r.forEach((cell, i) => {
      const td = tr.insertCell();
      td.textContent = cell.text;
      if (typeof cell.value === 'number') td.className = 'num';
      const s = cellStyle(data.columns[i], cell, rs, negativeRed);
      if (s?.color) td.style.color = s.color;
      if (s?.fill) td.style.background = s.fill;
      if (s?.bold) td.style.fontWeight = '600';
    });
  }
  wrap.appendChild(table);
  return wrap;
}


/** A colour lightened toward white (0 = as is, 1 = white). */
function tintCss(color: string, amount: number): string {
  const m = /^#?([0-9a-f]{2})([0-9a-f]{2})([0-9a-f]{2})$/i.exec(color);
  if (!m) return '#F5F7FA';
  return '#' + m.slice(1).map((x) => Math.round(parseInt(x, 16) + (255 - parseInt(x, 16)) * amount).toString(16).padStart(2, '0')).join('');
}

/**
 * A placed table's lines `from`..`to`, as the exports draw them: the column header (not for a
 * Form), group bands, rows, group and grand totals, or a Form's records, in the report's table style.
 */
export function gridPreview(grid: TableGrid, from: number, to: number, look: { brand: string; theme?: ReportThemeId }): HTMLElement {
  const theme = themeOf(look.theme);
  const ink = brandTextColor(look.brand);
  const wrap = document.createElement('div');
  wrap.className = 'table-wrap';
  const table = document.createElement('table');
  table.className = `preview pgrid${grid.form ? ' form' : ''}${theme.rowLines === 'none' || grid.form ? ' no-lines' : theme.rowLines === 'light' ? ' light-lines' : ''}`;
  const sum = grid.weights.reduce((a, b) => a + b, 0) || 1;
  const colgroup = document.createElement('colgroup');
  for (const w of grid.weights) {
    const c = document.createElement('col');
    c.style.width = `${(w / sum) * 100}%`;
    colgroup.appendChild(c);
  }
  table.appendChild(colgroup);
  if (grid.headers) {
    const tr = table.createTHead().insertRow();
    grid.headers.forEach((h, i) => {
      const th = document.createElement('th');
      th.textContent = h;
      if (grid.numeric[i]) th.className = 'num';
      if (theme.headerFill) {
        th.style.background = look.brand;
        th.style.color = contrastText(look.brand);
      } else {
        th.style.color = ink;
        th.style.borderBottom = `1px solid ${look.brand}`;
      }
      tr.appendChild(th);
    });
  }
  const tbody = table.createTBody();
  for (const l of grid.lines.slice(from, to)) {
    const tr = tbody.insertRow();
    if (l.kind === 'band' || l.kind === 'title') {
      const td = tr.insertCell();
      td.colSpan = grid.weights.length;
      td.textContent = l.text;
      tr.className = l.kind;
      td.style.color = l.kind === 'title' && l.style?.color ? l.style.color : ink;
      if (l.kind === 'title') td.style.background = l.style?.fill ?? tintCss(look.brand, 0.93);
      else if (theme.bandFill) td.style.background = tintCss(look.brand, 0.88);
      else td.style.borderBottom = `1px solid ${look.brand}`;
      continue;
    }
    tr.className = l.role === 'total' || l.role === 'grand' ? 'total' : l.stripe && theme.zebra ? 'stripe' : '';
    for (const c of l.cells) {
      const td = tr.insertCell();
      td.textContent = c.text;
      td.title = c.text;
      if (c.align === 'right') td.className = 'num';
      if (c.label) td.classList.add('label');
      if (c.style?.color) td.style.color = c.style.color;
      if (c.style?.fill) td.style.background = c.style.fill;
      if (c.style?.bold) td.style.fontWeight = '600';
      if (c.doubleUnderline) td.classList.add('dbl');
    }
  }
  wrap.appendChild(table);
  return wrap;
}
