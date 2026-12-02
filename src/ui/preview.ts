// Live previews of a sheet: its rows as a table, and its chart (PixelPrint's or the Tableau
// visual) as a picture. Used by the export panel and by the report builder's blocks.

import type { SheetChart } from '../charts/model';
import { errorText, log } from '../log';
import { cleanColumnName } from '../report/columns';
import { cellStyle, rowStyle } from '../report/conditional';
import type { SheetData } from '../tableau/sheets';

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

