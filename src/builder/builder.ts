// The report builder: the report's pages, empty at first. Visuals (the dashboard and its
// worksheets) are dragged in from the left, or added with "+ Add"; on the page they move and
// resize on a snap grid, never over each other; each shows as a table, PixelPrint's chart or the
// sheet's Tableau visual, drawn live. The inspector on the right edits the selected one.

import './builder.css';
import type { SheetChart } from '../charts/model';
import { GRID_COLS, GRID_ROWS, type LayoutBlock, type LayoutPage, type Orientation, type PageSize, type ReportLayout, type ShowAs } from '../app/store';
import type { SheetData } from '../tableau/sheets';
import { chartPreview, tablePreview } from '../ui/preview';
import { GAP_PT, HEAD_PT, rowsThatFit } from '../export/placed';
import { blockBox, defaultSize, emptyPage, emptyText, fits, keyOf, nearestFree, newId, pageGeometry, pagesOf, type Cell, type PageGeometry } from './model';
import { htmlToText, textToHtml } from './text';

/** What a block shows, read by the panel (cached there per filter state). */
export type BlockContent =
  | { kind: 'table'; data: SheetData }
  | { kind: 'chart'; chart: SheetChart }
  | { kind: 'image'; url: string }
  | { kind: 'error'; text: string };

/** What the builder needs from the panel (main.ts). */
export interface BuilderHost {
  dashboard: string;
  /** the dashboard's worksheets, in its order */
  sheets(): string[];
  /** a sheet's title in the report (Configure's title, else its name) */
  titleOf(sheet: string): string;
  reportName(): string;
  page(): { pageSize: PageSize; orientation: Orientation };
  setPage(pageSize: PageSize, orientation: Orientation): void;
  /** Tableau's picture of a visual for the palette ('dashboard' or the sheet's name) */
  thumbnail(key: string): Promise<string | undefined>;
  /** how a newly added sheet shows first (from its Configure settings) */
  defaultShow(sheet: string): ShowAs;
  content(block: LayoutBlock): Promise<BlockContent>;
  /** what the exports will make of the block (editable chart, picture …) */
  explain(block: LayoutBlock): Promise<string>;
  /** Configure, for the columns, rules and chart details of a sheet */
  openSettings(sheet: string): void;
  changed(layout: ReportLayout): void;
}

const ICON = {
  dashboard: '<svg viewBox="0 0 24 24" aria-hidden="true"><rect x="3.5" y="4" width="17" height="16" rx="2"/><path d="M3.5 9h17M11 9v11M14 12.5h3.5M14 16h3.5"/></svg>',
  table: '<svg viewBox="0 0 24 24" aria-hidden="true"><rect x="3.5" y="4.5" width="17" height="15" rx="1.5"/><path d="M3.5 9.5h17M3.5 14.5h17M9.5 9.5v10"/></svg>',
  chart: '<svg viewBox="0 0 24 24" aria-hidden="true"><rect x="3.5" y="12" width="4" height="8.5" rx="1"/><rect x="10" y="7.5" width="4" height="13" rx="1"/><rect x="16.5" y="3.5" width="4" height="17" rx="1"/></svg>',
  tableau: '<svg viewBox="0 0 24 24" aria-hidden="true"><path d="M12 3v6M9 6h6M12 15v6M9 18h6M5 9.5v5M2.5 12h5M19 9.5v5M16.5 12h5"/></svg>',
  plus: '<svg viewBox="0 0 24 24" aria-hidden="true"><path d="M12 5v14M5 12h14"/></svg>',
  trash: '<svg viewBox="0 0 24 24" aria-hidden="true"><path d="M4.5 6.5h15"/><path d="M9.5 6.5V4h5v2.5"/><path d="M6.5 6.5 7.5 20h9l1-13.5"/></svg>',
  grip: '<svg viewBox="0 0 24 24" aria-hidden="true"><circle cx="9" cy="6" r="1.3"/><circle cx="15" cy="6" r="1.3"/><circle cx="9" cy="12" r="1.3"/><circle cx="15" cy="12" r="1.3"/><circle cx="9" cy="18" r="1.3"/><circle cx="15" cy="18" r="1.3"/></svg>',
  text: '<svg viewBox="0 0 24 24" aria-hidden="true"><path d="M5 6V4.5h14V6"/><path d="M12 4.5v15"/><path d="M9 19.5h6"/></svg>',
  settings: '<svg viewBox="0 0 24 24" aria-hidden="true"><circle cx="12" cy="12" r="3"/><path d="M12 2.5v3M12 18.5v3M2.5 12h3M18.5 12h3M5.3 5.3l2.1 2.1M16.6 16.6l2.1 2.1M5.3 18.7l2.1-2.1M16.6 7.4l2.1-2.1"/></svg>',
};
const SHOW_LABEL: Record<ShowAs, string> = { table: 'Table', chart: 'Chart', tableau: 'Tableau visual' };
const esc = (s: string) => s.replace(/[&<>"]/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' })[c]!);

export interface Builder {
  /** the panel read the dashboard again (filters changed): draw every block again */
  refreshData(): void;
  /** the page size or orientation changed */
  relayout(): void;
  layout(): ReportLayout;
}

export function mountBuilder(root: HTMLElement, host: BuilderHost, initial: ReportLayout): Builder {
  let layout: ReportLayout = structuredClone(initial);
  let selected: string | undefined;
  let geo: PageGeometry = pageGeometry(host.page().pageSize, host.page().orientation);
  let scale = 1; // CSS px per point
  const thumbs = new Map<string, string | null>();
  const contents = new Map<string, Promise<BlockContent>>(); // key|show → data (cleared on refresh)

  root.innerHTML = `
    <div class="bd">
      <aside class="bd-palette" aria-label="Visuals">
        <div class="bd-side-head"><h2>Visuals</h2><p>Drag onto a page, or click <b>+ Add</b>.</p></div>
        <div class="bd-cards"></div>
      </aside>
      <div class="bd-stage" tabindex="-1">
        <div class="bd-zoombar"><label>Zoom <select data-zoom>
          <option value="page">Fit page</option><option value="width">Fit width</option>
          <option value="0.5">50%</option><option value="0.75">75%</option><option value="1">100%</option><option value="1.25">125%</option>
        </select></label></div>
        <div class="bd-pages"></div>
        <button type="button" class="bd-add-page">${ICON.plus} Add page</button>
      </div>
      <aside class="bd-inspector" aria-label="Selected visual"></aside>
    </div>`;
  const cardsEl = root.querySelector<HTMLElement>('.bd-cards')!;
  const stage = root.querySelector<HTMLElement>('.bd-stage')!;
  const pagesEl = root.querySelector<HTMLElement>('.bd-pages')!;
  const inspector = root.querySelector<HTMLElement>('.bd-inspector')!;
  const zoomSel = root.querySelector<HTMLSelectElement>('[data-zoom]')!;
  const ZOOM_KEY = 'pixelprint.builder.zoom';
  try {
    zoomSel.value = localStorage.getItem(ZOOM_KEY) ?? 'page';
  } catch {
    zoomSel.value = 'page';
  }
  if (!zoomSel.value) zoomSel.value = 'page';
  zoomSel.addEventListener('change', () => {
    try {
      localStorage.setItem(ZOOM_KEY, zoomSel.value);
    } catch {
      // not kept
    }
    draw();
  });
  /** CSS px per point: the whole page in view, the stage's width, or a zoom of the real size (96 dpi). */
  const scaleFor = (g: PageGeometry): number => {
    const w = Math.max(240, stage.clientWidth - 56);
    const h = Math.max(200, stage.clientHeight - 90);
    const z = zoomSel.value;
    if (z === 'width') return w / g.width;
    if (z === 'page') return Math.min(w / g.width, h / g.height);
    return (Number(z) || 1) * (96 / 72);
  };

  const changed = () => host.changed(structuredClone(layout));
  const findBlock = (id: string | undefined): { block: LayoutBlock; page: LayoutPage } | undefined => {
    for (const page of layout.pages) {
      const block = page.blocks.find((b) => b.id === id);
      if (block) return { block, page };
    }
    return undefined;
  };
  const titleOf = (b: LayoutBlock) => b.title?.trim() || (b.source.kind === 'dashboard' ? host.dashboard : b.source.kind === 'text' ? 'Text box' : host.titleOf(b.source.sheet));

  // ---------------------------------------------------------------- palette
  const drawPalette = () => {
    const items: Array<{ key: string; title: string; kind: 'dashboard' | 'sheet' | 'text' }> = [
      { key: 'text', title: 'Text box', kind: 'text' },
      { key: 'dashboard', title: host.dashboard, kind: 'dashboard' },
      ...host.sheets().map((s) => ({ key: s, title: host.titleOf(s), kind: 'sheet' as const })),
    ];
    cardsEl.replaceChildren(
      ...items.map((it) => {
        const card = document.createElement('div');
        card.className = 'bd-card';
        card.draggable = true;
        card.dataset.key = it.key;
        const on = it.kind === 'text' ? [] : pagesOf(layout, it.key);
        card.innerHTML = `
          <div class="bd-card-pic">${thumbHtml(it.key, it.kind)}</div>
          <div class="bd-card-text"><b title="${esc(it.title)}">${esc(it.title)}</b><small>${it.kind === 'text' ? 'Type your own words' : it.kind === 'dashboard' ? 'Whole dashboard' : 'Visual'}${on.length ? ` · on page ${on.join(', ')}` : ''}</small></div>
          <button type="button" class="bd-card-add" title="Add to the page" aria-label="Add ${esc(it.title)} to the page">${ICON.plus}</button>`;
        card.classList.toggle('used', on.length > 0);
        card.classList.toggle('tool', it.kind === 'text');
        card.addEventListener('dragstart', (e) => {
          e.dataTransfer?.setData('text/x-pixelprint', it.key);
          e.dataTransfer?.setData('text/plain', it.title);
          if (e.dataTransfer) e.dataTransfer.effectAllowed = 'copy';
          dragging = { key: it.key, kind: it.kind };
          root.classList.add('dragging');
        });
        card.addEventListener('dragend', () => {
          dragging = undefined;
          root.classList.remove('dragging');
          pagesEl.querySelectorAll('.bd-ghost').forEach((g) => g.remove());
        });
        card.querySelector('.bd-card-add')!.addEventListener('click', () => addVisual(it.key, it.kind));
        return card;
      }),
    );
    void loadThumbs(items.filter((i) => i.kind !== 'text').map((i) => i.key));
  };
  const thumbHtml = (key: string, kind: 'dashboard' | 'sheet' | 'text') => {
    const url = thumbs.get(key);
    return url ? `<img alt="" src="${url}" />` : `<span class="bd-ph">${kind === 'text' ? ICON.text : kind === 'dashboard' ? ICON.dashboard : ICON.chart}</span>`;
  };
  let thumbsBusy = false;
  const loadThumbs = async (keys: string[]) => {
    if (thumbsBusy) return;
    thumbsBusy = true;
    try {
      for (const key of keys.filter((k) => !thumbs.has(k))) {
        const url = await host.thumbnail(key).catch(() => undefined);
        thumbs.set(key, url ?? null);
        const pic = cardsEl.querySelector<HTMLElement>(`.bd-card[data-key="${CSS.escape(key)}"] .bd-card-pic`);
        if (pic && url) pic.innerHTML = `<img alt="" src="${url}" />`;
      }
    } finally {
      thumbsBusy = false;
    }
  };

  // ---------------------------------------------------------------- adding
  let dragging: { key: string; kind: 'dashboard' | 'sheet' | 'text' } | undefined;

  const newBlock = (key: string, kind: 'dashboard' | 'sheet' | 'text'): Omit<LayoutBlock, 'col' | 'row'> => {
    if (kind === 'text') return { id: newId(), source: { kind: 'text' }, show: 'table', text: emptyText(), ...defaultSize('text', 'table') };
    const show: ShowAs = kind === 'dashboard' ? 'tableau' : host.defaultShow(key);
    return { id: newId(), source: kind === 'dashboard' ? { kind: 'dashboard' } : { kind: 'sheet', sheet: key }, show, ...defaultSize(kind, show) };
  };

  /** "+ Add": the first free spot on the selected block's page, else the last page, else a new page. */
  const addVisual = (key: string, kind: 'dashboard' | 'sheet' | 'text') => {
    const block = newBlock(key, kind);
    const preferred = findBlock(selected)?.page ?? layout.pages[layout.pages.length - 1];
    const candidates = [preferred, ...layout.pages.filter((p) => p !== preferred)];
    for (const page of candidates) {
      const spot = nearestFree(page, block.span, block.rows) ?? nearestFree(page, Math.min(block.span, 6), Math.min(block.rows, 8));
      if (spot) return place(page, { ...block, ...spot });
    }
    const page = emptyPage();
    layout.pages.push(page);
    place(page, { ...block, ...nearestFree(page, block.span, block.rows)! });
  };

  const place = (page: LayoutPage, block: LayoutBlock) => {
    page.blocks.push(block);
    selected = block.id;
    changed();
    draw();
    pagesEl.querySelector(`[data-block="${block.id}"]`)?.scrollIntoView({ block: 'nearest', behavior: 'smooth' });
    // a new text box: straight into typing
    if (block.source.kind === 'text') pagesEl.querySelector<HTMLElement>(`[data-block="${block.id}"] .bd-text`)?.focus();
  };

  // ---------------------------------------------------------------- pages
  const draw = () => {
    geo = pageGeometry(host.page().pageSize, host.page().orientation);
    scale = scaleFor(geo);
    pagesEl.style.setProperty('--s', String(scale));
    pagesEl.replaceChildren(...layout.pages.map((page, i) => drawPage(page, i)));
    drawPalette();
    drawInspector();
  };

  const drawPage = (page: LayoutPage, index: number): HTMLElement => {
    const el = document.createElement('section');
    el.className = 'bd-page';
    el.dataset.page = page.id;
    el.style.width = `${geo.width * scale}px`;
    el.style.height = `${geo.height * scale}px`;
    const u = geo.usable;
    el.innerHTML = `
      <div class="bd-page-head" style="left:${u.x * scale}px;right:${u.x * scale}px;top:${18 * scale}px"><b>${esc(host.reportName())}</b><span>${esc(host.dashboard)}</span></div>
      <div class="bd-grid" style="left:${u.x * scale}px;top:${u.y * scale}px;width:${u.width * scale}px;height:${u.height * scale}px;--cw:${(u.width / GRID_COLS) * scale}px;--rh:${(u.height / GRID_ROWS) * scale}px"></div>
      <div class="bd-page-foot" style="left:${u.x * scale}px;right:${u.x * scale}px;bottom:${18 * scale}px"><span>PixelPrint</span><span>Page ${index + 1} of ${layout.pages.length}</span></div>
      <div class="bd-page-tools"><span>Page ${index + 1}</span>${layout.pages.length > 1 ? `<button type="button" class="bd-del-page" title="Delete this page">${ICON.trash}</button>` : ''}</div>`;
    const grid = el.querySelector<HTMLElement>('.bd-grid')!;
    if (!page.blocks.length) {
      grid.insertAdjacentHTML('beforeend', `<div class="bd-empty">${ICON.plus}<b>Drag visuals here</b><span>or click <em>+ Add</em> on a visual on the left</span></div>`);
    }
    for (const b of page.blocks) grid.appendChild(drawBlock(b));
    el.querySelector('.bd-del-page')?.addEventListener('click', () => {
      if (page.blocks.length && !confirmInline(el, `Delete page ${index + 1} and its ${page.blocks.length} visual${page.blocks.length === 1 ? '' : 's'}?`, () => deletePage(page))) return;
      if (!page.blocks.length) deletePage(page);
    });
    // dropping a visual from the palette
    grid.addEventListener('dragover', (e) => {
      if (!dragging) return;
      e.preventDefault();
      if (e.dataTransfer) e.dataTransfer.dropEffect = 'copy';
      const size = defaultSize(dragging.kind, dragging.kind === 'sheet' ? host.defaultShow(dragging.key) : 'tableau');
      const at = cellAt(grid, e.clientX, e.clientY, size.span, size.rows);
      const spot = fits(page, at) ? at : nearestFree(page, size.span, size.rows, at.col, at.row);
      showGhost(grid, spot ?? at, !!spot);
    });
    grid.addEventListener('dragleave', (e) => {
      if (!grid.contains(e.relatedTarget as Node)) grid.querySelectorAll('.bd-ghost').forEach((g) => g.remove());
    });
    grid.addEventListener('drop', (e) => {
      if (!dragging) return;
      e.preventDefault();
      const block = newBlock(dragging.key, dragging.kind);
      const at = cellAt(grid, e.clientX, e.clientY, block.span, block.rows);
      const spot = fits(page, at) ? at : (nearestFree(page, block.span, block.rows, at.col, at.row) ?? nearestFree(page, Math.min(6, block.span), Math.min(8, block.rows), at.col, at.row));
      grid.querySelectorAll('.bd-ghost').forEach((g) => g.remove());
      dragging = undefined;
      root.classList.remove('dragging');
      if (!spot) return flash(grid, 'This page is full: add a page, or make room.');
      place(page, { ...block, ...spot });
    });
    el.addEventListener('pointerdown', (e) => {
      if (e.target === el || e.target === grid) {
        selected = undefined;
        pagesEl.querySelectorAll('.bd-block.sel').forEach((x) => x.classList.remove('sel'));
        drawInspector();
      }
    });
    return el;
  };

  const deletePage = (page: LayoutPage) => {
    layout.pages = layout.pages.filter((p) => p !== page);
    if (!layout.pages.length) layout.pages.push(emptyPage());
    if (findBlock(selected) === undefined) selected = undefined;
    changed();
    draw();
  };

  root.querySelector('.bd-add-page')!.addEventListener('click', () => {
    layout.pages.push(emptyPage());
    changed();
    draw();
    pagesEl.lastElementChild?.scrollIntoView({ behavior: 'smooth', block: 'start' });
  });

  /** The grid cell under the pointer, for a span × rows box centred on it. */
  const cellAt = (grid: HTMLElement, x: number, y: number, span: number, rows: number): Cell => {
    const r = grid.getBoundingClientRect();
    const cw = r.width / GRID_COLS;
    const rh = r.height / GRID_ROWS;
    const col = Math.round((x - r.left) / cw - span / 2);
    const row = Math.round((y - r.top) / rh - Math.min(rows, 4) / 2);
    return { col: Math.max(0, Math.min(GRID_COLS - span, col)), span, row: Math.max(0, Math.min(GRID_ROWS - rows, row)), rows };
  };
  const showGhost = (grid: HTMLElement, c: Cell, ok: boolean) => {
    let g = grid.querySelector<HTMLElement>('.bd-ghost');
    if (!g) {
      g = Object.assign(document.createElement('div'), { className: 'bd-ghost' });
      grid.appendChild(g);
    }
    position(g, c);
    g.classList.toggle('bad', !ok);
  };
  /** A box on the grid; blocks keep the exports' gap around them (ghosts fill their cells). */
  const position = (el: HTMLElement, c: Cell, gap = el.classList.contains('bd-block') ? GAP_PT / 2 : 0) => {
    el.style.left = `calc(var(--cw) * ${c.col} + ${gap}px * var(--s))`;
    el.style.top = `calc(var(--rh) * ${c.row} + ${gap}px * var(--s))`;
    el.style.width = `calc(var(--cw) * ${c.span} - ${2 * gap}px * var(--s))`;
    el.style.height = `calc(var(--rh) * ${c.rows} - ${2 * gap}px * var(--s))`;
  };

  // ---------------------------------------------------------------- blocks
  const drawBlock = (b: LayoutBlock): HTMLElement => {
    const el = document.createElement('div');
    el.className = `bd-block${b.id === selected ? ' sel' : ''}`;
    el.dataset.block = b.id;
    el.tabIndex = 0;
    position(el, b);
    const isText = b.source.kind === 'text';
    const showIcon = b.source.kind === 'dashboard' ? ICON.dashboard : isText ? ICON.text : ICON[b.show];
    const showLabel = b.source.kind === 'dashboard' ? 'Picture' : isText ? 'Text' : SHOW_LABEL[b.show];
    el.classList.toggle('text-block', isText);
    el.innerHTML = `
      <div class="bd-block-head" title="Drag to move">${ICON.grip}<b>${esc(isText ? '' : titleOf(b))}</b><span class="bd-show">${showIcon}${showLabel}</span></div>
      <div class="bd-block-body">${isText ? '' : '<div class="bd-loading">Drawing…</div>'}</div>
      <div class="bd-resize" title="Drag to resize"></div>`;
    if (isText) {
      const editor = Object.assign(document.createElement('div'), { className: 'bd-text', contentEditable: 'true', spellcheck: true });
      editor.dataset.placeholder = 'Type here…';
      editor.style.fontSize = `calc(${b.text?.size ?? 11}px * var(--s))`;
      editor.innerHTML = b.text && b.text.paragraphs.some((p) => p.runs.length) ? textToHtml(b.text) : '';
      let timer = 0;
      const save = () => {
        clearTimeout(timer);
        b.text = htmlToText(editor, b.text?.size ?? 11);
        changed();
      };
      editor.addEventListener('input', () => {
        clearTimeout(timer);
        timer = window.setTimeout(save, 400);
      });
      editor.addEventListener('blur', save);
      editor.addEventListener('focus', () => select(b.id));
      // remember where the words were selected: the inspector's buttons format them
      const keep = () => {
        const sel = document.getSelection();
        if (sel?.rangeCount && editor.contains(sel.anchorNode)) textRange = { id: b.id, range: sel.getRangeAt(0).cloneRange() };
      };
      editor.addEventListener('keyup', keep);
      editor.addEventListener('mouseup', keep);
      editor.addEventListener('input', keep);
      el.querySelector('.bd-block-body')!.appendChild(editor);
    }
    el.addEventListener('pointerdown', (e) => {
      if (!(e.target as HTMLElement).closest('.bd-resize, .bd-block-head')) select(b.id);
    });
    el.addEventListener('keydown', (e) => keyMove(e, b));
    el.querySelector<HTMLElement>('.bd-block-head')!.addEventListener('pointerdown', (e) => startDrag(e, b, el, 'move'));
    el.querySelector<HTMLElement>('.bd-resize')!.addEventListener('pointerdown', (e) => startDrag(e, b, el, 'resize'));
    if (!isText) void fillBlock(el, b);
    return el;
  };

  const select = (id: string) => {
    if (selected === id) return;
    selected = id;
    pagesEl.querySelectorAll<HTMLElement>('.bd-block').forEach((x) => x.classList.toggle('sel', x.dataset.block === id));
    drawInspector();
  };

  /** Move (the heading) or resize (the corner): follows the pointer on the grid, kept only where it fits. */
  const startDrag = (e: PointerEvent, b: LayoutBlock, el: HTMLElement, mode: 'move' | 'resize') => {
    if (e.button !== 0) return;
    e.preventDefault();
    e.stopPropagation();
    select(b.id);
    const handle = e.currentTarget as HTMLElement;
    handle.setPointerCapture(e.pointerId);
    const from = findBlock(b.id)!;
    const grid0 = el.parentElement as HTMLElement;
    const r0 = grid0.getBoundingClientRect();
    const cw = r0.width / GRID_COLS;
    const rh = r0.height / GRID_ROWS;
    const grabCol = Math.floor((e.clientX - r0.left) / cw) - b.col;
    const grabRow = Math.floor((e.clientY - r0.top) / rh) - b.row;
    let target: { page: LayoutPage; grid: HTMLElement; cell: Cell; ok: boolean } | undefined;
    el.classList.add('moving');
    const move = (m: PointerEvent) => {
      let grid = grid0;
      let page = from.page;
      if (mode === 'move') {
        // another page under the pointer?
        el.style.pointerEvents = 'none';
        const under = document.elementFromPoint(m.clientX, m.clientY)?.closest<HTMLElement>('.bd-page');
        el.style.pointerEvents = '';
        const pid = under?.dataset.page;
        const other = pid ? layout.pages.find((p) => p.id === pid) : undefined;
        if (other && under) {
          page = other;
          grid = under.querySelector<HTMLElement>('.bd-grid')!;
        }
      }
      const r = grid.getBoundingClientRect();
      const c = Math.floor((m.clientX - r.left) / cw);
      const rr = Math.floor((m.clientY - r.top) / rh);
      const cell: Cell =
        mode === 'move'
          ? { col: Math.max(0, Math.min(GRID_COLS - b.span, c - grabCol)), span: b.span, row: Math.max(0, Math.min(GRID_ROWS - b.rows, rr - grabRow)), rows: b.rows }
          : { col: b.col, span: Math.max(2, Math.min(GRID_COLS - b.col, c - b.col + 1)), row: b.row, rows: Math.max(2, Math.min(GRID_ROWS - b.row, rr - b.row + 1)) };
      const ok = fits(page, cell, b.id);
      target = { page, grid, cell, ok };
      pagesEl.querySelectorAll('.bd-ghost').forEach((g) => g.parentElement !== grid && g.remove());
      showGhost(grid, cell, ok);
    };
    const up = () => {
      handle.removeEventListener('pointermove', move);
      handle.removeEventListener('pointerup', up);
      handle.removeEventListener('pointercancel', up);
      el.classList.remove('moving');
      pagesEl.querySelectorAll('.bd-ghost').forEach((g) => g.remove());
      if (!target) return;
      if (!target.ok) return flash(target.grid, mode === 'move' ? 'It overlaps another visual there.' : 'It would overlap another visual.');
      const same = target.page === from.page && target.cell.col === b.col && target.cell.row === b.row && target.cell.span === b.span && target.cell.rows === b.rows;
      if (same) return;
      if (target.page !== from.page) {
        from.page.blocks = from.page.blocks.filter((x) => x.id !== b.id);
        target.page.blocks.push(b);
      }
      Object.assign(b, target.cell);
      changed();
      draw();
    };
    handle.addEventListener('pointermove', move);
    handle.addEventListener('pointerup', up);
    handle.addEventListener('pointercancel', up);
  };

  /** Arrow keys move the selected visual one cell; Shift + arrows resize it; Delete removes it. */
  const keyMove = (e: KeyboardEvent, b: LayoutBlock) => {
    const target = e.target as HTMLElement;
    if (target.isContentEditable || /^(INPUT|SELECT|TEXTAREA)$/.test(target.tagName)) return; // typing
    const at = findBlock(b.id);
    if (!at) return;
    if (e.key === 'Delete' || e.key === 'Backspace') {
      e.preventDefault();
      return removeBlock(b.id);
    }
    const d = { ArrowLeft: [-1, 0], ArrowRight: [1, 0], ArrowUp: [0, -1], ArrowDown: [0, 1] }[e.key as 'ArrowLeft'];
    if (!d) return;
    e.preventDefault();
    const cell: Cell = e.shiftKey ? { col: b.col, row: b.row, span: b.span + d[0], rows: b.rows + d[1] } : { col: b.col + d[0], row: b.row + d[1], span: b.span, rows: b.rows };
    if (!fits(at.page, cell, b.id) || cell.span < 2 || cell.rows < 2) return;
    Object.assign(b, cell);
    changed();
    draw();
    pagesEl.querySelector<HTMLElement>(`[data-block="${b.id}"]`)?.focus();
  };

  const removeBlock = (id: string) => {
    const at = findBlock(id);
    if (!at) return;
    at.page.blocks = at.page.blocks.filter((x) => x.id !== id);
    if (selected === id) selected = undefined;
    changed();
    draw();
  };

  // ---------------------------------------------------------------- live content
  const fillBlock = async (el: HTMLElement, b: LayoutBlock) => {
    const key = `${keyOf(b)}|${b.source.kind === 'dashboard' ? 'picture' : b.show}`;
    if (!contents.has(key)) contents.set(key, host.content(b).catch((err: unknown) => ({ kind: 'error' as const, text: err instanceof Error ? err.message : String(err) })));
    const content = await contents.get(key)!;
    const body = el.querySelector<HTMLElement>('.bd-block-body');
    if (!body || !el.isConnected) return;
    const box = blockBox(b, geo);
    const w = box.width;
    const h = box.height - HEAD_PT;
    if (content.kind === 'error') {
      body.innerHTML = `<div class="bd-problem">${esc(content.text)}</div>`;
    } else if (content.kind === 'image') {
      body.innerHTML = `<img class="bd-fit" alt="" src="${content.url}" />`;
    } else if (content.kind === 'table') {
      const fitRows = rowsThatFit(box.height - GAP_PT); // the exports split the table the same way
      const data = content.data;
      const shown = { ...data, rows: data.rows.slice(0, fitRows) };
      const more = data.totalRows - shown.rows.length;
      body.replaceChildren(tablePreview(shown));
      if (more > 0) body.insertAdjacentHTML('beforeend', `<div class="bd-more">+ ${more.toLocaleString()} more row${more === 1 ? '' : 's'} continue on the next page</div>`);
    } else {
      body.replaceChildren(chartPreview(content.chart, { width: Math.round(w), maxHeight: Math.round(h - 4), fontSize: 7.5 }));
    }
  };

  // ---------------------------------------------------------------- inspector
  const drawInspector = () => {
    const at = findBlock(selected);
    if (!at) {
      const { pageSize, orientation } = host.page();
      const count = layout.pages.reduce((n, p) => n + p.blocks.length, 0);
      inspector.innerHTML = `
        <div class="bd-side-head"><h2>Report</h2><p>${layout.pages.length} page${layout.pages.length === 1 ? '' : 's'} · ${count} visual${count === 1 ? '' : 's'}</p></div>
        <label class="bd-f"><span>Page size</span><select data-k="size"><option value="A4">A4</option><option value="LETTER">Letter</option><option value="LEGAL">Legal</option></select></label>
        <label class="bd-f"><span>Orientation</span><select data-k="orient"><option value="landscape">Landscape</option><option value="portrait">Portrait</option></select></label>
        <div class="bd-tips">
          <p><b>Move</b> a visual by its heading, <b>resize</b> it from its corner. It snaps to the grid and never covers another one.</p>
          <p><b>Arrow keys</b> move the selected visual, <b>Shift + arrows</b> resize it, <b>Delete</b> removes it.</p>
          <p>Click a visual to choose how it shows: a table, a chart or the Tableau visual.</p>
        </div>`;
      const size = inspector.querySelector<HTMLSelectElement>('[data-k="size"]')!;
      const orient = inspector.querySelector<HTMLSelectElement>('[data-k="orient"]')!;
      size.value = pageSize;
      orient.value = orientation === 'portrait' ? 'portrait' : 'landscape';
      const apply = () => {
        host.setPage(size.value as PageSize, orient.value as Orientation);
        changed();
        draw();
      };
      size.addEventListener('change', apply);
      orient.addEventListener('change', apply);
      return;
    }
    const b = at.block;
    if (b.source.kind === 'text') return drawTextInspector(b);
    const isBoard = b.source.kind === 'dashboard';
    inspector.innerHTML = `
      <div class="bd-side-head"><h2>${esc(titleOf(b))}</h2><p>${isBoard ? 'The whole dashboard' : 'Visual'} · ${b.span} × ${b.rows} cells</p></div>
      <label class="bd-f"><span>Heading</span><input type="text" data-k="title" maxlength="120" placeholder="${esc(isBoard ? host.dashboard : host.titleOf((b.source as { sheet: string }).sheet))}" /></label>
      ${
        isBoard
          ? '<p class="bd-note">Tableau\'s picture of the whole dashboard.</p>'
          : `<div class="bd-f"><span>Show as</span><div class="bd-seg" role="radiogroup">${(['table', 'chart', 'tableau'] as ShowAs[])
              .map((s) => `<button type="button" role="radio" data-show="${s}" aria-checked="${b.show === s}">${ICON[s]}${SHOW_LABEL[s]}</button>`)
              .join('')}</div></div>
            <p class="bd-note" data-k="explain">…</p>
            <button type="button" class="bd-btn" data-k="settings">${ICON.settings} Columns, rules and chart settings…</button>`
      }
      <button type="button" class="bd-btn danger" data-k="remove">${ICON.trash} Remove from the page</button>`;
    const title = inspector.querySelector<HTMLInputElement>('[data-k="title"]')!;
    title.value = b.title ?? '';
    title.addEventListener('change', () => {
      b.title = title.value.trim() || undefined;
      changed();
      const head = pagesEl.querySelector(`[data-block="${b.id}"] .bd-block-head b`);
      if (head) head.textContent = titleOf(b);
    });
    inspector.querySelectorAll<HTMLButtonElement>('[data-show]').forEach((btn) =>
      btn.addEventListener('click', () => {
        const show = btn.dataset.show as ShowAs;
        if (show === b.show) return;
        b.show = show;
        changed();
        draw();
      }),
    );
    inspector.querySelector('[data-k="settings"]')?.addEventListener('click', () => host.openSettings((b.source as { sheet: string }).sheet));
    inspector.querySelector('[data-k="remove"]')!.addEventListener('click', () => removeBlock(b.id));
    const explain = inspector.querySelector<HTMLElement>('[data-k="explain"]');
    if (explain) void host.explain(b).then((t) => (explain.textContent = t));
  };

  /** The text box's tools: they format the words selected in it (or what is typed next). */
  let textRange: { id: string; range: Range } | undefined;
  const drawTextInspector = (b: LayoutBlock) => {
    const size = b.text?.size ?? 11;
    const tool = (cmd: string, label: string, title: string, value = '') => `<button type="button" class="bd-tool" data-cmd="${cmd}" data-value="${value}" title="${title}" aria-label="${title}">${label}</button>`;
    inspector.innerHTML = `
      <div class="bd-side-head"><h2>Text box</h2><p>${b.span} × ${b.rows} cells · type in the box on the page</p></div>
      <div class="bd-f"><span>Style</span><div class="bd-tools">
        ${tool('bold', '<b>B</b>', 'Bold (Ctrl+B)')}${tool('italic', '<i>I</i>', 'Italic (Ctrl+I)')}${tool('underline', '<u>U</u>', 'Underline (Ctrl+U)')}${tool('insertUnorderedList', '• List', 'Bullets')}
      </div></div>
      <div class="bd-f"><span>Align</span><div class="bd-tools">
        ${tool('justifyLeft', 'Left', 'Align left')}${tool('justifyCenter', 'Centre', 'Centre')}${tool('justifyRight', 'Right', 'Align right')}
      </div></div>
      <div class="bd-f"><span>Size</span><select data-k="size">${[8, 9, 10, 11, 12, 14, 16, 18, 20, 24, 28, 32, 40, 48].map((n) => `<option value="${n}"${n === size ? ' selected' : ''}>${n} pt</option>`).join('')}</select></div>
      <div class="bd-f"><span>Colour</span><div class="bd-colors">${['#1F2933', '#0B2A4A', '#2F80ED', '#1D7A45', '#C0362C', '#D35230', '#7B8794'].map((c) => `<button type="button" class="bd-swatch" data-color="${c}" style="background:${c}" title="${c}" aria-label="Colour ${c}"></button>`).join('')}<input type="color" data-k="color" value="#1f2933" title="Another colour" aria-label="Another colour" /></div></div>
      <p class="bd-note">Select words in the box first; with nothing selected, the style applies to what you type next.</p>
      <button type="button" class="bd-btn danger" data-k="remove">${ICON.trash} Remove from the page</button>`;
    const editor = () => pagesEl.querySelector<HTMLElement>(`[data-block="${b.id}"] .bd-text`);
    const apply = (cmd: string, value?: string) => {
      const ed = editor();
      if (!ed) return;
      ed.focus();
      const sel = document.getSelection();
      if (textRange?.id === b.id && sel && !ed.contains(sel.anchorNode)) {
        sel.removeAllRanges();
        sel.addRange(textRange.range);
      }
      document.execCommand(cmd, false, value);
      b.text = htmlToText(ed, b.text?.size ?? 11);
      changed();
    };
    // the buttons don't take the focus (the words stay selected)
    inspector.querySelectorAll<HTMLButtonElement>('[data-cmd], .bd-swatch').forEach((btn) => btn.addEventListener('mousedown', (e) => e.preventDefault()));
    inspector.querySelectorAll<HTMLButtonElement>('[data-cmd]').forEach((btn) => btn.addEventListener('click', () => apply(btn.dataset.cmd!)));
    inspector.querySelectorAll<HTMLButtonElement>('.bd-swatch').forEach((btn) => btn.addEventListener('click', () => apply('foreColor', btn.dataset.color)));
    inspector.querySelector<HTMLInputElement>('[data-k="color"]')!.addEventListener('change', (e) => apply('foreColor', (e.target as HTMLInputElement).value));
    inspector.querySelector<HTMLSelectElement>('[data-k="size"]')!.addEventListener('change', (e) => {
      const n = Number((e.target as HTMLSelectElement).value) || 11;
      const ed = editor();
      b.text = ed ? htmlToText(ed, n) : { ...(b.text ?? emptyText()), size: n };
      if (ed) ed.style.fontSize = `calc(${n}px * var(--s))`;
      changed();
    });
    inspector.querySelector('[data-k="remove"]')!.addEventListener('click', () => removeBlock(b.id));
  };

  // ---------------------------------------------------------------- helpers
  const flash = (grid: HTMLElement, text: string) => {
    const note = Object.assign(document.createElement('div'), { className: 'bd-flash', textContent: text });
    grid.appendChild(note);
    setTimeout(() => note.remove(), 2200);
  };
  const confirmInline = (pageEl: HTMLElement, text: string, yes: () => void): boolean => {
    const tools = pageEl.querySelector<HTMLElement>('.bd-page-tools')!;
    tools.innerHTML = `<span class="bd-confirm">${esc(text)} <button type="button" data-yes>Delete</button><button type="button" data-no>Keep</button></span>`;
    tools.querySelector('[data-yes]')!.addEventListener('click', yes);
    tools.querySelector('[data-no]')!.addEventListener('click', draw);
    return true;
  };

  let resizeTimer = 0;
  const observer = new ResizeObserver(() => {
    clearTimeout(resizeTimer);
    resizeTimer = window.setTimeout(() => {
      if (Math.abs(scaleFor(geo) - scale) > 0.01 && !root.querySelector('.bd-text:focus')) draw();
    }, 120);
  });
  observer.observe(stage);
  draw();

  return {
    refreshData() {
      contents.clear();
      draw();
    },
    relayout() {
      draw();
    },
    layout: () => structuredClone(layout),
  };
}
