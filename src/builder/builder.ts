// The report builder: the report's pages, empty at first. Visuals (the dashboard and its
// worksheets) are dragged in from the left, or added with "+ Add"; on the page they move and
// resize on a snap grid, never over each other; each shows as a table, PixelPrint's chart or the
// sheet's Tableau visual, drawn live. The inspector on the right edits the selected one.

import './builder.css';
import type { SheetChart } from '../charts/model';
import { copyName, GRID_COLS, GRID_ROWS, sameName, type LayoutBlock, type LayoutPage, type Orientation, type PageSize, type ReportLayout, type ReportOptions, type ShowAs } from '../app/store';
import type { SheetData } from '../tableau/sheets';
import { chartPreview, gridPreview } from '../ui/preview';
import { FRAME_PAD, GAP_PT, HEAD_PT, linesThatFit } from '../export/placed';
import { paginate, rowsLabel, tableGrid, type TableGrid } from '../export/placedTable';
import { matchPreset, REPORT_PRESETS, type ReportPresetId } from '../report/reportPresets';
import type { ReportContext } from '../report/context';
import { blockBox, defaultSize, emptyPage, emptyText, fits, heldBy, keyOf, nearestFree, newId, overlaps, pageGeometry, pagesOf, type Cell, type PageGeometry } from './model';
import { contentBox, evenZones, fitDashboard, growToFit, type DashboardZone } from './dashboardLayout';
import { htmlToText, textToHtml } from './text';
import { filterPanel } from './filterPanel';
import { visualSections, type VisualColumn } from './visualPanel';
import type { FieldInfo } from '../report/reportFilters';
import type { SheetSetting } from '../report/template';
import type { TableStyle } from '../report/tableStyle';
import { THEMES, type ReportThemeId } from '../report/theme';
import { shrinkLogo } from '../report/logo';

/** What a block shows, read by the panel (cached there per filter state); `filtered`: the report filters it keeps rows by. */
export type BlockContent = (
  | { kind: 'table'; data: SheetData }
  | { kind: 'chart'; chart: SheetChart }
  | { kind: 'image'; url: string }
  | { kind: 'error'; text: string; detail?: string }
) & { filtered?: string[] };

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
  /** the report's options as the exports see them (number style, table style, totals) */
  context(): ReportContext;
  /** what the exports will make of the block (editable chart, picture …) */
  explain(block: LayoutBlock): Promise<string>;
  /** a sheet block's settings as they apply now (its own, else the workbook's, else defaults) and the sheet's columns */
  visual(block: LayoutBlock): Promise<{ setting: SheetSetting; columns: VisualColumn[] } | undefined>;
  /** "Suggest from the sheet": a chart like the sheet's own design */
  suggest?(block: LayoutBlock): Promise<{ chart: NonNullable<SheetSetting['chart']>; why: string[] } | undefined>;
  /** the fields the given blocks' sheets have, with their values (for filters) */
  fields(blocks: LayoutBlock[]): Promise<FieldInfo[]>;
  changed(layout: ReportLayout): void;
  /** the report's own options (empty fields: the workbook's), what they fall back to, and a change */
  options(): ReportOptions;
  fallback(): Required<ReportOptions>;
  setOptions(o: ReportOptions): void;
  /** what the reports print under "Filters applied" and "Parameters" (the workbook's setting, for every report) */
  listing?(): Promise<Listing>;
  setListing?(listing: Listing): Promise<void>;
  /** "Save": save the report now */
  save(): void;
  /** the names of the other saved reports (a report's name must differ from theirs) */
  otherNames?(): Promise<string[]>;
  /**
   * "Save as…": a copy of the report as it is now (unsaved changes too) saved with this name; the
   * builder goes on with the copy, the original stays as last saved. Throws why not (NameTaken …).
   */
  saveAs?(name: string): Promise<void>;
  /** "Rename": the open report's new name (its saved version is renamed). Throws why not. */
  rename?(name: string): Promise<void>;
  /** "Done": save now, then the Saved reports page */
  done(): void;
  /** "Schedule this report": save now, then the Schedule form for it */
  schedule(): void;
  /** false on Tableau Desktop: scheduling works for published dashboards only, so the button is greyed out (absent: true) */
  canSchedule?: boolean;
  /** why it's greyed out */
  scheduleOff?: string;
  /**
   * "Dashboard layout": the dashboard's worksheet zones where Tableau draws them (PixelPrint's own zones, hidden
   * zones and other objects left out; a zone Tableau gives no position or size for has none). `others`: how many
   * texts, images, legends, filters … the dashboard shows that the report can't take.
   */
  dashboardZones?(): { zones: Array<{ id: number; sheet: string; x?: number; y?: number; width?: number; height?: number; floating: boolean }>; others: number } | undefined;
  /** why the dashboard picture can't be added here (a published dashboard has no helper to draw it); absent: it can */
  pictureOff?: string;
}

/** The filters and parameters the reports list, as the workbook keeps them. */
export interface Listing {
  filters: Array<{ field: string; show: boolean; label: string; sheets: string[] }>;
  /** also list filters that are set to "All" */
  showAll: boolean;
  parameters: Array<{ name: string; show: boolean; label: string; value: string }>;
}

/** What the bottom bar says about saving ('dirty': changes not saved yet). */
export type SaveState = 'dirty' | 'saving' | 'saved' | 'error';

const ICON = {
  dashboard: '<svg viewBox="0 0 24 24" aria-hidden="true"><rect x="3.5" y="4" width="17" height="16" rx="2"/><path d="M3.5 9h17M11 9v11M14 12.5h3.5M14 16h3.5"/></svg>',
  table: '<svg viewBox="0 0 24 24" aria-hidden="true"><rect x="3.5" y="4.5" width="17" height="15" rx="1.5"/><path d="M3.5 9.5h17M3.5 14.5h17M9.5 9.5v10"/></svg>',
  chart: '<svg viewBox="0 0 24 24" aria-hidden="true"><rect x="3.5" y="12" width="4" height="8.5" rx="1"/><rect x="10" y="7.5" width="4" height="13" rx="1"/><rect x="16.5" y="3.5" width="4" height="17" rx="1"/></svg>',
  tableau: '<svg viewBox="0 0 24 24" aria-hidden="true"><path d="M12 3v6M9 6h6M12 15v6M9 18h6M5 9.5v5M2.5 12h5M19 9.5v5M16.5 12h5"/></svg>',
  plus: '<svg viewBox="0 0 24 24" aria-hidden="true"><path d="M12 5v14M5 12h14"/></svg>',
  trash: '<svg viewBox="0 0 24 24" aria-hidden="true"><path d="M4.5 6.5h15"/><path d="M9.5 6.5V4h5v2.5"/><path d="M6.5 6.5 7.5 20h9l1-13.5"/></svg>',
  grip: '<svg viewBox="0 0 24 24" aria-hidden="true"><circle cx="9" cy="6" r="1.3"/><circle cx="15" cy="6" r="1.3"/><circle cx="9" cy="12" r="1.3"/><circle cx="15" cy="12" r="1.3"/><circle cx="9" cy="18" r="1.3"/><circle cx="15" cy="18" r="1.3"/></svg>',
  text: '<svg viewBox="0 0 24 24" aria-hidden="true"><path d="M5 6V4.5h14V6"/><path d="M12 4.5v15"/><path d="M9 19.5h6"/></svg>',
  list: '<svg viewBox="0 0 24 24" aria-hidden="true"><path d="M9 6.5h11M9 12h11M9 17.5h11"/><circle cx="4.5" cy="6.5" r="1"/><circle cx="4.5" cy="12" r="1"/><circle cx="4.5" cy="17.5" r="1"/></svg>',
  alignLeft: '<svg viewBox="0 0 24 24" aria-hidden="true"><path d="M4 6h16M4 10.5h10M4 15h16M4 19.5h10"/></svg>',
  alignCenter: '<svg viewBox="0 0 24 24" aria-hidden="true"><path d="M4 6h16M7 10.5h10M4 15h16M7 19.5h10"/></svg>',
  alignRight: '<svg viewBox="0 0 24 24" aria-hidden="true"><path d="M4 6h16M10 10.5h10M4 15h16M10 19.5h10"/></svg>',
  calendar: '<svg viewBox="0 0 24 24" aria-hidden="true"><rect x="3.5" y="5" width="17" height="15.5" rx="2"/><path d="M3.5 9.5h17M8 3v4M16 3v4"/></svg>',
  lock: '<svg viewBox="0 0 24 24" aria-hidden="true"><rect x="5" y="10.5" width="14" height="10" rx="2"/><path d="M8.5 10.5V8a3.5 3.5 0 0 1 7 0v2.5"/></svg>',
  check: '<svg viewBox="0 0 24 24" aria-hidden="true"><path d="m5 12.5 4.5 4.5L19 7.5"/></svg>',
  file: '<svg viewBox="0 0 24 24" aria-hidden="true"><path d="M6 3h8l4 4v14H6z"/><path d="M14 3v4h4"/></svg>',
  edit: '<svg viewBox="0 0 24 24" aria-hidden="true"><path d="M4 20h4L19 9l-4-4L4 16z"/><path d="m13.5 6.5 4 4"/></svg>',
  copy: '<svg viewBox="0 0 24 24" aria-hidden="true"><rect x="8.5" y="8.5" width="11.5" height="12" rx="1.5"/><path d="M15.5 8.5V5a1.5 1.5 0 0 0-1.5-1.5H5.5A1.5 1.5 0 0 0 4 5v9.5A1.5 1.5 0 0 0 5.5 16h3"/></svg>',
  warn: '<svg viewBox="0 0 24 24" aria-hidden="true"><path d="M12 4 2.8 19.5h18.4z"/><path d="M12 10v4.5M12 17v.2"/></svg>',
  settings: '<svg viewBox="0 0 24 24" aria-hidden="true"><circle cx="12" cy="12" r="3"/><path d="M12 2.5v3M12 18.5v3M2.5 12h3M18.5 12h3M5.3 5.3l2.1 2.1M16.6 16.6l2.1 2.1M5.3 18.7l2.1-2.1M16.6 7.4l2.1-2.1"/></svg>',
};
const SHOW_LABEL: Record<ShowAs, string> = { table: 'Table', chart: 'Chart', tableau: 'Tableau visual' };
/** What a palette card adds: a sheet, a text box, the dashboard's picture, or the dashboard rebuilt from its sheets ('layout'). */
type PaletteKind = 'dashboard' | 'sheet' | 'text' | 'layout';
/** The "Dashboard layout" card's key (a worksheet can't have a name with a newline in it). */
const LAYOUT_KEY = '\nlayout';
/** The smallest block the builder makes (resizing stops there too). */
const MIN_SPAN = 2;
const MIN_ROWS = 2;
/** "Dashboard layout": the least height (points) a sheet gets under its heading, so a KPI's number still shows. */
const MIN_BODY_PT = 30;
const esc = (s: string) => s.replace(/[&<>"]/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' })[c]!);

export interface Builder {
  /** the panel read the dashboard again (filters changed): draw every block again */
  refreshData(): void;
  /** the page size or orientation changed */
  relayout(): void;
  layout(): ReportLayout;
  /** the bottom bar: "Saving…", "✓ All changes saved", or why it wasn't saved */
  saveState(state: SaveState, why?: string): void;
  /** the bottom bar: a file was exported (and kept with the report) */
  exported(text: string): void;
  /** leaving with unsaved changes: Save, Don't save, or stay */
  confirmLeave(name: string): Promise<'save' | 'discard' | 'cancel'>;
  /** the builder is closed: stop its timers and observers, drop its cached data */
  destroy(): void;
}

/** Default and smallest widths of the side panels (px); the pages keep at least STAGE_MIN. */
const SIDE = { left: { def: 236, min: 170 }, right: { def: 300, min: 220 } } as const;
const STAGE_MIN = 320;
const SPLIT_KEY = 'pixelprint.builder.panels';

/**
 * The line between each side panel and the pages can be dragged (or moved with the arrow keys)
 * to make the panel wider or narrower; a double-click puts it back. Kept for next time.
 */
function setupSplits(bd: HTMLElement): void {
  const width = { left: SIDE.left.def as number, right: SIDE.right.def as number };
  try {
    Object.assign(width, JSON.parse(localStorage.getItem(SPLIT_KEY) ?? '{}'));
  } catch {
    // defaults
  }
  /**
   * `dragged`: that panel's new width is kept, as far as the other panel and the pages leave
   * room. The widths shown give way (right first) when the window is too small for them; the
   * chosen widths come back when it grows again.
   */
  const apply = (dragged?: 'left' | 'right') => {
    const room = bd.clientWidth || window.innerWidth;
    const shown = { ...width };
    if (dragged) {
      const other = dragged === 'left' ? 'right' : 'left';
      width[dragged] = shown[dragged] = Math.round(Math.max(SIDE[dragged].min, Math.min(width[dragged], room - shown[other] - STAGE_MIN)));
    }
    let over = shown.left + shown.right + STAGE_MIN - room;
    for (const side of ['right', 'left'] as const) {
      if (over <= 0) break;
      const give = Math.min(over, shown[side] - SIDE[side].min);
      shown[side] -= give;
      over -= give;
    }
    for (const side of ['left', 'right'] as const) bd.style.setProperty(`--bd-${side}`, `${shown[side]}px`);
    bd.querySelectorAll<HTMLElement>('.bd-split').forEach((h) => h.setAttribute('aria-valuenow', String(shown[h.dataset.side as 'left' | 'right'])));
  };
  const keep = () => {
    try {
      localStorage.setItem(SPLIT_KEY, JSON.stringify(width));
    } catch {
      // not kept
    }
  };
  for (const side of ['left', 'right'] as const) {
    const h = document.createElement('div');
    h.className = 'bd-split';
    h.dataset.side = side;
    h.tabIndex = 0;
    h.setAttribute('role', 'separator');
    h.setAttribute('aria-orientation', 'vertical');
    h.setAttribute('aria-label', side === 'left' ? 'Width of the visuals list' : 'Width of the settings panel');
    h.title = 'Drag to make the panel wider or narrower (double-click: back to normal)';
    h.addEventListener('pointerdown', (e) => {
      if (e.button !== 0) return;
      e.preventDefault();
      h.setPointerCapture(e.pointerId);
      h.classList.add('on');
      bd.classList.add('resizing');
      const x0 = e.clientX;
      const w0 = width[side];
      const move = (m: PointerEvent) => {
        width[side] = side === 'left' ? w0 + (m.clientX - x0) : w0 - (m.clientX - x0);
        apply(side);
      };
      const up = () => {
        h.removeEventListener('pointermove', move);
        h.removeEventListener('pointerup', up);
        h.removeEventListener('pointercancel', up);
        h.classList.remove('on');
        bd.classList.remove('resizing');
        keep();
      };
      h.addEventListener('pointermove', move);
      h.addEventListener('pointerup', up);
      h.addEventListener('pointercancel', up);
    });
    h.addEventListener('dblclick', () => {
      width[side] = SIDE[side].def;
      apply(side);
      keep();
    });
    h.addEventListener('keydown', (e) => {
      const d = e.key === 'ArrowLeft' ? -16 : e.key === 'ArrowRight' ? 16 : 0;
      if (!d) return;
      e.preventDefault();
      width[side] += side === 'left' ? d : -d;
      apply(side);
      keep();
    });
    bd.appendChild(h);
  }
  apply();
  // a smaller window: the panels give way so the pages keep their room
  const splitWatch = new ResizeObserver(() => apply());
  splitWatch.observe(bd);
  watchers.push(splitWatch);
}

/** observers a builder made (stopped by destroy) */
const watchers: Array<ResizeObserver | MutationObserver | IntersectionObserver> = [];

export function mountBuilder(root: HTMLElement, host: BuilderHost, initial: ReportLayout): Builder {
  let layout: ReportLayout = structuredClone(initial);
  let selected: string | undefined;
  let geo: PageGeometry = pageGeometry(host.page().pageSize, host.page().orientation);
  let scale = 1; // CSS px per point
  const thumbs = new Map<string, string | null>();
  const contents = new Map<string, Promise<BlockContent>>(); // key|show → data (cleared on refresh)
  /**
   * The pages a long table continues on hold thousands of cells: each one's table is only built when it
   * scrolls near the view (the page keeps its size meanwhile), so a redraw stays quick.
   */
  const lazyFills = new WeakMap<Element, () => void>();
  let lazy: IntersectionObserver | undefined;
  const later = (el: Element, fill: () => void) => {
    // measured against the pages' own scrolling area, so the margin reaches the pages just out of view
    lazy ??= new IntersectionObserver(
      (entries) => {
        for (const e of entries) {
          if (!e.isIntersecting) continue;
          lazy!.unobserve(e.target);
          const fill = lazyFills.get(e.target);
          lazyFills.delete(e.target);
          fill?.();
        }
      },
      { root: stage, rootMargin: '1200px 0px' },
    );
    lazyFills.set(el, fill);
    lazy.observe(el);
  };
  /** Tables drawn on the pages, by block id: their rows and how many fit (for the automatic pages). */
  let tables = new Map<string, { grid: TableGrid; slices: Array<{ from: number; to: number }>; unread: number; title: string; width: number }>();
  let autoTimer = 0;

  root.innerHTML = `
    <div class="bd">
      <aside class="bd-palette" aria-label="Visuals">
        <div class="bd-side-head"><h2>Visuals <span class="bd-count"></span></h2><p>Drag onto a page, or click <b>+</b> to add.</p></div>
        <label class="bd-search"><svg viewBox="0 0 16 16" aria-hidden="true"><circle cx="7" cy="7" r="4.5"/><path d="M10.5 10.5 14 14"/></svg><input type="search" placeholder="Search visuals" aria-label="Search visuals" /></label>
        <div class="bd-cards"></div>
        <p class="bd-nomatch" hidden>No visual matches.</p>
      </aside>
      <div class="bd-stage" tabindex="-1">
        <div class="bd-zoombar"><div class="bd-insert" role="toolbar" aria-label="Insert"><span>Insert</span><button type="button" class="bd-insert-btn" data-insert="text" draggable="true" title="Add a text box (or drag it onto a page)">${ICON.text}Text box</button></div><div class="bd-ftools" role="toolbar" aria-label="Text format" hidden></div><label>Zoom <select data-zoom>
          <option value="page">Fit page</option><option value="width">Fit width</option>
          <option value="0.5">50%</option><option value="0.75">75%</option><option value="1">100%</option><option value="1.25">125%</option>
        </select></label></div>
        <div class="bd-pages"></div>
        <button type="button" class="bd-add-page">${ICON.plus} Add page</button>
      </div>
      <aside class="bd-inspector" aria-label="Selected visual"></aside>
      <footer class="bd-foot">
        <button type="button" class="bd-name" data-act="rename" title="Rename this report">${ICON.file}<b></b>${ICON.edit}</button>
        <span class="bd-save" data-state="saved" role="status" aria-live="polite"></span>
        <span class="bd-msg" aria-live="polite" hidden></span>
        <span class="bd-foot-gap"></span>
        <button type="button" class="bd-btn" data-act="save" hidden>Save</button>
        <button type="button" class="bd-btn" data-act="saveas" title="Save a copy of this report under another name, and go on working on the copy">${ICON.copy} Save as…</button>
        <button type="button" class="bd-btn" data-act="schedule">${ICON.calendar} Schedule this report</button>
        <button type="button" class="bd-btn primary" data-act="done">${ICON.check} Save &amp; close</button>
      </footer>
    </div>`;
  const cardsEl = root.querySelector<HTMLElement>('.bd-cards')!;
  const searchEl = root.querySelector<HTMLInputElement>('.bd-search input')!;
  /** The palette's search: cards whose title has every typed word. */
  const filterCards = () => {
    const words = searchEl.value.toLowerCase().split(/\s+/).filter(Boolean);
    let shown = 0;
    cardsEl.querySelectorAll<HTMLElement>('.bd-card').forEach((c) => {
      const t = (c.querySelector('.bd-card-text b')?.textContent ?? '').toLowerCase();
      const ok = words.every((w) => t.includes(w));
      c.hidden = !ok;
      if (ok) shown++;
    });
    root.querySelector<HTMLElement>('.bd-nomatch')!.hidden = shown > 0;
  };
  searchEl.addEventListener('input', filterCards);
  searchEl.addEventListener('keydown', (e) => {
    if (e.key === 'Escape') {
      searchEl.value = '';
      filterCards();
    }
  });
  const stage = root.querySelector<HTMLElement>('.bd-stage')!;
  const pagesEl = root.querySelector<HTMLElement>('.bd-pages')!;
  /** "Borders around visuals": points between a visual's border and its content (0 without borders). */
  const framePad = () => (effective().blockBorders ? FRAME_PAD : 0);
  const inspector = root.querySelector<HTMLElement>('.bd-inspector')!;
  const zoomSel = root.querySelector<HTMLSelectElement>('[data-zoom]')!;
  const saveEl = root.querySelector<HTMLElement>('.bd-save')!;
  const saveBtn = root.querySelector<HTMLButtonElement>('[data-act="save"]')!;
  // Insert → Text box: click to add, or drag onto a page
  const insertText = root.querySelector<HTMLButtonElement>('[data-insert="text"]')!;
  insertText.removeAttribute('draggable');
  insertText.addEventListener('click', () => {
    if (justDragged) return;
    addVisual('text', 'text');
  });
  insertText.addEventListener('pointerdown', (e) => paletteDrag(e, { key: 'text', kind: 'text', title: 'Text box' }));
  setupSplits(root.querySelector<HTMLElement>('.bd')!);
  const ftools = root.querySelector<HTMLElement>('.bd-ftools')!;
  const msgEl = root.querySelector<HTMLElement>('.bd-msg')!;
  let savedAt = Date.now();
  const showSave = (state: SaveState, why?: string) => {
    saveEl.dataset.state = state;
    if (state === 'saved') savedAt = Date.now();
    const ago = Math.round((Date.now() - savedAt) / 60000);
    saveEl.innerHTML =
      state === 'saving'
        ? '<i></i>Saving…'
        : state === 'dirty'
          ? `<b class="bd-dot"></b>Unsaved changes`
          : state === 'error'
            ? `${ICON.warn}Not saved${why ? `: ${esc(why)}` : ''}`
            : `${ICON.check}All changes saved${ago >= 1 ? ` · ${ago} min ago` : ''}`;
    saveBtn.hidden = state !== 'dirty' && state !== 'error';
  };
  saveBtn.addEventListener('click', () => host.save());
  showSave('saved');
  const tick = window.setInterval(() => saveEl.dataset.state === 'saved' && root.isConnected && showSave('saved'), 60000);
  root.querySelector('[data-act="done"]')!.addEventListener('click', () => host.done());
  // the report's name (click: rename it) and Save as…
  const nameBtn = root.querySelector<HTMLButtonElement>('[data-act="rename"]')!;
  const saveAsBtn = root.querySelector<HTMLButtonElement>('[data-act="saveas"]')!;
  const showName = () => {
    const name = host.reportName();
    nameBtn.querySelector('b')!.textContent = name;
    nameBtn.setAttribute('aria-label', `Rename the report “${name}”`);
  };
  showName();
  nameBtn.hidden = !host.rename;
  saveAsBtn.hidden = !host.saveAs;
  /** A short note in the bottom bar (a narrow window shows only the icon: the words stay as its tooltip and for screen readers). */
  const say = (text: string, icon = ICON.check) => {
    msgEl.hidden = false;
    msgEl.innerHTML = `${icon}<span>${esc(text)}</span>`;
    msgEl.classList.toggle('warn', icon === ICON.warn);
    msgEl.classList.add('wrap');
    msgEl.title = text;
    msgEl.setAttribute('aria-label', text);
  };
  /** After Save as… or a rename: the name, the cover's title and the Report panel follow. */
  const renamed = (text: string) => {
    showName();
    draw();
    say(text);
  };
  nameBtn.addEventListener('click', () => {
    const from = host.reportName();
    void askName({
      title: 'Rename report',
      text: 'The saved report and its schedules take the new name. Exported files keep theirs.',
      value: from,
      own: from,
      action: 'Rename',
      run: (name) => host.rename!(name),
    }).then((name) => name && renamed(`Renamed “${name}”`));
  });
  saveAsBtn.addEventListener('click', () => {
    const from = host.reportName();
    void askName({
      title: 'Save as a new report',
      text: `A copy of “${from}” as it is now, unsaved changes included, saved under a new name. You go on working on the copy; “${from}” stays as it was last saved. Exported files and schedules aren't copied.`,
      value: from,
      copyOf: from,
      action: 'Save copy',
      run: (name) => host.saveAs!(name),
    }).then((name) => name && renamed(`Saved as “${name}”: you're working on it now. “${from}” is unchanged.`));
  });
  const scheduleBtn = root.querySelector<HTMLButtonElement>('[data-act="schedule"]')!;
  if (host.canSchedule === false) {
    scheduleBtn.setAttribute('aria-disabled', 'true');
    scheduleBtn.title = host.scheduleOff ?? 'Scheduling is not available here.';
    scheduleBtn.innerHTML = `${ICON.lock} Schedule this report`;
  }
  scheduleBtn.addEventListener('click', () => host.canSchedule !== false && host.schedule());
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
  /** a visual's filters: its own, else the report's */
  const filtersOf = (b: LayoutBlock) => (b.source.kind === 'sheet' ? (b.filters ?? effective().filters ?? []) : []);
  const titleOf = (b: LayoutBlock) => b.title?.trim() || (b.source.kind === 'dashboard' ? host.dashboard : b.source.kind === 'text' ? 'Text box' : host.titleOf(b.source.sheet));

  // ---------------------------------------------------------------- palette
  /** A click right after a drag (the button's own click) is not an "Add". */
  let justDragged = false;
  /**
   * Dragging a visual (or a text box) from the palette onto a page, by following the pointer:
   * the pages get the same dragover / drop they'd get from the browser's drag and drop, which
   * isn't reliable in Tableau's window. Starts after a few pixels, so a click is still a click.
   */
  const paletteDrag = (e: PointerEvent, it: { key: string; kind: PaletteKind; title: string }) => {
    if (e.button !== 0) return;
    const src = e.currentTarget as HTMLElement;
    const x0 = e.clientX;
    const y0 = e.clientY;
    let on = false;
    let float: HTMLElement | undefined;
    let over: HTMLElement | undefined;
    let scrollTimer = 0;
    let last = { x: x0, y: y0 };
    const send = (type: 'dragover' | 'drop' | 'dragleave', grid: HTMLElement, x: number, y: number) =>
      grid.dispatchEvent(new DragEvent(type, { bubbles: true, cancelable: true, clientX: x, clientY: y }));
    const gridAt = (x: number, y: number) => document.elementFromPoint(x, y)?.closest<HTMLElement>('.bd-page .bd-grid') ?? undefined;
    /** near the stage's top or bottom edge: scroll the pages */
    const edgeScroll = () => {
      const r = stage.getBoundingClientRect();
      const d = last.y < r.top + 50 ? -1 : last.y > r.bottom - 50 ? 1 : 0;
      if (d) {
        stage.scrollTop += d * 14;
        hover(last.x, last.y);
      }
    };
    const hover = (x: number, y: number) => {
      const grid = gridAt(x, y);
      if (over && over !== grid) send('dragleave', over, x, y);
      over = grid;
      if (grid) send('dragover', grid, x, y);
    };
    const move = (m: PointerEvent) => {
      last = { x: m.clientX, y: m.clientY };
      if (!on) {
        if (Math.hypot(m.clientX - x0, m.clientY - y0) < 5) return;
        on = true;
        dragging = { key: it.key, kind: it.kind };
        root.classList.add('dragging');
        src.classList.add('lifting');
        float = Object.assign(document.createElement('div'), { className: 'bd-drag-float' });
        float.innerHTML = `${it.kind === 'text' ? ICON.text : it.kind === 'sheet' ? ICON.chart : ICON.dashboard}<span>${esc(it.title)}</span>`;
        document.body.appendChild(float);
        scrollTimer = window.setInterval(edgeScroll, 30);
      }
      float!.style.transform = `translate(${m.clientX + 12}px, ${m.clientY + 10}px)`;
      hover(m.clientX, m.clientY);
    };
    const up = (u: PointerEvent) => {
      document.removeEventListener('pointermove', move, true);
      document.removeEventListener('pointerup', up, true);
      document.removeEventListener('pointercancel', cancel, true);
      clearInterval(scrollTimer);
      if (!on) return;
      justDragged = true;
      setTimeout(() => (justDragged = false), 0);
      float?.remove();
      src.classList.remove('lifting');
      const grid = gridAt(u.clientX, u.clientY);
      if (grid && dragging) send('drop', grid, u.clientX, u.clientY);
      dragging = undefined;
      root.classList.remove('dragging');
      pagesEl.querySelectorAll('.bd-ghost').forEach((g) => g.remove());
    };
    const cancel = () => {
      document.removeEventListener('pointermove', move, true);
      document.removeEventListener('pointerup', up, true);
      document.removeEventListener('pointercancel', cancel, true);
      clearInterval(scrollTimer);
      float?.remove();
      src.classList.remove('lifting');
      dragging = undefined;
      root.classList.remove('dragging');
      pagesEl.querySelectorAll('.bd-ghost').forEach((g) => g.remove());
    };
    document.addEventListener('pointermove', move, true);
    document.addEventListener('pointerup', up, true);
    document.addEventListener('pointercancel', cancel, true);
  };

  const drawPalette = () => {
    // the dashboard at the top, rebuilt from its sheets ("Dashboard layout", every sheet an ordinary block); then its
    // worksheets. (A "Dashboard picture" block in an older report still shows and exports where it can.)
    const layoutZones = host.dashboardZones?.()?.zones.filter((z) => host.sheets().includes(z.sheet)) ?? [];
    const items: Array<{ key: string; title: string; kind: PaletteKind }> = [
      ...(layoutZones.length ? [{ key: LAYOUT_KEY, title: 'Dashboard layout', kind: 'layout' as const }] : []),
      ...host.sheets().map((s) => ({ key: s, title: host.titleOf(s), kind: 'sheet' as const })),
    ];
    cardsEl.replaceChildren(
      ...items.map((it) => {
        const card = document.createElement('div');
        card.className = 'bd-card';
        card.dataset.key = it.key;
        const on = it.kind === 'text' || it.kind === 'layout' ? [] : pagesOf(layout, it.key);
        // the picture where it can't be made (a published dashboard): shown, greyed out, saying what to use
        const off = it.kind === 'dashboard' ? host.pictureOff : undefined;
        const sub =
          it.kind === 'layout'
            ? `Every sheet, as laid out (${layoutZones.length})`
            : it.kind === 'dashboard'
              ? (off ?? 'Exact image · Tableau Desktop')
              : it.kind === 'text'
                ? 'Type your own words'
                : 'Not added yet';
        const tip =
          it.kind === 'layout'
            ? 'The dashboard rebuilt on a page: every sheet where it is on the dashboard, each one a visual you can move, resize or restyle. Drag onto a page, or click + (a page with visuals on it gets a new page after it).'
            : it.kind === 'dashboard'
              ? (off ?? "The dashboard exactly as Tableau draws it, as one picture (Tableau Desktop, with PixelPrint's helper).")
              : it.title;
        card.innerHTML = `
          <div class="bd-card-pic">${thumbHtml(it.key, it.kind)}</div>
          <div class="bd-card-text"><b title="${esc(tip)}">${esc(it.title)}</b>${on.length && !off ? `<small class="bd-on">On page ${on.join(', ')}</small>` : `<small title="${esc(tip)}">${esc(on.length ? `On page ${on.join(', ')} · ${sub}` : sub)}</small>`}</div>
          <button type="button" class="bd-card-add" title="${off ? esc(off) : 'Add to the page'}" aria-label="Add ${esc(it.title)} to the page"${off ? ' disabled' : ''}>${off ? ICON.lock : ICON.plus}</button>`;
        card.classList.toggle('used', on.length > 0);
        card.classList.toggle('tool', it.kind === 'text');
        card.classList.toggle('whole', it.kind === 'layout' || it.kind === 'dashboard');
        if (off) {
          card.classList.add('off');
          card.setAttribute('aria-disabled', 'true');
          card.title = off;
          card.addEventListener('dragstart', (e) => e.preventDefault());
          return card;
        }
        card.addEventListener('pointerdown', (e) => {
          if ((e.target as HTMLElement).closest('.bd-card-add')) return;
          paletteDrag(e, it);
        });
        card.addEventListener('dragstart', (e) => e.preventDefault()); // a thumbnail's own drag
        card.querySelector('.bd-card-add')!.addEventListener('click', () => addVisual(it.key, it.kind));
        return card;
      }),
    );
    root.querySelector<HTMLElement>('.bd-count')!.textContent = String(host.sheets().length);
    filterCards();
    void loadThumbs(items.filter((i) => i.kind === 'sheet' || (i.kind === 'dashboard' && !host.pictureOff)).map((i) => i.key));
  };
  const thumbHtml = (key: string, kind: PaletteKind) => {
    if (kind === 'layout') return layoutThumb();
    const url = thumbs.get(key);
    return url ? `<img alt="" src="${url}" />` : `<span class="bd-ph">${kind === 'text' ? ICON.text : kind === 'dashboard' ? ICON.dashboard : ICON.chart}</span>`;
  };
  /** The "Dashboard layout" card's picture: the dashboard's sheets as boxes where they are on it. */
  const layoutThumb = (): string => {
    const zones = measuredZones();
    if (!zones) return `<span class="bd-ph">${ICON.dashboard}</span>`;
    const { zones: z, size } = contentBox(zones);
    const rects = z.map((r) => `<rect x="${r.x}" y="${r.y}" width="${r.width}" height="${r.height}" />`).join('');
    const pad = Math.max(size.width, size.height) * 0.02;
    return `<svg class="bd-layout-pic" viewBox="${-pad} ${-pad} ${size.width + 2 * pad} ${size.height + 2 * pad}" preserveAspectRatio="xMidYMid meet" aria-hidden="true" style="--sw:${Math.max(size.width, size.height) / 60}">${rects}</svg>`;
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
  let dragging: { key: string; kind: PaletteKind } | undefined;

  const newBlock = (key: string, kind: 'dashboard' | 'sheet' | 'text'): Omit<LayoutBlock, 'col' | 'row'> => {
    if (kind === 'text') return { id: newId(), source: { kind: 'text' }, show: 'table', text: emptyText(), ...defaultSize('text', 'table') };
    const show: ShowAs = kind === 'dashboard' ? 'tableau' : host.defaultShow(key);
    return { id: newId(), source: kind === 'dashboard' ? { kind: 'dashboard' } : { kind: 'sheet', sheet: key }, show, ...defaultSize(kind, show) };
  };

  /** "+ Add": the first free spot on the selected block's page, else the last page, else a new page. */
  const addVisual = (key: string, kind: PaletteKind) => {
    if (kind === 'layout') return addDashboardLayout();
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

  /** The dashboard's sheets where Tableau has them, or undefined when Tableau doesn't say for every one of them. */
  const measuredZones = (): DashboardZone[] | undefined => {
    const zones = host.dashboardZones?.()?.zones.filter((z) => host.sheets().includes(z.sheet)) ?? [];
    const num = (n: unknown): n is number => typeof n === 'number' && Number.isFinite(n);
    if (!zones.length || !zones.every((z) => num(z.x) && num(z.y) && num(z.width) && num(z.height))) return undefined;
    return zones.map((z) => ({ id: z.id, sheet: z.sheet, x: z.x!, y: z.y!, width: z.width!, height: z.height!, floating: z.floating }));
  };

  /**
   * "Dashboard layout": the dashboard rebuilt on a page, each of its sheets an ordinary block where it is on
   * the dashboard, the whole of it fitted on one page in its proportions. On `target` (the page it was dropped
   * on, else the selected visual's page, else the last) when that page is empty; else on a new page after it,
   * so it never goes over visuals already placed.
   */
  const addDashboardLayout = (target?: LayoutPage) => {
    const listed = host.dashboardZones?.()?.zones.filter((z) => host.sheets().includes(z.sheet)) ?? [];
    const others = host.dashboardZones?.()?.others ?? 0;
    if (!listed.length) return say('This dashboard has no sheets to lay out.', ICON.warn);
    const measured = measuredZones();
    const asked = target ?? findBlock(selected)?.page ?? layout.pages[layout.pages.length - 1];
    const empty = !asked.blocks.length && !asked.continues;
    // a tall dashboard on a new report's only page: the report turns portrait ("Automatic" is landscape);
    // otherwise the report keeps its orientation (it is the same for every page)
    const before = host.page();
    const box = measured ? contentBox(measured) : undefined;
    const turned = !!box && before.orientation === 'auto' && box.size.height > box.size.width && empty && layout.pages.length === 1;
    if (turned) host.setPage(before.pageSize, 'portrait');
    const g = pageGeometry(host.page().pageSize, host.page().orientation);
    const area = { width: g.usable.width, height: g.usable.height };
    // Tableau doesn't say where the sheets are (no positions): an even grid of them on the page
    const cellH = area.height / GRID_ROWS;
    const fit = fitDashboard(box?.zones ?? evenZones(listed.map((z) => z.sheet), area), box?.size ?? area, {
      cols: GRID_COLS,
      rows: GRID_ROWS,
      cellW: area.width / GRID_COLS,
      cellH,
      minSpan: MIN_SPAN,
      // a block has a heading Tableau's zone doesn't: a short zone (a KPI band) gets room for its
      // content under it (on a landscape page two rows would leave only the heading)
      minRows: Math.max(MIN_ROWS, Math.ceil((HEAD_PT + GAP_PT + MIN_BODY_PT) / cellH)),
    });
    if (!fit.blocks.length) {
      if (turned) host.setPage(before.pageSize, before.orientation);
      return say("The dashboard's sheets couldn't be placed on a page.", ICON.warn);
    }
    let page = asked;
    if (!empty) {
      page = emptyPage();
      let at = layout.pages.indexOf(asked) + 1;
      while (layout.pages[at]?.continues) at++; // after the pages a table on it continues on
      layout.pages.splice(at, 0, page);
    }
    // ordinary sheet blocks, as a sheet card adds them (only their place comes from the dashboard; a long
    // table keeps its size here and runs on to the next pages)
    const added: LayoutBlock[] = fit.blocks.map((f) => ({ id: newId(), source: { kind: 'sheet', sheet: f.sheet }, show: host.defaultShow(f.sheet), col: f.col, span: f.span, row: f.row, rows: f.rows }));
    page.blocks.push(...added);
    selected = undefined;
    changed();
    draw();
    void makeReadable(page, added, cellH);
    const n = fit.blocks.length;
    const at = layout.pages.indexOf(page) + 1;
    const why = { overlap: 'covered by another', 'too-small': 'no room', outside: 'not on the dashboard' } as const;
    say(
      [
        `Dashboard layout added: ${n} visual${n === 1 ? '' : 's'} on page ${at}.`,
        measured ? '' : "Tableau didn't say where the sheets are, so they're set out in an even grid.",
        turned ? 'The report is now portrait, like the dashboard.' : '',
        fit.dropped.length ? `Left out: ${fit.dropped.map((d) => `${host.titleOf(d.sheet)} (${why[d.why]})`).join(', ')}.` : '',
        others ? "Text, images, legends and filters from Tableau aren't included." : '',
      ]
        .filter(Boolean)
        .join(' '),
      fit.dropped.length ? ICON.warn : ICON.check,
    );
    pagesEl.querySelector(`.bd-page[data-page="${page.id}"]`)?.scrollIntoView({ block: 'start', behavior: 'smooth' });
  };

  /**
   * "Dashboard layout", second step: a sheet whose content can't be read at the size the fitted dashboard gave it
   * (a bar chart with many bars, a text table with many rows, in a short zone) gets the height it needs; what is
   * under it moves down, and what no longer fits on the page goes to a new page after it.
   */
  const makeReadable = async (page: LayoutPage, added: LayoutBlock[], cellH: number) => {
    const need = await Promise.all(
      added.map(async (b) => {
        const c = await host.content(b).catch(() => undefined);
        // a table runs on to the next pages anyway: it can give up rows down to about five of its own
        if (c?.kind === 'table') return Math.min(b.rows, Math.ceil((HEAD_PT + GAP_PT + 70) / cellH));
        if (c?.kind !== 'chart') return 0;
        const m = c.chart.model;
        const t = c.chart.table;
        const rowsFor = (body: number) => Math.ceil((HEAD_PT + GAP_PT + body) / cellH);
        // body height (points) under the heading: a bar's label needs ~11 pt; axes, legend and padding ~40 pt
        if (m && !m.panels && m.categories.length > 1) return rowsFor(m.horizontal ? m.categories.length * 11 + 40 : 80);
        // a text table of a few rows or more: a line each
        if (!m && t && t.rows.length > 2) return rowsFor((t.rows.length + (t.colField ? 2 : 1)) * 11 + 16);
        // a KPI, a picture (treemap, pie, Tableau's own image): never grown; a tall one can give up room down to ~80 pt
        return Math.min(b.rows, rowsFor(80));
      }),
    );
    // the person may have changed the page meanwhile: only blocks still where they were placed
    const here = added.filter((b) => page.blocks.includes(b));
    if (!here.length || here.length !== added.length || !layout.pages.includes(page)) return;
    if (added.every((b, i) => need[i] <= b.rows)) return;
    const grown = growToFit(added, need, GRID_ROWS, Math.round(GRID_ROWS * 0.6), MIN_ROWS);
    const moved = new Set(grown.next.map((b) => b.id));
    page.blocks = page.blocks.filter((b) => !moved.has(b.id));
    for (const g of grown.here) Object.assign(added.find((b) => b.id === g.id)!, { row: g.row, rows: g.rows });
    if (grown.next.length) {
      const next = emptyPage();
      next.blocks = grown.next.map((g) => Object.assign(added.find((b) => b.id === g.id)!, { row: g.row, rows: g.rows }));
      let at = layout.pages.indexOf(page) + 1;
      while (layout.pages[at]?.continues) at++;
      layout.pages.splice(at, 0, next);
    }
    changed();
    draw();
    if (grown.next.length) say(`Dashboard layout: some sheets got more room so their labels can be read; ${grown.next.length} moved on to the next page.`, ICON.check);
  };

  const place = (page: LayoutPage, block: LayoutBlock) => {
    page.blocks.push(block);
    if (block.source.kind === 'sheet' && block.show === 'table') fresh.add(block.id);
    selected = block.id;
    changed();
    draw();
    pagesEl.querySelector(`[data-block="${block.id}"]`)?.scrollIntoView({ block: 'nearest', behavior: 'smooth' });
    // a new text box: straight into typing
    if (block.source.kind === 'text') pagesEl.querySelector<HTMLElement>(`[data-block="${block.id}"] .bd-text`)?.focus();
  };

  // ---------------------------------------------------------------- pages
  /**
   * Pages beside a continued table follow it: its column (moved or resized) stays free, visuals
   * that would now cover it move aside; with the table gone, the page is an ordinary one.
   */
  const followTables = () => {
    const blocks = new Map(layout.pages.flatMap((p) => p.blocks.map((b) => [b.id, b] as const)));
    for (const p of layout.pages) {
      if (!p.continues) continue;
      const src = blocks.get(p.continues.block);
      if (!src || p.blocks.some((x) => x.id === src.id)) {
        delete p.continues;
        continue;
      }
      p.continues.col = src.col;
      p.continues.span = src.span;
      const held = heldBy(p)!;
      for (const x of p.blocks) {
        if (!overlaps(x, held)) continue;
        const spot = nearestFree(p, x.span, x.rows, x.col, x.row, x.id) ?? nearestFree(p, Math.min(x.span, Math.max(1, GRID_COLS - held.span)), x.rows, x.col, x.row, x.id);
        if (spot) Object.assign(x, spot);
      }
    }
  };

  /** Until the continued pages are back after a redraw: the pages keep their height, so the view doesn't jump. */
  let holdTimer = 0;
  const releaseHeight = () => {
    clearTimeout(holdTimer);
    pagesEl.style.minHeight = '';
  };
  const draw = () => {
    // where the person was looking: kept through the redraw
    const top = stage.scrollTop;
    const left = stage.scrollLeft;
    pagesEl.style.minHeight = `${pagesEl.offsetHeight}px`;
    clearTimeout(holdTimer);
    holdTimer = window.setTimeout(releaseHeight, 4000);
    followTables();
    geo = pageGeometry(host.page().pageSize, host.page().orientation);
    scale = scaleFor(geo);
    pagesEl.style.setProperty('--s', String(scale));
    pagesEl.classList.toggle('framed', !!effective().blockBorders);
    const eff = effective();
    tables = new Map();
    pagesEl.replaceChildren(...(eff.coverPage ? [drawCover(eff)] : []), ...(eff.contents ? [drawContents(eff)] : []), ...layout.pages.map((page, i) => drawPage(page, i)));
    drawPalette();
    drawInspector();
    placeShowBar();
    stage.scrollTop = top;
    stage.scrollLeft = left;
    autoDrawn = ''; // the automatic pages went with the old pages
  };

  const drawPage = (page: LayoutPage, index: number): HTMLElement => {
    const el = document.createElement('section');
    el.className = 'bd-page';
    el.dataset.page = page.id;
    el.style.width = `${geo.width * scale}px`;
    el.style.height = `${geo.height * scale}px`;
    const u = geo.usable;
    el.innerHTML = `
      ${watermarkHtml()}
      <div class="bd-page-head" style="left:${u.x * scale}px;right:${u.x * scale}px;top:${18 * scale}px"><b data-opt="title">${esc(effective().title)}</b><span>${esc(host.dashboard)}</span></div>
      <div class="bd-grid" style="left:${u.x * scale}px;top:${u.y * scale}px;width:${u.width * scale}px;height:${u.height * scale}px;--cw:${(u.width / GRID_COLS) * scale}px;--rh:${(u.height / GRID_ROWS) * scale}px"></div>
      <div class="bd-page-foot" style="left:${u.x * scale}px;right:${u.x * scale}px;bottom:${18 * scale}px"><span data-opt="footer">${esc([effective().footerText, 'PixelPrint'].filter(Boolean).join(' · '))}</span><span>Page ${index + 1 + extraPages()} of ${layout.pages.length + extraPages()}</span></div>
      <div class="bd-page-tools"><span>Page ${index + 1} <small class="bd-paper">${paperLabel()}</small></span>${layout.pages.length > 1 ? `<button type="button" class="bd-del-page" title="${page.continues ? 'Remove the visuals beside the table (the table still continues here)' : 'Delete this page'}">${ICON.trash}</button>` : ''}</div>`;
    const grid = el.querySelector<HTMLElement>('.bd-grid')!;
    const held = heldBy(page);
    if (held) {
      // the table's column: its next rows, kept free
      const src = layout.pages.flatMap((p) => p.blocks).find((x) => x.id === page.continues!.block);
      const title = src ? titleOf(src) : '';
      const box = Object.assign(document.createElement('div'), { className: 'bd-held' });
      box.innerHTML = `<div class="bd-auto-head"><b>${esc(title)} (continued)</b><span></span></div><div class="bd-block-body"></div>`;
      position(box, held, GAP_PT / 2);
      grid.appendChild(box);
      fillPart(box.querySelector<HTMLElement>('.bd-block-body')!, src ? tables.get(src.id) : undefined, undefined, title);
      el.classList.add('beside');
      el.querySelector('.bd-page-tools > span')!.innerHTML = `Continues "${esc(title)}" <small class="bd-paper">your visuals beside it</small>`;
    } else if (!page.blocks.length) {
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
      if (dragging.kind === 'layout') return layoutGhost(grid, !page.blocks.length && !page.continues);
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
      if (dragging.kind === 'layout') {
        grid.querySelectorAll('.bd-ghost').forEach((g) => g.remove());
        dragging = undefined;
        root.classList.remove('dragging');
        return addDashboardLayout(page);
      }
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
        placeShowBar();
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
  /** Dragging "Dashboard layout": the whole page lights up; over visuals it says the dashboard gets a page of its own. */
  const layoutGhost = (grid: HTMLElement, empty: boolean) => {
    showGhost(grid, { col: 0, span: GRID_COLS, row: 0, rows: GRID_ROWS }, true);
    const g = grid.querySelector<HTMLElement>('.bd-ghost')!;
    g.classList.add('whole');
    g.dataset.note = empty ? 'The dashboard goes on this page' : 'The dashboard goes on a new page after this one';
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
      <div class="bd-block-head" title="Drag to move">${ICON.grip}<b title="${esc(isText ? '' : titleOf(b))}">${esc(isText ? '' : titleOf(b))}</b><span class="bd-show" title="${showLabel}">${showIcon}<span class="bd-show-label">${showLabel}</span></span></div>
      <div class="bd-block-filters" hidden></div>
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
    el.addEventListener('contextmenu', (e) => {
      if ((e.target as HTMLElement).closest('.bd-text')) return; // the browser's own menu while typing
      e.preventDefault();
      select(b.id);
      blockMenu(e.clientX, e.clientY, b);
    });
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
    placeShowBar();
  };

  /** Above the selected visual (below it at the top of a page): Table / Chart / Tableau visual. */
  const placeShowBar = () => {
    pagesEl.querySelectorAll('.bd-showbar').forEach((x) => x.remove());
    const at = findBlock(selected);
    if (!at || at.block.source.kind !== 'sheet') return;
    const b = at.block;
    const grid = pagesEl.querySelector<HTMLElement>(`[data-block="${b.id}"]`)?.parentElement;
    if (!grid) return;
    const bar = document.createElement('div');
    bar.className = 'bd-showbar';
    bar.setAttribute('role', 'radiogroup');
    bar.setAttribute('aria-label', 'Show as');
    bar.innerHTML = (['table', 'chart', 'tableau'] as ShowAs[])
      .map((v) => `<button type="button" role="radio" data-show="${v}" aria-checked="${b.show === v}" title="Show as ${SHOW_LABEL[v]}">${ICON[v]}<span>${SHOW_LABEL[v]}</span></button>`)
      .join('');
    bar.style.left = `calc(var(--cw) * ${b.col})`;
    // above the visual; at the top of the page, under its heading
    bar.style.top = b.row === 0 ? `calc(var(--rh) * ${b.row} + 26px)` : `calc(var(--rh) * ${b.row} - 34px)`;
    bar.querySelectorAll<HTMLButtonElement>('[data-show]').forEach((btn) =>
      btn.addEventListener('click', (e) => {
        e.stopPropagation();
        const show = btn.dataset.show as ShowAs;
        if (show === b.show) return;
        b.show = show;
        if (show === 'table') fresh.add(b.id); // a long table: as tall as the page lets it
        changed();
        redrawBlock(b);
        drawInspector();
      }),
    );
    bar.addEventListener('pointerdown', (e) => e.stopPropagation());
    grid.appendChild(bar);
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
    let target: { page: LayoutPage; grid: HTMLElement; cell: Cell; ok: boolean; auto?: { table: LayoutBlock; part: number } } | undefined;
    let auto: { table: LayoutBlock; part: number } | undefined;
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
        const tb = under?.dataset.autoBlock && under.dataset.autoBlock !== b.id ? findBlock(under.dataset.autoBlock)?.block : undefined;
        auto = undefined;
        if (other && under) {
          page = other;
          grid = under.querySelector<HTMLElement>('.bd-grid')!;
        } else if (tb && under) {
          auto = { table: tb, part: Number(under.dataset.part) };
          page = virtualBeside(tb, auto.part);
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
      target = { page, grid, cell, ok, auto };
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
      if (target.auto) target.page = pageBeside(target.auto.table, target.auto.part);
      if (target.page !== from.page) {
        from.page.blocks = from.page.blocks.filter((x) => x.id !== b.id);
        target.page.blocks.push(b);
        Object.assign(b, target.cell);
        changed();
        return draw();
      }
      movedInPlace(b, target.cell);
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
    if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === 'd') {
      e.preventDefault();
      return duplicateBlock(b.id);
    }
    const d = { ArrowLeft: [-1, 0], ArrowRight: [1, 0], ArrowUp: [0, -1], ArrowDown: [0, 1] }[e.key as 'ArrowLeft'];
    if (!d) return;
    e.preventDefault();
    const cell: Cell = e.shiftKey ? { col: b.col, row: b.row, span: b.span + d[0], rows: b.rows + d[1] } : { col: b.col + d[0], row: b.row + d[1], span: b.span, rows: b.rows };
    if (!fits(at.page, cell, b.id) || cell.span < 2 || cell.rows < 2) return;
    movedInPlace(b, cell);
    pagesEl.querySelector<HTMLElement>(`[data-block="${b.id}"]`)?.focus();
  };

  /** Right-click on a visual: Duplicate, Remove. */
  const blockMenu = (x: number, y: number, b: LayoutBlock) => {
    document.querySelector('.bd-menu')?.remove();
    const menu = Object.assign(document.createElement('div'), { className: 'bd-menu' });
    menu.setAttribute('role', 'menu');
    menu.innerHTML = `<button type="button" role="menuitem" data-do="dup">Duplicate<kbd>Ctrl+D</kbd></button><button type="button" role="menuitem" data-do="del" class="danger">Remove<kbd>Del</kbd></button>`;
    document.body.appendChild(menu);
    const r = menu.getBoundingClientRect();
    menu.style.left = `${Math.min(x, innerWidth - r.width - 6)}px`;
    menu.style.top = `${Math.min(y, innerHeight - r.height - 6)}px`;
    const close = () => {
      menu.remove();
      document.removeEventListener('pointerdown', outside, true);
      document.removeEventListener('keydown', esc, true);
      pagesEl.removeEventListener('scroll', close);
    };
    const outside = (e: Event) => {
      if (!menu.contains(e.target as Node)) close();
    };
    const esc = (e: KeyboardEvent) => {
      if (e.key === 'Escape') close();
    };
    document.addEventListener('pointerdown', outside, true);
    document.addEventListener('keydown', esc, true);
    pagesEl.addEventListener('scroll', close);
    menu.addEventListener('click', (e) => {
      const act = (e.target as HTMLElement).closest<HTMLElement>('[data-do]')?.dataset.do;
      if (!act) return;
      close();
      if (act === 'dup') duplicateBlock(b.id);
      else removeBlock(b.id);
    });
    menu.querySelector<HTMLElement>('button')?.focus();
  };

  /** A copy of a visual (its settings, filters and words too): beside it, else below, else the next page with room. */
  const duplicateBlock = (id: string) => {
    const at = findBlock(id);
    if (!at) return;
    const b = at.block;
    const copy: LayoutBlock = { ...structuredClone(b), id: newId() };
    const tries: Array<[number, number]> = [
      [b.col + b.span, b.row],
      [b.col, b.row + b.rows],
      [b.col - b.span, b.row],
    ];
    let page = at.page;
    let spot: Cell | undefined = tries
      .map(([col, row]) => ({ col, row, span: b.span, rows: b.rows }))
      .find((c) => c.col >= 0 && c.row >= 0 && c.col + c.span <= GRID_COLS && c.row + c.rows <= GRID_ROWS && fits(page, c));
    spot ??= nearestFree(page, b.span, b.rows, b.col, b.row);
    if (!spot) {
      const i = layout.pages.indexOf(at.page);
      for (const p of [...layout.pages.slice(i + 1), ...layout.pages.slice(0, i)]) {
        const c = nearestFree(p, b.span, b.rows, b.col, b.row);
        if (c) {
          page = p;
          spot = c;
          break;
        }
      }
    }
    if (!spot) {
      page = emptyPage();
      layout.pages.splice(layout.pages.indexOf(at.page) + 1, 0, page);
      spot = { col: b.col, row: 0, span: b.span, rows: b.rows };
    }
    page.blocks.push({ ...copy, ...spot });
    selected = copy.id;
    changed();
    draw();
    pagesEl.querySelector(`[data-block="${copy.id}"]`)?.scrollIntoView({ block: 'nearest', behavior: 'smooth' });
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
  /** Tables just added (or just switched to Table): made as tall as the page lets them once their rows are read. */
  const fresh = new Set<string>();
  /** A long table just added: the full height free below (and above) it, in its column. The person can make it smaller. */
  const growTall = (b: LayoutBlock): boolean => {
    const page = findBlock(b.id)?.page;
    if (!page) return false;
    let top = b.row;
    while (top > 0 && fits(page, { col: b.col, span: b.span, row: top - 1, rows: b.row + b.rows - top + 1 }, b.id)) top--;
    let rows = b.row + b.rows - top;
    while (top + rows < GRID_ROWS && fits(page, { col: b.col, span: b.span, row: top, rows: rows + 1 }, b.id)) rows++;
    if (top === b.row && rows === b.rows) return false;
    b.row = top;
    b.rows = rows;
    return true;
  };

  const fillBlock = async (el: HTMLElement, b: LayoutBlock) => {
    // the same sheet, shown the same way, with the same settings and filters, is read once
    const key = `${keyOf(b)}|${b.source.kind === 'dashboard' ? 'picture' : `${b.show}|${JSON.stringify([b.setting ?? null, filtersOf(b)])}`}`;
    if (!contents.has(key)) contents.set(key, host.content(b).catch((err: unknown) => ({ kind: 'error' as const, text: err instanceof Error ? err.message : String(err) })));
    const content = await contents.get(key)!;
    const body = el.querySelector<HTMLElement>('.bd-block-body');
    if (!body || !el.isConnected) return;
    // "Borders around visuals": the content sits inside the border, as in the exports
    const pad = b.source.kind !== 'text' ? framePad() : 0;
    const outer = blockBox(b, geo);
    const box = { ...outer, width: outer.width - 2 * pad, height: outer.height - 2 * pad };
    const w = box.width;
    const h = box.height - HEAD_PT;
    // the filters this visual keeps rows by, under its heading
    const line = el.querySelector<HTMLElement>('.bd-block-filters');
    if (line) {
      line.hidden = !content.filtered?.length;
      line.textContent = content.filtered?.length ? `Filtered · ${content.filtered.join(' · ')}` : '';
      line.title = line.textContent;
    }
    if (content.kind === 'error') {
      body.innerHTML = `<div class="bd-problem">${esc(content.text)}${content.detail ? `<div class="bd-problem-detail">${esc(content.detail)}</div>` : ''}</div>`;
    } else if (content.kind === 'image') {
      body.innerHTML = `<img class="bd-fit" alt="" src="${content.url}" />`;
    } else if (content.kind === 'table') {
      // lines (group bands, rows, totals; a Form's records), split as the exports split them
      const data = content.data;
      const grid = tableGrid(data, host.context());
      // just added and longer than its box: as tall as the page lets it (drawn again at that size)
      if (fresh.delete(b.id)) {
        const header = !grid.form;
        const longer = paginate(grid, linesThatFit(box.height - GAP_PT, header, grid.metrics), linesThatFit(geo.usable.height - GAP_PT - 2 * framePad(), header, grid.metrics)).length > 1 || data.totalRows > data.rows.length;
        if (longer && growTall(b)) {
          changed();
          return redrawBlock(b);
        }
      }
      // split at the table's own sizes (its text size sets the row height), as planPlaced splits it
      const header = !grid.form;
      const slices = paginate(grid, linesThatFit(box.height - GAP_PT, header, grid.metrics), linesThatFit(geo.usable.height - GAP_PT - 2 * framePad(), header, grid.metrics));
      const first = slices[0];
      const width = box.width - GAP_PT;
      body.replaceChildren(gridPreview(grid, first.from, first.to, { brand: brand().color, theme: effective().theme, width }));
      const unread = Math.max(0, data.totalRows - data.rows.length);
      const shownN = grid.lines.slice(first.from, first.to).filter((l) => 'n' in l && l.n).length;
      const more = grid.count - shownN + unread;
      const word = grid.form ? 'record' : 'row';
      if (more > 0) body.insertAdjacentHTML('beforeend', `<div class="bd-more">+ ${more.toLocaleString()} more ${word}${more === 1 ? '' : 's'} continue on the next page</div>`);
      // the rest flows onto automatic pages after this one
      tables.set(b.id, { grid, slices, unread, title: titleOf(b), width });
      clearTimeout(autoTimer);
      autoTimer = window.setTimeout(drawAutoPages, 60);
    } else {
      body.replaceChildren(chartPreview(content.chart, { width: Math.round(w), maxHeight: Math.round(h - 4), fontSize: 7.5 }));
      // a Tableau text / highlight table: the page's text size, then shrunk to fit its box (as the exports fit it)
      if (content.chart.table && !content.chart.model) fitTableIn(body);
    }
  };

  // ---------------------------------------------------------------- inspector
  const drawInspector = () => {
    ftools.hidden = true;
    ftools.replaceChildren();
    const at = findBlock(selected);
    if (!at) return drawReportInspector();
    const b = at.block;
    if (b.source.kind === 'text') return drawTextInspector(b);
    const isBoard = b.source.kind === 'dashboard';
    inspector.innerHTML = `
      <div class="bd-side-head"><h2>${esc(titleOf(b))}</h2><p>${isBoard ? 'The whole dashboard' : `Visual · shows as ${SHOW_LABEL[b.show]}`} · ${b.span} × ${b.rows} cells</p></div>
      <label class="bd-f"><span>Heading</span><input type="text" data-k="title" maxlength="120" placeholder="${esc(isBoard ? host.dashboard : host.titleOf((b.source as { sheet: string }).sheet))}" /></label>
      <p class="bd-note">${isBoard ? "Tableau's picture of the whole dashboard." : '<span data-k="explain">…</span>'}</p>
      <div class="bd-secs"></div>
      <button type="button" class="bd-btn danger" data-k="remove">${ICON.trash} Remove from the page</button>`;
    const title = inspector.querySelector<HTMLInputElement>('[data-k="title"]')!;
    title.value = b.title ?? '';
    title.addEventListener('change', () => {
      b.title = title.value.trim() || undefined;
      changed();
      const head = pagesEl.querySelector(`[data-block="${b.id}"] .bd-block-head b`);
      if (head) head.textContent = titleOf(b);
      inspector.querySelector('.bd-side-head h2')!.textContent = titleOf(b);
    });
    inspector.querySelector('[data-k="remove"]')!.addEventListener('click', () => removeBlock(b.id));
    const explain = inspector.querySelector<HTMLElement>('[data-k="explain"]');
    if (explain) void host.explain(b).then((t) => (explain.textContent = t));
    if (isBoard) return;
    const secs = inspector.querySelector<HTMLElement>('.bd-secs')!;
    secs.innerHTML = '<p class="bd-note">Reading the sheet…</p>';
    const shownFor = b.id + b.show;
    void host.visual(b).then((v) => {
      // the panel moved on to another visual (or another "show as") meanwhile
      if (selected !== b.id || shownFor !== b.id + b.show || !secs.isConnected) return;
      secs.replaceChildren();
      if (v) {
        secs.append(
          ...visualSections({
            setting: v.setting,
            columns: v.columns,
            show: b.show,
            open: openSections,
            suggest: host.suggest ? () => host.suggest!(b) : undefined,
            look: { brand: brand().color, theme: effective().theme },
            onChange: (setting) => {
              b.setting = setting;
              changed();
              redrawBlock(b);
            },
            applyStyleToAll: (style) => styleEveryTable(b, style),
          }),
        );
        if (b.setting) {
          const reset = Object.assign(document.createElement('button'), { type: 'button', className: 'bd-link bd-reset', textContent: 'Reset to default settings', title: "Undo this visual's changes: back to the sheet's own settings" });
          reset.addEventListener('click', () => {
            delete b.setting;
            changed();
            redrawBlock(b);
            drawInspector();
          });
          secs.append(reset);
        }
      }
      secs.append(visualFilters(b));
    });
  };

  /**
   * "Use this style for every table": the visual's Table style on every other visual shown as a
   * table. One without settings of its own gets the settings it already shows with (the
   * workbook's, else the defaults, as the panel would open them) plus the style, so nothing else
   * about it changes. Returns how many tables now have it.
   */
  const styleEveryTable = async (from: LayoutBlock, style: TableStyle | undefined): Promise<number> => {
    const others = layout.pages.flatMap((p) => p.blocks).filter((x) => x.id !== from.id && x.source.kind === 'sheet' && x.show === 'table');
    const done: LayoutBlock[] = [];
    for (const x of others) {
      // no settings of its own and no style to give it: it already has the report's look
      if (!x.setting && !style) {
        done.push(x);
        continue;
      }
      const base = x.setting ?? (await host.visual(x).catch(() => undefined))?.setting;
      if (!base) continue;
      const next: SheetSetting = { ...base };
      if (style) next.style = structuredClone(style);
      else delete next.style;
      x.setting = next;
      done.push(x);
    }
    if (done.length) {
      changed();
      for (const x of done) redrawBlock(x);
    }
    return done.length;
  };

  /** Sections of the right panel the person opened (they stay open from visual to visual). */
  const openSections = new Set<string>(['columns', 'chart']);

  /** A visual's filters: the report's (default), or its own. */
  const visualFilters = (b: LayoutBlock): HTMLElement => {
    const d = document.createElement('details');
    d.className = 'bd-sec-box';
    d.open = openSections.has('vfilters') || !!b.filters;
    const report = effective().filters ?? [];
    d.innerHTML = `<summary><b>Filters</b><small>${b.filters ? `Its own: ${b.filters.length || 'none'}` : report.length ? `The report's (${report.length})` : 'None'}</small></summary>
      <div class="bd-sec-body">
        <label class="bd-radio"><input type="radio" name="bd-vf-${b.id}" value="report" /> <span><b>Same as the report</b><small>${report.length ? `${report.length} filter${report.length === 1 ? '' : 's'}, set in the Report panel (click an empty spot on a page)` : 'The report has no filters (set them in the Report panel)'}</small></span></label>
        <label class="bd-radio"><input type="radio" name="bd-vf-${b.id}" value="own" /> <span><b>Its own filters</b><small>Only for this visual, in place of the report's</small></span></label>
        <div class="bd-vf-list"></div>
      </div>`;
    d.addEventListener('toggle', () => (d.open ? openSections.add('vfilters') : openSections.delete('vfilters')));
    const [same, own] = [...d.querySelectorAll<HTMLInputElement>('input[type="radio"]')];
    (b.filters ? own : same).checked = true;
    const list = d.querySelector<HTMLElement>('.bd-vf-list')!;
    const fill = async () => {
      list.replaceChildren();
      if (!b.filters) return;
      const fields = await host.fields([b]);
      list.replaceChildren(
        filterPanel({
          filters: b.filters,
          fields,
          empty: 'No filters yet: this visual shows every row the dashboard gives it.',
          onChange: (f) => {
            b.filters = f;
            changed();
            redrawBlock(b);
          },
        }),
      );
    };
    same.addEventListener('change', () => {
      delete b.filters;
      changed();
      redrawBlock(b);
      void fill();
    });
    own.addEventListener('change', () => {
      b.filters = structuredClone(report);
      changed();
      redrawBlock(b);
      void fill();
    });
    void fill();
    return d;
  };

  /**
   * A visual moved or resized on its own page: only it changes. A move keeps what it shows (just its
   * place); a new size fits its contents again. A table's continued pages follow its column.
   */
  const movedInPlace = (b: LayoutBlock, cell: Cell) => {
    const resized = cell.span !== b.span || cell.rows !== b.rows;
    Object.assign(b, cell);
    changed();
    const el = pagesEl.querySelector<HTMLElement>(`[data-block="${b.id}"]`);
    if (!el) return draw();
    if (resized) {
      redrawBlock(b);
      drawInspector();
      return;
    }
    position(el, b);
    placeShowBar();
    if (tables.has(b.id) || layout.pages.some((p) => p.continues?.block === b.id)) {
      clearTimeout(autoTimer);
      autoTimer = window.setTimeout(drawAutoPages, 60);
    }
  };

  /** One visual drawn again (its settings or filters changed); the rest of the page stays. */
  const redrawBlock = (b: LayoutBlock) => {
    const el = pagesEl.querySelector<HTMLElement>(`[data-block="${b.id}"]`);
    if (!el) return;
    tables.delete(b.id);
    el.replaceWith(drawBlock(b));
    placeShowBar();
    clearTimeout(autoTimer);
    autoTimer = window.setTimeout(drawAutoPages, 60);
  };

  // ---------------------------------------------------------------- pages a table continues on

  type Part = { slice?: { from: number; to: number }; later?: { from: number; to: number } };
  /** `width`: the table's width in points (its continued pages keep its column, so the same) */
  type TableInfo = { grid: TableGrid; slices: Array<{ from: number; to: number }>; unread: number; title: string; width: number };

  /** The pages a table runs on after its own: its next lines, then rows the preview doesn't hold. */
  const partsOf = (t: TableInfo): Part[] => {
    const fullFit = linesThatFit(geo.usable.height - GAP_PT - 2 * framePad(), !t.grid.form, t.grid.metrics);
    const read = t.grid.count;
    const later = Array.from({ length: Math.ceil(t.unread / fullFit) }, (_, k) => ({ from: read + k * fullFit + 1, to: Math.min(read + t.unread, read + (k + 1) * fullFit) }));
    return [...t.slices.slice(1).map((slice) => ({ slice })), ...later.map((x) => ({ later: x }))];
  };
  const partLabel = (t: TableInfo, part: Part) => {
    const word = t.grid.form ? 'records' : 'rows';
    return part.slice ? rowsLabel(t.grid, part.slice.from, part.slice.to) : `${word} ${part.later!.from.toLocaleString()}–${part.later!.to.toLocaleString()} of ${(t.grid.count + t.unread).toLocaleString()}`;
  };
  /** The continued table's lines in its box (or what the preview can't show). */
  const fillPart = (body: HTMLElement, t: TableInfo | undefined, part: Part | undefined, title: string) => {
    if (t && part?.slice) return body.replaceChildren(gridPreview(t.grid, part.slice.from, part.slice.to, { brand: brand().color, theme: effective().theme, width: t.width }));
    if (t && part?.later) {
      const word = t.grid.form ? 'Records' : 'Rows';
      body.innerHTML = `<div class="bd-auto-later">${word} ${part.later.from.toLocaleString()}–${part.later.to.toLocaleString()} are read from Tableau when you export (the preview holds the first ${t.grid.count.toLocaleString()}).</div>`;
      return;
    }
    body.innerHTML = `<div class="bd-auto-later">${t ? `"${esc(title)}" ends before this page now: this column stays empty while it has fewer rows.` : `The rows of "${esc(title)}" continue here when it shows as a table that runs on.`}</div>`;
  };
  const contOf = (block: string, part: number) => layout.pages.find((p) => p.continues?.block === block && p.continues.part === part);

  /** The `part`-th page after a table's own becomes a page of the report: the table keeps its column, the rest is free. */
  const pageBeside = (b: LayoutBlock, part: number): LayoutPage => {
    const had = contOf(b.id, part);
    if (had) return had;
    const page: LayoutPage = { ...emptyPage(), continues: { block: b.id, part, col: b.col, span: b.span } };
    // after the table's page and the pages already set up beside it
    const home = layout.pages.findIndex((p) => p.blocks.some((x) => x.id === b.id));
    let at = home + 1;
    while (at < layout.pages.length && layout.pages[at].continues) at++;
    layout.pages.splice(at, 0, page);
    return page;
  };

  /** A page the table continues on that nothing else is on yet: only the table's column is taken, the rest is free. */
  const autoPage = (b: LayoutBlock, t: TableInfo, part: Part, k: number): HTMLElement => {
    const u = geo.usable;
    const el = document.createElement('section');
    el.className = 'bd-page auto';
    el.dataset.autoBlock = b.id;
    el.dataset.part = String(k);
    el.style.width = `${geo.width * scale}px`;
    el.style.height = `${geo.height * scale}px`;
    el.innerHTML = `
      ${watermarkHtml()}
      <div class="bd-page-head" style="left:${u.x * scale}px;right:${u.x * scale}px;top:${18 * scale}px"><b data-opt="title">${esc(effective().title)}</b><span>${esc(host.dashboard)}</span></div>
      <div class="bd-grid" style="left:${u.x * scale}px;top:${u.y * scale}px;width:${u.width * scale}px;height:${u.height * scale}px;--cw:${(u.width / GRID_COLS) * scale}px;--rh:${(u.height / GRID_ROWS) * scale}px"></div>
      <div class="bd-page-foot" style="left:${u.x * scale}px;right:${u.x * scale}px;bottom:${18 * scale}px"><span data-opt="footer">${esc([effective().footerText, 'PixelPrint'].filter(Boolean).join(' · '))}</span><span></span></div>
      <div class="bd-page-tools"><span>Continues "${esc(t.title)}" <small class="bd-paper">drag visuals into the free space</small></span></div>`;
    const grid = el.querySelector<HTMLElement>('.bd-grid')!;
    const box = Object.assign(document.createElement('div'), { className: 'bd-auto' });
    box.innerHTML = `<div class="bd-auto-head"><b>${esc(t.title)} (continued)</b><span>${esc(partLabel(t, part))}</span></div><div class="bd-block-body"></div>`;
    position(box, { col: b.col, span: b.span, row: 0, rows: GRID_ROWS }, GAP_PT / 2);
    grid.appendChild(box);
    const body = box.querySelector<HTMLElement>('.bd-block-body')!;
    if (part?.slice) {
      const fill = () => later(el, () => fillPart(body, t, part, t.title));
      relazy.set(el, () => {
        body.replaceChildren();
        fill();
      });
      fill();
    } else fillPart(body, t, part, t.title);
    // the page as it would be: the table's column held, nothing else on it (none beside a full-width table:
    // only "Dashboard layout" can be dropped there, and it goes on a page of its own)
    const page = GRID_COLS - b.span > 0 ? virtualBeside(b, k) : undefined;
    grid.addEventListener('dragover', (e) => {
      if (!dragging || (!page && dragging.kind !== 'layout')) return;
      e.preventDefault();
      if (e.dataTransfer) e.dataTransfer.dropEffect = 'copy';
      if (dragging.kind === 'layout' || !page) return layoutGhost(grid, false);
      const size = fitSide(b, defaultSize(dragging.kind, dragging.kind === 'sheet' ? host.defaultShow(dragging.key) : 'tableau'));
      const at = cellAt(grid, e.clientX, e.clientY, size.span, size.rows);
      const spot = fits(page, at) ? at : nearestFree(page, size.span, size.rows, at.col, at.row);
      showGhost(grid, spot ?? at, !!spot);
    });
    grid.addEventListener('dragleave', (e) => {
      if (!grid.contains(e.relatedTarget as Node)) grid.querySelectorAll('.bd-ghost').forEach((g) => g.remove());
    });
    grid.addEventListener('drop', (e) => {
      if (!dragging || (!page && dragging.kind !== 'layout')) return;
      e.preventDefault();
      if (dragging.kind === 'layout') {
        // the table's page and the pages it runs on stay together: the dashboard goes after them
        grid.querySelectorAll('.bd-ghost').forEach((g) => g.remove());
        dragging = undefined;
        root.classList.remove('dragging');
        return addDashboardLayout(findBlock(b.id)?.page);
      }
      if (!page) return;
      const block = newBlock(dragging.key, dragging.kind);
      const size = fitSide(b, block);
      const at = cellAt(grid, e.clientX, e.clientY, size.span, size.rows);
      const spot = fits(page, at) ? at : (nearestFree(page, size.span, size.rows, at.col, at.row) ?? nearestFree(page, size.span, Math.min(8, size.rows), at.col, at.row));
      grid.querySelectorAll('.bd-ghost').forEach((g) => g.remove());
      dragging = undefined;
      root.classList.remove('dragging');
      if (!spot) return flash(grid, 'There is no room beside the table here.');
      place(pageBeside(b, k), { ...block, ...spot });
    });
    return el;
  };

  /** A continued page before it is the report's: the table's column held, nothing else on it. */
  const virtualBeside = (b: LayoutBlock, part: number): LayoutPage => ({ id: '', blocks: [], continues: { block: b.id, part, col: b.col, span: b.span } });
  /** A visual's size, narrowed to the widest free side of the table's column. */
  const fitSide = (b: LayoutBlock, size: { span: number; rows: number }) => ({ span: Math.max(1, Math.min(size.span, Math.max(b.col, GRID_COLS - b.col - b.span))), rows: size.rows });

  /**
   * A table longer than its box flows on: pages right after its page, in the visual's column, as the exports
   * make them (the same split). A page the person put visuals on is the report's own page (the table keeps
   * its column there); the others follow the table by themselves.
   */
  const drawAutoPages = () => {
    const top = stage.scrollTop;
    // every visual drawn: the pages are their real height again
    if (!pagesEl.querySelector('.bd-block .bd-loading')) releaseHeight();
    // nothing the automatic pages are drawn from changed since they were drawn (another visual was redrawn): they stay
    const sig = autoInputs();
    if (sig === autoDrawn) {
      // as drawn again: no drop marker or note left on them, and their table rows built once they come near
      // the view (a page out of view holds none)
      pagesEl.querySelectorAll('.bd-page.auto .bd-ghost, .bd-page.auto .bd-flash').forEach((x) => x.remove());
      pagesEl.querySelectorAll('.bd-page.auto, .bd-held').forEach((el) => relazy.get(el)?.());
      stage.scrollTop = top;
      return;
    }
    autoDrawn = sig;
    pagesEl.querySelectorAll('.bd-page.auto').forEach((x) => x.remove());
    const elOf = (p: LayoutPage) => pagesEl.querySelector<HTMLElement>(`.bd-page[data-page="${p.id}"]`);
    const follow = (page: LayoutPage, after: HTMLElement): HTMLElement => {
      for (const b of [...page.blocks].sort((a, c) => a.row - c.row || a.col - c.col)) {
        const t = tables.get(b.id);
        const parts = t ? partsOf(t) : [];
        for (let k = 1; k <= parts.length || contOf(b.id, k); k++) {
          const own = contOf(b.id, k);
          if (!own) {
            const el = autoPage(b, t!, parts[k - 1], k);
            after.after(el);
            after = el;
            continue;
          }
          const el = elOf(own);
          if (!el) continue;
          const held = el.querySelector<HTMLElement>('.bd-held');
          if (held) {
            held.querySelector('.bd-auto-head span')!.textContent = t && parts[k - 1] ? partLabel(t, parts[k - 1]) : '';
            const body = held.querySelector<HTMLElement>('.bd-block-body')!;
            const part = parts[k - 1];
            if (t && part?.slice) {
              const again = () => {
                body.replaceChildren();
                later(held, () => fillPart(body, t, part, titleOf(b)));
              };
              relazy.set(held, again);
              again();
            } else {
              relazy.delete(held);
              fillPart(body, t, part, titleOf(b));
            }
          }
          after.after(el);
          after = follow(own, el);
        }
      }
      return after;
    };
    for (const page of layout.pages) {
      const el = page.continues ? undefined : elOf(page);
      if (el) follow(page, el);
    }
    // page numbers count the automatic pages (and the cover and contents), as the exports do
    const all = [...pagesEl.querySelectorAll<HTMLElement>('.bd-page')];
    all.forEach((pg, i) => {
      const n = pg.querySelector<HTMLElement>('.bd-page-foot span:last-child');
      if (n) n.textContent = `Page ${i + 1} of ${all.length}`;
    });
    stage.scrollTop = top;
  };

  /** What the automatic pages (and the tables' columns on pages beside them) were last drawn from ('' after a redraw). */
  let autoDrawn = '';
  /** An automatic page (or a table's column beside it) whose rows are drawn lazily: back to waiting for the view, as when it is drawn. */
  const relazy = new WeakMap<Element, () => void>();
  /** Each drawn table's number (a table drawn again is a new entry, never changed in place). */
  const tableIds = new WeakMap<object, number>();
  let tableSeq = 0;
  /** Everything the automatic pages are drawn from: the same string, the same pages. */
  const autoInputs = (): string => {
    const eff = effective();
    const idOf = (t: object) => tableIds.get(t) ?? (tableIds.set(t, ++tableSeq), tableSeq);
    return JSON.stringify([
      scale, geo.width, geo.height, geo.usable, framePad(), extraPages(), eff.title, eff.footerText, eff.watermark, brand().color, eff.theme, host.dashboard,
      // a visual only matters here with a table drawn, or pages beside its table (where it is decides where they go)
      layout.pages.map((p) => [
        p.id,
        p.continues ?? null,
        p.blocks.map((b) => (tables.has(b.id) || layout.pages.some((x) => x.continues?.block === b.id) ? [b.id, b.col, b.row, b.span, b.rows, titleOf(b), tables.has(b.id) ? idOf(tables.get(b.id)!) : 0] : b.id)),
      ]),
    ]);
  };

  // ---------------------------------------------------------------- the report's options

  /** The report's options with the workbook's where it has none of its own. */
  const effective = (): Required<ReportOptions> => {
    const own = host.options();
    const fb = host.fallback();
    const out = { ...fb } as Record<string, unknown>;
    for (const [k, v] of Object.entries(own)) {
      // an empty title or colour means "the workbook's"; an empty subtitle, footer, note, watermark or logo is the report's own choice
      if (v === undefined || (v === '' && (k === 'title' || k === 'brandColor'))) continue;
      out[k] = v;
    }
    return out as Required<ReportOptions>;
  };
  const brand = () => ({ color: effective().brandColor, logo: effective().logo });
  /** "A4 · Landscape · 297 × 210 mm": what the page is on paper (the screen shows it zoomed). */
  const paperLabel = () => {
    const { pageSize } = host.page();
    const mm = (pt: number) => Math.round((pt / 72) * 25.4);
    const name = pageSize === 'LETTER' ? 'Letter' : pageSize === 'LEGAL' ? 'Legal' : 'A4';
    return `${name} · ${geo.landscape ? 'Landscape' : 'Portrait'} · ${mm(geo.width)} × ${mm(geo.height)} mm`;
  };
  /** Pages before page 1: the cover and the contents. */
  const extraPages = () => (effective().coverPage ? 1 : 0) + (effective().contents ? 1 : 0);
  /** The watermark over a page (on top of its visuals); `front`: the cover or contents page. */
  const watermarkHtml = (front = false) => {
    if (front && effective().watermarkSkipFront) return '';
    const wm = effective().watermark.trim();
    return wm ? `<div class="bd-watermark" style="font-size:calc(80px * var(--s));color:${brand().color}">${esc(wm)}</div>` : '';
  };
  let optTimer = 0;
  /** A change to the options: saved (a moment later for typing), and the pages' texts updated in place. */
  const setOption = (patch: ReportOptions, redraw: boolean) => {
    host.setOptions({ ...host.options(), ...patch });
    const eff = effective();
    if (redraw) return draw();
    pagesEl.querySelectorAll<HTMLElement>('[data-opt="title"]').forEach((el) => el !== document.activeElement && (el.textContent = eff.title));
    pagesEl.querySelectorAll<HTMLElement>('[data-opt="footer"]').forEach((el) => (el.textContent = [eff.footerText, 'PixelPrint'].filter(Boolean).join(' · ')));
    pagesEl.querySelectorAll<HTMLElement>('[data-opt="subtitle"]').forEach((el) => el !== document.activeElement && (el.textContent = eff.subtitle));
    pagesEl.querySelectorAll<HTMLElement>('[data-opt="note"]').forEach((el) => el !== document.activeElement && (el.innerText = eff.coverNote));
    // the panel's fields follow edits made on the cover (and the other way round)
    for (const [k, v] of Object.entries(patch) as Array<[keyof ReportOptions, unknown]>) {
      const f = inspector.querySelector<HTMLInputElement | HTMLTextAreaElement>(`[data-o="${k}"]`);
      if (f && f !== document.activeElement && typeof v === 'string') f.value = v;
    }
    clearTimeout(optTimer);
    optTimer = window.setTimeout(() => {
      // the watermark on every page: added, changed or taken away
      const text = eff.watermark.trim();
      pagesEl.querySelectorAll<HTMLElement>('.bd-page').forEach((pg) => {
        const wm = pg.querySelector<HTMLElement>('.bd-watermark');
        const front = pg.classList.contains('bd-cover') || pg.classList.contains('bd-contents');
        if (!text || (front && eff.watermarkSkipFront)) wm?.remove();
        else if (wm) wm.textContent = text;
        else pg.insertAdjacentHTML('beforeend', watermarkHtml(front));
      });
    }, 200);
  };

  /** The cover page, as the exports draw it: brand bar, logo, title, subtitle, note, date. Its texts are edited in place. */
  const drawCover = (eff: Required<ReportOptions>): HTMLElement => {
    const el = document.createElement('section');
    el.className = 'bd-page bd-cover';
    el.style.width = `${geo.width * scale}px`;
    el.style.height = `${geo.height * scale}px`;
    const u = geo.usable;
    const b = brand();
    const logo = b.logo ? `<img class="bd-cover-logo" alt="" src="${b.logo}" />` : `<span class="bd-cover-mark" style="background:${b.color}">${ICON.chart}</span>`;
    el.innerHTML = `
      ${watermarkHtml(true)}
      <div class="bd-cover-body" style="left:${u.x * scale}px;top:${u.y * scale}px;width:${u.width * scale}px">
        <div class="bd-cover-bar" style="background:${b.color}"></div>
        ${logo}
        <div class="bd-cover-title" contenteditable="true" spellcheck="true" data-opt="title" data-placeholder="Report title" style="color:${b.color}">${esc(eff.title)}</div>
        <div class="bd-cover-sub" contenteditable="true" spellcheck="true" data-opt="subtitle" data-placeholder="Subtitle (optional)">${esc(eff.subtitle)}</div>
        <div class="bd-cover-note" contenteditable="true" spellcheck="true" data-opt="note" data-placeholder="A note (optional): who it's for, the period …"></div>
        <div class="bd-cover-rule"></div>
        <div class="bd-cover-meta">Generated (the date of the export)<br />PixelPrint</div>
      </div>
      <div class="bd-page-tools"><span>Cover page</span><button type="button" class="bd-del-page" title="No cover page">${ICON.trash}</button></div>`;
    el.querySelector<HTMLElement>('[data-opt="note"]')!.innerText = eff.coverNote;
    const one = (sel: string, key: 'title' | 'subtitle') => {
      const f = el.querySelector<HTMLElement>(sel)!;
      f.addEventListener('keydown', (e) => e.key === 'Enter' && (e.preventDefault(), f.blur()));
      f.addEventListener('input', () => setOption({ [key]: f.innerText.replace(/\s+/g, ' ').trim() }, false));
    };
    one('[data-opt="title"]', 'title');
    one('[data-opt="subtitle"]', 'subtitle');
    const note = el.querySelector<HTMLElement>('[data-opt="note"]')!;
    note.addEventListener('input', () => setOption({ coverNote: note.innerText.replace(/\n$/, '') }, false));
    el.querySelectorAll('[contenteditable]').forEach((f) =>
      f.addEventListener('focus', () => {
        selected = undefined;
        pagesEl.querySelectorAll('.bd-block.sel').forEach((x) => x.classList.remove('sel'));
        drawInspector();
      }),
    );
    el.querySelector('.bd-del-page')!.addEventListener('click', () => setOption({ coverPage: false }, true));
    return el;
  };

  /** The contents page, made at export: every visual's heading and its page. */
  const drawContents = (eff: Required<ReportOptions>): HTMLElement => {
    const el = document.createElement('section');
    el.className = 'bd-page bd-contents';
    el.style.width = `${geo.width * scale}px`;
    el.style.height = `${geo.height * scale}px`;
    const u = geo.usable;
    const first = (eff.coverPage ? 1 : 0) + 2;
    const rows = layout.pages.flatMap((p, i) =>
      [...p.blocks].sort((a, b) => a.row - b.row || a.col - b.col).filter((b) => b.source.kind !== 'text').map((b) => `<li><span>${esc(titleOf(b))}</span><i></i><b>${i + first}</b></li>`),
    );
    el.innerHTML = `
      ${watermarkHtml(true)}
      <div class="bd-page-head" style="left:${u.x * scale}px;right:${u.x * scale}px;top:${18 * scale}px"><b data-opt="title">${esc(eff.title)}</b><span>${esc(host.dashboard)}</span></div>
      <div class="bd-contents-body" style="left:${u.x * scale}px;top:${u.y * scale}px;width:${u.width * scale}px">
        <h3 style="color:${brand().color}">Contents</h3>
        <ol>${rows.join('') || '<li class="bd-muted">Add visuals: they are listed here with their page.</li>'}</ol>
      </div>
      <div class="bd-page-tools"><span>Contents (made when you export)</span><button type="button" class="bd-del-page" title="No contents page">${ICON.trash}</button></div>`;
    el.querySelector('.bd-del-page')!.addEventListener('click', () => setOption({ contents: false }, true));
    return el;
  };

  /**
   * "Listed in the report": the filters and parameters printed under "Filters applied" and
   * "Parameters", with their labels. A workbook setting (every report on this dashboard).
   */
  const drawListing = async (el: HTMLElement) => {
    let l: Listing;
    try {
      l = await host.listing!();
    } catch (err) {
      el.innerHTML = `<small class="bd-note bd-warn">Couldn't read the dashboard's filters: ${esc(err instanceof Error ? err.message : String(err))}</small>`;
      return;
    }
    if (!el.isConnected) return;
    const summary = el.closest('details')?.querySelector('summary small');
    const shownF = l.filters.filter((f) => f.show).length;
    const shownP = l.parameters.filter((p) => p.show).length;
    if (summary) summary.textContent = `${shownF} filter${shownF === 1 ? '' : 's'} · ${shownP} parameter${shownP === 1 ? '' : 's'}`;
    const row = (kind: 'f' | 'p', i: number, name: string, label: string, show: boolean, hint: string) => `
      <div class="bd-lrow${show ? '' : ' off'}">
        <label class="bd-check"><input type="checkbox" data-${kind}="${i}" ${show ? 'checked' : ''} /><span><b>${esc(name)}</b><small>${esc(hint)}</small></span></label>
        <input type="text" data-${kind}l="${i}" maxlength="80" value="${esc(label)}" placeholder="Label: ${esc(name)}" aria-label="Label for ${esc(name)} in the report" ${show ? '' : 'hidden'} />
      </div>`;
    el.innerHTML = `
      <p class="bd-note">What every report on this dashboard prints under "Filters applied" and "Parameters". Hidden filters still filter the data, they just aren't printed.</p>
      <div class="bd-lhead">Filters</div>
      ${l.filters.length ? l.filters.map((f, i) => row('f', i, f.field, f.label, f.show, f.sheets.length ? `Filters ${f.sheets.join(', ')}` : '')).join('') : '<small class="bd-note">No filters on this dashboard.</small>'}
      ${l.filters.length ? `<label class="bd-check small"><input type="checkbox" data-k="showall" ${l.showAll ? 'checked' : ''} /><span><b>Also list filters set to "All"</b></span></label>` : ''}
      <div class="bd-lhead">Parameters</div>
      ${l.parameters.length ? `${l.parameters.map((p, i) => row('p', i, p.name, p.label, p.show, `Now: ${p.value}`)).join('')}<small class="bd-note">Tableau gives every parameter in the workbook: switch on only the ones that matter here.</small>` : '<small class="bd-note">No parameters on this dashboard.</small>'}
      <small class="bd-note bd-lstate" aria-live="polite"></small>`;
    const state = el.querySelector<HTMLElement>('.bd-lstate')!;
    let timer = 0;
    const store = (soon = false) => {
      clearTimeout(timer);
      const go = async () => {
        state.textContent = 'Saving to the workbook…';
        try {
          await host.setListing!(l);
          state.textContent = 'Saved in the workbook. Save the workbook in Tableau to keep it.';
        } catch (err) {
          state.textContent = `Not saved: ${err instanceof Error ? err.message : String(err)}`;
        }
        const f = l.filters.filter((x) => x.show).length;
        const p = l.parameters.filter((x) => x.show).length;
        if (summary) summary.textContent = `${f} filter${f === 1 ? '' : 's'} · ${p} parameter${p === 1 ? '' : 's'}`;
      };
      if (soon) timer = window.setTimeout(() => void go(), 600);
      else void go();
    };
    const wire = (kind: 'f' | 'p', list: Array<{ show: boolean; label: string }>) => {
      el.querySelectorAll<HTMLInputElement>(`[data-${kind}]`).forEach((box) =>
        box.addEventListener('change', () => {
          const item = list[Number(box.getAttribute(`data-${kind}`))];
          item.show = box.checked;
          const r = box.closest<HTMLElement>('.bd-lrow')!;
          r.classList.toggle('off', !box.checked);
          r.querySelector<HTMLInputElement>('input[type="text"]')!.hidden = !box.checked;
          store();
        }),
      );
      el.querySelectorAll<HTMLInputElement>(`[data-${kind}l]`).forEach((input) =>
        input.addEventListener('input', () => {
          list[Number(input.getAttribute(`data-${kind}l`))].label = input.value;
          store(true);
        }),
      );
    };
    wire('f', l.filters);
    wire('p', l.parameters);
    el.querySelector<HTMLInputElement>('[data-k="showall"]')?.addEventListener('change', (e) => {
      l.showAll = (e.target as HTMLInputElement).checked;
      store();
    });
  };

  /** The report style (preset) the options match, if any. */
  const currentPreset = (): ReportPresetId | null => {
    const e = effective();
    return matchPreset({ theme: e.theme, negatives: e.negatives, negativeRed: !!e.negativeRed, zeroDash: !!e.zeroDash, accountingTotals: !!e.accountingTotals, coverPage: !!e.coverPage, contents: !!e.contents, orientation: 'auto' });
  };
  const presetName = () => {
    const id = currentPreset();
    return id ? REPORT_PRESETS[id].name : 'Your own mix';
  };
  const presetSets = () => {
    const id = currentPreset();
    return id ? `Sets: ${REPORT_PRESETS[id].sets}.` : 'Pick a style to set the table look, numbers, cover and contents at once. You can change any of them after.';
  };

  /** Nothing selected: the report's page and its "Report and pages" options. */
  /** The report's sections the person opened. */
  const openReport = new Set<string>(['page']);
  const drawReportInspector = () => {
    const { pageSize, orientation } = host.page();
    const count = layout.pages.reduce((n, p) => n + p.blocks.length, 0);
    const own = host.options();
    const fb = host.fallback();
    const eff = effective();
    const sec = (id: string, title: string, summary: string, body: string) =>
      `<details class="bd-sec-box" data-sec="${id}" ${openReport.has(id) ? 'open' : ''}><summary><b>${title}</b><small>${esc(summary)}</small></summary><div class="bd-sec-body">${body}</div></details>`;
    const sheetBlocks = layout.pages.flatMap((p) => p.blocks).filter((b) => b.source.kind === 'sheet');
    const nf = (eff.filters ?? []).length;
    const front = [eff.coverPage && 'cover', eff.contents && 'contents'].filter(Boolean).join(' and ');
    inspector.innerHTML = `
      <div class="bd-side-head"><h2>Report</h2><p>${layout.pages.length} page${layout.pages.length === 1 ? '' : 's'} · ${count} visual${count === 1 ? '' : 's'}</p></div>
      ${sec('page', 'Report layout', `${paperLabel().split(' · ').slice(0, 2).join(' · ')}`, `
        <label class="bd-f"><span>Page size</span><select data-k="size"><option value="A4">A4</option><option value="LETTER">Letter</option><option value="LEGAL">Legal</option></select></label>
        <label class="bd-f"><span>Orientation</span><select data-k="orient"><option value="landscape">Landscape</option><option value="portrait">Portrait</option></select></label>
        <small class="bd-note">Every export uses this page: PDF and Word pages, PowerPoint slides and Excel's printed pages come out this size and orientation.</small>`)}
      ${sec('titles', 'Title, cover and contents', [eff.title, front && `with ${front}`].filter(Boolean).join(' · '), `
        <label class="bd-f"><span>Title</span><input type="text" data-o="title" maxlength="160" placeholder="${esc(fb.title)}" /></label>
        <label class="bd-f"><span>Subtitle</span><input type="text" data-o="subtitle" maxlength="200" placeholder="Optional, for example: For internal use" /></label>
        <label class="bd-f"><span>Footer text</span><input type="text" data-o="footerText" maxlength="200" placeholder="Optional, for example: Confidential" /></label>
        <label class="bd-check"><input type="checkbox" data-o="coverPage" /> <span><b>Cover page</b><small>Logo, title, subtitle, note and date, first</small></span></label>
        <label class="bd-f" data-k="note-field"><span>Cover note</span><textarea data-o="coverNote" rows="3" placeholder="Optional, several lines: who it's for, the period …"></textarea></label>
        <label class="bd-check"><input type="checkbox" data-o="contents" /> <span><b>Table of contents</b><small>Every visual and its page, after the cover</small></span></label>
        <label class="bd-check small" data-k="groups-field"><input type="checkbox" data-o="contentsGroups" /> <span><b>List each group in the contents</b><small>A table grouped by a column: each group and its page, under the table</small></span></label>`)}
      ${sec('watermark', 'Watermark', eff.watermark.trim() || 'None', `
        <label class="bd-f"><span>Text</span><span class="bd-color"><input type="text" data-o="watermark" maxlength="40" placeholder="None, for example: DRAFT" /><button type="button" class="bd-link" data-k="wm-clear">Clear</button></span></label>
        <label class="bd-check"><input type="checkbox" data-o="watermarkSkipFront" /> <span><b>Not on the cover and contents</b><small>The watermark only on the report's pages</small></span></label>`)}
      ${sec('preset', 'Report style', presetName(), `
        <label class="bd-f"><span>Start from</span><select data-k="preset"><option value="">Your own mix</option>${(Object.keys(REPORT_PRESETS) as ReportPresetId[]).map((id) => `<option value="${id}">${esc(REPORT_PRESETS[id].name)}: ${esc(REPORT_PRESETS[id].useFor)}</option>`).join('')}</select></label>
        <small class="bd-note">${esc(presetSets())}</small>`)}
      ${sec('brand', 'Branding', eff.logo ? 'Your logo and colour' : 'Colour and look', `
        <div class="bd-f"><span>Logo</span><div class="bd-logo">${eff.logo ? `<img alt="Logo" src="${eff.logo}" />` : "<em>PixelPrint's mark</em>"}<label class="bd-btn">Choose…<input type="file" accept="image/png,image/jpeg,image/gif,image/webp,image/svg+xml" data-k="logo" hidden /></label>${eff.logo ? '<button type="button" class="bd-link" data-k="logo-off">Remove</button>' : ''}</div></div>
        <label class="bd-f"><span>Brand colour</span><span class="bd-color"><input type="color" data-k="color" /><button type="button" class="bd-link" data-k="color-reset">Workbook's</button></span></label>
        <label class="bd-f"><span>Tables look</span><select data-k="theme">${Object.values(THEMES).map((t) => `<option value="${t.id}">${esc(t.name)}: ${esc(t.description)}</option>`).join('')}</select></label>
        <label class="bd-check small"><input type="checkbox" data-o="blockBorders" /> <span><b>Borders around visuals</b><small>A light line with rounded corners, in every export</small></span></label>
        <small class="bd-note">Titles, headings, table headers and the cover use the brand colour.</small>`)}
      ${sec('numbers', 'Numbers', eff.negatives === 'brackets' ? 'Negatives in brackets' : eff.negatives === 'minus' ? 'Negatives with a minus' : 'As in Tableau', `
        <label class="bd-f"><span>Negative numbers</span><select data-k="negatives"><option value="tableau">As Tableau shows them</option><option value="brackets">In brackets (1,234)</option><option value="minus">With a minus -1,234</option></select></label>
        <label class="bd-check small"><input type="checkbox" data-o="negativeRed" /> <span><b>Negatives in red</b></span></label>
        <label class="bd-check small"><input type="checkbox" data-o="zeroDash" /> <span><b>Zero as "–"</b><small>As accountants write it</small></span></label>
        <label class="bd-check small"><input type="checkbox" data-o="accountingTotals" /> <span><b>Double rule under the total</b></span></label>`)}
      ${sec('filters', 'Filters', nf ? `${nf} filter${nf === 1 ? '' : 's'}` : 'Every row', `
        <p class="bd-note">The report's filters apply to every visual with that field, on top of the dashboard's own filters. A visual can have its own instead (select it).</p>
        <div class="bd-rf"></div>`)}
      ${host.listing ? sec('listed', 'Listed in the report', '…', '<div class="bd-listed"><small class="bd-note">Reading the dashboard…</small></div>') : ''}
      <p class="bd-note">Saved with this report. Empty fields use the workbook's settings.</p>
      <div class="bd-tips">
        <p><b>Move</b> a visual by its heading, <b>resize</b> it from its corner. It snaps to the grid and never covers another one.</p>
        <p><b>Arrow keys</b> move the selected visual, <b>Shift + arrows</b> resize it, <b>Delete</b> removes it.</p>
      </div>`;
    inspector.querySelectorAll<HTMLDetailsElement>('details[data-sec]').forEach((d) => d.addEventListener('toggle', () => (d.open ? openReport.add(d.dataset.sec!) : openReport.delete(d.dataset.sec!))));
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
    const field = <T extends HTMLInputElement | HTMLTextAreaElement>(k: keyof ReportOptions) => inspector.querySelector<T>(`[data-o="${k}"]`)!;
    for (const k of ['title', 'subtitle', 'footerText', 'coverNote', 'watermark'] as const) {
      const f = field(k);
      f.value = own[k] ?? (k === 'title' ? '' : fb[k]);
      f.addEventListener('input', () => setOption({ [k]: f.value }, false));
    }
    for (const k of ['coverPage', 'contents', 'contentsGroups', 'watermarkSkipFront'] as const) {
      const box = field<HTMLInputElement>(k);
      box.checked = eff[k];
      box.addEventListener('change', () => setOption({ [k]: box.checked }, true));
    }
    // the numbers' look: shown on the tables on the pages, as the exports write them
    for (const k of ['negativeRed', 'zeroDash', 'accountingTotals', 'blockBorders'] as const) {
      const box = field<HTMLInputElement>(k);
      box.checked = !!eff[k];
      box.addEventListener('change', () => setOption({ [k]: box.checked }, true));
    }
    inspector.querySelector<HTMLElement>('[data-k="note-field"]')!.hidden = !eff.coverPage;
    inspector.querySelector<HTMLElement>('[data-k="groups-field"]')!.hidden = !eff.contents;
    inspector.querySelector('[data-k="wm-clear"]')!.addEventListener('click', () => {
      field('watermark').value = '';
      setOption({ watermark: '' }, true);
    });
    // a report style (preset): several settings at once; "your own mix" once any differs
    const preset = inspector.querySelector<HTMLSelectElement>('[data-k="preset"]')!;
    preset.value = currentPreset() ?? '';
    preset.addEventListener('change', () => {
      const id = preset.value as ReportPresetId | '';
      if (!id) return;
      const { theme, negatives, negativeRed, zeroDash, accountingTotals, coverPage, contents } = REPORT_PRESETS[id].settings;
      setOption({ theme, negatives, negativeRed, zeroDash, accountingTotals, coverPage, contents }, true);
    });
    // branding
    const color = inspector.querySelector<HTMLInputElement>('[data-k="color"]')!;
    color.value = eff.brandColor.toLowerCase();
    color.addEventListener('change', () => setOption({ brandColor: color.value.toUpperCase() }, true));
    inspector.querySelector('[data-k="color-reset"]')!.addEventListener('click', () => setOption({ brandColor: undefined }, true));
    const theme = inspector.querySelector<HTMLSelectElement>('[data-k="theme"]')!;
    theme.value = eff.theme;
    theme.addEventListener('change', () => setOption({ theme: theme.value as ReportThemeId }, true));
    const negatives = inspector.querySelector<HTMLSelectElement>('[data-k="negatives"]')!;
    negatives.value = eff.negatives;
    negatives.addEventListener('change', () => setOption({ negatives: negatives.value as Required<ReportOptions>['negatives'] }, true));
    const logo = inspector.querySelector<HTMLInputElement>('[data-k="logo"]')!;
    logo.addEventListener('change', async () => {
      const file = logo.files?.[0];
      logo.value = '';
      if (!file) return;
      try {
        setOption({ logo: (await shrinkLogo(file)).dataUrl }, true);
      } catch (err) {
        flashInspector(`Couldn't use that image: ${err instanceof Error ? err.message : String(err)}`);
      }
    });
    inspector.querySelector('[data-k="logo-off"]')?.addEventListener('click', () => setOption({ logo: '' }, true));
    // filters
    const listedEl = inspector.querySelector<HTMLElement>('.bd-listed');
    if (listedEl) void drawListing(listedEl);
    const rf = inspector.querySelector<HTMLElement>('.bd-rf')!;
    rf.innerHTML = '<p class="bd-note">Reading the visuals…</p>';
    void host.fields(sheetBlocks).then((fields) => {
      if (!rf.isConnected) return;
      rf.replaceChildren(
        filterPanel({
          filters: eff.filters ?? [],
          fields,
          visuals: new Set(sheetBlocks.map((b) => (b.source as { sheet: string }).sheet)).size,
          empty: sheetBlocks.length ? 'No filters: every visual shows all the rows the dashboard gives it.' : 'Add visuals to the pages first.',
          onChange: (filters) => setOption({ filters }, true),
        }),
      );
    });
  };
  const flashInspector = (text: string) => {
    const note = Object.assign(document.createElement('p'), { className: 'bd-note bd-warn', textContent: text });
    inspector.prepend(note);
    setTimeout(() => note.remove(), 5000);
  };

  /** The text box's tools: they format the words selected in it (or what is typed next). */
  let textRange: { id: string; range: Range } | undefined;
  const drawTextInspector = (b: LayoutBlock) => {
    const size = b.text?.size ?? 11;
    const tool = (cmd: string, label: string, title: string, value = '') => `<button type="button" class="bd-tool" data-cmd="${cmd}" data-value="${value}" title="${title}" aria-label="${title}">${label}</button>`;
    inspector.innerHTML = `
      <div class="bd-side-head"><h2>Text box</h2><p>${b.span} × ${b.rows} cells</p></div>
      <p class="bd-note">Type in the box on the page, and format it with the bar above the page: select words first; with nothing selected, the style applies to what you type next.</p>
      <button type="button" class="bd-btn danger" data-k="remove">${ICON.trash} Remove from the page</button>`;
    // the format bar, above the page
    ftools.hidden = false;
    ftools.innerHTML = `
      ${tool('bold', '<b>B</b>', 'Bold (Ctrl+B)')}${tool('italic', '<i>I</i>', 'Italic (Ctrl+I)')}${tool('underline', '<u>U</u>', 'Underline (Ctrl+U)')}
      <span class="bd-ft-sep"></span>
      ${tool('insertUnorderedList', ICON.list, 'Bullets')}
      <span class="bd-ft-sep"></span>
      ${tool('justifyLeft', ICON.alignLeft, 'Align left')}${tool('justifyCenter', ICON.alignCenter, 'Centre')}${tool('justifyRight', ICON.alignRight, 'Align right')}
      <span class="bd-ft-sep"></span>
      <select data-k="size" title="Text size" aria-label="Text size">${[8, 9, 10, 11, 12, 14, 16, 18, 20, 24, 28, 32, 40, 48].map((n) => `<option value="${n}"${n === size ? ' selected' : ''}>${n} pt</option>`).join('')}</select>
      <span class="bd-ft-sep"></span>
      <span class="bd-colors">${['#1F2933', '#0B2A4A', '#2F80ED', '#1D7A45', '#C0362C', '#D35230', '#7B8794'].map((c) => `<button type="button" class="bd-swatch" data-color="${c}" style="background:${c}" title="${c}" aria-label="Colour ${c}"></button>`).join('')}<input type="color" data-k="color" value="#1f2933" title="Another colour" aria-label="Another colour" /></span>`;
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
    ftools.querySelectorAll<HTMLButtonElement>('[data-cmd], .bd-swatch').forEach((btn) => btn.addEventListener('mousedown', (e) => e.preventDefault()));
    ftools.querySelectorAll<HTMLButtonElement>('[data-cmd]').forEach((btn) => btn.addEventListener('click', () => apply(btn.dataset.cmd!)));
    ftools.querySelectorAll<HTMLButtonElement>('.bd-swatch').forEach((btn) => btn.addEventListener('click', () => apply('foreColor', btn.dataset.color)));
    ftools.querySelector<HTMLInputElement>('[data-k="color"]')!.addEventListener('change', (e) => apply('foreColor', (e.target as HTMLInputElement).value));
    ftools.querySelector<HTMLSelectElement>('[data-k="size"]')!.addEventListener('change', (e) => {
      const n = Number((e.target as HTMLSelectElement).value) || 11;
      const ed = editor();
      b.text = ed ? htmlToText(ed, n) : { ...(b.text ?? emptyText()), size: n };
      if (ed) ed.style.fontSize = `calc(${n}px * var(--s))`;
      changed();
    });
    inspector.querySelector('[data-k="remove"]')!.addEventListener('click', () => removeBlock(b.id));
  };

  /** A table drawn into a block (it arrives a moment later): scaled down until it fits the block. */
  const fitTableIn = (body: HTMLElement) => {
    const fit = () => {
      const table = body.querySelector<HTMLElement>('table');
      if (!table) return false;
      table.style.transform = '';
      table.style.maxWidth = 'none';
      // the room right and below of where the table starts in the block
      const b = body.getBoundingClientRect();
      const t = table.getBoundingClientRect();
      const k = Math.min(1, (b.right - t.left - 3) / table.scrollWidth, (b.bottom - t.top - 3) / table.scrollHeight);
      table.style.transformOrigin = 'top left';
      table.style.transform = k < 1 ? `scale(${Math.max(0.35, k)})` : '';
      return true;
    };
    if (fit()) return;
    const watch = new MutationObserver(() => fit() && watch.disconnect());
    watch.observe(body, { childList: true, subtree: true });
  };

  // ---------------------------------------------------------------- the report's name

  /**
   * Ask for a report name (Save as…, Rename): checked against the other saved reports as it's
   * typed, then `run` with it. Resolves with the name once `run` succeeded, undefined if cancelled.
   */
  const askName = (o: { title: string; text: string; value: string; action: string; own?: string; copyOf?: string; run(name: string): Promise<void> }): Promise<string | undefined> =>
    new Promise((resolve) => {
      const m = document.createElement('div');
      m.className = 'bd-modal';
      m.innerHTML = `
        <form class="bd-dialog bd-name-dialog" role="dialog" aria-modal="true" aria-labelledby="bd-name-title" novalidate>
          <h3 id="bd-name-title">${esc(o.title)}</h3>
          <p>${esc(o.text)}</p>
          <label class="bd-f"><span>Report name</span><input type="text" maxlength="120" autocomplete="off" spellcheck="false" /></label>
          <p class="bd-name-error" role="alert" hidden></p>
          <div class="bd-dialog-actions">
            <button type="button" class="bd-btn" data-a="cancel">Cancel</button>
            <button type="submit" class="bd-btn primary">${esc(o.action)}</button>
          </div>
        </form>`;
      const form = m.querySelector('form')!;
      const input = m.querySelector('input')!;
      const error = m.querySelector<HTMLElement>('.bd-name-error')!;
      const ok = m.querySelector<HTMLButtonElement>('button[type="submit"]')!;
      const cancel = m.querySelector<HTMLButtonElement>('[data-a="cancel"]')!;
      // Save as…: the open report's own name is taken too (the copy is another report).
      // Compared names → the report's name as written (the message names it)
      const taken = new Map<string, string>(o.copyOf ? [[sameName(o.copyOf), o.copyOf]] : []);
      let running = false;
      const clean = () => input.value.replace(/\s+/g, ' ').trim();
      const check = () => {
        const name = clean();
        const other = name ? taken.get(sameName(name)) : undefined;
        const why = other ? `A report called “${other}” already exists. Choose another name.` : '';
        error.textContent = why;
        error.hidden = !why;
        input.classList.toggle('bad', !!why);
        // Rename to the same name: nothing to do
        ok.disabled = running || !name || !!why || name === o.own;
      };
      let typed = false;
      input.value = o.copyOf ? copyName(o.value, taken.values()) : o.value;
      const finish = (name?: string) => {
        if (running && name === undefined) return; // saving: wait for it
        m.remove();
        document.removeEventListener('keydown', onKey);
        resolve(name);
      };
      const onKey = (e: KeyboardEvent) => e.key === 'Escape' && finish();
      document.addEventListener('keydown', onKey);
      m.addEventListener('click', (e) => e.target === m && finish());
      cancel.addEventListener('click', () => finish());
      input.addEventListener('input', () => {
        typed = true;
        check();
      });
      form.addEventListener('submit', async (e) => {
        e.preventDefault();
        check();
        if (ok.disabled) return;
        const name = clean();
        running = true;
        ok.disabled = cancel.disabled = input.disabled = true;
        ok.textContent = 'Saving…';
        try {
          await o.run(name);
          running = false;
          finish(name);
        } catch (err) {
          running = false;
          ok.textContent = o.action;
          cancel.disabled = input.disabled = false;
          error.textContent = err instanceof Error ? err.message : String(err);
          error.hidden = false;
          input.classList.add('bad');
          ok.disabled = false;
          input.focus();
        }
      });
      document.body.appendChild(m);
      input.focus();
      input.select();
      check();
      void (host.otherNames?.() ?? Promise.resolve([]))
        .then((names) => {
          for (const n of names) taken.set(sameName(n), n);
          // the suggested copy name was taken: the next free one
          if (o.copyOf && !typed && !running && m.isConnected) {
            input.value = copyName(o.value, taken.values());
            input.select();
          }
          if (m.isConnected && !running) check();
        })
        .catch(() => undefined); // no list (the helper isn't running): the store checks when saving
    });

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
  watchers.push(observer);
  draw();

  return {
    destroy() {
      clearInterval(tick);
      clearTimeout(autoTimer);
      clearTimeout(holdTimer);
      watchers.splice(0).forEach((w) => w.disconnect());
      lazy?.disconnect();
      contents.clear();
      tables.clear();
    },
    refreshData() {
      contents.clear();
      draw();
    },
    relayout() {
      draw();
    },
    layout: () => structuredClone(layout),
    saveState: showSave,
    confirmLeave(name) {
      return new Promise((resolve) => {
        const m = document.createElement('div');
        m.className = 'bd-modal';
        m.innerHTML = `
          <div class="bd-dialog" role="alertdialog" aria-modal="true" aria-labelledby="bd-dlg-title">
            <h3 id="bd-dlg-title">Save changes to “${esc(name)}”?</h3>
            <p>Your changes since the last save are lost if you don't save them.</p>
            <div class="bd-dialog-actions">
              <button type="button" class="bd-btn" data-a="cancel">Cancel</button>
              <button type="button" class="bd-btn" data-a="discard">Don't save</button>
              <button type="button" class="bd-btn primary" data-a="save">Save</button>
            </div>
          </div>`;
        const finish = (a: 'save' | 'discard' | 'cancel') => {
          m.remove();
          document.removeEventListener('keydown', onKey);
          resolve(a);
        };
        const onKey = (e: KeyboardEvent) => e.key === 'Escape' && finish('cancel');
        document.addEventListener('keydown', onKey);
        m.addEventListener('click', (e) => e.target === m && finish('cancel'));
        m.querySelectorAll<HTMLButtonElement>('[data-a]').forEach((b) => b.addEventListener('click', () => finish(b.dataset.a as 'save' | 'discard' | 'cancel')));
        document.body.appendChild(m);
        m.querySelector<HTMLButtonElement>('[data-a="save"]')!.focus();
      });
    },
    exported(text) {
      msgEl.hidden = false;
      msgEl.classList.remove('warn', 'wrap');
      msgEl.title = text;
      msgEl.removeAttribute('aria-label');
      msgEl.innerHTML = `${ICON.check}<span>${esc(text)}</span>${host.canSchedule === false ? '' : '<button type="button" class="bd-link" data-act="msg-schedule">Schedule it</button>'}<button type="button" class="bd-link" data-act="msg-saved">See in Saved reports</button>`;
      msgEl.querySelector('[data-act="msg-schedule"]')?.addEventListener('click', () => host.schedule());
      msgEl.querySelector('[data-act="msg-saved"]')!.addEventListener('click', () => host.done());
      void tick;
    },
  };
}
