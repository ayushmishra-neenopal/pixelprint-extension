// PixelPrint entry screens: a landing page that says what the extension does with sign-in on it
// (e-mail → one-time code), then Home with three actions.
// UI ONLY for now: no e-mail is sent and any 6-digit code is accepted; the backend comes later
// (sendCode / verifyCode below are where it plugs in). The Home buttons don't do anything yet.

import './entry.css';

import { esc, logo, svg, type IconName } from './kit';
import { renderSaved, renderScheduleUnavailable, renderSchedules, type ScreenContext } from './screens';
import { canSchedule, SCHEDULE_ONLY_PUBLISHED, SCHEDULE_ONLY_PUBLISHED_SHORT } from './where';
import { relayFeedback } from '../ui/feedback';
import { FORMATS, lastFormat, rememberFormat, type ReportFormat } from '../ui/panelChrome';
import { fetchFile, listReports, ORIENTATIONS, StoreOffline, PAGE_SIZES, sameName, type Orientation, type PageSize, type ReportSetup, type SavedReport } from './store';

const KEY = 'pixelprint.signedIn'; // this browser session only (UI convenience)
const EMAIL = /^[^\s@]+@[^\s@]+\.[^\s@]{2,}$/;
const RESEND_SECONDS = 30;

/** Where the big window opens: Home, or straight at one of its screens. */
export type WindowScreen = 'home' | 'create' | 'schedule' | 'saved';
export type QuickFormat = 'pdf' | 'pptx' | 'xlsx' | 'docx' | 'csv';

/** The extension's area on the dashboard: Tableau lets it resize itself only when floating. */
export interface FrameControl {
  floating(): boolean;
  minimize(on: boolean): Promise<void>;
  /** PixelPrint collapsed to the Export button (floating: the zone shrinks to it; taller with the list of reports), or back */
  exportButton(on: boolean, pick?: boolean): Promise<void>;
  resize(size: 'S' | 'M' | 'L'): Promise<void>;
}

/** The zone as the full toolbar, or collapsed to the dashboard's Export button. */
export type ZoneMode = 'full' | 'button';

/** The dashboard's Export button: up to `max` saved reports, one exported in a click (main.ts keeps them in the workbook). */
export interface ExportButtonControl {
  /** the saved reports the button offers, the first being its default */
  reports(): Array<{ id: string; name: string }>;
  /** how many it can offer */
  max: number;
  /** whether this person can choose it (the workbook open for editing) */
  canChoose(): boolean;
  /** the saved reports of this dashboard, to choose from */
  choices(): Promise<Array<{ id: string; name: string }>>;
  /** keep the choice in the workbook (in this order); throws why not */
  choose(reports: Array<{ id: string; name: string }>): Promise<void>;
  mode(): ZoneMode;
  setMode(mode: ZoneMode): Promise<void>;
  /** export one of them; throws why not (messages while it runs come through relayFeedback) */
  run(format: ReportFormat, id: string): Promise<void>;
}

export interface EntryOptions {
  /**
   * 'zone': the extension's area on the dashboard (landing page and sign-in, then a small
   * "open PixelPrint" card); 'window': the big PixelPrint window opened after sign-in (Home and
   * everything after it).
   */
  mode: 'zone' | 'window';
  /** the dashboard the extension is on, shown in the bar */
  dashboard?: string;
  /** window: who signed in (in the zone) */
  email?: string;
  /** window: "Open the export panel" (no report): hide these screens and show the panel */
  onOpenPanel(): void;
  /** window: a report to build and export: new (saved first) or a saved one. Throws to stay here. */
  onOpenReport?(setup: ReportSetup): Promise<void>;
  /** window: the dashboard's worksheets, in its order (a new report starts with all of them) */
  listSheets?(): string[];
  /** window: the page settings a new report starts from */
  pageDefaults?(): { pageSize: PageSize; orientation: Orientation };
  /** window: the name "Create report" suggests (the Tableau workbook's name + "_pixel_perfect") */
  suggestReportName?(): Promise<{ name: string; from: 'workbook' | 'dashboard' }>;
  /** zone: open the big window, at a screen */
  onOpenWindow?(screen: WindowScreen): void;
  /** zone: PixelPrint's own area on the dashboard (minimize, resize when floating) */
  frame?: FrameControl;
  /** zone: collapse PixelPrint to the dashboard's Export button */
  exportButton?: ExportButtonControl;
  /** window: the screen the window was opened for */
  screen?: WindowScreen;
  /** window: sign out (closes the window; the zone shows the landing page again) */
  onSignOut?(): void;
}

let root: HTMLElement | undefined;
let options: EntryOptions;

/** Show the entry screens. Zone: the landing page, or the "open PixelPrint" card when signed in. Window: Home. */
export function showEntry(opts: EntryOptions): void {
  options = opts;
  root?.remove();
  root = Object.assign(document.createElement('div'), { className: 'pp-entry', id: 'pp-entry' });
  document.body.appendChild(root);
  document.documentElement.classList.add('pe-open');
  if (opts.mode === 'window') {
    const email = opts.email ?? signedIn() ?? '';
    remember(email);
    if (opts.screen === 'saved') showSaved();
    else if (opts.screen === 'schedule') showSchedules();
    else {
      renderHome(email);
      if (opts.screen === 'create') askReportName(); // Create report: name and page, then the visuals
    }
    return;
  }
  // collapsed to the Export button: that alone, for everyone (no sign-in to export the dashboard's report)
  document.documentElement.classList.remove('pe-xb-on');
  if (opts.exportButton?.mode() === 'button' && opts.exportButton.reports().length) return renderExportButton();
  const email = signedIn();
  if (email) renderToolbar(email);
  else renderLanding();
}

/** Window: hide these screens, show the report panel (for a report, or the plain export panel). */
async function openPanelNow(setup?: ReportSetup): Promise<void> {
  if (setup) await options.onOpenReport?.(setup); // throws: stay on this screen (it shows why)
  else options.onOpenPanel();
  root!.querySelector('.pe-modal')?.remove();
  root!.hidden = true;
  document.documentElement.classList.remove('pe-open'); // the panel scrolls again
}

// ---------- window screens after Home ----------

/** What the window's screens share: where to draw and the header with a way back Home. */
function screenContext(): ScreenContext {
  const email = signedIn() ?? options.email ?? '';
  const name = email.split('@')[0].replace(/[._-]+/g, ' ').replace(/\b\w/g, (c) => c.toUpperCase());
  return {
    host: root!,
    dashboard: options.dashboard ?? '',
    bar: (crumb) => `
      <header class="pe-bar">${logo()}
        <nav class="pe-crumb" aria-label="Where you are"><button type="button" data-go-home>${svg('home')} Home</button><span aria-hidden="true">/</span><b>${esc(crumb)}</b></nav>
        <span class="spacer"></span>
        ${options.dashboard ? `<span class="tag" title="This dashboard">${esc(options.dashboard)}</span>` : ''}
        <span class="pe-user" title="${esc(email)}"><span class="avatar">${esc(name[0] ?? '?')}</span></span>
        <button type="button" class="pe-icon-btn" data-sign-out title="Sign out" aria-label="Sign out">${svg('logout')}</button>
      </header>`,
    wireBar: () => {
      root!.querySelector('[data-go-home]')?.addEventListener('click', goHome);
      root!.querySelector('[data-sign-out]')?.addEventListener('click', signOutHere);
      root!.scrollTop = 0;
    },
    goHome,
  };
}

function goHome(): void {
  renderHome(signedIn() ?? options.email ?? '');
}

function signOutHere(): void {
  remember(undefined);
  if (options.onSignOut) options.onSignOut(); // the window closes; the zone shows the landing page
  else renderLanding();
}

/** From the report builder: Saved reports (this report highlighted) or the Schedule form for it. */
export function openWindowScreen(screen: 'saved' | 'schedule', reportId?: string): void {
  if (!root) return;
  root.hidden = false;
  document.documentElement.classList.add('pe-open');
  if (screen === 'saved') showSaved(reportId);
  else showSchedules(reportId ? ({ id: reportId } as SavedReport) : undefined);
}

function showSaved(highlight?: string): void {
  renderSaved(screenContext(), {
    highlight,
    onOpen: (report: SavedReport) => openPanelNow(report),
    onSchedule: (report) => showSchedules(report),
    onCreate: () => {
      goHome();
      askReportName();
    },
  });
}

function showSchedules(report?: SavedReport): void {
  // Tableau Desktop: scheduling runs on PixelPrint's backend for published dashboards only
  if (!canSchedule()) return renderScheduleUnavailable(screenContext());
  renderSchedules(screenContext(), {
    report,
    onCreate: () => {
      goHome();
      askReportName();
    },
  });
}

/**
 * Window: "Create report", step 1: the report's name (suggesting the workbook's name +
 * "_pixel_perfect"), page size and orientation. Then straight to Build & export, with every visual
 * of the dashboard selected (the visuals are picked there).
 */
function askReportName(back?: ReportSetup): void {
  root!.querySelector('.pe-modal')?.remove();
  const start = back ?? { ...(options.pageDefaults?.() ?? { pageSize: 'A4' as PageSize, orientation: 'auto' as Orientation }) };
  const seg = (group: string, values: Record<string, string>, current: string, icons?: Record<string, string>) =>
    `<div class="pe-seg" role="radiogroup" data-group="${group}">${Object.entries(values)
      .map(([v, label]) => `<button type="button" role="radio" data-v="${v}" aria-checked="${v === current}">${icons?.[v] ?? ''}${esc(label)}</button>`)
      .join('')}</div>`;
  const page = (w: number, h: number) => `<svg class="pg" viewBox="0 0 24 24" aria-hidden="true"><rect x="${12 - w / 2}" y="${12 - h / 2}" width="${w}" height="${h}" rx="1.5"/></svg>`;
  const modal = Object.assign(document.createElement('div'), { className: 'pe-modal' });
  modal.innerHTML = `
    <form class="pe-card pe-name-card" role="dialog" aria-modal="true" aria-labelledby="pe-name-title" novalidate>
      <ol class="pe-stepper mini" aria-label="Create report"><li class="now"><b>1</b><span>Name &amp; page</span></li><li><b>2</b><span>Build &amp; export</span></li></ol>
      <h2 id="pe-name-title">Name your report</h2>
      <p class="pe-sub">The exported files are named after it.</p>
      <label class="pe-label" for="pe-report-name">Report name</label>
      <div class="pe-field">${svg('file')}<input class="pe-input" id="pe-report-name" type="text" maxlength="120" autocomplete="off" spellcheck="false" placeholder="Suggesting a name…" /></div>
      <p class="pe-hint" id="pe-name-hint" hidden></p>
      <p class="pe-error" id="pe-name-error" role="alert" hidden></p>
      <div class="pe-page-pick">
        <div><span class="pe-label">Page size</span>${seg('size', PAGE_SIZES, start.pageSize)}</div>
        <div><span class="pe-label">Orientation</span>${seg('orient', ORIENTATIONS, start.orientation, { auto: '', portrait: page(12, 17), landscape: page(17, 12) })}</div>
      </div>
      <p class="pe-hint">For PDF and Word; PowerPoint slides are always wide. You can change both later.</p>
      <div class="pe-name-actions">
        <button type="button" class="pe-btn" data-cancel>Cancel</button>
        <button type="submit" class="pe-btn primary">Next: build report ${svg('arrow')}</button>
      </div>
    </form>`;
  root!.appendChild(modal);
  const form = modal.querySelector('form')!;
  const input = modal.querySelector<HTMLInputElement>('#pe-report-name')!;
  const error = modal.querySelector<HTMLElement>('#pe-name-error')!;
  const picks = { size: start.pageSize as string, orient: start.orientation as string };
  for (const group of modal.querySelectorAll<HTMLElement>('.pe-seg')) {
    group.addEventListener('click', (e) => {
      const b = (e.target as HTMLElement).closest<HTMLButtonElement>('button[data-v]');
      if (!b) return;
      picks[group.dataset.group as 'size' | 'orient'] = b.dataset.v!;
      group.querySelectorAll('button').forEach((x) => x.setAttribute('aria-checked', String(x === b)));
    });
  }
  let typed = !!back?.name;
  if (back?.name) input.value = back.name;
  const next = form.querySelector<HTMLButtonElement>('button[type="submit"]')!;
  // names of the saved reports: one report per name (the helper checks too)
  let taken = new Set<string>();
  const isTaken = (name: string) => !!sameName(name) && taken.has(sameName(name));
  const freeName = (base: string) => {
    if (!isTaken(base)) return base;
    for (let i = 2; ; i++) if (!isTaken(`${base}_${i}`)) return `${base}_${i}`;
  };
  /** The warning under the name, and Next off, while the name is used already. */
  const checkName = () => {
    const dup = isTaken(input.value);
    input.classList.toggle('bad', dup);
    if (dup) {
      error.textContent = `A report called “${input.value.trim()}” already exists. Choose another name, or open that one from Saved reports.`;
      error.hidden = false;
      error.dataset.kind = 'taken';
    } else if (error.dataset.kind === 'taken') {
      error.hidden = true;
      error.dataset.kind = '';
    }
    next.disabled = dup;
    return dup;
  };
  let suggestedName: string | undefined;
  void listReports({ files: false }) // the names only
    .then(({ reports }) => {
      taken = new Set(reports.filter((r) => r.id !== back?.id).map((r) => sameName(r.name)));
      // a suggestion that's taken: the next free one
      if (suggestedName && !typed && input.isConnected && input.value === suggestedName) {
        input.value = freeName(suggestedName);
        input.select();
      }
      checkName();
    })
    .catch(() => undefined); // the helper isn't running: no check here (nothing is saved either)
  input.addEventListener('input', () => {
    typed = true;
    input.classList.remove('bad');
    if (error.dataset.kind !== 'taken') error.hidden = true;
    checkName();
  });
  input.focus();
  const hint = modal.querySelector<HTMLElement>('#pe-name-hint')!;
  if (!back?.name)
    void (options.suggestReportName?.() ?? Promise.resolve(undefined))
      .catch(() => undefined)
      .then((suggested) => {
        input.placeholder = 'e.g. Sales_Overview_pixel_perfect';
        if (!suggested || typed || !input.isConnected) return;
        suggestedName = freeName(suggested.name);
        input.value = suggestedName;
        input.select();
        hint.textContent = suggested.from === 'workbook' ? "Suggested from the Tableau workbook's name." : "Suggested from the dashboard's name: the workbook's name comes from Tableau Desktop through the PixelPrint helper, which didn't answer.";
        hint.hidden = false;
        checkName();
      });
  const close = () => {
    modal.remove();
    document.removeEventListener('keydown', onKey);
  };
  const onKey = (e: KeyboardEvent) => e.key === 'Escape' && close();
  document.addEventListener('keydown', onKey);
  modal.addEventListener('click', (e) => e.target === modal && close());
  modal.querySelector('[data-cancel]')!.addEventListener('click', close);
  form.addEventListener('submit', async (e) => {
    e.preventDefault();
    const name = input.value.replace(/\s+/g, ' ').trim();
    if (checkName()) {
      input.focus();
      return;
    }
    if (!name) {
      input.classList.add('bad');
      error.textContent = 'Give the report a name.';
      error.hidden = false;
      input.focus();
      return;
    }
    next.disabled = true;
    next.textContent = 'Saving the report…';
    try {
      await openPanelNow({
        id: back?.id,
        name,
        dashboard: options.dashboard ?? '',
        pageSize: picks.size as PageSize,
        orientation: picks.orient as Orientation,
        sheets: back?.sheets ?? [], // the builder starts with an empty page
        dashboardPicture: back?.dashboardPicture ?? false,
      });
      close();
    } catch (err) {
      error.textContent = err instanceof Error ? err.message : String(err);
      error.hidden = false;
      next.disabled = false;
      next.innerHTML = `Next: build report ${svg('arrow')}`;
      input.classList.add('bad');
      input.focus();
    }
  });
}

function signedIn(): string | undefined {
  try {
    return sessionStorage.getItem(KEY) ?? undefined;
  } catch {
    return undefined;
  }
}

function remember(email: string | undefined): void {
  try {
    if (email) sessionStorage.setItem(KEY, email);
    else sessionStorage.removeItem(KEY);
  } catch {
    // not kept
  }
}

/** Zone: the window said its user signed out. */
export function signOutInZone(): void {
  remember(undefined);
  if (root) renderLanding();
}

/**
 * Zone, after sign-in: PixelPrint's three actions right on the dashboard (each opens the big
 * window at its screen) and the files exported recently, below them. The header can minimize
 * PixelPrint to a slim bar and, when it floats on the dashboard, resize it.
 */
function renderToolbar(email: string): void {
  const name = email.split('@')[0].replace(/[._-]+/g, ' ').replace(/\b\w/g, (c) => c.toUpperCase());
  // `off`: shown greyed out, with why under the name (and as its tooltip, for when that line is hidden)
  const action = (screen: WindowScreen, icon: IconName, label: string, text: string, lead = false, off?: string) =>
    `<button type="button" class="pe-act${lead ? ' lead' : ''}${off ? ' off' : ''}" data-open="${screen}" title="${off ? `${label}: ${off}` : label}"${off ? ' aria-disabled="true"' : ''}>
      <span class="ai">${svg(off ? 'lock' : icon)}</span><span class="at"><b>${label}</b><small>${off ? SCHEDULE_ONLY_PUBLISHED_SHORT : text}</small></span></button>`;
  const minimized = isMinimized();
  root!.innerHTML = `
    <div class="pe-tools${minimized ? ' mini' : ''}" role="toolbar" aria-label="PixelPrint">
      <span class="pe-tools-logo">${logo()}</span>
      <div class="pe-acts">
        ${action('create', 'file', 'Create report', 'Pick visuals, lay out and export', true)}
        ${action('schedule', 'calendar', 'Schedule report', 'Send reports automatically', false, canSchedule() ? undefined : SCHEDULE_ONLY_PUBLISHED)}
        ${action('saved', 'layers', 'Saved reports', 'Open and reuse a report')}
      </div>
      <span class="pe-tools-user" title="${esc(email)}">
        <span class="pe-size" role="group" aria-label="Size">
          <button type="button" class="pe-icon-btn" data-size-menu title="Resize" aria-label="Resize" aria-haspopup="menu" aria-expanded="false">${svg('resize')}</button>
          <div class="pe-size-menu" role="menu" hidden>
            <p class="pe-size-note"></p>
            <button type="button" role="menuitem" data-size="S">Small <small>420 × 320</small></button>
            <button type="button" role="menuitem" data-size="M">Medium <small>640 × 480</small></button>
            <button type="button" role="menuitem" data-size="L">Large <small>900 × 640</small></button>
          </div>
        </span>
        ${options.exportButton ? `<span class="pe-size pe-xset">
          <button type="button" class="pe-icon-btn" data-xb-menu title="Export button" aria-label="Collapse to an Export button" aria-haspopup="dialog" aria-expanded="false">${svg('pill')}</button>
          <div class="pe-size-menu pe-xb-setup" role="dialog" aria-label="Export button" hidden></div>
        </span>` : ''}
        <button type="button" class="pe-icon-btn" data-minimize title="${minimized ? 'Restore' : 'Minimize'}" aria-label="${minimized ? 'Restore' : 'Minimize'}">${svg(minimized ? 'restore' : 'minimize')}</button>
        <span class="avatar">${esc(name[0] ?? '?')}</span><span class="who">${esc(name)}</span>
        <button type="button" class="pe-icon-btn" id="pe-signout" title="Sign out" aria-label="Sign out">${svg('logout')}</button>
      </span>
      <section class="pe-recent" aria-labelledby="pe-recent-title">
        <h2 id="pe-recent-title">${svg('clock')} Recent files</h2>
        <div class="pe-recent-list"></div>
      </section>
    </div>`;
  root!.querySelectorAll<HTMLButtonElement>('[data-open]').forEach((b) => b.addEventListener('click', () => b.getAttribute('aria-disabled') !== 'true' && options.onOpenWindow?.(b.dataset.open as WindowScreen)));
  root!.querySelector('#pe-signout')!.addEventListener('click', () => signOutInZone());
  renderRecent();

  // ---- minimize / restore ----
  root!.querySelector('[data-minimize]')!.addEventListener('click', async () => {
    const next = !isMinimized();
    setMinimized(next);
    await options.frame?.minimize(next);
    renderToolbar(email);
  });

  // ---- resize (floating only: Tableau's layout sizes a tiled object) ----
  const sizeBtn = root!.querySelector<HTMLButtonElement>('[data-size-menu]')!;
  const sizeMenu = root!.querySelector<HTMLElement>('.pe-size-menu')!;
  const note = sizeMenu.querySelector<HTMLElement>('.pe-size-note')!;
  const setOpen = (open: boolean) => {
    sizeMenu.hidden = !open;
    sizeBtn.setAttribute('aria-expanded', String(open));
  };
  sizeBtn.addEventListener('click', (e) => {
    e.stopPropagation();
    const floating = options.frame?.floating() ?? false;
    note.textContent = floating
      ? 'PixelPrint floats on this dashboard: pick a size.'
      : "PixelPrint is tiled in this dashboard's layout, so Tableau sets its size. To resize it from here, make it floating (select it in Tableau > Floating).";
    sizeMenu.querySelectorAll<HTMLButtonElement>('[data-size]').forEach((b) => (b.disabled = !floating));
    setOpen(sizeMenu.hidden !== false);
  });
  sizeMenu.addEventListener('click', (e) => e.stopPropagation());
  sizeMenu.querySelectorAll<HTMLButtonElement>('[data-size]').forEach((b) =>
    b.addEventListener('click', async () => {
      setOpen(false);
      setMinimized(false);
      await options.frame?.resize(b.dataset.size as 'S' | 'M' | 'L');
      renderToolbar(email);
    }),
  );
  document.addEventListener('click', () => setOpen(false));
  document.addEventListener('keydown', (e) => e.key === 'Escape' && setOpen(false));
  if (options.exportButton) wireExportSetup(options.exportButton);
}

// ---------- the dashboard's Export button ----------

/**
 * The toolbar's "Export button" menu: which saved report the button exports (the dashboard's author chooses), then
 * collapse PixelPrint to the button.
 */
function wireExportSetup(x: ExportButtonControl): void {
  const btn = root!.querySelector<HTMLButtonElement>('[data-xb-menu]');
  const box = root!.querySelector<HTMLElement>('.pe-xb-setup');
  if (!btn || !box) return;
  const close = () => {
    box.hidden = true;
    btn.setAttribute('aria-expanded', 'false');
  };
  const fill = async () => {
    let chosen = x.reports();
    const can = x.canChoose();
    const note = `<p class="pe-size-note">Collapse PixelPrint into one <b>Export</b> button on this dashboard. Everyone who opens it can export ${x.max > 1 ? `one of these reports (up to ${x.max})` : 'this report'} in a click.</p>`;
    box.innerHTML = `${note}<p class="pe-xb-loading">Reading the saved reports…</p>`;
    let list: Array<{ id: string; name: string }> = [];
    let problem = '';
    try {
      list = await x.choices();
    } catch (err) {
      problem = err instanceof Error ? err.message : String(err);
    }
    if (box.hidden) return;
    // the ones still saved, in the order chosen (the first is the button's default)
    const live = () => chosen.filter((c) => list.some((r) => r.id === c.id));
    box.innerHTML = `
      ${note}
      ${
        list.length
          ? `<fieldset class="pe-xb-field pe-xb-picks"${can ? '' : ' disabled'}><legend>The button offers <small>tick up to ${x.max}; the first ticked is the default</small></legend>
              <div class="pe-xb-list">${list.map((r) => `<label><input type="checkbox" value="${esc(r.id)}"><span>${esc(r.name)}</span><em class="pe-xb-def" hidden>default</em></label>`).join('')}</div>
            </fieldset>`
          : `<p class="pe-xb-empty">${problem ? esc(problem) : 'No saved reports for this dashboard yet. Create a report and save it first.'}</p>`
      }
      ${can ? '' : `<p class="pe-xb-empty">${chosen.length ? `It offers ${chosen.map((c) => `“${esc(c.name)}”`).join(', ')}. ` : ''}Only the dashboard's author can choose the reports (open it for editing).</p>`}
      <p class="pe-xb-err" role="alert" hidden></p>
      <button type="button" class="pe-xb-go" data-xb-go>${svg('pill')} Collapse to the Export button</button>`;
    const boxes = [...box.querySelectorAll<HTMLInputElement>('.pe-xb-list input')];
    const go = box.querySelector<HTMLButtonElement>('[data-xb-go]')!;
    const err = box.querySelector<HTMLElement>('.pe-xb-err')!;
    const say = (text: string) => {
      err.textContent = text;
      err.hidden = !text;
    };
    const sync = () => {
      const on = live();
      for (const b of boxes) {
        const at = on.findIndex((c) => c.id === b.value);
        b.checked = at >= 0;
        b.disabled = !can || (at < 0 && on.length >= x.max);
        b.closest('label')!.querySelector<HTMLElement>('.pe-xb-def')!.hidden = at !== 0;
      }
      go.disabled = can ? !on.length : !chosen.length;
    };
    sync();
    for (const b of boxes)
      b.addEventListener('change', async () => {
        const pick = list.find((r) => r.id === b.value);
        if (!pick) return;
        const next = b.checked ? [...live(), pick].slice(0, x.max) : live().filter((c) => c.id !== pick.id);
        boxes.forEach((o) => (o.disabled = true));
        go.disabled = true;
        say('');
        try {
          await x.choose(next);
          chosen = next;
        } catch (e) {
          say(e instanceof Error ? e.message : String(e));
        }
        sync();
      });
    go.addEventListener('click', async () => {
      // a report deleted since it was chosen leaves the list (the author's view of it is current)
      if (can && live().length !== chosen.length) {
        try {
          await x.choose(live());
          chosen = live();
        } catch {
          // kept as it was; the button reports a missing report when it's used
        }
      }
      if (!x.reports().length) return say('Choose the report the button exports first.');
      close();
      await x.setMode('button');
      await options.frame?.exportButton(true, x.reports().length > 1);
      renderExportButton();
    });
  };
  btn.addEventListener('click', (e) => {
    e.stopPropagation();
    const open = box.hidden;
    box.hidden = !open;
    btn.setAttribute('aria-expanded', String(open));
    if (open) void fill();
  });
  box.addEventListener('click', (e) => e.stopPropagation());
  document.addEventListener('click', close);
  document.addEventListener('keydown', (e) => e.key === 'Escape' && close());
}

/**
 * PixelPrint as one Export button: export the chosen saved report in the last used format; the arrow swaps the row for
 * the formats (the zone is too small for a menu under it); the last button opens PixelPrint again. While it exports,
 * the button says what it is doing; then whether it worked (hover for the detail).
 */
function renderExportButton(): void {
  const x = options.exportButton!;
  const reports = x.reports();
  // the one this person picked last (kept in their browser), else the author's default
  let report = reports.find((r) => r.id === pickedReport()) ?? reports[0];
  let format: ReportFormat = lastFormat();
  let running = false;
  document.documentElement.classList.add('pe-xb-on'); // only the button shows: not the panel under it
  root!.innerHTML = `
    <div class="pe-xb${reports.length > 1 ? ' pick' : ''}" role="group" aria-label="Export a report">
      ${
        reports.length > 1
          ? `<select class="pe-xb-report" data-xb-report title="The report to export" aria-label="The report to export">${reports.map((r) => `<option value="${esc(r.id)}"${r.id === report?.id ? ' selected' : ''}>${esc(r.name)}</option>`).join('')}</select>`
          : ''
      }
      <div class="pe-xb-row" data-row="main">
        <button type="button" class="pe-xb-main" data-xb-export>${svg('download')}<span></span></button>
        <button type="button" class="pe-xb-more" data-xb-more title="Choose the format" aria-label="Choose the format" aria-expanded="false">${svg('chevron')}</button>
        <button type="button" class="pe-xb-open" data-xb-open title="Open PixelPrint" aria-label="Open PixelPrint">${svg('resize')}</button>
      </div>
      <div class="pe-xb-row pe-xb-formats" data-row="formats" role="menu" aria-label="Format" hidden>
        ${(Object.keys(FORMATS) as ReportFormat[]).map((f) => `<button type="button" role="menuitem" data-f="${f}" title="${esc(FORMATS[f].name)}">${esc(FORMATS[f].label === 'PowerPoint' ? 'PPT' : FORMATS[f].label)}</button>`).join('')}
        <button type="button" class="pe-xb-x" data-xb-back title="Back" aria-label="Back">${svg('x')}</button>
      </div>
    </div>`;
  const main = root!.querySelector<HTMLButtonElement>('[data-xb-export]')!;
  const label = main.querySelector('span')!;
  const rows = { main: root!.querySelector<HTMLElement>('[data-row="main"]')!, formats: root!.querySelector<HTMLElement>('[data-row="formats"]')! };
  const more = root!.querySelector<HTMLButtonElement>('[data-xb-more]')!;
  let reset = 0;
  const show = (text: string, state: '' | 'busy' | 'ok' | 'error' = '', tip = '') => {
    window.clearTimeout(reset);
    label.textContent = text;
    main.dataset.state = state;
    main.title = tip || (report ? `Export “${report.name}” as ${FORMATS[format].label}` : 'No report chosen');
  };
  const idle = () => show(FORMATS[format].button);
  idle();
  const formats = (open: boolean) => {
    rows.main.hidden = open;
    rows.formats.hidden = !open;
    more.setAttribute('aria-expanded', String(open));
    (open ? rows.formats.querySelector<HTMLButtonElement>(`[data-f="${format}"]`) : more)?.focus();
  };
  const go = async () => {
    if (running) return;
    running = true;
    main.disabled = more.disabled = true;
    if (sel) sel.disabled = true;
    show('Exporting…', 'busy');
    let failed = '';
    let done = '';
    relayFeedback({
      toast: (level, title, detail) => {
        if (level === 'error') failed = [title, detail].filter(Boolean).join(': ');
        else if (level === 'ok') done = [title, detail].filter(Boolean).join('. ');
      },
      progress: (text) => text && show(text.length > 28 ? `${text.slice(0, 26)}…` : text, 'busy', text),
    });
    try {
      if (!report) throw new Error('No report is chosen for this button. Open PixelPrint to choose one.');
      await x.run(format, report.id);
    } catch (e) {
      failed = e instanceof Error ? e.message : String(e);
    } finally {
      relayFeedback(undefined);
      running = false;
      main.disabled = more.disabled = false;
      if (sel) sel.disabled = false;
    }
    if (failed) show('Export failed', 'error', failed);
    else show('Downloaded', 'ok', done || 'Look in your downloads.');
    reset = window.setTimeout(idle, failed ? 12000 : 4000);
  };
  main.addEventListener('click', () => void go());
  const sel = root!.querySelector<HTMLSelectElement>('[data-xb-report]');
  sel?.addEventListener('change', () => {
    report = reports.find((r) => r.id === sel.value) ?? report;
    if (report) pickReport(report.id);
    if (!running) idle();
  });
  more.addEventListener('click', () => formats(true));
  root!.querySelector('[data-xb-back]')!.addEventListener('click', () => formats(false));
  rows.formats.querySelectorAll<HTMLButtonElement>('[data-f]').forEach((b) =>
    b.addEventListener('click', () => {
      format = b.dataset.f as ReportFormat;
      rememberFormat(format);
      formats(false);
      idle();
      void go();
    }),
  );
  rows.formats.addEventListener('keydown', (e) => e.key === 'Escape' && formats(false));
  root!.querySelector('[data-xb-open]')!.addEventListener('click', async () => {
    await x.setMode('full');
    await options.frame?.exportButton(false);
    document.documentElement.classList.remove('pe-xb-on');
    const email = signedIn();
    if (email) renderToolbar(email);
    else renderLanding();
  });
}

/** The report this person last picked on the Export button (their browser, this dashboard). */
const PICK_KEY = 'pixelprint.exportPick';
function pickedReport(): string | null {
  try {
    return localStorage.getItem(`${PICK_KEY}|${options.dashboard ?? ''}`);
  } catch {
    return null;
  }
}
function pickReport(id: string): void {
  try {
    localStorage.setItem(`${PICK_KEY}|${options.dashboard ?? ''}`, id);
  } catch {
    // the default next time
  }
}

// ---------- minimized state (kept for this browser) ----------

const MIN_KEY = 'pixelprint.minimized';
function isMinimized(): boolean {
  try {
    return localStorage.getItem(MIN_KEY) === '1';
  } catch {
    return false;
  }
}
function setMinimized(on: boolean): void {
  try {
    if (on) localStorage.setItem(MIN_KEY, '1');
    else localStorage.removeItem(MIN_KEY);
  } catch {
    // not kept
  }
}

// ---------- recent files ----------

export interface RecentFile {
  name: string;
  format: QuickFormat;
  at: string; // ISO time
  summary?: string; // e.g. "3 pages, 120 KB"
  /** the saved report the file is kept with (absent: not kept, e.g. the report wasn't saved): a click downloads it again */
  reportId?: string;
  reportName?: string;
}
const RECENT_KEY = 'pixelprint.recent';
const RECENT_MAX = 20;
const FORMAT_LOOK: Record<QuickFormat, { label: string; color: string }> = {
  pdf: { label: 'PDF', color: '#e5483b' },
  pptx: { label: 'PowerPoint', color: '#d35230' },
  xlsx: { label: 'Excel', color: '#1d7a45' },
  docx: { label: 'Word', color: '#2b5cb8' },
  csv: { label: 'CSV', color: '#6b7a90' },
};

export function recentFiles(): RecentFile[] {
  try {
    return JSON.parse(localStorage.getItem(RECENT_KEY) ?? '[]') as RecentFile[];
  } catch {
    return [];
  }
}

/** A file was exported (here or in the PixelPrint window): newest first, the last 20 kept. */
export function addRecentFile(file: RecentFile): void {
  try {
    localStorage.setItem(RECENT_KEY, JSON.stringify([file, ...recentFiles()].slice(0, RECENT_MAX)));
  } catch {
    // not kept
  }
  renderRecent();
}

// an export in the PixelPrint window (another page) updates this list too
window.addEventListener('storage', (e) => e.key === RECENT_KEY && renderRecent());

function when(iso: string): string {
  const d = new Date(iso);
  const mins = Math.round((Date.now() - d.getTime()) / 60000);
  if (mins < 1) return 'just now';
  if (mins < 60) return `${mins} min ago`;
  if (mins < 24 * 60 && d.getDate() === new Date().getDate()) return `today, ${d.toLocaleTimeString(undefined, { hour: '2-digit', minute: '2-digit' })}`;
  return d.toLocaleString(undefined, { day: '2-digit', month: 'short', hour: '2-digit', minute: '2-digit' });
}

function renderRecent(): void {
  const list = root?.querySelector<HTMLElement>('.pe-recent-list');
  if (!list) return;
  const files = recentFiles();
  if (!files.length) {
    list.innerHTML = `<p class="pe-recent-empty">${svg('file')}<span>No files yet. Reports you export show up here.</span></p>`;
    return;
  }
  list.innerHTML = files
    .map((f, i) => {
      const look = FORMAT_LOOK[f.format] ?? FORMAT_LOOK.pdf;
      const kept = !!f.reportId;
      const tag = kept ? 'button' : 'div';
      const from = kept ? ` · ${esc(f.reportName ?? 'saved report')}` : '';
      const title = kept ? `Download ${f.name} again` : `${f.name}\nNot kept with a saved report: look in your Downloads folder.`;
      return `<${tag} ${kept ? `type="button" data-recent="${i}"` : ''} title="${esc(title)}" class="pe-file${kept ? ' kept' : ''}">
        <span class="pe-file-badge" style="background:${look.color}">${look.label === 'PowerPoint' ? 'PPT' : look.label === 'Excel' ? 'XLS' : look.label === 'Word' ? 'DOC' : look.label}</span>
        <span class="pe-file-name">${esc(f.name)}</span>
        <span class="pe-file-meta">${esc(look.label)}${f.summary ? ` · ${esc(f.summary)}` : ''}${from}</span>
        <span class="pe-file-when"><span class="t">${esc(when(f.at))}</span>${kept ? `<span class="dl">${svg('download')} Download</span>` : ''}</span>
      </${tag}>`;
    })
    .join('');
  for (const row of list.querySelectorAll<HTMLButtonElement>('[data-recent]')) {
    const f = files[Number(row.dataset.recent)];
    row.addEventListener('click', () => void downloadRecent(row, f));
  }
}

/** A recent file, downloaded again from where it's kept (the saved report's folder, or this browser). */
async function downloadRecent(row: HTMLButtonElement, f: RecentFile): Promise<void> {
  if (row.disabled) return;
  row.disabled = true;
  row.classList.remove('bad');
  const meta = row.querySelector<HTMLElement>('.pe-file-meta')!;
  const was = meta.innerHTML;
  meta.textContent = 'Getting the file…';
  try {
    const blob = await fetchFile(f.reportId!, f.name);
    const a = Object.assign(document.createElement('a'), { href: URL.createObjectURL(blob), download: f.name, rel: 'noopener' });
    document.body.appendChild(a);
    a.click();
    a.remove();
    setTimeout(() => URL.revokeObjectURL(a.href), 10_000);
    meta.innerHTML = was;
  } catch (err) {
    row.classList.add('bad');
    const why = err instanceof StoreOffline ? err.message : 'It’s no longer kept: its report was deleted, or the file was kept in another browser.';
    meta.textContent = `Couldn’t download it. ${why}`;
    row.title = meta.textContent;
  } finally {
    row.disabled = false;
  }
}

// ---------- the backend plugs in here (dummy for now) ----------

/** Ask the server to e-mail a one-time code. Dummy: waits a moment, sends nothing. */
async function sendCode(email: string): Promise<void> {
  void email;
  await new Promise((r) => setTimeout(r, 700));
}

/** Check the code. Dummy: any 6 digits are accepted. */
async function verifyCode(email: string, code: string): Promise<boolean> {
  void email;
  await new Promise((r) => setTimeout(r, 600));
  return /^\d{6}$/.test(code);
}

// ---------- landing page with sign-in ----------

function renderLanding(): void {
  root!.innerHTML = `
    <header class="pe-bar">${logo()}<span class="spacer"></span><span class="tag">Tableau report export &amp; scheduling</span></header>
    <main class="pe-landing">
      <section class="pe-hero">
        <span class="eyebrow">${svg('bars')} Tableau dashboard extension</span>
        <h1>Print-ready reports from your <span>Tableau dashboards</span></h1>
        <p class="lead">PixelPrint turns the sheets on this dashboard into polished reports in PDF, PowerPoint, Excel and Word, with your filters, your branding and charts you can still edit.</p>
        <ul class="pe-features">
          <li><span class="fi">${svg('file')}</span><span><b>Four formats, one click</b><small>PDF, PowerPoint, Excel and Word from the same report.</small></span></li>
          <li><span class="fi">${svg('edit')}</span><span><b>Editable charts &amp; tables</b><small>Native Office charts and tables, not screenshots.</small></span></li>
          <li><span class="fi">${svg('image')}</span><span><b>Tableau's own visuals</b><small>Maps and other visuals come in exactly as Tableau draws them.</small></span></li>
          <li><span class="fi">${svg('calendar')}</span><span><b>Scheduled delivery</b><small>Send reports to your team on a regular basis.</small></span></li>
          <li><span class="fi">${svg('layers')}</span><span><b>Saved report templates</b><small>Set a report up once, reuse it any time.</small></span></li>
          <li><span class="fi">${svg('table')}</span><span><b>Your filters, your brand</b><small>Applied filters, logo, colours and number formats.</small></span></li>
        </ul>
        <div class="pe-formats"><span>Exports to</span>
          <span class="chip"><i style="background:#e5483b"></i>PDF</span>
          <span class="chip"><i style="background:#d35230"></i>PowerPoint</span>
          <span class="chip"><i style="background:#1d7a45"></i>Excel</span>
          <span class="chip"><i style="background:#2b5cb8"></i>Word</span>
        </div>
      </section>
      <section class="pe-card" id="pe-signin" aria-live="polite"></section>
    </main>`;
  renderEmailStep('');
}

function renderEmailStep(prefill: string): void {
  const card = root!.querySelector<HTMLElement>('#pe-signin')!;
  card.innerHTML = `
    <div class="pe-steps" aria-hidden="true"><span class="on"></span><span></span></div>
    <h2>Sign in</h2>
    <p class="sub">Use your work e-mail. We'll send you a 6-digit code.</p>
    <form novalidate>
      <div>
        <label class="pe-label" for="pe-email">Work e-mail</label>
        <div class="pe-field">${svg('mail')}<input class="pe-input" id="pe-email" type="email" inputmode="email" autocomplete="email" placeholder="name@company.com" required /></div>
        <p class="pe-error" id="pe-email-error" role="alert" hidden></p>
      </div>
      <button type="submit" class="pe-btn primary block">Send code ${svg('arrow')}</button>
      <div class="pe-note">${svg('info')}<span>Demo mode: no e-mail is sent yet. You'll get to enter any 6-digit code.</span></div>
    </form>`;
  const form = card.querySelector('form')!;
  const input = card.querySelector<HTMLInputElement>('#pe-email')!;
  const error = card.querySelector<HTMLElement>('#pe-email-error')!;
  const submit = form.querySelector<HTMLButtonElement>('button[type="submit"]')!;
  input.value = prefill;
  input.addEventListener('input', () => {
    input.classList.remove('bad');
    error.hidden = true;
  });
  form.addEventListener('submit', async (e) => {
    e.preventDefault();
    const email = input.value.trim();
    if (!EMAIL.test(email)) {
      input.classList.add('bad');
      error.textContent = email ? "That doesn't look like an e-mail address." : 'Enter your work e-mail.';
      error.hidden = false;
      input.focus();
      return;
    }
    submit.disabled = true;
    submit.innerHTML = 'Sending code…';
    await sendCode(email);
    renderCodeStep(email);
  });
  setTimeout(() => input.focus(), 0);
}

function renderCodeStep(email: string): void {
  const card = root!.querySelector<HTMLElement>('#pe-signin')!;
  card.innerHTML = `
    <div class="pe-steps" aria-hidden="true"><span class="on"></span><span class="on"></span></div>
    <h2>Check your e-mail</h2>
    <p class="sub">Enter the 6-digit code we sent to <b>${esc(email)}</b>. <button type="button" class="pe-link" id="pe-change">Change</button></p>
    <form novalidate>
      <div>
        <label class="pe-label" id="pe-otp-label">One-time code</label>
        <div class="pe-otp" role="group" aria-labelledby="pe-otp-label">
          ${Array.from({ length: 6 }, (_, i) => `<input type="text" inputmode="numeric" autocomplete="${i === 0 ? 'one-time-code' : 'off'}" aria-label="Digit ${i + 1}" />`).join('')}
        </div>
        <p class="pe-error" id="pe-otp-error" role="alert" hidden></p>
      </div>
      <button type="submit" class="pe-btn primary block" disabled>Verify &amp; sign in</button>
      <div class="pe-resend"><span>Didn't get it?</span><button type="button" class="pe-link" id="pe-resend" disabled></button></div>
      <div class="pe-note">${svg('info')}<span>Demo mode: any 6 digits work.</span></div>
    </form>`;
  const form = card.querySelector('form')!;
  const boxes = [...card.querySelectorAll<HTMLInputElement>('.pe-otp input')];
  const group = card.querySelector<HTMLElement>('.pe-otp')!;
  const error = card.querySelector<HTMLElement>('#pe-otp-error')!;
  const submit = form.querySelector<HTMLButtonElement>('button[type="submit"]')!;
  const code = () => boxes.map((b) => b.value).join('');
  const refresh = () => {
    boxes.forEach((b) => b.classList.toggle('filled', !!b.value));
    submit.disabled = code().length !== 6;
    group.classList.remove('bad');
    error.hidden = true;
  };
  const fill = (from: number, digits: string) => {
    let i = from;
    for (const d of digits.replace(/\D/g, '')) {
      if (i > 5) break;
      boxes[i++].value = d;
    }
    refresh();
    boxes[Math.min(i, 5)].focus();
    if (code().length === 6) form.requestSubmit();
  };
  boxes.forEach((box, i) => {
    box.addEventListener('input', () => {
      const v = box.value.replace(/\D/g, '');
      box.value = '';
      if (v) fill(i, v);
      else refresh();
    });
    box.addEventListener('keydown', (e) => {
      if (e.key === 'Backspace' && !box.value && i > 0) {
        boxes[i - 1].value = '';
        boxes[i - 1].focus();
        refresh();
        e.preventDefault();
      } else if (e.key === 'ArrowLeft' && i > 0) boxes[i - 1].focus();
      else if (e.key === 'ArrowRight' && i < 5) boxes[i + 1].focus();
    });
    box.addEventListener('paste', (e) => {
      e.preventDefault();
      fill(i, e.clipboardData?.getData('text') ?? '');
    });
    box.addEventListener('focus', () => box.select());
  });
  card.querySelector('#pe-change')!.addEventListener('click', () => renderEmailStep(email));

  // resend, after a short wait
  const resend = card.querySelector<HTMLButtonElement>('#pe-resend')!;
  let left = RESEND_SECONDS;
  const tick = () => {
    resend.disabled = left > 0;
    resend.textContent = left > 0 ? `Resend code in 0:${String(left).padStart(2, '0')}` : 'Resend code';
  };
  tick();
  let timer = window.setInterval(() => {
    left--;
    tick();
    if (left <= 0) window.clearInterval(timer);
  }, 1000);
  resend.addEventListener('click', async () => {
    resend.disabled = true;
    resend.textContent = 'Sending…';
    await sendCode(email);
    left = RESEND_SECONDS;
    tick();
    timer = window.setInterval(() => {
      left--;
      tick();
      if (left <= 0) window.clearInterval(timer);
    }, 1000);
  });

  form.addEventListener('submit', async (e) => {
    e.preventDefault();
    if (code().length !== 6) return;
    submit.disabled = true;
    submit.textContent = 'Verifying…';
    const ok = await verifyCode(email, code());
    if (!ok) {
      group.classList.add('bad');
      error.textContent = "That code didn't work. Check it and try again.";
      error.hidden = false;
      submit.disabled = false;
      submit.innerHTML = 'Verify &amp; sign in';
      boxes[0].focus();
      return;
    }
    window.clearInterval(timer);
    card.innerHTML = `<div class="pe-success"><span class="tick">${svg('check')}</span><h2>You're signed in</h2><p class="sub">Opening PixelPrint…</p></div>`;
    remember(email);
    // signed in: the same page swaps to the toolbar (no page load); its buttons open the big window
    setTimeout(() => renderToolbar(email), 700);
  });
  setTimeout(() => boxes[0].focus(), 0);
}

// ---------- home ----------

function renderHome(email: string): void {
  const name = email.split('@')[0].replace(/[._-]+/g, ' ').replace(/\b\w/g, (c) => c.toUpperCase());
  root!.innerHTML = `
    <header class="pe-bar">${logo()}<span class="spacer"></span>
      ${options.dashboard ? `<span class="tag" title="This dashboard">${esc(options.dashboard)}</span>` : ''}
      <span class="pe-user" title="${esc(email)}"><span class="avatar">${esc(name[0] ?? '?')}</span><span class="email">${esc(email)}</span></span>
      <button type="button" class="pe-icon-btn" id="pe-signout" title="Sign out" aria-label="Sign out">${svg('logout')}</button>
    </header>
    <main class="pe-home">
      <div class="hello">
        <div class="rule"></div>
        <h1>Welcome, ${esc(name)}</h1>
        <p>Create, schedule and reuse reports from ${options.dashboard ? `“${esc(options.dashboard)}”` : 'your Tableau dashboard'}.</p>
      </div>
      <div class="pe-cards">
        ${tile('create', 'file', 'Create report', 'Pick visuals from this dashboard, lay out the report and export it.', true)}
        ${tile('schedule', 'calendar', 'Schedule report', 'Send a report automatically to your team, daily, weekly or monthly.', false, canSchedule() ? undefined : SCHEDULE_ONLY_PUBLISHED)}
        ${tile('saved', 'layers', 'Saved reports', 'Open, edit and export the reports you saved before.')}
      </div>
      <div class="pe-home-foot">${svg('panel')}<span>Need the current export tools?</span><button type="button" class="pe-link" id="pe-open-panel">Open the export panel</button></div>
    </main>`;
  root!.querySelector('#pe-signout')!.addEventListener('click', signOutHere);
  root!.querySelector('#pe-open-panel')!.addEventListener('click', () => void openPanelNow());
  // Create report: name and page, then pick the visuals, then the report panel
  root!.querySelector('[data-action="create"]')!.addEventListener('click', () => askReportName());
  root!.querySelector('[data-action="schedule"]')!.addEventListener('click', () => canSchedule() && showSchedules());
  root!.querySelector('[data-action="saved"]')!.addEventListener('click', () => showSaved());
}

/** A Home tile. `off`: its button greyed out, with why written under it. */
function tile(action: string, icon: IconName, title: string, text: string, featured = false, off?: string): string {
  return `<article class="pe-tile${featured ? ' featured' : ''}${off ? ' off' : ''}">
    <span class="ti">${svg(icon)}</span>
    <div><h3>${title}</h3><p>${text}</p></div>
    <button type="button" class="pe-btn ${featured ? 'primary' : ''} block" data-action="${action}"${off ? ` aria-disabled="true" title="${esc(off)}" aria-describedby="pe-off-${action}"` : ''}>${off ? svg('lock') : ''}${title} ${off ? '' : svg('arrow')}</button>
    ${off ? `<div class="pe-tile-off" id="pe-off-${action}">${svg('info')}<span>${esc(off)}</span></div>` : '<span class="soon" aria-live="polite"></span>'}
  </article>`;
}

/** Show the entry screens again (e.g. from the panel's Home button). */
export function reopenEntry(): void {
  if (!root) return;
  root.hidden = false;
  document.documentElement.classList.add('pe-open');
  const email = signedIn();
  if (!email) renderLanding();
  else if (options.mode === 'window') renderHome(email);
  else renderToolbar(email);
}
