// PixelPrint entry screens: a landing page that says what the extension does with sign-in on it
// (e-mail → one-time code), then Home with three actions.
// UI ONLY for now: no e-mail is sent and any 6-digit code is accepted; the backend comes later
// (sendCode / verifyCode below are where it plugs in). The Home buttons don't do anything yet.

import './entry.css';

type IconName = 'clock' | 'resize' | 'minimize' | 'restore' | 'download' | 'bars' | 'mail' | 'arrow' | 'back' | 'info' | 'check' | 'file' | 'calendar' | 'layers' | 'logout' | 'edit' | 'table' | 'image' | 'panel' | 'home';
const ICONS: Record<IconName, string> = {
  clock: '<circle cx="12" cy="12" r="8.5"/><path d="M12 7.5V12l3 2"/>',
  resize: '<path d="M14 4h6v6"/><path d="M10 20H4v-6"/><path d="M20 4l-7 7M4 20l7-7"/>',
  minimize: '<path d="M5 12h14"/>',
  restore: '<rect x="5" y="5" width="14" height="14" rx="2"/>',
  download: '<path d="M12 3.5v11"/><path d="m7.5 10.5 4.5 4.5 4.5-4.5"/><path d="M4.5 17.5v3h15v-3"/>',
  bars: '<rect x="3.5" y="12" width="4" height="8.5" rx="1"/><rect x="10" y="7.5" width="4" height="13" rx="1"/><rect x="16.5" y="3.5" width="4" height="17" rx="1"/>',
  mail: '<rect x="3" y="5" width="18" height="14" rx="2"/><path d="m3.5 6.5 8.5 6.5 8.5-6.5"/>',
  arrow: '<path d="M4 12h15"/><path d="m13 6 6 6-6 6"/>',
  back: '<path d="M20 12H5"/><path d="m11 6-6 6 6 6"/>',
  info: '<circle cx="12" cy="12" r="9"/><path d="M12 11v5.5M12 7.6v.2"/>',
  check: '<path d="m5 12.5 4.5 4.5L19 7.5"/>',
  file: '<path d="M6 3h8l4 4v14H6z"/><path d="M14 3v4h4"/><path d="M12 11v6M9 14h6"/>',
  calendar: '<rect x="3.5" y="5" width="17" height="15.5" rx="2"/><path d="M3.5 9.5h17M8 3v4M16 3v4"/><path d="M8 13h.01M12 13h.01M16 13h.01M8 16.5h.01M12 16.5h.01"/>',
  layers: '<path d="M12 3 21 7.5 12 12 3 7.5z"/><path d="m3 12 9 4.5 9-4.5"/><path d="m3 16.5 9 4.5 9-4.5"/>',
  logout: '<path d="M10 4H5v16h5"/><path d="m15 8 4 4-4 4M19 12H9.5"/>',
  edit: '<path d="M4 20h4L19 9l-4-4L4 16z"/><path d="m13.5 6.5 4 4"/>',
  table: '<rect x="3.5" y="4.5" width="17" height="15" rx="1.5"/><path d="M3.5 9.5h17M3.5 14.5h17M9.5 9.5v10"/>',
  image: '<rect x="3.5" y="4.5" width="17" height="15" rx="1.5"/><circle cx="9" cy="10" r="1.6"/><path d="m4 18 5.5-5 4 3.5 2.5-2 4 3.5"/>',
  panel: '<rect x="3.5" y="4" width="17" height="16" rx="2"/><path d="M3.5 8.5h17"/><path d="M7 12.5h10M7 16h6"/>',
  home: '<path d="M3.5 11 12 4l8.5 7"/><path d="M5.5 9.5V20h13V9.5"/><path d="M10 20v-5.5h4V20"/>',
};
const svg = (name: IconName) => `<svg class="i" viewBox="0 0 24 24" aria-hidden="true" focusable="false">${ICONS[name]}</svg>`;
const mark = () => `<span class="pe-mark"><svg viewBox="0 0 24 24" aria-hidden="true"><rect x="3.5" y="12" width="4" height="8.5" rx="1"/><rect x="10" y="7.5" width="4" height="13" rx="1"/><rect x="16.5" y="3.5" width="4" height="17" rx="1"/></svg></span>`;
const logo = () => `<span class="pe-logo">${mark()}<span>Pixel<b>Print</b></span></span>`;
const esc = (s: string) => s.replace(/[&<>"]/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' })[c]!);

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
  resize(size: 'S' | 'M' | 'L'): Promise<void>;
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
  /** window: "Create report" (with the name given) / "Open the export panel": hide these screens and show the panel */
  onOpenPanel(reportName?: string): void;
  /** window: the name "Create report" suggests (the Tableau workbook's name + "_pixel_perfect") */
  suggestReportName?(): Promise<{ name: string; from: 'workbook' | 'dashboard' }>;
  /** zone: open the big window, at a screen */
  onOpenWindow?(screen: WindowScreen): void;
  /** zone: PixelPrint's own area on the dashboard (minimize, resize when floating) */
  frame?: FrameControl;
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
    renderHome(email);
    if (opts.screen === 'create') askReportName(); // Create report: name it, then the report panel
    else if (opts.screen === 'schedule' || opts.screen === 'saved') markSoon(opts.screen);
    return;
  }
  const email = signedIn();
  if (email) renderToolbar(email);
  else renderLanding();
}

/** Window: hide Home, show the report panel. */
function openPanelNow(reportName?: string): void {
  root!.querySelector('.pe-modal')?.remove();
  root!.hidden = true;
  document.documentElement.classList.remove('pe-open'); // the panel scrolls again
  options.onOpenPanel(reportName);
}

/** Window: "Create report" asks the report's name first, suggesting the workbook's name + "_pixel_perfect". */
function askReportName(): void {
  root!.querySelector('.pe-modal')?.remove();
  const modal = Object.assign(document.createElement('div'), { className: 'pe-modal' });
  modal.innerHTML = `
    <form class="pe-card pe-name-card" role="dialog" aria-modal="true" aria-labelledby="pe-name-title" novalidate>
      <span class="pe-name-icon">${svg('file')}</span>
      <h2 id="pe-name-title">Name your report</h2>
      <p class="pe-sub">The exported files are named after it.</p>
      <label class="pe-label" for="pe-report-name">Report name</label>
      <div class="pe-field">${svg('file')}<input class="pe-input" id="pe-report-name" type="text" maxlength="120" autocomplete="off" spellcheck="false" placeholder="Suggesting a name…" /></div>
      <p class="pe-hint" id="pe-name-hint" hidden></p>
      <p class="pe-error" id="pe-name-error" role="alert" hidden></p>
      <div class="pe-name-actions">
        <button type="button" class="pe-btn" data-cancel>Cancel</button>
        <button type="submit" class="pe-btn primary">Continue ${svg('arrow')}</button>
      </div>
    </form>`;
  root!.appendChild(modal);
  const form = modal.querySelector('form')!;
  const input = modal.querySelector<HTMLInputElement>('#pe-report-name')!;
  const error = modal.querySelector<HTMLElement>('#pe-name-error')!;
  let typed = false;
  input.addEventListener('input', () => {
    typed = true;
    input.classList.remove('bad');
    error.hidden = true;
  });
  input.focus();
  const hint = modal.querySelector<HTMLElement>('#pe-name-hint')!;
  void (options.suggestReportName?.() ?? Promise.resolve(undefined))
    .catch(() => undefined)
    .then((suggested) => {
      input.placeholder = 'e.g. Sales_Overview_pixel_perfect';
      if (!suggested || typed || !input.isConnected) return;
      input.value = suggested.name;
      input.select();
      hint.textContent = suggested.from === 'workbook' ? "Suggested from the Tableau workbook's name." : "Suggested from the dashboard's name: the workbook's name comes from Tableau Desktop through the PixelPrint helper, which didn't answer.";
      hint.hidden = false;
    });
  const close = () => {
    modal.remove();
    document.removeEventListener('keydown', onKey);
  };
  const onKey = (e: KeyboardEvent) => e.key === 'Escape' && close();
  document.addEventListener('keydown', onKey);
  modal.addEventListener('click', (e) => e.target === modal && close());
  modal.querySelector('[data-cancel]')!.addEventListener('click', close);
  form.addEventListener('submit', (e) => {
    e.preventDefault();
    const name = input.value.replace(/\s+/g, ' ').trim();
    if (!name) {
      input.classList.add('bad');
      error.textContent = 'Give the report a name.';
      error.hidden = false;
      input.focus();
      return;
    }
    close();
    openPanelNow(name);
  });
}

/** Window: a screen that isn't built yet: say so on its Home card. */
function markSoon(screen: WindowScreen): void {
  const soon = root!.querySelector<HTMLElement>(`[data-action="${screen}"]`)?.parentElement?.querySelector<HTMLElement>('.soon');
  if (soon) soon.textContent = 'Coming soon: this screen is next.';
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
  const action = (screen: WindowScreen, icon: IconName, label: string, text: string, lead = false) =>
    `<button type="button" class="pe-act${lead ? ' lead' : ''}" data-open="${screen}" title="${label}">
      <span class="ai">${svg(icon)}</span><span class="at"><b>${label}</b><small>${text}</small></span></button>`;
  const minimized = isMinimized();
  root!.innerHTML = `
    <div class="pe-tools${minimized ? ' mini' : ''}" role="toolbar" aria-label="PixelPrint">
      <span class="pe-tools-logo">${logo()}</span>
      <div class="pe-acts">
        ${action('create', 'file', 'Create report', 'Pick visuals, lay out and export', true)}
        ${action('schedule', 'calendar', 'Schedule report', 'Send reports automatically')}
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
        <button type="button" class="pe-icon-btn" data-minimize title="${minimized ? 'Restore' : 'Minimize'}" aria-label="${minimized ? 'Restore' : 'Minimize'}">${svg(minimized ? 'restore' : 'minimize')}</button>
        <span class="avatar">${esc(name[0] ?? '?')}</span><span class="who">${esc(name)}</span>
        <button type="button" class="pe-icon-btn" id="pe-signout" title="Sign out" aria-label="Sign out">${svg('logout')}</button>
      </span>
      <section class="pe-recent" aria-labelledby="pe-recent-title">
        <h2 id="pe-recent-title">${svg('clock')} Recent files</h2>
        <div class="pe-recent-list"></div>
      </section>
    </div>`;
  root!.querySelectorAll<HTMLButtonElement>('[data-open]').forEach((b) => b.addEventListener('click', () => options.onOpenWindow?.(b.dataset.open as WindowScreen)));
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
    .map((f) => {
      const look = FORMAT_LOOK[f.format] ?? FORMAT_LOOK.pdf;
      return `<div class="pe-file" title="${esc(f.name)}">
        <span class="pe-file-badge" style="background:${look.color}">${look.label === 'PowerPoint' ? 'PPT' : look.label === 'Excel' ? 'XLS' : look.label === 'Word' ? 'DOC' : look.label}</span>
        <span class="pe-file-name">${esc(f.name)}</span>
        <span class="pe-file-meta">${esc(look.label)}${f.summary ? ` · ${esc(f.summary)}` : ''}</span>
        <span class="pe-file-when">${esc(when(f.at))}</span>
      </div>`;
    })
    .join('');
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
        ${tile('schedule', 'calendar', 'Schedule report', 'Send a report automatically to your team, daily, weekly or monthly.')}
        ${tile('saved', 'layers', 'Saved reports', 'Open, edit and export the reports you saved before.')}
      </div>
      <div class="pe-home-foot">${svg('panel')}<span>Need the current export tools?</span><button type="button" class="pe-link" id="pe-open-panel">Open the export panel</button></div>
    </main>`;
  root!.querySelector('#pe-signout')!.addEventListener('click', () => {
    remember(undefined);
    if (options.onSignOut) options.onSignOut(); // the window closes; the zone shows the landing page
    else renderLanding();
  });
  const openPanel = () => {
    root!.hidden = true;
    document.documentElement.classList.remove('pe-open'); // the panel scrolls again
    options.onOpenPanel();
  };
  root!.querySelector('#pe-open-panel')!.addEventListener('click', openPanel);
  // Create report: name it, then the current flow (the export panel: pick sheets, Configure…, export)
  root!.querySelector('[data-action="create"]')!.addEventListener('click', askReportName);
  // UI only for now: what these open comes next
  root!.querySelectorAll<HTMLButtonElement>('[data-action="schedule"], [data-action="saved"]').forEach((b) =>
    b.addEventListener('click', () => {
      const soon = b.parentElement!.querySelector<HTMLElement>('.soon')!;
      soon.textContent = 'Coming soon: this screen is next.';
    }),
  );
}

function tile(action: string, icon: IconName, title: string, text: string, featured = false): string {
  return `<article class="pe-tile${featured ? ' featured' : ''}">
    <span class="ti">${svg(icon)}</span>
    <div><h3>${title}</h3><p>${text}</p></div>
    <button type="button" class="pe-btn ${featured ? 'primary' : ''} block" data-action="${action}">${title} ${svg('arrow')}</button>
    <span class="soon" aria-live="polite"></span>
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
