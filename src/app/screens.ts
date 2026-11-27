// The PixelPrint window's non-wizard screens: Home, Saved reports and Scheduled jobs.

import { downloadViaBlobLink } from '../download';
import { icon } from '../ui/icons';
import { FORMATS, type ReportFormat } from '../ui/panelChrome';
import { HelperError, type User } from './session';
import { deleteReport, deleteSchedule, fetchFile, listReports, listSchedules, saveSchedule, upcomingRuns, type SavedReportSummary, type Schedule } from './store';

export interface ScreenHooks {
  authoring: boolean;
  user?: User;
  dashboard: string;
  /** the saved report the window is working on, if any */
  currentId?: string;
  onCreate(): void;
  onOpen(id: string): void;
  onExport(id: string, formats: ReportFormat[]): void;
  onSchedule(report?: SavedReportSummary): void;
  onEditSchedule(s: Schedule): void;
}

const h = <K extends keyof HTMLElementTagNameMap>(tag: K, props: Partial<Omit<HTMLElementTagNameMap[K], 'style'>> & { cls?: string; html?: string; css?: string } = {}, ...children: Array<Node | string>): HTMLElementTagNameMap[K] => {
  const { cls, html, css, ...rest } = props;
  const e = Object.assign(document.createElement(tag), rest);
  if (cls) e.className = cls;
  if (css) e.style.cssText = css;
  if (html !== undefined) e.innerHTML = html;
  e.append(...children);
  return e;
};

const when = (iso?: string) =>
  iso ? new Date(iso).toLocaleString(undefined, { day: '2-digit', month: 'short', year: 'numeric', hour: '2-digit', minute: '2-digit' }) : '—';
const size = (n: number) => (n > 1024 * 1024 ? `${(n / 1024 / 1024).toFixed(1)} MB` : `${Math.max(1, Math.round(n / 1024))} KB`);

function button(text: string, ic: Parameters<typeof icon>[0] | '', cls: string, onClick: () => void, title = ''): HTMLButtonElement {
  const b = h('button', { type: 'button', cls: `pp-btn ${cls}`, html: `${ic ? icon(ic) : ''}<span>${text}</span>`, title });
  b.addEventListener('click', onClick);
  return b;
}

/** A button that asks for a second click before doing something that can't be undone. */
function confirmButton(text: string, confirmText: string, onConfirm: () => void): HTMLButtonElement {
  let armed = false;
  let timer = 0;
  const b = button(text, 'trash', 'small danger', () => {
    if (armed) {
      window.clearTimeout(timer);
      onConfirm();
      return;
    }
    armed = true;
    b.querySelector('span')!.textContent = confirmText;
    timer = window.setTimeout(() => {
      armed = false;
      b.querySelector('span')!.textContent = text;
    }, 4000);
  });
  return b;
}

function errorBlock(err: unknown): HTMLElement {
  const box = h('div', { cls: 'banner warn', html: icon('alert') });
  box.appendChild(h('span', { textContent: err instanceof HelperError ? err.message : err instanceof Error ? err.message : String(err) }));
  return box;
}

function emptyBlock(ic: Parameters<typeof icon>[0], title: string, text: string, action?: HTMLElement): HTMLElement {
  return h('div', { cls: 'pp-empty', html: `${icon(ic)}<h3 style="margin:4px 0">${title}</h3><p style="margin:0 0 12px">${text}</p>` }, ...(action ? [action] : []));
}

const formatBadges = (formats: ReportFormat[]) => h('span', { css: 'display:flex;gap:6px;flex-wrap:wrap' }, ...formats.map((f) => h('span', { cls: 'badge', html: `${icon(FORMATS[f]?.icon ?? 'doc')}${FORMATS[f]?.label ?? f}` })));

// ---------- Home ----------

export async function renderHome(host: HTMLElement, hooks: ScreenHooks): Promise<void> {
  const card = (ic: Parameters<typeof icon>[0], title: string, text: string, action: HTMLButtonElement, featured = false, disabled = false) =>
    h('div', { cls: `home-card${featured ? ' featured' : ''}${disabled ? ' disabled' : ''}` }, h('span', { cls: 'card-icon', html: icon(ic) }), h('h3', { textContent: title }), h('p', { textContent: text }), action);
  const create = button('Create report', 'arrowRight', 'primary', hooks.onCreate);
  const jobs = button('View scheduled jobs', 'arrowRight', '', () => (location.hash = 'jobs'));
  const saved = button('View saved reports', 'arrowRight', '', () => (location.hash = 'saved'));
  create.disabled = !hooks.authoring;
  jobs.disabled = !hooks.authoring;
  for (const b of [create, jobs, saved]) b.append(b.querySelector('svg')!); // arrow after the text
  if (!hooks.authoring) create.title = jobs.title = 'For authors: open the dashboard in edit mode';
  const first = hooks.user?.name ? `, ${hooks.user.name}` : '';
  host.replaceChildren(
    h(
      'div',
      { cls: 'home-hero' },
      h('div', { cls: 'rule' }),
      h('h1', { textContent: `Welcome to PixelPrint${first}` }),
      h('p', { textContent: `Create, customize, schedule and share reports from ${hooks.dashboard ? `“${hooks.dashboard}”` : 'your Tableau workbook'}.` }),
    ),
    h(
      'div',
      { cls: 'home-cards' },
      card('filePlus', 'Create Report', 'Build a new report from the current workbook, customize the layout and export.', create, true, !hooks.authoring),
      card('calendar', 'Scheduled Jobs', 'View and manage scheduled reports, recipients and delivery settings.', jobs, false, !hooks.authoring),
      card('layers', 'Saved Reports', 'Access, edit and reuse your previously created report templates.', saved),
    ),
  );
  if (!hooks.authoring) host.appendChild(h('div', { cls: 'banner info', css: 'margin-top:20px', html: `${icon('info')}<span>You're viewing the dashboard: you can open saved reports and export them. Creating, editing and scheduling reports is for authors (edit mode).</span>` }));
  // recent saved reports
  try {
    const { reports } = await listReports();
    if (reports.length) {
      const list = h('table', { cls: 'pp-table' });
      list.appendChild(h('tr', {}, h('th', { textContent: 'Recent reports' }), h('th', { textContent: 'Formats' }), h('th', { textContent: 'Updated' }), h('th')));
      for (const r of reports.slice(0, 4)) {
        const open = button(hooks.authoring ? 'Open' : 'Export', hooks.authoring ? 'edit' : 'download', 'small', () => (hooks.authoring ? hooks.onOpen(r.id) : hooks.onExport(r.id, r.formats.length ? r.formats : ['pdf'])));
        list.appendChild(h('tr', {}, h('td', {}, h('b', { textContent: r.name })), h('td', {}, formatBadges(r.formats)), h('td', { textContent: when(r.updatedAt) }), h('td', { cls: 'actions' }, open)));
      }
      host.appendChild(h('div', { cls: 'pp-card home-recent' }, list));
    }
  } catch {
    // no helper: Home still works
  }
}

// ---------- Saved reports ----------

export async function renderSaved(host: HTMLElement, hooks: ScreenHooks): Promise<void> {
  const head = h(
    'div',
    { cls: 'screen-head' },
    h('div', { cls: 'grow' }, h('h1', { textContent: 'Saved reports' }), h('p', { textContent: 'Reports kept in the project folder, with every file exported from them.' })),
  );
  if (hooks.authoring) head.appendChild(button('Create report', 'filePlus', 'primary', hooks.onCreate));
  host.replaceChildren(head, h('p', { cls: 'hint', textContent: 'Loading…' }));
  let reports: SavedReportSummary[];
  let folder = '';
  try {
    ({ reports, folder } = await listReports());
  } catch (err) {
    host.replaceChildren(head, errorBlock(err));
    return;
  }
  const search = h('input', { type: 'search', placeholder: 'Search reports…' });
  const searchBox = h('label', { cls: 'search', html: icon('search') }, search);
  const table = h('table', { cls: 'pp-table' });
  const draw = () => {
    const q = search.value.trim().toLowerCase();
    const shown = reports.filter((r) => !q || r.name.toLowerCase().includes(q) || r.dashboard.toLowerCase().includes(q));
    table.replaceChildren(h('tr', {}, ...['Report', 'Formats', 'Files', 'Saved by', 'Updated', ''].map((t) => h('th', { textContent: t }))));
    for (const r of shown) {
      const tr = h('tr', { cls: r.id === hooks.currentId ? 'selected' : '' });
      const actions = h('td', { cls: 'actions' });
      if (hooks.authoring) actions.append(button('Open', 'edit', 'small', () => hooks.onOpen(r.id), 'Open in the report wizard'));
      actions.append(button('Export', 'download', 'small blue', () => hooks.onExport(r.id, r.formats.length ? r.formats : ['pdf']), `Export ${r.formats.map((f) => FORMATS[f]?.label ?? f).join(', ') || 'PDF'} with all rows`));
      if (hooks.authoring) {
        actions.append(button('Schedule', 'calendar', 'small', () => hooks.onSchedule(r)));
        actions.append(
          confirmButton('Delete', 'Click again to delete', async () => {
            try {
              await deleteReport(r.id);
              reports = reports.filter((x) => x.id !== r.id);
              draw();
            } catch (err) {
              host.appendChild(errorBlock(err));
            }
          }),
        );
      }
      const files = h('td');
      if (r.files.length) {
        const details = h('details', {}, h('summary', { textContent: `${r.files.length} file${r.files.length === 1 ? '' : 's'}` }));
        for (const f of r.files) {
          const dl = button(f.name, 'download', 'small ghost', async () => {
            try {
              downloadViaBlobLink(await fetchFile(r.id, f.name), f.name, 'application/octet-stream');
            } catch (err) {
              host.appendChild(errorBlock(err));
            }
          }, `${size(f.size)}, ${when(f.savedAt)}`);
          dl.style.cssText = 'display:flex;max-width:280px;justify-content:flex-start';
          details.appendChild(dl);
        }
        files.appendChild(details);
      } else files.appendChild(h('span', { cls: 'hint', textContent: 'none yet' }));
      tr.append(
        h('td', {}, h('b', { textContent: r.name }), h('div', { cls: 'hint', textContent: `${r.sheets} visual${r.sheets === 1 ? '' : 's'}${r.dashboard ? ` · ${r.dashboard}` : ''}` })),
        h('td', {}, formatBadges(r.formats)),
        files,
        h('td', { textContent: r.savedBy }),
        h('td', { textContent: when(r.updatedAt) }),
        actions,
      );
      table.appendChild(tr);
    }
    if (!shown.length) {
      const tr = h('tr', {}, h('td', { colSpan: 6 }, emptyBlock('layers', reports.length ? 'No match' : 'No saved reports yet', reports.length ? 'Try another name.' : 'Create a report and click "Save report" to keep it here.', hooks.authoring && !reports.length ? button('Create report', 'filePlus', 'primary', hooks.onCreate) : undefined)));
      table.appendChild(tr);
    }
  };
  search.addEventListener('input', draw);
  draw();
  host.replaceChildren(head, h('div', { cls: 'toolbar' }, searchBox, h('span', { cls: 'hint', textContent: `Folder: ${folder}` })), h('div', { cls: 'pp-card' }, table));
}

// ---------- Scheduled jobs ----------

export async function renderJobs(host: HTMLElement, hooks: ScreenHooks): Promise<void> {
  const head = h(
    'div',
    { cls: 'screen-head' },
    h('div', { cls: 'grow' }, h('h1', { textContent: 'Scheduled jobs' }), h('p', { textContent: 'Reports scheduled for delivery, their recipients and timing.' })),
    button('New schedule', 'calendar', 'primary', () => hooks.onSchedule()),
  );
  const banner = h('div', { cls: 'banner info', css: 'margin-bottom:16px', html: `${icon('info')}<span>Delivery isn't connected yet: schedules are saved in the project folder (saved-reports/schedules.json) but no e-mails are sent.</span>` });
  host.replaceChildren(head, banner, h('p', { cls: 'hint', textContent: 'Loading…' }));
  let schedules: Schedule[];
  try {
    ({ schedules } = await listSchedules());
  } catch (err) {
    host.replaceChildren(head, banner, errorBlock(err));
    return;
  }
  const table = h('table', { cls: 'pp-table' });
  const draw = () => {
    table.replaceChildren(h('tr', {}, ...['Report', 'Frequency', 'Next run', 'Recipients', 'Formats', 'Status', ''].map((t) => h('th', { textContent: t }))));
    for (const s of schedules) {
      const next = s.status === 'active' ? upcomingRuns(s, 1)[0] : undefined;
      const freq = s.frequency === 'weekly' ? `Weekly (every ${cap(s.day)})` : s.frequency === 'monthly' ? `Monthly (day ${s.day})` : 'Daily';
      const status = h('span', { cls: `badge ${s.status === 'active' ? 'ok' : s.status === 'paused' ? 'warn' : 'muted'}`, textContent: cap(s.status) });
      const toggle = button(s.status === 'active' ? 'Pause' : 'Activate', s.status === 'active' ? 'pause' : 'play', 'small', async () => {
        try {
          const { schedule } = await saveSchedule({ ...s, status: s.status === 'active' ? 'paused' : 'active' });
          schedules = schedules.map((x) => (x.id === schedule.id ? schedule : x));
          draw();
        } catch (err) {
          host.appendChild(errorBlock(err));
        }
      });
      const remove = confirmButton('Delete', 'Click again to delete', async () => {
        try {
          await deleteSchedule(s.id!);
          schedules = schedules.filter((x) => x.id !== s.id);
          draw();
        } catch (err) {
          host.appendChild(errorBlock(err));
        }
      });
      table.appendChild(
        h(
          'tr',
          {},
          h('td', {}, h('b', { textContent: s.name }), h('div', { cls: 'hint', textContent: s.subject })),
          h('td', { textContent: `${freq}, ${s.time} ${s.timeZone}` }),
          h('td', { textContent: next ? when(next.toISOString()) : '—' }),
          h('td', { textContent: `${s.recipients.length} recipient${s.recipients.length === 1 ? '' : 's'}`, title: s.recipients.join(', ') }),
          h('td', {}, formatBadges(s.formats)),
          h('td', {}, status),
          h('td', { cls: 'actions' }, button('Edit', 'edit', 'small', () => hooks.onEditSchedule(s)), toggle, remove),
        ),
      );
    }
    if (!schedules.length) table.appendChild(h('tr', {}, h('td', { colSpan: 7 }, emptyBlock('calendar', 'No scheduled jobs yet', 'Schedule a report to send it on a regular basis.', button('New schedule', 'calendar', 'primary', () => hooks.onSchedule())))));
  };
  draw();
  host.replaceChildren(head, banner, h('div', { cls: 'pp-card' }, table));
}

const cap = (s: string) => (s ? s[0].toUpperCase() + s.slice(1) : s);
