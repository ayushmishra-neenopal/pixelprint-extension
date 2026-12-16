// The PixelPrint window's screens after Home: Saved reports and Schedules. Reports and schedules live in the project folder through the local
// helper in development, in the Tableau workbook when hosted (./store.ts); scheduling is UI only: schedules are saved, nothing is sent yet.

import './screens.css';
import { esc, svg, type IconName } from './kit';
import { canSchedule, SCHEDULE_ONLY_PUBLISHED, tableauContext } from './where';
import {
  copyName,
  deleteReport,
  deleteSchedule,
  duplicateReport,
  fetchFile,
  listReports,
  listSchedules,
  ORIENTATIONS,
  PAGE_SIZES,
  renameReport,
  sameName,
  saveSchedule,
  StoreOffline,
  storeKind,
  upcomingRuns,
  type FileFormat,
  type Frequency,
  type ReportSetup,
  type SavedReport,
  type Schedule,
} from './store';

/** What every screen gets from the window: where to draw, and its header. */
export interface ScreenContext {
  host: HTMLElement;
  dashboard: string;
  /** the window's header, with a breadcrumb after Home */
  bar(crumb: string): string;
  /** hooks the header's buttons (Home, sign out) after the screen is drawn */
  wireBar(): void;
  goHome(): void;
}

const FORMAT_LOOK: Record<FileFormat, { label: string; short: string; color: string }> = {
  pdf: { label: 'PDF', short: 'PDF', color: '#e5483b' },
  pptx: { label: 'PowerPoint', short: 'PPT', color: '#d35230' },
  xlsx: { label: 'Excel', short: 'XLS', color: '#1d7a45' },
  docx: { label: 'Word', short: 'DOC', color: '#2b5cb8' },
  csv: { label: 'CSV', short: 'CSV', color: '#6b7a90' },
};
const formatOf = (file: string): FileFormat => {
  const ext = file.split('.').pop()?.toLowerCase();
  return ext === 'zip' ? 'csv' : ((ext as FileFormat) in FORMAT_LOOK ? (ext as FileFormat) : 'pdf');
};
const kb = (bytes: number) => (bytes >= 1024 * 1024 ? `${(bytes / 1024 / 1024).toFixed(1)} MB` : `${Math.max(1, Math.round(bytes / 1024))} KB`);
const day = (iso: string) => new Date(iso).toLocaleDateString(undefined, { day: '2-digit', month: 'short', year: 'numeric' });
const nameOf = (email: string) => email.split('@')[0].replace(/[._-]+/g, ' ').replace(/\b\w/g, (c) => c.toUpperCase());

/** "A4 · Landscape · 5 visuals + dashboard picture" */
export function describeSetup(r: Pick<ReportSetup, 'pageSize' | 'orientation' | 'sheets' | 'dashboardPicture' | 'layout'>): string {
  const page = `${PAGE_SIZES[r.pageSize] ?? r.pageSize} · ${ORIENTATIONS[r.orientation] ?? r.orientation}`;
  if (r.layout?.pages.length) {
    // built in the report builder: its pages and placed visuals
    const pages = r.layout.pages.length;
    const blocks = r.layout.pages.reduce((n, p) => n + p.blocks.length, 0);
    return `${page} · ${pages} page${pages === 1 ? '' : 's'} · ${blocks} visual${blocks === 1 ? '' : 's'}`;
  }
  const visuals = `${r.sheets.length} visual${r.sheets.length === 1 ? '' : 's'}`;
  return `${page} · ${r.dashboardPicture ? (r.sheets.length ? `${visuals} + dashboard picture` : 'dashboard picture') : visuals}`;
}

function offline(err: unknown): string {
  const text = err instanceof Error ? err.message : String(err);
  return `<div class="pe-empty ${err instanceof StoreOffline ? 'warn' : 'error'}">${svg(err instanceof StoreOffline ? 'warn' : 'info')}<div><b>${err instanceof StoreOffline ? 'Saved reports are unavailable' : 'Something went wrong'}</b><p>${esc(text)}</p></div></div>`;
}

// =====================================================================
// Saved reports
// =====================================================================

export interface SavedOptions {
  /** the report just finished in the builder: marked, and scrolled to */
  highlight?: string;
  onOpen(report: SavedReport): Promise<void> | void;
  onSchedule(report: SavedReport): void;
  onCreate(): void;
}

/**
 * Ask for a report name (Duplicate, Rename): checked as it's typed against the other reports'
 * names, then `run` with it (and which button: `alt` is the second action, e.g. "Duplicate & open").
 * Resolves once `run` succeeded (true) or the dialog was closed (false).
 */
function askName(
  host: HTMLElement,
  o: { title: string; text: string; value: string; taken: string[]; action: string; alt?: string; unchanged?: string; run(name: string, alt: boolean): Promise<void> },
): Promise<boolean> {
  return new Promise((resolve) => {
    const modal = Object.assign(document.createElement('div'), { className: 'pe-modal' });
    modal.innerHTML = `
      <form class="pe-card pe-name-card" role="dialog" aria-modal="true" aria-labelledby="pe-ask-title" novalidate>
        <h2 id="pe-ask-title">${esc(o.title)}</h2>
        <p class="pe-sub">${esc(o.text)}</p>
        <label class="pe-label" for="pe-ask-name">Report name</label>
        <div class="pe-field">${svg('file')}<input class="pe-input" id="pe-ask-name" type="text" maxlength="120" autocomplete="off" spellcheck="false" /></div>
        <p class="pe-error" role="alert" hidden></p>
        <div class="pe-name-actions">
          <button type="button" class="pe-btn" data-cancel>Cancel</button>
          ${o.alt ? `<button type="button" class="pe-btn" data-alt>${esc(o.alt)}</button>` : ''}
          <button type="submit" class="pe-btn primary">${esc(o.action)}</button>
        </div>
      </form>`;
    const form = modal.querySelector('form')!;
    const input = modal.querySelector<HTMLInputElement>('input')!;
    const error = modal.querySelector<HTMLElement>('.pe-error')!;
    const buttons = [...modal.querySelectorAll<HTMLButtonElement>('button')];
    const actions = buttons.filter((b) => !b.hasAttribute('data-cancel'));
    const taken = new Map(o.taken.map((n) => [sameName(n), n] as const));
    let running = false;
    const clean = () => input.value.replace(/\s+/g, ' ').trim();
    const check = () => {
      const name = clean();
      const other = name ? taken.get(sameName(name)) : undefined;
      const why = other ? `A report called “${other}” already exists. Choose another name.` : '';
      error.textContent = why;
      error.hidden = !why;
      input.classList.toggle('bad', !!why);
      for (const b of actions) b.disabled = running || !name || !!why || name === o.unchanged;
    };
    const close = (done: boolean) => {
      if (running && !done) return;
      modal.remove();
      document.removeEventListener('keydown', onKey);
      resolve(done);
    };
    const onKey = (e: KeyboardEvent) => e.key === 'Escape' && close(false);
    const go = async (alt: boolean) => {
      check();
      if (actions[0].disabled) return;
      running = true;
      buttons.forEach((b) => (b.disabled = true));
      input.disabled = true;
      try {
        await o.run(clean(), alt);
        running = false;
        close(true);
      } catch (err) {
        running = false;
        buttons.forEach((b) => (b.disabled = false));
        input.disabled = false;
        error.textContent = err instanceof Error ? err.message : String(err);
        error.hidden = false;
        input.classList.add('bad');
        input.focus();
      }
    };
    document.addEventListener('keydown', onKey);
    modal.addEventListener('click', (e) => e.target === modal && close(false));
    modal.querySelector('[data-cancel]')!.addEventListener('click', () => close(false));
    modal.querySelector('[data-alt]')?.addEventListener('click', () => void go(true));
    form.addEventListener('submit', (e) => {
      e.preventDefault();
      void go(false);
    });
    input.addEventListener('input', check);
    input.value = o.value;
    host.appendChild(modal);
    input.focus();
    input.select();
    check();
  });
}

export function renderSaved(ctx: ScreenContext, o: SavedOptions): void {
  ctx.host.innerHTML = `
    ${ctx.bar('Saved reports')}
    <main class="pe-page">
      <div class="pe-page-head">
        <div><h1>Saved reports</h1><p data-folder>Reports you create are saved here, with every file exported from them.</p></div>
        <button type="button" class="pe-btn primary" data-new>${svg('plus')} Create report</button>
      </div>
      ${canSchedule() ? '' : `<div class="pe-banner">${svg('info')}<span>${esc(SCHEDULE_ONLY_PUBLISHED)}</span></div>`}
      <div class="pe-search" hidden><div class="pe-field">${svg('layers')}<input class="pe-input" type="search" placeholder="Search saved reports" aria-label="Search saved reports" /></div></div>
      <div class="pe-saved-list" aria-live="polite"><p class="pe-muted">Loading saved reports…</p></div>
    </main>`;
  ctx.wireBar();
  const host = ctx.host;
  host.querySelector('[data-new]')!.addEventListener('click', o.onCreate);
  const list = host.querySelector<HTMLElement>('.pe-saved-list')!;
  const search = host.querySelector<HTMLElement>('.pe-search')!;
  const input = search.querySelector('input')!;
  let reports: SavedReport[] = [];
  /** the report just finished in the builder, or just copied or renamed here */
  let highlight = o.highlight;

  /** The list again from the store, the given report marked and in view. */
  const reload = async (mark?: string) => {
    reports = (await listReports()).reports;
    highlight = mark ?? highlight;
    search.hidden = reports.length < 4;
    if (mark) input.value = ''; // a search mustn't hide the report just copied or renamed
    draw();
    if (mark) host.querySelector(`.pe-saved[data-id="${CSS.escape(mark)}"]`)?.scrollIntoView({ block: 'center', behavior: 'smooth' });
  };

  const draw = () => {
    const q = input.value.trim().toLowerCase();
    const shown = reports.filter((r) => !q || r.name.toLowerCase().includes(q) || r.dashboard.toLowerCase().includes(q));
    if (!reports.length) {
      list.innerHTML = `<div class="pe-empty">${svg('file')}<div><b>No saved reports yet</b><p>Create a report: it's saved here as soon as you pick its visuals, and every file you export from it is kept with it.</p></div><button type="button" class="pe-btn primary small" data-new2>${svg('plus')} Create report</button></div>`;
      list.querySelector('[data-new2]')!.addEventListener('click', o.onCreate);
      return;
    }
    list.innerHTML = shown.length
      ? shown
          .map(
            (r) => `
      <article class="pe-saved${r.id === highlight ? ' just' : ''}" data-id="${esc(r.id)}">
        <div class="pe-saved-main">
          <span class="pe-saved-icon">${svg('file')}</span>
          <div class="pe-saved-text">
            <h3>${esc(r.name)}${r.id === highlight ? ' <span class="pe-status active">Just saved</span>' : ''}</h3>
            <p>${esc(describeSetup(r))}${r.dashboard ? ` · <span title="Dashboard">${esc(r.dashboard)}</span>` : ''}</p>
            <p class="pe-muted">Created by ${esc(nameOf(r.createdBy))} on ${esc(day(r.createdAt))}${r.updatedAt !== r.createdAt ? ` · updated ${esc(day(r.updatedAt))}` : ''}</p>
          </div>
          <div class="pe-saved-actions">
            <button type="button" class="pe-btn primary small" data-open>Open</button>
            <button type="button" class="pe-btn small" data-schedule${canSchedule() ? '' : ` aria-disabled="true" title="${esc(SCHEDULE_ONLY_PUBLISHED)}"`}>${svg(canSchedule() ? 'calendar' : 'lock')} Schedule</button>
            <button type="button" class="pe-btn small" data-duplicate title="Make a copy of this report under another name">${svg('copy')} Duplicate</button>
            <button type="button" class="pe-icon-btn dark neutral" data-rename title="Rename" aria-label="Rename ${esc(r.name)}">${svg('edit')}</button>
            <span class="pe-delete"><button type="button" class="pe-icon-btn dark" data-delete title="Delete" aria-label="Delete ${esc(r.name)}">${svg('trash')}</button></span>
          </div>
        </div>
        <div class="pe-saved-files">${
          r.files.length
            ? r.files
                .map((f) => {
                  const look = FORMAT_LOOK[formatOf(f.name)];
                  return `<button type="button" class="pe-filechip" data-file="${esc(f.name)}" title="Download ${esc(f.name)}"><i style="background:${look.color}">${look.short}</i><span>${esc(f.name)}</span><small>${kb(f.size)}</small>${svg('download')}</button>`;
                })
                .join('')
            : '<span class="pe-muted">No files exported yet: open the report and export it.</span>'
        }</div>
      </article>`,
          )
          .join('')
      : '<p class="pe-muted">No saved report matches.</p>';
    for (const el of list.querySelectorAll<HTMLElement>('.pe-saved')) {
      const r = reports.find((x) => x.id === el.dataset.id)!;
      el.querySelector('[data-open]')!.addEventListener('click', () => void o.onOpen(r));
      el.querySelector('[data-schedule]')!.addEventListener('click', () => canSchedule() && o.onSchedule(r));
      el.querySelector('[data-duplicate]')!.addEventListener('click', () => {
        const others = reports.map((x) => x.name);
        void askName(host, {
          title: 'Duplicate report',
          text: `A copy of “${r.name}”: its pages, visuals, filters and settings, under a new name. Exported files and schedules stay with “${r.name}”.`,
          value: copyName(r.name, others),
          taken: others,
          action: 'Duplicate',
          alt: 'Duplicate & open',
          run: async (name, open) => {
            const copy = await duplicateReport(r, name);
            if (open) return void (await o.onOpen(copy));
            await reload(copy.id).catch(() => undefined);
          },
        });
      });
      el.querySelector('[data-rename]')!.addEventListener('click', () => {
        void askName(host, {
          title: 'Rename report',
          text: 'Its schedules take the new name too. Files already exported keep their names.',
          value: r.name,
          unchanged: r.name,
          taken: reports.filter((x) => x.id !== r.id).map((x) => x.name),
          action: 'Rename',
          run: async (name) => {
            const renamed = await renameReport(r.id, name);
            await reload(renamed.id).catch(() => undefined);
          },
        });
      });
      el.querySelector('[data-delete]')!.addEventListener('click', () => {
        const slot = el.querySelector<HTMLElement>('.pe-delete')!;
        slot.innerHTML = `<span class="pe-confirm">Delete it and its files? <button type="button" class="pe-btn danger small" data-yes>Delete</button><button type="button" class="pe-btn small" data-no>Keep</button></span>`;
        slot.querySelector('[data-no]')!.addEventListener('click', draw);
        slot.querySelector('[data-yes]')!.addEventListener('click', async () => {
          try {
            await deleteReport(r.id);
            reports = reports.filter((x) => x.id !== r.id);
            draw();
          } catch (err) {
            slot.innerHTML = `<span class="pe-error">${esc(err instanceof Error ? err.message : String(err))}</span>`;
          }
        });
      });
      for (const chip of el.querySelectorAll<HTMLButtonElement>('[data-file]')) {
        chip.addEventListener('click', async () => {
          chip.disabled = true;
          try {
            const blob = await fetchFile(r.id, chip.dataset.file!);
            const a = Object.assign(document.createElement('a'), { href: URL.createObjectURL(blob), download: chip.dataset.file! });
            document.body.appendChild(a);
            a.click();
            a.remove();
            setTimeout(() => URL.revokeObjectURL(a.href), 10_000);
          } catch (err) {
            chip.title = err instanceof Error ? err.message : String(err);
            chip.classList.add('bad');
          } finally {
            chip.disabled = false;
          }
        });
      }
    }
  };
  input.addEventListener('input', draw);
  listReports()
    .then(({ reports: all, folder }) => {
      reports = all;
      search.hidden = all.length < 4;
      host.querySelector('[data-folder]')!.innerHTML =
        storeKind() === 'workbook'
          ? 'Kept in this browser, and shared through the Tableau workbook once the workbook is saved. Exported files are kept in this browser.'
          : `Kept in the project folder: <code title="${esc(folder)}">${esc(folder)}</code>`;
      draw();
      host.querySelector('.pe-saved.just')?.scrollIntoView({ block: 'center' });
    })
    .catch((err: unknown) => (list.innerHTML = offline(err)));
}

// =====================================================================
// Schedules (UI only: saved in the project folder, nothing is sent)
// =====================================================================

export interface ScheduleOptions {
  /** open the editor straight away for this saved report */
  report?: SavedReport;
  onCreate(): void;
}

const DAYS = ['Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday', 'Saturday', 'Sunday'];
const EMAIL = /^[^\s@]+@[^\s@]+\.[^\s@]+$/;
const SEND_FORMATS: FileFormat[] = ['pdf', 'pptx', 'xlsx', 'docx'];
const timeZone = () => {
  try {
    return Intl.DateTimeFormat().resolvedOptions().timeZone || 'UTC';
  } catch {
    return 'UTC';
  }
};
const zones = (): string[] => {
  const here = timeZone();
  try {
    const all = (Intl as unknown as { supportedValuesOf?(k: string): string[] }).supportedValuesOf?.('timeZone') ?? [];
    return all.includes(here) ? all : [here, ...all];
  } catch {
    return [here, 'UTC'];
  }
};
const today = () => {
  const d = new Date();
  return `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}-${String(d.getDate()).padStart(2, '0')}`;
};
const clock = (hhmm: string) => {
  const [h, m] = hhmm.split(':').map(Number);
  return new Date(2000, 0, 1, h || 0, m || 0).toLocaleTimeString(undefined, { hour: '2-digit', minute: '2-digit' });
};
const runText = (d: Date) => d.toLocaleString(undefined, { weekday: 'short', day: '2-digit', month: 'short', year: 'numeric', hour: '2-digit', minute: '2-digit' });
const ordinal = (n: number) => `${n}${n % 10 === 1 && n !== 11 ? 'st' : n % 10 === 2 && n !== 12 ? 'nd' : n % 10 === 3 && n !== 13 ? 'rd' : 'th'}`;

/** "Every Monday at 09:00 (Asia/Kolkata), as PDF and Excel" */
function sentence(s: Schedule): string {
  const when = s.frequency === 'daily' ? 'Every day' : s.frequency === 'weekly' ? `Every ${s.day || 'Monday'}` : `On the ${ordinal(Number(s.day) || 1)} of every month`;
  const what = s.formats.map((f) => FORMAT_LOOK[f].label);
  const list = what.length > 1 ? `${what.slice(0, -1).join(', ')} and ${what[what.length - 1]}` : (what[0] ?? 'no format');
  return `${when} at ${clock(s.time)} (${s.timeZone}), as ${list}`;
}

/** Schedules on Tableau Desktop: not available (the backend schedules published dashboards only). */
export function renderScheduleUnavailable(ctx: ScreenContext): void {
  const where = tableauContext();
  const desktop = where === 'desktop' || where === 'public-desktop';
  const heading = desktop ? 'Not available in Tableau Desktop' : where === 'public-web' ? 'Not available on Tableau Public' : 'Not available here';
  const how = desktop ? ' Publish the workbook, then open the dashboard there to schedule its reports.' : '';
  ctx.host.innerHTML = `${ctx.bar('Schedules')}<main class="pe-page">
    <div class="pe-page-head"><div><h1>Schedules</h1><p>Send a saved report automatically, on a regular basis.</p></div></div>
    <div class="pe-empty">${svg('lock')}<div><b>${heading}</b><p>${esc(SCHEDULE_ONLY_PUBLISHED)}${how}</p></div><button type="button" class="pe-btn small" data-home>${svg('home')} Back to Home</button></div>
  </main>`;
  ctx.wireBar();
  ctx.host.querySelector('[data-home]')!.addEventListener('click', () => ctx.goHome());
}

export function renderSchedules(ctx: ScreenContext, o: ScheduleOptions): void {
  let reports: SavedReport[] = [];
  let schedules: Schedule[] = [];

  const shell = (inner: string) => {
    ctx.host.innerHTML = `${ctx.bar('Schedules')}<main class="pe-page">${inner}</main>`;
    ctx.wireBar();
  };
  const banner = `<div class="pe-banner">${svg('info')}<span>Delivery isn't connected yet: schedules are saved ${storeKind() === 'workbook' ? 'in this workbook' : 'in the project folder'}, but no e-mails are sent.</span></div>`;

  const showList = () => {
    shell(`
      <div class="pe-page-head">
        <div><h1>Schedules</h1><p>Send a saved report automatically, on a regular basis.</p></div>
        <button type="button" class="pe-btn primary" data-new>${svg('plus')} New schedule</button>
      </div>
      ${banner}
      <div class="pe-sched-list"></div>`);
    const host = ctx.host;
    host.querySelector('[data-new]')!.addEventListener('click', () => (reports.length ? showEditor() : o.onCreate()));
    const list = host.querySelector<HTMLElement>('.pe-sched-list')!;
    if (!schedules.length) {
      list.innerHTML = reports.length
        ? `<div class="pe-empty">${svg('calendar')}<div><b>No schedules yet</b><p>Pick a saved report, then how often it goes out and to whom.</p></div><button type="button" class="pe-btn primary small" data-new2>${svg('plus')} New schedule</button></div>`
        : `<div class="pe-empty">${svg('calendar')}<div><b>Save a report first</b><p>Schedules send a saved report. Create one, then schedule it here.</p></div><button type="button" class="pe-btn primary small" data-new2>${svg('plus')} Create report</button></div>`;
      list.querySelector('[data-new2]')!.addEventListener('click', () => (reports.length ? showEditor() : o.onCreate()));
      return;
    }
    list.innerHTML = schedules
      .map((s) => {
        const on = s.status === 'active';
        const nextRun = on ? upcomingRuns(s, 1)[0] : undefined;
        return `<article class="pe-sched${on ? '' : ' off'}" data-id="${esc(s.id ?? '')}">
          <span class="pe-saved-icon">${svg('calendar')}</span>
          <div class="pe-saved-text">
            <h3>${esc(s.name)}</h3>
            <p>${esc(sentence(s))}</p>
            <p class="pe-muted">${s.recipients.length} recipient${s.recipients.length === 1 ? '' : 's'} · ${on ? (nextRun ? `next: ${esc(runText(nextRun))}` : 'no more runs: the end date has passed') : 'off: it won’t run until you turn it on'}</p>
          </div>
          <div class="pe-saved-actions">
            <label class="pe-switch" title="${on ? 'On: runs on its schedule' : 'Off: doesn’t run'}"><input type="checkbox" role="switch" data-toggle ${on ? 'checked' : ''} aria-label="Schedule for ${esc(s.name)} on" /><span class="track"></span><b>${on ? 'On' : 'Off'}</b></label>
            <button type="button" class="pe-btn small" data-edit>${svg('edit')} Edit</button>
            <span class="pe-delete"><button type="button" class="pe-icon-btn dark" data-delete title="Delete" aria-label="Delete schedule">${svg('trash')}</button></span>
          </div>
        </article>`;
      })
      .join('');
    for (const el of list.querySelectorAll<HTMLElement>('.pe-sched')) {
      const s = schedules.find((x) => x.id === el.dataset.id)!;
      el.querySelector('[data-edit]')!.addEventListener('click', () => showEditor(s));
      const toggle = el.querySelector<HTMLInputElement>('[data-toggle]')!;
      toggle.addEventListener('change', async () => {
        toggle.disabled = true;
        // turning one on needs someone to send it to
        if (toggle.checked && !s.recipients.length) {
          toggle.checked = false;
          toggle.disabled = false;
          showEditor(s);
          return;
        }
        try {
          const { schedule } = await saveSchedule({ ...s, status: toggle.checked ? 'active' : 'paused' });
          schedules = schedules.map((x) => (x.id === schedule.id ? schedule : x));
        } finally {
          showList();
        }
      });
      el.querySelector('[data-delete]')!.addEventListener('click', () => {
        const slot = el.querySelector<HTMLElement>('.pe-delete')!;
        slot.innerHTML = `<span class="pe-confirm">Delete this schedule? <button type="button" class="pe-btn danger small" data-yes>Delete</button><button type="button" class="pe-btn small" data-no>Keep</button></span>`;
        slot.querySelector('[data-no]')!.addEventListener('click', showList);
        slot.querySelector('[data-yes]')!.addEventListener('click', async () => {
          await deleteSchedule(s.id!);
          schedules = schedules.filter((x) => x.id !== s.id);
          showList();
        });
      });
    }
  };

  const showEditor = (existing?: Schedule, forReport?: SavedReport) => {
    const first = forReport ?? reports.find((r) => r.id === existing?.reportId) ?? reports[0];
    const s: Schedule = existing
      ? structuredClone(existing)
      : {
          reportId: first.id,
          name: first.name,
          dashboard: first.dashboard,
          formats: ['pdf'],
          recipients: [],
          frequency: 'weekly',
          day: 'Monday',
          time: '09:00',
          timeZone: timeZone(),
          startDate: today(),
          subject: `${first.name} - Auto Delivery`,
          message: `Hi Team,\n\nPlease find attached the ${first.name} report. This is an automated delivery from PixelPrint.\n\nRegards,\nPixelPrint`,
          status: 'active',
        };
    shell(`
      <div class="pe-page-head">
        <div><h1>${existing ? 'Edit schedule' : 'New schedule'}</h1><p>Send a saved report automatically, on a regular basis.</p></div>
      </div>
      ${banner}
      <div class="pe-sched-layout">
        <form class="pe-sched-form" novalidate>
          <section class="pe-box">
            <h2>${svg('file')} Report</h2>
            <label class="pe-f"><span>Saved report *</span><select data-k="report">${reports.map((r) => `<option value="${esc(r.id)}">${esc(r.name)}</option>`).join('')}</select></label>
            <div class="pe-f"><span>Format *</span><div class="pe-pills" data-k="formats" role="radiogroup" aria-label="Format">${SEND_FORMATS.map((f) => `<label class="pe-pill"><input type="radio" name="sched-format" value="${f}" /><i style="background:${FORMAT_LOOK[f].color}"></i>${FORMAT_LOOK[f].label}</label>`).join('')}</div></div>
          </section>
          <section class="pe-box">
            <h2>${svg('user')} Recipients</h2>
            <div class="pe-chips" data-k="chips"><input type="email" placeholder="name@company.com, then Enter" aria-label="Add a recipient" /></div>
            <p class="pe-hint">Type an e-mail address and press Enter or a comma.</p>
          </section>
          <section class="pe-box">
            <h2>${svg('calendar')} When</h2>
            <div class="pe-f"><span>Repeat</span><div class="pe-seg" data-k="frequency">${(['daily', 'weekly', 'monthly'] as Frequency[]).map((f) => `<button type="button" data-v="${f}">${f[0].toUpperCase() + f.slice(1)}</button>`).join('')}</div></div>
            <div class="pe-row3">
              <label class="pe-f" data-k="day-field"><span>Day *</span><select data-k="day"></select></label>
              <label class="pe-f"><span>Time *</span><input data-k="time" type="time" /></label>
              <label class="pe-f"><span>Time zone *</span><select data-k="timeZone">${zones().map((z) => `<option>${esc(z)}</option>`).join('')}</select></label>
            </div>
            <div class="pe-row3">
              <label class="pe-f"><span>Start date *</span><input data-k="startDate" type="date" /></label>
              <label class="pe-f"><span>End date <small>(optional)</small></span><input data-k="endDate" type="date" /></label>
            </div>
          </section>
          <section class="pe-box">
            <h2>${svg('send')} E-mail</h2>
            <label class="pe-f"><span>Subject *</span><input data-k="subject" type="text" maxlength="200" /></label>
            <label class="pe-f"><span>Message</span><textarea data-k="message" rows="6"></textarea></label>
          </section>
        </form>
      </div>
      <p class="pe-error" data-k="error" role="alert" hidden></p>
      <div class="pe-form-actions">
        <button type="button" class="pe-btn" data-cancel>Cancel</button>
        <button type="button" class="pe-btn primary" data-save>${svg('check')} Save schedule</button>
      </div>`);
    const host = ctx.host;
    const $ = <T extends HTMLElement>(k: string) => host.querySelector<T>(`[data-k="${k}"]`)!;
    const report = $<HTMLSelectElement>('report');
    const daySel = $<HTMLSelectElement>('day');
    const error = $<HTMLElement>('error');
    report.value = s.reportId ?? first.id;
    // one format per schedule: the first it had (older schedules may list several)
    const chosen = s.formats.find((f) => SEND_FORMATS.includes(f)) ?? 'pdf';
    for (const box of $('formats').querySelectorAll<HTMLInputElement>('input')) box.checked = box.value === chosen;
    $<HTMLInputElement>('time').value = s.time;
    $<HTMLSelectElement>('timeZone').value = s.timeZone;
    $<HTMLInputElement>('startDate').value = s.startDate;
    $<HTMLInputElement>('endDate').value = s.endDate ?? '';
    $<HTMLInputElement>('subject').value = s.subject;
    $<HTMLTextAreaElement>('message').value = s.message;

    const chips = $('chips');
    const chipInput = chips.querySelector('input')!;
    const drawChips = () => {
      chips.querySelectorAll('.pe-chip-x').forEach((c) => c.remove());
      for (const r of s.recipients) {
        const chip = Object.assign(document.createElement('span'), { className: 'pe-chip-x' });
        chip.innerHTML = `${esc(r)}<button type="button" aria-label="Remove ${esc(r)}">${svg('x')}</button>`;
        chip.querySelector('button')!.addEventListener('click', () => {
          s.recipients = s.recipients.filter((x) => x !== r);
          drawChips();
        });
        chips.insertBefore(chip, chipInput);
      }
    };
    const addChip = () => {
      const parts = chipInput.value.split(/[,;\s]+/).filter(Boolean);
      const bad = parts.filter((p) => !EMAIL.test(p));
      for (const p of parts.filter((p) => EMAIL.test(p))) if (!s.recipients.includes(p)) s.recipients.push(p);
      chipInput.value = bad.join(', ');
      chipInput.classList.toggle('bad', bad.length > 0);
      drawChips();
    };
    chipInput.addEventListener('keydown', (e) => {
      if (e.key === 'Enter' || e.key === ',') {
        e.preventDefault();
        addChip();
      } else if (e.key === 'Backspace' && !chipInput.value && s.recipients.length) {
        s.recipients.pop();
        drawChips();
      }
    });
    chipInput.addEventListener('blur', addChip);
    chips.addEventListener('click', () => chipInput.focus());
    drawChips();

    const drawDays = () => {
      const options = s.frequency === 'weekly' ? DAYS.map((d) => [d, d]) : Array.from({ length: 28 }, (_, i) => [String(i + 1), ordinal(i + 1)]);
      daySel.innerHTML = options.map(([v, t]) => `<option value="${v}">${t}</option>`).join('');
      if (!options.some(([v]) => v === s.day)) s.day = options[0][0];
      daySel.value = s.day;
      $('day-field').hidden = s.frequency === 'daily';
      $('frequency')
        .querySelectorAll<HTMLButtonElement>('button')
        .forEach((b) => b.setAttribute('aria-pressed', String(b.dataset.v === s.frequency)));
    };
    const read = () => {
      const r = reports.find((x) => x.id === report.value);
      if (r) Object.assign(s, { reportId: r.id, name: r.name, dashboard: r.dashboard });
      s.formats = [...$('formats').querySelectorAll<HTMLInputElement>('input:checked')].slice(0, 1).map((b) => b.value as FileFormat);
      s.day = daySel.value;
      s.time = $<HTMLInputElement>('time').value || '09:00';
      s.timeZone = $<HTMLSelectElement>('timeZone').value;
      s.startDate = $<HTMLInputElement>('startDate').value || today();
      s.endDate = $<HTMLInputElement>('endDate').value || undefined;
      s.subject = $<HTMLInputElement>('subject').value;
      s.message = $<HTMLTextAreaElement>('message').value;
    };
    $('frequency')
      .querySelectorAll<HTMLButtonElement>('button')
      .forEach((b) =>
        b.addEventListener('click', () => {
          s.frequency = b.dataset.v as Frequency;
          drawDays();
        }),
      );
    report.addEventListener('change', () => {
      const r = reports.find((x) => x.id === report.value);
      if (r && !existing) $<HTMLInputElement>('subject').value = `${r.name} - Auto Delivery`;
    });
    drawDays();

    const save = async () => {
      addChip();
      read();
      // a draft from before On/Off is saved On
      const status: Schedule['status'] = s.status === 'paused' ? 'paused' : 'active';
      const problem = !s.formats.length
        ? 'Pick a format.'
        : !s.recipients.length
          ? 'Add at least one recipient.'
          : !s.subject.trim()
            ? 'Give the e-mail a subject.'
            : s.endDate && s.endDate < s.startDate
              ? 'The end date is before the start date.'
              : '';
      if (problem) {
        error.textContent = problem;
        error.hidden = false;
        return;
      }
      error.hidden = true;
      try {
        const { schedule } = await saveSchedule({ ...s, status });
        schedules = [...schedules.filter((x) => x.id !== schedule.id), schedule];
        showList();
      } catch (err) {
        error.textContent = err instanceof Error ? err.message : String(err);
        error.hidden = false;
      }
    };
    host.querySelector('[data-cancel]')!.addEventListener('click', showList);
    host.querySelector('[data-save]')!.addEventListener('click', () => void save());
  };

  shell(`<p class="pe-muted">Loading schedules…</p>`);
  Promise.all([listReports({ files: false }), listSchedules()]) // the reports' kept files aren't shown here
    .then(([r, sc]) => {
      reports = r.reports;
      schedules = sc.schedules;
      if (o.report && reports.some((x) => x.id === o.report!.id)) showEditor(undefined, reports.find((x) => x.id === o.report!.id));
      else showList();
    })
    .catch((err: unknown) => shell(`<div class="pe-page-head"><div><h1>Schedules</h1></div></div>${offline(err)}`));
}

export type { IconName };
