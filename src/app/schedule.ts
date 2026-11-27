// Step 5 of the report wizard: Schedule. UI ONLY for now: the schedule is kept in the project
// folder (saved-reports/schedules.json) but nothing sends it yet.

import { icon } from '../ui/icons';
import { FORMATS, type ReportFormat } from '../ui/panelChrome';
import { HelperError } from './session';
import { saveSchedule, upcomingRuns, type Frequency, type Schedule } from './store';

export interface ScheduleOptions {
  name: string; // the report's name
  dashboard: string;
  formats: ReportFormat[];
  reportId?: string;
  existing?: Schedule;
  onSaved(s: Schedule): void;
  onBack(): void;
}

const DAYS = ['Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday', 'Saturday', 'Sunday'];
const EMAIL = /^[^\s@]+@[^\s@]+\.[^\s@]+$/;
const FORMAT_ORDER: ReportFormat[] = ['pdf', 'pptx', 'xlsx', 'docx'];

function localTimeZone(): string {
  try {
    return Intl.DateTimeFormat().resolvedOptions().timeZone || 'UTC';
  } catch {
    return 'UTC';
  }
}
const today = () => {
  const d = new Date();
  return `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}-${String(d.getDate()).padStart(2, '0')}`;
};
const fmtTime = (hhmm: string) => {
  const [h, m] = hhmm.split(':').map(Number);
  return new Date(2000, 0, 1, h || 0, m || 0).toLocaleTimeString(undefined, { hour: '2-digit', minute: '2-digit' });
};
const fmtRun = (d: Date) => d.toLocaleString(undefined, { weekday: 'short', day: '2-digit', month: 'short', year: 'numeric', hour: '2-digit', minute: '2-digit' });

export function renderSchedule(host: HTMLElement, o: ScheduleOptions): void {
  const s: Schedule = o.existing
    ? structuredClone(o.existing)
    : {
        name: o.name,
        reportId: o.reportId,
        dashboard: o.dashboard,
        formats: o.formats.filter((f) => f !== 'csv').length ? o.formats.filter((f) => f !== 'csv') : ['pdf'],
        recipients: [],
        allowRecipientEdits: false,
        frequency: 'weekly',
        day: 'Monday',
        time: '09:00',
        timeZone: localTimeZone(),
        startDate: today(),
        subject: `${o.name} - Auto Delivery`,
        message: `Hi Team,\n\nPlease find attached the ${o.name}. This is an automated delivery from PixelPrint.\n\nRegards,\nPixelPrint`,
        attachFiles: true,
        latestData: true,
        includeFilters: true,
        editableObjects: true,
        status: 'draft',
      };

  host.innerHTML = `
    <div class="screen-head"><div class="grow"><h1>5. Schedule</h1><p>Send this report automatically, on a regular basis.</p></div></div>
    <div class="banner warn" style="margin-bottom:16px">${icon('info')}<span>Delivery isn't connected yet: the schedule is saved in the project folder but no e-mails are sent.</span></div>
    <div class="schedule-layout">
      <div>
        <section class="pp-card pp-card-pad">
          <h2>${icon('doc')} Report details</h2>
          <div class="pp-row">
            <label class="pp-field"><span>Report name *</span><input data-k="name" type="text" /></label>
            <label class="pp-field"><span>Workbook / dashboard</span><input data-k="dashboard" type="text" disabled /></label>
          </div>
          <div class="pp-field"><span class="pp-label">Formats *</span><div class="format-picks" data-k="formats"></div></div>
        </section>
        <section class="pp-card pp-card-pad">
          <h2>${icon('user')} Recipients</h2>
          <div class="chips" data-k="chips"><input type="email" placeholder="Add recipient (e.g. user@company.com), then Enter" aria-label="Add recipient" /></div>
          <p class="pp-help" data-k="chip-note">Type an e-mail address and press Enter or comma.</p>
          <label class="inline"><input data-k="allowRecipientEdits" type="checkbox" /> Allow recipients to edit the e-mail list later</label>
        </section>
        <section class="pp-card pp-card-pad">
          <h2>${icon('calendar')} Schedule pattern</h2>
          <div class="pp-field"><span class="pp-label">Repeat</span><div class="segmented" data-k="frequency"></div></div>
          <div class="pp-row">
            <label class="pp-field" data-k="day-field"><span>Day *</span><select data-k="day"></select></label>
            <label class="pp-field"><span>Time *</span><input data-k="time" type="time" /></label>
            <label class="pp-field"><span>Time zone *</span><select data-k="timeZone"></select></label>
          </div>
          <div class="pp-row">
            <label class="pp-field"><span>Start date *</span><input data-k="startDate" type="date" /></label>
            <div class="pp-field"><span class="pp-label">End date</span>
              <label class="pp-switch"><input data-k="hasEnd" type="checkbox" /> <span>Stop on a date</span></label>
              <input data-k="endDate" type="date" hidden />
            </div>
          </div>
        </section>
        <section class="pp-card pp-card-pad">
          <h2>${icon('send')} Delivery options</h2>
          <label class="pp-field"><span>Subject line *</span><input data-k="subject" type="text" /></label>
          <label class="pp-field"><span>Message *</span><textarea data-k="message" rows="6"></textarea></label>
          <div class="pp-row">
            <label class="inline"><input data-k="attachFiles" type="checkbox" /> Attach report files</label>
            <label class="inline"><input data-k="latestData" type="checkbox" /> Use latest workbook data at send time</label>
            <label class="inline"><input data-k="includeFilters" type="checkbox" /> Include filters and parameters summary</label>
            <label class="inline"><input data-k="editableObjects" type="checkbox" /> Export visuals as editable objects where supported; otherwise as images</label>
          </div>
        </section>
        <div class="banner ok" data-k="sentence"></div>
        <p class="login-error" data-k="error" hidden></p>
      </div>
      <aside>
        <section class="pp-card pp-card-pad">
          <h2>${icon('eye')} Report preview</h2>
          <div class="report-thumb"><small>${icon('bars')} PixelPrint</small><b data-k="thumb-name"></b><span data-k="thumb-dash"></span></div>
        </section>
        <section class="pp-card pp-card-pad">
          <h2>${icon('doc')} Schedule summary</h2>
          <table class="summary-table" data-k="summary"></table>
        </section>
        <section class="pp-card pp-card-pad">
          <h2>${icon('calendar')} Upcoming runs</h2>
          <table class="pp-table" data-k="runs"></table>
        </section>
        <div class="banner info">${icon('info')}<span><b>Editable export support:</b> charts and tables are exported as editable in PowerPoint, Excel and Word when supported. Unsupported visuals are exported as high-quality images.</span></div>
      </aside>
    </div>
    <div class="app-actions" style="margin:18px -32px -32px;position:sticky;bottom:-32px">
      <button type="button" class="pp-btn" data-k="back">${icon('arrowLeft')}<span>Back</span></button>
      <span class="grow"></span>
      <button type="button" class="pp-btn" data-k="save">Save schedule</button>
      <button type="button" class="pp-btn blue" data-k="activate">${icon('calendar')}<span>Activate schedule</span></button>
    </div>`;

  const q = <T extends HTMLElement = HTMLInputElement>(k: string) => host.querySelector<T>(`[data-k="${k}"]`)!;
  const text = (k: 'name' | 'subject' | 'time' | 'startDate') => {
    const input = q(k);
    input.value = s[k] ?? '';
    input.addEventListener('input', () => {
      s[k] = input.value;
      update();
    });
  };
  text('name');
  text('subject');
  text('time');
  text('startDate');
  q('dashboard').value = s.dashboard;
  const message = q<HTMLTextAreaElement>('message');
  message.value = s.message;
  message.addEventListener('input', () => (s.message = message.value));
  for (const k of ['allowRecipientEdits', 'attachFiles', 'latestData', 'includeFilters', 'editableObjects'] as const) {
    const box = q(k);
    box.checked = s[k];
    box.addEventListener('change', () => (s[k] = box.checked));
  }

  // formats
  const picks = q<HTMLDivElement>('formats');
  for (const f of FORMAT_ORDER) {
    const label = Object.assign(document.createElement('label'), { className: 'format-pick' });
    const box = Object.assign(document.createElement('input'), { type: 'checkbox', checked: s.formats.includes(f) });
    box.addEventListener('change', () => {
      s.formats = FORMAT_ORDER.filter((x) => (x === f ? box.checked : s.formats.includes(x)));
      update();
    });
    label.append(box);
    label.insertAdjacentHTML('beforeend', `${icon(FORMATS[f].icon)}<span>${FORMATS[f].name}</span>`);
    picks.appendChild(label);
  }

  // recipients as chips
  const chips = q<HTMLDivElement>('chips');
  const entry = chips.querySelector('input')!;
  const drawChips = () => {
    chips.querySelectorAll('.chip').forEach((c) => c.remove());
    s.recipients.forEach((r, i) => {
      const chip = Object.assign(document.createElement('span'), { className: `chip${EMAIL.test(r) ? '' : ' bad'}`, title: EMAIL.test(r) ? r : 'Not an e-mail address' });
      chip.append(r);
      const x = Object.assign(document.createElement('button'), { type: 'button', innerHTML: icon('close'), title: `Remove ${r}` });
      x.setAttribute('aria-label', `Remove ${r}`);
      x.addEventListener('click', () => {
        s.recipients.splice(i, 1);
        drawChips();
        update();
      });
      chip.appendChild(x);
      chips.insertBefore(chip, entry);
    });
  };
  const addFromEntry = () => {
    const parts = entry.value.split(/[,;\s]+/).map((p) => p.trim()).filter(Boolean);
    for (const p of parts) if (!s.recipients.includes(p)) s.recipients.push(p);
    entry.value = '';
    drawChips();
    update();
  };
  entry.addEventListener('keydown', (e) => {
    if (e.key === 'Enter' || e.key === ',' || e.key === ';') {
      e.preventDefault();
      addFromEntry();
    } else if (e.key === 'Backspace' && !entry.value && s.recipients.length) {
      s.recipients.pop();
      drawChips();
      update();
    }
  });
  entry.addEventListener('blur', addFromEntry);
  chips.addEventListener('click', (e) => e.target === chips && entry.focus());
  drawChips();

  // frequency
  const freq = q<HTMLDivElement>('frequency');
  const day = q<HTMLSelectElement>('day');
  const drawDays = () => {
    day.replaceChildren(
      ...(s.frequency === 'monthly' ? Array.from({ length: 28 }, (_, i) => String(i + 1)) : DAYS).map((d) => Object.assign(document.createElement('option'), { value: d, textContent: s.frequency === 'monthly' ? `Day ${d} of the month` : d })),
    );
    if (s.frequency === 'monthly' && !/^\d+$/.test(s.day)) s.day = '1';
    if (s.frequency === 'weekly' && !DAYS.includes(s.day)) s.day = 'Monday';
    day.value = s.day;
    q('day-field').hidden = s.frequency === 'daily';
  };
  for (const f of ['daily', 'weekly', 'monthly'] as Frequency[]) {
    const b = Object.assign(document.createElement('button'), { type: 'button', textContent: f[0].toUpperCase() + f.slice(1) });
    b.setAttribute('aria-pressed', String(s.frequency === f));
    b.addEventListener('click', () => {
      s.frequency = f;
      freq.querySelectorAll('button').forEach((x) => x.setAttribute('aria-pressed', String(x === b)));
      drawDays();
      update();
    });
    freq.appendChild(b);
  }
  day.addEventListener('change', () => {
    s.day = day.value;
    update();
  });
  drawDays();

  // time zones
  const tz = q<HTMLSelectElement>('timeZone');
  let zones: string[] = [];
  try {
    zones = (Intl as unknown as { supportedValuesOf?: (k: string) => string[] }).supportedValuesOf?.('timeZone') ?? [];
  } catch {
    zones = [];
  }
  if (!zones.includes(s.timeZone)) zones = [s.timeZone, ...zones];
  if (!zones.length) zones = [s.timeZone, 'UTC'];
  tz.replaceChildren(...zones.map((z) => Object.assign(document.createElement('option'), { value: z, textContent: z })));
  tz.value = s.timeZone;
  tz.addEventListener('change', () => {
    s.timeZone = tz.value;
    update();
  });

  // end date
  const hasEnd = q('hasEnd');
  const end = q('endDate');
  hasEnd.checked = !!s.endDate;
  end.hidden = !s.endDate;
  end.value = s.endDate ?? '';
  hasEnd.addEventListener('change', () => {
    end.hidden = !hasEnd.checked;
    s.endDate = hasEnd.checked ? end.value || s.startDate : undefined;
    end.value = s.endDate ?? '';
    update();
  });
  end.addEventListener('input', () => {
    s.endDate = end.value || undefined;
    update();
  });

  // summary, upcoming runs, the sentence
  function update(): void {
    const runs = upcomingRuns(s, 4);
    const freqText = s.frequency === 'weekly' ? `Weekly (every ${s.day})` : s.frequency === 'monthly' ? `Monthly (day ${s.day})` : 'Daily';
    const valid = s.recipients.filter((r) => EMAIL.test(r));
    const formats = s.formats.map((f) => FORMATS[f].label).join(', ') || '—';
    q('thumb-name').textContent = s.name || 'Untitled report';
    q('thumb-dash').textContent = s.dashboard;
    q<HTMLTableElement>('summary').innerHTML = '';
    const rows: Array<[string, string]> = [
      ['Next run', runs[0] ? fmtRun(runs[0]) : '—'],
      ['Frequency', freqText],
      ['Formats', formats],
      ['Recipients', `${valid.length} recipient${valid.length === 1 ? '' : 's'}`],
      ['Status', s.status === 'active' ? 'Active' : s.status === 'paused' ? 'Paused' : 'Draft'],
    ];
    for (const [a, b] of rows) {
      const tr = q<HTMLTableElement>('summary').insertRow();
      tr.insertCell().textContent = a;
      tr.insertCell().textContent = b;
    }
    const runsTable = q<HTMLTableElement>('runs');
    runsTable.innerHTML = '<tr><th>#</th><th>Run date &amp; time</th></tr>';
    runs.forEach((r, i) => {
      const tr = runsTable.insertRow();
      tr.insertCell().textContent = String(i + 1);
      tr.insertCell().textContent = fmtRun(r);
    });
    if (!runs.length) runsTable.insertRow().insertCell().textContent = 'No runs in this period';
    const when = s.frequency === 'weekly' ? `every ${s.day}` : s.frequency === 'monthly' ? `on day ${s.day} of every month` : 'every day';
    q('sentence').innerHTML = `${icon('check')}<span></span>`;
    q('sentence').querySelector('span')!.textContent = `This report will be sent ${when} at ${fmtTime(s.time)} (${s.timeZone}) to ${valid.length} recipient${valid.length === 1 ? '' : 's'} in ${formats} format${s.formats.length === 1 ? '' : 's'}.`;
  }
  update();

  function problems(): string[] {
    const out: string[] = [];
    if (!s.name.trim()) out.push('Give the report a name.');
    if (!s.formats.length) out.push('Pick at least one format.');
    if (!s.recipients.length) out.push('Add at least one recipient.');
    const bad = s.recipients.filter((r) => !EMAIL.test(r));
    if (bad.length) out.push(`Not e-mail addresses: ${bad.join(', ')}.`);
    if (!s.subject.trim()) out.push('Write a subject line.');
    if (!s.startDate) out.push('Pick a start date.');
    if (s.endDate && s.endDate < s.startDate) out.push('The end date is before the start date.');
    return out;
  }

  async function store(status: Schedule['status']): Promise<void> {
    addFromEntry();
    const error = q('error');
    const issues = status === 'active' ? problems() : s.name.trim() ? [] : ['Give the report a name.'];
    if (issues.length) {
      error.textContent = issues.join(' ');
      error.hidden = false;
      return;
    }
    error.hidden = true;
    try {
      const { schedule } = await saveSchedule({ ...s, status });
      Object.assign(s, schedule);
      update();
      o.onSaved(schedule);
    } catch (err) {
      error.textContent = err instanceof HelperError ? err.message : String(err);
      error.hidden = false;
    }
  }
  q('save').addEventListener('click', () => void store(s.status === 'active' ? 'active' : 'draft'));
  q('activate').addEventListener('click', () => void store('active'));
  q('back').addEventListener('click', () => o.onBack());
}
