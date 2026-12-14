// The selected visual's settings in the builder's right panel, in sections that open and close:
// Columns (show, rename, order, format, totals, group), Table style (font, text size, colours),
// Conditional formatting (colour scales and highlight rules) for a table; the chart's type, axis
// and measures for a chart. Every
// change goes into the visual's own settings (saved with the report) and redraws it.

import type { ShowAs } from '../app/store';
import { COLOR_NAMES, defaultAgg, isDateType, isNumberType, TABLEAU_10 } from '../charts/model';
import { cleanColumnName } from '../report/columns';
import { describeRule, describeScale, NUMBER_OPS, SCALE_PRESETS, STYLES, TEXT_OPS, type CondRule, type RuleOp, type ScalePresetId, type StyleId } from '../report/conditional';
import { PRESETS } from '../report/formats';
import { cleanTableStyle, describeTableStyle, TABLE_FONTS, TABLE_SIZES, tableLook, tableSize, type TableFont, type TableStyle } from '../report/tableStyle';
import { themeOf, type ReportThemeId } from '../report/theme';
import { defaultColumn, type ChartAgg, type ChartSetting, type ChartType, type ColumnSetting, type SeriesKind, type SheetSetting, type TimeGrain, type TotalKind } from '../report/template';

const esc = (s: string) => s.replace(/[&<>"]/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' })[c]!);

export interface VisualColumn {
  name: string;
  id?: string;
  dataType: string;
}

export interface VisualPanelOptions {
  setting: SheetSetting;
  columns: VisualColumn[];
  show: ShowAs;
  onChange(setting: SheetSetting): void;
  /** sections the person opened (kept while they click around) */
  open: Set<string>;
  /** "Suggest from the sheet": a chart like the Tableau sheet's own (undefined: it isn't a chart) */
  suggest?: () => Promise<{ chart: ChartSetting; why: string[] } | undefined>;
  /** the report's brand colour and table style, to show what a table looks like when its own style leaves a colour unset */
  look?: { brand: string; theme?: ReportThemeId };
  /** "Use this style for every table": gives the style to the report's other tables; resolves to how many */
  applyStyleToAll?: (style: TableStyle | undefined) => Promise<number>;
}

const svg = (d: string) => `<svg viewBox="0 0 16 16" width="14" height="14" fill="none" stroke="currentColor" stroke-width="1.6" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">${d}</svg>`;
const IC = {
  table: svg('<rect x="2" y="3" width="12" height="10" rx="1.5"/><path d="M2 6.5h12M2 10h12M6.5 3v10"/>'),
  form: svg('<rect x="2" y="2.5" width="12" height="11" rx="1.5"/><path d="M4.5 5.5h2.5M8.5 5.5h3M4.5 8h2.5M8.5 8h3M4.5 10.5h2.5M8.5 10.5h3"/>'),
  eye: svg('<path d="M1.5 8s2.4-4.5 6.5-4.5S14.5 8 14.5 8 12.1 12.5 8 12.5 1.5 8 1.5 8z"/><circle cx="8" cy="8" r="1.8"/>'),
  eyeOff: svg('<path d="M2 2l12 12M6.6 6.7A1.8 1.8 0 0 0 9.3 9.4M4.3 4.6C2.6 5.8 1.5 8 1.5 8s2.4 4.5 6.5 4.5c1.4 0 2.6-.5 3.6-1.2M7 3.6c.3 0 .7-.1 1-.1 4.1 0 6.5 4.5 6.5 4.5s-.5 1-1.5 2.1"/>'),
  grip: '<svg viewBox="0 0 16 16" width="12" height="12" fill="currentColor" aria-hidden="true"><circle cx="6" cy="4" r="1.1"/><circle cx="10" cy="4" r="1.1"/><circle cx="6" cy="8" r="1.1"/><circle cx="10" cy="8" r="1.1"/><circle cx="6" cy="12" r="1.1"/><circle cx="10" cy="12" r="1.1"/></svg>',
  up: svg('<path d="M4 10l4-4 4 4"/>'),
  down: svg('<path d="M4 6l4 4 4-4"/>'),
};
/** What kind of values a column holds, as a small badge. */
const kindBadge = (dataType: string | undefined) => (isNumberType(dataType) ? ['#', 'Number'] : isDateType(dataType) ? ['Date', 'Date'] : ['Abc', 'Text']);

const COLOURS: Array<[string, string]> = [['', 'Automatic'], ['brand', 'Brand colour'], ...TABLEAU_10.map((hex, i): [string, string] => [hex, COLOR_NAMES[i]])];

/** The sections for this visual; call again after a change of "show as". */
export function visualSections(o: VisualPanelOptions): HTMLElement[] {
  const s = withAllColumns(structuredClone(o.setting), o.columns);
  const types = new Map(o.columns.map((c) => [c.name, c.dataType]));
  const label = (c: { name: string; label?: string }) => c.label?.trim() || cleanColumnName(c.name);
  let timer = 0;
  let suggestedWhy = ''; // what "Suggest from the sheet" read, shown until the panel closes
  /** typing: a moment later; a click: now */
  const summaries: Array<[HTMLElement, () => string]> = [];
  const resummarize = () => summaries.forEach(([el, f]) => (el.textContent = f()));
  const changed = (soon = false) => {
    clearTimeout(timer);
    resummarize();
    if (soon) timer = window.setTimeout(() => o.onChange(structuredClone(s)), 450);
    else o.onChange(structuredClone(s));
  };
  const out: HTMLElement[] = [];
  const add = (id: string, title: string, summary: () => string, fill: (body: HTMLElement) => void) => {
    const el = section(id, title, summary(), o.open, fill);
    summaries.push([el.querySelector<HTMLElement>('summary small')!, summary]);
    out.push(el);
  };

  if (o.show === 'table') {
    add('layout', 'Layout', () => layoutSummary(), (body) => layoutBody(body));
    add('columns', 'Columns', () => `${s.columns.filter((c) => c.show).length} of ${s.columns.length} shown${s.columns.some((c) => c.group) ? ' · grouped' : ''}`, (body) => columnsBody(body));
    add('style', 'Table style', () => describeTableStyle(s.style), (body) => styleBody(body));
    add('format', 'Conditional formatting', () => {
      const ruleCount = s.columns.reduce((n, c) => n + (c.rules?.length ?? 0) + (c.scale ? 1 : 0), 0);
      return ruleCount ? `${ruleCount} rule${ruleCount === 1 ? '' : 's'}` : 'Colour scales and highlights';
    }, (body) => formatBody(body));
  } else if (o.show === 'chart') {
    add('chart', 'Chart', () => chartSummary(s.chart), (body) => chartBody(body));
  } else if (o.show === 'tableau') {
    add('tableau', 'Tableau visual', () => (s.chart?.title ? s.chart.title : 'Title: automatic'), (body) => tableauBody(body));
  }
  return out;

  // ------------------------------------------------------------ layout (Table or Form)
  function layoutSummary(): string {
    if (s.layout !== 'form') return `Table${s.pageBreakPerGroup && s.columns.some((c) => c.group) ? ' · a page per group' : ''}`;
    return `Form · ${s.formPerLine ?? 2} per line${s.formPageBreak ? ' · a page per record' : ''}`;
  }
  function layoutBody(body: HTMLElement) {
    const form = s.layout === 'form';
    body.innerHTML = `
      <div class="bd-pills" role="radiogroup" aria-label="Layout"><button type="button" role="radio" data-l="table" aria-checked="${!form}">${IC.table}Table</button><button type="button" role="radio" data-l="form" aria-checked="${form}">${IC.form}Form</button></div>
      <small class="bd-note">${form ? 'Each row as a block of "Label: value" pairs, like a statement or a record card.' : 'Rows and columns, with headings.'}</small>
      ${
        form
          ? `<label class="bd-f"><span>Pairs per line</span><select data-k="per"><option value="1">1</option><option value="2">2</option><option value="3">3</option></select></label>
        <label class="bd-f"><span>Record title</span><select data-k="rtitle"><option value="">None</option>${s.columns.map((c) => `<option value="${esc(c.name)}">${esc(label(c))}</option>`).join('')}</select></label>
        <label class="bd-check small"><input type="checkbox" data-k="rpage" /> <span><b>One record per page</b><small>Each record starts a new page or slide</small></span></label>`
          : ''
      }`;
    const q = <T extends HTMLElement>(k: string) => body.querySelector<T>(`[data-k="${k}"]`);
    body.querySelectorAll<HTMLButtonElement>('[data-l]').forEach((b) =>
      b.addEventListener('click', () => {
        s.layout = b.dataset.l === 'form' ? 'form' : undefined;
        changed();
        layoutBody(body);
      }),
    );
    const per = q<HTMLSelectElement>('per');
    if (per) {
      per.value = String(s.formPerLine ?? 2);
      per.addEventListener('change', () => {
        s.formPerLine = Number(per.value) as 1 | 2 | 3;
        changed();
      });
    }
    const rtitle = q<HTMLSelectElement>('rtitle');
    if (rtitle) {
      rtitle.value = s.columns.find((c) => c.recordTitle)?.name ?? '';
      rtitle.addEventListener('change', () => {
        for (const c of s.columns) {
          if (rtitle.value && c.name === rtitle.value) c.recordTitle = true;
          else delete c.recordTitle;
        }
        changed();
      });
    }
    const rpage = q<HTMLInputElement>('rpage');
    if (rpage) {
      rpage.checked = !!s.formPageBreak;
      rpage.addEventListener('change', () => {
        s.formPageBreak = rpage.checked;
        changed();
      });
    }
  }

  // ------------------------------------------------------------ table style (Table or Form)
  function styleBody(body: HTMLElement) {
    const report = o.look ? themeOf(o.look.theme) : undefined;
    const colours: Array<{ k: 'text' | 'headFill' | 'headText'; label: string; auto: string }> = [
      { k: 'text', label: 'Text colour', auto: 'Automatic' },
      { k: 'headFill', label: 'Header background', auto: 'Report style' },
      { k: 'headText', label: 'Header text', auto: 'Automatic' },
    ];
    body.innerHTML = `
      <div class="bd-f"><span>Font</span><div class="bd-pills bd-fonts" role="radiogroup" aria-label="Font">${(Object.keys(TABLE_FONTS) as TableFont[])
        .map((f) => `<button type="button" role="radio" data-font="${f}" style="font-family:${esc(TABLE_FONTS[f].css)}" title="${esc(TABLE_FONTS[f].label)}"><span>${esc(TABLE_FONTS[f].label)}</span></button>`)
        .join('')}</div></div>
      <div class="bd-f"><span>Text size</span><div class="bd-size"><button type="button" class="bd-mini" data-k="smaller" title="Smaller text" aria-label="Smaller text">−</button><select data-k="size" aria-label="Text size"></select><button type="button" class="bd-mini" data-k="bigger" title="Bigger text" aria-label="Bigger text">+</button></div></div>
      <div class="bd-tcolors">${colours
        .map((c) => `<div class="bd-tcolor" data-c="${c.k}"><span>${c.label}</span><span class="bd-color"><input type="color" aria-label="${c.label}" /><small class="bd-tauto">${c.auto}</small><button type="button" class="bd-link" title="Back to ${c.auto.toLowerCase()}">${c.auto}</button></span></div>`)
        .join('')}</div>
      <label class="bd-row"><span>Striped rows</span><select data-k="stripes"><option value="">Report style${report ? ` (${report.zebra ? 'on' : 'off'})` : ''}</option><option value="on">On</option><option value="off">Off</option></select></label>
      <small class="bd-note">Bigger text shows fewer rows on each page; the rest continue on the next pages, in every format.</small>
      <div class="bd-style-acts">${o.applyStyleToAll ? '<button type="button" class="bd-btn" data-k="all" title="Give the other tables in this report this font, text size and colours">Use this style for every table</button>' : ''}<button type="button" class="bd-link" data-k="reset">Reset to report style</button></div>
      <small class="bd-note" data-k="msg" hidden></small>`;
    const q = <T extends HTMLElement>(k: string) => body.querySelector<T>(`[data-k="${k}"]`)!;
    const size = q<HTMLSelectElement>('size');
    const stripes = q<HTMLSelectElement>('stripes');
    const msg = q<HTMLElement>('msg');
    /** the controls as the style is now (also what an unset colour resolves to) */
    const paint = () => {
      const st = s.style ?? {};
      const font = st.font ?? 'sans';
      body.querySelectorAll<HTMLButtonElement>('[data-font]').forEach((b) => b.setAttribute('aria-checked', String(b.dataset.font === font)));
      const now = tableSize(s.style);
      const sizes = TABLE_SIZES.includes(now) ? TABLE_SIZES : [...TABLE_SIZES, now].sort((a, b) => a - b);
      size.innerHTML = sizes.map((n) => `<option value="${n}">${n} pt${n === 7.5 ? ' (default)' : ''}</option>`).join('');
      size.value = String(now);
      q<HTMLButtonElement>('smaller').disabled = now <= TABLE_SIZES[0];
      q<HTMLButtonElement>('bigger').disabled = now >= TABLE_SIZES[TABLE_SIZES.length - 1];
      const look = o.look ? tableLook(s.style, themeOf(o.look.theme), o.look.brand) : undefined;
      const shown: Record<'text' | 'headFill' | 'headText', string> = {
        text: st.text ?? '#1F2933',
        headFill: st.headFill ?? look?.headFill ?? '#FFFFFF',
        headText: st.headText ?? look?.headText ?? '#1F2933',
      };
      for (const c of colours) {
        const row = body.querySelector<HTMLElement>(`[data-c="${c.k}"]`)!;
        const input = row.querySelector<HTMLInputElement>('input')!;
        if (document.activeElement !== input) input.value = shown[c.k].toLowerCase();
        row.querySelector<HTMLElement>('.bd-tauto')!.hidden = !!st[c.k];
        row.querySelector<HTMLElement>('.bd-link')!.hidden = !st[c.k];
      }
      // no header fill in the report style and none set: say so (the colour box can't show "none")
      const fillAuto = body.querySelector<HTMLElement>('[data-c="headFill"] .bd-tauto')!;
      fillAuto.textContent = look && !look.headFill ? 'Report style (none)' : 'Report style';
      stripes.value = st.stripes === undefined ? '' : st.stripes ? 'on' : 'off';
    };
    /** a change: only what's set is kept (nothing set: no style, the report's look) */
    const set = (patch: Partial<TableStyle>, soon = false) => {
      const next = cleanTableStyle({ ...s.style, ...patch });
      if (next) s.style = next;
      else delete s.style;
      msg.hidden = true;
      changed(soon);
      paint();
    };
    body.querySelectorAll<HTMLButtonElement>('[data-font]').forEach((b) => b.addEventListener('click', () => set({ font: b.dataset.font === 'sans' ? undefined : (b.dataset.font as TableFont) })));
    size.addEventListener('change', () => set({ size: Number(size.value) }));
    const step = (dir: 1 | -1) => {
      const now = tableSize(s.style);
      const to = dir > 0 ? TABLE_SIZES.find((n) => n > now) : [...TABLE_SIZES].reverse().find((n) => n < now);
      if (to !== undefined) set({ size: to });
    };
    q('smaller').addEventListener('click', () => step(-1));
    q('bigger').addEventListener('click', () => step(1));
    for (const c of colours) {
      const row = body.querySelector<HTMLElement>(`[data-c="${c.k}"]`)!;
      const input = row.querySelector<HTMLInputElement>('input')!;
      // dragging in the colour picker fires 'input' all the time: redraw a moment later; 'change' when it closes
      input.addEventListener('input', () => set({ [c.k]: input.value }, true));
      input.addEventListener('change', () => set({ [c.k]: input.value }));
      row.querySelector('.bd-link')!.addEventListener('click', () => set({ [c.k]: undefined }));
    }
    stripes.addEventListener('change', () => set({ stripes: stripes.value === '' ? undefined : stripes.value === 'on' }));
    q('reset').addEventListener('click', () => {
      delete s.style;
      changed();
      styleBody(body);
    });
    body.querySelector<HTMLButtonElement>('[data-k="all"]')?.addEventListener('click', async (e) => {
      const btn = e.currentTarget as HTMLButtonElement;
      btn.disabled = true;
      const n = await o.applyStyleToAll!(cleanTableStyle(s.style)).catch(() => -1);
      if (!body.isConnected) return;
      btn.disabled = false;
      msg.hidden = false;
      msg.textContent = n < 0 ? "Couldn't give the other tables this style." : n === 0 ? 'There are no other tables in this report.' : `Applied to ${n} other table${n === 1 ? '' : 's'}.`;
    });
    paint();
  }

  // ------------------------------------------------------------ Tableau visual
  function tableauBody(body: HTMLElement) {
    // Tableau sends numbers in their field's default format: a format set on the sheet itself
    // (e.g. "$"#,##0,,.00M on a KPI) never reaches PixelPrint, so it can be chosen here
    const nums = s.columns.filter((c) => isNumberType(types.get(c.name)));
    const shared = nums.length && nums.every((c) => c.format === nums[0].format) ? nums[0].format : 'auto';
    const formats = PRESETS.filter((p) => p.kind === 'any' || p.kind === 'number');
    body.innerHTML = `
      <label class="bd-f"><span>Chart title</span><input type="text" data-k="title" maxlength="120" placeholder="Automatic" /></label>
      ${
        nums.length
          ? `<label class="bd-f"><span>Number format</span><select data-k="nfmt">${formats.map((p) => `<option value="${p.id}">${esc(p.id === 'auto' ? 'Auto (as Tableau sends it; KPIs shortened)' : p.label)}</option>`).join('')}</select></label>
      <label class="bd-f" data-k="nsym-row" ${shared.startsWith('cur') ? '' : 'hidden'}><span>Currency symbol</span><input type="text" data-k="nsym" maxlength="4" placeholder="$" /></label>`
          : ''
      }
      <div class="bd-cols-head"><span>KPI tile</span><small>when the sheet is a KPI card</small></div>
      <label class="bd-f"><span>Change arrow</span><select data-k="kchange"><option value="up-good">Up is good (▲ green, ▼ red)</option><option value="up-bad">Up is bad (▲ red, ▼ green)</option><option value="neutral">Neutral (grey)</option></select></label>
      <label class="bd-f"><span>Value colour</span><select data-k="kcolor">${COLOURS.map(([v, n]) => `<option value="${v}">${esc(v === '' ? 'Automatic (navy)' : n)}</option>`).join('')}<option value="#C0392B">Alert red</option></select></label>
      <small class="bd-note">The sheet's own visual, read from Tableau when you export: bars, lines and areas become editable charts; anything else goes in as Tableau's picture. Tableau doesn't pass on a number format or label colours set on the sheet itself: choose them here, or set the number format as the field's default format in the workbook.</small>`;
    const title = body.querySelector<HTMLInputElement>('[data-k="title"]')!;
    title.value = s.chart?.title ?? '';
    title.addEventListener('input', () => {
      s.chart ??= { placement: 'only', source: 'tableau', type: 'column', series: [], grain: 'none', height: 'M', legend: true, labels: false };
      s.chart.title = title.value;
      changed(true);
    });
    const chartOf = () => (s.chart ??= { placement: 'only', source: 'tableau', type: 'column', series: [], grain: 'none', height: 'M', legend: true, labels: false });
    const kchange = body.querySelector<HTMLSelectElement>('[data-k="kchange"]')!;
    kchange.value = s.chart?.kpiChange ?? 'up-good';
    kchange.addEventListener('change', () => {
      chartOf().kpiChange = kchange.value as 'up-good' | 'up-bad' | 'neutral';
      changed();
    });
    const kcolor = body.querySelector<HTMLSelectElement>('[data-k="kcolor"]')!;
    kcolor.value = s.chart?.kpiColor ?? '';
    kcolor.addEventListener('change', () => {
      chartOf().kpiColor = kcolor.value;
      changed();
    });
    const nfmt = body.querySelector<HTMLSelectElement>('[data-k="nfmt"]');
    const nsym = body.querySelector<HTMLInputElement>('[data-k="nsym"]');
    const symRow = body.querySelector<HTMLElement>('[data-k="nsym-row"]');
    if (nfmt && nsym && symRow) {
      nfmt.value = shared;
      nsym.value = nums.find((c) => c.symbol)?.symbol ?? '';
      nfmt.addEventListener('change', () => {
        for (const c of nums) c.format = nfmt.value as ColumnSetting['format'];
        symRow.hidden = !nfmt.value.startsWith('cur');
        if (nfmt.value.startsWith('cur') && !nsym.value) {
          nsym.value = '$';
          for (const c of nums) c.symbol = '$';
        }
        changed();
      });
      nsym.addEventListener('input', () => {
        for (const c of nums) c.symbol = nsym.value;
        changed(true);
      });
    }
  }

  // ------------------------------------------------------------ columns
  function columnsBody(body: HTMLElement) {
    const numbers = (c: ColumnSetting) => isNumberType(types.get(c.name));
    const groupBy = s.columns.find((c) => c.group)?.name ?? '';
    body.innerHTML = `
      <div class="bd-colopts">
        <label class="bd-row"><span>Group rows by</span><select data-k="group"><option value="">No grouping</option>${s.columns
          .filter((c) => !numbers(c))
          .map((c) => `<option value="${esc(c.name)}">${esc(label(c))}</option>`)
          .join('')}</select></label>
        <label class="bd-switch" ${groupBy ? '' : 'hidden'}><span>New page for each group</span><input type="checkbox" role="switch" data-k="gpage" /></label>
        <label class="bd-switch"><span>Grand total row <small>for columns with a total</small></span><input type="checkbox" role="switch" data-k="grand" /></label>
      </div>
      <div class="bd-cols-head"><span>Column</span><small>Drag to reorder · click the eye to hide</small></div>
      <div class="bd-cols" role="list"></div>`;
    const group = body.querySelector<HTMLSelectElement>('[data-k="group"]')!;
    group.value = groupBy;
    group.addEventListener('change', () => {
      for (const c of s.columns) {
        if (group.value && c.name === group.value) c.group = true;
        else delete c.group;
      }
      changed();
      columnsBody(body);
    });
    const gpage = body.querySelector<HTMLInputElement>('[data-k="gpage"]')!;
    gpage.checked = !!groupBy && !!s.pageBreakPerGroup;
    gpage.addEventListener('change', () => {
      s.pageBreakPerGroup = gpage.checked;
      changed();
    });
    const grand = body.querySelector<HTMLInputElement>('[data-k="grand"]')!;
    grand.checked = s.grandTotal ?? true;
    grand.addEventListener('change', () => {
      s.grandTotal = grand.checked;
      changed();
    });
    const list = body.querySelector<HTMLElement>('.bd-cols')!;
    const move = (from: number, to: number) => {
      if (to < 0 || to >= s.columns.length || to === from) return;
      const [x] = s.columns.splice(from, 1);
      s.columns.splice(to, 0, x);
      changed();
      drawList();
      list.querySelectorAll<HTMLElement>('.bd-col')[to]?.querySelector<HTMLElement>('[data-k="label"]')?.focus();
    };
    let dragFrom = -1;
    const drawList = () => {
      list.replaceChildren(
        ...s.columns.map((c, i) => {
          const row = document.createElement('div');
          row.className = `bd-col${c.show ? '' : ' off'}${c.group ? ' grouped' : ''}`;
          row.setAttribute('role', 'listitem');
          const num = numbers(c);
          const date = isDateType(types.get(c.name));
          const [badge, kind] = kindBadge(types.get(c.name));
          const formats = PRESETS.filter((p) => p.kind === 'any' || (num && p.kind === 'number') || (date && p.kind === 'date'));
          row.innerHTML = `
            <div class="bd-col-top">
              <span class="bd-grip" title="Drag to reorder" draggable="true">${IC.grip}</span>
              <button type="button" class="bd-eye" data-k="show" aria-pressed="${c.show}" title="${c.show ? 'Shown: click to hide' : 'Hidden: click to show'}" aria-label="Show ${esc(label(c))}">${c.show ? IC.eye : IC.eyeOff}</button>
              <input type="text" data-k="label" maxlength="80" placeholder="${esc(cleanColumnName(c.name))}" aria-label="Column heading" />
              <span class="bd-kind" title="${kind}">${badge}</span>
              <span class="bd-order"><button type="button" data-k="up" title="Move up" aria-label="Move up" ${i === 0 ? 'disabled' : ''}>${IC.up}</button><button type="button" data-k="down" title="Move down" aria-label="Move down" ${i === s.columns.length - 1 ? 'disabled' : ''}>${IC.down}</button></span>
            </div>
            ${
              c.show && (formats.length > 1 || num)
                ? `<div class="bd-col-more">
              ${formats.length > 1 ? `<label><span>Format</span><select data-k="format">${formats.map((p) => `<option value="${p.id}">${esc(p.label)}</option>`).join('')}</select></label>` : ''}
              ${num ? `<label><span>Total</span><select data-k="total"><option value="none">None</option><option value="sum">Sum</option><option value="avg">Average</option><option value="min">Min</option><option value="max">Max</option><option value="count">Count</option></select></label>` : ''}
              ${num && c.format.startsWith('cur') ?`<label class="sym"><span>Symbol</span><input type="text" data-k="symbol" maxlength="4" /></label>` : ''}
            </div>`
                : ''
            }`;
          const q = <T extends HTMLElement>(k: string) => row.querySelector<T>(`[data-k="${k}"]`);
          q('show')!.addEventListener('click', () => {
            c.show = !c.show;
            changed();
            drawList();
          });
          const lab = q<HTMLInputElement>('label')!;
          lab.value = c.label;
          lab.addEventListener('input', () => {
            c.label = lab.value;
            changed(true);
          });
          lab.addEventListener('keydown', (e) => {
            if (!e.altKey || (e.key !== 'ArrowUp' && e.key !== 'ArrowDown')) return;
            e.preventDefault();
            move(i, i + (e.key === 'ArrowUp' ? -1 : 1));
          });
          const fmt = q<HTMLSelectElement>('format');
          if (fmt) {
            fmt.value = c.format;
            fmt.addEventListener('change', () => {
              c.format = fmt.value as ColumnSetting['format'];
              changed();
              drawList();
            });
          }
          const total = q<HTMLSelectElement>('total');
          if (total) {
            total.value = c.total ?? 'none';
            total.addEventListener('change', () => {
              c.total = total.value as TotalKind;
              changed();
            });
          }
          const sym = q<HTMLInputElement>('symbol');
          if (sym) {
            sym.value = c.symbol;
            sym.addEventListener('input', () => {
              c.symbol = sym.value || '$';
              changed(true);
            });
          }
          q('up')!.addEventListener('click', () => move(i, i - 1));
          q('down')!.addEventListener('click', () => move(i, i + 1));
          // drag the grip to reorder
          const grip = row.querySelector<HTMLElement>('.bd-grip')!;
          grip.addEventListener('dragstart', (e) => {
            dragFrom = i;
            row.classList.add('dragging');
            e.dataTransfer?.setData('text/plain', c.name);
            if (e.dataTransfer) {
              e.dataTransfer.effectAllowed = 'move';
              e.dataTransfer.setDragImage(row, 16, 16);
            }
          });
          grip.addEventListener('dragend', () => {
            dragFrom = -1;
            list.querySelectorAll('.bd-col').forEach((x) => x.classList.remove('dragging', 'drop-before', 'drop-after'));
          });
          row.addEventListener('dragover', (e) => {
            if (dragFrom < 0) return;
            e.preventDefault();
            const r = row.getBoundingClientRect();
            const after = e.clientY > r.top + r.height / 2;
            list.querySelectorAll('.bd-col').forEach((x) => x.classList.remove('drop-before', 'drop-after'));
            row.classList.add(after ? 'drop-after' : 'drop-before');
          });
          row.addEventListener('drop', (e) => {
            if (dragFrom < 0) return;
            e.preventDefault();
            const after = row.classList.contains('drop-after');
            const from = dragFrom;
            dragFrom = -1;
            let to = i + (after ? 1 : 0);
            if (from < to) to--;
            move(from, to);
          });
          return row;
        }),
      );
    };
    drawList();
  }

  // ------------------------------------------------------------ conditional formatting
  function formatBody(body: HTMLElement) {
    let adding: { kind: 'scale' | 'rule'; column: string } | undefined;
    const draw = () => {
      body.replaceChildren();
      const lines = s.columns.flatMap((c) => [
        ...(c.scale ? [{ c, kind: 'scale' as const, text: describeScale(c.scale), swatch: SCALE_PRESETS[c.scale.preset]?.colors ?? [] }] : []),
        ...(c.rules ?? []).map((r, i) => ({ c, kind: 'rule' as const, i, text: describeRule(r), swatch: [STYLES[r.style].style.fill ?? STYLES[r.style].style.color ?? '#999'] })),
      ]);
      if (!lines.length && !adding) body.insertAdjacentHTML('beforeend', '<p class="bd-note">Colour a column by its numbers (a colour scale, low to high), or highlight the cells or rows that meet a rule.</p>');
      for (const l of lines) {
        const el = document.createElement('div');
        el.className = 'bd-rule';
        el.innerHTML = `<span class="bd-swatch" style="background:${l.swatch.length > 1 ? `linear-gradient(90deg,${l.swatch.join(',')})` : l.swatch[0]}"></span><span><b>${esc(label(l.c))}</b> ${esc(l.text)}</span><button type="button" class="bd-filter-x" title="Remove" aria-label="Remove">×</button>`;
        el.querySelector('button')!.addEventListener('click', () => {
          if (l.kind === 'scale') delete l.c.scale;
          else l.c.rules = l.c.rules!.filter((_, j) => j !== l.i);
          changed();
          draw();
        });
        body.appendChild(el);
      }
      if (adding) return body.appendChild(addForm(adding));
      const bar = document.createElement('div');
      bar.className = 'bd-rule-add';
      const numCols = s.columns.filter((c) => isNumberType(types.get(c.name)) && !c.scale);
      const anyNum = s.columns.some((c) => isNumberType(types.get(c.name)));
      const full = anyNum && !numCols.length;
      bar.innerHTML = `${anyNum ? `<button type="button" class="bd-btn" data-k="scale" ${full ? 'disabled title="Each number column has a colour scale already"' : ''}>+ Colour scale</button>` : ''}<button type="button" class="bd-btn" data-k="rule">+ Highlight rule</button>`;
      const hint = full
        ? Object.assign(document.createElement('small'), {
            className: 'bd-note bd-rule-hint',
            innerHTML:
          `Each number column takes one colour scale (a cell can only have one colour), and ${s.columns.filter((c) => c.scale).length === 1 ? 'this table\'s only number column has one' : 'every number column here has one'}. To colour a range of values, add a highlight rule with <b>between</b>, one per range (for example 0–100 red, 100–500 amber).`,
          })
        : undefined;
      bar.querySelector<HTMLButtonElement>('[data-k="scale"]:not(:disabled)')?.addEventListener('click', () => {
        adding = { kind: 'scale', column: numCols[0].name };
        draw();
      });
      bar.querySelector('[data-k="rule"]')!.addEventListener('click', () => {
        adding = { kind: 'rule', column: (s.columns.find((c) => isNumberType(types.get(c.name))) ?? s.columns[0]).name };
        draw();
      });
      body.appendChild(bar);
      if (hint) body.appendChild(hint);
    };
    const addForm = (a: { kind: 'scale' | 'rule'; column: string }): HTMLElement => {
      const el = document.createElement('div');
      el.className = 'bd-filter-edit';
      const cols = a.kind === 'scale' ? s.columns.filter((c) => isNumberType(types.get(c.name)) && !c.scale) : s.columns;
      const num = isNumberType(types.get(a.column));
      el.innerHTML = `
        <label class="bd-f"><span>Column</span><select data-k="col">${cols.map((c) => `<option value="${esc(c.name)}">${esc(label(c))}</option>`).join('')}</select></label>
        ${
          a.kind === 'scale'
            ? `<div class="bd-scales" role="radiogroup" aria-label="Colours">${(Object.keys(SCALE_PRESETS) as ScalePresetId[])
                .map((id, i) => `<label title="${esc(SCALE_PRESETS[id].label)}"><input type="radio" name="bd-scale" value="${id}" ${i === 0 ? 'checked' : ''}/><span style="background:linear-gradient(90deg,${SCALE_PRESETS[id].colors.join(',')})"></span></label>`)
                .join('')}</div>
              <label class="bd-f"><span>Colour the</span><select data-k="target"><option value="fill">Cell background</option><option value="text">Text</option></select></label>
              <div class="bd-filter-pair"><label>Lowest <input type="text" data-k="min" placeholder="column's lowest" /></label><label>Highest <input type="text" data-k="max" placeholder="column's highest" /></label></div>
              <small>Leave them empty to run from the column's lowest to its highest number.</small>`
            : `<div class="bd-filter-pair"><select data-k="op">${(num ? NUMBER_OPS : TEXT_OPS).map(([v, t]) => `<option value="${v}">${esc(t)}</option>`).join('')}</select><input type="text" data-k="value" placeholder="value" /><input type="text" data-k="value2" placeholder="and" hidden /></div>
              <label class="bd-f"><span>Style</span><select data-k="style">${(Object.keys(STYLES) as StyleId[]).map((k) => `<option value="${k}">${esc(STYLES[k].label)}</option>`).join('')}</select></label>
              <label class="bd-f"><span>Colour</span><select data-k="scope"><option value="cell">The cell</option><option value="row">The whole row</option></select></label>`
        }
        <div class="bd-filter-edit-actions"><button type="button" class="bd-btn" data-a="cancel">Cancel</button><button type="button" class="bd-btn primary" data-a="add">Add</button></div>`;
      const q = <T extends HTMLElement>(k: string) => el.querySelector<T>(`[data-k="${k}"]`);
      const col = q<HTMLSelectElement>('col')!;
      col.value = a.column;
      col.addEventListener('change', () => {
        a.column = col.value;
        if (a.kind === 'rule') draw(); // number or text operators
      });
      const op = q<HTMLSelectElement>('op');
      op?.addEventListener('change', () => {
        q('value')!.hidden = op.value === 'blank';
        q('value2')!.hidden = op.value !== 'between';
      });
      el.querySelector('[data-a="cancel"]')!.addEventListener('click', () => {
        adding = undefined;
        draw();
      });
      el.querySelector('[data-a="add"]')!.addEventListener('click', () => {
        const c = s.columns.find((x) => x.name === col.value);
        if (!c) return;
        if (a.kind === 'scale') {
          const preset = (el.querySelector<HTMLInputElement>('input[name="bd-scale"]:checked')?.value ?? 'red-yellow-green') as ScalePresetId;
          c.scale = { preset, target: q<HTMLSelectElement>('target')!.value as 'fill' | 'text', min: q<HTMLInputElement>('min')!.value.trim() || undefined, max: q<HTMLInputElement>('max')!.value.trim() || undefined };
        } else {
          const rule: CondRule = { op: op!.value as RuleOp, value: q<HTMLInputElement>('value')!.value, style: q<HTMLSelectElement>('style')!.value as StyleId, scope: q<HTMLSelectElement>('scope')!.value as 'cell' | 'row' };
          if (rule.op === 'between') rule.value2 = q<HTMLInputElement>('value2')!.value;
          if (rule.op !== 'blank' && !rule.value.trim()) return q<HTMLInputElement>('value')!.focus();
          c.rules = [...(c.rules ?? []), rule];
        }
        adding = undefined;
        changed();
        draw();
      });
      return el;
    };
    draw();
  }

  // ------------------------------------------------------------ chart
  function chartBody(body: HTMLElement) {
    const ch: ChartSetting = (s.chart ??= { placement: 'only', type: 'column', series: [], grain: 'none', height: 'M', legend: true, labels: false });
    const dims = o.columns.filter((c) => !isNumberType(c.dataType) && c.name !== 'Measure Names');
    const measures = o.columns.filter((c) => isNumberType(c.dataType));
    const xDate = isDateType(types.get(ch.x?.name ?? ''));
    const types2: Array<[ChartType, string]> = [
      ['column', 'Columns'],
      ['bar', 'Bars'],
      ['line', 'Line'],
      ['area', 'Area'],
      ['combo', 'Combo'],
    ];
    const combo = ch.type === 'combo';
    const opts = (list: Array<[string, string]>) => list.map(([v, t]) => `<option value="${esc(v)}">${esc(t)}</option>`).join('');
    body.innerHTML = `
      ${o.suggest ? '<div class="bd-suggest"><button type="button" class="bd-btn" data-k="suggest" title="Fill in the chart from how this sheet is built in Tableau: Rows and Columns, each measure\'s mark type, the colour field">Suggest from the sheet</button><small class="bd-note" data-k="why"></small></div>' : ''}
      <div class="bd-seg" role="radiogroup" aria-label="Chart type">${types2.map(([v, t]) => `<button type="button" role="radio" data-type="${v}" aria-checked="${ch.type === v}">${t}</button>`).join('')}</div>
      ${combo ? '<small class="bd-note">Combo: pick columns, a line or an area for each number below.</small>' : ''}
      <label class="bd-f"><span>${ch.type === 'bar' ? 'Down the side' : 'Along the bottom'}</span><select data-k="x"><option value="">Choose…</option>${dims.map((c) => `<option value="${esc(c.name)}">${esc(cleanColumnName(c.name))}</option>`).join('')}</select></label>
      ${xDate ? `<label class="bd-f"><span>Dates by</span><select data-k="grain"><option value="none">Each date</option><option value="week">Week</option><option value="month">Month</option><option value="quarter">Quarter</option><option value="year">Year</option></select></label>` : ''}
      <div class="bd-f"><span>Numbers drawn</span><div class="bd-measures">${measures
        .map((m) => {
          const on = ch.series.find((x) => x.name === m.name);
          return `<div class="bd-measure"><label><input type="checkbox" data-m="${esc(m.name)}" ${on ? 'checked' : ''}/> <span>${esc(cleanColumnName(m.name))}</span></label><select data-agg="${esc(m.name)}" ${on ? '' : 'hidden'} aria-label="Combine as" title="When several rows fall on one point: a flow adds them up (Sum); a balance takes the Last"><option value="sum">Sum</option><option value="avg">Average</option><option value="last">Last</option><option value="min">Min</option><option value="max">Max</option></select>${
            on
              ? `<div class="bd-measure-more">${combo ? `<select data-kind="${esc(m.name)}" aria-label="Drawn as">${opts([['column', 'Columns'], ['line', 'Line'], ['area', 'Area']])}</select>` : ''}${ch.type !== 'bar' ? `<select data-axis="${esc(m.name)}" aria-label="Axis" title="A second axis on the right, for a number on another scale">${opts([['left', 'Left axis'], ['right', 'Right axis']])}</select>` : ''}<select data-color="${esc(m.name)}" aria-label="Colour" title="${ch.splitBy ? 'A split colours each value instead' : 'The colour of this number'}" ${ch.splitBy ? 'disabled' : ''}>${opts(COLOURS)}</select></div>`
              : ''
          }</div>`;
        })
        .join('')}</div></div>
      <label class="bd-f"><span>A line / bar for each</span><select data-k="split"><option value="">Nothing (one per number)</option>${dims.filter((c) => c.name !== ch.x?.name).map((c) => `<option value="${esc(c.name)}">${esc(cleanColumnName(c.name))}</option>`).join('')}</select></label>
      ${(ch.type === 'column' || ch.type === 'bar') && ch.splitBy ? '<label class="bd-check small"><input type="checkbox" data-k="stacked" /> <span><b>Stacked</b></span></label>' : ''}
      <label class="bd-f"><span>One chart for each</span><select data-k="panel" title="Small multiples: a small chart for each value (e.g. per currency), as Tableau draws a dimension on Rows"><option value="">Nothing (one chart)</option>${dims.filter((c) => c.name !== ch.x?.name && c.name !== ch.splitBy?.name).map((c) => `<option value="${esc(c.name)}">${esc(cleanColumnName(c.name))}</option>`).join('')}</select></label>
      ${ch.panelBy ? `<label class="bd-f"><span>Their scale</span><select data-k="pscale" title="Same scale compares the charts with each other; own scale shows each one's detail (e.g. amounts in different currencies)">${opts([['same', 'Same scale'], ['own', 'Own scale each']])}</select></label>` : ''}
      <label class="bd-check small"><input type="checkbox" data-k="labels" /> <span><b>Value labels</b></span></label>
      <label class="bd-check small"><input type="checkbox" data-k="legend" /> <span><b>Legend</b></span></label>
      <label class="bd-f"><span>Chart title</span><input type="text" data-k="title" maxlength="120" placeholder="Automatic" /></label>`;
    const q = <T extends HTMLElement>(k: string) => body.querySelector<T>(`[data-k="${k}"]`);
    const why = q<HTMLElement>('why');
    if (why && suggestedWhy) why.textContent = suggestedWhy;
    q('suggest')?.addEventListener('click', async () => {
      const btn = q<HTMLButtonElement>('suggest')!;
      btn.disabled = true;
      const found = await o.suggest!().catch(() => undefined);
      if (!body.isConnected) return;
      if (!found) suggestedWhy = "This sheet isn't a chart PixelPrint can draw (no measure along an axis, e.g. a text table). Set the chart up by hand below.";
      else {
        s.chart = { ...found.chart, placement: 'only', colors: ch.colors };
        suggestedWhy = `Read from the sheet: ${found.why.join('; ')}.`;
        changed();
      }
      chartBody(body);
    });
    body.querySelectorAll<HTMLSelectElement>('[data-kind]').forEach((sel) => {
      const sr = ch.series.find((x2) => x2.name === sel.dataset.kind);
      if (sr) sel.value = sr.kind;
      sel.addEventListener('change', () => {
        if (sr) sr.kind = sel.value as SeriesKind;
        changed();
      });
    });
    body.querySelectorAll<HTMLSelectElement>('[data-axis]').forEach((sel) => {
      const sr = ch.series.find((x2) => x2.name === sel.dataset.axis);
      if (sr) sel.value = sr.axis;
      sel.addEventListener('change', () => {
        if (sr) sr.axis = sel.value === 'right' ? 'right' : 'left';
        changed();
      });
    });
    body.querySelectorAll<HTMLSelectElement>('[data-color]').forEach((sel) => {
      const sr = ch.series.find((x2) => x2.name === sel.dataset.color);
      if (sr) sel.value = sr.color ?? '';
      sel.addEventListener('change', () => {
        if (sr) sr.color = sel.value || undefined;
        changed();
      });
    });
    const panel = q<HTMLSelectElement>('panel')!;
    panel.value = ch.panelBy?.name ?? '';
    panel.addEventListener('change', () => {
      const c = dims.find((d) => d.name === panel.value);
      ch.panelBy = c ? { name: c.name, id: c.id } : undefined;
      changed();
      chartBody(body);
    });
    const pscale = q<HTMLSelectElement>('pscale');
    if (pscale) {
      pscale.value = ch.panelScale ?? 'same';
      pscale.addEventListener('change', () => {
        ch.panelScale = pscale.value === 'own' ? 'own' : undefined;
        changed();
      });
    }
    body.querySelectorAll<HTMLButtonElement>('[data-type]').forEach((b) =>
      b.addEventListener('click', () => {
        ch.type = b.dataset.type as ChartType;
        for (const x of ch.series) x.kind = ch.type === 'bar' ? 'column' : ch.type === 'combo' ? x.kind : (ch.type as 'column' | 'line' | 'area');
        changed();
        chartBody(body);
      }),
    );
    const x = q<HTMLSelectElement>('x')!;
    x.value = ch.x?.name ?? '';
    x.addEventListener('change', () => {
      const c = dims.find((d) => d.name === x.value);
      ch.x = c ? { name: c.name, id: c.id } : undefined;
      if (!isDateType(c?.dataType)) ch.grain = 'none';
      if (c && ch.splitBy?.name === c.name) ch.splitBy = undefined;
      if (c && ch.panelBy?.name === c.name) ch.panelBy = undefined;
      changed();
      chartBody(body);
    });
    const grain = q<HTMLSelectElement>('grain');
    if (grain) {
      grain.value = ch.grain;
      grain.addEventListener('change', () => {
        ch.grain = grain.value as TimeGrain;
        changed();
      });
    }
    body.querySelectorAll<HTMLInputElement>('[data-m]').forEach((box) =>
      box.addEventListener('change', () => {
        const m = measures.find((c) => c.name === box.dataset.m)!;
        if (box.checked) ch.series.push({ name: m.name, id: m.id, kind: ch.type === 'line' || ch.type === 'area' ? ch.type : 'column', axis: 'left', agg: defaultAgg(m.name) });
        else ch.series = ch.series.filter((sr) => sr.name !== m.name);
        changed();
        chartBody(body);
      }),
    );
    body.querySelectorAll<HTMLSelectElement>('[data-agg]').forEach((sel) => {
      const sr = ch.series.find((x2) => x2.name === sel.dataset.agg);
      if (sr) sel.value = sr.agg;
      sel.addEventListener('change', () => {
        if (sr) sr.agg = sel.value as ChartAgg;
        changed();
      });
    });
    const split = q<HTMLSelectElement>('split')!;
    split.value = ch.splitBy?.name ?? '';
    split.addEventListener('change', () => {
      const c = dims.find((d) => d.name === split.value);
      ch.splitBy = c ? { name: c.name, id: c.id } : undefined;
      ch.colors = undefined; // another field: its values get colours of their own
      if (c && ch.panelBy?.name === c.name) ch.panelBy = undefined;
      changed();
      chartBody(body);
    });
    const tick = (k: 'stacked' | 'labels' | 'legend') => {
      const box = q<HTMLInputElement>(k);
      if (!box) return;
      box.checked = !!ch[k];
      box.addEventListener('change', () => {
        ch[k] = box.checked;
        changed();
      });
    };
    tick('stacked');
    tick('labels');
    tick('legend');
    const title = q<HTMLInputElement>('title')!;
    title.value = ch.title ?? '';
    title.addEventListener('input', () => {
      ch.title = title.value;
      changed(true);
    });
  }
}

/** One section of the panel: a heading that opens and closes it, with a one-line summary. */
function section(id: string, title: string, summary: string, open: Set<string>, fill: (body: HTMLElement) => void): HTMLElement {
  const d = document.createElement('details');
  d.className = 'bd-sec-box';
  d.open = open.has(id);
  d.innerHTML = `<summary><b>${esc(title)}</b><small>${esc(summary)}</small></summary><div class="bd-sec-body"></div>`;
  const body = d.querySelector<HTMLElement>('.bd-sec-body')!;
  let filled = false;
  const ensure = () => {
    if (!filled && d.open) {
      filled = true;
      fill(body);
    }
  };
  d.addEventListener('toggle', () => {
    if (d.open) open.add(id);
    else open.delete(id);
    ensure();
  });
  ensure();
  return d;
}

/** A section for things that aren't a visual's settings (the report's, filters …). */
export const panelSection = section;

function chartSummary(ch: ChartSetting | undefined): string {
  if (!ch) return 'Suggested from the sheet';
  const t = { column: 'Columns', bar: 'Bars', line: 'Line', area: 'Area', combo: 'Combo' }[ch.type];
  return `${t}${ch.x ? ` by ${cleanColumnName(ch.x.name)}` : ''}${ch.series.length ? ` · ${ch.series.length} number${ch.series.length === 1 ? '' : 's'}` : ''}${ch.panelBy ? ` · one per ${cleanColumnName(ch.panelBy.name)}` : ''}`;
}

/** The setting's columns the sheet has now, in their order, then any it doesn't know yet (shown). */
function withAllColumns(s: SheetSetting, columns: VisualColumn[]): SheetSetting {
  const now = new Set(columns.map((c) => c.name));
  const known = new Set(s.columns.map((c) => c.name));
  const missing = columns.filter((c) => !known.has(c.name)).map((c) => defaultColumn({ name: c.name, id: c.id, dataType: c.dataType }));
  return { ...s, columns: [...s.columns.filter((c) => now.has(c.name)), ...missing] };
}
