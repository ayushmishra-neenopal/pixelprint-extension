// The filter list in the builder's right panel: the report's filters (every visual that has the
// field), or one visual's own. Each filter is a line ("Currency: USD, EUR"); a click opens its
// editor right there: values to tick, a number range, or dates (the last N months, or from … to).

import { cleanColumnName } from '../report/columns';
import { active, describeValue, type DateUnit, type FieldInfo, type ReportFilter } from '../report/reportFilters';

const esc = (s: string) => s.replace(/[&<>"]/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' })[c]!);

export interface FilterPanelOptions {
  filters: ReportFilter[];
  fields: FieldInfo[];
  onChange(filters: ReportFilter[]): void;
  /** the report's filters: say how many visuals each one reaches */
  visuals?: number;
  empty: string;
}

export function filterPanel(o: FilterPanelOptions): HTMLElement {
  const root = document.createElement('div');
  root.className = 'bd-filters';
  let filters = structuredClone(o.filters);
  let editing: number | undefined; // index in filters; filters.length = a new one
  let draft: ReportFilter | undefined;

  const fieldOf = (name: string) => o.fields.find((f) => f.name === name) ?? o.fields.find((f) => f.label.toLowerCase() === cleanColumnName(name).toLowerCase());
  const commit = () => {
    filters = filters.filter(active);
    o.onChange(structuredClone(filters));
  };

  const draw = () => {
    root.replaceChildren();
    if (!filters.length && editing === undefined) root.insertAdjacentHTML('beforeend', `<p class="bd-note">${esc(o.empty)}</p>`);
    filters.forEach((f, i) => {
      if (editing === i) return root.appendChild(editor());
      const field = fieldOf(f.field);
      const line = document.createElement('div');
      line.className = 'bd-filter';
      const reach = o.visuals && field ? `<small>${field.sheets.length === o.visuals ? 'all visuals' : `${field.sheets.length} of ${o.visuals} visuals`}</small>` : '';
      line.innerHTML = `<button type="button" class="bd-filter-text" title="Change this filter"><b>${esc(field?.label ?? cleanColumnName(f.field))}</b><span title="${esc(describeValue(f))}">${esc(describeValue(f))}</span>${reach}</button><button type="button" class="bd-filter-x" title="Remove this filter" aria-label="Remove this filter">×</button>`;
      if (!field) line.insertAdjacentHTML('beforeend', '<small class="bd-filter-warn">No visual here has this field.</small>');
      line.querySelector('.bd-filter-text')!.addEventListener('click', () => {
        editing = i;
        draft = structuredClone(f);
        draw();
      });
      line.querySelector('.bd-filter-x')!.addEventListener('click', () => {
        filters.splice(i, 1);
        commit();
        draw();
      });
      root.appendChild(line);
    });
    if (editing === filters.length) return root.appendChild(editor());
    // + Add filter: pick a field
    const used = new Set(filters.map((f) => f.field));
    const choices = o.fields.filter((f) => !used.has(f.name));
    const add = document.createElement('label');
    add.className = 'bd-filter-add';
    add.innerHTML = `<span>+ Add filter</span><select><option value="">Choose a field…</option>${['text', 'date', 'number']
      .map((t) => {
        const of = choices.filter((f) => f.type === t);
        return of.length ? `<optgroup label="${t === 'text' ? 'Values' : t === 'date' ? 'Dates' : 'Numbers'}">${of.map((f) => `<option value="${esc(f.name)}">${esc(f.label)}</option>`).join('')}</optgroup>` : '';
      })
      .join('')}</select>`;
    if (!choices.length) add.hidden = true;
    const sel = add.querySelector('select')!;
    sel.addEventListener('change', () => {
      const f = o.fields.find((x) => x.name === sel.value);
      if (!f) return;
      draft = f.type === 'text' ? { field: f.name, kind: 'values', values: [] } : f.type === 'number' ? { field: f.name, kind: 'range', min: null, max: null } : { field: f.name, kind: 'dates', last: { n: 3, unit: 'month' } };
      editing = filters.length;
      draw();
    });
    root.appendChild(add);
  };

  /** The open filter's editor: Apply keeps it, Cancel drops the edit. */
  const editor = (): HTMLElement => {
    const f = draft!;
    const field = fieldOf(f.field);
    const el = document.createElement('div');
    el.className = 'bd-filter-edit';
    el.innerHTML = `<div class="bd-filter-edit-head"><b>${esc(field?.label ?? cleanColumnName(f.field))}</b></div><div class="bd-filter-edit-body"></div>
      <div class="bd-filter-edit-actions"><button type="button" class="bd-btn" data-a="cancel">Cancel</button><button type="button" class="bd-btn primary" data-a="apply">Apply</button></div>`;
    const body = el.querySelector<HTMLElement>('.bd-filter-edit-body')!;
    if (f.kind === 'values') {
      const values = [...new Set([...(field?.values ?? []), ...(f.values ?? [])])];
      const chosen = new Set(f.values ?? []);
      body.innerHTML = `
        <select data-k="mode"><option value="keep">Keep only</option><option value="exclude">Leave out</option></select>
        <input type="search" data-k="find" placeholder="Search ${values.length.toLocaleString()} values" />
        <div class="bd-filter-tools"><button type="button" class="bd-link" data-k="all">Select all shown</button><button type="button" class="bd-link" data-k="none">Clear</button></div>
        <div class="bd-filter-values" role="group"></div>`;
      const mode = body.querySelector<HTMLSelectElement>('[data-k="mode"]')!;
      mode.value = f.exclude ? 'exclude' : 'keep';
      mode.addEventListener('change', () => (f.exclude = mode.value === 'exclude'));
      const list = body.querySelector<HTMLElement>('.bd-filter-values')!;
      const find = body.querySelector<HTMLInputElement>('[data-k="find"]')!;
      const shown = () => values.filter((v) => v.toLowerCase().includes(find.value.trim().toLowerCase()));
      const fill = () => {
        const vs = shown();
        list.innerHTML = vs.length
          ? vs.slice(0, 300).map((v) => `<label><input type="checkbox" value="${esc(v)}" ${chosen.has(v) ? 'checked' : ''}/> <span>${esc(v)}</span></label>`).join('') + (vs.length > 300 ? `<small>${(vs.length - 300).toLocaleString()} more: search to find them</small>` : '')
          : '<small>No values match.</small>';
        list.querySelectorAll<HTMLInputElement>('input').forEach((box) => box.addEventListener('change', () => (box.checked ? chosen.add(box.value) : chosen.delete(box.value))));
      };
      find.addEventListener('input', fill);
      body.querySelector('[data-k="all"]')!.addEventListener('click', () => {
        shown().forEach((v) => chosen.add(v));
        fill();
      });
      body.querySelector('[data-k="none"]')!.addEventListener('click', () => {
        chosen.clear();
        fill();
      });
      fill();
      (el as HTMLElement & { collect?: () => void }).collect = () => (f.values = values.filter((v) => chosen.has(v)));
    } else if (f.kind === 'range') {
      body.innerHTML = `<div class="bd-filter-pair"><label>From <input type="number" data-k="min" step="any" /></label><label>to <input type="number" data-k="max" step="any" /></label></div><small>Leave one empty for "or more" / "or less".</small>`;
      const min = body.querySelector<HTMLInputElement>('[data-k="min"]')!;
      const max = body.querySelector<HTMLInputElement>('[data-k="max"]')!;
      min.value = f.min == null ? '' : String(f.min);
      max.value = f.max == null ? '' : String(f.max);
      (el as HTMLElement & { collect?: () => void }).collect = () => {
        f.min = min.value === '' ? null : Number(min.value);
        f.max = max.value === '' ? null : Number(max.value);
      };
    } else {
      body.innerHTML = `
        <label class="bd-radio"><input type="radio" name="bd-dmode" value="last" /> <span>The last <input type="number" data-k="n" min="1" max="999" /> <select data-k="unit"><option value="day">days</option><option value="week">weeks</option><option value="month">months</option><option value="quarter">quarters</option><option value="year">years</option></select>, up to the day it's exported</span></label>
        <label class="bd-radio"><input type="radio" name="bd-dmode" value="between" /> <span>From <input type="date" data-k="from" /> to <input type="date" data-k="to" /></span></label>
        <small>"The last …" moves with the date: a scheduled report always shows the latest period.</small>`;
      const radios = [...body.querySelectorAll<HTMLInputElement>('input[type="radio"]')];
      const group = `bd-dmode-${Math.random().toString(36).slice(2, 7)}`; // one choice per editor
      radios.forEach((r) => (r.name = group));
      const n = body.querySelector<HTMLInputElement>('[data-k="n"]')!;
      const unit = body.querySelector<HTMLSelectElement>('[data-k="unit"]')!;
      const from = body.querySelector<HTMLInputElement>('[data-k="from"]')!;
      const to = body.querySelector<HTMLInputElement>('[data-k="to"]')!;
      const isLast = !!f.last?.n || (!f.from && !f.to);
      radios[isLast ? 0 : 1].checked = true;
      n.value = String(f.last?.n ?? 3);
      unit.value = f.last?.unit ?? 'month';
      from.value = f.from ?? '';
      to.value = f.to ?? '';
      // typing in a line picks it
      n.addEventListener('focus', () => (radios[0].checked = true));
      unit.addEventListener('focus', () => (radios[0].checked = true));
      from.addEventListener('focus', () => (radios[1].checked = true));
      to.addEventListener('focus', () => (radios[1].checked = true));
      (el as HTMLElement & { collect?: () => void }).collect = () => {
        if (radios[0].checked) {
          f.last = { n: Math.max(1, Math.round(Number(n.value) || 1)), unit: unit.value as DateUnit };
          f.from = f.to = undefined;
        } else {
          f.last = undefined;
          f.from = from.value || undefined;
          f.to = to.value || undefined;
        }
      };
    }
    el.querySelector('[data-a="cancel"]')!.addEventListener('click', () => {
      editing = draft = undefined;
      draw();
    });
    el.querySelector('[data-a="apply"]')!.addEventListener('click', () => {
      (el as HTMLElement & { collect?: () => void }).collect?.();
      if (editing === filters.length) filters.push(f);
      else if (editing !== undefined) filters[editing] = f;
      editing = draft = undefined;
      commit();
      draw();
    });
    return el;
  };

  draw();
  return root;
}
