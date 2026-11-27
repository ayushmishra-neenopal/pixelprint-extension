// Phase 6g: help inside Configure. One panel on the right (Help button) with the full help
// for the open tab (it follows tab changes), "?" buttons on the busier settings that show a
// short TOOLTIP, and a one-time "New here?" strip for a report that has never been saved.
// All text lives here. Plain text only (rendered with textContent); a line starting
// "Example:" is shown as an example.

import { icon } from '../ui/icons';

export type HelpTab = 'report' | 'branding' | 'sheets' | 'fields' | 'proof';

export interface HelpEntry {
  id: string;
  title: string;
  lines: string[]; // paragraphs; "Example: …" lines get the example style
}

const TAB_HELP: Record<HelpTab, { title: string; entries: HelpEntry[] }> = {
  report: {
    title: 'Report and pages',
    entries: [
      {
        id: 'report',
        title: 'Title, subtitle, footer',
        lines: [
          "The title is printed at the top of every page and starts the file name. Leave it empty to use the dashboard's name.",
          'The subtitle sits under the title. The footer text goes at the bottom of every page, next to the date and page number.',
          'Example: Title "Daily Cash Position", footer "Confidential · Treasury".',
        ],
      },
      {
        id: 'pages',
        title: 'Cover, contents and watermark',
        lines: [
          'Cover page: a first page with your logo, the title, the note and the date. In Excel it becomes a Cover tab.',
          'Contents: every sheet (and each group, if you tick that) with its page number. Click an entry to jump to it in the PDF, Word and PowerPoint; Excel gets links.',
          'Watermark: faint diagonal text on every page, for example DRAFT or CONFIDENTIAL.',
          'Use a cover and contents for reports that leave the team or run to more than a few pages.',
        ],
      },
      {
        id: 'page-setup',
        title: 'Page size and orientation',
        lines: [
          'For the PDF and Word. Automatic turns the pages to landscape when a table has more than 6 columns.',
          'This is the starting point: anyone exporting can still pick another size or orientation in the panel, for their own export.',
        ],
      },
    ],
  },
  branding: {
    title: 'Branding',
    entries: [
      {
        id: 'logo-colour',
        title: 'Logo and colour',
        lines: [
          'The logo goes in the top corner of every page (and big on the cover). PNG or JPG; large images are shrunk to 600 × 200 px and stored inside the workbook.',
          'The colour is used for titles, headings, the table header and a chart with a single series. A light colour is darkened for text automatically, so titles stay readable.',
        ],
      },
      {
        id: 'preset',
        title: 'Report presets',
        lines: [
          'A preset fills in several settings at once: table style, negative numbers, zeros, totals, cover page and contents. Your title, sheets, logo and colour stay as they are.',
          'Accounting: ledgers and reconciliations. Brackets for negatives, a dash for zero, a double line under the total.',
          'Financial report: board packs and P&L. Red negatives in brackets, a cover page and contents.',
          'Data listing: long transaction lists. Numbers as Tableau writes them. This is where every new report starts.',
          '"Your own mix" just means you changed something after picking a preset. That is fine.',
        ],
      },
      {
        id: 'numbers',
        title: 'Numbers',
        lines: [
          'How negative numbers read in every table, total and chart axis, in all formats: as Tableau writes them ($-453.36), in brackets ($453.36), or with the minus first (-$453.36).',
          'Red negatives, a dash for zero and a double line under the final total are the usual accounting touches. Tick only what your readers expect.',
        ],
      },
      {
        id: 'table-style',
        title: 'Table style',
        lines: [
          'Classic: brand-coloured header and striped rows, dense and familiar.',
          'Modern: the same header, no stripes, more room between rows.',
          'Minimal: no fills, just thin lines. Prints well in black and white.',
          'The style is used in the PDF, Word, PowerPoint and Excel alike.',
        ],
      },
    ],
  },
  sheets: {
    title: 'Sheets and columns',
    entries: [
      {
        id: 'sheets',
        title: 'Which sheets, and in what order',
        lines: [
          'Ticked sheets go into the report, in this order: drag ⠿ or use ▲▼. "Title in report" renames a sheet in the report only (empty = its Tableau name).',
          'A chart sheet sends unusual rows (one per mark layer, plus Measure Names). For a clean table, add a crosstab sheet to the dashboard (it can be hidden) and report that one.',
        ],
      },
      {
        id: 'columns',
        title: 'Columns',
        lines: [
          'Open a sheet with its "▸ 6/9" button to set each column: Show, Label in report, Format and Order.',
          'Format "Auto" keeps Tableau\'s formatting. The others write whole numbers, 2 decimals, percentages, a currency with your symbol, or one of three date styles.',
          'A hidden column can still be the chart\'s x axis or the column the report is grouped by.',
        ],
      },
      {
        id: 'layout',
        title: 'Layout: table or form',
        lines: [
          'Table: one line per row, as usual.',
          'Form: each row becomes a block of "Label: value" pairs, like a card. Good for a summary, KPIs, or one block per account. Not for hundreds of rows.',
          'Example: Form with record title "Currency Code" and 3 pairs per line gives one card per currency.',
        ],
      },
      {
        id: 'group-total',
        title: 'Group and Total',
        lines: [
          'Group: tick one column to split the report into a band per value, each with its own rows and subtotal. Optionally start each group on a new PDF page.',
          'Total: Sum, Average, Min, Max or Count under a number column, per group and as a grand total.',
          'Example: Group by Currency Code and Total = Sum on Amount gives a subtotal per currency and a grand total.',
        ],
      },
      {
        id: 'rules',
        title: 'Rules (conditional formatting)',
        lines: [
          'Colour a cell or the whole row when a condition is met. The first rule that matches wins.',
          'Example: If value < 0 → Red text on this cell. If text equals "Overdrawn" → Amber fill on the whole row.',
          'Rules work in every format; in Excel they become fixed colours.',
        ],
      },
      {
        id: 'chart',
        title: 'Chart',
        lines: [
          'One chart per sheet, drawn from the sheet\'s data: above or below the table, or instead of it. It appears in the PDF, the panel preview, the Proof, and as an editable chart in PowerPoint, Word and Excel. In Excel the chart gets its own tab, with the numbers it draws under it.',
          'Pick the type, what goes along the bottom (a date or a dimension), and tick the measures. Combo lets each measure be columns, a line or an area, and a measure on another scale can use the right-hand axis.',
          '"Suggest from the sheet" fills all this in from how the sheet is built in Tableau: what is on Rows and Columns, each measure\'s mark type, the Color field. Check the result, then adjust.',
          'Split by draws one series per value, such as one line per currency; each value keeps its colour whatever the filters. With dates, group them by week, month, quarter or year.',
          '"One chart per" draws a small chart for each value (small multiples, as Tableau draws a dimension on Rows): on the same scale to compare them, or each on its own scale.',
          '"Rows on the same point": a flow (payments, daily change) is added up; a balance takes its last day. Getting this wrong prints wrong totals, so check it for each measure.',
          "PixelPrint redraws the chart from the data, so Tableau's own colours and reference lines aren't copied.",
          '"Tableau visual from the sheet" (next to where the chart goes) uses the sheet’s own visual instead of a new chart, read each time you export. Bars, lines and areas are rebuilt as editable charts in PowerPoint, Word and Excel. Any other visual (pie, scatter, map, heat map …) can’t be an editable Office chart, so Tableau draws it from the sheet’s design and data and it goes in as a picture. Tableau redraws it, so custom colours, reference lines and annotations may differ from the dashboard.',
        ],
      },
    ],
  },
  fields: {
    title: 'Filters and parameters',
    entries: [
      {
        id: 'filters',
        title: 'Filters',
        lines: [
          'Every sheet in the report lists the filters that apply to it under "Filters applied", so readers know what the numbers cover.',
          'Untick a filter to leave it out of that list. It still filters the data; it just isn\'t printed. Rename it with "Label in report".',
          '"Also list filters set to All" shows filters that currently let everything through, which can reassure a reader that nothing was left out.',
        ],
      },
      {
        id: 'parameters',
        title: 'Parameters',
        lines: [
          'Tableau hands over every parameter in the workbook, most of them unrelated to this dashboard. Tick only those that change what the report shows, such as a date range.',
        ],
      },
    ],
  },
  proof: {
    title: 'Proof',
    entries: [
      {
        id: 'proof',
        title: 'What the Proof shows',
        lines: [
          'A drawing of the report\'s pages with your current settings, saved or not, and the first rows of each sheet (more for a chart).',
          'Use it to check the look: title, colours, table style, groups, rules and charts. Page numbers after the first sheet are estimates.',
        ],
      },
      {
        id: 'sample-pdf',
        title: 'Sample PDF',
        lines: [
          'Builds the real PDF from the same sample rows, so you can check the file itself. Totals and page counts are smaller than in a real export.',
        ],
      },
    ],
  },
};

/** Shown under every tab. */
const EVERYWHERE: HelpEntry[] = [
  {
    id: 'saving',
    title: 'Saving',
    lines: [
      'Save keeps this setup in the workbook; Cancel throws your changes away. Tableau only keeps it once you also save the workbook (Ctrl+S).',
      'Anyone viewing the dashboard can export with this setup but can\'t change it.',
    ],
  },
  {
    id: 'fix',
    title: 'Fix mapping',
    lines: [
      'This box appears when the saved setup mentions sheets, columns or filters that were renamed or removed in Tableau. Point each one at its new name to keep its settings, or let it go.',
    ],
  },
];

/**
 * The "?" tooltips: one or two sentences each, the gist of a setting. The Help panel has the
 * full explanation (TAB_HELP). Keyed by the id the "?" is created with.
 */
const TIPS: Record<string, { text: string; example?: string }> = {
  fix: { text: 'The saved setup mentions sheets, columns or filters that were renamed or removed in Tableau. Point each at its new name to keep its settings.' },
  report: { text: "Printed at the top of every page; the title also starts the file name. An empty title uses the dashboard's name." },
  pages: { text: 'Extra pages and marks: a cover with your logo and a note, a contents page with page numbers, and a watermark such as DRAFT.' },
  'page-setup': { text: 'Paper size and orientation for the PDF and Word. Automatic turns pages to landscape when a table has more than 6 columns.' },
  'logo-colour': { text: 'Your logo on every page, and your colour for titles, headings and table headers. A light colour is darkened for text automatically.' },
  preset: { text: 'One click sets the table style, number style, totals, cover and contents for a kind of report. You can change anything afterwards.' },
  numbers: { text: 'How negative numbers read (as in Tableau, in brackets, or minus first), plus red negatives, a dash for zero and a double line under the total.' },
  'table-style': { text: 'Classic has striped rows, Modern more room, Minimal only thin lines (best in black and white). Used in every format.' },
  sheets: { text: 'Tick the sheets to include and drag ⠿ to put them in order. "Title in report" renames a sheet in the report only.' },
  columns: { text: "Open a sheet's columns to show, hide, rename and format them, group or total them, colour them with rules, or add a chart." },
  filters: { text: 'Which filters each sheet lists under "Filters applied". An unticked filter still filters the data; it just isn\'t printed.' },
  parameters: { text: 'Tableau lists every parameter in the workbook. Tick only those that change what this report shows.' },
  proof: { text: "A drawing of the report's pages with your settings, saved or not, using the first rows of each sheet." },
  layout: { text: 'Table: one line per row. Form: each row becomes a card of "Label: value" pairs, for a summary or one card per account.' },
  format: { text: "Auto keeps Tableau's formatting. Or pick whole numbers, 2 decimals, a percentage, a currency with your symbol, or a date style." },
  group: { text: 'Tick one column to split the report into a band per value, each with its own subtotal.', example: 'Group by Currency Code: one band per currency.' },
  total: { text: 'Sum, average, min, max or count under a number column: per group and as a grand total.' },
  rules: { text: 'Colour a cell or the whole row when a condition is met. The first rule that matches wins.', example: 'Value < 0 → red text on this cell.' },
  chart: { text: "Draws a chart from this sheet's data, above or below the table or instead of it: in the PDF, the panel preview, the Proof, PowerPoint, Word and Excel.", example: '"Suggest from the sheet" copies how the Tableau sheet is built.' },
  agg: { text: 'When several rows fall on one point: a flow (payments, daily change) is added up; a balance takes its last day.' },
};

const TAB_NAMES: Record<HelpTab, string> = { report: 'Report and pages', branding: 'Branding', sheets: 'Sheets and columns', fields: 'Filters and parameters', proof: 'Proof' };
const START_KEY = 'pixelprint.help.startDismissed';

let panel: HTMLElement;
let body: HTMLElement;
let toggle: HTMLButtonElement;
let current: HelpTab = 'report';

/** Wire the Help button, the panel and the "?" buttons already in the page (data-help on headings). */
export function setupHelp(opts: { firstUse: boolean; showTab: (tab: HelpTab) => void }): void {
  panel = document.getElementById('help-panel')!;
  body = document.getElementById('help-body')!;
  toggle = document.getElementById('help-toggle') as HTMLButtonElement;
  toggle.innerHTML = `${icon('info')}<span>Help</span>`;
  toggle.addEventListener('click', () => (panel.hidden ? openHelp() : closeHelp()));
  const close = document.getElementById('help-close') as HTMLButtonElement;
  close.innerHTML = icon('close');
  close.addEventListener('click', () => closeHelp());
  panel.addEventListener('keydown', (e) => {
    if (e.key === 'Escape') {
      e.stopPropagation();
      closeHelp();
    }
  });
  // headings in dialog.html that carry data-help="<entry id>" get their "?"
  document.querySelectorAll<HTMLElement>('[data-help]').forEach((h) => h.appendChild(helpButton(h.dataset.help!, h.dataset.helpLabel ?? h.textContent?.trim() ?? '')));
  setupStartHere(opts.firstUse, opts.showTab);
  placePanel();
  window.addEventListener('resize', placePanel);
}

/** The tab changed: the panel (open or not) now belongs to it. */
export function helpForTab(tab: HelpTab): void {
  current = tab;
  if (panel && !panel.hidden) {
    makeRoom(); // the new tab's content has another width
    render();
  }
}

/**
 * A small "?" with a TOOLTIP (6g, after your first look: a tooltip rather than the panel).
 * Hover or keyboard focus shows a short tip next to it; a click (or tap) keeps it open until
 * you click elsewhere or press Esc. The full explanations stay in the Help panel.
 */
export function helpButton(tipId: string, label: string): HTMLButtonElement {
  const b = Object.assign(document.createElement('button'), { type: 'button', className: 'help-q', textContent: '?' });
  b.setAttribute('aria-label', `About ${label || 'this setting'}`);
  b.addEventListener('mouseenter', () => showTip(b, tipId));
  b.addEventListener('mouseleave', () => scheduleHide());
  b.addEventListener('focus', () => showTip(b, tipId));
  b.addEventListener('blur', () => scheduleHide());
  b.addEventListener('click', (e) => {
    e.preventDefault(); // some sit inside a table header or next to a label
    e.stopPropagation();
    if (tipFor === b && pinned) hideTip();
    else {
      showTip(b, tipId);
      pinned = true;
    }
  });
  return b;
}

// ---------- the tooltip ----------

let tip: HTMLElement | undefined;
let tipFor: HTMLElement | undefined;
let pinned = false;
let hideTimer: number | undefined;

function tipElement(): HTMLElement {
  if (tip) return tip;
  tip = Object.assign(document.createElement('div'), { id: 'help-tip', className: 'help-tip', hidden: true });
  tip.setAttribute('role', 'tooltip');
  // moving the pointer from the "?" onto the tip keeps it open, so it can be read
  tip.addEventListener('mouseenter', () => window.clearTimeout(hideTimer));
  tip.addEventListener('mouseleave', () => scheduleHide());
  document.body.appendChild(tip);
  document.addEventListener('keydown', (e) => {
    if (e.key === 'Escape' && tip && !tip.hidden) {
      e.stopPropagation();
      hideTip();
    }
  });
  document.addEventListener('pointerdown', (e) => {
    const t = e.target as Node;
    if (tip && !tip.hidden && !tip.contains(t) && !tipFor?.contains(t)) hideTip();
  });
  // the tip is placed against the window: scrolling or resizing would leave it behind
  window.addEventListener('scroll', () => hideTip(), true);
  window.addEventListener('resize', () => hideTip());
  return tip;
}

function showTip(b: HTMLElement, tipId: string): void {
  window.clearTimeout(hideTimer);
  const el = tipElement();
  if (tipFor && tipFor !== b) {
    tipFor.removeAttribute('aria-describedby');
    pinned = false;
  }
  const t = TIPS[tipId];
  el.replaceChildren(
    Object.assign(document.createElement('p'), { textContent: t?.text ?? '' }),
    ...(t?.example ? [Object.assign(document.createElement('p'), { className: 'help-example', textContent: t.example })] : []),
    Object.assign(document.createElement('p'), { className: 'help-tip-more', textContent: 'More under Help, top right.' }),
  );
  el.hidden = false;
  // below the "?", left-aligned with it; above it when there's no room below; kept in the window
  const r = b.getBoundingClientRect();
  el.style.left = '0px';
  el.style.top = '0px';
  const w = el.offsetWidth;
  const h = el.offsetHeight;
  const left = Math.max(8, Math.min(r.left - 10, window.innerWidth - 8 - w));
  const below = r.bottom + 6;
  const top = below + h > window.innerHeight - 8 ? Math.max(8, r.top - 6 - h) : below;
  el.style.left = `${Math.round(left)}px`;
  el.style.top = `${Math.round(top)}px`;
  b.setAttribute('aria-describedby', 'help-tip');
  tipFor = b;
}

function scheduleHide(): void {
  if (pinned) return;
  window.clearTimeout(hideTimer);
  hideTimer = window.setTimeout(hideTip, 200);
}

function hideTip(): void {
  window.clearTimeout(hideTimer);
  if (tip) tip.hidden = true;
  tipFor?.removeAttribute('aria-describedby');
  tipFor = undefined;
  pinned = false;
}

/**
 * The column editor is wider than the window, so it runs under the panel. While the panel is
 * open, a 1 px marker past the content's right edge gives the page room to scroll that far.
 */
function makeRoom(): void {
  const page = document.scrollingElement ?? document.documentElement;
  let spacer = document.getElementById('help-room');
  if (!spacer) {
    spacer = Object.assign(document.createElement('div'), { id: 'help-room', ariaHidden: 'true' });
    spacer.style.cssText = 'position:absolute;top:0;width:1px;height:1px;pointer-events:none;';
    document.body.appendChild(spacer);
  }
  spacer.hidden = true;
  const wide = page.scrollWidth > page.clientWidth;
  spacer.style.left = `${page.scrollWidth + panel.offsetWidth - 1}px`;
  spacer.hidden = !wide;
}

function openHelp(): void {
  hideTip();
  placePanel();
  panel.hidden = false;
  toggle.setAttribute('aria-expanded', 'true');
  document.body.classList.add('help-open');
  makeRoom();
  render();
  (document.getElementById('help-close') as HTMLButtonElement).focus();
}

function closeHelp(): void {
  panel.hidden = true;
  toggle.setAttribute('aria-expanded', 'false');
  document.body.classList.remove('help-open');
  const spacer = document.getElementById('help-room');
  if (spacer) spacer.hidden = true;
  toggle.focus();
}

function render(): void {
  const tab = TAB_HELP[current];
  document.getElementById('help-title')!.textContent = `Help: ${tab.title}`;
  const sections = [...tab.entries.map((e) => section(e)), Object.assign(document.createElement('h3'), { className: 'help-group', textContent: 'On every tab' }), ...EVERYWHERE.map((e) => section(e))];
  body.replaceChildren(...sections);
  body.scrollTop = 0;
}

function section(e: HelpEntry): HTMLElement {
  const s = Object.assign(document.createElement('section'), { id: `help-${e.id}`, className: 'help-entry' });
  s.appendChild(Object.assign(document.createElement('h4'), { textContent: e.title }));
  for (const line of e.lines) {
    const example = line.startsWith('Example:');
    s.appendChild(Object.assign(document.createElement('p'), { className: example ? 'help-example' : '', textContent: example ? line.slice(8).trim() : line }));
  }
  return s;
}


/** The panel sits between the sticky header and the fixed Save/Cancel bar. */
function placePanel(): void {
  const head = document.querySelector<HTMLElement>('.dialog-head');
  const foot = document.querySelector<HTMLElement>('.dialog-actions');
  panel.style.top = `${head?.offsetHeight ?? 80}px`;
  panel.style.bottom = `${foot?.offsetHeight ?? 52}px`;
}

// ---------- Start here (first use only) ----------

function setupStartHere(firstUse: boolean, showTab: (tab: HelpTab) => void): void {
  const strip = document.getElementById('start-here')!;
  let dismissed = false;
  try {
    dismissed = localStorage.getItem(START_KEY) === '1';
  } catch {
    // storage blocked: show it, it can still be closed for this session
  }
  if (!firstUse || dismissed) return;
  const steps: Array<[string, HelpTab]> = [
    ['Give the report a title', 'report'],
    ['Pick a preset and your colour', 'branding'],
    ['Tick the sheets to include', 'sheets'],
  ];
  const list = document.createElement('ol');
  for (const [text, tab] of steps) {
    const link = Object.assign(document.createElement('button'), { type: 'button', className: 'link', textContent: text });
    link.addEventListener('click', () => showTab(tab));
    const li = document.createElement('li');
    li.append(link, Object.assign(document.createElement('span'), { className: 'hint', textContent: ` (${TAB_NAMES[tab]})` }));
    list.appendChild(li);
  }
  const help = Object.assign(document.createElement('button'), { type: 'button', className: 'small', textContent: 'Open Help' });
  help.addEventListener('click', () => openHelp());
  const dismiss = Object.assign(document.createElement('button'), { type: 'button', className: 'ghost icon-only small', title: 'Hide this' });
  dismiss.innerHTML = icon('close');
  dismiss.setAttribute('aria-label', 'Hide "New here?"');
  dismiss.addEventListener('click', () => {
    strip.hidden = true;
    try {
      localStorage.setItem(START_KEY, '1');
    } catch {
      // not remembered; it goes away on its own once the report is saved
    }
  });
  strip.replaceChildren(
    Object.assign(document.createElement('b'), { textContent: 'New here? Three steps make a good report:' }),
    list,
    Object.assign(document.createElement('span'), { className: 'hint', textContent: 'Then look at Proof. Every tab has Help, top right.' }),
    help,
    dismiss,
  );
  strip.hidden = false;
}
