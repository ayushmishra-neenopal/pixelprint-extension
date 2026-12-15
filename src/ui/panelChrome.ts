import { icon, type IconName } from './icons';

// Phase 6a: the panel's frame: the Export split button + its menu, and the three size modes.

export type ReportFormat = 'pdf' | 'xlsx' | 'docx' | 'pptx' | 'csv';

export const FORMATS: Record<ReportFormat, { name: string; button: string; hint: string; icon: IconName; label: string }> = {
  pdf: { name: 'PDF report', button: 'Export PDF', hint: 'Paginated and ready to print', icon: 'pdf', label: 'PDF' },
  xlsx: { name: 'Excel workbook', button: 'Export Excel', hint: 'One tab per sheet, real numbers', icon: 'table', label: 'Excel' },
  docx: { name: 'Word document', button: 'Export Word', hint: 'Editable, with headings and contents', icon: 'doc', label: 'Word' },
  pptx: { name: 'PowerPoint slides', button: 'Export PowerPoint', hint: 'Best for short summary tables', icon: 'slides', label: 'PowerPoint' },
  // Data rather than a report (no layout), so the menu sets it apart with a rule above it.
  csv: { name: 'CSV data', button: 'Export CSV', hint: 'Plain rows, a ZIP if several sheets', icon: 'csv', label: 'CSV' },
};

const LAST_KEY = 'pixelprint.lastFormat'; // per-viewer convenience (this browser only)

export function lastFormat(): ReportFormat {
  try {
    const f = localStorage.getItem(LAST_KEY) as ReportFormat | null;
    return f && f in FORMATS ? f : 'pdf';
  } catch {
    return 'pdf';
  }
}

export function rememberFormat(f: ReportFormat): void {
  try {
    localStorage.setItem(LAST_KEY, f);
  } catch {
    // private mode / blocked storage: just don't remember
  }
}

/**
 * Wire the split button: the main part exports the last used format; the arrow opens a
 * menu of all four (keyboard: ↓/↑ to move, Enter to choose, Esc to close).
 */
export function setupExportMenu(onExport: (format: ReportFormat) => void): { setEnabled(on: boolean, why?: string): void } {
  const main = document.getElementById('export-main') as HTMLButtonElement;
  const more = document.getElementById('export-more') as HTMLButtonElement;
  const menu = document.getElementById('export-menu')!;
  more.innerHTML = icon('chevronDown');

  const setMain = (f: ReportFormat) => {
    main.innerHTML = `${icon('download')}<span>${FORMATS[f].button}</span>`;
    main.dataset.format = f;
  };
  setMain(lastFormat());

  menu.replaceChildren(
    ...(Object.keys(FORMATS) as ReportFormat[]).map((f) => {
      const item = document.createElement('button');
      item.type = 'button';
      item.setAttribute('role', 'menuitem');
      item.tabIndex = -1;
      item.dataset.format = f;
      item.innerHTML = `${icon(FORMATS[f].icon)}<b>${FORMATS[f].name}</b><small>${FORMATS[f].hint}</small>`;
      item.addEventListener('click', () => choose(f));
      return item;
    }),
  );
  const items = () => [...menu.querySelectorAll<HTMLButtonElement>('[role="menuitem"]')];

  const open = () => {
    menu.hidden = false;
    more.setAttribute('aria-expanded', 'true');
    items()[0]?.focus();
  };
  const close = (focusBack = true) => {
    if (menu.hidden) return;
    menu.hidden = true;
    more.setAttribute('aria-expanded', 'false');
    if (focusBack) more.focus();
  };
  const choose = (f: ReportFormat) => {
    close(false);
    rememberFormat(f);
    setMain(f);
    main.focus();
    onExport(f);
  };

  main.addEventListener('click', () => onExport((main.dataset.format as ReportFormat) ?? 'pdf'));
  more.addEventListener('click', () => (menu.hidden ? open() : close()));
  more.addEventListener('keydown', (e) => {
    if (e.key === 'ArrowDown' || e.key === 'Enter' || e.key === ' ') {
      e.preventDefault();
      open();
    }
  });
  menu.addEventListener('keydown', (e) => {
    const list = items();
    const i = list.indexOf(document.activeElement as HTMLButtonElement);
    if (e.key === 'ArrowDown') list[(i + 1) % list.length].focus();
    else if (e.key === 'ArrowUp') list[(i - 1 + list.length) % list.length].focus();
    else if (e.key === 'Home') list[0].focus();
    else if (e.key === 'End') list[list.length - 1].focus();
    else if (e.key === 'Escape' || e.key === 'Tab') close(e.key === 'Escape');
    else return;
    e.preventDefault();
  });
  document.addEventListener('pointerdown', (e) => {
    if (!menu.hidden && !menu.contains(e.target as Node) && e.target !== more && !more.contains(e.target as Node)) close(false);
  });

  return {
    setEnabled(on, why = '') {
      main.disabled = !on;
      more.disabled = !on;
      main.title = on ? '' : why;
      more.title = on ? 'Choose an export format' : why;
      if (!on) close(false);
    },
  };
}

/**
 * Three layouts from the extension zone's height: "tiny" (one Export button), "compact"
 * (button + sheet ticks + page options), "full" (everything, with previews). A narrow but
 * tall zone (a side rail) stays "full" and only tightens the top bar (data-narrow).
 */
export function setupSizeModes(onChange?: (size: string, width: number, height: number) => void): void {
  const decide = () => {
    const w = window.innerWidth;
    const h = window.innerHeight;
    const size = h < 160 || w < 300 ? 'tiny' : h < 380 ? 'compact' : 'full';
    document.body.toggleAttribute('data-narrow', w < 560);
    if (document.body.dataset.size !== size) {
      document.body.dataset.size = size;
      onChange?.(size, w, h);
    }
  };
  decide();
  window.addEventListener('resize', decide);
}
