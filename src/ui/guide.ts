import { FORMATS, type ReportFormat } from './panelChrome';
import { icon } from './icons';

// Phase 6g (round 2, your feedback): the panel's own Help button opens a short guide to the
// tool, over the panel (under the top bar, so Export stays at hand). For everyone; the part
// about setting a report up is shown to authors only. Plain text, rendered with textContent.
// Configure has its own help (src/configure/help.ts) for the settings themselves.

interface GuideSection {
  title: string;
  lines: string[];
  formats?: boolean; // list the export formats (from FORMATS, so the guide and the menu agree)
  authors?: 'only' | 'not'; // authors only, or everyone but authors
}

const SECTIONS: GuideSection[] = [
  {
    title: 'Export a report',
    lines: [
      'Click Export to make the format shown on the button, or ▾ to choose another. The button remembers your last choice.',
      'The file goes to your downloads (Tableau Desktop may ask where to save it). A message confirms it when it is ready.',
    ],
    formats: true,
  },
  {
    title: 'Choose what goes in',
    lines: [
      'Sheets in the report: untick a sheet to leave it out of this export. What is ticked when the dashboard opens comes from the report\'s setup.',
      'The eye button previews a sheet\'s first rows, and its chart if it has one.',
      'Page: paper size and orientation for the PDF and Word. Automatic turns the pages to landscape for wide tables.',
    ],
  },
  {
    title: 'Filters and parameters',
    lines: [
      'Each sheet in the report lists the filters that apply to it, so readers know what the numbers cover. The panel shows them too, under "Filters on this dashboard".',
      'Change a filter on the dashboard and the panel follows by itself. ↻ Refresh reads everything again.',
    ],
  },
  {
    title: 'Every file explains itself',
    lines: ['Each report says when it was made and which filters were applied, and its file properties record the same, so a copy found months later can still be traced.'],
  },
  {
    title: 'If something isn\'t right',
    lines: [
      '"Exports are paused": the report\'s setup mentions a sheet that is no longer on this dashboard. The dashboard\'s author fixes it in Configure.',
      'Very long reports: above about 20,000 rows a PDF runs to hundreds of pages. Excel or CSV suit large data better.',
      'Nothing appeared? Check your downloads and try again. Details, at the bottom of the panel, has a log you can send to whoever looks after the dashboard.',
    ],
    authors: 'not',
  },
  {
    title: 'If something isn\'t right',
    lines: [
      '"Exports are paused": the report\'s setup mentions a sheet that is no longer on this dashboard. Open ⚙ Configure and use Fix mapping, then save the workbook.',
      'Very long reports: above about 20,000 rows a PDF runs to hundreds of pages. Excel or CSV suit large data better.',
      'Nothing appeared? Check your downloads and try again. Details, at the bottom of the panel, has a log of every step.',
    ],
    authors: 'only',
  },
  {
    title: 'Setting up the report (authors)',
    lines: [
      '⚙ Configure sets up the report: title, logo and colour, a preset, which columns and how they read, groups and totals, colour rules, charts, a cover page and contents. Every tab there has its own Help.',
      'After Save in Configure, save the workbook too (Ctrl+S): Tableau keeps the setup inside the workbook.',
      'People viewing the dashboard export with your setup. They can untick sheets and change the page for their own export, but not the setup.',
    ],
    authors: 'only',
  },
];

let guide: HTMLElement;
let button: HTMLButtonElement;

/** Wire the panel's Help button. `authoring` is asked each time the guide opens. */
export function setupGuide(authoring: () => boolean): void {
  guide = document.getElementById('guide')!;
  button = document.getElementById('help') as HTMLButtonElement;
  button.innerHTML = icon('info');
  button.addEventListener('click', () => (guide.hidden ? open(authoring()) : close()));
  const closeButton = document.getElementById('guide-close') as HTMLButtonElement;
  closeButton.innerHTML = icon('close');
  closeButton.addEventListener('click', () => close());
  guide.addEventListener('keydown', (e) => {
    if (e.key === 'Escape') {
      e.stopPropagation();
      close();
    }
  });
  window.addEventListener('resize', place);
}

function open(isAuthor: boolean): void {
  const body = document.getElementById('guide-body')!;
  body.replaceChildren(
    Object.assign(document.createElement('p'), {
      className: 'guide-intro',
      textContent: 'PixelPrint turns this dashboard into a report you can print or send: a PDF, Word, PowerPoint or Excel file, using the filters set right now.',
    }),
    ...SECTIONS.filter((s) => !s.authors || (s.authors === 'only') === isAuthor).map(section),
  );
  place();
  guide.hidden = false;
  button.setAttribute('aria-expanded', 'true');
  body.scrollTop = 0;
  (document.getElementById('guide-close') as HTMLButtonElement).focus();
}

function close(): void {
  guide.hidden = true;
  button.setAttribute('aria-expanded', 'false');
  button.focus();
}

function section(s: GuideSection): HTMLElement {
  const el = Object.assign(document.createElement('section'), { className: 'guide-section' });
  el.appendChild(Object.assign(document.createElement('h3'), { textContent: s.title }));
  s.lines.forEach((line, i) => {
    el.appendChild(Object.assign(document.createElement('p'), { textContent: line }));
    if (s.formats && i === 0) {
      const list = document.createElement('ul');
      for (const f of Object.keys(FORMATS) as ReportFormat[]) {
        const li = document.createElement('li');
        li.append(Object.assign(document.createElement('b'), { textContent: FORMATS[f].name }), document.createTextNode(`: ${FORMATS[f].hint.charAt(0).toLowerCase()}${FORMATS[f].hint.slice(1)}`));
        list.appendChild(li);
      }
      el.appendChild(list);
    }
  });
  return el;
}

/** Under the top bar, whatever its height (it wraps in a narrow panel). */
function place(): void {
  const bar = document.querySelector<HTMLElement>('.topbar');
  guide.style.top = `${bar?.offsetHeight ?? 46}px`;
}
