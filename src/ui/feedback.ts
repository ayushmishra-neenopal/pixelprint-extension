import { icon, type IconName } from './icons';

// Phase 6c: what the user sees while and after something happens.
// - toast(): a short message bottom-right (success, warning, error), announced to screen
//   readers. Successes and warnings close themselves; errors stay until closed.
// - startProgress(): the strip under the top bar during an export: the current step and
//   the seconds elapsed, so a long PDF never looks frozen.

type Level = 'ok' | 'warn' | 'error' | 'info';
const ICON: Record<Level, IconName> = { ok: 'check', warn: 'alert', error: 'alert', info: 'info' };

/**
 * The dashboard's Export button (PixelPrint collapsed to one button): its zone is too small for toasts and the
 * progress strip, so while it is set, messages and progress go to it instead.
 */
let relay: { toast(level: Level, title: string, detail: string): void; progress(text: string | undefined): void } | undefined;
export function relayFeedback(to: typeof relay): void {
  relay = to;
}

export function toast(level: Level, title: string, detail = ''): void {
  if (relay) return relay.toast(level, title, detail);
  const host = document.getElementById('toasts');
  if (!host) return;
  const el = document.createElement('div');
  el.className = `toast ${level}`;
  el.setAttribute('role', level === 'error' ? 'alert' : 'status');
  el.innerHTML = `${icon(ICON[level])}<b></b>${detail ? '<p></p>' : ''}<button type="button" aria-label="Close message">${icon('close')}</button>`;
  el.querySelector('b')!.textContent = title;
  if (detail) el.querySelector('p')!.textContent = detail;
  el.querySelector('button')!.addEventListener('click', () => el.remove());
  host.appendChild(el);
  while (host.children.length > 3) host.firstElementChild!.remove(); // keep the corner calm
  if (level !== 'error') window.setTimeout(() => el.remove(), level === 'warn' ? 9000 : 6000);
}

export interface Progress {
  step(text: string): void;
  done(): void;
}

export function startProgress(first: string): Progress {
  if (relay) {
    const to = relay;
    to.progress(first);
    return { step: (t) => to.progress(t), done: () => to.progress(undefined) };
  }
  const box = document.getElementById('progress');
  const text = document.getElementById('progress-text');
  const elapsed = document.getElementById('progress-elapsed');
  const started = performance.now();
  if (box && text) {
    box.hidden = false;
    text.textContent = first;
  }
  const timer = window.setInterval(() => {
    if (elapsed) elapsed.textContent = `${Math.round((performance.now() - started) / 1000)} s`;
  }, 500);
  if (elapsed) elapsed.textContent = '0 s';
  return {
    step: (t) => {
      if (text) text.textContent = t;
    },
    done: () => {
      window.clearInterval(timer);
      if (box) box.hidden = true;
    },
  };
}

/** Plain-language versions of the errors people can actually meet. */
export function friendlyError(raw: string): { title: string; detail: string } {
  if (/quality check/i.test(raw)) return { title: 'The PDF came out damaged, so it was not saved', detail: 'Export again. If it happens again, export Excel and tell the report author.' };
  if (/not allowed|permission|denied/i.test(raw)) return { title: 'Tableau did not allow reading the data', detail: 'You need the "Download summary data" permission on this workbook. Ask its owner.' };
  if (/timed? ?out|network|fetch/i.test(raw)) return { title: 'Lost the connection to Tableau while reading', detail: 'Click Refresh, then export again.' };
  return { title: 'The export stopped', detail: `Tableau said: "${raw.slice(0, 160)}". Click Refresh and export again. Details, at the bottom of the panel, has the full log.` };
}
