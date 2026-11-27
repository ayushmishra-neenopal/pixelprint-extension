// Phase 6d: a small inline icon set (16 px, 1.6 px stroke, currentColor), drawn for
// PixelPrint so there is no icon library or licence to manage. Decorative by default
// (aria-hidden); the button that holds an icon carries the accessible name.

const PATHS = {
  // a sheet of paper with a folded corner and lines: the product mark
  page: '<path d="M4 1.8h5.6L12.5 4.7V14.2H4z"/><path d="M9.4 1.8v3.1h3.1"/><path d="M6 8h4.5M6 10.3h4.5M6 12.4h3"/>',
  download: '<path d="M8 2.2v8"/><path d="M4.8 7.2 8 10.4l3.2-3.2"/><path d="M2.8 11.6v1.8h10.4v-1.8"/>',
  chevronDown: '<path d="m4.2 6.2 3.8 3.8 3.8-3.8"/>',
  settings:
    '<circle cx="8" cy="8" r="2.2"/><path d="M8 1.6v1.7M8 12.7v1.7M14.4 8h-1.7M3.3 8H1.6M12.5 3.5l-1.2 1.2M4.7 11.3l-1.2 1.2M12.5 12.5l-1.2-1.2M4.7 4.7 3.5 3.5"/>',
  refresh: '<path d="M13.2 7.2A5.3 5.3 0 0 0 3.5 4.6"/><path d="M3.3 1.9v2.9h2.9"/><path d="M2.8 8.8a5.3 5.3 0 0 0 9.7 2.6"/><path d="M12.7 14.1v-2.9H9.8"/>',
  pdf: '<path d="M4 1.8h5.6L12.5 4.7V14.2H4z"/><path d="M9.4 1.8v3.1h3.1"/><path d="M6 9.2h4.4M6 11.6h2.6"/>',
  table: '<rect x="2" y="2.6" width="12" height="10.8" rx="1"/><path d="M2 6.2h12M2 9.8h12M6.4 6.2v7.2"/>',
  doc: '<path d="M4 1.8h5.6L12.5 4.7V14.2H4z"/><path d="M9.4 1.8v3.1h3.1"/><path d="M6 7.8h4.5M6 10h4.5M6 12.2h4.5"/>',
  slides: '<rect x="1.8" y="2.6" width="12.4" height="8.6" rx="1"/><path d="M8 11.2v2.4M5.4 13.6h5.2"/><path d="M4.6 8.6l2-2.2 1.6 1.4 2.8-2.8"/>',
  csv: '<path d="M4 1.8h5.6L12.5 4.7V14.2H4z"/><path d="M9.4 1.8v3.1h3.1"/><path d="M5.8 8h4.8M5.8 10.2h4.8M8.2 8v4.4"/>',
  check: '<path d="m3.2 8.4 3 3 6.6-6.8"/>',
  alert: '<path d="M8 2 14.4 13.4H1.6z"/><path d="M8 6.4v3.2M8 11.6v.2"/>',
  info: '<circle cx="8" cy="8" r="6.2"/><path d="M8 7.2v4M8 4.9v.2"/>',
  close: '<path d="m4 4 8 8M12 4l-8 8"/>',
  eye: '<path d="M1.6 8s2.4-4.4 6.4-4.4S14.4 8 14.4 8 12 12.4 8 12.4 1.6 8 1.6 8z"/><circle cx="8" cy="8" r="1.9"/>',
  eyeOff: '<path d="M2 2l12 12"/><path d="M6.6 3.8A6.6 6.6 0 0 1 8 3.6c4 0 6.4 4.4 6.4 4.4a11 11 0 0 1-1.9 2.4M10.2 11.9A6 6 0 0 1 8 12.4C4 12.4 1.6 8 1.6 8a11.4 11.4 0 0 1 2.6-3"/><path d="M6.7 6.7a1.9 1.9 0 0 0 2.6 2.6"/>',
  // the app's own marks (UI redesign)
  bars: '<rect x="2.4" y="8.6" width="2.6" height="4.8" rx=".5"/><rect x="6.7" y="5.6" width="2.6" height="7.8" rx=".5"/><rect x="11" y="2.6" width="2.6" height="10.8" rx=".5"/>',
  user: '<circle cx="8" cy="5.4" r="2.6"/><path d="M2.8 14c.6-2.8 2.7-4.2 5.2-4.2s4.6 1.4 5.2 4.2"/>',
  lock: '<rect x="3" y="7" width="10" height="7" rx="1.2"/><path d="M5.2 7V5a2.8 2.8 0 0 1 5.6 0v2"/><path d="M8 9.8v1.6"/>',
  calendar: '<rect x="2" y="3" width="12" height="11" rx="1.2"/><path d="M2 6.4h12M5.2 1.6v2.6M10.8 1.6v2.6"/><path d="M5 9h.1M8 9h.1M11 9h.1M5 11.6h.1M8 11.6h.1"/>',
  layers: '<path d="M8 1.8 14.2 5 8 8.2 1.8 5z"/><path d="m1.8 8 6.2 3.2L14.2 8"/><path d="m1.8 11 6.2 3.2 6.2-3.2"/>',
  filePlus: '<path d="M4 1.8h5.6L12.5 4.7V14.2H4z"/><path d="M9.4 1.8v3.1h3.1"/><path d="M8.2 7.6v4.4M6 9.8h4.4"/>',
  search: '<circle cx="7" cy="7" r="4.4"/><path d="m10.3 10.3 3.7 3.7"/>',
  arrowRight: '<path d="M2.6 8h10.6"/><path d="m9.4 4.2 3.8 3.8-3.8 3.8"/>',
  arrowLeft: '<path d="M13.4 8H2.8"/><path d="M6.6 4.2 2.8 8l3.8 3.8"/>',
  trash: '<path d="M2.6 4.2h10.8M6.2 4.2V2.6h3.6v1.6"/><path d="M3.8 4.2l.7 9.8h7l.7-9.8"/><path d="M6.6 6.8v4.6M9.4 6.8v4.6"/>',
  folder: '<path d="M1.8 4.2a1 1 0 0 1 1-1h3.4l1.4 1.6h5.6a1 1 0 0 1 1 1v6.8a1 1 0 0 1-1 1H2.8a1 1 0 0 1-1-1z"/>',
  edit: '<path d="M10.6 2.4 13.6 5.4 5.6 13.4H2.6v-3z"/><path d="m9 4 3 3"/>',
  play: '<path d="M4.6 2.6v10.8L13 8z"/>',
  pause: '<path d="M5 3v10M11 3v10"/>',
  logout: '<path d="M6.4 2.4H3.2v11.2h3.2"/><path d="M10.4 4.8 13.6 8l-3.2 3.2M13.6 8H6.4"/>',
  home: '<path d="M2 7.4 8 2.4l6 5"/><path d="M3.6 6.2v7.4h8.8V6.2"/><path d="M6.6 13.6V9.8h2.8v3.8"/>',
  send: '<path d="M14 2 7 9M14 2l-4.4 12L7 9 2 6.4z"/>',
  grid: '<rect x="2" y="2" width="5" height="5" rx=".8"/><rect x="9" y="2" width="5" height="5" rx=".8"/><rect x="2" y="9" width="5" height="5" rx=".8"/><rect x="9" y="9" width="5" height="5" rx=".8"/>',
  map: '<path d="M1.8 3.6 5.6 2l4.8 1.6L14.2 2v10.4l-3.8 1.6-4.8-1.6-3.8 1.6z"/><path d="M5.6 2v10.4M10.4 3.6V14"/>',
  pie: '<path d="M8 1.8v6.2h6.2A6.2 6.2 0 1 1 8 1.8z"/><path d="M10 1.9a6.2 6.2 0 0 1 4.1 4.1H10z"/>',
  scatter: '<path d="M2 2v12h12"/><circle cx="5.4" cy="9.6" r=".9"/><circle cx="8" cy="6.4" r=".9"/><circle cx="11" cy="8.4" r=".9"/><circle cx="12" cy="4" r=".9"/>',
} as const;

export type IconName = keyof typeof PATHS;

export function icon(name: IconName, extraClass = ''): string {
  return `<svg class="icon ${extraClass}" viewBox="0 0 16 16" width="16" height="16" fill="none" stroke="currentColor" stroke-width="1.6" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true" focusable="false">${PATHS[name]}</svg>`;
}

/** An element version, for code that builds DOM nodes. */
export function iconEl(name: IconName, extraClass = ''): SVGElement {
  const t = document.createElement('template');
  t.innerHTML = icon(name, extraClass);
  return t.content.firstElementChild as SVGElement;
}
