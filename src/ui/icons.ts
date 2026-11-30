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
