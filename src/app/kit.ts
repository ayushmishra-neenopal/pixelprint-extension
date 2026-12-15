// Shared bits of PixelPrint's own screens (entry, create flow, saved reports, schedules): icons,
// the logo and HTML escaping.

export type IconName =
  | 'trash'
  | 'chevron'
  | 'pill'
  | 'folder'
  | 'send'
  | 'user'
  | 'plus'
  | 'play'
  | 'pause'
  | 'dashboard'
  | 'x'
  | 'warn'
  | 'clock' | 'resize' | 'minimize' | 'restore' | 'download' | 'bars' | 'mail' | 'arrow' | 'back' | 'info' | 'check' | 'file' | 'calendar' | 'layers' | 'logout' | 'edit' | 'copy' | 'table' | 'image' | 'panel' | 'home' | 'lock';
const ICONS: Record<IconName, string> = {
  trash: '<path d="M4.5 6.5h15"/><path d="M9.5 6.5V4h5v2.5"/><path d="M6.5 6.5 7.5 20h9l1-13.5"/><path d="M10 10.5v6M14 10.5v6"/>',
  folder: '<path d="M3.5 6.5a1.5 1.5 0 0 1 1.5-1.5h4.5l2 2.5H19a1.5 1.5 0 0 1 1.5 1.5v9A1.5 1.5 0 0 1 19 19.5H5A1.5 1.5 0 0 1 3.5 18z"/>',
  send: '<path d="M21 3.5 10.5 14"/><path d="M21 3.5 14.5 21l-4-7-7-4z"/>',
  user: '<circle cx="12" cy="8.5" r="3.8"/><path d="M4.5 20.5c1.2-3.6 4-5.5 7.5-5.5s6.3 1.9 7.5 5.5"/>',
  plus: '<path d="M12 5v14M5 12h14"/>',
  play: '<path d="M8 5.5v13l10.5-6.5z"/>',
  pause: '<path d="M8.5 5.5v13M15.5 5.5v13"/>',
  dashboard: '<rect x="3.5" y="4" width="17" height="16" rx="2"/><path d="M3.5 9h17M11 9v11"/><path d="M14 12.5h3.5M14 16h3.5"/>',
  x: '<path d="M6 6l12 12M18 6 6 18"/>',
  warn: '<path d="M12 4 2.8 19.5h18.4z"/><path d="M12 10v4.5M12 17v.2"/>',
  clock: '<circle cx="12" cy="12" r="8.5"/><path d="M12 7.5V12l3 2"/>',
  resize: '<path d="M14 4h6v6"/><path d="M10 20H4v-6"/><path d="M20 4l-7 7M4 20l7-7"/>',
  minimize: '<path d="M5 12h14"/>',
  restore: '<rect x="5" y="5" width="14" height="14" rx="2"/>',
  download: '<path d="M12 3.5v11"/><path d="m7.5 10.5 4.5 4.5 4.5-4.5"/><path d="M4.5 17.5v3h15v-3"/>',
  bars: '<rect x="3.5" y="12" width="4" height="8.5" rx="1"/><rect x="10" y="7.5" width="4" height="13" rx="1"/><rect x="16.5" y="3.5" width="4" height="17" rx="1"/>',
  mail: '<rect x="3" y="5" width="18" height="14" rx="2"/><path d="m3.5 6.5 8.5 6.5 8.5-6.5"/>',
  arrow: '<path d="M4 12h15"/><path d="m13 6 6 6-6 6"/>',
  back: '<path d="M20 12H5"/><path d="m11 6-6 6 6 6"/>',
  info: '<circle cx="12" cy="12" r="9"/><path d="M12 11v5.5M12 7.6v.2"/>',
  lock: '<rect x="5" y="10.5" width="14" height="10" rx="2"/><path d="M8.5 10.5V8a3.5 3.5 0 0 1 7 0v2.5"/>',
  check: '<path d="m5 12.5 4.5 4.5L19 7.5"/>',
  file: '<path d="M6 3h8l4 4v14H6z"/><path d="M14 3v4h4"/><path d="M12 11v6M9 14h6"/>',
  calendar: '<rect x="3.5" y="5" width="17" height="15.5" rx="2"/><path d="M3.5 9.5h17M8 3v4M16 3v4"/><path d="M8 13h.01M12 13h.01M16 13h.01M8 16.5h.01M12 16.5h.01"/>',
  layers: '<path d="M12 3 21 7.5 12 12 3 7.5z"/><path d="m3 12 9 4.5 9-4.5"/><path d="m3 16.5 9 4.5 9-4.5"/>',
  logout: '<path d="M10 4H5v16h5"/><path d="m15 8 4 4-4 4M19 12H9.5"/>',
  edit: '<path d="M4 20h4L19 9l-4-4L4 16z"/><path d="m13.5 6.5 4 4"/>',
  copy: '<rect x="8.5" y="8.5" width="11.5" height="12" rx="1.5"/><path d="M15.5 8.5V5a1.5 1.5 0 0 0-1.5-1.5H5.5A1.5 1.5 0 0 0 4 5v9.5A1.5 1.5 0 0 0 5.5 16h3"/>',
  table: '<rect x="3.5" y="4.5" width="17" height="15" rx="1.5"/><path d="M3.5 9.5h17M3.5 14.5h17M9.5 9.5v10"/>',
  image: '<rect x="3.5" y="4.5" width="17" height="15" rx="1.5"/><circle cx="9" cy="10" r="1.6"/><path d="m4 18 5.5-5 4 3.5 2.5-2 4 3.5"/>',
  panel: '<rect x="3.5" y="4" width="17" height="16" rx="2"/><path d="M3.5 8.5h17"/><path d="M7 12.5h10M7 16h6"/>',
  chevron: '<path d="m7 10 5 5 5-5"/>',
  pill: '<rect x="2.5" y="7" width="19" height="10" rx="3.5"/><path d="M12 9.5v5M9.8 12.3 12 14.5l2.2-2.2"/>',
  home: '<path d="M3.5 11 12 4l8.5 7"/><path d="M5.5 9.5V20h13V9.5"/><path d="M10 20v-5.5h4V20"/>',
};
export const svg = (name: IconName) => `<svg class="i" viewBox="0 0 24 24" aria-hidden="true" focusable="false">${ICONS[name]}</svg>`;
export const mark = () => `<span class="pe-mark"><svg viewBox="0 0 24 24" aria-hidden="true"><rect x="3.5" y="12" width="4" height="8.5" rx="1"/><rect x="10" y="7.5" width="4" height="13" rx="1"/><rect x="16.5" y="3.5" width="4" height="17" rx="1"/></svg></span>`;
export const logo = () => `<span class="pe-logo">${mark()}<span>Pixel<b>Print</b></span></span>`;
export const esc = (s: string) => s.replace(/[&<>"]/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' })[c]!);
