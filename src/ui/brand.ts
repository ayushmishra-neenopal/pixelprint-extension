import { brandTextColor, contrastText, DEFAULT_BRAND_COLOR, mixColor } from '../report/template';

// Phase 6d: the panel and dialog take on the report's brand colour (template, 4b), so the
// extension looks like part of the client's dashboard rather than bringing its own colour.
// A very light brand colour can't carry white text or be read as text on white, so the
// text shade (brandTextColor) is darkened until it reaches WCAG AA (4.5:1). The exporters use
// the same function, so panel, Proof and the files always agree.

export function applyBrand(color: string | undefined): void {
  const brand = /^#[0-9a-f]{6}$/i.test(color ?? '') ? color! : DEFAULT_BRAND_COLOR;
  const root = document.documentElement.style;
  root.setProperty('--accent', brand);
  root.setProperty('--accent-ink', contrastText(brand) === '#FFFFFF' ? '#FFFFFF' : '#1F2933');
  root.setProperty('--accent-strong', mixColor(brand, '#000000', 0.22));
  root.setProperty('--accent-soft', mixColor(brand, '#FFFFFF', 0.88));
  root.setProperty('--accent-text', brandTextColor(brand));
}
