/** The PixelPrint logo mark (rising bars on a blue tile), as on the landing page. */
export const BRAND_MARK =
  '<span class="pe-mark" aria-hidden="true"><svg viewBox="0 0 24 24"><rect x="3.5" y="12" width="4" height="8.5" rx="1"/><rect x="10" y="7.5" width="4" height="13" rx="1"/><rect x="16.5" y="3.5" width="4" height="17" rx="1"/></svg></span>';

/** Put the mark in front of a brand element (the panel's and the Configure dialog's top bars). */
export function addBrandMark(brand: HTMLElement): void {
  brand.insertAdjacentHTML('afterbegin', BRAND_MARK);
}
