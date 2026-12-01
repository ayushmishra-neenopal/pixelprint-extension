/**
 * The PixelPrint window (a Tableau popup) can open with its bottom under the Windows taskbar or
 * past the screen's edge: Tableau adds its title bar to the size asked for and doesn't keep the
 * window on screen, and nobody can resize it by hand. So the page measures how much of it is
 * off screen and keeps everything (the scrolling page, Home, messages) inside the part that shows.
 */
import { log } from '../log';

export function fitWindowToScreen(): void {
  const measure = () => {
    const s = screen as Screen & { availTop?: number };
    const screenBottom = (s.availTop ?? 0) + s.availHeight;
    const windowBottom = window.screenY + window.outerHeight;
    // the browser inside Tableau may not know where its window is: then there's nothing to go by
    const known = window.outerHeight > 0 && window.screenY >= (s.availTop ?? 0) - 50 && window.screenY < screenBottom;
    const hidden = known ? Math.round(windowBottom - screenBottom) : 0;
    const cut = hidden > 0 && hidden < window.innerHeight / 2 ? hidden : 0;
    document.documentElement.style.setProperty('--pp-cut', `${cut}px`);
    document.documentElement.classList.toggle('pp-cut', cut > 0);
    return { hidden, cut, known };
  };
  const first = measure();
  log(
    `Window ${window.innerWidth}×${window.innerHeight} (outer ${window.outerWidth}×${window.outerHeight}) at y ${window.screenY}; ` +
      `screen ${screen.availWidth}×${screen.availHeight}, scale ${window.devicePixelRatio}` +
      (first.cut ? `; ${first.cut}px of it is off screen, so the page fits into the rest` : first.known ? '' : '; position unknown'),
  );
  // dev: tell the dev server's terminal what Tableau really gave this window (vite.config.ts)
  if (import.meta.env.DEV) {
    setTimeout(() => {
      const report = {
        inner: [window.innerWidth, window.innerHeight],
        outer: [window.outerWidth, window.outerHeight],
        at: [window.screenX, window.screenY],
        screen: [screen.width, screen.height],
        avail: [screen.availWidth, screen.availHeight],
        dpr: window.devicePixelRatio,
        asked: new URLSearchParams(location.search).get('asked'),
        cut: measure().cut,
      };
      void fetch('/__pixelprint/window', { method: 'POST', body: JSON.stringify(report) }).catch(() => undefined);
    }, 1200);
  }
  window.addEventListener('resize', measure);
  // the window may be placed after the page loads
  setTimeout(measure, 500);
  setTimeout(measure, 2000);
}
