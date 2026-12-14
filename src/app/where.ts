// Where PixelPrint runs: Tableau Desktop, or a dashboard published to Tableau Cloud / Server.
// Tableau says so in tableau.extensions.environment.context. Scheduling runs on PixelPrint's
// backend for published dashboards only, so on Desktop the Schedule buttons are shown greyed out
// with a note saying where it works.

/** Tableau's ExtensionContext values: 'desktop', 'public-desktop', 'server', 'cloud', 'public-web'. */
let context: string | undefined;

/**
 * Development and the mock test build only: `?context=cloud` (or server, desktop…) in the address
 * stands in for Tableau's answer, to try both. The mock dashboard reports 'desktop'.
 */
function override(): string | undefined {
  if (!(import.meta.env.DEV || import.meta.env.MODE === 'mocktest')) return undefined;
  return new URLSearchParams(location.search).get('context')?.trim().toLowerCase() || undefined;
}

/** Remember where Tableau says PixelPrint runs (call once Tableau is initialised). */
export function setTableauContext(value: string | undefined): void {
  context = override() ?? (typeof value === 'string' && value ? value.toLowerCase() : undefined);
}

/** Tableau's context as told (undefined before setTableauContext, or outside Tableau). */
export const tableauContext = (): string | undefined => context;

/** A published dashboard (Tableau Cloud or Server), where scheduling works. */
export const isPublished = (): boolean => context === 'cloud' || context === 'server';

/** Scheduling is offered only on published dashboards (the backend can't reach Tableau Desktop). */
export const canSchedule = (): boolean => isPublished();

/** Shown under (and on) the greyed-out Schedule buttons. */
export const SCHEDULE_ONLY_PUBLISHED = 'Scheduling is available only when this dashboard is published to Tableau Cloud.';
/** Shorter, where there's little room. */
export const SCHEDULE_ONLY_PUBLISHED_SHORT = 'Available on Tableau Cloud only';
