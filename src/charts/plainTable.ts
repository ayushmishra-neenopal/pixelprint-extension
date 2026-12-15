import type { SheetData } from '../tableau/sheets';
import { buildCrossTable } from './crossTable';
import { isMap } from './map';
import { buildPie, buildScatter } from './shapes';
import type { SheetSpec } from './suggest';
import { buildTreemap } from './treemap';

/**
 * A sheet that Tableau shows as a plain list of rows: one card of Text marks (or Automatic marks, which Tableau
 * draws as text when only dimensions are on the shelves), discrete fields on Rows or Columns (Measure Names counts:
 * a summary of several measures), no continuous field on any shelf (that is an axis: a chart), nothing on Size,
 * and not a cross table PixelPrint can rebuild. Its "Tableau visual" is the table itself, so it shows and exports
 * as a table (Tableau's redraw of a long list comes out blank).
 *
 * Deliberately narrow: a treemap or a highlight table (Square marks), a pie, a scatter plot, a map, or any sheet
 * with a continuous measure on an axis is never a plain table.
 */
export function isPlainTable(spec: SheetSpec, raw: SheetData): boolean {
  let cards = spec.marks;
  if (cards.length > 1 && cards[0].encodings.length === 0) cards = cards.slice(1);
  if (cards.length !== 1) return false;
  const type = cards[0].type.toLowerCase();
  if (type !== 'text' && type !== 'automatic') return false;
  if (cards[0].encodings.some((e) => e.type.toLowerCase() === 'size')) return false;
  const shelves = [...spec.rows, ...spec.columns];
  if (!shelves.some((f) => !f.continuous && f.name !== 'Measure Values')) return false;
  // any continuous pill on a shelf is an axis, Measure Values included (bars or lines of several measures)
  if (shelves.some((f) => f.continuous)) return false;
  // backstop only: the checks above already rule these out
  if (isMap(spec) || buildTreemap(spec, raw) || buildPie(spec, raw) || buildScatter(spec, raw)) return false;
  return !buildCrossTable(spec, raw, '');
}
