// Tableau's chart SVGs (createVizImageAsync) as pdfmake can draw them. Learned in the
// Phase 5c probe (Tableau Desktop 2026.1):
//  - the root has width/height in **mm** ("67.2042mm") and no viewBox, while the drawing
//    uses px at 96 dpi → pdfmake's svg-to-pdfkit scales it wrong (zoomed, cropped);
//  - text uses Tableau's own fonts (Tableau Book/Medium/Light, Benton Sans) that pdfmake
//    doesn't have → its font lookup fails. With text already on the page it falls back to
//    the current font (Roboto); alone in a document it crashes ("reading 'encode'").
// Fix: px size + viewBox, and every font-family → Roboto.

const MM_TO_PX = 96 / 25.4;

export interface NormalisedSvg {
  svg: string;
  width: number; // px
  height: number; // px
}

export function normaliseTableauSvg(svg: string): NormalisedSvg {
  const size = (attr: 'width' | 'height'): number | null => {
    const m = new RegExp(`<svg[^>]*\\s${attr}="([\\d.]+)(mm|px)?"`).exec(svg);
    if (!m) return null;
    return Math.round(m[2] === 'mm' ? parseFloat(m[1]) * MM_TO_PX : parseFloat(m[1]));
  };
  const width = size('width') ?? 640;
  const height = size('height') ?? 300;
  let out = svg
    .replace(/(<svg[^>]*?)\swidth="[\d.]+(mm|px)?"/, `$1 width="${width}"`)
    .replace(/(<svg[^>]*?)\sheight="[\d.]+(mm|px)?"/, `$1 height="${height}"`)
    .replace(/font-family="[^"]*"/g, 'font-family="Roboto"');
  if (!/<svg[^>]*\sviewBox=/.test(out)) out = out.replace(/<svg\b/, `<svg viewBox="0 0 ${width} ${height}"`);
  return { svg: out, width, height };
}
