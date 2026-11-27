import { Resvg } from '@resvg/resvg-js';
import { DOMParser, onErrorStopParsing } from '@xmldom/xmldom';
import { renderView } from './tableau.mjs';

const svgNamespace = 'http://www.w3.org/2000/svg';
const identity = 'matrix(1,0,0,1,0,0)';

function elements(parent) {
  return Array.from(parent?.childNodes ?? []).filter((node) => node.namespaceURI === svgNamespace);
}

function automaticCaptionLine(group, height) {
  if (group.localName !== 'g' || group.hasAttribute('clip-path')
      || group.getAttribute('transform') !== identity) return undefined;

  const lines = elements(group);
  // Tableau's default caption is left-aligned gray text in a separate root-level drawing group.
  if (lines.length !== 1) return undefined;
  const [line] = lines;
  const baseline = Number(line.getAttribute('y'));
  // Tableau scales the caption font with the workbook's text settings (13 by default).
  const size = Number(line.getAttribute('font-size'));
  if (line.localName !== 'text' || line.getAttribute('x') !== '0'
      || line.getAttribute('fill')?.toLowerCase() !== '#666666'
      || !(size >= 8 && size <= 24) || line.getAttribute('font-weight') !== '400'
      || !(baseline >= height / 2 && baseline <= height) || !line.textContent.trim()) return undefined;
  return { baseline, size };
}

function readTableauImage(source) {
  if (/<!DOCTYPE/i.test(source)) return undefined;
  const document = new DOMParser({ onError: onErrorStopParsing }).parseFromString(source, 'image/svg+xml');
  const root = document.documentElement;
  if (root?.namespaceURI !== svgNamespace || root.localName !== 'svg') return undefined;
  const rootElements = elements(root);
  if (!rootElements.some((node) => node.localName === 'desc' && node.textContent.trim() === 'Rendered by Tableau')) return undefined;
  const drawings = rootElements.filter((node) => node.localName === 'g');
  if (drawings.length !== 1) return undefined;
  return { document, drawing: drawings[0], groups: elements(drawings[0]) };
}

function automaticCaption(groups, height) {
  const lines = [];
  let nextBaseline;
  let fontSize;
  for (const group of groups.slice().reverse()) {
    const line = automaticCaptionLine(group, height);
    if (!line || (fontSize !== undefined && line.size !== fontSize)) break;
    const gap = nextBaseline - line.baseline;
    if (nextBaseline !== undefined && (gap < line.size * 0.9 || gap > line.size * 1.55)) break;
    lines.push(group);
    nextBaseline = line.baseline;
    fontSize = line.size;
  }
  if (!lines.length) return undefined;
  const caption = lines.map((group) => group.textContent.trim()).reverse().join(' ');
  const describesView = /\b(?:broken down by|for each|(?:color|size|shape) shows|the marks are labeled|the view (?:is filtered|shows))\b/i.test(caption);
  const lastBaseline = automaticCaptionLine(lines[0], height).baseline;
  const precedingGroups = groups.slice(0, -lines.length);
  if ((!describesView && height - lastBaseline > fontSize * 0.7) || !precedingGroups.some((node) => node.hasAttribute('clip-path'))) return undefined;
  return { lines, baseline: nextBaseline, fontSize };
}

function scrollRect(group, fill, stroke) {
  if (group?.getAttribute('fill')?.toLowerCase() !== fill || group.getAttribute('stroke')?.toLowerCase() !== stroke
      || group.hasAttribute('clip-path') || group.getAttribute('transform') !== identity) return undefined;
  const [rect, extra] = elements(group);
  if (rect?.localName !== 'rect' || extra) return undefined;
  const box = ['x', 'y', 'width', 'height'].map((attr) => Number(rect.getAttribute(attr)));
  if (box.every(Number.isFinite)) return box;
}

function scrollAxes(groups) {
  const axes = new Set();
  for (let i = 0; i + 3 < groups.length; i++) {
    const track = scrollRect(groups[i], '#ffffff', 'none');
    const thumb = track && scrollRect(groups[i + 2], '#f0f0f0', 'none');
    if (!thumb || String(track) !== String(scrollRect(groups[i + 1], 'none', '#b0b0b0'))
        || String(thumb) !== String(scrollRect(groups[i + 3], 'none', '#b0b0b0'))) continue;
    for (const axis of [0, 1]) {
      const crossAxis = 1 - axis;
      if (track[crossAxis] === thumb[crossAxis] && track[crossAxis + 2] === thumb[crossAxis + 2]
          && track[crossAxis + 2] >= 8 && track[crossAxis + 2] <= 24
          && thumb[axis + 2] > 0 && thumb[axis + 2] < track[axis + 2]
          && thumb[axis] >= track[axis] && thumb[axis] + thumb[axis + 2] <= track[axis] + track[axis + 2]) axes.add(axis);
    }
  }
  return axes;
}

function renderPng(png, cropHeight) {
  const width = png.readUInt32BE(16);
  const height = png.readUInt32BE(20);
  return new Resvg(`<svg xmlns="${svgNamespace}" width="${width}" height="${cropHeight ?? height}">
    <image width="${width}" height="${height}" href="data:image/png;base64,${png.toString('base64')}"/>
  </svg>`).render();
}

function hasScrollBar({ pixels, width, height }) {
  const spans = [width, height];
  for (const axis of [0, 1]) {
    const [length, depth] = [spans[axis], spans[1 - axis]];
    function gray(along, across) {
      const index = (axis === 0 ? across * width + along : along * width + across) * 4;
      const red = pixels[index];
      return red === pixels[index + 1] && red === pixels[index + 2] && pixels[index + 3] === 255 ? red : -1;
    }
    for (let across = 0; across < depth - 8; across++) {
      for (let start = 0; start < length; start++) {
        if (gray(start, across) !== 176) continue;
        let end = start + 1;
        while (end < length && gray(end, across) === 176) end++;
        if (end - start >= 28) {
          for (let thickness = 8; thickness <= 24 && across + thickness < depth; thickness++) {
            const middle = across + Math.floor(thickness / 2);
            if (gray(start, middle) !== 176 || gray(end - 1, middle) !== 176
                || gray(start, across + thickness) !== 176 || gray(end - 1, across + thickness) !== 176) continue;
            let track = 0;
            let thumb = 0;
            let along = start + 1;
            for (; along < end - 1; along++) {
              if (gray(along, across + thickness) !== 176) break;
              const value = gray(along, middle);
              if (value === 255) track++;
              else if (value === 240) thumb++;
              else if (value !== 176) break;
            }
            if (along === end - 1 && track >= 8 && thumb >= 8) return true;
          }
        }
        start = end - 1;
      }
    }
  }
  return false;
}

function cropMatchingCaption(original, whole, full, baseline, fontSize) {
  const viewport = renderPng(original);
  // Sized for Tableau's default 13px caption (11px ascent, 14px strip) and scaled from there.
  const start = baseline - Math.round(fontSize * 0.85);
  const stripWidth = Math.min(96, viewport.width, full.width);
  const stripHeight = Math.round(fontSize * 1.08);
  if (start < 0 || start + stripHeight > viewport.height || stripWidth < 32) return undefined;

  // The caption starts at the same left offset and font size in both Tableau renders.
  // Match its first glyphs before cropping so the chart itself is never guessed at.
  const viewportPixels = viewport.pixels;
  const fullPixels = full.pixels;
  const row = (pixels, width, y) => pixels.subarray(y * width * 4, (y * width + stripWidth) * 4);
  const sample = Array.from({ length: stripHeight }, (_, i) => row(viewportPixels, viewport.width, start + i));
  if (!sample.some((line) => line.some((value, index) => index % 4 !== 3 && value < 225))) return undefined;
  let match;
  for (let y = Math.floor(full.height / 2); y <= full.height - stripHeight; y++) {
    if (!sample.every((line, i) => line.equals(row(fullPixels, full.width, y + i)))) continue;
    if (match !== undefined) return undefined;
    match = y;
  }
  if (match !== undefined) return renderPng(whole, match).asPng();
}

// PixelPrint: the workbook-wide PowerPoint export behind getFullImage is slow (every sheet), so
// it's only asked for when the sheet's own render scrolls (a scrollbar in Tableau's drawing).
export async function renderSlideImage(connection, view, getFullImage) {
  if (view.collection !== 'worksheets') return renderView(connection, view);
  const original = await renderView(connection, view);
  let svg;
  if (original.length >= 24) {
    try {
      svg = readTableauImage((await renderView(connection, view, 'image/svg+xml')).toString('utf8'));
    } catch {
      // the SVG only helps to find scrollbars and the caption; the PNG is enough
    }
  }
  const axes = svg ? scrollAxes(svg.groups) : new Set();
  let whole;
  if (axes.size || hasScrollBar(renderPng(original))) {
    whole = await getFullImage().catch(() => undefined);
    if (!whole || whole.length < 24 || [...axes].some((axis) =>
      whole.readUInt32BE(16 + 4 * axis) <= original.readUInt32BE(16 + 4 * axis))) {
      throw new Error('The worksheet scrolls, and Tableau did not return the full view.');
    }
  }
  const image = whole ?? original;
  const full = renderPng(image);
  if (whole && hasScrollBar(full)) throw new Error('The worksheet scrolls, and Tableau did not return the full view.');
  if (!svg) return image;
  try {
    const caption = automaticCaption(svg.groups, original.readUInt32BE(20));
    if (caption) {
      // Crop Tableau's own raster above the caption so the chart keeps Tableau's exact rendering.
      const captionTop = caption.baseline - Math.round(caption.fontSize * 0.85) - 2;
      const clean = image.equals(original)
        ? (captionTop > 0 ? renderPng(image, captionTop).asPng() : undefined)
        : cropMatchingCaption(original, image, full, caption.baseline, caption.fontSize);
      if (clean) return clean;
    }
  } catch {
    // Caption cleanup is optional when Tableau changes the rendering layout.
  }
  return image;
}
