// Text boxes in the report builder: the editor's HTML (contenteditable, formatted with the
// browser's own commands) ⇄ the saved model (paragraphs of runs: bold, italic, underline,
// colour; alignment and bullets per paragraph). The exporters only ever see the model.

import type { TextContent, TextParagraph, TextRun } from '../app/store';

const esc = (s: string) => s.replace(/[&<>"]/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' })[c]!);

/** The model as the editor's HTML: a <div> per paragraph, bullets in a <ul>. */
export function textToHtml(t: TextContent): string {
  const out: string[] = [];
  let list: string[] | undefined;
  const flush = () => {
    if (list) out.push(`<ul>${list.join('')}</ul>`);
    list = undefined;
  };
  for (const p of t.paragraphs) {
    const style = p.align && p.align !== 'left' ? ` style="text-align:${p.align}"` : '';
    const inner = p.runs.map(runHtml).join('') || '<br>';
    if (p.bullet) {
      list ??= [];
      list.push(`<li${style}>${inner}</li>`);
    } else {
      flush();
      out.push(`<div${style}>${inner}</div>`);
    }
  }
  flush();
  return out.join('');
}

function runHtml(r: TextRun): string {
  const css = [r.bold ? 'font-weight:700' : '', r.italic ? 'font-style:italic' : '', r.underline ? 'text-decoration:underline' : '', r.color ? `color:${r.color}` : ''].filter(Boolean).join(';');
  const text = esc(r.text);
  return css ? `<span style="${css}">${text}</span>` : text;
}

type Fmt = Omit<TextRun, 'text'>;

/** The editor's HTML as the model (what Chrome's editing commands produce: b/i/u/font/span, div/p/br, ul/li). */
export function htmlToText(el: HTMLElement, size: number): TextContent {
  const paragraphs: TextParagraph[] = [];
  let cur: TextParagraph = { runs: [] };
  const push = () => {
    paragraphs.push(cur);
    cur = { runs: [] };
  };
  const walk = (node: Node, fmt: Fmt, para: { align?: TextParagraph['align']; bullet?: boolean }) => {
    if (node.nodeType === Node.TEXT_NODE) {
      const text = (node.textContent ?? '').replace(/ /g, ' ');
      if (text) {
        if (para.align) cur.align = para.align;
        if (para.bullet) cur.bullet = true;
        const last = cur.runs[cur.runs.length - 1];
        if (last && sameFmt(last, fmt)) last.text += text;
        else cur.runs.push({ text, ...clean(fmt) });
      }
      return;
    }
    if (!(node instanceof HTMLElement)) return;
    const tag = node.tagName;
    if (tag === 'BR') {
      if (para.align) cur.align = para.align;
      if (para.bullet) cur.bullet = true;
      push();
      return;
    }
    const f: Fmt = { ...fmt };
    const st = node.style;
    if (tag === 'B' || tag === 'STRONG' || st.fontWeight === 'bold' || Number(st.fontWeight) >= 600) f.bold = true;
    if (st.fontWeight === 'normal' || (Number(st.fontWeight) > 0 && Number(st.fontWeight) < 600)) f.bold = false;
    if (tag === 'I' || tag === 'EM' || st.fontStyle === 'italic') f.italic = true;
    if (tag === 'U' || st.textDecoration.includes('underline') || st.textDecorationLine.includes('underline')) f.underline = true;
    const color = toHex(node.getAttribute('color') ?? st.color);
    if (color) f.color = color;
    if (tag === 'UL' || tag === 'OL') {
      if (cur.runs.length) push();
      node.childNodes.forEach((c) => walk(c, f, { ...para, bullet: true }));
      return;
    }
    if (tag === 'DIV' || tag === 'P' || tag === 'LI') {
      if (cur.runs.length) push();
      const align = (['center', 'right'] as const).find((a) => st.textAlign === a) ?? (st.textAlign === 'left' ? undefined : para.align);
      const p = { align, bullet: tag === 'LI' || para.bullet };
      const before = paragraphs.length;
      node.childNodes.forEach((c) => walk(c, f, p));
      // the block's own paragraph: its runs, or an empty line (<div><br></div> already pushed one)
      if (cur.runs.length || paragraphs.length === before) {
        if (p.align) cur.align = p.align;
        if (p.bullet) cur.bullet = true;
        push();
      }
      return;
    }
    node.childNodes.forEach((c) => walk(c, f, para));
  };
  el.childNodes.forEach((c) => walk(c, {}, {}));
  if (cur.runs.length || !paragraphs.length) push();
  return { paragraphs, size };
}

const clean = (f: Fmt): Fmt => ({ ...(f.bold ? { bold: true } : {}), ...(f.italic ? { italic: true } : {}), ...(f.underline ? { underline: true } : {}), ...(f.color ? { color: f.color } : {}) });
const sameFmt = (a: TextRun, b: Fmt) => !!a.bold === !!b.bold && !!a.italic === !!b.italic && !!a.underline === !!b.underline && (a.color ?? '') === (b.color ?? '');

/** "rgb(12, 34, 56)" / "#abc" / "#aabbcc" → "#AABBCC"; anything else → undefined. */
export function toHex(c: string | null | undefined): string | undefined {
  if (!c) return undefined;
  const rgb = /^rgba?\((\d+),\s*(\d+),\s*(\d+)/.exec(c);
  if (rgb) return `#${[rgb[1], rgb[2], rgb[3]].map((n) => Number(n).toString(16).padStart(2, '0')).join('')}`.toUpperCase();
  if (/^#[0-9a-f]{6}$/i.test(c)) return c.toUpperCase();
  if (/^#[0-9a-f]{3}$/i.test(c)) return `#${[...c.slice(1)].map((x) => x + x).join('')}`.toUpperCase();
  return undefined;
}

/** Plain text of a text box (one line per paragraph). */
export const plainText = (t: TextContent | undefined): string => (t?.paragraphs ?? []).map((p) => p.runs.map((r) => r.text).join('')).join('\n');
