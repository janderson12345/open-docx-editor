// Lines holding runs of different sizes or fonts, or raised and lowered runs. Word makes such a line as tall as the
// highest run's top above the baseline (its font's ascent, plus its raise) and the lowest run's foot below it (its
// descent, less its raise), each from its own font: max(ascent + raise) + max(descent - raise); "multiple" spacing adds
// (multiple - 1) times the tallest font's single line below the text (Word's PDFs of 136 generated cases: Times New
// Roman, Calibri, Arial and Aptos, 8 to 16pt runs raised and lowered 3 to 8pt in 10 to 12pt text, single, 1.15 and
// double spacing, within 0.02pt). The ascent is the font's Windows ascent plus its external leading, the descent its
// Windows descent (baseline.js wordAscent).
//
// The browser centres each run's leading on its own text instead, so the split above and below differs by font: a 12pt
// run raised 3pt in 10pt Times New Roman made a line 0.48px short, in Calibri 0.47px tall, at double spacing 1.5px off.
// Runs of only spaces or tabs don't count (Word's PDFs: a 16pt tab or space in 10pt text leaves a 10pt line).
//
// So in such a paragraph each text span gets Word's box: a line height of its top plus its foot, and a vertical-align
// that puts that box where Word's is, its text moved back by the same amount (position: relative), so the text stays
// where it was drawn and only the line's extent changes.
import { knownFamily, raiseOf, wordAscent } from './baseline.js';
import { lineFactor } from '../ooxml/props.js';
import { eastMetrics } from '../fonts/wordmetrics.js';

// The East Asian fonts a check box or another symbol is set in beside Latin text (Word's check box control writes
// U+2610 in MS Gothic): Word's line for one is 332/256 of its size whatever the Latin font beside it, in Arial, Times
// New Roman and Calibri at 10 to 12pt (its PDFs of 70 generated documents: 17.292px at 10pt, 19.023px at 11pt,
// 20.750px at 12pt): the font's ascent and descent, 220 and 36 of 256, each 1.3 times and cut to a whole unit, the
// added part half above and half below (wordmetrics.js eastMetrics: [ascent, line] per em).
const eastFamily = (cs) => { const f = cs.fontFamily.split(',')[0].replace(/["']/g, '').trim().toLowerCase(); return eastMetrics(f) ? f : ''; };
// Symbol fonts a bullet is typed in before the text (a list made by hand: a Symbol bullet, a few small spaces, then text
// in another font than the paragraph's): Word sizes that line as any line of mixed runs, the symbol font's Windows ascent
// and descent among the others' ([ascent, line] per em, from the fonts Windows ships). Word's prints of 5 generated
// documents (why-tests rows, sym-*): Symbol before Calibri 11pt in a Times New Roman paragraph, a first line of 18.72px
// (Symbol's ascent and Calibri's descent), the next ones Calibri's 17.92; before Times New Roman, 17.92 then 16.8-16.96;
// Wingdings, no taller than the text. A font left unknown here left the paragraph as it was, every line in the
// paragraph font's line height (sample 3332's bulleted cells, 1px a line short).
const SYMBOL_FONTS = { symbol: [1.0054, 1.2251], wingdings: [0.8989, 1.1099], 'wingdings 2': [0.8433, 1.0542], 'wingdings 3': [0.9277, 1.1386], webdings: [0.7998, 1.0] };
Object.setPrototypeOf(SYMBOL_FONTS, null);
const symbolFamily = (cs) => { const f = cs.fontFamily.split(',')[0].replace(/["']/g, '').trim().toLowerCase(); return SYMBOL_FONTS[f] ? f : ''; };
const tops = new Map(); // font, line height -> the browser's top of a span's box above its baseline (px)
// (Until fonts load: one measured in the fallback while a web font was on its way stayed for good otherwise.)
if (typeof document !== 'undefined' && document.fonts) document.fonts.addEventListener('loadingdone', () => tops.clear());
let probe = null;

/** The browser's top (px) of the box of a span in `cs`'s font with line height `lh` (px), above its baseline. */
function boxTop(cs, lh, host) {
  const font = `${cs.fontStyle}|${cs.fontWeight}|${cs.fontSize}|${cs.fontFamily}`;
  const key = `${font}|${lh}`;
  if (tops.has(key)) return tops.get(key);
  if (!probe) {
    probe = document.createElement('div');
    probe.setAttribute('aria-hidden', 'true');
    probe.style.cssText = 'position:absolute;left:-9999px;top:0;visibility:hidden;white-space:nowrap;line-height:0;font-size:0';
    probe.innerHTML = '<span>X<i style="display:inline-block;width:0;height:0"></i></span>';
  }
  host.append(probe);
  const s = probe.firstChild;
  s.style.fontFamily = cs.fontFamily;
  s.style.fontSize = cs.fontSize;
  s.style.fontWeight = cs.fontWeight;
  s.style.fontStyle = cs.fontStyle;
  s.style.lineHeight = `${lh}px`;
  const v = probe.querySelector('i').getBoundingClientRect().top - probe.getBoundingClientRect().top;
  probe.remove();
  if (tops.size > 4000) tops.clear();
  tops.set(key, v);
  return v;
}

/** A span's line height (px) as the stylesheet gives it (--odx-lhv: a number of its font size, or a length), or 0. */
function cssLine(cs, fs) {
  const v = cs.getPropertyValue('--odx-lhv').trim();
  if (v.endsWith('px')) return parseFloat(v) || 0;
  const n = Number(v);
  return Number.isFinite(n) && n > 0 ? n * fs : 0;
}

const MAX_TEXTS = 2000; // (a paragraph of more runs than this is left as it is)
const REF_MARK = '[data-kind$="Ref"], [data-kind$="Reference"]'; // a note's reference mark, in the text or the note

/**
 * A paragraph of nothing but spaces (no text, no tabs or breaks): Word makes its line the paragraph mark's alone, as an
 * empty paragraph's, whatever size the spaces are in (Word: an 18pt space, an 18pt and a 12pt one, or an 18pt lowered
 * one, over a 12pt mark: a 12pt line; a 12pt space over an 18pt mark: an 18pt line). So its spans get no box and the
 * paragraph its own line, as an empty one has (editor.css, data-odx-mix="mark"). undefined: not such a paragraph; null:
 * one already laid out as Word does (all its spaces in the mark's size, none raised or lowered).
 */
function blankOnly(el, pcs) {
  if (/[^ \u200b]/.test(el.textContent) || !el.textContent || el.querySelector('.odx-tab, .odx-opaque-inline')) return undefined; // (plain spaces: a no-break space sizes its line, pararules.js)
  const pfs = parseFloat(pcs.fontSize) || 0;
  const spans = [];
  let differs = false;
  const walk = document.createTreeWalker(el, NodeFilter.SHOW_TEXT);
  for (let t = walk.nextNode(); t; t = walk.nextNode()) {
    if (!t.data) continue;
    if (spans.length >= MAX_TEXTS) return null;
    const span = t.parentElement;
    if (span.closest('sup, sub')) differs = true;
    if (!span.classList.contains('odx-t') || span.childNodes.length !== 1) { if (span !== el) differs = true; continue; }
    if (Math.abs(parseFloat(getComputedStyle(span).fontSize) - pfs) > 0.01) differs = true;
    spans.push([span, 'line-height:0']);
  }
  return differs ? { spans, mark: true } : null;
}

/**
 * Word's boxes for the text spans of a paragraph `el` (drawn, in the document) whose runs differ in font, size or raise,
 * where the browser's lines would come out more than 0.05px off Word's: { spans: [[span, css]] }, or null to leave it.
 * Only "auto" spacing of 1 or more (exact and at-least lines aren't sized from their runs this way), and not a paragraph
 * with pictures, equations, breaks, fields drawn as text or a document grid.
 */
export function mixedLines(el, host) {
  if (el.tagName !== 'P' || el.dataset.odxGrid === '1') return null;
  const pcs = getComputedStyle(el);
  const rm = pcs.getPropertyValue('--odx-runmult').trim();
  const mult = rm ? parseFloat(rm) : 1; // (no spacing of its own: single, sample S078's footer)
  if (!(mult >= 1) || pcs.getPropertyValue('--odx-lhlen').trim() === '1') return null;
  // (A note's reference mark is raised text in a smaller size: it doesn't size its line, as sup and sub don't. A note's
  // first line holds its own; 3696-like notes, Calibri text after a Times New Roman quote mark, were a Times line.)
  if (el.querySelector(`img:not(.ProseMirror-separator), math, svg, br:not(.ProseMirror-trailingBreak), .odx-opaque-inline:not(:empty, ${REF_MARK}), .odx-strut`)) return null;
  // (A label's room over the first text stays: editor.css puts it in that text's box, whatever box it has here.)
  const blankLine = blankOnly(el, pcs);
  if (blankLine !== undefined) return blankLine;
  const walk = document.createTreeWalker(el, NodeFilter.SHOW_TEXT);
  const groups = new Map();
  const spans = [];
  let n = 0;
  for (let t = walk.nextNode(); t; t = walk.nextNode()) {
    if (!t.data) continue;
    if (++n > MAX_TEXTS) return null;
    const span = t.parentElement;
    if (span.closest(`sup, sub, ${REF_MARK}`)) continue; // (raised and lowered text in Word's smaller size doesn't size its line)
    // A run of nothing but spaces or tabs doesn't size its line in Word (16pt tabs or spaces in a line of 10pt text: a 10pt
    // line; sample S078's footer, its tabs in the Footer style's 12pt between 10pt runs).
    const blank = !t.data.trim();
    if (blank && span.classList.contains('odx-tab')) continue; // (a tab in the body: no box of its own, line-height 0)
    if (!span.classList.contains('odx-t') || span.childNodes.length !== 1) return null;
    const cs = getComputedStyle(span);
    const family = eastFamily(cs) || knownFamily(cs) || symbolFamily(cs);
    if (!family && !blank) return null;
    const fs = parseFloat(cs.fontSize);
    const raise = raiseOf(span, el);
    if (!(fs > 0) || raise == null) return null;
    const key = `${blank ? 'blank|' : ''}${cs.fontFamily}|${cs.fontSize}|${raise}|${cs.fontWeight}|${cs.fontStyle}`;
    let g = groups.get(key);
    if (!g) {
      const lb = cssLine(cs, fs);
      if (!(lb > 0)) return null;
      g = { cs, fs, raise, blank, chars: 0, lb };
      if (!blank) {
        const east = eastMetrics(family);
        const sym = SYMBOL_FONTS[family];
        const a = east ? east[0] : sym ? sym[0] : wordAscent(family);
        const f = east ? east[1] : sym ? sym[1] : lineFactor(family);
        if (!(f > a)) return null;
        Object.assign(g, { T: a * fs + raise, B: (f - a) * fs - raise, L: f * fs, east: !!east });
      }
      g.word = `${family}|${cs.fontSize}|${raise}`;
      groups.set(key, g);
    }
    g.chars += t.data.length;
    spans.push([span, g]);
  }
  const all = [...groups.values()];
  const gs = all.filter((g) => !g.blank);
  // (Runs differing only in weight or slant are one size to Word: sample 24's DejaVu Sans paragraphs with bold and
  // italic runs, whose stand-in's bold face the browser gives other metrics, came out 0.75px a line short as mixed.)
  if (!gs.length || (all.length === gs.length && new Set(gs.map((g) => g.word)).size < 2)) return null;
  const max = (k) => Math.max(...gs.map((g) => g[k]));
  const word = max('T') + max('B') + (mult - 1) * max('L');
  // The browser's line as drawn now, all of the runs on one line: each span's box centred on its own text.
  let bt = -Infinity, bb = -Infinity;
  for (const g of all) {
    const top = boxTop(g.cs, g.lb, host);
    bt = Math.max(bt, top + g.raise);
    bb = Math.max(bb, g.lb - top - g.raise);
  }
  // (A line holding an East Asian symbol to a 64th of a pixel: a form of 25 check-box lines at 0.02 to 0.05px each
  // ended its page a pixel low, with nothing else in it off.)
  // Left as it is only where its baseline is Word's too, not just its height: a Segoe UI Symbol check box opening an
  // 8pt Arial line makes the browser's line as tall as Word's, its baseline 1px lower (Word's PDFs of generated
  // documents at single, 1.15 and double spacing: 0.9-1.06px low; 82 samples' check-box lists, 0.85-1.1px). (Runs in
  // more than one font or size, that is: a paragraph in one font with a run of spaces in another is sized and shifted
  // as one font's, which baseline.js's offsets were fitted on; given Word's boxes, a sample's lines printed 0.9px high.)
  const tol = gs.some((g) => g.east) ? 0.008 : 0.05;
  const mixed = new Set(gs.map((g) => g.word)).size > 1;
  if (Math.abs(bt + bb - word) <= tol && (!mixed || Math.abs(bt - max('T')) <= tol)) return null;
  // Under "multiple" spacing the extra goes below the line's lowest foot, from its tallest font: each run's box reaches
  // its own extra below the paragraph's main text's foot (the runs most of its text is in), which the runs' own lines
  // nearly always share, so a line's foot comes out as Word's.
  const base = gs.reduce((x, y) => (y.chars > x.chars ? y : x));
  for (const g of all) {
    // (A blank run's box: nothing, a point on its line.)
    if (g.blank) { g.css = 'line-height:0'; continue; }
    const foot = (mult > 1 ? Math.max(g.B, base.B) : g.B) + (mult - 1) * g.L;
    const lh = Math.round((g.T + foot) * 1000) / 1000;
    if (!(lh > 0)) return null;
    const v = Math.round((g.T - g.raise - boxTop(g.cs, lh, host)) * 1000) / 1000;
    g.css = `line-height:${lh}px;vertical-align:${v}px;position:relative;top:${v}px`;
  }
  return { spans: spans.map(([s, g]) => [s, g.css]) };
}
