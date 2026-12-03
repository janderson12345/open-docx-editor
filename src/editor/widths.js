// Text widths for fonts Edge sets with hinted advances. Edge lays some fonts out at small sizes with their hinted
// (device) advances, not the scaled design ones Word uses: Cambria 10pt comes out 3.6% narrower than its design widths,
// 12pt 1.9% wider, 11pt right, and Word's lines take fewer or more words (corpus 2's justified
// Cambria paragraph a line shorter). Each run in such a font and size gets the difference back as letter spacing: its
// text's width at 100px, scaled, against its width at its size, shared out per character (on top of the run's own
// character spacing, --odx-csp).
import { Plugin, PluginKey } from 'prosemirror-state';
import { Decoration, DecorationSet } from 'prosemirror-view';
import { fitOf } from './fittext.js';
import { wordAscent, knownFamily } from './baseline.js';
import { lineFactor } from '../ooxml/props.js';

const key = new PluginKey('odx-widths');
export const widthsPlugin = new Plugin({
  key,
  state: {
    init: () => DecorationSet.empty,
    apply(tr, set) {
      const next = tr.getMeta(key);
      return next ? DecorationSet.create(tr.doc, next) : set.map(tr.mapping, tr.doc);
    },
  },
  props: { decorations: (state) => key.getState(state) },
});

const REF = 'The quick brown fox jumps over the lazy dog while seven stored procedures were rewritten';
const hinted = new Map(); // font (style weight family) + size -> true when Edge's widths there aren't the scaled ones
// Text measured as the page lays it out, in a span of its own. (Not a canvas: Firefox's canvas measures text with
// hinted widths where its page uses the design ones, which made runs it lays out right look wrong.)
let probe = null;
function width(cs, px, text, caps = 'normal') {
  if (!probe || !probe.isConnected) {
    // (In a box of no size that clips it, and emptied after each reading: at 1000px a header's line ran from 99,999px
    // left of the page past its left edge, the page measured wider than a sheet, and a print came out shrunk to fit,
    // ten pages on seven.)
    const box = document.createElement('div');
    box.setAttribute('aria-hidden', 'true');
    box.style.cssText = 'position:absolute;left:0;top:0;width:0;height:0;overflow:hidden;visibility:hidden;pointer-events:none';
    probe = document.createElement('span');
    probe.style.cssText = 'position:absolute;left:0;top:0;white-space:pre;letter-spacing:0;word-spacing:0;font-kerning:none;font-variant-ligatures:none;line-height:normal';
    box.append(probe);
    document.body.append(box);
  }
  probe.style.font = `${cs.fontStyle} ${cs.fontWeight} ${px}px ${cs.fontFamily}`;
  probe.style.fontVariantCaps = caps;
  probe.textContent = text;
  const w = probe.getBoundingClientRect().width;
  probe.textContent = '';
  return w;
}
// The design width of `text` at `px`, scaled from a large size. From 100px, unless the browser sets advances on whole
// pixels even there (Chromium on Linux: Carlito's space 23px at 100px, for 22.66), when 1000px is taken; where 100px
// is already exact, as in Edge on Windows, it stays the one, so those corrections are the same as they were.
// (NaN when a reading is no width at all: a browser that laid nothing out for the probe. In a background tab of an
// embedded Chromium the large sizes measured 0, the design width came out 0, and every character of a Cambria paragraph
// was given minus its own width: 347 characters on one line of 576px.)
function designWidth(m, text, px) {
  const a = width(m, 100, text) / 100;
  const b = width(m, 1000, text) / 1000;
  if (!(a > 0 && b > 0)) return NaN;
  return (Math.abs(a / b - 1) > 5e-4 ? b : a) * px;
}
function isHinted(cs) {
  const k = `${cs.fontStyle} ${cs.fontWeight} ${cs.fontFamily} ${cs.fontSize}`;
  if (!hinted.has(k)) {
    const px = parseFloat(cs.fontSize);
    const at = width(cs, px, REF);
    const scaled = designWidth(cs, REF, px);
    if (!(at > 0 && scaled > 0)) return false; // (not measurable now: not kept, asked again next time)
    // (Edge's own cut of the size to 1/100px, sizeCss's business, is far under this.)
    hinted.set(k, Math.abs(at / scaled - 1) > 0.003);
  }
  return hinted.get(k);
}
// How far a hinted font's widths are ever off its design ones: Cambria 10pt 3.6% in Edge, a run of Carlito spaces on
// Chromium for Linux 11% (whole pixels each). A reading further off than this is the probe's, not the font's: no
// correction rather than one that crushes or spreads the text.
const MAX_OFF = 0.25;

// Bold over the Microsoft 365 cloud SemiBold and Demi families. They have no bold face (open-metric-fonts' stand-ins
// neither: omf.js gives each a 400 face only), so Word fakes the Bold, and its PDFs show the faked text at the Regular's
// advances: the same line breaks and line ends to 0.01pt (Word COM, 8 to 72pt, compatibility modes 12 and 15;
// docs/LAYOUT.md). Edge's faked bold keeps the widths too; Firefox's widens every character (0.42px at 10.67px, 2px at
// 96px), which broke each bold line a word or two early. Such a run is measured at weight 400 and given the difference.
const FAKE_BOLD = new Set(['aptos semibold', 'avenir next lt pro demi', 'georgia pro semibold', 'verdana pro semibold']);
const fakeBold = (cs) => (parseInt(cs.fontWeight, 10) || 400) >= 600
  && FAKE_BOLD.has(cs.fontFamily.split(',')[0].replace(/["']/g, '').trim().toLowerCase());

// A run in another font than its paragraph's (Cambria or Courier New words in a Calibri paragraph). Word makes a line
// as tall as the highest ascent and the deepest descent on it (hhea, with the line gap above), so a run whose font
// reaches no further than the paragraph's leaves the line as it is, and one with a deeper descent (Courier New) makes
// it taller below only. The browser centres each run's leading on its own font's box, so a run in a font with a
// smaller box but a taller ascent made the line taller (Cambria: 1.3px, Courier New twice Word's 0.7px). Such a run
// gets the line height that keeps its box inside the paragraph font's, moved out only as far as Word's grows.
const boxes = new Map(); // font, size, line height -> [above, below] the baseline of a text span's box, px
let lineProbe = null;
function spanBox(font, lh, where) {
  const k = `${font}|${lh}`;
  if (boxes.has(k)) return boxes.get(k);
  if (!lineProbe) {
    lineProbe = document.createElement('div');
    lineProbe.setAttribute('aria-hidden', 'true');
    lineProbe.style.cssText = 'position:absolute;left:-99999px;top:0;visibility:hidden;white-space:nowrap;line-height:0';
    lineProbe.innerHTML = '<span>X</span><i style="display:inline-block;width:0;height:0"></i>';
  }
  // (Beside the editor's content, not in its paragraph: the editor reads a change inside its content as an edit made in
  // the page, and drew the paragraph again from it. In a table of merged cells that remade the table, and with Track
  // Changes on, an untouched document saved its tables twice over, as tracked deletions and insertions. The probe sets
  // its own font and line height, so it measures the same there.)
  const content = where.closest('.ProseMirror, [contenteditable]');
  (content?.parentElement || document.body).append(lineProbe);
  const span = lineProbe.firstChild;
  span.style.font = font;
  span.style.lineHeight = `${lh}px`;
  const r = span.getBoundingClientRect();
  const base = lineProbe.lastChild.getBoundingClientRect().top;
  const half = (lh - r.height) / 2;
  const v = [base - r.top + half, r.bottom - base + half, base - r.top, r.bottom - base];
  lineProbe.remove();
  boxes.set(k, v);
  return v;
}
const famOf = knownFamily;
const fontOfCs = (cs) => `${cs.fontStyle} ${cs.fontWeight} ${cs.fontSize} ${cs.fontFamily}`;
/** The line height (px) for a text span in another font than its paragraph's, or 0 to leave it. */
function mixedLine(host, cs) {
  const p = host.closest('p');
  if (!p) return 0;
  const pcs = getComputedStyle(p);
  if (pcs.fontFamily === cs.fontFamily || parseFloat(pcs.getPropertyValue('--odx-runmult')) === 0) return 0;
  const fr = famOf(cs), fp = famOf(pcs);
  if (!fr || !fp || fr === fp) return 0;
  // The run's own line height, as the paragraph gives it (not one set here before).
  const v = getComputedStyle(host.parentElement).getPropertyValue('--odx-lhv').trim();
  const lhOf = (size) => (v.endsWith('px') ? parseFloat(v) : (Number(v) || 0) * size);
  const sr = parseFloat(cs.fontSize), sp = parseFloat(pcs.fontSize);
  const lr = lhOf(sr), lp = lhOf(sp);
  if (!lr || !lp) return 0;
  const [ap, bp] = spanBox(fontOfCs(pcs), lp, p);
  const [ar, br, Ab, Db] = spanBox(fontOfCs(cs), lr, p);
  const grow = (k) => Math.max(0, k(fr) * sr - k(fp) * sp);
  // (By Word's own ascent and descent, Calibri's Windows ones: 0.9521 and 0.2686em, not hhea's 0.9707 and 0.25. Word's
  // prints of 20 generated documents, a Calibri line holding a run in another font: Garamond's (0.2632em deep) and
  // Consolas's (0.251em) leave the line Calibri's own, Courier New's (0.3003em) makes it 0.47px taller at 11pt, Verdana's
  // (1.0054em high) 0.79px. Measured from hhea's 0.25em, Garamond and Consolas runs made 11pt lines 0.2 to 0.4px taller.)
  const up = grow((f) => wordAscent(f)), down = grow((f) => lineFactor(f) - wordAscent(f));
  if (ar <= ap + up + 0.05 && br <= bp + down + 0.05) return 0;
  const lh = Math.min(2 * (ap + up) - (Ab - Db), 2 * (bp + down) + (Ab - Db));
  return lh > 0 && lh < lr - 0.05 ? Math.round(lh * 100) / 100 : 0;
}

let last = '';
// Corrections by paragraph and run (parent node -> run node -> letter spacing, 0 for none), until fonts load.
let memo = new WeakMap();
let memoEpoch = -1;
let loads = 0;
// (The font measures go too: one taken in the fallback while a web font was on its way stayed for good otherwise.)
if (typeof document !== 'undefined' && document.fonts) document.fonts.addEventListener('loadingdone', () => { loads++; hinted.clear(); boxes.clear(); });
const fontEpoch = () => loads;

/**
 * The letter spacing, px a character, that sets `text` in the font `cs` gives at Word's widths; 0 for none; null when
 * the widths couldn't be measured now (no correction, and none kept: measured again at the next pass).
 */
function spacingFor(cs, text) {
  // A character scale (w:w): the run's text as wide as Word makes it, its width times the scale (scaleCss's
  // average-advance estimate made exact for this text: 150% Calibri lines came out a word short or long).
  const scale = parseFloat(cs.getPropertyValue('--odx-w')) || 1;
  // Bold over a cloud SemiBold or Demi family (fakeBold): measured, and so set, at the Regular's widths.
  const fake = fakeBold(cs);
  const m = fake ? { fontStyle: cs.fontStyle, fontWeight: '400', fontFamily: cs.fontFamily, fontSize: cs.fontSize } : cs;
  const hinted = isHinted(m);
  // Small caps as Word sets them: lowercase letters as capitals at 80% of the size (to half a point: 9pt in 11pt
  // text, Word's PDF), the rest as they are; the browser's own small capitals are another width.
  const smallCaps = cs.fontVariantCaps === 'small-caps';
  if (!(hinted || scale !== 1 || smallCaps || fake)) return 0;
  const px = parseFloat(cs.fontSize);
  const actual = width(cs, px, text, smallCaps ? 'small-caps' : 'normal');
  let design = hinted ? designWidth(m, text, px) : fake ? width(m, px, text) : actual;
  if (!(actual > 0 && design > 0)) return null;
  if (hinted && !fake && !smallCaps && Math.abs(design / actual - 1) > MAX_OFF) return null;
  if (smallCaps) {
    const sc = (Math.round(px * 0.75 * 0.8 * 2) / 2) / 0.75;
    design = text.match(/\p{Ll}+|\P{Ll}+/gu).reduce((t, part) => t + (/\p{Ll}/u.test(part) ? width(m, sc, part.toUpperCase()) : width(m, px, part)), 0);
    if (!(design > 0)) return null;
  }
  return Math.round(((design * scale - actual) / text.length) * 1e4) / 1e4;
}

// Header and footer text's corrections, by font and text, until fonts load (drawn again for every page).
const storyMemo = new Map();
let storyEpoch = -1;
/**
 * Header and footer text (drawn by hfstory.js, outside the editor's document) at Word's widths, as applyWidths sets the
 * body's: each text span in `root`, once it is on the page. Where the browser sets a font's advances on whole pixels, as
 * Chromium on Linux does for Carlito, that is every span in it: 28 spaces of 11pt Carlito in a header came out 84px for
 * Word's 93 there, and Windows had them right.
 */
export function fixStoryWidths(root) {
  if (storyEpoch !== fontEpoch()) { storyMemo.clear(); storyEpoch = fontEpoch(); }
  for (const s of root.querySelectorAll('span.odx-t')) {
    const text = s.textContent;
    if (!text.length || !s.isConnected || s.closest('.odx-fit')) continue;
    const cs = getComputedStyle(s);
    if (text.length < 2 && !(parseFloat(cs.getPropertyValue('--odx-w')) > 0)) continue; // (a single letter only when scaled: applyWidths)
    if (!parseFloat(cs.fontSize)) continue;
    const k = `${cs.fontStyle}|${cs.fontWeight}|${cs.fontFamily}|${cs.fontSize}|${cs.fontVariantCaps}|${cs.getPropertyValue('--odx-w')}|${text}`;
    let ls = storyMemo.get(k);
    if (ls === undefined) {
      if (storyMemo.size > 4000) storyMemo.clear();
      const got = spacingFor(cs, text);
      if (got !== null) storyMemo.set(k, got); // (unmeasurable now: no correction, measured again next time)
      ls = got ?? 0;
    }
    const v = ls ? `calc(var(--odx-csp, 0px) + ${ls}px)` : '';
    if (s.style.letterSpacing !== v && (ls || s.dataset.odxWfix)) { s.style.letterSpacing = v; if (ls) s.dataset.odxWfix = '1'; else delete s.dataset.odxWfix; }
  }
}

/** Recomputes the corrections; true when they changed. */
export function applyWidths(view) {
  const decos = [];
  if (memoEpoch !== fontEpoch()) { memo = new WeakMap(); memoEpoch = fontEpoch(); }
  view.state.doc.descendants((node, pos, parent) => {
    // (A single letter too where it's scaled, w:w: left at scaleCss's estimate, a sample's form text in runs of a letter
    // or two at 110% came out 0.5-0.8% wider than Word's and wrapped a word early in narrow cells.)
    if (!node.isText || (node.text.length < 2 && !node.marks.some((m) => JSON.stringify(m.attrs).includes('<w:w ')))) return !node.isText;
    if (fitOf(node)) return false; // (fitted text has its own width: fittext.js)
    // An unchanged run in an unchanged paragraph keeps its correction (ProseMirror keeps both nodes): no style lookups.
    const known = memo.get(parent)?.get(node);
    if (known !== undefined) {
      if (known) decos.push(Decoration.inline(pos, pos + node.nodeSize, { class: 'odx-wfix', style: known }, { key: `w:${known}` }));
      return false;
    }
    if (!memo.has(parent)) memo.set(parent, new WeakMap());
    const remember = (v) => memo.get(parent).set(node, v);
    // (A single letter's end is its node's end, where domAtPos gives the paragraph: from inside it instead, side -1.)
    const at = view.domAtPos(pos + 1, node.text.length < 2 ? -1 : 0);
    let host = at.node.nodeType === 3 ? at.node.parentElement : at.node;
    if (host && host.classList.contains('odx-wfix')) host = host.parentElement;
    if (!host) return false;
    const cs = getComputedStyle(host);
    const style = [];
    const ls = spacingFor(cs, node.text);
    if (ls) style.push(`letter-spacing:calc(var(--odx-csp, 0px) + ${ls}px)`);
    const lh = mixedLine(host, cs);
    if (lh) style.push(`--odx-lhv:${lh}px`);
    const css = style.join(';');
    if (ls !== null) remember(css); // (unmeasurable now: measured again at the next pass)
    if (css) decos.push(Decoration.inline(pos, pos + node.nodeSize, { class: 'odx-wfix', style: css }, { key: `w:${pos}:${node.nodeSize}:${css}` }));
    return false;
  });
  const sig = decos.map((d) => `${d.from}:${d.to}:${d.spec.key}`).join(','); // (positions here, not in the keys: pages.js applyPushes)
  if (sig === last) return false;
  last = sig;
  view.dispatch(view.state.tr.setMeta(key, decos).setMeta('addToHistory', false));
  return true;
}
