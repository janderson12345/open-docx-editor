// styles.xml, theme fonts and numbering.xml: read once per document, turned
// into a CSS stylesheet for the editor and a list-label resolver.
import { kids, kid, attr, onOff, NS, REL_TYPES, missingDecls } from './xml.js';
import { readRPr, readPPr, rPrToCss, pPrToCss, fontStack, fontCss, lineFactor, sizeCss, themeFace, mergeTabs, readBorders, shdFill, borderCss, compoundSide, cellLines, brokenLine } from './props.js';
import { twipsToPx } from './units.js';
import { shadowRoom } from './texteffects.js';

export function readTheme(pkg) {
  const path = pkg.partByType(REL_TYPES.theme);
  const doc = path && pkg.xml(path);
  const theme = { major: 'Calibri Light', minor: 'Calibri' };
  if (!doc) return theme;
  for (const kind of ['major', 'minor']) {
    const f = doc.getElementsByTagNameNS(NS.a, kind + 'Font')[0];
    const latin = f && kid(f, 'latin', NS.a);
    if (latin) theme[kind] = latin.getAttribute('typeface');
    const cs = f && kid(f, 'cs', NS.a);
    if (cs && cs.getAttribute('typeface')) theme[kind + 'Cs'] = cs.getAttribute('typeface');
  }
  theme.colors = {};
  const scheme = doc.getElementsByTagNameNS(NS.a, 'clrScheme')[0];
  for (const c of scheme ? kids(scheme, null, NS.a) : []) {
    const v = kids(c, null, NS.a)[0];
    const hex = v && (v.getAttribute('val') && v.localName === 'srgbClr' ? v.getAttribute('val') : v.getAttribute('lastClr'));
    // (Six hex digits only: a theme colour goes into styles and into XML as written, where a crafted theme's could
    // have added CSS of its own or broken the markup.)
    if (hex && /^[0-9A-Fa-f]{6}$/.test(hex)) theme.colors[c.localName] = hex;
  }
  return theme;
}

export function readStyles(pkg) {
  const path = pkg.partByType(REL_TYPES.styles);
  const doc = path && pkg.xml(path);
  const styles = new Map();
  const defaults = { rPr: {}, pPr: {} };
  // With no styles part at all, Word's own defaults: Aptos 12pt, 8pt after, 1.15 lines (Word's PDF of such a file).
  if (!doc) return { styles, defaults: { rPr: { font: 'Aptos', size: 24 }, pPr: { after: 160, line: 276, lineRule: 'auto' } }, defaultParagraph: null, defaultTable: null };
  const dd = kid(doc.documentElement, 'docDefaults');
  if (dd) {
    defaults.rPr = readRPr(kid(kid(dd, 'rPrDefault'), 'rPr'));
    defaults.pPr = readPPr(kid(kid(dd, 'pPrDefault'), 'pPr'));
  }
  let defaultParagraph = null;
  let defaultTable = null; // the table style a table that names none gets (Normal Table: its cell margins)
  for (const s of kids(doc.documentElement, 'style')) {
    const id = attr(s, 'styleId');
    const st = {
      id,
      type: attr(s, 'type'),
      name: attr(kid(s, 'name'), 'val') || id,
      basedOn: attr(kid(s, 'basedOn'), 'val'),
      next: attr(kid(s, 'next'), 'val'),
      isDefault: attr(s, 'default') === '1' || attr(s, 'default') === 'true',
      hidden: !!kid(s, 'semiHidden') || !!kid(s, 'hidden'),
      unhide: !!kid(s, 'unhideWhenUsed'), // hidden until used (Heading 2 to 9 in Word's template)
      uiPriority: Number(attr(kid(s, 'uiPriority'), 'val') ?? 99),
      qFormat: !!kid(s, 'qFormat'),
      rPr: readRPr(kid(s, 'rPr')),
      pPr: readPPr(kid(s, 'pPr')),
    };
    if (st.type === 'table') st.table = readTableStyle(s);
    styles.set(id, st);
    if (st.type === 'paragraph' && st.isDefault) defaultParagraph = id;
    if (st.type === 'table' && st.isDefault) defaultTable = id;
  }
  // "Automatically update document styles" (w:linkStyles) with no template named: Word takes the Normal style from its
  // own Normal template when it opens the file, as it installs it: theme body font, 12pt, 8pt after, 1.16 lines (its
  // file's docDefaults, which come with the style). The document's defaults and its other styles stay. Word's prints of
  // generated documents (linkstyles-word): a Normal of Calibri 11pt set at 12pt, 8pt after, 278/240 lines, a style of
  // its own beside it unchanged, and nothing changed when the template named can't be found. (A sample's tables of
  // Normal cells in Times New Roman were 1pt a row taller in Word's print, its pages a line or two fuller.)
  if (defaultParagraph && linksNormalTemplate(pkg)) {
    const st = styles.get(defaultParagraph);
    st.rPr = { themeFont: 'minorHAnsi', themeFontCs: 'minorBidi', size: 24, sizeCs: 24, kern: 2 };
    st.pPr = { after: 160, line: 278, lineRule: 'auto' };
    st.basedOn = null;
  }
  return { styles, defaults, defaultParagraph, defaultTable };
}

/** Whether settings.xml turns on w:linkStyles and names no template (w:attachedTemplate): Normal.dotm's styles. */
function linksNormalTemplate(pkg) {
  const path = pkg.partByType(REL_TYPES.settings);
  const doc = path && pkg.xml(path);
  const root = doc?.documentElement;
  if (!root || kid(root, 'attachedTemplate')) return false;
  const v = onOff(kid(root, 'linkStyles'));
  return v === true;
}

/** Merge a style with everything it is based on. */
export function resolveStyle(styles, id, seen = new Set()) {
  const st = styles.get(id);
  if (!st || seen.has(id)) return { rPr: {}, pPr: {} };
  seen.add(id);
  const base = st.basedOn ? resolveStyle(styles, st.basedOn, seen) : { rPr: {}, pPr: {} };
  const pPr = { ...base.pPr, ...st.pPr };
  // A style that switches the list off itself (w:numId 0) starts its left and first-line indents again from 0, what
  // it inherits dropped, its own kept, the right indent inherited (Word's print of style-numid0.docx: a "Table TEXT"
  // style on a bullet style of left 360 at the margin, also over a base with no list; mkstylenum0.mjs).
  if (st.pPr.numId === '0') for (const k of ['indLeft', 'indFirst']) if (st.pPr[k] == null && base.pPr[k] != null) pPr[k] = 0;
  if (base.pPr.tabs || st.pPr.tabs) pPr.tabs = mergeTabs(base.pPr.tabs, st.pPr.tabs);
  return { rPr: { ...base.rPr, ...st.rPr }, pPr };
}

// Bold and italic are toggle properties. A run's own setting is what it says; with none, the table style (its whole
// table's and its regions' as one), the paragraph style and the character style each give theirs (each the nearest in
// its own chain of based-on styles: no toggling within one), and two that are on cancel: a bold first row in a bold
// paragraph style is regular, with a bold character style too bold again; a bold character style in a bold paragraph
// style is regular, outside a table too. A style set to off adds nothing (a character style with bold off on a table
// style's bold first row: bold). Word's prints of toggle-b.docx and toggle-i.docx (18 run setups, outside a table, on
// and under a table style's bold or italic first row, whole table, and first row over a base table style's).
// In CSS, a cell whose table style turns it on gives --odx-tbn/--odx-tbw (bold: what a toggling style below it draws,
// and the cell's own), a paragraph --odx-pbn (what a toggling character style draws); --odx-tin, --odx-tiw, --odx-pin
// for italic.
const TOGGLES = [['bold', 'b', 'font-weight', 'bold'], ['italic', 'i', 'font-style', 'italic']];
const TOGGLE_P = TOGGLES.map(([, x, , on]) => `--odx-p${x}n:var(--odx-t${x}n, ${on})`).join(';');
const TOGGLE_RESET = TOGGLES.map(([, x]) => `--odx-t${x}n:initial;--odx-t${x}w:initial`).join(';');
function toggleCss(rPr, level) {
  const css = [];
  for (const [k, x, prop, on] of TOGGLES) {
    const v = rPr[k];
    if (v == null) continue;
    if (level === 'table') css.push(v ? `${prop}:${on};--odx-t${x}n:normal;--odx-t${x}w:${on}` : `${prop}:normal;--odx-t${x}n:initial;--odx-t${x}w:initial`);
    else if (level === 'paragraph') css.push(v ? `${prop}:var(--odx-t${x}n, ${on});--odx-p${x}n:var(--odx-t${x}w, normal)` : `${prop}:var(--odx-t${x}w, normal)`);
    else if (v) css.push(`${prop}:var(--odx-p${x}n, ${on})`);
  }
  return css.join(';');
}

/** CSS for the page: document defaults plus one rule per paragraph/character style. */
export function stylesToCss(scope, info, theme) {
  const { styles, defaults, defaultParagraph } = info;
  const rules = [];
  // With no font in the document defaults Word sets text in Times New Roman, not the theme's (rich: an empty
  // w:rPrDefault, a Calibri theme, Word's PDF in Times); the theme's fonts only where something names them.
  const baseFont = defaults.rPr.font || (defaults.rPr.themeFont ? themeFace(theme, defaults.rPr.themeFont) : 'Times New Roman');
  // With no w:sz in the document defaults Word uses 10pt.
  rules.push(
    // The theme's fonts, for runs that name them (w:asciiTheme): as variables, with their line heights.
    `${scope}{--odx-font-minor:${fontStack(theme.minor || 'Calibri')};--odx-lh-minor:${lineFactor(theme.minor || 'Calibri')};--odx-font-major:${fontStack(theme.major || theme.minor || 'Calibri')};--odx-lh-major:${lineFactor(theme.major || theme.minor || 'Calibri')};--odx-font-majorbidi:${fontStack(themeFace(theme, 'majorBidi'))};--odx-lh-majorbidi:${lineFactor(themeFace(theme, 'majorBidi'))};--odx-font-minorbidi:${fontStack(themeFace(theme, 'minorBidi'))};--odx-lh-minorbidi:${lineFactor(themeFace(theme, 'minorBidi'))}}`,
    `${scope}{${fontCss(baseFont || 'Calibri')};${sizeCss((defaults.rPr.size || 20) / 2)};${rPrToCss({ ...defaults.rPr, font: null, themeFont: null, size: null }, theme)}}`,
  );
  // A document-wide w:kern reaches the text: the editor turns kerning off on the text, notes and header tables (Word
  // kerns only when asked), which had kept this one from them. Word kerns it all (longfn-word2: its 10pt Calibri notes
  // as wide as kerned Calibri, unkerned they took a word less on some lines and their notes broke differently).
  const dk = defaults.rPr.kern;
  if (dk != null) rules.push(`${scope} :is(.odx-content, .odx-notes, .odx-noteedit, .odx-hf td, .odx-repeat){font-kerning:${dk && (defaults.rPr.size == null || defaults.rPr.size >= dk) ? 'normal' : 'none'}}`);
  rules.push(`${scope} p{margin:0;margin-inline-start:calc(0pt - var(--odx-bdl, 0pt));margin-inline-end:calc(0pt - var(--odx-bdr, 0pt));direction:ltr;${TOGGLE_P};${pPrToCss(defaults.pPr)}}`); // (left-to-right unless it says otherwise, also in a right-to-left table)
  // (A cell of no table style's bold or italic, a nested table's, toggles nothing of the table it sits in.)
  rules.push(`${scope} td{${TOGGLE_RESET}}`);
  for (const st of styles.values()) {
    if (st.type !== 'paragraph' && st.type !== 'character') continue;
    const r = resolveStyle(styles, st.id);
    const sel = st.type === 'paragraph'
      ? `${scope} p[data-style="${cssEsc(st.id)}"]` + (st.id === defaultParagraph ? `,${scope} p:not([data-style])` : '')
      : `${scope} span[data-cstyle="${cssEsc(st.id)}"]`;
    // Bold and italic are toggles in Word: toggleCss.
    const css = [st.type === 'paragraph' ? pPrToCss(r.pPr) : '', rPrToCss({ ...r.rPr, bold: null, italic: null }, theme), toggleCss(r.rPr, st.type)].filter(Boolean).join(';');
    if (css) rules.push(`${sel}{${css}}`);
    // A shadow on the style's text (w14:shadow): its lines that much taller, as in Word (texteffects.js shadowRoom); an
    // empty paragraph's line too, and one of nothing but spaces (its mark's line, pararules.js). (A run's own shadow:
    // schema.js rextraCss.)
    const sh = r.rPr.shadow14;
    const room = sh && !sh.flat ? shadowRoom(sh.blur, sh.dist, sh.dir) : null;
    if (room) {
      const pad = `padding-top:${room[0] || 0};padding-bottom:${room[1] || 0}`;
      rules.push(`:is(${sel}) span.odx-t:not(.odx-is, .odx-blank)::before{content:'\\200b';display:inline-block;width:0;line-height:var(--odx-lhv);${pad}}`);
      if (st.type === 'paragraph') rules.push(`:is(${sel}):not(:has(span.odx-t:not(.odx-blank))){${pad}}`);
    }
  }
  // (A style the document uses without defining it, a built-in Heading 1 or Title too, is Normal in Word: drawn so.)
  return rules.join('\n');
}

const IND_KEYS = ['indLeft', 'indRight', 'indFirst'];
// (A string in CSS quotes: backslash and quote escaped, and line breaks as hex escapes, a raw one ending the string and
// letting what follows into the selector.)
const cssEsc = (s) => String(s).replace(/["\\]/g, '\\$&').replace(/[\n\r\f]/g, (c) => `\\${c.charCodeAt(0).toString(16)} `);

/** Paragraph styles worth offering in a style picker, Word-gallery order. */
export function styleMenu(info, used = null) {
  // A style hidden until used (w:semiHidden with w:unhideWhenUsed) shows once the document uses it, as in Word's
  // gallery, and a heading level once the level above it is used (Heading 2 after Heading 1).
  const level = (s) => Number((/^heading (\d)$/i.exec(s.name) || [])[1]) || 0;
  const usedLevels = new Set([...info.styles.values()].filter((s) => used?.has(s.id)).map(level));
  const inUse = (s) => !used || used.has(s.id) || (level(s) > 1 && usedLevels.has(level(s) - 1));
  return [...info.styles.values()]
    .filter((s) => s.type === 'paragraph' && (!s.hidden || s.qFormat) && !(s.hidden && s.unhide && !inUse(s)))
    .sort((a, b) => a.uiPriority - b.uiPriority || a.name.localeCompare(b.name))
    .map((s) => ({ id: s.id, name: s.name.replace(/^heading (\d)$/, 'Heading $1').replace(/^title$/, 'Title') }));
}

// --- Numbering ------------------------------------------------------------

const BULLET_MAP = { '\uF0B7': '•', '\uF0A7': '▪', '\uF0D8': '➢', '\uF0FC': '✓', '\uF076': '❖', '\uF06E': '■' };

export function readNumbering(pkg) {
  const path = pkg.partByType(REL_TYPES.numbering);
  const doc = path && pkg.xml(path);
  const abstract = new Map();
  const nums = new Map();
  if (!doc) return { abstract, nums };
  const readLvl = (l) => ({
    start: Number(attr(kid(l, 'start'), 'val') ?? 1),
    fmt: attr(kid(l, 'numFmt'), 'val') || 'decimal',
    text: attr(kid(l, 'lvlText'), 'val') ?? '',
    pPr: readPPr(kid(l, 'pPr')),
    font: attr(kid(kid(l, 'rPr'), 'rFonts'), 'ascii') || null,
    size: Number(attr(kid(kid(l, 'rPr'), 'sz'), 'val')) || null, // half-points
    // (How far the label is raised, w:position, in half-points, lowered when negative; within a quarter of an inch.)
    position: Math.max(-36, Math.min(36, Number(attr(kid(kid(l, 'rPr'), 'position'), 'val')) || 0)),
    // (The label's own letter-spacing, w:spacing, in twips: within a quarter of an inch either way.)
    spacing: Math.max(-360, Math.min(360, Number(attr(kid(kid(l, 'rPr'), 'spacing'), 'val')) || 0)),
    // The label's own bold, italic, colour and underline (null where the level doesn't set them).
    bold: onOff(kid(kid(l, 'rPr'), 'b')),
    italic: onOff(kid(kid(l, 'rPr'), 'i')),
    color: attr(kid(kid(l, 'rPr'), 'color'), 'val') || null,
    underline: attr(kid(kid(l, 'rPr'), 'u'), 'val') || null,
    jc: attr(kid(l, 'lvlJc'), 'val') || 'left', // the label's alignment at its position
    suff: attr(kid(l, 'suff'), 'val') || 'tab', // what follows the label: a tab, a space or nothing
    legal: onOff(kid(l, 'isLgl')) || false, // legal numbering: every level's number in Arabic numerals ("1.1.1", not "I.1.a")
    picBullet: attr(kid(l, 'lvlPicBulletId'), 'val') ?? null, // a picture bullet (w:numPicBullet)
    hidden: onOff(kid(kid(l, 'rPr'), 'vanish')) || false, // the number is hidden text: not shown

  });
  for (const an of kids(doc.documentElement, 'abstractNum')) {
    const levels = [];
    for (const l of kids(an, 'lvl')) levels[Number(attr(l, 'ilvl'))] = readLvl(l);
    abstract.set(attr(an, 'abstractNumId'), levels);
  }
  for (const n of kids(doc.documentElement, 'num')) {
    const overrides = {};
    const own = []; // levels the num defines itself (w:lvlOverride/w:lvl), in place of its abstract numbering's
    for (const o of kids(n, 'lvlOverride')) {
      const so = kid(o, 'startOverride');
      if (so) overrides[Number(attr(o, 'ilvl'))] = Number(attr(so, 'val'));
      const lv = kid(o, 'lvl');
      if (lv) own[Number(attr(o, 'ilvl'))] = readLvl(lv);
    }
    const abstractId = attr(kid(n, 'abstractNumId'), 'val');
    // (sample S071's bullets: its abstract level is a "*", the num's override a Symbol bullet, as Word shows.)
    const base = abstract.get(abstractId);
    const levels = own.length && base ? base.map((l, i) => own[i] || l) : undefined;
    if (levels) own.forEach((l, i) => { if (l && !levels[i]) levels[i] = l; });
    nums.set(attr(n, 'numId'), { abstractId, overrides, levels });
  }
  return { abstract, nums };
}

export function listLevel(numbering, numId, ilvl) {
  const n = numbering.nums.get(String(numId));
  const levels = n && (n.levels || numbering.abstract.get(n.abstractId));
  return levels ? levels[ilvl] || null : null;
}

export function formatNumber(n, fmt) {
  switch (fmt) {
    case 'lowerLetter': return letters(n).toLowerCase();
    case 'upperLetter': return letters(n);
    case 'lowerRoman': return roman(n).toLowerCase();
    case 'upperRoman': return roman(n);
    case 'decimalZero': return n < 10 ? '0' + n : String(n);
    case 'chineseCounting': case 'chineseCountingThousand': case 'ideographDigital': return chinese(n, fmt === 'ideographDigital');
    case 'hebrew1': return hebrewNumber(n);
    case 'hebrew2': return n > 0 ? HEBREW[(n - 1) % 22].repeat(Math.floor((n - 1) / 22) + 1) : '';
    case 'ordinal': return ordinal(n);
    case 'cardinalText': return capital(words(n));
    case 'ordinalText': return capital(ordinalWords(n));
    case 'decimalEnclosedCircle': case 'decimalEnclosedCircleChinese': return n >= 1 && n <= 20 ? String.fromCharCode(0x2460 + n - 1) : String(n);
    case 'decimalEnclosedParen': return n >= 1 && n <= 20 ? String.fromCharCode(0x2474 + n - 1) : String(n);
    case 'decimalEnclosedFullstop': return n >= 1 && n <= 20 ? String.fromCharCode(0x2488 + n - 1) : String(n);
    case 'decimalFullWidth': case 'decimalFullWidth2': return String(n).replace(/\d/g, (d) => String.fromCharCode(0xFF10 + Number(d)));
    case 'arabicAlpha': return cycle(n, ARABIC_ALPHA);
    case 'arabicAbjad': return cycle(n, ARABIC_ABJAD);
    case 'russianLower': return cycle(n, RUSSIAN);
    case 'russianUpper': return cycle(n, RUSSIAN).toUpperCase();
    // (Ten stems and twelve branches, then digits, as Word numbers past them.)
    case 'ideographTraditional': return n >= 1 && n <= 10 ? '甲乙丙丁戊己庚辛壬癸'[n - 1] : String(n);
    case 'ideographZodiac': return n >= 1 && n <= 12 ? '子丑寅卯辰巳午未申酉戍亥'[n - 1] : String(n);
    case 'none': return '';
    default: return String(n);
  }
}
// An alphabet's letters in turn, then each doubled, tripled... as Word's lettered lists go on.
const cycle = (n, abc) => (n > 0 ? abc[(n - 1) % abc.length].repeat(Math.floor((n - 1) / abc.length) + 1) : String(n));
const ARABIC_ALPHA = [...'أبتثجحخدذرزسشصضطظعغفقكلمنهوي'];
const ARABIC_ABJAD = [...'أبجدهوزحطيكلمنسعفصقرشتثخذضظغ'];
const RUSSIAN = [...'абвгдежзиклмнопрстуфхцчшщыэюя'];
// English ordinals and numbers in words (Word's ordinal, cardinalText and ordinalText).
const ordinal = (n) => `${n}${n % 100 >= 11 && n % 100 <= 13 ? 'th' : ['th', 'st', 'nd', 'rd'][n % 10] || 'th'}`;
const capital = (s) => s.charAt(0).toUpperCase() + s.slice(1);
const ONES = ['zero', 'one', 'two', 'three', 'four', 'five', 'six', 'seven', 'eight', 'nine', 'ten', 'eleven', 'twelve', 'thirteen', 'fourteen', 'fifteen', 'sixteen', 'seventeen', 'eighteen', 'nineteen'];
const TENS = ['', '', 'twenty', 'thirty', 'forty', 'fifty', 'sixty', 'seventy', 'eighty', 'ninety'];
function words(n) {
  if (n < 0 || n > 999999) return String(n);
  if (n < 20) return ONES[n];
  if (n < 100) return TENS[Math.floor(n / 10)] + (n % 10 ? `-${ONES[n % 10]}` : '');
  if (n < 1000) return `${ONES[Math.floor(n / 100)]} hundred${n % 100 ? ` ${words(n % 100)}` : ''}`;
  return `${words(Math.floor(n / 1000))} thousand${n % 1000 ? ` ${words(n % 1000)}` : ''}`;
}
const ORD = { one: 'first', two: 'second', three: 'third', five: 'fifth', eight: 'eighth', nine: 'ninth', twelve: 'twelfth' };
function ordinalWords(n) {
  const w = words(n);
  return w.replace(/(\w+)$/, (last) => ORD[last] || (last.endsWith('y') ? `${last.slice(0, -1)}ieth` : `${last}th`));
}
// Chinese numerals (一、二、三... 十, 十一, 二十, 一百零一), Word's chineseCounting and chineseCountingThousand; digit by
// digit (一〇一) for ideographDigital.
const CN = '〇一二三四五六七八九';
function chinese(n, digital) {
  if (digital) return String(n).split('').map((d) => CN[d]).join('');
  if (n <= 0 || n > 9999) return String(n);
  const units = ['', '十', '百', '千'];
  const ds = String(n).split('').map(Number);
  let s = '', zero = false;
  ds.forEach((d, i) => {
    const u = units[ds.length - 1 - i];
    if (!d) { zero = s !== ''; return; }
    if (zero) { s += '零'; zero = false; }
    s += (d === 1 && u === '十' && s === '' ? '' : CN[d]) + u;
  });
  return s;
}
// Hebrew letters as numbers (hebrew1: א=1... י=10... ק=100), 15 and 16 written טו and טז as Word does; hebrew2 is the
// alphabet in order.
const HEBREW = 'אבגדהוזחטיכלמנסעפצקרשת';
function hebrewNumber(n) {
  if (n <= 0) return String(n);
  const vals = [[400, 'ת'], [300, 'ש'], [200, 'ר'], [100, 'ק'], [90, 'צ'], [80, 'פ'], [70, 'ע'], [60, 'ס'], [50, 'נ'], [40, 'מ'], [30, 'ל'], [20, 'כ'], [10, 'י'], [9, 'ט'], [8, 'ח'], [7, 'ז'], [6, 'ו'], [5, 'ה'], [4, 'ד'], [3, 'ג'], [2, 'ב'], [1, 'א']];
  let s = '';
  let r = n;
  while (r >= 400) { s += 'ת'; r -= 400; }
  if (r % 100 === 15) { r -= 15; s += hebrewNumber(r).replace(/^\d+$/, '') + 'טו'; return s; }
  if (r % 100 === 16) { r -= 16; s += hebrewNumber(r).replace(/^\d+$/, '') + 'טז'; return s; }
  for (const [v, ch] of vals) while (r >= v) { s += ch; r -= v; }
  return s;
}
// A, B... Z, then AA, BB... ZZ, AAA: Word's letters for list items and page numbers alike.
const letters = (n) => (n > 0 ? String.fromCharCode(65 + ((n - 1) % 26)).repeat(Math.floor((n - 1) / 26) + 1) : '');
const roman = (n) => {
  const t = [[1000, 'M'], [900, 'CM'], [500, 'D'], [400, 'CD'], [100, 'C'], [90, 'XC'], [50, 'L'], [40, 'XL'], [10, 'X'], [9, 'IX'], [5, 'V'], [4, 'IV'], [1, 'I']];
  let s = '';
  for (const [v, r] of t) while (n >= v) { s += r; n -= v; }
  return s;
};

/**
 * Walk paragraphs in order and compute each list label ("1.", "a)", "•").
 * Returns a function: (numId, ilvl) -> label, to be called in document order.
 */
export function listCounter(numbering) {
  const counters = new Map(); // abstractId -> number[]
  const started = new Set(); // lists (numId) that have had their first paragraph
  return (numId, ilvl) => {
    const n = numbering.nums.get(String(numId));
    if (!n) return null;
    const levels = n.levels || numbering.abstract.get(n.abstractId);
    const lvl = levels && levels[ilvl];
    if (!lvl) return null;
    if (lvl.fmt === 'bullet') return BULLET_MAP[lvl.text] || lvl.text || '•';
    let c = counters.get(n.abstractId);
    if (!c) counters.set(n.abstractId, (c = []));
    const startOf = (i) => n.overrides[i] ?? levels[i]?.start ?? 1;
    // (A list that starts over, w:startOverride on its level, does at its first paragraph, though another list of the
    // same definition has counted before it; the count then goes on from there in both. Word's prints of generated
    // documents: A B, the second list set to start at 5: E F, the first again: G H.)
    // (At the list's first paragraph only, whatever its level: a sample's headings, one list set to start every level
    // at 1 and first used for a level-1 heading, go on 2.7, 2.8 where that list's first level-2 heading follows
    // another list's 2.7.)
    const over = n.overrides[ilvl] != null && !started.has(String(numId));
    started.add(String(numId));
    c[ilvl] = c[ilvl] == null || over ? startOf(ilvl) : c[ilvl] + 1;
    c.length = ilvl + 1; // deeper levels restart
    // (A paragraph of a deeper level before any of an upper one uses that upper level's first number: the upper level's
    // own first paragraph, when it comes, has the second. Word's prints of 14 generated lists, upper roman over decimal
    // over letters: 1.1 then the first top-level paragraph is II, I.1.a then I.2 then II, the same whether the deeper
    // levels' text names the upper number or not.)
    for (let i = 0; i < ilvl; i++) if (c[i] == null) c[i] = startOf(i);
    return lvl.text.replace(/%(\d)/g, (_, d) => {
      const i = Number(d) - 1;
      const v = c[i] ?? startOf(i);
      const fmt = levels[i]?.fmt || 'decimal';
      // (Legal numbering makes each level Arabic; one with leading zeros keeps them: SECTION 1.07.)
      return formatNumber(v, lvl.legal && fmt !== 'none' && fmt !== 'decimalZero' ? 'decimal' : fmt);
    });
  };
}

// --- Table styles -----------------------------------------------------------

function readTableStyle(s) {
  const part = (el) => ({
    borders: readBorders(kid(kid(el, 'tblPr'), 'tblBorders')),
    cellBorders: readBorders(kid(kid(el, 'tcPr'), 'tcBorders')),
    shading: shdFill(kid(kid(el, 'tcPr'), 'shd')),
    cellMar: readCellMar(kid(kid(el, 'tblPr'), 'tblCellMar')),
    rPr: readRPr(kid(el, 'rPr')),
    pPr: readPPr(kid(el, 'pPr')),
  });
  const t = part(s);
  // Where it places its tables: its alignment (w:jc in its tblPr, and in its trPr, which Word takes first) and indent.
  const tp = kid(s, 'tblPr'), ind = kid(tp, 'tblInd');
  t.place = {};
  if (attr(kid(tp, 'jc'), 'val')) t.place.jc = attr(kid(tp, 'jc'), 'val');
  if (attr(kid(kid(s, 'trPr'), 'jc'), 'val')) t.place.rowJc = attr(kid(kid(s, 'trPr'), 'jc'), 'val');
  // (Its rows header rows, w:tblHeader in its trPr: a row of such a table that says nothing of its own is one.)
  const th = kid(kid(s, 'trPr'), 'tblHeader');
  if (th) t.place.header = !/^(0|false|off)$/.test(attr(th, 'val') || '');
  if (ind && attr(ind, 'type') !== 'pct' && Number.isFinite(Number(attr(ind, 'w')))) t.place.ind = Number(attr(ind, 'w'));
  // It formats its text or paragraphs at all: a colour, a language, a spacing, or in a part of the table (a bold first
  // row); cell and table settings alone don't count (tableStylesCss: Word's older rule for a cell's font size).
  const any = (el) => kids(kid(el, 'rPr')).length + kids(kid(el, 'pPr')).length > 0;
  t.formats = any(s) || kids(s, 'tblStylePr').some(any);
  t.cond = {};
  for (const c of kids(s, 'tblStylePr')) t.cond[attr(c, 'type')] = part(c);
  return t;
}

export function readCellMar(el) {
  const out = {};
  for (const c of kids(el)) out[{ start: 'left', end: 'right' }[c.localName] || c.localName] = twipsToPx(attr(c, 'w') || 0);
  return out;
}

/** Merge a table style with the ones it is based on. */
export function resolveTableStyle(styles, id, seen = new Set()) {
  const st = styles.get(id);
  if (!st || !st.table || seen.has(id)) return null;
  seen.add(id);
  const base = st.basedOn ? resolveTableStyle(styles, st.basedOn, seen) : null;
  if (!base) return st.table;
  const merge = (a, b) => ({
    borders: { ...a.borders, ...b.borders },
    cellBorders: { ...a.cellBorders, ...b.cellBorders },
    shading: b.shading ?? a.shading,
    cellMar: { ...a.cellMar, ...b.cellMar },
    rPr: { ...a.rPr, ...b.rPr },
    pPr: { ...a.pPr, ...b.pPr },
  });
  const out = merge(base, st.table);
  out.place = { ...base.place, ...st.table.place };
  out.formats = !!(st.table.formats || (base.formats && !styles.get(st.basedOn)?.isDefault)); // (not the default table style's)
  out.cond = { ...base.cond };
  for (const [k, v] of Object.entries(st.table.cond)) out.cond[k] = base.cond[k] ? merge(base.cond[k], v) : v;
  return out;
}

/** Whether a table's style makes its rows header rows (w:tblHeader in the style's trPr), from the table's w:tblPr XML. */
export function styleHeaderRows(info, tblPrXml) {
  const id = /<w:tblStyle\b[^>]*\bw:val="([^"]+)"/.exec(tblPrXml || '')?.[1] || info.defaultTable;
  return !!(id && resolveTableStyle(info.styles, id)?.place?.header);
}

/**
 * How many rows at a table's top its style's header-row formatting (firstRow) covers, from the table's w:tblPr XML and
 * its rows' w:trPr XML: the first row, and each row after it while they are header rows (w:tblHeader, or the style's).
 * Word's prints of generated documents (hdrrows-word: Grid Table 1 Light and Grid Table 4, header rows 1, 1-2, 1-5,
 * 1-2 and 4, 2-3, 2, 3-4, with and without w:cnfStyle): rows 1, 1-2, 1-5, 1-2, 1-3, 1-2 and 1 bold under the style's
 * header shading, the row bands starting after them; the first row's own setting doesn't matter, w:cnfStyle neither.
 * They are formatted as one part of the table (`joined` rows: its lines over the first and under the last only) when
 * the first row is a header row too and some row isn't; otherwise each on its own (Grid Table 1 Light's 1.5pt header
 * line under each of rows 1-3 and Grid Table 4's black line between them, header rows 2-3; under each of 8 header rows
 * of 8; under row 5 only, and none between, 1-5; under row 7 only, 1-7 of 8).
 */
export function firstRowSpan(info, tblPrXml, trPrs) {
  const byStyle = styleHeaderRows(info, tblPrXml);
  const isHeader = (trPr) => (/<w:tblHeader\b/.test(trPr || '') ? /<w:tblHeader(?![^>]*w:val="(?:0|false|off)")/.test(trPr) : byStyle);
  let rows = 1;
  while (rows < trPrs.length && isHeader(trPrs[rows])) rows++;
  return { rows, joined: isHeader(trPrs[0]) && rows < trPrs.length ? rows : 1 };
}

/**
 * CSS rules for table styles' whole-table text and paragraph formatting.
 * Like Word, a table style's paragraph settings beat the Normal style but not other paragraph styles.
 * (oldSizes: the document is laid out as Word 2010 or older did, compatibility mode under 15, and doesn't set
 * overrideTableStyleFontSizeAndJustification: Word's older rule for a cell's font size, below.)
 */
export function tableStylesCss(scope, info, theme, { oldSizes = false } = {}) {
  const rules = [];
  const def = info.defaultParagraph;
  const normalSize = def ? resolveStyle(info.styles, def).rPr.size : null;
  const dflt = info.defaults.rPr.size;
  // The paragraph styles that take their size from the Normal style: based on it, with none of their own on the way.
  const fromNormal = (id, seen = new Set()) => {
    const ps = info.styles.get(id);
    if (!ps || seen.has(id) || ps.type !== 'paragraph') return false;
    if (id === def) return true;
    seen.add(id);
    return ps.rPr?.size == null && !!ps.basedOn && fromNormal(ps.basedOn, seen);
  };
  for (const st of info.styles.values()) {
    if (st.type !== 'table') continue;
    const t = resolveTableStyle(info.styles, st.id);
    if (!t) continue;
    const sel = (x) => `${scope} table[data-tstyle="${cssEsc(st.id)}"] ${x}`;
    // Like its paragraph settings, a table style's text formatting beats the Normal style's: all but the font size.
    // A size the Normal style sets itself is the cell's, over the table style's and over the document defaults'
    // (Word's prints of 632 generated documents: defaults 11pt, Normal 12pt, a Table Grid of 10pt or none: 12pt; the
    // table style's size only where Normal sets none).
    // Laid out as Word 2010 or older did, a Normal of exactly 12pt is taken as no size of its own under a table style
    // that formats its text or paragraphs at all (a colour, a language, Table Grid's own line spacing, a bold first
    // row; not the default table style's, nor borders, cell margins or shading alone): the cell's text is the table
    // style's size, the document defaults' when it sets none, unless that is 10pt, where Normal's 12pt stays. So are
    // the cells' paragraphs in styles that take their size from Normal. (Defaults 11pt, Normal 12pt, a table style of
    // fonts alone: 11pt in the cells, 12pt outside; of 14pt: 14pt; of 10pt: 12pt. A Normal of 10, 11, 13 or 14pt is
    // kept.)
    const tSize = t.rPr.size ?? dflt ?? 20;
    const old = oldSizes && normalSize === 24 && t.formats && !st.isDefault && tSize !== 20;
    // (With no size in Normal the document defaults' is set here too: a table nested in another style's cell.)
    const size = normalSize == null ? t.rPr.size ?? dflt : old ? tSize : null;
    const r = [rPrToCss({ ...t.rPr, size, bold: null, italic: null }, theme), toggleCss(t.rPr, 'table')].filter(Boolean).join(';');
    // (Nor the font, where the Normal style names one itself: its paragraphs keep it under a table style of another
    // font. Word's prints of 144 generated documents: defaults Calibri, a table style in Times New Roman, Normal in
    // Arial or with no font of its own: Arial in the cells, Times New Roman only where Normal names none; with the
    // compatibility setting for table styles' sizes on and off.)
    const normalRun = def ? resolveStyle(info.styles, def).rPr : {};
    // (Its bold and italic only on the cell, which its paragraphs take or toggle: toggleCss.)
    const rNormal = rPrToCss({ ...t.rPr, size, bold: null, italic: null, ...(normalRun.font != null || normalRun.themeFont != null ? { font: null, themeFont: null } : {}) }, theme);
    if (r) rules.push(`${sel('td')}{${r}}`);
    if (rNormal) rules.push(`${sel('td > p:not([data-style])')},${sel(`td > p[data-style="${cssEsc(def)}"]`)}{${rNormal}}`);
    if (old) {
      const based = [...info.styles.values()].filter((ps) => ps.id !== def && fromNormal(ps.id)).map((ps) => sel(`td > p[data-style="${cssEsc(ps.id)}"]`));
      if (based.length) rules.push(`${based.join(',')}{${sizeCss(tSize / 2)}}`);
    }
    // A paragraph style of no size of its own that isn't based on Normal (nor on a style based on it) takes the table
    // style's size, over the document defaults', whatever size Normal has: Word's prints of 18 generated documents
    // (why-tests rows, tsz-*: defaults 11pt, Normal of none, 11 or 12pt, a table style of 12, 14 or no size, modes 14 and
    // 15): such a style's cells 12 and 14pt, a style of its own size or based on Normal as before. (Sample 1283's "Table
    // Text" under Plain Table 1's 12pt, every row 1.6px short.) Not in a cell whose part of the table style (a first row,
    // say) sets a size of its own, on the cell: that one, as before (sample 2035's 11pt header row of a 10pt style).
    if (t.rPr.size != null) {
      const reachesNormal = (id, seen = new Set()) => {
        if (id === def) return true;
        const ps = info.styles.get(id);
        if (!ps || seen.has(id)) return false;
        seen.add(id);
        return !!ps.basedOn && reachesNormal(ps.basedOn, seen);
      };
      const free = [...info.styles.values()].filter((ps) => ps.type === 'paragraph' && ps.id !== def && resolveStyle(info.styles, ps.id).rPr.size == null && !reachesNormal(ps.id))
        .map((ps) => sel(`td:not([style*="font-size"]) > p[data-style="${cssEsc(ps.id)}"]`));
      if (free.length) rules.push(`${free.join(',')}{${sizeCss(t.rPr.size / 2)}}`);
    }
    // The table style's spacing beats the Normal style's only where Normal leaves it to the document defaults (unset, or
    // set to the same value): sample S072's Normal sets 12pt after, which its Table Grid's 0 doesn't undo.
    const normal = def ? resolveStyle(info.styles, def).pPr : {};
    const beats = (k) => t.pPr[k] != null && (normal[k] == null || normal[k] === info.defaults.pPr[k]);
    const tp = { align: t.pPr.align };
    for (const k of ['before', 'after']) if (beats(k)) tp[k] = t.pPr[k];
    if (beats('line')) { tp.line = t.pPr.line; tp.lineRule = t.pPr.lineRule; }
    // Its indents too, each on its own, its own or from the table style it is based on (Word's prints of generated
    // documents, tblind-word: a style's 0.25in hanging indent, or its base's, on cells in Normal and in a style based on
    // Normal; one of a style's own indent kept; a direct left indent with the table style's hanging one). A list's
    // stands (its paragraph's own, pararules.js).
    for (const k of IND_KEYS) if (beats(k)) tp[k] = t.pPr[k];
    const p = pPrToCss(tp);
    if (p) rules.push(`${sel('td > p:not([data-style]),')}${sel(`td > p[data-style="${cssEsc(def)}"]`)}{${p}}`);
    // Other paragraph styles take the table style's spacing too, for each setting their own chain leaves to the defaults.
    const keys = ['before', 'after', 'line', 'lineRule', ...IND_KEYS];
    for (const ps of info.styles.values()) {
      if (ps.type !== 'paragraph' || ps.id === def) continue;
      const own = resolveStyle(info.styles, ps.id).pPr;
      const take = Object.fromEntries(keys.filter((k) => t.pPr[k] != null && own[k] == null && !(k === 'lineRule' && own.line != null)).map((k) => [k, t.pPr[k]]));
      if (take.line == null && own.line == null) delete take.lineRule;
      if (take.line != null && take.lineRule == null) take.lineRule = t.pPr.lineRule;
      const css = Object.keys(take).length && pPrToCss(take);
      if (css) rules.push(`${sel(`td > p[data-style="${ps.id.replace(/["\\]/g, '\\$&')}"]`)}{${css}}`);
    }
  }
  // A table of no style inside a styled table's cell: its text is not the outer table style's size. (Where the Normal
  // style sets a size, that is the cell's as anywhere.)
  if (dflt && normalSize == null) {
    const sel = (x) => `${scope} table:not([data-tstyle]) ${x}`;
    rules.push(`${sel('td > p:not([data-style])')},${sel(`td > p[data-style="${cssEsc(def)}"]`)}{${sizeCss(dflt / 2)}}`);
  }
  return rules.join('\n');
}

/**
 * Where a table sits: indent, alignment and floating (w:tblpPr), as CSS for its wrapper.
 * Before Word 2013 (compatibility mode < 15) the indent measures to the first cell's text,
 * so the table's edge sits one left cell margin further out.
 */
// The same table properties give the same placement: remembered per document's styles (the editor asks again for every
// table on every keystroke, and parsing their XML was most of a long document's typing time).
const placements = new WeakMap(); // info -> Map(key -> css)
// (gridXml: the table's w:tblGrid, whose columns give a floating table of no set width its width; colW: the column's
// width in px, when known.)
// (firstBorders: the w:tcBorders XML of the first row's first cell, or none: its own left line sets the table in.)
// (pageLeft: the column's left edge from the page's, px, when known: where a table placed from the page sits in its
// column.)
export function tablePlacementCss(info, tblPrXml, compatMode, parseXml, gridXml = null, colW = 0, firstBorders = '', pageLeft = null) {
  if (!tblPrXml) return compatMode < 15 ? 'margin-left:-7.2px' : '';
  if (!placements.has(info)) placements.set(info, new Map());
  const memo = placements.get(info);
  const floats = tblPrXml.includes('tblpPr');
  const gridTw = floats && gridXml ? gridWidthTw(gridXml) : 0;
  const cw = floats && Number.isFinite(colW) ? Math.min(2112, Math.max(0, Math.round(colW * 100) / 100)) : 0;
  const first = ownLeftLine(firstBorders);
  const pl = floats && Number.isFinite(pageLeft) ? Math.round(Math.min(2112, Math.max(0, pageLeft)) * 100) / 100 : null;
  const key = `${compatMode}|${gridTw}|${cw}|${pl}|${first ? `${first.val}:${first.sz}` : ''}|${tblPrXml}`;
  if (!memo.has(key)) memo.set(key, placementCss(info, tblPrXml, compatMode, parseXml, gridTw, cw, first, pl));
  return memo.get(key);
}
/** The sum of a w:tblGrid's columns in twips (each bounded: 0 to 31680, 22in). */
function gridWidthTw(gridXml) {
  let sum = 0;
  for (const m of String(gridXml).matchAll(/<w:gridCol\b[^>]*\bw:w="([^"]*)"/g)) {
    const w = Number(m[1]);
    if (Number.isFinite(w)) sum += Math.min(31680, Math.max(0, w));
  }
  return Math.min(31680, sum);
}
/** The w:tcBorders XML of a table node's first row's first cell, or ''. */
export function firstCellBorders(table) {
  const tcPr = table?.firstChild?.firstChild?.attrs?.tcPr;
  const own = Array.isArray(tcPr) ? tcPr.find((x) => x[0] === 'tcBorders') : null;
  return own && typeof own[1] === 'string' ? own[1] : '';
}
/** A cell's own left line from its w:tcBorders XML: { val, sz } (eighths of a point), or null when it sets none. */
function ownLeftLine(tcBordersXml) {
  // (The tag found, then its end by indexOf: "[^>]*>" after it, tried from each "<w:left " in a long run of them with
  // no ">", took time growing with the square of the file's XML.)
  const xml = typeof tcBordersXml === 'string' ? tcBordersXml : '';
  const at = /<w:(?:left|start)[ /]/.exec(xml);
  const end = at ? xml.indexOf('>', at.index) : -1;
  if (end < 0) return null;
  const tag = [xml.slice(at.index, end + 1)];
  const val = /w:val="([A-Za-z]+)"/.exec(tag[0]);
  const sz = /w:sz="(\d{1,3})"/.exec(tag[0]);
  return val ? { val: val[1], sz: Math.min(96, Number(sz ? sz[1] : 0)) } : null;
}
function placementCss(info, tblPrXml, compatMode, parseXml, gridTw = 0, colW = 0, first = null, pageLeft = null) {
  const el = parseXml(tblPrXml.replace(/^<w:tblPr/, () => `<w:tblPr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"${missingDecls(tblPrXml, ['w'])}`)).documentElement;
  const styleId = attr(kid(el, 'tblStyle'), 'val') || info.defaultTable;
  const ts = (styleId && resolveTableStyle(info.styles, styleId)) || { cellMar: {} };
  const mar = { ...ts.cellMar, ...readCellMar(kid(el, 'tblCellMar')) };
  // (Its own alignment and indent, or with none of its own its style's: the style's rows' alignment before the style's
  // table's. Word's prints of 64 generated documents: a style centring or right-aligning its tables or its rows, a
  // table of that style setting its own alignment or none, narrower and wider than the column; a style's indent.)
  const place = ts.place || {};
  const ind = kid(el, 'tblInd');
  const indPx = ind ? (attr(ind, 'type') !== 'pct' ? twipsToPx(attr(ind, 'w') || 0) : 0) : twipsToPx(Math.max(-31680, Math.min(31680, place.ind || 0)));
  const left = indPx - (compatMode < 15 ? mar.left ?? 7.2 : 0);
  const jc = attr(kid(el, 'jc'), 'val') || place.rowJc || place.jc;
  const css = [];
  const fp = kid(el, 'tblpPr');
  if (fp) {
    const tw = (k) => twipsToPx(attr(fp, k) || 0);
    // Set down at a place on its page (vertAnchor page or margin): out of the floats, in its own band; pagination
    // (pages.js, floatBands) puts it there and lets the text after it fill the page above and below it, as Word does
    // (the contingency plan's validation table at 9877tw down page 4, the captions after it in the file above it).
    // Its width: set (dxa), or for one of no set width its grid's.
    const tblW = kid(el, 'tblW');
    const wTw = tblW && attr(tblW, 'type') === 'dxa' ? Number(attr(tblW, 'w')) : tblW && attr(tblW, 'type') === 'pct' ? NaN : gridTw;
    const wSet = Number.isFinite(wTw) && wTw > 0 ? +twipsToPx(Math.min(31680, wTw)).toFixed(2) : 0;
    // (No vertAnchor: against the margin, as Word reads it, with the text after it filling the page above it; when no
    // text fits beside it, as the band lays it out. With room beside it, a float, as before: the band would put the text
    // Word sets beside it under it, a landscape page's 200px beside a table of 9625tw.)
    const v0 = attr(fp, 'vertAnchor');
    // Across the page: tblpXSpec against the margin, column or page (inside as left and outside as right, on the odd pages
    // measured), else tblpX from there. Word's prints of 81 generated tables, left, centred and right, lines of 0 to 3pt:
    // at the left the table's line starts at the place, as a table in the flow (below); at the right its line ends there,
    // the table a half line further in than its box; centred on the place. (All had been set at the left margin.)
    const xSpec = attr(fp, 'tblpXSpec');
    const onPage = attr(fp, 'horzAnchor') === 'page';
    const atRight = xSpec === 'right' || xSpec === 'outside';
    const centred = xSpec === 'center' && wSet > 0;
    const lineL = readBorders(kid(el, 'tblBorders')).left, lineB = first || lineL || ts.borders?.left;
    const halfLine = lineB && lineB.val && lineB.val !== 'nil' && lineB.val !== 'none' ? ((lineB.sz / 8) * (4 / 3)) / 2 : 0;
    const PL = 'var(--odx-page-left, 96px)', PR = 'var(--odx-page-right, 96px)';
    const fromX = (xSpec ? 0 : tw('tblpX')) + left + halfLine;
    const leftCss = centred ? (onPage ? `calc((100% + ${PL} + ${PR} - ${wSet}px) / 2 - ${PL})` : `calc((100% - ${wSet}px) / 2)`) : onPage ? `calc(${+fromX.toFixed(2)}px - ${PL})` : `${+fromX.toFixed(2)}px`;
    const fromLeft = centred ? (colW - wSet) / 2 : fromX;
    const noRoom = wSet && colW && colW - fromLeft - wSet - tw('rightFromText') < 24;
    const v = v0 || (noRoom ? 'margin' : null);
    if ((v === 'page' || v === 'margin') && !attr(fp, 'tblpYSpec')) {
      const x = atRight && wSet ? (onPage ? `calc(100% + ${PR} - ${wSet}px - ${+halfLine.toFixed(2)}px)` : `calc(100% - ${wSet}px - ${+halfLine.toFixed(2)}px)`) : leftCss;
      return [`margin-left:${x}`, `--odx-fy:${tw('tblpY')}px`, `--odx-fyrel:${v}`, `--odx-fyb:${tw('bottomFromText')}px`, `--odx-fyt:${tw('topFromText')}px`].join(';');
    }
    // Text on both sides: Word fills each line beside a floating table from the margin to its left side (less
    // leftFromText), then on from its right side (plus rightFromText) to the margin (floatwrap-word fw-probe: a table at
    // tblpX 5371 from the page, 237px wide, words to 12px left of it and from 12px right of it on each line; 0 and 48px
    // as set). A float keeps the text off one side only: with more room on its left than on its right, it floats right,
    // its text on its left, so a short line beside it stays one line as in Word (the "Pre-Priced" form's "4. Customer
    // (Choose from Drop Down):" wrapped in the 142px on its right, 15 samples a line down from there). (Its own place
    // across the column: from the page less the page's left margin, when it's known.)
    const colX = onPage ? (pageLeft == null ? null : fromX - pageLeft) : fromX;
    const leftWide = !atRight && !centred && !xSpec && jc !== 'right' && wSet > 0 && colW > 0 && colX != null
      && colX - tw('leftFromText') >= 24 && colX - tw('leftFromText') > colW - colX - wSet - tw('rightFromText');
    if (leftWide) {
      css.push('width:fit-content', 'float:right', 'position:relative;z-index:1');
      css.push(`margin-left:${+tw('leftFromText').toFixed(2)}px`, `margin-right:calc(100% - ${+(colX + wSet).toFixed(2)}px)`, `margin-bottom:${tw('bottomFromText')}px`);
    }
    const right = atRight || (!xSpec && jc === 'right');
    if (!leftWide) css.push('width:fit-content', `float:${right ? 'right' : 'left'}`, `position:relative;z-index:1`);
    // At the right, its edge is on the margin and its distance from the text is on its left (rightFromText is the
    // gap a table at the left keeps from the text after it), as in Word.
    // Less than a quarter inch left beside a table of a set width (or of no set width, its grid's) takes no text in Word
    // (21.5px left of the column beside it stayed empty, 24.9px took short words; nor an empty paragraph, which would
    // fit any room): that room is its margin too.
    const side = (gap, room) => (wSet ? `max(${gap}px, min(${room}, calc((24px + ${gap}px - ${room}) * 1000)))` : `${gap}px`);
    const x = +fromLeft.toFixed(2), lft = +tw('leftFromText').toFixed(2), rft = +tw('rightFromText').toFixed(2);
    const rightEdge = onPage ? `calc(${+halfLine.toFixed(2)}px - ${PR})` : `${+halfLine.toFixed(2)}px`;
    const y = tw('tblpY');
    // (No vertAnchor with room beside it, against the margin in Word: placed so too, down from where it is, with the text
    // after it filling the room above and beside it; the samples' such tables open their documents, at the margin.)
    const down = y > twipsToPx(100) && (v === 'text' || !v) && !attr(fp, 'tblpYSpec');
    // Placed down from the paragraph it's anchored to with no room beside it: the empty paragraphs after it are marked
    // (editor.js, --odx-fnoroom) to go under it, as in Word (a line with nothing on it fits beside a float in no room).
    if (down && wSet && colW && (right ? colW - wSet - lft : colW - x - wSet - rft) < 24) css.push('--odx-fnoroom:1');
    if (!leftWide) css.push(`margin-left:${right ? side(lft, `calc(100% - ${wSet}px)`) : leftCss}`, `margin-right:${right ? rightEdge : side(rft, centred ? `calc((100% - ${wSet}px) / 2)` : `calc(100% - ${x}px - ${wSet}px)`)}`, `margin-bottom:${tw('bottomFromText')}px`);
    // Placed down from the paragraph it's anchored to: there, with the text after it filling the room above it (its
    // margin, which no line wraps around) and wrapping beside it below, as in Word (a table 1in down from the text had
    // been drawn there over the text, which went on under it from where it starts).
    // (Under 100tw, room for no line above it: drawn that far down where it is, as before; the samples with such
    // offsets, most 36 to 71tw, lost lines laid out the other way, 121 documents.)
    if (down) css.push(`margin-top:${+y.toFixed(2)}px`, `shape-outside:inset(${+y.toFixed(2)}px 0 0 0)`);
    // The text after it keeps off it down to its drawn bottom, that far down too, as in Word (floatwrap-word fw-bottom:
    // the next line's top 18px down, beside a table at tblpY 36tw from a row of 232tw, at 90tw from one of 170tw, under
    // one at 0 to 240tw; 11 two-page samples whose next paragraph starts that close beside one had it full width).
    else if (y > 0 && v !== 'page') css.push(`top:${y}px`, `margin-bottom:${+(tw('bottomFromText') + y).toFixed(2)}px`);
    // Placed up from the paragraph it's anchored to: that far up, and the text after it with it, as in Word (why-tests
    // flt0898: tables 1, 59 and 400tw up, each that much above its paragraph's top, the text under it that much higher;
    // also at a page's top, into the margin). (A header's are drawn up by hfstory.js, the text staying.)
    else if (y < 0 && v === 'text' && !attr(fp, 'tblpYSpec')) css.push(`margin-top:${+Math.max(y, -1440).toFixed(2)}px`);
    return css.join(';');
  }
  // A centred table of a set width wider than the column overhangs both margins equally, as in Word (auto margins
  // would leave it against the left one).
  const tw = kid(el, 'tblW');
  const wPx = tw && attr(tw, 'type') === 'dxa' ? twipsToPx(attr(tw, 'w') || 0) : 0;
  if (jc === 'center' && wPx) css.push('width:fit-content', `margin-left:calc((100% - ${+wPx.toFixed(2)}px) / 2)`, 'margin-right:0');
  else if (jc === 'center') css.push('width:fit-content', 'margin-left:auto', 'margin-right:auto');
  // (At the right and wider than the column: its right edge on the margin, all of the overhang at the left.)
  else if ((jc === 'right' || jc === 'end') && wPx) css.push('width:fit-content', `margin-left:calc(100% - ${+wPx.toFixed(2)}px)`, 'margin-right:0');
  else if (jc === 'right' || jc === 'end') css.push('width:fit-content', 'margin-left:auto');
  else {
    // (At the left margin a table starts half its left line's width in from where its indent puts it, all of it moved
    // by that: Word's prints of 15 generated documents, outer lines of a quarter point to 6pt, the lines between the
    // cells as wide or not: each cell's text half the outer line's width further right, whatever the inside lines'.)
    // The line is the first row's first cell's: its own where the cell sets one, over the table's (78 more documents:
    // the table's lines 0.5pt, 3pt or none, the first column's cells with a left line of their own in both rows, the
    // first only or the second only: the whole table in by half the first row's cell's line, and by the table's line
    // where only the second row's cell sets one).
    const own = readBorders(kid(el, 'tblBorders')).left, lb = first || own || ts.borders?.left;
    // (Not in a document of Word 2010's compatibility or before: there the text is at the indent, tblcompat-word.)
    const half = compatMode < 15 ? 0 : lb && lb.val && lb.val !== 'nil' && lb.val !== 'none' ? ((lb.sz / 8) * (4 / 3)) / 2 : 0;
    if (left || half) css.push(`margin-left:${+(left + half).toFixed(2)}px`);
  }
  // A right-to-left table (w:bidiVisual): its first column at the right, its indent from the right margin. (Its cells'
  // paragraphs keep their own direction: editor.css and styles.js give every paragraph one.)
  // (Its style's bottom line, px: the room under a last row of an exact height, when the table sets no borders of its
  // own. editor.js lastExactBorder.)
  const sb = ts.borders?.bottom;
  if (sb && sb.val && sb.val !== 'nil' && sb.val !== 'none') css.push(`--odx-tsb:${+((sb.sz / 8) * (4 / 3) * (sb.val === 'double' ? 3 : 1)).toFixed(2)}px`);
  if (onOff(kid(el, 'bidiVisual'))) return css.join(';').replace(/margin-left:/g, 'margin-inline-start:').replace(/margin-right:/g, 'margin-inline-end:') + ';direction:rtl';
  return css.join(';');
}

const LOOK_BITS = { firstRow: 0x20, lastRow: 0x40, firstColumn: 0x80, lastColumn: 0x100, noHBand: 0x200, noVBand: 0x400 };

/**
 * Per-cell CSS for one table: borders (table, style, conditional regions, cell),
 * shading and conditional text formatting. `cells` is [{ row, col, rowspan, colspan, tcPr }].
 */
/**
 * The table properties a table made in the editor (Insert Table without a Table Grid style, a pasted table) is saved
 * with, and drawn with: single lines all round and between its cells.
 */
export const DEFAULT_TBLPR = '<w:tblPr><w:tblW w:w="0" w:type="auto"/><w:tblBorders><w:top w:val="single" w:sz="4" w:space="0" w:color="auto"/><w:left w:val="single" w:sz="4" w:space="0" w:color="auto"/><w:bottom w:val="single" w:sz="4" w:space="0" w:color="auto"/><w:right w:val="single" w:sz="4" w:space="0" w:color="auto"/><w:insideH w:val="single" w:sz="4" w:space="0" w:color="auto"/><w:insideV w:val="single" w:sz="4" w:space="0" w:color="auto"/></w:tblBorders><w:tblLook w:val="04A0"/></w:tblPr>';

/**
 * The cell spacing (w:tblCellSpacing, twips: half the gap Word leaves) a w:tblPr, w:tblPrEx or w:trPr sets: null where it
 * sets none, 0 for nil.
 */
export function cellSpacingTw(xml) {
  const m = /<w:tblCellSpacing\b([^>]*)>/.exec(xml || '');
  if (!m) return null;
  if (/\bw:type="nil"/.test(m[1])) return 0;
  const w = Number(/\bw:w="(\d{1,5})"/.exec(m[1])?.[1] || 0);
  return Math.min(1584, w); // (Word's most, 1.1in)
}

/**
 * A table node's cell spacing, row by row (twips; a row's own w:trPr over its w:tblPrEx over the table's), or null for a
 * table with none anywhere.
 */
export function tableSpacing(table) {
  const own = cellSpacingTw(table?.attrs?.tblPr);
  const rows = [];
  table?.forEach?.((row) => rows.push(cellSpacingTw(row.attrs?.trPr) ?? cellSpacingTw(row.attrs?.tblPrEx) ?? own ?? 0));
  return rows.some((w) => w > 0) ? rows : null;
}

/** A colour six hex digits long, or black for auto; `dark` halves it, the shaded side of a 3-D line. */
const inkOf = (b, dark) => {
  const hex = /^[0-9A-Fa-f]{6}$/.test(b?.color || '') ? b.color : '000000';
  return '#' + (dark ? hex.match(/../g).map((h) => (parseInt(h, 16) >> 1).toString(16).padStart(2, '0')).join('') : hex);
};

/**
 * Where the cells of a table set apart (w:tblCellSpacing, `spacing` twips row by row) have their boxes across, from the
 * cells (row, col, rowspan, colspan, tcPr, node: its colwidth) of `nCols` grid columns: { bounds (px: the edges the
 * columns are drawn between, the middles of the gaps), box(cell) -> { start, end, fit } (px from the table's left: the
 * outer edges of its own lines, before the table's outer line counts; fit: laid out by its tcW) }, or null without the
 * columns' widths. See spacedLayout.
 * - A row whose cells all have widths of their own (tcW, dxa) that fit in the grid with the gaps: its cells one after
 *   another at those widths, a gap apart and a gap in from the table's edge. (Word writes them so: each cell the gaps'
 *   even share narrower than its columns. Word's print of a sample: the second cells' text 2 and 3px left of where the
 *   grid's columns put them.)
 * - Otherwise from the grid: the gaps (one more than the columns) come out of the columns in proportion to their widths,
 *   a little more than that from the wide ones (0.15 of the gap less from each column: Word's prints of 75/300/75pt and
 *   75/30/80/265pt columns at 2pt and 5pt, the cells' tcW the columns' own, within a quarter point); a cell spanning
 *   columns spans their gaps too, and a narrow column's box runs past its grid line next to a wide one.
 */
export function spacedBoxes(cells, nCols, spacing) {
  let cols = new Array(nCols).fill(0);
  for (const c of cells) {
    const cw = c.node?.attrs?.colwidth;
    if (Array.isArray(cw) && cw.length === c.colspan) cw.forEach((w, i) => { if (w > 0 && !cols[c.col + i]) cols[c.col + i] = w; });
  }
  if (!nCols || cols.some((w) => !(w > 0))) return null;
  const X = [0];
  cols.forEach((w, k) => X.push(X[k] + w));
  const W = X[nCols];
  const gap = spacing.map((w) => 2 * twipsToPx(w || 0));
  const grid = new Map(); // gap -> each column's box by the grid
  const byGrid = (s) => {
    if (grid.has(s)) return grid.get(s);
    const cut = 0.15 * s, per = ((nCols + 1) * s + nCols * cut) / W;
    const g = { start: [], end: [] };
    let at = s;
    for (let k = 0; k < nCols; k++) { const w = cols[k] - (cols[k] * per - cut); g.start.push(at); g.end.push(at + w); at += w + s; }
    grid.set(s, g);
    return g;
  };
  const tcw = (c) => {
    const x = (c.tcPr || c.node?.attrs?.tcPr || []).find((e) => e[0] === 'tcW')?.[1] || '';
    const type = /\bw:type="([a-z]*)"/.exec(x)?.[1] ?? 'dxa'; // (twips unless it says otherwise)
    return type === 'dxa' ? twipsToPx(Number(/\bw:w="(\d{1,6})"/.exec(x)?.[1] || 0)) : 0;
  };
  // Each row's cells, those from merged cells above it too, by column.
  const rows = Array.from({ length: spacing.length }, () => []);
  for (const c of cells) for (let r = c.row; r < Math.min(rows.length, c.row + c.rowspan); r++) rows[r].push(c);
  const boxes = new Map();
  const mids = Array.from({ length: nCols + 1 }, () => []);
  rows.forEach((row, r) => {
    row.sort((a, b) => a.col - b.col);
    const s = gap[r] || 0;
    const phantom = (c) => !!c.node?.attrs?.phantom;
    const ws = row.map((c) => (phantom(c) ? X[c.col + c.colspan] - X[c.col] - ((row.length + 1) * s) / row.length : tcw(c)));
    const fit = row.length && row[0].col === 0 && !phantom(row[0]) && ws.every((w) => w > 0) && ws.reduce((a, b) => a + b, 0) + (row.length + 1) * s <= W + 1;
    let at = s;
    row.forEach((c, i) => {
      let b;
      if (fit) { b = { start: at, end: at + ws[i], fit: true }; at += ws[i] + s; }
      else { const g = byGrid(s); b = { start: g.start[c.col], end: g.end[c.col + c.colspan - 1], fit: false }; }
      if (c.row === r) boxes.set(c, b);
      const prev = i ? row[i - 1] : null;
      if (prev && prev.col + prev.colspan === c.col) mids[c.col].push(((boxes.get(prev)?.end ?? b.start) + b.start) / 2);
    });
  });
  // The columns' edges: the middles of the gaps there (the rows' mean), else by the grid at the table's spacing.
  const s0 = gap.find((g) => g > 0) || 0;
  const bounds = [0];
  for (let k = 1; k < nCols; k++) bounds.push(mids[k].length ? mids[k].reduce((a, b) => a + b, 0) / mids[k].length : byGrid(s0).end[k - 1] + s0 / 2);
  bounds.push(W);
  // (Out of order, a row's boxes far from the others': the grid's edges.)
  const ok = bounds.every((b, k) => !k || b > bounds[k - 1] + 2);
  return { bounds: ok ? bounds : X, box: (c) => boxes.get(c) || { start: X[c.col], end: X[c.col + c.colspan], fit: false }, W };
}

/** Sets a spaced table's drawn columns (their <col>s) where spacedBoxes puts their edges; `cells` as for it. */
export function spaceColumns(colEls, cells, spacing) {
  const b = spacedBoxes(cells, colEls.length, spacing);
  if (!b || colEls.length < 2) return;
  colEls.forEach((c, k) => { c.style.width = `${Math.round((b.bounds[k + 1] - b.bounds[k]) * 1000) / 1000}px`; });
}

/**
 * A table whose cells are set apart (w:tblCellSpacing), as Word lays it out and draws it. From Word's prints of tables of
 * three and four columns, equal and not, spacing of 10, 20, 40 and 100tw, single, outset and inset lines of 0.5 to 3pt,
 * outer lines unlike the inside ones, the spacing set on the table, on its rows or both (..\cellspacing-word):
 * - The gap is twice the spacing (`s` below), between the cells, between the rows and between the cells and the table's
 *   outer lines, which stay where they are: the table is no wider or further in for it.
 * - Each cell draws a box of its own (its inside lines, or its own tcBorders) round its text, inside the gap; the first
 *   cell's text starts its outer line's width and the gap in from the table's edge, the last's ends so far in from it,
 *   whatever the cell's own lines. Down the table the same, the outer line counted twice where the cell's own top line
 *   is thinner (its line takes no more room than the outer one).
 * - Across, the cells' boxes as spacedBoxes has them.
 * - Between two rows the gap is the two rows' half gaps; at a page break each side keeps its half gap and the outer line.
 * - Outset lines are drawn light at the table's top and left and dark at its bottom and right, and the other way round
 *   on the cells' own boxes; inset the other way.
 * Returns { cell(c, lastRow, edge, shading, cellPad, slot) -> { css: [], top, own, bottom } } (px; `top` the room over
 * the cell's text, `own` that at a page's top, `bottom` under it).
 */
function spacedLayout(tb, cells, nCols, spacing, linePx) {
  const O = { top: linePx(tb.top), bottom: linePx(tb.bottom), left: linePx(tb.left), right: linePx(tb.right) };
  const gap = spacing.map((w) => (2 * twipsToPx(w || 0)));
  const geo = spacedBoxes(cells, nCols, spacing);
  const r3 = (v) => +v.toFixed(3);
  const lineSide = (b) => (b && b.val && !['nil', 'none'].includes(b.val) ? b : null);
  const ink = (b, side, own) => {
    const shade = (b.val === 'outset' || b.val === 'inset') && ((side === 'bottom' || side === 'right') !== own) !== (b.val === 'inset');
    return inkOf(b, shade);
  };
  const thin = (w) => (w < 1 ? `max(${r3(w)}px, var(--odx-hair, 1px))` : `${r3(w)}px`);
  return {
    cell(c, lastRow, edge, shading, cellPad, slot) {
      const s = gap[c.row] || 0;
      const sAbove = c.row ? ((gap[c.row - 1] || 0) + s) / 2 : s;
      const sBelow = gap[c.row + c.rowspan - 1] || 0;
      const k = c.col, m = c.col + c.colspan - 1, first = k === 0, last = m === nCols - 1;
      const C = Object.fromEntries(['top', 'bottom', 'left', 'right'].map((side) => [side, lineSide(edge[side]) ? linePx(edge[side]) : 0]));
      const wide = Math.max(C.top, C.bottom, C.left, C.right);
      const mar = { top: cellPad.top ?? 0, bottom: cellPad.bottom ?? 0, left: cellPad.left ?? 7, right: cellPad.right ?? 7 };
      if (slot) return { css: ['border:none', 'padding-left:0', 'padding-right:0'], top: 0, own: 0, bottom: 0 };
      // Across: where the cell's text starts and ends, from its slot's edges (the columns it spans).
      let inL, inR; // from the slot's left and right edges to the text's (before the cell's margins)
      if (geo) {
        const X = geo.bounds, b = geo.box(c);
        // (Inside its box its text keeps the room of the cell's widest line: Word's print of cells of 0.5pt side lines
        // and 1.5pt top and bottom ones, the text 1pt further in than with 0.5pt all round, as with 1.5pt.)
        inL = first ? O.left + s : b.start - X[k] + wide;
        inR = last ? O.right + s : X[m + 1] - b.end + wide; // (the last cell's box reaches the table's edge: Word's print of a row of narrower w:tcW)
        inL = Math.max(inL, C.left);
        inR = Math.max(inR, C.right);
      } else {
        inL = (first ? O.left + s : s / 2) + C.left * !first;
        inR = (last ? O.right + s : s / 2) + C.right * !last;
      }
      // Down: the room over the cell's box and under it.
      const over = c.row ? sAbove : O.top + s + Math.max(O.top, C.top) - C.top;
      const under = lastRow ? sBelow + O.bottom + Math.max(O.bottom, C.bottom) - C.bottom : 0;
      const layers = [];
      const add = (color, x, y, w, h) => layers.push({ image: `linear-gradient(${color},${color})`, pos: `${x} ${y}`, size: `${w} ${h}` });
      // The table's outer lines, on the cells along its edges.
      if (c.row === 0 && O.top) add(ink(tb.top, 'top', false), '0', '0', '100%', thin(O.top));
      if (lastRow && O.bottom) add(ink(tb.bottom, 'bottom', false), '0', '100%', '100%', thin(O.bottom));
      if (first && O.left) add(ink(tb.left, 'left', false), '0', '0', thin(O.left), '100%');
      if (last && O.right) add(ink(tb.right, 'right', false), '100%', '0', thin(O.right), '100%');
      // The cell's own box.
      const bx0 = inL - C.left, bx1 = inR - C.right; // its outer edges from the slot's sides
      const wBox = `calc(100% - ${r3(bx0 + bx1)}px)`, hBox = `calc(100% - ${r3(over + under)}px)`;
      if (C.top) add(ink(edge.top, 'top', true), `${r3(bx0)}px`, `${r3(over)}px`, wBox, thin(C.top));
      if (C.bottom) add(ink(edge.bottom, 'bottom', true), `${r3(bx0)}px`, `calc(100% - ${r3(under)}px)`, wBox, thin(C.bottom));
      if (C.left) add(ink(edge.left, 'left', true), `${r3(bx0)}px`, `${r3(over)}px`, thin(C.left), hBox);
      if (C.right) add(ink(edge.right, 'right', true), `calc(100% - ${r3(bx1)}px)`, `${r3(over)}px`, thin(C.right), hBox);
      if (shading) add(shading, `${r3(inL)}px`, `${r3(over + C.top)}px`, `calc(100% - ${r3(inL + inR)}px)`, `calc(100% - ${r3(over + under + C.top + C.bottom)}px)`);
      const css = ['border:none', `--odx-gap:${r3(s)}px`];
      if (layers.length) css.push(`background-image:${layers.map((l) => l.image).join(',')}`, `background-position:${layers.map((l) => l.pos).join(',')}`, `background-size:${layers.map((l) => l.size).join(',')}`, 'background-repeat:no-repeat');
      css.push(`padding-left:${r3(inL + mar.left)}px`, `padding-right:${r3(inR + mar.right)}px`);
      // A row ending a page needs room under it for its half gap and the table's outer line (pages.js, --odx-bdb).
      if (!lastRow) css.push(`--odx-bdb:${r3(sBelow / 2 + O.bottom)}px`);
      return { css, top: over + C.top + mar.top, own: c.row ? O.top + s / 2 + C.top + mar.top : over + C.top + mar.top, bottom: C.bottom + under + mar.bottom };
    },
  };
}

export function tableCellCss(info, tblPrXml, nRows, nCols, cells, parseXml, theme, compatMode = 15, { rows: firstRows, joined } = { rows: 1, joined: 1 }, spacing = null) {
  tblPrXml ||= DEFAULT_TBLPR; // (as it is saved)
  // Cells set apart (w:tblCellSpacing, `spacing` its twips row by row): each cell draws a box of its own inside the table's
  // outer lines (spacedCss below).
  const spaced = Array.isArray(spacing) && spacing.length === nRows && spacing.some((w) => w > 0);
  let styleId = null;
  let direct = {};
  let look = { firstRow: true, firstColumn: true, noVBand: true };
  let cellMar = {};
  if (tblPrXml) {
    const el = parseXml(tblPrXml.replace(/^<w:tblPr/, () => `<w:tblPr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"${missingDecls(tblPrXml, ['w'])}`)).documentElement;
    styleId = attr(kid(el, 'tblStyle'), 'val');
    direct = readBorders(kid(el, 'tblBorders'));
    cellMar = readCellMar(kid(el, 'tblCellMar'));
    const lk = kid(el, 'tblLook');
    if (lk) {
      const v = parseInt(attr(lk, 'val') || '0', 16);
      look = {};
      for (const [k, bit] of Object.entries(LOOK_BITS)) {
        const a = attr(lk, k);
        look[k] = a != null ? a === '1' || a === 'true' : !!(v & bit);
      }
    }
  }
  styleId ||= info.defaultTable;
  const ts = (styleId && resolveTableStyle(info.styles, styleId)) || { borders: {}, cellBorders: {}, cond: {}, rPr: {}, cellMar: {} };
  const tb = { ...ts.borders, ...direct };
  const mar = { ...ts.cellMar, ...cellMar };
  // First each cell's own borders, shading and text formatting.
  const resolved = cells.map((c) => {
    const lastRow = c.row + c.rowspan === nRows;
    const lastCol = c.col + c.colspan === nCols;
    // (Set apart, every cell's own box takes the table's inside lines on all four sides, the first and last rows' and
    // columns' too: the outer lines are the table's, round them all. Word's prints of tables with outer lines of 3pt and
    // inside lines of 1.5pt and 0.5pt, spacing 10 to 100tw.)
    const edge = spaced ? { top: tb.insideH, bottom: tb.insideH, left: tb.insideV, right: tb.insideV } : {
      top: c.row === 0 ? tb.top : tb.insideH,
      bottom: lastRow ? tb.bottom : tb.insideH,
      left: c.col === 0 ? tb.left : tb.insideV,
      right: lastCol ? tb.right : tb.insideV,
    };
    const tableBottom = edge.bottom; // (the table's own line under this cell, before the cell's or its region's)
    const tableTop = edge.top;
    let shading = ts.shading;
    let rPr = {};
    const cellPad = { ...mar };
    // Conditional regions, lowest priority first.
    // (The header-row formatting covers `firstRows` rows, firstRowSpan: the row bands start after them.)
    const hBand = look.firstRow ? c.row - firstRows : c.row;
    const vBand = look.firstColumn ? c.col - 1 : c.col;
    const regions = [];
    if (!look.noVBand && vBand >= 0) regions.push([vBand % 2 ? 'band2Vert' : 'band1Vert', 'col']);
    if (!look.noHBand && hBand >= 0 && !(look.lastRow && lastRow)) regions.push([hBand % 2 ? 'band2Horz' : 'band1Horz', 'row']);
    if (look.firstColumn && c.col === 0) regions.push(['firstCol', 'col']);
    if (look.lastColumn && lastCol) regions.push(['lastCol', 'col']);
    if (look.firstRow && c.row < firstRows) regions.push(['firstRow', 'row']);
    if (look.lastRow && lastRow) regions.push(['lastRow', 'row']);
    // The corner cells, over both their row's and their column's formatting (Word's order: ne, nw, se, sw).
    const top = c.row === 0, left = c.col === 0;
    if (look.firstRow && look.lastColumn && top && lastCol) regions.push(['neCell', 'cell']);
    if (look.firstRow && look.firstColumn && top && left) regions.push(['nwCell', 'cell']);
    if (look.lastRow && look.lastColumn && lastRow && lastCol) regions.push(['seCell', 'cell']);
    if (look.lastRow && look.firstColumn && lastRow && left) regions.push(['swCell', 'cell']);
    for (const [name, kind] of regions) {
      const cond = ts.cond[name];
      if (!cond) continue;
      const b = { ...cond.borders, ...cond.cellBorders };
      if (spaced) {
        for (const side of ['top', 'bottom', 'left', 'right']) { const v = (side === 'top' || side === 'bottom' ? b.insideH : b.insideV) || b[side]; if (v) edge[side] = v; }
      } else if (kind === 'cell') {
        for (const side of ['top', 'bottom', 'left', 'right']) if (b[side]) edge[side] = b[side];
      } else if (kind === 'row') {
        // (Header rows formatted as one (firstRowSpan): its top line over the first, its bottom line under the last,
        // its inside line, or the table's, between them. Word's prints: Grid Table 1 Light's 1.5pt header line under
        // the fifth of five header rows only, rows 20px apart above it and 22px across it; Grid Table 4's none between.)
        const one = name === 'firstRow' && c.row < joined;
        const from = one ? 0 : c.row, to = one ? joined : c.row + c.rowspan;
        const t = c.row <= from ? b.top : b.insideH, bt = c.row + c.rowspan >= to ? b.bottom : b.insideH;
        if (t) edge.top = t;
        if (bt) edge.bottom = bt;
        if (c.col === 0 ? b.left : b.insideV) edge.left = c.col === 0 ? b.left : b.insideV;
        if (lastCol ? b.right : b.insideV) edge.right = lastCol ? b.right : b.insideV;
      } else {
        if (b.left) edge.left = b.left;
        if (b.right) edge.right = b.right;
        if (c.row === 0 ? b.top : b.insideH) edge.top = c.row === 0 ? b.top : b.insideH;
        if (lastRow ? b.bottom : b.insideH) edge.bottom = lastRow ? b.bottom : b.insideH;
      }
      if (cond.shading) shading = cond.shading;
      rPr = { ...rPr, ...cond.rPr };
    }
    // Direct cell formatting wins.
    let vAlign = null;
    let dir = null;
    for (const [name, xml] of c.tcPr) {
      if (name === 'vAlign') vAlign = { center: 'middle', bottom: 'bottom' }[(/w:val="(\w+)"/.exec(xml) || [])[1]] || null;
      // Text running up (btLr) or down (tbRl) the cell: the cell is as tall as its text is long, not one letter a line.
      if (name === 'textDirection') dir = { btLr: 'sideways-lr', tbRl: 'vertical-rl', tbRlV: 'vertical-rl' }[(/w:val="(\w+)"/.exec(xml) || [])[1]] || null;
      if (name !== 'tcBorders' && name !== 'shd' && name !== 'tcMar') continue;
      const el = parseXml(xml.replace(/^<w:(\w+)/, (m, n) => `<w:${n} xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"${missingDecls(xml, ['w'])}`)).documentElement;
      if (name === 'shd') {
        // (A cell's own "no fill", w:fill="auto" with no pattern, is no fill: it clears the shade its row or column band
        // has from the table style. Word's print of a sample: white rows under a banded style; they were drawn banded.)
        const f = shdFill(el), v = attr(el, 'val'), fa = attr(el, 'fill');
        shading = f ?? ((!v || v === 'clear' || v === 'nil') && (!fa || fa === 'auto') ? null : shading);
      }
      else if (name === 'tcMar') Object.assign(cellPad, readCellMar(el));
      else Object.assign(edge, readBorders(el));
    }
    return { c, lastRow, lastCol, edge, shading, rPr, cellPad, vAlign, dir, ownBottom: edge.bottom !== tableBottom, setsTop: edge.top !== tableTop && !!edge.top?.val && !['nil', 'none'].includes(edge.top.val) };
  });
  // A cell's own bottom line (its tcBorders', or its region's in the table style) against the top line of the cell under
  // it: the wider is the line between them, and the lower row is that much taller (Word's prints: a 2.25pt bottom over a
  // 0.5pt inside line or a 0.75pt top, the rows 22px apart for 19; one cell's is enough for its whole row).
  // (Not between cells set apart: each draws its own.)
  if (!spaced) {
    const wide = (b) => (b && b.val && !['nil', 'none'].includes(b.val) ? b.sz || 0 : 0);
    const startingAt = new Map(); // row -> the cells that start in it (a large table isn't searched whole for each cell)
    for (const r of resolved) { if (!startingAt.has(r.c.row)) startingAt.set(r.c.row, []); startingAt.get(r.c.row).push(r); }
    for (const r of resolved) {
      if (!r.ownBottom || r.lastRow || !wide(r.edge.bottom)) continue;
      const { c } = r;
      for (const n of startingAt.get(c.row + c.rowspan) || []) {
        if (!(n.c.col < c.col + c.colspan && c.col < n.c.col + n.c.colspan)) continue;
        if (wide(r.edge.bottom) > wide(n.edge.top)) { if (!('ownTop' in n)) n.ownTop = n.edge.top; n.edge.top = r.edge.bottom; }
      }
    }
  }
  // A line between two cells that only one of them sets is still there for both (Word draws the border between them
  // from either side): each draws half of it, and each row grows by its share, so rows measure as in Word.
  const drawn = (b) => b && b.val && !['nil', 'none'].includes(b.val);
  const overlaps = (a0, a1, b0, b1) => a0 < b1 && b0 < a1;
  const byRow = new Map(); // row -> cells starting or ending next to it
  const add = (k, r) => { if (!byRow.has(k)) byRow.set(k, []); byRow.get(k).push(r); };
  for (const r of resolved) for (let k = r.c.row - 1; k <= r.c.row + r.c.rowspan; k++) add(k, r);
  for (const r of resolved) {
    if (spaced) break;
    const { c } = r;
    const near = new Set();
    for (let k = c.row; k <= c.row + c.rowspan; k++) for (const n of byRow.get(k) || []) near.add(n);
    for (const n of near) {
      if (n === r) continue;
      const m = n.c;
      if (m.row + m.rowspan === c.row && overlaps(m.col, m.col + m.colspan, c.col, c.col + c.colspan) && !drawn(r.edge.top) && drawn(n.edge.bottom)) r.edge.top = n.edge.bottom;
      if (c.row + c.rowspan === m.row && overlaps(m.col, m.col + m.colspan, c.col, c.col + c.colspan) && !drawn(r.edge.bottom) && drawn(n.edge.top)) r.edge.bottom = n.edge.top;
      if (m.col + m.colspan === c.col && overlaps(m.row, m.row + m.rowspan, c.row, c.row + c.rowspan) && !drawn(r.edge.left) && drawn(n.edge.right)) r.edge.left = n.edge.right;
      if (c.col + c.colspan === m.col && overlaps(m.row, m.row + m.rowspan, c.row, c.row + c.rowspan) && !drawn(r.edge.right) && drawn(n.edge.left)) r.edge.right = n.edge.left;
    }
  }
  // A row's cells share its bottom margin in Word: the largest any of them sets. (Its top: the row's text band, below.)
  const rowBottom = new Map();
  for (const { c, cellPad } of resolved) {
    const last = c.row + c.rowspan - 1;
    if (cellPad.bottom != null) rowBottom.set(last, Math.max(rowBottom.get(last) ?? 0, cellPad.bottom));
  }
  for (const { c, cellPad } of resolved) {
    if (rowBottom.has(c.row + c.rowspan - 1)) cellPad.bottom = Math.max(cellPad.bottom ?? 0, rowBottom.get(c.row + c.rowspan - 1));
  }
  // A row's text starts under the widest line over any of its cells (Word's prints: a 3pt line under one cell lowers the
  // whole row below it by 3pt, not the one cell under it).
  const linePx = (b) => { if (!drawn(b)) return 0; const cb = compoundSide(b); return cb ? cb.px : (Math.max(0.25, (b.sz || 0) / 8) * 4) / 3; };
  const rowLine = new Map();
  // (Not an empty grid slot's, w:gridBefore and w:gridAfter: no cell is there in Word, nor a line over it. A sample's rows
  // of 0.5pt top lines beside slots under the table's 0.75pt inside line each came out 0.33px taller.)
  const slot = (c) => !!c.node?.attrs?.phantom;
  for (const { c, edge } of resolved) if (!slot(c)) rowLine.set(c.row, Math.max(rowLine.get(c.row) ?? 0, linePx(edge.top)));
  // The lower parts of a vertically merged cell too, each in its own row: the top line it sets itself is in that row's
  // height though nothing of it is drawn (Word's own layout of a sample's table: two rows under the start of three
  // merged cells, their own cells with no top line, 19.3px each for the merged parts' 1pt lines; they were 17.9px).
  // The line over such a part is the wider of its own top line and the bottom line of the part above it, the table's
  // inside line where that sets none (reader.js; Word's prints of ten generated tables, a cell merged down six rows
  // beside cells of 0.75pt lines: under the table's 1.5pt or 3pt inside line each row was that line's width over its
  // minimum, a merged part's top of nil or none or its own thinner line or not).
  const szPx = (sz) => (sz > 0 ? (Math.max(0.25, sz / 8) * 4) / 3 : 0);
  const ownSz = (v) => (Array.isArray(v) ? v[0] : v); // (a number: as read before the line above was kept)
  const partLine = (v) => Math.max(szPx(ownSz(v)), Array.isArray(v) ? (v[1] == null ? linePx(tb.insideH) : szPx(v[1])) : 0);
  for (const { c } of resolved) (c.vmTops || []).forEach((v, k) => { const px = partLine(v); if (px > 0 && k + 1 < c.rowspan) rowLine.set(c.row + k + 1, Math.max(rowLine.get(c.row + k + 1) ?? 0, px)); });
  // The widest top line a row's cells set for themselves, the hidden lower parts of merged cells too, without a wider line
  // from the row above: what a row starting a page leaves room for (ownRoom below). Word's prints of eight generated
  // tables, the row beside merged cells: 3pt lower for a 3pt top line on a merged cell's lower part, none without.)
  const rowOwn = new Map();
  const ownAt = (row, px) => rowOwn.set(row, Math.max(rowOwn.get(row) ?? 0, px));
  for (const { c, edge, ...r } of resolved) {
    if (!slot(c)) ownAt(c.row, 'ownTop' in r ? linePx(r.ownTop) : linePx(edge.top));
    (c.vmTops || []).forEach((v, k) => { if (ownSz(v) > 0 && k + 1 < c.rowspan) ownAt(c.row + k + 1, szPx(ownSz(v))); });
  }
  const out = [];
  // Every cell of a row starts its text at one depth: the most that any of them takes for its own top line and top margin
  // together (tblrow-word's rowline tables, Word's prints: a 3pt line over one cell and 0.5pt over the three-line cell
  // beside it, both cells' text 3pt down, the row 4px taller than 0.5pt gave it; 4pt top margin on the 0.5pt cell only,
  // both 4.5pt down; on the 3pt cell only, both 7pt down. Sample S091's middle column, with no margin of its own, sits
  // 80tw down like the cell beside it.) Each cell's own first; the row's largest set on all of them after the loop.
  // (Top and bottom to the nearest 64th of a pixel, the step the browser keeps lengths in: it cuts them down to one, and
  // 0.667px for a half-point line was 0.656 in every row. props.js spacePt.)
  const step = (v) => +(Math.round(v * 64) / 64).toFixed(6);
  const TOP = '--odx-pt:@';
  const tops = []; // [{ first (its row), slot, top (px, with css: a top line drawn as a CSS border), own (px: at a page's top, without a wider line from the row above), bob (px: its own bottom line), at (index in out) }]
  const apart = spaced ? spacedLayout(tb, cells, nCols, spacing, linePx) : null;
  const BOT = '--odx-pb:@';
  const bots = []; // [{ at, row (its last), px }]: the bottoms of cells set apart
  for (const { c, lastRow, lastCol, edge, shading, rPr, cellPad, vAlign, dir, ...more } of resolved) {
    if (apart) {
      const s = apart.cell(c, lastRow, edge, shading, cellPad, slot(c));
      tops.push({ slot: slot(c), top: s.top, css: 0, own: s.own, bob: 0, at: out.length, first: c.row });
      // (Its bottom: the most any cell ending in its row takes, as the top, below: Word's print of a row of 0.5pt boxes
      // and one of 3pt, the next row 2.5pt lower for the 3pt cell's bottom line under a two-line cell beside it.)
      bots.push({ at: out.length, row: c.row + c.rowspan - 1, px: slot(c) ? 0 : s.bottom });
      const css = [...s.css, TOP, BOT];
      if (vAlign) css.push(`vertical-align:${vAlign}`);
      if (dir) css.push(`writing-mode:${dir}`);
      const r = rPrToCss(rPr, theme);
      if (r) css.push(r);
      out.push(css.join(';'));
      continue;
    }
    // Plain lines are drawn as inset shadows rather than CSS borders: browsers
    // round border widths up to a whole pixel, which made every row of a
    // hairline table taller than in Word. Shared edges are drawn half by each
    // cell; the padding grows by the line's true width so rows measure as in Word.
    const css = [];
    const shadows = [];
    const grow = { top: 0, bottom: 0, left: 0, right: 0 };
    let cssTop = 0;
    const outer = { top: c.row === 0, bottom: lastRow, left: c.col === 0, right: lastCol };
    // A line between two rows is all the lower row's in Word: its top border pushes its text down, and the upper row ends
    // where the line starts (sample S109's 1.5pt rule under the funding table's header row). Side lines are shared half and half.
    const below = !lastRow && resolved.some((n) => n.c.row === c.row + c.rowspan && overlaps(n.c.col, n.c.col + n.c.colspan, c.col, c.col + c.colspan) && drawn(n.edge.top));
    const DIR = { top: [0, 1], bottom: [0, -1], left: [1, 0], right: [-1, 0] };
    const r3 = (v) => +v.toFixed(3);
    // Compound lines (double, triple, thick-thin) drawn by pictures behind the cell (cellLines), each at Word's width and
    // where Word puts it: a line between rows the lower row's, as above; a line between cells the right-hand one's, from
    // the grid line in (bdr3-word's tables: each cell's text still half the line's width in from it, as with CSS's).
    const nearBy = (pred) => { for (let k = c.row - 1; k <= c.row + c.rowspan; k++) for (const n of byRow.get(k) || []) if (n.c !== c && pred(n.c)) return n; return null; };
    const rightOf = !lastCol && nearBy((m) => m.col === c.col + c.colspan && overlaps(m.row, m.row + m.rowspan, c.row, c.row + c.rowspan));
    const leftAt = (row) => nearBy((m) => m.col + m.colspan === c.col && m.row + (row ? m.rowspan : 0) === c.row + (row ? c.rowspan : 0));
    const aboveAt = (end) => nearBy((m) => m.row + m.rowspan === c.row && (end ? m.col + m.colspan === c.col + c.colspan : m.col === c.col));
    const compound = Object.fromEntries(['top', 'bottom', 'left', 'right'].map((s) => [s, compoundSide(edge[s])]));
    const lt = leftAt(false), lb = leftAt(true), au = aboveAt(false), ar = aboveAt(true);
    const pic = cellLines(
      { top: compound.top, bottom: below ? null : compound.bottom, left: compound.left, right: rightOf ? null : compound.right },
      { tl: lt && compoundSide(lt.edge.top), bl: lt && lb && compoundSide(lb.edge.bottom), tu: au && compoundSide(au.edge.left), ru: ar && compoundSide(ar.edge.right) },
    );
    const sideGrow = { left: 0, right: 0 };
    const sideHalf = { left: 0, right: 0 }; // half the width of the solid line on that side (px)
    const broken = []; // background layers of dotted and dashed lines over and under the cell
    for (const side of ['top', 'bottom', 'left', 'right']) {
      const b = edge[side];
      const cb = compound[side];
      if (cb) {
        css.push(`border-${side}:none`);
        if (side === 'left' || side === 'right') sideGrow[side] = cb.px / 2;
        else if (side === 'bottom' && below) css.push(`--odx-bdb:${r3(cb.px)}px`);
        else grow[side] = cb.px + (b.space > 0 ? (b.space * 4) / 3 : 0);
        continue;
      }
      const solid = b && b.val && !['nil', 'none'].includes(b.val) && borderCss(b).includes(' solid ');
      // A dotted or dashed line over or under the cell: the room a solid one takes, drawn as a background (brokenLine).
      if (!solid && (side === 'top' || side === 'bottom') && brokenLine(b, side, 1)) {
        css.push(`border-${side}:none`);
        const w = (Math.max(0.25, b.sz / 8) * 4) / 3;
        if (side === 'bottom' && below) { css.push(`--odx-bdb:${r3(w)}px`); continue; }
        const share = outer[side] || side === 'top' ? 1 : 0.5;
        broken.push(brokenLine(b, side, w * share));
        grow[side] = w * share + (b.space > 0 ? (b.space * 4) / 3 : 0);
        continue;
      }
      if (!solid) {
        css.push(`border-${side}:${b ? borderCss(b) : 'none'}`);
        if (side === 'top' && drawn(b)) cssTop = linePx(b); // (a CSS border: its room is in the box already)
        if ((side === 'top' || side === 'bottom') && drawn(b) && b.space > 0) grow[side] += (b.space * 4) / 3;
        continue;
      }
      css.push(`border-${side}:none`);
      const pt = Math.max(0.25, b.sz / 8);
      if (side === 'bottom' && below) { css.push(`--odx-bdb:${+(Math.max(0.25, b.sz / 8) * 4 / 3).toFixed(3)}px`); continue; } // a row at a page's foot still needs room for its line
      const share = outer[side] || side === 'top' ? 1 : 0.5;
      const px = (Math.max(pt * 4 / 3, 1) * share).toFixed(3); // drawn at least 1px wide in total
      const [x, y] = DIR[side];
      // (On paper a line under a pixel wide is drawn at its own width, Word's half point 0.67px, not the screen's whole
      // pixel: --odx-hair is 1px on screen and 0px in print, editor.css.)
      const thin = (pt * 4) / 3 < 1 ? `max(${((pt * 4) / 3 * share).toFixed(3)}px, calc(var(--odx-hair, 1px) * ${share}))` : null;
      const off = (d) => (thin && d ? `calc(${d} * ${thin})` : `${d * px}px`);
      // (And on screen that whole pixel carries only the line's own ink: a half-point line at two thirds of its colour,
      // as light as Word draws it. In full black it was half as heavy again as Word's, a table's grid dark beside Word's
      // grey one at any zoom. In print --odx-hairink is 100%: the line its own width, in its own colour.)
      const color = b.color && b.color !== 'auto' ? '#' + b.color : '#000';
      const ink = thin ? `color-mix(in srgb, ${color} var(--odx-hairink, ${Math.round((pt * 4) / 3 * 100)}%), transparent)` : color;
      shadows.push(`inset ${off(x)} ${off(y)} 0 0 ${ink}`);
      if (thin && side === 'top') css.push('--odx-hairtop:1'); // (for the table's line at a page break, pages.js breakRule)
      grow[side] = (pt * 4) / 3 * share;
      if (side === 'left' || side === 'right') sideHalf[side] = (pt * 4) / 3 / 2;
      // A border's space (w:space, points) lies between it and the cell's text in Word (doc 01's 2pt double frame: the
      // nested table 2.7px lower than ours).
      if ((side === 'top' || side === 'bottom') && b.space > 0) grow[side] += (b.space * 4) / 3;
    }
    if (shadows.length) css.push(`box-shadow:${shadows.join(',')}`);
    if (pic) css.push(`--odx-lines:${pic.lines}`);
    if (broken.length) css.push(`--odx-dash:${broken.map((l) => l.dash).join(',')}`);
    const bgs = [...broken, ...(pic ? pic.layers : [])];
    if (bgs.length) css.push(`background-image:${bgs.map((l) => l.image).join(',')};background-position:${bgs.map((l) => l.pos).join(',')};background-size:${bgs.map((l) => l.size).join(',')};background-repeat:${bgs.map((l) => l.repeat).join(',')}`);
    if (shading) css.push(`background-color:${shading}`);
    if (vAlign) css.push(`vertical-align:${vAlign}`);
    if (dir) css.push(`writing-mode:${dir}`);
    // (The room such a line takes over the cell's own comes out of the cell's top margin first: Word's prints of 30-row
    // tables with 4pt top margins, a 1pt bottom line over a 0.25pt top one, the rows no further apart for it; with no top
    // margin, a 2.25pt line over a 0.75pt one, 3px a row.)
    const margin = Math.max(0, cellPad.top ?? 0);
    // (Only over a top line the cell draws itself: with none of its own the line from above counts in full, margin or
    // not, as it did.)
    if (drawn(more.ownTop)) grow.top -= Math.min(Math.max(0, linePx(edge.top) - linePx(more.ownTop)), margin, grow.top);
    // The room over the cell's text that is the cell's own: its top margin and its own top line, without what a wider
    // line from the row above adds. A row going on at the next page's top starts under that much only (pages.js
    // splitRow): Word's prints of 12 generated tables, a row of 40 lines broken across two pages: under a top line of
    // its own, 1 to 3pt, the text starts that much down the second page; under none, the line above being the upper
    // row's bottom line, at the page's top.
    const ownRoom = Math.max('ownTop' in more ? (drawn(more.ownTop) ? linePx(more.ownTop) : 0) : grow.top, rowOwn.get(c.row) ?? 0);
    // A cell's text keeps clear of the lines at its sides: it starts and ends its side margin in from the cell's edge, or
    // half the line's width where that is more (the line lies half on each side of the edge). Word's prints of 80
    // generated documents, side margins of 0 to 108 twips against lines of 0.5 to 6pt, the table at the margin and
    // centred: with no margin, text 0.33px in from a half-point line and 4px from a 6pt one; a sample's table with no
    // side margins held a third of a pixel more a side than Word's and kept a word on a line that Word wraps.
    // (In a document of Word 2010's compatibility or before, w:compatibilityMode under 15: the text starts at its margin
    // from the cell's edge whatever the line there, and ends the larger of its margin and the whole line at its right in
    // from its edge. Word's prints of tblcompat-word's tables, lines of 0.5 to 6pt, margins of none and 108tw: sample
    // 1113's form tables 3px right of Word's, a word on a line wrapped early.)
    const old = compatMode < 15;
    const pad = (side) => (side === 'left' || side === 'right' ? (old ? (side === 'left' ? cellPad.left ?? 7 : Math.max(cellPad.right ?? 7, sideHalf.right * 2)) : Math.max(cellPad[side] ?? 7, sideHalf[side])) : (cellPad[side] ?? 0) + grow[side]);
    if (cellPad.left != null || sideGrow.left || sideHalf.left > 7 || old) css.push(`padding-left:${r3(pad('left') + sideGrow.left)}px`);
    if (cellPad.right != null || sideGrow.right || sideHalf.right > 7 || old) css.push(`padding-right:${r3(pad('right') + sideGrow.right)}px`);
    tops.push({ slot: slot(c), top: pad('top') + cssTop, css: cssTop, own: (cellPad.top ?? 0) + ownRoom + cssTop, bob: more.ownBottom && drawn(edge.bottom) ? linePx(edge.bottom) : 0, at: out.length, first: c.row });
    css.push(TOP); // (the row's text band: below)
    css.push(`--odx-pb:${step(pad('bottom'))}px;padding-bottom:${step(pad('bottom'))}px`);
    const r = rPrToCss({ ...rPr, bold: null, italic: null }, theme);
    if (r) css.push(r);
    const tg = toggleCss(rPr, 'table');
    if (tg) css.push(tg);
    out.push(css.join(';'));
  }
  // The row's band: the most any of its cells takes for its top line and margin. (And the widest line over the row, the
  // hidden lower parts of a merged cell's too: rowLine.)
  const band = new Map(rowLine);
  const bandOwn = new Map();
  const tbb = linePx(tb.bottom);
  for (const t of tops) {
    if (t.slot) continue;
    band.set(t.first, Math.max(band.get(t.first) ?? 0, t.top));
    bandOwn.set(t.first, Math.max(bandOwn.get(t.first) ?? 0, t.own));
  }
  for (const t of tops) {
    // (Less a top line drawn as a CSS border, dotted or dashed: its room is in the cell's box. Counted again in the padding,
    // a sample's rows under dotted lines came out 0.67px taller each.)
    const top = step(Math.max(0, (band.get(t.first) ?? t.top) - t.css));
    const own = step(Math.max(0, Math.max(bandOwn.get(t.first) ?? t.own, rowOwn.get(t.first) ?? 0) - t.css));
    // pagination adds to --odx-pt; --odx-ptc: what a row starting a page leaves room for (pages.js)
    // (--odx-tl, --odx-bob: the row's widest top line and the cell's own bottom line, a row at a page's foot: pages.js.)
    const tl = rowLine.get(t.first) ?? 0;
    // (--odx-bt: that CSS top line's width, which a minimum row height leaves out in Word as it does a line drawn as a
    // shadow: the browser counts the border in the cell's height, so it is added to it, editor.css. Sample 1113's
    // chemical tables, rows of 150tw under dotted lines: 10px where Word's are 11px, its last pages two pages late.)
    // (--odx-tbb: the table's bottom line, which Word draws under a row's part left at a page's foot: pages.js.)
    out[t.at] = out[t.at].replace(TOP, `--odx-pt:${top}px;padding-top:${top}px${own < top - 0.01 ? `;--odx-ptc:${own}px` : ''}${tl > 0.01 ? `;--odx-tl:${step(tl)}px` : ''}${t.bob > 0.01 ? `;--odx-bob:${step(t.bob)}px` : ''}${t.css > 0.01 ? `;--odx-bt:${step(t.css)}px` : ''}${tbb > 0.01 ? `;--odx-tbb:${step(tbb)}px` : ''}`);
  }
  if (bots.length) {
    const most = new Map();
    for (const b of bots) most.set(b.row, Math.max(most.get(b.row) ?? 0, b.px));
    for (const b of bots) { const px = step(b.px ? most.get(b.row) : 0); out[b.at] = out[b.at].replace(BOT, `--odx-pb:${px}px;padding-bottom:${px}px`); }
  }
  return { styleId, css: out };
}
