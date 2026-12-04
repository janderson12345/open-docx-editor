// Open/save a .docx as a ProseMirror document. A DocxSession keeps the
// original package so every part we don't edit is written back unchanged.
import { Node } from 'prosemirror-model';
import { DocxPackage } from './package.js';
import { REL_TYPES, NS, kids, parseXml, serializeXml, esc, missingDecls, startTag, startTags, tagAttr as attrOf, setTagAttr, elementText } from './xml.js';
import { readDocument, readStory } from './reader.js';
import { writeDocument, writeStory, writeBlocks, rootPrefixes, chunkSig } from './writer.js';
import { chunkKind } from './altchunk.js';
import { BindingStore, applyBindings } from './databind.js';
import { syncBound } from '../editor/bindings.js';
import { readStyles, readTheme, readNumbering, stylesToCss, styleMenu, listLevel, listCounter, resolveStyle, resolveTableStyle } from './styles.js';
import { readComments, writeComments } from './comments.js';
import { loadNotes, saveNotes } from './notes.js';
import { chartSvg } from './chart.js';
import { readChart, workbookRel, updateWorkbook } from './chartedit.js';
import { shapesSvg, diagramSvg, unmeasured, outlineWidth } from './shapes.js';
import { redrawLater } from '../editor/svgfonts.js';
import { PRESETS } from './presets.js';
import { fontAlts, fontFallbacks } from './fonts.js';
import { setFontAlts, setFontFallbacks, themeFace } from './props.js';
import { setThemeColors } from './texteffects.js';
import { wordArtRPr } from './wordart.js';

// A run property and the one sharing its font slot with it (props.js readRPr).
const SLOT = { font: 'themeFont', themeFont: 'font', fontCs: 'themeFontCs', themeFontCs: 'fontCs' };
import { isEmf, emfToSvg } from './emf.js';
import { isTiff, tiffToPng } from './tiff.js';
import { readProtection, withProtection, withoutEnforcement, checkPassword, lockedStyles, markedFinal, withoutFinal } from './protect.js';
import { blankDocxBytes, bulletAbstract, decimalAbstract, abstractFor } from './template.js';
import { schema } from '../editor/schema.js';
import { TWIPS_PER_PX, emuToPx, pxToEmu, twipsToPx } from './units.js';

// A text box's text (its opening tag, then its contents).
const TXBX = /(<w:txbxContent\b[^>]*?(?<!\/)>)([\s\S]*?)<\/w:txbxContent>/g;

// A drawing's wp:extent: [its tag's text, cx, cy] (EMU, as written) and the tag `t` (xml.js startTag), or null.
function extentOf(xml) {
  const t = startTag(xml, 'wp:extent');
  const cx = t && attrOf(t.tag, 'cx'), cy = t && attrOf(t.tag, 'cy');
  if (!/^\d+$/.test(cx || '') || !/^\d+$/.test(cy || '')) return null;
  const out = [t.tag, cx, cy]; // (as the regex match it replaces: its text, then cx and cy)
  out.t = t;
  return out;
}
// The XML with a tag `t` (startTag) given cx and cy.
const setSize = (xml, t, cx, cy) => xml.slice(0, t.at) + setTagAttr(setTagAttr(t.tag, 'cx', String(cx)), 'cy', String(cy)) + xml.slice(t.end);
// An a:xfrm right after a tag (only space between).
const XFRM_NEXT = /\s*<a:xfrm(?=[\s/>])/y;

export class DocxSession {
  /**
   * @param {ArrayBuffer|Uint8Array} bytes
   * @param {{ imageUrl?: (bytes: Uint8Array, mime: string) => string }} opts
   */
  constructor(bytes, opts = {}) {
    this.pkg = DocxPackage.fromBytes(bytes);
    this.opts = opts;
    setFontAlts(fontAlts(this.pkg)); // (before the styles: their fonts' stacks and line heights use the stand-ins)
    setFontFallbacks(fontFallbacks(this.pkg));
    this.theme = readTheme(this.pkg);
    setThemeColors(this.theme.colors); // (for runs' text effects in theme colours: texteffects.js)
    this.styles = readStyles(this.pkg);
    // The document language (styles.xml docDefaults), so screen readers pronounce it correctly.
    this.lang = (/<w:rPrDefault>[\s\S]*?<w:lang\b[^>]*w:val="([^"]+)"/.exec(this.pkg.text("word/styles.xml") || "") || [])[1] || null;
    // Word version the layout follows (15 = Word 2013+); older modes lay some things out differently.
    const settings = this.pkg.partByType(REL_TYPES.settings);
    // (Tag by tag, xml.js startTag: a regex reading its two attributes took seconds on a crafted settings part.)
    let mode = null;
    let tableSizes = false;
    for (const t of startTags(settings ? this.pkg.text(settings) || '' : '', 'w:compatSetting')) {
      const name = attrOf(t.tag, 'w:name'), val = attrOf(t.tag, 'w:val') || '';
      if (name === 'compatibilityMode' && mode == null && /^\d+$/.test(val)) mode = Number(val);
      else if (name === 'overrideTableStyleFontSizeAndJustification') tableSizes = !/^(?:0|false|off)$/.test(val);
    }
    this.compatMode = mode ?? 12;
    // A cell's font size by Word 2010's rule or older (styles.js tableStylesCss): the layout of those versions, unless
    // the document asks for the newer rule (w:compatSetting overrideTableStyleFontSizeAndJustification).
    this.oldTableSizes = this.compatMode < 15 && !tableSizes;
    // The compatibility rules it names (w:compat's children, by their names: splitPgBreakAndParaMark...), each a
    // Word version's layout the document asks for; the layout follows those it knows (docs/LAYOUT.md).
    const compat = settings && /<w:compat>([\s\S]*?)<\/w:compat>/.exec(this.pkg.text(settings) || '')?.[1];
    this.compat = new Set(compat ? [...compat.matchAll(/<w:(\w+)\b([^>]*)\/?>/g)].filter(([, n, a]) => n !== 'compatSetting' && !/w:val="(?:0|false|off)"/.test(a)).map(([, n]) => n) : []);
    // Word hyphenates the document's words at line ends (w:autoHyphenation; a paragraph's suppressAutoHyphens stops it).
    // (Settings read by their start tags, startTag: a regular expression's [^>]* over a long comment of unclosed tags
    // went back over it once for each.)
    const setXml = (settings && this.pkg.text(settings)) || '';
    this.autoHyphenation = settingOn(setXml, 'w:autoHyphenation');
    // Word updates the document's fields as it opens it (w:updateFields: a generated document's empty table of contents
    // is filled in): editor toc.js tocOnOpen.
    this.updateFieldsOnOpen = settingOn(setXml, 'w:updateFields');
    this.doNotHyphenateCaps = settingOn(setXml, 'w:doNotHyphenateCaps');
    // The hyphenation zone (twips; 0.25in when not given): a word is hyphenated only where wrapping it whole would leave
    // more room than this at the line's end. Word follows it in a document of Word 2010's layout or older (compatibility
    // mode 14 and under); from Word 2013's on it has none, hyphenating wherever a part fits. And the most lines in a row
    // that may end in a hyphen (w:consecutiveHyphenLimit; 0, none given, is no limit).
    const hz = settingNum(setXml, 'w:hyphenationZone');
    this.hyphenationZone = this.compatMode <= 14 ? (hz ?? 360) : 0;
    this.consecutiveHyphenLimit = settingNum(setXml, 'w:consecutiveHyphenLimit') ?? 0;
    // Track Changes on when the document was saved (the editor updates this as it's toggled).
    this.settingsPath = settings;
    this.trackRevisions = this._trackRevisions0 = settingOn(setXml, 'w:trackRevisions');
    const dts = settings && /<w:defaultTabStop\b[^>]*w:val="(\d+)"/.exec(this.pkg.text(settings) || '');
    this.defaultTabStop = dts ? Number(dts[1]) : 720;
    this.numbering = readNumbering(this.pkg);
    this.pictureBullets = this.picBullets(); // (the session's, not numbering's: numbering is read again as lists are added)
    this.originalXml = this.pkg.text(this.pkg.mainPath);
    this._resolvers = {
      resolveImage: (rId, crop) => {
        const m = this.pkg.media(rId);
        return m && opts.imageUrl ? (crop ? croppedUrl(...shown(m.bytes, m.mime), crop) : opts.imageUrl(...shown(m.bytes, m.mime))) : null;
      },
      resolveLink: (rId) => {
        const rel = this.pkg.relById(rId);
        return rel && rel.external ? rel.rawTarget : null;
      },
      resolveChart: (rId, w, h) => this.chartUrl(this.pkg.relById(rId), w, h),
      resolveShape: (el, w, h, pad, colW) => this.shapeUrl(el, (rId) => this.pkg.relById(rId), w, h, pad, colW),
      padShapes: true,
      compatMode: this.compatMode,
      resolveChunk: (rId) => this.chunkPart(rId),
      chunkList: (kind) => this.chunkList(kind),
      styleId: (id) => this.builtInId(id),
    };
    // (Lists imported content needs are added to numbering.xml as it's read; the part as it was is put back after, the
    // lists kept for showing them, and written into it only by a save that writes them: save().)
    const numPath = this.pkg.partByType(REL_TYPES.numbering);
    const numBytes = numPath && this.pkg.files[numPath];
    // Content controls bound to custom XML show their nodes' values, as Word shows them on opening (databind.js).
    this.bindings = new BindingStore(this.pkg);
    const dom = parseXml(this.originalXml);
    applyBindings(dom, this.bindings);
    const json = readDocument(dom, this._resolvers);
    if (this._chunkNums && numBytes) {
      this._chunkNumbering = { path: numPath, bytes: this.pkg.files[numPath], ids: this._chunkNums };
      this.pkg.files[numPath] = numBytes;
    }
    this.doc = Node.fromJSON(schema, json);
    // Imported content as it was read: a save writes its w:altChunk back while its blocks are still so (writer.js).
    this.doc.descendants((n) => {
      const c = n.attrs.chunk;
      if (c) (c.sigs ||= []).push(chunkSig(n));
      return n.isBlock && !n.isTextblock;
    });
    this.comments = readComments(this.pkg);
    this.notes = loadNotes(this.pkg);
    // Notes nothing referred to when the document opened are not the editor's to prune: a save keeps them as they were.
    const refs = noteRefs(this.doc);
    for (const kind of ['footnote', 'endnote']) for (const n of this.notes[kind].values()) if (!refs[kind].has(n.id)) n.orphan = true;
    this.commentsDirty = false;
  }

  /**
   * Picture bullets (w:numPicBullet): id -> an SVG data URL of the picture at the bullet's size (points), which a list
   * label shows as its content, on the baseline as in Word. (A data URL, so it sizes itself, and prints.)
   */
  picBullets() {
    const out = new Map();
    const path = this.pkg.partByType(REL_TYPES.numbering);
    const doc = path && this.pkg.xml(path);
    if (!doc) return out;
    const rels = this.pkg.readRels(path);
    // (From the parsed part, each bullet's own XML: a pattern over the whole part was slow on a crafted one.)
    for (const el of kids(doc.documentElement, 'numPicBullet')) {
      const xml = serializeXml(el);
      const num = el.getAttributeNS(NS.w, 'numPicBulletId');
      const id = /<v:imagedata\b[^>]*r:id="([^"]+)"/.exec(xml)?.[1] || /<a:blip\b[^>]*r:embed="([^"]+)"/.exec(xml)?.[1];
      const rel = id && rels.find((r) => r.id === id);
      const raw = rel && !rel.external && this.pkg.files[rel.target];
      // (A bullet is a small picture: one over 512 KB is left out, the level's own bullet character shown instead.)
      if (!/^\d+$/.test(num || '') || !raw || raw.length > 512 * 1024) continue;
      // Its size: the VML shape's style (points), or the drawing's extent (EMU); else 9pt, Word's default. At most 72pt.
      const pt = (k) => Number(new RegExp(`${k}:([\\d.]+)pt`).exec(xml)?.[1]);
      const ext = extentOf(xml);
      const fit = (v) => Math.min(72, Math.max(1, v || 9));
      const w = fit(pt('width') || (ext ? Number(ext[1]) / 12700 : 9)), h = fit(pt('height') || (ext ? Number(ext[2]) / 12700 : 9));
      const [bytes, mime] = shown(raw, /\.jpe?g$/i.test(rel.target) ? 'image/jpeg' : /\.gif$/i.test(rel.target) ? 'image/gif' : 'image/png');
      let bin = '';
      for (let i = 0; i < bytes.length; i += 0x8000) bin += String.fromCharCode(...bytes.subarray(i, i + 0x8000));
      const svg = `<svg xmlns="http://www.w3.org/2000/svg" width="${w}pt" height="${h}pt" viewBox="0 0 ${w} ${h}"><image href="data:${mime};base64,${btoa(bin)}" width="${w}" height="${h}" preserveAspectRatio="none"/></svg>`;
      out.set(num, 'data:image/svg+xml;base64,' + btoa(svg));
    }
    return out;
  }

  /** The picture bullets as CSS, one rule each, which list paragraphs take by class (pararules.js). */
  picBulletCss(scope) {
    return [...this.pictureBullets].map(([id, url]) => `${scope} p.odx-pb-${id}{--odx-picbullet:url("${url}")}`).join('\n');
  }

  /** A chart part drawn as an SVG data URL (null if it can't be drawn). */
  chartUrl(rel, width, height) {
    const xml = rel && !rel.external && this.pkg.text(rel.target);
    return xml ? this.chartUrlFromXml(xml, width, height) : null;
  }

  /** The chart part a body drawing shows: { path, xml } (an edited chart's XML is the node's own, chartedit.js). */
  chartPart(drawingXml) {
    const id = /<c:chart\b[^>]*r:id="([^"]+)"/.exec(drawingXml || '')?.[1];
    const rel = id && this.pkg.relById(id);
    // (As opened, though a save has since written an edit into it: an undone edit's chart shows the old data.)
    return rel && !rel.external && this.pkg.has(rel.target) ? { path: rel.target, xml: this._chartOrig?.get(rel.target)?.xml ?? this.pkg.text(rel.target) } : null;
  }

  /** Chart XML drawn as an SVG data URL (null if it can't be drawn). */
  chartUrlFromXml(xml, width, height) {
    try {
      const svg = chartSvg(xml, { width, height, font: this.theme.minor, colors: this.theme.colors });
      return svg && 'data:image/svg+xml;charset=utf-8,' + encodeURIComponent(svg);
    } catch {
      return null;
    }
  }

  /** Shapes and groups drawn as an SVG data URL; their pictures are inlined as data URLs. */
  shapeUrl(drawing, relOf, width, height, pad = 0, colW = 0) {
    unmeasured(); // (a drawing before that stopped part way)
    const out = this._shapeUrl(drawing, relOf, width, height, pad, colW);
    // Text measured in a fallback while the stand-in font was still loading: drawn again once it has, on the page only.
    const fonts = unmeasured();
    const src = typeof out === 'string' ? out : out?.src;
    if (fonts && src) {
      const tall = (o) => (o && typeof o === 'object' ? o.height : height);
      const wide = (o) => (o && typeof o === 'object' && o.width != null ? o.width : width);
      redrawLater(src, fonts, tall(out), () => { const again = this._shapeUrl(drawing, relOf, width, height, pad, colW); unmeasured(); return again && { src: typeof again === 'string' ? again : again.src, height: tall(again), width: wide(again) }; }, wide(out));
    }
    return out;
  }

  _shapeUrl(drawing, relOf, width, height, pad, colW = 0) {
    this._dataUrls ||= new Map();
    const image = (rId) => {
      const rel = rId && relOf(rId);
      if (!rel || rel.external) return null;
      if (!this._dataUrls.has(rel.target)) {
        const bytes = this.pkg.files[rel.target];
        const [b, mime] = bytes ? shown(bytes, /\.jpe?g$/i.test(rel.target) ? 'image/jpeg' : /\.gif$/i.test(rel.target) ? 'image/gif' : 'image/png') : [];
        this._dataUrls.set(rel.target, b ? `data:${mime};base64,${base64(b)}` : null);
      }
      return this._dataUrls.get(rel.target);
    };
    try {
      // Text box paragraphs take their style's (and the document defaults') formatting, as in the body.
      const para = (id) => {
        const sid = id || this.styles.defaultParagraph;
        const st = sid ? resolveStyle(this.styles.styles, sid) : { pPr: {}, rPr: {} };
        const rPr = { ...this.styles.defaults.rPr, ...st.rPr };
        // (The style's font, named or the theme's, over the defaults' whichever way each gives it.)
        const named = st.rPr.font || st.rPr.themeFont ? st.rPr : rPr;
        const font = named.font || (named.themeFont && themeFace(this.theme, named.themeFont)) || this.theme.minor;
        return { pPr: { ...this.styles.defaults.pPr, ...st.pPr }, rPr, font, own: st.pPr }; // (own: the style's alone, for a table style to go under)
      };
      const char = (id) => (id ? resolveStyle(this.styles.styles, id).rPr : {});
      // Tables in text boxes: their style's borders, cell margins and paragraph settings (the default table style when
      // they name none).
      const tableStyle = (id) => { const sid = id || this.styles.defaultTable; return (sid && resolveTableStyle(this.styles.styles, sid)) || null; };
      // (Lists in its text boxes: their levels, and their labels counted in the drawing's own order.)
      const listLevelOf = (numId, ilvl) => listLevel(this.numbering, numId, ilvl);
      const sctx = { image, colors: this.theme.colors, font: this.theme.minor, para, char, theme: this.theme, tableStyle, normal: this.styles.defaultParagraph, colW, listLevel: listLevelOf, listLabel: listCounter(this.numbering) };
      // SmartArt: the drawing Word saves beside the diagram's data (its data part's dsp:dataModelExt names it).
      const ids = [...drawing.getElementsByTagName('*')].find((n) => n.localName === 'relIds');
      if (ids) {
        const dm = relOf(ids.getAttributeNS(NS.r, 'dm'));
        const data = dm && !dm.external && this.pkg.text(dm.target);
        const ext = data && /<dsp:dataModelExt\b[^>]*\brelId="([^"]+)"/.exec(data)?.[1];
        const part = ext && relOf(ext);
        const xml = part && !part.external && this.pkg.text(part.target);
        const svg = xml && diagramSvg(parseXml(xml).documentElement, sctx, width, height);
        return svg && 'data:image/svg+xml;charset=utf-8,' + encodeURIComponent(svg);
      }
      const svg = shapesSvg(drawing, sctx, width, height, pad);
      const src = svg && 'data:image/svg+xml;charset=utf-8,' + encodeURIComponent(svg);
      // (A text box grown to fit its text: its new height too; WordArt's box made as wide as its text or the column: its
      // new width.)
      if (src && sctx.widenedTo) return { src, height: sctx.grownTo || height, width: sctx.widenedTo };
      return src && sctx.grownTo ? { src, height: sctx.grownTo } : src;
    } catch {
      return null;
    }
  }

  static blank(opts) {
    return new DocxSession(blankDocxBytes(), opts);
  }

  /**
   * Word's own definitions of built-in styles `ids` (TOCHeading, TOC1-TOC9) added to styles.xml where the document lacks
   * them, as Word adds them when it first uses them. True when any was added (the styles are read again).
   */
  addBuiltInStyles(ids) {
    const path = this.pkg.partByType(REL_TYPES.styles);
    const xml = path && this.pkg.text(path);
    if (!xml) return false;
    // (Not one the document has under its own id: Spanish Word's "TtuloTDC" is its TOC Heading.)
    const add = ids.filter((id) => BUILT_IN[id] && !this.styles.styles.has(this.builtInId(id)))
      .map((id) => BUILT_IN[id].replace(/(<w:basedOn w:val=")([^"]+)/, (_, a, base) => a + this.builtInId(base)));
    if (!add.length) return false;
    this.pkg.setText(path, xml.replace(/<\/w:styles>\s*$/, `${add.join('')}</w:styles>`));
    this._restyled();
    this.onAddDefinitions?.(add.map((x) => ({ kind: 'style', id: /w:styleId="([^"]*)"/.exec(x)[1], xml: x }))); // (shared: src/collab.js)
    return true;
  }

  /** The styles read again after styles.xml changed (what was worked out from the old ones dropped). */
  _restyled() {
    this.styles = readStyles(this.pkg);
    this._styleCache?.clear();
  }

  /**
   * Style and numbering definitions another editor of a shared document added or changed (src/collab.js): each
   * { kind: 'style' | 'abstractNum' | 'num', id, xml }, its element's XML. One with the same id here is replaced (so
   * every editor ends with the room's); the others are added where Word keeps them.
   */
  addSharedDefinitions(defs) {
    const merge = (path, list, before) => {
      if (!list.length) return;
      const doc = this.pkg.xml(path);
      const root = doc.documentElement;
      const idAttr = { style: 'styleId', abstractNum: 'abstractNumId', num: 'numId' };
      for (const d of list) {
        // (From another editor in the room: only the element its key names, with that id, and well-formed; anything
        // else is skipped, so a broken or stray definition can't go into the parts or stop the rest.)
        let src;
        try { src = kids(parseXml(`<x xmlns:w="${NS.w}"${missingDecls(d.xml, ['w'])}>${d.xml}</x>`).documentElement)[0]; } catch { continue; }
        if (!src || src.namespaceURI !== NS.w || src.localName !== d.kind || src.getAttributeNS(NS.w, idAttr[d.kind]) !== String(d.id)) continue;
        const el = doc.importNode(src, true);
        const have = kids(root, d.kind).find((e) => e.getAttributeNS(NS.w, idAttr[d.kind]) === d.id);
        if (have) root.replaceChild(el, have);
        else root.insertBefore(el, (before && kids(root, before)[0]) || null);
      }
      this.pkg.setText(path, serializeXml(doc));
    };
    const styles = defs.filter((d) => d.kind === 'style');
    // (With no styles part, Word's defaults stand in for one, here as in the editor that added them, which added none:
    // addBuiltInStyles.)
    const stylesPath = this.pkg.partByType(REL_TYPES.styles);
    if (styles.length && stylesPath) {
      merge(stylesPath, styles, null);
      this._restyled();
    }
    const lists = defs.filter((d) => d.kind === 'abstractNum' || d.kind === 'num');
    if (lists.length) {
      this._applyChunkNumbering(); // (as in the editor that added them: their ids come after imported content's lists)
      const path = this._numberingPart();
      merge(path, lists.filter((d) => d.kind === 'abstractNum'), 'num'); // (all abstractNum elements before the nums)
      merge(path, lists.filter((d) => d.kind === 'num'), null);
      this.numbering = readNumbering(this.pkg);
    }
  }

  /**
   * The document's own id for one of Word's built-in styles, by its English id (Heading1, Title, TOC1, TOCHeading):
   * Word keeps a built-in style's English name (w:name "heading 1") whatever the language, but its id is the local one
   * ("Ttulo1" in Spanish Word, "Kop1" in Dutch). The id itself when the document has it, or has no such style.
   */
  builtInId(id) {
    if (!id || this.styles.styles.has(id)) return id;
    const name = builtInName(id);
    if (!name) return id;
    for (const [sid, st] of this.styles.styles) if ((st.name || '').toLowerCase() === name) return sid;
    return id;
  }

  /** CSS rules for the document's styles, scoped under `scope`. */
  css(scope) {
    return stylesToCss(scope, this.styles, this.theme);
  }

  styleMenu() {
    const used = new Set();
    this.doc.descendants((n) => { if (n.type.name === 'paragraph' && n.attrs.styleId) used.add(n.attrs.styleId); return n.type.name !== 'paragraph'; });
    return styleMenu(this.styles, used);
  }

  /** Page geometry in px (96 dpi) from the final section. */
  page() {
    const s = this.doc.attrs.sectPr || '';
    const num = (tag, name, d) => {
      const v = tagAttr(s, tag, name);
      return v != null && /^-?\d+$/.test(v) ? twipsToPx(v) : d;
    };
    const g = this.gutter(s);
    return {
      width: num('pgSz', 'w', 816),
      height: num('pgSz', 'h', 1056),
      top: num('pgMar', 'top', 96) + g.top,
      right: num('pgMar', 'right', 96),
      bottom: num('pgMar', 'bottom', 96),
      left: num('pgMar', 'left', 96) + g.left,
      firstTop: this.firstSectionTop(),
    };
  }

  /** A section's gutter (px): added to the left margin, or to the top one when settings say gutterAtTop. */
  gutter(sectPr) {
    const v = tagAttr(sectPr || '', 'pgMar', 'gutter');
    const px = v != null && /^\d+$/.test(v) ? twipsToPx(v) : 0;
    if (!px) return { top: 0, left: 0 };
    this._gutterTop ??= !!this.settingsPath && /<w:gutterAtTop(?![^>]*w:val="(?:0|false|off)")/.test(this.pkg.text(this.settingsPath) || '');
    return this._gutterTop ? { top: px, left: 0 } : { top: 0, left: px };
  }

  /** Top margin (px) of the first section, where the first page starts. */
  firstSectionTop() {
    let xml = null;
    this.doc.forEach((node) => {
      if (xml == null) xml = (node.attrs.extra || []).find((e) => e[0] === 'sectPr')?.[1] ?? null;
    });
    const sect = xml ?? this.doc.attrs.sectPr ?? '';
    const v = tagAttr(sect, 'pgMar', 'top');
    return v != null && /^-?\d+$/.test(v) ? Math.abs(Number(v)) / TWIPS_PER_PX + this.gutter(sect).top : null;
  }

  /** A header or footer part as an editor doc (display only for now); targets resolve against the part's own rels. */
  story(rId) {
    this._stories ||= new Map();
    if (this._stories.has(rId)) return this._stories.get(rId);
    const rel = this.pkg.relById(rId);
    const xml = rel && this.pkg.xml(rel.target);
    let doc = null;
    // (Its bound controls showing their values: saved so, as Word saves them.)
    if (xml && applyBindings(xml, this.bindings, rel.target)) (this._dirtyStories ||= new Set()).add(rId);
    if (xml) {
      const rels = this.pkg.readRels(rel.target);
      const relOf = (id) => rels.find((r) => r.id === id);
      doc = Node.fromJSON(schema, readStory(xml, {
        resolveImage: (id, crop) => {
          const r = relOf(id);
          const bytes = r && !r.external && this.pkg.files[r.target];
          const pic = bytes && shown(bytes, /\.jpe?g$/i.test(r.target) ? 'image/jpeg' : /\.svg$/i.test(r.target) ? 'image/svg+xml' : 'image/png');
          return pic && this.opts.imageUrl ? (crop ? croppedUrl(...pic, crop) : this.opts.imageUrl(...pic)) : null;
        },
        resolveLink: (id) => relOf(id)?.rawTarget ?? null,
        resolveChart: (id, w, h) => this.chartUrl(relOf(id), w, h),
        resolveShape: (el, w, h) => this.shapeUrl(el, relOf, w, h),
        compatMode: this.compatMode,
      }));
    }
    this._stories.set(rId, doc);
    return doc;
  }

  /** Page color (w:background) as 'RRGGBB', or null. */
  get pageColor() {
    const m = /<w:background\b[^>]*w:color="([0-9A-Fa-f]{6})"/.exec(this.originalXml);
    return m ? m[1] : null;
  }

  /** Set or (null) remove the page color; Word shows it when settings has w:displayBackgroundShape. */
  setPageColor(hex) {
    let xml = this.originalXml.replace(/<w:background\b[^>]*\/>|<w:background\b[^>]*>[\s\S]*?<\/w:background>/, '');
    if (hex) xml = xml.replace(/(<w:document\b[^>]*>)/, `$1<w:background w:color="${hex}"/>`);
    this.originalXml = xml;
    if (hex && this.settingsPath) {
      const st = this.pkg.text(this.settingsPath);
      if (!/<w:displayBackgroundShape/.test(st)) this.pkg.setText(this.settingsPath, st.replace(/(<w:settings\b[^>]*>)/, '$1<w:displayBackgroundShape/>'));
    }
  }

  /**
   * `doc` (the body, or a header or footer) with its bound controls showing their nodes' values now; the headers and
   * footers read so far are brought up to date too (but `except`, the rId of one being edited). The same doc when
   * nothing differs.
   */
  syncBindings(doc, except = null) {
    if (this.bindings.empty) return doc;
    // (A value changed: the headers and footers not read yet are read now, showing it, so a save writes them so.)
    if (this.bindings.parts.some((p) => p.dirty)) {
      for (const r of this.pkg.readRels(this.pkg.mainPath)) if (/\/(header|footer)$/.test(r.type) && !this._stories?.has(r.id)) this.story(r.id);
    }
    for (const [rId, d] of this._stories || []) {
      if (!d || rId === except) continue;
      const now = syncBound(d, this.bindings);
      if (now !== d) { this._stories.set(rId, now); this._hfCache?.clear(); (this._dirtyStories ||= new Set()).add(rId); this._bindRestory = true; }
    }
    return doc ? syncBound(doc, this.bindings) : doc;
  }

  /** Replace a header or footer's content (saved with the document). */
  setStory(rId, doc) {
    this._stories.set(rId, doc);
    this._hfCache?.clear();
    (this._dirtyStories ||= new Set()).add(rId);
  }

  /** A new, empty header or footer part; returns its rId (the caller adds the reference to a w:sectPr). */
  addStory(kind) {
    const tag = kind === 'header' ? 'hdr' : 'ftr';
    let n = 1;
    while (this.pkg.files[`${this.pkg.mainDir}${kind}${n}.xml`]) n++;
    const name = `${kind}${n}.xml`;
    this.pkg.setText(`${this.pkg.mainDir}${name}`, `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<w:${tag} xmlns:w="${NS.w}" xmlns:r="${NS.r}"><w:p><w:pPr><w:pStyle w:val="${kind === 'header' ? 'Header' : 'Footer'}"/></w:pPr></w:p></w:${tag}>`);
    this.pkg.addOverride(`${this.pkg.mainDir}${name}`, `application/vnd.openxmlformats-officedocument.wordprocessingml.${kind}+xml`);
    const rId = this.pkg.addRel(`http://schemas.openxmlformats.org/officeDocument/2006/relationships/${kind}`, name);
    this.onAddStory?.({ rId, kind, name, xml: this.pkg.text(`${this.pkg.mainDir}${name}`) }); // (shared: src/collab.js)
    return rId;
  }

  /** A header or footer part another editor of a shared document added (src/collab.js), under the same rId. */
  addSharedStory({ rId, kind, name, xml }) {
    if (this.pkg.relById(rId)) return;
    // (From another editor in the room: a header or a footer, named as one, in the main part's folder: a name with "../"
    // had put a part outside the package's folders.)
    if (kind !== 'header' && kind !== 'footer') return;
    let file = /^(header|footer)[0-9]{0,6}\.xml$/.test(String(name || '')) ? name : `${kind}-shared.xml`;
    // (The name may be taken here by a part this editor added at the same time: another one, the rId is what counts.)
    for (let n = 1; this.pkg.files[`${this.pkg.mainDir}${file}`]; n++) file = `${kind}-shared${n}.xml`;
    this.pkg.setText(`${this.pkg.mainDir}${file}`, xml);
    this.pkg.addOverride(`${this.pkg.mainDir}${file}`, `application/vnd.openxmlformats-officedocument.wordprocessingml.${kind}+xml`);
    this.pkg.addRel(`http://schemas.openxmlformats.org/officeDocument/2006/relationships/${kind}`, file, false, this.pkg.mainPath, rId);
    this._hfCache?.clear();
  }

  /** True when Word protects the document so only its form fields can be filled in. */
  get formsProtected() {
    const p = this.protection;
    return p.enforced && p.edit === 'forms';
  }

  /**
   * Word's Restrict Editing in this file (ooxml/protect.js): { edit, enforced, formatting, password, writeProtection,
   * final, locked } (`locked`: the styles a formatting restriction leaves out, by id and lower-case name).
   */
  get protection() {
    const p = readProtection((this.settingsPath && this.pkg.text(this.settingsPath)) || '');
    const styles = this.pkg.partByType(REL_TYPES.styles);
    const custom = this._customPath();
    return { ...p, final: markedFinal(custom && this.pkg.text(custom)), locked: lockedStyles(styles && this.pkg.text(styles)) };
  }

  /** Turns protection on (see protect.js withProtection), or with no `edit` and no `formatting`, removes it. */
  async protect(options) {
    this._ensureSettings();
    this.pkg.setText(this.settingsPath, await withProtection(this.pkg.text(this.settingsPath), options));
  }

  /** Protection lifted as Word lifts it, once `password` (if one is set) is right. Resolves to whether it was. */
  async unprotect(password) {
    const p = this.protection;
    if (!p.enforced) return true;
    if (!(await checkPassword(p.tag, password))) return false;
    this.pkg.setText(this.settingsPath, withoutEnforcement(this.pkg.text(this.settingsPath)));
    return true;
  }

  /** True when `password` is the file's password to modify (w:writeProtection), or it has none. */
  checkWritePassword(password) {
    return checkPassword(this.protection.wtag, password);
  }

  /** Word's Edit Anyway on a document marked final: the mark goes (saved without it). */
  clearFinal() {
    const path = this._customPath();
    if (path) this.pkg.setText(path, withoutFinal(this.pkg.text(path)));
  }

  _customPath() {
    return this.pkg.readRels('').find((r) => r.type.endsWith('/custom-properties'))?.target.replace(/^\//, '') || null;
  }

  /** A settings part for a document without one (protecting it needs it). */
  _ensureSettings() {
    if (this.settingsPath) return;
    const path = `${this.pkg.mainDir}settings.xml`;
    this.pkg.setText(path, `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<w:settings xmlns:w="${NS.w}"></w:settings>`);
    this.pkg.addOverride(path, 'application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml');
    this.pkg.addRel(REL_TYPES.settings, 'settings.xml', false, this.pkg.mainPath);
    this.settingsPath = path;
  }

  /** Word's grey shading of form fields on screen is on unless w:doNotShadeFormData. */
  get shadeFormData() {
    return !/<w:doNotShadeFormData(?![^>]*w:val="(?:0|false|off)")/.test((this.settingsPath && this.pkg.text(this.settingsPath)) || '');
  }

  /** "Different Odd & Even Pages" (w:evenAndOddHeaders in settings.xml), for every section. */
  get evenAndOddHeaders() {
    return !!this.settingsPath && /<w:evenAndOddHeaders(?![^>]*w:val="(?:0|false|off)")/.test(this.pkg.text(this.settingsPath) || '');
  }

  set evenAndOddHeaders(on) {
    if (!this.settingsPath || on === this.evenAndOddHeaders) return;
    let st = this.pkg.text(this.settingsPath).replace(/<w:evenAndOddHeaders\b[^>]*\/>/g, '');
    if (on) {
      // Its place in w:settings: before the first of these that is present, else at the end.
      const after = /<w:(?:bookFoldRevPrinting|bookFoldPrinting|bookFoldPrintingSheets|drawingGrid\w*|display\w*DrawingGridEvery|doNotUseMarginsForDrawingGridOrigin|doNotShadeFormData|noPunctuationKerning|characterSpacingControl|printTwoOnOne|strictFirstAndLastChars|noLineBreaks\w*|savePreviewPicture|doNotValidateAgainstSchema|saveInvalidXml|ignoreMixedContent|alwaysShowPlaceholderText|doNotDemarcateInvalidXml|saveXmlDataOnly|useXSLTWhenSaving|saveThroughXslt|showXMLTags|alwaysMergeEmptyNamespace|updateFields|hdrShapeDefaults|footnotePr|endnotePr|compat|docVars|rsids|mathPr|attachedSchema|themeFontLang|clrSchemeMapping|doNotIncludeSubdocsInStats|doNotAutoCompressPictures|forceUpgrade|captions|readModeInkLockDown|smartTagType|schemaLibrary|shapeDefaults|doNotEmbedSmartTags|decimalSymbol|listSeparator)\b/.exec(st);
      st = after ? st.slice(0, after.index) + '<w:evenAndOddHeaders/>' + st.slice(after.index) : st.replace(/<\/w:settings>/, '<w:evenAndOddHeaders/></w:settings>');
    }
    this.pkg.setText(this.settingsPath, st);
    this._hfCache = null;
  }

  /**
   * Headers and footers of each section, given each section's w:sectPr in order.
   * A section without a reference of some type inherits the previous section's,
   * as Word does. Equal results are the same object, so callers can compare them.
   */
  headerFooters(sectPrs) {
    this._hfCache ||= new Map();
    const even = this.evenAndOddHeaders;
    let refs = {};
    return sectPrs.map((s = '') => {
      refs = { ...refs };
      for (const m of s.matchAll(/<w:(header|footer)Reference\b[^>]*>/g)) {
        const type = /w:type="(\w+)"/.exec(m[0])?.[1] || 'default';
        const id = /r:id="([^"]+)"/.exec(m[0]);
        if (id) refs[`${m[1]}.${type}`] = id[1];
      }
      const dist = (a) => {
        const m = new RegExp(`<w:pgMar[^>]*\\sw:${a}="(\\d+)"`).exec(s);
        return m ? twipsToPx(m[1]) : 48;
      };
      const titlePg = /<w:titlePg(?![^>]*w:val="(?:0|false|off)")/.test(s);
      const key = JSON.stringify([refs, dist('header'), dist('footer'), titlePg, even]);
      if (!this._hfCache.has(key)) {
        const out = { headerDist: dist('header'), footerDist: dist('footer'), titlePg, even };
        for (const kind of ['header', 'footer']) {
          out[kind] = {};
          for (const type of ['default', 'first', 'even']) {
            const id = refs[`${kind}.${type}`];
            if (id) out[kind][type] = this.story(id);
          }
        }
        this._hfCache.set(key, out);
      }
      return this._hfCache.get(key);
    });
  }

  /** Header and footer of the final section (default type). */
  headerFooter() {
    const hf = this.headerFooters([this.doc.attrs.sectPr])[0];
    return { header: hf.header.default, footer: hf.footer.default, headerDist: hf.headerDist, footerDist: hf.footerDist };
  }

  /** A paragraph-style property after basedOn inheritance (default paragraph style when styleId is null). */
  styleProp(styleId, prop) {
    const id = styleId || this.styles.defaultParagraph;
    if (!id) return undefined;
    this._styleCache ||= new Map();
    if (!this._styleCache.has(id)) this._styleCache.set(id, resolveStyle(this.styles.styles, id));
    return this._styleCache.get(id).pPr[prop];
  }

  /** A run property (rPr) of a paragraph style, with the document defaults under it. */
  /** A character style's run properties (w:rStyle), with its basedOn chain. */
  charStyle(id) {
    return id ? resolveStyle(this.styles.styles, id).rPr : {};
  }

  styleRunProp(styleId, prop) {
    const id = styleId || this.styles.defaultParagraph;
    this._styleCache ||= new Map();
    if (id && !this._styleCache.has(id)) this._styleCache.set(id, resolveStyle(this.styles.styles, id));
    const rPr = id ? this._styleCache.get(id).rPr || {} : {};
    // (A style that sets the font slot, by name or theme, holds the other as null: the defaults' don't come back.)
    const slot = SLOT[prop];
    if (slot && (rPr[prop] != null || rPr[slot] != null)) return rPr[prop] ?? null;
    return rPr[prop] ?? this.styles.defaults.rPr[prop];
  }

  /** An imported-content part (w:altChunk's relationship): { kind: 'html'|'text', text }, or null when it's missing or
   * of a kind that isn't converted (RTF, a whole document, MHT). */
  chunkPart(rId) {
    const rel = rId && this.pkg.relById(rId);
    if (!rel || rel.external || !this.pkg.has(rel.target)) return null;
    const types = this.pkg.text('[Content_Types].xml') || '';
    const part = '/' + rel.target.replace(/^\//, '');
    const ext = (/\.([^./]+)$/.exec(part) || [])[1] || '';
    const esc = (s) => s.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
    const over = new RegExp(`<Override\\b(?=[^>]*PartName="${esc(part)}")[^>]*ContentType="([^"]+)"`, 'i').exec(types);
    const dflt = new RegExp(`<Default\\b(?=[^>]*Extension="${esc(ext)}")[^>]*ContentType="([^"]+)"`, 'i').exec(types);
    const kind = chunkKind(over?.[1] || dflt?.[1], part);
    if (!kind) return null;
    const bytes = this.pkg.files[rel.target];
    // (UTF-8 unless it says otherwise; one with a byte-order mark for UTF-16 read so.)
    const utf16 = bytes[0] === 0xff && bytes[1] === 0xfe;
    return { kind, text: new TextDecoder(utf16 ? 'utf-16le' : 'utf-8').decode(bytes) };
  }

  /** A list for imported content: its bullets one list (made once), each numbered list its own, numbered from 1. */
  chunkList(kind) {
    const id = kind === 'bullet' ? (this._chunkBullets ||= this._addList((absId) => bulletAbstract(absId))) : this._addList((absId) => decimalAbstract(absId));
    (this._chunkNums ||= new Set()).add(id);
    return id;
  }

  /** numbering level definition for (numId, ilvl), or null */
  listLevel(numId, ilvl) {
    return listLevel(this.numbering, numId, ilvl);
  }

  /**
   * A numId for a bullet or numbered list, reusing an existing definition
   * when there is one and adding one to numbering.xml when not.
   * @param {'bullet'|'decimal'} kind
   */
  listId(kind) {
    for (const [numId, n] of this.numbering.nums) {
      const levels = this.numbering.abstract.get(n.abstractId);
      const fmt = levels && levels[0] && levels[0].fmt;
      if (kind === 'bullet' ? fmt === 'bullet' : fmt === 'decimal') return numId;
    }
    return this._addList((absId) => (kind === 'bullet' ? bulletAbstract : decimalAbstract)(absId));
  }

  /** A list (numId) with these levels ([numFmt, lvlText, font, left, hanging] x 9): an existing one when it matches, else a new one. */
  listFor(levels) {
    const depth = levels.some((l, i) => i && l[1].includes('%1')) ? 3 : 1;
    for (const [numId, n] of this.numbering.nums) {
      const have = this.numbering.abstract.get(n.abstractId);
      if (have && levels.slice(0, depth).every((l, i) => have[i] && have[i].fmt === l[0] && have[i].text === l[1])) return numId;
    }
    return this._addList((absId) => abstractFor(absId, levels));
  }

  /** numbering.xml with imported content's lists in it (they're in the session's numbering from the start). */
  _applyChunkNumbering() {
    const cn = this._chunkNumbering;
    if (!cn) return;
    this.pkg.files[cn.path] = cn.bytes;
    this._chunkNumbering = null;
  }

  _addList(abstractXml) {
    this._applyChunkNumbering(); // (a new list's ids come after theirs)
    const path = this._numberingPart();
    const doc = this.pkg.xml(path);
    const root = doc.documentElement;
    const maxId = (els, a) => els.reduce((m, e) => Math.max(m, Number(e.getAttributeNS(NS.w, a)) || 0), 0);
    const absId = maxId(kids(root, 'abstractNum'), 'abstractNumId') + 1;
    const numId = String(maxId(kids(root, 'num'), 'numId') + 1);
    const absXml = abstractXml(absId);
    const frag = parseXml(`<x xmlns:w="${NS.w}"${missingDecls(absXml, ['w'])}>${absXml}<w:num w:numId="${numId}"><w:abstractNumId w:val="${absId}"/></w:num></x>`);
    const [abs, num] = kids(frag.documentElement);
    // All abstractNum elements must precede the num elements.
    root.insertBefore(doc.importNode(abs, true), kids(root, 'num')[0] || null);
    root.appendChild(doc.importNode(num, true));
    this.pkg.setText(path, serializeXml(doc));
    this.numbering = readNumbering(this.pkg);
    // (Shared: src/collab.js. Two editors adding a list at the same moment pick the same ids; the room keeps one's,
    // and every editor shows the same list.)
    // (Without the namespace declaration the serializer adds: the part's root has it.)
    this.onAddDefinitions?.([abs, num].map((el) => ({ kind: el.localName, id: el.getAttributeNS(NS.w, el.localName === 'num' ? 'numId' : 'abstractNumId'), xml: serializeXml(el).replace(/ xmlns:w="[^"]*"/, '') })));
    return numId;
  }

  /** numbering.xml's path, the part added first when the document has none. */
  _numberingPart() {
    let path = this.pkg.partByType(REL_TYPES.numbering);
    if (!path) {
      path = this.pkg.mainDir + 'numbering.xml';
      this.pkg.setText(path, `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<w:numbering xmlns:w="${NS.w}"/>`);
      this.pkg.addRel(REL_TYPES.numbering, 'numbering.xml');
      this.pkg.addOverride(path, 'application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml');
    }
    return path;
  }

  /**
   * Add a picture to the package. Returns the w:drawing run XML for an inline
   * picture of width x height px (as Word writes it), ready for an image node.
   */
  addImage(bytes, mime, width, height) {
    const ext = { 'image/png': 'png', 'image/jpeg': 'jpeg', 'image/gif': 'gif', 'image/bmp': 'bmp', 'image/svg+xml': 'svg' }[mime] || 'png';
    let n = 1;
    while (this.pkg.files[`${this.pkg.mainDir}media/odx-image${n}.${ext}`]) n++;
    const name = `odx-image${n}.${ext}`;
    this.pkg.files[`${this.pkg.mainDir}media/${name}`] = bytes;
    this.pkg.addOverride(`${this.pkg.mainDir}media/${name}`, mime);
    const rId = this.pkg.addRel(REL_TYPES.image, `media/${name}`);
    this.onAddImage?.({ rId, name, mime, bytes }); // (shared: src/collab.js)
    this._picId = (this._picId || 1000) + 1;
    const id = this._picId;
    const xml = '<w:r><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing">'
      + `<wp:extent cx="${pxToEmu(width)}" cy="${pxToEmu(height)}"/><wp:docPr id="${id}" name="Picture ${id}"/>`
      + '<a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">'
      + '<pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture">'
      + `<pic:nvPicPr><pic:cNvPr id="${id}" name="${name}"/><pic:cNvPicPr/></pic:nvPicPr>`
      + `<pic:blipFill><a:blip r:embed="${rId}" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>`
      + `<pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${pxToEmu(width)}" cy="${pxToEmu(height)}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr>`
      + '</pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>';
    return { xml, src: this.opts.imageUrl ? this.opts.imageUrl(bytes, mime) : null };
  }

  /** A picture another editor of a shared document added (src/collab.js), under the same rId. */
  addSharedImage({ rId, name, mime, bytes }) {
    if (this.pkg.relById(rId)) return;
    // (From another editor in the room: a plain file name of its own, in media/, of a picture type: a name with "../"
    // had put a part outside the package's folders, and one without an extension never changed in the loop below.)
    const MIMES = { 'image/png': 'png', 'image/jpeg': 'jpeg', 'image/gif': 'gif', 'image/bmp': 'bmp', 'image/svg+xml': 'svg', 'image/tiff': 'tiff', 'image/x-emf': 'emf', 'image/x-wmf': 'wmf', 'image/webp': 'webp' };
    if (!Object.hasOwn(MIMES, mime)) return; // (own keys only: "__proto__" is in every object)
    const m = /^([A-Za-z0-9_-]{1,64})\.([A-Za-z0-9]{1,8})$/.exec(String(name || ''));
    const base = m ? m[1] : 'image', ext = m ? m[2] : MIMES[mime];
    let file = `${base}.${ext}`;
    for (let n = 1; this.pkg.files[`${this.pkg.mainDir}media/${file}`]; n++) file = `${base}-shared${n}.${ext}`;
    this.pkg.files[`${this.pkg.mainDir}media/${file}`] = bytes instanceof Uint8Array ? bytes : new Uint8Array(bytes);
    this.pkg.addOverride(`${this.pkg.mainDir}media/${file}`, mime);
    this.pkg.addRel(REL_TYPES.image, `media/${file}`, false, this.pkg.mainPath, rId);
  }

  /** Hyperlink targets for the main document part, one relationship per address. */
  _linkRel(href) {
    const links = (this._links ||= new Map());
    if (!links.has(href)) links.set(href, this.pkg.addRel(REL_TYPES.hyperlink, href, true));
    return links.get(href);
  }

  /** Main-document XML read as a small story (text box contents, a lone run), with the document's namespaces. */
  _fragment(inner, body = false) {
    const open = /<w:document\b[^>]*?>/.exec(this.originalXml)[0].replace(/^<w:document/, '<w:hdr').replace(/\s*\/>$/, '>');
    // (On the body's page when it's for the body: a box as wide as the column is a band there, not a float.)
    const s0 = body ? this.doc.attrs.sectPr : null;
    const sect = s0 ? (/^<w:sectPr\b[^>]*xmlns:w=/.test(s0) ? s0 : s0.replace(/^<w:sectPr\b/, () => `<w:sectPr xmlns:w="${NS.w}"${missingDecls(s0, ['w'])}`)) : null;
    return Node.fromJSON(schema, readStory(parseXml(`${open}${inner}</w:hdr>`), this._resolvers, sect));
  }

  /**
   * The text boxes in a drawing (an image node's run XML), in order: where each sits in the drawing
   * (fractions of its width and height), its inner margins in px, and which copies of the text are its
   * own (the shape's, then the matching one in Word's VML fallback). Null when the copies don't match up.
   */
  textBoxes(runXml) {
    const all = [...runXml.matchAll(TXBX)].map((m) => m[2]);
    if (!all.length) return null;
    const open = /<w:document\b[^>]*?>/.exec(this.originalXml)[0].replace(/\s*\/>$/, '>');
    const els = [...parseXml(`${open}<w:body><w:p>${runXml}</w:p></w:body></w:document>`).getElementsByTagNameNS(NS.w, 'txbxContent')];
    if (els.length !== all.length) return null;
    const up = (el, name) => { for (let n = el.parentNode; n && n.nodeType === 1; n = n.parentNode) if (n.localName === name) return n; return null; };
    const main = [], fallback = [];
    els.forEach((el, i) => (up(el, 'Fallback') ? fallback : main).push(i));
    // Word's fallback repeats each box's text (with its own bookmark ids), so copies are compared by their text.
    const text = (x) => x.replace(/<w:(tab|br|cr)\b[^>]*\/>/g, '\t').replace(/<w:t\b[^>]*>([^<]*)<\/w:t>|<[^>]+>/g, '$1');
    if (fallback.length && (fallback.length !== main.length || fallback.some((f, k) => text(all[f]) !== text(all[main[k]])))) return null;
    const kid = (el, name) => el && [...el.childNodes].find((n) => n.localName === name);
    const xy = (el, name) => { const e = kid(el, name); return e ? [Number(e.getAttribute(name === 'off' || name === 'chOff' ? 'x' : 'cx')), Number(e.getAttribute(name === 'off' || name === 'chOff' ? 'y' : 'cy'))] : null; };
    return main.map((i, k) => {
      const wsp = up(els[i], 'wsp');
      const bodyPr = kid(wsp, 'bodyPr');
      // Where the drawn text sits (shapes.js textBox): the insets, not rounded, from the inside of the outline, half of
      // which is inside the box (a thick outline's text had jumped out by half its width as editing started).
      const half = outlineWidth(kid(wsp, 'spPr')) / 2;
      const ins = (a, d) => Math.round((emuToPx(bodyPr?.getAttribute(a) ?? d) + half) * 100) / 100;
      // The box's frame in its group's coordinates, mapped out through any nested groups to the drawing.
      let rect = [0, 0, 1, 1];
      const xfrm = kid(kid(wsp, 'spPr'), 'xfrm');
      if (wsp && xfrm && up(wsp, 'wgp')) {
        let [x, y] = xy(xfrm, 'off') || [0, 0];
        let [w, h] = xy(xfrm, 'ext') || [0, 0];
        for (let g = wsp.parentNode; g && g.nodeType === 1; g = g.parentNode) {
          if (g.localName !== 'grpSp' && g.localName !== 'wgp') continue;
          const gx = kid(kid(g, 'grpSpPr'), 'xfrm');
          const [ox, oy] = (g.localName === 'wgp' ? [0, 0] : xy(gx, 'off')) || [0, 0];
          const [cx, cy] = xy(gx, 'chOff') || [0, 0];
          const [ex, ey] = xy(gx, 'ext') || [1, 1];
          const [sx, sy] = xy(gx, 'chExt') || [ex, ey];
          if (g.localName === 'wgp') { rect = [(x - cx) / sx, (y - cy) / sy, w / sx, h / sy]; break; }
          [x, y, w, h] = [ox + (x - cx) * ex / sx, oy + (y - cy) * ey / sy, w * ex / sx, h * ey / sy];
        }
      }
      return { rect, ins: [ins('tIns', 45720), ins('rIns', 91440), ins('bIns', 45720), ins('lIns', 91440)], copies: fallback.length ? [i, fallback[k]] : [i] };
    });
  }

  /** The text of text box `k` in a drawing as an editor doc, or null. */
  textBox(runXml, k = 0) {
    const box = this.textBoxes(runXml)?.[k];
    return box ? this._fragment([...runXml.matchAll(TXBX)][box.copies[0]][2]) : null;
  }

  /** The run XML with text box `k`'s text replaced by `doc` (in the shape and its VML fallback), and its new picture. */
  setTextBox(runXml, doc, k = 0) {
    const box = this.textBoxes(runXml)?.[k];
    if (!box) throw new Error('no such text box');
    let body = writeBlocks(doc, { linkRel: (href) => this._linkRel(href), prefixes: rootPrefixes(this.originalXml) });
    if (doc.lastChild && doc.lastChild.type.name === 'table') body += '<w:p/>';
    // The shape's copy is the one Word reads; the fallback copy gets the text without bookmarks, so ids stay unique.
    const plain = body.replace(/<w:bookmark(Start|End)\b[^>]*\/>/g, '');
    let i = 0;
    const xml = runXml.replace(TXBX, (m, open) => {
      const n = i++;
      return n === box.copies[0] ? `${open}${body}</w:txbxContent>` : n === box.copies[1] ? `${open}${plain}</w:txbxContent>` : m;
    });
    let src = null;
    this._fragment(`<w:p>${xml}</w:p>`).descendants((n) => { if (src == null && n.type.name === 'image') src = n.attrs.src; });
    return { xml, src };
  }

  /**
   * A shape or group (a text box) at a new size, its text wrapped again: the frame (wp:extent), the shape's own size
   * (or the group's, whose children follow it through chOff/chExt), and the fallback copy older Word versions read.
   * Returns { xml, src, width, height }.
   */
  resizeShape(runXml, width, height) {
    const ext = extentOf(runXml);
    if (!ext) return null;
    const [cx, cy] = [pxToEmu(width), pxToEmu(height)];
    const kx = cx / Number(ext[1]), ky = cy / Number(ext[2]);
    let xml = setSize(runXml, ext.t, cx, cy);
    // The shape takes the size; a group's frame (wpg:grpSpPr) is scaled with it, its children following through
    // chOff/chExt. (Its frame: the first shape or group properties whose a:xfrm comes first in them.)
    const group = /<wpg:grpSpPr\b/.test(xml);
    const frame = [...startTags(xml, 'wps:spPr'), ...startTags(xml, 'wpg:grpSpPr')].sort((p, q) => p.at - q.at)
      .map((t) => { XFRM_NEXT.lastIndex = t.end; return XFRM_NEXT.test(xml) ? startTag(xml, 'a:xfrm', t.end) : null; }).find(Boolean);
    const fext = frame && startTag(xml, 'a:ext', frame.end);
    const fx = fext && attrOf(fext.tag, 'cx'), fy = fext && attrOf(fext.tag, 'cy');
    if (/^\d+$/.test(fx || '') && /^\d+$/.test(fy || '')) xml = setSize(xml, fext, group ? Math.round(Number(fx) * kx) : cx, group ? Math.round(Number(fy) * ky) : cy);
    // The VML copy: its style's width and height (points).
    const pt = (px) => +(px * 0.75).toFixed(2);
    xml = xml.replace(/(<v:(?:shape|group|rect|roundrect)\b[^>]*\bstyle="[^"]*?)width:([\d.]+)pt;height:([\d.]+)pt/, (m, a, w, h) => (group
      ? `${a}width:${+(Number(w) * kx).toFixed(2)}pt;height:${+(Number(h) * ky).toFixed(2)}pt` : `${a}width:${pt(width)}pt;height:${pt(height)}pt`));
    return this._shapeNode(turnRoom(xml));
  }

  /**
   * A shape (or group) turned to `deg` degrees clockwise, as Word's rotate handle turns it: its a:xfrm rot (none at 0),
   * the VML copy's rotation, and, in line with the text, the room round it (wp:effectExtent) its turned outline needs,
   * as Word sets it, so the lines round it keep clear of it. Returns { xml, src, width, height, place }.
   */
  rotateShape(runXml, deg) {
    const turn = Math.round((((deg % 360) + 360) % 360) * 60000) % 21600000;
    let found = false;
    let xml = runXml.replace(/(<(?:wps:spPr|wpg:grpSpPr|pic:spPr)\b[^>]*>\s*<a:xfrm)\b([^>]*?)(\/?>)/, (m, a, attrs, end) => {
      found = true;
      return `${a}${attrs.replace(/\s+rot="[^"]*"/, '')}${turn ? ` rot="${turn}"` : ''}${end}`;
    });
    if (!found) return null;
    xml = xml.replace(/(<v:(?:shape|group|rect|roundrect)\b[^>]*\bstyle=")([^"]*)"/, (m, a, style) => {
      const rest = style.replace(/;?\s*rotation:[^;]*/, '');
      return `${a}${rest}${turn ? `;rotation:${+(turn / 60000).toFixed(2)}` : ''}"`;
    });
    return this._shapeNode(turnRoom(xml, true));
  }

  /**
   * A floating shape moved by (dx, dy) px: its offsets from what it's placed against (wp:positionH/V posOffset), and its
   * VML copy's margins. Null when it isn't placed by offsets (an alignment, "centred" or the like).
   */
  moveShape(runXml, dx, dy) {
    let moved = 0;
    let xml = runXml.replace(/(<wp:position([HV])\b[^>]*>\s*<wp:posOffset>)(-?\d+)(<\/wp:posOffset>)/g, (m, a, axis, v, b) => { moved++; return `${a}${Number(v) + pxToEmu(axis === 'H' ? dx : dy)}${b}`; });
    if (moved < 2) return null;
    const pt = (px) => px * 0.75;
    xml = xml.replace(/(<v:(?:shape|group|rect|roundrect)\b[^>]*\bstyle="[^"]*)/, (style) => style
      .replace(/margin-left:(-?[\d.]+)pt/, (m, v) => `margin-left:${+(Number(v) + pt(dx)).toFixed(2)}pt`)
      .replace(/margin-top:(-?[\d.]+)pt/, (m, v) => `margin-top:${+(Number(v) + pt(dy)).toFixed(2)}pt`));
    return this._shapeNode(xml);
  }

  /**
   * A shape with new adjust values (`values`: { adj1: 'val 25000' }, from geometry.js dragAdjust): its a:prstGeom's
   * a:avLst written again with every value its preset has, in the preset's order (Word won't open a file whose list
   * has only some of them), the others as they were or their defaults. Returns { xml, src, width, height, place }.
   */
  adjustShape(runXml, values) {
    // (Its a:prstGeom and their a:gd read tag by tag, xml.js startTag.)
    const t = [...startTags(runXml, 'a:prstGeom')].find((x) => attrOf(x.tag, 'prst'));
    const text = t && elementText(runXml, t, 'a:prstGeom');
    const def = text && PRESETS[attrOf(t.tag, 'prst')];
    if (!def) return null;
    const own = Object.fromEntries([...startTags(text, 'a:gd')].map((g) => [attrOf(g.tag, 'name'), attrOf(g.tag, 'fmla')]).filter(([k, v]) => k && v));
    const all = { ...own, ...values };
    const gds = def.av.map(([name, fmla]) => `<a:gd name="${esc(name)}" fmla="${esc(all[name] ?? fmla)}"/>`).join('');
    const geom = `${t.tag.replace(/\/?>$/, '')}><a:avLst>${gds}</a:avLst></a:prstGeom>`;
    return this._shapeNode(runXml.slice(0, t.at) + geom + runXml.slice(t.at + text.length));
  }

  /**
   * A line (or any shape) at a new size and direction: `width` x `height` px, flipped (a:xfrm flipH/flipV) as given, as
   * dragging one of a line's ends makes it; moved by (dx, dy) px too when it floats. Returns as resizeShape does.
   */
  lineShape(runXml, width, height, flipH, flipV, dx = 0, dy = 0) {
    // (Its ends given where they are on the page: a turned line comes out unturned, its box their span.)
    const turned = /<wps:spPr\b[^>]*>\s*<a:xfrm\b[^>]*\brot="(?!0")/.test(runXml);
    const sized = this.resizeShape(runXml, width, height);
    if (!sized) return null;
    const flip = (xml) => xml.replace(/(<wps:spPr\b[^>]*>\s*<a:xfrm)\b([^>]*)>/, (m, a, attrs) => {
      const rest = attrs.replace(/\s+(?:flip[HV]|rot)="[^"]*"/g, '');
      return `${a}${rest}${flipH ? ' flipH="1"' : ''}${flipV ? ' flipV="1"' : ''}>`;
    });
    let out = this._shapeNode(turned ? turnRoom(flip(sized.xml), true) : flip(sized.xml));
    if (out && (Math.abs(dx) >= 0.5 || Math.abs(dy) >= 0.5)) out = this.moveShape(out.xml, dx, dy) || out;
    return out;
  }

  /** A shape's run XML read again: its drawing, size and placement as the reader makes them. */
  _shapeNode(xml) {
    let out = null;
    // (The XML as given, not as read back: the rest of it stays byte for byte.)
    this._fragment(`<w:p>${xml}</w:p>`, true).descendants((n) => { if (!out && n.type.name === 'image') out = { xml, src: n.attrs.src, width: n.attrs.width, height: n.attrs.height, place: n.attrs.place }; });
    return out;
  }

  /**
   * A new, empty text box in line with the text (Word's Insert > Text Box: white fill, thin black border,
   * 0.1in by 0.05in inner margins), with the VML copy older Word versions read. Returns { xml, src }.
   */
  addTextBox(width, height) {
    const pt = (px) => +(px * 0.75).toFixed(2);
    this._picId = (this._picId || 1000) + 1;
    const id = this._picId;
    const ns = 'xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"'
      + ' xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"'
      + ' xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office"';
    const text = '<w:txbxContent><w:p/></w:txbxContent>';
    const xml = `<w:r><mc:AlternateContent ${ns}><mc:Choice Requires="wps"><w:drawing>`
      + `<wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent cx="${pxToEmu(width)}" cy="${pxToEmu(height)}"/><wp:effectExtent l="0" t="0" r="0" b="0"/>`
      + `<wp:docPr id="${id}" name="Text Box ${id}"/><wp:cNvGraphicFramePr/>`
      + '<a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:wsp><wps:cNvSpPr txBox="1"/>'
      + `<wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${pxToEmu(width)}" cy="${pxToEmu(height)}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom>`
      + '<a:solidFill><a:schemeClr val="lt1"/></a:solidFill><a:ln w="6350"><a:solidFill><a:prstClr val="black"/></a:solidFill></a:ln></wps:spPr>'
      + `<wps:txbx>${text}</wps:txbx>`
      + '<wps:bodyPr rot="0" vert="horz" wrap="square" lIns="91440" tIns="45720" rIns="91440" bIns="45720" anchor="t" anchorCtr="0"><a:noAutofit/></wps:bodyPr>'
      + '</wps:wsp></a:graphicData></a:graphic></wp:inline></w:drawing></mc:Choice>'
      + '<mc:Fallback><w:pict><v:shapetype id="_x0000_t202" coordsize="21600,21600" o:spt="202" path="m,l,21600r21600,l21600,xe"><v:stroke joinstyle="miter"/><v:path gradientshapeok="t" o:connecttype="rect"/></v:shapetype>'
      + `<v:shape id="Text Box ${id}" o:spid="_x0000_s${id}" type="#_x0000_t202" style="width:${pt(width)}pt;height:${pt(height)}pt" fillcolor="white [3201]" strokeweight=".5pt">`
      + `<v:textbox>${text}</v:textbox></v:shape></w:pict></mc:Fallback></mc:AlternateContent></w:r>`;
    let src = null;
    this._fragment(`<w:p>${xml}</w:p>`).descendants((n) => { if (src == null && n.type.name === 'image') src = n.attrs.src; });
    return { xml, src };
  }

  /**
   * A new shape in line with the text, as Word 2013+'s Insert > Shapes makes one: preset geometry `prst`, in the
   * theme's colours (accent 1 fill, its darker shade as a 1pt outline; a line 1pt in accent 1, with an arrowhead at its
   * end for `arrow`). Returns { xml, src, width, height, place }.
   *
   * With `float` ({ x, y } px), as Word draws one dragged out on the page: floating in front of the text, placed `x`
   * from the column's left and `y` below its paragraph's top; `flipH`/`flipV` turn a line drawn up or to the left.
   */
  addShape(prst, width, height, { arrow = false, float = null, flipH = false, flipV = false } = {}) {
    this._picId = (this._picId || 1000) + 1;
    const id = this._picId;
    const line = prst === 'line';
    const ns = 'xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"'
      + ' xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"';
    const style = line
      ? '<wps:style><a:lnRef idx="1"><a:schemeClr val="accent1"/></a:lnRef><a:fillRef idx="0"><a:schemeClr val="accent1"/></a:fillRef><a:effectRef idx="0"><a:schemeClr val="accent1"/></a:effectRef><a:fontRef idx="minor"><a:schemeClr val="tx1"/></a:fontRef></wps:style>'
      : '<wps:style><a:lnRef idx="2"><a:schemeClr val="accent1"><a:shade val="15000"/></a:schemeClr></a:lnRef><a:fillRef idx="1"><a:schemeClr val="accent1"/></a:fillRef><a:effectRef idx="0"><a:schemeClr val="accent1"/></a:effectRef><a:fontRef idx="minor"><a:schemeClr val="lt1"/></a:fontRef></wps:style>';
    const ln = line ? `<a:ln w="12700">${arrow ? '<a:tailEnd type="triangle"/>' : ''}</a:ln>` : '';
    const ext = `<wp:extent cx="${pxToEmu(width)}" cy="${pxToEmu(height)}"/><wp:effectExtent l="0" t="0" r="0" b="0"/>`;
    // (Floating: Word's anchor for a drawn shape, in front of the text, each one above the last: its relativeHeight.)
    const open = float
      ? `<wp:anchor distT="0" distB="0" distL="114300" distR="114300" simplePos="0" relativeHeight="${251659264 + id * 1024}" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1">`
        + `<wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="column"><wp:posOffset>${pxToEmu(float.x)}</wp:posOffset></wp:positionH>`
        + `<wp:positionV relativeFrom="paragraph"><wp:posOffset>${pxToEmu(float.y)}</wp:posOffset></wp:positionV>${ext}<wp:wrapNone/>`
      : `<wp:inline distT="0" distB="0" distL="0" distR="0">${ext}`;
    const flips = `${flipH ? ' flipH="1"' : ''}${flipV ? ' flipV="1"' : ''}`;
    const xml = `<w:r><w:drawing ${ns}>${open}`
      + `<wp:docPr id="${id}" name="${line ? 'Straight Connector' : 'Shape'} ${id}"/><wp:cNvGraphicFramePr/>`
      + '<a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:wsp><wps:cNvSpPr/>'
      + `<wps:spPr><a:xfrm${flips}><a:off x="0" y="0"/><a:ext cx="${pxToEmu(width)}" cy="${pxToEmu(height)}"/></a:xfrm><a:prstGeom prst="${esc(prst)}"><a:avLst/></a:prstGeom>${ln}</wps:spPr>`
      + style
      + '<wps:bodyPr rot="0" spcFirstLastPara="0" vertOverflow="overflow" horzOverflow="overflow" vert="horz" wrap="square" lIns="91440" tIns="45720" rIns="91440" bIns="45720" numCol="1" spcCol="0" rtlCol="0" fromWordArt="0" anchor="ctr" anchorCtr="0" forceAA="0" compatLnSpc="1"><a:prstTxWarp prst="textNoShape"><a:avLst/></a:prstTxWarp><a:noAutofit/></wps:bodyPr>'
      + `</wps:wsp></a:graphicData></a:graphic></wp:${float ? 'anchor' : 'inline'}></w:drawing></w:r>`;
    return this._shapeNode(xml);
  }

  /**
   * New WordArt, as Word's Insert > WordArt makes it: a text box with no fill or outline, as wide and tall as its text
   * (wrap="none", spAutoFit), floating in front of the text, placed `x` from the column's left and `y` below its
   * paragraph's top (px); its text `text` in WordArt style `style` (wordart.js) at `size` half-points.
   * Returns { xml, src, width, height, place }.
   */
  addWordArt(text, style, width, height, { x = 0, y = 0, size = 72 } = {}) {
    this._picId = (this._picId || 1000) + 1;
    const id = this._picId;
    const ns = 'xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"'
      + ' xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"';
    const ext = `<wp:extent cx="${pxToEmu(width)}" cy="${pxToEmu(height)}"/><wp:effectExtent l="0" t="0" r="0" b="0"/>`;
    // (w14 declared on each run's properties: a text box's text is read on its own.)
    const rPr = wordArtRPr(style, size, this.theme?.colors);
    // (Centred, its paragraph mark in the style too, as Word's.)
    const mark = rPr;
    const runs = String(text).split(/\r?\n/).map((t) => `<w:p><w:pPr><w:jc w:val="center"/>${mark}</w:pPr><w:r>${rPr}<w:t xml:space="preserve">${esc(t)}</w:t></w:r></w:p>`).join('');
    const xml = `<w:r><w:drawing ${ns}><wp:anchor distT="0" distB="0" distL="114300" distR="114300" simplePos="0" relativeHeight="${251659264 + id * 1024}" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1">`
      + `<wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="column"><wp:posOffset>${pxToEmu(x)}</wp:posOffset></wp:positionH>`
      + `<wp:positionV relativeFrom="paragraph"><wp:posOffset>${pxToEmu(y)}</wp:posOffset></wp:positionV>${ext}<wp:wrapNone/>`
      + `<wp:docPr id="${id}" name="Text Box ${id}"/><wp:cNvGraphicFramePr/>`
      + '<a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:wsp><wps:cNvSpPr txBox="1"/>'
      + `<wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${pxToEmu(width)}" cy="${pxToEmu(height)}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/><a:ln><a:noFill/></a:ln></wps:spPr>`
      + `<wps:txbx><w:txbxContent>${runs}</w:txbxContent></wps:txbx>`
      + '<wps:bodyPr rot="0" spcFirstLastPara="0" vertOverflow="overflow" horzOverflow="overflow" vert="horz" wrap="none" lIns="91440" tIns="45720" rIns="91440" bIns="45720" numCol="1" spcCol="0" rtlCol="0" fromWordArt="0" anchor="t" anchorCtr="0" forceAA="0" compatLnSpc="1"><a:prstTxWarp prst="textNoShape"><a:avLst/></a:prstTxWarp><a:spAutoFit/></wps:bodyPr>'
      + '</wps:wsp></a:graphicData></a:graphic></wp:anchor></w:drawing></w:r>';
    return this._shapeNode(xml);
  }

  /** Serialize `doc` (default: the loaded one) to .docx bytes. */
  save(doc = this.doc) {
    // Bound controls showing their nodes' values (each edit keeps them so: editor/bindings.js), and the custom XML parts
    // edited through them written back.
    doc = this.syncBindings(doc);
    const xml = writeDocument(doc, this.originalXml, { linkRel: (href) => this._linkRel(href) });
    // Imported content's lists, written into numbering.xml once a save writes them as paragraphs (an edited chunk).
    const cn = this._chunkNumbering;
    if (cn && [...xml.matchAll(/<w:numId w:val="([^"]+)"/g)].some((m) => cn.ids.has(m[1]))) this._applyChunkNumbering();
    // Edited charts: their parts, and the workbooks Word edits them in (chartedit.js). Each save starts from the parts
    // as they were opened, so an edit undone since an earlier save is undone in the file too.
    this._chartOrig ||= new Map(); // chart part path -> { xml, wb: { target, bytes } | null }, as opened
    for (const [path, o] of this._chartOrig) {
      this.pkg.setText(path, o.xml);
      if (o.wb) this.pkg.files[o.wb.target] = o.wb.bytes;
    }
    doc.descendants((n) => {
      if (n.type.name !== 'image' || !n.attrs.chart) return;
      const part = this.chartPart(n.attrs.xml);
      if (!part) return;
      const data = readChart(n.attrs.chart);
      const wb = data && workbookRel(n.attrs.chart, this.pkg.readRels(part.path));
      if (!this._chartOrig.has(part.path)) this._chartOrig.set(part.path, { xml: part.xml, wb: wb && this.pkg.files[wb.target] ? { target: wb.target, bytes: this.pkg.files[wb.target] } : null });
      this.pkg.setText(part.path, n.attrs.chart);
      const bytes = wb && this.pkg.files[wb.target] && updateWorkbook(this.pkg.files[wb.target], data, data.sheet);
      if (bytes) this.pkg.files[wb.target] = bytes;
    });
    this.pkg.setText(this.pkg.mainPath, xml);
    if (this.trackRevisions !== this._trackRevisions0 && this.settingsPath) {
      this.pkg.setText(this.settingsPath, withTrackRevisions(this.pkg.text(this.settingsPath), this.trackRevisions));
      this._trackRevisions0 = this.trackRevisions;
    }
    for (const rId of this._dirtyStories || []) {
      const path = this.pkg.relById(rId).target;
      this.pkg.setText(path, writeStory(this._stories.get(rId), this.pkg.text(path), {
        linkRel: (href) => this.pkg.addRel(REL_TYPES.hyperlink, href, true, path),
      }));
    }
    this._dirtyStories?.clear();
    this.bindings.save();
    saveNotes(this.pkg, this.notes, noteRefs(doc));
    if (this.commentsDirty) {
      writeComments(this.pkg, this.comments);
      this.commentsDirty = false;
    }
    return this.pkg.toBytes();
  }
}

/** The footnote and endnote ids `doc` refers to: { footnote: Set, endnote: Set }. */
function noteRefs(doc) {
  const used = { footnote: new Set(), endnote: new Set() };
  doc.descendants((n) => {
    for (const m of (n.attrs.xml || '').matchAll(/<w:(footnote|endnote)Reference\b[^>]*w:id="([^"]*)"/g)) used[m[1]].add(m[2]);
  });
  return used;
}

/** A built-in style's English name, as w:name has it, from its English id: Heading1 -> "heading 1". */
function builtInName(id) {
  const m = /^(Heading|TOC)([1-9])$/.exec(id);
  if (m) return `${m[1].toLowerCase()} ${m[2]}`;
  return { Hyperlink: 'hyperlink', TableGrid: 'table grid', Title: 'title', Subtitle: 'subtitle', TOCHeading: 'toc heading', Quote: 'quote', IntenseQuote: 'intense quote', ListParagraph: 'list paragraph', NoSpacing: 'no spacing', Caption: 'caption' }[id] || null;
}

// Built-in styles as Word's own template defines them (Word adds them to a document as it first uses them).
const BUILT_IN = {
  Hyperlink: '<w:style w:type="character" w:styleId="Hyperlink"><w:name w:val="Hyperlink"/><w:basedOn w:val="DefaultParagraphFont"/><w:uiPriority w:val="99"/><w:unhideWhenUsed/><w:rPr><w:color w:val="0563C1" w:themeColor="hyperlink"/><w:u w:val="single"/></w:rPr></w:style>',
  TableGrid: '<w:style w:type="table" w:styleId="TableGrid"><w:name w:val="Table Grid"/><w:basedOn w:val="TableNormal"/><w:uiPriority w:val="39"/><w:pPr><w:spacing w:after="0" w:line="240" w:lineRule="auto"/></w:pPr><w:tblPr><w:tblBorders><w:top w:val="single" w:sz="4" w:space="0" w:color="auto"/><w:left w:val="single" w:sz="4" w:space="0" w:color="auto"/><w:bottom w:val="single" w:sz="4" w:space="0" w:color="auto"/><w:right w:val="single" w:sz="4" w:space="0" w:color="auto"/><w:insideH w:val="single" w:sz="4" w:space="0" w:color="auto"/><w:insideV w:val="single" w:sz="4" w:space="0" w:color="auto"/></w:tblBorders></w:tblPr></w:style>',
  TOCHeading: '<w:style w:type="paragraph" w:styleId="TOCHeading"><w:name w:val="TOC Heading"/><w:basedOn w:val="Heading1"/><w:next w:val="Normal"/><w:uiPriority w:val="39"/><w:unhideWhenUsed/><w:qFormat/><w:pPr><w:outlineLvl w:val="9"/></w:pPr></w:style>',
  ...Object.fromEntries(Array.from({ length: 9 }, (_, i) => [`TOC${i + 1}`, `<w:style w:type="paragraph" w:styleId="TOC${i + 1}"><w:name w:val="toc ${i + 1}"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:autoRedefine/><w:uiPriority w:val="39"/><w:unhideWhenUsed/><w:pPr><w:spacing w:after="100"/>${i ? `<w:ind w:left="${i * 220}"/>` : ''}</w:pPr></w:style>`])),
};

// w:settings children that come after w:trackRevisions (ECMA-376 Part 1, §17.15.1.78).
const AFTER_TRACK = ['doNotTrackMoves', 'doNotTrackFormatting', 'documentProtection', 'autoFormatOverride', 'styleLockTheme', 'styleLockQFSet', 'defaultTabStop', 'autoHyphenation', 'consecutiveHyphenLimit', 'hyphenationZone', 'doNotHyphenateCaps', 'showEnvelope', 'summaryLength', 'clickAndTypeStyle', 'defaultTableStyle', 'evenAndOddHeaders', 'bookFoldRevPrinting', 'bookFoldPrinting', 'bookFoldPrintingSheets', 'drawingGridHorizontalSpacing', 'drawingGridVerticalSpacing', 'displayHorizontalDrawingGridEvery', 'displayVerticalDrawingGridEvery', 'doNotUseMarginsForDrawingGridOrigin', 'drawingGridHorizontalOrigin', 'drawingGridVerticalOrigin', 'doNotShadeFormData', 'noPunctuationKerning', 'characterSpacingControl', 'printTwoOnOne', 'strictFirstAndLastChars', 'noLineBreaksAfter', 'noLineBreaksBefore', 'savePreviewPicture', 'doNotValidateAgainstSchema', 'saveInvalidXml', 'ignoreMixedContent', 'alwaysShowPlaceholderText', 'doNotDemarcateInvalidXml', 'saveXmlDataOnly', 'useXSLTWhenSaving', 'saveThroughXslt', 'showXMLTags', 'alwaysMergeEmptyNamespace', 'updateFields', 'hdrShapeDefaults', 'footnotePr', 'endnotePr', 'compat', 'docVars', 'rsids', 'mathPr', 'attachedSchema', 'themeFontLang', 'clrSchemeMapping', 'doNotIncludeSubdocsInStats', 'doNotAutoCompressPictures', 'forceUpgrade', 'captions', 'readModeInkLockDown', 'smartTagType', 'schemaLibrary', 'shapeDefaults', 'doNotEmbedSmartTags', 'decimalSymbol', 'listSeparator'];

/** Whether settings.xml has an on/off setting `name` turned on (present, its w:val not 0, false or off). */
function settingOn(xml, name) {
  const t = startTag(xml, name);
  return !!t && !['0', 'false', 'off'].includes(attrOf(t.tag, 'w:val'));
}

/** A whole-number setting's w:val in settings.xml, or null when it isn't given. */
function settingNum(xml, name) {
  const t = startTag(xml, name);
  const v = t && attrOf(t.tag, 'w:val');
  return v != null && /^\d{1,9}$/.test(v) ? Number(v) : null;
}

/** settings.xml with w:trackRevisions added or removed. */
function withTrackRevisions(xml, on) {
  const out = xml.replace(/<w:trackRevisions\b[^>]*\/>|<w:trackRevisions\b[^>]*>[\s\S]*?<\/w:trackRevisions>/g, '');
  if (!on) return out;
  let at = -1;
  for (const name of AFTER_TRACK) {
    const m = new RegExp(`<w:${name}[\\s/>]`).exec(out);
    if (m && (at < 0 || m.index < at)) at = m.index;
  }
  if (at < 0) at = out.lastIndexOf('</w:settings>');
  return at < 0 ? out : out.slice(0, at) + '<w:trackRevisions/>' + out.slice(at);
}

/**
 * A picture's bytes and type as the browser can show them: an EMF drawn as SVG, a TIFF as PNG (the package keeps the
 * original).
 */
function shown(bytes, mime) {
  if (isTiff(bytes)) {
    const png = tiffToPng(bytes);
    return png ? [png, 'image/png'] : [bytes, 'image/tiff'];
  }
  if (!isEmf(bytes)) return [bytes, mime];
  try {
    const svg = emfToSvg(bytes);
    if (svg) return [new TextEncoder().encode(svg), 'image/svg+xml'];
  } catch { /* left as it was */ }
  return [bytes, mime];
}

/**
 * A cropped picture (Word's Crop: a:srcRect, fractions from each edge) as an SVG that shows only that part of it,
 * stretched to the picture's frame as Word does. (An SVG of its own, so the crop holds on screen, in print and in PDF
 * export alike; the picture inside it is embedded, as an SVG shown as an image can load nothing else.)
 */
function croppedUrl(bytes, mime, { l, t, r, b }) {
  const w = 1 - l - r, h = 1 - t - b;
  const n = (v) => +v.toFixed(4);
  const svg = `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 100 100" preserveAspectRatio="none" overflow="hidden"><image href="data:${mime};base64,${base64(bytes)}" x="${n(-l / w * 100)}" y="${n(-t / h * 100)}" width="${n(100 / w)}" height="${n(100 / h)}" preserveAspectRatio="none"/></svg>`;
  return 'data:image/svg+xml;base64,' + base64(new TextEncoder().encode(svg));
}

/** A w: element's attribute in a piece of XML (its first such element), or null: the tag found first, then the attribute in it. */
function tagAttr(xml, tag, name) {
  const t = new RegExp(`<w:${tag}\\b[^>]*>`).exec(xml);
  return t ? new RegExp(`\\sw:${name}="([^"]*)"`).exec(t[0])?.[1] ?? null : null;
}

function base64(bytes) {
  if (typeof Buffer !== 'undefined') return Buffer.from(bytes).toString('base64');
  let s = '';
  for (let i = 0; i < bytes.length; i += 0x8000) s += String.fromCharCode.apply(null, bytes.subarray(i, i + 0x8000));
  return btoa(s);
}

/**
 * A shape's room round it (wp:effectExtent) for its turned outline, as Word sets it when it turns one: half of how much
 * wider and taller the turned shape is than its box each side, and half its outline's width (px, whole). In line with
 * the text it's the room the shape takes on its line; floating, Word writes it too (the shape still placed by its box).
 * A shape not turned keeps its room as it was, unless `reset` (it was turned: none now).
 */
function turnRoom(xml, reset = false) {
  if (!/<wp:(?:inline|anchor)\b/.test(xml)) return xml;
  let deg = Number(/<(?:wps:spPr|wpg:grpSpPr|pic:spPr)\b[^>]*>\s*<a:xfrm\b[^>]*\brot="(-?\d+)"/.exec(xml)?.[1] || 0) / 60000;
  const ext = extentOf(xml);
  if (!ext || (!(deg % 360) && !reset)) return xml;
  let w = Number(ext[1]), h = Number(ext[2]);
  // A picture turned a quarter (45 to 135 degrees, or 225 to 315) takes its turned box's room (reader.js turned): the room
  // round that, as Word sets it (none at 90).
  const q = ((deg % 180) + 180) % 180;
  if (/<pic:spPr\b/.test(xml) && !/<wps:spPr\b/.test(xml) && q >= 45 && q < 135) { [w, h] = [h, w]; deg -= 90; }
  const a = (deg * Math.PI) / 180;
  const c = Math.abs(Math.cos(a)), s = Math.abs(Math.sin(a));
  // (The outline: its own width, or the theme's for the shape's style, Office's 0.5, 1 and 1.5pt.)
  const ln = /<wps:spPr\b[\s\S]*?<\/wps:spPr>/.exec(xml)?.[0] || '';
  const lnW = /<a:ln\b[^>]*\bw="(\d+)"/.exec(ln)?.[1];
  const lnRef = /<a:lnRef\b[^>]*\bidx="(\d+)"/.exec(xml)?.[1];
  const stroke = /<a:ln\b[^>]*>\s*<a:noFill\/>/.test(ln) ? 0 : Number(lnW || [0, 6350, 12700, 19050][Number(lnRef)] || 0);
  const px = 9525;
  const side = (grow) => (grow > 0.5 * px ? Math.round((grow + stroke / 2) / px) * px : 0);
  const ex = side((w * c + h * s - w) / 2), ey = side((w * s + h * c - h) / 2);
  const room = `<wp:effectExtent l="${ex}" t="${ey}" r="${ex}" b="${ey}"/>`;
  return /<wp:effectExtent\b[^>]*\/>/.test(xml) ? xml.replace(/<wp:effectExtent\b[^>]*\/>/, room) : xml.replace(/(<wp:extent\b[^>]*\/>)/, `$1${room}`);
}
