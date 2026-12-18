// word/document.xml -> ProseMirror JSON.
// Recognised structure becomes editable nodes and marks; everything else is
// kept as raw XML (opaque nodes, `extra` attrs) so it can be written back.
import { shapesPad, shapeTurn, pictureFlip, turnedInside } from './shapes.js';
import { NS, kids, kid, attr, onOff, outerXml, nsDecls, textOf, parseXml, missingDecls, parseHtml, childNamed, elementKids, serializeXml, esc } from './xml.js';
import { chunkToWml } from './altchunk.js';
import { readPPr, hexColor } from './props.js';
import { EMU_PER_PX, TWIPS_PER_PX, emuToPx, twipsToPx } from './units.js';
import { placeVar, cssDecls, cssText } from './place.js';
import { biLevelFilter } from './texteffects.js';

// w:pPr children we model as attrs; all others go to `extra`.
const PPR_MODELLED = new Set(['pStyle', 'numPr', 'jc']);
// w:rPr children we model as marks; all others go to the `rextra` mark.
const RPR_MODELLED = new Set(['rStyle', 'rFonts', 'b', 'i', 'strike', 'color', 'sz', 'highlight', 'u', 'vertAlign']);
// Paragraph-level markers with no visible content.
export const ZERO_WIDTH = new Set(['bookmarkStart', 'bookmarkEnd', 'commentRangeStart', 'commentRangeEnd', 'permStart', 'permEnd', 'moveFromRangeStart', 'moveFromRangeEnd', 'moveToRangeStart', 'moveToRangeEnd']);

export function readDocument(docXml, { resolveImage = () => null, resolveLink = () => null, resolveChart = () => null, resolveShape = () => null, resolveChunk = null, chunkList = null, padShapes = false, compatMode = 15 } = {}) {
  sdtGroup = 0; // field keys are per document, so reading is repeatable
  chunkGroup = 0;
  const root = docXml.documentElement;
  const rootNs = nsDecls(root);
  const body = kid(root, 'body');
  if (!body) throw new Error('document.xml has no w:body');
  const ctx = { rootNs, resolveImage, resolveLink, resolveChart, resolveShape, resolveChunk, chunkList, padShapes, compatMode, xml: (el) => outerXml(el, rootNs) };

  let sectPr = null;
  const bodyKids = kids(body);
  // Each section's page, for drawings sized as a percentage of it (wp14:sizeRelH / sizeRelV).
  const sects = bodyKids.map((el) => (el.localName === 'sectPr' ? el : el.localName === 'p' ? kid(kid(el, 'pPr'), 'sectPr') : null)).filter(Boolean);
  ctx.pages = sects.map(pageBox);
  ctx.sect = 0;
  if (bodyKids.length && bodyKids[bodyKids.length - 1].localName === 'sectPr') sectPr = ctx.xml(bodyKids.pop());
  const content = readBlocks(bodyKids, ctx);
  if (!content.length) content.push({ type: 'paragraph' });
  stackDrawings(content);
  return { type: 'doc', attrs: { sectPr }, content };
}

/**
 * Floating drawings out of the flow (no wrapping) stacked as in Word: by their drawing order (wp:anchor relativeHeight,
 * higher on top), in front of the text or behind it. The browser stacks ones of the same z-index in document order,
 * which is Word's too when the drawing order follows the document; otherwise each gets a z-index by its rank, a picture
 * then staying under a text box drawn over it later in the document's history but earlier in its text.
 */
function stackDrawings(content) {
  const front = [], behind = [];
  const walk = (nodes) => {
    for (const n of nodes || []) {
      const z = n.type === 'image' && /z-index:(-?1)\b/.exec(n.attrs?.place || '');
      const rh = z && /<wp:anchor\b[^>]*\brelativeHeight="(\d+)"/.exec(n.attrs.xml || '');
      if (rh) (z[1] === '1' ? front : behind).push([Number(rh[1]), n]);
      walk(n.content);
    }
  };
  walk(content);
  for (const [list, sign] of [[front, 1], [behind, -1]]) {
    const sorted = [...list].sort((a, b) => a[0] - b[0]);
    if (sorted.every((e, i) => e === list[i])) continue; // already in drawing order
    // Front: 1 (lowest) upwards; behind: -1 (highest, nearest the text) downwards.
    sorted.forEach(([, n], i) => {
      const z = sign > 0 ? 1 + i : -(sorted.length - i);
      n.attrs.place = n.attrs.place.replace(/z-index:-?1\b/, `z-index:${z}`);
    });
  }
}

/** A header or footer part (w:hdr / w:ftr) as a doc. */
export function readStory(xmlDoc, { resolveImage = () => null, resolveLink = () => null, resolveChart = () => null, resolveShape = () => null, padShapes = false, compatMode = 15 } = {}, sectPrXml = null) {
  const root = xmlDoc.documentElement;
  const rootNs = nsDecls(root);
  // (padShapes: room drawn round an inline shape's arrowheads, as readDocument; for a shape inserted or changed in the
  // body, read as a story, so it's drawn as it will be when the document is opened again.)
  const ctx = { rootNs, resolveImage, resolveLink, resolveChart, resolveShape, padShapes, compatMode, xml: (el) => outerXml(el, rootNs) };
  // (A story read for the body (a shape moved or resized there): its drawings placed and sized on the body's page.)
  if (sectPrXml) { ctx.pages = [pageBox(parseXml(sectPrXml).documentElement)]; ctx.sect = 0; }
  const content = readBlocks(kids(root), ctx);
  stackDrawings(content);
  return { type: 'doc', content: content.length ? content : [{ type: 'paragraph' }] };
}

// Fragments saved inside tracked formatting changes (w:rPrChange, w:pPrChange), read back
// when such a change is rejected.
const FRAGMENT_NS = `xmlns:w="${NS.w}" xmlns:r="${NS.r}" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"`;
function fragment(xml) {
  const root = parseXml(`<w:root ${FRAGMENT_NS}${missingDecls(xml, ['w', 'r', 'w14', 'mc'])}>${xml}</w:root>`).documentElement;
  const ctx = { rootNs: nsDecls(root), resolveImage: () => null, resolveLink: () => null, resolveChart: () => null, resolveShape: () => null };
  ctx.xml = (el) => outerXml(el, ctx.rootNs);
  return { root, ctx };
}

/** Run marks (as JSON) for a w:rPr XML fragment. */
export function marksFromRPr(xml) {
  const { root, ctx } = fragment(xml || '');
  return rPrMarks(kid(root, 'rPr'), ctx);
}

/** Paragraph attrs (styleId, align, numId, ilvl, extra, view) for a w:pPr XML fragment. */
export function paragraphAttrsFromPPr(xml) {
  const { root, ctx } = fragment(`<w:p>${xml || ''}</w:p>`);
  return readParagraph(kid(root, 'p'), ctx).attrs;
}

let sdtGroup = 0;
/**
 * A block-level content control (w:sdt) around paragraphs and tables: its blocks are
 * read as usual and each carries the wrapper in `sdt`, so the writer can put it back.
 * Returns false (keep it opaque) when it holds anything else or another control.
 */
function sdtBlocks(el, ctx, out) {
  const content = kid(el, 'sdtContent');
  if (!content) return false;
  const inner = kids(content);
  // A control that only wraps another (a page-number gallery around a footer's table): one wrapper of both, written back as it was.
  if (inner.length === 1 && inner[0].namespaceURI === NS.w && inner[0].localName === 'sdt') {
    const sub = [];
    // (Not around a control of controls, a repeating section: its own w:sdt would be lost and this one written around
    // each item. Kept as it is instead.)
    if (!sdtBlocks(inner[0], ctx, sub) || sub.some((b) => b.attrs.sdt.parent)) return false;
    const head = kids(el).filter((c) => c !== content).map((c) => ctx.xml(c)).join('');
    for (const b of sub) {
      const s = b.attrs.sdt;
      out.push({ ...b, attrs: { ...b.attrs, sdt: { open: `<w:sdt>${head}<w:sdtContent>${s.open}`, close: `${s.close}</w:sdtContent></w:sdt>`, g: s.g } } });
    }
    return true;
  }
  // A control holding controls (a repeating section's items): each item's blocks read as above, the outer control their
  // parent (written back around them all, writer.js writeBlocks).
  if (inner.length > 1 && inner.every((c) => c.namespaceURI === NS.w && c.localName === 'sdt')) {
    const sub = [];
    for (const c of inner) {
      const one = [];
      if (!sdtBlocks(c, ctx, one) || one.some((b) => b.attrs.sdt.parent)) return false;
      sub.push(...one);
    }
    const head = kids(el).filter((c) => c !== content).map((c) => ctx.xml(c)).join('');
    const parent = { open: `<w:sdt>${head}<w:sdtContent>`, close: '</w:sdtContent></w:sdt>', g: ++sdtGroup };
    const items = new Map(); // (one object for each item's blocks, as for a control's own)
    for (const b of sub) {
      const s = b.attrs.sdt;
      if (!items.has(s)) items.set(s, { ...s, parent });
      out.push({ ...b, attrs: { ...b.attrs, sdt: items.get(s) } });
    }
    return true;
  }
  if (!inner.length || !inner.every((c) => c.namespaceURI === NS.w && (c.localName === 'p' || c.localName === 'tbl'))) return false;
  const blocks = readBlocks(inner, ctx);
  if (blocks.some((b) => b.attrs?.sdt)) return false;
  const head = kids(el).filter((c) => c !== content).map((c) => ctx.xml(c)).join('');
  const sdt = { open: `<w:sdt>${head}<w:sdtContent>`, close: '</w:sdtContent></w:sdt>', g: ++sdtGroup };
  for (const b of blocks) out.push({ ...b, attrs: { ...(b.attrs || {}), sdt } });
  return true;
}

function readBlocks(els, ctx) {
  const out = [];
  for (const el of els) {
    if (el.namespaceURI === NS.w && el.localName === 'p') {
      out.push(readParagraph(el, ctx));
      if (ctx.pages && kid(kid(el, 'pPr'), 'sectPr')) ctx.sect++; // the next paragraphs are in the next section
    }
    else if (el.namespaceURI === NS.w && el.localName === 'tbl') out.push(readTable(el, ctx));
    else if (el.namespaceURI === NS.w && el.localName === 'sdt' && sdtBlocks(el, ctx, out)) continue;
    else if (el.namespaceURI === NS.w && el.localName === 'altChunk' && chunkBlocks(el, ctx, out)) continue;
    else out.push({ type: 'opaque_block', attrs: { xml: ctx.xml(el), text: previewText(el), kind: el.localName } });
  }
  return out;
}

let chunkGroup = 0;
/**
 * Imported content (w:altChunk): its part (HTML or plain text) read as the paragraphs and tables Word makes of it
 * (altchunk.js). Each block carries `chunk`, one object for all of a chunk's blocks: the w:altChunk element as it was,
 * which a save writes back in their place while they're as they were read (docx.js keeps how that was). Returns false
 * (keep it opaque) for a part that can't be read: one missing, RTF, a whole document.
 */
function chunkBlocks(el, ctx, out) {
  const part = ctx.resolveChunk?.(el.getAttributeNS(NS.r, 'id'));
  if (!part) return false;
  const links = new Map();
  const wml = chunkToWml(part.text, part.kind, {
    parseHtml,
    list: (kind) => ctx.chunkList?.(kind) ?? null,
    style: (id) => ctx.styleId?.(id) ?? id,
    link: (href) => { const id = `odxChunkLink${links.size + 1}`; links.set(id, href); return id; },
  });
  if (wml == null) return false;
  let root;
  try { root = parseXml(`<w:root xmlns:w="${NS.w}" xmlns:r="${NS.r}"${missingDecls(wml, ['w', 'r'])}>${wml}</w:root>`).documentElement; } catch { return false; }
  const sub = { ...ctx, resolveLink: (id) => (links.has(id) ? links.get(id) : ctx.resolveLink(id)), xml: (e) => outerXml(e, nsDecls(root)) };
  const blocks = readBlocks(kids(root), sub);
  const fix = (n) => {
    for (const m of n.marks || []) if (m.type === 'link' && links.has(m.attrs.rId)) m.attrs.rId = null; // (a new link: saved with a relationship of its own)
    (n.content || []).forEach(fix);
  };
  const chunk = { xml: ctx.xml(el), g: ++chunkGroup };
  for (const b of blocks) { fix(b); out.push({ ...b, attrs: { ...(b.attrs || {}), chunk } }); }
  return true;
}

function previewText(el) {
  // Visible text of an unmodelled block, paragraph breaks kept.
  const ps = el.getElementsByTagNameNS(NS.w, 'p');
  if (!ps.length) return textOf(el).trim();
  return Array.from(ps).map((p) => Array.from(p.getElementsByTagNameNS(NS.w, 't')).map(textOf).join('')).join('\n');
}

// --- Paragraphs -----------------------------------------------------------

function readParagraph(p, ctx) {
  const pPr = kid(p, 'pPr');
  const attrs = { styleId: null, align: null, numId: null, ilvl: 0, extra: [], view: {} };
  if (pPr) {
    const props = readPPr(pPr);
    attrs.styleId = props.styleId ?? null;
    attrs.align = props.align ?? null;
    if (props.numId != null) {
      attrs.numId = props.numId;
      attrs.ilvl = props.ilvl;
    }
    for (const c of kids(pPr)) if (!(c.namespaceURI === NS.w && PPR_MODELLED.has(c.localName))) attrs.extra.push([c.localName, ctx.xml(c)]);
    for (const k of ['before', 'beforeAuto', 'after', 'afterAuto', 'line', 'lineRule', 'indLeft', 'indRight', 'indFirst', 'noHyph', 'contextualSpacing', 'keepNext', 'keepLines', 'widowControl', 'pageBreakBefore', 'borders', 'shading', 'tabs', 'bidi', 'outlineLvl']) if (props[k] != null) attrs.view[k] = props[k];
    // (outlineLvl for reading only, written back from extra: a level set on the paragraph itself is its heading level
    // in the navigation pane and a \u table of contents, as in Word (toc-u-only.docx's "Direct level 5").)
  }
  // Word's paragraph identities (w14:paraId, w14:textId) and revision-save ids (w:rsid*), written back as they were.
  const own = [...p.attributes].filter((a) => a.prefix !== 'xmlns' && a.name !== 'xmlns').map((a) => [a.name, a.value]);
  if (own.length) attrs.pattrs = own;
  const content = [];
  readInline(kids(p).filter((c) => c !== pPr), [], ctx, content);
  bandFloats(content);
  return content.length ? { type: 'paragraph', attrs, content } : { type: 'paragraph', attrs };
}

function readInline(els, marks, ctx, out) {
  for (const el of els) {
    const name = el.namespaceURI === NS.w ? el.localName : null;
    switch (name) {
      case 'r':
        readRun(el, marks, ctx, out);
        break;
      case 'sdt': {
        // An inline content control (form field): its runs are read normally, marked as belonging to it.
        let content = kid(el, 'sdtContent');
        if (!content || marks.some((m) => m.type === 'sdt')) { out.push(opaque(ctx.xml(el), textOf(el), 'sdt', marks)); break; }
        // A control whose content is only another control (a form's field in a field): one field, the inner control's,
        // its runs read as they are; the outer controls are kept as wrappers for saving. (Word draws the runs in their own
        // formatting, not a control's w:sdtPr/w:rPr: ctl-nested.docx, the outer control's rPr 8pt, the runs' 10pt.)
        let cur = el;
        const outer = [];
        for (;;) {
          const only = kids(content);
          const next = only.length === 1 && only[0].namespaceURI === NS.w && only[0].localName === 'sdt' ? only[0] : null;
          const nextContent = next && kid(next, 'sdtContent');
          if (!nextContent) break;
          const opr = kid(cur, 'sdtPr'), oend = kid(cur, 'sdtEndPr');
          outer.push([opr ? ctx.xml(opr) : '', oend ? ctx.xml(oend) : '']);
          cur = next;
          content = nextContent;
        }
        const pr = kid(cur, 'sdtPr');
        const endPr = kid(cur, 'sdtEndPr');
        const prXml = pr ? ctx.xml(pr) : '';
        const before = out.length;
        const field = { type: 'sdt', attrs: { key: ++sdtGroup, pr: prXml, endPr: endPr ? ctx.xml(endPr) : '', ...fieldInfo(prXml), phText: /<w:showingPlcHdr(?![^>]*w:val="(?:0|false)")/.test(prXml) ? textOf(content) : null, ...(outer.length ? { outer } : {}) } };
        readInline(kids(content), [...marks, field], ctx, out);
        if (out.length === before) { out.length = before; out.push(opaque(ctx.xml(el), '', 'sdt', marks)); }
        break;
      }
      case 'hyperlink': {
        const extra = {};
        for (const a of Array.from(el.attributes)) if (!/^(r:id|w:anchor|xmlns)/.test(a.name)) extra[a.name] = a.value;
        const rId = el.getAttributeNS(NS.r, 'id') || null;
        const link = { type: 'link', attrs: { rId, href: rId ? ctx.resolveLink(rId) : null, anchor: attr(el, 'anchor'), extra: Object.keys(extra).length ? extra : null } };
        readInline(kids(el), [...marks, link], ctx, out);
        break;
      }
      case 'ins':
      case 'del':
      case 'moveTo':
      case 'moveFrom': {
        // Moved text is a deletion where it was and an insertion where it went, flagged as a move.
        const move = name === 'moveTo' || name === 'moveFrom';
        const type = name === 'moveTo' ? 'ins' : name === 'moveFrom' ? 'del' : name;
        // (Word 2023's true UTC time beside its wall-clock w:date, w16du:dateUtc: kept, and the time shown.)
        const utc = el.getAttributeNS('http://schemas.microsoft.com/office/word/2023/wordml/word16du', 'dateUtc');
        const rev = { type, attrs: { id: attr(el, 'id'), author: attr(el, 'author'), date: attr(el, 'date'), ...(utc ? { dateUtc: utc } : {}), ...(move ? { move: true } : {}) } };
        readInline(kids(el), [...marks, rev], ctx, out);
        break;
      }
      case 'proofErr':
        break; // spell-check markers; Word regenerates them
      case 'smartTag':
      case 'customXml':
        readInline(kids(el).filter((c) => c.localName !== 'smartTagPr' && c.localName !== 'customXmlPr'), marks, ctx, out);
        break;
      default: {
        const kind = el.localName;
        const text = ZERO_WIDTH.has(kind) ? '' : textOf(el);
        out.push(opaque(ctx.xml(el), text, kind, marks));
      }
    }
  }
}

/** Name and kind of a content control from its w:sdtPr XML. */
export function fieldInfo(prXml) {
  const a = (re) => (re.exec(prXml) || [])[1] ?? null;
  const kind = /<w14:checkbox\b/.test(prXml) ? 'checkbox' : /<w:dropDownList\b/.test(prXml) ? 'dropdown' : /<w:comboBox\b/.test(prXml) ? 'combobox'
    : /<w:date\b/.test(prXml) ? 'date' : /<w:picture\b/.test(prXml) ? 'picture' : /<w:text\b/.test(prXml) ? 'text' : 'richText';
  return { tag: a(/<w:tag\b[^>]*w:val="([^"]*)"/), alias: a(/<w:alias\b[^>]*w:val="([^"]*)"/), kind };
}

function opaque(xml, text, kind, marks) {
  const node = { type: 'opaque_inline', attrs: { xml, text, kind } };
  const keep = marks.filter((m) => m.type === 'link' || m.type === 'ins' || m.type === 'del' || m.type === 'sdt');
  if (keep.length) node.marks = keep;
  return node;
}

function readRun(r, outer, ctx, out) {
  const rPr = kid(r, 'rPr');
  const marks = [...outer, ...rPrMarks(rPr, ctx)];
  const rPrXml = rPr ? ctx.xml(rPr) : '';
  const push = (node) => {
    if (marks.length) node.marks = marks;
    out.push(node);
  };
  for (const c of kids(r)) {
    if (c === rPr) continue;
    const name = c.namespaceURI === NS.w || c.localName === 'AlternateContent' ? c.localName : null;
    // Fields as they open, divide and close (w:fldChar): text inside a field's code, the result of a field nested in it
    // (an IF around a PAGE), is part of the code, not shown (kept as it was).
    if (name === 'fldChar') {
      const t = attr(c, 'fldCharType');
      ctx.fields ||= [];
      if (t === 'begin') ctx.fields.push('code');
      else if (t === 'separate' && ctx.fields.length) ctx.fields[ctx.fields.length - 1] = 'result';
      else if (t === 'end') ctx.fields.pop();
    }
    if ((name === 't' || name === 'tab') && ctx.fields?.includes('code')) {
      out.push(opaque(`<w:r>${rPrXml}${ctx.xml(c)}</w:r>`, '', name, outer));
      continue;
    }
    switch (name) {
      case 't':
      case 'delText': {
        // A literal tab inside w:t displays as a tab in Word.
        textOf(c).split('\t').forEach((t, i) => {
          if (i) push({ type: 'tab' });
          if (t) push({ type: 'text', text: t });
        });
        break;
      }
      case 'tab':
        push({ type: 'tab' });
        break;
      case 'br':
      case 'cr':
        push({ type: 'hard_break', attrs: { type: attr(c, 'type'), clear: attr(c, 'clear') } });
        break;
      case 'noBreakHyphen':
        push({ type: 'text', text: '‑' });
        break;
      case 'softHyphen':
        push({ type: 'text', text: '­' });
        break;
      case 'lastRenderedPageBreak':
        break; // layout cache written by Word; safe to drop
      case 'drawing':
      case 'pict':
      case 'object':
      case 'AlternateContent': {
        const img = readGraphic(c, ctx, rPrXml);
        if (img) {
          if (img.type === 'opaque_inline') img.attrs.xml = `<w:r>${rPrXml}${ctx.xml(c)}</w:r>`;
          const keep = marks.filter((m) => m.type === 'link' || m.type === 'ins' || m.type === 'del' || m.type === 'sdt');
          if (keep.length) img.marks = keep;
          out.push(img);
          break;
        }
      }
      // fall through: anything else stays opaque, showing its text
      default: {
        const xml = `<w:r>${rPrXml}${ctx.xml(c)}</w:r>`;
        // Graphics show only their text boxes' text (once: the fallback repeats it), never offsets or other values.
        const graphicText = (g) => g.getElementsByTagNameNS(NS.w, 't').length ? previewText(g) : '';
        const text = c.localName === 'instrText' || c.localName === 'delInstrText' || c.localName === 'fldChar' ? ''
          : c.localName === 'sym' ? symChar(c)
          : c.localName === 'AlternateContent' ? graphicText(byLocal(c, 'Choice')[0] || c)
          : ['drawing', 'pict', 'object'].includes(c.localName) ? graphicText(c) : textOf(c);
        out.push(opaque(xml, text, c.localName, outer));
      }
    }
  }
}

const byLocal = (el, name) => [...el.getElementsByTagName('*')].filter((e) => e.localName === name);

/**
 * A w:drawing, w:pict or mc:AlternateContent run child as an image node when we can draw it,
 * else as a blank box of its size (inline graphics) so the page lays out like Word's.
 * Returns null to fall back to a plain opaque node (floating text boxes keep showing their text).
 */
function readGraphic(el, ctx, rPrXml) {
  let drawing = el.localName === 'drawing' ? el : null;
  // An embedded OLE object (w:object) shows its VML preview picture, like w:pict.
  let pict = el.localName === 'pict' || el.localName === 'object' ? el : null;
  if (el.localName === 'AlternateContent') {
    const choice = byLocal(el, 'Choice')[0];
    const fallback = byLocal(el, 'Fallback')[0];
    drawing = (choice && byLocal(choice, 'drawing')[0]) || (fallback && byLocal(fallback, 'drawing')[0]) || null;
    pict = (fallback && byLocal(fallback, 'pict')[0]) || null;
    if (!drawing && !pict) return null;
  }
  if (drawing && ctx.pages?.length) relativeSize(drawing, ctx.pages[Math.min(ctx.sect, ctx.pages.length - 1)]);
  const xml = `<w:r>${rPrXml}${ctx.xml(el)}</w:r>`;
  if (drawing) {
    const img = readDrawing(drawing, ctx, rPrXml);
    if (img) return (img.attrs.xml = xml), img;
  }
  if (pict) {
    // A horizontal rule (Insert > Horizontal Line, and in documents exported from other editors): a filled bar across the column.
    const hr = byLocal(pict, 'rect').find((r) => r.getAttributeNS('urn:schemas-microsoft-com:office:office', 'hr') === 't');
    if (hr) {
      const h = /height:\s*([\d.]+)pt/.exec(hr.getAttribute('style') || '');
      const fill = /^#?[0-9a-f]{6}$/i.test(hr.getAttribute('fillcolor') || '') ? hr.getAttribute('fillcolor').replace('#', '') : 'a0a0a0';
      const src = `data:image/svg+xml,${encodeURIComponent(`<svg xmlns="http://www.w3.org/2000/svg" width="1" height="1"><rect width="1" height="1" fill="#${fill}"/></svg>`)}`;
      // Wider than any column: the image's max-width trims it to the column, the height stays.
      return { type: 'image', attrs: { xml, src, width: 4000, height: Math.max(1, Math.round((h ? Number(h[1]) : 1.5) * 4 / 3)), alt: '', place: 'vertical-align:baseline' } };
    }
    const wm = watermark(pict, ctx);
    if (wm) return { type: 'image', attrs: { xml, ...wm } };
    const data = byLocal(pict, 'imagedata').find((d) => d.getAttributeNS(NS.r, 'id'));
    const shape = data && data.parentNode;
    const css = (shape && shape.getAttribute && shape.getAttribute('style')) || '';
    const len = (k) => {
      const m = new RegExp(`(?:^|;)\\s*${k}:\\s*([\\d.]+)(pt|in|px)?`).exec(css);
      return m ? Math.round(Number(m[1]) * ({ in: 96, px: 1 }[m[2]] || 4 / 3)) : null;
    };
    const src = data && ctx.resolveImage(data.getAttributeNS(NS.r, 'id'));
    const alt = data && (data.getAttributeNS('urn:schemas-microsoft-com:office:office', 'title') || '');
    if (src && !/position:\s*absolute/.test(css)) return { type: 'image', attrs: { xml, src, width: len('width'), height: len('height'), alt } };
    // A floating VML picture (older Word files): placed from the column (or page) by its margins, like a wrapNone drawing.
    if (src) {
      const off = (k) => { const m = new RegExp(`(?:^|;)\\s*${k}:\\s*(-?[\\d.]+)(pt|in|px)?`).exec(css); return m ? Math.round(Number(m[1]) * ({ in: 96, px: 1 }[m[2]] || 4 / 3)) : 0; };
      const x = off('margin-left');
      const fromPage = /mso-position-horizontal-relative:\s*page/.test(css);
      const z = (/z-index:\s*(-?\d+)/.exec(css) || [])[1];
      const left = fromPage ? `left:${x}px;` : `left:calc(var(--odx-page-left, 96px) + ${x}px);`;
      const place = `position:absolute;${left}margin-top:${off('margin-top')}px;z-index:${z && Number(z) < 0 ? -1 : 1}`;
      return { type: 'image', attrs: { xml, src, width: len('width'), height: len('height'), alt, place } };
    }
    // An inline VML shape or group with no picture (text boxes framed on a form): its box in the line, the size its
    // style gives, as Word lays it out; its text shown in it. (Unsized, its text took the room it wrapped to: a sample's
    // 146pt group of two boxes 42px short, the page's foot under it that much higher than Word's.)
    const top = [...pict.childNodes].find((n) => n.nodeType === 1 && n.localName !== 'shapetype' && n.namespaceURI === 'urn:schemas-microsoft-com:vml');
    const vcss = (top && top.getAttribute('style')) || '';
    const vlen = (k) => { const m = new RegExp(`(?:^|;)\\s*${k}:\\s*([\\d.]+)(pt|in|px)?\\s*(?:;|$)`).exec(vcss); return m ? Math.round(Number(m[1]) * ({ in: 96, px: 1 }[m[2]] || 4 / 3)) : null; };
    const vw = vlen('width'), vh = vlen('height');
    // A floating VML text box (position:absolute with a v:textbox: older Word files, and forms made from PDFs, whose
    // headers and footers hold each line in one placed against the page): drawn at its place, out of the flow, as the
    // DrawingML text box it stands for. Its text had been shown in its paragraph's line (sample 1113's form footers taking
    // room from the body: a page's last lines on a page of their own, every page after it a page late).
    if (top && /position:\s*absolute/.test(vcss)) {
      const dml = vmlTextBoxDrawing(top, ctx);
      const img = dml && readDrawing(dml, ctx, rPrXml);
      // A shape with no text wrapped top and bottom (a band, a ruled line), placed down from its paragraph: drawn at its
      // place as a float that takes no width, so its paragraph's own lines above it stay, and its paragraph holds it
      // (editor.css), so what follows starts under it, as Word sets them (..andshape-word b01-b03: an empty paragraph's
      // line over a band 14pt down, a ruled line 15pt under a line of text, the next paragraph under each; sample 1113
      // pages 6 and 66). As a block it took its paragraph's text below it; not drawn, the text after it ran over it.
      // (A whole line of the next paragraph that fits between this one and the band stays above it in Word, b04: not so.)
      const textless = dml && ![...dml.getElementsByTagName('*')].some((e) => e.localName === 'txbx');
      // (One starting within its paragraph's first line, under 15px down, takes that line under it in Word, b03 and b05:
      // a block first in its paragraph, as bandFloats sets one.)
      const down = parseFloat(/^display:block;margin-top:\s*(?:calc\()?(-?[\d.]+)px/.exec(img?.attrs.place || '')?.[1]);
      if (img && textless && down >= 15) {
        const pl = img.attrs.place;
        const ml = /margin-left:\s*(calc\([^;]*\)|-?[\d.]+px)/.exec(pl)?.[1] || '0px';
        const w = Number(img.attrs.width) || 0;
        // (Not the next paragraph's space before again under it, fromParagraphTop's --odx-sbtb: that paragraph keeps its
        // own, after its paragraph that holds the band.)
        const own = pl.replace(/^display:block;/, 'float:left;').replace(/(margin-bottom:)calc\((-?[\d.]+px) \+ min\(var\(--odx-sbtb[^;]*/, '$1$2');
        img.attrs.place = own + `;margin-right:calc(-1 * (${w}px + ${ml}));--odx-bandfloat:1`;
        img.attrs.xml = xml;
        return img;
      }
      // (Under 15px down: the block keeps its paragraph's own line under it, --odx-band, an empty paragraph's too, b03.)
      if (img && textless && down < 15) { img.attrs.place += ';--odx-band:1'; img.attrs.xml = xml; return img; }
      if (img) {
        // (Its place down the page to the hundredth of a px, as VML gives it in fractions of a point: a footer's 7pt
        // line at 736.1pt had been 0.5px high, rounded.)
        const ay = dml.getElementsByTagNameNS(NS.wp, 'positionV')[0]?.getElementsByTagNameNS(NS.wp, 'posOffset')[0];
        if (ay) img.attrs.place = img.attrs.place.replace(/--odx-ay:-?[\d.]+px/, `--odx-ay:${Math.round(emuToPx(Number(ay.textContent)) * 100) / 100}px`);
        img.attrs.xml = xml;
        return img;
      }
    }
    // An inline one of text boxes: drawn as the DrawingML Word would save for it, each box at its place (vmlInlineDrawing).
    if (top && !/position:\s*absolute/.test(vcss)) {
      const dml = vmlInlineDrawing(top, ctx);
      const img = dml && readDrawing(dml, ctx, rPrXml);
      // (At its own size on a line narrower than it, as Word sets it, running past the line's end: sample 1113's titled
      // box in a centred paragraph of a table cell, drawn at the line's width, its text a third of its size.)
      if (img) return (img.attrs.xml = xml), (img.attrs.place = `${img.attrs.place ? `${img.attrs.place};` : ''}max-width:none`), img;
    }
    if (top && !/position:\s*absolute/.test(vcss) && vw > 0 && vh > 0 && vw < 5000 && vh < 5000 && pict.getElementsByTagNameNS(NS.w, 't').length) {
      return { type: 'opaque_inline', attrs: { xml, text: previewText(pict), kind: 'pict', width: vw, height: vh } };
    }
  }
  const inline = drawing && byLocal(drawing, 'inline')[0];
  const extent = inline && byLocal(inline, 'extent')[0];
  if (!extent) return null;
  const px = (v) => Math.round(emuToPx(v));
  return { type: 'opaque_inline', attrs: { xml, text: '', kind: 'drawing', width: px(extent.getAttribute('cx')), height: px(extent.getAttribute('cy')) } };
}

/**
 * A floating VML text box (v:shape, v:rect or v:roundrect with position:absolute and a v:textbox) as the w:drawing
 * Word would save for it today: wp:anchor at the shape's place (its margin-left/top against the page, the margin or its
 * paragraph, or aligned), its size, wrapping (w10:wrap) and z-order, and a wps:wsp of its fill, outline, insets and text.
 * A group of them (v:group) too, as a wpg:wgp. Null for any other VML (a turned or flipped one, vertical text, WordArt,
 * a picture): those keep what they had.
 */
function vmlTextBoxDrawing(shape, ctx) {
  const group = shape.localName === 'group';
  // (A box with no text too where it's wrapped top and bottom, a band the text keeps clear of: readGraphic.)
  const band = elementKids(shape).find((n) => n.localName === 'wrap')?.getAttribute('type') === 'topAndBottom';
  const s = group ? null : vmlShape(shape, !band);
  if (!group && !s) return null;
  const css = shape.getAttribute('style') || '';
  const prop = s ? s.prop : (k) => new RegExp(`(?:^|;)\\s*${k}\\s*:\\s*([^;]*)`).exec(css)?.[1].trim() ?? null;
  const emu = vmlEmu;
  const cx = emu(prop('width')), cy = emu(prop('height'));
  if (!(cx > 0 && cy > 0 && cx < 5e7 && cy < 5e7)) return null;
  // (A group of text boxes, a form's titled box: its shapes in a wpg:wgp, each at its place: vmlGroup.)
  const g = group && !Number(parseFloat(prop('rotation') || 0)) && !/[xy]/.test(prop('flip') || '') ? vmlGroup(shape, cx, cy) : null;
  if (group && !g) return null;
  const H_REL = { page: 'page', margin: 'margin', text: 'column', char: 'character', 'left-margin-area': 'leftMargin', 'right-margin-area': 'rightMargin', 'inner-margin-area': 'insideMargin', 'outer-margin-area': 'outsideMargin' };
  const V_REL = { page: 'page', margin: 'margin', text: 'paragraph', line: 'line', 'top-margin-area': 'topMargin', 'bottom-margin-area': 'bottomMargin', 'inner-margin-area': 'insideMargin', 'outer-margin-area': 'outsideMargin' };
  const hRel = H_REL[prop('mso-position-horizontal-relative')] || 'column';
  const vRel = V_REL[prop('mso-position-vertical-relative')] || 'paragraph';
  const hAlign = ['left', 'center', 'right', 'inside', 'outside'].find((a) => a === prop('mso-position-horizontal'));
  const vAlign = ['top', 'center', 'bottom', 'inside', 'outside'].find((a) => a === prop('mso-position-vertical'));
  const pos = (axis, rel, align, a, b) => `<wp:position${axis} relativeFrom="${rel}">${align ? `<wp:align>${align}</wp:align>` : `<wp:posOffset>${emu(prop(a)) + emu(prop(b))}</wp:posOffset>`}</wp:position${axis}>`;
  // Wrapping: none unless w10:wrap says (square, tight and through wrap square, as Word draws a box's rectangle).
  const w10 = elementKids(shape).find((n) => n.localName === 'wrap');
  const type = w10?.getAttribute('type');
  const side = { left: 'left', right: 'right', largest: 'largest' }[w10?.getAttribute('side')] || 'bothSides';
  const wrap = type === 'topAndBottom' ? '<wp:wrapTopAndBottom/>' : ['square', 'tight', 'through'].includes(type) ? `<wp:wrapSquare wrapText="${side}"/>` : '<wp:wrapNone/>';
  const dist = (k, d) => (prop(`mso-wrap-distance-${k}`) != null ? Math.max(0, emu(prop(`mso-wrap-distance-${k}`))) : d);
  const behind = Number(prop('z-index')) < 0 ? 1 : 0;
  const xml = `<w:drawing><wp:anchor distT="${dist('top', 0)}" distB="${dist('bottom', 0)}" distL="${dist('left', 114300)}" distR="${dist('right', 114300)}" simplePos="0" relativeHeight="0" behindDoc="${behind}" locked="0" layoutInCell="1" allowOverlap="1">`
    + `<wp:simplePos x="0" y="0"/>${pos('H', hRel, hAlign, 'margin-left', 'left')}${pos('V', vRel, vAlign, 'margin-top', 'top')}<wp:extent cx="${cx}" cy="${cy}"/><wp:effectExtent l="0" t="0" r="0" b="0"/>${wrap}<wp:docPr id="1" name="${esc(shape.getAttribute('id') || 'Text Box')}"/>`
    + `<a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/${g ? `wordprocessingGroup">${g.xml}` : `wordprocessingShape">${s.wsp(0, 0, cx, cy)}`}</a:graphicData></a:graphic></wp:anchor></w:drawing>`;
  return drawingEl(xml);
}

/**
 * An inline VML text box, or an inline VML group of text boxes and plain boxes (forms made from PDFs: a titled box drawn
 * as a group of two), as the inline w:drawing Word would save for it today: a wps:wsp, or a wpg:wgp whose shapes keep
 * their places in the group's coordinates (v:group coordsize, coordorigin). Each box is then drawn at its place, as
 * Word does, not its text from the group's top in file order (sample 1113's box titles under their
 * boxes' text). Null for anything else (a picture, a line, a group inside the group, lengths in units): it keeps what
 * it had.
 */
function vmlInlineDrawing(top, ctx) {
  const css = top.getAttribute('style') || '';
  const prop = (k) => new RegExp(`(?:^|;)\\s*${k}\\s*:\\s*([^;]*)`).exec(css)?.[1].trim() ?? null;
  const own = vmlShape(top, false);
  const emu = own ? own.emu : vmlEmu;
  const cx = emu(prop('width')), cy = emu(prop('height'));
  if (!(cx > 0 && cy > 0 && cx < 5e7 && cy < 5e7) || Number(parseFloat(prop('rotation') || 0)) || /[xy]/.test(prop('flip') || '')) return null;
  // (Its outlines' outer halves, past its box, take room on its line too, as an effect extent: Word's prints of
  // vmlgroup-word's groups, the line under a group of 1.44pt outlines 1.9px lower than under one of none.)
  let half = 0;
  const inline = (uri, body) => `<w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent cx="${cx}" cy="${cy}"/><wp:effectExtent l="${half}" t="${half}" r="${half}" b="${half}"/><wp:docPr id="1" name="${esc(top.getAttribute('id') || 'Group')}"/><a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/${uri}">${body}</a:graphicData></a:graphic></wp:inline></w:drawing>`;
  if (top.localName !== 'group') return own && own.text ? ((half = own.half), drawingEl(inline('wordprocessingShape', own.wsp(0, 0, cx, cy)))) : null;
  const g = vmlGroup(top, cx, cy);
  if (!g) return null;
  half = g.half;
  return drawingEl(inline('wordprocessingGroup', g.xml));
}

/**
 * A VML group (v:group) of text boxes and plain boxes as a wpg:wgp of `cx` x `cy` EMUs, its shapes at their places in
 * its coordinates (coordsize, coordorigin), and `half`, its widest outline's outer half (EMUs). Null for anything else
 * in it (a picture, a line, a group inside the group, lengths in units) or none of them text boxes.
 */
function vmlGroup(top, cx, cy) {
  const pair = (v, d) => { const p = (v || '').split(',').map((x) => x.trim()); const n = p.map((x) => (/^-?\d+(\.\d+)?$/.test(x) ? Number(x) : NaN)); return [Number.isFinite(n[0]) ? n[0] : d[0], Number.isFinite(n[1]) ? n[1] : d[1]]; };
  const [ow, oh] = pair(top.getAttribute('coordsize'), [1000, 1000]);
  const [ox, oy] = pair(top.getAttribute('coordorigin'), [0, 0]);
  if (!(ow > 0 && oh > 0)) return null;
  const kids = elementKids(top).filter((n) => n.namespaceURI === 'urn:schemas-microsoft-com:vml' && !['shapetype', 'stroke', 'fill', 'path', 'shadow', 'textbox'].includes(n.localName));
  if (!kids.length || kids.length > 50) return null;
  const shapes = [];
  let half = 0;
  for (const k of kids) {
    const s = vmlShape(k, true, false);
    if (!s) return null;
    // Its place and size in the group's coordinates: bare numbers only (a length in units isn't in them).
    const num = (v) => (/^\s*-?\d+(\.\d+)?\s*$/.test(v || '') ? Number(v) : null);
    const [l, t, w, h] = ['left', 'top', 'width', 'height'].map((a) => num(s.prop(a)));
    if ([l, t, w, h].some((v) => v == null) || !(w > 0 && h > 0)) return null;
    shapes.push(s.wsp(Math.round(l), Math.round(t), Math.round(w), Math.round(h)));
    half = Math.max(half, s.half);
  }
  if (!shapes.some((x) => x.includes('<wps:txbx>'))) return null;
  return { half, xml: `<wpg:wgp><wpg:cNvGrpSpPr/><wpg:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${cx}" cy="${cy}"/><a:chOff x="${Math.round(ox)}" y="${Math.round(oy)}"/><a:chExt cx="${Math.round(ow)}" cy="${Math.round(oh)}"/></a:xfrm></wpg:grpSpPr>${shapes.join('')}</wpg:wgp>` };
}

// A VML length (pt, in, cm, mm, pc, em or px; a bare number is px) in EMUs, bounded.
const VML_UNIT = { pt: 12700, in: 914400, cm: 360000, mm: 36000, pc: 152400, px: EMU_PER_PX, '': EMU_PER_PX };
export function vmlEmu(v) {
  // (Trimmed first, one run of spaces left to match: two around an optional unit split a long run of them in n ways.)
  const m = /^(-?[\d.]+)\s*(pt|in|cm|mm|pc|px)?$/.exec(String(v || '').trim());
  const n = m ? Number(m[1]) * VML_UNIT[m[2] || ''] : 0;
  return Number.isFinite(n) ? Math.round(Math.max(-1e9, Math.min(1e9, n))) : 0;
}

/**
 * A VML box (v:shape, v:rect or v:roundrect; `needText`: with a v:textbox; `sized`: of a size of its own, not a group's
 * shape's in the group's coordinates) read for a wps:wsp: its style's properties,
 * its size (EMUs) and `wsp(x, y, cx, cy)`, the shape at that place and size with its fill, outline, insets and text.
 * Null for a turned or flipped one, vertical text, WordArt or a picture.
 */
function vmlShape(shape, needText, sized = true) {
  if (!['shape', 'rect', 'roundrect'].includes(shape.localName)) return null;
  const tb = elementKids(shape).find((n) => n.localName === 'textbox');
  const content = tb && elementKids(tb).find((n) => n.localName === 'txbxContent');
  if (needText && !content) return null;
  if (elementKids(shape).some((n) => ['imagedata', 'textpath'].includes(n.localName))) return null;
  // (One with no text drawn as its box: a plain shape, or one whose path is a single straight line, a ruled line; any
  // other path keeps what it had.)
  const path = (shape.getAttribute('path') || '').replace(/\s+/g, '');
  if (!content && path && !/^m-?\d+,-?\d+l-?\d+,-?\d+(x)?e$/.test(path)) return null;
  const css = shape.getAttribute('style') || '';
  const prop = (k) => new RegExp(`(?:^|;)\\s*${k}\\s*:\\s*([^;]*)`).exec(css)?.[1].trim() ?? null;
  if (Number(parseFloat(prop('rotation') || 0)) || /[xy]/.test(prop('flip') || '') || /vertical|rotate/i.test(prop('layout-flow') || '') || (tb && /vertical|rotate/.test(tb.getAttribute('style') || ''))) return null;
  const emu = vmlEmu;
  const cx = emu(prop('width')), cy = emu(prop('height'));
  if (needText && sized && !(cx > 0 && cy > 0 && cx < 5e7 && cy < 5e7)) return null;
  // Fill and outline: VML's are on (white, a 0.75pt black line) unless the shape or its v:fill / v:stroke says not.
  const sub = (k) => elementKids(shape).find((n) => n.localName === k);
  const off = (el, a) => /^(f|false|0)$/i.test(el?.getAttribute(a) || '');
  const hex = (c, d) => { const m = /^#?([0-9a-f]{6})\b/i.exec(c || ''); if (m) return m[1]; const n = { white: 'FFFFFF', black: '000000' }[(c || '').split(' ')[0].toLowerCase()]; return n || d; };
  const fill = off(shape, 'filled') || off(sub('fill'), 'on') ? '<a:noFill/>' : `<a:solidFill><a:srgbClr val="${hex(shape.getAttribute('fillcolor'), 'FFFFFF')}"/></a:solidFill>`;
  const lineW = Math.max(0, Math.min(1e6, emu(shape.getAttribute('strokeweight') || '0.75pt')));
  const line = off(shape, 'stroked') || off(sub('stroke'), 'on') ? '<a:ln><a:noFill/></a:ln>' : `<a:ln w="${lineW}"><a:solidFill><a:srgbClr val="${hex(shape.getAttribute('strokecolor'), '000000')}"/></a:solidFill></a:ln>`;
  // Insets (v:textbox inset: left, top, right, bottom; an empty one Word's default).
  const ins = (tb?.getAttribute('inset') || '').split(',');
  const inset = (i, d) => (ins[i] != null && ins[i].trim() !== '' ? Math.max(0, emu(ins[i].trim())) : d);
  const anchor = { middle: 'ctr', bottom: 'b' }[prop('v-text-anchor')] || 't';
  const fit = tb && /mso-fit-shape-to-text:\s*t/.test(tb.getAttribute('style') || '') ? '<a:spAutoFit/>' : '';
  const geom = shape.localName === 'roundrect' ? 'roundRect' : 'rect';
  const text = content ? `<wps:txbx>${serializeXml(content)}</wps:txbx>` : '';
  const wsp = (x, y, w, h) => `<wps:wsp><wps:spPr><a:xfrm><a:off x="${x}" y="${y}"/><a:ext cx="${w}" cy="${h}"/></a:xfrm><a:prstGeom prst="${geom}"><a:avLst/></a:prstGeom>${fill}${line}</wps:spPr>`
    + `${text}<wps:bodyPr lIns="${inset(0, 91440)}" tIns="${inset(1, 45720)}" rIns="${inset(2, 91440)}" bIns="${inset(3, 45720)}" anchor="${anchor}">${fit}</wps:bodyPr></wps:wsp>`;
  const stroked = !(off(shape, 'stroked') || off(sub('stroke'), 'on'));
  return { prop, emu, cx, cy, text: !!content, wsp, half: stroked ? Math.round(lineW / 2) : 0 };
}

/** A w:drawing element from its XML, or null. */
function drawingEl(xml) {
  let el;
  try { el = parseXml(xml.replace('<w:drawing>', `<w:drawing${missingDecls(xml)}>`)).documentElement; } catch { return null; }
  return el && el.localName === 'drawing' ? el : null;
}

/**
 * Word's watermark (Design > Watermark): a VML shape in a header, floating behind the text. Text (WordArt: its string
 * fitted to the shape, in its colour and opacity) is drawn into a picture; a picture is washed out (its gain).
 * Returned as an image's attrs, `--odx-wm` in its style: pages.js puts it on each page, centred on the margins (or
 * where the shape says), behind the text. Null for any other shape.
 */
function watermark(pict, ctx) {
  const shape = byLocal(pict, 'shape').find((s) => /position:\s*absolute/.test(s.getAttribute('style') || '') && (/water\s*mark/i.test(s.getAttribute('id') || '') || byLocal(s, 'textpath').some((t) => t.getAttribute('string'))));
  if (!shape) return null;
  const css = shape.getAttribute('style') || '';
  const len = (k) => { const m = new RegExp(`(?:^|;)\\s*${k}:\\s*(-?[\\d.]+)(pt|in|px)?`).exec(css); return m ? Number(m[1]) * ({ in: 96, px: 1 }[m[2]] || 4 / 3) : null; };
  const w = len('width'), h = len('height');
  if (!(w > 0 && h > 0 && w < 5000 && h < 5000)) return null; // (a watermark is about a page in size: anything far past it isn't one)
  const frac = (v) => (v == null || v === '' ? null : /f$/.test(v) ? parseInt(v, 10) / 65536 : Number(v));
  const at = (axis) => {
    const pos = new RegExp(`mso-position-${axis}:\\s*(\\w+)`).exec(css)?.[1];
    const rel = new RegExp(`mso-position-${axis}-relative:\\s*(\\w+)`).exec(css)?.[1] || 'margin';
    return `--odx-wm-${axis[0]}:${pos === 'center' ? 'center' : len(axis === 'horizontal' ? 'margin-left' : 'margin-top') || 0};--odx-wm-${axis[0]}rel:${rel === 'page' ? 'page' : 'margin'}`;
  };
  const rot = Number(/rotation:\s*(-?[\d.]+)/.exec(css)?.[1] || 0);
  let place = `position:absolute;left:0;top:0;pointer-events:none;--odx-wm:1;${at('horizontal')};${at('vertical')}${rot ? `;transform:rotate(${rot}deg)` : ''}`;
  const tp = byLocal(shape, 'textpath').find((t) => t.getAttribute('string'));
  if (tp) {
    const text = tp.getAttribute('string');
    const fill = byLocal(shape, 'fill')[0];
    const src = textPicture(text, /font-family:\s*"?([^";]+)/.exec(tp.getAttribute('style') || '')?.[1] || 'Calibri', /font-weight:\s*bold/.test(tp.getAttribute('style') || ''), (shape.getAttribute('fillcolor') || 'silver').replace(/ \[\d+\]$/, ''), frac(fill?.getAttribute('opacity')) ?? 1, w, h);
    return src ? { src, width: Math.round(w), height: Math.round(h), alt: '', place } : null;
  }
  const data = byLocal(shape, 'imagedata').find((d) => d.getAttributeNS(NS.r, 'id'));
  const src = data && ctx.resolveImage(data.getAttributeNS(NS.r, 'id'));
  if (!src) return null;
  const gain = frac(data.getAttribute('gain'));
  if (gain != null && gain < 1) place += `;opacity:${+gain.toFixed(3)}`; // (washed out: Word's 30% gain)
  return { src, width: Math.round(w), height: Math.round(h), alt: '', place };
}

/** A watermark's text as a PNG data URL, fitted to w x h (px) and centred in it. */
function textPicture(text, family, bold, color, opacity, w, h) {
  if (typeof document === 'undefined') return null;
  const c = document.createElement('canvas');
  const g = c.getContext('2d');
  if (!g) return null;
  const font = `${bold ? 'bold ' : ''}200px "${family}", sans-serif`;
  g.font = font;
  const m = g.measureText(text);
  const bw = m.actualBoundingBoxLeft + m.actualBoundingBoxRight, bh = m.actualBoundingBoxAscent + m.actualBoundingBoxDescent;
  if (!(bw > 0 && bh > 0)) return null;
  const scale = Math.min(2, 2000 / Math.max(w, h));
  c.width = Math.max(1, Math.round(w * scale));
  c.height = Math.max(1, Math.round(h * scale));
  // (Its advance across the shape's width, the font's line (ascent and descent) down its height, as Word draws it.)
  const fh = m.fontBoundingBoxAscent + m.fontBoundingBoxDescent;
  g.setTransform(c.width / m.width, 0, 0, c.height / fh, 0, 0);
  g.font = font;
  g.fillStyle = color;
  g.globalAlpha = opacity;
  g.fillText(text, 0, m.fontBoundingBoxAscent);
  return c.toDataURL('image/png');
}

function symChar(sym) {
  const code = parseInt(attr(sym, 'char') || '0', 16);
  return code ? String.fromCharCode(code >= 0xf000 ? code - 0xf000 : code) : '';
}

function rPrMarks(rPr, ctx) {
  if (!rPr) return [];
  const m = [];
  const extra = [];
  for (const c of kids(rPr)) {
    const n = c.namespaceURI === NS.w ? c.localName : null;
    if (!RPR_MODELLED.has(n)) {
      extra.push([c.localName, ctx.xml(c)]);
      continue;
    }
    const val = attr(c, 'val');
    switch (n) {
      case 'rStyle': m.push({ type: 'cstyle', attrs: { val } }); break;
      case 'rFonts': {
        const f = attr(c, 'ascii') || attr(c, 'hAnsi');
        // Theme-font references round-trip raw; explicit fonts become an editable mark
        // that remembers its original element (cs/eastAsia fonts, hints).
        if (f && !attr(c, 'asciiTheme') && !attr(c, 'hAnsiTheme')) m.push({ type: 'font', attrs: { val: f, xml: ctx.xml(c) } });
        else extra.push([n, ctx.xml(c)]);
        break;
      }
      case 'b': m.push({ type: 'bold', attrs: { on: onOff(c) } }); break;
      case 'i': m.push({ type: 'italic', attrs: { on: onOff(c) } }); break;
      case 'strike': m.push({ type: 'strike', attrs: { on: onOff(c) } }); break;
      case 'color': if (hexColor(val) && c.attributes.length === 1) m.push({ type: 'color', attrs: { val } }); else extra.push([n, ctx.xml(c)]); break;
      case 'sz': m.push({ type: 'size', attrs: { val: Number(val) } }); break;
      case 'highlight': m.push({ type: 'highlight', attrs: { val } }); break;
      case 'u': if (c.attributes.length <= 1) m.push({ type: 'underline', attrs: { val: val || 'single' } }); else extra.push([n, ctx.xml(c)]); break;
      case 'vertAlign': m.push({ type: 'vertAlign', attrs: { val } }); break;
    }
  }
  if (extra.length) m.push({ type: 'rextra', attrs: { items: extra } });
  return m;
}

// --- Drawings -------------------------------------------------------------

/**
 * CSS placing a floating (wp:anchor) drawing roughly where Word puts it: on its own band for
 * "top and bottom" wrapping, floated for square/tight wrapping, out of the flow for none.
 * Horizontal offsets from the page edge use --odx-page-left (the left margin).
 */
function anchorCss(drawing, page, compatMode = 15) {
  const anchor = [...drawing.getElementsByTagName('*')].find((e) => e.localName === 'anchor');
  if (!anchor) return '';
  const px = (v) => Math.round(emuToPx(v || 0));
  // (A position given as a percentage (Word 2010's wp14:pctPos*) comes in an mc:AlternateContent whose fallback has it
  // in EMUs for the page Word saved it on: that one.)
  const alt = (k) => {
    for (const ac of elementKids(anchor).filter((n) => n.localName === 'AlternateContent')) {
      const fb = childNamed(ac, 'Fallback');
      const el = fb && childNamed(fb, k);
      if (el) return el;
    }
    return null;
  };
  const posH = childNamed(anchor, 'positionH') || alt('positionH');
  const posV = childNamed(anchor, 'positionV') || alt('positionV');
  const hRel = posH ? posH.getAttribute('relativeFrom') : 'column';
  const hAlign = childNamed(posH, 'align')?.textContent;
  const x = px(childNamed(posH, 'posOffset')?.textContent);
  const vRel = posV ? posV.getAttribute('relativeFrom') : 'paragraph';
  // The offset places the drawing's box, not its effect extent (room for an outline, arrowheads or a shadow round it):
  // Word draws it there (shapeclip-word: a line with large arrowheads, 14px of room above it, and a rectangle with a 10pt
  // outline, 6px; tbox-word's text boxes with 3pt; a turned rectangle with 40px of room above it; groupturn-word's groups
  // with 4px and 20px). But in a document for Word 2010 or before (compatibility mode 14 or less), one placed across the
  // page by alignment (centred, say) has its offset to its effect extent's top: the box that much lower (sample S078's
  // centred cover box, 1px of room above it, 1px lower in Word's PDF; the same box at an offset across, or centred in a
  // mode-15 document, at its offset; a centred line in a mode-14 document 14px lower, its room). (Not a turned one's:
  // that room is for its turned outline.)
  const fx = childNamed(anchor, 'effectExtent');
  const fxT = compatMode < 15 && hAlign && !shapeTurn(drawing) && !turnedInside(drawing) ? emuToPx(fx?.getAttribute('t') || 0) : 0;
  const textBox = [...drawing.getElementsByTagName('*')].some((n) => n.localName === 'txbx');
  // A shape without text wrapped round keeps the text clear of its effect extent too, past its wrap distance (shapeclip-word: a
  // 10pt-outlined rectangle's third line beside it in Word's print, where its box ends at the second; as the header and
  // footer's room, --odx-hfwrap below). (Not a text box's or a picture's, as before: the samples' are 1px or less. Nor a
  // turned one's, whose room is its turned outline's: turned() keeps the text clear of that.)
  const plainShape = !textBox && !shapeTurn(drawing) && !turnedInside(drawing) && /wordprocessing(Shape|Group)$/.test([...drawing.getElementsByTagName('*')].find((e) => e.localName === 'graphicData')?.getAttribute('uri') || '');
  const shapeFx = (k) => (plainShape ? Math.max(0, emuToPx(fx?.getAttribute(k) || 0)) : 0);
  // (To the hundredth of a px, not the whole one: Word's offsets are fractions of a point (wrap-word4 vt-*: -0.25 to
  // 0.35pt, Word's own for shapes it drew up -7.7pt), and a fraction of a px decides which lines go beside a shape, Word
  // splitting a line that reaches any of the way into its room. Bounded: a crafted offset a long way off is as far as any
  // page.)
  const fine = (v) => { const n = emuToPx(Number(v) || 0); return Number.isFinite(n) ? Math.round(Math.max(-1e5, Math.min(1e5, n)) * 100) / 100 : 0; };
  const y = ['paragraph', 'line'].includes(vRel) ? Math.round((fine(childNamed(posV, 'posOffset')?.textContent) + fxT) * 100) / 100 : 0;
  // (Only the values ST_AlignV allows: the text goes into the picture's style, where a crafted document's could have
  // added any CSS, a request to another site or a picture over the page.)
  const vAlign = ['top', 'center', 'bottom', 'inside', 'outside'].find((v) => v === childNamed(posV, 'align')?.textContent) || 'none';
  let wrap = [...anchor.childNodes].find((n) => n.localName && n.localName.startsWith('wrap'))?.localName || 'wrapNone';
  // Wrapped round, but as wide as the column: no text fits beside it, so it takes its own band, as top-and-bottom (and,
  // a block, it can overlap another float, as Word lets it: sample S095's full-width picture under the text box beside it).
  const extW = px(childNamed(anchor, 'extent')?.getAttribute('cx'));
  const band = page && /^wrap(Square|Tight|Through)$/.test(wrap) && extW >= page.w - page.left - page.right;
  if (band) wrap = 'wrapTopAndBottom';
  // Wrapped top and bottom but no height (a line across, distances none): nothing for the text to keep clear of, it
  // stays where it is in Word, as with no wrapping (hfbody-word l1-l4, l8, l9: a header's rule 13px below its empty
  // paragraph's top, at 0, 30 or -5px, in mode 14 or 15, the next line where it is without the rule; one 2px tall pushes
  // it 15px down). A sample's header rule had put the body 13px low on every page.
  if (wrap === 'wrapTopAndBottom' && !band && !(Number(childNamed(anchor, 'extent')?.getAttribute('cy')) > 0)
    && !(Number(anchor.getAttribute('distT')) > 0) && !(Number(anchor.getAttribute('distB')) > 0)) wrap = 'wrapNone';
  const fromPage = hRel === 'page';
  const inFlowX = fromPage ? `calc(${x}px - var(--odx-page-left, 96px))` : `${x}px`;
  if (wrap === 'wrapTopAndBottom') {
    // (A paragraph-relative offset is from the paragraph's top above its space before: placeOf, fromParagraphTop.)
    const top = `${y}px`;
    // (The text below it clear of its effect extent too, its outline's room, as wrapped square: sb-tb, the line under a
    // rectangle with a 2pt extent below 2pt lower in Word's PDF.)
    const below = +(px(anchor.getAttribute('distB')) + shapeFx('b')).toFixed(2);
    if (hAlign === 'center') return `display:block;margin:${top} auto ${below}px`;
    if (hAlign === 'right') return `display:block;margin:${top} 0 ${below}px auto`;
    // (A wrapped-round one keeps its paragraph's own line, below it like any line Word wraps round it: sample S095's empty
    // anchor paragraph, a line under the picture.)
    return `display:block;margin-top:${top};margin-left:${inFlowX};margin-bottom:${below}px${band ? ';--odx-band:1' : ''}`;
  }
  if (wrap === 'wrapNone') {
    // Centred or right-aligned: in the column (between the margins), or on the page (sample S078's text box,
    // centred in the column, had sat at the left margin).
    const ext = childNamed(anchor, 'extent');
    const w = ext ? px(ext.getAttribute('cx')) : 0;
    const span = fromPage ? '100%' : 'calc(100% - var(--odx-page-left, 96px) - var(--odx-page-right, 96px))';
    const from = fromPage ? '0px' : 'var(--odx-page-left, 96px)';
    // (From the page's edge in a header or footer too, whose box starts at the section's left margin: --odx-hf-left,
    // pages.js. A header's text box 3.76in from the page's edge was drawn that far from the margin, 89px right of
    // Word's.)
    const aligned = hAlign === 'center' ? `left:calc(${from} + (${span} - ${w}px) / 2);` : hAlign === 'right' ? `left:calc(${from} + ${span} - ${w}px);` : hAlign === 'left' && hRel === 'page' ? 'left:calc(0px - var(--odx-hf-left, 0px));' : '';
    const left = hAlign ? (['column', 'margin', 'page'].includes(hRel) ? aligned : '') : fromPage ? `left:calc(${x}px - var(--odx-hf-left, 0px));` : `left:calc(var(--odx-page-left, 96px) + ${x}px);`;
    // Placed against the page or its margins vertically: pagination puts it at that height on its paragraph's page
    // (pages.js placeOnPage).
    const onPage = ['page', 'margin', 'topMargin', 'bottomMargin'].includes(vRel)
      ? `;--odx-arel:${vRel};--odx-ay:${px(childNamed(posV, 'posOffset')?.textContent) + Math.round(fxT * 100) / 100}px;--odx-ayalign:${vAlign}` : '';
    return `position:absolute;${left}margin-top:${y}px;z-index:${anchor.getAttribute('behindDoc') === '1' ? -1 : 1}${onPage}`;
  }
  // Which side the text goes (w:wrapSquare/Tight/Through wrapText): both sides, the left or right only, or the larger
  // one. Word fills each side the line has beside the shape (from the margin to its left wrap distance, and from its
  // right one to the other margin) with as many whole words as fit, an empty side where none does (Word's PDFs: a shape
  // 30px in from the margin, none to its left; 60px in, "The"). One side: a float on the other, as the browser wraps.
  // Both: the shape set where it is and each line beside it split there by a spacer (wrapboth.js).
  const wrapEl = [...anchor.childNodes].find((n) => n.localName === wrap);
  // (Only ST_WrapText's values: it goes into the picture's style too, --odx-hfwrap.)
  const wrapText = ['bothSides', 'left', 'right', 'largest'].find((v) => v === wrapEl?.getAttribute('wrapText')) || 'bothSides';
  const colW = page ? page.w - page.left - page.right : 0;
  const xCol = !colW ? null : hAlign
    ? (['column', 'margin'].includes(hRel) ? { left: 0, center: (colW - extW) / 2, right: colW - extW }[hAlign] : hRel === 'page' ? { left: -page.left, center: (page.w - extW) / 2 - page.left, right: page.w - page.left - extW }[hAlign] : null)
    : (['column', 'margin'].includes(hRel) ? x : fromPage ? x - page.left : null);
  const dL = px(anchor.getAttribute('distL')), dR = px(anchor.getAttribute('distR'));
  const gapL = xCol == null ? 0 : xCol - dL, gapR = xCol == null ? 0 : colW - xCol - extW - dR;
  const MIN_GAP = 6; // px: room for no word at all (an "a" is 6px at 11pt)
  let side = 'right'; // where the text goes
  if (xCol != null && /^wrap(Square|Tight|Through)$/.test(wrap) && ['paragraph', 'line'].includes(vRel)) {
    if (wrapText === 'left') side = 'left';
    else if (wrapText === 'largest') side = gapL > gapR ? 'left' : 'right';
    else if (wrapText === 'bothSides') side = gapL < MIN_GAP ? 'right' : gapR < MIN_GAP ? 'left' : 'both';
  } else if (xCol != null && /^wrap(Square|Tight|Through)$/.test(wrap)) {
    // Placed against the page (lifted to its page's first paragraph, pages.js liftFloats): the side it leaves room on,
    // both sides as the larger (a picture near the right margin had its text squeezed into the few px right of it, one
    // letter a line, where Word sets it on the left: pagefloat-word pf-later).
    side = wrapText === 'left' ? 'left' : wrapText === 'right' ? 'right' : gapL > gapR ? 'left' : 'right';
  }
  if (side === 'both') {
    // (Set where it is, as one not wrapped; the room kept clear round it in --odx-both: top, right, bottom and left, then
    // the effect extent's share of the top, which a paragraph's space after above it doesn't reach: wrapboth.js.)
    const dT = px(anchor.getAttribute('distT')) + shapeFx('t'), dB = px(anchor.getAttribute('distB')) + shapeFx('b');
    const r2 = (v) => +v.toFixed(2);
    return `position:absolute;left:calc(var(--odx-page-left, 96px) + ${+xCol.toFixed(2)}px);margin-top:${y}px;z-index:${anchor.getAttribute('behindDoc') === '1' ? -1 : 1};--odx-both:${r2(dT)}px ${r2(dR + shapeFx('r'))}px ${r2(dB)}px ${r2(dL + shapeFx('l'))}px ${r2(shapeFx('t'))}px`;
  }
  const right = hAlign === 'right' || hAlign === 'outside' || side === 'left';
  // (Text on its left only, placed by an offset or aligned left or centred: a float on the right, as far in from the
  // margin as the shape's right edge.)
  const fromRight = side === 'left' && !(hAlign === 'right' || hAlign === 'outside') ? colW - xCol - extW : null;
  // Placed against the page or its margins (not its paragraph): pagination lifts it to that page's first paragraph, at
  // that height (pages.js liftFloats). sample S125's arrows, at the top corners of the margins of the page their
  // paragraph is on, with that page's first lines wrapping between them.
  // (--odx-lbelow: the room kept clear under it, for a header line Word moves below it, hfstory.js dropBelowLogo:
  // wrapped square its distance below; tight or through its side distance, hfbody-word p10/p11, 12.4px lower than square.)
  const below = /^wrap(Tight|Through)$/.test(wrap) ? Math.max(px(anchor.getAttribute('distL')), px(anchor.getAttribute('distR'))) : px(anchor.getAttribute('distB')) + shapeFx('b');
  const lift = ['page', 'margin', 'topMargin'].includes(vRel)
    ? `;--odx-lrel:${vRel};--odx-ly:${px(childNamed(posV, 'posOffset')?.textContent)}px;--odx-lyalign:${vAlign};--odx-lbelow:${+below.toFixed(2)}px` : '';
  // (Aligned right, its own edge is at the margin: its wrap distance is on the text's side only. sample S125's arrow 12px
  // in from the margin otherwise.)
  // Tight and through wrapping go round the wrap polygon (in 21600ths of the picture), not the picture's box: the text
  // comes as much nearer on the side it's on (sample S116's letter: a picture 120.3px wide with its polygon to 21193, the
  // text 2.3px further left in Word's PDF, where "would" just fits).
  let trimSide = 0;
  let trimBottom = 0;
  const poly = /^wrap(Tight|Through)$/.test(wrap) ? [...anchor.getElementsByTagName('*')].find((n) => n.localName === 'wrapPolygon') : null;
  if (poly) {
    const pts = [...poly.childNodes].filter((n) => n.localName === 'start' || n.localName === 'lineTo').map((n) => [Number(n.getAttribute('x')), Number(n.getAttribute('y'))]);
    const ext = childNamed(anchor, 'extent');
    const w = emuToPx(ext?.getAttribute('cx') || 0), h = emuToPx(ext?.getAttribute('cy') || 0);
    if (pts.length > 2 && w && h) {
      const xs = pts.map((q) => q[0]), ys = pts.map((q) => q[1]);
      trimSide = right ? (Math.max(0, Math.min(...xs)) / 21600) * w : Math.max(0, (21600 - Math.max(...xs)) / 21600) * w;
      trimBottom = Math.max(0, (21600 - Math.max(...ys)) / 21600) * h;
    }
  }
  const r2 = (v) => +v.toFixed(2);
  const mr = fromRight != null ? fromRight : (hAlign === 'right' ? 0 : px(anchor.getAttribute('distR')) + (right ? 0 : shapeFx('r'))) - (right ? 0 : trimSide);
  // (Aligned, centred say, its place in the column worked out: an offset of 0 had put a centred one at the margin.)
  const ml = right ? `${r2(px(anchor.getAttribute('distL')) + shapeFx('l') - trimSide)}px` : hAlign && xCol != null ? `${r2(xCol)}px` : inFlowX;
  // In a header or footer (read without a page): Word wraps the body's text round it too, on every page showing it, so
  // the sides the text takes and the room kept clear round it go with it, for the body to wrap round it where it's drawn
  // (wrapboth.js storyZones). Only one placed against its paragraph: drawn there, where Word has it (pagefloat-word
  // pf-footer, a rectangle 400pt above its footer paragraph, Text 4's lines on both sides of it). The room is the wrap
  // distance past the shape's effect extent (its outline's room): footwrap-word fw-right, the text 1.5pt further right
  // than the distance alone, as the rectangle's extent.
  const fxe = (k) => emuToPx(fx?.getAttribute(k) || 0);
  const room = (d, k) => `${r2(px(anchor.getAttribute(d)) + fxe(k))}px`;
  const hfWrap = !page && /^wrap(Square|Tight|Through)$/.test(wrap) && ['paragraph', 'line'].includes(vRel)
    ? `;--odx-hfwrap:${wrapText} ${room('distT', 't')} ${room('distR', 'r')} ${room('distB', 'b')} ${room('distL', 'l')}` : '';
  return `float:${right ? 'right' : 'left'};margin:${y}px ${r2(mr)}px ${r2(px(anchor.getAttribute('distB')) + shapeFx('b') - trimBottom)}px ${ml}${lift}${hfWrap}`;
}

/**
 * A paragraph with a column-wide picture taking its own band (anchorCss): another float of its own lying within that
 * band has no text beside it in Word, which lets the two overlap. The browser can't overlap a float and a picture block,
 * and would put the band below it (sample S095: the speeds table's text box over a full-width picture), so such a float
 * is drawn out of the flow at its place.
 */
function bandFloats(content) {
  const imgs = content.filter((n) => n.type === 'image' && n.attrs?.place);
  const top = (pl) => parseFloat((/margin(?:-top)?:\s*(?:calc\()?(-?[\d.]+)px/.exec(pl) || [])[1]) || 0;
  // Two or more pictures of a band each (top and bottom) in one paragraph: each at its own place down from the
  // paragraph's top in Word, side by side where they meet, the text under the lowest. The browser stacks blocks, each
  // from the one before, so the one reaching lowest keeps its band and the others are drawn out of the flow at their
  // places (sample 1113 page 60: two text boxes of codes side by side and a third under them, the second under the first
  // and the third two boxes lower, on the next page).
  const blocks = imgs.filter((n) => /^display:block/.test(n.attrs.place));
  if (blocks.length > 1 && blocks.every((n) => /^display:block;margin-top:/.test(n.attrs.place))) {
    const span = (n) => { const t = top(n.attrs.place); return [t, t + Number(n.attrs.height || 0)]; };
    const keep = blocks.reduce((a, n) => (span(n)[1] > span(a)[1] ? n : a));
    for (const n of blocks) {
      if (n === keep) continue;
      const ml = /margin-left:\s*(calc\([^;]*\)|-?[\d.]+px)/.exec(n.attrs.place)?.[1] || '0px';
      // (With its outline's room, --odx-pad, which sizes its box: without it its picture came out squeezed, 1.6% short.)
      const pad = /--odx-pad:\s*[\d.]+px/.exec(n.attrs.place)?.[0];
      const at = `position:absolute;left:calc(var(--odx-page-left, 96px) + ${ml});margin-top:${span(n)[0]}px;z-index:1${pad ? `;${pad}` : ''}`;
      n.attrs.place = /--odx-sb/.test(n.attrs.place) ? fromParagraphTop(at) : at;
      content.splice(content.indexOf(n), 1);
      content.unshift(n); // (first: its place down from the paragraph's top, not from under the band)
    }
  }
  const band = imgs.find((n) => /^display:block/.test(n.attrs.place));
  if (!band) return;
  const b0 = top(band.attrs.place);
  const b1 = b0 + Number(band.attrs.height || 0);
  // A band placed from its paragraph's top that starts within its first line takes that line's place: Word moves every
  // line it would cross below it, so all of the paragraph's text goes under it, also the text before its anchor (the
  // generated documents' picture 0.1in down, anchored mid-line: the line before it had stayed above it).
  const at = content.indexOf(band);
  if (at > 0 && b0 < 15 && !/--odx-band/.test(band.attrs.place) && !content.slice(0, at).some((n) => n.type === 'hard_break')) {
    content.splice(at, 1);
    content.unshift(band);
  }
  for (const n of imgs) {
    if (n === band || !/^float:(left|right)/.test(n.attrs.place)) continue;
    const y = top(n.attrs.place.replace(/^float:\w+;/, ''));
    if (y < b0 || y + Number(n.attrs.height || 0) > b1 + 1) continue;
    const right = /^float:right/.test(n.attrs.place);
    const x = right ? `right:var(--odx-page-right, 96px)` : `left:var(--odx-page-left, 96px)`;
    const at = `position:absolute;${x};margin-top:${y}px;z-index:1`;
    n.attrs.place = /--odx-sb/.test(n.attrs.place) ? fromParagraphTop(at) : at; // (from its paragraph's top, as it was)
  }
  // A band 15px or more down from its paragraph's top, first in a paragraph with text: Word sets every line that fits above
  // it there, its paragraph's and the next paragraphs', and moves each line it would cross below it (Word's prints of
  // generated documents: a 0.44in picture 0.7in down under two, three and five lines of text, under one line and the next
  // paragraph's first; 0.23in down, the second line under it). As a block it took all its paragraph's text under it (a
  // sample's paragraphs under such pictures 72px low each). Drawn as a float a column wide whose shape starts at the picture's top
  // (shape-outside), not held by its paragraph (editor.css --odx-shapeband), so the lines above it keep their place.
  if (b0 >= 15 && imgs.length === 1 && content.indexOf(band) === 0 && content.some((n) => n.type === 'text' && n.text.trim())) {
    const m = /^display:block;margin-top:((?:calc\([^;]*\)|-?[\d.]+px));margin-left:([^;]+);(margin-bottom:[^;]+)$/.exec(band.attrs.place);
    if (m) {
      const w = Number(band.attrs.width) || 0;
      band.attrs.place = `display:block;float:left;box-sizing:content-box;margin-top:0;padding-top:${m[1]};shape-outside:inset(${m[1]} 0 0 0);margin-left:${m[2]};margin-right:calc(100% - ${w}px - ${m[2]});${m[3]};--odx-shapeband:1`;
    }
  }
}

/** A section's page size and margins in px. */
function pageBox(sectPr) {
  const at = (el, k, d) => { const v = el && el.getAttributeNS(NS.w, k); return v ? twipsToPx(v) : d; };
  const sz = kid(sectPr, 'pgSz');
  const mar = kid(sectPr, 'pgMar');
  const box = { w: at(sz, 'w', 816), h: at(sz, 'h', 1056), left: at(mar, 'left', 96) + at(mar, 'gutter', 0), right: at(mar, 'right', 96), top: Math.abs(at(mar, 'top', 96)), bottom: Math.abs(at(mar, 'bottom', 96)) };
  // (Its first column's width: equal columns share the room less the space between them; others give their own.)
  const cols = kid(sectPr, 'cols');
  const n = Math.max(1, Number(cols?.getAttributeNS(NS.w, 'num')) || 1);
  const col1 = cols && kid(cols, 'col');
  const room = box.w - box.left - box.right;
  box.colW = col1 && !/^(1|true|on)$/.test(cols.getAttributeNS(NS.w, 'equalWidth') || '') ? at(col1, 'w', room) : (room - (n - 1) * at(cols, 'space', 48)) / n;
  return box;
}

/**
 * A floating drawing sized as a percentage of the page or its margins (Word 2010's wp14:sizeRelH / sizeRelV)
 * gets that size written into its frame (and its shape's or group's transform), so it is drawn, laid out
 * and saved at the size Word shows. Word works the size out again from the percentage when it opens the file.
 */
function relativeSize(drawing, page) {
  const anchor = [...drawing.childNodes].find((n) => n.localName === 'anchor');
  const extent = anchor && [...anchor.childNodes].find((n) => n.localName === 'extent');
  if (!extent || !page) return;
  const pct = (name, val) => {
    const rel = [...anchor.childNodes].find((n) => n.localName === name);
    const v = rel && [...rel.childNodes].find((n) => n.localName === val);
    const n = v ? Number(v.textContent) : 0;
    return n > 0 ? { n: n / 100000, from: rel.getAttribute('relativeFrom') } : null;
  };
  const H = { page: page.w, margin: page.w - page.left - page.right, leftMargin: page.left, rightMargin: page.right, insideMargin: page.left, outsideMargin: page.right };
  const V = { page: page.h, margin: page.h - page.top - page.bottom, topMargin: page.top, bottomMargin: page.bottom, insideMargin: page.top, outsideMargin: page.bottom };
  const h = pct('sizeRelH', 'pctWidth');
  const v = pct('sizeRelV', 'pctHeight');
  const cx0 = Number(extent.getAttribute('cx'));
  const cy0 = Number(extent.getAttribute('cy'));
  const cx = h && H[h.from] != null ? Math.round(h.n * H[h.from] * EMU_PER_PX) : cx0;
  const cy = v && V[v.from] != null ? Math.round(v.n * V[v.from] * EMU_PER_PX) : cy0;
  if (cx === cx0 && cy === cy0) return;
  extent.setAttribute('cx', String(cx));
  extent.setAttribute('cy', String(cy));
  // The shape (or the group's frame; its children follow through chOff/chExt) takes the same size.
  const frame = [...drawing.getElementsByTagName('*')].find((n) => (n.localName === 'spPr' || n.localName === 'grpSpPr') && n.parentNode?.parentNode?.localName === 'graphicData');
  const ext = frame && [...([...frame.childNodes].find((n) => n.localName === 'xfrm')?.childNodes || [])].find((n) => n.localName === 'ext');
  if (ext) { ext.setAttribute('cx', String(cx)); ext.setAttribute('cy', String(cy)); }
}

/**
 * A picture's cropping (a:srcRect beside its a:blip, in thousandths of a percent of the picture from each edge; negative
 * adds a margin) as fractions { l, t, r, b }, or null when it is shown whole.
 */
function cropOf(blip) {
  const rect = [...(blip.parentNode?.childNodes || [])].find((n) => n.localName === 'srcRect');
  if (!rect) return null;
  const c = Object.fromEntries(['l', 't', 'r', 'b'].map((k) => [k, (Number(rect.getAttribute(k)) || 0) / 100000]));
  return (c.l || c.t || c.r || c.b) && c.l + c.r < 1 && c.t + c.b < 1 ? c : null;
}

function readDrawing(drawing, ctx, rPrXml) {
  const blip = drawing.getElementsByTagNameNS(NS.a, 'blip')[0];
  const extent = drawing.getElementsByTagNameNS(NS.wp, 'extent')[0];
  const docPr = drawing.getElementsByTagNameNS(NS.wp, 'docPr')[0];
  // (To a hundredth of a pixel: sample4's 688.4px picture, rounded to 688, put page 87's last line on it, where Word
  // has it on the next. +30 lines within 1px over the samples; rounding anchored ones still gave 6 fewer.)
  const emu = (v) => Math.round(emuToPx(v || 0) * 100) / 100;
  let width = extent ? emu(extent.getAttribute('cx')) : null;
  let height = extent ? emu(extent.getAttribute('cy')) : null;
  // An inline picture's effect extent (room for a shadow or glow) also takes space on its line, as in Word.
  const fx = extent?.parentNode?.localName === 'inline' && [...extent.parentNode.childNodes].find((n) => n.localName === 'effectExtent');
  // Rounded as a whole, like the picture itself; its top part above the picture (an outline all round: the picture sits
  // that much lower), the rest below.
  const fv = fx ? ['t', 'b'].reduce((a, k) => a + Math.max(0, Number(fx.getAttribute(k)) || 0), 0) : 0;
  const all = fv ? emu(Number(extent.getAttribute('cy')) + fv) - height : 0;
  const above = fx ? Math.min(all, emu(Math.max(0, Number(fx.getAttribute('t')) || 0))) : 0;
  const below = all - above;
  // (And its sides: an outline's 2px each side puts the picture 2px right of the line's start, doc 16's screenshots.)
  const side = (k) => (fx ? Math.round(Math.max(0, Number(fx.getAttribute(k)) || 0) / EMU_PER_PX * 100) / 100 : 0);
  const left = side('l'), right = side('r');
  let effect = [below > 0 && `--odx-fx:${below}px`, above > 0 && `--odx-fxt:${above}px`, left > 0 && `--odx-fxl:${left}px`, right > 0 && `--odx-fxr:${right}px`].filter(Boolean).join(';');
  let src;
  let grown = false;
  let floatPad = 0;
  const uri = [...drawing.getElementsByTagName('*')].find((e) => e.localName === 'graphicData')?.getAttribute('uri') || '';
  if (/wordprocessing(Group|Shape)$|\/diagram$/.test(uri)) {
    // An inline shape's outline and arrowheads, drawn past its box as Word draws them: its picture that much larger all
    // round (schema.js: --odx-pad), its effect-extent margins that much smaller, so it takes the same room on its line.
    // (Floating ones too: drawn that much larger, their margins that much in, so they wrap the text as before.)
    const pad = ctx.padShapes ? shapesPad(drawing) : 0;
    const page = ctx.pages?.[Math.min(ctx.sect, ctx.pages.length - 1)];
    src = ctx.resolveShape ? ctx.resolveShape(drawing, width, height, pad, page?.colW) : null;
    // (A text box grown to fit its text; WordArt's made as wide as its text or the column, shapes.js.)
    if (src && typeof src === 'object') { width = src.width ?? width; ({ src, height } = src); grown = true; }
    if (!src) return null;
    // (Each margin first cut to the 1/64px the browser lays out in, as it cuts a margin of its own: toward zero, so
    // 0.87px is 0.859375px but -1.13px is -1.125px. Taken off after the pad, its picture's line came out 1/64px taller:
    // sample S129's pictures of outlined shapes, one after another, had moved 118 of its lines 0.7px.)
    const cut = (v) => Math.floor(v * 64) / 64 - pad;
    if (pad && extent?.parentNode?.localName === 'inline') effect = `--odx-fx:${cut(below)}px;--odx-fxt:${cut(above)}px;--odx-fxl:${cut(left)}px;--odx-fxr:${cut(right)}px;--odx-pad:${pad}px`;
    else floatPad = pad;
  } else if (blip) {
    // An SVG picture (Word 2016+): the SVG itself (asvg:svgBlip in the blip's extensions), the PNG beside it a fallback.
    const svg = [...blip.getElementsByTagName('*')].find((e) => e.localName === 'svgBlip');
    const rId = blip.getAttributeNS(NS.r, 'embed');
    src = (svg && ctx.resolveImage(svg.getAttributeNS(NS.r, 'embed'), cropOf(blip))) || (rId ? ctx.resolveImage(rId, cropOf(blip)) : null);
  } else {
    const chart = [...drawing.getElementsByTagName('*')].find((e) => e.localName === 'chart' && e.getAttributeNS(NS.r, 'id'));
    src = chart && ctx.resolveChart ? ctx.resolveChart(chart.getAttributeNS(NS.r, 'id'), width, height) : null;
    if (!src) return null;
  }
  return {
    type: 'image',
    attrs: {
      xml: `<w:r>${rPrXml}${ctx.xml(drawing)}</w:r>`,
      src,
      width,
      height,
      // (Shown in black and white, a:biLevel on its picture: through a filter of the page's, biLevelFilter.)
      place: ((pl) => { const bl = blip && elementKids(blip).find((n) => n.localName === 'biLevel'); return bl ? `${pl};--odx-bl:${biLevelFilter(bl.getAttribute('thresh'))}` : pl; })(placeOf(drawing, ctx, { width, height, effect, floatPad, grown })),
      alt: docPr ? docPr.getAttribute('descr') || docPr.getAttribute('name') || '' : '',
      // A picture that is a link (a:hlinkClick on its wp:docPr: a logo linking to a web site), followed on Ctrl+click.
      ...(() => {
        const h = docPr && elementKids(docPr).find((n) => n.localName === 'hlinkClick');
        const href = h && ctx.resolveLink(h.getAttributeNS(NS.r, 'id'));
        return href ? { href } : {};
      })(),
    },
  };
}

/**
 * A drawing's place (its image node's CSS): floating, where anchorCss puts it, its margins in by the room drawn round its
 * outline (padPlace); in line, its effect extent's room (`effect`); turned and flipped as Word draws it (turned); then
 * marked with that room (--odx-pad) and, a floating text box grown to fit its text, --odx-grown.
 */
function placeOf(drawing, ctx, { width, height, effect, floatPad, grown }) {
  const anchored = padPlace(anchorCss(drawing, ctx.pages?.[Math.min(ctx.sect, ctx.pages.length - 1)], ctx.compatMode), floatPad);
  const turnedPlace = turned(anchored || effect, drawing, width, height);
  const place = padded(anchored && anchorVRel(drawing) === 'paragraph' ? fromParagraphTop(turnedPlace) : turnedPlace, floatPad);
  // (A floating text box grown to fit its text, marked: past the page's foot, Word moves it to the next page, where it
  // keeps other floats on theirs: pages.js floatsPast.)
  return grown && /^float:/.test(place) ? `${place};--odx-grown:1` : place;
}

/** What a floating drawing's vertical offset is from (wp:positionV relativeFrom, its mc:Fallback's as anchorCss reads it). */
function anchorVRel(drawing) {
  const anchor = [...drawing.getElementsByTagName('*')].find((e) => e.localName === 'anchor');
  if (!anchor) return null;
  let posV = childNamed(anchor, 'positionV');
  for (const ac of posV ? [] : elementKids(anchor).filter((n) => n.localName === 'AlternateContent')) {
    const fb = childNamed(ac, 'Fallback');
    posV = posV || (fb && childNamed(fb, 'positionV'));
  }
  return posV ? posV.getAttribute('relativeFrom') : 'paragraph';
}

/** A place's CSS declarations split on the spaces between values, not those inside a calc() or var(). */
const cssValues = (v) => {
  const out = [];
  let depth = 0, cur = '';
  for (const ch of String(v).trim()) {
    if (ch === '(') depth++;
    else if (ch === ')') depth = Math.max(0, depth - 1);
    if (ch === ' ' && !depth) { if (cur) out.push(cur); cur = ''; } else cur += ch;
  }
  if (cur) out.push(cur);
  return out;
};

/**
 * A paragraph-relative drawing's place, its top moved up by its paragraph's space before: Word measures the offset from
 * the paragraph's top above that space, whatever the wrapping (wrap-word5 sb-*: rectangles wrapped square on one side or
 * both, tight, in front of the text, and top and bottom, at -12 to 36pt below paragraphs spaced 6 to 24pt before, each
 * that space higher than from the text; ftd-1.35MB's page 35 chart, 32.8px under a paragraph spaced 14.9px before). That
 * space is what the paragraph adds to the one after the paragraph above (--odx-sb, editor.js; the two collapse, as in
 * Word: sb2-*, 12pt after over 18pt before, the shape 6pt above the text), and none of it above a page's top
 * (--odx-sbtop, pages.js).
 */
export function fromParagraphTop(place) {
  if (!place) return place;
  const up = (v) => `calc(${v} - min(var(--odx-sb, 0px), var(--odx-sbtop, 100000px)))`;
  const ds = cssDecls(place);
  const t = [...ds].reverse().find((d) => d[0].trim() === 'margin-top');
  const m = ds.find((d) => d[0].trim() === 'margin');
  // (Over its paragraph's text, top and bottom, that space comes again under it, above the text: sb-tb, the first line under
  // a rectangle spaced 6 or 12pt before that much lower in Word's PDF than under one spaced none. Not in a paragraph of no
  // text of its own, --odx-sbtb 0 (editor.js): ftd-1.35MB's page 35 chart, the next paragraph's text right under it.)
  const tb = ds.some((d) => d[0].trim() === 'display' && d[1].trim() === 'block') && !placeVar(place, 'odx-band');
  const down = (v) => `calc(${v} + min(var(--odx-sbtb, 0px), var(--odx-sbtop, 100000px)))`;
  const b = [...ds].reverse().find((d) => d[0].trim() === 'margin-bottom');
  if (t && (!m || ds.indexOf(t) > ds.indexOf(m))) t[1] = up(t[1].trim());
  else if (m) { const v = cssValues(m[1]); if (!v.length) return place; v[0] = up(v[0]); m[1] = v.join(' '); }
  else return place;
  if (tb && b && (!m || ds.indexOf(b) > ds.indexOf(m))) b[1] = down(b[1].trim());
  else if (tb && m) { const v = cssValues(m[1]); if (v.length >= 3) { v[2] = down(v[2]); m[1] = v.join(' '); } }
  return cssText(ds);
}

/**
 * A floating shape's place with room drawn round it for its outline and arrowheads (`pad` px each side, its picture that
 * much larger): its margins that much in, so it sits and wraps the text as before. (One with text on both sides, set
 * where it is: wrapboth.js takes the pad back off its box for the room the text keeps clear.)
 */
export function padPlace(place, pad) {
  if (!pad || !place) return place;
  const isPx = (v) => /^-?[\d.]+px$/.test(v);
  // (A margin of 0 or auto: 0 is -pad, auto stays: a centred shape stays centred, one aligned right reaches past the
  // margin by its pad as the others do.)
  const minus = (v) => (v === 'auto' ? v : v === '0' ? `${-pad}px` : isPx(v) ? `${+(parseFloat(v) - pad).toFixed(2)}px` : `calc(${v} - ${pad}px)`);
  const ds = cssDecls(place);
  const get = (k) => ds.find((d) => d[0] === k);
  const [float, margin, display, position] = ['float', 'margin', 'display', 'position'].map(get);
  if (margin && ((float && /^(left|right)$/.test(float[1])) || display?.[1] === 'block')) {
    // margin: top right bottom left (the left one a length or a calc(), with spaces in it), or top auto bottom [auto].
    const parts = margin[1].split(' ');
    const sides = parts.length > 4 ? [...parts.slice(0, 3), parts.slice(3).join(' ')] : parts;
    if (sides.length < (float ? 4 : 3)) return place;
    margin[1] = sides.map(minus).join(' ');
    return cssText(ds);
  }
  if (display?.[1] === 'block') {
    const t = get('margin-top'), l = get('margin-left'), b = get('margin-bottom');
    if (!t || !l || !b || !isPx(b[1])) return place;
    for (const d of [t, l, b]) d[1] = minus(d[1]);
    return cssText(ds);
  }
  if (position?.[1] === 'absolute') {
    const t = get('margin-top');
    if (!t || !isPx(t[1])) return place;
    t[1] = minus(t[1]);
    ds.splice(ds.indexOf(t) + 1, 0, ['margin-left', `${-pad}px`]);
    return cssText(ds);
  }
  return place;
}
const padded = (place, pad) => (pad && place ? `${place};--odx-pad:${pad}px` : place);

/**
 * A turned shape (a:xfrm rot) placed as Word places it: its picture (drawn unturned) turned about its centre by the page,
 * taking the room its box takes (with its effect extent, which Word sets round a shape it turns in line with the text);
 * wrapped round when floating (square, tight, through, top and bottom), the text keeps clear of the turned shape's whole
 * outline, not its box: the float's margins that much wider, its picture moved back where it was.
 */
export function turned(place, drawing, w, h) {
  const uri = [...drawing.getElementsByTagName('*')].find((e) => e.localName === 'graphicData')?.getAttribute('uri') || '';
  // (A picture too: pic:spPr's rot, and its flips, drawn mirrored.)
  const picture = /\/picture$/.test(uri);
  const deg = /wordprocessing(Group|Shape)$/.test(uri) || picture ? shapeTurn(drawing) : 0;
  const flip = picture ? pictureFlip(drawing) : { h: false, v: false };
  if ((!deg && !flip.h && !flip.v) || !w || !h) return place;
  const a = (deg * Math.PI) / 180;
  const ex = Math.max(0, (w * Math.abs(Math.cos(a)) + h * Math.abs(Math.sin(a)) - w) / 2);
  const ey = Math.max(0, (w * Math.abs(Math.sin(a)) + h * Math.abs(Math.cos(a)) - h) / 2);
  const r2 = (v) => +v.toFixed(2);
  const turn = [deg && `rotate(${r2(deg)}deg)`, flip.h && 'scaleX(-1)', flip.v && 'scaleY(-1)'].filter(Boolean).join(' ');
  // (Read and rewritten by its properties, padPlace's way: margins as anchorCss writes them, top, right, bottom, left, the
  // left one a length or a calc().)
  const ds = cssDecls(place);
  const get = (k) => ds.find((d) => d[0] === k);
  const isPx = (v) => /^-?[\d.]+px$/.test(v);
  const float = get('float'), margin = get('margin');
  const sides = margin ? margin[1].split(' ') : [];
  if (float && /^(left|right)$/.test(float[1]) && sides.length >= 4 && sides.slice(0, 3).every(isPx)) {
    const side = float[1];
    const [t, r, b] = sides.slice(0, 3).map(parseFloat);
    const l = sides.slice(3).join(' ');
    const dx = side === 'left' ? ex : -ex;
    const left = isPx(l) ? `${r2(parseFloat(l) - dx)}px` : `calc(${l} - ${r2(dx)}px)`;
    margin[1] = `${r2(t - ey)}px ${r2(r + dx)}px ${r2(b + ey)}px ${left}`;
    return `${cssText(ds)};transform:translate(${r2(dx)}px, ${r2(ey)}px) ${turn}`;
  }
  if (get('display')?.[1] === 'block' && get('margin-top') && get('margin-left') && isPx(get('margin-bottom')?.[1] || '')) {
    const t = get('margin-top'), b = get('margin-bottom');
    t[1] = `calc(${t[1]} - ${r2(ey)}px)`;
    b[1] = `${r2(parseFloat(b[1]) + ey)}px`;
    return `${cssText(ds)};transform:translate(0px, ${r2(ey)}px) ${turn}`;
  }
  // In line with the text: Word draws a turned shape its left and top room further along from its box (a 96 x 72 shape
  // Word turned to 30.5 degrees, room 14, 22, 10, 20px: drawn 10.5pt right and 16.5pt down of the room's middle in its
  // PDF; at 60, room 10, 26, 0, 24px: 7.5 and 19.5pt), over the text beside and below it as Word has it.
  const fx = [...drawing.childNodes].find((n) => n.localName === 'inline') && [...drawing.getElementsByTagName('*')].find((n) => n.localName === 'effectExtent' && n.parentNode?.localName === 'inline');
  // (Not a picture's: Word draws a turned picture in the middle of its room, rotpic-word's at 30 and 200 degrees.)
  const fl2 = fx && !picture ? emuToPx(Math.max(0, Number(fx.getAttribute('l')) || 0)) : 0, ft = fx && !picture ? emuToPx(Math.max(0, Number(fx.getAttribute('t')) || 0)) : 0;
  // A picture turned a quarter (45 to 135 degrees, or 225 to 315) takes its turned box's room in the line, as Word lays it
  // out (rotpic-word: one 96 x 72pt at 90 makes its line 96pt tall and 72pt wide, its effect extent none), drawn in the
  // middle of it.
  const q = deg % 180;
  if (picture && fx && q >= 45 && q < 135) {
    const v = (k) => parseFloat(placeVar(place, `odx-${k}`)) || 0;
    const side = (h - w) / 2;
    const swap = `--odx-fxt:${r2(v('fxt') + w - h)}px;--odx-fxl:${r2(v('fxl') + side)}px;--odx-fxr:${r2(v('fxr') + side)}px`;
    return `${place ? `${place};` : ''}${swap};transform:translate(0px, ${r2((h - w) / 2)}px) ${turn}`;
  }
  return `${place ? `${place};` : ''}transform:${fl2 || ft ? `translate(${r2(fl2)}px, ${r2(ft)}px) ` : ''}${turn}`;
}

// --- Tables ---------------------------------------------------------------

// Word widens autofit cells to fit pictures, so a picture wider than its cell's w:tcW means the grid is right.
function picturesWiderThan(tbl, ws) {
  for (const tr of kids(tbl, 'tr')) {
    kids(tr, 'tc').forEach((tc, i) => {
      for (const ext of [...tc.getElementsByTagName('*')].filter((e) => e.localName === 'extent' && e.parentNode?.localName === 'inline')) {
        if (emuToPx(ext.getAttribute('cx')) > (ws[i] ?? Infinity)) throw picturesWiderThan;
      }
    });
  }
  return false;
}

function readTable(tbl, ctx) {
  const tblPr = kid(tbl, 'tblPr');
  const tblGrid = kid(tbl, 'tblGrid');
  // In px to the hundredth: a whole-px column can be a third of a px narrower than Word's, enough to wrap a word that just fits.
  // Word reads a width given with a fraction ("2486.911", from some generators) as whole twips: 0.06px narrower can wrap.
  const px = (tw) => Math.round(Math.trunc(Number(tw || 0)) / TWIPS_PER_PX * 100) / 100;
  let grid = kids(tblGrid, 'gridCol').map((g) => px(attr(g, 'w')));
  // An autofit table whose cells all give their own widths (w:tcW) is laid out by those, as Word does,
  // when the grid disagrees (a grid wider than the cells add up to, say).
  // (Not when the table's own width, w:tblW, is the grid's: Word keeps the grid then.)
  const tblW = kid(tblPr, 'tblW');
  const gridSum = kids(tblGrid, 'gridCol').reduce((s, g) => s + Number(attr(g, 'w') || 0), 0);
  const widthIsGrid = attr(tblW, 'type') === 'dxa' && Math.abs(Number(attr(tblW, 'w') || 0) - gridSum) <= 15;
  // (Nor when it's a share of the page, w:type="pct": that sets its width, and the grid its columns; sample S125's 70%
  // table with a 4788-twip cell over a 3488-twip column.)
  const share = attr(tblW, 'type') === 'pct' && Number(attr(tblW, 'w') || 0) > 0;
  if (attr(kid(tblPr, 'tblLayout'), 'type') !== 'fixed' && !widthIsGrid && !share) {
    const widthsOf = (tr) => {
      const tcs = tr ? kids(tr, 'tc') : [];
      const ws = tcs.map((tc) => {
        const pr = kid(tc, 'tcPr');
        const w = kid(pr, 'tcW');
        return !kid(pr, 'gridSpan') && w && attr(w, 'type') === 'dxa' ? px(attr(w, 'w')) : null;
      });
      if (!(tcs.length === grid.length && !kid(kid(tr, 'trPr'), 'gridBefore') && ws.every((w) => w > 0))) return null;
      // (Cells set apart, w:tblCellSpacing: each cell's width is its columns' less its share of the gaps, as Word writes
      // it; with that share back they are the grid's. Taken for the columns, a sample's one-column table of 8078tw cells
      // under an 8138tw grid was 4px narrower than Word's, its lines of underscores wrapped.)
      const spEl = kid(kid(tr, 'trPr'), 'tblCellSpacing') || kid(kid(tr, 'tblPrEx'), 'tblCellSpacing') || kid(tblPr, 'tblCellSpacing');
      const sp = spEl && attr(spEl, 'type') !== 'nil' ? Math.min(Number(attr(spEl, 'w') || 0), 1584) : 0;
      const gap = sp > 0 ? ((tcs.length + 1) * 2 * px(sp)) / tcs.length : 0;
      return ws.map((w) => Math.round((w + gap) * 100) / 100);
    };
    // The first row's, or (its cells merged across columns: a heading row over the columns) the first row with a cell
    // in each column (generators' placeholder grids, 100-twip columns under a merged title row, laid out by those).
    const trs0 = kids(tbl, 'tr');
    const next = () => {
      const w = trs0.length > 1 && kids(trs0[0], 'tc').some((tc) => kid(kid(tc, 'tcPr'), 'gridSpan')) ? trs0.slice(1).map(widthsOf).find(Boolean) : null;
      // (Only for a grid that is plainly a placeholder, under half what the cells give: a real grid is kept.)
      return w && grid.reduce((a, b) => a + b, 0) * 2 < w.reduce((a, b) => a + b, 0) ? w : null;
    };
    const ws = widthsOf(trs0[0]) || next();
    if (ws && ws.some((w, i) => Math.abs(w - grid[i]) > 2) && !(() => { try { return picturesWiderThan(tbl, ws); } catch { return true; } })()) grid = ws;
  }
  const rows = [];
  // vertical-merge bookkeeping: grid column -> the cell that started the merge
  const open = new Map();
  const vmBottom = new Map(); // a merged cell -> the bottom line its last part read so far sets itself (lineSz)
  // A cell's own line on one side, in eighths of a point: undefined when it sets none, 0 for nil or none.
  const lineSz = (tcPr, side) => {
    const b = kid(kid(tcPr, 'tcBorders'), side);
    if (!b) return undefined;
    const v = attr(b, 'val');
    return v && v !== 'nil' && v !== 'none' ? Math.min(96, Math.max(0, Number(attr(b, 'sz')) || 0)) : 0;
  };
  // Rows, including rows inside row-level content controls (w:sdt), which keep their wrapper in `sdt`.
  // (Controls inside controls too, a repeating section's items in the section: each row's wrapper knows the one around
  // it, `parent`, and the writer opens and closes them as a stack.)
  const trs = [];
  const collect = (el, parent) => {
    for (const c of kids(el)) {
      if (c.namespaceURI !== NS.w) continue;
      if (c.localName === 'tr') trs.push([c, parent]);
      else if (c.localName === 'sdt') {
        const content = kid(c, 'sdtContent');
        const head = kids(c).filter((x) => x !== content).map((x) => ctx.xml(x)).join('');
        const sdt = { open: `<w:sdt>${head}<w:sdtContent>`, close: '</w:sdtContent></w:sdt>', g: ++sdtGroup, ...(parent ? { parent } : {}) };
        if (content) collect(content, sdt);
      }
    }
  };
  collect(tbl, null);
  for (const [tr, rowSdt] of trs) {
    const trPr = kid(tr, 'trPr');
    const tblPrEx = kid(tr, 'tblPrEx');
    const row = { type: 'table_row', attrs: { trPr: trPr ? ctx.xml(trPr) : null, tblPrEx: tblPrEx ? ctx.xml(tblPrEx) : null, sdt: rowSdt }, content: [] };
    let col = 0;
    const gridBefore = Number(attr(kid(trPr, 'gridBefore'), 'val') || 0);
    const gridAfter = Number(attr(kid(trPr, 'gridAfter'), 'val') || 0);
    const phantom = (at, span) => {
      const widths = grid.length >= at + span ? grid.slice(at, at + span) : null;
      return { type: 'table_cell', attrs: { colspan: span, rowspan: 1, colwidth: widths, colwidth0: widths, phantom: true }, content: [{ type: 'paragraph' }] };
    };
    if (gridBefore) row.content.push(phantom(0, gridBefore));
    col += gridBefore;
    // Cells, including cells inside cell-level content controls (w:sdt), which keep their wrapper in `sdt`.
    // (Nested ones too, as for rows.)
    const tcs = [];
    const collectCells = (el, parent) => {
      for (const c of kids(el)) {
        if (c.namespaceURI !== NS.w) continue;
        if (c.localName === 'tc') tcs.push([c, parent]);
        else if (c.localName === 'sdt') {
          const content = kid(c, 'sdtContent');
          const head = kids(c).filter((x) => x !== content).map((x) => ctx.xml(x)).join('');
          const sdt = { open: `<w:sdt>${head}<w:sdtContent>`, close: '</w:sdtContent></w:sdt>', g: ++sdtGroup, ...(parent ? { parent } : {}) };
          if (content) collectCells(content, sdt);
        }
      }
    };
    collectCells(tr, null);
    for (const [tc, cellSdt] of tcs) {
      const tcPr = kid(tc, 'tcPr');
      const span = Number(attr(kid(tcPr, 'gridSpan'), 'val') || 1);
      const vMergeEl = kid(tcPr, 'vMerge');
      const vMerge = vMergeEl ? attr(vMergeEl, 'val') || 'continue' : null;
      if (vMerge === 'continue' && open.has(col)) {
        open.get(col).attrs.rowspan++;
        // (The top line this hidden part of the merged cell sets for itself, in eighths of a point, and the bottom line
        // the part above it sets (null: none, the table's inside line there): Word counts the wider in its row's height,
        // a top of nil not taking the line above away. styles.js tableCellCss.)
        const m = open.get(col);
        (m.attrs.vmTops ||= []).push([lineSz(tcPr, 'top') || 0, vmBottom.get(m) ?? null]);
        vmBottom.set(m, lineSz(tcPr, 'bottom'));
        col += span;
        continue;
      }
      const extra = kids(tcPr).filter((c) => c.localName !== 'gridSpan' && c.localName !== 'vMerge').map((c) => [c.localName, ctx.xml(c)]);
      const widths = grid.length >= col + span ? grid.slice(col, col + span) : null;
      const blocks = readBlocks(kids(tc).filter((c) => c !== tcPr), ctx);
      const cell = {
        type: 'table_cell',
        attrs: { colspan: span, rowspan: 1, colwidth: widths, colwidth0: widths, tcPr: extra, sdt: cellSdt, vmTops: null },
        content: blocks.length ? blocks : [{ type: 'paragraph' }],
      };
      if (vMerge === 'restart') vmBottom.set(cell, lineSz(tcPr, 'bottom'));
      if (vMerge === 'restart') for (let i = 0; i < span; i++) open.set(col + i, cell);
      else for (let i = 0; i < span; i++) open.delete(col + i);
      row.content.push(cell);
      col += span;
    }
    if (gridAfter && row.content.length) row.content.push(phantom(col, gridAfter));
    if (!row.content.length) row.content.push({ type: 'table_cell', content: [{ type: 'paragraph' }] });
    rows.push(row);
  }
  return {
    type: 'table',
    attrs: { tblPr: tblPr ? ctx.xml(tblPr) : null, tblGrid: tblGrid ? ctx.xml(tblGrid) : null },
    content: rows,
  };
}

/** Block XML (w:p, w:tbl...) as editor JSON nodes, for content we generate (a table of contents...). */
export function blocksFromXml(xml) {
  const { root, ctx } = fragment(xml);
  return readBlocks(kids(root), ctx);
}

/** Footnotes or endnotes part (w:footnotes / w:endnotes) as [{ id, type, xml, content (JSON blocks) }]. */
export function readNotes(xmlDoc, opts = {}) {
  const root = xmlDoc.documentElement;
  const rootNs = nsDecls(root);
  const ctx = { rootNs, resolveImage: () => null, resolveLink: () => null, resolveChart: () => null, resolveShape: () => null, ...opts };
  ctx.xml = (el) => outerXml(el, rootNs);
  return kids(root).filter((el) => el.localName === 'footnote' || el.localName === 'endnote').map((el) => ({
    id: attr(el, 'id'),
    type: attr(el, 'type') || 'normal',
    xml: ctx.xml(el),
    content: readBlocks(kids(el), ctx),
  }));
}
