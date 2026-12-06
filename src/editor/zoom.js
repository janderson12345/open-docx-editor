// Zoom, as Word's View > Zoom: the pages drawn larger or smaller, at a percentage or fitted to the window's width (Page
// Width) or to show a whole page (One Page), fitted again as the window resizes; 'fitWidth' is Page Width never above
// 100% (a viewer in a panel: smaller as the panel narrows, the page's own size where it's wider). Only what's shown changes: the pages
// are laid out at 100% and drawn scaled (a transform), so every line breaks where it does at 100%, and printing and PDF
// export are at full size. (Not CSS zoom: that lays the text out again at the zoomed size, where Edge's hinted widths
// differ, and at 75% four paragraphs of a sample took a line more than at 100%, their page breaks off on screen.)
import { announce } from './live.js';

export const ZOOM_STEPS = [0.1, 0.25, 0.5, 0.75, 1, 1.25, 1.5, 2, 3, 4, 5];
const MIN = 0.1, MAX = 5;
/** The zooms that fit the window and keep fitting it as it resizes. */
export const FITS = new Set(['pageWidth', 'onePage', 'fitWidth']);

/**
 * Draws `sheet` at zoom `z`: scaled from its top left, its margins making its box in the canvas the size it is drawn
 * (centred while it fits, no room scrolled to beside or below it).
 */
export function drawZoom(sheet, z) {
  const st = sheet.style;
  if (z === 1) {
    for (const p of ['transform', 'transform-origin', 'margin-left', 'margin-right', 'margin-bottom']) st.removeProperty(p);
    return;
  }
  const w = sheet.offsetWidth, h = sheet.offsetHeight;
  st.transformOrigin = '0 0';
  st.transform = `scale(${z})`;
  st.marginLeft = `max(0px, calc((100% - ${w * z}px) / 2))`;
  st.marginRight = `${-w * (1 - z)}px`;
  st.marginBottom = `${-h * (1 - z)}px`;
}

/**
 * Runs `fn` with `sheet` drawn at 100% (its lengths read as the page's own), then as it was; the canvas's scroll kept.
 * (Only the transform: the text isn't laid out again for it.)
 */
export function unscaled(sheet, fn) {
  const t = sheet.style.transform;
  if (!t) return fn();
  const box = sheet.parentElement;
  const x = box?.scrollLeft, y = box?.scrollTop;
  sheet.style.transform = '';
  try { return fn(); } finally {
    sheet.style.transform = t;
    if (box && (box.scrollTop !== y || box.scrollLeft !== x)) { box.scrollTop = y; box.scrollLeft = x; }
  }
}

/**
 * The zoom of one editor: `mount` the scrolling canvas, `sheet` the page column, `page` its size in px.
 * `onChange(zoom)` after each change. Returns { value, mode, set(value | 'pageWidth' | 'onePage'), step(dir), destroy() }.
 */
export function createZoom(mount, sheet, page, onChange = () => {}) {
  let value = 1;
  let mode = null; // 'pageWidth' | 'onePage' | 'fitWidth' | null (a percentage)
  // The zoom a fitted mode asks for now, or null while the canvas has no width (a hidden or collapsed panel: fitted
  // again when it is shown, not drawn at 10% meanwhile).
  const fitted = (m) => {
    const cs = getComputedStyle(mount);
    const w = mount.clientWidth - (parseFloat(cs.paddingLeft) || 0) - (parseFloat(cs.paddingRight) || 0);
    const h = mount.clientHeight - (parseFloat(cs.paddingTop) || 0) - (parseFloat(cs.paddingBottom) || 0);
    if (!(w > 0)) return null;
    const byWidth = w / page.width;
    return m === 'onePage' ? Math.min(byWidth, h / page.height) : m === 'fitWidth' ? Math.min(1, byWidth) : byWidth;
  };
  // The page moves left to make room for the comments column beside it (editor.css odx-has-markup), by up to half that
  // column's width, but only as far as the window has room: never past the canvas's left edge, where scrolling can't
  // reach. (Screen px: the page's left isn't scaled with it.)
  const shift = () => {
    const cs = getComputedStyle(mount);
    const w = mount.clientWidth - (parseFloat(cs.paddingLeft) || 0) - (parseFloat(cs.paddingRight) || 0);
    const room = Math.max(0, (w - page.width * value) / 2);
    sheet.style.setProperty('--odx-markup-left', `${-Math.min(140, room)}px`);
  };
  const apply = (z, say = true) => {
    if (z == null) return;
    const next = Math.round(Math.min(MAX, Math.max(MIN, z)) * 1000) / 1000;
    if (next === value && (value === 1 || sheet.style.transform)) return;
    value = next;
    drawZoom(sheet, value);
    shift();
    onChange(api);
    if (say) announce(`Zoom ${Math.round(value * 100)}%`);
  };
  const api = {
    get value() { return value; },
    get mode() { return mode; },
    /**
     * A zoom (1 is 100%), or 'pageWidth' / 'onePage' to fit the window and keep fitting it, or 'fitWidth': Page Width
     * but never above 100%. A percentage, a zoom step or Ctrl+wheel ends the fitting.
     */
    set(z, quiet = false) {
      if (FITS.has(z)) { mode = z; apply(fitted(z), !quiet); }
      else { mode = null; apply(Number(z) || 1, !quiet); }
    },
    /** The next zoom step up (dir 1) or down (-1), as Word's zoom buttons go. */
    step(dir) {
      const cur = Math.round(value * 100) / 100;
      const next = dir > 0 ? ZOOM_STEPS.find((s) => s > cur + 1e-6) : [...ZOOM_STEPS].reverse().find((s) => s < cur - 1e-6);
      api.set(next ?? (dir > 0 ? MAX : MIN));
    },
    /** Drawn at 100% for a while (a PDF export measuring the pages), then back. */
    suspend() { suspended = true; drawZoom(sheet, 1); },
    resume() { suspended = false; drawZoom(sheet, value); },
    destroy() { ro?.disconnect(); grown?.disconnect(); mount.removeEventListener('wheel', onWheel); },
  };
  // Ctrl+wheel zooms the pages (not the browser's page), in Word's 10% steps.
  const onWheel = (e) => {
    if (!e.ctrlKey) return;
    e.preventDefault();
    mode = null;
    apply(Math.round((value + (e.deltaY < 0 ? 0.1 : -0.1)) * 10) / 10);
  };
  mount.addEventListener('wheel', onWheel, { passive: false });
  // Fitted zooms follow the window.
  const ro = typeof ResizeObserver !== 'undefined' ? new ResizeObserver(() => { if (mode) apply(fitted(mode), false); shift(); }) : null;
  ro?.observe(mount);
  // The page's box made up again as it grows or shrinks (pages added, a wider section): its margins go by its size.
  let suspended = false;
  const grown = typeof ResizeObserver !== 'undefined' ? new ResizeObserver(() => { if (value !== 1 && !suspended && sheet.style.transform) drawZoom(sheet, value); }) : null;
  grown?.observe(sheet);
  shift();
  return api;
}

/** The scale a sheet is drawn at now (1 when none, or while it is drawn at 100% to be measured). */
export const scaleOf = (sheet) => +(/scale\(([\d.]+)\)/.exec(sheet?.style.transform || '')?.[1] || 1);

/**
 * The zoom an editor view's pages are drawn at now (1 when it has none; 1 too while the layout measures them at 100%).
 */
export const zoomOf = (view) => scaleOf((view?.odx?.main || view)?.dom?.parentElement);
