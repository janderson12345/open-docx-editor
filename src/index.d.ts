// Types for the one-call setup (mountDocxEditor) and the session; the rest of the API is exported untyped.

export type DocxSource = Uint8Array | ArrayBuffer | Blob | File | Response;

/** A zoom: 1 is 100%; 'pageWidth' fits the page to the container's width, 'onePage' shows a whole page, 'fitWidth' is
 *  'pageWidth' never above 100%. */
export type Zoom = number | 'pageWidth' | 'onePage' | 'fitWidth';

export interface OpenTimings { read: number; parse: number; editor: number; layout: number; total: number }

export interface FieldInfo { tag: string | null; alias: string | null; kind: string; value: string; checked?: boolean; items?: { text: string; value: string }[]; block?: boolean }

export interface MountOptions {
  onChange?: (view: unknown) => void;
  /** Replaces the default download of File > Create a Copy (e.g. upload a copy to your server). */
  onSave?: (bytes: Uint8Array, fileName: string) => void;
  /** Save back to where the file came from: with it, File > Save, a Save button before the ribbon's tabs and Ctrl+S
   *  (Cmd+S) call it with the document's bytes, one save at a time. When the promise it returns resolves, the
   *  document is marked saved (markSaved); when it rejects, the error is shown above the editor and it stays unsaved.
   *  `features.save: false` hides Save; it is always off when read-only. */
  onSaveFile?: (bytes: Uint8Array, fileName: string) => void | Promise<unknown>;
  onOpened?: (timings: OpenTimings, fileName: string) => void;
  onError?: (error: unknown) => void;
  fileName?: string;
  /** Names the tracked changes and comments made here. */
  author?: string;
  readOnly?: boolean;
  /** The zoom the first document opens at (100% if not given): a number (0.1 to 5) or a fitted mode, kept fitting as
   *  the container resizes. 'fitWidth' suits a viewer in a resizable panel: the page shrinks to the panel's width when
   *  it is narrower, and stays at 100% when it is wider. Later documents keep the zoom the one before had. */
  zoom?: Zoom;
  /** Turn tabs or groups off by name, e.g. { review: false, comments: false }; `save: false` hides Save (onSaveFile). */
  features?: Record<string, boolean>;
  toolbar?: boolean;
  /** Start with the one-line simplified ribbon ('simple') or the full one ('classic'); without it, the user's last
   *  choice in this browser. The ribbon's own button still switches. */
  ribbon?: 'simple' | 'classic';
  /** Fill-in mode: only content controls (form fields) can be changed. */
  forms?: boolean;
  /** The PDF exporter (exportPdf from 'open-docx-editor/pdf'): File > Export then downloads a PDF of the pages. */
  pdf?: (editor: DocxEditorApi, options?: { title?: string; author?: string }) => Promise<Uint8Array>;
  /** Co-editing: a room from collaboration() in 'open-docx-editor/collab'. Mount after the provider has synced. */
  collab?: unknown;
  /** Replaces the PDF download (with `pdf`). */
  onSavePdf?: (bytes: Uint8Array, fileName: string) => void;
  /** After each open, the fonts the document asks for that this computer lacks (only when there are any). Lines set in a
   *  substitute may break differently from Word's; import 'open-docx-editor/fonts.css' for metric-compatible ones. */
  onMissingFonts?: (fonts: MissingFont[]) => void;
  /** Keep unsaved changes in this browser (IndexedDB) and offer them back on opening; off by default. `key` names the
   *  document (its file name if not given), `delayMs` how long after an edit it's kept (3000). */
  drafts?: boolean | { key?: string; delayMs?: number };
  /** In place of the built-in notice: a draft of unsaved changes was found on opening. */
  onDraft?: (draft: Draft, actions: { restore(): Promise<void>; discard(): Promise<void> }) => void;
  /** This user's names besides `author` (an e-mail address, DOMAIN\name), as Word names the editors of a protected
   *  document's editable parts. `features.protection: false` ignores Restrict Editing, Mark as Final and Always open
   *  read-only (for a host that enforces its own rights). */
  editors?: string[];
  /** Mail merge's recipients (records, or { records, fields }): the Mailings tab previews and merges them. */
  mergeData?: MergeRecord[] | { records: MergeRecord[]; fields?: string[] } | null;
  /** Finish & Merge's merged document (downloaded when not given). */
  onMerge?: (bytes: Uint8Array, fileName: string) => void;
  /** Your AI model, for Home > AI Writing: rewrites of the selection (tracked under `aiAuthor`), a summary, or answers. */
  ai?: (request: AiRequest) => Promise<string | { text: string }>;
  /** The name AI Writing's tracked changes go under ('AI'). */
  aiAuthor?: string;
  /**
   * The stand-in fonts: `base`, where they load from (a folder with the package's src/fonts contents; default this
   * release's on jsDelivr; false: the host loads them itself), and `substitutes` for fonts a computer lacks.
   */
  /**
   * The stand-in fonts. base: where the editor's own stand-ins load from (default FONTS_CDN; a folder holding a copy of
   * src/fonts; false: the host loads them). substitutes: the host's own choice for a missing font. omf: where the
   * open-metric-fonts packages load from, for the Microsoft fonts they stand in for (default OMF_CDN; a folder holding
   * the packages as npm has them, <folder>/<package>/files/; false: not used).
   */
  fonts?: { base?: string | false; substitutes?: Record<string, string | { family: string; url?: string }>; omf?: string | false };
}

/** This release's version, and the jsDelivr address its stand-in fonts load from by default. */
export const VERSION: string;
export const FONTS_CDN: string;
/** The jsDelivr address the open-metric-fonts packages load from by default (npm's @open-metric-fonts). */
export const OMF_CDN: string;
/** The open-metric-fonts release the editor's map of them was made from (the one to self-host). */
export const OMF_VERSION: string;

/** What AI Writing asks your model: an action on `text` (the selection, or the cursor's paragraph). */
export interface AiRequest {
  action: 'rewrite' | 'shorter' | 'longer' | 'formal' | 'casual' | 'proofread' | 'summarize' | 'ask';
  /** For a rewrite: what it is ("Make it shorter"). */
  instruction?: string;
  /** For 'ask': the question. */
  prompt?: string;
  text: string;
  /** The paragraphs before and after it, and the whole document's text. */
  before: string;
  after: string;
  document: string;
  /** Aborted when another request replaces this one. */
  signal: AbortSignal;
}

/** A document's Restrict Editing (Word's Review > Restrict Editing, Mark as Final, Always open read-only). */
export interface Protection {
  edit: 'readOnly' | 'comments' | 'trackedChanges' | 'forms' | null;
  enforced: boolean;
  /** Limited to the styles not locked, with no direct formatting. */
  formatting: boolean;
  /** A password is needed to stop it. */
  password: boolean;
  readOnlyRecommended: boolean;
  passwordToModify: boolean;
  final: boolean;
  /** Held read-only (marked final, read-only recommended, a password to modify) until editAnyway(). */
  readOnlyNow: boolean;
}

/** Unsaved changes kept in the browser (see MountOptions.drafts). */
export interface Draft { key: string; name: string; savedAt: number; bytes: Uint8Array; }

/** A font the document asks for that isn't available, and the font drawn instead (null: the browser's generic one). */
/** `standIn`: drawn in one of the editor's own stand-ins, another font sized to this one's widths (substitute null). */
export interface MissingFont { font: string; substitute: string | null; standIn: boolean; }

export interface DocxEditorApi {
  readonly view: unknown;
  readonly fileName: string;
  readonly readOnly: boolean;
  readonly forms: boolean;
  readonly formsProtected: boolean;
  /** The open document's protection, or null with none open. */
  readonly protection: Protection | null;
  /** Start enforcing protection (saved with the document; Word enforces it too). */
  protect(options: { edit?: Protection['edit']; formatting?: boolean; password?: string }): Promise<void>;
  /** The zoom the pages are shown at (1 is 100%). The layout, printing and PDF export are always at 100%. */
  readonly zoom: number;
  /** Show the pages at a zoom (0.1 to 5), or fitted to the window as it resizes: 'pageWidth', 'onePage', or 'fitWidth'
   *  (Page Width, never above 100%). A zoom the user picks afterwards (View > Zoom, Ctrl+wheel) ends the fitting. */
  setZoom(zoom: Zoom): void;
  /** Stop protection: false when `password` isn't the document's. */
  unprotect(password?: string): Promise<boolean>;
  /** Edit Anyway (a document marked final or to open read-only; with a password to modify, it): whether it can be edited now. */
  editAnyway(password?: string): Promise<boolean>;
  /**
   * Resolves once the pages are as they will stay until something changes: the fonts the text asked for loaded, a long
   * document laid out in full, no layout pending (at most `maxMs`, 10000). The container also gets an `odx-settled`
   * event (`detail.pages`) each time the pages settle, and an `odx-find` event (`detail: { index, total, part }`) each
   * time Find shows a match.
   */
  whenSettled(maxMs?: number): Promise<void>;
  /** True once the document has been edited since it was opened or last saved with markSaved(). */
  dirty: boolean;
  timings: OpenTimings | null;
  /** The fonts the open document asks for that this computer lacks. */
  missingFonts(): Promise<MissingFont[]>;
  /** `reopen`: the same document again (after a page setup change, or a restored draft): it keeps its unsaved state. */
  open(src: DocxSource, fileName?: string, options?: { share?: boolean; reopen?: boolean }): Promise<OpenTimings>;
  newDocument(options?: { share?: boolean }): void;
  /** Word's Update Fields for the body (page numbers, PAGEREF, REF, STYLEREF, the table of contents): how many changed. */
  updateFields(): number;
  /** An agent's view of the open document: its edits are tracked changes under `author` ('AI') in this editor. */
  agent(options?: { author?: string }): import('./agent.js').AgentDocument;
  save(): Uint8Array;
  download(fileName?: string): void;
  /** The pages as a PDF (needs the `pdf` option). */
  exportPdf(): Promise<Uint8Array>;
  downloadPdf(fileName?: string): Promise<Uint8Array>;
  /** Clears `dirty` and, with `drafts`, the draft kept in the browser. */
  markSaved(): void;
  /** Save as the Save button does (onSaveFile): true once saved, false when Save is off; rejects with the hook's
   *  error. A call while a save runs gets that save. */
  requestSave(): Promise<boolean>;
  /** True while a save (requestSave, the Save button or Ctrl+S) is running. */
  readonly saving: boolean;
  /** The draft of unsaved changes kept for the open document, or null (with `drafts`). */
  draft(): Promise<Draft | null>;
  setReadOnly(on: boolean): void;
  setForms(on: boolean): void;
  setFeatures(features: Record<string, boolean>): void;
  /** Switch the ribbon to the one-line simplified layout ('simple') or the full one ('classic'). */
  setRibbon(mode: 'simple' | 'classic'): void;
  /** The ribbon's layout now. */
  readonly ribbon: 'simple' | 'classic';
  getFields(): FieldInfo[];
  getFieldValues(): Record<string, string | boolean>;
  setFieldValues(values: Record<string, string | boolean>): unknown;
  /** Mail merge's recipients, and the field names Insert Merge Field offers (else the records' keys); null clears them. */
  setMergeData(records: MergeRecord[] | null, fields?: string[] | null): void;
  /** The document's merge field names. */
  readonly mergeFields: string[];
  /** Preview Results: each recipient's values in place of the fields (on screen), at record `index`; false: off. */
  previewMerge(on?: boolean, index?: number): void;
  /** Finish & Merge: the document merged with the recipients (or `records`). */
  mailMerge(options?: { records?: MergeRecord[]; combine?: true }): { bytes: Uint8Array; fields: string[]; missing: string[] };
  mailMerge(options: { records?: MergeRecord[]; combine: false }): { files: Uint8Array[]; fields: string[]; missing: string[] };
  destroy(): void;
}

export function mountDocxEditor(container: HTMLElement, options?: MountOptions): DocxEditorApi;

export class DocxSession {
  constructor(bytes: Uint8Array | ArrayBuffer, options?: Record<string, unknown>);
  static blank(options?: Record<string, unknown>): DocxSession;
  doc: unknown;
  save(doc?: unknown): Uint8Array;
}

export function blankDocxBytes(): Uint8Array;
export function readFieldValues(bytes: Uint8Array): Record<string, string | boolean>;
export function fillFields(bytes: Uint8Array, values: Record<string, string | boolean>): { bytes: Uint8Array; missing: string[] };

/** A mail-merge record: merge field name -> value (matched ignoring case and spaces, as Word matches them). */
export type MergeRecord = Record<string, string | number | Date | null | undefined>;
/**
 * Mail merge (Word's Finish & Merge > Edit Individual Documents): the records into the .docx's merge fields
 * (MERGEFIELD with its \* \# \@ \b \f switches, MERGEREC, MERGESEQ), as plain text in the fields' formatting. With
 * `combine` (the default) one .docx, each record starting on a new page; without, one .docx per record.
 */
export function mailMerge(bytes: Uint8Array, records: MergeRecord[], options?: { combine?: true }): { bytes: Uint8Array; fields: string[]; missing: string[] };
export function mailMerge(bytes: Uint8Array, records: MergeRecord[], options: { combine: false }): { files: Uint8Array[]; fields: string[]; missing: string[] };
/** The names of a .docx's merge fields, each once, in order. */
export function mergeFieldNames(bytes: Uint8Array): string[];
/** A merge field's value with the field's switches applied (\* Upper, \# "$#,##0.00", \@ "MMMM d, yyyy", \b, \f). */
export function formatMergeValue(value: unknown, instr: string): string;

export const schema: unknown;
export const commands: Record<string, unknown>;
export const track: Record<string, unknown>;
export function createEditor(...args: unknown[]): unknown;
export function saveEditor(...args: unknown[]): unknown;
export function createToolbar(...args: unknown[]): unknown;
export function setXmlImpl(impl: { DOMParser: unknown; XMLSerializer: unknown }): void;
export function listFields(...args: unknown[]): unknown;
export function fieldValues(...args: unknown[]): unknown;
export function setFieldValues(...args: unknown[]): unknown;
export function setForms(...args: unknown[]): unknown;
