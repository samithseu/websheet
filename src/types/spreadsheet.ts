import type { InCellImageRef, SheetOverlayObject, WorkbookAssets } from "./workbookAssets";

export interface XSpreadsheetCell {
  text?: string | number | boolean;
  value?: string | number | boolean;
  formula?: string;
  style?: number;
  merge?: [number, number];
  image?: InCellImageRef;
}

export interface XSpreadsheetRow {
  height?: number;
  cells: {
    [colIndex: number]: XSpreadsheetCell;
  };
}

export interface XSpreadsheetCol {
  width?: number;
  style?: number;
}

export interface XSpreadsheetFont {
  name?: string;
  size?: number;
  bold?: boolean;
  italic?: boolean;
}

export interface XSpreadsheetStyle {
  bgcolor?: string;
  color?: string;
  align?: "left" | "center" | "right" | string;
  valign?: "top" | "middle" | "bottom" | string;
  textwrap?: boolean;
  strike?: boolean;
  underline?: boolean;
  format?: string;
  border?: Record<string, unknown>;
  font?: XSpreadsheetFont;
  [key: string]: unknown;
}

export interface XSpreadsheetFontOption {
  key: string;
  title: string;
  group: "khmer" | "english" | "system";
}

export type XSpreadsheetAutofillHandler = (
  dataProxy: XSpreadsheetDataProxy,
  srcRange: { sri: number; sci: number; eri: number; eci: number },
  dstRange: { sri: number; sci: number; eri: number; eci: number },
  what: "all" | "text" | "format",
  ctrlOrAltPressed: boolean,
) => void;

export interface XSpreadsheetSheet {
  name: string;
  freeze?: string;
  styles?: XSpreadsheetStyle[];
  merges?: string[];
  validations?: unknown[];
  autofilter?: unknown;
  cols?: {
    len?: number;
    [colIndex: number]: XSpreadsheetCol;
  };
  rows: {
    len?: number;
    [rowIndex: number]: XSpreadsheetRow;
  };
}

export type XSpreadsheetData = XSpreadsheetSheet[];

export interface ClosedSheetSnapshot {
  id: string;
  sheet: XSpreadsheetSheet;
  originalIndex: number;
  overlays: SheetOverlayObject[];
  closedAt: number;
}

export interface XlsxSourceSheetManifest {
  name: string;
  sheetId: string;
  rId: string;
  /** Leading-slash CFB path, e.g. "/xl/worksheets/sheet1.xml" */
  sheetPath: string;
  /** Leading-slash CFB path, e.g. "/xl/worksheets/_rels/sheet1.xml.rels" */
  relsPath: string;
  /** Existing primary drawing path if present at open time, e.g. "/xl/drawings/drawing1.xml" */
  drawingPath?: string;
}

export interface XlsxCellBaseline {
  /** Normalized display/raw text (formulas prefixed with "=" if grid-supported) */
  t: string;
  /** Preserved unsupported formula body (without "=") if imported via cell.formula */
  f?: string;
  /** Baseline index into XlsxSheetBaseline.styles (for imported fonts/styles) */
  s?: number;
  /** Baseline in-cell image assetId */
  img?: string;
  fit?: "contain" | "cover";
  alt?: string;
}

export interface XlsxSheetBaseline {
  name: string;
  /** Canonical sorted A1:B2 merge strings */
  merges: string[];
  /** Explicit imported column widths (px) keyed by 0-based col index */
  colWidths: Record<number, number>;
  /** Explicit imported row heights (px) keyed by 0-based row index */
  rowHeights: Record<number, number>;
  /** Snapshot of imported sheet.styles[] (e.g. Phase 2B cell fonts) */
  styles: XSpreadsheetStyle[];
  /** Sparse map keyed by `${row}:${col}` for populated/styled/image cells only */
  cells: Record<string, XlsxCellBaseline>;
}

export interface XlsxSourcePackage {
  /** Deterministic content-derived ID for write-once IDB deduplication */
  id: string;
  /** Unmodified original .xlsx ZIP bytes */
  bytes: Uint8Array;
  /** Cached bytes.byteLength for O(1) persistence cap checks */
  byteLength: number;
  sheetManifest: XlsxSourceSheetManifest[];
  baselineSheets: XlsxSheetBaseline[];
  /** Deep-cloned overlay metadata per sheet (references MediaAsset IDs; zero binary duplication) */
  baselineOverlaysBySheet: Record<string, SheetOverlayObject[]>;
  /** True if workbook already had XLRICHVALUE, <valueMetadata>, /xl/richData/rdrichvalue.xml, or /xl/cellimages.xml */
  hasExistingInCellImageParts: boolean;
}

export type XlsxFallbackReason =
  | "no-source-package"
  | "sheets-changed"
  | "unsupported-xml-prefix"
  | "shared-formula-conflict"
  | "table-header-conflict"
  | "existing-rich-data-conflict"
  | "validation-failed";

export type XlsxSaveMode = "passthrough-unchanged" | "passthrough" | "rebuild";

export interface XlsxSaveResult {
  blob: Blob;
  mode: XlsxSaveMode;
  fallbackReason?: XlsxFallbackReason;
}

export interface PersistedSessionSnapshot {
  schemaVersion: 1;
  filename: string;
  sheets: XSpreadsheetData;
  assets: WorkbookAssets;
  activeSheetIndex: number;
  closedSheets: ClosedSheetSnapshot[];
  savedAt: number;
  hadUnsavedChanges: boolean;
  xlsxSource?: XlsxSourcePackage;
  /** Persisted flag preventing sheet delete+add+rename or swap bypass across tab reload */
  sheetStructureMutated?: boolean;
}

export interface CanvasThemePalette {
  mode: "light" | "dark";
  canvasBg: string;
  headerBg: string;
  headerText: string;
  gridLine: string;
  hiddenIndicator: string;
  selectionHeaderTint: string;
  defaultCellBg: string;
  defaultCellText: string;
}

export interface XSpreadsheetDataProxy {
  name: string;
  getData: () => XSpreadsheetSheet;
  setCellText: (r: number, c: number, text: string, state?: string) => void;
  getCell: (r: number, c: number) => XSpreadsheetCell | undefined;
  getCellTextOrDefault?: (r: number, c: number) => string;
  getSelectedValidator?: () => unknown;
  changeData?: (cb: () => void) => void;
  deleteCell?: (what?: "all" | "text" | "format" | "merge") => void;
  styles?: XSpreadsheetStyle[];
  freeze?: [number, number];
  freezeTotalWidth?: () => number;
  freezeTotalHeight?: () => number;
  exceptRowSet?: Set<number>;
  getRect?: (range: { sri: number; sci: number; eri: number; eci: number }) => {
    left: number;
    top: number;
    width: number;
    height: number;
    l?: number;
    t?: number;
  };
  getSelectedRect?: () => {
    left: number;
    top: number;
    width: number;
    height: number;
    l?: number;
    t?: number;
  };
  getCellRectByXY?: (
    x: number,
    y: number,
  ) => {
    ri: number;
    ci: number;
    left: number;
    top: number;
    width: number;
    height: number;
  };
  merges?: {
    getFirstIncludes?: (
      ri: number,
      ci: number,
    ) => { sri: number; sci: number; eri: number; eci: number } | null;
    union?: (range: { sri: number; sci: number; eri: number; eci: number }) => {
      sri: number;
      sci: number;
      eri: number;
      eci: number;
    };
  };
  __wsRowTop?: Float64Array | null;
  __wsColLeft?: Float64Array | null;
  autofill?: (
    range: { sri: number; sci: number; eri: number; eci: number },
    what?: "all" | "text" | "format",
  ) => boolean;
  rows: {
    clear: () => void;
    height?: number;
    len?: number;
    isHide?: (ri: number) => boolean;
    getCellOrNew?: (ri: number, ci: number) => XSpreadsheetCell;
    setCellText?: (ri: number, ci: number, text: string) => void;
    getHeight?: (ri: number) => number;
    sumHeight?: (min: number, max: number) => number;
    _?: Record<string | number, XSpreadsheetRow>;
  };
  cols?: {
    indexWidth?: number;
    len?: number;
    isHide?: (ci: number) => boolean;
    getWidth?: (ci: number) => number;
    sumWidth?: (min: number, max: number) => number;
    _?: Record<string | number, XSpreadsheetCol>;
  };
  scroll?: {
    x: number;
    y: number;
    ri: number;
    ci: number;
  };
  selector?: {
    ri: number;
    ci: number;
    headerMode?: "row" | "col" | null;
    range: {
      sri: number;
      sci: number;
      eri: number;
      eci: number;
      set?: (sri: number, sci: number, eri: number, eci: number) => void;
    };
    set?: (ri: number, ci: number, indexesUpdated?: boolean) => void;
    setIndexes?: (ri: number, ci: number) => void;
  };
  viewWidth?: () => number;
  viewHeight?: () => number;
  viewRange?: () => { sri: number; sci: number; eri: number; eci: number };
  settings?: {
    evalPaused?: boolean;
  };
}

export interface XSpreadsheetBottombarItem {
  el?: HTMLElement;
}

export interface BeforeInstallPromptEvent extends Event {
  prompt: () => Promise<void>;
  userChoice: Promise<{ outcome: "accepted" | "dismissed" }>;
}

export interface XSpreadsheetBottombar {
  /** @deprecated Kept optional during transition; prefer `items` and callback hooks. */
  menu?: {
    items?: Array<{ el?: HTMLElement }>;
  };
  items?: XSpreadsheetBottombarItem[];
  dataNames?: string[];
  activeEl?: XSpreadsheetBottombarItem;
  deleteEl?: XSpreadsheetBottombarItem;
  moreEl?: { reset?: (names: string[]) => void };
  swapFunc?: (index: number) => void;
  updateFunc?: (index: number, value: string) => void;
}

export interface FormulaCanvasHighlight {
  sri: number;
  sci: number;
  eri: number;
  eci: number;
  colorIndex: number;
  isActive?: boolean;
  isFullRow?: boolean;
  isFullCol?: boolean;
}

export type XSpreadsheetCellColorResolver = (
  rawColor: string | null | undefined,
  rawBg: string | null | undefined,
  theme: CanvasThemePalette,
) => { bg: string; color: string };

export type XSpreadsheetBorderColorResolver = (
  rawBorderColor: string | null | undefined,
  effectiveBg: string,
  theme: CanvasThemePalette,
) => string;

export type XSpreadsheetGridKeyHandler = (
  sheet: XSpreadsheetSheetInternal,
  event: KeyboardEvent,
) => boolean;

export type XSpreadsheetFormulaHighlightRenderer = (
  draw: { ctx: CanvasRenderingContext2D; width?: () => number; height?: () => number },
  data: XSpreadsheetDataProxy,
  viewRange: { sri: number; sci: number; eri: number; eci: number },
  fw: number,
  fh: number,
  tx: number,
  ty: number,
  x: number,
  y: number,
  freezeRow: number,
  freezeCol: number,
) => void;

export interface XSpreadsheetEditorInternal {
  inputText?: string;
  el?: { el?: HTMLElement };
  areaEl?: { el?: HTMLElement };
  textEl?: {
    el?: HTMLTextAreaElement;
    val?: (text?: string) => string;
  };
  textlineEl?: {
    el?: HTMLElement;
    html?: (text?: string) => void;
  };
  suggest?: {
    items?: unknown[];
    filterItems?: unknown[];
    hide?: () => void;
  };
  clear?: () => void;
  setText?: (text: string) => void;
  setCell?: (cell: XSpreadsheetCell | null | undefined, validator?: unknown) => void;
  setOffset?: (
    offset: { left: number; top: number; width: number; height: number },
    suggestPosition?: "top" | "bottom",
  ) => void;
  change?: (state: string, text: string) => void;
}

export interface XSpreadsheetSheetInternal {
  data: XSpreadsheetDataProxy;
  undo: () => void;
  redo: () => void;
  reload: () => void;
  resetData?: (data: XSpreadsheetDataProxy) => void;
  table?: {
    render: () => void;
  };
  selector?: {
    set?: (ri: number, ci: number, indexesUpdated?: boolean) => void;
    setIndexes?: (ri: number, ci: number) => void;
    setEnd?: (ri: number, ci: number, moving?: boolean) => void;
    moveIndexes?: [number, number];
    indexes?: [number, number];
    range?: {
      sri: number;
      sci: number;
      eri: number;
      eci: number;
      set?: (sri: number, sci: number, eri: number, eci: number) => void;
    };
  };
  verticalScrollbar?: {
    set: (distance: number, height: number) => void;
    scroll?: () => number;
    move?: (distance: { top?: number; left?: number }) => void;
  };
  horizontalScrollbar?: {
    set: (distance: number, width: number) => void;
    scroll?: () => number;
    move?: (distance: { top?: number; left?: number }) => void;
  };
  contextMenu?: {
    setMode?: (mode: string) => void;
  };
  getTableOffset?: () => { width: number; height: number };
  trigger?: (event: string, ...args: unknown[]) => void;
  toolbar?: {
    reset?: () => void;
  };
  editor?: XSpreadsheetEditorInternal;
  focusing?: boolean;
  el?: { el?: HTMLElement };
}

export interface XSpreadsheetInstance {
  loadData: (data: XSpreadsheetData) => XSpreadsheetInstance;
  getData: () => XSpreadsheetData;
  cellText: (r: number, c: number, text: string, sheetIndex?: number) => XSpreadsheetInstance;
  cell: (r: number, c: number, sheetIndex?: number) => XSpreadsheetCell | undefined;
  reRender: () => XSpreadsheetInstance;
  on: {
    (
      event: "cell-selected",
      handler: (cell: XSpreadsheetCell | null | undefined, ri: number, ci: number) => void,
    ): XSpreadsheetInstance;
    (
      event: "cells-selected",
      handler: (
        cell: XSpreadsheetCell | null | undefined,
        range: { sri: number; sci: number; eri: number; eci: number },
      ) => void,
    ): XSpreadsheetInstance;
    (
      event: "cell-edited",
      handler: (text: string, ri: number, ci: number) => void,
    ): XSpreadsheetInstance;
    (event: string, handler: (...args: unknown[]) => void): XSpreadsheetInstance;
  };
  change: (handler: (data: unknown) => void) => XSpreadsheetInstance;
  deleteSheet?: () => void;
  addSheet?: (name?: string, active?: boolean) => XSpreadsheetDataProxy;
  sheetIndex?: number;
  sheet: XSpreadsheetSheetInternal;
  datas: XSpreadsheetDataProxy[];
  bottombar?: XSpreadsheetBottombar;
}

export type XSpreadsheetFormulaEvaluator = (
  rawText: string,
  dataProxy: XSpreadsheetDataProxy,
  rowIndex: number,
  colIndex: number,
) => string;

export type XSpreadsheetCellImageDrawer = (
  ctx: CanvasRenderingContext2D,
  box: { x: number; y: number; width: number; height: number },
  cell: XSpreadsheetCell,
  dataProxy: XSpreadsheetDataProxy,
  rowIndex: number,
  colIndex: number,
) => void;

export interface WebSheetXSpreadsheetHooks {
  formulas: Array<{
    key: string;
    title: string | (() => string);
    render: (ary: unknown[]) => unknown;
  }>;
  formulaMap: Record<
    string,
    {
      key: string;
      title: string | (() => string);
      render: (ary: unknown[]) => unknown;
    }
  >;
  evaluator: XSpreadsheetFormulaEvaluator | null;
  cellImageRenderer: XSpreadsheetCellImageDrawer | null;
  canvasTheme: CanvasThemePalette | null;
  dataVersion: number;
  bumpDataVersion: () => void;
  setEvaluator: (fn: XSpreadsheetFormulaEvaluator | null) => void;
  setCellImageRenderer: (fn: XSpreadsheetCellImageDrawer | null) => void;
  setCanvasTheme: (palette: CanvasThemePalette | null) => void;
  fonts?: XSpreadsheetFontOption[] | null;
  setFonts?: (fonts: XSpreadsheetFontOption[] | null) => void;
  onFontSelect?: ((fontName: string) => void) | null;
  setOnFontSelect?: (fn: ((fontName: string) => void) | null) => void;
  autofillHandler?: XSpreadsheetAutofillHandler | null;
  setAutofillHandler?: (fn: XSpreadsheetAutofillHandler | null) => void;
  onCornerDoubleClick?: ((sheet: XSpreadsheetSheetInternal) => void) | null;
  setOnCornerDoubleClick?: (fn: ((sheet: XSpreadsheetSheetInternal) => void) | null) => void;
  autofillModifier?: boolean;
  cellColorResolver?: XSpreadsheetCellColorResolver | null;
  setCellColorResolver?: (fn: XSpreadsheetCellColorResolver | null) => void;
  borderColorResolver?: XSpreadsheetBorderColorResolver | null;
  setBorderColorResolver?: (fn: XSpreadsheetBorderColorResolver | null) => void;
  onGridKeyDown?: XSpreadsheetGridKeyHandler | null;
  setOnGridKeyDown?: (fn: XSpreadsheetGridKeyHandler | null) => void;
  onRenderFormulaHighlights?: XSpreadsheetFormulaHighlightRenderer | null;
  setOnRenderFormulaHighlights?: (fn: XSpreadsheetFormulaHighlightRenderer | null) => void;
  suppressEditorFocus?: boolean;
}

function decodeA1CellRef(ref: string): { r: number; c: number } | null {
  const m = /^([A-Za-z]+)(\d+)$/.exec(ref.trim());
  if (!m) return null;
  const colStr = m[1].toUpperCase();
  const rowNum = Number.parseInt(m[2], 10);
  if (!Number.isFinite(rowNum) || rowNum < 1) return null;
  let col = 0;
  for (let i = 0; i < colStr.length; i++) {
    col = col * 26 + (colStr.charCodeAt(i) - 64);
  }
  return { r: rowNum - 1, c: col - 1 };
}

/**
 * Pure, non-mutating dimension recovery covering populated cells, A1 merges,
 * and overlay bottom-right bounds. Keeps zero external imports (no `xlsx`).
 */
export function ensureSheetDimensions(
  sheets: XSpreadsheetData,
  assets?: WorkbookAssets,
): XSpreadsheetData {
  let anyChanged = false;
  const result = sheets.map((sheet) => {
    let maxRow = 0;
    let maxCol = 0;

    if (sheet.rows && typeof sheet.rows === "object") {
      for (const rKey of Object.keys(sheet.rows)) {
        if (rKey === "len") continue;
        const ri = Number(rKey);
        if (!Number.isInteger(ri) || ri < 0) continue;
        const row = sheet.rows[ri];
        if (!row || typeof row !== "object") continue;
        if (ri > maxRow) maxRow = ri;
        if (row.cells && typeof row.cells === "object") {
          for (const cKey of Object.keys(row.cells)) {
            const ci = Number(cKey);
            if (!Number.isInteger(ci) || ci < 0) continue;
            if (ci > maxCol) maxCol = ci;
          }
        }
      }
    }

    if (sheet.cols && typeof sheet.cols === "object") {
      for (const cKey of Object.keys(sheet.cols)) {
        if (cKey === "len") continue;
        const ci = Number(cKey);
        if (!Number.isInteger(ci) || ci < 0) continue;
        if (ci > maxCol) maxCol = ci;
      }
    }

    if (Array.isArray(sheet.merges)) {
      for (const merge of sheet.merges) {
        if (typeof merge !== "string") continue;
        const parts = merge.split(":");
        const endPart = parts[parts.length - 1];
        const decoded = decodeA1CellRef(endPart);
        if (decoded) {
          if (decoded.r > maxRow) maxRow = decoded.r;
          if (decoded.c > maxCol) maxCol = decoded.c;
        }
      }
    }

    const overlays = assets?.overlaysBySheet?.[sheet.name];
    if (Array.isArray(overlays)) {
      for (const item of overlays) {
        if (!item?.from) continue;
        const endCol = item.from.col + Math.ceil((item.from.colOffPx + item.widthPx) / 110);
        const endRow = item.from.row + Math.ceil((item.from.rowOffPx + item.heightPx) / 26);
        if (endRow > maxRow) maxRow = endRow;
        if (endCol > maxCol) maxCol = endCol;
      }
    }

    const currentRowLen = typeof sheet.rows?.len === "number" ? sheet.rows.len : 100;
    const currentColLen = typeof sheet.cols?.len === "number" ? sheet.cols.len : 26;
    const targetRowLen = Math.max(currentRowLen, maxRow + 1);
    const targetColLen = Math.max(currentColLen, maxCol + 1);

    if (sheet.rows?.len === targetRowLen && sheet.cols?.len === targetColLen) {
      return sheet;
    }

    anyChanged = true;
    const nextRows = sheet.rows ? { ...sheet.rows, len: targetRowLen } : { len: targetRowLen };
    const nextCols = sheet.cols ? { ...sheet.cols, len: targetColLen } : { len: targetColLen };
    return {
      ...sheet,
      rows: nextRows,
      cols: nextCols,
    };
  });

  return anyChanged ? result : sheets;
}

export function getSpreadsheetFactory():
  | ((container: HTMLElement, options?: Record<string, unknown>) => XSpreadsheetInstance)
  | null {
  if (typeof window !== "undefined" && "x_spreadsheet" in window) {
    return (window as unknown as Record<string, unknown>).x_spreadsheet as (
      container: HTMLElement,
      options?: Record<string, unknown>,
    ) => XSpreadsheetInstance;
  }
  return null;
}

export function getXSpreadsheetHooks(): WebSheetXSpreadsheetHooks | null {
  if (typeof window !== "undefined" && "__websheetXSpreadsheet" in window) {
    return (window as unknown as Record<string, unknown>)
      .__websheetXSpreadsheet as WebSheetXSpreadsheetHooks;
  }
  return null;
}
