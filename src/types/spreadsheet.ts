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

export interface PersistedSessionSnapshot {
  schemaVersion: 1;
  filename: string;
  sheets: XSpreadsheetData;
  assets: WorkbookAssets;
  activeSheetIndex: number;
  closedSheets: ClosedSheetSnapshot[];
  savedAt: number;
  hadUnsavedChanges: boolean;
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
  changeData?: (cb: () => void) => void;
  deleteCell?: (what?: "all" | "text" | "format" | "merge") => void;
  styles?: XSpreadsheetStyle[];
  autofill?: (
    range: { sri: number; sci: number; eri: number; eci: number },
    what?: "all" | "text" | "format",
  ) => boolean;
  rows: {
    clear: () => void;
    height?: number;
    len?: number;
    getCellOrNew?: (ri: number, ci: number) => XSpreadsheetCell;
    getHeight?: (ri: number) => number;
    sumHeight?: (min: number, max: number) => number;
    _?: Record<string | number, XSpreadsheetRow>;
  };
  cols?: {
    indexWidth?: number;
    len?: number;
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

export interface XSpreadsheetBottombar {
  /** @deprecated Kept optional during transition; prefer `items` and callback hooks. */
  menu?: {
    items?: Array<{ el?: HTMLElement }>;
  };
  menuEl?: HTMLElement;
  items?: XSpreadsheetBottombarItem[];
  dataNames?: string[];
  activeEl?: XSpreadsheetBottombarItem;
  deleteEl?: XSpreadsheetBottombarItem;
  moreEl?: { reset?: (names: string[]) => void };
  addItem?: (name: string, active?: boolean) => void;
  deleteItem?: () => [number, number] | [number];
  clickSwap?: (item: XSpreadsheetBottombarItem) => void;
  clickSwap2?: (item: XSpreadsheetBottombarItem) => void;
  addFunc?: () => void;
  swapFunc?: (index: number) => void;
  deleteFunc?: () => void;
  updateFunc?: (index: number, value: string) => void;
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
  };
  verticalScrollbar?: {
    set: (distance: number, height: number) => void;
  };
  horizontalScrollbar?: {
    set: (distance: number, width: number) => void;
  };
  toolbar?: unknown;
  editor?: unknown;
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
