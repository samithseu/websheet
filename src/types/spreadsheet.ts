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

export interface XSpreadsheetSheet {
  name: string;
  freeze?: string;
  styles?: unknown[];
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
    };
    set: (ri: number, ci: number, indexesUpdated?: boolean) => void;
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
    set: (ri: number, ci: number, indexesUpdated?: boolean) => void;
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
