import * as XLSX from "xlsx";
import type { XSpreadsheetCell, XSpreadsheetData } from "../types/spreadsheet";
import { formatCanvasFontFamily } from "./fontRegistry";
import {
  adaptSheetsToFormulaSources,
  evaluateWorkbookFormula,
  formatFormulaValue,
  type FormulaScalar,
  type FormulaSheetSource,
} from "./formulaEngine";

const FONT_SIZES: Record<number, number> = {
  7.5: 10,
  8: 11,
  9: 12,
  10: 13,
  10.5: 14,
  11: 15,
  12: 16,
  14: 18.7,
  15: 20,
  16: 21.3,
  18: 24,
  22: 29.3,
  24: 32,
  26: 34.7,
  36: 48,
  42: 56,
};

let measureCtx: CanvasRenderingContext2D | null = null;
let lastFont = "";

function getMeasureContext(): CanvasRenderingContext2D | null {
  if (typeof document === "undefined") return null;
  if (!measureCtx) {
    const canvas = document.createElement("canvas");
    measureCtx = canvas.getContext("2d");
    lastFont = "";
  }
  return measureCtx;
}

export function measureTextWidth(text: string, font: string): number {
  const ctx = getMeasureContext();
  if (ctx) {
    if (lastFont !== font) {
      ctx.font = font;
      lastFont = font;
    }
    return ctx.measureText(text).width;
  }
  return text.length * 8.5;
}

export function getFontSizePx(pt: number): number {
  if (FONT_SIZES[pt]) {
    return FONT_SIZES[pt];
  }
  return Math.round(pt * 1.333);
}

interface AutofitDataLike {
  name?: string;
  rows?: {
    _?: Record<string, { cells?: Record<string, XSpreadsheetCell> }>;
    getCell?: (ri: number, ci: number) => XSpreadsheetCell | undefined;
    [rowIndex: number]: { cells?: Record<number, XSpreadsheetCell> } | undefined;
  };
  cols?: {
    len?: number;
    minWidth?: number;
  };
  styles?: unknown[];
  merges?:
    | string[]
    | {
        getFirstIncludes?: (ri: number, ci: number) => { sci: number; eci: number } | undefined;
      };
  autoFilter?: {
    active?: () => boolean;
    hrange?: () => { sci: number; eci: number };
  };
  getCellStyleOrDefault?: (
    ri: number,
    ci: number,
  ) => { font?: { name?: string; size?: number; bold?: boolean; italic?: boolean } } | null;
}

type HorizontalMergeIndex = Map<number, Array<[number, number]>>;

function createTextMeasurer(): (text: string, font: string) => number {
  const widthCache = new Map<string, number>();
  return (text: string, font: string): number => {
    const key = `${font}\0${text}`;
    const cached = widthCache.get(key);
    if (cached !== undefined) {
      return cached;
    }
    const width = measureTextWidth(text, font);
    widthCache.set(key, width);
    return width;
  };
}

function buildHorizontalMergeIndex(data: AutofitDataLike): HorizontalMergeIndex {
  const mergesByRow: HorizontalMergeIndex = new Map();
  if (Array.isArray(data.merges)) {
    for (const m of data.merges) {
      try {
        const range = XLSX.utils.decode_range(m);
        if (range.s.c !== range.e.c) {
          for (let r = range.s.r; r <= range.e.r; r++) {
            let rowMerges = mergesByRow.get(r);
            if (!rowMerges) {
              rowMerges = [];
              mergesByRow.set(r, rowMerges);
            }
            rowMerges.push([range.s.c, range.e.c]);
          }
        }
      } catch {
        // Ignore invalid merge range
      }
    }
  }
  return mergesByRow;
}

function isCellMergedAcrossColumns(
  data: AutofitDataLike,
  ri: number,
  ci: number,
  cell: XSpreadsheetCell,
  mergeIndex: HorizontalMergeIndex,
): boolean {
  if (cell.merge && cell.merge[1] > 0) {
    return true;
  }
  if (
    data.merges &&
    !Array.isArray(data.merges) &&
    typeof data.merges.getFirstIncludes === "function"
  ) {
    const range = data.merges.getFirstIncludes(ri, ci);
    if (range && range.sci !== range.eci) {
      return true;
    }
  }
  const rowMerges = mergeIndex.get(ri);
  if (!rowMerges) {
    return false;
  }
  for (let i = 0; i < rowMerges.length; i++) {
    const [sci, eci] = rowMerges[i];
    if (ci >= sci && ci <= eci) {
      return true;
    }
  }
  return false;
}

function getFormulaSources(
  data: AutofitDataLike,
  options?: AutofitOptions,
): { sources: ReadonlyArray<FormulaSheetSource>; sheetIndex: number } {
  if (options?.sheets && options.sheets.length > 0) {
    return {
      sources: adaptSheetsToFormulaSources(options.sheets),
      sheetIndex: options.sheetIndex ?? 0,
    };
  }
  return {
    sources: [
      {
        name: data.name || "Sheet1",
        getCell: (r: number, c: number) =>
          typeof data.rows?.getCell === "function"
            ? data.rows.getCell(r, c)
            : data.rows?.[r]?.cells?.[c],
        getRowMap: () => data.rows?._,
      },
    ],
    sheetIndex: 0,
  };
}

/**
 * Gets the rendered display text for a cell, evaluating formulas via the unified formula engine.
 */
export function getCellDisplayText(
  data: AutofitDataLike,
  ri: number,
  ci: number,
  options?: AutofitOptions,
  evalCache?: Map<string, FormulaScalar>,
  formulaContext?: { sources: ReadonlyArray<FormulaSheetSource>; sheetIndex: number },
): string {
  const cell =
    typeof data.rows?.getCell === "function"
      ? data.rows.getCell(ri, ci)
      : data.rows?.[ri]?.cells?.[ci];
  if (!cell) return "";

  const rawText = cell.text !== undefined && cell.text !== null ? String(cell.text) : "";
  if (rawText.startsWith("=")) {
    const { sources, sheetIndex } = formulaContext ?? getFormulaSources(data, options);
    const val = evaluateWorkbookFormula(
      rawText,
      sources,
      sheetIndex,
      evalCache ?? new Map<string, FormulaScalar>(),
    );
    return formatFormulaValue(val);
  }

  if (cell.value !== undefined && cell.value !== null && cell.value !== "") {
    return String(cell.value);
  }

  return rawText;
}

export interface AutofitOptions {
  minWidth?: number;
  maxWidth?: number;
  padding?: number;
  sheets?: XSpreadsheetData;
  sheetIndex?: number;
}

function getCellFontStyle(
  data: AutofitDataLike,
  ri: number,
  ci: number,
  cell: XSpreadsheetCell,
  fontCache?: Map<number, string>,
): string {
  const styleIdx = cell.style;
  if (styleIdx !== undefined && fontCache) {
    const cached = fontCache.get(styleIdx);
    if (cached !== undefined) {
      return cached;
    }
  }

  const style = (
    typeof data.getCellStyleOrDefault === "function"
      ? data.getCellStyleOrDefault(ri, ci)
      : data.styles && styleIdx !== undefined
        ? data.styles[styleIdx]
        : null
  ) as { font?: { name?: string; size?: number; bold?: boolean; italic?: boolean } } | null;

  const fontObj = style?.font || {};
  const fontFamily = formatCanvasFontFamily(fontObj.name);
  const fontSizePt = fontObj.size || 10;
  const fontSizePx = getFontSizePx(fontSizePt);
  const isBold = Boolean(fontObj.bold);
  const isItalic = Boolean(fontObj.italic);
  const fontStr = `${isItalic ? "italic " : ""}${isBold ? "bold " : ""}${fontSizePx}px ${fontFamily}`;

  if (styleIdx !== undefined && fontCache) {
    fontCache.set(styleIdx, fontStr);
  }
  return fontStr;
}

/**
 * Calculates the auto-fit width for a specific column index in the sheet.
 */
export function calculateAutofitColumnWidth(
  data: AutofitDataLike,
  colIndex: number,
  options: AutofitOptions = {},
): number {
  const minWidth = options.minWidth ?? (data?.cols?.minWidth || 60);
  const maxWidth = options.maxWidth ?? 800;
  const padding = options.padding ?? 20;

  if (!data) return minWidth;

  let maxTextWidth = 0;
  let hasContent = false;
  let hasImage = false;
  const mergeIndex = buildHorizontalMergeIndex(data);
  const evalCache = new Map<string, FormulaScalar>();
  const fontCache = new Map<number, string>();
  const measureLine = createTextMeasurer();
  const formulaContext = getFormulaSources(data, options);

  const colTitle = XLSX.utils.encode_col(colIndex);
  const headerFont = '500 12px "Source Sans Pro", Arial, sans-serif';
  const headerTextWidth = measureLine(colTitle, headerFont) + 30;

  const rowsObj = data.rows?._ || data.rows;
  if (rowsObj && typeof rowsObj === "object") {
    for (const [riStr, row] of Object.entries(
      rowsObj as Record<string, { cells?: Record<string, XSpreadsheetCell> }>,
    )) {
      const ri = parseInt(riStr, 10);
      if (isNaN(ri)) continue;

      const cell =
        typeof data.rows?.getCell === "function"
          ? data.rows.getCell(ri, colIndex)
          : row?.cells?.[colIndex];
      if (!cell) continue;

      if (cell.image?.assetId) {
        hasImage = true;
        hasContent = true;
      }

      if (cell.text === undefined || cell.text === null || cell.text === "") {
        continue;
      }

      if (isCellMergedAcrossColumns(data, ri, colIndex, cell, mergeIndex)) {
        continue;
      }

      const displayText = getCellDisplayText(
        data,
        ri,
        colIndex,
        options,
        evalCache,
        formulaContext,
      );
      if (!displayText) continue;

      hasContent = true;
      const fontStyle = getCellFontStyle(data, ri, colIndex, cell, fontCache);
      const lines = displayText.split("\n");
      for (const line of lines) {
        const lineWidth = measureLine(line, fontStyle);
        if (lineWidth > maxTextWidth) {
          maxTextWidth = lineWidth;
        }
      }
    }
  }

  if (!hasContent) {
    return Math.max(minWidth, Math.ceil(headerTextWidth));
  }

  if (hasImage && maxTextWidth < 60) {
    maxTextWidth = 60;
  }

  let extraIconSpace = 0;
  if (data.autoFilter && typeof data.autoFilter.active === "function" && data.autoFilter.active()) {
    try {
      const hrange = data.autoFilter.hrange?.();
      if (hrange && colIndex >= hrange.sci && colIndex <= hrange.eci) {
        extraIconSpace = 24;
      }
    } catch {
      // Ignore filter check error
    }
  }

  const calculatedWidth = Math.ceil(maxTextWidth + padding + extraIconSpace);
  return Math.min(maxWidth, Math.max(minWidth, Math.ceil(headerTextWidth), calculatedWidth));
}

/**
 * Calculates auto-fit widths for all columns in a single row-major pass
 * with shared formula evaluation memo and pre-indexed merges.
 */
export function calculateAutofitAllColumns(
  data: AutofitDataLike,
  options: AutofitOptions = {},
): Map<number, number> {
  const result = new Map<number, number>();
  if (!data) return result;

  const minWidth = options.minWidth ?? (data.cols?.minWidth || 60);
  const maxWidth = options.maxWidth ?? 800;
  const padding = options.padding ?? 20;
  const totalCols = data.cols?.len || 26;

  const maxTextByCol = new Map<number, number>();
  const hasContentCols = new Set<number>();
  const hasImageCols = new Set<number>();
  const mergeIndex = buildHorizontalMergeIndex(data);
  const evalCache = new Map<string, FormulaScalar>();
  const fontCache = new Map<number, string>();
  const measureLine = createTextMeasurer();
  const { sources, sheetIndex } = getFormulaSources(data, options);

  const rowsObj = data.rows?._ || data.rows;
  if (rowsObj && typeof rowsObj === "object") {
    for (const [riStr, row] of Object.entries(
      rowsObj as Record<string, { cells?: Record<string, XSpreadsheetCell> }>,
    )) {
      const ri = parseInt(riStr, 10);
      if (isNaN(ri) || !row?.cells || typeof row.cells !== "object") continue;

      for (const [ciStr, rawCell] of Object.entries(row.cells)) {
        const ci = parseInt(ciStr, 10);
        if (isNaN(ci) || ci >= totalCols) continue;
        const cell = rawCell;
        if (!cell) continue;

        if (cell.image?.assetId) {
          hasImageCols.add(ci);
          hasContentCols.add(ci);
        }

        if (cell.text === undefined || cell.text === null || cell.text === "") {
          continue;
        }

        if (isCellMergedAcrossColumns(data, ri, ci, cell, mergeIndex)) {
          continue;
        }

        const rawText = String(cell.text);
        const displayText = rawText.startsWith("=")
          ? formatFormulaValue(evaluateWorkbookFormula(rawText, sources, sheetIndex, evalCache))
          : cell.value !== undefined && cell.value !== null && cell.value !== ""
            ? String(cell.value)
            : rawText;

        if (!displayText) continue;
        hasContentCols.add(ci);

        const fontStyle = getCellFontStyle(data, ri, ci, cell, fontCache);
        let colMax = maxTextByCol.get(ci) ?? 0;
        const lines = displayText.split("\n");
        for (let i = 0; i < lines.length; i++) {
          const w = measureLine(lines[i], fontStyle);
          if (w > colMax) colMax = w;
        }
        maxTextByCol.set(ci, colMax);
      }
    }
  }

  let filterRange: { sci: number; eci: number } | null = null;
  if (data.autoFilter && typeof data.autoFilter.active === "function" && data.autoFilter.active()) {
    try {
      filterRange = data.autoFilter.hrange?.() ?? null;
    } catch {
      filterRange = null;
    }
  }

  const headerFont = '500 12px "Source Sans Pro", Arial, sans-serif';
  for (let c = 0; c < totalCols; c++) {
    const colTitle = XLSX.utils.encode_col(c);
    const headerTextWidth = Math.ceil(measureLine(colTitle, headerFont) + 30);

    if (!hasContentCols.has(c)) {
      result.set(c, Math.max(minWidth, headerTextWidth));
      continue;
    }

    let maxTextWidth = maxTextByCol.get(c) ?? 0;
    if (hasImageCols.has(c) && maxTextWidth < 60) {
      maxTextWidth = 60;
    }
    const extraIconSpace = filterRange && c >= filterRange.sci && c <= filterRange.eci ? 24 : 0;
    const calculated = Math.ceil(maxTextWidth + padding + extraIconSpace);
    result.set(c, Math.min(maxWidth, Math.max(minWidth, headerTextWidth, calculated)));
  }

  return result;
}
