import * as XLSX from "xlsx";
import type {
  XSpreadsheetCell,
  XSpreadsheetData,
  XSpreadsheetSheet,
  XSpreadsheetStyle,
} from "../types/spreadsheet";
import {
  normalizeTextboxAlign,
  normalizeTextboxVerticalAlign,
  type TextboxVerticalAlign,
  type WorkbookAssets,
} from "../types/workbookAssets";

const V_ALIGN_TO_CSS: Record<TextboxVerticalAlign, string> = {
  top: "flex-start",
  middle: "center",
  bottom: "flex-end",
};
import { collectWorkbookFontNames, ensureFontLoaded, formatCssFontFamily } from "./fontRegistry";
import { escapeXml } from "./ooxmlAssets";
import {
  adaptSheetsToFormulaSources,
  evaluateWorkbookFormula,
  formatFormulaValue,
  type FormulaScalar,
  type FormulaSheetSource,
} from "./formulaEngine";

export interface PrintPaperSize {
  id: string;
  name: string;
  widthMm: number;
  heightMm: number;
  widthPx: number;
  heightPx: number;
}

export const PRINT_PAPER_SIZES: PrintPaperSize[] = [
  {
    id: "letter",
    name: 'Letter (8.5" × 11")',
    widthMm: 215.9,
    heightMm: 279.4,
    widthPx: 816,
    heightPx: 1056,
  },
  {
    id: "a4",
    name: "A4 (210 × 297 mm)",
    widthMm: 210,
    heightMm: 297,
    widthPx: 794,
    heightPx: 1123,
  },
  {
    id: "legal",
    name: 'Legal (8.5" × 14")',
    widthMm: 215.9,
    heightMm: 355.6,
    widthPx: 816,
    heightPx: 1344,
  },
  {
    id: "a3",
    name: "A3 (297 × 420 mm)",
    widthMm: 297,
    heightMm: 420,
    widthPx: 1123,
    heightPx: 1588,
  },
  {
    id: "tabloid",
    name: 'Tabloid (11" × 17")',
    widthMm: 279.4,
    heightMm: 431.8,
    widthPx: 1056,
    heightPx: 1632,
  },
  {
    id: "b4",
    name: "B4 (250 × 353 mm)",
    widthMm: 250,
    heightMm: 353,
    widthPx: 945,
    heightPx: 1334,
  },
  { id: "b5", name: "B5 (176 × 250 mm)", widthMm: 176, heightMm: 250, widthPx: 665, heightPx: 945 },
];

export type PrintOrientation = "portrait" | "landscape";

export interface PrintMarginOption {
  id: string;
  name: string;
  valueMm: number;
  valuePx: number;
}

export const PRINT_MARGIN_OPTIONS: PrintMarginOption[] = [
  { id: "normal", name: 'Normal (0.75" / 1.9 cm)', valueMm: 19.05, valuePx: 72 },
  { id: "narrow", name: 'Narrow (0.25" / 0.6 cm)', valueMm: 6.35, valuePx: 24 },
  { id: "wide", name: 'Wide (1.0" / 2.5 cm)', valueMm: 25.4, valuePx: 96 },
  { id: "custom", name: "Custom", valueMm: 12.7, valuePx: 48 },
];

export type PrintScope = "active-sheet" | "selection" | "workbook";
export type PrintScaleMode = "fit-width" | "normal" | "fit-page";

export interface PrintConfig {
  paperSizeId: string;
  orientation: PrintOrientation;
  marginId: string;
  customMarginInches?: number;
  scope: PrintScope;
  scaleMode: PrintScaleMode;
  showGridlines: boolean;
}

export interface CellRange {
  sri: number;
  sci: number;
  eri: number;
  eci: number;
}

export interface RenderedPrintPage {
  sheetName: string;
  pageIndex: number;
  totalPages: number;
  html: string;
  widthPx: number;
  heightPx: number;
  paddingPx: number;
  fontFamilies?: string[];
}

const DEFAULT_ROW_HEIGHT = 26;
const DEFAULT_COL_WIDTH = 100;

/**
 * Calculates the bounding range of non-empty content (including in-cell images) in a sheet.
 */
export function getSheetContentRange(sheet: XSpreadsheetSheet): CellRange {
  let minR = 0;
  let minC = 0;
  let maxR = 0;
  let maxC = 0;
  let hasCells = false;

  const rows = sheet.rows || {};
  Object.keys(rows).forEach((rKey) => {
    const r = parseInt(rKey, 10);
    if (isNaN(r)) return;
    const row = rows[r];
    if (!row || !row.cells) return;

    Object.keys(row.cells).forEach((cKey) => {
      const c = parseInt(cKey, 10);
      if (isNaN(c)) return;
      const cell = row.cells[c];
      if (
        cell &&
        ((cell.text !== undefined && cell.text !== null && cell.text !== "") ||
          cell.value !== undefined ||
          Boolean(cell.image?.assetId))
      ) {
        if (!hasCells) {
          minR = r;
          maxR = r;
          minC = c;
          maxC = c;
          hasCells = true;
        } else {
          if (r < minR) minR = r;
          if (r > maxR) maxR = r;
          if (c < minC) minC = c;
          if (c > maxC) maxC = c;
        }
      }
    });
  });

  if (sheet.merges && Array.isArray(sheet.merges)) {
    sheet.merges.forEach((mStr) => {
      try {
        const decoded = XLSX.utils.decode_range(mStr);
        if (decoded.e.r > maxR) maxR = decoded.e.r;
        if (decoded.e.c > maxC) maxC = decoded.e.c;
      } catch {
        // ignore invalid merge syntax
      }
    });
  }

  if (!hasCells) {
    return { sri: 0, sci: 0, eri: 9, eci: 4 };
  }

  return { sri: 0, sci: 0, eri: Math.max(0, maxR), eci: Math.max(0, maxC) };
}

/**
 * Evaluates formula string or extracts cell value for printing via the unified formula engine.
 */
export function getEvaluatedCellText(
  cell: XSpreadsheetCell | undefined,
  sheet: XSpreadsheetSheet,
  evalCache: Map<string, FormulaScalar> = new Map(),
  allSheets?: XSpreadsheetData | ReadonlyArray<FormulaSheetSource>,
  sheetIndex = 0,
): string {
  if (!cell) return "";

  const rawText = cell.text !== undefined && cell.text !== null ? String(cell.text).trim() : "";
  if (rawText.startsWith("=")) {
    const val = evaluateWorkbookFormula(
      rawText,
      allSheets ?? [sheet],
      allSheets ? sheetIndex : 0,
      evalCache,
    );
    return formatFormulaValue(val);
  }

  if (cell.value !== undefined && cell.value !== null && cell.value !== "") {
    return String(cell.value);
  }

  return rawText;
}

function formatPrintBorder(spec: [string, string]): string {
  const kind = (spec[0] || "thin").toLowerCase();
  let widthAndStyle = "1px solid";
  if (kind === "medium") widthAndStyle = "2px solid";
  else if (kind === "thick") widthAndStyle = "3px solid";
  else if (kind === "dashed") widthAndStyle = "1px dashed";
  else if (kind === "dotted") widthAndStyle = "1px dotted";
  else if (kind === "double") widthAndStyle = "3px double";
  const color = escapeXml(spec[1] || "#000000");
  return `${widthAndStyle} ${color}`;
}

function buildCellStyleString(style: XSpreadsheetStyle | null, showGridlines: boolean): string {
  const styles: string[] = [
    "box-sizing: border-box",
    "overflow: hidden",
    "white-space: pre-wrap",
    "word-break: break-word",
    "padding: 4px 6px",
    "font-size: 11px",
    "line-height: 1.25",
    showGridlines ? "border: 1px solid #e2e8f0" : "border: 1px solid transparent",
  ];

  if (style?.border) {
    const b = style.border as {
      top?: [string, string];
      bottom?: [string, string];
      left?: [string, string];
      right?: [string, string];
    };
    if (b.top) styles.push(`border-top: ${formatPrintBorder(b.top)}`);
    if (b.bottom) styles.push(`border-bottom: ${formatPrintBorder(b.bottom)}`);
    if (b.left) styles.push(`border-left: ${formatPrintBorder(b.left)}`);
    if (b.right) styles.push(`border-right: ${formatPrintBorder(b.right)}`);
  }

  styles.push(`background-color: ${style?.bgcolor ? escapeXml(style.bgcolor) : "#ffffff"}`);
  styles.push(`color: ${style?.color ? escapeXml(style.color) : "#000000"}`);

  styles.push(`text-align: ${style?.align || "left"}`);
  styles.push(`vertical-align: ${style?.valign || "middle"}`);

  if (style?.font) {
    const f = style.font;
    if (f.name) styles.push(`font-family: ${escapeXml(formatCssFontFamily(f.name))}`);
    if (f.size) styles.push(`font-size: ${f.size}pt`);
    if (f.bold) styles.push("font-weight: 700");
    if (f.italic) styles.push("font-style: italic");
  }

  const decorations: string[] = [];
  if (style?.underline) decorations.push("underline");
  if (style?.strike) decorations.push("line-through");
  if (decorations.length > 0) styles.push(`text-decoration: ${decorations.join(" ")}`);

  return styles.join("; ");
}

function getOverlayOffsetPx(
  rowOffsets: readonly number[],
  colOffsets: readonly number[],
  sri: number,
  sci: number,
  chunkStartRow: number,
  row: number,
  col: number,
  rowOffPx: number,
  colOffPx: number,
  scale: number,
): { x: number; y: number } {
  const colIdx = Math.max(0, Math.min(colOffsets.length - 1, col - sci));
  const rowIdx = Math.max(0, Math.min(rowOffsets.length - 1, row - sri));
  const chunkRowIdx = Math.max(0, Math.min(rowOffsets.length - 1, chunkStartRow - sri));
  const x = colOffPx + colOffsets[colIdx];
  const y = rowOffPx + (rowOffsets[rowIdx] - rowOffsets[chunkRowIdx]);
  return { x: x * scale, y: y * scale };
}

/**
 * Generates an array of RenderedPrintPage objects given workbook data, print configuration,
 * and optional caller-owned `assets` + `assetUrlMap` (zero ObjectURL leaks).
 */
export function generatePrintPages(
  data: XSpreadsheetData,
  activeSheetIndex: number,
  selectedRange: CellRange | null,
  config: PrintConfig,
  assets?: WorkbookAssets,
  assetUrlMap?: ReadonlyMap<string, string>,
): RenderedPrintPage[] {
  const paper = PRINT_PAPER_SIZES.find((p) => p.id === config.paperSizeId) || PRINT_PAPER_SIZES[0];

  let marginPx: number;
  if (config.marginId === "custom") {
    const customInches = Math.max(0, Math.min(3, config.customMarginInches ?? 0.5));
    marginPx = Math.round(customInches * 96);
  } else {
    const marginOpt =
      PRINT_MARGIN_OPTIONS.find((m) => m.id === config.marginId) || PRINT_MARGIN_OPTIONS[0];
    marginPx = marginOpt.valuePx;
  }

  const isLandscape = config.orientation === "landscape";
  const paperWidthPx = isLandscape
    ? Math.max(paper.widthPx, paper.heightPx)
    : Math.min(paper.widthPx, paper.heightPx);
  const paperHeightPx = isLandscape
    ? Math.min(paper.widthPx, paper.heightPx)
    : Math.max(paper.widthPx, paper.heightPx);

  const printableWidthPx = Math.max(100, paperWidthPx - 2 * marginPx);
  const printableHeightPx = Math.max(100, paperHeightPx - 2 * marginPx);

  const evalCache = new Map<string, FormulaScalar>();
  const formulaSources = adaptSheetsToFormulaSources(data);
  const targetSheets: Array<{ sheet: XSpreadsheetSheet; sheetIndex: number; range: CellRange }> =
    [];

  if (config.scope === "selection" && selectedRange) {
    const idx = data[activeSheetIndex] ? activeSheetIndex : 0;
    const currentSheet = data[idx];
    if (currentSheet) {
      targetSheets.push({ sheet: currentSheet, sheetIndex: idx, range: selectedRange });
    }
  } else if (config.scope === "workbook") {
    data.forEach((sh, idx) => {
      targetSheets.push({ sheet: sh, sheetIndex: idx, range: getSheetContentRange(sh) });
    });
  } else {
    const idx = data[activeSheetIndex] ? activeSheetIndex : 0;
    const currentSheet = data[idx];
    if (currentSheet) {
      targetSheets.push({
        sheet: currentSheet,
        sheetIndex: idx,
        range: getSheetContentRange(currentSheet),
      });
    }
  }

  const allPages: RenderedPrintPage[] = [];
  const workbookFontFamilies = collectWorkbookFontNames(data, assets);

  targetSheets.forEach(({ sheet, sheetIndex, range }) => {
    const { sri, sci, eri, eci } = range;
    const styles = (sheet.styles || []) as XSpreadsheetStyle[];

    const colWidths: number[] = [];
    const colOffsets: number[] = [0];
    let totalContentWidthPx = 0;
    for (let c = sci; c <= eci; c++) {
      const w = sheet.cols?.[c]?.width || DEFAULT_COL_WIDTH;
      colWidths.push(w);
      totalContentWidthPx += w;
      colOffsets.push(totalContentWidthPx);
    }

    const rowHeights: number[] = [];
    const rowOffsets: number[] = [0];
    let totalContentHeightPx = 0;
    for (let r = sri; r <= eri; r++) {
      const h = sheet.rows?.[r]?.height || DEFAULT_ROW_HEIGHT;
      rowHeights.push(h);
      totalContentHeightPx += h;
      rowOffsets.push(totalContentHeightPx);
    }

    let scale = 1.0;
    if (config.scaleMode === "fit-width") {
      if (totalContentWidthPx > 0) {
        scale = printableWidthPx / totalContentWidthPx;
      }
    } else if (config.scaleMode === "fit-page") {
      if (totalContentWidthPx > 0 && totalContentHeightPx > 0) {
        scale = Math.min(
          printableWidthPx / totalContentWidthPx,
          printableHeightPx / totalContentHeightPx,
        );
      }
    }

    // Pre-index merges from both sheet.merges and cell.merge
    const absorbedCells = new Set<string>();
    const mergeSpans = new Map<string, [number, number]>();
    const verticalMerges: Array<{ originR: number; originC: number; endR: number; cn: number }> =
      [];

    const registerMerge = (r: number, c: number, rn: number, cn: number) => {
      if (rn <= 0 && cn <= 0) return;
      const key = `${r},${c}`;
      if (mergeSpans.has(key)) return;
      mergeSpans.set(key, [rn, cn]);
      if (rn > 0) {
        verticalMerges.push({ originR: r, originC: c, endR: r + rn, cn });
      }
      for (let mr = r; mr <= r + rn; mr++) {
        for (let mc = c; mc <= c + cn; mc++) {
          if (mr === r && mc === c) continue;
          absorbedCells.add(`${mr},${mc}`);
        }
      }
    };

    if (Array.isArray(sheet.merges)) {
      for (const m of sheet.merges) {
        try {
          const decoded = XLSX.utils.decode_range(m);
          registerMerge(
            decoded.s.r,
            decoded.s.c,
            decoded.e.r - decoded.s.r,
            decoded.e.c - decoded.s.c,
          );
        } catch {
          // ignore
        }
      }
    }

    for (let r = sri; r <= eri; r++) {
      const row = sheet.rows?.[r];
      if (!row?.cells) continue;
      for (let c = sci; c <= eci; c++) {
        const cell = row.cells[c];
        if (cell?.merge && Array.isArray(cell.merge)) {
          registerMerge(r, c, cell.merge[0], cell.merge[1]);
        }
      }
    }

    const hasAbsorbedCells = absorbedCells.size > 0;
    const hasMergeSpans = mergeSpans.size > 0;
    const styleStrCache = new Map<string, string>();

    // Paginator: group rows into pages
    const pageRowChunks: number[][] = [];
    let currentChunk: number[] = [];
    let currentChunkHeight = 0;

    for (let r = sri; r <= eri; r++) {
      const rowHeight = rowHeights[r - sri] * scale;
      if (
        config.scaleMode !== "fit-page" &&
        currentChunkHeight + rowHeight > printableHeightPx &&
        currentChunk.length > 0
      ) {
        pageRowChunks.push(currentChunk);
        currentChunk = [r];
        currentChunkHeight = rowHeight;
      } else {
        currentChunk.push(r);
        currentChunkHeight += rowHeight;
      }
    }

    if (currentChunk.length > 0) {
      pageRowChunks.push(currentChunk);
    }

    const sheetOverlays = assets?.overlaysBySheet?.[sheet.name] ?? [];

    pageRowChunks.forEach((chunkRows, chunkIdx) => {
      const chunkStartRow = chunkRows[0];
      const chunkEndRow = chunkRows[chunkRows.length - 1];
      let tableRowsHtml = "";

      const chunkStartContinuations = new Map<
        number,
        { originR: number; originC: number; remainingRn: number; cn: number }
      >();
      if (verticalMerges.length > 0) {
        for (let i = 0; i < verticalMerges.length; i++) {
          const vm = verticalMerges[i];
          if (
            vm.originR < chunkStartRow &&
            vm.endR >= chunkStartRow &&
            vm.originC >= sci &&
            vm.originC <= eci
          ) {
            chunkStartContinuations.set(vm.originC, {
              originR: vm.originR,
              originC: vm.originC,
              remainingRn: vm.endR - chunkStartRow,
              cn: vm.cn,
            });
          }
        }
      }

      chunkRows.forEach((r) => {
        const rowHeight = rowHeights[r - sri] * scale;
        const isChunkStartRow = r === chunkStartRow && chunkStartContinuations.size > 0;
        let cellsHtml = "";

        for (let c = sci; c <= eci; c++) {
          const cont = isChunkStartRow ? chunkStartContinuations.get(c) : undefined;
          let coordKey = "";
          if (!cont && (hasAbsorbedCells || hasMergeSpans)) {
            coordKey = `${r},${c}`;
            if (hasAbsorbedCells && absorbedCells.has(coordKey)) continue;
          }

          const cell = cont
            ? sheet.rows?.[cont.originR]?.cells?.[cont.originC]
            : sheet.rows?.[r]?.cells?.[c];
          const styleIndex = cell && cell.style !== undefined ? cell.style : -1;
          const styleCacheKey = String(styleIndex);
          let cellStyleStr = styleStrCache.get(styleCacheKey);
          if (cellStyleStr === undefined) {
            const style = styleIndex >= 0 ? styles[styleIndex] : null;
            cellStyleStr = buildCellStyleString(style, config.showGridlines);
            styleStrCache.set(styleCacheKey, cellStyleStr);
          }

          let spanAttrs = "";
          if (cont) {
            const effectiveRn = Math.min(cont.remainingRn, chunkEndRow - r);
            spanAttrs = ` rowspan="${effectiveRn + 1}" colspan="${cont.cn + 1}"`;
          } else if (hasMergeSpans && mergeSpans.has(coordKey)) {
            const [rn, cn] = mergeSpans.get(coordKey)!;
            const effectiveRn = Math.min(rn, chunkEndRow - r);
            spanAttrs = ` rowspan="${effectiveRn + 1}" colspan="${cn + 1}"`;
          }

          let innerHtml = "";
          if (cell?.image?.assetId && assetUrlMap?.has(cell.image.assetId)) {
            const src = assetUrlMap.get(cell.image.assetId)!;
            const fit = cell.image.fit === "cover" ? "cover" : "contain";
            const alt = escapeXml(cell.image.altText || "Cell image");
            innerHtml = `<img src="${escapeXml(src)}" alt="${alt}" style="display:block;width:100%;height:100%;max-height:${Math.max(16, rowHeight - 4)}px;object-fit:${fit};" />`;
          } else {
            const text = getEvaluatedCellText(cell, sheet, evalCache, formulaSources, sheetIndex);
            innerHtml = escapeXml(text);
          }

          cellsHtml += `<td style="${cellStyleStr}"${spanAttrs}>${innerHtml}</td>`;
        }

        tableRowsHtml += `<tr style="height: ${rowHeight}px;">${cellsHtml}</tr>`;
      });

      // Floating images & textboxes anchored in this page chunk
      let overlaysHtml = "";
      for (const ov of sheetOverlays) {
        if (ov.from.row < chunkStartRow || ov.from.row > chunkEndRow) continue;
        const pos = getOverlayOffsetPx(
          rowOffsets,
          colOffsets,
          sri,
          sci,
          chunkStartRow,
          ov.from.row,
          ov.from.col,
          ov.from.rowOffPx,
          ov.from.colOffPx,
          scale,
        );
        const w = ov.widthPx * scale;
        const h = ov.heightPx * scale;
        if (ov.kind === "image") {
          const url = assetUrlMap?.get(ov.assetId);
          if (!url) continue;
          overlaysHtml += `<img src="${escapeXml(url)}" alt="${escapeXml(ov.altText)}" style="position:absolute;left:${pos.x}px;top:${pos.y}px;width:${w}px;height:${h}px;object-fit:contain;z-index:${ov.zIndex};" />`;
        } else {
          const s = ov.style;
          const hAlign = normalizeTextboxAlign(s.textAlign);
          const vJustify = V_ALIGN_TO_CSS[normalizeTextboxVerticalAlign(s.verticalAlign)];
          const tbFontCss = s.fontFamily
            ? `font-family:${escapeXml(formatCssFontFamily(s.fontFamily))};`
            : "";
          overlaysHtml += `<div style="position:absolute;left:${pos.x}px;top:${pos.y}px;width:${w}px;height:${h}px;display:flex;flex-direction:column;justify-content:${vJustify};background:${escapeXml(s.bgColor)};border:${s.borderWidth}px solid ${escapeXml(s.borderColor)};color:${escapeXml(s.textColor)};${tbFontCss}font-size:${s.fontSizePx * scale}px;font-weight:${s.fontWeight};text-align:${hAlign};line-height:1.4;border-radius:${s.borderRadiusPx * scale}px;padding:${6 * scale}px;overflow:hidden;box-sizing:border-box;z-index:${ov.zIndex};"><div style="width:100%;white-space:pre-wrap;word-break:break-word;">${escapeXml(ov.text)}</div></div>`;
        }
      }

      let colgroupHtml = "";
      colWidths.forEach((w) => {
        colgroupHtml += `<col style="width: ${w * scale}px;" />`;
      });

      const tableWidth = totalContentWidthPx * scale;
      const pageHtml = `
        <div class="print-page-content" style="width: 100%; height: 100%; display: flex; flex-direction: column; color-scheme: light; background: #ffffff; color: #000000;">
          <div style="font-size: 10px; color: #64748b; font-weight: 600; margin-bottom: 6px; display: flex; justify-content: space-between; align-items: center;">
            <span>${escapeXml(sheet.name)}</span>
            <span>Page ${chunkIdx + 1} of ${pageRowChunks.length}</span>
          </div>
          <div style="flex: 1; min-height: 0; overflow: hidden; position: relative;">
            <table style="border-collapse: collapse; table-layout: fixed; width: ${tableWidth}px; color-scheme: light; background: #ffffff; color: #000000; font-family: system-ui, -apple-system, sans-serif;">
              <colgroup>${colgroupHtml}</colgroup>
              <tbody>${tableRowsHtml}</tbody>
            </table>
            ${overlaysHtml}
          </div>
        </div>
      `;

      allPages.push({
        sheetName: sheet.name,
        pageIndex: allPages.length + 1,
        totalPages: 0,
        html: pageHtml,
        widthPx: paperWidthPx,
        heightPx: paperHeightPx,
        paddingPx: marginPx,
        ...(workbookFontFamilies.length > 0 ? { fontFamilies: workbookFontFamilies } : {}),
      });
    });
  });

  const total = allPages.length;
  allPages.forEach((p) => {
    p.totalPages = total;
  });

  return allPages;
}

function collectSameOriginFontFaceRules(): string {
  if (typeof document === "undefined" || !document.styleSheets) return "";
  const rules: string[] = [];
  for (const sheet of Array.from(document.styleSheets)) {
    try {
      if (sheet.href) {
        const sheetUrl = new URL(sheet.href, document.baseURI);
        if (sheetUrl.origin !== window.location.origin) continue;
      }
      const cssRules = sheet.cssRules;
      if (!cssRules) continue;
      for (const rule of Array.from(cssRules)) {
        if (rule.cssText.startsWith("@font-face")) {
          rules.push(rule.cssText);
        }
      }
    } catch {
      // Skip cross-origin stylesheets that throw SecurityError
    }
  }
  return rules.join("\n");
}

/**
 * Triggers native browser printing using a temporary invisible iframe with @page styling.
 * Preloads custom workbook fonts, forwards same-origin `@font-face` rules with `<base href>`,
 * awaits `img.decode()` and `doc.fonts.ready` (2s timeout), and cleans up on `afterprint`.
 */
export async function triggerIframePrint(
  pages: RenderedPrintPage[],
  config: PrintConfig,
): Promise<void> {
  const uniqueFonts = new Set<string>();
  for (const p of pages) {
    if (Array.isArray(p.fontFamilies)) {
      for (const f of p.fontFamilies) uniqueFonts.add(f);
    }
  }
  if (uniqueFonts.size > 0) {
    await Promise.all(Array.from(uniqueFonts).map((f) => ensureFontLoaded(f)));
  }

  const paper = PRINT_PAPER_SIZES.find((p) => p.id === config.paperSizeId) || PRINT_PAPER_SIZES[0];
  const isLandscape = config.orientation === "landscape";

  const widthMm = isLandscape
    ? Math.max(paper.widthMm, paper.heightMm)
    : Math.min(paper.widthMm, paper.heightMm);
  const heightMm = isLandscape
    ? Math.min(paper.widthMm, paper.heightMm)
    : Math.max(paper.widthMm, paper.heightMm);

  const iframe = document.createElement("iframe");
  iframe.style.position = "fixed";
  iframe.style.top = "-9999px";
  iframe.style.left = "-9999px";
  iframe.style.width = "0px";
  iframe.style.height = "0px";
  iframe.style.border = "none";

  document.body.appendChild(iframe);

  const win = iframe.contentWindow;
  const doc = win?.document;
  if (!win || !doc) return;

  const baseHref =
    typeof document !== "undefined" && document.baseURI ? escapeXml(document.baseURI) : "";
  const fontFaceCss = collectSameOriginFontFaceRules();

  const pagesHtml = pages
    .map(
      (p) => `
    <div class="print-page" style="width: ${widthMm}mm; height: ${heightMm}mm; padding: ${p.paddingPx}px; box-sizing: border-box; page-break-after: always; page-break-inside: avoid; overflow: hidden; color-scheme: light; background: #ffffff; color: #000000;">
      ${p.html}
    </div>
  `,
    )
    .join("");

  doc.open();
  doc.write(`
    <!DOCTYPE html>
    <html>
      <head>
        <meta charset="utf-8" />
        <meta name="color-scheme" content="light" />
        ${baseHref ? `<base href="${baseHref}" />` : ""}
        <title>Print Document</title>
        <style>
          ${fontFaceCss}
          @page {
            size: ${widthMm}mm ${heightMm}mm;
            margin: 0;
          }
          * {
            box-sizing: border-box;
            -webkit-print-color-adjust: exact !important;
            print-color-adjust: exact !important;
          }
          html, body {
            margin: 0;
            padding: 0;
            color-scheme: light;
            background: #ffffff;
            color: #000000;
            font-family: system-ui, -apple-system, BlinkMacSystemFont, "Segoe UI", Roboto, sans-serif;
          }
          .print-page {
            box-sizing: border-box;
            page-break-after: always;
            page-break-inside: avoid;
            color-scheme: light;
            background: #ffffff;
            color: #000000;
          }
          .print-page:last-child {
            page-break-after: auto;
          }
        </style>
      </head>
      <body>
        ${pagesHtml}
      </body>
    </html>
  `);
  doc.close();

  let cleaned = false;
  const cleanup = () => {
    if (cleaned) return;
    cleaned = true;
    if (iframe.parentNode) {
      document.body.removeChild(iframe);
    }
  };

  win.addEventListener("afterprint", cleanup, { once: true });
  const fallbackTimer = window.setTimeout(cleanup, 60_000);

  const images = Array.from(doc.images);
  const imgPromise = Promise.allSettled(
    images.map((img) =>
      typeof img.decode === "function" ? img.decode().catch(() => undefined) : Promise.resolve(),
    ),
  );
  const fontsReadyPromise =
    doc.fonts && doc.fonts.ready
      ? Promise.race([
          doc.fonts.ready.catch(() => undefined),
          new Promise<void>((resolve) => window.setTimeout(resolve, 2000)),
        ])
      : Promise.resolve();

  await Promise.all([imgPromise, fontsReadyPromise]);
  try {
    win.focus();
    win.print();
  } catch {
    window.clearTimeout(fallbackTimer);
    cleanup();
  }
}
