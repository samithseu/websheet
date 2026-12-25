import * as XLSX from "xlsx";
import {
  ensureSheetDimensions,
  type XlsxFallbackReason,
  type XlsxSaveResult,
  type XlsxSourcePackage,
  type XSpreadsheetCell,
  type XSpreadsheetCol,
  type XSpreadsheetData,
  type XSpreadsheetRow,
  type XSpreadsheetSheet,
} from "../types/spreadsheet";

export type {
  XSpreadsheetCell,
  XSpreadsheetCol,
  XSpreadsheetData,
  XSpreadsheetRow,
  XSpreadsheetSheet,
};

import {
  SUPPORTED_FORMULA_NAMES,
  adaptSheetsToFormulaSources,
  evaluateWorkbookFormula,
  formatFormulaValue,
  type FormulaScalar,
} from "./formulaEngine";
import {
  extractAssetsFromXlsxBuffer,
  hasCustomCellFonts,
  injectAssetsIntoXlsxBuffer,
} from "./ooxmlAssets";
import { createEmptyWorkbookAssets, type WorkbookAssets } from "../types/workbookAssets";
import { buildXlsxSourcePackage, patchXlsxPackageSurgically } from "./xlsxSurgicalPatcher";

export { SUPPORTED_FORMULA_NAMES };

const QUOTED_STRING_LITERAL_RE = /"(?:[^"\\]|\\.|"")*"/g;
const FORMULA_FN_CALL_RE = /([A-Za-z0-9_.]+)\s*\(/g;
const OPERAND_AWAITING_CHARS: ReadonlySet<string> = new Set([
  "(",
  ",",
  ":",
  "+",
  "-",
  "*",
  "/",
  "^",
  "&",
  "=",
  "<",
  ">",
]);

/**
 * Checks whether all functions and syntax in a formula string are supported
 * by WebSheet's unified formula engine.
 */
export function isFormulaSupportedByGrid(formula: string): boolean {
  if (!formula || typeof formula !== "string") return true;

  let expr = formula.trim();
  if (expr.startsWith("=")) {
    expr = expr.slice(1).trim();
  }
  if (!expr) return true;

  // Array formula syntax is not supported by the scalar evaluator
  if (expr.startsWith("{") || expr.endsWith("}")) return false;

  // Strip quoted string literals before checking function call tokens
  const sanitized = expr.replace(QUOTED_STRING_LITERAL_RE, '""');

  // Verify every function call belongs to the unified engine's catalog
  FORMULA_FN_CALL_RE.lastIndex = 0;
  let match: RegExpExecArray | null;
  while ((match = FORMULA_FN_CALL_RE.exec(sanitized)) !== null) {
    const fnName = match[1].toUpperCase();
    if (!SUPPORTED_FORMULA_NAMES.has(fnName)) {
      return false;
    }
  }

  return true;
}

/**
 * Auto-closes any unclosed opening parentheses in a formula string.
 * Respects string literals enclosed in double quotes.
 * Example: "=SUM(A1:A5" -> "=SUM(A1:A5)"
 */
export function autoCloseParentheses(text: string): string {
  if (!text || !text.startsWith("=")) return text;
  let openCount = 0;
  let inString = false;
  for (let i = 1; i < text.length; i++) {
    const ch = text[i];
    if (ch === '"' && text[i - 1] !== "\\") {
      inString = !inString;
    } else if (!inString) {
      if (ch === "(") openCount++;
      else if (ch === ")") openCount = Math.max(0, openCount - 1);
    }
  }
  if (openCount > 0) {
    return text + ")".repeat(openCount);
  }
  return text;
}

/**
 * Determines whether a formula currently expects a cell or range reference operand.
 * For example:
 * - "=" -> true
 * - "=SUM(" -> true
 * - "=A1+" -> true
 * - "=SUM(A1," -> true
 * - "=SUM(A1:A5)" -> false
 */
export function isFormulaAwaitingOperand(formula: string): boolean {
  if (!formula || typeof formula !== "string" || !formula.startsWith("=")) return false;
  const trimmed = formula.trimEnd();
  if (trimmed === "=") return true;
  const lastChar = trimmed[trimmed.length - 1];
  return OPERAND_AWAITING_CHARS.has(lastChar);
}

/**
 * Ensures two-way synchronization between `sheet.merges` and `cell.merge`
 * for proper canvas box rendering in x-data-spreadsheet and reliable SheetJS exports.
 */
export function normalizeSpreadsheetData(
  data: XSpreadsheetData,
  assets?: WorkbookAssets,
): XSpreadsheetData {
  if (!data || !Array.isArray(data)) return data;
  const normalized = data.map((sheet) => {
    const merges = new Set<string>(sheet.merges || []);
    const rows = { ...(sheet.rows || {}) };
    const cols = sheet.cols ? { ...sheet.cols } : { len: 26 };
    const clonedRows = new Set<number>();

    const ensureClonedRow = (r: number) => {
      if (!rows[r]) {
        rows[r] = { cells: {} };
        clonedRows.add(r);
      } else if (!clonedRows.has(r)) {
        rows[r] = { ...rows[r], cells: { ...(rows[r].cells || {}) } };
        clonedRows.add(r);
      }
    };

    // 1. Scan rows for cells with cell.merge and ensure they are recorded in merges
    Object.keys(rows).forEach((rKey) => {
      const r = parseInt(rKey, 10);
      if (isNaN(r) || !rows[r]?.cells) return;
      Object.keys(rows[r].cells).forEach((cKey) => {
        const c = parseInt(cKey, 10);
        if (isNaN(c)) return;
        const cell = rows[r].cells[c];
        if (cell?.merge && Array.isArray(cell.merge)) {
          const [rn, cn] = cell.merge;
          if (rn > 0 || cn > 0) {
            merges.add(
              XLSX.utils.encode_range({
                s: { r, c },
                e: { r: r + rn, c: c + cn },
              }),
            );
          }
        }
      });
    });

    // 2. For every merge range in merges, ensure top-left cell has cell.merge set
    // and prune subordinate cells inside the merge range to prevent canvas text overlap
    merges.forEach((mergeRef) => {
      try {
        const range = XLSX.utils.decode_range(mergeRef);
        const {
          s: { r: sri, c: sci },
          e: { r: eri, c: eci },
        } = range;
        const rn = eri - sri;
        const cn = eci - sci;

        if (rn >= 0 && cn >= 0 && (rn > 0 || cn > 0)) {
          ensureClonedRow(sri);
          if (!rows[sri].cells[sci]) {
            rows[sri].cells[sci] = { text: "" };
          }
          rows[sri].cells[sci] = {
            ...rows[sri].cells[sci],
            merge: [rn, cn],
          };

          // Remove subordinate cells within the merge range
          for (let r = sri; r <= eri; r++) {
            if (!rows[r]?.cells) continue;
            for (let c = sci; c <= eci; c++) {
              if (r === sri && c === sci) continue;
              if (rows[r].cells[c]) {
                ensureClonedRow(r);
                delete rows[r].cells[c];
              }
            }
          }
        }
      } catch {
        // Skip invalid ranges
      }
    });

    return {
      ...sheet,
      merges: Array.from(merges),
      rows,
      cols,
    };
  });
  return ensureSheetDimensions(normalized, assets);
}

/**
 * Converts a SheetJS Workbook into x-data-spreadsheet JSON format
 */
export function workbookToXSpreadsheet(
  wb: XLSX.WorkBook,
  options?: { skipNormalize?: boolean },
): XSpreadsheetData {
  const out: XSpreadsheetData = [];

  if (!wb || !wb.SheetNames || wb.SheetNames.length === 0) {
    return [createEmptySheet("Sheet1")];
  }

  wb.SheetNames.forEach((name) => {
    const ws = wb.Sheets[name];
    if (!ws) return;

    const sheet: XSpreadsheetSheet = {
      name: name,
      merges: [],
      rows: {},
      cols: {},
      styles: [],
    };

    // If no ref, sheet is empty
    if (!ws["!ref"]) {
      sheet.rows.len = 100;
      if (sheet.cols) sheet.cols.len = 26;
      out.push(sheet);
      return;
    }

    // Populate cells directly from sparse worksheet keys (protects against bloated !ref)
    let actualMaxR = 0;
    let actualMaxC = 0;
    let hasAnyCell = false;

    const cellKeys = Object.keys(ws);
    for (const key of cellKeys) {
      if (key.charCodeAt(0) === 33) continue; // skip '!' keys like !ref, !cols, !merges
      const cell = ws[key];
      if (cell === undefined || cell === null) continue;

      let r: number;
      let c: number;
      try {
        const decoded = XLSX.utils.decode_cell(key);
        r = decoded.r;
        c = decoded.c;
      } catch {
        continue; // ignore invalid keys
      }
      if (r < 0 || c < 0) continue;

      if (!hasAnyCell) {
        actualMaxR = r;
        actualMaxC = c;
        hasAnyCell = true;
      } else {
        if (r > actualMaxR) actualMaxR = r;
        if (c > actualMaxC) actualMaxC = c;
      }

      let cellText = "";
      let cellFormula: string | undefined;

      // Check for formula
      if (cell.f) {
        if (isFormulaSupportedByGrid(cell.f)) {
          cellText = "=" + cell.f;
        } else {
          // Formula unsupported or complex for x-data-spreadsheet engine
          // Render cached calculated value to prevent canvas rendering crashes
          cellFormula = cell.f;
          if (cell.w !== undefined) {
            cellText = String(cell.w);
          } else if (cell.v !== undefined) {
            cellText = String(cell.v);
          } else {
            cellText = "";
          }
        }
      } else if (cell.w !== undefined) {
        cellText = String(cell.w);
      } else if (cell.v !== undefined) {
        cellText = String(cell.v);
      }

      if (!sheet.rows[r]) {
        sheet.rows[r] = { cells: {} };
      }
      sheet.rows[r].cells[c] = {
        text: cellText,
        value: cell.v !== undefined ? cell.v : cellText,
        ...(cellFormula ? { formula: cellFormula } : {}),
      };
    }

    const effectiveMaxR = hasAnyCell ? actualMaxR : 0;
    const effectiveMaxC = hasAnyCell ? actualMaxC : 0;

    // Handle column widths (prune beyond used range to avoid Excel 16,384 column bloat)
    const maxColIdx = Math.max(effectiveMaxC + 20, 100);
    if (ws["!cols"] && Array.isArray(ws["!cols"])) {
      ws["!cols"].forEach((col, cIdx) => {
        if (!col || cIdx > maxColIdx) return;
        if (!sheet.cols) sheet.cols = {};
        const width = col.wpx || (col.wch ? Math.round(col.wch * 8.5) : undefined);
        if (width) {
          sheet.cols[cIdx] = { width };
        }
      });
    }

    // Handle row heights
    const maxRowIdx = Math.max(effectiveMaxR + 20, 100);
    if (ws["!rows"] && Array.isArray(ws["!rows"])) {
      ws["!rows"].forEach((row, rIdx) => {
        if (!row || rIdx > maxRowIdx) return;
        const height = row.hpx || (row.hpt ? Math.round(row.hpt * 1.33) : undefined);
        if (height) {
          if (!sheet.rows[rIdx]) {
            sheet.rows[rIdx] = { cells: {} };
          }
          sheet.rows[rIdx].height = height;
        }
      });
    }

    // Handle merged cells
    let maxMergeR = effectiveMaxR;
    let maxMergeC = effectiveMaxC;
    if (ws["!merges"] && Array.isArray(ws["!merges"])) {
      ws["!merges"].forEach((m) => {
        const mergeStr = typeof m === "string" ? m : XLSX.utils.encode_range(m);
        if (!sheet.merges) sheet.merges = [];
        sheet.merges.push(mergeStr);
        try {
          const decoded = typeof m === "string" ? XLSX.utils.decode_range(m) : m;
          if (decoded.e.r > maxMergeR) maxMergeR = decoded.e.r;
          if (decoded.e.c > maxMergeC) maxMergeC = decoded.e.c;
        } catch {
          // ignore
        }
      });
    }

    // Set row and column lengths to cover all cells and merges
    sheet.rows.len = Math.max(100, maxMergeR + 20);
    if (sheet.cols) {
      sheet.cols.len = Math.max(26, maxMergeC + 10);
    }

    out.push(sheet);
  });

  const result = out.length > 0 ? out : [createEmptySheet("Sheet1")];
  return options?.skipNormalize ? result : normalizeSpreadsheetData(result);
}

/**
 * Converts x-data-spreadsheet JSON format back into a SheetJS Workbook
 */
export function xSpreadsheetToWorkbook(sdata: XSpreadsheetData): XLSX.WorkBook {
  const wb = XLSX.utils.book_new();
  const normalizedData = normalizeSpreadsheetData(sdata);
  const evalCache = new Map<string, FormulaScalar>();

  if (!normalizedData || !Array.isArray(normalizedData) || normalizedData.length === 0) {
    const ws = XLSX.utils.aoa_to_sheet([[]]);
    XLSX.utils.book_append_sheet(wb, ws, "Sheet1");
    return wb;
  }

  const formulaSources = adaptSheetsToFormulaSources(normalizedData);

  normalizedData.forEach((sheet, sheetIdx) => {
    const ws: XLSX.WorkSheet = {};
    let minR = 0;
    let minC = 0;
    let maxR = 0;
    let maxC = 0;
    let hasCells = false;

    const rowKeys = Object.keys(sheet.rows || {})
      .map((k) => parseInt(k, 10))
      .filter((k) => !isNaN(k));

    rowKeys.forEach((r) => {
      const row = sheet.rows[r];
      if (!row || !row.cells) return;

      const colKeys = Object.keys(row.cells)
        .map((k) => parseInt(k, 10))
        .filter((k) => !isNaN(k));

      colKeys.forEach((c) => {
        const cell = row.cells[c];
        if (!cell || cell.text === undefined || cell.text === null || cell.text === "") {
          return;
        }

        const cellRef = XLSX.utils.encode_cell({ r, c });
        const textStr = String(cell.text).trim();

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

        const hasDirectFormula = textStr.startsWith("=");
        const formulaToExport = hasDirectFormula ? textStr.slice(1) : cell.formula || undefined;

        // Formula export
        if (formulaToExport) {
          const formula = formulaToExport;
          let cachedVal: unknown = cell.value;
          if (
            hasDirectFormula &&
            (cachedVal === undefined || cachedVal === null || cachedVal === "")
          ) {
            const evaluated = evaluateWorkbookFormula(textStr, formulaSources, sheetIdx, evalCache);
            if (typeof evaluated === "object" && evaluated !== null && "error" in evaluated) {
              cachedVal = evaluated.error;
            } else {
              cachedVal = evaluated;
            }
          }
          if (cachedVal !== undefined && cachedVal !== null && cachedVal !== "") {
            if (typeof cachedVal === "boolean") {
              ws[cellRef] = {
                t: "b",
                f: formula,
                v: cachedVal,
              };
            } else if (typeof cachedVal === "number") {
              ws[cellRef] = {
                t: "n",
                f: formula,
                v: cachedVal,
              };
            } else if (typeof cachedVal === "string") {
              ws[cellRef] = {
                t: "s",
                f: formula,
                v: cachedVal,
              };
            } else {
              const str = formatFormulaValue(cachedVal as FormulaScalar);
              const num = Number(str);
              ws[cellRef] =
                str !== "" && !isNaN(num)
                  ? { t: "n", f: formula, v: num }
                  : { t: "s", f: formula, v: str };
            }
          } else {
            ws[cellRef] = {
              t: "n",
              f: formula,
              v: 0,
            };
          }
        } else if (!isNaN(Number(textStr)) && textStr !== "") {
          ws[cellRef] = {
            t: "n",
            v: Number(textStr),
          };
        } else if (textStr.toLowerCase() === "true" || textStr.toLowerCase() === "false") {
          ws[cellRef] = {
            t: "b",
            v: textStr.toLowerCase() === "true",
          };
        } else {
          ws[cellRef] = {
            t: "s",
            v: String(cell.text),
          };
        }
      });
    });

    // Merges
    if (sheet.merges && Array.isArray(sheet.merges) && sheet.merges.length > 0) {
      ws["!merges"] = sheet.merges.map((m) => XLSX.utils.decode_range(m));
    }

    // Column widths
    if (sheet.cols) {
      const colArr: XLSX.ColInfo[] = [];
      const colKeys = Object.keys(sheet.cols)
        .map((k) => parseInt(k, 10))
        .filter((k) => !isNaN(k))
        .sort((a, b) => a - b);

      colKeys.forEach((c) => {
        const colObj = sheet.cols![c];
        if (colObj && colObj.width) {
          colArr[c] = { wpx: colObj.width };
        }
      });

      if (colArr.length > 0) {
        ws["!cols"] = colArr;
      }
    }

    // Set Sheet bounds
    if (hasCells) {
      ws["!ref"] = XLSX.utils.encode_range({
        s: { r: minR, c: minC },
        e: { r: maxR, c: maxC },
      });
    } else {
      ws["!ref"] = "A1:A1";
    }

    const sheetName = sheet.name || `Sheet${sheetIdx + 1}`;
    XLSX.utils.book_append_sheet(wb, ws, sheetName);
  });

  return wb;
}

/**
 * Creates an empty default sheet data structure
 */
export function createEmptySheet(name = "Sheet1"): XSpreadsheetSheet {
  return {
    name,
    freeze: "A1",
    styles: [],
    merges: [],
    rows: {
      len: 100,
    },
    cols: {
      len: 26,
    },
  };
}

/**
 * Reads any spreadsheet file (File / Blob / ArrayBuffer) into a SheetJS Workbook
 */
export async function readSpreadsheetFile(file: File | Blob): Promise<XLSX.WorkBook> {
  const arrayBuffer = await file.arrayBuffer();
  return XLSX.read(arrayBuffer, {
    type: "array",
    cellFormula: true,
    cellStyles: true,
    cellNF: true,
    cellDates: true,
  });
}

function isZipBuffer(buffer: ArrayBuffer): boolean {
  if (buffer.byteLength < 4) return false;
  const view = new Uint8Array(buffer, 0, 4);
  return view[0] === 0x50 && view[1] === 0x4b;
}

/**
 * Reads any spreadsheet file (`.xlsx`, `.xls`, `.csv`, `.ods`, etc.) into
 * normalized `XSpreadsheetData` plus extracted OOXML `WorkbookAssets` (when ZIP-based)
 * and an optional immutable `xlsxSource` package for surgical pass-through saving.
 */
export async function readSpreadsheetPackage(file: File | Blob): Promise<{
  sheets: XSpreadsheetData;
  assets: WorkbookAssets;
  warnings: string[];
  xlsxSource?: XlsxSourcePackage;
}> {
  const arrayBuffer = await file.arrayBuffer();
  const wb = XLSX.read(arrayBuffer, {
    type: "array",
    cellFormula: true,
    cellStyles: true,
    cellNF: true,
    cellDates: true,
  });
  const isZip = isZipBuffer(arrayBuffer);
  const baseSheets = workbookToXSpreadsheet(wb, { skipNormalize: isZip });
  if (!isZip) {
    return { sheets: baseSheets, assets: createEmptyWorkbookAssets(), warnings: [] };
  }
  const { sheets, assets, warnings } = await extractAssetsFromXlsxBuffer(
    arrayBuffer,
    wb,
    baseSheets,
  );
  const normalizedSheets = normalizeSpreadsheetData(sheets, assets);
  const xlsxSource = buildXlsxSourcePackage(arrayBuffer, normalizedSheets, assets);
  return {
    sheets: normalizedSheets,
    assets,
    warnings,
    ...(xlsxSource ? { xlsxSource } : {}),
  };
}

const XLSX_MIME = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet";

/**
 * Exports workbook + embedded media/overlays as a standards-compliant `.xlsx` Blob.
 * Uses surgical pass-through patching when a valid `xlsxSource` is supplied, falling back
 * transparently to SheetJS rebuild on structural edits or validation failure.
 */
export function exportWorkbookToXlsx(
  sheets: XSpreadsheetData,
  assets: WorkbookAssets,
  options?: { xlsxSource?: XlsxSourcePackage; sheetStructureMutated?: boolean },
): XlsxSaveResult {
  let fallbackReason: XlsxFallbackReason | undefined;

  if (options?.xlsxSource) {
    const res = patchXlsxPackageSurgically(options.xlsxSource, sheets, assets, {
      sheetStructureMutated: options.sheetStructureMutated,
    });
    if (res.patched) {
      return {
        blob: new Blob([res.bytes as BlobPart], { type: XLSX_MIME }),
        mode: res.unchanged ? "passthrough-unchanged" : "passthrough",
      };
    }
    fallbackReason = res.reason;
  } else {
    fallbackReason = "no-source-package";
  }

  const normalizedData = normalizeSpreadsheetData(sheets, assets);
  const wb = xSpreadsheetToWorkbook(normalizedData);
  const wbout = XLSX.write(wb, {
    bookType: "xlsx",
    type: "array",
  });
  const baseBytes = new Uint8Array(wbout as ArrayBuffer);
  const hasOverlays = Object.values(assets.overlaysBySheet).some((list) => list.length > 0);
  const hasMedia = Object.keys(assets.media).length > 0;
  const finalBytes =
    hasOverlays || hasMedia || hasCustomCellFonts(normalizedData)
      ? injectAssetsIntoXlsxBuffer(baseBytes, normalizedData, assets)
      : baseBytes;
  return {
    blob: new Blob([finalBytes as BlobPart], { type: XLSX_MIME }),
    mode: "rebuild",
    fallbackReason,
  };
}

/**
 * Backward-compatible wrapper returning only the exported `.xlsx` Blob.
 */
export function workbookToXlsxBlobWithAssets(
  sheets: XSpreadsheetData,
  assets: WorkbookAssets,
  options?: { xlsxSource?: XlsxSourcePackage; sheetStructureMutated?: boolean },
): Blob {
  return exportWorkbookToXlsx(sheets, assets, options).blob;
}

/**
 * Exports workbook as binary XLSX blob
 */
export function workbookToXlsxBlob(wb: XLSX.WorkBook): Blob {
  const wbout = XLSX.write(wb, {
    bookType: "xlsx",
    type: "array",
  });
  return new Blob([wbout], {
    type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
  });
}

/**
 * Exports active sheet or first sheet as CSV blob
 */
export function workbookToCsvBlob(wb: XLSX.WorkBook, sheetName?: string): Blob {
  const targetSheetName = sheetName && wb.Sheets[sheetName] ? sheetName : wb.SheetNames[0];
  const ws = wb.Sheets[targetSheetName];
  if (!ws) {
    return new Blob([""], { type: "text/csv;charset=utf-8;" });
  }
  const csv = XLSX.utils.sheet_to_csv(ws);
  return new Blob([csv], { type: "text/csv;charset=utf-8;" });
}

/**
 * Exports workbook or active sheet as JSON blob
 */
export function workbookToJsonBlob(wb: XLSX.WorkBook, sheetName?: string): Blob {
  if (sheetName && wb.Sheets[sheetName]) {
    const json = XLSX.utils.sheet_to_json(wb.Sheets[sheetName]);
    return new Blob([JSON.stringify(json, null, 2)], { type: "application/json" });
  }

  const allData: Record<string, any[]> = {};
  wb.SheetNames.forEach((name) => {
    allData[name] = XLSX.utils.sheet_to_json(wb.Sheets[name]);
  });
  return new Blob([JSON.stringify(allData, null, 2)], { type: "application/json" });
}

/**
 * Exports active sheet as HTML Table string
 */
export function workbookToHtmlBlob(wb: XLSX.WorkBook, sheetName?: string): Blob {
  const targetSheetName = sheetName && wb.Sheets[sheetName] ? sheetName : wb.SheetNames[0];
  const ws = wb.Sheets[targetSheetName];
  if (!ws) {
    return new Blob(["<table></table>"], { type: "text/html;charset=utf-8;" });
  }
  const html = `<!DOCTYPE html>
<html>
<head>
  <meta charset="utf-8">
  <title>${targetSheetName}</title>
  <style>
    body { font-family: system-ui, -apple-system, BlinkMacSystemFont, "Segoe UI", Roboto, sans-serif; margin: 2rem; background: #f8fafc; color: #0f172a; }
    table { border-collapse: collapse; width: 100%; background: white; box-shadow: 0 1px 3px rgba(0,0,0,0.1); border-radius: 8px; overflow: hidden; }
    td, th { border: 1px solid #e2e8f0; padding: 8px 12px; text-align: left; font-size: 13px; }
    th { background: #f1f5f9; font-weight: 600; }
    tr:nth-child(even) { background: #f8fafc; }
  </style>
</head>
<body>
  <h2>${targetSheetName}</h2>
  ${XLSX.utils.sheet_to_html(ws)}
</body>
</html>`;
  return new Blob([html], { type: "text/html;charset=utf-8;" });
}

/**
 * Triggers a download in the browser without any network request
 */
export function triggerBlobDownload(blob: Blob, filename: string) {
  const url = URL.createObjectURL(blob);
  const a = document.createElement("a");
  a.href = url;
  a.download = filename;
  document.body.appendChild(a);
  a.click();
  document.body.removeChild(a);
  URL.revokeObjectURL(url);
}
