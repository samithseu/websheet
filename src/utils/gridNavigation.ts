import * as XLSX from "xlsx";
import type { XSpreadsheetCell } from "../types/spreadsheet";
import type { CellRange } from "./printRenderer";

export type NavDirection = "up" | "down" | "left" | "right";
export type PageDirection = "pageUp" | "pageDown" | "pageLeft" | "pageRight";
export type SelectionHeaderKind = "cell" | "row" | "col";

export interface GridSheetLike {
  rows: {
    len: number;
    height?: number;
    isHide?: (ri: number) => boolean;
    getHeight?: (ri: number) => number;
    getCell?: (ri: number, ci: number) => XSpreadsheetCell | null | undefined;
    _?: Record<string, { cells?: Record<string, XSpreadsheetCell> }>;
  };
  cols: {
    len: number;
    width?: number;
    isHide?: (ci: number) => boolean;
    getWidth?: (ci: number) => number;
  };
  exceptRowSet?: ReadonlySet<number>;
}

export interface ParsedNameBoxTarget {
  range: CellRange;
  anchor: { ri: number; ci: number };
  headerKind: SelectionHeaderKind;
}

function isRowVisible(sheet: GridSheetLike, ri: number): boolean {
  if (ri < 0 || ri >= sheet.rows.len) return false;
  if (sheet.rows.isHide?.(ri)) return false;
  if (sheet.exceptRowSet?.has(ri)) return false;
  return true;
}

function isColVisible(sheet: GridSheetLike, ci: number): boolean {
  if (ci < 0 || ci >= sheet.cols.len) return false;
  if (sheet.cols.isHide?.(ci)) return false;
  return true;
}

function readCell(
  sheet: GridSheetLike,
  ri: number,
  ci: number,
): XSpreadsheetCell | null | undefined {
  if (sheet.rows.getCell) return sheet.rows.getCell(ri, ci);
  return sheet.rows._?.[ri]?.cells?.[ci];
}

export function isCellPopulated(sheet: GridSheetLike, ri: number, ci: number): boolean {
  const cell = readCell(sheet, ri, ci);
  if (!cell) return false;
  if (cell.image?.assetId) return true;
  if (typeof cell.text === "string" && cell.text.length > 0) return true;
  if (cell.value !== undefined && cell.value !== null && String(cell.value).length > 0) return true;
  return false;
}

function stepVisible(
  sheet: GridSheetLike,
  ri: number,
  ci: number,
  dir: NavDirection,
): { ri: number; ci: number } | null {
  if (dir === "up") {
    for (let r = ri - 1; r >= 0; r--) {
      if (isRowVisible(sheet, r)) return { ri: r, ci };
    }
    return null;
  }
  if (dir === "down") {
    for (let r = ri + 1; r < sheet.rows.len; r++) {
      if (isRowVisible(sheet, r)) return { ri: r, ci };
    }
    return null;
  }
  if (dir === "left") {
    for (let c = ci - 1; c >= 0; c--) {
      if (isColVisible(sheet, c)) return { ri, ci: c };
    }
    return null;
  }
  for (let c = ci + 1; c < sheet.cols.len; c++) {
    if (isColVisible(sheet, c)) return { ri, ci: c };
  }
  return null;
}

function findFurthestVisible(
  sheet: GridSheetLike,
  ri: number,
  ci: number,
  dir: NavDirection,
): { ri: number; ci: number } {
  if (dir === "up") {
    for (let r = 0; r <= ri; r++) if (isRowVisible(sheet, r)) return { ri: r, ci };
  } else if (dir === "down") {
    for (let r = sheet.rows.len - 1; r >= ri; r--) if (isRowVisible(sheet, r)) return { ri: r, ci };
  } else if (dir === "left") {
    for (let c = 0; c <= ci; c++) if (isColVisible(sheet, c)) return { ri, ci: c };
  } else {
    for (let c = sheet.cols.len - 1; c >= ci; c--) if (isColVisible(sheet, c)) return { ri, ci: c };
  }
  return { ri, ci };
}

export function computeJumpTarget(
  sheet: GridSheetLike,
  fromRi: number,
  fromCi: number,
  dir: NavDirection,
): { ri: number; ci: number } {
  const next = stepVisible(sheet, fromRi, fromCi, dir);
  if (!next) return { ri: fromRi, ci: fromCi };

  const currPop = isCellPopulated(sheet, fromRi, fromCi);
  const nextPop = isCellPopulated(sheet, next.ri, next.ci);

  // Mode 1: Both current and next cell are populated -> stop at last populated cell before gap
  if (currPop && nextPop) {
    let curr = next;
    while (true) {
      const ahead = stepVisible(sheet, curr.ri, curr.ci, dir);
      if (!ahead || !isCellPopulated(sheet, ahead.ri, ahead.ci)) return curr;
      curr = ahead;
    }
  }

  // Mode 2: Jump over blanks to the nearest populated visible cell (sparse fast-path when rows._ exists)
  const rawRows = sheet.rows._;
  if (rawRows) {
    if (dir === "down" || dir === "up") {
      let best = -1;
      for (const rKey of Object.keys(rawRows)) {
        const r = Number(rKey);
        if (!Number.isInteger(r) || !isRowVisible(sheet, r)) continue;
        if (dir === "down" && r <= fromRi) continue;
        if (dir === "up" && r >= fromRi) continue;
        if (!isCellPopulated(sheet, r, fromCi)) continue;
        if (best === -1 || (dir === "down" ? r < best : r > best)) {
          best = r;
        }
      }
      if (best >= 0) return { ri: best, ci: fromCi };
      return findFurthestVisible(sheet, fromRi, fromCi, dir);
    }

    const rowCells = rawRows[fromRi]?.cells;
    if (rowCells) {
      let best = -1;
      for (const cKey of Object.keys(rowCells)) {
        const c = Number(cKey);
        if (!Number.isInteger(c) || !isColVisible(sheet, c)) continue;
        if (dir === "right" && c <= fromCi) continue;
        if (dir === "left" && c >= fromCi) continue;
        if (!isCellPopulated(sheet, fromRi, c)) continue;
        if (best === -1 || (dir === "right" ? c < best : c > best)) {
          best = c;
        }
      }
      if (best >= 0) return { ri: fromRi, ci: best };
    }
    return findFurthestVisible(sheet, fromRi, fromCi, dir);
  }

  let curr = next;
  while (true) {
    if (isCellPopulated(sheet, curr.ri, curr.ci)) return curr;
    const ahead = stepVisible(sheet, curr.ri, curr.ci, dir);
    if (!ahead) return curr;
    curr = ahead;
  }
}

export function computeLastUsedCell(sheet: GridSheetLike): { ri: number; ci: number } {
  const rawRows = sheet.rows._;
  if (!rawRows) return { ri: 0, ci: 0 };
  let maxR = 0;
  let maxC = 0;
  for (const rKey of Object.keys(rawRows)) {
    const r = Number(rKey);
    if (!Number.isInteger(r) || r < 0) continue;
    const cells = rawRows[rKey]?.cells;
    if (!cells) continue;
    for (const cKey of Object.keys(cells)) {
      const c = Number(cKey);
      if (!Number.isInteger(c) || c < 0) continue;
      if (!isCellPopulated(sheet, r, c)) continue;
      if (r > maxR) maxR = r;
      if (c > maxC) maxC = c;
    }
  }
  return {
    ri: Math.min(maxR, Math.max(0, sheet.rows.len - 1)),
    ci: Math.min(maxC, Math.max(0, sheet.cols.len - 1)),
  };
}

export function computeCurrentDataRegion(
  sheet: GridSheetLike,
  ri: number,
  ci: number,
): CellRange | null {
  const rawRows = sheet.rows._;
  if (!rawRows) return null;

  const populated: Array<[number, number]> = [];
  let touchesStart = false;

  for (const rKey of Object.keys(rawRows)) {
    const r = Number(rKey);
    if (!Number.isInteger(r) || r < 0) continue;
    const cells = rawRows[rKey]?.cells;
    if (!cells) continue;
    for (const cKey of Object.keys(cells)) {
      const c = Number(cKey);
      if (!Number.isInteger(c) || c < 0) continue;
      if (!isCellPopulated(sheet, r, c)) continue;
      populated.push([r, c]);
      if (Math.abs(r - ri) <= 1 && Math.abs(c - ci) <= 1) {
        touchesStart = true;
      }
    }
  }

  if (!touchesStart) return null;

  let sri = ri;
  let eri = ri;
  let sci = ci;
  let eci = ci;

  for (let pass = 0; pass <= populated.length; pass++) {
    let expanded = false;
    for (let i = 0; i < populated.length; i++) {
      const [r, c] = populated[i];
      if (r >= sri - 1 && r <= eri + 1 && c >= sci - 1 && c <= eci + 1) {
        if (r < sri) {
          sri = r;
          expanded = true;
        }
        if (r > eri) {
          eri = r;
          expanded = true;
        }
        if (c < sci) {
          sci = c;
          expanded = true;
        }
        if (c > eci) {
          eci = c;
          expanded = true;
        }
      }
    }
    if (!expanded) break;
  }

  return { sri, sci, eri, eci };
}

export function computeNextCellInSelection(
  range: CellRange,
  activeRi: number,
  activeCi: number,
  key: "Enter" | "Tab",
  shiftKey: boolean,
): { ri: number; ci: number } {
  const r = Math.max(range.sri, Math.min(range.eri, activeRi));
  const c = Math.max(range.sci, Math.min(range.eci, activeCi));

  if (key === "Tab") {
    if (!shiftKey) {
      if (c + 1 <= range.eci) return { ri: r, ci: c + 1 };
      if (r + 1 <= range.eri) return { ri: r + 1, ci: range.sci };
      return { ri: range.sri, ci: range.sci };
    }
    if (c - 1 >= range.sci) return { ri: r, ci: c - 1 };
    if (r - 1 >= range.sri) return { ri: r - 1, ci: range.eci };
    return { ri: range.eri, ci: range.eci };
  }

  if (!shiftKey) {
    if (r + 1 <= range.eri) return { ri: r + 1, ci: c };
    if (c + 1 <= range.eci) return { ri: range.sri, ci: c + 1 };
    return { ri: range.sri, ci: range.sci };
  }
  if (r - 1 >= range.sri) return { ri: r - 1, ci: c };
  if (c - 1 >= range.sci) return { ri: range.eri, ci: c - 1 };
  return { ri: range.eri, ci: range.eci };
}

export function computePageJump(
  sheet: GridSheetLike,
  fromRi: number,
  fromCi: number,
  viewportPx: number,
  dir: PageDirection,
): { ri: number; ci: number } {
  const budget = Math.max(1, viewportPx);

  if (dir === "pageDown") {
    let acc = 0;
    let last = fromRi;
    for (let r = fromRi + 1; r < sheet.rows.len; r++) {
      if (!isRowVisible(sheet, r)) continue;
      acc += sheet.rows.getHeight?.(r) ?? sheet.rows.height ?? 25;
      last = r;
      if (acc >= budget) break;
    }
    return { ri: last, ci: fromCi };
  }

  if (dir === "pageUp") {
    let acc = 0;
    let last = fromRi;
    for (let r = fromRi - 1; r >= 0; r--) {
      if (!isRowVisible(sheet, r)) continue;
      acc += sheet.rows.getHeight?.(r) ?? sheet.rows.height ?? 25;
      last = r;
      if (acc >= budget) break;
    }
    return { ri: last, ci: fromCi };
  }

  if (dir === "pageRight") {
    let acc = 0;
    let last = fromCi;
    for (let c = fromCi + 1; c < sheet.cols.len; c++) {
      if (!isColVisible(sheet, c)) continue;
      acc += sheet.cols.getWidth?.(c) ?? sheet.cols.width ?? 100;
      last = c;
      if (acc >= budget) break;
    }
    return { ri: fromRi, ci: last };
  }

  let acc = 0;
  let last = fromCi;
  for (let c = fromCi - 1; c >= 0; c--) {
    if (!isColVisible(sheet, c)) continue;
    acc += sheet.cols.getWidth?.(c) ?? sheet.cols.width ?? 100;
    last = c;
    if (acc >= budget) break;
  }
  return { ri: fromRi, ci: last };
}

function clamp(n: number, min: number, max: number): number {
  return Math.max(min, Math.min(max, n));
}

export function parseNameBoxInput(
  raw: string,
  maxRows: number,
  maxCols: number,
): ParsedNameBoxTarget | null {
  const cleaned = raw.trim().replace(/\$/g, "").toUpperCase();
  if (!cleaned || maxRows <= 0 || maxCols <= 0) return null;
  const maxR = maxRows - 1;
  const maxC = maxCols - 1;

  // 1. Cell range: A1:D100
  const cellRangeMatch = /^([A-Z]{1,3})(\d{1,7}):([A-Z]{1,3})(\d{1,7})$/.exec(cleaned);
  if (cellRangeMatch) {
    const c1 = XLSX.utils.decode_col(cellRangeMatch[1]);
    const r1 = Number.parseInt(cellRangeMatch[2], 10) - 1;
    const c2 = XLSX.utils.decode_col(cellRangeMatch[3]);
    const r2 = Number.parseInt(cellRangeMatch[4], 10) - 1;
    if (c1 < 0 || r1 < 0 || c2 < 0 || r2 < 0) return null;
    const sri = clamp(Math.min(r1, r2), 0, maxR);
    const eri = clamp(Math.max(r1, r2), 0, maxR);
    const sci = clamp(Math.min(c1, c2), 0, maxC);
    const eci = clamp(Math.max(c1, c2), 0, maxC);
    return {
      range: { sri, sci, eri, eci },
      anchor: { ri: sri, ci: sci },
      headerKind: "cell",
    };
  }

  // 2. Full column range: A:D
  const colRangeMatch = /^([A-Z]{1,3}):([A-Z]{1,3})$/.exec(cleaned);
  if (colRangeMatch) {
    const c1 = XLSX.utils.decode_col(colRangeMatch[1]);
    const c2 = XLSX.utils.decode_col(colRangeMatch[2]);
    if (c1 < 0 || c2 < 0) return null;
    const sci = clamp(Math.min(c1, c2), 0, maxC);
    const eci = clamp(Math.max(c1, c2), 0, maxC);
    return {
      range: { sri: 0, sci, eri: maxR, eci },
      anchor: { ri: 0, ci: sci },
      headerKind: "col",
    };
  }

  // 3. Full row range: 1:500
  const rowRangeMatch = /^(\d{1,7}):(\d{1,7})$/.exec(cleaned);
  if (rowRangeMatch) {
    const r1 = Number.parseInt(rowRangeMatch[1], 10) - 1;
    const r2 = Number.parseInt(rowRangeMatch[2], 10) - 1;
    if (r1 < 0 || r2 < 0) return null;
    const sri = clamp(Math.min(r1, r2), 0, maxR);
    const eri = clamp(Math.max(r1, r2), 0, maxR);
    return {
      range: { sri, sci: 0, eri, eci: maxC },
      anchor: { ri: sri, ci: 0 },
      headerKind: "row",
    };
  }

  // 4. Single cell: B12
  const singleMatch = /^([A-Z]{1,3})(\d{1,7})$/.exec(cleaned);
  if (singleMatch) {
    const c = XLSX.utils.decode_col(singleMatch[1]);
    const r = Number.parseInt(singleMatch[2], 10) - 1;
    if (c < 0 || r < 0) return null;
    const ri = clamp(r, 0, maxR);
    const ci = clamp(c, 0, maxC);
    return {
      range: { sri: ri, sci: ci, eri: ri, eci: ci },
      anchor: { ri, ci },
      headerKind: "cell",
    };
  }

  return null;
}

export function formatSelectionRef(range: CellRange, headerKind: SelectionHeaderKind): string {
  if (headerKind === "row") {
    return `${range.sri + 1}:${range.eri + 1}`;
  }
  if (headerKind === "col") {
    return `${XLSX.utils.encode_col(range.sci)}:${XLSX.utils.encode_col(range.eci)}`;
  }
  const start = XLSX.utils.encode_cell({ r: range.sri, c: range.sci });
  if (range.sri === range.eri && range.sci === range.eci) return start;
  const end = XLSX.utils.encode_cell({ r: range.eri, c: range.eci });
  return `${start}:${end}`;
}
