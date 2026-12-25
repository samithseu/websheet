import * as XLSX from "xlsx";
import type { XSpreadsheetCell, XSpreadsheetRow } from "../types/spreadsheet";

export interface CellRangeLike {
  sri: number;
  sci: number;
  eri: number;
  eci: number;
}

export type AutofillWhat = "all" | "text" | "format";

export interface AutofillCellEdit {
  row: number;
  col: number;
  text?: string;
  style?: number;
  clearMeta?: boolean;
}

export interface AutofillResult {
  edits: AutofillCellEdit[];
  expandedRange: CellRangeLike;
}

export interface FlashFillResult {
  edits: AutofillCellEdit[];
  patternLabel?: string;
  reason?: string;
}

type Direction = "down" | "up" | "right" | "left";

type RowMapLike = Record<string, XSpreadsheetRow | number | undefined>;

function normalizeRange(r: CellRangeLike): CellRangeLike {
  return {
    sri: Math.min(r.sri, r.eri),
    sci: Math.min(r.sci, r.eci),
    eri: Math.max(r.sri, r.eri),
    eci: Math.max(r.sci, r.eci),
  };
}

function getRowCell(rows: RowMapLike, r: number, c: number): XSpreadsheetCell | undefined {
  const row = rows[r];
  if (!row || typeof row !== "object" || !row.cells) return undefined;
  return row.cells[c];
}

function getCellText(rows: RowMapLike, r: number, c: number): string {
  const cell = getRowCell(rows, r, c);
  if (!cell || cell.text === undefined || cell.text === null) return "";
  return String(cell.text);
}

function getCellStyle(rows: RowMapLike, r: number, c: number): number | undefined {
  const cell = getRowCell(rows, r, c);
  return typeof cell?.style === "number" ? cell.style : undefined;
}

function mod(n: number, m: number): number {
  return ((n % m) + m) % m;
}

function cleanFloat(n: number): number {
  if (!Number.isFinite(n)) return 0;
  return Math.abs(n) < 1e-12 ? 0 : Number(n.toPrecision(12));
}

// ============================================================================
// Token-Aware Formula Reference Shifter
// ============================================================================

const SHEET_PREFIX_RE = /^(?:'(?:[^']|'')*'|[A-Za-z_][A-Za-z0-9_.]*)!/;
const CELL_REF_RE = /^(\$?)([A-Za-z]{1,3})(\$?)(\d{1,7})(?![A-Za-z0-9_.$])/;
const COL_RANGE_RE = /^(\$?)([A-Za-z]{1,3}):(\$?)([A-Za-z]{1,3})(?![A-Za-z0-9_.$])/;
const ROW_RANGE_RE = /^(\$?)(\d{1,7}):(\$?)(\d{1,7})(?![A-Za-z0-9_.$])/;

function shiftColIndex(colStr: string, locked: boolean, dCol: number): string | null {
  if (locked || dCol === 0) return colStr;
  const decoded = XLSX.utils.decode_col(colStr.toUpperCase());
  const next = decoded + dCol;
  if (next < 0 || next > 16383) return null;
  return XLSX.utils.encode_col(next);
}

function shiftRowIndex(rowStr: string, locked: boolean, dRow: number): string | null {
  if (locked || dRow === 0) return rowStr;
  const next = Number.parseInt(rowStr, 10) - 1 + dRow;
  if (next < 0 || next > 1048575) return null;
  return String(next + 1);
}

/**
 * Shifts relative cell/range references inside an Excel formula by `(dRow, dCol)`.
 * Respects `$` absolute locks, quoted sheet names (with escaped `''`), whole-row/col
 * ranges (`A:A`, `1:5`), string literals, and excludes function names (`LOG10`, `ATAN2`, `RANK.EQ`).
 * Returns `#REF!` for any shifted reference that becomes negative or out of bounds.
 */
export function shiftFormulaReferences(formula: string, dRow: number, dCol: number): string {
  if (!formula || !formula.startsWith("=") || (dRow === 0 && dCol === 0)) {
    return formula;
  }

  let out = "";
  let i = 0;
  const len = formula.length;

  while (i < len) {
    const ch = formula[i];

    // String literal — copy verbatim (handling doubled quotes "")
    if (ch === '"') {
      out += ch;
      i++;
      while (i < len) {
        const sc = formula[i];
        out += sc;
        i++;
        if (sc === '"') {
          if (i < len && formula[i] === '"') {
            out += formula[i];
            i++;
          } else {
            break;
          }
        }
      }
      continue;
    }

    // Optional sheet qualifier prefix (e.g. Sheet2! or 'Bob''s Sheet'!)
    let sheetPrefix = "";
    const slice = formula.slice(i);
    const sheetMatch = SHEET_PREFIX_RE.exec(slice);
    if (sheetMatch) {
      // Avoid matching a prefix inside a larger identifier
      const prev = i > 0 ? formula[i - 1] : "";
      if (!prev || !/[A-Za-z0-9_.$]/.test(prev)) {
        sheetPrefix = sheetMatch[0];
      }
    }

    const refOffset = i + sheetPrefix.length;
    const prevCh = i > 0 ? formula[i - 1] : "";
    const validStart = !prevCh || !/[A-Za-z0-9_.$]/.test(prevCh);

    if (validStart) {
      const refSlice = formula.slice(refOffset);

      // Whole-column range: A:C or $A:$C
      const colRangeMatch = COL_RANGE_RE.exec(refSlice);
      if (colRangeMatch) {
        const [full, c1Lock, c1, c2Lock, c2] = colRangeMatch;
        const nc1 = shiftColIndex(c1, c1Lock === "$", dCol);
        const nc2 = shiftColIndex(c2, c2Lock === "$", dCol);
        if (nc1 === null || nc2 === null) {
          out += `${sheetPrefix}#REF!`;
        } else {
          out += `${sheetPrefix}${c1Lock}${nc1}:${c2Lock}${nc2}`;
        }
        i = refOffset + full.length;
        continue;
      }

      // Whole-row range: 1:5 or $1:$5
      const rowRangeMatch = ROW_RANGE_RE.exec(refSlice);
      if (rowRangeMatch) {
        const [full, r1Lock, r1, r2Lock, r2] = rowRangeMatch;
        const nr1 = shiftRowIndex(r1, r1Lock === "$", dRow);
        const nr2 = shiftRowIndex(r2, r2Lock === "$", dRow);
        if (nr1 === null || nr2 === null) {
          out += `${sheetPrefix}#REF!`;
        } else {
          out += `${sheetPrefix}${r1Lock}${nr1}:${r2Lock}${nr2}`;
        }
        i = refOffset + full.length;
        continue;
      }

      // Cell reference: A1, $A$1, $A1, A$1
      const cellMatch = CELL_REF_RE.exec(refSlice);
      if (cellMatch) {
        const [full, cLock, colStr, rLock, rowStr] = cellMatch;
        const nextCh = formula[refOffset + full.length] ?? "";
        // Exclude function names ending in digits (LOG10, ATAN2, etc.) and structured refs
        if (nextCh !== "(" && nextCh !== "!") {
          // Ensure column part is within Excel's valid range (<= XFD = 16383)
          const colIdx = XLSX.utils.decode_col(colStr.toUpperCase());
          const rowNum = Number.parseInt(rowStr, 10);
          if (colIdx >= 0 && colIdx <= 16383 && rowNum >= 1 && rowNum <= 1048576) {
            const nextCol = shiftColIndex(colStr, cLock === "$", dCol);
            const nextRow = shiftRowIndex(rowStr, rLock === "$", dRow);
            if (nextCol === null || nextRow === null) {
              out += `${sheetPrefix}#REF!`;
            } else {
              out += `${sheetPrefix}${cLock}${nextCol}${rLock}${nextRow}`;
            }
            i = refOffset + full.length;
            continue;
          }
        }
      }
    }

    if (sheetPrefix) {
      out += sheetPrefix;
      i += sheetPrefix.length;
      continue;
    }

    out += ch;
    i++;
  }

  return out;
}

// ============================================================================
// Built-in Cyclic Lists (English & Khmer)
// ============================================================================

const CYCLIC_LISTS: ReadonlyArray<readonly string[]> = [
  ["monday", "tuesday", "wednesday", "thursday", "friday", "saturday", "sunday"],
  ["mon", "tue", "wed", "thu", "fri", "sat", "sun"],
  [
    "january",
    "february",
    "march",
    "april",
    "may",
    "june",
    "july",
    "august",
    "september",
    "october",
    "november",
    "december",
  ],
  ["jan", "feb", "mar", "apr", "may", "jun", "jul", "aug", "sep", "oct", "nov", "dec"],
  ["ច័ន្ទ", "អង្គារ", "ពុធ", "ព្រហស្បតិ៍", "សុក្រ", "សៅរ៍", "អាទិត្យ"],
  ["មករា", "កុម្ភៈ", "មីនា", "មេសា", "ឧសភា", "មិថុនា", "កក្កដា", "សីហា", "កញ្ញា", "តុលា", "វិច្ឆិកា", "ធ្នូ"],
];

const KHMER_DIGITS = "០១២៣៤៥៦៧៨៩";
const ASCII_DIGITS = "0123456789";

function khmerToNumber(str: string): number | null {
  if (!/^[០-៩]+$/.test(str)) return null;
  let ascii = "";
  for (const ch of str) {
    const idx = KHMER_DIGITS.indexOf(ch);
    if (idx < 0) return null;
    ascii += ASCII_DIGITS[idx];
  }
  const n = Number.parseInt(ascii, 10);
  return Number.isFinite(n) ? n : null;
}

function numberToKhmer(n: number, padWidth = 0): string {
  const s = String(Math.max(0, Math.round(n))).padStart(padWidth, "0");
  let out = "";
  for (const ch of s) {
    const idx = ASCII_DIGITS.indexOf(ch);
    out += idx >= 0 ? KHMER_DIGITS[idx] : ch;
  }
  return out;
}

function matchCase(sample: string, target: string): string {
  if (sample === sample.toUpperCase() && sample !== sample.toLowerCase()) {
    return target.toUpperCase();
  }
  if (sample === sample.toLowerCase()) {
    return target.toLowerCase();
  }
  if (sample[0] === sample[0].toUpperCase() && sample.slice(1) === sample.slice(1).toLowerCase()) {
    return target[0].toUpperCase() + target.slice(1).toLowerCase();
  }
  return target;
}

function ordinalSuffix(n: number): string {
  const abs = Math.abs(Math.trunc(n));
  const lastTwo = abs % 100;
  if (lastTwo >= 11 && lastTwo <= 13) return "th";
  switch (abs % 10) {
    case 1:
      return "st";
    case 2:
      return "nd";
    case 3:
      return "rd";
    default:
      return "th";
  }
}

function parseStrictNumber(s: string): number | null {
  const trimmed = s.trim();
  if (!trimmed) return null;
  if (!/^[+-]?(?:\d+\.?\d*|\.\d+)$/.test(trimmed)) return null;
  const n = Number(trimmed);
  return Number.isFinite(n) ? n : null;
}

function parseIsoDate(s: string): { year: number; month: number; day: number } | null {
  const m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(s.trim());
  if (!m) return null;
  const year = Number.parseInt(m[1], 10);
  const month = Number.parseInt(m[2], 10);
  const day = Number.parseInt(m[3], 10);
  const d = new Date(Date.UTC(year, month - 1, day));
  if (d.getUTCFullYear() !== year || d.getUTCMonth() !== month - 1 || d.getUTCDate() !== day) {
    return null;
  }
  return { year, month, day };
}

function formatUtcDate(d: Date): string {
  const y = d.getUTCFullYear();
  const m = String(d.getUTCMonth() + 1).padStart(2, "0");
  const day = String(d.getUTCDate()).padStart(2, "0");
  return `${y}-${m}-${day}`;
}

function addMonthsUtc(base: { year: number; month: number; day: number }, months: number): string {
  const totalMonths = base.year * 12 + (base.month - 1) + months;
  const targetYear = Math.floor(totalMonths / 12);
  const targetMonth = mod(totalMonths, 12);
  const maxDay = new Date(Date.UTC(targetYear, targetMonth + 1, 0)).getUTCDate();
  const targetDay = Math.min(base.day, maxDay);
  return formatUtcDate(new Date(Date.UTC(targetYear, targetMonth, targetDay)));
}

/**
 * Computes a linear series generator for a 1D list of source values.
 * `offset` is relative to the first element (0 = first item, srcLen = next item forward, -1 = previous item backward).
 */
function buildSeriesGenerator(
  values: string[],
  forceIncrementSingleNumber: boolean,
): (offset: number) => string {
  const n = values.length;
  if (n === 0) return () => "";

  // Single-item rules
  if (n === 1) {
    const v = values[0];

    // Formula
    if (v.startsWith("=")) return () => v;

    // Plain number: copy by default, +1 when Ctrl/Alt held
    const num = parseStrictNumber(v);
    if (num !== null) {
      return forceIncrementSingleNumber ? (offset) => String(cleanFloat(num + offset)) : () => v;
    }

    // Khmer numeral
    const khNum = khmerToNumber(v.trim());
    if (khNum !== null) {
      const pad = v.trim().length > 1 && v.trim().startsWith("០") ? v.trim().length : 0;
      return (offset) => numberToKhmer(khNum + offset, pad);
    }

    // ISO Date: +1 day
    const date = parseIsoDate(v);
    if (date) {
      const baseMs = Date.UTC(date.year, date.month - 1, date.day);
      return (offset) => formatUtcDate(new Date(baseMs + offset * 86400000));
    }

    // Quarter with optional year: "Q1 2026" or "Q1"
    const qYearMatch = /^(q)([1-4])(\s+)(\d{4})$/i.exec(v.trim());
    if (qYearMatch) {
      const prefix = qYearMatch[1];
      const q = Number.parseInt(qYearMatch[2], 10) - 1;
      const sep = qYearMatch[3];
      const yr = Number.parseInt(qYearMatch[4], 10);
      return (offset) => {
        const total = yr * 4 + q + offset;
        const nq = mod(total, 4) + 1;
        const nyr = Math.floor(total / 4);
        return `${prefix}${nq}${sep}${nyr}`;
      };
    }
    const qMatch = /^(q)([1-4])$/i.exec(v.trim());
    if (qMatch) {
      const prefix = qMatch[1];
      const q = Number.parseInt(qMatch[2], 10) - 1;
      return (offset) => `${prefix}${mod(q + offset, 4) + 1}`;
    }

    // Built-in cyclic lists
    const lower = v.trim().toLowerCase();
    for (const list of CYCLIC_LISTS) {
      const idx = list.indexOf(lower);
      if (idx >= 0) {
        return (offset) => matchCase(v.trim(), list[mod(idx + offset, list.length)]);
      }
    }

    // Ordinal: "1st", "2nd"
    const ordMatch = /^(\d+)(st|nd|rd|th)$/i.exec(v.trim());
    if (ordMatch) {
      const start = Number.parseInt(ordMatch[1], 10);
      const isUpper = ordMatch[2] === ordMatch[2].toUpperCase();
      return (offset) => {
        const next = Math.max(0, start + offset);
        const suf = ordinalSuffix(next);
        return `${next}${isUpper ? suf.toUpperCase() : suf}`;
      };
    }

    // Trailing number / zero-padded label: "Item 1", "Row-001"
    const labelMatch = /^(.*?)(\d+)$/.exec(v);
    if (labelMatch) {
      const prefix = labelMatch[1];
      const numStr = labelMatch[2];
      const start = Number.parseInt(numStr, 10);
      const padWidth = numStr.length > 1 && numStr.startsWith("0") ? numStr.length : 0;
      return (offset) => {
        const next = start + offset;
        const formatted = next >= 0 ? String(next).padStart(padWidth, "0") : String(next);
        return `${prefix}${formatted}`;
      };
    }

    return () => v;
  }

  // Multi-item numeric linear series
  const nums = values.map(parseStrictNumber);
  if (nums.every((x): x is number => x !== null)) {
    const numArr = nums as number[];
    // Check constant step or least-squares linear trend
    const step = cleanFloat(numArr[1] - numArr[0]);
    let isLinear = true;
    for (let i = 2; i < n; i++) {
      if (Math.abs(numArr[i] - numArr[i - 1] - step) > 1e-9) {
        isLinear = false;
        break;
      }
    }
    if (isLinear) {
      return (offset) => String(cleanFloat(numArr[0] + step * offset));
    }
    // Least-squares fallback for noisy multi-point numeric series
    let sumX = 0;
    let sumY = 0;
    let sumXX = 0;
    let sumXY = 0;
    for (let i = 0; i < n; i++) {
      sumX += i;
      sumY += numArr[i];
      sumXX += i * i;
      sumXY += i * numArr[i];
    }
    const denom = n * sumXX - sumX * sumX;
    if (Math.abs(denom) > 1e-12) {
      const slope = (n * sumXY - sumX * sumY) / denom;
      const intercept = (sumY - slope * sumX) / n;
      return (offset) => String(cleanFloat(intercept + slope * offset));
    }
  }

  // Multi-item Khmer numeral series
  const khNums = values.map((v) => khmerToNumber(v.trim()));
  if (khNums.every((x): x is number => x !== null)) {
    const arr = khNums as number[];
    const step = arr[1] - arr[0];
    if (arr.every((val, i) => i === 0 || val - arr[i - 1] === step)) {
      const pad =
        values[0].trim().length > 1 && values[0].trim().startsWith("០")
          ? values[0].trim().length
          : 0;
      return (offset) => numberToKhmer(arr[0] + step * offset, pad);
    }
  }

  // Multi-item ISO Date series (daily/weekly/monthly/yearly)
  const dates = values.map(parseIsoDate);
  if (dates.every((d): d is { year: number; month: number; day: number } => d !== null)) {
    const dArr = dates as Array<{ year: number; month: number; day: number }>;
    // Check constant day step
    const msArr = dArr.map((d) => Date.UTC(d.year, d.month - 1, d.day));
    const dayStep = Math.round((msArr[1] - msArr[0]) / 86400000);
    if (msArr.every((ms, i) => i === 0 || Math.round((ms - msArr[i - 1]) / 86400000) === dayStep)) {
      return (offset) => formatUtcDate(new Date(msArr[0] + offset * dayStep * 86400000));
    }
    // Check constant month step
    const monthStep = (dArr[1].year - dArr[0].year) * 12 + (dArr[1].month - dArr[0].month);
    if (
      monthStep !== 0 &&
      dArr.every(
        (d, i) =>
          i === 0 || (d.year - dArr[i - 1].year) * 12 + (d.month - dArr[i - 1].month) === monthStep,
      )
    ) {
      return (offset) => addMonthsUtc(dArr[0], monthStep * offset);
    }
  }

  // Multi-item cyclic list series
  for (const list of CYCLIC_LISTS) {
    const idxs = values.map((v) => list.indexOf(v.trim().toLowerCase()));
    if (idxs.every((idx) => idx >= 0)) {
      const step = mod(idxs[1] - idxs[0], list.length);
      if (idxs.every((idx, i) => i === 0 || mod(idx - idxs[i - 1], list.length) === step)) {
        return (offset) =>
          matchCase(values[0].trim(), list[mod(idxs[0] + step * offset, list.length)]);
      }
    }
  }

  // Multi-item ordinal series
  const ordMatches = values.map((v) => /^(\d+)(st|nd|rd|th)$/i.exec(v.trim()));
  if (ordMatches.every((m) => m !== null)) {
    const starts = ordMatches.map((m) => Number.parseInt(m![1], 10));
    const step = starts[1] - starts[0];
    if (starts.every((val, i) => i === 0 || val - starts[i - 1] === step)) {
      const isUpper = ordMatches[0]![2] === ordMatches[0]![2].toUpperCase();
      return (offset) => {
        const next = Math.max(0, starts[0] + step * offset);
        const suf = ordinalSuffix(next);
        return `${next}${isUpper ? suf.toUpperCase() : suf}`;
      };
    }
  }

  // Multi-item prefix+number series: "Item 1, Item 3" -> "Item 5"
  const labelMatches = values.map((v) => /^(.*?)(\d+)$/.exec(v));
  if (labelMatches.every((m) => m !== null && m[1] === labelMatches[0]![1])) {
    const prefix = labelMatches[0]![1];
    const starts = labelMatches.map((m) => Number.parseInt(m![2], 10));
    const step = starts[1] - starts[0];
    if (starts.every((val, i) => i === 0 || val - starts[i - 1] === step)) {
      const numStr = labelMatches[0]![2];
      const padWidth = numStr.length > 1 && numStr.startsWith("0") ? numStr.length : 0;
      return (offset) => {
        const next = starts[0] + step * offset;
        const formatted = next >= 0 ? String(next).padStart(padWidth, "0") : String(next);
        return `${prefix}${formatted}`;
      };
    }
  }

  // Cyclic repeat fallback
  return (offset) => values[mod(offset, n)];
}

function inferDirection(src: CellRangeLike, dst: CellRangeLike): Direction | null {
  if (dst.eri > src.eri) return "down";
  if (dst.sri < src.sri) return "up";
  if (dst.eci > src.eci) return "right";
  if (dst.sci < src.sci) return "left";
  return null;
}

/**
 * Computes Auto-Fill cell edits from `srcRange` into `dstRange`.
 * Normalizes ranges, clamps strictly to destination and sheet bounds, and preserves styles.
 */
export function computeAutofillCells(
  rows: RowMapLike,
  rawSrc: CellRangeLike,
  rawDst: CellRangeLike,
  what: AutofillWhat,
  options?: {
    forceIncrementSingleNumber?: boolean;
    maxRowLen?: number;
    maxColLen?: number;
  },
): AutofillResult {
  const src = normalizeRange(rawSrc);
  const dstRaw = normalizeRange(rawDst);
  const maxRow = (options?.maxRowLen ?? 100000) - 1;
  const maxCol = (options?.maxColLen ?? 16384) - 1;

  const dst: CellRangeLike = {
    sri: Math.max(0, dstRaw.sri),
    sci: Math.max(0, dstRaw.sci),
    eri: Math.min(maxRow, dstRaw.eri),
    eci: Math.min(maxCol, dstRaw.eci),
  };

  const dir = inferDirection(src, dst);
  if (!dir) {
    return { edits: [], expandedRange: src };
  }

  const srcHeight = src.eri - src.sri + 1;
  const srcWidth = src.eci - src.sci + 1;
  const forceInc = Boolean(options?.forceIncrementSingleNumber);
  const edits: AutofillCellEdit[] = [];

  if (dir === "down" || dir === "up") {
    const colGenerators: Array<(offset: number) => string> = [];
    for (let c = src.sci; c <= src.eci; c++) {
      const vals: string[] = [];
      for (let r = src.sri; r <= src.eri; r++) {
        vals.push(getCellText(rows, r, c));
      }
      colGenerators.push(buildSeriesGenerator(vals, forceInc));
    }

    const rStart = dir === "down" ? src.eri + 1 : dst.sri;
    const rEnd = dir === "down" ? dst.eri : src.sri - 1;

    for (let r = rStart; r <= rEnd; r++) {
      const offset = r - src.sri;
      const srcIdx = mod(offset, srcHeight);
      const srcRow = src.sri + srcIdx;
      for (let c = src.sci; c <= src.eci; c++) {
        const edit: AutofillCellEdit = { row: r, col: c };
        if (what === "all" || what === "text") {
          const srcText = getCellText(rows, srcRow, c);
          if (srcText.startsWith("=")) {
            edit.text = shiftFormulaReferences(srcText, r - srcRow, 0);
          } else {
            edit.text = colGenerators[c - src.sci](offset);
          }
          edit.clearMeta = true;
        }
        if (what === "all" || what === "format") {
          const st = getCellStyle(rows, srcRow, c);
          if (st !== undefined) edit.style = st;
        }
        edits.push(edit);
      }
    }

    return {
      edits,
      expandedRange: {
        sri: Math.min(src.sri, dst.sri),
        sci: src.sci,
        eri: Math.max(src.eri, dst.eri),
        eci: src.eci,
      },
    };
  }

  // Horizontal fill (right / left)
  const rowGenerators: Array<(offset: number) => string> = [];
  for (let r = src.sri; r <= src.eri; r++) {
    const vals: string[] = [];
    for (let c = src.sci; c <= src.eci; c++) {
      vals.push(getCellText(rows, r, c));
    }
    rowGenerators.push(buildSeriesGenerator(vals, forceInc));
  }

  const cStart = dir === "right" ? src.eci + 1 : dst.sci;
  const cEnd = dir === "right" ? dst.eci : src.sci - 1;

  for (let c = cStart; c <= cEnd; c++) {
    const offset = c - src.sci;
    const srcIdx = mod(offset, srcWidth);
    const srcCol = src.sci + srcIdx;
    for (let r = src.sri; r <= src.eri; r++) {
      const edit: AutofillCellEdit = { row: r, col: c };
      if (what === "all" || what === "text") {
        const srcText = getCellText(rows, r, srcCol);
        if (srcText.startsWith("=")) {
          edit.text = shiftFormulaReferences(srcText, 0, c - srcCol);
        } else {
          edit.text = rowGenerators[r - src.sri](offset);
        }
        edit.clearMeta = true;
      }
      if (what === "all" || what === "format") {
        const st = getCellStyle(rows, r, srcCol);
        if (st !== undefined) edit.style = st;
      }
      edits.push(edit);
    }
  }

  return {
    edits,
    expandedRange: {
      sri: src.sri,
      sci: Math.min(src.sci, dst.sci),
      eri: src.eri,
      eci: Math.max(src.eci, dst.eci),
    },
  };
}

/**
 * Resolves the target fill-down range when the user double-clicks the fill handle.
 * Checks the adjacent left column first, then right column, stopping at the first blank row.
 */
export function resolveDoubleClickFillRange(
  rows: RowMapLike,
  rawSrc: CellRangeLike,
  maxRowLen: number,
): CellRangeLike | null {
  const src = normalizeRange(rawSrc);
  const startRow = src.eri + 1;
  if (startRow >= maxRowLen) return null;

  const findLastContiguous = (col: number): number => {
    if (col < 0) return src.eri;
    if (
      getCellText(rows, src.eri, col).trim() === "" &&
      getCellText(rows, startRow, col).trim() === ""
    ) {
      return src.eri;
    }
    let last = src.eri;
    for (let r = startRow; r < maxRowLen; r++) {
      if (getCellText(rows, r, col).trim() === "") break;
      last = r;
    }
    return last;
  };

  let targetEndRow = findLastContiguous(src.sci - 1);
  if (targetEndRow <= src.eri) {
    targetEndRow = findLastContiguous(src.eci + 1);
  }
  if (targetEndRow <= src.eri) return null;

  return {
    sri: src.eri + 1,
    sci: src.sci,
    eri: targetEndRow,
    eci: src.eci,
  };
}

// ============================================================================
// Deterministic Flash Fill Synthesizer (Ctrl/⌘ + E)
// ============================================================================

interface FlashExample {
  row: number;
  inputs: string[];
  output: string;
}

interface FlashRule {
  label: string;
  apply: (inputs: string[]) => string;
}

function toTitleCase(s: string): string {
  return s.toLowerCase().replace(/\b\w/g, (ch) => ch.toUpperCase());
}

function buildCandidateRules(examples: FlashExample[]): FlashRule[] {
  const rules: FlashRule[] = [];
  const inputCount = examples[0]?.inputs.length ?? 0;
  if (inputCount === 0) return rules;

  const firstEx = examples[0];

  // Single-column transforms
  for (let colIdx = 0; colIdx < inputCount; colIdx++) {
    const inp = firstEx.inputs[colIdx];
    const out = firstEx.output;

    rules.push({
      label: "Uppercase",
      apply: (ins) => ins[colIdx].toUpperCase(),
    });
    rules.push({
      label: "Lowercase",
      apply: (ins) => ins[colIdx].toLowerCase(),
    });
    rules.push({
      label: "Title Case",
      apply: (ins) => toTitleCase(ins[colIdx]),
    });
    rules.push({
      label: "Trim",
      apply: (ins) => ins[colIdx].trim().replace(/\s+/g, " "),
    });
    rules.push({
      label: "Extract digits",
      apply: (ins) => ins[colIdx].replace(/\D+/g, ""),
    });
    rules.push({
      label: "Extract letters",
      apply: (ins) => ins[colIdx].replace(/[^A-Za-z]+/g, ""),
    });
    rules.push({
      label: "Initials",
      apply: (ins) =>
        ins[colIdx]
          .trim()
          .split(/\s+/)
          .filter(Boolean)
          .map((w) => w[0].toUpperCase())
          .join(""),
    });

    // Split by common delimiters
    for (const delim of [" ", ",", "-", "_", "/", "@", "."]) {
      if (!inp.includes(delim)) continue;
      const parts = inp.split(delim);
      for (let p = 0; p < parts.length; p++) {
        if (parts[p].trim() === out.trim() || parts[p] === out) {
          rules.push({
            label: `Extract part ${p + 1} split by "${delim}"`,
            apply: (ins) => (ins[colIdx].split(delim)[p] ?? "").trim(),
          });
        }
        if (p === parts.length - 1) {
          rules.push({
            label: `Extract last part after "${delim}"`,
            apply: (ins) => {
              const arr = ins[colIdx].split(delim);
              return (arr[arr.length - 1] ?? "").trim();
            },
          });
        }
      }
    }

    // Prefix / suffix strip or wrap
    const pos = inp.indexOf(out);
    if (pos >= 0 && out.length > 0 && out.length < inp.length) {
      const prefix = inp.slice(0, pos);
      const suffix = inp.slice(pos + out.length);
      rules.push({
        label: "Strip prefix/suffix",
        apply: (ins) => {
          let s = ins[colIdx];
          if (prefix && s.startsWith(prefix)) s = s.slice(prefix.length);
          if (suffix && s.endsWith(suffix)) s = s.slice(0, s.length - suffix.length);
          return s;
        },
      });
    }
    const inpPos = out.indexOf(inp);
    if (inpPos >= 0 && inp.length > 0 && inp.length < out.length) {
      const pre = out.slice(0, inpPos);
      const suf = out.slice(inpPos + inp.length);
      rules.push({
        label: "Add prefix/suffix",
        apply: (ins) => `${pre}${ins[colIdx]}${suf}`,
      });
    }

    // Fixed LEFT / RIGHT slice
    if (out.length > 0 && out.length < inp.length) {
      if (inp.startsWith(out)) {
        const len = out.length;
        rules.push({ label: `First ${len} chars`, apply: (ins) => ins[colIdx].slice(0, len) });
      }
      if (inp.endsWith(out)) {
        const len = out.length;
        rules.push({ label: `Last ${len} chars`, apply: (ins) => ins[colIdx].slice(-len) });
      }
    }
  }

  // Multi-column combine (e.g. "First Last", "First, Last", "A-B")
  if (inputCount >= 2) {
    for (const sep of [" ", ", ", " - ", "-", "_", "/", ""]) {
      rules.push({
        label: sep ? `Combine columns with "${sep}"` : "Combine columns",
        apply: (ins) => ins.filter((v) => v !== "").join(sep),
      });
      if (inputCount >= 2) {
        rules.push({
          label: `Combine reversed with "${sep}"`,
          apply: (ins) =>
            [...ins]
              .reverse()
              .filter((v) => v !== "")
              .join(sep),
        });
      }
    }
    // Check two-column pair with inferred separator
    for (let a = 0; a < inputCount; a++) {
      for (let b = 0; b < inputCount; b++) {
        if (a === b) continue;
        const ia = firstEx.inputs[a];
        const ib = firstEx.inputs[b];
        if (!ia || !ib) continue;
        if (firstEx.output.startsWith(ia) && firstEx.output.endsWith(ib)) {
          const mid = firstEx.output.slice(ia.length, firstEx.output.length - ib.length);
          if (mid.length <= 6) {
            rules.push({
              label: "Combine columns",
              apply: (ins) => `${ins[a]}${mid}${ins[b]}`,
            });
          }
        }
      }
    }
  }

  return rules;
}

/**
 * Synthesizes a deterministic Flash Fill pattern from 1+ example cells in the active
 * column next to contiguous populated input columns (left preferred, then right).
 */
export function computeFlashFill(
  rows: RowMapLike,
  rawActiveRange: CellRangeLike,
  maxRowLen: number,
): FlashFillResult {
  const active = normalizeRange(rawActiveRange);
  const targetCol = active.sci;

  // Detect contiguous populated input columns adjacent to targetCol (prefer left)
  const inputCols: number[] = [];
  const hasAnyInCol = (col: number): boolean => {
    if (col < 0) return false;
    for (let r = Math.max(0, active.sri - 5); r < Math.min(maxRowLen, active.sri + 50); r++) {
      if (getCellText(rows, r, col).trim() !== "") return true;
    }
    return false;
  };

  if (hasAnyInCol(targetCol - 1)) {
    let c = targetCol - 1;
    while (c >= 0 && hasAnyInCol(c) && inputCols.length < 4) {
      inputCols.unshift(c);
      c--;
    }
  } else if (hasAnyInCol(targetCol + 1)) {
    let c = targetCol + 1;
    while (hasAnyInCol(c) && inputCols.length < 4) {
      inputCols.push(c);
      c++;
    }
  }

  if (inputCols.length === 0) {
    return { edits: [], reason: "Place Flash Fill next to a column with data." };
  }

  // Find contiguous row span starting from active.sri upward & downward
  const hasInputAtRow = (r: number): boolean =>
    inputCols.some((c) => getCellText(rows, r, c).trim() !== "");

  let spanStart = active.sri;
  while (spanStart > 0 && hasInputAtRow(spanStart - 1)) {
    spanStart--;
  }
  let spanEnd = active.sri;
  while (spanEnd + 1 < maxRowLen && hasInputAtRow(spanEnd + 1)) {
    spanEnd++;
  }

  const examples: FlashExample[] = [];
  const blankRows: number[] = [];
  for (let r = spanStart; r <= spanEnd; r++) {
    const out = getCellText(rows, r, targetCol);
    const inputs = inputCols.map((c) => getCellText(rows, r, c));
    if (out.trim() !== "") {
      examples.push({ row: r, inputs, output: out });
    } else if (inputs.some((v) => v.trim() !== "")) {
      blankRows.push(r);
    }
  }

  if (examples.length === 0) {
    return {
      edits: [],
      reason: "Type at least one example in this column before using Flash Fill.",
    };
  }
  if (blankRows.length === 0) {
    return { edits: [], reason: "No blank cells found to fill." };
  }

  const candidates = buildCandidateRules(examples);
  let matched: FlashRule | null = null;
  for (const rule of candidates) {
    if (examples.every((ex) => rule.apply(ex.inputs) === ex.output)) {
      matched = rule;
      break;
    }
  }

  if (!matched) {
    return {
      edits: [],
      reason: "Could not find a consistent pattern. Try adding another example.",
    };
  }

  const edits: AutofillCellEdit[] = blankRows.map((r) => ({
    row: r,
    col: targetCol,
    text: matched!.apply(inputCols.map((c) => getCellText(rows, r, c))),
    clearMeta: true,
  }));

  return { edits, patternLabel: matched.label };
}
