import * as XLSX from "xlsx";
import type { XSpreadsheetCell, XSpreadsheetData } from "../types/spreadsheet";

export interface FindMatch {
  sheetIndex: number;
  sheetName: string;
  rowIndex: number;
  colIndex: number;
  cellRef: string;
  originalText: string;
}

function escapeRegExp(str: string): string {
  return str.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
}

function forEachTextCell(
  sheet: XSpreadsheetData[number],
  cb: (r: number, c: number, cell: XSpreadsheetCell, text: string) => void,
) {
  const rows = sheet.rows || {};
  const rowKeys = Object.keys(rows);
  for (let i = 0; i < rowKeys.length; i++) {
    const r = parseInt(rowKeys[i], 10);
    if (isNaN(r)) continue;
    const row = rows[r];
    if (!row || !row.cells) continue;
    const colKeys = Object.keys(row.cells);
    for (let j = 0; j < colKeys.length; j++) {
      const c = parseInt(colKeys[j], 10);
      if (isNaN(c)) continue;
      const cell = row.cells[c];
      if (!cell || cell.text === undefined || cell.text === null) continue;
      cb(r, c, cell, String(cell.text));
    }
  }
}

/**
 * Searches the entire workbook for cells matching the query.
 * Uses XLSX.utils.encode_cell to ensure cell references beyond column Z are accurate (e.g. AA1).
 */
export function searchWorkbook(
  data: XSpreadsheetData,
  query: string,
  matchCase: boolean,
): FindMatch[] {
  if (!query.trim() || !data) return [];

  const results: FindMatch[] = [];
  const normalizedQuery = matchCase ? query : query.toLowerCase();

  for (let sheetIdx = 0; sheetIdx < data.length; sheetIdx++) {
    const sheet = data[sheetIdx];
    const sheetName = sheet.name || `Sheet${sheetIdx + 1}`;
    forEachTextCell(sheet, (r, c, _cell, cellStr) => {
      const targetStr = matchCase ? cellStr : cellStr.toLowerCase();
      if (targetStr.includes(normalizedQuery)) {
        results.push({
          sheetIndex: sheetIdx,
          sheetName,
          rowIndex: r,
          colIndex: c,
          cellRef: XLSX.utils.encode_cell({ r, c }),
          originalText: cellStr,
        });
      }
    });
  }

  return results;
}

function applyCellReplacement(cell: XSpreadsheetCell, newText: string): XSpreadsheetCell {
  const nextCell: XSpreadsheetCell = {
    ...cell,
    text: newText,
  };
  if (newText.startsWith("=")) {
    nextCell.formula = newText.slice(1);
    delete nextCell.value;
  } else {
    delete nextCell.formula;
    nextCell.value = newText;
  }
  return nextCell;
}

/**
 * Replaces a single cell occurrence using structural sharing (no whole-workbook JSON clone).
 * Preserves `cell.image` and keeps `cell.formula` synced.
 */
export function replaceSingleOccurrence(
  data: XSpreadsheetData,
  match: FindMatch,
  query: string,
  replaceText: string,
  matchCase: boolean,
): XSpreadsheetData {
  const sheet = data[match.sheetIndex];
  const row = sheet?.rows?.[match.rowIndex];
  const cell = row?.cells?.[match.colIndex];
  if (!cell || cell.text === undefined || cell.text === null) return data;

  const cellStr = String(cell.text);
  const regex = new RegExp(escapeRegExp(query), matchCase ? "" : "i");
  const newText = cellStr.replace(regex, replaceText);
  if (newText === cellStr) return data;

  const nextSheets = data.slice();
  nextSheets[match.sheetIndex] = {
    ...sheet,
    rows: {
      ...sheet.rows,
      [match.rowIndex]: {
        ...row,
        cells: {
          ...row.cells,
          [match.colIndex]: applyCellReplacement(cell, newText),
        },
      },
    },
  };
  return nextSheets;
}

/**
 * Replaces all occurrences across all sheets using structural sharing and a hoisted RegExp.
 * Returns the original `data` reference untouched when `count === 0`.
 * Preserves `cell.image` and syncs `cell.formula`.
 */
export function replaceAllOccurrences(
  data: XSpreadsheetData,
  query: string,
  replaceText: string,
  matchCase: boolean,
): { data: XSpreadsheetData; count: number } {
  if (!query.trim() || !data) return { data, count: 0 };

  const pattern = escapeRegExp(query);
  const regex = new RegExp(pattern, matchCase ? "g" : "gi");
  let count = 0;
  let nextSheets: XSpreadsheetData | null = null;

  for (let sheetIdx = 0; sheetIdx < data.length; sheetIdx++) {
    const sheet = data[sheetIdx];
    const rows = sheet.rows || {};
    const rowKeys = Object.keys(rows);
    let nextRows: typeof sheet.rows | null = null;

    for (let i = 0; i < rowKeys.length; i++) {
      const r = parseInt(rowKeys[i], 10);
      if (isNaN(r)) continue;
      const row = rows[r];
      if (!row || !row.cells) continue;
      const colKeys = Object.keys(row.cells);
      let nextCells: typeof row.cells | null = null;

      for (let j = 0; j < colKeys.length; j++) {
        const c = parseInt(colKeys[j], 10);
        if (isNaN(c)) continue;
        const cell = row.cells[c];
        if (!cell || cell.text === undefined || cell.text === null) continue;

        const cellStr = String(cell.text);
        regex.lastIndex = 0;
        let matchesInCell = 0;
        const newText = cellStr.replace(regex, () => {
          matchesInCell++;
          return replaceText;
        });

        if (matchesInCell > 0) {
          count += matchesInCell;
          if (!nextCells) nextCells = { ...row.cells };
          nextCells[c] = applyCellReplacement(cell, newText);
        }
      }

      if (nextCells) {
        if (!nextRows) nextRows = { ...rows };
        nextRows[r] = { ...row, cells: nextCells };
      }
    }

    if (nextRows) {
      if (!nextSheets) nextSheets = data.slice();
      nextSheets[sheetIdx] = { ...sheet, rows: nextRows };
    }
  }

  return { data: nextSheets ?? data, count };
}
