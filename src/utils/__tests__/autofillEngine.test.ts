import { describe, it, expect } from "vite-plus/test";
import {
  computeAutofillCells,
  computeFlashFill,
  resolveDoubleClickFillRange,
  shiftFormulaReferences,
} from "../autofillEngine";
import type { XSpreadsheetRow } from "../../types/spreadsheet";

function rowsFromGrid(grid: string[][]): Record<string, XSpreadsheetRow> {
  const rows: Record<string, XSpreadsheetRow> = {};
  grid.forEach((cols, r) => {
    const cells: Record<number, { text: string; style?: number }> = {};
    cols.forEach((text, c) => {
      if (text !== "") cells[c] = { text };
    });
    rows[r] = { cells };
  });
  return rows;
}

describe("autofillEngine", () => {
  describe("shiftFormulaReferences", () => {
    it("respects absolute ($) locks on rows and columns", () => {
      expect(shiftFormulaReferences("=A1+$B$2+$C3+D$4", 2, 3)).toBe("=D3+$B$2+$C5+G$4");
    });

    it("preserves quoted sheet names with escaped apostrophes and whole-row/col refs", () => {
      expect(shiftFormulaReferences("='Bob''s Sheet'!A1+SUM(B:B)+SUM(1:2)", 1, 2)).toBe(
        "='Bob''s Sheet'!C2+SUM(D:D)+SUM(2:3)",
      );
    });

    it("ignores string literals and function names ending in digits", () => {
      expect(
        shiftFormulaReferences("=LOG10(A1)+ATAN2(B1,C1)+RANK.EQ(AL4,$AL$4:$AL$917)", 1, 0),
      ).toBe("=LOG10(A2)+ATAN2(B2,C2)+RANK.EQ(AL5,$AL$4:$AL$917)");
      expect(shiftFormulaReferences('=IF(A1>0,"A1+B1","C2")', 3, 1)).toBe('=IF(B4>0,"A1+B1","C2")');
    });

    it("returns #REF! when shifting produces negative coordinates", () => {
      expect(shiftFormulaReferences("=A1+B2", -2, 0)).toBe("=#REF!+#REF!");
      expect(shiftFormulaReferences("=A1+B2", 0, -1)).toBe("=#REF!+A2");
    });
  });

  describe("computeAutofillCells", () => {
    it("extends linear numeric series, negative steps, and decimals without float drift", () => {
      const rows = rowsFromGrid([["1"], ["2"]]);
      const res = computeAutofillCells(
        rows,
        { sri: 0, sci: 0, eri: 1, eci: 0 },
        { sri: 2, sci: 0, eri: 4, eci: 0 },
        "all",
      );
      expect(res.edits.map((e) => e.text)).toEqual(["3", "4", "5"]);

      const negRows = rowsFromGrid([["10"], ["7"]]);
      const negRes = computeAutofillCells(
        negRows,
        { sri: 0, sci: 0, eri: 1, eci: 0 },
        { sri: 2, sci: 0, eri: 3, eci: 0 },
        "all",
      );
      expect(negRes.edits.map((e) => e.text)).toEqual(["4", "1"]);

      const decRows = rowsFromGrid([["0.1"], ["0.2"]]);
      const decRes = computeAutofillCells(
        decRows,
        { sri: 0, sci: 0, eri: 1, eci: 0 },
        { sri: 2, sci: 0, eri: 3, eci: 0 },
        "all",
      );
      expect(decRes.edits.map((e) => e.text)).toEqual(["0.3", "0.4"]);
    });

    it("copies a single number by default and increments when Ctrl/Alt is held", () => {
      const rows = rowsFromGrid([["5"]]);
      const copyRes = computeAutofillCells(
        rows,
        { sri: 0, sci: 0, eri: 0, eci: 0 },
        { sri: 1, sci: 0, eri: 3, eci: 0 },
        "all",
        { forceIncrementSingleNumber: false },
      );
      expect(copyRes.edits.map((e) => e.text)).toEqual(["5", "5", "5"]);

      const incRes = computeAutofillCells(
        rows,
        { sri: 0, sci: 0, eri: 0, eci: 0 },
        { sri: 1, sci: 0, eri: 3, eci: 0 },
        "all",
        { forceIncrementSingleNumber: true },
      );
      expect(incRes.edits.map((e) => e.text)).toEqual(["6", "7", "8"]);
    });

    it("handles UTC dates, English & Khmer weekdays/months/numerals, quarters, labels & ordinals", () => {
      const dateRows = rowsFromGrid([["2024-02-28"], ["2024-02-29"]]);
      expect(
        computeAutofillCells(
          dateRows,
          { sri: 0, sci: 0, eri: 1, eci: 0 },
          { sri: 2, sci: 0, eri: 3, eci: 0 },
          "text",
        ).edits.map((e) => e.text),
      ).toEqual(["2024-03-01", "2024-03-02"]);

      const monRows = rowsFromGrid([["Mon"]]);
      expect(
        computeAutofillCells(
          monRows,
          { sri: 0, sci: 0, eri: 0, eci: 0 },
          { sri: 1, sci: 0, eri: 2, eci: 0 },
          "text",
        ).edits.map((e) => e.text),
      ).toEqual(["Tue", "Wed"]);

      const khDayRows = rowsFromGrid([["ច័ន្ទ"]]);
      expect(
        computeAutofillCells(
          khDayRows,
          { sri: 0, sci: 0, eri: 0, eci: 0 },
          { sri: 1, sci: 0, eri: 2, eci: 0 },
          "text",
        ).edits.map((e) => e.text),
      ).toEqual(["អង្គារ", "ពុធ"]);

      const khNumRows = rowsFromGrid([["១"]]);
      expect(
        computeAutofillCells(
          khNumRows,
          { sri: 0, sci: 0, eri: 0, eci: 0 },
          { sri: 1, sci: 0, eri: 2, eci: 0 },
          "text",
        ).edits.map((e) => e.text),
      ).toEqual(["២", "៣"]);

      const qRows = rowsFromGrid([["Q4 2025"]]);
      expect(
        computeAutofillCells(
          qRows,
          { sri: 0, sci: 0, eri: 0, eci: 0 },
          { sri: 1, sci: 0, eri: 2, eci: 0 },
          "text",
        ).edits.map((e) => e.text),
      ).toEqual(["Q1 2026", "Q2 2026"]);

      const labelRows = rowsFromGrid([["Row-001"]]);
      expect(
        computeAutofillCells(
          labelRows,
          { sri: 0, sci: 0, eri: 0, eci: 0 },
          { sri: 1, sci: 0, eri: 2, eci: 0 },
          "text",
        ).edits.map((e) => e.text),
      ).toEqual(["Row-002", "Row-003"]);

      const ordRows = rowsFromGrid([["1st"]]);
      expect(
        computeAutofillCells(
          ordRows,
          { sri: 0, sci: 0, eri: 0, eci: 0 },
          { sri: 1, sci: 0, eri: 3, eci: 0 },
          "text",
        ).edits.map((e) => e.text),
      ).toEqual(["2nd", "3rd", "4th"]);
    });

    it("supports reverse up/left drag, formula shifting, and style copying", () => {
      const rows: Record<string, XSpreadsheetRow> = {
        2: { cells: { 0: { text: "10", style: 3 } } },
        3: { cells: { 0: { text: "20", style: 4 } } },
      };
      const upRes = computeAutofillCells(
        rows,
        { sri: 2, sci: 0, eri: 3, eci: 0 },
        { sri: 0, sci: 0, eri: 1, eci: 0 },
        "all",
      );
      expect(upRes.edits.map((e) => e.text)).toEqual(["-10", "0"]);
      expect(upRes.edits.map((e) => e.style)).toEqual([3, 4]);

      const rightRows = rowsFromGrid([["=A1*2"]]);
      const rightRes = computeAutofillCells(
        rightRows,
        { sri: 0, sci: 0, eri: 0, eci: 0 },
        { sri: 0, sci: 1, eri: 0, eci: 2 },
        "all",
      );
      expect(rightRes.edits.map((e) => e.text)).toEqual(["=B1*2", "=C1*2"]);
    });
  });

  describe("resolveDoubleClickFillRange", () => {
    it("fills down to match the adjacent contiguous left column", () => {
      const rows = rowsFromGrid([
        ["A", "=A1*2"],
        ["B", ""],
        ["C", ""],
        ["D", ""],
        ["", ""],
        ["E", ""],
      ]);
      const target = resolveDoubleClickFillRange(rows, { sri: 0, sci: 1, eri: 0, eci: 1 }, 100);
      expect(target).toEqual({ sri: 1, sci: 1, eri: 3, eci: 1 });
    });
  });

  describe("computeFlashFill", () => {
    it("synthesizes split, combine, case, prefix/suffix, and digit extraction patterns", () => {
      const splitRows = rowsFromGrid([
        ["Alice Smith", "Alice"],
        ["Bob Jones", ""],
        ["Carol Lee", ""],
      ]);
      const splitRes = computeFlashFill(splitRows, { sri: 1, sci: 1, eri: 1, eci: 1 }, 50);
      expect(splitRes.edits.map((e) => e.text)).toEqual(["Bob", "Carol"]);

      const combineRows = rowsFromGrid([
        ["Ada", "Lovelace", "Ada Lovelace"],
        ["Grace", "Hopper", ""],
      ]);
      const combineRes = computeFlashFill(combineRows, { sri: 1, sci: 2, eri: 1, eci: 2 }, 50);
      expect(combineRes.edits.map((e) => e.text)).toEqual(["Grace Hopper"]);

      const caseRows = rowsFromGrid([
        ["phnom penh", "PHNOM PENH"],
        ["siem reap", ""],
      ]);
      const caseRes = computeFlashFill(caseRows, { sri: 1, sci: 1, eri: 1, eci: 1 }, 50);
      expect(caseRes.edits.map((e) => e.text)).toEqual(["SIEM REAP"]);

      const digitRows = rowsFromGrid([
        ["INV-0042", "0042"],
        ["INV-0105", ""],
      ]);
      const digitRes = computeFlashFill(digitRows, { sri: 1, sci: 1, eri: 1, eci: 1 }, 50);
      expect(digitRes.edits.map((e) => e.text)).toEqual(["0105"]);
    });

    it("returns a helpful reason when no consistent pattern exists", () => {
      const rows = rowsFromGrid([
        ["abc", "xyz"],
        ["def", ""],
      ]);
      const res = computeFlashFill(rows, { sri: 1, sci: 1, eri: 1, eci: 1 }, 50);
      expect(res.edits).toHaveLength(0);
      expect(res.reason).toBeTruthy();
    });
  });
});
