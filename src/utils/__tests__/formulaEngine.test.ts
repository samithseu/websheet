import { describe, it, expect, beforeEach } from "vite-plus/test";
import {
  clearFormulaAstCache,
  evaluateSheetCell,
  evaluateWorkbookFormula,
  formatFormulaValue,
  SUPPORTED_FORMULA_NAMES,
} from "../formulaEngine";
import type { XSpreadsheetData } from "../../types/spreadsheet";

function makeWorkbook(): XSpreadsheetData {
  return [
    {
      name: "Sheet1",
      rows: {
        0: {
          cells: {
            0: { text: "10" },
            1: { text: "20" },
            2: { text: "East" },
            3: { text: "Apple" },
          },
        },
        1: {
          cells: {
            0: { text: "30" },
            1: { text: "40" },
            2: { text: "West" },
            3: { text: "Banana" },
          },
        },
        2: {
          cells: {
            0: { text: "50" },
            1: { text: "60" },
            2: { text: "East" },
            3: { text: "Cherry" },
          },
        },
        3: {
          cells: {
            0: { text: "-15" },
            1: { text: "  hello world  " },
            2: { text: "=A1+A1" }, // diamond ref
            3: { text: "=D5" }, // cycle part 1
          },
        },
        4: {
          cells: {
            3: { text: "=D4" }, // cycle part 2
          },
        },
      },
    },
    {
      name: "Q1 Sales",
      rows: {
        0: { cells: { 0: { text: "100" }, 1: { text: "250" } } },
        1: { cells: { 0: { text: "200" }, 1: { text: "350" } } },
      },
    },
  ];
}

describe("formulaEngine", () => {
  beforeEach(() => {
    clearFormulaAstCache();
  });

  it("exposes ~55 supported formulas in SUPPORTED_FORMULA_NAMES", () => {
    expect(SUPPORTED_FORMULA_NAMES.size).toBeGreaterThanOrEqual(50);
    expect(SUPPORTED_FORMULA_NAMES.has("XLOOKUP")).toBe(true);
    expect(SUPPORTED_FORMULA_NAMES.has("SUMIFS")).toBe(true);
    expect(SUPPORTED_FORMULA_NAMES.has("IFERROR")).toBe(true);
    expect(SUPPORTED_FORMULA_NAMES.has("TEXTJOIN")).toBe(true);
  });

  it("evaluates 0-arg and 1-arg functions accurately", () => {
    const wb = makeWorkbook();
    expect(evaluateWorkbookFormula("=PI()", wb, 0)).toBeCloseTo(Math.PI, 8);
    expect(typeof evaluateWorkbookFormula("=TODAY()", wb, 0)).toBe("string");
    expect(typeof evaluateWorkbookFormula("=NOW()", wb, 0)).toBe("string");
    expect(evaluateWorkbookFormula("=TRUE()", wb, 0)).toBe(true);
    expect(evaluateWorkbookFormula("=FALSE()", wb, 0)).toBe(false);
    expect(evaluateWorkbookFormula("=ABS(A4)", wb, 0)).toBe(15);
    expect(evaluateWorkbookFormula("=LEN(D1)", wb, 0)).toBe(5);
    expect(evaluateWorkbookFormula("=NOT(FALSE)", wb, 0)).toBe(true);
    expect(evaluateWorkbookFormula("=TRIM(B4)", wb, 0)).toBe("hello world");
    expect(evaluateWorkbookFormula("=UPPER(D1)", wb, 0)).toBe("APPLE");
    expect(evaluateWorkbookFormula("=LOWER(D1)", wb, 0)).toBe("apple");
  });

  it("evaluates math, statistical, and conditional aggregations", () => {
    const wb = makeWorkbook();
    expect(evaluateWorkbookFormula("=SUM(A1:A3)", wb, 0)).toBe(90);
    expect(evaluateWorkbookFormula("=SUM($A$1:$A$3)", wb, 0)).toBe(90);
    expect(evaluateWorkbookFormula("=AVERAGE(A1:A3)", wb, 0)).toBe(30);
    expect(evaluateWorkbookFormula("=MIN(A1:A4)", wb, 0)).toBe(-15);
    expect(evaluateWorkbookFormula("=MAX(A1:A3)", wb, 0)).toBe(50);
    expect(evaluateWorkbookFormula("=MEDIAN(A1:A3)", wb, 0)).toBe(30);
    expect(evaluateWorkbookFormula("=PRODUCT(A1:A2)", wb, 0)).toBe(300);
    expect(evaluateWorkbookFormula('=SUMIF(C1:C3, "East", A1:A3)', wb, 0)).toBe(60);
    expect(evaluateWorkbookFormula('=SUMIFS(B1:B3, C1:C3, "East", A1:A3, ">20")', wb, 0)).toBe(60);
    expect(evaluateWorkbookFormula('=COUNTIF(C1:C3, "East")', wb, 0)).toBe(2);
    expect(evaluateWorkbookFormula('=COUNTIFS(C1:C3, "East", B1:B3, ">=20")', wb, 0)).toBe(2);
    expect(evaluateWorkbookFormula("=ROUND(3.14159, 2)", wb, 0)).toBe(3.14);
    expect(evaluateWorkbookFormula("=MOD(10, 3)", wb, 0)).toBe(1);
    expect(evaluateWorkbookFormula("=POWER(2, 8)", wb, 0)).toBe(256);
    expect(evaluateWorkbookFormula("=SQRT(81)", wb, 0)).toBe(9);
  });

  it("evaluates nested, logical, lookup, text, and date functions", () => {
    const wb = makeWorkbook();
    expect(evaluateWorkbookFormula("=IF(AND(A1>5, B1>10), SUM(A1:A2), 0)", wb, 0)).toBe(40);
    expect(evaluateWorkbookFormula('=IFS(A1>100, "A", A1>5, "B", TRUE, "C")', wb, 0)).toBe("B");
    expect(evaluateWorkbookFormula("=IFERROR(A1/0, 999)", wb, 0)).toBe(999);
    expect(evaluateWorkbookFormula('=VLOOKUP("West", C1:D3, 2, FALSE)', wb, 0)).toBe("Banana");
    expect(evaluateWorkbookFormula('=XLOOKUP("Cherry", D1:D3, A1:A3, 0)', wb, 0)).toBe(50);
    expect(evaluateWorkbookFormula("=INDEX(A1:B3, 2, 2)", wb, 0)).toBe(40);
    expect(evaluateWorkbookFormula('=MATCH("Banana", D1:D3, 0)', wb, 0)).toBe(2);
    expect(evaluateWorkbookFormula('=CONCAT(D1, "-", A1)', wb, 0)).toBe("Apple-10");
    expect(evaluateWorkbookFormula('=TEXTJOIN(", ", TRUE, D1:D3)', wb, 0)).toBe(
      "Apple, Banana, Cherry",
    );
    expect(evaluateWorkbookFormula("=LEFT(D1, 3)", wb, 0)).toBe("App");
    expect(evaluateWorkbookFormula("=RIGHT(D1, 2)", wb, 0)).toBe("le");
    expect(evaluateWorkbookFormula("=MID(D1, 2, 3)", wb, 0)).toBe("ppl");
    expect(evaluateWorkbookFormula('=DAYS("2026-01-11", "2026-01-01")', wb, 0)).toBe(10);
    expect(evaluateWorkbookFormula("=YEAR(DATE(2026, 12, 23))", wb, 0)).toBe(2026);
    expect(evaluateWorkbookFormula("=MONTH(DATE(2026, 12, 23))", wb, 0)).toBe(12);
    expect(evaluateWorkbookFormula("=DAY(DATE(2026, 12, 23))", wb, 0)).toBe(23);
  });

  it("supports cross-sheet references including quoted sheet names", () => {
    const wb = makeWorkbook();
    expect(evaluateWorkbookFormula("='Q1 Sales'!A1 + 'Q1 Sales'!B2", wb, 0)).toBe(450);
    expect(evaluateWorkbookFormula("=SUM('Q1 Sales'!A1:B2)", wb, 0)).toBe(900);
    expect(evaluateWorkbookFormula("=Sheet1!A1 + A2", wb, 1)).toBe(210);
  });

  it("handles diamond references without false #CIRC! and detects true cycles", () => {
    const wb = makeWorkbook();
    // Diamond ref: =A1+A1
    expect(evaluateSheetCell(wb, 0, 3, 2)).toBe(20);
    // True cycle: D4 -> D5 -> D4
    expect(formatFormulaValue(evaluateSheetCell(wb, 0, 3, 3))).toBe("#CIRC!");
  });

  it("returns proper Excel error codes", () => {
    const wb = makeWorkbook();
    expect(formatFormulaValue(evaluateWorkbookFormula("=1/0", wb, 0))).toBe("#DIV/0!");
    expect(formatFormulaValue(evaluateWorkbookFormula("=SQRT(-4)", wb, 0))).toBe("#NUM!");
    expect(formatFormulaValue(evaluateWorkbookFormula("=NO_SUCH_FN(1)", wb, 0))).toBe("#NAME?");
    expect(formatFormulaValue(evaluateWorkbookFormula("=Missing!A1", wb, 0))).toBe("#REF!");
  });

  it("evaluates 10,000 formula cells quickly using AST & eval caches", () => {
    const rows: XSpreadsheetData[number]["rows"] = {};
    for (let r = 0; r < 10000; r++) {
      rows[r] = {
        cells: {
          0: { text: String(r + 1) },
          1: { text: `=A${r + 1}*2+1` },
        },
      };
    }
    const wb: XSpreadsheetData = [{ name: "Big", rows }];
    const cache = new Map();
    const start = performance.now();
    for (let r = 0; r < 10000; r++) {
      evaluateSheetCell(wb, 0, r, 1, cache);
    }
    const elapsed = performance.now() - start;
    expect(evaluateSheetCell(wb, 0, 9999, 1, cache)).toBe(20001);
    expect(elapsed).toBeLessThan(2000);
  });
});
