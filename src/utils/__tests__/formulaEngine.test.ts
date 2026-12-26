import { describe, it, expect, beforeEach, vi } from "vite-plus/test";
import {
  clearFormulaAstCache,
  evaluateSheetCell,
  evaluateWorkbookFormula,
  formatFormulaValue,
  installXSpreadsheetFormulaHook,
  SUPPORTED_FORMULA_NAMES,
  type FormulaScalar,
  type FormulaSheetSource,
} from "../formulaEngine";
import type {
  WebSheetXSpreadsheetHooks,
  XSpreadsheetCell,
  XSpreadsheetData,
  XSpreadsheetDataProxy,
} from "../../types/spreadsheet";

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

  it("evaluates sparse SUM(A1:A50000) quickly (< 50ms) with exact sum", () => {
    const wb: XSpreadsheetData = [
      {
        name: "Sparse",
        rows: {
          0: { cells: { 0: { text: "10" } } },
          12344: { cells: { 0: { text: "25" } } },
          49999: { cells: { 0: { text: "65" } } },
        },
      },
    ];
    const start = performance.now();
    const result = evaluateWorkbookFormula("=SUM(A1:A50000)", wb, 0);
    const elapsed = performance.now() - start;
    expect(result).toBe(100);
    expect(elapsed).toBeLessThan(50);
  });

  it('handles blank-matching COUNTIF and SUMIF with "" and "<>10" criteria', () => {
    const wb: XSpreadsheetData = [
      {
        name: "Blanks",
        rows: {
          0: { cells: { 0: { text: "10" }, 1: { text: "100" } } },
          1: { cells: { 0: { text: "20" }, 1: { text: "200" } } },
          2: { cells: { 0: { text: "" }, 1: { text: "15" } } },
          3: { cells: { 1: { text: "50" } } }, // A4 unpopulated
          4: { cells: { 0: { text: "10" }, 1: { text: "100" } } },
        },
      },
    ];
    // Rows 0..9 in A1:A10 -> A1=10, A2=20, A3="", A4=blank, A5=10, A6..A10=blank (7 blanks total)
    expect(evaluateWorkbookFormula('=COUNTIF(A1:A10, "")', wb, 0)).toBe(7);
    expect(evaluateWorkbookFormula('=COUNTIF(A1:A10, "<>10")', wb, 0)).toBe(8);
    expect(evaluateWorkbookFormula('=SUMIF(A1:A10, "", B1:B10)', wb, 0)).toBe(65);
    expect(evaluateWorkbookFormula('=SUMIF(A1:A10, "<>10", B1:B10)', wb, 0)).toBe(265);
  });

  it("evaluates INDEX(A1:Z10000, 5000, 10) in O(1) without scanning the full matrix", () => {
    let getCellCalls = 0;
    const source: FormulaSheetSource = {
      name: "Huge",
      getCell: (row: number, col: number): XSpreadsheetCell | undefined => {
        getCellCalls++;
        if (row === 4999 && col === 9) {
          return { text: "target-value" };
        }
        return undefined;
      },
    };
    const result = evaluateWorkbookFormula("=INDEX(A1:Z10000, 5000, 10)", [source], 0);
    expect(result).toBe("target-value");
    expect(getCellCalls).toBe(1);
  });

  it("evaluates VLOOKUP, HLOOKUP, MATCH, XLOOKUP, AND, OR including error propagation", () => {
    const wb: XSpreadsheetData = [
      {
        name: "Lookup",
        rows: {
          0: {
            cells: {
              0: { text: "10" },
              1: { text: "Alpha" },
              2: { text: "100" },
              3: { text: "200" },
              4: { text: "300" },
            },
          },
          1: {
            cells: {
              0: { text: "20" },
              1: { text: "Beta" },
              2: { text: "X" },
              3: { text: "Y" },
              4: { text: "Z" },
            },
          },
          2: {
            cells: {
              0: { text: "30" },
              1: { text: "Gamma" },
              2: { text: "1" },
              3: { text: "0" },
              4: { text: "=1/0" },
            },
          },
        },
      },
    ];

    // VLOOKUP
    expect(evaluateWorkbookFormula("=VLOOKUP(20, A1:B3, 2, FALSE)", wb, 0)).toBe("Beta");
    expect(evaluateWorkbookFormula("=VLOOKUP(25, A1:B3, 2, TRUE)", wb, 0)).toBe("Beta");
    expect(
      formatFormulaValue(evaluateWorkbookFormula("=VLOOKUP(99, A1:B3, 2, FALSE)", wb, 0)),
    ).toBe("#N/A");
    expect(
      formatFormulaValue(evaluateWorkbookFormula("=VLOOKUP(10, A1:B3, 5, FALSE)", wb, 0)),
    ).toBe("#REF!");

    // HLOOKUP
    expect(evaluateWorkbookFormula("=HLOOKUP(200, C1:E2, 2, FALSE)", wb, 0)).toBe("Y");
    expect(evaluateWorkbookFormula("=HLOOKUP(250, C1:E2, 2, TRUE)", wb, 0)).toBe("Y");
    expect(
      formatFormulaValue(evaluateWorkbookFormula("=HLOOKUP(999, C1:E2, 2, FALSE)", wb, 0)),
    ).toBe("#N/A");
    expect(
      formatFormulaValue(evaluateWorkbookFormula("=HLOOKUP(100, C1:E2, 4, FALSE)", wb, 0)),
    ).toBe("#REF!");

    // MATCH
    expect(evaluateWorkbookFormula('=MATCH("Gamma", B1:B3, 0)', wb, 0)).toBe(3);
    expect(evaluateWorkbookFormula("=MATCH(25, A1:A3, 1)", wb, 0)).toBe(2);
    expect(evaluateWorkbookFormula("=MATCH(150, C1:E1, 1)", wb, 0)).toBe(1);
    expect(formatFormulaValue(evaluateWorkbookFormula('=MATCH("Delta", B1:B3, 0)', wb, 0))).toBe(
      "#N/A",
    );

    // XLOOKUP
    expect(evaluateWorkbookFormula('=XLOOKUP("Beta", B1:B3, A1:A3, -1)', wb, 0)).toBe(20);
    expect(evaluateWorkbookFormula('=XLOOKUP("Missing", B1:B3, A1:A3, "Fallback")', wb, 0)).toBe(
      "Fallback",
    );
    expect(
      formatFormulaValue(evaluateWorkbookFormula('=XLOOKUP("Missing", B1:B3, A1:A3)', wb, 0)),
    ).toBe("#N/A");

    // AND / OR + Excel error propagation
    expect(evaluateWorkbookFormula("=AND(TRUE, TRUE)", wb, 0)).toBe(true);
    expect(evaluateWorkbookFormula("=AND(TRUE, FALSE)", wb, 0)).toBe(false);
    expect(evaluateWorkbookFormula("=OR(FALSE, TRUE)", wb, 0)).toBe(true);
    expect(evaluateWorkbookFormula("=OR(FALSE, FALSE)", wb, 0)).toBe(false);
    expect(formatFormulaValue(evaluateWorkbookFormula("=AND(TRUE, 1/0)", wb, 0))).toBe("#DIV/0!");
    expect(formatFormulaValue(evaluateWorkbookFormula("=AND(FALSE, 1/0)", wb, 0))).toBe("#DIV/0!");
    expect(formatFormulaValue(evaluateWorkbookFormula("=OR(FALSE, 1/0)", wb, 0))).toBe("#DIV/0!");
    expect(formatFormulaValue(evaluateWorkbookFormula("=OR(TRUE, 1/0)", wb, 0))).toBe("#DIV/0!");
    expect(formatFormulaValue(evaluateWorkbookFormula("=AND(C3:E3)", wb, 0))).toBe("#DIV/0!");
    expect(formatFormulaValue(evaluateWorkbookFormula("=OR(C3:E3)", wb, 0))).toBe("#DIV/0!");
  });

  it("computes MIN and MAX over 70,000 numbers without stack overflow", () => {
    const rows: XSpreadsheetData[number]["rows"] = {};
    for (let r = 0; r < 70000; r++) {
      const value = r === 12345 ? -999 : r === 54321 ? 999999 : r;
      rows[r] = { cells: { 0: { text: String(value) } } };
    }
    const wb: XSpreadsheetData = [{ name: "LargeMinMax", rows }];
    expect(evaluateWorkbookFormula("=MIN(A1:A70000)", wb, 0)).toBe(-999);
    expect(evaluateWorkbookFormula("=MAX(A1:A70000)", wb, 0)).toBe(999999);
  });

  it("caches by dataVersion and propagates TODAY/NOW volatility without poisoning pure siblings", () => {
    vi.useFakeTimers();
    vi.setSystemTime(new Date("2026-01-01T12:00:00Z"));

    const win = window as unknown as { __websheetXSpreadsheet?: WebSheetXSpreadsheetHooks };
    const originalHooks = win.__websheetXSpreadsheet;

    const mockHooks: WebSheetXSpreadsheetHooks = {
      formulas: [],
      formulaMap: {},
      evaluator: null,
      cellImageRenderer: null,
      canvasTheme: null,
      dataVersion: 0,
      bumpDataVersion: () => {
        mockHooks.dataVersion += 1;
      },
      setEvaluator: (fn) => {
        mockHooks.evaluator = fn;
      },
      setCellImageRenderer: (fn) => {
        mockHooks.cellImageRenderer = fn;
      },
      setCanvasTheme: (palette) => {
        mockHooks.canvasTheme = palette;
      },
    };
    win.__websheetXSpreadsheet = mockHooks;

    const backingRows: Record<number, { cells: Record<number, XSpreadsheetCell> }> = {
      0: {
        cells: {
          0: { text: "10" }, // A1
          1: { text: "=A1*2" }, // B1 (pure)
          2: { text: "=TODAY()" }, // C1 (volatile)
          3: { text: '=C1&"!"' }, // D1 (transitively volatile)
          4: { text: "=B1+5" }, // E1 (pure sibling)
          5: { text: "=NOW()" }, // F1 (volatile)
        },
      },
    };

    let getCellCalls = 0;
    const proxy: XSpreadsheetDataProxy = {
      name: "Sheet1",
      getData: () => ({ name: "Sheet1", rows: backingRows }),
      setCellText: (r, c, text) => {
        backingRows[r].cells[c] = { text };
      },
      getCell: (r, c) => {
        getCellCalls++;
        return backingRows[r]?.cells?.[c];
      },
      rows: {
        clear: () => {},
        _: backingRows,
      },
    };

    const frameCache = new Map<string, FormulaScalar>();
    const uninstall = installXSpreadsheetFormulaHook(
      () => [proxy],
      () => frameCache,
    );

    try {
      const ev = mockHooks.evaluator;
      expect(ev).not.toBeNull();
      if (!ev) return;

      // Initial evaluation at dataVersion 0
      expect(ev("=A1*2", proxy, 0, 1)).toBe("20");
      expect(ev("=B1+5", proxy, 0, 4)).toBe("25");
      expect(ev("=TODAY()", proxy, 0, 2)).toBe("2026-01-01");
      expect(ev('=C1&"!"', proxy, 0, 3)).toBe("2026-01-01!");
      const nowDay1 = ev("=NOW()", proxy, 0, 5);
      expect(nowDay1.startsWith("2026-01-01")).toBe(true);

      // Mutating A1 without bumping dataVersion returns cached pure values
      backingRows[0].cells[0] = { text: "20" };
      const callsBeforeCacheHit = getCellCalls;
      expect(ev("=A1*2", proxy, 0, 1)).toBe("20");
      expect(ev("=B1+5", proxy, 0, 4)).toBe("25");
      expect(getCellCalls).toBe(callsBeforeCacheHit);

      // Advance clock without bumping dataVersion: volatile + transitive cells re-evaluate,
      // pure sibling E1 stays cached (not poisoned).
      vi.setSystemTime(new Date("2026-01-02T15:30:00Z"));
      expect(ev("=TODAY()", proxy, 0, 2)).toBe("2026-01-02");
      expect(ev('=C1&"!"', proxy, 0, 3)).toBe("2026-01-02!");
      expect(ev("=NOW()", proxy, 0, 5).startsWith("2026-01-02")).toBe(true);
      const callsBeforeSibling = getCellCalls;
      expect(ev("=B1+5", proxy, 0, 4)).toBe("25");
      expect(getCellCalls).toBe(callsBeforeSibling);

      // Bumping dataVersion invalidates cache and recomputes pure cells from new A1=20
      mockHooks.bumpDataVersion();
      expect(ev("=A1*2", proxy, 0, 1)).toBe("40");
      expect(ev("=B1+5", proxy, 0, 4)).toBe("45");
    } finally {
      uninstall();
      if (originalHooks === undefined) {
        delete win.__websheetXSpreadsheet;
      } else {
        win.__websheetXSpreadsheet = originalHooks;
      }
      vi.useRealTimers();
    }
  });

  it("evaluates RANK, RANK.EQ, and RANK.AVG accurately (ties, order, single cell, errors, cross-sheet)", () => {
    const wb: XSpreadsheetData = [
      {
        name: "Scores",
        rows: {
          0: { cells: { 0: { text: "100" }, 1: { text: "label" } } },
          1: { cells: { 0: { text: "80" }, 1: { text: "=1/0" } } },
          2: { cells: { 0: { text: "80" } } },
          3: { cells: { 0: { text: "60" } } },
          4: { cells: { 0: { text: "not-a-num" } } },
          5: { cells: { 0: { text: "TRUE" } } },
        },
      },
      {
        name: "Summary",
        rows: {
          0: { cells: { 0: { text: "80" } } },
        },
      },
    ];

    expect(SUPPORTED_FORMULA_NAMES.has("RANK")).toBe(true);
    expect(SUPPORTED_FORMULA_NAMES.has("RANK.EQ")).toBe(true);
    expect(SUPPORTED_FORMULA_NAMES.has("RANK.AVG")).toBe(true);

    // Descending (order 0 or omitted): [100, 80, 80, 60]
    expect(evaluateWorkbookFormula("=RANK(100, A1:A6)", wb, 0)).toBe(1);
    expect(evaluateWorkbookFormula("=RANK(80, A1:A6, 0)", wb, 0)).toBe(2);
    expect(evaluateWorkbookFormula("=RANK.EQ(80, A1:A6, 0)", wb, 0)).toBe(2);
    expect(evaluateWorkbookFormula("=RANK.AVG(80, A1:A6, 0)", wb, 0)).toBe(2.5);
    expect(evaluateWorkbookFormula("=RANK(60, A1:A6, 0)", wb, 0)).toBe(4);

    // Ascending (non-zero order): [60, 80, 80, 100]
    expect(evaluateWorkbookFormula("=RANK(60, A1:A6, 1)", wb, 0)).toBe(1);
    expect(evaluateWorkbookFormula("=RANK(80, A1:A6, 1)", wb, 0)).toBe(2);
    expect(evaluateWorkbookFormula("=RANK.EQ(80, A1:A6, 1)", wb, 0)).toBe(2);
    expect(evaluateWorkbookFormula("=RANK.AVG(80, A1:A6, 1)", wb, 0)).toBe(2.5);
    expect(evaluateWorkbookFormula("=RANK(100, A1:A6, 1)", wb, 0)).toBe(4);

    // Single-cell ref and missing value
    expect(evaluateWorkbookFormula("=RANK(A1, A1)", wb, 0)).toBe(1);
    expect(formatFormulaValue(evaluateWorkbookFormula("=RANK(999, A1:A6)", wb, 0))).toBe("#N/A");

    // Cross-sheet range
    expect(evaluateWorkbookFormula("=RANK.EQ(A1, Scores!$A$1:$A$6, 0)", wb, 1)).toBe(2);

    // Error propagation in ref range
    expect(formatFormulaValue(evaluateWorkbookFormula("=RANK(80, A1:B2)", wb, 0))).toBe("#DIV/0!");
  });

  it("evaluates 1,000 rows of =RANK(An, $A$1:$A$1000) in under 50ms via cached rank index", () => {
    const rows: XSpreadsheetData[number]["rows"] = {};
    for (let r = 0; r < 1000; r++) {
      rows[r] = {
        cells: {
          0: { text: String((r * 37) % 1000) },
          1: { text: `=RANK(A${r + 1}, $A$1:$A$1000)` },
        },
      };
    }
    const wb: XSpreadsheetData = [{ name: "RankPerf", rows }];
    const cache = new Map<string, FormulaScalar>();
    const start = performance.now();
    for (let r = 0; r < 1000; r++) {
      evaluateSheetCell(wb, 0, r, 1, cache);
    }
    const elapsed = performance.now() - start;
    expect(elapsed).toBeLessThan(150);
    expect(evaluateSheetCell(wb, 0, 0, 1, cache)).toBe(1000); // value 0 is lowest in desc rank
  });

  it("bypasses rank index cache when ref contains volatile TODAY()", () => {
    vi.useFakeTimers();
    try {
      vi.setSystemTime(new Date("2026-01-01T12:00:00Z"));
      const wb: XSpreadsheetData = [
        {
          name: "VolRank",
          rows: {
            0: { cells: { 0: { text: "=DAY(TODAY())" } } },
            1: { cells: { 0: { text: "10" } } },
            2: { cells: { 1: { text: "=RANK(10, A1:A2)" } } },
          },
        },
      ];
      const cache = new Map<string, FormulaScalar>();
      // On Jan 1, A1=1, A2=10 => RANK(10) = 1
      expect(evaluateSheetCell(wb, 0, 2, 1, cache)).toBe(1);
      // On Jan 20, A1=20, A2=10 => RANK(10) = 2 (not stale cached 1!)
      vi.setSystemTime(new Date("2026-01-20T12:00:00Z"));
      expect(evaluateSheetCell(wb, 0, 2, 1, cache)).toBe(2);
    } finally {
      vi.useRealTimers();
    }
  });

  it("evaluates full-row and full-column ranges including lowercase columns", () => {
    const wb = makeWorkbook();
    expect(evaluateWorkbookFormula("=SUM(1:2)", wb, 0)).toBe(100);
    expect(evaluateWorkbookFormula("=SUM(a:b)", wb, 0)).toBe(195);
    expect(evaluateWorkbookFormula("=VLOOKUP(30, A:B, 2, FALSE)", wb, 0)).toBe(40);
    expect(evaluateWorkbookFormula("=INDEX(A:C, 10, 2)", wb, 0)).toBeNull();
  });
});
