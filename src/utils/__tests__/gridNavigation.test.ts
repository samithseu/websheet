import { describe, it, expect } from "vite-plus/test";
import {
  computeCurrentDataRegion,
  computeJumpTarget,
  computeLastUsedCell,
  computeNextCellInSelection,
  computePageJump,
  formatSelectionRef,
  parseNameBoxInput,
  type GridSheetLike,
} from "../gridNavigation";
import {
  contrastRatio,
  getCanvasThemePalette,
  resolveAdaptiveBorderColor,
  resolveAdaptiveCanvasColors,
} from "../theme";

function makeSheet(
  cells: Record<string, string>,
  opts?: { lenR?: number; lenC?: number; hideRows?: number[]; hideCols?: number[] },
): GridSheetLike {
  const rows: Record<string, { cells?: Record<string, { text: string }> }> = {};
  for (const [k, text] of Object.entries(cells)) {
    const [r, c] = k.split(",");
    if (!rows[r]) rows[r] = { cells: {} };
    rows[r].cells![c] = { text };
  }
  const hideRows = new Set(opts?.hideRows ?? []);
  const hideCols = new Set(opts?.hideCols ?? []);
  return {
    rows: {
      len: opts?.lenR ?? 100,
      height: 25,
      isHide: (ri) => hideRows.has(ri),
      getHeight: () => 25,
      _: rows,
    },
    cols: {
      len: opts?.lenC ?? 26,
      width: 100,
      isHide: (ci) => hideCols.has(ci),
      getWidth: () => 100,
    },
  };
}

describe("gridNavigation", () => {
  it("jumps across populated runs and empty gaps in all 4 directions, skipping hidden rows", () => {
    const sheet = makeSheet(
      { "0,0": "x", "1,0": "y", "2,0": "z", "6,0": "w" },
      { lenR: 100, hideRows: [4] },
    );
    expect(computeJumpTarget(sheet, 0, 0, "down")).toEqual({ ri: 2, ci: 0 });
    expect(computeJumpTarget(sheet, 2, 0, "down")).toEqual({ ri: 6, ci: 0 });
    expect(computeJumpTarget(sheet, 6, 0, "down")).toEqual({ ri: 99, ci: 0 });
    expect(computeJumpTarget(sheet, 99, 0, "up")).toEqual({ ri: 6, ci: 0 });
    expect(computeJumpTarget(sheet, 6, 0, "up")).toEqual({ ri: 2, ci: 0 });
    expect(computeJumpTarget(sheet, 2, 0, "up")).toEqual({ ri: 0, ci: 0 });
  });

  it("handles sparse 10k-row sheets and computes last used cell", () => {
    const sheet = makeSheet({ "0,0": "top", "9500,3": "bottom" }, { lenR: 10000, lenC: 26 });
    expect(computeJumpTarget(sheet, 0, 0, "down")).toEqual({ ri: 9999, ci: 0 });
    expect(computeLastUsedCell(sheet)).toEqual({ ri: 9500, ci: 3 });
  });

  it("computes contiguous data region for smart Ctrl+A including diagonal neighbors", () => {
    const sheet = makeSheet({
      "0,0": "A1",
      "0,1": "B1",
      "1,2": "C2", // diagonal from B1
      "5,5": "isolated",
    });
    expect(computeCurrentDataRegion(sheet, 0, 0)).toEqual({ sri: 0, sci: 0, eri: 1, eci: 2 });
    expect(computeCurrentDataRegion(sheet, 5, 5)).toEqual({ sri: 5, sci: 5, eri: 5, eci: 5 });
    expect(computeCurrentDataRegion(sheet, 10, 10)).toBeNull();
  });

  it("cycles Enter/Shift+Enter/Tab/Shift+Tab inside a multi-cell selection without collapsing it", () => {
    const range = { sri: 0, sci: 0, eri: 1, eci: 1 };
    expect(computeNextCellInSelection(range, 0, 0, "Tab", false)).toEqual({ ri: 0, ci: 1 });
    expect(computeNextCellInSelection(range, 0, 1, "Tab", false)).toEqual({ ri: 1, ci: 0 });
    expect(computeNextCellInSelection(range, 1, 1, "Tab", false)).toEqual({ ri: 0, ci: 0 });
    expect(computeNextCellInSelection(range, 0, 0, "Tab", true)).toEqual({ ri: 1, ci: 1 });

    expect(computeNextCellInSelection(range, 0, 0, "Enter", false)).toEqual({ ri: 1, ci: 0 });
    expect(computeNextCellInSelection(range, 1, 0, "Enter", false)).toEqual({ ri: 0, ci: 1 });
    expect(computeNextCellInSelection(range, 0, 0, "Enter", true)).toEqual({ ri: 1, ci: 1 });
  });

  it("computes page jumps, parses Name Box targets with clamping, and formats selection refs", () => {
    const sheet = makeSheet({}, { lenR: 100, lenC: 50 });
    expect(computePageJump(sheet, 0, 0, 100, "pageDown")).toEqual({ ri: 4, ci: 0 });
    expect(computePageJump(sheet, 10, 0, 100, "pageUp")).toEqual({ ri: 6, ci: 0 });

    expect(parseNameBoxInput("a1:b3", 100, 50)).toEqual({
      range: { sri: 0, sci: 0, eri: 2, eci: 1 },
      anchor: { ri: 0, ci: 0 },
      headerKind: "cell",
    });
    expect(parseNameBoxInput("1:500", 100, 50)).toEqual({
      range: { sri: 0, sci: 0, eri: 99, eci: 49 },
      anchor: { ri: 0, ci: 0 },
      headerKind: "row",
    });
    expect(parseNameBoxInput("AA:AB", 100, 50)).toEqual({
      range: { sri: 0, sci: 26, eri: 99, eci: 27 },
      anchor: { ri: 0, ci: 26 },
      headerKind: "col",
    });
    expect(formatSelectionRef({ sri: 0, sci: 0, eri: 9, eci: 49 }, "row")).toBe("1:10");
    expect(formatSelectionRef({ sri: 0, sci: 26, eri: 99, eci: 27 }, "col")).toBe("AA:AB");
    expect(formatSelectionRef({ sri: 1, sci: 2, eri: 1, eci: 2 }, "cell")).toBe("C2");
  });
});

describe("theme adaptive canvas contrast", () => {
  it("meets WCAG AA >= 4.5:1 across dark-mode canvas scenarios without mutating inputs", () => {
    const dark = getCanvasThemePalette("dark");
    const light = getCanvasThemePalette("light");

    // (a) Unset cell
    expect(resolveAdaptiveCanvasColors(null, null, dark)).toEqual({
      bg: "#161616",
      color: "#f9fbff",
    });
    // (b) Cream fill + unset text -> dark ink
    expect(resolveAdaptiveCanvasColors(null, "#fff2cd", dark)).toEqual({
      bg: "#fff2cd",
      color: "#0a0a0a",
    });
    // (c) Palette black on unfilled dark canvas -> light ink
    expect(resolveAdaptiveCanvasColors("#000100", null, dark)).toEqual({
      bg: "#161616",
      color: "#f9fbff",
    });
    // (d) Dark navy on unfilled dark canvas -> lightened chromatic ink >= 4.5:1
    const navy = resolveAdaptiveCanvasColors("#012060", null, dark);
    expect(navy.bg).toBe("#161616");
    expect(contrastRatio(navy.color, navy.bg)).toBeGreaterThanOrEqual(4.5);
    // (e) Both explicit -> verbatim
    expect(resolveAdaptiveCanvasColors("#000100", "#ffffff", dark)).toEqual({
      bg: "#ffffff",
      color: "#000100",
    });
    // Light mode default
    expect(resolveAdaptiveCanvasColors(null, null, light)).toEqual({
      bg: "#ffffff",
      color: "#0a0a0a",
    });
    // Border contrast adaptation in dark mode
    expect(resolveAdaptiveBorderColor("#000000", "#161616", dark)).toBe("#71717a");
    expect(resolveAdaptiveBorderColor("#000000", "#ffffff", dark)).toBe("#000000");
    expect(resolveAdaptiveBorderColor(null, "#ffffff", light)).toBe("#000000");
  });
});
