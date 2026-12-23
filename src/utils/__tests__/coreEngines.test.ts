import "fake-indexeddb/auto";
import { describe, it, expect, beforeEach } from "vite-plus/test";
import {
  clearSessionSnapshot,
  initSessionDb,
  loadSessionSnapshot,
  popClosedSheet,
  pushClosedSheet,
  resolveUniqueSheetName,
  saveSessionSnapshot,
} from "../sessionStorage";
import { replaceAllOccurrences, replaceSingleOccurrence, searchWorkbook } from "../findReplace";
import { calculateAutofitAllColumns } from "../columnAutofit";
import { generatePrintPages } from "../printRenderer";
import { createEmptyWorkbookAssets } from "../../types/workbookAssets";
import type {
  ClosedSheetSnapshot,
  PersistedSessionSnapshot,
  XSpreadsheetData,
} from "../../types/spreadsheet";

describe("sessionStorage", () => {
  beforeEach(async () => {
    await initSessionDb();
    await clearSessionSnapshot();
  });

  it("saves, loads, and clears IndexedDB session snapshots", async () => {
    const snap: PersistedSessionSnapshot = {
      schemaVersion: 1,
      filename: "Budget.xlsx",
      sheets: [{ name: "Sheet1", rows: { 0: { cells: { 0: { text: "Total" } } } } }],
      assets: createEmptyWorkbookAssets(),
      activeSheetIndex: 0,
      closedSheets: [],
      savedAt: Date.now(),
      hadUnsavedChanges: true,
    };
    const saveRes = await saveSessionSnapshot(snap);
    expect(saveRes.ok).toBe(true);

    const loaded = await loadSessionSnapshot();
    expect(loaded?.filename).toBe("Budget.xlsx");
    expect(loaded?.sheets[0].rows[0].cells[0].text).toBe("Total");

    await clearSessionSnapshot();
    expect(await loadSessionSnapshot()).toBeNull();
  });

  it("manages closed-sheet undo stack and resolves name collisions deterministically", () => {
    let stack: ClosedSheetSnapshot[] = [];
    for (let i = 0; i < 18; i++) {
      const res = pushClosedSheet(stack, {
        id: `id_${i}`,
        sheet: { name: `S${i}`, rows: {} },
        originalIndex: 0,
        overlays: [],
        closedAt: i,
      });
      stack = res.nextStack;
    }
    expect(stack.length).toBe(15);
    const popped = popClosedSheet(stack);
    expect(popped.snapshot?.sheet.name).toBe("S17");
    expect(popped.nextStack.length).toBe(14);

    expect(resolveUniqueSheetName("Data", ["Sheet1", "Data"])).toBe("Data (Restored)");
    expect(resolveUniqueSheetName("Data", ["Data", "Data (Restored)"])).toBe("Data (Restored 2)");
  });
});

describe("findReplace structural sharing", () => {
  it("preserves cell.image, syncs formulas, and returns identical reference when 0 matches", () => {
    const data: XSpreadsheetData = [
      {
        name: "Sheet1",
        rows: {
          0: {
            cells: {
              0: {
                text: "Hello foo",
                image: { assetId: "img_1", fit: "contain" },
              },
              1: { text: "Unchanged" },
            },
          },
        },
      },
      {
        name: "Sheet2",
        rows: {
          0: { cells: { 0: { text: "Another foo" } } },
        },
      },
    ];

    const noMatch = replaceAllOccurrences(data, "ZZZ", "YYY", false);
    expect(noMatch.count).toBe(0);
    expect(noMatch.data).toBe(data);

    const matches = searchWorkbook(data, "foo", false);
    expect(matches).toHaveLength(2);

    const single = replaceSingleOccurrence(data, matches[0], "foo", "bar", false);
    expect(single[0].rows[0].cells[0].text).toBe("Hello bar");
    expect(single[0].rows[0].cells[0].image?.assetId).toBe("img_1");
    expect(single[1]).toBe(data[1]); // untouched sheet reference preserved
    expect(data[0].rows[0].cells[0].text).toBe("Hello foo"); // original immutable

    const all = replaceAllOccurrences(data, "foo", "baz", false);
    expect(all.count).toBe(2);
    expect(all.data[0].rows[0].cells[0].text).toBe("Hello baz");
    expect(all.data[1].rows[0].cells[0].text).toBe("Another baz");
  });
});

describe("columnAutofit & printRenderer", () => {
  it("calculates autofit widths in a single pass supporting cross-sheet formulas and images", () => {
    const sheets: XSpreadsheetData = [
      {
        name: "Summary",
        cols: { len: 4 },
        rows: {
          0: {
            cells: {
              0: { text: "=Data!A1" },
              1: { image: { assetId: "img_1", fit: "contain" } },
            },
          },
        },
      },
      {
        name: "Data",
        rows: {
          0: { cells: { 0: { text: "Very Long Cross-Sheet Value 1234567890" } } },
        },
      },
    ];

    const widths = calculateAutofitAllColumns(sheets[0], { sheets, sheetIndex: 0 });
    expect(widths.get(0)!).toBeGreaterThan(150);
    expect(widths.get(1)!).toBeGreaterThanOrEqual(80);
  });

  it("generates print pages evaluating formulas via unified engine and rendering caller-owned asset URLs", () => {
    const sheets: XSpreadsheetData = [
      {
        name: "Sheet1",
        rows: {
          0: {
            cells: {
              0: { text: "10" },
              1: { text: "=A1*5" },
              2: { image: { assetId: "img_1", fit: "contain", altText: "Logo" } },
            },
          },
        },
      },
    ];
    const assets = createEmptyWorkbookAssets();
    const urlMap = new Map([["img_1", "blob:test-logo"]]);

    const pages = generatePrintPages(
      sheets,
      0,
      null,
      {
        paperSizeId: "letter",
        orientation: "portrait",
        marginId: "normal",
        scope: "active-sheet",
        scaleMode: "fit-width",
        showGridlines: true,
      },
      assets,
      urlMap,
    );

    expect(pages.length).toBeGreaterThanOrEqual(1);
    expect(pages[0].html).toContain(">50<");
    expect(pages[0].html).toContain('src="blob:test-logo"');
  });
});
