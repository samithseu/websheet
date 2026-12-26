import "fake-indexeddb/auto";
import { describe, it, expect, beforeEach, afterEach, vi } from "vite-plus/test";
import {
  ACTIVE_SESSION_KEY,
  clearSessionSnapshot,
  DB_NAME,
  DB_VERSION,
  initSessionDb,
  loadSessionSnapshot,
  MAX_PERSISTED_SOURCE_BYTES,
  MEDIA_STORE_NAME,
  popClosedSheet,
  pushClosedSheet,
  resolveUniqueSheetName,
  saveSessionSnapshot,
  SOURCE_STORE_NAME,
  STORE_NAME,
} from "../sessionStorage";
import { replaceAllOccurrences, replaceSingleOccurrence, searchWorkbook } from "../findReplace";
import { calculateAutofitAllColumns, calculateAutofitColumnWidth } from "../columnAutofit";
import { generatePrintPages } from "../printRenderer";
import { createEmptyWorkbookAssets, type MediaAsset } from "../../types/workbookAssets";
import type {
  ClosedSheetSnapshot,
  PersistedSessionSnapshot,
  XSpreadsheetData,
} from "../../types/spreadsheet";

function makeMediaAsset(id: string, bytes: number[]): MediaAsset {
  return {
    id,
    mimeType: "image/png",
    ext: "png",
    bytes: new Uint8Array(bytes),
    width: 10,
    height: 10,
    altText: `alt-${id}`,
    filename: `${id}.png`,
  };
}

function readStoreRecord<T>(dbName: string, version: number, storeName: string, key: IDBValidKey) {
  return new Promise<T | undefined>((resolve, reject) => {
    const req = indexedDB.open(dbName, version);
    req.onsuccess = () => {
      const db = req.result;
      const tx = db.transaction(storeName, "readonly");
      const getReq = tx.objectStore(storeName).get(key);
      getReq.onsuccess = () => resolve(getReq.result as T | undefined);
      getReq.onerror = () => reject(getReq.error);
      tx.oncomplete = () => db.close();
    };
    req.onerror = () => reject(req.error);
  });
}

function readStoreKeys(dbName: string, version: number, storeName: string) {
  return new Promise<IDBValidKey[]>((resolve, reject) => {
    const req = indexedDB.open(dbName, version);
    req.onsuccess = () => {
      const db = req.result;
      const tx = db.transaction(storeName, "readonly");
      const keysReq = tx.objectStore(storeName).getAllKeys();
      keysReq.onsuccess = () => resolve(keysReq.result);
      keysReq.onerror = () => reject(keysReq.error);
      tx.oncomplete = () => db.close();
    };
    req.onerror = () => reject(req.error);
  });
}

describe("sessionStorage", () => {
  beforeEach(async () => {
    await initSessionDb();
    await clearSessionSnapshot();
  });

  afterEach(() => {
    vi.restoreAllMocks();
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

  it("round-trips media bytes via the v2 split media object store", async () => {
    const m1 = makeMediaAsset("img_1", [137, 80, 78, 71]);
    const snap: PersistedSessionSnapshot = {
      schemaVersion: 1,
      filename: "WithMedia.xlsx",
      sheets: [{ name: "Sheet1", rows: {} }],
      assets: {
        media: { img_1: m1 },
        overlaysBySheet: {},
      },
      activeSheetIndex: 0,
      closedSheets: [],
      savedAt: Date.now(),
      hadUnsavedChanges: false,
    };

    expect((await saveSessionSnapshot(snap)).ok).toBe(true);

    // Session store should hold slim metadata without inline media bytes
    const rawSession = await readStoreRecord<PersistedSessionSnapshot & { mediaIds?: string[] }>(
      DB_NAME,
      DB_VERSION,
      STORE_NAME,
      ACTIVE_SESSION_KEY,
    );
    expect(rawSession?.assets.media).toEqual({});
    expect(rawSession?.mediaIds).toEqual(["img_1"]);

    // Media store should hold raw bytes directly
    const rawMedia = await readStoreRecord<MediaAsset>(
      DB_NAME,
      DB_VERSION,
      MEDIA_STORE_NAME,
      "img_1",
    );
    expect(Array.from(rawMedia?.bytes ?? [])).toEqual([137, 80, 78, 71]);

    // loadSessionSnapshot hydrates bytes back onto assets.media
    const loaded = await loadSessionSnapshot();
    expect(Array.from(loaded?.assets.media.img_1.bytes ?? [])).toEqual([137, 80, 78, 71]);
  });

  it("skips unchanged media puts on subsequent saves", async () => {
    const m1 = makeMediaAsset("img_same", [1, 2, 3, 4]);
    const baseSnap: PersistedSessionSnapshot = {
      schemaVersion: 1,
      filename: "V1.xlsx",
      sheets: [{ name: "Sheet1", rows: {} }],
      assets: { media: { img_same: m1 }, overlaysBySheet: {} },
      activeSheetIndex: 0,
      closedSheets: [],
      savedAt: 1,
      hadUnsavedChanges: true,
    };

    expect((await saveSessionSnapshot(baseSnap)).ok).toBe(true);

    const putSpy = vi.spyOn(IDBObjectStore.prototype, "put");
    const nextSnap: PersistedSessionSnapshot = {
      ...baseSnap,
      filename: "V2.xlsx",
      savedAt: 2,
    };
    expect((await saveSessionSnapshot(nextSnap)).ok).toBe(true);

    const putKeys = putSpy.mock.calls.map((args) => args[1]);
    expect(putKeys).toContain(ACTIVE_SESSION_KEY);
    expect(putKeys).not.toContain("img_same");
  });

  it("deletes orphaned and pruned media entries from the media store", async () => {
    const m1 = makeMediaAsset("img_keep", [10, 20]);
    const m2 = makeMediaAsset("img_drop", [30, 40]);

    await saveSessionSnapshot({
      schemaVersion: 1,
      filename: "TwoMedia.xlsx",
      sheets: [{ name: "Sheet1", rows: {} }],
      assets: { media: { img_keep: m1, img_drop: m2 }, overlaysBySheet: {} },
      activeSheetIndex: 0,
      closedSheets: [],
      savedAt: 1,
      hadUnsavedChanges: true,
    });
    expect(await readStoreKeys(DB_NAME, DB_VERSION, MEDIA_STORE_NAME)).toEqual([
      "img_drop",
      "img_keep",
    ]);

    await saveSessionSnapshot({
      schemaVersion: 1,
      filename: "OneMedia.xlsx",
      sheets: [{ name: "Sheet1", rows: {} }],
      assets: { media: { img_keep: m1 }, overlaysBySheet: {} },
      activeSheetIndex: 0,
      closedSheets: [],
      savedAt: 2,
      hadUnsavedChanges: true,
    });

    const keysAfter = await readStoreKeys(DB_NAME, DB_VERSION, MEDIA_STORE_NAME);
    expect(keysAfter).toEqual(["img_keep"]);
  });

  it("cancels queued saves and empties both sessions and media stores on clearSessionSnapshot", async () => {
    const snap1: PersistedSessionSnapshot = {
      schemaVersion: 1,
      filename: "First.xlsx",
      sheets: [{ name: "Sheet1", rows: {} }],
      assets: { media: { m1: makeMediaAsset("m1", [1, 2]) }, overlaysBySheet: {} },
      activeSheetIndex: 0,
      closedSheets: [],
      savedAt: 1,
      hadUnsavedChanges: true,
    };
    const snap2: PersistedSessionSnapshot = {
      schemaVersion: 1,
      filename: "Queued.xlsx",
      sheets: [{ name: "Sheet1", rows: {} }],
      assets: { media: { m2: makeMediaAsset("m2", [3, 4]) }, overlaysBySheet: {} },
      activeSheetIndex: 0,
      closedSheets: [],
      savedAt: 2,
      hadUnsavedChanges: true,
    };

    const p1 = saveSessionSnapshot(snap1);
    const p2 = saveSessionSnapshot(snap2);
    const pClear = clearSessionSnapshot();

    await Promise.all([p1, p2, pClear]);

    expect(await loadSessionSnapshot()).toBeNull();
    expect(await readStoreKeys(DB_NAME, DB_VERSION, STORE_NAME)).toEqual([]);
    expect(await readStoreKeys(DB_NAME, DB_VERSION, MEDIA_STORE_NAME)).toEqual([]);
  });

  it("upgrades and loads legacy v1 inline-media snapshots after db.onversionchange reset", async () => {
    // Opening a higher-version connection triggers onversionchange on cachedDb and resets module state.
    await new Promise<void>((resolve, reject) => {
      const req = indexedDB.open(DB_NAME, DB_VERSION + 1);
      req.onsuccess = () => {
        req.result.close();
        resolve();
      };
      req.onerror = () => reject(req.error);
    });

    // Recreate a genuine v1 database containing only the "sessions" store
    await new Promise<void>((resolve, reject) => {
      const del = indexedDB.deleteDatabase(DB_NAME);
      del.onsuccess = () => resolve();
      del.onerror = () => reject(del.error);
    });

    const legacyAsset = makeMediaAsset("legacy_img", [9, 8, 7]);
    const legacySnapshot: PersistedSessionSnapshot = {
      schemaVersion: 1,
      filename: "Legacy.xlsx",
      sheets: [{ name: "OldSheet", rows: { 0: { cells: { 0: { text: "v1-data" } } } } }],
      assets: { media: { legacy_img: legacyAsset }, overlaysBySheet: {} },
      activeSheetIndex: 0,
      closedSheets: [],
      savedAt: 123,
      hadUnsavedChanges: true,
    };

    await new Promise<void>((resolve, reject) => {
      const req = indexedDB.open(DB_NAME, 1);
      req.onupgradeneeded = () => {
        req.result.createObjectStore(STORE_NAME);
      };
      req.onsuccess = () => {
        const db = req.result;
        const tx = db.transaction(STORE_NAME, "readwrite");
        tx.objectStore(STORE_NAME).put(legacySnapshot, ACTIVE_SESSION_KEY);
        tx.oncomplete = () => {
          db.close();
          resolve();
        };
        tx.onerror = () => reject(tx.error);
      };
      req.onerror = () => reject(req.error);
    });

    await initSessionDb();
    const loaded = await loadSessionSnapshot();
    expect(loaded?.filename).toBe("Legacy.xlsx");
    expect(loaded?.sheets[0].rows[0].cells[0].text).toBe("v1-data");
    expect(Array.from(loaded?.assets.media.legacy_img.bytes ?? [])).toEqual([9, 8, 7]);

    // Subsequent save migrates media into the new v2 "media" object store
    expect((await saveSessionSnapshot(loaded!)).ok).toBe(true);
    expect(await readStoreKeys(DB_NAME, DB_VERSION, MEDIA_STORE_NAME)).toEqual(["legacy_img"]);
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

  it("ignores horizontally merged cells via row-indexed merge index in columnAutofit", () => {
    const sheet: XSpreadsheetData[number] = {
      name: "Merged",
      cols: { len: 3 },
      merges: ["A1:B1", "A3:B4"],
      rows: {
        0: {
          cells: {
            0: { text: "EXCEEDINGLY LONG MERGED BANNER HEADER THAT MUST NOT WIDEN COLUMN A" },
          },
        },
        1: {
          cells: {
            0: { text: "Hi" },
            1: { text: "Ok" },
          },
        },
        2: {
          cells: {
            0: { text: "ANOTHER VERY LONG 2D MERGED REGION SPANNING ROWS 3-4 AND COLS A-B" },
          },
        },
        3: {
          cells: {
            1: { text: "LONG ABSORBED CELL TEXT THAT SHOULD ALSO BE IGNORED BY ROW INDEX" },
          },
        },
      },
    };

    const allWidths = calculateAutofitAllColumns(sheet);
    const col0Width = calculateAutofitColumnWidth(sheet, 0);
    expect(allWidths.get(0)).toBeLessThan(120);
    expect(allWidths.get(1)).toBeLessThan(120);
    expect(col0Width).toBe(allWidths.get(0));
  });

  it("caches repeated text width measurements within a columnAutofit pass", () => {
    let measureCalls = 0;
    const mockCtx = {
      font: "",
      measureText: (text: string) => {
        measureCalls++;
        return { width: text.length * 8 } as TextMetrics;
      },
    } as unknown as CanvasRenderingContext2D;

    vi.spyOn(HTMLCanvasElement.prototype, "getContext").mockImplementation(((contextId: string) =>
      contextId === "2d" ? mockCtx : null) as typeof HTMLCanvasElement.prototype.getContext);

    const rows: XSpreadsheetData[number]["rows"] = {};
    for (let r = 0; r < 100; r++) {
      rows[r] = { cells: { 0: { text: "Repeated Status Label" } } };
    }
    const sheet: XSpreadsheetData[number] = { name: "Cache", cols: { len: 1 }, rows };

    const widths = calculateAutofitAllColumns(sheet);
    expect(widths.get(0)).toBeGreaterThan(100);
    // Only 1 measurement for the repeated cell text + 1 for column header "A"
    expect(measureCalls).toBe(2);
  });

  it("paginates 2D (rowspan x colspan) vertical merges across 3+ print pages with continuations", () => {
    const rows: XSpreadsheetData[number]["rows"] = {};
    for (let r = 0; r < 90; r++) {
      rows[r] = {
        height: 30,
        cells: {
          0: { text: r === 20 ? "SPAN-2D" : `R${r}C0` },
          1: { text: `R${r}C1` },
          2: { text: `R${r}C2` },
        },
      };
    }
    // 2D merge from row 20 to row 75 (56 rows tall), cols 0..1 (2 cols wide)
    rows[20].cells[0].merge = [55, 1];

    const sheets: XSpreadsheetData = [{ name: "TallSheet", rows }];
    const pages = generatePrintPages(sheets, 0, null, {
      paperSizeId: "letter",
      orientation: "portrait",
      marginId: "normal",
      scope: "active-sheet",
      scaleMode: "normal",
      showGridlines: true,
    });

    // Letter portrait (1056px) - normal margins (2*72=144px) = 912px printable height
    // At 30px/row => 30 rows per page: [0..29], [30..59], [60..89]
    expect(pages.length).toBeGreaterThanOrEqual(3);

    // Page 1: origin row 20 clamped to end of page 1 (rows 20..29 => rowspan=10, colspan=2)
    expect(pages[0].html).toContain('rowspan="10" colspan="2">SPAN-2D<');

    // Page 2: continuation covering entire page 2 (rows 30..59 => rowspan=30, colspan=2)
    expect(pages[1].html).toContain('rowspan="30" colspan="2">SPAN-2D<');

    // Page 3: continuation covering rows 60..75 (rowspan=16, colspan=2)
    expect(pages[2].html).toContain('rowspan="16" colspan="2">SPAN-2D<');
  });

  it("auto-repairs truncated cols.len=26 on active and closed sheets during loadSessionSnapshot", async () => {
    await initSessionDb();
    await clearSessionSnapshot();

    const snap: PersistedSessionSnapshot = {
      schemaVersion: 1,
      filename: "LegacyWide.xlsx",
      sheets: [
        {
          name: "Main",
          cols: { len: 26 },
          rows: {
            len: 100,
            0: { cells: { 70: { text: "RightTable" } } },
          },
        },
      ],
      assets: {
        media: {},
        overlaysBySheet: {
          Main: [
            {
              id: "tb_far",
              kind: "textbox",
              sheetName: "Main",
              from: { col: 72, row: 120, colOffPx: 0, rowOffPx: 0 },
              widthPx: 200,
              heightPx: 60,
              text: "Far note",
              style: {
                bgColor: "#ffffff",
                borderColor: "#d4d4d8",
                borderWidth: 1,
                textColor: "#27272a",
                fontSizePx: 13,
                fontWeight: 400,
                textAlign: "left",
                borderRadiusPx: 6,
                fontFamily: "Siemreap",
              },
              zIndex: 1,
            },
          ],
        },
      },
      activeSheetIndex: 0,
      closedSheets: [
        {
          id: "closed_1",
          sheet: {
            name: "ClosedWide",
            cols: { len: 26 },
            rows: { len: 100, 0: { cells: { 50: { text: "Col50" } } } },
          },
          originalIndex: 1,
          overlays: [],
          closedAt: 1,
        },
      ],
      savedAt: Date.now(),
      hadUnsavedChanges: false,
    };

    expect((await saveSessionSnapshot(snap)).ok).toBe(true);
    const loaded = await loadSessionSnapshot();
    expect(loaded).not.toBeNull();
    expect(loaded!.sheets[0].cols?.len).toBeGreaterThanOrEqual(74);
    expect(loaded!.sheets[0].rows.len).toBeGreaterThanOrEqual(124);
    expect(loaded!.closedSheets[0].sheet.cols?.len).toBeGreaterThanOrEqual(51);
  });

  it("quotes custom font families safely in printRenderer HTML", () => {
    const sheets: XSpreadsheetData = [
      {
        name: "Fonts",
        styles: [{ font: { name: "Kantumruy Pro", size: 12, bold: true } }],
        rows: { 0: { cells: { 0: { text: "សួស្តី", style: 0 } } } },
      },
    ];
    const pages = generatePrintPages(sheets, 0, null, {
      paperSizeId: "letter",
      orientation: "portrait",
      marginId: "normal",
      scope: "active-sheet",
      scaleMode: "fit-width",
      showGridlines: true,
    });
    expect(pages[0].html).toContain("&quot;Kantumruy Pro&quot;");
    expect(pages[0].fontFamilies).toContain("Kantumruy Pro");
  });

  it("persists xlsxSource write-once in v3 sourcePackages store, enforces 16 MiB cap, and saves sheetStructureMutated", async () => {
    await initSessionDb();
    await clearSessionSnapshot();
    expect(DB_VERSION).toBe(3);

    const smallSource = {
      id: "src_test_1",
      bytes: new Uint8Array([0x50, 0x4b, 0x03, 0x04]),
      byteLength: 4,
      sheetManifest: [
        {
          name: "Sheet1",
          sheetId: "1",
          rId: "rId1",
          sheetPath: "/xl/worksheets/sheet1.xml",
          relsPath: "/xl/worksheets/_rels/sheet1.xml.rels",
        },
      ],
      baselineSheets: [
        {
          name: "Sheet1",
          merges: [],
          colWidths: {},
          rowHeights: {},
          styles: [],
          cells: {},
        },
      ],
      baselineOverlaysBySheet: {},
      hasExistingInCellImageParts: false,
    };

    const snap1: PersistedSessionSnapshot = {
      schemaVersion: 1,
      filename: "Surgical.xlsx",
      sheets: [{ name: "Sheet1", rows: {} }],
      assets: createEmptyWorkbookAssets(),
      activeSheetIndex: 0,
      closedSheets: [],
      savedAt: 100,
      hadUnsavedChanges: false,
      xlsxSource: smallSource,
      sheetStructureMutated: true,
    };
    expect((await saveSessionSnapshot(snap1)).ok).toBe(true);

    // Second save with same xlsxSource.id skips writing to sourcePackages
    const putSpy = vi.spyOn(IDBObjectStore.prototype, "put");
    expect((await saveSessionSnapshot({ ...snap1, savedAt: 200 })).ok).toBe(true);
    expect(putSpy.mock.calls.map((c) => c[1])).not.toContain("src_test_1");

    const loaded = await loadSessionSnapshot();
    expect(loaded?.xlsxSource?.id).toBe("src_test_1");
    expect(loaded?.sheetStructureMutated).toBe(true);
    expect(await readStoreKeys(DB_NAME, DB_VERSION, SOURCE_STORE_NAME)).toEqual(["src_test_1"]);

    // Oversized source (>16 MiB) is skipped and prunes stale entry
    const bigSource = {
      ...smallSource,
      id: "src_huge",
      byteLength: MAX_PERSISTED_SOURCE_BYTES + 1,
    };
    expect((await saveSessionSnapshot({ ...snap1, xlsxSource: bigSource })).ok).toBe(true);
    expect(await readStoreKeys(DB_NAME, DB_VERSION, SOURCE_STORE_NAME)).toEqual([]);

    // clearSessionSnapshot empties all 3 stores
    await clearSessionSnapshot();
    expect(await readStoreKeys(DB_NAME, DB_VERSION, SOURCE_STORE_NAME)).toEqual([]);
  });

  it("renders textbox horizontal/vertical alignment in printRenderer and defaults missing legacy values", () => {
    const sheets: XSpreadsheetData = [{ name: "AlignPrint", rows: {} }];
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
      {
        media: {},
        overlaysBySheet: {
          AlignPrint: [
            {
              id: "tb_just_bottom",
              kind: "textbox",
              sheetName: "AlignPrint",
              from: { col: 0, row: 0, colOffPx: 0, rowOffPx: 0 },
              widthPx: 160,
              heightPx: 80,
              text: "Aligned",
              style: {
                bgColor: "#ffffff",
                borderColor: "#d4d4d8",
                borderWidth: 1,
                textColor: "#27272a",
                fontSizePx: 13,
                fontWeight: 400,
                textAlign: "justify",
                verticalAlign: "bottom",
                borderRadiusPx: 6,
              },
              zIndex: 1,
            },
            {
              id: "tb_legacy",
              kind: "textbox",
              sheetName: "AlignPrint",
              from: { col: 2, row: 0, colOffPx: 0, rowOffPx: 0 },
              widthPx: 160,
              heightPx: 80,
              text: "Legacy",
              style: {
                bgColor: "#ffffff",
                borderColor: "#d4d4d8",
                borderWidth: 1,
                textColor: "#27272a",
                fontSizePx: 13,
                fontWeight: 400,
                textAlign: "bogus" as unknown as "left",
                borderRadiusPx: 6,
              },
              zIndex: 2,
            },
          ],
        },
      },
    );
    expect(pages[0].html).toContain("text-align:justify");
    expect(pages[0].html).toContain("justify-content:flex-end");
    expect(pages[0].html).toContain("text-align:left");
    expect(pages[0].html).toContain("justify-content:flex-start");
  });

  it("enforces black-on-white defaults, explicit colors, valid dashed borders, and combined decorations on print pages", () => {
    const sheets: XSpreadsheetData = [
      {
        name: "PrintColors",
        styles: [
          { color: "#c00000" },
          { bgcolor: "#fff2cd" },
          {
            border: { top: ["dashed", "#123456"] },
            underline: true,
            strike: true,
          },
        ],
        rows: {
          0: {
            cells: {
              0: { text: "Unstyled Header" },
              1: { text: "Red Text", style: 0 },
              2: { text: "Cream Fill", style: 1 },
              3: { text: "Dashed Both", style: 2 },
            },
          },
        },
      },
    ];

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
      createEmptyWorkbookAssets(),
      new Map(),
    );

    const html = pages[0].html;
    expect(html).toContain("color-scheme: light");
    expect(html).not.toContain("#f8fafc");
    expect(html).toContain("color: #000000");
    expect(html).toContain("background-color: #ffffff");
    expect(html).toContain("color: #c00000");
    expect(html).toContain("background-color: #fff2cd");
    expect(html).toContain("border-top: 1px dashed #123456");
    expect(html).toContain("text-decoration: underline line-through");
  });
});
