import {
  useEffect,
  useRef,
  useImperativeHandle,
  forwardRef,
  memo,
  useState,
  useCallback,
} from "react";
import "x-data-spreadsheet";
import * as XLSX from "xlsx";
import {
  normalizeSpreadsheetData,
  isFormulaSupportedByGrid,
  autoCloseParentheses,
  isFormulaAwaitingOperand,
} from "../utils/spreadsheetConverter";
import type { SelectionStats } from "./FormulaBar";
import {
  getSpreadsheetFactory,
  getXSpreadsheetHooks,
  type CanvasThemePalette,
  type ClosedSheetSnapshot,
  type XSpreadsheetCell,
  type XSpreadsheetData,
  type XSpreadsheetDataProxy,
  type XSpreadsheetInstance,
} from "../types/spreadsheet";
import {
  createEmptyWorkbookAssets,
  type FloatingImageObject,
  type MediaAsset,
  type SheetOverlayObject,
  type TextboxObject,
  type WorkbookAssets,
  DEFAULT_TEXTBOX_STYLE,
} from "../types/workbookAssets";
import { calculateAutofitColumnWidth, calculateAutofitAllColumns } from "../utils/columnAutofit";
import type { CellRange } from "../utils/printRenderer";
import {
  adaptSheetsToFormulaSources,
  evaluateWorkbookFormula,
  installXSpreadsheetFormulaHook,
  type FormulaScalar,
} from "../utils/formulaEngine";
import { CellImageCache, createCellImageDrawer } from "../utils/cellImageRenderer";
import { SheetOverlayLayer } from "./SheetOverlayLayer";
import { FONT_CATALOG, ensureFontLoaded, ensureWorkbookFontsLoaded } from "../utils/fontRegistry";
import {
  computeAutofillCells,
  computeFlashFill,
  resolveDoubleClickFillRange,
  type FlashFillResult,
} from "../utils/autofillEngine";

export interface SpreadsheetGridRef {
  loadData: (
    data: XSpreadsheetData,
    activeSheetIndex?: number,
    nextAssets?: WorkbookAssets,
  ) => void;
  getData: () => XSpreadsheetData;
  setCellText: (rowIndex: number, colIndex: number, text: string) => void;
  undo: () => void;
  redo: () => void;
  clearCurrentSheet: () => void;
  deleteCurrentSheet: () => void;
  restoreClosedSheet: (snapshot: ClosedSheetSnapshot) => boolean;
  reRender: () => void;
  selectCell: (sheetIndex: number, rowIndex: number, colIndex: number) => void;
  getActiveSheetName: () => string;
  getActiveSheetIndex: () => number;
  selectAll: () => void;
  autofitColumn: (colIndex: number) => void;
  autofitAllColumns: () => void;
  getSelectedRange: () => CellRange | null;
  syncFormulaText: (text: string) => void;
  insertImageInCell: (asset: MediaAsset, fit?: "contain" | "cover") => void;
  removeImageInCell: () => void;
  addFloatingImage: (asset: MediaAsset) => FloatingImageObject;
  addTextbox: (initialText?: string) => TextboxObject;
  focusGrid: () => void;
  setCanvasTheme: (palette: CanvasThemePalette) => void;
  jumpToCellCoord: (coord: string) => boolean;
  flashFill: () => FlashFillResult;
}

interface SpreadsheetGridProps {
  initialData: XSpreadsheetData;
  initialActiveSheetIndex?: number;
  assets?: WorkbookAssets;
  onAssetsChange?: (assets: WorkbookAssets) => void;
  onDataChange: (data: XSpreadsheetData) => void;
  onSheetDirty?: () => void;
  onSheetAdded?: () => void;
  onSheetDeleted?: (snapshot: ClosedSheetSnapshot) => void;
  onActiveSheetChange?: (sheetIndex: number, sheetName: string) => void;
  onActiveCellChange: (coord: string, text: string, rowIndex: number, colIndex: number) => void;
  onSelectionStatsChange: (stats: SelectionStats | null) => void;
  onPrintRequest?: () => void;
  onAllSheetsDeleted?: () => void;
  onAnnounce?: (message: string) => void;
  canvasTheme?: CanvasThemePalette;
}

function getActiveSheetIndexFromInstance(s: XSpreadsheetInstance | null): number {
  if (!s || !s.datas) return 0;
  const current = s.sheet?.data;
  const idx = s.datas.findIndex((d) => d === current);
  return idx >= 0 ? idx : 0;
}

function nextUniqueSheetName(base: string | undefined, existingNames: readonly string[]): string {
  const taken = new Set(existingNames.map((n) => n.toLowerCase()));
  if (!base) {
    let n = existingNames.length + 1;
    while (taken.has(`sheet${n}`)) n += 1;
    return `sheet${n}`;
  }
  if (!taken.has(base.toLowerCase())) return base;
  let n = 2;
  while (taken.has(`${base} (${n})`.toLowerCase())) n += 1;
  return `${base} (${n})`;
}

export const SpreadsheetGrid = memo(
  forwardRef<SpreadsheetGridRef, SpreadsheetGridProps>(
    (
      {
        initialData,
        initialActiveSheetIndex,
        assets,
        onAssetsChange,
        onDataChange,
        onSheetDirty,
        onSheetAdded,
        onSheetDeleted,
        onActiveSheetChange,
        onActiveCellChange,
        onSelectionStatsChange,
        onPrintRequest,
        onAllSheetsDeleted,
        onAnnounce,
        canvasTheme,
      },
      ref,
    ) => {
      const containerRef = useRef<HTMLDivElement>(null);
      const spreadsheetInstanceRef = useRef<XSpreadsheetInstance | null>(null);
      const activeCellPosRef = useRef<{ r: number; c: number }>({ r: 0, c: 0 });
      const isAllSelectedRef = useRef(false);
      const selectedRangeRef = useRef<CellRange | null>(null);
      const initialDataRef = useRef(initialData);
      const initialActiveSheetIndexRef = useRef(initialActiveSheetIndex ?? 0);
      const initialThemeRef = useRef(canvasTheme);
      const assetsRef = useRef<WorkbookAssets>(assets ?? createEmptyWorkbookAssets());
      const frameEvalCacheRef = useRef<Map<string, FormulaScalar>>(new Map());
      const lastEvalDataVersionRef = useRef(-1);
      const imageCacheRef = useRef<CellImageCache | null>(null);
      const prevSheetNamesRef = useRef<string[]>(initialData.map((sh) => sh.name));
      const overlayScrollSyncRef = useRef<((sx: number, sy: number) => void) | null>(null);

      const [overlayPortalEl, setOverlayPortalEl] = useState<HTMLElement | null>(null);
      const [overlayDataProxy, setOverlayDataProxy] = useState<XSpreadsheetDataProxy | null>(null);
      const [activeSheetNameState, setActiveSheetNameState] = useState(
        initialData[0]?.name || "Sheet1",
      );
      const [selectedOverlayId, setSelectedOverlayId] = useState<string | null>(null);
      const [overlayLayoutVersion, setOverlayLayoutVersion] = useState(0);

      // Keep latest assets ref synced without re-rendering canvas on overlay geometry edits
      useEffect(() => {
        assetsRef.current = assets ?? createEmptyWorkbookAssets();
      }, [assets]);

      // Prune decoded cell image cache & re-render canvas ONLY when media map changes
      const mediaAssets = assets?.media;
      useEffect(() => {
        if (imageCacheRef.current) {
          imageCacheRef.current.prune(new Set(Object.keys(mediaAssets ?? {})));
        }
        spreadsheetInstanceRef.current?.reRender?.();
      }, [mediaAssets]);

      // Clear canvas focusing flag whenever an overlay object is selected
      useEffect(() => {
        if (selectedOverlayId && spreadsheetInstanceRef.current?.sheet) {
          spreadsheetInstanceRef.current.sheet.focusing = false;
        }
      }, [selectedOverlayId]);

      const onDataChangeRef = useRef(onDataChange);
      const onSheetDirtyRef = useRef(onSheetDirty);
      const onSheetAddedRef = useRef(onSheetAdded);
      const onSheetDeletedRef = useRef(onSheetDeleted);
      const onActiveSheetChangeRef = useRef(onActiveSheetChange);
      const onActiveCellChangeRef = useRef(onActiveCellChange);
      const onSelectionStatsChangeRef = useRef(onSelectionStatsChange);
      const onPrintRequestRef = useRef(onPrintRequest);
      const onAllSheetsDeletedRef = useRef(onAllSheetsDeleted);
      const onAssetsChangeRef = useRef(onAssetsChange);
      const onAnnounceRef = useRef(onAnnounce);
      const suppressAddSheetRef = useRef(false);
      const syncActiveSheetNameRef = useRef<() => void>(() => {});

      const handleSelectAllRef = useRef<() => void>(() => {});
      const autofitColumnRef = useRef<(colIndex: number) => void>(() => {});
      const autofitAllColumnsRef = useRef<() => void>(() => {});
      const syncFormulaTextRef = useRef<(text: string) => void>(() => {});
      const jumpToCellCoordRef = useRef<(coord: string) => boolean>(() => false);

      interface FormulaRefSession {
        isActive: boolean;
        targetR: number;
        targetC: number;
        baseText: string;
        hasActiveToken: boolean;
        refRange: CellRange | null;
        dragAnchor: { ri: number; ci: number } | null;
        isDraggingRange: boolean;
        originalText: string;
      }

      const formulaRefSessionRef = useRef<FormulaRefSession>({
        isActive: false,
        targetR: 0,
        targetC: 0,
        baseText: "",
        hasActiveToken: false,
        refRange: null,
        dragAnchor: null,
        isDraggingRange: false,
        originalText: "",
      });

      useEffect(() => {
        onDataChangeRef.current = onDataChange;
        onSheetDirtyRef.current = onSheetDirty;
        onSheetAddedRef.current = onSheetAdded;
        onSheetDeletedRef.current = onSheetDeleted;
        onActiveSheetChangeRef.current = onActiveSheetChange;
        onActiveCellChangeRef.current = onActiveCellChange;
        onSelectionStatsChangeRef.current = onSelectionStatsChange;
        onPrintRequestRef.current = onPrintRequest;
        onAllSheetsDeletedRef.current = onAllSheetsDeleted;
        onAssetsChangeRef.current = onAssetsChange;
        onAnnounceRef.current = onAnnounce;
      });

      const handleUpdateOverlays = useCallback((sheetName: string, next: SheetOverlayObject[]) => {
        const current = assetsRef.current;
        const updated: WorkbookAssets = {
          ...current,
          overlaysBySheet: {
            ...current.overlaysBySheet,
            [sheetName]: next,
          },
        };
        assetsRef.current = updated;
        onAssetsChangeRef.current?.(updated);
        onSheetDirtyRef.current?.();
      }, []);

      const focusGrid = useCallback(() => {
        const overlayer = containerRef.current?.querySelector(
          ".x-spreadsheet-overlayer",
        ) as HTMLElement | null;
        if (overlayer) {
          if (!overlayer.hasAttribute("tabindex")) overlayer.tabIndex = 0;
          overlayer.focus();
        } else {
          containerRef.current?.focus();
        }
        const s = spreadsheetInstanceRef.current;
        if (s?.sheet) {
          s.sheet.focusing = true;
        }
      }, []);

      const handleConvertImageToCell = useCallback(
        (obj: FloatingImageObject) => {
          const s = spreadsheetInstanceRef.current;
          if (!s?.sheet?.data) return;
          const { r, c } = activeCellPosRef.current;
          const proxy = s.sheet.data;
          const imageRef = {
            assetId: obj.assetId,
            fit: "contain" as const,
            altText: obj.altText,
          };
          const applyMutation = () => {
            const cell = proxy.rows.getCellOrNew?.(r, c) ?? proxy.getCell(r, c);
            if (cell) {
              cell.text ??= "";
              cell.image = imageRef;
            } else {
              proxy.setCellText(r, c, "", "finished");
              const created = proxy.getCell(r, c);
              if (created) created.image = imageRef;
            }
          };
          if (proxy.changeData) {
            proxy.changeData(applyMutation);
          } else {
            applyMutation();
          }
          const list = (assetsRef.current.overlaysBySheet[obj.sheetName] ?? []).filter(
            (item) => item.id !== obj.id,
          );
          handleUpdateOverlays(obj.sheetName, list);
          setSelectedOverlayId(null);
          s.reRender();
          onSheetDirtyRef.current?.();
          onAnnounceRef.current?.("Converted floating image into active cell.");
          requestAnimationFrame(() => focusGrid());
        },
        [focusGrid, handleUpdateOverlays],
      );

      // Sync live theme palette changes
      useEffect(() => {
        if (!canvasTheme) return;
        const hooks = getXSpreadsheetHooks();
        hooks?.setCanvasTheme(canvasTheme);
        spreadsheetInstanceRef.current?.reRender?.();
      }, [canvasTheme]);

      // Expose imperative ref API
      useImperativeHandle(ref, () => ({
        loadData: (
          data: XSpreadsheetData,
          activeSheetIndex?: number,
          nextAssets?: WorkbookAssets,
        ) => {
          const s = spreadsheetInstanceRef.current;
          if (!s) return;
          try {
            if (nextAssets) {
              assetsRef.current = nextAssets;
            }
            const normalized = normalizeSpreadsheetData(data, assetsRef.current);
            suppressAddSheetRef.current = true;
            try {
              s.loadData(normalized);
              if (
                typeof activeSheetIndex === "number" &&
                activeSheetIndex >= 0 &&
                activeSheetIndex < normalized.length
              ) {
                const items = s.bottombar?.items ?? s.bottombar?.menu?.items;
                const targetItem = items?.[activeSheetIndex];
                if (targetItem?.el && getActiveSheetIndexFromInstance(s) !== activeSheetIndex) {
                  targetItem.el.click();
                }
              }
            } finally {
              suppressAddSheetRef.current = false;
            }
            prevSheetNamesRef.current = normalized.map((sh) => sh.name);
            selectedRangeRef.current = null;
            getXSpreadsheetHooks()?.bumpDataVersion();
            void ensureWorkbookFontsLoaded(normalized, assetsRef.current);
            const sheetInstance = s.sheet as unknown as { print?: { preview?: () => void } };
            if (sheetInstance?.print) {
              sheetInstance.print.preview = () => onPrintRequestRef.current?.();
            }
            syncActiveSheetNameRef.current();
            onDataChangeRef.current(s.getData());
          } catch (err) {
            console.error("Failed to load data into spreadsheet grid:", err);
          }
        },
        getData: () => {
          if (spreadsheetInstanceRef.current) {
            return spreadsheetInstanceRef.current.getData();
          }
          return initialDataRef.current;
        },
        setCellText: (rowIndex: number, colIndex: number, text: string) => {
          const s = spreadsheetInstanceRef.current;
          if (!s?.sheet?.data) return;
          const proxy = s.sheet.data;
          const prevCell = proxy.getCell(rowIndex, colIndex);
          const preservedImage = prevCell?.image;
          proxy.setCellText(rowIndex, colIndex, text, "finished");
          const nextCell = proxy.getCell(rowIndex, colIndex);
          if (nextCell) {
            if (preservedImage) nextCell.image = preservedImage;
            if (!text.startsWith("=")) {
              delete nextCell.formula;
            } else if (!isFormulaSupportedByGrid(text)) {
              nextCell.formula = text.slice(1);
            } else {
              delete nextCell.formula;
            }
          }
          frameEvalCacheRef.current.clear();
          (s.sheet?.editor as { clear?: () => void } | undefined)?.clear?.();
          try {
            s.reRender();
          } catch (err) {
            console.warn("Error during reRender after setCellText:", err);
          }
          onSheetDirtyRef.current?.();
          onDataChangeRef.current(s.getData());
        },
        undo: () => {
          spreadsheetInstanceRef.current?.sheet?.undo?.();
          setOverlayLayoutVersion((v) => v + 1);
        },
        redo: () => {
          spreadsheetInstanceRef.current?.sheet?.redo?.();
          setOverlayLayoutVersion((v) => v + 1);
        },
        clearCurrentSheet: () => {
          const s = spreadsheetInstanceRef.current;
          if (!s?.sheet?.data?.rows) return;
          s.sheet.data.rows.clear();
          frameEvalCacheRef.current.clear();
          s.reRender();
          onSheetDirtyRef.current?.();
          onDataChangeRef.current(s.getData());
        },
        deleteCurrentSheet: () => {
          const s = spreadsheetInstanceRef.current;
          if (!s) return;
          if (!s.datas || s.datas.length <= 1) {
            onAllSheetsDeletedRef.current?.();
            return;
          }
          if (s.bottombar) {
            s.bottombar.deleteEl = s.bottombar.activeEl;
          }
          s.deleteSheet?.();
        },
        restoreClosedSheet: (snapshot: ClosedSheetSnapshot) => {
          const s = spreadsheetInstanceRef.current;
          if (!s) return false;
          const currentSheets = s.getData();
          const insertIdx = Math.max(0, Math.min(snapshot.originalIndex, currentSheets.length));
          const nextSheets = currentSheets.slice();
          nextSheets.splice(insertIdx, 0, snapshot.sheet);
          if (snapshot.overlays.length > 0) {
            const updated: WorkbookAssets = {
              ...assetsRef.current,
              overlaysBySheet: {
                ...assetsRef.current.overlaysBySheet,
                [snapshot.sheet.name]: snapshot.overlays,
              },
            };
            assetsRef.current = updated;
            onAssetsChangeRef.current?.(updated);
          }
          const nextAssetsForLoad = assetsRef.current;
          suppressAddSheetRef.current = true;
          try {
            s.loadData(normalizeSpreadsheetData(nextSheets, nextAssetsForLoad));
            const items = s.bottombar?.items ?? s.bottombar?.menu?.items;
            const targetItem = items?.[insertIdx];
            if (targetItem?.el && getActiveSheetIndexFromInstance(s) !== insertIdx) {
              targetItem.el.click();
            }
          } finally {
            suppressAddSheetRef.current = false;
          }
          prevSheetNamesRef.current = nextSheets.map((sh) => sh.name);
          void ensureWorkbookFontsLoaded(nextSheets, nextAssetsForLoad);
          getXSpreadsheetHooks()?.bumpDataVersion();
          syncActiveSheetNameRef.current();
          onDataChangeRef.current(s.getData());
          onSheetDirtyRef.current?.();
          onAnnounceRef.current?.(`Restored sheet ${snapshot.sheet.name}`);
          return true;
        },
        reRender: () => {
          frameEvalCacheRef.current.clear();
          spreadsheetInstanceRef.current?.sheet?.reload?.();
        },
        selectCell: (sheetIndex: number, rowIndex: number, colIndex: number) => {
          const s = spreadsheetInstanceRef.current;
          if (!s) return;
          const items = s.bottombar?.items ?? s.bottombar?.menu?.items;
          const item = items?.[sheetIndex];
          if (item?.el && getActiveSheetIndexFromInstance(s) !== sheetIndex) {
            suppressAddSheetRef.current = true;
            try {
              item.el.click();
            } finally {
              suppressAddSheetRef.current = false;
            }
          }
          setSelectedOverlayId(null);
          const proxy = s.sheet?.data;
          if (proxy?.selector) {
            if (typeof s.sheet.selector?.set === "function") {
              s.sheet.selector.set(rowIndex, colIndex);
            } else {
              proxy.selector.setIndexes?.(rowIndex, colIndex);
              proxy.selector.range?.set?.(rowIndex, colIndex, rowIndex, colIndex);
            }
            s.reRender();
          }
          const cellCoord = XLSX.utils.encode_cell({ r: rowIndex, c: colIndex });
          const cell = s.cell(rowIndex, colIndex, sheetIndex);
          const text = cell?.text !== undefined ? String(cell.text) : "";
          activeCellPosRef.current = { r: rowIndex, c: colIndex };
          const name = s.sheet?.data?.name || "Sheet1";
          setActiveSheetNameState(name);
          setOverlayDataProxy(s.sheet?.data ?? null);
          setOverlayLayoutVersion((v) => v + 1);
          onActiveSheetChangeRef.current?.(getActiveSheetIndexFromInstance(s), name);
          onActiveCellChangeRef.current(cellCoord, text, rowIndex, colIndex);
        },
        getActiveSheetName: () => {
          return spreadsheetInstanceRef.current?.sheet?.data?.name || "Sheet1";
        },
        getActiveSheetIndex: () => getActiveSheetIndexFromInstance(spreadsheetInstanceRef.current),
        selectAll: () => handleSelectAllRef.current(),
        autofitColumn: (colIndex: number) => autofitColumnRef.current(colIndex),
        autofitAllColumns: () => autofitAllColumnsRef.current(),
        getSelectedRange: () => selectedRangeRef.current,
        syncFormulaText: (text: string) => syncFormulaTextRef.current(text),
        insertImageInCell: (asset: MediaAsset, fit: "contain" | "cover" = "contain") => {
          const s = spreadsheetInstanceRef.current;
          if (!s?.sheet?.data) return;
          const { r, c } = activeCellPosRef.current;
          const proxy = s.sheet.data;
          const nextAssets: WorkbookAssets = {
            ...assetsRef.current,
            media: { ...assetsRef.current.media, [asset.id]: asset },
          };
          assetsRef.current = nextAssets;
          onAssetsChangeRef.current?.(nextAssets);

          const imageRef = {
            assetId: asset.id,
            fit,
            altText: asset.altText || asset.filename || "Image",
          };
          const applyMutation = () => {
            const cell = proxy.rows.getCellOrNew?.(r, c) ?? proxy.getCell(r, c);
            if (cell) {
              cell.text ??= "";
              cell.image = imageRef;
            } else {
              proxy.setCellText(r, c, "", "finished");
              const created = proxy.getCell(r, c);
              if (created) created.image = imageRef;
            }
          };
          if (proxy.changeData) {
            proxy.changeData(applyMutation);
          } else {
            applyMutation();
          }
          s.reRender();
          onSheetDirtyRef.current?.();
          onAnnounceRef.current?.(`Inserted image into ${XLSX.utils.encode_cell({ r, c })}.`);
          focusGrid();
        },
        removeImageInCell: () => {
          const s = spreadsheetInstanceRef.current;
          if (!s?.sheet?.data) return;
          const { r, c } = activeCellPosRef.current;
          const proxy = s.sheet.data;
          const cell = proxy.getCell(r, c);
          if (cell?.image) {
            const applyMutation = () => {
              const target = proxy.getCell(r, c);
              if (target?.image) delete target.image;
            };
            if (proxy.changeData) {
              proxy.changeData(applyMutation);
            } else {
              applyMutation();
            }
            s.reRender();
            onSheetDirtyRef.current?.();
            onAnnounceRef.current?.("Removed cell image.");
          }
        },
        addFloatingImage: (asset: MediaAsset) => {
          const s = spreadsheetInstanceRef.current;
          const sheetName = s?.sheet?.data?.name || "Sheet1";
          const { r, c } = activeCellPosRef.current;
          const existingOverlays = assetsRef.current.overlaysBySheet[sheetName] ?? [];
          const maxSide = 280;
          const scale = Math.min(1, maxSide / Math.max(asset.width || 1, asset.height || 1));
          const obj: FloatingImageObject = {
            id: `ov_img_${Date.now()}_${Math.random().toString(36).slice(2, 6)}`,
            kind: "image",
            sheetName,
            assetId: asset.id,
            from: { col: c, row: r, colOffPx: 8, rowOffPx: 8 },
            widthPx: Math.max(48, Math.round((asset.width || 200) * scale)),
            heightPx: Math.max(48, Math.round((asset.height || 150) * scale)),
            altText: asset.altText || asset.filename || "Floating image",
            zIndex: existingOverlays.length + 1,
          };
          const nextAssets: WorkbookAssets = {
            media: { ...assetsRef.current.media, [asset.id]: asset },
            overlaysBySheet: {
              ...assetsRef.current.overlaysBySheet,
              [sheetName]: [...existingOverlays, obj],
            },
          };
          assetsRef.current = nextAssets;
          onAssetsChangeRef.current?.(nextAssets);
          setSelectedOverlayId(obj.id);
          onSheetDirtyRef.current?.();
          onAnnounceRef.current?.("Inserted floating image over cells.");
          return obj;
        },
        addTextbox: (initialText = "Double-click to edit") => {
          const s = spreadsheetInstanceRef.current;
          const sheetName = s?.sheet?.data?.name || "Sheet1";
          const { r, c } = activeCellPosRef.current;
          const existingOverlays = assetsRef.current.overlaysBySheet[sheetName] ?? [];
          const obj: TextboxObject = {
            id: `ov_tb_${Date.now()}_${Math.random().toString(36).slice(2, 6)}`,
            kind: "textbox",
            sheetName,
            from: { col: c, row: r, colOffPx: 12, rowOffPx: 12 },
            widthPx: 220,
            heightPx: 96,
            text: initialText,
            style: { ...DEFAULT_TEXTBOX_STYLE },
            zIndex: existingOverlays.length + 1,
          };
          const nextAssets: WorkbookAssets = {
            ...assetsRef.current,
            overlaysBySheet: {
              ...assetsRef.current.overlaysBySheet,
              [sheetName]: [...existingOverlays, obj],
            },
          };
          assetsRef.current = nextAssets;
          onAssetsChangeRef.current?.(nextAssets);
          setSelectedOverlayId(obj.id);
          onSheetDirtyRef.current?.();
          onAnnounceRef.current?.("Inserted textbox.");
          return obj;
        },
        focusGrid,
        setCanvasTheme: (palette: CanvasThemePalette) => {
          getXSpreadsheetHooks()?.setCanvasTheme(palette);
          spreadsheetInstanceRef.current?.reRender?.();
        },
        jumpToCellCoord: (coord: string) => jumpToCellCoordRef.current(coord),
        flashFill: (): FlashFillResult => {
          const s = spreadsheetInstanceRef.current;
          const proxy = s?.sheet?.data;
          if (!s || !proxy) {
            return { edits: [], reason: "Spreadsheet is not ready." };
          }
          const rows = (proxy.rows?._ ?? {}) as Record<
            string,
            XSpreadsheetData[number]["rows"][number]
          >;
          const activeRange = proxy.selector?.range ?? {
            sri: activeCellPosRef.current.r,
            sci: activeCellPosRef.current.c,
            eri: activeCellPosRef.current.r,
            eci: activeCellPosRef.current.c,
          };
          const maxRowLen = proxy.rows?.len ?? 100;
          const result = computeFlashFill(rows, activeRange, maxRowLen);
          if (result.edits.length === 0) {
            return result;
          }
          const applyEdits = () => {
            for (const edit of result.edits) {
              const cell =
                proxy.rows.getCellOrNew?.(edit.row, edit.col) ?? proxy.getCell(edit.row, edit.col);
              if (cell) {
                cell.text = edit.text ?? "";
                if (edit.clearMeta) {
                  delete cell.value;
                  delete cell.formula;
                }
              }
            }
          };
          if (proxy.changeData) {
            proxy.changeData(applyEdits);
          } else {
            applyEdits();
          }
          frameEvalCacheRef.current.clear();
          s.sheet?.table?.render?.();
          onSheetDirtyRef.current?.();
          const { r, c } = activeCellPosRef.current;
          const activeCell = proxy.getCell(r, c);
          onActiveCellChangeRef.current(
            XLSX.utils.encode_cell({ r, c }),
            activeCell?.text !== undefined ? String(activeCell.text) : "",
            r,
            c,
          );
          return result;
        },
      }));

      // Mount-only imperative x-data-spreadsheet setup
      useEffect(() => {
        let cancelled = false;
        const container = containerRef.current;
        if (!container) return;

        container.innerHTML = "";

        // Apply initial theme BEFORE factory mount to eliminate white flash in dark mode
        const hooks = getXSpreadsheetHooks();
        if (initialThemeRef.current) {
          hooks?.setCanvasTheme(initialThemeRef.current);
        }

        const imageCache = new CellImageCache();
        imageCacheRef.current = imageCache;

        const factory = getSpreadsheetFactory();
        if (!factory) {
          console.error("window.x_spreadsheet is not available");
          return;
        }

        const initialSheet =
          initialDataRef.current[initialActiveSheetIndexRef.current] ?? initialDataRef.current[0];
        const initialRowLen = Math.max(100, initialSheet?.rows?.len ?? 100);
        const initialColLen = Math.max(26, initialSheet?.cols?.len ?? 26);

        const s = factory(container, {
          mode: "edit",
          showToolbar: true,
          showGrid: true,
          showContextmenu: true,
          showBottomBar: true,
          view: {
            height: () => containerRef.current?.clientHeight || 600,
            width: () => containerRef.current?.clientWidth || 1000,
          },
          row: {
            len: initialRowLen,
            height: 26,
          },
          col: {
            len: initialColLen,
            width: 110,
            indexWidth: 60,
            minWidth: 60,
          },
        });

        if (cancelled) {
          imageCache.dispose();
          container.innerHTML = "";
          return;
        }

        spreadsheetInstanceRef.current = s;

        const getSyncedEvalCache = () => {
          const currentHooks = getXSpreadsheetHooks();
          if (currentHooks && currentHooks.dataVersion !== lastEvalDataVersionRef.current) {
            frameEvalCacheRef.current.clear();
            lastEvalDataVersionRef.current = currentHooks.dataVersion;
          }
          return frameEvalCacheRef.current;
        };

        // Wire unified zero-copy formula engine hook & in-cell image drawer hook
        const uninstallFormulaHook = installXSpreadsheetFormulaHook(
          () => s.datas || [],
          getSyncedEvalCache,
        );

        let reRenderScheduled = false;
        const scheduleReRender = () => {
          if (reRenderScheduled || cancelled) return;
          reRenderScheduled = true;
          requestAnimationFrame(() => {
            reRenderScheduled = false;
            if (!cancelled) s.reRender();
          });
        };

        const imageDrawer = createCellImageDrawer(
          () => assetsRef.current,
          imageCache,
          scheduleReRender,
        );
        hooks?.setCellImageRenderer(imageDrawer);

        // Register self-hosted font catalog & lazy loader + redraw on font load
        hooks?.setFonts?.(
          FONT_CATALOG.map((f) => ({ key: f.key, title: f.title, group: f.group })),
        );
        hooks?.setOnFontSelect?.((fontName) => {
          void ensureFontLoaded(fontName).then(() => {
            if (!cancelled) scheduleReRender();
          });
        });

        const handleFontsLoadingDone = () => {
          if (!cancelled) scheduleReRender();
        };
        if (typeof document !== "undefined" && document.fonts) {
          document.fonts.addEventListener("loadingdone", handleFontsLoadingDone);
        }

        // Register custom Auto-Fill series handler & corner double-click fill-down
        hooks?.setAutofillHandler?.((dataProxy, srcRange, dstRange, what, ctrlOrAltPressed) => {
          const rows = (dataProxy.rows?._ ?? {}) as Record<
            string,
            XSpreadsheetData[number]["rows"][number]
          >;
          const result = computeAutofillCells(rows, srcRange, dstRange, what, {
            forceIncrementSingleNumber: ctrlOrAltPressed,
            maxRowLen: dataProxy.rows?.len ?? 100,
            maxColLen: dataProxy.cols?.len ?? 26,
          });
          for (const edit of result.edits) {
            const cell =
              dataProxy.rows.getCellOrNew?.(edit.row, edit.col) ??
              dataProxy.getCell(edit.row, edit.col);
            if (!cell) continue;
            if (edit.text !== undefined) {
              cell.text = edit.text;
            }
            if (edit.clearMeta) {
              delete cell.value;
              delete cell.formula;
            }
            if (edit.style !== undefined) {
              cell.style = edit.style;
            }
          }
          if (dataProxy.selector?.range?.set) {
            const exp = result.expandedRange;
            dataProxy.selector.range.set(exp.sri, exp.sci, exp.eri, exp.eci);
          }
          frameEvalCacheRef.current.clear();
        });

        hooks?.setOnCornerDoubleClick?.((sheetInternal) => {
          const dataProxy = sheetInternal?.data;
          if (!dataProxy?.selector?.range || typeof dataProxy.autofill !== "function") return;
          const rows = (dataProxy.rows?._ ?? {}) as Record<
            string,
            XSpreadsheetData[number]["rows"][number]
          >;
          const targetRange = resolveDoubleClickFillRange(
            rows,
            dataProxy.selector.range,
            dataProxy.rows?.len ?? 100,
          );
          if (!targetRange) return;
          const srcRange = dataProxy.selector.range as unknown as {
            clone?: () => { sri: number; sci: number; eri: number; eci: number };
          };
          const rangeArg =
            typeof srcRange.clone === "function"
              ? Object.assign(srcRange.clone(), targetRange)
              : targetRange;
          if (dataProxy.autofill(rangeArg, "all")) {
            sheetInternal.table?.render();
            onSheetDirtyRef.current?.();
          }
        });

        // Re-key overlays safely whenever bottombar renames a sheet
        const rekeyOverlays = (oldName: string, newName: string) => {
          if (!oldName || !newName || oldName === newName) return;
          const cur = assetsRef.current;
          if (!cur.overlaysBySheet[oldName]) return;
          const nextMap = { ...cur.overlaysBySheet };
          nextMap[newName] = nextMap[oldName].map((item) => ({ ...item, sheetName: newName }));
          delete nextMap[oldName];
          const updated: WorkbookAssets = { ...cur, overlaysBySheet: nextMap };
          assetsRef.current = updated;
          onAssetsChangeRef.current?.(updated);
        };

        let updateSelectAllBtnVisual: (() => void) | null = null;

        const syncActiveSheetName = () => {
          const idx = getActiveSheetIndexFromInstance(s);
          const proxy = s.sheet?.data ?? null;
          const name = proxy?.name || "Sheet1";
          isAllSelectedRef.current = false;
          updateSelectAllBtnVisual?.();
          setActiveSheetNameState(name);
          setOverlayDataProxy(proxy);
          setOverlayLayoutVersion((v) => v + 1);
          setSelectedOverlayId(null);

          const ri = proxy?.selector?.ri ?? 0;
          const ci = proxy?.selector?.ci ?? 0;
          activeCellPosRef.current = { r: ri, c: ci };
          selectedRangeRef.current = { sri: ri, sci: ci, eri: ri, eci: ci };
          const cell = proxy?.getCell?.(ri, ci);
          const raw = cell?.text !== undefined ? String(cell.text) : "";
          const text = cell?.formula && !raw.startsWith("=") ? `=${cell.formula}` : raw;
          onActiveCellChangeRef.current(XLSX.utils.encode_cell({ r: ri, c: ci }), text, ri, ci);
          onSelectionStatsChangeRef.current(null);
          onActiveSheetChangeRef.current?.(idx, name);
        };
        syncActiveSheetNameRef.current = syncActiveSheetName;

        // Single sheet-switch sync hook: all 4 x-data-spreadsheet paths route through resetData
        if (typeof s.sheet.resetData === "function") {
          const origResetData = s.sheet.resetData.bind(s.sheet);
          s.sheet.resetData = (dataProxy: XSpreadsheetDataProxy) => {
            origResetData(dataProxy);
            if (!suppressAddSheetRef.current) {
              syncActiveSheetName();
            }
          };
        }

        // Intercept bottombar callbacks for sheet add / swap / rename
        if (s.bottombar) {
          const bb = s.bottombar;
          const origSwap = bb.swapFunc?.bind(bb);
          bb.swapFunc = (index: number) => {
            origSwap?.(index);
          };

          const origUpdate = bb.updateFunc?.bind(bb);
          bb.updateFunc = (index: number, value: string) => {
            const oldName = s.datas?.[index]?.name ?? prevSheetNamesRef.current[index] ?? "Sheet1";
            const trimmed = value.trim();
            if (!trimmed) {
              if (s.datas?.[index]) s.datas[index].name = oldName;
              if (bb.dataNames) {
                bb.dataNames[index] = oldName;
                bb.moreEl?.reset?.(bb.dataNames);
              }
              const itemEl = bb.items?.[index]?.el as HTMLElement | undefined;
              if (itemEl) itemEl.textContent = oldName;
              return;
            }
            const otherNames = (s.datas || []).filter((_, i) => i !== index).map((d) => d.name);
            const resolved = nextUniqueSheetName(trimmed, otherNames);
            origUpdate?.(index, resolved);
            if (resolved !== trimmed) {
              if (s.datas?.[index]) s.datas[index].name = resolved;
              if (bb.dataNames) {
                bb.dataNames[index] = resolved;
                bb.moreEl?.reset?.(bb.dataNames);
              }
              const itemEl = bb.items?.[index]?.el as HTMLElement | undefined;
              if (itemEl) itemEl.textContent = resolved;
            }
            if (oldName !== resolved) {
              rekeyOverlays(oldName, resolved);
            }
            prevSheetNamesRef.current = (s.datas || []).map((d) => d.name);
            getXSpreadsheetHooks()?.bumpDataVersion();
            syncActiveSheetName();
            onSheetDirtyRef.current?.();
          };
        }

        // Intercept addSheet (Bottombar calls n.addSheet() directly; addFunc is not a property)
        if (typeof s.addSheet === "function") {
          const origAddSheet = s.addSheet.bind(s);
          s.addSheet = (name?: string, active?: boolean) => {
            const safeName = !suppressAddSheetRef.current
              ? nextUniqueSheetName(
                  name,
                  (s.datas || []).map((d) => d.name),
                )
              : name;
            const result = origAddSheet(safeName, active);
            if (!suppressAddSheetRef.current) {
              prevSheetNamesRef.current = (s.datas || []).map((d) => d.name);
              getXSpreadsheetHooks()?.bumpDataVersion();
              onSheetAddedRef.current?.();
              onSheetDirtyRef.current?.();
            }
            return result;
          };
        }

        // Intercept deleteSheet to snapshot sheet + overlays BEFORE splicing
        if (typeof s.deleteSheet === "function") {
          const origDeleteSheet = s.deleteSheet.bind(s);
          s.deleteSheet = function () {
            if (!s.datas || s.datas.length <= 1) {
              onAllSheetsDeletedRef.current?.();
              return;
            }
            const bb = s.bottombar;
            let targetIdx = -1;
            if (bb?.items && bb.deleteEl) {
              targetIdx = bb.items.findIndex((it) => it === bb.deleteEl);
            }
            if (targetIdx < 0) {
              targetIdx = getActiveSheetIndexFromInstance(s);
              if (bb?.items?.[targetIdx]) {
                bb.deleteEl = bb.items[targetIdx];
              }
            }
            const snapshotData = s.getData();
            const targetSheet = snapshotData[targetIdx];
            const targetOverlays = targetSheet
              ? [...(assetsRef.current.overlaysBySheet[targetSheet.name] ?? [])]
              : [];
            if (targetSheet && targetSheet.name in assetsRef.current.overlaysBySheet) {
              const nextMap = { ...assetsRef.current.overlaysBySheet };
              delete nextMap[targetSheet.name];
              const updated: WorkbookAssets = { ...assetsRef.current, overlaysBySheet: nextMap };
              assetsRef.current = updated;
              onAssetsChangeRef.current?.(updated);
            }
            suppressAddSheetRef.current = true;
            try {
              origDeleteSheet();
            } finally {
              suppressAddSheetRef.current = false;
            }
            if (s.datas.length === 0) {
              onAllSheetsDeletedRef.current?.();
              return;
            }
            if (targetSheet) {
              const snapshot: ClosedSheetSnapshot = {
                id: `closed_${Date.now()}_${Math.random().toString(36).slice(2, 6)}`,
                sheet: targetSheet,
                originalIndex: targetIdx,
                overlays: targetOverlays,
                closedAt: Date.now(),
              };
              onSheetDeletedRef.current?.(snapshot);
            }
            prevSheetNamesRef.current = (s.datas || []).map((d) => d.name);
            getXSpreadsheetHooks()?.bumpDataVersion();
            syncActiveSheetName();
            onSheetDirtyRef.current?.();
            onDataChangeRef.current(s.getData());
          };
        }

        // Reference Highlight Overlay + Portal container for SheetOverlayLayer
        const overlayerCEl = (container.querySelector(".x-spreadsheet-overlayer-content") ||
          container.querySelector(".x-spreadsheet-overlayer")) as HTMLElement | null;
        if (overlayerCEl) {
          setOverlayPortalEl(overlayerCEl);
        }

        const refHighlightEl = document.createElement("div");
        refHighlightEl.className = "x-spreadsheet-formula-ref-highlight";
        Object.assign(refHighlightEl.style, {
          position: "absolute",
          border: "2px dashed var(--accent)",
          backgroundColor: "var(--accent-tint)",
          borderRadius: "3px",
          pointerEvents: "none",
          zIndex: "11",
          display: "none",
          boxSizing: "border-box",
        });
        overlayerCEl?.appendChild(refHighlightEl);

        const updateRefHighlight = (range: CellRange | null) => {
          if (!range) {
            refHighlightEl.style.display = "none";
            return;
          }
          const currentSheet = s.sheet as unknown as {
            data?: {
              getRect?: (r: CellRange) => {
                left: number;
                top: number;
                width: number;
                height: number;
              };
            };
          };
          const rect = currentSheet?.data?.getRect?.(range);
          if (!rect || rect.width <= 0 || rect.height <= 0) {
            refHighlightEl.style.display = "none";
            return;
          }
          refHighlightEl.style.left = `${rect.left - 0.8}px`;
          refHighlightEl.style.top = `${rect.top - 0.8}px`;
          refHighlightEl.style.width = `${rect.width + 0.8}px`;
          refHighlightEl.style.height = `${rect.height + 0.8}px`;
          refHighlightEl.style.display = "block";
        };

        const hideRefHighlight = () => {
          refHighlightEl.style.display = "none";
        };

        // Reset per-frame formula cache on every table.render() & bump overlay scrollVersion if scrolled
        let lastScrollX = -1;
        let lastScrollY = -1;
        const sheetInstance = s.sheet as unknown as {
          table?: { render: () => void };
          print?: { preview?: () => void };
          editor?: {
            setCell?: (cell: unknown, validator: unknown) => void;
            clear?: () => void;
            setOffset?: (offset: unknown, pos: string) => void;
            setText?: (text: string) => void;
            inputText?: string;
            textEl?: { el?: HTMLTextAreaElement };
            areaEl?: { el?: HTMLElement };
          };
          selector?: {
            set: (ri: number, ci: number, indexesUpdated?: boolean) => void;
            indexes?: [number, number];
          };
          data?: XSpreadsheetDataProxy & {
            getRect?: (r: CellRange) => {
              left: number;
              top: number;
              width: number;
              height: number;
            };
            getSelectedRect?: () => { left: number; top: number; width: number; height: number };
            getSelectedCell?: () => XSpreadsheetCell | undefined;
            getSelectedValidator?: () => unknown;
            getCellStyleOrDefault?: (
              r: number,
              c: number,
            ) => {
              bgcolor?: string;
              font?: { name?: string; size?: number; bold?: boolean; italic?: boolean };
            } | null;
            getCellRectByXY?: (
              x: number,
              y: number,
            ) => {
              ri: number;
              ci: number;
              left: number;
              width: number;
              top: number;
              height: number;
            };
            merges?: { getFirstIncludes?: (r: number, c: number) => CellRange | undefined };
            changeData?: (cb: () => void) => void;
            cols?: {
              len?: number;
              indexWidth?: number;
              setWidth?: (ci: number, w: number) => void;
              sumWidth?: (min: number, max: number) => number;
            };
            rows?: {
              len?: number;
              height?: number;
              clear: () => void;
              _?: Record<string, { cells?: Record<string, XSpreadsheetCell> }>;
            };
            selector?: {
              ri: number;
              ci: number;
              range: CellRange;
              set: (ri: number, ci: number, u?: boolean) => void;
              setIndexes?: (r: number, c: number) => void;
            };
          };
          getTableOffset?: () => { height: number; width: number };
          clearClipboard?: () => void;
          colResizer?: { hide?: () => void; cRect?: { ci?: number } };
          trigger?: (ev: string, ...args: unknown[]) => void;
          toolbar?: { reset?: () => void };
          verticalScrollbar?: {
            scroll?: () => { top: number };
            move?: (pos: { top: number }) => void;
          };
          horizontalScrollbar?: {
            scroll?: () => { left: number };
            move?: (pos: { left: number }) => void;
          };
          focusing?: boolean;
        };

        if (sheetInstance.table && typeof sheetInstance.table.render === "function") {
          const origTableRender = sheetInstance.table.render.bind(sheetInstance.table);
          sheetInstance.table.render = function () {
            try {
              origTableRender();
              if (formulaRefSessionRef.current.refRange) {
                updateRefHighlight(formulaRefSessionRef.current.refRange);
              }
              const sx = s.sheet?.data?.scroll?.x ?? 0;
              const sy = s.sheet?.data?.scroll?.y ?? 0;
              if (sx !== lastScrollX || sy !== lastScrollY) {
                lastScrollX = sx;
                lastScrollY = sy;
                overlayScrollSyncRef.current?.(sx, sy);
              }
            } catch (err) {
              console.warn("Spreadsheet canvas table render error caught safely:", err);
            }
          };
        }

        // Keep FormulaBar in sync after undo/redo (History.undo calls setData, not change)
        const syncActiveCellToBar = () => {
          const { r, c } = activeCellPosRef.current;
          const cell = s.sheet?.data?.getCell(r, c);
          const rawText = cell?.text !== undefined ? String(cell.text) : "";
          const text = cell?.formula && !rawText.startsWith("=") ? `=${cell.formula}` : rawText;
          frameEvalCacheRef.current.clear();
          setOverlayLayoutVersion((v) => v + 1);
          onActiveCellChangeRef.current(XLSX.utils.encode_cell({ r, c }), text, r, c);
          onSheetDirtyRef.current?.();
        };
        if (typeof s.sheet.undo === "function") {
          const origUndo = s.sheet.undo.bind(s.sheet);
          s.sheet.undo = () => {
            const preservedName = s.sheet?.data?.name;
            origUndo();
            if (preservedName && s.sheet?.data && s.sheet.data.name !== preservedName) {
              s.sheet.data.name = preservedName;
            }
            syncActiveCellToBar();
          };
        }
        if (typeof s.sheet.redo === "function") {
          const origRedo = s.sheet.redo.bind(s.sheet);
          s.sheet.redo = () => {
            const preservedName = s.sheet?.data?.name;
            origRedo();
            if (preservedName && s.sheet?.data && s.sheet.data.name !== preservedName) {
              s.sheet.data.name = preservedName;
            }
            syncActiveCellToBar();
          };
        }

        // Load initial data on mount only
        try {
          const normalizedInitial = normalizeSpreadsheetData(
            initialDataRef.current,
            assetsRef.current,
          );
          const initIdx = Math.max(
            0,
            Math.min(initialActiveSheetIndexRef.current, normalizedInitial.length - 1),
          );
          suppressAddSheetRef.current = true;
          try {
            s.loadData(normalizedInitial);
            if (initIdx > 0) {
              const items = s.bottombar?.items ?? s.bottombar?.menu?.items;
              items?.[initIdx]?.el?.click();
            }
          } finally {
            suppressAddSheetRef.current = false;
          }
          prevSheetNamesRef.current = normalizedInitial.map((sh) => sh.name);
          setActiveSheetNameState(
            s.sheet?.data?.name || normalizedInitial[initIdx]?.name || "Sheet1",
          );
          setOverlayDataProxy(s.sheet?.data ?? null);
          void ensureWorkbookFontsLoaded(normalizedInitial, assetsRef.current).then(() => {
            if (!cancelled) scheduleReRender();
          });
        } catch (err) {
          console.error("Failed to load initial data in spreadsheet grid:", err);
        }

        if (sheetInstance.print) {
          sheetInstance.print.preview = () => onPrintRequestRef.current?.();
        }

        const printBtn = container
          .querySelector(".x-spreadsheet-icon .print, .x-spreadsheet-icon-img.print")
          ?.closest(".x-spreadsheet-toolbar-btn") as HTMLElement | null;
        if (printBtn) {
          printBtn.addEventListener(
            "click",
            (e) => {
              e.preventDefault();
              e.stopPropagation();
              onPrintRequestRef.current?.();
            },
            true,
          );
        }

        // Label x-data-spreadsheet internal form controls for WCAG 2.2 AA
        container.querySelectorAll<HTMLInputElement>(".hide-input input").forEach((el) => {
          if (!el.getAttribute("aria-label")) {
            el.setAttribute("aria-label", "Spreadsheet clipboard input");
          }
        });
        container
          .querySelectorAll<HTMLTextAreaElement>(".x-spreadsheet-editor textarea")
          .forEach((el) => {
            if (!el.getAttribute("aria-label")) {
              el.setAttribute("aria-label", "Cell editor");
            }
          });

        // Wrap editor.setCell & clear for theme-aware opaque editor background & formula session tracking
        const editor = sheetInstance.editor;
        if (editor && typeof editor.setCell === "function") {
          const origSetCell = editor.setCell.bind(editor);
          editor.setCell = function (cell: unknown, validator: unknown) {
            origSetCell(cell, validator);
            const data = sheetInstance.data;
            if (data?.selector) {
              const { ri, ci } = data.selector;
              const currentCell = data.getCell(ri, ci);
              const currentCellText =
                currentCell?.text !== undefined ? String(currentCell.text) : "";
              const cellFormula = currentCell?.formula;
              const currentFullText =
                cellFormula && !currentCellText.startsWith("=")
                  ? `=${cellFormula}`
                  : editor.inputText || currentCellText;

              formulaRefSessionRef.current = {
                isActive: currentFullText.startsWith("="),
                targetR: ri,
                targetC: ci,
                baseText: currentFullText,
                hasActiveToken: false,
                refRange: null,
                dragAnchor: null,
                isDraggingRange: false,
                originalText: currentCellText,
              };
              hideRefHighlight();
            }
          };
        }

        if (editor && typeof editor.clear === "function") {
          const origClear = editor.clear.bind(editor);
          editor.clear = function () {
            hideRefHighlight();
            formulaRefSessionRef.current.isActive = false;
            formulaRefSessionRef.current.hasActiveToken = false;
            formulaRefSessionRef.current.refRange = null;
            formulaRefSessionRef.current.isDraggingRange = false;
            origClear();
          };
        }

        syncFormulaTextRef.current = (text: string) => {
          const data = sheetInstance.data;
          if (!data || !editor) return;
          const { r, c } = activeCellPosRef.current;
          const session = formulaRefSessionRef.current;
          session.isActive = text.startsWith("=");
          session.targetR = r;
          session.targetC = c;
          if (!session.hasActiveToken) session.baseText = text;

          if (text.startsWith("=")) {
            const editorEl = container.querySelector(".x-spreadsheet-editor") as HTMLElement | null;
            const isEditing = editorEl && editorEl.style.display !== "none";
            if (!isEditing && data.getRect && sheetInstance.getTableOffset) {
              const sOffset = data.getRect({ sri: r, sci: c, eri: r, eci: c });
              const tOffset = sheetInstance.getTableOffset();
              const sPosition = sOffset.top > tOffset.height / 2 ? "bottom" : "top";
              editor.setOffset?.(sOffset, sPosition);
              const cell = data.getCell(r, c) || data.getSelectedCell?.();
              editor.setCell?.(cell, data.getSelectedValidator?.());
            }
            editor.setText?.(text);
          }
        };

        jumpToCellCoordRef.current = (coord: string) => {
          const cleaned = coord.trim().toUpperCase().replace(/\$/g, "");
          if (!/^[A-Z]{1,3}\d{1,7}$/.test(cleaned)) return false;
          try {
            const { r, c } = XLSX.utils.decode_cell(cleaned);
            const data = sheetInstance.data;
            if (!data || r < 0 || c < 0) return false;
            if (typeof sheetInstance.selector?.set === "function") {
              sheetInstance.selector.set(r, c);
            } else {
              data.selector?.setIndexes?.(r, c);
              data.selector?.range?.set?.(r, c, r, c);
            }
            activeCellPosRef.current = { r, c };
            selectedRangeRef.current = { sri: r, sci: c, eri: r, eci: c };
            s.reRender();
            const cell = data.getCell(r, c);
            const text = cell?.text !== undefined ? String(cell.text) : "";
            onActiveCellChangeRef.current(cleaned, text, r, c);
            onSelectionStatsChangeRef.current(null);
            return true;
          } catch {
            return false;
          }
        };

        const handleEditorTextareaInput = () => {
          const currentText = editor?.inputText || "";
          const session = formulaRefSessionRef.current;
          if (currentText.startsWith("=")) {
            session.isActive = true;
            if (isFormulaAwaitingOperand(currentText)) {
              session.baseText = currentText;
              session.hasActiveToken = false;
              hideRefHighlight();
            } else if (!session.hasActiveToken) {
              session.baseText = currentText;
            }
          } else {
            session.isActive = false;
            session.hasActiveToken = false;
            hideRefHighlight();
          }
        };

        editor?.textEl?.el?.addEventListener("input", handleEditorTextareaInput);

        // Wrap selector.set so keyboard navigation into merged cells targets top-left cell
        const selector = sheetInstance.selector;
        if (selector && typeof selector.set === "function") {
          const origSelectorSet = selector.set.bind(selector);
          selector.set = function (ri: number, ci: number, indexesUpdated = true) {
            const merge = sheetInstance.data?.merges?.getFirstIncludes?.(ri, ci);
            if (merge) {
              origSelectorSet(merge.sri, merge.sci, indexesUpdated);
              return;
            }
            origSelectorSet(ri, ci, indexesUpdated);
          };
        }

        // Top-left "Select All" button (token-styled for Light & Dark modes)
        const sheetEl = container.querySelector(".x-spreadsheet-sheet") as HTMLElement | null;
        const indexWidth = sheetInstance.data?.cols?.indexWidth || 60;
        const rowHeight = sheetInstance.data?.rows?.height || 26;

        const selectAllBtn = document.createElement("button");
        selectAllBtn.type = "button";
        selectAllBtn.className = "x-spreadsheet-select-all-btn";
        selectAllBtn.title = "Select all cells";
        selectAllBtn.setAttribute("aria-label", "Select all cells");
        Object.assign(selectAllBtn.style, {
          position: "absolute",
          top: "0",
          left: "0",
          width: `${indexWidth}px`,
          height: `${rowHeight}px`,
          zIndex: "12",
          backgroundColor: "var(--surface)",
          borderRight: "1px solid var(--line)",
          borderBottom: "1px solid var(--line)",
          borderTop: "none",
          borderLeft: "none",
          cursor: "pointer",
          display: "flex",
          alignItems: "flex-end",
          justifyContent: "flex-end",
          padding: "0 4px 4px 0",
          outline: "none",
        });
        selectAllBtn.innerHTML = `
        <svg width="8" height="8" viewBox="0 0 8 8" fill="none" xmlns="http://www.w3.org/2000/svg" style="pointer-events: none;">
          <polygon points="8,0 8,8 0,8" fill="var(--muted)" />
        </svg>
      `;

        updateSelectAllBtnVisual = () => {
          const poly = selectAllBtn.querySelector("polygon");
          if (isAllSelectedRef.current) {
            selectAllBtn.style.backgroundColor = "var(--fill)";
            if (poly) poly.setAttribute("fill", "var(--accent)");
          } else {
            selectAllBtn.style.backgroundColor = "var(--surface)";
            if (poly) poly.setAttribute("fill", "var(--muted)");
          }
        };

        const updateSelectAllBtnPosition = () => {
          const iw = sheetInstance.data?.cols?.indexWidth || 60;
          const rh = sheetInstance.data?.rows?.height || 26;
          selectAllBtn.style.width = `${iw}px`;
          selectAllBtn.style.height = `${rh}px`;
        };

        const handleSelectAll = () => {
          const data = sheetInstance.data;
          if (!data || !sheetInstance.selector) return;
          sheetInstance.selector.set(-1, -1);
          sheetInstance.trigger?.("cells-selected", data.getCell(0, 0), data.selector?.range);
          sheetInstance.toolbar?.reset?.();
          sheetInstance.table?.render();

          isAllSelectedRef.current = true;
          updateSelectAllBtnVisual();
          const maxR = (data.rows?.len || 100) - 1;
          const maxC = (data.cols?.len || 26) - 1;
          selectedRangeRef.current = { sri: 0, sci: 0, eri: maxR, eci: maxC };

          const startCoord = XLSX.utils.encode_cell({ r: 0, c: 0 });
          const endCoord = XLSX.utils.encode_cell({ r: maxR, c: maxC });
          const firstCell = data.getCell(0, 0);
          const text = firstCell?.text !== undefined ? String(firstCell.text) : "";
          onActiveCellChangeRef.current(`${startCoord}:${endCoord}`, text, 0, 0);
        };

        selectAllBtn.addEventListener("click", (e) => {
          e.stopPropagation();
          handleSelectAll();
        });
        sheetEl?.appendChild(selectAllBtn);

        // Autofit helpers passing full workbook sheets for cross-sheet formulas (single s.getData() call)
        const autofitColumnIndex = (colIndex: number) => {
          const data = sheetInstance.data;
          if (!data) return;
          const activeIdx = getActiveSheetIndexFromInstance(s);
          const workbookData = s.getData();
          const newWidth = calculateAutofitColumnWidth(data, colIndex, {
            sheets: workbookData,
            sheetIndex: activeIdx,
          });
          data.changeData?.(() => {
            data.cols?.setWidth?.(colIndex, newWidth);
          });
          if (workbookData[activeIdx]) {
            workbookData[activeIdx].cols = {
              ...workbookData[activeIdx].cols,
              [colIndex]: { ...workbookData[activeIdx].cols?.[colIndex], width: newWidth },
            };
          }
          s.sheet?.reload?.();
          sheetInstance.colResizer?.hide?.();
          setOverlayLayoutVersion((v) => v + 1);
          onSheetDirtyRef.current?.();
          onDataChangeRef.current(workbookData);
        };

        const autofitAllColumns = () => {
          const data = sheetInstance.data;
          if (!data) return;
          const activeIdx = getActiveSheetIndexFromInstance(s);
          const workbookData = s.getData();
          const colWidths = calculateAutofitAllColumns(data, {
            sheets: workbookData,
            sheetIndex: activeIdx,
          });
          data.changeData?.(() => {
            for (const [ci, width] of colWidths.entries()) {
              data.cols?.setWidth?.(ci, width);
            }
          });
          if (workbookData[activeIdx]) {
            const nextCols = { ...workbookData[activeIdx].cols };
            for (const [ci, width] of colWidths.entries()) {
              nextCols[ci] = { ...nextCols[ci], width };
            }
            workbookData[activeIdx].cols = nextCols;
          }
          s.sheet?.reload?.();
          sheetInstance.colResizer?.hide?.();
          setOverlayLayoutVersion((v) => v + 1);
          onSheetDirtyRef.current?.();
          onDataChangeRef.current(workbookData);
        };

        handleSelectAllRef.current = handleSelectAll;
        autofitColumnRef.current = autofitColumnIndex;
        autofitAllColumnsRef.current = autofitAllColumns;

        // Lightweight dirty ping from s.change (NO s.getData() deep copy per keystroke!)
        s.change(() => {
          frameEvalCacheRef.current.clear();
          onSheetDirtyRef.current?.();
          const { r, c } = activeCellPosRef.current;
          const proxy = s.sheet?.data;
          const currentCell = proxy?.getCell(r, c);
          const cellFormula = currentCell?.formula;
          const cellRawText = currentCell?.text !== undefined ? String(currentCell.text) : "";
          const text =
            cellFormula && !cellRawText.startsWith("=") ? `=${cellFormula}` : cellRawText;
          onActiveCellChangeRef.current(XLSX.utils.encode_cell({ r, c }), text, r, c);
        });

        // Cell selected
        s.on("cell-selected", (cell, ri, ci) => {
          isAllSelectedRef.current = false;
          setSelectedOverlayId(null);
          updateSelectAllBtnVisual();
          const data = sheetInstance.data;
          const merge = data?.merges?.getFirstIncludes?.(ri, ci);
          const targetR = merge ? merge.sri : ri;
          const targetC = merge ? merge.sci : ci;
          const targetCell = data?.getCell?.(targetR, targetC) || cell || undefined;
          activeCellPosRef.current = { r: targetR, c: targetC };
          selectedRangeRef.current = merge
            ? { sri: merge.sri, sci: merge.sci, eri: merge.eri, eci: merge.eci }
            : { sri: targetR, sci: targetC, eri: targetR, eci: targetC };
          const coord = merge
            ? `${XLSX.utils.encode_cell({ r: merge.sri, c: merge.sci })}:${XLSX.utils.encode_cell({ r: merge.eri, c: merge.eci })}`
            : XLSX.utils.encode_cell({ r: targetR, c: targetC });
          const targetFormula = targetCell?.formula;
          const targetRawText = targetCell?.text !== undefined ? String(targetCell.text) : "";
          const text =
            targetFormula && !targetRawText.startsWith("=") ? `=${targetFormula}` : targetRawText;
          onActiveCellChangeRef.current(coord, text, targetR, targetC);
          onSelectionStatsChangeRef.current(null);
        });

        // Sparse cells-selected stats scan over populated rows (O(populated), <50ms on 5k x 20)
        s.on("cells-selected", (_cell, range) => {
          const { sri, sci, eri, eci } = range;
          const data = sheetInstance.data;
          const totalRows = data?.rows?.len || 100;
          const totalCols = data?.cols?.len || 26;
          isAllSelectedRef.current =
            sri === 0 && sci === 0 && eri >= totalRows - 1 && eci >= totalCols - 1;
          updateSelectAllBtnVisual();
          selectedRangeRef.current = { sri, sci, eri, eci };

          const startCoord = XLSX.utils.encode_cell({ r: sri, c: sci });
          const endCoord = XLSX.utils.encode_cell({ r: eri, c: eci });
          const rangeCoord = startCoord === endCoord ? startCoord : `${startCoord}:${endCoord}`;

          const activeCell = data?.getCell(sri, sci);
          const activeFormula = activeCell?.formula;
          const activeRawText = activeCell?.text !== undefined ? String(activeCell.text) : "";
          const text =
            activeFormula && !activeRawText.startsWith("=") ? `=${activeFormula}` : activeRawText;
          onActiveCellChangeRef.current(rangeCoord, text, sri, sci);

          const totalSelectedCount = (eri - sri + 1) * (eci - sci + 1);
          if (totalSelectedCount <= 1) {
            onSelectionStatsChangeRef.current(null);
            return;
          }

          const rawRows = data?.rows?._;
          let numericCount = 0;
          let sum = 0;
          let min = Infinity;
          let max = -Infinity;
          const evalCache = getSyncedEvalCache();
          const proxies = s.datas || [];
          const formulaSources = adaptSheetsToFormulaSources(proxies);
          const activeIdx = getActiveSheetIndexFromInstance(s);

          const inspectCell = (cObj: XSpreadsheetCell | undefined) => {
            if (!cObj) return;
            const raw = cObj.text !== undefined && cObj.text !== null ? String(cObj.text) : "";
            if (raw === "") return;
            let num = NaN;
            if (raw.startsWith("=")) {
              const evaluated = evaluateWorkbookFormula(raw, formulaSources, activeIdx, evalCache);
              if (typeof evaluated === "number") num = evaluated;
            } else {
              const parsed = Number(raw);
              if (Number.isFinite(parsed)) num = parsed;
            }
            if (Number.isFinite(num)) {
              numericCount++;
              sum += num;
              if (num < min) min = num;
              if (num > max) max = num;
            }
          };

          if (rawRows && typeof rawRows === "object") {
            for (const rKey of Object.keys(rawRows)) {
              const r = parseInt(rKey, 10);
              if (isNaN(r) || r < sri || r > eri) continue;
              const cells = rawRows[r]?.cells;
              if (!cells) continue;
              for (const cKey of Object.keys(cells)) {
                const c = parseInt(cKey, 10);
                if (isNaN(c) || c < sci || c > eci) continue;
                inspectCell(cells[c]);
              }
            }
          } else {
            for (let r = sri; r <= eri; r++) {
              for (let c = sci; c <= eci; c++) {
                inspectCell(data?.getCell(r, c));
              }
            }
          }

          onSelectionStatsChangeRef.current({
            count: totalSelectedCount,
            numericCount,
            sum,
            avg: numericCount > 0 ? sum / numericCount : 0,
            min: numericCount > 0 ? min : 0,
            max: numericCount > 0 ? max : 0,
          });
        });

        // Cell edited
        s.on("cell-edited", (text, ri, ci) => {
          const cell = sheetInstance.data?.getCell(ri, ci);
          if (cell) {
            if (!text.startsWith("=")) {
              delete cell.formula;
            } else if (!isFormulaSupportedByGrid(text)) {
              cell.formula = text.slice(1);
            } else {
              delete cell.formula;
            }
          }
          frameEvalCacheRef.current.clear();
          activeCellPosRef.current = { r: ri, c: ci };
          onActiveCellChangeRef.current(XLSX.utils.encode_cell({ r: ri, c: ci }), text, ri, ci);
          onSheetDirtyRef.current?.();
        });

        // RAF-batched ResizeObserver (no duplicate window.resize listener)
        let resizeRafId: number | null = null;
        const resizeObserver = new ResizeObserver(() => {
          if (resizeRafId !== null) return;
          resizeRafId = requestAnimationFrame(() => {
            resizeRafId = null;
            updateSelectAllBtnPosition();
            s.sheet?.reload?.();
          });
        });
        resizeObserver.observe(container);

        // Edge-detection auto-scroll with cached overlayer rect during drag
        let isDragging = false;
        let cachedOverlayer: HTMLElement | null = null;
        let cachedRect: DOMRect | null = null;
        let lastClientX = 0;
        let lastClientY = 0;
        let scrollSpeedX = 0;
        let scrollSpeedY = 0;
        let rafId: number | null = null;

        const stopAutoScroll = () => {
          isDragging = false;
          cachedOverlayer = null;
          cachedRect = null;
          scrollSpeedX = 0;
          scrollSpeedY = 0;
          if (rafId !== null) {
            cancelAnimationFrame(rafId);
            rafId = null;
          }
        };

        const autoScrollTick = () => {
          if (!isDragging) return;
          const vs = sheetInstance.verticalScrollbar;
          const hs = sheetInstance.horizontalScrollbar;
          let didScroll = false;

          if (scrollSpeedY !== 0 && vs?.scroll && vs?.move) {
            const { top } = vs.scroll();
            const newTop = Math.max(0, top + scrollSpeedY);
            if (newTop !== top) {
              vs.move({ top: newTop });
              didScroll = true;
            }
          }
          if (scrollSpeedX !== 0 && hs?.scroll && hs?.move) {
            const { left } = hs.scroll();
            const newLeft = Math.max(0, left + scrollSpeedX);
            if (newLeft !== left) {
              hs.move({ left: newLeft });
              didScroll = true;
            }
          }
          if (didScroll && cachedOverlayer) {
            cachedOverlayer.dispatchEvent(
              new MouseEvent("mousemove", {
                bubbles: true,
                cancelable: true,
                clientX: lastClientX,
                clientY: lastClientY,
                buttons: 1,
              }),
            );
          }
          if (isDragging && (scrollSpeedX !== 0 || scrollSpeedY !== 0)) {
            rafId = requestAnimationFrame(autoScrollTick);
          } else {
            rafId = null;
          }
        };

        const handleWindowMouseMove = (e: MouseEvent) => {
          if (!isDragging || e.buttons !== 1) {
            if (isDragging) stopAutoScroll();
            return;
          }
          lastClientX = e.clientX;
          lastClientY = e.clientY;
          const rect = cachedRect;
          if (!rect) return;
          const EDGE = 36;
          scrollSpeedY =
            e.clientY > rect.bottom - EDGE
              ? Math.min(30, Math.max(5, Math.round((e.clientY - (rect.bottom - EDGE)) * 0.6)))
              : e.clientY < rect.top + EDGE
                ? -Math.min(30, Math.max(5, Math.round((rect.top + EDGE - e.clientY) * 0.6)))
                : 0;
          scrollSpeedX =
            e.clientX > rect.right - EDGE
              ? Math.min(35, Math.max(5, Math.round((e.clientX - (rect.right - EDGE)) * 0.6)))
              : e.clientX < rect.left + EDGE
                ? -Math.min(35, Math.max(5, Math.round((rect.left + EDGE - e.clientX) * 0.6)))
                : 0;
          if ((scrollSpeedX !== 0 || scrollSpeedY !== 0) && rafId === null) {
            rafId = requestAnimationFrame(autoScrollTick);
          }
        };

        let isResizingColOrRow = false;

        const handleContainerMouseDown = (e: MouseEvent) => {
          if (e.buttons !== 1) return;
          const target = e.target as HTMLElement | null;
          if (!target || target.closest(".ws-overlay-viewport")) return;
          if (target.closest(".x-spreadsheet-resizer")) {
            isResizingColOrRow = true;
            return;
          }
          if (
            target.closest(".x-spreadsheet-overlayer") ||
            target.closest(".x-spreadsheet-table") ||
            target.classList.contains("x-spreadsheet-selector-corner") ||
            target.closest(".x-spreadsheet-selector")
          ) {
            isDragging = true;
            cachedOverlayer = container.querySelector(
              ".x-spreadsheet-overlayer",
            ) as HTMLElement | null;
            cachedRect = cachedOverlayer?.getBoundingClientRect() ?? null;
            lastClientX = e.clientX;
            lastClientY = e.clientY;
          }
        };

        const handleWindowMouseUp = () => {
          stopAutoScroll();
          if (isResizingColOrRow) {
            isResizingColOrRow = false;
            setOverlayLayoutVersion((v) => v + 1);
          }
        };

        // Deduplicated column border double-click autofit (single dblclick listener)
        const getColumnBorderIndex = (evt: MouseEvent): number | null => {
          const data = sheetInstance.data;
          if (!data) return null;
          const target = evt.target as HTMLElement | null;
          if (target?.closest(".x-spreadsheet-resizer.vertical")) {
            const ci = sheetInstance.colResizer?.cRect?.ci;
            if (typeof ci === "number" && ci >= 0) return ci;
          }
          const overlayer = container.querySelector(
            ".x-spreadsheet-overlayer",
          ) as HTMLElement | null;
          if (overlayer && (target === overlayer || overlayer.contains(target))) {
            const rect = overlayer.getBoundingClientRect();
            const offsetX = evt.clientX - rect.left;
            const offsetY = evt.clientY - rect.top;
            const rh = data.rows?.height || 26;
            if (offsetY >= 0 && offsetY <= rh && data.getCellRectByXY) {
              const cRect = data.getCellRectByXY(offsetX, offsetY);
              if (cRect.ri === -1 && cRect.ci >= 0) {
                if (Math.abs(offsetX - (cRect.left + cRect.width)) <= 7) return cRect.ci;
                if (cRect.ci > 0 && Math.abs(offsetX - cRect.left) <= 5) return cRect.ci - 1;
              }
            }
          }
          return null;
        };

        const handleBorderDblClick = (e: MouseEvent) => {
          if (e.button !== 0) return;
          if (e.target instanceof Element && e.target.closest(".ws-overlay-viewport")) return;
          const colIndex = getColumnBorderIndex(e);
          if (colIndex === null) return;
          if (isAllSelectedRef.current) {
            autofitAllColumns();
          } else {
            autofitColumnIndex(colIndex);
          }
        };

        container.addEventListener("dblclick", handleBorderDblClick, true);
        container.addEventListener("mousedown", handleContainerMouseDown);
        window.addEventListener("mousemove", handleWindowMouseMove);
        window.addEventListener("mouseup", handleWindowMouseUp);

        // Formula Reference Point-and-Click & pixel-deduplicated drag
        let cleanupActiveDrag: (() => void) | null = null;

        const handleFormulaCaptureMouseDown = (e: MouseEvent) => {
          if (e.button !== 0 || document.querySelector("dialog[open]")) return;
          const target = e.target as HTMLElement | null;
          if (target?.closest(".ws-overlay-viewport")) return;
          const data = sheetInstance.data;
          if (!data || !editor) return;
          const editorEl = container.querySelector(".x-spreadsheet-editor") as HTMLElement | null;
          const isEditorVisible = Boolean(editorEl && editorEl.style.display !== "none");
          if (editorEl && editorEl.contains(e.target as Node)) return;
          if (
            target?.closest(
              ".x-spreadsheet-toolbar, .x-spreadsheet-bottombar, .x-spreadsheet-scrollbar, .x-spreadsheet-resizer",
            )
          ) {
            return;
          }
          const session = formulaRefSessionRef.current;
          const currentText = editor.inputText || "";
          const isEditingFormula =
            (isEditorVisible && currentText.startsWith("=")) || session.isActive;
          if (!isEditingFormula) return;
          if (!isFormulaAwaitingOperand(currentText) && !session.hasActiveToken) return;

          const overlayer = container.querySelector(
            ".x-spreadsheet-overlayer",
          ) as HTMLElement | null;
          if (!overlayer || !data.getCellRectByXY) return;
          const rect = overlayer.getBoundingClientRect();
          const offsetX = e.clientX - rect.left;
          const offsetY = e.clientY - rect.top;
          if (offsetY <= (data.rows?.height || 26) || offsetX <= (data.cols?.indexWidth || 60))
            return;
          const cellRect = data.getCellRectByXY(offsetX, offsetY);
          const { ri, ci } = cellRect;
          if (ri < 0 || ci < 0 || (ri === session.targetR && ci === session.targetC)) return;

          e.preventDefault();
          e.stopPropagation();
          e.stopImmediatePropagation();

          if (!isEditorVisible && data.getRect && sheetInstance.getTableOffset) {
            const sOffset = data.getRect({
              sri: session.targetR,
              sci: session.targetC,
              eri: session.targetR,
              eci: session.targetC,
            });
            const tOffset = sheetInstance.getTableOffset();
            editor.setOffset?.(sOffset, sOffset.top > tOffset.height / 2 ? "bottom" : "top");
            const cell = data.getCell(session.targetR, session.targetC) || data.getSelectedCell?.();
            editor.setCell?.(cell, data.getSelectedValidator?.());
          }

          const merge = data.merges?.getFirstIncludes?.(ri, ci);
          const sri = merge ? merge.sri : ri;
          const sci = merge ? merge.sci : ci;
          const eri = merge ? merge.eri : ri;
          const eci = merge ? merge.eci : ci;
          const targetCoord = XLSX.utils.encode_cell({ r: session.targetR, c: session.targetC });

          if (!session.hasActiveToken) session.baseText = currentText;
          const refCoord =
            sri === eri && sci === eci
              ? XLSX.utils.encode_cell({ r: sri, c: sci })
              : `${XLSX.utils.encode_cell({ r: sri, c: sci })}:${XLSX.utils.encode_cell({ r: eri, c: eci })}`;
          const newFormula = session.baseText + refCoord;
          editor.setText?.(newFormula);
          session.hasActiveToken = true;
          session.refRange = { sri, sci, eri, eci };
          session.dragAnchor = { ri, ci };
          session.isDraggingRange = true;
          updateRefHighlight(session.refRange);
          onActiveCellChangeRef.current(targetCoord, newFormula, session.targetR, session.targetC);

          let lastRi = ri;
          let lastCi = ci;

          const handleDragMouseMove = (moveEvt: MouseEvent) => {
            if (!session.isDraggingRange || moveEvt.buttons !== 1) {
              handleDragMouseUp();
              return;
            }
            const curRect = data.getCellRectByXY?.(
              moveEvt.clientX - rect.left,
              moveEvt.clientY - rect.top,
            );
            if (!curRect || curRect.ri < 0 || curRect.ci < 0) return;
            if (curRect.ri === lastRi && curRect.ci === lastCi) return;
            lastRi = curRect.ri;
            lastCi = curRect.ci;

            const anchor = session.dragAnchor;
            if (!anchor) return;
            const curSri = Math.min(anchor.ri, curRect.ri);
            const curSci = Math.min(anchor.ci, curRect.ci);
            const curEri = Math.max(anchor.ri, curRect.ri);
            const curEci = Math.max(anchor.ci, curRect.ci);
            const rangeCoord =
              curSri === curEri && curSci === curEci
                ? XLSX.utils.encode_cell({ r: curSri, c: curSci })
                : `${XLSX.utils.encode_cell({ r: curSri, c: curSci })}:${XLSX.utils.encode_cell({ r: curEri, c: curEci })}`;
            const updatedFormula = session.baseText + rangeCoord;
            editor.setText?.(updatedFormula);
            session.refRange = { sri: curSri, sci: curSci, eri: curEri, eci: curEci };
            updateRefHighlight(session.refRange);
            onActiveCellChangeRef.current(
              targetCoord,
              updatedFormula,
              session.targetR,
              session.targetC,
            );
          };

          const handleDragMouseUp = () => {
            session.isDraggingRange = false;
            window.removeEventListener("mousemove", handleDragMouseMove, true);
            window.removeEventListener("mouseup", handleDragMouseUp, true);
            cleanupActiveDrag = null;
            editor.textEl?.el?.focus();
          };

          cleanupActiveDrag = handleDragMouseUp;
          window.addEventListener("mousemove", handleDragMouseMove, true);
          window.addEventListener("mouseup", handleDragMouseUp, true);
        };

        const handleFormulaKeyDownCapture = (e: KeyboardEvent) => {
          if (e.isComposing || document.querySelector("dialog[open]")) return;
          const editorEl = container.querySelector(".x-spreadsheet-editor") as HTMLElement | null;
          if (!editorEl || editorEl.style.display === "none" || !editor) return;
          const currentText = editor.inputText || "";
          const session = formulaRefSessionRef.current;

          if ((e.key === "Enter" || e.key === "Tab") && !e.ctrlKey && !e.altKey && !e.metaKey) {
            if (currentText.startsWith("=")) {
              const closed = autoCloseParentheses(currentText);
              if (closed !== currentText) editor.setText?.(closed);
              hideRefHighlight();
              session.isActive = false;
              session.hasActiveToken = false;
              session.refRange = null;
            }
          } else if (e.key === "Escape") {
            e.preventDefault();
            e.stopPropagation();
            hideRefHighlight();
            session.isActive = false;
            session.hasActiveToken = false;
            session.refRange = null;
            editor.setText?.(session.originalText);
            editor.clear?.();
            sheetInstance.table?.render?.();
          }
        };

        const handleGridKeyDown = (e: KeyboardEvent) => {
          if (
            e.key !== "Enter" ||
            e.shiftKey ||
            e.ctrlKey ||
            e.altKey ||
            e.metaKey ||
            e.isComposing ||
            document.querySelector("dialog[open]")
          ) {
            return;
          }
          const activeEl = document.activeElement;
          if (
            (activeEl instanceof Element && activeEl.closest(".ws-overlay-viewport")) ||
            (e.target instanceof Element && e.target.closest(".ws-overlay-viewport"))
          ) {
            return;
          }
          const isInsideGrid = container.contains(activeEl) || activeEl === document.body;
          if (!isInsideGrid && !sheetInstance.focusing) return;
          if (activeEl && (activeEl.tagName === "INPUT" || activeEl.tagName === "TEXTAREA")) {
            if (!container.contains(activeEl)) return;
          }
          const editorEl = container.querySelector(".x-spreadsheet-editor") as HTMLElement | null;
          if (editorEl && editorEl.style.display !== "none") return;

          e.preventDefault();
          e.stopPropagation();

          const data = sheetInstance.data;
          if (
            !editor ||
            !data?.selector ||
            !data.getSelectedRect ||
            !sheetInstance.getTableOffset
          ) {
            return;
          }
          const { ri, ci } = data.selector;
          const merge = data.merges?.getFirstIncludes?.(ri, ci);
          const targetR = merge ? merge.sri : ri;
          const targetC = merge ? merge.sci : ci;
          if (merge && (data.selector.ri !== targetR || data.selector.ci !== targetC)) {
            data.selector.setIndexes?.(targetR, targetC);
            if (sheetInstance.selector) sheetInstance.selector.indexes = [targetR, targetC];
          }
          const sOffset = data.getSelectedRect();
          const tOffset = sheetInstance.getTableOffset();
          editor.setOffset?.(sOffset, sOffset.top > tOffset.height / 2 ? "bottom" : "top");
          const cell = data.getCell(targetR, targetC) || data.getSelectedCell?.();
          editor.setCell?.(cell, data.getSelectedValidator?.());
          sheetInstance.clearClipboard?.();
        };

        container.addEventListener("mousedown", handleFormulaCaptureMouseDown, true);
        window.addEventListener("keydown", handleFormulaKeyDownCapture, true);
        window.addEventListener("keydown", handleGridKeyDown, true);

        // Observe devicePixelRatio changes when moving across 1x/2x displays
        let dprMedia: MediaQueryList | null = null;
        const handleDprChange = () => {
          if (cancelled) return;
          s.sheet?.reload?.();
          watchDpr();
        };
        const watchDpr = () => {
          if (typeof window.matchMedia !== "function") return;
          dprMedia?.removeEventListener("change", handleDprChange);
          dprMedia = window.matchMedia(`(resolution: ${window.devicePixelRatio}dppx)`);
          dprMedia.addEventListener("change", handleDprChange, { once: true });
        };
        watchDpr();

        return () => {
          cancelled = true;
          dprMedia?.removeEventListener("change", handleDprChange);
          cleanupActiveDrag?.();
          stopAutoScroll();
          uninstallFormulaHook();
          hooks?.setCellImageRenderer(null);
          hooks?.setFonts?.(null);
          hooks?.setOnFontSelect?.(null);
          hooks?.setAutofillHandler?.(null);
          hooks?.setOnCornerDoubleClick?.(null);
          if (typeof document !== "undefined" && document.fonts) {
            document.fonts.removeEventListener("loadingdone", handleFontsLoadingDone);
          }
          imageCache.dispose();
          imageCacheRef.current = null;
          setOverlayPortalEl(null);
          setOverlayDataProxy(null);
          window.removeEventListener("keydown", handleFormulaKeyDownCapture, true);
          container.removeEventListener("mousedown", handleFormulaCaptureMouseDown, true);
          editor?.textEl?.el?.removeEventListener("input", handleEditorTextareaInput);
          if (refHighlightEl.parentNode) refHighlightEl.parentNode.removeChild(refHighlightEl);
          window.removeEventListener("keydown", handleGridKeyDown, true);
          container.removeEventListener("dblclick", handleBorderDblClick, true);
          container.removeEventListener("mousedown", handleContainerMouseDown);
          window.removeEventListener("mousemove", handleWindowMouseMove);
          window.removeEventListener("mouseup", handleWindowMouseUp);
          resizeObserver.disconnect();
          if (resizeRafId !== null) cancelAnimationFrame(resizeRafId);
          container.innerHTML = "";
          spreadsheetInstanceRef.current = null;
        };
      }, []);

      return (
        <div
          className="relative flex flex-1 flex-col overflow-hidden bg-paper"
          style={{ minHeight: 0 }}
        >
          <div
            ref={containerRef}
            id="spreadsheet-grid"
            role="application"
            aria-label="Spreadsheet grid"
            tabIndex={-1}
            className="w-full flex-1 overflow-hidden relative bg-paper"
            style={{ minHeight: 0 }}
          />
          <SheetOverlayLayer
            portalContainer={overlayPortalEl}
            dataProxy={overlayDataProxy}
            sheetName={activeSheetNameState}
            assets={assets ?? createEmptyWorkbookAssets()}
            selectedId={selectedOverlayId}
            onSelectId={setSelectedOverlayId}
            onUpdateOverlays={handleUpdateOverlays}
            onConvertImageToCell={handleConvertImageToCell}
            onAnnounce={onAnnounce}
            scrollSyncRef={overlayScrollSyncRef}
            layoutVersion={overlayLayoutVersion}
          />
        </div>
      );
    },
  ),
);

SpreadsheetGrid.displayName = "SpreadsheetGrid";
