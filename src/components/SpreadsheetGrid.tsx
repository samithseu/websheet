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
} from "../utils/spreadsheetConverter";
import type { FormulaBarEditState, FormulaNavKeyEvent, SelectionStats } from "./FormulaBar";
import { FormulaAssistPopover } from "./FormulaAssistPopover";
import {
  getSpreadsheetFactory,
  getXSpreadsheetHooks,
  type CanvasThemePalette,
  type ClosedSheetSnapshot,
  type FormulaCanvasHighlight,
  type XSpreadsheetCell,
  type XSpreadsheetData,
  type XSpreadsheetDataProxy,
  type XSpreadsheetEditorInternal,
  type XSpreadsheetInstance,
  type XSpreadsheetSheetInternal,
} from "../types/spreadsheet";
import {
  getFormulaRefPalette,
  resolveAdaptiveBorderColor,
  resolveAdaptiveCanvasColors,
} from "../utils/theme";
import type { FormulaCatalogEntry } from "../utils/formulaCatalog";
import {
  cycleReferenceAbsoluteMode,
  findRefTokenAtCaret,
  getActiveFormulaCall,
  getFormulaAutocompleteContext,
  isCaretAwaitingFormulaOperand,
  replaceFormulaRangeAtCaret,
  tokenizeFormulaForHighlight,
  type ActiveFormulaCall,
  type FormulaAutocompleteContext,
  type FormulaHighlightToken,
} from "../utils/formulaEditorHelper";
import {
  computeCurrentDataRegion,
  computeJumpTarget,
  computeLastUsedCell,
  computeNextCellInSelection,
  computePageJump,
  formatSelectionRef,
  parseNameBoxInput,
  type GridSheetLike,
  type NavDirection,
  type PageDirection,
} from "../utils/gridNavigation";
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
  setFormulaBarEditingState: (state: FormulaBarEditState | null) => void;
  handleFormulaBarNavKey: (e: FormulaNavKeyEvent) => { text: string; caretPos: number } | null;
  cancelActiveFormulaEdit: () => void;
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
  onFormulaBarPatch?: (text: string, caretPos: number) => void;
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
        onFormulaBarPatch,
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
      const [cellAssistState, setCellAssistState] = useState<{
        anchorRect: { left: number; top: number; bottom: number; width: number } | null;
        autocomplete: FormulaAutocompleteContext | null;
        activeCall: ActiveFormulaCall | null;
        activeSuggestionIndex: number;
        isTooltipDismissed: boolean;
      }>({
        anchorRect: null,
        autocomplete: null,
        activeCall: null,
        activeSuggestionIndex: 0,
        isTooltipDismissed: false,
      });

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
      const onFormulaBarPatchRef = useRef(onFormulaBarPatch);
      const onPrintRequestRef = useRef(onPrintRequest);
      const onAllSheetsDeletedRef = useRef(onAllSheetsDeleted);
      const onAssetsChangeRef = useRef(onAssetsChange);
      const onAnnounceRef = useRef(onAnnounce);
      const suppressAddSheetRef = useRef(false);
      const syncActiveSheetNameRef = useRef<() => void>(() => {});

      const handleSelectAllRef = useRef<() => void>(() => {});
      const autofitColumnRef = useRef<(colIndex: number) => void>(() => {});
      const autofitAllColumnsRef = useRef<() => void>(() => {});
      const jumpToCellCoordRef = useRef<(coord: string) => boolean>(() => false);
      const setFormulaBarEditStateRef = useRef<(state: FormulaBarEditState | null) => void>(
        () => {},
      );
      const handleFormulaBarNavKeyRef = useRef<
        (e: FormulaNavKeyEvent) => { text: string; caretPos: number } | null
      >(() => null);
      const cancelActiveFormulaEditRef = useRef<() => void>(() => {});
      const selectCellSuggestionRef = useRef<(entry: FormulaCatalogEntry) => void>(() => {});
      const activeFormulaHighlightsRef = useRef<FormulaCanvasHighlight[]>([]);
      const formulaBarEditRef = useRef<FormulaBarEditState | null>(null);
      const cellAssistSuggestionIdxRef = useRef(0);
      const cellTooltipDismissedRef = useRef(false);

      interface FormulaRefSession {
        isActive: boolean;
        source: "bar" | "cell";
        mode: "point" | "edit";
        targetR: number;
        targetC: number;
        baseText: string;
        tokenStart: number;
        tokenEnd: number;
        hasActiveToken: boolean;
        refRange: CellRange | null;
        refHeaderKind: "cell" | "row" | "col";
        dragAnchor: { ri: number; ci: number } | null;
        isDraggingRange: boolean;
        originalText: string;
      }

      const formulaRefSessionRef = useRef<FormulaRefSession>({
        isActive: false,
        source: "cell",
        mode: "point",
        targetR: 0,
        targetC: 0,
        baseText: "",
        tokenStart: 0,
        tokenEnd: 0,
        hasActiveToken: false,
        refRange: null,
        refHeaderKind: "cell",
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
        onFormulaBarPatchRef.current = onFormulaBarPatch;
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
        setFormulaBarEditingState: (state: FormulaBarEditState | null) =>
          setFormulaBarEditStateRef.current(state),
        handleFormulaBarNavKey: (e: FormulaNavKeyEvent) => handleFormulaBarNavKeyRef.current(e),
        cancelActiveFormulaEdit: () => cancelActiveFormulaEditRef.current(),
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
        hooks?.setCellColorResolver?.(resolveAdaptiveCanvasColors);
        hooks?.setBorderColorResolver?.(resolveAdaptiveBorderColor);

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

        const tokenToClass = (tok: FormulaHighlightToken): string => {
          switch (tok.kind) {
            case "eq":
              return "ws-syn-eq";
            case "fn":
              return "ws-syn-fn";
            case "ref":
              return `ws-ref-${tok.refColorIndex ?? 0}`;
            case "string":
              return "ws-syn-str";
            case "number":
              return "ws-syn-num";
            case "bool":
              return "ws-syn-bool";
            case "op":
              return "ws-syn-op";
            case "comma":
              return "ws-syn-comma";
            case "error":
              return "ws-syn-err";
            case "paren":
              if (tok.parenMatch === "matched") return "ws-syn-paren-matched";
              if (tok.parenMatch === "unmatched") return "ws-syn-paren-unmatched";
              return "ws-syn-op";
            default:
              return "";
          }
        };

        // Canvas-drawn multi-reference formula highlights clipped cleanly per unfrozen/frozen pane
        const updateFormulaHighlightsFromText = (text: string, caretPos?: number) => {
          if (!text.startsWith("=")) {
            activeFormulaHighlightsRef.current = [];
            return;
          }
          const { references } = tokenizeFormulaForHighlight(text, caretPos);
          const activeSheetName = (s.sheet?.data?.name || "Sheet1").toUpperCase();
          const session = formulaRefSessionRef.current;
          const next: FormulaCanvasHighlight[] = [];
          for (const ref of references) {
            if (ref.sheetName && ref.sheetName.toUpperCase() !== activeSheetName) continue;
            next.push({
              sri: ref.range.sri,
              sci: ref.range.sci,
              eri: ref.range.eri,
              eci: ref.range.eci,
              colorIndex: ref.colorIndex,
              isActive:
                session.hasActiveToken &&
                ref.start === session.tokenStart &&
                ref.end === session.tokenEnd,
              isFullRow: ref.range.isFullRow,
              isFullCol: ref.range.isFullCol,
            });
          }
          activeFormulaHighlightsRef.current = next;
        };

        const clearFormulaHighlights = () => {
          activeFormulaHighlightsRef.current = [];
        };

        hooks?.setOnRenderFormulaHighlights?.(
          (draw, data, viewRange, fw, fh, tx, ty, sx, sy, freezeRow, freezeCol) => {
            const list = activeFormulaHighlightsRef.current;
            if (list.length === 0) return;
            const rowTop = data.__wsRowTop;
            const colLeft = data.__wsColLeft;
            if (!rowTop || !colLeft) return;

            const dpr = window.devicePixelRatio || 1;
            const ctx = draw.ctx;
            const maxRow = Math.max(0, (data.rows?.len ?? 100) - 1);
            const maxCol = Math.max(0, (data.cols?.len ?? 26) - 1);
            const vw = data.viewWidth?.() ?? 0;
            const vh = data.viewHeight?.() ?? 0;
            const themeMode = hooks?.canvasTheme?.mode ?? "light";
            const palette = getFormulaRefPalette(themeMode);

            const sumRowsY = (idx: number): number => {
              const clamped = Math.max(0, Math.min(idx, maxRow + 1));
              if (clamped < rowTop.length) return rowTop[clamped];
              const lastIdx = rowTop.length - 1;
              return rowTop[lastIdx] + (clamped - lastIdx) * (data.rows?.height ?? 25);
            };
            const sumColsX = (idx: number): number => {
              const clamped = Math.max(0, Math.min(idx, maxCol + 1));
              if (clamped < colLeft.length) return colLeft[clamped];
              const lastIdx = colLeft.length - 1;
              return colLeft[lastIdx] + (clamped - lastIdx) * 100;
            };

            const panes: Array<{
              clipX: number;
              clipY: number;
              clipW: number;
              clipH: number;
              offsetX: number;
              offsetY: number;
            }> = [
              {
                clipX: fw + tx,
                clipY: fh + ty,
                clipW: Math.max(0, vw - fw - tx),
                clipH: Math.max(0, vh - fh - ty),
                offsetX: -sx,
                offsetY: -sy,
              },
            ];
            if (freezeRow > 0) {
              panes.push({
                clipX: fw + tx,
                clipY: fh,
                clipW: Math.max(0, vw - fw - tx),
                clipH: Math.max(0, ty),
                offsetX: -sx,
                offsetY: 0,
              });
            }
            if (freezeCol > 0) {
              panes.push({
                clipX: fw,
                clipY: fh + ty,
                clipW: Math.max(0, tx),
                clipH: Math.max(0, vh - fh - ty),
                offsetX: 0,
                offsetY: -sy,
              });
            }
            if (freezeRow > 0 && freezeCol > 0) {
              panes.push({
                clipX: fw,
                clipY: fh,
                clipW: Math.max(0, tx),
                clipH: Math.max(0, ty),
                offsetX: 0,
                offsetY: 0,
              });
            }

            // Avoid unused param warning
            void viewRange;

            for (const pane of panes) {
              if (pane.clipW <= 0 || pane.clipH <= 0) continue;
              ctx.save();
              ctx.beginPath();
              ctx.rect(pane.clipX * dpr, pane.clipY * dpr, pane.clipW * dpr, pane.clipH * dpr);
              ctx.clip();

              for (const hl of list) {
                const sri = Math.max(0, Math.min(hl.sri, maxRow));
                const eri = Math.max(sri, Math.min(hl.eri, maxRow));
                const sci = Math.max(0, Math.min(hl.sci, maxCol));
                const eci = Math.max(sci, Math.min(hl.eci, maxCol));

                const rx = fw + pane.offsetX + sumColsX(sci);
                const ry = fh + pane.offsetY + sumRowsY(sri);
                const rw = Math.max(2, sumColsX(eci + 1) - sumColsX(sci));
                const rh = Math.max(2, sumRowsY(eri + 1) - sumRowsY(sri));

                const pair = palette[hl.colorIndex % palette.length];
                ctx.fillStyle = pair.fill;
                ctx.fillRect(rx * dpr, ry * dpr, rw * dpr, rh * dpr);
                ctx.strokeStyle = pair.stroke;
                ctx.lineWidth = (hl.isActive ? 2 : 1.5) * dpr;
                ctx.setLineDash(hl.isActive ? [5 * dpr, 3 * dpr] : []);
                ctx.strokeRect(
                  rx * dpr + 0.5,
                  ry * dpr + 0.5,
                  Math.max(1, rw * dpr - 1),
                  Math.max(1, rh * dpr - 1),
                );
              }
              ctx.restore();
            }
          },
        );

        // Reset per-frame formula cache on every table.render() & bump overlay scrollVersion if scrolled
        let lastScrollX = -1;
        let lastScrollY = -1;
        const sheetInstance = s.sheet as unknown as {
          table?: { render: () => void };
          print?: { preview?: () => void };
          editor?: XSpreadsheetEditorInternal & {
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
            moveIndexes?: [number, number];
            range?: CellRange & {
              set?: (sri: number, sci: number, eri: number, eci: number) => void;
            };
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

        // Wrap editor.setCell & clear for formula session tracking + syntax mirror + assist popover
        const editor = sheetInstance.editor;
        const editorAreaEl = container.querySelector(
          ".x-spreadsheet-editor-area",
        ) as HTMLElement | null;
        const syntaxMirrorEl = document.createElement("div");
        syntaxMirrorEl.className = "ws-editor-syntax-mirror";
        syntaxMirrorEl.setAttribute("aria-hidden", "true");
        syntaxMirrorEl.style.display = "none";
        if (editorAreaEl) {
          editorAreaEl.insertBefore(syntaxMirrorEl, editorAreaEl.firstChild);
        }

        const hideCellAssist = () => {
          setCellAssistState((prev) =>
            prev.anchorRect === null
              ? prev
              : { ...prev, anchorRect: null, autocomplete: null, activeCall: null },
          );
        };

        const renderEditorSyntaxMirror = (text: string, caretPos: number) => {
          const isFormula = text.startsWith("=");
          if (!editorAreaEl) return;
          if (!isFormula) {
            editorAreaEl.classList.remove("ws-editor--formula");
            syntaxMirrorEl.style.display = "none";
            syntaxMirrorEl.replaceChildren();
            return;
          }
          editorAreaEl.classList.add("ws-editor--formula");
          syntaxMirrorEl.style.display = "block";
          if (editor?.textEl?.el) {
            editor.textEl.el.style.fontFamily = "";
            syntaxMirrorEl.scrollTop = editor.textEl.el.scrollTop;
            syntaxMirrorEl.scrollLeft = editor.textEl.el.scrollLeft;
          }
          const { tokens } = tokenizeFormulaForHighlight(text, caretPos);
          const frag = document.createDocumentFragment();
          for (const tok of tokens) {
            const span = document.createElement("span");
            const cls = tokenToClass(tok);
            if (cls) span.className = cls;
            span.textContent = tok.text;
            frag.appendChild(span);
          }
          syntaxMirrorEl.replaceChildren(frag);
        };

        const syncCellAssist = (text: string, caretPos: number) => {
          const ta = editor?.textEl?.el;
          if (!ta || !text.startsWith("=")) {
            hideCellAssist();
            return;
          }
          const r = ta.getBoundingClientRect();
          const autocomplete = getFormulaAutocompleteContext(text, caretPos);
          const activeCall = getActiveFormulaCall(text, caretPos);
          setCellAssistState({
            anchorRect: { left: r.left, top: r.top, bottom: r.bottom, width: r.width },
            autocomplete,
            activeCall,
            activeSuggestionIndex: cellAssistSuggestionIdxRef.current,
            isTooltipDismissed: cellTooltipDismissedRef.current,
          });
        };

        selectCellSuggestionRef.current = (entry: FormulaCatalogEntry) => {
          if (!editor?.textEl?.el) return;
          const ta = editor.textEl.el;
          const text = editor.inputText ?? ta.value;
          const caret = ta.selectionStart ?? text.length;
          const ctx = getFormulaAutocompleteContext(text, caret);
          if (!ctx) return;
          const insertion = entry.params.length === 0 ? `${entry.name}()` : `${entry.name}(`;
          const nextText = text.slice(0, ctx.replaceStart) + insertion + text.slice(ctx.replaceEnd);
          const nextCaret = ctx.replaceStart + insertion.length;
          cellAssistSuggestionIdxRef.current = 0;
          cellTooltipDismissedRef.current = false;
          formulaRefSessionRef.current.mode = "point";
          editor.inputText = nextText;
          ta.value = nextText;
          ta.setSelectionRange(nextCaret, nextCaret);
          editor.textlineEl?.html?.(nextText);
          renderEditorSyntaxMirror(nextText, nextCaret);
          updateFormulaHighlightsFromText(nextText, nextCaret);
          syncCellAssist(nextText, nextCaret);
          sheetInstance.table?.render?.();
          ta.focus();
        };

        const scrollCellIntoView = (ri: number, ci: number) => {
          const data = sheetInstance.data;
          if (!data || !data.getRect || !sheetInstance.getTableOffset) return;
          const vs = sheetInstance.verticalScrollbar;
          const hs = sheetInstance.horizontalScrollbar;
          const tOff = sheetInstance.getTableOffset();
          const fw = data.cols?.indexWidth ?? 60;
          const fh = data.rows?.height ?? 26;
          const tx = data.freezeTotalWidth?.() ?? 0;
          const ty = data.freezeTotalHeight?.() ?? 0;
          const [freezeR, freezeC] = data.freeze ?? [0, 0];
          const maxR = Math.max(0, (data.rows?.len ?? 100) - 1);
          const maxC = Math.max(0, (data.cols?.len ?? 26) - 1);
          const r = Math.max(0, Math.min(ri, maxR));
          const c = Math.max(0, Math.min(ci, maxC));

          if (r >= freezeR && vs?.scroll && vs?.move) {
            const cellTop = data.rows?.sumHeight?.(0, r) ?? r * 25;
            const cellH = data.rows?.getHeight?.(r) ?? 25;
            const cellBottom = cellTop + cellH;
            const curScrollY = vs.scroll().top;
            const viewH = Math.max(25, tOff.height - fh - ty);
            if (cellTop < curScrollY) {
              vs.move({ top: Math.max(0, cellTop) });
            } else if (cellBottom > curScrollY + viewH) {
              vs.move({ top: Math.max(0, cellBottom - viewH) });
            }
          }
          if (c >= freezeC && hs?.scroll && hs?.move) {
            const cellLeft = data.cols?.sumWidth?.(0, c) ?? c * 100;
            const cellW = data.cols?.getWidth?.(c) ?? 100;
            const cellRight = cellLeft + cellW;
            const curScrollX = hs.scroll().left;
            const viewW = Math.max(40, tOff.width - fw - tx);
            if (cellLeft < curScrollX) {
              hs.move({ left: Math.max(0, cellLeft) });
            } else if (cellRight > curScrollX + viewW) {
              hs.move({ left: Math.max(0, cellRight - viewW) });
            }
          }
        };

        const openEditorAtActiveCell = (data: XSpreadsheetDataProxy, initialText?: string) => {
          if (!editor || !data.selector || !data.getRect || !sheetInstance.getTableOffset) return;
          const { ri, ci } = data.selector;
          const merge = data.merges?.getFirstIncludes?.(ri, ci);
          const targetR = merge ? merge.sri : ri;
          const targetC = merge ? merge.sci : ci;
          if (merge && (data.selector.ri !== targetR || data.selector.ci !== targetC)) {
            data.selector.setIndexes?.(targetR, targetC);
            if (sheetInstance.selector) sheetInstance.selector.indexes = [targetR, targetC];
          }
          const rect = data.getRect(
            merge ?? { sri: targetR, sci: targetC, eri: targetR, eci: targetC },
          );
          const tOff = sheetInstance.getTableOffset();
          editor.setOffset?.(rect, rect.top > tOff.height / 2 ? "bottom" : "top");
          const cell = data.getCell(targetR, targetC) || null;
          const originalText = cell?.text !== undefined ? String(cell.text) : "";
          editor.setCell?.(cell, data.getSelectedValidator?.());
          if (initialText !== undefined) {
            formulaRefSessionRef.current.originalText = originalText;
            formulaRefSessionRef.current.targetR = targetR;
            formulaRefSessionRef.current.targetC = targetC;
            formulaRefSessionRef.current.isActive = initialText.startsWith("=");
            formulaRefSessionRef.current.mode = "point";
            formulaRefSessionRef.current.source = "cell";
            editor.inputText = initialText;
            if (editor.textEl?.el) {
              editor.textEl.el.value = initialText;
              editor.textEl.el.focus();
              editor.textEl.el.setSelectionRange(initialText.length, initialText.length);
            }
            editor.textlineEl?.html?.(initialText);
            renderEditorSyntaxMirror(initialText, initialText.length);
            updateFormulaHighlightsFromText(initialText, initialText.length);
            syncCellAssist(initialText, initialText.length);
          }
          sheetInstance.clearClipboard?.();
        };

        const applyRangeRefToSession = (
          sri: number,
          sci: number,
          eri: number,
          eci: number,
          headerKind: "cell" | "row" | "col",
        ): { text: string; caretPos: number } | null => {
          const session = formulaRefSessionRef.current;
          const refText = formatSelectionRef({ sri, sci, eri, eci }, headerKind);
          const sourceText =
            session.source === "bar"
              ? (formulaBarEditRef.current?.text ?? session.baseText)
              : (editor?.inputText ?? editor?.textEl?.el?.value ?? session.baseText);
          const rStart = session.hasActiveToken
            ? session.tokenStart
            : session.source === "bar"
              ? (formulaBarEditRef.current?.caretStart ?? sourceText.length)
              : (editor?.textEl?.el?.selectionStart ?? sourceText.length);
          const rEnd = session.hasActiveToken
            ? session.tokenEnd
            : session.source === "bar"
              ? (formulaBarEditRef.current?.caretEnd ?? rStart)
              : (editor?.textEl?.el?.selectionEnd ?? rStart);

          const spliced = replaceFormulaRangeAtCaret(sourceText, rStart, rEnd, refText);
          session.hasActiveToken = true;
          session.tokenStart = spliced.tokenStart;
          session.tokenEnd = spliced.tokenEnd;
          session.refRange = { sri, sci, eri, eci };
          session.refHeaderKind = headerKind;
          session.baseText = spliced.text;

          if (session.source === "bar") {
            formulaBarEditRef.current = {
              isFocused: true,
              text: spliced.text,
              caretStart: spliced.caretPos,
              caretEnd: spliced.caretPos,
            };
            updateFormulaHighlightsFromText(spliced.text, spliced.caretPos);
            sheetInstance.table?.render?.();
            onFormulaBarPatchRef.current?.(spliced.text, spliced.caretPos);
          } else if (editor?.textEl?.el) {
            const ta = editor.textEl.el;
            editor.inputText = spliced.text;
            ta.value = spliced.text;
            ta.setSelectionRange(spliced.caretPos, spliced.caretPos);
            editor.textlineEl?.html?.(spliced.text);
            renderEditorSyntaxMirror(spliced.text, spliced.caretPos);
            updateFormulaHighlightsFromText(spliced.text, spliced.caretPos);
            syncCellAssist(spliced.text, spliced.caretPos);
            sheetInstance.table?.render?.();
            const targetCoord = XLSX.utils.encode_cell({ r: session.targetR, c: session.targetC });
            onActiveCellChangeRef.current(
              targetCoord,
              spliced.text,
              session.targetR,
              session.targetC,
            );
          }
          return { text: spliced.text, caretPos: spliced.caretPos };
        };

        const computeFormulaNavStep = (
          e: FormulaNavKeyEvent,
        ): { text: string; caretPos: number } | null => {
          const data = sheetInstance.data;
          if (!data) return null;
          const sheetLike = data as unknown as GridSheetLike;
          const maxR = Math.max(0, (data.rows?.len ?? 100) - 1);
          const maxC = Math.max(0, (data.cols?.len ?? 26) - 1);
          const session = formulaRefSessionRef.current;
          const isCmdOrCtrl = e.ctrlKey || e.metaKey;

          // Seed anchor from existing refRange or target cell
          let curRange = session.refRange;
          let anchor = session.dragAnchor ?? { ri: session.targetR, ci: session.targetC };
          let head = curRange
            ? {
                ri: curRange.sri === anchor.ri ? curRange.eri : curRange.sri,
                ci: curRange.sci === anchor.ci ? curRange.eci : curRange.sci,
              }
            : { ri: session.targetR, ci: session.targetC };
          let headerKind: "cell" | "row" | "col" = session.refHeaderKind;

          if (e.key === " " && (isCmdOrCtrl || e.shiftKey)) {
            if (!curRange) {
              curRange = {
                sri: session.targetR,
                sci: session.targetC,
                eri: session.targetR,
                eci: session.targetC,
              };
            }
            if (isCmdOrCtrl && !e.shiftKey) {
              return applyRangeRefToSession(0, curRange.sci, maxR, curRange.eci, "col");
            }
            if (e.shiftKey && !isCmdOrCtrl) {
              return applyRangeRefToSession(curRange.sri, 0, curRange.eri, maxC, "row");
            }
            return null;
          }

          let next = { ri: head.ri, ci: head.ci };
          if (
            e.key === "ArrowUp" ||
            e.key === "ArrowDown" ||
            e.key === "ArrowLeft" ||
            e.key === "ArrowRight"
          ) {
            const dir: NavDirection =
              e.key === "ArrowUp"
                ? "up"
                : e.key === "ArrowDown"
                  ? "down"
                  : e.key === "ArrowLeft"
                    ? "left"
                    : "right";
            if (isCmdOrCtrl) {
              next = computeJumpTarget(sheetLike, head.ri, head.ci, dir);
            } else {
              next = {
                ri: Math.max(
                  0,
                  Math.min(maxR, head.ri + (dir === "down" ? 1 : dir === "up" ? -1 : 0)),
                ),
                ci: Math.max(
                  0,
                  Math.min(maxC, head.ci + (dir === "right" ? 1 : dir === "left" ? -1 : 0)),
                ),
              };
            }
          } else if (e.key === "Home") {
            next = isCmdOrCtrl ? { ri: 0, ci: 0 } : { ri: head.ri, ci: 0 };
          } else if (e.key === "End" && isCmdOrCtrl) {
            next = computeLastUsedCell(sheetLike);
          } else if (e.key === "PageUp" || e.key === "PageDown") {
            const pDir: PageDirection = e.altKey
              ? e.key === "PageUp"
                ? "pageLeft"
                : "pageRight"
              : e.key === "PageUp"
                ? "pageUp"
                : "pageDown";
            const tOff = sheetInstance.getTableOffset?.() ?? { width: 800, height: 500 };
            next = computePageJump(
              sheetLike,
              head.ri,
              head.ci,
              e.altKey ? tOff.width - 60 : tOff.height - 26,
              pDir,
            );
          } else {
            return null;
          }

          if (!e.shiftKey) {
            anchor = next;
            headerKind = "cell";
            session.dragAnchor = anchor;
            scrollCellIntoView(next.ri, next.ci);
            return applyRangeRefToSession(next.ri, next.ci, next.ri, next.ci, headerKind);
          }
          if (!session.hasActiveToken) {
            anchor = { ri: session.targetR, ci: session.targetC };
            session.dragAnchor = anchor;
          }
          scrollCellIntoView(next.ri, next.ci);
          const sri = headerKind === "col" ? 0 : Math.min(anchor.ri, next.ri);
          const eri = headerKind === "col" ? maxR : Math.max(anchor.ri, next.ri);
          const sci = headerKind === "row" ? 0 : Math.min(anchor.ci, next.ci);
          const eci = headerKind === "row" ? maxC : Math.max(anchor.ci, next.ci);
          return applyRangeRefToSession(sri, sci, eri, eci, headerKind);
        };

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

              cellTooltipDismissedRef.current = false;
              cellAssistSuggestionIdxRef.current = 0;
              formulaRefSessionRef.current = {
                isActive: currentFullText.startsWith("="),
                source: "cell",
                mode: "point",
                targetR: ri,
                targetC: ci,
                baseText: currentFullText,
                tokenStart: currentFullText.length,
                tokenEnd: currentFullText.length,
                hasActiveToken: false,
                refRange: null,
                refHeaderKind: "cell",
                dragAnchor: null,
                isDraggingRange: false,
                originalText: currentCellText,
              };
              const caret = editor.textEl?.el?.selectionStart ?? currentFullText.length;
              renderEditorSyntaxMirror(currentFullText, caret);
              updateFormulaHighlightsFromText(currentFullText, caret);
              syncCellAssist(currentFullText, caret);
            }
          };
        }

        if (editor && typeof editor.clear === "function") {
          const origClear = editor.clear.bind(editor);
          editor.clear = function () {
            clearFormulaHighlights();
            hideCellAssist();
            renderEditorSyntaxMirror("", 0);
            formulaRefSessionRef.current.isActive = false;
            formulaRefSessionRef.current.hasActiveToken = false;
            formulaRefSessionRef.current.refRange = null;
            formulaRefSessionRef.current.isDraggingRange = false;
            origClear();
          };
        }

        // FormulaBar ↔ Grid bridge (never opens or steals focus into canvas editor)
        setFormulaBarEditStateRef.current = (state: FormulaBarEditState | null) => {
          const session = formulaRefSessionRef.current;
          formulaBarEditRef.current = state;
          if (!state || !state.isFocused || !state.text.startsWith("=")) {
            if (session.source === "bar") {
              session.isActive = false;
              session.hasActiveToken = false;
              session.refRange = null;
              clearFormulaHighlights();
              sheetInstance.table?.render?.();
            }
            return;
          }
          const { r, c } = activeCellPosRef.current;
          session.isActive = true;
          session.source = "bar";
          session.targetR = r;
          session.targetC = c;
          if (isCaretAwaitingFormulaOperand(state.text, state.caretStart)) {
            session.hasActiveToken = false;
            session.tokenStart = state.caretStart;
            session.tokenEnd = state.caretEnd;
          }
          session.baseText = state.text;
          updateFormulaHighlightsFromText(state.text, state.caretStart);
          sheetInstance.table?.render?.();
        };

        handleFormulaBarNavKeyRef.current = (e: FormulaNavKeyEvent) => {
          if (!formulaBarEditRef.current?.isFocused) return null;
          return computeFormulaNavStep(e);
        };

        cancelActiveFormulaEditRef.current = () => {
          const session = formulaRefSessionRef.current;
          session.isActive = false;
          session.hasActiveToken = false;
          session.refRange = null;
          session.isDraggingRange = false;
          formulaBarEditRef.current = null;
          clearFormulaHighlights();
          hideCellAssist();
          sheetInstance.table?.render?.();
        };

        jumpToCellCoordRef.current = (coord: string) => {
          const data = sheetInstance.data;
          if (!data) return false;
          const maxRows = data.rows?.len ?? 100;
          const maxCols = data.cols?.len ?? 26;
          const target = parseNameBoxInput(coord, maxRows, maxCols);
          if (!target) return false;
          const { range, anchor, headerKind } = target;
          if (data.selector) {
            if (
              typeof sheetInstance.selector?.set === "function" &&
              range.sri === range.eri &&
              range.sci === range.eci
            ) {
              sheetInstance.selector.set(anchor.ri, anchor.ci);
            } else {
              data.selector.ri = anchor.ri;
              data.selector.ci = anchor.ci;
              data.selector.headerMode = headerKind === "cell" ? null : headerKind;
              data.selector.range?.set?.(range.sri, range.sci, range.eri, range.eci);
              data.selector.setIndexes?.(anchor.ri, anchor.ci);
              if (sheetInstance.selector) {
                sheetInstance.selector.indexes = [anchor.ri, anchor.ci];
                sheetInstance.selector.moveIndexes = [range.eri, range.eci];
                sheetInstance.selector.range?.set?.(range.sri, range.sci, range.eri, range.eci);
              }
            }
          }
          activeCellPosRef.current = { r: anchor.ri, c: anchor.ci };
          selectedRangeRef.current = range;
          scrollCellIntoView(anchor.ri, anchor.ci);
          s.reRender();
          const cell = data.getCell(anchor.ri, anchor.ci);
          const text = cell?.text !== undefined ? String(cell.text) : "";
          const label = formatSelectionRef(range, headerKind);
          onActiveCellChangeRef.current(label, text, anchor.ri, anchor.ci);
          if (range.sri === range.eri && range.sci === range.eci) {
            onSelectionStatsChangeRef.current(null);
          }
          return true;
        };

        const syncEditorFromCaret = () => {
          const ta = editor?.textEl?.el;
          if (!ta) return;
          const currentText = editor?.inputText ?? ta.value;
          const caretPos = ta.selectionStart ?? currentText.length;
          const session = formulaRefSessionRef.current;
          if (currentText.startsWith("=")) {
            session.isActive = true;
            session.source = "cell";
            if (isCaretAwaitingFormulaOperand(currentText, caretPos)) {
              session.baseText = currentText;
              session.hasActiveToken = false;
              session.mode = "point";
            }
          } else {
            session.isActive = false;
            session.hasActiveToken = false;
          }
          renderEditorSyntaxMirror(currentText, caretPos);
          updateFormulaHighlightsFromText(currentText, caretPos);
          syncCellAssist(currentText, caretPos);
          sheetInstance.table?.render?.();
        };

        const handleEditorTextareaInput = () => {
          cellAssistSuggestionIdxRef.current = 0;
          cellTooltipDismissedRef.current = false;
          syncEditorFromCaret();
        };
        const handleEditorTextareaScroll = () => {
          const ta = editor?.textEl?.el;
          if (ta) {
            syntaxMirrorEl.scrollTop = ta.scrollTop;
            syntaxMirrorEl.scrollLeft = ta.scrollLeft;
          }
        };

        const editorTextarea = editor?.textEl?.el;
        editorTextarea?.addEventListener("input", handleEditorTextareaInput);
        editorTextarea?.addEventListener("keyup", syncEditorFromCaret);
        editorTextarea?.addEventListener("click", syncEditorFromCaret);
        editorTextarea?.addEventListener("scroll", handleEditorTextareaScroll);

        // Power grid keyboard navigation & selection hook
        hooks?.setOnGridKeyDown?.((sheetInternal: XSpreadsheetSheetInternal, t: KeyboardEvent) => {
          if (t.isComposing || document.querySelector("dialog[open]")) return false;
          const activeEl = document.activeElement;
          if (
            (activeEl instanceof Element && activeEl.closest(".ws-overlay-viewport")) ||
            (t.target instanceof Element && t.target.closest(".ws-overlay-viewport"))
          ) {
            return false;
          }
          const data = sheetInternal?.data;
          if (!data?.selector) return false;
          const sheetLike = data as unknown as GridSheetLike;
          const maxR = Math.max(0, (data.rows?.len ?? 100) - 1);
          const maxC = Math.max(0, (data.cols?.len ?? 26) - 1);
          const isCmdOrCtrl = t.ctrlKey || t.metaKey;
          const key = t.key;
          const lower = key.toLowerCase();

          const selRange = data.selector.range;
          const isMultiCell =
            selRange && (selRange.sri !== selRange.eri || selRange.sci !== selRange.eci);

          const emitActiveCell = (ri: number, ci: number) => {
            activeCellPosRef.current = { r: ri, c: ci };
            const cell = data.getCell(ri, ci);
            const raw = cell?.text !== undefined ? String(cell.text) : "";
            const text = cell?.formula && !raw.startsWith("=") ? `=${cell.formula}` : raw;
            onActiveCellChangeRef.current(XLSX.utils.encode_cell({ r: ri, c: ci }), text, ri, ci);
          };

          const setAnchorAndEnd = (
            anchorRi: number,
            anchorCi: number,
            endRi: number,
            endCi: number,
            headerMode?: "row" | "col" | null,
          ) => {
            data.selector!.ri = anchorRi;
            data.selector!.ci = anchorCi;
            if (headerMode !== undefined) data.selector!.headerMode = headerMode;
            const sri = headerMode === "col" ? 0 : Math.min(anchorRi, endRi);
            const eri = headerMode === "col" ? maxR : Math.max(anchorRi, endRi);
            const sci = headerMode === "row" ? 0 : Math.min(anchorCi, endCi);
            const eci = headerMode === "row" ? maxC : Math.max(anchorCi, endCi);
            data.selector!.range?.set?.(sri, sci, eri, eci);
            if (sheetInternal.selector) {
              sheetInternal.selector.indexes = [anchorRi, anchorCi];
              sheetInternal.selector.moveIndexes = [endRi, endCi];
              sheetInternal.selector.setEnd?.(
                headerMode === "col" ? -1 : endRi,
                headerMode === "row" ? -1 : endCi,
                false,
              );
            }
            selectedRangeRef.current = { sri, sci, eri, eci };
            scrollCellIntoView(endRi, endCi);
            sheetInternal.table?.render?.();
            const activeCell = data.getCell(anchorRi, anchorCi);
            const raw = activeCell?.text !== undefined ? String(activeCell.text) : "";
            const text =
              activeCell?.formula && !raw.startsWith("=") ? `=${activeCell.formula}` : raw;
            activeCellPosRef.current = { r: anchorRi, c: anchorCi };
            const rangeLabel = formatSelectionRef(
              { sri, sci, eri, eci },
              headerMode ?? data.selector!.headerMode ?? "cell",
            );
            onActiveCellChangeRef.current(rangeLabel, text, anchorRi, anchorCi);
            sheetInternal.trigger?.("cells-selected", activeCell, { sri, sci, eri, eci });
          };

          const moveSingleTo = (ri: number, ci: number) => {
            const merge = data.merges?.getFirstIncludes?.(ri, ci);
            const tr = merge ? merge.sri : ri;
            const tc = merge ? merge.sci : ci;
            data.selector!.headerMode = null;
            if (typeof sheetInternal.selector?.set === "function") {
              sheetInternal.selector.set(tr, tc);
            } else {
              data.selector!.setIndexes?.(tr, tc);
              data.selector!.range?.set?.(tr, tc, tr, tc);
            }
            selectedRangeRef.current = merge ?? { sri: tr, sci: tc, eri: tr, eci: tc };
            scrollCellIntoView(tr, tc);
            sheetInternal.table?.render?.();
            emitActiveCell(tr, tc);
          };

          // Ctrl/Cmd + Shift + Z -> Redo
          if (isCmdOrCtrl && t.shiftKey && lower === "z") {
            t.preventDefault();
            sheetInternal.redo?.();
            setOverlayLayoutVersion((v) => v + 1);
            return true;
          }

          // F2 -> merge-safe edit
          if (key === "F2" && !isCmdOrCtrl && !t.altKey) {
            t.preventDefault();
            openEditorAtActiveCell(data);
            return true;
          }

          // Leading symbol quick-edit: + - . ( '
          if (
            !isCmdOrCtrl &&
            !t.altKey &&
            (key === "+" || key === "-" || key === "." || key === "(" || key === "'")
          ) {
            t.preventDefault();
            openEditorAtActiveCell(data, key);
            return true;
          }

          // Enter / Shift+Enter / Tab / Shift+Tab cycling inside multi-cell selections
          if ((key === "Enter" || key === "Tab") && !isCmdOrCtrl && !t.altKey) {
            if (isMultiCell && selRange) {
              t.preventDefault();
              const next = computeNextCellInSelection(
                selRange,
                data.selector.ri,
                data.selector.ci,
                key,
                t.shiftKey,
              );
              data.selector.setIndexes?.(next.ri, next.ci);
              if (sheetInternal.selector) {
                sheetInternal.selector.indexes = [next.ri, next.ci];
              }
              scrollCellIntoView(next.ri, next.ci);
              sheetInternal.table?.render?.();
              emitActiveCell(next.ri, next.ci);
              return true;
            }
            if (key === "Enter" && !t.shiftKey) {
              t.preventDefault();
              openEditorAtActiveCell(data);
              return true;
            }
            return false;
          }

          // Smart 2-stage Ctrl/Cmd + A
          if (isCmdOrCtrl && !t.shiftKey && lower === "a") {
            t.preventDefault();
            const region = computeCurrentDataRegion(sheetLike, data.selector.ri, data.selector.ci);
            const alreadyRegion =
              region &&
              selRange &&
              selRange.sri === region.sri &&
              selRange.sci === region.sci &&
              selRange.eri === region.eri &&
              selRange.eci === region.eci;
            if (!region || alreadyRegion) {
              handleSelectAllRef.current();
            } else {
              setAnchorAndEnd(region.sri, region.sci, region.eri, region.eci, null);
            }
            return true;
          }

          // Ctrl/Cmd + Space (column), Shift + Space (row), Ctrl/Cmd + Shift + Space (all)
          if (key === " " && (isCmdOrCtrl || t.shiftKey)) {
            t.preventDefault();
            if (isCmdOrCtrl && t.shiftKey) {
              handleSelectAllRef.current();
            } else if (isCmdOrCtrl) {
              const sci = selRange?.sci ?? data.selector.ci;
              const eci = selRange?.eci ?? data.selector.ci;
              setAnchorAndEnd(data.selector.ri, sci, maxR, eci, "col");
            } else {
              const sri = selRange?.sri ?? data.selector.ri;
              const eri = selRange?.eri ?? data.selector.ri;
              setAnchorAndEnd(sri, data.selector.ci, eri, maxC, "row");
            }
            return true;
          }

          // Arrow / Ctrl+Arrow / Shift+Arrow / Ctrl+Shift+Arrow
          if (
            key === "ArrowUp" ||
            key === "ArrowDown" ||
            key === "ArrowLeft" ||
            key === "ArrowRight"
          ) {
            if (!isCmdOrCtrl && !t.shiftKey) return false;
            const dir: NavDirection =
              key === "ArrowUp"
                ? "up"
                : key === "ArrowDown"
                  ? "down"
                  : key === "ArrowLeft"
                    ? "left"
                    : "right";
            const moveIdx = sheetInternal.selector?.moveIndexes ?? [
              data.selector.ri,
              data.selector.ci,
            ];
            const fromR = t.shiftKey ? moveIdx[0] : data.selector.ri;
            const fromC = t.shiftKey ? moveIdx[1] : data.selector.ci;
            const target = isCmdOrCtrl
              ? computeJumpTarget(sheetLike, fromR, fromC, dir)
              : {
                  ri: Math.max(
                    0,
                    Math.min(maxR, fromR + (dir === "down" ? 1 : dir === "up" ? -1 : 0)),
                  ),
                  ci: Math.max(
                    0,
                    Math.min(maxC, fromC + (dir === "right" ? 1 : dir === "left" ? -1 : 0)),
                  ),
                };
            t.preventDefault();
            if (t.shiftKey) {
              setAnchorAndEnd(
                data.selector.ri,
                data.selector.ci,
                target.ri,
                target.ci,
                data.selector.headerMode ?? null,
              );
            } else {
              moveSingleTo(target.ri, target.ci);
            }
            return true;
          }

          // Home / Shift+Home / Ctrl+Home / Ctrl+Shift+Home / Ctrl+End / Ctrl+Shift+End
          if (key === "Home" || (key === "End" && isCmdOrCtrl)) {
            t.preventDefault();
            const target =
              key === "Home"
                ? isCmdOrCtrl
                  ? { ri: 0, ci: 0 }
                  : { ri: data.selector.ri, ci: 0 }
                : computeLastUsedCell(sheetLike);
            if (t.shiftKey) {
              setAnchorAndEnd(data.selector.ri, data.selector.ci, target.ri, target.ci, null);
            } else {
              moveSingleTo(target.ri, target.ci);
            }
            return true;
          }

          // PageUp / PageDown (+ Shift / Alt)
          if (key === "PageUp" || key === "PageDown") {
            t.preventDefault();
            const pDir: PageDirection = t.altKey
              ? key === "PageUp"
                ? "pageLeft"
                : "pageRight"
              : key === "PageUp"
                ? "pageUp"
                : "pageDown";
            const tOff = sheetInternal.getTableOffset?.() ?? { width: 800, height: 500 };
            const moveIdx = sheetInternal.selector?.moveIndexes ?? [
              data.selector.ri,
              data.selector.ci,
            ];
            const fromR = t.shiftKey ? moveIdx[0] : data.selector.ri;
            const fromC = t.shiftKey ? moveIdx[1] : data.selector.ci;
            const target = computePageJump(
              sheetLike,
              fromR,
              fromC,
              t.altKey ? tOff.width - 60 : tOff.height - 26,
              pDir,
            );
            if (t.shiftKey) {
              setAnchorAndEnd(
                data.selector.ri,
                data.selector.ci,
                target.ri,
                target.ci,
                data.selector.headerMode ?? null,
              );
            } else {
              moveSingleTo(target.ri, target.ci);
            }
            return true;
          }

          return false;
        });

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

        // Formula Reference Point-and-Click & pixel-deduplicated drag (cells, row headers 1:500, col headers A:D)
        let cleanupActiveDrag: (() => void) | null = null;

        const handleFormulaCaptureMouseDown = (e: MouseEvent) => {
          if (e.button !== 0 || document.querySelector("dialog[open]")) return;
          const target = e.target as HTMLElement | null;
          if (target?.closest(".ws-overlay-viewport")) return;
          const data = sheetInstance.data;
          if (!data) return;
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
          const barState = formulaBarEditRef.current;
          const isBarEditingFormula = Boolean(barState?.isFocused && barState.text.startsWith("="));
          const isCellEditingFormula = Boolean(
            isEditorVisible && (editor?.inputText ?? "").startsWith("="),
          );
          if (!isBarEditingFormula && !isCellEditingFormula) return;

          const activeText = isBarEditingFormula ? barState!.text : (editor?.inputText ?? "");
          const activeCaret = isBarEditingFormula
            ? barState!.caretStart
            : (editor?.textEl?.el?.selectionStart ?? activeText.length);
          if (!isCaretAwaitingFormulaOperand(activeText, activeCaret) && !session.hasActiveToken) {
            return;
          }

          const overlayer = container.querySelector(
            ".x-spreadsheet-overlayer",
          ) as HTMLElement | null;
          if (!overlayer || !data.getCellRectByXY) return;
          const rect = overlayer.getBoundingClientRect();
          const offsetX = e.clientX - rect.left;
          const offsetY = e.clientY - rect.top;
          const fh = data.rows?.height || 26;
          const fw = data.cols?.indexWidth || 60;
          if (offsetY <= fh && offsetX <= fw) return; // corner box

          const isRowHeader = offsetX <= fw && offsetY > fh;
          const isColHeader = offsetY <= fh && offsetX > fw;
          const cellRect = data.getCellRectByXY(offsetX, offsetY);
          const maxR = Math.max(0, (data.rows?.len ?? 100) - 1);
          const maxC = Math.max(0, (data.cols?.len ?? 26) - 1);
          const ri = Math.max(0, Math.min(cellRect.ri, maxR));
          const ci = Math.max(0, Math.min(cellRect.ci, maxC));

          if (!isRowHeader && !isColHeader && ri === session.targetR && ci === session.targetC) {
            return;
          }

          // Prevent blur on #ws-formula-input or editor textarea!
          e.preventDefault();
          e.stopPropagation();
          e.stopImmediatePropagation();

          session.source = isBarEditingFormula ? "bar" : "cell";
          session.mode = "point";
          const headerKind: "cell" | "row" | "col" = isRowHeader
            ? "row"
            : isColHeader
              ? "col"
              : "cell";

          let sri = ri;
          let sci = ci;
          let eri = ri;
          let eci = ci;
          if (e.shiftKey && session.hasActiveToken && session.dragAnchor) {
            const anchor = session.dragAnchor;
            sri = headerKind === "col" ? 0 : Math.min(anchor.ri, ri);
            eri = headerKind === "col" ? maxR : Math.max(anchor.ri, ri);
            sci = headerKind === "row" ? 0 : Math.min(anchor.ci, ci);
            eci = headerKind === "row" ? maxC : Math.max(anchor.ci, ci);
          } else {
            if (headerKind === "row") {
              sci = 0;
              eci = maxC;
            } else if (headerKind === "col") {
              sri = 0;
              eri = maxR;
            } else {
              const merge = data.merges?.getFirstIncludes?.(ri, ci);
              if (merge) {
                sri = merge.sri;
                sci = merge.sci;
                eri = merge.eri;
                eci = merge.eci;
              }
            }
            session.dragAnchor = { ri: sri, ci: sci };
          }

          session.isDraggingRange = true;
          applyRangeRefToSession(sri, sci, eri, eci, headerKind);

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
            if (!curRect) return;
            const curR = Math.max(0, Math.min(curRect.ri, maxR));
            const curC = Math.max(0, Math.min(curRect.ci, maxC));
            if (curR === lastRi && curC === lastCi) return;
            lastRi = curR;
            lastCi = curC;

            const anchor = session.dragAnchor;
            if (!anchor) return;
            const nsri = headerKind === "col" ? 0 : Math.min(anchor.ri, curR);
            const neri = headerKind === "col" ? maxR : Math.max(anchor.ri, curR);
            const nsci = headerKind === "row" ? 0 : Math.min(anchor.ci, curC);
            const neci = headerKind === "row" ? maxC : Math.max(anchor.ci, curC);
            applyRangeRefToSession(nsri, nsci, neri, neci, headerKind);
          };

          const handleDragMouseUp = () => {
            session.isDraggingRange = false;
            window.removeEventListener("mousemove", handleDragMouseMove, true);
            window.removeEventListener("mouseup", handleDragMouseUp, true);
            cleanupActiveDrag = null;
            if (session.source === "cell") {
              editor?.textEl?.el?.focus();
            }
          };

          cleanupActiveDrag = handleDragMouseUp;
          window.addEventListener("mousemove", handleDragMouseMove, true);
          window.addEventListener("mouseup", handleDragMouseUp, true);
        };

        const handleFormulaKeyDownCapture = (e: KeyboardEvent) => {
          if (e.isComposing || document.querySelector("dialog[open]")) return;
          const editorEl = container.querySelector(".x-spreadsheet-editor") as HTMLElement | null;
          if (!editorEl || editorEl.style.display === "none" || !editor) return;
          const ta = editor.textEl?.el;
          if (!ta || document.activeElement !== ta) return;
          const currentText = editor.inputText ?? ta.value;
          const caret = ta.selectionStart ?? currentText.length;
          const session = formulaRefSessionRef.current;
          const ac = currentText.startsWith("=")
            ? getFormulaAutocompleteContext(currentText, caret)
            : null;
          const hasAc = Boolean(ac && ac.matches.length > 0);

          if (hasAc) {
            const idx = Math.max(
              0,
              Math.min(cellAssistSuggestionIdxRef.current, ac!.matches.length - 1),
            );
            if (e.key === "ArrowDown") {
              e.preventDefault();
              e.stopPropagation();
              cellAssistSuggestionIdxRef.current = (idx + 1) % ac!.matches.length;
              syncCellAssist(currentText, caret);
              return;
            }
            if (e.key === "ArrowUp") {
              e.preventDefault();
              e.stopPropagation();
              cellAssistSuggestionIdxRef.current =
                (idx - 1 + ac!.matches.length) % ac!.matches.length;
              syncCellAssist(currentText, caret);
              return;
            }
            if ((e.key === "Tab" || e.key === "Enter") && !e.ctrlKey && !e.metaKey && !e.altKey) {
              e.preventDefault();
              e.stopPropagation();
              selectCellSuggestionRef.current(ac!.matches[idx]);
              return;
            }
          }

          if (e.key === "F2" && !e.ctrlKey && !e.metaKey && !e.altKey) {
            e.preventDefault();
            e.stopPropagation();
            session.mode = session.mode === "point" ? "edit" : "point";
            return;
          }

          if (
            e.key === "F4" &&
            currentText.startsWith("=") &&
            !e.ctrlKey &&
            !e.metaKey &&
            !e.altKey
          ) {
            const refTok = findRefTokenAtCaret(currentText, caret);
            if (refTok) {
              e.preventDefault();
              e.stopPropagation();
              const cycled = cycleReferenceAbsoluteMode(refTok.text);
              const nextText =
                currentText.slice(0, refTok.start) + cycled + currentText.slice(refTok.end);
              const nextPos = refTok.start + cycled.length;
              editor.inputText = nextText;
              ta.value = nextText;
              ta.setSelectionRange(nextPos, nextPos);
              editor.textlineEl?.html?.(nextText);
              renderEditorSyntaxMirror(nextText, nextPos);
              updateFormulaHighlightsFromText(nextText, nextPos);
              syncCellAssist(nextText, nextPos);
              sheetInstance.table?.render?.();
              return;
            }
          }

          // Keyboard pointing in Point Mode
          if (
            currentText.startsWith("=") &&
            !hasAc &&
            session.mode === "point" &&
            (e.key === "ArrowUp" ||
              e.key === "ArrowDown" ||
              e.key === "ArrowLeft" ||
              e.key === "ArrowRight" ||
              e.key === "Home" ||
              e.key === "End" ||
              e.key === "PageUp" ||
              e.key === "PageDown" ||
              ((e.ctrlKey || e.metaKey || e.shiftKey) && e.key === " "))
          ) {
            session.source = "cell";
            const navRes = computeFormulaNavStep({
              key: e.key,
              shiftKey: e.shiftKey,
              ctrlKey: e.ctrlKey,
              metaKey: e.metaKey,
              altKey: e.altKey,
            });
            if (navRes) {
              e.preventDefault();
              e.stopPropagation();
              return;
            }
          }

          if ((e.key === "Enter" || e.key === "Tab") && !e.ctrlKey && !e.altKey && !e.metaKey) {
            if (currentText.startsWith("=")) {
              const closed = autoCloseParentheses(currentText);
              if (closed !== currentText) {
                editor.inputText = closed;
                ta.value = closed;
                editor.textlineEl?.html?.(closed);
              }
              clearFormulaHighlights();
              hideCellAssist();
              session.isActive = false;
              session.hasActiveToken = false;
              session.refRange = null;
            }
          } else if (e.key === "Escape") {
            e.preventDefault();
            e.stopPropagation();
            const hasCall =
              currentText.startsWith("=") && getActiveFormulaCall(currentText, caret) !== null;
            if (hasAc || (hasCall && !cellTooltipDismissedRef.current)) {
              cellTooltipDismissedRef.current = true;
              syncCellAssist(currentText, caret);
              return;
            }
            // Clean blank-safe revert without triggering editor.setText() async refocus
            clearFormulaHighlights();
            hideCellAssist();
            sheetInstance.data?.rows?.setCellText?.(
              session.targetR,
              session.targetC,
              session.originalText,
            );
            getXSpreadsheetHooks()?.bumpDataVersion();
            editor.inputText = "";
            editor.clear?.();
            session.isActive = false;
            session.hasActiveToken = false;
            session.refRange = null;
            const targetCoord = XLSX.utils.encode_cell({ r: session.targetR, c: session.targetC });
            onActiveCellChangeRef.current(
              targetCoord,
              session.originalText,
              session.targetR,
              session.targetC,
            );
            sheetInstance.table?.render?.();
          }
        };

        container.addEventListener("mousedown", handleFormulaCaptureMouseDown, true);
        window.addEventListener("keydown", handleFormulaKeyDownCapture, true);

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
          hooks?.setCellColorResolver?.(null);
          hooks?.setBorderColorResolver?.(null);
          hooks?.setOnGridKeyDown?.(null);
          hooks?.setOnRenderFormulaHighlights?.(null);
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
          editorTextarea?.removeEventListener("input", handleEditorTextareaInput);
          editorTextarea?.removeEventListener("keyup", syncEditorFromCaret);
          editorTextarea?.removeEventListener("click", syncEditorFromCaret);
          editorTextarea?.removeEventListener("scroll", handleEditorTextareaScroll);
          if (syntaxMirrorEl.parentNode) syntaxMirrorEl.parentNode.removeChild(syntaxMirrorEl);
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
          <FormulaAssistPopover
            anchorRect={cellAssistState.anchorRect}
            autocomplete={cellAssistState.autocomplete}
            activeCall={cellAssistState.activeCall}
            activeSuggestionIndex={cellAssistState.activeSuggestionIndex}
            isTooltipDismissed={cellAssistState.isTooltipDismissed}
            onSelectSuggestion={(entry) => selectCellSuggestionRef.current(entry)}
            onHoverSuggestion={(idx) => {
              cellAssistSuggestionIdxRef.current = idx;
              setCellAssistState((prev) => ({ ...prev, activeSuggestionIndex: idx }));
            }}
            onDismissTooltip={() => {
              cellTooltipDismissedRef.current = true;
              setCellAssistState((prev) => ({ ...prev, isTooltipDismissed: true }));
            }}
          />
        </div>
      );
    },
  ),
);

SpreadsheetGrid.displayName = "SpreadsheetGrid";
