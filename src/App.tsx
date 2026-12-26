import { useState, useRef, useEffect, useCallback, useMemo, lazy, Suspense } from "react";
import { Header } from "./components/Header";
import { HomeScreen, type RecoverableSessionSummary } from "./components/HomeScreen";
import {
  FormulaBar,
  type FormulaBarEditState,
  type FormulaBarHandle,
  type FormulaNavKeyEvent,
  type SelectionStats,
} from "./components/FormulaBar";
import { SpreadsheetGrid, type SpreadsheetGridRef } from "./components/SpreadsheetGrid";
import { DragDropOverlay } from "./components/DragDropOverlay";
import { RecoveryToast, type RecoveryToastItem } from "./components/RecoveryToast";

const FindReplaceDialog = lazy(() =>
  import("./components/FindReplaceDialog").then((m) => ({ default: m.FindReplaceDialog })),
);
const FormulaGuideDialog = lazy(() =>
  import("./components/FormulaGuideDialog").then((m) => ({ default: m.FormulaGuideDialog })),
);
const PrivacyDialog = lazy(() =>
  import("./components/PrivacyDialog").then((m) => ({ default: m.PrivacyDialog })),
);
const ShortcutsDialog = lazy(() =>
  import("./components/ShortcutsDialog").then((m) => ({ default: m.ShortcutsDialog })),
);
const ConfirmDialog = lazy(() =>
  import("./components/ConfirmDialog").then((m) => ({ default: m.ConfirmDialog })),
);
const PrintDialog = lazy(() =>
  import("./components/PrintDialog").then((m) => ({ default: m.PrintDialog })),
);

import {
  readSpreadsheetPackage,
  xSpreadsheetToWorkbook,
  exportWorkbookToXlsx,
  workbookToCsvBlob,
  workbookToJsonBlob,
  workbookToHtmlBlob,
  triggerBlobDownload,
  createEmptySheet,
} from "./utils/spreadsheetConverter";
import type {
  ClosedSheetSnapshot,
  PersistedSessionSnapshot,
  XlsxSaveMode,
  XlsxSourcePackage,
  XSpreadsheetData,
} from "./types/spreadsheet";
import {
  createEmptyWorkbookAssets,
  pruneUnreferencedMedia,
  type WorkbookAssets,
} from "./types/workbookAssets";
import { fileToValidatedMediaAsset } from "./utils/ooxmlAssets";
import {
  initSessionDb,
  saveSessionSnapshot,
  loadSessionSnapshot,
  clearSessionSnapshot,
  pushClosedSheet,
  popClosedSheet,
  resolveUniqueSheetName,
} from "./utils/sessionStorage";
import {
  applyTheme,
  getCanvasThemePalette,
  getStoredThemePreference,
  initTheme,
  resolveTheme,
  type ResolvedTheme,
  type ThemePreference,
} from "./utils/theme";
import { SAMPLE_TEMPLATES } from "./utils/sampleData";
import type { CellRange } from "./utils/printRenderer";
import type { BeforeInstallPromptEvent } from "./types/spreadsheet";

const AUTOSAVE_DEBOUNCE_MS = 1500;

export function App() {
  const [currentView, setCurrentView] = useState<"home" | "editor">("home");
  const [hasActiveSession, setHasActiveSession] = useState(false);
  const [filename, setFilename] = useState("Untitled_Spreadsheet.xlsx");
  const [spreadsheetData, setSpreadsheetData] = useState<XSpreadsheetData>(() => [
    createEmptySheet("Sheet1"),
  ]);
  const [workbookAssets, setWorkbookAssets] = useState<WorkbookAssets>(() =>
    createEmptyWorkbookAssets(),
  );
  const [closedSheets, setClosedSheets] = useState<ClosedSheetSnapshot[]>([]);
  const [recoverableSnapshot, setRecoverableSnapshot] = useState<PersistedSessionSnapshot | null>(
    null,
  );

  const [activeCellCoord, setActiveCellCoord] = useState("A1");
  const [activeCellText, setActiveCellText] = useState("");
  const [activeCellRow, setActiveCellRow] = useState(0);
  const [activeCellCol, setActiveCellCol] = useState(0);
  const [selectionStats, setSelectionStats] = useState<SelectionStats | null>(null);

  // Theme state synced to DOM & canvas palette
  const [themePreference, setThemePreference] = useState<ThemePreference>(() =>
    getStoredThemePreference(),
  );
  const [resolvedTheme, setResolvedTheme] = useState<ResolvedTheme>(() =>
    resolveTheme(getStoredThemePreference()),
  );
  const canvasTheme = useMemo(() => getCanvasThemePalette(resolvedTheme), [resolvedTheme]);

  // PWA Install Prompt
  const [deferredInstallPrompt, setDeferredInstallPrompt] =
    useState<BeforeInstallPromptEvent | null>(null);

  // Dialogs
  const [isDragging, setIsDragging] = useState(false);
  const [isFindReplaceOpen, setIsFindReplaceOpen] = useState(false);
  const [isFormulaGuideOpen, setIsFormulaGuideOpen] = useState(false);
  const [isPrivacyModalOpen, setIsPrivacyModalOpen] = useState(false);
  const [isShortcutsModalOpen, setIsShortcutsModalOpen] = useState(false);
  const [printPayload, setPrintPayload] = useState<{
    data: XSpreadsheetData;
    activeSheetIndex: number;
    selectedRange: CellRange | null;
  } | null>(null);

  const [confirmConfig, setConfirmConfig] = useState<{
    isOpen: boolean;
    title: string;
    description: string;
    confirmLabel: string;
    isDestructive?: boolean;
    onConfirm: () => void;
  } | null>(null);

  // Toast & Screen-reader live region announcer
  const [toast, setToast] = useState<RecoveryToastItem | null>(null);
  const [announcement, setAnnouncement] = useState("");

  const gridRef = useRef<SpreadsheetGridRef>(null);
  const formulaBarRef = useRef<FormulaBarHandle>(null);
  const fileInputRef = useRef<HTMLInputElement>(null);
  const imageInputRef = useRef<HTMLInputElement>(null);
  const pendingImageModeRef = useRef<"in-cell" | "over-cell">("in-cell");

  const dirtyRef = useRef(false);
  const autosaveTimerRef = useRef<ReturnType<typeof setTimeout> | null>(null);
  const activeSheetIndexRef = useRef(0);
  const sessionRevisionRef = useRef(0);
  const inFlightRevisionRef = useRef(-1);
  const savedRevisionRef = useRef(-1);
  const xlsxSourceRef = useRef<XlsxSourcePackage | undefined>(undefined);
  const sheetStructureMutatedRef = useRef(false);

  // Stable refs for autosave / pagehide / keyboard shortcuts
  const stateRef = useRef({
    currentView,
    hasActiveSession,
    filename,
    spreadsheetData,
    workbookAssets,
    closedSheets,
  });
  useEffect(() => {
    stateRef.current = {
      currentView,
      hasActiveSession,
      filename,
      spreadsheetData,
      workbookAssets,
      closedSheets,
    };
  });

  const announce = useCallback((msg: string) => {
    setAnnouncement("");
    requestAnimationFrame(() => setAnnouncement(msg));
  }, []);

  const showToast = useCallback(
    (message: string, opts?: Omit<RecoveryToastItem, "id" | "message">) => {
      setToast({
        id: `toast_${Date.now()}_${Math.random().toString(36).slice(2, 6)}`,
        message,
        ...opts,
      });
      announce(message);
    },
    [announce],
  );

  const handleDismissToast = useCallback(() => {
    setToast(null);
  }, []);

  // Pre-open IndexedDB & probe recoverable session on boot
  useEffect(() => {
    let cancelled = false;
    void initSessionDb().then(async () => {
      const snap = await loadSessionSnapshot();
      if (!cancelled && !stateRef.current.hasActiveSession && snap && snap.sheets.length > 0) {
        setRecoverableSnapshot(snap);
      }
    });
    return () => {
      cancelled = true;
    };
  }, []);

  // OS theme media listener
  useEffect(() => {
    return initTheme((next) => setResolvedTheme(next));
  }, []);

  const handleThemeChange = useCallback((pref: ThemePreference) => {
    setThemePreference(pref);
    const nextResolved = applyTheme(pref, { animate: true });
    setResolvedTheme(nextResolved);
    gridRef.current?.setCanvasTheme(getCanvasThemePalette(nextResolved));
  }, []);

  const persistSnapshotImmediate = useCallback(
    async (
      sheets: XSpreadsheetData,
      assets: WorkbookAssets,
      name: string,
      activeIdx: number,
      closed: ClosedSheetSnapshot[],
      hadUnsaved: boolean,
      revision: number,
    ) => {
      if (revision <= savedRevisionRef.current || revision <= inFlightRevisionRef.current) {
        return;
      }
      const prevInFlight = inFlightRevisionRef.current;
      inFlightRevisionRef.current = revision;
      const snap: PersistedSessionSnapshot = {
        schemaVersion: 1,
        filename: name,
        sheets,
        assets,
        activeSheetIndex: activeIdx,
        closedSheets: closed,
        savedAt: Date.now(),
        hadUnsavedChanges: hadUnsaved,
        ...(xlsxSourceRef.current ? { xlsxSource: xlsxSourceRef.current } : {}),
        ...(sheetStructureMutatedRef.current ? { sheetStructureMutated: true } : {}),
      };
      const res = await saveSessionSnapshot(snap);
      if (res.ok) {
        if (revision > savedRevisionRef.current) savedRevisionRef.current = revision;
        if (inFlightRevisionRef.current === revision) inFlightRevisionRef.current = -1;
      } else {
        if (inFlightRevisionRef.current === revision) inFlightRevisionRef.current = prevInFlight;
      }
      if (res.quotaWarning) {
        showToast(res.quotaWarning, { tone: "warning", durationMs: 8000 });
      }
    },
    [showToast],
  );

  // Persist current session snapshot to IndexedDB
  const persistCurrentSession = useCallback(async () => {
    const st = stateRef.current;
    if (!st.hasActiveSession) return;
    const revision = sessionRevisionRef.current;
    if (revision <= savedRevisionRef.current || revision <= inFlightRevisionRef.current) return;
    const liveSheets = gridRef.current?.getData() ?? st.spreadsheetData;
    const activeIdx = gridRef.current?.getActiveSheetIndex() ?? activeSheetIndexRef.current;
    await persistSnapshotImmediate(
      liveSheets,
      st.workbookAssets,
      st.filename,
      activeIdx,
      st.closedSheets,
      dirtyRef.current,
      revision,
    );
  }, [persistSnapshotImmediate]);

  const scheduleAutosave = useCallback(() => {
    dirtyRef.current = true;
    sessionRevisionRef.current += 1;
    if (autosaveTimerRef.current) clearTimeout(autosaveTimerRef.current);
    autosaveTimerRef.current = setTimeout(() => {
      autosaveTimerRef.current = null;
      void persistCurrentSession();
    }, AUTOSAVE_DEBOUNCE_MS);
  }, [persistCurrentSession]);

  // Flush synchronously on visibilitychange(hidden) / pagehide; warn on beforeunload when dirty
  useEffect(() => {
    const flushNow = () => {
      if (!stateRef.current.hasActiveSession) return;
      if (autosaveTimerRef.current) {
        clearTimeout(autosaveTimerRef.current);
        autosaveTimerRef.current = null;
      }
      void persistCurrentSession();
    };
    const onVisibility = () => {
      if (document.visibilityState === "hidden") flushNow();
    };
    const onBeforeUnload = (e: BeforeUnloadEvent) => {
      if (dirtyRef.current && stateRef.current.hasActiveSession) {
        e.preventDefault();
        e.returnValue = "";
      }
    };
    document.addEventListener("visibilitychange", onVisibility);
    window.addEventListener("pagehide", flushNow);
    window.addEventListener("beforeunload", onBeforeUnload);
    return () => {
      document.removeEventListener("visibilitychange", onVisibility);
      window.removeEventListener("pagehide", flushNow);
      window.removeEventListener("beforeunload", onBeforeUnload);
      if (autosaveTimerRef.current) clearTimeout(autosaveTimerRef.current);
    };
  }, [persistCurrentSession]);

  // PWA install prompt
  useEffect(() => {
    const onBeforeInstall = (e: Event) => {
      e.preventDefault();
      setDeferredInstallPrompt(e as BeforeInstallPromptEvent);
    };
    window.addEventListener("beforeinstallprompt", onBeforeInstall);
    return () => window.removeEventListener("beforeinstallprompt", onBeforeInstall);
  }, []);

  const handleInstallClick = useCallback(async () => {
    if (!deferredInstallPrompt) return;
    await deferredInstallPrompt.prompt();
    const { outcome } = await deferredInstallPrompt.userChoice;
    if (outcome === "accepted") setDeferredInstallPrompt(null);
  }, [deferredInstallPrompt]);

  // Recovery banner actions
  const recoverableSummary: RecoverableSessionSummary | null = useMemo(() => {
    if (!recoverableSnapshot) return null;
    const mediaCount = Object.keys(recoverableSnapshot.assets?.media || {}).length;
    const overlayCount = Object.values(recoverableSnapshot.assets?.overlaysBySheet || {}).reduce(
      (sum, list) => sum + (Array.isArray(list) ? list.length : 0),
      0,
    );
    return {
      filename: recoverableSnapshot.filename,
      sheetCount: recoverableSnapshot.sheets.length,
      savedAt: recoverableSnapshot.savedAt,
      assetCount: mediaCount + overlayCount,
    };
  }, [recoverableSnapshot]);

  const handleRestoreSession = useCallback(() => {
    if (!recoverableSnapshot) return;
    const snap = recoverableSnapshot;
    const targetIdx =
      snap.activeSheetIndex > 0 && snap.activeSheetIndex < snap.sheets.length
        ? snap.activeSheetIndex
        : 0;
    activeSheetIndexRef.current = targetIdx;
    xlsxSourceRef.current = snap.xlsxSource;
    sheetStructureMutatedRef.current = Boolean(snap.sheetStructureMutated);
    const alreadyInEditor = stateRef.current.currentView === "editor";
    const nextAssets = snap.assets ?? createEmptyWorkbookAssets();
    setSpreadsheetData(snap.sheets);
    setWorkbookAssets(nextAssets);
    setClosedSheets(snap.closedSheets ?? []);
    setFilename(snap.filename || "Recovered.xlsx");
    setHasActiveSession(true);
    setRecoverableSnapshot(null);
    setCurrentView("editor");
    dirtyRef.current = Boolean(snap.hadUnsavedChanges);
    sessionRevisionRef.current += 1;
    savedRevisionRef.current = sessionRevisionRef.current;
    if (alreadyInEditor) {
      gridRef.current?.loadData(snap.sheets, targetIdx, nextAssets);
    }
    showToast(`Restored session "${snap.filename}"`);
  }, [recoverableSnapshot, showToast]);

  const handleDiscardRecovery = useCallback(() => {
    setRecoverableSnapshot(null);
    if (!stateRef.current.hasActiveSession) {
      xlsxSourceRef.current = undefined;
      sheetStructureMutatedRef.current = false;
    }
    sessionRevisionRef.current += 1;
    savedRevisionRef.current = -1;
    inFlightRevisionRef.current = -1;
    void clearSessionSnapshot();
    showToast("Discarded saved recovery session");
  }, [showToast]);

  // Closed worksheet-tab restore
  const handleRestoreClosedSheet = useCallback(() => {
    const { snapshot, nextStack } = popClosedSheet(stateRef.current.closedSheets);
    if (!snapshot) return;
    const existingNames = (gridRef.current?.getData() ?? stateRef.current.spreadsheetData).map(
      (sh) => sh.name,
    );
    const resolvedName = resolveUniqueSheetName(snapshot.sheet.name, existingNames);
    const insertIdx = Math.max(0, Math.min(snapshot.originalIndex, existingNames.length));
    const restoredSnapshot: ClosedSheetSnapshot = {
      ...snapshot,
      sheet: { ...snapshot.sheet, name: resolvedName },
      overlays: snapshot.overlays.map((o) => ({ ...o, sheetName: resolvedName })),
    };
    const ok = gridRef.current?.restoreClosedSheet(restoredSnapshot);
    if (ok) {
      if (resolvedName !== snapshot.sheet.name || insertIdx !== snapshot.originalIndex) {
        sheetStructureMutatedRef.current = true;
      }
      setClosedSheets(nextStack);
      scheduleAutosave();
      showToast(`Restored sheet "${resolvedName}"`);
    }
  }, [scheduleAutosave, showToast]);

  const handleSheetAdded = useCallback(() => {
    sheetStructureMutatedRef.current = true;
  }, []);

  const handleSheetDeleted = useCallback(
    (snapshot: ClosedSheetSnapshot) => {
      const { nextStack, evicted } = pushClosedSheet(stateRef.current.closedSheets, snapshot);
      setClosedSheets(nextStack);
      if (evicted.length > 0) {
        const liveSheets = gridRef.current?.getData() ?? stateRef.current.spreadsheetData;
        const retainedOverlays = nextStack.flatMap((s) => s.overlays);
        setWorkbookAssets((prev) => pruneUnreferencedMedia(prev, liveSheets, retainedOverlays));
      }
      scheduleAutosave();
      showToast(`Deleted sheet "${snapshot.sheet.name}"`, {
        actionLabel: "Restore",
        shortcutHint: "Ctrl+Shift+T",
        onAction: () => handleRestoreClosedSheet(),
        durationMs: 8000,
      });
    },
    [handleRestoreClosedSheet, scheduleAutosave, showToast],
  );

  // Open local file (with dirty-session confirmation)
  const loadLocalFile = useCallback(
    async (file: File) => {
      try {
        const { sheets, assets, warnings, xlsxSource } = await readSpreadsheetPackage(file);
        const alreadyInEditor = stateRef.current.currentView === "editor";
        activeSheetIndexRef.current = 0;
        xlsxSourceRef.current = xlsxSource;
        sheetStructureMutatedRef.current = false;
        setSpreadsheetData(sheets);
        setWorkbookAssets(assets);
        setClosedSheets([]);
        setFilename(file.name);
        setHasActiveSession(true);
        setRecoverableSnapshot(null);
        setCurrentView("editor");
        dirtyRef.current = false;
        sessionRevisionRef.current += 1;
        const rev = sessionRevisionRef.current;
        if (alreadyInEditor) {
          gridRef.current?.loadData(sheets, 0, assets);
        }
        // Persist parsed snapshot immediately so closing before any edit preserves 100% of workbook
        void persistSnapshotImmediate(sheets, assets, file.name, 0, [], false, rev);
        if (warnings.length > 0) {
          showToast(warnings[0], { tone: "warning", durationMs: 8000 });
        } else {
          showToast(`Opened "${file.name}" locally`);
        }
      } catch (err) {
        const msg = err instanceof Error ? err.message : "Invalid spreadsheet file";
        showToast(`Failed to parse file: ${msg}`, { tone: "warning" });
      }
    },
    [persistSnapshotImmediate, showToast],
  );

  const handleFileUpload = useCallback(
    async (file: File) => {
      if (dirtyRef.current && stateRef.current.hasActiveSession) {
        setConfirmConfig({
          isOpen: true,
          title: `Open "${file.name}"?`,
          description: "Opening this file will replace your current unsaved workbook session.",
          confirmLabel: "Open File",
          isDestructive: false,
          onConfirm: () => {
            setConfirmConfig(null);
            void loadLocalFile(file);
          },
        });
        return;
      }
      await loadLocalFile(file);
    },
    [loadLocalFile],
  );

  const handleOpenFileClick = useCallback(async () => {
    if ("showOpenFilePicker" in window) {
      try {
        const picker = (
          window as Window & {
            showOpenFilePicker: (
              opts?: Record<string, unknown>,
            ) => Promise<Array<{ getFile: () => Promise<File> }>>;
          }
        ).showOpenFilePicker;
        const [handle] = await picker({
          types: [
            {
              description: "Spreadsheet files",
              accept: {
                "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet": [".xlsx"],
                "application/vnd.ms-excel": [".xls"],
                "text/csv": [".csv"],
                "text/tab-separated-values": [".tsv"],
                "application/vnd.oasis.opendocument.spreadsheet": [".ods"],
              },
            },
          ],
        });
        const file = await handle.getFile();
        await handleFileUpload(file);
        return;
      } catch (err) {
        if (err instanceof Error && err.name === "AbortError") return;
      }
    }
    if (fileInputRef.current) {
      fileInputRef.current.value = "";
      fileInputRef.current.click();
    }
  }, [handleFileUpload]);

  const handleFileInputChange = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const files = e.target.files;
    if (files && files.length > 0) {
      await handleFileUpload(files[0]);
    }
  };

  // Insert Image in Cell / Over Cell / Textbox
  const triggerImagePick = useCallback((mode: "in-cell" | "over-cell") => {
    pendingImageModeRef.current = mode;
    if (imageInputRef.current) {
      imageInputRef.current.value = "";
      imageInputRef.current.click();
    }
  }, []);

  const handleImageInputChange = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;
    const { asset, error } = await fileToValidatedMediaAsset(file, file.name);
    if (!asset) {
      showToast(error || "Unsupported image file.", { tone: "warning", durationMs: 6000 });
      return;
    }
    if (pendingImageModeRef.current === "in-cell") {
      gridRef.current?.insertImageInCell(asset, "contain");
      showToast(`Inserted "${file.name}" into ${activeCellCoord}`);
    } else {
      gridRef.current?.addFloatingImage(asset);
      showToast(`Inserted floating image "${file.name}"`);
    }
    scheduleAutosave();
  };

  const handleInsertTextbox = useCallback(() => {
    gridRef.current?.addTextbox("Double-click to edit");
    scheduleAutosave();
    showToast("Inserted textbox");
  }, [scheduleAutosave, showToast]);

  // Unified Export reading live grid data + assets
  const handleExport = useCallback(
    async (format: "xlsx" | "csv" | "json" | "html") => {
      try {
        const currentData = gridRef.current?.getData() || stateRef.current.spreadsheetData;
        const activeSheetName = gridRef.current?.getActiveSheetName() || "Sheet1";
        const prunedAssets = pruneUnreferencedMedia(stateRef.current.workbookAssets, currentData);

        let blob: Blob;
        let ext: string;
        let mimeType: string;
        let xlsxSaveMode: XlsxSaveMode | undefined;
        const hadImportedSource = Boolean(xlsxSourceRef.current);

        if (format === "xlsx") {
          const result = exportWorkbookToXlsx(currentData, prunedAssets, {
            xlsxSource: xlsxSourceRef.current,
            sheetStructureMutated: sheetStructureMutatedRef.current,
          });
          blob = result.blob;
          xlsxSaveMode = result.mode;
          ext = ".xlsx";
          mimeType = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet";
        } else {
          const wb = xSpreadsheetToWorkbook(currentData);
          if (format === "csv") {
            blob = workbookToCsvBlob(wb, activeSheetName);
            ext = ".csv";
            mimeType = "text/csv";
          } else if (format === "json") {
            blob = workbookToJsonBlob(wb, activeSheetName);
            ext = ".json";
            mimeType = "application/json";
          } else {
            blob = workbookToHtmlBlob(wb, activeSheetName);
            ext = ".html";
            mimeType = "text/html";
          }
        }

        const baseName = stateRef.current.filename.replace(/\.[^.]+$/, "") || "Spreadsheet";
        const targetName = `${baseName}${ext}`;

        if ("showSaveFilePicker" in window) {
          try {
            const savePicker = (
              window as Window & {
                showSaveFilePicker: (opts?: Record<string, unknown>) => Promise<{
                  createWritable: () => Promise<{
                    write: (data: Blob) => Promise<void>;
                    close: () => Promise<void>;
                  }>;
                }>;
              }
            ).showSaveFilePicker;
            const handle = await savePicker({
              suggestedName: targetName,
              types: [
                { description: `${format.toUpperCase()} file`, accept: { [mimeType]: [ext] } },
              ],
            });
            const writable = await handle.createWritable();
            await writable.write(blob);
            await writable.close();
            dirtyRef.current = false;
            if (format === "xlsx" && hadImportedSource && xlsxSaveMode === "rebuild") {
              showToast(
                `Saved "${targetName}" using standard rebuild (some original Excel styling may simplify)`,
                { tone: "warning", durationMs: 8000 },
              );
            } else {
              showToast(`Saved "${targetName}" to your device`);
            }
            return;
          } catch (pickerErr) {
            if (pickerErr instanceof Error && pickerErr.name === "AbortError") return;
          }
        }

        triggerBlobDownload(blob, targetName);
        dirtyRef.current = false;
        if (format === "xlsx" && hadImportedSource && xlsxSaveMode === "rebuild") {
          showToast(
            `Saved "${targetName}" using standard rebuild (some original Excel styling may simplify)`,
            { tone: "warning", durationMs: 8000 },
          );
        } else {
          showToast(`Saved "${targetName}" to your device`);
        }
      } catch (err) {
        const msg = err instanceof Error ? err.message : "Failed to export";
        showToast(`Export error: ${msg}`, { tone: "warning" });
      }
    },
    [showToast],
  );

  const handlePrint = useCallback(() => {
    const currentData = gridRef.current?.getData() || stateRef.current.spreadsheetData;
    const sheetIdx = gridRef.current?.getActiveSheetIndex() || 0;
    const selRange = gridRef.current?.getSelectedRange() || null;
    setPrintPayload({
      data: currentData,
      activeSheetIndex: sheetIdx,
      selectedRange: selRange,
    });
  }, []);

  const resetToWorkbook = useCallback(
    (sheets: XSpreadsheetData, name: string, toastText: string) => {
      const emptyAssets = createEmptyWorkbookAssets();
      const alreadyInEditor = stateRef.current.currentView === "editor";
      activeSheetIndexRef.current = 0;
      xlsxSourceRef.current = undefined;
      sheetStructureMutatedRef.current = false;
      setSpreadsheetData(sheets);
      setWorkbookAssets(emptyAssets);
      setClosedSheets([]);
      setFilename(name);
      setHasActiveSession(true);
      setRecoverableSnapshot(null);
      setCurrentView("editor");
      dirtyRef.current = false;
      sessionRevisionRef.current += 1;
      const rev = sessionRevisionRef.current;
      if (alreadyInEditor) {
        gridRef.current?.loadData(sheets, 0, emptyAssets);
      }
      void persistSnapshotImmediate(sheets, emptyAssets, name, 0, [], false, rev);
      showToast(toastText);
    },
    [persistSnapshotImmediate, showToast],
  );

  const handleNavigateHome = useCallback(() => {
    if (gridRef.current) {
      setSpreadsheetData(gridRef.current.getData());
      activeSheetIndexRef.current = gridRef.current.getActiveSheetIndex();
    }
    setCurrentView("home");
  }, []);

  const handleStartNewSpreadsheet = useCallback(() => {
    if (hasActiveSession) {
      setConfirmConfig({
        isOpen: true,
        title: "Create new spreadsheet?",
        description:
          "Any unsaved changes in your current workbook will be lost. Create a new blank sheet?",
        confirmLabel: "Create New",
        onConfirm: () => {
          setConfirmConfig(null);
          resetToWorkbook(
            [createEmptySheet("Sheet1")],
            "Untitled_Spreadsheet.xlsx",
            "Created new blank spreadsheet",
          );
        },
      });
    } else {
      resetToWorkbook(
        [createEmptySheet("Sheet1")],
        "Untitled_Spreadsheet.xlsx",
        "Created new blank spreadsheet",
      );
    }
  }, [hasActiveSession, resetToWorkbook]);

  const handleSelectTemplate = useCallback(
    (templateId: string) => {
      const tmpl = SAMPLE_TEMPLATES.find((t) => t.id === templateId);
      if (!tmpl) return;
      if (hasActiveSession) {
        setConfirmConfig({
          isOpen: true,
          title: `Load template "${tmpl.name}"?`,
          description: "Loading this template will replace your current spreadsheet data.",
          confirmLabel: "Load Template",
          isDestructive: false,
          onConfirm: () => {
            setConfirmConfig(null);
            resetToWorkbook(tmpl.data, tmpl.filename, `Loaded template: "${tmpl.name}"`);
          },
        });
      } else {
        resetToWorkbook(tmpl.data, tmpl.filename, `Loaded template: "${tmpl.name}"`);
      }
    },
    [hasActiveSession, resetToWorkbook],
  );

  const handleRequestNewSpreadsheet = useCallback(() => {
    setConfirmConfig({
      isOpen: true,
      title: "Create new spreadsheet?",
      description:
        "Any unsaved changes in your current workbook will be lost. Create a new blank sheet?",
      confirmLabel: "Create New",
      onConfirm: () => {
        setConfirmConfig(null);
        resetToWorkbook(
          [createEmptySheet("Sheet1")],
          "Untitled_Spreadsheet.xlsx",
          "Created new blank spreadsheet",
        );
      },
    });
  }, [resetToWorkbook]);

  const handleRequestClearSheet = useCallback(() => {
    setConfirmConfig({
      isOpen: true,
      title: "Clear active sheet?",
      description: "This will remove all rows, cells, and values from the current sheet.",
      confirmLabel: "Clear Sheet",
      onConfirm: () => {
        setConfirmConfig(null);
        gridRef.current?.clearCurrentSheet();
        scheduleAutosave();
        showToast("Cleared active sheet");
      },
    });
  }, [scheduleAutosave, showToast]);

  const handleRequestLoadTemplate = useCallback(
    (templateId: string) => {
      const tmpl = SAMPLE_TEMPLATES.find((t) => t.id === templateId);
      if (!tmpl) return;
      setConfirmConfig({
        isOpen: true,
        title: `Load template "${tmpl.name}"?`,
        description: "Loading this template will replace your current spreadsheet data.",
        confirmLabel: "Load Template",
        isDestructive: false,
        onConfirm: () => {
          setConfirmConfig(null);
          resetToWorkbook(tmpl.data, tmpl.filename, `Loaded template: "${tmpl.name}"`);
        },
      });
    },
    [resetToWorkbook],
  );

  const handleAllSheetsDeleted = useCallback(() => {
    if (autosaveTimerRef.current) {
      clearTimeout(autosaveTimerRef.current);
      autosaveTimerRef.current = null;
    }
    activeSheetIndexRef.current = 0;
    xlsxSourceRef.current = undefined;
    sheetStructureMutatedRef.current = false;
    dirtyRef.current = false;
    sessionRevisionRef.current += 1;
    savedRevisionRef.current = -1;
    inFlightRevisionRef.current = -1;
    setHasActiveSession(false);
    setRecoverableSnapshot(null);
    setClosedSheets([]);
    setSpreadsheetData([createEmptySheet("Sheet1")]);
    setWorkbookAssets(createEmptyWorkbookAssets());
    setFilename("Untitled_Spreadsheet.xlsx");
    setCurrentView("home");
    void clearSessionSnapshot();
    showToast("All sheets deleted. Returned to home screen.");
  }, [showToast]);

  const handleCommitCellText = useCallback(
    (newText: string) => {
      gridRef.current?.setCellText(activeCellRow, activeCellCol, newText);
      setActiveCellText(newText);
      scheduleAutosave();
    },
    [activeCellRow, activeCellCol, scheduleAutosave],
  );

  const handleFormulaBarEditStateChange = useCallback((state: FormulaBarEditState | null) => {
    gridRef.current?.setFormulaBarEditingState(state);
  }, []);

  const handleFormulaBarNavKey = useCallback((e: FormulaNavKeyEvent) => {
    return gridRef.current?.handleFormulaBarNavKey(e) ?? null;
  }, []);

  const handleCancelFormulaEdit = useCallback(() => {
    gridRef.current?.cancelActiveFormulaEdit();
  }, []);

  const handleFormulaBarPatch = useCallback((text: string, caretPos: number) => {
    formulaBarRef.current?.applyPointedRef(text, caretPos);
  }, []);

  const handleInsertFormula = useCallback(
    (formulaTemplate: string) => {
      if (formulaTemplate.endsWith("(")) {
        formulaBarRef.current?.startFormulaEdit(formulaTemplate);
        return;
      }
      gridRef.current?.setCellText(activeCellRow, activeCellCol, formulaTemplate);
      setActiveCellText(formulaTemplate);
      scheduleAutosave();
      showToast(`Inserted formula into ${activeCellCoord}`);
    },
    [activeCellRow, activeCellCol, activeCellCoord, scheduleAutosave, showToast],
  );

  const handleActiveCellChange = useCallback(
    (coord: string, text: string, rowIndex: number, colIndex: number) => {
      setActiveCellCoord(coord);
      setActiveCellText(text);
      setActiveCellRow(rowIndex);
      setActiveCellCol(colIndex);
    },
    [],
  );

  const handleDataChange = useCallback((newData: XSpreadsheetData) => {
    setSpreadsheetData((prev) => (prev === newData ? prev : newData));
  }, []);

  const handleFilenameChange = useCallback(
    (next: string) => {
      setFilename(next);
      scheduleAutosave();
    },
    [scheduleAutosave],
  );

  const handleOpenFileAction = useCallback(() => {
    void handleOpenFileClick();
  }, [handleOpenFileClick]);

  const handleExportAction = useCallback(
    (fmt: "xlsx" | "csv" | "json" | "html") => {
      void handleExport(fmt);
    },
    [handleExport],
  );

  const handleUndo = useCallback(() => {
    gridRef.current?.undo();
  }, []);

  const handleRedo = useCallback(() => {
    gridRef.current?.redo();
  }, []);

  const handleRequestDeleteSheet = useCallback(() => {
    gridRef.current?.deleteCurrentSheet();
  }, []);

  const handleOpenFindReplace = useCallback(() => {
    setIsFindReplaceOpen(true);
  }, []);

  const handleFlashFill = useCallback(() => {
    const res = gridRef.current?.flashFill();
    if (!res) return;
    if (res.edits.length > 0) {
      scheduleAutosave();
      showToast(
        `Flash Fill filled ${res.edits.length} ${res.edits.length === 1 ? "cell" : "cells"}`,
      );
    } else if (res.reason) {
      showToast(res.reason, { tone: "warning", durationMs: 6000 });
    }
  }, [scheduleAutosave, showToast]);

  const handleOpenFormulaGuide = useCallback(() => {
    setIsFormulaGuideOpen(true);
  }, []);

  const handleOpenPrivacyModal = useCallback(() => {
    setIsPrivacyModalOpen(true);
  }, []);

  const handleOpenShortcutsModal = useCallback(() => {
    setIsShortcutsModalOpen(true);
  }, []);

  const handleInsertImageInCell = useCallback(() => {
    triggerImagePick("in-cell");
  }, [triggerImagePick]);

  const handleInsertImageOverCell = useCallback(() => {
    triggerImagePick("over-cell");
  }, [triggerImagePick]);

  const handleFocusGrid = useCallback(() => {
    gridRef.current?.focusGrid();
  }, []);

  const handleInstallAction = useCallback(() => {
    void handleInstallClick();
  }, [handleInstallClick]);

  const handleJumpToCoord = useCallback((coord: string) => {
    return gridRef.current?.jumpToCellCoord(coord) ?? false;
  }, []);

  // Window-level drag & drop
  useEffect(() => {
    let dragCounter = 0;
    const onEnter = (e: DragEvent) => {
      e.preventDefault();
      dragCounter++;
      if (e.dataTransfer?.types?.includes("Files")) setIsDragging(true);
    };
    const onLeave = (e: DragEvent) => {
      e.preventDefault();
      dragCounter--;
      if (dragCounter <= 0) {
        setIsDragging(false);
        dragCounter = 0;
      }
    };
    const onOver = (e: DragEvent) => e.preventDefault();
    const onDrop = async (e: DragEvent) => {
      e.preventDefault();
      dragCounter = 0;
      setIsDragging(false);
      if (e.dataTransfer?.files && e.dataTransfer.files.length > 0) {
        await handleFileUpload(e.dataTransfer.files[0]);
      }
    };
    window.addEventListener("dragenter", onEnter);
    window.addEventListener("dragleave", onLeave);
    window.addEventListener("dragover", onOver);
    window.addEventListener("drop", onDrop);
    return () => {
      window.removeEventListener("dragenter", onEnter);
      window.removeEventListener("dragleave", onLeave);
      window.removeEventListener("dragover", onOver);
      window.removeEventListener("drop", onDrop);
    };
  }, [handleFileUpload]);

  // Stable window keyboard shortcuts (zero re-bind on cell edits)
  const shortcutHandlersRef = useRef({
    handleExport,
    handleOpenFileClick,
    handlePrint,
    handleRestoreClosedSheet,
    handleFlashFill,
  });
  useEffect(() => {
    shortcutHandlersRef.current = {
      handleExport,
      handleOpenFileClick,
      handlePrint,
      handleRestoreClosedSheet,
      handleFlashFill,
    };
  });

  useEffect(() => {
    const onKeyDown = (e: KeyboardEvent) => {
      if (document.querySelector("dialog[open]")) return;
      const activeEl = document.activeElement;
      if (
        e.key === "Escape" &&
        activeEl instanceof HTMLTextAreaElement &&
        activeEl.closest(".ws-overlay-viewport")
      ) {
        return;
      }
      const isCmdOrCtrl = e.metaKey || e.ctrlKey;
      const key = e.key.toLowerCase();
      const inEditor = stateRef.current.currentView === "editor";

      const isEditable =
        activeEl instanceof HTMLElement &&
        !activeEl.closest(".hide-input") &&
        (activeEl.tagName === "INPUT" ||
          activeEl.tagName === "TEXTAREA" ||
          activeEl.tagName === "SELECT" ||
          activeEl.isContentEditable);

      if (isCmdOrCtrl && !e.shiftKey && key === "e" && inEditor) {
        if (!isEditable) {
          e.preventDefault();
          shortcutHandlersRef.current.handleFlashFill();
        }
      } else if (isCmdOrCtrl && e.shiftKey && key === "t" && inEditor) {
        if (!isEditable) {
          e.preventDefault();
          shortcutHandlersRef.current.handleRestoreClosedSheet();
        }
      } else if (isCmdOrCtrl && !e.shiftKey && key === "s" && inEditor) {
        e.preventDefault();
        void shortcutHandlersRef.current.handleExport("xlsx");
      } else if (isCmdOrCtrl && !e.shiftKey && key === "o") {
        e.preventDefault();
        void shortcutHandlersRef.current.handleOpenFileClick();
      } else if (isCmdOrCtrl && !e.shiftKey && key === "f" && inEditor) {
        e.preventDefault();
        setIsFindReplaceOpen(true);
      } else if (isCmdOrCtrl && !e.shiftKey && key === "p" && inEditor) {
        e.preventDefault();
        shortcutHandlersRef.current.handlePrint();
      } else if (isCmdOrCtrl && !e.shiftKey && key === "g" && inEditor) {
        e.preventDefault();
        formulaBarRef.current?.focusCoordInput();
      }
    };
    window.addEventListener("keydown", onKeyDown);
    return () => window.removeEventListener("keydown", onKeyDown);
  }, []);

  return (
    <div className="w-full h-full flex flex-col overflow-hidden bg-surface font-sans text-ink">
      {/* Hidden local file inputs */}
      <input
        type="file"
        ref={fileInputRef}
        onChange={(e) => void handleFileInputChange(e)}
        accept=".xlsx,.xls,.csv,.tsv,.ods"
        className="hidden"
        aria-hidden="true"
        tabIndex={-1}
      />
      <input
        type="file"
        ref={imageInputRef}
        onChange={(e) => void handleImageInputChange(e)}
        accept="image/png,image/jpeg,image/webp,image/gif"
        className="hidden"
        aria-hidden="true"
        tabIndex={-1}
      />

      {currentView === "home" ? (
        <HomeScreen
          onNewSpreadsheet={handleStartNewSpreadsheet}
          onOpenFileClick={handleOpenFileAction}
          onSelectTemplate={handleSelectTemplate}
          hasActiveSession={hasActiveSession}
          activeFilename={filename}
          onResumeEditing={() => setCurrentView("editor")}
          recoverableSession={recoverableSummary}
          onRestoreSession={handleRestoreSession}
          onDiscardRecovery={handleDiscardRecovery}
          themePreference={themePreference}
          onThemeChange={handleThemeChange}
          onOpenPrivacyModal={handleOpenPrivacyModal}
          onOpenShortcutsModal={handleOpenShortcutsModal}
          deferredInstallPrompt={deferredInstallPrompt}
          onInstallClick={handleInstallAction}
          onDropFile={(f) => void handleFileUpload(f)}
        />
      ) : (
        <>
          <Header
            filename={filename}
            onFilenameChange={handleFilenameChange}
            onNavigateHome={handleNavigateHome}
            onRequestNewSpreadsheet={handleRequestNewSpreadsheet}
            onOpenFileClick={handleOpenFileAction}
            onExport={handleExportAction}
            onPrint={handlePrint}
            onUndo={handleUndo}
            onRedo={handleRedo}
            onRequestClearSheet={handleRequestClearSheet}
            onRequestDeleteSheet={handleRequestDeleteSheet}
            onOpenFindReplace={handleOpenFindReplace}
            onFlashFill={handleFlashFill}
            onOpenFormulaGuide={handleOpenFormulaGuide}
            onOpenPrivacyModal={handleOpenPrivacyModal}
            onOpenShortcutsModal={handleOpenShortcutsModal}
            onRequestLoadTemplate={handleRequestLoadTemplate}
            closedSheetCount={closedSheets.length}
            onRestoreClosedSheet={handleRestoreClosedSheet}
            onInsertImageInCell={handleInsertImageInCell}
            onInsertImageOverCell={handleInsertImageOverCell}
            onInsertTextbox={handleInsertTextbox}
            themePreference={themePreference}
            onThemeChange={handleThemeChange}
            onFocusGrid={handleFocusGrid}
            deferredInstallPrompt={deferredInstallPrompt}
            onInstallClick={handleInstallAction}
          />

          <FormulaBar
            ref={formulaBarRef}
            activeCellCoord={activeCellCoord}
            activeCellText={activeCellText}
            onCommitCellText={handleCommitCellText}
            onFormulaEditStateChange={handleFormulaBarEditStateChange}
            onFormulaNavKey={handleFormulaBarNavKey}
            onCancelFormulaEdit={handleCancelFormulaEdit}
            onOpenFormulaGuide={handleOpenFormulaGuide}
            onJumpToCoord={handleJumpToCoord}
            onFocusGrid={handleFocusGrid}
            selectionStats={selectionStats}
          />

          <main className="flex-1 w-full relative flex flex-col overflow-hidden">
            <SpreadsheetGrid
              ref={gridRef}
              initialData={spreadsheetData}
              initialActiveSheetIndex={activeSheetIndexRef.current}
              assets={workbookAssets}
              onAssetsChange={setWorkbookAssets}
              onDataChange={handleDataChange}
              onSheetDirty={scheduleAutosave}
              onSheetAdded={handleSheetAdded}
              onSheetDeleted={handleSheetDeleted}
              onActiveSheetChange={(idx) => {
                activeSheetIndexRef.current = idx;
              }}
              onActiveCellChange={handleActiveCellChange}
              onSelectionStatsChange={setSelectionStats}
              onFormulaBarPatch={handleFormulaBarPatch}
              onPrintRequest={handlePrint}
              onAllSheetsDeleted={handleAllSheetsDeleted}
              onAnnounce={announce}
              canvasTheme={canvasTheme}
            />
          </main>
        </>
      )}

      <DragDropOverlay isDragging={isDragging} />

      {/* Conditional mounting of lazy dialogs */}
      <Suspense fallback={null}>
        {printPayload && (
          <PrintDialog
            isOpen={true}
            onClose={() => setPrintPayload(null)}
            data={printPayload.data}
            activeSheetIndex={printPayload.activeSheetIndex}
            selectedRange={printPayload.selectedRange}
            filename={filename}
            assets={workbookAssets}
          />
        )}

        {isFindReplaceOpen && (
          <FindReplaceDialog
            isOpen={true}
            onClose={() => setIsFindReplaceOpen(false)}
            spreadsheetData={gridRef.current?.getData() ?? spreadsheetData}
            onSelectCell={(sheetIdx, r, c) => gridRef.current?.selectCell(sheetIdx, r, c)}
            onUpdateData={(newData, msg) => {
              gridRef.current?.loadData(newData);
              setSpreadsheetData(newData);
              scheduleAutosave();
              if (msg) showToast(msg);
            }}
          />
        )}

        {isFormulaGuideOpen && (
          <FormulaGuideDialog
            isOpen={true}
            onClose={() => setIsFormulaGuideOpen(false)}
            onInsertFormula={handleInsertFormula}
          />
        )}

        {isPrivacyModalOpen && (
          <PrivacyDialog isOpen={true} onClose={() => setIsPrivacyModalOpen(false)} />
        )}

        {isShortcutsModalOpen && (
          <ShortcutsDialog isOpen={true} onClose={() => setIsShortcutsModalOpen(false)} />
        )}

        {confirmConfig && (
          <ConfirmDialog
            isOpen={confirmConfig.isOpen}
            title={confirmConfig.title}
            description={confirmConfig.description}
            confirmLabel={confirmConfig.confirmLabel}
            isDestructive={confirmConfig.isDestructive}
            onConfirm={confirmConfig.onConfirm}
            onCancel={() => setConfirmConfig(null)}
          />
        )}
      </Suspense>

      <RecoveryToast toast={toast} onDismiss={handleDismissToast} />

      {/* Polite global screen-reader announcer */}
      <div className="sr-only" role="status" aria-live="polite" aria-atomic="true">
        {announcement}
      </div>
    </div>
  );
}

export default App;
