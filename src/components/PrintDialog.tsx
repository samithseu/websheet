import React, { useState, useRef, useEffect, useMemo } from "react";
import {
  Printer,
  X,
  ChevronLeft,
  ChevronRight,
  ZoomIn,
  ZoomOut,
  Maximize2,
  FileSpreadsheet,
} from "lucide-react";
import * as XLSX from "xlsx";
import type { XSpreadsheetData } from "../types/spreadsheet";
import type { WorkbookAssets } from "../types/workbookAssets";
import {
  PRINT_PAPER_SIZES,
  PRINT_MARGIN_OPTIONS,
  type PrintConfig,
  type PrintScope,
  type PrintScaleMode,
  type CellRange,
  generatePrintPages,
  triggerIframePrint,
} from "../utils/printRenderer";
import { ensureWorkbookFontsLoaded } from "../utils/fontRegistry";

interface PrintDialogProps {
  isOpen: boolean;
  onClose: () => void;
  data: XSpreadsheetData;
  activeSheetIndex: number;
  selectedRange: CellRange | null;
  filename: string;
  assets?: WorkbookAssets;
}

export const PrintDialog: React.FC<PrintDialogProps> = ({
  isOpen,
  onClose,
  data,
  activeSheetIndex,
  selectedRange,
  filename,
  assets,
}) => {
  const dialogRef = useRef<HTMLDialogElement>(null);
  const invokerRef = useRef<HTMLElement | null>(null);
  const previewContainerRef = useRef<HTMLDivElement>(null);

  const [config, setConfig] = useState<PrintConfig>(() => {
    const isMultiCellSelection =
      selectedRange &&
      (selectedRange.sri !== selectedRange.eri || selectedRange.sci !== selectedRange.eci);
    return {
      paperSizeId: "letter",
      orientation: "portrait",
      marginId: "normal",
      customMarginInches: 0.5,
      scope: isMultiCellSelection ? "selection" : "active-sheet",
      scaleMode: "fit-width",
      showGridlines: true,
    };
  });

  const [currentPage, setCurrentPage] = useState<number>(1);
  const [zoom, setZoom] = useState<number>(0.65);
  const [assetUrlMap, setAssetUrlMap] = useState<Map<string, string>>(new Map());

  // Own & revoke ObjectURLs for embedded images during PrintDialog lifetime
  useEffect(() => {
    if (!isOpen || !assets) {
      setAssetUrlMap(new Map());
      return;
    }
    const next = new Map<string, string>();
    for (const [id, asset] of Object.entries(assets.media)) {
      next.set(
        id,
        URL.createObjectURL(new Blob([asset.bytes as BlobPart], { type: asset.mimeType })),
      );
    }
    setAssetUrlMap(next);
    return () => {
      for (const url of next.values()) {
        try {
          URL.revokeObjectURL(url);
        } catch {
          // ignore
        }
      }
    };
  }, [isOpen, assets]);

  const activeSheet = data[activeSheetIndex] || data[0];
  const activeSheetName = activeSheet?.name || "Sheet1";

  const selectionLabel = useMemo(() => {
    if (!selectedRange) return null;
    const startCoord = XLSX.utils.encode_cell({ r: selectedRange.sri, c: selectedRange.sci });
    const endCoord = XLSX.utils.encode_cell({ r: selectedRange.eri, c: selectedRange.eci });
    return startCoord === endCoord ? startCoord : `${startCoord}:${endCoord}`;
  }, [selectedRange]);

  useEffect(() => {
    const dialog = dialogRef.current;
    if (!dialog) return;

    if (isOpen) {
      invokerRef.current = document.activeElement as HTMLElement | null;
      if (!dialog.open) dialog.showModal();
      void ensureWorkbookFontsLoaded(data, assets);
    } else if (dialog.open) {
      dialog.close();
      invokerRef.current?.focus();
    }
  }, [isOpen, data, assets]);

  const pages = useMemo(() => {
    return generatePrintPages(data, activeSheetIndex, selectedRange, config, assets, assetUrlMap);
  }, [data, activeSheetIndex, selectedRange, config, assets, assetUrlMap]);

  const safeCurrentPage = Math.max(1, Math.min(currentPage, pages.length || 1));
  const currentPageData = pages[safeCurrentPage - 1] || pages[0];

  const handleAutoFitZoom = () => {
    if (!previewContainerRef.current || !currentPageData) return;
    const containerW = Math.max(120, previewContainerRef.current.clientWidth - 64);
    const containerH = Math.max(120, previewContainerRef.current.clientHeight - 64);
    const optimal = Math.max(
      0.3,
      Math.min(
        1.0,
        Math.min(containerW / currentPageData.widthPx, containerH / currentPageData.heightPx),
      ),
    );
    setZoom(parseFloat(optimal.toFixed(2)));
  };

  const handlePrint = () => {
    void triggerIframePrint(pages, config);
    onClose();
  };

  return (
    <dialog
      ref={dialogRef}
      aria-labelledby="print-dialog-title"
      onCancel={(e) => {
        e.preventDefault();
        onClose();
      }}
      onClick={(e) => {
        if (e.target === dialogRef.current) onClose();
      }}
      className="outline-none"
    >
      <div className="bg-paper rounded-2xl w-[96vw] max-w-6xl h-[92vh] flex flex-col overflow-hidden border border-edge shadow-xl">
        {/* Top Header */}
        <div className="h-14 px-4 sm:px-6 border-b border-line flex items-center justify-between bg-surface shrink-0 gap-2">
          <div className="flex items-center gap-3 min-w-0">
            <span className="ui-icon-tile text-[var(--accent)]">
              <Printer className="w-4 h-4" aria-hidden="true" />
            </span>
            <div className="min-w-0">
              <div className="flex items-center gap-2">
                <h2 id="print-dialog-title" className="font-medium text-sm text-ink tracking-tight">
                  Print settings
                </h2>
                <span className="ui-code hidden sm:inline text-[11px] truncate max-w-[200px]">
                  {filename}
                </span>
              </div>
              <p className="text-[11px] text-muted hidden sm:block">
                Configure page setup, embedded media, and export to PDF or printer
              </p>
            </div>
          </div>

          <div className="flex items-center gap-2 shrink-0">
            <button type="button" onClick={onClose} className="ui-btn-secondary ui-btn-sm">
              Cancel
            </button>
            <button
              type="button"
              onClick={handlePrint}
              className="ui-btn-primary ui-btn-sm gap-1.5"
            >
              <Printer className="w-3.5 h-3.5" aria-hidden="true" />
              <span className="hidden sm:inline">Print / Save as PDF</span>
              <span className="sm:hidden">Print</span>
            </button>
            <button
              type="button"
              onClick={onClose}
              aria-label="Close print dialog"
              className="ui-btn-icon touch-target text-muted hover:text-ink"
            >
              <X className="w-4 h-4" aria-hidden="true" />
            </button>
          </div>
        </div>

        {/* Body: stacks vertically on <640px mobile */}
        <div className="flex-1 flex flex-col sm:flex-row min-h-0 bg-fill">
          {/* Preview Pane */}
          <div className="flex-1 flex flex-col min-w-0 min-h-[240px]">
            <div className="h-10 px-4 bg-paper border-b border-line flex items-center justify-between text-xs text-ink-soft shrink-0">
              <div className="flex items-center gap-1">
                <button
                  type="button"
                  disabled={safeCurrentPage <= 1}
                  onClick={() => setCurrentPage(Math.max(1, safeCurrentPage - 1))}
                  className="ui-btn-icon touch-target h-7 w-7 disabled:opacity-30"
                  aria-label="Previous page"
                >
                  <ChevronLeft className="w-4 h-4" aria-hidden="true" />
                </button>
                <span aria-live="polite" className="font-mono text-[11px] tabular-nums text-ink">
                  Page {safeCurrentPage} of {pages.length}
                </span>
                <button
                  type="button"
                  disabled={safeCurrentPage >= pages.length}
                  onClick={() => setCurrentPage(Math.min(pages.length, safeCurrentPage + 1))}
                  className="ui-btn-icon touch-target h-7 w-7 disabled:opacity-30"
                  aria-label="Next page"
                >
                  <ChevronRight className="w-4 h-4" aria-hidden="true" />
                </button>
              </div>

              <div className="flex items-center gap-1">
                <button
                  type="button"
                  onClick={() => setZoom((z) => Math.max(0.25, parseFloat((z - 0.1).toFixed(2))))}
                  className="ui-btn-icon touch-target h-7 w-7"
                  aria-label="Zoom out"
                >
                  <ZoomOut className="w-4 h-4" aria-hidden="true" />
                </button>
                <span
                  aria-live="polite"
                  className="font-mono text-[11px] w-11 text-center tabular-nums"
                >
                  {Math.round(zoom * 100)}%
                </span>
                <button
                  type="button"
                  onClick={() => setZoom((z) => Math.min(1.5, parseFloat((z + 0.1).toFixed(2))))}
                  className="ui-btn-icon touch-target h-7 w-7"
                  aria-label="Zoom in"
                >
                  <ZoomIn className="w-4 h-4" aria-hidden="true" />
                </button>
                <button
                  type="button"
                  onClick={handleAutoFitZoom}
                  className="ui-btn-icon touch-target h-7 w-7 ml-1"
                  aria-label="Fit preview to view"
                >
                  <Maximize2 className="w-3.5 h-3.5" aria-hidden="true" />
                </button>
              </div>
            </div>

            <div
              ref={previewContainerRef}
              className="flex-1 overflow-auto p-6 flex items-center justify-center min-h-0"
            >
              {currentPageData ? (
                <div
                  className="bg-white border border-edge relative origin-center"
                  style={{
                    width: `${currentPageData.widthPx * zoom}px`,
                    height: `${currentPageData.heightPx * zoom}px`,
                    padding: `${currentPageData.paddingPx * zoom}px`,
                    boxSizing: "border-box",
                    overflow: "hidden",
                    boxShadow: "0 8px 24px -8px rgba(0,0,0,0.22)",
                  }}
                >
                  <div
                    style={{
                      transform: `scale(${zoom})`,
                      transformOrigin: "top left",
                      width: `${currentPageData.widthPx - 2 * currentPageData.paddingPx}px`,
                      height: `${currentPageData.heightPx - 2 * currentPageData.paddingPx}px`,
                      overflow: "hidden",
                    }}
                    dangerouslySetInnerHTML={{ __html: currentPageData.html }}
                  />
                </div>
              ) : (
                <div className="flex flex-col items-center justify-center text-muted gap-2">
                  <FileSpreadsheet className="w-10 h-10 stroke-1" aria-hidden="true" />
                  <p className="text-xs">No printable content found</p>
                </div>
              )}
            </div>
          </div>

          {/* Settings Sidebar */}
          <div className="w-full sm:w-80 border-t sm:border-t-0 sm:border-l border-line bg-paper p-5 overflow-y-auto shrink-0 flex flex-col gap-4 text-xs text-ink-soft">
            <h3 className="ui-eyebrow border-b border-line pb-2">Page Setup</h3>

            <div className="flex flex-col gap-1.5">
              <label htmlFor="ws-print-scope" className="font-medium text-ink">
                Print
              </label>
              <select
                id="ws-print-scope"
                value={config.scope}
                onChange={(e) => setConfig({ ...config, scope: e.target.value as PrintScope })}
                className="ui-select text-xs"
              >
                <option value="active-sheet">Current sheet ({activeSheetName})</option>
                {selectionLabel && (
                  <option value="selection">Selected cells ({selectionLabel})</option>
                )}
                <option value="workbook">Entire workbook ({data.length} sheets)</option>
              </select>
            </div>

            <div className="flex flex-col gap-1.5">
              <label htmlFor="ws-print-paper" className="font-medium text-ink">
                Paper size
              </label>
              <select
                id="ws-print-paper"
                value={config.paperSizeId}
                onChange={(e) => setConfig({ ...config, paperSizeId: e.target.value })}
                className="ui-select text-xs"
              >
                {PRINT_PAPER_SIZES.map((paper) => (
                  <option key={paper.id} value={paper.id}>
                    {paper.name}
                  </option>
                ))}
              </select>
            </div>

            <div className="flex flex-col gap-1.5">
              <span className="font-medium text-ink">Page orientation</span>
              <div className="ui-segmented w-full" role="group" aria-label="Page orientation">
                <button
                  type="button"
                  aria-pressed={config.orientation === "portrait"}
                  onClick={() => setConfig({ ...config, orientation: "portrait" })}
                  className="ui-segment flex-1 justify-center"
                >
                  Portrait
                </button>
                <button
                  type="button"
                  aria-pressed={config.orientation === "landscape"}
                  onClick={() => setConfig({ ...config, orientation: "landscape" })}
                  className="ui-segment flex-1 justify-center"
                >
                  Landscape
                </button>
              </div>
            </div>

            <div className="flex flex-col gap-1.5">
              <label htmlFor="ws-print-scale" className="font-medium text-ink">
                Scale
              </label>
              <select
                id="ws-print-scale"
                value={config.scaleMode}
                onChange={(e) =>
                  setConfig({ ...config, scaleMode: e.target.value as PrintScaleMode })
                }
                className="ui-select text-xs"
              >
                <option value="fit-width">Fit to width (Recommended)</option>
                <option value="normal">Normal (100%)</option>
                <option value="fit-page">Fit to page</option>
              </select>
            </div>

            <div className="flex flex-col gap-1.5">
              <label htmlFor="ws-print-margin" className="font-medium text-ink">
                Margins
              </label>
              <select
                id="ws-print-margin"
                value={config.marginId}
                onChange={(e) => setConfig({ ...config, marginId: e.target.value })}
                className="ui-select text-xs"
              >
                {PRINT_MARGIN_OPTIONS.map((margin) => (
                  <option key={margin.id} value={margin.id}>
                    {margin.name}
                  </option>
                ))}
              </select>

              {config.marginId === "custom" && (
                <div className="flex items-center gap-2 mt-1">
                  <label htmlFor="ws-print-custom-margin" className="text-[11px] text-muted">
                    Inches:
                  </label>
                  <input
                    id="ws-print-custom-margin"
                    type="number"
                    min="0"
                    max="3"
                    step="0.05"
                    value={config.customMarginInches ?? 0.5}
                    onChange={(e) => {
                      const val = parseFloat(e.target.value);
                      setConfig((prev) => ({
                        ...prev,
                        customMarginInches: isNaN(val) ? 0 : Math.max(0, Math.min(3, val)),
                      }));
                    }}
                    className="ui-input text-xs py-1 h-8"
                  />
                </div>
              )}
            </div>

            <div className="pt-2 border-t border-line">
              <label
                htmlFor="ws-print-gridlines"
                className="flex items-center gap-2 min-h-6 cursor-pointer text-ink"
              >
                <input
                  id="ws-print-gridlines"
                  type="checkbox"
                  checked={config.showGridlines}
                  onChange={(e) => setConfig({ ...config, showGridlines: e.target.checked })}
                  className="ui-check"
                />
                <span>Show gridlines</span>
              </label>
            </div>
          </div>
        </div>
      </div>
    </dialog>
  );
};
