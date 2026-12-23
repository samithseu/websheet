import React, { useState, useEffect, useRef, useMemo } from "react";
import { X, Search, ChevronDown, ChevronUp } from "lucide-react";
import type { XSpreadsheetData } from "../types/spreadsheet";
import {
  searchWorkbook,
  replaceSingleOccurrence,
  replaceAllOccurrences,
} from "../utils/findReplace";

interface FindReplaceDialogProps {
  isOpen: boolean;
  onClose: () => void;
  spreadsheetData: XSpreadsheetData;
  onSelectCell: (sheetIndex: number, rowIndex: number, colIndex: number) => void;
  onUpdateData: (newData: XSpreadsheetData, message?: string) => void;
}

export const FindReplaceDialog: React.FC<FindReplaceDialogProps> = ({
  isOpen,
  onClose,
  spreadsheetData,
  onSelectCell,
  onUpdateData,
}) => {
  const dialogRef = useRef<HTMLDialogElement>(null);
  const invokerRef = useRef<HTMLElement | null>(null);
  const [findText, setFindText] = useState("");
  const [replaceText, setReplaceText] = useState("");
  const [matchCase, setMatchCase] = useState(false);
  const [currentIndex, setCurrentIndex] = useState(0);
  const [statusMessage, setStatusMessage] = useState<string | null>(null);

  useEffect(() => {
    const dialog = dialogRef.current;
    if (!dialog) return;

    if (isOpen) {
      invokerRef.current = document.activeElement as HTMLElement | null;
      if (!dialog.open) dialog.showModal();
    } else if (dialog.open) {
      dialog.close();
      invokerRef.current?.focus();
    }
  }, [isOpen]);

  const handleClose = () => {
    setStatusMessage(null);
    onClose();
  };

  const matches = useMemo(() => {
    if (!isOpen || !findText.trim()) return [];
    return searchWorkbook(spreadsheetData, findText, matchCase);
  }, [isOpen, findText, matchCase, spreadsheetData]);

  const safeIndex = matches.length > 0 ? Math.min(currentIndex, matches.length - 1) : -1;

  const navigateToMatch = (idx: number) => {
    if (matches[idx]) {
      const m = matches[idx];
      onSelectCell(m.sheetIndex, m.rowIndex, m.colIndex);
    }
  };

  const handleNext = () => {
    if (matches.length === 0) return;
    const nextIdx = (safeIndex + 1) % matches.length;
    setCurrentIndex(nextIdx);
    navigateToMatch(nextIdx);
  };

  const handlePrev = () => {
    if (matches.length === 0) return;
    const prevIdx = (safeIndex - 1 + matches.length) % matches.length;
    setCurrentIndex(prevIdx);
    navigateToMatch(prevIdx);
  };

  const handleReplaceCurrent = () => {
    if (matches.length === 0 || safeIndex < 0) return;
    const currentMatch = matches[safeIndex];
    const updatedData = replaceSingleOccurrence(
      spreadsheetData,
      currentMatch,
      findText,
      replaceText,
      matchCase,
    );
    onUpdateData(updatedData, `Replaced cell ${currentMatch.cellRef}`);
    setStatusMessage(`Replaced cell ${currentMatch.cellRef}`);
  };

  const handleReplaceAll = () => {
    if (!findText.trim()) return;
    const { data: updatedData, count } = replaceAllOccurrences(
      spreadsheetData,
      findText,
      replaceText,
      matchCase,
    );
    const msg =
      count > 0
        ? `Replaced ${count} occurrence${count > 1 ? "s" : ""}`
        : "No occurrences found to replace";
    onUpdateData(updatedData, msg);
    setStatusMessage(msg);
  };

  return (
    <dialog
      ref={dialogRef}
      aria-labelledby="find-replace-title"
      onCancel={(e) => {
        e.preventDefault();
        handleClose();
      }}
      onClick={(e) => {
        if (e.target === dialogRef.current) handleClose();
      }}
      className="outline-none"
    >
      <div className="bg-paper rounded-2xl w-[92vw] max-w-md overflow-hidden border border-edge shadow-xl">
        {/* Header */}
        <div className="px-5 py-3.5 border-b border-line flex items-center justify-between bg-surface">
          <div className="flex items-center gap-2.5">
            <span className="ui-icon-tile text-[var(--accent)]">
              <Search className="w-3.5 h-3.5" aria-hidden="true" />
            </span>
            <h2 id="find-replace-title" className="text-sm font-medium text-ink tracking-tight">
              Find & Replace
            </h2>
          </div>
          <button
            type="button"
            onClick={handleClose}
            aria-label="Close find and replace dialog"
            className="ui-btn-icon touch-target text-muted hover:text-ink"
          >
            <X className="w-4 h-4" aria-hidden="true" />
          </button>
        </div>

        {/* Body */}
        <div className="p-5 space-y-4 text-xs">
          <div className="space-y-1.5">
            <label htmlFor="ws-find-input" className="font-medium text-ink block">
              Find
            </label>
            <div className="relative flex items-center">
              <input
                id="ws-find-input"
                type="text"
                value={findText}
                onChange={(e) => {
                  setFindText(e.target.value);
                  setCurrentIndex(0);
                }}
                onKeyDown={(e) => {
                  if (e.key === "Enter") handleNext();
                }}
                placeholder="Search text or formula..."
                className="ui-input pr-16 text-xs"
              />
              {findText.trim() && (
                <span
                  aria-live="polite"
                  className="ui-code absolute right-2 text-[10px] tabular-nums"
                >
                  {matches.length > 0 ? `${safeIndex + 1}/${matches.length}` : "0"}
                </span>
              )}
            </div>
          </div>

          <div className="space-y-1.5">
            <label htmlFor="ws-replace-input" className="font-medium text-ink block">
              Replace with
            </label>
            <input
              id="ws-replace-input"
              type="text"
              value={replaceText}
              onChange={(e) => setReplaceText(e.target.value)}
              placeholder="Replacement text..."
              className="ui-input text-xs"
            />
          </div>

          <div className="flex items-center justify-between pt-1">
            <label
              htmlFor="ws-match-case"
              className="flex items-center gap-2 min-h-6 cursor-pointer text-ink-soft"
            >
              <input
                id="ws-match-case"
                type="checkbox"
                checked={matchCase}
                onChange={(e) => {
                  setMatchCase(e.target.checked);
                  setCurrentIndex(0);
                }}
                className="ui-check"
              />
              <span>Match case</span>
            </label>

            <div className="flex items-center gap-1">
              <button
                type="button"
                onClick={handlePrev}
                disabled={matches.length === 0}
                className="ui-btn-secondary ui-btn-sm min-h-7 h-7 w-7 p-0 touch-target"
                title="Previous match"
                aria-label="Previous match"
              >
                <ChevronUp className="w-3.5 h-3.5" aria-hidden="true" />
              </button>
              <button
                type="button"
                onClick={handleNext}
                disabled={matches.length === 0}
                className="ui-btn-secondary ui-btn-sm min-h-7 h-7 w-7 p-0 touch-target"
                title="Next match"
                aria-label="Next match"
              >
                <ChevronDown className="w-3.5 h-3.5" aria-hidden="true" />
              </button>
            </div>
          </div>

          {matches.length > 0 && safeIndex >= 0 && (
            <div className="p-2.5 rounded-lg bg-surface border border-line text-ink-soft text-[11px] flex items-center justify-between">
              <span>
                Match at{" "}
                <strong className="text-ink font-medium">{matches[safeIndex].sheetName}</strong>,
                cell <code className="ui-code text-[11px]">{matches[safeIndex].cellRef}</code>
              </span>
              <button
                type="button"
                onClick={() => navigateToMatch(safeIndex)}
                className="ui-link min-h-6 px-1 text-[var(--accent)] font-medium"
              >
                Jump to cell
              </button>
            </div>
          )}

          {statusMessage && (
            <div
              role="status"
              aria-live="polite"
              className="p-2 text-center text-[11px] font-medium text-ink bg-surface border border-line rounded-lg"
            >
              {statusMessage}
            </div>
          )}
        </div>

        {/* Footer */}
        <div className="px-5 py-3 border-t border-line bg-surface flex items-center justify-between">
          <button type="button" onClick={handleClose} className="ui-btn-secondary ui-btn-sm">
            Close
          </button>
          <div className="flex items-center gap-2">
            <button
              type="button"
              onClick={handleReplaceCurrent}
              disabled={matches.length === 0}
              className="ui-btn-secondary ui-btn-sm"
            >
              Replace
            </button>
            <button
              type="button"
              onClick={handleReplaceAll}
              disabled={matches.length === 0}
              className="ui-btn-primary ui-btn-sm"
            >
              Replace All
            </button>
          </div>
        </div>
      </div>
    </dialog>
  );
};
