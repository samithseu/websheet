import React, { useState } from "react";
import { autoCloseParentheses } from "../utils/spreadsheetConverter";

export interface SelectionStats {
  count: number;
  numericCount: number;
  sum: number;
  avg: number;
  min: number;
  max: number;
}

interface FormulaBarProps {
  activeCellCoord: string;
  activeCellText: string;
  onCommitCellText: (text: string) => void;
  onTextChange?: (text: string) => void;
  onOpenFormulaGuide: () => void;
  onJumpToCoord?: (coord: string) => boolean;
  onFocusGrid?: () => void;
  selectionStats: SelectionStats | null;
}

export const FormulaBar: React.FC<FormulaBarProps> = React.memo(function FormulaBar({
  activeCellCoord,
  activeCellText,
  onCommitCellText,
  onTextChange,
  onOpenFormulaGuide,
  onJumpToCoord,
  onFocusGrid,
  selectionStats,
}) {
  const [textDraft, setTextDraft] = useState<{
    coord: string;
    baseText: string;
    value: string;
  } | null>(null);
  const [coordDraftState, setCoordDraftState] = useState<{
    coord: string;
    value: string;
  } | null>(null);

  const inputText =
    textDraft && textDraft.coord === activeCellCoord && textDraft.baseText === activeCellText
      ? textDraft.value
      : activeCellText;

  const coordDraft =
    coordDraftState && coordDraftState.coord === activeCellCoord
      ? coordDraftState.value
      : activeCellCoord || "A1";

  const handleFormulaKeyDown = (e: React.KeyboardEvent<HTMLInputElement>) => {
    if (e.key === "Enter") {
      e.preventDefault();
      e.stopPropagation();
      const closed = autoCloseParentheses(inputText);
      setTextDraft(null);
      onCommitCellText(closed);
      const target = e.currentTarget;
      requestAnimationFrame(() => {
        if (document.activeElement === target) onFocusGrid?.();
      });
    } else if (e.key === "Escape") {
      e.preventDefault();
      e.stopPropagation();
      setTextDraft(null);
      const target = e.currentTarget;
      requestAnimationFrame(() => {
        if (document.activeElement === target) onFocusGrid?.();
      });
    }
  };

  const handleFormulaBlur = () => {
    if (inputText !== activeCellText) {
      const textToCommit = inputText.startsWith("=") ? autoCloseParentheses(inputText) : inputText;
      onCommitCellText(textToCommit);
    }
    setTextDraft(null);
  };

  const handleCoordKeyDown = (e: React.KeyboardEvent<HTMLInputElement>) => {
    if (e.key === "Enter") {
      e.preventDefault();
      e.stopPropagation();
      onJumpToCoord?.(coordDraft);
      setCoordDraftState(null);
      const target = e.currentTarget;
      requestAnimationFrame(() => {
        if (document.activeElement === target) onFocusGrid?.();
      });
    } else if (e.key === "Escape") {
      e.preventDefault();
      e.stopPropagation();
      setCoordDraftState(null);
      const target = e.currentTarget;
      requestAnimationFrame(() => {
        if (document.activeElement === target) onFocusGrid?.();
      });
    }
  };

  const formatNumber = (num: number) => {
    if (Number.isInteger(num)) return num.toLocaleString();
    return num.toLocaleString(undefined, { minimumFractionDigits: 0, maximumFractionDigits: 2 });
  };

  return (
    <div
      role="region"
      aria-label="Formula bar"
      className="no-print h-9 px-3 bg-paper border-b border-line flex items-center justify-between gap-2 sm:gap-3 shrink-0 text-xs"
    >
      {/* Left: Coordinate Jump + fx + Formula Input */}
      <div className="flex items-center gap-1.5 flex-1 max-w-4xl min-w-0">
        <label htmlFor="ws-cell-coord-input" className="sr-only">
          Active cell coordinate
        </label>
        <input
          id="ws-cell-coord-input"
          type="text"
          value={coordDraft}
          onChange={(e) => setCoordDraftState({ coord: activeCellCoord, value: e.target.value })}
          onKeyDown={handleCoordKeyDown}
          onBlur={() => setCoordDraftState(null)}
          aria-label="Active cell coordinate. Type a cell reference and press Enter to jump."
          className="h-6.5 w-16 sm:w-20 px-2 bg-surface border border-edge rounded-md font-mono font-medium text-ink text-center text-xs tracking-tight tabular-nums focus-visible:border-ink"
        />

        <button
          type="button"
          onClick={onOpenFormulaGuide}
          className="ui-btn-secondary ui-btn-sm min-h-6.5 h-6.5 px-2 font-mono text-xs text-[var(--accent-text)]"
          title="Insert formula or open formula guide"
          aria-label="Open formula guide"
        >
          fx
        </button>

        <div className="h-4 w-px bg-line mx-0.5" aria-hidden="true" />

        <label htmlFor="ws-formula-input" className="sr-only">
          Cell value or formula
        </label>
        <input
          id="ws-formula-input"
          type="text"
          value={inputText}
          onChange={(e) => {
            const val = e.target.value;
            setTextDraft({ coord: activeCellCoord, baseText: activeCellText, value: val });
            onTextChange?.(val);
          }}
          onKeyDown={handleFormulaKeyDown}
          onBlur={handleFormulaBlur}
          placeholder="Enter text, number, or formula starting with '='"
          className="flex-1 h-6.5 px-2.5 text-xs font-mono text-ink bg-paper border border-edge rounded-md placeholder:text-muted placeholder:font-sans min-w-0 focus-visible:border-ink"
        />
      </div>

      {/* Right: Selection Quick Statistics (accessible across viewports) */}
      {selectionStats && selectionStats.count > 1 && (
        <div
          aria-live="polite"
          className="flex items-center gap-2 text-[11px] text-muted bg-surface border border-line px-2.5 py-0.5 rounded-full shrink-0 font-mono tabular-nums"
        >
          <span>
            <span className="sr-only">Selected cells: </span>
            Cnt <strong className="text-ink font-medium">{selectionStats.count}</strong>
          </span>

          {selectionStats.numericCount > 0 && (
            <>
              <span className="hidden md:inline text-line" aria-hidden="true">
                |
              </span>
              <span className="hidden sm:inline">
                Sum{" "}
                <strong className="text-ink font-medium">{formatNumber(selectionStats.sum)}</strong>
              </span>
              <span className="hidden lg:inline text-line" aria-hidden="true">
                |
              </span>
              <span className="hidden lg:inline">
                Avg{" "}
                <strong className="text-ink font-medium">{formatNumber(selectionStats.avg)}</strong>
              </span>
              <span className="hidden xl:inline text-line" aria-hidden="true">
                |
              </span>
              <span className="hidden xl:inline">
                Min{" "}
                <strong className="text-ink font-medium">{formatNumber(selectionStats.min)}</strong>
              </span>
              <span className="hidden xl:inline text-line" aria-hidden="true">
                |
              </span>
              <span className="hidden xl:inline">
                Max{" "}
                <strong className="text-ink font-medium">{formatNumber(selectionStats.max)}</strong>
              </span>
            </>
          )}
        </div>
      )}
    </div>
  );
});
