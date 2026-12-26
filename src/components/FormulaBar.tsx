import React, { forwardRef, useImperativeHandle, useMemo, useRef, useState } from "react";
import { autoCloseParentheses } from "../utils/spreadsheetConverter";
import type { FormulaCatalogEntry } from "../utils/formulaCatalog";
import {
  cycleReferenceAbsoluteMode,
  findRefTokenAtCaret,
  getActiveFormulaCall,
  getFormulaAutocompleteContext,
  isCaretAwaitingFormulaOperand,
  tokenizeFormulaForHighlight,
  type FormulaHighlightToken,
} from "../utils/formulaEditorHelper";
import { FormulaAssistPopover } from "./FormulaAssistPopover";

export interface SelectionStats {
  count: number;
  numericCount: number;
  sum: number;
  avg: number;
  min: number;
  max: number;
}

export interface FormulaBarHandle {
  focusCoordInput: () => void;
  applyPointedRef: (text: string, caretPos: number) => void;
  startFormulaEdit: (template: string) => void;
}

export interface FormulaBarEditState {
  isFocused: boolean;
  text: string;
  caretStart: number;
  caretEnd: number;
}

export interface FormulaNavKeyEvent {
  key: string;
  shiftKey: boolean;
  ctrlKey: boolean;
  metaKey: boolean;
  altKey: boolean;
}

interface FormulaBarProps {
  activeCellCoord: string;
  activeCellText: string;
  onCommitCellText: (text: string) => void;
  onFormulaEditStateChange?: (state: FormulaBarEditState | null) => void;
  onFormulaNavKey?: (e: FormulaNavKeyEvent) => { text: string; caretPos: number } | null;
  onCancelFormulaEdit?: () => void;
  onOpenFormulaGuide: () => void;
  onJumpToCoord?: (coord: string) => boolean;
  onFocusGrid?: () => void;
  selectionStats: SelectionStats | null;
}

function tokenClassName(tok: FormulaHighlightToken): string {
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
}

const POINT_NAV_KEYS = new Set([
  "ArrowUp",
  "ArrowDown",
  "ArrowLeft",
  "ArrowRight",
  "Home",
  "End",
  "PageUp",
  "PageDown",
]);

export const FormulaBar = React.memo(
  forwardRef<FormulaBarHandle, FormulaBarProps>(function FormulaBar(
    {
      activeCellCoord,
      activeCellText,
      onCommitCellText,
      onFormulaEditStateChange,
      onFormulaNavKey,
      onCancelFormulaEdit,
      onOpenFormulaGuide,
      onJumpToCoord,
      onFocusGrid,
      selectionStats,
    },
    ref,
  ) {
    const formulaInputRef = useRef<HTMLInputElement>(null);
    const coordInputRef = useRef<HTMLInputElement>(null);
    const mirrorRef = useRef<HTMLDivElement>(null);
    const modeRef = useRef<"point" | "edit">("point");

    const [textDraft, setTextDraft] = useState<{
      coord: string;
      baseText: string;
      value: string;
    } | null>(null);
    const [coordDraftState, setCoordDraftState] = useState<{
      coord: string;
      value: string;
    } | null>(null);
    const [isFocused, setIsFocused] = useState(false);
    const [caret, setCaret] = useState<{ start: number; end: number }>({ start: 0, end: 0 });
    const [anchorRect, setAnchorRect] = useState<{
      left: number;
      top: number;
      bottom: number;
      width: number;
    } | null>(null);
    const [activeSuggestionIndex, setActiveSuggestionIndex] = useState(0);
    const [isTooltipDismissed, setIsTooltipDismissed] = useState(false);

    const inputText =
      textDraft && textDraft.coord === activeCellCoord && textDraft.baseText === activeCellText
        ? textDraft.value
        : activeCellText;

    const isFormula = inputText.startsWith("=");

    const coordDraft =
      coordDraftState && coordDraftState.coord === activeCellCoord
        ? coordDraftState.value
        : activeCellCoord || "A1";

    const highlightResult = useMemo(
      () =>
        isFormula
          ? tokenizeFormulaForHighlight(inputText, isFocused ? caret.start : undefined)
          : null,
      [isFormula, inputText, isFocused, caret.start],
    );

    const autocomplete = useMemo(
      () => (isFocused && isFormula ? getFormulaAutocompleteContext(inputText, caret.start) : null),
      [isFocused, isFormula, inputText, caret.start],
    );

    const activeCall = useMemo(
      () => (isFocused && isFormula ? getActiveFormulaCall(inputText, caret.start) : null),
      [isFocused, isFormula, inputText, caret.start],
    );

    const syncMirrorScroll = () => {
      if (mirrorRef.current && formulaInputRef.current) {
        mirrorRef.current.scrollLeft = formulaInputRef.current.scrollLeft;
      }
    };

    const measureAnchor = () => {
      const el = formulaInputRef.current;
      if (!el) return;
      const r = el.getBoundingClientRect();
      setAnchorRect({ left: r.left, top: r.top, bottom: r.bottom, width: r.width });
    };

    const notifyEditState = (focused: boolean, text: string, start: number, end: number) => {
      onFormulaEditStateChange?.(
        focused ? { isFocused: true, text, caretStart: start, caretEnd: end } : null,
      );
    };

    const applyTextAndCaret = (nextText: string, nextCaret: number) => {
      setTextDraft({ coord: activeCellCoord, baseText: activeCellText, value: nextText });
      setCaret({ start: nextCaret, end: nextCaret });
      setIsTooltipDismissed(false);
      notifyEditState(true, nextText, nextCaret, nextCaret);
      requestAnimationFrame(() => {
        const el = formulaInputRef.current;
        if (el) {
          el.focus();
          el.setSelectionRange(nextCaret, nextCaret);
          syncMirrorScroll();
          measureAnchor();
        }
      });
    };

    useImperativeHandle(
      ref,
      () => ({
        focusCoordInput: () => {
          const el = coordInputRef.current;
          if (!el) return;
          el.focus();
          el.select();
        },
        applyPointedRef: (text: string, caretPos: number) => {
          modeRef.current = "point";
          setIsFocused(true);
          applyTextAndCaret(text, caretPos);
        },
        startFormulaEdit: (template: string) => {
          modeRef.current = "point";
          setIsFocused(true);
          setActiveSuggestionIndex(0);
          setIsTooltipDismissed(false);
          applyTextAndCaret(template, template.length);
        },
      }),
      // eslint-disable-next-line react-hooks/exhaustive-deps
      [activeCellCoord, activeCellText],
    );

    const handleSelectSuggestion = (entry: FormulaCatalogEntry) => {
      if (!autocomplete) return;
      const insertion = entry.params.length === 0 ? `${entry.name}()` : `${entry.name}(`;
      const nextText =
        inputText.slice(0, autocomplete.replaceStart) +
        insertion +
        inputText.slice(autocomplete.replaceEnd);
      const nextCaret = autocomplete.replaceStart + insertion.length;
      setActiveSuggestionIndex(0);
      modeRef.current = "point";
      applyTextAndCaret(nextText, nextCaret);
    };

    const handleFormulaKeyDown = (e: React.KeyboardEvent<HTMLInputElement>) => {
      if (e.nativeEvent.isComposing) return;
      const hasAutocomplete = Boolean(autocomplete && autocomplete.matches.length > 0);
      const clampedIdx = hasAutocomplete
        ? Math.max(0, Math.min(activeSuggestionIndex, autocomplete!.matches.length - 1))
        : 0;

      if (hasAutocomplete) {
        if (e.key === "ArrowDown") {
          e.preventDefault();
          e.stopPropagation();
          setActiveSuggestionIndex((clampedIdx + 1) % autocomplete!.matches.length);
          return;
        }
        if (e.key === "ArrowUp") {
          e.preventDefault();
          e.stopPropagation();
          setActiveSuggestionIndex(
            (clampedIdx - 1 + autocomplete!.matches.length) % autocomplete!.matches.length,
          );
          return;
        }
        if ((e.key === "Tab" || e.key === "Enter") && !e.ctrlKey && !e.metaKey && !e.altKey) {
          e.preventDefault();
          e.stopPropagation();
          handleSelectSuggestion(autocomplete!.matches[clampedIdx]);
          return;
        }
      }

      if (e.key === "F2" && !e.ctrlKey && !e.metaKey && !e.altKey) {
        e.preventDefault();
        e.stopPropagation();
        modeRef.current = modeRef.current === "point" ? "edit" : "point";
        return;
      }

      if (e.key === "F4" && isFormula && !e.ctrlKey && !e.metaKey && !e.altKey) {
        const el = e.currentTarget;
        const pos = el.selectionStart ?? caret.start;
        const refTok = findRefTokenAtCaret(inputText, pos);
        if (refTok) {
          e.preventDefault();
          e.stopPropagation();
          const cycled = cycleReferenceAbsoluteMode(refTok.text);
          const nextText = inputText.slice(0, refTok.start) + cycled + inputText.slice(refTok.end);
          const nextPos = refTok.start + cycled.length;
          applyTextAndCaret(nextText, nextPos);
          return;
        }
      }

      // Formula keyboard pointing when awaiting operand or in point mode
      if (
        isFormula &&
        !hasAutocomplete &&
        onFormulaNavKey &&
        modeRef.current === "point" &&
        (POINT_NAV_KEYS.has(e.key) || ((e.ctrlKey || e.metaKey || e.shiftKey) && e.key === " "))
      ) {
        const navRes = onFormulaNavKey({
          key: e.key,
          shiftKey: e.shiftKey,
          ctrlKey: e.ctrlKey,
          metaKey: e.metaKey,
          altKey: e.altKey,
        });
        if (navRes) {
          e.preventDefault();
          e.stopPropagation();
          applyTextAndCaret(navRes.text, navRes.caretPos);
          return;
        }
      }

      if (e.key === "Enter") {
        e.preventDefault();
        e.stopPropagation();
        const closed = isFormula ? autoCloseParentheses(inputText) : inputText;
        setTextDraft(null);
        setIsFocused(false);
        notifyEditState(false, "", 0, 0);
        onCancelFormulaEdit?.();
        onCommitCellText(closed);
        const target = e.currentTarget;
        requestAnimationFrame(() => {
          if (document.activeElement === target) onFocusGrid?.();
        });
      } else if (e.key === "Escape") {
        e.preventDefault();
        e.stopPropagation();
        if (hasAutocomplete || (activeCall && !isTooltipDismissed)) {
          setIsTooltipDismissed(true);
          return;
        }
        setTextDraft(null);
        setIsFocused(false);
        notifyEditState(false, "", 0, 0);
        onCancelFormulaEdit?.();
        const target = e.currentTarget;
        requestAnimationFrame(() => {
          if (document.activeElement === target) onFocusGrid?.();
        });
      }
    };

    const handleFormulaBlur = () => {
      if (inputText !== activeCellText) {
        const textToCommit = inputText.startsWith("=")
          ? autoCloseParentheses(inputText)
          : inputText;
        onCommitCellText(textToCommit);
      }
      setTextDraft(null);
      setIsFocused(false);
      notifyEditState(false, "", 0, 0);
      onCancelFormulaEdit?.();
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

    const syncCaretFromEvent = (el: HTMLInputElement) => {
      const start = el.selectionStart ?? el.value.length;
      const end = el.selectionEnd ?? start;
      setCaret({ start, end });
      syncMirrorScroll();
      measureAnchor();
      if (el.value.startsWith("=") && isCaretAwaitingFormulaOperand(el.value, start)) {
        modeRef.current = "point";
      }
      notifyEditState(true, el.value, start, end);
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
            Active cell coordinate or range
          </label>
          <input
            ref={coordInputRef}
            id="ws-cell-coord-input"
            type="text"
            value={coordDraft}
            onChange={(e) => setCoordDraftState({ coord: activeCellCoord, value: e.target.value })}
            onKeyDown={handleCoordKeyDown}
            onBlur={() => setCoordDraftState(null)}
            aria-label="Active cell coordinate or range. Type a cell or range like A1:D10 and press Enter to jump."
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
          <div className="ws-formula-input-wrap">
            {isFormula && highlightResult && (
              <div ref={mirrorRef} className="ws-formula-mirror" aria-hidden="true">
                {highlightResult.tokens.map((tok) => (
                  <span key={tok.start} className={tokenClassName(tok)}>
                    {tok.text}
                  </span>
                ))}
              </div>
            )}
            <input
              ref={formulaInputRef}
              id="ws-formula-input"
              type="text"
              value={inputText}
              onFocus={(e) => {
                setIsFocused(true);
                setIsTooltipDismissed(false);
                modeRef.current = isCaretAwaitingFormulaOperand(
                  e.currentTarget.value,
                  e.currentTarget.selectionStart ?? e.currentTarget.value.length,
                )
                  ? "point"
                  : "edit";
                syncCaretFromEvent(e.currentTarget);
              }}
              onChange={(e) => {
                const val = e.target.value;
                const start = e.target.selectionStart ?? val.length;
                const end = e.target.selectionEnd ?? start;
                setTextDraft({ coord: activeCellCoord, baseText: activeCellText, value: val });
                setCaret({ start, end });
                setActiveSuggestionIndex(0);
                setIsTooltipDismissed(false);
                if (val.startsWith("=") && isCaretAwaitingFormulaOperand(val, start)) {
                  modeRef.current = "point";
                }
                syncMirrorScroll();
                measureAnchor();
                notifyEditState(true, val, start, end);
              }}
              onSelect={(e) => syncCaretFromEvent(e.currentTarget)}
              onKeyUp={(e) => syncCaretFromEvent(e.currentTarget)}
              onClick={(e) => syncCaretFromEvent(e.currentTarget)}
              onScroll={syncMirrorScroll}
              onKeyDown={handleFormulaKeyDown}
              onBlur={handleFormulaBlur}
              placeholder="Enter text, number, or formula starting with '='"
              className={`flex-1 h-6.5 px-2.5 text-xs font-mono text-ink bg-paper border border-edge rounded-md placeholder:text-muted placeholder:font-sans min-w-0 focus-visible:border-ink ${
                isFormula ? "ws-formula-input--highlighted" : ""
              }`}
            />
          </div>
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
                  <strong className="text-ink font-medium">
                    {formatNumber(selectionStats.sum)}
                  </strong>
                </span>
                <span className="hidden lg:inline text-line" aria-hidden="true">
                  |
                </span>
                <span className="hidden lg:inline">
                  Avg{" "}
                  <strong className="text-ink font-medium">
                    {formatNumber(selectionStats.avg)}
                  </strong>
                </span>
                <span className="hidden xl:inline text-line" aria-hidden="true">
                  |
                </span>
                <span className="hidden xl:inline">
                  Min{" "}
                  <strong className="text-ink font-medium">
                    {formatNumber(selectionStats.min)}
                  </strong>
                </span>
                <span className="hidden xl:inline text-line" aria-hidden="true">
                  |
                </span>
                <span className="hidden xl:inline">
                  Max{" "}
                  <strong className="text-ink font-medium">
                    {formatNumber(selectionStats.max)}
                  </strong>
                </span>
              </>
            )}
          </div>
        )}

        <FormulaAssistPopover
          anchorRect={isFocused && isFormula ? anchorRect : null}
          autocomplete={autocomplete}
          activeCall={activeCall}
          activeSuggestionIndex={activeSuggestionIndex}
          isTooltipDismissed={isTooltipDismissed}
          onSelectSuggestion={handleSelectSuggestion}
          onHoverSuggestion={setActiveSuggestionIndex}
          onDismissTooltip={() => setIsTooltipDismissed(true)}
        />
      </div>
    );
  }),
);
