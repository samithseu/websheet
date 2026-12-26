import React, { useEffect, useLayoutEffect, useRef, useState } from "react";
import { X } from "lucide-react";
import type { FormulaCatalogEntry } from "../utils/formulaCatalog";
import type { ActiveFormulaCall, FormulaAutocompleteContext } from "../utils/formulaEditorHelper";

export interface FormulaAssistPopoverProps {
  /** Viewport-relative bounding rect of the anchor input/textarea */
  anchorRect: { left: number; top: number; bottom: number; width: number } | null;
  autocomplete: FormulaAutocompleteContext | null;
  activeCall: ActiveFormulaCall | null;
  activeSuggestionIndex: number;
  isTooltipDismissed: boolean;
  onSelectSuggestion: (entry: FormulaCatalogEntry) => void;
  onHoverSuggestion: (index: number) => void;
  onDismissTooltip: () => void;
}

export const FormulaAssistPopover: React.FC<FormulaAssistPopoverProps> = React.memo(
  function FormulaAssistPopover({
    anchorRect,
    autocomplete,
    activeCall,
    activeSuggestionIndex,
    isTooltipDismissed,
    onSelectSuggestion,
    onHoverSuggestion,
    onDismissTooltip,
  }) {
    const popoverRef = useRef<HTMLDivElement>(null);
    const [pos, setPos] = useState<{ left: number; top: number }>({ left: 8, top: 8 });

    const showAutocomplete = Boolean(autocomplete && autocomplete.matches.length > 0);
    const showTooltip = Boolean(!showAutocomplete && activeCall && !isTooltipDismissed);
    const isVisible = Boolean(anchorRect && (showAutocomplete || showTooltip));

    useEffect(() => {
      const el = popoverRef.current;
      if (!el) return;
      const supportsPopover = "showPopover" in el && typeof el.showPopover === "function";
      if (!supportsPopover) return;
      try {
        if (isVisible) {
          if (!el.matches(":popover-open")) el.showPopover();
        } else if (el.matches(":popover-open")) {
          el.hidePopover();
        }
      } catch {
        // Ignore invalid popover state transitions
      }
      return () => {
        try {
          if (el.matches(":popover-open")) el.hidePopover();
        } catch {
          // Ignore unmount cleanup errors
        }
      };
    }, [isVisible]);

    useLayoutEffect(() => {
      if (!isVisible || !anchorRect) return;
      const el = popoverRef.current;
      const vw = window.innerWidth;
      const vh = window.innerHeight;
      const popWidth = el?.offsetWidth || 320;
      const popHeight = el?.offsetHeight || 120;

      const left = Math.max(8, Math.min(anchorRect.left, vw - popWidth - 8));
      let top = anchorRect.bottom + 6;
      if (top + popHeight > vh - 12) {
        const above = anchorRect.top - popHeight - 6;
        if (above >= 8) top = above;
      }
      setPos({ left, top });
    }, [
      isVisible,
      anchorRect,
      showAutocomplete,
      showTooltip,
      autocomplete?.query,
      activeCall?.entry.name,
      activeCall?.activeParamIndex,
    ]);

    if (!isVisible) return null;

    const activeParam =
      activeCall && activeCall.activeParamIndex >= 0
        ? activeCall.entry.params[activeCall.activeParamIndex]
        : null;

    return (
      <div
        ref={popoverRef}
        {...({ popover: "manual" } as Record<string, string>)}
        className="ws-formula-assist text-xs"
        style={{
          left: `${pos.left}px`,
          top: `${pos.top}px`,
          minWidth: showAutocomplete ? "280px" : "260px",
        }}
        onMouseDown={(e) => e.preventDefault()}
      >
        {showAutocomplete && autocomplete ? (
          <ul
            role="listbox"
            aria-label="Formula suggestions"
            className="max-h-64 overflow-y-auto py-1 m-0 list-none"
          >
            {autocomplete.matches.map((entry, idx) => {
              const selected = idx === activeSuggestionIndex;
              return (
                <li
                  key={entry.name}
                  role="option"
                  aria-selected={selected}
                  onMouseEnter={() => onHoverSuggestion(idx)}
                  onMouseDown={(e) => {
                    e.preventDefault();
                    onSelectSuggestion(entry);
                  }}
                  className={`px-2.5 py-1.5 cursor-pointer flex flex-col gap-0.5 ${
                    selected ? "bg-[var(--accent-tint)] text-ink" : "text-ink-soft hover:bg-fill"
                  }`}
                >
                  <div className="flex items-center justify-between gap-2">
                    <span className="font-mono font-semibold text-ink">{entry.name}</span>
                    <span className="ui-badge text-[10px] shrink-0">{entry.category}</span>
                  </div>
                  <div className="font-mono text-[11px] text-muted truncate">{entry.syntax}</div>
                  <div className="text-[11px] text-ink-soft truncate">{entry.description}</div>
                </li>
              );
            })}
          </ul>
        ) : showTooltip && activeCall ? (
          <div role="tooltip" className="p-2.5 space-y-1.5">
            <div className="flex items-start justify-between gap-2">
              <div className="font-mono text-[11.5px] leading-relaxed text-ink break-words">
                <span className="font-semibold text-[var(--ws-syn-fn)]">
                  {activeCall.entry.name}
                </span>
                <span className="text-muted">(</span>
                {activeCall.entry.params.map((param, idx) => {
                  const isActive = idx === activeCall.activeParamIndex;
                  const label = param.optional ? `[${param.name}]` : param.name;
                  return (
                    <React.Fragment key={param.name}>
                      {idx > 0 && <span className="text-muted">, </span>}
                      <span className={isActive ? "ws-arg-active" : "text-ink-soft"}>{label}</span>
                      {param.variadic && <span className="text-muted">, ...</span>}
                    </React.Fragment>
                  );
                })}
                <span className="text-muted">)</span>
              </div>
              <button
                type="button"
                aria-label="Dismiss formula hint"
                onMouseDown={(e) => e.preventDefault()}
                onClick={onDismissTooltip}
                className="p-0.5 rounded text-muted hover:text-ink hover:bg-fill shrink-0"
              >
                <X className="w-3.5 h-3.5" aria-hidden="true" />
              </button>
            </div>

            {activeParam && (
              <div className="text-[11px] text-ink-soft leading-snug pt-1 border-t border-line flex items-baseline gap-1.5 flex-wrap">
                <code className="ui-code text-[10.5px]">{activeParam.name}</code>
                {activeParam.optional && <span className="text-[10px] text-muted">(optional)</span>}
                {activeParam.variadic && (
                  <span className="text-[10px] text-muted">(repeatable)</span>
                )}
                <span>{activeParam.description}</span>
              </div>
            )}

            <div className="text-[10.5px] text-muted leading-snug pt-1 border-t border-line">
              <span>{activeCall.entry.description}</span>{" "}
              <span className="text-ink-soft">Returns: {activeCall.entry.returns}.</span>{" "}
              <span className="font-mono text-ink-soft">{activeCall.entry.example}</span>
            </div>
          </div>
        ) : null}
      </div>
    );
  },
);
