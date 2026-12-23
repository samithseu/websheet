import React, { useEffect, useMemo, useRef, useState } from "react";
import { X, Plus, Search } from "lucide-react";
import { FORMULA_CATALOG, FORMULA_CATEGORIES, type FormulaCategory } from "../utils/formulaCatalog";

interface FormulaGuideDialogProps {
  isOpen: boolean;
  onClose: () => void;
  onInsertFormula: (formulaTemplate: string) => void;
}

export const FormulaGuideDialog: React.FC<FormulaGuideDialogProps> = ({
  isOpen,
  onClose,
  onInsertFormula,
}) => {
  const dialogRef = useRef<HTMLDialogElement>(null);
  const invokerRef = useRef<HTMLElement | null>(null);
  const [query, setQuery] = useState("");
  const [category, setCategory] = useState<FormulaCategory | "All">("All");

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

  const filtered = useMemo(() => {
    const q = query.trim().toLowerCase();
    return FORMULA_CATALOG.filter((item) => {
      if (category !== "All" && item.category !== category) return false;
      if (!q) return true;
      return (
        item.name.toLowerCase().includes(q) ||
        item.description.toLowerCase().includes(q) ||
        item.syntax.toLowerCase().includes(q) ||
        item.category.toLowerCase().includes(q)
      );
    });
  }, [query, category]);

  return (
    <dialog
      ref={dialogRef}
      aria-labelledby="formula-guide-title"
      onCancel={(e) => {
        e.preventDefault();
        onClose();
      }}
      onClick={(e) => {
        if (e.target === dialogRef.current) onClose();
      }}
      className="outline-none"
    >
      <div className="bg-paper rounded-2xl w-[92vw] max-w-3xl max-h-[85vh] flex flex-col border border-edge overflow-hidden shadow-xl">
        {/* Header */}
        <div className="px-6 py-4 border-b border-line flex items-center justify-between bg-surface">
          <div className="flex items-center gap-2.5">
            <span className="ui-icon-tile h-8 w-8 font-mono font-semibold text-xs text-[var(--accent)]">
              fx
            </span>
            <div>
              <h2 id="formula-guide-title" className="text-sm font-medium text-ink tracking-tight">
                Formulas Reference ({FORMULA_CATALOG.length} functions)
              </h2>
              <p className="text-xs text-muted">
                Unified formula engine with cross-sheet refs & cycle detection
              </p>
            </div>
          </div>
          <button
            type="button"
            onClick={onClose}
            aria-label="Close formula guide"
            className="ui-btn-icon touch-target text-muted hover:text-ink"
          >
            <X className="w-4 h-4" aria-hidden="true" />
          </button>
        </div>

        {/* Search & Category Filter */}
        <div className="px-6 py-3 border-b border-line bg-paper space-y-2.5">
          <div className="relative">
            <label htmlFor="ws-formula-search" className="sr-only">
              Search formulas
            </label>
            <Search
              className="w-3.5 h-3.5 text-muted absolute left-3 top-1/2 -translate-y-1/2 pointer-events-none"
              aria-hidden="true"
            />
            <input
              id="ws-formula-search"
              type="search"
              value={query}
              onChange={(e) => setQuery(e.target.value)}
              placeholder="Search by function name, syntax, or description..."
              className="ui-input pl-9 text-xs"
            />
          </div>

          <div
            className="flex items-center gap-1 overflow-x-auto pb-0.5"
            role="group"
            aria-label="Filter formulas by category"
          >
            <button
              type="button"
              aria-pressed={category === "All"}
              onClick={() => setCategory("All")}
              className="ui-segment whitespace-nowrap"
            >
              All
            </button>
            {FORMULA_CATEGORIES.map((cat) => (
              <button
                key={cat}
                type="button"
                aria-pressed={category === cat}
                onClick={() => setCategory(cat)}
                className="ui-segment whitespace-nowrap"
              >
                {cat}
              </button>
            ))}
          </div>
        </div>

        {/* Formula List */}
        <div className="overflow-y-auto p-6 space-y-2.5 flex-1">
          <p className="sr-only" aria-live="polite">
            Showing {filtered.length} {filtered.length === 1 ? "formula" : "formulas"}
          </p>
          {filtered.length === 0 ? (
            <p className="text-sm text-muted text-center py-8">
              No formulas match &ldquo;{query}&rdquo;.
            </p>
          ) : (
            filtered.map((item) => (
              <div
                key={item.name}
                className="p-3.5 rounded-xl border border-line hover:border-edge bg-paper transition-colors"
              >
                <div className="flex items-start justify-between gap-3">
                  <div className="min-w-0">
                    <div className="flex flex-wrap items-center gap-2">
                      <span className="font-medium text-ink text-xs font-mono">{item.name}</span>
                      <span className="ui-badge text-[10px]">{item.category}</span>
                      <code className="ui-code text-[11px]">{item.syntax}</code>
                    </div>
                    <p className="text-xs text-ink-soft mt-1.5 leading-relaxed">
                      {item.description}
                    </p>
                    <div className="flex items-center gap-2 mt-2 text-[11px] text-muted">
                      <span>Example:</span>
                      <code className="ui-code text-[11px]">{item.example}</code>
                    </div>
                  </div>
                  <button
                    type="button"
                    onClick={() => {
                      onInsertFormula(item.template);
                      onClose();
                    }}
                    className="ui-btn-secondary ui-btn-sm shrink-0 gap-1"
                    title={`Insert ${item.template} into cell`}
                  >
                    <Plus className="w-3.5 h-3.5" aria-hidden="true" />
                    <span>Insert</span>
                  </button>
                </div>
              </div>
            ))
          )}
        </div>

        {/* Footer */}
        <div className="px-6 py-3 border-t border-line bg-surface flex justify-between items-center text-xs text-muted">
          <span className="tabular-nums">
            Showing {filtered.length} of {FORMULA_CATALOG.length} functions
          </span>
          <button type="button" onClick={onClose} className="ui-btn-secondary ui-btn-sm">
            Close
          </button>
        </div>
      </div>
    </dialog>
  );
};
