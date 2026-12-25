import React, { useEffect, useRef } from "react";
import { X, Keyboard, Smartphone } from "lucide-react";

interface ShortcutsDialogProps {
  isOpen: boolean;
  onClose: () => void;
}

interface ShortcutItem {
  key: string;
  description: string;
}

const SHORTCUTS: ShortcutItem[] = [
  { key: "Ctrl / ⌘ + S", description: "Save spreadsheet as .xlsx" },
  { key: "Ctrl / ⌘ + O", description: "Open local spreadsheet file" },
  { key: "Ctrl / ⌘ + F", description: "Find & Replace across workbook" },
  { key: "Ctrl / ⌘ + E", description: "Flash Fill pattern from adjacent column" },
  { key: "Double-click fill handle", description: "Auto-Fill down to match adjacent column" },
  { key: "Ctrl / ⌘ + P", description: "Print sheet / Export to PDF" },
  { key: "Ctrl / ⌘ + Shift + T", description: "Restore most recently closed worksheet tab" },
  { key: "Ctrl / ⌘ + Z", description: "Undo last change" },
  { key: "Ctrl / ⌘ + Y", description: "Redo last change" },
  { key: "Ctrl / ⌘ + C / X / V", description: "Copy, cut, or paste selected cells" },
  { key: "Enter", description: "Edit selected cell or commit edit" },
  { key: "Tab", description: "Commit edit and move right" },
  { key: "Arrow / Shift + Arrow", description: "Move cell selection or nudge selected overlay" },
  { key: "Delete / Backspace", description: "Clear cells or delete selected overlay" },
  { key: "Escape", description: "Cancel edit, deselect overlay, or close dialog" },
];

export const ShortcutsDialog: React.FC<ShortcutsDialogProps> = ({ isOpen, onClose }) => {
  const dialogRef = useRef<HTMLDialogElement>(null);
  const invokerRef = useRef<HTMLElement | null>(null);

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

  return (
    <dialog
      ref={dialogRef}
      aria-labelledby="shortcuts-dialog-title"
      onCancel={(e) => {
        e.preventDefault();
        onClose();
      }}
      onClick={(e) => {
        if (e.target === dialogRef.current) onClose();
      }}
      className="outline-none"
    >
      <div className="bg-paper rounded-2xl w-[92vw] max-w-lg overflow-hidden border border-edge shadow-xl">
        <div className="px-6 py-4 border-b border-line flex items-center justify-between bg-surface">
          <div className="flex items-center gap-2.5">
            <span className="ui-icon-tile text-[var(--accent)]">
              <Keyboard className="w-4 h-4" aria-hidden="true" />
            </span>
            <div>
              <h2
                id="shortcuts-dialog-title"
                className="text-sm font-medium text-ink tracking-tight"
              >
                Keyboard Shortcuts & Help
              </h2>
              <p className="text-xs text-muted">Navigation, tab recovery, and overlay controls</p>
            </div>
          </div>
          <button
            type="button"
            onClick={onClose}
            aria-label="Close shortcuts dialog"
            className="ui-btn-icon touch-target text-muted hover:text-ink"
          >
            <X className="w-4 h-4" aria-hidden="true" />
          </button>
        </div>

        <div className="p-6 max-h-[60vh] overflow-y-auto space-y-4">
          <div className="ui-table-wrap">
            <table className="ui-table">
              <thead className="sr-only">
                <tr>
                  <th>Action</th>
                  <th>Shortcut</th>
                </tr>
              </thead>
              <tbody>
                {SHORTCUTS.map((s) => (
                  <tr key={s.key}>
                    <td className="text-xs text-ink-soft py-2">{s.description}</td>
                    <td className="text-right py-2 whitespace-nowrap">
                      <kbd className="ui-code text-[11px]">{s.key}</kbd>
                    </td>
                  </tr>
                ))}
              </tbody>
            </table>
          </div>

          <div className="p-3.5 rounded-xl bg-surface border border-line flex items-start gap-2.5">
            <Smartphone className="w-4 h-4 text-ink shrink-0 mt-0.5" aria-hidden="true" />
            <div className="text-xs text-ink-soft leading-relaxed">
              <strong className="font-medium text-ink block">
                Add to Home Screen (iOS / iPadOS)
              </strong>
              Tap <span className="font-medium text-ink">Share</span> in Safari, then choose{" "}
              <span className="font-medium text-ink">&ldquo;Add to Home Screen&rdquo;</span> to
              install WebSheet offline.
            </div>
          </div>
        </div>

        <div className="px-6 py-3 border-t border-line bg-surface flex justify-end">
          <button type="button" onClick={onClose} className="ui-btn-secondary ui-btn-sm">
            Close
          </button>
        </div>
      </div>
    </dialog>
  );
};
