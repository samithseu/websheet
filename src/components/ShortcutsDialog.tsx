import React from "react";
import { X, Keyboard, Smartphone } from "lucide-react";
import { ModalDialog } from "./ModalDialog";

interface ShortcutsDialogProps {
  isOpen: boolean;
  onClose: () => void;
}

interface ShortcutItem {
  key: string;
  description: string;
}

interface ShortcutGroup {
  title: string;
  items: ShortcutItem[];
}

const SHORTCUT_GROUPS: ShortcutGroup[] = [
  {
    title: "File & Edit",
    items: [
      { key: "Ctrl / ⌘ + S", description: "Save spreadsheet as .xlsx" },
      { key: "Ctrl / ⌘ + O", description: "Open local spreadsheet file" },
      { key: "Ctrl / ⌘ + F", description: "Find & Replace across workbook" },
      { key: "Ctrl / ⌘ + P", description: "Print sheet / Export to PDF" },
      { key: "Ctrl / ⌘ + Z", description: "Undo last change" },
      { key: "Ctrl / ⌘ + Y / Shift + Z", description: "Redo last change" },
      { key: "Ctrl / ⌘ + C / X / V", description: "Copy, cut, or paste selected cells" },
      { key: "Ctrl / ⌘ + E", description: "Flash Fill pattern from adjacent column" },
      { key: "Double-click fill handle", description: "Auto-Fill down to match adjacent column" },
      { key: "Ctrl / ⌘ + Shift + T", description: "Restore most recently closed worksheet tab" },
      { key: "Delete / Backspace", description: "Clear cells or delete selected overlay" },
    ],
  },
  {
    title: "Navigation & Selection",
    items: [
      { key: "Arrow / Shift + Arrow", description: "Move or extend cell selection" },
      { key: "Ctrl / ⌘ + Arrow", description: "Jump to edge of data region" },
      { key: "Ctrl / ⌘ + Shift + Arrow", description: "Extend selection to edge of data region" },
      {
        key: "Shift + Click",
        description: "Extend selection on cells, row headers, or col headers",
      },
      { key: "Home / Shift + Home", description: "Jump or select to column A" },
      { key: "Ctrl / ⌘ + Home / End", description: "Jump to A1 or last used cell" },
      { key: "PageUp / PageDown", description: "Scroll selection by one viewport (+ Shift / Alt)" },
      {
        key: "Ctrl / ⌘ + A",
        description: "Select current data region; press again for full sheet",
      },
      { key: "Ctrl / ⌘ + Space", description: "Select entire column(s)" },
      { key: "Shift + Space", description: "Select entire row(s)" },
      { key: "Ctrl / ⌘ + G", description: "Focus Name Box (jump to A1, A1:D100, 1:500, A:D)" },
      { key: "Enter / Tab (+ Shift)", description: "Cycle inside a multi-cell selection" },
    ],
  },
  {
    title: "Formula Editing",
    items: [
      { key: "F2", description: "Edit cell or toggle Point / Edit mode in formulas" },
      { key: "F4", description: "Cycle $A$1 / A$1 / $A1 / A1 reference mode" },
      {
        key: "Click / Drag / Shift + Click",
        description: "Insert cell, row (1:5), or column (A:D) refs",
      },
      { key: "Escape", description: "Dismiss formula hint, cancel edit, or close dialog" },
    ],
  },
];

export const ShortcutsDialog: React.FC<ShortcutsDialogProps> = ({ isOpen, onClose }) => {
  return (
    <ModalDialog isOpen={isOpen} onClose={onClose} ariaLabelledBy="shortcuts-dialog-title">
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
              <p className="text-xs text-muted">Navigation, selection, and formula editing</p>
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

        <div className="p-6 max-h-[60vh] overflow-y-auto space-y-5">
          {SHORTCUT_GROUPS.map((group) => (
            <div key={group.title} className="space-y-1.5">
              <h3 className="text-[11px] font-medium uppercase tracking-wider text-muted px-1">
                {group.title}
              </h3>
              <div className="ui-table-wrap">
                <table className="ui-table">
                  <thead className="sr-only">
                    <tr>
                      <th>Action</th>
                      <th>Shortcut</th>
                    </tr>
                  </thead>
                  <tbody>
                    {group.items.map((s) => (
                      <tr key={s.key}>
                        <td className="text-xs text-ink-soft py-1.5">{s.description}</td>
                        <td className="text-right py-1.5 whitespace-nowrap">
                          <kbd className="ui-code text-[11px]">{s.key}</kbd>
                        </td>
                      </tr>
                    ))}
                  </tbody>
                </table>
              </div>
            </div>
          ))}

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
    </ModalDialog>
  );
};
