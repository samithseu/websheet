import React, { useEffect, useRef } from "react";
import { AlertTriangle, X } from "lucide-react";

interface ConfirmDialogProps {
  isOpen: boolean;
  title: string;
  description: string;
  confirmLabel?: string;
  isDestructive?: boolean;
  onConfirm: () => void;
  onCancel: () => void;
}

export const ConfirmDialog: React.FC<ConfirmDialogProps> = ({
  isOpen,
  title,
  description,
  confirmLabel = "Confirm",
  isDestructive = true,
  onConfirm,
  onCancel,
}) => {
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
      role="alertdialog"
      aria-labelledby="confirm-dialog-title"
      aria-describedby="confirm-dialog-desc"
      onCancel={(e) => {
        e.preventDefault();
        onCancel();
      }}
      onClick={(e) => {
        if (e.target === dialogRef.current) onCancel();
      }}
      className="outline-none"
    >
      <div className="bg-paper rounded-2xl w-[92vw] max-w-md overflow-hidden border border-edge shadow-xl">
        <div className="px-5 py-3.5 border-b border-line flex items-center justify-between bg-surface">
          <div className="flex items-center gap-2.5">
            <span
              className={`ui-icon-tile ${
                isDestructive ? "text-[var(--danger-ink)]" : "text-[var(--accent)]"
              }`}
            >
              <AlertTriangle className="w-4 h-4" aria-hidden="true" />
            </span>
            <h2 id="confirm-dialog-title" className="text-sm font-medium text-ink tracking-tight">
              {title}
            </h2>
          </div>
          <button
            type="button"
            onClick={onCancel}
            aria-label="Close confirmation dialog"
            className="ui-btn-icon touch-target text-muted hover:text-ink"
          >
            <X className="w-4 h-4" aria-hidden="true" />
          </button>
        </div>

        <div className="p-5 text-sm text-ink-soft">
          <p id="confirm-dialog-desc" className="leading-relaxed">
            {description}
          </p>
        </div>

        <div className="px-5 py-3 border-t border-line bg-surface flex items-center justify-end gap-2">
          <button type="button" onClick={onCancel} className="ui-btn-secondary ui-btn-sm">
            Cancel
          </button>
          <button
            type="button"
            onClick={onConfirm}
            className={isDestructive ? "ui-btn-danger ui-btn-sm" : "ui-btn-primary ui-btn-sm"}
          >
            {confirmLabel}
          </button>
        </div>
      </div>
    </dialog>
  );
};
