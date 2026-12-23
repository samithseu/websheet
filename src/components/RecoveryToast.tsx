import React, { useEffect, useState } from "react";
import { RotateCcw, X } from "lucide-react";

export interface RecoveryToastItem {
  id: string;
  message: string;
  actionLabel?: string;
  shortcutHint?: string;
  onAction?: () => void;
  durationMs?: number;
  tone?: "neutral" | "warning";
}

export interface RecoveryToastProps {
  toast: RecoveryToastItem | null;
  onDismiss: () => void;
}

export const RecoveryToast: React.FC<RecoveryToastProps> = ({ toast, onDismiss }) => {
  const [paused, setPaused] = useState(false);

  useEffect(() => {
    if (!toast || paused) return;
    const ms = toast.durationMs ?? 8000;
    const timer = window.setTimeout(onDismiss, ms);
    return () => window.clearTimeout(timer);
  }, [toast, paused, onDismiss]);

  if (!toast) return null;

  return (
    <div
      className="fixed bottom-12 left-1/2 z-50 -translate-x-1/2 px-4 no-print"
      onMouseEnter={() => setPaused(true)}
      onMouseLeave={() => setPaused(false)}
      onFocus={() => setPaused(true)}
      onBlur={() => setPaused(false)}
    >
      <div
        role="status"
        aria-live="polite"
        className={`ui-dock gap-2.5 px-3.5 py-2 text-xs text-ink ${
          toast.tone === "warning" ? "border-[var(--warning)] bg-[var(--warning-tint)]" : ""
        }`}
      >
        <span className="max-w-xs truncate font-medium sm:max-w-md">{toast.message}</span>
        {toast.actionLabel && toast.onAction && (
          <button
            type="button"
            onClick={() => {
              toast.onAction?.();
              onDismiss();
            }}
            className="ui-btn-secondary ui-btn-sm gap-1.5"
          >
            <RotateCcw className="h-3.5 w-3.5" aria-hidden="true" />
            <span>{toast.actionLabel}</span>
            {toast.shortcutHint && (
              <kbd className="ui-code hidden text-[10px] sm:inline">{toast.shortcutHint}</kbd>
            )}
          </button>
        )}
        <button
          type="button"
          onClick={onDismiss}
          aria-label="Dismiss notification"
          className="ui-btn-icon touch-target h-7 w-7 text-muted hover:text-ink"
        >
          <X className="h-3.5 w-3.5" aria-hidden="true" />
        </button>
      </div>
    </div>
  );
};
