import React from "react";
import { ShieldCheck, X, HardDrive, WifiOff, Lock, CheckCircle2, Layers } from "lucide-react";
import { ModalDialog } from "./ModalDialog";

interface PrivacyDialogProps {
  isOpen: boolean;
  onClose: () => void;
}

const PRIVACY_ITEMS = [
  {
    Icon: HardDrive,
    iconClass: "text-ink",
    title: "Local IndexedDB Session Recovery",
    body: (
      <>
        Auto-save snapshots stay strictly inside your browser&apos;s local{" "}
        <code className="ui-code">websheet-recovery-db</code> IndexedDB database so you can recover
        accidentally closed tabs offline.
      </>
    ),
  },
  {
    Icon: Layers,
    iconClass: "text-ink",
    title: "App-Shell Precaching Only",
    body: "The Service Worker caches only static application code, styles, fonts, and icons—never spreadsheet files or embedded user media.",
  },
  {
    Icon: WifiOff,
    iconClass: "text-ink",
    title: "Offline Standalone PWA",
    body: "Disconnect your network at any time. Formula evaluation, OOXML image round-trip, and virtual printing all run locally in RAM.",
  },
  {
    Icon: CheckCircle2,
    iconClass: "text-[var(--success-ink)]",
    title: "Verifiable in DevTools",
    body: "Open DevTools > Network. Creating, editing, recovering, or exporting spreadsheets triggers zero external HTTP requests.",
  },
] as const;

export const PrivacyDialog: React.FC<PrivacyDialogProps> = ({ isOpen, onClose }) => {
  return (
    <ModalDialog isOpen={isOpen} onClose={onClose} ariaLabelledBy="privacy-dialog-title">
      <div className="bg-paper rounded-2xl w-[92vw] max-w-lg overflow-hidden border border-edge shadow-xl">
        <div className="px-6 py-4 border-b border-line flex items-center justify-between bg-surface">
          <div className="flex items-center gap-2.5">
            <span className="ui-icon-tile text-[var(--accent)]">
              <ShieldCheck className="w-4 h-4" aria-hidden="true" />
            </span>
            <div>
              <h2 id="privacy-dialog-title" className="text-sm font-medium text-ink tracking-tight">
                Privacy & Security Guarantee
              </h2>
              <p className="text-xs text-muted">100% Client-Side Local Workbench</p>
            </div>
          </div>
          <button
            type="button"
            onClick={onClose}
            aria-label="Close privacy dialog"
            className="ui-btn-icon touch-target text-muted hover:text-ink"
          >
            <X className="w-4 h-4" aria-hidden="true" />
          </button>
        </div>

        <div className="p-6 space-y-4 text-xs text-ink-soft">
          <div className="p-3.5 rounded-xl bg-surface border border-line flex items-start gap-3">
            <Lock className="w-4 h-4 text-ink shrink-0 mt-0.5" aria-hidden="true" />
            <div>
              <strong className="font-medium block text-ink">Zero Data Egress</strong>
              <p className="mt-0.5 leading-relaxed">
                Your spreadsheets, formulas, textboxes, and embedded images are never uploaded to
                any remote server. External URL image fetching is disabled by design.
              </p>
            </div>
          </div>

          <div className="space-y-3 pt-1">
            {PRIVACY_ITEMS.map(({ Icon, iconClass, title, body }) => (
              <div key={title} className="flex items-start gap-3">
                <span className={`ui-icon-tile mt-0.5 ${iconClass}`}>
                  <Icon className="w-3.5 h-3.5" aria-hidden="true" />
                </span>
                <div>
                  <p className="font-medium text-ink">{title}</p>
                  <p className="text-muted mt-0.5 leading-relaxed">{body}</p>
                </div>
              </div>
            ))}
          </div>
        </div>

        <div className="px-6 py-3.5 border-t border-line bg-surface flex justify-end">
          <button type="button" onClick={onClose} className="ui-btn-primary ui-btn-sm">
            Got it
          </button>
        </div>
      </div>
    </ModalDialog>
  );
};
