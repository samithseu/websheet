import React from "react";
import { UploadCloud, FileSpreadsheet } from "lucide-react";

interface DragDropOverlayProps {
  isDragging: boolean;
}

export const DragDropOverlay: React.FC<DragDropOverlayProps> = ({ isDragging }) => {
  if (!isDragging) return null;

  return (
    <div
      role="status"
      aria-live="polite"
      className="fixed inset-0 z-50 pointer-events-none flex items-center justify-center bg-black/45"
    >
      <div className="ui-panel border-2 border-dashed border-[var(--accent)] p-8 max-w-md w-full mx-4 flex flex-col items-center text-center">
        <div className="w-12 h-12 rounded-xl bg-surface border border-edge text-[var(--accent)] flex items-center justify-center mb-3.5">
          <UploadCloud className="w-6 h-6" aria-hidden="true" />
        </div>
        <h2 className="text-lg font-medium text-ink tracking-tight">Drop spreadsheet file here</h2>
        <p className="text-xs text-muted mt-1.5">
          Supports <code className="ui-code">.xlsx, .xls, .csv, .tsv, .ods</code>
        </p>
        <div className="mt-4 ui-badge">
          <FileSpreadsheet className="w-3.5 h-3.5 text-[var(--accent)]" aria-hidden="true" />
          <span>Processed 100% locally in your browser</span>
        </div>
      </div>
    </div>
  );
};
