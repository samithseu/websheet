import React, { useState } from "react";
import {
  FileSpreadsheet,
  Plus,
  FolderOpen,
  ArrowRight,
  ShieldCheck,
  Sparkles,
  ArrowDownToLine,
  TrendingUp,
  GraduationCap,
  DollarSign,
  Upload,
  WifiOff,
  Keyboard,
  Cpu,
  RotateCcw,
  Trash2,
  Sun,
  Moon,
  Monitor,
} from "lucide-react";
import { SAMPLE_TEMPLATES } from "../utils/sampleData";
import { APP_VERSION, COMMIT_HASH, COMMIT_URL, isDevCommit, REPO_URL } from "../utils/version";
import type { ThemePreference } from "../utils/theme";
import { GithubIcon } from "./icons/GithubIcon";
import { WebSheetLogo } from "./icons/WebSheetLogo";

interface BeforeInstallPromptEvent extends Event {
  prompt: () => Promise<void>;
  userChoice: Promise<{ outcome: "accepted" | "dismissed" }>;
}

export interface RecoverableSessionSummary {
  filename: string;
  sheetCount: number;
  savedAt: number;
  assetCount: number;
}

export interface HomeScreenProps {
  onNewSpreadsheet: () => void;
  onOpenFileClick: () => void;
  onSelectTemplate: (templateId: string) => void;
  hasActiveSession?: boolean;
  activeFilename?: string;
  onResumeEditing?: () => void;
  recoverableSession?: RecoverableSessionSummary | null;
  onRestoreSession?: () => void;
  onDiscardRecovery?: () => void;
  themePreference?: ThemePreference;
  onThemeChange?: (pref: ThemePreference) => void;
  onOpenPrivacyModal: () => void;
  onOpenShortcutsModal: () => void;
  deferredInstallPrompt?: BeforeInstallPromptEvent | null;
  onInstallClick?: () => void;
  onDropFile?: (file: File) => void;
}

function formatRelativeTime(timestamp: number): string {
  const diffSec = Math.max(0, Math.round((Date.now() - timestamp) / 1000));
  if (diffSec < 60) return "just now";
  const diffMin = Math.round(diffSec / 60);
  if (diffMin < 60) return `${diffMin}m ago`;
  const diffHr = Math.round(diffMin / 60);
  if (diffHr < 24) return `${diffHr}h ago`;
  const diffDay = Math.round(diffHr / 24);
  return `${diffDay}d ago`;
}

export const HomeScreen: React.FC<HomeScreenProps> = ({
  onNewSpreadsheet,
  onOpenFileClick,
  onSelectTemplate,
  hasActiveSession,
  activeFilename,
  onResumeEditing,
  recoverableSession,
  onRestoreSession,
  onDiscardRecovery,
  themePreference = "system",
  onThemeChange,
  onOpenPrivacyModal,
  onOpenShortcutsModal,
  deferredInstallPrompt,
  onInstallClick,
  onDropFile,
}) => {
  const [isDropZoneActive, setIsDropZoneActive] = useState(false);

  const handleDragOver = (e: React.DragEvent) => {
    e.preventDefault();
    e.stopPropagation();
    if (e.dataTransfer?.types?.includes("Files")) {
      setIsDropZoneActive(true);
    }
  };

  const handleDragLeave = (e: React.DragEvent) => {
    e.preventDefault();
    e.stopPropagation();
    setIsDropZoneActive(false);
  };

  const handleDrop = (e: React.DragEvent) => {
    e.preventDefault();
    e.stopPropagation();
    setIsDropZoneActive(false);
    if (e.dataTransfer?.files && e.dataTransfer.files.length > 0) {
      onDropFile?.(e.dataTransfer.files[0]);
    }
  };

  const cycleTheme = () => {
    if (!onThemeChange) return;
    const order: ThemePreference[] = ["system", "light", "dark"];
    onThemeChange(order[(order.indexOf(themePreference) + 1) % order.length]);
  };

  const themeLabel =
    themePreference === "dark"
      ? "Theme: Dark"
      : themePreference === "light"
        ? "Theme: Light"
        : "Theme: System";

  return (
    <div
      className="h-full w-full flex-1 min-h-0 bg-surface text-ink flex flex-col font-sans overflow-y-auto"
      onDragOver={handleDragOver}
      onDragLeave={handleDragLeave}
      onDrop={handleDrop}
    >
      <a href="#home-main" className="skip-link">
        Skip to main content
      </a>

      {/* Top Navbar */}
      <header className="shrink-0 h-14 px-4 sm:px-8 flex items-center justify-between border-b border-line bg-paper sticky top-0 z-20">
        <div className="flex items-center gap-3">
          <WebSheetLogo size={30} className="shrink-0" />
          <div className="flex items-center gap-2">
            <span className="font-medium text-sm text-ink tracking-tight">WebSheet</span>
            <span className="ui-badge text-[11px]">
              <span className="ui-status-dot bg-[var(--success)]" aria-hidden="true" />
              <span>Offline PWA</span>
            </span>
          </div>
        </div>

        <div className="flex items-center gap-1.5 sm:gap-2">
          {deferredInstallPrompt && onInstallClick && (
            <button
              type="button"
              onClick={onInstallClick}
              className="ui-btn-secondary ui-btn-sm touch-target gap-1.5"
              title="Install WebSheet to your device"
            >
              <ArrowDownToLine className="w-3.5 h-3.5" aria-hidden="true" />
              <span className="hidden sm:inline">Install App</span>
            </button>
          )}

          <button
            type="button"
            onClick={onOpenPrivacyModal}
            className="hidden sm:inline-flex items-center gap-1.5 ui-badge hover:bg-fill transition-colors py-1 px-2.5"
          >
            <ShieldCheck className="w-3.5 h-3.5 text-ink" aria-hidden="true" />
            <span>Client-Side Private</span>
          </button>

          {onThemeChange && (
            <button
              type="button"
              onClick={cycleTheme}
              className="ui-btn-icon touch-target"
              title={themeLabel}
              aria-label={themeLabel}
            >
              {themePreference === "dark" ? (
                <Moon className="w-4 h-4 theme-turn" aria-hidden="true" />
              ) : themePreference === "light" ? (
                <Sun className="w-4 h-4 theme-turn" aria-hidden="true" />
              ) : (
                <Monitor className="w-4 h-4 theme-turn" aria-hidden="true" />
              )}
            </button>
          )}

          <button
            type="button"
            onClick={onOpenShortcutsModal}
            className="ui-btn-icon touch-target text-muted hover:text-ink"
            title="Shortcuts & Help"
            aria-label="Keyboard shortcuts"
          >
            <Keyboard className="w-4 h-4" aria-hidden="true" />
          </button>

          <a
            href={REPO_URL}
            target="_blank"
            rel="noopener noreferrer"
            className="ui-btn-icon touch-target text-muted hover:text-ink"
            title="View source on GitHub"
            aria-label="GitHub repository"
          >
            <GithubIcon className="w-4 h-4" />
          </a>
        </div>
      </header>

      {/* Main Content */}
      <main
        id="home-main"
        className="flex-1 max-w-5xl w-full mx-auto px-4 sm:px-8 py-10 flex flex-col justify-center gap-8"
      >
        {/* Hero */}
        <section className="text-center max-w-2xl mx-auto space-y-3">
          <p className="ui-eyebrow">Zero Server Egress • In-Browser Spreadsheet Engine</p>
          <h1 className="text-3xl sm:text-[2.75rem] font-medium tracking-[-0.03em] text-ink leading-[1.08] text-balance">
            Spreadsheets, simplified and private.
          </h1>
          <p className="text-sm sm:text-base text-ink-soft max-w-xl mx-auto leading-relaxed">
            Create, view, and edit Excel and CSV workbooks with formulas, embedded images, and
            textboxes directly in your browser. Zero uploads, 100% offline.
          </p>
        </section>

        {/* IndexedDB Recoverable Session Banner */}
        {recoverableSession && onRestoreSession && (
          <section
            aria-label="Recoverable session"
            className="bg-paper border border-line rounded-xl p-4 sm:p-5 flex flex-col sm:flex-row sm:items-center justify-between gap-4"
          >
            <div className="flex items-start sm:items-center gap-3.5 min-w-0">
              <div className="ui-icon-tile h-10 w-10 text-ink">
                <RotateCcw className="w-4.5 h-4.5" aria-hidden="true" />
              </div>
              <div className="min-w-0">
                <p className="ui-eyebrow">Restore Previous Session</p>
                <p className="text-sm font-medium text-ink truncate font-mono mt-0.5">
                  {recoverableSession.filename}
                </p>
                <p className="text-xs text-muted mt-0.5 tabular-nums">
                  {recoverableSession.sheetCount}{" "}
                  {recoverableSession.sheetCount === 1 ? "sheet" : "sheets"}
                  {recoverableSession.assetCount > 0
                    ? ` • ${recoverableSession.assetCount} media ${recoverableSession.assetCount === 1 ? "asset" : "assets"}`
                    : ""}{" "}
                  • Saved {formatRelativeTime(recoverableSession.savedAt)}
                </p>
              </div>
            </div>
            <div className="flex items-center gap-2 shrink-0">
              {onDiscardRecovery && (
                <button
                  type="button"
                  onClick={onDiscardRecovery}
                  className="ui-btn-danger-soft ui-btn-tone ui-btn-sm gap-1.5"
                >
                  <Trash2 className="w-3.5 h-3.5" aria-hidden="true" />
                  <span>Discard</span>
                </button>
              )}
              <button
                type="button"
                onClick={onRestoreSession}
                className="ui-btn-primary ui-btn-sm gap-1.5"
              >
                <RotateCcw className="w-3.5 h-3.5" aria-hidden="true" />
                <span>Restore Session</span>
              </button>
            </div>
          </section>
        )}

        {/* Active In-Session Quick Resume Card */}
        {hasActiveSession && onResumeEditing && !recoverableSession && (
          <section className="bg-paper border border-line rounded-xl p-4 sm:p-5 flex items-center justify-between gap-4">
            <div className="flex items-center gap-3.5 min-w-0">
              <WebSheetLogo size={36} className="shrink-0" />
              <div className="min-w-0">
                <p className="ui-eyebrow">Active Session</p>
                <p className="text-sm font-medium text-ink truncate font-mono mt-0.5">
                  {activeFilename || "Untitled_Spreadsheet.xlsx"}
                </p>
              </div>
            </div>
            <button
              type="button"
              onClick={onResumeEditing}
              className="ui-btn-primary ui-btn-sm gap-1.5 shrink-0"
            >
              <span>Resume Editing</span>
              <ArrowRight className="w-3.5 h-3.5" aria-hidden="true" />
            </button>
          </section>
        )}

        {/* Primary Action Hairline Grid */}
        <section
          aria-label="Start a spreadsheet"
          className="ui-hairline-grid grid-cols-1 sm:grid-cols-2 rounded-xl overflow-hidden border border-line"
        >
          <button
            type="button"
            onClick={onNewSpreadsheet}
            className="group ui-card ui-card-action rounded-t-[11px] sm:rounded-tr-none sm:rounded-l-[11px] text-left p-6 sm:p-7 justify-between gap-6"
          >
            <div className="flex items-start justify-between">
              <div className="w-10 h-10 rounded-lg bg-surface border border-edge text-ink flex items-center justify-center group-hover:bg-[var(--accent)] group-hover:text-white group-hover:border-[var(--accent-border)] transition-colors">
                <Plus className="w-5 h-5" aria-hidden="true" />
              </div>
              <span className="text-xs font-medium text-muted group-hover:text-[var(--accent-text)] transition-colors flex items-center gap-1">
                New Sheet
                <ArrowRight
                  className="w-3.5 h-3.5 group-hover:translate-x-0.5 transition-transform"
                  aria-hidden="true"
                />
              </span>
            </div>
            <div>
              <h2 className="text-lg font-medium text-ink tracking-tight">New Spreadsheet</h2>
              <p className="text-sm text-muted group-hover:text-ink-soft transition-colors mt-1 leading-relaxed">
                Start from scratch with a clean workbook grid, formulas, images, and textboxes.
              </p>
            </div>
          </button>

          <button
            type="button"
            onClick={onOpenFileClick}
            className={`group ui-card ui-card-action rounded-b-[11px] sm:rounded-bl-none sm:rounded-r-[11px] text-left p-6 sm:p-7 justify-between gap-6 ${
              isDropZoneActive ? "!bg-fill" : ""
            }`}
          >
            <div className="flex items-start justify-between">
              <div className="w-10 h-10 rounded-lg bg-surface border border-edge text-ink flex items-center justify-center group-hover:bg-[var(--accent)] group-hover:text-white group-hover:border-[var(--accent-border)] transition-colors">
                {isDropZoneActive ? (
                  <Upload className="w-5 h-5" aria-hidden="true" />
                ) : (
                  <FolderOpen className="w-5 h-5" aria-hidden="true" />
                )}
              </div>
              <span className="text-xs font-medium text-muted group-hover:text-[var(--accent-text)] transition-colors flex items-center gap-1">
                Browse or Drop
                <ArrowRight
                  className="w-3.5 h-3.5 group-hover:translate-x-0.5 transition-transform"
                  aria-hidden="true"
                />
              </span>
            </div>
            <div className="space-y-3">
              <div className="flex items-center gap-1.5 flex-wrap">
                {[".xlsx", ".csv", ".ods", ".tsv"].map((ext) => (
                  <span key={ext} className="ui-code text-[11px]">
                    {ext}
                  </span>
                ))}
              </div>
              <div>
                <h2 className="text-lg font-medium text-ink tracking-tight">Open Spreadsheet</h2>
                <p className="text-sm text-muted group-hover:text-ink-soft transition-colors mt-1 leading-relaxed">
                  Open local spreadsheet files or drag & drop directly onto this window.
                </p>
              </div>
            </div>
          </button>
        </section>

        {/* Templates Gallery */}
        <section className="space-y-3" aria-labelledby="templates-heading">
          <div className="flex items-center justify-between">
            <div className="flex items-center gap-2">
              <Sparkles className="w-3.5 h-3.5 text-ink" aria-hidden="true" />
              <h2 id="templates-heading" className="ui-eyebrow">
                Start with a template
              </h2>
            </div>
            <span className="text-xs text-muted">Ready-to-use formulas & layouts</span>
          </div>

          <div className="ui-hairline-grid grid-cols-1 sm:grid-cols-3 rounded-xl overflow-hidden border border-line">
            {SAMPLE_TEMPLATES.map((tmpl, index) => {
              let IconComponent = FileSpreadsheet;
              let categoryTag = "General";
              let featureBadge = "Formulas";

              if (tmpl.id === "monthly-budget") {
                IconComponent = DollarSign;
                categoryTag = "Finance";
                featureBadge = "Totals";
              } else if (tmpl.id === "sales-tracker") {
                IconComponent = TrendingUp;
                categoryTag = "Revenue";
                featureBadge = "Quarterly Sums";
              } else if (tmpl.id === "student-grades") {
                IconComponent = GraduationCap;
                categoryTag = "Academic";
                featureBadge = "Weighted GPA";
              }

              const cornerClass =
                index === 0
                  ? "rounded-t-[11px] sm:rounded-tr-none sm:rounded-l-[11px]"
                  : index === SAMPLE_TEMPLATES.length - 1
                    ? "rounded-b-[11px] sm:rounded-bl-none sm:rounded-r-[11px]"
                    : "";

              return (
                <button
                  key={tmpl.id}
                  type="button"
                  onClick={() => onSelectTemplate(tmpl.id)}
                  className={`group ui-card-link ${cornerClass} p-4 text-left justify-between gap-3`}
                >
                  <div className="flex items-center justify-between w-full">
                    <span className="ui-icon-tile text-ink group-hover:bg-fill group-hover:border-edge group-hover:text-ink transition-colors">
                      <IconComponent className="w-3.5 h-3.5" aria-hidden="true" />
                    </span>
                    <span className="ui-badge text-[11px]">{categoryTag}</span>
                  </div>
                  <div>
                    <h3 className="text-sm font-medium text-ink">{tmpl.name}</h3>
                    <p className="text-xs text-muted group-hover:text-ink-soft transition-colors mt-1 line-clamp-2 leading-relaxed">
                      {tmpl.description}
                    </p>
                  </div>
                  <div className="pt-2 border-t border-line flex items-center justify-between text-[11px] text-muted group-hover:text-ink transition-colors w-full">
                    <span className="font-mono">{featureBadge}</span>
                    <ArrowRight
                      className="w-3 h-3 group-hover:translate-x-0.5 transition-transform"
                      aria-hidden="true"
                    />
                  </div>
                </button>
              );
            })}
          </div>
        </section>

        {/* Architecture & Security Guarantees */}
        <section className="space-y-3" aria-labelledby="guarantees-heading">
          <h2 id="guarantees-heading" className="ui-eyebrow">
            Architecture & Security Guarantees
          </h2>
          <div className="ui-hairline-grid grid-cols-1 sm:grid-cols-2 rounded-xl overflow-hidden border border-line">
            <div className="ui-card p-5 gap-3">
              <div className="flex items-center justify-between">
                <span className="ui-icon-tile text-ink">
                  <ShieldCheck className="w-3.5 h-3.5" aria-hidden="true" />
                </span>
                <span className="ui-badge ui-badge-success text-[11px]">0 network egress</span>
              </div>
              <div>
                <h3 className="text-sm font-medium text-ink">Client-Side Memory Sandbox</h3>
                <p className="text-xs text-ink-soft mt-1 leading-relaxed">
                  Workbooks, formulas, and embedded images stay inside browser RAM and local
                  IndexedDB recovery. Nothing ever leaves your device.
                </p>
              </div>
            </div>

            <div className="ui-card p-5 gap-3">
              <div className="flex items-center justify-between">
                <span className="ui-icon-tile text-ink">
                  <WifiOff className="w-3.5 h-3.5" aria-hidden="true" />
                </span>
                <span className="ui-badge text-[11px]">App shell cached</span>
              </div>
              <div>
                <h3 className="text-sm font-medium text-ink">Offline & Installable PWA</h3>
                <p className="text-xs text-ink-soft mt-1 leading-relaxed">
                  Precached with a Service Worker. Install as a standalone app and reopen closed
                  sessions straight from local IndexedDB.
                </p>
              </div>
            </div>

            <div className="ui-card p-5 gap-3">
              <div className="flex items-center justify-between">
                <span className="ui-icon-tile text-ink">
                  <Cpu className="w-3.5 h-3.5" aria-hidden="true" />
                </span>
                <span className="ui-badge text-[11px]">~55 Excel functions</span>
              </div>
              <div>
                <h3 className="text-sm font-medium text-ink">Unified Formula & OOXML Engine</h3>
                <p className="text-xs text-ink-soft mt-1 leading-relaxed">
                  Native support for XLOOKUP, SUMIFS, IFERROR, cross-sheet refs, in-cell images,
                  floating drawings, and textboxes round-tripped in `.xlsx`.
                </p>
              </div>
            </div>

            <div className="ui-card p-5 gap-3">
              <div className="flex items-center justify-between">
                <span className="ui-icon-tile text-ink">
                  <Keyboard className="w-3.5 h-3.5" aria-hidden="true" />
                </span>
                <span className="ui-badge text-[11px]">WCAG 2.2 AA</span>
              </div>
              <div>
                <h3 className="text-sm font-medium text-ink">Keyboard-First & Accessible</h3>
                <p className="text-xs text-ink-soft mt-1 leading-relaxed">
                  Full keyboard navigation, Light/Dark modes, tab-undo (`Ctrl+Shift+T`), and
                  sandboxed iframe printing with embedded media.
                </p>
              </div>
            </div>
          </div>
        </section>
      </main>

      {/* Footer */}
      <footer className="shrink-0 py-6 border-t border-line bg-paper">
        <div className="max-w-5xl mx-auto px-4 sm:px-8 flex flex-col sm:flex-row items-center justify-between gap-4 text-xs text-muted">
          <div className="flex flex-wrap items-center justify-center sm:justify-start gap-2">
            <span className="font-medium text-ink">WebSheet</span>
            <span aria-hidden="true">•</span>
            <span>100% Client-Side Private</span>
            <span aria-hidden="true">•</span>
            <span className="ui-code text-[11px] tabular-nums">
              v{APP_VERSION} (
              {isDevCommit ? (
                <span>dev</span>
              ) : (
                <a
                  href={COMMIT_URL}
                  target="_blank"
                  rel="noopener noreferrer"
                  className="ui-link"
                  aria-label={`View git commit ${COMMIT_HASH} on GitHub`}
                >
                  {COMMIT_HASH}
                </a>
              )}
              )
            </span>
          </div>

          <nav aria-label="Footer links" className="flex items-center gap-4 text-xs text-ink-soft">
            <button type="button" onClick={onOpenPrivacyModal} className="ui-link">
              Privacy Guarantee
            </button>
            <button type="button" onClick={onOpenShortcutsModal} className="ui-link">
              Shortcuts
            </button>
            <a href={REPO_URL} target="_blank" rel="noopener noreferrer" className="ui-link">
              GitHub
            </a>
          </nav>
        </div>
      </footer>
    </div>
  );
};
