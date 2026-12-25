import React, { useState, useRef, useEffect } from "react";
import {
  FileSpreadsheet,
  FolderOpen,
  Download,
  FilePlus,
  Home,
  Printer,
  FileText,
  Code,
  Globe,
  Undo2,
  Redo2,
  Search,
  Sparkles,
  ShieldCheck,
  HelpCircle,
  ChevronDown,
  Trash2,
  Check,
  Edit2,
  X,
  ArrowDownToLine,
  Image as ImageIcon,
  Square,
  RotateCcw,
  Sun,
  Moon,
  Monitor,
  Plus,
} from "lucide-react";
import { SAMPLE_TEMPLATES } from "../utils/sampleData";
import { REPO_URL } from "../utils/version";
import type { ThemePreference } from "../utils/theme";
import { GithubIcon } from "./icons/GithubIcon";
import { WebSheetLogo } from "./icons/WebSheetLogo";

interface BeforeInstallPromptEvent extends Event {
  prompt: () => Promise<void>;
  userChoice: Promise<{ outcome: "accepted" | "dismissed" }>;
}

interface HeaderProps {
  filename: string;
  onFilenameChange: (name: string) => void;
  onNavigateHome: () => void;
  onRequestNewSpreadsheet: () => void;
  onOpenFileClick: () => void;
  onExport: (format: "xlsx" | "csv" | "json" | "html") => void;
  onPrint: () => void;
  onUndo: () => void;
  onRedo: () => void;
  onRequestClearSheet: () => void;
  onRequestDeleteSheet?: () => void;
  onOpenFindReplace: () => void;
  onFlashFill?: () => void;
  onOpenFormulaGuide: () => void;
  onOpenPrivacyModal: () => void;
  onOpenShortcutsModal: () => void;
  onRequestLoadTemplate: (templateId: string) => void;
  closedSheetCount?: number;
  onRestoreClosedSheet?: () => void;
  onInsertImageInCell?: () => void;
  onInsertImageOverCell?: () => void;
  onInsertTextbox?: () => void;
  themePreference?: ThemePreference;
  onThemeChange?: (pref: ThemePreference) => void;
  onFocusGrid?: () => void;
  deferredInstallPrompt?: BeforeInstallPromptEvent | null;
  onInstallClick?: () => void;
}

const MENUBAR_MENU_IDS = new Set(["menu-file", "menu-edit", "menu-insert", "menu-templates"]);

export const Header: React.FC<HeaderProps> = React.memo(function Header({
  filename,
  onFilenameChange,
  onNavigateHome,
  onRequestNewSpreadsheet,
  onOpenFileClick,
  onExport,
  onPrint,
  onUndo,
  onRedo,
  onRequestClearSheet,
  onRequestDeleteSheet,
  onOpenFindReplace,
  onFlashFill,
  onOpenFormulaGuide,
  onOpenPrivacyModal,
  onOpenShortcutsModal,
  onRequestLoadTemplate,
  closedSheetCount = 0,
  onRestoreClosedSheet,
  onInsertImageInCell,
  onInsertImageOverCell,
  onInsertTextbox,
  themePreference = "system",
  onThemeChange,
  onFocusGrid,
  deferredInstallPrompt: propDeferredInstallPrompt,
  onInstallClick: propOnInstallClick,
}) {
  const [isEditingName, setIsEditingName] = useState(false);
  const [tempName, setTempName] = useState(filename);
  const [localDeferredInstallPrompt, setLocalDeferredInstallPrompt] =
    useState<BeforeInstallPromptEvent | null>(null);
  const [openMenuId, setOpenMenuId] = useState<string | null>(null);

  const deferredInstallPrompt =
    propDeferredInstallPrompt !== undefined
      ? propDeferredInstallPrompt
      : localDeferredInstallPrompt;

  const fileBtnRef = useRef<HTMLButtonElement>(null);
  const editBtnRef = useRef<HTMLButtonElement>(null);
  const insertBtnRef = useRef<HTMLButtonElement>(null);
  const templatesBtnRef = useRef<HTMLButtonElement>(null);
  const exportBtnRef = useRef<HTMLButtonElement>(null);
  const lastHoverOpenedRef = useRef<{ menuId: string; at: number } | null>(null);

  const triggerMap: Record<string, React.RefObject<HTMLButtonElement | null>> = {
    "menu-file": fileBtnRef,
    "menu-edit": editBtnRef,
    "menu-insert": insertBtnRef,
    "menu-templates": templatesBtnRef,
    "menu-export": exportBtnRef,
  };

  useEffect(() => {
    if (propDeferredInstallPrompt !== undefined) return;
    const handleBeforeInstallPrompt = (e: Event) => {
      e.preventDefault();
      setLocalDeferredInstallPrompt(e as BeforeInstallPromptEvent);
    };
    window.addEventListener("beforeinstallprompt", handleBeforeInstallPrompt);
    return () => window.removeEventListener("beforeinstallprompt", handleBeforeInstallPrompt);
  }, [propDeferredInstallPrompt]);

  const handleInstallClick = async () => {
    if (propOnInstallClick) {
      propOnInstallClick();
      return;
    }
    if (!deferredInstallPrompt) return;
    await deferredInstallPrompt.prompt();
    const { outcome } = await deferredInstallPrompt.userChoice;
    if (outcome === "accepted") {
      setLocalDeferredInstallPrompt(null);
    }
  };

  const handleNameSubmit = () => {
    setIsEditingName(false);
    let trimmed = tempName.trim();
    if (!trimmed) trimmed = "Spreadsheet";
    if (!trimmed.endsWith(".xlsx") && !trimmed.endsWith(".csv") && !trimmed.endsWith(".ods")) {
      trimmed += ".xlsx";
    }
    onFilenameChange(trimmed);
  };

  const positionPopover = (popoverEl: HTMLElement, triggerEl: HTMLElement | null) => {
    if (!triggerEl) return;
    const rect = triggerEl.getBoundingClientRect();
    popoverEl.style.top = `${rect.bottom + 4}px`;
    const popoverWidth = popoverEl.offsetWidth || 240;
    const maxLeft = window.innerWidth - popoverWidth - 8;
    const calculatedLeft = Math.max(8, Math.min(rect.left, maxLeft));
    popoverEl.style.left = `${calculatedLeft}px`;
  };

  // Reposition open popover on viewport resize
  useEffect(() => {
    if (!openMenuId) return;
    const onResize = () => {
      const pop = document.getElementById(openMenuId);
      const trigger = triggerMap[openMenuId]?.current ?? null;
      if (pop && trigger) positionPopover(pop, trigger);
    };
    window.addEventListener("resize", onResize);
    return () => window.removeEventListener("resize", onResize);
  }, [openMenuId]);

  // Synchronously restore focus to originating [popovertarget] trigger before running menu action
  const closePopover = (e: React.MouseEvent<HTMLElement>) => {
    const popoverEl = e.currentTarget.closest("[popover]") as
      | (HTMLElement & { hidePopover?: () => void })
      | null;
    const id = popoverEl?.id;
    const trigger = id ? triggerMap[id]?.current : null;
    if (popoverEl && typeof popoverEl.hidePopover === "function") {
      popoverEl.hidePopover();
    }
    trigger?.focus();
  };

  const handleMenuKeyDown = (e: React.KeyboardEvent<HTMLDivElement>) => {
    const items = Array.from(
      e.currentTarget.querySelectorAll<HTMLButtonElement>('[role="menuitem"]:not(:disabled)'),
    );
    if (items.length === 0) return;
    const currentIdx = items.indexOf(document.activeElement as HTMLButtonElement);
    if (e.key === "ArrowDown") {
      e.preventDefault();
      items[(currentIdx + 1) % items.length].focus();
    } else if (e.key === "ArrowUp") {
      e.preventDefault();
      items[(currentIdx - 1 + items.length) % items.length].focus();
    } else if (e.key === "Home") {
      e.preventDefault();
      items[0].focus();
    } else if (e.key === "End") {
      e.preventDefault();
      items[items.length - 1].focus();
    } else if (e.key === "Escape") {
      const id = e.currentTarget.id;
      const trigger = triggerMap[id]?.current;
      trigger?.focus();
    }
  };

  const handlePopoverToggle = (menuId: string, e: React.ToggleEvent<HTMLDivElement>) => {
    if (e.newState === "open") {
      if (e.currentTarget.matches(":popover-open")) {
        setOpenMenuId(menuId);
        positionPopover(e.currentTarget, triggerMap[menuId]?.current ?? null);
      }
    } else {
      setOpenMenuId((prev) => (prev === menuId ? null : prev));
    }
  };

  const handleMenubarPointerEnter = (menuId: string, e: React.PointerEvent<HTMLButtonElement>) => {
    if (e.pointerType === "touch") return;
    const anyMenubarOpen =
      (openMenuId !== null && MENUBAR_MENU_IDS.has(openMenuId)) ||
      Array.from(MENUBAR_MENU_IDS).some((id) =>
        document.getElementById(id)?.matches(":popover-open"),
      );
    if (!anyMenubarOpen) return;
    const nextPopover = document.getElementById(menuId) as
      | (HTMLElement & { showPopover?: () => void })
      | null;
    if (!nextPopover || nextPopover.matches(":popover-open")) return;
    if (typeof nextPopover.showPopover === "function") {
      nextPopover.showPopover();
      setOpenMenuId(menuId);
      positionPopover(nextPopover, triggerMap[menuId]?.current ?? null);
      lastHoverOpenedRef.current = { menuId, at: performance.now() };
      e.currentTarget.focus({ preventScroll: true });
    }
  };

  const handleMenubarClick = (menuId: string, e: React.MouseEvent<HTMLButtonElement>) => {
    if (
      lastHoverOpenedRef.current?.menuId === menuId &&
      performance.now() - lastHoverOpenedRef.current.at < 400
    ) {
      e.preventDefault();
      lastHoverOpenedRef.current = null;
    }
  };

  const cycleTheme = () => {
    if (!onThemeChange) return;
    const order: ThemePreference[] = ["system", "light", "dark"];
    const next = order[(order.indexOf(themePreference) + 1) % order.length];
    onThemeChange(next);
  };

  const themeLabel =
    themePreference === "dark"
      ? "Theme: Dark (click to switch)"
      : themePreference === "light"
        ? "Theme: Light (click to switch)"
        : "Theme: System (click to switch)";

  return (
    <header className="no-print bg-paper border-b border-line shrink-0 z-30">
      <a
        href="#spreadsheet-grid"
        className="skip-link"
        onClick={(e) => {
          if (onFocusGrid) {
            e.preventDefault();
            onFocusGrid();
          }
        }}
      >
        Skip to spreadsheet grid
      </a>

      {/* Top Application Bar */}
      <div className="h-12 px-3 sm:px-4 flex items-center justify-between gap-2 sm:gap-3 border-b border-line">
        <div className="flex items-center gap-2 sm:gap-3 min-w-0">
          <button
            type="button"
            onClick={onNavigateHome}
            className="group flex items-center gap-2 rounded-lg transition-colors focus-visible:outline-none"
            title="Return to Home Screen"
            aria-label="Return to Home Screen"
          >
            <WebSheetLogo size={28} className="shrink-0" />
            <span className="font-medium text-sm tracking-tight text-ink hidden sm:inline">
              Web<span className="text-muted font-normal">Sheet</span>
            </span>
          </button>

          <div className="h-4 w-px bg-line hidden sm:block" aria-hidden="true" />

          {/* Inline Filename Editing */}
          <div className="flex items-center">
            {isEditingName ? (
              <div className="flex items-center gap-1">
                <label htmlFor="ws-filename-input" className="sr-only">
                  Document filename
                </label>
                <input
                  id="ws-filename-input"
                  type="text"
                  value={tempName}
                  onChange={(e) => setTempName(e.target.value)}
                  onBlur={handleNameSubmit}
                  onKeyDown={(e) => {
                    if (e.key === "Enter") handleNameSubmit();
                    if (e.key === "Escape") {
                      setTempName(filename);
                      setIsEditingName(false);
                    }
                  }}
                  autoFocus
                  className="ui-input h-8 min-h-8 py-1 font-mono text-xs w-36 sm:w-56"
                />
                <button
                  type="button"
                  onClick={handleNameSubmit}
                  className="ui-btn-icon touch-target h-8 w-8"
                  title="Save name"
                  aria-label="Save filename"
                >
                  <Check className="w-3.5 h-3.5" aria-hidden="true" />
                </button>
                <button
                  type="button"
                  onClick={() => {
                    setTempName(filename);
                    setIsEditingName(false);
                  }}
                  className="ui-btn-icon touch-target h-8 w-8 text-muted hover:text-ink"
                  title="Cancel rename"
                  aria-label="Cancel rename"
                >
                  <X className="w-3.5 h-3.5" aria-hidden="true" />
                </button>
              </div>
            ) : (
              <button
                type="button"
                onClick={() => {
                  setTempName(filename);
                  setIsEditingName(true);
                }}
                className="group flex items-center gap-1.5 px-2.5 py-1 rounded-lg text-xs font-mono font-medium text-ink-soft hover:text-ink hover:bg-fill border border-transparent hover:border-line transition-colors"
                title="Click to rename document"
                aria-label={`Rename document ${filename}`}
              >
                <span className="truncate max-w-[130px] sm:max-w-[220px]">{filename}</span>
                <Edit2
                  className="w-3 h-3 text-muted opacity-0 group-hover:opacity-100 group-focus-visible:opacity-100 transition-opacity"
                  aria-hidden="true"
                />
              </button>
            )}
          </div>
        </div>

        {/* Right Action Controls */}
        <div className="flex items-center gap-1.5 shrink-0">
          {deferredInstallPrompt && (
            <button
              type="button"
              onClick={() => void handleInstallClick()}
              className="ui-btn-secondary ui-btn-sm touch-target gap-1.5"
              title="Install WebSheet"
              aria-label="Install WebSheet app"
            >
              <ArrowDownToLine className="w-3.5 h-3.5" aria-hidden="true" />
              <span className="hidden md:inline">Install</span>
            </button>
          )}

          <button
            type="button"
            onClick={onOpenPrivacyModal}
            className="hidden lg:inline-flex items-center gap-1.5 ui-badge hover:bg-fill transition-colors py-1 px-2.5"
            title="100% Client-Side Private. Click to view privacy guarantee."
          >
            <ShieldCheck className="w-3.5 h-3.5 text-ink" aria-hidden="true" />
            <span>Client-Side Private</span>
          </button>

          <button
            type="button"
            onClick={onOpenFileClick}
            className="ui-btn-secondary ui-btn-sm touch-target gap-1.5"
            aria-label="Open spreadsheet file"
          >
            <FolderOpen className="w-3.5 h-3.5" aria-hidden="true" />
            <span className="hidden sm:inline">Open</span>
          </button>

          {/* Split Save Button */}
          <div className="inline-flex items-stretch" role="group" aria-label="Save and export">
            <button
              type="button"
              onClick={() => onExport("xlsx")}
              className="ui-btn-primary ui-btn-sm rounded-r-none border-r-0 gap-1.5 focus-visible:relative focus-visible:z-10"
            >
              <Download className="w-3.5 h-3.5" aria-hidden="true" />
              <span>Save (.xlsx)</span>
            </button>
            <button
              type="button"
              ref={exportBtnRef}
              popoverTarget="menu-export"
              aria-haspopup="menu"
              aria-expanded={openMenuId === "menu-export"}
              aria-label="More export options"
              className={`ui-btn-primary ui-btn-sm rounded-l-none px-2 border-l-white/25 focus-visible:relative focus-visible:z-10 ${
                openMenuId === "menu-export" ? "bg-[var(--accent-hover)]" : ""
              }`}
              title="More export options"
            >
              <ChevronDown className="w-3.5 h-3.5" aria-hidden="true" />
            </button>
          </div>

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
            title="Keyboard Shortcuts & Help"
            aria-label="Keyboard shortcuts and help"
          >
            <HelpCircle className="w-4 h-4" aria-hidden="true" />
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
      </div>

      {/* Secondary Menu Bar */}
      <nav
        aria-label="Spreadsheet menu bar"
        className="h-8 px-3 flex items-center gap-0.5 text-xs text-ink-soft bg-surface overflow-x-auto"
      >
        <div role="menubar" aria-label="Editor menus" className="flex items-center gap-0.5">
          <button
            type="button"
            role="menuitem"
            ref={fileBtnRef}
            popoverTarget="menu-file"
            aria-haspopup="menu"
            aria-expanded={openMenuId === "menu-file"}
            onPointerEnter={(e) => handleMenubarPointerEnter("menu-file", e)}
            onClick={(e) => handleMenubarClick("menu-file", e)}
            className={`h-6.5 px-2.5 rounded-md font-medium hover:bg-fill hover:text-ink transition-colors whitespace-nowrap ${
              openMenuId === "menu-file" ? "bg-fill text-ink" : ""
            }`}
          >
            File
          </button>

          <button
            type="button"
            role="menuitem"
            ref={editBtnRef}
            popoverTarget="menu-edit"
            aria-haspopup="menu"
            aria-expanded={openMenuId === "menu-edit"}
            onPointerEnter={(e) => handleMenubarPointerEnter("menu-edit", e)}
            onClick={(e) => handleMenubarClick("menu-edit", e)}
            className={`h-6.5 px-2.5 rounded-md font-medium hover:bg-fill hover:text-ink transition-colors whitespace-nowrap ${
              openMenuId === "menu-edit" ? "bg-fill text-ink" : ""
            }`}
          >
            Edit
          </button>

          <button
            type="button"
            role="menuitem"
            ref={insertBtnRef}
            popoverTarget="menu-insert"
            aria-haspopup="menu"
            aria-expanded={openMenuId === "menu-insert"}
            onPointerEnter={(e) => handleMenubarPointerEnter("menu-insert", e)}
            onClick={(e) => handleMenubarClick("menu-insert", e)}
            className={`h-6.5 px-2.5 rounded-md font-medium hover:bg-fill hover:text-ink transition-colors flex items-center gap-1 whitespace-nowrap ${
              openMenuId === "menu-insert" ? "bg-fill text-ink" : ""
            }`}
          >
            <Plus className="w-3 h-3" aria-hidden="true" />
            <span>Insert</span>
          </button>

          <button
            type="button"
            role="menuitem"
            ref={templatesBtnRef}
            popoverTarget="menu-templates"
            aria-haspopup="menu"
            aria-expanded={openMenuId === "menu-templates"}
            onPointerEnter={(e) => handleMenubarPointerEnter("menu-templates", e)}
            onClick={(e) => handleMenubarClick("menu-templates", e)}
            className={`h-6.5 px-2.5 rounded-md font-medium hover:bg-fill hover:text-ink transition-colors flex items-center gap-1 whitespace-nowrap ${
              openMenuId === "menu-templates" ? "bg-fill text-ink" : ""
            }`}
          >
            <Sparkles className="w-3 h-3" aria-hidden="true" />
            <span>Templates</span>
          </button>

          <div className="h-3.5 w-px bg-line mx-1" role="separator" aria-orientation="vertical" />

          <button
            type="button"
            role="menuitem"
            onClick={onOpenFormulaGuide}
            className="h-6.5 px-2.5 rounded-md font-medium hover:bg-fill hover:text-ink transition-colors flex items-center gap-1 whitespace-nowrap"
          >
            <span className="font-semibold text-[var(--accent-text)] font-mono text-[11px]">
              fx
            </span>
            <span>Formulas</span>
          </button>

          <button
            type="button"
            role="menuitem"
            onClick={onOpenPrivacyModal}
            className="h-6.5 px-2.5 rounded-md font-medium hover:bg-fill hover:text-ink transition-colors flex items-center gap-1 whitespace-nowrap"
          >
            <ShieldCheck className="w-3 h-3" aria-hidden="true" />
            <span>Privacy</span>
          </button>
        </div>
      </nav>

      {/* 1. File Menu Popover */}
      <div
        id="menu-file"
        popover="auto"
        role="menu"
        aria-label="File menu"
        onToggle={(e) => handlePopoverToggle("menu-file", e)}
        onKeyDown={handleMenuKeyDown}
        className="ui-panel w-60 p-1 text-xs z-50"
      >
        <button
          type="button"
          role="menuitem"
          onClick={(e) => {
            closePopover(e);
            onNavigateHome();
          }}
          className="w-full px-2.5 py-1.5 text-left text-ink-soft hover:text-ink hover:bg-fill rounded-md flex items-center gap-2"
        >
          <Home className="w-3.5 h-3.5" aria-hidden="true" />
          <span>Home Screen</span>
        </button>
        <div role="separator" className="my-1 border-t border-line" />
        <button
          type="button"
          role="menuitem"
          onClick={(e) => {
            closePopover(e);
            onRequestNewSpreadsheet();
          }}
          className="w-full px-2.5 py-1.5 text-left text-ink-soft hover:text-ink hover:bg-fill rounded-md flex items-center gap-2"
        >
          <FilePlus className="w-3.5 h-3.5" aria-hidden="true" />
          <span>New Spreadsheet</span>
        </button>
        <button
          type="button"
          role="menuitem"
          onClick={(e) => {
            closePopover(e);
            onOpenFileClick();
          }}
          className="w-full px-2.5 py-1.5 text-left text-ink-soft hover:text-ink hover:bg-fill rounded-md flex items-center justify-between"
        >
          <span className="flex items-center gap-2">
            <FolderOpen className="w-3.5 h-3.5" aria-hidden="true" />
            <span>Open File...</span>
          </span>
          <kbd className="ui-code text-[10px]">Ctrl+O</kbd>
        </button>
        <div role="separator" className="my-1 border-t border-line" />
        <button
          type="button"
          role="menuitem"
          onClick={(e) => {
            closePopover(e);
            onExport("xlsx");
          }}
          className="w-full px-2.5 py-1.5 text-left text-ink-soft hover:text-ink hover:bg-fill rounded-md flex items-center justify-between"
        >
          <span className="flex items-center gap-2">
            <Download className="w-3.5 h-3.5" aria-hidden="true" />
            <span>Save as Excel (.xlsx)</span>
          </span>
          <kbd className="ui-code text-[10px]">Ctrl+S</kbd>
        </button>
        <button
          type="button"
          role="menuitem"
          onClick={(e) => {
            closePopover(e);
            onExport("csv");
          }}
          className="w-full px-2.5 py-1.5 text-left text-ink-soft hover:text-ink hover:bg-fill rounded-md flex items-center gap-2"
        >
          <FileText className="w-3.5 h-3.5" aria-hidden="true" />
          <span>Export Sheet as CSV</span>
        </button>
        <button
          type="button"
          role="menuitem"
          onClick={(e) => {
            closePopover(e);
            onExport("json");
          }}
          className="w-full px-2.5 py-1.5 text-left text-ink-soft hover:text-ink hover:bg-fill rounded-md flex items-center gap-2"
        >
          <Code className="w-3.5 h-3.5" aria-hidden="true" />
          <span>Export as JSON</span>
        </button>
        <button
          type="button"
          role="menuitem"
          onClick={(e) => {
            closePopover(e);
            onExport("html");
          }}
          className="w-full px-2.5 py-1.5 text-left text-ink-soft hover:text-ink hover:bg-fill rounded-md flex items-center gap-2"
        >
          <Globe className="w-3.5 h-3.5" aria-hidden="true" />
          <span>Export as HTML Table</span>
        </button>
        <div role="separator" className="my-1 border-t border-line" />
        <button
          type="button"
          role="menuitem"
          onClick={(e) => {
            closePopover(e);
            onPrint();
          }}
          className="w-full px-2.5 py-1.5 text-left text-ink-soft hover:text-ink hover:bg-fill rounded-md flex items-center justify-between"
        >
          <span className="flex items-center gap-2">
            <Printer className="w-3.5 h-3.5" aria-hidden="true" />
            <span>Print / PDF View</span>
          </span>
          <kbd className="ui-code text-[10px]">Ctrl+P</kbd>
        </button>
      </div>

      {/* 2. Edit Menu Popover */}
      <div
        id="menu-edit"
        popover="auto"
        role="menu"
        aria-label="Edit menu"
        onToggle={(e) => handlePopoverToggle("menu-edit", e)}
        onKeyDown={handleMenuKeyDown}
        className="ui-panel w-64 p-1 text-xs z-50"
      >
        <button
          type="button"
          role="menuitem"
          onClick={(e) => {
            closePopover(e);
            onUndo();
          }}
          className="w-full px-2.5 py-1.5 text-left text-ink-soft hover:text-ink hover:bg-fill rounded-md flex items-center justify-between"
        >
          <span className="flex items-center gap-2">
            <Undo2 className="w-3.5 h-3.5" aria-hidden="true" />
            <span>Undo</span>
          </span>
          <kbd className="ui-code text-[10px]">Ctrl+Z</kbd>
        </button>
        <button
          type="button"
          role="menuitem"
          onClick={(e) => {
            closePopover(e);
            onRedo();
          }}
          className="w-full px-2.5 py-1.5 text-left text-ink-soft hover:text-ink hover:bg-fill rounded-md flex items-center justify-between"
        >
          <span className="flex items-center gap-2">
            <Redo2 className="w-3.5 h-3.5" aria-hidden="true" />
            <span>Redo</span>
          </span>
          <kbd className="ui-code text-[10px]">Ctrl+Y</kbd>
        </button>
        <div role="separator" className="my-1 border-t border-line" />
        <button
          type="button"
          role="menuitem"
          onClick={(e) => {
            closePopover(e);
            onOpenFindReplace();
          }}
          className="w-full px-2.5 py-1.5 text-left text-ink-soft hover:text-ink hover:bg-fill rounded-md flex items-center justify-between"
        >
          <span className="flex items-center gap-2">
            <Search className="w-3.5 h-3.5" aria-hidden="true" />
            <span>Find & Replace</span>
          </span>
          <kbd className="ui-code text-[10px]">Ctrl+F</kbd>
        </button>
        {onFlashFill && (
          <button
            type="button"
            role="menuitem"
            onClick={(e) => {
              closePopover(e);
              onFlashFill();
            }}
            className="w-full px-2.5 py-1.5 text-left text-ink-soft hover:text-ink hover:bg-fill rounded-md flex items-center justify-between"
          >
            <span className="flex items-center gap-2">
              <Sparkles className="w-3.5 h-3.5" aria-hidden="true" />
              <span>Flash Fill</span>
            </span>
            <kbd className="ui-code text-[10px]">Ctrl+E</kbd>
          </button>
        )}
        <div role="separator" className="my-1 border-t border-line" />
        <button
          type="button"
          role="menuitem"
          disabled={closedSheetCount <= 0}
          onClick={(e) => {
            closePopover(e);
            onRestoreClosedSheet?.();
          }}
          className="w-full px-2.5 py-1.5 text-left text-ink-soft hover:text-ink hover:bg-fill rounded-md flex items-center justify-between disabled:opacity-40 disabled:pointer-events-none"
        >
          <span className="flex items-center gap-2">
            <RotateCcw className="w-3.5 h-3.5" aria-hidden="true" />
            <span>Restore Closed Sheet</span>
            {closedSheetCount > 0 && (
              <span className="ui-badge text-[10px] py-0 px-1.5">{closedSheetCount}</span>
            )}
          </span>
          <kbd className="ui-code text-[10px]">Ctrl+Shift+T</kbd>
        </button>
        <div role="separator" className="my-1 border-t border-line" />
        <button
          type="button"
          role="menuitem"
          onClick={(e) => {
            closePopover(e);
            onRequestClearSheet();
          }}
          className="w-full px-2.5 py-1.5 text-left text-[var(--danger-ink)] hover:bg-[var(--danger-tint)] rounded-md flex items-center gap-2"
        >
          <Trash2 className="w-3.5 h-3.5" aria-hidden="true" />
          <span>Clear Active Sheet</span>
        </button>
        <button
          type="button"
          role="menuitem"
          onClick={(e) => {
            closePopover(e);
            onRequestDeleteSheet?.();
          }}
          className="w-full px-2.5 py-1.5 text-left text-[var(--danger-ink)] hover:bg-[var(--danger-tint)] rounded-md flex items-center gap-2"
        >
          <Trash2 className="w-3.5 h-3.5" aria-hidden="true" />
          <span>Delete Active Sheet</span>
        </button>
      </div>

      {/* 3. Insert Menu Popover */}
      <div
        id="menu-insert"
        popover="auto"
        role="menu"
        aria-label="Insert menu"
        onToggle={(e) => handlePopoverToggle("menu-insert", e)}
        onKeyDown={handleMenuKeyDown}
        className="ui-panel w-56 p-1 text-xs z-50"
      >
        <button
          type="button"
          role="menuitem"
          onClick={(e) => {
            closePopover(e);
            onInsertImageInCell?.();
          }}
          className="w-full px-2.5 py-1.5 text-left text-ink-soft hover:text-ink hover:bg-fill rounded-md flex items-center gap-2"
        >
          <ImageIcon className="w-3.5 h-3.5" aria-hidden="true" />
          <span>Image in cell…</span>
        </button>
        <button
          type="button"
          role="menuitem"
          onClick={(e) => {
            closePopover(e);
            onInsertImageOverCell?.();
          }}
          className="w-full px-2.5 py-1.5 text-left text-ink-soft hover:text-ink hover:bg-fill rounded-md flex items-center gap-2"
        >
          <ImageIcon className="w-3.5 h-3.5" aria-hidden="true" />
          <span>Image over cell…</span>
        </button>
        <div role="separator" className="my-1 border-t border-line" />
        <button
          type="button"
          role="menuitem"
          onClick={(e) => {
            closePopover(e);
            onInsertTextbox?.();
          }}
          className="w-full px-2.5 py-1.5 text-left text-ink-soft hover:text-ink hover:bg-fill rounded-md flex items-center gap-2"
        >
          <Square className="w-3.5 h-3.5" aria-hidden="true" />
          <span>Textbox</span>
        </button>
      </div>

      {/* 4. Templates Menu Popover */}
      <div
        id="menu-templates"
        popover="auto"
        role="menu"
        aria-label="Templates menu"
        onToggle={(e) => handlePopoverToggle("menu-templates", e)}
        onKeyDown={handleMenuKeyDown}
        className="ui-panel w-64 p-1 text-xs z-50"
      >
        <div className="ui-eyebrow px-2.5 py-1">Sample Spreadsheets</div>
        {SAMPLE_TEMPLATES.map((tmpl) => (
          <button
            key={tmpl.id}
            type="button"
            role="menuitem"
            onClick={(e) => {
              closePopover(e);
              onRequestLoadTemplate(tmpl.id);
            }}
            className="w-full px-2.5 py-1.5 text-left text-ink-soft hover:text-ink hover:bg-fill rounded-md flex flex-col"
          >
            <span className="font-medium text-ink">{tmpl.name}</span>
            <span className="text-[11px] text-muted line-clamp-1">{tmpl.description}</span>
          </button>
        ))}
      </div>

      {/* 5. Export Menu Popover */}
      <div
        id="menu-export"
        popover="auto"
        role="menu"
        aria-label="Export menu"
        onToggle={(e) => handlePopoverToggle("menu-export", e)}
        onKeyDown={handleMenuKeyDown}
        className="ui-panel w-60 p-1 text-xs z-50"
      >
        <button
          type="button"
          role="menuitem"
          onClick={(e) => {
            closePopover(e);
            onExport("xlsx");
          }}
          className="w-full px-2.5 py-2 text-left hover:bg-fill rounded-md flex items-center gap-2.5"
        >
          <FileSpreadsheet className="w-4 h-4 text-ink" aria-hidden="true" />
          <div>
            <div className="font-medium text-ink">Microsoft Excel (.xlsx)</div>
            <div className="text-[11px] text-muted">Preserves formulas, images & multi-sheet</div>
          </div>
        </button>
        <button
          type="button"
          role="menuitem"
          onClick={(e) => {
            closePopover(e);
            onExport("csv");
          }}
          className="w-full px-2.5 py-2 text-left hover:bg-fill rounded-md flex items-center gap-2.5"
        >
          <FileText className="w-4 h-4 text-ink-soft" aria-hidden="true" />
          <div>
            <div className="font-medium text-ink">CSV (.csv)</div>
            <div className="text-[11px] text-muted">Current active sheet only</div>
          </div>
        </button>
        <button
          type="button"
          role="menuitem"
          onClick={(e) => {
            closePopover(e);
            onExport("json");
          }}
          className="w-full px-2.5 py-2 text-left hover:bg-fill rounded-md flex items-center gap-2.5"
        >
          <Code className="w-4 h-4 text-ink-soft" aria-hidden="true" />
          <div>
            <div className="font-medium text-ink">JSON Data (.json)</div>
            <div className="text-[11px] text-muted">Structured array objects</div>
          </div>
        </button>
        <button
          type="button"
          role="menuitem"
          onClick={(e) => {
            closePopover(e);
            onExport("html");
          }}
          className="w-full px-2.5 py-2 text-left hover:bg-fill rounded-md flex items-center gap-2.5"
        >
          <Globe className="w-4 h-4 text-ink-soft" aria-hidden="true" />
          <div>
            <div className="font-medium text-ink">HTML Table (.html)</div>
            <div className="text-[11px] text-muted">Web-viewable table</div>
          </div>
        </button>
        <div role="separator" className="my-1 border-t border-line" />
        <button
          type="button"
          role="menuitem"
          onClick={(e) => {
            closePopover(e);
            onPrint();
          }}
          className="w-full px-2.5 py-2 text-left hover:bg-fill rounded-md flex items-center gap-2.5"
        >
          <Printer className="w-4 h-4 text-ink-soft" aria-hidden="true" />
          <div className="font-medium text-ink">Print / Save as PDF</div>
        </button>
      </div>
    </header>
  );
});
