import type { CanvasThemePalette } from "../types/spreadsheet";

export type ThemePreference = "system" | "light" | "dark";
export type ResolvedTheme = "light" | "dark";

export const THEME_LABELS: Record<ThemePreference, string> = {
  system: "System",
  light: "Light",
  dark: "Dark",
};

export function cycleThemePreference(pref: ThemePreference): ThemePreference {
  if (pref === "system") return "light";
  if (pref === "light") return "dark";
  return "system";
}

const STORAGE_KEY = "websheet:theme";

const LIGHT_THEME_COLOR = "#ffffff";
const DARK_THEME_COLOR = "#161616";

export function getStoredThemePreference(): ThemePreference {
  if (typeof window === "undefined") return "system";
  try {
    const raw = window.localStorage.getItem(STORAGE_KEY);
    if (raw === "light" || raw === "dark" || raw === "system") {
      return raw;
    }
  } catch {
    // Ignore storage access errors
  }
  return "system";
}

export function resolveTheme(pref: ThemePreference): ResolvedTheme {
  if (pref === "light" || pref === "dark") return pref;
  if (typeof window !== "undefined" && typeof window.matchMedia === "function") {
    return window.matchMedia("(prefers-color-scheme: dark)").matches ? "dark" : "light";
  }
  return "light";
}

export function getCanvasThemePalette(resolved: ResolvedTheme): CanvasThemePalette {
  if (resolved === "dark") {
    return {
      mode: "dark",
      canvasBg: "#161616",
      headerBg: "#1e1e1e",
      headerText: "#8f8f8f",
      gridLine: "#262626",
      hiddenIndicator: "#52525b",
      selectionHeaderTint: "rgba(0, 110, 232, 0.22)",
      defaultCellBg: "#161616",
      defaultCellText: "#f9fbff",
    };
  }
  return {
    mode: "light",
    canvasBg: "#ffffff",
    headerBg: "#fafafa",
    headerText: "#71717b",
    gridLine: "#e4e4e7",
    hiddenIndicator: "#a1a1aa",
    selectionHeaderTint: "rgba(0, 110, 232, 0.10)",
    defaultCellBg: "#ffffff",
    defaultCellText: "#0a0a0a",
  };
}

function syncThemeColorMeta(resolved: ResolvedTheme) {
  if (typeof document === "undefined") return;
  const color = resolved === "dark" ? DARK_THEME_COLOR : LIGHT_THEME_COLOR;
  const metas = document.querySelectorAll<HTMLMetaElement>('meta[name="theme-color"]');
  metas.forEach((meta) => {
    meta.content = color;
  });
}

function applyDomTheme(pref: ThemePreference, resolved: ResolvedTheme) {
  if (typeof document === "undefined") return;
  const root = document.documentElement;
  if (pref === "light" || pref === "dark") {
    root.dataset.theme = pref;
  } else {
    root.removeAttribute("data-theme");
  }
  syncThemeColorMeta(resolved);
}

export function applyTheme(pref: ThemePreference, options?: { animate?: boolean }): ResolvedTheme {
  const resolved = resolveTheme(pref);
  if (typeof window !== "undefined") {
    try {
      window.localStorage.setItem(STORAGE_KEY, pref);
    } catch {
      // Ignore storage errors
    }
  }

  const prefersReducedMotion =
    typeof window !== "undefined" &&
    typeof window.matchMedia === "function" &&
    window.matchMedia("(prefers-reduced-motion: reduce)").matches;

  const canViewTransition =
    Boolean(options?.animate) &&
    !prefersReducedMotion &&
    typeof document !== "undefined" &&
    typeof (document as Document & { startViewTransition?: (cb: () => void) => unknown })
      .startViewTransition === "function";

  if (canViewTransition) {
    const doc = document as Document & {
      startViewTransition: (cb: () => void) => { finished?: Promise<void> };
    };
    document.documentElement.classList.add("theme-switching");
    const vt = doc.startViewTransition(() => {
      applyDomTheme(pref, resolved);
    });
    const clear = () => document.documentElement.classList.remove("theme-switching");
    if (vt?.finished && typeof vt.finished.finally === "function") {
      void vt.finished.finally(clear);
    } else {
      window.setTimeout(clear, 220);
    }
  } else {
    applyDomTheme(pref, resolved);
  }

  return resolved;
}

/**
 * Initializes theme immediately on app boot and listens to OS `prefers-color-scheme`
 * changes when preference is `"system"`.
 */
export function initTheme(onChange?: (resolved: ResolvedTheme) => void): () => void {
  const pref = getStoredThemePreference();
  const resolved = resolveTheme(pref);
  applyDomTheme(pref, resolved);

  if (typeof window === "undefined" || typeof window.matchMedia !== "function") {
    return () => {};
  }

  const mql = window.matchMedia("(prefers-color-scheme: dark)");
  const handler = () => {
    const currentPref = getStoredThemePreference();
    if (currentPref === "system") {
      const next = mql.matches ? "dark" : "light";
      applyDomTheme("system", next);
      onChange?.(next);
    }
  };
  mql.addEventListener("change", handler);
  return () => mql.removeEventListener("change", handler);
}
