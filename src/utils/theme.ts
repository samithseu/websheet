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

export interface ResolvedCellColors {
  bg: string;
  color: string;
}

export interface FormulaRefColorPair {
  stroke: string;
  fill: string;
}

const ADAPTIVE_COLOR_CACHE_LIMIT = 512;
const adaptiveColorCache = new Map<string, ResolvedCellColors>();

export function parseHexColor(color: string): [number, number, number] | null {
  const s = color.trim();
  if (s.startsWith("#")) {
    const hex = s.slice(1);
    if (hex.length === 3 || hex.length === 4) {
      const r = Number.parseInt(hex[0] + hex[0], 16);
      const g = Number.parseInt(hex[1] + hex[1], 16);
      const b = Number.parseInt(hex[2] + hex[2], 16);
      return Number.isNaN(r) || Number.isNaN(g) || Number.isNaN(b) ? null : [r, g, b];
    }
    if (hex.length === 6 || hex.length === 8) {
      const r = Number.parseInt(hex.slice(0, 2), 16);
      const g = Number.parseInt(hex.slice(2, 4), 16);
      const b = Number.parseInt(hex.slice(4, 6), 16);
      return Number.isNaN(r) || Number.isNaN(g) || Number.isNaN(b) ? null : [r, g, b];
    }
    return null;
  }
  const rgbMatch = /^rgba?\(\s*(\d+)\s*,\s*(\d+)\s*,\s*(\d+)/i.exec(s);
  if (rgbMatch) {
    return [
      Math.max(0, Math.min(255, Number.parseInt(rgbMatch[1], 10))),
      Math.max(0, Math.min(255, Number.parseInt(rgbMatch[2], 10))),
      Math.max(0, Math.min(255, Number.parseInt(rgbMatch[3], 10))),
    ];
  }
  return null;
}

export function relativeLuminance(rgb: readonly [number, number, number]): number {
  const linearize = (v: number): number => {
    const s = v / 255;
    return s <= 0.03928 ? s / 12.92 : Math.pow((s + 0.055) / 1.055, 2.4);
  };
  return 0.2126 * linearize(rgb[0]) + 0.7152 * linearize(rgb[1]) + 0.0722 * linearize(rgb[2]);
}

export function contrastRatio(hexA: string, hexB: string): number {
  const rgbA = parseHexColor(hexA);
  const rgbB = parseHexColor(hexB);
  if (!rgbA || !rgbB) return 1;
  const lumA = relativeLuminance(rgbA);
  const lumB = relativeLuminance(rgbB);
  const lighter = Math.max(lumA, lumB);
  const darker = Math.min(lumA, lumB);
  return (lighter + 0.05) / (darker + 0.05);
}

function rgbToHsl(r: number, g: number, b: number): [number, number, number] {
  const rn = r / 255;
  const gn = g / 255;
  const bn = b / 255;
  const max = Math.max(rn, gn, bn);
  const min = Math.min(rn, gn, bn);
  const d = max - min;
  const l = (max + min) / 2;
  if (d === 0) return [0, 0, l];
  const s = l > 0.5 ? d / (2 - max - min) : d / (max + min);
  let h = 0;
  if (max === rn) h = (gn - bn) / d + (gn < bn ? 6 : 0);
  else if (max === gn) h = (bn - rn) / d + 2;
  else h = (rn - gn) / d + 4;
  return [h / 6, s, l];
}

function hslToHex(h: number, s: number, l: number): string {
  const hue2rgb = (p: number, q: number, t: number): number => {
    let tt = t;
    if (tt < 0) tt += 1;
    if (tt > 1) tt -= 1;
    if (tt < 1 / 6) return p + (q - p) * 6 * tt;
    if (tt < 1 / 2) return q;
    if (tt < 2 / 3) return p + (q - p) * (2 / 3 - tt) * 6;
    return p;
  };
  let r: number;
  let g: number;
  let b: number;
  if (s === 0) {
    r = l;
    g = l;
    b = l;
  } else {
    const q = l < 0.5 ? l * (1 + s) : l + s - l * s;
    const p = 2 * l - q;
    r = hue2rgb(p, q, h + 1 / 3);
    g = hue2rgb(p, q, h);
    b = hue2rgb(p, q, h - 1 / 3);
  }
  const toHex = (v: number) =>
    Math.round(Math.max(0, Math.min(255, v * 255)))
      .toString(16)
      .padStart(2, "0");
  return `#${toHex(r)}${toHex(g)}${toHex(b)}`;
}

export function resolveAdaptiveCanvasColors(
  rawColor: string | null | undefined,
  rawBg: string | null | undefined,
  theme: CanvasThemePalette,
): ResolvedCellColors {
  const colorStr = typeof rawColor === "string" ? rawColor.trim() : "";
  const bgStr = typeof rawBg === "string" ? rawBg.trim() : "";
  const cacheKey = `${theme.mode}|${colorStr}|${bgStr}`;
  const cached = adaptiveColorCache.get(cacheKey);
  if (cached) return cached;

  const hasBg = bgStr.length > 0;
  const hasColor = colorStr.length > 0;
  const defaultBg = theme.defaultCellBg;
  const defaultText = theme.defaultCellText;

  let result: ResolvedCellColors;
  if (!hasBg && !hasColor) {
    result = { bg: defaultBg, color: defaultText };
  } else if (hasBg && !hasColor) {
    const cDark = contrastRatio("#0a0a0a", bgStr);
    const cLight = contrastRatio("#f9fbff", bgStr);
    result = { bg: bgStr, color: cDark >= cLight ? "#0a0a0a" : "#f9fbff" };
  } else if (hasBg && hasColor) {
    result = { bg: bgStr, color: colorStr };
  } else {
    const ratio = contrastRatio(colorStr, defaultBg);
    if (ratio >= 4.5) {
      result = { bg: defaultBg, color: colorStr };
    } else {
      const rgb = parseHexColor(colorStr);
      if (!rgb) {
        result = { bg: defaultBg, color: defaultText };
      } else {
        const chroma = Math.max(rgb[0], rgb[1], rgb[2]) - Math.min(rgb[0], rgb[1], rgb[2]);
        if (chroma <= 16) {
          result = { bg: defaultBg, color: defaultText };
        } else {
          const [h, s, l0] = rgbToHsl(rgb[0], rgb[1], rgb[2]);
          const towardLight = theme.mode === "dark";
          let lo = towardLight ? l0 : 0;
          let hi = towardLight ? 1 : l0;
          let best = defaultText;
          for (let step = 0; step < 10; step++) {
            const mid = (lo + hi) / 2;
            const candidate = hslToHex(h, s, mid);
            if (contrastRatio(candidate, defaultBg) >= 4.5) {
              best = candidate;
              if (towardLight) hi = mid;
              else lo = mid;
            } else {
              if (towardLight) lo = mid;
              else hi = mid;
            }
          }
          result = { bg: defaultBg, color: best };
        }
      }
    }
  }

  if (adaptiveColorCache.size >= ADAPTIVE_COLOR_CACHE_LIMIT) {
    adaptiveColorCache.clear();
  }
  adaptiveColorCache.set(cacheKey, result);
  return result;
}

export function resolveAdaptiveBorderColor(
  rawBorderColor: string | null | undefined,
  effectiveBg: string,
  theme: CanvasThemePalette,
): string {
  const borderStr = typeof rawBorderColor === "string" ? rawBorderColor.trim() : "";
  if (!borderStr) return theme.mode === "dark" ? "#71717a" : "#000000";
  if (
    theme.mode === "dark" &&
    effectiveBg === theme.defaultCellBg &&
    contrastRatio(borderStr, effectiveBg) < 2.5
  ) {
    return "#71717a";
  }
  return borderStr;
}

const LIGHT_REF_PALETTE: readonly FormulaRefColorPair[] = [
  { stroke: "#0058b8", fill: "rgba(0, 88, 184, 0.10)" },
  { stroke: "#047857", fill: "rgba(4, 120, 87, 0.10)" },
  { stroke: "#6d28d9", fill: "rgba(109, 40, 217, 0.10)" },
  { stroke: "#a14607", fill: "rgba(161, 70, 7, 0.10)" },
  { stroke: "#be123c", fill: "rgba(190, 18, 60, 0.10)" },
  { stroke: "#0e7490", fill: "rgba(14, 116, 144, 0.10)" },
];

const DARK_REF_PALETTE: readonly FormulaRefColorPair[] = [
  { stroke: "#60a5fa", fill: "rgba(96, 165, 250, 0.16)" },
  { stroke: "#34d399", fill: "rgba(52, 211, 153, 0.16)" },
  { stroke: "#a78bfa", fill: "rgba(167, 139, 250, 0.16)" },
  { stroke: "#fbbf24", fill: "rgba(251, 191, 36, 0.16)" },
  { stroke: "#fb7185", fill: "rgba(251, 113, 133, 0.16)" },
  { stroke: "#22d3ee", fill: "rgba(34, 211, 238, 0.16)" },
];

export function getFormulaRefPalette(resolved: ResolvedTheme): readonly FormulaRefColorPair[] {
  return resolved === "dark" ? DARK_REF_PALETTE : LIGHT_REF_PALETTE;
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
