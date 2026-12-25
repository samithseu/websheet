import type { XSpreadsheetData } from "../types/spreadsheet";
import type { WorkbookAssets } from "../types/workbookAssets";

export type FontGroup = "khmer" | "english" | "system";

export interface FontOption {
  key: string;
  title: string;
  group: FontGroup;
  fallback: "sans-serif" | "serif" | "monospace";
  bundled: boolean;
}

/**
 * Self-hosted font catalog:
 * - 27 Google Fonts Khmer families
 * - 16 popular English Google Fonts
 * - 8 system fallback fonts (zero asset cost)
 */
const FONT_ROWS: ReadonlyArray<
  readonly [key: string, group: FontGroup, fallback?: FontOption["fallback"]]
> = [
  // Khmer (27)
  ["Angkor", "khmer"],
  ["Battambang", "khmer"],
  ["Bayon", "khmer"],
  ["Bokor", "khmer"],
  ["Chenla", "khmer"],
  ["Content", "khmer"],
  ["Dangrek", "khmer"],
  ["Fasthand", "khmer"],
  ["Freehand", "khmer"],
  ["Hanuman", "khmer"],
  ["Kantumruy Pro", "khmer"],
  ["Kdam Thmor Pro", "khmer"],
  ["Khmer", "khmer"],
  ["Koh Santepheap", "khmer"],
  ["Konkhmer Sleokchher", "khmer"],
  ["Koulen", "khmer"],
  ["Metal", "khmer"],
  ["Moul", "khmer", "serif"],
  ["Moulpali", "khmer", "serif"],
  ["Nokora", "khmer"],
  ["Noto Sans Khmer", "khmer"],
  ["Noto Serif Khmer", "khmer", "serif"],
  ["Odor Mean Chey", "khmer"],
  ["Preahvihear", "khmer"],
  ["Siemreap", "khmer"],
  ["Suwannaphum", "khmer"],
  ["Taprom", "khmer"],
  // Popular English (16)
  ["Inter", "english"],
  ["Roboto", "english"],
  ["Open Sans", "english"],
  ["Lato", "english"],
  ["Montserrat", "english"],
  ["Poppins", "english"],
  ["Source Sans 3", "english"],
  ["Nunito", "english"],
  ["Work Sans", "english"],
  ["Merriweather", "english", "serif"],
  ["Playfair Display", "english", "serif"],
  ["Lora", "english", "serif"],
  ["PT Serif", "english", "serif"],
  ["JetBrains Mono", "english", "monospace"],
  ["Fira Code", "english", "monospace"],
  ["Roboto Mono", "english", "monospace"],
  // System Fallback (8)
  ["Arial", "system"],
  ["Calibri", "system"],
  ["Helvetica", "system"],
  ["Times New Roman", "system", "serif"],
  ["Georgia", "system", "serif"],
  ["Verdana", "system"],
  ["Courier New", "system", "monospace"],
  ["Comic Sans MS", "system"],
];

export const FONT_CATALOG: readonly FontOption[] = FONT_ROWS.map(([key, group, fallback]) => ({
  key,
  title: key,
  group,
  fallback: fallback ?? "sans-serif",
  bundled: group !== "system",
}));

const FONT_BY_LOWER = new Map<string, FontOption>();
for (const opt of FONT_CATALOG) {
  FONT_BY_LOWER.set(opt.key.toLowerCase(), opt);
}

/**
 * Maps Windows Khmer OS & legacy font names to bundled Google Khmer / English equivalents.
 */
export const KHMER_FONT_ALIASES: Readonly<Record<string, string>> = {
  "khmer os siemreap": "Siemreap",
  "khmer os battambang": "Battambang",
  "khmer os muol light": "Moul",
  "khmer os muol": "Moul",
  "khmer os moul": "Moul",
  "khmer os muol pali": "Moulpali",
  "khmer os metal chrieng": "Metal",
  "khmer os bokor": "Bokor",
  "khmer os content": "Content",
  "khmer os fasthand": "Fasthand",
  "khmer os freehand": "Freehand",
  "khmer os koulen": "Koulen",
  "khmer os dangrek": "Dangrek",
  "khmer os": "Khmer",
  daunpenh: "Khmer",
  "khmer os system": "Noto Sans Khmer",
  "khmer ui": "Noto Sans Khmer",
  "leelawadee ui": "Noto Sans Khmer",
  kantumruy: "Kantumruy Pro",
  "kdam thmor": "Kdam Thmor Pro",
  "source sans pro": "Source Sans 3",
};

/**
 * Strips characters that can break Canvas `ctx.font`, CSS `font-family`,
 * or HTML attribute contexts, and truncates to 64 characters.
 */
export function sanitizeFontFamily(rawName: string): string {
  if (!rawName || typeof rawName !== "string") return "";
  return rawName
    .replace(/["';\r\n{}<>\\]/g, "")
    .replace(/\s+/g, " ")
    .trim()
    .slice(0, 64);
}

/**
 * Resolves known Khmer OS & legacy font aliases to canonical bundled names.
 * Falls back to the sanitized input name when no alias matches.
 */
export function resolveFontAlias(rawName: string): string {
  const sanitized = sanitizeFontFamily(rawName);
  if (!sanitized) return "";
  const lower = sanitized.toLowerCase();
  const alias = KHMER_FONT_ALIASES[lower];
  if (alias) return alias;
  const canonical = FONT_BY_LOWER.get(lower);
  return canonical ? canonical.key : sanitized;
}

function getFallbackForFont(family: string): "sans-serif" | "serif" | "monospace" {
  const entry = FONT_BY_LOWER.get(family.toLowerCase());
  return entry?.fallback ?? "sans-serif";
}

function quoteFamily(family: string): string {
  if (!family) return "";
  return /^[A-Za-z][A-Za-z0-9-]*$/.test(family) ? family : `"${family}"`;
}

export function formatCanvasFontFamily(rawName?: string): string {
  const resolved = rawName ? resolveFontAlias(rawName) : "";
  if (!resolved) return "Arial, sans-serif";
  const fallback = getFallbackForFont(resolved);
  return `${quoteFamily(resolved)}, ${fallback}`;
}

export function formatCssFontFamily(rawName?: string): string {
  const resolved = rawName ? resolveFontAlias(rawName) : "";
  if (!resolved) return "inherit";
  const fallback = getFallbackForFont(resolved);
  return `${quoteFamily(resolved)}, ${fallback}`;
}

const FONT_LOADERS: Readonly<Record<string, () => Promise<unknown>>> = {
  // Khmer (27)
  angkor: () =>
    Promise.all([
      import("@fontsource/angkor/khmer-400.css"),
      import("@fontsource/angkor/latin-400.css"),
    ]),
  battambang: () =>
    Promise.all([
      import("@fontsource/battambang/khmer-400.css"),
      import("@fontsource/battambang/khmer-700.css"),
      import("@fontsource/battambang/latin-400.css"),
      import("@fontsource/battambang/latin-700.css"),
    ]),
  bayon: () =>
    Promise.all([
      import("@fontsource/bayon/khmer-400.css"),
      import("@fontsource/bayon/latin-400.css"),
    ]),
  bokor: () =>
    Promise.all([
      import("@fontsource/bokor/khmer-400.css"),
      import("@fontsource/bokor/latin-400.css"),
    ]),
  chenla: () => import("@fontsource/chenla/khmer-400.css"),
  content: () =>
    Promise.all([
      import("@fontsource/content/khmer-400.css"),
      import("@fontsource/content/khmer-700.css"),
    ]),
  dangrek: () =>
    Promise.all([
      import("@fontsource/dangrek/khmer-400.css"),
      import("@fontsource/dangrek/latin-400.css"),
    ]),
  fasthand: () =>
    Promise.all([
      import("@fontsource/fasthand/khmer-400.css"),
      import("@fontsource/fasthand/latin-400.css"),
    ]),
  freehand: () =>
    Promise.all([
      import("@fontsource/freehand/khmer-400.css"),
      import("@fontsource/freehand/latin-400.css"),
    ]),
  hanuman: () =>
    Promise.all([
      import("@fontsource/hanuman/khmer-400.css"),
      import("@fontsource/hanuman/khmer-700.css"),
      import("@fontsource/hanuman/latin-400.css"),
      import("@fontsource/hanuman/latin-700.css"),
    ]),
  "kantumruy pro": () =>
    Promise.all([
      import("@fontsource/kantumruy-pro/khmer-400.css"),
      import("@fontsource/kantumruy-pro/khmer-700.css"),
      import("@fontsource/kantumruy-pro/latin-400.css"),
      import("@fontsource/kantumruy-pro/latin-700.css"),
    ]),
  "kdam thmor pro": () =>
    Promise.all([
      import("@fontsource/kdam-thmor-pro/khmer-400.css"),
      import("@fontsource/kdam-thmor-pro/latin-400.css"),
    ]),
  khmer: () => import("@fontsource/khmer/khmer-400.css"),
  "koh santepheap": () =>
    Promise.all([
      import("@fontsource/koh-santepheap/khmer-400.css"),
      import("@fontsource/koh-santepheap/khmer-700.css"),
      import("@fontsource/koh-santepheap/latin-400.css"),
      import("@fontsource/koh-santepheap/latin-700.css"),
    ]),
  "konkhmer sleokchher": () =>
    Promise.all([
      import("@fontsource/konkhmer-sleokchher/khmer-400.css"),
      import("@fontsource/konkhmer-sleokchher/latin-400.css"),
    ]),
  koulen: () =>
    Promise.all([
      import("@fontsource/koulen/khmer-400.css"),
      import("@fontsource/koulen/latin-400.css"),
    ]),
  metal: () =>
    Promise.all([
      import("@fontsource/metal/khmer-400.css"),
      import("@fontsource/metal/latin-400.css"),
    ]),
  moul: () =>
    Promise.all([
      import("@fontsource/moul/khmer-400.css"),
      import("@fontsource/moul/latin-400.css"),
    ]),
  moulpali: () =>
    Promise.all([
      import("@fontsource/moulpali/khmer-400.css"),
      import("@fontsource/moulpali/latin-400.css"),
    ]),
  nokora: () =>
    Promise.all([
      import("@fontsource/nokora/khmer-400.css"),
      import("@fontsource/nokora/khmer-700.css"),
      import("@fontsource/nokora/latin-400.css"),
      import("@fontsource/nokora/latin-700.css"),
    ]),
  "noto sans khmer": () =>
    Promise.all([
      import("@fontsource/noto-sans-khmer/khmer-400.css"),
      import("@fontsource/noto-sans-khmer/khmer-700.css"),
      import("@fontsource/noto-sans-khmer/latin-400.css"),
      import("@fontsource/noto-sans-khmer/latin-700.css"),
    ]),
  "noto serif khmer": () =>
    Promise.all([
      import("@fontsource/noto-serif-khmer/khmer-400.css"),
      import("@fontsource/noto-serif-khmer/khmer-700.css"),
      import("@fontsource/noto-serif-khmer/latin-400.css"),
      import("@fontsource/noto-serif-khmer/latin-700.css"),
    ]),
  "odor mean chey": () =>
    Promise.all([
      import("@fontsource/odor-mean-chey/khmer-400.css"),
      import("@fontsource/odor-mean-chey/latin-400.css"),
    ]),
  preahvihear: () =>
    Promise.all([
      import("@fontsource/preahvihear/khmer-400.css"),
      import("@fontsource/preahvihear/latin-400.css"),
    ]),
  siemreap: () => import("@fontsource/siemreap/khmer-400.css"),
  suwannaphum: () =>
    Promise.all([
      import("@fontsource/suwannaphum/khmer-400.css"),
      import("@fontsource/suwannaphum/khmer-700.css"),
      import("@fontsource/suwannaphum/latin-400.css"),
      import("@fontsource/suwannaphum/latin-700.css"),
    ]),
  taprom: () =>
    Promise.all([
      import("@fontsource/taprom/khmer-400.css"),
      import("@fontsource/taprom/latin-400.css"),
    ]),

  // English (16)
  inter: () =>
    Promise.all([
      import("@fontsource/inter/latin-400.css"),
      import("@fontsource/inter/latin-700.css"),
    ]),
  roboto: () =>
    Promise.all([
      import("@fontsource/roboto/latin-400.css"),
      import("@fontsource/roboto/latin-700.css"),
    ]),
  "open sans": () =>
    Promise.all([
      import("@fontsource/open-sans/latin-400.css"),
      import("@fontsource/open-sans/latin-700.css"),
    ]),
  lato: () =>
    Promise.all([
      import("@fontsource/lato/latin-400.css"),
      import("@fontsource/lato/latin-700.css"),
    ]),
  montserrat: () =>
    Promise.all([
      import("@fontsource/montserrat/latin-400.css"),
      import("@fontsource/montserrat/latin-700.css"),
    ]),
  poppins: () =>
    Promise.all([
      import("@fontsource/poppins/latin-400.css"),
      import("@fontsource/poppins/latin-700.css"),
    ]),
  "source sans 3": () =>
    Promise.all([
      import("@fontsource/source-sans-3/latin-400.css"),
      import("@fontsource/source-sans-3/latin-700.css"),
    ]),
  nunito: () =>
    Promise.all([
      import("@fontsource/nunito/latin-400.css"),
      import("@fontsource/nunito/latin-700.css"),
    ]),
  "work sans": () =>
    Promise.all([
      import("@fontsource/work-sans/latin-400.css"),
      import("@fontsource/work-sans/latin-700.css"),
    ]),
  merriweather: () =>
    Promise.all([
      import("@fontsource/merriweather/latin-400.css"),
      import("@fontsource/merriweather/latin-700.css"),
    ]),
  "playfair display": () =>
    Promise.all([
      import("@fontsource/playfair-display/latin-400.css"),
      import("@fontsource/playfair-display/latin-700.css"),
    ]),
  lora: () =>
    Promise.all([
      import("@fontsource/lora/latin-400.css"),
      import("@fontsource/lora/latin-700.css"),
    ]),
  "pt serif": () =>
    Promise.all([
      import("@fontsource/pt-serif/latin-400.css"),
      import("@fontsource/pt-serif/latin-700.css"),
    ]),
  "jetbrains mono": () =>
    Promise.all([
      import("@fontsource/jetbrains-mono/latin-400.css"),
      import("@fontsource/jetbrains-mono/latin-700.css"),
    ]),
  "fira code": () =>
    Promise.all([
      import("@fontsource/fira-code/latin-400.css"),
      import("@fontsource/fira-code/latin-700.css"),
    ]),
  "roboto mono": () =>
    Promise.all([
      import("@fontsource/roboto-mono/latin-400.css"),
      import("@fontsource/roboto-mono/latin-700.css"),
    ]),
};

const loadPromises = new Map<string, Promise<void>>();

/**
 * Lazily loads a bundled `@fontsource/*` font stylesheet once and waits for
 * `document.fonts.load(...)` when available. Safe to call in Node/happy-dom.
 */
export function ensureFontLoaded(family: string): Promise<void> {
  const resolved = resolveFontAlias(family);
  if (!resolved) return Promise.resolve();
  const key = resolved.toLowerCase();
  const loader = FONT_LOADERS[key];
  if (!loader) return Promise.resolve();

  const existing = loadPromises.get(key);
  if (existing) return existing;

  const task = loader()
    .then(async () => {
      if (
        typeof document !== "undefined" &&
        document.fonts &&
        typeof document.fonts.load === "function"
      ) {
        try {
          await document.fonts.load(`13px ${quoteFamily(resolved)}`);
        } catch {
          // Ignore individual font face load errors in restricted environments
        }
      }
    })
    .catch(() => {
      loadPromises.delete(key);
    });

  loadPromises.set(key, task);
  return task;
}

/**
 * Collects unique sanitized font names referenced by workbook cell styles and textbox overlays.
 */
export function collectWorkbookFontNames(
  sheets: XSpreadsheetData,
  assets?: WorkbookAssets,
): string[] {
  const seen = new Set<string>();
  const out: string[] = [];
  const add = (raw?: string) => {
    if (!raw) return;
    const resolved = resolveFontAlias(raw);
    if (!resolved) return;
    const lower = resolved.toLowerCase();
    if (seen.has(lower)) return;
    seen.add(lower);
    out.push(resolved);
  };

  for (const sheet of sheets) {
    if (!Array.isArray(sheet.styles)) continue;
    for (const style of sheet.styles) {
      if (style && typeof style === "object" && style.font?.name) {
        add(style.font.name);
      }
    }
  }

  if (assets?.overlaysBySheet) {
    for (const list of Object.values(assets.overlaysBySheet)) {
      for (const item of list) {
        if (item.kind === "textbox" && item.style?.fontFamily) {
          add(item.style.fontFamily);
        }
      }
    }
  }

  return out;
}

export async function ensureWorkbookFontsLoaded(
  sheets: XSpreadsheetData,
  assets?: WorkbookAssets,
): Promise<void> {
  const names = collectWorkbookFontNames(sheets, assets);
  if (names.length === 0) return;
  await Promise.all(names.map((name) => ensureFontLoaded(name)));
}
