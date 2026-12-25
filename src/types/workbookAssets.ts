export type AllowedImageMime = "image/png" | "image/jpeg" | "image/webp" | "image/gif";
export type ImageExt = "png" | "jpeg" | "webp" | "gif";

export interface MediaAsset {
  /** Stable key, e.g. "img_<8hex>" */
  id: string;
  mimeType: AllowedImageMime;
  ext: ImageExt;
  /** Raw binary stored directly in IDB & exported to xl/media/* */
  bytes: Uint8Array;
  /** Natural pixel width (>0) */
  width: number;
  /** Natural pixel height (>0) */
  height: number;
  altText?: string;
  filename?: string;
}

export interface InCellImageRef {
  /** Key in WorkbookAssets.media */
  assetId: string;
  altText?: string;
  fit: "contain" | "cover";
}

export interface AnchorPoint {
  /** 0-based column index */
  col: number;
  /** 0-based row index */
  row: number;
  /** Pixel offset from column left (1 px = 9525 EMU) */
  colOffPx: number;
  /** Pixel offset from row top (1 px = 9525 EMU) */
  rowOffPx: number;
}

export interface FloatingImageObject {
  id: string;
  kind: "image";
  sheetName: string;
  assetId: string;
  from: AnchorPoint;
  widthPx: number;
  heightPx: number;
  altText: string;
  zIndex: number;
  rotationDeg?: number;
}

export type TextboxHorizontalAlign = "left" | "center" | "right" | "justify";
export type TextboxVerticalAlign = "top" | "middle" | "bottom";

export interface TextboxStyle {
  bgColor: string;
  borderColor: string;
  borderWidth: number;
  textColor: string;
  fontSizePx: number;
  fontWeight: 400 | 500 | 600 | 700;
  textAlign: TextboxHorizontalAlign;
  verticalAlign?: TextboxVerticalAlign;
  borderRadiusPx: number;
  fontFamily?: string;
}

export interface TextboxObject {
  id: string;
  kind: "textbox";
  sheetName: string;
  from: AnchorPoint;
  widthPx: number;
  heightPx: number;
  /** Plain text with \n paragraphs (never HTML) */
  text: string;
  style: TextboxStyle;
  zIndex: number;
}

export type SheetOverlayObject = FloatingImageObject | TextboxObject;

export interface WorkbookAssets {
  media: Record<string, MediaAsset>;
  overlaysBySheet: Record<string, SheetOverlayObject[]>;
}

export const DEFAULT_TEXTBOX_STYLE: TextboxStyle = {
  bgColor: "#ffffff",
  borderColor: "#d4d4d8",
  borderWidth: 1,
  textColor: "#27272a",
  fontSizePx: 13,
  fontWeight: 400,
  textAlign: "left",
  verticalAlign: "top",
  borderRadiusPx: 6,
};

export function normalizeTextboxAlign(val: unknown): TextboxHorizontalAlign {
  if (val === "center" || val === "right" || val === "justify") return val;
  return "left";
}

export function normalizeTextboxVerticalAlign(val: unknown): TextboxVerticalAlign {
  if (val === "middle" || val === "bottom") return val;
  return "top";
}

export function createEmptyWorkbookAssets(): WorkbookAssets {
  return {
    media: {},
    overlaysBySheet: {},
  };
}

/**
 * Returns a new WorkbookAssets object containing only media entries referenced
 * by live sheets, live overlays, or optional extra overlays (e.g. closed sheets stack).
 */
export function pruneUnreferencedMedia(
  assets: WorkbookAssets,
  sheets: ReadonlyArray<{ rows: Record<string | number, unknown> }>,
  extraOverlays?: ReadonlyArray<SheetOverlayObject>,
): WorkbookAssets {
  const referenced = new Set<string>();

  for (const sheet of sheets) {
    const rows = sheet.rows;
    if (!rows || typeof rows !== "object") continue;
    for (const rKey of Object.keys(rows)) {
      const row = rows[rKey] as { cells?: Record<string | number, unknown> } | undefined;
      if (!row || !row.cells || typeof row.cells !== "object") continue;
      for (const cKey of Object.keys(row.cells)) {
        const cell = row.cells[cKey] as { image?: InCellImageRef } | undefined;
        if (cell?.image?.assetId) {
          referenced.add(cell.image.assetId);
        }
      }
    }
  }

  for (const overlayList of Object.values(assets.overlaysBySheet)) {
    for (const item of overlayList) {
      if (item.kind === "image" && item.assetId) {
        referenced.add(item.assetId);
      }
    }
  }

  if (extraOverlays) {
    for (const item of extraOverlays) {
      if (item.kind === "image" && item.assetId) {
        referenced.add(item.assetId);
      }
    }
  }

  const nextMedia: Record<string, MediaAsset> = {};
  let changed = false;
  for (const [id, asset] of Object.entries(assets.media)) {
    if (referenced.has(id)) {
      nextMedia[id] = asset;
    } else {
      changed = true;
    }
  }

  if (!changed) return assets;
  return {
    media: nextMedia,
    overlaysBySheet: assets.overlaysBySheet,
  };
}
