import type { XSpreadsheetCell, XSpreadsheetCellImageDrawer } from "../types/spreadsheet";
import type { MediaAsset, WorkbookAssets } from "../types/workbookAssets";

interface CacheEntry {
  url: string;
  image: ImageBitmap | HTMLImageElement | null;
  loading: boolean;
  failed: boolean;
}

const MAX_CACHE_ENTRIES = 64;

/**
 * Bounded LRU cache of decoded in-cell images (`ImageBitmap` or `HTMLImageElement`)
 * with deterministic ObjectURL revocation and `ImageBitmap.close()` cleanup.
 */
export class CellImageCache {
  private entries = new Map<string, CacheEntry>();

  getUrl(asset: MediaAsset): string {
    const existing = this.entries.get(asset.id);
    if (existing) {
      this.touch(asset.id, existing);
      return existing.url;
    }
    const blob = new Blob([asset.bytes as BlobPart], { type: asset.mimeType });
    const url = URL.createObjectURL(blob);
    const entry: CacheEntry = { url, image: null, loading: false, failed: false };
    this.set(asset.id, entry);
    return url;
  }

  getDrawable(asset: MediaAsset, onReady: () => void): ImageBitmap | HTMLImageElement | null {
    const existing = this.entries.get(asset.id);
    if (existing) {
      this.touch(asset.id, existing);
      if (existing.image) return existing.image;
      if (existing.loading || existing.failed) return null;
      this.startDecode(asset, existing, onReady);
      return null;
    }

    const blob = new Blob([asset.bytes as BlobPart], { type: asset.mimeType });
    const url = URL.createObjectURL(blob);
    const entry: CacheEntry = { url, image: null, loading: false, failed: false };
    this.set(asset.id, entry);
    this.startDecode(asset, entry, onReady);
    return null;
  }

  private startDecode(asset: MediaAsset, entry: CacheEntry, onReady: () => void) {
    entry.loading = true;
    const img = new Image();
    img.decoding = "async";
    img.onload = () => {
      entry.loading = false;
      if (!this.entries.has(asset.id)) return;
      entry.image = img;
      onReady();
    };
    img.onerror = () => {
      entry.loading = false;
      entry.failed = true;
    };
    img.src = entry.url;
  }

  private touch(id: string, entry: CacheEntry) {
    this.entries.delete(id);
    this.entries.set(id, entry);
  }

  private set(id: string, entry: CacheEntry) {
    this.entries.set(id, entry);
    if (this.entries.size > MAX_CACHE_ENTRIES) {
      const oldestKey = this.entries.keys().next().value;
      if (oldestKey !== undefined) {
        const oldest = this.entries.get(oldestKey);
        if (oldest) this.releaseEntry(oldest);
        this.entries.delete(oldestKey);
      }
    }
  }

  private releaseEntry(entry: CacheEntry) {
    try {
      URL.revokeObjectURL(entry.url);
    } catch {
      // Ignore revoke errors
    }
    if (entry.image && typeof ImageBitmap !== "undefined" && entry.image instanceof ImageBitmap) {
      try {
        entry.image.close();
      } catch {
        // Ignore close errors
      }
    }
  }

  prune(validIds: ReadonlySet<string>) {
    for (const [id, entry] of this.entries.entries()) {
      if (!validIds.has(id)) {
        this.releaseEntry(entry);
        this.entries.delete(id);
      }
    }
  }

  dispose() {
    for (const entry of this.entries.values()) {
      this.releaseEntry(entry);
    }
    this.entries.clear();
  }
}

/**
 * Creates a clipped Canvas 2D cell image drawer callback for x-data-spreadsheet's
 * `renderCell` (`tn`) hook.
 */
export function createCellImageDrawer(
  getAssets: () => WorkbookAssets,
  cache: CellImageCache,
  scheduleReRender: () => void,
): XSpreadsheetCellImageDrawer {
  return (ctx, box, cell: XSpreadsheetCell) => {
    const imgRef = cell.image;
    if (!imgRef?.assetId) return;
    const assets = getAssets();
    const asset = assets.media[imgRef.assetId];
    if (!asset) return;

    const drawable = cache.getDrawable(asset, scheduleReRender);
    if (!drawable) return;

    const pad = 2;
    const dpr = typeof window !== "undefined" ? window.devicePixelRatio || 1 : 1;
    const boxX = Math.round((box.x + pad) * dpr);
    const boxY = Math.round((box.y + pad) * dpr);
    const boxW = Math.max(0, Math.round((box.width - pad * 2) * dpr));
    const boxH = Math.max(0, Math.round((box.height - pad * 2) * dpr));
    if (boxW <= 0 || boxH <= 0) return;

    const srcW =
      drawable instanceof HTMLImageElement
        ? drawable.naturalWidth || asset.width
        : drawable.width || asset.width;
    const srcH =
      drawable instanceof HTMLImageElement
        ? drawable.naturalHeight || asset.height
        : drawable.height || asset.height;
    if (srcW <= 0 || srcH <= 0) return;

    const fit = imgRef.fit || "contain";
    const scaleX = boxW / srcW;
    const scaleY = boxH / srcH;
    const scale = fit === "cover" ? Math.max(scaleX, scaleY) : Math.min(scaleX, scaleY);

    const drawW = srcW * scale;
    const drawH = srcH * scale;
    const drawX = boxX + (boxW - drawW) / 2;
    const drawY = boxY + (boxH - drawH) / 2;

    ctx.save();
    ctx.beginPath();
    ctx.rect(boxX, boxY, boxW, boxH);
    ctx.clip();
    ctx.drawImage(drawable, drawX, drawY, drawW, drawH);
    ctx.restore();
  };
}
