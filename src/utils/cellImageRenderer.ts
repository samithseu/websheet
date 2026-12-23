import type { XSpreadsheetCell, XSpreadsheetCellImageDrawer } from "../types/spreadsheet";
import type { MediaAsset, WorkbookAssets } from "../types/workbookAssets";

interface CacheEntry {
  url: string;
  image: ImageBitmap | HTMLImageElement | null;
  loading: boolean;
  failed: boolean;
}

const MAX_CACHE_ENTRIES = 128;

/**
 * Bounded LRU cache of decoded in-cell images (`ImageBitmap` or `HTMLImageElement`)
 * with deterministic ObjectURL revocation and `ImageBitmap.close()` cleanup.
 */
export class CellImageCache {
  private entries = new Map<string, CacheEntry>();
  private pendingRafId: number | null = null;
  private pendingOnReady: (() => void) | null = null;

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
      const blob = new Blob([asset.bytes as BlobPart], { type: asset.mimeType });
      this.startDecode(asset.id, blob, existing, onReady);
      return null;
    }

    const blob = new Blob([asset.bytes as BlobPart], { type: asset.mimeType });
    const url = URL.createObjectURL(blob);
    const entry: CacheEntry = { url, image: null, loading: false, failed: false };
    this.set(asset.id, entry);
    this.startDecode(asset.id, blob, entry, onReady);
    return null;
  }

  private scheduleOnReady(onReady: () => void) {
    this.pendingOnReady = onReady;
    if (this.pendingRafId !== null) return;
    if (typeof requestAnimationFrame === "function") {
      this.pendingRafId = requestAnimationFrame(() => {
        this.pendingRafId = null;
        const cb = this.pendingOnReady;
        this.pendingOnReady = null;
        cb?.();
      });
    } else {
      const cb = this.pendingOnReady;
      this.pendingOnReady = null;
      cb?.();
    }
  }

  private startDecode(id: string, blob: Blob, entry: CacheEntry, onReady: () => void) {
    entry.loading = true;
    if (typeof createImageBitmap === "function") {
      createImageBitmap(blob).then(
        (bitmap) => {
          entry.loading = false;
          if (this.entries.get(id) !== entry) {
            try {
              bitmap.close();
            } catch {
              // Ignore close errors
            }
            return;
          }
          entry.image = bitmap;
          this.scheduleOnReady(onReady);
        },
        () => {
          if (this.entries.get(id) !== entry) {
            entry.loading = false;
            return;
          }
          this.decodeWithImageElement(id, entry, onReady);
        },
      );
      return;
    }
    this.decodeWithImageElement(id, entry, onReady);
  }

  private decodeWithImageElement(id: string, entry: CacheEntry, onReady: () => void) {
    const img = new Image();
    img.decoding = "async";
    const finish = () => {
      entry.loading = false;
      if (this.entries.get(id) !== entry) return;
      entry.image = img;
      this.scheduleOnReady(onReady);
    };
    const fail = () => {
      entry.loading = false;
      if (this.entries.get(id) !== entry) return;
      entry.failed = true;
    };
    img.src = entry.url;
    if (typeof img.decode === "function") {
      img.decode().then(finish, fail);
    } else {
      img.onload = finish;
      img.onerror = fail;
    }
  }

  private touch(id: string, entry: CacheEntry) {
    if (this.entries.size < MAX_CACHE_ENTRIES) return;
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
    entry.image = null;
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
    if (this.pendingRafId !== null && typeof cancelAnimationFrame === "function") {
      cancelAnimationFrame(this.pendingRafId);
      this.pendingRafId = null;
    }
    this.pendingOnReady = null;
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
    const x1 = Math.round((box.x + pad) * dpr);
    const y1 = Math.round((box.y + pad) * dpr);
    const x2 = Math.round((box.x + box.width - pad) * dpr);
    const y2 = Math.round((box.y + box.height - pad) * dpr);
    const boxW = x2 - x1;
    const boxH = y2 - y1;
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

    const drawW = Math.max(1, Math.round(srcW * scale));
    const drawH = Math.max(1, Math.round(srcH * scale));
    const drawX = Math.round(x1 + (boxW - drawW) / 2);
    const drawY = Math.round(y1 + (boxH - drawH) / 2);

    ctx.save();
    ctx.imageSmoothingEnabled = true;
    ctx.imageSmoothingQuality = "high";
    ctx.beginPath();
    ctx.rect(x1, y1, boxW, boxH);
    ctx.clip();
    ctx.drawImage(drawable, drawX, drawY, drawW, drawH);
    ctx.restore();
  };
}
