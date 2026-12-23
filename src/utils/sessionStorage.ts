import type { ClosedSheetSnapshot, PersistedSessionSnapshot } from "../types/spreadsheet";
import type { MediaAsset } from "../types/workbookAssets";

export const DB_NAME = "websheet-recovery-db";
export const DB_VERSION = 2;
export const STORE_NAME = "sessions";
export const MEDIA_STORE_NAME = "media";
export const ACTIVE_SESSION_KEY = "active";
export const MAX_CLOSED_SHEETS = 15;

interface StoredSessionRecord extends PersistedSessionSnapshot {
  mediaIds?: string[];
}

type SaveResult = { ok: boolean; quotaWarning?: string };

let cachedDb: IDBDatabase | null = null;
let openPromise: Promise<IDBDatabase> | null = null;
const persistedMediaIds = new Set<string>();
let mediaIdsSeeded = false;
let inFlightSave: Promise<SaveResult> | null = null;
let pendingSnapshot: PersistedSessionSnapshot | null = null;

function openDb(): Promise<IDBDatabase> {
  if (cachedDb) return Promise.resolve(cachedDb);
  if (openPromise) return openPromise;

  openPromise = new Promise<IDBDatabase>((resolve, reject) => {
    if (typeof indexedDB === "undefined") {
      openPromise = null;
      reject(new Error("IndexedDB is not available in this environment."));
      return;
    }

    const req = indexedDB.open(DB_NAME, DB_VERSION);

    req.onupgradeneeded = () => {
      const db = req.result;
      if (!db.objectStoreNames.contains(STORE_NAME)) {
        db.createObjectStore(STORE_NAME);
      }
      if (!db.objectStoreNames.contains(MEDIA_STORE_NAME)) {
        db.createObjectStore(MEDIA_STORE_NAME);
      }
    };

    req.onsuccess = () => {
      const db = req.result;
      db.onversionchange = () => {
        db.close();
        cachedDb = null;
        openPromise = null;
        persistedMediaIds.clear();
        mediaIdsSeeded = false;
      };
      cachedDb = db;
      openPromise = null;
      resolve(db);
    };

    req.onerror = () => {
      openPromise = null;
      reject(req.error ?? new Error("Failed to open IndexedDB."));
    };

    req.onblocked = () => {
      openPromise = null;
      reject(new Error("IndexedDB open request was blocked by another tab."));
    };
  });

  return openPromise;
}

async function ensureMediaIdsSeeded(db: IDBDatabase): Promise<void> {
  if (mediaIdsSeeded) return;
  const keys = await new Promise<IDBValidKey[]>((resolve, reject) => {
    const tx = db.transaction(MEDIA_STORE_NAME, "readonly");
    const req = tx.objectStore(MEDIA_STORE_NAME).getAllKeys();
    req.onsuccess = () => resolve(req.result);
    req.onerror = () => reject(req.error ?? new Error("Failed to read persisted media keys."));
  });
  persistedMediaIds.clear();
  for (const key of keys) {
    if (typeof key === "string") {
      persistedMediaIds.add(key);
    }
  }
  mediaIdsSeeded = true;
}

/**
 * Pre-opens the singleton IDBDatabase handle and seeds known media keys so
 * `visibilitychange` / `pagehide` flushes can start a transaction synchronously.
 */
export async function initSessionDb(): Promise<void> {
  try {
    const db = await openDb();
    await ensureMediaIdsSeeded(db);
  } catch {
    // Non-fatal: private browsing or restricted storage environments
  }
}

function putSnapshotOnDb(db: IDBDatabase, snapshot: PersistedSessionSnapshot): Promise<void> {
  return new Promise<void>((resolve, reject) => {
    const nextIds = Object.keys(snapshot.assets.media);
    const nextIdSet = new Set(nextIds);
    const addedIds: string[] = [];
    for (const id of nextIds) {
      if (!persistedMediaIds.has(id)) {
        addedIds.push(id);
      }
    }
    const removedIds: string[] = [];
    for (const id of persistedMediaIds) {
      if (!nextIdSet.has(id)) {
        removedIds.push(id);
      }
    }

    const tx = db.transaction([STORE_NAME, MEDIA_STORE_NAME], "readwrite");
    const sessionStore = tx.objectStore(STORE_NAME);
    const mediaStore = tx.objectStore(MEDIA_STORE_NAME);

    for (const id of addedIds) {
      const asset = snapshot.assets.media[id];
      if (asset) {
        mediaStore.put(asset, id);
      }
    }
    for (const id of removedIds) {
      mediaStore.delete(id);
    }

    const slimRecord: StoredSessionRecord = {
      ...snapshot,
      assets: {
        media: {},
        overlaysBySheet: snapshot.assets.overlaysBySheet,
      },
      mediaIds: nextIds,
    };
    sessionStore.put(slimRecord, ACTIVE_SESSION_KEY);

    tx.oncomplete = () => {
      for (const id of addedIds) {
        persistedMediaIds.add(id);
      }
      for (const id of removedIds) {
        persistedMediaIds.delete(id);
      }
      resolve();
    };
    tx.onerror = () => reject(tx.error ?? new Error("Failed to save session snapshot."));
    tx.onabort = () => reject(tx.error ?? new Error("Session snapshot transaction aborted."));
  });
}

function isQuotaError(err: unknown): boolean {
  if (!err || typeof err !== "object") return false;
  const name = (err as { name?: string }).name;
  return name === "QuotaExceededError" || name === "NS_ERROR_DOM_QUOTA_REACHED";
}

async function runSave(snapshot: PersistedSessionSnapshot): Promise<SaveResult> {
  try {
    const db = cachedDb ?? (await openDb());
    if (!mediaIdsSeeded) {
      await ensureMediaIdsSeeded(db);
    }
    await putSnapshotOnDb(db, snapshot);
    return { ok: true };
  } catch (err) {
    if (isQuotaError(err) && snapshot.closedSheets.length > 0) {
      try {
        const db = cachedDb ?? (await openDb());
        if (!mediaIdsSeeded) {
          await ensureMediaIdsSeeded(db);
        }
        await putSnapshotOnDb(db, { ...snapshot, closedSheets: [] });
        return {
          ok: true,
          quotaWarning:
            "Browser storage is nearly full. Closed-sheet undo history was trimmed to preserve your active workbook.",
        };
      } catch {
        return {
          ok: false,
          quotaWarning:
            "Browser storage quota exceeded. Auto-save could not store this snapshot locally.",
        };
      }
    }
    return {
      ok: false,
      quotaWarning: isQuotaError(err)
        ? "Browser storage quota exceeded. Auto-save could not store this snapshot locally."
        : undefined,
    };
  }
}

/**
 * Persists the active workbook snapshot locally in IndexedDB using separated
 * metadata (`sessions`) and binary asset (`media`) stores.
 * Coalesces overlapping calls so only the latest snapshot runs next.
 * On quota exhaustion, retries after dropping the closed-sheet undo stack.
 */
export function saveSessionSnapshot(snapshot: PersistedSessionSnapshot): Promise<SaveResult> {
  if (inFlightSave) {
    pendingSnapshot = snapshot;
    return inFlightSave;
  }

  let current: PersistedSessionSnapshot | null = snapshot;
  const saveTask = (async (): Promise<SaveResult> => {
    let lastResult: SaveResult = { ok: true };
    try {
      while (current !== null) {
        const next = current;
        pendingSnapshot = null;
        lastResult = await runSave(next);
        current = pendingSnapshot;
      }
      return lastResult;
    } finally {
      inFlightSave = null;
      pendingSnapshot = null;
    }
  })();

  inFlightSave = saveTask;
  return saveTask;
}

export async function loadSessionSnapshot(): Promise<PersistedSessionSnapshot | null> {
  try {
    const db = cachedDb ?? (await openDb());
    const val = await new Promise<StoredSessionRecord | undefined>((resolve, reject) => {
      const tx = db.transaction(STORE_NAME, "readonly");
      const req = tx.objectStore(STORE_NAME).get(ACTIVE_SESSION_KEY);
      req.onsuccess = () => resolve(req.result as StoredSessionRecord | undefined);
      req.onerror = () => reject(req.error ?? new Error("Failed to read session snapshot."));
    });

    if (!val || val.schemaVersion !== 1 || !Array.isArray(val.sheets)) {
      return null;
    }

    if (!Array.isArray(val.mediaIds)) {
      return val;
    }

    const mediaIds = val.mediaIds;
    const hydratedMedia: Record<string, MediaAsset> = {};
    const foundIds: string[] = [];

    if (mediaIds.length > 0) {
      await new Promise<void>((resolve, reject) => {
        const tx = db.transaction(MEDIA_STORE_NAME, "readonly");
        const store = tx.objectStore(MEDIA_STORE_NAME);
        for (const id of mediaIds) {
          const req = store.get(id);
          req.onsuccess = () => {
            const asset = req.result as MediaAsset | undefined;
            if (asset) {
              hydratedMedia[id] = asset;
              foundIds.push(id);
            }
          };
        }
        tx.oncomplete = () => resolve();
        tx.onerror = () => reject(tx.error ?? new Error("Failed to hydrate session media."));
        tx.onabort = () => reject(tx.error ?? new Error("Session media hydration aborted."));
      });
    }

    persistedMediaIds.clear();
    for (const id of foundIds) {
      persistedMediaIds.add(id);
    }
    mediaIdsSeeded = true;

    return {
      schemaVersion: val.schemaVersion,
      filename: val.filename,
      sheets: val.sheets,
      assets: {
        media: hydratedMedia,
        overlaysBySheet: val.assets?.overlaysBySheet ?? {},
      },
      activeSheetIndex: val.activeSheetIndex,
      closedSheets: val.closedSheets,
      savedAt: val.savedAt,
      hadUnsavedChanges: val.hadUnsavedChanges,
    };
  } catch {
    return null;
  }
}

/**
 * Clears the stored session snapshot and media store. Never throws; if clearing fails
 * (e.g. corrupted DB), closes the handle and deletes the entire database.
 */
export async function clearSessionSnapshot(): Promise<void> {
  pendingSnapshot = null;
  if (inFlightSave) {
    try {
      await inFlightSave;
    } catch {
      // Ignore rejection from in-flight save before clearing
    }
  }

  try {
    const db = cachedDb ?? (await openDb());
    await new Promise<void>((resolve, reject) => {
      const tx = db.transaction([STORE_NAME, MEDIA_STORE_NAME], "readwrite");
      tx.objectStore(STORE_NAME).delete(ACTIVE_SESSION_KEY);
      tx.objectStore(MEDIA_STORE_NAME).clear();
      tx.oncomplete = () => resolve();
      tx.onerror = () => reject(tx.error ?? new Error("Failed to clear session snapshot."));
      tx.onabort = () => reject(tx.error ?? new Error("Clear session transaction aborted."));
    });
    persistedMediaIds.clear();
    mediaIdsSeeded = false;
  } catch {
    persistedMediaIds.clear();
    mediaIdsSeeded = false;
    try {
      if (cachedDb) {
        cachedDb.close();
        cachedDb = null;
      }
      openPromise = null;
      if (typeof indexedDB !== "undefined") {
        await new Promise<void>((resolve) => {
          const del = indexedDB.deleteDatabase(DB_NAME);
          del.onsuccess = () => resolve();
          del.onerror = () => resolve();
          del.onblocked = () => resolve();
        });
      }
    } catch {
      // Never throw from clearSessionSnapshot
    }
  }
}

/**
 * Pure closed-sheet stack helper: pushes a snapshot, capping length at MAX_CLOSED_SHEETS.
 */
export function pushClosedSheet(
  stack: readonly ClosedSheetSnapshot[],
  snapshot: ClosedSheetSnapshot,
  maxSize: number = MAX_CLOSED_SHEETS,
): { nextStack: ClosedSheetSnapshot[]; evicted: ClosedSheetSnapshot[] } {
  const combined = [...stack, snapshot];
  if (combined.length <= maxSize) {
    return { nextStack: combined, evicted: [] };
  }
  const overflow = combined.length - maxSize;
  return {
    nextStack: combined.slice(overflow),
    evicted: combined.slice(0, overflow),
  };
}

/**
 * Pure closed-sheet stack helper: pops the most recently closed sheet.
 */
export function popClosedSheet(stack: readonly ClosedSheetSnapshot[]): {
  snapshot: ClosedSheetSnapshot | null;
  nextStack: ClosedSheetSnapshot[];
} {
  if (stack.length === 0) {
    return { snapshot: null, nextStack: [] };
  }
  return {
    snapshot: stack[stack.length - 1],
    nextStack: stack.slice(0, stack.length - 1),
  };
}

/**
 * Resolves a deterministic unique sheet name when restoring a closed tab
 * whose original name already exists in the workbook.
 */
export function resolveUniqueSheetName(desired: string, existingNames: readonly string[]): string {
  const base = desired.trim() || "Sheet";
  const taken = new Set(existingNames.map((n) => n.toLowerCase()));
  if (!taken.has(base.toLowerCase())) {
    return base;
  }
  const firstCandidate = `${base} (Restored)`;
  if (!taken.has(firstCandidate.toLowerCase())) {
    return firstCandidate;
  }
  let counter = 2;
  while (taken.has(`${base} (Restored ${counter})`.toLowerCase())) {
    counter++;
  }
  return `${base} (Restored ${counter})`;
}
