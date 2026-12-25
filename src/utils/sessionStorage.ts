import {
  ensureSheetDimensions,
  type ClosedSheetSnapshot,
  type PersistedSessionSnapshot,
  type XlsxSourcePackage,
} from "../types/spreadsheet";
import type { MediaAsset } from "../types/workbookAssets";

export const DB_NAME = "websheet-recovery-db";
export const DB_VERSION = 3;
export const STORE_NAME = "sessions";
export const MEDIA_STORE_NAME = "media";
export const SOURCE_STORE_NAME = "sourcePackages";
export const ACTIVE_SESSION_KEY = "active";
export const MAX_CLOSED_SHEETS = 15;
export const MAX_PERSISTED_SOURCE_BYTES = 16 * 1024 * 1024; // 16 MiB

interface StoredSessionRecord extends PersistedSessionSnapshot {
  mediaIds?: string[];
  sourcePackageId?: string;
}

export interface SaveResult {
  ok: boolean;
  quotaWarning?: string;
  errorName?: string;
  errorMessage?: string;
}

let cachedDb: IDBDatabase | null = null;
let openPromise: Promise<IDBDatabase> | null = null;
const persistedMediaIds = new Set<string>();
const persistedSourceIds = new Set<string>();
const quotaSkippedSourceIds = new Set<string>();
let mediaIdsSeeded = false;
let sourceIdsSeeded = false;
let inFlightSave: Promise<SaveResult> | null = null;
let pendingSnapshot: PersistedSessionSnapshot | null = null;
let opEpoch = 0;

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
      if (!db.objectStoreNames.contains(SOURCE_STORE_NAME)) {
        db.createObjectStore(SOURCE_STORE_NAME);
      }
    };

    req.onsuccess = () => {
      const db = req.result;
      const resetHandle = () => {
        cachedDb = null;
        openPromise = null;
        persistedMediaIds.clear();
        persistedSourceIds.clear();
        quotaSkippedSourceIds.clear();
        mediaIdsSeeded = false;
        sourceIdsSeeded = false;
      };
      db.onversionchange = () => {
        db.close();
        resetHandle();
      };
      db.onclose = () => {
        resetHandle();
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
  if (mediaIdsSeeded && sourceIdsSeeded) return;
  const hasSourceStore = db.objectStoreNames.contains(SOURCE_STORE_NAME);
  const storeNames = hasSourceStore ? [MEDIA_STORE_NAME, SOURCE_STORE_NAME] : [MEDIA_STORE_NAME];
  await new Promise<void>((resolve, reject) => {
    const tx = db.transaction(storeNames, "readonly");
    const mediaReq = tx.objectStore(MEDIA_STORE_NAME).getAllKeys();
    let mediaKeys: IDBValidKey[] = [];
    let sourceKeys: IDBValidKey[] = [];
    mediaReq.onsuccess = () => {
      mediaKeys = mediaReq.result;
    };
    if (hasSourceStore) {
      const sourceReq = tx.objectStore(SOURCE_STORE_NAME).getAllKeys();
      sourceReq.onsuccess = () => {
        sourceKeys = sourceReq.result;
      };
    }
    tx.oncomplete = () => {
      persistedMediaIds.clear();
      for (const key of mediaKeys) {
        if (typeof key === "string") persistedMediaIds.add(key);
      }
      mediaIdsSeeded = true;
      persistedSourceIds.clear();
      for (const key of sourceKeys) {
        if (typeof key === "string") persistedSourceIds.add(key);
      }
      sourceIdsSeeded = true;
      resolve();
    };
    tx.onerror = () => reject(tx.error ?? new Error("Failed to read persisted keys."));
    tx.onabort = () => reject(tx.error ?? new Error("Key seeding transaction aborted."));
  });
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

    const eligibleSource =
      snapshot.xlsxSource &&
      snapshot.xlsxSource.byteLength <= MAX_PERSISTED_SOURCE_BYTES &&
      !quotaSkippedSourceIds.has(snapshot.xlsxSource.id)
        ? snapshot.xlsxSource
        : undefined;
    const nextSourceId = eligibleSource?.id;
    const sourceToPut =
      eligibleSource && !persistedSourceIds.has(eligibleSource.id) ? eligibleSource : null;
    const staleSourceIds: string[] = [];
    for (const id of persistedSourceIds) {
      if (id !== nextSourceId) staleSourceIds.push(id);
    }

    const tx = db.transaction([STORE_NAME, MEDIA_STORE_NAME, SOURCE_STORE_NAME], "readwrite");
    const sessionStore = tx.objectStore(STORE_NAME);
    const mediaStore = tx.objectStore(MEDIA_STORE_NAME);
    const sourceStore = tx.objectStore(SOURCE_STORE_NAME);

    for (const id of addedIds) {
      const asset = snapshot.assets.media[id];
      if (asset) {
        mediaStore.put(asset, id);
      }
    }
    for (const id of removedIds) {
      mediaStore.delete(id);
    }
    if (sourceToPut) {
      sourceStore.put(sourceToPut, sourceToPut.id);
    }
    for (const id of staleSourceIds) {
      sourceStore.delete(id);
    }

    const slimRecord: StoredSessionRecord = {
      schemaVersion: snapshot.schemaVersion,
      filename: snapshot.filename,
      sheets: snapshot.sheets,
      assets: {
        media: {},
        overlaysBySheet: snapshot.assets.overlaysBySheet,
      },
      activeSheetIndex: snapshot.activeSheetIndex,
      closedSheets: snapshot.closedSheets,
      savedAt: snapshot.savedAt,
      hadUnsavedChanges: snapshot.hadUnsavedChanges,
      mediaIds: nextIds,
      ...(nextSourceId ? { sourcePackageId: nextSourceId } : {}),
      ...(snapshot.sheetStructureMutated ? { sheetStructureMutated: true } : {}),
    };
    sessionStore.put(slimRecord, ACTIVE_SESSION_KEY);
    if (typeof tx.commit === "function") {
      try {
        tx.commit();
      } catch {
        // Some mock IDB implementations may not support explicit commit
      }
    }

    tx.oncomplete = () => {
      for (const id of addedIds) {
        persistedMediaIds.add(id);
      }
      for (const id of removedIds) {
        persistedMediaIds.delete(id);
      }
      if (sourceToPut) {
        persistedSourceIds.add(sourceToPut.id);
      }
      for (const id of staleSourceIds) {
        persistedSourceIds.delete(id);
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

function errorMeta(err: unknown): { errorName?: string; errorMessage?: string } {
  if (err instanceof Error) {
    return { errorName: err.name, errorMessage: err.message };
  }
  if (err && typeof err === "object") {
    const e = err as { name?: unknown; message?: unknown };
    return {
      errorName: typeof e.name === "string" ? e.name : undefined,
      errorMessage: typeof e.message === "string" ? e.message : undefined,
    };
  }
  return {};
}

function collectReferencedMediaIds(snapshot: PersistedSessionSnapshot): Set<string> {
  const referenced = new Set<string>();
  for (const sheet of snapshot.sheets) {
    if (!sheet.rows || typeof sheet.rows !== "object") continue;
    for (const rKey of Object.keys(sheet.rows)) {
      if (rKey === "len") continue;
      const row = sheet.rows[Number(rKey)];
      if (!row || typeof row !== "object" || !row.cells) continue;
      for (const cKey of Object.keys(row.cells)) {
        const cell = row.cells[Number(cKey)];
        if (cell?.image?.assetId) referenced.add(cell.image.assetId);
      }
    }
  }
  for (const list of Object.values(snapshot.assets.overlaysBySheet)) {
    for (const item of list) {
      if (item.kind === "image" && item.assetId) referenced.add(item.assetId);
    }
  }
  return referenced;
}

async function runSave(snapshot: PersistedSessionSnapshot, epoch: number): Promise<SaveResult> {
  if (epoch !== opEpoch) {
    return { ok: false };
  }
  try {
    const db = cachedDb ?? (await openDb());
    if (epoch !== opEpoch) return { ok: false };
    if (!mediaIdsSeeded || !sourceIdsSeeded) {
      await ensureMediaIdsSeeded(db);
    }
    if (epoch !== opEpoch) return { ok: false };
    await putSnapshotOnDb(db, snapshot);
    return { ok: true };
  } catch (err) {
    if (isQuotaError(err)) {
      const db = cachedDb ?? (await openDb());
      if (epoch !== opEpoch) return { ok: false };
      if (!mediaIdsSeeded || !sourceIdsSeeded) {
        await ensureMediaIdsSeeded(db);
      }

      // Escalation 1: Drop cached original .xlsx bytes first (preserving closed-sheet undo history)
      if (
        snapshot.xlsxSource &&
        snapshot.xlsxSource.byteLength <= MAX_PERSISTED_SOURCE_BYTES &&
        !quotaSkippedSourceIds.has(snapshot.xlsxSource.id)
      ) {
        quotaSkippedSourceIds.add(snapshot.xlsxSource.id);
        try {
          await putSnapshotOnDb(db, { ...snapshot, xlsxSource: undefined });
          return {
            ok: true,
            quotaWarning:
              "Browser storage is nearly full. The original .xlsx cache was skipped for recovery; your workbook data is saved.",
          };
        } catch (retrySourceErr) {
          if (!isQuotaError(retrySourceErr)) {
            return {
              ok: false,
              quotaWarning:
                "Browser storage quota exceeded. Auto-save could not store this snapshot locally.",
              ...errorMeta(retrySourceErr),
            };
          }
        }
      }

      // Escalation 2: Trim closed-sheet undo history & orphaned media
      if (snapshot.closedSheets.length > 0) {
        try {
          const referenced = collectReferencedMediaIds(snapshot);
          const prunedMedia: Record<string, MediaAsset> = {};
          for (const [id, asset] of Object.entries(snapshot.assets.media)) {
            if (referenced.has(id)) prunedMedia[id] = asset;
          }
          const trimmedSnapshot: PersistedSessionSnapshot = {
            ...snapshot,
            xlsxSource: undefined,
            assets: {
              media: prunedMedia,
              overlaysBySheet: snapshot.assets.overlaysBySheet,
            },
            closedSheets: [],
          };
          await putSnapshotOnDb(db, trimmedSnapshot);
          return {
            ok: true,
            quotaWarning:
              "Browser storage is nearly full. Closed-sheet undo history was trimmed to preserve your active workbook.",
          };
        } catch (retryErr) {
          console.warn("[sessionStorage] Quota retry failed:", retryErr);
          return {
            ok: false,
            quotaWarning:
              "Browser storage quota exceeded. Auto-save could not store this snapshot locally.",
            ...errorMeta(retryErr),
          };
        }
      }
    }
    if (!isQuotaError(err)) {
      console.warn("[sessionStorage] Failed to save session snapshot:", err);
    }
    return {
      ok: false,
      quotaWarning: isQuotaError(err)
        ? "Browser storage quota exceeded. Auto-save could not store this snapshot locally."
        : undefined,
      ...errorMeta(err),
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

  const startEpoch = opEpoch;
  let current: PersistedSessionSnapshot | null = snapshot;
  const saveTask = (async (): Promise<SaveResult> => {
    let lastResult: SaveResult = { ok: true };
    try {
      while (current !== null) {
        const next = current;
        pendingSnapshot = null;
        if (opEpoch !== startEpoch) {
          lastResult = { ok: false };
          break;
        }
        lastResult = await runSave(next, startEpoch);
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

    const repairClosedSheets = (
      closed: ClosedSheetSnapshot[] | undefined,
    ): ClosedSheetSnapshot[] => {
      if (!Array.isArray(closed)) return [];
      return closed.map((entry) => {
        if (!entry || !entry.sheet) return entry;
        const overlayAssets = entry.overlays?.length
          ? { media: {}, overlaysBySheet: { [entry.sheet.name]: entry.overlays } }
          : undefined;
        const [repairedSheet] = ensureSheetDimensions([entry.sheet], overlayAssets);
        return repairedSheet === entry.sheet ? entry : { ...entry, sheet: repairedSheet };
      });
    };

    if (!Array.isArray(val.mediaIds)) {
      const assets = val.assets ?? { media: {}, overlaysBySheet: {} };
      return {
        ...val,
        sheets: ensureSheetDimensions(val.sheets, assets),
        closedSheets: repairClosedSheets(val.closedSheets),
      };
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

    const hydratedAssets = {
      media: hydratedMedia,
      overlaysBySheet: val.assets?.overlaysBySheet ?? {},
    };

    let hydratedSource: XlsxSourcePackage | undefined;
    if (
      typeof val.sourcePackageId === "string" &&
      db.objectStoreNames.contains(SOURCE_STORE_NAME)
    ) {
      try {
        const rawSrc = await new Promise<unknown>((resolve, reject) => {
          const tx = db.transaction(SOURCE_STORE_NAME, "readonly");
          const req = tx.objectStore(SOURCE_STORE_NAME).get(val.sourcePackageId!);
          req.onsuccess = () => resolve(req.result);
          req.onerror = () => reject(req.error ?? new Error("Failed to read source package."));
        });
        if (
          rawSrc &&
          typeof rawSrc === "object" &&
          typeof (rawSrc as XlsxSourcePackage).id === "string" &&
          (rawSrc as XlsxSourcePackage).bytes instanceof Uint8Array &&
          Array.isArray((rawSrc as XlsxSourcePackage).sheetManifest) &&
          Array.isArray((rawSrc as XlsxSourcePackage).baselineSheets)
        ) {
          hydratedSource = rawSrc as XlsxSourcePackage;
          persistedSourceIds.clear();
          persistedSourceIds.add(hydratedSource.id);
        } else {
          persistedSourceIds.clear();
        }
        sourceIdsSeeded = true;
      } catch (srcErr) {
        console.warn("[sessionStorage] Failed to hydrate source package:", srcErr);
        persistedSourceIds.clear();
        sourceIdsSeeded = false;
      }
    }

    return {
      schemaVersion: val.schemaVersion,
      filename: val.filename,
      sheets: ensureSheetDimensions(val.sheets, hydratedAssets),
      assets: hydratedAssets,
      activeSheetIndex: val.activeSheetIndex,
      closedSheets: repairClosedSheets(val.closedSheets),
      savedAt: val.savedAt,
      hadUnsavedChanges: val.hadUnsavedChanges,
      ...(hydratedSource ? { xlsxSource: hydratedSource } : {}),
      ...(val.sheetStructureMutated ? { sheetStructureMutated: true } : {}),
    };
  } catch (err) {
    console.warn("[sessionStorage] Failed to load session snapshot:", err);
    return null;
  }
}

/**
 * Clears the stored session snapshot, media store, and sourcePackages store. Never throws;
 * if clearing fails (e.g. corrupted DB), closes the handle and deletes the entire database.
 */
export async function clearSessionSnapshot(): Promise<void> {
  opEpoch += 1;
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
    const stores = db.objectStoreNames.contains(SOURCE_STORE_NAME)
      ? [STORE_NAME, MEDIA_STORE_NAME, SOURCE_STORE_NAME]
      : [STORE_NAME, MEDIA_STORE_NAME];
    await new Promise<void>((resolve, reject) => {
      const tx = db.transaction(stores, "readwrite");
      tx.objectStore(STORE_NAME).delete(ACTIVE_SESSION_KEY);
      tx.objectStore(MEDIA_STORE_NAME).clear();
      if (stores.includes(SOURCE_STORE_NAME)) {
        tx.objectStore(SOURCE_STORE_NAME).clear();
      }
      tx.oncomplete = () => resolve();
      tx.onerror = () => reject(tx.error ?? new Error("Failed to clear session snapshot."));
      tx.onabort = () => reject(tx.error ?? new Error("Clear session transaction aborted."));
    });
    persistedMediaIds.clear();
    persistedSourceIds.clear();
    quotaSkippedSourceIds.clear();
    mediaIdsSeeded = true;
    sourceIdsSeeded = true;
  } catch (err) {
    console.warn("[sessionStorage] Clear failed, deleting DB:", err);
    persistedMediaIds.clear();
    persistedSourceIds.clear();
    quotaSkippedSourceIds.clear();
    mediaIdsSeeded = false;
    sourceIdsSeeded = false;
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
