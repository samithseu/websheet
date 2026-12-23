import type { ClosedSheetSnapshot, PersistedSessionSnapshot } from "../types/spreadsheet";

export const DB_NAME = "websheet-recovery-db";
export const DB_VERSION = 1;
export const STORE_NAME = "sessions";
export const ACTIVE_SESSION_KEY = "active";
export const MAX_CLOSED_SHEETS = 15;

let cachedDb: IDBDatabase | null = null;
let openPromise: Promise<IDBDatabase> | null = null;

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
    };

    req.onsuccess = () => {
      const db = req.result;
      db.onversionchange = () => {
        db.close();
        cachedDb = null;
        openPromise = null;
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

/**
 * Pre-opens the singleton IDBDatabase handle so `visibilitychange` / `pagehide`
 * flushes can start a transaction synchronously in the same event tick.
 */
export async function initSessionDb(): Promise<void> {
  try {
    await openDb();
  } catch {
    // Non-fatal: private browsing or restricted storage environments
  }
}

function putSnapshotOnDb(db: IDBDatabase, snapshot: PersistedSessionSnapshot): Promise<void> {
  return new Promise<void>((resolve, reject) => {
    const tx = db.transaction(STORE_NAME, "readwrite");
    const store = tx.objectStore(STORE_NAME);
    store.put(snapshot, ACTIVE_SESSION_KEY);
    tx.oncomplete = () => resolve();
    tx.onerror = () => reject(tx.error ?? new Error("Failed to save session snapshot."));
    tx.onabort = () => reject(tx.error ?? new Error("Session snapshot transaction aborted."));
  });
}

function isQuotaError(err: unknown): boolean {
  if (!err || typeof err !== "object") return false;
  const name = (err as { name?: string }).name;
  return name === "QuotaExceededError" || name === "NS_ERROR_DOM_QUOTA_REACHED";
}

/**
 * Persists the active workbook snapshot locally in IndexedDB.
 * Uses the pre-opened singleton handle so `pagehide` initiates `put()` synchronously.
 * On quota exhaustion, retries after dropping the closed-sheet undo stack.
 */
export async function saveSessionSnapshot(
  snapshot: PersistedSessionSnapshot,
): Promise<{ ok: boolean; quotaWarning?: string }> {
  try {
    const db = cachedDb ?? (await openDb());
    await putSnapshotOnDb(db, snapshot);
    return { ok: true };
  } catch (err) {
    if (isQuotaError(err) && snapshot.closedSheets.length > 0) {
      try {
        const db = cachedDb ?? (await openDb());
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

export async function loadSessionSnapshot(): Promise<PersistedSessionSnapshot | null> {
  try {
    const db = cachedDb ?? (await openDb());
    return await new Promise<PersistedSessionSnapshot | null>((resolve, reject) => {
      const tx = db.transaction(STORE_NAME, "readonly");
      const req = tx.objectStore(STORE_NAME).get(ACTIVE_SESSION_KEY);
      req.onsuccess = () => {
        const val = req.result as PersistedSessionSnapshot | undefined;
        if (!val || val.schemaVersion !== 1 || !Array.isArray(val.sheets)) {
          resolve(null);
          return;
        }
        resolve(val);
      };
      req.onerror = () => reject(req.error ?? new Error("Failed to read session snapshot."));
    });
  } catch {
    return null;
  }
}

/**
 * Clears the stored session snapshot. Never throws; if clearing fails
 * (e.g. corrupted DB), closes the handle and deletes the entire database.
 */
export async function clearSessionSnapshot(): Promise<void> {
  try {
    const db = cachedDb ?? (await openDb());
    await new Promise<void>((resolve, reject) => {
      const tx = db.transaction(STORE_NAME, "readwrite");
      tx.objectStore(STORE_NAME).delete(ACTIVE_SESSION_KEY);
      tx.oncomplete = () => resolve();
      tx.onerror = () => reject(tx.error ?? new Error("Failed to clear session snapshot."));
    });
  } catch {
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
