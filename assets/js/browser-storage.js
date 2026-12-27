/**
 * Local-only persistence for the last opened guidance workbook.
 *
 * The workbook bytes live in IndexedDB; the small seat-number preference lives
 * in localStorage. Nothing here performs a network request.
 */

const DB_NAME = "noor-corrector-local";
const DB_VERSION = 1;
const STORE_NAME = "workspace";
const CURRENT_KEY = "current";
const SEAT_START_KEY = "noor-corrector.seat-start";
const SEAT_STAGE_STARTS_KEY = "noor-corrector.seat-stage-starts";
const SEAT_MODE_KEY = "noor-corrector.seat-mode";
const SEAT_PREFERENCES_VERSION_KEY = "noor-corrector.seat-preferences-version";
const SEAT_PREFERENCES_VERSION = "2";
const SEAT_STAGE_NAMES = ["أول متوسط", "ثاني متوسط", "ثالث متوسط"];

let databasePromise = null;

function openDatabase() {
  if (databasePromise) return databasePromise;
  if (typeof indexedDB === "undefined") return Promise.resolve(null);

  databasePromise = new Promise((resolve, reject) => {
    let request;
    try {
      request = indexedDB.open(DB_NAME, DB_VERSION);
    } catch (error) {
      reject(error);
      return;
    }
    request.onupgradeneeded = () => {
      const database = request.result;
      if (!database.objectStoreNames.contains(STORE_NAME)) database.createObjectStore(STORE_NAME);
    };
    request.onsuccess = () => resolve(request.result);
    request.onerror = () => reject(request.error || new Error("Could not open browser storage"));
    request.onblocked = () => reject(new Error("Browser storage is blocked"));
  }).catch((error) => {
    databasePromise = null;
    throw error;
  });

  return databasePromise;
}

export async function saveWorkspaceFile({ name, type, lastModified, buffer }) {
  const database = await openDatabase();
  if (!database) throw new Error("IndexedDB is not available");
  const record = {
    name: String(name || "قاعدة الإرشاد"),
    type: String(type || ""),
    lastModified: Number.isFinite(lastModified) ? lastModified : Date.now(),
    buffer,
    savedAt: Date.now(),
  };

  await new Promise((resolve, reject) => {
    const transaction = database.transaction(STORE_NAME, "readwrite");
    transaction.objectStore(STORE_NAME).put(record, CURRENT_KEY);
    transaction.oncomplete = () => resolve();
    transaction.onerror = () => reject(transaction.error || new Error("Could not save browser workspace"));
    transaction.onabort = () => reject(transaction.error || new Error("Saving the browser workspace was aborted"));
  });
  return record;
}

export async function loadSavedWorkspaceFile() {
  const database = await openDatabase();
  if (!database) return null;
  return new Promise((resolve, reject) => {
    const transaction = database.transaction(STORE_NAME, "readonly");
    const request = transaction.objectStore(STORE_NAME).get(CURRENT_KEY);
    request.onsuccess = () => resolve(request.result || null);
    request.onerror = () => reject(request.error || new Error("Could not read browser workspace"));
  });
}

export function readSavedSeatStart() {
  try {
    const raw = window.localStorage.getItem(SEAT_START_KEY);
    if (raw === null) return null;
    const value = Number(raw);
    return Number.isInteger(value) && value >= 1 ? value : null;
  } catch {
    return null;
  }
}

export function writeSavedSeatStart(value) {
  try {
    window.localStorage.setItem(SEAT_START_KEY, String(value));
  } catch {
    // A browser may block localStorage (private mode); the in-memory value still works.
  }
}

export function readSavedStageSeatStarts() {
  try {
    const raw = window.localStorage.getItem(SEAT_STAGE_STARTS_KEY);
    if (!raw) return null;
    const stored = JSON.parse(raw);
    if (!stored || typeof stored !== "object" || Array.isArray(stored)) return null;
    const values = {};
    for (const stageName of SEAT_STAGE_NAMES) {
      const value = Number(stored[stageName]);
      if (!Number.isInteger(value) || value < 1 || value > 999999) return null;
      values[stageName] = value;
    }
    return values;
  } catch {
    return null;
  }
}

export function writeSavedStageSeatStarts(values) {
  try {
    window.localStorage.setItem(SEAT_STAGE_STARTS_KEY, JSON.stringify(values));
  } catch {
    // A browser may block localStorage (private mode); the in-memory values still work.
  }
}

export function readSavedSeatMode() {
  try {
    const value = window.localStorage.getItem(SEAT_MODE_KEY);
    return value === "continuous" || value === "perStage" ? value : null;
  } catch {
    return null;
  }
}

export function writeSavedSeatMode(value) {
  try {
    window.localStorage.setItem(SEAT_MODE_KEY, value);
  } catch {
    // A browser may block localStorage (private mode); the in-memory value still works.
  }
}

export function hasCurrentSeatPreferences() {
  try {
    return window.localStorage.getItem(SEAT_PREFERENCES_VERSION_KEY) === SEAT_PREFERENCES_VERSION;
  } catch {
    return false;
  }
}

export function markSeatPreferencesCurrent() {
  try {
    window.localStorage.setItem(SEAT_PREFERENCES_VERSION_KEY, SEAT_PREFERENCES_VERSION);
  } catch {
    // Ignore storage access restrictions.
  }
}

export function removeSavedSeatPreferences() {
  try {
    window.localStorage.removeItem(SEAT_START_KEY);
    window.localStorage.removeItem(SEAT_STAGE_STARTS_KEY);
    window.localStorage.removeItem(SEAT_MODE_KEY);
  } catch {
    // Ignore storage access restrictions.
  }
}

export async function clearSavedWorkspace() {
  removeSavedSeatPreferences();
  const database = await openDatabase();
  if (!database) return;
  await new Promise((resolve, reject) => {
    const transaction = database.transaction(STORE_NAME, "readwrite");
    transaction.objectStore(STORE_NAME).delete(CURRENT_KEY);
    transaction.oncomplete = () => resolve();
    transaction.onerror = () => reject(transaction.error || new Error("Could not clear browser workspace"));
    transaction.onabort = () => reject(transaction.error || new Error("Clearing the browser workspace was aborted"));
  });
}
