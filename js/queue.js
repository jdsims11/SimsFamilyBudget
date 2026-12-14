// Outbox: every phone action is saved here FIRST, then uploaded.
// If the upload fails (offline, signed out, Graph error) it stays here and is
// retried when the app comes back online / is reopened.
//
// Item shape:
// { id, mode: "live"|"mock", kind: "entry"|"review"|"csv", path, body, contentType,
//   label, createdAt, attempts, lastError }
// `path` is relative to the PhoneSync folder, e.g. "inbox/entries/<uuid>.json".
// `body` is a string (JSON) or an ArrayBuffer (CSV bytes, unchanged).

const DB_NAME = "family-budget";
const STORE = "outbox";
let dbPromise = null;
let memoryFallback = null; // used only if IndexedDB is unavailable

function openDb() {
  if (dbPromise) return dbPromise;
  dbPromise = new Promise((resolve, reject) => {
    if (!("indexedDB" in self)) return reject(new Error("IndexedDB unavailable"));
    const req = indexedDB.open(DB_NAME, 1);
    req.onupgradeneeded = () => {
      const db = req.result;
      if (!db.objectStoreNames.contains(STORE)) {
        const os = db.createObjectStore(STORE, { keyPath: "id" });
        os.createIndex("mode", "mode");
      }
    };
    req.onsuccess = () => resolve(req.result);
    req.onerror = () => reject(req.error);
  }).catch((e) => {
    console.warn("Outbox falling back to memory:", e);
    memoryFallback = memoryFallback || new Map();
    return null;
  });
  return dbPromise;
}

function tx(db, mode, fn) {
  return new Promise((resolve, reject) => {
    const t = db.transaction(STORE, mode);
    const result = fn(t.objectStore(STORE));
    t.oncomplete = () => resolve(result && "result" in result ? result.result : undefined);
    t.onerror = () => reject(t.error);
    t.onabort = () => reject(t.error);
  });
}

export async function outboxPut(item) {
  const db = await openDb();
  if (!db) return void memoryFallback.set(item.id, item);
  await tx(db, "readwrite", (s) => s.put(item));
}

export async function outboxDelete(id) {
  const db = await openDb();
  if (!db) return void memoryFallback.delete(id);
  await tx(db, "readwrite", (s) => s.delete(id));
}

export async function outboxList(mode) {
  const db = await openDb();
  let all;
  if (!db) all = [...memoryFallback.values()];
  else all = (await tx(db, "readonly", (s) => s.getAll())) || [];
  return all
    .filter((i) => !mode || i.mode === mode)
    .sort((a, b) => String(a.createdAt).localeCompare(String(b.createdAt)));
}

export async function outboxCount(mode) {
  return (await outboxList(mode)).length;
}

export const outboxIsPersistent = async () => !!(await openDb());
