import type { EditorId } from "./editors.generated";

const STORE = "files";
const LIMIT = 12;
export const MAX_RECENT_BYTES = 10 * 1024 * 1024;

export interface RecentFile {
  id: string;
  name: string;
  editor: EditorId;
  openedAt: number;
  pinned?: boolean;
  bytes: Blob;
}

export type RecentEntry = Omit<RecentFile, "bytes">;

let database: Promise<IDBDatabase> | undefined;

function openDatabase() {
  database ??= new Promise<IDBDatabase>((resolve, reject) => {
    const request = indexedDB.open("ms-offlix-workspace", 1);
    request.onupgradeneeded = () => {
      const store = request.result.createObjectStore(STORE, { keyPath: "id" });
      store.createIndex("openedAt", "openedAt");
    };
    request.onsuccess = () => {
      const db = request.result;
      db.onversionchange = () => {
        db.close();
        database = undefined;
      };
      resolve(db);
    };
    request.onerror = () => reject(request.error);
  }).catch((error) => {
    database = undefined;
    throw error;
  });
  return database;
}

async function access<T>(
  mode: IDBTransactionMode,
  run: (store: IDBObjectStore, done: (value: T) => void) => void,
): Promise<T> {
  const db = await openDatabase();
  return new Promise((resolve, reject) => {
    const transaction = db.transaction(STORE, mode);
    let result: T;
    transaction.oncomplete = () => resolve(result);
    transaction.onabort = () => reject(transaction.error ?? new Error("File history could not be updated."));
    run(transaction.objectStore(STORE), (value) => { result = value; });
  });
}

export function listRecent() {
  return access<RecentEntry[]>("readonly", (store, done) => {
    const entries: RecentEntry[] = [];
    const request = store.index("openedAt").openCursor(null, "prev");
    request.onsuccess = () => {
      const cursor = request.result;
      if (!cursor) {
        done(entries);
        return;
      }
      const { id, name, editor, openedAt, pinned } = cursor.value as RecentFile;
      entries.push({ id, name, editor, openedAt, pinned });
      cursor.continue();
    };
  });
}

export function readRecent(id: string) {
  return access<RecentFile | undefined>("readonly", (store, done) => {
    const request = store.get(id);
    request.onsuccess = () => done(request.result);
  });
}

export function rememberRecent(file: RecentFile) {
  return access<void>("readwrite", (store) => {
    if (file.bytes.size > MAX_RECENT_BYTES) {
      store.delete(file.id);
      return;
    }
    // Preserve the user's pin when the same local copy is opened or saved.
    const existing = store.get(file.id);
    existing.onsuccess = () => {
      const previous = existing.result as RecentFile | undefined;
      store.put({ ...file, pinned: previous?.pinned ?? false });
      const request = store.index("openedAt").openCursor(null, "prev");
      const unpinned: IDBValidKey[] = [];
      let pinned = 0;
      request.onsuccess = () => {
        const cursor = request.result;
        if (!cursor) {
          // Favorites share the capacity with recent files and are kept first.
          for (const key of unpinned.slice(Math.max(0, LIMIT - pinned))) store.delete(key);
          return;
        }
        const item = cursor.value as RecentFile;
        if (item.pinned) pinned += 1;
        else unpinned.push(cursor.primaryKey);
        cursor.continue();
      };
    };
  });
}

export function setRecentPinned(id: string, pinned: boolean) {
  return access<void>("readwrite", (store) => {
    const request = store.get(id);
    request.onsuccess = () => {
      const item = request.result as RecentFile | undefined;
      if (item) store.put({ ...item, pinned });
    };
  });
}

export function removeRecent(id: string) {
  return access<void>("readwrite", (store) => { store.delete(id); });
}
