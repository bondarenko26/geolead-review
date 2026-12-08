import { applyAction, initialProgress, ReviewError } from "./model.mjs";

const DB_NAME = "geolead-review";
const STORES = ["sessions", "progress", "files", "settings"];

export function openDatabase() {
  return new Promise((resolve, reject) => {
    const request = indexedDB.open(DB_NAME, 1);
    request.onupgradeneeded = () => {
      for (const store of STORES) request.result.createObjectStore(store);
    };
    request.onsuccess = () => {
      const db = request.result;
      db.onversionchange = () => db.close();
      resolve(db);
    };
    request.onerror = () => reject(request.error);
    request.onblocked = () => reject(new ReviewError("Закройте другие вкладки приложения и откройте его снова."));
  });
}

function readKeys(db, stores, key) {
  return new Promise((resolve, reject) => {
    const tx = db.transaction(stores, "readonly");
    const requests = stores.map(store => tx.objectStore(store).get(key));
    tx.oncomplete = () => resolve(requests.map(request => request.result));
    tx.onabort = () => reject(tx.error);
  });
}

export async function activeId(db) {
  const [id] = await readKeys(db, ["settings"], "active");
  return id;
}

export async function readReview(db, id) {
  const [session, progress] = await readKeys(db, ["sessions", "progress"], id);
  if (!session || !progress) throw new ReviewError("Эта выгрузка недоступна на устройстве.");
  return { session, progress };
}

export function listFiles(db) {
  return new Promise((resolve, reject) => {
    const tx = db.transaction("files", "readonly");
    const request = tx.objectStore("files").getAll();
    tx.oncomplete = () => resolve(request.result.sort((a, b) => b.addedAt.localeCompare(a.addedAt)));
    tx.onabort = () => reject(tx.error);
  });
}

function fileInfo(session, progress, addedAt) {
  let checked = 0;
  for (const mark of Object.values(progress.marks)) {
    if (mark.status) checked += 1;
  }
  return { id: session.id, filename: session.filename, count: session.candidates.length, checked, addedAt };
}

export function createReview(db, input, progress = initialProgress(input.candidates.length)) {
  const id = globalThis.crypto.randomUUID?.()
    ?? Array.from(globalThis.crypto.getRandomValues(new Uint8Array(16)), byte => byte.toString(16).padStart(2, "0")).join("");
  const session = { ...input, id };
  const addedAt = new Date().toISOString();
  return new Promise((resolve, reject) => {
    const tx = db.transaction(STORES, "readwrite");
    tx.objectStore("sessions").add(session, id);
    tx.objectStore("progress").add(progress, id);
    tx.objectStore("files").add(fileInfo(session, progress, addedAt), id);
    tx.objectStore("settings").put(id, "active");
    tx.oncomplete = () => resolve({ session, progress });
    tx.onabort = () => reject(tx.error);
  });
}

export async function activateReview(db, id) {
  const review = await readReview(db, id);
  await new Promise((resolve, reject) => {
    const tx = db.transaction("settings", "readwrite");
    tx.objectStore("settings").put(id, "active");
    tx.oncomplete = resolve;
    tx.onabort = () => reject(tx.error);
  });
  return review;
}

export function updateReview(db, session, action) {
  return new Promise((resolve, reject) => {
    let next;
    let failure;
    const tx = db.transaction(["progress", "files"], "readwrite");
    const key = session.id;
    const progress = tx.objectStore("progress");
    const files = tx.objectStore("files");
    const progressRequest = progress.get(key);
    const fileRequest = files.get(key);
    fileRequest.onsuccess = () => {
      try {
        const current = progressRequest.result;
        const file = fileRequest.result;
        if (!current || !file) throw new ReviewError("Выгрузка недоступна. Откройте её из списка файлов.");
        next = applyAction(current, session.candidates.length, action);
        progress.put(next, key);
        files.put(fileInfo(session, next, file.addedAt), key);
      } catch (error) {
        failure = error;
        tx.abort();
      }
    };
    tx.oncomplete = () => resolve(next);
    tx.onabort = () => reject(failure ?? tx.error);
  });
}
