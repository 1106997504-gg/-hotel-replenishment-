const DB_NAME = "hotel-replenishment";
const DB_VERSION = 1;

let databasePromise;

function requestToPromise(request) {
  return new Promise((resolve, reject) => {
    request.addEventListener("success", () => resolve(request.result), { once: true });
    request.addEventListener("error", () => reject(request.error), { once: true });
  });
}

function transactionDone(transaction) {
  return new Promise((resolve, reject) => {
    transaction.addEventListener("complete", resolve, { once: true });
    transaction.addEventListener("abort", () => reject(transaction.error), { once: true });
    transaction.addEventListener("error", () => reject(transaction.error), { once: true });
  });
}

export async function getDatabase() {
  if (databasePromise) return databasePromise;

  databasePromise = new Promise((resolve, reject) => {
    const request = indexedDB.open(DB_NAME, DB_VERSION);

    request.addEventListener("upgradeneeded", () => {
      const db = request.result;
      if (!db.objectStoreNames.contains("batches")) {
        db.createObjectStore("batches", { keyPath: "id" });
      }
      if (!db.objectStoreNames.contains("meta")) {
        db.createObjectStore("meta", { keyPath: "key" });
      }
      if (!db.objectStoreNames.contains("outbox")) {
        const outbox = db.createObjectStore("outbox", {
          keyPath: "id",
          autoIncrement: true,
        });
        outbox.createIndex("batchId", "batchId");
      }
    });

    request.addEventListener("success", () => resolve(request.result), { once: true });
    request.addEventListener("error", () => reject(request.error), { once: true });
  });

  return databasePromise;
}

export async function getMeta(key) {
  const db = await getDatabase();
  const tx = db.transaction("meta", "readonly");
  const result = await requestToPromise(tx.objectStore("meta").get(key));
  await transactionDone(tx);
  return result?.value;
}

export async function setMeta(key, value) {
  const db = await getDatabase();
  const tx = db.transaction("meta", "readwrite");
  tx.objectStore("meta").put({ key, value });
  await transactionDone(tx);
}

export async function getBatch(id) {
  if (!id) return undefined;
  const db = await getDatabase();
  const tx = db.transaction("batches", "readonly");
  const result = await requestToPromise(tx.objectStore("batches").get(id));
  await transactionDone(tx);
  return result;
}

export async function saveBatch(batch) {
  const db = await getDatabase();
  const tx = db.transaction("batches", "readwrite");
  tx.objectStore("batches").put(batch);
  await transactionDone(tx);
}

export async function listBatches() {
  const db = await getDatabase();
  const tx = db.transaction("batches", "readonly");
  const result = await requestToPromise(tx.objectStore("batches").getAll());
  await transactionDone(tx);
  return result.sort((a, b) => {
    const dateOrder = String(b.batchDate).localeCompare(String(a.batchDate));
    return dateOrder || String(b.importedAt).localeCompare(String(a.importedAt));
  });
}

export async function enqueueOperation(operation) {
  const db = await getDatabase();
  const tx = db.transaction("outbox", "readwrite");
  const request = tx.objectStore("outbox").add({
    ...operation,
    createdAt: new Date().toISOString(),
  });
  const id = await requestToPromise(request);
  await transactionDone(tx);
  return id;
}

export async function listQueuedOperations() {
  const db = await getDatabase();
  const tx = db.transaction("outbox", "readonly");
  const result = await requestToPromise(tx.objectStore("outbox").getAll());
  await transactionDone(tx);
  return result.sort((a, b) => a.id - b.id);
}

export async function removeQueuedOperation(id) {
  const db = await getDatabase();
  const tx = db.transaction("outbox", "readwrite");
  tx.objectStore("outbox").delete(id);
  await transactionDone(tx);
}

export async function clearQueueForBatch(batchId) {
  const db = await getDatabase();
  const tx = db.transaction("outbox", "readwrite");
  const index = tx.objectStore("outbox").index("batchId");
  const request = index.openCursor(batchId);

  await new Promise((resolve, reject) => {
    request.addEventListener("success", () => {
      const cursor = request.result;
      if (!cursor) {
        resolve();
        return;
      }
      cursor.delete();
      cursor.continue();
    });
    request.addEventListener("error", () => reject(request.error), { once: true });
  });

  await transactionDone(tx);
}

export async function getQueueCount() {
  const db = await getDatabase();
  const tx = db.transaction("outbox", "readonly");
  const count = await requestToPromise(tx.objectStore("outbox").count());
  await transactionDone(tx);
  return count;
}
