/**
 * Armazenamento Offline em IndexedDB — Sistema Bancada STI.
 *
 * Stores:
 * - api_snapshots:   Snapshots de leitura do PostgreSQL (chamados, ramais, unidades,
 *                    OXE, impressoras, AD/SCCM em modo somente leitura, cron).
 * - vault_encrypted: Entradas do cofre de senhas ESTRITAMENTE criptografadas
 *                    (ciphertext + iv + salt). Nunca armazena texto puro ou chaves.
 * - sync_meta:       Metadados de sincronização (último refresh online).
 */

const DB_NAME = "bancada_sti_offline_v1";
const DB_VERSION = 1;
const STORE_SNAPSHOTS = "api_snapshots";
const STORE_VAULT_ENCRYPTED = "vault_encrypted";
const STORE_SYNC_META = "sync_meta";

function openDb() {
  return new Promise((resolve, reject) => {
    if (!("indexedDB" in window)) {
      reject(new Error("IndexedDB não suportado neste navegador."));
      return;
    }
    const req = indexedDB.open(DB_NAME, DB_VERSION);
    req.onupgradeneeded = () => {
      const db = req.result;
      if (!db.objectStoreNames.contains(STORE_SNAPSHOTS)) {
        db.createObjectStore(STORE_SNAPSHOTS, { keyPath: "key" });
      }
      if (!db.objectStoreNames.contains(STORE_VAULT_ENCRYPTED)) {
        db.createObjectStore(STORE_VAULT_ENCRYPTED, { keyPath: "id" });
      }
      if (!db.objectStoreNames.contains(STORE_SYNC_META)) {
        db.createObjectStore(STORE_SYNC_META, { keyPath: "key" });
      }
    };
    req.onsuccess = () => resolve(req.result);
    req.onerror = () => reject(req.error);
  });
}

async function runTx(storeName, mode, operation) {
  const db = await openDb();
  try {
    return await new Promise((resolve, reject) => {
      const tx = db.transaction(storeName, mode);
      const store = tx.objectStore(storeName);
      const req = operation(store);
      let result;
      if (req) {
        req.onsuccess = () => {
          result = req.result;
        };
        req.onerror = () => reject(req.error);
      }
      tx.oncomplete = () => resolve(result);
      tx.onerror = () => reject(tx.error);
    });
  } finally {
    db.close();
  }
}

export async function saveSnapshot(key, data) {
  try {
    const savedAt = Date.now();
    await runTx(STORE_SNAPSHOTS, "readwrite", (store) =>
      store.put({ key, data, savedAt })
    );
    await setSyncMeta("lastSnapshotAt", savedAt);
    return savedAt;
  } catch {
    return null;
  }
}

export async function readSnapshot(key) {
  try {
    const record = await runTx(STORE_SNAPSHOTS, "readonly", (store) =>
      store.get(key)
    );
    return record || null;
  } catch {
    return null;
  }
}

export async function listSnapshotKeys() {
  try {
    const keys = await runTx(STORE_SNAPSHOTS, "readonly", (store) =>
      store.getAllKeys()
    );
    return Array.isArray(keys) ? keys : [];
  } catch {
    return [];
  }
}

export async function getOfflineSnapshotCount() {
  try {
    const count = await runTx(STORE_SNAPSHOTS, "readonly", (store) =>
      store.count()
    );
    return Number(count || 0);
  } catch {
    return 0;
  }
}

export async function setSyncMeta(key, value) {
  try {
    await runTx(STORE_SYNC_META, "readwrite", (store) =>
      store.put({ key, value, updatedAt: Date.now() })
    );
  } catch {
    // Falha silenciosa em modo privado restrito
  }
}

export async function getSyncMeta(key) {
  try {
    const record = await runTx(STORE_SYNC_META, "readonly", (store) =>
      store.get(key)
    );
    return record ? record.value : null;
  } catch {
    return null;
  }
}

/**
 * Armazena entrada do cofre de senhas SOMENTE se já estiver criptografada.
 * Rejeita explicitamente qualquer campo de texto puro (`password`/`senha`/`plaintext`).
 */
export async function saveEncryptedVaultItem(item) {
  if (!item || !item.id || !item.ciphertext || !item.iv) {
    throw new Error("Item do cofre inválido: exigidos id, ciphertext e iv.");
  }
  if ("password" in item || "senha" in item || "plaintext" in item) {
    throw new Error("Bloqueado: nunca armazene senhas em texto puro no IndexedDB.");
  }
  const safeRecord = {
    id: String(item.id),
    label: String(item.label || item.id),
    ciphertext: String(item.ciphertext),
    iv: String(item.iv),
    salt: item.salt ? String(item.salt) : "",
    updatedAt: item.updatedAt || Date.now(),
  };
  await runTx(STORE_VAULT_ENCRYPTED, "readwrite", (store) =>
    store.put(safeRecord)
  );
  return safeRecord;
}

export async function listEncryptedVaultItems() {
  try {
    const items = await runTx(STORE_VAULT_ENCRYPTED, "readonly", (store) =>
      store.getAll()
    );
    return Array.isArray(items) ? items : [];
  } catch {
    return [];
  }
}

/**
 * Remove todos os snapshots, metadados e itens criptografados do IndexedDB
 * e solicita ao Service Worker a limpeza do cache HTTP de API (Logout).
 */
export async function clearAllOfflineData() {
  for (const storeName of [STORE_SNAPSHOTS, STORE_VAULT_ENCRYPTED, STORE_SYNC_META]) {
    try {
      await runTx(storeName, "readwrite", (store) => store.clear());
    } catch {
      // Ignora erro caso IndexedDB esteja indisponível
    }
  }

  try {
    if (navigator.serviceWorker && navigator.serviceWorker.controller) {
      navigator.serviceWorker.controller.postMessage({ type: "CLEAR_API_CACHE" });
    }
  } catch {
    // Ignora caso SW ainda não controle a página
  }
}
