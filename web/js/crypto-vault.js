/**
 * Criptografia client-side para o Cofre Offline — Sistema Bancada STI PWA.
 * Usa exclusivamente a Web Crypto API nativa (Zero CDN):
 * - Derivação de chave: PBKDF2-HMAC-SHA256 (250.000 iterações) com salt aleatório de 16 bytes
 * - Cifra autenticada:  AES-GCM 256-bit com IV aleatório de 12 bytes
 *
 * A passphrase e a CryptoKey permanecem ESTRITAMENTE em memória volátil
 * (nunca salvas em IndexedDB, localStorage ou sessionStorage).
 */

const PBKDF2_ITERATIONS = 250000;
const encoder = new TextEncoder();
const decoder = new TextDecoder();

function ensureWebCrypto() {
  if (!window.crypto || !window.crypto.subtle) {
    throw new Error("Web Crypto API indisponível neste contexto (use HTTPS ou localhost).");
  }
}

function bytesToBase64(bytes) {
  let binary = "";
  const arr = bytes instanceof Uint8Array ? bytes : new Uint8Array(bytes);
  for (let i = 0; i < arr.length; i += 1) {
    binary += String.fromCharCode(arr[i]);
  }
  return btoa(binary);
}

function base64ToBytes(b64) {
  const binary = atob(String(b64 || ""));
  const out = new Uint8Array(binary.length);
  for (let i = 0; i < binary.length; i += 1) {
    out[i] = binary.charCodeAt(i);
  }
  return out;
}

async function deriveAesKey(passphrase, saltBytes) {
  const keyMaterial = await window.crypto.subtle.importKey(
    "raw",
    encoder.encode(String(passphrase)),
    "PBKDF2",
    false,
    ["deriveKey"]
  );
  return window.crypto.subtle.deriveKey(
    {
      name: "PBKDF2",
      salt: saltBytes,
      iterations: PBKDF2_ITERATIONS,
      hash: "SHA-256",
    },
    keyMaterial,
    { name: "AES-GCM", length: 256 },
    false,
    ["encrypt", "decrypt"]
  );
}

/**
 * Criptografa uma senha em texto puro e retorna apenas os campos seguros para IndexedDB.
 */
export async function encryptSecret({ id, label, plaintext, passphrase }) {
  ensureWebCrypto();
  if (!label || !String(label).trim()) {
    throw new Error("Informe o rótulo da credencial.");
  }
  if (!plaintext) {
    throw new Error("Informe a senha a ser criptografada.");
  }
  if (!passphrase || String(passphrase).length < 8) {
    throw new Error("A senha mestra do cofre deve ter ao menos 8 caracteres.");
  }

  const salt = window.crypto.getRandomValues(new Uint8Array(16));
  const iv = window.crypto.getRandomValues(new Uint8Array(12));
  const key = await deriveAesKey(passphrase, salt);
  const cipherBuffer = await window.crypto.subtle.encrypt(
    { name: "AES-GCM", iv },
    key,
    encoder.encode(String(plaintext))
  );

  return {
    id: id ? String(id) : `vault_${Date.now()}_${Math.random().toString(36).slice(2, 8)}`,
    label: String(label).trim(),
    ciphertext: bytesToBase64(cipherBuffer),
    iv: bytesToBase64(iv),
    salt: bytesToBase64(salt),
    updatedAt: Date.now(),
  };
}

/**
 * Descriptografa sob demanda um registro salvo em `vault_encrypted`.
 * Lança erro genérico se a senha mestra estiver incorreta ou o dado adulterado.
 */
export async function decryptSecret(record, passphrase) {
  ensureWebCrypto();
  if (!record || !record.ciphertext || !record.iv || !record.salt) {
    throw new Error("Registro criptografado incompleto.");
  }
  if (!passphrase) {
    throw new Error("Informe a senha mestra para descriptografar.");
  }

  const salt = base64ToBytes(record.salt);
  const iv = base64ToBytes(record.iv);
  const ciphertext = base64ToBytes(record.ciphertext);
  const key = await deriveAesKey(passphrase, salt);

  try {
    const plainBuffer = await window.crypto.subtle.decrypt(
      { name: "AES-GCM", iv },
      key,
      ciphertext
    );
    return decoder.decode(plainBuffer);
  } catch {
    throw new Error("Senha mestra incorreta ou registro corrompido.");
  }
}
