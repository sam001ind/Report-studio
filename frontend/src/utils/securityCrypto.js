/**
 * Client-side AES-256-GCM Authenticated Encryption & Session Vault
 * Uses Web Crypto API (PBKDF2-SHA256 + AES-256-GCM with AAD binding)
 * so cached private data in browser storage cannot be read after sign-out or session expiry.
 */

const VAULT_SESSION_SEED_KEY = '__rs_vault_session_seed_v1';
const PBKDF2_ITERATIONS = 210000;

let activeSessionKey = null;
let activeUserId = null;

export const getSubtleCrypto = () => {
  const g = typeof globalThis !== 'undefined' ? globalThis : null;
  if (!g || !g.crypto || !g.crypto.subtle) {
    throw new Error('Web Crypto API is unavailable in this environment.');
  }
  return g.crypto;
};

const toBase64 = (uint8) => {
  let binary = '';
  const chunk = 0x8000;
  for (let i = 0; i < uint8.length; i += chunk) {
    const slice = uint8.subarray(i, Math.min(i + chunk, uint8.length));
    binary += String.fromCharCode.apply(null, slice);
  }
  return btoa(binary);
};

const fromBase64 = (b64) => {
  const binary = atob(b64);
  const len = binary.length;
  const bytes = new Uint8Array(len);
  for (let i = 0; i < len; i++) {
    bytes[i] = binary.charCodeAt(i);
  }
  return bytes;
};

export const generateRandomToken = (byteLength = 32) => {
  const cryptoObj = getSubtleCrypto();
  const bytes = new Uint8Array(byteLength);
  cryptoObj.getRandomValues(bytes);
  return toBase64(bytes);
};

/**
 * Derives a non-extractable (by default) AES-256-GCM CryptoKey using PBKDF2-SHA256.
 */
export const deriveAesGcmKey = async ({
  secretMaterial,
  salt = 'report-studio-vault-v1',
  extractable = false
}) => {
  const cryptoObj = getSubtleCrypto();
  const enc = new TextEncoder();
  const baseKey = await cryptoObj.subtle.importKey(
    'raw',
    enc.encode(String(secretMaterial || '')),
    { name: 'PBKDF2' },
    false,
    ['deriveKey']
  );

  return cryptoObj.subtle.deriveKey(
    {
      name: 'PBKDF2',
      salt: enc.encode(String(salt)),
      iterations: PBKDF2_ITERATIONS,
      hash: 'SHA-256'
    },
    baseKey,
    { name: 'AES-GCM', length: 256 },
    extractable,
    ['encrypt', 'decrypt']
  );
};

/**
 * Encrypts a JSON-serializable payload with AES-256-GCM and binds Additional Authenticated Data (AAD).
 */
export const encryptJsonAesGcm = async (payload, cryptoKey, aad = 'report-studio') => {
  const cryptoObj = getSubtleCrypto();
  const enc = new TextEncoder();
  const iv = new Uint8Array(12);
  cryptoObj.getRandomValues(iv);

  const plaintextBytes = enc.encode(JSON.stringify(payload));
  const cipherBuffer = await cryptoObj.subtle.encrypt(
    {
      name: 'AES-GCM',
      iv,
      additionalData: enc.encode(String(aad))
    },
    cryptoKey,
    plaintextBytes
  );

  return {
    v: 1,
    alg: 'AES-256-GCM',
    iv: toBase64(iv),
    ct: toBase64(new Uint8Array(cipherBuffer)),
    aad: String(aad)
  };
};

/**
 * Decrypts and authenticates an AES-256-GCM envelope produced by encryptJsonAesGcm.
 */
export const decryptJsonAesGcm = async (envelope, cryptoKey, expectedAad = 'report-studio') => {
  if (!envelope || envelope.v !== 1 || envelope.alg !== 'AES-256-GCM' || !envelope.iv || !envelope.ct) {
    throw new Error('Invalid or tampered encrypted envelope.');
  }
  const cryptoObj = getSubtleCrypto();
  const enc = new TextEncoder();
  const dec = new TextDecoder();

  const iv = fromBase64(envelope.iv);
  const ct = fromBase64(envelope.ct);

  const plainBuffer = await cryptoObj.subtle.decrypt(
    {
      name: 'AES-GCM',
      iv,
      additionalData: enc.encode(String(expectedAad))
    },
    cryptoKey,
    ct
  );

  return JSON.parse(dec.decode(plainBuffer));
};

const getOrCreateSessionSeed = () => {
  if (typeof window === 'undefined' || typeof sessionStorage === 'undefined') {
    return 'test-ephemeral-seed';
  }
  let seed = sessionStorage.getItem(VAULT_SESSION_SEED_KEY);
  if (!seed) {
    seed = generateRandomToken(32);
    sessionStorage.setItem(VAULT_SESSION_SEED_KEY, seed);
  }
  return seed;
};

/**
 * Unlocks the per-session in-memory AES-256-GCM key upon authenticated sign-in.
 * Non-extractable key stays in memory; ephemeral wrapping seed lives only in tab sessionStorage.
 */
export const unlockSessionVault = async (userId) => {
  if (!userId) return null;
  if (activeSessionKey && activeUserId === userId) return activeSessionKey;
  const seed = getOrCreateSessionSeed();
  activeUserId = userId;
  activeSessionKey = await deriveAesGcmKey({
    secretMaterial: `${userId}:${seed}`,
    salt: `rs-vault-${userId}`,
    extractable: false
  });
  return activeSessionKey;
};

export const isSessionVaultUnlocked = () => Boolean(activeSessionKey && activeUserId);

/**
 * Locks the session vault, clears the in-memory key + tab seed, and wipes sensitive storage entries.
 */
export const lockAndPurgeSessionVault = (sensitiveKeys = []) => {
  activeSessionKey = null;
  activeUserId = null;
  if (typeof window === 'undefined') return;
  try {
    sessionStorage.removeItem(VAULT_SESSION_SEED_KEY);
  } catch {
    // ignore
  }
  for (const k of sensitiveKeys) {
    try {
      localStorage.removeItem(k);
    } catch {
      // ignore
    }
  }
};

/**
 * Encrypts and stores data into localStorage strictly as an AES-256-GCM ciphertext envelope.
 * Refuses to write plaintext if the session vault is locked.
 */
export const setEncryptedStorageItem = async (storageKey, value) => {
  if (typeof window === 'undefined' || !activeSessionKey || !activeUserId) return false;
  try {
    const aad = `${activeUserId}:${storageKey}`;
    const envelope = await encryptJsonAesGcm(value, activeSessionKey, aad);
    localStorage.setItem(storageKey, JSON.stringify(envelope));
    return true;
  } catch (err) {
    console.error(`Failed encrypting storage key "${storageKey}":`, err);
    return false;
  }
};

/**
 * Decrypts an AES-256-GCM entry from localStorage using the active session vault key.
 * Automatically discards tampered or unencrypted legacy entries.
 */
export const getEncryptedStorageItem = async (storageKey) => {
  if (typeof window === 'undefined' || !activeSessionKey || !activeUserId) return null;
  try {
    const raw = localStorage.getItem(storageKey);
    if (!raw) return null;
    const parsed = JSON.parse(raw);
    if (!parsed || parsed.alg !== 'AES-256-GCM') {
      // Reject unencrypted plaintext leftovers
      localStorage.removeItem(storageKey);
      return null;
    }
    const aad = `${activeUserId}:${storageKey}`;
    return await decryptJsonAesGcm(parsed, activeSessionKey, aad);
  } catch {
    try {
      localStorage.removeItem(storageKey);
    } catch {
      // ignore
    }
    return null;
  }
};

/**
 * Encrypts an in-memory payload for IndexedDB/large storage using the active session vault key.
 */
export const encryptSessionPayload = async (aadKey, value) => {
  if (!activeSessionKey || !activeUserId) return null;
  const aad = `${activeUserId}:${String(aadKey || 'payload')}`;
  return encryptJsonAesGcm(value, activeSessionKey, aad);
};

/**
 * Decrypts an AES-256-GCM envelope stored outside localStorage (e.g., IndexedDB).
 */
export const decryptSessionPayload = async (aadKey, envelope) => {
  if (!activeSessionKey || !activeUserId || !envelope || envelope.alg !== 'AES-256-GCM') {
    return null;
  }
  const aad = `${activeUserId}:${String(aadKey || 'payload')}`;
  return decryptJsonAesGcm(envelope, activeSessionKey, aad);
};
