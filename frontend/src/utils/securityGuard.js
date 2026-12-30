/**
 * Intrusion & Hacking Prevention Suite
 * - Login brute-force throttling & progressive lockout
 * - Prototype pollution defense on untrusted JSON / spreadsheets
 * - CSV / Excel formula injection (CWE-1236) neutralization
 * - Open-redirect & dangerous URI scheme blocking (javascript:, data:, vbscript:)
 * - Frame-busting clickjacking defense
 * - Structured security audit event logging
 */
import { logActivity, logAuthFailure } from './activityLog.js';

const THROTTLE_STORAGE_KEY = '__rs_auth_throttle_v1';
const AUDIT_BUFFER_KEY = '__rs_security_audit_buffer_v1';
const UNSAFE_KEYS = new Set(['__proto__', 'constructor', 'prototype']);

const memThrottle = new Map();
const memAuditBuffer = [];

const readThrottleMap = () => {
  if (typeof window === 'undefined' || typeof sessionStorage === 'undefined') {
    return Object.fromEntries(memThrottle.entries());
  }
  try {
    const raw = sessionStorage.getItem(THROTTLE_STORAGE_KEY);
    return raw ? JSON.parse(raw) : {};
  } catch {
    return {};
  }
};

const writeThrottleMap = (mapObj) => {
  if (typeof window === 'undefined' || typeof sessionStorage === 'undefined') {
    memThrottle.clear();
    Object.entries(mapObj || {}).forEach(([k, v]) => memThrottle.set(k, v));
    return;
  }
  try {
    sessionStorage.setItem(THROTTLE_STORAGE_KEY, JSON.stringify(mapObj));
  } catch {
    // ignore storage limits
  }
};

/**
 * Checks whether an account identifier is currently under brute-force cooldown/lockout.
 */
export const checkLoginThrottle = (identifier, now = Date.now()) => {
  const key = String(identifier || 'global').trim().toLowerCase() || 'global';
  const map = readThrottleMap();
  const entry = map[key];
  if (!entry) return { allowed: true, remainingSeconds: 0, attempts: 0 };

  if (entry.lockUntil && entry.lockUntil > now) {
    const remainingSeconds = Math.ceil((entry.lockUntil - now) / 1000);
    return { allowed: false, remainingSeconds, attempts: entry.attempts || 0 };
  }
  return { allowed: true, remainingSeconds: 0, attempts: entry.attempts || 0 };
};

/**
 * Records a failed sign-in attempt and enforces progressive backoff:
 * - 3+ failures -> 15s cooldown
 * - 5+ failures -> 120s lockout
 */
export const recordFailedLogin = (identifier, now = Date.now()) => {
  const key = String(identifier || 'global').trim().toLowerCase() || 'global';
  const map = readThrottleMap();
  const prev = map[key] || { attempts: 0, lockUntil: 0, lastAttempt: 0 };
  const attempts = (prev.attempts || 0) + 1;

  let lockoutMs = 0;
  if (attempts >= 5) {
    lockoutMs = 120 * 1000;
  } else if (attempts >= 3) {
    lockoutMs = 15 * 1000;
  }

  const next = {
    attempts,
    lastAttempt: now,
    lockUntil: lockoutMs > 0 ? now + lockoutMs : 0
  };
  map[key] = next;
  writeThrottleMap(map);

  return {
    attempts,
    locked: lockoutMs > 0,
    remainingSeconds: Math.ceil(lockoutMs / 1000)
  };
};

export const clearLoginFailures = (identifier) => {
  const key = String(identifier || 'global').trim().toLowerCase() || 'global';
  const map = readThrottleMap();
  if (map[key]) {
    delete map[key];
    writeThrottleMap(map);
  }
};

/**
 * Recursively strips `__proto__`, `constructor`, and `prototype` keys to defeat prototype pollution.
 */
export const stripUnsafeObjectKeys = (value, depth = 0) => {
  if (depth > 25 || value === null || typeof value !== 'object') return value;
  if (Array.isArray(value)) {
    return value.map((item) => stripUnsafeObjectKeys(item, depth + 1));
  }
  if (value instanceof Date || value instanceof RegExp) return value;

  const clean = {};
  for (const key of Object.keys(value)) {
    if (UNSAFE_KEYS.has(key)) continue;
    clean[key] = stripUnsafeObjectKeys(value[key], depth + 1);
  }
  return clean;
};

export const safeJsonParse = (raw, fallback = null) => {
  try {
    if (typeof raw !== 'string' || !raw.trim()) return fallback;
    return stripUnsafeObjectKeys(JSON.parse(raw));
  } catch {
    return fallback;
  }
};

/**
 * Sanitizes parsed spreadsheet row arrays in place / shallow copy against prototype pollution.
 */
export const sanitizeSpreadsheetRows = (rows = []) => {
  if (!Array.isArray(rows)) return [];
  const sanitized = new Array(rows.length);
  for (let i = 0; i < rows.length; i++) {
    const row = rows[i];
    if (!row || typeof row !== 'object') {
      sanitized[i] = row;
      continue;
    }
    const cleanRow = {};
    const keys = Object.keys(row);
    for (let j = 0; j < keys.length; j++) {
      const k = keys[j];
      if (!UNSAFE_KEYS.has(k)) {
        cleanRow[k] = row[k];
      }
    }
    sanitized[i] = cleanRow;
  }
  return sanitized;
};

/**
 * Neutralizes CSV/Excel formula injection (CWE-1236) on untrusted string cells.
 * Preserves pure numbers and signed numeric strings unless potentially executable formula expressions.
 */
export const neutralizeFormulaCell = (val) => {
  if (val === null || val === undefined) return '';
  if (typeof val === 'number') return val;
  const str = String(val);
  if (!str) return '';
  // Allow plain signed numbers such as -12, +5, 0.5 without altering numeric semantics
  if (/^[+-]?\d+(\.\d+)?$/.test(str.trim())) return str;
  if (/^[=+\-@\t\r]/.test(str)) {
    return `'${str}`;
  }
  return str;
};

/**
 * Applies neutralizeFormulaCell across an array of row objects prior to CSV serialization.
 */
export const sanitizeRowsForCsv = (rows = []) => {
  if (!Array.isArray(rows)) return [];
  return rows.map((row) => {
    if (!row || typeof row !== 'object') return row;
    const clean = {};
    for (const k of Object.keys(row)) {
      if (UNSAFE_KEYS.has(k)) continue;
      clean[k] = neutralizeFormulaCell(row[k]);
    }
    return clean;
  });
};

/**
 * Applies neutralizeFormulaCell across a 2D AOA grid prior to CSV serialization.
 */
export const sanitizeAoaForCsv = (aoa = []) => {
  if (!Array.isArray(aoa)) return [];
  return aoa.map((row) => (Array.isArray(row) ? row.map(neutralizeFormulaCell) : row));
};

/**
 * Strictly validates external redirect URLs, blocking javascript:, data:, vbscript:, file:, etc.
 */
export const sanitizeSafeHttpUrl = (rawUrl) => {
  if (typeof rawUrl !== 'string') return null;
  const trimmed = rawUrl.trim();
  if (!trimmed) return null;
  try {
    const parsed = new URL(trimmed);
    if (parsed.protocol === 'http:' || parsed.protocol === 'https:') {
      return parsed.href;
    }
    return null;
  } catch {
    return null;
  }
};

/**
 * Enforces basic file upload validation (extension allowlist & max file size).
 */
export const validateUploadedFile = (
  file,
  {
    allowedExtensions = ['.xlsx', '.xls', '.csv', '.zip', '.pdf'],
    maxBytes = 100 * 1024 * 1024
  } = {}
) => {
  if (!file || typeof file.name !== 'string') {
    return { valid: false, error: 'Missing file metadata.' };
  }
  const cleanName = file.name.split(/[/\\]/).pop() || '';
  const lower = cleanName.toLowerCase();
  const extOk = allowedExtensions.some((ext) => lower.endsWith(ext));
  if (!extOk) {
    return {
      valid: false,
      error: `Blocked unsupported file type "${cleanName}". Allowed: ${allowedExtensions.join(', ')}`
    };
  }
  if (typeof file.size === 'number' && file.size > maxBytes) {
    return {
      valid: false,
      error: `File "${cleanName}" exceeds the ${Math.round(maxBytes / (1024 * 1024))} MB safety limit.`
    };
  }
  return { valid: true, cleanName };
};

/**
 * Runtime frame-busting anti-clickjacking guard.
 */
export const enforceFrameProtection = () => {
  if (typeof window === 'undefined') return true;
  const isElectron = !!(window.electronAPI?.isDesktop || /Electron/i.test(navigator.userAgent));
  if (isElectron) return true;
  try {
    if (window.top !== window.self) {
      window.top.location = window.self.location;
      return false;
    }
  } catch {
    // Cross-origin frame blocked access to window.top.location
    return false;
  }
  return true;
};

/**
 * Records a security/intrusion event locally and (best-effort) to Supabase security_audit_logs.
 */
export const logSecurityEvent = async (
  supabaseClient,
  { eventType, userId = null, email = '', severity = 'info', detail = '' }
) => {
  const entry = {
    id: `sec_${Date.now()}_${Math.random().toString(36).slice(2, 7)}`,
    event_type: String(eventType || 'UNKNOWN'),
    user_id: userId,
    email: String(email || '').slice(0, 160),
    severity: String(severity || 'info'),
    detail: String(detail || '').slice(0, 400),
    created_at: new Date().toISOString()
  };

  memAuditBuffer.unshift(entry);
  if (memAuditBuffer.length > 50) memAuditBuffer.pop();

  if (typeof window !== 'undefined' && typeof sessionStorage !== 'undefined') {
    try {
      const existing = safeJsonParse(sessionStorage.getItem(AUDIT_BUFFER_KEY), []);
      const updated = [entry, ...(Array.isArray(existing) ? existing : [])].slice(0, 50);
      sessionStorage.setItem(AUDIT_BUFFER_KEY, JSON.stringify(updated));
    } catch {
      // ignore
    }
  }

  // Write to the Admin History Log (public.activity_log). The server stamps the
  // signed-in user; for admin actions `email` is the account that was acted on.
  try {
    const action = entry.event_type.toLowerCase();
    const isAdminAction = action.startsWith('admin_');
    const mappedSeverity =
      entry.severity === 'high' || entry.severity === 'critical'
        ? 'critical'
        : entry.severity === 'warning'
          ? 'warning'
          : 'info';
    if (userId) {
      await logActivity(action, {
        category: isAdminAction ? 'admin' : 'security',
        severity: mappedSeverity,
        target: isAdminAction ? entry.email : null,
        detail: { message: entry.detail },
        toolKey: isAdminAction ? 'admin' : null,
        immediate: true
      });
    } else if (supabaseClient && ['login_failed', 'lockout_triggered', 'lockout_blocked'].includes(action)) {
      await logAuthFailure(entry.email, action, entry.detail);
    }
  } catch {
    // Logging must never block sign-in or admin actions
  }

  return entry;
};

export const getLocalSecurityAuditLog = () => {
  if (typeof window !== 'undefined' && typeof sessionStorage !== 'undefined') {
    const parsed = safeJsonParse(sessionStorage.getItem(AUDIT_BUFFER_KEY), null);
    if (Array.isArray(parsed)) return parsed;
  }
  return [...memAuditBuffer];
};
