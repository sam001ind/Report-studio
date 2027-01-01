/**
 * Admin History Log — client side.
 *
 * Records what users do in the portal (sign-in, tool opens, file uploads,
 * exports, admin actions) into public.activity_log through the
 * `log_activity` RPC. The server stamps who did it, so the browser cannot
 * write entries as someone else.
 *
 * Events are batched and sent every few seconds so tools never wait on it.
 * If the network or the RPC is unavailable, events wait in sessionStorage
 * and are retried later. File CONTENTS are never logged — only names, sizes
 * and types.
 */
import { supabase } from '../supabaseClient.js';

const QUEUE_KEY = '__rs_activity_queue_v1';
const SESSION_KEY = '__rs_activity_session_v1';
const FLUSH_INTERVAL_MS = 4000;
const MAX_QUEUE = 300;
const MAX_BATCH = 100;

let activeUser = null;
let currentToolKey = null;
let flushTimer = null;
let flushing = null;
let captureInstalled = false;
const recentDownloads = new Map();

const safeParse = (raw, fallback) => {
  try {
    const parsed = raw ? JSON.parse(raw) : fallback;
    return parsed ?? fallback;
  } catch {
    return fallback;
  }
};

const readQueue = () => {
  if (typeof sessionStorage === 'undefined') return [];
  const parsed = safeParse(sessionStorage.getItem(QUEUE_KEY), []);
  return Array.isArray(parsed) ? parsed : [];
};

const writeQueue = (queue) => {
  if (typeof sessionStorage === 'undefined') return;
  try {
    sessionStorage.setItem(QUEUE_KEY, JSON.stringify(queue.slice(-MAX_QUEUE)));
  } catch {
    // Storage full or unavailable: drop silently, logging must never break a tool
  }
};

export const getActivitySessionId = () => {
  if (typeof sessionStorage === 'undefined') return null;
  let id = sessionStorage.getItem(SESSION_KEY);
  if (!id) {
    id = `s_${Date.now().toString(36)}_${Math.random().toString(36).slice(2, 8)}`;
    try {
      sessionStorage.setItem(SESSION_KEY, id);
    } catch {
      // ignore
    }
  }
  return id;
};

const resetActivitySession = () => {
  if (typeof sessionStorage === 'undefined') return;
  try {
    sessionStorage.removeItem(SESSION_KEY);
  } catch {
    // ignore
  }
};

const scheduleFlush = () => {
  if (flushTimer || typeof window === 'undefined') return;
  flushTimer = window.setTimeout(() => {
    flushTimer = null;
    flushActivityLog();
  }, FLUSH_INTERVAL_MS);
};

/**
 * Sends queued events now. Resolves when the attempt is done (success or not).
 */
export const flushActivityLog = async () => {
  if (flushing) return flushing;
  if (!activeUser) return undefined;
  const queue = readQueue();
  if (queue.length === 0) return undefined;

  const batch = queue.slice(0, MAX_BATCH);
  flushing = (async () => {
    try {
      const { error } = await supabase.rpc('log_activity', { p_events: batch });
      if (!error) {
        // Remove only what was sent; new events may have arrived meanwhile
        const latest = readQueue();
        writeQueue(latest.slice(batch.length));
      }
    } catch {
      // Network down: keep the queue for the next attempt
    } finally {
      flushing = null;
      if (readQueue().length > 0) scheduleFlush();
    }
  })();
  return flushing;
};

/**
 * Record one action.
 * @param {string} action   e.g. 'tool_open', 'file_upload', 'export', 'user_update'
 * @param {object} [opts]   { category, severity, toolKey, target, detail, immediate }
 */
export const logActivity = (action, opts = {}) => {
  if (!action) return Promise.resolve();
  const {
    category = 'general',
    severity = 'info',
    toolKey = currentToolKey,
    target = null,
    detail = {},
    immediate = false
  } = opts;

  const event = {
    action: String(action).slice(0, 64),
    category,
    severity,
    tool_key: toolKey || null,
    target: target ? String(target).slice(0, 300) : null,
    detail: detail && typeof detail === 'object' ? detail : { value: detail },
    session_id: getActivitySessionId(),
    occurred_at: new Date().toISOString()
  };

  const queue = readQueue();
  queue.push(event);
  writeQueue(queue);

  if (immediate) return flushActivityLog();
  scheduleFlush();
  return Promise.resolve();
};

/**
 * Failed sign-ins happen before there is a session; they go through a
 * separate rate-limited RPC that anonymous visitors may call.
 */
export const logAuthFailure = async (email, event, detail = '') => {
  try {
    await supabase.rpc('log_auth_failure', {
      p_email: String(email || ''),
      p_event: String(event || '').toLowerCase(),
      p_detail: String(detail || '').slice(0, 400)
    });
  } catch {
    // ignore
  }
};

export const setActivityUser = (user) => {
  const prevId = activeUser?.id || null;
  activeUser = user ? { id: user.id, email: user.email } : null;
  if (activeUser && prevId !== activeUser.id && readQueue().length > 0) scheduleFlush();
};

/**
 * Call on sign-out, after the final events were flushed: drops anything left
 * so the next person to sign in on this tab cannot send it under their name.
 */
export const endActivitySession = () => {
  activeUser = null;
  currentToolKey = null;
  resetActivitySession();
  writeQueue([]);
};

export const setCurrentTool = (toolKey) => {
  currentToolKey = toolKey || null;
};

export const getCurrentTool = () => currentToolKey;

const describeFiles = (fileList) =>
  Array.from(fileList || [])
    .slice(0, 20)
    .map((f) => ({ name: String(f.name || '').slice(0, 160), size: f.size || 0, type: f.type || '' }));

const recordDownload = (anchor) => {
  try {
    const name = anchor.getAttribute('download') || anchor.download;
    if (!name && name !== '') return;
    const fileName = name || (anchor.href || '').split('/').pop() || 'download';
    const now = Date.now();
    const last = recentDownloads.get(fileName);
    if (last && now - last < 1500) return; // one click can fire through more than one path
    recentDownloads.set(fileName, now);
    if (recentDownloads.size > 50) recentDownloads.clear();
    const ext = (fileName.split('.').pop() || '').toLowerCase();
    logActivity('export', {
      category: 'export',
      target: fileName,
      detail: { file_name: fileName, format: ext }
    });
  } catch {
    // never block the download
  }
};

/**
 * Installs app-wide listeners once. Covers every tool without per-page edits:
 *  - file inputs and drag-and-drop  → file_upload (names/sizes only)
 *  - <a download> clicks, including the programmatic ones SheetJS, jsPDF and
 *    the ZIP exports use → export
 *  - tab close → flush pending events
 */
export const installActivityCapture = () => {
  if (captureInstalled || typeof window === 'undefined' || typeof document === 'undefined') return;
  captureInstalled = true;

  document.addEventListener(
    'change',
    (e) => {
      const el = e.target;
      if (!e.isTrusted) return; // fired by fileDrop.js; the drop listener below records it
      if (!activeUser || !el || el.tagName !== 'INPUT' || el.type !== 'file' || !el.files?.length) return;
      const files = describeFiles(el.files);
      logActivity('file_upload', {
        category: 'upload',
        target: files.map((f) => f.name).join(', ').slice(0, 300),
        detail: { files, count: el.files.length }
      });
    },
    true
  );

  document.addEventListener(
    'drop',
    (e) => {
      const files = e.dataTransfer?.files;
      if (!activeUser || !files?.length) return;
      const described = describeFiles(files);
      logActivity('file_upload', {
        category: 'upload',
        target: described.map((f) => f.name).join(', ').slice(0, 300),
        detail: { files: described, count: files.length, via: 'drag_drop' }
      });
    },
    true
  );

  // Real user clicks on download links
  document.addEventListener(
    'click',
    (e) => {
      if (!activeUser) return;
      const anchor = e.target?.closest ? e.target.closest('a[download]') : null;
      if (anchor) recordDownload(anchor);
    },
    true
  );

  // Programmatic downloads (a.click() / a.dispatchEvent(click)), which may never be attached to the page
  if (typeof HTMLAnchorElement !== 'undefined') {
    const proto = HTMLAnchorElement.prototype;
    const originalClick = proto.click;
    proto.click = function patchedClick(...args) {
      if (activeUser && this.hasAttribute && this.hasAttribute('download')) recordDownload(this);
      return originalClick.apply(this, args);
    };
    const originalDispatch = proto.dispatchEvent;
    proto.dispatchEvent = function patchedDispatch(evt, ...rest) {
      if (activeUser && evt?.type === 'click' && !evt.isTrusted && this.hasAttribute && this.hasAttribute('download')) {
        recordDownload(this);
      }
      return originalDispatch.call(this, evt, ...rest);
    };
  }

  const flushOnHide = () => {
    if (document.visibilityState === 'hidden') flushActivityLog();
  };
  document.addEventListener('visibilitychange', flushOnHide);
  window.addEventListener('pagehide', () => flushActivityLog());
};

/** Human-friendly labels for the History tab. */
export const ACTIVITY_ACTION_LABELS = {
  login_success: 'Signed in',
  login_failed: 'Failed sign-in',
  lockout_triggered: 'Sign-in locked out',
  lockout_blocked: 'Sign-in blocked (locked out)',
  logout: 'Signed out',
  idle_timeout: 'Auto-locked (idle)',
  unauthorized_account_blocked: 'Blocked unauthorized account',
  tool_open: 'Opened tool',
  access_denied: 'Tool access denied',
  file_upload: 'Uploaded file',
  export: 'Exported / downloaded',
  admin_user_added: 'Added user',
  admin_user_updated: 'Edited user access',
  admin_user_enabled: 'Enabled user',
  admin_user_disabled: 'Disabled user',
  admin_user_removed: 'Removed user',
  admin_categories_updated: 'Changed tool categories',
  retention_change: 'Changed log retention',
  db_insert: 'Created records',
  db_update: 'Updated records',
  db_delete: 'Deleted records'
};

export const formatActivityAction = (action) =>
  ACTIVITY_ACTION_LABELS[action] ||
  String(action || '')
    .replace(/_/g, ' ')
    .replace(/^\w/, (c) => c.toUpperCase());
