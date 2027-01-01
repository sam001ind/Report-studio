/** Pinned and recent tools, and opening a tool in a second browser tab. */
const PINNED_TOOLS_KEY = 'opsgrid_pinned_tools_v1';
const RECENT_TOOLS_KEY = 'opsgrid_recent_tools_v1';
const ACTIVITY_QUEUE_KEY = '__rs_activity_queue_v1';
const MAX_RECENT = 6;

const readList = (key) => {
  try {
    const parsed = JSON.parse(window.localStorage.getItem(key) || '[]');
    return Array.isArray(parsed) ? parsed.filter((x) => typeof x === 'string') : [];
  } catch {
    return [];
  }
};

const writeList = (key, list) => {
  try {
    window.localStorage.setItem(key, JSON.stringify(list));
  } catch {
    // Storage full or blocked: pins and recents are a convenience only
  }
};

export const readPinnedTools = () => readList(PINNED_TOOLS_KEY);
export const readRecentTools = () => readList(RECENT_TOOLS_KEY);

export const togglePinnedTool = (toolKey) => {
  const prev = readPinnedTools();
  const next = prev.includes(toolKey) ? prev.filter((k) => k !== toolKey) : [...prev, toolKey];
  writeList(PINNED_TOOLS_KEY, next);
  return next;
};

export const rememberRecentTool = (toolKey) => {
  writeList(RECENT_TOOLS_KEY, [toolKey, ...readRecentTools().filter((k) => k !== toolKey)].slice(0, MAX_RECENT));
};

export const isDesktopApp = () =>
  Boolean(window.electronAPI?.isDesktop) || /Electron/i.test(navigator.userAgent);

export const isMacLike = () => /Mac|iPhone|iPad/i.test(navigator.platform || navigator.userAgent);

/**
 * Opens a route in another browser tab, leaving this tab and its loaded files alone.
 * window.open (not a plain target="_blank" link) is deliberate: it copies this
 * tab's sessionStorage, so the new tab shares the vault key. A tab with a
 * different key cannot read the encrypted lookups and would discard them.
 */
export const openRouteInNewTab = (route) => {
  const url = `${window.location.pathname}${window.location.search}#${route}`;
  let queued = null;
  try {
    // Unsent history-log events must not be copied, or both tabs would send them
    queued = window.sessionStorage.getItem(ACTIVITY_QUEUE_KEY);
    window.sessionStorage.removeItem(ACTIVITY_QUEUE_KEY);
  } catch {
    // ignore
  }
  const opened = window.open(url, '_blank');
  if (queued !== null) {
    try {
      window.sessionStorage.setItem(ACTIVITY_QUEUE_KEY, queued);
    } catch {
      // ignore
    }
  }
  return Boolean(opened);
};
