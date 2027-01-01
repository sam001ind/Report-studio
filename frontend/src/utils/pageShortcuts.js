/**
 * Keyboard shortcuts that work the same in every tool:
 *   Alt/Option + 1..9   open that tab (any strip marked data-tool-tabs)
 *   Left / Right arrow  move between tabs when one has focus
 *   /                   jump to the page's search box
 */
const TEXT_ENTRY = 'input:not([type="checkbox"]):not([type="radio"]):not([type="button"]):not([type="range"]), textarea, select, [contenteditable="true"]';

let installed = false;

/** Visible and not covered by a dialog. */
const isReachable = (el) => {
  const box = el.getBoundingClientRect();
  if (!box.width || !box.height) return false;
  const x = Math.min(Math.max(box.left + box.width / 2, 1), window.innerWidth - 1);
  const y = Math.min(Math.max(box.top + box.height / 2, 1), window.innerHeight - 1);
  const top = document.elementFromPoint(x, y);
  return Boolean(top && (el.contains(top) || top.contains(el) || el.parentElement?.contains(top)));
};

const tabsIn = (strip) => Array.from(strip.querySelectorAll('button')).filter((b) => !b.disabled && !b.hasAttribute('data-not-tab'));

const openTab = (tab) => {
  tab.click();
  tab.focus({ preventScroll: true });
  tab.scrollIntoView({ block: 'nearest', inline: 'nearest' });
};

const onKeyDown = (e) => {
  if (e.defaultPrevented) return;
  const typing = e.target instanceof Element && e.target.matches(TEXT_ENTRY);

  if (e.altKey && !e.ctrlKey && !e.metaKey && !typing && /^Digit[1-9]$/.test(e.code)) {
    const strip = Array.from(document.querySelectorAll('[data-tool-tabs]')).find((s) => tabsIn(s).some(isReachable));
    const tab = strip && tabsIn(strip)[Number(e.code.slice(5)) - 1];
    if (tab) {
      e.preventDefault();
      openTab(tab);
    }
    return;
  }

  if (e.altKey || e.ctrlKey || e.metaKey) return;

  if (e.key === 'ArrowLeft' || e.key === 'ArrowRight') {
    const strip = e.target instanceof Element && e.target.closest('[data-tool-tabs], [role="tablist"]');
    if (!strip || typing) return;
    const tabs = tabsIn(strip);
    const at = tabs.indexOf(e.target.closest('button'));
    if (at < 0) return;
    e.preventDefault();
    openTab(tabs[(at + (e.key === 'ArrowRight' ? 1 : tabs.length - 1)) % tabs.length]);
    return;
  }

  if (e.key === '/' && !typing) {
    const search = Array.from(
      document.querySelectorAll('input[placeholder*="search" i], input[placeholder^="filter " i]')
    ).find((el) => !el.disabled && isReachable(el));
    if (search) {
      e.preventDefault();
      search.focus();
      search.select();
    }
  }
};

export const installPageShortcuts = () => {
  if (installed || typeof window === 'undefined') return;
  installed = true;
  window.addEventListener('keydown', onKeyDown);
};
