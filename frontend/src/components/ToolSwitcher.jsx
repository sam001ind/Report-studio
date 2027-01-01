/**
 * Quick tool switcher, available on every page with Cmd/Ctrl + K.
 * <ToolSwitcher /> is mounted once in App; <ToolSwitcherButton /> sits in each tool header.
 */
import { useEffect, useMemo, useRef, useState } from 'react';
import { useLocation, useNavigate } from 'react-router-dom';
import { ArrowUpRight, Home, LayoutGrid, Search, Shield } from 'lucide-react';
import { useAuth } from '../context/AuthContext';
import { useToolCatalog } from '../context/ToolCatalogContext';
import { isToolAllowedForUser } from '../data/toolCatalog';
import { isDesktopApp, isMacLike, openRouteInNewTab, readPinnedTools, readRecentTools } from '../utils/toolNav';
import { prefetchTool } from '../utils/toolPages';
import { rankTools } from '../utils/toolSearch';

const OPEN_EVENT = 'opsgrid:open-tool-switcher';
const openSwitcher = () => window.dispatchEvent(new Event(OPEN_EVENT));

export const ToolSwitcherButton = ({ compact = false }) => (
  <button
    type="button"
    className="og-switch-btn"
    onClick={openSwitcher}
    title={`Switch to another tool (${isMacLike() ? '⌘K' : 'Ctrl+K'})`}
    aria-label="Switch tool"
  >
    <LayoutGrid size={14} aria-hidden="true" />
    {!compact && <span>Tools</span>}
    <kbd>{isMacLike() ? '⌘K' : 'Ctrl K'}</kbd>
  </button>
);

const SwitcherDialog = ({ onClose }) => {
  const navigate = useNavigate();
  const { pathname } = useLocation();
  const { profile, permissions } = useAuth();
  const { tools, categoryMeta } = useToolCatalog();
  const [query, setQuery] = useState('');
  const [cursor, setCursor] = useState(0);
  const listRef = useRef(null);
  const canOpenTabs = !isDesktopApp();

  const items = useMemo(() => {
    const allowed = tools.filter((t) => isToolAllowedForUser(t.key, profile, permissions));
    const pages = [{ key: '_home', title: 'Home', route: '/', icon: Home, keywords: 'portal all tools', description: '' }];
    if (profile?.is_admin) {
      pages.push({ key: '_admin', title: 'Admin dashboard', route: '/admin', icon: Shield, keywords: 'users access history security', description: '' });
    }
    if (query.trim()) return rankTools([...allowed, ...pages], query, categoryMeta);

    // Pinned first, then recent, then the rest in catalogue order
    const byKey = Object.fromEntries(allowed.map((t) => [t.key, t]));
    const pinned = readPinnedTools();
    const order = [...pinned, ...readRecentTools().filter((k) => !pinned.includes(k))];
    const first = order.map((k) => byKey[k]).filter(Boolean);
    return [...first, ...allowed.filter((t) => !order.includes(t.key)), ...pages];
  }, [tools, profile, permissions, query, categoryMeta]);

  const active = Math.min(cursor, items.length - 1);

  useEffect(() => {
    listRef.current?.querySelector('[aria-selected="true"]')?.scrollIntoView({ block: 'nearest' });
    if (items[active]) prefetchTool(items[active].key);
  }, [active, items]);

  const open = (item, newTab) => {
    if (!item) return;
    onClose();
    if (newTab && canOpenTabs) openRouteInNewTab(item.route);
    else navigate(item.route);
  };

  const onKeyDown = (e) => {
    if (e.key === 'ArrowDown' || e.key === 'ArrowUp') {
      e.preventDefault();
      const step = e.key === 'ArrowDown' ? 1 : items.length - 1;
      if (items.length) setCursor((active + step) % items.length);
    } else if (e.key === 'Enter' && !e.nativeEvent.isComposing) {
      e.preventDefault();
      open(items[active], e.metaKey || e.ctrlKey);
    } else if (e.key === 'Escape') {
      e.preventDefault();
      e.stopPropagation();
      onClose();
    } else if (e.key === 'Tab') {
      e.preventDefault(); // the list is driven by the arrow keys; keep focus in the dialog
    }
  };

  return (
    <div className="ui-modal-overlay og-switcher-overlay" onMouseDown={onClose}>
      <div
        className="og-switcher"
        role="dialog"
        aria-modal="true"
        aria-label="Switch tool"
        onMouseDown={(e) => e.stopPropagation()}
        onKeyDown={onKeyDown}
      >
        <div className="og-switcher__search">
          <Search size={17} aria-hidden="true" />
          <input
            autoFocus
            type="text"
            value={query}
            onChange={(e) => {
              setQuery(e.target.value);
              setCursor(0);
            }}
            placeholder="Go to a tool"
            aria-label="Go to a tool"
            role="combobox"
            aria-expanded="true"
            aria-controls="og-switcher-list"
            aria-activedescendant={items[active] ? `og-switch-${items[active].key}` : undefined}
          />
        </div>
        <ul id="og-switcher-list" className="og-switcher__list" role="listbox" ref={listRef}>
          {items.map((item, i) => {
            const Icon = item.icon;
            const here = item.route === pathname;
            return (
              <li
                key={item.key}
                id={`og-switch-${item.key}`}
                role="option"
                aria-selected={i === active}
                className="og-switcher__item"
                onMouseMove={() => i !== active && setCursor(i)}
                onClick={(e) => open(item, e.metaKey || e.ctrlKey)}
              >
                <Icon size={16} aria-hidden="true" />
                <span className="og-switcher__title">{item.title}</span>
                {here && <span className="ui-pill">Open now</span>}
                {canOpenTabs && (
                  <button
                    type="button"
                    tabIndex={-1}
                    className="og-switcher__newtab"
                    onClick={(e) => {
                      e.stopPropagation();
                      open(item, true);
                    }}
                    title="Open in a new tab"
                    aria-label={`Open ${item.title} in a new tab`}
                  >
                    New tab <ArrowUpRight size={13} />
                  </button>
                )}
              </li>
            );
          })}
          {items.length === 0 && <li className="og-switcher__empty">No tool matches “{query}”.</li>}
        </ul>
        {canOpenTabs && (
          <div className="og-switcher__foot">
            Leaving a tool clears the file loaded in it. Use “New tab” ({isMacLike() ? '⌘' : 'Ctrl'}+Enter) to keep both open.
          </div>
        )}
      </div>
    </div>
  );
};

const ToolSwitcher = () => {
  const { user } = useAuth();
  const [isOpen, setIsOpen] = useState(false);

  useEffect(() => {
    const show = () => setIsOpen(true);
    const onKeyDown = (e) => {
      if ((e.metaKey || e.ctrlKey) && !e.shiftKey && !e.altKey && e.key.toLowerCase() === 'k') {
        e.preventDefault();
        setIsOpen((prev) => !prev);
      }
    };
    window.addEventListener(OPEN_EVENT, show);
    window.addEventListener('keydown', onKeyDown);
    return () => {
      window.removeEventListener(OPEN_EVENT, show);
      window.removeEventListener('keydown', onKeyDown);
    };
  }, []);

  if (!isOpen || !user) return null;
  return <SwitcherDialog onClose={() => setIsOpen(false)} />;
};

export default ToolSwitcher;
