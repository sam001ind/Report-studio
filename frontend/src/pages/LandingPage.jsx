import { useState, useMemo, useRef } from 'react';
import { Link, useNavigate } from 'react-router-dom';
import {
  HelpCircle,
  X,
  ArrowRight,
  LogOut,
  Shield,
  Search,
  Lock,
  Tags,
  Star,
  Clock
} from 'lucide-react';
import { useAuth } from '../context/AuthContext';
import { useToolCatalog } from '../context/ToolCatalogContext';
import CategoryManagerModal from '../components/CategoryManagerModal';
import HeaderControls from '../components/HeaderControls';
import useEscapeKey from '../utils/useEscapeKey';
import { isDesktopApp, openRouteInNewTab, readPinnedTools, readRecentTools, togglePinnedTool } from '../utils/toolNav';
import { prefetchTool } from '../utils/toolPages';
import { rankTools } from '../utils/toolSearch';
import { TOOL_GUIDES } from '../data/toolGuides';
import {
  isToolAllowedForUser
} from '../data/toolCatalog';

/** One tool. The whole card is a real link; pin and guide sit above it. */
const ToolCard = ({ tool, category, isPinned, isTopHit, onTogglePin, onShowGuide }) => {
  const Icon = tool.icon;
  const accent = tool.accentOverride || category?.accent || 'var(--accent)';
  const openInTab = (e) => {
    if (isDesktopApp()) return;
    e.preventDefault();
    openRouteInNewTab(tool.route);
  };
  return (
    <article
      className={`og-home-card${isTopHit ? ' is-top-hit' : ''}`}
      style={{ '--card-accent': accent }}
      onMouseEnter={() => prefetchTool(tool.key)}
      onFocus={() => prefetchTool(tool.key)}
    >
      <span className="og-home-card__icon" aria-hidden="true">
        <Icon size={19} />
      </span>
      <div className="og-home-card__body">
        <h3>
          <Link
            to={tool.route}
            onClick={(e) => (e.metaKey || e.ctrlKey) && openInTab(e)}
            onAuxClick={(e) => e.button === 1 && openInTab(e)}
          >
            {tool.title}
          </Link>
        </h3>
        <p title={tool.description}>{tool.description}</p>
      </div>
      <div className="og-home-card__actions">
        <button
          type="button"
          className={`ui-icon-btn og-home-card__pin${isPinned ? ' is-pinned' : ''}`}
          onClick={() => onTogglePin(tool.key)}
          aria-pressed={isPinned}
          aria-label={isPinned ? `Unpin ${tool.title}` : `Pin ${tool.title}`}
          title={isPinned ? 'Unpin' : 'Pin to the top'}
        >
          <Star size={14} fill={isPinned ? 'currentColor' : 'none'} />
        </button>
        <button
          type="button"
          className="ui-icon-btn"
          onClick={() => onShowGuide(tool.guideKey)}
          aria-label={`Logic and guide for ${tool.title}`}
          title="Logic & Guide"
        >
          <HelpCircle size={14} />
        </button>
      </div>
    </article>
  );
};

const LandingPage = () => {
  const navigate = useNavigate();
  const { user, profile, permissions, vaultReady, signOut } = useAuth();
  const { categories, categoryMeta, tools: catalogTools } = useToolCatalog();
  const [activeGuideKey, setActiveGuideKey] = useState(null);
  const [searchQuery, setSearchQuery] = useState('');
  const [activeCategory, setActiveCategory] = useState('all');
  const [categoryModalOpen, setCategoryModalOpen] = useState(false);
  const [pinnedKeys, setPinnedKeys] = useState(readPinnedTools);
  const [recentKeys] = useState(readRecentTools);
  const searchInputRef = useRef(null);

  const selectedGuide = activeGuideKey ? TOOL_GUIDES[activeGuideKey] : null;

  const togglePin = (toolKey) => setPinnedKeys(togglePinnedTool(toolKey));
  const openTool = (tool) => navigate(tool.route);

  useEscapeKey(Boolean(activeGuideKey), () => setActiveGuideKey(null));

  const effectiveActiveCategory =
    activeCategory !== 'all' && activeCategory !== 'pinned' && !categoryMeta[activeCategory] ? 'all' : activeCategory;

  const visibleTools = useMemo(() => {
    return catalogTools.filter((tool) => isToolAllowedForUser(tool.key, profile, permissions));
  }, [catalogTools, profile, permissions]);

  const visibleToolByKey = useMemo(() => {
    return Object.fromEntries(visibleTools.map((t) => [t.key, t]));
  }, [visibleTools]);

  const pinnedTools = useMemo(
    () => pinnedKeys.map((k) => visibleToolByKey[k]).filter(Boolean),
    [pinnedKeys, visibleToolByKey]
  );

  const recentTools = useMemo(
    () => recentKeys.map((k) => visibleToolByKey[k]).filter(Boolean),
    [recentKeys, visibleToolByKey]
  );

  const categoryCounts = useMemo(() => {
    const counts = { all: visibleTools.length, pinned: pinnedTools.length };
    for (const cat of categories) {
      if (cat.id !== 'all') counts[cat.id] = 0;
    }
    for (const tool of visibleTools) {
      counts[tool.category] = (counts[tool.category] || 0) + 1;
    }
    return counts;
  }, [visibleTools, categories, pinnedTools.length]);

  const isSearching = searchQuery.trim() !== '';

  const filteredTools = useMemo(() => {
    const inCategory = visibleTools.filter((tool) => {
      if (effectiveActiveCategory === 'all') return true;
      if (effectiveActiveCategory === 'pinned') return pinnedKeys.includes(tool.key);
      return tool.category === effectiveActiveCategory;
    });
    return rankTools(inCategory, searchQuery, categoryMeta);
  }, [searchQuery, effectiveActiveCategory, visibleTools, categoryMeta, pinnedKeys]);

  // Browsing everything: pinned tools first, then one section per category.
  const sections = useMemo(() => {
    if (isSearching || effectiveActiveCategory !== 'all') {
      return [{ id: 'results', label: '', tools: filteredTools }];
    }
    const known = categories.filter((c) => c.id !== 'all');
    const knownIds = new Set(known.map((c) => c.id));
    return [
      { id: 'pinned', label: 'Pinned', tools: pinnedTools },
      ...known.map((c) => ({ id: c.id, label: c.label, tools: filteredTools.filter((t) => t.category === c.id) })),
      { id: 'other', label: 'Other', tools: filteredTools.filter((t) => !knownIds.has(t.category)) }
    ].filter((section) => section.tools.length > 0);
  }, [isSearching, effectiveActiveCategory, filteredTools, categories, pinnedTools]);

  return (
    <div style={styles.container}>
      <nav style={styles.navbar} className="og-glass-nav">
        <div style={styles.logo}>
          <div style={styles.logoMark} className="og-brand-mark">OG</div>
          <div>
            <div style={styles.logoText}>OpsGrid Workbench</div>
            <div style={styles.logoSub}>
              {visibleTools.length} tools
            </div>
          </div>
        </div>

        <div style={{ display: 'flex', gap: '8px', alignItems: 'center', flexWrap: 'wrap' }}>
          {vaultReady && (
            <span style={styles.vaultPill} title="AES-256-GCM Session Vault Active">
              <Lock size={11} /> AES-256 Vault
            </span>
          )}
          {user?.email && (
            <span style={styles.userPill}>
              {user.email}
            </span>
          )}
          {profile?.is_admin && (
            <button
              type="button"
              onClick={() => navigate('/admin')}
              className="secondary"
              style={styles.navBtn}
            >
              <Shield size={13} color="var(--accent-glow, var(--accent))" /> Admin
            </button>
          )}
          <HeaderControls />
          {user && (
            <button
              type="button"
              onClick={() => signOut()}
              className="secondary"
              style={styles.navBtn}
            >
              <LogOut size={13} /> Sign Out
            </button>
          )}
        </div>
      </nav>

      <main style={styles.main}>
        <section style={styles.toolbar}>
          <div style={styles.toolbarTop}>
            <h1 style={styles.pageTitle}>Tools</h1>
            <div style={styles.searchWrap}>
              <Search size={16} style={styles.searchIcon} />
              <input
                ref={searchInputRef}
                type="text"
                autoFocus
                value={searchQuery}
                onChange={(e) => setSearchQuery(e.target.value)}
                onKeyDown={(e) => {
                  if (e.key === 'Enter' && isSearching && filteredTools[0]) openTool(filteredTools[0]);
                  else if (e.key === 'Escape') setSearchQuery('');
                }}
                placeholder="Search tools, then press Enter to open"
                style={styles.searchInput}
                aria-label="Search tools"
              />
              {searchQuery && (
                <button
                  type="button"
                  onClick={() => {
                    setSearchQuery('');
                    searchInputRef.current?.focus();
                  }}
                  style={styles.searchClearBtn}
                  aria-label="Clear search"
                >
                  <X size={14} />
                </button>
              )}
            </div>
            {!isSearching && recentTools.length > 0 && (
              <div style={styles.recentRow}>
                <span style={styles.recentLabel}>
                  <Clock size={13} /> Recent
                </span>
                {recentTools.slice(0, 4).map((rt) => {
                  const RIcon = rt.icon;
                  return (
                    <button
                      key={rt.key}
                      type="button"
                      className="og-home-recent"
                      onClick={() => openTool(rt)}
                      onMouseEnter={() => prefetchTool(rt.key)}
                      title={rt.title}
                    >
                      <RIcon size={13} />
                      <span>{rt.title}</span>
                    </button>
                  );
                })}
              </div>
            )}
          </div>

          <div style={styles.categoryRow} data-tool-tabs role="group" aria-label="Tool categories">
            {categories.map((cat) => {
              const active = effectiveActiveCategory === cat.id;
              return (
                <button
                  key={cat.id}
                  type="button"
                  aria-pressed={active}
                  onClick={() => setActiveCategory(cat.id)}
                  style={{
                    ...styles.catChip,
                    background: active ? 'var(--accent)' : 'var(--surface-subtle)',
                    color: active ? '#ffffff' : 'var(--muted)',
                    borderColor: active ? 'var(--accent)' : 'var(--line)',
                    boxShadow: active ? '0 4px 12px -2px rgba(13, 110, 138, 0.38)' : 'none'
                  }}
                >
                  <span>{cat.label}</span>
                  <span style={{
                    ...styles.catCount,
                    background: active ? 'rgba(255,255,255,0.2)' : 'var(--panel)',
                    color: active ? '#ffffff' : 'var(--muted)'
                  }}>
                    {categoryCounts[cat.id] ?? 0}
                  </span>
                </button>
              );
            })}
            {pinnedTools.length > 0 && (
              <button
                type="button"
                onClick={() => setActiveCategory(effectiveActiveCategory === 'pinned' ? 'all' : 'pinned')}
                style={{
                  ...styles.catChip,
                  background: effectiveActiveCategory === 'pinned' ? '#d97706' : 'var(--warning-soft)',
                  color: effectiveActiveCategory === 'pinned' ? '#ffffff' : 'var(--warning-ink)',
                  borderColor: effectiveActiveCategory === 'pinned' ? '#d97706' : 'rgba(245, 158, 11, 0.35)',
                  boxShadow: 'none'
                }}
              >
                <Star size={12} fill="currentColor" />
                <span>Pinned</span>
                <span style={{
                  ...styles.catCount,
                  background: effectiveActiveCategory === 'pinned' ? 'rgba(255,255,255,0.24)' : 'var(--panel)',
                  color: effectiveActiveCategory === 'pinned' ? '#ffffff' : 'var(--warning-ink)'
                }}>
                  {pinnedTools.length}
                </span>
              </button>
            )}
            {profile?.is_admin && (
              <button
                type="button"
                data-not-tab
                onClick={() => setCategoryModalOpen(true)}
                style={{
                  ...styles.catChip,
                  marginLeft: 'auto',
                  background: 'var(--panel)',
                  color: 'var(--accent-glow, var(--accent))',
                  borderColor: 'var(--line)'
                }}
                title="Add, rename, remove categories or reassign tools"
              >
                <Tags size={13} />
                <span>Manage Categories</span>
              </button>
            )}
          </div>
        </section>

        {/* Modules Grid */}
        {filteredTools.length === 0 ? (
          <div style={styles.emptyBox}>
            <Search size={28} color="var(--muted)" style={{ marginBottom: '10px' }} />
            <h3 style={{ margin: '0 0 6px 0', color: 'var(--ink)' }}>
              {visibleTools.length === 0 ? 'No tools assigned' : 'No matching tools'}
            </h3>
            <p style={{ margin: '0 0 14px 0', fontSize: '13px', color: 'var(--muted)' }}>
              {visibleTools.length === 0
                ? 'Your account does not currently have any tools assigned. Contact an administrator in the Admin Access & Security Dashboard.'
                : `No tools matched "${searchQuery}". Clear the filter to view all ${visibleTools.length} tools.`}
            </p>
            {visibleTools.length > 0 && (
              <button
                type="button"
                onClick={() => { setSearchQuery(''); setActiveCategory('all'); }}
              >
                Show all tools
              </button>
            )}
          </div>
        ) : (
          sections.map((section) => (
            <section key={section.id} className="og-home-section">
              {section.label && (
                <h2>
                  {section.label} <span>{section.tools.length}</span>
                </h2>
              )}
              <div className="og-home-grid">
                {section.tools.map((tool, i) => (
                  <ToolCard
                    key={tool.key}
                    tool={tool}
                    category={categoryMeta[tool.category]}
                    isPinned={pinnedKeys.includes(tool.key)}
                    isTopHit={isSearching && i === 0}
                    onTogglePin={togglePin}
                    onShowGuide={setActiveGuideKey}
                  />
                ))}
              </div>
            </section>
          ))
        )}
      </main>

      {/* Global Extraction Logic & Guide Modal */}
      {selectedGuide && (
        <div style={{
          position: 'fixed',
          top: 0,
          left: 0,
          right: 0,
          bottom: 0,
          background: 'rgba(7, 12, 20, 0.65)',
          backdropFilter: 'blur(4px)',
          zIndex: 2000,
          display: 'flex',
          alignItems: 'center',
          justifyContent: 'center',
          padding: '20px'
        }} onClick={() => setActiveGuideKey(null)}>
          <div style={{
            background: 'var(--panel)',
            border: '1px solid var(--line)',
            borderRadius: '16px',
            width: '640px',
            maxWidth: '92vw',
            maxHeight: '85vh',
            display: 'flex',
            flexDirection: 'column',
            boxShadow: 'var(--shadow)',
            overflow: 'hidden'
          }} onClick={(e) => e.stopPropagation()}>
            <div style={{ padding: '16px 20px', borderBottom: '1px solid var(--line)', display: 'flex', justifyContent: 'space-between', alignItems: 'center', background: 'var(--surface-subtle)' }}>
              <div style={{ display: 'flex', alignItems: 'center', gap: '10px' }}>
                <div style={{ padding: '7px', background: 'var(--accent-soft)', borderRadius: '8px', color: 'var(--accent-glow, var(--accent))' }}>
                  <HelpCircle size={18} />
                </div>
                <div>
                  <h3 style={{ margin: 0, fontSize: '15px', fontWeight: 700, color: 'var(--ink)' }}>{selectedGuide.title}</h3>
                  <span style={{ fontSize: '11.5px', color: 'var(--muted)' }}>{selectedGuide.description}</span>
                </div>
              </div>
              <button
                type="button"
                onClick={() => setActiveGuideKey(null)}
                style={{ background: 'none', border: 'none', color: 'var(--muted)', cursor: 'pointer', padding: '4px', boxShadow: 'none' }}
              >
                <X size={18} />
              </button>
            </div>

            <div style={{ padding: '20px', overflowY: 'auto', display: 'flex', flexDirection: 'column', gap: '14px' }}>
              {selectedGuide.sections.map((sec, idx) => (
                <div key={idx} style={{ background: 'var(--bg)', padding: '14px 16px', borderRadius: '10px', border: '1px solid var(--line)' }}>
                  <h4 style={{ margin: '0 0 6px 0', fontSize: '13.5px', fontWeight: 700, color: 'var(--accent-glow, var(--accent))' }}>{sec.heading}</h4>
                  <p style={{ margin: 0, fontSize: '12.5px', color: 'var(--ink)', lineHeight: '1.6' }}>{sec.content}</p>
                </div>
              ))}
            </div>

            <div style={{ padding: '12px 20px', borderTop: '1px solid var(--line)', background: 'var(--surface-subtle)', display: 'flex', justifyContent: 'flex-end', gap: '8px' }}>
              <button
                type="button"
                className="secondary"
                onClick={() => setActiveGuideKey(null)}
                style={{ padding: '6px 14px', fontSize: '12px' }}
              >
                Close
              </button>
              <button
                type="button"
                onClick={() => {
                  const key = activeGuideKey;
                  setActiveGuideKey(null);
                  const matchedTool = visibleTools.find((t) => t.guideKey === key);
                  if (matchedTool) openTool(matchedTool);
                }}
                style={{ display: 'inline-flex', alignItems: 'center', gap: '6px', padding: '6px 16px', fontSize: '12px' }}
              >
                Open Tool <ArrowRight size={13} />
              </button>
            </div>
          </div>
        </div>
      )}
      {/* Category & Tool Assignment Manager Modal */}
      {profile?.is_admin && (
        <CategoryManagerModal
          isOpen={categoryModalOpen}
          onClose={() => setCategoryModalOpen(false)}
        />
      )}
    </div>
  );
};

const styles = {
  container: {
    minHeight: '100vh',
    width: '100%',
    backgroundColor: 'var(--bg)',
    fontFamily: 'var(--font-family)',
    position: 'relative',
    overflowX: 'hidden',
    display: 'flex',
    flexDirection: 'column'
  },
  navbar: {
    position: 'sticky',
    top: 0,
    zIndex: 40,
    display: 'flex',
    justifyContent: 'space-between',
    alignItems: 'center',
    padding: '12px 28px',
    borderBottom: '1px solid var(--line)',
    gap: '12px',
    flexWrap: 'wrap'
  },
  logo: {
    display: 'flex',
    alignItems: 'center',
    gap: '12px'
  },
  logoMark: {
    width: '36px',
    height: '36px',
    borderRadius: '10px',
    display: 'flex',
    alignItems: 'center',
    justifyContent: 'center',
    fontWeight: 800,
    fontSize: '14px',
    letterSpacing: '-0.3px'
  },
  logoText: {
    fontSize: '16px',
    fontWeight: 800,
    letterSpacing: '-0.3px',
    color: 'var(--ink)',
    lineHeight: 1.2
  },
  logoSub: {
    fontSize: '11px',
    fontWeight: 600,
    color: 'var(--muted)'
  },
  vaultPill: {
    display: 'inline-flex',
    alignItems: 'center',
    gap: '5px',
    fontSize: '11px',
    fontWeight: 700,
    color: 'var(--success-ink)',
    background: 'var(--success-soft)',
    border: '1px solid rgba(16, 185, 129, 0.28)',
    padding: '5px 10px',
    borderRadius: '999px'
  },
  userPill: {
    fontSize: '12px',
    fontWeight: 600,
    color: 'var(--muted)',
    padding: '6px 11px',
    borderRadius: '9px',
    border: '1px solid var(--line)',
    background: 'var(--panel)',
    maxWidth: '220px',
    overflow: 'hidden',
    textOverflow: 'ellipsis',
    whiteSpace: 'nowrap'
  },
  recentRow: {
    display: 'flex',
    alignItems: 'center',
    gap: '8px',
    flexWrap: 'wrap',
    flex: '1 1 320px'
  },
  recentLabel: {
    display: 'inline-flex',
    alignItems: 'center',
    gap: '5px',
    fontSize: '12px',
    fontWeight: 600,
    color: 'var(--muted)'
  },
  navBtn: {
    display: 'inline-flex',
    alignItems: 'center',
    gap: '6px',
    padding: '7px 12px',
    borderRadius: '9px',
    fontSize: '12px',
    fontWeight: 600
  },
  main: {
    flex: 1,
    display: 'flex',
    flexDirection: 'column',
    alignItems: 'center',
    padding: '18px 28px 48px',
    zIndex: 1,
    maxWidth: '1440px',
    width: '100%',
    margin: '0 auto'
  },
  toolbar: {
    width: '100%',
    marginBottom: '18px'
  },
  toolbarTop: {
    display: 'flex',
    alignItems: 'center',
    gap: '14px',
    flexWrap: 'wrap',
    marginBottom: '12px'
  },
  pageTitle: {
    margin: 0,
    fontSize: '22px',
    fontWeight: 800,
    letterSpacing: '-0.02em'
  },
  searchWrap: {
    position: 'relative',
    minWidth: '260px',
    flex: '0 1 400px'
  },
  searchIcon: {
    position: 'absolute',
    left: '12px',
    top: '50%',
    transform: 'translateY(-50%)',
    color: 'var(--muted)',
    pointerEvents: 'none'
  },
  searchInput: {
    width: '100%',
    padding: '10px 34px 10px 36px',
    borderRadius: '10px',
    border: '1px solid var(--line)',
    background: 'var(--panel)',
    color: 'var(--ink)',
    fontSize: '14px'
  },
  searchClearBtn: {
    position: 'absolute',
    right: '8px',
    top: '50%',
    transform: 'translateY(-50%)',
    background: 'transparent',
    border: 'none',
    color: 'var(--muted)',
    padding: '4px',
    display: 'flex',
    alignItems: 'center',
    boxShadow: 'none'
  },
  categoryRow: {
    display: 'flex',
    gap: '8px',
    flexWrap: 'wrap'
  },
  catChip: {
    display: 'inline-flex',
    alignItems: 'center',
    gap: '7px',
    padding: '6px 12px',
    borderRadius: '999px',
    border: '1px solid var(--line)',
    fontSize: '12px',
    fontWeight: 600,
    cursor: 'pointer'
  },
  catCount: {
    fontSize: '11px',
    fontWeight: 700,
    padding: '1px 7px',
    borderRadius: '999px'
  },
  emptyBox: {
    width: '100%',
    background: 'var(--panel)',
    border: '1px dashed var(--line)',
    borderRadius: '16px',
    padding: '48px 24px',
    textAlign: 'center'
  }
};

export default LandingPage;
