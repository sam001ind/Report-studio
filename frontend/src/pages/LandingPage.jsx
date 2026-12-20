import { useState, useMemo, useRef, useEffect } from 'react';
import { useNavigate } from 'react-router-dom';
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
import ThemeToggle from '../components/ThemeToggle';
import { TOOL_GUIDES } from '../data/toolGuides';
import {
  isToolAllowedForUser
} from '../data/toolCatalog';

const PINNED_TOOLS_KEY = 'opsgrid_pinned_tools_v1';
const RECENT_TOOLS_KEY = 'opsgrid_recent_tools_v1';

const readJsonArray = (key) => {
  try {
    const raw = window.localStorage.getItem(key);
    const parsed = raw ? JSON.parse(raw) : [];
    return Array.isArray(parsed) ? parsed.filter((x) => typeof x === 'string') : [];
  } catch {
    return [];
  }
};

const LandingPage = () => {
  const navigate = useNavigate();
  const { user, profile, permissions, vaultReady, signOut } = useAuth();
  const { categories, categoryMeta, tools: catalogTools } = useToolCatalog();
  const [activeGuideKey, setActiveGuideKey] = useState(null);
  const [searchQuery, setSearchQuery] = useState('');
  const [activeCategory, setActiveCategory] = useState('all');
  const [categoryModalOpen, setCategoryModalOpen] = useState(false);
  const [pinnedKeys, setPinnedKeys] = useState(() => readJsonArray(PINNED_TOOLS_KEY));
  const [recentKeys, setRecentKeys] = useState(() => readJsonArray(RECENT_TOOLS_KEY));
  const searchInputRef = useRef(null);

  const selectedGuide = activeGuideKey ? TOOL_GUIDES[activeGuideKey] : null;

  const togglePin = (toolKey, e) => {
    if (e) e.stopPropagation();
    setPinnedKeys((prev) => {
      const next = prev.includes(toolKey) ? prev.filter((k) => k !== toolKey) : [toolKey, ...prev];
      try {
        window.localStorage.setItem(PINNED_TOOLS_KEY, JSON.stringify(next));
      } catch {
        // ignore storage failures
      }
      return next;
    });
  };

  const openTool = (tool) => {
    setRecentKeys((prev) => {
      const next = [tool.key, ...prev.filter((k) => k !== tool.key)].slice(0, 4);
      try {
        window.localStorage.setItem(RECENT_TOOLS_KEY, JSON.stringify(next));
      } catch {
        // ignore storage failures
      }
      return next;
    });
    navigate(tool.route);
  };

  useEffect(() => {
    const onKeyDown = (e) => {
      if (e.key === 'Escape' && activeGuideKey) {
        e.preventDefault();
        setActiveGuideKey(null);
        return;
      }
      if (e.key === '/' && !['INPUT', 'TEXTAREA', 'SELECT'].includes(document.activeElement?.tagName)) {
        e.preventDefault();
        searchInputRef.current?.focus();
      } else if (e.key === 'Escape' && document.activeElement === searchInputRef.current) {
        setSearchQuery('');
        searchInputRef.current?.blur();
      }
    };
    window.addEventListener('keydown', onKeyDown);
    return () => window.removeEventListener('keydown', onKeyDown);
  }, [activeGuideKey]);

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

  const filteredTools = useMemo(() => {
    const q = searchQuery.trim().toLowerCase();
    return visibleTools.filter((tool) => {
      if (effectiveActiveCategory === 'pinned' && !pinnedKeys.includes(tool.key)) return false;
      if (effectiveActiveCategory !== 'all' && effectiveActiveCategory !== 'pinned' && tool.category !== effectiveActiveCategory) return false;
      if (!q) return true;
      return (
        tool.title.toLowerCase().includes(q) ||
        tool.description.toLowerCase().includes(q) ||
        tool.keywords.toLowerCase().includes(q) ||
        (categoryMeta[tool.category]?.label || '').toLowerCase().includes(q)
      );
    });
  }, [searchQuery, effectiveActiveCategory, visibleTools, categoryMeta, pinnedKeys]);

  return (
    <div style={styles.container}>
      {/* Ambient background glow (zero heavy filter paint) */}
      <div style={{
        position: 'fixed',
        top: '-18%',
        left: '-12%',
        width: '50vw',
        height: '50vw',
        borderRadius: '50%',
        background: 'radial-gradient(circle, rgba(13, 110, 138, 0.09) 0%, transparent 70%)',
        pointerEvents: 'none',
        zIndex: 0
      }} />
      <div style={{
        position: 'fixed',
        bottom: '-18%',
        right: '-12%',
        width: '50vw',
        height: '50vw',
        borderRadius: '50%',
        background: 'radial-gradient(circle, rgba(37, 99, 235, 0.08) 0%, transparent 70%)',
        pointerEvents: 'none',
        zIndex: 0
      }} />

      <nav style={styles.navbar} className="og-glass-nav">
        <div style={styles.logo}>
          <div style={styles.logoMark} className="og-brand-mark">OG</div>
          <div>
            <div style={styles.logoText}>OpsGrid Workbench</div>
            <div style={styles.logoSub}>
              {visibleTools.length} Operational Modules &bull; Encrypted Session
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
          <ThemeToggle />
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
        {/* Compact Command Hero & Filter Bar */}
        <section style={styles.heroBanner}>
          <div style={styles.heroTop}>
            <div>
              <span style={styles.heroEyebrow}>Unified Operations Suite</span>
              <h1 style={styles.heroTitle}>Command Center</h1>
              <p style={styles.heroSub}>
                Launch evaluation calculators, timetable schedulers, fee reconcilers, encrypted directories, and document utilities.
              </p>
            </div>
            <div style={styles.searchWrap}>
              <Search size={15} style={styles.searchIcon} />
              <input
                ref={searchInputRef}
                type="text"
                value={searchQuery}
                onChange={(e) => setSearchQuery(e.target.value)}
                placeholder="Quick search tools... (press /)"
                style={styles.searchInput}
                aria-label="Search modules"
              />
              {searchQuery && (
                <button
                  type="button"
                  onClick={() => setSearchQuery('')}
                  style={styles.searchClearBtn}
                  aria-label="Clear search"
                >
                  <X size={14} />
                </button>
              )}
            </div>
          </div>

          <div style={styles.categoryRow}>
            {categories.map((cat) => {
              const active = effectiveActiveCategory === cat.id;
              return (
                <button
                  key={cat.id}
                  type="button"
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

          {!searchQuery && effectiveActiveCategory === 'all' && recentTools.length > 0 && (
            <div style={styles.recentRow}>
              <span style={styles.recentLabel}>
                <Clock size={12} /> Recent:
              </span>
              {recentTools.map((rt) => {
                const RIcon = rt.icon;
                return (
                  <button
                    key={rt.key}
                    type="button"
                    onClick={() => openTool(rt)}
                    style={styles.recentChip}
                    title={`Open ${rt.title}`}
                  >
                    <RIcon size={12} />
                    <span>{rt.title}</span>
                  </button>
                );
              })}
            </div>
          )}
        </section>

        {/* Modules Grid */}
        {filteredTools.length === 0 ? (
          <div style={styles.emptyBox}>
            <Search size={28} color="var(--muted)" style={{ marginBottom: '10px' }} />
            <h3 style={{ margin: '0 0 6px 0', color: 'var(--ink)' }}>
              {visibleTools.length === 0 ? 'No Modules Assigned' : 'No matching modules'}
            </h3>
            <p style={{ margin: '0 0 14px 0', fontSize: '13px', color: 'var(--muted)' }}>
              {visibleTools.length === 0
                ? 'Your account does not currently have any tools assigned. Contact an administrator in the Admin Access & Security Dashboard.'
                : `No tools matched "${searchQuery}". Clear the filter to view all ${visibleTools.length} assigned modules.`}
            </p>
            {visibleTools.length > 0 && (
              <button
                type="button"
                onClick={() => { setSearchQuery(''); setActiveCategory('all'); }}
              >
                Show All Modules
              </button>
            )}
          </div>
        ) : (
          <section style={styles.features}>
            {filteredTools.map((tool) => {
              const cat = categoryMeta[tool.category];
              const accentColor = tool.accentOverride || cat?.accent || '#0d6e8a';
              const tintBg = tool.accentOverride ? `${tool.accentOverride}1a` : (cat?.tint || 'rgba(13, 110, 138, 0.12)');
              const IconComp = tool.icon;
              const SecondIconComp = tool.secondIcon;

              const isPinned = pinnedKeys.includes(tool.key);

              return (
                <div
                  key={tool.key}
                  className="og-tool-card"
                  role="button"
                  tabIndex={0}
                  style={{ '--card-accent': accentColor }}
                  onClick={() => openTool(tool)}
                  onKeyDown={(e) => {
                    if (e.key === 'Enter' || e.key === ' ') {
                      e.preventDefault();
                      openTool(tool);
                    }
                  }}
                >
                  {/* Top accent bar */}
                  <div style={{
                    position: 'absolute',
                    top: 0,
                    left: 0,
                    right: 0,
                    height: '3px',
                    background: accentColor,
                    opacity: 0.85
                  }} />

                  <div>
                    <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'flex-start', marginBottom: '14px', gap: '8px' }}>
                      <div style={{ display: 'flex', gap: '8px', alignItems: 'center' }}>
                        <div style={{ ...styles.featureIcon, backgroundColor: tintBg }}>
                          <IconComp size={21} color={accentColor} />
                        </div>
                        {SecondIconComp && (
                          <div style={{ ...styles.featureIcon, backgroundColor: 'var(--accent-soft)' }}>
                            <SecondIconComp size={20} color="var(--accent-glow, var(--accent))" />
                          </div>
                        )}
                      </div>
                      <div style={{ display: 'flex', alignItems: 'center', gap: '6px' }}>
                        <span style={{
                          fontSize: '10.5px',
                          fontWeight: 700,
                          padding: '3px 9px',
                          borderRadius: '999px',
                          backgroundColor: tintBg,
                          color: accentColor,
                          letterSpacing: '0.2px'
                        }}>
                          {cat?.label || 'Uncategorized'}
                        </span>
                        <button
                          type="button"
                          onClick={(e) => togglePin(tool.key, e)}
                          aria-label={isPinned ? `Unpin ${tool.title}` : `Pin ${tool.title}`}
                          title={isPinned ? 'Remove from pinned' : 'Pin tool for quick access'}
                          style={{
                            background: isPinned ? 'var(--warning-soft)' : 'transparent',
                            color: isPinned ? 'var(--warning-ink)' : 'var(--muted)',
                            border: `1px solid ${isPinned ? 'rgba(245, 158, 11, 0.35)' : 'transparent'}`,
                            borderRadius: '7px',
                            padding: '4px',
                            display: 'inline-flex',
                            alignItems: 'center',
                            justifyContent: 'center',
                            boxShadow: 'none'
                          }}
                        >
                          <Star size={13} fill={isPinned ? 'currentColor' : 'none'} />
                        </button>
                      </div>
                    </div>

                    <h3 style={styles.featureTitle}>{tool.title}</h3>
                    <p style={styles.featureText}>{tool.description}</p>
                  </div>

                  <div style={styles.cardFooter}>
                    <button
                      type="button"
                      style={styles.guideBtn}
                      onClick={(e) => {
                        e.stopPropagation();
                        setActiveGuideKey(tool.guideKey);
                      }}
                    >
                      <HelpCircle size={13} /> Logic &amp; Guide
                    </button>
                    <span className="og-card-arrow" style={{
                      display: 'inline-flex',
                      alignItems: 'center',
                      gap: '4px',
                      fontSize: '12px',
                      fontWeight: 700,
                      color: accentColor
                    }}>
                      Open <ArrowRight size={13} />
                    </span>
                  </div>
                </div>
              );
            })}
          </section>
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
    marginTop: '12px',
    paddingTop: '10px',
    borderTop: '1px dashed var(--line)'
  },
  recentLabel: {
    display: 'inline-flex',
    alignItems: 'center',
    gap: '5px',
    fontSize: '11px',
    fontWeight: 700,
    textTransform: 'uppercase',
    letterSpacing: '0.04em',
    color: 'var(--muted)'
  },
  recentChip: {
    display: 'inline-flex',
    alignItems: 'center',
    gap: '5px',
    padding: '4px 10px',
    borderRadius: '999px',
    border: '1px solid var(--line)',
    background: 'var(--panel)',
    color: 'var(--ink)',
    fontSize: '11.5px',
    fontWeight: 600,
    cursor: 'pointer',
    boxShadow: 'none'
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
    padding: '24px 28px 56px',
    zIndex: 1,
    maxWidth: '1440px',
    width: '100%',
    margin: '0 auto'
  },
  heroBanner: {
    width: '100%',
    background: 'var(--panel)',
    border: '1px solid var(--line)',
    borderRadius: '18px',
    padding: '22px 24px 18px',
    marginBottom: '22px',
    boxShadow: 'var(--shadow-sm)'
  },
  heroTop: {
    display: 'flex',
    justifyContent: 'space-between',
    alignItems: 'flex-end',
    gap: '20px',
    flexWrap: 'wrap',
    marginBottom: '16px'
  },
  heroEyebrow: {
    display: 'inline-block',
    fontSize: '11px',
    fontWeight: 700,
    textTransform: 'uppercase',
    letterSpacing: '0.6px',
    color: 'var(--accent-glow, var(--accent))',
    marginBottom: '4px'
  },
  heroTitle: {
    margin: '0 0 4px 0',
    fontSize: '24px',
    fontWeight: 800,
    color: 'var(--ink)',
    letterSpacing: '-0.025em'
  },
  heroSub: {
    margin: 0,
    fontSize: '13px',
    color: 'var(--muted)',
    maxWidth: '640px',
    lineHeight: 1.5
  },
  searchWrap: {
    position: 'relative',
    minWidth: '280px',
    flex: '0 1 360px'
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
    background: 'var(--surface-subtle)',
    color: 'var(--ink)',
    fontSize: '13px'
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
    flexWrap: 'wrap',
    paddingTop: '12px',
    borderTop: '1px solid var(--line)'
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
  features: {
    display: 'grid',
    gridTemplateColumns: 'repeat(auto-fill, minmax(305px, 1fr))',
    gap: '16px',
    width: '100%'
  },
  featureIcon: {
    width: '42px',
    height: '42px',
    borderRadius: '11px',
    display: 'flex',
    alignItems: 'center',
    justifyContent: 'center'
  },
  featureTitle: {
    fontSize: '15.5px',
    fontWeight: 700,
    margin: '0 0 6px 0',
    color: 'var(--ink)',
    letterSpacing: '-0.15px',
    lineHeight: 1.3
  },
  featureText: {
    fontSize: '12.5px',
    color: 'var(--muted)',
    lineHeight: 1.55,
    margin: 0
  },
  cardFooter: {
    marginTop: '16px',
    paddingTop: '12px',
    borderTop: '1px solid var(--line)',
    display: 'flex',
    justifyContent: 'space-between',
    alignItems: 'center'
  },
  guideBtn: {
    background: 'var(--surface-subtle)',
    border: '1px solid var(--line)',
    color: 'var(--ink)',
    fontSize: '11.5px',
    fontWeight: 600,
    padding: '5px 11px',
    borderRadius: '7px',
    display: 'inline-flex',
    alignItems: 'center',
    gap: '5px',
    cursor: 'pointer',
    boxShadow: 'none'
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
