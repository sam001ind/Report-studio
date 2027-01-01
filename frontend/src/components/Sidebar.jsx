import { useState } from 'react';
import { Link } from 'react-router-dom';
import {
  ArrowLeft,
  FolderOpen,
  FileSpreadsheet,
  LayoutTemplate,
  PanelLeftClose,
  PanelLeftOpen
} from 'lucide-react';
import ThemeToggle from './ThemeToggle';
import { ToolSwitcherButton } from './ToolSwitcher';

const Sidebar = ({ activePage, setActivePage, stats }) => {
  const [isOpen, setIsOpen] = useState(true);

  const navItems = [
    { key: 'library', label: 'My Library', icon: FolderOpen },
    { key: 'config', label: 'Report Config', icon: FileSpreadsheet },
    { key: 'template', label: 'Template Studio', icon: LayoutTemplate }
  ];

  return (
    <aside
      style={{
        ...styles.sidebar,
        width: isOpen ? '252px' : '74px',
        padding: isOpen ? '20px 16px' : '20px 10px'
      }}
    >
      <div
        style={{
          display: 'flex',
          justifyContent: isOpen ? 'space-between' : 'center',
          alignItems: 'center',
          marginBottom: '20px',
          gap: '8px'
        }}
      >
        {isOpen && (
          <Link to="/" className="og-back-btn" style={{ padding: '5px 10px', fontSize: '12px' }}>
            <ArrowLeft size={13} /> Portal
          </Link>
        )}
        <button
          type="button"
          onClick={() => setIsOpen(!isOpen)}
          style={styles.toggleBtn}
          aria-label={isOpen ? 'Collapse sidebar' : 'Expand sidebar'}
          title={isOpen ? 'Collapse sidebar' : 'Expand sidebar'}
        >
          {isOpen ? <PanelLeftClose size={17} /> : <PanelLeftOpen size={17} />}
        </button>
      </div>

      <div style={{ ...styles.brand, justifyContent: isOpen ? 'flex-start' : 'center' }}>
        <div className="og-brand-mark" style={styles.brandMark}>OG</div>
        {isOpen && (
          <div style={{ minWidth: 0 }}>
            <h1 style={styles.brandTitle}>OpsGrid Studio</h1>
            <p style={styles.brandSub}>Template &amp; Report Builder</p>
          </div>
        )}
      </div>

      <nav style={styles.navMenu} aria-label="Studio navigation">
        {navItems.map(({ key, label, icon: Icon }) => {
          const active = activePage === key;
          return (
            <button
              key={key}
              type="button"
              onClick={() => setActivePage(key)}
              title={!isOpen ? label : undefined}
              aria-current={active ? 'page' : undefined}
              style={{
                ...styles.navBtnBase,
                ...(active ? styles.navBtnActive : {}),
                justifyContent: isOpen ? 'flex-start' : 'center',
                padding: isOpen ? '10px 12px' : '10px 0'
              }}
            >
              <Icon size={17} style={{ flexShrink: 0 }} />
              {isOpen && <span>{label}</span>}
            </button>
          );
        })}
      </nav>

      <section style={{ ...styles.panel, padding: isOpen ? '14px' : '12px 6px' }}>
        {isOpen ? (
          <>
            <div style={styles.panelTitle}>Active Dataset</div>
            <div style={styles.miniStats}>
              <div style={styles.statCol}>
                <strong style={styles.statStr}>{Number(stats.rows || 0).toLocaleString()}</strong>
                <span style={styles.statSpan}>Rows</span>
              </div>
              <div style={styles.statCol}>
                <strong style={styles.statStr}>{Number(stats.cols || 0).toLocaleString()}</strong>
                <span style={styles.statSpan}>Columns</span>
              </div>
            </div>
          </>
        ) : (
          <div style={{ textAlign: 'center' }} title={`${stats.rows} rows, ${stats.cols} columns`}>
            <strong style={{ fontSize: '13px', color: 'var(--accent-glow, var(--accent))' }}>
              {stats.rows}
            </strong>
            <div style={{ fontSize: '10px', color: 'var(--muted)' }}>R</div>
          </div>
        )}
      </section>

      <div style={{ marginTop: '14px', paddingTop: '14px', borderTop: '1px solid var(--line)' }}>
        <div style={{ display: 'flex', flexDirection: 'column', alignItems: 'center', gap: '8px' }}>
          <ToolSwitcherButton compact={!isOpen} />
          <ThemeToggle
            compact={!isOpen}
            style={{ width: isOpen ? '100%' : 'auto', justifyContent: 'center' }}
          />
        </div>
      </div>
    </aside>
  );
};

const styles = {
  sidebar: {
    backgroundColor: 'var(--panel)',
    borderRight: '1px solid var(--line)',
    display: 'flex',
    flexDirection: 'column',
    zIndex: 10,
    flexShrink: 0,
    transition: 'width 0.22s ease, padding 0.22s ease'
  },
  toggleBtn: {
    background: 'transparent',
    border: '1px solid transparent',
    color: 'var(--muted)',
    cursor: 'pointer',
    padding: '6px',
    borderRadius: '8px',
    display: 'inline-flex',
    alignItems: 'center',
    justifyContent: 'center',
    boxShadow: 'none'
  },
  brand: {
    display: 'flex',
    alignItems: 'center',
    gap: '10px',
    marginBottom: '28px'
  },
  brandMark: {
    width: '36px',
    height: '36px',
    borderRadius: '10px',
    display: 'flex',
    alignItems: 'center',
    justifyContent: 'center',
    fontWeight: 800,
    fontSize: '14px',
    flexShrink: 0
  },
  brandTitle: {
    margin: 0,
    fontSize: '15px',
    fontWeight: 800,
    color: 'var(--ink)',
    lineHeight: 1.2
  },
  brandSub: {
    margin: '2px 0 0',
    fontSize: '11px',
    color: 'var(--muted)'
  },
  navMenu: {
    display: 'flex',
    flexDirection: 'column',
    gap: '6px',
    marginBottom: '24px'
  },
  navBtnBase: {
    backgroundColor: 'transparent',
    color: 'var(--ink)',
    borderRadius: '9px',
    fontWeight: 600,
    fontSize: '13px',
    border: '1px solid transparent',
    cursor: 'pointer',
    transition: 'background-color 0.15s ease, color 0.15s ease, border-color 0.15s ease',
    display: 'flex',
    alignItems: 'center',
    gap: '10px',
    boxShadow: 'none'
  },
  navBtnActive: {
    backgroundColor: 'var(--accent-soft)',
    color: 'var(--accent-glow, var(--accent))',
    border: '1px solid var(--line)',
    fontWeight: 700
  },
  panel: {
    backgroundColor: 'var(--surface-subtle)',
    border: '1px solid var(--line)',
    borderRadius: '10px',
    marginTop: 'auto'
  },
  panelTitle: {
    fontSize: '10.5px',
    fontWeight: 700,
    color: 'var(--muted)',
    marginBottom: '10px',
    textTransform: 'uppercase',
    letterSpacing: '0.04em'
  },
  miniStats: {
    display: 'flex',
    gap: '14px'
  },
  statCol: {
    display: 'flex',
    flexDirection: 'column'
  },
  statStr: {
    fontSize: '20px',
    fontWeight: 800,
    color: 'var(--accent-glow, var(--accent))',
    fontVariantNumeric: 'tabular-nums'
  },
  statSpan: {
    fontSize: '11px',
    color: 'var(--muted)'
  }
};

export default Sidebar;
