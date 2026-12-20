import { Sun, Moon } from 'lucide-react';
import { useTheme } from '../context/ThemeContext';

const ThemeToggle = ({ style, compact = false }) => {
  const { isDark, toggleTheme } = useTheme();

  return (
    <button
      type="button"
      onClick={toggleTheme}
      className="secondary"
      style={{
        height: compact ? '32px' : '34px',
        padding: compact ? '0 8px' : '0 12px',
        borderRadius: '9px',
        border: '1px solid var(--line)',
        background: isDark ? 'rgba(56, 189, 248, 0.12)' : 'var(--panel)',
        color: 'var(--ink)',
        cursor: 'pointer',
        display: 'inline-flex',
        alignItems: 'center',
        justifyContent: 'center',
        gap: '6px',
        fontSize: '12px',
        fontWeight: 600,
        boxShadow: 'none',
        flexShrink: 0,
        ...style
      }}
      aria-label={isDark ? 'Switch to light theme' : 'Switch to dark theme'}
      title={isDark ? 'Switch to light mode' : 'Switch to dark mode'}
    >
      {isDark ? (
        <Sun size={15} color="var(--accent-glow, #38bdf8)" />
      ) : (
        <Moon size={15} color="var(--muted)" />
      )}
      {!compact && <span>{isDark ? 'Light' : 'Dark'}</span>}
    </button>
  );
};

export default ThemeToggle;
