import { Link } from 'react-router-dom';
import { ArrowLeft } from 'lucide-react';
import HeaderControls from './HeaderControls';

const ToolTopBar = ({
  title,
  subtitle,
  icon: IconComp,
  accent = 'var(--accent)',
  badge,
  backTo = '/',
  backLabel = 'Portal',
  actions,
  compact = false,
  maxWidth = '1460px',
  sticky = true,
  leftExtra
}) => {
  const iconSize = compact ? 16 : 18;
  const iconBoxSize = compact ? 30 : 34;

  return (
    <header
      className={`og-tool-topbar${compact ? ' og-tool-topbar-compact' : ''}`}
      style={{ position: sticky ? 'sticky' : 'relative' }}
    >
      <div
        className="og-tool-topbar-inner"
        style={{ maxWidth: maxWidth || 'none' }}
      >
        <div
          style={{
            display: 'flex',
            alignItems: 'center',
            gap: compact ? '10px' : '12px',
            minWidth: 0,
            flex: '1 1 280px'
          }}
        >
          <Link to={backTo} className="og-back-btn" aria-label={`Back to ${backLabel}`}>
            <ArrowLeft size={14} />
            <span>{backLabel}</span>
          </Link>

          <div
            aria-hidden="true"
            style={{
              width: '1px',
              height: compact ? '18px' : '24px',
              background: 'var(--line)',
              flexShrink: 0
            }}
          />

          {IconComp && (
            <div
              aria-hidden="true"
              style={{
                width: `${iconBoxSize}px`,
                height: `${iconBoxSize}px`,
                borderRadius: '9px',
                display: 'inline-flex',
                alignItems: 'center',
                justifyContent: 'center',
                background: 'var(--accent-soft)',
                color: accent,
                border: '1px solid var(--line)',
                flexShrink: 0
              }}
            >
              <IconComp size={iconSize} color={accent} />
            </div>
          )}

          <div style={{ minWidth: 0, flex: 1 }}>
            <div style={{ display: 'flex', alignItems: 'center', gap: '8px', flexWrap: 'wrap' }}>
              <h1
                style={{
                  margin: 0,
                  fontSize: compact ? '14.5px' : '16.5px',
                  fontWeight: 800,
                  letterSpacing: '-0.015em',
                  color: 'var(--ink)',
                  lineHeight: 1.25
                }}
              >
                {title}
              </h1>
              {badge && (
                <span
                  style={{
                    fontSize: '10.5px',
                    fontWeight: 700,
                    padding: '2px 8px',
                    borderRadius: '999px',
                    background: 'var(--accent-soft)',
                    color: 'var(--accent-glow, var(--accent))',
                    whiteSpace: 'nowrap'
                  }}
                >
                  {badge}
                </span>
              )}
              {leftExtra}
            </div>
            {!compact && subtitle && (
              <p
                style={{
                  margin: '2px 0 0 0',
                  fontSize: '12px',
                  color: 'var(--muted)',
                  lineHeight: 1.35,
                  overflow: 'hidden',
                  textOverflow: 'ellipsis',
                  whiteSpace: 'nowrap'
                }}
                title={typeof subtitle === 'string' ? subtitle : undefined}
              >
                {subtitle}
              </p>
            )}
          </div>
        </div>

        <div
          style={{
            display: 'flex',
            alignItems: 'center',
            gap: '8px',
            flexWrap: 'wrap',
            justifyContent: 'flex-end'
          }}
        >
          {actions}
          <HeaderControls compact={compact} />
        </div>
      </div>
    </header>
  );
};

export default ToolTopBar;
