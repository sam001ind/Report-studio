import { useEffect, useId, useRef, useState } from 'react';
import { ChevronDown } from 'lucide-react';

/**
 * A button that opens a short list of actions, for headers that would
 * otherwise carry a long row of buttons.
 *
 * items: [{ label, hint, icon, onSelect, disabled, danger, title }], with
 * `null`/`false` entries skipped and `{ heading: 'Text' }` for a group title.
 */
const ActionMenu = ({ label, icon: Icon, items, primary = false, title, disabled = false }) => {
  const [open, setOpen] = useState(false);
  const rootRef = useRef(null);
  const buttonRef = useRef(null);
  const menuId = useId();
  const entries = items.filter(Boolean);

  useEffect(() => {
    if (!open) return undefined;
    rootRef.current?.querySelector('[role="menuitem"]:not(:disabled)')?.focus();
    const closeOutside = (e) => {
      if (!rootRef.current?.contains(e.target)) setOpen(false);
    };
    document.addEventListener('pointerdown', closeOutside);
    return () => document.removeEventListener('pointerdown', closeOutside);
  }, [open]);

  const close = () => {
    setOpen(false);
    buttonRef.current?.focus();
  };

  const onMenuKeyDown = (e) => {
    if (e.key === 'Escape') {
      e.stopPropagation();
      close();
      return;
    }
    if (!['ArrowDown', 'ArrowUp', 'Home', 'End'].includes(e.key)) return;
    e.preventDefault();
    const options = [...rootRef.current.querySelectorAll('[role="menuitem"]:not(:disabled)')];
    const at = options.indexOf(document.activeElement);
    const next =
      e.key === 'Home' ? 0
        : e.key === 'End' ? options.length - 1
          : (at + (e.key === 'ArrowDown' ? 1 : -1) + options.length) % options.length;
    options[next]?.focus();
  };

  return (
    <div
      ref={rootRef}
      className="og-menu"
      onBlur={(e) => {
        if (e.relatedTarget && !rootRef.current?.contains(e.relatedTarget)) setOpen(false);
      }}
    >
      <button
        ref={buttonRef}
        type="button"
        className={`og-menu-button ${primary ? 'primary' : 'secondary'}`}
        aria-haspopup="menu"
        aria-expanded={open}
        aria-controls={open ? menuId : undefined}
        title={title}
        disabled={disabled}
        onClick={() => setOpen((v) => !v)}
      >
        {Icon && <Icon size={14} aria-hidden="true" />}
        <span>{label}</span>
        <ChevronDown size={13} aria-hidden="true" />
      </button>

      {open && (
        <div id={menuId} role="menu" aria-label={label} className="og-menu-list" onKeyDown={onMenuKeyDown}>
          {entries.map((item) =>
            item.heading ? (
              <div key={`h-${item.heading}`} className="og-menu-heading" role="presentation">{item.heading}</div>
            ) : (
              <button
                key={item.label}
                type="button"
                role="menuitem"
                className={`og-menu-item${item.danger ? ' is-danger' : ''}`}
                disabled={item.disabled}
                title={item.title}
                onClick={() => {
                  close();
                  item.onSelect();
                }}
              >
                {item.icon && <item.icon size={15} aria-hidden="true" />}
                <span className="og-menu-text">
                  <span>{item.label}</span>
                  {item.hint && <small>{item.hint}</small>}
                </span>
              </button>
            )
          )}
        </div>
      )}
    </div>
  );
};

export default ActionMenu;
