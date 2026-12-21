/**
 * App-wide toasts and confirm dialog.
 *
 *   import { toast, confirmDialog } from '../components/ui/feedback';
 *   toast.success('Saved');                       // non-blocking notification
 *   if (!(await confirmDialog({ title, message, confirmLabel, tone: 'danger' }))) return;
 *
 * <FeedbackHost /> is mounted once in App. It also routes the legacy
 * window.alert() calls used across the tools into toasts, so old pages get the
 * new look without blocking the screen.
 */
import { useEffect, useRef, useState, useCallback } from 'react';
import { CheckCircle2, AlertTriangle, XCircle, Info, X } from 'lucide-react';

let pushToastImpl = null;
let openConfirmImpl = null;
const pendingToasts = [];

const ERROR_PATTERN = /\b(error|failed|failure|invalid|cannot|could not|unable|denied|not allowed|missing)\b/i;
const WARNING_PATTERN = /\b(warning|please|no data|no rows|no file|select|required|empty|not found)\b/i;
const SUCCESS_PATTERN = /\b(success|successfully|saved|copied|exported|downloaded|done|complete|completed|imported|updated|deleted|removed)\b/i;

const inferTone = (text) => {
  if (ERROR_PATTERN.test(text)) return 'error';
  if (SUCCESS_PATTERN.test(text)) return 'success';
  if (WARNING_PATTERN.test(text)) return 'warning';
  return 'info';
};

const pushToast = (tone, message, opts = {}) => {
  const item = {
    id: `t_${Date.now()}_${Math.random().toString(36).slice(2, 7)}`,
    tone,
    message: String(message ?? ''),
    title: opts.title || '',
    duration: opts.duration ?? (tone === 'error' ? 7000 : 4200)
  };
  if (pushToastImpl) pushToastImpl(item);
  else pendingToasts.push(item);
  return item.id;
};

export const toast = {
  success: (msg, opts) => pushToast('success', msg, opts),
  error: (msg, opts) => pushToast('error', msg, opts),
  warning: (msg, opts) => pushToast('warning', msg, opts),
  info: (msg, opts) => pushToast('info', msg, opts),
  auto: (msg, opts) => pushToast(inferTone(String(msg ?? '')), msg, opts)
};

/**
 * Promise-based replacement for window.confirm.
 * Falls back to the native dialog if the host is not mounted.
 */
export const confirmDialog = (options) => {
  const opts = typeof options === 'string' ? { message: options } : options || {};
  if (!openConfirmImpl) {
    return Promise.resolve(window.confirm(opts.message || opts.title || 'Are you sure?'));
  }
  return new Promise((resolve) => openConfirmImpl({ ...opts, resolve }));
};

const TONE_ICON = {
  success: CheckCircle2,
  error: XCircle,
  warning: AlertTriangle,
  info: Info
};

const ToastItem = ({ item, onClose }) => {
  const Icon = TONE_ICON[item.tone] || Info;
  useEffect(() => {
    if (!item.duration) return undefined;
    const t = window.setTimeout(() => onClose(item.id), item.duration);
    return () => window.clearTimeout(t);
  }, [item, onClose]);

  return (
    <div className={`ui-toast ui-toast--${item.tone}`} role={item.tone === 'error' ? 'alert' : 'status'}>
      <Icon size={18} className="ui-toast__icon" aria-hidden="true" />
      <div className="ui-toast__body">
        {item.title && <div className="ui-toast__title">{item.title}</div>}
        <div className="ui-toast__msg">{item.message}</div>
      </div>
      <button type="button" className="ui-icon-btn" onClick={() => onClose(item.id)} aria-label="Dismiss notification">
        <X size={14} />
      </button>
    </div>
  );
};

const ConfirmModal = ({ request, onDone }) => {
  const confirmRef = useRef(null);
  const {
    title = 'Are you sure?',
    message = '',
    confirmLabel = 'Confirm',
    cancelLabel = 'Cancel',
    tone = 'danger'
  } = request;

  useEffect(() => {
    confirmRef.current?.focus();
    const onKey = (e) => {
      if (e.key === 'Escape') {
        e.preventDefault();
        onDone(false);
      }
    };
    window.addEventListener('keydown', onKey);
    return () => window.removeEventListener('keydown', onKey);
  }, [onDone]);

  return (
    <div className="ui-modal-overlay" onMouseDown={() => onDone(false)}>
      <div
        className="ui-modal ui-modal--sm"
        role="alertdialog"
        aria-modal="true"
        aria-labelledby="ui-confirm-title"
        aria-describedby="ui-confirm-msg"
        onMouseDown={(e) => e.stopPropagation()}
      >
        <div className="ui-modal__body">
          <div className={`ui-confirm__icon ui-confirm__icon--${tone}`} aria-hidden="true">
            <AlertTriangle size={20} />
          </div>
          <div>
            <h3 id="ui-confirm-title" className="ui-modal__title">{title}</h3>
            {message && <p id="ui-confirm-msg" className="ui-modal__text">{message}</p>}
          </div>
        </div>
        <div className="ui-modal__footer">
          <button type="button" className="ui-btn" onClick={() => onDone(false)}>
            {cancelLabel}
          </button>
          <button
            type="button"
            ref={confirmRef}
            className={`ui-btn ${tone === 'danger' ? 'ui-btn--danger' : 'ui-btn--primary'}`}
            onClick={() => onDone(true)}
          >
            {confirmLabel}
          </button>
        </div>
      </div>
    </div>
  );
};

export const FeedbackHost = () => {
  const [toasts, setToasts] = useState([]);
  const [confirmQueue, setConfirmQueue] = useState([]);

  const closeToast = useCallback((id) => {
    setToasts((prev) => prev.filter((t) => t.id !== id));
  }, []);

  useEffect(() => {
    pushToastImpl = (item) => setToasts((prev) => [...prev.slice(-4), item]);
    openConfirmImpl = (req) => setConfirmQueue((prev) => [...prev, req]);
    if (pendingToasts.length) {
      const queued = pendingToasts.splice(0, pendingToasts.length);
      setToasts((prev) => [...prev, ...queued].slice(-5));
    }

    // Legacy alert() calls across the tools become non-blocking toasts.
    const nativeAlert = window.alert;
    window.alert = (msg) => {
      toast.auto(msg);
    };

    return () => {
      pushToastImpl = null;
      openConfirmImpl = null;
      window.alert = nativeAlert;
    };
  }, []);

  const activeConfirm = confirmQueue[0];
  const finishConfirm = useCallback(
    (result) => {
      setConfirmQueue((prev) => {
        if (prev[0]) prev[0].resolve(result);
        return prev.slice(1);
      });
    },
    []
  );

  return (
    <>
      <div className="ui-toast-stack" aria-live="polite">
        {toasts.map((t) => (
          <ToastItem key={t.id} item={t} onClose={closeToast} />
        ))}
      </div>
      {activeConfirm && <ConfirmModal request={activeConfirm} onDone={finishConfirm} />}
    </>
  );
};
