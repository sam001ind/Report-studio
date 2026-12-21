import { useCallback, useEffect, useMemo, useState } from 'react';
import {
  Activity,
  AlertTriangle,
  ChevronLeft,
  ChevronRight,
  Download,
  History,
  RefreshCw,
  Search,
  X,
  Filter
} from 'lucide-react';
import { supabase } from '../../supabaseClient';
import { formatActivityAction, ACTIVITY_ACTION_LABELS } from '../../utils/activityLog';
import { toast, confirmDialog } from '../ui/feedback';

const PAGE_SIZE = 50;
const EXPORT_LIMIT = 5000;
const MIGRATION_FILE = 'supabase/migrations/20261221000000_activity_log.sql';

const CATEGORY_OPTIONS = [
  { value: '', label: 'All categories' },
  { value: 'security', label: 'Sign-in & security' },
  { value: 'navigation', label: 'Tool usage' },
  { value: 'upload', label: 'File uploads' },
  { value: 'export', label: 'Exports & downloads' },
  { value: 'admin', label: 'Admin actions' },
  { value: 'access', label: 'Access changes (database)' },
  { value: 'data', label: 'Data changes (database)' },
  { value: 'settings', label: 'Settings' }
];

const SEVERITY_TONE = { info: '', warning: 'ui-pill--amber', critical: 'ui-pill--red' };
const SOURCE_LABEL = { app: 'App', db: 'Database', system: 'System' };

const EMPTY_FILTERS = {
  actorEmail: '',
  category: '',
  action: '',
  toolKey: '',
  severity: '',
  from: '',
  to: '',
  search: ''
};

const isMissingTableError = (err) => {
  const msg = String(err?.message || '');
  return (
    err?.code === '42P01' ||
    err?.code === 'PGRST205' ||
    err?.code === 'PGRST202' ||
    /does not exist|could not find/i.test(msg)
  );
};

const formatWhen = (iso) => {
  if (!iso) return '';
  const d = new Date(iso);
  return d.toLocaleString(undefined, {
    day: '2-digit',
    month: 'short',
    year: 'numeric',
    hour: '2-digit',
    minute: '2-digit'
  });
};

const relativeTime = (iso) => {
  const diff = Date.now() - new Date(iso).getTime();
  const mins = Math.round(diff / 60000);
  if (mins < 1) return 'just now';
  if (mins < 60) return `${mins} min ago`;
  const hrs = Math.round(mins / 60);
  if (hrs < 24) return `${hrs} h ago`;
  const days = Math.round(hrs / 24);
  return `${days} d ago`;
};

const describeRow = (row, toolTitles) => {
  const d = row.detail || {};
  if (row.source === 'db') {
    const n = d.rows ?? '';
    const sample = Array.isArray(d.sample) && d.sample.filter(Boolean).length
      ? `: ${d.sample.filter(Boolean).slice(0, 3).join(', ')}${d.sample.length > 3 ? '…' : ''}`
      : '';
    const changed = Array.isArray(d.changed_columns) && d.changed_columns.length
      ? ` (changed ${d.changed_columns.slice(0, 4).join(', ')})`
      : '';
    return `${n} row${n === 1 ? '' : 's'} in ${row.target}${sample}${changed}`;
  }
  if (row.action === 'tool_open' || row.action === 'access_denied') {
    return toolTitles[row.tool_key] || row.tool_key || row.target || '';
  }
  if (row.action === 'file_upload') {
    const files = Array.isArray(d.files) ? d.files : [];
    const totalKb = files.reduce((sum, f) => sum + (Number(f.size) || 0), 0) / 1024;
    return `${row.target || ''}${totalKb ? ` (${totalKb >= 1024 ? `${(totalKb / 1024).toFixed(1)} MB` : `${Math.round(totalKb)} KB`})` : ''}`;
  }
  if (row.target) return row.target;
  return d.message || '';
};

const toDayStartIso = (dateStr) => (dateStr ? new Date(`${dateStr}T00:00:00`).toISOString() : null);
const toDayEndIso = (dateStr) => (dateStr ? new Date(`${dateStr}T23:59:59.999`).toISOString() : null);

const applyFilters = (query, f) => {
  let q = query;
  if (f.actorEmail) q = q.eq('actor_email', f.actorEmail.trim().toLowerCase());
  if (f.category) q = q.eq('category', f.category);
  if (f.action) q = q.eq('action', f.action);
  if (f.toolKey) q = q.eq('tool_key', f.toolKey);
  if (f.severity) q = q.eq('severity', f.severity);
  if (f.from) q = q.gte('occurred_at', toDayStartIso(f.from));
  if (f.to) q = q.lte('occurred_at', toDayEndIso(f.to));
  const term = f.search.trim().replace(/[,()%*\\]/g, ' ').trim();
  if (term) {
    q = q.or(`target.ilike.%${term}%,actor_email.ilike.%${term}%,action.ilike.%${term}%`);
  }
  return q;
};

const ActivityDetailDrawer = ({ row, toolTitles, onClose, onFilterUser }) => {
  useEffect(() => {
    const onKey = (e) => {
      if (e.key === 'Escape') onClose();
    };
    window.addEventListener('keydown', onKey);
    return () => window.removeEventListener('keydown', onKey);
  }, [onClose]);

  const detail = row.detail || {};
  return (
    <>
      <div className="ui-modal-overlay" style={{ background: 'rgba(7,12,20,0.35)', backdropFilter: 'none' }} onMouseDown={onClose} />
      <aside className="ui-drawer" role="dialog" aria-modal="true" aria-labelledby="activity-detail-title">
        <div className="ui-drawer__header">
          <div>
            <h3 id="activity-detail-title" className="ui-modal__title" style={{ marginBottom: 2 }}>
              {formatActivityAction(row.action)}
            </h3>
            <div className="ui-muted ui-small">{formatWhen(row.occurred_at)} · {relativeTime(row.occurred_at)}</div>
          </div>
          <button type="button" className="ui-icon-btn" onClick={onClose} aria-label="Close details">
            <X size={16} />
          </button>
        </div>
        <div className="ui-drawer__body">
          <dl className="ui-dl">
            <dt>Who</dt>
            <dd>
              {row.actor_email || <span className="ui-muted">Not signed in</span>}
              {row.actor_email && row.actor_email !== 'service_role' && (
                <button
                  type="button"
                  className="ui-btn ui-btn--sm ui-btn--ghost"
                  style={{ marginLeft: 6 }}
                  onClick={() => onFilterUser(row.actor_email)}
                >
                  <Filter size={12} /> Only this user
                </button>
              )}
            </dd>
            <dt>Action</dt>
            <dd><span className="ui-mono">{row.action}</span></dd>
            <dt>Category</dt>
            <dd>{row.category}</dd>
            <dt>Severity</dt>
            <dd><span className={`ui-pill ${SEVERITY_TONE[row.severity] || ''}`}>{row.severity}</span></dd>
            <dt>Recorded by</dt>
            <dd>{SOURCE_LABEL[row.source] || row.source}</dd>
            {row.tool_key && (
              <>
                <dt>Tool</dt>
                <dd>{toolTitles[row.tool_key] || row.tool_key}</dd>
              </>
            )}
            {row.target && (
              <>
                <dt>Target</dt>
                <dd>{row.target}</dd>
              </>
            )}
            {row.session_id && (
              <>
                <dt>Session</dt>
                <dd className="ui-mono">{row.session_id}</dd>
              </>
            )}
          </dl>
          {Object.keys(detail).length > 0 && (
            <>
              <div className="ui-field" style={{ marginTop: 18, marginBottom: 6 }}>
                <span>Details</span>
              </div>
              <pre className="ui-code">{JSON.stringify(detail, null, 2)}</pre>
            </>
          )}
        </div>
      </aside>
    </>
  );
};

/**
 * Admin History tab: everything users did, with filters, paging, detail view
 * and Excel export. `presetFilters` lets other parts of the dashboard open it
 * filtered (e.g. "View history" on a staff row, or the Security tab).
 */
const ActivityHistoryPanel = ({ users = [], toolTitles = {}, presetFilters = null, showSummary = true, title = 'History Log' }) => {
  const [filters, setFilters] = useState(() => ({ ...EMPTY_FILTERS, ...(presetFilters || {}) }));
  const [searchDraft, setSearchDraft] = useState(presetFilters?.search || '');
  const [page, setPage] = useState(0);
  const [rows, setRows] = useState([]);
  const [total, setTotal] = useState(0);
  const [loading, setLoading] = useState(true);
  const [setupError, setSetupError] = useState('');
  const [loadError, setLoadError] = useState('');
  const [summary, setSummary] = useState(null);
  const [selected, setSelected] = useState(null);
  const [exporting, setExporting] = useState(false);
  const [refreshTick, setRefreshTick] = useState(0);

  // Apply new preset filters when the parent changes them (e.g. "View history" on another user)
  useEffect(() => {
    if (!presetFilters) return;
    setFilters({ ...EMPTY_FILTERS, ...presetFilters });
    setSearchDraft(presetFilters.search || '');
    setPage(0);
  }, [presetFilters]);

  // Debounce free-text search
  useEffect(() => {
    const t = window.setTimeout(() => {
      setFilters((prev) => (prev.search === searchDraft ? prev : { ...prev, search: searchDraft }));
      setPage(0);
    }, 350);
    return () => window.clearTimeout(t);
  }, [searchDraft]);

  useEffect(() => {
    let cancelled = false;
    const load = async () => {
      setLoading(true);
      setLoadError('');
      const fromIdx = page * PAGE_SIZE;
      const query = applyFilters(
        supabase.from('activity_log').select('*', { count: 'exact' }),
        filters
      )
        .order('occurred_at', { ascending: false })
        .order('id', { ascending: false })
        .range(fromIdx, fromIdx + PAGE_SIZE - 1);

      const { data, count, error } = await query;
      if (cancelled) return;
      if (error) {
        if (isMissingTableError(error)) setSetupError(error.message || 'activity_log table not found');
        else setLoadError(error.message || 'Could not load history');
        setRows([]);
        setTotal(0);
      } else {
        setSetupError('');
        setRows(Array.isArray(data) ? data : []);
        setTotal(count || 0);
      }
      setLoading(false);
    };
    load();
    return () => {
      cancelled = true;
    };
  }, [filters, page, refreshTick]);

  useEffect(() => {
    if (!showSummary) return undefined;
    let cancelled = false;
    supabase.rpc('admin_activity_summary').then(({ data, error }) => {
      if (!cancelled && !error && data) setSummary(data);
    });
    return () => {
      cancelled = true;
    };
  }, [showSummary, refreshTick]);

  const updateFilter = useCallback((key, value) => {
    setFilters((prev) => ({ ...prev, [key]: value }));
    setPage(0);
  }, []);

  const clearFilters = () => {
    setFilters({ ...EMPTY_FILTERS });
    setSearchDraft('');
    setPage(0);
  };

  const activeFilterCount = Object.entries(filters).filter(([, v]) => Boolean(v)).length;

  const userOptions = useMemo(() => {
    const emails = new Set(users.map((u) => (u.email || '').trim().toLowerCase()).filter(Boolean));
    if (filters.actorEmail) emails.add(filters.actorEmail.toLowerCase());
    return Array.from(emails).sort();
  }, [users, filters.actorEmail]);

  const nameByEmail = useMemo(
    () => Object.fromEntries(users.map((u) => [(u.email || '').trim().toLowerCase(), u.full_name || ''])),
    [users]
  );

  const toolOptions = useMemo(
    () => Object.entries(toolTitles).sort((a, b) => a[1].localeCompare(b[1])),
    [toolTitles]
  );

  const actionOptions = useMemo(
    () => Object.keys(ACTIVITY_ACTION_LABELS).sort((a, b) => formatActivityAction(a).localeCompare(formatActivityAction(b))),
    []
  );

  const handleExport = async () => {
    setExporting(true);
    try {
      const { data, error } = await applyFilters(supabase.from('activity_log').select('*'), filters)
        .order('occurred_at', { ascending: false })
        .limit(EXPORT_LIMIT);
      if (error) throw error;
      const XLSX = await import('xlsx');
      const sheetRows = (data || []).map((r) => ({
        'Date & time': formatWhen(r.occurred_at),
        User: r.actor_email || '',
        Name: nameByEmail[(r.actor_email || '').toLowerCase()] || '',
        Action: formatActivityAction(r.action),
        'Action code': r.action,
        Category: r.category,
        Severity: r.severity,
        Tool: toolTitles[r.tool_key] || r.tool_key || '',
        Target: r.target || '',
        Summary: describeRow(r, toolTitles),
        'Recorded by': SOURCE_LABEL[r.source] || r.source,
        Session: r.session_id || '',
        Details: JSON.stringify(r.detail || {})
      }));
      const ws = XLSX.utils.json_to_sheet(sheetRows);
      ws['!cols'] = [{ wch: 20 }, { wch: 28 }, { wch: 20 }, { wch: 24 }, { wch: 20 }, { wch: 12 }, { wch: 10 }, { wch: 26 }, { wch: 30 }, { wch: 50 }, { wch: 12 }, { wch: 18 }, { wch: 60 }];
      const wb = XLSX.utils.book_new();
      XLSX.utils.book_append_sheet(wb, ws, 'History');
      XLSX.writeFile(wb, `OpsGrid_History_${new Date().toISOString().slice(0, 10)}.xlsx`);
      toast.success(
        `Exported ${sheetRows.length.toLocaleString()} entries${(data || []).length >= EXPORT_LIMIT ? ` (first ${EXPORT_LIMIT.toLocaleString()} — narrow the filters for more)` : ''}.`
      );
    } catch (err) {
      toast.error(`Export failed: ${err?.message || err}`);
    } finally {
      setExporting(false);
    }
  };

  const handleRetentionChange = async (days) => {
    const ok = await confirmDialog({
      title: 'Change log retention?',
      message: `Entries older than ${days} days will be deleted by the nightly clean-up. This cannot be undone for entries already removed.`,
      confirmLabel: `Keep ${days} days`,
      tone: 'primary'
    });
    if (!ok) return;
    const { error } = await supabase.rpc('admin_set_activity_retention', { p_days: days });
    if (error) toast.error(`Could not change retention: ${error.message}`);
    else {
      toast.success(`History is now kept for ${days} days.`);
      setRefreshTick((t) => t + 1);
    }
  };

  const pageCount = Math.max(1, Math.ceil(total / PAGE_SIZE));
  const showingFrom = total === 0 ? 0 : page * PAGE_SIZE + 1;
  const showingTo = Math.min(total, (page + 1) * PAGE_SIZE);

  if (setupError) {
    return (
      <div className="ui-banner ui-banner--warning">
        <AlertTriangle size={18} />
        <div className="ui-banner__body">
          <strong>History log is not set up in Supabase yet.</strong> Run <code>{MIGRATION_FILE}</code> in the Supabase SQL
          Editor, then press Refresh.
          <div className="ui-small" style={{ opacity: 0.85, marginTop: 3 }}>Detail: {setupError}</div>
        </div>
        <button type="button" className="ui-btn ui-btn--sm" onClick={() => setRefreshTick((t) => t + 1)}>
          <RefreshCw size={13} /> Refresh
        </button>
      </div>
    );
  }

  return (
    <>
      {showSummary && summary && (
        <div className="ui-stat-grid">
          <div className="ui-stat">
            <div className="ui-stat__label">Actions today</div>
            <div className="ui-stat__value">{Number(summary.actions_today || 0).toLocaleString()}</div>
          </div>
          <button type="button" className="ui-stat" onClick={() => updateFilter('category', 'navigation')} title="Show tool usage">
            <div className="ui-stat__label">Active users today</div>
            <div className="ui-stat__value">{Number(summary.active_users_today || 0).toLocaleString()}</div>
          </button>
          <button type="button" className="ui-stat" onClick={() => updateFilter('category', 'export')} title="Show exports">
            <div className="ui-stat__label">Exports, last 7 days</div>
            <div className="ui-stat__value">{Number(summary.exports_week || 0).toLocaleString()}</div>
          </button>
          <button type="button" className="ui-stat" onClick={() => updateFilter('severity', 'warning')} title="Show warnings">
            <div className="ui-stat__label">Warnings, last 7 days</div>
            <div className="ui-stat__value" style={{ color: summary.warnings_week ? 'var(--warning-ink)' : undefined }}>
              {Number(summary.warnings_week || 0).toLocaleString()}
            </div>
          </button>
          <div className="ui-stat">
            <div className="ui-stat__label">Most used this week</div>
            <div style={{ marginTop: 6, display: 'flex', flexDirection: 'column', gap: 3 }}>
              {(summary.top_tools_week || []).slice(0, 3).map((t) => (
                <button
                  key={t.tool_key}
                  type="button"
                  className="ui-btn ui-btn--ghost ui-btn--sm"
                  style={{ justifyContent: 'space-between', padding: '2px 4px' }}
                  onClick={() => updateFilter('toolKey', t.tool_key)}
                >
                  <span style={{ overflow: 'hidden', textOverflow: 'ellipsis' }}>{toolTitles[t.tool_key] || t.tool_key}</span>
                  <span className="ui-muted">{t.count}</span>
                </button>
              ))}
              {(!summary.top_tools_week || summary.top_tools_week.length === 0) && <span className="ui-muted ui-small">No tool usage yet</span>}
            </div>
          </div>
        </div>
      )}

      <div className="ui-card">
        <div className="ui-card__header">
          <div>
            <h2 className="ui-card__title" style={{ display: 'flex', alignItems: 'center', gap: 8 }}>
              <History size={17} /> {title}
            </h2>
            <p className="ui-card__subtitle">
              {loading ? 'Loading…' : `${total.toLocaleString()} matching ${total === 1 ? 'entry' : 'entries'}`}
              {summary?.retention_days ? ` · kept for ${summary.retention_days} days` : ''}
            </p>
          </div>
          <div className="ui-row">
            <div className="ui-search" style={{ minWidth: 220 }}>
              <Search size={14} />
              <input
                className="ui-input"
                type="search"
                value={searchDraft}
                onChange={(e) => setSearchDraft(e.target.value)}
                placeholder="Search file, user or action…"
                aria-label="Search history"
              />
            </div>
            <button type="button" className="ui-btn" onClick={() => setRefreshTick((t) => t + 1)} disabled={loading}>
              <RefreshCw size={14} className={loading ? 'spin' : undefined} /> Refresh
            </button>
            <button type="button" className="ui-btn" onClick={handleExport} disabled={exporting || total === 0}>
              <Download size={14} /> {exporting ? 'Exporting…' : 'Export to Excel'}
            </button>
          </div>
        </div>

        <div className="ui-filters">
          <label className="ui-field">
            <span>User</span>
            <select className="ui-select" value={filters.actorEmail} onChange={(e) => updateFilter('actorEmail', e.target.value)}>
              <option value="">Everyone</option>
              {userOptions.map((email) => (
                <option key={email} value={email}>
                  {nameByEmail[email] ? `${nameByEmail[email]} (${email})` : email}
                </option>
              ))}
            </select>
          </label>
          <label className="ui-field">
            <span>Category</span>
            <select className="ui-select" value={filters.category} onChange={(e) => updateFilter('category', e.target.value)}>
              {CATEGORY_OPTIONS.map((o) => (
                <option key={o.value} value={o.value}>{o.label}</option>
              ))}
            </select>
          </label>
          <label className="ui-field">
            <span>Action</span>
            <select className="ui-select" value={filters.action} onChange={(e) => updateFilter('action', e.target.value)}>
              <option value="">All actions</option>
              {actionOptions.map((a) => (
                <option key={a} value={a}>{formatActivityAction(a)}</option>
              ))}
            </select>
          </label>
          <label className="ui-field">
            <span>Tool</span>
            <select className="ui-select" value={filters.toolKey} onChange={(e) => updateFilter('toolKey', e.target.value)}>
              <option value="">All tools</option>
              <option value="admin">Admin panel</option>
              {toolOptions.map(([key, label]) => (
                <option key={key} value={key}>{label}</option>
              ))}
            </select>
          </label>
          <label className="ui-field">
            <span>Severity</span>
            <select className="ui-select" value={filters.severity} onChange={(e) => updateFilter('severity', e.target.value)}>
              <option value="">Any</option>
              <option value="info">Info</option>
              <option value="warning">Warning</option>
              <option value="critical">Critical</option>
            </select>
          </label>
          <label className="ui-field">
            <span>From</span>
            <input className="ui-input" type="date" value={filters.from} max={filters.to || undefined} onChange={(e) => updateFilter('from', e.target.value)} />
          </label>
          <label className="ui-field">
            <span>To</span>
            <input className="ui-input" type="date" value={filters.to} min={filters.from || undefined} onChange={(e) => updateFilter('to', e.target.value)} />
          </label>
        </div>

        {activeFilterCount > 0 && (
          <div className="ui-row" style={{ marginBottom: 12 }}>
            <span className="ui-muted ui-small">{activeFilterCount} filter{activeFilterCount === 1 ? '' : 's'} applied</span>
            <button type="button" className="ui-btn ui-btn--sm ui-btn--ghost" onClick={clearFilters}>
              <X size={12} /> Clear filters
            </button>
          </div>
        )}

        {loadError && (
          <div className="ui-banner ui-banner--error">
            <AlertTriangle size={16} />
            <div className="ui-banner__body">Could not load history: {loadError}</div>
          </div>
        )}

        <div className="ui-table-wrap ui-table-wrap--tall">
          <table className="ui-table">
            <thead>
              <tr>
                <th>When</th>
                <th>User</th>
                <th>Action</th>
                <th>Details</th>
                <th>Tool</th>
                <th>Severity</th>
              </tr>
            </thead>
            <tbody>
              {loading && rows.length === 0 ? (
                Array.from({ length: 6 }).map((_, i) => (
                  <tr key={`sk-${i}`}>
                    {Array.from({ length: 6 }).map((__, j) => (
                      <td key={j}><span className="ui-skeleton" style={{ height: 12, width: j === 3 ? '80%' : '60%' }} /></td>
                    ))}
                  </tr>
                ))
              ) : rows.length === 0 ? (
                <tr>
                  <td colSpan={6} className="ui-table__empty">
                    <div className="ui-empty">
                      <Activity size={28} />
                      <div className="ui-empty__title">No activity found</div>
                      <div>{activeFilterCount ? 'Try clearing some filters.' : 'Actions will appear here as people use the portal.'}</div>
                    </div>
                  </td>
                </tr>
              ) : (
                rows.map((r) => {
                  const email = (r.actor_email || '').toLowerCase();
                  return (
                    <tr
                      key={r.id}
                      className="is-clickable"
                      tabIndex={0}
                      onClick={() => setSelected(r)}
                      onKeyDown={(e) => {
                        if (e.key === 'Enter' || e.key === ' ') {
                          e.preventDefault();
                          setSelected(r);
                        }
                      }}
                    >
                      <td style={{ whiteSpace: 'nowrap' }}>
                        <div className="ui-small">{formatWhen(r.occurred_at)}</div>
                        <div className="ui-muted" style={{ fontSize: 11 }}>{relativeTime(r.occurred_at)}</div>
                      </td>
                      <td style={{ maxWidth: 220 }}>
                        <div className="ui-strong" style={{ overflow: 'hidden', textOverflow: 'ellipsis' }}>
                          {nameByEmail[email] || email || <span className="ui-muted">Not signed in</span>}
                        </div>
                        {nameByEmail[email] && <div className="ui-muted ui-small">{email}</div>}
                      </td>
                      <td style={{ whiteSpace: 'nowrap' }}>
                        <span className="ui-strong">{formatActivityAction(r.action)}</span>
                        {r.source === 'db' && <span className="ui-pill ui-pill--indigo" style={{ marginLeft: 6 }}>DB</span>}
                      </td>
                      <td className="ui-small" style={{ maxWidth: 420, overflow: 'hidden', textOverflow: 'ellipsis', whiteSpace: 'nowrap' }} title={describeRow(r, toolTitles)}>
                        {describeRow(r, toolTitles) || <span className="ui-muted">-</span>}
                      </td>
                      <td className="ui-small" style={{ whiteSpace: 'nowrap' }}>
                        {r.tool_key ? (r.tool_key === 'admin' ? 'Admin panel' : toolTitles[r.tool_key] || r.tool_key) : <span className="ui-muted">-</span>}
                      </td>
                      <td>
                        <span className={`ui-pill ${SEVERITY_TONE[r.severity] || ''}`}>{r.severity}</span>
                      </td>
                    </tr>
                  );
                })
              )}
            </tbody>
          </table>
        </div>

        <div className="ui-pagination">
          <span>
            {total > 0 ? `Showing ${showingFrom.toLocaleString()}–${showingTo.toLocaleString()} of ${total.toLocaleString()}` : ''}
          </span>
          <div className="ui-row">
            {showSummary && summary?.retention_days && (
              <label className="ui-row ui-small" style={{ marginRight: 8 }}>
                Keep history for
                <select
                  className="ui-select"
                  style={{ width: 'auto', padding: '4px 8px' }}
                  value={summary.retention_days}
                  onChange={(e) => handleRetentionChange(Number(e.target.value))}
                >
                  {[90, 180, 365, 730, 1095].map((d) => (
                    <option key={d} value={d}>{d >= 365 ? `${d / 365} year${d > 365 ? 's' : ''}` : `${d} days`}</option>
                  ))}
                  {![90, 180, 365, 730, 1095].includes(summary.retention_days) && (
                    <option value={summary.retention_days}>{summary.retention_days} days</option>
                  )}
                </select>
              </label>
            )}
            <button type="button" className="ui-btn ui-btn--sm" disabled={page === 0 || loading} onClick={() => setPage((p) => Math.max(0, p - 1))}>
              <ChevronLeft size={14} /> Newer
            </button>
            <span>Page {page + 1} of {pageCount}</span>
            <button type="button" className="ui-btn ui-btn--sm" disabled={page + 1 >= pageCount || loading} onClick={() => setPage((p) => p + 1)}>
              Older <ChevronRight size={14} />
            </button>
          </div>
        </div>
      </div>

      {selected && (
        <ActivityDetailDrawer
          row={selected}
          toolTitles={toolTitles}
          onClose={() => setSelected(null)}
          onFilterUser={(email) => {
            setSelected(null);
            updateFilter('actorEmail', email);
          }}
        />
      )}
    </>
  );
};

export default ActivityHistoryPanel;
