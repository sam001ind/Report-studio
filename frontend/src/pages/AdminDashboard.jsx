import { useEffect, useState, useCallback, useMemo } from 'react';
import { useNavigate } from 'react-router-dom';
import {
  Shield,
  RefreshCw,
  UserPlus,
  Edit2,
  Trash2,
  Check,
  X,
  Search,
  CheckSquare,
  Square,
  ExternalLink,
  AlertTriangle,
  Sliders,
  Tags
} from 'lucide-react';
import { useAuth } from '../context/AuthContext';
import { useToolCatalog } from '../context/ToolCatalogContext';
import CategoryManagerModal from '../components/CategoryManagerModal';
import ToolTopBar from '../components/ToolTopBar';
import useEscapeKey from '../utils/useEscapeKey';
import { supabase } from '../supabaseClient';
import { getLocalSecurityAuditLog, logSecurityEvent } from '../utils/securityGuard';
import {
  TOOL_CATALOG,
  ALL_TOOL_KEYS,
  deriveModuleFlagsFromTools
} from '../data/toolCatalog';

const SUPABASE_AUTH_USERS_URL = 'https://supabase.com/dashboard/project/dxnvsmlmocxuwclibphk/auth/users';

const styles = {
  container: {
    padding: '28px 32px 64px',
    backgroundColor: 'var(--bg)',
    minHeight: '100vh',
    fontFamily: 'var(--font-family, Inter, sans-serif)',
    color: 'var(--ink)',
    maxWidth: '1400px',
    margin: '0 auto'
  },
  header: {
    display: 'flex',
    justifyContent: 'space-between',
    alignItems: 'center',
    marginBottom: '20px',
    flexWrap: 'wrap',
    gap: '12px'
  },
  title: {
    margin: 0,
    fontSize: '23px',
    fontWeight: 800,
    color: 'var(--ink)',
    display: 'flex',
    alignItems: 'center',
    gap: '10px',
    letterSpacing: '-0.02em'
  },
  subtitle: {
    margin: '4px 0 0 0',
    fontSize: '13px',
    color: 'var(--muted)'
  },
  statsRow: {
    display: 'grid',
    gridTemplateColumns: 'repeat(auto-fit, minmax(180px, 1fr))',
    gap: '12px',
    marginBottom: '20px'
  },
  statCard: {
    backgroundColor: 'var(--panel)',
    borderRadius: '12px',
    border: '1px solid var(--line)',
    padding: '14px 16px'
  },
  statLabel: {
    fontSize: '11.5px',
    fontWeight: 700,
    color: 'var(--muted)',
    textTransform: 'uppercase',
    letterSpacing: '0.04em'
  },
  statValue: {
    fontSize: '24px',
    fontWeight: 800,
    color: 'var(--ink)',
    marginTop: '4px'
  },
  card: {
    backgroundColor: 'var(--panel)',
    borderRadius: '14px',
    border: '1px solid var(--line)',
    padding: '20px',
    boxShadow: '0 4px 16px rgba(0,0,0,0.06)',
    marginBottom: '22px',
    overflowX: 'auto'
  },
  btn: {
    backgroundColor: 'var(--panel)',
    color: 'var(--ink)',
    border: '1px solid var(--line)',
    padding: '8px 14px',
    borderRadius: '9px',
    cursor: 'pointer',
    fontSize: '13px',
    fontWeight: 600,
    display: 'inline-flex',
    alignItems: 'center',
    gap: '6px'
  },
  primaryBtn: {
    backgroundColor: 'var(--accent)',
    color: '#ffffff',
    border: '1px solid var(--accent)',
    padding: '8px 15px',
    borderRadius: '9px',
    cursor: 'pointer',
    fontSize: '13px',
    fontWeight: 700,
    display: 'inline-flex',
    alignItems: 'center',
    gap: '6px'
  },
  table: {
    width: '100%',
    borderCollapse: 'collapse',
    textAlign: 'left'
  },
  th: {
    padding: '10px 12px',
    borderBottom: '1px solid var(--line)',
    color: 'var(--muted)',
    fontSize: '11.5px',
    textTransform: 'uppercase',
    fontWeight: 700,
    letterSpacing: '0.03em'
  },
  td: {
    padding: '12px',
    borderBottom: '1px solid var(--line)',
    fontSize: '13px',
    verticalAlign: 'middle'
  },
  pill: (tone) => {
    const map = {
      green: { bg: 'var(--success-soft)', color: 'var(--success-ink)' },
      amber: { bg: 'var(--warning-soft)', color: 'var(--warning-ink)' },
      red: { bg: 'var(--danger-soft)', color: 'var(--danger-ink)' },
      accent: { bg: 'var(--accent-soft)', color: 'var(--accent-glow, var(--accent))' },
      muted: { bg: 'var(--surface-subtle, var(--bg))', color: 'var(--muted)' }
    };
    const cfg = map[tone] || map.muted;
    return {
      display: 'inline-flex',
      alignItems: 'center',
      gap: '4px',
      padding: '3px 9px',
      borderRadius: '999px',
      fontSize: '11px',
      fontWeight: 700,
      backgroundColor: cfg.bg,
      color: cfg.color,
      whiteSpace: 'nowrap'
    };
  },
  searchInput: {
    width: '100%',
    maxWidth: '320px',
    padding: '8px 12px 8px 34px',
    borderRadius: '9px',
    border: '1px solid var(--line)',
    backgroundColor: 'var(--bg)',
    color: 'var(--ink)',
    fontSize: '13px',
    boxSizing: 'border-box'
  },
  modalOverlay: {
    position: 'fixed',
    inset: 0,
    backgroundColor: 'rgba(7, 12, 20, 0.68)',
    backdropFilter: 'blur(4px)',
    zIndex: 3000,
    display: 'flex',
    alignItems: 'center',
    justifyContent: 'center',
    padding: '16px'
  },
  modalBox: {
    backgroundColor: 'var(--panel)',
    border: '1px solid var(--line)',
    borderRadius: '16px',
    width: '860px',
    maxWidth: '96vw',
    maxHeight: '90vh',
    display: 'flex',
    flexDirection: 'column',
    boxShadow: '0 24px 60px rgba(0,0,0,0.35)',
    overflow: 'hidden'
  },
  input: {
    width: '100%',
    padding: '9px 12px',
    borderRadius: '9px',
    border: '1px solid var(--line)',
    backgroundColor: 'var(--bg)',
    color: 'var(--ink)',
    fontSize: '13.5px',
    boxSizing: 'border-box'
  }
};

const getEffectiveToolsCount = (u) => {
  if (u.is_admin) return TOOL_CATALOG.length;
  if (Array.isArray(u.allowed_tools)) return u.allowed_tools.length;
  let count = 0;
  for (const t of TOOL_CATALOG) {
    const req = t.requiredPermission || 'can_access_studio';
    if (u[req]) count++;
  }
  return count;
};

const getEffectiveToolsList = (u) => {
  if (u.is_admin) return ALL_TOOL_KEYS;
  if (Array.isArray(u.allowed_tools)) return u.allowed_tools.filter((k) => ALL_TOOL_KEYS.includes(k));
  return TOOL_CATALOG
    .filter((t) => Boolean(u[t.requiredPermission || 'can_access_studio']))
    .map((t) => t.key);
};

const TOOL_TITLE_BY_KEY = Object.fromEntries(TOOL_CATALOG.map((t) => [t.key, t.title]));

const AdminDashboard = () => {
  const { user: currentUser, profile, loading: authLoading, refreshAccessMetadata } = useAuth();
  const { categories, categoryMeta, tools: catalogTools } = useToolCatalog();
  const navigate = useNavigate();
  const [categoryModalOpen, setCategoryModalOpen] = useState(false);
  const [users, setUsers] = useState([]);
  const [auditLogs, setAuditLogs] = useState([]);
  const [loading, setLoading] = useState(true);
  const [staffSearch, setStaffSearch] = useState('');
  const [rpcMissingNotice, setRpcMissingNotice] = useState('');
  const [statusBanner, setStatusBanner] = useState(null); // { type: 'success' | 'warning' | 'error', text, pendingEmail? }

  // Add / Edit User Modal state
  const [modalState, setModalState] = useState(null); // null | { mode: 'add' | 'edit', originalEmail }
  const [formEmail, setFormEmail] = useState('');
  const [formName, setFormName] = useState('');
  const [formIsAdmin, setFormIsAdmin] = useState(false);
  const [formIsActive, setFormIsActive] = useState(true);
  const [formTools, setFormTools] = useState([]);
  const [toolSearch, setToolSearch] = useState('');
  const [savingUser, setSavingUser] = useState(false);
  const [modalError, setModalError] = useState('');

  useEscapeKey(Boolean(modalState) && !savingUser, () => setModalState(null));

  const currentEmailLower = (currentUser?.email || '').trim().toLowerCase();

  const fetchDashboardData = useCallback(async () => {
    setLoading(true);
    setRpcMissingNotice('');

    let loadedUsers = [];
    let rpcWorked = false;

    try {
      const { data: rpcUsers, error: rpcErr } = await supabase.rpc('admin_list_staff_access');
      if (!rpcErr && Array.isArray(rpcUsers)) {
        loadedUsers = rpcUsers;
        rpcWorked = true;
      } else if (rpcErr) {
        setRpcMissingNotice(rpcErr.message || 'Admin RPC function not available yet.');
      }
    } catch (err) {
      setRpcMissingNotice(err?.message || 'Admin RPC function not available yet.');
    }

    if (!rpcWorked) {
      try {
        const { data: staffRows, error: staffErr } = await supabase.from('authorized_staff_access').select('*');
        if (!staffErr && Array.isArray(staffRows)) {
          loadedUsers = staffRows.map((r) => ({
            ...r,
            is_active: r.is_active !== false,
            auth_linked: Boolean(r.user_id)
          }));
          rpcWorked = true;
        }
      } catch {
        // Fallback below
      }
    }

    if (!rpcWorked) {
      try {
        const { data: profiles, error: profErr } = await supabase.from('user_profiles').select('*');
        const { data: perms, error: permErr } = await supabase.from('user_permissions').select('*');
        if (!profErr && !permErr) {
          loadedUsers = (profiles || []).map((p) => {
            const userPerms = (perms || []).find((pm) => pm.user_id === p.id) || {};
            return {
              ...p,
              ...userPerms,
              is_active: p.is_active !== false,
              auth_linked: true
            };
          });
        }
      } catch {
        // Ignore quietly
      }
    }

    setUsers(loadedUsers);

    let logs = getLocalSecurityAuditLog();
    try {
      const { data: dbLogs, error: logErr } = await supabase
        .from('security_audit_logs')
        .select('*')
        .order('created_at', { ascending: false })
        .limit(40);
      if (!logErr && Array.isArray(dbLogs) && dbLogs.length > 0) {
        logs = dbLogs;
      }
    } catch {
      // Fall back to session audit buffer
    }
    setAuditLogs(logs);
    setLoading(false);
  }, []);

  useEffect(() => {
    if (authLoading) return;
    if (!profile?.is_admin) {
      navigate('/', { replace: true });
      return;
    }
    fetchDashboardData();
  }, [authLoading, profile, navigate, fetchDashboardData]);

  const openAddModal = () => {
    setModalState({ mode: 'add', originalEmail: '' });
    setFormEmail('');
    setFormName('');
    setFormIsAdmin(false);
    setFormIsActive(true);
    setFormTools([]);
    setToolSearch('');
    setModalError('');
  };

  const openEditModal = (u) => {
    setModalState({ mode: 'edit', originalEmail: u.email });
    setFormEmail(u.email || '');
    setFormName(u.full_name || '');
    setFormIsAdmin(Boolean(u.is_admin));
    setFormIsActive(u.is_active !== false);
    setFormTools(getEffectiveToolsList(u));
    setToolSearch('');
    setModalError('');
  };

  const toggleToolInForm = (toolKey) => {
    setFormTools((prev) =>
      prev.includes(toolKey) ? prev.filter((k) => k !== toolKey) : [...prev, toolKey]
    );
  };

  const toggleCategoryTools = (catId) => {
    const catKeys = catalogTools.filter((t) => t.category === catId).map((t) => t.key);
    const allSelected = catKeys.every((k) => formTools.includes(k));
    if (allSelected) {
      setFormTools((prev) => prev.filter((k) => !catKeys.includes(k)));
    } else {
      setFormTools((prev) => Array.from(new Set([...prev, ...catKeys])));
    }
  };

  const handleSaveUserModal = async (e) => {
    e.preventDefault();
    setModalError('');

    const cleanEmail = formEmail.trim().toLowerCase();
    if (!cleanEmail || !cleanEmail.includes('@')) {
      setModalError('Please enter a valid email address.');
      return;
    }
    if (cleanEmail === currentEmailLower && (!formIsAdmin || !formIsActive)) {
      setModalError('You cannot revoke your own Admin role or deactivate your own account.');
      return;
    }

    setSavingUser(true);
    try {
      const normalizedTools = formIsAdmin ? null : ALL_TOOL_KEYS.filter((k) => formTools.includes(k));
      const flags = formIsAdmin
        ? { can_access_studio: true, can_access_scheduler: true }
        : deriveModuleFlagsFromTools(normalizedTools);

      const { data: savedRow, error: saveErr } = await supabase.rpc('admin_upsert_staff_access', {
        p_email: cleanEmail,
        p_full_name: formName.trim(),
        p_is_admin: formIsAdmin,
        p_is_active: formIsActive,
        p_can_access_studio: flags.can_access_studio,
        p_can_access_scheduler: flags.can_access_scheduler,
        p_allowed_tools: normalizedTools
      });

      let effectiveSaved = savedRow;

      if (saveErr) {
        // Fallback: try direct table upsert on authorized_staff_access / existing user_profiles+user_permissions
        const { data: directRow, error: directErr } = await supabase
          .from('authorized_staff_access')
          .upsert({
            email: cleanEmail,
            full_name: formName.trim(),
            is_admin: formIsAdmin,
            is_active: formIsActive,
            can_access_studio: flags.can_access_studio,
            can_access_scheduler: flags.can_access_scheduler,
            allowed_tools: normalizedTools
          })
          .select()
          .maybeSingle();

        if (!directErr) {
          effectiveSaved = {
            ...(directRow || {}),
            auth_linked: Boolean(directRow?.user_id)
          };
        } else {
          const existingProfile = users.find(
            (u) => (u.email || '').trim().toLowerCase() === cleanEmail && (u.user_id || u.id)
          );
          const existingUid = existingProfile?.user_id || existingProfile?.id;
          if (!existingUid) {
            throw saveErr;
          }
          const { error: permUpdErr } = await supabase
            .from('user_permissions')
            .upsert({
              user_id: existingUid,
              can_access_studio: flags.can_access_studio,
              can_access_scheduler: flags.can_access_scheduler,
              allowed_tools: normalizedTools
            });
          if (permUpdErr) throw saveErr;
          const { error: profUpdErr } = await supabase
            .from('user_profiles')
            .update({ is_admin: formIsAdmin, full_name: formName.trim(), is_active: formIsActive })
            .eq('id', existingUid);
          if (profUpdErr) throw saveErr;
          effectiveSaved = { email: cleanEmail, auth_linked: true };
        }
      }

      await logSecurityEvent(supabase, {
        eventType: modalState?.mode === 'add' ? 'ADMIN_USER_ADDED' : 'ADMIN_USER_UPDATED',
        userId: currentUser?.id || null,
        email: cleanEmail,
        severity: 'info',
        detail: `${modalState?.mode === 'add' ? 'Added' : 'Updated'} ${cleanEmail} (role=${formIsAdmin ? 'admin' : 'staff'}, active=${formIsActive}, tools=${formIsAdmin ? 'ALL' : normalizedTools.length})`
      });

      if (cleanEmail === currentEmailLower && refreshAccessMetadata) {
        await refreshAccessMetadata();
      }

      setModalState(null);
      await fetchDashboardData();

      if (effectiveSaved && effectiveSaved.auth_linked === false) {
        setStatusBanner({
          type: 'warning',
          text: `Saved tool permissions for ${cleanEmail}. To let them log in, create their password once in Supabase Authentication → Users.`,
          pendingEmail: cleanEmail
        });
      } else {
        setStatusBanner({
          type: 'success',
          text: `Saved access & ${formIsAdmin ? 'full admin' : `${normalizedTools.length} selected`} tool permissions for ${cleanEmail}.`
        });
      }
    } catch (err) {
      setModalError(err?.message || 'Failed saving staff user permissions. Make sure migration v3 SQL was executed in Supabase.');
    } finally {
      setSavingUser(false);
    }
  };

  const handleToggleActive = async (u) => {
    const emailLower = (u.email || '').trim().toLowerCase();
    if (emailLower === currentEmailLower) return;

    const nextActive = u.is_active === false;
    const toolsList = u.is_admin ? null : getEffectiveToolsList(u);
    const flags = u.is_admin
      ? { can_access_studio: true, can_access_scheduler: true }
      : deriveModuleFlagsFromTools(toolsList);

    const { error } = await supabase.rpc('admin_upsert_staff_access', {
      p_email: emailLower,
      p_full_name: u.full_name || '',
      p_is_admin: Boolean(u.is_admin),
      p_is_active: nextActive,
      p_can_access_studio: flags.can_access_studio,
      p_can_access_scheduler: flags.can_access_scheduler,
      p_allowed_tools: toolsList
    });

    if (error) {
      const { error: directErr } = await supabase
        .from('authorized_staff_access')
        .update({ is_active: nextActive })
        .eq('email', emailLower);
      if (directErr) {
        setStatusBanner({ type: 'error', text: `Failed updating ${emailLower}: ${error.message}` });
        return;
      }
    }

    await logSecurityEvent(supabase, {
      eventType: nextActive ? 'ADMIN_USER_ENABLED' : 'ADMIN_USER_DISABLED',
      userId: currentUser?.id || null,
      email: emailLower,
      severity: 'warning',
      detail: `${nextActive ? 'Re-enabled' : 'Disabled'} portal access for ${emailLower}`
    });

    setStatusBanner({
      type: 'success',
      text: `${emailLower} has been ${nextActive ? 'activated' : 'disabled'}.`
    });
    fetchDashboardData();
  };

  const handleDeleteUser = async (u) => {
    const emailLower = (u.email || '').trim().toLowerCase();
    if (emailLower === currentEmailLower) return;
    if (!window.confirm(`Remove "${emailLower}" from OpsGrid Workbench access? They will immediately lose portal & database access.`)) {
      return;
    }

    const { error } = await supabase.rpc('admin_delete_staff_access', { p_email: emailLower });
    if (error) {
      const { error: directDelErr } = await supabase
        .from('authorized_staff_access')
        .delete()
        .eq('email', emailLower);
      if (directDelErr) {
        setStatusBanner({ type: 'error', text: `Failed removing ${emailLower}: ${error.message}` });
        return;
      }
    }

    await logSecurityEvent(supabase, {
      eventType: 'ADMIN_USER_REMOVED',
      userId: currentUser?.id || null,
      email: emailLower,
      severity: 'high',
      detail: `Removed authorized access for ${emailLower}`
    });

    setStatusBanner({ type: 'success', text: `Removed access for ${emailLower}.` });
    fetchDashboardData();
  };

  const filteredUsers = useMemo(() => {
    const q = staffSearch.trim().toLowerCase();
    if (!q) return users;
    return users.filter((u) =>
      (u.email || '').toLowerCase().includes(q) ||
      (u.full_name || '').toLowerCase().includes(q)
    );
  }, [users, staffSearch]);

  const summaryStats = useMemo(() => {
    const total = users.length;
    const admins = users.filter((u) => u.is_admin).length;
    const active = users.filter((u) => u.is_active !== false).length;
    const pendingAuth = users.filter((u) => u.auth_linked === false).length;
    return { total, admins, active, pendingAuth };
  }, [users]);

  const groupedToolsForModal = useMemo(() => {
    const q = toolSearch.trim().toLowerCase();
    return categories.filter((c) => c.id !== 'all')
      .map((cat) => {
        const items = catalogTools.filter((t) => {
          if (t.category !== cat.id) return false;
          if (!q) return true;
          return (
            t.title.toLowerCase().includes(q) ||
            t.description.toLowerCase().includes(q) ||
            t.keywords.toLowerCase().includes(q)
          );
        });
        return { ...cat, items };
      })
      .filter((group) => group.items.length > 0);
  }, [toolSearch, categories, catalogTools]);

  if (authLoading || loading || !profile?.is_admin) {
    return <div style={styles.container}>Loading Admin Access &amp; Security Console...</div>;
  }

  return (
    <div style={{ minHeight: '100vh', backgroundColor: 'var(--bg)', color: 'var(--ink)' }}>
      <ToolTopBar
        title="Admin Access & Security Dashboard"
        subtitle="Add staff accounts, manage roles, select exact visible tools per user, and review security logs."
        icon={Shield}
        maxWidth="1400px"
        actions={
          <>
            <button
              type="button"
              style={styles.primaryBtn}
              onClick={openAddModal}
              title="Authorize a new user and choose their allowed tools"
            >
              <UserPlus size={15} /> Add User
            </button>
            <button
              type="button"
              style={styles.btn}
              onClick={() => setCategoryModalOpen(true)}
              title="Add, rename, remove categories or change tool categories"
            >
              <Tags size={14} /> Manage Categories
            </button>
            <button type="button" style={styles.btn} onClick={fetchDashboardData}>
              <RefreshCw size={14} /> Refresh
            </button>
          </>
        }
      />
      <div style={{ ...styles.container, minHeight: 'auto', paddingTop: '20px' }}>

      {rpcMissingNotice && (
        <div style={{
          padding: '14px 16px',
          borderRadius: '12px',
          backgroundColor: 'var(--warning-soft)',
          border: '1px solid rgba(245, 158, 11, 0.35)',
          color: 'var(--warning-ink)',
          fontSize: '13px',
          marginBottom: '18px',
          display: 'flex',
          alignItems: 'center',
          gap: '10px'
        }}>
          <AlertTriangle size={18} style={{ flexShrink: 0 }} />
          <div>
            <strong>Supabase Admin Sync Note:</strong> Run{' '}
            <code>supabase/migrations/20261218_admin_user_tool_access.sql</code> in Supabase SQL Editor and click Refresh.
            <div style={{ fontSize: '11.5px', opacity: 0.85, marginTop: '3px' }}>
              Detail: {rpcMissingNotice}
            </div>
          </div>
        </div>
      )}

      {statusBanner && (
        <div style={{
          padding: '12px 16px',
          borderRadius: '12px',
          marginBottom: '18px',
          fontSize: '13px',
          display: 'flex',
          justifyContent: 'space-between',
          alignItems: 'center',
          gap: '12px',
          flexWrap: 'wrap',
          backgroundColor:
            statusBanner.type === 'error'
              ? 'rgba(239, 68, 68, 0.11)'
              : statusBanner.type === 'warning'
                ? 'rgba(245, 158, 11, 0.12)'
                : 'rgba(16, 185, 129, 0.11)',
          border: `1px solid ${
            statusBanner.type === 'error'
              ? 'rgba(239, 68, 68, 0.32)'
              : statusBanner.type === 'warning'
                ? 'rgba(245, 158, 11, 0.32)'
                : 'rgba(16, 185, 129, 0.32)'
          }`,
          color:
            statusBanner.type === 'error'
              ? 'var(--danger-ink)'
              : statusBanner.type === 'warning'
                ? 'var(--warning-ink)'
                : 'var(--success-ink)'
        }}>
          <span>{statusBanner.text}</span>
          <div style={{ display: 'flex', gap: '8px', alignItems: 'center' }}>
            {statusBanner.pendingEmail && (
              <a
                href={SUPABASE_AUTH_USERS_URL}
                target="_blank"
                rel="noopener noreferrer"
                style={{
                  ...styles.btn,
                  padding: '5px 10px',
                  fontSize: '12px',
                  textDecoration: 'none'
                }}
              >
                Open Supabase Users <ExternalLink size={12} />
              </a>
            )}
            <button
              type="button"
              onClick={() => setStatusBanner(null)}
              style={{ background: 'none', border: 'none', cursor: 'pointer', color: 'inherit', padding: '4px' }}
              aria-label="Dismiss notification"
            >
              <X size={15} />
            </button>
          </div>
        </div>
      )}

      {/* Summary Stats */}
      <div style={styles.statsRow}>
        <div style={styles.statCard}>
          <div style={styles.statLabel}>Authorized Accounts</div>
          <div style={styles.statValue}>{summaryStats.total}</div>
        </div>
        <div style={styles.statCard}>
          <div style={styles.statLabel}>Administrators</div>
          <div style={styles.statValue}>{summaryStats.admins}</div>
        </div>
        <div style={styles.statCard}>
          <div style={styles.statLabel}>Active Staff</div>
          <div style={styles.statValue}>{summaryStats.active}</div>
        </div>
        <div style={styles.statCard}>
          <div style={styles.statLabel}>Pending Auth Password</div>
          <div style={styles.statValue}>{summaryStats.pendingAuth}</div>
        </div>
      </div>

      {/* Staff & Tool Access Table */}
      <div style={styles.card}>
        <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', marginBottom: '14px', flexWrap: 'wrap', gap: '12px' }}>
          <h2 style={{ margin: 0, fontSize: '16px', fontWeight: 700 }}>
            Staff Accounts &amp; Tool Permissions
          </h2>
          <div style={{ position: 'relative', flex: '1 1 240px', maxWidth: '320px' }}>
            <Search size={14} style={{ position: 'absolute', left: '11px', top: '50%', transform: 'translateY(-50%)', color: 'var(--muted)' }} />
            <input
              type="text"
              value={staffSearch}
              onChange={(e) => setStaffSearch(e.target.value)}
              placeholder="Search user by name or email..."
              style={styles.searchInput}
            />
          </div>
        </div>

        <table style={styles.table}>
          <thead>
            <tr>
              <th style={styles.th}>Staff Member</th>
              <th style={styles.th}>Role</th>
              <th style={styles.th}>Account Status</th>
              <th style={styles.th}>Selected Tools (See &amp; Use)</th>
              <th style={{ ...styles.th, textAlign: 'right' }}>Actions</th>
            </tr>
          </thead>
          <tbody>
            {filteredUsers.length === 0 ? (
              <tr>
                <td colSpan={5} style={{ ...styles.td, textAlign: 'center', color: 'var(--muted)', padding: '28px' }}>
                  No users found matching your filter.
                </td>
              </tr>
            ) : (
              filteredUsers.map((u) => {
                const emailLower = (u.email || '').trim().toLowerCase();
                const isSelf = emailLower === currentEmailLower;
                const effectiveTools = getEffectiveToolsList(u);
                const toolCount = getEffectiveToolsCount(u);

                return (
                  <tr key={emailLower || u.id}>
                    <td style={styles.td}>
                      <div style={{ fontWeight: 700, color: 'var(--ink)' }}>
                        {u.full_name || 'Staff Account'}{' '}
                        {isSelf && <span style={styles.pill('accent')}>You</span>}
                      </div>
                      <div style={{ fontSize: '12px', color: 'var(--muted)', marginTop: '2px' }}>{u.email}</div>
                      <div style={{ marginTop: '5px', display: 'flex', gap: '6px', flexWrap: 'wrap' }}>
                        {u.auth_linked === false ? (
                          <span style={styles.pill('amber')}>Needs Password Setup</span>
                        ) : (
                          <span style={styles.pill('green')}>Auth Ready</span>
                        )}
                      </div>
                    </td>

                    <td style={styles.td}>
                      {u.is_admin ? (
                        <span style={styles.pill('accent')}>Administrator</span>
                      ) : (
                        <span style={styles.pill('muted')}>Staff User</span>
                      )}
                    </td>

                    <td style={styles.td}>
                      <button
                        type="button"
                        disabled={isSelf}
                        onClick={() => handleToggleActive(u)}
                        style={{
                          ...styles.pill(u.is_active !== false ? 'green' : 'red'),
                          border: '1px solid var(--line)',
                          cursor: isSelf ? 'not-allowed' : 'pointer',
                          padding: '5px 11px'
                        }}
                        title={isSelf ? 'You cannot disable your own account' : 'Click to toggle active status'}
                      >
                        {u.is_active !== false ? 'Active' : 'Disabled'}
                      </button>
                    </td>

                    <td style={styles.td}>
                      {u.is_admin ? (
                        <div style={{ display: 'flex', alignItems: 'center', gap: '8px', flexWrap: 'wrap' }}>
                          <span style={styles.pill('accent')}>All {TOOL_CATALOG.length} Tools (Admin)</span>
                          <button
                            type="button"
                            onClick={() => openEditModal(u)}
                            style={{
                              ...styles.btn,
                              padding: '4px 10px',
                              fontSize: '11.5px'
                            }}
                          >
                            <Sliders size={12} /> Configure
                          </button>
                        </div>
                      ) : (
                        <div style={{ display: 'flex', flexDirection: 'column', gap: '6px' }}>
                          <div style={{ display: 'flex', alignItems: 'center', gap: '8px', flexWrap: 'wrap' }}>
                            <span style={styles.pill(toolCount > 0 ? 'green' : 'amber')}>
                              {toolCount} / {TOOL_CATALOG.length} Tools
                            </span>
                            <button
                              type="button"
                              onClick={() => openEditModal(u)}
                              style={{
                                ...styles.btn,
                                padding: '4px 10px',
                                fontSize: '11.5px'
                              }}
                            >
                              <Sliders size={12} /> Select Tools
                            </button>
                          </div>
                          {toolCount > 0 && (
                            <div style={{ display: 'flex', flexWrap: 'wrap', gap: '4px', maxWidth: '380px' }}>
                              {effectiveTools.slice(0, 3).map((tk) => (
                                <span key={tk} style={{
                                  fontSize: '11px',
                                  padding: '2px 7px',
                                  borderRadius: '6px',
                                  backgroundColor: 'var(--bg)',
                                  border: '1px solid var(--line)',
                                  color: 'var(--muted)'
                                }}>
                                  {TOOL_TITLE_BY_KEY[tk] || tk}
                                </span>
                              ))}
                              {toolCount > 3 && (
                                <span style={{ fontSize: '11px', color: 'var(--muted)', padding: '2px 4px' }}>
                                  +{toolCount - 3} more
                                </span>
                              )}
                            </div>
                          )}
                        </div>
                      )}
                    </td>

                    <td style={{ ...styles.td, textAlign: 'right' }}>
                      <div style={{ display: 'inline-flex', gap: '6px' }}>
                        <button
                          type="button"
                          onClick={() => openEditModal(u)}
                          style={{ ...styles.btn, padding: '6px 10px', fontSize: '12px' }}
                          title="Edit user details and tool access"
                        >
                          <Edit2 size={13} /> Edit
                        </button>
                        {!isSelf && (
                          <button
                            type="button"
                            onClick={() => handleDeleteUser(u)}
                            style={{
                              ...styles.btn,
                              padding: '6px 10px',
                              fontSize: '12px',
                              color: '#dc2626'
                            }}
                            title="Remove user access"
                          >
                            <Trash2 size={13} />
                          </button>
                        )}
                      </div>
                    </td>
                  </tr>
                );
              })
            )}
          </tbody>
        </table>
      </div>

      {/* Security & Intrusion Audit Log */}
      <div style={styles.card}>
        <h2 style={{ margin: '0 0 12px 0', fontSize: '16px', fontWeight: 700 }}>
          Security &amp; Intrusion Audit Log ({auditLogs.length})
        </h2>
        <table style={styles.table}>
          <thead>
            <tr>
              <th style={styles.th}>Timestamp</th>
              <th style={styles.th}>Event</th>
              <th style={styles.th}>Severity</th>
              <th style={styles.th}>Account</th>
              <th style={styles.th}>Detail</th>
            </tr>
          </thead>
          <tbody>
            {auditLogs.length === 0 ? (
              <tr>
                <td colSpan={5} style={{ ...styles.td, color: 'var(--muted)', textAlign: 'center' }}>
                  No security events recorded yet.
                </td>
              </tr>
            ) : (
              auditLogs.map((log, i) => (
                <tr key={log.id || i}>
                  <td style={{ ...styles.td, fontSize: '12px', color: 'var(--muted)' }}>
                    {new Date(log.created_at).toLocaleString()}
                  </td>
                  <td style={{ ...styles.td, fontWeight: 700 }}>{log.event_type}</td>
                  <td style={styles.td}>
                    <span style={{
                      padding: '2px 8px',
                      borderRadius: '999px',
                      fontSize: '11px',
                      fontWeight: 700,
                      background: log.severity === 'high' ? 'rgba(224,49,49,0.12)' : (log.severity === 'warning' ? 'rgba(245,158,11,0.12)' : 'rgba(16,185,129,0.12)'),
                      color: log.severity === 'high' ? 'var(--danger-ink)' : (log.severity === 'warning' ? 'var(--warning-ink)' : 'var(--success-ink)')
                    }}>
                      {String(log.severity || 'info').toUpperCase()}
                    </span>
                  </td>
                  <td style={styles.td}>{log.email || '-'}</td>
                  <td style={{ ...styles.td, fontSize: '12.5px', color: 'var(--muted)' }}>{log.detail}</td>
                </tr>
              ))
            )}
          </tbody>
        </table>
      </div>

      {/* Add / Edit User & Tool Picker Modal */}
      {modalState && (
        <div style={styles.modalOverlay} onClick={() => !savingUser && setModalState(null)}>
          <div style={styles.modalBox} onClick={(e) => e.stopPropagation()}>
            <div style={{
              padding: '16px 20px',
              borderBottom: '1px solid var(--line)',
              display: 'flex',
              justifyContent: 'space-between',
              alignItems: 'center',
              backgroundColor: 'var(--surface-subtle, var(--bg))'
            }}>
              <div>
                <h3 style={{ margin: 0, fontSize: '16.5px', fontWeight: 800 }}>
                  {modalState.mode === 'add' ? 'Add Authorized User & Assign Tools' : `Edit User: ${modalState.originalEmail}`}
                </h3>
                <p style={{ margin: '2px 0 0 0', fontSize: '12px', color: 'var(--muted)' }}>
                  Only selected tools will appear on their dashboard and be accessible via direct URLs.
                </p>
              </div>
              <button
                type="button"
                onClick={() => !savingUser && setModalState(null)}
                style={{ background: 'none', border: 'none', color: 'var(--muted)', cursor: 'pointer', padding: '4px' }}
                aria-label="Close modal"
              >
                <X size={19} />
              </button>
            </div>

            <form onSubmit={handleSaveUserModal} style={{ display: 'flex', flexDirection: 'column', overflow: 'hidden', flex: 1 }}>
              <div style={{ padding: '18px 20px', overflowY: 'auto', display: 'flex', flexDirection: 'column', gap: '16px' }}>
                {modalError && (
                  <div style={{
                    padding: '10px 12px',
                    borderRadius: '9px',
                    backgroundColor: 'rgba(239, 68, 68, 0.1)',
                    border: '1px solid rgba(239, 68, 68, 0.3)',
                    color: '#dc2626',
                    fontSize: '12.5px'
                  }}>
                    {modalError}
                  </div>
                )}

                <div style={{ display: 'grid', gridTemplateColumns: 'repeat(auto-fit, minmax(220px, 1fr))', gap: '12px' }}>
                  <div>
                    <label style={{ display: 'block', fontSize: '12px', fontWeight: 700, marginBottom: '5px' }}>
                      Email Address *
                    </label>
                    <input
                      type="email"
                      value={formEmail}
                      onChange={(e) => setFormEmail(e.target.value)}
                      disabled={modalState.mode === 'edit'}
                      placeholder="staff.member@gmail.com"
                      style={{
                        ...styles.input,
                        opacity: modalState.mode === 'edit' ? 0.7 : 1
                      }}
                      required
                    />
                  </div>
                  <div>
                    <label style={{ display: 'block', fontSize: '12px', fontWeight: 700, marginBottom: '5px' }}>
                      Display Name / Designation
                    </label>
                    <input
                      type="text"
                      value={formName}
                      onChange={(e) => setFormName(e.target.value)}
                      placeholder="e.g. Exam Section Operator"
                      style={styles.input}
                    />
                  </div>
                </div>

                <div style={{ display: 'flex', gap: '14px', flexWrap: 'wrap', alignItems: 'center' }}>
                  <div style={{ display: 'flex', gap: '8px', alignItems: 'center' }}>
                    <span style={{ fontSize: '12px', fontWeight: 700, color: 'var(--muted)' }}>Role:</span>
                    <button
                      type="button"
                      onClick={() => setFormIsAdmin(false)}
                      style={{
                        ...styles.btn,
                        padding: '6px 12px',
                        fontSize: '12px',
                        backgroundColor: !formIsAdmin ? 'var(--accent)' : 'var(--bg)',
                        color: !formIsAdmin ? '#ffffff' : 'var(--ink)',
                        borderColor: !formIsAdmin ? 'var(--accent)' : 'var(--line)'
                      }}
                    >
                      Staff User (Custom Tools)
                    </button>
                    <button
                      type="button"
                      onClick={() => setFormIsAdmin(true)}
                      style={{
                        ...styles.btn,
                        padding: '6px 12px',
                        fontSize: '12px',
                        backgroundColor: formIsAdmin ? 'var(--accent)' : 'var(--bg)',
                        color: formIsAdmin ? '#ffffff' : 'var(--ink)',
                        borderColor: formIsAdmin ? 'var(--accent)' : 'var(--line)'
                      }}
                    >
                      Administrator (All Access)
                    </button>
                  </div>

                  <label style={{ display: 'inline-flex', alignItems: 'center', gap: '7px', fontSize: '12.5px', fontWeight: 600, cursor: 'pointer', marginLeft: 'auto' }}>
                    <input
                      type="checkbox"
                      checked={formIsActive}
                      onChange={(e) => setFormIsActive(e.target.checked)}
                      disabled={formEmail.trim().toLowerCase() === currentEmailLower}
                    />
                    Account Active (Can Sign In)
                  </label>
                </div>

                {/* Tool Selection Checklist */}
                {formIsAdmin ? (
                  <div style={{
                    padding: '14px 16px',
                    borderRadius: '10px',
                    backgroundColor: 'var(--accent-soft)',
                    color: 'var(--accent-glow, var(--accent))',
                    fontSize: '13px',
                    fontWeight: 600
                  }}>
                    Administrators automatically see and can use all {TOOL_CATALOG.length} tools plus this Admin Security Dashboard.
                  </div>
                ) : (
                  <div style={{
                    border: '1px solid var(--line)',
                    borderRadius: '12px',
                    padding: '14px',
                    backgroundColor: 'var(--bg)'
                  }}>
                    <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', flexWrap: 'wrap', gap: '10px', marginBottom: '12px' }}>
                      <div style={{ fontSize: '13px', fontWeight: 700 }}>
                        Select Tools This User Can See &amp; Use ({formTools.length} / {TOOL_CATALOG.length})
                      </div>
                      <div style={{ display: 'flex', gap: '6px', flexWrap: 'wrap' }}>
                        <button
                          type="button"
                          onClick={() => setFormTools([...ALL_TOOL_KEYS])}
                          style={{ ...styles.btn, padding: '5px 10px', fontSize: '11.5px' }}
                        >
                          Select All ({TOOL_CATALOG.length})
                        </button>
                        <button
                          type="button"
                          onClick={() => setFormTools([])}
                          style={{ ...styles.btn, padding: '5px 10px', fontSize: '11.5px' }}
                        >
                          Clear All
                        </button>
                      </div>
                    </div>

                    {/* Category quick toggles + tool search */}
                    <div style={{ display: 'flex', gap: '8px', flexWrap: 'wrap', alignItems: 'center', marginBottom: '12px' }}>
                      {categories.filter((c) => c.id !== 'all').map((cat) => {
                        const catKeys = catalogTools.filter((t) => t.category === cat.id).map((t) => t.key);
                        const selectedInCat = catKeys.filter((k) => formTools.includes(k)).length;
                        const allInCat = catKeys.length > 0 && selectedInCat === catKeys.length;
                        return (
                          <button
                            key={cat.id}
                            type="button"
                            onClick={() => toggleCategoryTools(cat.id)}
                            style={{
                              ...styles.btn,
                              padding: '4px 10px',
                              fontSize: '11.5px',
                              backgroundColor: allInCat ? 'var(--accent-soft)' : 'var(--panel)',
                              borderColor: allInCat ? 'var(--accent)' : 'var(--line)',
                              color: allInCat ? 'var(--accent-glow, var(--accent))' : 'var(--muted)'
                            }}
                          >
                            {cat.label} ({selectedInCat}/{catKeys.length})
                          </button>
                        );
                      })}
                      <div style={{ position: 'relative', flex: '1 1 180px', marginLeft: 'auto' }}>
                        <Search size={13} style={{ position: 'absolute', left: '10px', top: '50%', transform: 'translateY(-50%)', color: 'var(--muted)' }} />
                        <input
                          type="text"
                          value={toolSearch}
                          onChange={(e) => setToolSearch(e.target.value)}
                          placeholder="Filter tools..."
                          style={{ ...styles.searchInput, maxWidth: '100%', padding: '6px 10px 6px 30px', fontSize: '12px' }}
                        />
                      </div>
                    </div>

                    {/* Grouped Checkboxes */}
                    <div style={{ display: 'flex', flexDirection: 'column', gap: '14px', maxHeight: '300px', overflowY: 'auto', paddingRight: '4px' }}>
                      {groupedToolsForModal.map((group) => {
                        const catMeta = categoryMeta[group.id];
                        return (
                          <div key={group.id}>
                            <div style={{
                              fontSize: '11.5px',
                              fontWeight: 800,
                              color: catMeta?.accent || 'var(--muted)',
                              textTransform: 'uppercase',
                              letterSpacing: '0.04em',
                              marginBottom: '8px'
                            }}>
                              {group.label}
                            </div>
                            <div style={{ display: 'grid', gridTemplateColumns: 'repeat(auto-fill, minmax(240px, 1fr))', gap: '8px' }}>
                              {group.items.map((tool) => {
                                const checked = formTools.includes(tool.key);
                                const IconComp = tool.icon;
                                return (
                                  <button
                                    key={tool.key}
                                    type="button"
                                    onClick={() => toggleToolInForm(tool.key)}
                                    style={{
                                      display: 'flex',
                                      alignItems: 'center',
                                      gap: '9px',
                                      textAlign: 'left',
                                      padding: '8px 10px',
                                      borderRadius: '9px',
                                      border: `1px solid ${checked ? 'var(--accent)' : 'var(--line)'}`,
                                      backgroundColor: checked ? 'var(--accent-soft)' : 'var(--panel)',
                                      color: 'var(--ink)',
                                      cursor: 'pointer'
                                    }}
                                  >
                                    {checked
                                      ? <CheckSquare size={16} color="var(--accent)" style={{ flexShrink: 0 }} />
                                      : <Square size={16} color="var(--muted)" style={{ flexShrink: 0 }} />
                                    }
                                    <IconComp size={15} color={tool.accentOverride || catMeta?.accent || 'var(--muted)'} style={{ flexShrink: 0 }} />
                                    <span style={{ fontSize: '12px', fontWeight: checked ? 700 : 500, lineHeight: 1.25 }}>
                                      {tool.title}
                                    </span>
                                  </button>
                                );
                              })}
                            </div>
                          </div>
                        );
                      })}
                    </div>
                  </div>
                )}

                {modalState.mode === 'add' && (
                  <div style={{
                    padding: '10px 12px',
                    borderRadius: '9px',
                    backgroundColor: 'var(--surface-subtle, var(--bg))',
                    border: '1px solid var(--line)',
                    fontSize: '12px',
                    color: 'var(--muted)',
                    lineHeight: 1.5
                  }}>
                    After saving, make sure this email has a password created in{' '}
                    <a href={SUPABASE_AUTH_USERS_URL} target="_blank" rel="noopener noreferrer" style={{ color: 'var(--accent)', fontWeight: 600 }}>
                      Supabase Authentication → Users
                    </a>{' '}
                    so they can sign in while public self-signup stays safely disabled.
                  </div>
                )}
              </div>

              <div style={{
                padding: '14px 20px',
                borderTop: '1px solid var(--line)',
                backgroundColor: 'var(--surface-subtle, var(--bg))',
                display: 'flex',
                justifyContent: 'flex-end',
                gap: '8px'
              }}>
                <button
                  type="button"
                  style={styles.btn}
                  onClick={() => setModalState(null)}
                  disabled={savingUser}
                >
                  Cancel
                </button>
                <button
                  type="submit"
                  style={{ ...styles.primaryBtn, opacity: savingUser ? 0.65 : 1 }}
                  disabled={savingUser}
                >
                  <Check size={15} />
                  {savingUser ? 'Saving...' : (modalState.mode === 'add' ? 'Save & Authorize User' : 'Save Changes')}
                </button>
              </div>
            </form>
          </div>
        </div>
      )}
      <CategoryManagerModal
        isOpen={categoryModalOpen}
        onClose={() => setCategoryModalOpen(false)}
      />
      </div>
    </div>
  );
};

export default AdminDashboard;
