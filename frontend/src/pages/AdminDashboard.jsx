import { useEffect, useState, useCallback } from 'react';
import { useNavigate } from 'react-router-dom';
import { Shield, RefreshCw, ArrowLeft } from 'lucide-react';
import { useAuth } from '../context/AuthContext';
import { supabase } from '../supabaseClient';
import { getLocalSecurityAuditLog } from '../utils/securityGuard';

const styles = {
  container: {
    padding: '32px',
    backgroundColor: 'var(--bg)',
    minHeight: '100vh',
    fontFamily: 'var(--font-family, Inter, sans-serif)',
    color: 'var(--ink)'
  },
  header: {
    display: 'flex',
    justifyContent: 'space-between',
    alignItems: 'center',
    marginBottom: '24px',
    flexWrap: 'wrap',
    gap: '12px'
  },
  title: {
    margin: 0,
    fontSize: '24px',
    fontWeight: 800,
    color: 'var(--ink)',
    display: 'flex',
    alignItems: 'center',
    gap: '10px'
  },
  card: {
    backgroundColor: 'var(--panel)',
    borderRadius: '12px',
    border: '1px solid var(--line)',
    padding: '20px',
    boxShadow: '0 4px 16px rgba(0,0,0,0.06)',
    marginBottom: '24px',
    overflowX: 'auto'
  },
  btn: {
    backgroundColor: 'var(--panel)',
    color: 'var(--ink)',
    border: '1px solid var(--line)',
    padding: '8px 14px',
    borderRadius: '8px',
    cursor: 'pointer',
    fontSize: '13px',
    fontWeight: 600,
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
    padding: '10px 14px',
    borderBottom: '1px solid var(--line)',
    color: 'var(--muted)',
    fontSize: '12px',
    textTransform: 'uppercase',
    fontWeight: 700
  },
  td: {
    padding: '12px 14px',
    borderBottom: '1px solid var(--line)',
    fontSize: '13.5px'
  },
  toggleBtn: (active) => ({
    padding: '5px 12px',
    borderRadius: '20px',
    border: '1px solid var(--line)',
    cursor: 'pointer',
    fontWeight: 600,
    fontSize: '12px',
    backgroundColor: active ? 'var(--accent)' : 'var(--bg)',
    color: active ? 'white' : 'var(--muted)'
  })
};

const AdminDashboard = () => {
  const { profile, loading: authLoading } = useAuth();
  const navigate = useNavigate();
  const [users, setUsers] = useState([]);
  const [auditLogs, setAuditLogs] = useState([]);
  const [loading, setLoading] = useState(true);

  const fetchDashboardData = useCallback(async () => {
    setLoading(true);
    try {
      const { data: profiles, error: profErr } = await supabase.from('user_profiles').select('*');
      const { data: perms, error: permErr } = await supabase.from('user_permissions').select('*');

      if (!profErr && !permErr) {
        const merged = (profiles || []).map((p) => {
          const userPerms = (perms || []).find((pm) => pm.user_id === p.id) || {};
          return { ...p, ...userPerms };
        });
        setUsers(merged);
      }
    } catch {
      // Ignore quietly
    }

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

  const togglePermission = async (userId, field, currentValue) => {
    const newValue = !currentValue;
    setUsers((prev) => prev.map((u) => (u.id === userId ? { ...u, [field]: newValue } : u)));

    const { error } = await supabase
      .from('user_permissions')
      .update({ [field]: newValue })
      .eq('user_id', userId);

    if (error) {
      alert('Failed to update permission: ' + error.message);
      fetchDashboardData();
    }
  };

  if (authLoading || loading || !profile?.is_admin) {
    return <div style={styles.container}>Loading Admin Security Console...</div>;
  }

  return (
    <div style={styles.container}>
      <div style={styles.header}>
        <h1 style={styles.title}>
          <Shield size={22} color="var(--accent)" /> Admin Access &amp; Security Dashboard
        </h1>
        <div style={{ display: 'flex', gap: '8px' }}>
          <button type="button" style={styles.btn} onClick={fetchDashboardData}>
            <RefreshCw size={14} /> Refresh
          </button>
          <button type="button" style={styles.btn} onClick={() => navigate('/')}>
            <ArrowLeft size={14} /> Back to Portal
          </button>
        </div>
      </div>

      <div style={styles.card}>
        <h2 style={{ margin: '0 0 12px 0', fontSize: '16px', fontWeight: 700 }}>
          Authorized Staff Permissions
        </h2>
        <table style={styles.table}>
          <thead>
            <tr>
              <th style={styles.th}>User Email</th>
              <th style={styles.th}>Role</th>
              <th style={styles.th}>Template Builder Access</th>
              <th style={styles.th}>Timetable Access</th>
            </tr>
          </thead>
          <tbody>
            {users.map((u) => (
              <tr key={u.id}>
                <td style={styles.td}>{u.email}</td>
                <td style={styles.td}>
                  {u.is_admin ? (
                    <span style={{ color: 'var(--accent)', fontWeight: 700 }}>Admin</span>
                  ) : (
                    <span style={{ color: 'var(--muted)' }}>User</span>
                  )}
                </td>
                <td style={styles.td}>
                  <button
                    type="button"
                    style={styles.toggleBtn(u.can_access_studio)}
                    onClick={() => togglePermission(u.id, 'can_access_studio', u.can_access_studio)}
                    disabled={u.is_admin}
                  >
                    {u.can_access_studio ? 'Granted' : 'Revoked'}
                  </button>
                </td>
                <td style={styles.td}>
                  <button
                    type="button"
                    style={styles.toggleBtn(u.can_access_scheduler)}
                    onClick={() => togglePermission(u.id, 'can_access_scheduler', u.can_access_scheduler)}
                    disabled={u.is_admin}
                  >
                    {u.can_access_scheduler ? 'Granted' : 'Revoked'}
                  </button>
                </td>
              </tr>
            ))}
          </tbody>
        </table>
      </div>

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
                      color: log.severity === 'high' ? '#e03131' : (log.severity === 'warning' ? '#d97706' : '#059669')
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
    </div>
  );
};

export default AdminDashboard;
