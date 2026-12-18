import { useState, useEffect } from 'react';
import { useLocation, useNavigate } from 'react-router-dom';
import { Lock, Eye, EyeOff, ShieldCheck, ShieldAlert } from 'lucide-react';
import { useAuth } from '../context/AuthContext';
import { checkLoginThrottle } from '../utils/securityGuard';
import ThemeToggle from '../components/ThemeToggle';

const styles = {
  container: {
    display: 'flex',
    minHeight: '100vh',
    alignItems: 'center',
    justifyContent: 'center',
    backgroundColor: 'var(--bg)',
    fontFamily: 'var(--font-family, Inter, sans-serif)',
    padding: '24px',
    position: 'relative',
    boxSizing: 'border-box'
  },
  card: {
    backgroundColor: 'var(--panel)',
    padding: '36px 34px',
    borderRadius: '16px',
    border: '1px solid var(--line)',
    boxShadow: '0 16px 40px rgba(0, 0, 0, 0.16)',
    width: '100%',
    maxWidth: '420px',
    textAlign: 'center',
    boxSizing: 'border-box'
  },
  logoWrap: {
    display: 'inline-flex',
    alignItems: 'center',
    justifyContent: 'center',
    width: '48px',
    height: '48px',
    borderRadius: '12px',
    backgroundColor: 'var(--accent-soft, rgba(23, 107, 135, 0.12))',
    color: 'var(--accent)',
    marginBottom: '14px'
  },
  badge: {
    display: 'inline-flex',
    alignItems: 'center',
    gap: '6px',
    padding: '4px 10px',
    borderRadius: '999px',
    backgroundColor: 'rgba(23, 107, 135, 0.12)',
    color: 'var(--accent)',
    fontSize: '11px',
    fontWeight: 700,
    marginBottom: '12px',
    letterSpacing: '0.3px',
    textTransform: 'uppercase'
  },
  title: {
    margin: '0 0 8px 0',
    color: 'var(--ink)',
    fontSize: '23px',
    fontWeight: 800
  },
  subtitle: {
    color: 'var(--muted)',
    fontSize: '13.5px',
    lineHeight: 1.5,
    margin: '0 0 22px 0'
  },
  fieldLabel: {
    display: 'block',
    textAlign: 'left',
    fontSize: '12px',
    fontWeight: 600,
    color: 'var(--muted)',
    marginBottom: '6px'
  },
  input: {
    width: '100%',
    padding: '11px 14px',
    marginBottom: '14px',
    backgroundColor: 'var(--bg)',
    border: '1px solid var(--line)',
    borderRadius: '9px',
    color: 'var(--ink)',
    fontSize: '14px',
    boxSizing: 'border-box',
    outline: 'none'
  },
  passwordWrap: {
    position: 'relative',
    marginBottom: '18px'
  },
  eyeBtn: {
    position: 'absolute',
    right: '10px',
    top: '50%',
    transform: 'translateY(-50%)',
    background: 'transparent',
    border: 'none',
    color: 'var(--muted)',
    cursor: 'pointer',
    display: 'flex',
    alignItems: 'center',
    padding: '4px'
  },
  button: {
    width: '100%',
    padding: '12px',
    backgroundColor: 'var(--accent)',
    color: 'white',
    border: 'none',
    borderRadius: '9px',
    fontSize: '15px',
    cursor: 'pointer',
    fontWeight: 700,
    transition: 'opacity 0.15s',
    marginBottom: '14px'
  },
  securityStrip: {
    padding: '8px 10px',
    borderRadius: '8px',
    backgroundColor: 'rgba(16, 185, 129, 0.08)',
    border: '1px solid rgba(16, 185, 129, 0.22)',
    color: '#059669',
    fontSize: '11.5px',
    fontWeight: 600,
    marginBottom: '12px',
    display: 'flex',
    alignItems: 'center',
    justifyContent: 'center',
    gap: '6px'
  },
  footerNote: {
    color: 'var(--muted)',
    fontSize: '12px',
    lineHeight: 1.5,
    margin: 0
  },
  error: {
    color: '#e03131',
    backgroundColor: 'rgba(224, 49, 49, 0.1)',
    border: '1px solid rgba(224, 49, 49, 0.25)',
    borderRadius: '8px',
    padding: '10px 12px',
    fontSize: '13px',
    marginBottom: '16px',
    textAlign: 'left'
  },
  notice: {
    color: '#b45309',
    backgroundColor: 'rgba(245, 158, 11, 0.12)',
    border: '1px solid rgba(245, 158, 11, 0.3)',
    borderRadius: '8px',
    padding: '10px 12px',
    fontSize: '12.5px',
    marginBottom: '16px',
    textAlign: 'left'
  }
};

const AuthPage = () => {
  const { user, signIn, sessionLockMessage, clearSessionLockMessage } = useAuth();
  const navigate = useNavigate();
  const location = useLocation();
  const [email, setEmail] = useState('');
  const [password, setPassword] = useState('');
  const [showPassword, setShowPassword] = useState(false);
  const [error, setError] = useState('');
  const [loading, setLoading] = useState(false);
  const [lockoutSeconds, setLockoutSeconds] = useState(0);

  const redirectPath = location.state?.from?.pathname || '/';

  useEffect(() => {
    if (user) {
      navigate(redirectPath, { replace: true });
    }
  }, [user, navigate, redirectPath]);

  useEffect(() => {
    const loginEmail = email.trim().toLowerCase() === 'admin'
      ? 'admin@reportstudio.com'
      : email.trim();
    const state = checkLoginThrottle(loginEmail);
    setLockoutSeconds(state.allowed ? 0 : state.remainingSeconds);
  }, [email]);

  useEffect(() => {
    if (lockoutSeconds <= 0) return undefined;
    const id = window.setInterval(() => {
      setLockoutSeconds((prev) => (prev > 1 ? prev - 1 : 0));
    }, 1000);
    return () => window.clearInterval(id);
  }, [lockoutSeconds]);

  const handleSubmit = async (e) => {
    e.preventDefault();
    if (lockoutSeconds > 0) return;
    setError('');
    if (sessionLockMessage) clearSessionLockMessage();
    setLoading(true);

    try {
      const loginEmail = email.trim().toLowerCase() === 'admin'
        ? 'admin@reportstudio.com'
        : email.trim();

      const res = await signIn(loginEmail, password);
      if (res.lockoutSeconds > 0) {
        setLockoutSeconds(res.lockoutSeconds);
      }
      if (res.error) throw res.error;
      navigate(redirectPath, { replace: true });
    } catch (err) {
      setError(err?.message || 'Invalid credentials. Please try again.');
    } finally {
      setLoading(false);
    }
  };

  return (
    <div style={styles.container}>
      <div style={{ position: 'absolute', top: '24px', right: '24px' }}>
        <ThemeToggle />
      </div>
      <div style={styles.card}>
        <div style={styles.logoWrap}>
          <Lock size={22} />
        </div>
        <div>
          <span style={styles.badge}>
            <ShieldCheck size={12} /> Authorized Staff Portal
          </span>
        </div>
        <h2 style={styles.title}>Report Studio Login</h2>
        <p style={styles.subtitle}>
          Sign in with your authorized university credentials to unlock encrypted directories and report modules.
        </p>

        {sessionLockMessage && (
          <div style={styles.notice} role="status">
            <strong>Security Lock:</strong> {sessionLockMessage}
          </div>
        )}

        {lockoutSeconds > 0 && (
          <div style={styles.error} role="alert">
            <div style={{ display: 'flex', alignItems: 'center', gap: '6px', fontWeight: 700, marginBottom: '2px' }}>
              <ShieldAlert size={15} /> Brute-Force Protection Active
            </div>
            Sign-in temporarily paused. Retry in <strong>{lockoutSeconds}s</strong>.
          </div>
        )}

        {error && lockoutSeconds === 0 && (
          <div style={styles.error} role="alert">{error}</div>
        )}

        <form onSubmit={handleSubmit}>
          <label htmlFor="auth-email" style={styles.fieldLabel}>Email or Username</label>
          <input
            id="auth-email"
            type="text"
            autoComplete="username"
            placeholder="admin or user@domain.com"
            style={styles.input}
            value={email}
            onChange={(e) => setEmail(e.target.value)}
            required
          />

          <label htmlFor="auth-password" style={styles.fieldLabel}>Password</label>
          <div style={styles.passwordWrap}>
            <input
              id="auth-password"
              type={showPassword ? 'text' : 'password'}
              autoComplete="current-password"
              placeholder="Enter password"
              style={{ ...styles.input, marginBottom: 0, paddingRight: '40px' }}
              value={password}
              onChange={(e) => setPassword(e.target.value)}
              required
            />
            <button
              type="button"
              onClick={() => setShowPassword((prev) => !prev)}
              style={styles.eyeBtn}
              aria-label={showPassword ? 'Hide password' : 'Show password'}
              title={showPassword ? 'Hide password' : 'Show password'}
            >
              {showPassword ? <EyeOff size={17} /> : <Eye size={17} />}
            </button>
          </div>

          <button
            style={{ ...styles.button, opacity: (loading || lockoutSeconds > 0) ? 0.65 : 1 }}
            type="submit"
            disabled={loading || lockoutSeconds > 0}
          >
            {lockoutSeconds > 0
              ? `Locked (${lockoutSeconds}s)`
              : (loading ? 'Authenticating...' : 'Sign In')}
          </button>
        </form>

        <div style={styles.securityStrip}>
          <ShieldCheck size={14} /> AES-256-GCM Vault • TLS • Idle Auto-Lock (20m)
        </div>

        <p style={styles.footerNote}>
          Public registration is disabled. Contact the administrator to provision or reset your account.
        </p>
      </div>
    </div>
  );
};

export default AuthPage;
