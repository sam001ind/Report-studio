import { useState, useEffect } from 'react';
import { useLocation, useNavigate } from 'react-router-dom';
import { Eye, EyeOff, ShieldCheck, ShieldAlert, Lock } from 'lucide-react';
import { useAuth } from '../context/AuthContext';
import { checkLoginThrottle } from '../utils/securityGuard';
import ThemeToggle from '../components/ThemeToggle';

const styles = {
  container: {
    display: 'flex',
    minHeight: '100vh',
    alignItems: 'center',
    justifyContent: 'center',
    fontFamily: 'var(--font-family, Inter, sans-serif)',
    padding: '24px',
    position: 'relative',
    boxSizing: 'border-box'
  },
  card: {
    backgroundColor: 'var(--panel)',
    borderRadius: '20px',
    border: '1px solid var(--line)',
    boxShadow: 'var(--shadow)',
    width: '100%',
    maxWidth: '430px',
    textAlign: 'center',
    boxSizing: 'border-box',
    overflow: 'hidden'
  },
  topBar: {
    height: '4px',
    width: '100%',
    background: 'linear-gradient(90deg, var(--accent) 0%, var(--accent-secondary, #2563eb) 100%)'
  },
  cardBody: {
    padding: '34px 34px 32px'
  },
  logoBadge: {
    display: 'inline-flex',
    alignItems: 'center',
    justifyContent: 'center',
    width: '50px',
    height: '50px',
    borderRadius: '14px',
    fontWeight: 800,
    fontSize: '18px',
    letterSpacing: '-0.5px',
    marginBottom: '14px'
  },
  pillBadge: {
    display: 'inline-flex',
    alignItems: 'center',
    gap: '6px',
    padding: '4px 11px',
    borderRadius: '999px',
    backgroundColor: 'var(--accent-soft)',
    color: 'var(--accent-glow, var(--accent))',
    fontSize: '11px',
    fontWeight: 700,
    marginBottom: '12px',
    letterSpacing: '0.35px',
    textTransform: 'uppercase'
  },
  title: {
    margin: '0 0 8px 0',
    color: 'var(--ink)',
    fontSize: '23px',
    fontWeight: 800,
    letterSpacing: '-0.02em'
  },
  subtitle: {
    color: 'var(--muted)',
    fontSize: '13.5px',
    lineHeight: 1.55,
    margin: '0 0 24px 0'
  },
  fieldLabel: {
    display: 'block',
    textAlign: 'left',
    fontSize: '12px',
    fontWeight: 600,
    color: 'var(--ink)',
    marginBottom: '6px'
  },
  input: {
    width: '100%',
    padding: '11px 14px',
    marginBottom: '15px',
    backgroundColor: 'var(--surface-subtle, var(--bg))',
    border: '1px solid var(--line)',
    borderRadius: '10px',
    color: 'var(--ink)',
    fontSize: '14px',
    boxSizing: 'border-box'
  },
  passwordWrap: {
    position: 'relative',
    marginBottom: '20px'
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
    padding: '4px',
    boxShadow: 'none'
  },
  button: {
    width: '100%',
    padding: '12px 16px',
    background: 'linear-gradient(135deg, var(--accent) 0%, var(--accent-secondary, #2563eb) 100%)',
    color: '#ffffff',
    border: 'none',
    borderRadius: '10px',
    fontSize: '14.5px',
    cursor: 'pointer',
    fontWeight: 700,
    marginBottom: '16px',
    display: 'inline-flex',
    alignItems: 'center',
    justifyContent: 'center',
    gap: '8px',
    boxShadow: '0 8px 18px -6px rgba(13, 110, 138, 0.5)'
  },
  securityStrip: {
    padding: '9px 12px',
    borderRadius: '9px',
    backgroundColor: 'rgba(16, 185, 129, 0.09)',
    border: '1px solid rgba(16, 185, 129, 0.24)',
    color: '#10b981',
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
    color: '#ef4444',
    backgroundColor: 'rgba(239, 68, 68, 0.1)',
    border: '1px solid rgba(239, 68, 68, 0.28)',
    borderRadius: '10px',
    padding: '10px 12px',
    fontSize: '13px',
    marginBottom: '16px',
    textAlign: 'left'
  },
  notice: {
    color: '#f59e0b',
    backgroundColor: 'rgba(245, 158, 11, 0.11)',
    border: '1px solid rgba(245, 158, 11, 0.28)',
    borderRadius: '10px',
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
    const loginEmail = email.trim().toLowerCase();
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
      const loginEmail = email.trim().toLowerCase();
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
    <div style={styles.container} className="og-auth-mesh">
      <div style={{ position: 'absolute', top: '20px', right: '24px' }}>
        <ThemeToggle />
      </div>
      <div style={styles.card}>
        <div style={styles.topBar} />
        <div style={styles.cardBody}>
          <div style={styles.logoBadge} className="og-brand-mark">
            OG
          </div>
          <div>
            <span style={styles.pillBadge}>
              <ShieldCheck size={12} /> Authorized Staff Portal
            </span>
          </div>
          <h2 style={styles.title}>OpsGrid Workbench Login</h2>
          <p style={styles.subtitle}>
            Sign in with your authorized credentials to unlock encrypted directories and report modules.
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
            <label htmlFor="auth-email" style={styles.fieldLabel}>Authorized Email</label>
            <input
              id="auth-email"
              type="email"
              autoComplete="email"
              placeholder="name@gmail.com"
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
                style={{ ...styles.input, marginBottom: 0, paddingRight: '42px' }}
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
              <Lock size={15} />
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
    </div>
  );
};

export default AuthPage;
