import { createContext, useContext, useEffect, useState, useCallback, useRef } from 'react';
import { supabase } from '../supabaseClient';
import {
  unlockSessionVault,
  lockAndPurgeSessionVault
} from '../utils/securityCrypto';
import {
  checkLoginThrottle,
  recordFailedLogin,
  clearLoginFailures,
  logSecurityEvent
} from '../utils/securityGuard';
import { setActivityUser, endActivitySession } from '../utils/activityLog';

const AuthContext = createContext(null);

export const useAuth = () => useContext(AuthContext);

export const AUTHORIZED_EMAIL_DIGESTS = new Set([
  '0e3863e1fcb1906bbbcfdb1ac4da2e21cd4d65c4237fec3f2568633857f82dcb',
  '5b1dbf5d4f0e03e2215703a2250683a5b3b6ecda79c4201667767c8a9d939983'
]);

const sha256Hex = async (text) => {
  const cryptoObj = typeof globalThis !== 'undefined' ? globalThis.crypto : null;
  if (!cryptoObj?.subtle) return '';
  const data = new TextEncoder().encode(String(text || '').trim().toLowerCase());
  const hashBuf = await cryptoObj.subtle.digest('SHA-256', data);
  return Array.from(new Uint8Array(hashBuf))
    .map((b) => b.toString(16).padStart(2, '0'))
    .join('');
};

export const isAuthorizedEmail = async (email) => {
  const digest = await sha256Hex(email);
  return AUTHORIZED_EMAIL_DIGESTS.has(digest);
};

export const SENSITIVE_LOCAL_STORAGE_KEYS = [
  'kannur_user_details_directory',
  'kannur_college_email_directory',
  'reportstudio_college_email_directory',
  'report_studio_custom_lookups_v2',
  'report_studio_custom_lookups',
  'admission_lookups_v2',
  'admission_lookups_v1',
  'saved_configs',
  'saved_templates',
  'rs_short_urls_history',
  'opsgrid_student_course_selections_v1'
];

const IDLE_TIMEOUT_MS = 20 * 60 * 1000; // 20 minutes inactivity auto-lock
const IDLE_WARNING_MS = 60 * 1000; // warn during final 60 seconds

export const AuthProvider = ({ children }) => {
  const [user, setUser] = useState(null);
  const [profile, setProfile] = useState(null);
  const [permissions, setPermissions] = useState(null);
  const [vaultReady, setVaultReady] = useState(false);
  const [loading, setLoading] = useState(true);
  const [idleWarningSeconds, setIdleWarningSeconds] = useState(null);
  const [sessionLockMessage, setSessionLockMessage] = useState('');

  const lastActivityRef = useRef(0);
  const activeUserRef = useRef(null);

  const loadUserMetadata = useCallback(async (currentUser) => {
    if (!currentUser) {
      setUser(null);
      setProfile(null);
      setPermissions(null);
      setVaultReady(false);
      lockAndPurgeSessionVault(SENSITIVE_LOCAL_STORAGE_KEYS);
      return { authorized: false };
    }

    const isBootstrapAdmin = await isAuthorizedEmail(currentUser.email);

    // 1. Primary server-authoritative access check (authorized_staff_access + user_profiles + user_permissions)
    try {
      const { data: rpcData, error: rpcErr } = await supabase.rpc('get_my_access_profile');
      if (!rpcErr && rpcData && typeof rpcData === 'object') {
        if (!rpcData.authorized) {
          setActivityUser(currentUser);
          logSecurityEvent(supabase, {
            eventType: 'UNAUTHORIZED_ACCOUNT_BLOCKED',
            userId: currentUser.id,
            email: currentUser.email,
            severity: 'high',
            detail: rpcData.reason === 'disabled'
              ? 'Session rejected: account disabled by administrator'
              : 'Session rejected: account not in authorized staff allowlist'
          });
          supabase.auth.signOut().catch(() => {});
          setUser(null);
          setProfile(null);
          setPermissions(null);
          setVaultReady(false);
          lockAndPurgeSessionVault(SENSITIVE_LOCAL_STORAGE_KEYS);
          return { authorized: false, reason: rpcData.reason || 'unauthorized' };
        }

        await unlockSessionVault(currentUser.id);
        setVaultReady(true);

        setProfile({
          id: currentUser.id,
          email: rpcData.email || currentUser.email,
          full_name: rpcData.full_name || '',
          is_admin: Boolean(rpcData.is_admin || isBootstrapAdmin),
          is_active: rpcData.is_active !== false
        });

        setPermissions({
          user_id: currentUser.id,
          can_access_studio: Boolean(rpcData.is_admin || isBootstrapAdmin || rpcData.can_access_studio),
          can_access_scheduler: Boolean(rpcData.is_admin || isBootstrapAdmin || rpcData.can_access_scheduler),
          allowed_tools: Array.isArray(rpcData.allowed_tools) ? rpcData.allowed_tools : null
        });
        return { authorized: true };
      }
    } catch {
      // Fall back to direct profile/permissions lookup when RPC migration is pending
    }

    // 2. Fallback lookup if get_my_access_profile RPC has not been installed yet
    let profData = null;
    let permData = null;

    try {
      const { data } = await supabase
        .from('user_profiles')
        .select('*')
        .eq('id', currentUser.id)
        .maybeSingle();
      profData = data;
    } catch {
      // Safe fallback if profile RLS restricts read
    }

    try {
      const { data } = await supabase
        .from('user_permissions')
        .select('*')
        .eq('user_id', currentUser.id)
        .maybeSingle();
      permData = data;
    } catch {
      // Safe fallback
    }

    const activeFlag = profData?.is_active !== false;
    const isAuthorizedFallback = Boolean((profData && activeFlag) || isBootstrapAdmin);
    if (!isAuthorizedFallback) {
      setActivityUser(currentUser);
      logSecurityEvent(supabase, {
        eventType: 'UNAUTHORIZED_ACCOUNT_BLOCKED',
        userId: currentUser.id,
        email: currentUser.email,
        severity: 'high',
        detail: 'Session rejected: account disabled or not authorized'
      });
      supabase.auth.signOut().catch(() => {});
      setUser(null);
      setProfile(null);
      setPermissions(null);
      setVaultReady(false);
      lockAndPurgeSessionVault(SENSITIVE_LOCAL_STORAGE_KEYS);
      return { authorized: false };
    }

    await unlockSessionVault(currentUser.id);
    setVaultReady(true);

    setProfile(
      profData || {
        id: currentUser.id,
        email: currentUser.email,
        full_name: '',
        is_admin: isBootstrapAdmin,
        is_active: true
      }
    );

    if (isBootstrapAdmin || profData?.is_admin) {
      setPermissions({
        user_id: currentUser.id,
        can_access_studio: true,
        can_access_scheduler: true,
        allowed_tools: null
      });
    } else {
      setPermissions(
        permData || {
          user_id: currentUser.id,
          can_access_studio: false,
          can_access_scheduler: false,
          allowed_tools: []
        }
      );
    }
    return { authorized: true };
  }, []);

  const performSignOut = useCallback(async ({ reason = 'LOGOUT', lockNotice = '' } = {}) => {
    const prevUser = activeUserRef.current;
    if (prevUser) {
      await logSecurityEvent(supabase, {
        eventType: reason,
        userId: prevUser.id,
        email: prevUser.email,
        severity: reason === 'IDLE_TIMEOUT' ? 'warning' : 'info',
        detail: reason === 'IDLE_TIMEOUT'
          ? 'Session auto-locked and encrypted caches wiped after 20m inactivity'
          : 'User signed out and encrypted session vault wiped'
      });
    }

    endActivitySession();
    lockAndPurgeSessionVault(SENSITIVE_LOCAL_STORAGE_KEYS);
    setVaultReady(false);
    setIdleWarningSeconds(null);
    setUser(null);
    setProfile(null);
    setPermissions(null);
    if (lockNotice) setSessionLockMessage(lockNotice);
    try {
      await supabase.auth.signOut();
    } catch {
      // Ensure local state stays signed out even if network is unavailable
    }
  }, []);

  const resetIdleTimer = useCallback(() => {
    lastActivityRef.current = Date.now();
    setIdleWarningSeconds(null);
  }, []);

  useEffect(() => {
    activeUserRef.current = user;
    if (user) setActivityUser(user);
  }, [user]);

  useEffect(() => {
    let active = true;

    supabase.auth
      .getSession()
      .then(async ({ data: { session } }) => {
        if (!active) return;
        const currentUser = session?.user ?? null;
        setUser(currentUser);
        await loadUserMetadata(currentUser);
      })
      .finally(() => {
        if (active) setLoading(false);
      });

    const {
      data: { subscription }
    } = supabase.auth.onAuthStateChange((_event, session) => {
      const currentUser = session?.user ?? null;
      setUser(currentUser);
      loadUserMetadata(currentUser);
      setLoading(false);
    });

    return () => {
      active = false;
      subscription.unsubscribe();
    };
  }, [loadUserMetadata]);

  // Inactivity Auto-Lock Monitor (only active while signed in)
  useEffect(() => {
    if (!user) {
      setIdleWarningSeconds(null);
      return undefined;
    }

    lastActivityRef.current = Date.now();
    const markActivity = () => {
      lastActivityRef.current = Date.now();
      setIdleWarningSeconds((prev) => (prev !== null ? null : prev));
    };

    const events = ['mousemove', 'keydown', 'mousedown', 'touchstart', 'scroll'];
    events.forEach((evt) => window.addEventListener(evt, markActivity, { passive: true }));

    const timer = window.setInterval(() => {
      const elapsed = Date.now() - lastActivityRef.current;
      const remaining = IDLE_TIMEOUT_MS - elapsed;
      if (remaining <= 0) {
        performSignOut({
          reason: 'IDLE_TIMEOUT',
          lockNotice: 'Your session was automatically locked and local caches cleared due to 20 minutes of inactivity.'
        });
      } else if (remaining <= IDLE_WARNING_MS) {
        setIdleWarningSeconds(Math.max(1, Math.ceil(remaining / 1000)));
      }
    }, 1000);

    return () => {
      events.forEach((evt) => window.removeEventListener(evt, markActivity));
      window.clearInterval(timer);
    };
  }, [user, performSignOut]);

  const signIn = async (email, password) => {
    const cleanEmail = String(email || '').trim().toLowerCase();
    const throttle = checkLoginThrottle(cleanEmail);
    if (!throttle.allowed) {
      await logSecurityEvent(supabase, {
        eventType: 'LOCKOUT_BLOCKED',
        email: cleanEmail,
        severity: 'high',
        detail: `Blocked login attempt during active brute-force cooldown (${throttle.remainingSeconds}s left)`
      });
      return {
        data: null,
        error: new Error(`Too many failed login attempts. Try again in ${throttle.remainingSeconds} seconds.`),
        lockoutSeconds: throttle.remainingSeconds
      };
    }

    const { data, error } = await supabase.auth.signInWithPassword({
      email: cleanEmail,
      password
    });

    if (error || !data?.user) {
      const failState = recordFailedLogin(cleanEmail);
      await logSecurityEvent(supabase, {
        eventType: failState.locked ? 'LOCKOUT_TRIGGERED' : 'LOGIN_FAILED',
        email: cleanEmail,
        severity: failState.locked ? 'high' : 'warning',
        detail: failState.locked
          ? `Account locked for ${failState.remainingSeconds}s after ${failState.attempts} failed attempts`
          : `Invalid sign-in attempt #${failState.attempts}`
      });
      const msg = failState.locked
        ? `Invalid credentials. Brute-force protection activated for ${failState.remainingSeconds}s.`
        : (error?.message || 'Invalid credentials.');
      return {
        data: null,
        error: new Error(msg),
        lockoutSeconds: failState.remainingSeconds
      };
    }

    const accessCheck = await loadUserMetadata(data.user);
    if (!accessCheck?.authorized) {
      const failState = recordFailedLogin(cleanEmail);
      return {
        data: null,
        error: new Error(
          accessCheck?.reason === 'disabled'
            ? 'Your account has been disabled by an administrator.'
            : 'This account is not authorized to access OpsGrid Workbench.'
        ),
        lockoutSeconds: failState.remainingSeconds
      };
    }

    clearLoginFailures(cleanEmail);
    setSessionLockMessage('');
    lastActivityRef.current = Date.now();
    setUser(data.user);
    setActivityUser(data.user);
    await logSecurityEvent(supabase, {
      eventType: 'LOGIN_SUCCESS',
      userId: data.user.id,
      email: data.user.email,
      severity: 'info',
      detail: 'Authenticated via Supabase Auth and unlocked AES-256-GCM session vault'
    });
    return { data, error: null, lockoutSeconds: 0 };
  };

  const signUp = async () => ({
    data: null,
    error: new Error('Public self-registration is disabled. Please contact your administrator for access.')
  });

  const signOut = async () => performSignOut({ reason: 'LOGOUT' });

  const value = {
    user,
    profile,
    permissions,
    vaultReady,
    loading,
    idleWarningSeconds,
    sessionLockMessage,
    clearSessionLockMessage: () => setSessionLockMessage(''),
    resetIdleTimer,
    refreshAccessMetadata: () => (activeUserRef.current ? loadUserMetadata(activeUserRef.current) : Promise.resolve()),
    signIn,
    signUp,
    signOut
  };

  return <AuthContext.Provider value={value}>{children}</AuthContext.Provider>;
};
