import { createContext, useContext, useEffect, useState, useCallback } from 'react';
import { supabase } from '../supabaseClient';

const AuthContext = createContext(null);

export const useAuth = () => useContext(AuthContext);

const SENSITIVE_LOCAL_STORAGE_KEYS = [
  'kannur_user_details_directory',
  'kannur_college_email_directory',
  'reportstudio_college_email_directory'
];

export const AuthProvider = ({ children }) => {
  const [user, setUser] = useState(null);
  const [profile, setProfile] = useState(null);
  const [permissions, setPermissions] = useState(null);
  const [loading, setLoading] = useState(true);

  const loadUserMetadata = useCallback(async (currentUser) => {
    if (!currentUser) {
      setProfile(null);
      setPermissions(null);
      return;
    }

    const isDefaultAdmin = (currentUser.email || '').toLowerCase() === 'admin@reportstudio.com';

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
      // Fallback safely if profile row/RLS is unavailable
    }

    try {
      const { data } = await supabase
        .from('user_permissions')
        .select('*')
        .eq('user_id', currentUser.id)
        .maybeSingle();
      permData = data;
    } catch {
      // Fallback safely if permissions row/RLS is unavailable
    }

    setProfile(
      profData || {
        id: currentUser.id,
        email: currentUser.email,
        is_admin: isDefaultAdmin
      }
    );

    if (isDefaultAdmin || profData?.is_admin) {
      setPermissions({
        user_id: currentUser.id,
        can_access_studio: true,
        can_access_scheduler: true
      });
    } else {
      setPermissions(
        permData || {
          user_id: currentUser.id,
          can_access_studio: true,
          can_access_scheduler: true
        }
      );
    }
  }, []);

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

  const signIn = async (email, password) => {
    const cleanEmail = String(email || '').trim();
    const { data, error } = await supabase.auth.signInWithPassword({
      email: cleanEmail,
      password
    });
    if (!error && data?.user) {
      setUser(data.user);
      await loadUserMetadata(data.user);
    }
    return { data, error };
  };

  const signUp = async () => ({
    data: null,
    error: new Error('Public self-registration is disabled. Please contact your administrator for access.')
  });

  const signOut = async () => {
    if (typeof window !== 'undefined') {
      for (const key of SENSITIVE_LOCAL_STORAGE_KEYS) {
        try {
          localStorage.removeItem(key);
        } catch {
          // ignore storage errors
        }
      }
    }
    setUser(null);
    setProfile(null);
    setPermissions(null);
    await supabase.auth.signOut();
  };

  const value = {
    user,
    profile,
    permissions,
    loading,
    signIn,
    signUp,
    signOut
  };

  return <AuthContext.Provider value={value}>{children}</AuthContext.Provider>;
};
