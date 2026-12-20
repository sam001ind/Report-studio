import { useEffect, useState } from 'react';
import { useParams, Link } from 'react-router-dom';
import ThemeToggle from '../components/ThemeToggle';
import { ExternalLink, RefreshCw, AlertCircle } from 'lucide-react';
import { supabase } from '../supabaseClient';
import { sanitizeSafeHttpUrl } from '../utils/securityGuard';
import { getEncryptedStorageItem } from '../utils/securityCrypto';
import { useAuth } from '../context/AuthContext';

const STORAGE_KEY = 'rs_short_urls_history';

const UrlRedirectHandler = () => {
  const { code } = useParams();
  const { vaultReady } = useAuth() || {};
  const [status, setStatus] = useState('Resolving short link...');
  const [error, setError] = useState('');
  const [targetUrl, setTargetUrl] = useState('');

  useEffect(() => {
    const resolveLink = async () => {
      if (!code) {
        setError('No short link code provided.');
        return;
      }

      // 1. Check encrypted browser storage history
      if (vaultReady) {
        try {
          const list = await getEncryptedStorageItem(STORAGE_KEY);
          const found = Array.isArray(list) ? list.find(i => i.slug === code || i.id === code) : null;
          const safeUrl = found?.longUrl ? sanitizeSafeHttpUrl(found.longUrl) : null;
          if (safeUrl) {
            setTargetUrl(safeUrl);
            setStatus(`Redirecting to ${safeUrl}...`);
            window.location.href = safeUrl;
            return;
          }
        } catch {
          // continue
        }
      }

      // 2. Check authenticated Supabase configs table
      try {
        const { data, error: sbErr } = await supabase
          .from('configs')
          .select('config_data')
          .eq('name', `shortlink_${code}`)
          .maybeSingle();

        const safeUrl = !sbErr && data?.config_data?.longUrl ? sanitizeSafeHttpUrl(data.config_data.longUrl) : null;
        if (safeUrl) {
          setTargetUrl(safeUrl);
          setStatus(`Redirecting to ${safeUrl}...`);
          window.location.href = safeUrl;
          return;
        }
      } catch {
        // continue
      }

      setError(`Could not find a destination for short code "/s/${code}". The link may have expired or was created in another browser session.`);
    };

    resolveLink();
  }, [code, vaultReady]);

  return (
    <div className="og-auth-mesh" style={{ minHeight: '100vh', display: 'flex', alignItems: 'center', justifyContent: 'center', padding: '68px 20px 28px', background: 'var(--bg)', color: 'var(--ink)', fontFamily: 'var(--font-family)', position: 'relative' }}>
      <div style={{ position: 'absolute', top: '16px', right: '20px', zIndex: 5 }}>
        <ThemeToggle />
      </div>
      <div className="card" style={{ maxWidth: '480px', width: '100%', padding: '36px', textAlign: 'center', borderRadius: '18px', boxShadow: 'var(--shadow)' }}>
        
        {!error ? (
          <div>
            <RefreshCw size={36} color="var(--accent)" className="spin" style={{ margin: '0 auto 16px' }} />
            <h2 style={{ fontSize: '20px', fontWeight: 800, marginBottom: '8px' }}>Opening Short Link</h2>
            <p style={{ color: 'var(--muted)', fontSize: '14px', margin: '0 0 20px 0' }}>
              {status}
            </p>
            {targetUrl && (
              <a 
                href={targetUrl} 
                style={{ display: 'inline-flex', alignItems: 'center', gap: '6px', fontSize: '13px', color: 'var(--accent)', fontWeight: 600 }}
              >
                Click here if you are not redirected automatically <ExternalLink size={14} />
              </a>
            )}
          </div>
        ) : (
          <div>
            <AlertCircle size={40} color="var(--danger)" style={{ margin: '0 auto 16px' }} />
            <h2 style={{ fontSize: '20px', fontWeight: 800, color: 'var(--danger)', marginBottom: '8px' }}>Link Not Found</h2>
            <p style={{ color: 'var(--muted)', fontSize: '13.5px', lineHeight: '1.5', margin: '0 0 24px 0' }}>
              {error}
            </p>
            <div style={{ display: 'flex', justifyContent: 'center', gap: '12px' }}>
              <Link to="/shortener" className="button" style={{ fontSize: '13.5px' }}>
                Go to URL Shortener
              </Link>
              <Link to="/" className="button secondary" style={{ fontSize: '13.5px' }}>
                Home Portal
              </Link>
            </div>
          </div>
        )}

      </div>
    </div>
  );
};

export default UrlRedirectHandler;
