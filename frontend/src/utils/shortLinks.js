import { supabase } from '../supabaseClient';
import { sanitizeSafeHttpUrl } from './securityGuard';

const SLUG_CHARS = 'abcdefghjkmnpqrstuvwxyz23456789';

export const randomSlug = (length = 7) =>
  Array.from(crypto.getRandomValues(new Uint32Array(length)), (n) => SLUG_CHARS[n % SLUG_CHARS.length]).join('');

export const inAppShortUrl = (slug) =>
  `${window.location.origin}${window.location.pathname.replace(/\/+$/, '')}/#/s/${slug}`;

/** A web address with http(s), or null. "www.example.com/x" gets https:// in front. */
export const normalizeLongUrl = (value) => {
  const text = String(value ?? '').trim();
  if (!text) return null;
  const withScheme = /^https?:\/\//i.test(text) ? text : `https://${text}`;
  const safe = sanitizeSafeHttpUrl(withScheme);
  return safe && /^https?:\/\/(?:[^/?#]*\.[^/?#]+|localhost|\[)/i.test(safe) && !/\s/.test(text) ? safe : null;
};

/**
 * Looks a code up for anyone, signed in or not, through the database function of
 * supabase/migrations/20270101000000_short_links.sql.
 * `available` is false while that function has not been added to the database.
 */
export const lookUpPublicLink = async (slug) => {
  try {
    const { data, error } = await supabase.rpc('resolve_short_link', { p_code: slug });
    if (error) return { available: false, url: null };
    return { available: true, url: typeof data === 'string' ? sanitizeSafeHttpUrl(data) : null };
  } catch {
    return { available: false, url: null };
  }
};

/** A link that this account saved itself; the first one wins when a code was used twice. */
export const lookUpOwnLink = async (slug) => {
  try {
    const { data, error } = await supabase
      .from('configs')
      .select('config_data')
      .eq('name', `shortlink_${slug}`)
      .order('created_at', { ascending: true })
      .limit(1);
    return error ? null : sanitizeSafeHttpUrl(data?.[0]?.config_data?.longUrl ?? '');
  } catch {
    return null;
  }
};

/** Saves links to the account. Throws when the database refuses. */
export const saveLinks = async (entries, userId) => {
  for (let i = 0; i < entries.length; i += 200) {
    const { error } = await supabase.from('configs').insert(
      entries.slice(i, i + 200).map((entry) => ({
        name: `shortlink_${entry.slug}`,
        config_data: entry,
        user_id: userId,
        created_at: new Date().toISOString()
      }))
    );
    if (error) throw new Error(error.message);
  }
};

const withTimeout = (url, init = {}) => fetch(url, { ...init, signal: AbortSignal.timeout(15000) });

/** Asks TinyURL or CleanURI for a short link. Throws when the service gives none. */
export const shortenWithService = async (service, longUrl) => {
  const name = service === 'tinyurl' ? 'TinyURL' : 'CleanURI';
  let short = '';
  try {
    if (service === 'tinyurl') {
      const resp = await withTimeout(`https://tinyurl.com/api-create.php?url=${encodeURIComponent(longUrl)}`);
      if (resp.ok) short = (await resp.text()).trim();
    } else {
      const resp = await withTimeout('https://cleanuri.com/api/v1/shorten', {
        method: 'POST',
        headers: { 'Content-Type': 'application/x-www-form-urlencoded' },
        body: `url=${encodeURIComponent(longUrl)}`
      });
      short = (await resp.json())?.result_url || '';
    }
  } catch {
    // reported below
  }
  if (!/^https?:\/\/\S+$/.test(short)) throw new Error(`${name} did not give a short link. Try again, or choose another service.`);
  return short;
};

/** A QR code as a PNG data URL, drawn in the browser. */
export const qrDataUrl = async (text, size = 700) => {
  const { default: QRCode } = await import('qrcode');
  return QRCode.toDataURL(text, { width: size, margin: 2, errorCorrectionLevel: 'M' });
};
