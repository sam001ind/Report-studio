-- Short links that anyone can open (URL Shortener).
-- Safe & Idempotent: run this in Supabase Dashboard -> SQL Editor.
--
-- The links are rows of public.configs named 'shortlink_<code>', which only their maker can read.
-- This function gives out one thing only: the web address behind a code that the caller already has.
-- It cannot list links, and it shows nothing else from public.configs.

CREATE OR REPLACE FUNCTION public.resolve_short_link(p_code TEXT)
RETURNS TEXT
LANGUAGE sql
STABLE
SECURITY DEFINER
SET search_path = ''
AS $$
  SELECT c.config_data ->> 'longUrl'
  FROM public.configs AS c
  WHERE p_code ~ '^[A-Za-z0-9_-]{1,100}$'
    AND c.name = 'shortlink_' || p_code
    AND c.config_data ->> 'longUrl' ~* '^https?://'
  ORDER BY c.created_at ASC   -- the first maker of a code keeps it
  LIMIT 1;
$$;

REVOKE ALL ON FUNCTION public.resolve_short_link(TEXT) FROM public;
GRANT EXECUTE ON FUNCTION public.resolve_short_link(TEXT) TO anon, authenticated;

NOTIFY pgrst, 'reload schema';
