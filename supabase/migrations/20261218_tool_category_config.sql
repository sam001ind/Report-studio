-- Migration v4: Global Portal Settings (Dynamic Tool Categories & Tool Reassignments)
-- Safe & Idempotent: Run this in Supabase Dashboard -> SQL Editor to sync custom categories across all staff browsers.

CREATE TABLE IF NOT EXISTS public.portal_settings (
  setting_key TEXT PRIMARY KEY,
  setting_value JSONB NOT NULL DEFAULT '{}'::jsonb,
  updated_by TEXT NOT NULL DEFAULT '',
  updated_at TIMESTAMPTZ NOT NULL DEFAULT NOW()
);

ALTER TABLE public.portal_settings ENABLE ROW LEVEL SECURITY;
REVOKE ALL ON public.portal_settings FROM anon;
REVOKE ALL ON public.portal_settings FROM public;

DROP POLICY IF EXISTS "Authorized operators read portal_settings" ON public.portal_settings;
CREATE POLICY "Authorized operators read portal_settings"
  ON public.portal_settings
  FOR SELECT
  TO authenticated
  USING (public.is_authorized_operator());

DROP POLICY IF EXISTS "Admins manage portal_settings" ON public.portal_settings;
CREATE POLICY "Admins manage portal_settings"
  ON public.portal_settings
  FOR ALL
  TO authenticated
  USING (public.is_reportstudio_admin())
  WITH CHECK (public.is_reportstudio_admin());
