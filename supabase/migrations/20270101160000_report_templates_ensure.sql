-- Ensures public.templates exists with RLS and case-insensitive per-user name index
-- Safe and idempotent to run on existing Supabase projects.

CREATE TABLE IF NOT EXISTS public.templates (
  id uuid PRIMARY KEY DEFAULT gen_random_uuid(),
  user_id uuid NOT NULL,
  name text NOT NULL,
  layout_data jsonb NOT NULL DEFAULT '{}'::jsonb,
  created_at timestamptz NOT NULL DEFAULT now(),
  updated_at timestamptz NOT NULL DEFAULT now()
);

ALTER TABLE public.templates
  ADD COLUMN IF NOT EXISTS updated_at timestamptz NOT NULL DEFAULT now();

CREATE INDEX IF NOT EXISTS idx_templates_user_name_lower
  ON public.templates (user_id, lower(name));

ALTER TABLE public.templates ENABLE ROW LEVEL SECURITY;
REVOKE ALL ON public.templates FROM anon;
REVOKE ALL ON public.templates FROM public;

DROP POLICY IF EXISTS "Allow public read" ON public.templates;
DROP POLICY IF EXISTS "Allow public insert" ON public.templates;
DROP POLICY IF EXISTS "Enable read access for all users" ON public.templates;
DROP POLICY IF EXISTS "Enable insert for all users" ON public.templates;
DROP POLICY IF EXISTS "Enable delete for all users" ON public.templates;
DROP POLICY IF EXISTS "Operators manage own templates" ON public.templates;

CREATE POLICY "Operators manage own templates"
  ON public.templates
  FOR ALL
  TO authenticated
  USING (auth.uid()::text = user_id::text AND public.is_authorized_operator())
  WITH CHECK (auth.uid()::text = user_id::text AND public.is_authorized_operator());
