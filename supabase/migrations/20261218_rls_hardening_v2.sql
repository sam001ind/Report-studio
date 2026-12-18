-- Migration v2: Defense-in-depth RLS lockdown, fail-closed operator authorization, and atomic directory RPCs
-- Run this in Supabase Dashboard -> SQL Editor

-- 1. Strict operator verification helper (admin profile OR explicitly allowlisted operator email OR service_role)
CREATE OR REPLACE FUNCTION public.is_authorized_operator()
RETURNS BOOLEAN
LANGUAGE sql
STABLE
SECURITY DEFINER
SET search_path = public
AS $$
  SELECT COALESCE(
    (SELECT true FROM public.user_profiles WHERE id = auth.uid() AND is_admin = true LIMIT 1),
    (auth.role() = 'service_role')
    OR LOWER(COALESCE(auth.jwt() ->> 'email', '')) IN (
      'abhijiththirutheri@gmail.com',
      'safeedasaneer@gmail.com'
    )
  );
$$;

-- 2. Tighten user_details & master_college_emails (replace broad USING (true) with is_authorized_operator())
ALTER TABLE IF EXISTS public.user_details ENABLE ROW LEVEL SECURITY;
REVOKE ALL ON public.user_details FROM anon;
REVOKE ALL ON public.user_details FROM public;

DROP POLICY IF EXISTS "Authenticated users can read user_details" ON public.user_details;
DROP POLICY IF EXISTS "Authenticated users can insert user_details" ON public.user_details;
DROP POLICY IF EXISTS "Authenticated users can update user_details" ON public.user_details;
DROP POLICY IF EXISTS "Authenticated users can delete user_details" ON public.user_details;
DROP POLICY IF EXISTS "Authorized operators manage user_details" ON public.user_details;
CREATE POLICY "Authorized operators manage user_details"
  ON public.user_details
  FOR ALL
  TO authenticated
  USING (public.is_authorized_operator())
  WITH CHECK (public.is_authorized_operator());

ALTER TABLE IF EXISTS public.master_college_emails ENABLE ROW LEVEL SECURITY;
REVOKE ALL ON public.master_college_emails FROM anon;
REVOKE ALL ON public.master_college_emails FROM public;

DROP POLICY IF EXISTS "Authenticated users can read master_college_emails" ON public.master_college_emails;
DROP POLICY IF EXISTS "Authenticated users can modify master_college_emails" ON public.master_college_emails;
DROP POLICY IF EXISTS "Authorized operators manage master_college_emails" ON public.master_college_emails;
CREATE POLICY "Authorized operators manage master_college_emails"
  ON public.master_college_emails
  FOR ALL
  TO authenticated
  USING (public.is_authorized_operator())
  WITH CHECK (public.is_authorized_operator());

-- 3. Lock down configs and templates per-user + authorized operator only (no anon/cross-user access)
DO $$
BEGIN
  IF to_regclass('public.configs') IS NOT NULL THEN
    ALTER TABLE public.configs ENABLE ROW LEVEL SECURITY;
    REVOKE ALL ON public.configs FROM anon;
    REVOKE ALL ON public.configs FROM public;

    DROP POLICY IF EXISTS "Allow public read" ON public.configs;
    DROP POLICY IF EXISTS "Allow public insert" ON public.configs;
    DROP POLICY IF EXISTS "Enable read access for all users" ON public.configs;
    DROP POLICY IF EXISTS "Enable insert for all users" ON public.configs;
    DROP POLICY IF EXISTS "Enable delete for all users" ON public.configs;
    DROP POLICY IF EXISTS "Operators manage own configs" ON public.configs;

    CREATE POLICY "Operators manage own configs"
      ON public.configs
      FOR ALL
      TO authenticated
      USING (auth.uid()::text = user_id::text AND public.is_authorized_operator())
      WITH CHECK (auth.uid()::text = user_id::text AND public.is_authorized_operator());
  END IF;

  IF to_regclass('public.templates') IS NOT NULL THEN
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
  END IF;
END $$;

-- 4. Tighten security_audit_logs insert so user_id cannot be forged as NULL
ALTER TABLE IF EXISTS public.security_audit_logs ENABLE ROW LEVEL SECURITY;
DROP POLICY IF EXISTS "Authenticated users can insert security audit events" ON public.security_audit_logs;
CREATE POLICY "Authenticated users can insert security audit events"
  ON public.security_audit_logs
  FOR INSERT
  TO authenticated
  WITH CHECK (auth.uid() = user_id AND public.is_authorized_operator());

-- 5. Transactional atomic replacement RPCs (prevents partial directory wipe on mid-sync network failure)
CREATE OR REPLACE FUNCTION public.replace_master_college_emails(p_rows JSONB)
RETURNS INTEGER
LANGUAGE plpgsql
SECURITY DEFINER
SET search_path = public
AS $$
DECLARE
  v_count INTEGER := 0;
BEGIN
  IF NOT public.is_authorized_operator() THEN
    RAISE EXCEPTION 'Unauthorized: operator privilege required';
  END IF;

  DELETE FROM public.master_college_emails;

  IF jsonb_typeof(p_rows) = 'array' AND jsonb_array_length(p_rows) > 0 THEN
    INSERT INTO public.master_college_emails (code, name, email)
    SELECT
      COALESCE(elem ->> 'code', ''),
      COALESCE(elem ->> 'name', ''),
      COALESCE(elem ->> 'email', '')
    FROM jsonb_array_elements(p_rows) AS elem
    WHERE COALESCE(elem ->> 'email', '') <> '';
    GET DIAGNOSTICS v_count = ROW_COUNT;
  END IF;

  RETURN v_count;
END;
$$;

REVOKE ALL ON FUNCTION public.replace_master_college_emails(JSONB) FROM PUBLIC;
REVOKE ALL ON FUNCTION public.replace_master_college_emails(JSONB) FROM anon;
GRANT EXECUTE ON FUNCTION public.replace_master_college_emails(JSONB) TO authenticated;

CREATE OR REPLACE FUNCTION public.replace_user_details(p_rows JSONB)
RETURNS INTEGER
LANGUAGE plpgsql
SECURITY DEFINER
SET search_path = public
AS $$
DECLARE
  v_count INTEGER := 0;
BEGIN
  IF NOT public.is_authorized_operator() THEN
    RAISE EXCEPTION 'Unauthorized: operator privilege required';
  END IF;

  DELETE FROM public.user_details;

  IF jsonb_typeof(p_rows) = 'array' AND jsonb_array_length(p_rows) > 0 THEN
    INSERT INTO public.user_details (
      college_code, college_name, college_district, name, mobile, email, faculty_index
    )
    SELECT
      COALESCE(elem ->> 'collegeCode', elem ->> 'college_code', ''),
      COALESCE(elem ->> 'collegeName', elem ->> 'college_name', ''),
      COALESCE(elem ->> 'collegeDistrict', elem ->> 'college_district', ''),
      COALESCE(elem ->> 'name', ''),
      COALESCE(elem ->> 'mobile', ''),
      COALESCE(elem ->> 'email', ''),
      COALESCE(elem ->> 'facultyIndex', elem ->> 'faculty_index', '')
    FROM jsonb_array_elements(p_rows) AS elem;
    GET DIAGNOSTICS v_count = ROW_COUNT;
  END IF;

  RETURN v_count;
END;
$$;

REVOKE ALL ON FUNCTION public.replace_user_details(JSONB) FROM PUBLIC;
REVOKE ALL ON FUNCTION public.replace_user_details(JSONB) FROM anon;
GRANT EXECUTE ON FUNCTION public.replace_user_details(JSONB) TO authenticated;
