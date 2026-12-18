-- Migration v3: Staff User Management (Add / Edit / Enable-Disable / Delete) & Per-Tool Permissions
-- Run this in Supabase Dashboard -> SQL Editor

-- 1. Ensure user_profiles & user_permissions exist and include new columns
CREATE TABLE IF NOT EXISTS public.user_profiles (
  id UUID PRIMARY KEY,
  email TEXT NOT NULL DEFAULT '',
  full_name TEXT NOT NULL DEFAULT '',
  is_admin BOOLEAN NOT NULL DEFAULT false,
  is_active BOOLEAN NOT NULL DEFAULT true,
  created_at TIMESTAMPTZ NOT NULL DEFAULT NOW()
);

ALTER TABLE public.user_profiles ADD COLUMN IF NOT EXISTS full_name TEXT NOT NULL DEFAULT '';
ALTER TABLE public.user_profiles ADD COLUMN IF NOT EXISTS is_active BOOLEAN NOT NULL DEFAULT true;

CREATE TABLE IF NOT EXISTS public.user_permissions (
  user_id UUID PRIMARY KEY,
  can_access_studio BOOLEAN NOT NULL DEFAULT false,
  can_access_scheduler BOOLEAN NOT NULL DEFAULT false,
  allowed_tools JSONB NULL,
  updated_at TIMESTAMPTZ NOT NULL DEFAULT NOW()
);

ALTER TABLE public.user_permissions ADD COLUMN IF NOT EXISTS allowed_tools JSONB NULL;
ALTER TABLE public.user_permissions ADD COLUMN IF NOT EXISTS updated_at TIMESTAMPTZ NOT NULL DEFAULT NOW();

-- 2. Master authorized staff directory (keyed by lowercase email so admins can pre-assign tools before first login)
CREATE TABLE IF NOT EXISTS public.authorized_staff_access (
  email TEXT PRIMARY KEY,
  full_name TEXT NOT NULL DEFAULT '',
  is_admin BOOLEAN NOT NULL DEFAULT false,
  is_active BOOLEAN NOT NULL DEFAULT true,
  can_access_studio BOOLEAN NOT NULL DEFAULT false,
  can_access_scheduler BOOLEAN NOT NULL DEFAULT false,
  allowed_tools JSONB NULL,
  user_id UUID NULL,
  updated_at TIMESTAMPTZ NOT NULL DEFAULT NOW()
);

ALTER TABLE public.authorized_staff_access ENABLE ROW LEVEL SECURITY;
REVOKE ALL ON public.authorized_staff_access FROM anon;
REVOKE ALL ON public.authorized_staff_access FROM public;

-- Seed primary administrators (idempotent)
INSERT INTO public.authorized_staff_access (
  email, full_name, is_admin, is_active, can_access_studio, can_access_scheduler, allowed_tools
)
VALUES
  ('abhijiththirutheri@gmail.com', 'Abhijith T', true, true, true, true, NULL),
  ('safeedasaneer@gmail.com', 'Safeeda Saneer', true, true, true, true, NULL)
ON CONFLICT (email) DO NOTHING;

-- Backfill user_profiles / existing auth.users links into authorized_staff_access
INSERT INTO public.authorized_staff_access (
  email, full_name, is_admin, is_active, can_access_studio, can_access_scheduler, allowed_tools, user_id
)
SELECT DISTINCT ON (LOWER(TRIM(up.email)))
  LOWER(TRIM(up.email)),
  COALESCE(up.full_name, ''),
  COALESCE(up.is_admin, false),
  COALESCE(up.is_active, true),
  COALESCE(pm.can_access_studio, false),
  COALESCE(pm.can_access_scheduler, false),
  pm.allowed_tools,
  up.id
FROM public.user_profiles up
LEFT JOIN public.user_permissions pm ON pm.user_id = up.id
WHERE COALESCE(TRIM(up.email), '') <> ''
ORDER BY LOWER(TRIM(up.email)), up.is_admin DESC, up.created_at DESC
ON CONFLICT (email) DO UPDATE SET
  user_id = COALESCE(public.authorized_staff_access.user_id, EXCLUDED.user_id);

UPDATE public.authorized_staff_access asa
SET user_id = au.id
FROM auth.users au
WHERE asa.user_id IS NULL
  AND LOWER(COALESCE(au.email, '')) = asa.email;

-- 3. Update security helpers so Admin UI accounts also pass RLS & admin checks cleanly
CREATE OR REPLACE FUNCTION public.is_reportstudio_admin()
RETURNS BOOLEAN
LANGUAGE plpgsql
STABLE
SECURITY DEFINER
SET search_path = public
AS $$
DECLARE
  v_email TEXT := LOWER(COALESCE(auth.jwt() ->> 'email', ''));
  v_admin BOOLEAN := false;
BEGIN
  IF v_email IN ('abhijiththirutheri@gmail.com', 'safeedasaneer@gmail.com') THEN
    RETURN true;
  END IF;

  SELECT COALESCE(
    (SELECT true FROM public.authorized_staff_access WHERE email = v_email AND is_active = true AND is_admin = true LIMIT 1),
    (SELECT is_admin FROM public.user_profiles WHERE id = auth.uid() AND COALESCE(is_active, true) = true LIMIT 1),
    false
  ) INTO v_admin;

  RETURN COALESCE(v_admin, false);
END;
$$;

CREATE OR REPLACE FUNCTION public.is_authorized_operator()
RETURNS BOOLEAN
LANGUAGE plpgsql
STABLE
SECURITY DEFINER
SET search_path = public
AS $$
DECLARE
  v_email TEXT := LOWER(COALESCE(auth.jwt() ->> 'email', ''));
  v_allowed BOOLEAN := false;
BEGIN
  IF auth.role() = 'service_role' THEN
    RETURN true;
  END IF;

  IF v_email IN ('abhijiththirutheri@gmail.com', 'safeedasaneer@gmail.com') THEN
    RETURN true;
  END IF;

  SELECT EXISTS (
    SELECT 1
    FROM public.authorized_staff_access
    WHERE email = v_email
      AND is_active = true
  ) INTO v_allowed;

  IF v_allowed THEN
    RETURN true;
  END IF;

  RETURN public.is_reportstudio_admin();
END;
$$;

-- RLS policies for authorized_staff_access, user_profiles, user_permissions
DROP POLICY IF EXISTS "Staff read own access or admin reads all" ON public.authorized_staff_access;
CREATE POLICY "Staff read own access or admin reads all"
  ON public.authorized_staff_access
  FOR SELECT
  TO authenticated
  USING (
    email = LOWER(COALESCE(auth.jwt() ->> 'email', ''))
    OR public.is_reportstudio_admin()
  );

DROP POLICY IF EXISTS "Admins manage authorized_staff_access" ON public.authorized_staff_access;
CREATE POLICY "Admins manage authorized_staff_access"
  ON public.authorized_staff_access
  FOR ALL
  TO authenticated
  USING (public.is_reportstudio_admin())
  WITH CHECK (public.is_reportstudio_admin());

ALTER TABLE public.user_profiles ENABLE ROW LEVEL SECURITY;
REVOKE ALL ON public.user_profiles FROM anon;
REVOKE ALL ON public.user_profiles FROM public;

DROP POLICY IF EXISTS "Allow public read" ON public.user_profiles;
DROP POLICY IF EXISTS "Authenticated users can read user_profiles" ON public.user_profiles;
CREATE POLICY "Authenticated users can read user_profiles"
  ON public.user_profiles
  FOR SELECT
  TO authenticated
  USING (auth.uid() = id OR public.is_reportstudio_admin());

DROP POLICY IF EXISTS "Admins manage user_profiles" ON public.user_profiles;
CREATE POLICY "Admins manage user_profiles"
  ON public.user_profiles
  FOR ALL
  TO authenticated
  USING (public.is_reportstudio_admin())
  WITH CHECK (public.is_reportstudio_admin());

ALTER TABLE public.user_permissions ENABLE ROW LEVEL SECURITY;
REVOKE ALL ON public.user_permissions FROM anon;
REVOKE ALL ON public.user_permissions FROM public;

DROP POLICY IF EXISTS "Allow public read" ON public.user_permissions;
DROP POLICY IF EXISTS "Authenticated users can read user_permissions" ON public.user_permissions;
CREATE POLICY "Authenticated users can read user_permissions"
  ON public.user_permissions
  FOR SELECT
  TO authenticated
  USING (auth.uid() = user_id OR public.is_reportstudio_admin());

DROP POLICY IF EXISTS "Admins manage user_permissions" ON public.user_permissions;
CREATE POLICY "Admins manage user_permissions"
  ON public.user_permissions
  FOR ALL
  TO authenticated
  USING (public.is_reportstudio_admin())
  WITH CHECK (public.is_reportstudio_admin());

-- 4. Signed-in user access resolver (binds auth.uid() automatically and returns tool allowlist)
CREATE OR REPLACE FUNCTION public.get_my_access_profile()
RETURNS JSONB
LANGUAGE plpgsql
SECURITY DEFINER
SET search_path = public
AS $$
DECLARE
  v_uid UUID := auth.uid();
  v_email TEXT := LOWER(COALESCE(auth.jwt() ->> 'email', ''));
  v_row public.authorized_staff_access%ROWTYPE;
  v_is_bootstrap BOOLEAN := v_email IN ('abhijiththirutheri@gmail.com', 'safeedasaneer@gmail.com');
BEGIN
  IF v_uid IS NULL OR v_email = '' THEN
    RETURN jsonb_build_object('authorized', false);
  END IF;

  SELECT * INTO v_row
  FROM public.authorized_staff_access
  WHERE email = v_email
  LIMIT 1;

  IF NOT FOUND THEN
    IF v_is_bootstrap THEN
      INSERT INTO public.authorized_staff_access (
        email, full_name, is_admin, is_active, can_access_studio, can_access_scheduler, allowed_tools, user_id
      )
      VALUES (v_email, '', true, true, true, true, NULL, v_uid)
      ON CONFLICT (email) DO UPDATE SET user_id = EXCLUDED.user_id
      RETURNING * INTO v_row;
    ELSE
      RETURN jsonb_build_object('authorized', false);
    END IF;
  ELSIF v_row.user_id IS NULL OR v_row.user_id <> v_uid THEN
    UPDATE public.authorized_staff_access
    SET user_id = v_uid, updated_at = NOW()
    WHERE email = v_email
    RETURNING * INTO v_row;
  END IF;

  IF NOT COALESCE(v_row.is_active, true) THEN
    RETURN jsonb_build_object('authorized', false, 'reason', 'disabled');
  END IF;

  INSERT INTO public.user_profiles (id, email, full_name, is_admin, is_active)
  VALUES (v_uid, v_row.email, v_row.full_name, v_row.is_admin, v_row.is_active)
  ON CONFLICT (id) DO UPDATE SET
    email = EXCLUDED.email,
    full_name = EXCLUDED.full_name,
    is_admin = EXCLUDED.is_admin,
    is_active = EXCLUDED.is_active;

  INSERT INTO public.user_permissions (user_id, can_access_studio, can_access_scheduler, allowed_tools, updated_at)
  VALUES (v_uid, v_row.can_access_studio, v_row.can_access_scheduler, v_row.allowed_tools, NOW())
  ON CONFLICT (user_id) DO UPDATE SET
    can_access_studio = EXCLUDED.can_access_studio,
    can_access_scheduler = EXCLUDED.can_access_scheduler,
    allowed_tools = EXCLUDED.allowed_tools,
    updated_at = NOW();

  RETURN jsonb_build_object(
    'authorized', true,
    'id', v_uid,
    'email', v_row.email,
    'full_name', v_row.full_name,
    'is_admin', v_row.is_admin,
    'is_active', v_row.is_active,
    'can_access_studio', v_row.can_access_studio,
    'can_access_scheduler', v_row.can_access_scheduler,
    'allowed_tools', v_row.allowed_tools
  );
END;
$$;

REVOKE ALL ON FUNCTION public.get_my_access_profile() FROM PUBLIC;
REVOKE ALL ON FUNCTION public.get_my_access_profile() FROM anon;
GRANT EXECUTE ON FUNCTION public.get_my_access_profile() TO authenticated;

-- 5. Admin Staff Management RPCs
CREATE OR REPLACE FUNCTION public.admin_list_staff_access()
RETURNS JSONB
LANGUAGE plpgsql
SECURITY DEFINER
SET search_path = public
AS $$
DECLARE
  v_result JSONB;
BEGIN
  IF NOT public.is_reportstudio_admin() THEN
    RAISE EXCEPTION 'Unauthorized: admin privilege required';
  END IF;

  SELECT COALESCE(jsonb_agg(row_obj ORDER BY (row_obj ->> 'is_admin')::boolean DESC, row_obj ->> 'email'), '[]'::jsonb)
  INTO v_result
  FROM (
    SELECT jsonb_build_object(
      'email', asa.email,
      'full_name', COALESCE(asa.full_name, ''),
      'is_admin', COALESCE(asa.is_admin, false),
      'is_active', COALESCE(asa.is_active, true),
      'can_access_studio', COALESCE(asa.can_access_studio, false),
      'can_access_scheduler', COALESCE(asa.can_access_scheduler, false),
      'allowed_tools', asa.allowed_tools,
      'user_id', COALESCE(asa.user_id, au.id),
      'auth_linked', (au.id IS NOT NULL),
      'last_sign_in_at', au.last_sign_in_at,
      'updated_at', asa.updated_at
    ) AS row_obj
    FROM public.authorized_staff_access asa
    LEFT JOIN auth.users au ON LOWER(COALESCE(au.email, '')) = asa.email
  ) sub;

  RETURN v_result;
END;
$$;

REVOKE ALL ON FUNCTION public.admin_list_staff_access() FROM PUBLIC;
REVOKE ALL ON FUNCTION public.admin_list_staff_access() FROM anon;
GRANT EXECUTE ON FUNCTION public.admin_list_staff_access() TO authenticated;

CREATE OR REPLACE FUNCTION public.admin_upsert_staff_access(
  p_email TEXT,
  p_full_name TEXT DEFAULT '',
  p_is_admin BOOLEAN DEFAULT false,
  p_is_active BOOLEAN DEFAULT true,
  p_can_access_studio BOOLEAN DEFAULT false,
  p_can_access_scheduler BOOLEAN DEFAULT false,
  p_allowed_tools JSONB DEFAULT NULL
)
RETURNS JSONB
LANGUAGE plpgsql
SECURITY DEFINER
SET search_path = public
AS $$
DECLARE
  v_caller_email TEXT := LOWER(COALESCE(auth.jwt() ->> 'email', ''));
  v_email TEXT := LOWER(TRIM(COALESCE(p_email, '')));
  v_auth_uid UUID;
  v_saved public.authorized_staff_access%ROWTYPE;
BEGIN
  IF NOT public.is_reportstudio_admin() THEN
    RAISE EXCEPTION 'Unauthorized: admin privilege required';
  END IF;

  IF v_email = '' OR POSITION('@' IN v_email) = 0 THEN
    RAISE EXCEPTION 'Valid email address is required';
  END IF;

  IF v_email = v_caller_email AND (NOT p_is_admin OR NOT p_is_active) THEN
    RAISE EXCEPTION 'You cannot revoke your own admin role or disable your own account';
  END IF;

  SELECT id INTO v_auth_uid
  FROM auth.users
  WHERE LOWER(COALESCE(email, '')) = v_email
  LIMIT 1;

  INSERT INTO public.authorized_staff_access (
    email, full_name, is_admin, is_active, can_access_studio, can_access_scheduler, allowed_tools, user_id, updated_at
  )
  VALUES (
    v_email,
    TRIM(COALESCE(p_full_name, '')),
    COALESCE(p_is_admin, false),
    COALESCE(p_is_active, true),
    COALESCE(p_can_access_studio, false),
    COALESCE(p_can_access_scheduler, false),
    p_allowed_tools,
    v_auth_uid,
    NOW()
  )
  ON CONFLICT (email) DO UPDATE SET
    full_name = EXCLUDED.full_name,
    is_admin = EXCLUDED.is_admin,
    is_active = EXCLUDED.is_active,
    can_access_studio = EXCLUDED.can_access_studio,
    can_access_scheduler = EXCLUDED.can_access_scheduler,
    allowed_tools = EXCLUDED.allowed_tools,
    user_id = COALESCE(EXCLUDED.user_id, public.authorized_staff_access.user_id),
    updated_at = NOW()
  RETURNING * INTO v_saved;

  IF v_auth_uid IS NOT NULL THEN
    INSERT INTO public.user_profiles (id, email, full_name, is_admin, is_active)
    VALUES (v_auth_uid, v_saved.email, v_saved.full_name, v_saved.is_admin, v_saved.is_active)
    ON CONFLICT (id) DO UPDATE SET
      email = EXCLUDED.email,
      full_name = EXCLUDED.full_name,
      is_admin = EXCLUDED.is_admin,
      is_active = EXCLUDED.is_active;

    INSERT INTO public.user_permissions (user_id, can_access_studio, can_access_scheduler, allowed_tools, updated_at)
    VALUES (v_auth_uid, v_saved.can_access_studio, v_saved.can_access_scheduler, v_saved.allowed_tools, NOW())
    ON CONFLICT (user_id) DO UPDATE SET
      can_access_studio = EXCLUDED.can_access_studio,
      can_access_scheduler = EXCLUDED.can_access_scheduler,
      allowed_tools = EXCLUDED.allowed_tools,
      updated_at = NOW();
  END IF;

  RETURN jsonb_build_object(
    'email', v_saved.email,
    'full_name', v_saved.full_name,
    'is_admin', v_saved.is_admin,
    'is_active', v_saved.is_active,
    'can_access_studio', v_saved.can_access_studio,
    'can_access_scheduler', v_saved.can_access_scheduler,
    'allowed_tools', v_saved.allowed_tools,
    'user_id', v_saved.user_id,
    'auth_linked', (v_auth_uid IS NOT NULL),
    'updated_at', v_saved.updated_at
  );
END;
$$;

REVOKE ALL ON FUNCTION public.admin_upsert_staff_access(TEXT, TEXT, BOOLEAN, BOOLEAN, BOOLEAN, BOOLEAN, JSONB) FROM PUBLIC;
REVOKE ALL ON FUNCTION public.admin_upsert_staff_access(TEXT, TEXT, BOOLEAN, BOOLEAN, BOOLEAN, BOOLEAN, JSONB) FROM anon;
GRANT EXECUTE ON FUNCTION public.admin_upsert_staff_access(TEXT, TEXT, BOOLEAN, BOOLEAN, BOOLEAN, BOOLEAN, JSONB) TO authenticated;

CREATE OR REPLACE FUNCTION public.admin_delete_staff_access(p_email TEXT)
RETURNS BOOLEAN
LANGUAGE plpgsql
SECURITY DEFINER
SET search_path = public
AS $$
DECLARE
  v_caller_email TEXT := LOWER(COALESCE(auth.jwt() ->> 'email', ''));
  v_email TEXT := LOWER(TRIM(COALESCE(p_email, '')));
  v_target_uid UUID;
BEGIN
  IF NOT public.is_reportstudio_admin() THEN
    RAISE EXCEPTION 'Unauthorized: admin privilege required';
  END IF;

  IF v_email = '' THEN
    RAISE EXCEPTION 'Email is required';
  END IF;

  IF v_email = v_caller_email THEN
    RAISE EXCEPTION 'You cannot delete your own administrator account';
  END IF;

  SELECT user_id INTO v_target_uid
  FROM public.authorized_staff_access
  WHERE email = v_email
  LIMIT 1;

  DELETE FROM public.authorized_staff_access WHERE email = v_email;

  IF v_target_uid IS NOT NULL THEN
    DELETE FROM public.user_permissions WHERE user_id = v_target_uid;
    DELETE FROM public.user_profiles WHERE id = v_target_uid;
  END IF;

  RETURN true;
END;
$$;

REVOKE ALL ON FUNCTION public.admin_delete_staff_access(TEXT) FROM PUBLIC;
REVOKE ALL ON FUNCTION public.admin_delete_staff_access(TEXT) FROM anon;
GRANT EXECUTE ON FUNCTION public.admin_delete_staff_access(TEXT) TO authenticated;

NOTIFY pgrst, 'reload schema';
