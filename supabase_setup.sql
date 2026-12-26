-- ============================================================================
-- Ataa Al-Wareth Doors Management (عطاء الوارث) - Supabase Setup & Secure RPCs
-- Run this script ONCE in Supabase Dashboard -> SQL Editor
-- Compatible with Desktop PyQt6 (sb_secret_) + Free Netlify Employee Mobile PWA (anon key)
-- ============================================================================

CREATE EXTENSION IF NOT EXISTS pgcrypto;

-- 1) Ensure shared app_store table exists (Desktop Manager reads/writes via sb_secret_ key)
CREATE TABLE IF NOT EXISTS public.app_store (
  id text PRIMARY KEY,
  payload jsonb NOT NULL DEFAULT '{}'::jsonb,
  updated_at timestamptz NOT NULL DEFAULT now()
);

-- 2) Ephemeral server-side sessions table for Mobile PWA (replaces Express HMAC cookie/token)
CREATE TABLE IF NOT EXISTS public.pwa_sessions (
  token text PRIMARY KEY,
  user_id bigint NOT NULL,
  username text NOT NULL,
  expires_at timestamptz NOT NULL,
  created_at timestamptz NOT NULL DEFAULT now()
);
CREATE INDEX IF NOT EXISTS idx_pwa_sessions_expires ON public.pwa_sessions(expires_at);

-- 3) Lock down tables completely from direct browser anon REST access (RLS + REVOKE)
--    Desktop Manager uses sb_secret_ (service_role) which bypasses RLS automatically.
--    Mobile PWA talks strictly through SECURITY DEFINER RPC functions below.
ALTER TABLE public.app_store ENABLE ROW LEVEL SECURITY;
ALTER TABLE public.pwa_sessions ENABLE ROW LEVEL SECURITY;

REVOKE ALL ON TABLE public.app_store FROM anon, authenticated;
REVOKE ALL ON TABLE public.pwa_sessions FROM anon, authenticated;

-- Remove any insecure permissive policies from previous setups
DROP POLICY IF EXISTS "allow_anon_read_app_store" ON public.app_store;
DROP POLICY IF EXISTS "allow_anon_write_app_store" ON public.app_store;
DROP POLICY IF EXISTS "Allow all for anon" ON public.app_store;

-- 4) Helper: Fast Salted SHA256 (SHA256(salt_bytes + password).hex(), 16-byte random hex salt)
CREATE OR REPLACE FUNCTION public._pwa_sha256_salted(p_password text, p_salt_hex text)
RETURNS text
LANGUAGE sql
IMMUTABLE
STRICT
SET search_path = public, extensions
AS $$
  SELECT encode(digest(decode(p_salt_hex, 'hex') || convert_to(p_password, 'UTF8'), 'sha256'), 'hex');
$$;

CREATE OR REPLACE FUNCTION public._pwa_verify_password(p_password text, p_expected_hash text, p_salt_hex text)
RETURNS text
LANGUAGE plpgsql
IMMUTABLE
SET search_path = public, extensions
AS $$
DECLARE
  calc_hex text;
BEGIN
  IF coalesce(p_password, '') = '' OR coalesce(p_expected_hash, '') = '' OR coalesce(p_salt_hex, '') = '' THEN
    RETURN 'mismatch';
  END IF;
  IF length(p_expected_hash) = 128 THEN
    RETURN 'legacy_scrypt';
  END IF;
  IF length(p_expected_hash) <> 64 THEN
    RETURN 'mismatch';
  END IF;
  BEGIN
    calc_hex := public._pwa_sha256_salted(p_password, p_salt_hex);
  EXCEPTION WHEN OTHERS THEN
    RETURN 'mismatch';
  END;
  IF lower(calc_hex) = lower(p_expected_hash) THEN
    RETURN 'ok';
  END IF;
  RETURN 'mismatch';
END;
$$;

-- 5) Helper: Role Presets & Sanitized Permissions (matches src/utils/permissions.ts)
CREATE OR REPLACE FUNCTION public._pwa_sanitize_permissions(p_role text, p_input jsonb DEFAULT NULL)
RETURNS jsonb
LANGUAGE plpgsql
IMMUTABLE
SET search_path = public, extensions
AS $$
DECLARE
  v_role text := CASE WHEN p_role IN ('admin', 'warehouse', 'delivery_prod', 'custom') THEN p_role ELSE 'custom' END;
  v_base jsonb;
  v_keys text[] := ARRAY[
    'orders_view', 'orders_edit', 'orders_delete', 'finance_view', 'payments',
    'production', 'delivery', 'siraj', 'warehouse', 'production_stock',
    'stats', 'alerts', 'lists', 'print_client', 'print_prod', 'export_excel', 'users_admin'
  ];
  k text;
BEGIN
  IF v_role = 'admin' THEN
    RETURN jsonb_build_object(
      'orders_view', true, 'orders_edit', true, 'orders_delete', true,
      'finance_view', true, 'payments', true, 'production', true,
      'delivery', true, 'siraj', true, 'warehouse', true,
      'production_stock', true, 'stats', true, 'alerts', true,
      'lists', true, 'print_client', true, 'print_prod', true,
      'export_excel', true, 'users_admin', true
    );
  END IF;

  IF v_role = 'warehouse' THEN
    v_base := jsonb_build_object(
      'orders_view', false, 'orders_edit', false, 'orders_delete', false,
      'finance_view', false, 'payments', false, 'production', false,
      'delivery', false, 'siraj', false, 'warehouse', true,
      'production_stock', true, 'stats', false, 'alerts', true,
      'lists', false, 'print_client', false, 'print_prod', false,
      'export_excel', false, 'users_admin', false
    );
  ELSIF v_role = 'delivery_prod' THEN
    v_base := jsonb_build_object(
      'orders_view', true, 'orders_edit', false, 'orders_delete', false,
      'finance_view', false, 'payments', false, 'production', true,
      'delivery', true, 'siraj', true, 'warehouse', false,
      'production_stock', true, 'stats', true, 'alerts', true,
      'lists', false, 'print_client', false, 'print_prod', true,
      'export_excel', false, 'users_admin', false
    );
  ELSE
    v_base := jsonb_build_object(
      'orders_view', true, 'orders_edit', false, 'orders_delete', false,
      'finance_view', false, 'payments', false, 'production', false,
      'delivery', false, 'siraj', false, 'warehouse', false,
      'production_stock', false, 'stats', true, 'alerts', true,
      'lists', false, 'print_client', false, 'print_prod', false,
      'export_excel', false, 'users_admin', false
    );
  END IF;

  -- Manager controls every checkbox freely for all non-admin accounts
  IF p_input IS NOT NULL AND jsonb_typeof(p_input) = 'object' THEN
    FOREACH k IN ARRAY v_keys LOOP
      IF p_input ? k THEN
        v_base := jsonb_set(v_base, ARRAY[k], to_jsonb(COALESCE((p_input->>k)::boolean, false)), true);
      END IF;
    END LOOP;
  END IF;
  RETURN v_base;
END;
$$;

CREATE OR REPLACE FUNCTION public._pwa_to_public_user(p_user jsonb)
RETURNS jsonb
LANGUAGE sql
IMMUTABLE
SET search_path = public, extensions
AS $$
  SELECT jsonb_build_object(
    'id', COALESCE((p_user->>'id')::bigint, 0),
    'username', COALESCE(p_user->>'username', ''),
    'fullName', COALESCE(p_user->>'fullName', COALESCE(p_user->>'username', '')),
    'role', COALESCE(p_user->>'role', 'custom'),
    'permissions', public._pwa_sanitize_permissions(COALESCE(p_user->>'role', 'custom'), p_user->'permissions'),
    'maxUsage', GREATEST(0, COALESCE((p_user->>'maxUsage')::int, 0)),
    'usageCount', GREATEST(0, COALESCE((p_user->>'usageCount')::int, 0)),
    'isActive', COALESCE((p_user->>'isActive')::boolean, true),
    'lastLogin', COALESCE(p_user->>'lastLogin', ''),
    'createdAt', COALESCE(p_user->>'createdAt', '')
  );
$$;

CREATE OR REPLACE FUNCTION public._pwa_has_perm(p_user jsonb, p_perm text)
RETURNS boolean
LANGUAGE sql
IMMUTABLE
SET search_path = public, extensions
AS $$
  SELECT CASE
    WHEN p_user IS NULL THEN false
    WHEN COALESCE((p_user->>'isActive')::boolean, true) = false THEN false
    WHEN COALESCE(p_user->>'role', '') = 'admin' THEN true
    ELSE COALESCE((public._pwa_sanitize_permissions(COALESCE(p_user->>'role', 'custom'), p_user->'permissions')->>p_perm)::boolean, false)
  END;
$$;

-- 6) Helper: Strip all financial fields from an order when user lacks finance_view
CREATE OR REPLACE FUNCTION public._pwa_redact_order(p_order jsonb, p_can_finance boolean)
RETURNS jsonb
LANGUAGE sql
IMMUTABLE
SET search_path = public, extensions
AS $$
  SELECT CASE
    WHEN p_can_finance THEN p_order
    ELSE p_order || jsonb_build_object(
      'doorPriceUsd', 0,
      'jarjoobaPriceUsd', 0,
      'coversPriceUsd', 0,
      'lockPriceUsd', 0,
      'exchangeRate', 1700,
      'depositInput', 0,
      'paymentLogs', '[]'::jsonb
    )
  END;
$$;

-- 7) Helper: Ensure main payload exists with normalized structure
CREATE OR REPLACE FUNCTION public._pwa_load_payload()
RETURNS jsonb
LANGUAGE plpgsql
SECURITY DEFINER
SET search_path = public, extensions
AS $$
DECLARE
  v_payload jsonb;
BEGIN
  SELECT payload INTO v_payload FROM public.app_store WHERE id = 'main';
  IF v_payload IS NULL OR jsonb_typeof(v_payload) <> 'object' THEN
    v_payload := jsonb_build_object(
      'orders', '[]'::jsonb,
      'lists', jsonb_build_object(
        'sizes', '["90*210","90*215","90*220","90*230","90*233","80*210","100*220"]'::jsonb,
        'models', '["قاطع جام","CNC-01","CNC-02","فحص","سادة","شاور"]'::jsonb,
        'colors', '["جوزي غامق","جوزي فاتح","أبيض","رمادي","أسود","أوك","بيج"]'::jsonb,
        'lockTypes', '["نعم","كيلون تركي","كيلون إيطالي","كيلون عادي","بدون"]'::jsonb,
        'governorates', '["كربلاء المقدسة","بغداد","النجف الأشرف","البصرة","بابل","ذي قار","الأنبار","واسط","كركوك","نينوى"]'::jsonb
      ),
      'warehouseItems', '[]'::jsonb,
      'warehouseMovements', '[]'::jsonb,
      'bomRules', '[]'::jsonb,
      'productionStock', '[]'::jsonb,
      'productionStockMovements', '[]'::jsonb,
      'users', '[]'::jsonb,
      'settings', '{"maxUsersLimit":0}'::jsonb,
      'tombstones', '{"orders":{},"warehouseItems":{},"bomRules":{},"productionStock":{},"users":{},"subLogs":{}}'::jsonb,
      'listsUpdatedAt', '',
      'lastUpdatedAt', to_char(now() AT TIME ZONE 'UTC', 'YYYY-MM-DD"T"HH24:MI:SS.MS"Z"')
    );
    INSERT INTO public.app_store (id, payload, updated_at)
    VALUES ('main', v_payload, now())
    ON CONFLICT (id) DO NOTHING;
  END IF;
  RETURN v_payload;
END;
$$;

CREATE OR REPLACE FUNCTION public._pwa_save_payload(p_payload jsonb)
RETURNS void
LANGUAGE plpgsql
SECURITY DEFINER
SET search_path = public, extensions
AS $$
DECLARE
  v_now text := to_char(now() AT TIME ZONE 'UTC', 'YYYY-MM-DD"T"HH24:MI:SS.MS"Z"');
  v_final jsonb := p_payload || jsonb_build_object('lastUpdatedAt', v_now, 'hasCloudSyncSeed', true);
BEGIN
  INSERT INTO public.app_store (id, payload, updated_at)
  VALUES ('main', v_final, now())
  ON CONFLICT (id) DO UPDATE SET payload = EXCLUDED.payload, updated_at = EXCLUDED.updated_at;
END;
$$;

-- 8) Helper: Validate session token and return current stored user JSONB
CREATE OR REPLACE FUNCTION public._pwa_require_session(p_token text, p_payload jsonb)
RETURNS jsonb
LANGUAGE plpgsql
SECURITY DEFINER
SET search_path = public, extensions
AS $$
DECLARE
  v_sess record;
  v_user jsonb;
BEGIN
  IF coalesce(trim(p_token), '') = '' THEN
    RAISE EXCEPTION 'يرجى تسجيل الدخول أولاً.';
  END IF;

  SELECT token, user_id, username, expires_at
    INTO v_sess
    FROM public.pwa_sessions
   WHERE token = p_token;

  IF NOT FOUND OR v_sess.expires_at < now() THEN
    DELETE FROM public.pwa_sessions WHERE token = p_token;
    RAISE EXCEPTION 'انتهت صلاحية الجلسة أو رمز الدخول غير صالح.';
  END IF;

  SELECT elem INTO v_user
    FROM jsonb_array_elements(COALESCE(p_payload->'users', '[]'::jsonb)) elem
   WHERE (elem->>'id')::bigint = v_sess.user_id
      OR lower(trim(elem->>'username')) = lower(trim(v_sess.username))
   LIMIT 1;

  IF v_user IS NULL OR COALESCE((v_user->>'isActive')::boolean, true) = false THEN
    RAISE EXCEPTION 'الحساب غير موجود أو موقوف.';
  END IF;

  RETURN v_user;
END;
$$;

-- 9) Helper: Surplus Stock Auto-Transfer (matches transferSurplusToStock in server.ts)
CREATE OR REPLACE FUNCTION public._pwa_transfer_surplus(p_payload jsonb, p_order jsonb)
RETURNS jsonb
LANGUAGE plpgsql
IMMUTABLE
SET search_path = public, extensions
AS $$
DECLARE
  v_ono text := trim(COALESCE(p_order->>'orderNumber', ''));
  v_dn int := GREATEST(0, COALESCE((p_order->>'doorsCount')::int, 0));
  v_jn int := GREATEST(0, COALESCE((p_order->>'jarjoobaCount')::int, 0));
  v_kn int := GREATEST(0, COALESCE((p_order->>'coversCount')::int, 0));
  v_dg int := GREATEST(0, COALESCE((p_order->>'deliveredDoors')::int, 0));
  v_jg int := GREATEST(0, COALESCE((p_order->>'deliveredJarjooba')::int, 0));
  v_kg int := GREATEST(0, COALESCE((p_order->>'deliveredCovers')::int, 0));
  v_pd int := 0;
  v_pj int := 0;
  v_pk int := 0;
  v_ps jsonb := COALESCE(p_payload->'productionStock', '[]'::jsonb);
  v_psm jsonb := COALESCE(p_payload->'productionStockMovements', '[]'::jsonb);
  v_today text := to_char(now() AT TIME ZONE 'UTC', 'YYYY-MM-DD');
  v_now text := to_char(now() AT TIME ZONE 'UTC', 'YYYY-MM-DD"T"HH24:MI:SS.MS"Z"');
  v_specs jsonb;
  v_sp jsonb;
  v_existing jsonb;
  v_existing_idx int;
  v_locked boolean;
  v_used int;
  v_raw int;
  v_new_qty int;
  v_arr jsonb;
  i int;
BEGIN
  IF v_ono = '' OR NOT (v_dg >= v_dn AND v_jg >= v_jn AND v_kg >= v_kn) THEN
    RETURN p_payload;
  END IF;

  SELECT
    COALESCE(SUM(GREATEST(0, COALESCE((l->>'doorsQty')::int, 0))), 0),
    COALESCE(SUM(GREATEST(0, COALESCE((l->>'jarjoobaQty')::int, 0))), 0),
    COALESCE(SUM(GREATEST(0, COALESCE((l->>'coversQty')::int, 0))), 0)
  INTO v_pd, v_pj, v_pk
  FROM jsonb_array_elements(COALESCE(p_order->'productionLogs', '[]'::jsonb)) l;

  v_specs := jsonb_build_array(
    jsonb_build_object('itemType', 'باب', 'measure', COALESCE(p_order->>'size', ''), 'color', COALESCE(p_order->>'color', ''), 'model', COALESCE(p_order->>'model', ''), 'rawQty', GREATEST(0, v_pd - v_dn)),
    jsonb_build_object('itemType', 'جرجوبة', 'measure', COALESCE(NULLIF(p_order->>'jarjoobaLength', ''), '210'), 'color', COALESCE(p_order->>'color', ''), 'model', '', 'rawQty', GREATEST(0, v_pj - v_jn)),
    jsonb_build_object('itemType', 'كفرات', 'measure', COALESCE(NULLIF(p_order->>'coversLength', ''), '230'), 'color', COALESCE(p_order->>'color', ''), 'model', '', 'rawQty', GREATEST(0, v_pk - v_kn))
  );

  FOR v_sp IN SELECT value FROM jsonb_array_elements(v_specs) LOOP
    v_raw := COALESCE((v_sp->>'rawQty')::int, 0);
    v_existing := NULL;
    v_existing_idx := -1;
    FOR i IN 0..GREATEST(-1, jsonb_array_length(v_ps) - 1) LOOP
      IF (v_ps->i->>'sourceOrderNo') = v_ono
         AND (v_ps->i->>'itemType') = (v_sp->>'itemType')
         AND COALESCE(v_ps->i->>'measure', '') = (v_sp->>'measure')
         AND COALESCE(v_ps->i->>'color', '') = (v_sp->>'color')
         AND COALESCE(v_ps->i->>'model', '') = (v_sp->>'model') THEN
        v_existing := v_ps->i;
        v_existing_idx := i;
        EXIT;
      END IF;
    END LOOP;

    IF v_existing IS NOT NULL THEN
      SELECT
        COALESCE(BOOL_OR((m->>'moveType') IN ('مسح', 'تعديل جرد')), false),
        COALESCE(SUM(CASE WHEN (m->>'moveType') = 'استخدام لطلب' THEN GREATEST(0, COALESCE((m->>'qty')::int, 0)) ELSE 0 END), 0)
      INTO v_locked, v_used
      FROM jsonb_array_elements(v_psm) m
      WHERE (m->>'stockId') = (v_existing->>'id');

      IF NOT v_locked THEN
        v_new_qty := GREATEST(0, v_raw - v_used);
        v_ps := jsonb_set(v_ps, ARRAY[v_existing_idx::text], v_existing || jsonb_build_object('qty', v_new_qty, 'updatedAt', v_now));
      END IF;
    ELSIF v_raw > 0 THEN
      v_ps := v_ps || jsonb_build_array(jsonb_build_object(
        'id', 'ps-' || floor(extract(epoch FROM now()) * 1000)::bigint || '-' || encode(gen_random_bytes(2), 'hex'),
        'itemType', v_sp->>'itemType',
        'measure', v_sp->>'measure',
        'color', v_sp->>'color',
        'model', v_sp->>'model',
        'qty', v_raw,
        'sourceOrderNo', v_ono,
        'createdDate', v_today,
        'notes', 'فائض بعد التسليم الكلي',
        'updatedAt', v_now
      ));
    END IF;
  END LOOP;

  RETURN jsonb_set(p_payload, '{productionStock}', v_ps);
END;
$$;

-- ============================================================================
-- PUBLIC RPC ENDPOINTS (Exposed to anon/authenticated)
-- ============================================================================

CREATE OR REPLACE FUNCTION public.pwa_status()
RETURNS jsonb
LANGUAGE plpgsql
SECURITY DEFINER
SET search_path = public, extensions
AS $$
DECLARE
  v_payload jsonb := public._pwa_load_payload();
  v_users jsonb := COALESCE(v_payload->'users', '[]'::jsonb);
BEGIN
  RETURN jsonb_build_object(
    'ok', true,
    'storageBackend', 'supabase',
    'needsBootstrap', jsonb_array_length(v_users) = 0
  );
END;
$$;

CREATE OR REPLACE FUNCTION public.pwa_bootstrap_admin(p_username text, p_password text, p_full_name text DEFAULT 'المدير العام')
RETURNS jsonb
LANGUAGE plpgsql
SECURITY DEFINER
SET search_path = public, extensions
SET statement_timeout = '15s'
AS $$
DECLARE
  v_payload jsonb := public._pwa_load_payload();
  v_users jsonb := COALESCE(v_payload->'users', '[]'::jsonb);
  v_uname text := trim(COALESCE(p_username, ''));
  v_fname text := COALESCE(NULLIF(trim(COALESCE(p_full_name, '')), ''), 'المدير العام');
  v_salt text;
  v_hash text;
  v_now_str text := to_char(now() AT TIME ZONE 'UTC', 'YYYY-MM-DD HH24:MI');
  v_now_iso text := to_char(now() AT TIME ZONE 'UTC', 'YYYY-MM-DD"T"HH24:MI:SS.MS"Z"');
  v_user jsonb;
  v_token text;
BEGIN
  IF jsonb_array_length(v_users) > 0 THEN
    RAISE EXCEPTION 'تم إعداد حساب المدير مسبقاً. يرجى تسجيل الدخول.';
  END IF;
  IF length(v_uname) < 2 OR length(COALESCE(p_password, '')) < 4 THEN
    RAISE EXCEPTION 'اسم المستخدم (حرفان على الأقل) وكلمة المرور (4 أحرف على الأقل) مطلوبان.';
  END IF;

  v_salt := encode(gen_random_bytes(16), 'hex');
  v_hash := public._pwa_sha256_salted(p_password, v_salt);
  v_user := jsonb_build_object(
    'id', 1,
    'username', v_uname,
    'fullName', v_fname,
    'role', 'admin',
    'permissions', public._pwa_sanitize_permissions('admin', NULL),
    'maxUsage', 0,
    'usageCount', 1,
    'isActive', true,
    'lastLogin', v_now_str,
    'createdAt', v_now_str,
    'updatedAt', v_now_iso,
    'passwordHash', v_hash,
    'passwordSalt', v_salt
  );

  v_payload := jsonb_set(v_payload, '{users}', jsonb_build_array(v_user));
  PERFORM public._pwa_save_payload(v_payload);

  v_token := encode(gen_random_bytes(32), 'hex');
  INSERT INTO public.pwa_sessions (token, user_id, username, expires_at)
  VALUES (v_token, 1, v_uname, now() + interval '7 days');

  RETURN jsonb_build_object('token', v_token, 'user', public._pwa_to_public_user(v_user));
END;
$$;

CREATE OR REPLACE FUNCTION public.pwa_login(p_username text, p_password text)
RETURNS jsonb
LANGUAGE plpgsql
SECURITY DEFINER
SET search_path = public, extensions
SET statement_timeout = '15s'
AS $$
DECLARE
  v_payload jsonb := public._pwa_load_payload();
  v_users jsonb := COALESCE(v_payload->'users', '[]'::jsonb);
  v_uname text := lower(trim(COALESCE(p_username, '')));
  v_user jsonb := NULL;
  v_idx int := -1;
  i int;
  v_ver text;
  v_max_u int;
  v_use_c int;
  v_now_str text := to_char(now() AT TIME ZONE 'UTC', 'YYYY-MM-DD HH24:MI');
  v_now_iso text := to_char(now() AT TIME ZONE 'UTC', 'YYYY-MM-DD"T"HH24:MI:SS.MS"Z"');
  v_token text;
BEGIN
  IF jsonb_array_length(v_users) = 0 THEN
    RAISE EXCEPTION 'لا يوجد حساب مدير بعد. يرجى مزامنة برنامج المدير أولاً أو إنشاء حساب المدير.';
  END IF;
  IF v_uname = '' OR COALESCE(p_password, '') = '' THEN
    RAISE EXCEPTION 'يرجى إدخال اسم المستخدم وكلمة المرور.';
  END IF;

  FOR i IN 0..jsonb_array_length(v_users) - 1 LOOP
    IF lower(trim(COALESCE(v_users->i->>'username', ''))) = v_uname THEN
      v_user := v_users->i;
      v_idx := i;
      EXIT;
    END IF;
  END LOOP;

  IF v_user IS NULL THEN
    RAISE EXCEPTION 'اسم المستخدم أو كلمة المرور غير صحيحة.';
  END IF;

  v_ver := public._pwa_verify_password(p_password, v_user->>'passwordHash', v_user->>'passwordSalt');
  IF v_ver = 'legacy_scrypt' THEN
    RAISE EXCEPTION 'كلمة مرور هذا الحساب بصيغة قديمة؛ يرجى فتح الحسابات في حاسبة المدير وحفظ كلمة المرور ثم المزامنة.';
  ELSIF v_ver <> 'ok' THEN
    RAISE EXCEPTION 'اسم المستخدم أو كلمة المرور غير صحيحة.';
  END IF;

  IF COALESCE((v_user->>'isActive')::boolean, true) = false THEN
    RAISE EXCEPTION 'تم إيقاف هذا الحساب من قِبل المدير.';
  END IF;

  v_max_u := GREATEST(0, COALESCE((v_user->>'maxUsage')::int, 0));
  v_use_c := GREATEST(0, COALESCE((v_user->>'usageCount')::int, 0));
  IF v_max_u > 0 AND v_use_c >= v_max_u THEN
    RAISE EXCEPTION 'انتهى عدد مرات الاستخدام المسموح لهذا الحساب (%/%).', v_use_c, v_max_u;
  END IF;

  -- Do NOT bump updatedAt/permissionsUpdatedAt on login so employee logins never override manager permission edits
  v_user := v_user || jsonb_build_object(
    'usageCount', v_use_c + 1,
    'lastLogin', v_now_str
  );
  v_users := jsonb_set(v_users, ARRAY[v_idx::text], v_user);
  v_payload := jsonb_set(v_payload, '{users}', v_users);
  PERFORM public._pwa_save_payload(v_payload);

  DELETE FROM public.pwa_sessions WHERE expires_at < now();
  v_token := encode(gen_random_bytes(32), 'hex');
  INSERT INTO public.pwa_sessions (token, user_id, username, expires_at)
  VALUES (v_token, COALESCE((v_user->>'id')::bigint, 0), v_user->>'username', now() + interval '7 days');

  RETURN jsonb_build_object('token', v_token, 'user', public._pwa_to_public_user(v_user));
END;
$$;

CREATE OR REPLACE FUNCTION public.pwa_logout(p_token text)
RETURNS jsonb
LANGUAGE plpgsql
SECURITY DEFINER
SET search_path = public, extensions
AS $$
BEGIN
  IF coalesce(p_token, '') <> '' THEN
    DELETE FROM public.pwa_sessions WHERE token = p_token;
  END IF;
  RETURN jsonb_build_object('ok', true);
END;
$$;

CREATE OR REPLACE FUNCTION public.pwa_me(p_token text)
RETURNS jsonb
LANGUAGE plpgsql
SECURITY DEFINER
SET search_path = public, extensions
AS $$
DECLARE
  v_payload jsonb := public._pwa_load_payload();
  v_user jsonb := public._pwa_require_session(p_token, v_payload);
BEGIN
  RETURN jsonb_build_object('user', public._pwa_to_public_user(v_user));
END;
$$;

CREATE OR REPLACE FUNCTION public.pwa_bootstrap(p_token text)
RETURNS jsonb
LANGUAGE plpgsql
SECURITY DEFINER
SET search_path = public, extensions
AS $$
DECLARE
  v_payload jsonb := public._pwa_load_payload();
  v_user jsonb := public._pwa_require_session(p_token, v_payload);
  v_can_orders boolean := public._pwa_has_perm(v_user, 'orders_view') OR public._pwa_has_perm(v_user, 'stats') OR public._pwa_has_perm(v_user, 'alerts');
  v_can_finance boolean := public._pwa_has_perm(v_user, 'finance_view');
  v_can_wh boolean := public._pwa_has_perm(v_user, 'warehouse') OR public._pwa_has_perm(v_user, 'orders_edit') OR public._pwa_has_perm(v_user, 'alerts');
  v_can_wh_mov boolean := public._pwa_has_perm(v_user, 'warehouse');
  v_can_ps boolean := public._pwa_has_perm(v_user, 'production_stock') OR public._pwa_has_perm(v_user, 'stats');
  v_orders jsonb := '[]'::jsonb;
  v_ps jsonb := '[]'::jsonb;
BEGIN
  IF v_can_orders THEN
    SELECT COALESCE(jsonb_agg(public._pwa_redact_order(elem, v_can_finance)), '[]'::jsonb)
      INTO v_orders
      FROM jsonb_array_elements(COALESCE(v_payload->'orders', '[]'::jsonb)) elem;
  END IF;

  IF v_can_ps THEN
    SELECT COALESCE(jsonb_agg(elem), '[]'::jsonb)
      INTO v_ps
      FROM jsonb_array_elements(COALESCE(v_payload->'productionStock', '[]'::jsonb)) elem
     WHERE COALESCE((elem->>'qty')::int, 0) > 0;
  END IF;

  RETURN jsonb_build_object(
    'user', public._pwa_to_public_user(v_user),
    'orders', v_orders,
    'warehouseItems', CASE WHEN v_can_wh THEN COALESCE(v_payload->'warehouseItems', '[]'::jsonb) ELSE '[]'::jsonb END,
    'warehouseMovements', CASE WHEN v_can_wh_mov THEN COALESCE(v_payload->'warehouseMovements', '[]'::jsonb) ELSE '[]'::jsonb END,
    'bomRules', CASE WHEN v_can_wh THEN COALESCE(v_payload->'bomRules', '[]'::jsonb) ELSE '[]'::jsonb END,
    'lists', COALESCE(v_payload->'lists', '{}'::jsonb),
    'productionStock', v_ps,
    'productionStockMovements', CASE WHEN v_can_ps THEN COALESCE(v_payload->'productionStockMovements', '[]'::jsonb) ELSE '[]'::jsonb END,
    'storageBackend', 'supabase',
    'lastSyncedAt', COALESCE(v_payload->>'lastUpdatedAt', '')
  );
END;
$$;

CREATE OR REPLACE FUNCTION public.pwa_bootstrap_delta(
  p_token text,
  p_known_hash text DEFAULT '',
  p_known_order_hashes jsonb DEFAULT '{}'::jsonb
)
RETURNS jsonb
LANGUAGE plpgsql
SECURITY DEFINER
SET search_path = public, extensions
AS $$
DECLARE
  v_payload jsonb := public._pwa_load_payload();
  v_user jsonb := public._pwa_require_session(p_token, v_payload);
  v_can_orders boolean := public._pwa_has_perm(v_user, 'orders_view') OR public._pwa_has_perm(v_user, 'stats') OR public._pwa_has_perm(v_user, 'alerts');
  v_can_finance boolean := public._pwa_has_perm(v_user, 'finance_view');
  v_can_wh boolean := public._pwa_has_perm(v_user, 'warehouse') OR public._pwa_has_perm(v_user, 'orders_edit') OR public._pwa_has_perm(v_user, 'alerts');
  v_can_wh_mov boolean := public._pwa_has_perm(v_user, 'warehouse');
  v_can_ps boolean := public._pwa_has_perm(v_user, 'production_stock') OR public._pwa_has_perm(v_user, 'stats');
  v_server_hash text;
  v_orders jsonb := '[]'::jsonb;
  v_changed_orders jsonb := '[]'::jsonb;
  v_present_ids jsonb := '[]'::jsonb;
  v_order_hashes jsonb := '{}'::jsonb;
  v_ps jsonb := '[]'::jsonb;
  v_elem jsonb;
  v_redacted jsonb;
  v_oid text;
  v_ohash text;
  v_has_known_map boolean := p_known_order_hashes IS NOT NULL AND jsonb_typeof(p_known_order_hashes) = 'object' AND p_known_order_hashes <> '{}'::jsonb;
BEGIN
  v_server_hash := encode(digest(convert_to(
    (v_payload || jsonb_build_object(
      'userRole', COALESCE(v_user->>'role', ''),
      'userPerms', public._pwa_sanitize_permissions(COALESCE(v_user->>'role', 'custom'), v_user->'permissions')
    ))::text, 'UTF8'), 'sha256'), 'hex');

  IF coalesce(p_known_hash, '') <> '' AND p_known_hash = v_server_hash THEN
    RETURN jsonb_build_object(
      'unchanged', true,
      'serverHash', v_server_hash,
      'lastSyncedAt', COALESCE(v_payload->>'lastUpdatedAt', '')
    );
  END IF;

  IF v_can_orders THEN
    FOR v_elem IN SELECT value FROM jsonb_array_elements(COALESCE(v_payload->'orders', '[]'::jsonb)) LOOP
      v_redacted := public._pwa_redact_order(v_elem, v_can_finance);
      v_oid := COALESCE(v_redacted->>'id', '');
      v_ohash := encode(digest(convert_to(v_redacted::text, 'UTF8'), 'sha256'), 'hex');
      IF v_oid <> '' THEN
        v_present_ids := v_present_ids || to_jsonb(v_oid);
        v_order_hashes := jsonb_set(v_order_hashes, ARRAY[v_oid], to_jsonb(v_ohash), true);
      END IF;
      IF v_has_known_map THEN
        IF v_oid = '' OR COALESCE(p_known_order_hashes->>v_oid, '') <> v_ohash THEN
          v_changed_orders := v_changed_orders || jsonb_build_array(v_redacted);
        END IF;
      ELSE
        v_orders := v_orders || jsonb_build_array(v_redacted);
      END IF;
    END LOOP;
  END IF;

  IF v_can_ps THEN
    SELECT COALESCE(jsonb_agg(elem), '[]'::jsonb)
      INTO v_ps
      FROM jsonb_array_elements(COALESCE(v_payload->'productionStock', '[]'::jsonb)) elem
     WHERE COALESCE((elem->>'qty')::int, 0) > 0;
  END IF;

  IF v_has_known_map THEN
    RETURN jsonb_build_object(
      'unchanged', false,
      'delta', true,
      'serverHash', v_server_hash,
      'orderServerHashes', v_order_hashes,
      'changedOrders', v_changed_orders,
      'presentOrderIds', v_present_ids,
      'user', public._pwa_to_public_user(v_user),
      'warehouseItems', CASE WHEN v_can_wh THEN COALESCE(v_payload->'warehouseItems', '[]'::jsonb) ELSE '[]'::jsonb END,
      'warehouseMovements', CASE WHEN v_can_wh_mov THEN COALESCE(v_payload->'warehouseMovements', '[]'::jsonb) ELSE '[]'::jsonb END,
      'bomRules', CASE WHEN v_can_wh THEN COALESCE(v_payload->'bomRules', '[]'::jsonb) ELSE '[]'::jsonb END,
      'lists', COALESCE(v_payload->'lists', '{}'::jsonb),
      'productionStock', v_ps,
      'productionStockMovements', CASE WHEN v_can_ps THEN COALESCE(v_payload->'productionStockMovements', '[]'::jsonb) ELSE '[]'::jsonb END,
      'storageBackend', 'supabase',
      'lastSyncedAt', COALESCE(v_payload->>'lastUpdatedAt', '')
    );
  END IF;

  RETURN jsonb_build_object(
    'unchanged', false,
    'delta', false,
    'serverHash', v_server_hash,
    'orderServerHashes', v_order_hashes,
    'user', public._pwa_to_public_user(v_user),
    'orders', v_orders,
    'warehouseItems', CASE WHEN v_can_wh THEN COALESCE(v_payload->'warehouseItems', '[]'::jsonb) ELSE '[]'::jsonb END,
    'warehouseMovements', CASE WHEN v_can_wh_mov THEN COALESCE(v_payload->'warehouseMovements', '[]'::jsonb) ELSE '[]'::jsonb END,
    'bomRules', CASE WHEN v_can_wh THEN COALESCE(v_payload->'bomRules', '[]'::jsonb) ELSE '[]'::jsonb END,
    'lists', COALESCE(v_payload->'lists', '{}'::jsonb),
    'productionStock', v_ps,
    'productionStockMovements', CASE WHEN v_can_ps THEN COALESCE(v_payload->'productionStockMovements', '[]'::jsonb) ELSE '[]'::jsonb END,
    'storageBackend', 'supabase',
    'lastSyncedAt', COALESCE(v_payload->>'lastUpdatedAt', '')
  );
END;
$$;

-- 10) Central Authenticated & Permission-Enforced Mutation RPC
CREATE OR REPLACE FUNCTION public.pwa_mutate(p_token text, p_action text, p_body jsonb DEFAULT '{}'::jsonb)
RETURNS jsonb
LANGUAGE plpgsql
SECURITY DEFINER
SET search_path = public, extensions
SET statement_timeout = '15s'
AS $$
DECLARE
  v_payload jsonb := public._pwa_load_payload();
  v_user jsonb := public._pwa_require_session(p_token, v_payload);
  v_can_finance boolean := public._pwa_has_perm(v_user, 'finance_view');
  v_now_iso text := to_char(now() AT TIME ZONE 'UTC', 'YYYY-MM-DD"T"HH24:MI:SS.MS"Z"');
  v_now_str text := to_char(now() AT TIME ZONE 'UTC', 'YYYY-MM-DD HH24:MI');
  v_today text := to_char(now() AT TIME ZONE 'UTC', 'YYYY-MM-DD');
  v_orders jsonb := COALESCE(v_payload->'orders', '[]'::jsonb);
  v_wh_items jsonb := COALESCE(v_payload->'warehouseItems', '[]'::jsonb);
  v_wh_movs jsonb := COALESCE(v_payload->'warehouseMovements', '[]'::jsonb);
  v_boms jsonb := COALESCE(v_payload->'bomRules', '[]'::jsonb);
  v_ps jsonb := COALESCE(v_payload->'productionStock', '[]'::jsonb);
  v_ps_movs jsonb := COALESCE(v_payload->'productionStockMovements', '[]'::jsonb);
  v_users jsonb := COALESCE(v_payload->'users', '[]'::jsonb);
  v_tombs jsonb := COALESCE(v_payload->'tombstones', '{"orders":{},"warehouseItems":{},"bomRules":{},"productionStock":{},"users":{},"subLogs":{}}'::jsonb);
  v_settings jsonb := COALESCE(v_payload->'settings', '{"maxUsersLimit":0}'::jsonb);
  v_ord_id text;
  v_ord_idx int := -1;
  v_ord jsonb := NULL;
  v_new_ord jsonb;
  v_arr jsonb;
  v_elem jsonb;
  i int;
BEGIN
  -- ========================
  -- 1. Production Batch Update
  -- ========================
  IF p_action = 'saveProduction' THEN
    IF NOT public._pwa_has_perm(v_user, 'production') THEN RAISE EXCEPTION 'ليس لديك صلاحية تسجيل الإنتاج.'; END IF;
    v_ord_id := p_body->>'orderId';
    FOR i IN 0..GREATEST(-1, jsonb_array_length(v_orders) - 1) LOOP
      IF (v_orders->i->>'id') = v_ord_id THEN v_ord := v_orders->i; v_ord_idx := i; EXIT; END IF;
    END LOOP;
    IF v_ord IS NULL THEN RAISE EXCEPTION 'الطلب غير موجود.'; END IF;

    DECLARE
      v_raw_logs jsonb := COALESCE(p_body->'productionLogs', '[]'::jsonb);
      v_clean_logs jsonb := '[]'::jsonb;
      v_kept_ids text[] := ARRAY[]::text[];
      v_pd int := 0; v_pj int := 0; v_pk int := 0;
      v_prev_pd int := 0; v_prev_pj int := 0; v_prev_pk int := 0;
      v_req_d int := GREATEST(0, COALESCE((v_ord->>'doorsCount')::int, 0));
      v_req_j int := GREATEST(0, COALESCE((v_ord->>'jarjoobaCount')::int, 0));
      v_req_k int := GREATEST(0, COALESCE((v_ord->>'coversCount')::int, 0));
      v_del_d int := GREATEST(0, COALESCE((v_ord->>'deliveredDoors')::int, 0));
      v_del_j int := GREATEST(0, COALESCE((v_ord->>'deliveredJarjooba')::int, 0));
      v_del_k int := GREATEST(0, COALESCE((v_ord->>'deliveredCovers')::int, 0));
      v_allow_surplus boolean := COALESCE((p_body->>'allowSurplus')::boolean, false);
      v_prev_log jsonb;
      v_lid text;
      v_dq int; v_jq int; v_kq int;
    BEGIN
      FOR v_elem IN SELECT value FROM jsonb_array_elements(COALESCE(v_ord->'productionLogs', '[]'::jsonb)) LOOP
        v_prev_pd := v_prev_pd + GREATEST(0, COALESCE((v_elem->>'doorsQty')::int, 0));
        v_prev_pj := v_prev_pj + GREATEST(0, COALESCE((v_elem->>'jarjoobaQty')::int, 0));
        v_prev_pk := v_prev_pk + GREATEST(0, COALESCE((v_elem->>'coversQty')::int, 0));
      END LOOP;

      FOR v_elem IN SELECT value FROM jsonb_array_elements(v_raw_logs) LOOP
        v_lid := COALESCE(NULLIF(v_elem->>'id', ''), 'prod-' || floor(extract(epoch FROM now()) * 1000)::bigint);
        v_dq := GREATEST(0, COALESCE((v_elem->>'doorsQty')::int, 0));
        v_jq := GREATEST(0, COALESCE((v_elem->>'jarjoobaQty')::int, 0));
        v_kq := GREATEST(0, COALESCE((v_elem->>'coversQty')::int, 0));

        SELECT p INTO v_prev_log
        FROM jsonb_array_elements(COALESCE(v_ord->'productionLogs', '[]'::jsonb)) p
        WHERE (p->>'id') = v_lid
        LIMIT 1;

        IF v_prev_log IS NOT NULL THEN
          IF v_dq <> GREATEST(0, COALESCE((v_prev_log->>'doorsQty')::int, 0))
             OR v_jq <> GREATEST(0, COALESCE((v_prev_log->>'jarjoobaQty')::int, 0))
             OR v_kq <> GREATEST(0, COALESCE((v_prev_log->>'coversQty')::int, 0)) THEN
            RAISE EXCEPTION 'وجبة الإنتاج المسجلة ثابتة ولا يمكن تعديلها — لإجراء تصحيح احذف الوجبة وأدخلها من جديد.';
          END IF;
          v_clean_logs := v_clean_logs || jsonb_build_array(v_prev_log);
        ELSE
          v_clean_logs := v_clean_logs || jsonb_build_array(jsonb_build_object(
            'id', v_lid,
            'date', COALESCE(NULLIF(v_elem->>'date', ''), v_today),
            'doorsQty', v_dq,
            'jarjoobaQty', v_jq,
            'coversQty', v_kq,
            'notes', COALESCE(v_elem->>'notes', '')
          ));
        END IF;

        v_kept_ids := array_append(v_kept_ids, v_lid);
        v_pd := v_pd + v_dq;
        v_pj := v_pj + v_jq;
        v_pk := v_pk + v_kq;
      END LOOP;

      IF v_pd < v_del_d OR v_pj < v_del_j OR v_pk < v_del_k THEN
        RAISE EXCEPTION 'لا يمكن حذف وجبة الإنتاج هذه لأن جزءاً منها تم تسليمه للعميل في قائمة الاستلام.';
      END IF;

      FOR v_elem IN SELECT value FROM jsonb_array_elements(COALESCE(v_ord->'productionLogs', '[]'::jsonb)) LOOP
        IF COALESCE(v_elem->>'id', '') <> '' AND NOT ((v_elem->>'id') = ANY(v_kept_ids)) THEN
          v_tombs := jsonb_set(v_tombs, ARRAY['subLogs', v_elem->>'id'], to_jsonb(v_now_iso), true);
        END IF;
      END LOOP;

      v_new_ord := v_ord || jsonb_build_object(
        'productionLogs', v_clean_logs,
        'producedDoors', v_pd,
        'producedJarjooba', v_pj,
        'producedCovers', v_pk,
        'updatedAt', v_now_iso
      );
      v_orders := jsonb_set(v_orders, ARRAY[v_ord_idx::text], v_new_ord);
      v_payload := jsonb_set(jsonb_set(v_payload, '{orders}', v_orders), '{tombstones}', v_tombs);
      v_payload := public._pwa_transfer_surplus(v_payload, v_new_ord);
      PERFORM public._pwa_save_payload(v_payload);
      RETURN jsonb_build_object('order', public._pwa_redact_order(v_new_ord, v_can_finance));
    END;

  -- ========================
  -- 2. Delivery Batch Update
  -- ========================
  ELSIF p_action = 'saveDelivery' THEN
    IF NOT public._pwa_has_perm(v_user, 'delivery') THEN RAISE EXCEPTION 'ليس لديك صلاحية تسليم الطلبات.'; END IF;
    v_ord_id := p_body->>'orderId';
    FOR i IN 0..GREATEST(-1, jsonb_array_length(v_orders) - 1) LOOP
      IF (v_orders->i->>'id') = v_ord_id THEN v_ord := v_orders->i; v_ord_idx := i; EXIT; END IF;
    END LOOP;
    IF v_ord IS NULL THEN RAISE EXCEPTION 'الطلب غير موجود.'; END IF;

    DECLARE
      v_raw_logs jsonb := COALESCE(p_body->'deliveryLogs', '[]'::jsonb);
      v_clean_logs jsonb := '[]'::jsonb;
      v_kept_ids text[] := ARRAY[]::text[];
      v_dd int := 0; v_dj int := 0; v_dk int := 0;
      v_pd int := 0; v_pj int := 0; v_pk int := 0;
      v_req_d int := GREATEST(0, COALESCE((v_ord->>'doorsCount')::int, 0));
      v_req_j int := GREATEST(0, COALESCE((v_ord->>'jarjoobaCount')::int, 0));
      v_req_k int := GREATEST(0, COALESCE((v_ord->>'coversCount')::int, 0));
      v_last_rec text := COALESCE(v_ord->>'receiverName', '');
      v_status text := 'قيد التصنيع';
      v_prev_log jsonb;
      v_lid text;
      v_dq int; v_jq int; v_kq int;
      v_ps_out jsonb;
    BEGIN
      SELECT
        COALESCE(SUM(GREATEST(0, COALESCE((l->>'doorsQty')::int, 0))), 0),
        COALESCE(SUM(GREATEST(0, COALESCE((l->>'jarjoobaQty')::int, 0))), 0),
        COALESCE(SUM(GREATEST(0, COALESCE((l->>'coversQty')::int, 0))), 0)
      INTO v_pd, v_pj, v_pk
      FROM jsonb_array_elements(COALESCE(v_ord->'productionLogs', '[]'::jsonb)) l;

      FOR v_elem IN SELECT value FROM jsonb_array_elements(v_raw_logs) LOOP
        v_lid := COALESCE(NULLIF(v_elem->>'id', ''), 'deliv-' || floor(extract(epoch FROM now()) * 1000)::bigint);
        v_dq := GREATEST(0, COALESCE((v_elem->>'doorsQty')::int, 0));
        v_jq := GREATEST(0, COALESCE((v_elem->>'jarjoobaQty')::int, 0));
        v_kq := GREATEST(0, COALESCE((v_elem->>'coversQty')::int, 0));

        SELECT d INTO v_prev_log
        FROM jsonb_array_elements(COALESCE(v_ord->'deliveryLogs', '[]'::jsonb)) d
        WHERE (d->>'id') = v_lid
        LIMIT 1;

        IF v_prev_log IS NOT NULL THEN
          IF v_dq <> GREATEST(0, COALESCE((v_prev_log->>'doorsQty')::int, 0))
             OR v_jq <> GREATEST(0, COALESCE((v_prev_log->>'jarjoobaQty')::int, 0))
             OR v_kq <> GREATEST(0, COALESCE((v_prev_log->>'coversQty')::int, 0)) THEN
            RAISE EXCEPTION 'وجبة الاستلام المسجلة ثابتة ولا يمكن تعديلها — لإجراء تصحيح احذف الوجبة وأدخلها من جديد.';
          END IF;
          v_clean_logs := v_clean_logs || jsonb_build_array(v_prev_log);
          IF trim(COALESCE(v_prev_log->>'receiverName', '')) <> '' THEN
            v_last_rec := trim(v_prev_log->>'receiverName');
          END IF;
        ELSE
          IF trim(COALESCE(v_elem->>'receiverName', '')) <> '' THEN
            v_last_rec := trim(v_elem->>'receiverName');
          END IF;
          v_clean_logs := v_clean_logs || jsonb_build_array(jsonb_build_object(
            'id', v_lid,
            'date', COALESCE(NULLIF(v_elem->>'date', ''), v_today),
            'doorsQty', v_dq,
            'jarjoobaQty', v_jq,
            'coversQty', v_kq,
            'receiverName', trim(COALESCE(v_elem->>'receiverName', '')),
            'notes', COALESCE(v_elem->>'notes', '')
          ));
        END IF;

        v_kept_ids := array_append(v_kept_ids, v_lid);
        v_dd := v_dd + v_dq;
        v_dj := v_dj + v_jq;
        v_dk := v_dk + v_kq;
      END LOOP;

      IF v_dd > v_req_d OR v_dj > v_req_j OR v_dk > v_req_k THEN
        RAISE EXCEPTION 'التسليم أكبر من الطلب';
      END IF;
      IF v_dd > v_pd OR v_dj > v_pj OR v_dk > v_pk THEN
        RAISE EXCEPTION 'التسليم أكبر من التصنيع';
      END IF;

      FOR v_elem IN SELECT value FROM jsonb_array_elements(COALESCE(v_ord->'deliveryLogs', '[]'::jsonb)) LOOP
        IF COALESCE(v_elem->>'id', '') <> '' AND NOT ((v_elem->>'id') = ANY(v_kept_ids)) THEN
          v_tombs := jsonb_set(v_tombs, ARRAY['subLogs', v_elem->>'id'], to_jsonb(v_now_iso), true);
        END IF;
      END LOOP;

      IF (v_dd + v_dj + v_dk) > 0 THEN
        IF (v_req_d + v_req_j + v_req_k) > 0
           AND (v_req_d = 0 OR v_dd >= v_req_d)
           AND (v_req_j = 0 OR v_dj >= v_req_j)
           AND (v_req_k = 0 OR v_dk >= v_req_k) THEN
          v_status := 'تم الاستلام';
        ELSE
          v_status := 'مستلم جزئياً';
        END IF;
      END IF;

      v_new_ord := v_ord || jsonb_build_object(
        'deliveredDoors', v_dd,
        'deliveredJarjooba', v_dj,
        'deliveredCovers', v_dk,
        'receiverName', v_last_rec,
        'deliveryStatus', v_status,
        'deliveryLogs', v_clean_logs,
        'updatedAt', v_now_iso
      );
      v_orders := jsonb_set(v_orders, ARRAY[v_ord_idx::text], v_new_ord);
      v_payload := jsonb_set(jsonb_set(v_payload, '{orders}', v_orders), '{tombstones}', v_tombs);
      v_payload := public._pwa_transfer_surplus(v_payload, v_new_ord);
      PERFORM public._pwa_save_payload(v_payload);

      SELECT COALESCE(jsonb_agg(s), '[]'::jsonb) INTO v_ps_out
      FROM jsonb_array_elements(COALESCE(v_payload->'productionStock', '[]'::jsonb)) s
      WHERE COALESCE((s->>'qty')::int, 0) > 0;

      RETURN jsonb_build_object(
        'order', public._pwa_redact_order(v_new_ord, v_can_finance),
        'productionStock', v_ps_out,
        'productionStockMovements', COALESCE(v_payload->'productionStockMovements', '[]'::jsonb)
      );
    END;

  -- ========================
  -- 3. Al-Siraj Status
  -- ========================
  ELSIF p_action = 'saveSiraj' THEN
    IF NOT public._pwa_has_perm(v_user, 'siraj') THEN RAISE EXCEPTION 'ليس لديك صلاحية تأكيد البيع في السراج.'; END IF;
    v_ord_id := p_body->>'orderId';
    FOR i IN 0..GREATEST(-1, jsonb_array_length(v_orders) - 1) LOOP
      IF (v_orders->i->>'id') = v_ord_id THEN v_ord := v_orders->i; v_ord_idx := i; EXIT; END IF;
    END LOOP;
    IF v_ord IS NULL THEN RAISE EXCEPTION 'الطلب غير موجود.'; END IF;

    DECLARE
      v_sold boolean := COALESCE((p_body->>'sirajSold')::boolean, false);
    BEGIN
      v_new_ord := v_ord || jsonb_build_object(
        'sirajSold', v_sold,
        'sirajInvoiceNo', CASE WHEN v_sold THEN trim(COALESCE(p_body->>'sirajInvoiceNo', '')) ELSE '' END,
        'sirajSoldDate', CASE WHEN v_sold THEN COALESCE(NULLIF(p_body->>'sirajSoldDate', ''), v_today) ELSE '' END,
        'updatedAt', v_now_iso
      );
      v_orders := jsonb_set(v_orders, ARRAY[v_ord_idx::text], v_new_ord);
      v_payload := jsonb_set(v_payload, '{orders}', v_orders);
      PERFORM public._pwa_save_payload(v_payload);
      RETURN jsonb_build_object('order', public._pwa_redact_order(v_new_ord, v_can_finance));
    END;

  -- ========================
  -- 4. Financial Payments (Strictly Blocked without payments perm)
  -- ========================
  ELSIF p_action = 'savePayments' THEN
    IF NOT public._pwa_has_perm(v_user, 'payments') THEN RAISE EXCEPTION 'ليس لديك صلاحية تسجيل الدفعات المالية.'; END IF;
    v_ord_id := p_body->>'orderId';
    FOR i IN 0..GREATEST(-1, jsonb_array_length(v_orders) - 1) LOOP
      IF (v_orders->i->>'id') = v_ord_id THEN v_ord := v_orders->i; v_ord_idx := i; EXIT; END IF;
    END LOOP;
    IF v_ord IS NULL THEN RAISE EXCEPTION 'الطلب غير موجود.'; END IF;

    DECLARE
      v_def_rate numeric := GREATEST(1, COALESCE((v_ord->>'exchangeRate')::numeric, 1700));
      v_clean_logs jsonb := '[]'::jsonb;
      v_kept_ids text[] := ARRAY[]::text[];
      v_sum_usd numeric := 0;
      v_cur text;
      v_rate numeric;
      v_amt numeric;
      v_amt_usd numeric;
      v_lid text;
      v_dep numeric;
    BEGIN
      FOR v_elem IN SELECT value FROM jsonb_array_elements(COALESCE(p_body->'paymentLogs', '[]'::jsonb)) LOOP
        v_lid := COALESCE(NULLIF(v_elem->>'id', ''), 'pay-' || floor(extract(epoch FROM now()) * 1000)::bigint);
        v_kept_ids := array_append(v_kept_ids, v_lid);
        v_cur := CASE WHEN (v_elem->>'currency') = 'USD' THEN 'USD' ELSE 'IQD' END;
        v_rate := CASE WHEN COALESCE((v_elem->>'exchangeRate')::numeric, 0) > 0 THEN (v_elem->>'exchangeRate')::numeric ELSE v_def_rate END;
        v_amt := GREATEST(0, COALESCE((v_elem->>'amount')::numeric, 0));
        v_amt_usd := CASE WHEN v_cur = 'USD' THEN v_amt ELSE round((v_amt / v_rate)::numeric, 2) END;
        v_sum_usd := v_sum_usd + v_amt_usd;
        v_clean_logs := v_clean_logs || jsonb_build_array(jsonb_build_object(
          'id', v_lid,
          'date', COALESCE(NULLIF(v_elem->>'date', ''), v_today),
          'amount', v_amt,
          'currency', v_cur,
          'exchangeRate', v_rate,
          'amountUsd', v_amt_usd,
          'notes', COALESCE(v_elem->>'notes', '')
        ));
      END LOOP;

      FOR v_elem IN SELECT value FROM jsonb_array_elements(COALESCE(v_ord->'paymentLogs', '[]'::jsonb)) LOOP
        IF COALESCE(v_elem->>'id', '') <> '' AND NOT ((v_elem->>'id') = ANY(v_kept_ids)) THEN
          v_tombs := jsonb_set(v_tombs, ARRAY['subLogs', v_elem->>'id'], to_jsonb(v_now_iso), true);
        END IF;
      END LOOP;

      v_dep := CASE WHEN (v_ord->>'currency') = 'USD' THEN round(v_sum_usd, 2) ELSE round(v_sum_usd * v_def_rate) END;
      v_new_ord := v_ord || jsonb_build_object('depositInput', v_dep, 'paymentLogs', v_clean_logs, 'updatedAt', v_now_iso);
      v_orders := jsonb_set(v_orders, ARRAY[v_ord_idx::text], v_new_ord);
      v_payload := jsonb_set(jsonb_set(v_payload, '{orders}', v_orders), '{tombstones}', v_tombs);
      PERFORM public._pwa_save_payload(v_payload);
      RETURN jsonb_build_object('order', public._pwa_redact_order(v_new_ord, v_can_finance));
    END;

  -- ========================
  -- 5. Orders Create / Update / Delete (Blocked unless orders_edit / orders_delete)
  -- ========================
  ELSIF p_action = 'createOrder' THEN
    IF NOT public._pwa_has_perm(v_user, 'orders_edit') THEN RAISE EXCEPTION 'ليس لديك صلاحية إنشاء الطلبات.'; END IF;
    DECLARE
      v_cname text := trim(COALESCE(p_body->>'customerName', ''));
      v_ono text := trim(COALESCE(p_body->>'orderNumber', ''));
      v_req_d int := GREATEST(0, COALESCE((p_body->>'doorsCount')::int, 0));
      v_req_j int := GREATEST(0, COALESCE((p_body->>'jarjoobaCount')::int, 0));
      v_req_k int := GREATEST(0, COALESCE((p_body->>'coversCount')::int, 0));
      v_del_d int := GREATEST(0, COALESCE((p_body->>'deliveredDoors')::int, 0));
      v_del_j int := GREATEST(0, COALESCE((p_body->>'deliveredJarjooba')::int, 0));
      v_del_k int := GREATEST(0, COALESCE((p_body->>'deliveredCovers')::int, 0));
      v_pd int := 0; v_pj int := 0; v_pk int := 0;
      v_dup boolean := false;
      v_max_no int := 400;
    BEGIN
      IF v_cname = '' THEN RAISE EXCEPTION 'يرجى إدخال اسم العميل.'; END IF;
      SELECT
        COALESCE(SUM(GREATEST(0, COALESCE((l->>'doorsQty')::int, 0))), 0),
        COALESCE(SUM(GREATEST(0, COALESCE((l->>'jarjoobaQty')::int, 0))), 0),
        COALESCE(SUM(GREATEST(0, COALESCE((l->>'coversQty')::int, 0))), 0)
      INTO v_pd, v_pj, v_pk
      FROM jsonb_array_elements(COALESCE(p_body->'productionLogs', '[]'::jsonb)) l;
      IF v_del_d > v_req_d OR v_del_j > v_req_j OR v_del_k > v_req_k THEN
        RAISE EXCEPTION 'التسليم أكبر من الطلب';
      END IF;
      IF v_del_d > v_pd OR v_del_j > v_pj OR v_del_k > v_pk THEN
        RAISE EXCEPTION 'التسليم أكبر من التصنيع';
      END IF;
      SELECT EXISTS (
        SELECT 1 FROM jsonb_array_elements(v_orders) o WHERE trim(COALESCE(o->>'orderNumber', '')) = v_ono
      ) INTO v_dup;
      IF v_ono = '' OR v_dup THEN
        SELECT COALESCE(MAX((o->>'orderNumber')::int), 400) INTO v_max_no
        FROM jsonb_array_elements(v_orders) o WHERE (o->>'orderNumber') ~ '^\d+$';
        v_ono := (v_max_no + 1)::text;
      END IF;

      v_new_ord := jsonb_build_object(
        'id', 'order-' || floor(extract(epoch FROM now()) * 1000)::bigint || '-' || encode(gen_random_bytes(2), 'hex'),
        'orderNumber', v_ono,
        'orderDate', COALESCE(NULLIF(p_body->>'orderDate', ''), v_today),
        'customerName', v_cname,
        'phone', COALESCE(p_body->>'phone', ''),
        'governorate', COALESCE(NULLIF(p_body->>'governorate', ''), 'كربلاء المقدسة'),
        'size', COALESCE(p_body->>'size', ''),
        'model', COALESCE(p_body->>'model', ''),
        'color', COALESCE(p_body->>'color', ''),
        'doorsCount', GREATEST(0, COALESCE((p_body->>'doorsCount')::int, 0)),
        'doorPriceUsd', CASE WHEN v_can_finance THEN GREATEST(0, COALESCE((p_body->>'doorPriceUsd')::numeric, 0)) ELSE 0 END,
        'jarjoobaCount', GREATEST(0, COALESCE((p_body->>'jarjoobaCount')::int, 0)),
        'jarjoobaPriceUsd', CASE WHEN v_can_finance THEN GREATEST(0, COALESCE((p_body->>'jarjoobaPriceUsd')::numeric, 0)) ELSE 0 END,
        'coversCount', GREATEST(0, COALESCE((p_body->>'coversCount')::int, 0)),
        'coversPriceUsd', CASE WHEN v_can_finance THEN GREATEST(0, COALESCE((p_body->>'coversPriceUsd')::numeric, 0)) ELSE 0 END,
        'jarjoobaLength', COALESCE(p_body->>'jarjoobaLength', ''),
        'coversLength', COALESCE(p_body->>'coversLength', ''),
        'jarjoobaWidth', COALESCE(p_body->>'jarjoobaWidth', ''),
        'lockType', COALESCE(NULLIF(p_body->>'lockType', ''), 'نعم'),
        'lockCount', GREATEST(0, COALESCE((p_body->>'lockCount')::int, 0)),
        'lockPriceUsd', CASE WHEN v_can_finance THEN GREATEST(0, COALESCE((p_body->>'lockPriceUsd')::numeric, 0)) ELSE 0 END,
        'currency', CASE WHEN v_can_finance AND (p_body->>'currency') = 'USD' THEN 'USD' ELSE 'IQD' END,
        'exchangeRate', CASE WHEN v_can_finance AND COALESCE((p_body->>'exchangeRate')::numeric, 0) > 0 THEN (p_body->>'exchangeRate')::numeric ELSE 1700 END,
        'depositInput', CASE WHEN v_can_finance THEN GREATEST(0, COALESCE((p_body->>'depositInput')::numeric, 0)) ELSE 0 END,
        'manufacturingDate', COALESCE(NULLIF(p_body->>'manufacturingDate', ''), v_today),
        'deliveryDate', COALESCE(NULLIF(p_body->>'deliveryDate', ''), v_today),
        'deliveredDoors', 0, 'deliveredJarjooba', 0, 'deliveredCovers', 0,
        'producedDoors', 0, 'producedJarjooba', 0, 'producedCovers', 0,
        'productionLogs', '[]'::jsonb, 'deliveryLogs', '[]'::jsonb, 'paymentLogs', '[]'::jsonb,
        'receiverName', COALESCE(p_body->>'receiverName', ''),
        'notes', COALESCE(p_body->>'notes', ''),
        'deliveryStatus', 'قيد التصنيع',
        'doorImage', COALESCE(p_body->>'doorImage', ''),
        'includeJarjooba', COALESCE((p_body->>'includeJarjooba')::boolean, false),
        'includeCovers', COALESCE((p_body->>'includeCovers')::boolean, false),
        'updatedAt', v_now_iso
      );
      v_tombs := v_tombs #- ARRAY['orders', v_ono];
      v_orders := jsonb_build_array(v_new_ord) || v_orders;
      v_payload := jsonb_set(jsonb_set(v_payload, '{orders}', v_orders), '{tombstones}', v_tombs);
      PERFORM public._pwa_save_payload(v_payload);
      RETURN jsonb_build_object(
        'order', public._pwa_redact_order(v_new_ord, v_can_finance),
        'warehouseItems', v_wh_items,
        'warehouseMovements', CASE WHEN public._pwa_has_perm(v_user, 'warehouse') THEN v_wh_movs ELSE '[]'::jsonb END,
        'touchedCritical', '[]'::jsonb
      );
    END;

  ELSIF p_action = 'updateOrder' THEN
    IF NOT public._pwa_has_perm(v_user, 'orders_edit') THEN RAISE EXCEPTION 'ليس لديك صلاحية تعديل الطلبات.'; END IF;
    v_ord_id := p_body->>'id';
    FOR i IN 0..GREATEST(-1, jsonb_array_length(v_orders) - 1) LOOP
      IF (v_orders->i->>'id') = v_ord_id THEN v_ord := v_orders->i; v_ord_idx := i; EXIT; END IF;
    END LOOP;
    IF v_ord IS NULL THEN RAISE EXCEPTION 'الطلب غير موجود.'; END IF;
    IF coalesce(p_body->>'expectedUpdatedAt', '') <> ''
       AND coalesce(v_ord->>'updatedAt', '') <> ''
       AND (p_body->>'expectedUpdatedAt') <> (v_ord->>'updatedAt') THEN
      RAISE EXCEPTION 'تم تعديل هذا الطلب من جهاز آخر قبل حفظك — يرجى تحديث البيانات والمحاولة مرة أخرى.';
    END IF;
    IF trim(COALESCE(p_body->'order'->>'customerName', v_ord->>'customerName')) = '' THEN
      RAISE EXCEPTION 'يرجى إدخال اسم العميل.';
    END IF;
    DECLARE
      v_in jsonb := COALESCE(p_body->'order', '{}'::jsonb);
      v_pd int := 0; v_pj int := 0; v_pk int := 0;
      v_req_d int; v_req_j int; v_req_k int;
      v_del_d int; v_del_j int; v_del_k int;
    BEGIN
      v_new_ord := v_ord || jsonb_build_object(
        'orderDate', COALESCE(v_in->>'orderDate', v_ord->>'orderDate'),
        'customerName', trim(COALESCE(v_in->>'customerName', v_ord->>'customerName')),
        'phone', COALESCE(v_in->>'phone', v_ord->>'phone'),
        'governorate', COALESCE(v_in->>'governorate', v_ord->>'governorate'),
        'size', COALESCE(v_in->>'size', v_ord->>'size'),
        'model', COALESCE(v_in->>'model', v_ord->>'model'),
        'color', COALESCE(v_in->>'color', v_ord->>'color'),
        'doorsCount', CASE WHEN v_in ? 'doorsCount' THEN GREATEST(0, (v_in->>'doorsCount')::int) ELSE (v_ord->>'doorsCount')::int END,
        'jarjoobaCount', CASE WHEN v_in ? 'jarjoobaCount' THEN GREATEST(0, (v_in->>'jarjoobaCount')::int) ELSE (v_ord->>'jarjoobaCount')::int END,
        'coversCount', CASE WHEN v_in ? 'coversCount' THEN GREATEST(0, (v_in->>'coversCount')::int) ELSE (v_ord->>'coversCount')::int END,
        'jarjoobaLength', COALESCE(v_in->>'jarjoobaLength', v_ord->>'jarjoobaLength'),
        'coversLength', COALESCE(v_in->>'coversLength', v_ord->>'coversLength'),
        'jarjoobaWidth', COALESCE(v_in->>'jarjoobaWidth', v_ord->>'jarjoobaWidth'),
        'lockType', COALESCE(v_in->>'lockType', v_ord->>'lockType'),
        'lockCount', CASE WHEN v_in ? 'lockCount' THEN GREATEST(0, (v_in->>'lockCount')::int) ELSE (v_ord->>'lockCount')::int END,
        'manufacturingDate', COALESCE(v_in->>'manufacturingDate', v_ord->>'manufacturingDate'),
        'deliveryDate', COALESCE(v_in->>'deliveryDate', v_ord->>'deliveryDate'),
        'receiverName', COALESCE(v_in->>'receiverName', v_ord->>'receiverName'),
        'notes', COALESCE(v_in->>'notes', v_ord->>'notes'),
        'doorImage', CASE WHEN v_in ? 'doorImage' THEN COALESCE(v_in->>'doorImage', '') ELSE COALESCE(v_ord->>'doorImage', '') END,
        'includeJarjooba', CASE WHEN v_in ? 'includeJarjooba' THEN COALESCE((v_in->>'includeJarjooba')::boolean, false) ELSE COALESCE((v_ord->>'includeJarjooba')::boolean, false) END,
        'includeCovers', CASE WHEN v_in ? 'includeCovers' THEN COALESCE((v_in->>'includeCovers')::boolean, false) ELSE COALESCE((v_ord->>'includeCovers')::boolean, false) END,
        'doorPriceUsd', CASE WHEN v_can_finance AND (v_in ? 'doorPriceUsd') THEN GREATEST(0, (v_in->>'doorPriceUsd')::numeric) ELSE COALESCE((v_ord->>'doorPriceUsd')::numeric, 0) END,
        'jarjoobaPriceUsd', CASE WHEN v_can_finance AND (v_in ? 'jarjoobaPriceUsd') THEN GREATEST(0, (v_in->>'jarjoobaPriceUsd')::numeric) ELSE COALESCE((v_ord->>'jarjoobaPriceUsd')::numeric, 0) END,
        'coversPriceUsd', CASE WHEN v_can_finance AND (v_in ? 'coversPriceUsd') THEN GREATEST(0, (v_in->>'coversPriceUsd')::numeric) ELSE COALESCE((v_ord->>'coversPriceUsd')::numeric, 0) END,
        'lockPriceUsd', CASE WHEN v_can_finance AND (v_in ? 'lockPriceUsd') THEN GREATEST(0, (v_in->>'lockPriceUsd')::numeric) ELSE COALESCE((v_ord->>'lockPriceUsd')::numeric, 0) END,
        'currency', CASE WHEN v_can_finance AND ((v_in->>'currency') IN ('USD', 'IQD')) THEN (v_in->>'currency') ELSE COALESCE(v_ord->>'currency', 'IQD') END,
        'exchangeRate', CASE WHEN v_can_finance AND (v_in ? 'exchangeRate') AND COALESCE((v_in->>'exchangeRate')::numeric, 0) > 0 THEN (v_in->>'exchangeRate')::numeric ELSE COALESCE((v_ord->>'exchangeRate')::numeric, 1700) END,
        'depositInput', CASE WHEN v_can_finance AND jsonb_array_length(COALESCE(v_ord->'paymentLogs', '[]'::jsonb)) = 0 AND (v_in ? 'depositInput') THEN GREATEST(0, (v_in->>'depositInput')::numeric) ELSE COALESCE((v_ord->>'depositInput')::numeric, 0) END,
        'updatedAt', v_now_iso
      );
      v_req_d := GREATEST(0, COALESCE((v_new_ord->>'doorsCount')::int, 0));
      v_req_j := GREATEST(0, COALESCE((v_new_ord->>'jarjoobaCount')::int, 0));
      v_req_k := GREATEST(0, COALESCE((v_new_ord->>'coversCount')::int, 0));
      v_del_d := GREATEST(0, COALESCE((v_new_ord->>'deliveredDoors')::int, 0));
      v_del_j := GREATEST(0, COALESCE((v_new_ord->>'deliveredJarjooba')::int, 0));
      v_del_k := GREATEST(0, COALESCE((v_new_ord->>'deliveredCovers')::int, 0));
      SELECT
        COALESCE(SUM(GREATEST(0, COALESCE((l->>'doorsQty')::int, 0))), 0),
        COALESCE(SUM(GREATEST(0, COALESCE((l->>'jarjoobaQty')::int, 0))), 0),
        COALESCE(SUM(GREATEST(0, COALESCE((l->>'coversQty')::int, 0))), 0)
      INTO v_pd, v_pj, v_pk
      FROM jsonb_array_elements(COALESCE(v_new_ord->'productionLogs', '[]'::jsonb)) l;
      IF v_del_d > v_req_d OR v_del_j > v_req_j OR v_del_k > v_req_k THEN
        RAISE EXCEPTION 'التسليم أكبر من الطلب';
      END IF;
      IF v_del_d > v_pd OR v_del_j > v_pj OR v_del_k > v_pk THEN
        RAISE EXCEPTION 'التسليم أكبر من التصنيع';
      END IF;
      v_orders := jsonb_set(v_orders, ARRAY[v_ord_idx::text], v_new_ord);
      v_payload := jsonb_set(v_payload, '{orders}', v_orders);
      PERFORM public._pwa_save_payload(v_payload);
      RETURN jsonb_build_object(
        'order', public._pwa_redact_order(v_new_ord, v_can_finance),
        'warehouseItems', v_wh_items,
        'warehouseMovements', CASE WHEN public._pwa_has_perm(v_user, 'warehouse') THEN v_wh_movs ELSE '[]'::jsonb END,
        'touchedCritical', '[]'::jsonb
      );
    END;

  ELSIF p_action = 'deleteOrder' THEN
    IF NOT public._pwa_has_perm(v_user, 'orders_delete') THEN RAISE EXCEPTION 'ليس لديك صلاحية حذف الطلبات.'; END IF;
    v_ord_id := p_body->>'id';
    FOR i IN 0..GREATEST(-1, jsonb_array_length(v_orders) - 1) LOOP
      IF (v_orders->i->>'id') = v_ord_id THEN v_ord := v_orders->i; v_ord_idx := i; EXIT; END IF;
    END LOOP;
    IF v_ord IS NULL THEN RAISE EXCEPTION 'الطلب غير موجود.'; END IF;

    v_orders := v_orders - v_ord_idx;
    IF trim(COALESCE(v_ord->>'orderNumber', '')) <> '' THEN
      v_tombs := jsonb_set(v_tombs, ARRAY['orders', trim(v_ord->>'orderNumber')], to_jsonb(v_now_iso), true);
    END IF;
    v_payload := jsonb_set(jsonb_set(v_payload, '{orders}', v_orders), '{tombstones}', v_tombs);
    PERFORM public._pwa_save_payload(v_payload);
    RETURN jsonb_build_object(
      'deletedOrderNumber', COALESCE(v_ord->>'orderNumber', ''),
      'warehouseItems', v_wh_items,
      'warehouseMovements', CASE WHEN public._pwa_has_perm(v_user, 'warehouse') THEN v_wh_movs ELSE '[]'::jsonb END
    );

  -- ========================
  -- 6. Lists Update
  -- ========================
  ELSIF p_action = 'updateLists' THEN
    IF NOT public._pwa_has_perm(v_user, 'lists') THEN RAISE EXCEPTION 'ليس لديك صلاحية تعديل القوائم المنسدلة.'; END IF;
    v_payload := jsonb_set(jsonb_set(v_payload, '{lists}', p_body), '{listsUpdatedAt}', to_jsonb(v_now_iso));
    PERFORM public._pwa_save_payload(v_payload);
    RETURN jsonb_build_object('lists', p_body);

  -- ========================
  -- 7. Warehouse Operations (Strictly Requires warehouse perm)
  -- ========================
  ELSIF p_action = 'warehouseIncoming' THEN
    IF NOT public._pwa_has_perm(v_user, 'warehouse') THEN RAISE EXCEPTION 'ليس لديك صلاحية إدارة المخزن.'; END IF;
    DECLARE
      v_name text := trim(COALESCE(p_body->>'name', ''));
      v_unit text := COALESCE(NULLIF(trim(COALESCE(p_body->>'unit', '')), ''), 'قطعة');
      v_qty numeric := GREATEST(0, COALESCE((p_body->>'qty')::numeric, 0));
      v_min numeric := GREATEST(0, COALESCE((p_body->>'minAlert')::numeric, 0));
      v_dt text := COALESCE(NULLIF(p_body->>'date', ''), v_today);
      v_notes text := COALESCE(p_body->>'notes', '');
      v_cat text := CASE WHEN (p_body->>'category') IN ('cnc', 'imported') THEN (p_body->>'category') ELSE 'shared' END;
      v_idx int := -1;
      v_cur jsonb;
    BEGIN
      IF v_name = '' THEN RAISE EXCEPTION 'يرجى تحديد اسم المادة.'; END IF;
      FOR i IN 0..GREATEST(-1, jsonb_array_length(v_wh_items) - 1) LOOP
        IF (v_wh_items->i->>'name') = v_name THEN v_idx := i; EXIT; END IF;
      END LOOP;
      IF v_idx >= 0 THEN
        v_cur := v_wh_items->v_idx;
        v_cur := v_cur || jsonb_build_object(
          'unit', COALESCE(NULLIF(v_unit, ''), v_cur->>'unit'),
          'incomingQty', round((COALESCE((v_cur->>'incomingQty')::numeric, 0) + v_qty)::numeric, 4),
          'minAlert', CASE WHEN v_min > 0 THEN v_min ELSE COALESCE((v_cur->>'minAlert')::numeric, 0) END,
          'category', v_cat,
          'updatedAt', v_now_iso
        );
        IF p_body ? 'itemKind' AND COALESCE(p_body->>'itemKind', '') <> '' THEN v_cur := v_cur || jsonb_build_object('itemKind', p_body->>'itemKind'); END IF;
        IF p_body ? 'defaultVeneer' THEN v_cur := v_cur || jsonb_build_object('defaultVeneer', COALESCE(p_body->>'defaultVeneer', '')); END IF;
        IF p_body ? 'defaultEdgeBand' THEN v_cur := v_cur || jsonb_build_object('defaultEdgeBand', COALESCE(p_body->>'defaultEdgeBand', '')); END IF;
        IF p_body ? 'imageData' THEN v_cur := v_cur || jsonb_build_object('imageData', COALESCE(p_body->>'imageData', '')); END IF;
        IF p_body ? 'itemCode' THEN v_cur := v_cur || jsonb_build_object('itemCode', COALESCE(p_body->>'itemCode', '')); END IF;
        v_wh_items := jsonb_set(v_wh_items, ARRAY[v_idx::text], v_cur);
      ELSE
        v_cur := jsonb_strip_nulls(jsonb_build_object(
          'id', 'wh-' || floor(extract(epoch FROM now()) * 1000)::bigint,
          'name', v_name,
          'unit', v_unit,
          'incomingQty', v_qty,
          'consumedQty', 0,
          'minAlert', v_min,
          'category', v_cat,
          'itemKind', NULLIF(COALESCE(p_body->>'itemKind', ''), ''),
          'defaultVeneer', NULLIF(COALESCE(p_body->>'defaultVeneer', ''), ''),
          'defaultEdgeBand', NULLIF(COALESCE(p_body->>'defaultEdgeBand', ''), ''),
          'imageData', NULLIF(COALESCE(p_body->>'imageData', ''), ''),
          'itemCode', NULLIF(COALESCE(p_body->>'itemCode', ''), ''),
          'updatedAt', v_now_iso
        ));
        v_wh_items := v_wh_items || jsonb_build_array(v_cur);
      END IF;

      v_tombs := v_tombs #- ARRAY['warehouseItems', v_name];
      IF v_qty > 0 THEN
        v_wh_movs := jsonb_build_array(jsonb_build_object(
          'id', 'wm-' || floor(extract(epoch FROM now()) * 1000)::bigint || '-' || encode(gen_random_bytes(2), 'hex'),
          'date', v_dt, 'itemName', v_name, 'type', 'وارد', 'qty', v_qty,
          'orderNumber', '', 'notes', v_notes, 'category', v_cat
        )) || v_wh_movs;
      END IF;
      v_payload := jsonb_set(jsonb_set(jsonb_set(v_payload, '{warehouseItems}', v_wh_items), '{warehouseMovements}', v_wh_movs), '{tombstones}', v_tombs);
      PERFORM public._pwa_save_payload(v_payload);
      RETURN jsonb_build_object('warehouseItems', v_wh_items, 'warehouseMovements', v_wh_movs);
    END;

  ELSIF p_action = 'warehouseConsumed' THEN
    IF NOT public._pwa_has_perm(v_user, 'warehouse') THEN RAISE EXCEPTION 'ليس لديك صلاحية إدارة المخزن.'; END IF;
    DECLARE
      v_name text := trim(COALESCE(p_body->>'name', ''));
      v_qty numeric := GREATEST(0, COALESCE((p_body->>'qty')::numeric, 0));
      v_ono text := COALESCE(p_body->>'orderNumber', '');
      v_dt text := COALESCE(NULLIF(p_body->>'date', ''), v_today);
      v_notes text := COALESCE(p_body->>'notes', '');
      v_idx int := -1;
      v_cur jsonb;
      v_rem numeric;
      v_min numeric;
    BEGIN
      FOR i IN 0..GREATEST(-1, jsonb_array_length(v_wh_items) - 1) LOOP
        IF (v_wh_items->i->>'name') = v_name THEN v_idx := i; EXIT; END IF;
      END LOOP;
      IF v_idx < 0 OR v_qty <= 0 THEN RAISE EXCEPTION 'بيانات الاستهلاك غير صالحة.'; END IF;
      v_cur := v_wh_items->v_idx;
      v_cur := v_cur || jsonb_build_object(
        'consumedQty', round((COALESCE((v_cur->>'consumedQty')::numeric, 0) + v_qty)::numeric, 4),
        'updatedAt', v_now_iso
      );
      v_wh_items := jsonb_set(v_wh_items, ARRAY[v_idx::text], v_cur);
      v_wh_movs := jsonb_build_array(jsonb_build_object(
        'id', 'wm-' || floor(extract(epoch FROM now()) * 1000)::bigint || '-' || encode(gen_random_bytes(2), 'hex'),
        'date', v_dt, 'itemName', v_name, 'type', 'مستهلك', 'qty', v_qty,
        'orderNumber', v_ono, 'notes', v_notes, 'category', COALESCE(v_cur->>'category', 'shared')
      )) || v_wh_movs;
      v_payload := jsonb_set(jsonb_set(v_payload, '{warehouseItems}', v_wh_items), '{warehouseMovements}', v_wh_movs);
      PERFORM public._pwa_save_payload(v_payload);
      v_rem := COALESCE((v_cur->>'incomingQty')::numeric, 0) - COALESCE((v_cur->>'consumedQty')::numeric, 0);
      v_min := COALESCE((v_cur->>'minAlert')::numeric, 0);
      RETURN jsonb_build_object(
        'warehouseItems', v_wh_items,
        'warehouseMovements', v_wh_movs,
        'touchedCritical', CASE WHEN v_rem <= 0 OR (v_min > 0 AND v_rem <= v_min) THEN v_cur ELSE NULL END
      );
    END;

  ELSIF p_action = 'warehouseAdjust' THEN
    IF NOT public._pwa_has_perm(v_user, 'warehouse') THEN RAISE EXCEPTION 'ليس لديك صلاحية إدارة المخزن.'; END IF;
    DECLARE
      v_name text := trim(COALESCE(p_body->>'name', ''));
      v_target numeric := GREATEST(0, COALESCE((p_body->>'targetRemaining')::numeric, 0));
      v_dt text := COALESCE(NULLIF(p_body->>'date', ''), v_today);
      v_notes text := trim(COALESCE(p_body->>'notes', ''));
      v_idx int := -1;
      v_cur jsonb; v_cur_rem numeric; v_diff numeric;
    BEGIN
      FOR i IN 0..GREATEST(-1, jsonb_array_length(v_wh_items) - 1) LOOP
        IF (v_wh_items->i->>'name') = v_name THEN v_idx := i; EXIT; END IF;
      END LOOP;
      IF v_idx < 0 THEN RAISE EXCEPTION 'المادة غير موجودة.'; END IF;
      v_cur := v_wh_items->v_idx;
      v_cur_rem := round((COALESCE((v_cur->>'incomingQty')::numeric, 0) - COALESCE((v_cur->>'consumedQty')::numeric, 0))::numeric, 4);
      v_diff := round((v_target - v_cur_rem)::numeric, 4);
      IF abs(v_diff) >= 0.0001 THEN
        IF v_diff > 0 THEN
          v_cur := v_cur || jsonb_build_object('incomingQty', round((COALESCE((v_cur->>'incomingQty')::numeric, 0) + v_diff)::numeric, 4), 'updatedAt', v_now_iso);
        ELSE
          v_cur := v_cur || jsonb_build_object('consumedQty', round((COALESCE((v_cur->>'consumedQty')::numeric, 0) + abs(v_diff))::numeric, 4), 'updatedAt', v_now_iso);
        END IF;
        v_wh_items := jsonb_set(v_wh_items, ARRAY[v_idx::text], v_cur);
        v_wh_movs := jsonb_build_array(jsonb_build_object(
          'id', 'wm-' || floor(extract(epoch FROM now()) * 1000)::bigint || '-' || encode(gen_random_bytes(2), 'hex'),
          'date', v_dt, 'itemName', v_name,
          'type', CASE WHEN v_diff > 0 THEN 'وارد' ELSE 'مستهلك' END,
          'qty', abs(v_diff), 'orderNumber', 'جرد',
          'notes', CASE WHEN v_notes <> '' THEN 'تسوية جردية: ' || v_notes ELSE 'تسوية جردية للرصيد الفعلي' END,
          'category', COALESCE(v_cur->>'category', 'shared')
        )) || v_wh_movs;
        v_payload := jsonb_set(jsonb_set(v_payload, '{warehouseItems}', v_wh_items), '{warehouseMovements}', v_wh_movs);
        PERFORM public._pwa_save_payload(v_payload);
      END IF;
      RETURN jsonb_build_object('warehouseItems', v_wh_items, 'warehouseMovements', v_wh_movs);
    END;

  ELSIF p_action = 'warehouseRename' THEN
    IF NOT public._pwa_has_perm(v_user, 'warehouse') THEN RAISE EXCEPTION 'ليس لديك صلاحية إدارة المخزن.'; END IF;
    DECLARE
      v_old text := trim(COALESCE(p_body->>'oldName', ''));
      v_new text := trim(COALESCE(p_body->>'newName', ''));
      v_dup boolean := false;
    BEGIN
      IF v_old = '' OR v_new = '' OR v_old = v_new THEN RAISE EXCEPTION 'الاسم الجديد غير صالح.'; END IF;
      SELECT EXISTS (
        SELECT 1 FROM jsonb_array_elements(v_wh_items) it
        WHERE lower(trim(it->>'name')) = lower(v_new) AND (it->>'name') <> v_old
      ) INTO v_dup;
      IF v_dup THEN RAISE EXCEPTION 'يوجد صنف آخر بنفس الاسم.'; END IF;

      SELECT COALESCE(jsonb_agg(
        CASE WHEN (it->>'name') = v_old THEN it || jsonb_build_object('name', v_new, 'updatedAt', v_now_iso) ELSE it END
      ), '[]'::jsonb) INTO v_wh_items FROM jsonb_array_elements(v_wh_items) it;

      SELECT COALESCE(jsonb_agg(
        CASE WHEN (m->>'itemName') = v_old THEN m || jsonb_build_object('itemName', v_new) ELSE m END
      ), '[]'::jsonb) INTO v_wh_movs FROM jsonb_array_elements(v_wh_movs) m;

      SELECT COALESCE(jsonb_agg(
        CASE WHEN (r->>'itemName') = v_old THEN r || jsonb_build_object('itemName', v_new, 'updatedAt', v_now_iso) ELSE r END
      ), '[]'::jsonb) INTO v_boms FROM jsonb_array_elements(v_boms) r;

      v_tombs := jsonb_set(v_tombs, ARRAY['warehouseItems', v_old], to_jsonb(v_now_iso), true);
      v_payload := jsonb_set(jsonb_set(jsonb_set(jsonb_set(v_payload, '{warehouseItems}', v_wh_items), '{warehouseMovements}', v_wh_movs), '{bomRules}', v_boms), '{tombstones}', v_tombs);
      PERFORM public._pwa_save_payload(v_payload);
      RETURN jsonb_build_object('warehouseItems', v_wh_items, 'warehouseMovements', v_wh_movs, 'bomRules', v_boms);
    END;

  ELSIF p_action = 'warehouseDeleteItem' THEN
    IF NOT public._pwa_has_perm(v_user, 'warehouse') THEN RAISE EXCEPTION 'ليس لديك صلاحية إدارة المخزن.'; END IF;
    DECLARE v_name text := COALESCE(p_body->>'name', '');
    BEGIN
      SELECT COALESCE(jsonb_agg(it), '[]'::jsonb) INTO v_wh_items FROM jsonb_array_elements(v_wh_items) it WHERE (it->>'name') <> v_name;
      v_tombs := jsonb_set(v_tombs, ARRAY['warehouseItems', v_name], to_jsonb(v_now_iso), true);
      v_payload := jsonb_set(jsonb_set(v_payload, '{warehouseItems}', v_wh_items), '{tombstones}', v_tombs);
      PERFORM public._pwa_save_payload(v_payload);
      RETURN jsonb_build_object('warehouseItems', v_wh_items);
    END;

  ELSIF p_action = 'warehouseSaveBom' THEN
    IF NOT public._pwa_has_perm(v_user, 'warehouse') THEN RAISE EXCEPTION 'ليس لديك صلاحية إدارة المخزن.'; END IF;
    DECLARE
      v_dtype text := CASE WHEN (p_body->>'doorType') = 'imported' THEN 'imported' ELSE 'cnc' END;
      v_brack text := CASE WHEN (p_body->>'sizeBracket') = 'large' THEN 'large' ELSE 'small' END;
      v_iname text := trim(COALESCE(p_body->>'itemName', ''));
      v_unit text := COALESCE(NULLIF(trim(COALESCE(p_body->>'unit', '')), ''), 'قطعة');
      v_qpd numeric := GREATEST(0, COALESCE((p_body->>'qtyPerDoor')::numeric, 0));
      v_bidx int := -1;
      v_has_wh boolean := false;
    BEGIN
      IF v_iname = '' OR v_qpd <= 0 THEN RAISE EXCEPTION 'بيانات القاعدة غير صالحة.'; END IF;
      FOR i IN 0..GREATEST(-1, jsonb_array_length(v_boms) - 1) LOOP
        IF (v_boms->i->>'doorType') = v_dtype AND (v_boms->i->>'sizeBracket') = v_brack AND (v_boms->i->>'itemName') = v_iname THEN
          v_bidx := i; EXIT;
        END IF;
      END LOOP;
      IF v_bidx >= 0 THEN
        v_boms := jsonb_set(v_boms, ARRAY[v_bidx::text], (v_boms->v_bidx) || jsonb_build_object('unit', v_unit, 'qtyPerDoor', v_qpd, 'updatedAt', v_now_iso));
      ELSE
        v_boms := v_boms || jsonb_build_array(jsonb_build_object(
          'id', 'bom-' || floor(extract(epoch FROM now()) * 1000)::bigint,
          'doorType', v_dtype, 'sizeBracket', v_brack, 'itemName', v_iname, 'unit', v_unit, 'qtyPerDoor', v_qpd, 'updatedAt', v_now_iso
        ));
      END IF;
      SELECT EXISTS (SELECT 1 FROM jsonb_array_elements(v_wh_items) it WHERE (it->>'name') = v_iname) INTO v_has_wh;
      IF NOT v_has_wh THEN
        v_wh_items := v_wh_items || jsonb_build_array(jsonb_build_object(
          'id', 'wh-bom-' || floor(extract(epoch FROM now()) * 1000)::bigint,
          'name', v_iname, 'unit', v_unit, 'incomingQty', 0, 'consumedQty', 0, 'minAlert', 0, 'category', v_dtype, 'updatedAt', v_now_iso
        ));
      END IF;
      v_payload := jsonb_set(jsonb_set(v_payload, '{bomRules}', v_boms), '{warehouseItems}', v_wh_items);
      PERFORM public._pwa_save_payload(v_payload);
      RETURN jsonb_build_object('bomRules', v_boms, 'warehouseItems', v_wh_items);
    END;

  ELSIF p_action = 'warehouseDeleteBom' THEN
    IF NOT public._pwa_has_perm(v_user, 'warehouse') THEN RAISE EXCEPTION 'ليس لديك صلاحية إدارة المخزن.'; END IF;
    DECLARE v_bid text := COALESCE(p_body->>'ruleId', '');
    BEGIN
      SELECT COALESCE(jsonb_agg(r), '[]'::jsonb) INTO v_boms FROM jsonb_array_elements(v_boms) r WHERE (r->>'id') <> v_bid;
      v_tombs := jsonb_set(v_tombs, ARRAY['bomRules', v_bid], to_jsonb(v_now_iso), true);
      v_payload := jsonb_set(jsonb_set(v_payload, '{bomRules}', v_boms), '{tombstones}', v_tombs);
      PERFORM public._pwa_save_payload(v_payload);
      RETURN jsonb_build_object('bomRules', v_boms);
    END;

  ELSIF p_action = 'warehouseSaveLockType' THEN
    IF NOT public._pwa_has_perm(v_user, 'warehouse') THEN RAISE EXCEPTION 'ليس لديك صلاحية إدارة المخزن.'; END IF;
    DECLARE
      v_locks jsonb := COALESCE(v_payload->'lockTypeItems', '[]'::jsonb);
      v_lists jsonb := COALESCE(v_payload->'lists', '{}'::jsonb);
      v_lid text := trim(COALESCE(p_body->>'id', ''));
      v_name text := trim(COALESCE(p_body->>'name', ''));
      v_qty numeric := GREATEST(0, COALESCE((p_body->>'qty')::numeric, 0));
      v_min numeric := GREATEST(0, COALESCE((p_body->>'minAlert')::numeric, 0));
      v_notes text := trim(COALESCE(p_body->>'notes', ''));
      v_raw_img text := trim(COALESCE(p_body->>'imageData', ''));
      v_safe_img text := CASE WHEN v_raw_img = '__KEEP__' THEN '__KEEP__' WHEN v_raw_img LIKE 'data:image/%' AND length(v_raw_img) <= 220000 THEN v_raw_img ELSE '' END;
      v_idx int := -1; v_old jsonb := NULL; v_next_img text; v_lock_names jsonb := '[]'::jsonb;
    BEGIN
      IF v_name = '' THEN RAISE EXCEPTION 'يرجى إدخال اسم نوع الكيلون.'; END IF;
      IF v_lid <> '' THEN
        FOR i IN 0..GREATEST(-1, jsonb_array_length(v_locks) - 1) LOOP
          IF (v_locks->i->>'id') = v_lid THEN v_idx := i; v_old := v_locks->i; EXIT; END IF;
        END LOOP;
      END IF;
      IF v_idx < 0 THEN
        FOR i IN 0..GREATEST(-1, jsonb_array_length(v_locks) - 1) LOOP
          IF lower(trim(COALESCE(v_locks->i->>'name', ''))) = lower(v_name) THEN v_idx := i; v_old := v_locks->i; EXIT; END IF;
        END LOOP;
      END IF;
      IF v_idx >= 0 THEN
        v_next_img := CASE WHEN v_safe_img = '__KEEP__' OR (v_lid = '' AND v_safe_img = '') THEN COALESCE(v_old->>'imageData', '') ELSE v_safe_img END;
        v_locks := jsonb_set(v_locks, ARRAY[v_idx::text], v_old || jsonb_build_object(
          'name', v_name, 'qty', v_qty, 'minAlert', v_min, 'imageData', v_next_img, 'notes', v_notes, 'updatedAt', v_now_iso
        ));
      ELSE
        IF v_lid = '' THEN v_lid := 'lock-' || substr(md5(random()::text || v_now_iso), 1, 8); END IF;
        v_locks := v_locks || jsonb_build_array(jsonb_build_object(
          'id', v_lid, 'name', v_name, 'qty', v_qty, 'minAlert', v_min,
          'imageData', CASE WHEN v_safe_img = '__KEEP__' THEN '' ELSE v_safe_img END,
          'notes', v_notes, 'updatedAt', v_now_iso
        ));
      END IF;
      SELECT COALESCE(jsonb_agg(DISTINCT nm), '[]'::jsonb) INTO v_lock_names
        FROM (SELECT trim(COALESCE(x->>'name', '')) AS nm FROM jsonb_array_elements(v_locks) x WHERE trim(COALESCE(x->>'name', '')) <> ''
              UNION SELECT 'بدون') s;
      v_lists := jsonb_set(v_lists, '{lockTypes}', v_lock_names, true);
      v_payload := jsonb_set(jsonb_set(jsonb_set(v_payload, '{lockTypeItems}', v_locks, true), '{lists}', v_lists, true), '{listsUpdatedAt}', to_jsonb(v_now_iso), true);
      PERFORM public._pwa_save_payload(v_payload);
      RETURN jsonb_build_object('lockTypeItems', v_locks, 'lists', v_lists);
    END;

  ELSIF p_action = 'warehouseDeleteLockType' THEN
    IF NOT public._pwa_has_perm(v_user, 'warehouse') THEN RAISE EXCEPTION 'ليس لديك صلاحية إدارة المخزن.'; END IF;
    DECLARE
      v_locks jsonb := COALESCE(v_payload->'lockTypeItems', '[]'::jsonb);
      v_lists jsonb := COALESCE(v_payload->'lists', '{}'::jsonb);
      v_lid text := trim(COALESCE(p_body->>'id', ''));
      v_target jsonb := NULL; v_lock_names jsonb := '[]'::jsonb;
    BEGIN
      FOR i IN 0..GREATEST(-1, jsonb_array_length(v_locks) - 1) LOOP
        IF (v_locks->i->>'id') = v_lid THEN v_target := v_locks->i; EXIT; END IF;
      END LOOP;
      IF v_target IS NULL THEN RAISE EXCEPTION 'نوع الكيلون غير موجود.'; END IF;
      IF trim(COALESCE(v_target->>'name', '')) = 'بدون' THEN RAISE EXCEPTION 'لا يمكن حذف خيار «بدون».'; END IF;
      SELECT COALESCE(jsonb_agg(x), '[]'::jsonb) INTO v_locks FROM jsonb_array_elements(v_locks) x WHERE (x->>'id') <> v_lid;
      v_tombs := jsonb_set(v_tombs, ARRAY['lockTypeItems', v_lid], to_jsonb(v_now_iso), true);
      SELECT COALESCE(jsonb_agg(DISTINCT nm), '[]'::jsonb) INTO v_lock_names
        FROM (SELECT trim(COALESCE(x->>'name', '')) AS nm FROM jsonb_array_elements(v_locks) x WHERE trim(COALESCE(x->>'name', '')) <> ''
              UNION SELECT 'بدون') s;
      v_lists := jsonb_set(v_lists, '{lockTypes}', v_lock_names, true);
      v_payload := jsonb_set(jsonb_set(jsonb_set(jsonb_set(v_payload, '{lockTypeItems}', v_locks, true), '{lists}', v_lists, true), '{listsUpdatedAt}', to_jsonb(v_now_iso), true), '{tombstones}', v_tombs, true);
      PERFORM public._pwa_save_payload(v_payload);
      RETURN jsonb_build_object('lockTypeItems', v_locks, 'lists', v_lists);
    END;

  -- ========================
  -- 8. Production Surplus Stock (Requires production_stock perm)
  -- ========================
  ELSIF p_action = 'addProductionStock' THEN
    IF NOT public._pwa_has_perm(v_user, 'production_stock') THEN RAISE EXCEPTION 'ليس لديك صلاحية إدارة فائض الإنتاج.'; END IF;
    DECLARE
      v_raw_type text := trim(COALESCE(p_body->>'itemType', 'باب'));
      v_type text := CASE WHEN v_raw_type = 'جرجوبة' THEN 'جرجوبة' WHEN v_raw_type IN ('كفرات', 'كفر') THEN 'كفرات' ELSE 'باب' END;
      v_qty int := GREATEST(0, COALESCE((p_body->>'qty')::int, 0));
      v_measure text := trim(COALESCE(p_body->>'measure', ''));
      v_color text := trim(COALESCE(p_body->>'color', ''));
      v_model text := trim(COALESCE(p_body->>'model', ''));
      v_src text := COALESCE(NULLIF(trim(COALESCE(p_body->>'sourceOrderNo', '')), ''), 'إدخال يدوي');
      v_cdate text := COALESCE(NULLIF(trim(COALESCE(p_body->>'createdDate', '')), ''), v_today);
      v_notes text := trim(COALESCE(p_body->>'notes', ''));
      v_incoming_ts text := COALESCE(NULLIF(trim(COALESCE(p_body->>'updatedAt', '')), ''), v_now_iso);
      v_sid text := COALESCE(NULLIF(trim(COALESCE(p_body->>'id', '')), ''), 'ps-m-' || floor(extract(epoch FROM now()) * 1000)::bigint || '-' || v_qty);
      v_sidx int := -1; v_existing jsonb := NULL; v_item jsonb; v_ps_out jsonb;
    BEGIN
      IF v_qty <= 0 THEN RAISE EXCEPTION 'يرجى إدخال عدد أكبر من صفر.'; END IF;
      FOR i IN 0..GREATEST(-1, jsonb_array_length(v_ps) - 1) LOOP
        IF (v_ps->i->>'id') = v_sid THEN v_existing := v_ps->i; v_sidx := i; EXIT; END IF;
      END LOOP;
      IF v_existing IS NOT NULL THEN
        -- Latest-wins conflict resolution based on updatedAt timestamp
        IF v_incoming_ts >= COALESCE(v_existing->>'updatedAt', '') THEN
          v_item := v_existing || jsonb_build_object(
            'itemType', v_type, 'measure', v_measure, 'color', v_color, 'model', v_model,
            'qty', v_qty, 'sourceOrderNo', v_src, 'createdDate', v_cdate,
            'notes', v_notes, 'updatedAt', v_incoming_ts
          );
          v_ps := jsonb_set(v_ps, ARRAY[v_sidx::text], v_item);
          v_payload := jsonb_set(v_payload, '{productionStock}', v_ps);
          PERFORM public._pwa_save_payload(v_payload);
        END IF;
      ELSE
        v_item := jsonb_build_object(
          'id', v_sid, 'itemType', v_type, 'measure', v_measure, 'color', v_color, 'model', v_model,
          'qty', v_qty, 'sourceOrderNo', v_src, 'createdDate', v_cdate,
          'notes', v_notes, 'updatedAt', v_incoming_ts
        );
        v_ps := jsonb_build_array(v_item) || v_ps;
        v_ps_movs := jsonb_build_array(jsonb_build_object(
          'id', 'psm-m-' || floor(extract(epoch FROM now()) * 1000)::bigint,
          'stockId', v_sid, 'moveType', 'إدخال يدوي', 'qty', v_qty,
          'moveDate', v_cdate, 'refOrderNo', v_src, 'notes', v_notes
        )) || v_ps_movs;
        v_payload := jsonb_set(jsonb_set(v_payload, '{productionStock}', v_ps), '{productionStockMovements}', v_ps_movs);
        PERFORM public._pwa_save_payload(v_payload);
      END IF;
      SELECT COALESCE(jsonb_agg(s), '[]'::jsonb) INTO v_ps_out FROM jsonb_array_elements(v_ps) s WHERE COALESCE((s->>'qty')::int, 0) > 0;
      RETURN jsonb_build_object('productionStock', v_ps_out, 'productionStockMovements', v_ps_movs);
    END;

  ELSIF p_action = 'useProductionStock' THEN
    IF NOT public._pwa_has_perm(v_user, 'production_stock') THEN RAISE EXCEPTION 'ليس لديك صلاحية إدارة فائض الإنتاج.'; END IF;
    DECLARE
      v_sid text := p_body->>'stockId';
      v_qty int := GREATEST(0, COALESCE((p_body->>'qty')::int, 0));
      v_target text := trim(COALESCE(p_body->>'targetOrderNo', ''));
      v_notes text := COALESCE(NULLIF(trim(COALESCE(p_body->>'notes', '')), ''), 'استخدام فائض لطلب جديد');
      v_sidx int := -1; v_item jsonb := NULL; v_ps_out jsonb;
    BEGIN
      FOR i IN 0..GREATEST(-1, jsonb_array_length(v_ps) - 1) LOOP
        IF (v_ps->i->>'id') = v_sid THEN v_item := v_ps->i; v_sidx := i; EXIT; END IF;
      END LOOP;
      IF v_item IS NULL OR v_qty <= 0 OR v_qty > COALESCE((v_item->>'qty')::int, 0) OR v_target = '' THEN
        RAISE EXCEPTION 'الكمية غير متاحة أو رقم الطلب المستفيد مفقود.';
      END IF;
      v_item := v_item || jsonb_build_object('qty', COALESCE((v_item->>'qty')::int, 0) - v_qty, 'updatedAt', v_now_iso);
      v_ps := jsonb_set(v_ps, ARRAY[v_sidx::text], v_item);
      v_ps_movs := jsonb_build_array(jsonb_build_object(
        'id', 'psm-' || floor(extract(epoch FROM now()) * 1000)::bigint,
        'stockId', v_sid, 'moveType', 'استخدام لطلب', 'qty', v_qty,
        'moveDate', v_today, 'refOrderNo', v_target, 'notes', v_notes
      )) || v_ps_movs;
      v_payload := jsonb_set(jsonb_set(v_payload, '{productionStock}', v_ps), '{productionStockMovements}', v_ps_movs);
      PERFORM public._pwa_save_payload(v_payload);
      SELECT COALESCE(jsonb_agg(s), '[]'::jsonb) INTO v_ps_out FROM jsonb_array_elements(v_ps) s WHERE COALESCE((s->>'qty')::int, 0) > 0;
      RETURN jsonb_build_object('productionStock', v_ps_out, 'productionStockMovements', v_ps_movs);
    END;

  ELSIF p_action = 'adjustProductionStock' THEN
    IF NOT public._pwa_has_perm(v_user, 'production_stock') THEN RAISE EXCEPTION 'ليس لديك صلاحية إدارة فائض الإنتاج.'; END IF;
    DECLARE
      v_sid text := p_body->>'stockId';
      v_qty int := GREATEST(0, COALESCE((p_body->>'qty')::int, 0));
      v_reason text := COALESCE(NULLIF(trim(COALESCE(p_body->>'reason', '')), ''), 'تعديل جرد');
      v_sidx int := -1; v_item jsonb := NULL; v_ps_out jsonb;
    BEGIN
      FOR i IN 0..GREATEST(-1, jsonb_array_length(v_ps) - 1) LOOP
        IF (v_ps->i->>'id') = v_sid THEN v_item := v_ps->i; v_sidx := i; EXIT; END IF;
      END LOOP;
      IF v_item IS NULL THEN RAISE EXCEPTION 'العنصر غير موجود.'; END IF;
      v_item := v_item || jsonb_build_object('qty', v_qty, 'updatedAt', v_now_iso);
      v_ps := jsonb_set(v_ps, ARRAY[v_sidx::text], v_item);
      v_ps_movs := jsonb_build_array(jsonb_build_object(
        'id', 'psm-' || floor(extract(epoch FROM now()) * 1000)::bigint,
        'stockId', v_sid, 'moveType', 'تعديل جرد', 'qty', v_qty,
        'moveDate', v_today, 'refOrderNo', '', 'notes', v_reason
      )) || v_ps_movs;
      v_payload := jsonb_set(jsonb_set(v_payload, '{productionStock}', v_ps), '{productionStockMovements}', v_ps_movs);
      PERFORM public._pwa_save_payload(v_payload);
      SELECT COALESCE(jsonb_agg(s), '[]'::jsonb) INTO v_ps_out FROM jsonb_array_elements(v_ps) s WHERE COALESCE((s->>'qty')::int, 0) > 0;
      RETURN jsonb_build_object('productionStock', v_ps_out, 'productionStockMovements', v_ps_movs);
    END;

  ELSIF p_action = 'deleteProductionStock' THEN
    IF NOT public._pwa_has_perm(v_user, 'production_stock') THEN RAISE EXCEPTION 'ليس لديك صلاحية إدارة فائض الإنتاج.'; END IF;
    DECLARE
      v_sid text := p_body->>'stockId';
      v_reason text := COALESCE(NULLIF(trim(COALESCE(p_body->>'reason', '')), ''), 'مسح من مخزون الفائض');
      v_sidx int := -1; v_item jsonb := NULL; v_ps_out jsonb;
    BEGIN
      FOR i IN 0..GREATEST(-1, jsonb_array_length(v_ps) - 1) LOOP
        IF (v_ps->i->>'id') = v_sid THEN v_item := v_ps->i; v_sidx := i; EXIT; END IF;
      END LOOP;
      IF v_item IS NULL THEN RAISE EXCEPTION 'العنصر غير موجود.'; END IF;
      v_item := v_item || jsonb_build_object('qty', 0, 'updatedAt', v_now_iso);
      v_ps := jsonb_set(v_ps, ARRAY[v_sidx::text], v_item);
      v_tombs := jsonb_set(v_tombs, ARRAY['productionStock', v_sid], to_jsonb(v_now_iso), true);
      v_ps_movs := jsonb_build_array(jsonb_build_object(
        'id', 'psm-' || floor(extract(epoch FROM now()) * 1000)::bigint,
        'stockId', v_sid, 'moveType', 'مسح', 'qty', 0,
        'moveDate', v_today, 'refOrderNo', '', 'notes', v_reason
      )) || v_ps_movs;
      v_payload := jsonb_set(jsonb_set(jsonb_set(v_payload, '{productionStock}', v_ps), '{productionStockMovements}', v_ps_movs), '{tombstones}', v_tombs);
      PERFORM public._pwa_save_payload(v_payload);
      SELECT COALESCE(jsonb_agg(s), '[]'::jsonb) INTO v_ps_out FROM jsonb_array_elements(v_ps) s WHERE COALESCE((s->>'qty')::int, 0) > 0;
      RETURN jsonb_build_object('productionStock', v_ps_out, 'productionStockMovements', v_ps_movs);
    END;

  -- ========================
  -- 9. Self-Service Password Update & Users Admin
  -- ========================
  ELSIF p_action = 'updateOwnProfile' THEN
    DECLARE
      v_uid bigint := COALESCE((v_user->>'id')::bigint, -1);
      v_uname_match text := lower(trim(COALESCE(v_user->>'username', '')));
      v_uidx int := -1; v_target jsonb := NULL;
      v_cur_pw text := COALESCE(p_body->>'currentPassword', '');
      v_new_pw text := COALESCE(p_body->>'newPassword', '');
      v_full_name text := trim(COALESCE(p_body->>'fullName', ''));
      v_ver text;
      v_salt text; v_hash text;
    BEGIN
      FOR i IN 0..GREATEST(-1, jsonb_array_length(v_users) - 1) LOOP
        IF ((v_users->i->>'id')::bigint) = v_uid
           OR (v_uname_match <> '' AND lower(trim(COALESCE(v_users->i->>'username', ''))) = v_uname_match) THEN
          v_target := v_users->i;
          v_uidx := i;
          EXIT;
        END IF;
      END LOOP;
      IF v_target IS NULL THEN RAISE EXCEPTION 'الحساب غير موجود.'; END IF;
      IF length(v_new_pw) > 0 THEN
        v_ver := public._pwa_verify_password(v_cur_pw, v_target->>'passwordHash', v_target->>'passwordSalt');
        IF v_ver = 'legacy_scrypt' THEN
          RAISE EXCEPTION 'كلمة مرور هذا الحساب بصيغة قديمة؛ يرجى إعادة تعيينها من حاسبة المدير ثم المزامنة.';
        ELSIF v_ver <> 'ok' THEN
          RAISE EXCEPTION 'كلمة المرور الحالية غير صحيحة.';
        END IF;
        IF length(v_new_pw) < 4 THEN
          RAISE EXCEPTION 'كلمة المرور الجديدة يجب أن تكون 4 أحرف على الأقل.';
        END IF;
        v_salt := encode(gen_random_bytes(16), 'hex');
        v_hash := public._pwa_sha256_salted(v_new_pw, v_salt);
        v_target := v_target || jsonb_build_object(
          'passwordHash', v_hash,
          'passwordSalt', v_salt,
          'updatedAt', v_now_iso,
          'permissionsUpdatedAt', v_now_iso
        );
      END IF;
      IF length(v_full_name) > 0 THEN
        v_target := v_target || jsonb_build_object(
          'fullName', v_full_name,
          'updatedAt', v_now_iso,
          'permissionsUpdatedAt', v_now_iso
        );
      END IF;
      -- Never allow changing username (login ID) via self-service
      v_users := jsonb_set(v_users, ARRAY[v_uidx::text], v_target);
      v_payload := jsonb_set(v_payload, '{users}', v_users);
      PERFORM public._pwa_save_payload(v_payload);
      RETURN jsonb_build_object('user', public._pwa_to_public_user(v_target));
    END;

  ELSIF p_action = 'usersGet' THEN
    IF NOT public._pwa_has_perm(v_user, 'users_admin') THEN RAISE EXCEPTION 'ليس لديك صلاحية إدارة الحسابات.'; END IF;
    SELECT COALESCE(jsonb_agg(public._pwa_to_public_user(u)), '[]'::jsonb) INTO v_arr FROM jsonb_array_elements(v_users) u;
    RETURN jsonb_build_object('maxUsersLimit', GREATEST(0, COALESCE((v_settings->>'maxUsersLimit')::int, 0)), 'users', v_arr);

  ELSIF p_action = 'usersSetLimit' THEN
    IF NOT public._pwa_has_perm(v_user, 'users_admin') THEN RAISE EXCEPTION 'ليس لديك صلاحية إدارة الحسابات.'; END IF;
    DECLARE v_lim int := GREATEST(0, COALESCE((p_body->>'maxUsersLimit')::int, 0));
    BEGIN
      v_settings := jsonb_set(v_settings, '{maxUsersLimit}', to_jsonb(v_lim));
      v_payload := jsonb_set(v_payload, '{settings}', v_settings);
      PERFORM public._pwa_save_payload(v_payload);
      RETURN jsonb_build_object('maxUsersLimit', v_lim);
    END;

  ELSIF p_action = 'usersCreate' THEN
    IF NOT public._pwa_has_perm(v_user, 'users_admin') THEN RAISE EXCEPTION 'ليس لديك صلاحية إدارة الحسابات.'; END IF;
    DECLARE
      v_lim int := GREATEST(0, COALESCE((v_settings->>'maxUsersLimit')::int, 0));
      v_un text := trim(COALESCE(p_body->>'username', ''));
      v_pw text := COALESCE(p_body->>'password', '');
      v_fn text := COALESCE(NULLIF(trim(COALESCE(p_body->>'fullName', '')), ''), v_un);
      v_rl text := CASE WHEN (p_body->>'role') = 'admin' THEN 'admin' ELSE 'custom' END;
      v_mu int := GREATEST(0, COALESCE((p_body->>'maxUsage')::int, 0));
      v_act boolean := COALESCE((p_body->>'isActive')::boolean, true);
      v_salt text; v_hash text; v_next_id bigint; v_created jsonb;
    BEGIN
      IF v_lim > 0 AND jsonb_array_length(v_users) >= v_lim THEN
        RAISE EXCEPTION 'تم بلوغ الحد الأقصى لعدد الحسابات المسموح به (%).', v_lim;
      END IF;
      IF length(v_un) < 2 OR length(v_pw) < 4 THEN
        RAISE EXCEPTION 'اسم المستخدم (حرفان على الأقل) وكلمة المرور (4 أحرف على الأقل) مطلوبان.';
      END IF;
      IF EXISTS (SELECT 1 FROM jsonb_array_elements(v_users) u WHERE lower(trim(u->>'username')) = lower(v_un)) THEN
        RAISE EXCEPTION 'اسم المستخدم موجود مسبقاً.';
      END IF;
      SELECT COALESCE(MAX((u->>'id')::bigint), 0) + 1 INTO v_next_id FROM jsonb_array_elements(v_users) u;
      v_salt := encode(gen_random_bytes(16), 'hex');
      v_hash := public._pwa_sha256_salted(v_pw, v_salt);
      v_created := jsonb_build_object(
        'id', v_next_id, 'username', v_un, 'fullName', v_fn, 'role', v_rl,
        'permissions', public._pwa_sanitize_permissions(v_rl, p_body->'permissions'),
        'maxUsage', v_mu, 'usageCount', 0, 'isActive', v_act,
        'lastLogin', '', 'createdAt', v_now_str, 'updatedAt', v_now_iso,
        'permissionsUpdatedAt', v_now_iso,
        'passwordHash', v_hash, 'passwordSalt', v_salt
      );
      v_tombs := v_tombs #- ARRAY['users', lower(v_un)];
      v_users := v_users || jsonb_build_array(v_created);
      v_payload := jsonb_set(jsonb_set(v_payload, '{users}', v_users), '{tombstones}', v_tombs);
      PERFORM public._pwa_save_payload(v_payload);
      RETURN jsonb_build_object('user', public._pwa_to_public_user(v_created));
    END;

  ELSIF p_action = 'usersUpdate' THEN
    IF NOT public._pwa_has_perm(v_user, 'users_admin') THEN RAISE EXCEPTION 'ليس لديك صلاحية إدارة الحسابات.'; END IF;
    DECLARE
      v_uid bigint := (p_body->>'id')::bigint;
      v_uidx int := -1; v_target jsonb := NULL;
      v_rl text := CASE WHEN (p_body->>'role') = 'admin' THEN 'admin' ELSE 'custom' END;
      v_act boolean := COALESCE((p_body->>'isActive')::boolean, true);
      v_next_un text; v_pw text := COALESCE(p_body->>'password', '');
      v_salt text; v_hash text;
    BEGIN
      FOR i IN 0..GREATEST(-1, jsonb_array_length(v_users) - 1) LOOP
        IF ((v_users->i->>'id')::bigint) = v_uid THEN v_target := v_users->i; v_uidx := i; EXIT; END IF;
      END LOOP;
      IF v_target IS NULL THEN RAISE EXCEPTION 'الحساب غير موجود.'; END IF;
      IF ((v_user->>'id')::bigint) = v_uid AND (NOT v_act OR v_rl <> 'admin') THEN
        RAISE EXCEPTION 'لا يمكنك تعطيل أو خفض صلاحية حسابك الحالي.';
      END IF;
      v_next_un := COALESCE(NULLIF(trim(COALESCE(p_body->>'username', v_target->>'username')), ''), v_target->>'username');
      IF length(v_next_un) < 2 THEN RAISE EXCEPTION 'اسم المستخدم يجب أن يكون حرفين على الأقل.'; END IF;
      IF EXISTS (SELECT 1 FROM jsonb_array_elements(v_users) u WHERE ((u->>'id')::bigint) <> v_uid AND lower(trim(u->>'username')) = lower(v_next_un)) THEN
        RAISE EXCEPTION 'اسم المستخدم مستخدم من قِبل حساب آخر.';
      END IF;
      IF lower(v_next_un) <> lower(trim(v_target->>'username')) THEN
        v_tombs := jsonb_set(v_tombs, ARRAY['users', lower(trim(v_target->>'username'))], to_jsonb(v_now_iso), true);
        v_tombs := v_tombs #- ARRAY['users', lower(v_next_un)];
      END IF;
      v_target := v_target || jsonb_build_object(
        'username', v_next_un,
        'fullName', COALESCE(NULLIF(trim(COALESCE(p_body->>'fullName', v_target->>'fullName')), ''), v_next_un),
        'role', v_rl,
        'permissions', public._pwa_sanitize_permissions(v_rl, p_body->'permissions'),
        'maxUsage', CASE WHEN p_body ? 'maxUsage' THEN GREATEST(0, (p_body->>'maxUsage')::int) ELSE COALESCE((v_target->>'maxUsage')::int, 0) END,
        'isActive', v_act,
        'updatedAt', v_now_iso,
        'permissionsUpdatedAt', v_now_iso
      );
      IF length(v_pw) > 0 THEN
        IF length(v_pw) < 4 THEN RAISE EXCEPTION 'كلمة المرور الجديدة يجب أن تكون 4 أحرف على الأقل.'; END IF;
        v_salt := encode(gen_random_bytes(16), 'hex');
        v_hash := public._pwa_sha256_salted(v_pw, v_salt);
        v_target := v_target || jsonb_build_object('passwordHash', v_hash, 'passwordSalt', v_salt);
      END IF;
      v_users := jsonb_set(v_users, ARRAY[v_uidx::text], v_target);
      v_payload := jsonb_set(jsonb_set(v_payload, '{users}', v_users), '{tombstones}', v_tombs);
      PERFORM public._pwa_save_payload(v_payload);
      RETURN jsonb_build_object('user', public._pwa_to_public_user(v_target));
    END;

  ELSIF p_action = 'usersResetUsage' THEN
    IF NOT public._pwa_has_perm(v_user, 'users_admin') THEN RAISE EXCEPTION 'ليس لديك صلاحية إدارة الحسابات.'; END IF;
    DECLARE
      v_uid bigint := (p_body->>'id')::bigint;
      v_uidx int := -1; v_target jsonb := NULL;
    BEGIN
      FOR i IN 0..GREATEST(-1, jsonb_array_length(v_users) - 1) LOOP
        IF ((v_users->i->>'id')::bigint) = v_uid THEN v_target := v_users->i; v_uidx := i; EXIT; END IF;
      END LOOP;
      IF v_target IS NULL THEN RAISE EXCEPTION 'الحساب غير موجود.'; END IF;
      v_target := v_target || jsonb_build_object('usageCount', 0, 'updatedAt', v_now_iso, 'permissionsUpdatedAt', v_now_iso);
      v_users := jsonb_set(v_users, ARRAY[v_uidx::text], v_target);
      v_payload := jsonb_set(v_payload, '{users}', v_users);
      PERFORM public._pwa_save_payload(v_payload);
      RETURN jsonb_build_object('user', public._pwa_to_public_user(v_target));
    END;

  ELSIF p_action = 'usersDelete' THEN
    IF NOT public._pwa_has_perm(v_user, 'users_admin') THEN RAISE EXCEPTION 'ليس لديك صلاحية إدارة الحسابات.'; END IF;
    DECLARE
      v_uid bigint := (p_body->>'id')::bigint;
      v_uidx int := -1; v_target jsonb := NULL; v_admin_cnt int := 0;
    BEGIN
      IF ((v_user->>'id')::bigint) = v_uid THEN RAISE EXCEPTION 'لا يمكنك حذف حسابك الحالي.'; END IF;
      FOR i IN 0..GREATEST(-1, jsonb_array_length(v_users) - 1) LOOP
        IF ((v_users->i->>'id')::bigint) = v_uid THEN v_target := v_users->i; v_uidx := i; END IF;
        IF (v_users->i->>'role') = 'admin' AND COALESCE((v_users->i->>'isActive')::boolean, true) THEN
          v_admin_cnt := v_admin_cnt + 1;
        END IF;
      END LOOP;
      IF v_target IS NULL THEN RAISE EXCEPTION 'الحساب غير موجود.'; END IF;
      IF (v_target->>'role') = 'admin' AND COALESCE((v_target->>'isActive')::boolean, true) AND v_admin_cnt <= 1 THEN
        RAISE EXCEPTION 'لا يمكن حذف آخر حساب مدير فعال.';
      END IF;
      v_tombs := jsonb_set(v_tombs, ARRAY['users', lower(trim(v_target->>'username'))], to_jsonb(v_now_iso), true);
      v_users := v_users - v_uidx;
      v_payload := jsonb_set(jsonb_set(v_payload, '{users}', v_users), '{tombstones}', v_tombs);
      PERFORM public._pwa_save_payload(v_payload);
      RETURN jsonb_build_object('ok', true);
    END;

  ELSE
    RAISE EXCEPTION 'إجراء غير معروف: %', p_action;
  END IF;
END;
$$;

-- Grant execution ONLY on public PWA RPC functions to anon & authenticated
GRANT EXECUTE ON FUNCTION public.pwa_status() TO anon, authenticated;
GRANT EXECUTE ON FUNCTION public.pwa_bootstrap_admin(text, text, text) TO anon, authenticated;
GRANT EXECUTE ON FUNCTION public.pwa_login(text, text) TO anon, authenticated;
GRANT EXECUTE ON FUNCTION public.pwa_logout(text) TO anon, authenticated;
GRANT EXECUTE ON FUNCTION public.pwa_me(text) TO anon, authenticated;
GRANT EXECUTE ON FUNCTION public.pwa_bootstrap(text) TO anon, authenticated;
GRANT EXECUTE ON FUNCTION public.pwa_bootstrap_delta(text, text, jsonb) TO anon, authenticated;
GRANT EXECUTE ON FUNCTION public.pwa_mutate(text, text, jsonb) TO anon, authenticated;
