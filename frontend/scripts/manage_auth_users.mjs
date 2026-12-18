/**
 * Provision & clean up Supabase Auth users so ONLY the two authorized emails remain,
 * assigning freshly generated 20-character cryptographically strong passwords.
 *
 * Requires your Supabase Service Role Key (run once locally — NEVER commit keys or passwords):
 *   cd frontend
 *   SUPABASE_SERVICE_ROLE_KEY="your-service-role-key" node scripts/manage_auth_users.mjs
 */

import crypto from 'node:crypto';
import { createClient } from '@supabase/supabase-js';

const SUPABASE_URL = process.env.SUPABASE_URL || 'https://dxnvsmlmocxuwclibphk.supabase.co';
const SERVICE_ROLE_KEY = process.env.SUPABASE_SERVICE_ROLE_KEY;

if (!SERVICE_ROLE_KEY) {
  console.error('Missing SUPABASE_SERVICE_ROLE_KEY environment variable.');
  console.error('Run: SUPABASE_SERVICE_ROLE_KEY="..." node scripts/manage_auth_users.mjs');
  process.exit(1);
}

const KEEP_USERS = [
  { email: 'abhijiththirutheri@gmail.com', isAdmin: true },
  { email: 'safeedasaneer@gmail.com', isAdmin: true }
];

const generateStrongPassword = (length = 20) => {
  const upper = 'ABCDEFGHJKLMNPQRSTUVWXYZ';
  const lower = 'abcdefghijkmnopqrstuvwxyz';
  const digits = '23456789';
  const symbols = '!@#$%^&*()-_=+';
  const all = upper + lower + digits + symbols;

  const pick = (charset) => charset[crypto.randomInt(0, charset.length)];
  const chars = [pick(upper), pick(lower), pick(digits), pick(symbols)];
  while (chars.length < length) {
    chars.push(pick(all));
  }
  for (let i = chars.length - 1; i > 0; i--) {
    const j = crypto.randomInt(0, i + 1);
    [chars[i], chars[j]] = [chars[j], chars[i]];
  }
  return chars.join('');
};

const adminClient = createClient(SUPABASE_URL, SERVICE_ROLE_KEY, {
  auth: { autoRefreshToken: false, persistSession: false }
});

const { data: staffRows } = await adminClient
  .from('authorized_staff_access')
  .select('email, full_name, is_admin, is_active, can_access_studio, can_access_scheduler, allowed_tools');

const staffList = Array.isArray(staffRows) && staffRows.length > 0
  ? staffRows.map((r) => ({
      email: r.email,
      fullName: r.full_name || '',
      isAdmin: Boolean(r.is_admin),
      isActive: r.is_active !== false,
      canAccessStudio: Boolean(r.can_access_studio),
      canAccessScheduler: Boolean(r.can_access_scheduler),
      allowedTools: r.allowed_tools ?? null
    }))
  : KEEP_USERS.map((u) => ({
      ...u,
      fullName: '',
      isActive: true,
      canAccessStudio: true,
      canAccessScheduler: true,
      allowedTools: null
    }));

const keepSet = new Set(staffList.map((u) => u.email.toLowerCase()));

// 1. List all existing Auth users
const allUsers = [];
let page = 1;
while (true) {
  const { data, error } = await adminClient.auth.admin.listUsers({ page, perPage: 200 });
  if (error) {
    console.error('Failed listing auth users:', error.message);
    process.exit(1);
  }
  const batch = data?.users || [];
  allUsers.push(...batch);
  if (batch.length < 200) break;
  page++;
}

// 2. Delete every user NOT in keepSet
for (const u of allUsers) {
  const emailLower = (u.email || '').toLowerCase();
  if (!keepSet.has(emailLower)) {
    const { error } = await adminClient.auth.admin.deleteUser(u.id);
    if (error) {
      console.error(`Failed deleting ${u.email} (${u.id}):`, error.message);
      process.exit(1);
    }
    await adminClient.from('user_permissions').delete().eq('user_id', u.id);
    await adminClient.from('user_profiles').delete().eq('id', u.id);
    console.log(`Deleted removed user: ${u.email}`);
  }
}

// 3. Provision or update the two authorized users with fresh strong random passwords
const existingByEmail = new Map(allUsers.map((u) => [(u.email || '').toLowerCase(), u]));

console.log('\n=== Provisioned Credentials (save securely, printed once) ===');
for (const spec of staffList) {
  const password = generateStrongPassword(20);
  const existing = existingByEmail.get(spec.email.toLowerCase());
  let userId;

  if (existing) {
    const { data, error } = await adminClient.auth.admin.updateUserById(existing.id, {
      password,
      email_confirm: true
    });
    if (error) {
      console.error(`Failed updating ${spec.email}:`, error.message);
      process.exit(1);
    }
    userId = data.user.id;
  } else {
    const { data, error } = await adminClient.auth.admin.createUser({
      email: spec.email,
      password,
      email_confirm: true
    });
    if (error) {
      console.error(`Failed creating ${spec.email}:`, error.message);
      process.exit(1);
    }
    userId = data.user.id;
  }

  await adminClient.from('user_profiles').upsert({
    id: userId,
    email: spec.email,
    full_name: spec.fullName,
    is_admin: spec.isAdmin,
    is_active: spec.isActive
  });

  await adminClient.from('user_permissions').upsert({
    user_id: userId,
    can_access_studio: spec.canAccessStudio,
    can_access_scheduler: spec.canAccessScheduler,
    allowed_tools: spec.allowedTools
  });

  await adminClient
    .from('authorized_staff_access')
    .update({ user_id: userId })
    .eq('email', spec.email.toLowerCase());

  console.log(`${spec.email}  ->  ${password}`);
}
console.log('============================================================\n');
