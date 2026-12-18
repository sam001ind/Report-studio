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

const keepSet = new Set(KEEP_USERS.map((u) => u.email.toLowerCase()));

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
for (const spec of KEEP_USERS) {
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
    is_admin: spec.isAdmin
  });

  await adminClient.from('user_permissions').upsert({
    user_id: userId,
    can_access_studio: true,
    can_access_scheduler: true
  });

  console.log(`${spec.email}  ->  ${password}`);
}
console.log('============================================================\n');
