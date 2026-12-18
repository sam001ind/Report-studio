/**
 * One-time local CLI uploader to seed Supabase `master_college_emails` (or `configs` fallback)
 * from a JSON backup (e.g. master_directories_seed.json) without bundling emails in public JS.
 *
 * Usage:
 *   cd frontend
 *   SUPABASE_SERVICE_ROLE_KEY="sb_secret_..." node scripts/seed_master_directories.mjs /path/to/master_directories_seed.json
 */

import fs from 'node:fs';
import { createClient } from '@supabase/supabase-js';
import { syncCollegeEmailsToSupabase } from '../src/utils/venueEmailHelpers.js';

const SUPABASE_URL = process.env.SUPABASE_URL || 'https://dxnvsmlmocxuwclibphk.supabase.co';
const SUPABASE_KEY = process.env.SUPABASE_SERVICE_ROLE_KEY || process.env.SUPABASE_ANON_KEY || 'sb_publishable_qM48-2xT9rogd8JxaR8HLg_Hps-knW_';

const filePath = process.argv[2];
if (!filePath || !fs.existsSync(filePath)) {
  console.error('Provide valid JSON path: node scripts/seed_master_directories.mjs <master_directories_seed.json>');
  process.exit(1);
}

const raw = JSON.parse(fs.readFileSync(filePath, 'utf8'));
const collegeEmails = Array.isArray(raw.collegeEmails) ? raw.collegeEmails : [];

if (collegeEmails.length === 0) {
  console.error('No collegeEmails found in backup JSON.');
  process.exit(1);
}

const supabase = createClient(SUPABASE_URL, SUPABASE_KEY);

let userId = null;
if (!process.env.SUPABASE_SERVICE_ROLE_KEY) {
  const email = process.env.SUPABASE_EMAIL;
  const password = process.env.SUPABASE_PASSWORD;
  if (!email || !password) {
    console.error('Set SUPABASE_SERVICE_ROLE_KEY (or SUPABASE_EMAIL + SUPABASE_PASSWORD).');
    process.exit(1);
  }
  const { data, error } = await supabase.auth.signInWithPassword({ email, password });
  if (error || !data?.user) {
    console.error('Supabase login failed:', error?.message);
    process.exit(1);
  }
  userId = data.user.id;
}

const res = await syncCollegeEmailsToSupabase(supabase, collegeEmails, userId);
if (!res.ok) {
  console.error('Seed failed:', res.error);
  process.exit(1);
}

console.log(`Synced ${res.count} College Email Directory records to Supabase (${res.source}).`);
