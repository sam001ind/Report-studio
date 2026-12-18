/**
 * One-time local CLI uploader to seed Supabase `user_details` table (or `configs` fallback)
 * from the CollegeUser Excel workbook without shipping PII inside frontend source files.
 *
 * Usage:
 *   cd frontend
 *   SUPABASE_EMAIL="admin@reportstudio.com" SUPABASE_PASSWORD="your-password" \
 *     node scripts/seed_user_details.mjs /path/to/CollegeUser_Report.xlsx
 */

import fs from 'node:fs';
import XLSX from 'xlsx';
import { createClient } from '@supabase/supabase-js';
import { parseUserDetailsFromAoA, syncUserDetailsToSupabase } from '../src/data/userDetailsData.js';

const SUPABASE_URL = process.env.SUPABASE_URL || 'https://dxnvsmlmocxuwclibphk.supabase.co';
const SUPABASE_KEY = process.env.SUPABASE_SERVICE_ROLE_KEY || process.env.SUPABASE_ANON_KEY || 'sb_publishable_qM48-2xT9rogd8JxaR8HLg_Hps-knW_';

const filePath = process.argv[2];
if (!filePath || !fs.existsSync(filePath)) {
  console.error('Provide a valid Excel path: node scripts/seed_user_details.mjs <excel-file>');
  process.exit(1);
}

const workbook = XLSX.readFile(filePath);
const rows = [];
for (const name of workbook.SheetNames) {
  const aoa = XLSX.utils.sheet_to_json(workbook.Sheets[name], { header: 1, defval: '' });
  rows.push(...parseUserDetailsFromAoA(aoa));
}

if (rows.length === 0) {
  console.error('No valid User Details rows detected.');
  process.exit(1);
}

const supabase = createClient(SUPABASE_URL, SUPABASE_KEY);

let userId = null;
if (!process.env.SUPABASE_SERVICE_ROLE_KEY) {
  const email = process.env.SUPABASE_EMAIL;
  const password = process.env.SUPABASE_PASSWORD;
  if (!email || !password) {
    console.error('Set SUPABASE_EMAIL and SUPABASE_PASSWORD (or SUPABASE_SERVICE_ROLE_KEY) in environment.');
    process.exit(1);
  }
  const { data, error } = await supabase.auth.signInWithPassword({ email, password });
  if (error || !data?.user) {
    console.error('Supabase login failed:', error?.message);
    process.exit(1);
  }
  userId = data.user.id;
}

const res = await syncUserDetailsToSupabase(supabase, rows, userId);
if (!res.ok) {
  console.error('Sync failed:', res.error);
  process.exit(1);
}

console.log(`Synced ${res.count} User Details records to Supabase (${res.source}).`);
