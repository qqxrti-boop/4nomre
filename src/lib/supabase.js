import { createClient } from '@supabase/supabase-js';

let client = null;

function getClient() {
  if (!client) {
    const url = process.env.NEXT_PUBLIC_SUPABASE_URL;
    const key = process.env.NEXT_PUBLIC_SUPABASE_ANON_KEY;
    const validUrl = url && url.startsWith('http') ? url : 'https://placeholder.supabase.co';
    const validKey = key || 'placeholder-anon-key';
    client = createClient(validUrl, validKey);
  }
  return client;
}

export const supabase = new Proxy({}, {
  get(_, prop) {
    return getClient()[prop];
  }
});

export function calculateGrade(score) {
  if (score === '' || score === null || score === undefined || isNaN(score)) return null;
  const n = Number(score);
  if (n < 0 || n > 100) return null;
  if (n <= 30) return 2;
  if (n <= 60) return 3;
  if (n <= 80) return 4;
  return 5;
}

export function formatDuration(ms) {
  if (ms <= 0) return '00:00:00';
  const totalSec = Math.floor(ms / 1000);
  const h = String(Math.floor(totalSec / 3600)).padStart(2, '0');
  const m = String(Math.floor((totalSec % 3600) / 60)).padStart(2, '0');
  const s = String(totalSec % 60).padStart(2, '0');
  return `${h}:${m}:${s}`;
}
