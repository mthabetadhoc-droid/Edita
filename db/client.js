import { neon } from '@neondatabase/serverless';
import crypto from 'node:crypto';

let _sql = null;
let _bootstrapped = false;

export function getSql() {
  const url = process.env.DATABASE_URL || process.env.POSTGRES_URL;
  if (!url) return null;
  if (!_sql) _sql = neon(url);
  return _sql;
}

export function hashPassword(plain) {
  return crypto.createHash('sha256').update(`edita2026::${plain}`).digest('hex');
}

export function signToken(payload) {
  const secret = process.env.AUTH_SECRET || 'edita-adhoc-2026-default-secret';
  const body = Buffer.from(JSON.stringify(payload)).toString('base64url');
  const sig = crypto.createHmac('sha256', secret).update(body).digest('base64url');
  return `${body}.${sig}`;
}

export function verifyToken(token) {
  if (!token || !token.includes('.')) return null;
  const secret = process.env.AUTH_SECRET || 'edita-adhoc-2026-default-secret';
  const [body, sig] = token.split('.');
  const expected = crypto.createHmac('sha256', secret).update(body).digest('base64url');
  if (sig !== expected) return null;
  try {
    const parsed = JSON.parse(Buffer.from(body, 'base64url').toString('utf8'));
    if (parsed.exp && Date.now() > parsed.exp) return null;
    return parsed;
  } catch {
    return null;
  }
}

export async function ensureTablesAndDefaultUsers(sql) {
  if (!sql || _bootstrapped) return;
  await sql`
    CREATE TABLE IF NOT EXISTS users (
      id SERIAL PRIMARY KEY,
      username TEXT UNIQUE NOT NULL,
      password_hash TEXT NOT NULL,
      display_name TEXT NOT NULL,
      role TEXT NOT NULL DEFAULT 'client',
      created_at TIMESTAMPTZ NOT NULL DEFAULT NOW()
    )
  `;
  await sql`
    CREATE TABLE IF NOT EXISTS login_logs (
      id SERIAL PRIMARY KEY,
      username TEXT NOT NULL,
      role TEXT NOT NULL,
      user_agent TEXT,
      logged_in_at TIMESTAMPTZ NOT NULL DEFAULT NOW()
    )
  `;
  await sql`
    CREATE TABLE IF NOT EXISTS dataset_snapshots (
      dataset_key TEXT PRIMARY KEY,
      payload JSONB NOT NULL,
      row_count INTEGER NOT NULL DEFAULT 0,
      updated_at TIMESTAMPTZ NOT NULL DEFAULT NOW()
    )
  `;

  const adminHash = hashPassword('adhoc27');
  const clientHash = hashPassword('1234');

  await sql`
    INSERT INTO users (username, password_hash, display_name, role)
    VALUES
      ('admin', ${adminHash}, 'Admin', 'admin'),
      ('edita', ${clientHash}, 'Edita', 'client')
    ON CONFLICT (username) DO NOTHING
  `;

  _bootstrapped = true;
}
