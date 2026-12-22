import { getSql, ensureTablesAndDefaultUsers } from '../db/client.js';

export default async function handler(req, res) {
  const sql = getSql();
  if (!sql) {
    return res.status(200).json({ status: 'ok', database: 'not_configured (using bundled data)' });
  }
  try {
    await ensureTablesAndDefaultUsers(sql);
    const [{ now }] = await sql`SELECT NOW() AS now`;
    const [{ count }] = await sql`SELECT COUNT(*)::int AS count FROM users`;
    return res.status(200).json({ status: 'ok', database: 'neon_connected', usersCount: count, serverTime: now });
  } catch (err) {
    return res.status(500).json({ status: 'error', message: err.message });
  }
}
