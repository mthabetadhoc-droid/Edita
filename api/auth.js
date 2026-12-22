import { getSql, hashPassword, signToken, verifyToken, ensureTablesAndDefaultUsers } from '../db/client.js';

const FALLBACK_USERS = [
  { username: 'admin', password_hash: hashPassword('adhoc27'), display_name: 'Admin', role: 'admin' },
  { username: 'edita', password_hash: hashPassword('1234'), display_name: 'Edita', role: 'client' }
];

export default async function handler(req, res) {
  if (req.method === 'GET') {
    const authHeader = req.headers.authorization || '';
    const token = authHeader.replace(/^Bearer\s+/i, '');
    const session = verifyToken(token);
    if (!session) return res.status(401).json({ authenticated: false });
    return res.status(200).json({ authenticated: true, user: session });
  }

  if (req.method !== 'POST') {
    return res.status(405).json({ error: 'Method not allowed' });
  }

  try {
    const body = typeof req.body === 'string' ? JSON.parse(req.body) : (req.body || {});
    const username = String(body.username || '').trim().toLowerCase().replace(/\s+/g, ' ');
    const password = String(body.password || '').trim();

    if (!username || !password) {
      return res.status(400).json({ error: 'Username and password are required.' });
    }

    const passHash = hashPassword(password);
    const sql = getSql();
    let user = null;

    if (sql) {
      await ensureTablesAndDefaultUsers(sql);
      const rows = await sql`
        SELECT username, display_name, role
        FROM users
        WHERE LOWER(username) = ${username} AND password_hash = ${passHash}
        LIMIT 1
      `;
      if (rows.length) {
        user = rows[0];
        const ua = String(req.headers['user-agent'] || '').slice(0, 220);
        await sql`INSERT INTO login_logs (username, role, user_agent) VALUES (${user.username}, ${user.role}, ${ua})`;
      }
    } else {
      const match = FALLBACK_USERS.find(u => u.username === username && u.password_hash === passHash);
      if (match) user = { username: match.username, display_name: match.display_name, role: match.role };
    }

    if (!user) {
      return res.status(401).json({ error: 'Invalid username or password. Please try again.' });
    }

    const sessionPayload = {
      user: user.username,
      displayName: user.display_name,
      role: user.role,
      exp: Date.now() + 1000 * 60 * 60 * 12 // 12 hours
    };
    const token = signToken(sessionPayload);

    return res.status(200).json({
      ok: true,
      token,
      account: sessionPayload,
      source: sql ? 'neon' : 'local-fallback'
    });
  } catch (err) {
    console.error('Auth error:', err);
    return res.status(500).json({ error: 'Authentication service error.' });
  }
}
