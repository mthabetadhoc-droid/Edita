import fs from 'node:fs';
import path from 'node:path';
import { getSql, ensureTablesAndDefaultUsers } from '../db/client.js';

let cachedJson = null;

function readBundledJson() {
  if (!cachedJson) {
    const filePath = path.join(process.cwd(), 'data', 'edita-data.json');
    cachedJson = JSON.parse(fs.readFileSync(filePath, 'utf8'));
  }
  return cachedJson;
}

export default async function handler(req, res) {
  if (req.method !== 'GET') {
    return res.status(405).json({ error: 'Method not allowed' });
  }

  try {
    const sql = getSql();
    if (sql) {
      await ensureTablesAndDefaultUsers(sql);
      const rows = await sql`
        SELECT payload FROM dataset_snapshots WHERE dataset_key = 'edita_mt_2026' LIMIT 1
      `;
      if (rows.length && rows[0].payload) {
        return res.status(200).json(rows[0].payload);
      }

      // Auto-seed Neon on first visit from bundled JSON
      const bundled = readBundledJson();
      const totalRows = (bundled.chain?.length || 0) + (bundled.msl?.length || 0) + (bundled.goldenDoor?.length || 0);
      await sql`
        INSERT INTO dataset_snapshots (dataset_key, payload, row_count, updated_at)
        VALUES ('edita_mt_2026', ${JSON.stringify(bundled)}::jsonb, ${totalRows}, NOW())
        ON CONFLICT (dataset_key) DO NOTHING
      `;
      return res.status(200).json(bundled);
    }

    return res.status(200).json(readBundledJson());
  } catch (err) {
    console.error('Data API error, falling back to bundled JSON:', err);
    return res.status(200).json(readBundledJson());
  }
}
