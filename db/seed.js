import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import { getSql, ensureTablesAndDefaultUsers } from './client.js';

const __dirname = path.dirname(fileURLToPath(import.meta.url));

async function runSeed() {
  const sql = getSql();
  if (!sql) {
    console.error('Missing DATABASE_URL environment variable. Copy .env.example to .env and set your Neon connection string.');
    process.exit(1);
  }

  console.log('1) Creating Neon tables & default accounts (admin / edita)...');
  await ensureTablesAndDefaultUsers(sql);

  const jsonPath = path.resolve(__dirname, '../data/edita-data.json');
  console.log('2) Reading dataset from', jsonPath);
  const raw = fs.readFileSync(jsonPath, 'utf8');
  const parsed = JSON.parse(raw);
  const totalRows = (parsed.chain?.length || 0) + (parsed.msl?.length || 0) + (parsed.goldenDoor?.length || 0);

  console.log(`3) Uploading Edita 2026 dataset (${totalRows} rows) into Neon dataset_snapshots...`);
  await sql`
    INSERT INTO dataset_snapshots (dataset_key, payload, row_count, updated_at)
    VALUES ('edita_mt_2026', ${raw}::jsonb, ${totalRows}, NOW())
    ON CONFLICT (dataset_key)
    DO UPDATE SET payload = EXCLUDED.payload, row_count = EXCLUDED.row_count, updated_at = NOW()
  `;

  console.log('Seed complete! Neon database is ready for Vercel.');
}

runSeed().catch((err) => {
  console.error('Seed failed:', err);
  process.exit(1);
});
