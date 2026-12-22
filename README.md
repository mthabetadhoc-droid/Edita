# Edita Modern Trade Availability Console (Vercel + Neon)

Executive Modern Trade Availability Dashboard for **Edita Food Industries** powered by **Vercel Serverless Functions** and **Neon PostgreSQL**.

## Folder Structure
```text
├── api/
│   ├── auth.js          # POST /api/auth (Neon Postgres login + login audit logs)
│   ├── data.js          # GET  /api/data (Serves Edita 2026 dataset from Neon / JSON)
│   └── health.js        # GET  /api/health (Database connection health check)
├── data/
│   └── edita-data.json  # Complete 23,113-row Edita_MT_2026 dataset
├── db/
│   ├── client.js        # Neon serverless SQL client + auto-bootstrap
│   ├── schema.sql       # PostgreSQL schema (users, login_logs, dataset_snapshots)
│   └── seed.js          # CLI script to seed Neon DB (`npm run db:seed`)
├── public/
│   ├── index.html       # Executive 4-Tab Dashboard + 3D English Login Gate
│   ├── styles.css
│   ├── app.js
│   ├── data.js
│   ├── xlsx-exporter.js
│   └── assets/brands/   # Official Edita logo + all 17 brand PNG packshots
├── .env.example
├── .gitignore
├── package.json
└── vercel.json
```

## Default Accounts (Auto-seeded into Neon `users` table)
| Role | Username | Password |
| :--- | :--- | :--- |
| **Admin** | `admin` | `adhoc27` |
| **Client** | `edita` | `1234` |

## Deploy on Vercel + Neon (3 Minutes)
1. Push this folder to a **GitHub** repository.
2. Import the repository in **Vercel** (`https://vercel.com/new`).
3. Add your **Neon Postgres** database:
   - Either click **Storage → Create → Neon Postgres** inside Vercel, OR copy your `DATABASE_URL` from Neon Console into **Vercel → Project Settings → Environment Variables**.
   - Optionally add `AUTH_SECRET` (any random string).
4. Click **Deploy** — on the first request, the API automatically creates the Neon tables (`users`, `login_logs`, `dataset_snapshots`) and seeds both `admin` and `edita` accounts!
5. *(Optional)* Run `npm install && npm run db:seed` locally (with `.env` configured) or run `db/schema.sql` directly in the **Neon SQL Editor**.
