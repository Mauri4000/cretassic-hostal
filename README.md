# Cretassic Hostal — Management System

Web application used in production to run **Cretassic Hostal** (Sucre, Bolivia): a public website with rooms and booking, plus an internal admin panel for reservations, cash, reports and daily operations.

**Stack:** React · TypeScript · Vite · Tailwind CSS · Supabase (PostgreSQL, Auth, Row Level Security) · Vercel

> The end-to-end test suite (Playwright + Cucumber.js + GitHub Actions) lives in its own repository: [playwright-cretassic-hostal](https://github.com/Mauri4000/playwright-cretassic-hostal).

## Features

**Public site**
- Rooms, gallery and availability search
- Booking form, rooftop and conference pages
- Multi-language (Spanish, English, French)

**Admin panel**
- **Calendar:** room occupancy by day, reservations, check-in / check-out, room changes, payments and guest data
- **Income & expenses:** several cash boxes, running balance and balance snapshots
- **Daily reports:** guest registry export for the authorities (PDF / Excel)
- **Operations:** cleaning log, shift handover, banknote log, minibar/stock (vitrina), guest database, marketing calendar
- **Activity log** of who changed what (admin only)
- **Roles:** enforced with Row Level Security policies in the database

## Architecture

```
src/
  admin/
    components/   shared UI (layout, pickers, selects)
    contexts/     AuthContext (profile and role)
    pages/        one page per module (Calendar, Transactions, Reports, ...)
  components/     public site components
  pages/          public site pages
  i18n/           translations (es / en / fr)
  lib/            Supabase client, activity logging
supabase/         SQL: schema, RLS policies, indexes, migrations
```

- Database schema, indexes and RLS policies are versioned as SQL files in `supabase/`.
- Every new table ships with its RLS policies and `GRANT` statements in the same SQL block.
- Secrets are never committed: configuration comes from environment variables.

## Getting started

Requirements: Node.js 20+ and a Supabase project.

```bash
git clone https://github.com/Mauri4000/cretassic-hostal.git
cd cretassic-hostal
npm install
npm run dev
```

Create a `.env.local` file in the project root with your Supabase project values (never commit it):

```
VITE_SUPABASE_URL=https://YOUR_PROJECT_ID.supabase.co
VITE_SUPABASE_ANON_KEY=YOUR_ANON_KEY
```

To create the database, run the SQL files in `supabase/` in the Supabase SQL Editor, then create users in Authentication and set their role in the `profiles` table.

## Scripts

| Command | What it does |
|---|---|
| `npm run dev` | Start the dev server |
| `npm run build` | Type-check and build for production |
| `npm run lint` | Run ESLint |

## Deployment

Deployed on Vercel from GitHub. Set the same variables in the Vercel project settings.

## Author

Mauricio Davalos — QA Engineer / test automation · [GitHub](https://github.com/Mauri4000) · [LinkedIn](https://linkedin.com/in/mauriciodavalos-1ba79012a)
