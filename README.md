# Metro HR Onboarding

Onboarding tracker for new recruits, built on the earlier prototype and the recruitment tracker spreadsheet.

## Try it now (no installation)
Open `Open-Tracker.html` in Chrome or Edge, go to **Import / Export**, and choose the tracker spreadsheet.
Records are saved in that browser on that computer only. They are not shared, password protected or backed up,
so use a company computer and export a CSV regularly.

## What it does
- Dashboard: tracked, pending, completed, joining soon, pending by step, longest outstanding
- Employee tracker: search, filter by year, company, status and pending step, update the 10 steps
- Master list check: new joiners missing from the tracker, differing details, people not on the list
- Sort by any column and filter by department in the employee list
- Add or edit an employee, including company, SBU and department; the master list can fill them in later
- Excel import (all visible recruitment sheets) and CSV export
- Resigned: upload a resign list; those people are hidden and left out of counts, and can be restored
- Customise: theme colour, menu style, table spacing and columns, dashboard sections, title, days limit (saved per browser)

Status follows the spreadsheet: only unfinished steps count, N/A is ignored.

## Shared use by the HR team (Supabase)
Get IT/security approval before putting real employee data online.
1. Create a new Supabase project.
2. In the SQL editor run `supabase/001_schema.sql`, then `supabase/002_onboarding_records.sql` and `supabase/003_resigned.sql`.
3. Authentication settings: turn **off** public sign-ups. Create each HR user by hand.
4. Give each user a role (SQL at the end of file 002): `hr_admin`, `hr_officer` or `management` (view only).
5. Copy `.env.example` to `.env.local` and fill in the project URL and anon key. Never use the service-role key.
6. `npm install`, then `npm run dev` to try it, or `npm run build` and host the `dist` folder over HTTPS.
7. Sign in as each role and check what it can do, then import the tracker.

## Privacy
The master list is read in the browser and not stored. NIC, birth date, address, phone and religion are never
read into the app. Never commit spreadsheets or `.env.local` to GitHub.

## Developing
`npm test` runs the logic tests. `npm run build:standalone` rebuilds the single-file version
(copy `dist-standalone/index.html` to `Open-Tracker.html`).

## Not included yet
Department-coordinator access, document uploads, email reminders, and a screen for managing users.
