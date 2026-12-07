# Student Progress Tracker

A complete learning-management and fees system for a training institute:
admin, manager, front desk, billing counter, trainers, online tutors, students and parents.

* **docs/** — the web app (hosted free on GitHub Pages; installable on phones)
* **supabase/** — the server: database setup (`schema.sql`), nightly job (`nightly-job.sql`) and the server function (`functions/app/index.ts`)
* **.github/workflows/** — deploys the server function to Supabase automatically
* **google-apps-script/** — the same app for Google Sheets (older, simpler setup)

**Setup:** follow the step-by-step guide that came with this project.
Change only `docs/config.js` (two lines) — nothing else needs editing.
