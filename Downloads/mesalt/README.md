# MESA LogiTech — shared edition

This converts the original Claude Artifact into a normal web application. A project lives at a unique URL such as `https://your-site.com/?project=<uuid>`. Anyone with that URL can import data, add events, edit, delete, and see changes saved immediately.

## Run locally

1. Install Node.js 20+.
2. Copy `.env.example` to `.env` and add your Supabase project URL and **anon** key.
3. In Supabase, open **SQL Editor** and run `supabase/schema.sql`.
4. Run `npm.cmd install`, then `npm.cmd run dev`.

## Deploy

Push this folder to GitHub and import it into Vercel or Netlify. Add the two `VITE_SUPABASE_*` environment variables in the host's project settings, then deploy. The deployed address is shareable; use **Copy project link** in the app to share a particular project.

## Important privacy note

The included database policy deliberately permits anonymous editing because the requested behaviour is “anyone with the link can edit.” This is suitable for non-sensitive event summaries. Registration sheets contain personal data (names, email addresses, phone numbers), so for real student data you should use Supabase Auth plus membership-based row-level security before sharing publicly.
