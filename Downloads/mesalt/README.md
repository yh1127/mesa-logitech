# MESA LogiTech — shared edition

This converts the original Claude Artifact into a normal web application. A project lives at a unique URL such as `https://your-site.com/?project=<uuid>`. Anyone with that URL can view events by term, add events from the sidebar, import data, edit or delete events, and see changes saved immediately.

## Run locally

1. Install Node.js 20+.
2. Copy `.env.example` to `.env` and add your Supabase project URL and **publishable** key (the legacy anon-key variable is also supported).
3. In Supabase, open **SQL Editor** and run `supabase/schema.sql`.
4. Run `npm.cmd install`, then `npm.cmd run dev`.

## Deploy

Push this folder to GitHub and import it into Vercel or Netlify. Set `VITE_SUPABASE_URL` and `VITE_SUPABASE_PUBLISHABLE_KEY` in the host's project settings, then deploy. The deployed address is shareable; use **Copy project link** in the app to share a particular project.

## Important privacy note

The included database policy deliberately permits anonymous editing because the requested behaviour is “anyone with the link can edit.” This is suitable for non-sensitive event summaries. Registration sheets contain personal data (names, email addresses, phone numbers), so for real student data you should use Supabase Auth plus membership-based row-level security before sharing publicly.

The app retries transient Supabase read failures before switching to offline mode using this browser's saved copy (or an empty dashboard). Changes made offline stay in that browser and are not shared with other people.

Events are organized by academic term. Use **New event** in the sidebar to add an event and assign an existing term or enter a new one. On the Events page, use **Filter by term** to view all events for a selected term; **All terms** shows the groups together. The dashboard filter applies to its counts, charts, and event list.
