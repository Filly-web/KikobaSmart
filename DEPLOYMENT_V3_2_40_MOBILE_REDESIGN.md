# Kikoba Smart V3.2.41 – Mobile redesign and Royal Blue palette

## Included
- Responsive mobile layout and fixed bottom navigation, while retaining the desktop portal.
- Role-aware slide-out navigation reuses existing Flask endpoints.
- Approved financial-services palette: Royal Blue `#1D4ED8`, Dark Navy `#0F172A`, Soft Gray `#F1F5F9`, White `#FFFFFF`, Emerald `#059669`, Amber `#B45309`, and Red `#DC2626`.
- English/Kiswahili switch for shared navigation, application chrome and login screen.
- Light/dark theme switch with browser-local preference.
- PWA manifest, icons and a root-scoped service worker.

## Safety
- No database migrations or schema changes.
- No financial calculation, posting, approval, role or email-worker logic changes intended.
- Service worker caches only same-origin GET assets under `/static/`. It does not cache authenticated HTML pages, API responses, financial data or transaction submissions.
- Existing database is shared with CETTP: do not run reset, drop, truncate, rename, or broad migration commands.

## Deployment
1. Back up the shared PostgreSQL database before deployment as a general operational precaution.
2. Review the source diff and deploy the ZIP's project source to the Kikoba Smart GitHub branch connected to Render.
3. Render should rebuild using the existing `Procfile` / `wsgi.py` configuration.
4. No database migration is required for this visual update.
5. Test login, role-specific menus, dashboard, contributions, approvals, loans, notifications, email logs and worker endpoint.
6. Test desktop and mobile layouts on Android Chrome and iPhone Safari. Confirm light/dark and EN/SW settings persist.
7. Confirm `/service-worker.js` returns JavaScript with `Service-Worker-Allowed: /`.

## Scope note
The bilingual implementation currently translates the shared navigation/application shell and login screen. Individual module page copy and email templates still need a systematic translation pass before the whole application can be described as fully bilingual.
