# Kikoba Smart V3.2.40 – Mobile-first redesign

## Included
- Responsive mobile layout and fixed bottom navigation.
- Role-aware slide-out navigation reuses existing Flask endpoints.
- Green visual identity, improved cards/forms/tables and touch targets.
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
2. Review the diff and deploy the ZIP's project source to the Kikoba Smart GitHub branch connected to Render.
3. Render should rebuild using the existing `Procfile` / `wsgi.py` configuration.
4. No database migration is required for this visual update.
5. Test login, role-specific menus, dashboard, contributions, approvals, loans, notifications, email logs and worker endpoint.
6. Test on Android Chrome and iPhone Safari. Confirm light/dark and EN/SW settings persist.
7. Confirm `/service-worker.js` returns JavaScript with `Service-Worker-Allowed: /`.

## Scope note
The initial bilingual implementation translates the shared navigation/application shell. Individual module page copy and email templates still need a systematic translation pass before the whole application can be described as fully bilingual.
