# AGENTS.md

Two Google Apps Script web apps (pre and post NIMC training surveys) bound to one Sheet. `README.md` is the setup/deploy runbook; if prose conflicts with code, trust the `.gs`/`.html` files.

## Wiring
- Local files are prefixed, but each Apps Script project must contain exactly `Code.gs` + `index.html`: `Pre_Code.gs`/`Pre_index.html` in one project, `Post_Code.gs`/`Post_index.html` in the other. `createHtmlOutputFromFile('index')` breaks if the HTML tab is renamed; there is no `dashboard.html`.
- `*_index.html` holds two complete HTML documents (survey first, dashboard second). `htmlPart_()` splits on every `<!DOCTYPE html>` — not the `@@PART:` comments — so keep exactly two doctypes in that order.
- Both projects call `SpreadsheetApp.getActiveSpreadsheet()`; never hardcode a Sheet ID or create a standalone script. Duplicate the bound project to create the second app.
- When replacing files in Apps Script, delete leftover `Dashboard.gs`, `dashboard.html`, and duplicate `Code.gs`/`index.html`; duplicate functions or HTML parts break routing.

## Public landing page
- `public/` is a standalone static site; it embeds all four deployed GAS URLs in `<dialog>` iframes. `npm run build` copies it to `dist/` after checking those URLs, the footer text, modal markup and dashboard framing. `dist/` is gitignored.
- Background music comes from `public/audio/music1.mp3`, starts at 0.3 volume on first interaction, and is copied into `dist/audio/`. The mute state and volume are stored in `localStorage`; do not add a query string to the track URL because this Pages project returns 404 for query strings.
- Cloudflare Pages `nimc-gap` builds from repo root with command `npm run build`, output `dist`; pushes to `main` auto-deploy after the GitHub connection is made in the dashboard. GAS deployments stay manual and must use *New version* on the existing deployment.
- Framing the dashboards is intentional: both `doGet()` branches in both `.gs` files must keep `setXFrameOptionsMode(ALLOWALL)` (accepting broader framing exposure for admin pages), and dashboard HTML must not reintroduce `<base target="_top">` or downloads will escape the iframe.
- `Physics-pg/` is a separate dirty repo and is gitignored; never stage it when committing GAP.

## Shared Sheet state
- Pre writes `Responses`, `Dashboard_Users`, `COUNTER_YYYY`; post writes `Responses_Post`, `Dashboard_Users_Post`, `Certificates`, `Certificate_Verification_Log`, `POST_COUNTER_YYYY`, `POST_CERT_LOCATION`. Counters/location are document properties on the bound Sheet.
- Post learning gain joins to pre `Responses` by lowercase email and expects headers `Email Address`, `Knowledge Score (/60)`, `Submission Number`; don't rename that tab/headers or delete its rows.
- Rows are positional: `buildHeaders_()` order, `submitForm()` row pushes, `dashLoadRows_()` header lookups, and HTML field IDs must stay in sync. Post evaluation prefixes are `O`/`D`/`R`/`S`/`T` (organisation/content/resource person/sessions/satisfaction).
- Question data is duplicated: survey arrays `CONF`/`KQ` and dashboard `QLABEL`/`BLABEL` in both HTML files, plus `ANSWER_KEY`/`CONFIDENCE_ITEMS` in both `.gs` files. Update all relevant copies together; answer keys must stay server-side.
- Auth sessions and failed-login keys use different CacheService prefixes in the two apps (`sess_`/`fail_` vs `post_sess_`/`post_fail_`); keep them separate.
- Staff/Enrolment Officer ID and phone columns are written with `'@'` text format to preserve leading zeros.

## Verify / deploy
- There is no local build, test, lint, or package harness. Run `testScoring()` in **each** Apps Script project (expected total 100); the Sheet menu also exposes the self-test and web-app links.
- HTML calls `google.script.run`, so pages only work in a deployed web app (`?page=dashboard` for the dashboard). After any change: save, create a **new deployment version**, and hard-refresh (`Ctrl + Shift + R`) or web-app caching will hide it.
- First admin: temporarily fill the `CHANGE_ME` email/password in `setupFirstAdmin()`, run it, then restore placeholders; don't leave real credentials in source.

## Behaviour to preserve
- Scores stay out of participant responses: `submitForm()` never returns totals; answer keys are never sent to the browser; confirmation emails show answers/section averages but no scores.
- Post submit order is intentional: reserve number → generate certificate (running account needs edit access to the Slide template) → write `Responses_Post` → email PDF → write `Certificates`. Certificate failure blocks submission and rolls back the counter; email/audit failures do not.
- Certificates come from a temporary Slide copy exported to PDF and trashed; `Certificates` stores metadata only, and changing the admin-set location affects future certificates only.
- The post Slide template needs a `{{QR_CODE}}` text box (or an image whose alt text/title is `{{QR_CODE}}`/`{{QR}}`); the code replaces it with a QR PNG fetched server-side from `api.qrserver.com`. Without a tag, a 90 pt QR is added bottom-right. The QR encodes `<post-web-app-url>?verify=<cert-no>`; that public read-only route renders certificate details from `Certificates` and logs lookups to `Certificate_Verification_Log`. QR failure blocks the whole certificate/submission, matching existing certificate-failure behaviour.
- Dashboard roles are `admin`, `organiser`, `resource_person`; resource persons get aggregate-only views with groups under 5 suppressed, and post `Certificates` is admin-only.
