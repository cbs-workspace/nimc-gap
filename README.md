# NIMC Enrolment Officers Training Survey Apps

This repository contains two Google Apps Script web apps bound to the **same Google Sheet**:

| App | Local backend | Local HTML | Purpose |
|---|---|---|---|
| Pre-training survey | `Pre_Code.gs` | `Pre_index.html` | Baseline survey before the workshop |
| Post-training survey | `Post_Code.gs` | `Post_index.html` | Post-workshop survey, scoring, dashboard, learning gain and certificates |

Neither app hardcodes a spreadsheet ID. Both use `SpreadsheetApp.getActiveSpreadsheet()` and must be bound to the target Sheet.

---

## 1. Current file layout

```text
GAP/
├─ README.md
├─ Pre_Code.gs
├─ Pre_index.html
├─ Post_Code.gs
└─ Post_index.html
```

### Important Apps Script tab names

The prefixed names above are the **local repository file names**. When pasting into an Apps Script project, keep the actual Apps Script tab names as:

```text
Code.gs
index.html
```

Use this mapping:

| Local file | Apps Script tab |
|---|---|
| `Pre_Code.gs` | `Code.gs` |
| `Pre_index.html` | `index.html` |
| `Post_Code.gs` | `Code.gs` |
| `Post_index.html` | `index.html` |

The HTML tab must be named `index.html` because both backends call:

```javascript
HtmlService.createHtmlOutputFromFile('index')
```

Renaming the Apps Script HTML tab to `Pre_index.html` or `Post_index.html` will break the app.

---

## 2. How the two HTML documents work

Each prefixed HTML file contains two complete HTML documents separated by a marker comment:

```html
<!-- @@PART:survey@@ -->
<!DOCTYPE html>
... survey page ...

<!-- @@PART:dashboard@@ -->
<!DOCTYPE html>
... dashboard page ...
```

`Code.gs` splits the file with `htmlPart_()` and `doGet()` serves:

| URL | Page |
|---|---|
| `<web-app-url>` | Survey |
| `<web-app-url>?page=dashboard` | Dashboard login |

Do not create a separate `dashboard.html`. There is no `HtmlService.createHtmlOutputFromFile('dashboard')` call.

---

## 3. Pre-training app

### Files

| Local file | Apps Script tab |
|---|---|
| `Pre_Code.gs` | `Code.gs` |
| `Pre_index.html` | `index.html` |

### Data written

| Item | Value |
|---|---|
| Response tab | `Responses` |
| Dashboard users tab | `Dashboard_Users` |
| Submission number | `CNL-NIMC-YYYY-000001` |
| Counter document property | `COUNTER_YYYY` |

### Survey sections

1. About you
2. Self-assessed confidence before training
3. Knowledge check - the same 20 MCQs used by the post app
4. Comments

### Scoring - total 100

| Section | Rule | Maximum |
|---|---|---:|
| Confidence | 15 ratings, `sum x 0.4` | 30 |
| Knowledge | 20 correct answers x 3 | 60 |
| Comments | blank = 0, 1-9 words = 5, 10+ words = 10 | 10 |
| **Total** |  | **100** |

### Dashboard

Pages include overview, audience profile, scores and performance, knowledge check, confidence, comments, participants, user management and change password.

Filters: platform, experience, previous training and state.

Roles:

| Role | Access |
|---|---|
| `admin` | Everything, including user management |
| `organiser` | All statistics, participant data and CSV export |
| `resource_person` | Anonymous aggregate statistics only; groups under 5 are suppressed; no state or sex breakdowns |

### Email

The confirmation email contains the submission number and a summary only. It does **not** include scores.

---

## 4. Post-training app

### Files

| Local file | Apps Script tab |
|---|---|
| `Post_Code.gs` | `Code.gs` |
| `Post_index.html` | `index.html` |

### Data written

| Item | Value |
|---|---|
| Response tab | `Responses_Post` |
| Dashboard users tab | `Dashboard_Users_Post` |
| Certificate record tab | `Certificates` |
| Submission number | `CNL-NIMC-YYYY-000001` |
| Counter document property | `POST_COUNTER_YYYY` |
| Certificate location property | `POST_CERT_LOCATION` |

The separate counter and users tabs prevent collisions with the pre-training app.

### Survey sections

1. About you - no platform, experience or prior-training fields
2. Self-assessed confidence after training
3. Knowledge check - the same 20 MCQs as the pre app
4. Organisation and logistics
5. Content and structure
6. Resource person delivery
7. Session ratings
8. Satisfaction and outcomes
9. Comments

### Scoring - total 100

| Section | Rule | Maximum |
|---|---|---:|
| Confidence | 15 ratings, `sum x 0.2` | 15 |
| Knowledge | 20 correct answers x 3 | 60 |
| Organisation | average / 5 x 4 | 4 |
| Content | average / 5 x 4 | 4 |
| Resource person | average / 5 x 4 | 4 |
| Sessions | average / 5 x 4 | 4 |
| Satisfaction | weighted average / 5 x 4 | 4 |
| Comments | blank = 0, 1-9 words = 2, 10+ words = 5 | 5 |
| **Total** |  | **100** |

Satisfaction weights:

| Item | Weight |
|---|---|
| T1-T5 | 1-5 satisfaction ratings |
| T6 | A-E = 1-5 |
| T7 | Too short / About right / Too long = 3 / 5 / 3 |
| T8 | Recommend 0-10 divided by 2 |
| T9 | A-E = 1-5 |

NPS categories: 9-10 promoter, 7-8 passive, 0-6 detractor.

### Dashboard

Pages include overview, learning gain, audience profile, participants, knowledge check, confidence, evaluation, NPS, comments, certificates, user management and change password.

Filters: state only.

Learning gain is calculated by matching post responses to pre responses in the `Responses` tab by lowercase email.

Roles are the same as the pre app, but the user store is `Dashboard_Users_Post`. The **Certificates** page is admin only.

### Email

The confirmation email contains:

- submission number
- participant summary
- confidence and knowledge answers
- evaluation section averages
- comments
- certificate PDF attachment

It does **not** include scores.

---

## 5. Certificate generation - post app only

### Google Slide template

```text
Template ID: 1bmW_kiGcw5XLnENCfqowU9n6AP76Lvs7HhjIHLYvfC8
```

The account that owns/runs the script must have edit access to this Slide.

Put `{{QR_CODE}}` alone in its own text box where the QR should appear. The code replaces that box with a QR image at the same position and size. `{{QR}}` and an image whose alt text/title is `{{QR_CODE}}` also work. If the template has no tag, a 90 pt QR is added at the bottom-right corner.

### Placeholders replaced

| Placeholder | Source |
|---|---|
| `{{FULL_NAME}}` | `SURNAME First Name Other Names` |
| `{{Location}}` | Admin-set training location |
| `{{CERT_NO}}` | Full submission number, e.g. `CNL-NIMC-2026-000001` |
| `{{QR_CODE}}` | QR image linking to `<web-app-url>?verify=<cert-no>` |

### Admin-managed location

The training location is **not** collected from participants. Set it after login:

```text
Dashboard -> Certificates -> Training Location -> Save Location
```

Or from the Sheet menu:

```text
Post-Training Survey -> Set certificate location
```

Changing the location affects future certificates only. Already issued PDFs and `Certificates` tab records keep the location used when they were generated.

### Issue flow

1. Participant submits the post survey.
2. The app generates the certificate before saving the response.
3. A temporary copy of the Slide is created.
4. The three text placeholders are replaced and `{{QR_CODE}}` is filled with a verification QR image.
5. The copy is exported as a PDF and then trashed.
6. The response row is written to `Responses_Post`.
7. The confirmation email is sent with the PDF attached.
8. The issuance is recorded in `Certificates`.
9. The success screen offers **Download PDF** and **Open & print**.

If certificate generation fails, the submission is blocked and the reserved submission number is rolled back. The PDF itself is not saved in Drive; only the issuance record is kept in the Sheet. QR generation uses `api.qrserver.com`, so an outage there also blocks certificate generation.

### Verification

Each QR encodes `<post-web-app-url>?verify=<cert-no>`. Opening it shows a small public read-only page with the awarded name, certificate number, training location and issue date, looked up from `Certificates`. No dashboard login is required. Every lookup is appended to `Certificate_Verification_Log`; logging is best effort and never blocks the result page.

---

## 6. Creating the bound Apps Script projects

`Extensions -> Apps Script` opens the existing bound project. With the current Apps Script editor, a second bound project is created by **duplicating** the first one.

1. Open the Google Sheet.
2. Go to `Extensions -> Apps Script`.
3. Click **Overview**.
4. Click **Copy / Duplicate**.
5. Rename the project, for example `NIMC Post-Training Survey`.
6. In the project, delete all old files.
7. Paste the correct local files into the correctly named Apps Script tabs:
   - Pre project: `Pre_Code.gs` into `Code.gs`, `Pre_index.html` into `index.html`
   - Post project: `Post_Code.gs` into `Code.gs`, `Post_index.html` into `index.html`
8. Save.
9. Return to the Sheet and open `Extensions -> Apps Script` again. You should now get a project chooser listing both projects.

Do not use `script.google.com/create` for these apps. That creates a standalone project, and the code relies on `getActiveSpreadsheet()`.

If old `Dashboard.gs`, `dashboard.html`, duplicate `Code.gs` or duplicate `index.html` files remain, delete them. Duplicate function declarations and HTML parts will break the app.

---

## 7. First admin account

Each project has its own `setupFirstAdmin()` function in `Code.gs`.

1. Open the correct Apps Script project.
2. Edit these two lines:

```javascript
const EMAIL = 'CHANGE_ME@example.com';
const PASSWORD = 'CHANGE_ME_STRONG_PASSWORD';
```

3. Save.
4. Select `setupFirstAdmin` in the function dropdown.
5. Click **Run** and approve authorization.
6. Confirm the log says the admin was created.
7. Change the values back to placeholders and save again.

Passwords are stored only as hashes in the relevant users tab.

After the first admin exists, additional users are created from the dashboard:

```text
User Management -> Add User
```

---

## 8. Deployment

For each project:

1. Save all files.
2. Deploy -> **New deployment**.
3. Choose **Web app**.
4. Set **Execute as: Me**.
5. Set access according to your policy.
6. Deploy and copy the web app URL.

Use:

```text
Survey:     <web-app-url>
Dashboard:  <web-app-url>?page=dashboard
```

After any code change:

1. Save the project.
2. Deploy -> Manage deployments -> edit deployment -> **New version**.
3. Hard-refresh the browser with `Ctrl + Shift + R`.

Web apps cache HTML, so without a new version and hard refresh you may keep seeing the old survey or dashboard.

---

## 9. Self-tests

Run `testScoring()` in each Apps Script project.

Expected:

```text
Post-training self-test total = 100
```

The pre app also has its own `testScoring()` used to authorise services and verify its 100-point cap.

---

## 10. Operational notes

- Staff ID and phone number columns are formatted as text to preserve leading zeros.
- Duplicate submissions are prevented by email address and phone number within each response tab.
- Answer keys are server-side only and are never sent to the browser.
- CSV export is available to admins and organisers.
- The post app reads the pre `Responses` tab for learning gain; keep that tab intact.
- Footers show only the CBS logo on a transparent background with dark green text.
- Header text is aligned with the top logos.

---

## 11. Public site, GitHub and Cloudflare Pages

The static landing page is in `public/`. It embeds all four deployed GAS URLs in modal iframes and uses local copies of the three logos. Background music uses `public/audio/music1.mp3` at 30% default volume; playback starts on the first interaction and the mute/volume choices are remembered locally.

```bash
npm run build    # checks config, then copies public/ -> dist/ (no dependencies)
npm run deploy   # build + manual Cloudflare upload (fallback only)
```

The build verifies the four `/exec` URLs, the exact GAS footer text, the modal iframe markup, and that both `doGet()` branches in both `.gs` files allow framing.

GitHub `cbs-workspace/nimc-gap` (`main`) is the source of truth; `Physics-pg/` and `dist/` are gitignored. Cloudflare Pages project `nimc-gap` uses:

```text
Root directory:  (repository root)
Build command:   npm run build
Output directory: dist
```

After the GitHub repo is connected in the Cloudflare dashboard, pushes to `main` deploy automatically. The Apps Script projects remain manual: save/paste changes, then **Deploy -> Manage deployments -> Edit -> New version -> Deploy**. Never create a new deployment, because the URLs are baked into `public/index.html` and checked by the build.
