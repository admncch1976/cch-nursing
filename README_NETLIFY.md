# CCH Nursing Roster — Netlify PWA + Apps Script backend

## What is included
- `index.html`: mobile-friendly nursing roster interface
- `Code.gs`: Apps Script backend, including a JSON API bridge and corrected NS PIN initializer
- `netlify/functions/api.mjs`: server-side proxy from Netlify to Apps Script (avoids browser CORS issues)
- `config.js`: frontend API route
- PWA manifest, service worker and hospital app icons
- `netlify.toml`, `package.json`

## A. Fix the stuck initial NS PIN setup
The previous `setInitialAdminPin()` used `SpreadsheetApp.getUi().prompt()`. That can fail or appear to hang depending on how the bound script is run. The new version does not open a prompt.

1. Open the converted CCH Nursing Roster Google Sheet.
2. Extensions → Apps Script.
3. Replace `Code.gs` with the new `Code.gs` in this package.
4. Save.
5. In the Apps Script editor, find `function setInitialAdminPin()`.
6. Change this line:
   `const pin = 'CHANGE_THIS';`
   to a private six-digit PIN, for example `const pin = '482915';` (choose your own; do not use this example).
7. Save, choose `setInitialAdminPin` in the function selector and click Run.
8. Approve permissions if asked. Check **Executions** for a completed run.
9. Immediately change the source line back to `const pin = 'CHANGE_THIS';` and save. The PIN is stored as a salted SHA-256 hash in `App Access`; the source should not retain the actual PIN.
10. If the function errors because `App Access` does not exist, run `setupApp()` first, then repeat.

Do not use the old prompt-based function. Do not paste the real PIN into chat or share it in a public message.

## B. Update Apps Script deployment
1. In Apps Script, save the new `Code.gs`.
2. Run `setupApp()` once if the `App Access` and `App Audit` tabs have not been created.
3. Run the corrected `setInitialAdminPin()` as above.
4. Deploy → Manage deployments → Edit (pencil) → select **New version** → Deploy.
5. Copy the Web App `/exec` URL. The web app must execute as the spreadsheet owner. Set access to the narrowest audience that can use the app.
6. Confirm the backend deployment URL is reachable before configuring Netlify.

## C. Deploy to Netlify (functions are required)
This version uses a Netlify Function as a server-side proxy to Apps Script. Do NOT use the simple drag-and-drop static deploy for this package because that will not reliably build/deploy the function.

Recommended Git-based deployment:
1. Create a private GitHub repository, e.g. `cch-nursing-roster`.
2. Upload the contents of this package to the repository root (including the `netlify` folder).
3. In Netlify choose **Add new site → Import an existing project** and connect that repository.
4. Build command: `npm run build`
5. Publish directory: `.`
6. Deploy.

Alternative: use Netlify CLI from the extracted folder:
- `npm install -g netlify-cli`
- `netlify login`
- `netlify init`
- `netlify deploy --build --prod`

## D. Configure the Apps Script URL in Netlify
1. Open Netlify → Site configuration → Environment variables.
2. Add:
   - Key: `CCH_GAS_URL`
   - Value: your Apps Script Web App URL ending in `/exec`
3. Save and trigger a new deploy.

The Apps Script URL is kept in the server-side Netlify environment, not in the browser JavaScript.

## E. Test
1. Open the Netlify URL.
2. Login as `Nursing Superintendent (NS)` using the PIN created above.
3. Set a unique PIN for 2–3 pilot nurses first.
4. Test nurse login, own roster, same-area colleague roster, NS edit, publish timestamp and audit history.
5. Verify each edit is reflected in the `Roster` sheet and that workbook formula sheets (`Engine`, `Coverage`, `Summary`, `Report`) recalculate.
6. Only after pilot testing, issue PINs to the rest of the nursing team.

## Workbook assumptions used by the backend
- `Nurses`: data starts row 6; name column B; area column D.
- `Roster`: nurse data starts row 9; nurse name column B; daily date headers start column F on row 8.
- `Policy!B5` controls roster month.
- The existing workbook contains 11 sheets, including Nurses, Roster, Coverage, Swap, Report, Attendance, Summary, Policy, Engine and Roster Archive.

## Security notes
- Keep the Google Sheet private. Nurses should access only the web app.
- Do not store PINs in plain text; the app stores salted hashes.
- Use unique PINs and share them privately.
- Netlify function forwards only the allowlisted actions in `doPost(e)`; it does not allow arbitrary Apps Script function execution.
- The app is online-only; the service worker does not cache roster data. The staff roster is intentionally viewable by anyone who has the app link; do not use this public-view design if duty assignments must be restricted to authenticated staff. Only NS administration and dispute review require a PIN.
- The PIN is an access control measure, not a substitute for organisational data governance.


## Troubleshooting: stuck at "Loading staff list"
The first Netlify package's `index.html` still used `google.script.run`, which only exists when the page is served inside Apps Script. Netlify pages do not have `google.script.run`. The corrected `index.html` now loads `config.js` and sends `getBootstrap` to `/.netlify/functions/api`.

After updating:
1. Replace `index.html` in your GitHub repository with this corrected version.
2. Confirm `config.js` is in the same published root and contains `window.CCH_API_URL = '/.netlify/functions/api';`.
3. Confirm Netlify environment variable `CCH_GAS_URL` contains the Apps Script `/exec` URL.
4. Redeploy the site.
5. In Netlify, open Functions → `api` → logs if the staff list still does not load.


## Simplified access model (December 2026)
- Nurses do not sign in. The public home page shows department selection and individual nurse rosters.
- Anyone with the Netlify link can view staff names, departments, and duty assignments. Share the link only with the intended hospital audience.
- The NS has a separate PIN-only administrator login below the public roster.
- Roster disputes can be submitted without a nurse PIN and are stored in the `Roster Disputes` sheet. Only an authenticated NS session can read or update disputes.
- Run `setupApp()` once after updating Code.gs to create the `Roster Disputes` sheet, then deploy a new Apps Script web-app version and redeploy the Netlify site.

## Update (new colourful interface)
- `index.html` is redesigned: **My Duty** (today card, calendar or list), **Department** (who is on duty by shift for any day + whole-month colour grid), **More** (dispute form, NS login). The phone remembers the nurse's name.
- `Code.gs` now reads the Roster sheet once per request (`buildRosters_`) instead of once per nurse, so the roster loads much faster. All other functions and API actions are unchanged.
- To update: paste the new `Code.gs` into Apps Script → Deploy → Manage deployments → Edit → **New version** → Deploy. Then replace `index.html` in the repository and let Netlify redeploy.
- The old "Nurse PINs" admin tab was removed from the screen because nurses no longer sign in (backend functions are still there).
