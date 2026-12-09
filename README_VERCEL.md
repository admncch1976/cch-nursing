# CCH Nursing Roster — Vercel PWA + Google Apps Script backend (v4)

## Interface (v4) – responsive phone and desktop experience
- Preserves the existing colourful CCH roster interface and roster/admin workflows.
- **Installable PWA:** standalone app manifest, home-screen icons, install prompt where supported, and a service worker that caches the app shell.
- **Phone:** defaults to **My Duty**, remembers the selected nurse on that device, and restores the selection on the next visit.
- **Desktop:** uses a wider layout, defaults to **Department**, and labels the personal search tab **Find my Duty**. Nurse selections are not persisted on shared desktop computers.
- **Nursing-station default:** on desktop, select a department and choose **Make default**. That department opens first on that computer. A shareable station URL can also be copied.
- **Clock and date:** live local time/date header with time-of-day emoji and colour.
- **Nursing quotes:** rotating, swipeable encouragement carousel with emoji.
- **Unused duty codes:** D12, N12 and PNO are hidden from the legend and new duty-code picker to reduce clutter. Existing historical entries remain readable.
- **Offline support:** app shell and most recently loaded live-month roster are cached locally. API/admin calls remain online-only; roster data is not placed in the service-worker cache.

## Interface (v3) – your favourite design, more colourful
- Same layout as the Netlify version you liked: gradient header, emoji calendar, big *Today* card, **Next duty** and **Next day off** cards, 👤 My Duty · 🏥 Department · ⚙️ More tabs.
- **New:** friendly greeting, "Tomorrow / In 4 days" on the next-duty cards, a team-today strip (☀️ 1 · 🌇 1 · 🌙 1 …), colourful gradient shift colours, department colours + emojis, count tiles for the selected day, floating animation on the today emoji.
- **Months:** tap the month name for a picker (🟢 Current · 🗂️ Archive · 📝 Planned) or use ‹ ›. Archived months show "First duty / First day off" instead of "Next".
- **New codes:** 📋 `OL` Official leave, 🏢 `GEN` General, 💸 `LOP` Loss of pay.
- **NS dashboard:** month switcher (archive months included), colourful duty-mix bars, and **tap-a-cell editing** with a big coloured code picker that saves instantly.
- Works on Netlify too: same `index.html`, with `config.js` set to `window.CCH_API_URL = '/.netlify/functions/api';`.

## What changed in v2
- **Vercel instead of Netlify.** `api/gas.js` is a Vercel Serverless Function that proxies the browser to Apps Script (no CORS problems, Apps Script URL stays private). `vercel.json` replaces `netlify.toml`; `_redirects` and `netlify/` are no longer needed.
- **Archived months are viewable.** A month selector (plus Previous / Next) lists every month in the workbook's **Roster Archive** sheet: Sep–Nov 2026 (archive), Dec 2026 (current roster) and Jan 2027 (planned base schedule). The public roster and the NS dashboard both use it.
- **NS can correct archived months.** In *Manage roster*, pick an archived month, nurse, date and code; the change is written to the Roster Archive cell and logged in History. Archived months cannot be "published".
- **New duty codes:** `OL` (Official Leave: CLST / CLHTC / Vellore / Lalitpur), `GEN` (General 08:00–17:00) and `LOP` (Loss of Pay), with colours and legend labels.
- Faster loading: the Roster / Archive sheets are read once per request instead of once per nurse.
- New API action `getMonths`; `getBootstrap` now also returns `months` and `activeMonth`.

## Files
| File | Purpose |
|---|---|
| `index.html`, `config.js`, `manifest.webmanifest`, `sw.js`, icons | Front end (PWA) |
| `api/gas.js` | Vercel function → Apps Script proxy (action allow-list, size limit, 25 s timeout) |
| `vercel.json`, `package.json` | Vercel settings (Node 26, security headers, no-store on `/api`) |
| `Code.gs` | Apps Script backend |
| `workbook/…Updated_Archive.xlsx` | Workbook containing the Sep–Nov 2026 archive and the OL code |

## 1. Google Sheet + Apps Script
1. **Add the archive to your Google Sheet.** If the live Google Sheet already has `App Access` (PIN hashes), do *not* re-upload over it. Open `workbook/…xlsx` in Google Sheets, right-click the **Roster Archive** tab → *Copy to* → your live spreadsheet, replace the old Roster Archive tab with the copy and rename it exactly `Roster Archive`. (If this is a fresh setup, simply convert the whole workbook and run `setupApp()` and `setInitialAdminPin()` as in the earlier README.)
2. In the live sheet also add the `OL` row to **Policy** (row 28: `OL | Official Leave (CLST / CLHTC / Vellore / Lalitpur) | Leave`) if it is missing, so the Roster dropdown accepts it.
3. Extensions → Apps Script → replace `Code.gs` with the one in this package → Save.
4. **Deploy → Manage deployments → Edit → New version → Deploy.** Settings: *Execute as: Me*, *Who has access: **Anyone***. (Vercel calls Apps Script server-to-server and cannot sign in to Google, so "Anyone" is required; the `/exec` URL is kept secret in Vercel and every admin action still needs the NS PIN session.)
5. Copy the `/exec` URL.

## 2. Deploy on Vercel
1. Push this folder to a private GitHub repository (repo root = this folder).
2. Vercel → **Add New → Project** → import the repo. Framework preset: **Other**. Build command: *(leave empty)*. Output directory: *(leave empty / `.`)*.
3. **Settings → Environment Variables:** add `CCH_GAS_URL` = your Apps Script `/exec` URL (Production, Preview and Development). 
4. Deploy (or Redeploy after adding the variable).

CLI alternative: `npm i -g vercel && vercel login && vercel link && vercel env add CCH_GAS_URL && vercel --prod`.

## 3. Test
1. Open the Vercel URL. The month box should list September 2026 … January 2027 and default to **December 2026 · Current roster**.
2. Choose **October 2026** → pick *Medical Ward* → *Kalpana*: the calendar shows the archived duties; `OL` appears amber.
3. Log in as NS → switch months → *Manage roster* on an archived month → change one cell → check the Roster Archive sheet and *History*.
4. If the page shows "Apps Script did not return JSON": re-deploy a **new version** of the web app and confirm access is *Anyone*.
5. Logs: Vercel → project → *Logs* → filter `/api/gas`.

## Notes
- Archive months with unreadable handwriting were entered as best-fit values; use NS edit to correct them.
- 24–30 Nov 2026 has no source data and shows as unassigned.
- Month list is built from the Roster Archive sheet (column A = month, C = nurse, G–AK = days 1–31). Keep that layout.
- Security model is unchanged: the roster is viewable by anyone with the link; NS functions need the PIN.


## Desktop phone QR panel (v5)

Desktop layout includes a QR panel that links to https://cch-nursing.vercel.app/ so staff can scan it with a phone camera. The QR image is bundled locally as `roster-qr.png` and precached by the service worker. The panel is hidden in phone layout.


## v7 refinements

- Added TBD (To be Decided) as a grey duty option. The Apps Script backend `Code.gs` now accepts and labels TBD. Deploy the updated `Code.gs` as a new version of the Apps Script web app, then update the existing deployment if required; otherwise the UI option will be rejected by the old backend.
- Christian encouragement quotes rotate every 30 seconds.
- Department duty groups display in a side-by-side grid on larger screens.
- Station defaults now require NS authentication and include a station-name field. The station label and selected department are stored locally on that desktop.
- Desktop QR panel is also shown at the bottom of the page.


## v9 NS PIN validation fix

Station-default changes now call the dedicated `loginAdminWithPin` backend action. It validates the supplied 6-digit PIN against active accounts with the ADMIN role in the App Access sheet, rather than relying on an exact login-name string from bootstrap. It rejects inactive accounts, incorrect PINs, and ambiguous duplicate ADMIN PIN matches. Update and redeploy both the Vercel package and the Google Apps Script web app (`Code.gs`) for this fix to take effect.


## v10 station default simplification

Station defaults no longer require NS PIN authentication. On the desktop Department view, select a department, optionally enter a station display name, and click **Pin this department**. The selection is stored locally on that computer. Remove pin clears the local default. No Apps Script change is required for this UI-only change.


## v11 station pin simplification

Removed the optional station-name input. The selected department name itself is used as the station default label. No backend changes required.
