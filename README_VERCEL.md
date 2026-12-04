# CCH Nursing Roster — Vercel PWA + Google Apps Script backend (v2)

## New look (v2.1) – colourful, phone-first
- Teal header with ✚ logo, **⟳ refresh** and a month switcher (‹ December 2026 ›) with a badge: *Current roster*, *Archive* or *Planned*.
- **Bottom tabs:** 👤 **My Duty** · 🏥 **Department** · ⚙️ **More**.
- **My Duty:** pick your name once (remembered on the phone). A big colour card shows *today's* duty and the next duty, then coloured shift totals and a calendar / list.
- **Department:** coloured department chips, a day strip, "who is on Morning / Evening / Night / Off / Leave" for the chosen day, and the full month grid (tap a name to open that nurse).
- **More:** roster concern form, colour guide (all codes incl. `OL`, `GEN`, `LOP`) and NS login.
- **NS mode:** tabs 📊 Overview · ✏️ Roster · 📩 Disputes · ⚙️ More. In *Roster*, tap any cell and choose the new duty from big coloured buttons (saved instantly, also for archive months). *More* has change history and log out.
- Per-nurse PIN management was removed from the screen (nurses no longer sign in); the backend actions are still available.
- Works on Netlify too: use the same `index.html`, and set `config.js` to `window.CCH_API_URL = '/.netlify/functions/api';`.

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
| `vercel.json`, `package.json` | Vercel settings (Node 20, security headers, no-store on `/api`) |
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
