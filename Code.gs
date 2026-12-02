/**
 * CCH Nursing Roster Web App
 * Backend for Google Apps Script.
 *
 * Workbook mapping (from CCH Nursing_Roster_System.xlsx):
 * Nurses: row 6 onward; name=B, area=D, group=E
 * Roster: nurse rows 9 onward; name=B, area=C, group=D,
 *         previous-month duty=E, daily duty codes start at F.
 *
 * IMPORTANT:
 * - Convert the uploaded XLSX to a native Google Sheet before setup.
 * - Never share the spreadsheet itself with ordinary nurses.
 * - Deploy web app to execute as the spreadsheet owner.
 */

const CFG = {
  NURSES_SHEET: 'Nurses',
  ROSTER_SHEET: 'Roster',
  ACCESS_SHEET: 'App Access',
  AUDIT_SHEET: 'App Audit',
  DISPUTES_SHEET: 'Roster Disputes',
  NURSES_FIRST_ROW: 6,
  ROSTER_FIRST_ROW: 9,
  NAME_COL: 2,
  AREA_COL: 4,
  ROSTER_NAME_COL: 2,
  ROSTER_AREA_COL: 3,
  ROSTER_PREV_COL: 5,
  ROSTER_FIRST_DAY_COL: 6,
  DATE_HEADER_ROW: 8,
  ACCESS_HEADERS: ['Login Name', 'Role', 'PIN Salt', 'PIN Hash', 'Active', 'Nurse Master Row'],
  AUDIT_HEADERS: ['Timestamp', 'Actor', 'Action', 'Nurse', 'Date', 'Old Duty', 'New Duty', 'Details'],
  DISPUTE_HEADERS: ['Submitted At', 'Nurse Name', 'Department', 'Duty Date', 'Issue Type', 'Details', 'Status', 'NS Response'],
  SESSION_SECONDS: 21600,
  ADMIN_LOGIN: 'Nursing Superintendent (NS)',
  DUTY_CODES: ['M', 'E', 'N', 'D12', 'N12', 'PNO', 'WO', 'CO', 'CL', 'AL', 'SL', ''],
  CODE_LABELS: {
    M: 'Morning · 07:00–15:00',
    E: 'Evening · 15:00–23:00',
    N: 'Night · 23:00–07:00',
    D12: '12-hour Day · 07:00–19:00',
    N12: '12-hour Night · 19:00–07:00',
    PNO: 'Post-Night Recovery OFF',
    WO: 'Weekly OFF',
    CO: 'Compensatory OFF',
    CL: 'Casual Leave',
    AL: 'Annual / Earned Leave',
    SL: 'Sick Leave'
  }
};

function doGet() {
  // The user interface is hosted on Netlify, not inside Apps Script.
  // GET /exec is therefore a simple health-check page; the Netlify
  // Function sends POST requests to doPost(e) for all app operations.
  return ContentService.createTextOutput(
    'CCH Nursing Roster backend is running. Please open the Netlify app URL to use the roster.'
  ).setMimeType(ContentService.MimeType.TEXT);
}

/** Run once from the Apps Script editor after converting the workbook. */
function setupApp() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss.getSheetByName(CFG.NURSES_SHEET) || !ss.getSheetByName(CFG.ROSTER_SHEET)) {
    throw new Error('Could not find Nurses and Roster sheets. Check that the workbook was converted to Google Sheets.');
  }
  ensureSheet_(ss, CFG.ACCESS_SHEET, CFG.ACCESS_HEADERS);
  ensureSheet_(ss, CFG.AUDIT_SHEET, CFG.AUDIT_HEADERS);
  const access = ss.getSheetByName(CFG.ACCESS_SHEET);
  access.setFrozenRows(1);
  access.getRange(1, 1, 1, CFG.ACCESS_HEADERS.length).setFontWeight('bold').setBackground('#dbeafe');
  const disputes = ensureSheet_(ss, CFG.DISPUTES_SHEET, CFG.DISPUTE_HEADERS);
  disputes.setFrozenRows(1);
  disputes.getRange(1, 1, 1, CFG.DISPUTE_HEADERS.length).setFontWeight('bold').setBackground('#ffedd5');
  const audit = ss.getSheetByName(CFG.AUDIT_SHEET);
  audit.setFrozenRows(1);
  audit.getRange(1, 1, 1, CFG.AUDIT_HEADERS.length).setFontWeight('bold').setBackground('#dcfce7');
  SpreadsheetApp.flush();
  return 'Setup complete. Next run setInitialAdminPin() and then set nurse PINs from the NS panel.';
}

/** Run manually once. Enter a strong 6-digit PIN in the prompt. */
/**
 * Run once from the Apps Script editor AFTER changing the PIN below.
 * This deliberately avoids SpreadsheetApp.getUi().prompt(), which can hang
 * or fail when the script is run from some editor/deployment contexts.
 *
 * 1. Replace CHANGE_THIS with a private 6-digit PIN.
 * 2. Save and run setInitialAdminPin().
 * 3. Confirm execution completed.
 * 4. Immediately change the value back to CHANGE_THIS and save.
 */
function setInitialAdminPin() {
  const pin = 'CHANGE_THIS'; // Replace with your private 6-digit PIN before running.
  if (!/^\d{6}$/.test(pin) || pin === '000000') {
    throw new Error("Edit the pin variable in setInitialAdminPin() to a private 6-digit PIN, save, and run again.");
  }
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) throw new Error("No active spreadsheet. Open the bound Apps Script project from the CCH Nursing Roster Google Sheet.");
  const sheet = ss.getSheetByName(CFG.ACCESS_SHEET) || ensureSheet_(ss, CFG.ACCESS_SHEET, CFG.ACCESS_HEADERS);
  const data = sheet.getDataRange().getValues();
  const salt = Utilities.getUuid();
  const hash = hashPin_(pin, salt);
  let row = -1;
  for (let i = 1; i < data.length; i++) {
    if (String(data[i][0]) === CFG.ADMIN_LOGIN) { row = i + 1; break; }
  }
  if (row < 0) row = Math.max(2, sheet.getLastRow() + 1);
  sheet.getRange(row, 1, 1, 6).setValues([[CFG.ADMIN_LOGIN, 'ADMIN', salt, hash, true, '']]);
  SpreadsheetApp.flush();
  return "NS PIN saved successfully. Now remove the PIN from the source code and save.";
}

/** Public bootstrap data: nurse names only, no PIN information. */
function getBootstrap() {
  const nurses = getNurses_();
  return {
    hospital: 'Chinchpada Christian Hospital',
    adminLogin: CFG.ADMIN_LOGIN,
    nurses: nurses.map(n => ({name: n.name, area: n.area})),
    codes: CFG.DUTY_CODES.filter(Boolean).map(c => ({code: c, label: CFG.CODE_LABELS[c] || c}))
  };
}

/** Public read-only roster. No nurse PIN is required. One bulk sheet read (fast). */
function getPublicRoster(monthKey) {
  const nurses = getNurses_();
  const areas = [...new Set(nurses.map(n => n.area).filter(Boolean))].sort();
  return {
    month: getMonthInfo_(monthKey),
    areas: areas,
    nurses: buildRosters_(nurses, monthKey),
    codes: CFG.DUTY_CODES.filter(Boolean).map(c => ({code:c, label:CFG.CODE_LABELS[c] || c}))
  };
}

function submitDispute(nurseName, dateISO, issueType, details) {
  nurseName = String(nurseName || '').trim();
  dateISO = String(dateISO || '').trim();
  issueType = String(issueType || '').trim();
  details = String(details || '').trim();
  const nurse = getNurses_().find(n => n.name === nurseName);
  if (!nurse) throw new Error('Please select a valid staff name.');
  if (!/^\d{4}-\d{2}-\d{2}$/.test(dateISO)) throw new Error('Please select the affected date.');
  if (!issueType) throw new Error('Please select the type of issue.');
  if (details.length < 5) throw new Error('Please provide a little more detail (at least 5 characters).');
  if (details.length > 1200) throw new Error('Details are too long. Please keep them under 1,200 characters.');
  const ss = SpreadsheetApp.getActive();
  const sh = ensureSheet_(ss, CFG.DISPUTES_SHEET, CFG.DISPUTE_HEADERS);
  sh.appendRow([new Date(), nurse.name, nurse.area, dateISO, issueType, details, 'Open', '']);
  return {ok:true, message:'Your roster dispute has been sent to the Nursing Superintendent.'};
}

function getDisputes(token) {
  const session = requireSession_(token); requireAdmin_(session);
  const sh = SpreadsheetApp.getActive().getSheetByName(CFG.DISPUTES_SHEET);
  if (!sh || sh.getLastRow() < 2) return [];
  return sh.getRange(2,1,sh.getLastRow()-1,8).getDisplayValues().reverse();
}

function updateDispute(token, sheetRow, status, response) {
  const session = requireSession_(token); requireAdmin_(session);
  const sh = SpreadsheetApp.getActive().getSheetByName(CFG.DISPUTES_SHEET);
  const row = Number(sheetRow);
  if (!sh || !Number.isInteger(row) || row < 2 || row > sh.getLastRow()) throw new Error('Dispute record not found.');
  status = String(status || '').trim();
  if (!['Open','Under Review','Resolved','Declined'].includes(status)) throw new Error('Invalid dispute status.');
  sh.getRange(row,7,1,2).setValues([[status,String(response || '').trim()]]);
  audit_(session.name, 'UPDATE DISPUTE', sh.getRange(row,2).getDisplayValue(), sh.getRange(row,4).getDisplayValue(), '', status, 'NS updated roster dispute');
  return {ok:true};
}

function login(loginName, pin) {
  loginName = String(loginName || '').trim();
  pin = String(pin || '').trim();
  if (!loginName || !/^\d{6}$/.test(pin)) throw new Error('Select your name and enter your 6-digit PIN.');
  const sheet = SpreadsheetApp.getActive().getSheetByName(CFG.ACCESS_SHEET);
  if (!sheet || sheet.getLastRow() < 2) throw new Error('App access is not configured. Ask the administrator.');
  const rows = sheet.getRange(2, 1, sheet.getLastRow() - 1, 6).getValues();
  let found = null;
  rows.forEach((r, i) => {
    if (String(r[0]) === loginName && r[4] === true) found = {row: i + 2, values: r};
  });
  if (!found) {
    throw new Error('NS login not found or access is inactive.');
  }
  const [name, role, salt, hash, active, nurseMasterRow] = found.values;
  if (hashPin_(pin, salt) !== hash) {
    throw new Error('Incorrect NS PIN. Please try again.');
  }
  const token = Utilities.getUuid() + Utilities.getUuid();
  const session = {name: name, role: role, nurseMasterRow: nurseMasterRow || null, accessRow: found.row};
  CacheService.getScriptCache().put('sess_' + token, JSON.stringify(session), CFG.SESSION_SECONDS);
  return {token: token, user: {name: name, role: role}, expiresIn: CFG.SESSION_SECONDS};
}

function logout(token) {
  if (token) CacheService.getScriptCache().remove('sess_' + token);
  return true;
}

function getMyRoster(token, monthKey) {
  const session = requireSession_(token);
  if (session.role !== 'NURSE') throw new Error('This view is for nurse accounts.');
  const nurse = getNurses_().find(n => n.masterRow === Number(session.nurseMasterRow));
  if (!nurse) throw new Error('Nurse record not found. Contact the NS.');
  return buildRosterPayload_(nurse, monthKey, false);
}

function getTeamRoster(token, monthKey, area) {
  const session = requireSession_(token);
  const nurses = getNurses_();
  let selected;
  if (session.role === 'ADMIN') {
    selected = nurses.filter(n => !area || area === 'ALL' || n.area === area);
  } else if (session.role === 'NURSE') {
    const me = nurses.find(n => n.masterRow === Number(session.nurseMasterRow));
    if (!me) throw new Error('Nurse record not found.');
    selected = nurses.filter(n => n.area === me.area);
  } else {
    throw new Error('Not authorised.');
  }
  return {
    month: getMonthInfo_(monthKey),
    area: area || 'ALL',
    nurses: buildRosters_(selected, monthKey)
  };
}

function getAdminData(token, monthKey) {
  const session = requireSession_(token);
  requireAdmin_(session);
  const nurses = getNurses_();
  const team = getTeamRoster(token, monthKey || '', 'ALL');
  const areas = [...new Set(nurses.map(n => n.area).filter(Boolean))].sort();
  const summary = {nurses: nurses.length, areas: areas.length, assigned: 0, blank: 0};
  team.nurses.forEach(n => n.duties.forEach(d => d.code ? summary.assigned++ : summary.blank++));
  return {team: team, areas: areas, summary: summary, access: getAccessSummary_()};
}

function saveDuty(token, nurseName, dateISO, code) {
  const session = requireSession_(token);
  requireAdmin_(session);
  nurseName = String(nurseName || '').trim();
  code = String(code || '').trim().toUpperCase();
  if (!CFG.DUTY_CODES.includes(code)) throw new Error('Invalid duty code.');
  const date = parseISODate_(dateISO);
  const nurse = getNurses_().find(n => n.name === nurseName);
  if (!nurse) throw new Error('Nurse not found.');
  const roster = SpreadsheetApp.getActive().getSheetByName(CFG.ROSTER_SHEET);
  const row = findRosterRow_(roster, nurse.name);
  const col = findDateColumn_(roster, date);
  if (!row || !col) throw new Error('The selected date is outside the active roster month.');
  const cell = roster.getRange(row, col);
  const oldCode = String(cell.getDisplayValue() || '');
  cell.setValue(code);
  SpreadsheetApp.flush();
  audit_(session.name, 'UPDATE DUTY', nurse.name, date, oldCode, code, 'Updated through web app');
  return {ok: true, oldCode: oldCode, newCode: code};
}

function publishRoster(token, monthKey) {
  const session = requireSession_(token);
  requireAdmin_(session);
  const info = getMonthInfo_(monthKey);
  const props = PropertiesService.getScriptProperties();
  props.setProperty('CCH_PUBLISHED_' + info.key, new Date().toISOString());
  audit_(session.name, 'PUBLISH ROSTER', '', '', '', '', 'Published roster for ' + info.label);
  return {ok: true, publishedAt: new Date().toISOString()};
}

function setNursePin(token, nurseName, pin, active) {
  const session = requireSession_(token);
  requireAdmin_(session);
  nurseName = String(nurseName || '').trim();
  pin = String(pin || '').trim();
  if (!/^\d{6}$/.test(pin)) throw new Error('PIN must contain exactly 6 digits.');
  const nurse = getNurses_().find(n => n.name === nurseName);
  if (!nurse) throw new Error('Nurse not found.');
  const sheet = SpreadsheetApp.getActive().getSheetByName(CFG.ACCESS_SHEET);
  const values = sheet.getDataRange().getValues();
  const salt = Utilities.getUuid();
  const record = [nurse.name, 'NURSE', salt, hashPin_(pin, salt), active !== false, nurse.masterRow];
  let row = -1;
  for (let i = 1; i < values.length; i++) if (String(values[i][0]) === nurse.name) row = i + 1;
  if (row < 0) row = Math.max(2, sheet.getLastRow() + 1);
  sheet.getRange(row, 1, 1, 6).setValues([record]);
  audit_(session.name, 'SET / RESET PIN', nurse.name, '', '', '', 'Nurse PIN reset; active=' + (active !== false));
  return {ok: true};
}

function setNurseActive(token, nurseName, active) {
  const session = requireSession_(token);
  requireAdmin_(session);
  const sheet = SpreadsheetApp.getActive().getSheetByName(CFG.ACCESS_SHEET);
  const values = sheet.getDataRange().getValues();
  for (let i = 1; i < values.length; i++) {
    if (String(values[i][0]) === nurseName && values[i][1] === 'NURSE') {
      sheet.getRange(i + 1, 5).setValue(active === true);
      audit_(session.name, 'CHANGE ACCESS', nurseName, '', '', '', 'Active=' + (active === true));
      return {ok: true};
    }
  }
  throw new Error('No app login exists for this nurse.');
}

function getNurseAccess(token) {
  requireAdmin_(requireSession_(token));
  return getAccessSummary_();
}

function getAudit(token, limit) {
  const session = requireSession_(token);
  requireAdmin_(session);
  const sheet = SpreadsheetApp.getActive().getSheetByName(CFG.AUDIT_SHEET);
  if (!sheet || sheet.getLastRow() < 2) return [];
  const n = Math.min(Number(limit) || 50, 200);
  const start = Math.max(2, sheet.getLastRow() - n + 1);
  return sheet.getRange(start, 1, sheet.getLastRow() - start + 1, 8).getDisplayValues().reverse();
}


/**
 * JSON API bridge used by the Netlify-hosted frontend.
 * The Netlify Function calls this server-to-server, avoiding browser CORS issues.
 * Do not replace this with a generic eval / arbitrary function dispatcher.
 */
function doPost(e) {
  try {
    const body = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    const action = String(body.action || '');
    const args = Array.isArray(body.args) ? body.args : [];
    const allowed = {
      getBootstrap: () => getBootstrap(),
      getPublicRoster: () => getPublicRoster(args[0]),
      submitDispute: () => submitDispute(args[0], args[1], args[2], args[3]),
      login: () => login(args[0], args[1]),
      logout: () => logout(args[0]),
      getMyRoster: () => getMyRoster(args[0], args[1]),
      getTeamRoster: () => getTeamRoster(args[0], args[1], args[2]),
      getAdminData: () => getAdminData(args[0], args[1]),
      saveDuty: () => saveDuty(args[0], args[1], args[2], args[3]),
      publishRoster: () => publishRoster(args[0], args[1]),
      setNursePin: () => setNursePin(args[0], args[1], args[2], args[3]),
      setNurseActive: () => setNurseActive(args[0], args[1], args[2]),
      getNurseAccess: () => getNurseAccess(args[0]),
      getAudit: () => getAudit(args[0], args[1]),
      getDisputes: () => getDisputes(args[0]),
      updateDispute: () => updateDispute(args[0], args[1], args[2], args[3])
    };
    if (!Object.prototype.hasOwnProperty.call(allowed, action)) {
      throw new Error('Unknown or unavailable API action.');
    }
    const result = allowed[action]();
    return ContentService.createTextOutput(JSON.stringify({result: result}))
      .setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService.createTextOutput(JSON.stringify({
      error: err && err.message ? err.message : String(err)
    })).setMimeType(ContentService.MimeType.JSON);
  }
}

/* ------------------------- Internal helpers ------------------------- */

function ensureSheet_(ss, name, headers) {
  let sh = ss.getSheetByName(name);
  if (!sh) sh = ss.insertSheet(name);
  if (sh.getLastRow() === 0) sh.getRange(1, 1, 1, headers.length).setValues([headers]);
  return sh;
}

function getNurses_() {
  const sh = SpreadsheetApp.getActive().getSheetByName(CFG.NURSES_SHEET);
  const last = sh.getLastRow();
  if (last < CFG.NURSES_FIRST_ROW) return [];
  const vals = sh.getRange(CFG.NURSES_FIRST_ROW, 1, last - CFG.NURSES_FIRST_ROW + 1, 5).getDisplayValues();
  return vals.map((r, i) => ({
    number: r[0], name: String(r[1] || '').trim(), area: String(r[3] || '').trim(),
    group: String(r[4] || '').trim(), masterRow: CFG.NURSES_FIRST_ROW + i
  })).filter(n => n.name);
}

function getMonthInfo_(monthKey) {
  const sh = SpreadsheetApp.getActive().getSheetByName(CFG.ROSTER_SHEET);
  const dateValues = sh.getRange(CFG.DATE_HEADER_ROW, CFG.ROSTER_FIRST_DAY_COL, 1, 31).getValues()[0];
  let valid = dateValues.filter(d => d instanceof Date && !isNaN(d.getTime()));
  if (!valid.length) {
    const policy = SpreadsheetApp.getActive().getSheetByName('Policy');
    const fallback = policy ? policy.getRange('B5').getValue() : new Date();
    const first = new Date(fallback.getFullYear(), fallback.getMonth(), 1);
    const days = new Date(first.getFullYear(), first.getMonth() + 1, 0).getDate();
    valid = Array.from({length: days}, (_, i) => new Date(first.getFullYear(), first.getMonth(), i + 1));
  }
  const firstDate = valid[0];
  const key = Utilities.formatDate(firstDate, Session.getScriptTimeZone(), 'yyyy-MM');
  if (monthKey && monthKey !== key) {
    throw new Error('This workbook currently contains ' + Utilities.formatDate(firstDate, Session.getScriptTimeZone(), 'MMMM yyyy') + '. Change the month in the Policy sheet to view another month.');
  }
  return {
    key: key,
    label: Utilities.formatDate(firstDate, Session.getScriptTimeZone(), 'MMMM yyyy'),
    year: firstDate.getFullYear(),
    month: firstDate.getMonth(),
    days: valid.map(d => ({
      iso: Utilities.formatDate(d, Session.getScriptTimeZone(), 'yyyy-MM-dd'),
      day: d.getDate(),
      weekday: Utilities.formatDate(d, Session.getScriptTimeZone(), 'EEE')
    }))
  };
}

/** Reads the Roster sheet ONCE and builds payloads for many nurses (replaces 1 read per nurse). */
function buildRosters_(nurses, monthKey) {
  const sh = SpreadsheetApp.getActive().getSheetByName(CFG.ROSTER_SHEET);
  const info = getMonthInfo_(monthKey);
  const last = sh.getLastRow();
  if (last < CFG.ROSTER_FIRST_ROW) return [];
  const rows = last - CFG.ROSTER_FIRST_ROW + 1;
  const names = sh.getRange(CFG.ROSTER_FIRST_ROW, CFG.ROSTER_NAME_COL, rows, 1).getDisplayValues();
  const grid = sh.getRange(CFG.ROSTER_FIRST_ROW, CFG.ROSTER_PREV_COL, rows, 1 + info.days.length).getDisplayValues();
  const index = {};
  names.forEach((r, i) => { const k = String(r[0]).trim(); if (k && !(k in index)) index[k] = i; });
  const out = [];
  nurses.forEach(n => {
    const i = index[n.name];
    if (i === undefined) return;
    const line = grid[i];
    out.push({
      name: n.name, area: n.area, group: n.group,
      previous: String(line[0] || ''),
      duties: info.days.map((d, j) => ({iso: d.iso, day: d.day, weekday: d.weekday, code: String(line[j + 1] || '').trim()}))
    });
  });
  return out;
}

function buildRosterPayload_(nurse, monthKey, includeName) {
  const sh = SpreadsheetApp.getActive().getSheetByName(CFG.ROSTER_SHEET);
  const info = getMonthInfo_(monthKey);
  const row = findRosterRow_(sh, nurse.name);
  if (!row) throw new Error('Could not find ' + nurse.name + ' on the Roster sheet.');
  const previous = String(sh.getRange(row, CFG.ROSTER_PREV_COL).getDisplayValue() || '');
  const raw = sh.getRange(row, CFG.ROSTER_FIRST_DAY_COL, 1, info.days.length).getDisplayValues()[0];
  return {
    name: includeName ? nurse.name : nurse.name,
    area: nurse.area,
    group: nurse.group,
    previous: previous,
    month: info,
    duties: info.days.map((d, i) => ({...d, code: String(raw[i] || '').trim()}))
  };
}

function findRosterRow_(sh, name) {
  const last = sh.getLastRow();
  if (last < CFG.ROSTER_FIRST_ROW) return null;
  const names = sh.getRange(CFG.ROSTER_FIRST_ROW, CFG.ROSTER_NAME_COL, last - CFG.ROSTER_FIRST_ROW + 1, 1).getDisplayValues();
  const idx = names.findIndex(r => String(r[0]).trim() === name);
  return idx < 0 ? null : CFG.ROSTER_FIRST_ROW + idx;
}

function findDateColumn_(sh, date) {
  const info = getMonthInfo_('');
  const key = Utilities.formatDate(date, Session.getScriptTimeZone(), 'yyyy-MM-dd');
  const idx = info.days.findIndex(d => d.iso === key);
  return idx < 0 ? null : CFG.ROSTER_FIRST_DAY_COL + idx;
}

function parseISODate_(iso) {
  const m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(String(iso || ''));
  if (!m) throw new Error('Invalid date.');
  return new Date(Number(m[1]), Number(m[2]) - 1, Number(m[3]));
}

function requireSession_(token) {
  if (!token) throw new Error('Please log in again.');
  const raw = CacheService.getScriptCache().get('sess_' + token);
  if (!raw) throw new Error('Your session has expired. Please log in again.');
  return JSON.parse(raw);
}

function requireAdmin_(session) {
  if (!session || session.role !== 'ADMIN') throw new Error('NS administrator access is required.');
}

function hashPin_(pin, salt) {
  const bytes = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, String(salt) + ':' + String(pin), Utilities.Charset.UTF_8);
  return bytes.map(b => ('0' + ((b + 256) % 256).toString(16)).slice(-2)).join('');
}

function getAccessSummary_() {
  const sh = SpreadsheetApp.getActive().getSheetByName(CFG.ACCESS_SHEET);
  if (!sh || sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, 6).getValues().map(r => ({
    name: r[0], role: r[1], active: r[4] === true, nurseMasterRow: r[5] || ''
  }));
}

function audit_(actor, action, nurse, date, oldDuty, newDuty, details) {
  const sh = SpreadsheetApp.getActive().getSheetByName(CFG.AUDIT_SHEET);
  if (!sh) return;
  sh.appendRow([new Date(), actor, action, nurse || '', date || '', oldDuty || '', newDuty || '', details || '']);
}
