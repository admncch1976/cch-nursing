// Vercel Serverless Function: server-side proxy from the browser to Google Apps Script.
// Keeps the Apps Script URL private and avoids browser CORS problems.
// Set the environment variable CCH_GAS_URL to the Apps Script Web App URL (ends in /exec).

const ALLOWED = new Set([
  'getBootstrap', 'getMonths', 'getPublicRoster', 'submitDispute', 'login', 'logout',
  'getMyRoster', 'getTeamRoster', 'getAdminData', 'saveDuty', 'publishRoster',
  'setNursePin', 'setNurseActive', 'getNurseAccess', 'getAudit', 'getDisputes', 'updateDispute'
]);
const MAX_BODY = 20000; // bytes
const TIMEOUT_MS = 25000;

function send(res, status, obj) {
  res.status(status).setHeader('Cache-Control', 'no-store').json(obj);
}

module.exports = async function handler(req, res) {
  if (req.method !== 'POST') return send(res, 405, { error: 'POST required' });

  const gasUrl = process.env.CCH_GAS_URL;
  if (!gasUrl) return send(res, 500, { error: 'The CCH_GAS_URL environment variable has not been configured in Vercel.' });

  // Browser sends text/plain JSON, so Vercel may give us a string, Buffer or parsed object.
  let raw = req.body;
  if (Buffer.isBuffer(raw)) raw = raw.toString('utf8');
  else if (raw && typeof raw === 'object') raw = JSON.stringify(raw);
  raw = String(raw || '');
  if (!raw || raw.length > MAX_BODY) return send(res, 400, { error: 'Invalid request size.' });

  let body;
  try { body = JSON.parse(raw); } catch { return send(res, 400, { error: 'Invalid JSON.' }); }
  if (!body || !ALLOWED.has(String(body.action || ''))) return send(res, 400, { error: 'Unknown or unavailable API action.' });

  const ctrl = new AbortController();
  const timer = setTimeout(() => ctrl.abort(), TIMEOUT_MS);
  try {
    const upstream = await fetch(gasUrl, {
      method: 'POST',
      headers: { 'Content-Type': 'text/plain;charset=utf-8' },
      body: JSON.stringify({ action: body.action, args: Array.isArray(body.args) ? body.args : [] }),
      redirect: 'follow',
      signal: ctrl.signal
    });
    const text = await upstream.text();
    let parsed;
    try { parsed = JSON.parse(text); }
    catch { return send(res, 502, { error: 'Apps Script did not return JSON. Check that the Web App is deployed ("Anyone" access) and doPost(e) is saved.' }); }
    return send(res, 200, parsed);
  } catch (err) {
    const msg = err && err.name === 'AbortError' ? 'Apps Script took too long to respond.' : 'Could not reach the Apps Script backend: ' + (err && err.message || err);
    return send(res, 502, { error: msg });
  } finally {
    clearTimeout(timer);
  }
};
