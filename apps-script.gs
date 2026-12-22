/**
 * Arcade CFP sign-up — backend for the "Open CFPs to sign up for" Google Sheet.
 *
 * Setup (one time, ~2 minutes):
 *  1. Open the Sheet "Open CFPs to sign up for". Extensions → Apps Script.
 *     Replace Code.gs with this file. Save.
 *  2. Deploy → New deployment → type "Web app".
 *       Execute as: Me    Who has access: Anyone
 *     Authorize, then copy the Web app URL (ends in /exec).
 *  3. Paste that URL into SCRIPT_URL at the top of index.html.
 *
 * GET  → the open conferences (columns A, E, F, G, H, J, M, N of "Open CFPs") plus who has signed up.
 * POST → appends one row to "Submissions": Conference | Speaker | Talk title | Status | Abstract link.
 *        The Speakers / Talks submitted columns on "Open CFPs" fill in from there as before.
 *
 * After editing this script, use Deploy → Manage deployments → Edit → Version: New version,
 * so the /exec URL stays the same.
 */

const CFP_SHEET = 'Open CFPs';
const SUBMISSIONS_SHEET = 'Submissions';

// Conferences hidden from the site (were rows 3–5 on 2026-12-02). Matched by name so re-sorting the Sheet is safe.
const EXCLUDE = [
  'AI Summit North America (formerly AI Agent & Copilot Summit)',
  'AI Context NY (ContainerDays)',
  'DevOpsCon & MLCon / AI Engineering Summit',
];

function doGet() {
  return json({ ok: true, conferences: conferences(), signups: signups() });
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const data = JSON.parse(e.postData.contents || '{}');
    if (data.website) return json({ ok: true }); // honeypot
    const conference = String(data.conference || '').trim();
    const name = clean(data.name, 120);
    const talk = clean(data.talk, 300);
    if (!conference || !name) return json({ ok: false, error: 'missing' });
    if (!conferences().some(c => c.conference === conference)) return json({ ok: false, error: 'unknown conference' });
    const dupe = signups().some(s => s.conference === conference && s.speaker.toLowerCase() === name.toLowerCase());
    if (!dupe) SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SUBMISSIONS_SHEET).appendRow([conference, name, talk, '', '']);
    return json({ ok: true, signups: signups() });
  } catch (err) {
    return json({ ok: false, error: String(err) });
  } finally {
    lock.releaseLock();
  }
}

// Rows under the "Conference" header on Open CFPs, using the Sheet's displayed text for dates.
function conferences() {
  const rows = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(CFP_SHEET).getDataRange().getDisplayValues();
  const h = rows.findIndex(r => r[0].trim() === 'Conference');
  return rows.slice(h + 1)
    .filter(r => r[0].trim() && !EXCLUDE.includes(r[0].trim()))
    .map(r => ({
      conference: r[0].trim(), // A
      reputation: r[4],        // E
      where: r[5],             // F
      starts: r[6],            // G
      closes: r[7],            // H
      pitch: r[9],             // J
      sponsoring: r[12],       // M
      worth: r[13],            // N
    }));
}

function signups() {
  const rows = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SUBMISSIONS_SHEET).getDataRange().getDisplayValues();
  const h = rows.findIndex(r => r[0].trim() === 'Conference');
  return rows.slice(h + 1)
    .filter(r => r[0].trim() && r[1].trim())
    .map(r => ({ conference: r[0].trim(), speaker: r[1].replace(/^'/, '').trim() }));
}

// Cap length, and stop entries like "=IMPORTXML(...)" from running as formulas.
function clean(v, max) {
  const s = String(v == null ? '' : v).trim().slice(0, max);
  return /^[=+\-@]/.test(s) ? "'" + s : s;
}

function json(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
