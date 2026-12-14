/**
 * Carrom Cup score backend (Google Apps Script, bound to a Google Sheet).
 *
 * Setup:
 *  1. Create a Google Sheet, then Extensions > Apps Script. Paste this file as Code.gs.
 *  2. Project Settings (gear icon) > Script Properties > Add property:
 *       ADMIN_PASSWORD = <the organizer password>
 *       ADMIN_USER     = <the organizer username>   (optional, default "organizer")
 *  3. Deploy > New deployment > type "Web app"
 *       Execute as: Me      Who has access: Anyone
 *     Copy the Web app URL (ends in /exec) into API_URL in index.html.
 *
 * Data is stored as JSON in cell A1 of the first sheet.
 * Anyone can read the scores (GET). Only requests carrying ADMIN_USER + ADMIN_PASSWORD can change them (POST).
 */

const MATCH_IDS = ['m1', 'm2', 'm3', 'm4', 'm5', 'm6', 'final'];
const EMPTY = { names: ['Team A', 'Team B', 'Team C', 'Team D'], matches: {}, updated: 0 };

function cell_() {
  return SpreadsheetApp.getActiveSpreadsheet().getSheets()[0].getRange('A1');
}

function read_() {
  const raw = cell_().getValue();
  if (!raw) return JSON.parse(JSON.stringify(EMPTY));
  try { return JSON.parse(raw); } catch (e) { return JSON.parse(JSON.stringify(EMPTY)); }
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

function score_(v) {
  const n = Number(v);
  if (!Number.isInteger(n) || n < 0 || n > 999) throw new Error('Score must be a whole number 0-999');
  return n;
}

function doGet() {
  return json_(read_());
}

function doPost(e) {
  let req;
  try { req = JSON.parse(e.postData.contents); } catch (err) { return json_({ ok: false, error: 'bad_request' }); }

  const props = PropertiesService.getScriptProperties();
  const pass = props.getProperty('ADMIN_PASSWORD');
  const user = (props.getProperty('ADMIN_USER') || 'organizer').toLowerCase();
  if (!pass) return json_({ ok: false, error: 'ADMIN_PASSWORD is not set in Script Properties' });
  if (String(req.username || '').toLowerCase() !== user || req.password !== pass) {
    Utilities.sleep(1000); // slow down password guessing
    return json_({ ok: false, error: 'wrong_password' });
  }

  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const data = read_();
    if (req.action === 'check') {
      // password check only
    } else if (req.action === 'setMatch') {
      if (MATCH_IDS.indexOf(req.id) < 0) throw new Error('Unknown match');
      const doc = { sa: score_(req.sa), sb: score_(req.sb) };
      if (req.id === 'final') {
        const a = Number(req.a), b = Number(req.b);
        if ([a, b].some(function (t) { return !Number.isInteger(t) || t < 0 || t > 3; }) || a === b) throw new Error('Bad final teams');
        doc.a = a; doc.b = b;
      }
      data.matches[req.id] = doc;
    } else if (req.action === 'clearMatch') {
      if (MATCH_IDS.indexOf(req.id) < 0) throw new Error('Unknown match');
      delete data.matches[req.id];
    } else if (req.action === 'setNames') {
      if (!Array.isArray(req.names) || req.names.length !== 4) throw new Error('Need 4 names');
      data.names = req.names.map(function (n) { return String(n).trim().slice(0, 30) || 'Team'; });
    } else {
      throw new Error('Unknown action');
    }
    if (req.action !== 'check') {
      data.updated = Date.now();
      cell_().setValue(JSON.stringify(data));
    }
    return json_({ ok: true, data: data });
  } catch (err) {
    return json_({ ok: false, error: String(err.message || err) });
  } finally {
    lock.releaseLock();
  }
}
