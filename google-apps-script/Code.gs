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
 *     After changing this code: Deploy > Manage deployments > Edit > Version: New version > Deploy.
 *
 * Data is stored as JSON in cell A1 of the first sheet:
 *   { teams: [{id, name}], matches: { "<idA>_<idB>": {a, b, boards, sa, sb}, final: {...} }, next, updated }
 *   boards: [{ w: 'a'|'b' (board winner), c: 0-9 (opponent coins left), q: 'w'|'l' (red/queen covered by winner/loser) }]
 *   sa/sb are always recomputed from boards on the server. started: time the organizer pressed "Game start".
 *   A match exists only once started; boards can only be added to a started, unfinished game.
 * Every team plays every other team once (round robin), then 1st vs 2nd in the final.
 * Anyone can read the scores (GET). Only requests carrying ADMIN_USER + ADMIN_PASSWORD can change them (POST).
 */

const MIN_TEAMS = 2;
const MAX_TEAMS = 20;
const OLD_FIX = [[0, 1], [2, 3], [0, 2], [1, 3], [0, 3], [1, 2]];

function empty_() {
  return {
    teams: [{ id: 't1', name: 'Team A' }, { id: 't2', name: 'Team B' }, { id: 't3', name: 'Team C' }, { id: 't4', name: 'Team D' }],
    matches: {}, next: 5, updated: 0
  };
}

function key_(a, b) { return [a, b].sort().join('_'); }

/* Accepts the current format, and converts the old fixed 4-team format. */
function norm_(d) {
  if (!d || typeof d !== 'object') return empty_();
  if (Array.isArray(d.teams) && d.teams.length) {
    return {
      teams: d.teams.map(function (t) { return { id: String(t.id), name: String(t.name) }; }),
      matches: d.matches && typeof d.matches === 'object' ? d.matches : {},
      next: Number(d.next) || d.teams.length + 1,
      updated: Number(d.updated) || 0
    };
  }
  const names = Array.isArray(d.names) ? d.names : empty_().teams.map(function (t) { return t.name; });
  const teams = names.map(function (n, i) { return { id: 't' + (i + 1), name: String(n) }; });
  const om = d.matches || {}, matches = {};
  OLD_FIX.forEach(function (p, k) {
    const r = om['m' + (k + 1)];
    if (r && teams[p[0]] && teams[p[1]]) {
      const a = teams[p[0]].id, b = teams[p[1]].id;
      matches[key_(a, b)] = { a: a, b: b, sa: r.sa, sb: r.sb };
    }
  });
  const f = om.final;
  if (f && teams[f.a] && teams[f.b]) matches.final = { a: teams[f.a].id, b: teams[f.b].id, sa: f.sa, sb: f.sb };
  return { teams: teams, matches: matches, next: teams.length + 1, updated: Number(d.updated) || 0 };
}

function cell_() {
  return SpreadsheetApp.getActiveSpreadsheet().getSheets()[0].getRange('A1');
}

function read_() {
  const raw = cell_().getValue();
  if (!raw) return empty_();
  try { return norm_(JSON.parse(raw)); } catch (e) { return empty_(); }
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

/* Game rules: first to TARGET wins the game. Each board, the winner scores
   1 point per coin the opponent still has on the board (0-COINS),
   plus QUEEN if the winner covered the red (queen) (nothing if the opponent covered it). */
const TARGET = 29;
const QUEEN = 5;
const COINS = 9;
const MAX_BOARDS = 60;

function boardPts_(x) { return x.c + (x.q === 'w' ? QUEEN : 0); }

function totals_(m) {
  let sa = 0, sb = 0;
  m.boards.forEach(function (x) { if (x.w === 'a') sa += boardPts_(x); else sb += boardPts_(x); });
  m.sa = sa; m.sb = sb;
  return m;
}

function isOver_(m) { return !!m && Math.max(Number(m.sa) || 0, Number(m.sb) || 0) >= TARGET; }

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
    let data = read_();
    const ids = data.teams.map(function (t) { return t.id; });
    const has = function (id) { return ids.indexOf(id) >= 0; };

    if (req.action === 'check') {
      return json_({ ok: true, data: data });

    } else if (req.action === 'startGame') {
      const a = String(req.a), b = String(req.b), id = String(req.id);
      if (!has(a) || !has(b) || a === b) throw new Error('Unknown teams');
      if (id !== 'final' && id !== key_(a, b)) throw new Error('Unknown match');
      if (data.matches[id]) throw new Error('Ei game already shuru hoyeche.');
      data.matches[id] = { a: a, b: b, boards: [], sa: 0, sb: 0, started: Date.now() };

    } else if (req.action === 'addBoard') {
      const a = String(req.a), b = String(req.b), id = String(req.id);
      if (!has(a) || !has(b) || a === b) throw new Error('Unknown teams');
      if (id !== 'final' && id !== key_(a, b)) throw new Error('Unknown match');
      const m = data.matches[id];
      if (!m) throw new Error('Age game start koro.');
      if (!Array.isArray(m.boards)) throw new Error('Ei match e purono total ache. Age match muche felo.');
      if (m.a !== a || m.b !== b) throw new Error('Match er team mile na. Page reload koro.');
      if (isOver_(m)) throw new Error('Ei game already shesh (' + TARGET + ').');
      const w = req.w, q = req.q, c = Number(req.c);
      if (w !== 'a' && w !== 'b') throw new Error('Kon team board jitlo seta dao.');
      if (!Number.isInteger(c) || c < 0 || c > COINS) throw new Error('Opponent er baki coin 0-' + COINS + ' hote hobe.');
      if (q !== 'w' && q !== 'l') throw new Error('Red ke cover korlo seta dao.');
      if (m.boards.length >= MAX_BOARDS) throw new Error('Board er shongkha onek beshi.');
      m.boards.push({ w: w, c: c, q: q });
      data.matches[id] = totals_(m);

    } else if (req.action === 'undoBoard') {
      const id = String(req.id), m = data.matches[id];
      if (!m || !Array.isArray(m.boards) || !m.boards.length) throw new Error('Undo korar moto board nei.');
      m.boards.pop();
      data.matches[id] = totals_(m); // game stays started at 0-0 when the last board is undone

    } else if (req.action === 'clearMatch') {
      delete data.matches[String(req.id)];

    } else if (req.action === 'setTeams') {
      if (!Array.isArray(req.teams) || req.teams.length < MIN_TEAMS || req.teams.length > MAX_TEAMS) {
        throw new Error('Need ' + MIN_TEAMS + '-' + MAX_TEAMS + ' teams');
      }
      const seen = {};
      const used = req.teams.map(function (t) { return String((t && t.name) || '').trim().toLowerCase(); });
      const freeName = function () {
        for (let i = 0; i < 26; i++) {
          const n = 'Team ' + String.fromCharCode(65 + i);
          if (used.indexOf(n.toLowerCase()) < 0) { used.push(n.toLowerCase()); return n; }
        }
        return 'Team';
      };
      const teams = req.teams.map(function (t) {
        let id = t && has(String(t.id)) ? String(t.id) : 't' + (data.next++);
        if (seen[id]) throw new Error('Duplicate team');
        seen[id] = true;
        return { id: id, name: String((t && t.name) || '').trim().slice(0, 30) || freeName() };
      });
      // drop results of removed teams
      Object.keys(data.matches).forEach(function (k) {
        const m = data.matches[k];
        if (!seen[m.a] || !seen[m.b]) delete data.matches[k];
      });
      data.teams = teams;

    } else if (req.action === 'reset') {
      if (req.keepTeams) data.matches = {};
      else data = empty_();

    } else {
      throw new Error('Unknown action');
    }

    data.updated = Date.now();
    cell_().setValue(JSON.stringify(data));
    return json_({ ok: true, data: data });
  } catch (err) {
    return json_({ ok: false, error: String(err.message || err) });
  } finally {
    lock.releaseLock();
  }
}
