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
 * Data is stored as JSON in cell A1 of the first sheet (not the "History" sheet):
 *   { teams: [{id, name, players: [p1, p2]}], matches: { "<idA>_<idB>" | sf1 | sf2 | final: {...} },
 *     ko: 'final' | 'semi', next, updated }
 *   match: { a, b, boards, sa, sb, started, table }
 *   boards: [{ w: 'a'|'b' (board winner), c: 0-9 (opponent coins left), q: 'w'|'l' (red/queen covered by winner/loser) }]
 *   sa/sb are always recomputed from boards on the server. started: time the organizer pressed "Game start".
 *   table: the carrom table (1-MAX_TABLES) the game is played on, optional.
 *   A match exists only once started; boards can only be added to a started, unfinished game.
 * Every team plays every other team once (round robin). Then either 1st vs 2nd in the final (ko 'final'),
 * or semi-finals 1st v 4th and 2nd v 3rd, then the final (ko 'semi', needs 4+ teams).
 *
 * Backups: before every change, the previous JSON is appended to the "History" sheet
 * (time, action, json). The last MAX_BACKUPS are kept; the organizer can restore any of them.
 *
 * Anyone can read the scores (GET). Only requests carrying ADMIN_USER + ADMIN_PASSWORD can change them (POST).
 */

const MIN_TEAMS = 2;
const MAX_TEAMS = 20;
const MAX_TABLES = 12;
const MAX_BACKUPS = 300;
const HIST = 'History';
const KO_IDS = ['sf1', 'sf2', 'final'];
const OLD_FIX = [[0, 1], [2, 3], [0, 2], [1, 3], [0, 3], [1, 2]];

function empty_() {
  return {
    teams: [{ id: 't1', name: 'Team A', players: [] }, { id: 't2', name: 'Team B', players: [] },
            { id: 't3', name: 'Team C', players: [] }, { id: 't4', name: 'Team D', players: [] }],
    matches: {}, ko: 'final', next: 5, updated: 0
  };
}

function key_(a, b) { return [a, b].sort().join('_'); }

function players_(p) {
  return Array.isArray(p) ? p.slice(0, 2).map(function (x) { return String(x == null ? '' : x).trim().slice(0, 30); }) : [];
}

/* Accepts the current format, and converts the old fixed 4-team format. */
function norm_(d) {
  if (!d || typeof d !== 'object') return empty_();
  const ko = d.ko === 'semi' ? 'semi' : 'final';
  if (Array.isArray(d.teams) && d.teams.length) {
    return {
      teams: d.teams.map(function (t) { return { id: String(t.id), name: String(t.name), players: players_(t.players) }; }),
      matches: d.matches && typeof d.matches === 'object' ? d.matches : {},
      ko: ko,
      next: Number(d.next) || d.teams.length + 1,
      updated: Number(d.updated) || 0
    };
  }
  const names = Array.isArray(d.names) ? d.names : empty_().teams.map(function (t) { return t.name; });
  const teams = names.map(function (n, i) { return { id: 't' + (i + 1), name: String(n), players: [] }; });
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
  return { teams: teams, matches: matches, ko: 'final', next: teams.length + 1, updated: Number(d.updated) || 0 };
}

/* The data sheet: the first sheet that is not the History sheet. */
function cell_() {
  const sheets = SpreadsheetApp.getActiveSpreadsheet().getSheets();
  const s = sheets.filter(function (x) { return x.getName() !== HIST; })[0] || sheets[0];
  return s.getRange('A1');
}

function parse_(raw) {
  if (!raw) return empty_();
  try { return norm_(JSON.parse(raw)); } catch (e) { return empty_(); }
}

function read_() { return parse_(cell_().getValue()); }

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

function history_(create) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  return ss.getSheetByName(HIST) || (create ? ss.insertSheet(HIST, ss.getSheets().length) : null);
}

/* Keeps the state from before a change, so it can be restored later. */
function backup_(raw, label) {
  if (!raw) return;
  const h = history_(true);
  h.appendRow([Date.now(), label, String(raw)]);
  const extra = h.getLastRow() - MAX_BACKUPS;
  if (extra > 0) h.deleteRows(1, extra);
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

/* null when no table was picked; otherwise a whole number 1-MAX_TABLES. */
function table_(v) {
  if (v === null || v === undefined || v === '') return null;
  const t = Number(v);
  if (!Number.isInteger(t) || t < 1 || t > MAX_TABLES) throw new Error('Table 1-' + MAX_TABLES + ' er moddhe hote hobe.');
  return t;
}

/* Two running games can't share one table. */
function tableFree_(data, t, self) {
  if (t === null) return;
  Object.keys(data.matches).forEach(function (k) {
    const m = data.matches[k];
    if (k !== self && m && m.table === t && !isOver_(m)) throw new Error('Table ' + t + ' e already ekta game cholche.');
  });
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
    const raw = cell_().getValue();
    let data = parse_(raw);
    const ids = data.teams.map(function (t) { return t.id; });
    const has = function (id) { return ids.indexOf(id) >= 0; };
    const validMatch = function (id, a, b) {
      if (!has(a) || !has(b) || a === b) throw new Error('Unknown teams');
      if (KO_IDS.indexOf(id) >= 0) {
        if (id !== 'final' && data.ko !== 'semi') throw new Error('Semi-final format chalu nei.');
      } else if (id !== key_(a, b)) throw new Error('Unknown match');
    };

    if (req.action === 'check') {
      return json_({ ok: true, data: data });

    } else if (req.action === 'listBackups') {
      const h = history_(false), last = h ? h.getLastRow() : 0;
      if (!last) return json_({ ok: true, backups: [] });
      const n = Math.min(30, last);
      const rows = h.getRange(last - n + 1, 1, n, 3).getValues().reverse();
      return json_({
        ok: true,
        backups: rows.map(function (r) {
          const d = parse_(r[2]);
          return { t: Number(r[0]), action: String(r[1]), teams: d.teams.length, games: Object.keys(d.matches).length };
        })
      });

    } else if (req.action === 'restore') {
      const h = history_(false), last = h ? h.getLastRow() : 0;
      const t = Number(req.t);
      if (!last || !t) throw new Error('Backup pawa jay ni.');
      const times = h.getRange(1, 1, last, 1).getValues();
      let row = 0;
      for (let i = times.length - 1; i >= 0; i--) if (Number(times[i][0]) === t) { row = i + 1; break; }
      if (!row) throw new Error('Backup pawa jay ni. List ta abar kholo.');
      data = parse_(h.getRange(row, 3).getValue());

    } else if (req.action === 'startGame') {
      const a = String(req.a), b = String(req.b), id = String(req.id);
      validMatch(id, a, b);
      if (data.matches[id]) throw new Error('Ei game already shuru hoyeche.');
      const t = table_(req.table);
      tableFree_(data, t, id);
      const m = { a: a, b: b, boards: [], sa: 0, sb: 0, started: Date.now() };
      if (t !== null) m.table = t;
      data.matches[id] = m;

    } else if (req.action === 'setTable') {
      const id = String(req.id), m = data.matches[id];
      if (!m || isOver_(m)) throw new Error('Shudhu cholche emon game er table bodlano jay.');
      const t = table_(req.table);
      tableFree_(data, t, id);
      if (t === null) delete m.table; else m.table = t;

    } else if (req.action === 'addBoard') {
      const a = String(req.a), b = String(req.b), id = String(req.id);
      validMatch(id, a, b);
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

    } else if (req.action === 'setFormat') {
      const ko = req.ko === 'semi' ? 'semi' : 'final';
      if (ko === 'semi' && data.teams.length < 4) throw new Error('Semi-final er jonno kompokkhe 4 ta team lagbe.');
      if (ko !== data.ko) KO_IDS.forEach(function (k) { delete data.matches[k]; });
      data.ko = ko;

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
        return { id: id, name: String((t && t.name) || '').trim().slice(0, 30) || freeName(), players: players_(t && t.players) };
      });
      // drop results of removed teams
      Object.keys(data.matches).forEach(function (k) {
        const m = data.matches[k];
        if (!seen[m.a] || !seen[m.b]) delete data.matches[k];
      });
      if (teams.length < 4 && data.ko === 'semi') {
        data.ko = 'final';
        KO_IDS.forEach(function (k) { delete data.matches[k]; });
      }
      data.teams = teams;

    } else if (req.action === 'reset') {
      if (req.keepTeams) data.matches = {};
      else data = empty_();

    } else {
      throw new Error('Unknown action');
    }

    backup_(raw, req.id ? req.action + ':' + req.id : String(req.action));
    data.updated = Date.now();
    cell_().setValue(JSON.stringify(data));
    return json_({ ok: true, data: data });
  } catch (err) {
    return json_({ ok: false, error: String(err.message || err) });
  } finally {
    lock.releaseLock();
  }
}
