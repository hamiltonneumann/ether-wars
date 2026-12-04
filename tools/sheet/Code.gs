/**
 * Ether Wars · player accounts and match stats
 *
 * Paste this whole file into Extensions > Apps Script on a blank Google Sheet.
 * Run setup() once, then Deploy > New deployment > Web app
 * (Execute as: Me, Who has access: Anyone) and send the web app URL to Claude.
 *
 * Tabs it makes:
 *   Players  one row per account. You can edit the white columns for testing.
 *            The grey ones on the right are filled in by the game; don't edit them.
 *   Matches  one row per game (signed-in players and guests). The row appears when the match starts
 *            (Result "Playing") and is filled in when it ends (Win or Loss). Leaving early marks it
 *            "Abandoned" with the minutes played; rows still "Playing" after 3 hours count as Abandoned too.
 *            Device ID groups the games played on one device, so guests can be told apart.
 *   Summary  totals and charts that update by themselves.
 *
 * Updating from an older version: paste this file over the old one, save, then
 * Deploy > Manage deployments > edit (pencil) > Version: New version > Deploy. The URL stays the same,
 * and the tabs upgrade themselves on the next game.
 */

const VERSION = 2;
const STALE_HOURS = 3;                                          // a "Playing" row older than this is Abandoned
const RANK_NAMES = ['Cadet', 'Ensign', 'Pilot Officer', 'Flight Lieutenant', 'Lieutenant', 'Lt. Commander', 'Commander', 'Wing Commander', 'Captain', 'Group Captain',
  'Commodore', 'Rear Admiral', 'Vice Admiral', 'Admiral', 'Fleet Admiral', 'Void Marshal', 'Star Marshal', 'Grand Marshal', 'Ether Lord', 'Legend'];
const THREATS = ['Easy', 'Medium', 'Hard', 'Brutal'];
const rankXp = r => Math.round(1200 * r + 150 * r * r);       // same curve as the game
const rankOf = xp => { let r = 0; while (r < RANK_NAMES.length - 1 && xp >= rankXp(r + 1)) r++; return r; };

/* Players: columns A..P are yours to edit, Q..W belong to the game */
const P_COLS = ['Username', 'Rank', 'Rank name', 'XP', 'Games', 'Wins', 'Losses', 'Win %', 'Threat unlocked', 'Medals', 'Banner', 'Trail', 'Explosions',
  'Ships destroyed (all time)', 'Resources gathered (all time)', 'Last played',
  'Updated', 'Created', 'Fastest win (s)', 'Data', 'Salt', 'Hash', 'Token'];
const P = Object.fromEntries(P_COLS.map((n, i) => [n, i]));
const P_EDIT = 16;                                              // first game-owned column (Updated)

const M_COLS = ['Date', 'Username', 'Mode', 'Threat', 'Faction', 'Enemies', 'Multiplayer', 'Result', 'Minutes',
  'Ships built', 'Ships lost', 'Ships destroyed', 'Gatherers lost', 'Modules destroyed', 'Pirates destroyed',
  'Research bought', 'Research', 'Turret upgrades', 'Items used', 'Ember gathered', 'Frost gathered', 'Ether gathered', 'Total gathered',
  'Level reached', 'XP earned', 'Medals earned', 'Rank after', 'Version', 'Device ID', 'Match ID'];
const MC = Object.fromEntries(M_COLS.map((n, i) => [n, i]));

function setup() {
  const ss = SpreadsheetApp.getActive();
  const pl = sheet_(ss, 'Players', P_COLS), ma = sheet_(ss, 'Matches', M_COLS);
  pl.getRange(1, P_EDIT + 1, 1, P_COLS.length - P_EDIT).setBackground('#5b5f6e');
  pl.getRange('A2:P').setNumberFormat('@');
  pl.getRange('B2:B').setNumberFormat('0'); pl.getRange('D2:G').setNumberFormat('#,##0'); pl.getRange('H2:H').setNumberFormat('0%');
  pl.getRange('N2:O').setNumberFormat('#,##0'); pl.getRange('P2:R').setNumberFormat('yyyy-mm-dd hh:mm');
  pl.hideColumns(P.Data + 1, 4);                                // Data, Salt, Hash, Token
  pl.setColumnWidth(P.Medals + 1, 260);
  pl.getRange(1, P.Rank + 1).setNote('Edit Rank (1-20) or XP. Change Rank and the game moves XP to the start of that rank.');
  pl.getRange(1, P.Medals + 1).setNote('Medal ids, comma separated (e.g. first_blood, win1). Each medal unlocks its banner.');
  pl.getRange(1, P['Threat unlocked'] + 1).setNote('Easy, Medium, Hard or Brutal');
  ma.getRange('A2:A').setNumberFormat('yyyy-mm-dd hh:mm'); ma.getRange('I2:I').setNumberFormat('0.0');
  ma.hideColumns(MC.Research + 1); ma.hideColumns(MC['Match ID'] + 1);
  ma.getRange(1, MC.Result + 1).setNote('Playing: in progress. Abandoned: the player left before the end (or it was still Playing after ' + STALE_HOURS + ' hours).');
  ma.getRange(1, MC['Device ID'] + 1).setNote('Random ID saved on the device. Guests on the same device share it.');
  summary_(ss);
  PropertiesService.getScriptProperties().setProperty('schema', String(VERSION));
  const first = ss.getSheetByName('Sheet1'); if (first && ss.getSheets().length > 3) ss.deleteSheet(first);
  return 'Ready. Now Deploy > New deployment > Web app.';
}

function sheet_(ss, name, cols) {
  let sh = ss.getSheetByName(name) || ss.insertSheet(name);
  sh.getRange(1, 1, 1, cols.length).setValues([cols]).setFontWeight('bold').setBackground('#1c2340').setFontColor('#ffffff');
  sh.setFrozenRows(1); sh.setFrozenColumns(1);
  return sh;
}

function summary_(ss) {
  const sh = ss.getSheetByName('Summary') || ss.insertSheet('Summary');
  sh.clear(); sh.getCharts().forEach(c => sh.removeChart(c));
  const L = n => { let i = MC[n] + 1, t = ''; while (i > 0) { const m = (i - 1) % 26; t = String.fromCharCode(65 + m) + t; i = (i - m - 1) / 26; } return t; };
  const col = n => `Matches!${L(n)}2:${L(n)}`, R = col('Result'), MIN = col('Minutes');
  const done = (extra = '') => `(COUNTIFS(${R},"Win"${extra})+COUNTIFS(${R},"Loss"${extra}))`;
  const rows = [], bold = [], fmt = [];
  const add = (r, f) => { rows.push(r); if (f) fmt.push([rows.length, f]); return rows.length; };
  bold.push(add(['Overview', '']));
  add(['Players', '=COUNTA(Players!A2:A)']);
  add(['Matches started', `=COUNTA(${col('Date')})`]);
  add(['Matches finished', `=${done()}`]);
  add(['Matches abandoned', `=COUNTIF(${R},"Abandoned")`]);
  add(['Playing now', `=COUNTIF(${R},"Playing")`]);
  add(['Abandon rate', `=IFERROR(COUNTIF(${R},"Abandoned")/(${done()}+COUNTIF(${R},"Abandoned")),0)`], '0%');
  add(['Avg minutes before quitting', `=IFERROR(AVERAGEIF(${R},"Abandoned",${MIN}),0)`], '0.0');
  add(['Matches by guests', `=COUNTIF(${col('Username')},"guest")`]);
  add(['Guest devices', `=IFERROR(COUNTUNIQUE(FILTER(${col('Device ID')},${col('Username')}="guest",${col('Device ID')}<>"")),0)`]);
  add(['Win rate', `=IFERROR(COUNTIF(${R},"Win")/${done()},0)`], '0%');
  add(['Average match (min)', `=IFERROR((SUMIF(${R},"Win",${MIN})+SUMIF(${R},"Loss",${MIN}))/${done()},0)`], '0.0');
  add(['Ships destroyed', `=SUM(${col('Ships destroyed')})`], '#,##0');
  add(['Resources gathered', `=SUM(${col('Total gathered')})`], '#,##0');
  add(['', '']);
  const fHead = bold[bold.push(add(['Faction', 'Games', 'Wins', 'Win rate', 'Abandoned'])) - 1];
  ['Mining Guild', 'Sol Alliance', 'Galactic Bank', 'Spacing Militia'].forEach(f => { const r = rows.length + 1, F = `${col('Faction')},A${r}`;
    add([f, `=${done(',' + F)}`, `=COUNTIFS(${F},${R},"Win")`, `=IFERROR(C${r}/B${r},0)`, `=COUNTIFS(${F},${R},"Abandoned")`]); fmt.push([r, '0%', 'D']); });
  add(['', '']);
  const tHead = bold[bold.push(add(['Threat', 'Games', 'Wins', 'Win rate', 'Avg minutes', 'Abandoned'])) - 1];
  THREATS.forEach(t => { const r = rows.length + 1, T = `${col('Threat')},A${r}`;
    add([t, `=${done(',' + T)}`, `=COUNTIFS(${T},${R},"Win")`, `=IFERROR(C${r}/B${r},0)`, `=IFERROR((SUMIFS(${MIN},${T},${R},"Win")+SUMIFS(${MIN},${T},${R},"Loss"))/B${r},0)`, `=COUNTIFS(${T},${R},"Abandoned")`]);
    fmt.push([r, '0%', 'D'], [r, '0.0', 'E']); });
  add(['', '']);
  const rHead = bold[bold.push(add(['Research', 'Times bought'])) - 1];
  ['Engines I', 'Engines II', 'Engines III', 'Cargo Pods I', 'Cargo Pods II', 'Crew Quarters I', 'Crew Quarters II', 'Fleet Discount I', 'Fleet Discount II',
    'Fighter Gun II', 'Fighter Gun III', 'Fighter Hull II', 'Fighter Hull III', 'Viper Range II', 'Viper Range III', 'Viper Laser II', 'Viper Laser III',
    'Bomber Shells II', 'Bomber Shells III', 'Bomber Engines II', 'Bomber Engines III', 'Radar', 'Automation'].forEach(n => add([n, `=COUNTIF(${col('Research')},"*|${n}|*")`]));
  rows.forEach((r, i) => sh.getRange(i + 1, 1, 1, r.length).setValues([r]));
  bold.forEach(r => sh.getRange(r, 1, 1, 6).setFontWeight('bold'));
  fmt.forEach(([r, f, c]) => sh.getRange(`${c || 'B'}${r}`).setNumberFormat(f));
  sh.setColumnWidth(1, 200);
  const bar = (labels, values, title, row) => sh.insertChart(sh.newChart().setChartType(Charts.ChartType.COLUMN)
    .addRange(sh.getRange(labels)).addRange(sh.getRange(values)).setOption('title', title).setOption('legend', { position: 'none' })
    .setOption('vAxis', { format: 'percent', viewWindow: { min: 0, max: 1 } }).setPosition(row, 8, 0, 0).build());
  bar(`A${fHead}:A${fHead + 4}`, `D${fHead}:D${fHead + 4}`, 'Win rate by faction', 1);
  bar(`A${tHead}:A${tHead + 4}`, `D${tHead}:D${tHead + 4}`, 'Win rate by threat', 20);
  sh.insertChart(sh.newChart().setChartType(Charts.ChartType.BAR).addRange(sh.getRange(`A${rHead}:B${rHead + 23}`)).setOption('title', 'Research bought')
    .setOption('legend', { position: 'none' }).setPosition(39, 8, 0, 0).build());
}

/* a hand edit on Players stamps the row, so the game takes your change the next time that player loads */
function onEdit(e) {
  const sh = e.range.getSheet();
  if (sh.getName() !== 'Players' || e.range.getRow() < 2 || e.range.getColumn() > P_EDIT) return;
  const c0 = e.range.getColumn(), c1 = e.range.getLastColumn(), has = k => c0 <= P[k] + 1 && P[k] + 1 <= c1;
  for (let r = e.range.getRow(); r <= e.range.getLastRow(); r++) {
    let xp = Number(sh.getRange(r, P.XP + 1).getValue()) || 0;
    const rank = Number(sh.getRange(r, P.Rank + 1).getValue());
    if (has('Rank') && rank >= 1 && rank <= 20) { xp = rankXp(rank - 1); sh.getRange(r, P.XP + 1).setValue(xp); }   // Rank edited: XP moves to the start of that rank
    sh.getRange(r, P.Rank + 1, 1, 2).setValues([[rankOf(xp) + 1, RANK_NAMES[rankOf(xp)]]]);
    sh.getRange(r, P.Updated + 1).setValue(new Date());
  }
}

/* ---------- the web app ---------- */
function doGet() { return out_({ ok: true, app: 'ether-wars', v: VERSION }); }

function doPost(e) {
  let q; try { q = JSON.parse(e.postData.contents); } catch (err) { return out_({ ok: false, err: 'Bad request' }); }
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const ss = SpreadsheetApp.getActive();
    if (!ss.getSheetByName('Players') || !ss.getSheetByName('Matches')
      || PropertiesService.getScriptProperties().getProperty('schema') !== String(VERSION)) setup();   // first call, or an older version's tabs: (re)make them
    const pl = ss.getSheetByName('Players');
    if (q.op === 'ping') return out_({ ok: true });
    if (q.op === 'start' || q.op === 'progress' || q.op === 'quit' || q.op === 'match') { logMatch_(ss, q); return out_({ ok: true }); }
    const name = String(q.user || '').trim();
    if (!/^[A-Za-z0-9_ .-]{3,16}$/.test(name)) return out_({ ok: false, err: 'Usernames are 3-16 letters or numbers' });
    const row = findRow_(pl, name);
    if (q.op === 'signup') {
      if (row) return out_({ ok: false, err: 'That username is taken' });
      if (String(q.pass || '').length < 4) return out_({ ok: false, err: 'Use at least 4 characters for the password' });
      const salt = Utilities.getUuid(), token = Utilities.getUuid(), now = new Date();
      const r = pl.getLastRow() + 1, vals = new Array(P_COLS.length).fill('');
      vals[P.Username] = name; vals[P.Salt] = salt; vals[P.Hash] = hash_(salt, q.pass); vals[P.Token] = token; vals[P.Created] = now;
      pl.getRange(r, 1, 1, vals.length).setValues([vals]);
      const at = writeProf_(pl, r, q.prof || {});
      return out_({ ok: true, user: name, token, updated: at });
    }
    if (!row) return out_({ ok: false, err: 'No account with that username' });
    const v = pl.getRange(row, 1, 1, P_COLS.length).getValues()[0];
    if (q.op === 'login') {
      if (hash_(v[P.Salt], q.pass) !== v[P.Hash]) return out_({ ok: false, err: 'Wrong password' });
      let token = v[P.Token]; if (!token) { token = Utilities.getUuid(); pl.getRange(row, P.Token + 1).setValue(token); }
      return out_({ ok: true, user: v[P.Username], token, prof: readProf_(v), updated: stamp_(v[P.Updated]) });
    }
    if (!q.token || q.token !== v[P.Token]) return out_({ ok: false, err: 'Signed out · please sign in again', auth: true });
    if (q.op === 'load') return out_({ ok: true, user: v[P.Username], prof: readProf_(v), updated: stamp_(v[P.Updated]) });
    if (q.op === 'save') return out_({ ok: true, updated: writeProf_(pl, row, q.prof || {}) });
    if (q.op === 'logout') { pl.getRange(row, P.Token + 1).setValue(''); return out_({ ok: true }); }
    return out_({ ok: false, err: 'Unknown request' });
  } finally { lock.releaseLock(); }
}

function out_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
function stamp_(d) { return d instanceof Date ? d.getTime() : 0; }
function hash_(salt, pass) {
  const b = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, salt + '|' + String(pass || ''), Utilities.Charset.UTF_8);
  return b.map(x => ((x + 256) % 256).toString(16).padStart(2, '0')).join('');
}
function findRow_(sh, name) {
  const n = sh.getLastRow() - 1; if (n < 1) return 0;
  const names = sh.getRange(2, 1, n, 1).getValues(), key = name.toLowerCase();
  for (let i = 0; i < n; i++) if (String(names[i][0]).trim().toLowerCase() === key) return i + 2;
  return 0;
}
const list_ = s => String(s || '').split(',').map(x => x.trim()).filter(Boolean);

/* the editable columns win over the stored copy, so hand edits come through */
function readProf_(v) {
  let p = {}; try { p = JSON.parse(v[P.Data] || '{}'); } catch (e) {}
  const num = (k, d) => { const x = Number(v[P[k]]); return isFinite(x) && v[P[k]] !== '' ? x : d; };
  p.v = 1; p.xp = num('XP', p.xp || 0); p.games = num('Games', p.games || 0); p.wins = num('Wins', p.wins || 0); p.losses = num('Losses', p.losses || 0);
  const ti = THREATS.findIndex(t => t.toLowerCase() === String(v[P['Threat unlocked']]).trim().toLowerCase()); if (ti >= 0) p.threat = ti;
  const ids = list_(v[P.Medals]), old = p.medals || {}; p.medals = {};
  for (const id of ids) p.medals[id] = old[id] || Date.now();
  p.eq = Object.assign({}, p.eq || {});
  if (v[P.Banner]) p.eq.banner = String(v[P.Banner]).trim(); if (v[P.Trail]) p.eq.trail = String(v[P.Trail]).trim(); if (v[P.Explosions]) p.eq.boom = String(v[P.Explosions]).trim();
  p.best = p.best || {}; const fw = Number(v[P['Fastest win (s)']]); if (fw > 0) p.best.fast = fw;
  return p;
}
function writeProf_(sh, row, p) {
  const now = new Date(), r = rankOf(p.xp || 0), games = p.games || 0, life = p.life || {};
  const vals = [[r + 1, RANK_NAMES[r], p.xp || 0, games, p.wins || 0, p.losses || 0, games ? (p.wins || 0) / games : 0, THREATS[p.threat || 0] || 'Medium',
    Object.keys(p.medals || {}).join(', '), (p.eq || {}).banner || 'standard', (p.eq || {}).trail || 'team', (p.eq || {}).boom || 'classic',
    life.kills || 0, life.mined || 0, p.last ? new Date(p.last) : now, now]];
  sh.getRange(row, P.Rank + 1, 1, vals[0].length).setValues(vals);
  sh.getRange(row, P['Fastest win (s)'] + 1, 1, 2).setValues([[(p.best || {}).fast || '', JSON.stringify(p)]]);
  return now.getTime();
}
/* (v2) one row per match: 'start' adds it as Playing, 'progress' updates a Playing row, 'quit' marks it Abandoned,
   'match' writes the final result (over an Abandoned row too, in case the player came back and finished) */
function logMatch_(ss, q) {
  const m = q.match || {}, sh = ss.getSheetByName('Matches'), id = String(m.id || '').slice(0, 40);
  if (q.op === 'start') sweep_(sh);
  const row = id ? findMatch_(sh, id) : 0;
  const cur = row ? String(sh.getRange(row, MC.Result + 1).getValue()) : '';
  let result;
  if (q.op === 'match') result = m.win ? 'Win' : 'Loss';
  else if (q.op === 'start') { if (row) return; result = 'Playing'; }
  else if (q.op === 'progress') { if (!row || cur !== 'Playing') return; result = 'Playing'; }
  else { if (row && cur !== 'Playing') return; result = 'Abandoned'; }     // quit
  const vals = rowOf_(ss, q, m, result, id);
  if (row) sh.getRange(row, 2, 1, vals.length - 1).setValues([vals.slice(1)]);  // keep the start time in Date
  else sh.appendRow(vals);
}
function rowOf_(ss, q, m, result, id) {
  let user = 'guest';
  if (q.user && q.token) { const pl = ss.getSheetByName('Players'), row = findRow_(pl, String(q.user)); if (row && pl.getRange(row, P.Token + 1).getValue() === q.token) user = pl.getRange(row, 1).getValue(); }
  const g = m.gathered || {}, fin = result === 'Win' || result === 'Loss';
  return [new Date(), user, m.mode || '', m.threat || '', m.faction || '', m.foes || 0, m.mp ? 'Yes' : 'No', result, Math.round((m.secs || 0) / 6) / 10,
    m.built || 0, m.lost || 0, m.kills || 0, m.gathLost || 0, m.mods || 0, m.pirates || 0,
    (m.research || []).length, '|' + (m.research || []).join('|') + '|', m.turrets || 0, m.items || 0, g.metal || 0, g.water || 0, g.crystal || 0, m.mined || 0,
    m.level || 1, fin ? m.xp || 0 : '', fin ? (m.medals || []).join(', ') : '', fin ? m.rank || '' : '', m.ver || '',
    /^G-[a-z0-9]{8}$/.test(String(q.gid || '')) ? q.gid : '', id];
}
function findMatch_(sh, id) {                                    // newest first: the row is almost always near the bottom
  const n = sh.getLastRow() - 1; if (n < 1) return 0;
  const from = Math.max(2, sh.getLastRow() - 4999), ids = sh.getRange(from, MC['Match ID'] + 1, sh.getLastRow() - from + 1, 1).getValues();
  for (let i = ids.length - 1; i >= 0; i--) if (String(ids[i][0]) === id) return from + i;
  return 0;
}
function sweep_(sh) {                                            // rows still Playing after STALE_HOURS: the player left without a goodbye
  const last = sh.getLastRow(); if (last < 2) return;
  const from = Math.max(2, last - 1999), n = last - from + 1, cut = Date.now() - STALE_HOURS * 3600000;
  const dates = sh.getRange(from, MC.Date + 1, n, 1).getValues(), res = sh.getRange(from, MC.Result + 1, n, 1).getValues();
  let hit = false;
  for (let i = 0; i < n; i++) if (res[i][0] === 'Playing' && dates[i][0] && typeof dates[i][0].getTime === 'function' && dates[i][0].getTime() < cut) { res[i][0] = 'Abandoned'; hit = true; }
  if (hit) sh.getRange(from, MC.Result + 1, n, 1).setValues(res);
}
/* opening the sheet tidies up stale "Playing" rows too */
function onOpen() { const sh = SpreadsheetApp.getActive().getSheetByName('Matches'); if (sh) sweep_(sh); }
