/**
 * 9 Tap Tour data service (Google Apps Script web app).
 *
 * Lives inside the "9 Tap Tour Data" Google Sheet (Extensions > Apps Script).
 * The website reads Tour data from it and sends check-ins, scores, setup and results to it.
 *
 * Reading (GET):   <web app URL>?tabs=Tournaments,Pots        -> { ok, data: { Tournaments: [...], Pots: [...] } }
 *                  <web app URL>?tabs=Check-ins&date=2026-11-29  (only that day's rows)
 * Writing (POST):  body is JSON text: { action, key, ... }      -> { ok, ... }
 *                  The site posts with Content-Type text/plain so browsers send it without a CORS preflight.
 *
 * Who can do what
 *   - Anyone can read the public tabs. Phone and email columns are never sent out.
 *   - Anyone can add their own check-in (action "checkin"), because bowlers check in from their phones.
 *   - Everything else needs the staff key (Script property STAFF_KEY, made by running setup() once).
 *     Later the staff key will sit behind the website's staff sign-in, so it never reaches a browser.
 */

const PUBLIC_TABS = ['Tournaments', 'Results', 'Members', 'Jackpot Winners', 'Pots', 'BOTY', 'Recaps', 'Venues', 'Check-ins', 'Scores', 'Settings', 'Schedule'];
const PRIVATE_COLS = ['Phone', 'Email'], PRIVATE_TABS = ['Members', 'Check-ins']; // a bowler's phone and email never leave the sheet (a venue's phone is public)
// Members tab (Greg, Nov 28): columns Member #, First name, Nickname, Last name, Full name, Average, Hdcp, Bonus pins, then the rest.
// "Hdcp" always shows the handicap the system works out from Average (Settings formula); it is never typed in by hand (Greg, Nov 28).
const MEM_ALIAS = {};
// Tabs with dates are kept oldest at the top, newest at the bottom (Greg, Nov 28). Sort keys per tab, in order.
// What makes a row "the same row" for the Import page (Members: Member #, else Full name).
const IMPORT_KEYS = { 'Members': ['Full name'], 'Schedule': ['Date'], 'Tournaments': ['Date'], 'Results': ['Date', 'Bowler'], 'Jackpot Winners': ['Date', 'Bowler', 'Jackpot'],
  'BOTY': ['Season', 'Bowler'], 'Check-ins': ['Date', 'Squad', 'First name', 'Last name'], 'Scores': ['Date', 'Squad', 'Bowler'] };
const DATE_SORT = { 'Tournaments': ['Date'], 'Schedule': ['Date'], 'Results': ['Date', 'Place'], 'Jackpot Winners': ['Date'], 'Check-ins': ['Date'], 'Scores': ['Date'],
  'Pots': ['Email sent'], 'Recaps': ['Tournament date'], 'BOTY': ['Season', 'Rank'] };

/* ---------- one-time setup ---------- */

// Run this once from the editor (Run > setup). It makes the staff key and shows it in the log.
function setup() {
  const props = PropertiesService.getScriptProperties();
  let key = props.getProperty('STAFF_KEY');
  if (!key) { key = Utilities.getUuid().replace(/-/g, '').slice(0, 20); props.setProperty('STAFF_KEY', key); }
  Logger.log('Staff key: ' + key);
  Logger.log('Tabs found: ' + SpreadsheetApp.getActive().getSheets().map(s => s.getName()).join(', '));
}

// Run this if the staff key ever leaks. The old key stops working right away.
function newStaffKey() {
  PropertiesService.getScriptProperties().deleteProperty('STAFF_KEY');
  setup();
}

/* ---------- web app entry points ---------- */

function doGet(e) {
  try {
    runFixes();
    const p = (e && e.parameter) || {};
    if (p.ping) return out({ ok: true, now: new Date().toISOString() });
    const want = (p.tabs ? String(p.tabs).split(',') : PUBLIC_TABS).map(s => s.trim()).filter(t => PUBLIC_TABS.indexOf(t) >= 0);
    const data = {};
    want.forEach(t => {
      const arc = p.date && (t === 'Check-ins' || t === 'Scores') ? archiveFile(p.date) : null; // an archived season is read from its own file
      let rows = readTab(t, arc);
      if (p.date && (t === 'Check-ins' || t === 'Scores' || t === 'Results')) rows = rows.filter(r => r['Date'] === p.date);
      if (p.since && (t === 'Tournaments' || t === 'Schedule')) rows = rows.filter(r => r['Date'] >= p.since);
      if (t === 'Members') rows.forEach(r => Object.keys(MEM_ALIAS).forEach(k => { if (MEM_ALIAS[k] in r) r[k] = r[MEM_ALIAS[k]]; })); // the site still reads Average / Handicap override
      data[t] = rows;
    });
    return out({ ok: true, data });
  } catch (err) {
    return out({ ok: false, error: String(err && err.message || err) });
  }
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    runFixes();
    const body = JSON.parse(e.postData.contents || '{}');
    const act = body.action;
    if (act !== 'checkin' && !isStaff(body.key)) return out({ ok: false, error: 'Staff key needed' });
    lock.waitLock(20000);
    const fn = ACTIONS[act];
    if (!fn) return out({ ok: false, error: 'Unknown action: ' + act });
    const day = body.date || (body.row && body.row['Date']);
    if (day && /^(checkin|saveCheckins|saveScores|finalize|reopen)$/.test(act) && archiveFile(day)) return out({ ok: false, error: 'The ' + String(day).slice(0, 4) + ' season is archived. Its check-ins and scores can be read but not changed.' });
    const res = fn(body) || {};
    return out(Object.assign({ ok: true }, res));
  } catch (err) {
    return out({ ok: false, error: String(err && err.message || err) });
  } finally {
    try { lock.releaseLock(); } catch (_) {}
  }
}

/* ---------- actions ---------- */

const ACTIONS = {
  // Staff Import page: rows from the old site's files. Rows already in the tab are skipped (mode 'skip')
  // or have their non-blank cells filled in (mode 'update'). Formula cells are never written over.
  importRows(b) {
    const tab = String(b.tab || ''), keys = IMPORT_KEYS[tab];
    if (!keys) throw new Error('Import can\'t write to ' + tab);
    const norm = v => String(v == null ? '' : v).toLowerCase().replace(/[^a-z0-9]/g, '');
    const keyOf = o => tab === 'Members' ? [] .concat(String(o['Member #'] || '').trim() ? ['#' + String(o['Member #']).trim()] : [], o['Full name'] ? ['n:' + norm(o['Full name'])] : [])
      : [keys.map(k => norm(o[k])).join('|')];
    const rows = (b.rows || []).map(o => Object.fromEntries(Object.entries(o || {}).filter(([k, v]) => k && v !== '' && v != null)))
      .filter(o => tab === 'Members' ? o['Full name'] : keys.every(k => String(o[k] == null ? '' : o[k]).trim()));
    if (!rows.length) return { added: 0, updated: 0, skipped: 0 };
    const s = sheet(tab), h = ensureCols(s, Object.keys(Object.assign({}, ...rows))), n = s.getLastRow() - 1, at = new Map();
    const vals = n > 0 ? s.getRange(2, 1, n, h.length).getValues() : [], forms = n > 0 ? s.getRange(2, 1, n, h.length).getFormulas() : [];
    vals.forEach((r, i) => { const o = {}; h.forEach((k, j) => o[k] = cellOut(r[j], k)); keyOf(o).forEach(k => { if (!at.has(k)) at.set(k, i); }); });
    let updated = 0, skipped = 0; const add = [];
    rows.forEach(o => {
      const hit = keyOf(o).map(k => at.get(k)).find(i => i != null);
      if (hit == null) { add.push(o); keyOf(o).forEach(k => at.set(k, -1)); return; }
      if (hit < 0 || b.mode !== 'update') { skipped++; return; }
      let ch = false;
      Object.keys(o).forEach(k => { const c = h.indexOf(k); if (c < 0 || forms[hit][c]) return; const v = toRow([k], o)[0];
        if (String(cellOut(vals[hit][c], k)) !== String(cellOut(v, k))) { s.getRange(hit + 2, c + 1).setValue(v); ch = true; } });
      if (ch) updated++; else skipped++;
    });
    if (add.length) appendRows(tab, add);
    if (tab === 'Members') sortMembers(s); else if (updated) sortTab(tab);
    if (tab === 'Members') fillMembersHdcp(); else if (tab === 'Check-ins') fillAllHdcp(); // handicaps are always worked out, never imported
    return { added: add.length, updated, skipped };
  },
  // A bowler checks in from their phone (public). One row per bowler per squad; a repeat replaces the old row.
  checkin(b) {
    const r = b.row || {};
    if (!/^\d{4}-\d\d-\d\d$/.test(r['Date'] || '')) throw new Error('Check-in needs a Date');
    if (!r['Member #'] && !(r['First name'] && r['Last name'])) throw new Error('Check-in needs a member number or a name');
    r['Checked in at'] = r['Checked in at'] || new Date().toISOString();
    const same = x => x['Date'] === r['Date'] && String(x['Squad']) === String(r['Squad']) &&
      (r['Member #'] ? String(x['Member #']) === String(r['Member #']) : (x['First name'] + ' ' + x['Last name']).toLowerCase() === (r['First name'] + ' ' + r['Last name']).toLowerCase());
    // Only the Desk (staff key) marks a bowler paid, and lanes are given out only once paid.
    // A repeat check-in from a phone never undoes a payment the Desk already took.
    const prev = readTab('Check-ins').filter(same).find(x => String(x['Paid'] || '').trim());
    r['Paid'] = prev ? prev['Paid'] : '';
    r['Lane'] = prev ? prev['Lane'] : '';
    fillHdcp(r, hcpRule());
    deleteWhere('Check-ins', same);
    appendRows('Check-ins', [r]);
    return {};
  },
  // Staff save changes to a day's check-ins (Desk changes lanes, removes bowlers, marks paid...).
  // Only the bowlers sent are replaced and only those in "removed" are deleted, so check-ins from phones are kept.
  saveCheckins(b) {
    // A bowler with no Member # yet is matched by name (Greg, Nov 28: every member can check in).
    const key = r => (String(r['Member #'] == null ? '' : r['Member #']).trim() || 'n:' + (String(r['First name'] || '') + ' ' + String(r['Last name'] || '')).trim().toLowerCase()) + ':' + String(r['Squad']);
    const touch = new Set((b.rows || []).concat(b.removed || []).map(key));
    const H = hcpRule();
    replaceWhere('Check-ins', x => x['Date'] === b.date && touch.has(key(x)), rowsFor(b.rows, b.date).map(r => fillHdcp(r, H)));
    return {};
  },
  // Rovers save one squad's scores. Rows: { Squad, Lane, Member #, Bowler, Game 1..4 }.
  // b.ids (Nov 28): only those bowlers' rows change, so two rovers on one squad never erase each other's scores (Greg).
  // A bowler with every game blank loses their row. Without b.ids (an older copy of the site) the whole squad is replaced, as before.
  saveScores(b) {
    const sq = String(b.squad);
    if (Array.isArray(b.ids)) {
      const ids = b.ids.map(String), eid = x => String(x['Entry id'] || ('ck-' + x['Member #'])), G = ['Game 1', 'Game 2', 'Game 3', 'Game 4'];
      deleteWhere('Scores', x => x['Date'] === b.date && String(x['Squad']) === sq && ids.indexOf(eid(x)) >= 0);
      appendRows('Scores', rowsFor((b.rows || []).filter(r => ids.indexOf(eid(r)) >= 0 && G.some(k => r[k] !== '' && r[k] != null)), b.date)
        .map(r => Object.assign(r, { 'Squad': b.squad, 'Squad time': b.squadTime || '', 'Updated at': new Date().toISOString(), 'Entered by': b.by || r['Entered by'] || 'staff' })));
      return {};
    }
    replaceWhere('Scores', x => x['Date'] === b.date && String(x['Squad']) === sq,
      rowsFor(b.rows, b.date).map(r => Object.assign(r, { 'Squad': b.squad, 'Squad time': b.squadTime || '', 'Updated at': new Date().toISOString(), 'Entered by': b.by || r['Entered by'] || 'staff' })));
    return {};
  },
  // Staff Setup for one tournament day. b.setup is the site's Setup object.
  saveSetup(b) {
    const s = b.setup || {};
    // Each value has one home (Greg, Nov 28): where and when -> Schedule; lanes and fill -> Venues; fees, check-in minutes -> Settings;
    // only what belongs to this one day goes on its Tournaments row.
    const sch = { 'Date': b.date };
    if (b.center) { sch['Venue'] = b.center; if (b.city) sch['City'] = b.city; }
    if ((s.squads || []).length) sch['Squad times'] = s.squads.join(', ');
    if (Object.keys(sch).length > 1) upsert('Schedule', 'Date', b.date, sch);
    upsert('Tournaments', 'Date', b.date, Object.assign({
      'Date': b.date, 'Games bowled': s.games, 'Games that count': s.count,
      'Lanes out of service': (s.down || []).join(', '), 'Setup confirmed at': b.confirmed ? (s.confirmedAt || new Date().toISOString()) : '',
      'Setup saved at': new Date().toISOString()
    }, b.state === false ? {} : { // only the Desk's open / close buttons change these (b.state true); a Setup save leaves them alone
      'Check-in open': s.open ? 'Yes' : '', 'Closed squads': (s.closed || []).map(i => i + 1).join(', '),
      'Squads opened early': (s.forced || []).map(i => i + 1).join(', ')
    }));
    return {};
  },
  // Saved venues (Setup's venue box). b.venues: [{ name, city, fmt }]
  saveVenues(b) {
    (b.venues || []).forEach(v => {
      const f = v.fmt || {};
      upsert('Venues', 'Venue', v.name, {
        'Venue': v.name, 'City': v.city, 'Lanes (first)': f.first, 'Lanes (last)': f.last, 'Lane order': f.dir,
        'Bowlers per lane': f.max, 'Bowlers per even lane': f.even >= 1 && f.even !== f.max ? f.even : '', 'Max per lane when full': f.overflow ? f.overflowMax : '',
        'How to fill': f.fill === 'spread' ? 'One per lane, then wrap' : 'Fill each lane first'
      });
    });
    if (b.removed) b.removed.forEach(n => deleteWhere('Venues', x => x['Venue'] === n));
    return {};
  },
  // Staff edit a bowler (Bowlers page) or add a new member. Matched on Member #, then Full name.
  // Staff delete a member on the Bowlers page (a mistake or a duplicate). Only the Members row goes; results keep the name.
  deleteMember(b) { const k = rawKey(b.name); if (k) deleteWhere('Members', r => rawKey(r['Full name']) === k); return {}; },
  saveMember(b) {
    const m = b.member || {};
    Object.keys(MEM_ALIAS).forEach(k => { if (k in m) { m[MEM_ALIAS[k]] = m[k]; delete m[k]; } }); // the site's names -> the tab's (Avg, Hdcp)
    const full = m['Full name'] || [m['First name'], m['Last name']].filter(Boolean).join(' ');
    const rows = readTab('Members');
    const was = String(b.was || '').trim().toLowerCase(); // the row's name before a rename on the site
    const hit = (was && rows.find(r => nameKey(r['Full name']) === nameKey(was))) || rows.find(r => m['Member #'] && String(r['Member #']) === String(m['Member #'])) || rows.find(r => r['Full name'] && nameKey(r['Full name']) === nameKey(full)); // "Jr." and "Jr" are the same row
    m['Full name'] = full;
    delete m['Hdcp']; delete m['Handicap override'];
    const avg = 'Average' in m ? m['Average'] : hit ? hit['Average'] : '';
    m['Hdcp'] = hcpOf(avg, hcpRule());
    if (hit) upsert('Members', 'Full name', hit['Full name'], m); else appendRows('Members', [m]);
    sortMembers();
    return {};
  },
  // Setup's Schedule tab: add or change an upcoming tournament date. A moved date drops its old row (never one with results).
  // The schedule lives on the Schedule tab (one row per tournament date). Past dates are never changed from the site.
  saveEvent(b) {
    if (!b.date || b.date < today()) return { ok: false, error: 'Only upcoming dates can be changed.' };
    if (b.was && b.was !== b.date && b.was >= today()) deleteWhere('Schedule', x => x['Date'] === b.was);
    upsert('Schedule', 'Date', b.date, { 'Date': b.date, 'Venue': b.center, 'City': b.city || '', 'Squad times': b.squads || '', 'Event / note': b.note || '', 'Invite only': b.invite ? 'Yes' : '' });
    return {};
  },
  removeEvent(b) { if (b.date && b.date >= today()) deleteWhere('Schedule', x => x['Date'] === b.date); return {}; },
  // Setup's Tour tab (same for every tournament): one row per setting in the Settings tab.
  saveSettings(b) {
    const ss = SpreadsheetApp.getActive(); if (!ss.getSheetByName('Settings')) ss.insertSheet('Settings').getRange(1, 1, 1, 2).setValues([['Setting', 'Value']]);
    Object.keys(b.settings || {}).forEach(k => upsert('Settings', 'Setting', k, { 'Setting': k, 'Value': b.settings[k] }));
    if (Object.keys(b.settings || {}).some(k => /^Handicap:/.test(k))) { fillAllHdcp(); fillMembersHdcp(); } // a new formula reaches every check-in and member
    return {};
  },
  // Staff change the pots on Setup. Adds a dated row; the "Current" formulas pick the newest one.
  savePots(b) {
    appendRows('Pots', [{ 'Email sent': b.date || today(), 'For tournament': '', '9-Tap Jackpot': b.jackpot, 'Progressive Pot': b.progressive, 'Source': 'Set on the website by staff' }]);
    return {};
  },
  // Finalize day: the day's standings become Results rows, and the winner goes on the Tournaments row.
  finalize(b) {
    const r = b.result || {};
    // Rows from the Tour's payout sheet (or any other real source) are never replaced by a website Finalize.
    const keep = readTab('Results').some(x => isoV(x['Date']) === b.date && x['Source'] !== 'Website (Finalize day)');
    if (!keep) replaceWhere('Results', x => x['Date'] === b.date, (r.rows || []).map(x => ({
      'Date': b.date, 'Place': String(x[0]), 'Bowler': x[1], 'Handicap': x[2], 'Bonus pins': x[3], 'Total': x[4], 'Prize': x[5] == null ? '' : x[5], 'Source': 'Website (Finalize day)'
    })));
    // The winner is Results' 1st place row; the center is on Schedule. Tournaments keeps the day's totals.
    // Prizes, total paid out and the cut come from the payout sheet, so Finalize writes only the entries (Greg: real data only).
    if (!keep) upsert('Tournaments', 'Date', b.date, { 'Date': b.date, 'Entries': r.entries, 'Source': 'Website (Finalize day)' });
    applyDayToAverages(b.date); // every finalized day's games go into each member's running totals (Mark: averages after every event)
    return {};
  },
  // Staff undo a Finalize.
  reopen(b) {
    deleteWhere('Results', x => x['Date'] === b.date && x['Source'] === 'Website (Finalize day)');
    const t = readTab('Tournaments').find(x => isoV(x['Date']) === b.date); // only undo what Finalize wrote; payout-sheet totals stay
    if (t && t['Source'] === 'Website (Finalize day)') upsert('Tournaments', 'Date', b.date, { 'Entries': '', 'Source': '' });
    removeDayFromAverages(b.date); // a reopened day comes back out of the running totals until it is finalized again
    return {};
  },
  // Lets the site check a staff key before it shows staff pages.
  checkKey() { return {}; }
};

/* ---------- running averages (Greg, Dec 2, 2026) ----------
   Each member's row keeps "Tour games" and "Tour pins" (scratch pinfall of every game bowled on the Tour).
   Finalize day adds that day's games from the Scores tab; Reopen takes them back out; finalizing again replaces them,
   so a day is never counted twice. What each day added is kept in the "Averages log" tab (one row per bowler per day).
   Average = Tour pins / Tour games, rounded down, once a bowler has at least the "Averages: minimum games" setting
   (default 3, one tournament). Until then the Average already on file stays. Hdcp follows the Average as always.
   Because the totals live on Members, old Scores can be archived without changing anyone's average. */
const AVG_LOG = 'Averages log', AVG_GAMES = 'Tour games', AVG_PINS = 'Tour pins';
function avgMinGames() { const r = readTab('Settings').find(x => x['Setting'] === 'Averages: minimum games'); const n = r ? +r['Value'] : NaN; return isNaN(n) ? 3 : n; }
function logSheet() {
  const ss = SpreadsheetApp.getActive(); let s = ss.getSheetByName(AVG_LOG);
  if (!s) { s = ss.insertSheet(AVG_LOG); s.getRange(1, 1, 1, 6).setValues([['Date', 'Member #', 'Bowler', 'Games', 'Pins', 'Added at']]); styleHeader(s); }
  return s;
}
// That day's scratch games per bowler, from Scores. Sample games (demo) never count.
function dayGames(date) {
  const by = {};
  readTab('Scores').filter(r => isoV(r['Date']) === date).forEach(r => {
    const sample = String(r['Sample games'] || '').split(/\s*,\s*/).filter(Boolean).map(Number);
    const g = ['Game 1', 'Game 2', 'Game 3', 'Game 4'].map((k, i) => sample.indexOf(i + 1) >= 0 ? '' : r[k]).filter(v => v !== '' && v != null && !isNaN(+v)).map(Number);
    if (!g.length) return;
    const k = String(r['Member #'] || '').trim() ? '#' + String(r['Member #']).trim() : 'n:' + nameKey(r['Bowler']);
    const o = by[k] = by[k] || { num: String(r['Member #'] || '').trim(), name: r['Bowler'], games: 0, pins: 0 };
    o.games += g.length; o.pins += g.reduce((a, b) => a + b, 0);
  });
  return Object.values(by);
}
// Adds (sign 1) or takes back (sign -1) a list of { num, name, games, pins } on Members, then redoes Average and Hdcp for those rows.
function bumpMembers(list, sign) {
  if (!list.length) return [];
  const s = sheet('Members'), h = ensureCols(s, [AVG_GAMES, AVG_PINS]), n = s.getLastRow() - 1; if (n < 1) return list.map(x => x.name);
  const v = s.getRange(2, 1, n, h.length).getValues(), c = k => h.indexOf(k);
  const ci = { num: c('Member #'), full: c('Full name'), g: c(AVG_GAMES), p: c(AVG_PINS), avg: c('Average'), hd: c('Hdcp') };
  const H = hcpRule(), min = avgMinGames(), missing = [];
  list.forEach(x => {
    let i = x.num && ci.num >= 0 ? v.findIndex(r => String(r[ci.num]).trim() === x.num) : -1;
    if (i < 0) i = v.findIndex(r => nameKey(r[ci.full]) === nameKey(x.name));
    if (i < 0) { missing.push(x.name); return; }
    const g = Math.max(0, (+v[i][ci.g] || 0) + sign * x.games), p = Math.max(0, (+v[i][ci.p] || 0) + sign * x.pins);
    v[i][ci.g] = g || ''; v[i][ci.p] = p || '';
    if (g >= min && g > 0) { v[i][ci.avg] = Math.floor(p / g); if (ci.hd >= 0) v[i][ci.hd] = hcpOf(v[i][ci.avg], H); }
    [ci.g, ci.p, ci.avg, ci.hd].forEach(k => { if (k >= 0) s.getRange(i + 2, k + 1).setValue(v[i][k]); });
  });
  return missing;
}
function removeDayFromAverages(date) {
  const L = readTab(AVG_LOG, SpreadsheetApp.getActive()).filter(r => isoV(r['Date']) === date);
  if (!L.length) return;
  bumpMembers(L.map(r => ({ num: String(r['Member #'] || '').trim(), name: r['Bowler'], games: +r['Games'] || 0, pins: +r['Pins'] || 0 })), -1);
  logSheet(); deleteWhere(AVG_LOG, r => isoV(r['Date']) === date);
}
function applyDayToAverages(date) {
  removeDayFromAverages(date); // finalizing a day again replaces what it added before
  const list = dayGames(date); if (!list.length) return;
  const missing = bumpMembers(list, 1), at = new Date().toISOString();
  logSheet(); appendRows(AVG_LOG, list.filter(x => missing.indexOf(x.name) < 0).map(x => ({ 'Date': date, 'Member #': x.num, 'Bowler': x.name, 'Games': x.games, 'Pins': x.pins, 'Added at': at })));
}

/* ---------- season archive (Greg, Dec 2, 2026) ----------
   A Google Sheet file holds 10 million cells. Check-ins and Scores grow fastest (about 350,000 cells a season), so once a season
   is over its Check-ins and Scores rows move to their own file, "9 Tap Tour Data <year>", in the same Drive folder.
   Everything the public pages show (Results, Members, Jackpot Winners, BOTY, Pots, Recaps, Schedule, Tournaments) stays here.
   The Settings tab gets a row "Archive <year>" with the archive file's id; the web app reads an archived day from that file
   by itself, and refuses changes to it. Run it from the sheet's menu: 9 Tap Tour > Archive a season. */
function archiveFile(date) {
  const y = String(date || '').slice(0, 4); if (!/^\d{4}$/.test(y)) return null;
  const r = readTab('Settings').find(x => x['Setting'] === 'Archive ' + y); if (!r || !r['Value']) return null;
  try { return SpreadsheetApp.openById(String(r['Value']).trim()); } catch (e) { throw new Error('Archive file for ' + y + ' can\'t be opened: ' + e.message); }
}
function archiveSeason(year) {
  year = String(year || '').trim();
  if (!/^\d{4}$/.test(year)) throw new Error('Give a year, like 2026.');
  if (+year >= +today().slice(0, 4)) throw new Error('Only a finished season can be archived (' + year + ' is not over yet).');
  if (readTab('Settings').some(x => x['Setting'] === 'Archive ' + year)) throw new Error(year + ' is already archived.');
  const inYear = r => isoV(r['Date']).slice(0, 4) === year, TABS = ['Check-ins', 'Scores'];
  const rows = {}; TABS.forEach(t => rows[t] = readTabRaw(sheet(t)).filter(inYear));
  if (!TABS.some(t => rows[t].length)) throw new Error('No check-ins or scores from ' + year + ' to archive.');
  const unfinal = [...new Set(rows['Scores'].map(r => isoV(r['Date'])))].filter(d => !readTab('Results').some(x => isoV(x['Date']) === d));
  if (unfinal.length) throw new Error('These days have scores but no Results yet; finalize them first: ' + unfinal.join(', '));
  const main = SpreadsheetApp.getActive(), arc = SpreadsheetApp.create('9 Tap Tour Data ' + year);
  try { const f = DriveApp.getFileById(main.getId()).getParents(); if (f.hasNext()) DriveApp.getFileById(arc.getId()).moveTo(f.next()); } catch (e) {} // same folder when allowed
  TABS.forEach((t, i) => {
    const src = sheet(t), h = headers(src), s = i === 0 ? arc.getSheets()[0].setName(t) : arc.insertSheet(t);
    s.getRange(1, 1, 1, h.length).setValues([h]); styleHeader(s);
    const out = rows[t].map(r => h.map(k => r[k] == null ? '' : r[k]));
    if (out.length) s.getRange(2, 1, out.length, h.length).setNumberFormat('@').setValues(out);
  });
  // Check the copy before anything is removed here.
  TABS.forEach(t => { const got = readTab(t, arc).length; if (got !== rows[t].length) throw new Error('Archive copy of ' + t + ' has ' + got + ' rows, expected ' + rows[t].length + '. Nothing was removed.'); });
  upsert('Settings', 'Setting', 'Archive ' + year, { 'Setting': 'Archive ' + year, 'Value': arc.getId() });
  TABS.forEach(t => { // delete in blocks of neighbouring rows (one call per block, so a season of rows stays well inside the time limit)
    const s = sheet(t), all = readTabRaw(s); let end = -1;
    for (let i = all.length - 1; i >= -1; i--) {
      const hit = i >= 0 && inYear(all[i]);
      if (hit && end < 0) end = i;
      if (!hit && end >= 0) { s.deleteRows(i + 3, end - i); end = -1; }
    }
  });
  const msg = 'Archived ' + year + ': ' + rows['Check-ins'].length + ' check-ins and ' + rows['Scores'].length + ' score rows moved to "9 Tap Tour Data ' + year + '" (' + arc.getUrl() + ').';
  Logger.log(msg); return msg;
}
// Automatic yearly archive (Greg, Dec 2): a timer runs archiveYearly on the 15th of every month. It archives last season the first
// time it can (normally Jan 15) and does nothing once that season is archived. If a day still needs Finalize, nothing moves and the
// sheet owner gets an email listing what to fix; the next month's run tries again.
function archiveYearly() {
  const y = String(+today().slice(0, 4) - 1);
  if (readTab('Settings').some(x => x['Setting'] === 'Archive ' + y)) return;
  const has = ['Check-ins', 'Scores'].some(t => readTab(t).some(r => isoV(r['Date']).slice(0, 4) === y));
  if (!has) return;
  try { archiveSeason(y); }
  catch (e) {
    const to = Session.getEffectiveUser().getEmail();
    if (to) MailApp.sendEmail(to, '9 Tap Tour: the ' + y + ' season was not archived yet', 'The automatic yearly archive did not run: ' + e.message +
      '\n\nFix that in the website (for example Finalize the day), and it will try again on the 15th of next month. Or run it now from the sheet: 9 Tap Tour > Archive a season.');
  }
}
function fixArchiveTimer() { // never counts as a failed fix: a timer that can't be made now is made on the next runFixes from the editor
  try {
    if (ScriptApp.getProjectTriggers().some(t => t.getHandlerFunction() === 'archiveYearly')) return;
    ScriptApp.newTrigger('archiveYearly').timeBased().onMonthDay(15).atHour(3).create();
  } catch (e) { console.error('fixArchiveTimer: ' + e); }
}
// Sheet menu: 9 Tap Tour > Archive a season
function onOpen() { SpreadsheetApp.getUi().createMenu('9 Tap Tour').addItem('Archive a season...', 'archiveSeasonPrompt').addToUi(); }
function archiveSeasonPrompt() {
  const ui = SpreadsheetApp.getUi(), last = String(+today().slice(0, 4) - 1);
  const a = ui.prompt('Archive a season', 'Which year? Its check-ins and scores move to their own file. Results, members, jackpots and BOTY stay here. (Suggested: ' + last + ')', ui.ButtonSet.OK_CANCEL);
  if (a.getSelectedButton() !== ui.Button.OK) return;
  try { ui.alert(archiveSeason(a.getResponseText() || last)); } catch (e) { ui.alert('Not archived: ' + e.message); }
}

/* ---------- sheet helpers ---------- */

function isStaff(key) {
  const real = PropertiesService.getScriptProperties().getProperty('STAFF_KEY');
  return !!real && key === real;
}
function out(obj) { return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON); }
function tz() { return SpreadsheetApp.getActive().getSpreadsheetTimeZone(); }
function today() { return Utilities.formatDate(new Date(), tz(), 'yyyy-MM-dd'); }
// One-time tidy-ups. Each runs on its own, so one failing never stops the site from reading or saving.
// They run once per FIX_VER, and only one request at a time: two requests tidying at once (no lock) is how the Members
// tab lost its Average column on Nov 28 (both removed "the City column", so the second one removed Average).
const FIX_VER = 'fix-2026-12-02g';
function runFixes() {
  let lock = null;
  try {
    const P = PropertiesService.getScriptProperties(); if (P.getProperty('fixVer') === FIX_VER) return;
    lock = LockService.getScriptLock(); if (!lock.tryLock(15000)) { lock = null; return; }
    if (P.getProperty('fixVer') === FIX_VER) return;
    let ok = true;
    [fixReadme, fixArchiveTimer].forEach(f => { try { f(); } catch (e) { ok = false; console.error(f.name + ': ' + e); } });
    if (ok) P.setProperty('fixVer', FIX_VER); // a fix that failed gets another try on the next request
  } catch (e) { console.error('runFixes: ' + e); }
  finally { if (lock) try { lock.releaseLock(); } catch (_) {} }
}
// Same person twice ("Charles Daughery Jr" / "Charles Daughery Jr."): names that match once case, punctuation and spacing
// are ignored. Keeps one row (the one with a Member #), fills its blanks from the others, joins Nicknames / Found in / Notes,
// and renames the dropped spelling on the other tabs so the title counts still add up. Jr and Sr stay different people.
// Two different Member #s are never merged.
function rawKey(n) { return String(n || '').toLowerCase().replace(/[^a-z0-9 ]/g, '').replace(/\s+/g, ' ').trim(); }
function nameKey(n) { const k = rawKey(n); return SAME_PERSON[k] || k; }
// Different spellings Greg confirmed are one person (name key -> the key of the name to keep).
const SAME_PERSON = { 'jay panette': 'jay pannette', 'david pettengill sr': 'david pettengill', 'jr sabado': 'librado sabado', 'bill hunter': 'william hunter', 'andrew darr': 'andy darr', 'keliikuewa kalimamarion': 'lii kalimamarion', 'leroy cofield': 'lc cofield', 'robert anderson': 'bob anderson' };
// Members stay A-Z by last name, then first name (only re-sorted when something is out of order).
function sortMembers(s) {
  s = s || sheet('Members'); const h = headers(s), li = h.indexOf('Last name'), fi = h.indexOf('First name'), n = s.getLastRow() - 1;
  if (li < 0 || fi < 0 || n < 2) return;
  const key = r => (String(r[li] || '').trim() + '\u0000' + String(r[fi] || '').trim()).toLowerCase(), rows = s.getRange(2, 1, n, h.length).getValues();
  if (rows.every((r, i) => !i || key(rows[i - 1]) <= key(r))) return;
  s.getRange(2, 1, n, h.length).sort([{ column: li + 1, ascending: true }, { column: fi + 1, ascending: true }]);
}
function sheet(name) { const s = SpreadsheetApp.getActive().getSheetByName(name); if (!s) throw new Error('No tab named ' + name); return s; }
function headers(s) { return s.getRange(1, 1, 1, s.getLastColumn()).getValues()[0].map(String); }
// A tab's data stops at its first blank header. Anything to the right (the Pots tab's "Current" box) is never read, sorted or written by row.
function dataHeaders(s) { const h = headers(s), w = h.indexOf(''); return w < 0 ? h : h.slice(0, w); }
// Plain-text format on the list and squad-time columns, so a new "3, 4" stays text.
function textCols(s, h) { const n = Math.max(1, s.getMaxRows() - 1); h.forEach((k, i) => { if (TEXT_COL.test(k) || TIME_COL.test(k)) s.getRange(2, i + 1, n, 1).setNumberFormat('@'); }); }

// Dates come out as yyyy-MM-dd; everything else as the cell shows it (numbers stay numbers).
// Column kinds, by header: dates (M/D/YYYY), date-and-time stamps, and squad times kept as plain text.
const DATE_COL = /^(Date|Tournament date|Email sent|For tournament|As of|Last used)$/, STAMP_COL = / at$/, TIME_COL = /^(Squad times?|Usual squad times)$/;
// Lists of numbers ("3, 4"). Google Sheets turns a typed "3, 4" or "1, 2" into a date (March 4, January 2), so these columns are
// kept as plain text, and a cell that did become a date is read back as the list it was (Nov 28: lanes 3-4 out of service came back as 3/4/2026).
const TEXT_COL = /^(Closed squads|Squads opened early|Lanes out of service|Sample games|Bowl with)$/;
function cellOut(v, k) {
  if (v instanceof Date && k && TEXT_COL.test(k)) return (v.getMonth() + 1) + ', ' + v.getDate();
  if (v instanceof Date && k && STAMP_COL.test(k)) return v.toISOString();
  if (v instanceof Date) return v.getFullYear() < 1901 ? Utilities.formatDate(v, tz(), 'h:mm a') : Utilities.formatDate(v, tz(), 'yyyy-MM-dd'); // a time-only cell (squad time) has no real date
  return v;
}
function readTab(name, ss) {
  const s = ss ? ss.getSheetByName(name) : sheet(name); if (!s) return [];
  const h = dataHeaders(s), n = s.getLastRow() - 1;
  if (n < 1) return [];
  const vals = s.getRange(2, 1, n, h.length).getValues();
  return vals.filter(r => r.some(v => v !== '' && v !== null)).map(r => {
    const o = {};
    h.forEach((k, i) => { if (k && !(PRIVATE_TABS.indexOf(name) >= 0 && PRIVATE_COLS.indexOf(k) >= 0)) o[k] = cellOut(r[i], k); });
    return o;
  });
}
// Adds any header the site sends that the tab doesn't have yet (at the right end).
// A few new columns can go right after a related one instead (none right now).
const COL_AFTER = {};
// Copies removed Nov 28 (Greg: one home for every value). A site or import that still sends them never puts them back.
const NO_COLS = {
  'Tournaments': ['Center', 'City', 'Event / note', 'Invite only', 'Squad times', 'First lane', 'Last lane', 'Lane order', 'Bowlers per lane', 'Max per lane when full',
    'How to fill', 'Check-in opens (min before squad)', 'Entry fee', 'Re-entry fee', 'Winner', 'Winning total', '1st prize', 'Setup (site data)'],
  'Venues': ['Games bowled', 'Games that count', 'Usual squad times', 'Check-in opens (min before squad)', 'Format (site data)'],
  'Results': ['Center', 'Photo link'], 'Jackpot Winners': ['Center'], 'Recaps': ['Center', 'Entries', 'Total paid'], 'Pots': ['Email subject'],
  'Members': ['Found in', 'City', 'Handicap override'], 'Check-ins': ['City', 'Hdcp from']
};
function ensureCols(s, keys) {
  const no = NO_COLS[s.getName()] || [];
  let add = keys.filter(k => k && no.indexOf(k) < 0 && headers(s).indexOf(k) < 0);
  add.filter(k => COL_AFTER[k]).forEach(k => { const at = headers(s).indexOf(COL_AFTER[k]); if (at < 0) return;
    s.insertColumnAfter(at + 1); s.getRange(1, at + 2).setValue(k).setFontWeight('bold'); add = add.filter(x => x !== k); });
  const h = dataHeaders(s);
  if (add.length) { if (h.length < headers(s).length) s.insertColumnsAfter(h.length, add.length); s.getRange(1, h.length + 1, 1, add.length).setValues([add]); textCols(s, dataHeaders(s)); styleHeader(s); }
  return dataHeaders(s);
}
function toRow(h, o, old) {
  return h.map((k, i) => {
    if (!(k in o)) return old ? old[i] : '';
    const v = o[k];
    if (v === null || v === undefined) return '';
    if (typeof v === 'string' && /^\d{4}-\d\d-\d\d$/.test(v) && DATE_COL.test(k)) { const [y, m, d] = v.split('-').map(Number); return new Date(y, m - 1, d); }
    if (typeof v === 'string' && STAMP_COL.test(k) && /^\d{4}-\d\d-\d\dT/.test(v)) return new Date(v);
    return v;
  });
}
function appendRows(name, objs) {
  if (!objs.length) return;
  const s = sheet(name), h = ensureCols(s, Object.keys(Object.assign({}, ...objs)));
  const at = lastDataRow(s, h.length) + 1;
  if (at + objs.length - 1 > s.getMaxRows()) s.insertRowsAfter(s.getMaxRows(), at + objs.length - 1 - s.getMaxRows());
  h.forEach((k, i) => { if (TEXT_COL.test(k) || TIME_COL.test(k)) s.getRange(at, i + 1, objs.length, 1).setNumberFormat('@'); });
  s.getRange(at, 1, objs.length, h.length).setValues(objs.map(o => toRow(h, o)));
  // Formula columns (Members: Titles / Top finishes on record; Venues: Tournaments on record / Last used) carry on into new rows.
  if (at > 2) { const f = s.getRange(at - 1, 1, 1, h.length).getFormulasR1C1()[0];
    f.forEach((x, i) => { if (x && !(h[i] in objs[0])) s.getRange(at, i + 1, objs.length, 1).setFormulaR1C1(x); }); }
  // New rows go at the bottom; sort only when one is older than the row above it (a past or in-between date).
  const k = (DATE_SORT[name] || [])[0], c = h.indexOf(k);
  if (c >= 0 && at > 2) { const prev = cellOut(s.getRange(at - 1, c + 1).getValues()[0][0], k); if (objs.some(o => String(o[k] || '') < String(prev || ''))) sortTab(name); }
}
// Last row with data in the tab's own columns (a box to the right, like Pots' "Current", doesn't count).
function lastDataRow(s, w) { const n = s.getLastRow(); if (n < 2) return 1; const v = s.getRange(2, 1, n - 1, w).getValues();
  for (let i = v.length - 1; i >= 0; i--) if (v[i].some(x => x !== '' && x !== null)) return i + 2; return 1; }
function sortTab(name) {
  const s = SpreadsheetApp.getActive().getSheetByName(name); if (!s || !DATE_SORT[name]) return;
  const h = dataHeaders(s), n = lastDataRow(s, h.length) - 1, by = DATE_SORT[name].map(k => h.indexOf(k)).filter(i => i >= 0);
  if (n > 1 && by.length) s.getRange(2, 1, n, h.length).sort(by.map(i => ({ column: i + 1, ascending: true })));
}
// Rows whose formulas must survive (Members, Venues) are only ever updated column by column, never rewritten whole.
function upsert(name, keyCol, keyVal, obj) {
  obj = Object.fromEntries(Object.entries(obj).filter(([, v]) => v !== undefined)); // leave cells the site didn't send alone
  const s = sheet(name), h = ensureCols(s, Object.keys(obj)), kc = h.indexOf(keyCol), n = lastDataRow(s, h.length) - 1;
  const keys = n > 0 ? s.getRange(2, kc + 1, n, 1).getValues().map(r => cellOut(r[0])) : [];
  const i = keys.findIndex(k => String(k) === String(keyVal));
  if (i < 0) { appendRows(name, [Object.assign({ [keyCol]: keyVal }, obj)]); return; }
  Object.keys(obj).forEach(k => { const c = h.indexOf(k); if (c < 0) return; const cell = s.getRange(i + 2, c + 1);
    if (TEXT_COL.test(k) || TIME_COL.test(k)) cell.setNumberFormat('@'); cell.setValue(toRow([k], { [k]: obj[k] })[0]); });
}
function deleteWhere(name, test) {
  const s = sheet(name), rows = readTabRaw(s);
  for (let i = rows.length - 1; i >= 0; i--) if (test(rows[i])) s.deleteRow(i + 2);
}
function replaceWhere(name, test, objs) { deleteWhere(name, test); appendRows(name, objs); }
function readTabRaw(s) {
  const h = dataHeaders(s), n = s.getLastRow() - 1;
  if (n < 1) return [];
  return s.getRange(2, 1, n, h.length).getValues().map(r => { const o = {}; h.forEach((k, i) => o[k] = cellOut(r[i], k)); return o; });
}
// Check-ins: "Handicap" is ALWAYS worked out from the average with the Settings formula (Rule 12: 90% of (220 - average),
// lowest average 125). A handicap is never set by hand (Greg, Nov 28).
function hcpRule() {
  const s = SpreadsheetApp.getActive().getSheetByName('Settings'), v = {};
  if (s && s.getLastRow() > 1) readTabRaw(s).forEach(r => { v[r['Setting']] = r['Value']; });
  const n = (k, d) => v[k] === '' || v[k] == null || isNaN(+v[k]) ? d : +v[k];
  return { base: n('Handicap: base average', 220), pct: n('Handicap: percent', 90), min: n('Handicap: lowest average', 125) };
}
function fillHdcp(r, H) {
  r['Handicap'] = hcpOf(r['Average'], H);
  delete r['Hdcp from'];
  return r;
}
// Fills in Handicap on every Check-ins row (only that column is written).
function fillAllHdcp() {
  const s = SpreadsheetApp.getActive().getSheetByName('Check-ins'); if (!s || s.getLastRow() < 2) return;
  ensureCols(s, ['Handicap']);
  const h = headers(s), hc = h.indexOf('Handicap'), H = hcpRule(), rows = readTabRaw(s);
  s.getRange(2, hc + 1, rows.length, 1).setValues(rows.map(r => [fillHdcp(Object.assign({}, r), H)['Handicap']]));
}
function hcpOf(avg, H) { avg = +avg || 0; return avg ? Math.trunc((H.base - Math.max(H.min || 0, avg)) * H.pct / 100) + 0 : ''; }
// Members "Hdcp" = the worked-out handicap for every member (only that column is written).
function fillMembersHdcp() {
  const s = SpreadsheetApp.getActive().getSheetByName('Members'); if (!s || s.getLastRow() < 2) return;
  ensureCols(s, ['Hdcp']);
  const h = headers(s), c = h.indexOf('Hdcp'), H = hcpRule(), rows = readTabRaw(s);
  s.getRange(2, c + 1, rows.length, 1).setValues(rows.map(r => [hcpOf(r['Average'], H)]));
}
// Someone types in the sheet itself: a new Average (Members or Check-ins) or a new formula on Settings updates the handicaps.
// (Simple trigger: runs on its own in this sheet, no setup needed.)
function onEdit(e) {
  try {
    const s = e.range.getSheet(), n = s.getName(); if (e.range.getRow() < 2 && n !== 'Settings') return;
    if (n === 'Settings') { fillAllHdcp(); fillMembersHdcp(); return; }
    if (n !== 'Members' && n !== 'Check-ins') return;
    const h = headers(s), a = h.indexOf('Average') + 1, out = h.indexOf(n === 'Members' ? 'Hdcp' : 'Handicap') + 1;
    if (a < 1 || out < 1) return;
    const c1 = e.range.getColumn(), c2 = c1 + e.range.getNumColumns() - 1;
    if ((a < c1 || a > c2) && (out < c1 || out > c2)) return; // only an Average edit (or someone typing over the handicap)
    const r1 = Math.max(2, e.range.getRow()), nr = e.range.getRow() + e.range.getNumRows() - r1; if (nr < 1) return;
    const H = hcpRule(), avgs = s.getRange(r1, a, nr, 1).getValues();
    s.getRange(r1, out, nr, 1).setValues(avgs.map(([v]) => [hcpOf(v, H)]));
  } catch (err) { console.error('onEdit: ' + err); }
}
/* ---------- Nov 28 sheet QC (Greg: every value in one place, each page reading the right tab) ---------- */
const isoV = x => x instanceof Date ? Utilities.formatDate(x, tz(), 'yyyy-MM-dd') : String(x || '').slice(0, 10);
// Greg (Nov 28): row 1 looks the same on every tab: dark blue fill, white bold text, on every column with a header.
const HDR_BG = '#1f3a5f';
function styleHeader(s) { const w = s.getLastColumn(); if (w < 1) return; const h = headers(s);
  h.forEach((k, i) => { const c = s.getRange(1, i + 1); if (k) c.setBackground(HDR_BG).setFontColor('#ffffff').setFontWeight('bold').setVerticalAlignment('middle').setWrap(true); else c.setBackground(null); });
  if (s.getFrozenRows() < 1) s.setFrozenRows(1); }
// The Read me tab describes every tab as it is now.
const README = [
  ['Tab', 'What it holds', 'Website pages that use it'],
  ['Schedule', 'One row per tournament date: date, center, city, squad times, event note, invite only. The only place these live.', 'Home (next tournament), Schedule, Setup squad times, every page that names a center. Staff add or change upcoming dates on Setup.'],
  ['Tournaments', 'One row per date for that day only. Venue (column B) is looked up from Schedule. Then entries, total paid, cut, games bowled / that count, check-in open, closed squads, squads opened early, lanes out of service, setup saved / confirmed. The center is on Schedule; the winner is the 1st place row on Results.', 'Desk and phones (check-in open, closed squads), Results totals. Written by Setup, the Desk and Finalize day.'],
  ['Results', 'Finishing places: date, place, bowler, total, handicap, bonus pins, prize.', 'Results, Wall of Champions, home champion, search. Finalize day adds the day\'s rows.'],
  ['Members', 'One row per bowler. Hdcp is always worked out from Average with the Settings formula (never typed). Photo link is the bowler\'s one photo. Phone and Email never leave this sheet.', 'Desk, check-in, Bowlers, Standings, TV.'],
  ['Jackpot Winners', 'Front-3/4/5, Golden Shot (Front-6), 9-Tap Jackpot (Front-7), Middle-7/8 and Progressive payouts.', 'Results > Jackpot Winners.'],
  ['Pots', 'One row per Tour email or staff change: 9-Tap Jackpot and Progressive Pot. The newest row is current; the box at the right shows it (formulas).', 'Home page pots, flyer. Setup > Tournament adds a row.'],
  ['BOTY', 'Bowler of the Year standings by season, with the date they are as of.', 'Bowler of the Year.'],
  ['Recaps', 'Subject and story of each Tour email recap.', 'Results (champion story), home champion card.'],
  ['Venues', 'Bowling centers: address, phone, lanes, lane order, bowlers per lane, bowlers per even lane (blank = same; Lucky Strike 3 odd / 2 even), max when full (applies to every lane), how to fill. Tournaments on record and Last used are formulas over Schedule.', 'Schedule (address, phone), Setup > Venues.'],
  ['Check-ins', 'Filled by the website on tournament day. Name, average and bonus pins are copied on purpose: they record what was true that day. Kept after Finalize (never wiped); a finished season moves to its archive file (see Archive).', 'Desk, phones, Scores, Standings, TV.'],
  ['Scores', 'Filled by the website as rovers enter scores. Every game is kept after Finalize; Results holds only the totals. A finished season moves to its archive file (see Archive).', 'Scores, Standings, TV (reads only this tab).'],
  ['Settings', 'Tour-wide values: entry fees, check-in minutes, handicap formula, dues, website, demo mode.', 'Setup > Tour, every handicap.'],
  ['Averages log', 'One row per bowler per finalized day: the games and scratch pins that day added to their Tour games and Tour pins on Members. Reopen takes a day back out; finalizing again replaces it, so no day counts twice.', 'None (a record). Members > Average is Tour pins / Tour games, rounded down, once a bowler has the Settings value "Averages: minimum games" (3 if blank).'],
  ['Archive', 'Each January, last season\'s Check-ins and Scores move by themselves (checked on the 15th of each month; it only acts once a year, and emails you if a day still needs Finalize). 9 Tap Tour > Archive a season (sheet menu) does it by hand. It moves that year\'s Check-ins and Scores to their own file, "9 Tap Tour Data <year>", in the same folder, and adds "Archive <year>" (the file id) to Settings. Everything else stays here. A file holds 10 million cells; the Tour adds about 350,000 a season, so this is about speed, not running out.', 'Desk, Scores and Standings read an archived day from its file automatically; it can\'t be changed. Averages don\'t need old scores (Tour games / Tour pins on Members).'],
  ['Note', 'Real data only: blank means we don\'t have the real value yet (demo check-ins are tagged Sample). Staff change data through the website, not here. Updated Dec 2, 2026.', '']
];
function fixReadme() {
  const P = PropertiesService.getScriptProperties(); if (P.getProperty('readme7')) return;
  const ss = SpreadsheetApp.getActive(), s = ss.getSheetByName('Read me') || ss.insertSheet('Read me', 0);
  s.clearContents(); s.getRange(1, 1, README.length, 3).setValues(README).setWrap(true).setVerticalAlignment('top'); styleHeader(s);
  P.setProperty('readme7', '1');
}
function rowsFor(rows, date) { return (rows || []).map(r => Object.assign({}, r, { 'Date': date })); }
