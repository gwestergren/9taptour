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
// Old JSON copy columns (removed Nov 28: every value now has its own column, and the site rebuilds the setup from them).
const SETUP_JSON = 'Setup (site data)', VENUE_JSON = 'Format (site data)';
// Members tab (Greg, Nov 28): columns Member #, First name, Nickname, Last name, Full name, Average, Hdcp, Bonus pins, then the rest.
// "Hdcp" always shows the handicap the system works out from Average (Settings formula); it is never typed in by hand (Greg, Nov 28).
const MEM_ALIAS = {};
const MEM_ORDER = ['Member #', 'First name', 'Nickname', 'Last name', 'Full name', 'Average', 'Hdcp', 'Bonus pins'];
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
// Tidy of the Members tab (one time): the City column is removed, header "Nickname / other names" becomes "Nicknames", and each cell keeps only
// names that aren't already the bowler's first or last name ("Steve Nolan" for Steven Nolan -> "Steve").
function nickClean(first, last, str) {
  const k = w => w.toLowerCase().replace(/[^a-z0-9']/g, ''), own = new Set((first + ' ' + last).split(/\s+/).map(k).filter(Boolean).concat(['jr', 'sr', 'ii', 'iii'])), seen = new Set();
  return String(str || '').split(/[,;()\/]+/).map(p => /^\s*(jr|sr|ii|iii)\.?\s*$/i.test(p) && !(first + ' ' + last).split(/\s+/).map(k).includes(k(p)) ? p.trim() : p.split(/\s+/).filter(w => k(w) && !own.has(k(w))).join(' ').trim())
    .filter(p => p && !seen.has(p.toLowerCase()) && seen.add(p.toLowerCase())).join(', ');
}
// One-time: the schedule moves from the Tournaments tab to its own Schedule tab (Greg, Nov 27). Tournaments keeps each
// tournament's setup and results; Schedule is the list of dates the site shows.
function fixSchedule() {
  const ss = SpreadsheetApp.getActive(); if (ss.getSheetByName('Schedule')) return;
  const sh = ss.insertSheet('Schedule'), H = ['Date', 'Venue', 'City', 'Squad times', 'Event / note', 'Invite only'];
  sh.getRange(1, 1, 1, H.length).setValues([H]);
  const rows = readTab('Tournaments').filter(r => r['Date'] && String(r['Squad times'] || '').trim()).sort((a, b) => String(a['Date']).localeCompare(String(b['Date'])));
  if (rows.length) sh.getRange(2, 1, rows.length, H.length).setValues(rows.map(r => [r['Date'], r['Center'] || '', r['City'] || '', r['Squad times'], r['Event / note'] || '', r['Invite only'] || '']));
}
// One-time: past schedule (real dates and venues 2016-2021, 2023-2026 from the old site and the Tour's emails; 2022 isn't known).
// Rows: [Date, Venue, City, Squad times, Event / note, Invite only]. Dates already on the tab are left alone.
const SCHED_PAST = [["2016-01-09","Bowlero Lanes","Lakewood","","Doubles",""],["2016-01-16","Pacific Lanes","","","",""],["2016-01-23","Secoma Lanes","","","",""],["2016-02-06","West Seattle Bowl","","","",""],["2016-02-13","Kent Bowl","","","",""],["2016-02-20","Daffodil Bowl","","","",""],["2016-02-27","Bowlero Lanes","Lakewood","","",""],["2016-03-05","HiLine Lanes","","","",""],["2016-03-12","Skyway Park Bowl","","","",""],["2016-03-19","Narrows Plaza","","","1st Quarter Championship",""],["2016-04-02","Roxbury Lanes","","","",""],["2016-04-09","Secoma Lanes","","","",""],["2016-04-16","Paradise Bowl","","","",""],["2016-04-23","Kent Bowl","","","",""],["2016-04-30","West Seattle Bowl","","","",""],["2016-05-07","Bowlero Lanes","Lakewood","","",""],["2016-05-14","HiLine Lanes","","","",""],["2016-05-28","Secoma Lanes","","","2nd Quarter Championship",""],["2016-06-04","Daffodil Bowl","","","",""],["2016-06-11","Skyway Park Bowl","","","",""],["2016-06-18","Pacific Lanes","","","Doubles",""],["2016-07-09","Roxbury Lanes","","","",""],["2016-07-16","Narrows Plaza","","","",""],["2016-07-23","West Seattle Bowl","","","",""],["2016-07-30","Paradise Bowl","","","",""],["2016-08-06","Bowlero Lanes","Lakewood","","",""],["2016-08-13","HiLine Lanes","","","",""],["2016-08-20","Secoma Lanes","","","",""],["2016-08-27","Skyway Park Bowl","","","",""],["2016-09-03","Kent Bowl","","","3rd Quarter Championship",""],["2016-09-10","Narrows Plaza","","","",""],["2016-09-17","Roxbury Lanes","","","",""],["2016-10-01","Daffodil Bowl","","","",""],["2016-10-08","West Seattle Bowl","","","",""],["2016-10-15","Kenmore Lanes","Kenmore","","",""],["2016-10-22","Bowlero Lanes","Lakewood","","",""],["2016-10-29","HiLine Lanes","","","",""],["2016-11-05","Skyway Park Bowl","","","",""],["2016-11-12","Paradise Bowl","","","",""],["2016-11-19","HiLine Lanes","","","",""],["2016-12-03","Narrows Plaza","","","",""],["2016-12-10","Secoma Lanes","","","",""],["2016-12-17","Bowlero Lanes","Lakewood","","Year End Championship",""],["2017-01-07","Roxbury Lanes","","","Doubles",""],["2017-01-14","Pacific Lanes","","","",""],["2017-01-21","Narrows Plaza","","","",""],["2017-01-27","Gold Coast","","","3-Region Tournament",""],["2017-02-11","Skyway Park Bowl","","","",""],["2017-02-18","Daffodil Bowl","","","",""],["2017-02-25","Secoma Lanes","","","",""],["2017-03-04","HiLine Lanes","","","",""],["2017-03-11","Pacific Lanes","","","",""],["2017-03-18","Kenmore Lanes","Kenmore","","",""],["2017-04-02","Secoma Lanes","","","1st Quarter Championship",""],["2017-04-08","Paradise Bowl","","","",""],["2017-04-15","Skyway Park Bowl","","","",""],["2017-04-22","HiLine Lanes","","","",""],["2017-04-29","Narrows Plaza","","","",""],["2017-05-13","Daffodil Bowl","","","",""],["2017-05-20","Roxbury Lanes","","","",""],["2017-06-03","Bowlero Lanes","Lakewood","","",""],["2017-06-10","HiLine Lanes","","","",""],["2017-06-17","Secoma Lanes","","","Doubles",""],["2017-06-24","Narrows Plaza","","","",""],["2017-07-15","Kenmore Lanes","Kenmore","","",""],["2017-07-22","Pacific Lanes","","","",""],["2017-07-29","Skyway Park Bowl","","","",""],["2017-08-05","Daffodil Bowl","","","",""],["2017-08-12","Paradise Bowl","","","",""],["2017-08-19","Secoma Lanes","","","",""],["2017-08-26","Roxbury Lanes","","","",""],["2017-09-02","Narrows Plaza","","","3rd Quarter Championship",""],["2017-09-16","HiLine Lanes","","","",""],["2017-09-23","Bowlero Lanes","Lakewood","","",""],["2017-09-30","Pacific Lanes","","","",""],["2017-10-07","Acme Bowl","","","",""],["2017-10-14","Bowlero Lanes","Lakewood","","",""],["2017-10-28","Daffodil Bowl","","","",""],["2017-11-04","Skyway Park Bowl","","","",""],["2017-11-11","Paradise Bowl","","","",""],["2017-11-18","Secoma Lanes","","","",""],["2017-11-25","Narrows Plaza","","","",""],["2017-12-02","Bowlero Lanes","Lakewood","","",""],["2017-12-16","HiLine Lanes","","","Year End Championship",""],["2018-01-06","Secoma Lanes","","","Doubles",""],["2018-01-13","Pacific Lanes","","","",""],["2018-01-20","Skyway Park Bowl","","","",""],["2018-01-28","Gold Coast","","","3-Region Tournament",""],["2018-02-03","Bowlero Lanes","Lakewood","","",""],["2018-02-17","Kenmore Lanes","Kenmore","","",""],["2018-02-24","HiLine Lanes","","","",""],["2018-03-03","Hi Joy Bowl","Port Orchard","","",""],["2018-03-10","Secoma Lanes","","","",""],["2018-03-17","Kent Bowl","","","1st Quarter Championship",""],["2018-03-31","Bowlero Lanes","Lakewood","","",""],["2018-04-07","Roxbury Lanes","","","",""],["2018-04-14","Daffodil Bowl","","","",""],["2018-04-21","Pacific Lanes","","","",""],["2018-04-28","Paradise Bowl","","","",""],["2018-05-12","HiLine Lanes","","","",""],["2018-05-19","Skyway Park Bowl","","","",""],["2018-05-26","Secoma Lanes","","","2nd Quarter Championship",""],["2018-06-02","Narrows Plaza","","","",""],["2018-06-09","Kenmore Lanes","Kenmore","","",""],["2018-06-16","Pacific Lanes","","","Doubles",""],["2018-06-23","Daffodil Bowl","","","",""],["2018-07-14","Roxbury Lanes","","","",""],["2018-07-21","Hi Joy Bowl","Port Orchard","","",""],["2018-07-28","Paradise Bowl","","","",""],["2018-08-04","Pacific Lanes","","","",""],["2018-08-11","Secoma Lanes","","","",""],["2018-08-18","Kent Bowl","","","",""],["2018-08-26","HiLine Lanes","","","",""],["2018-09-01","Daffodil Bowl","","","3rd Quarter Championship",""],["2018-09-08","Skyway Park Bowl","","","",""],["2018-09-15","Nob Hill Lanes","","","",""],["2018-09-29","Narrows Plaza","","","",""],["2018-10-06","HiLine Lanes","","","",""],["2018-10-13","Pacific Lanes","","","",""],["2018-10-20","Daffodil Bowl","","","",""],["2018-10-28","Kenmore Lanes","Kenmore","","",""],["2018-11-03","Kent Bowl","","","",""],["2018-11-10","Paradise Bowl","","","",""],["2018-11-17","Secoma Lanes","","","",""],["2018-11-24","Narrows Plaza","","","",""],["2018-12-01","Bowlero Lanes","Lakewood","","",""],["2018-12-08","Pacific Lanes","","","",""],["2018-12-15","Narrows Plaza","","","Year End Championship",""],["2019-01-05","Secoma Lanes","","","Doubles",""],["2019-01-12","Skyway Park Bowl","","","",""],["2019-01-19","Bowlero Lanes","Lakewood","","",""],["2019-01-25","Gold Coast","","","3-Region Tournament",""],["2019-02-02","HiLine Lanes","","","",""],["2019-02-16","Kenmore Lanes","Kenmore","","",""],["2019-02-23","Daffodil Bowl","","","",""],["2019-03-09","Secoma Lanes","","","",""],["2019-03-16","Narrows Plaza","","","",""],["2019-03-23","Kent Bowl","","","1st Quarter Championship",""],["2019-03-30","Pacific Lanes","","","",""],["2019-04-06","Roxbury Lanes","","","",""],["2019-04-13","Bowlero Lanes","Lakewood","","",""],["2019-04-27","HiLine Lanes","","","",""],["2019-05-04","Skyway Park Bowl","","","",""],["2019-05-11","Narrows Plaza","","","",""],["2019-05-18","Daffodil Bowl","","","",""],["2019-05-25","Secoma Lanes","","","2nd Quarter Championship",""],["2019-06-01","Kenmore Lanes","Kenmore","","",""],["2019-06-08","Bowlero Lanes","Lakewood","","",""],["2019-06-15","Kent Bowl","","","Dad's Day Doubles",""],["2019-06-22","Bowlero Lynnwood","","","",""],["2019-07-13","Narrows Plaza","","","",""],["2019-07-20","Secoma Lanes","","","",""],["2019-07-27","HiLine Lanes","","","",""],["2019-08-03","Bowlero South Seattle","","","",""],["2019-08-10","Secoma Lanes","","","",""],["2019-08-24","Skyway Park Bowl","","","",""],["2019-09-01","Secoma Lanes","","","3rd Quarter Championship",""],["2019-09-07","Narrows Plaza","","","",""],["2019-09-14","Kenmore Lanes","Kenmore","","",""],["2019-09-28","Kent Bowl","","","",""],["2019-10-05","Bowlero Lanes","Lakewood","","",""],["2019-10-12","Bowlero Lynnwood","","","",""],["2019-10-20","Bowlero Acme","","","",""],["2019-10-26","Narrows Plaza","","","",""],["2019-11-02","Angel of the Winds","Arlington","","",""],["2019-11-09","Paradise Bowl","","","",""],["2019-11-16","Secoma Lanes","","","",""],["2019-11-23","HiLine Lanes","","","",""],["2019-12-01","Bowlero Lanes","Lakewood","","",""],["2019-12-07","Skyway Park Bowl","","","",""],["2019-12-14","Secoma Lanes","","","Year End Championship",""],["2020-01-04","HiLine Lanes","","","Doubles",""],["2020-01-11","Bowlero Lynnwood","","","",""],["2020-01-18","Secoma Lanes","","","",""],["2020-01-26","Gold Coast","","","3-Region Tournament",""],["2020-02-01","Kenmore Lanes","Kenmore","","",""],["2020-02-15","Narrows Plaza","","","",""],["2020-02-22","Bowlero Acme","","","",""],["2020-02-29","Bowlero Lynnwood","","","",""],["2020-03-07","Skyway Park Bowl","","","",""],["2020-09-20","Narrows Plaza","","","",""],["2020-10-25","Narrows Plaza","","","3rd Quarter Championship",""],["2021-02-21","Narrows Plaza","","","2020 Year End Championship",""],["2021-03-28","Narrows Plaza","","","",""],["2021-04-10","HiLine Lanes","","","",""],["2021-04-17","Kenmore Lanes","Kenmore","","",""],["2021-04-24","Skyway Park Bowl","","","",""],["2021-05-01","Bowlero South Seattle","","","",""],["2021-05-08","HiLine Lanes","","","",""],["2021-05-15","Secoma Lanes","","","",""],["2021-05-29","Secoma Lanes","","","",""],["2021-06-05","Narrows Plaza","","","",""],["2021-06-12","Daffodil Bowl","","","",""],["2021-06-19","Kent Bowl","","","",""],["2021-06-26","HiLine Lanes","","","",""],["2021-07-10","Bowlero Lynnwood","","","",""],["2021-07-17","Bowlero South Seattle","","","",""],["2021-07-24","Kenmore Lanes","Kenmore","","",""],["2021-07-31","Daffodil Bowl","","","",""],["2021-08-07","Narrows Plaza","","","",""],["2021-08-14","Secoma Lanes","","","",""],["2021-08-21","Bowlero Lanes","Lakewood","","",""],["2021-08-28","HiLine Lanes","","","",""],["2021-09-05","Daffodil Bowl","","","",""],["2021-09-18","Bowlero South Seattle","","","",""],["2021-09-25","Narrows Plaza","","","",""],["2021-10-02","Skyway Park Bowl","","","",""],["2021-10-09","Bowlero Lanes","Lakewood","","",""],["2021-10-16","Bowlero Lynnwood","","","",""],["2021-10-23","Kent Bowl","","","",""],["2021-10-30","Kenmore Lanes","Kenmore","","",""],["2021-11-13","Bowlero Lanes","Lakewood","","",""],["2021-11-20","Narrows Plaza","","","",""],["2021-11-27","Daffodil Bowl","","","",""],["2021-12-04","Secoma Lanes","","","",""],["2021-12-11","Skyway Park Bowl","","","",""],["2021-12-18","Bowlero Lanes","Lakewood","","Year End Championship",""],["2023-01-07","Hi Joy Bowl","Port Orchard","","Kick-Off",""],["2023-01-21","Bowlero Lanes","Lakewood","","",""],["2023-01-28","Bowlero Lynnwood","","","",""],["2023-02-05","Kenmore Lanes","Kenmore","","",""],["2023-02-12","Daffodil Bowl","","","",""],["2023-02-18","Skyway Park Bowl","","","",""],["2023-02-25","Bowlero Lanes","Lakewood","","",""],["2023-03-12","Bowlero Lynnwood","","","",""],["2023-03-19","Bowlero Lanes","Lakewood","","",""],["2023-03-26","Kent Bowl","","","",""],["2023-04-02","Secoma Lanes","","","",""],["2023-04-15","Skyway Park Bowl","","","",""],["2023-04-22","Bowlero Lanes","Lakewood","","",""],["2023-04-30","Roxbury Lanes","","","",""],["2023-05-07","Bowlero Lynnwood","","","",""],["2023-05-13","Bowlero Acme","","","",""],["2023-05-21","Daffodil Bowl","","","",""],["2023-05-27","Bowlero Lanes","Lakewood","","",""],["2023-06-03","Skyway Park Bowl","","","",""],["2023-06-11","Secoma Lanes","","","2nd Quarter Championship",""],["2023-06-17","Kenmore Lanes","Kenmore","","",""],["2023-06-24","Hi Joy Bowl","Port Orchard","","",""],["2023-07-16","Bowlero Lynnwood","","","",""],["2023-07-29","Bowlero Lanes","Lakewood","","",""],["2023-08-06","Bowlero Acme","","","",""],["2023-08-12","Secoma Lanes","","","",""],["2023-08-20","Paradise Bowl","","","",""],["2023-08-26","Angel of the Winds","Arlington","","",""],["2023-09-03","Daffodil Bowl","","","",""],["2023-09-17","Kenmore Lanes","Kenmore","","",""],["2023-09-23","Bowlero Lanes","Lakewood","","",""],["2023-09-30","Skyway Park Bowl","","","",""],["2023-10-08","Bowlero Lynnwood","","","",""],["2023-10-15","Bowlero Acme","","","",""],["2023-10-22","Hi Joy Bowl","Port Orchard","","",""],["2023-10-29","Bowlero Paradise","Parkland","","",""],["2023-11-11","Bowlero Lanes","Lakewood","","",""],["2023-11-18","Skyway Park Bowl","","","",""],["2023-11-26","Daffodil Bowl","","","",""],["2023-12-03","Secoma Lanes","","","",""],["2023-12-10","Kenmore Lanes","Kenmore","","",""],["2023-12-17","Bowlero Lanes","Lakewood","","Year End Championship",""],["2024-01-06","Bowlero Lanes","Lakewood","","Kick-Off",""],["2024-01-14","Tech City Bowl","","","",""],["2024-01-21","Paradise Bowl","","","",""],["2024-01-28","Kent Bowl","","","",""],["2024-02-03","Hi Joy Bowl","Port Orchard","","",""],["2024-02-11","Daffodil Bowl","","","",""],["2024-02-18","Bowlero Lynnwood","","","",""],["2024-02-25","Bowlero Acme","","","",""],["2024-03-10","Angel of the Winds","Arlington","","",""],["2024-03-17","Bowlero Paradise","Parkland","","",""],["2024-03-24","Secoma Lanes","","","",""],["2024-03-31","Bowlero Lanes","Lakewood","","1st Quarter Championship",""],["2024-04-07","Tech City Bowl","","","",""],["2024-04-14","Bowlero Lanes","Lakewood","","",""],["2024-04-21","Bowlero Acme","","","",""],["2024-04-27","Kenmore Lanes","Kenmore","","",""],["2024-05-12","Bowlero Lanes","Lakewood","","",""],["2024-05-18","Bowlero Paradise","Parkland","","",""],["2024-05-26","Bowlero Lanes","Lakewood","","",""],["2024-06-02","Daffodil Bowl","","","",""],["2024-06-08","Hi Joy Bowl","Port Orchard","","",""],["2024-06-15","Bowlero Paradise","Parkland","","Father's Day Doubles",""],["2024-06-23","Secoma Lanes","","","2nd Quarter Championship",""],["2024-06-30","Gold Coast","","","Multi-Region Tournament",""],["2024-07-21","Daffodil Bowl","","","",""],["2024-07-27","Bowlero Lynnwood","","","",""],["2024-08-03","Bowlero Lanes","Lakewood","","",""],["2024-08-11","Bowlero Acme","","","",""],["2024-08-17","Secoma Lanes","","","",""],["2024-08-24","Kenmore Lanes","Kenmore","","",""],["2024-09-01","Daffodil Bowl","","","",""],["2024-09-15","Angel of the Winds","Arlington","","",""],["2024-09-21","Bowlero Paradise","Parkland","","",""],["2024-09-29","Hi Joy Bowl","Port Orchard","","",""],["2024-10-06","Bowlero Lanes","Lakewood","","",""],["2024-10-13","Bowlero Lynnwood","","","",""],["2024-10-20","Bowlero Acme","","","",""],["2024-10-27","Kent Bowl","","","",""],["2024-11-09","Bowlero Paradise","Parkland","","",""],["2024-11-17","Kenmore Lanes","Kenmore","","",""],["2024-11-23","Hi Joy Bowl","Port Orchard","","",""],["2024-12-01","Daffodil Bowl","","","",""],["2024-12-08","Secoma Lanes","","","",""],["2024-12-15","Angel of the Winds","Arlington","","",""],["2024-12-21","Bowlero Lanes","Lakewood","","",""],["2025-01-12","Bowlero Paradise","Parkland","","",""],["2025-01-19","Bowlero Acme","","","",""],["2025-01-26","Bowlero Lynnwood","","","",""],["2025-02-01","Bowlero Acme","","","",""],["2025-02-09","Daffodil Bowl","","","",""],["2025-02-16","Bowlero Lanes","Lakewood","","",""],["2025-02-22","Kenmore Lanes","Kenmore","","",""],["2025-03-01","Bowlero Paradise","Parkland","","",""],["2025-03-16","Secoma Lanes","","","",""],["2025-03-22","Hi Joy Bowl","Port Orchard","","",""],["2025-03-29","Bowlero Acme","","","",""],["2025-04-05","Kent Bowl","","","",""],["2025-04-12","Bowlero Lanes","Lakewood","","",""],["2025-04-20","Bowlero Lynnwood","","","",""],["2025-04-27","West Seattle Bowl","","","",""],["2025-05-10","Angel of the Winds","Arlington","","",""],["2025-05-17","Bowlero Paradise","Parkland","","",""],["2025-05-24","Secoma Lanes","","","",""],["2025-06-01","Daffodil Bowl","","","",""],["2025-06-07","Kent Bowl","","","",""],["2025-06-14","Bowlero Lanes","Lakewood","","Doubles",""],["2025-06-22","Bowlero Acme","","","",""],["2025-06-29","Hi Joy Bowl","Port Orchard","","",""],["2025-07-19","Kenmore Lanes","Kenmore","","",""],["2025-07-26","Bowlero Paradise","Parkland","","",""],["2025-08-03","West Seattle Bowl","","","",""],["2025-08-10","Secoma Lanes","","","",""],["2025-08-17","Bowlero Lynnwood","","","",""],["2025-08-24","Kent Bowl","","","",""],["2025-08-30","Daffodil Bowl","","","",""],["2025-09-14","Bowlero Lanes","Lakewood","","",""],["2025-09-21","Bowlero Acme","","","",""],["2025-09-28","Hi Joy Bowl","Port Orchard","","",""],["2025-10-05","Kenmore Lanes","Kenmore","","",""],["2025-10-11","Bowlero Paradise","Parkland","","",""],["2025-10-19","West Seattle Bowl","","","",""],["2025-10-26","Angel of the Winds","Arlington","","",""],["2025-11-08","Bowlero Lanes","Lakewood","","",""],["2025-11-16","Bowlero Acme","","","",""],["2025-11-22","Bowlero Paradise","Parkland","","",""],["2025-11-30","Secoma Lanes","","","",""],["2025-12-07","Bowlero Lynnwood","","","",""],["2025-12-14","Bowlero Lanes","Lakewood","","",""],["2026-01-11","Bowlero Lanes","Lakewood","","",""],["2026-01-17","Kent Bowl","","","",""],["2026-01-25","All-Star Lanes","","","",""],["2026-02-01","Kenmore Lanes","Kenmore","","",""],["2026-02-08","Daffodil Bowl","","","",""],["2026-02-15","Lucky Strike","Lynnwood","","",""],["2026-02-21","Hi Joy Bowl","Port Orchard","","",""],["2026-03-01","Bowlero Acme","","","",""],["2026-03-08","Secoma Lanes","","","",""],["2026-03-15","Bowlero Paradise","Parkland","","",""],["2026-03-29","West Seattle Bowl","","","",""],["2026-04-04","Tower Lanes","","","",""],["2026-04-12","Bowlero Lanes","Lakewood","","",""],["2026-04-25","Hi Joy Bowl","Port Orchard","","",""],["2026-05-02","Angel of the Winds","Arlington","","",""],["2026-05-09","Bowlero Paradise","Parkland","","",""],["2026-05-24","Secoma Lanes","","","",""],["2026-05-30","Bowlero Lynnwood","","","",""],["2026-06-06","Bowlero Lanes","Lakewood","","",""],["2026-06-14","Kenmore Lanes","Kenmore","","",""],["2026-07-19","Bowlero Acme","","","",""],["2026-07-25","Bowlero Lanes","Lakewood","","",""],["2026-08-01","Secoma Lanes","","","",""],["2026-08-02","Secoma Lanes","","","",""],["2026-08-08","West Seattle Bowl","","","",""],["2026-08-15","Lucky Strike","Lynnwood","","",""],["2026-08-22","Westside Lanes","Olympia","","",""],["2026-08-29","Hi Joy Bowl","Port Orchard","","",""],["2026-09-06","Kent Bowl","","","",""],["2026-09-13","Bowlero Acme","","","",""],["2026-09-19","Bowlero Paradise","Parkland","","",""],["2026-10-04","Secoma Lanes","","","",""],["2026-10-11","Bowlero Lanes","Lakewood","","",""],["2026-10-18","West Seattle Bowl","","","",""],["2026-10-25","Kent Bowl","","","",""],["2026-11-01","Kenmore Lanes","Kenmore","10:00 AM, 12:00 PM, 2:00 PM","",""],["2026-11-07","Westside Lanes","Olympia","11:00 AM, 1:30 PM, 4:00 PM","Best 3 of 4",""],["2026-11-15","Bowlero Paradise","Parkland","10:00 AM, 12:30 PM, 3:00 PM","Veteran's Day Special",""],["2026-11-22","Angel of the Winds","Arlington","11:00 AM, 1:30 PM, 4:00 PM","",""],["2026-11-29","Lucky Strike","Lynnwood","11:00 AM, 1:00 PM, 3:00 PM","",""],["2026-12-06","Hi Joy Bowl","Port Orchard","10:00 AM, 12:00 PM, 2:00 PM","",""],["2026-12-13","Bowlero Lanes","Lakewood","9:00 AM","Year End Championship","Yes"]];
// One-time tidy of every tab (Greg, Nov 28): date columns become real dates shown as M/D/YYYY, "... at" columns real
// date-and-times (M/D/YYYY h:mm AM/PM), squad times plain text (so "9:00 AM" isn't turned into a time value).
// The formats are set on the whole column, so rows added later look the same. The Schedule tab is then sorted by date.
function fixDates() {
  const P = PropertiesService.getScriptProperties(); if (P.getProperty('dateFmt1')) return;
  const ymd = x => { const [y, m, d] = x.split('-').map(Number); return new Date(y, m - 1, d); };
  SpreadsheetApp.getActive().getSheets().forEach(s => {
    if (s.getLastRow() < 1 || s.getLastColumn() < 1) return;
    const h = headers(s), n = s.getLastRow() - 1, rows = Math.max(1, s.getMaxRows() - 1);
    const cols = h.map((k, i) => [k, i]).filter(([k]) => DATE_COL.test(k) || STAMP_COL.test(k) || TIME_COL.test(k));
    if (!cols.length) return;
    cols.forEach(([k, i]) => s.getRange(2, i + 1, rows, 1).setNumberFormat(TIME_COL.test(k) ? '@' : DATE_COL.test(k) ? 'M/d/yyyy' : 'M/d/yyyy h:mm AM/PM'));
    if (n < 1) return;
    cols.forEach(([k, i]) => { const rg = s.getRange(2, i + 1, n, 1), f = rg.getFormulas(), v = rg.getValues(); let ch = false;
      const out = v.map((r, j) => { let x = r[0]; if (f[j] && f[j][0]) return [f[j][0]];
        if (DATE_COL.test(k) && typeof x === 'string' && /^\d{4}-\d\d-\d\d$/.test(x.trim())) { x = ymd(x.trim()); ch = true; }
        else if (STAMP_COL.test(k) && typeof x === 'string' && /^\d{4}-\d\d-\d\dT/.test(x.trim()) && !isNaN(Date.parse(x))) { x = new Date(x.trim()); ch = true; }
        else if (TIME_COL.test(k) && x instanceof Date) { x = Utilities.formatDate(x, tz(), 'h:mm a'); ch = true; }
        else if (TIME_COL.test(k) && typeof x === 'number') { x = String(x); ch = true; }
        return [x]; });
      if (ch) rg.setValues(out); });
    if (s.getName() === 'Schedule' && n > 1) { const di = h.indexOf('Date'); if (di >= 0) s.getRange(2, 1, n, h.length).sort([{ column: di + 1, ascending: true }]); }
  });
  P.setProperty('dateFmt1', '1');
}
// One-time tidy-ups. Each runs on its own, so one failing never stops the site from reading or saving.
// They run once per FIX_VER, and only one request at a time: two requests tidying at once (no lock) is how the Members
// tab lost its Average column on Nov 28 (both removed "the City column", so the second one removed Average).
const FIX_VER = 'fix-2026-12-02f';
function runFixes() {
  let lock = null;
  try {
    const P = PropertiesService.getScriptProperties(); if (P.getProperty('fixVer') === FIX_VER) return;
    lock = LockService.getScriptLock(); if (!lock.tryLock(15000)) { lock = null; return; }
    if (P.getProperty('fixVer') === FIX_VER) return;
    let ok = true;
    [fixMembers, fixMemberCols, fixCheckinCity, fixSchedule, fixSchedulePast, fixBoty, fixDates, fixSetupCols, fixHcpSettings, fixSortAll, fixOneHome, fixPayouts, fixPayouts2, fixPayouts3, fixTextCols, fixPotsBox, fixTourVenue, fixHeaders, fixMemberOrder, fixNames2, fixHdcpFill, fixMemberAvgs, fixLuckyStrike, fixReadme, fixArchiveTimer].forEach(f => { try { f(); } catch (e) { ok = false; console.error(f.name + ': ' + e); } });
    if (ok) P.setProperty('fixVer', FIX_VER); // a fix that failed gets another try on the next request
  } catch (e) { console.error('runFixes: ' + e); }
  finally { if (lock) try { lock.releaseLock(); } catch (_) {} }
}
// One-time (Dec 1, Greg from Mark's notes): Lucky Strike has 40 lanes, start at lane 1, 3 bowlers on each odd lane and 2 on each even lane.
// "Bowlers per even lane" blank = same as Bowlers per lane (every other venue).
function fixLuckyStrike() {
  const P = PropertiesService.getScriptProperties(); if (P.getProperty('luckyStrike1')) return;
  const s = SpreadsheetApp.getActive().getSheetByName('Venues'); if (!s) return;
  ensureCols(s, ['Bowlers per even lane']);
  const row = readTabRaw(s).find(r => String(r['Venue'] || '').trim().toLowerCase() === 'lucky strike');
  upsert('Venues', 'Venue', row ? row['Venue'] : 'Lucky Strike', { 'City': row && row['City'] ? undefined : 'Lynnwood', 'Lanes (first)': 1, 'Lanes (last)': 40, 'Lane order': 'up', 'Bowlers per lane': 3, 'Bowlers per even lane': 2 });
  P.setProperty('luckyStrike1', '1');
}
// Handicap formula rows in Settings (Setup -> Tour): Rule 12 is 90% of (220 - average), lowest average 125.
function fixHcpSettings() {
  const ss = SpreadsheetApp.getActive(); let s = ss.getSheetByName('Settings');
  if (!s) { s = ss.insertSheet('Settings'); s.getRange(1, 1, 1, 2).setValues([['Setting', 'Value']]); }
  const have = readTabRaw(s).map(r => r['Setting']);
  [['Handicap: base average', 220], ['Handicap: percent', 90], ['Handicap: lowest average', 125]].forEach(([k, v]) => { if (have.indexOf(k) < 0) appendRows('Settings', [{ 'Setting': k, 'Value': v }]); });
}
// One-time (Nov 28): the JSON copy columns go. Values only they held move to real columns first:
// Tournaments: squads opened early, setup confirmed at, how to fill. Venues: how to fill.
function fixSetupCols() {
  const P = PropertiesService.getScriptProperties(); if (P.getProperty('setupCols1')) return;
  const fill = f => f === 'spread' ? 'One per lane, then wrap' : 'Fill each lane first';
  [['Tournaments', SETUP_JSON, 'Date'], ['Venues', VENUE_JSON, 'Venue']].forEach(([name, col, key]) => {
    const s = SpreadsheetApp.getActive().getSheetByName(name); if (!s) return;
    const ci = headers(s).indexOf(col); if (ci < 0) return;
    readTabRaw(s).forEach(r => { let o = null; try { o = JSON.parse(r[col] || 'null'); } catch (_) {} if (!o || !r[key]) return;
      const v = { 'How to fill': r['How to fill'] || fill(o.fill) };
      if (name === 'Tournaments') Object.assign(v, { 'Squads opened early': (o.forced || []).map(i => i + 1).join(', '), 'Setup confirmed at': o.confirmedSig ? (o.confirmedAt || r['Setup saved at'] || new Date().toISOString()) : '' });
      upsert(name, key, r[key], v); });
    s.deleteColumn(headers(s).indexOf(col) + 1);
  });
  P.setProperty('setupCols1', '1');
}
// One-time (Nov 28): Members gets an "Average" column (lost Nov 28) and "Hdcp" (was "Handicap override"), header "Nickname",
// and the columns go in Greg's order (MEM_ORDER). Columns are moved whole, so the formulas follow them; everything reads by header.
function fixMemberCols() {
  const P = PropertiesService.getScriptProperties(); if (P.getProperty('memCols3')) return;
  const s = SpreadsheetApp.getActive().getSheetByName('Members'); if (!s) return;
  const ren = { 'Avg': 'Average', 'Nicknames': 'Nickname', 'Nickname / other names': 'Nickname' };
  headers(s).forEach((k, i) => { if (ren[k] && headers(s).indexOf(ren[k]) < 0) s.getRange(1, i + 1).setValue(ren[k]); });
  ensureCols(s, MEM_ORDER);
  MEM_ORDER.forEach((k, i) => { const at = headers(s).indexOf(k); if (at >= 0 && at !== i) s.moveColumns(s.getRange(1, at + 1, s.getMaxRows(), 1), i + 1); });
  P.setProperty('memCols3', '1');
}
// One-time (Nov 28): the Check-ins tab has no City column (the Tour doesn't keep a bowler's city).
function fixCheckinCity() {
  const s = SpreadsheetApp.getActive().getSheetByName('Check-ins'); if (!s || s.getLastColumn() < 1) return;
  const ci = headers(s).indexOf('City'); if (ci >= 0) s.deleteColumn(ci + 1);
}
// One-time (Nov 28): every dated tab is put oldest-first (some were newest at the top).
function fixSortAll() {
  const P = PropertiesService.getScriptProperties(); if (P.getProperty('sortOld1')) return;
  Object.keys(DATE_SORT).forEach(sortTab);
  P.setProperty('sortOld1', '1');
}
function fixSchedulePast() {
  const s = SpreadsheetApp.getActive().getSheetByName('Schedule'); if (!s) return;
  const have = readTab('Schedule'); if (have.some(r => String(r['Date']) < '2025-01-01')) return;
  const got = new Set(have.map(r => String(r['Date']))), add = SCHED_PAST.filter(r => !got.has(r[0]));
  if (!add.length) return;
  appendRows('Schedule', add.map(r => ({ 'Date': r[0], 'Venue': r[1], 'City': r[2], 'Squad times': r[3], 'Event / note': r[4], 'Invite only': r[5] })));
  const n = s.getLastRow() - 1; if (n > 1) s.getRange(2, 1, n, s.getLastColumn()).sort([{ column: 1, ascending: true }]);
}
// One-time: the real 2026 BOTY standings (as of Aug 4, 2026, top 50 from the Tour's posted image) go on the BOTY tab.
const BOTY_2026 = [["Yanis Green", 482], ["Johnny Seng", 468], ["Dale Roberts Jr", 456], ["Samson Ibale", 437], ["Andy Snow", 431], ["Manuel Mason", 405], ["Paul Kelly", 381], ["Walt Dalrymple", 370], ["Stephanie Lanouette", 369], ["Alex Cady", 363], ["Earl Kleist", 352], ["Thang Duc Thai", 349], ["Steven Nolan", 340], ["Andrew Darr", 325], ["James Black", 319], ["Tina Tran", 304], ["Bill Hunter", 302], ["Keliikuewa Kalima-Marion", 301], ["Jay Pannette", 295], ["Derek Chan", 287], ["Jeffrey Price", 287], ["Joe Fincher Jr", 270], ["Oscar Gestoso", 269], ["Brett Harrison", 265], ["Jeremy Lanouette", 254], ["Red Mateo", 253], ["Rolando Liscano", 232], ["Robert Anderson", 232], ["Kris Koepke", 232], ["Skip Shear Jr", 231], ["Collin Dionne", 230], ["Jeremy Price", 228], ["Rene Malicdan", 227], ["Andrey Williams", 227], ["Terry Farr", 224], ["Marilyn Mateo", 222], ["James Mitchell", 221], ["L.C. Cofield", 216], ["Crisanta Williams", 217], ["Tong Nguyen", 212], ["Mark Clark", 210], ["Young Pettengill", 205], ["Thomas Donahue", 203], ["Joel Brown", 200], ["Ashley Kochel", 199], ["Austin Forrest", 197], ["Nicholas Pagdilao", 193], ["Jon Schneider", 192], ["Joshua Brown", 192]];
function fixBoty() {
  const s = SpreadsheetApp.getActive().getSheetByName('BOTY'); if (!s) return;
  if (readTab('BOTY').some(r => String(r['Season']) === '2026')) return;
  appendRows('BOTY', BOTY_2026.slice().sort((a, b) => b[1] - a[1]).map((x, i, A) => ({ 'Season': 2026, 'Rank': A.findIndex(y => y[1] === x[1]) + 1, 'Bowler': x[0], 'Points': x[1], 'As of': '2026-08-04', 'Source': 'Tour BOTY standings image (8/4/2026)' })));
}
function fixMembers() {
  const s = SpreadsheetApp.getActive().getSheetByName('Members'); if (!s) return;
  let h = headers(s); const c = h.indexOf('Nickname / other names');
  if (c >= 0) {
    const n = s.getLastRow() - 1, fi = h.indexOf('First name'), li = h.indexOf('Last name');
    if (n > 0) { const v = s.getRange(2, 1, n, h.length).getValues(); s.getRange(2, c + 1, n, 1).setValues(v.map(r => [nickClean(r[fi], r[li], r[c])])); }
    s.getRange(1, c + 1).setValue('Nickname');
  }
  const ci = headers(s).indexOf('City'); if (ci >= 0) s.deleteColumn(ci + 1); // the Tour doesn't keep a member's city
  dedupeMembers(s);
  drivePhotos(s);
  sortMembers(s);
}
// Same person twice ("Charles Daughery Jr" / "Charles Daughery Jr."): names that match once case, punctuation and spacing
// are ignored. Keeps one row (the one with a Member #), fills its blanks from the others, joins Nicknames / Found in / Notes,
// and renames the dropped spelling on the other tabs so the title counts still add up. Jr and Sr stay different people.
// Two different Member #s are never merged.
function rawKey(n) { return String(n || '').toLowerCase().replace(/[^a-z0-9 ]/g, '').replace(/\s+/g, ' ').trim(); }
function nameKey(n) { const k = rawKey(n); return SAME_PERSON[k] || k; }
// Different spellings Greg confirmed are one person (name key -> the key of the name to keep).
const SAME_PERSON = { 'jay panette': 'jay pannette', 'david pettengill sr': 'david pettengill', 'jr sabado': 'librado sabado', 'bill hunter': 'william hunter', 'andrew darr': 'andy darr', 'keliikuewa kalimamarion': 'lii kalimamarion', 'leroy cofield': 'lc cofield', 'robert anderson': 'bob anderson' };
// Member photos live in Greg's Drive folder 9taptour/images/members (copied there Nov 27), one per bowler, named
// <first-last>.jpg (a member # is added on the end if two members share a name). Photo links that still point
// at the website's img/ folder are switched to the Drive file.
const PHOTO_FOLDER = 'https://drive.google.com/drive/folders/1FUGpwZD3BHdoAtrH9wQgizEeJ4WF8CY5';
const DRIVE_PHOTOS = {
  'alex-cady': '18wuPSCjEHbKmhzRhN1IYFl_CRlSEUSTs',
  'ashley-kochel': '10CDIVYUVqBMzzsL_zc9RqKhAQhv1PpJM',
  'austin-forrest': '1YUNMWSr7g-Dfw3AdHtMPta5TAhMtxiuV',
  'brandon-parker': '1GqX0aaPLw-APiShBwWFsDFfaHsvOEiyd',
  'brian-ward': '18vWWYuPVq6gbmrApEs_Jor_QdD_CgmVy',
  'chandra-martinez': '15bv51Ff8s0o1h5tQFpl58TCjjUts1Fmp',
  'chanyn-pauole': '1J3Iwx5yVBHVVvSw1Csr8bXcYJb5ObKb0',
  'charles-daughery-jr': '1r-94mCEEIAs9SE08Iejf7RXe0mV84UOr',
  'david-pettengill': '1Sou0YmaY2-470M3Cx0CNlhtiaiOPe_EE',
  'david-sims': '1BY-MjhSJiJl3yn2zIcXYTu_X4nNHJQv0',
  'david-suom': '1oGerKUlJ6TqSuFBbgwLc9j10gEkwIoNz',
  'dean-hale-jr': '1QQAb8YQVt5MdVoxEZQOY5WaOHJQ_u5Dv',
  'dennis-latham': '1ZwF9pwtTm0PDH_HhAWKoF6Td2Md-dItE',
  'eddie-burdsall': '1H_1qCQYFy7fq_LsoqqxkWxMUbgYAdGXs',
  'eric-arkoncel': '1CYpcf_z6QwSLq1wDei1zAtAxwaGWpDjz',
  'james-mitchell': '1GGw91TlOAfb0reC80CbOWOeUVVWB4K0P',
  'joe-fincher-jr': '1mWUynxcPFUC77U7LTN9tbTA-_gXInLcu',
  'joel-brown': '1g5ne9bGSB-1Uqw0T2jakQ-es64IO3UkU',
  'kim-pohlot': '1uZtycYkg0Onuxl4Sa2PO0kv3r9hRJEZi',
  'lii-kalima-marion': '1VEgu8_QgrOnoxFu5F6UqEWFsxHSfe2pF',
  'marilyn-mateo': '1tF7Gn6O5-6GccBcxgVpekulC7-4ZOdoH',
  'michael-miller': '1g57-ufvr1cw6rUA4erk69MBroYGpTOVN',
  'miles-nerona': '1uZMtawq7eH60KVgN74IzMIiNxtQR1PLJ',
  'montana-xaysana': '1tfXk7G-sNSn2raWRFjpmg5rQzXXZHj72',
  'paul-kelly': '1oHvo-C_qHqOvT1XCaj9-BwgyPbf-ixJR',
  'remi-serrano': '1RANvyQcQQxlffHaHydXudDIsuQ66lj-_',
  'rene-malicdan': '107-uXAsmhKQK5MShrNNoaMkd0NBOD4We',
  'rob-hess': '1lYK1dnvQoot32lB0iUs8phpe3KReiCeO',
  'ruta-hert': '1wv7-cRTut5WWV-pqSAzXzKEoBlvdcmCL',
  'samson-ibale': '1NIs3o-RmdjiYsR8lgpwuDo63mdn1LSJU',
  'serina-reese': '1oxGQ--sG-vTKK_AK3QnLnsm5AEjuezYL',
  'skip-shear-jr': '1hr6ll023R0ZUNRj1fV0tzCqDm9r0Gwt0',
  'stephanie-perrine': '1ZiUoaQq7y85fgQ3ddIJA55unuS9_JNRW',
  'steve-nolan': '1CLEdAWfgUI1ANCqh1kg62raitmxtnHat',
  'william-poole': '1OJ-42NzoUvy0k7Gphzlvz0sIivAX0fcF',
  'yoel-green': '1DhEnxj3zHtccdzKmPDnsScIlICBqa-EP'
};
function drivePhotos(s) {
  const h = headers(s), c = h.indexOf('Photo link'), n = s.getLastRow() - 1; if (c < 0 || n < 1) return;
  const r = s.getRange(2, c + 1, n, 1), v = r.getValues(); let ch = false;
  v.forEach(x => { const m = String(x[0] || '').match(/\/img\/(?:members\/)?(?:champ-)?([a-z0-9-]+?)(?:-\d{4}-\d\d-\d\d)?\.jpg/i), id = m && (DRIVE_PHOTOS[m[1].toLowerCase()] || (m[1].toLowerCase() === 'skip-shear' && DRIVE_PHOTOS['skip-shear-jr']));
    if (id) { x[0] = 'https://drive.google.com/file/d/' + id + '/view'; ch = true; } });
  if (ch) r.setValues(v);
}
function dedupeMembers(s) {
  s = s || sheet('Members'); const h = headers(s), n = s.getLastRow() - 1, fu = h.indexOf('Full name'), mi = h.indexOf('Member #');
  if (n < 2 || fu < 0) return;
  const rng = s.getRange(2, 1, n, h.length), vals = rng.getValues(), forms = rng.getFormulas(), groups = {}, kill = [], ren = {};
  const num = i => mi < 0 ? '' : String(vals[i][mi] || '').trim(), blank = v => v === '' || v == null;
  vals.forEach((r, i) => { const k = nameKey(r[fu]); if (k) (groups[k] = groups[k] || []).push(i); });
  Object.keys(groups).forEach(k => {
    const g = groups[k]; if (g.length < 2 || new Set(g.map(num).filter(Boolean)).size > 1) return;
    g.sort((a, b) => (num(b) ? 1 : 0) - (num(a) ? 1 : 0));
    const keep = g[0], row = vals[keep].slice(), names = g.map(i => String(vals[i][fu]).trim()), best = g[[x => rawKey(x) === k && x.indexOf('.') < 0, x => rawKey(x) === k, x => x.indexOf('.') < 0, () => true].map(f => names.findIndex(f)).find(x => x >= 0)];
    g.slice(1).forEach(i => h.forEach((col, c) => {
      if (forms[keep][c] || forms[i][c] || blank(vals[i][c])) return;
      if (blank(row[c])) row[c] = vals[i][c];
      else if (/^(Nickname|Nicknames|Nickname \/ other names|Found in|Notes)$/.test(col)) row[c] = [...new Set(String(row[c]).split(/\s*,\s*/).concat(String(vals[i][c]).split(/\s*,\s*/)).filter(Boolean))].join(', ');
    }));
    ['First name', 'Last name', 'Full name'].forEach(col => { const c = h.indexOf(col); if (c >= 0) row[c] = vals[best][c]; });
    const nc = ['Nickname', 'Nicknames', 'Nickname / other names'].map(k => h.indexOf(k)).find(i => i >= 0) ?? -1, other = names.filter(x => rawKey(x) !== rawKey(vals[best][fu])); // a different spelling stays findable
    if (nc >= 0 && other.length && !forms[keep][nc]) row[nc] = nickClean(row[h.indexOf('First name')], row[h.indexOf('Last name')], [row[nc]].concat(other).filter(Boolean).join(', '));
    h.forEach((col, c) => { if (!forms[keep][c] && row[c] !== vals[keep][c]) s.getRange(keep + 2, c + 1).setValue(row[c]); });
    names.forEach(x => { if (x !== String(vals[best][fu]).trim()) ren[x] = String(vals[best][fu]).trim(); });
    kill.push(...g.slice(1));
  });
  if (!kill.length) return;
  kill.sort((a, b) => b - a).forEach(i => s.deleteRow(i + 2));
  ['Results', 'Jackpot Winners', 'BOTY', 'Tournaments', 'Scores', 'Check-ins'].forEach(t => {
    const ts = SpreadsheetApp.getActive().getSheetByName(t); if (!ts || ts.getLastRow() < 2) return;
    headers(ts).forEach((col, c) => {
      if (!/^(Bowler|Name|Winner|Full name)$/.test(col)) return;
      const r = ts.getRange(2, c + 1, ts.getLastRow() - 1, 1), v = r.getValues();
      if (r.getFormulas().some(f => f[0])) return;
      let ch = false; v.forEach(x => { const nm = String(x[0]).trim(); if (ren[nm]) { x[0] = ren[nm]; ch = true; } }); if (ch) r.setValues(v);
    });
  });
}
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
function fixHdcpFill() {
  [['Check-ins', 'Hdcp from'], ['Members', 'Handicap override']].forEach(([t, k]) => { const s = SpreadsheetApp.getActive().getSheetByName(t); if (!s || s.getLastColumn() < 1) return;
    const c = headers(s).indexOf(k); if (c >= 0) s.deleteColumn(c + 1); });
  fillAllHdcp(); fillMembersHdcp();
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
function delCols(name, cols) {
  const s = SpreadsheetApp.getActive().getSheetByName(name); if (!s || s.getLastColumn() < 1) return;
  cols.forEach(c => { const i = headers(s).indexOf(c); if (i >= 0) s.deleteColumn(i + 1); });
}
// Reads a tab's data block as a values array, lets f change it in place, writes it back in one go (no formulas in these tabs' data).
function editBlock(name, f) {
  const s = SpreadsheetApp.getActive().getSheetByName(name); if (!s) return;
  const h = dataHeaders(s), n = lastDataRow(s, h.length) - 1; if (n < 1) return f(h, []);
  const rg = s.getRange(2, 1, n, h.length), v = rg.getValues(), before = JSON.stringify(v);
  f(h, v); if (JSON.stringify(v) !== before) rg.setValues(v);
}
const blankV = x => x === '' || x == null;
const isoV = x => x instanceof Date ? Utilities.formatDate(x, tz(), 'yyyy-MM-dd') : String(x || '').slice(0, 10);
// One-time: values that were on two tabs move to their one home, then the copies go (Greg approved Nov 28).
function fixOneHome() {
  const P = PropertiesService.getScriptProperties(); if (P.getProperty('oneHome1')) return;
  const ss = SpreadsheetApp.getActive(), T = ss.getSheetByName('Tournaments') ? readTab('Tournaments') : [];
  // 1. Schedule gets every date, center, city, squad times, note and invite from Tournaments it doesn't have yet.
  if (ss.getSheetByName('Schedule') && T.length && 'Center' in T[0]) {
    const map = { 'Venue': 'Center', 'City': 'City', 'Squad times': 'Squad times', 'Event / note': 'Event / note', 'Invite only': 'Invite only' }, seen = new Set();
    editBlock('Schedule', (h, v) => { const di = h.indexOf('Date');
      v.forEach(r => { const d = isoV(r[di]), t = T.find(x => x['Date'] === d); seen.add(d); if (!t) return;
        Object.keys(map).forEach(k => { const c = h.indexOf(k); if (c >= 0 && blankV(r[c]) && !blankV(t[map[k]])) r[c] = String(t[map[k]]); }); }); });
    const add = T.filter(t => t['Date'] && !seen.has(t['Date'])).map(t => ({ 'Date': t['Date'], 'Venue': t['Center'] || '', 'City': t['City'] || '', 'Squad times': t['Squad times'] || '', 'Event / note': t['Event / note'] || '', 'Invite only': t['Invite only'] || '' }));
    if (add.length) { appendRows('Schedule', add); sortTab('Schedule'); }
  }
  // 2. Results' 1st place row holds the winner, winning total and 1st prize.
  if (T.length && 'Winner' in T[0]) {
    const add = [];
    editBlock('Results', (h, v) => { const di = h.indexOf('Date'), pi = h.indexOf('Place'), ti = h.indexOf('Total'), zi = h.indexOf('Prize');
      T.filter(t => t['Winner']).forEach(t => { const r = v.find(x => isoV(x[di]) === t['Date'] && String(x[pi]) === '1');
        if (!r) { add.push({ 'Date': t['Date'], 'Place': '1', 'Bowler': t['Winner'], 'Total': t['Winning total'], 'Prize': t['1st prize'], 'Source': t['Source'] || '' }); return; }
        if (blankV(r[ti]) && !blankV(t['Winning total'])) r[ti] = t['Winning total']; if (blankV(r[zi]) && !blankV(t['1st prize'])) r[zi] = t['1st prize']; }); });
    if (add.length) appendRows('Results', add);
  }
  // 3. Tournaments holds entries and total paid (Recaps had copies).
  if (ss.getSheetByName('Recaps')) { const R = readTab('Recaps');
    editBlock('Tournaments', (h, v) => { const di = h.indexOf('Date'), ei = h.indexOf('Entries'), pi = h.indexOf('Total paid');
      v.forEach(r => { const x = R.find(y => y['Tournament date'] === isoV(r[di])); if (!x) return;
        if (ei >= 0 && blankV(r[ei]) && !blankV(x['Entries'])) r[ei] = x['Entries']; if (pi >= 0 && blankV(r[pi]) && !blankV(x['Total paid'])) r[pi] = x['Total paid']; }); }); }
  // 4. Members' Photo link is the one photo link (one photo per bowler).
  if (ss.getSheetByName('Results') && headers(sheet('Results')).indexOf('Photo link') >= 0) { const R = readTab('Results'), ms = sheet('Members'), mh = headers(ms), fu = mh.indexOf('Full name'), pc = mh.indexOf('Photo link');
    if (fu >= 0 && pc >= 0 && ms.getLastRow() > 1) { const rg = ms.getRange(2, pc + 1, ms.getLastRow() - 1, 1), pv = rg.getValues(), names = ms.getRange(2, fu + 1, ms.getLastRow() - 1, 1).getValues(); let ch = false;
      names.forEach(([n], i) => { if (!blankV(pv[i][0])) return; const x = R.find(r => r['Photo link'] && nameKey(r['Bowler']) === nameKey(n)); if (x) { pv[i][0] = x['Photo link']; ch = true; } });
      if (ch) rg.setValues(pv);
      // A champion with a photo but no Members row yet gets one (real name and photo only), so the photo isn't lost.
      const have = new Set(names.map(([n]) => nameKey(n))), add = [];
      R.filter(r => r['Photo link'] && r['Bowler']).forEach(r => { const k = nameKey(r['Bowler']); if (have.has(k)) return; have.add(k);
        const parts = String(r['Bowler']).trim().split(/\s+/), sfx = /^(jr|sr|ii|iii)\.?$/i.test(parts[parts.length - 1]) && parts.length > 2 ? 2 : 1;
        add.push({ 'First name': parts.slice(0, parts.length - sfx).join(' '), 'Last name': parts.slice(parts.length - sfx).join(' '), 'Full name': String(r['Bowler']).trim(), 'Photo link': r['Photo link'] }); });
      if (add.length) { appendRows('Members', add); sortMembers(ms); }
      drivePhotos(ms); } }
  // 5. Pots: "Email subject" (the subject is on Recaps) becomes "Source": Tour email, or set by staff.
  { const s = ss.getSheetByName('Pots'); const c = s ? headers(s).indexOf('Email subject') : -1;
    if (c >= 0) { const n = lastDataRow(s, dataHeaders(s).length) - 1; if (n > 0) { const rg = s.getRange(2, c + 1, n, 1); rg.setValues(rg.getValues().map(([x]) => [blankV(x) ? '' : /website/i.test(x) ? 'Set on the website by staff' : 'Tour email'])); }
      s.getRange(1, c + 1).setValue('Source'); } }
  // 6. Venues: the record formulas count the Schedule tab (Tournaments no longer has the center); the made-up test venue goes.
  { const s = ss.getSheetByName('Venues'); if (s && s.getLastRow() > 1) { const h = headers(s), n = s.getLastRow() - 1;
    const tc = h.indexOf('Tournaments on record'), lc = h.indexOf('Last used');
    if (tc >= 0) s.getRange(2, tc + 1, n, 1).setFormulaR1C1('=IF(R[0]C1="","",COUNTIF(Schedule!C2,R[0]C1))');
    if (lc >= 0) { s.getRange(2, lc + 1, n, 1).setFormulaR1C1('=IF(R[0]C1="","",IFERROR(1/(1/MAXIFS(Schedule!C1,Schedule!C2,R[0]C1)),""))').setNumberFormat('M/d/yyyy'); }
    deleteWhere('Venues', r => /^test/i.test(String(r['Venue'] || ''))); } }
  // 7. Settings: the old handicap rows repeat the "Handicap: ..." rows the site and script use.
  if (ss.getSheetByName('Settings')) deleteWhere('Settings', r => ['Handicap basis', 'Handicap percent', 'Lowest average for handicap'].indexOf(String(r['Setting'])) >= 0);
  // 8. The copies go.
  Object.keys(NO_COLS).forEach(t => delCols(t, NO_COLS[t]));
  P.setProperty('oneHome1', '1');
}
// One-time (Nov 28): full finishing lists from the Tour's payout sheets (Greg sent the images). Rows: [Place, Bowler, Hdcp per game, Bonus pins, Total, Prize].
// 1st-3rd Prize is the full check (place money + $20 Progressive Pot share), as on the sheet. Progressive shares also go on Jackpot Winners.
const PAYOUTS = {
  '2026-11-22': { rows: [["1","Miles Nerona",7,0,841,2678],["2","Samson Ibale",-7,0,803,1176],["3","Greg Burdsall",5,2,790,603],["4","Albert Huie",21,1,765,255],["5","Joe McDowell",14,2,762,235],["6","Joseph Benaso",20,3,760,220],["7","Tyler Jackson",32,3,758,210],["8","Jerry Smith",35,1,756,200],["9","Oscar Gestoso",23,3,754,190],["10","Dare Edosoman",10,1,751,180],["11","Yanis Green",0,3,749,170],["12","Nicholas Pagdilao",44,0,746,160],["13","Helen Salagan",31,0,744,150],["14","Troy Breeding",18,0,738,140],["15T","James Walters Jr",24,0,737,125],["15T","Marshall Carter",36,0,737,125],["17","Dale Roberts Jr",52,0,733,115],["18","Kannha Tong",34,2,732,110],["19","Irene Balane",38,0,730,105],["20T","Neil Adamos",4,2,728,98],["20T","Michael Hopfner",33,0,728,98],["22","Chris Fly",25,0,722,90],["23","Cesar Lim",16,1,721,85],["24","Elmier Prado",0,0,720,82],["25","Steve Taylor",44,1,716,79],["26","Andy Snow",7,1,715,76],["27","Librado Sabado",18,0,710,73],["28","James Black",7,2,709,71],["29","Teddy Drake",38,0,708,69],["30","Walt Dalrymple",33,0,706,67],["31","Freddie DeGuzman",13,3,705,65]], prog: [['Miles Nerona', 1628], ['Samson Ibale', 651], ['Greg Burdsall', 326]] },
  '2026-11-15': { rows: [["1","Joel Brown",33,1,843,2340],["2","Samson Ibale",-7,2,769,1046],["3","Aaron San Luis",9,0,760,558],["4","Bob Anderson",45,1,756,290],["5","Brandon Parker",34,0,754,270],["6","Peter Novak",27,0,750,255],["7","Dennis Latham",35,2,749,240],["8","Bob Rouse",32,0,746,230],["9","Ralph Thompson",31,4,742,220],["10","Serina Reese",34,0,740,215],["11","Chuck Marshall",27,0,737,210],["12","Troy Fischlin",34,2,736,205],["13","Nicholas Pagdilao",45,1,733,200],["14","Will Twyman",26,1,731,195],["15","David Wade",31,2,730,190],["16","Kahlee Barrio",48,5,727,185],["17","Li'i Kalima-Marion",10,0,722,180],["18","Stephanie Lanouette",39,3,718,175],["19","Dale Roberts Jr",52,0,716,170],["20T","Leo Aguiling",25,0,713,162],["20T","Earl Kleist",9,2,713,162],["22T","Thomas Donahue",31,1,712,152],["22T","Jeremy Lanouette",13,1,712,152],["24","Joseph Frank III",28,0,710,145],["25","Johnny Seng",27,1,709,140],["26","Walt Dalrymple",33,0,707,135],["27","Kevin Mock",22,2,705,130],["28T","Dale Coleman",27,2,704,122],["28T","Crisanta Williams",61,2,704,122],["30","Rick Sandoval Jr",48,0,703,115],["31","Alex Cady",16,0,701,110],["32T","Rolando Liscano",33,2,699,103],["32T","Adam Steen",45,5,699,103],["34","Greg Martinez",39,3,694,95],["35","Cliff Taimanglo",28,1,693,92],["36T","Bill Sprinkle",36,0,692,88],["36T","Andrey Williams",44,3,692,88],["38","Terry Farr",50,1,691,85],["39","Adam Dreller",30,0,690,83],["40T","Margie Victor",50,1,688,79],["40T","Ben Madsen",25,4,688,79],["40T","Ernie Jones",59,5,688,79],["43T","Teddy Drake",39,0,687,74],["43T","David Pettengill",39,0,687,74],["45","Kris Koepke",23,0,678,71],["46","John Hart",27,0,676,69],["47","Andy Snow",7,2,673,67],["48T","Jacob Phillips",30,0,672,33],["48T","Aron Golden",20,0,672,33]], prog: [['Joel Brown', 1240], ['Samson Ibale', 496], ['Aaron San Luis', 248]] }
};
// Payout sheets that came later (Greg, Dec 2: Nov 29 Lucky Strike). Written once each by fixPayouts2 (property payouts2).
const PAYOUTS2 = {
  '2026-11-29': { rows: [["1", "Stephanie Lanouette", 38, 2, 811, 2180], ["2", "Kris Koepke", 22, 1, 798, 977], ["3", "Joseph Frank III", 27, 0, 785, 488], ["4", "Earl Kleist", 10, 2, 780, 245], ["5", "Brendon Mareson", 49, 0, 773, 230], ["6", "Miguel Alagar", 12, 2, 767, 220], ["7", "Troy Breeding", 17, 0, 764, 210], ["8", "Marshall Carter", 35, 0, 762, 200], ["9", "Ed Berg Jr", 22, 2, 760, 190], ["10", "Oscar Gestoso", 23, 1, 759, 180], ["11", "Andrey Williams", 43, 2, 753, 170], ["12", "Marilyn Mateo", 36, 4, 752, 160], ["13T", "Anthony Balane", 11, 2, 750, 147], ["13T", "Brian Selck", 24, 2, 750, 147], ["15", "Dare Edosoman", 10, 0, 749, 140], ["16", "Brian Peters", 3, 0, 747, 135], ["17", "Cesar Lim", 16, 0, 746, 130], ["18", "Irene Balane", 37, 0, 739, 125], ["19", "Joni Armstrong", 56, 0, 737, 120], ["20", "Malou Aninion", 55, 1, 734, 115], ["21", "Joey Pesner", 22, 0, 732, 110], ["22", "Tim Fierro", 15, 0, 730, 105], ["23", "Red Mateo", 21, 1, 726, 100], ["24", "Nicholas Pagdilao", 43, 0, 722, 95], ["25", "James Black", 7, 1, 719, 90], ["26T", "Bob Berryman", 23, 2, 717, 86], ["26T", "David Wade", 30, 1, 717, 86], ["28", "Andy Snow", 7, 0, 715, 81], ["29", "Freddie de Guzman", 13, 2, 711, 78], ["30", "Rick Kelley", 36, 2, 709, 75], ["31", "Steve Taylor", 43, 0, 708, 72], ["32", "Joel Brown", 32, 0, 707, 69], ["33", "Adam Dreller", 28, 1, 706, 67], ["34", "Crisanta Williams", 60, 1, 703, 65]], prog: [['Stephanie Lanouette', 1130], ['Kris Koepke', 452], ['Joseph Frank III', 226]] }
};
// Every other payout sheet in Rob's recap emails, Aug 3 2025 - Nov 1 2026 (Greg OK'd, Dec 2). Written once by fixPayouts3 (property payouts3).
// Greg (Dec 2): numbers must add up, so places come from the totals and tied bowlers get the average of their sheet amounts (May 30 places; Feb 8, Feb 21, Mar 8, Apr 25, May 30 tie pay; Mar 15 bracket ranges 17-33 / 34-49).
// Bracket finals (2025-08-30, 2025-12-14, 2026-03-15, 2026-05-24, 2026-09-06) have places like "3rd-4th" -> "3-4", no bonus pins, and match scores in Total.
const PAYOUTS3 = {
  '2025-08-03': { rows: [["1", "Brandon Parker", 36, 0, 830, 2514], ["2", "Kalym Henry", 5, 0, 824, 1115], ["3", "Clemencia Lopez", 40, 1, 812, 588], ["4", "Charles Daughery Jr", 18, 0, 801, 275], ["5", "Jarad Burdine", 22, 2, 799, 255], ["6T", "Chris Andreula", 20, 1, 797, 233], ["6T", "Steven Nolan", 29, 1, 797, 233], ["8T", "Bob Rouse", 34, 2, 794, 205], ["8T", "Willie Manning Jr", 12, 0, 794, 205], ["10", "Jeff Price", 15, 0, 793, 190], ["11", "Red Mateo", 25, 3, 790, 180], ["12T", "Mharbhee Lomboy-Limpo", 33, 3, 787, 165], ["12T", "Anthony Balane", 9, 0, 787, 165], ["14T", "Kare Tong", 33, 0, 782, 145], ["14T", "Alex Cady", 43, 0, 782, 145], ["16", "Cal Fisher", 19, 0, 780, 135], ["17", "Francis Limpo", 48, 0, 775, 130], ["18", "Richard Reeff", 33, 0, 774, 125], ["19T", "Greg Burdsall", 6, 1, 773, 118], ["19T", "Samson Ibale", -3, 0, 773, 118], ["21", "Lee Conerly", 43, 2, 772, 110], ["22", "Chuck Marshall", 31, 0, 770, 105], ["23", "Nicholas Pagdilao", 48, 3, 769, 100], ["24", "Teddy Drake", 51, 2, 763, 97], ["25", "Huyen Thai", 18, 0, 762, 94], ["26", "Korby Kencayd", 32, 3, 760, 91], ["27", "Jenny Nguyen", 45, 0, 759, 88], ["28", "Eddie Burdsall", 13, 0, 758, 85], ["29", "Irvin Rollins", 63, 5, 756, 82], ["30", "Johnny Seng", 29, 1, 751, 79], ["31", "Thang Duc Thai", 13, 3, 747, 77], ["32", "Manuel Mason", 53, 0, 745, 75], ["33", "Charles Clarke", 28, 1, 744, 73], ["34", "Jeremy Lanouette", 12, 0, 743, 71], ["35", "Brian Selck", 32, 0, 739, 69], ["36", "Stephanie Perrine", 31, 3, 738, 67], ["37", "Larry Dunson", 28, 0, 729, 65]], prog: [["Brandon Parker", 1414], ["Kalym Henry", 565], ["Clemencia Lopez", 283]] },
  '2025-08-10': { rows: [["1", "Brian Ward", 27, 1, 848, 2498], ["2", "Calvin Jones", 24, 2, 822, 1124], ["3", "Karl Helbich", 32, 0, 810, 565], ["4", "Kathy Matthews", 50, 4, 800, 287], ["5T", "Charles Clarke", 27, 0, 783, 255], ["5T", "Cesar Lim", 14, 1, 783, 255], ["7", "Ruong Tang", 23, 1, 765, 245], ["8", "Michael Pruitt", 33, 1, 764, 240], ["9", "Earl Kleist", 15, 2, 758, 235], ["10", "Nick Mundt", 34, 2, 755, 230], ["11", "Jeff Price", 14, 0, 750, 225], ["12", "Tim Dzierzanowski", 27, 1, 746, 220], ["13", "Tiger Chang", 34, 1, 744, 215], ["14T", "Mary Bridgman", 27, 0, 740, 207], ["14T", "Paul Butorajac", 67, 4, 740, 207], ["16", "Will Twyman", 28, 2, 739, 200], ["17T", "Troy Breeding", 18, 0, 736, 192], ["17T", "Irene Balane", 46, 1, 736, 192], ["19T", "Amy Silverhorn", 32, 0, 725, 182], ["19T", "Brittany Fenwick", 12, 0, 725, 182], ["21", "Nicholas Buchanan", 29, 0, 724, 175], ["22T", "Rene Malicdan", 14, 1, 722, 167], ["22T", "Leticia Salazar", 55, 2, 722, 167], ["22T", "Tong Nguyen", 15, 1, 722, 167], ["25", "Ashley Kochel", 35, 3, 721, 161], ["26", "Alex Cady", 42, 0, 719, 158], ["27", "Kris Koepke", 36, 1, 718, 155], ["28T", "Andrew Charles", 26, 0, 717, 151], ["28T", "William Hunter", 34, 2, 717, 151], ["30T", "Thang Duc Thai", 12, 2, 713, 145], ["30T", "Chuck Marshall", 30, 0, 713, 145], ["32", "Stephanie Lanouette", 40, 1, 711, 140], ["33", "Joyce Roberts", 51, 1, 708, 137], ["34", "Shane Hall", 16, 0, 707, 134], ["35", "Tom Welt", 32, 1, 703, 131], ["36", "Anthony Balane", 8, 0, 701, 128], ["37", "Steven Nolan", 27, 0, 699, 125], ["38", "Will Houghtaling", 41, 0, 697, 122], ["39", "Paula Cady", 70, 1, 695, 119], ["40T", "Kevin Cato", 35, 1, 694, 115], ["40T", "David Kim", 11, 0, 694, 115], ["42T", "Jessica Smith", 44, 0, 693, 108], ["42T", "Kelly Wells", 29, 1, 693, 108], ["44", "Charles Daughery Jr", 17, 0, 692, 104], ["45", "Osvaldo Gonzales", 43, 2, 690, 101], ["46T", "Marshall Carter", 36, 0, 689, 96], ["46T", "Mharbhee Lomboy-Limpo", 32, 2, 689, 96], ["48", "David Arnold", 32, 0, 687, 92], ["49", "Adam Steen", 36, 2, 684, 89], ["50T", "Andrey Williams", 40, 5, 683, 86], ["50T", "Nicholas Pagdilao", 47, 2, 683, 86], ["52", "Keo Sai", 54, 3, 682, 83], ["53T", "Brian Selck", 31, 0, 681, 80], ["53T", "Teddy Drake", 50, 1, 681, 80], ["55T", "Brett Harrison", 20, 2, 680, 75], ["55T", "Leo Aguiling", 26, 3, 680, 75], ["55T", "Joshua Koontz", 16, 1, 680, 75], ["58", "Crisanta Williams", 64, 5, 679, 71], ["59T", "Greg Burdsall", 5, 0, 678, 68], ["59T", "Peter Novak", 26, 3, 678, 68], ["61T", "Marilyn Mateo", 36, 2, 677, 33], ["61T", "Bob Rouse", 33, 0, 677, 33]], prog: [["Brian Ward", 1248], ["Calvin Jones", 499], ["Karl Helbich", 250]] },
  '2025-08-24': { rows: [["1", "Tim Dzierzanowski", 27, 0, 830, 2631], ["2", "Magic Bristol", 19, 1, 818, 1162], ["3", "Marshall Carter", 36, 0, 785, 607], ["4", "Jarad Burdine", 21, 0, 782, 282], ["5", "Charles Clarke", 27, 0, 774, 265], ["6", "Brian Ward", 26, 0, 767, 250], ["7", "Jon Schneider", 19, 3, 762, 235], ["8", "Ruta Hert", 62, 1, 750, 220], ["9", "Thang Duc Thai", 11, 0, 748, 205], ["10T", "Richard Reeff", 27, 0, 741, 185], ["10T", "Johnny Seng", 30, 2, 741, 185], ["12", "Joey Pesner", 27, 1, 740, 170], ["13", "Zachary Kober", 19, 1, 738, 160], ["14", "Donnie Roberts", 42, 3, 735, 150], ["15", "Joseph Frank III", 28, 2, 721, 140], ["16", "Pete Perez", 27, 0, 720, 135], ["17T", "Bobby Braxton", 25, 4, 716, 128], ["17T", "Malou Aninion", 56, 2, 716, 128], ["19", "Francis Limpo", 46, 0, 714, 120], ["20", "Dan Grass", 18, 1, 710, 115], ["21T", "Brett Harrison", 20, 0, 709, 108], ["21T", "Red Mateo", 26, 3, 709, 108], ["23T", "Jerry Smith", 34, 3, 708, 98], ["23T", "Derek Chan", 50, 1, 708, 98], ["25", "David Sims", 29, 1, 705, 93], ["26", "Huyen Thai", 18, 1, 704, 90], ["27", "James Black", 5, 2, 702, 87], ["28T", "Joe Fincher Jr", 15, 3, 701, 83], ["28T", "Mharbhee Lomboy-Limpo", 32, 1, 701, 83], ["30", "Randell Brasher", 34, 0, 697, 78], ["31", "Larry Dunson", 27, 0, 696, 75], ["32", "Brian Peters", 0, 1, 695, 73], ["33", "Terry Farr", 53, 3, 694, 71], ["34", "Samson Ibale", -3, 0, 692, 69], ["35", "Ed Arneson", 43, 5, 691, 67], ["36", "Nicholas Buchanan", 27, 0, 690, 65]], prog: [["Tim Dzierzanowski", 1531], ["Magic Bristol", 612], ["Marshall Carter", 306]] },
  '2025-08-30': { rows: [["1", "Marshall Carter", 25, "", 744, 2702], ["2", "Jamal Muhammad", 36, "", 786, 1220], ["3-4", "Charles Clarke", 25, "", 749, 432], ["3-4", "Bill Hunter", 37, "", 742, 432], ["5-8", "James Mitchell", 33, "", 714, 250], ["5-8", "Leo Morzo", 27, "", 789, 250], ["5-8", "Ashley Kochel", 33, "", 789, 250], ["5-8", "Earl Kleist", 15, "", 694, 250], ["9-16", "Erik Akioka", 3, "", 739, 210], ["9-16", "Ty Richardson", 53, "", 715, 210], ["9-16", "Tong Nguyen", 16, "", 740, 210], ["9-16", "Peter Novak", 28, "", 720, 210], ["9-16", "Dennis Latham", 39, "", 736, 210], ["9-16", "Jeffrey Price", 16, "", 733, 210], ["9-16", "Samson Ibale", -3, "", 833, 210], ["9-16", "Alex Cady", 42, "", 848, 210], ["17-32", "Jay Pannette", 17, "", 723, 170], ["17-32", "Korby Kencayd", 34, "", 729, 170], ["17-32", "Dakota James", 34, "", 732, 170], ["17-32", "Miles Nerona", 6, "", 749, 170], ["17-32", "Chuck Hufford", 47, "", 724, 170], ["17-32", "Serina Reese", 42, "", 716, 170], ["17-32", "Cesar Lim", 15, "", 742, 170], ["17-32", "Johnny Seng", 30, "", 759, 170], ["17-32", "Calvin Fisher", 18, "", 697, 170], ["17-32", "Kyle Lutz", 10, "", 715, 170], ["17-32", "Marilyn Mateo", 40, "", 773, 170], ["17-32", "Jerry Smith", 36, "", 716, 170], ["17-32", "Matthew Hert", 16, "", 762, 170], ["17-32", "Bob Rouse", 34, "", 748, 170], ["17-32", "Anthony Balane", 10, "", 729, 170], ["17-32", "Zach Kober", 18, "", 795, 170], ["33-46", "Andy Snow", 11, "", 699, 130], ["33-46", "Yabsira Yoseph", 22, "", 825, 130], ["33-46", "Calvin Jones", 20, "", 814, 130], ["33-46", "Ruong Sa Tang", 24, "", 825, 130], ["33-46", "Mary Bridgman", 28, "", 774, 130], ["33-46", "Ralph Thompson", 32, "", 727, 130], ["33-46", "Donnie Krissak", 38, "", 737, 130], ["33-46", "Steven Nolan", 27, "", 698, 130], ["33-46", "Willie Manning Jr.", 10, "", 771, 130], ["33-46", "Rolando Liscano", 34, "", 819, 130], ["33-46", "Derek Chan", 49, "", 760, 130], ["33-46", "Librado 'JR' Sabado", 19, "", 780, 130], ["33-46", "Kevin Mock", 23, "", 770, 130], ["33-46", "Earnest Jones", 62, "", 797, 130], ["47-60", "John Hart", 30, "", 730, 100], ["47-60", "Huyen Thai", 18, "", 770, 100], ["47-60", "Irene Balane", 44, "", 704, 100], ["47-60", "Thang Duc Thai", 10, "", 742, 100], ["47-60", "Brett Harrison", 19, "", 759, 100], ["47-60", "Edmond Nera", 15, "", 696, 100], ["47-60", "Freddie DeGuzman", 12, "", 710, 100], ["47-60", "Lewis Harley", 37, "", 766, 100], ["47-60", "Leo Aguiling", 29, "", 718, 100], ["47-60", "Stephanie Lanouette", 39, "", 722, 100], ["47-60", "Red Mateo", 27, "", 743, 100], ["47-60", "Sol Villena", 38, "", 692, 100], ["47-60", "John Bristol", 18, "", 740, 100], ["47-60", "Brian Selck", 32, "", 769, 100]], prog: [["Marshall Carter", 1301], ["Jamal Muhammad", 520], ["Charles Clarke", 130], ["Bill Hunter", 130]] },
  '2025-09-14': { rows: [["1", "Brian Selck", 31, 0, 827, 2791], ["2", "Yabsira Yoseph", 21, 0, 815, 1226], ["3", "Austin Forrest", 47, 0, 806, 464], ["4", "Tina Tran", 70, 5, 800, 275], ["5", "Stephanie Perrine", 31, 3, 769, 260], ["6", "Samson Ibale", -4, 0, 759, 245], ["7", "Andrew Rein", 19, 1, 756, 230], ["8T", "Lisa Seifert", 45, 0, 752, 215], ["8T", "Joel Brown", 36, 3, 752, 215], ["10", "Aron Golden", 15, 1, 751, 200], ["11", "Andrey Williams", 43, 5, 747, 190], ["12", "Cal Fisher", 18, 0, 743, 180], ["13", "Li'i Kalima-Marion", 29, 2, 742, 170], ["14", "Serina Reese", 40, 0, 738, 160], ["15", "Teddy Drake", 50, 0, 736, 150], ["16", "Stephanie Lanouette", 38, 0, 730, 140], ["17", "Troy Breeding", 18, 2, 729, 130], ["18T", "Keo Sai", 55, 3, 726, 113], ["18T", "Joe Slattery", 36, 0, 726, 113], ["18T", "Paul Kelly", 30, 1, 726, 113], ["18T", "Huyen Thai", 18, 0, 726, 113], ["22", "Dale Roberts Jr", 53, 4, 724, 100], ["23T", "Tong Nguyen", 15, 0, 722, 96], ["23T", "Marshall Carter", 34, 0, 722, 96], ["25", "Johnny Seng", 28, 0, 720, 91], ["26", "Charles Daughery Jr", 20, 3, 719, 88], ["27T", "Chuck Hufford", 45, 1, 718, 83], ["27T", "Ruong Tang", 22, 0, 718, 83], ["29T", "Tom Welt", 32, 0, 710, 78], ["29T", "Greg Burdsall", 7, 2, 710, 78], ["31", "Thang Duc Thai", 10, 0, 705, 75], ["32", "Dennis Latham", 34, 4, 702, 73], ["33T", "Richard Reeff", 25, 0, 698, 70], ["33T", "Edwin Tuttle", 41, 1, 698, 70], ["35", "Andy Darr", 17, 2, 697, 67], ["36", "Red Mateo", 24, 1, 696, 65]], prog: [["Brian Selck", 1691], ["Yabsira Yoseph", 676], ["Austin Forrest", 169]] },
  '2025-09-21': { rows: [["1", "Gavin Chan", 23, 1, 844, 2573], ["2", "Alex Logsdon", 8, 0, 800, 1139], ["3", "Librado Sabado", 18, 0, 785, 579], ["4", "Charles Clarke", 24, 0, 782, 260], ["5", "Ken Opilun", 16, 1, 779, 240], ["6", "Francis Limpo", 46, 0, 778, 220], ["7", "Paul Kelly", 29, 0, 769, 200], ["8", "Mary Bridgman", 27, 0, 747, 180], ["9", "Andrey Williams", 43, 4, 746, 160], ["10", "Jessica Smith", 44, 0, 745, 145], ["11", "Johnny Seng", 28, 0, 738, 140], ["12", "Keo Sai", 54, 2, 736, 135], ["13", "Walt Dalrymple", 39, 5, 733, 130], ["14", "Nicholas Buchanan", 26, 1, 732, 125], ["15", "Brian Selck", 28, 0, 729, 120], ["16", "Philip Rudio", 41, 0, 722, 115], ["17", "William Hunter", 34, 0, 715, 110], ["18", "Brett Harrison", 19, 0, 709, 105], ["19", "Crisanta Williams", 64, 5, 706, 100], ["20", "Ruong Tang", 22, 0, 703, 95], ["21", "Malou Aninion", 57, 1, 702, 90], ["22", "Steven Nolan", 27, 0, 696, 87], ["23", "Ponciano Rudio", 50, 0, 693, 84], ["24T", "Osvaldo Gonzales", 43, 3, 689, 80], ["24T", "Charles Daughery Jr", 21, 2, 689, 80], ["26T", "Larry Dunson", 27, 0, 684, 74], ["26T", "Jeremy Lanouette", 11, 0, 684, 74], ["28T", "Paul Mann", 30, 0, 683, 70], ["28T", "Cory Pagdilao", 70, 5, 683, 70], ["30", "Brandon Parker", 36, 2, 681, 67], ["31", "Leo Morzo", 24, 0, 679, 65]], prog: [["Gavin Chan", 1473], ["Alex Logsdon", 589], ["Librado Sabado", 295]] },
  '2025-09-28': { rows: [["1", "Austin Forrest", 44, 0, 890, 2194], ["2", "Osvaldo Gonzales", 43, 2, 813, 988], ["3", "Earl Kleist", 15, 2, 786, 524], ["4", "Joe Fincher Jr", 14, 2, 780, 285], ["5", "James Mitchell", 29, 0, 779, 270], ["6", "Mary Bridgman", 27, 0, 769, 255], ["7T", "Donnie Roberts", 42, 3, 766, 230], ["7T", "Jeff Price", 16, 3, 766, 230], ["7T", "Paul Mann", 30, 1, 766, 230], ["10", "Nelson Davis", 57, 1, 763, 210], ["11", "Greg Westergren", 26, 0, 762, 200], ["12", "Tong Nguyen", 15, 1, 756, 190], ["13", "Jenn Jacobs", 35, 1, 755, 180], ["14", "DeeDee Clark", 48, 2, 745, 170], ["15", "Joyce Roberts", 51, 1, 743, 160], ["16T", "Ron Jackson", 50, 1, 741, 145], ["16T", "Nicholas Pagdilao", 46, 4, 741, 145], ["18", "Penne Perry", 56, 0, 738, 135], ["19", "Kyle Nichols", 18, 0, 737, 130], ["20", "Keo Sai", 54, 1, 736, 125], ["21", "Brandon Parker", 36, 1, 730, 120], ["22", "Brett Harrison", 19, 0, 728, 115], ["23", "Eric Stevens", 27, 0, 726, 110], ["24", "Stephanie Lanouette", 36, 1, 719, 105], ["25", "Steven Nolan", 27, 0, 718, 100], ["26", "Tim Dzierzanowski", 24, 0, 717, 95], ["27T", "Monique Graham", 69, 0, 715, 90], ["27T", "Red Mateo", 23, 1, 715, 90], ["29", "Ruong Tang", 22, 0, 712, 85], ["30", "Kevin Mock", 20, 0, 710, 83], ["31", "Charles Daughery Jr", 20, 1, 709, 81], ["32", "Joshua Brown", 11, 0, 706, 79], ["33", "Walt Dalrymple", 39, 4, 704, 77], ["34T", "Johnny Seng", 28, 0, 702, 74], ["34T", "Andy Darr", 17, 1, 702, 74], ["36T", "Brian Ward", 26, 2, 700, 70], ["36T", "Paula Cady", 66, 1, 700, 70], ["38", "Adam Steen", 36, 1, 699, 67], ["39", "Jeremy Lanouette", 11, 0, 698, 65]], prog: [["Austin Forrest", 1094], ["Osvaldo Gonzales", 438], ["Earl Kleist", 219]] },
  '2025-10-26': { rows: [["1", "Montana Xaysana", 44, 3, 879, 2189], ["2", "Andrew Haugen", 6, 0, 846, 768], ["3", "Rolando Liscano", 31, 1, 778, 509], ["4", "Earl Kleist", 15, 2, 773, 270], ["5T", "Austin Forrest", 38, 0, 771, 243], ["5T", "Irene Balane", 44, 1, 771, 243], ["7T", "Walt Dalrymple", 41, 5, 769, 215], ["7T", "James Black", 8, 4, 769, 215], ["9", "Ron Jackson", 47, 0, 765, 200], ["10T", "Li'i Kalima-Marion", 28, 1, 761, 185], ["10T", "Osvaldo Gonzales", 42, 0, 761, 185], ["12", "Tong Nguyen", 15, 0, 757, 170], ["13", "Johnny Seng", 29, 1, 756, 160], ["14", "Mark Clark", 48, 3, 754, 155], ["15", "Paul Mann", 29, 0, 752, 150], ["16", "Edmond Nera", 15, 0, 749, 145], ["17", "Paul Kelly", 29, 3, 748, 140], ["18T", "Jon Schneider", 19, 1, 746, 128], ["18T", "Albert Huie", 20, 2, 746, 128], ["20T", "Marshall Carter", 33, 1, 739, 118], ["20T", "Jerry Smith", 33, 0, 739, 118], ["22", "Helen Salagan", 35, 0, 730, 110], ["23", "Tim Dzierzanowski", 24, 0, 729, 105], ["24", "Librado Sabado", 18, 2, 727, 100], ["25", "Cory Pagdilao", 70, 5, 725, 95], ["26", "Isaac Joseph", 28, 0, 724, 90], ["27", "Miguel Alagar", 9, 0, 723, 86], ["28", "Freddie de Guzman", 11, 0, 722, 83], ["29T", "Alex Cady", 37, 0, 719, 80], ["29T", "Jamie Nazario", 18, 0, 719, 80], ["31", "Manuel Mason", 48, 0, 715, 77], ["32", "James Federe", 16, 0, 714, 75], ["33", "Andrey Williams", 45, 4, 712, 73], ["34", "Kris Tong", 36, 1, 711, 71], ["35", "Denice Walters", 62, 1, 710, 69], ["36", "Kare Tong", 32, 0, 708, 67], ["37", "Jeremy Lanouette", 11, 0, 706, 65]], prog: [["Montana Xaysana", 1089], ["Andrew Haugen", 218], ["Rolando Liscano", 218]] },
  '2025-11-16': { rows: [["1", "Li'i Kalima-Marion", 27, 0, 792, 2623], ["2", "Sol Villena", 36, 1, 767, 1159], ["3", "Serina Reese", 39, 1, 761, 586], ["4", "Andrey Williams", 45, 3, 751, 250], ["5", "Isaac Joseph", 27, 0, 749, 230], ["6", "Nicholas Pagdilao", 46, 3, 744, 215], ["7", "Shane Hall", 17, 0, 724, 200], ["8", "Troy Bailey", 35, 3, 715, 190], ["9", "Oscar Gestoso", 25, 0, 703, 180], ["10", "Miles Nerona", 4, 1, 702, 170], ["11", "Ruong Tang", 23, 2, 698, 165], ["12", "Manuel Mason", 45, 0, 697, 160], ["13", "Earl Kleist", 13, 0, 690, 155], ["14", "Magic Bristol", 18, 0, 689, 150], ["15", "Brandon Parker", 36, 0, 687, 145], ["16T", "Bob Anderson", 52, 2, 686, 135], ["16T", "Jeff McDonald", 59, 1, 686, 135], ["16T", "Huyen Thai", 16, 2, 686, 135], ["19", "Rene Malicdan", 15, 2, 683, 125], ["20", "William Hunter", 33, 0, 680, 120], ["21", "Ron Jackson", 45, 0, 678, 115], ["22", "Anthony Balane", 9, 2, 669, 110], ["23", "Philip Rudio", 37, 0, 668, 105], ["24", "Jimmy Nguyen", 40, 2, 661, 100], ["25", "James Black", 6, 0, 658, 95], ["26", "Tom Welt", 32, 0, 656, 90], ["27", "Andy Snow", 10, 1, 655, 85], ["28", "Walt Dalrymple", 40, 2, 654, 80], ["29", "Osvaldo Gonzales", 40, 0, 653, 77], ["30T", "Tracy Morrow", 58, 2, 651, 73], ["30T", "Steve Howell", 54, 0, 651, 73], ["32", "Keo Sai", 47, 1, 650, 69], ["33", "Pam Sims", 35, 1, 649, 67], ["34", "Tong Nguyen", 15, 1, 648, 65]], prog: [["Li'i Kalima-Marion", 1573], ["Sol Villena", 629], ["Serina Reese", 315]] },
  '2025-11-22': { rows: [["1", "Thang Duc Thai", 12, 3, 844, 2365], ["2", "Walt Dalrymple", 41, 1, 783, 1081], ["3", "Robert Galdo", 27, 4, 759, 548], ["4", "Earl Kleist", 13, 0, 750, 270], ["5T", "Isaac Joseph", 27, 0, 738, 247], ["5T", "Mary Bridgman", 25, 0, 738, 247], ["7", "Manuel Mason", 44, 0, 737, 230], ["8", "Bob Rouse", 32, 1, 729, 220], ["9", "Yanis Green", 7, 0, 728, 210], ["10", "Tarry Rohr", 54, 4, 725, 200], ["11", "Malou Aninion", 57, 1, 722, 190], ["12", "Peter Novak", 25, 0, 721, 180], ["13", "Tracy Morrow", 58, 1, 719, 175], ["14", "Alyssa Wight", 62, 0, 716, 170], ["15T", "Chris Andreula", 18, 0, 715, 162], ["15T", "Leann Schroeder", 20, 2, 715, 162], ["17", "Jimmy Nguyen", 40, 1, 710, 155], ["18", "Crisanta Williams", 64, 4, 709, 150], ["19", "Scott Hammersmith", 15, 0, 708, 145], ["20", "Paul Kelly", 30, 2, 707, 140], ["21T", "Dean Hale", 30, 5, 706, 133], ["21T", "Serina Reese", 38, 0, 706, 133], ["23", "Scott Ibach", 31, 0, 703, 125], ["24", "Osvaldo Gonzales", 40, 0, 700, 120], ["25", "Rolando Liscano", 33, 1, 698, 115], ["26", "Nicholas Pagdilao", 45, 1, 690, 110], ["27", "Stephanie Lanouette", 39, 1, 688, 105], ["28", "Joe Trinka", 58, 2, 687, 100], ["29T", "Jason Nicks", 29, 1, 685, 93], ["29T", "James Black", 6, 0, 685, 93], ["31", "Tina Tran", 69, 1, 681, 85], ["32T", "Brett Scott Jr", 15, 0, 680, 81], ["32T", "Nelson Davis", 51, 0, 680, 81], ["32T", "Greg Burdsall", 6, 1, 680, 81], ["35", "Adam Steen", 37, 1, 679, 77], ["36", "Jason Bairos", 13, 0, 675, 75], ["37T", "Mike Hammersmith", 24, 2, 674, 72], ["37T", "Marilyn Mateo", 40, 5, 674, 72], ["39", "Andy Snow", 10, 0, 672, 69], ["40T", "Chuck Hufford", 46, 2, 671, 66], ["40T", "Austin Forrest", 36, 0, 671, 66]], prog: [["Thang Duc Thai", 1265], ["Walt Dalrymple", 506], ["Robert Galdo", 253]] },
  '2025-11-30': { rows: [["1", "Jeremy Carnahan", 52, 1, 849, 2568], ["2", "Eric Alexander", 46, 0, 821, 1167], ["3", "Jaqua Arrington", 24, 0, 806, 580], ["4", "Jeff Price", 16, 2, 784, 290], ["5", "Huyen Thai", 18, 2, 764, 275], ["6", "Osvaldo Gonzales", 40, 0, 759, 260], ["7", "Rolando Liscano", 33, 0, 757, 250], ["8", "Kalym Henry", 2, 0, 750, 240], ["9", "Greg Westergren", 24, 0, 742, 230], ["10", "Dennis Latham", 35, 2, 739, 220], ["11T", "Dale Coleman", 26, 0, 735, 205], ["11T", "Yanis Green", 8, 0, 735, 205], ["13", "Derek Chan", 44, 0, 729, 190], ["14", "Tong Nguyen", 17, 1, 725, 185], ["15", "James Mitchell", 27, 1, 724, 180], ["16", "Nicholas Pagdilao", 46, 0, 722, 175], ["17", "Earl Kleist", 12, 0, 721, 170], ["18T", "Jessica Smith", 42, 0, 719, 163], ["18T", "Joe Fincher Jr", 13, 0, 719, 163], ["20", "Brett Scott Jr", 15, 0, 716, 155], ["21", "Red Mateo", 27, 2, 711, 150], ["22", "Jon Schneider", 19, 1, 710, 145], ["23", "Li'i Kalima-Marion", 26, 0, 709, 140], ["24", "Kim Pohlot", 39, 4, 706, 135], ["25T", "Leo Morzo", 25, 1, 704, 128], ["25T", "Charles Clarke", 22, 1, 704, 128], ["27T", "Tim Dzierzanowski", 23, 0, 703, 118], ["27T", "Markus Joseph", 34, 0, 703, 118], ["29", "Jay Pannette", 15, 0, 700, 112], ["30", "Kelly Wells", 28, 0, 699, 109], ["31", "Heather Schaaf", 36, 2, 698, 106], ["32T", "Jimmy Nguyen", 40, 0, 696, 102], ["32T", "James Ford", 18, 0, 696, 102], ["34", "James Black", 6, 0, 691, 97], ["35T", "Marilyn Mateo", 40, 4, 688, 91], ["35T", "Zac Clute", 7, 2, 688, 91], ["35T", "Bob Anderson", 52, 1, 688, 91], ["38", "Alfredo Oriza", 29, 2, 687, 85], ["39T", "Lee Conerly", 42, 2, 686, 81], ["39T", "Camron Figg", 36, 0, 686, 81], ["39T", "Manuel Mason", 42, 0, 686, 81], ["42", "Jamas Middleton", 33, 2, 680, 77], ["43T", "Donnie Roberts", 44, 3, 678, 73], ["43T", "Crisanta Williams", 64, 3, 678, 73], ["43T", "Bill Schroeder", 28, 3, 678, 73], ["46", "Chuck Hufford", 46, 1, 677, 69], ["47T", "Todd Torell", 39, 4, 676, 66], ["47T", "Bobby Braxton", 25, 3, 676, 66]], prog: [["Jeremy Carnahan", 1368], ["Eric Alexander", 547], ["Jaqua Arrington", 274]] },
  '2025-12-07': { rows: [["1", "Chuck Hufford", 45, 0, 807, 1050], ["2", "Greg Burdsall", 7, 0, 779, 1150], ["3", "Dean Hale", 29, 4, 768, 608], ["4", "Sol Villena", 35, 0, 755, 274], ["5", "Tracy Morrow", 59, 0, 748, 255], ["6", "Nicki Beaudry", 57, 0, 747, 240], ["7", "Manuel Mason", 42, 0, 746, 225], ["8", "Alfredo Oriza", 29, 1, 738, 210], ["9", "Kyle Lutz", 10, 1, 729, 200], ["10", "Andrey Williams", 45, 3, 728, 190], ["11", "Adam Steen", 38, 0, 725, 180], ["12T", "Rolando Liscano", 32, 0, 723, 165], ["12T", "Terry Farr", 54, 3, 723, 165], ["14", "Huyen Thai", 17, 0, 719, 150], ["15", "Dennis Latham", 34, 1, 716, 140], ["16", "Recardo Ashton", 19, 0, 712, 135], ["17", "Angelo Remon", 26, 0, 708, 130], ["18", "Ken Opilun", 18, 0, 703, 125], ["19", "Donnie Roberts", 44, 2, 701, 120], ["20T", "Korby Kencayd", 31, 2, 700, 107], ["20T", "Tong Nguyen", 17, 0, 700, 107], ["22", "Louie Vinluan", 32, 0, 699, 100], ["23", "Brian Selck", 28, 3, 697, 95], ["24", "Kelly Ros", 45, 0, 694, 90], ["25", "Paul Kelly", 31, 2, 692, 86], ["26T", "Kannha Tong", 33, 1, 691, 82], ["26T", "Clemencia Lopez", 45, 5, 691, 82], ["28", "Steven Nolan", 29, 1, 690, 77], ["29", "Freddie de Guzman", 11, 0, 687, 75], ["30", "Skip Shear Jr", 9, 1, 686, 73], ["31", "Kim Pohlot", 38, 3, 684, 71], ["32T", "Jeremy Carnahan", 42, 0, 679, 68], ["32T", "Jeff Price", 16, 0, 679, 68], ["34", "Cory Pagdilao", 70, 5, 677, 65]], prog: [["Greg Burdsall", 625], ["Dean Hale", 313]] },
  '2025-12-14': { rows: [["1", "Kalym Henry", 1, "", 776, 2195], ["2", "Jeremy Lanouette", 15, "", 695, 1095], ["3-4", "Brandon Parker", 38, "", 728, 393], ["3-4", "Kris Tong", 37, "", 738, 393], ["5-8", "Austin Forrest", 36, "", 765, 240], ["5-8", "Stephanie Perrine", 33, "", 729, 240], ["5-8", "Keliikuewa Kalima-Marion", 25, "", 694, 240], ["5-8", "Ty Richardson", 50, "", 808, 240], ["9-16", "Brian Ward", 29, "", 682, 185], ["9-16", "Ruong Sa Tang", 23, "", 746, 185], ["9-16", "Brian Selck", 30, "", 708, 185], ["9-16", "Marilyn Mateo", 43, "", 688, 185], ["9-16", "Matthew Hert", 18, "", 758, 185], ["9-16", "Walt Dalrymple", 40, "", 748, 185], ["9-16", "Chandra Martinez", 19, "", 765, 185], ["9-16", "Calvin Jones", 15, "", 775, 185], ["17-18", "Jarad Burdine", 20, "", 692, 155], ["17-18", "Brian Peters", 1, "", 697, 155]], prog: [["Kalym Henry", 1090], ["Jeremy Lanouette", 545], ["Brandon Parker", 93], ["Kris Tong", 93]] },
  '2026-01-11': { rows: [["1", "Ty Richardson", 47, 0, 829, 3782], ["2", "Manuel Mason", 41, 1, 814, 1623], ["3", "Brett Harrison", 18, 0, 791, 850], ["4", "Ty Atkinson", 34, 0, 787, 295], ["5", "Thomas Donahue", 41, 0, 786, 280], ["6T", "Kris Tong", 35, 0, 783, 257], ["6T", "Derek Chan", 42, 0, 783, 257], ["8", "Eric Arkoncel", 6, 2, 782, 235], ["9T", "Leticia Salazar", 54, 2, 773, 215], ["9T", "Yanis Green", 6, 0, 773, 215], ["11", "Li'i Kalima-Marion", 27, 0, 768, 200], ["12", "Helen Salagan", 36, 1, 764, 195], ["13", "Sol Villena", 35, 0, 762, 190], ["14T", "William Hunter", 30, 0, 760, 177], ["14T", "Skip Shear Jr", 9, 0, 760, 177], ["16", "Richard Reeff", 24, 1, 759, 170], ["17T", "Rene Malicdan", 16, 2, 756, 160], ["17T", "Johnny Seng", 31, 3, 756, 160], ["19", "Gene Wheeler", 18, 0, 754, 150], ["20", "David Wade", 31, 1, 753, 145], ["21", "Tina Tran", 69, 1, 752, 140], ["22", "Kalym Henry", 0, 0, 748, 135], ["23T", "Jamie Sandige", 45, 0, 745, 128], ["23T", "Dakota James", 31, 0, 745, 128], ["25", "Joe Phinazee", 27, 1, 744, 120], ["26", "Ryan Markle", 19, 0, 739, 115], ["27", "Melvin Swagerty", 29, 1, 738, 111], ["28", "Dale Roberts Jr", 54, 1, 736, 107], ["29", "Alex Cady", 36, 0, 733, 103], ["30", "Brandon Parker", 37, 0, 732, 99], ["31", "Chace McSherry", 30, 1, 730, 96], ["32", "Bob Rouse", 33, 1, 729, 93], ["33", "Zachary Kober", 15, 1, 723, 90], ["34", "Cal Fisher", 19, 2, 720, 87], ["35", "Collin Dionne", 60, 0, 719, 84], ["36T", "Leo Morzo", 24, 0, 718, 80], ["36T", "Jimmy Nguyen", 42, 1, 718, 80], ["38", "Matthew Maggard", 22, 0, 717, 77], ["39", "DeeDee Clark", 46, 0, 711, 75], ["40", "Walt Dalrymple", 39, 0, 710, 73], ["41", "Cody Meier", 37, 2, 707, 71], ["42", "Robert Galdo", 27, 1, 706, 69], ["43T", "Charles Clarke", 23, 0, 704, 66], ["43T", "Chuck Hufford", 45, 0, 704, 66]], prog: [["Ty Richardson", 2682], ["Manuel Mason", 1073], ["Brett Harrison", 536]] },
  '2026-01-17': { rows: [["1", "Ed Arneson", 45, 5, 867, 1933], ["2T", "Yanis Green", 4, 0, 832, 940], ["2T", "Johnny Seng", 30, 2, 832, 940], ["4", "Robert Galdo", 27, 0, 805, 265], ["5", "Austin Forrest", 34, 1, 785, 250], ["6", "Young Pettengill", 45, 3, 775, 235], ["7", "Crisanta Williams", 65, 4, 757, 220], ["8T", "Stephanie Lanouette", 41, 2, 745, 197], ["8T", "Nicholas Buchanan", 26, 1, 745, 197], ["10", "Li'i Kalima-Marion", 26, 0, 740, 180], ["11T", "Naomi Krissak", 49, 1, 738, 165], ["11T", "Manuel Mason", 39, 0, 738, 165], ["13", "William Hunter", 29, 0, 737, 150], ["14", "Tong Nguyen", 18, 2, 736, 140], ["15", "Brian Peters", 0, 0, 733, 130], ["16", "Jerry Smith", 35, 1, 730, 125], ["17", "Cal Fisher", 19, 1, 729, 120], ["18", "Ken Osborne Sr", 18, 1, 724, 115], ["19", "Ty Richardson", 43, 0, 720, 110], ["20", "Walt Dalrymple", 39, 0, 719, 105], ["21", "Derek Chan", 40, 0, 713, 100], ["22", "Michael Miller", 28, 0, 708, 95], ["23T", "Tina Tran", 68, 0, 707, 89], ["23T", "Kare Tong", 33, 2, 707, 89], ["25", "Kris Tong", 34, 0, 704, 84], ["26", "Brian Selck", 27, 0, 701, 81], ["27", "Mark Clark", 48, 3, 699, 78], ["28", "Dennis Latham", 34, 1, 698, 75], ["29T", "Nelson Davis", 49, 0, 697, 72], ["29T", "Curtis Wikel", 27, 2, 697, 72], ["31", "James Black", 6, 0, 695, 69], ["32", "Amy VanWambeck", 55, 5, 691, 67], ["33", "Oscar Gestoso", 26, 2, 689, 65]], prog: [["Ed Arneson", 883], ["Yanis Green", 530], ["Johnny Seng", 530]] },
  '2026-01-25': { rows: [["1", "Dale Roberts Jr", 54, 0, 895, 2690], ["2T", "Dwayne Davis", 27, 3, 885, 900], ["2T", "Manuel Mason", 37, 0, 885, 900], ["4T", "Bobby Braxton", 25, 2, 868, 247], ["4T", "Collin Dionne", 58, 0, 868, 247], ["6", "Li'i Kalima-Marion", 25, 0, 867, 220], ["7", "Zachary Kober", 16, 0, 864, 205], ["8", "Red Mateo", 28, 3, 863, 190], ["9", "Ken Osborne Jr", 46, 4, 857, 175], ["10", "Chuck Marshall", 34, 5, 854, 160], ["11", "James Mitchell", 26, 0, 850, 150], ["12", "Bob Anderson", 52, 2, 847, 140], ["13", "Derek Chan", 39, 0, 843, 130], ["14", "Brian Ward", 27, 0, 833, 120], ["15", "Jeff Price", 18, 1, 825, 110], ["16", "Dare' Edosoman", 8, 1, 824, 105], ["17", "Alex Cady", 36, 0, 817, 100], ["18T", "Melvin Swagerty", 28, 0, 815, 93], ["18T", "Calvin Jones", 14, 2, 815, 93], ["20", "Paul Kelly", 33, 4, 812, 85], ["21", "Ken Osborne Sr", 17, 0, 810, 81], ["22", "David Sims", 31, 3, 808, 78], ["23", "Serina Reese", 39, 1, 806, 75], ["24", "Andy Snow", 13, 2, 797, 73], ["25", "Brett Scott Jr", 18, 1, 794, 71], ["26", "Ralph Thompson", 29, 5, 789, 69], ["27", "Andy Darr", 19, 2, 787, 67], ["28", "Todd Roney", 25, 0, 781, 65]], prog: [["Dale Roberts Jr", 1690], ["Dwayne Davis", 507], ["Manuel Mason", 507]] },
  '2026-02-01': { rows: [["1", "Samson Ibale", -2, 4, 847, 2208], ["2", "Skip Shear Jr", 9, 0, 803, 988], ["3", "Alex Cady", 36, 0, 797, 503], ["4", "DeeDee Clark", 45, 0, 780, 245], ["5", "Ed Berg Jr", 23, 0, 771, 230], ["6", "Johnny Seng", 29, 1, 765, 220], ["7", "Adam Taylor", 30, 3, 760, 210], ["8", "Ruben Cortinas", 31, 0, 756, 200], ["9T", "Andy Snow", 13, 1, 753, 185], ["9T", "Derek Chan", 39, 0, 753, 185], ["11", "Matthew Hert", 18, 1, 751, 170], ["12", "Jaqua Arrington", 22, 0, 749, 165], ["13T", "Don Moseng", 17, 2, 745, 158], ["13T", "Thang Duc Thai", 13, 1, 745, 158], ["15T", "Osvaldo Gonzales", 39, 0, 744, 147], ["15T", "Derek Shields", 25, 3, 744, 147], ["17", "Calvin Jones", 14, 1, 743, 140], ["18", "Terry Farr", 54, 3, 740, 135], ["19", "Brian Kuykendall", 26, 0, 739, 130], ["20", "James Black", 6, 0, 738, 125], ["21", "Tristan Curtis", 9, 0, 732, 120], ["22T", "Yanis Green", 2, 0, 731, 113], ["22T", "Evan Adkins", 27, 0, 731, 113], ["24T", "Andy Darr", 19, 1, 729, 102], ["24T", "Steven Nolan", 30, 2, 729, 102], ["26", "Brian Peters", 0, 0, 727, 95], ["27", "Mary Bridgman", 26, 2, 725, 90], ["28", "Rob Blaisdell", 20, 1, 724, 86], ["29", "Oscar Gestoso", 26, 2, 718, 82], ["30", "Tong Nguyen", 17, 1, 715, 78], ["31T", "Todd Bleakmore", 27, 0, 709, 73], ["31T", "Evelyn Kraft", 30, 0, 709, 73], ["33", "Ken Osborne Sr", 17, 0, 704, 69], ["34", "James Mitchell", 26, 0, 700, 67], ["35", "Dare' Edosoman", 8, 0, 695, 65]], prog: [["Samson Ibale", 1158], ["Skip Shear Jr", 463], ["Alex Cady", 232]] },
  '2026-02-08': { rows: [["1", "Yanis Green", 1, 0, 834, 2241], ["2", "Calvin Jones", 13, 0, 827, 1006], ["3", "Jeremy Lanouette", 13, 2, 816, 525], ["4", "Joe Fincher Jr", 15, 2, 787, 280], ["5", "Derek Chan", 37, 0, 781, 265], ["6", "Jeremy Price", 16, 1, 778, 250], ["7", "Frank Cruz Jr.", 24, 0, 776, 235], ["8", "Shawn Donahue", 22, 0, 775, 220], ["9T", "Manuel Mason", 36, 1, 767, 205], ["9T", "Devis Compton", 31, 1, 767, 205], ["11", "Brandon Parker", 37, 1, 765, 190], ["12", "Li'i Kalima-Marion", 24, 1, 762, 180], ["13", "Jesse Sherman", 20, 1, 760, 170], ["14", "Jon Schneider", 20, 2, 759, 160], ["15", "Dennis Latham", 34, 0, 757, 150], ["16", "Nathan Koprek", 16, 0, 755, 140], ["17", "Crisanta Williams", 64, 3, 753, 135], ["18", "Kevin Chaffee", 22, 0, 752, 130], ["19", "Keo Sai", 49, 1, 748, 126], ["20T", "Johnny Seng", 29, 0, 746, 116], ["20T", "Mary Bridgman", 25, 1, 746, 116], ["20T", "James Black", 6, 0, 746, 116], ["20T", "Red Mateo", 28, 2, 746, 116], ["24", "Kelly Wells", 27, 1, 743, 106], ["25T", "Joel Brown", 37, 5, 740, 101], ["25T", "Dale Coleman", 24, 0, 740, 101], ["27", "Bob Anderson", 52, 1, 738, 96], ["28", "Brett Harrison", 16, 1, 737, 93], ["29T", "Aidan Kreider", 54, 0, 735, 89], ["29T", "Ashley Kochel", 34, 1, 735, 89], ["31", "Alex Cady", 33, 0, 728, 84], ["32", "Zach Mudd", 31, 1, 727, 81], ["33", "Hans Rohr", 27, 0, 726, 78], ["34", "Collin Dionne", 58, 0, 725, 75], ["35T", "Jeremy Carnahan", 43, 0, 722, 72], ["35T", "Serina Reese", 39, 0, 722, 72], ["37", "Thang Duc Thai", 12, 0, 720, 69], ["38", "Andy Snow", 11, 0, 719, 67], ["39", "Ty Richardson", 41, 0, 715, 65]], prog: [["Yanis Green", 1141], ["Calvin Jones", 456], ["Jeremy Lanouette", 228]] },
  '2026-02-15': { rows: [["1", "Andy Darr", 20, 0, 826, 2379], ["2", "Zac Clute", 7, 1, 774, 1061], ["3", "Yanis Green", 0, 0, 771, 548], ["4", "Ty Atkinson", 31, 2, 769, 275], ["5", "Angelo Remon", 26, 0, 768, 260], ["6", "Samson Ibale", -4, 1, 766, 245], ["7", "Nathan Westfall", 14, 0, 754, 230], ["8", "Will Andrews", 27, 0, 751, 215], ["9", "Red Mateo", 28, 2, 747, 200], ["10T", "Paul Kelly", 34, 4, 736, 185], ["10T", "Francis Limpo", 45, 2, 736, 185], ["12", "Miguel Alagar", 11, 2, 729, 170], ["13", "Jack Dompier", 26, 2, 724, 160], ["14", "Terry Farr", 53, 2, 723, 150], ["15", "Mark Clark", 48, 2, 722, 140], ["16", "Don Moseng", 17, 1, 719, 130], ["17", "Todd Roney", 25, 0, 718, 125], ["18", "Ed Arneson", 45, 1, 717, 120], ["19T", "Bob Rouse", 32, 1, 715, 113], ["19T", "Oscar Gestoso", 26, 2, 715, 113], ["21T", "Nicki Beaudry", 52, 0, 708, 103], ["21T", "Derek Chan", 36, 0, 708, 103], ["23T", "Will Houghtaling", 44, 2, 705, 93], ["23T", "Joe Fincher Jr", 14, 0, 705, 93], ["23T", "Andy Snow", 10, 0, 705, 93], ["26", "Bob Berryman", 16, 1, 703, 87], ["27", "Marilyn Mateo", 39, 3, 698, 84], ["28T", "Walt Dalrymple", 40, 2, 697, 80], ["28T", "Alex Logsdon", 11, 1, 697, 80], ["30", "Nicholas Buchanan", 26, 1, 695, 75], ["31", "Charles Clarke", 22, 0, 694, 73], ["32", "Crystal Morrell", 43, 0, 693, 71], ["33T", "Sol Villena", 34, 0, 692, 68], ["33T", "Osvaldo Gonzales", 38, 0, 692, 68], ["35", "Cesar Lim", 14, 2, 691, 65]], prog: [["Andy Darr", 1279], ["Zac Clute", 511], ["Yanis Green", 255]] },
  '2026-02-21': { rows: [["1", "Manuel Mason", 36, 0, 847, 2276], ["2", "Stephanie Lanouette", 41, 1, 824, 1020], ["3", "Alec Nelson", 27, 0, 776, 397], ["4", "Todd Roney", 22, 0, 771, 270], ["5", "Paul Mann", 28, 1, 769, 260], ["6", "David Pinto", 54, 0, 768, 250], ["7T", "Tom Welt", 33, 1, 763, 235], ["7T", "Johnny Seng", 29, 0, 763, 235], ["9", "Jodi Alto", 28, 0, 761, 220], ["10", "Joe Fincher Jr", 14, 0, 759, 210], ["11", "Jeremy Lanouette", 13, 0, 757, 200], ["12", "Isaac Joseph", 28, 3, 753, 195], ["13", "Paul Kelly", 34, 3, 749, 190], ["14", "Terry Farr", 53, 1, 747, 185], ["15", "Collin Dionne", 57, 0, 745, 180], ["16", "Walt Dalrymple", 40, 1, 744, 175], ["17T", "Jenn Hall", 36, 0, 740, 163], ["17T", "Andy Snow", 9, 0, 740, 163], ["19T", "Dean Lindley", 34, 0, 738, 148], ["19T", "Tina Tran", 66, 1, 738, 148], ["19T", "Crisanta Williams", 64, 2, 738, 148], ["19T", "James Mitchell", 25, 0, 738, 148], ["23T", "Nathan Westfall", 14, 0, 736, 135], ["23T", "David Wade", 31, 2, 736, 135], ["25", "Ruong Tang", 23, 4, 734, 125], ["26", "Chuck Hufford", 45, 1, 727, 120], ["27", "Thang Duc Thai", 12, 0, 726, 115], ["28T", "Jennifer McIntosh", 58, 4, 722, 109], ["28T", "Todd Heath", 66, 0, 722, 109], ["30T", "Jimmy Nguyen", 40, 0, 719, 100], ["30T", "Oscar Gestoso", 26, 1, 719, 100], ["32T", "Joyce Roberts", 53, 3, 717, 95], ["32T", "Austin Forrest", 33, 0, 717, 95], ["34T", "Teddy Drake", 49, 4, 716, 90], ["34T", "Joshua Brown", 12, 0, 716, 90], ["36", "Andy Darr", 18, 0, 715, 84], ["37", "Heather Schaaf", 35, 1, 713, 81], ["38", "Derek Chan", 34, 0, 712, 78], ["39T", "Douglas Hanson", 31, 3, 708, 75], ["39T", "Drake Heuer", 51, 0, 708, 75], ["41", "Red Mateo", 27, 0, 707, 70], ["42", "Dare' Edosoman", 8, 0, 706, 69], ["43T", "James Sims", 70, 0, 704, 66], ["43T", "Mary Reifel", 35, 2, 704, 66]], prog: [["Manuel Mason", 1176], ["Stephanie Lanouette", 470], ["Alec Nelson", 117]] },
  '2026-03-01': { rows: [["1", "Ruta Hert", 60, 2, 820, 2460], ["2", "Stephanie Lanouette", 40, 0, 807, 1089], ["3", "Andy Snow", 9, 0, 804, 579], ["4", "John Hart", 28, 4, 791, 280], ["5", "Anthony Balane", 12, 4, 789, 265], ["6", "Terry Farr", 52, 0, 780, 250], ["7", "Andrey Williams", 47, 5, 776, 235], ["8", "Tahjei Materne", 59, 2, 774, 220], ["9", "William Poole", 63, 2, 771, 210], ["10", "Thang Duc Thai", 11, 0, 770, 200], ["11T", "James Black", 5, 2, 769, 185], ["11T", "Bria Johnson", 51, 2, 769, 185], ["13", "Dwayne Davis", 29, 1, 766, 170], ["14", "Johnny Seng", 27, 0, 764, 160], ["15", "Donnie Roberts", 44, 3, 762, 150], ["16", "Kevin Mock", 18, 0, 758, 140], ["17", "Jeff Price", 18, 0, 757, 135], ["18", "Jeremy Price", 16, 0, 755, 130], ["19", "Kenny Burnside", 3, 2, 754, 125], ["20", "Charles Clarke", 22, 0, 749, 120], ["21", "Joe Fincher Jr", 13, 0, 748, 115], ["22T", "Mark Clark", 47, 1, 747, 107], ["22T", "David Wade", 31, 2, 747, 107], ["24", "Joseph Frank III", 33, 5, 745, 100], ["25", "Yabsira Yoseph", 19, 2, 740, 95], ["26", "Walt Dalrymple", 40, 0, 739, 90], ["27", "Derek Chan", 32, 0, 736, 87], ["28", "Joe Phinazee", 26, 0, 732, 84], ["29", "Zac Clute", 6, 1, 731, 81], ["30", "Ken Osborne Jr", 46, 3, 724, 79], ["31T", "Melvin Swagerty", 29, 1, 722, 76], ["31T", "Jack Dompier", 26, 1, 722, 76], ["33", "Keo Sai", 49, 0, 720, 73], ["34", "Jason Hummell", 0, 1, 710, 71], ["35", "Yanis Green", -1, 0, 709, 69], ["36", "Nicholas Buchanan", 26, 0, 707, 67], ["37T", "Collin Dionne", 55, 0, 701, 33], ["37T", "Nicholas Pagdilao", 50, 3, 701, 33]], prog: [["Ruta Hert", 1410], ["Stephanie Lanouette", 564], ["Andy Snow", 282]] },
  '2026-03-08': { rows: [["1", "Eric Stevens", 13, 0, 849, 2497], ["2", "Collin Dionne", 54, 0, 813, 1114], ["3", "Joshua Brown", 12, 0, 806, 593], ["4", "Cal Fisher", 18, 1, 799, 307], ["5", "Jesse Sherman", 21, 1, 795, 293], ["6", "Steven Nolan", 30, 3, 772, 280], ["7", "Isaac Joseph", 28, 3, 768, 270], ["8T", "Oscar Gestoso", 27, 0, 753, 250], ["8T", "Paul Butorajac", 67, 3, 753, 250], ["8T", "Irene Balane", 44, 3, 753, 250], ["11T", "David Wade", 30, 1, 752, 225], ["11T", "Nelson Davis", 48, 1, 752, 225], ["13", "Stephanie Perrine", 30, 0, 750, 210], ["14", "Crisanta Williams", 63, 2, 748, 200], ["15", "Huyen Thai", 19, 3, 741, 190], ["16T", "Jeremy Price", 15, 0, 739, 177], ["16T", "Amy Silverhorn", 33, 2, 739, 177], ["18T", "Jason Hitchcock", 54, 0, 737, 167.5], ["18T", "Zac Clute", 6, 0, 737, 167.5], ["20T", "Brandon Parker", 37, 1, 736, 155], ["20T", "Matthew Hert", 17, 1, 736, 155], ["20T", "John Hart", 27, 1, 736, 155], ["23", "Walt Dalrymple", 40, 0, 733, 145], ["24", "Johnny Seng", 26, 0, 728, 140], ["25T", "Nicholas Pagdilao", 50, 2, 727, 134], ["25T", "Jessica Smith", 42, 1, 727, 134], ["27", "Jay Burdine", 20, 0, 725, 130], ["28", "Karl Helbich", 28, 1, 724, 127], ["29T", "Brett Schaaf", 29, 1, 721, 123], ["29T", "Nicholas Buchanan", 26, 0, 721, 123], ["31", "Mary Bridgman", 24, 1, 720, 118], ["32T", "Ty Atkinson", 30, 1, 718, 112], ["32T", "Teddy Drake", 47, 3, 718, 112], ["32T", "Skip Shear Jr", 7, 1, 718, 112], ["35", "Tina Tran", 66, 0, 717, 106], ["36", "Michi Price", 60, 1, 711, 103], ["37T", "Ruta Hert", 58, 0, 710, 99], ["37T", "Alex Cady", 30, 1, 710, 99], ["39T", "Manuel Mason", 32, 0, 709, 93], ["39T", "Amy VanWambeck", 57, 5, 709, 93], ["41T", "Jeremy Lanouette", 11, 1, 708, 87], ["41T", "Andy Snow", 9, 0, 708, 87], ["43T", "Marilyn Mateo", 39, 3, 706, 82], ["43T", "Jay Pannette", 15, 1, 706, 82], ["45T", "Brett Scott Jr", 20, 0, 705, 78], ["45T", "Raymond Inocentes Sr", 31, 2, 705, 78], ["47", "Joe Fincher Jr", 12, 0, 703, 75], ["48T", "Anthony Balane", 12, 2, 702, 72], ["48T", "Mark Clark", 46, 0, 702, 72], ["50T", "Dennis Latham", 34, 0, 695, 68], ["50T", "Aethan Balane", 16, 1, 695, 68], ["52T", "Andrey Williams", 47, 3, 691, 33], ["52T", "William Hunter", 28, 1, 691, 33]], prog: [["Eric Stevens", 1347], ["Collin Dionne", 539], ["Joshua Brown", 269]] },
  '2026-03-15': { rows: [["1", "Stephanie Lanouette", 41, "", 709, 2910], ["2", "Andrey Williams", 47, "", 786, 1280], ["3-4", "Ashley Kochel", 34, "", 805, 470], ["3-4", "Yanis Green", 1, "", 701, 470], ["5-8", "Red Mateo", 28, "", 772, 250], ["5-8", "James Mitchell", 24, "", 727, 250], ["5-8", "Huyen Thai", 20, "", 752, 250], ["5-8", "Walt Dalrymple", 40, "", 743, 250], ["9-16", "Charles Daughery Jr.", 24, "", 706, 200], ["9-16", "Bill Henry", 22, "", 750, 200], ["9-16", "Austin Forrest", 32, "", 724, 200], ["9-16", "Bill Hunter", 28, "", 751, 200], ["9-16", "Rolando Liscano", 39, "", 765, 200], ["9-16", "Zac Clute", 6, "", 692, 200], ["9-16", "Ruta Hert", 57, "", 702, 200], ["9-16", "Bien Garcia", 30, "", 801, 200], ["17-33", "Dan Vance", 58, "", 798, 160], ["17-33", "Alex Cady", 28, "", 751, 160], ["17-33", "Joel Brown", 42, "", 780, 160], ["17-33", "Thang Duc Thai", 12, "", 759, 160], ["17-33", "Steve Nolan", 30, "", 778, 160], ["17-33", "Jeremy Price", 14, "", 805, 160], ["17-33", "Andy Snow", 9, "", 711, 160], ["17-33", "Jon Schneider", 24, "", 708, 160], ["17-33", "David Pettengill", 46, "", 699, 160], ["17-33", "Jeremy Lanouette", 11, "", 682, 160], ["17-33", "Paul Kelly", 37, "", 763, 160], ["17-33", "Kalym Henry", 0, "", 735, 160], ["17-33", "Dietrich Jones", 29, "", 711, 160], ["17-33", "Samson Ibale", -1, "", 781, 160], ["17-33", "Andrew Fuller", 43, "", 699, 160], ["17-33", "Jeffrey Price", 19, "", 744, 160], ["17-33", "Tina Tran", 64, "", 739, 160], ["34-49", "Dale Roberts Jr", 58, "", 747, 120], ["34-49", "Collin Dionne", 48, "", 735, 120], ["34-49", "Young Pettengill", 46, "", 686, 120], ["34-49", "Steve Taylor", 49, "", 698, 120], ["34-49", "Joe Fincher Jr", 11, "", 734, 120], ["34-49", "Brett Scott", 20, "", 740, 120], ["34-49", "Leticia Salazar", 52, "", 741, 120], ["34-49", "Dennis Latham", 33, "", 693, 120], ["34-49", "Matthew Hert", 17, "", 659, 120], ["34-49", "James Black", 7, "", 685, 120], ["34-49", "Marshall Carter", 41, "", 714, 120], ["34-49", "Jay Pannette", 15, "", 720, 120], ["34-49", "Earnest Jones", 62, "", 702, 120], ["34-49", "Ty Atkinson", 29, "", 722, 120], ["34-49", "Douglas Hanson", 36, "", 683, 120], ["34-49", "John Autry", 18, "", 704, 120]], prog: [["Stephanie Lanouette", 1700], ["Andrey Williams", 680], ["Ashley Kochel", 170], ["Yanis Green", 170]] },
  '2026-03-29': { rows: [["1", "Rob Hess", 29, 3, 808, 2590], ["2", "Blake Lord-Wittig", 9, 2, 799, 1141], ["3", "Charles Daughery Jr", 22, 1, 787, 591], ["4", "Joseph Frank III", 33, 4, 784, 265], ["5", "Kris Tong", 33, 1, 774, 250], ["6", "Tina Tran", 63, 0, 765, 240], ["7", "Lee Conerly", 42, 2, 758, 230], ["8T", "Adam Dreller", 46, 1, 757, 215], ["8T", "Ty Atkinson", 28, 0, 757, 215], ["10", "Mark Pierovich", 58, 0, 752, 200], ["11T", "Jason Hitchcock", 43, 0, 751, 185], ["11T", "Kevin Cato", 36, 0, 751, 185], ["13", "Will Andrews", 29, 1, 746, 175], ["14", "Tong Nguyen", 17, 0, 743, 170], ["15", "Ashley Kochel", 32, 0, 737, 165], ["16", "Rolando Liscano", 33, 4, 736, 160], ["17", "Derek Chan", 31, 1, 734, 155], ["18T", "Bob Anderson", 52, 1, 731, 147], ["18T", "William Hunter", 27, 0, 731, 147], ["20", "Li'i Kalima-Marion", 24, 2, 730, 140], ["21", "Austin Forrest", 31, 0, 724, 135], ["22T", "Johnny Seng", 27, 1, 723, 128], ["22T", "Derek Shields", 24, 2, 723, 128], ["24", "Charles Veloni", 27, 0, 719, 120], ["25", "Ryan Markle", 15, 0, 717, 115], ["26", "Collin Dionne", 47, 0, 715, 110], ["27", "Steven Nolan", 28, 0, 713, 105], ["28", "Jessica Smith", 41, 0, 710, 100], ["29", "Francis Limpo", 44, 1, 709, 96], ["30", "Jesse Sherman", 20, 1, 705, 93], ["31", "Jesse Nagler", 56, 0, 703, 90], ["32", "Osvaldo Gonzales", 38, 0, 701, 87], ["33", "Andy Snow", 8, 0, 700, 84], ["34", "Denice Walters", 62, 1, 699, 81], ["35", "Nicholas Pagdilao", 49, 2, 695, 78], ["36", "Jon Schneider", 21, 1, 692, 75], ["37", "Nicholas Buchanan", 27, 0, 691, 72], ["38", "Brett Harrison", 18, 1, 688, 69], ["39", "Yanis Green", 0, 0, 687, 67], ["40", "Mario Batang", 35, 1, 686, 65]], prog: [["Rob Hess", 1540], ["Blake Lord-Wittig", 616], ["Charles Daughery Jr", 308]] },
  '2026-04-04': { rows: [["1", "Manuel Mason", 32, 2, 884, 2328], ["2", "Andy Darr", 19, 1, 827, 1036], ["3", "Dale Roberts Jr", 55, 2, 817, 544], ["4", "Stephanie Lanouette", 40, 1, 801, 270], ["5", "Tarry Rohr", 54, 2, 800, 255], ["6T", "Jerry Smith", 37, 2, 795, 235], ["6T", "Thang Duc Thai", 10, 0, 795, 235], ["8", "Andrew Rein", 18, 0, 788, 220], ["9", "Rob Hess", 27, 0, 783, 210], ["10", "Tong Nguyen", 16, 0, 770, 200], ["11", "Earl Kleist", 13, 3, 766, 190], ["12", "Troy Breeding", 20, 3, 764, 180], ["13", "Jamal Muhammad", 21, 1, 756, 170], ["14T", "Michael Pruitt", 36, 3, 754, 155], ["14T", "Nicholas Pagdilao", 49, 1, 754, 155], ["16", "Paul Mann", 27, 0, 750, 145], ["17", "Saquin White", 18, 0, 749, 140], ["18", "Crisanta Williams", 61, 2, 746, 135], ["19", "Ashley Kochel", 30, 0, 743, 130], ["20", "Oscar Gestoso", 27, 1, 738, 125], ["21", "Rolando Liscano", 33, 3, 735, 120], ["22", "Travis Washington", 49, 5, 734, 115], ["23", "Charles Daughery Jr", 20, 0, 733, 110], ["24", "Cal Fisher", 18, 1, 730, 105], ["25", "Kadie Dicken", 6, 0, 724, 100], ["26", "Troy Fischlin", 34, 3, 723, 95], ["27", "Johnny Seng", 27, 0, 721, 91], ["28", "Zachary Kober", 16, 0, 717, 88], ["29", "Frank Cruz Jr.", 21, 1, 716, 85], ["30", "Li'i Kalima-Marion", 24, 1, 715, 82], ["31", "Bob Berryman", 18, 1, 713, 79], ["32", "Chuck Hufford", 45, 1, 711, 77], ["33T", "Ruta Hert", 56, 0, 705, 74], ["33T", "Todd Roney", 15, 1, 705, 74], ["35", "Serina Reese", 39, 1, 703, 71], ["36T", "Tina Tran", 60, 0, 702, 67], ["36T", "Jesse Sherman", 19, 0, 702, 67], ["36T", "Jessica Smith", 40, 0, 702, 67]], prog: [["Manuel Mason", 1278], ["Andy Darr", 511], ["Dale Roberts Jr", 256]] },
  '2026-04-12': { rows: [["1", "Chuck Marshall", 35, 5, 840, 2378], ["2", "Yanis Green", 0, 0, 832, 1061], ["3", "Earl Kleist", 12, 2, 813, 526], ["4", "Stephanie Lanouette", 39, 0, 808, 260], ["5", "Thomas Donahue", 38, 1, 785, 250], ["6", "Samson Ibale", -1, 1, 782, 240], ["7", "Edwin Tuttle", 40, 0, 778, 230], ["8", "Johnny Seng", 26, 0, 774, 220], ["9", "Crisanta Williams", 60, 1, 772, 210], ["10", "Shawn Donahue", 20, 0, 766, 200], ["11", "Clemencia Lopez", 45, 4, 758, 190], ["12", "Anthony Balane", 12, 1, 755, 180], ["13", "Tim Dzierzanowski", 25, 2, 751, 175], ["14T", "Ruta Hert", 55, 0, 747, 167], ["14T", "Will Twyman", 28, 2, 747, 167], ["16", "Brandon Parker", 36, 1, 744, 160], ["17", "Dennis Latham", 33, 0, 739, 155], ["18T", "Ayden Gallup", 20, 1, 738, 145], ["18T", "Lance Leyes", 41, 3, 738, 145], ["18T", "Li'i Kalima-Marion", 23, 0, 738, 145], ["21", "Joshua Brown", 11, 2, 734, 135], ["22", "Jamal Muhammad", 20, 0, 731, 130], ["23", "Bien Garcia", 27, 1, 728, 125], ["24", "Walt Dalrymple", 38, 0, 726, 120], ["25", "Rolando Liscano", 32, 2, 724, 115], ["26", "Kakkada Tho", 40, 0, 720, 110], ["27T", "Cory Pagdilao", 70, 5, 717, 103], ["27T", "Marilyn Mateo", 38, 3, 717, 103], ["29", "Kim Pohlot", 40, 3, 715, 95], ["30T", "Jason Parker", 9, 0, 714, 88], ["30T", "Tong Nguyen", 15, 0, 714, 88], ["32T", "Brett Harrison", 18, 0, 712, 83], ["32T", "Kathy Matthews", 49, 2, 712, 83], ["34", "Manuel Mason", 29, 0, 711, 78], ["35", "Frank Cruz Jr.", 20, 0, 710, 75], ["36", "Robert Galdo", 27, 3, 709, 73], ["37", "Teddy Drake", 47, 3, 707, 71], ["38", "Thang Duc Thai", 9, 0, 702, 69], ["39T", "Bobby Braxton", 25, 0, 700, 66], ["39T", "Dare' Edosoman", 9, 1, 700, 66]], prog: [["Chuck Marshall", 1278], ["Yanis Green", 511], ["Earl Kleist", 256]] },
  '2026-04-25': { rows: [["1", "Manuel Mason", 29, 1, 836, 2354], ["2", "Oscar Mercado", 61, 1, 833, 1052], ["3", "Paul Kelly", 32, 0, 829, 556], ["4", "Steve Taylor", 48, 1, 813, 285], ["5", "Thang Duc Thai", 10, 0, 795, 265], ["6", "Earl Kleist", 10, 0, 788, 250], ["7", "Teddy Drake", 47, 2, 784, 240], ["8", "Jenn Hall", 35, 0, 767, 230], ["9T", "Bill Sprinkle", 38, 5, 759, 215], ["9T", "Rich Mulryan", 26, 0, 759, 215], ["11", "Mike Miller", 34, 2, 757, 200], ["12", "Steven Nolan", 29, 2, 749, 190], ["13", "Tina Tran", 59, 0, 748, 180], ["14", "Douglas Hanson", 35, 4, 747, 170], ["15", "James Black", 7, 2, 745, 160], ["16T", "Red Mateo", 26, 0, 741, 153], ["16T", "Melvin Swagerty", 29, 0, 741, 153], ["18", "Dale Roberts Jr", 52, 0, 739, 145], ["19", "Frank Cruz Jr.", 19, 0, 737, 140], ["20", "James Mitchell", 24, 1, 736, 135], ["21T", "Joe Fincher Jr", 11, 0, 735, 125], ["21T", "John Hart", 28, 1, 735, 125], ["21T", "Terry Farr", 51, 1, 735, 125], ["24", "Chuck Marshall", 33, 0, 734, 115], ["25", "Brian Selck", 27, 3, 729, 110], ["26", "Monique Graham", 65, 0, 728, 105], ["27", "Andrey Williams", 43, 2, 727, 100], ["28", "Lance Leyes", 40, 2, 726, 97], ["29", "Tong Nguyen", 13, 0, 723, 94], ["30", "Nicholas Pagdilao", 49, 1, 722, 91], ["31T", "Jerry Smith", 36, 0, 716, 85], ["31T", "Joel Brown", 37, 5, 716, 85], ["31T", "Brett Harrison", 17, 0, 716, 85], ["34T", "Eric Alexander", 44, 1, 715, 80], ["34T", "Jessica Smith", 39, 0, 715, 80], ["36", "Bobby Braxton", 25, 0, 713, 77], ["37T", "Stephanie Lanouette", 36, 0, 712, 73], ["37T", "Ashley Kochel", 29, 0, 712, 73], ["37T", "Joseph Frank III", 33, 1, 712, 73], ["40", "Osvaldo Gonzales", 38, 0, 710, 69], ["41T", "Young Pettengill", 44, 0, 708, 66], ["41T", "Troy Fischlin", 34, 2, 708, 66]], prog: [["Manuel Mason", 1254], ["Oscar Mercado", 502], ["Paul Kelly", 251]] },
  '2026-05-09': { rows: [["1", "Alex Cady", 27, 0, 858, 2423], ["2", "Bob Anderson", 50, 1, 856, 1084], ["3T", "Brett Harrison", 17, 0, 848, 418], ["3T", "Michelle Galdo", 34, 0, 848, 418], ["5", "Adam Dreller", 44, 0, 844, 265], ["6", "Curtis Baskett", 13, 0, 821, 250], ["7", "Greg Westergren", 22, 2, 818, 240], ["8", "Aidan Kreider", 57, 1, 808, 230], ["9", "Blake Darr", 17, 2, 806, 225], ["10", "Samson Ibale", -1, 2, 801, 220], ["11", "Miles Nerona", 7, 0, 799, 215], ["12", "Joe Frank Jr", 56, 2, 797, 210], ["13", "Andy Darr", 16, 1, 788, 205], ["14", "Kathy Matthews", 49, 0, 784, 200], ["15", "Tong Nguyen", 13, 1, 783, 195], ["16T", "Dale Roberts Jr", 52, 0, 780, 187], ["16T", "Becky Whitney", 35, 0, 780, 187], ["18", "Willy Downs", 31, 2, 779, 180], ["19", "Chuck Hufford", 45, 1, 774, 175], ["20", "Robert Galdo", 26, 0, 772, 170], ["21", "Anthony Balane", 11, 0, 771, 165], ["22", "Dyson Hindberg", 0, 0, 766, 160], ["23", "Alex Logsdon", 13, 0, 765, 155], ["24", "David Suom", 54, 1, 764, 150], ["25", "Elan Boynes-Page", 23, 0, 763, 145], ["26T", "Cesar Lim", 14, 0, 760, 137], ["26T", "Remigio Serrano", 43, 4, 760, 137], ["28T", "Leann Schroeder", 20, 2, 758, 130], ["28T", "Bien Garcia", 27, 2, 758, 130], ["30T", "Maria Stuckey", 50, 0, 757, 124], ["30T", "Bob Rouse", 33, 3, 757, 124], ["32", "Bill Sprinkle", 38, 3, 755, 120], ["33", "Earl Kleist", 9, 0, 754, 117], ["34T", "Oscar Gestoso", 26, 0, 753, 112], ["34T", "Marshall Carter", 36, 4, 753, 112], ["36", "Kris Tong", 32, 0, 751, 108], ["37", "L.C. Cofield", 32, 4, 750, 105], ["38", "David Sims", 33, 5, 749, 102], ["39T", "Ashley Kochel", 29, 0, 745, 96], ["39T", "Nicholas Buchanan", 27, 0, 745, 96], ["39T", "Tuesday Malicdan", 45, 1, 745, 96], ["42T", "Tina Tran", 58, 0, 743, 87], ["42T", "Douglas Hanson", 35, 0, 743, 87], ["42T", "Nelson Davis", 47, 0, 743, 87], ["45T", "Steven Nolan", 28, 2, 742, 78], ["45T", "Charles Clarke", 25, 2, 742, 78], ["45T", "Chuck Marshall", 32, 0, 742, 78], ["45T", "Jay Pannette", 13, 0, 742, 78], ["49", "Andrey Williams", 43, 2, 740, 73], ["50", "Brian Ward", 27, 3, 739, 71], ["51", "Serina Reese", 39, 1, 738, 69], ["52", "Ericson Natividad", 20, 0, 737, 67], ["53T", "William Hunter", 27, 0, 736, 25], ["53T", "Stephanie Lanouette", 36, 0, 736, 25], ["53T", "Bob Berryman", 20, 0, 736, 25]], prog: [["Alex Cady", 1273], ["Bob Anderson", 509], ["Brett Harrison", 127], ["Michelle Galdo", 127]] },
  '2026-05-24': { rows: [["1", "Stephanie Perrine", 29, 0, 701, 3029], ["2", "Earl Kleist", 9, 0, 797, 1340], ["3-4", "Tarry Rohr", 54, 0, 792, 492], ["3-4", "William Hunter", 26, 0, 799, 320], ["5-8", "Aidan Kreider", 55, 0, 730, 280], ["5-8", "Adam Steen", 42, 2, 750, 280], ["5-8", "Kris Koepke", 36, 3, 759, 280], ["5-8", "LC Cofield", 31, 3, 764, 280], ["9-16", "Jacob Phillips", 32, 0, 677, 225], ["9-16", "Thomas Donahue", 35, 0, 734, 225], ["9-16", "Joseph Frank III", 34, 0, 726, 225], ["9-16", "Andy Snow", 9, 4, 718, 225], ["9-16", "Jesse McReynolds", 3, 0, 779, 225], ["9-16", "Steve Taylor", 46, 0, 695, 225], ["9-16", "Korby Kencayd", 31, 2, 698, 225], ["9-16", "Kevin Cato", 35, 0, 758, 225], ["17-32", "David Sims", 32, 4, 840, 170], ["17-32", "Joyce Roberts", 54, 3, 834, 170], ["17-32", "Tina Tran", 58, 0, 810, 170], ["17-32", "Kahlee Barrio", 50, 0, 794, 170], ["17-32", "Yanis Green", -1, 3, 785, 170], ["17-32", "Paul Kelly", 27, 1, 764, 170], ["17-32", "Brian Ward", 27, 0, 751, 170], ["17-32", "Rene Malicdan", 16, 1, 755, 170], ["17-32", "Armstrong Joni", 63, 0, 749, 170], ["17-32", "Jeff Price", 20, 1, 746, 170], ["17-32", "Jessica Smith", 39, 0, 743, 170], ["17-32", "Kim Pohlot", 39, 1, 734, 170], ["17-32", "Jon Schneider", 22, 1, 728, 170], ["17-32", "Amy Silverhorn", 32, 1, 695, 170], ["17-32", "Robert Galdo", 26, 0, 692, 170], ["17-32", "Samson Ibale", -2, 1, 691, 170], ["33-45", "Brian Selck", 27, 0, 779, 130], ["33-45", "Clemencia Lopez", 44, 0, 695, 130], ["33-45", "James Black", 7, 1, 812, 130], ["33-45", "Karl Helbich", 27, 0, 762, 130], ["33-45", "Joe Frank Jr", 55, 0, 698, 130], ["33-45", "James Federe", 17, 1, 743, 130], ["33-45", "Paul Butorajac", 65, 0, 731, 130], ["33-45", "Jay Pannette", 13, 0, 720, 130], ["33-45", "Osvaldo Gonzales", 37, 1, 717, 130], ["33-45", "Becky Whitney", 31, 0, 700, 130], ["33-45", "Huyen Thai", 17, 2, 696, 130], ["33-45", "Alex Cady", 25, 0, 786, 130], ["33-45", "Rolando Liscano", 32, 4, 706, 130], ["46-59", "Marshall Carter", 36, 0, 699, 100], ["46-59", "Mike Miller", 34, 1, 677, 100], ["46-59", "Young Pettengill", 44, 0, 760, 100], ["46-59", "Mark Pierovich", 54, 0, 690, 100], ["46-59", "Manuel Mason", 27, 1, 673, 100], ["46-59", "Bob Rouse", 32, 2, 703, 100], ["46-59", "Will Twyman", 27, 0, 734, 100], ["46-59", "Leo Aguiling", 26, 0, 745, 100], ["46-59", "Oscar Gestoso", 25, 0, 761, 100], ["46-59", "Brett Harrison", 15, 0, 710, 100], ["46-59", "Zachary Kober", 16, 1, 715, 100], ["46-59", "Zach Strong", 30, 0, 756, 100], ["46-59", "Thang Duc Thai", 9, 1, 745, 100], ["46-59", "Leo Morzo", 23, 1, 741, 100]], prog: [["Stephanie Perrine", 1724], ["Earl Kleist", 690], ["Tarry Rohr", 172]] },
  '2026-05-30': { rows: [["1", "Young Pettengill", 43, 0, 823, 2867], ["2", "Dale Roberts Jr", 52, 1, 807, 1272], ["3", "Joel Brown", 37, 5, 799, 648], ["4", "Mark Clark", 45, 0, 789, 265], ["5", "Devin Bo", 45, 0, 782, 250], ["6", "Kannha Tong", 34, 2, 778, 230], ["7", "Rene Malicdan", 16, 0, 777, 230], ["8", "Brian Selck", 26, 0, 775, 210], ["9", "Freddie de Guzman", 12, 1, 767, 200], ["10", "Anthony Balane", 11, 0, 766, 190], ["11", "Bill Sprinkle", 38, 2, 763, 180], ["12T", "Brian Ruckledge", 6, 1, 762, 160], ["12T", "Chuck Hufford", 45, 0, 762, 160], ["14", "Helen Salagan", 32, 0, 757, 160], ["15", "Joseph Frank III", 33, 0, 755, 140], ["16", "Remigio Serrano", 42, 0, 753, 135], ["17T", "Aidan Kreider", 52, 0, 747, 128], ["17T", "Earl Kleist", 7, 0, 747, 128], ["19", "Zach Strong", 29, 0, 746, 120], ["20", "Ed Arneson", 45, 2, 745, 112], ["21T", "Jeff Price", 19, 0, 744, 107], ["21T", "Steven Nolan", 28, 2, 744, 107], ["23T", "Bob Rouse", 32, 1, 742, 97], ["23T", "Korby Kencayd", 31, 0, 742, 97], ["25", "Nicki Beaudry", 49, 0, 739, 92], ["26", "Rob Emanuele", 36, 1, 738, 87], ["27", "Yanis Green", -1, 0, 736, 84], ["28T", "Skip Shear Jr", 8, 1, 734, 78], ["28T", "Thang Duc Thai", 9, 0, 734, 78], ["28T", "Jon Schneider", 22, 0, 734, 78], ["31", "Paul Kelly", 27, 0, 733, 73], ["32T", "Mary Bridgman", 27, 1, 732, 70], ["32T", "Brett Harrison", 14, 0, 732, 70], ["34", "Red Mateo", 25, 0, 730, 67], ["35", "Charles Daughery Jr", 21, 2, 727, 65]], prog: [["Young Pettengill", 1817], ["Dale Roberts Jr", 727], ["Joel Brown", 363]] },
  '2026-06-06': { rows: [["1", "Serina Reese", 38, 0, 827, 2343], ["2", "Samson Ibale", -1, 1, 821, 1052], ["3", "Jay Pannette", 13, 0, 813, 569], ["4", "Joe Frank Jr", 55, 0, 807, 290], ["5", "Todd Torell", 41, 5, 801, 270], ["6", "Jeff Price", 18, 0, 798, 255], ["7", "Ashley Kochel", 28, 0, 791, 240], ["8T", "Oscar Gestoso", 23, 1, 778, 225], ["8T", "Joel Brown", 36, 2, 778, 225], ["10", "Marilyn Mateo", 38, 2, 773, 210], ["11T", "Nicholas Buchanan", 27, 0, 762, 195], ["11T", "Dale Coleman", 25, 2, 762, 195], ["13", "Thomas Donahue", 33, 0, 757, 180], ["14T", "Dan Vance", 54, 1, 753, 165], ["14T", "Chuck Hufford", 44, 0, 753, 165], ["16", "Aron Golden", 18, 1, 749, 150], ["17T", "LC Cofield", 30, 1, 747, 143], ["17T", "Brian Lascala", 44, 3, 747, 143], ["19", "Greg Heffelfinger", 9, 0, 745, 135], ["20", "David Pettengill", 43, 2, 744, 130], ["21T", "Ralph Thompson", 30, 5, 743, 120], ["21T", "Johnny Seng", 28, 5, 743, 120], ["21T", "Terry Farr", 50, 1, 743, 120], ["24", "Derek Shields", 25, 1, 740, 110], ["25", "Adam Dreller", 40, 1, 737, 105], ["26", "Joni Armstrong", 58, 0, 735, 100], ["27", "Ed Arneson", 44, 0, 733, 95], ["28", "James Black", 7, 0, 729, 90], ["29", "Heather Reed", 37, 0, 727, 85], ["30T", "Jim Barrio", 23, 3, 726, 81], ["30T", "James Mitchell", 25, 1, 726, 81], ["30T", "Mario Batang", 37, 1, 726, 81], ["33", "Rich Mulryan", 21, 1, 724, 77], ["34", "Kevin Ohlheiser", 42, 2, 721, 75], ["35", "Ruong Tang", 24, 3, 717, 73], ["36", "Andy Darr", 16, 1, 716, 71], ["37", "Steven Nolan", 28, 1, 715, 69], ["38", "Shawn Donahue", 17, 0, 714, 67], ["39", "Dale Roberts Jr", 50, 0, 712, 65]], prog: [["Serina Reese", 1293], ["Samson Ibale", 517], ["Jay Pannette", 259]] },
  '2026-07-19': { rows: [["1", "David Suom", 51, 0, 872, 2390], ["2", "Jay Pannette", 11, 0, 823, 1061], ["3", "Willie Manning Jr", 14, 2, 808, 546], ["4", "Alex Cady", 22, 0, 801, 260], ["5", "John Hart", 30, 1, 799, 245], ["6", "Osvaldo Gonzales", 39, 1, 790, 230], ["7", "James Black", 8, 0, 787, 215], ["8", "Andy Darr", 16, 1, 775, 200], ["9", "Thang Duc Thai", 9, 0, 774, 190], ["10", "Stephanie Perrine", 28, 0, 759, 180], ["11", "Walt Dalrymple", 37, 0, 748, 170], ["12", "Donnie Krissak", 41, 2, 746, 160], ["13", "Alyssa Wight", 61, 4, 741, 150], ["14", "Kris Koepke", 32, 0, 740, 140], ["15", "Derrick Callao", 27, 4, 736, 130], ["16", "Andy Snow", 11, 3, 735, 125], ["17T", "LC Cofield", 28, 0, 734, 118], ["17T", "Heather Reed", 44, 2, 734, 118], ["19T", "Stephanie Lanouette", 36, 1, 733, 105], ["19T", "Skip Shear Jr", 8, 0, 733, 105], ["19T", "Jordan Reyes", 34, 0, 733, 105], ["22", "Mharbhee Lomboy-Limpo", 33, 2, 731, 97], ["23", "Michael Miller", 27, 0, 724, 93], ["24", "Philip Rudio", 27, 0, 721, 89], ["25T", "Ericson Natividad", 20, 0, 718, 83], ["25T", "Joshua Brown", 11, 0, 718, 83], ["27T", "Tarry Rohr", 51, 0, 717, 76], ["27T", "Joseph Frank III", 31, 2, 717, 76], ["29", "Paul Kelly", 27, 1, 716, 72], ["30", "Jason Laye", 11, 2, 715, 69], ["31", "Rich Mulryan", 20, 0, 708, 67], ["32T", "Will Andrews", 23, 0, 706, 22], ["32T", "Keo Sai", 46, 2, 706, 22], ["32T", "Jeff Price", 17, 0, 706, 22]], prog: [["David Suom", 1340], ["Jay Pannette", 536], ["Willie Manning Jr", 268]] },
  '2026-07-25': { rows: [["1", "David Pettengill", 43, 2, 870, 2259], ["2", "Tyler Jackson", 31, 0, 818, 767], ["3", "Joe Fincher Jr", 11, 0, 798, 524], ["4", "Jeremy Adolphsen", 34, 0, 796, 255], ["5", "Brett Harrison", 17, 2, 791, 240], ["6", "Ron Jackson", 43, 0, 772, 225], ["7", "David Suom", 45, 0, 771, 210], ["8", "Malou Aninion", 59, 3, 764, 200], ["9", "Michael Pruitt", 37, 4, 760, 190], ["10T", "Yabsira Yoseph", 20, 2, 759, 175], ["10T", "Jason Laye", 11, 1, 759, 175], ["12", "Skip Shear Jr", 7, 0, 758, 160], ["13", "Alex Cady", 20, 0, 756, 150], ["14", "Peter Novak", 27, 1, 752, 140], ["15", "Nicholas Pagdilao", 49, 2, 748, 135], ["16", "Leo Aguiling", 26, 0, 742, 130], ["17", "Clemencia Lopez", 45, 3, 741, 125], ["18", "Jeff Price", 17, 0, 740, 120], ["19", "Chuck Marshall", 31, 0, 738, 115], ["20", "Bob Anderson", 48, 1, 732, 110], ["21", "Samson Ibale", -1, 1, 730, 105], ["22", "Earl Kleist", 9, 1, 725, 100], ["23T", "Ed Arneson", 44, 0, 720, 87], ["23T", "Brian Selck", 25, 1, 720, 87], ["25T", "Jimmy Nguyen", 43, 4, 716, 79], ["25T", "Mharbhee Lomboy-Limpo", 32, 1, 716, 79], ["27", "Johnny Seng", 28, 3, 715, 75], ["28", "Heather Reed", 44, 1, 714, 73], ["29", "Kalym Henry", -3, 0, 710, 71], ["30", "Kris Koepke", 31, 0, 706, 69], ["31", "James Black", 7, 0, 704, 67], ["32T", "Brian Peters", 3, 1, 702, 33], ["32T", "Michelle Galdo", 32, 3, 702, 33]], prog: [["David Pettengill", 1209], ["Tyler Jackson", 242], ["Joe Fincher Jr", 242]] },
  '2026-08-02': { rows: [["1", "Kim Pohlot", 38, 0, 798, 2340], ["2", "Dale Roberts Jr", 49, 1, 794, 1035], ["3", "Chris Hale", 19, 1, 793, 524], ["4", "Andrey Williams", 45, 5, 776, 250], ["5", "Steven Nolan", 24, 1, 775, 235], ["6", "Walt Dalrymple", 37, 0, 774, 220], ["7", "Andy Snow", 12, 2, 772, 210], ["8", "Gloria Schoenwald", 45, 0, 763, 200], ["9", "Jon Schneider", 24, 2, 753, 190], ["10", "Jason Laye", 11, 0, 751, 180], ["11T", "Paul Kelly", 28, 1, 741, 165], ["11T", "Brian Peters", 2, 0, 741, 165], ["13", "Bob Anderson", 47, 0, 740, 150], ["14", "Marilyn Mateo", 38, 1, 735, 145], ["15", "Kris Koepke", 30, 0, 734, 140], ["16", "Alyssa Wight", 60, 3, 733, 135], ["17", "Charles Clarke", 24, 0, 728, 130], ["18T", "Yanis Green", 0, 2, 727, 123], ["18T", "Stephanie Perrine", 27, 0, 727, 123], ["20", "Princess Alot", 70, 0, 725, 115], ["21", "Earl Kleist", 10, 0, 720, 110], ["22", "Heather Reed", 44, 0, 716, 105], ["23", "Adam Hamlet", 26, 3, 709, 100], ["24", "Jacob Phillips", 31, 0, 707, 95], ["25", "Mark Clark", 42, 0, 706, 90], ["26", "Johnny Seng", 28, 2, 705, 86], ["27", "Keo Sai", 46, 1, 698, 82], ["28", "Bob Rouse", 31, 0, 697, 78], ["29", "Adam Steen", 44, 2, 696, 75], ["30", "Kathy Matthews", 50, 1, 694, 72], ["31T", "Camron Figg", 40, 1, 692, 50], ["31T", "Samson Ibale", -2, 0, 692, 50], ["31T", "Jeff Price", 16, 0, 692, 50], ["31T", "David Kearney", 12, 0, 692, 50]], prog: [["Kim Pohlot", 1290], ["Dale Roberts Jr", 510], ["Chris Hale", 258]] },
  '2026-08-08': { rows: [["1", "Skip Shear Jr", 7, 0, 842, 2226], ["2", "Anthony Balane", 12, 0, 795, 990], ["3", "Shannon Barrio", 63, 2, 785, 495], ["4", "Mark Clark", 40, 0, 784, 240], ["5T", "James Black", 8, 1, 780, 225], ["5T", "Yanis Green", 0, 0, 780, 225], ["7", "Kyree Williams", 31, 1, 769, 210], ["8", "Troy Breeding", 18, 3, 766, 200], ["9T", "Alex Cady", 19, 0, 763, 185], ["9T", "Serina Reese", 36, 1, 763, 185], ["11T", "Kris Koepke", 27, 0, 761, 165], ["11T", "Yoel Green", 18, 3, 761, 165], ["13", "Osvaldo Gonzales", 38, 1, 747, 150], ["14", "Marilyn Mateo", 37, 0, 746, 140], ["15T", "Paula Cady", 65, 1, 739, 125], ["15T", "Derek Shields", 24, 1, 739, 125], ["17T", "Andy Snow", 9, 0, 738, 105], ["17T", "Tuesday Malicdan", 45, 0, 738, 105], ["19T", "Jeff Price", 15, 0, 733, 92], ["19T", "Charles Clarke", 23, 0, 733, 92], ["21", "Aidan Kreider", 50, 0, 723, 85], ["22", "Jeremy Lanouette", 12, 1, 720, 80], ["23", "Brian Peters", 2, 0, 716, 77], ["24", "Dan Vance", 52, 1, 714, 75], ["25", "Steven Nolan", 23, 0, 712, 73], ["26", "Red Mateo", 24, 0, 710, 71], ["27", "Jesse Nagler", 53, 0, 704, 69], ["28", "Johnny Seng", 27, 0, 703, 67], ["29T", "Mike Diaz", 41, 1, 700, 33], ["29T", "Walt Dalrymple", 35, 0, 700, 33]], prog: [["Skip Shear Jr", 1226], ["Anthony Balane", 490], ["Shannon Barrio", 245]] },
  '2026-08-15': { rows: [["1", "David Suom", 44, 1, 776, 2131], ["2", "Thang Duc Thai", 9, 3, 775, 957], ["3", "Alex Cady", 18, 0, 767, 498], ["4", "Joel Brown", 35, 1, 763, 265], ["5", "Steven Nolan", 23, 0, 762, 250], ["6T", "Yoel Green", 18, 2, 748, 235], ["6T", "Jack Dompier", 27, 1, 748, 235], ["8", "Kalym Henry", -3, 0, 731, 220], ["9", "Bill Henry", 20, 0, 730, 210], ["10T", "Tristan Curtis", 7, 0, 723, 195], ["10T", "Marilyn Mateo", 36, 0, 723, 195], ["12", "Crisanta Williams", 61, 5, 713, 180], ["13", "Elmier Prado", 1, 0, 712, 170], ["14", "Anthony Balane", 11, 0, 711, 160], ["15", "Walt Dalrymple", 35, 0, 708, 150], ["16", "Irene Balane", 43, 3, 704, 140], ["17", "Leroy Cofield", 27, 1, 693, 130], ["18", "Kris Koepke", 27, 0, 682, 125], ["19T", "Earl Kleist", 11, 1, 679, 117], ["19T", "Huyen Thai", 18, 5, 679, 117], ["21T", "Aidan Kreider", 48, 0, 676, 105], ["21T", "Bob Anderson", 46, 0, 676, 105], ["21T", "Andrey Williams", 45, 3, 676, 105], ["24T", "Red Mateo", 24, 0, 674, 93], ["24T", "Young Pettengill", 41, 2, 674, 93], ["26", "William Poole", 61, 0, 668, 85], ["27", "Jon Schneider", 24, 0, 664, 82], ["28T", "Zac Clute", 7, 0, 662, 78], ["28T", "Stan Tappe", 17, 0, 662, 78], ["30", "David Pettengill", 41, 1, 661, 75], ["31", "Chuck Marshall", 30, 0, 660, 73], ["32T", "Willie Manning Jr", 13, 0, 659, 69], ["32T", "Charles Clarke", 23, 0, 659, 69], ["32T", "Malou Aninion", 58, 1, 659, 69], ["35T", "James Black", 7, 0, 658, 33], ["35T", "Nicholas Buchanan", 27, 0, 658, 33]], prog: [["David Suom", 1081], ["Thang Duc Thai", 432], ["Alex Cady", 216]] },
  '2026-08-22': { rows: [["1", "William Poole", 61, 0, 825, 2142], ["2", "Joyce Roberts", 54, 3, 820, 743], ["3", "Seth Ziolkowski", 16, 2, 804, 493], ["4", "Johnny Seng", 28, 1, 798, 250], ["5", "Adam Dreller", 39, 2, 796, 230], ["6", "Samson Ibale", -2, 1, 786, 220], ["7", "David Suom", 42, 0, 777, 210], ["8", "James Mitchell", 26, 2, 776, 200], ["9", "Joseph Frank III", 32, 3, 775, 190], ["10", "Willie Manning Jr", 13, 0, 768, 180], ["11", "Earl Kleist", 11, 0, 760, 170], ["12", "Jerry Smith", 39, 1, 750, 160], ["13", "Ralph Thompson", 33, 5, 743, 150], ["14", "Andrey Williams", 45, 2, 739, 145], ["15", "Brian Selck", 26, 1, 737, 140], ["16", "Mike Miller", 35, 0, 735, 135], ["17", "Rolando Liscano", 33, 1, 734, 130], ["18", "Chuck Hufford", 45, 1, 732, 125], ["19", "Troy Fischlin", 34, 0, 731, 120], ["20", "Montana Xaysana", 46, 5, 725, 115], ["21", "Osvaldo Gonzales", 39, 1, 721, 110], ["22", "Alex Cady", 17, 0, 719, 105], ["23", "Bria Johnson", 49, 2, 715, 100], ["24", "Jon Schneider", 24, 0, 713, 95], ["25", "Jim Barrio", 27, 5, 711, 90], ["26T", "Jesse Sherman", 24, 3, 709, 83], ["26T", "Thang Duc Thai", 9, 0, 709, 83], ["28", "Chuck Marshall", 29, 0, 707, 77], ["29", "David Pettengill", 41, 0, 706, 74], ["30T", "Li'i Kalima-Marion", 22, 0, 704, 70], ["30T", "Dale Roberts Jr", 49, 0, 704, 70], ["32", "Brett Harrison", 17, 1, 699, 67], ["33", "John Hart", 29, 0, 697, 65]], prog: [["William Poole", 1092], ["Joyce Roberts", 218], ["Seth Ziolkowski", 218]] },
  '2026-08-29': { rows: [["1", "Chanyn Pauole", 33, 0, 814, 1664], ["2", "Jerry Smith", 38, 0, 796, 1016], ["3", "Alex Cady", 16, 0, 789, 524], ["4T", "Luis Micheri", 14, 0, 781, 253], ["4T", "Joshua Brown", 11, 0, 781, 253], ["6", "Brian Ward", 28, 2, 750, 230], ["7", "Steven Nolan", 22, 1, 743, 220], ["8", "Bob Rouse", 32, 1, 741, 210], ["9", "Bruce Mang", 38, 2, 739, 200], ["10", "Brett Harrison", 16, 0, 736, 190], ["11T", "Derrick Callao", 26, 3, 735, 175], ["11T", "Shane Hall", 17, 1, 735, 175], ["13", "Amy VanWambeck", 58, 5, 734, 160], ["14", "Mark Clark", 39, 0, 720, 155], ["15", "Andy Snow", 9, 1, 711, 150], ["16", "Thang Duc Thai", 9, 0, 707, 145], ["17", "Teddy Drake", 45, 1, 704, 140], ["18T", "Jim Barrio", 27, 4, 703, 133], ["18T", "Osvaldo Gonzales", 38, 0, 703, 133], ["20", "Chuck Marshall", 28, 0, 701, 125], ["21", "Keo Sai", 46, 2, 700, 120], ["22", "Li'i Kalima-Marion", 21, 0, 697, 115], ["23", "Huyen Thai", 19, 4, 695, 110], ["24", "James Black", 8, 0, 694, 105], ["25T", "Ruben Gonzales", 61, 0, 688, 98], ["25T", "Andrey Williams", 45, 1, 688, 98], ["27", "Jeremy Lanouette", 12, 0, 687, 90], ["28", "Greg Westergren", 22, 2, 686, 85], ["29", "Jon Schneider", 23, 0, 682, 81], ["30", "Rick Kelley", 40, 2, 677, 78], ["31", "Bob Anderson", 46, 0, 676, 75], ["32", "Young Pettengill", 42, 1, 672, 73], ["33T", "Rolando Liscano", 32, 0, 671, 69], ["33T", "Mike Miller", 34, 0, 671, 69], ["33T", "Walt Dalrymple", 34, 1, 671, 69], ["36", "Nicholas Pagdilao", 48, 3, 667, 65]], prog: [["Chanyn Pauole", 614], ["Jerry Smith", 491], ["Alex Cady", 246]] },
  '2026-09-06': { rows: [["1", "James Mitchell", 25, "", 715, 2707], ["2", "Joel Brown", 35, "", 679, 1213], ["3-4", "James Black", 8, "", 729, 451], ["3-4", "Miles Nerona", 8, "", 691, 451], ["5-8", "Donnie Roberts", 51, "", 704, 260], ["5-8", "Brian Selck", 26, "", 739, 260], ["5-8", "Will Andrews", 24, "", 716, 260], ["5-8", "Nicholas Pagdilao", 50, "", 723, 260], ["9-16", "Derrick Callao", 28, "", 717, 215], ["9-16", "Adam Dreller", 39, "", 787, 215], ["9-16", "Francis Limpo", 43, "", 745, 215], ["9-16", "Jason Hitchcock", 45, "", 725, 215], ["9-16", "Paul Kelly", 37, "", 704, 215], ["9-16", "Dennis Latham", 38, "", 783, 215], ["9-16", "Teddy Drake", 45, "", 713, 215], ["9-16", "Michael Miller", 29, "", 723, 215], ["17-31", "Maria Stuckey", 54, "", 745, 170], ["17-31", "Nelson Davis", 45, "", 741, 170], ["17-31", "Jennifer Gilitiuk", 36, "", 734, 170], ["17-31", "Sol Villena", 37, "", 748, 170], ["17-31", "Irene Balane", 45, "", 750, 170], ["17-31", "David Pettengill", 41, "", 701, 170], ["17-31", "Mary Bridgman", 28, "", 743, 170], ["17-31", "Jeffrey Price", 13, "", 721, 170], ["17-31", "David Sims", 39, "", 712, 170], ["17-31", "Lee Conerly", 43, "", 731, 170], ["17-31", "Red Mateo", 25, "", 731, 170], ["17-31", "Marilyn Mateo", 37, "", 752, 170], ["17-31", "Bien Garcia", 38, "", 689, 170], ["17-31", "Jim Barrio", 30, "", 670, 170], ["17-31", "Walt Dalrymple", 34, "", 750, 170], ["32-44", "Todd Roney", 17, "", 739, 130], ["32-44", "Cal Fisher", 20, "", 768, 130], ["32-44", "Jason Laye", 9, "", 710, 130], ["32-44", "Leroy Cofield", 26, "", 747, 130], ["32-44", "Jerry Smith", 37, "", 727, 130], ["32-44", "Thomas Donahue", 34, "", 684, 130], ["32-44", "Bill Sprinkle", 37, "", 765, 130], ["32-44", "Keo Sai", 45, "", 703, 130], ["32-44", "David Kim", 11, "", 751, 130], ["32-44", "Samson Ibale", -3, "", 721, 130], ["32-44", "Brian Ward", 27, "", 743, 130], ["32-44", "Margie Victor", 53, "", 680, 130], ["32-44", "Andy Snow", 9, "", 681, 130], ["45-58", "Terry Farr", 51, "", 205, 100], ["45-58", "Patricia Beed", 30, "", 200, 100], ["45-58", "Willie Manning Jr.", 11, "", 197, 100], ["45-58", "Oscar Gestoso", 26, "", 196, 100], ["45-58", "Stephanie Lanouette", 43, "", 195, 100], ["45-58", "Thang Duc Thai", 8, "", 191, 100], ["45-58", "Huyen Thai", 21, "", 190, 100], ["45-58", "Yanis Green", 1, "", 178, 100], ["45-58", "Dan Vance", 51, "", 173, 100], ["45-58", "Samantha Steele", 70, "", 172, 100], ["45-58", "Young Pettengill", 42, "", 171, 100], ["45-58", "Malou Aninion", 59, "", 166, 100], ["45-58", "Paul Kelly", 41, "", 160, 100], ["45-58", "Rene Malicdan", 16, "", 146, 100]], prog: [["James Mitchell", 1407], ["Joel Brown", 563], ["James Black", 141], ["Miles Nerona", 141]] },
  '2026-09-13': { rows: [["1", "Yoel Green", 18, 0, 775, 1823], ["2", "Thang Duc Thai", 8, 0, 767, 1158], ["3", "Tarry Rohr", 50, 1, 752, 588], ["4", "Johnny Seng", 27, 2, 750, 230], ["5", "Samson Ibale", -3, 0, 746, 210], ["6", "Derrick Callao", 26, 1, 735, 195], ["7T", "Elmier Prado", 3, 0, 730, 173], ["7T", "Earl Kleist", 12, 2, 730, 173], ["9", "Miles Nerona", 8, 0, 727, 150], ["10", "Red Mateo", 23, 0, 721, 140], ["11", "Sol Villena", 34, 1, 720, 130], ["12", "Brian Selck", 24, 0, 717, 120], ["13T", "Thomas Donahue", 32, 1, 713, 113], ["13T", "Kris Koepke", 26, 1, 713, 113], ["15", "David Suom", 39, 1, 706, 105], ["16", "Paul Kelly", 34, 3, 705, 100], ["17", "Michael Miller", 27, 1, 702, 95], ["18", "Andy Snow", 9, 0, 697, 90], ["19", "Cesar Lim", 16, 2, 692, 85], ["20", "Oscar Gestoso", 24, 1, 687, 80], ["21T", "Crisanta Williams", 63, 5, 685, 74], ["21T", "Greg Burdsall", 5, 3, 685, 74], ["23", "Adam Dreller", 36, 0, 680, 69], ["24T", "Jay Pannette", 9, 1, 677, 66], ["24T", "Will Andrews", 23, 0, 677, 66]], prog: [["Yoel Green", 823], ["Thang Duc Thai", 658], ["Tarry Rohr", 329]] },
  '2026-09-19': { rows: [["1", "Paul Kelly", 34, 2, 866, 2910], ["2", "Bob Anderson", 46, 2, 861, 1274], ["3", "Paul Mann", 27, 2, 849, 649], ["4", "Jeremy Adolphsen", 29, 1, 841, 272], ["5T", "Thang Duc Thai", 6, 0, 827, 243], ["5T", "Michael Miller", 27, 0, 827, 243], ["7", "Terry Farr", 50, 0, 824, 225], ["8", "Samson Ibale", -3, 0, 804, 215], ["9", "Irene Balane", 42, 1, 800, 205], ["10", "Jacob Phillips", 31, 0, 795, 200], ["11", "Librado Sabado", 18, 2, 794, 195], ["12", "Osvaldo Gonzales", 37, 0, 789, 190], ["13", "Steve Taylor", 45, 1, 785, 180], ["14", "Jesse Sherman", 24, 2, 780, 175], ["15T", "Joni Armstrong", 58, 1, 779, 168], ["15T", "Nicholas Pagdilao", 47, 0, 779, 168], ["17", "Stephanie Lanouette", 38, 3, 778, 160], ["18", "Malou Aninion", 58, 0, 775, 155], ["19", "Ralph Thompson", 32, 4, 772, 150], ["20", "Leticia Salazar", 49, 0, 770, 145], ["21", "Brian Lascala", 41, 0, 766, 140], ["22", "Chris Andreula", 18, 0, 764, 135], ["23", "Young Pettengill", 42, 0, 761, 130], ["24", "Joseph Frank III", 30, 2, 759, 125], ["25T", "Charles Clarke", 23, 1, 757, 118], ["25T", "David Pettengill", 40, 0, 757, 118], ["27", "Brian Selck", 24, 0, 753, 110], ["28T", "Ruong Tang", 26, 4, 752, 100], ["28T", "Dale Roberts Jr", 49, 1, 752, 100], ["28T", "James Mitchell", 23, 0, 752, 100], ["31", "James Black", 8, 1, 749, 90], ["32T", "Joshua Lee", 27, 0, 748, 83], ["32T", "Rick Kelley", 39, 0, 748, 83], ["34", "Serina Reese", 36, 0, 745, 79], ["35T", "Earl Kleist", 12, 0, 737, 76], ["35T", "Huyen Thai", 18, 3, 737, 76], ["37T", "Bien Garcia", 34, 4, 736, 72], ["37T", "Teddy Drake", 43, 0, 736, 72], ["39T", "David Suom", 39, 0, 734, 68], ["39T", "July Soun", 27, 5, 734, 68], ["41", "Jesse McReynolds", 4, 1, 733, 65]], prog: [["Paul Kelly", 1810], ["Bob Anderson", 724], ["Paul Mann", 362]] },
  '2026-10-04': { rows: [["1", "Charles Daughery Jr", 22, 2, 849, 2627], ["2", "Mike Miller", 33, 0, 830, 1160], ["3", "Earl Kleist", 12, 0, 801, 585], ["4", "Jerry Smith", 36, 0, 797, 260], ["5", "Jeff Price", 13, 0, 789, 245], ["6", "Li'i Kalima-Marion", 21, 0, 773, 230], ["7T", "Charles Clarke", 23, 0, 765, 215], ["7T", "Seth Ziolkowski", 16, 0, 765, 215], ["9T", "Joni Armstrong", 57, 0, 760, 200], ["9T", "Isaac Joseph", 29, 4, 760, 200], ["9T", "James Black", 8, 0, 760, 200], ["12", "Paul Butorajac", 65, 1, 750, 190], ["13", "Walt Dalrymple", 34, 0, 746, 185], ["14", "Dan Vance", 47, 0, 741, 180], ["15", "Malou Aninion", 58, 0, 736, 175], ["16", "Andy Snow", 9, 0, 734, 170], ["17", "Jacob Phillips", 31, 0, 733, 165], ["18", "Ruong Tang", 26, 4, 731, 160], ["19", "Cal Fisher", 18, 1, 727, 155], ["20", "Collin Dionne", 45, 0, 726, 150], ["21", "Jesse McReynolds", 4, 1, 724, 145], ["22", "Elwood Prado", 13, 2, 723, 140], ["23", "David Suom", 39, 0, 721, 135], ["24T", "David Sims", 34, 4, 718, 127], ["24T", "Marcus Harden", 23, 1, 718, 127], ["26", "Rick Kelley", 39, 0, 716, 120], ["27", "Nicholas Pagdilao", 47, 0, 713, 115], ["28", "Jason Hitchcock", 42, 0, 711, 110], ["29", "Amy Silverhorn", 31, 0, 709, 105], ["30", "Johnny Seng", 27, 1, 707, 100], ["31T", "Kris Koepke", 25, 0, 706, 93], ["31T", "Shawn Donahue", 15, 1, 706, 93], ["33T", "Chad Lucero", 45, 0, 705, 84], ["33T", "Heather Reed", 47, 5, 705, 84], ["33T", "Adam Hamlet", 26, 2, 705, 84], ["36", "Adam Dreller", 36, 1, 703, 78], ["37", "Michael Miller", 26, 0, 699, 75], ["38T", "Mark Clark", 36, 1, 698, 72], ["38T", "Elmier Prado", 1, 0, 698, 72], ["40", "Austin Forrest", 30, 1, 695, 69], ["41", "Matthew Miller", 1, 0, 693, 67], ["42", "Paul Kelly", 33, 0, 692, 65]], prog: [["Charles Daughery Jr", 1527], ["Mike Miller", 610], ["Earl Kleist", 305]] },
  '2026-10-11': { rows: [["1", "Samson Ibale", -3, 0, 790, 2581], ["2", "Rick Kelley", 39, 0, 781, 1142], ["3", "Marilyn Mateo", 36, 2, 780, 570], ["4", "John Hart", 29, 0, 779, 260], ["5", "Li'i Kalima-Marion", 19, 0, 777, 245], ["6", "Brian Selck", 24, 0, 765, 230], ["7", "Troy Breeding", 18, 1, 764, 220], ["8", "Johnny Seng", 27, 0, 758, 215], ["9", "Dare Edosoman", 10, 0, 754, 210], ["10", "Serina Reese", 36, 0, 747, 205], ["11", "Marcus Harden", 21, 0, 746, 200], ["12", "Thomas Donahue", 32, 0, 739, 195], ["13", "Eric Alexander", 43, 1, 737, 190], ["14", "Charles Clarke", 23, 0, 732, 185], ["15T", "Adam Steen", 46, 4, 727, 175], ["15T", "Andy Snow", 8, 0, 727, 175], ["15T", "Crisanta Williams", 63, 4, 727, 175], ["18", "Ron Jackson", 42, 2, 724, 165], ["19", "Earl Kleist", 11, 0, 722, 160], ["20", "Kevin Ohlheiser", 41, 1, 720, 155], ["21", "Rolando Liscano", 34, 3, 719, 150], ["22", "Red Mateo", 22, 1, 718, 145], ["23", "Paul Kelly", 33, 0, 716, 140], ["24T", "Kevin Mock", 22, 3, 715, 132], ["24T", "Danny Babauta", 21, 3, 715, 132], ["26", "Bob Anderson", 45, 0, 714, 125], ["27T", "Will Twyman", 27, 2, 713, 117], ["27T", "Don Becker", 10, 0, 713, 117], ["29", "Mary Bridgman", 26, 1, 710, 110], ["30", "Matthew Miller", 0, 0, 706, 105], ["31T", "Peter Novak", 27, 1, 705, 98], ["31T", "Cal Fisher", 17, 0, 705, 98], ["33", "Leo Aguiling", 25, 1, 704, 90], ["34T", "Joseph Frank III", 30, 2, 702, 84], ["34T", "David Suom", 39, 0, 702, 84], ["34T", "Walt Dalrymple", 33, 0, 702, 84], ["37", "Jason Hitchcock", 41, 0, 701, 78], ["38", "Adam Dreller", 36, 0, 699, 75], ["39", "Richard Pishner", 25, 0, 697, 73], ["40", "Jesse Nagler", 52, 0, 694, 71], ["41", "Brandon Parker", 36, 2, 693, 69], ["42", "Skip Shear Jr", 6, 1, 689, 67], ["43T", "Ashley Kochel", 27, 2, 688, 33], ["43T", "Eric Stevens", 12, 0, 688, 33]], prog: [["Samson Ibale", 1481], ["Rick Kelley", 592], ["Marilyn Mateo", 296]] },
  '2026-10-18': { rows: [["1", "Samson Ibale", -5, 0, 833, 2577], ["2", "Jeremy Adolphsen", 27, 0, 828, 1136], ["3", "Teddy Drake", 42, 1, 818, 567], ["4", "Anthony Balane", 11, 2, 806, 235], ["5", "Jesse Nagler", 50, 0, 799, 220], ["6T", "Will Twyman", 27, 1, 789, 191], ["6T", "Charles Daughery Jr", 19, 0, 789, 191], ["6T", "Aron Golden", 20, 3, 789, 191], ["9", "Adam Dreller", 36, 0, 787, 170], ["10", "Dare Edosoman", 10, 0, 776, 160], ["11", "Andy Snow", 8, 0, 774, 155], ["12", "Thomas Truong", 58, 3, 766, 150], ["13", "Skip Shear Jr", 5, 0, 759, 145], ["14T", "Wilson Trace", 9, 0, 757, 138], ["14T", "Thang Duc Thai", 7, 1, 757, 138], ["16", "Red Mateo", 22, 0, 746, 130], ["17", "Irene Balane", 41, 0, 728, 125], ["18", "Rick Kelley", 36, 0, 724, 120], ["19", "Li'i Kalima-Marion", 17, 0, 722, 115], ["20", "Cory Pagdilao", 70, 5, 721, 110], ["21", "Joseph Frank III", 29, 0, 720, 105], ["22", "Johnny Seng", 26, 0, 718, 100], ["23T", "Brian Peters", 3, 1, 716, 93], ["23T", "Crisanta Williams", 62, 3, 716, 93], ["25", "Heather Reed", 48, 4, 715, 85], ["26", "David Sims", 34, 3, 714, 80], ["27", "Derek Chan", 36, 4, 710, 75], ["28", "Troy Breeding", 18, 0, 705, 72], ["29T", "Cameron Miller", 6, 0, 704, 68], ["29T", "Rolando Liscano", 34, 2, 704, 68], ["31", "Todd Roney", 15, 1, 699, 65]], prog: [["Samson Ibale", 1527], ["Jeremy Adolphsen", 611], ["Teddy Drake", 305]] },
  '2026-10-25': { rows: [["1", "Joe Fincher Jr.", 12, 2, 847, 2080], ["2", "Willie Manning Jr", 10, 0, 846, 937], ["3", "Jon Schneider", 25, 2, 823, 375], ["4", "Jason Laye", 9, 4, 801, 255], ["5", "Adam Dreller", 35, 0, 795, 240], ["6", "Huyen Thai", 19, 4, 782, 230], ["7", "Earl Kleist", 10, 1, 775, 220], ["8T", "Elwood Prado", 13, 1, 774, 205], ["8T", "Amy VanWambeck", 59, 5, 774, 205], ["10", "Elmier Prado", 0, 0, 771, 190], ["11", "David Sims", 33, 2, 752, 180], ["12", "Brian Peters", 3, 0, 749, 175], ["13T", "Librado Sabado", 18, 1, 738, 167], ["13T", "Thang Duc Thai", 6, 0, 738, 167], ["15", "Leo Aguiling", 25, 0, 734, 160], ["16", "Rolando Liscano", 33, 1, 732, 155], ["17", "Leo Morzo", 22, 0, 726, 150], ["18", "Edmond Nera", 19, 4, 722, 145], ["19", "Bien Garcia", 35, 4, 721, 140], ["20", "Jim Barrio", 27, 3, 718, 135], ["21", "Derrick Callao", 25, 1, 717, 130], ["22T", "Collin Dionne", 44, 0, 715, 123], ["22T", "Isaac Joseph", 29, 3, 715, 123], ["24", "James Mitchell", 23, 0, 714, 115], ["25T", "Teddy Drake", 41, 0, 713, 105], ["25T", "Kare Tong", 34, 3, 713, 105], ["25T", "Brandon Parker", 36, 1, 713, 105], ["28", "David Suom", 37, 0, 708, 95], ["29", "Chuck Marshall", 28, 1, 706, 90], ["30T", "Dennis Latham", 35, 3, 703, 82], ["30T", "Dale Coleman", 27, 3, 703, 82], ["32", "Bob Rouse", 33, 1, 700, 77], ["33T", "Leroy Cofield", 27, 1, 697, 73], ["33T", "Joshua Brown", 10, 1, 697, 73], ["35T", "Stephanie Lanouette", 40, 3, 695, 68], ["35T", "Jesse McReynolds", 4, 0, 695, 68], ["37", "Steven Nolan", 26, 4, 694, 65]], prog: [["Joe Fincher Jr.", 1030], ["Willie Manning Jr", 412], ["Jon Schneider", 103]] },
  '2026-11-01': { rows: [["1", "Steve Nolan", 26, 3, 928, 2363], ["2", "Li'i Kalima-Marion", 15, 0, 846, 1050], ["3", "Jesse Nagler", 47, 0, 823, 549], ["4", "Brian Ruckledge", 6, 0, 811, 265], ["5T", "Erika Langmeyer", 70, 0, 803, 235], ["5T", "Derek Chan", 36, 3, 803, 235], ["5T", "Cory Pagdilao", 70, 4, 803, 235], ["8", "Adam Dreller", 34, 0, 798, 210], ["9", "Alex Logsdon", 18, 2, 788, 200], ["10", "Ann Rane", 49, 0, 786, 190], ["11", "Marshall Carter", 36, 1, 782, 180], ["12", "Red Mateo", 22, 0, 778, 170], ["13", "Donnie Roberts", 47, 4, 774, 160], ["14", "Nicholas Pagdilao", 45, 2, 770, 155], ["15", "Derek Shields", 25, 2, 752, 150], ["16", "Jennifer Gilitiuk", 34, 0, 750, 145], ["17", "Thang Duc Thai", 5, 0, 747, 140], ["18", "David Suom", 36, 0, 746, 135], ["19", "Andrey Williams", 45, 5, 742, 130], ["20", "Rich Mulryan", 23, 2, 740, 125], ["21", "Jim Barrio", 27, 2, 739, 120], ["22", "Heather Reed", 47, 4, 737, 115], ["23", "David Sims", 32, 1, 736, 110], ["24", "Kris Koepke", 24, 1, 731, 105], ["25", "Crisanta Williams", 62, 3, 727, 100], ["26", "Billy Lane", 18, 0, 724, 95], ["27", "Malou Aninion", 56, 0, 723, 90], ["28", "Cameron Miller", 5, 1, 720, 87], ["29", "Todd Roney", 15, 0, 719, 84], ["30", "David Wade", 32, 4, 718, 81], ["31T", "Joey Pesner", 22, 0, 716, 77], ["31T", "James Black", 7, 3, 716, 77], ["33", "Ron Jackson", 41, 1, 715, 72], ["34T", "Walt Dalrymple", 33, 2, 712, 68], ["34T", "Sean Spraggins", 45, 0, 712, 68], ["36", "Bill Sprinkle", 36, 1, 711, 65]], prog: [["Steve Nolan", 1313], ["Li'i Kalima-Marion", 525], ["Jesse Nagler", 263]] },
};
// Greg (Nov 28): "David Pettengill Sr" on the payout sheet is David Pettengill; "Librado Sabado" is the member on file as "Jr. Sabado",
// whose row (and name on every tab) becomes Librado Sabado.
const PAYOUT_ASK = [];
function renameEverywhere(from, to, first, last, nick) {
  const ss = SpreadsheetApp.getActive();
  ss.getSheets().forEach(ts => { if (ts.getLastRow() < 2) return; const h = dataHeaders(ts);
    h.forEach((col, c) => { if (!/^(Bowler|Winner|Full name)$/.test(col)) return;
      const r = ts.getRange(2, c + 1, ts.getLastRow() - 1, 1); if (r.getFormulas().some(f => f[0])) return; const v = r.getValues(); let ch = false;
      v.forEach(x => { if (rawKey(x[0]) === rawKey(from)) { x[0] = to; ch = true; } }); if (ch) r.setValues(v); });
    if (ts.getName() === 'Members') { const fi = h.indexOf('First name'), li = h.indexOf('Last name'), fu = h.indexOf('Full name'); if (fi < 0 || li < 0 || fu < 0) return;
      const v = ts.getRange(2, 1, ts.getLastRow() - 1, h.length).getValues();
      const ni = h.indexOf('Nickname');
      if (!first) return;
      v.forEach((x, i) => { if (x[fu] === to) { ts.getRange(i + 2, fi + 1).setValue(first); ts.getRange(i + 2, li + 1).setValue(last);
        if (ni >= 0 && nick) { const cur = String(x[ni] || '').split(/\s*,\s*/).filter(Boolean), n2 = nick.replace(/\.$/, ''); if (!cur.some(c => rawKey(c) === rawKey(n2))) ts.getRange(i + 2, ni + 1).setValue(cur.concat(n2).join(', ')); } } }); } });
}
function fixPayouts() {
  const P = PropertiesService.getScriptProperties(); if (P.getProperty('payouts1')) return;
  writePayouts(PAYOUTS);
  renameEverywhere('Jr. Sabado', 'Librado Sabado', 'Librado', 'Sabado', 'Jr'); // he goes by Jr (Greg)
  dedupeMembers(sheet('Members')); sortMembers(sheet('Members'));
  P.setProperty('payouts1', '1');
}
function fixPayouts3() {
  const P = PropertiesService.getScriptProperties(); if (P.getProperty('payouts3')) return;
  writePayouts(PAYOUTS3); dedupeMembers(sheet('Members')); sortMembers(sheet('Members'));
  P.setProperty('payouts3', '1');
}
function fixPayouts2() {
  const P = PropertiesService.getScriptProperties(); if (P.getProperty('payouts2')) return;
  writePayouts(PAYOUTS2); dedupeMembers(sheet('Members')); sortMembers(sheet('Members'));
  P.setProperty('payouts2', '1');
}
// Full Results rows + Progressive Pot rows (Jackpot Winners) for each date, and a Members row (names only) for bowlers not on it yet.
function writePayouts(PAYOUTS) {
  // Results is rewritten in ONE write (Dec 2 fix): deleting row by row took over 6 minutes for 46 lists, so Google stopped it,
  // it never marked itself done, and every run started over (rows kept vanishing and coming back).
  const src = 'Tour payout sheet', rs = sheet('Results');
  const h = ensureCols(rs, ['Date', 'Place', 'Bowler', 'Handicap', 'Bonus pins', 'Total', 'Prize', 'Source']), n = lastDataRow(rs, h.length) - 1;
  const prev = n > 0 ? rs.getRange(2, 1, n, h.length).getValues() : [], di = h.indexOf('Date'), pi = h.indexOf('Place'), si = h.indexOf('Source');
  const keep = prev.filter(r => !(PAYOUTS[isoV(r[di])] && !/finalize/i.test(String(r[si] || ''))));
  const fresh = []; Object.keys(PAYOUTS).forEach(d => PAYOUTS[d].rows.forEach(r => fresh.push(toRow(h, { 'Date': d, 'Place': r[0], 'Bowler': r[1], 'Handicap': r[2], 'Bonus pins': r[3], 'Total': r[4], 'Prize': r[5], 'Source': src }))));
  const pl = x => { const m = String(x == null ? '' : x).match(/\d+/); return m ? +m[0] : 9999; };
  const all = keep.concat(fresh).sort((a, b) => isoV(a[di]) < isoV(b[di]) ? -1 : isoV(a[di]) > isoV(b[di]) ? 1 : pl(a[pi]) - pl(b[pi]));
  if (all.length + 1 > rs.getMaxRows()) rs.insertRowsAfter(rs.getMaxRows(), all.length + 1 - rs.getMaxRows());
  h.forEach((k, i) => { if (TEXT_COL.test(k) || TIME_COL.test(k)) rs.getRange(2, i + 1, Math.max(all.length, 1), 1).setNumberFormat('@'); });
  if (all.length) rs.getRange(2, 1, all.length, h.length).setValues(all);
  if (n > all.length) rs.getRange(all.length + 2, 1, n - all.length, h.length).clearContent();
  // Progressive Pot rows go to Jackpot Winners in one append.
  const J = readTab('Jackpot Winners'), jadd = [];
  Object.keys(PAYOUTS).forEach(d => { const have = J.filter(r => r['Date'] === d && /progressive/i.test(r['Jackpot'] || '')).map(r => nameKey(r['Bowler']));
    PAYOUTS[d].prog.filter(([n]) => have.indexOf(nameKey(n)) < 0).forEach(([n, a]) => jadd.push({ 'Date': d, 'Bowler': n, 'Jackpot': 'Progressive Pot', 'Amount': a, 'Source': src })); });
  if (jadd.length) { appendRows('Jackpot Winners', jadd); sortTab('Jackpot Winners'); }
  // Bowlers not on Members yet get a row: first, last and full name only (average, member # and contact stay blank until Rob's list).
  const ms = sheet('Members'), M = readTab('Members'), known = new Set();
  M.forEach(r => { known.add(nameKey(r['Full name'])); String(r['Nickname'] || '').split(/\s*,\s*/).filter(Boolean).forEach(nk => known.add(nameKey(nk + ' ' + r['Last name']))); });
  const add = [];
  Object.keys(PAYOUTS).forEach(d => PAYOUTS[d].rows.forEach(r => { const n = r[1], k = nameKey(n); if (known.has(k) || PAYOUT_ASK.indexOf(n) >= 0) return; known.add(k);
    const parts = n.split(/\s+/), sfx = /^(jr|sr|ii|iii|iv)\.?$/i.test(parts[parts.length - 1]) && parts.length > 2 ? 2 : 1;
    add.push({ 'First name': parts.slice(0, parts.length - sfx).join(' '), 'Last name': parts.slice(parts.length - sfx).join(' '), 'Full name': n }); }));
  if (add.length) { appendRows('Members', add); sortMembers(ms); }
}
// Lists of numbers that Sheets had turned into dates go back to "3, 4"; the columns become plain text.
function fixTextCols() {
  const P = PropertiesService.getScriptProperties(); if (P.getProperty('textCols1')) return;
  SpreadsheetApp.getActive().getSheets().forEach(s => { if (s.getLastColumn() < 1) return; const h = dataHeaders(s), n = s.getLastRow() - 1;
    textCols(s, h); if (n < 1) return;
    h.forEach((k, i) => { if (!TEXT_COL.test(k)) return; const rg = s.getRange(2, i + 1, n, 1), v = rg.getValues(); let ch = false;
      v.forEach(r => { if (r[0] instanceof Date) { r[0] = cellOut(r[0], k); ch = true; } }); if (ch) rg.setValues(v); }); });
  P.setProperty('textCols1', '1');
}
// Pots: the "Current" box sits at the top right, outside the data (sorting the data no longer moves it), with formulas over the whole list.
function fixPotsBox() {
  const P = PropertiesService.getScriptProperties(); if (P.getProperty('potsBox1')) return;
  const s = SpreadsheetApp.getActive().getSheetByName('Pots'); if (!s) return;
  const w = dataHeaders(s).length, at = w + 2, h = headers(s);
  if (h.length > w) s.getRange(1, w + 1, s.getMaxRows(), h.length - w).clearContent();
  const L = c => String.fromCharCode(64 + c), D = L(1), J = L(dataHeaders(s).indexOf('9-Tap Jackpot') + 1), G = L(dataHeaders(s).indexOf('Progressive Pot') + 1);
  const newest = col => `=IFERROR(INDEX(FILTER(${col}2:${col},${D}2:${D}=MAX(FILTER(${D}2:${D},${J}2:${J}>=100)),${J}2:${J}>=100),COUNTIFS(${D}2:${D},MAX(FILTER(${D}2:${D},${J}2:${J}>=100)),${J}2:${J},">=100")),"")`;
  s.getRange(1, at, 6, 2).setValues([['Current', 'Amount'], ['9-Tap Jackpot', newest(J)], ['Progressive Pot', newest(G)], ['Jackpot record', `=MAX(${J}2:${J})`],
    ['As of', `=MAX(FILTER(${D}2:${D},${J}2:${J}>=100))`], ['How it works', 'Newest row wins (the website does the same). Staff change the pots on Setup, which adds a row.']]);
  styleHeader(s); s.getRange(2, at + 1, 3, 1).setNumberFormat('$#,##0'); s.getRange(5, at + 1).setNumberFormat('M/d/yyyy');
  P.setProperty('potsBox1', '1');
}
// Greg (Nov 28): Tournaments shows the venue in column B. It's a lookup from Schedule (still one home), so it can't drift.
function fixTourVenue() {
  const s = SpreadsheetApp.getActive().getSheetByName('Tournaments'); if (!s || headers(s).indexOf('Venue') >= 0) return;
  s.insertColumnAfter(1); s.getRange(1, 2).setValue('Venue');
  const n = lastDataRow(s, dataHeaders(s).length) - 1;
  if (n > 0) s.getRange(2, 2, n, 1).setFormulaR1C1('=IFERROR(VLOOKUP(R[0]C1,Schedule!C1:C2,2,FALSE),"")');
}
// Greg (Nov 28): row 1 looks the same on every tab: dark blue fill, white bold text, on every column with a header.
const HDR_BG = '#1f3a5f';
function styleHeader(s) { const w = s.getLastColumn(); if (w < 1) return; const h = headers(s);
  h.forEach((k, i) => { const c = s.getRange(1, i + 1); if (k) c.setBackground(HDR_BG).setFontColor('#ffffff').setFontWeight('bold').setVerticalAlignment('middle').setWrap(true); else c.setBackground(null); });
  if (s.getFrozenRows() < 1) s.setFrozenRows(1); }
function fixHeaders() {
  const P = PropertiesService.getScriptProperties(); if (P.getProperty('hdrFmt1')) return;
  SpreadsheetApp.getActive().getSheets().forEach(styleHeader);
  P.setProperty('hdrFmt1', '1');
}
// Members columns in Greg's order (MEM_ORDER), every time a column is out of place (Hdcp was added at the far right on Nov 28).
function fixMemberOrder() {
  const s = SpreadsheetApp.getActive().getSheetByName('Members'); if (!s) return;
  MEM_ORDER.forEach((k, i) => { const at = headers(s).indexOf(k); if (at >= 0 && at !== i) s.moveColumns(s.getRange(1, at + 1, s.getMaxRows(), 1), i + 1); });
}
// Second QC pass (Nov 28): other tabs use the Members spelling, and real bowlers named on Results / BOTY get a Members row (name only).
// Greg confirmed same person (Nov 28): the other tabs take the Members spelling, and the other first name goes in that member's Nickname.
// [name on other tabs, Members name, Members first, Members last, nickname to add]
const RENAME2 = [['Bill Hunter', 'William Hunter'], ['Andrew Darr', 'Andy Darr', 'Andy', 'Darr', 'Andrew'], ['Keliikuewa Kalima-Marion', "Li'i Kalima-Marion", "Li'i", 'Kalima-Marion', 'Keliikuewa'],
  ['Leroy Cofield', 'LC Cofield', 'LC', 'Cofield', 'Leroy'], ['Robert Anderson', 'Bob Anderson', 'Bob', 'Anderson', 'Robert']];
const NAMES2_HOLD = [];
function fixNames2() {
  const P = PropertiesService.getScriptProperties(); if (P.getProperty('names2')) return;
  // Greg (Nov 28): the 2026 image lists him twice ("L.C. Cofield" 216, "Leroy Cofield" 4); the 4-point row goes.
  deleteWhere('BOTY', r => String(r['Season']) === '2026' && rawKey(r['Bowler']) === 'leroy cofield' && +r['Points'] === 4);
  RENAME2.forEach(a => renameEverywhere.apply(null, a));
  const ms = sheet('Members'), M = readTab('Members'), known = new Set(M.map(r => nameKey(r['Full name']))), add = [];
  ['Results', 'Jackpot Winners', 'BOTY'].forEach(t => readTab(t).forEach(r => { const n = String(r['Bowler'] || '').trim(), k = nameKey(n); if (!n || known.has(k) || NAMES2_HOLD.indexOf(n) >= 0) return; known.add(k);
    const parts = n.split(/\s+/), sfx = /^(jr|sr|ii|iii|iv)\.?$/i.test(parts[parts.length - 1]) && parts.length > 2 ? 2 : 1;
    add.push({ 'First name': parts.slice(0, parts.length - sfx).join(' '), 'Last name': parts.slice(parts.length - sfx).join(' '), 'Full name': n }); }));
  if (add.length) { appendRows('Members', add); sortMembers(ms); }
  P.setProperty('names2', '1');
}
// One-time (Nov 29, Greg): Members averages and bonus pins. 98 members get the average worked back from the handicap on their latest
// result that shows one (payout sheets 11/15 and 11/22, 9taptour.com 7/12 page); where the handicap fits two or three averages
// the higher one goes in (same handicap either way) and Notes says so. Bonus = what's left after Rule 14 took pins off for that cash.
// Every other member with no average gets a placeholder 170-210 and 0 bonus pins (Greg: all of it is reset at the data import).
// Only blank cells are filled; anything already typed stays.
const MEMBER_AVGS = [
  ["Aaron San Luis", 210, 0, "Avg from 11/15/26 hdcp 9 (could be 209-210)"],
  ["Adam Dreller", 186, 0, "Avg from 11/15/26 hdcp 30"],
  ["Adam Steen", 170, 4, "Avg from 11/15/26 hdcp 45 (could be 169-170)"],
  ["Albert Huie", 196, 0, "Avg from 11/22/26 hdcp 21"],
  ["Alex Cady", 202, 0, "Avg from 11/15/26 hdcp 16"],
  ["Andrey Williams", 171, 2, "Avg from 11/15/26 hdcp 44"],
  ["Andy Snow", 212, 0, "Avg from 11/22/26 hdcp 7"],
  ["Aron Golden", 197, 0, "Avg from 11/15/26 hdcp 20"],
  ["Ben Madsen", 192, 3, "Avg from 11/15/26 hdcp 25"],
  ["Bill Sprinkle", 180, 0, "Avg from 11/15/26 hdcp 36 (could be 179-180)"],
  ["Bob Rouse", 184, 0, "Avg from 11/15/26 hdcp 32"],
  ["Brandon Parker", 182, 0, "Avg from 11/15/26 hdcp 34"],
  ["Brian Lascala", 172, 0, "Avg from 7/12/26 hdcp 43"],
  ["Calvin Fisher", 200, 0, "Avg from 7/12/26 hdcp 18 (could be 199-200)"],
  ["Cesar Lim", 202, 0, "Avg from 11/22/26 hdcp 16"],
  ["Charles Clarke", 193, 0, "Avg from 7/12/26 hdcp 24"],
  ["Chris Fly", 192, 0, "Avg from 11/22/26 hdcp 25"],
  ["Chuck Marshall", 190, 0, "Avg from 11/15/26 hdcp 27 (could be 189-190)"],
  ["Cliff Taimanglo", 188, 0, "Avg from 11/15/26 hdcp 28"],
  ["Cory Pagdilao", 142, 3, "Avg from 7/12/26 hdcp 70"],
  ["Crisanta Williams", 152, 1, "Avg from 11/15/26 hdcp 61"],
  ["Dale Coleman", 190, 1, "Avg from 11/15/26 hdcp 27 (could be 189-190)"],
  ["Dale Roberts Jr", 162, 0, "Avg from 11/22/26 hdcp 52"],
  ["Dare Edosoman", 208, 0, "Avg from 11/22/26 hdcp 10"],
  ["David Pettengill", 176, 0, "Avg from 11/15/26 hdcp 39"],
  ["David Suom", 161, 0, "Avg from 7/12/26 hdcp 53"],
  ["David Wade", 185, 0, "Avg from 11/15/26 hdcp 31"],
  ["Dennis Latham", 181, 0, "Avg from 11/15/26 hdcp 35"],
  ["Earl Kleist", 210, 0, "Avg from 11/15/26 hdcp 9 (could be 209-210)"],
  ["Elmier Prado", 221, 0, "Avg from 11/22/26 hdcp 0 (could be 219-221)"],
  ["Ernie Jones", 154, 4, "Avg from 11/15/26 hdcp 59"],
  ["Frank Cruz Jr.", 198, 0, "Avg from 7/12/26 hdcp 19"],
  ["Freddie DeGuzman", 205, 2, "Avg from 11/22/26 hdcp 13"],
  ["Greg Burdsall", 214, 0, "Avg from 11/22/26 hdcp 5"],
  ["Greg Martinez", 176, 2, "Avg from 11/15/26 hdcp 39"],
  ["Greg Westergren", 196, 0, "Avg from 7/12/26 hdcp 21"],
  ["Helen Salagan", 185, 0, "Avg from 11/22/26 hdcp 31"],
  ["Irene Balane", 177, 0, "Avg from 11/22/26 hdcp 38"],
  ["Jacob Phillips", 186, 0, "Avg from 11/15/26 hdcp 30"],
  ["James Black", 212, 1, "Avg from 11/22/26 hdcp 7"],
  ["James Mitchell", 192, 0, "Avg from 7/12/26 hdcp 25"],
  ["James Walters Jr", 193, 0, "Avg from 11/22/26 hdcp 24"],
  ["Jeremy Lanouette", 205, 0, "Avg from 11/15/26 hdcp 13"],
  ["Jerry Smith", 181, 0, "Avg from 11/22/26 hdcp 35"],
  ["Joe McDowell", 204, 0, "Avg from 11/22/26 hdcp 14"],
  ["Joel Brown", 183, 0, "Avg from 11/15/26 hdcp 33"],
  ["John Hart", 190, 0, "Avg from 11/15/26 hdcp 27 (could be 189-190)"],
  ["Johnny Seng", 190, 0, "Avg from 11/15/26 hdcp 27 (could be 189-190)"],
  ["Joseph Benaso", 197, 1, "Avg from 11/22/26 hdcp 20"],
  ["Joseph Frank III", 188, 0, "Avg from 11/15/26 hdcp 28"],
  ["Joshua Brown", 206, 0, "Avg from 7/12/26 hdcp 12"],
  ["Kahlee Barrio", 166, 3, "Avg from 11/15/26 hdcp 48"],
  ["Kalym Henry", 223, 0, "Avg from 7/12/26 hdcp -2"],
  ["Kannha Tong", 182, 1, "Avg from 11/22/26 hdcp 34"],
  ["Karl Helbich", 191, 0, "Avg from 7/12/26 hdcp 26"],
  ["Keo Sai", 168, 2, "Avg from 7/12/26 hdcp 46"],
  ["Kevin Mock", 195, 1, "Avg from 11/15/26 hdcp 22"],
  ["Kris Koepke", 194, 0, "Avg from 11/15/26 hdcp 23"],
  ["Leann Schroeder", 198, 0, "Avg from 7/12/26 hdcp 19"],
  ["Leo Aguiling", 192, 0, "Avg from 11/15/26 hdcp 25"],
  ["Leroy Cofield", 187, 0, "Avg from 7/12/26 hdcp 29"],
  ["Leticia Salazar", 163, 0, "Avg from 7/12/26 hdcp 51"],
  ["Li'i Kalima-Marion", 208, 0, "Avg from 11/15/26 hdcp 10"],
  ["Librado Sabado", 200, 0, "Avg from 11/22/26 hdcp 18 (could be 199-200)"],
  ["Margie Victor", 164, 0, "Avg from 11/15/26 hdcp 50"],
  ["Marilyn Mateo", 178, 0, "Avg from 7/12/26 hdcp 37"],
  ["Marshall Carter", 180, 0, "Avg from 11/22/26 hdcp 36 (could be 179-180)"],
  ["Mary Bridgman", 191, 0, "Avg from 7/12/26 hdcp 26"],
  ["Michael Hopfner", 183, 0, "Avg from 11/22/26 hdcp 33"],
  ["Michael Miller", 188, 0, "Avg from 7/12/26 hdcp 28"],
  ["Miles Nerona", 212, 0, "Avg from 11/22/26 hdcp 7"],
  ["Naomi Krissak", 166, 0, "Avg from 7/12/26 hdcp 48"],
  ["Neil Adamos", 215, 1, "Avg from 11/22/26 hdcp 4"],
  ["Nicholas Pagdilao", 171, 0, "Avg from 11/22/26 hdcp 44"],
  ["Oscar Gestoso", 194, 1, "Avg from 11/22/26 hdcp 23"],
  ["Peter Novak", 190, 0, "Avg from 11/15/26 hdcp 27 (could be 189-190)"],
  ["Ralph Thompson", 185, 2, "Avg from 11/15/26 hdcp 31"],
  ["Red Mateo", 193, 0, "Avg from 7/12/26 hdcp 24"],
  ["Rick Sandoval Jr", 166, 0, "Avg from 11/15/26 hdcp 48"],
  ["Robert Anderson", 170, 0, "Avg from 11/15/26 hdcp 45 (could be 169-170)"],
  ["Rolando Liscano", 183, 1, "Avg from 11/15/26 hdcp 33"],
  ["Ron Jackson", 171, 0, "Avg from 7/12/26 hdcp 44"],
  ["Samson Ibale", 228, 0, "Avg from 11/22/26 hdcp -7"],
  ["Serina Reese", 182, 0, "Avg from 11/15/26 hdcp 34"],
  ["Stephanie Lanouette", 176, 1, "Avg from 11/15/26 hdcp 39"],
  ["Steve Taylor", 171, 0, "Avg from 11/22/26 hdcp 44"],
  ["Steven Nolan", 193, 0, "Avg from 7/12/26 hdcp 24"],
  ["Teddy Drake", 177, 0, "Avg from 11/22/26 hdcp 38"],
  ["Terry Farr", 164, 0, "Avg from 11/15/26 hdcp 50"],
  ["Thomas Donahue", 185, 0, "Avg from 11/15/26 hdcp 31"],
  ["Todd Roney", 201, 0, "Avg from 7/12/26 hdcp 17"],
  ["Troy Breeding", 200, 0, "Avg from 11/22/26 hdcp 18 (could be 199-200)"],
  ["Troy Fischlin", 182, 0, "Avg from 11/15/26 hdcp 34"],
  ["Tyler Jackson", 184, 1, "Avg from 11/22/26 hdcp 32"],
  ["Walt Dalrymple", 183, 0, "Avg from 11/22/26 hdcp 33"],
  ["Will Twyman", 191, 0, "Avg from 11/15/26 hdcp 26"],
  ["Yanis Green", 221, 1, "Avg from 11/22/26 hdcp 0 (could be 219-221)"],
  ["Young Pettengill", 174, 0, "Avg from 7/12/26 hdcp 41"]
];
function fixMemberAvgs() {
  const P = PropertiesService.getScriptProperties(); if (P.getProperty('memberAvgs1')) return;
  const s = sheet('Members'); ensureCols(s, ['Average', 'Bonus pins', 'Notes']);
  const h = dataHeaders(s), n = s.getLastRow() - 1; if (n < 1) { P.setProperty('memberAvgs1', '1'); return; }
  const cF = h.indexOf('Full name'), cA = h.indexOf('Average'), cB = h.indexOf('Bonus pins'), cN = h.indexOf('Notes');
  const vals = s.getRange(2, 1, n, h.length).getValues(), by = {};
  MEMBER_AVGS.forEach(a => { by[nameKey(a[0])] = a; });
  const blank = v => v === '' || v === null;
  vals.forEach(r => { if (blank(r[cF])) return;
    const a = by[nameKey(r[cF])], note = a ? a[3] : 'Placeholder average (Nov 29), replaced at the data import';
    if (!blank(r[cA])) return; // an average someone already set stays, with its bonus
    r[cA] = a ? a[1] : 170 + Math.floor(Math.random() * 41);
    if (blank(r[cB])) r[cB] = a ? a[2] : 0;
    r[cN] = blank(r[cN]) ? note : r[cN] + '; ' + note; });
  [cA, cB, cN].forEach(c => s.getRange(2, c + 1, n, 1).setValues(vals.map(r => [r[c]])));
  fillMembersHdcp();
  P.setProperty('memberAvgs1', '1');
}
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
