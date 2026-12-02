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
      let rows = readTab(t);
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
    return {};
  },
  // Staff undo a Finalize.
  reopen(b) {
    deleteWhere('Results', x => x['Date'] === b.date && x['Source'] === 'Website (Finalize day)');
    const t = readTab('Tournaments').find(x => isoV(x['Date']) === b.date); // only undo what Finalize wrote; payout-sheet totals stay
    if (t && t['Source'] === 'Website (Finalize day)') upsert('Tournaments', 'Date', b.date, { 'Entries': '', 'Source': '' });
    return {};
  },
  // Lets the site check a staff key before it shows staff pages.
  checkKey() { return {}; }
};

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
const FIX_VER = 'fix-2026-12-02a';
function runFixes() {
  let lock = null;
  try {
    const P = PropertiesService.getScriptProperties(); if (P.getProperty('fixVer') === FIX_VER) return;
    lock = LockService.getScriptLock(); if (!lock.tryLock(15000)) { lock = null; return; }
    if (P.getProperty('fixVer') === FIX_VER) return;
    let ok = true;
    [fixMembers, fixMemberCols, fixCheckinCity, fixSchedule, fixSchedulePast, fixBoty, fixDates, fixSetupCols, fixHcpSettings, fixSortAll, fixOneHome, fixPayouts, fixPayouts2, fixTextCols, fixPotsBox, fixTourVenue, fixHeaders, fixMemberOrder, fixNames2, fixHdcpFill, fixMemberAvgs, fixLuckyStrike, fixReadme].forEach(f => { try { f(); } catch (e) { ok = false; console.error(f.name + ': ' + e); } });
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
function readTab(name) {
  const s = sheet(name), h = dataHeaders(s), n = s.getLastRow() - 1;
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
function fixPayouts2() {
  const P = PropertiesService.getScriptProperties(); if (P.getProperty('payouts2')) return;
  writePayouts(PAYOUTS2); dedupeMembers(sheet('Members')); sortMembers(sheet('Members'));
  P.setProperty('payouts2', '1');
}
// Full Results rows + Progressive Pot rows (Jackpot Winners) for each date, and a Members row (names only) for bowlers not on it yet.
function writePayouts(PAYOUTS) {
  Object.keys(PAYOUTS).forEach(d => { const x = PAYOUTS[d], src = 'Tour payout sheet';
    replaceWhere('Results', r => r['Date'] === d && !/finalize/i.test(String(r['Source'] || '')), x.rows.map(r => ({ 'Date': d, 'Place': r[0], 'Bowler': r[1], 'Handicap': r[2], 'Bonus pins': r[3], 'Total': r[4], 'Prize': r[5], 'Source': src })));
    const have = readTab('Jackpot Winners').filter(r => r['Date'] === d && /progressive/i.test(r['Jackpot'] || '')).map(r => nameKey(r['Bowler']));
    const add = x.prog.filter(([n]) => have.indexOf(nameKey(n)) < 0).map(([n, a]) => ({ 'Date': d, 'Bowler': n, 'Jackpot': 'Progressive Pot', 'Amount': a, 'Source': src }));
    if (add.length) appendRows('Jackpot Winners', add); });
  sortTab('Results');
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
  ['Check-ins', 'Filled by the website on tournament day. Name, average and bonus pins are copied on purpose: they record what was true that day.', 'Desk, phones, Scores, Standings, TV.'],
  ['Scores', 'Filled by the website as rovers enter scores.', 'Scores, Standings, TV (reads only this tab).'],
  ['Settings', 'Tour-wide values: entry fees, check-in minutes, handicap formula, dues, website, demo mode.', 'Setup > Tour, every handicap.'],
  ['Note', 'Real data only: blank means we don\'t have the real value yet (demo check-ins are tagged Sample). Staff change data through the website, not here. Updated Nov 28, 2026.', '']
];
function fixReadme() {
  const P = PropertiesService.getScriptProperties(); if (P.getProperty('readme4')) return;
  const ss = SpreadsheetApp.getActive(), s = ss.getSheetByName('Read me') || ss.insertSheet('Read me', 0);
  s.clearContents(); s.getRange(1, 1, README.length, 3).setValues(README).setWrap(true).setVerticalAlignment('top'); styleHeader(s);
  P.setProperty('readme4', '1');
}
function rowsFor(rows, date) { return (rows || []).map(r => Object.assign({}, r, { 'Date': date })); }
