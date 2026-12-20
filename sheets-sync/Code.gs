/**
 * Parkway Rent <-> Google Sheet two-way sync.
 *
 * Paste this whole file into Extensions > Apps Script in each yearly workbook
 * ("Parkway Associates 2026", "Parkway Associates 2027", ...), save, reload the
 * sheet, then use the new "Parkway" menu > "Set up sync".
 *
 * What syncs (on the "Data" tab, plus PAID/PARTIAL on the location tabs, see README):
 *   - Every month's Paid date + Amount for every unit, both ways.
 *   - Acct #, name, address and rent, both ways, but only in the workbook for the
 *     current calendar year (names differ between years, so older/newer books
 *     never overwrite the app's tenant details).
 *   - Units added in the app get a new row at the end of their location section.
 *     Rows added in the sheet become new units in the app.
 * The current year's workbook also keeps the app's calendar (To-Do tab) in two-way
 * sync with a Google Calendar named "Parkway Associates", which it creates if needed.
 * When the same month was changed in both places since the last sync, the newer
 * edit wins and the "Sync log" tab records what was overwritten.
 */

var CFG = {
  sheet: 'Data',
  idCol: 29,          // column AC: hidden app unit id
  firstMonthCol: 5,   // column E: January "Paid"
  file: 'data.json',
  logSheet: 'Sync log',
  failsBeforeLog: 3,  // GitHub/network hiccups in a row before the Sync log shows an error
  // Location tabs with one column per unit and one row per month. The sync writes
  // PAID or PARTIAL there to mirror the app. A hidden "App ID" row ties columns to units.
  statusTabs: ['Frey Rd (A-P)', 'Frey Rd (P-Z)', 'Old Wm Pn'],
  statusWords: ['', 'PAID', 'PARTIAL', 'LATE']   // only these cell values are ever replaced
};

/* ------------------------------------------------------------------ *
 * Pure sync logic (no Google services) so it can be tested anywhere. *
 * ------------------------------------------------------------------ */

function canonMonth_(d, a) {
  d = d || ''; a = Number(a) || 0;
  if (!d && !a) return '';
  return d + '|' + (Math.round(a * 100) / 100);
}
function appMonth_(list) {
  list = list || [];
  if (!list.length) return '';
  var d = '', a = 0;
  list.forEach(function (p) { if (String(p.d || '') > d) d = String(p.d || ''); a += Number(p.a) || 0; });
  return canonMonth_(d, a);
}
function appMonthTime_(list) {
  var t = 0; (list || []).forEach(function (p) { if (+p.at > t) t = +p.at; }); return t;
}
function normLoc_(s) { return String(s || '').toUpperCase().replace(/[^A-Z]/g, ''); }
function canonRent_(v) {
  if (v === '' || v == null) return '';
  var n = typeof v === 'number' ? v : parseFloat(String(v).replace(/[$,\s]/g, ''));
  return isFinite(n) ? String(Math.round(n * 100) / 100) : '';
}

/**
 * rows: the Data tab values (array of arrays, at least idCol wide), row 1 = rows[0].
 * data: parsed data.json (will be modified in place).
 * opts: {year, currentYear:boolean, base:{}, edits:{}, now, toYmd(cellValue)->'YYYY-MM-DD'|'' , newId()}
 * returns {appChanged, writes:[{r,c,v,kind}], inserts:[{after,values}], base, log:[]}
 */
function reconcile_(rows, data, opts) {
  var C = CFG, year = String(opts.year), now = opts.now || Date.now();
  var base = opts.base || {}, edits = opts.edits || {}, log = [], writes = [], inserts = [];
  var appChanged = false;
  data.units = data.units || []; data.ledger = data.ledger || {};
  var L = data.ledger[year] = data.ledger[year] || {};
  var units = data.units.slice().sort(function (a, b) { return (a.order || 0) - (b.order || 0); });
  var byId = {}; data.units.forEach(function (u) { byId[u.id] = u; });
  var locNames = {}; data.units.forEach(function (u) { locNames[normLoc_(u.loc)] = u.loc; });

  // 1. Find unit rows and section headers.
  var sheetRows = [], sections = [], loc = 'Other';
  for (var i = 2; i < rows.length; i++) {
    var r = rows[i], a = String(r[0] == null ? '' : r[0]).trim(), b = String(r[1] == null ? '' : r[1]).trim(),
        c = String(r[2] == null ? '' : r[2]).trim(), id = String(r[C.idCol - 1] || '').trim();
    if (/^total$/i.test(c) || /^total$/i.test(b)) break;
    if (a && !b && !c && !id && isNaN(Number(a))) {
      loc = locNames[normLoc_(a)] || a.toLowerCase().replace(/\b\w/g, function (m) { return m.toUpperCase(); });
      sections.push({ loc: loc, header: i + 1, last: i + 1 });
      continue;
    }
    if (!b && !id) continue;
    var sr = { row: i + 1, id: id, loc: loc, vals: r };
    sheetRows.push(sr);
    if (sections.length) sections[sections.length - 1].last = i + 1;
  }

  // 2. Match rows to app units. First run: pair by position when the addresses line up.
  var ids = sheetRows.filter(function (s) { return s.id && byId[s.id]; });
  if (!ids.length && sheetRows.length === units.length) {
    var same = 0;
    sheetRows.forEach(function (s, k) { if (String(s.vals[2]).trim() === String(units[k].addr || '').trim()) same++; });
    if (same >= sheetRows.length * 0.8) sheetRows.forEach(function (s, k) { s.id = units[k].id; s.newId = true; });
  }
  var used = {}; sheetRows.forEach(function (s) { if (s.id && byId[s.id]) used[s.id] = 1; else s.id = ''; });
  sheetRows.forEach(function (s) {
    if (s.id) return;
    var acct = String(s.vals[0]).trim(), addr = String(s.vals[2]).trim();
    var m = units.filter(function (u) { return !used[u.id] && String(u.acct || '') === acct && String(u.addr || '') === addr; });
    if (m.length === 1) { s.id = m[0].id; s.newId = true; used[s.id] = 1; }
  });
  // Rows nobody claimed become new units.
  sheetRows.forEach(function (s) {
    if (s.id) return;
    var u = { id: opts.newId(), name: String(s.vals[1]).trim(), acct: String(s.vals[0]).trim(), addr: String(s.vals[2]).trim(),
      loc: s.loc, rent: canonRent_(s.vals[3]) ? Number(canonRent_(s.vals[3])) : null, status: 'active', phone: '', email: '', notes: '',
      order: Math.max.apply(null, [0].concat(data.units.map(function (x) { return x.order || 0; }))) + 1 };
    data.units.push(u); byId[u.id] = u; used[u.id] = 1; s.id = u.id; s.newId = true; appChanged = true;
    log.push('New row in sheet "' + u.name + '" added to the app');
  });
  sheetRows.forEach(function (s) { if (s.newId) writes.push({ r: s.row, c: C.idCol, v: s.id, kind: 'id' }); });

  // 3. Field-by-field three-way merge.
  function merge(key, A, S, appTime, label, toSheet, toApp) {
    var B = base[key];
    if (A === S) { base[key] = A; return; }
    var winner;
    if (B === undefined) winner = A === '' ? 'sheet' : S === '' ? 'app' : 'app';
    else if (S === B) winner = 'app';
    else if (A === B) winner = 'sheet';
    else winner = (edits[key] || 0) > (appTime || 0) ? 'sheet' : 'app';
    var conflict = B === undefined ? (A !== '' && S !== '') : (S !== B && A !== B);
    if (winner === 'app') { toSheet(A); base[key] = A; }
    else { toApp(S); base[key] = S; appChanged = true; }
    if (conflict) log.push('Conflict on ' + label + ': kept ' + (winner === 'app' ? 'app' : 'sheet') + ' value "' + (winner === 'app' ? A : S) + '", replaced "' + (winner === 'app' ? S : A) + '"');
    else log.push(label + ': ' + (winner === 'app' ? 'app -> sheet' : 'sheet -> app') + ' "' + (winner === 'app' ? A : S) + '"');
  }
  function splitMonth(v) { var p = String(v).split('|'); return { d: p[0] || '', a: p.length > 1 ? Number(p[1]) : 0 }; }

  sheetRows.forEach(function (s) {
    var u = byId[s.id], r = s.vals;
    if (opts.currentYear) {
      [['acct', 0], ['name', 1], ['addr', 2]].forEach(function (f) {
        merge(u.id + '|' + f[0], String(u[f[0]] || '').trim(), String(r[f[1]] == null ? '' : r[f[1]]).trim(), 0, u.name + ' ' + f[0],
          function (v) { writes.push({ r: s.row, c: f[1] + 1, v: v, kind: 'text' }); },
          function (v) { u[f[0]] = v; });
      });
      merge(u.id + '|rent', canonRent_(u.rent), canonRent_(r[3]), 0, u.name + ' rent',
        function (v) { if (v !== '') writes.push({ r: s.row, c: 4, v: Number(v), kind: 'money' }); },
        function (v) { u.rent = v === '' ? null : Number(v); });
    }
    var row = L[u.id] = L[u.id] || {};
    for (var m = 1; m <= 12; m++) {
      var dc = C.firstMonthCol + (m - 1) * 2, list = row['m' + m] || [];
      var S = canonMonth_(opts.toYmd(r[dc - 1]), typeof r[dc] === 'number' ? r[dc] : parseFloat(String(r[dc] || '').replace(/[$,\s]/g, '')) || 0);
      (function (m, dc, list) {
        merge(u.id + '|m' + m, appMonth_(list), S, appMonthTime_(list), u.name + ' ' + year + '-' + (m < 10 ? '0' : '') + m,
          function (v) { var x = splitMonth(v); writes.push({ r: s.row, c: dc, v: x.d, kind: 'date' }); writes.push({ r: s.row, c: dc + 1, v: v ? x.a : '', kind: 'money' }); },
          function (v) { if (!v) { row['m' + m] = []; return; } var x = splitMonth(v);
            row['m' + m] = [{ i: opts.newId(), d: x.d, a: x.a, n: 'From Google Sheet', by: 'Google Sheet', at: now }]; });
      })(m, dc, list);
    }
  });

  // 4. App units with no row get a new row at the end of their section.
  units.forEach(function (u) {
    if (used[u.id]) return;
    var sec = sections.filter(function (x) { return normLoc_(x.loc) === normLoc_(u.loc); })[0] || sections[sections.length - 1];
    var after = sec ? sec.last : (sheetRows.length ? sheetRows[sheetRows.length - 1].row : 3);
    var vals = []; for (var k = 0; k < C.idCol; k++) vals.push('');
    vals[0] = u.acct || ''; vals[1] = u.name || ''; vals[2] = u.addr || ''; vals[3] = u.rent == null ? '' : u.rent;
    var row = L[u.id] || {};
    for (var m = 1; m <= 12; m++) {
      var v = appMonth_(row['m' + m]), x = v ? splitMonth(v) : { d: '', a: '' };
      vals[C.firstMonthCol - 1 + (m - 1) * 2] = x.d; vals[C.firstMonthCol + (m - 1) * 2] = v ? x.a : '';
      base[u.id + '|m' + m] = v;
    }
    if (opts.currentYear) { base[u.id + '|acct'] = String(u.acct || ''); base[u.id + '|name'] = String(u.name || ''); base[u.id + '|addr'] = String(u.addr || ''); base[u.id + '|rent'] = canonRent_(u.rent); }
    vals[C.idCol - 1] = u.id;
    inserts.push({ after: after, values: vals });
    log.push('New unit in app "' + u.name + '" added as a row in ' + (sec ? sec.loc : 'the sheet'));
  });

  return { appChanged: appChanged, writes: writes, inserts: inserts, base: base, log: log };
}

/* ---------------- Location tabs: PAID / PARTIAL ---------------- */

var MONTHS_ = ['JANUARY', 'FEBRUARY', 'MARCH', 'APRIL', 'MAY', 'JUNE', 'JULY', 'AUGUST', 'SEPTEMBER', 'OCTOBER', 'NOVEMBER', 'DECEMBER'];
function nameTokens_(s) {
  var stop = { AND: 1, THE: 1, LLC: 1, INC: 1, CORP: 1, CO: 1 };
  return String(s || '').toUpperCase().replace(/\([^)]*\)/g, ' ').split(/[^A-Z0-9]+/).filter(function (t) { return t && !stop[t]; });
}
function nameScore_(a, b) {
  var A = nameTokens_(a), B = nameTokens_(b); if (!A.length || !B.length) return 0;
  var inB = {}; B.forEach(function (t) { inB[t] = 1; });
  var both = 0, seen = {}; A.forEach(function (t) { if (inB[t] && !seen[t]) { both++; seen[t] = 1; } });
  var all = {}; A.concat(B).forEach(function (t) { all[t] = 1; });
  return both / Object.keys(all).length;
}
function addrNum_(s) { var m = String(s == null ? '' : s).match(/\d+/); return m ? m[0] : ''; }
function money_(v) { if (typeof v === 'number') return v; var n = parseFloat(String(v || '').replace(/[$,\s]/g, '')); return isFinite(n) ? n : null; }

/** The app's own rule: any payment that covers the rent is PAID, less than the rent is PARTIAL. */
function appStatus_(u, list) {
  var s = 0; (list || []).forEach(function (p) { s += Number(p.a) || 0; });
  if (!(s > 0)) return '';
  return u.rent && s < Number(u.rent) - 0.5 ? 'PARTIAL' : 'PAID';
}

/**
 * Works out the PAID / PARTIAL cells for one location tab.
 * rows: the tab's values (row 1 = rows[0]). data: data.json after the Data tab sync.
 * base: what the sync wrote last time, keyed 'st|tab|unit|m'.
 * returns {writes:[{r,c,v}], idRow:{r, ids:[{c,v}]}|null, log:[]}
 */
function statusPlan_(tab, rows, data, year, base) {
  var out = { writes: [], idRow: null, log: [] }, R = {};
  var width = 0; rows.forEach(function (r) { if (r.length > width) width = r.length; });
  for (var i = 0; i < rows.length; i++) {
    var lab = String(rows[i][1] == null ? '' : rows[i][1]).trim().toUpperCase();
    if (lab === 'ACCT' || lab === 'ACCT.') R.acct = i;
    else if (lab === 'ADDRESS') R.addr = i;
    else if (lab === 'TENANT' || lab === 'TENENT' || lab === 'NAME') R.name = i;
    else if (lab === 'RENT') R.rent = i;
    else if (lab === 'APP ID') R.id = i;
    else if (MONTHS_.indexOf(lab) >= 0 && R['m' + (MONTHS_.indexOf(lab) + 1)] == null) R['m' + (MONTHS_.indexOf(lab) + 1)] = i;
  }
  if (R.name == null || R.m1 == null) { out.log.push(tab + ': could not find the Tenant and month rows, skipped'); return out; }
  function cell(ri, c) { return ri == null ? '' : String(rows[ri][c] == null ? '' : rows[ri][c]).trim(); }

  var units = data.units || [], byId = {}; units.forEach(function (u) { byId[u.id] = u; });
  var key = (tab.toUpperCase().match(/[A-Z]+/) || [''])[0];
  var cand = units.filter(function (u) { return normLoc_(u.loc).indexOf(key) === 0; });
  if (!cand.length) cand = units;

  // Unit columns: anything from column C with an acct, address or tenant.
  var cols = [];
  for (var c = 2; c < width; c++) if (cell(R.acct, c) || cell(R.addr, c) || cell(R.name, c)) cols.push(c);

  // 1. Columns that already carry an App ID keep it.
  var colUnit = {}, used = {}, newIds = [];
  cols.forEach(function (c) { var id = cell(R.id, c); if (id && byId[id] && !used[id]) { colUnit[c] = id; used[id] = 1; } });
  // 2. Others: best match by tenant name, acct, address and rent, strongest pairs first.
  var pairs = [];
  cols.forEach(function (c) {
    if (colUnit[c]) return;
    var acct = cell(R.acct, c), addr = addrNum_(cell(R.addr, c)), rent = money_(R.rent == null ? '' : rows[R.rent][c]), nm = cell(R.name, c);
    cand.forEach(function (u) {
      if (used[u.id]) return;
      var s = 4 * nameScore_(nm, u.name);
      if (acct && acct === String(u.acct || '').trim()) s += 2;
      if (addr && addr === addrNum_(u.addr)) s += 2;
      if (rent != null && u.rent != null && Math.abs(rent - Number(u.rent)) < 0.5) s += 1;
      if (s >= 4) pairs.push({ c: c, u: u, s: s });
    });
  });
  pairs.sort(function (a, b) { return b.s - a.s || a.c - b.c; });
  pairs.forEach(function (p) {
    if (colUnit[p.c] || used[p.u.id]) return;
    // A tie with another free unit for the same column is too close to call.
    var tie = pairs.some(function (q) { return q !== p && q.c === p.c && q.s === p.s && !used[q.u.id]; });
    if (tie) return;
    colUnit[p.c] = p.u.id; used[p.u.id] = 1; newIds.push({ c: p.c, v: p.u.id });
    out.log.push(tab + ': column "' + (cell(R.name, p.c) || cell(R.addr, p.c)) + '" matched to app unit ' + (p.u.addr || '') + ' ' + p.u.name);
  });
  cols.forEach(function (c) { if (!colUnit[c] && !cell(R.id, c)) out.log.push(tab + ': column "' + (cell(R.name, c) || cell(R.addr, c)) + '" has no clear app unit, left alone. Type its App ID in the App ID row to link it.'); });
  if (newIds.length) out.idRow = { r: R.id == null ? null : R.id + 1, ids: newIds };

  // 3. Month cells.
  var L = (data.ledger || {})[String(year)] || {};
  Object.keys(colUnit).forEach(function (c) {
    c = +c; var u = byId[colUnit[c]];
    for (var m = 1; m <= 12; m++) {
      var ri = R['m' + m]; if (ri == null) continue;
      var k = 'st|' + tab + '|' + u.id + '|' + m, cur = cell(ri, c).toUpperCase();
      var want = appStatus_(u, (L[u.id] || {})['m' + m]);
      if (want) {
        if (cur !== want) {
          if (CFG.statusWords.indexOf(cur) < 0) { out.log.push(tab + ': ' + u.name + ' ' + MONTHS_[m - 1].toLowerCase() + ' says "' + cell(ri, c) + '", left alone'); continue; }
          out.writes.push({ r: ri + 1, c: c + 1, v: want });
          out.log.push(tab + ': ' + u.name + ' ' + MONTHS_[m - 1].toLowerCase() + ' ' + (cur || 'blank') + ' -> ' + want);
          base[k] = want;   // remember only what the sync itself wrote
        }
      } else if (base[k]) {
        // The app no longer has this payment. Clear the cell only if it still shows what the sync wrote.
        if (cur === base[k]) { out.writes.push({ r: ri + 1, c: c + 1, v: '' }); out.log.push(tab + ': ' + u.name + ' ' + MONTHS_[m - 1].toLowerCase() + ' ' + cur + ' cleared (payment removed in app)'); }
        delete base[k];
      }
    }
  });
  return out;
}

if (typeof module !== 'undefined') module.exports = { reconcile_: reconcile_, statusPlan_: statusPlan_, CFG: CFG };

/* ---------------- Google Calendar "Parkway Associates" (pure logic) ---------------- */

var CAL = {
  name: 'Parkway Associates',
  pastDays: 120,      // how far back and ahead the sync looks
  aheadDays: 550,
  marker: '-- Linked to-dos (Parkway Rent app) --',
  stateKey: 'cal'
};

/** Text sent to Google as the event description: the notes, then the linked to-dos. */
function calDesc_(ev, todos) {
  var n = String(ev.n || '').replace(/\s+$/, '');
  var t = (todos || []).filter(function (x) { return x.ev === ev.i; });
  if (!t.length) return n;
  return (n ? n + '\n\n' : '') + CAL.marker + '\n' + t.map(function (x) {
    return (x.done ? '[x] ' : '[ ] ') + x.t + (x.who ? ' (' + x.who + ')' : '') + (x.due ? ', due ' + x.due : '');
  }).join('\n');
}
function calNotes_(desc) {
  var s = String(desc || ''), k = s.indexOf(CAL.marker);
  return (k >= 0 ? s.slice(0, k) : s).replace(/\s+$/, '');
}
function calKey_(x) {
  return [x.t || '', x.d || '', x.d2 && x.d2 !== x.d ? x.d2 : '', x.s || '', x.s ? (x.e || '') : '',
    x.rem === '' || x.rem == null ? '' : String(Number(x.rem)), x.kind === 'reminder' ? 'reminder' : 'event', x.desc || ''].join('\u0001');
}
function calFields_(g) {
  return { t: g.t || '', d: g.d, d2: g.d2 && g.d2 !== g.d ? g.d2 : '', s: g.s || '', e: g.s ? (g.e || '') : '',
    rem: g.rem === '' || g.rem == null ? '' : Number(g.rem), kind: g.kind === 'reminder' ? 'reminder' : 'event', n: calNotes_(g.desc) };
}

/**
 * Plans a two-way sync between data.events and the Google events.
 * gev: plain Google events [{id, t, d, d2, s, e, desc, rem, kind, tag, updated, recurring}],
 *      already including any event an app event points to (by g) that was found outside the window.
 * state: {appId: {su: app time last synced, gu: Google updated time last synced}}
 * opts: {now, from, to (YYYY-MM-DD window), newId()}
 * Applies Google-side changes to data in place and returns what to do in Google.
 */
function calPlan_(data, gev, state, opts) {
  var now = opts.now || Date.now(), out = { creates: [], updates: [], deletes: [], tags: [], appChanged: false, log: [], state: {} };
  data.events = data.events || []; data.todos = data.todos || [];
  var inWin = function (d) { return d && d >= opts.from && d <= opts.to; };
  var byId = {}, byTag = {};
  gev.forEach(function (g) { if (g.recurring) return; byId[g.id] = g; if (g.tag) byTag[g.tag] = g; });
  var used = {}, keep = [];

  data.events.forEach(function (a) {
    if (a.ro) return;   // recurring copies are rebuilt below
    var g = byTag[a.i] || (a.g && byId[a.g]);
    if (g && used[g.id]) g = null;
    if (!g) {
      if (a.g) {   // it was on Google Calendar and is gone: deleted there
        out.appChanged = true; out.log.push('Calendar: "' + a.t + '" was deleted in Google Calendar, removed from the app');
        data.todos.forEach(function (t) { if (t.ev === a.i) t.ev = ''; });
        return;
      }
      out.creates.push(a); keep.push(a); out.log.push('Calendar: "' + a.t + '" added to Google Calendar');
      return;
    }
    used[g.id] = 1; keep.push(a);
    if (a.g !== g.id) { a.g = g.id; out.appChanged = true; }
    if (g.tag !== a.i) out.tags.push({ id: g.id, tag: a.i, kind: a.kind });
    var st = state[a.i] || {};
    var A = calKey_({ t: a.t, d: a.d, d2: a.d2, s: a.s, e: a.e, rem: a.rem, kind: a.kind, desc: calDesc_(a, data.todos) });
    var G = calKey_(g);
    if (A === G) { out.state[a.i] = { su: a.at || 0, gu: g.updated || 0 }; return; }
    var aCh = !st.su || (a.at || 0) > st.su, gCh = !st.gu || (g.updated || 0) > st.gu;
    var pull = gCh && (!aCh || (g.updated || 0) > (a.at || 0)) && !(!st.su && !st.gu);
    if (pull) {
      var f = calFields_(g);
      // only the to-do list part differs: keep the app's version and push it
      if (calKey_({ t: a.t, d: a.d, d2: a.d2, s: a.s, e: a.e, rem: a.rem, kind: a.kind, desc: a.n }) ===
          calKey_({ t: f.t, d: f.d, d2: f.d2, s: f.s, e: f.e, rem: f.rem, kind: f.kind, desc: f.n })) pull = false;
      else {
        Object.keys(f).forEach(function (k) { a[k] = f[k]; });
        a.at = now; a.ub = 'Google Calendar'; out.appChanged = true;
        out.state[a.i] = { su: a.at, gu: g.updated || 0 };
        out.log.push('Calendar: "' + a.t + '" changed in Google Calendar, updated in the app');
        if (calDesc_(a, data.todos) !== String(g.desc || '')) out.updates.push({ id: g.id, ev: a });
        return;
      }
    }
    out.updates.push({ id: g.id, ev: a });
    out.state[a.i] = { su: a.at || 0, gu: 0 };   // gu filled in after the update
    out.log.push('Calendar: "' + a.t + '" changed in the app, updated in Google Calendar');
  });

  // Google events the app doesn't have.
  var known = {}; keep.forEach(function (a) { known[a.i] = 1; });
  gev.forEach(function (g) {
    if (g.recurring || used[g.id]) return;
    if (g.tag && !known[g.tag]) {   // it came from the app, and the app deleted it
      if (inWin(g.d)) { out.deletes.push(g.id); out.log.push('Calendar: "' + g.t + '" was deleted in the app, removed from Google Calendar'); }
      return;
    }
    if (g.tag) return;
    var a = calFields_(g); a.i = opts.newId(); a.g = g.id; a.by = 'Google Calendar'; a.at = now; a.unit = '';
    keep.push(a); out.appChanged = true;
    out.tags.push({ id: g.id, tag: a.i, kind: a.kind, after: true });   // tag only once the app has saved it
    out.state[a.i] = { su: a.at, gu: g.updated || 0 };
    out.log.push('Calendar: "' + a.t + '" added in Google Calendar, copied to the app');
  });

  // Repeating Google events: read-only copies in the app, rebuilt every sync.
  var oldRo = data.events.filter(function (a) { return a.ro; });
  var ro = oldRo.filter(function (a) { return !inWin(a.d); });
  gev.forEach(function (g) {
    if (!g.recurring) return;
    var a = calFields_(g); a.i = 'r' + g.d + (g.s || '') + '|' + g.id; a.g = g.id; a.ro = 1; a.by = 'Google Calendar';
    ro.push(a);
  });
  var sig = function (l) { return JSON.stringify(l.map(function (a) { return [a.i, calKey_({ t: a.t, d: a.d, d2: a.d2, s: a.s, e: a.e, rem: a.rem, kind: a.kind, desc: a.n })]; }).sort()); };
  if (sig(ro) !== sig(oldRo)) out.appChanged = true;

  data.events = keep.concat(ro);
  return out;
}

/* ------------------------------------------------------------------ *
 * Google Apps Script side                                             *
 * ------------------------------------------------------------------ */

function onOpen() {
  SpreadsheetApp.getUi().createMenu('Parkway')
    .addItem('Sync now', 'syncNow')
    .addItem('Set up sync', 'setupSync')
    .addItem('Turn off automatic sync', 'stopSync')
    .addToUi();
}

function props_() { return PropertiesService.getDocumentProperties(); }

function setupSync() {
  var ui = SpreadsheetApp.getUi(), p = props_();
  var repo = ui.prompt('Parkway sync', 'Data repository (owner/name):', ui.ButtonSet.OK_CANCEL);
  if (repo.getSelectedButton() !== ui.Button.OK) return;
  var tok = ui.prompt('Parkway sync', 'GitHub access token (fine-grained, Contents read and write on the data repository only):', ui.ButtonSet.OK_CANCEL);
  if (tok.getSelectedButton() !== ui.Button.OK) return;
  p.setProperty('GITHUB_REPO', repo.getResponseText().trim().replace(/^https?:\/\/github\.com\//, '').replace(/\/$/, ''));
  p.setProperty('GITHUB_TOKEN', tok.getResponseText().trim());
  stopSync(true);
  var ss = SpreadsheetApp.getActive();
  ScriptApp.newTrigger('syncNow').timeBased().everyMinutes(5).create();
  ScriptApp.newTrigger('recordEdit').forSpreadsheet(ss).onEdit().create();
  var sh = ss.getSheetByName(CFG.sheet);
  sh.getRange(2, CFG.idCol).setValue('App ID');
  sh.hideColumns(CFG.idCol);
  var r = syncNow();
  ui.alert('Parkway sync is on. It runs every 5 minutes and from Parkway > Sync now.\n\n' + (r || ''));
}

function stopSync(quiet) {
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (['syncNow', 'recordEdit'].indexOf(t.getHandlerFunction()) >= 0) ScriptApp.deleteTrigger(t);
  });
  if (quiet !== true) SpreadsheetApp.getActive().toast('Automatic sync is off. Parkway > Set up sync turns it back on.');
}

/** Remembers when month cells on the Data tab were edited by hand, to settle conflicts. */
function recordEdit(e) {
  var rg = e && e.range; if (!rg || rg.getSheet().getName() !== CFG.sheet) return;
  var sh = rg.getSheet(), p = props_(), now = String(Date.now()), set = {};
  var ids = sh.getRange(rg.getRow(), CFG.idCol, rg.getNumRows(), 1).getValues();
  for (var i = 0; i < rg.getNumRows(); i++) {
    var id = String(ids[i][0] || ''); if (!id) continue;
    for (var c = rg.getColumn(); c <= rg.getLastColumn(); c++) {
      var key = null;
      if (c >= CFG.firstMonthCol && c < CFG.firstMonthCol + 24) key = id + '|m' + (Math.floor((c - CFG.firstMonthCol) / 2) + 1);
      else if (c <= 4) key = id + '|' + ['acct', 'name', 'addr', 'rent'][c - 1];
      if (key) set['e|' + key] = now;
    }
  }
  p.setProperties(set);
}

function gh_(method, path, body) {
  var p = props_(), repo = p.getProperty('GITHUB_REPO'), tok = p.getProperty('GITHUB_TOKEN');
  if (!repo || !tok) throw new Error('Sync is not set up yet. Use Parkway > Set up sync.');
  var o = { method: method, muteHttpExceptions: true, headers: { Authorization: 'Bearer ' + tok, Accept: 'application/vnd.github+json', 'X-GitHub-Api-Version': '2022-11-28' } };
  if (body) { o.contentType = 'application/json'; o.payload = JSON.stringify(body); }
  var r;
  try { r = UrlFetchApp.fetch('https://api.github.com/repos/' + repo + path, o); }
  catch (err) { throw passing_(err.message); }   // "Address unavailable" and the like: Google could not reach GitHub
  return { code: r.getResponseCode(), json: function () { return JSON.parse(r.getContentText()); } };
}

// A short GitHub or network hiccup. The 5-minute sync tries again on its own, so these are
// only written to the Sync log once they keep happening (see syncNow).
function passing_(msg) { var e = new Error(msg); e.passing = true; return e; }
function isPassingCode_(code) { return code === 429 || code >= 500; }

// Read data.json, trying up to 3 times a few seconds apart when GitHub doesn't answer,
// answers with a server error, or the reply comes back cut short.
function readData_() {
  var lastErr = null;
  for (var t = 0; t < 3; t++) {
    if (t) Utilities.sleep(3000 * t);
    try {
      var g = gh_('get', '/contents/' + CFG.file);
      if (isPassingCode_(g.code)) { lastErr = passing_('GitHub said ' + g.code + ' when reading the data.'); continue; }
      if (g.code !== 200) throw new Error('GitHub said ' + g.code + ' when reading the data.');
      var j = g.json();
      var data = JSON.parse(Utilities.newBlob(Utilities.base64Decode(j.content.replace(/\s/g, ''))).getDataAsString());
      return { j: j, data: data };
    } catch (err) {
      if (err.passing || err instanceof SyntaxError) { lastErr = err.passing ? err : passing_(err.message); continue; }
      throw err;
    }
  }
  throw lastErr;
}

function yearOf_(ss) {
  var m = ss.getName().match(/(20\d\d)/); if (m) return m[1];
  throw new Error('Could not tell the year from the workbook name.');
}

function loadBase_(year) {
  var p = props_().getProperties(), s = '', i = 0;
  while (p['base' + year + '_' + i] != null) { s += p['base' + year + '_' + i]; i++; }
  var edits = {};
  Object.keys(p).forEach(function (k) { if (k.indexOf('e|') === 0) edits[k.slice(2)] = Number(p[k]); });
  return { base: s ? JSON.parse(s) : {}, edits: edits, chunks: i };
}
function saveBase_(year, base, oldChunks) {
  var s = JSON.stringify(base), p = props_(), set = {}, n = 0;
  for (var i = 0; i < s.length; i += 8000) set['base' + year + '_' + (n++)] = s.slice(i, i + 8000);
  p.setProperties(set);
  for (var k = n; k < oldChunks; k++) p.deleteProperty('base' + year + '_' + k);
}

function syncNow() {
  var lock = LockService.getDocumentLock();
  if (!lock.tryLock(20000)) return 'Another sync is running.';
  var p = props_(), fails = Number(p.getProperty('passingFails') || 0);
  try {
    var out = sync_();
    if (fails) {
      p.deleteProperty('passingFails');
      if (fails >= CFG.failsBeforeLog) logRows_([[Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'M/d/yy h:mm a') + '  Sync is working again.']]);
    }
    return out;
  }
  catch (err) {
    if (err.passing) {
      // A GitHub or network hiccup: stay quiet unless it keeps happening (3 runs, about 15 minutes),
      // then log once and again every hour while it lasts.
      fails++; p.setProperty('passingFails', String(fails));
      var msg = 'Sync failed ' + fails + ' times in a row, GitHub or the network not answering: ' + err.message;
      if (fails >= CFG.failsBeforeLog && (fails - CFG.failsBeforeLog) % 12 === 0) logRows_([['Error: ' + msg]]);
      try { SpreadsheetApp.getActive().toast('Sync will try again in 5 minutes: ' + err.message); } catch (e) {}
      return 'Sync will try again in 5 minutes: ' + err.message;
    }
    logRows_([['Error: ' + err.message]]); try { SpreadsheetApp.getActive().toast('Sync failed: ' + err.message); } catch (e) {} return 'Sync failed: ' + err.message;
  }
  finally { lock.releaseLock(); }
}

function sync_() {
  var ss = SpreadsheetApp.getActive(), sh = ss.getSheetByName(CFG.sheet), tz = ss.getSpreadsheetTimeZone();
  var year = yearOf_(ss), currentYear = String(new Date().getFullYear()) === year;
  for (var attempt = 0; attempt < 3; attempt++) {
    var got = readData_(), j = got.j, data = got.data;
    var last = sh.getLastRow(), rows = sh.getRange(1, 1, last, CFG.idCol).getValues();
    var st = loadBase_(year), n = 0;
    var res = reconcile_(rows, data, {
      year: year, currentYear: currentYear, base: st.base, edits: st.edits, now: Date.now(),
      newId: function () { return 's' + Date.now().toString(36) + (n++) + Math.random().toString(36).slice(2, 5); },
      toYmd: function (v) {
        if (v instanceof Date) return Utilities.formatDate(v, tz, 'yyyy-MM-dd');
        var m = String(v || '').trim().match(/^(\d{1,2})\/(\d{1,2})\/(\d{2,4})$/);
        if (!m) return '';
        var y = m[3].length === 2 ? '20' + m[3] : m[3];
        return y + '-' + ('0' + m[1]).slice(-2) + '-' + ('0' + m[2]).slice(-2);
      }
    });
    var cs = null;
    if (currentYear) {   // only the current year's workbook syncs the calendar
      try { cs = calendarSync_(data); res.log = res.log.concat(cs.log); }
      catch (err) { cs = null; res.log.push('Google Calendar not synced: ' + err.message); }
    }
    if (res.appChanged || (cs && cs.appChanged)) {
      var body = { message: (res.appChanged ? 'Google Sheet ' + year : 'Google Calendar') + ': sync', sha: j.sha,
        content: Utilities.base64Encode(Utilities.newBlob(JSON.stringify(data, null, 1)).getBytes()) };
      var p = gh_('put', '/contents/' + CFG.file, body);
      if (p.code === 409 || p.code === 422) continue;   // someone saved from the app meanwhile; start over
      if (isPassingCode_(p.code)) throw passing_('GitHub said ' + p.code + ' when saving.');   // next run starts fresh
      if (p.code !== 200 && p.code !== 201) throw new Error('GitHub said ' + p.code + ' when saving.');
    }
    if (cs) { try { cs.after(); } catch (err) { res.log.push('Google Calendar: ' + err.message); } }
    res.writes.forEach(function (w) {
      var c = sh.getRange(w.r, w.c);
      if (w.kind === 'date') {
        if (w.v) { var d = w.v.split('-'); c.setValue(new Date(+d[0], +d[1] - 1, +d[2])); c.setNumberFormat('mm/dd/yy'); }
        else c.clearContent();
      } else if (w.kind === 'money') {
        if (w.v === '' || w.v == null) c.clearContent(); else { c.setValue(w.v); c.setNumberFormat('$#,##0'); }
      } else c.setValue(w.v);
    });
    res.inserts.sort(function (a, b) { return b.after - a.after; }).forEach(function (ins) {
      sh.insertRowAfter(ins.after);
      var rg = sh.getRange(ins.after + 1, 1, 1, CFG.idCol);
      var v = ins.values.map(function (x, k) {
        var mc = k + 1 - CFG.firstMonthCol;
        if (mc >= 0 && mc < 24 && mc % 2 === 0 && x) { var d = String(x).split('-'); return new Date(+d[0], +d[1] - 1, +d[2]); }
        return x;
      });
      rg.setValues([v]);
    });
    try { res.log = res.log.concat(writeStatusTabs_(ss, data, year, res.base)); }
    catch (err) { res.log.push('Location tabs not updated: ' + err.message); }
    saveBase_(year, res.base, st.chunks);
    var stamp = Utilities.formatDate(new Date(), tz, 'M/d/yy h:mm a');
    if (res.log.length) logRows_(res.log.map(function (l) { return [stamp + '  ' + l]; }));
    var msg = res.log.length ? res.log.length + ' change' + (res.log.length === 1 ? '' : 's') + ' synced.' : 'Already in sync.';
    try { ss.toast(msg, 'Parkway sync'); } catch (e) {}
    return msg;
  }
  throw new Error('The app kept saving during sync. It will try again in 5 minutes.');
}

/** Writes PAID / PARTIAL into the location tabs. Never touches formula cells. */
function writeStatusTabs_(ss, data, year, base) {
  var log = [];
  CFG.statusTabs.forEach(function (tab) {
    var sh = ss.getSheetByName(tab); if (!sh) return;
    var last = sh.getLastRow(), lastC = sh.getLastColumn(); if (last < 2 || lastC < 3) return;
    var rg = sh.getRange(1, 1, last, lastC), rows = rg.getValues(), f = rg.getFormulas();
    var plan = statusPlan_(tab, rows, data, year, base);
    if (plan.idRow) {
      var r = plan.idRow.r;
      if (!r) { r = last + 2; sh.getRange(r, 2).setValue('App ID'); sh.hideRows(r); }
      plan.idRow.ids.forEach(function (x) { sh.getRange(r, x.c + 1).setValue(x.v); });
    }
    plan.writes.forEach(function (w) {
      if (f[w.r - 1] && f[w.r - 1][w.c - 1]) return;
      var c = sh.getRange(w.r, w.c); if (w.v) c.setValue(w.v); else c.clearContent();
    });
    log = log.concat(plan.log);
  });
  return log;
}

/* ---------------- Google Calendar "Parkway Associates" (Apps Script side) ---------------- */

/** Finds the "Parkway Associates" calendar, or makes it. */
function parkwayCal_() {
  var p = props_(), id = p.getProperty('CAL_ID'), cal = id ? CalendarApp.getCalendarById(id) : null;
  if (!cal) cal = CalendarApp.getOwnedCalendarsByName(CAL.name)[0] || CalendarApp.getCalendarsByName(CAL.name)[0];
  if (!cal) cal = CalendarApp.createCalendar(CAL.name, { summary: 'Events, reminders and to-dos from the Parkway Rent app', color: CalendarApp.Color.BROWN });
  p.setProperty('CAL_ID', cal.getId());
  // A calendar made by a script starts in UTC, which put a 1 PM app event at 8 AM. Use the owner's own time zone.
  var tz = calHomeTz_();
  if (tz && cal.getTimeZone() !== tz) cal.setTimeZone(tz);
  return cal;
}
function calHomeTz_() {
  var tz = '';
  try { tz = CalendarApp.getDefaultCalendar().getTimeZone(); } catch (e) {}
  if (!tz || tz === 'UTC' || tz === 'Etc/UTC') { try { tz = SpreadsheetApp.getActive().getSpreadsheetTimeZone(); } catch (e) {} }
  if (!tz || tz === 'UTC' || tz === 'Etc/UTC') tz = 'America/New_York';
  return tz;
}

function calYmd_(d, tz) { return Utilities.formatDate(d, tz, 'yyyy-MM-dd'); }
function calHm_(d, tz) { return Utilities.formatDate(d, tz, 'HH:mm'); }
function calDay_(ymd) { var p = ymd.split('-'); return new Date(+p[0], +p[1] - 1, +p[2]); }   // midnight, script time zone
function calAt_(ymd, hm, tz) { return Utilities.parseDate(ymd + ' ' + hm, tz, 'yyyy-MM-dd HH:mm'); }

function calPlain_(ev, tz) {
  var o = { id: ev.getId(), t: ev.getTitle(), desc: ev.getDescription() || '', tag: ev.getTag('pwid') || '',
    kind: ev.getTag('pwkind') === 'reminder' ? 'reminder' : 'event', updated: ev.getLastUpdated().getTime(),
    recurring: ev.isRecurringEvent() };
  var r = ev.getPopupReminders(); o.rem = r && r.length ? Math.min.apply(null, r) : '';
  var stz = Session.getScriptTimeZone();
  if (ev.isAllDayEvent()) {
    o.d = calYmd_(ev.getAllDayStartDate(), stz);
    var end = new Date(ev.getAllDayEndDate().getTime() - 12 * 3600e3);   // end is exclusive
    o.d2 = calYmd_(end, stz); if (o.d2 <= o.d) o.d2 = ''; o.s = ''; o.e = '';
  } else {
    o.d = calYmd_(ev.getStartTime(), tz); o.s = calHm_(ev.getStartTime(), tz);
    o.d2 = calYmd_(ev.getEndTime(), tz); o.e = calHm_(ev.getEndTime(), tz);
    if (o.d2 === o.d) o.d2 = '';
  }
  return o;
}

function calWrite_(ev, a, data, tz) {
  ev.setTitle(a.t || '(no title)');
  calTime_(ev, a, tz);
  ev.setDescription(calDesc_(a, data.todos));
  calReminder_(ev, a);
  ev.setTag('pwkind', a.kind === 'reminder' ? 'reminder' : 'event');
  var u = (data.units || []).filter(function (x) { return x.id === a.unit; })[0];
  if (u && u.addr) ev.setLocation(u.addr);
}
function calTime_(ev, a, tz) {
  if (!a.s) {
    var end = calDay_(a.d2 && a.d2 > a.d ? a.d2 : a.d); end.setDate(end.getDate() + 1);
    ev.setAllDayDates(calDay_(a.d), end);
  } else {
    var s = calAt_(a.d, a.s, tz), e = calAt_(a.d2 || a.d, a.e || a.s, tz);
    if (e.getTime() <= s.getTime()) e = new Date(s.getTime() + 3600e3);
    ev.setTime(s, e);
  }
}
function calReminder_(ev, a) {
  ev.removeAllReminders();
  if (a.rem !== '' && a.rem != null && isFinite(Number(a.rem))) ev.addPopupReminder(Math.max(0, Math.min(40320, Number(a.rem))));
}

/**
 * Runs inside sync_() before data.json is saved. Changes data in place.
 * Returns {appChanged, log, after()} where after() runs once data.json is saved.
 */
function calendarSync_(data) {
  var cal = parkwayCal_(), tz = cal.getTimeZone(), now = new Date();
  var from = new Date(now.getTime() - CAL.pastDays * 864e5), to = new Date(now.getTime() + CAL.aheadDays * 864e5);
  var list = cal.getEvents(from, to), gev = list.map(function (e) { return calPlain_(e, tz); });
  var objs = {}; list.forEach(function (e) { objs[e.getId()] = e; });
  (data.events || []).forEach(function (a) {   // app events whose Google copy is outside the window
    if (a.ro || !a.g || objs[a.g]) return;
    var e = null; try { e = cal.getEventById(a.g); } catch (err) {}
    if (e) { objs[a.g] = e; gev.push(calPlain_(e, tz)); }
  });
  var saved = loadChunks_(CAL.stateKey), state = saved.text ? JSON.parse(saved.text) : {}, n = 0;
  var plan = calPlan_(data, gev, state, {
    now: now.getTime(), from: calYmd_(from, tz), to: calYmd_(to, tz),
    newId: function () { return 'e' + Date.now().toString(36) + (n++) + Math.random().toString(36).slice(2, 5); }
  });
  var changed = plan.appChanged;
  plan.creates.forEach(function (a) {
    var e = a.s ? cal.createEvent(a.t || '(no title)', calAt_(a.d, a.s, tz), calAt_(a.d, a.s, tz))
                : cal.createAllDayEvent(a.t || '(no title)', calDay_(a.d));
    e.setTag('pwid', a.i);
    calWrite_(e, a, data, tz);
    a.g = e.getId(); changed = true;
    plan.state[a.i] = { su: a.at || 0, gu: e.getLastUpdated().getTime() };
  });
  plan.updates.forEach(function (u) {
    var e = objs[u.id]; if (!e) return;
    calWrite_(e, u.ev, data, tz);
    plan.state[u.ev.i] = { su: u.ev.at || 0, gu: e.getLastUpdated().getTime() };
  });
  plan.deletes.forEach(function (id) { var e = objs[id]; if (e) e.deleteEvent(); });
  plan.tags.forEach(function (t) {
    if (t.after) return; var e = objs[t.id]; if (!e) return;
    e.setTag('pwid', t.tag);
    if (plan.state[t.tag]) plan.state[t.tag].gu = e.getLastUpdated().getTime();
  });
  if (changed || !data.calSync || data.calSync.id !== cal.getId()) {
    data.calSync = { id: cal.getId(), name: CAL.name, tz: tz, at: now.getTime() };
    changed = true;
  }
  return {
    appChanged: changed, log: plan.log,
    after: function () {
      plan.tags.forEach(function (t) {
        if (!t.after) return; var e = objs[t.id]; if (!e) return;
        e.setTag('pwid', t.tag); e.setTag('pwkind', t.kind);
        if (plan.state[t.tag]) plan.state[t.tag].gu = e.getLastUpdated().getTime();
      });
      saveChunks_(CAL.stateKey, JSON.stringify(plan.state), saved.chunks);
    }
  };
}

function loadChunks_(key) {
  var p = props_().getProperties(), s = '', i = 0;
  while (p[key + '_' + i] != null) { s += p[key + '_' + i]; i++; }
  return { text: s, chunks: i };
}
function saveChunks_(key, s, oldChunks) {
  var p = props_(), set = {}, n = 0;
  for (var i = 0; i < s.length; i += 8000) set[key + '_' + (n++)] = s.slice(i, i + 8000);
  p.setProperties(set);
  for (var k = n; k < oldChunks; k++) p.deleteProperty(key + '_' + k);
}

function logRows_(rows) {
  var ss = SpreadsheetApp.getActive(), sh = ss.getSheetByName(CFG.logSheet) || ss.insertSheet(CFG.logSheet);
  sh.insertRowsBefore(1, rows.length);
  sh.getRange(1, 1, rows.length, 1).setValues(rows.slice().reverse());
  if (sh.getMaxRows() > 1000) sh.deleteRows(1001, sh.getMaxRows() - 1000);
}
