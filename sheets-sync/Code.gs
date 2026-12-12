/**
 * Parkway Rent <-> Google Sheet two-way sync.
 *
 * Paste this whole file into Extensions > Apps Script in each yearly workbook
 * ("Parkway Associates 2026", "Parkway Associates 2027", ...), save, reload the
 * sheet, then use the new "Parkway" menu > "Set up sync".
 *
 * What syncs (on the "Data" tab only):
 *   - Every month's Paid date + Amount for every unit, both ways.
 *   - Acct #, name, address and rent, both ways, but only in the workbook for the
 *     current calendar year (names differ between years, so older/newer books
 *     never overwrite the app's tenant details).
 *   - Units added in the app get a new row at the end of their location section.
 *     Rows added in the sheet become new units in the app.
 * When the same month was changed in both places since the last sync, the newer
 * edit wins and the "Sync log" tab records what was overwritten.
 */

var CFG = {
  sheet: 'Data',
  idCol: 29,          // column AC: hidden app unit id
  firstMonthCol: 5,   // column E: January "Paid"
  file: 'data.json',
  logSheet: 'Sync log'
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

if (typeof module !== 'undefined') module.exports = { reconcile_: reconcile_, CFG: CFG };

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
  var r = UrlFetchApp.fetch('https://api.github.com/repos/' + repo + path, o);
  return { code: r.getResponseCode(), json: function () { return JSON.parse(r.getContentText()); } };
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
  try { return sync_(); }
  catch (err) { logRows_([['Error: ' + err.message]]); try { SpreadsheetApp.getActive().toast('Sync failed: ' + err.message); } catch (e) {} return 'Sync failed: ' + err.message; }
  finally { lock.releaseLock(); }
}

function sync_() {
  var ss = SpreadsheetApp.getActive(), sh = ss.getSheetByName(CFG.sheet), tz = ss.getSpreadsheetTimeZone();
  var year = yearOf_(ss), currentYear = String(new Date().getFullYear()) === year;
  for (var attempt = 0; attempt < 3; attempt++) {
    var g = gh_('get', '/contents/' + CFG.file);
    if (g.code !== 200) throw new Error('GitHub said ' + g.code + ' when reading the data.');
    var j = g.json(), data = JSON.parse(Utilities.newBlob(Utilities.base64Decode(j.content.replace(/\s/g, ''))).getDataAsString());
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
    if (res.appChanged) {
      var body = { message: 'Google Sheet ' + year + ': sync', sha: j.sha,
        content: Utilities.base64Encode(Utilities.newBlob(JSON.stringify(data, null, 1)).getBytes()) };
      var p = gh_('put', '/contents/' + CFG.file, body);
      if (p.code === 409 || p.code === 422) continue;   // someone saved from the app meanwhile; start over
      if (p.code !== 200 && p.code !== 201) throw new Error('GitHub said ' + p.code + ' when saving.');
    }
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
    saveBase_(year, res.base, st.chunks);
    var stamp = Utilities.formatDate(new Date(), tz, 'M/d/yy h:mm a');
    if (res.log.length) logRows_(res.log.map(function (l) { return [stamp + '  ' + l]; }));
    var msg = res.log.length ? res.log.length + ' change' + (res.log.length === 1 ? '' : 's') + ' synced.' : 'Already in sync.';
    try { ss.toast(msg, 'Parkway sync'); } catch (e) {}
    return msg;
  }
  throw new Error('The app kept saving during sync. It will try again in 5 minutes.');
}

function logRows_(rows) {
  var ss = SpreadsheetApp.getActive(), sh = ss.getSheetByName(CFG.logSheet) || ss.insertSheet(CFG.logSheet);
  sh.insertRowsBefore(1, rows.length);
  sh.getRange(1, 1, rows.length, 1).setValues(rows.slice().reverse());
  if (sh.getMaxRows() > 1000) sh.deleteRows(1001, sh.getMaxRows() - 1000);
}
