/**
 * Part Number Scanner - Google Apps Script (bound to the Google Sheet)
 * Phone  : web app (doGet -> Scanner.html) scans a label / barcode / typed number,
 *          matches it against the sheet and pushes the hit.
 * Laptop : sidebar (Sidebar.html) polls for new scans and moves the cursor to that cell.
 * DPNC Global LLP - built 01-Dec-2026
 */

var LOG_SHEET = 'Scan Log';
var CACHE_KEY = 'PS_LAST_SCAN';
// Phone scanner page (GitHub Pages: live camera works there, unlike inside Google's frame)
var PHONE_URL = 'https://salgo1043-beep.github.io/part-number-scanner/';

/* ---------------- JSON API for the GitHub Pages phone scanner ---------------- */
// POST body (text/plain JSON): {action, pin, ...}. Same PIN checks as the Google-hosted page.
function doPost(e) {
  var out;
  try {
    var b = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    var a = b.action, pin = b.pin, src = b.source || 'camera';
    if (b.who) src += ' · ' + String(b.who).slice(0, 40);
    var data;
    if (a === 'info') data = phoneInfo(pin);
    else if (a === 'find') data = findPart({ text: b.text || '', candidates: b.candidates || [], source: b.source || 'camera', pin: pin });
    else if (a === 'push') data = pushScan(b.m, src, pin);
    else if (a === 'miss') data = logMiss(b.text, src, pin);
    // laptop mode of the same page
    else if (a === 'deskInfo') data = deskInfo(pin);
    else if (a === 'deskPoll') data = deskPoll(pin, Number(b.after) || 0);
    else if (a === 'deskFind') data = deskFind(pin, b.text || '');
    else if (a === 'deskPush') data = deskPush(pin, b.m);
    else if (a === 'newSession') data = newSession(pin);
    else if (a === 'report') data = makeReport(pin);
    else throw new Error('Unknown action');
    out = { ok: true, data: data };
  } catch (err) {
    out = { ok: false, error: String(err && err.message || err) };
  }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

/* ---------------- menu / entry points ---------------- */
function onOpen() {
  SpreadsheetApp.getUi().createMenu('Part Scanner')
    .addItem('Open scanner panel', 'showSidebar')
    .addToUi();
}

// Installable trigger (created on first panel open) so the panel opens by itself whenever the sheet opens.
function autoOpenPanel() {
  try { showSidebar(); } catch (e) {}
}
function showSidebar() {
  var ssA = SpreadsheetApp.getActive();
  PropertiesService.getScriptProperties().setProperty('SSID', ssA.getId());
  try {
    var has = ScriptApp.getProjectTriggers().some(function (t) { return t.getHandlerFunction() === 'autoOpenPanel'; });
    if (!has) ScriptApp.newTrigger('autoOpenPanel').forSpreadsheet(ssA).onOpen().create();
  } catch (e) {}
  var html = HtmlService.createHtmlOutputFromFile('Sidebar').setTitle('Part Scanner');
  SpreadsheetApp.getUi().showSidebar(html);
}

// ?page=desk -> laptop desk page (WhatsApp-Web style); no parameter -> phone scanner
function doGet(e) {
  var desk = e && e.parameter && e.parameter.page === 'desk';
  return HtmlService.createHtmlOutputFromFile(desk ? 'Desk' : 'Scanner')
    .setTitle(desk ? 'Part Scanner Desk' : 'Part Scanner')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, maximum-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/* ---------------- helpers ---------------- */
function ss_() {
  var id = PropertiesService.getScriptProperties().getProperty('SSID');
  return id ? SpreadsheetApp.openById(id) : SpreadsheetApp.getActive();
}
function norm_(s) { return String(s == null ? '' : s).toUpperCase().replace(/[^A-Z0-9]/g, ''); }
// look-alike characters treated as the same (OCR mistakes)
function skel_(s) {
  return norm_(s).replace(/O/g, '0').replace(/Q/g, '0').replace(/D/g, '0')
    .replace(/[IL]/g, '1').replace(/S/g, '5').replace(/B/g, '8').replace(/Z/g, '2').replace(/G/g, '6');
}
function colToIndex_(c) {
  c = String(c).toUpperCase().replace(/[^A-Z]/g, ''); var n = 0;
  for (var i = 0; i < c.length; i++) n = n * 26 + (c.charCodeAt(i) - 64);
  return n; // 1-based
}
function a1_(row, col) {
  var s = ''; var c = col;
  while (c > 0) { var m = (c - 1) % 26; s = String.fromCharCode(65 + m) + s; c = Math.floor((c - 1) / 26); }
  return s + row;
}

/* ---------------- settings ---------------- */
// Laptop-only functions: caller must be signed in as an editor of the sheet (phone page is anonymous).
// The sheet is shared "anyone with the link can edit", so any signed-in person who opened the sheet
// may use the panel. Calls from the anonymous phone/desk web pages have no email and are refused.
function editorOnly_() {
  var e = Session.getActiveUser().getEmail();
  if (!e) throw new Error('Not allowed from the phone page');
}
// Phone page runs without Google sign-in ("Anyone" access), so a PIN protects the sheet.
function checkPin_(pin) {
  var p = String(getSettings().pin || '');
  if (p && String(pin || '') !== p) throw new Error('PIN_REQUIRED');
}
function phoneSeen_() { CacheService.getScriptCache().put('PS_PHONE_SEEN', String(Date.now()), 21600); }
function phoneInfo(pin) {
  checkPin_(pin);
  phoneSeen_();
  var ss = ss_(); var st = getSettings();
  return { name: ss.getName(), sheet: st.sheet || '' };
}
function getSettings() {
  var p = PropertiesService.getScriptProperties().getProperty('SETTINGS');
  var d = { sheet: '', columns: '', headerRow: 1, highlight: false, color: '#c6efce', pin: '' };
  if (p) { var o = JSON.parse(p); for (var k in o) d[k] = o[k]; }
  return d;
}
function saveSettings(s) {
  editorOnly_();
  PropertiesService.getScriptProperties().setProperty('SETTINGS', JSON.stringify(s));
  return getSettings();
}
function getInfo() {
  editorOnly_();
  var ss = ss_();
  return {
    name: ss.getName(),
    url: ScriptApp.getService().getUrl(),
    phone: PHONE_URL,
    sheets: ss.getSheets().map(function (s) { return s.getName(); }).filter(function (n) { return n !== LOG_SHEET; }),
    settings: getSettings()
  };
}

/* ---------------- search ---------------- */
/**
 * q = {text: 'typed or barcode value', candidates: ['tokens', 'from', 'OCR'], source: 'photo'|'barcode'|'typed'}
 * Returns matches ranked: exact > lookalike > partial.
 */
function findPart(q) {
  checkPin_(q && q.pin);
  if (q && q.source !== 'desk') phoneSeen_();
  return findPart_(q);
}
function findPart_(q) {
  var st = getSettings();
  var ss = ss_();
  var tokens = [];
  var seen = {};
  // typed / barcode text: any length (short part numbers like "2" are allowed);
  // words read from a photo: 3+ characters, so label noise is ignored
  var t0 = norm_(q.text);
  if (t0.length >= 1) { seen[t0] = 1; tokens.push(t0); }
  // text read from inside the aim box is already limited to the part number, so short words count there
  var minLen = q.source === 'photo-box' ? 1 : 3;
  (q.candidates || []).forEach(function (t) {
    var n = norm_(t);
    if (n.length >= minLen && !seen[n]) { seen[n] = 1; tokens.push(n); }
  });
  if (!tokens.length) return { matches: [], tokens: [] };
  var exact = {}, skel = {};
  tokens.forEach(function (t) { exact[t] = t; if (t.length >= 3) skel[skel_(t)] = t; });
  var typed = norm_(q.text);

  var sheets = st.sheet ? [ss.getSheetByName(st.sheet)] : ss.getSheets();
  var cols = String(st.columns || '').split(/[,\s]+/).filter(String).map(colToIndex_);
  var hr = Number(st.headerRow) || 0;
  var out = [];

  sheets.forEach(function (sh) {
    if (!sh || sh.getName() === LOG_SHEET) return;
    var lr = sh.getLastRow(), lc = sh.getLastColumn();
    if (!lr || !lc) return;
    var vals = sh.getRange(1, 1, lr, lc).getDisplayValues();
    var head = hr ? vals[hr - 1] : [];
    for (var r = hr; r < lr; r++) {
      var row = vals[r];
      var cset = cols.length ? cols : null;
      for (var c = 0; c < lc; c++) {
        if (cset && cset.indexOf(c + 1) < 0) continue;
        var v = row[c]; if (!v) continue;
        var nv = norm_(v); if (!nv) continue;
        var kind = '', tok = '';
        if (exact[nv]) { kind = 'exact'; tok = exact[nv]; }
        else if (nv.length >= 3 && skel[skel_(nv)]) { kind = 'lookalike'; tok = skel[skel_(nv)]; }
        else if (typed.length >= 5 && nv.length >= 5 && (nv.indexOf(typed) >= 0 || typed.indexOf(nv) >= 0)) { kind = 'partial'; tok = typed; }
        if (!kind) continue;
        var prev = [];
        for (var k = 0; k < Math.min(lc, 8); k++) {
          if (row[k] === '' || k === c) continue;
          prev.push((head[k] ? head[k] + ': ' : '') + row[k]);
        }
        out.push({ sheet: sh.getName(), row: r + 1, col: c + 1, a1: a1_(r + 1, c + 1), value: v, kind: kind, token: tok,
          header: head[c] || '', preview: prev.slice(0, 6).join(' | ') });
      }
    }
  });
  var rank = { exact: 0, lookalike: 1, partial: 2 };
  out.sort(function (a, b) { return rank[a.kind] - rank[b.kind]; });
  return { matches: out.slice(0, 25), tokens: tokens.slice(0, 40) };
}

/* ---------------- phone -> laptop ---------------- */
function pushScan(m, source, pin) {
  checkPin_(pin);
  var o = { id: Date.now(), sheet: m.sheet, a1: m.a1, row: m.row, col: m.col, value: m.value, kind: m.kind,
    preview: m.preview || '', source: source || '', ts: Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'dd-MMM-yyyy HH:mm:ss') };
  CacheService.getScriptCache().put(CACHE_KEY, JSON.stringify(o), 21600);
  log_([new Date(), m.token || m.value, m.value, m.sheet, m.a1, m.kind, source || '']);
  return o;
}
function logMiss(text, source, pin) {
  checkPin_(pin);
  log_([new Date(), text, '', '', '', 'NOT FOUND', source || '']);
  // laptop panel puts this text in its search box to edit and search again
  CacheService.getScriptCache().put('PS_LAST_MISS', JSON.stringify({ id: Date.now(), text: String(text || '') }), 21600);
  return true;
}
function log_(row) {
  var ss = ss_();
  var sh = ss.getSheetByName(LOG_SHEET);
  if (!sh) {
    sh = ss.insertSheet(LOG_SHEET);
    sh.appendRow(['Scanned At', 'Scanned Text', 'Matched Value', 'Sheet', 'Cell', 'Match Type', 'Source']);
    sh.getRange(1, 1, 1, 7).setBackground('#1f487c').setFontColor('#ffffff').setFontWeight('bold');
    sh.setFrozenRows(1);
  }
  sh.appendRow(row);
}

/* ---------------- laptop sidebar ---------------- */
// Called every ~1.5 s by the sidebar. Activating here moves the cursor in the open sheet.
function poll(lastId, init) {
  editorOnly_();
  var ask = null;
  try { ask = dataCheck_(); } catch (e) {}
  var cache = CacheService.getScriptCache();
  var mm = cache.get('PS_LAST_MISS'); var miss = mm ? JSON.parse(mm) : null;
  var s = cache.get(CACHE_KEY);
  if (!s) return { id: lastId, isNew: false, scan: null, ask: ask, miss: miss };
  var o = JSON.parse(s);
  if (init || o.id <= lastId) return { id: o.id, isNew: false, scan: o, ask: ask, miss: miss };
  goTo(o.sheet, o.a1, o.row);
  o.isNew = true;
  return { id: o.id, isNew: true, scan: o, ask: ask, miss: miss };
}

/* ---------------- pasted data -> ask for the part number column ---------------- */
// Watches the sheet open on the laptop. When new data is pasted (header row changed, or
// 2+ rows added at once) it returns the columns so the panel can ask which one has the part number.
function dataCheck_() {
  var sh = SpreadsheetApp.getActiveSheet();
  if (!sh || sh.getName() === LOG_SHEET) return null;
  var st = getSettings();
  var hr = Number(st.headerRow) || 1;
  var lr = sh.getLastRow(), lc = sh.getLastColumn();
  var props = PropertiesService.getScriptProperties();
  var all = JSON.parse(props.getProperty('DATA_SIG') || '{}');
  var key = String(sh.getSheetId());
  var prev = all[key];
  var head = (lr >= hr && lc) ? sh.getRange(hr, 1, 1, lc).getDisplayValues()[0] : [];
  var h = head.join('|');
  if (!lr || !lc || lr <= hr) {
    // headings only, no data yet: remember them so typing the first rows by hand doesn't ask
    if (!prev || prev.r !== lr || prev.h !== h) { all[key] = { h: h, r: lr }; props.setProperty('DATA_SIG', JSON.stringify(all)); }
    return null;
  }
  var pasted = !prev || prev.h !== h || (lr - (prev.r || 0)) >= 2;
  if (prev && prev.h === h && prev.r === lr) return null;
  all[key] = { h: h, r: lr };
  props.setProperty('DATA_SIG', JSON.stringify(all));
  if (!pasted) return null;
  var sample = sh.getRange(hr + 1, 1, 1, lc).getDisplayValues()[0];
  var cols = [], suggest = '';
  for (var c = 0; c < lc; c++) {
    var letter = a1_(1, c + 1).replace(/\d+/g, '');
    cols.push({ letter: letter, name: head[c] || '', sample: sample[c] || '' });
    if (!suggest && /part|item|material|sku|code|p\/n|pn\b/i.test(head[c] || '')) suggest = letter;
  }
  if (!suggest) {
    for (var k = 0; k < cols.length; k++) {
      var v = norm_(cols[k].sample);
      if (v.length >= 5 && /[A-Z]/.test(v) && /[0-9]/.test(v)) { suggest = cols[k].letter; break; }
    }
  }
  return { sheet: sh.getName(), rows: lr - hr, cols: cols, suggest: suggest, current: st.columns || '', currentSheet: st.sheet || '' };
}
// Panel answer: search only this sheet + column from now on (blank letter = all columns).
function setPartColumn(sheetName, letter) {
  editorOnly_();
  var st = getSettings();
  st.sheet = sheetName || '';
  st.columns = letter || '';
  PropertiesService.getScriptProperties().setProperty('SETTINGS', JSON.stringify(st));
  return st;
}
function goTo(sheetName, a1, row) {
  editorOnly_();
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName(sheetName);
  if (!sh) return false;
  ss.setActiveSheet(sh);
  sh.getRange(a1).activate();
  var st = getSettings();
  if (st.highlight && row) sh.getRange(row, 1, 1, sh.getLastColumn()).setBackground(st.color || '#c6efce');
  return true;
}
/* ---------------- laptop desk page (?page=desk) ---------------- */
function tz_() { return Session.getScriptTimeZone(); }
function fmt_(d, f) { return Utilities.formatDate(d, tz_(), f || 'dd-MMM-yyyy HH:mm:ss'); }
function sessionStart_() {
  var p = PropertiesService.getScriptProperties().getProperty('SESSION_START');
  if (p) return Number(p);
  var d = new Date(); d.setHours(0, 0, 0, 0); return d.getTime(); // default: today's scans
}
// Scan Log rows of this session (row index > afterRow), with the matched row's details.
function sessionScans_(afterRow) {
  var ss = ss_(); var log = ss.getSheetByName(LOG_SHEET);
  if (!log || log.getLastRow() < 2) return [];
  var start = sessionStart_(); var st = getSettings(); var hr = Number(st.headerRow) || 1;
  var from = Math.max(2, (afterRow || 0) + 1); var lr = log.getLastRow();
  if (from > lr) return [];
  var vals = log.getRange(from, 1, lr - from + 1, 7).getValues();
  var heads = {}, rows = {}, out = [];
  vals.forEach(function (v, i) {
    var t = v[0] instanceof Date ? v[0].getTime() : 0;
    if (!t || t < start) return;
    var o = { i: from + i, time: t, ts: fmt_(v[0]), text: String(v[1]), value: String(v[2]), sheet: String(v[3]),
      cell: String(v[4]), kind: String(v[5]), source: String(v[6]), gid: '', details: [] };
    if (o.sheet && o.cell) {
      var sh = ss.getSheetByName(o.sheet);
      if (sh) {
        o.gid = sh.getSheetId();
        var r = parseInt(o.cell.replace(/^[A-Za-z]+/, ''), 10), lc = sh.getLastColumn();
        if (!heads[o.sheet]) heads[o.sheet] = hr ? sh.getRange(hr, 1, 1, lc).getDisplayValues()[0] : [];
        var key = o.sheet + '!' + r;
        if (!rows[key] && r >= 1) rows[key] = sh.getRange(r, 1, 1, lc).getDisplayValues()[0];
        var h = heads[o.sheet];
        o.details = (rows[key] || []).map(function (x, k) { return { h: h[k] || a1_(1, k + 1).replace(/\d+/g, ''), v: x }; });
      }
    }
    out.push(o);
  });
  return out;
}
function deskInfo(pin) {
  checkPin_(pin);
  var ss = ss_();
  return { name: ss.getName(), sheetUrl: ss.getUrl(), phoneUrl: PHONE_URL,
    session: fmt_(new Date(sessionStart_()), 'dd-MMM-yyyy HH:mm') };
}
function deskPoll(pin, afterRow) {
  checkPin_(pin);
  var seen = Number(CacheService.getScriptCache().get('PS_PHONE_SEEN') || 0);
  return { scans: sessionScans_(afterRow), phoneSeen: seen, now: Date.now() };
}
function deskFind(pin, text) {
  checkPin_(pin);
  return findPart_({ text: text, candidates: [], source: 'desk' });
}
function deskPush(pin, m) { return pushScan(m, 'desk', pin); }
function newSession(pin) {
  checkPin_(pin);
  PropertiesService.getScriptProperties().setProperty('SESSION_START', String(Date.now()));
  return fmt_(new Date(), 'dd-MMM-yyyy HH:mm');
}

/* ---------------- Excel + PDF scan report ---------------- */
// Builds a Google Sheet report in Drive and returns its .xlsx and .pdf download links.
function makeReport(pin) {
  checkPin_(pin);
  var ss = ss_(); var st = getSettings(); var hr = Number(st.headerRow) || 1;
  var scans = sessionScans_(0);
  var found = scans.filter(function (s) { return s.kind !== 'NOT FOUND' && s.cell; });
  var missed = scans.filter(function (s) { return s.kind === 'NOT FOUND'; });

  // unique parts found (one line per cell), with times scanned
  var uniq = {}, order = [];
  found.forEach(function (s) {
    var k = s.sheet + '!' + s.cell;
    if (!uniq[k]) { uniq[k] = { s: s, n: 0, first: s.ts, last: s.ts }; order.push(k); }
    uniq[k].n++; uniq[k].last = s.ts;
  });

  // parts in the list not scanned yet (needs the part number column chosen)
  var notScanned = null, listSize = '';
  var col = String(st.columns || '').split(/[,\s]+/).filter(String)[0];
  var dataSheet = st.sheet ? ss.getSheetByName(st.sheet) : null;
  if (col && dataSheet) {
    notScanned = [];
    var c = colToIndex_(col), lr = dataSheet.getLastRow(), lc = dataSheet.getLastColumn();
    if (lr > hr) {
      var head = dataSheet.getRange(hr, 1, 1, lc).getDisplayValues()[0];
      var vals = dataSheet.getRange(hr + 1, 1, lr - hr, lc).getDisplayValues();
      var got = {}; order.forEach(function (k) { got[k] = 1; });
      var cnt = 0;
      vals.forEach(function (row, i) {
        if (!String(row[c - 1]).trim()) return; cnt++;
        var a1 = a1_(hr + 1 + i, c);
        if (!got[dataSheet.getName() + '!' + a1]) notScanned.push({ a1: a1, row: row });
      });
      listSize = cnt;
      notScanned.head = head;
    }
  }

  var now = new Date();
  var name = 'Part Scan Report ' + fmt_(now, 'dd-MMM-yyyy HHmm');
  var rep = SpreadsheetApp.create(name);
  var top = [['Report:', 'Part Number Scan Report'], ['Sheet:', ss.getName() + (st.sheet ? ' > ' + st.sheet : '')],
    ['Session:', fmt_(new Date(sessionStart_()), 'dd-MMM-yyyy HH:mm') + ' to ' + fmt_(now, 'dd-MMM-yyyy HH:mm')]];

  function sheetWith(title, idx) {
    var sh = idx === 0 ? rep.getSheets()[0].setName(title) : rep.insertSheet(title);
    sh.getRange(1, 1, 3, 2).setValues(top);
    sh.getRange(1, 1, 3, 2).setFontWeight('bold').setFontLine('underline');
    sh.getRange(5, 1).setValue(title).setFontWeight('bold').setFontSize(12);
    return sh;
  }
  function table(sh, r, data) {
    if (!data.length) return;
    var w = data[0].length;
    var rng = sh.getRange(r, 1, data.length, w);
    rng.setValues(data).setFontFamily('Calibri').setFontSize(11).setVerticalAlignment('middle')
      .setBorder(true, true, true, true, true, true, '#A6A6A6', SpreadsheetApp.BorderStyle.SOLID);
    rng.setHorizontalAlignment('center');
    sh.getRange(r, 1, 1, w).setBackground('#1F487C').setFontColor('#FFFFFF').setFontWeight('bold');
    sh.setFrozenRows(0);
  }

  // Summary
  var s1 = sheetWith('Summary', 0);
  var sum = [['Particulars', 'Count'],
    ['Total scans', scans.length],
    ['Parts found (unique)', order.length],
    ['Scans not found', missed.length]];
  if (notScanned) { sum.push(['Parts in the list', listSize]); sum.push(['Parts not yet scanned', notScanned.length]); }
  table(s1, 6, sum);
  if (!notScanned) s1.getRange(6 + sum.length + 1, 1).setValue('Note: choose the part number column in the panel to list parts not yet scanned.').setFontStyle('italic');

  // Scanned parts (row details from the sheet)
  var s2 = sheetWith('Scanned Parts', 1);
  var hdrs = []; order.forEach(function (k) { uniq[k].s.details.forEach(function (d) { if (hdrs.indexOf(d.h) < 0) hdrs.push(d.h); }); });
  var t2 = [['Sr. No.'].concat(hdrs).concat(['Sheet', 'Cell', 'Times Scanned', 'First Scan', 'Last Scan', 'Match Type'])];
  order.forEach(function (k, i) {
    var u = uniq[k], m = {}; u.s.details.forEach(function (d) { m[d.h] = d.v; });
    t2.push([i + 1].concat(hdrs.map(function (h) { return m[h] || ''; })).concat([u.s.sheet, u.s.cell, u.n, u.first, u.last, u.s.kind]));
  });
  if (t2.length === 1) t2.push(['', 'No parts scanned in this session'].concat(new Array(t2[0].length - 2).join('.').split('.')));
  table(s2, 6, t2);

  // Not found
  var s3 = sheetWith('Not Found', 2);
  var t3 = [['Sr. No.', 'Scanned Text', 'Scanned At', 'Source']];
  missed.forEach(function (s, i) { t3.push([i + 1, s.text, s.ts, s.source]); });
  if (t3.length === 1) t3.push(['', 'None', '', '']);
  table(s3, 6, t3);

  // Not yet scanned
  if (notScanned) {
    var s4 = sheetWith('Not Yet Scanned', 3);
    var t4 = [['Sr. No.'].concat(notScanned.head.map(function (h, k) { return h || a1_(1, k + 1).replace(/\d+/g, ''); })).concat(['Cell'])];
    notScanned.forEach(function (n, i) { t4.push([i + 1].concat(n.row).concat([n.a1])); });
    if (t4.length === 1) t4.push(['', 'All parts scanned'].concat(new Array(t4[0].length - 2).join('.').split('.')));
    table(s4, 6, t4);
  }
  rep.getSheets().forEach(function (sh) { sh.autoResizeColumns(1, Math.max(2, sh.getLastColumn())); });
  SpreadsheetApp.flush();
  var id = rep.getId(), base = 'https://docs.google.com/spreadsheets/d/' + id + '/export?';
  return { name: name, url: rep.getUrl(),
    xlsx: base + 'format=xlsx',
    pdf: base + 'format=pdf&size=A4&portrait=false&fitw=true&gridlines=false&printtitle=false&sheetnames=true&pagenum=CENTER',
    scans: scans.length, found: order.length, missed: missed.length, notScanned: notScanned ? notScanned.length : null };
}

function searchFromSidebar(text) {
  editorOnly_();
  var r = findPart_({ text: text, candidates: [], source: 'laptop' });
  if (r.matches.length) goTo(r.matches[0].sheet, r.matches[0].a1);
  return r;
}
