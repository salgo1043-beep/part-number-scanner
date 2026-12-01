/**
 * Part Number Scanner - Google Apps Script (bound to the Google Sheet)
 * Phone  : web app (doGet -> Scanner.html) scans a label / barcode / typed number,
 *          matches it against the sheet and pushes the hit.
 * Laptop : sidebar (Sidebar.html) polls for new scans and moves the cursor to that cell.
 * DPNC Global LLP - built 01-Dec-2026
 */

var LOG_SHEET = 'Scan Log';
var CACHE_KEY = 'PS_LAST_SCAN';

/* ---------------- menu / entry points ---------------- */
function onOpen() {
  SpreadsheetApp.getUi().createMenu('Part Scanner')
    .addItem('Open scanner panel', 'showSidebar')
    .addToUi();
}

function showSidebar() {
  PropertiesService.getScriptProperties().setProperty('SSID', SpreadsheetApp.getActive().getId());
  var html = HtmlService.createHtmlOutputFromFile('Sidebar').setTitle('Part Scanner');
  SpreadsheetApp.getUi().showSidebar(html);
}

function doGet() {
  return HtmlService.createHtmlOutputFromFile('Scanner')
    .setTitle('Part Scanner')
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
function editorOnly_() {
  var e = Session.getActiveUser().getEmail();
  if (!e) throw new Error('Not allowed from the phone page');
  var ss = ss_();
  var ok = ss.getEditors().some(function (u) { return u.getEmail() === e; }) || (ss.getOwner() && ss.getOwner().getEmail() === e);
  if (!ok) throw new Error('Not allowed');
}
// Phone page runs without Google sign-in ("Anyone" access), so a PIN protects the sheet.
function checkPin_(pin) {
  var p = String(getSettings().pin || '');
  if (p && String(pin || '') !== p) throw new Error('PIN_REQUIRED');
}
function phoneInfo(pin) {
  checkPin_(pin);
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
  return findPart_(q);
}
function findPart_(q) {
  var st = getSettings();
  var ss = ss_();
  var tokens = [];
  var seen = {};
  [q.text].concat(q.candidates || []).forEach(function (t) {
    var n = norm_(t);
    if (n.length >= 3 && !seen[n]) { seen[n] = 1; tokens.push(n); }
  });
  if (!tokens.length) return { matches: [], tokens: [] };
  var exact = {}, skel = {};
  tokens.forEach(function (t) { exact[t] = t; skel[skel_(t)] = t; });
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
        var nv = norm_(v); if (nv.length < 3) continue;
        var kind = '', tok = '';
        if (exact[nv]) { kind = 'exact'; tok = exact[nv]; }
        else if (skel[skel_(nv)]) { kind = 'lookalike'; tok = skel[skel_(nv)]; }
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
  var s = CacheService.getScriptCache().get(CACHE_KEY);
  if (!s) return null;
  var o = JSON.parse(s);
  if (init || o.id <= lastId) return { id: o.id, isNew: false, scan: o };
  goTo(o.sheet, o.a1, o.row);
  o.isNew = true;
  return { id: o.id, isNew: true, scan: o };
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
function searchFromSidebar(text) {
  editorOnly_();
  var r = findPart_({ text: text, candidates: [], source: 'laptop' });
  if (r.matches.length) goTo(r.matches[0].sheet, r.matches[0].a1);
  return r;
}
