/**
 * Signal logic verifier - Google Sheets Apps Script web app.
 * The Kavach control table and the IXL relay log are read in the browser (Index.html),
 * so large .xls files are never uploaded. This file serves the page and saves results
 * and the relay naming rules into the spreadsheet this script is attached to.
 */
const SHEET_PROBLEMS = 'Problems';
const SHEET_ROUTES = 'Routes';
const SHEET_HISTORY = 'Run history';
const SHEET_NAMING = 'Naming rules';
const SHEET_MANUAL = 'Manual relays';
const SHEET_IDLE = 'Relays not operated';
const SHEET_TOCS = 'Saved TOCs';
const SHEET_TIMELINE = 'Route timeline';

function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('Signal logic verifier')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

/** Adds a menu to the spreadsheet so the app can also be opened from inside the sheet. */
function onOpen() {
  try {
    SpreadsheetApp.getUi().createMenu('Signal verifier')
      .addItem('Open verifier', 'openDialog')
      .addToUi();
  } catch (e) {
    // Running onOpen from the script editor has no spreadsheet window to add a menu to. Reload the sheet instead.
    Logger.log('onOpen only works when the spreadsheet is opened: ' + e.message);
  }
}

/** Select this function and click Run once, to grant permissions and check the setup. */
function checkSetup() {
  const ss = ss_();
  Logger.log('OK: attached to spreadsheet "' + ss.getName() + '". Now use Deploy > New deployment > Web app.');
}

function openDialog() {
  const html = HtmlService.createHtmlOutputFromFile('Index').setWidth(1200).setHeight(800);
  SpreadsheetApp.getUi().showModalDialog(html, 'Signal logic verifier');
}

function ss_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) throw new Error('This script is not attached to a Google Sheet. Open your Sheet, then use Extensions > Apps Script and paste the files there.');
  return ss;
}

function sheet_(name) {
  const ss = ss_();
  return ss.getSheetByName(name) || ss.insertSheet(name);
}

function writeTable_(name, rows) {
  const sh = sheet_(name);
  sh.clear();
  if (!rows || !rows.length) return;
  const width = Math.max.apply(null, rows.map(function (r) { return r.length; }));
  const values = rows.map(function (r) {
    const out = r.map(function (v) { return v == null ? '' : v; });
    while (out.length < width) out.push('');
    return out;
  });
  sh.getRange(1, 1, values.length, width).setValues(values);
  sh.getRange(1, 1, 1, width).setFontWeight('bold').setBackground('#4fb3e8');
  sh.setFrozenRows(1);
  sh.autoResizeColumns(1, Math.min(width, 8));
}

/** Called from the page: writes Problems and Routes, and adds one line to Run history. */
function saveResults(p) {
  if (!p || !p.problems) throw new Error('saveResults is called by the web page. Do not run it from the editor: run checkSetup instead.');
  writeTable_(SHEET_PROBLEMS, p.problems);
  writeTable_(SHEET_ROUTES, p.routes);
  if (p.timeline) writeTable_(SHEET_TIMELINE, p.timeline);
  if (p.idle) writeTable_(SHEET_IDLE, p.idle);
  if (p.blanks) writeTable_('Signal blank', p.blanks);
  const hist = sheet_(SHEET_HISTORY);
  if (hist.getLastRow() === 0) {
    hist.appendRow(['Saved at', 'Logic file', 'Event file', 'Log covers', 'Finding'].concat(p.figures.map(function (f) { return f[0]; })));
    hist.getRange(1, 1, 1, hist.getLastColumn()).setFontWeight('bold').setBackground('#4fb3e8');
    hist.setFrozenRows(1);
  }
  hist.appendRow([new Date(), (p.station ? p.station + ' · ' : '') + p.logicFile, p.eventFile, p.span, p.finding].concat(p.figures.map(function (f) { return f[1]; })));
  if (p.naming) saveNaming(p.naming);
  if (p.toc && p.manual) saveManual(p.toc, p.manual);
  return ss_().getUrl();
}

/** Naming rules are kept on a visible sheet so they can be edited per TOC. */
function loadNaming() {
  const sh = ss_().getSheetByName(SHEET_NAMING);
  if (!sh || sh.getLastRow() < 2) return null;
  const out = {};
  sh.getRange(2, 1, sh.getLastRow() - 1, 2).getValues().forEach(function (r) {
    if (r[0]) out[String(r[0])] = String(r[1]);
  });
  return out;
}

function saveNaming(obj) {
  const sh = sheet_(SHEET_NAMING);
  sh.clear();
  if (!obj) return;
  const rows = [['Rule', 'Patterns (separated by |)']].concat(Object.keys(obj).map(function (k) { return [k, obj[k]]; }));
  sh.getRange(1, 1, rows.length, 2).setValues(rows);
  sh.getRange(1, 1, 1, 2).setFontWeight('bold');
  sh.autoResizeColumns(1, 2);
}

/** Relays typed in by hand for TOC conditions the app could not match. One row per TOC + condition. */
function loadManual(toc) {
  const sh = ss_().getSheetByName(SHEET_MANUAL);
  if (!sh || sh.getLastRow() < 2) return null;
  const out = {};
  sh.getRange(2, 1, sh.getLastRow() - 1, 4).getValues().forEach(function (r) {
    if (String(r[0]) !== String(toc) || !r[1]) return;
    const w = String(r[3]).toLowerCase();
    const need = /ignore/.test(w) ? 'IGNORE' : /drop/.test(w) ? 'DROP' : 'PICKUP';
    out[String(r[1])] = need === 'IGNORE' ? { need: need } : { relay: String(r[2]).trim().toUpperCase(), need: need };
  });
  return out;
}

function saveManual(toc, obj) {
  const sh = sheet_(SHEET_MANUAL);
  let rows = sh.getLastRow() >= 2 ? sh.getRange(2, 1, sh.getLastRow() - 1, 4).getValues() : [];
  rows = rows.filter(function (r) { return r[0] && String(r[0]) !== String(toc); });
  Object.keys(obj || {}).forEach(function (k) {
    const m = obj[k];
    rows.push([toc, k, m.relay || '', m.need === 'IGNORE' ? 'Ignore (not a real condition)' : m.need === 'DROP' ? 'Dropped' : 'Picked up']);
  });
  sh.clear();
  const all = [['TOC', 'Condition', 'Relay', 'Condition met when relay is']].concat(rows);
  sh.getRange(1, 1, all.length, 4).setValues(all);
  sh.getRange(1, 1, 1, 4).setFontWeight('bold');
  sh.autoResizeColumns(1, 4);
}

/** TOCs are saved as JSON split over cells (a cell holds at most 50,000 characters). One row per TOC. */
function saveToc(name, json) {
  const sh = sheet_(SHEET_TOCS);
  if (sh.getLastRow() < 1) sh.getRange(1, 1, 1, 3).setValues([['TOC file', 'Saved', 'Data (JSON, continues in the next columns)']]).setFontWeight('bold');
  deleteToc(name);
  const parts = [];
  for (let i = 0; i < json.length; i += 40000) parts.push('~' + json.slice(i, i + 40000)); // the ~ stops Sheets reading a chunk as a number or formula
  sh.appendRow([name, new Date()].concat(parts));
}

function loadTocs() {
  const sh = ss_().getSheetByName(SHEET_TOCS);
  if (!sh || sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, sh.getLastColumn()).getValues()
    .filter(function (r) { return r[0]; })
    .map(function (r) { return { name: String(r[0]), json: r.slice(2).map(function (c) { return String(c).replace(/^~/, ''); }).join('') }; });
}

function deleteToc(name) {
  const sh = ss_().getSheetByName(SHEET_TOCS);
  if (!sh) return;
  for (let r = sh.getLastRow(); r >= 2; r--) if (String(sh.getRange(r, 1).getValue()) === String(name)) sh.deleteRow(r);
}
