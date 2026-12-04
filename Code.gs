/**
 * Dashboard de Vendas v2 — ponto de entrada do Web App.
 *
 * A planilha usada é:
 *  1. a do ID salvo na propriedade de script SPREADSHEET_ID (use setSpreadsheetId), ou
 *  2. a planilha à qual o script está vinculado (script "container-bound").
 */

var MONTHS = ['JAN', 'FEV', 'MAR', 'ABR', 'MAI', 'JUN', 'JUL', 'AGO', 'SET', 'OUT', 'NOV', 'DEZ'];
var SHEET_HIERARQUIA = 'HIERARQUIA';
var SHEET_CONFIG = 'CONFIG';
var SHEET_LEGENDA = 'LEGENDA';

function doGet() {
  return HtmlService.createTemplateFromFile('Index')
    .evaluate()
    .setTitle('Dashboard de Vendas')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/** Inclui outro arquivo HTML do projeto dentro do template. */
function include(name) {
  return HtmlService.createHtmlOutputFromFile(name).getContent();
}

/** Menu na planilha (quando o script é vinculado a ela). */
function onOpen() {
  try {
    SpreadsheetApp.getUi()
      .createMenu('Dashboard')
      .addItem('Abrir dashboard', 'openDashboardLink_')
      .addToUi();
  } catch (e) { /* sem UI (ex.: execução pelo Web App) */ }
}

function openDashboardLink_() {
  var url = ScriptApp.getService().getUrl();
  var html = url
    ? '<p style="font-family:sans-serif">Abra o dashboard: <a href="' + url + '" target="_blank">' + url + '</a></p>'
    : '<p style="font-family:sans-serif">Publique o script como Web App (Implantar &gt; Nova implantação) para gerar o link.</p>';
  SpreadsheetApp.getUi().showModalDialog(HtmlService.createHtmlOutput(html).setWidth(460).setHeight(120), 'Dashboard de Vendas');
}

/** Rode uma vez no editor para apontar o dashboard para outra planilha. */
function setSpreadsheetId(id) {
  PropertiesService.getScriptProperties().setProperty('SPREADSHEET_ID', id);
}

function ss_() {
  var id = PropertiesService.getScriptProperties().getProperty('SPREADSHEET_ID');
  if (id) return SpreadsheetApp.openById(id);
  var active = SpreadsheetApp.getActiveSpreadsheet();
  if (active) return active;
  throw new Error('Planilha não configurada. Rode setSpreadsheetId("<ID da planilha>") no editor do Apps Script.');
}

/* ---------------------------------------------------------------- permissões */

/** Usuário atual e se pode editar (lista EDITORES da aba CONFIG + dono do script). */
function currentUser_(ss) {
  var email = '';
  try { email = (Session.getActiveUser().getEmail() || '').toLowerCase(); } catch (e) { }
  var owner = '';
  try { owner = (Session.getEffectiveUser().getEmail() || '').toLowerCase(); } catch (e) { }
  var editors = readEditors_(ss);
  var canEdit = !!email && (email === owner || editors.indexOf(email) >= 0);
  if (!email && editors.length === 0) canEdit = true; // sem lista e sem e-mail: não bloqueia
  return { email: email, canEdit: canEdit };
}

function readEditors_(ss) {
  var sh = ss.getSheetByName(SHEET_CONFIG);
  if (!sh || sh.getLastRow() < 1) return [];
  var values = sh.getRange(1, 1, sh.getLastRow(), Math.max(1, sh.getLastColumn())).getValues();
  var col = -1, out = [];
  for (var r = 0; r < values.length; r++) {
    for (var c = 0; c < values[r].length; c++) {
      if (col < 0 && norm_(values[r][c]) === 'EDITORES') { col = c; break; }
    }
    if (col >= 0 && r > 0) {
      var v = String(values[r][col] || '').trim().toLowerCase();
      if (v.indexOf('@') > 0) out.push(v);
    }
  }
  return out;
}

function assertEditor_(ss) {
  var u = currentUser_(ss);
  if (!u.canEdit) throw new Error('Você não tem permissão para editar. Peça para incluir seu e-mail em CONFIG › EDITORES.');
  return u;
}

/* ---------------------------------------------------------------- utilidades */

/** Maiúsculas, sem acento e só letras/números — para comparar cabeçalhos e rótulos. */
function norm_(v) {
  return String(v == null ? '' : v)
    .normalize('NFD').replace(/[̀-ͯ]/g, '')
    .toUpperCase().replace(/[^A-Z0-9%]/g, '');
}

function digest_(obj) {
  var bytes = Utilities.computeDigest(Utilities.DigestAlgorithm.MD5, JSON.stringify(obj), Utilities.Charset.UTF_8);
  return bytes.map(function (b) { return ('0' + (b & 0xff).toString(16)).slice(-2); }).join('').slice(0, 16);
}

function cellValue_(v) {
  if (v instanceof Date) return Utilities.formatDate(v, Session.getScriptTimeZone(), 'yyyy-MM-dd');
  if (typeof v === 'string') return v.trim();
  return v;
}

function withLock_(fn) {
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try { return fn(); } finally { lock.releaseLock(); }
}
