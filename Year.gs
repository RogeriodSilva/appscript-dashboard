/**
 * Virada de ano: pasta de backup (definida na Configuração) e reset das abas JAN…DEZ.
 *
 * O reset sempre cria antes uma cópia completa da planilha na pasta de backup; se a cópia
 * falhar, nada é apagado. Depois limpa as vendas de cada aba de mês, mantendo cabeçalho,
 * fórmulas (RECORRENTE, SAASTIZADO, =TODAY()…), validações, Subtotais e Meta.
 * A pasta e o último backup ficam nas propriedades do script.
 */

var PROP_BACKUP_ID = 'BACKUP_FOLDER_ID';
var PROP_BACKUP_NAME = 'BACKUP_FOLDER_NAME';
var PROP_BACKUP_LAST = 'BACKUP_LAST';

/** Pasta configurada e último backup (sem chamar o Drive: lê só as propriedades). */
function backupInfo_() {
  var p = PropertiesService.getScriptProperties();
  var id = p.getProperty(PROP_BACKUP_ID);
  var last = null;
  try { last = JSON.parse(p.getProperty(PROP_BACKUP_LAST) || 'null'); } catch (e) { }
  return {
    id: id || '',
    name: id ? (p.getProperty(PROP_BACKUP_NAME) || '') : '',
    url: id ? 'https://drive.google.com/drive/folders/' + id : '',
    last: last
  };
}

/** Aceita o link da pasta (…/folders/<id>, …?id=<id>) ou só o ID. */
function parseFolderId_(input) {
  var s = String(input || '').trim();
  var m = s.match(/\/folders\/([A-Za-z0-9_-]{10,})/) || s.match(/[?&]id=([A-Za-z0-9_-]{10,})/) || s.match(/^([A-Za-z0-9_-]{10,})$/);
  return m ? m[1] : '';
}

/** Conta com que o script roda (a de quem publicou): é ela que precisa ter acesso à pasta. */
function runAs_() { try { return Session.getEffectiveUser().getEmail() || ''; } catch (e) { return ''; } }

/**
 * Erro do Drive com a causa real. Escopo não autorizado (comum logo depois de um clasp push que
 * adicionou o Drive) é diferente de pasta inexistente / sem acesso — atenção: a mensagem do Google
 * para "sem acesso" também fala em "permission", por isso o teste olha só frases de escopo.
 */
function driveError_(e, fallback) {
  var msg = String((e && e.message) || e || '');
  var who = runAs_();
  if (/auth\/drive|Permiss(õ|o)es necess|Required permissions|n(ã|a)o tem permiss(ã|a)o para chamar|do not have permission to call/i.test(msg)) {
    return new Error('Falta autorizar o acesso ao Google Drive. Quem publicou o dashboard precisa abrir o editor do Apps Script, rodar uma função (ex.: getData no Data.gs) e aceitar as permissões. Detalhe: ' + msg);
  }
  return new Error(fallback + (who ? ' O dashboard está rodando com a conta ' + who + ': a pasta precisa ser dela ou estar compartilhada com ela como editor.' : '') + (msg ? ' Detalhe: ' + msg : ''));
}

/**
 * Diagnóstico para rodar no editor do Apps Script (menu de funções → diagnosticoPastaBackup).
 * Usa o último link colado na Configuração e mostra no log o que deu certo e o que falhou.
 */
function diagnosticoPastaBackup() {
  var p = PropertiesService.getScriptProperties();
  var input = p.getProperty('BACKUP_LAST_TRY') || p.getProperty(PROP_BACKUP_ID) || '';
  var log = function (s) { console.log(s); };
  log('Conta que roda o script: ' + (runAs_() || '(não consegui ler)'));
  log('Último link colado: ' + (input || '(nenhum)'));
  var id = parseFolderId_(input);
  log('ID extraído: ' + (id || '(nenhum — o link não tem /folders/<id>)'));
  try { log('Acesso ao Drive: OK (Meu Drive = "' + DriveApp.getRootFolder().getName() + '")'); }
  catch (e) { log('Acesso ao Drive FALHOU: ' + e.message); }
  if (!id) return;
  try {
    var f = DriveApp.getFolderById(id);
    log('Pasta encontrada: "' + f.getName() + '" (dono: ' + (function () { try { return f.getOwner() ? f.getOwner().getEmail() : 'drive compartilhado'; } catch (x) { return '?'; } })() + ')');
  } catch (e) {
    log('Não abriu como pasta: ' + e.message);
    try { var file = DriveApp.getFileById(id); log('Esse ID é de um ARQUIVO ("' + file.getName() + '"), não de uma pasta. Cole o link da pasta.'); }
    catch (x) { log('Também não é um arquivo acessível: ' + x.message); }
  }
}

/** Define a pasta de backup. Confere se a pasta existe e se quem publicou o script tem acesso. */
function saveBackupFolder(input) {
  var ss = ss_();
  assertEditor_(ss);
  var id = parseFolderId_(input);
  if (!id) throw new Error('Cole o link da pasta do Google Drive (ou o ID dela).');
  PropertiesService.getScriptProperties().setProperty('BACKUP_LAST_TRY', String(input).trim()); // para o diagnosticoPastaBackup
  var folder;
  try { folder = DriveApp.getFolderById(id); folder.getName(); }
  catch (e) { throw driveError_(e, 'Não consegui abrir essa pasta. Confira o link e se ela está compartilhada com a conta que publicou o dashboard.'); }
  var p = PropertiesService.getScriptProperties();
  p.setProperty(PROP_BACKUP_ID, id);
  p.setProperty(PROP_BACKUP_NAME, folder.getName());
  return backupInfo_();
}

/**
 * Reseta o ano. req = { year: '2026', clearMeta: bool }
 * `year` precisa ser o ano atual: é a confirmação de que a pessoa sabe o que está fazendo.
 */
function resetYear(req) {
  var ss = ss_();
  var user = assertEditor_(ss);
  req = req || {};
  var tz = Session.getScriptTimeZone();
  var now = new Date();
  var year = Utilities.formatDate(now, tz, 'yyyy');
  if (String(req.year || '').trim() !== year) throw new Error('Para confirmar, digite o ano atual: ' + year + '.');
  var info = backupInfo_();
  if (!info.id) throw new Error('Defina a pasta de backup antes de resetar o ano.');

  return withLock_(function () {
    // 1) backup: cópia completa da planilha na pasta (se falhar, nada é apagado)
    var folder;
    try { folder = DriveApp.getFolderById(info.id); }
    catch (e) { throw driveError_(e, 'Não consegui abrir a pasta de backup. Nada foi apagado. Confira a pasta na Configuração.'); }
    SpreadsheetApp.flush();
    var name = ss.getName() + ' — backup ' + year + ' (' + Utilities.formatDate(now, tz, 'yyyy-MM-dd HH:mm') + ')';
    var copy;
    try { copy = DriveApp.getFileById(ss.getId()).makeCopy(name, folder); }
    catch (e) { throw new Error('Não foi possível criar o backup (' + e.message + '). Nada foi apagado.'); }
    var backup = { name: name, url: copy.getUrl(), at: Utilities.formatDate(now, tz, "yyyy-MM-dd'T'HH:mm"), by: user.email };
    try { registerArchive_(year, copy, user.email); } catch (e) { } // o backup vira o ano para comparar

    // 2) limpeza das abas de mês
    var cleared = 0, months = [];
    MONTHS.forEach(function (m) {
      var sh = ss.getSheetByName(m);
      if (!sh) return;
      cleared += clearMonth_(sh, !!req.clearMeta);
      months.push(m);
    });
    SpreadsheetApp.flush();
    PropertiesService.getScriptProperties().setProperty(PROP_BACKUP_LAST, JSON.stringify(backup));

    return {
      backup: backup,
      cleared: cleared,
      backupInfo: backupInfo_(),
      archives: archiveList_(true),
      months: months.map(function (m) { return monthResult_(m, ss.getSheetByName(m)); })
    };
  });
}

/**
 * Apaga as vendas de uma aba de mês e devolve quantas havia.
 * Mantém fórmulas e tudo que não é coluna de venda; tira as marcações de cor de PROPOSTA/OPORTUNIDADE.
 */
function clearMonth_(sh, clearMeta) {
  var lastRow = sh.getLastRow();
  if (lastRow < 2) return 0;
  var lastCol = Math.max(sh.getLastColumn(), COLS.length);
  var values = sh.getRange(1, 1, lastRow, lastCol).getValues();
  var map = headerMap_(values[0]);
  var width = 0;
  Object.keys(map).forEach(function (k) { width = Math.max(width, map[k] + 1); });
  var last = dataEnd_(values).end; // última linha (1-based) da área de vendas
  var count = 0;
  if (last >= 2 && width > 0) {
    var n = last - 1;
    var block = sh.getRange(2, 1, n, width);
    var cur = block.getValues(), formulas = block.getFormulas();
    var grid = cur.map(function (line, i) { return line.map(function (v, c) { return formulas[i][c] || v; }); });
    for (var i = 0; i < n; i++) {
      if (!isEmptyRow_(rowVals_(values[i + 1], map))) count++;
      COLS.forEach(function (col) {
        var c = map[col.key];
        if (c != null && !formulas[i][c]) grid[i][c] = '';
      });
    }
    block.setValues(grid);
    ['proposta', 'oportunidade'].forEach(function (k) {
      if (map[k] != null) sh.getRange(2, map[k] + 1, n, 1).setBackground(null).setFontWeight('normal');
    });
  }
  if (clearMeta) {
    var meta = readMonth_(sh).metaCell;
    if (meta && !sh.getRange(meta).getFormula()) sh.getRange(meta).setValue(0);
  }
  return count;
}
