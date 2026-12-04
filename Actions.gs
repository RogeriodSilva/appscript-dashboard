/**
 * Gravações feitas pelo dashboard. Cada uma devolve somente o bloco que mudou
 * (o mês ou a hierarquia) com a nova versão, para o navegador atualizar só aquela parte.
 */

/* ---------------------------------------------------------------- meta */

function saveMeta(month, value) {
  var ss = ss_();
  assertEditor_(ss);
  if (MONTHS.indexOf(month) < 0) throw new Error('Mês inválido: ' + month);
  var num = Number(value);
  if (!isFinite(num) || num < 0) throw new Error('Informe um valor de meta válido.');
  return withLock_(function () {
    var sh = ss.getSheetByName(month);
    if (!sh) throw new Error('A aba ' + month + ' não existe.');
    var current = readMonth_(sh);
    if (!current.metaCell) throw new Error('Não encontrei a célula "Meta" na aba ' + month + '.');
    sh.getRange(current.metaCell).setValue(num);
    SpreadsheetApp.flush();
    return monthResult_(month, sh);
  });
}

function monthResult_(month, sh) {
  var payload = readMonth_(sh);
  return { month: month, payload: payload, version: digest_(payload) };
}

/* ---------------------------------------------------------------- marcações */

/**
 * Pinta (ou limpa) só a célula PROPOSTA ou OPORTUNIDADE de uma venda.
 * req = { month, row, field: 'proposta'|'oportunidade', color: '#hex'|null, bold: bool,
 *         expect: { proposta, oportunidade, razao } }
 * Se a linha não tiver mais a mesma venda, nada é gravado e volta { conflict: true }.
 */
function setMark(req) {
  var ss = ss_();
  assertEditor_(ss);
  if (MONTHS.indexOf(req.month) < 0) throw new Error('Mês inválido.');
  if (req.field !== 'proposta' && req.field !== 'oportunidade') throw new Error('Campo inválido.');
  return withLock_(function () {
    var sh = ss.getSheetByName(req.month);
    if (!sh) throw new Error('A aba ' + req.month + ' não existe.');
    var lastCol = Math.max(sh.getLastColumn(), COLS.length);
    var header = sh.getRange(1, 1, 1, lastCol).getValues()[0];
    var map = headerMap_(header);
    var row = Number(req.row);
    if (!(row >= 2) || row > sh.getLastRow() || map[req.field] == null) {
      return { conflict: true, message: 'A venda não está mais nessa linha da planilha.' };
    }
    var line = sh.getRange(row, 1, 1, lastCol).getValues()[0];
    var same = ['proposta', 'oportunidade', 'razao'].every(function (k) {
      if (map[k] == null) return true;
      return String(cellValue_(line[map[k]]) == null ? '' : cellValue_(line[map[k]])) === String(req.expect[k] == null ? '' : req.expect[k]);
    });
    if (!same) {
      return { conflict: true, message: 'Essa venda foi alterada na planilha por outra pessoa. Clique em "Atualizar dados" e tente de novo.' };
    }
    var cell = sh.getRange(row, map[req.field] + 1);
    if (req.color) {
      cell.setBackground(req.color).setFontWeight(req.bold === false ? 'normal' : 'bold');
    } else {
      cell.setBackground(null).setFontWeight('normal');
    }
    SpreadsheetApp.flush();
    return monthResult_(req.month, sh);
  });
}

/* ---------------------------------------------------------------- edição de venda */

/** Colunas calculadas pela planilha: nunca são gravadas pelo dashboard. */
var COMPUTED_KEYS = ['saastizado', 'recorrente'];
/** Colunas de data que podem ter =TODAY() no modelo: um valor digitado substitui a fórmula. */
var DATE_FORMULA_OK = ['competencia', 'dataChegada', 'dataUpload'];

/**
 * Grava as colunas alteradas de uma venda.
 * req = { month, row, changes: { key: valor }, expect: { key: valor original } }
 * Antes de gravar confere se PROPOSTA, OPORTUNIDADE, RAZÃO SOCIAL e os campos alterados
 * ainda têm os valores que o navegador viu; se não, nada é gravado e volta { conflict: true }.
 */
function updateRow(req) {
  var ss = ss_();
  assertEditor_(ss);
  if (MONTHS.indexOf(req.month) < 0) throw new Error('Mês inválido.');
  var changes = req.changes || {};
  var keys = Object.keys(changes);
  if (!keys.length) throw new Error('Nenhuma alteração para salvar.');
  return withLock_(function () {
    var sh = ss.getSheetByName(req.month);
    if (!sh) throw new Error('A aba ' + req.month + ' não existe.');
    var lastCol = Math.max(sh.getLastColumn(), COLS.length);
    var map = headerMap_(sh.getRange(1, 1, 1, lastCol).getValues()[0]);
    var row = Number(req.row);
    if (!(row >= 2) || row > sh.getLastRow()) return { conflict: true, message: 'A venda não está mais nessa linha da planilha.' };

    var range = sh.getRange(row, 1, 1, lastCol);
    var line = range.getValues()[0], formulas = range.getFormulas()[0];
    var same = function (k) {
      if (map[k] == null || !(k in (req.expect || {}))) return true;
      var col = COLS[colIndex_(k)], cur = cellValue_(line[map[k]]), exp = req.expect[k];
      if (col.type === 'num') return Math.abs(toNum_(cur) - toNum_(exp)) < 0.005;
      return String(cur == null ? '' : cur) === String(exp == null ? '' : exp);
    };
    var check = ['proposta', 'oportunidade', 'razao'].concat(keys);
    for (var i = 0; i < check.length; i++) {
      if (!same(check[i])) {
        return { conflict: true, message: 'Essa venda foi alterada na planilha por outra pessoa. Clique em "Atualizar dados" e tente de novo.' };
      }
    }

    var skipped = [];
    keys.forEach(function (k) {
      var idx = colIndex_(k);
      if (idx == null || map[k] == null) return;
      var col = COLS[idx], c = map[k];
      if (COMPUTED_KEYS.indexOf(k) >= 0 || (formulas[c] && DATE_FORMULA_OK.indexOf(k) < 0)) { skipped.push(col.label); return; }
      sh.getRange(row, c + 1).setValue(toCell_(changes[k], col.type));
    });
    SpreadsheetApp.flush();
    var res = monthResult_(req.month, sh);
    res.skipped = skipped;
    return res;
  });
}

/** Converte o valor vindo do formulário para o tipo da coluna. */
function toCell_(v, type) {
  if (v == null || v === '') return '';
  if (type === 'num') return toNum_(v);
  if (type === 'date') {
    var m = String(v).match(/^(\d{4})-(\d{2})-(\d{2})$/);
    if (!m) throw new Error('Data inválida: ' + v);
    return new Date(+m[1], +m[2] - 1, +m[3]);
  }
  return String(v).trim();
}

/* ---------------------------------------------------------------- hierarquia */

/**
 * op = { action: 'add'|'edit'|'remove', level: 'gesn'|'gsn'|'esn',
 *        name, email, parent, oldName, version }
 * Renomear alguém atualiza o "Representante" dos subordinados na aba HIERARQUIA,
 * mas não mexe nas abas de mês: as vendas já lançadas mantêm o nome antigo.
 */
function saveHierarchy(op) {
  var ss = ss_();
  assertEditor_(ss);
  return withLock_(function () {
    var h = readHierarchy_(ss);
    if (op.version && op.version !== digest_(h)) {
      throw new Error('A hierarquia foi alterada por outra pessoa. Clique em "Atualizar dados" e tente de novo.');
    }
    var lvl = op.level;
    if (['gesn', 'gsn', 'esn'].indexOf(lvl) < 0) throw new Error('Nível inválido.');
    var list = h[lvl];
    var name = String(op.name || '').trim().toUpperCase();
    var email = String(op.email || '').trim().toLowerCase();
    var parent = String(op.parent || '').trim();
    var parentLvl = lvl === 'esn' ? 'gsn' : lvl === 'gsn' ? 'gesn' : null;
    var childLvl = lvl === 'gesn' ? 'gsn' : lvl === 'gsn' ? 'esn' : null;
    var idxOf = function (arr, n) { for (var i = 0; i < arr.length; i++) if (arr[i].name === n) return i; return -1; };

    if (op.action !== 'remove') {
      if (!name) throw new Error('Informe o nome.');
      if (email && !/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(email)) throw new Error('E-mail inválido.');
      if (parentLvl && idxOf(h[parentLvl], parent) < 0) throw new Error('Selecione o superior.');
    }

    if (op.action === 'add') {
      if (idxOf(list, name) >= 0) throw new Error(name + ' já está cadastrado como ' + lvl.toUpperCase() + '.');
      // insere logo após o último irmão do mesmo superior, para manter a aba agrupada
      var pos = list.length;
      for (var i = list.length - 1; i >= 0; i--) if (list[i].parent === parent) { pos = i + 1; break; }
      list.splice(pos, 0, { name: name, email: email, parent: parentLvl ? parent : '' });
    } else if (op.action === 'edit') {
      var at = idxOf(list, op.oldName);
      if (at < 0) throw new Error(op.oldName + ' não foi encontrado.');
      if (name !== op.oldName && idxOf(list, name) >= 0) throw new Error(name + ' já existe.');
      list[at] = { name: name, email: email, parent: parentLvl ? parent : '' };
      if (childLvl && name !== op.oldName) {
        h[childLvl].forEach(function (ch) { if (ch.parent === op.oldName) ch.parent = name; });
      }
    } else if (op.action === 'remove') {
      var k = idxOf(list, op.name);
      if (k < 0) throw new Error(op.name + ' não foi encontrado.');
      if (childLvl && h[childLvl].some(function (ch) { return ch.parent === op.name; })) {
        throw new Error('Mova ou remova primeiro as pessoas abaixo de ' + op.name + '.');
      }
      list.splice(k, 1);
    } else {
      throw new Error('Ação inválida.');
    }

    writeHierarchy_(ss, h);
    var fresh = readHierarchy_(ss);
    return { hierarchy: fresh, version: digest_(fresh) };
  });
}

function writeHierarchy_(ss, h) {
  var sh = ss.getSheetByName(SHEET_HIERARQUIA);
  if (!sh) {
    sh = ss.insertSheet(SHEET_HIERARQUIA);
    sh.getRange(1, 1, 1, 10).setValues([['GESN', 'Email', '', 'GSN', 'Email', 'Representante', '', 'ESN', 'Email', 'Representante']]);
  }
  var header = sh.getRange(1, 1, 1, Math.max(10, sh.getLastColumn())).getValues()[0];
  var lay = hierarchyLayout_(header);
  var maxRows = Math.max(sh.getLastRow(), h.gesn.length + 1, h.gsn.length + 1, h.esn.length + 1);
  var write = function (L, list, withParent) {
    var width = withParent ? 3 : 2;
    var rows = [];
    for (var i = 0; i < maxRows - 1; i++) {
      var p = list[i];
      rows.push(p ? (withParent ? [p.name, p.email, p.parent] : [p.name, p.email]) : (withParent ? ['', '', ''] : ['', '']));
    }
    if (rows.length) sh.getRange(2, L.name + 1, rows.length, width).setValues(rows);
  };
  write(lay.gesn, h.gesn, false);
  write(lay.gsn, h.gsn, true);
  write(lay.esn, h.esn, true);
  SpreadsheetApp.flush();
}

/* ---------------------------------------------------------------- nova venda e importação */

var MAX_ADD_ROWS = 500;

/**
 * Inclui vendas no fim das abas de mês (cadastro manual e importação por planilha).
 * req = { rows: [{ month: 'JAN', values: { key: valor } }] }
 *
 * Em cada aba, usa primeiro as linhas de modelo vazias que ficam antes de "Subtotais".
 * Se faltar linha, insere novas dentro da área de dados (assim as somas dos Subtotais
 * passam a incluir as novas linhas) copiando formatação, validação e fórmulas da última linha:
 * RECORRENTE e SAASTIZADO continuam calculados pela planilha.
 * Nada é gravado se algum item for inválido.
 */
function addRows(req) {
  var ss = ss_();
  assertEditor_(ss);
  var items = (req && req.rows) || [];
  if (!items.length) throw new Error('Nenhuma venda para incluir.');
  if (items.length > MAX_ADD_ROWS) throw new Error('Inclua no máximo ' + MAX_ADD_ROWS + ' vendas por vez.');

  var byMonth = {}, order = [];
  items.forEach(function (it, i) {
    var label = items.length > 1 ? 'Linha ' + (i + 1) + ': ' : '';
    if (!it || MONTHS.indexOf(it.month) < 0) throw new Error(label + 'informe o mês (JAN a DEZ).');
    var values = it.values || {};
    var clean = {};
    COLS.forEach(function (c) {
      if (COMPUTED_KEYS.indexOf(c.key) >= 0) return;
      var v = values[c.key];
      if (v == null || v === '') return;
      try { clean[c.key] = toCell_(v, c.type); } catch (e) { throw new Error(label + c.label + ': ' + e.message); }
      if (c.type === 'num' && !isFinite(clean[c.key])) throw new Error(label + c.label + ' inválido.');
    });
    if (!clean.proposta && !clean.oportunidade && !clean.razao) {
      throw new Error(label + 'preencha pelo menos PROPOSTA, OPORTUNIDADE ou RAZÃO SOCIAL.');
    }
    if (!byMonth[it.month]) { byMonth[it.month] = []; order.push(it.month); }
    byMonth[it.month].push(clean);
  });
  order.forEach(function (m) { if (!ss.getSheetByName(m)) throw new Error('A aba ' + m + ' não existe.'); });

  return withLock_(function () {
    var out = { added: 0, rows: {}, months: [] };
    order.forEach(function (m) {
      var at = appendToMonth_(ss.getSheetByName(m), byMonth[m]);
      out.rows[m] = at;
      out.added += at.length;
    });
    SpreadsheetApp.flush();
    order.forEach(function (m) { out.months.push(monthResult_(m, ss.getSheetByName(m))); });
    return out;
  });
}

/** Linha da planilha convertida para os valores de COLS (mesma regra de leitura). */
function rowVals_(line, map) {
  return COLS.map(function (col) {
    var i = map[col.key];
    var v = i == null ? '' : cellValue_(line[i]);
    if (col.type === 'num') return v === '' || v == null ? 0 : (typeof v === 'number' ? v : toNum_(v));
    return v;
  });
}

/** Índice (0-based) da primeira linha depois dos dados: "Subtotais" na coluna A ou o rótulo "Meta". */
function dataEnd_(values) {
  for (var r = 1; r < values.length; r++) {
    if (norm_(values[r][0]).indexOf('SUBTOTA') === 0) return { end: r, footer: true };
    for (var c = 0; c < values[r].length; c++) if (norm_(values[r][c]) === 'META') return { end: r, footer: true };
  }
  return { end: values.length, footer: false };
}

/** Grava as vendas no fim da aba e devolve os números das linhas usadas. */
function appendToMonth_(sh, list) {
  var lastCol = Math.max(sh.getLastColumn(), COLS.length);
  var values = sh.getRange(1, 1, Math.max(1, sh.getLastRow()), lastCol).getValues();
  var map = headerMap_(values[0]);
  var width = 0;
  Object.keys(map).forEach(function (k) { width = Math.max(width, map[k] + 1); });
  var info = dataEnd_(values);
  var last = info.end; // última linha (1-based) da área de dados; 1 = só cabeçalho

  // linhas de modelo vazias no fim da área de dados
  var start = last + 1;
  while (start - 1 >= 2 && isEmptyRow_(rowVals_(values[start - 2], map))) start--;
  var free = last - start + 1;
  var need = list.length - free;

  if (need > 0) {
    if (info.footer && last >= 2) {
      // insere dentro da área (antes da última linha) e devolve a última linha ao lugar,
      // para as fórmulas de Subtotais se expandirem e a ordem das vendas ser mantida
      sh.insertRowsBefore(last, need);
      sh.getRange(last + need, 1, 1, width).copyTo(sh.getRange(last, 1, 1, width));
      sh.getRange(last, 1, 1, width).copyTo(sh.getRange(last + 1, 1, need, width));
    } else if (info.footer) {
      sh.insertRowsAfter(1, need);
    } else if (last >= 2) {
      sh.getRange(last, 1, 1, width).copyTo(sh.getRange(last + 1, 1, need, width));
    }
  }

  var n = list.length;
  var block = sh.getRange(start, 1, n, width);
  var cur = block.getValues(), formulas = block.getFormulas();
  // fórmulas da linha (copiadas do modelo) são mantidas; o resto recebe o valor novo ou fica vazio
  var grid = cur.map(function (line, i) { return line.map(function (v, c) { return formulas[i][c] || v; }); });
  COLS.forEach(function (col) {
    var c = map[col.key];
    if (c == null) return;
    for (var i = 0; i < n; i++) {
      var has = col.key in list[i], f = formulas[i][c];
      if (COMPUTED_KEYS.indexOf(col.key) >= 0) continue;
      if (f && !(has && DATE_FORMULA_OK.indexOf(col.key) >= 0)) continue;
      grid[i][c] = has ? list[i][col.key] : '';
    }
  });
  block.setValues(grid);
  ['proposta', 'oportunidade'].forEach(function (k) {
    if (map[k] != null) sh.getRange(start, map[k] + 1, n, 1).setBackground(null).setFontWeight('normal');
  });
  var rows = [];
  for (var i = 0; i < n; i++) rows.push(start + i);
  return rows;
}
