/**
 * Leitura da planilha com carregamento incremental ("revalidate"):
 * cada bloco (cada mês, a hierarquia e a legenda) tem uma versão (hash do conteúdo).
 * O navegador envia as versões que já tem e recebe somente os blocos que mudaram.
 */

/** Colunas das abas de mês. A ordem aqui é a ordem dos valores em cada linha enviada ao navegador. */
var COLS = [
  { key: 'anotacoes', label: 'ANOTAÇÕES', type: 'text', aliases: ['COM'] },
  { key: 'classif', label: 'CLASSIF.', type: 'text', aliases: ['CLASSIFICACAO'] },
  { key: 'chamado', label: 'CHAMADO NEW NAMES', type: 'text' },
  { key: 'status', label: 'STATUS PROPOSTA', type: 'text' },
  { key: 'proposta', label: 'PROPOSTA', type: 'text' },
  { key: 'oportunidade', label: 'OPORTUNIDADE', type: 'text' },
  { key: 'opCrm', label: 'OP TOTVS CRM', type: 'text' },
  { key: 'codCliente', label: 'CÓD. CLIENTE', type: 'text' },
  { key: 'razao', label: 'RAZÃO SOCIAL', type: 'text' },
  { key: 'esn', label: 'ESN', type: 'text' },
  { key: 'gsn', label: 'GSN', type: 'text' },
  { key: 'arquiteto', label: 'ARQUITETO', type: 'text' },
  { key: 'segmento', label: 'SEGMENTO', type: 'text' },
  { key: 'produto', label: 'DESC. DO PRODUTO', type: 'text' },
  { key: 'cdu', label: 'CDU', type: 'num' },
  { key: 'sms', label: 'SMS', type: 'num' },
  { key: 'saas', label: 'SAAS', type: 'num' },
  { key: 'cloud', label: 'CLOUD', type: 'num' },
  { key: 'servRec', label: 'SERV.RECORRENTE', type: 'num' },
  { key: 'saastizado', label: 'SAASTIZADO', type: 'num' },
  { key: 'recorrente', label: 'RECORRENTE', type: 'num' },
  { key: 'servico', label: 'SERVIÇO', type: 'num', aliases: ['SERVICOS'] },
  { key: 'competencia', label: 'COMPETÊNCIA', type: 'date' },
  { key: 'carCupDesc', label: 'CAR/CUP/DESC', type: 'text' },
  { key: 'origem', label: 'ORIGEM', type: 'text' },
  { key: 'evento', label: 'EVENTO', type: 'text' },
  { key: 'respUpload', label: 'RESPONSÁVEL UPLOAD', type: 'text' },
  { key: 'dataChegada', label: 'DATA CHEGADA', type: 'date' },
  { key: 'dataUpload', label: 'DATA UPLOAD', type: 'date' },
  { key: 'info', label: 'INFORMAÇÕES IMPORTANTES', type: 'text' }
];

/** Campos que, se todos vazios, indicam linha de modelo (sem venda). */
var KEY_FIELDS = ['status', 'proposta', 'oportunidade', 'opCrm', 'codCliente', 'razao', 'esn', 'gsn', 'cdu', 'sms', 'saas', 'cloud', 'servRec', 'servico'];

/**
 * Chamado pelo navegador. `known` = { JAN: 'hash', ..., _hier: 'hash', _legend: 'hash' }.
 * Retorna somente os blocos cujo hash mudou.
 */
function getData(known) {
  known = known || {};
  var ss = ss_();
  var out = { months: {}, versions: {}, columns: COLS.map(function (c) { return { key: c.key, label: c.label, type: c.type }; }) };

  MONTHS.forEach(function (m) {
    var sh = ss.getSheetByName(m);
    var payload = sh ? readMonth_(sh) : { missing: true, rows: [] };
    var v = digest_(payload);
    out.versions[m] = v;
    if (known[m] !== v) out.months[m] = payload;
  });

  var hier = readHierarchy_(ss);
  out.versions._hier = digest_(hier);
  if (known._hier !== out.versions._hier) out.hierarchy = hier;

  var legend = readLegend_(ss);
  out.versions._legend = digest_(legend);
  if (known._legend !== out.versions._legend) out.legend = legend;

  var lists = readLists_(ss, hier);
  out.versions._lists = digest_(lists);
  if (known._lists !== out.versions._lists) out.lists = lists;

  out.user = currentUser_(ss);
  if (out.user.canEdit) out.backup = backupInfo_(); // pasta de backup e último backup (Configuração)
  if (out.user.canEdit) out.reportLast = reportLast_(); // último envio de e-mails aos gestores
  out.archives = archiveList_(out.user.canEdit); // anos anteriores para a comparação
  out.today = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd');
  out.spreadsheetUrl = ss.getUrl();
  return out;
}

/** Mapeia índice de coluna (0-based) de cada campo a partir do cabeçalho da linha 1. */
function headerMap_(header) {
  var byNorm = {};
  header.forEach(function (h, i) { var n = norm_(h); if (n && !(n in byNorm)) byNorm[n] = i; });
  var map = {};
  COLS.forEach(function (c, pos) {
    var names = [c.label].concat(c.aliases || []);
    for (var i = 0; i < names.length; i++) {
      var n = norm_(names[i]);
      if (n in byNorm) { map[c.key] = byNorm[n]; return; }
    }
    // Cabeçalho não reconhecido (ex.: "com" no lugar de ANOTAÇÕES): usa a posição padrão do modelo.
    if (pos < header.length && !(norm_(header[pos]) in labelSet_())) map[c.key] = pos;
  });
  return map;
}

var LABEL_SET_ = null;
function labelSet_() {
  if (!LABEL_SET_) {
    LABEL_SET_ = {};
    COLS.forEach(function (c) { [c.label].concat(c.aliases || []).forEach(function (n) { LABEL_SET_[norm_(n)] = true; }); });
  }
  return LABEL_SET_;
}

/**
 * Lê uma aba de mês: linhas de venda (até "Subtotais"), Meta, Realizado e % Atingimento,
 * e a cor de fundo das células PROPOSTA / OPORTUNIDADE (marcações).
 */
function readMonth_(sh) {
  var lastRow = sh.getLastRow();
  var lastCol = Math.max(sh.getLastColumn(), COLS.length);
  if (lastRow < 1) return { rows: [], meta: null, metaCell: null, realizado: null, atingimento: null };

  var values = sh.getRange(1, 1, lastRow, lastCol).getValues();
  var map = headerMap_(values[0]);

  // Fim dos dados: linha "Subtotais" na coluna A (ou o rótulo "Meta", se não houver subtotais).
  var end = values.length;
  for (var r = 1; r < values.length; r++) {
    if (norm_(values[r][0]).indexOf('SUBTOTA') === 0) { end = r; break; }
  }
  var meta = null, metaCell = null, realizado = null, atingimento = null;
  for (r = 1; r < values.length; r++) {
    for (var c = 0; c < values[r].length - 1; c++) {
      var lab = norm_(values[r][c]);
      if (lab === 'META' && metaCell == null) {
        meta = toNum_(values[r][c + 1]);
        metaCell = sh.getRange(r + 1, c + 2).getA1Notation();
        if (r < end) end = r;
      } else if (lab === 'REALIZADO' && realizado == null) {
        realizado = toNum_(values[r][c + 1]);
      } else if (lab.indexOf('ATINGIMENTO') >= 0 && atingimento == null) {
        atingimento = typeof values[r][c + 1] === 'number' ? values[r][c + 1] : null;
      }
    }
  }

  var nData = Math.max(0, end - 1);
  var bgP = [], bgO = [], fwP = [], fwO = [];
  if (nData > 0) {
    if (map.proposta != null) {
      var rp = sh.getRange(2, map.proposta + 1, nData, 1);
      bgP = rp.getBackgrounds(); fwP = rp.getFontWeights();
    }
    if (map.oportunidade != null) {
      var ro = sh.getRange(2, map.oportunidade + 1, nData, 1);
      bgO = ro.getBackgrounds(); fwO = ro.getFontWeights();
    }
  }

  var rows = [];
  for (r = 1; r < end; r++) {
    var src = values[r];
    var vals = COLS.map(function (col) {
      var i = map[col.key];
      var v = i == null ? '' : cellValue_(src[i]);
      if (col.type === 'num') return v === '' || v == null ? 0 : (typeof v === 'number' ? v : toNum_(v));
      return v;
    });
    if (isEmptyRow_(vals)) continue;
    rows.push({
      r: r + 1,
      v: vals,
      mp: markOf_(bgP[r - 1], fwP[r - 1]),
      mo: markOf_(bgO[r - 1], fwO[r - 1])
    });
  }
  return { rows: rows, meta: meta, metaCell: metaCell, realizado: realizado, atingimento: atingimento };
}

function markOf_(bg, fw) {
  var color = bg && bg[0] ? String(bg[0]).toLowerCase() : '';
  if (!color || color === '#ffffff' || color === 'white') return null;
  return { c: color, b: fw && fw[0] === 'bold' };
}

function isEmptyRow_(vals) {
  for (var i = 0; i < KEY_FIELDS.length; i++) {
    var idx = colIndex_(KEY_FIELDS[i]);
    var v = vals[idx];
    if (typeof v === 'number' ? v !== 0 : String(v || '') !== '') return false;
  }
  return true;
}

var COL_INDEX_ = null;
function colIndex_(key) {
  if (!COL_INDEX_) { COL_INDEX_ = {}; COLS.forEach(function (c, i) { COL_INDEX_[c.key] = i; }); }
  return COL_INDEX_[key];
}

function toNum_(v) {
  if (typeof v === 'number') return v;
  if (v == null || v === '') return 0;
  var s = String(v).replace(/[R$\s]/g, '');
  if (s.indexOf(',') >= 0) s = s.replace(/\./g, '').replace(',', '.');
  var n = parseFloat(s);
  return isNaN(n) ? 0 : n;
}

/* ---------------------------------------------------------------- hierarquia */

/**
 * Aba HIERARQUIA: A:B = GESN | Email ; D:F = GSN | Email | Representante (GESN) ;
 * H:J = ESN | Email | Representante (GSN). Os blocos são localizados pelo cabeçalho.
 */
function hierarchyLayout_(header) {
  var find = function (label, from) {
    for (var i = from || 0; i < header.length; i++) if (norm_(header[i]) === label) return i;
    return -1;
  };
  var g = find('GESN'), s = find('GSN'), e = find('ESN');
  return {
    gesn: { name: g < 0 ? 0 : g, email: (g < 0 ? 0 : g) + 1, parent: -1 },
    gsn: { name: s < 0 ? 3 : s, email: (s < 0 ? 3 : s) + 1, parent: (s < 0 ? 3 : s) + 2 },
    esn: { name: e < 0 ? 7 : e, email: (e < 0 ? 7 : e) + 1, parent: (e < 0 ? 7 : e) + 2 }
  };
}

function readHierarchy_(ss) {
  var sh = ss.getSheetByName(SHEET_HIERARQUIA);
  var empty = { gesn: [], gsn: [], esn: [] };
  if (!sh || sh.getLastRow() < 1) return empty;
  var values = sh.getRange(1, 1, sh.getLastRow(), Math.max(10, sh.getLastColumn())).getValues();
  var lay = hierarchyLayout_(values[0]);
  var out = { gesn: [], gsn: [], esn: [] };
  ['gesn', 'gsn', 'esn'].forEach(function (lvl) {
    var L = lay[lvl];
    for (var r = 1; r < values.length; r++) {
      var name = String(values[r][L.name] || '').trim();
      if (!name) continue;
      out[lvl].push({
        name: name,
        email: String(values[r][L.email] || '').trim(),
        parent: L.parent >= 0 ? String(values[r][L.parent] || '').trim() : ''
      });
    }
  });
  return out;
}

/* ---------------------------------------------------------------- listas de opções */

/**
 * Opções dos campos com lista na edição de venda: colunas da aba LISTA (pelo cabeçalho),
 * ESN e GSN da HIERARQUIA e EVENTO (Sim/Não), as mesmas usadas na validação das abas de mês.
 */
var LIST_HEADERS = { CLASSIFIC: 'classif', STATUS: 'status', ARQUITETO: 'arquiteto', SEGMENTO: 'segmento', CARENCIA: 'carCupDesc', ORIGEM: 'origem', RESPONSAVEL: 'respUpload' };

function readLists_(ss, hier) {
  var out = {};
  var sh = ss.getSheetByName('LISTA');
  if (sh && sh.getLastRow() >= 1) {
    var values = sh.getRange(1, 1, sh.getLastRow(), Math.max(1, sh.getLastColumn())).getValues();
    values[0].forEach(function (h, c) {
      var n = norm_(h), key = null;
      Object.keys(LIST_HEADERS).forEach(function (p) { if (!key && n.indexOf(p) === 0) key = LIST_HEADERS[p]; });
      if (!key || out[key]) return;
      out[key] = uniq_(values.slice(1).map(function (r) { return String(r[c] == null ? '' : r[c]).trim(); }));
    });
  }
  out.esn = uniq_(hier.esn.map(function (p) { return p.name; }));
  out.gsn = uniq_(hier.gsn.map(function (p) { return p.name; }));
  out.evento = ['Sim', 'Não'];
  return out;
}

function uniq_(arr) {
  var seen = {}, out = [];
  arr.forEach(function (v) { if (v && !seen[v]) { seen[v] = true; out.push(v); } });
  return out;
}

/* ---------------------------------------------------------------- legenda */

/**
 * Procura a tabela LEGENDA na planilha (aba LEGENDA ou uma célula escrita "LEGENDA" em qualquer aba).
 * Abaixo dela, cada linha com cor de fundo vira um item: tipo (PROPOSTA / OPORTUNIDADE),
 * texto e cor. O tipo pode estar na própria linha ou numa linha de título acima.
 */
function readLegend_(ss) {
  var sh = ss.getSheetByName(SHEET_LEGENDA), startRow = 1, startCol = 1, width, height;
  if (sh) {
    height = Math.max(1, sh.getLastRow());
    width = Math.max(1, Math.min(sh.getLastColumn(), 10));
  } else {
    var hit = ss.createTextFinder('^\\s*legenda\\s*:?\\s*$').useRegularExpression(true).matchCase(false).findNext();
    if (!hit) return { found: false, items: [] };
    sh = hit.getSheet();
    startRow = hit.getRow() + 1;
    startCol = Math.max(1, hit.getColumn() - 1);
    height = Math.min(40, Math.max(1, sh.getMaxRows() - startRow + 1));
    width = Math.min(5, sh.getMaxColumns() - startCol + 1);
  }
  var range = sh.getRange(startRow, startCol, height, width);
  var values = range.getDisplayValues(), bgs = range.getBackgrounds(), fws = range.getFontWeights();
  var items = [], currentType = '', blanks = 0;

  for (var r = 0; r < values.length; r++) {
    var texts = [], typeInRow = '', color = '', bold = false;
    for (var c = 0; c < values[r].length; c++) {
      var t = String(values[r][c] || '').trim();
      var n = norm_(t);
      var bg = String(bgs[r][c] || '').toLowerCase();
      var colored = bg && bg !== '#ffffff';
      if (n === 'PROPOSTA' || n === 'OPORTUNIDADE') { typeInRow = n; if (colored && !color) { color = bg; bold = fws[r][c] === 'bold'; } continue; }
      if (n === 'LEGENDA') continue;
      if (t) texts.push(t);
      if (colored && !color) { color = bg; bold = fws[r][c] === 'bold'; }
    }
    if (!texts.length && !color && !typeInRow) { if (++blanks >= 2 && items.length) break; continue; }
    blanks = 0;
    if (typeInRow && !texts.length && !color) { currentType = typeInRow; continue; } // linha de título
    if (!color) continue;
    var type = typeInRow || currentType;
    var label = texts.join(' — ') || (type ? type.charAt(0) + type.slice(1).toLowerCase() : 'Marcação');
    var types = type ? [type] : ['PROPOSTA', 'OPORTUNIDADE'];
    types.forEach(function (tp) {
      items.push({ id: tp + ':' + color, type: tp === 'PROPOSTA' ? 'proposta' : 'oportunidade', color: color, bold: bold, label: label });
    });
  }
  return { found: true, sheet: sh.getName(), items: items };
}
