/**
 * Anos anteriores, para a comparação de ano no dashboard.
 *
 * Cada ano aponta para uma planilha com as mesmas abas JAN…DEZ:
 *  - o backup criado pela virada de ano (registrado sozinho em resetYear), ou
 *  - uma planilha antiga cadastrada na Configuração (ex.: a de 2025, de antes do dashboard).
 * O cadastro fica nas propriedades do script; a leitura devolve só as colunas que a comparação usa.
 */

var PROP_ARCHIVES = 'YEAR_ARCHIVES';
/** Colunas lidas do ano anterior: as dos filtros, os valores e a razão social (clientes). */
var ARCHIVE_KEYS = ['gsn', 'esn', 'segmento', 'classif', 'status', 'proposta', 'razao', 'cdu', 'sms', 'saas', 'cloud', 'servRec', 'servico', 'recorrente', 'saastizado'];

/** Campos que identificam uma venda: linha só com números (ex.: TOTAL de uma planilha antiga) não é venda. */
var SALE_ID_KEYS = ['status', 'proposta', 'oportunidade', 'opCrm', 'codCliente', 'razao', 'esn', 'gsn'];
function isSaleRow_(v) {
  var any = false;
  for (var i = 0; i < SALE_ID_KEYS.length; i++) {
    var s = norm_(v[colIndex_(SALE_ID_KEYS[i])]);
    if (!s) continue;
    if (s.indexOf('TOTAL') === 0 || s.indexOf('SUBTOTA') === 0) return false; // linha de totais
    any = true;
  }
  return any;
}

function archives_() {
  try { return JSON.parse(PropertiesService.getScriptProperties().getProperty(PROP_ARCHIVES) || '{}'); } catch (e) { return {}; }
}
function saveArchives_(a) { PropertiesService.getScriptProperties().setProperty(PROP_ARCHIVES, JSON.stringify(a)); }

/** Lista para o navegador, do ano mais novo para o mais antigo. Editores veem também o link. */
function archiveList_(full) {
  var a = archives_();
  return Object.keys(a).sort().reverse().map(function (y) {
    var x = a[y];
    return full ? { year: y, name: x.name, url: x.url, source: x.source, at: x.at } : { year: y };
  });
}

/** Chamado pelo resetYear: o backup do ano vira o "ano anterior" para comparar. */
function registerArchive_(year, file, by) {
  var a = archives_();
  a[year] = { id: file.getId(), name: file.getName ? file.getName() : '', url: file.getUrl(), source: 'backup', at: Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "yyyy-MM-dd'T'HH:mm"), by: by || '' };
  saveArchives_(a);
}

/** Aceita o link da planilha (…/d/<id>/…) ou só o ID. */
function parseSpreadsheetId_(input) {
  var s = String(input || '').trim();
  var m = s.match(/\/d\/([A-Za-z0-9_-]{20,})/) || s.match(/[?&]id=([A-Za-z0-9_-]{20,})/) || s.match(/^([A-Za-z0-9_-]{20,})$/);
  return m ? m[1] : '';
}

/** Cadastra a planilha de um ano anterior. req = { year: '2025', link } */
function addYearArchive(req) {
  var ss = ss_();
  var user = assertEditor_(ss);
  req = req || {};
  var year = String(req.year || '').trim();
  var now = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy');
  if (!/^\d{4}$/.test(year)) throw new Error('Informe o ano com 4 dígitos (ex.: 2025).');
  if (+year >= +now) throw new Error('Cadastre só anos anteriores a ' + now + '.');
  var id = parseSpreadsheetId_(req.link);
  if (!id) throw new Error('Cole o link da planilha do Google Sheets (ou o ID dela).');
  if (id === ss.getId()) throw new Error('Esse é o link da planilha atual. Cole o da planilha do ano ' + year + '.');
  var old;
  try { old = SpreadsheetApp.openById(id); }
  catch (e) { throw new Error('Não consegui abrir essa planilha. Ela precisa estar compartilhada com a conta que publicou o dashboard. Detalhe: ' + e.message); }
  var found = MONTHS.filter(function (m) { return !!old.getSheetByName(m); });
  if (!found.length) throw new Error('Essa planilha não tem abas de mês (JAN, FEV, …). Confira se é a planilha de vendas.');
  var a = archives_();
  a[year] = { id: id, name: old.getName(), url: old.getUrl ? old.getUrl() : 'https://docs.google.com/spreadsheets/d/' + id, source: 'manual', at: Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "yyyy-MM-dd'T'HH:mm"), by: user.email };
  saveArchives_(a);
  return archiveList_(true);
}

/** Tira um ano da comparação (a planilha em si não é apagada). */
function removeYearArchive(year) {
  assertEditor_(ss_());
  var a = archives_();
  delete a[String(year)];
  saveArchives_(a);
  return archiveList_(true);
}

/**
 * Vendas de um ano anterior, só com as colunas da comparação.
 * Retorno: { year, id, keys, rows: [[mês, ...valores]], meta: [12] }
 */
function getYearArchive(year) {
  ss_(); // mesma checagem de configuração do getData
  var x = archives_()[String(year)];
  if (!x) throw new Error('O ano ' + year + ' não está cadastrado para comparação.');
  var old;
  try { old = SpreadsheetApp.openById(x.id); }
  catch (e) { throw new Error('Não consegui abrir a planilha de ' + year + '. Detalhe: ' + e.message); }
  var idx = ARCHIVE_KEYS.map(colIndex_);
  var rows = [], meta = [];
  MONTHS.forEach(function (m) {
    var sh = old.getSheetByName(m);
    if (!sh) { meta.push(0); return; }
    var p = readMonth_(sh);
    meta.push(typeof p.meta === 'number' ? p.meta : 0);
    p.rows.forEach(function (r) { if (isSaleRow_(r.v)) rows.push([m].concat(idx.map(function (i) { return r.v[i]; }))); });
  });
  return { year: String(year), id: x.id, keys: ARCHIVE_KEYS, rows: rows, meta: meta };
}

/**
 * Diagnóstico para rodar no editor (menu de funções → diagnosticoComparacao).
 * Para cada mês mostra, no ano anterior e no atual: linhas de venda, linhas descartadas (totais / sem
 * identificação), soma do realizado das linhas, o REALIZADO escrito na própria aba e a meta.
 * Se a soma das linhas for bem maior que o REALIZADO da aba, alguma linha de total está entrando como venda.
 */
function diagnosticoComparacao(year) {
  var a = archives_();
  year = year || Object.keys(a).sort().reverse()[0];
  if (!year || !a[year]) { console.log('Nenhum ano anterior cadastrado.'); return; }
  var books = [{ label: year, ss: SpreadsheetApp.openById(a[year].id) }, { label: 'atual', ss: ss_() }];
  var realOf = function (v) { return ['cdu', 'sms', 'saas', 'cloud', 'servRec'].reduce(function (t, k) { var x = v[colIndex_(k)]; return t + (typeof x === 'number' ? x : 0); }, 0); };
  var fmt = function (n) { return n == null ? '—' : (Math.round(n * 100) / 100).toLocaleString('pt-BR'); };
  console.log('Comparando ' + year + ' (' + a[year].name + ') com a planilha atual');
  MONTHS.forEach(function (m) {
    var parts = books.map(function (b) {
      var sh = b.ss.getSheetByName(m);
      if (!sh) return b.label + ': sem aba';
      var p = readMonth_(sh), ok = p.rows.filter(function (r) { return isSaleRow_(r.v); });
      var soma = ok.reduce(function (t, r) { return t + realOf(r.v); }, 0);
      return b.label + ': ' + ok.length + ' vendas' + (p.rows.length > ok.length ? ' (+' + (p.rows.length - ok.length) + ' descartadas)' : '') +
        ', realizado das linhas ' + fmt(soma) + ', REALIZADO da aba ' + fmt(p.realizado) + ', meta ' + fmt(p.meta);
    });
    console.log(m + ' | ' + parts.join(' | '));
  });
}
