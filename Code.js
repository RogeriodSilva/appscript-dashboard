/**
 * Dashboard de Vendas — Apps Script
 * ----------------------------------
 * Lê as abas JAN..DEZ e a aba LISTA da planilha "Tabela de Vendas".
 *
 * Como o código encontra os dados (não depende de linha/coluna fixa):
 *  - Cabeçalho: procura, nas 10 primeiras linhas, a linha que contém "RAZÃO SOCIAL".
 *  - Colunas: identificadas pelo NOME do cabeçalho (ex.: FEV tem uma coluna a mais
 *    no início e "CÓDIGO CLIENTE" no lugar de "COD CLIENTE" — tudo bem).
 *  - Fim da tabela: a linha "Subtotais". Se alguém inserir linhas acima dela,
 *    elas entram automaticamente.
 *  - Linha vazia (só com a fórmula do SAASTIZADO) é ignorada.
 *  - META e Recorrente: procura as células com o texto "META" e "Realizado"/"Recorrente" e
 *    pega o primeiro número à direita.
 *
 * Instalação:
 *  1. Extensões > Apps Script.
 *  2. Cole este arquivo em Code.gs e crie um arquivo HTML chamado "Index".
 *  3. Implantar > Nova implantação > App da Web.
 *     Ou use o menu "📊 Dashboard" que aparece na planilha.
 */

const CONFIG = {
  TITULO: 'Dashboard de Vendas',
  ABAS_MESES: ['JAN', 'FEV', 'MAR', 'ABR', 'MAI', 'JUN', 'JUL', 'AGO', 'SET', 'OUT', 'NOV', 'DEZ'],
  ABA_LISTA: 'LISTA',
  // Aba com a hierarquia GESN > GSN > ESN (de onde vêm os nomes de ESN, GSN e GESN).
  // Aceita os dois jeitos de escrever o nome da aba.
  ABAS_HIERARQUIA: ['HIERARQUIA', 'HIERAQUIA'],
  TEXTO_CABECALHO: 'RAZAOSOCIAL',  // usado para achar a linha de cabeçalho (sem acento/espaço)
  TEXTO_FIM: 'SUBTOTAIS',          // linha que marca o fim da tabela de vendas
  // RECORRENTE = SMS + SAAS + CLOUD + SERV. RECORRENTE (comparado com a META)
  CAMPOS_RECORRENTE: ['sms', 'saas', 'cloud', 'servRecorrente'],
  ABA_MODELO: 'JAN',               // aba usada como modelo de colunas no formulário/importação
  DIVISOR_CDU: 21.82,              // SAASTIZADO = CDU / 21,82 + RECORRENTE
  // Cache dos dados (parecido com o "revalidate" do Next.js):
  // - o cache guarda os dados por até CACHE_SEGUNDOS (máx. 21600 = 6 h, limite do Google). 0 desativa.
  // - quem abre o painel recebe o cache na hora; se ele tiver mais de FRESCO_SEGUNDOS,
  //   o painel busca a versão nova em segundo plano e troca os números sem bloquear a tela.
  // - toda gravação feita pelo painel apaga o cache, e a recarga seguinte já monta o novo.
  CACHE_SEGUNDOS: 21600,
  FRESCO_SEGUNDOS: 120
};

/**
 * Cabeçalho da planilha (sem acento, sem espaço/pontuação, maiúsculo) -> nome do campo.
 * Para adicionar uma variação de nome, basta incluir mais uma linha aqui.
 */
const MAPA_COLUNAS = {
  OBS: 'obs', ANOTACOES: 'obs',
  CLASSIF: 'classif', CLASSIFICACAO: 'classif',
  CHAMADONEWNAMES: 'chamado',
  STATUSPROPOSTA: 'status',
  PROPOSTA: 'proposta',
  OPORTUNIDADE: 'oportunidade',
  OPTOTVSCRM: 'opCrm',
  CODCLIENTE: 'codCliente', CODIGOCLIENTE: 'codCliente',
  RAZAOSOCIAL: 'razaoSocial',
  ESN: 'esn', GSN: 'gsn', ARQUITETO: 'arquiteto', SEGMENTO: 'segmento',
  DESCDOPRODUTO: 'produto',
  CDU: 'cdu', SMS: 'sms', SAAS: 'saas', CLOUD: 'cloud',
  SERVRECORRENTE: 'servRecorrente',
  SAASTIZADO: 'saastizado',
  SERVICO: 'servico',
  CARCUPDESC: 'carCupDesc',
  ORIGEM: 'origem',
  RESPONSAVELUPLOAD: 'responsavel',
  DATACHEGADA: 'dataChegada',
  DATAUPLOAD: 'dataUpload',
  INFORMACOESIMPORTANTES: 'info'
};
const CAMPOS_NUMERICOS = ['cdu', 'sms', 'saas', 'cloud', 'servRecorrente', 'saastizado', 'servico'];
const CAMPOS_DATA = ['dataChegada', 'dataUpload'];

/** Campo do formulário -> lista da aba LISTA (cabeçalho normalizado) usada no select. */
const LISTAS_POR_CAMPO = {
  classif: 'CLASSIFICACAO', status: 'STATUSPROPOSTAS', esn: 'ESNS', gsn: 'GSNS',
  arquiteto: 'ARQUITETOS', segmento: 'SEGMENTOS', carCupDesc: 'CARENCIADESCONTO',
  origem: 'ORIGEM', responsavel: 'RESPONSAVELPELOUPLOAD'
};

// ------------------------------------------------------------------ Web App / menu

function doGet() {
  return criarHtml_()
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('📊 Dashboard')
    .addItem('Abrir dashboard', 'abrirDashboard')
    .addItem('Limpar cache', 'limparCache')
    .addToUi();
}

function abrirDashboard() {
  SpreadsheetApp.getUi().showModelessDialog(criarHtml_().setWidth(1300).setHeight(850), CONFIG.TITULO);
}

function criarHtml_() {
  const t = HtmlService.createTemplateFromFile('Index');
  t.titulo = CONFIG.TITULO;
  return t.evaluate().setTitle(CONFIG.TITULO);
}

/** Permite <?!= include('Formulario') ?> dentro do Index.html. */
function include(nome) {
  return HtmlService.createHtmlOutputFromFile(nome).getContent();
}

// ------------------------------------------------------------------ Cache em pedaços
// O CacheService aceita no máximo 100 KB por item e os dados passam de 1 MB: o JSON é dividido
// em pedaços. Cada mês fica separado ("blocos" JAN..DEZ, mais o bloco "base" com listas,
// hierarquia e colunas), para que salvar uma venda só regrave o mês dela.
// O índice ('dashboard_vendas') diz, para cada bloco, a versão e quantos pedaços tem; os pedaços
// têm a versão no nome, então nunca se misturam pedaços de duas versões.

const CHAVE_CACHE_ = 'dashboard_vendas';
const PEDACO_CACHE_ = 30000;   // caracteres: até 3 bytes cada em UTF-8 = 90 KB, abaixo do limite

/** Apaga o cache e avisa os painéis abertos para recarregar tudo (menu "Limpar cache", listas, hierarquia). */
function limparCache() {
  removerCache_();
  marcarMudanca_({ tudo: true });
}

function removerCache_() {
  CacheService.getScriptCache().remove(CHAVE_CACHE_);   // sem índice, os pedaços são ignorados e expiram
}

const chavesBloco_ = (nome, b) => Array.from({ length: b.n }, (_, i) => `${CHAVE_CACHE_}_${nome}_${b.id}_${i}`);

/** Blocos do cache por nome ('base', 'JAN'...): { nome: objeto }. Bloco ausente/incompleto fica de fora. */
function lerBlocosCache_(nomes) {
  const cache = CacheService.getScriptCache();
  const indice = cache.get(CHAVE_CACHE_);
  if (!indice) return {};
  const blocos = JSON.parse(indice).blocos || {};
  const pedidos = nomes.filter(n => blocos[n]);
  const chaves = [].concat.apply([], pedidos.map(n => chavesBloco_(n, blocos[n])));
  const partes = chaves.length ? cache.getAll(chaves) : {};
  const out = {};
  pedidos.forEach(n => {
    const ks = chavesBloco_(n, blocos[n]);
    if (ks.every(k => partes[k] !== undefined)) out[n] = JSON.parse(ks.map(k => partes[k]).join(''));
  });
  return out;
}

function lerCache_() {
  const nomes = ['base'].concat(CONFIG.ABAS_MESES);
  const b = lerBlocosCache_(nomes);
  if (nomes.some(n => !b[n])) return null;   // o Google pode ter descartado algum pedaço
  const resultado = b.base;
  resultado.meses = CONFIG.ABAS_MESES.map(aba => b[aba]);
  return resultado;
}

/** Divide o objeto em pedaços { chave: texto } e devolve a entrada do índice { id, n }. */
function pedacos_(nome, obj, destino) {
  const json = JSON.stringify(obj);
  const b = { id: Utilities.getUuid().slice(0, 8), n: Math.max(1, Math.ceil(json.length / PEDACO_CACHE_)) };
  chavesBloco_(nome, b).forEach((k, i) => (destino[k] = json.slice(i * PEDACO_CACHE_, (i + 1) * PEDACO_CACHE_)));
  return b;
}

function salvarCache_(resultado) {
  const cache = CacheService.getScriptCache();
  const partes = {}, blocos = {};
  const base = Object.assign({}, resultado);
  delete base.meses;
  blocos.base = pedacos_('base', base, partes);
  resultado.meses.forEach(m => (blocos[m.aba] = pedacos_(m.aba, m, partes)));
  try {
    cache.putAll(partes, CONFIG.CACHE_SEGUNDOS);
    cache.put(CHAVE_CACHE_, JSON.stringify({ blocos: blocos }), CONFIG.CACHE_SEGUNDOS);   // índice por último
  } catch (e) {
    console.warn('Não foi possível guardar o cache: ' + e.message);   // o painel funciona sem cache
  }
}

/**
 * Troca no cache só os meses informados (relidos da planilha).
 * Sem cache, não faz nada (a próxima leitura monta tudo). Se der erro, apaga o cache.
 */
function atualizarMesesNoCache_(meses) {
  if (!(CONFIG.CACHE_SEGUNDOS > 0) || !meses.length) return;
  try {
    const cache = CacheService.getScriptCache();
    const indice = cache.get(CHAVE_CACHE_);
    if (!indice) return;
    const blocos = JSON.parse(indice).blocos;
    if (!blocos || !blocos.base) return removerCache_();
    const partes = {};
    meses.forEach(m => (blocos[m.aba] = pedacos_(m.aba, m, partes)));
    cache.putAll(partes, CONFIG.CACHE_SEGUNDOS);
    cache.put(CHAVE_CACHE_, JSON.stringify({ blocos: blocos }), CONFIG.CACHE_SEGUNDOS);
  } catch (e) {
    console.warn('Não foi possível atualizar o cache: ' + e.message);
    removerCache_();
  }
}

function lerMesPlanilha_(ss, aba) {
  const i = CONFIG.ABAS_MESES.indexOf(aba), sh = ss.getSheetByName(aba);
  return sh ? lerMes_(sh, aba, i) : { aba: aba, ordem: i, existe: false, meta: 0, recorrentePlanilha: 0, vendas: [] };
}

/**
 * Depois que o painel grava (venda, edição, importação, meta): relê só essas abas, atualiza o cache
 * e registra a mudança para os outros painéis abertos. Devolve { meses, versao }.
 */
function relerMeses_(ss, abas) {
  SpreadsheetApp.flush();
  const meses = abas.map(aba => lerMesPlanilha_(ss, aba));
  atualizarMesesNoCache_(meses);
  return { meses: meses, versao: marcarMudanca_({ meses: abas, relidos: abas }) };
}

// ------------------------------------------------------------------ Novidades entre painéis
// O Apps Script não consegue avisar os navegadores. Então cada gravação aumenta um número de
// versão (guardado nas propriedades do script) e anota quais meses mudaram nela; os painéis abertos
// perguntam de tempos em tempos (getNovidades) e buscam só esses meses (getMeses).
// Edições feitas à mão na planilha (onEdit) marcam o mês como "sujo": o cache dele está velho e
// o próximo que pedir esse mês relê a aba.

const CHAVE_ESTADO_ = 'dashboard_estado';

// ------------------------------------------------------------------ Trava da planilha
// Toda gravação pega a trava do documento. A virada do ano e a restauração seguram a trava por
// alguns minutos; nesse tempo elas ficam anotadas em PROP_OPERACAO_, e quem tentar gravar recebe
// um aviso dizendo o que está rodando (em vez de "Tempo limite do bloqueio").
const PROP_OPERACAO_ = 'dashboard_operacao';
const OPERACAO_MAX_MS_ = 7 * 60 * 1000;   // execução do Apps Script dura no máx. 6 min

/** Operação longa em andamento: { texto, hora } ou null. */
function operacaoLonga_() {
  try {
    const op = JSON.parse(PropertiesService.getScriptProperties().getProperty(PROP_OPERACAO_) || 'null');
    if (!op || Date.now() - op.inicio > OPERACAO_MAX_MS_) return null;   // parou sem limpar (tempo esgotado)
    return { texto: op.texto, hora: Utilities.formatDate(new Date(op.inicio), Session.getScriptTimeZone(), 'HH:mm') };
  } catch (e) {
    return null;
  }
}

/** Para o painel: o que está rodando agora (ou null). */
function getOperacaoLonga() {
  return operacaoLonga_();
}

/**
 * Pega a trava do documento (espera até 30 s). texto: nome da operação longa que vai rodar
 * (ex.: 'a restauração'); fica anotado até soltar(). Devolve a função soltar().
 */
function travarPlanilha_(texto) {
  const lock = LockService.getDocumentLock();
  if (!lock.tryLock(30000)) {
    const op = operacaoLonga_();
    throw new Error(op
      ? `A planilha está ocupada: ${op.texto} começou às ${op.hora} e ainda está rodando (pode levar alguns minutos). ` +
        'Espere terminar, clique em "Atualizar dados" e confira antes de tentar de novo.'
      : 'A planilha está ocupada com outra gravação. Espere alguns segundos e tente de novo.');
  }
  const props = PropertiesService.getScriptProperties();
  if (texto) props.setProperty(PROP_OPERACAO_, JSON.stringify({ texto: texto, inicio: Date.now() }));
  return function soltar() {
    if (texto) props.deleteProperty(PROP_OPERACAO_);
    lock.releaseLock();
  };
}

/** Trava curta para ler/gravar o estado. Se não der (ex.: no gatilho simples), segue sem trava. */
function travarEstado_() {
  try {
    const lock = LockService.getScriptLock();
    return lock.tryLock(5000) ? lock : null;
  } catch (e) {
    return null;
  }
}

function lerEstado_() {
  const s = PropertiesService.getScriptProperties().getProperty(CHAVE_ESTADO_);
  const e = s ? JSON.parse(s) : {};
  return { v: e.v || 0, meses: e.meses || {}, tudo: e.tudo || 0, sujos: e.sujos || [] };
}

/**
 * o.meses: abas que mudaram · o.sujos: abas cujo cache ficou velho (editadas à mão)
 * o.relidos: abas que acabaram de ser relidas (deixam de estar sujas) · o.tudo: recarregar tudo.
 * Devolve a nova versão.
 */
function marcarMudanca_(o) {
  const lock = travarEstado_();
  try {
    const e = lerEstado_();
    e.v++;
    (o.meses || []).forEach(a => (e.meses[a] = e.v));
    if (o.relidos) e.sujos = e.sujos.filter(a => o.relidos.indexOf(a) < 0);
    (o.sujos || []).forEach(a => { if (e.sujos.indexOf(a) < 0) e.sujos.push(a); });
    if (o.tudo) e.tudo = e.v;
    PropertiesService.getScriptProperties().setProperty(CHAVE_ESTADO_, JSON.stringify(e));
    return e.v;
  } finally {
    if (lock) lock.releaseLock();
  }
}

/** Tira abas da lista de "sujas" (já foram relidas), sem mudar a versão. */
function limparSujos_(abas) {
  if (!abas.length) return;
  const lock = travarEstado_();
  try {
    const e = lerEstado_();
    const antes = e.sujos.length;
    e.sujos = e.sujos.filter(a => abas.indexOf(a) < 0);
    if (e.sujos.length !== antes) PropertiesService.getScriptProperties().setProperty(CHAVE_ESTADO_, JSON.stringify(e));
  } finally {
    if (lock) lock.releaseLock();
  }
}

/** Chamado pelo painel a cada ~25 s: { versao, tudo } ou { versao, meses: ['MAR', ...] }. Não lê a planilha. */
function getNovidades(versao) {
  const e = lerEstado_();
  versao = Number(versao) || 0;
  if (e.tudo > versao || versao > e.v) return { versao: e.v, tudo: true };   // versao > e.v: estado foi apagado
  return { versao: e.v, meses: Object.keys(e.meses).filter(a => e.meses[a] > versao) };
}

/** Meses pedidos pelo painel (do cache; os "sujos" ou ausentes são relidos da planilha). */
function getMeses(abas) {
  abas = (abas || []).map(a => String(a).trim().toUpperCase()).filter(a => CONFIG.ABAS_MESES.indexOf(a) >= 0);
  const sujos = lerEstado_().sujos;
  const doCache = CONFIG.CACHE_SEGUNDOS > 0 ? lerBlocosCache_(abas.filter(a => sujos.indexOf(a) < 0)) : {};
  const faltam = abas.filter(a => !doCache[a]);
  if (faltam.length) {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const lidos = faltam.map(aba => lerMesPlanilha_(ss, aba));
    atualizarMesesNoCache_(lidos);
    limparSujos_(faltam);
    lidos.forEach(m => (doCache[m.aba] = m));
  }
  return abas.map(a => doCache[a]);
}

/**
 * Gatilho simples: alguém editou a planilha à mão. Mês -> marca como sujo (os painéis buscam só ele).
 * LISTA ou HIERARQUIA -> os painéis recarregam tudo. Edições feitas por script/importação não disparam.
 */
function onEdit(e) {
  try {
    const aba = normalizar_(e && e.range ? e.range.getSheet().getName() : '');
    if (CONFIG.ABAS_MESES.indexOf(aba) >= 0) marcarMudanca_({ meses: [aba], sujos: [aba] });
    else if (aba === normalizar_(CONFIG.ABA_LISTA) || CONFIG.ABAS_HIERARQUIA.indexOf(aba) >= 0) limparCache();
  } catch (err) {
    console.warn('onEdit: ' + err.message);
  }
}

// ------------------------------------------------------------------ Dados

/**
 * Chamado pelo front-end. forcar = true lê a planilha (e renova o cache).
 * Devolve doCache: true quando veio do cache, frescoSegundos para o painel decidir se revalida,
 * e versao (das novidades) dos dados entregues.
 */
function getDashboardData(forcar) {
  const estado = lerEstado_();   // antes de ler os dados: mudança no meio do caminho é pega na próxima consulta
  if (CONFIG.CACHE_SEGUNDOS > 0 && !forcar) {
    let c = null;
    try { c = lerCache_(); } catch (e) { c = null; }
    if (c) {
      // Meses editados à mão desde que o cache foi montado: relê só eles
      const sujos = estado.sujos.filter(a => CONFIG.ABAS_MESES.indexOf(a) >= 0);
      if (sujos.length) {
        const ss = SpreadsheetApp.getActiveSpreadsheet();
        const lidos = sujos.map(aba => lerMesPlanilha_(ss, aba));
        lidos.forEach(m => (c.meses[m.ordem] = m));
        atualizarMesesNoCache_(lidos);
        limparSujos_(sujos);
      }
      c.doCache = true; c.frescoSegundos = CONFIG.FRESCO_SEGUNDOS; c.versao = estado.v;
      return c;
    }
  }

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const meses = CONFIG.ABAS_MESES.map(aba => lerMesPlanilha_(ss, aba));

  let colunas = [];
  try { colunas = colunasModelo_(ss); } catch (e) { /* sem aba de mês: tabela usa só o que vier nas vendas */ }

  const resultado = {
    titulo: CONFIG.TITULO,
    camposRecorrente: CONFIG.CAMPOS_RECORRENTE,
    colunas: colunas,                       // colunas da planilha (aba modelo), na ordem da planilha
    camposNumericos: CAMPOS_NUMERICOS,
    camposData: CAMPOS_DATA,
    meses: meses,
    listas: lerListas_(ss),
    hierarquia: lerHierarquia_(ss),
    legenda: (() => { try { return lerLegenda_(ss); } catch (e) { return []; } })(),
    ano: anoAtual_(),                       // ano a que a planilha se refere (ver Ano.js)
    anosHistorico: anosHistorico_(ss),      // anos guardados (abas HIST_aaaa) para comparar   // marcações de PROPOSTA / OPORTUNIDADE (aba com LEGENDA)
    atualizadoEm: new Date().toISOString()
  };

  if (CONFIG.CACHE_SEGUNDOS > 0) salvarCache_(resultado);
  limparSujos_(estado.sujos);
  resultado.doCache = false;
  resultado.frescoSegundos = CONFIG.FRESCO_SEGUNDOS;
  resultado.versao = estado.v;
  return resultado;
}

function lerMes_(sheet, aba, ordem) {
  const values = sheet.getDataRange().getValues();

  // 1) Cabeçalho e mapa campo -> coluna
  const cab = lerCabecalho_(values);
  if (!cab) return { aba: aba, ordem: ordem, existe: true, erro: 'Cabeçalho não encontrado', meta: 0, recorrentePlanilha: 0, vendas: [] };

  // 2) Linhas de venda até "Subtotais"
  const vendas = [];
  let fim = values.length;
  for (let r = cab.linha + 1; r < values.length; r++) {
    const row = values[r];
    if (ehLinhaFim_(row)) { fim = r; break; }

    const v = lerLinha_(row, cab.col);
    v.mes = aba; v.linha = r + 1;

    // Só conta como venda se tiver identificação
    if (v.razaoSocial || v.proposta || v.codCliente || v.oportunidade) vendas.push(v);
  }

  // Marcações de conferência (cor/negrito de PROPOSTA e OPORTUNIDADE, ver Marcacoes.js)
  try { marcasDoMes_(sheet, cab, fim, vendas); } catch (e) { console.warn('Marcações: ' + e.message); }

  // 3) META / Recorrente do bloco abaixo da tabela (aceita o rótulo "Realizado" ou "Recorrente")
  const meta = valorAoLado_(values, fim, 'META');
  const recorrente = valorAoLado_(values, fim, 'RECORRENTE') || valorAoLado_(values, fim, 'REALIZADO');

  return { aba: aba, ordem: ordem, existe: true, meta: meta, recorrentePlanilha: recorrente, vendas: vendas };
}

/**
 * Acha a linha de cabeçalho (a que tem "RAZÃO SOCIAL", nas 10 primeiras linhas) e monta o mapa
 * campo -> índice da coluna (0-based) pelo nome de cada cabeçalho.
 * Retorna { linha (0-based), col } ou null se não achar.
 */
function lerCabecalho_(values) {
  for (let r = 0; r < Math.min(10, values.length); r++) {
    if (!values[r].some(c => normalizar_(c) === CONFIG.TEXTO_CABECALHO)) continue;
    const col = {};
    values[r].forEach((h, c) => {
      const n = normalizar_(h);
      let campo = MAPA_COLUNAS[n];
      if (!campo && n.indexOf('INICIOCAR') === 0) campo = 'carencia';   // "INÍCIO CARÊNCIA/TÉRMINO"
      if (campo && col[campo] === undefined) col[campo] = c;
    });
    return { linha: r, col: col };
  }
  return null;
}

/** A linha "Subtotais", que marca o fim da tabela de vendas. */
function ehLinhaFim_(row) {
  return row.some(c => normalizar_(c) === CONFIG.TEXTO_FIM);
}

/**
 * Converte uma linha da planilha em { campo: valor } — números como número, datas como
 * "aaaa-mm-dd" e o resto como texto. Usado na leitura e na checagem da edição (atualizarVenda).
 */
function lerLinha_(row, colunas) {
  const v = {};
  Object.keys(colunas).forEach(campo => {
    const cell = row[colunas[campo]];
    if (CAMPOS_NUMERICOS.indexOf(campo) >= 0) v[campo] = numero_(cell);
    else if (cell instanceof Date) v[campo] = Utilities.formatDate(cell, Session.getScriptTimeZone(), 'yyyy-MM-dd');
    else v[campo] = String(cell === null || cell === undefined ? '' : cell).trim();
  });
  return v;
}

/** Procura uma célula com o rótulo (a partir da linha inicio) e retorna o 1º número à direita. */
function valorAoLado_(values, inicio, rotulo) {
  for (let r = Math.max(0, inicio); r < values.length; r++) {
    for (let c = 0; c < values[r].length; c++) {
      if (normalizar_(values[r][c]) === rotulo) {
        for (let k = c + 1; k < values[r].length; k++) {
          if (values[r][k] !== '' && values[r][k] !== null) return numero_(values[r][k]);
        }
      }
    }
  }
  return 0;
}

/**
 * Aba LISTA: cada coluna é uma lista (cabeçalho na linha 1).
 * ESNs, GSNs e GESNs vêm da aba HIERARQUIA (quando ela existe) e substituem as colunas da LISTA;
 * essas listas têm origem: 'HIERARQUIA' e não são editadas pelo dashboard.
 */
function lerListas_(ss) {
  const listas = {};
  const sh = ss.getSheetByName(CONFIG.ABA_LISTA);
  if (sh) {
    const values = sh.getDataRange().getValues();
    values[0].forEach((h, c) => {
      const nome = String(h).trim();
      if (!nome) return;
      const itens = [];
      for (let r = 1; r < values.length; r++) {
        const v = String(values[r][c]).trim();
        if (v && itens.indexOf(v) < 0) itens.push(v);
      }
      listas[normalizar_(nome)] = { nome: nome, itens: itens };
    });
  }
  const h = lerHierarquia_(ss);
  if (h) {
    const lista = (nome, itens) => ({ nome: nome, itens: itens, origem: 'HIERARQUIA' });
    listas.GESNS = lista('GESNs', h.gesn.map(x => x.nome));
    listas.GSNS = lista('GSNs', h.gsn.map(x => x.nome));
    listas.ESNS = lista('ESNs', h.esn.map(x => x.nome));
  }
  return listas;
}

/** Aba da hierarquia (HIERARQUIA ou HIERAQUIA), ou null. */
function abaHierarquia_(ss) {
  return ss.getSheets().filter(s => CONFIG.ABAS_HIERARQUIA.indexOf(normalizar_(s.getName())) >= 0)[0] || null;
}

/**
 * Aba HIERARQUIA: três tabelas lado a lado, cada uma com o cabeçalho do nível
 * (GESN | GSN | ESN) e, no GSN e no ESN, uma coluna "Representante" = o nível de cima.
 *   GESN  Email  |  GSN  Email  Representante(GESN)  |  ESN  Email  Representante(GSN)
 * Retorna { aba, gesn: [{nome, email}], gsn: [{nome, email, gesn}], esn: [{nome, email, gsn}] } ou null se a aba não existir.
 */
function lerHierarquia_(ss) {
  const t = hierarquiaPlanilha_(ss);
  if (!t) return null;
  const ler = (nivel, chaveRep) => {
    const b = t.blocos[nivel], out = [], vistos = {};
    if (!b) return out;
    for (let r = t.linha + 1; r < t.values.length; r++) {
      const nome = String(t.values[r][b.col]).trim();
      if (!nome || vistos[nome.toUpperCase()]) continue;
      vistos[nome.toUpperCase()] = true;
      const item = { nome: nome, email: b.email >= 0 ? String(t.values[r][b.email]).trim() : '' };
      if (chaveRep) item[chaveRep] = b.rep >= 0 ? String(t.values[r][b.rep]).trim() : '';
      out.push(item);
    }
    return out;
  };
  return { aba: t.sh.getName(), gesn: ler('gesn'), gsn: ler('gsn', 'gesn'), esn: ler('esn', 'gsn') };
}

/**
 * Estrutura da aba HIERARQUIA (usada na leitura e na edição — Hierarquia.js).
 * Retorna { sh, values, linha (cabeçalho, 0-based), blocos: { gesn, gsn, esn } } ou null.
 * Cada bloco: { col (nome), email, rep (Representante) — -1 se não tiver —, ini, fim (colunas do bloco) } — 0-based.
 */
function hierarquiaPlanilha_(ss) {
  const sh = abaHierarquia_(ss);
  if (!sh) return null;
  const values = sh.getDataRange().getValues();

  // Linha de cabeçalho: a 1ª (nas 5 primeiras) que tem GSN e ESN
  const linha = values.slice(0, 5).findIndex(r => {
    const n = r.map(normalizar_);
    return n.indexOf('GSN') >= 0 && n.indexOf('ESN') >= 0;
  });
  if (linha < 0) return null;
  const cab = values[linha].map(normalizar_);
  const col = { gesn: cab.indexOf('GESN'), gsn: cab.indexOf('GSN'), esn: cab.indexOf('ESN') };
  const inicios = [col.gesn, col.gsn, col.esn].filter(c => c >= 0).sort((a, b) => a - b);

  const blocos = {};
  Object.keys(col).forEach(nivel => {
    const c = col[nivel];
    if (c < 0) { blocos[nivel] = null; return; }
    // O bloco vai até a última coluna com título antes do próximo bloco (pula a coluna vazia de separação)
    let fim = (inicios.filter(x => x > c)[0] || cab.length) - 1;
    while (fim > c && !cab[fim]) fim--;
    // "Email" e "Representante" (o nível de cima) do bloco
    let rep = -1, email = -1;
    for (let k = c + 1; k <= fim; k++) {
      if (rep < 0 && cab[k] === 'REPRESENTANTE') rep = k;
      if (email < 0 && (cab[k] === 'EMAIL' || cab[k] === 'EMAILS')) email = k;
    }
    blocos[nivel] = { col: c, rep: rep, email: email, ini: c, fim: fim };
  });
  return { sh: sh, values: values, linha: linha, blocos: blocos };
}

// ------------------------------------------------------------------ Utilitários

function normalizar_(v) {
  return String(v === null || v === undefined ? '' : v)
    .normalize('NFD').replace(/[̀-ͯ]/g, '')
    .toUpperCase().replace(/[^A-Z0-9]/g, '');
}

/** Aceita número ou texto no formato brasileiro ("R$ 1.500,00"). */
function numero_(v) {
  if (typeof v === 'number') return v;
  if (v === null || v === undefined || v === '') return 0;
  const s = String(v).replace(/[^\d,.\-]/g, '').replace(/\./g, '').replace(',', '.');
  const n = parseFloat(s);
  return isNaN(n) ? 0 : n;
}

// ------------------------------------------------------------------ Escrita na planilha (usado por Cadastro.gs e Configuracoes.gs)

/** Acha cabeçalho, colunas, linha "Subtotais" e linhas vazias. */
function localizarTabela_(sh) {
  const values = sh.getDataRange().getValues();
  const cab = lerCabecalho_(values);
  if (!cab) return null;
  const h = cab.linha, col = cab.col;

  const chaves = ['razaoSocial', 'proposta', 'codCliente', 'oportunidade'].filter(k => col[k] !== undefined);
  const linhasVazias = [];
  let linhaFim = values.length + 1;
  for (let r = h + 1; r < values.length; r++) {
    if (ehLinhaFim_(values[r])) { linhaFim = r + 1; break; }
    const vazia = chaves.every(k => values[r][col[k]] === '' || values[r][col[k]] === null);
    if (vazia) linhasVazias.push(r + 1);
  }
  return { col: col, cabecalho: values[h], linhaCabecalho: h + 1, linhaFim: linhaFim,
           linhasVazias: linhasVazias };
}

/**
 * Devolve `qtd` linhas vazias da tabela (antes de "Subtotais").
 * Se faltar, insere linhas novas copiando formatação, dropdowns e fórmulas da linha de cima.
 */
function garantirLinhas_(sh, info, qtd) {
  const vazias = info.linhasVazias.slice();
  if (vazias.length < qtd) {
    const faltam = qtd - vazias.length;
    const antes = info.linhaFim;                       // linha "Subtotais"
    const largura = sh.getLastColumn();
    sh.insertRowsBefore(antes, faltam);
    const modelo = sh.getRange(antes - 1, 1, 1, largura);
    const destino = sh.getRange(antes, 1, faltam, largura);
    modelo.copyTo(destino, SpreadsheetApp.CopyPasteType.PASTE_FORMAT, false);
    modelo.copyTo(destino, SpreadsheetApp.CopyPasteType.PASTE_DATA_VALIDATION, false);
    // Copia as fórmulas da linha modelo (ex.: SAASTIZADO)
    const formulas = modelo.getFormulasR1C1()[0];
    formulas.forEach((f, c) => {
      if (f) sh.getRange(antes, c + 1, faltam, 1).setFormulaR1C1(f);
    });
    for (let i = 0; i < faltam; i++) vazias.push(antes + i);
    info.linhaFim += faltam;
  }
  return vazias.slice(0, qtd);
}

/**
 * Escreve {indiceColuna: valor} em uma linha, agrupando colunas vizinhas em uma
 * única chamada setValues e nunca sobrescrevendo células que têm fórmula.
 */
function escreverBlocos_(sh, linha, porColuna, formulasLinha, cabecalho) {
  const largura = sh.getLastColumn();
  const formulas = formulasLinha || sh.getRange(linha, 1, 1, largura).getFormulas()[0];
  const cols = Object.keys(porColuna).map(Number)
    .filter(c => c < largura && !formulas[c])
    .sort((a, b) => a - b);
  ajustarAoMenu_(sh, linha, porColuna, cols, cabecalho);

  let i = 0;
  while (i < cols.length) {
    let j = i;
    while (j + 1 < cols.length && cols[j + 1] === cols[j] + 1) j++;
    const bloco = cols.slice(i, j + 1).map(c => porColuna[c]);
    sh.getRange(linha, cols[i] + 1, 1, bloco.length).setValues([bloco]);
    i = j + 1;
  }
}

/**
 * Linha nova (vazia): grava tudo numa chamada só, do 1º ao último campo preenchido.
 * As fórmulas da linha são reescritas iguais; células sem campo ficam como estão.
 * Se no meio houver célula com valor e sem fórmula (ex.: resultado de ARRAYFORMULA de outra
 * célula), escrever por cima quebraria a planilha: aí grava em blocos, como na edição.
 */
function escreverLinhaNova_(sh, linha, porColuna, largura, cabecalho) {
  const cols = Object.keys(porColuna).map(Number).filter(c => c < largura).sort((a, b) => a - b);
  if (!cols.length) return;
  const ini = cols[0], fim = cols[cols.length - 1];
  const rng = sh.getRange(linha, ini + 1, 1, fim - ini + 1);
  const atuais = rng.getValues()[0], formulas = rng.getFormulas()[0];
  const ocupada = atuais.some((v, i) => !formulas[i] && !((ini + i) in porColuna) && v !== '' && v !== null);
  if (ocupada) {
    const todas = new Array(largura).fill('');
    formulas.forEach((f, i) => (todas[ini + i] = f));
    return escreverBlocos_(sh, linha, porColuna, todas, cabecalho);
  }
  ajustarAoMenu_(sh, linha, porColuna, cols.filter(c => !formulas[c - ini]), cabecalho);
  rng.setValues([atuais.map((v, i) => formulas[i] || ((ini + i) in porColuna ? porColuna[ini + i] : v))]);
}

/**
 * Células com menu suspenso (validação "lista de itens" ou "lista de um intervalo"): troca o texto
 * pelo item do menu escrito exatamente igual. O dashboard tira espaços das listas ("BASE " vira
 * "BASE") e a validação da planilha compara o texto exato. Se o valor não está no menu e a
 * célula rejeita valores fora dele, avisa com o nome da coluna e as opções.
 */
const MEMO_MENU_ = {};
function ajustarAoMenu_(sh, linha, porColuna, cols, cabecalho) {
  if (!cols.length) return;
  const ini = cols[0], fim = cols[cols.length - 1];
  const regras = sh.getRange(linha, ini + 1, 1, fim - ini + 1).getDataValidations()[0];
  const C = SpreadsheetApp.DataValidationCriteria;
  const chave = s => String(s).trim().replace(/\s+/g, ' ').toUpperCase();

  cols.forEach(c => {
    const regra = regras[c - ini], v = porColuna[c];
    if (!regra || typeof v !== 'string' || !v.trim()) return;
    const tipo = regra.getCriteriaType(), args = regra.getCriteriaValues();
    let opcoes;
    if (tipo === C.VALUE_IN_LIST) opcoes = args[0] || [];
    else if (tipo === C.VALUE_IN_RANGE && args[0]) {
      // Lido uma vez por execução (na importação, todas as linhas usam o mesmo intervalo)
      const k = args[0].getSheet().getName() + '!' + args[0].getA1Notation();
      opcoes = MEMO_MENU_[k] || (MEMO_MENU_[k] = [].concat.apply([], args[0].getDisplayValues()));
    }
    else return;
    opcoes = opcoes.map(String).filter(o => o.trim());

    const certa = opcoes.indexOf(v) >= 0 ? v : opcoes.filter(o => chave(o) === chave(v))[0];
    if (certa !== undefined) { porColuna[c] = certa; return; }
    if (regra.getAllowInvalid()) return;
    const nome = cabecalho && String(cabecalho[c] || '').replace(/\s+/g, ' ').trim();
    const celula = sh.getRange(linha, c + 1).getA1Notation();
    const lista = opcoes.slice(0, 15).map(o => o.trim()).join(', ') + (opcoes.length > 15 ? '…' : '');
    throw new Error(`${nome || 'A coluna da célula ' + celula}: "${v}" não está no menu suspenso da planilha ` +
                    `(célula ${celula}). Opções aceitas: ${lista || 'nenhuma'}.`);
  });
}