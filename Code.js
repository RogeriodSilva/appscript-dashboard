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
  CACHE_SEGUNDOS: 60               // 0 desativa o cache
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

function limparCache() {
  CacheService.getScriptCache().remove('dashboard_vendas');
}

// ------------------------------------------------------------------ Dados

/** Chamado pelo front-end. forcar = true ignora o cache. */
function getDashboardData(forcar) {
  const cache = CacheService.getScriptCache();
  if (CONFIG.CACHE_SEGUNDOS > 0 && !forcar) {
    const c = cache.get('dashboard_vendas');
    if (c) return JSON.parse(c);
  }

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const meses = CONFIG.ABAS_MESES.map((aba, i) => {
    const sh = ss.getSheetByName(aba);
    return sh ? lerMes_(sh, aba, i) : { aba: aba, ordem: i, existe: false, meta: 0, recorrentePlanilha: 0, vendas: [] };
  });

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
    atualizadoEm: new Date().toISOString()
  };

  if (CONFIG.CACHE_SEGUNDOS > 0) {
    const json = JSON.stringify(resultado);
    if (json.length < 95000) cache.put('dashboard_vendas', json, CONFIG.CACHE_SEGUNDOS);
  }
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
function escreverBlocos_(sh, linha, porColuna, formulasLinha) {
  const largura = sh.getLastColumn();
  const formulas = formulasLinha || sh.getRange(linha, 1, 1, largura).getFormulas()[0];
  const cols = Object.keys(porColuna).map(Number)
    .filter(c => c < largura && !formulas[c])
    .sort((a, b) => a - b);

  let i = 0;
  while (i < cols.length) {
    let j = i;
    while (j + 1 < cols.length && cols[j + 1] === cols[j] + 1) j++;
    const bloco = cols.slice(i, j + 1).map(c => porColuna[c]);
    sh.getRange(linha, cols[i] + 1, 1, bloco.length).setValues([bloco]);
    i = j + 1;
  }
}