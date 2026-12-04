/**
 * Virada do ano e histórico (⚙ Configurações > Virada do ano)
 * ------------------------------------------------------------
 * A planilha é de um ano só (abas JAN..DEZ). Na virada (manual, com confirmação):
 *   1. faz uma cópia de segurança da planilha inteira no Drive ("<nome> - 2026 (arquivo)"),
 *      na pasta escolhida em Configurações (getPastaBackup / salvarPastaBackup) ou na raiz do Drive;
 *   2. guarda as vendas do ano numa aba escondida HIST_2026 (só valores) e as metas em HIST_METAS;
 *   3. limpa as linhas de venda das abas JAN..DEZ (mantém cabeçalho, fórmulas, menus e formatação;
 *      tira as cores de marcação de PROPOSTA/OPORTUNIDADE) e zera as METAS;
 *   4. passa o ano da planilha para o seguinte.
 * O dashboard lê as abas HIST_<ano> para comparar o ano atual com os anteriores.
 *
 * - virarAno(confirmacao)  confirmacao = o ano atual digitado pela pessoa (ex.: "2026")
 * - getHistorico(ano)      vendas e metas de um ano guardado, no mesmo formato dos meses do dashboard
 *
 * Depende de funções do Code.gs e do Marcacoes.js (mesmo projeto).
 */

const PROP_ANO_ = 'dashboard_ano';
const ABA_METAS_HIST_ = 'HIST_METAS';
const abaHist_ = ano => 'HIST_' + ano;

/** Ano a que a planilha se refere hoje. Na 1ª vez, o ano corrente. */
function anoAtual_() {
  const p = PropertiesService.getScriptProperties();
  const salvo = Number(p.getProperty(PROP_ANO_));
  if (salvo) return salvo;
  const ano = new Date().getFullYear();
  p.setProperty(PROP_ANO_, String(ano));
  return ano;
}

/** Anos que já têm histórico guardado (abas HIST_aaaa), do mais recente para o mais antigo. */
function anosHistorico_(ss) {
  return ss.getSheets().map(s => (s.getName().match(/^HIST_(\d{4})$/) || [])[1]).filter(Boolean)
    .map(Number).sort((a, b) => b - a);
}

function virarAno(confirmacao) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const ano = anoAtual_();
  if (String(confirmacao || '').trim() !== String(ano)) {
    throw new Error(`Para confirmar, digite o ano atual da planilha: ${ano}.`);
  }

  const soltar = travarPlanilha_('a virada do ano');
  try {
    let copia = null;
    // Se uma virada anterior parou no meio, o histórico já está guardado: só termina a limpeza
    if (!ss.getSheetByName(abaHist_(ano))) {
      const meses = CONFIG.ABAS_MESES.map(aba => lerMesPlanilha_(ss, aba));
      copia = copiarPlanilha_(ss, `${ss.getName()} - ${ano} (arquivo)`);   // 1. cópia de segurança
      guardarHistorico_(ss, ano, meses);                                   // 2. histórico na própria planilha
    }
    CONFIG.ABAS_MESES.forEach(aba => limparMes_(ss.getSheetByName(aba)));   // 3. limpa vendas e metas

    PropertiesService.getScriptProperties().setProperty(PROP_ANO_, String(ano + 1));   // 4.
    SpreadsheetApp.flush();
    limparCache();   // os painéis abertos recarregam tudo
    return { anoArquivado: ano, anoNovo: ano + 1, copia: copia ? copia.getUrl() : '' };
  } finally {
    soltar();
  }
}

// ------------------------------------------------------------------ Pasta da cópia de segurança
// Link da pasta do Drive colado em ⚙ Configurações > Virada do ano (guardado nas propriedades do script).
// Sem pasta, a cópia vai para a raiz do Drive de quem executa o script (o dono, no Web App publicado
// como "eu"). A conta que executa precisa poder EDITAR a pasta: link só de visualização não basta.
const PROP_PASTA_ = 'dashboard_pasta_backup';

/** ID da pasta a partir do link (…/folders/ID, …?id=ID) ou do próprio ID. */
function idPasta_(texto) {
  const s = String(texto || '').trim();
  const m = s.match(/\/folders\/([\w-]{10,})/) || s.match(/[?&]id=([\w-]{10,})/) || s.match(/^([\w-]{10,})$/);
  return m ? m[1] : '';
}

/** Pasta configurada: { id, nome, url } ou null. */
function getPastaBackup() {
  const id = PropertiesService.getScriptProperties().getProperty(PROP_PASTA_);
  if (!id) return null;
  try {
    const p = DriveApp.getFolderById(id);
    return { id: id, nome: p.getName(), url: p.getUrl() };
  } catch (e) {
    return { id: id, nome: '', url: 'https://drive.google.com/drive/folders/' + id, erro: 'Sem acesso a essa pasta.' };
  }
}

/** Salva o link da pasta (texto vazio = volta para a raiz do Drive). Devolve getPastaBackup(). */
function salvarPastaBackup(link) {
  const props = PropertiesService.getScriptProperties();
  if (!String(link || '').trim()) { props.deleteProperty(PROP_PASTA_); return null; }
  const id = idPasta_(link);
  if (!id) throw new Error('Não reconheci o link. Cole o link da pasta do Drive (drive.google.com/drive/folders/…).');
  let pasta;
  try { pasta = DriveApp.getFolderById(id); pasta.getName(); }
  catch (e) { throw new Error('Não consegui abrir essa pasta. A conta do script precisa ter acesso de edição a ela.'); }
  props.setProperty(PROP_PASTA_, id);
  return getPastaBackup();
}

/** Cópia da planilha inteira, na pasta configurada (ou na raiz do Drive). Falhou: nada foi apagado ainda. */
function copiarPlanilha_(ss, nome) {
  const id = PropertiesService.getScriptProperties().getProperty(PROP_PASTA_);
  if (!id) return ss.copy(nome);
  try {
    return DriveApp.getFileById(ss.getId()).makeCopy(nome, DriveApp.getFolderById(id));
  } catch (e) {
    throw new Error('Não consegui salvar a cópia na pasta escolhida (' + e.message + '). ' +
      'Confira se a conta do script pode editar a pasta, ou deixe o campo da pasta vazio. Nada foi apagado.');
  }
}

/** Aba HIST_<ano>: 1ª linha com os nomes dos campos, uma linha por venda (só valores). */
function guardarHistorico_(ss, ano, meses) {
  const legenda = new Map(lerLegenda_(ss).map(i => [i.id, i.texto]));
  const vendas = [].concat.apply([], meses.map(m => m.vendas));
  const campos = ['mes'];
  vendas.forEach(v => Object.keys(v).forEach(k => {
    if (k !== 'marcas' && campos.indexOf(k) < 0) campos.push(k);
  }));
  campos.push('marcaProposta', 'marcaOportunidade');

  const linhas = [campos].concat(vendas.map(v => campos.map(k => {
    if (k === 'marcaProposta') return v.marcas && legenda.get(v.marcas.proposta) || '';
    if (k === 'marcaOportunidade') return v.marcas && legenda.get(v.marcas.oportunidade) || '';
    const x = v[k];
    return x === undefined || x === null ? '' : x;
  })));

  const sh = ss.insertSheet(abaHist_(ano), ss.getSheets().length);
  const rng = sh.getRange(1, 1, linhas.length, campos.length);
  // Texto puro nas colunas que não são número: sem isso a planilha transforma "00123" em 123
  // e "2026-01-15" em data
  rng.setNumberFormats(linhas.map(() => campos.map(k => CAMPOS_NUMERICOS.indexOf(k) >= 0 ? '0.00' : '@')));
  rng.setValues(linhas);
  sh.setFrozenRows(1);
  sh.hideSheet();
  sh.protect().setWarningOnly(true).setDescription(`Histórico de ${ano} usado pelo dashboard`);

  // Metas e o RECORRENTE da planilha de cada mês
  let metas = ss.getSheetByName(ABA_METAS_HIST_);
  if (!metas) {
    metas = ss.insertSheet(ABA_METAS_HIST_, ss.getSheets().length);
    metas.getRange(1, 1, 1, 1 + CONFIG.ABAS_MESES.length).setValues([['ANO'].concat(CONFIG.ABAS_MESES)]);
    metas.hideSheet();
  }
  metas.appendRow([ano].concat(CONFIG.ABAS_MESES.map(aba => {
    const m = meses.filter(x => x.aba === aba)[0];
    return m ? m.meta || 0 : 0;
  })));
}

/** Apaga as linhas de venda (mantém fórmulas, menus e formatação) e zera a META da aba. */
function limparMes_(sh) {
  if (!sh) return;
  const info = localizarTabela_(sh);
  if (!info) return;
  const largura = sh.getLastColumn();
  const n = info.linhaFim - info.linhaCabecalho - 1;   // linhas entre o cabeçalho e "Subtotais"
  if (n > 0) {
    // Apaga só as células sem fórmula (clearContent: mantém formatação e menus). Não reescreve as
    // fórmulas: com a linha vazia, o resultado delas (ex.: GSN puxado do ESN) pode não estar no menu
    // suspenso da célula, e aí a planilha recusa a gravação ("viola as regras de validação").
    const ini = info.linhaCabecalho + 1;
    const formulas = sh.getRange(ini, 1, n, largura).getFormulas();
    const faixas = [];
    for (let c = 0; c < largura; c++) {
      let r = 0;
      while (r < n) {
        if (formulas[r][c]) { r++; continue; }
        const de = r;
        while (r < n && !formulas[r][c]) r++;
        faixas.push(colunaA1_(c + 1) + (ini + de) + ':' + colunaA1_(c + 1) + (ini + r - 1));
      }
    }
    if (faixas.length) sh.getRangeList(faixas).clearContent();
    ['proposta', 'oportunidade'].forEach(c => {
      if (info.col[c] !== undefined) {
        sh.getRange(info.linhaCabecalho + 1, info.col[c] + 1, n, 1).setBackground(null).setFontWeight('normal');
      }
    });
  }
  const values = sh.getDataRange().getValues();
  const celula = celulaAoLado_(values, info.linhaFim - 1, 'META');
  if (celula) {
    const meta = sh.getRange(celula.linha, celula.coluna);
    if (!meta.getFormula()) meta.setValue(0);
  }
}

/** 1 -> A, 27 -> AA */
function colunaA1_(n) {
  let s = '';
  for (; n > 0; n = Math.floor((n - 1) / 26)) s = String.fromCharCode(65 + (n - 1) % 26) + s;
  return s;
}

/** Vendas e metas de um ano guardado: { ano, meses: [{ aba, ordem, existe, meta, vendas }] }. */
function getHistorico(ano) {
  ano = Number(ano);
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sh = ss.getSheetByName(abaHist_(ano));
  if (!sh) throw new Error(`Não há histórico de ${ano} nesta planilha.`);

  const values = sh.getDataRange().getValues();
  const campos = values[0].map(String);
  const fuso = Session.getScriptTimeZone();
  const vendas = values.slice(1).filter(l => l.some(x => x !== '')).map(l => {
    const v = {};
    campos.forEach((k, i) => {
      const x = l[i];
      if (CAMPOS_NUMERICOS.indexOf(k) >= 0) v[k] = numero_(x);
      else if (x instanceof Date) v[k] = Utilities.formatDate(x, fuso, 'yyyy-MM-dd');
      else v[k] = String(x === null || x === undefined ? '' : x).trim();
    });
    return v;
  });

  const metas = {};
  const mh = ss.getSheetByName(ABA_METAS_HIST_);
  if (mh) {
    const mv = mh.getDataRange().getValues();
    const linha = mv.filter(l => Number(l[0]) === ano).pop();
    if (linha) mv[0].forEach((aba, i) => { if (i) metas[String(aba)] = numero_(linha[i]); });
  }

  return {
    ano: ano,
    meses: CONFIG.ABAS_MESES.map((aba, i) => ({
      aba: aba, ordem: i, existe: true, meta: metas[aba] || 0,
      vendas: vendas.filter(v => v.mes === aba)
    }))
  };
}

// ------------------------------------------------------------------ Restaurar de uma cópia
// ⚙ Configurações > Restaurar de uma cópia: a pessoa cola o link de uma planilha (ex.: a cópia
// "<nome> - 2026 (arquivo)" feita na virada) e as abas JAN..DEZ desta planilha voltam a ter as
// vendas, metas e cores de marcação dela.
//   - lerBackup(link)        confere o arquivo e conta as vendas de cada mês (nada é alterado)
//   - restaurarBackup(link)  faz uma cópia de segurança desta planilha e restaura
// As colunas são casadas pelo nome do cabeçalho; colunas com fórmula nesta planilha não são
// tocadas (elas recalculam). O ano da planilha volta a ser o da cópia e o HIST desse ano é
// apagado: as vendas dele estão de novo nas abas e a próxima virada guarda tudo outra vez.

/** ID da planilha a partir do link (…/spreadsheets/d/ID/…, ?id=ID) ou do próprio ID. */
function idPlanilha_(texto) {
  const s = String(texto || '').trim();
  const m = s.match(/\/spreadsheets\/d\/([\w-]{20,})/) || s.match(/[?&]id=([\w-]{20,})/) || s.match(/^([\w-]{20,})$/);
  return m ? m[1] : '';
}

function abrirBackup_(link) {
  const id = idPlanilha_(link);
  if (!id) throw new Error('Não reconheci o link. Cole o link da planilha (docs.google.com/spreadsheets/d/…).');
  if (id === SpreadsheetApp.getActiveSpreadsheet().getId()) {
    throw new Error('Esse é o link desta mesma planilha. Cole o link da cópia que você quer restaurar.');
  }
  try { return SpreadsheetApp.openById(id); }
  catch (e) { throw new Error('Não consegui abrir essa planilha. A conta do script precisa ter acesso a ela.'); }
}

/** Ano no nome da cópia feita pela virada ("… - 2026 (arquivo)"); 0 se não tiver. */
function anoDoBackup_(src) {
  const m = String(src.getName()).match(/(\d{4})\s*\(arquivo\)\s*$/);
  return m ? Number(m[1]) : 0;
}

/** Linhas de venda de uma aba da cópia: { values, cab, fim, linhas (índices 0-based), meta }. */
function vendasDoBackup_(sh) {
  const values = sh.getDataRange().getValues();
  const cab = lerCabecalho_(values);
  if (!cab) return null;
  const chaves = ['razaoSocial', 'proposta', 'codCliente', 'oportunidade'].filter(k => cab.col[k] !== undefined);
  let fim = values.length;
  const linhas = [];
  for (let r = cab.linha + 1; r < values.length; r++) {
    if (ehLinhaFim_(values[r])) { fim = r; break; }
    if (chaves.some(k => String(values[r][cab.col[k]] === null ? '' : values[r][cab.col[k]]).trim() !== '')) linhas.push(r);
  }
  return { values: values, cab: cab, fim: fim, linhas: linhas, meta: valorAoLado_(values, fim, 'META') };
}

/** Chamado pelo painel antes de restaurar: o que tem na cópia. */
function lerBackup(link) {
  const src = abrirBackup_(link);
  const meses = CONFIG.ABAS_MESES.map(aba => {
    const sh = src.getSheetByName(aba);
    const b = sh && vendasDoBackup_(sh);
    return { aba: aba, existe: !!b, vendas: b ? b.linhas.length : 0, meta: b ? b.meta : 0 };
  });
  return {
    nome: src.getName(), url: src.getUrl(),
    ano: anoDoBackup_(src) || anoAtual_(), anoAtual: anoAtual_(),
    meses: meses, total: meses.reduce((s, m) => s + m.vendas, 0)
  };
}

function restaurarBackup(link) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const src = abrirBackup_(link);
  const dados = CONFIG.ABAS_MESES.map(aba => {
    const sh = src.getSheetByName(aba);
    return { aba: aba, shSrc: sh, b: sh ? vendasDoBackup_(sh) : null };
  });
  if (!dados.some(d => d.b)) throw new Error('Essa planilha não tem as abas JAN a DEZ com o cabeçalho de vendas.');

  const soltar = travarPlanilha_('a restauração de uma cópia');
  try {
    // Antes de mexer: cópia desta planilha como está agora (se der errado, nada foi alterado)
    const quando = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd HH-mm');
    const seguranca = copiarPlanilha_(ss, `${ss.getName()} - antes de restaurar (${quando})`);

    const avisos = [], meses = [];
    dados.forEach(d => {
      const sh = ss.getSheetByName(d.aba);
      if (!sh || !d.b) return;   // mês que não está na cópia: fica como está
      meses.push({ aba: d.aba, vendas: restaurarMes_(sh, d.shSrc, d.b, avisos) });
    });

    // A planilha volta a ser do ano da cópia; o HIST desse ano sai (as vendas estão nas abas de novo)
    const ano = anoDoBackup_(src) || anoAtual_();
    PropertiesService.getScriptProperties().setProperty(PROP_ANO_, String(ano));
    apagarHistorico_(ss, ano);

    SpreadsheetApp.flush();
    limparCache();
    return {
      nome: src.getName(), ano: ano, meses: meses,
      total: meses.reduce((s, m) => s + m.vendas, 0),
      avisos: avisos.slice(0, 20), qtdAvisos: avisos.length,
      seguranca: seguranca.getUrl()
    };
  } finally {
    soltar();
  }
}

const ERRO_PLANILHA_ = /^#(N\/A|REF!|VALUE!|DIV\/0!|NAME\?|NUM!|NULL!|ERROR!)/;

/** Limpa o mês e escreve as vendas da cópia. Devolve quantas vendas foram restauradas. */
function restaurarMes_(sh, shSrc, b, avisos) {
  limparMes_(sh);
  let info = localizarTabela_(sh);
  if (!info) { avisos.push(`${sh.getName()}: cabeçalho não encontrado, mês não restaurado`); return 0; }

  // META
  if (b.meta) {
    const cel = celulaAoLado_(sh.getDataRange().getValues(), info.linhaFim - 1, 'META');
    if (cel) { const r = sh.getRange(cel.linha, cel.coluna); if (!r.getFormula()) r.setValue(b.meta); }
  }
  const n = b.linhas.length;
  if (!n) return 0;

  // Colunas casadas pelo nome do cabeçalho: [coluna na cópia, coluna aqui] (0-based)
  const largura = sh.getLastColumn();
  const aqui = {};
  info.cabecalho.forEach((h, c) => { const k = normalizar_(h); if (k && !(k in aqui)) aqui[k] = c; });
  const pares = [], usados = {};
  b.values[b.cab.linha].forEach((h, c) => {
    const k = normalizar_(h);
    if (k && k in aqui && !usados[k]) { usados[k] = 1; pares.push([c, aqui[k]]); }
  });

  const destino = garantirLinhas_(sh, info, n);
  info = localizarTabela_(sh);

  // Cores de marcação de PROPOSTA e OPORTUNIDADE na cópia
  const ini = b.cab.linha + 1, qtd = Math.max(1, b.fim - ini);
  const cores = {};
  ['proposta', 'oportunidade'].forEach(campo => {
    const cs = b.cab.col[campo], cd = info.col[campo];
    if (cs === undefined || cd === undefined) return;
    const rng = shSrc.getRange(ini + 1, cs + 1, qtd, 1);
    cores[campo] = { cd: cd, fundos: rng.getBackgrounds(), pesos: rng.getFontWeights() };
  });

  // Menus suspensos das linhas restauradas ficam "aceitar valor inválido" só durante a gravação:
  // um valor antigo da cópia que não está mais no menu (ex.: status ou ESN que saiu da lista) não
  // derruba a restauração. A planilha acusa a recusa só depois, numa leitura seguinte, então um
  // try/catch em volta do setValues não pega. No fim as regras originais voltam (a célula com valor
  // fora do menu fica com o aviso vermelho) e essas células vão para `avisos`.
  const r0 = Math.min.apply(null, destino), r1 = Math.max.apply(null, destino);
  const regiao = sh.getRange(r0, 1, r1 - r0 + 1, largura);
  const regras = regiao.getDataValidations();
  const comRegra = regras.some(l => l.some(Boolean));
  if (comRegra) regiao.setDataValidations(regras.map(l => l.map(v => v ? v.copy().setAllowInvalid(true).build() : null)));
  try {
    gravarLinhasRestauradas_(sh, b, destino, pares, largura, cores, ini);
  } finally {
    if (comRegra) regiao.setDataValidations(regras);
  }
  if (comRegra) foraDoMenu_(sh, r0, regiao.getValues(), regras, avisos);
  return n;
}

/** Grava as vendas da cópia nas linhas `destino`, em trechos de linhas seguidas (normalmente um só). */
function gravarLinhasRestauradas_(sh, b, destino, pares, largura, cores, ini) {
  const n = destino.length;
  const valor = (r, cs) => {
    const v = b.values[r][cs];
    return v === null || ERRO_PLANILHA_.test(String(v)) ? '' : v;
  };
  for (let i = 0; i < n;) {
    let j = i;
    while (j + 1 < n && destino[j + 1] === destino[j] + 1) j++;
    const linha0 = destino[i], origem = b.linhas.slice(i, j + 1), m = origem.length;
    const formulas = sh.getRange(linha0, 1, m, largura).getFormulas();

    // Colunas sem fórmula aqui: blocos de colunas vizinhas numa gravação só
    const livres = pares.filter(([, cd]) => cd < largura && formulas.every(l => !l[cd])).sort((x, y) => x[1] - y[1]);
    for (let k = 0; k < livres.length;) {
      let f = k;
      while (f + 1 < livres.length && livres[f + 1][1] === livres[f][1] + 1) f++;
      const cols = livres.slice(k, f + 1);
      sh.getRange(linha0, cols[0][1] + 1, m, cols.length).setValues(origem.map(r => cols.map(([cs]) => valor(r, cs))));
      k = f + 1;
    }
    // Colunas com fórmula em parte das linhas: só as células sem fórmula
    pares.filter(([, cd]) => cd < largura && formulas.some(l => l[cd]) && formulas.some(l => !l[cd])).forEach(([cs, cd]) => {
      origem.forEach((r, x) => {
        const v = valor(r, cs);
        if (!formulas[x][cd] && v !== '') sh.getRange(linha0 + x, cd + 1).setValue(v);
      });
    });
    // Cores
    Object.keys(cores).forEach(campo => {
      const c = cores[campo], idx = origem.map(r => r - ini);
      sh.getRange(linha0, c.cd + 1, m, 1)
        .setBackgrounds(idx.map(x => [SEM_COR_.indexOf(String(c.fundos[x][0]).toLowerCase()) >= 0 ? null : c.fundos[x][0]]))
        .setFontWeights(idx.map(x => [c.pesos[x][0]]));
    });
    i = j + 1;
  }
}

/** Células com menu suspenso (lista de itens / de um intervalo) cujo valor não está no menu. */
function foraDoMenu_(sh, r0, valores, regras, avisos) {
  const C = SpreadsheetApp.DataValidationCriteria;
  const chave = s => String(s).trim().replace(/s+/g, ' ').toUpperCase();
  regras.forEach((l, i) => l.forEach((regra, c) => {
    const v = valores[i][c];
    if (!regra || v === '' || v === null || regra.getAllowInvalid()) return;
    const tipo = regra.getCriteriaType(), args = regra.getCriteriaValues();
    let opcoes;
    if (tipo === C.VALUE_IN_LIST) opcoes = args[0] || [];
    else if (tipo === C.VALUE_IN_RANGE && args[0]) {
      const k = args[0].getSheet().getName() + '!' + args[0].getA1Notation();
      opcoes = MEMO_MENU_[k] || (MEMO_MENU_[k] = [].concat.apply([], args[0].getDisplayValues()));
    } else return;
    if (opcoes.some(o => chave(o) === chave(v))) return;
    avisos.push(`${sh.getName()}!${colunaA1_(c + 1)}${r0 + i}: "${v}" não está no menu`);
  }));
}

/** Tira o ano do histórico (aba HIST_<ano> e a linha dele em HIST_METAS). */
function apagarHistorico_(ss, ano) {
  const sh = ss.getSheetByName(abaHist_(ano));
  if (sh) ss.deleteSheet(sh);
  const metas = ss.getSheetByName(ABA_METAS_HIST_);
  if (!metas) return;
  const v = metas.getDataRange().getValues();
  for (let r = v.length - 1; r >= 1; r--) if (Number(v[r][0]) === ano) metas.deleteRow(r + 1);
}
