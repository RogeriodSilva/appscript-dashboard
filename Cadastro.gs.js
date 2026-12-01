/**
 * Cadastro de vendas pelo dashboard
 * ---------------------------------
 * - getFormularioConfig(): colunas da aba modelo (JAN), quais têm fórmula e as listas da aba LISTA.
 * - salvarVendas(registros): grava 1 ou várias vendas na aba do mês, nas primeiras linhas
 *   vazias antes de "Subtotais" (insere linhas se precisar). Células com fórmula nunca são
 *   sobrescritas.
 * - atualizarVenda(aba, linha, original, alteracoes): edita uma venda existente (duplo clique
 *   na tabela), só se a linha ainda for a mesma que o dashboard leu.
 * - gerarModeloImportacao(): gera um .xlsx com as abas "Dados" (mesmas colunas de JAN..DEZ +
 *   coluna MÊS) e "LISTA" (valores atuais), com dropdowns e a fórmula do SAASTIZADO.
 *
 * Depende de funções do Code.gs (mesmo projeto).
 */

const CAMPOS_OBRIGATORIOS = ['mes', 'razaoSocial'];

function getFormularioConfig() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  return {
    colunas: colunasModelo_(ss),
    listas: lerListas_(ss),
    hierarquia: lerHierarquia_(ss),     // ao escolher o ESN, o formulário preenche o GSN
    listasPorCampo: LISTAS_POR_CAMPO,
    camposNumericos: CAMPOS_NUMERICOS,
    camposData: CAMPOS_DATA,
    obrigatorios: CAMPOS_OBRIGATORIOS,
    divisorCdu: CONFIG.DIVISOR_CDU,
    meses: CONFIG.ABAS_MESES.filter(a => ss.getSheetByName(a))
  };
}

/**
 * registros: [{ mes: 'JAN', razaoSocial: '...', cdu: 1000, dataChegada: '2026-01-15', ... }]
 * Retorna { inseridos, porMes: { JAN: 2, ... } }.
 */
function salvarVendas(registros) {
  if (!Array.isArray(registros)) registros = [registros];
  if (!registros.length) throw new Error('Nenhuma linha para inserir.');

  const ss = SpreadsheetApp.getActiveSpreadsheet();

  // Validação
  registros.forEach((r, i) => {
    r.mes = String(r.mes || '').trim().toUpperCase();
    const faltando = CAMPOS_OBRIGATORIOS.filter(c => !String(r[c] || '').trim());
    if (faltando.length) throw new Error(`Linha ${i + 1}: preencha ${faltando.join(', ')}.`);
    if (CONFIG.ABAS_MESES.indexOf(r.mes) < 0 || !ss.getSheetByName(r.mes)) {
      throw new Error(`Linha ${i + 1}: mês "${r.mes}" inválido.`);
    }
  });

  // Evita que duas pessoas gravem na mesma linha ao mesmo tempo
  const lock = LockService.getDocumentLock();
  lock.waitLock(30000);
  try {
    const porMes = {};
    registros.forEach(r => (porMes[r.mes] = porMes[r.mes] || []).push(r));

    Object.keys(porMes).forEach(aba => {
      const sh = ss.getSheetByName(aba);
      const info = localizarTabela_(sh);
      if (!info) throw new Error('Não encontrei o cabeçalho na aba ' + aba);

      const lista = porMes[aba];
      const linhas = garantirLinhas_(sh, info, lista.length);
      const largura = sh.getLastColumn();

      lista.forEach((r, i) => {
        const linha = linhas[i];
        const formulas = sh.getRange(linha, 1, 1, largura).getFormulas()[0];
        const porColuna = {};
        Object.keys(info.col).forEach(campo => {
          if (!(campo in r)) return;
          porColuna[info.col[campo]] = converter_(campo, r[campo]);
        });
        escreverBlocos_(sh, linha, porColuna, formulas);   // pula células com fórmula
      });
    });

    SpreadsheetApp.flush();
    limparCache();
    const resumo = {};
    Object.keys(porMes).forEach(a => (resumo[a] = porMes[a].length));
    return { inseridos: registros.length, porMes: resumo };
  } finally {
    lock.releaseLock();
  }
}

/**
 * Edita uma venda já gravada (duplo clique na tabela do dashboard).
 *  aba, linha: onde a venda está (vêm de getDashboardData: v.mes e v.linha).
 *  original:   a venda como o dashboard a leu. Se a linha da planilha não bater mais com ela
 *              (alguém inseriu/apagou linhas ou editou a venda), nada é gravado — evita
 *              sobrescrever a linha errada.
 *  alteracoes: só os campos alterados { campo: novoValor }. Células com fórmula nunca são escritas.
 */
function atualizarVenda(aba, linha, original, alteracoes) {
  aba = String(aba || '').trim().toUpperCase();
  linha = Number(linha);
  if (CONFIG.ABAS_MESES.indexOf(aba) < 0) throw new Error(`Mês "${aba}" inválido.`);
  if (!Number.isInteger(linha) || linha < 1) throw new Error('Linha inválida.');
  if (!original || !alteracoes || !Object.keys(alteracoes).length) throw new Error('Nenhuma alteração para gravar.');
  if ('razaoSocial' in alteracoes && !String(alteracoes.razaoSocial || '').trim()) {
    throw new Error('Preencha a razão social.');
  }

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sh = ss.getSheetByName(aba);
  if (!sh) throw new Error(`A aba ${aba} não existe.`);

  const lock = LockService.getDocumentLock();
  lock.waitLock(30000);
  try {
    const info = localizarTabela_(sh);
    if (!info) throw new Error('Não encontrei o cabeçalho na aba ' + aba);
    if (linha <= info.linhaCabecalho || linha >= info.linhaFim) {
      throw new Error('Essa venda não está mais nessa posição da planilha. Clique em "Atualizar dados" e tente de novo.');
    }

    const largura = sh.getLastColumn();
    const faixa = sh.getRange(linha, 1, 1, largura);
    const atual = lerLinha_(faixa.getValues()[0], info.col);
    const diferentes = Object.keys(atual).filter(c => !mesmoValor_(c, atual[c], original[c]));
    if (diferentes.length) {
      throw new Error('Essa venda foi alterada na planilha depois que o dashboard carregou. ' +
                      'Clique em "Atualizar dados" e edite de novo.');
    }

    const porColuna = {};
    Object.keys(alteracoes).forEach(campo => {
      if (info.col[campo] === undefined) return;          // campo que não existe nessa aba
      porColuna[info.col[campo]] = converter_(campo, alteracoes[campo]);
    });
    escreverBlocos_(sh, linha, porColuna, faixa.getFormulas()[0]);   // pula células com fórmula

    SpreadsheetApp.flush();
    limparCache();
    return { aba: aba, linha: linha, campos: Object.keys(porColuna).length };
  } finally {
    lock.releaseLock();
  }
}

/** Compara dois valores de um campo do jeito que o dashboard os enxerga (número x texto). */
function mesmoValor_(campo, a, b) {
  if (CAMPOS_NUMERICOS.indexOf(campo) >= 0) return Math.abs((Number(a) || 0) - (Number(b) || 0)) < 1e-9;
  return String(a === null || a === undefined ? '' : a).trim() === String(b === null || b === undefined ? '' : b).trim();
}

/** Gera o modelo .xlsx e devolve em base64 para o navegador baixar. */
function gerarModeloImportacao() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const cfg = getFormularioConfig();
  const tmp = SpreadsheetApp.create('Modelo importação vendas (temporário)');
  const tmpId = tmp.getId();

  try {
    const dados = tmp.getSheets()[0].setName('Dados');
    const lista = tmp.insertSheet('LISTA');
    const LINHAS = 300;

    // ---- LISTA (cópia dos valores atuais)
    const src = ss.getSheetByName(CONFIG.ABA_LISTA);
    const colListaPorChave = {};
    if (src) {
      const lv = src.getDataRange().getValues();
      // ESNs/GSNs/GESNs: no modelo, a coluna da LISTA recebe os nomes da aba HIERARQUIA
      Object.keys(cfg.listas).forEach(chave => {
        const l = cfg.listas[chave];
        const c = lv[0].findIndex(h => normalizar_(h) === chave);
        if (l.origem !== 'HIERARQUIA' || c < 0) return;
        while (lv.length < l.itens.length + 1) lv.push(lv[0].map(() => ''));
        for (let r = 1; r < lv.length; r++) lv[r][c] = l.itens[r - 1] || '';
      });
      lista.getRange(1, 1, lv.length, lv[0].length).setValues(lv);
      lista.getRange(1, 1, 1, lv[0].length).setFontWeight('bold').setBackground('#1e3a5f').setFontColor('#ffffff');
      lv[0].forEach((h, c) => {
        const n = normalizar_(h);
        if (!n) return;
        let ultima = 1;
        for (let r = 1; r < lv.length; r++) if (String(lv[r][c]).trim()) ultima = r + 1;
        colListaPorChave[n] = { col: c + 1, ultima: ultima };
      });
      lista.setFrozenRows(1);
    }

    // ---- Dados: MÊS + colunas da aba modelo que a pessoa preenche.
    // Colunas com fórmula (ex.: SAASTIZADO) ficam de fora: a importação as ignora e a planilha as calcula.
    const colunas = cfg.colunas.filter(c => !c.formula);
    const titulos = ['MÊS'].concat(colunas.map(c => c.titulo));
    dados.getRange(1, 1, 1, titulos.length).setValues([titulos])
      .setFontWeight('bold').setBackground('#1e3a5f').setFontColor('#ffffff').setWrap(true);
    dados.setFrozenRows(1);

    // Dropdown de mês
    dados.getRange(2, 1, LINHAS, 1).setDataValidation(
      SpreadsheetApp.newDataValidation().requireValueInList(cfg.meses, true).setAllowInvalid(false).build());

    const colDe = {};  // campo -> nº da coluna em Dados
    colunas.forEach((c, i) => (colDe[c.campo] = i + 2));

    colunas.forEach(c => {
      const col = colDe[c.campo];
      const rng = dados.getRange(2, col, LINHAS, 1);

      const chave = LISTAS_POR_CAMPO[c.campo];
      if (chave && colListaPorChave[chave] && colListaPorChave[chave].ultima > 1) {
        const l = colListaPorChave[chave];
        rng.setDataValidation(SpreadsheetApp.newDataValidation()
          .requireValueInRange(lista.getRange(2, l.col, l.ultima - 1, 1), true)
          .setAllowInvalid(true).build());
      }
      if (CAMPOS_NUMERICOS.indexOf(c.campo) >= 0) rng.setNumberFormat('#,##0.00');
      if (CAMPOS_DATA.indexOf(c.campo) >= 0) rng.setNumberFormat('dd/mm/yyyy');
      if (c.formula) {
        dados.getRange(1, col).setBackground('#64748b').setNote('Calculado automaticamente — não preencha.');
        rng.setBackground('#f1f5f9');
      }
    });

    // Fórmula do SAASTIZADO para o usuário ver o resultado
    if (colDe.saastizado) {
      const ref = campo => colDe[campo] ? `R[0]C[${colDe[campo] - colDe.saastizado}]` : '0';
      const f = `=IF(${ref('razaoSocial')}="";"";${ref('cdu')}/${CONFIG.DIVISOR_CDU}+${ref('sms')}+${ref('saas')}+${ref('cloud')}+${ref('servRecorrente')})`
        .replace(/;/g, ',');
      dados.getRange(2, colDe.saastizado, LINHAS, 1).setFormulaR1C1(f);
    }

    dados.setColumnWidths(1, titulos.length, 140);
    dados.getRange(1, 1, 1, titulos.length).setVerticalAlignment('middle');
    dados.setRowHeight(1, 42);
    SpreadsheetApp.flush();

    const url = 'https://docs.google.com/spreadsheets/d/' + tmpId + '/export?format=xlsx';
    const blob = UrlFetchApp.fetch(url, { headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() } }).getBlob();
    return { nome: 'modelo_importacao_vendas.xlsx', base64: Utilities.base64Encode(blob.getBytes()) };
  } finally {
    DriveApp.getFileById(tmpId).setTrashed(true);   // apaga a planilha temporária
  }
}

// ------------------------------------------------------------------ auxiliares

/**
 * Colunas reconhecidas da aba modelo, na ordem da planilha:
 * [{ campo, titulo, formula }] — formula = true quando a 1ª linha de dados tem fórmula.
 */
function colunasModelo_(ss) {
  const modelo = abaModelo_(ss);
  const info = localizarTabela_(modelo);
  if (!info) throw new Error('Não encontrei o cabeçalho na aba ' + modelo.getName());

  const formulas = modelo.getRange(info.linhaCabecalho + 1, 1, 1, modelo.getLastColumn()).getFormulas()[0];
  return Object.keys(info.col)
    .sort((a, b) => info.col[a] - info.col[b])
    .map(campo => ({
      campo: campo,
      titulo: String(info.cabecalho[info.col[campo]]).replace(/\s+/g, ' ').trim(),
      formula: !!formulas[info.col[campo]]
    }));
}

function abaModelo_(ss) {
  const m = ss.getSheetByName(CONFIG.ABA_MODELO);
  if (m) return m;
  for (const a of CONFIG.ABAS_MESES) { const s = ss.getSheetByName(a); if (s) return s; }
  throw new Error('Nenhuma aba de mês encontrada.');
}

function converter_(campo, v) {
  if (v === null || v === undefined) return '';
  if (CAMPOS_NUMERICOS.indexOf(campo) >= 0) return v === '' ? '' : (typeof v === 'number' ? v : numero_(v));
  if (CAMPOS_DATA.indexOf(campo) >= 0) {
    const m = String(v).match(/^(\d{4})-(\d{2})-(\d{2})/);
    return m ? new Date(+m[1], +m[2] - 1, +m[3]) : String(v);
  }
  return String(v).trim();
}