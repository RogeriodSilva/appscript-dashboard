/**
 * Configurações do dashboard (botão ⚙ no cabeçalho)
 * -------------------------------------------------
 * - salvarMeta(aba, valor): grava a META do mês na célula à direita do rótulo "META",
 *   no bloco abaixo da linha "Subtotais" — a mesma célula que o dashboard lê.
 * - adicionarItemLista(chave, valor) / removerItemLista(chave, valor): altera uma coluna
 *   da aba LISTA. `chave` é o cabeçalho da coluna normalizado (ex.: "ESNS"), igual ao
 *   usado em lerListas_. Devolvem a lista atualizada: { nome, itens }.
 *
 * Depende de funções do Code.gs (mesmo projeto).
 */

function salvarMeta(aba, valor) {
  aba = String(aba || '').trim().toUpperCase();250
  if (CONFIG.ABAS_MESES.indexOf(aba) < 0) throw new Error(`Mês "${aba}" inválido.`);

  const meta = Number(valor);
  if (valor === '' || valor === null || !isFinite(meta) || meta < 0) throw new Error('Valor da meta inválido.');

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sh = ss.getSheetByName(aba);
  if (!sh) throw new Error(`A aba ${aba} não existe.`);

  const lock = LockService.getDocumentLock();
  lock.waitLock(30000);
  try {
    const info = localizarTabela_(sh);
    if (!info) throw new Error('Não encontrei o cabeçalho na aba ' + aba);

    const values = sh.getDataRange().getValues();
    const celula = celulaAoLado_(values, info.linhaFim - 1, 'META');
    if (!celula) throw new Error(`Não encontrei a célula "META" abaixo de "Subtotais" na aba ${aba}.`);

    const rng = sh.getRange(celula.linha, celula.coluna);
    if (rng.getFormula()) {
      throw new Error(`A META da aba ${aba} é calculada por fórmula (${rng.getA1Notation()}). Altere direto na planilha.`);
    }
    rng.setValue(meta);

    // meses: o mês relido (o painel troca só ele, sem recarregar tudo)
    return Object.assign({ aba: aba, meta: meta, celula: rng.getA1Notation() }, relerMeses_(ss, [aba]));
  } finally {
    lock.releaseLock();
  }
}

// ------------------------------------------------------------------ Aba LISTA

/** Acrescenta `valor` no fim da coluna (logo abaixo do último item preenchido). */
function adicionarItemLista(chave, valor) {
  valor = String(valor || '').trim();
  if (!valor) throw new Error('Informe o item a adicionar.');
  if (valor.length > 200) throw new Error('O item pode ter no máximo 200 caracteres.');

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const lock = LockService.getDocumentLock();
  lock.waitLock(30000);
  try {
    const { sh, col, valores } = colunaLista_(ss, chave);
    if (valores.some(v => String(v).trim().toUpperCase() === valor.toUpperCase())) {
      throw new Error(`"${valor}" já existe nessa lista.`);
    }
    let ultima = 0;                                   // nº de linhas até o último item preenchido
    valores.forEach((v, i) => { if (String(v).trim()) ultima = i + 1; });
    const linha = ultima + 2;                         // +1 do cabeçalho, +1 para a próxima linha
    if (linha > sh.getMaxRows()) sh.insertRowsAfter(sh.getMaxRows(), 1);
    sh.getRange(linha, col).setValue(valor);

    SpreadsheetApp.flush();
    limparCache();
    return listaAtualizada_(ss, chave);
  } finally {
    lock.releaseLock();
  }
}

/**
 * Remove `valor` da coluna e sobe os itens de baixo, sem inserir/excluir linhas
 * (assim não mexe nas outras colunas nem nas referências da planilha).
 */
function removerItemLista(chave, valor) {
  valor = String(valor || '').trim();
  if (!valor) throw new Error('Selecione o item a remover.');

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const lock = LockService.getDocumentLock();
  lock.waitLock(30000);
  try {
    const { sh, col, nome } = colunaLista_(ss, chave);
    const n = sh.getLastRow() - 1;
    if (n < 1) throw new Error(`"${valor}" não está na lista ${nome}.`);

    const rng = sh.getRange(2, col, n, 1);
    if (rng.getFormulas().some(f => f[0])) {
      throw new Error(`A coluna ${nome} da LISTA tem fórmulas. Altere direto na planilha.`);
    }
    const atuais = rng.getValues();
    const resto = atuais.filter(r => String(r[0]).trim() !== valor);
    if (resto.length === atuais.length) throw new Error(`"${valor}" não está na lista ${nome}.`);
    while (resto.length < atuais.length) resto.push(['']);
    rng.setValues(resto);

    SpreadsheetApp.flush();
    limparCache();
    return listaAtualizada_(ss, chave);
  } finally {
    lock.releaseLock();
  }
}

/** Aba LISTA + nº da coluna (1-based) cujo cabeçalho normalizado é `chave` + valores da linha 2 em diante. */
function colunaLista_(ss, chave) {
  const atual = lerListas_(ss)[chave];
  if (atual && atual.origem === 'HIERARQUIA') {
    throw new Error(`${atual.nome} vêm da aba ${CONFIG.ABAS_HIERARQUIA[0]}. Altere direto nela.`);
  }
  const sh = ss.getSheetByName(CONFIG.ABA_LISTA);
  if (!sh) throw new Error(`A aba ${CONFIG.ABA_LISTA} não existe.`);
  const largura = sh.getLastColumn();
  const cabecalho = largura ? sh.getRange(1, 1, 1, largura).getValues()[0] : [];
  const c = cabecalho.findIndex(h => String(h).trim() && normalizar_(h) === chave);
  if (c < 0) throw new Error(`Coluna "${chave}" não encontrada na aba ${CONFIG.ABA_LISTA}. Recarregue o dashboard.`);
  const n = sh.getLastRow() - 1;
  const valores = n > 0 ? sh.getRange(2, c + 1, n, 1).getValues().map(r => r[0]) : [];
  return { sh: sh, col: c + 1, nome: String(cabecalho[c]).trim(), valores: valores };
}

function listaAtualizada_(ss, chave) {
  const lista = lerListas_(ss)[chave];
  if (!lista) throw new Error('Lista não encontrada depois de gravar. Recarregue o dashboard.');
  return lista;
}

// ------------------------------------------------------------------ auxiliares

/**
 * Posição (1-based) da célula com o valor do rótulo: a 1ª célula preenchida à direita dele,
 * ou a célula logo ao lado quando ainda está vazia. Mesma regra de leitura de valorAoLado_.
 */
function celulaAoLado_(values, inicio, rotulo) {
  for (let r = Math.max(0, inicio); r < values.length; r++) {
    for (let c = 0; c < values[r].length; c++) {
      if (normalizar_(values[r][c]) !== rotulo) continue;
      for (let k = c + 1; k < values[r].length; k++) {
        if (values[r][k] !== '' && values[r][k] !== null) return { linha: r + 1, coluna: k + 1 };
      }
      return { linha: r + 1, coluna: c + 2 };
    }
  }
  return null;
}
