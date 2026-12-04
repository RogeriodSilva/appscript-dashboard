/**
 * Marcações de conferência nas colunas PROPOSTA e OPORTUNIDADE
 * -------------------------------------------------------------
 * A planilha marca a conferência de cada venda pintando a célula de PROPOSTA ou de OPORTUNIDADE
 * (cor de fundo + negrito). O significado de cada cor está na tabela "LEGENDA" da própria planilha:
 *
 *   LEGENDA
 *   [PROPOSTA]      Valor correto no Tracking      <- a célula da esquerda tem a cor/negrito usados
 *   [OPORTUNIDADE]  Valor ajustado no MasterCRM
 *
 * Nada de cor fica fixo no código: a legenda é lida da planilha (mudou a cor lá, muda aqui).
 *
 * - lerLegenda_(ss): [{ id, campo: 'proposta'|'oportunidade', cor: '#rrggbb', negrito, texto }]
 * - marcasDoMes_(sheet, cab, fim, vendas): põe v.marcas = { proposta: id, oportunidade: id } nas vendas
 * - marcarVenda(aba, linha, campo, id, conferencia): pinta a célula da venda (id vazio = tira a marcação)
 *
 * Depende de funções do Code.gs (mesmo projeto).
 */

const CAMPOS_MARCA_ = { PROPOSTA: 'proposta', OPORTUNIDADE: 'oportunidade' };
let LEGENDA_MEMO_ = null;   // lida uma vez por execução

function lerLegenda_(ss) {
  if (LEGENDA_MEMO_) return LEGENDA_MEMO_;
  LEGENDA_MEMO_ = [];
  const achada = ss.createTextFinder('LEGENDA').matchEntireCell(true).matchCase(false).findNext();
  if (!achada) return LEGENDA_MEMO_;

  // Bloco abaixo do título: até 20 linhas, de 4 colunas à esquerda a 4 à direita
  const sh = achada.getSheet();
  const c0 = Math.max(1, achada.getColumn() - 4);
  const largura = Math.min(sh.getMaxColumns() - c0 + 1, achada.getColumn() - c0 + 5);
  const linhas = Math.min(20, sh.getMaxRows() - achada.getRow());
  if (linhas < 1 || largura < 1) return LEGENDA_MEMO_;
  const rng = sh.getRange(achada.getRow() + 1, c0, linhas, largura);
  const valores = rng.getDisplayValues(), fundos = rng.getBackgrounds(), pesos = rng.getFontWeights();

  const qtd = { proposta: 0, oportunidade: 0 };
  for (let r = 0; r < linhas; r++) {
    const c = valores[r].findIndex(v => CAMPOS_MARCA_[normalizar_(v)]);
    if (c < 0) { if (LEGENDA_MEMO_.length) break; continue; }   // acabou a legenda
    const campo = CAMPOS_MARCA_[normalizar_(valores[r][c])];
    const texto = valores[r].filter((v, i) => i !== c && String(v).trim())[0] || '';
    LEGENDA_MEMO_.push({
      id: campo.charAt(0) + (++qtd[campo]),
      campo: campo,
      cor: String(fundos[r][c]).toLowerCase(),
      negrito: pesos[r][c] === 'bold',
      texto: String(texto).trim()
    });
  }
  return LEGENDA_MEMO_;
}

const SEM_COR_ = ['', '#ffffff', 'white', 'transparent'];

function rgb_(hex) {
  const m = String(hex).match(/^#?([0-9a-f]{2})([0-9a-f]{2})([0-9a-f]{2})$/i);
  return m ? [parseInt(m[1], 16), parseInt(m[2], 16), parseInt(m[3], 16)] : null;
}

/** Item da legenda para a cor/negrito da célula, ou ''. Aceita cor quase igual (diferença pequena de tom). */
function casarMarca_(itens, cor, negrito) {
  cor = String(cor || '').toLowerCase();
  if (!itens.length || SEM_COR_.indexOf(cor) >= 0) return '';
  let candidatos = itens.filter(i => i.cor === cor);
  if (!candidatos.length) {
    const a = rgb_(cor);
    if (!a) return '';
    const dist = i => { const b = rgb_(i.cor); return b ? Math.hypot(a[0] - b[0], a[1] - b[1], a[2] - b[2]) : Infinity; };
    const perto = itens.map(i => ({ i: i, d: dist(i) })).filter(x => x.d <= 30).sort((x, y) => x.d - y.d);
    if (!perto.length) return '';
    candidatos = itens.filter(i => i.cor === perto[0].i.cor);
  }
  const mesmoPeso = candidatos.filter(i => i.negrito === negrito);
  return (mesmoPeso[0] || candidatos[0]).id;
}

/**
 * Lê cor e negrito das colunas PROPOSTA e OPORTUNIDADE das linhas de venda e grava v.marcas.
 * cab: resultado de lerCabecalho_ · fim: índice (0-based) da linha "Subtotais".
 */
function marcasDoMes_(sheet, cab, fim, vendas) {
  const legenda = lerLegenda_(sheet.getParent());
  if (!legenda.length || !vendas.length) return;
  const ini = cab.linha + 2, n = fim - (cab.linha + 1);   // 1ª linha de venda (1-based) e quantidade
  if (n < 1) return;
  const porCampo = {};
  ['proposta', 'oportunidade'].forEach(campo => {
    const itens = legenda.filter(i => i.campo === campo);
    if (cab.col[campo] === undefined || !itens.length) return;
    const rng = sheet.getRange(ini, cab.col[campo] + 1, n, 1);
    porCampo[campo] = { itens: itens, fundos: rng.getBackgrounds(), pesos: rng.getFontWeights() };
  });
  vendas.forEach(v => {
    const k = v.linha - ini, marcas = {};
    Object.keys(porCampo).forEach(campo => {
      const p = porCampo[campo];
      if (k < 0 || k >= p.fundos.length) return;
      const id = casarMarca_(p.itens, p.fundos[k][0], p.pesos[k][0] === 'bold');
      if (id) marcas[campo] = id;
    });
    if (Object.keys(marcas).length) v.marcas = marcas;
  });
}

/**
 * Chamado pelo painel: pinta a célula de PROPOSTA ou OPORTUNIDADE da venda com a cor da legenda.
 *  campo: 'proposta' | 'oportunidade' · id: item da legenda ('' = tira a marcação)
 *  conferencia: texto que o painel tem nessa célula; se a linha mudou de lugar, nada é gravado.
 * Devolve { meses, versao } (mês relido), como as outras gravações.
 */
function marcarVenda(aba, linha, campo, id, conferencia) {
  aba = String(aba || '').trim().toUpperCase();
  linha = Number(linha);
  if (CONFIG.ABAS_MESES.indexOf(aba) < 0) throw new Error(`Mês "${aba}" inválido.`);
  if (['proposta', 'oportunidade'].indexOf(campo) < 0) throw new Error('Só PROPOSTA e OPORTUNIDADE têm marcação.');

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const item = id ? lerLegenda_(ss).filter(i => i.id === id && i.campo === campo)[0] : null;
  if (id && !item) throw new Error('Essa marcação não está mais na LEGENDA da planilha. Clique em "Atualizar dados".');
  const sh = ss.getSheetByName(aba);
  if (!sh) throw new Error(`A aba ${aba} não existe.`);

  const lock = LockService.getDocumentLock();
  lock.waitLock(30000);
  try {
    const info = localizarTabela_(sh);
    if (!info) throw new Error('Não encontrei o cabeçalho na aba ' + aba);
    if (info.col[campo] === undefined) throw new Error(`A aba ${aba} não tem a coluna ${campo.toUpperCase()}.`);
    if (!Number.isInteger(linha) || linha <= info.linhaCabecalho || linha >= info.linhaFim) {
      throw new Error('Essa venda não está mais nessa posição da planilha. Clique em "Atualizar dados" e tente de novo.');
    }
    const cel = sh.getRange(linha, info.col[campo] + 1);
    if (String(cel.getDisplayValue()).trim() !== String(conferencia || '').trim()) {
      throw new Error('Essa venda foi alterada na planilha depois que o dashboard carregou. Clique em "Atualizar dados".');
    }
    if (item) cel.setBackground(item.cor).setFontWeight(item.negrito ? 'bold' : 'normal');
    else cel.setBackground(null).setFontWeight('normal');
    return relerMeses_(ss, [aba]);
  } finally {
    lock.releaseLock();
  }
}
