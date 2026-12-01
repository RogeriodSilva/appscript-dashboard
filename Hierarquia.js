/**
 * Edição da aba HIERARQUIA pelo dashboard (⚙ Configurações > Hierarquia)
 * ----------------------------------------------------------------------
 * Níveis: 'gesn' > 'gsn' > 'esn'. O "pai" de um GSN é o GESN, e o de um ESN é o GSN
 * (coluna "Representante" do bloco).
 *
 * - hierarquiaAdicionar(nivel, nome, pai, email)
 * - hierarquiaAtualizar(nivel, nome, novoNome, email, novoPai)   nome, e-mail e nível de cima;
 *   ao renomear, também troca o nome no "Representante" dos filhos
 * - hierarquiaMover(nivel, nome, novoPai)       só GSN e ESN
 * - hierarquiaRemover(nivel, nome)              recusa se ainda tiver filhos ligados
 *
 * Todas devolvem a hierarquia atualizada (mesmo formato de lerHierarquia_).
 * As linhas das vendas (JAN..DEZ) não são alteradas.
 * Depende de funções do Code.gs (mesmo projeto).
 */

const PAI_HIER_ = { gsn: 'gesn', esn: 'gsn' };
const FILHO_HIER_ = { gesn: 'gsn', gsn: 'esn' };
const NOME_HIER_ = { gesn: 'GESN', gsn: 'GSN', esn: 'ESN' };

function hierarquiaAdicionar(nivel, nome, pai, email) {
  return editarHierarquia_(nivel, t => {
    nome = textoHier_(nome);
    email = emailHier_(email);
    if (linhaHier_(t, nivel, nome) >= 0) throw new Error(`${NOME_HIER_[nivel]} "${nome}" já existe.`);
    if (PAI_HIER_[nivel]) pai = paiValido_(t, nivel, pai);

    const b = t.blocos[nivel];
    let ultima = t.linha;                                   // última linha (0-based) com nome nesse bloco
    for (let r = t.linha + 1; r < t.values.length; r++) if (String(t.values[r][b.col]).trim()) ultima = r;
    const linha = ultima + 2;                               // 1-based, logo abaixo
    if (linha > t.sh.getMaxRows()) t.sh.insertRowsAfter(t.sh.getMaxRows(), 1);
    t.sh.getRange(linha, b.col + 1).setValue(nome);
    if (PAI_HIER_[nivel] && b.rep >= 0) t.sh.getRange(linha, b.rep + 1).setValue(pai);
    if (email) {
      if (b.email < 0) throw new Error(`O bloco ${NOME_HIER_[nivel]} da aba não tem a coluna "Email".`);
      t.sh.getRange(linha, b.email + 1).setValue(email);
    }
  });
}

/**
 * Grava nome, e-mail e (GSN/ESN) o nível de cima do item. Só escreve o que mudou.
 * novoPai vazio/omitido = não mexe no nível de cima.
 */
function hierarquiaAtualizar(nivel, nome, novoNome, email, novoPai) {
  return editarHierarquia_(nivel, t => {
    novoNome = textoHier_(novoNome);
    const r = linhaObrigatoria_(t, nivel, nome);
    const b = t.blocos[nivel];

    if (PAI_HIER_[nivel] && String(novoPai || '').trim()) {
      const pai = paiValido_(t, nivel, novoPai);
      if (b.rep < 0) throw new Error(`O bloco ${NOME_HIER_[nivel]} da aba não tem a coluna "Representante".`);
      if (pai !== String(t.values[r][b.rep]).trim()) t.sh.getRange(r + 1, b.rep + 1).setValue(pai);
    }

    if (novoNome !== String(t.values[r][b.col]).trim()) {
      const outra = linhaHier_(t, nivel, novoNome);
      if (outra >= 0 && outra !== r) throw new Error(`${NOME_HIER_[nivel]} "${novoNome}" já existe.`);
      t.sh.getRange(r + 1, b.col + 1).setValue(novoNome);
      // Os filhos apontam para o nome antigo no "Representante": passam a apontar para o novo
      const filho = t.blocos[FILHO_HIER_[nivel]];
      if (filho && filho.rep >= 0) {
        filhosDe_(t, nivel, nome).forEach(f => t.sh.getRange(f + 1, filho.rep + 1).setValue(novoNome));
      }
    }

    if (email !== undefined && email !== null) {
      email = String(email).trim();
      const atual = b.email >= 0 ? String(t.values[r][b.email]).trim() : '';
      if (email !== atual) {
        if (b.email < 0) throw new Error(`O bloco ${NOME_HIER_[nivel]} da aba não tem a coluna "Email".`);
        t.sh.getRange(r + 1, b.email + 1).setValue(emailHier_(email));
      }
    }
  });
}

function hierarquiaMover(nivel, nome, novoPai) {
  if (!PAI_HIER_[nivel]) throw new Error('Só GSN e ESN podem mudar de nível de cima.');
  return editarHierarquia_(nivel, t => {
    const r = linhaObrigatoria_(t, nivel, nome);
    const b = t.blocos[nivel];
    if (b.rep < 0) throw new Error(`O bloco ${NOME_HIER_[nivel]} da aba não tem a coluna "Representante".`);
    t.sh.getRange(r + 1, b.rep + 1).setValue(paiValido_(t, nivel, novoPai));
  });
}

/** Remove a linha do bloco e sobe as de baixo, sem excluir linhas da aba (não mexe nos outros blocos). */
function hierarquiaRemover(nivel, nome) {
  return editarHierarquia_(nivel, t => {
    const r = linhaObrigatoria_(t, nivel, nome);
    const filhos = filhosDe_(t, nivel, nome).length;
    if (filhos) {
      throw new Error(`"${nome}" ainda tem ${filhos} ${NOME_HIER_[FILHO_HIER_[nivel]]}${filhos === 1 ? '' : 's'} ligado${filhos === 1 ? '' : 's'}. Mova ou remova antes.`);
    }
    const b = t.blocos[nivel];
    const n = t.values.length - (t.linha + 1);
    const rng = t.sh.getRange(t.linha + 2, b.ini + 1, n, b.fim - b.ini + 1);
    if (rng.getFormulas().some(l => l.some(Boolean))) {
      throw new Error(`O bloco ${NOME_HIER_[nivel]} da aba ${t.sh.getName()} tem fórmulas. Altere direto na planilha.`);
    }
    const atuais = rng.getValues();
    const resto = atuais.filter((_, i) => i !== r - (t.linha + 1));
    resto.push(atuais[0].map(() => ''));
    rng.setValues(resto);
  });
}

// ------------------------------------------------------------------ auxiliares

function editarHierarquia_(nivel, alterar) {
  if (!NOME_HIER_[nivel]) throw new Error(`Nível "${nivel}" inválido.`);
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const lock = LockService.getDocumentLock();
  lock.waitLock(30000);
  try {
    const t = hierarquiaPlanilha_(ss);
    if (!t) throw new Error('A aba HIERARQUIA não foi encontrada (ou não tem os cabeçalhos GESN, GSN e ESN).');
    if (!t.blocos[nivel]) throw new Error(`A aba ${t.sh.getName()} não tem o bloco ${NOME_HIER_[nivel]}.`);
    alterar(t);
    SpreadsheetApp.flush();
    limparCache();
    return lerHierarquia_(ss);
  } finally {
    lock.releaseLock();
  }
}

function textoHier_(v) {
  v = String(v || '').trim().replace(/\s+/g, ' ');
  if (!v) throw new Error('Informe o nome.');
  if (v.length > 200) throw new Error('O nome pode ter no máximo 200 caracteres.');
  return v;
}

/** E-mail opcional: vazio, "-" (como já existe na aba) ou um endereço válido. */
function emailHier_(v) {
  v = String(v || '').trim();
  if (!v || v === '-') return v;
  if (v.length > 200 || !/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(v)) throw new Error(`E-mail "${v}" inválido.`);
  return v;
}

const mesmoNome_ =(a, b) => String(a).trim().toUpperCase() === String(b).trim().toUpperCase();

/** Linha (0-based em t.values) do nome no bloco do nível, ou -1. */
function linhaHier_(t, nivel, nome) {
  const b = t.blocos[nivel];
  if (!b || !String(nome || '').trim()) return -1;
  for (let r = t.linha + 1; r < t.values.length; r++) if (mesmoNome_(t.values[r][b.col], nome)) return r;
  return -1;
}

function linhaObrigatoria_(t, nivel, nome) {
  const r = linhaHier_(t, nivel, nome);
  if (r < 0) throw new Error(`${NOME_HIER_[nivel]} "${nome}" não está na aba ${t.sh.getName()}. Recarregue o dashboard.`);
  return r;
}

/** Linhas (0-based) do nível de baixo cujo "Representante" é `nome`. */
function filhosDe_(t, nivel, nome) {
  const f = t.blocos[FILHO_HIER_[nivel]];
  if (!FILHO_HIER_[nivel] || !f || f.rep < 0) return [];
  const out = [];
  for (let r = t.linha + 1; r < t.values.length; r++) {
    if (String(t.values[r][f.col]).trim() && mesmoNome_(t.values[r][f.rep], nome)) out.push(r);
  }
  return out;
}

/** O pai precisa existir no nível de cima; devolve o nome como está escrito na aba. */
function paiValido_(t, nivel, pai) {
  const nivelPai = PAI_HIER_[nivel];
  const r = linhaHier_(t, nivelPai, pai);
  if (r < 0) throw new Error(`Escolha um ${NOME_HIER_[nivelPai]} da hierarquia.`);
  return String(t.values[r][t.blocos[nivelPai].col]).trim();
}
