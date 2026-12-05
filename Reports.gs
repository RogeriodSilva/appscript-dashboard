/**
 * E-mails de resumo para os gestores (GSN da aba HIERARQUIA).
 *
 * Cada GSN recebe um e-mail com os números do mês escolhido (comparados com o mês anterior)
 * e do ano até esse mês, o ESN destaque e as maiores vendas, a tabela dos ESN ligados a ele,
 * a divisão por segmento e as propostas que ainda aguardam análise.
 * Uma venda é da equipe do GSN quando a coluna GSN tem o nome dele ou, se estiver vazia ou com
 * um nome que não existe mais na HIERARQUIA (renomeado), quando o ESN da venda responde a ele.
 *
 * Hoje o envio é pelo botão na Configuração. Para automatizar no fim do mês, basta um
 * gatilho de tempo chamando sendManagerReports({ month: <mês>, all: true }).
 */

var PROP_REPORT_LAST = 'REPORT_LAST';
var PENDING_STATUS = 'AGUARDANDOANALISE'; // norm_ de "AGUARDANDO ANALISE"

/** Prévia do e-mail de um GSN (o mesmo HTML que será enviado). req = { month, gsn } */
function previewManagerReport(req) {
  var ss = ss_();
  assertEditor_(ss);
  var ctx = reportContext_(ss, req && req.month);
  var g = findGsn_(ctx.hier, req && req.gsn);
  return buildManagerReport_(ctx, g);
}

/**
 * Envia os e-mails. req = { month, gsns: ['NOME', …] } ou { month, all: true }.
 * Quem não tem e-mail na HIERARQUIA é pulado e aparece em `skipped`.
 */
function sendManagerReports(req) {
  var ss = ss_();
  var user = assertEditor_(ss);
  req = req || {};
  var ctx = reportContext_(ss, req.month);
  var list = req.all ? ctx.hier.gsn : (req.gsns || []).map(function (n) { return findGsn_(ctx.hier, n); });
  if (!list.length) throw new Error('Escolha pelo menos um gestor.');
  var withEmail = list.filter(function (g) { return validEmail_(g.email); });
  var quota = MailApp.getRemainingDailyQuota();
  if (withEmail.length > quota) throw new Error('A cota diária de e-mails da conta acabou (restam ' + quota + '). Tente amanhã ou envie para menos gestores.');

  var sent = [], skipped = [];
  list.forEach(function (g) {
    if (!validEmail_(g.email)) { skipped.push({ gsn: g.name, reason: 'sem e-mail na HIERARQUIA' }); return; }
    var r = buildManagerReport_(ctx, g);
    try {
      MailApp.sendEmail({ to: r.to, subject: r.subject, htmlBody: r.html, name: 'Dashboard de Vendas', replyTo: user.email || undefined });
      sent.push({ gsn: g.name, email: r.to });
    } catch (e) {
      skipped.push({ gsn: g.name, reason: e.message });
    }
  });
  var last = { at: Utilities.formatDate(new Date(), ctx.tz, "yyyy-MM-dd'T'HH:mm"), month: ctx.month, sent: sent.length, by: user.email };
  PropertiesService.getScriptProperties().setProperty(PROP_REPORT_LAST, JSON.stringify(last));
  return { sent: sent, skipped: skipped, last: last, quotaLeft: MailApp.getRemainingDailyQuota() };
}

/** Último envio (aparece na Configuração). */
function reportLast_() {
  try { return JSON.parse(PropertiesService.getScriptProperties().getProperty(PROP_REPORT_LAST) || 'null'); } catch (e) { return null; }
}

/* ---------------------------------------------------------------- dados */

function reportContext_(ss, month) {
  if (MONTHS.indexOf(month) < 0) throw new Error('Escolha o mês do resumo.');
  var tz = Session.getScriptTimeZone();
  var rows = {};
  MONTHS.forEach(function (m) { var sh = ss.getSheetByName(m); rows[m] = sh ? readMonth_(sh).rows : []; });
  var url = '';
  try { url = ScriptApp.getService().getUrl() || ''; } catch (e) { }
  return {
    month: month, monthIdx: MONTHS.indexOf(month), rows: rows, hier: readHierarchy_(ss), tz: tz,
    today: Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd'), year: Utilities.formatDate(new Date(), tz, 'yyyy'), url: url
  };
}

function findGsn_(hier, name) {
  var g = (hier.gsn || []).find(function (p) { return p.name === name; });
  if (!g) throw new Error('GSN não encontrado na HIERARQUIA: ' + name);
  return g;
}
function validEmail_(e) { return /^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(String(e || '').trim()); }

function rv_(row, key) { return row.v[colIndex_(key)]; }
function rn_(row, key) { var x = rv_(row, key); return typeof x === 'number' ? x : 0; }
function realizadoRow_(r) { return rn_(r, 'cdu') + rn_(r, 'sms') + rn_(r, 'saas') + rn_(r, 'cloud') + rn_(r, 'servRec'); }
function daysSince_(iso, today) {
  if (!/^\d{4}-\d{2}-\d{2}$/.test(String(iso || ''))) return null;
  var a = Date.UTC(+iso.slice(0, 4), +iso.slice(5, 7) - 1, +iso.slice(8, 10));
  var b = Date.UTC(+today.slice(0, 4), +today.slice(5, 7) - 1, +today.slice(8, 10));
  return Math.round((b - a) / 864e5);
}

/** Números do resumo de um GSN (separado do HTML para poder testar). */
function managerStats_(ctx, g) {
  var esns = (ctx.hier.esn || []).filter(function (p) { return p.parent === g.name; }).map(function (p) { return p.name; });
  var esnSet = {}; esns.forEach(function (n) { esnSet[norm_(n)] = true; });
  // GSN da venda igual ao dele; ou GSN vazio / que não existe mais na HIERARQUIA (ex.: renomeado)
  // e o ESN da venda responde a ele
  var known = {}; (ctx.hier.gsn || []).forEach(function (p) { known[norm_(p.name)] = true; });
  var mine = function (r) {
    var gsn = norm_(rv_(r, 'gsn'));
    if (gsn === norm_(g.name)) return true;
    return (!gsn || !known[gsn]) && !!esnSet[norm_(rv_(r, 'esn'))];
  };
  var sum = function (list, fn) { return list.reduce(function (a, r) { return a + fn(r); }, 0); };
  var totals = function (list) {
    var cl = {}; list.forEach(function (r) { var k = norm_(rv_(r, 'razao')); if (k) cl[k] = 1; });
    // propostas ativas: números de PROPOSTA distintos, sem as canceladas (igual ao indicador do dashboard)
    var at = {}; list.forEach(function (r) { if (norm_(rv_(r, 'status')).indexOf('CANCEL') >= 0) return; var k = norm_(rv_(r, 'proposta')); if (k) at[k] = 1; });
    return {
      linhas: list.length, clientes: Object.keys(cl).length, ativas: Object.keys(at).length, realizado: sum(list, realizadoRow_),
      recorrente: sum(list, function (r) { return rn_(r, 'recorrente'); }), saastizado: sum(list, function (r) { return rn_(r, 'saastizado'); }),
      cdu: sum(list, function (r) { return rn_(r, 'cdu'); })
    };
  };

  var month = ctx.rows[ctx.month].filter(mine);
  // mês anterior (JAN não tem: o ano anterior fica no backup)
  var prevName = ctx.monthIdx > 0 ? MONTHS[ctx.monthIdx - 1] : '';
  var prevRows = prevName ? ctx.rows[prevName].filter(mine) : null;
  var prevByEsn = {};
  (prevRows || []).forEach(function (r) { var k = norm_(rv_(r, 'esn')) || '(SEMESN)'; prevByEsn[k] = (prevByEsn[k] || 0) + realizadoRow_(r); });
  var ytd = [];
  for (var i = 0; i <= ctx.monthIdx; i++) ytd = ytd.concat(ctx.rows[MONTHS[i]].filter(mine));

  // por ESN no mês: todos os ESN da HIERARQUIA (mesmo sem venda) + os que aparecem nas vendas
  var byEsn = {};
  esns.forEach(function (n) { byEsn[n] = []; });
  month.forEach(function (r) { var n = String(rv_(r, 'esn') || '').trim() || '(sem ESN)'; (byEsn[n] = byEsn[n] || []).push(r); });
  var esnRows = Object.keys(byEsn).map(function (n) {
    var t = totals(byEsn[n]);
    t.esn = n;
    t.pendentes = byEsn[n].filter(function (r) { return norm_(rv_(r, 'status')) === PENDING_STATUS; }).length;
    t.foraHierarquia = esns.indexOf(n) < 0;
    t.prevRealizado = prevRows ? (prevByEsn[n === '(sem ESN)' ? '(SEMESN)' : norm_(n)] || 0) : null;
    return t;
  }).sort(function (a, b) { return b.realizado - a.realizado || a.esn.localeCompare(b.esn); });

  // destaques: ESN que mais realizou e as maiores vendas do mês
  var team = totals(month);
  var star = esnRows.filter(function (e) { return e.realizado > 0 && e.esn !== '(sem ESN)'; })[0] || null;
  if (star) star = { esn: star.esn, realizado: star.realizado, linhas: star.linhas, clientes: star.clientes, share: team.realizado ? star.realizado / team.realizado : 0 };
  var top = month.map(function (r) {
    return { proposta: rv_(r, 'proposta'), razao: rv_(r, 'razao'), esn: rv_(r, 'esn'), segmento: rv_(r, 'segmento'), realizado: realizadoRow_(r), recorrente: rn_(r, 'recorrente') };
  }).filter(function (x) { return x.realizado > 0; }).sort(function (a, b) { return b.realizado - a.realizado; }).slice(0, 5);

  // por segmento no mês
  var seg = {};
  month.forEach(function (r) {
    var s = String(rv_(r, 'segmento') || '').trim() || '(sem segmento)';
    var o = seg[s] = seg[s] || { segmento: s, linhas: 0, realizado: 0, recorrente: 0 };
    o.linhas++; o.realizado += realizadoRow_(r); o.recorrente += rn_(r, 'recorrente');
  });
  var bySeg = Object.keys(seg).map(function (k) { var o = seg[k]; o.share = team.realizado ? o.realizado / team.realizado : 0; return o; })
    .sort(function (a, b) { return b.realizado - a.realizado || b.linhas - a.linhas; });

  var status = {};
  month.forEach(function (r) { var s = String(rv_(r, 'status') || '').trim() || '(sem status)'; status[s] = (status[s] || 0) + 1; });

  // pendências: aguardando análise em qualquer mês até o escolhido, mais antigas primeiro
  var pending = ytd.filter(function (r) { return norm_(rv_(r, 'status')) === PENDING_STATUS; }).map(function (r) {
    return { proposta: rv_(r, 'proposta'), razao: rv_(r, 'razao'), esn: rv_(r, 'esn'), dias: daysSince_(rv_(r, 'dataChegada'), ctx.today), realizado: realizadoRow_(r) };
  }).sort(function (a, b) { return (b.dias == null ? -1 : b.dias) - (a.dias == null ? -1 : a.dias); });

  return {
    gsn: g.name, gesn: g.parent, email: g.email, esns: esns,
    month: team, ytd: totals(ytd), byEsn: esnRows,
    prevMonth: prevName, prev: prevRows ? totals(prevRows) : null,
    star: star, top: top, bySeg: bySeg,
    status: Object.keys(status).map(function (s) { return { status: s, n: status[s] }; }).sort(function (a, b) { return b.n - a.n; }),
    pending: pending, pendingOld: pending.filter(function (p) { return p.dias != null && p.dias > 15; }).length
  };
}

/* ---------------------------------------------------------------- e-mail */

function esc_(s) { return String(s == null ? '' : s).replace(/[&<>"']/g, function (c) { return { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]; }); }
function brl_(n) {
  n = Math.round((n || 0) * 100) / 100;
  var s = Math.abs(n).toFixed(2).split('.');
  return (n < 0 ? '-' : '') + 'R$ ' + s[0].replace(/\B(?=(\d{3})+(?!\d))/g, '.') + ',' + s[1];
}
function int_(n) { return String(n).replace(/\B(?=(\d{3})+(?!\d))/g, '.'); }
function pct_(x) { return (Math.round(x * 1000) / 10).toFixed(1).replace('.', ',').replace(',0', '') + '%'; }
/** "▲ 12% vs OUT" (verde), "▼ 8% vs OUT" (vermelho) ou "" quando não há mês anterior. */
function delta_(cur, prev, prevName, C) {
  if (prev == null) return '';
  var s = function (txt, color) { return '<span style="color:' + color + ';font-weight:700;">' + txt + '</span>'; };
  if (!prev && !cur) return s('= ', C.muted) + 'igual a ' + prevName;
  if (!prev) return s('▲ novo', C.good) + ' (sem venda em ' + prevName + ')';
  var d = (cur - prev) / Math.abs(prev);
  if (Math.abs(d) < 0.0005) return s('= ', C.muted) + 'igual a ' + prevName;
  return (d > 0 ? s('▲ ' + pct_(d), C.good) : s('▼ ' + pct_(-d), C.bad)) + ' vs ' + prevName;
}
/** Versão curta para tabela: "▲ 12%", "▼ 8%", "novo" ou "—". */
function deltaShort_(cur, prev, C) {
  if (!prev && !cur) return '—';
  if (!prev) return '<span style="color:' + C.good + ';font-weight:700;">novo</span>';
  var d = (cur - prev) / Math.abs(prev);
  if (Math.abs(d) < 0.0005) return '<span style="color:' + C.muted + ';">=</span>';
  return '<span style="color:' + (d > 0 ? C.good : C.bad) + ';font-weight:700;">' + (d > 0 ? '▲ ' : '▼ ') + pct_(Math.abs(d)) + '</span>';
}
function firstName_(name) { var p = String(name || '').trim().split(/\s+/)[0] || ''; return p.charAt(0) + p.slice(1).toLowerCase(); }

function buildManagerReport_(ctx, g) {
  var st = managerStats_(ctx, g);
  var M = ctx.month, period = M + '/' + ctx.year, ytdLabel = 'JAN a ' + M;
  // mesma paleta do tema claro do dashboard (Styles.html); warn é o âmbar escuro dos selos, legível sobre branco
  var C = { text: '#0b2a30', muted: '#5d777c', line: '#d8e4e5', head: '#e6eff0', accent: '#00737c', warn: '#8a5a00', soft: '#f4f8f8', good: '#1e9446', bad: '#d63a3c' };
  var P = st.prevMonth, dl = function (k) { return delta_(st.month[k], st.prev ? st.prev[k] : null, P, C); };
  var cell = 'padding:8px 10px;border-bottom:1px solid ' + C.line + ';font-size:13px;';
  var num = cell + 'text-align:right;white-space:nowrap;';
  var th = 'padding:8px 10px;background:' + C.head + ';font-size:11px;text-transform:uppercase;letter-spacing:.04em;color:' + C.muted + ';text-align:left;';
  var thn = th + 'text-align:right;';
  var h2 = 'margin:28px 0 10px;font-size:15px;color:' + C.text + ';';

  var card = function (label, value, sub) {
    return '<td style="padding:12px 14px;background:' + C.soft + ';border:1px solid ' + C.line + ';border-radius:8px;width:25%;vertical-align:top;">' +
      '<div style="font-size:11px;text-transform:uppercase;letter-spacing:.04em;color:' + C.muted + ';">' + label + '</div>' +
      '<div style="font-size:18px;font-weight:700;color:' + C.text + ';margin-top:4px;">' + value + '</div>' +
      (sub ? '<div style="font-size:12px;color:' + C.muted + ';margin-top:2px;">' + sub + '</div>' : '') + '</td>';
  };
  var gap = '<td style="width:8px;"></td>';

  var html = '<div style="font-family:Arial,Helvetica,sans-serif;color:' + C.text + ';max-width:720px;margin:0 auto;">' +
    '<div style="border-top:4px solid ' + C.accent + ';padding:20px 0 4px;">' +
    '<div style="font-size:12px;color:' + C.muted + ';">Resumo de vendas · ' + esc_(period) + '</div>' +
    '<h1 style="margin:6px 0 0;font-size:20px;">Olá, ' + esc_(firstName_(g.name)) + '</h1>' +
    '<p style="margin:8px 0 0;font-size:14px;color:' + C.muted + ';">Estes são os números da sua equipe (' + st.esns.length + ' ESN) em ' + esc_(M) + ' e no ano até agora.</p></div>';

  // números do mês
  html += '<h2 style="' + h2 + '">' + esc_(M) + '</h2><table role="presentation" cellspacing="0" cellpadding="0" style="width:100%;border-collapse:separate;"><tr>' +
    card('Realizado', brl_(st.month.realizado), dl('realizado') || 'CDU + Recorrente') + gap +
    card('Recorrente', brl_(st.month.recorrente), dl('recorrente')) + gap +
    card('Saastizado', brl_(st.month.saastizado), dl('saastizado')) + gap +
    card('Propostas ativas', int_(st.month.ativas), int_(st.month.linhas) + ' linhas' + (st.prev ? '<br>' + dl('ativas') : '')) + '</tr></table>';
  if (st.prev) html += '<p style="margin:8px 0 0;font-size:12px;color:' + C.muted + ';">Em ' + esc_(P) + ' foram ' + brl_(st.prev.realizado) + ' realizado, ' + brl_(st.prev.recorrente) + ' recorrente e ' + int_(st.prev.ativas) + ' propostas ativas.</p>';

  // ano até o mês
  html += '<p style="margin:12px 0 0;font-size:13px;color:' + C.muted + ';">No ano (' + ytdLabel + '): <b style="color:' + C.text + ';">' + brl_(st.ytd.realizado) + '</b> realizado · ' +
    '<b style="color:' + C.text + ';">' + brl_(st.ytd.recorrente) + '</b> recorrente · ' + int_(st.ytd.linhas) + ' linhas · ' + int_(st.ytd.ativas) + ' propostas ativas.</p>';

  // destaques
  if (st.star || st.top.length) {
    html += '<h2 style="' + h2 + '">Destaques de ' + esc_(M) + '</h2>';
    if (st.star) html += '<div style="padding:12px 14px;background:' + C.soft + ';border:1px solid ' + C.line + ';border-left:4px solid ' + C.accent + ';border-radius:8px;font-size:13px;">' +
      '<div style="font-size:11px;text-transform:uppercase;letter-spacing:.04em;color:' + C.muted + ';">ESN destaque do mês</div>' +
      '<div style="font-size:16px;font-weight:700;margin-top:4px;">' + esc_(st.star.esn) + '</div>' +
      '<div style="color:' + C.muted + ';margin-top:2px;">' + brl_(st.star.realizado) + ' realizado em ' + int_(st.star.linhas) + ' venda' + (st.star.linhas === 1 ? '' : 's') + ' · ' + pct_(st.star.share) + ' da equipe</div></div>';
    if (st.top.length) html += '<div style="margin:14px 0 6px;font-size:13px;font-weight:700;">Maiores vendas</div>' +
      '<table cellspacing="0" cellpadding="0" style="width:100%;border-collapse:collapse;"><tr><th style="' + th + '">Cliente</th><th style="' + th + '">Proposta</th><th style="' + th + '">ESN</th><th style="' + thn + '">Realizado</th><th style="' + thn + '">Recorrente</th></tr>' +
      st.top.map(function (x) {
        return '<tr><td style="' + cell + '">' + esc_(x.razao || '—') + (x.segmento ? '<div style="font-size:11px;color:' + C.muted + ';">' + esc_(x.segmento) + '</div>' : '') + '</td><td style="' + cell + '">' + esc_(x.proposta || '—') + '</td><td style="' + cell + '">' + esc_(x.esn || '—') + '</td>' +
          '<td style="' + num + '">' + brl_(x.realizado) + '</td><td style="' + num + '">' + brl_(x.recorrente) + '</td></tr>';
      }).join('') + '</table>';
  }

  // por ESN
  html += '<h2 style="' + h2 + '">Seus executivos em ' + esc_(M) + '</h2>' +
    '<table cellspacing="0" cellpadding="0" style="width:100%;border-collapse:collapse;"><tr><th style="' + th + '">ESN</th><th style="' + thn + '">Linhas</th><th style="' + thn + '">Realizado</th>' + (st.prev ? '<th style="' + thn + '">vs ' + esc_(P) + '</th>' : '') + '<th style="' + thn + '">Recorrente</th><th style="' + thn + '">Aguardando análise</th></tr>' +
    (st.byEsn.length ? st.byEsn.map(function (e) {
      var zero = !e.linhas;
      return '<tr><td style="' + cell + (zero ? 'color:' + C.muted + ';' : '') + '">' + esc_(e.esn) + (e.foraHierarquia ? ' <span style="font-size:11px;color:' + C.muted + ';">(fora da hierarquia)</span>' : '') + '</td>' +
        '<td style="' + num + '">' + int_(e.linhas) + '</td><td style="' + num + '">' + (zero ? '—' : brl_(e.realizado)) + '</td>' +
        (st.prev ? '<td style="' + num + 'font-size:12px;">' + deltaShort_(e.realizado, e.prevRealizado, C) + '</td>' : '') +
        '<td style="' + num + '">' + (zero ? '—' : brl_(e.recorrente)) + '</td>' +
        '<td style="' + num + (e.pendentes ? 'color:' + C.warn + ';font-weight:700;' : '') + '">' + int_(e.pendentes) + '</td></tr>';
    }).join('') : '<tr><td colspan="' + (st.prev ? 6 : 5) + '" style="' + cell + 'color:' + C.muted + ';">Nenhum ESN ligado a você na HIERARQUIA.</td></tr>') + '</table>';
  var semVenda = st.byEsn.filter(function (e) { return !e.linhas && !e.foraHierarquia; }).map(function (e) { return e.esn; });
  if (semVenda.length) html += '<p style="margin:8px 0 0;font-size:12px;color:' + C.muted + ';">Sem venda lançada em ' + esc_(M) + ': ' + esc_(semVenda.join(', ')) + '.</p>';

  // por segmento
  if (st.bySeg.length) {
    html += '<h2 style="' + h2 + '">Por segmento em ' + esc_(M) + '</h2><table cellspacing="0" cellpadding="0" style="width:100%;border-collapse:collapse;"><tr><th style="' + th + '">Segmento</th><th style="' + th + 'width:34%;">Participação no realizado</th><th style="' + thn + '">Linhas</th><th style="' + thn + '">Realizado</th></tr>' +
      st.bySeg.map(function (s) {
        var w = Math.max(s.share > 0 ? 2 : 0, Math.round(s.share * 100));
        var bar = '<table role="presentation" cellspacing="0" cellpadding="0" style="width:100%;border-collapse:collapse;"><tr>' +
          (w ? '<td style="width:' + w + '%;height:8px;background:' + C.accent + ';border-radius:4px;font-size:0;line-height:0;">&nbsp;</td>' : '') +
          '<td style="height:8px;font-size:0;line-height:0;">&nbsp;</td><td style="width:44px;padding-left:6px;font-size:12px;color:' + C.muted + ';text-align:right;white-space:nowrap;">' + pct_(s.share) + '</td></tr></table>';
        return '<tr><td style="' + cell + (s.segmento === '(sem segmento)' ? 'color:' + C.muted + ';' : '') + '">' + esc_(s.segmento) + '</td><td style="' + cell + '">' + bar + '</td><td style="' + num + '">' + int_(s.linhas) + '</td><td style="' + num + '">' + brl_(s.realizado) + '</td></tr>';
      }).join('') + '</table>';
  }

  // status
  if (st.status.length) {
    html += '<h2 style="' + h2 + '">Propostas de ' + esc_(M) + ' por status</h2><table cellspacing="0" cellpadding="0" style="width:100%;border-collapse:collapse;">' +
      st.status.map(function (s) { return '<tr><td style="' + cell + '">' + esc_(s.status) + '</td><td style="' + num + 'width:80px;">' + int_(s.n) + '</td></tr>'; }).join('') + '</table>';
  }

  // pendências
  html += '<h2 style="' + h2 + '">Aguardando análise' + (st.pending.length ? ' (' + st.pending.length + ')' : '') + '</h2>';
  if (!st.pending.length) {
    html += '<p style="margin:0;font-size:13px;color:' + C.muted + ';">Nenhuma proposta da sua equipe aguardando análise.</p>';
  } else {
    if (st.pendingOld) html += '<p style="margin:0 0 8px;font-size:13px;color:' + C.warn + ';"><b>' + st.pendingOld + '</b> ' + (st.pendingOld > 1 ? 'estão' : 'está') + ' há mais de 15 dias.</p>';
    var top = st.pending.slice(0, 10);
    html += '<table cellspacing="0" cellpadding="0" style="width:100%;border-collapse:collapse;"><tr><th style="' + th + '">Proposta</th><th style="' + th + '">Cliente</th><th style="' + th + '">ESN</th><th style="' + thn + '">Valor</th><th style="' + thn + '">Dias</th></tr>' +
      top.map(function (p) {
        return '<tr><td style="' + cell + '">' + esc_(p.proposta || '—') + '</td><td style="' + cell + '">' + esc_(p.razao || '—') + '</td><td style="' + cell + '">' + esc_(p.esn || '—') + '</td>' +
          '<td style="' + num + '">' + brl_(p.realizado) + '</td><td style="' + num + (p.dias > 15 ? 'color:' + C.warn + ';font-weight:700;' : '') + '">' + (p.dias == null ? '—' : int_(p.dias)) + '</td></tr>';
      }).join('') + '</table>' +
      (st.pending.length > top.length ? '<p style="margin:6px 0 0;font-size:12px;color:' + C.muted + ';">E mais ' + (st.pending.length - top.length) + ' no dashboard.</p>' : '');
  }

  html += '<div style="margin:28px 0 0;padding-top:14px;border-top:1px solid ' + C.line + ';font-size:12px;color:' + C.muted + ';">' +
    (ctx.url ? '<a href="' + esc_(ctx.url) + '" style="display:inline-block;margin-bottom:10px;padding:9px 16px;background:' + C.accent + ';color:#fff;text-decoration:none;border-radius:6px;font-weight:700;">Abrir o dashboard</a><br>' : '') +
    'Valores das abas de mês da planilha de vendas. Linhas = vendas lançadas; propostas ativas = números de proposta distintos, sem as canceladas.</div></div>';

  return { to: String(g.email || '').trim(), subject: 'Resumo de vendas ' + period + ' · ' + g.name, html: html, stats: st };
}
