/* Motor de cálculo — score de regras, recuperação por faixa, prazo e precificação pela DRE.
   Reproduz a análise da Base 3 usando só os dados da carteira enviada. */
(function (root) {
  const DAY = 86400000;
  const norm = s => String(s == null ? '' : s).normalize('NFD').replace(/[̀-ͯ]/g, '').toUpperCase().replace(/[^A-Z0-9]+/g, ' ').trim();
  const COLS = {
    nasc: ['NASCIMENTO'], sexo: ['SEXO'], renda: ['RENDA'], tipo: ['TIPO PESSOA', 'TIPO DE PESSOA PF PJ', 'TIPO DE PESSOA'], corte: ['DATA DE CORTE DA BASE DE DADOS', 'DATA DE CORTE', 'DATA CORTE'], rua: ['RUA'], cep: ['CEP'],
    uf: ['ESTADO'], cidade: ['CIDADE'], venda: ['DATA VENDA'], venc: ['VENCIMENTO'], valor: ['VALOR'], pagas: ['QTD PAGAS'],
    nprest: ['N PRESTACAO', 'N_PRESTACAO', 'NPRESTACAO'], total: ['TOTAL COMPRA'], vparc: ['VR PARCELA'], parc: ['QTD PARCELADO'],
    loja: ['CIDADELOJA', 'CIDADE LOJA'], ufloja: ['ESTADO LOJA'], ramo: ['RAMO'], ecivil: ['ESTADO CIVIL'], prof: ['PROFISSAO']
  };
  const REQUIRED = ['nasc', 'venda', 'venc', 'valor', 'pagas', 'nprest', 'total', 'vparc', 'parc', 'ramo'];
  const LABEL = { nasc: 'NASCIMENTO', venda: 'DATA VENDA', venc: 'VENCIMENTO', valor: 'VALOR', pagas: 'QTD PAGAS', nprest: 'N_PRESTACAO', total: 'TOTAL COMPRA', vparc: 'VR PARCELA', parc: 'QTD PARCELADO', ramo: 'RAMO' };

  function mapColumns(header) {
    const idx = {}; const H = header.map(norm);
    for (const k in COLS) { const i = H.findIndex(h => COLS[k].map(norm).includes(h)); if (i >= 0) idx[k] = i; }
    const missing = REQUIRED.filter(k => !(k in idx)).map(k => LABEL[k]);
    return { idx, missing };
  }
  function toDate(v) {
    if (v == null || v === '') return null;
    if (v instanceof Date) return isNaN(v) ? null : new Date(Date.UTC(v.getFullYear(), v.getMonth(), v.getDate()));
    if (typeof v === 'number') return new Date(Math.round((v - 25569) * DAY)); // serial do Excel
    const s = String(v).trim(); let m;
    if ((m = s.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})/))) return new Date(Date.UTC(+m[3], +m[2] - 1, +m[1]));
    if ((m = s.match(/^(\d{4})-(\d{2})-(\d{2})/))) return new Date(Date.UTC(+m[1], +m[2] - 1, +m[3]));
    return null;
  }
  function toNum(v) {
    if (v == null || v === '') return NaN; if (typeof v === 'number') return v;
    let s = String(v).trim().replace(/[R$\s]/g, '');
    if (/,\d{1,2}$/.test(s)) s = s.replace(/\./g, '').replace(',', '.');
    return parseFloat(s);
  }
  const band = (v, cuts, labels) => { if (v == null || isNaN(v)) return null; for (let i = 0; i < labels.length; i++) if (v > cuts[i] && v <= cuts[i + 1]) return labels[i]; return null; };

  const F = {
    atraso: { 'até 30': 1, '31–60': .8, '61–90': .6, '91–180': .35, '181–360': .15, '>360': 0 },
    hist: { 'nunca pagou': 0, '0% (sem parcela 1 listada)': .15, '1–25%': .4, '26–50%': .6, '51–75%': .8, '76–100%': 1 },
    aberto: { '1': 1, '2': .7, '3–4': .4, '5 ou mais': .1 },
    comp: { 'até 5%': 1, '5–10%': .7, '10–20%': .4, 'acima de 20%': .1, 'sem renda': .5 },
    valor: { 'até R$ 100': 1, 'R$ 100–200': .7, 'R$ 200–500': .4, 'acima de R$ 500': .2 },
    ramo: { 'até 20%': 1, '20–30%': .7, '30–40%': .4, 'acima de 40%': .1, 'amostra pequena': .5 },
    idade: { 'menos de 35': .3, '35–54': .6, '55 ou mais': 1 }
  };
  const W = { atraso: 30, hist: 25, aberto: 10, comp: 10, valor: 10, ramo: 10, idade: 5 };
  const WLABEL = { atraso: 'Dias de atraso do título', hist: 'Histórico de pagamento do contrato', aberto: 'Parcelas em aberto no contrato', comp: 'Parcela ÷ renda', valor: 'Valor do título', ramo: 'Inadimplência inicial do ramo', idade: 'Idade na compra' };
  // referência medida na Base 3 (carnê, data-base 10/08/2024): taxa de pagamento em atraso por faixa e perfil mensal de recebimento
  const REF_B3 = { taxas: { A: 0.15396, B: 0.05912, C: 0.02961, D: 0.02592, E: 0.02838 },
    lag: [[1, 0.32309], [2, 0.24198], [3, 0.17359], [4, 0.09395], [5, 0.07194], [6, 0.0439], [7, 0.02661], [8, 0.01233], [9, 0.00721], [10, 0.00372], [11, 0.00169]] };
  const FAIXAS = [['A', 60, 101], ['B', 50, 60], ['C', 40, 50], ['D', 30, 40], ['E', -1, 30]];
  const faixaOf = s => FAIXAS.find(f => s >= f[1] && s < f[2])[0];

  function analyze(header, rows, opt) {
    opt = opt || {};
    const { idx, missing } = mapColumns(header);
    if (missing.length) throw new Error('Colunas obrigatórias não encontradas: ' + missing.join(', '));
    const g = (r, k) => (k in idx ? r[idx[k]] : null);
    const T = [], EXCL = /^\s*(multa|taxa|reneg|venda|outras|o -)/i; let exN = 0, exV = 0;
    for (const r of rows) {
      if ('tipo' in idx && (g(r, 'tipo') == null || g(r, 'tipo') === '')) continue;
      const venc = toDate(g(r, 'venc')), valor = toNum(g(r, 'valor'));
      if (!venc || isNaN(valor)) continue;
      if (opt.excluir && EXCL.test(String(g(r, 'ramo') ?? ''))) { exN++; exV += valor; continue; }
      T.push({ nasc: toDate(g(r, 'nasc')), sexo: g(r, 'sexo') ?? '', renda: toNum(g(r, 'renda')), rua: g(r, 'rua') ?? '', cep: g(r, 'cep') ?? '',
        uf: String(g(r, 'uf') ?? '').trim(), cidade: String(g(r, 'cidade') ?? '').trim(), venda: toDate(g(r, 'venda')), venc, valor,
        pagas: toNum(g(r, 'pagas')) || 0, np: toNum(g(r, 'nprest')), total: toNum(g(r, 'total')), vparc: isFinite(toNum(g(r, 'vparc'))) ? toNum(g(r, 'vparc')) : valor, parc: toNum(g(r, 'parc')),
        loja: String(g(r, 'loja') ?? '').trim(), ufloja: String(g(r, 'ufloja') ?? '').trim(), ramo: String(g(r, 'ramo') ?? '').trim() || 'NÃO INFORMADO',
        ecivil: String(g(r, 'ecivil') ?? '').trim(), prof: String(g(r, 'prof') ?? '').trim() });
    }
    if (!T.length) throw new Error(exN ? 'Todos os títulos foram excluídos (multas, taxas e renegociações).' : 'Nenhum título válido: verifique VENCIMENTO e VALOR.');
    const maxVenc = T.reduce((m, t) => Math.max(m, +t.venc), 0);
    let corte = null;
    if ('corte' in idx) { const cnt = new Map(); for (const r of rows) { const d = toDate(g(r, 'corte')); if (d) cnt.set(+d, (cnt.get(+d) || 0) + 1); }
      if (cnt.size) corte = new Date([...cnt.entries()].sort((a, b) => b[1] - a[1])[0][0]); }
    const CUT = opt.dataBase ? toDate(opt.dataBase) : corte || new Date(maxVenc);
    const fonteDataBase = opt.dataBase ? 'informada na tela' : corte ? 'data de corte da planilha' : 'último vencimento';
    const COORTE = new Date(+CUT - 299 * DAY);
    // clientes e contratos
    const kd = d => d ? d.toISOString().slice(0, 10) : '';
    const cliMap = new Map(), ctrMap = new Map(), C = [];
    for (const t of T) {
      const ck = [kd(t.nasc), t.cep, t.rua, t.sexo].join('|');
      if (!cliMap.has(ck)) cliMap.set(ck, cliMap.size + 1); t.cli = cliMap.get(ck);
      const k = [t.cli, kd(t.venda), t.total, t.parc, t.loja, t.ramo].join('|');
      let c = ctrMap.get(k);
      if (!c) { c = { id: C.length + 1, cli: t.cli, venda: t.venda, ramo: t.ramo, uf: t.uf, ufloja: t.ufloja, sexo: t.sexo, ecivil: t.ecivil, prof: t.prof, renda: t.renda, nasc: t.nasc,
        total: t.total, parc: t.parc, vparc: t.vparc, pagas: 0, n: 0, saldo: 0, mn: Infinity, mx: -Infinity, minVenc: Infinity, U: new Set(), T: [] }; ctrMap.set(k, c); C.push(c); }
      c.pagas = Math.max(c.pagas, t.pagas); c.n++; c.saldo += t.valor; c.mn = Math.min(c.mn, t.np); c.mx = Math.max(c.mx, t.np);
      c.minVenc = Math.min(c.minVenc, +t.venc); c.U.add(t.np); c.T.push(t); t.ctr = c.id;
    }
    for (const c of C) {
      c.atrasoMax = Math.max(0, Math.round((+CUT - c.minVenc) / DAY));
      c.idade = c.nasc && c.venda ? (c.venda - c.nasc) / DAY / 365.25 : NaN;
      c.fpd = c.pagas === 0 && c.mn === 1; c.pctPago = c.parc > 0 ? c.pagas / c.parc : 0;
    }
    // risco do ramo: inadimplência na 1ª parcela entre contratos recentes
    const rs = new Map();
    for (const c of C) if (c.venda && c.venda >= COORTE) { const o = rs.get(c.ramo) || { n: 0, f: 0 }; o.n++; o.f += c.fpd ? 1 : 0; rs.set(c.ramo, o); }
    const ramoBand = r => { const o = rs.get(r); if (!o || o.n < 50) return 'amostra pequena'; const m = o.f / o.n; return m <= .2 ? 'até 20%' : m <= .3 ? '20–30%' : m <= .4 ? '30–40%' : 'acima de 40%'; };
    // score por título
    for (const c of C) {
      const comp = c.renda > 0 ? c.vparc / c.renda : NaN;
      const b = {
        hist: c.fpd ? 'nunca pagou' : band(c.pctPago, [-0.01, 0, .25, .5, .75, 1], ['0% (sem parcela 1 listada)', '1–25%', '26–50%', '51–75%', '76–100%']),
        aberto: band(c.n, [0, 1, 2, 4, 99], ['1', '2', '3–4', '5 ou mais']) || '5 ou mais',
        comp: isNaN(comp) ? 'sem renda' : band(comp, [-1, .05, .10, .20, 1e9], ['até 5%', '5–10%', '10–20%', 'acima de 20%']),
        ramo: ramoBand(c.ramo), idade: band(c.idade, [0, 35, 55, 200], ['menos de 35', '35–54', '55 ou mais'])
      };
      let s = 0;
      for (const t of c.T) {
        t.atraso = Math.max(0, Math.round((+CUT - t.venc) / DAY));
        t.b = Object.assign({ atraso: band(t.atraso, [-1, 30, 60, 90, 180, 360, 1e6], ['até 30', '31–60', '61–90', '91–180', '181–360', '>360']),
          valor: band(t.valor, [-1e9, 100, 200, 500, 1e12], ['até R$ 100', 'R$ 100–200', 'R$ 200–500', 'acima de R$ 500']) }, b);
        t.score = 0; for (const k in W) t.score += W[k] * (F[k][t.b[k]] ?? 0.5);
        s += t.score;
      }
      c.score = s / c.T.length; c.faixa = faixaOf(c.score);
      for (const t of c.T) t.faixaCtr = c.faixa;
      // pagamentos depois do 1º atraso
      c.gap = Math.max(0, (c.mx - c.mn + 1) - c.U.size);
      c.pa = Math.max(0, c.pagas - (c.mn - 1)) + c.gap; c.da = c.pa + c.n;
    }
    // recuperação por faixa
    const fx = FAIXAS.map(([k]) => ({ faixa: k, contratos: 0, saldo: 0, vpa: 0, vda: 0, retomou: 0 }));
    for (const c of C) { const o = fx.find(f => f.faixa === c.faixa); o.contratos++; o.saldo += c.saldo; o.vpa += c.pa * c.vparc; o.vda += c.da * c.vparc; if (c.pa > 0) o.retomou++; }
    for (const o of fx) { o.taxaMedida = o.vda > 0 ? o.vpa / o.vda : 0; o.pctRetomou = o.contratos ? o.retomou / o.contratos : 0; }
    const semHistorico = !(fx.reduce((a, o) => a + (o.vpa || 0), 0) > 0);
    // taxa aplicada por faixa: medida na carteira ou de referência
    const modo = opt.modoTaxa || 'auto';
    const fonte = modo === 'medida' || (modo === 'auto' && !semHistorico) ? 'medida' : modo === 'auto' ? 'base3' : modo;
    const taxaDe = { medida: o => o.taxaMedida, base3: o => REF_B3.taxas[o.faixa], unica: () => opt.taxaUnica ?? 0.13, manual: o => (opt.taxasManuais || REF_B3.taxas)[o.faixa] ?? 0 }[fonte];
    for (const o of fx) { o.taxa = taxaDe(o); o.rec = o.taxa * o.saldo; }
    const fonteTaxa = { medida: 'medida na própria carteira', base3: 'de referência: taxas por faixa medidas na Base 3 (carnê)', unica: `de referência: taxa única de ${Math.round((opt.taxaUnica ?? .13) * 1000) / 10}%`, manual: 'informada por faixa na tela' }[fonte];
    const rate = fonte === 'medida' ? fx.reduce((a, o) => a + o.vpa, 0) / Math.max(1e-9, fx.reduce((a, o) => a + o.vda, 0)) : fx.reduce((a, o) => a + o.rec, 0) / Math.max(1e-9, fx.reduce((a, o) => a + o.saldo, 0));
    const R = fx.reduce((a, o) => a + o.rec, 0), face = C.reduce((a, c) => a + c.saldo, 0);
    // prazo: meses entre o 1º atraso e cada parcela paga depois dele
    const lag = new Map();
    for (const c of C) {
      const top = Math.min(Math.max(c.mx, c.pagas + c.n), c.parc || Infinity);
      for (let k = c.mn + 1; k <= top; k++) if (!c.U.has(k)) { const m = k - c.mn; lag.set(m, (lag.get(m) || 0) + (c.vparc || 0)); }
    }
    let lagRows = [...lag.entries()].sort((a, b) => a[0] - b[0]).map(([m, v]) => ({ mes: m, valor: v }));
    const lagTot = lagRows.reduce((a, r) => a + r.valor, 0);
    const prazoRef = !lagTot;
    if (prazoRef) lagRows = REF_B3.lag.map(([m, p]) => ({ mes: m, valor: p }));
    const lt = lagRows.reduce((a, r) => a + r.valor, 0); let acc = 0;
    for (const r of lagRows) { r.peso = r.valor / lt; acc += r.peso; r.acum = acc; }
    const prazo = lagRows.reduce((a, r) => a + r.mes * r.peso, 0);
    const avisos = [];
    const comPagas = T.filter(t => t.pagas > 0).length / T.length, unica = T.filter(t => t.parc === 1).length / T.length;
    if (semHistorico && fonte !== 'medida') avisos.push(`Sem histórico de pagamento depois do 1º atraso: a recuperação usa taxa ${fonteTaxa}. É uma hipótese, não uma medida desta carteira.`);
    else if (semHistorico) avisos.push(`Sem histórico de pagamento: ${comPagas === 0 ? 'QTD PAGAS está vazio ou zerado em todas as linhas' : 'nenhuma parcela paga depois do 1º atraso'}${unica > .8 ? ' e ' + Math.round(unica * 100) + '% das cobranças são de parcela única' : ''}. A taxa medida na carteira é zero, então a recuperação e o preço pelo score de regras não podem ser estimados com esta base.`);
    else if (comPagas < .05) avisos.push(`Histórico de pagamento escasso: só ${Math.round(comPagas * 1000) / 10}% das linhas têm QTD PAGAS acima de zero. Trate a recuperação estimada com cautela.`);
    if (prazoRef) avisos.push('Sem pagamentos depois do atraso para medir o prazo: usado o perfil de recebimento da Base 3 (prazo médio de 2,7 meses), que tende a ser otimista.');
    if (exN) avisos.push(`Excluídos ${exN} títulos de multas, taxas, renegociações e outras receitas (R$ ${Math.round(exV).toLocaleString('pt-BR')}).`);
    if (!opt.dataBase && !corte) avisos.push(`Data-base = último vencimento (${CUT.toISOString().slice(0, 10).split('-').reverse().join('/')}); informe a data de corte se for outra.`);
    return { CUT, COORTE, T, C, fx, R, rate, face, lagRows, prazo, lagObservado: lagTot > 0, prazoRef, nClientes: cliMap.size, avisos, semHistorico: semHistorico && fonte === 'medida', semHistoricoMedido: semHistorico, fonte, fonteTaxa, fonteDataBase, excluidos: { n: exN, v: exV } };
  }

  function price(A, P) {
    // P: {imp, custos, ir, retornos:[...], prazos:[...], oferta}
    const avail = A.R * (1 - P.imp - P.custos) * (1 - P.ir);
    const k = (1 - P.imp - P.custos) * (1 - P.ir);
    const pv = r => A.lagRows.reduce((a, x) => a + x.peso / Math.pow(1 + r, x.mes / 12), 0);
    const ret = P.retornos.map(r => ({ r, sem: avail / (1 + r), com: avail * pv(r) }));
    const r10 = P.retornos.includes(0.10) ? 0.10 : P.retornos[1] ?? P.retornos[0];
    const sens = [A.prazo, ...P.prazos].map(m => ({ m, preco: avail / Math.pow(1 + r10, m / 12) }));
    const of = P.oferta > 0 ? { oferta: P.oferta, resultado: avail - P.oferta, recNec: P.oferta * (1 + r10) / k, retorno: avail / P.oferta - 1 } : null;
    return { avail, k, ret, r10, sens, of };
  }

  function eda(A) {
    const sum = (arr, f) => arr.reduce((a, x) => a + f(x), 0);
    const by = (arr, key, val) => { const m = new Map(); for (const x of arr) { const k = key(x); const o = m.get(k) || { k, n: 0, v: 0 }; o.n++; o.v += val(x); m.set(k, o); } return [...m.values()]; };
    const aging = ['até 30', '31–60', '61–90', '91–180', '181–360', '>360'].map(k => { const ts = A.T.filter(t => t.b.atraso === k); return { k, n: ts.length, v: sum(ts, t => t.valor) }; });
    const top = (arr, n) => { arr.sort((a, b) => b.v - a.v); if (arr.length <= n) return arr; const rest = arr.slice(n); return [...arr.slice(0, n), { k: 'Outros (' + rest.length + ')', n: sum(rest, x => x.n), v: sum(rest, x => x.v) }]; };
    const ramos = top(by(A.C, c => c.ramo, c => c.saldo), 8);
    const ufs = top(by(A.C, c => c.uf || '—', c => c.saldo), 8);
    const q = d => d ? d.getUTCFullYear() + ' T' + (Math.floor(d.getUTCMonth() / 3) + 1) : 'sem data';
    const safra = by(A.C, c => q(c.venda), c => c.saldo).sort((a, b) => a.k < b.k ? -1 : 1);
    const ida = ['menos de 25', '25–34', '35–44', '45–54', '55–64', '65 ou mais', 'sem data'];
    const idade = ida.map(k => ({ k, n: 0, v: 0 }));
    for (const c of A.C) { const i = isNaN(c.idade) ? 6 : c.idade < 25 ? 0 : c.idade < 35 ? 1 : c.idade < 45 ? 2 : c.idade < 55 ? 3 : c.idade < 65 ? 4 : 5; idade[i].n++; idade[i].v += c.saldo; }
    const rnd = ['até R$ 1 mil', 'R$ 1–2 mil', 'R$ 2–3 mil', 'R$ 3–5 mil', 'acima de R$ 5 mil', 'sem renda'];
    const renda = rnd.map(k => ({ k, n: 0, v: 0 }));
    for (const c of A.C) { const r = c.renda; const i = !(r > 0) ? 5 : r <= 1000 ? 0 : r <= 2000 ? 1 : r <= 3000 ? 2 : r <= 5000 ? 3 : 4; renda[i].n++; renda[i].v += c.saldo; }
    const faixa = A.fx.map(o => ({ k: o.faixa, n: o.contratos, v: o.saldo }));
    const atrasos = A.C.map(c => c.atrasoMax).sort((a, b) => a - b);
    const med = atrasos[Math.floor(atrasos.length / 2)];
    const recent = A.C.filter(c => c.venda && c.venda >= A.COORTE);
    return {
      kpi: { face: A.face, titulos: A.T.length, contratos: A.C.length, clientes: A.nClientes, ticket: A.face / A.C.length,
        atrasoMed: med, pct90: sum(A.T.filter(t => t.atraso > 90), t => t.valor) / A.face,
        nuncaPagou: recent.length ? recent.filter(c => c.fpd).length / recent.length : NaN, recentes: recent.length,
        vencMin: new Date(Math.min(...A.T.map(t => +t.venc))), vencMax: new Date(Math.max(...A.T.map(t => +t.venc))) },
      aging, ramos, ufs, safra, idade, renda, faixa
    };
  }

  /* ---------- modelos treinados (veículos e cartão), aplicados sem retreino ---------- */
  function gbm(M, x) {
    let s = M.base;
    for (const T of M.trees) { let i = 0, n = T[0];
      while (!n[4]) { const v = x[n[0]]; i = (v !== v) ? (n[6] ? n[2] : n[3]) : (v <= n[1] ? n[2] : n[3]); n = T[i]; }
      s += n[5]; }
    return 1 / (1 + Math.exp(-s));
  }
  function models(A, MODELS, horizon) {
    if (!MODELS) return null;
    horizon = horizon || 24;
    // veículos: probabilidade de pagamento por título (parcelas pagas e restantes do contrato)
    let Rv = 0;
    for (const t of A.T) {
      const parc = t.parc > 0 ? t.parc : NaN, pg = t.pagas || 0;
      t.pVeic = gbm(MODELS.veic, [pg / parc, pg, isNaN(parc) ? NaN : Math.max(0, parc - pg)]);
      Rv += t.pVeic * t.valor;
    }
    // cartão: risco mensal de quitação por atraso e saldo do contrato, acumulado mês a mês
    const curve = Array.from({ length: horizon }, (_, m) => ({ mes: m + 1, pct: 0, valor: 0 }));
    for (const c of A.C) {
      let surv = 1; const ls = Math.log1p(Math.max(0, c.saldo));
      for (let j = 0; j < horizon; j++) {
        surv *= 1 - gbm(MODELS.cartao, [Math.log1p(Math.max(0, c.atrasoMax) + 30 * j), ls]);
        curve[j].pct += 1 - surv; curve[j].valor += (1 - surv) * c.saldo;
        if (j === 2) c.p90 = 1 - surv;
      }
      c.pCartao = 1 - surv;
    }
    for (const r of curve) r.pct /= A.C.length;
    const Rc = curve[horizon - 1].valor;
    const inc = curve.map((r, i) => ({ mes: r.mes, valor: r.valor - (i ? curve[i - 1].valor : 0) }));
    const it = inc.reduce((a, r) => a + r.valor, 0) || 1;
    let acc = 0; for (const r of inc) { r.peso = r.valor / it; acc += r.peso; r.acum = acc; }
    const prazoC = inc.reduce((a, r) => a + r.mes * r.peso, 0);
    return {
      horizon,
      cartao: { R: Rc, curve, lagRows: inc, prazo: prazoC, contratos: curve[horizon - 1].pct * A.C.length, auc: MODELS.cartao.auc30, aucOot: MODELS.cartao.auc_oot30, n: MODELS.cartao.n },
      veic: { R: Rv, auc: MODELS.veic.auc, n: MODELS.veic.n }
    };
  }
  function scenarios(A, P, M) {
    const pv = (rows, r) => rows.reduce((a, x) => a + x.peso / Math.pow(1 + r, x.mes / 12), 0);
    const mk = (nome, R, rows, prazo, nota) => ({ nome, R, prazo, nota, sem: R * P.k / (1 + P.r10), com: R * P.k * pv(rows, P.r10) });
    const out = [mk('Score de regras', A.R, A.lagRows, A.prazo, 'taxa observada na própria carteira')];
    if (M) {
      out.push(mk('Modelo de cartão', M.cartao.R, M.cartao.lagRows, M.cartao.prazo, `curva de ${M.horizon} meses do modelo`));
      out.push(mk('Modelo de veículos', M.veic.R, A.lagRows, NaN, 'sem prazo próprio: perfil da carteira'));
    }
    return out;
  }
  /* tempo estimado de recuperação: perfil mensal de recebimento × valor disponível após custos e IR */
  function tempo(A, P, precos) {
    const rows = A.lagRows.map(r => ({ mes: r.mes, peso: r.peso, acum: r.acum, rec: r.acum * A.R, disp: r.acum * P.avail }));
    const ate = q => (rows.find(r => r.acum >= q - 1e-9) || rows[rows.length - 1]).mes;
    const payback = p => { if (!(p > 0)) return null; const r = rows.find(x => x.disp >= p - 1e-6); return r ? r.mes : NaN; };
    return { rows, prazo: A.prazo, t50: ate(.5), t90: ate(.9), tFim: rows[rows.length - 1].mes, payback, pb: (precos || []).map(payback) };
  }
  function unify(sheets) {
    const keys = Object.keys(COLS), rows = [], usadas = [], present = new Set(), falta = [];
    for (const s of sheets) { const { idx, missing } = mapColumns(s.header); if (missing.length) { falta.push({ nome: s.nome, missing }); continue; }
      Object.keys(idx).forEach(k => present.add(k)); let n = 0;
      for (const r of s.rows) { if (!r || r.every(v => v == null || v === '')) continue; rows.push(keys.map(k => k in idx ? r[idx[k]] : null)); n++; }
      usadas.push({ nome: s.nome, linhas: n }); }
    const header = keys.map(k => present.has(k) ? COLS[k][0] : '__' + k);
    return { header, rows, usadas, falta };
  }
  root.Engine = { REF_B3, analyze, unify, mapColumns, price, eda, models, scenarios, gbm, tempo, W, WLABEL, F, FAIXAS };
})(typeof window !== 'undefined' ? window : globalThis);
