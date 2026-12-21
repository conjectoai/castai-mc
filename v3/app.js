{
const $ = s => document.querySelector(s);
const esc = v => String(v ?? '').replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
const nf = (d) => new Intl.NumberFormat('pt-BR', { minimumFractionDigits: d, maximumFractionDigits: d });
const fN = (v, d = 0) => nf(d).format(v);
const fP = (v, d = 1) => isFinite(v) ? nf(d).format(v * 100) + '%' : '—';
const fR = v => (v < 0 ? '−' : '') + 'R$ ' + nf(0).format(Math.abs(v));
const fM = v => { const a = Math.abs(v), s = v < 0 ? '−' : '';
  if (a >= 1e6) return s + 'R$ ' + nf(2).format(a / 1e6) + ' mi';
  if (a >= 1e5) return s + 'R$ ' + nf(0).format(a / 1e3) + ' mil';
  if (a >= 1e3) return s + 'R$ ' + nf(1).format(a / 1e3) + ' mil';
  return s + 'R$ ' + nf(0).format(a); };
const fS = v => { const a = Math.abs(v); return a >= 1e6 ? nf(2).format(v / 1e6) + ' mi' : a >= 1e4 ? nf(0).format(v / 1e3) + ' mil' : a >= 1e3 ? nf(1).format(v / 1e3) + ' mil' : nf(0).format(v); };
const fD = d => d ? String(d.getUTCDate()).padStart(2, '0') + '/' + String(d.getUTCMonth() + 1).padStart(2, '0') + '/' + d.getUTCFullYear() : '—';
const pnum = s => { s = String(s || '').trim().replace(/\s/g, ''); if (!s) return NaN; if (s.includes(',')) s = s.replace(/\./g, '').replace(',', '.'); return parseFloat(s); };
window.FMT = { esc, fN, fP, fR, fM, fD };

/* ---------- gráficos em HTML ---------- */
function hbars(rows, o = {}) {
  const max = Math.max(...rows.map(r => r.v), 1);
  return '<div class="d-hb">' + rows.map(r => `<div class="d-hr"><span class="d-hl">${esc(r.k)}</span><span class="d-ht"><i style="width:${(r.v / max * 100).toFixed(1)}%;background:${r.c || o.color || 'var(--d-blue)'}"></i></span><span class="d-hv num">${esc(o.fmt ? o.fmt(r) : fM(r.v))}</span></div>`).join('') + '</div>';
}
function cols(rows, o = {}) {
  const max = Math.max(...rows.map(r => r.v), 1);
  return `<div class="d-cols" style="grid-template-columns:repeat(${rows.length},minmax(0,1fr))">` + rows.map(r => `<div class="d-col"><span class="d-cv num">${esc(o.fmt ? o.fmt(r) : fS(r.v))}</span><span class="d-cb"><i style="height:${Math.max(1, r.v / max * 100).toFixed(1)}%;background:${r.c || o.color || 'var(--d-blue)'}"></i></span><span class="d-cl">${esc(r.k)}</span></div>`).join('') + '</div>';
}
const D_CSS = `
.d{--d-blue:#2F6FB5;--d-sun:#F2A93B;--d-navy:#13263D;--d-card:var(--card,#fff);--d-line:var(--line,#D5DCE3);--d-mute:var(--mute,#556270);display:grid;gap:20px}
.d h2{font-size:clamp(24px,3vw,32px);max-width:30ch}.d h3{font-size:17px;margin-bottom:12px}
.d-sub{color:var(--d-mute);margin:6px 0 0;font-size:14px}
.d-k{display:grid;grid-template-columns:repeat(auto-fit,minmax(170px,1fr));gap:12px}
.d-k div{background:var(--d-card);border-radius:12px;padding:14px 16px}.d-k b{display:block;font-family:'Space Grotesk',Arial;font-size:clamp(22px,2.4vw,28px);color:var(--d-blue);line-height:1.15}.d-k span{font-size:13px;color:var(--d-mute)}
.d-k .hi{background:var(--d-navy)}.d-k .hi b{color:var(--d-sun)}.d-k .hi span{color:#C9D3DD}
.d-g{display:grid;grid-template-columns:repeat(2,minmax(0,1fr));gap:16px}
.d-c{background:var(--d-card);border-radius:14px;padding:18px}.d-c p{font-size:13px;color:var(--d-mute);margin:10px 0 0}
.d-hb{display:grid;gap:7px}.d-hr{display:grid;grid-template-columns:minmax(0,13em) minmax(0,1fr) 6.5em;gap:10px;align-items:center;font-size:13px}
.d-hl{overflow:hidden;text-overflow:ellipsis;white-space:nowrap}.d-ht{height:16px;background:color-mix(in srgb,var(--d-line) 45%,transparent);border-radius:4px;overflow:hidden}.d-ht i{display:block;height:100%;border-radius:4px}.d-hv{text-align:right}
.d-cols{display:grid;gap:8px;height:220px;align-items:end}.d-col{display:grid;grid-template-rows:auto minmax(0,1fr) auto;height:100%;gap:4px;text-align:center}
.d-cb{display:flex;align-items:flex-end;justify-content:center}.d-cb i{display:block;width:72%;border-radius:4px 4px 0 0}.d-cv{font-size:11px;line-height:1.2}.d-cl{font-size:12px;color:var(--d-mute);line-height:1.2}
.d table{width:100%;border-collapse:collapse;font-size:14px}.d th{text-align:left;background:var(--d-navy);color:#F2EEE6;padding:8px 10px;font-weight:600}.d td{padding:8px 10px;border-bottom:1px solid var(--d-line)}.d td.r,.d th.r{text-align:right}
.num{font-variant-numeric:tabular-nums;white-space:nowrap}
.d-av{background:#FFF4E0;border:1px solid #F2A93B;color:#5A3B00;border-radius:12px;padding:14px 18px;font-size:14px}.d-av ul{margin:6px 0 0;padding-left:18px}
@media(max-width:760px){.d-g{grid-template-columns:1fr}.d-hr{grid-template-columns:minmax(0,7em) minmax(0,1fr) 5.5em}.d-cl{font-size:10px}.d-cv{font-size:10px}}`;
window.D_CSS = D_CSS;

function dashHTML(c) {
  const { A, P, E, meta } = c, k = E.kpi;
  const agC = ['#9DBE3B', '#3A8FA0', '#2F6FB5', '#1D3654', '#F2A93B', '#C0392B'];
  const fxC = { A: '#2F6FB5', B: '#3A8FA0', C: '#9DBE3B', D: '#F2A93B', E: '#C0392B' };
  const p10 = P.ret.find(x => x.r === P.r10) || P.ret[0];
  const av = (A.avisos || []).length ? `<div class="d-av"><b>Atenção</b><ul>${A.avisos.map(x => `<li>${esc(x)}</li>`).join('')}</ul></div>` : '';
  return `<div class="d">${av}
  <div><h2>${esc(fM(k.face))} vencidos em ${fN(k.contratos)} contratos; ${fP(k.pct90, 0)} do saldo passou de 90 dias</h2>
  <p class="d-sub">${esc(meta.nome)} · ${fN(k.titulos)} parcelas vencidas entre ${fD(k.vencMin)} e ${fD(k.vencMax)} · data-base ${fD(A.CUT)} (${esc(A.fonteDataBase || '')})${A.abas ? ' · abas: ' + esc(A.abas.map(u => u.nome + ' (' + fN(u.linhas) + ')').join(', ')) : ''}</p></div>
  <div class="d-k">
    <div><b>${esc(fM(k.face))}</b><span>valor de face vencido</span></div>
    <div><b>${fN(k.titulos)}</b><span>parcelas vencidas</span></div>
    <div><b>${fN(k.contratos)}</b><span>contratos de ${fN(k.clientes)} clientes</span></div>
    <div><b>${esc(fR(k.ticket))}</b><span>saldo médio por contrato</span></div>
    <div><b>${fN(k.atrasoMed)} dias</b><span>atraso mediano do contrato</span></div>
    <div><b>${fP(k.nuncaPagou, 0)}</b><span>dos contratos recentes nunca pagaram</span></div>
  </div>
  <div class="d-k">
    <div class="hi"><b>${esc(fM(A.R))}</b><span>recuperação estimada pelo score (${fP(A.R / A.face)} da face)</span></div>
    <div class="hi"><b>${esc(fM(p10.sem))}</b><span>preço para retorno de ${fP(P.r10, 0)} sobre o valor pago</span></div>
    <div class="hi"><b>${fN(A.prazo, 1)} meses</b><span>prazo médio de recebimento observado</span></div>
  </div>
  <div class="d-g">
    <div class="d-c"><h3>Saldo por dias de atraso da parcela</h3>${cols(E.aging.map((r, i) => ({ ...r, c: agC[i] })))}<p>Parcelas com mais de 90 dias somam ${fP(k.pct90, 0)} do saldo.</p></div>
    <div class="d-c"><h3>Saldo por faixa do score de regras</h3>${cols(E.faixa.map(r => ({ ...r, c: fxC[r.k] })))}<p>Faixa A: score ≥ 60, maior chance de pagar. Faixa E: score abaixo de 30.</p></div>
    <div class="d-c"><h3>Saldo por ramo da loja</h3>${hbars(E.ramos)}</div>
    <div class="d-c"><h3>Saldo por UF do cliente</h3>${hbars(E.ufs, { color: '#3A8FA0' })}</div>
    <div class="d-c"><h3>Saldo por safra de venda</h3>${cols(E.safra.slice(-10), { color: '#1D3654' })}<p>Últimas ${Math.min(10, E.safra.length)} safras trimestrais. Valores das colunas em R$.</p></div>
    <div class="d-c"><h3>Quando chega o dinheiro de quem volta a pagar</h3>${cols(A.lagRows.slice(0, 12).map(r => ({ k: r.mes + 'º', v: r.peso })), { color: '#F2A93B', fmt: r => fP(r.v, 0) })}<p>Meses entre a 1ª parcela em atraso e cada parcela paga depois dela, ponderado pelo valor. Média de ${fN(A.prazo, 1)} meses.</p></div>
    <div class="d-c"><h3>Saldo por idade na compra</h3>${hbars(E.idade.filter(r => r.n), { color: '#9DBE3B' })}</div>
    <div class="d-c"><h3>Saldo por renda declarada</h3>${hbars(E.renda.filter(r => r.n), { color: '#2F6FB5' })}</div>
  </div>
  <div class="d-c"><h3>Recuperação estimada por faixa do score</h3><div class="scroll"><table>
    <thead><tr><th>Faixa</th><th class="r">Contratos</th><th class="r">Saldo</th><th class="r">Voltaram a pagar</th><th class="r">Taxa de pagamento em atraso</th><th class="r">Recuperação</th></tr></thead>
    <tbody>${A.fx.map(o => `<tr><td><b>${o.faixa}</b></td><td class="r num">${fN(o.contratos)}</td><td class="r num">${esc(fM(o.saldo))}</td><td class="r num">${fP(o.pctRetomou)}</td><td class="r num">${fP(o.taxa)}</td><td class="r num">${esc(fM(o.rec))}</td></tr>`).join('')}
    <tr><td><b>Total</b></td><td class="r num"><b>${fN(A.C.length)}</b></td><td class="r num"><b>${esc(fM(A.face))}</b></td><td></td><td class="r num"><b>${fP(A.rate)}</b></td><td class="r num"><b>${esc(fM(A.R))}</b></td></tr></tbody></table></div>
    <p>${A.fonte === 'medida' ? 'Taxa = R$ pagos depois do 1º atraso do contrato ÷ R$ vencidos desde então, medida na própria carteira.' : 'Taxa ' + esc(A.fonteTaxa) + '. O score de regras ordena os contratos; a taxa de cada faixa vem de fora desta carteira.'}</p></div>
  ${c.M ? `<div class="d-c"><h3>Recuperação e preço pelos três modelos</h3><div class="scroll"><table>
    <thead><tr><th>Modelo</th><th class="r">Recuperação</th><th class="r">% da face</th><th class="r">Prazo médio</th><th class="r">Preço ${fP(P.r10, 0)} sem prazo</th><th class="r">Preço ${fP(P.r10, 0)} a.a. com prazo</th></tr></thead>
    <tbody>${c.S.map(s => `<tr><td><b>${esc(s.nome)}</b><br><span style="font-size:12px;color:var(--d-mute)">${esc(s.nota)}</span></td><td class="r num">${esc(fM(s.R))}</td><td class="r num">${fP(s.R / A.face, 2)}</td><td class="r num">${isFinite(s.prazo) ? fN(s.prazo, 1) + ' meses' : 'n/d'}</td><td class="r num">${esc(fM(s.sem))}</td><td class="r num">${esc(fM(s.com))}</td></tr>`).join('')}</tbody></table></div>
    <p>Cartão: risco mensal de quitação por atraso e saldo do contrato (AUC ${fN(c.M.cartao.auc, 2)} em contas com 30+ dias), treinado em contas com pouco atraso; tende a subestimar. Veículos: probabilidade de pagamento por parcelas pagas e restantes (AUC ${fN(c.M.veic.auc, 2)}), treinado em outra carteira. Os modelos são aplicados como foram treinados, sem recalibrar.</p></div>` : ''}
  </div>`;
}
window.dashHTML = dashHTML;

/* ---------- relatório de uma página (A4, 794 × 1123 px) ---------- */
function reportHTML(c) {
  const { A, P, E, meta } = c, k = E.kpi;
  const SG = "font-family:'Space Grotesk',Arial,sans-serif";
  const lab = x => `<p style="margin:0;${SG};font-weight:700;font-size:11px;letter-spacing:.18em;color:#2F6FB5">${x}</p>`;
  const h2 = x => `<h2 style="margin:0;${SG};font-weight:700;font-size:17px;line-height:1.25;color:#13263D">${x}</h2>`;
  const TH = 'padding:5px 6px;background:#13263D;color:#F2EEE6;font-weight:600';
  const TD = 'padding:4px 6px;border-bottom:1px solid #D5DCE3';
  const table = (hdr, rows, al) => `<table style="width:100%;border-collapse:collapse;font-size:12px;line-height:1.35"><thead><tr>${hdr.map((x, i) => `<th style="text-align:${al[i]};${TH}">${x}</th>`).join('')}</tr></thead><tbody>${rows.map(r => '<tr>' + r.map((x, i) => `<td style="${TD};text-align:${al[i]};white-space:nowrap">${x}</td>`).join('') + '</tr>').join('')}</tbody></table>`;
  const stat = (v, t, dark) => { const [bg, vc, tc] = dark ? ['#13263D', '#F2A93B', '#C9D3DD'] : ['#FFFFFF', '#2F6FB5', '#556270'];
    return `<div style="background:${bg};border-radius:12px;padding:14px 16px;display:flex;flex-direction:column;gap:4px"><p style="margin:0;${SG};font-weight:700;font-size:30px;line-height:1.1;color:${vc}">${v}</p><p style="margin:0;font-size:12px;line-height:1.4;color:${tc}">${t}</p></div>`; };
  const ul = (items, tag = 'ul') => `<${tag} style="margin:0;padding-left:${tag === 'ul' ? 16 : 18}px;font-size:12.5px;line-height:1.5;display:flex;flex-direction:column;gap:3px">${items.map(i => `<li>${i}</li>`).join('')}</${tag}>`;
  const p10 = P.ret.find(x => x.r === P.r10) || P.ret[0];
  const fx = A.fx, fa = fx[0];
  const ce = fx.slice(2); const ceRate = ce.reduce((a, o) => a + o.rec, 0) / Math.max(1, ce.reduce((a, o) => a + o.saldo, 0));
  const ratio = ceRate > 0 ? fa.taxa / ceRate : NaN;
  const ret = A.C.filter(x => x.pa > 0).length / A.C.length;
  const lt = (A.fx.map(o => o.taxa));
  const of = P.of;
  const ofTxt = of ? ` A ${esc(fM(of.oferta))}, este cenário dá ${of.resultado < 0 ? 'prejuízo' : 'lucro'} de ${esc(fM(Math.abs(of.resultado)))}.` : '';
  const pz = fN(A.prazo, 1);
  const s24 = P.sens.find(s => s.m === 24), s12 = P.sens.find(s => s.m === 12);
  const T = c.T, pbt = m => m == null ? '' : isNaN(m) ? 'não volta' : 'volta no ' + m + 'º mês';
  const box = A.semHistorico ? `<strong style="color:#F2A93B">Sem pagamentos observados:</strong> não há como medir taxa nem tempo de recuperação nesta base.` : A.prazoRef ? `<strong style="color:#F2A93B">Tempo (perfil da Base 3):</strong> 50% em ${T.t50} e 90% em ${T.t90} meses. O preço sugerido ${pbt(T.pb[0])}` + (of ? `; ${esc(fM(of.oferta))}, ${pbt(T.pb[1])}.` : '.') : A.semHistorico ? `<strong style="color:#F2A93B">Sem pagamentos observados:</strong> não há como medir taxa nem tempo de recuperação nesta base.` : `<strong style="color:#F2A93B">Tempo de recuperação:</strong> 50% em ${T.t50} e 90% em ${T.t90} meses. O preço sugerido ${pbt(T.pb[0])}` + (of ? `; ${esc(fM(of.oferta))}, ${pbt(T.pb[1])}.` : '.');
  return `<div style="width:794px;height:1123px;box-sizing:border-box;position:relative;overflow:hidden;background:#F5F3EE;font-family:Inter,Arial,sans-serif;color:#16222F;display:flex;flex-direction:column">
  <header style="background:#13263D;padding:32px 48px 26px;display:flex;justify-content:space-between;align-items:flex-start;gap:24px">
    <div style="display:flex;flex-direction:column;gap:10px;max-width:500px">
      <p style="margin:0;${SG};font-weight:700;font-size:12px;letter-spacing:.18em;color:#F2A93B">PARECER TÉCNICO · ${esc(meta.nome.toUpperCase())}</p>
      <h1 style="margin:0;${SG};font-weight:700;font-size:32px;line-height:1.12;color:#F2EEE6">Preço da carteira de carnê pelo score de regras</h1>
      <p style="margin:0;font-size:13px;line-height:1.5;color:#C9D3DD">${esc(fM(A.face))} em ${fN(k.titulos)} parcelas vencidas · ${fN(k.contratos)} contratos · data-base ${fD(A.CUT)}</p>
    </div>
    <div style="display:flex;align-items:center;padding-top:4px"><img src="${ASSETS.mc}" alt="Mendes &amp; Cunha" style="width:174px;height:43px;object-fit:contain;display:block"></div>
  </header>
  <main style="flex:1;padding:20px 48px 0;display:flex;flex-direction:column;gap:12px">
    <section style="display:flex;flex-direction:column;gap:10px">
      ${A.semHistorico ? `<p style="margin:0;font-size:14px;line-height:1.5"><strong style="color:#C0392B">Base sem histórico de pagamento.</strong> ${esc(A.avisos[0] || '')} Os modelos treinados em outras carteiras ficam só como referência.</p>` : `<p style="margin:0;font-size:14px;line-height:1.5">${A.fonte === 'medida' ? 'Aplicados somente aos dados da própria carteira, a análise descritiva e o score de regras estimam' : 'Com o score de regras desta carteira e taxas de referência por faixa, estima-se'} recuperação de ${esc(fM(A.R))} (${fP(A.R / A.face)} do valor de face). Com os custos da DRE de referência, isso sugere <strong style="color:#13263D">oferta de até ${esc(fM(p10.sem))} para retorno de ${fP(P.r10, 0)} sobre o valor pago</strong>.${ofTxt}</p>`}
      <div style="display:grid;grid-template-columns:repeat(3,minmax(0,1fr));gap:12px">
        ${stat(esc(fM(p10.sem)), 'oferta sugerida para retorno de ' + fP(P.r10, 0), true)}${stat(esc(fM(A.R)), 'recuperação estimada (' + fP(A.R / A.face) + ' da face)')}${stat(esc(fM(P.avail)), 'preço que zera o lucro')}
      </div>
    </section>
    <div style="display:grid;grid-template-columns:repeat(2,minmax(0,1fr));gap:16px">
      <section style="background:#fff;border-radius:12px;padding:16px 18px;display:flex;flex-direction:column;gap:8px">
        ${lab('1 · RECUPERAÇÃO POR FAIXA DO SCORE')}${h2(A.fonte === 'medida' ? 'Taxa observada na própria carteira' : 'Taxa de referência por faixa')}
        <p style="margin:0;font-size:12.5px;line-height:1.5">Score de 7 critérios; atraso (30) e histórico de pagamento (25) pesam mais. ${A.fonte === 'medida' ? `Taxa = R$ pagos depois do 1º atraso do contrato ÷ R$ vencidos desde então. ${fP(ret, 0)} dos contratos voltaram a pagar na janela observada.` : `A carteira não mostra pagamentos depois do 1º atraso; a taxa de cada faixa é ${esc(A.fonteTaxa)}.`}</p>
        ${table(['Faixa', 'Saldo', 'Taxa', 'Recuperação'], [...fx.map((o, i) => [`<strong>${o.faixa}</strong> (${['≥ 60', '50–59', '40–49', '30–39', '&lt; 30'][i]})`, esc(fM(o.saldo)), fP(o.taxa), esc(fM(o.rec))]),
          ['<strong>Total</strong>', `<strong>${esc(fM(A.face))}</strong>`, `<strong>${fP(A.rate)}</strong>`, `<strong>${esc(fM(A.R))}</strong>`]], ['left', 'right', 'right', 'right'])}
        <p style="margin:0;font-size:12px;line-height:1.4;color:#556270">${isFinite(ratio) && ratio > 1 ? `A faixa A paga ${fN(ratio, 1)} vezes mais que as faixas C a E e tem ${fP(fa.saldo / A.face, 0)} do saldo.` : `A faixa A tem ${fP(fa.saldo / A.face, 0)} do saldo.`}</p>
      </section>
      <section style="background:#fff;border-radius:12px;padding:16px 18px;display:flex;flex-direction:column;gap:8px">
        ${lab('2 · PRECIFICAÇÃO PELA DRE')}${h2('Sobram ' + fP(P.k) + ' para comprar e lucrar')}
        <p style="margin:0;font-size:12.5px;line-height:1.5">Preço = recuperação × ${fP(P.k)} ÷ (1 + retorno); com prazo, retorno ao ano.</p>
        ${table(['Retorno', 'Sem prazo', 'Prazo de ' + pz + ' meses'], P.ret.map(x => [fP(x.r, 0), esc(fM(x.sem)), `<strong>${esc(fM(x.com))}</strong>`]), ['left', 'right', 'right'])}
        ${c.M ? table(['Modelo', 'Recupera', 'Prazo médio', 'Preço ' + fP(P.r10, 0)], c.S.map((s, i) => { const nm = s.nome.replace('Modelo de ', '').replace('Score de regras', 'Regras'); const v = [nm.charAt(0).toUpperCase() + nm.slice(1), esc(fM(s.R)), isFinite(s.prazo) ? fN(s.prazo, 1) + ' meses' : 'n/d', esc(fM(s.sem))]; return i ? v : v.map(x => `<strong>${x}</strong>`); }), ['left', 'right', 'right', 'right'])
          : table(['Prazo médio', 'Preço a ' + fP(P.r10, 0) + ' a.a.', '% da face'], P.sens.map((s, i) => [i ? fN(s.m, 0) + ' meses' : `<strong>${pz} meses</strong>`, i ? esc(fM(s.preco)) : `<strong>${esc(fM(s.preco))}</strong>`, fP(s.preco / A.face, 2)]), ['left', 'right', 'right'])}
        <div style="background:#13263D;border-radius:10px;padding:10px 12px"><p style="margin:0;font-size:12px;line-height:1.45;color:#F2EEE6">${box}</p></div>
      </section>
    </div>
    <div style="display:grid;grid-template-columns:repeat(2,minmax(0,1fr));gap:16px">
      <section style="display:flex;flex-direction:column;gap:6px">${lab('3 · RESSALVAS')}
        ${ul(['Quem quitou tudo saiu da base: a taxa tende a subestimar.', 'Pagar parcelas novas não garante pagar as antigas: tende a superestimar.', 'Pesos do score definidos por julgamento; prazo medido só em quem retomou.'])}</section>
      <section style="display:flex;flex-direction:column;gap:6px">${lab('4 · PRÓXIMOS PASSOS')}
        ${ul([`Ofertar até ${esc(fM(p10.sem))} ou atrelar o preço à recuperação.`, 'Pedir ao vendedor o histórico de pagamentos com data.', `Cobrar primeiro a faixa A (taxa de ${fP(fa.taxa)}).`, 'Recalibrar as taxas após 3 meses de cobrança.'], 'ol')}</section>
    </div>
    <p style="margin:0;font-size:12px;line-height:1.4;font-style:italic;color:#556270">“A pergunta certa é geralmente mais importante do que a resposta certa para a pergunta errada.” — Alvin Toffler</p>
  </main>
  <footer style="padding:0 48px 22px"><p style="margin:0;font-size:12px;line-height:1.4;color:#556270;max-width:700px">Fontes: ${esc(meta.arquivo)}, ${c.M ? 'modelos de cartão e veículos e ' : ''}DRE de referência. Conjecto Analytics · Fortaleza, ${esc(meta.hoje)}.</p></footer>
  <div style="display:grid;grid-template-columns:repeat(3,minmax(0,1fr));height:10px"><div style="background:#3A8FA0"></div><div style="background:#9DBE3B"></div><div style="background:#2F6FB5"></div></div>
</div>`;
}
window.reportHTML = reportHTML;

/* ---------- fluxo da página ---------- */
let FILE = null; window.CTX = null;
const status = (t, err) => { const s = $('#status'); s.textContent = t; s.className = 'status' + (err ? ' err' : ''); };
const prog = v => { $('#prog').style.width = (v * 100) + '%'; };
const tick = () => new Promise(r => setTimeout(r, 30));
function setFile(f) { if (!f) return; FILE = f; $('#fname').textContent = f.name + ' · ' + fN(f.size / 1024 / 1024, 1) + ' MB'; $('#run').disabled = false; status('Pronto. Revise as premissas e clique em Gerar análise.'); }
$('#arq').addEventListener('change', e => setFile(e.target.files[0]));
const syncModo = () => { const m = $('#p_modo').value; $('#w_unica').hidden = m !== 'unica'; $('#w_man').hidden = m !== 'manual'; };
$('#p_modo').addEventListener('change', syncModo); syncModo();
const dz = $('#drop');
['dragenter', 'dragover'].forEach(ev => dz.addEventListener(ev, e => { e.preventDefault(); dz.classList.add('over'); }));
['dragleave', 'drop'].forEach(ev => dz.addEventListener(ev, e => { e.preventDefault(); dz.classList.remove('over'); }));
dz.addEventListener('drop', e => setFile(e.dataTransfer.files[0]));

function params() {
  const pct = (id, def) => { const v = pnum($(id).value); return isFinite(v) ? v / 100 : def; };
  const rets = String($('#p_ret').value).split(/[;\s]+/).map(pnum).filter(v => isFinite(v) && v >= 0).map(v => v / 100);
  return { nome: $('#p_nome').value.trim() || 'Carteira de carnê', db: $('#p_db').value || null,
    imp: pct('#p_imp', .0365), custos: pct('#p_cus', .8444), ir: pct('#p_ir', .1088),
    retornos: rets.length ? rets.slice(0, 5) : [.05, .10, .15], prazos: [6, 12, 24], oferta: pnum($('#p_of').value) || 0,
    modoTaxa: $('#p_modo').value, taxaUnica: pct('#p_unica', .13), excluir: $('#p_excl').checked,
    taxasManuais: Object.fromEntries(['A', 'B', 'C', 'D', 'E'].map(f => [f, pct('#p_t' + f, Engine.REF_B3.taxas[f])])) };
}
$('#par').addEventListener('submit', async e => {
  e.preventDefault(); if (!FILE) return;
  $('#run').disabled = true;
  try {
    status('Lendo a planilha…'); prog(.1); await tick();
    const buf = await FILE.arrayBuffer(); prog(.3); await tick();
    const wb = XLSX.read(buf, { type: 'array', cellDates: true, dense: true });
    // lê todas as abas que têm cabeçalho com VENCIMENTO (ex.: Layout CPF e Layout CNPJ)
    const sheets = [];
    for (const n of wb.SheetNames) { const r = XLSX.utils.sheet_to_json(wb.Sheets[n], { header: 1, raw: true, defval: null }); if (r.length < 2) continue;
      let h = 0; while (h < Math.min(10, r.length) && !r[h].some(v => /^\s*VENCIMENTO\s*$/i.test(String(v ?? '')))) h++;
      if (h < Math.min(10, r.length)) sheets.push({ nome: n, header: r[h], rows: r.slice(h + 1) }); }
    if (!sheets.length) throw new Error('Nenhuma aba com a coluna VENCIMENTO no cabeçalho.');
    const U = Engine.unify(sheets);
    if (!U.usadas.length) throw new Error('Colunas obrigatórias não encontradas: ' + U.falta.map(f => f.nome + ' (' + f.missing.join(', ') + ')').join('; '));
    status('Calculando score, recuperação e preços de ' + fN(U.rows.length) + ' linhas em ' + U.usadas.map(u => u.nome).join(' + ') + '…'); prog(.55); await tick();
    const p = params();
    const A = Engine.analyze(U.header, U.rows, { dataBase: p.db, modoTaxa: p.modoTaxa, taxaUnica: p.taxaUnica, taxasManuais: p.taxasManuais, excluir: p.excluir });
    A.abas = U.usadas; if (U.falta.length) A.avisos.push('Abas ignoradas por falta de colunas obrigatórias: ' + U.falta.map(f => f.nome).join(', ') + '.');
    const P = Object.assign(Engine.price(A, p), { imp: p.imp, custos: p.custos, ir: p.ir });
    const E = Engine.eda(A); prog(.7);
    status('Aplicando os modelos treinados de cartão e de veículos…'); await tick();
    const M = window.MODELS ? Engine.models(A, MODELS, 24) : null; const S = Engine.scenarios(A, P, M); prog(.9); await tick();
    const hoje = new Date(); const meta = { nome: p.nome, arquivo: FILE.name, hoje: String(hoje.getDate()).padStart(2, '0') + '/' + String(hoje.getMonth() + 1).padStart(2, '0') + '/' + hoje.getFullYear() };
    const p10 = P.ret.find(x => x.r === P.r10) || P.ret[0];
    const T = Engine.tempo(A, P, [p10.sem, P.of ? P.of.oferta : 0]);
    window.CTX = { A, P, E, M, S, T, meta, p };
    render(); prog(1);
    status(`Pronto: ${fN(A.T.length)} parcelas em ${fN(A.C.length)} contratos (${A.abas.map(u => u.nome).join(' + ')}). Recuperação estimada de ${fM(A.R)}.` + (A.avisos.length ? ' Atenção: ' + A.avisos.length + (A.avisos.length > 1 ? ' avisos' : ' aviso') + ' no dashboard.' : ''));
    $('#res').scrollIntoView({ behavior: 'smooth', block: 'start' });
  } catch (err) { console.error(err); status(err.message || String(err), true); prog(0); }
  $('#run').disabled = false;
});

function fitReport() {
  const h = $('#repHolder'), box = h.parentElement; const s = Math.min(1, (box.clientWidth - 40) / 794);
  h.style.width = 794 * s + 'px'; h.style.height = 1123 * s + 'px'; const inner = h.firstElementChild; if (inner) { inner.style.transform = `scale(${s})`; inner.style.transformOrigin = 'top left'; }
}
function render() {
  const c = window.CTX;
  if (!document.getElementById('dcss')) { const st = document.createElement('style'); st.id = 'dcss'; st.textContent = D_CSS; document.head.appendChild(st); }
  $('#tab-dash').innerHTML = dashHTML(c);
  $('#repHolder').innerHTML = '<div>' + reportHTML(c) + '</div>';
  $('#res').classList.add('on'); fitReport();
}
const ro = new ResizeObserver(() => { if (window.CTX && !$('#tab-rep').hidden) fitReport(); }); ro.observe(document.body);
document.querySelectorAll('.tabs button').forEach(b => b.addEventListener('click', () => {
  document.querySelectorAll('.tabs button').forEach(x => x.setAttribute('aria-selected', x === b));
  $('#tab-dash').hidden = b.dataset.tab !== 'dash'; $('#tab-rep').hidden = b.dataset.tab !== 'rep'; if (b.dataset.tab === 'rep') fitReport();
}));
}
