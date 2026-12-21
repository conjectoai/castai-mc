{
const { esc, fN, fP, fR, fM, fD } = window.FMT;
const $ = s => document.querySelector(s);
const loaded = {};
const need = src => loaded[src] || (loaded[src] = new Promise((ok, no) => { const s = document.createElement('script'); s.src = src; s.onload = ok; s.onerror = () => no(new Error('Não foi possível carregar ' + src)); document.head.appendChild(s); }));
const say = (t, err) => { const s = $('#dlstatus'); s.textContent = t; s.className = 'status' + (err ? ' err' : ''); };
const slug = s => s.normalize('NFD').replace(/[̀-ͯ]/g, '').replace(/[^A-Za-z0-9]+/g, '_').replace(/^_|_$/g, '') || 'Carteira';

let DL = null; let dlTried = false;
async function save(filename, blob) {
  if (!dlTried) { dlTried = true; try { DL = window.claude && window.claude.use ? await window.claude.use('downloads') : null; } catch (e) { DL = null; } }
  if (DL) {
    try { await DL.save({ filename, data: blob }); return 'saved'; }
    catch (e) { if (e && e.code === 'declined') return 'declined'; throw new Error(e && e.message ? e.message : 'O download não foi permitido nesta visualização.'); }
  }
  const a = document.createElement('a'); a.href = URL.createObjectURL(blob); a.download = filename; document.body.appendChild(a); a.click(); a.remove();
  setTimeout(() => URL.revokeObjectURL(a.href), 4000); return 'saved';
}

/* ---------- 1. relatório em PDF ---------- */
async function makePDF(c) {
  await Promise.all([need('lib/html2canvas.min.js'), need('lib/jspdf.umd.min.js')]);
  const host = document.createElement('div');
  host.style.cssText = 'position:fixed;left:-12000px;top:0;width:794px;height:1123px;z-index:-1';
  host.innerHTML = reportHTML(c); document.body.appendChild(host);
  try {
    if (document.fonts && document.fonts.ready) await document.fonts.ready;
    const cv = await html2canvas(host.firstElementChild, { scale: 2, backgroundColor: '#F5F3EE', useCORS: true, logging: false });
    const pdf = new window.jspdf.jsPDF({ orientation: 'p', unit: 'mm', format: 'a4', compress: true });
    pdf.addImage(cv.toDataURL('image/jpeg', 0.93), 'JPEG', 0, 0, 210, 297);
    pdf.setProperties({ title: 'Parecer técnico — ' + c.meta.nome, author: 'Conjecto Analytics' });
    return pdf.output('blob');
  } finally { host.remove(); }
}

/* ---------- 4. dashboard em HTML ---------- */
function makeHTML(c) {
  const doc = `<!DOCTYPE html><html lang="pt-BR"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width, initial-scale=1"><title>Dashboard — ${esc(c.meta.nome)}</title>
<link href="https://fonts.googleapis.com/css2?family=Inter:wght@400;600&family=Space+Grotesk:wght@600;700&display=swap" rel="stylesheet">
<style>:root{--card:#fff;--line:#D5DCE3;--mute:#556270}*{box-sizing:border-box;min-width:0}body{margin:0;background:#F5F3EE;color:#16222F;font:16px/1.55 Inter,Arial,sans-serif}h1,h2,h3{font-family:'Space Grotesk',Arial,sans-serif;line-height:1.1;margin:0}
main{max-width:1240px;margin:0 auto;padding:32px max(4vw,16px)}.scroll{overflow-x:auto}footer{max-width:1240px;margin:0 auto;padding:0 max(4vw,16px) 32px;font-size:13px;color:#556270}${D_CSS}</style></head>
<body><main>${dashHTML(c)}</main><footer>Gerado em ${esc(c.meta.hoje)} a partir de ${esc(c.meta.arquivo)}. Conjecto Analytics · Fortaleza.</footer></body></html>`;
  return new Blob([doc], { type: 'text/html' });
}

/* ---------- 2. planilha de simulação ---------- */
async function makeXLSX(c) {
  await need('lib/exceljs.min.js');
  const { A, P, meta } = c;
  const wb = new ExcelJS.Workbook(); wb.creator = 'Conjecto Analytics'; wb.created = new Date();
  wb.calcProperties = { fullCalcOnLoad: true };
  const FONT = { name: 'Arial', size: 10 }, BLUE = { ...FONT, color: { argb: 'FF0000FF' } }, GREEN = { ...FONT, color: { argb: 'FF008000' } }, BOLD = { ...FONT, bold: true };
  const HF = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF13263D' } }, HFONT = { ...FONT, bold: true, color: { argb: 'FFFFFFFF' } }, YEL = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFFFFF00' } };
  const MONEY = '#,##0.00', MONEY0 = '#,##0', PCT = '0.0%', PCT2 = '0.00%';
  const put = (ws, addr, v, numFmt, font) => { const cl = ws.getCell(addr); cl.value = v; if (numFmt) cl.numFmt = numFmt; cl.font = font || FONT; return cl; };
  const F = (f, r) => ({ formula: f.replace(/^=/, ''), result: r });
  const hdr = (ws, row, labels) => { labels.forEach((l, i) => { const cl = ws.getRow(row).getCell(i + 1); cl.value = l; cl.font = HFONT; cl.fill = HF; cl.alignment = { wrapText: true, vertical: 'middle' }; }); ws.getRow(row).height = 30; };
  const title = (ws, t, sub) => { put(ws, 'A1', t, null, { name: 'Arial', size: 13, bold: true }); if (sub) put(ws, 'A2', sub, null, { ...FONT, italic: true, color: { argb: 'FF666666' } }); };

  const S = wb.addWorksheet('Simulação', { views: [{ state: 'frozen', ySplit: 2 }] });
  const FX = wb.addWorksheet('Recuperação por faixa');
  const PZ = wb.addWorksheet('Prazo');
  const MD = c.M ? wb.addWorksheet('Modelos') : null;
  const CR = wb.addWorksheet('Critérios do score');
  const TT = wb.addWorksheet('Títulos', { views: [{ state: 'frozen', ySplit: 1 }] });
  // ---- Recuperação por faixa
  title(FX, 'Recuperação estimada por faixa do score de regras', 'Taxa = R$ pagos depois do 1º atraso do contrato ÷ R$ vencidos desde então (pagos + em aberto). Faixas: A ≥ 60 · B 50–59 · C 40–49 · D 30–39 · E < 30.');
  hdr(FX, 4, ['Faixa', 'Contratos', 'Saldo vencido (R$)', '% que voltou a pagar', 'R$ pagos após o atraso', 'R$ vencidos desde o atraso', 'Taxa de pagamento em atraso', 'Recuperação estimada (R$)']);
  A.fx.forEach((o, i) => { const r = 5 + i;
    put(FX, 'A' + r, o.faixa, null, BOLD); put(FX, 'B' + r, o.contratos, MONEY0, BLUE); put(FX, 'C' + r, +o.saldo.toFixed(2), MONEY, BLUE); put(FX, 'D' + r, o.pctRetomou, PCT, BLUE);
    put(FX, 'E' + r, +o.vpa.toFixed(2), MONEY, BLUE); put(FX, 'F' + r, +o.vda.toFixed(2), MONEY, BLUE);
    if (A.fonte === 'medida') put(FX, 'G' + r, F(`=IF(F${r}=0,0,E${r}/F${r})`, o.taxa), PCT); else put(FX, 'G' + r, +o.taxa.toFixed(5), PCT, BLUE).fill = YEL; put(FX, 'H' + r, F(`=G${r}*C${r}`, o.rec), MONEY0); });
  put(FX, 'A10', 'Total', null, BOLD);
  const tot = k => A.fx.reduce((a, o) => a + o[k], 0);
  [['B', 'contratos', MONEY0], ['C', 'saldo', MONEY], ['E', 'vpa', MONEY], ['F', 'vda', MONEY], ['H', 'rec', MONEY0]].forEach(([col, k, f]) => put(FX, col + '10', F(`=SUM(${col}5:${col}9)`, tot(k)), f, BOLD));
  put(FX, 'G10', A.fonte === 'medida' ? F('=IF(F10=0,0,E10/F10)', tot('vpa') / tot('vda')) : F('=IF(C10=0,0,H10/C10)', A.rate), PCT, BOLD);
  if (A.fonte !== 'medida') put(FX, 'A12', 'Taxa aplicada (coluna G) ' + A.fonteTaxa + '. As colunas E e F mostram o que foi medido nesta carteira. A taxa em amarelo pode ser editada.', null, { ...FONT, bold: true, color: { argb: 'FFC0392B' } });
  put(FX, 'A11', '% do valor de face'); put(FX, 'H11', F('=IF(C10=0,0,H10/C10)', A.R / A.face), PCT2, BOLD);
  put(FX, 'A13', 'Valores de B a F calculados a partir de ' + meta.arquivo + ' (score de regras médio dos títulos de cada contrato).', null, { ...FONT, italic: true, color: { argb: 'FF666666' } });
  [10, 11, 18, 14, 18, 18, 14, 18].forEach((w, i) => FX.getColumn(i + 1).width = w);

  // ---- Prazo
  title(PZ, 'Distribuição do valor pago após o 1º atraso, por mês', A.lagObservado ? 'Meses entre a 1ª parcela em atraso do contrato e cada parcela paga depois dela, ao valor da parcela.' : 'A carteira não mostra pagamentos depois do atraso: prazo de 12 meses assumido.');
  hdr(PZ, 3, ['Mês após o 1º atraso', 'R$ pagos', '% do valor', '% acumulado']);
  const n = A.lagRows.length, last = 3 + n;
  A.lagRows.forEach((x, i) => { const r = 4 + i; put(PZ, 'A' + r, x.mes); put(PZ, 'B' + r, +x.valor.toFixed(2), MONEY, BLUE);
    put(PZ, 'C' + r, F(`=B${r}/$B$${last + 1}`, x.peso), PCT); put(PZ, 'D' + r, F(`=SUM($C$4:C${r})`, x.acum), PCT); });
  put(PZ, 'A' + (last + 1), 'Total', null, BOLD); put(PZ, 'B' + (last + 1), F(`=SUM(B4:B${last})`, A.lagRows.reduce((a, x) => a + x.valor, 0)), MONEY, BOLD);
  put(PZ, 'A' + (last + 2), 'Prazo médio ponderado (meses)', null, BOLD); put(PZ, 'D' + (last + 2), F(`=SUMPRODUCT(A4:A${last},C4:C${last})`, A.prazo), '0.0', BOLD);
  [30, 16, 12, 14].forEach((w, i) => PZ.getColumn(i + 1).width = w);
  const PRZ = `Prazo!$D$${last + 2}`, LAGA = `Prazo!$A$4:$A$${last}`, LAGC = `Prazo!$C$4:$C$${last}`;

  // ---- Simulação
  title(S, 'Simulação de preço — ' + meta.nome, 'Azul = premissa editável. Verde = vem de outra aba. Os preços e a DRE se recalculam ao mudar uma premissa.');
  if (A.avisos && A.avisos.length) put(S, 'A3', 'Atenção: ' + A.avisos.join(' '), null, { ...FONT, bold: true, color: { argb: 'FFC0392B' } });
  hdr(S, 4, ['Premissa', 'Valor']);
  put(S, 'A5', 'Valor de face vencido (R$)'); put(S, 'B5', F("='Recuperação por faixa'!C10", A.face), MONEY, GREEN);
  put(S, 'A6', 'Recuperação estimada pelo score de regras (R$)'); put(S, 'B6', F("='Recuperação por faixa'!H10", A.R), MONEY, GREEN);
  put(S, 'A7', 'Impostos e agravos (% da recuperação)'); put(S, 'B7', P.imp, PCT2, BLUE).fill = YEL;
  put(S, 'A8', 'Custos operacionais (% da recuperação)'); put(S, 'B8', P.custos, PCT2, BLUE).fill = YEL;
  put(S, 'A9', 'IR e CSLL (% do LAIR)'); put(S, 'B9', P.ir, PCT2, BLUE).fill = YEL;
  put(S, 'A10', 'Prazo médio de recebimento (meses)'); put(S, 'B10', F('=' + PRZ, A.prazo), '0.0', GREEN);
  put(S, 'A11', 'Oferta em análise (R$)'); put(S, 'B11', P.of ? P.of.oferta : 0, MONEY, BLUE).fill = YEL;
  hdr(S, 13, ['DRE projetada', 'R$']);
  const lair = A.R * (1 - P.imp - P.custos);
  const dre = [['Recuperação estimada', '=B6', A.R], ['(−) Impostos e agravos', '=-B14*B7', -A.R * P.imp], ['(−) Custos operacionais', '=-B14*B8', -A.R * P.custos],
    ['Lucro antes do IR (LAIR)', '=SUM(B14:B16)', lair], ['(−) IR e CSLL', '=-MAX(0,B17)*B9', -Math.max(0, lair) * P.ir], ['Disponível para pagar a compra e gerar lucro', '=B17+B18', P.avail]];
  dre.forEach(([l, f, v], i) => { const r = 14 + i; put(S, 'A' + r, l, null, i === 3 || i === 5 ? BOLD : FONT); put(S, 'B' + r, F(f, v), MONEY0, i === 3 || i === 5 ? BOLD : FONT); });
  put(S, 'A20', 'Disponível em % da recuperação'); put(S, 'B20', F('=IF(B14=0,0,B19/B14)', P.k), PCT2);
  hdr(S, 22, ['Retorno esperado', 'Preço sem prazo (retorno sobre o valor pago)', 'Preço com prazo (retorno ao ano)', 'Preço sem prazo em % da face']);
  let r10row = 23;
  P.ret.forEach((x, i) => { const r = 23 + i; if (x.r === P.r10) r10row = r;
    put(S, 'A' + r, x.r, '0%', BLUE).fill = YEL; put(S, 'B' + r, F(`=$B$19/(1+A${r})`, x.sem), MONEY0);
    put(S, 'C' + r, F(`=$B$19*SUMPRODUCT(${LAGC},1/(1+A${r})^(${LAGA}/12))`, x.com), MONEY0); put(S, 'D' + r, F(`=IF($B$5=0,0,B${r}/$B$5)`, x.sem / A.face), PCT2); });
  let r = 23 + P.ret.length + 1;
  put(S, 'A' + r, `Sensibilidade ao prazo: preço para o retorno da linha ${r10row} ao ano`, null, BOLD); r++;
  hdr(S, r, ['Prazo médio (meses)', 'Preço (R$)', '% da face']); r++;
  P.sens.forEach((s, i) => { put(S, 'A' + r, i ? s.m : F('=B10', s.m), '0.0', i ? BLUE : GREEN); put(S, 'B' + r, F(`=$B$19/(1+$A$${r10row})^(A${r}/12)`, s.preco), MONEY0); put(S, 'C' + r, F(`=IF($B$5=0,0,B${r}/$B$5)`, s.preco / A.face), PCT2); r++; });
  r++; hdr(S, r, ['Oferta em análise', 'Valor']); r++;
  const of = P.of;
  put(S, 'A' + r, 'Resultado líquido ao preço da oferta (R$)'); put(S, 'B' + r, F('=IF(B11>0,B19-B11,0)', of ? of.resultado : 0), '#,##0;(#,##0);-'); r++;
  put(S, 'A' + r, 'Retorno sobre o valor pago'); put(S, 'B' + r, F('=IF(B11>0,B19/B11-1,0)', of ? of.retorno : 0), PCT); r++;
  put(S, 'A' + r, `Recuperação necessária para o retorno da linha ${r10row} (R$)`); put(S, 'B' + r, F(`=IF(AND(B11>0,B20>0),B11*(1+A${r10row})/B20,0)`, of ? of.recNec : 0), MONEY0); r += 2;
  if (c.M) {
    put(S, 'A' + r, `Comparação de modelos: preço para o retorno da linha ${r10row}`, null, BOLD); r++;
    hdr(S, r, ['Modelo', 'Recuperação (R$)', 'Prazo médio (meses)', 'Preço sem prazo (R$)', 'Preço com prazo (R$)', '% da face (sem prazo)']); S.getRow(r).getCell(5).font = HFONT; r++;
    c.S.forEach((sc, i) => {
      put(S, 'A' + r, sc.nome, null, i ? FONT : BOLD);
      if (i === 0) put(S, 'B' + r, F('=B6', sc.R), MONEY0, GREEN);
      else if (sc.nome.includes('cartão')) put(S, 'B' + r, F(`=Modelos!C${4 + c.M.horizon - 1}`, sc.R), MONEY0, GREEN);
      else put(S, 'B' + r, F(`=SUM('Títulos'!AB2:AB${A.T.length + 1})`, sc.R), MONEY0, GREEN);
      put(S, 'C' + r, isFinite(sc.prazo) ? (i === 0 ? F('=B10', sc.prazo) : +sc.prazo.toFixed(2)) : 'n/d', '0.0', i === 0 ? GREEN : FONT);
      put(S, 'D' + r, F(`=B${r}*$B$20/(1+$A$${r10row})`, sc.sem), MONEY0);
      put(S, 'E' + r, +sc.com.toFixed(2), MONEY0);
      put(S, 'F' + r, F(`=IF($B$5=0,0,D${r}/$B$5)`, sc.sem / A.face), PCT2); r++; });
    put(S, 'A' + r, 'Preço com prazo dos modelos: cartão pela curva do próprio modelo; veículos pelo perfil de prazo da carteira (valor calculado no app).', null, { ...FONT, italic: true, color: { argb: 'FF666666' } }); r += 2;
  }
  ['Notas',
    '• Recuperação: score de regras de 7 critérios, com taxa por faixa ' + A.fonteTaxa + ' (aba Recuperação por faixa).',
    '• Sem prazo, o retorno é sobre o valor pago no total. Com prazo, é uma taxa ao ano, descontada mês a mês pela aba Prazo.',
    '• O prazo mede só quem voltou a pagar na janela observada e conta do 1º atraso, não da data da compra: tende a ser otimista.',
    '• Quem quitou tudo saiu da base (a taxa tende a subestimar); pagar parcelas novas não garante pagar as antigas (tende a superestimar).',
    '• DRE: custos proporcionais à recuperação; custos fixos mínimos da cobrança não estão modelados.'].forEach((t, i) => put(S, 'A' + (r + i), t, null, i ? { ...FONT, color: { argb: 'FF444444' } } : BOLD));
  S.getColumn(1).width = 58; [2, 3, 4, 5, 6].forEach(i => S.getColumn(i).width = 22);

  // ---- Títulos
  const cols = [['Contrato', 10, '0'], ['Cliente', 10, '0'], ['Parcela', 8, '0'], ['Vencimento', 12, 'dd/mm/yyyy'], ['Valor (R$)', 12, MONEY], ['Dias de atraso', 10, '0'],
    ['Ramo', 30], ['UF cliente', 8], ['Cidade da loja', 18], ['Data da venda', 12, 'dd/mm/yyyy'], ['Total da compra (R$)', 13, MONEY], ['Qtd de parcelas', 9, '0'], ['Parcelas pagas', 9, '0'],
    ['Parcelas em aberto no contrato', 11, '0'], ['Renda (R$)', 12, MONEY], ['Idade na compra', 9, '0'],
    ['Faixa: atraso', 12], ['Faixa: histórico', 22], ['Faixa: em aberto', 10], ['Faixa: parcela ÷ renda', 14], ['Faixa: valor', 15], ['Faixa: ramo', 15], ['Faixa: idade', 12],
    ['Score do título', 9, '0.0'], ['Score do contrato', 9, '0.0'], ['Faixa do contrato', 8],
    ...(c.M ? [['Prob. de pagamento — modelo de veículos', 12, '0.0%'], ['Recuperação esperada — veículos (R$)', 13, MONEY], ['Prob. de quitar em 24 meses — modelo de cartão (contrato)', 14, '0.00%']] : [])];
  TT.columns = cols.map(([h, w, f]) => ({ header: h, width: w, style: f ? { numFmt: f, font: FONT } : { font: FONT } }));
  TT.getRow(1).eachCell(cl => { cl.font = HFONT; cl.fill = HF; cl.alignment = { wrapText: true, vertical: 'middle' }; }); TT.getRow(1).height = 42;
  const cmap = new Map(A.C.map(x => [x.id, x]));
  const rows = [];
  for (const t of A.T) { const ct = cmap.get(t.ctr);
    rows.push([t.ctr, t.cli, t.np, t.venc, t.valor, t.atraso, t.ramo, t.uf, t.loja, t.venda, isFinite(t.total) ? t.total : null, isFinite(ct.parc) ? ct.parc : null, ct.pagas, ct.n,
      isFinite(ct.renda) ? ct.renda : null, isFinite(ct.idade) ? Math.floor(ct.idade) : null, t.b.atraso, t.b.hist, t.b.aberto, t.b.comp, t.b.valor, t.b.ramo, t.b.idade || 'sem data',
      +t.score.toFixed(1), +ct.score.toFixed(1), ct.faixa, ...(c.M ? [t.pVeic, +(t.pVeic * t.valor).toFixed(2), ct.pCartao] : [])]); }
  rows.sort((a, b) => a[0] - b[0] || a[2] - b[2]);
  TT.addRows(rows);
  TT.autoFilter = { from: 'A1', to: { row: 1, column: cols.length } };

  // ---- Critérios do score
  if (MD) {
    title(MD, 'Modelos treinados aplicados à carteira (sem retreino)', 'Os dois modelos foram treinados nas bases de cartão e de veículos e são aplicados aqui como foram treinados.');
    hdr(MD, 3, ['Mês', '% dos contratos que quitam (acum.)', 'R$ recuperado (acum.)', 'R$ recuperado no mês']);
    c.M.cartao.curve.forEach((x, i) => { const rr = 4 + i; put(MD, 'A' + rr, x.mes); put(MD, 'B' + rr, x.pct, '0.000%', BLUE); put(MD, 'C' + rr, +x.valor.toFixed(2), MONEY0, BLUE);
      put(MD, 'D' + rr, F(i ? `=C${rr}-C${rr - 1}` : `=C${rr}`, x.valor - (i ? c.M.cartao.curve[i - 1].valor : 0)), MONEY0); });
    let q = 4 + c.M.horizon + 1;
    ['Modelo de cartão', `• Curva de sobrevivência: risco mensal de quitação em função do atraso e do saldo do contrato (log). Treino: ${fN(c.M.cartao.n)} contas de cartão; AUC ${fN(c.M.cartao.auc, 2)} em contas com 30+ dias e ${fN(c.M.cartao.aucOot, 2)} fora do período de treino.`,
      '• Aplicação: para cada contrato, o atraso avança 30 dias por mês e a probabilidade de quitar acumula mês a mês. Recuperação = Σ prob. acumulada × saldo do contrato.',
      '• Ressalva: treinado em contas com pouco atraso (90% das quitações saíram até 8 dias após o vencimento); em carteiras com atraso longo, tende a subestimar.',
      'Modelo de veículos', `• Gradient boosting com % pago, parcelas pagas e parcelas restantes do contrato. Treino: ${fN(c.M.veic.n)} contratos de veículos; AUC ${fN(c.M.veic.auc, 2)}.`,
      '• Aplicação: probabilidade de pagamento por título (aba Títulos). Recuperação = Σ probabilidade × valor do título. Não tem prazo próprio.',
      '• Ressalva: carteira de origem e prazos de financiamento diferentes do carnê; usar como referência, não como estimativa central.']
      .forEach((tx, i) => put(MD, 'A' + (q + i), tx, null, tx.startsWith('•') ? { ...FONT, color: { argb: 'FF444444' } } : BOLD));
    [8, 22, 20, 20].forEach((w, i) => MD.getColumn(i + 1).width = w);
  }
  title(CR, 'Score de regras: 7 critérios, 0 a 100 pontos', 'Pontos do critério = peso × fator da faixa. Score do contrato = média dos títulos.');
  hdr(CR, 4, ['Critério', 'Peso', 'Faixa', 'Fator', 'Pontos']);
  let rr = 5;
  for (const k in Engine.W) for (const [b, f] of Object.entries(Engine.F[k])) { put(CR, 'A' + rr, Engine.WLABEL[k]); put(CR, 'B' + rr, Engine.W[k]); put(CR, 'C' + rr, b); put(CR, 'D' + rr, f, '0.00', BLUE); put(CR, 'E' + rr, F(`=B${rr}*D${rr}`, Engine.W[k] * f), '0.0'); rr++; }
  [36, 8, 28, 8, 8].forEach((w, i) => CR.getColumn(i + 1).width = w);

  const buf = await wb.xlsx.writeBuffer();
  return new Blob([buf], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
}

/* ---------- 3. apresentação ---------- */
async function makePPTX(c) {
  await need('lib/pptxgen.bundle.js');
  const { A, P, E, meta } = c, k = E.kpi;
  const X = { navy: '13263D', blue: '2F6FB5', sun: 'F2A93B', teal: '3A8FA0', lime: '9DBE3B', muted: '556270', ink: '16222F', cream: 'F2EEE6', light: 'C9D3DD', dim: '9FB0C0', line: 'D5DCE3', alt: 'E9EEF3', bg: 'F5F3EE', deep: '1D3654', white: 'FFFFFF' };
  const pres = new PptxGenJS(); pres.layout = 'LAYOUT_WIDE';
  pres.theme = { headFontFace: 'Space Grotesk', bodyFontFace: 'Inter' };
  pres.author = 'Conjecto Analytics'; pres.company = 'Conjecto Analytics'; pres.title = 'Score de recuperação e precificação — ' + meta.nome;
  const L = 0.89, R = 12.44, W = R - L;
  const stripe = () => [{ rect: { x: 0, y: 7.417, w: 4.445, h: 0.083, fill: { color: X.teal }, line: { type: 'none' } } }, { rect: { x: 4.444, y: 7.417, w: 4.445, h: 0.083, fill: { color: X.lime }, line: { type: 'none' } } }, { rect: { x: 8.888, y: 7.417, w: 4.445, h: 0.083, fill: { color: X.blue }, line: { type: 'none' } } }];
  const ph = (name, o) => ({ placeholder: { options: Object.assign({ name, type: name === 'title' ? 'title' : 'body', margin: 0, align: 'left' }, o), text: '' } });
  const content = (title, bg, dark) => pres.defineSlideMaster({ title, background: { color: bg }, objects: [
    ph('kicker', { x: L, y: 0.8, w: W, h: 0.32, fontFace: 'Space Grotesk', fontSize: 14, bold: true, charSpacing: 3, color: dark ? X.sun : X.blue, valign: 'middle' }),
    ph('title', { x: L, y: 1.18, w: W, h: 0.8, fontFace: 'Space Grotesk', fontSize: 32, bold: true, color: dark ? X.cream : X.navy, valign: 'top' }),
    ph('fonte', { x: L, y: 6.72, w: dark ? W : 9.9, h: 0.36, fontSize: 11, color: dark ? X.dim : X.muted, valign: 'middle' }),
    ...(dark ? [] : [{ image: { x: 11.40, y: 6.73, w: 1.04, h: 0.35, data: ASSETS.cj } }]), ...stripe()] });
  content('CLARO', X.bg, false); content('ALTERNATIVO', X.alt, false); content('ESCURO', X.navy, true);
  pres.defineSlideMaster({ title: 'CAPA', background: { color: X.navy }, objects: [
    ph('kicker', { x: L, y: 1.75, w: 6.7, h: 0.35, fontFace: 'Space Grotesk', fontSize: 14, bold: true, charSpacing: 3, color: X.sun, valign: 'middle' }),
    ph('title', { x: L, y: 2.2, w: 6.95, h: 1.75, fontFace: 'Space Grotesk', fontSize: 42, bold: true, color: X.cream, valign: 'top' }),
    ph('body', { x: L, y: 4.25, w: 6.5, h: 1.1, fontSize: 19, color: X.light, valign: 'top' }),
    { rect: { x: 10.42, y: 6.44, w: 2.08, h: 0.67, fill: { color: X.white }, line: { type: 'none' }, rectRadius: 0.11 } },
    { image: { x: 10.56, y: 6.48, w: 1.8, h: 0.6, data: ASSETS.cj } }, ...stripe()] });
  const card = (s, x, y, w, h, fill) => s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x, y, w, h, rectRadius: 0.14, fill: { color: fill || X.white }, line: { type: 'none' } });
  const t = (s, text, o) => s.addText(text, Object.assign({ isTextBox: true, margin: 0, fontFace: 'Inter', fontSize: 14, color: X.muted, valign: 'top' }, o));
  const num = (s, v, o) => t(s, v, Object.assign({ fontFace: 'Space Grotesk', bold: true, fontSize: 40, color: X.blue, valign: 'middle', fit: 'shrink' }, o));
  const pill = (s, x, y, label, w) => { s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x, y, w, h: 0.36, rectRadius: 0.18, fill: { color: X.sun }, line: { type: 'none' } }); t(s, label, { x, y, w, h: 0.36, fontSize: 12, bold: true, color: X.navy, align: 'center', valign: 'middle' }); };
  const chart = o => Object.assign({ catAxisLabelColor: X.muted, valAxisLabelColor: X.muted, catAxisLabelFontFace: 'Inter', valAxisLabelFontFace: 'Inter', dataLabelFontFace: 'Inter', titleFontFace: 'Space Grotesk',
    catAxisLabelFontSize: 11, valAxisLabelFontSize: 10, dataLabelFontSize: 11, dataLabelColor: X.ink, valGridLine: { style: 'none' }, catGridLine: { style: 'none' }, showLegend: false,
    showValue: true, showTitle: true, titleColor: X.navy, titleFontSize: 14, valAxisHidden: true, catAxisLineShow: true, dataLabelPosition: 'outEnd', chartColors: [X.blue], barGapWidthPct: 50 }, o);
  const slide = (m, kicker, title, fonte) => { const s = pres.addSlide({ masterName: m }); s.addText(kicker, { placeholder: 'kicker' }); s.addText(title, { placeholder: 'title' }); if (fonte) s.addText(fonte, { placeholder: 'fonte' }); return s; };
  const H = (v, al) => ({ text: v, options: { bold: true, fontFace: 'Space Grotesk', color: X.cream, fill: { color: X.navy }, fontSize: 12, align: al || 'left' } });
  const D = (v, al, b) => ({ text: String(v), options: { fontSize: 12, color: X.ink, bold: !!b, align: al || 'left', fill: { color: X.white } } });
  const tbl = (s, rows, o) => s.addTable(rows, Object.assign({ border: { type: 'solid', pt: 1, color: X.line }, valign: 'middle', margin: [0, 0.1, 0, 0.1], fontFace: 'Inter' }, o));
  const p10 = P.ret.find(x => x.r === P.r10) || P.ret[0];
  const mil = v => v / 1000;

  let s = pres.addSlide({ masterName: 'CAPA' });
  s.addText(meta.nome.toUpperCase(), { placeholder: 'kicker' });
  s.addText([{ text: 'Score de recuperação', options: { breakLine: true } }, { text: 'e precificação', options: { color: X.sun } }], { placeholder: 'title' });
  s.addText(`Análise descritiva, score de regras e preço pela DRE, só com dados da carteira. Data-base ${fD(A.CUT)}.`, { placeholder: 'body' });
  s.addImage({ data: ASSETS.il, x: 8.28, y: 2.22, w: 3.89, h: 2.37, altText: 'Ilustração de dados e analytics' });

  s = slide('CLARO', 'RESUMO', A.semHistorico ? 'Sem histórico de pagamento, o preço não pode ser estimado' : `Oferta de até ${fM(p10.sem)} para retorno de ${fP(P.r10, 0)}`, `Preço = recuperação × ${fP(P.k)} ÷ (1 + retorno sobre o valor pago). DRE de referência: impostos ${fP(P.imp, 2)}, custos ${fP(P.custos, 2)}, IR/CSLL ${fP(P.ir, 2)} do LAIR.`);
  [[fM(A.face), 'valor de face vencido'], [fM(A.R), `recuperação estimada (${fP(A.R / A.face)} da face)`], [fM(p10.sem), `preço para ${fP(P.r10, 0)} de retorno`], [fN(A.prazo, 1) + ' meses', 'prazo médio de recebimento']].forEach(([v, l], i) => {
    const x = L + i * 2.92; card(s, x, 2.25, 2.72, 1.9, i === 2 ? X.navy : X.white);
    num(s, v, { x: x + 0.25, y: 2.4, w: 2.25, h: 0.8, fontSize: 30, color: i === 2 ? X.sun : X.blue }); t(s, l, { x: x + 0.25, y: 3.3, w: 2.25, h: 0.7, fontSize: 13, color: i === 2 ? X.light : X.muted }); });
  if (A.semHistorico) t(s, A.avisos[0] + ' Os modelos treinados em outras carteiras ficam só como referência.', { x: L, y: 4.55, w: W, h: 1.4, fontSize: 16, color: 'C0392B' }); else t(s, `O score de regras, aplicado só aos dados da carteira, estima recuperar ${fM(A.R)} de ${fM(A.face)}. Depois de impostos, custos e IR, sobram ${fM(P.avail)} para pagar a compra e gerar lucro.` + (P.of ? ` A ${fM(P.of.oferta)}, o resultado seria ${P.of.resultado < 0 ? 'prejuízo' : 'lucro'} de ${fM(Math.abs(P.of.resultado))}.` : ''), { x: L, y: 4.55, w: W, h: 1.2, fontSize: 18, color: X.ink });

  s = slide('CLARO', 'A CARTEIRA', `${fP(k.pct90, 0)} do saldo passou de 90 dias de atraso`, `${fN(k.titulos)} parcelas vencidas entre ${fD(k.vencMin)} e ${fD(k.vencMax)}.`);
  s.addChart(pres.charts.BAR, [{ name: 'Saldo', labels: E.aging.map(r => r.k + ' dias'), values: E.aging.map(r => +mil(r.v).toFixed(1)) }], chart({ x: L, y: 2.15, w: 7.4, h: 4.3, barDir: 'col', title: 'Saldo vencido por dias de atraso (R$ mil)', dataLabelFormatCode: '#,##0', chartColors: [X.lime, X.teal, X.blue, X.deep, X.sun, 'C0392B'] }));
  [[fN(k.contratos), `contratos de ${fN(k.clientes)} clientes`], [fN(k.atrasoMed) + ' dias', 'atraso mediano do contrato'], [fP(k.nuncaPagou, 0), 'dos contratos recentes nunca pagaram']].forEach(([v, l], i) => {
    const y = 2.15 + i * 1.47; card(s, 8.75, y, 3.69, 1.3); num(s, v, { x: 9.0, y: y + 0.12, w: 3.2, h: 0.6, fontSize: 28 }); t(s, l, { x: 9.0, y: y + 0.78, w: 3.2, h: 0.4, fontSize: 13 }); });

  s = slide('ALTERNATIVO', 'ONDE ESTÁ O SALDO', `${E.ramos[0].k.slice(0, 40)} concentra ${fP(E.ramos[0].v / A.face, 0)} do saldo`);
  const hb = (rows, x, ttl, col) => s.addChart(pres.charts.BAR, [{ name: 'Saldo', labels: rows.map(r => r.k.slice(0, 28)).reverse(), values: rows.map(r => +mil(r.v).toFixed(1)).reverse() }], chart({ x, y: 2.15, w: 5.6, h: 4.4, barDir: 'bar', title: ttl, dataLabelFormatCode: '#,##0', chartColors: [col], catAxisLabelFontSize: 10 }));
  hb(E.ramos, L, 'Saldo por ramo da loja (R$ mil)', X.blue); hb(E.ufs, L + 5.95, 'Saldo por UF do cliente (R$ mil)', X.teal);

  s = slide('CLARO', 'SCORE DE REGRAS', 'Sete critérios somam até 100 pontos por título', 'Score do contrato = média dos títulos. Faixas: A ≥ 60 · B 50–59 · C 40–49 · D 30–39 · E < 30.');
  const best = { atraso: 'até 30 dias', hist: '76–100% pago', aberto: '1 parcela', comp: 'até 5% da renda', valor: 'até R$ 100', ramo: 'até 20% de inadimplência inicial', idade: '55 anos ou mais' };
  const worst = { atraso: 'mais de 360 dias', hist: 'nunca pagou', aberto: '5 ou mais', comp: 'acima de 20%', valor: 'acima de R$ 500', ramo: 'acima de 40%', idade: 'menos de 35 anos' };
  tbl(s, [[H('Critério'), H('Peso', 'center'), H('Pontua mais'), H('Pontua menos')], ...Object.keys(Engine.W).map(kk => [D(Engine.WLABEL[kk], 'left', true), D(Engine.W[kk], 'center', true), D(best[kk]), D(worst[kk])])],
    { x: L, y: 2.15, w: W, colW: [3.9, 1.1, 3.3, 3.25], rowH: 0.48 });

  const fa = A.fx[0], ce = A.fx.slice(2), ceR = ce.reduce((a, o) => a + o.rec, 0) / Math.max(1, ce.reduce((a, o) => a + o.saldo, 0)), ratio = ceR > 0 ? fa.taxa / ceR : 0;
  s = slide('CLARO', 'RECUPERAÇÃO POR FAIXA', ratio > 1 ? `A faixa A paga ${fN(ratio, 1)} vezes mais que as faixas C a E` : 'Recuperação estimada por faixa do score', A.fonte === 'medida' ? 'Taxa = R$ pagos depois do 1º atraso do contrato ÷ R$ vencidos desde então, medida na própria carteira.' : 'Taxa ' + A.fonteTaxa + '; o score de regras ordena os contratos desta carteira.');
  s.addChart(pres.charts.BAR, [{ name: 'Taxa', labels: A.fx.map(o => 'Faixa ' + o.faixa), values: A.fx.map(o => +o.taxa.toFixed(4)) }], chart({ x: L, y: 2.15, w: 5.2, h: 4.3, barDir: 'col', title: 'Taxa de pagamento em atraso', dataLabelFormatCode: '0.0%', chartColors: [X.blue, X.teal, X.lime, X.sun, 'C0392B'] }));
  tbl(s, [[H('Faixa'), H('Saldo', 'right'), H('Taxa', 'right'), H('Recuperação', 'right')], ...A.fx.map(o => [D(o.faixa, 'left', true), D(fM(o.saldo), 'right'), D(fP(o.taxa), 'right'), D(fM(o.rec), 'right', true)]),
    [D('Total', 'left', true), D(fM(A.face), 'right', true), D(fP(A.rate), 'right', true), D(fM(A.R), 'right', true)]], { x: 6.5, y: 2.3, w: 5.94, colW: [1.2, 1.6, 1.3, 1.84], rowH: 0.5 });

  if (c.M) {
    s = slide('CLARO', 'COMPARAÇÃO DE MODELOS', `A recuperação estimada vai de ${fM(Math.min(...c.S.map(x => x.R)))} a ${fM(Math.max(...c.S.map(x => x.R)))}`, `Cartão: AUC ${fN(c.M.cartao.auc, 2)} (30+ dias), treinado em atrasos curtos. Veículos: AUC ${fN(c.M.veic.auc, 2)}, outra carteira. Aplicados sem retreino.`);
    s.addChart(pres.charts.BAR, [{ name: 'Recuperação', labels: c.S.map(x => x.nome), values: c.S.map(x => +mil(x.R).toFixed(1)) }], chart({ x: L, y: 2.15, w: 5.2, h: 4.3, barDir: 'col', title: 'Recuperação estimada (R$ mil)', dataLabelFormatCode: '#,##0.0', chartColors: [X.blue, X.teal, X.sun] }));
    tbl(s, [[H('Modelo'), H('Recupera', 'right'), H('% face', 'right'), H('Prazo', 'right'), H(`Preço ${fP(P.r10, 0)}`, 'right')],
      ...c.S.map((x, i) => [D(x.nome, 'left', true), D(fM(x.R), 'right'), D(fP(x.R / A.face, 2), 'right'), D(isFinite(x.prazo) ? fN(x.prazo, 1) + ' m' : 'n/d', 'right'), D(fM(x.sem), 'right', true)])],
      { x: 6.5, y: 2.3, w: 5.94, colW: [1.85, 1.1, 0.85, 0.75, 1.39], rowH: 0.62 });
    const ord = [...c.S].sort((a, b) => a.R - b.R);
    t(s, `A menor estimativa vem do ${ord[0].nome.toLowerCase()} e a maior do ${ord[ord.length - 1].nome.toLowerCase()}. O preço sugerido usa o score de regras${A.fonte === 'medida' ? ', a única estimativa medida na própria carteira' : ' com taxas ' + A.fonteTaxa.replace('de referência: ', 'de referência (') + ')'}.`, { x: 6.5, y: 4.95, w: 5.94, h: 1.2, fontSize: 14, color: X.ink });
  }
  s = slide('ALTERNATIVO', 'PRAZO DE RECEBIMENTO', `Quem volta a pagar leva em média ${fN(A.prazo, 1)} meses`, 'Meses entre a 1ª parcela em atraso do contrato e cada parcela paga depois dela, ponderado pelo valor.');
  const lr = A.lagRows.slice(0, 12);
  s.addChart(pres.charts.BAR, [{ name: 'Peso', labels: lr.map(x => x.mes + 'º mês'), values: lr.map(x => +x.peso.toFixed(4)) }], chart({ x: L, y: 2.15, w: 7.6, h: 4.3, barDir: 'col', title: '% do valor pago, por mês após o 1º atraso', dataLabelFormatCode: '0%', chartColors: [X.sun] }));
  const m3 = (A.lagRows.find(x => x.mes >= 3) || A.lagRows[A.lagRows.length - 1]).acum;
  [[fN(A.prazo, 1) + ' meses', 'prazo médio ponderado'], [fP(m3, 0), 'do valor pago até o 3º mês'], ['Otimista', 'mede só quem voltou a pagar e conta do 1º atraso, não da compra']].forEach(([v, l], i) => {
    const y = 2.15 + i * 1.47; card(s, 8.85, y, 3.59, 1.3, i === 2 ? X.navy : X.white); num(s, v, { x: 9.1, y: y + 0.12, w: 3.1, h: 0.6, fontSize: 26, color: i === 2 ? X.sun : X.blue }); t(s, l, { x: 9.1, y: y + 0.75, w: 3.1, h: 0.5, fontSize: 12, color: i === 2 ? X.light : X.muted }); });

  s = slide('CLARO', 'PRECIFICAÇÃO PELA DRE', `Sobram ${fP(P.k)} da recuperação para comprar e lucrar`, 'Sem prazo: retorno sobre o valor pago. Com prazo: retorno ao ano, descontado mês a mês pelo perfil de recebimento.');
  const lair = A.R * (1 - P.imp - P.custos);
  tbl(s, [[H('DRE projetada'), H('R$', 'right')], [D('Recuperação estimada'), D(fR(A.R), 'right')], [D('(−) Impostos e agravos'), D(fR(-A.R * P.imp), 'right')], [D('(−) Custos operacionais'), D(fR(-A.R * P.custos), 'right')],
    [D('LAIR', 'left', true), D(fR(lair), 'right', true)], [D('(−) IR e CSLL'), D(fR(-Math.max(0, lair) * P.ir), 'right')], [D('Disponível para compra e lucro', 'left', true), D(fR(P.avail), 'right', true)]], { x: L, y: 2.2, w: 5.4, colW: [3.5, 1.9], rowH: 0.52 });
  tbl(s, [[H('Retorno'), H('Sem prazo', 'right'), H(`Prazo de ${fN(A.prazo, 1)} meses`, 'right'), H('% da face', 'right')], ...P.ret.map(x => [D(fP(x.r, 0), 'left', true), D(fM(x.sem), 'right', x.r === P.r10), D(fM(x.com), 'right'), D(fP(x.sem / A.face, 2), 'right')])],
    { x: 6.65, y: 2.2, w: 5.79, colW: [1.2, 1.5, 1.85, 1.24], rowH: 0.52 });

  s = slide('ESCURO', 'SENSIBILIDADE', `Com prazo de 24 meses, o preço cai para ${fM(P.sens[P.sens.length - 1].preco)}`, `Preço para retorno de ${fP(P.r10, 0)} ao ano conforme o prazo médio de recebimento.`);
  P.sens.forEach((x, i) => { const xx = L + i * 2.92; card(s, xx, 2.25, 2.72, 2.0, i === 0 ? X.deep : X.white);
    pill(s, xx + 0.25, 2.45, (i ? fN(x.m, 0) : fN(x.m, 1)) + ' meses', 1.6); num(s, fM(x.preco), { x: xx + 0.25, y: 3.0, w: 2.3, h: 0.7, fontSize: 26, color: i === 0 ? X.sun : X.blue });
    t(s, i ? fP(x.preco / A.face, 2) + ' da face' : 'prazo observado', { x: xx + 0.25, y: 3.75, w: 2.3, h: 0.4, fontSize: 12, color: i === 0 ? X.light : X.muted }); });
  if (P.of) t(s, `Oferta em análise de ${fM(P.of.oferta)}: resultado de ${P.of.resultado < 0 ? '−' : ''}${fM(Math.abs(P.of.resultado))}. Para ${fP(P.r10, 0)} de retorno seria preciso recuperar ${fM(P.of.recNec)} (${fP(P.of.recNec / A.face)} da face).`, { x: L, y: 4.7, w: W, h: 1.0, fontSize: 18, color: X.cream });

  if (c.T && !A.semHistorico) {
    const T = c.T, pbt = m => m == null ? '' : isNaN(m) ? 'não volta' : m + 'º mês';
    s = slide('ALTERNATIVO', 'TEMPO DE RECUPERAÇÃO', isNaN(T.pb[0]) ? `Metade da recuperação chega em ${T.t50} meses` : `Ao preço sugerido, o valor pago volta no ${T.pb[0]}º mês`, 'Disponível = recuperação acumulada × ' + fP(P.k) + ' (após impostos, custos e IR), pelo perfil de recebimento observado na carteira. Sem desconto no tempo.');
    const ser = [{ name: 'Disponível acumulado', labels: T.rows.map(x => x.mes + 'º'), values: T.rows.map(x => +mil(x.disp).toFixed(1)) },
      { name: 'Preço sugerido', labels: T.rows.map(x => x.mes + 'º'), values: T.rows.map(() => +mil(p10.sem).toFixed(1)) }];
    if (P.of) ser.push({ name: 'Preço em definição', labels: T.rows.map(x => x.mes + 'º'), values: T.rows.map(() => +mil(P.of.oferta).toFixed(1)) });
    s.addChart(pres.charts.LINE, ser, chart({ x: L, y: 2.15, w: 7.6, h: 4.3, title: 'R$ mil por mês após o início da cobrança', showValue: false, valAxisHidden: false, valAxisLabelFormatCode: '#,##0',
      valGridLine: { color: X.line, size: 0.5 }, showLegend: true, legendPos: 'b', legendFontFace: 'Inter', legendFontSize: 11, legendColor: X.muted, chartColors: [X.blue, X.sun, 'C0392B'], lineSize: 2, lineDataSymbol: 'none' }));
    const cards = [[T.t50 + (T.t50 > 1 ? ' meses' : ' mês'), 'para receber 50% da recuperação'], [T.t90 + ' meses', 'para receber 90%'], [pbt(T.pb[0]), `volta do valor pago ao preço sugerido (${fM(p10.sem)})`]];
    if (P.of) cards.push([pbt(T.pb[1]), `volta do valor pago a ${fM(P.of.oferta)}`]);
    const ch = P.of ? 1.0 : 1.35;
    cards.forEach(([v, l], i) => { const y = 2.15 + i * (ch + 0.12); const dark = i >= 2 && /não/.test(v);
      card(s, 8.85, y, 3.59, ch, dark ? X.navy : X.white); num(s, v, { x: 9.1, y: y + 0.08, w: 3.1, h: ch * 0.48, fontSize: 24, color: dark ? X.sun : X.blue });
      t(s, l, { x: 9.1, y: y + ch * 0.55, w: 3.1, h: ch * 0.4, fontSize: 12, color: dark ? X.light : X.muted }); });
  }
  s = slide('CLARO', 'RESSALVAS E PRÓXIMOS PASSOS', 'O preço depende de uma taxa de janela curta');
  [['Quem quitou saiu da base', 'Contratos quitados não aparecem: a taxa tende a subestimar.'], ['Parcela nova não é dívida antiga', 'Pagar parcelas novas não garante pagar as antigas: tende a superestimar.'], ['Pesos por julgamento', 'O score não foi calibrado com desfecho observado; a ordem das faixas é o que importa.'], ['Prazo otimista', 'Conta do 1º atraso, não da compra, e só de quem voltou a pagar.']]
    .forEach(([h, p], i) => { const x = L + (i % 2) * 3.2, y = 2.2 + Math.floor(i / 2) * 2.15; card(s, x, y, 3.0, 1.95); t(s, h, { x: x + 0.22, y: y + 0.2, w: 2.6, h: 0.45, fontFace: 'Space Grotesk', bold: true, fontSize: 15, color: X.navy }); t(s, p, { x: x + 0.22, y: y + 0.7, w: 2.6, h: 1.1, fontSize: 12 }); });
  [`Ofertar até ${fM(p10.sem)} ou atrelar o preço à recuperação.`, 'Pedir ao vendedor o histórico de pagamentos com data.', `Cobrar primeiro a faixa A (taxa de ${fP(fa.taxa)}).`, 'Recalibrar as taxas após 3 meses de cobrança.'].forEach((p, i) => {
    const y = 2.2 + i * 1.05; num(s, String(i + 1).padStart(2, '0'), { x: 7.55, y, w: 0.7, h: 0.6, fontSize: 26, color: X.sun, valign: 'top' }); t(s, p, { x: 8.35, y: y + 0.05, w: 4.1, h: 0.85, fontSize: 15, color: X.ink }); });
  const raw = await pres.write({ outputType: 'arraybuffer' });
  // remove as entradas de pasta do ZIP, que atrapalham a abertura em serviços de nuvem
  const zin = await JSZip.loadAsync(raw), zout = new JSZip();
  for (const [name, f] of Object.entries(zin.files)) if (!f.dir) zout.file(name, await f.async('uint8array'), { createFolders: false });
  return await zout.generateAsync({ type: 'blob', compression: 'DEFLATE', mimeType: 'application/vnd.openxmlformats-officedocument.presentationml.presentation' });
}


/* ---------- 5. DRE da aquisição (modelo de referência) ---------- */
const DRE_REF = [['(+)', '010', 'Carteira - Estimativa de recebimentos', 1, 'base'], ['(-)', '020.01', 'Impostos previstos faturados', .0365, 'imp'], ['(-)', '020.02', 'Outros impostos', 0, 'imp'],
  ['(-)', '040.03.01.01', 'Salários', .2516, 'pes'], ['(-)', '040.03.01.02', 'Férias', .0212, 'pes'], ['(-)', '040.03.01.03', 'Impostos (pessoal)', .2134, 'pes'], ['(-)', '040.03.01.18', 'Outros custos com pessoal', 0, 'pes'],
  ['(-)', '040.03.02.03', 'Aluguéis de bens imóveis', .0283, 'out'], ['(-)', '040.03.02.04', 'Aluguéis de bens móveis', .0065, 'out'], ['(-)', '040.03.02.05', 'Taxa de condomínio', .0012, 'out'],
  ['(-)', '040.03.02.10', 'Manutenção de informática e telefonia', .0099, 'out'], ['(-)', '040.03.02.11', 'Depreciação e amortização', .0058, 'out'], ['(-)', '040.03.02.15', 'Energia', .0109, 'out'],
  ['(-)', '040.03.02.16', 'Serviços de comunicação', .0582, 'out'], ['(-)', '040.03.02.17', 'Correios e postagens', .0014, 'out'], ['(-)', '040.03.02.19', 'Diligências', .0039, 'out'],
  ['(-)', '040.03.02.24', 'SMS', .0492, 'out'], ['(-)', '040.03.02.33', 'Serviços de assessorias', .0035, 'out'], ['(-)', '040.03.03', 'Outros custos', .1794, 'oc']];
async function makeDRE(c) {
  await need('lib/exceljs.min.js');
  const { A, P, meta } = c;
  const wb = new ExcelJS.Workbook(); wb.creator = 'Conjecto Analytics'; wb.created = new Date(); wb.calcProperties = { fullCalcOnLoad: true };
  const FONT = { name: 'Arial', size: 10 }, BLUE = { ...FONT, color: { argb: 'FF0000FF' } }, GREEN = { ...FONT, color: { argb: 'FF008000' } }, BOLD = { ...FONT, bold: true }, ITAL = { ...FONT, italic: true, color: { argb: 'FF666666' } };
  const HF = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF13263D' } }, HFONT = { ...FONT, bold: true, color: { argb: 'FFFFFFFF' } }, YEL = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFFFFF00' } };
  const SUB = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFE9EEF3' } };
  const M = '#,##0.00;(#,##0.00);-', M0 = '#,##0;(#,##0);-', PC = '0.00%', PC1 = '0.0%';
  const put = (ws, a, v, f, font, fill) => { const x = ws.getCell(a); x.value = v; if (f) x.numFmt = f; x.font = font || FONT; if (fill) x.fill = fill; return x; };
  const F = (f, r) => ({ formula: f.replace(/^=/, ''), result: r });
  const hdr = (ws, row, cells) => cells.forEach(([col, v]) => { const x = ws.getCell(col + row); x.value = v; x.font = HFONT; x.fill = HF; x.alignment = { wrapText: true, vertical: 'middle' }; });
  const D = wb.addWorksheet('DRE', { views: [{ state: 'frozen', ySplit: 11, xSplit: 3 }] });
  const R = wb.addWorksheet('DRE Referência');
  // ---- percentuais da referência, ajustados às premissas do app
  const sc = P.custos / 0.8444;
  const pct = DRE_REF.map(([s, conta, desc, p, g]) => g === 'base' ? 1 : conta === '020.01' ? P.imp : g === 'imp' ? 0 : p * sc);
  put(R, 'A1', 'DRE de referência — estrutura percentual sobre a recuperação', null, { name: 'Arial', size: 13, bold: true });
  put(R, 'A2', `Fonte: DRE_AR_Preenchido_20251217 (Mendes e Cunha Sociedade de Advogados). Custos ajustados às premissas da aplicação: impostos ${fP(P.imp, 2)}, custos operacionais ${fP(P.custos, 2)}, IR/CSLL ${fP(P.ir, 2)} do LAIR.`, null, ITAL);
  hdr(R, 4, [['A', 'Sinal'], ['B', 'Conta'], ['C', 'Descrição'], ['D', '% da recuperação']]);
  DRE_REF.forEach(([s, conta, desc], i) => { const r = 5 + i; put(R, 'A' + r, s); put(R, 'B' + r, conta); put(R, 'C' + r, desc); put(R, 'D' + r, pct[i], '0.00%', BLUE); });
  const irRow = 5 + DRE_REF.length;
  put(R, 'B' + irRow, 'IR/CSLL'); put(R, 'C' + irRow, 'Alíquota de IR e CSLL sobre o LAIR'); put(R, 'D' + irRow, P.ir, '0.00%', BLUE);
  [8, 14, 40, 16].forEach((w, i) => R.getColumn(i + 1).width = w);
  const ref = i => `'DRE Referência'!$D$${5 + i}`;
  // ---- premissas
  const p10 = P.ret.find(x => x.r === P.r10) || P.ret[0];
  const priceS = +p10.sem.toFixed(2), priceD = P.of ? P.of.oferta : 0;
  put(D, 'A1', 'DRE projetada — aquisição da carteira ' + meta.nome, null, { name: 'Arial', size: 13, bold: true });
  put(D, 'A2', 'Mesma estrutura da DRE de referência, aplicada à recuperação projetada pelo score de regras e aos preços de aquisição. Azul = premissa editável; verde = valor coletado do modelo.', null, ITAL);
  if (A.avisos && A.avisos.length) put(D, 'A3', 'Atenção: ' + A.avisos.join(' '), null, { ...FONT, bold: true, color: { argb: 'FFC0392B' } });
  hdr(D, 4, [['A', 'Premissas'], ['B', ''], ['C', ''], ['D', 'Valor'], ['E', `Recuperação mínima para o retorno-alvo (R$)`]]);
  D.getRow(4).height = 30;
  put(D, 'A5', 'Valor de face da carteira (R$)'); put(D, 'D5', +A.face.toFixed(2), M, GREEN);
  put(D, 'A6', 'Preço de aquisição sugerido (R$)'); put(D, 'D6', priceS, M, GREEN);
  put(D, 'A7', 'Preço de aquisição em definição (R$)'); put(D, 'D7', priceD || null, M, BLUE, YEL);
  put(D, 'A8', 'Retorno-alvo sobre o valor pago'); put(D, 'D8', P.r10, PC1, BLUE, YEL);
  put(D, 'G6', '← preço para o retorno-alvo pelo score de regras, calculado na aplicação', null, ITAL);
  put(D, 'G7', '← digite o preço que está sendo negociado', null, ITAL);
  // ---- cabeçalho do cenário
  put(D, 'A10', 'Cenário de recuperação', null, BOLD);
  hdr(D, 11, [['A', 'Sinal'], ['B', 'Conta'], ['C', 'Descrição'], ['D', '% da recuperação'], ['E', 'Ao preço sugerido (D6)'], ['F', 'Ao preço em definição (D7)']]);
  D.getRow(11).height = 30;
  put(D, 'C12', 'Recuperação projetada — score de regras (R$)', null, BOLD); put(D, 'E12', +A.R.toFixed(2), M, GREEN); put(D, 'F12', F('=E12', A.R), M);
  put(D, 'G12', '← valor coletado do modelo (aplicação)', null, ITAL);
  put(D, 'C13', '% do valor de face'); put(D, 'E13', F('=IF($D$5=0,0,E12/$D$5)', A.R / A.face), PC); put(D, 'F13', F('=IF($D$5=0,0,F12/$D$5)', A.R / A.face), PC);
  // ---- linhas da DRE
  let r = 15; const row = {};
  const line = (sig, conta, desc, dF, eF, val, bold, fill) => {
    put(D, 'A' + r, sig, null, bold ? BOLD : FONT, fill); put(D, 'B' + r, conta, null, bold ? BOLD : FONT, fill); put(D, 'C' + r, desc, null, bold ? BOLD : FONT, fill);
    if (dF != null) put(D, 'D' + r, typeof dF === 'string' ? F(dF, val.d) : dF, PC, bold ? BOLD : FONT, fill); else put(D, 'D' + r, null, null, FONT, fill);
    ['E', 'F'].forEach((col, j) => put(D, col + r, F(eF(col), val[col]), M0, bold ? BOLD : FONT, fill));
    row[conta] = r; return r++;
  };
  const Rv = A.R, val = (p, eE, eF) => ({ d: p, E: eE, F: eF === undefined ? eE : eF });
  line('(+)', '010', DRE_REF[0][2], `=${ref(0)}`, col => `=${col}$12`, val(1, Rv), true);
  const i1 = line('(-)', '020.01', DRE_REF[1][2], `=${ref(1)}`, col => `=$D${r}*${col}$${row['010']}`, val(pct[1], pct[1] * Rv));
  const i2 = line('(-)', '020.02', DRE_REF[2][2], `=${ref(2)}`, col => `=$D${r}*${col}$${row['010']}`, val(0, 0));
  const ag = line('(-)', '020', 'Agravos financeiros s/ recuperação', `=D${i1}+D${i2}`, col => `=${col}${i1}+${col}${i2}`, val(pct[1], pct[1] * Rv), true, SUB);
  const base = line('(=)', '030', 'Base recuperável com dedução de agravos', `=D${row['010']}-D${ag}`, col => `=${col}${row['010']}-${col}${ag}`, val(1 - pct[1], (1 - pct[1]) * Rv), true, SUB);
  const grp = (g, from) => { const rows = []; DRE_REF.forEach((d, i) => { if (d[4] === g) rows.push(line(d[0], d[1], d[2], `=${ref(i)}`, col => `=$D${r}*${col}$${row['010']}`, val(pct[i], pct[i] * Rv))); }); return rows; };
  const sumP = g => DRE_REF.reduce((a, d, i) => a + (d[4] === g ? pct[i] : 0), 0);
  const pes = grp('pes'); const pesT = line('(=)', '040.03.01', 'Custos operacionais com pessoal', `=SUM(D${pes[0]}:D${pes[pes.length - 1]})`, col => `=SUM(${col}${pes[0]}:${col}${pes[pes.length - 1]})`, val(sumP('pes'), sumP('pes') * Rv), true, SUB);
  const out = grp('out'); const outT = line('(=)', '040.03.02', 'Outros custos operacionais', `=SUM(D${out[0]}:D${out[out.length - 1]})`, col => `=SUM(${col}${out[0]}:${col}${out[out.length - 1]})`, val(sumP('out'), sumP('out') * Rv), true, SUB);
  const oc = grp('oc')[0];
  const cust = line('(-)', '040', 'Custos operacionais com base recuperável', `=D${pesT}+D${outT}+D${oc}`, col => `=${col}${pesT}+${col}${outT}+${col}${oc}`, val(P.custos, P.custos * Rv), true, SUB);
  const lairP = 1 - P.imp - P.custos, lair = lairP * Rv;
  const l60 = line('(=)', '060', 'LAIR antes da aquisição (030 − 040)', `=D${base}-D${cust}`, col => `=${col}${base}-${col}${cust}`, val(lairP, lair), true, SUB);
  const l65 = line('(-)', '065', 'Custo de aquisição da carteira (preço pago)', null, col => col === 'E' ? '=$D$6' : '=$D$7', val(null, priceS, priceD));
  put(D, 'G' + l65, '← preço coletado da premissa (D6 e D7)', null, ITAL);
  const l70 = line('(=)', '070', 'Resultado antes de IR e CSLL (060 − 065)', null, col => `=${col}${l60}-${col}${l65}`, val(null, lair - priceS, lair - priceD), true, SUB);
  const irv = Math.max(0, lair) * P.ir;
  const l80 = line('(-)', '080', `IR e CSLL (${fP(P.ir, 2)} do LAIR, como na referência)`, `=D${l60}*'DRE Referência'!$D$${irRow}`, col => `=MAX(0,${col}${l60})*'DRE Referência'!$D$${irRow}`, val(lairP * P.ir, irv));
  const l90 = line('(=)', '090', 'Lucro líquido da operação (070 − 080)', null, col => `=${col}${l70}-${col}${l80}`, val(null, lair - priceS - irv, lair - priceD - irv), true, SUB);
  // ---- recuperação mínima (coluna E das premissas)
  const kF = `($D$${l60}-$D$${l80})`, k = lairP * (1 - P.ir);
  put(D, 'E6', F(`=IF(${kF}<=0,0,$D$6*(1+$D$8)/${kF})`, priceS * (1 + P.r10) / k), M, BOLD);
  put(D, 'E7', F(`=IF(OR($D$7=0,${kF}<=0),0,$D$7*(1+$D$8)/${kF})`, priceD ? priceD * (1 + P.r10) / k : 0), M, BOLD);
  put(D, 'E5', F(`=IF($D$5=0,0,E6/$D$5)`, priceS * (1 + P.r10) / k / A.face), PC, ITAL); put(D, 'F5', '← mínima ao preço sugerido, em % da face', null, ITAL);
  // ---- indicadores
  r += 1; put(D, 'C' + r, 'Indicadores', null, BOLD); hdr(D, r, [['D', ''], ['E', 'Ao preço sugerido'], ['F', 'Ao preço em definição']]); r++;
  const ind = (label, eF, vE, vF, f) => { put(D, 'C' + r, label); put(D, 'E' + r, F(eF('E', '$D$6'), vE), f); put(D, 'F' + r, F(eF('F', '$D$7'), vF), f); r++; };
  const lucE = lair - priceS - irv, lucF = lair - priceD - irv;
  ind('Rentabilidade sobre o valor pago', (col, pr) => `=IF(${pr}=0,0,${col}${l90}/${pr})`, priceS ? lucE / priceS : 0, priceD ? lucF / priceD : 0, PC1);
  ind('Margem líquida sobre a recuperação', col => `=IF(${col}${row['010']}=0,0,${col}${l90}/${col}${row['010']})`, lucE / Rv, lucF / Rv, PC1);
  ind('Preço que zera o lucro (R$)', col => `=${col}${l60}-${col}${l80}`, lair - irv, lair - irv, M0);
  ind('Preço máximo para o retorno-alvo (R$)', col => `=(${col}${l60}-${col}${l80})/(1+$D$8)`, (lair - irv) / (1 + P.r10), (lair - irv) / (1 + P.r10), M0);
  ind('Recuperação mínima para o retorno-alvo (R$)', (col, pr) => `=IF(${kF}<=0,0,${pr}*(1+$D$8)/${kF})`, priceS * (1 + P.r10) / k, priceD * (1 + P.r10) / k, M0);
  // ---- tempo estimado de recuperação
  if (c.T) {
    const T = c.T, n = T.rows.length;
    r += 1; put(D, 'C' + r, 'Tempo estimado de recuperação (perfil de recebimento observado na carteira)', null, BOLD); r++;
    const sumRow = r; r += 5;
    r += 1; hdr(D, r, [['B', 'Mês'], ['C', 'Recebimento acumulado (R$)'], ['D', '% acumulado da recuperação'], ['E', 'Saldo do investimento — preço sugerido (R$)'], ['F', 'Saldo do investimento — preço em definição (R$)']]); D.getRow(r).height = 42; r++;
    const t0 = r, t1 = r + n - 1, kE = lair - irv;
    T.rows.forEach(x => {
      put(D, 'B' + r, x.mes); put(D, 'D' + r, +x.acum.toFixed(6), PC1, GREEN);
      put(D, 'C' + r, F(`=$E$12*D${r}`, x.rec), M0);
      put(D, 'E' + r, F(`=D${r}*($E$${l60}-$E$${l80})-$D$6`, x.acum * kE - priceS), M0);
      put(D, 'F' + r, F(`=D${r}*($F$${l60}-$F$${l80})-N($D$7)`, x.acum * kE - priceD), M0); r++; });
    const pb = m => m == null ? '—' : isNaN(m) ? 'não volta no horizonte' : m;
    const rowsS = [
      ['Prazo médio de recebimento (meses)', +T.prazo.toFixed(2), '0.0'],
      ['Meses para receber 50% da recuperação', F(`=INDEX(B${t0}:B${t1},MIN(${n},COUNTIF(D${t0}:D${t1},"<0.5")+1))`, T.t50), '0'],
      ['Meses para receber 90% da recuperação', F(`=INDEX(B${t0}:B${t1},MIN(${n},COUNTIF(D${t0}:D${t1},"<0.9")+1))`, T.t90), '0'],
      ['Mês em que o valor pago volta — preço sugerido', F(`=IF(E${t1}<0,"não volta no horizonte",INDEX(B${t0}:B${t1},COUNTIF(E${t0}:E${t1},"<0")+1))`, pb(T.pb[0])), '0'],
      ['Mês em que o valor pago volta — preço em definição', F(`=IF(N($D$7)=0,"—",IF(F${t1}<0,"não volta no horizonte",INDEX(B${t0}:B${t1},COUNTIF(F${t0}:F${t1},"<0")+1)))`, pb(T.pb[1])), '0']];
    rowsS.forEach(([l, v, f], i) => { put(D, 'C' + (sumRow + i), l); put(D, 'E' + (sumRow + i), v, f, i ? BOLD : GREEN); });
    put(D, 'C' + r, 'Saldo do investimento = disponível acumulado (recuperação × % após custos e IR) − preço pago. Sem desconto no tempo. O prazo mede quem voltou a pagar e conta do 1º atraso: tende a ser otimista.', null, ITAL); r += 2;
  }
  // ---- intervalo por margem
  r += 1; put(D, 'C' + r, 'Intervalo sugerido para compra — margem líquida sobre o valor recuperado', null, BOLD); r++;
  hdr(D, r, [['C', 'Margem líquida-alvo s/ recuperação'], ['D', 'Margem (editável)'], ['E', 'Preço de compra (R$)']]); r++;
  const ir0 = r;
  [['Teto do intervalo', .05], ['Meio do intervalo', .08], ['Piso do intervalo', .10]].forEach(([lb, m]) => { put(D, 'C' + r, lb); put(D, 'D' + r, m, PC1, BLUE, YEL);
    put(D, 'E' + r, F(`=MAX(0,E${l60}-E${l80}-D${r}*E${row['010']})`, Math.max(0, lair - irv - m * Rv)), M0, BOLD); r++; });
  put(D, 'C' + r, 'Teto em % do valor de face'); put(D, 'E' + r, F(`=IF($D$5=0,0,E${ir0}/$D$5)`, Math.max(0, lair - irv - .05 * Rv) / A.face), PC); r++;
  put(D, 'C' + r, 'Preço = (LAIR − IR/CSLL) − margem × recuperação.', null, ITAL); r += 2;
  // ---- outras estimativas e notas
  if (c.S && c.S.length > 1) {
    put(D, 'C' + r, 'Outras estimativas de recuperação (para trocar em E12, se quiser)', null, BOLD); r++;
    hdr(D, r, [['C', 'Modelo'], ['D', '% da face'], ['E', 'Recuperação (R$)']]); r++;
    c.S.forEach(s => { put(D, 'C' + r, s.nome); put(D, 'D' + r, s.R / A.face, PC); put(D, 'E' + r, +s.R.toFixed(2), M0, GREEN); r++; }); r++;
  }
  ['Notas', '• Recuperação: score de regras desta carteira com taxa de recuperação por faixa ' + A.fonteTaxa + '.',
    `• Preço sugerido: preço para ${fP(P.r10, 0)} de retorno sobre o valor pago, sem desconto do prazo de recebimento.`,
    '• IR e CSLL seguem a convenção da referência (sobre o LAIR antes da aquisição). Custos proporcionais à recuperação.',
    `• Gerado em ${meta.hoje} a partir de ${meta.arquivo}.`].forEach((t, i) => put(D, 'A' + (r + i), t, null, i ? { ...FONT, color: { argb: 'FF444444' } } : BOLD));
  [7, 14, 44, 16, 22, 22, 50].forEach((w, i) => D.getColumn(i + 1).width = w);
  const buf = await wb.xlsx.writeBuffer();
  return new Blob([buf], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
}

const MAKERS = { dre: ['DRE', 'xlsx', makeDRE], pdf: ['Relatório', 'pdf', makePDF], xlsx: ['Simulação', 'xlsx', makeXLSX], pptx: ['Apresentação', 'pptx', makePPTX], html: ['Dashboard', 'html', async c => makeHTML(c)] };
document.querySelectorAll('#dl button').forEach(b => b.addEventListener('click', async () => {
  const c = window.CTX; if (!c) return;
  const [nm, ext, fn] = MAKERS[b.dataset.out];
  b.disabled = true; say(`Gerando ${nm.toLowerCase()}…` + (ext === 'xlsx' ? ' A aba de títulos pode levar alguns segundos.' : ''));
  try {
    const blob = await fn(c);
    const file = `${nm}_${slug(c.meta.nome)}_${c.A.CUT.toISOString().slice(0, 10)}.${ext}`;
    const r = await save(file, blob);
    say(r === 'declined' ? 'Download cancelado.' : `${file} pronto (${fN(blob.size / 1024, 0)} KB).`);
  } catch (e) { console.error(e); say('Não foi possível gerar o arquivo: ' + (e.message || e), true); }
  b.disabled = false;
}));
window.OUT = { makePDF, makeXLSX, makePPTX, makeHTML, makeDRE };
}
