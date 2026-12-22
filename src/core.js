// ===== Núcleo: regras do relatório gerencial (sem dependência de interface) =====
const RG = (() => {
  const COLS = {
    cod: 'Código', cli: 'Nome do cliente', doc: 'CPF/CNPJ', total: 'Valor total',
    web: 'Código Interno Parceiro', cnpj: 'CNPJ Integrador', st: 'Stage | Status',
    ass: 'Data de assinatura do contrato', cri: 'Data de criação', f1: 'Data de Pagamento F1'
  };
  const PEND = ['Proposta | Pendência documentos', 'Proposta | Aguardando assinatura',
    'Proposta | Contrato pendente', 'Proposta | Analisando documentos', 'Proposta | Proposta aprovada pela mesa'];
  const SV = 'SEM VINCULO';

  const digits = v => String(v ?? '').replace(/\D/g, '');
  const cnpjKey = v => { const d = digits(v); return d ? d.padStart(14, '0') : ''; };
  const cnpjNum = v => { const d = digits(v); return d ? Number(d) : null; };

  // Datas como "relógio de parede": guardadas em UTC para não sofrer fuso
  function toDate(v) {
    if (v == null || v === '') return null;
    if (v instanceof Date) return isNaN(v) ? null : v;
    if (typeof v === 'number') return new Date(Math.round((v - 25569) * 86400000));
    const s = String(v).trim();
    let m = s.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})(?:[ T](\d{1,2}):(\d{2})(?::(\d{2}))?)?/);
    if (m) return new Date(Date.UTC(+m[3], m[2] - 1, +m[1], +(m[4] || 0), +(m[5] || 0), +(m[6] || 0)));
    m = s.match(/^(\d{4})-(\d{2})-(\d{2})(?:[ T](\d{2}):(\d{2})(?::(\d{2}))?)?/);
    if (m) return new Date(Date.UTC(+m[1], m[2] - 1, +m[3], +(m[4] || 0), +(m[5] || 0), +(m[6] || 0)));
    return null;
  }
  const num = v => { if (typeof v === 'number') return v; const s = String(v ?? '').replace(/[^\d,.-]/g, ''); if (!s) return 0; return Number(s.includes(',') ? s.replace(/\./g, '').replace(',', '.') : s) || 0; };
  const clean = v => { const s = String(v ?? '').trim(); return !s || /^#N\/?A/i.test(s) ? null : s; };

  function mappingFrom(rows) {
    const map = new Map();
    for (const r of rows) {
      const k = cnpjKey(r['CNPJ']); if (!k || map.has(k)) continue;
      const g = clean(r['Gerente']);
      map.set(k, { vend: clean(r['Vendedor']), ger: g, atd: clean(r['Atendente']) });
    }
    return map;
  }

  function checkColumns(rows) {
    if (!rows.length) return ['A base de propostas está vazia.'];
    const have = new Set(Object.keys(rows[0]));
    return Object.values(COLS).filter(c => !have.has(c)).map(c => `Coluna "${c}" não encontrada na base de propostas.`);
  }

  // Mês de referência sugerido: mês da data de criação mais recente
  function guessMonth(rows) {
    let max = null;
    for (const r of rows) { const d = toDate(r[COLS.cri]); if (d && (!max || d > max)) max = d; }
    return max ? `${max.getUTCFullYear()}-${String(max.getUTCMonth() + 1).padStart(2, '0')}` : null;
  }

  const RG_toDate = s => toDate(s);
  function build(propRows, vendRows, cfg) {
    const [y, mo] = cfg.month.split('-').map(Number);
    const ini = Date.UTC(y, mo - 1, 1), fim = Date.UTC(y, mo, 1);
    const payIni = cfg.payFrom ? Math.max(ini, +RG_toDate(cfg.payFrom)) : ini;
    const map = mappingFrom(vendRows);
    const semVinc = new Map();
    // trocas manuais de vendedor por código de contrato (o gerente/atendente passam a ser os do novo vendedor)
    const ov = cfg.vendOv || {}, byName = new Map();
    if (Object.keys(ov).length) for (const m of map.values()) if (m.vend && m.ger && !byName.has(m.vend.toUpperCase())) byName.set(m.vend.toUpperCase(), m);
    const who = r => {
      const o = ov[String(r[COLS.cod] ?? '').trim()];
      if (o) { const m = byName.get(o.toUpperCase()); if (m) return { vend: m.vend, ger: m.ger, atd: m.atd || '' }; }
      const k = cnpjKey(r[COLS.cnpj]); const m = map.get(k);
      if (!m || !m.ger) { semVinc.set(k, r[COLS.cnpj]); return { vend: m?.vend || SV, ger: SV, atd: m?.atd || SV }; }
      return { vend: m.vend || SV, ger: m.ger, atd: m.atd || '' };
    };

    const assinados = [], pagamentos = [], pendencias = []; let resc = 0;
    for (const r of propRows) {
      const st = String(r[COLS.st] ?? '').trim();
      if (/rescindido/i.test(st)) { const a = toDate(r[COLS.ass]), f = toDate(r[COLS.f1]); if ((a && +a >= ini && +a < fim) || (f && +f >= payIni && +f < fim)) resc++; continue; } // contratos rescindidos ficam fora de todo o relatório
      const dAss = toDate(r[COLS.ass]);
      if (dAss && +dAss >= ini && +dAss < fim && !/Contrato rescindido/i.test(st)) {
        assinados.push({ cod: r[COLS.cod], cli: r[COLS.cli], doc: r[COLS.doc], total: num(r[COLS.total]), web: r[COLS.web],
          cnpj: cnpjNum(r[COLS.cnpj]), st, ass: dAss, cri: toDate(r[COLS.cri]), ...who(r) });
      }
      const dF1 = toDate(r[COLS.f1]);
      if (dF1 && +dF1 >= payIni && +dF1 < fim) {
        pagamentos.push({ cod: r[COLS.cod], cnpj: cnpjNum(r[COLS.cnpj]), fase: 'F1', pag: dF1, ass: dAss, capex: num(r[COLS.total]), web: r[COLS.web], ...who(r) });
      }
      if (PEND.includes(st)) {
        pendencias.push({ cod: r[COLS.cod], cli: r[COLS.cli], doc: r[COLS.doc], total: num(r[COLS.total]), web: r[COLS.web],
          cnpj: cnpjNum(r[COLS.cnpj]), st, cri: toDate(r[COLS.cri]), ...who(r) });
      }
    }
    assinados.sort((a, b) => b.ass - a.ass);
    pagamentos.sort((a, b) => b.pag - a.pag);
    pendencias.sort((a, b) => (b.cri || 0) - (a.cri || 0));

    // Engajamento: vendedores distintos com assinatura no mês
    const eng = new Map();
    for (const a of assinados) if (a.ger !== SV && !eng.has(a.vend)) eng.set(a.vend, a.ger);
    const engajamento = [...eng].map(([vend, ger]) => ({ vend, ger }));

    // Gerentes: os das metas, na ordem das metas, + novos encontrados nos dados
    const metas = cfg.gerentes.map(g => ({ ...g }));
    const known = new Set(metas.map(g => g.nome));
    const novos = [];
    for (const x of [...assinados, ...pagamentos, ...pendencias]) if (x.ger !== SV && !known.has(x.ger)) { known.add(x.ger); novos.push(x.ger); metas.push({ nome: x.ger, pct: 0, vend: 0 }); }

    // Vendedor: lista tirada da aba PAGAMENTOS (quem teve pagamento no período), depois entra o nº de assinados de cada um
    const vmap = new Map();
    const vget = (n, g) => { if (!vmap.has(n)) vmap.set(n, { vend: n, ger: g, ass: 0, pag: 0, fat: 0 }); return vmap.get(n); };
    for (const p of pagamentos) { const v = vget(p.vend, p.ger); v.pag++; v.fat += p.capex; }
    for (const a of assinados) if (vmap.has(a.vend)) vmap.get(a.vend).ass++;
    const vendedores = [...vmap.values()].sort((a, b) => b.fat - a.fat || b.ass - a.ass || a.vend.localeCompare(b.vend));

    // Resumo por gerente (valores que as fórmulas vão produzir)
    const by = (arr, g, f = () => 1) => arr.filter(x => x.ger === g).reduce((s, x) => s + f(x), 0);
    const total = cfg.metaGeral;
    const linhas = metas.map(g => {
      const meta = g.pct * total;
      const ass = by(assinados, g.nome), pag = by(pagamentos, g.nome), fatPag = by(pagamentos, g.nome, x => x.capex);
      const fatAss = by(assinados, g.nome, x => x.total);
      const naoPagos = assinados.filter(a => a.ger === g.nome && !pagamentos.some(p => p.cod === a.cod)).length;
      const st = PEND.map(s => ({ n: pendencias.filter(p => p.ger === g.nome && p.st === s).length, v: pendencias.filter(p => p.ger === g.nome && p.st === s).reduce((t, p) => t + p.total, 0) }));
      return { nome: g.nome, pct: g.pct, meta, ass, fatAss, pag, fatPag, ating: meta ? pag / meta : null, naoPagos, metaVend: g.vend, vendReal: engajamento.filter(e => e.ger === g.nome).length, st };
    });
    const pendSV = PEND.map(s => ({ n: pendencias.filter(p => p.ger === SV && p.st === s).length, v: pendencias.filter(p => p.ger === SV && p.st === s).reduce((t, p) => t + p.total, 0) }));

    const warnings = [];
    if (novos.length) warnings.push(`Gerente(s) novo(s) sem meta cadastrada: ${novos.join(', ')}. Cadastre a meta em "Metas do mês".`);
    if (semVinc.size) warnings.push(`${semVinc.size} CNPJ(s) de integrador sem gerente na base de vendedores: ${[...semVinc.values()].slice(0, 12).map(v => String(v ?? '').replace(/[./\s]/g, '')).join(', ')}${semVinc.size > 12 ? '…' : ''}. Esses registros entram como "SEM VINCULO".`);
    const pctSum = cfg.gerentes.reduce((s, g) => s + g.pct, 0);
    if (Math.abs(pctSum - 1) > 0.005) warnings.push(`A soma da % de participação dos gerentes é ${(pctSum * 100).toFixed(1)}%, não 100%.`);

    return { resc, assinados, pagamentos, pendencias, engajamento, vendedores, metas, linhas, pendSV, warnings, PEND, SV };
  }

  // ===== Escrita do Excel (ExcelJS) com a formatação do relatório original =====
  const C = { verde: 'FFB4E5A2', verdeCl: 'FFD9F2D0', verdeEsc: 'FF8ED973', verdePag: 'FF84E291', azul: 'FF83CBEB', azulCl: 'FFC1E5F5', azulCinza: 'FFDCEAF7', cinza: 'FFAEAEAE', cinzaCl: 'FFF2F2F2', azulPag: 'FFCAEEFB', vendHdr: 'FFC0E6F5' };
  const RS = '_-"R$"\\ * #,##0.00_-;\\-"R$"\\ * #,##0.00_-;_-"R$"\\ * "-"??_-;_-@_-';
  const DT = 'dd/mm/yyyy hh:mm';
  const thin = { style: 'thin' }, med = { style: 'medium' };
  const box = s => ({ top: s, left: s, bottom: s, right: s });
  const FONT = 'Aptos Narrow';

  function style(cell, o = {}) {
    cell.font = { name: o.font || FONT, size: o.size || 11, bold: !!o.b, ...(o.color ? { color: { argb: o.color } } : {}) };
    if (o.fill) cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: o.fill } };
    cell.alignment = { horizontal: o.al || 'center', vertical: 'middle' };
    cell.border = box(o.border || thin);
    if (o.nf) cell.numFmt = o.nf;
  }
  const put = (ws, addr, value, o) => { const c = ws.getCell(addr); c.value = value; style(c, o); return c; };
  const F = (formula, result) => ({ formula, result: result ?? undefined });

  function dataSheet(ws, headers, rows, widths) {
    headers.forEach((h, i) => put(ws, ws.getCell(1, i + 1).address, h.t, { b: true, fill: C.verde, font: 'Calibri' }));
    rows.forEach((r, ri) => headers.forEach((h, i) => {
      const c = ws.getCell(ri + 2, i + 1); c.value = r[i]; style(c, { nf: h.nf, fill: h.fill, b: h.b });
    }));
    widths.forEach((w, i) => ws.getColumn(i + 1).width = w);
    ws.views = [{ state: 'frozen', ySplit: 1 }];
    ws.autoFilter = { from: { row: 1, column: 1 }, to: { row: Math.max(1, rows.length + 1), column: headers.length } };
  }

  function write(ExcelJS, d, cfg) {
    const wb = new ExcelJS.Workbook();
    wb.creator = 'Relatório gerencial'; wb.calcProperties.fullCalcOnLoad = true;
    const sh = n => wb.addWorksheet(n, { views: [{ showGridLines: false }] });
    const wsC = sh('CONTRATOS'), wsP = sh('PAGAMENTOS'), wsPe = sh('PENDÊNCIAS'), wsV = sh('VENDEDOR'), wsG = sh('GERENTE'),
      wsE = sh('ENGAJAMENTO'), wsA = sh('ASSINADOS'), wsM = sh('MATRIZES'), wsS = sh('STATUS');
    const n = d.metas.length, L = d.linhas, SV = d.SV;
    const pagSet = new Set(d.pagamentos.map(p => p.cod));

    // --- ASSINADOS
    dataSheet(wsA, [{ t: 'Código' }, { t: 'Nome do cliente' }, { t: 'CPF/CNPJ' }, { t: 'Valor total', nf: RS }, { t: 'Código WEB' }, { t: 'CNPJ Integrador' },
      { t: 'Stage | Status' }, { t: 'Data de assinatura ', nf: DT }, { t: 'Data de criação', nf: DT }, { t: 'PAGAMENTO' }, { t: 'VENDEDOR' }, { t: 'GERENTE' }, { t: 'ATENDENTE' }],
      d.assinados.map((a, i) => [a.cod, a.cli, a.doc, a.total, a.web, a.cnpj, a.st, a.ass, a.cri,
        F(`IF(COUNTIF(PAGAMENTOS!$A:$A,ASSINADOS!$A${i + 2})>=1,"PAGO","NÃO PAGO")`, pagSet.has(a.cod) ? 'PAGO' : 'NÃO PAGO'), a.vend, a.ger, a.atd]),
      [17, 43, 15, 15, 18, 18, 45, 17, 17, 13, 44, 26, 13]);

    // --- PAGAMENTOS
    dataSheet(wsP, [{ t: 'Código da proposta' }, { t: 'Integrador (CNPJ)' }, { t: 'Fase' }, { t: 'Data do Pagamento', nf: DT, fill: C.azulPag, b: true }, { t: 'Data da Assinatura', nf: DT },
      { t: 'CAPEX', nf: RS }, { t: 'Código WEB' }, { t: 'VENDEDOR' }, { t: 'GERENTE' }, { t: 'ATENDENTE' }],
      d.pagamentos.map(p => [p.cod, p.cnpj, p.fase, p.pag, p.ass, p.capex, p.web, p.vend, p.ger, p.atd]),
      [19, 19, 8, 18, 18, 16, 16, 45, 30, 12]);

    // --- PENDÊNCIAS
    dataSheet(wsPe, [{ t: 'Código da proposta' }, { t: 'Nome do cliente' }, { t: 'CPF/CNPJ Cliente' }, { t: 'Valor total', nf: RS }, { t: 'Código WEB' }, { t: 'Integrador (CNPJ)' },
      { t: 'Status - Comercial' }, { t: 'Data proposta', nf: DT }, { t: 'VENDEDOR' }, { t: 'GERENTE' }, { t: 'ATENDENTE' }],
      d.pendencias.map(p => [p.cod, p.cli, p.doc, p.total, p.web, p.cnpj, p.st, p.cri, p.vend, p.ger, p.atd]),
      [16, 45, 17, 15, 16, 18, 34, 17, 40, 26, 13]);

    // --- ENGAJAMENTO
    dataSheet(wsE, [{ t: 'VENDEDOR' }, { t: 'GERENTE' }], d.engajamento.map(e => [e.vend, e.ger]), [44, 30]);

    // --- VENDEDOR
    ['VENDEDOR', 'ASSINADOS', 'PAGOS', 'FATURADO'].forEach((t, i) => put(wsV, wsV.getCell(1, i + 1).address, t, { b: true, fill: C.vendHdr, border: med }));
    // do menor para o maior (como a classificação em níveis do Excel: Faturado, depois Assinados, depois Pagos):
    // resultado final = Pagos, desempate por Assinados e depois Faturado; os 10 maiores ficam em verde e negrito
    const vOrd = [...d.vendedores].sort((a, b) => a.pag - b.pag || a.ass - b.ass || a.fat - b.fat || a.vend.localeCompare(b.vend));
    const topV = new Set(vOrd.filter(v => v.fat > 0 || v.ass > 0 || v.pag > 0).slice(-10));
    vOrd.forEach((v, i) => {
      const r = i + 2, hi = topV.has(v), o = hi ? { border: med, b: true, color: 'FF1E6B1E', fill: 'FFB4E5A2' } : { border: med };
      put(wsV, `A${r}`, v.vend, o);
      put(wsV, `B${r}`, F(`COUNTIF(ASSINADOS!K:K,A${r})`, v.ass), o);
      put(wsV, `C${r}`, F(`COUNTIF(PAGAMENTOS!H:H,A${r})`, v.pag), o);
      put(wsV, `D${r}`, F(`SUMIFS(PAGAMENTOS!F:F,PAGAMENTOS!H:H,A${r})`, v.fat), { ...o, nf: RS });
    });
    { const r = d.vendedores.length + 2, e = r - 1;
      put(wsV, `A${r}`, 'Total Geral', { b: true, fill: C.vendHdr, border: med });
      put(wsV, `B${r}`, F(`SUM(B2:B${e})`), { b: true, fill: C.vendHdr, border: med });
      put(wsV, `C${r}`, F(`SUM(C2:C${e})`), { b: true, fill: C.vendHdr, border: med });
      put(wsV, `D${r}`, F(`SUM(D2:D${e})`), { b: true, fill: C.vendHdr, border: med, nf: RS }); }
    [44, 14, 12, 20].forEach((w, i) => wsV.getColumn(i + 1).width = w);
    wsV.views = [{ state: 'frozen', ySplit: 1, showGridLines: false }];

    // --- GERENTE (antes tabela dinâmica: Gerente > Vendedor dos pagamentos)
    ['Gerente / Vendedor', 'Contagem de Código da proposta', 'Soma de CAPEX'].forEach((t, i) => put(wsG, wsG.getCell(1, i + 1).address, t, { b: true, fill: C.azulCl, al: i ? 'center' : 'left' }));
    let gr = 2;
    const gerOrder = [...new Set([...d.metas.map(m => m.nome), SV])];
    for (const g of gerOrder) {
      const ps = d.pagamentos.filter(p => p.ger === g); if (!ps.length) continue;
      put(wsG, `A${gr}`, g, { b: true, al: 'left', fill: C.azulCinza }); put(wsG, `B${gr}`, ps.length, { b: true, fill: C.azulCinza });
      put(wsG, `C${gr}`, ps.reduce((s, p) => s + p.capex, 0), { b: true, nf: RS, fill: C.azulCinza }); gr++;
      const vs = new Map(); for (const p of ps) { const v = vs.get(p.vend) || { n: 0, s: 0 }; v.n++; v.s += p.capex; vs.set(p.vend, v); }
      for (const [vn, v] of [...vs].sort((a, b) => a[0].localeCompare(b[0]))) {
        const c = put(wsG, `A${gr}`, vn, { al: 'left' }); c.alignment = { horizontal: 'left', indent: 2 };
        put(wsG, `B${gr}`, v.n); put(wsG, `C${gr}`, v.s, { nf: RS }); gr++;
      }
    }
    put(wsG, `A${gr}`, 'Total Geral', { b: true, al: 'left', fill: C.azulCl }); put(wsG, `B${gr}`, d.pagamentos.length, { b: true, fill: C.azulCl });
    put(wsG, `C${gr}`, d.pagamentos.reduce((s, p) => s + p.capex, 0), { b: true, nf: RS, fill: C.azulCl });
    [46, 30, 20].forEach((w, i) => wsG.getColumn(i + 1).width = w);

    // --- MATRIZES
    const mEnd = n + 2, mTot = n + 3;
    wsM.mergeCells('A1:C1'); wsM.mergeCells('E1:F1'); wsM.mergeCells('H1:J1');
    put(wsM, 'A1', 'ASSINATURAS', { b: true, fill: C.azul }); put(wsM, 'E1', 'ENGAJAMENTO', { b: true, fill: C.azul }); put(wsM, 'H1', 'PAGAMENTOS', { b: true, fill: C.azul });
    put(wsM, 'L1', 'META GERAL ', { b: true, fill: C.azul }); put(wsM, 'M1', '% PART META', { b: true, fill: C.azul });
    [['A', 'GERENTE'], ['B', 'ASSINADOS'], ['C', 'FATURADO'], ['E', 'GERENTE'], ['F', 'VENDEDORES'], ['H', 'GERENTE'], ['I', 'PAGOS'], ['J', 'FATURADO']]
      .forEach(([c, t]) => put(wsM, `${c}2`, t, { b: true, fill: C.azulCinza }));
    L.forEach((g, i) => {
      const r = i + 3;
      put(wsM, `A${r}`, g.nome, { al: 'left' }); put(wsM, `B${r}`, F(`COUNTIF(ASSINADOS!L:L,MATRIZES!A${r})`, g.ass));
      put(wsM, `C${r}`, F(`SUMIFS(ASSINADOS!$D:$D,ASSINADOS!$L:$L,A${r})`, g.fatAss), { nf: RS });
      put(wsM, `E${r}`, g.nome, { al: 'left' }); put(wsM, `F${r}`, F(`COUNTIF(ENGAJAMENTO!B:B,MATRIZES!E${r})`, g.vendReal));
      put(wsM, `H${r}`, g.nome, { al: 'left' }); put(wsM, `I${r}`, F(`COUNTIF(PAGAMENTOS!I:I,MATRIZES!H${r})`, g.pag));
      put(wsM, `J${r}`, F(`SUMIFS(PAGAMENTOS!$F:$F,PAGAMENTOS!$I:$I,H${r})`, g.fatPag), { nf: RS });
      put(wsM, `L${i + 2}`, g.nome, { fill: 'FFFFFFFF' }); put(wsM, `M${i + 2}`, g.pct, { nf: '0.0%', fill: 'FFFFFFFF' });
    });
    for (const [c, nf] of [['A'], ['B'], ['C', RS], ['E'], ['F'], ['H'], ['I'], ['J', RS]]) {
      const isLbl = ['A', 'E', 'H'].includes(c);
      put(wsM, `${c}${mTot}`, isLbl ? 'Total Geral' : F(`SUM(${c}3:${c}${mEnd})`), { b: true, fill: C.azulCl, nf, al: isLbl ? 'left' : 'center' });
    }
    put(wsM, `L${n + 2}`, 'Total Geral', { b: true, fill: C.azulCl }); put(wsM, `M${n + 2}`, cfg.metaGeral, { b: true, fill: C.azulCl });
    [24, 14, 20, 4, 24, 14, 4, 24, 12, 20, 4, 24, 14].forEach((w, i) => wsM.getColumn(i + 1).width = w);

    // --- STATUS (4 blocos)
    const blocos = [['A', 'CONT. PENDENTE', 'Proposta | Contrato pendente'], ['E', 'PEND. DOCS', 'Proposta | Pendência documentos'],
      ['I', 'ANALISANDO DOCS', 'Proposta | Analisando documentos'], ['M', 'AG. ASSINATURA', 'Proposta | Aguardando assinatura']];
    const col = (c, k) => String.fromCharCode(c.charCodeAt(0) + k);
    const Lst = [...L].sort((a, b) => a.nome.localeCompare(b.nome)), sRows = [...Lst.map(g => g.nome), SV], sTot = sRows.length + 2;
    for (const [c0, tit, st] of blocos) {
      const c1 = col(c0, 1), c2 = col(c0, 2), si = d.PEND.indexOf(st);
      put(wsS, `${c0}1`, 'GERENTE', { b: true, fill: C.azulCinza }); put(wsS, `${c1}1`, tit, { b: true, fill: C.azulCinza }); put(wsS, `${c2}1`, 'FATURADO', { b: true, fill: C.azulCinza });
      sRows.forEach((g, i) => {
        const r = i + 2, v = g === SV ? d.pendSV[si] : Lst[i].st[si];
        put(wsS, `${c0}${r}`, g, { al: 'left' });
        put(wsS, `${c1}${r}`, F(`COUNTIFS(PENDÊNCIAS!$J:$J,${c0}${r},PENDÊNCIAS!$G:$G,"${st}")`, v.n));
        put(wsS, `${c2}${r}`, F(`SUMIFS(PENDÊNCIAS!$D:$D,PENDÊNCIAS!$J:$J,${c0}${r},PENDÊNCIAS!$G:$G,"${st}")`, v.v), { nf: RS });
      });
      put(wsS, `${c0}${sTot}`, 'Total Geral', { b: true, fill: C.azulCl, al: 'left' });
      put(wsS, `${c1}${sTot}`, F(`SUM(${c1}2:${c1}${sTot - 1})`), { b: true, fill: C.azulCl });
      put(wsS, `${c2}${sTot}`, F(`SUM(${c2}2:${c2}${sTot - 1})`), { b: true, fill: C.azulCl, nf: RS });
      [24, 18, 18].forEach((w, k) => wsS.getColumn(col(c0, k)).width = w); if (c0 !== 'M') wsS.getColumn(col(c0, 3)).width = 2.5;
    }

    // --- CONTRATOS (painel)
    const cEnd = n + 1, cTot = n + 2;
    [['A', 'GERENTE'], ['B', 1], ['C', 'ASSINATURAS'], ['D', 'PAGAMENTOS'], ['E', 'ATINGIDO'], ['F', 'PEND. PAGAMENTO'], ['G', 'FATURADO']]
      .forEach(([c, t]) => put(wsC, `${c}1`, t, { b: true, fill: C.verde, nf: c === 'B' ? '0%' : undefined }));
    L.forEach((g, i) => {
      const r = i + 2, mr = i + 2;
      put(wsC, `A${r}`, g.nome, { fill: C.verdeCl, al: 'left' });
      put(wsC, `B${r}`, F(`MATRIZES!M${mr}*MATRIZES!M$${n + 2}`, g.meta), { nf: '0' });
      put(wsC, `C${r}`, F(`VLOOKUP(A${r},MATRIZES!A:B,2,0)`, g.ass));
      put(wsC, `D${r}`, F(`VLOOKUP(A${r},MATRIZES!H:J,2,0)`, g.pag), { b: true, fill: C.verdePag, nf: '0' });
      put(wsC, `E${r}`, F(`IFERROR(D${r}/B${r},0)`, g.ating ?? 0), { nf: '0%' });
      put(wsC, `F${r}`, F(`COUNTIFS(ASSINADOS!J:J,"NÃO PAGO",ASSINADOS!L:L,CONTRATOS!A${r})`, g.naoPagos));
      put(wsC, `G${r}`, F(`VLOOKUP(A${r},MATRIZES!H:J,3,0)`, g.fatPag), { nf: RS });
    });
    { const r = cTot, T = s => L.reduce((a, g) => a + s(g), 0);
      put(wsC, `A${r}`, 'Total Geral', { b: true, fill: C.verdeEsc });
      put(wsC, `B${r}`, F(`SUM(B2:B${cEnd})`, T(g => g.meta)), { b: true, fill: C.verdeEsc, nf: '0' });
      put(wsC, `C${r}`, F(`VLOOKUP(A${r},MATRIZES!A:B,2,0)`, T(g => g.ass)), { b: true, fill: C.verdeEsc });
      put(wsC, `D${r}`, F(`VLOOKUP(A${r},MATRIZES!H:J,2,0)`, T(g => g.pag)), { b: true, fill: C.verdeEsc });
      put(wsC, `E${r}`, F(`IFERROR(D${r}/B${r},0)`), { b: true, fill: C.verdeEsc, nf: '0%' });
      put(wsC, `F${r}`, F(`SUM(F2:F${cEnd})`, T(g => g.naoPagos)), { b: true, fill: C.verdeEsc });
      put(wsC, `G${r}`, F(`SUM(G2:G${cEnd})`, T(g => g.fatPag)), { b: true, fill: C.verdeEsc, nf: RS }); }

    // Engajamento (vendedores)
    const e0 = cTot + 4;
    wsC.mergeCells(`B${e0}:C${e0}`);
    [['A', 'GERENTE'], ['B', 'VENDEDOR'], ['D', 'REALIZADO'], ['E', 'PORCENTAGEM']].forEach(([c, t]) => put(wsC, `${c}${e0}`, t, { b: true, fill: C.cinza }));
    L.forEach((g, i) => {
      const r = e0 + 1 + i; wsC.mergeCells(`B${r}:C${r}`);
      put(wsC, `A${r}`, g.nome, { font: 'Arial', size: 10, fill: C.cinzaCl, al: 'left' });
      put(wsC, `B${r}`, g.metaVend);
      put(wsC, `D${r}`, F(`VLOOKUP(A${r},MATRIZES!E:F,2,0)`, g.vendReal));
      put(wsC, `E${r}`, F(`IFERROR(D${r}/B${r},0)`, g.metaVend ? g.vendReal / g.metaVend : 0), { nf: '0%' });
    });
    { const r = e0 + 1 + n; wsC.mergeCells(`B${r}:C${r}`);
      put(wsC, `A${r}`, 'Total Geral', { b: true, fill: C.cinza });
      put(wsC, `B${r}`, F(`SUM(B${e0 + 1}:B${r - 1})`), { b: true, fill: C.cinza }); 
      put(wsC, `D${r}`, F(`VLOOKUP(A${r},MATRIZES!E:F,2,0)`), { b: true, fill: C.cinza });
      put(wsC, `E${r}`, F(`IFERROR(D${r}/B${r},0)`), { b: true, fill: C.cinza, nf: '0%' }); }

    // Blocos de status no painel (I:K e M:O)
    const stBlk = (c0, r0, tit, stCol) => {
      const c1 = col(c0, 1), c2 = col(c0, 2);
      put(wsC, `${c0}${r0}`, 'GERENTE', { b: true, fill: C.azul }); put(wsC, `${c1}${r0}`, tit, { b: true, fill: C.azul }); put(wsC, `${c2}${r0}`, 'FATURAMENTO', { b: true, fill: C.azul });
      sRows.forEach((g, i) => {
        const r = r0 + 1 + i;
        put(wsC, `${c0}${r}`, g, { fill: C.azulCinza, al: 'left' });
        put(wsC, `${c1}${r}`, F(`VLOOKUP(${c0}${r},STATUS!$${stCol}$1:$${col(stCol, 2)}$${sTot},2,0)`));
        put(wsC, `${c2}${r}`, F(`VLOOKUP(${c0}${r},STATUS!$${stCol}$1:$${col(stCol, 2)}$${sTot},3,0)`), { nf: RS });
      });
      const r = r0 + 1 + sRows.length;
      put(wsC, `${c0}${r}`, 'Total Geral', { b: true, fill: C.azul });
      put(wsC, `${c1}${r}`, F(`SUM(${c1}${r0 + 1}:${c1}${r - 1})`), { b: true, fill: C.azul });
      put(wsC, `${c2}${r}`, F(`SUM(${c2}${r0 + 1}:${c2}${r - 1})`), { b: true, fill: C.azul, nf: RS });
      return r;
    };
    const endTop = stBlk('I', 1, 'CONT. PENDS.', 'A'); stBlk('M', 1, 'EM ANALISE', 'I');
    stBlk('I', endTop + 2, 'AG. ASSINATURA', 'M'); stBlk('M', endTop + 2, 'PEND. DOCS.', 'E');
    [30, 9, 18, 18, 18, 18, 19, 3, 26, 17, 19, 3, 26, 17, 19].forEach((w, i) => wsC.getColumn(i + 1).width = w);

    // Fill pending cached values for formulas left without result (Excel recalcula ao abrir)
    return wb;
  }

  return { build, write, guessMonth, checkColumns, PEND, SV, toDate };
})();
if (typeof module !== 'undefined') module.exports = RG;
