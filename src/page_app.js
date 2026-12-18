{
const $ = id => document.getElementById(id);
const esc = s => String(s ?? '').replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
const brl = v => v.toLocaleString('pt-BR', { style: 'currency', currency: 'BRL', maximumFractionDigits: 0 });
const int = v => v.toLocaleString('pt-BR');
const MESES = ['Janeiro', 'Fevereiro', 'Março', 'Abril', 'Maio', 'Junho', 'Julho', 'Agosto', 'Setembro', 'Outubro', 'Novembro', 'Dezembro'];

const DEFAULT = { metaGeral: 1250, gerentes: [
  ['ANTONIO LUIZ MACCI', .1216, 18], ['CARLOS EDUARDO DE LIMA', .1512, 19], ['EDUARDO LUIZ DOS SANTOS', .1416, 18], ['HADASSA ROCHA', .0744, 13],
  ['JESSICA ANDRADE DA GAMA', .1376, 21], ['LARISSA ALVES GARCIA', .1832, 20], ['JOAO VITOR KLAUS', .1784, 31], ['GABRIEL CARMO AZZOLIN', .012, 1]
].map(([nome, pct, vend]) => ({ nome, pct, vend })) };
const PRESET_PAY = { '2026-12': '2026-12-02' }; // lote de 01/12 entrou no fechamento de novembro

const KEY = 'rg.config.v1';
let store = {}; try { store = JSON.parse(localStorage.getItem(KEY) || '{}'); } catch (e) { store = {}; }
const save = () => { try { localStorage.setItem(KEY, JSON.stringify(store)); } catch (e) {} };
store.months ||= {};

let props = null, vends = null, integs = null, integName = '', lastBlob = null, lastName = '';

function monthCfg(m) {
  if (!store.months[m]) {
    const prev = Object.keys(store.months).filter(k => k < m).sort().pop();
    const base = prev ? store.months[prev] : DEFAULT;
    store.months[m] = { metaGeral: base.metaGeral, gerentes: base.gerentes.map(g => ({ ...g })), payFrom: PRESET_PAY[m] || `${m}-01` };
    save();
  }
  return store.months[m];
}
const curMonth = () => $('mes').value;

function renderMetas() {
  const c = monthCfg(curMonth());
  $('metaGeral').value = c.metaGeral;
  $('mt').innerHTML = c.gerentes.map((g, i) => `<tr>
    <td><input type="text" id="gn${i}" data-i="${i}" data-k="nome" value="${esc(g.nome)}" aria-label="Gerente"></td>
    <td><input type="number" id="gp${i}" data-i="${i}" data-k="pct" step="0.01" min="0" value="${+(g.pct * 100).toFixed(4)}" aria-label="% participação"></td>
    <td><input type="number" id="gv${i}" data-i="${i}" data-k="vend" step="1" min="0" value="${g.vend}" aria-label="Meta de vendedores"></td>
    <td><button class="x" data-del="${i}" aria-label="Remover ${esc(g.nome)}">Remover</button></td></tr>`).join('');
  const s = c.gerentes.reduce((a, g) => a + g.pct, 0) * 100;
  $('pctSum').textContent = `Soma das participações: ${s.toFixed(2).replace('.', ',')}%` + (Math.abs(s - 100) > 0.5 ? ' (deveria ser 100%)' : '');
}

const EMPTY = 'Clique ou arraste o arquivo aqui';
function clearFile(n) {
  if (n === 1) props = null; else if (n === 2) vends = null; else { integs = null; integName = ''; if (lastD) renderV4(); }
  $('f' + n).value = ''; setStatus(n, '', EMPTY); refreshGo();
}
function refreshGo() {
  $('go').disabled = !(props && vends);
  $('hint').textContent = props && vends ? (lastD ? 'Bases prontas. Clique em Gerar relatório para atualizar o painel com elas.' : 'Tudo pronto. Clique em Gerar relatório.') : 'Envie as duas bases para liberar o botão.';
}
function setStatus(n, cls, txt) { const d = $('d' + n); d.classList.remove('done', 'err'); if (cls) d.classList.add(cls); $('s' + n).textContent = txt; }

function readBook(file) {
  return new Promise((ok, bad) => { const r = new FileReader(); r.onload = () => { try { ok(XLSX.read(new Uint8Array(r.result), { type: 'array', dense: true })); } catch (e) { bad(e); } }; r.onerror = () => bad(r.error); r.readAsArrayBuffer(file); });
}
function readFile(file) {
  return new Promise((ok, bad) => {
    const r = new FileReader();
    r.onload = () => { try { const wb = XLSX.read(new Uint8Array(r.result), { type: 'array', dense: true }); ok(XLSX.utils.sheet_to_json(wb.Sheets[wb.SheetNames[0]], { defval: null, raw: true })); } catch (e) { bad(e); } };
    r.onerror = () => bad(r.error); r.readAsArrayBuffer(file);
  });
}

async function onFile(n, file) {
  if (!file) return;
  setStatus(n, '', `Lendo ${file.name}…`);
  await new Promise(r => setTimeout(r, 30));
  try {
    const rows = await readFile(file);
    if (n === 1) {
      const errs = RG.checkColumns(rows);
      if (errs.length) { props = null; setStatus(n, 'err', errs[0]); }
      else {
        props = rows; setStatus(n, 'done', `${file.name} · ${int(rows.length)} propostas`);
        const g = RG.guessMonth(rows); if (g && g !== curMonth()) { $('mes').value = g; onMonth(); }
      }
    } else if (n === 3) {
      if (!rows.length || !('CNPJ' in rows[0]) || !('Contrato' in rows[0])) { integs = null; setStatus(n, 'err', 'Esperava as colunas CNPJ e Contrato (base de integradores).'); }
      else { integs = rows; integName = file.name; setStatus(n, 'done', `${file.name} · ${int(rows.length)} integradores`); if (lastD) renderV4(); }
      return;
    } else {
      if (!rows.length || !('CNPJ' in rows[0]) || !('Gerente' in rows[0])) { vends = null; setStatus(n, 'err', 'Esperava as colunas CNPJ, Vendedor, Gerente e Atendente.'); }
      else { vends = rows; setStatus(n, 'done', `${file.name} · ${int(rows.length)} CNPJs`); }
    }
  } catch (e) { setStatus(n, 'err', 'Não consegui ler este arquivo. Confira se é o .xlsx certo.'); }
  refreshGo();
}

function onMonth() { const c = monthCfg(curMonth()); $('payFrom').value = c.payFrom; renderMetas(); }

function fileName(m) {
  const [y, mo] = m.split('-'); const t = new Date();
  return `META_GERENTES_X_BELCRED - Acompanhamento ${MESES[mo - 1]}.${y.slice(2)} (${String(t.getDate()).padStart(2, '0')}-${String(t.getMonth() + 1).padStart(2, '0')}).xlsx`;
}

async function generate() {
  $('msg').innerHTML = ''; const btn = $('go'); btn.disabled = true; btn.textContent = 'Gerando…';
  await new Promise(r => setTimeout(r, 30));
  try {
    const m = curMonth(), c = monthCfg(m);
    const cfg = { month: m, payFrom: c.payFrom, metaGeral: +c.metaGeral || 0, gerentes: c.gerentes.filter(g => g.nome.trim()).map(g => ({ nome: g.nome.trim().toUpperCase(), pct: +g.pct || 0, vend: +g.vend || 0 })) };
    const d = RG.build(props, vends, cfg);
    const wb = RG.write(ExcelJS, d, cfg);
    const buf = await wb.xlsx.writeBuffer();
    lastBlob = new Blob([buf], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
    lastName = fileName(m);
    showResult(d, cfg);
  } catch (e) {
    console.error(e); $('msg').innerHTML = `<p class="err">Erro ao gerar: ${esc(e.message || e)}</p>`;
  }
  btn.disabled = false; btn.textContent = 'Gerar relatório';
}

function showResult(d, cfg) {
  const L = [...d.linhas].sort((a, b) => a.nome.localeCompare(b.nome, 'pt-BR')), T = f => L.reduce((a, g) => a + f(g), 0);
  const meta = T(g => g.meta), pag = T(g => g.pag), fat = T(g => g.fatPag);
  const [y, mo] = cfg.month.split('-');
  const ating = meta ? pag / meta : 0;
  let ref = null; for (const r of props) { const x = RG.toDate(r['Data de criação']); if (x && (!ref || x > ref)) ref = x; }
  const dim = new Date(Date.UTC(+y, +mo, 0)).getUTCDate();
  const inMonth = ref && ref.getUTCFullYear() === +y && ref.getUTCMonth() === mo - 1;
  const ritmo = inMonth ? ref.getUTCDate() / dim : (ref && ref > new Date(Date.UTC(+y, mo - 1, 1)) ? 1 : null);
  const refTxt = inMonth ? `${String(ref.getUTCDate()).padStart(2, '0')}/${mo}` : 'o fim do mês';
  const pendN = d.pendencias.length, pendV = d.pendencias.reduce((a, p) => a + p.total, 0);
  const st = i => T(g => g.st[i].n) + d.pendSV[i].n;
  const bar = v => `<span class="meter"><i><b style="width:${Math.min(100, Math.round(v * 100))}%"></b></i>${Math.round(v * 100)}%</span>`;
  lastD = d; lastCfg = cfg; lastRef = ref;
  lastV1 = { pag, meta, ating, ritmo, refTxt, pendN, pendV, L };
  $('res').innerHTML = `
    <div class="tabs" role="tablist"><button role="tab" id="tb1" aria-selected="true">Pagamentos</button><button role="tab" id="tb2" aria-selected="false">Faturamento e atendentes</button><button role="tab" id="tb3" aria-selected="false">Desenvolvimento diário</button><button role="tab" id="tb4" aria-selected="false">Contratos de parceria</button></div>
    <div id="v2" hidden></div><div id="v3" hidden></div><div id="v4" hidden></div><div id="v1">
    <div class="hero">${gauge(ating, ritmo)}
      <div><h2>${esc(MESES[mo - 1])} de ${esc(y)}: ${int(pag)} pagamentos de ${int(Math.round(meta))} da meta (${Math.round(ating * 100)}%)</h2>
      <p class="hint">${ritmo != null ? `Ritmo esperado até ${esc(refTxt)}: ${Math.round(ritmo * 100)}% da meta (${int(Math.round(meta * ritmo))} pagamentos). ${ating >= ritmo ? `<b class="up">Acima do ritmo em ${int(Math.round(pag - meta * ritmo))} pagamentos.</b>` : `<b class="down">Faltam ${int(Math.round(meta * ritmo - pag))} pagamentos para alcançar o ritmo.</b>`} ` : ''}Faltam ${int(Math.max(0, Math.round(meta - pag)))} pagamentos para bater a meta do mês.</p></div></div>
    <div class="kpis">
      <div class="kpi"><span>Pagamentos F1</span><strong>${int(pag)}</strong><em>${brl(fat)} faturado</em></div>
      <div class="kpi"><span>Assinaturas no mês</span><strong>${int(d.assinados.length)}</strong><em>${int(T(g => g.naoPagos))} ainda não pagas</em></div>
      <div class="kpi"><span>Vendedores engajados</span><strong>${int(d.engajamento.length)}</strong><em>meta ${int(T(g => g.metaVend))} · ${T(g => g.metaVend) ? Math.round(d.engajamento.length / T(g => g.metaVend) * 100) : 0}% atingido</em></div>
      <div class="kpi"><span>Pendências comerciais</span><strong>${int(pendN)}</strong><em>${brl(pendV)}</em></div>
    </div>
    ${d.resc ? `<p class="hint">${int(d.resc)} contrato(s) rescindido(s) assinados ou pagos no mês foram retirados de todo o relatório.</p>` : ''}
    ${d.warnings.map(w => `<p class="warn">${esc(w)}</p>`).join('')}
    <div class="dl"><p><b>${esc(lastName)}</b><br><span class="hint">9 abas, com a formatação e as fórmulas do relatório original.</span></p>
      <button class="pri" id="baixar">Baixar planilha</button></div>
    <p class="hint" id="dlmsg"></p>
    <div class="scroll"><table class="stack"><thead><tr><th>Gerente</th><th>Meta</th><th>Assinaturas</th><th>Pagamentos</th><th>Atingido</th><th>Pend. pagamento</th><th>Faturado</th><th>Vendedores</th></tr></thead>
    <tbody>${L.map(g => `<tr><td>${esc(g.nome)}</td><td>${int(Math.round(g.meta))}</td><td>${int(g.ass)}</td><td>${int(g.pag)}</td><td>${bar(g.ating || 0)}</td><td>${int(g.naoPagos)}</td><td>${brl(g.fatPag)}</td><td>${g.vendReal} de ${g.metaVend}</td></tr>`).join('')}</tbody>
    <tfoot><tr><td>Total geral</td><td>${int(Math.round(meta))}</td><td>${int(T(g => g.ass))}</td><td>${int(pag)}</td><td>${bar(ating)}</td><td>${int(T(g => g.naoPagos))}</td><td>${brl(fat)}</td><td>${T(g => g.vendReal)} de ${T(g => g.metaVend)}</td></tr></tfoot></table></div>
    ${engaj(L, T(g => g.vendReal), T(g => g.metaVend))}
    <section class="top ed" id="ed"></section>
    <section class="top"><div class="toph"><h2>Top 10 vendedores</h2>
      <div class="seg" role="group" aria-label="Ordenar ranking"><button id="tq" aria-pressed="true">Por pagamentos</button><button id="tf" aria-pressed="false">Por faturado</button><button id="ta" aria-pressed="false">Por assinaturas</button></div></div>
      <ol id="topl"></ol></section>
    <p class="hint">Pendências por status: ${d.PEND.map((s, i) => `${esc(s.replace('Proposta | ', ''))} ${st(i)}`).join(' · ')}.</p></div>`;
  const tab = n => { for (const i of [1, 2, 3, 4]) { $('v' + i).hidden = n !== i; $('tb' + i).setAttribute('aria-selected', n === i); } store.tab = n; save(); };
  for (const i of [1, 2, 3, 4]) $('tb' + i).addEventListener('click', () => tab(i));
  bindED(); renderED(); bindV2(); renderV2(); bindV3(); renderV3(); bindV4(); renderV4(); tab([2, 3, 4].includes(store.tab) ? store.tab : 1);
  $('res').hidden = false; $('pdf').disabled = false;
  const rk = new Map();
  for (const p of d.pagamentos) { if (p.ger === d.SV) continue; const v = rk.get(p.vend) || { vend: p.vend, ger: p.ger, n: 0, s: 0, a: 0 }; v.n++; v.s += p.capex; rk.set(p.vend, v); }
  for (const a of d.assinados) { if (a.ger === d.SV) continue; if (!rk.has(a.vend)) rk.set(a.vend, { vend: a.vend, ger: a.ger, n: 0, s: 0, a: 0 }); rk.get(a.vend).a++; }
  const drawTop = by => {
    const cmp = { n: (a, b) => b.n - a.n || b.s - a.s, s: (a, b) => b.s - a.s || b.n - a.n, a: (a, b) => b.a - a.a || b.n - a.n || b.s - a.s }[by];
    const arr = [...rk.values()].sort(cmp).slice(0, 10);
    const main = v => by === 'n' ? int(v.n) + ' pag.' : by === 's' ? brl(v.s) : int(v.a) + ' assin.';
    const sub = v => by === 'n' ? `${brl(v.s)} · ${int(v.a)} assin.` : by === 's' ? `${int(v.n)} pagamentos · ${int(v.a)} assin.` : `${int(v.n)} pag. · ${brl(v.s)}`;
    const mx = arr.length ? arr[0][by] : 1;
    $('topl').innerHTML = arr.map((v, i) => `<li><span class="pos">${i + 1}</span><div class="who"><b>${esc(v.vend)}</b><small>${esc(v.ger)}</small><i><b style="width:${Math.max(2, v[by] / mx * 100)}%"></b></i></div>
      <div class="nums"><strong>${main(v)}</strong><small>${sub(v)}</small></div></li>`).join('');
    $('tq').setAttribute('aria-pressed', by === 'n'); $('tf').setAttribute('aria-pressed', by === 's'); $('ta').setAttribute('aria-pressed', by === 'a');
  };
  $('tq').addEventListener('click', () => drawTop('n')); $('tf').addEventListener('click', () => drawTop('s')); $('ta').addEventListener('click', () => drawTop('a'));
  drawTop('n');
  $('baixar').addEventListener('click', download);
  $('res').scrollIntoView({ behavior: matchMedia('(prefers-reduced-motion: reduce)').matches ? 'auto' : 'smooth', block: 'start' });
}

function gauge(v, r, lbl = 'da meta', cls0 = 'gauge') {
  const pt = f => { const a = Math.PI * (1 - Math.min(Math.max(f, 0), 1)); return [100 + 80 * Math.cos(a), 100 - 80 * Math.sin(a)]; };
  const arc = 'M20 100 A80 80 0 0 1 180 100';
  let mk = '';
  if (r != null) { const a = Math.PI * (1 - Math.min(r, 1)), x1 = 100 + 64 * Math.cos(a), y1 = 100 - 64 * Math.sin(a), x2 = 100 + 98 * Math.cos(a), y2 = 100 - 98 * Math.sin(a);
    mk = `<line x1="${x1.toFixed(1)}" y1="${y1.toFixed(1)}" x2="${x2.toFixed(1)}" y2="${y2.toFixed(1)}" class="gm"/><text x="${x2.toFixed(1)}" y="${(y2 - 4).toFixed(1)}" class="gl" text-anchor="${r < .4 ? 'end' : r > .6 ? 'start' : 'middle'}">ritmo ${Math.round(r * 100)}%</text>`; }
  const cls = r == null || v >= r ? 'gv ok' : 'gv lo';
  return `<svg class="${cls0}" viewBox="-20 -22 240 140" role="img" aria-label="Meta atingida: ${Math.round(v * 100)}%">
    <path d="${arc}" class="gb" pathLength="100"/><path d="${arc}" class="${cls}" pathLength="100" stroke-dasharray="${Math.min(v, 1) * 100} 100"/>${mk}
    <text x="100" y="88" class="gp" text-anchor="middle">${Math.round(v * 100)}%</text><text x="100" y="108" class="gs" text-anchor="middle">${lbl}</text>
    <text x="20" y="116" class="gs" text-anchor="middle">0</text><text x="180" y="116" class="gs" text-anchor="middle">100%</text></svg>`;
}

async function download() {
  const m = $('dlmsg'); m.textContent = '';
  let dl = null; try { dl = await window.claude?.use?.('downloads'); } catch (e) {}
  if (dl) {
    try { await dl.save({ filename: lastName, data: lastBlob }); m.textContent = 'Planilha salva.'; }
    catch (e) { m.textContent = e?.code === 'declined' ? 'Download cancelado.' : e?.code === 'rate_limited' ? 'Já há uma confirmação aberta. Tente de novo em instantes.' : 'Não foi possível baixar aqui. Abra esta página no claude.ai, em um computador.'; }
    return;
  }
  const a = document.createElement('a'); a.href = URL.createObjectURL(lastBlob); a.download = lastName; document.body.appendChild(a); a.click(); a.remove();
  m.textContent = window.claude ? 'Se o download não começou, abra esta página no claude.ai, em um computador.' : 'Download iniciado. Confira a pasta de downloads do navegador.';
}

// ===== Janela 2: faturamento, assinaturas e atendentes =====
const FERIADOS_PADRAO = '2026-01-01, 2026-02-16, 2026-02-17, 2026-04-03, 2026-04-21, 2026-05-01, 2026-06-04, 2026-09-07, 2026-10-12, 2026-11-02, 2026-11-15, 2026-11-20, 2026-12-25, 2027-01-01, 2027-02-08, 2027-02-09, 2027-03-26, 2027-04-21, 2027-05-01, 2027-05-27, 2027-09-07, 2027-10-12, 2027-11-02, 2027-11-15, 2027-11-20, 2027-12-25';
store.fatBase2 ??= 'ass';
const FAT_DEF = { metaGeral: 22000000, atendentes: [{ nome: 'THAIS', meta: 11440000, on: true }, { nome: 'GUSTAVO', meta: 10560000, on: true }],
  carteira: { 'CARLOS EDUARDO DE LIMA': 'THAIS', 'JESSICA ANDRADE DA GAMA': 'THAIS', 'LARISSA ALVES GARCIA': 'THAIS', 'GABRIEL CARMO AZZOLIN': 'THAIS', 'ANTONIO LUIZ MACCI': 'GUSTAVO', 'JOAO VITOR KLAUS': 'GUSTAVO', 'EDUARDO LUIZ DOS SANTOS': 'GUSTAVO', 'HADASSA ROCHA': 'GUSTAVO' },
  pct: { 'CARLOS EDUARDO DE LIMA': .146, 'JESSICA ANDRADE DA GAMA': .138, 'LARISSA ALVES GARCIA': .186, 'GABRIEL CARMO AZZOLIN': .012, 'ANTONIO LUIZ MACCI': .122, 'JOAO VITOR KLAUS': .173, 'EDUARDO LUIZ DOS SANTOS': .15, 'HADASSA ROCHA': .074 } };
let lastD = null, lastCfg = null, lastRef = null, per = {};

function fatCfg(m, d) {
  const c = monthCfg(m);
  if (!c.fat) {
    const prev = Object.keys(store.months).filter(k => k < m && store.months[k].fat).sort().pop();
    const p = prev ? store.months[prev].fat : null;
    c.fat = JSON.parse(JSON.stringify(p || FAT_DEF));
    save();
  }
  if (!c.fat.v2) { // aplica as metas reais enviadas pelo Heitor a configurações vazias
    if (!+c.fat.metaGeral && c.fat.atendentes.every(a => !+a.meta)) { const D = JSON.parse(JSON.stringify(FAT_DEF)); c.fat.metaGeral = D.metaGeral; c.fat.atendentes = D.atendentes; c.fat.carteira = { ...c.fat.carteira, ...D.carteira }; }
    c.fat.pct ||= { ...FAT_DEF.pct }; c.fat.v2 = 1; save();
  }
  // carteira: completa gerentes sem atendente com o mais comum na base de vendedores
  if (d && vends) {
    const cnt = {};
    for (const r of vends) { const g = String(r['Gerente'] ?? '').trim(), a = String(r['Atendente'] ?? '').trim().toUpperCase(); if (!g || !a || /^#N/.test(g) || /^#N/.test(a)) continue; (cnt[g] ||= {})[a] = (cnt[g][a] || 0) + 1; }
    for (const g of d.metas.map(x => x.nome)) if (!(g in c.fat.carteira)) { const o = cnt[g]; c.fat.carteira[g] = o ? Object.entries(o).sort((a, b) => b[1] - a[1])[0][0] : ''; }
    save();
  }
  return c.fat;
}

const isoD = dt => `${dt.getUTCFullYear()}-${String(dt.getUTCMonth() + 1).padStart(2, '0')}-${String(dt.getUTCDate()).padStart(2, '0')}`;
// Feriados nacionais calculados para qualquer ano (fixos + Carnaval, Sexta-feira Santa e Corpus Christi)
function feriadosNac(y) {
  const a = y % 19, b = Math.floor(y / 100), c = y % 100, d = Math.floor(b / 4), e = b % 4, f = Math.floor((b + 8) / 25), g = Math.floor((b - f + 1) / 3),
    h = (19 * a + b - d - g + 15) % 30, i = Math.floor(c / 4), k = c % 4, l = (32 + 2 * e + 2 * i - h - k) % 7, m = Math.floor((a + 11 * h + 22 * l) / 451),
    mes = Math.floor((h + l - 7 * m + 114) / 31), dia = ((h + l - 7 * m + 114) % 31) + 1, pascoa = Date.UTC(y, mes - 1, dia), D = 86400000;
  const s = new Set(['01-01', '04-21', '05-01', '09-07', '10-12', '11-02', '11-15', '11-20', '12-25'].map(x => `${y}-${x}`));
  for (const off of [-48, -47, -2, 60]) s.add(isoD(new Date(pascoa + off * D)));
  return s;
}
const PRESET_DU = {};
function duOverrides(m) { const c = monthCfg(m); if (!c.du) { c.du = { ...(PRESET_DU[m] || {}) }; save(); }
  if (!c.duV2) { if (m === '2026-12' && c.du['2026-12-31'] === false && Object.keys(c.du).length === 1) delete c.du['2026-12-31']; c.duV2 = 1; save(); } // dezembro/26 tem 22 dias úteis
  return c.du; }
function isUtil(dt) {
  const iso = isoD(dt);
  const w = dt.getUTCDay(); return w !== 0 && w !== 6 && !feriadosNac(dt.getUTCFullYear()).has(iso);
}
function diasUteis(y, mo, ate) {
  const dim = new Date(Date.UTC(y, mo, 0)).getUTCDate(); let tot = 0, pas = 0;
  for (let dd = 1; dd <= dim; dd++) { if (!isUtil(new Date(Date.UTC(y, mo - 1, dd)))) continue; tot++; if (ate != null && dd <= ate) pas++; }
  return { tot, pas: ate == null ? tot : pas };
}
function calendario(y, mo) {
  const dim = new Date(Date.UTC(y, mo, 0)).getUTCDate(), first = new Date(Date.UTC(y, mo - 1, 1)).getUTCDay(), nat = feriadosNac(y);
  const cells = Array.from({ length: first }, () => '<span></span>');
  for (let dd = 1; dd <= dim; dd++) {
    const dt = new Date(Date.UTC(y, mo - 1, dd)), iso = isoD(dt), u = isUtil(dt), w = dt.getUTCDay();
    const tag = nat.has(iso) ? 'feriado' : (w === 0 || w === 6) ? 'fim de semana' : '';
    cells.push(`<span class="cd ${u ? 'u' : 'n'}" title="${tag || 'dia útil'}">${dd}${tag === 'feriado' ? '<small>fer.</small>' : ''}</span>`);
  }
  return `<div class="cal">${['D', 'S', 'T', 'Q', 'Q', 'S', 'S'].map(x => `<b>${x}</b>`).join('')}${cells.join('')}</div>`;
}

function renderV2() {
  const D0 = lastD, cfg = lastCfg; if (!D0) return;
  const [y, mo] = cfg.month.split('-').map(Number);
  const F = fatCfg(cfg.month, D0), base = store.fatBase2;
  const ref = lastRef, inMonth = ref && ref.getUTCFullYear() === y && ref.getUTCMonth() === mo - 1;
  // período escolhido (padrão: mês inteiro)
  const dim = new Date(Date.UTC(y, mo, 0)).getUTCDate();
  if (per.m !== cfg.month) per = { m: cfg.month, de: 1, ate: dim };
  const de = per.de, ate = per.ate, custom = de !== 1 || ate !== dim;
  const inP = dt => !!dt && dt.getUTCDate() >= de && dt.getUTCDate() <= ate;
  const d = { ...D0, assinados: D0.assinados.filter(p => inP(p.ass)), pagamentos: D0.pagamentos.filter(p => inP(p.pag)) };
  const refDay = inMonth ? ref.getUTCDate() : (ref && ref > new Date(Date.UTC(y, mo - 1, 1)) ? dim : 0);
  const duR = (a, b) => { let n = 0; for (let dd = a; dd <= b; dd++) if (isUtil(new Date(Date.UTC(y, mo - 1, dd)))) n++; return n; };
  const duMes = duR(1, dim);
  const du = { tot: custom ? duR(de, ate) : duMes, pas: duR(de, Math.min(ate, refDay)) }; du.pas = Math.min(du.pas, du.tot); const frac = duMes ? du.tot / duMes : 1;
  const f2 = n => String(n).padStart(2, '0'), perTxt = `${f2(de)}/${f2(mo)} a ${f2(ate)}/${f2(mo)}`;
  const rit = du.tot && du.pas < du.tot ? du.pas / du.tot : null;
  // projeção: não conta o dia de hoje (dia ainda em andamento)
  const hj = new Date(), hojeBase = inMonth && ref.getUTCDate() === hj.getDate() && mo === hj.getMonth() + 1 && y === hj.getFullYear();
  const pcut = Math.min(ate, hojeBase ? refDay - 1 : refDay), duP = pcut >= de ? duR(de, pcut) : 0;
  const proj = v => duP ? v / duP * du.tot : v;
  const isDU = dt => !!dt && isUtil(dt);
  // valores só de dias úteis (base da projeção)
  const okCut = dt => !!dt && dt.getUTCDate() <= pcut;
  const fatDU = gs => (base === 'pag' ? d.pagamentos.filter(p => gs(p.ger) && okCut(p.pag)).reduce((a, p) => a + p.capex, 0) : d.assinados.filter(p => gs(p.ger) && okCut(p.ass)).reduce((a, p) => a + p.total, 0)); // até ontem
  const fatOf = gs => (base === 'pag' ? d.pagamentos.filter(p => gs(p.ger)).reduce((a, p) => a + p.capex, 0) : d.assinados.filter(p => gs(p.ger)).reduce((a, p) => a + p.total, 0));
  const assOf = gs => d.assinados.filter(p => gs(p.ger)), pendOf = gs => d.pendencias.filter(p => gs(p.ger)).reduce((a, p) => a + p.total, 0);
  const all = () => true, fat = fatOf(all), ass = assOf(all), assV = ass.reduce((a, p) => a + p.total, 0), pend = pendOf(all);
  const fdu = fatDU(all), meta = (+F.metaGeral || 0) * frac, at = meta ? fat / meta : 0, pf = proj(fdu), assDU = ass.filter(p => okCut(p.ass)).length;
  const baseTxt = base === 'pag' ? 'dos pagamentos F1' : 'das assinaturas';
  const refTxt = `${f2(Math.max(de, Math.min(ate, refDay)))}/${f2(mo)}`;
  const atends = F.atendentes.filter(a => a.nome.trim());
  const cards = atends.filter(a => a.on).map(a => {
    const gs = g => F.carteira[g] === a.nome, f = fatOf(gs), as = assOf(gs), m = (+a.meta || 0) * frac, ger = Object.keys(F.carteira).filter(gs);
    return `<article class="ac"><div class="ach"><h3>${esc(a.nome)}</h3><span class="hint">${ger.length} gerente${ger.length === 1 ? '' : 's'}</span></div>
      ${gauge(m ? f / m : 0, rit, 'da meta', 'gauge sm')}
      <dl><div><dt>Faturado</dt><dd>${brl(f)}</dd></div><div><dt>Meta</dt><dd>${m ? brl(m) : 'não definida'}</dd></div>
      <div><dt>Projeção ${custom ? 'do período' : 'do mês'}</dt><dd>${brl(proj(fatDU(gs)))}${m ? ` · ${Math.round(proj(fatDU(gs)) / m * 100)}%` : ''}</dd></div>
      <div><dt>Assinaturas</dt><dd>${int(as.length)} · ${brl(as.reduce((s, p) => s + p.total, 0))}</dd></div>
      <div><dt>Ticket médio</dt><dd>${brl(as.length ? as.reduce((s, p) => s + p.total, 0) / as.length : 0)}</dd></div>
      <div><dt>Em pendências</dt><dd>${brl(pendOf(gs))}</dd></div></dl>
      ${ger.length ? `<table class="gt"><thead><tr><th>Gerente</th><th>Meta</th><th>Faturado</th><th>%</th></tr></thead><tbody>${ger.map(g => { const mg = (F.pct[g] || 0) * meta, fg = fatOf(x => x === g); return `<tr><td>${esc(g)}</td><td>${mg ? brl(mg) : '-'}</td><td>${brl(fg)}</td><td>${mg ? Math.round(fg / mg * 100) + '%' : '-'}</td></tr>`; }).join('')}</tbody></table>` : '<p class="ger">Nenhum gerente na carteira</p>'}
      ${m && meta && Math.abs(ger.reduce((s2, g) => s2 + (F.pct[g] || 0), 0) * meta - m) > 1000 * frac ? `<p class="ger">A soma das metas dos gerentes (${brl(ger.reduce((s2, g) => s2 + (F.pct[g] || 0), 0) * meta)}) é diferente da meta individual (${brl(m)}).</p>` : ''}</article>`;
  }).join('');
  lastV2 = { fat, meta, at, pf, rit, du, duP, fdu, ass: ass.length, assV, pend, pendN: d.pendencias.length, custom, perTxt,
    atd: atends.filter(a => a.on).map(a => { const gs = g => F.carteira[g] === a.nome; return { nome: a.nome, f: fatOf(gs), m: (+a.meta || 0) * frac, pj: proj(fatDU(gs)) }; }) };
  const semCart = d.metas.map(x => x.nome).filter(g => !atends.some(a => a.nome === F.carteira[g]));
  $('v2').innerHTML = `
    <div class="per"><b>Período</b>
      <label>De<input type="date" id="pde" min="${cfg.month}-01" max="${cfg.month}-${f2(dim)}" value="${cfg.month}-${f2(de)}"></label>
      <label>Até<input type="date" id="pate" min="${cfg.month}-01" max="${cfg.month}-${f2(dim)}" value="${cfg.month}-${f2(ate)}"></label>
      <button id="pall" ${custom ? '' : 'disabled'}>Mês inteiro</button>
      <span class="hint">${custom ? `Mostrando ${perTxt}: ${du.tot} dias úteis. As metas ficam proporcionais a esses dias (${Math.round(frac * 100)}% da meta do mês). Pendências mostram a situação atual.` : `Mês inteiro: ${duMes} dias úteis (cálculo automático).`}</span></div>
    <div class="hero">${gauge(at, rit, 'da meta')}
      <div><h2>${custom ? `${perTxt} · ` : ''}${meta ? `Faturamento: ${brl(fat)} de ${brl(meta)} (${Math.round(at * 100)}%)` : `Faturamento: ${brl(fat)}`}</h2>
      <p class="hint">${meta ? '' : '<b class="down">Defina a meta de faturamento na configuração abaixo.</b> '}Faturado = valor ${baseTxt} ${custom ? 'do período' : 'do mês'}. ${rit != null && meta ? `Ritmo esperado até ${esc(refTxt)}, pelos dias úteis: ${Math.round(rit * 100)}% (${brl(meta * rit)}). ${at >= rit ? `<b class="up">Acima do ritmo em ${brl(fat - meta * rit)}.</b>` : `<b class="down">Faltam ${brl(meta * rit - fat)} para o ritmo.</b>`} ` : ''}Projeção ${custom ? 'para o período' : 'do mês'} (média por dia útil × ${du.tot} dias úteis): <b>${brl(pf)}</b>${meta ? ` (${Math.round(pf / meta * 100)}% da meta)` : ''}.</p></div></div>
    <div class="kpis">
      <div class="kpi"><span>Assinaturas ${custom ? 'no período' : 'no mês'}</span><strong>${int(ass.length)}</strong><em>${brl(assV)}</em></div>
      <div class="kpi"><span>Ticket médio</span><strong>${brl(ass.length ? assV / ass.length : 0)}</strong><em>por assinatura ${custom ? 'no período' : 'no mês'}${(() => { const pn = d.pendencias.length; return pn ? ` · pendências ${brl(pend / pn)}` : ''; })()}</em></div>
      <div class="kpi"><span>Projeção de faturamento${custom ? ' no período' : ''}</span><strong>${brl(pf)}</strong><em>média de ${brl(duP ? fdu / duP : 0)} por dia útil (${duP} dias úteis até ${f2(Math.max(pcut, 0))}/${f2(mo)}) × ${du.tot} · ${int(Math.round(proj(assDU)))} assinaturas</em></div>
      <div class="kpi"><span>Dias úteis</span><strong>${du.pas} de ${du.tot}</strong><em>faltam ${du.tot - du.pas} dias úteis</em></div>
      <div class="kpi"><span>Valor em pendências</span><strong>${brl(pend)}</strong><em>${meta ? `faturado + pendências = ${Math.round((fat + pend) / meta * 100)}% da meta` : `${int(d.pendencias.length)} propostas`}</em></div>
    </div>
    ${dailyTable(d, y, mo, isDU, du, inMonth ? ref : null, de, ate, pf)}
    <section class="top"><div class="toph"><h2>Meta por atendente</h2>
      <div class="chips" role="group" aria-label="Atendentes exibidos">${atends.map((a, i) => `<label class="chip"><input type="checkbox" data-on="${F.atendentes.indexOf(a)}" ${a.on ? 'checked' : ''}> ${esc(a.nome)}</label>`).join('')}</div></div>
      ${semCart.length ? `<p class="warn">Gerente(s) fora da carteira de qualquer atendente: ${semCart.map(esc).join(', ')}.</p>` : ''}
      <div class="acs">${cards || '<p class="hint">Nenhum atendente selecionado.</p>'}</div></section>
    <details class="cfg" ${F._open ? 'open' : ''}><summary>Configuração das metas de faturamento</summary>
      <div class="row"><label>Meta geral de faturamento (R$)<input type="number" id="fmg" min="0" step="1000" value="${+F.metaGeral || ''}"></label>
        <label>Faturado considera<select id="fbase"><option value="pag" ${base === 'pag' ? 'selected' : ''}>Pagamentos F1 do mês</option><option value="ass" ${base === 'ass' ? 'selected' : ''}>Assinaturas do mês</option></select></label>
        <span class="hint">Soma das metas dos atendentes: ${brl(atends.reduce((s, a) => s + (+a.meta || 0), 0))}</span></div>
      <h3>Atendentes</h3>
      <div class="scroll"><table class="metas"><thead><tr><th>Atendente</th><th>Meta de faturamento (R$)</th><th></th></tr></thead><tbody>
      ${F.atendentes.map((a, i) => `<tr><td><input type="text" id="an${i}" data-ai="${i}" data-k="nome" value="${esc(a.nome)}" aria-label="Atendente"></td><td><input type="number" id="am${i}" data-ai="${i}" data-k="meta" min="0" step="1000" value="${+a.meta || ''}" aria-label="Meta de ${esc(a.nome)}"></td><td><button class="x" data-adel="${i}">Remover</button></td></tr>`).join('')}
      </tbody></table></div><div class="row"><button id="addA">Adicionar atendente</button></div>
      <h3>Carteira dos atendentes</h3>
      <div class="scroll"><table class="metas"><thead><tr><th>Gerente</th><th>% do gerente sob a meta</th><th>Atendente</th></tr></thead><tbody>
      ${Object.keys(F.carteira).sort().map(g => `<tr><td>${esc(g)}</td><td><input type="number" id="pg${esc(g).replace(/\W/g, '')}" data-pg="${esc(g)}" step="0.1" min="0" value="${+((F.pct[g] || 0) * 100).toFixed(2)}" aria-label="% de ${esc(g)}"></td><td><select data-cg="${esc(g)}" aria-label="Atendente de ${esc(g)}"><option value="">(nenhum)</option>${atends.map(a => `<option ${F.carteira[g] === a.nome ? 'selected' : ''}>${esc(a.nome)}</option>`).join('')}</select></td></tr>`).join('')}
      </tbody></table></div>
      <h3>Dias úteis de ${esc(MESES[mo - 1])}: ${du.tot}</h3>
      <p class="hint">Calculado automaticamente: segunda a sexta, sem os feriados nacionais (1/1, Sexta-feira Santa, 21/4, 1/5, 7/9, 12/10, 2/11, 15/11, 20/11 e 25/12) e sem os dias em que os bancos não abrem (segunda e terça de Carnaval e Corpus Christi).</p>
      ${calendario(y, mo)}
    </details>`;
}

function dailyTable(d, y, mo, isDU, du, ref, de, ate, pf) {
  const dim = new Date(Date.UTC(y, mo, 0)).getUTCDate(), rows = [];
  for (let dd = de; dd <= ate; dd++) {
    const dt = new Date(Date.UTC(y, mo - 1, dd));
    if (isDU(dt) || !rows.length) rows.push({ ini: dd, fim: dd, n: 0, v: 0 }); else rows[rows.length - 1].fim = dd;
  }
  const useP = store.fatBase2 === 'pag';
  for (const x of (useP ? d.pagamentos : d.assinados)) {
    const dt = useP ? x.pag : x.ass; if (!dt) continue; const dd = dt.getUTCDate();
    const r = rows.find(r => dd >= r.ini && dd <= r.fim); if (r) { r.n++; r.v += useP ? x.capex : x.total; }
  }
  const N = du.tot, cut = ref ? ref.getUTCDate() : dim, el = rows.filter(r => r.ini <= cut).length;
  const lbl = r => { const f = n => String(n).padStart(2, '0'); const m = f(mo); return r.ini === r.fim ? `${f(r.ini)}/${m}/${y}` : Array.from({ length: r.fim - r.ini + 1 }, (_, k) => `${f(r.ini + k)}/${m}`).join(' - '); };
  let an = 0, av = 0; const tk = [];
  const body = rows.map((r, i) => {
    const past = r.ini <= cut; if (past) { an += r.n; av += r.v; if (r.n) tk.push(r.v / r.n); }
    const pr = av / (i + 1) * N;
    return `<tr class="${past ? '' : 'fut'}"><td>${esc(lbl(r))}</td><td>${past ? int(r.n) : ''}</td><td>${int(an)}</td><td>${past ? brl(r.v) : ''}</td><td>${brl(av)}</td><td>${past && r.n ? brl(r.v / r.n) : ''}</td><td>${brl(pr)}</td></tr>`;
  }).join('');
  const tkm = tk.length ? tk.reduce((a, b) => a + b, 0) / tk.length : 0;
  return `<section class="top"><div class="toph"><h2>Desenvolvimento dia a dia</h2><span class="hint">Sábados, domingos e feriados entram na linha do último dia útil. Projeção da linha = acumulado ÷ linhas até ela × ${N} dias úteis. O total não conta o dia de hoje.</span></div>
    <div class="scroll"><table class="daily"><thead><tr><th>Dia</th><th>Assinaturas</th><th>Ass. acumulado</th><th>Faturado no dia</th><th>Fat. acumulado</th><th>TKM</th><th>Projeção</th></tr></thead>
    <tbody>${body}</tbody><tfoot><tr><td>Total</td><td>${int(an)}</td><td>-</td><td>-</td><td>${brl(av)}</td><td>${brl(tkm)}</td><td>${brl(pf)}</td></tr></tfoot></table></div></section>`;
}

function bindV2() {
  const v = $('v2');
  const F = () => fatCfg(lastCfg.month);
  v.addEventListener('change', e => {
    const t = e.target;
    if (t.id === 'pde' || t.id === 'pate') {
      const v = +(t.value || '').slice(8, 10); if (!v) return;
      if (t.id === 'pde') per.de = v; else per.ate = v;
      if (per.de > per.ate) { if (t.id === 'pde') per.ate = per.de; else per.de = per.ate; }
      renderV2(); return;
    }
    const f = F(); f._open = true;
    if (t.dataset.on != null) f.atendentes[+t.dataset.on].on = t.checked;
    else if (t.id === 'fmg') f.metaGeral = +t.value || 0;
    else if (t.id === 'fbase') store.fatBase2 = t.value;
    else if (t.dataset.pg != null) f.pct[t.dataset.pg] = (+t.value || 0) / 100;
    else if (t.dataset.ai != null) { const a = f.atendentes[+t.dataset.ai];
      if (t.dataset.k === 'nome') { const nv = t.value.trim().toUpperCase(); for (const g in f.carteira) if (f.carteira[g] === a.nome) f.carteira[g] = nv; a.nome = nv; } else a.meta = +t.value || 0; }
    else if (t.dataset.cg != null) f.carteira[t.dataset.cg] = t.value;
    else return;
    if (t.dataset.on != null) f._open = !!f._open;
    save(); renderV2();
  });
  v.addEventListener('click', e => {
    const t = e.target, f = F();
    if (t.id === 'pall') { per = {}; renderV2(); return; }
    if (t.id === 'addA') { f.atendentes.push({ nome: '', meta: 0, on: true }); f._open = true; save(); renderV2(); $('an' + (f.atendentes.length - 1))?.focus(); }
    else if (t.dataset.adel != null) { const a = f.atendentes.splice(+t.dataset.adel, 1)[0]; for (const g in f.carteira) if (f.carteira[g] === a.nome) f.carteira[g] = ''; f._open = true; save(); renderV2(); }
  });
  v.addEventListener('toggle', e => { if (e.target.classList?.contains('cfg')) { F()._open = e.target.open; save(); } }, true);
}

// eventos
for (const n of [1, 2, 3]) {
  const inp = $('f' + n), d = $('d' + n);
  inp.addEventListener('change', () => onFile(n, inp.files[0]));
  $('rm' + n).addEventListener('click', e => { e.preventDefault(); e.stopPropagation(); clearFile(n); });
  d.addEventListener('dragover', e => { e.preventDefault(); d.classList.add('over'); });
  d.addEventListener('dragleave', () => d.classList.remove('over'));
  d.addEventListener('drop', e => { e.preventDefault(); d.classList.remove('over'); onFile(n, e.dataTransfer.files[0]); });
}
$('mes').addEventListener('change', () => { if (curMonth()) onMonth(); });
$('payFrom').addEventListener('change', () => { monthCfg(curMonth()).payFrom = $('payFrom').value; save(); });
$('metaGeral').addEventListener('input', () => { monthCfg(curMonth()).metaGeral = +$('metaGeral').value || 0; save(); });
$('mt').addEventListener('change', e => {
  const t = e.target, i = t.dataset.i; if (i == null) return;
  const g = monthCfg(curMonth()).gerentes[i];
  if (t.dataset.k === 'nome') g.nome = t.value.trim().toUpperCase(); else if (t.dataset.k === 'pct') g.pct = (+t.value || 0) / 100; else g.vend = +t.value || 0;
  save(); renderMetas();
});
$('mt').addEventListener('click', e => { const i = e.target.dataset.del; if (i == null) return; monthCfg(curMonth()).gerentes.splice(+i, 1); save(); renderMetas(); });
$('addG').addEventListener('click', () => { monthCfg(curMonth()).gerentes.push({ nome: '', pct: 0, vend: 0 }); save(); renderMetas(); $('gn' + (monthCfg(curMonth()).gerentes.length - 1)).focus(); });
$('go').addEventListener('click', generate);

// início: mês atual
const now = new Date();
$('mes').value = `${now.getFullYear()}-${String(now.getMonth() + 1).padStart(2, '0')}`;
onMonth();

function engaj(L, tr, tm) {
  const rows = L.filter(g => g.metaVend || g.vendReal).map(g => ({ nome: g.nome, r: g.vendReal || 0, m: g.metaVend || 0 }))
    .sort((a, b) => a.nome.localeCompare(b.nome, 'pt-BR'));
  const pc = x => x.m ? x.r / x.m : 0;
  const line = (x, tot) => { const p = pc(x), w = Math.min(100, p * 100), ok = p >= 1;
    return `<tr${tot ? ' class="tot"' : ''}><td>${esc(x.nome)}</td><td class="en">${x.r} de ${x.m}</td><td class="eb"><div class="b2" title="${Math.round(p * 100)}% atingido${ok ? '' : `, faltam ${x.m - x.r}`}"><i style="width:${w.toFixed(1)}%"></i>${ok ? '' : `<u style="width:${(100 - w).toFixed(1)}%"></u>`}</div></td><td class="p ${ok ? 'ok' : 'lo'}">${Math.round(p * 100)}%</td></tr>`; };
  return `<section class="top eng"><div class="toph"><h2>Engajamento de vendedores por gerente</h2><span class="hint">Vendedores que assinaram no mês ÷ meta de vendedores. Verde = atingido, laranja = o que falta para 100%.</span></div>
    <div class="scroll"><table class="eng3"><thead><tr><th>Gerente</th><th>Engajados</th><th>Engajamento</th><th>%</th></tr></thead>
    <tbody>${rows.map(x => line(x)).join('')}</tbody><tfoot>${line({ nome: 'Total geral', r: tr, m: tm }, 1)}</tfoot></table></div></section>`;
}

// ===== Janela 3: desenvolvimento diário (assinaturas por hora) =====
let dd = { m: null, dia: null };
const SLOTS1 = ['9 → 10', '10 → 11', '11 → 12', '12 → 13', '13 → 14', '14 → 15', '15 → 16', '16 → 17', '17 → 18'];
const SLOTS2 = ['Início → 10', '10 → 11', '11 → 12', '12 → 13', '13 → 14', '14 → 15', '15 → 16', '16 → 17', '17 → 18', '18 → fim'];
const slot1 = h => Math.min(8, Math.max(0, h - 9)); // antes das 10h entra na 1ª hora; depois das 17h, na última
const slot2 = h => Math.min(9, Math.max(0, h - 9));
function renderV3() {
  const D = lastD, cfg = lastCfg; if (!D) return;
  const [y, mo] = cfg.month.split('-').map(Number), dim = new Date(Date.UTC(y, mo, 0)).getUTCDate();
  let ref = lastRef; for (const a of D.assinados) if (!ref || a.ass > ref) ref = a.ass;
  const refIn = ref && ref.getUTCFullYear() === y && ref.getUTCMonth() === mo - 1;
  if (dd.m !== cfg.month) dd = { m: cfg.month, dia: refIn ? ref.getUTCDate() : dim };
  const dia = dd.dia, key = `${cfg.month}-${String(dia).padStart(2, '0')}`;
  store.ddTot = store.ddTot || {};
  const tot = Math.max(0, +(store.ddTot[key] ?? store.ddTotLast ?? 60) || 0);
  const doDia = D.assinados.filter(a => a.ass.getUTCDate() === dia);
  const inicio = D.assinados.filter(a => a.ass.getUTCDate() < dia).length;
  // peso de cada hora: como as assinaturas se distribuíram nos dias úteis anteriores do mês
  const fer = feriadosNac(y), w = Array(9).fill(0);
  for (const a of D.assinados) { const t = a.ass, wd = t.getUTCDay(); if (t.getUTCDate() < dia && wd > 0 && wd < 6 && !fer.has(isoD(t))) w[slot1(t.getUTCHours())]++; }
  const wt = w.reduce((a, b) => a + b, 0), share = wt ? w.map(v => v / wt) : w.map(() => 1 / 9);
  let cs = 0; const metaAc = share.map(v => { cs += v; return Math.round(tot * cs); });
  const ppta = metaAc.map((v, i) => v - (i ? metaAc[i - 1] : 0));
  const real = Array(9).fill(0); for (const a of doDia) real[slot1(a.ass.getUTCHours())]++;
  // até onde a base já chegou
  const refDia = refIn ? ref.getUTCDate() : (ref && ref > new Date(Date.UTC(y, mo - 1, 1)) ? 99 : 0);
  const done = i => dia < refDia || (dia === refDia && (i === 0 || ref.getUTCHours() >= 9 + i));
  let acc = inicio;
  const rows1 = SLOTS1.map((h, i) => { acc += real[i]; const m = inicio + metaAc[i], ok = acc >= m, dn = done(i);
    return `<tr${dn ? '' : ' class="fut"'}><td>${i + 1}º</td><td>${h}</td><td>${int(m)}</td><td>${ppta[i]}</td><td>${real[i]}</td><td class="at ${dn ? (ok ? 'ok' : 'lo') : ''}">${int(acc)}</td></tr>`; }).join('');
  const feito = doDia.length, falta = Math.max(0, tot - feito);
  lastV3 = { dia, mo, feito, tot, falta, inicio };
  const dateIn = id => `<input type="date" id="${id}" class="ddd" min="${cfg.month}-01" max="${cfg.month}-${dim}" value="${key}" aria-label="Dia">`;
  // por atendente
  const F = fatCfg(cfg.month, D), ats = F.atendentes.map(a => a.nome).filter(Boolean);
  const grid = SLOTS2.map(() => ats.map(() => 0)), semAt = Array(10).fill(0);
  for (const a of doDia) { const j = ats.indexOf(F.carteira[a.ger]), s2 = slot2(a.ass.getUTCHours()); if (j < 0) semAt[s2]++; else grid[s2][j]++; }
  const nSem = semAt.reduce((a, b) => a + b, 0), colT = j => grid.reduce((a, r) => a + r[j], 0);
  const med = r => ats.length ? r.reduce((a, b) => a + b, 0) / ats.length : 0, f1 = v => v.toLocaleString('pt-BR', { maximumFractionDigits: 1 });
  $('v3').innerHTML = `
    <div class="ddh"><h2>${String(dia).padStart(2, '0')}/${String(mo).padStart(2, '0')}: ${int(feito)} de ${int(tot)} assinaturas do dia</h2>
      <p class="hint">${falta ? `Faltam <b>${int(falta)}</b> para a meta do dia.` : '<b class="up">Meta do dia batida.</b>'} Base atualizada até ${ref ? `${String(ref.getUTCDate()).padStart(2, '0')}/${String(ref.getUTCMonth() + 1).padStart(2, '0')} às ${String(ref.getUTCHours()).padStart(2, '0')}:${String(ref.getUTCMinutes()).padStart(2, '0')}` : '—'}.</p></div>
    <section class="top"><div class="scroll"><table class="ddt">
      <thead><tr class="tt"><th colspan="6">Desenvolvimento diário · ${dateIn('ddDia')}<span class="ini">Início do dia <b>${int(inicio)}</b></span></th></tr>
      <tr><th colspan="2">Hora</th><th>Meta</th><th>Ppta P/H</th><th>Ass P/H</th><th>Atingido</th></tr></thead>
      <tbody>${rows1}</tbody>
      <tfoot><tr><td colspan="2"></td><td class="lb">Total dia</td><td><input type="number" id="ddTot" min="0" step="1" value="${tot}" aria-label="Meta de assinaturas do dia"></td><td class="lb">Faltam</td><td class="${falta ? 'lo' : 'ok'}">${int(falta)}</td></tr></tfoot></table></div>
      <p class="hint">Início do dia = assinaturas do mês até o dia anterior. Ppta P/H divide o total do dia conforme o peso de cada hora nos dias úteis anteriores do mês. Assinaturas antes das 10h entram na 1ª hora e depois das 17h, na última. Atingido fica verde quando alcança a meta da hora.</p></section>
    <section class="top"><div class="scroll"><table class="ddt">
      <thead><tr class="tt"><th colspan="${ats.length + 3}">Desenvolvimento por hora · ${dateIn('ddDia2')}</th></tr>
      <tr><th colspan="2">Hora</th>${ats.map(a => `<th>${esc(a)}</th>`).join('')}<th>Média P/H</th></tr></thead>
      <tbody>${SLOTS2.map((h, i) => `<tr><td>${i + 1}º</td><td>${h}</td>${grid[i].map(v => `<td>${v}</td>`).join('')}<td>${f1(med(grid[i]))}</td></tr>`).join('')}</tbody>
      <tfoot><tr><td colspan="2" class="lb">Total diário</td>${ats.map((a, j) => `<td>${int(colT(j))}</td>`).join('')}<td class="hl">${f1(med(ats.map((a, j) => colT(j))))}</td></tr></tfoot></table></div>
      <p class="hint">Atendente pela carteira de gerentes da aba Faturamento e atendentes. Média P/H = assinaturas da hora ÷ ${ats.length} atendente(s).${nSem ? ` ${int(nSem)} assinatura(s) do dia não pertencem a nenhuma carteira e ficaram fora desta tabela.` : ''}</p></section>`;
}
function bindV3() {
  $('v3').addEventListener('change', e => {
    const t = e.target, cfg = lastCfg; if (!cfg) return;
    if (t.classList.contains('ddd')) { if (!t.value.startsWith(cfg.month)) { t.value = `${cfg.month}-${String(dd.dia).padStart(2, '0')}`; return; } dd.dia = +t.value.slice(8, 10); renderV3(); }
    else if (t.id === 'ddTot') { store.ddTot = store.ddTot || {}; store.ddTot[`${cfg.month}-${String(dd.dia).padStart(2, '0')}`] = store.ddTotLast = Math.max(0, Math.round(+t.value || 0)); save(); renderV3(); $('ddTot').focus(); }
  });
}


// ===== Janela 4: contratos de parceria (M-2) =====
const ck = v => { const x = String(v ?? '').replace(/\D/g, ''); return x ? x.padStart(14, '0') : ''; };
const cln = v => { const x = String(v ?? '').trim(); return !x || /^#N\/?A/i.test(x) ? '' : x; };
function parcData() {
  const cfg = lastCfg, [y, mo] = cfg.month.split('-').map(Number), pv = mo === 1 ? [y - 1, 12] : [y, mo - 1];
  const mA = pv[0] * 100 + pv[1], mB = y * 100 + mo, F = fatCfg(cfg.month, lastD);
  const vmap = new Map(); for (const r of vends) { const k = ck(r.CNPJ); if (k && !vmap.has(k)) vmap.set(k, r); }
  const imap = new Map(); for (const r of integs) { const k = ck(r.CNPJ); if (k && !imap.has(k)) imap.set(k, r); }
  // integrador entra no mês da primeira assinatura (M-1 tem prioridade sobre M)
  const pop = new Map();
  for (const r of props) {
    if (/rescindido/i.test(String(r['Stage | Status'] ?? ''))) continue;
    const d = RG.toDate(r['Data de assinatura do contrato']); if (!d) continue;
    const m = d.getUTCFullYear() * 100 + d.getUTCMonth() + 1; if (m !== mA && m !== mB) continue;
    const k = ck(r['CNPJ Integrador']); if (!k) continue;
    const o = pop.get(k); if (!o || m < o.m) pop.set(k, { m, parc: cln(r['Parceiro']), nome: cln(r['Integrador']) });
  }
  // fechamento congelado do mês anterior: a lista e os atendentes ficam como foram fechados
  const keyA = `${pv[0]}-${String(pv[1]).padStart(2, '0')}`, fz = store.parcFrozen?.[keyA];
  if (fz) { for (const [k, o] of [...pop]) if (o.m === mA || fz.l[k]) pop.delete(k); for (const k in fz.l) pop.set(k, { m: mA, parc: fz.l[k].p || '', nome: fz.l[k].r || '', fa: fz.l[k].a, fc: fz.l[k].c }); }
  const rows = [...pop].map(([k, o]) => {
    const v = vmap.get(k) || {}, i = imap.get(k), ger = cln(v.Gerente).toUpperCase();
    const atd = o.fa || cln(v.Atendente).toUpperCase() || F.carteira[ger] || 'SEM ATENDENTE';
    return { k, razao: cln(i?.['Razão social']) || o.nome, mes: o.m === mA ? 'A' : 'B', ok: !!i && /^assinado$/i.test(String(i.Contrato ?? '').trim()), found: !!i,
      contato: cln(i?.Telefone) || o.fc || '', parc: o.parc, atd, ger, vend: cln(v.Vendedor).toUpperCase() };
  });
  const atds = [...new Set(rows.map(r => r.atd))].sort((a, b) => a === 'SEM ATENDENTE' ? 1 : b === 'SEM ATENDENTE' ? -1 : a.localeCompare(b, 'pt-BR'));
  const dedu = new Date(Date.UTC(pv[0], pv[1] + 1, 1));
  return { rows, atds, keyA, fz, nomeA: MESES[pv[1] - 1], nomeB: MESES[mo - 1], dedA: `${MESES[dedu.getUTCMonth()]}/${dedu.getUTCFullYear()}` };
}
const baseDate = () => { const m = integName.match(/(\d{4})-(\d{2})-(\d{2})T/); const t = new Date(); return m ? `${m[1]}-${m[2]}-${m[3]}` : `${t.getFullYear()}-${String(t.getMonth() + 1).padStart(2, '0')}-${String(t.getDate()).padStart(2, '0')}`; };
function renderV4() {
  const box = $('v4'); if (!box || !lastD) return;
  if (!integs) { box.innerHTML = `<div class="ddh"><h2>Contratos de parceria</h2><p class="hint">Envie a <b>base de integradores</b> (todos_os_dados_de_integradores_….xlsx) no campo 3, no topo da página. A janela é montada na hora, sem precisar gerar o relatório de novo.</p></div>`; return; }
  const P = parcData(), dt = baseDate(), dtTxt = dt.split('-').reverse().join('/');
  // fotografia do dia para calcular "assinados no dia"
  store.parcSnap = store.parcSnap || {};
  store.parcSnap[dt] = P.rows.filter(r => r.ok).map(r => r.k);
  const ks = Object.keys(store.parcSnap).sort(); while (ks.length > 10) delete store.parcSnap[ks.shift()]; save();
  const prevD = Object.keys(store.parcSnap).filter(x => x < dt).sort().pop(), prev = prevD ? new Set(store.parcSnap[prevD]) : null;
  const cnt = (mes, atd, f) => P.rows.filter(r => r.mes === mes && (!atd || r.atd === atd) && f(r)).length;
  const A = r => r.ok, N = r => !r.ok, novo = r => r.ok && prev && !prev.has(r.k), all = () => true;
  const pc = (a, b) => b ? `${Math.round(a / b * 100)}%` : '-';
  const head = (mes, lbl) => `<table class="ddt pc"><thead><tr class="tt"><th colspan="${P.atds.length + 2}">${lbl}<span class="ini">base de ${dtTxt}</span></th></tr>
      <tr><th>Status</th>${P.atds.map(a => `<th>${esc(a)}</th>`).join('')}<th>Total</th></tr></thead><tbody>
      <tr><td>Assinados</td>${P.atds.map(a => `<td class="ok">${int(cnt(mes, a, A))}</td>`).join('')}<td class="ok">${int(cnt(mes, null, A))}</td></tr>
      <tr><td>Não assinados</td>${P.atds.map(a => `<td class="lo">${int(cnt(mes, a, N))}</td>`).join('')}<td class="lo">${int(cnt(mes, null, N))}</td></tr>
      <tr><td>Ass. no dia</td>${P.atds.map(a => `<td>${prev ? int(cnt(mes, a, novo)) : '-'}</td>`).join('')}<td class="hl">${prev ? int(cnt(mes, null, novo)) : '-'}</td></tr></tbody>
      <tfoot><tr><td class="lb">% assinado</td>${P.atds.map(a => `<td>${pc(cnt(mes, a, A), cnt(mes, a, all))}</td>`).join('')}<td class="hl">${pc(cnt(mes, null, A), cnt(mes, null, all))}</td></tr></tfoot></table>`;
  const mesT = (mes, nome, cls) => { const T = cnt(mes, null, all);
    return `<table class="pcm ${cls}"><thead><tr><th>${esc(nome)}</th><th>Cont. parc.</th><th>%</th></tr></thead><tbody>${P.atds.map(a => { const t = cnt(mes, a, all), s = cnt(mes, a, A);
      return `<tr class="at"><td>${esc(a)}</td><td>${int(t)}</td><td>-</td></tr><tr><td>Assinados</td><td>${int(s)}</td><td class="ok">${pc(s, t)}</td></tr><tr><td>Não assinados</td><td>${int(t - s)}</td><td class="lo">${pc(t - s, t)}</td></tr>`; }).join('')}</tbody>
      <tfoot><tr class="tg"><td>Total geral</td><td>${int(T)}</td><td>-</td></tr><tr><td>Assinados</td><td>${int(cnt(mes, null, A))}</td><td class="ok">${pc(cnt(mes, null, A), T)}</td></tr><tr><td>Não assinados</td><td>${int(cnt(mes, null, N))}</td><td class="lo">${pc(cnt(mes, null, N), T)}</td></tr></tfoot></table>`; };
  const nf = P.rows.filter(r => !r.found).length;
  box.innerHTML = `<div class="ddh"><h2>Contratos de parceria</h2>
      <p class="hint">Integradores que assinaram propostas em ${esc(P.nomeA)} ou ${esc(P.nomeB)}. Cada integrador conta só no mês da primeira assinatura: quem assinou em ${esc(P.nomeA)} fica em ${esc(P.nomeA)}, mesmo que volte a assinar em ${esc(P.nomeB)}. Os contratos de ${esc(P.nomeA)} entram na dedução de ${esc(P.dedA)} (M-2). "Enviado" e "Não enviado" contam como Não assinado.</p></div>
    <div class="fz ${P.fz ? 'on' : ''}">${P.fz ? `<b>Fechamento de ${esc(P.nomeA)} congelado</b><span class="hint">${int(Object.keys(P.fz.l).length)} integradores · ${esc(P.fz.o)} em ${esc(P.fz.d)}. Os atendentes e a lista de ${esc(P.nomeA)} não mudam mais; só o status do contrato é atualizado pela base de integradores.</span><button id="fzDel">Desfazer congelamento</button>`
      : `<b>${esc(P.nomeA)} ainda não está congelado</b><span class="hint">Hoje a lista e os atendentes de ${esc(P.nomeA)} seguem a base atual. Para usar o fechamento, importe a sua planilha de fechamento (colunas CNPJ Integrador e ATENDENTE; DEDUÇÃO e Parceiro são opcionais) ou congele com a carteira atual.</span>
        <label class="fzf">Importar fechamento (.xlsx)<input type="file" id="fzFile" accept=".xlsx,.xls,.csv"></label><button id="fzNow">Congelar com a carteira atual</button>`}<span class="hint" id="fzMsg"></span></div>
    <section class="top">${head('A', `Desenvolvimento contrato de parceria · ${esc(P.nomeA)}`)}
      <p class="hint">Ass. no dia = integradores que passaram para Assinado desde a base anterior${prevD ? ` (${prevD.split('-').reverse().join('/')})` : '. Ainda não há base anterior salva neste navegador; o número aparece a partir da próxima base'}.</p></section>
    <section class="top pcg">${mesT('A', P.nomeA, 'a')}${mesT('B', P.nomeB, 'b')}</section>
    ${nf ? `<p class="warn">${int(nf)} integrador(es) não foram encontrados na base de integradores e contam como Não assinado.</p>` : ''}
    <section class="top"><div class="toph"><h2>Relação para os atendentes</h2></div>
      <div class="pcr"><label>Atendente<select id="pcAt"><option value="">Todos (uma aba por atendente)</option>${P.atds.map(a => `<option>${esc(a)}</option>`).join('')}</select></label>
      <label>Mês<select id="pcMes"><option value="">${esc(P.nomeA)} e ${esc(P.nomeB)}</option><option value="A">${esc(P.nomeA)}</option><option value="B">${esc(P.nomeB)}</option></select></label>
      <button class="pri" id="pcDl">Baixar relação (.xlsx)</button><span class="hint" id="pcMsg"></span></div>
      <p class="hint">Planilha com CNPJ, razão social, mês de dedução, status do contrato, contato, parceiro, atendente, gerente e vendedor. Os não assinados vêm primeiro.</p></section>`;
}
async function parcXlsx() {
  const P = parcData(), at = $('pcAt').value, mes = $('pcMes').value, msg = $('pcMsg');
  const wb = new ExcelJS.Workbook(), dt = baseDate().split('-').reverse().join('-');
  const cols = [['CNPJ Integrador', 18], ['RAZÃO SOCIAL', 46], ['DEDUÇÃO', 13], ['CONT PARCERIA', 16], ['CONTATO', 18], ['Parceiro', 22], ['ATENDENTE', 14], ['GERENTE', 28], ['VENDEDOR', 30]];
  const brd = { style: 'thin', color: { argb: 'FFBFBFBF' } }, B = { top: brd, left: brd, bottom: brd, right: brd };
  const sheet = (nome, rows) => {
    const ws = wb.addWorksheet(nome.slice(0, 31), { views: [{ state: 'frozen', ySplit: 1 }] });
    ws.columns = cols.map(([h, w]) => ({ header: h, width: w }));
    rows.sort((a, b) => (a.mes > b.mes ? 1 : a.mes < b.mes ? -1 : 0) || (a.ok - b.ok) || a.razao.localeCompare(b.razao, 'pt-BR'));
    for (const r of rows) ws.addRow([Number(r.k), r.razao || 'Não informado', (r.mes === 'A' ? P.nomeA : P.nomeB).toUpperCase(), r.ok ? 'Assinado' : 'Não Assinado', r.contato, r.parc, r.atd, r.ger, r.vend]);
    ws.getRow(1).eachCell(c => { c.font = { bold: true, color: { argb: 'FF000000' } }; c.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF93C47D' } }; c.alignment = { horizontal: 'center', vertical: 'middle' }; c.border = B; });
    ws.getRow(1).height = 20;
    ws.eachRow((row, i) => { if (i === 1) return; row.eachCell({ includeEmpty: true }, (c, j) => { c.border = B; c.alignment = { horizontal: j === 1 ? 'left' : 'center' }; });
      const s = row.getCell(4); s.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: s.value === 'Assinado' ? 'FFC6EFCE' : 'FFFCE4D6' } }; s.font = { color: { argb: s.value === 'Assinado' ? 'FF006100' : 'FF9C3A00' }, bold: true }; });
    ws.getColumn(1).numFmt = '0';
    ws.autoFilter = { from: 'A1', to: { row: 1, column: cols.length } };
  };
  const base = P.rows.filter(r => !mes || r.mes === mes);
  const lista = at ? [at] : P.atds;
  if (!at) { // resumo
    const ws = wb.addWorksheet('RESUMO'); ws.columns = [{ width: 18 }, { width: 14 }, { width: 14 }, { width: 14 }, { width: 12 }];
    ws.addRow([`Contratos de parceria · base de ${dt}`]).font = { bold: true, size: 13 };
    for (const [m, nome] of [['A', P.nomeA], ['B', P.nomeB]]) { if (mes && mes !== m) continue;
      ws.addRow([]); const h = ws.addRow([nome.toUpperCase(), 'Total', 'Assinados', 'Não assinados', '% assinado']);
      h.eachCell(c => { c.font = { bold: true }; c.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF93C47D' } }; c.border = B; });
      for (const a of [...P.atds, 'TOTAL']) { const rs = P.rows.filter(r => r.mes === m && (a === 'TOTAL' || r.atd === a)), s = rs.filter(r => r.ok).length;
        const row = ws.addRow([a, rs.length, s, rs.length - s, rs.length ? s / rs.length : 0]); row.getCell(5).numFmt = '0%'; row.eachCell(c => { c.border = B; }); if (a === 'TOTAL') row.font = { bold: true }; } }
  }
  for (const a of lista) sheet(a, base.filter(r => r.atd === a));
  const buf = await wb.xlsx.writeBuffer(), blob = new Blob([buf], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
  const name = `Contratos de parceria${at ? ' - ' + at : ''}${mes ? ' - ' + (mes === 'A' ? P.nomeA : P.nomeB) : ''} (${dt}).xlsx`;
  let dl = null; try { dl = await window.claude?.use?.('downloads'); } catch (e) {}
  if (dl) { try { await dl.save({ filename: name, data: blob }); msg.textContent = 'Planilha salva.'; } catch (e) { msg.textContent = e?.code === 'declined' ? 'Download cancelado.' : 'Não foi possível baixar aqui.'; } return; }
  const a2 = document.createElement('a'); a2.href = URL.createObjectURL(blob); a2.download = name; document.body.appendChild(a2); a2.click(); a2.remove(); msg.textContent = 'Download iniciado.';
}
function bindV4() {
  const v4 = $('v4'), hoje = () => new Date().toLocaleDateString('pt-BR');
  const keep = (key, l, o) => { store.parcFrozen = store.parcFrozen || {}; store.parcFrozen[key] = { l, o, d: hoje() }; save(); renderV4(); };
  v4.addEventListener('click', e => {
    const id = e.target.id;
    if (id === 'pcDl') parcXlsx().catch(err => { $('pcMsg').textContent = 'Erro ao gerar: ' + err.message; });
    else if (id === 'fzNow') { const P = parcData(), l = {}; for (const r of P.rows) if (r.mes === 'A') l[r.k] = { a: r.atd, p: r.parc, r: r.razao, c: r.contato }; keep(P.keyA, l, 'congelado com a carteira da época'); }
    else if (id === 'fzDel') { const P = parcData(); delete store.parcFrozen[P.keyA]; save(); renderV4(); }
  });
  v4.addEventListener('change', async e => {
    if (e.target.id !== 'fzFile') return;
    const f = e.target.files[0], msg = $('fzMsg'); if (!f) return; msg.textContent = 'Lendo…';
    try {
      const wb = await readBook(f), P = parcData();
      // aceita a planilha de fechamento do relatório (aba ASSINADOS) ou uma lista simples com CNPJ e ATENDENTE
      const has = sh => { const r = XLSX.utils.sheet_to_json(wb.Sheets[sh], { defval: null, raw: true }); const c = Object.keys(r[0] || {}); return c.some(x => /cnpj/i.test(x)) && c.some(x => /atendente/i.test(x)) ? r : null; };
      const shN = ['ASSINADOS', ...wb.SheetNames].find(n => wb.Sheets[n] && has(n)); if (!shN) { msg.textContent = 'Não achei uma aba com as colunas CNPJ Integrador e ATENDENTE.'; return; }
      const rows = has(shN), cols = Object.keys(rows[0]), col = re => cols.find(c => re.test(c));
      const cC = col(/cnpj integrador/i) || col(/cnpj/i), cA = col(/atendente/i), cD = col(/dedu/i), cP = col(/parceiro/i), cR = col(/raz[aã]o/i), cT = col(/contato|telefone/i);
      if (!cC || !cA) { msg.textContent = 'A planilha precisa das colunas CNPJ Integrador e ATENDENTE.'; return; }
      const alvo = P.nomeA.toUpperCase(), l = {};
      for (const r of rows) { if (l[ck(r[cC])]) continue; if (cD && cln(r[cD]) && cln(r[cD]).toUpperCase() !== alvo) continue; const k = ck(r[cC]); if (!k) continue;
        l[k] = { a: cln(r[cA]).toUpperCase() || 'SEM ATENDENTE', p: cP ? cln(r[cP]) : '', r: cR ? cln(r[cR]) : '', c: cT ? cln(r[cT]) : '' }; }
      if (!Object.keys(l).length) { msg.textContent = `Nenhum integrador de ${P.nomeA} encontrado nessa planilha.`; return; }
      keep(P.keyA, l, `importado de ${f.name}${shN !== wb.SheetNames[0] || wb.SheetNames.length > 1 ? ` (aba ${shN})` : ''}`);
    } catch (err) { msg.textContent = 'Não consegui ler essa planilha.'; }
  });
}

// ===== Entrega diária: assinaturas do dia por gerente x meta diária =====
let ed = { m: null, dia: null };
function renderED() {
  const D = lastD, cfg = lastCfg, box = $('ed'); if (!D || !box) return;
  const [y, mo] = cfg.month.split('-').map(Number), dim = new Date(Date.UTC(y, mo, 0)).getUTCDate(), f2 = n => String(n).padStart(2, '0');
  if (ed.m !== cfg.month) { let mx = 0; for (const a of D.assinados) mx = Math.max(mx, a.ass.getUTCDate()); ed = { m: cfg.month, dia: mx || 1 }; }
  const meta = Math.max(0, +(store.edMeta ?? 12) || 0);
  const gers = D.linhas.map(g => g.nome).filter(n => !semDestaque(n)).sort((a, b) => a.localeCompare(b, 'pt-BR'));
  const cnt = Object.fromEntries(gers.map(g => [g, 0]));
  for (const a of D.assinados) if (a.ass.getUTCDate() === ed.dia && a.ger in cnt) cnt[a.ger]++;
  const vals = gers.map(g => cnt[g]), tot = vals.reduce((a, b) => a + b, 0), bateu = vals.filter(v => v >= meta).length;
  const W = 1000, H = 330, L0 = 40, R0 = 40, T0 = 30, B0 = 50, top = Math.max(meta, ...vals, 1) * 1.18;
  const X = i => gers.length > 1 ? L0 + i * (W - L0 - R0) / (gers.length - 1) : W / 2, Y = v => T0 + (1 - v / top) * (H - T0 - B0);
  const grid = Array.from({ length: 6 }, (_, i) => { const yy = T0 + i * (H - T0 - B0) / 5; return `<line x1="${L0 - 20}" x2="${W - R0 + 20}" y1="${yy}" y2="${yy}" class="eg"/>`; }).join('');
  const line = (vs, cls) => `<polyline class="el ${cls}" points="${vs.map((v, i) => `${X(i)},${Y(v)}`).join(' ')}"/>`;
  const dots = (vs, cls) => vs.map((v, i) => `<g class="ep ${typeof cls === 'function' ? cls(v) : cls}"><circle cx="${X(i)}" cy="${Y(v)}" r="16"/><text x="${X(i)}" y="${Y(v) + 5}" text-anchor="middle">${v}</text></g>`).join('');
  const nome1 = n => n.split(' ')[0];
  box.innerHTML = `<div class="toph"><h2>Entrega diária por gerente</h2>
      <div class="edc"><label>Dia<input type="date" id="edDia" min="${cfg.month}-01" max="${cfg.month}-${f2(dim)}" value="${cfg.month}-${f2(ed.dia)}"></label>
      <label>Meta diária por gerente<input type="number" id="edMeta" min="0" step="1" value="${meta}"></label></div></div>
    <p class="hint">${f2(ed.dia)}/${f2(mo)}: ${int(tot)} assinaturas dos gerentes · ${bateu} de ${gers.length} bateram a meta de ${meta}. <span class="lg"><i class="m"></i>Meta diária <i class="r"></i>Assinaturas do dia</span></p>
    <svg class="edg" viewBox="0 0 ${W} ${H}" role="img" aria-label="Assinaturas do dia por gerente comparadas à meta diária">
      ${grid}<line x1="${L0 - 20}" x2="${W - R0 + 20}" y1="${H - B0}" y2="${H - B0}" class="ea"/>
      ${meta ? line(gers.map(() => meta), 'm') : ''}${line(vals, 'r')}
      ${meta ? dots(gers.map(() => meta), 'm') : ''}${dots(vals, v => v >= meta ? 'r ok' : 'r lo')}
      ${gers.map((g, i) => `<text x="${X(i)}" y="${H - B0 + 30}" text-anchor="middle" class="ex">${esc(nome1(g))}</text>`).join('')}
    </svg>`;
}
function bindED() {
  $('ed').addEventListener('change', e => {
    const t = e.target, cfg = lastCfg; if (!cfg) return;
    if (t.id === 'edDia') { if (t.value.startsWith(cfg.month)) ed.dia = +t.value.slice(8, 10); renderED(); }
    else if (t.id === 'edMeta') { store.edMeta = Math.max(0, Math.round(+t.value || 0)); save(); renderED(); }
  });
}

// ===== PDF para a Diretoria (identidade ConectePag) =====
let lastV1 = null, lastV2 = null, lastV3 = null;
const LOGO = 'data:image/png;base64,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';
const loadJs = src => new Promise((ok, no) => { const sc = document.createElement('script'); sc.src = src; sc.onload = ok; sc.onerror = () => no(new Error('lib')); document.head.appendChild(sc); });
const pc0 = v => `${Math.round((v || 0) * 100)}%`;
// gerentes que não entram nos destaques do PDF (pedido da gestão)
const SEM_DESTAQUE = ['GABRIEL'], semDestaque = n => SEM_DESTAQUE.some(x => String(n).toUpperCase().split(' ')[0] === x);
function pdfResumo() {
  const cfg = lastCfg, [y, mo] = cfg.month.split('-').map(Number), d = lastD, v1 = lastV1, v2 = lastV2, v3 = lastV3;
  const f2 = n => String(n).padStart(2, '0');
  let ref = lastRef; for (const a of d.assinados) if (!ref || a.ass > ref) ref = a.ass;
  const refTxt = ref ? `${f2(ref.getUTCDate())}/${f2(ref.getUTCMonth() + 1)}/${ref.getUTCFullYear()} às ${f2(ref.getUTCHours())}:${f2(ref.getUTCMinutes())}` : '—';
  const engT = d.engajamento.length, engM = v1.L.reduce((a, g) => a + (g.metaVend || 0), 0);
  const duRest = v2.custom ? null : Math.max(0, v2.du.tot - v2.du.pas);
  const good = [], warn = [];
  // pagamentos
  if (v1.ritmo != null) {
    const dif = Math.round(v1.pag - v1.meta * v1.ritmo);
    (dif >= 0 ? good : warn).push(`Pagamentos F1 em ${pc0(v1.ating)} da meta, ${dif >= 0 ? 'acima' : 'abaixo'} do ritmo esperado (${pc0(v1.ritmo)}) em <b>${int(Math.abs(dif))}</b> pagamentos.`);
  }
  if (duRest && v1.meta > v1.pag) warn.push(`Para bater a meta de pagamentos faltam <b>${int(Math.round(v1.meta - v1.pag))}</b>: cerca de <b>${int(Math.ceil((v1.meta - v1.pag) / duRest))} por dia útil</b> nos ${duRest} dias úteis restantes.`);
  // faturamento
  if (v2.meta) {
    const gap = v2.pf - v2.meta;
    (gap >= 0 ? good : warn).push(`Projeção de faturamento de <b>${brl(v2.pf)}</b>, ${pc0(v2.pf / v2.meta)} da meta (${gap >= 0 ? 'sobra' : 'faltam'} ${brl(Math.abs(gap))}).`);
    if (duRest && v2.meta > v2.fat) { const need = (v2.meta - v2.fat) / duRest, cur = v2.duP ? v2.fdu / v2.duP : 0;
      (cur >= need ? good : warn).push(`Ritmo necessário de <b>${brl(need)}</b> por dia útil até o fim do mês, contra média atual de ${brl(cur)}.`); }
    if (v2.pend && v2.meta > v2.fat) good.push(`Há <b>${brl(v2.pend)}</b> em ${int(v2.pendN)} propostas pendentes, o equivalente a ${pc0(v2.pend / (v2.meta - v2.fat))} do que falta para a meta de faturamento.`);
  }
  // gerentes
  const gs = v1.L.filter(g => g.meta && !semDestaque(g.nome)).slice().sort((a, b) => (b.ating || 0) - (a.ating || 0));
  if (gs.length) {
    good.push(`Melhor atingimento: <b>${esc(gs[0].nome)}</b> com ${pc0(gs[0].ating)} da meta de pagamentos.`);
    const low = gs[gs.length - 1]; warn.push(`Menor atingimento: <b>${esc(low.nome)}</b> com ${pc0(low.ating)}${v1.ritmo != null ? ` (ritmo esperado ${pc0(v1.ritmo)})` : ''}.`);
    if (v1.ritmo != null) { const ab = gs.filter(g => (g.ating || 0) < v1.ritmo); if (ab.length) warn.push(`${ab.length} de ${gs.length} gerentes estão abaixo do ritmo de pagamentos: ${ab.map(g => esc(g.nome.split(' ')[0])).join(', ')}.`); }
  }
  // engajamento
  const full = v1.L.filter(g => g.metaVend && g.vendReal >= g.metaVend && !semDestaque(g.nome));
  (engT >= engM ? good : warn).push(`Engajamento de vendedores em <b>${engT} de ${engM}</b> (${pc0(engM ? engT / engM : 0)})${engM > engT ? `: ${engM - engT} vendedores ainda sem assinatura no mês` : ''}.${full.length ? ` Carteiras com 100%: ${full.map(g => esc(g.nome.split(' ')[0])).join(', ')}.` : ''}`);
  // atendentes
  for (const a of v2.atd) if (a.m) (a.pj >= a.m ? good : warn).push(`Atendente <b>${esc(a.nome)}</b>: ${pc0(a.f / a.m)} da meta faturada e projeção de ${pc0(a.pj / a.m)}.`);
  // top vendedor
  const rk = new Map(); for (const p of d.pagamentos) if (p.ger !== d.SV) rk.set(p.vend, (rk.get(p.vend) || 0) + 1);
  const top = [...rk].sort((a, b) => b[1] - a[1])[0];
  if (top) good.push(`Vendedor destaque em pagamentos: <b>${esc(top[0])}</b> (${int(top[1])} pagamentos).`);
  if (v3) (v3.falta ? warn : good).push(`Dia ${f2(v3.dia)}/${f2(v3.mo)}: ${int(v3.feito)} de ${int(v3.tot)} assinaturas da meta do dia${v3.falta ? `, faltam ${int(v3.falta)}` : ', meta batida'}.`);
  const k = (t, v, e, c = '') => `<div class="pk ${c}"><span>${t}</span><strong>${v}</strong><em>${e}</em></div>`;
  return `<div class="rx"><h1>Resumo executivo</h1><p class="sub">${esc(MESES[mo - 1])} de ${y}${v2.custom ? ` · faturamento no período ${v2.perTxt}` : ''} · base atualizada até ${refTxt}</p>
    <div class="pks">
      ${k('Pagamentos F1', int(v1.pag), `de ${int(Math.round(v1.meta))} · ${pc0(v1.ating)} da meta`, v1.ritmo == null || v1.ating >= v1.ritmo ? 'g' : 'o')}
      ${k('Assinaturas', int(v2.ass), brl(v2.assV))}
      ${k('Faturado', brl(v2.fat), v2.meta ? `de ${brl(v2.meta)} · ${pc0(v2.at)}` : 'meta não definida', v2.rit == null || v2.at >= v2.rit ? 'g' : 'o')}
      ${k('Projeção de faturamento', brl(v2.pf), v2.meta ? `${pc0(v2.pf / v2.meta)} da meta` : '', v2.meta && v2.pf >= v2.meta ? 'g' : 'o')}
      ${k('Ticket médio', brl(v2.ass ? v2.assV / v2.ass : 0), 'por assinatura')}
      ${k('Vendedores engajados', `${engT} de ${engM}`, `${pc0(engM ? engT / engM : 0)} da meta`, engT >= engM ? 'g' : 'o')}
      ${k('Pendências', int(v1.pendN), brl(v1.pendV))}
      ${k('Dias úteis', `${v2.du.pas} de ${v2.du.tot}`, `faltam ${v2.du.tot - v2.du.pas}`)}
    </div>
    <div class="ins"><div><h3 class="g">Destaques</h3><ul>${good.map(t => `<li>${t}</li>`).join('')}</ul></div>
      <div><h3 class="o">Pontos de atenção</h3><ul>${warn.map(t => `<li>${t}</li>`).join('') || '<li>Nenhum ponto crítico identificado.</li>'}</ul></div></div></div>`;
}
function pdfClean(el) {
  const c = el.cloneNode(true); c.hidden = false;
  c.querySelectorAll('.dl, .seg, details.cfg, .chips, button, .per, .ac .ger').forEach(x => x.remove());
  c.querySelectorAll('input').forEach(i => { const b = document.createElement('b'); b.className = 'inv'; b.textContent = i.type === 'date' ? i.value.split('-').reverse().join('/') : i.value; i.replaceWith(b); });
  return c;
}
function svgInline(root) {
  const P = ['fill', 'stroke', 'stroke-width', 'stroke-linecap', 'stroke-dasharray', 'opacity', 'font-size', 'font-weight', 'font-family'];
  root.querySelectorAll('svg *').forEach(e => { const cs = getComputedStyle(e); for (const k of P) e.style.setProperty(k, cs.getPropertyValue(k)); });
  // troca cada gráfico SVG por imagem (o gerador de PDF desenha imagens com mais fidelidade)
  root.querySelectorAll('svg').forEach(sv => { const b = sv.getBoundingClientRect(), r = { width: sv.clientWidth || b.width, height: sv.clientHeight || b.height }, im = new Image(); sv.setAttribute('xmlns', 'http://www.w3.org/2000/svg');
    sv.setAttribute('width', r.width); sv.setAttribute('height', r.height);
    im.src = 'data:image/svg+xml;charset=utf-8,' + encodeURIComponent(new XMLSerializer().serializeToString(sv)); im.style.cssText = `width:${r.width}px;height:${r.height}px;display:block;margin:${getComputedStyle(sv).margin}`; sv.replaceWith(im); });
}
async function gerarPdf() {
  const m = $('msg'), btn = $('pdf'); if (!lastD) return;
  btn.disabled = true; const old = btn.textContent; btn.textContent = 'Gerando PDF…';
  const root = document.createElement('div'); root.id = 'pdfr';
  try {
    const L = window.PDF_LIBS || [];
    if (!window.jspdf) await loadJs(L[0]); if (!window.html2canvas) await loadJs(L[1]);
    if (document.fonts?.ready) await document.fonts.ready;
    const [y, mo] = lastCfg.month.split('-').map(Number), mes = `${MESES[mo - 1]} de ${y}`;
    document.body.appendChild(root);
    // cada página: blocos escolhidos; se não couber, a página inteira é reduzida por igual
    const page = (sec, blocks) => {
      blocks = blocks.filter(Boolean); if (!blocks.length) return;
      const p = document.createElement('section'); p.className = 'pg';
      p.innerHTML = `<header><img src="${LOGO}" alt="ConectePag"><div><b>Relatório gerencial</b><span>${esc(sec)}</span></div><em>${esc(mes)}</em></header><main><div class="in"></div></main><footer><span>ConectePag · Diretoria · uso interno</span><span class="pn"></span></footer>`;
      root.appendChild(p); const main = p.querySelector('main'), inn = main.firstElementChild;
      for (const el of blocks) inn.appendChild(el);
      const h = inn.scrollHeight, H = main.clientHeight;
      if (h > H) { const k = H / h; inn.style.transformOrigin = 'top left'; inn.style.transform = `scale(${k})`; inn.style.width = `${100 / k}%`; }
    };
    const v1 = pdfClean($('v1')), v2 = pdfClean($('v2')), v3 = pdfClean($('v3'));
    const q = (r, sel) => r.querySelector(sel), up = (el, sel) => el && el.closest(sel);
    const rx = document.createElement('div'); rx.innerHTML = pdfResumo();
    page('Resumo executivo', [rx.firstElementChild]);
    page('Pagamentos', [q(v1, '.hero'), q(v1, '.kpis'), up(q(v1, 'table.stack'), '.scroll')]);
    const pendH = [...v1.querySelectorAll(':scope > p.hint')].pop();
    page('Engajamento e ranking', [q(v1, 'section.eng'), q(v1, 'section.top:not(.eng):not(.ed)'), pendH]);
    page('Faturamento e atendentes', [q(v2, '.hero'), q(v2, '.kpis'), up(q(v2, '.acs'), 'section')]);
    page('Faturamento dia a dia', [up(q(v2, 'table.daily'), 'section')]);
    const two = document.createElement('div'); two.className = 'two'; v3.querySelectorAll(':scope > section').forEach(x => two.appendChild(x));
    page('Entrega diária por gerente', [q(v1, 'section.ed')]);
    page('Desenvolvimento diário', [q(v3, '.ddh'), two]);
    const pgs = [...root.querySelectorAll('.pg')];
    pgs.forEach((p, i) => { p.querySelector('.pn').textContent = `Página ${i + 1} de ${pgs.length}`; });
    svgInline(root); await Promise.all([...root.querySelectorAll('img')].map(i => i.decode().catch(() => {})));
    const { jsPDF } = window.jspdf, doc = new jsPDF({ orientation: 'landscape', unit: 'mm', format: 'a4', compress: true });
    for (let i = 0; i < pgs.length; i++) {
      btn.textContent = `Gerando PDF… ${i + 1}/${pgs.length}`;
      const cv = await window.html2canvas(pgs[i], { scale: 2, backgroundColor: '#ffffff', logging: false });
      if (i) doc.addPage();
      doc.addImage(cv.toDataURL('image/jpeg', 0.92), 'JPEG', 0, 0, 297, 210);
    }
    doc.setProperties({ title: `Relatório gerencial ConectePag · ${mes}` });
    const blob = doc.output('blob'), name = `Relatorio_Diretoria_ConectePag_${lastCfg.month}.pdf`;
    let dl = null; try { dl = await window.claude?.use?.('downloads'); } catch (e) {}
    if (dl) { try { await dl.save({ filename: name, data: blob }); m.textContent = 'PDF salvo.'; } catch (e) { m.textContent = e?.code === 'declined' ? 'Download do PDF cancelado.' : 'Não foi possível baixar o PDF aqui.'; } }
    else { const a = document.createElement('a'); a.href = URL.createObjectURL(blob); a.download = name; document.body.appendChild(a); a.click(); a.remove(); m.textContent = 'PDF gerado. Confira a pasta de downloads do navegador.'; }
  } catch (e) { console.error(e); m.textContent = e?.message === 'lib' ? 'Não foi possível carregar o gerador de PDF. Verifique a conexão e tente de novo.' : 'Erro ao gerar o PDF: ' + (e?.message || e); }
  finally { root.remove(); btn.disabled = false; btn.textContent = old; }
}
$('pdf').addEventListener('click', gerarPdf);

}
