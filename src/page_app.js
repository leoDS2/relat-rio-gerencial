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
    const cfg = { month: m, payFrom: c.payFrom, metaGeral: +c.metaGeral || 0, gerentes: c.gerentes.filter(g => g.nome.trim()).map(g => ({ nome: g.nome.trim().toUpperCase(), pct: +g.pct || 0, vend: +g.vend || 0 })), vendOv: store.vendOv || {} };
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
  { let u = ref; for (const x of d.assinados) if (!u || x.ass > u) u = x.ass; const f2 = n => String(n).padStart(2, '0'), now = new Date();
    $('upd').textContent = `Última atualização da base: ${u ? `${f2(u.getUTCDate())}/${f2(u.getUTCMonth() + 1)} às ${f2(u.getUTCHours())}:${f2(u.getUTCMinutes())}` : '-'} · relatório gerado às ${f2(now.getHours())}:${f2(now.getMinutes())}`; $('upd').hidden = false; }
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
    <div class="dl"><p><b>Dash do dia (imagem)</b><br><span class="hint">Visão resumida para compartilhar: assinados e pagos, engajamento, entrega diária, top 10 vendedores e pendências por gerente.</span></p>
      <button class="pri" id="dashBtn">Baixar dash</button></div>
    <p class="hint" id="dashMsg"></p>
    <div class="scroll"><table class="stack"><thead><tr><th>Gerente</th><th>Meta</th><th>Assinaturas</th><th>Pagamentos</th><th>Atingido</th><th>Pend. pagamento</th><th>Faturado</th><th>Vendedores</th></tr></thead>
    <tbody>${L.map(g => `<tr><td>${esc(g.nome)}</td><td>${int(Math.round(g.meta))}</td><td>${int(g.ass)}</td><td>${int(g.pag)}</td><td>${bar(g.ating || 0)}</td><td>${int(g.naoPagos)}</td><td>${brl(g.fatPag)}</td><td>${g.vendReal} de ${g.metaVend}</td></tr>`).join('')}</tbody>
    <tfoot><tr><td>Total geral</td><td>${int(Math.round(meta))}</td><td>${int(T(g => g.ass))}</td><td>${int(pag)}</td><td>${bar(ating)}</td><td>${int(T(g => g.naoPagos))}</td><td>${brl(fat)}</td><td>${T(g => g.vendReal)} de ${T(g => g.metaVend)}</td></tr></tfoot></table></div>
    ${engaj(L, T(g => g.vendReal), T(g => g.metaVend))}
    <section class="top ed" id="ed"></section>
    <section class="top"><div class="toph"><h2>Top 10 vendedores</h2>
      <div class="seg" role="group" aria-label="Ordenar ranking"><button id="tq" aria-pressed="true">Por pagamentos</button><button id="tf" aria-pressed="false">Por faturado</button><button id="ta" aria-pressed="false">Por assinaturas</button></div></div>
      <ol id="topl"></ol>
      <div class="vbusca"><label>Buscar vendedor<span class="vin"><input type="text" id="vbq" list="vbl" placeholder="Digite o nome do vendedor" autocomplete="off"><button type="button" class="vx" data-clear="vbq" aria-label="Limpar">×</button></span></label><datalist id="vbl"></datalist>
        <span class="hint" id="vovInfo"></span>
        <label>Buscar por código<span class="vin"><input type="text" id="cbq" placeholder="Ex.: 5ML465DQIY9T" autocomplete="off"><button type="button" class="vx" data-clear="cbq" aria-label="Limpar">×</button></span></label></div>
      <div id="vbr"></div></section>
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
  $('baixar').addEventListener('click', download); bindVB(); $('dashBtn').addEventListener('click', gerarDash);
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

// ===== Busca de vendedor: contratos assinados no mês =====
function bindVB() {
  const D = lastD, nomes = [...new Set([...D.assinados, ...D.pagamentos].map(x => x.vend).filter(v => v && v !== D.SV))].sort((a, b) => a.localeCompare(b, 'pt-BR'));
  $('vbl').innerHTML = nomes.map(n => `<option value="${esc(n)}">`).join('');
  let shown = '';
  const show = e => {
    const q = $('vbq').value.trim().toUpperCase(), box = $('vbr'); if (!q) { box.innerHTML = ''; shown = ''; return; }
    if (e?.type === 'change' && q === shown) return; shown = q; // evita redesenhar ao sair do campo (perderia o clique)
    const v = nomes.find(n => n === q) || (nomes.filter(n => n.includes(q)).length === 1 ? nomes.find(n => n.includes(q)) : null);
    if (!v) { const c = nomes.filter(n => n.includes(q)).length; box.innerHTML = `<p class="hint">${c ? `${c} vendedores com "${esc(q)}". Continue digitando ou escolha na lista.` : 'Nenhum vendedor encontrado com esse nome.'}</p>`; return; }
    const pagos = new Set(D.pagamentos.map(p => String(p.cod))), f2 = n => String(n).padStart(2, '0');
    const rows = D.assinados.filter(a => a.vend === v).sort((a, b) => b.ass - a.ass);
    const tot = rows.reduce((t, a) => t + a.total, 0), np = rows.filter(a => pagos.has(String(a.cod))).length, ger = rows[0]?.ger || D.pagamentos.find(p => p.vend === v)?.ger || '';
    const dt = d => `${f2(d.getUTCDate())}/${f2(d.getUTCMonth() + 1)} ${f2(d.getUTCHours())}:${f2(d.getUTCMinutes())}`;
    box.innerHTML = `<div class="vbh"><b>${esc(v)}</b><span>${esc(ger)}</span><span>${int(rows.length)} contrato(s) assinado(s) no mês · ${brl(tot)} · ${int(np)} pago(s)</span></div>
      ${rows.length ? `<div class="scroll"><table class="vbt"><thead><tr><th>Assinatura</th><th>Código</th><th>Cliente</th><th>Valor total</th><th>Status</th><th>Pagamento</th></tr></thead>
      <tbody>${rows.map(a => { const pg = pagos.has(String(a.cod)); return `<tr><td>${dt(a.ass)}</td><td><a href="#" data-cod="${esc(a.cod)}" title="Abrir contrato / trocar vendedor">${esc(a.cod)}</a></td><td>${esc(a.cli)}</td><td>${brl(a.total)}</td><td>${esc(String(a.st).replace(/^[^|]*\|\s*/, ''))}</td><td class="${pg ? 'ok' : 'lo'}">${pg ? 'Pago' : 'Não pago'}</td></tr>`; }).join('')}</tbody></table></div>` : '<p class="hint">Esse vendedor não tem contratos assinados neste mês (só pagamentos).</p>'}`;
  };
  $('vbq').addEventListener('input', () => { $('cbq').value = ''; show(); }); $('vbq').addEventListener('change', show);
  // busca por código: procura na base de propostas inteira
  const vmap = new Map(); for (const r of vends) { const k = ck(r.CNPJ); if (k && !vmap.has(k)) vmap.set(k, r); }
  const pagos = new Set(D.pagamentos.map(p => String(p.cod)));
  const f2 = n => String(n).padStart(2, '0'), dt = d => d ? `${f2(d.getUTCDate())}/${f2(d.getUTCMonth() + 1)}/${d.getUTCFullYear()} ${f2(d.getUTCHours())}:${f2(d.getUTCMinutes())}` : '-';
  const cshow = () => {
    const q = $('cbq').value.trim().toUpperCase(), box = $('vbr'); if (!q) { box.innerHTML = ''; return; }
    const hits = props.filter(r => String(r['Código'] ?? '').toUpperCase().includes(q));
    if (!hits.length) { box.innerHTML = '<p class="hint">Nenhum contrato encontrado com esse código.</p>'; return; }
    if (hits.length > 1 && !hits.some(r => String(r['Código']).toUpperCase() === q)) { box.innerHTML = `<p class="hint">${hits.length} códigos começam assim: ${hits.slice(0, 8).map(r => `<a href="#" data-cod="${esc(r['Código'])}">${esc(r['Código'])}</a>`).join(', ')}${hits.length > 8 ? '…' : ''}</p>`; return; }
    const r = hits.find(x => String(x['Código']).toUpperCase() === q) || hits[0], v = vmap.get(ck(r['CNPJ Integrador'])) || {}, cod = String(r['Código']).trim();
    const ovN = (store.vendOv || {})[cod], orig = cln(v.Vendedor) || '-';
    const novoG = ovN ? (vends.find(x => cln(x.Vendedor).toUpperCase() === ovN.toUpperCase() && cln(x.Gerente)) || {}) : null;
    const st = String(r['Stage | Status'] ?? ''), pg = pagos.has(String(r['Código']));
    const f = (l, x) => `<div><dt>${l}</dt><dd>${x}</dd></div>`;
    box.innerHTML = `<div class="vbh"><b>Contrato ${esc(r['Código'])}</b><span>${esc(st.replace(/^[^|]*\|\s*/, ''))}</span></div>
      <dl class="cbd">${f('Cliente', esc(r['Nome do cliente'] ?? '-'))}${f('Valor total', brl(+r['Valor total'] || 0))}${f('Vendedor', `<span class="vov"><input type="text" id="vovIn" list="vovL" value="${esc(ovN || orig)}" autocomplete="off" aria-label="Vendedor do contrato"><button type="button" class="pri" id="vovSave" data-cod="${esc(cod)}">Salvar</button>${ovN ? `<button type="button" id="vovUndo" data-cod="${esc(cod)}">Desfazer</button>` : ''}</span>${ovN ? `<small class="hint">Trocado manualmente. Original: ${esc(orig)}</small>` : ''}`)}${f('Gerente', esc((ovN ? cln(novoG.Gerente) : cln(v.Gerente)) || '-'))}
      ${f('Integrador', esc(r['Integrador'] ?? '-'))}${f('Parceiro', esc(r['Parceiro'] ?? '-'))}${f('Criação', dt(RG.toDate(r['Data de criação'])))}${f('Assinatura', dt(RG.toDate(r['Data de assinatura do contrato'])))}
      ${f('Pagamento F1', dt(RG.toDate(r['Data de Pagamento F1'])))}${f('No relatório do mês', pg ? '<b class="up">Pago</b>' : (/rescindido/i.test(st) ? 'Rescindido (fora do relatório)' : 'Não pago'))}</dl>`;
  };
  $('cbq').addEventListener('input', () => { $('vbq').value = ''; cshow(); });
  // troca manual de vendedor: vale para todo o relatório e fica salva no navegador
  const todos = [...new Set(vends.map(x => cln(x.Vendedor).toUpperCase()).filter(Boolean))].sort((a, b) => a.localeCompare(b, 'pt-BR'));
  if (!$('vovL')) { const dl = document.createElement('datalist'); dl.id = 'vovL'; document.body.appendChild(dl); }
  $('vovL').innerHTML = todos.map(n => `<option value="${esc(n)}">`).join('');
  const nOv = () => { const n = Object.keys(store.vendOv || {}).length; $('vovInfo').innerHTML = n ? `${n} troca(s) de vendedor ativa(s) · <a href="#" id="vovAll">ver</a>` : ''; };
  nOv();
  const regen = async cod => { await generate(); if (cod) { $('cbq').value = cod; $('cbq').dispatchEvent(new Event('input')); $('cbq').scrollIntoView({ block: 'center' }); } };
  $('vbr').addEventListener('click', async e => {
    const t = e.target;
    if (t.id === 'vovSave') { const nv = $('vovIn').value.trim().toUpperCase(), cod = t.dataset.cod;
      if (!todos.includes(nv)) { $('vovIn').setCustomValidity('Escolha um vendedor da lista'); $('vovIn').reportValidity(); return; }
      store.vendOv = store.vendOv || {}; const v0 = cln((vmap.get(ck((props.find(x => String(x['Código']).trim() === cod) || {})['CNPJ Integrador'])) || {}).Vendedor).toUpperCase();
      if (nv === v0) delete store.vendOv[cod]; else store.vendOv[cod] = nv; save(); await regen(cod); }
    else if (t.id === 'vovUndo') { delete store.vendOv[t.dataset.cod]; save(); await regen(t.dataset.cod); }
  });
  $('vovInfo').addEventListener('click', e => { if (e.target.id !== 'vovAll') return; e.preventDefault(); const o = store.vendOv || {};
    $('vbr').innerHTML = `<div class="vbh"><b>Trocas de vendedor</b></div><div class="scroll"><table class="vbt"><thead><tr><th>Código</th><th>Novo vendedor</th><th></th></tr></thead><tbody>${Object.entries(o).map(([c, n]) => `<tr><td><a href="#" data-cod="${esc(c)}">${esc(c)}</a></td><td>${esc(n)}</td><td><button type="button" id="vovUndo" data-cod="${esc(c)}">Desfazer</button></td></tr>`).join('')}</tbody></table></div>`; });
  $('vbr').addEventListener('click', e => { const c = e.target.dataset?.cod; if (c) { e.preventDefault(); $('cbq').value = c; cshow(); } });
  document.querySelectorAll('.vx').forEach(b => b.addEventListener('click', () => { const i = $(b.dataset.clear); i.value = ''; $('vbr').innerHTML = ''; i.focus(); }));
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
      <tfoot><tr><td colspan="2" class="lb">Total diário</td>${ats.map((a, j) => `<td>${int(colT(j))}</td>`).join('')}<td class="hl">${int(ats.reduce((t, a, j) => t + colT(j), 0))}</td></tr></tfoot></table></div>
      <p class="hint">Atendente pela carteira de gerentes da aba Faturamento e atendentes. Média P/H = assinaturas da hora ÷ ${ats.length} atendente(s). Na linha Total diário, a última coluna soma o total de todos os atendentes.${nSem ? ` ${int(nSem)} assinatura(s) do dia não pertencem a nenhuma carteira e ficaram fora desta tabela.` : ''}</p></section>`;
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
  c.querySelectorAll('.dl, .seg, details.cfg, .chips, button, .per, .ac .ger, .vbusca, #vbr').forEach(x => x.remove());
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
      p.innerHTML = `<header><img src="${LOGO}" alt="ConectePag"><div><b>Relatório Gerencial</b><span>${esc(sec)}</span></div><em>${esc(mes)}</em></header><main><div class="in"></div></main><footer><span>ConectePag · Diretoria · uso interno</span><span class="pn"></span></footer>`;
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
    doc.setProperties({ title: `Relatório Gerencial ConectePag · ${mes}` });
    const blob = doc.output('blob'), name = `Relatorio_Diretoria_ConectePag_${lastCfg.month}.pdf`;
    let dl = null; try { dl = await window.claude?.use?.('downloads'); } catch (e) {}
    if (dl) { try { await dl.save({ filename: name, data: blob }); m.textContent = 'PDF salvo.'; } catch (e) { m.textContent = e?.code === 'declined' ? 'Download do PDF cancelado.' : 'Não foi possível baixar o PDF aqui.'; } }
    else { const a = document.createElement('a'); a.href = URL.createObjectURL(blob); a.download = name; document.body.appendChild(a); a.click(); a.remove(); m.textContent = 'PDF gerado. Confira a pasta de downloads do navegador.'; }
  } catch (e) { console.error(e); m.textContent = e?.message === 'lib' ? 'Não foi possível carregar o gerador de PDF. Verifique a conexão e tente de novo.' : 'Erro ao gerar o PDF: ' + (e?.message || e); }
  finally { root.remove(); btn.disabled = false; btn.textContent = old; }
}
$('pdf').addEventListener('click', gerarPdf);


// ===== Dash do dia (imagem) na identidade Crédito Belenergy =====
const BEL_LOGO = 'data:image/jpeg;base64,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';
function dashHtml() {
  const D = lastD, cfg = lastCfg, v1 = lastV1, [y, mo] = cfg.month.split('-').map(Number), f2 = n => String(n).padStart(2, '0');
  let ref = lastRef; for (const a of D.assinados) if (!ref || a.ass > ref) ref = a.ass;
  const refTxt = ref ? `${f2(ref.getUTCDate())}/${f2(ref.getUTCMonth() + 1)} às ${f2(ref.getUTCHours())}:${f2(ref.getUTCMinutes())}` : '';
  const L = v1.L, T = f => L.reduce((a, g) => a + f(g), 0), pc = v => `${Math.round((v || 0) * 100)}%`;
  const FN = 'Poppins,Inter,sans-serif', Y = '#f5c518', G = '#7ac143', B = '#1aa3e8', O = '#f59e0b', GR = '#45454b';
  const tx = (x, yy, t, o = {}) => `<text x="${x}" y="${yy}" text-anchor="${o.a || 'middle'}" font-family="${FN}" font-weight="${o.w || 700}" font-size="${o.s || 13}" fill="${o.c || '#fff'}">${t}</text>`;
  const first = n => esc(String(n).split(' ')[0]);
  const engT = D.engajamento.length, engM = T(g => g.metaVend || 0), fatPag = T(g => g.fatPag);
  const card = (t, body, cls = '') => `<section class="dc ${cls}"><h3>${t}</h3>${body}</section>`;
  // 1. assinados x pagos (barras agrupadas + meta)
  const W1 = 1180, H1 = 330, n1 = L.length, mx1 = Math.max(1, ...L.map(g => Math.max(g.meta, g.ass, g.pag))) * 1.15, base1 = H1 - 62, sc1 = v => v / mx1 * (base1 - 20), gw = (W1 - 40) / n1, bw = Math.min(46, gw / 3.2);
  const svg1 = `<svg viewBox="0 0 ${W1} ${H1}" width="${W1}" height="${H1}" xmlns="http://www.w3.org/2000/svg">
    <line x1="10" x2="${W1 - 10}" y1="${base1}" y2="${base1}" stroke="#6b6b73" stroke-width="2"/>
    ${L.map((g, i) => { const cx = 20 + gw * i + gw / 2, xa = cx - bw - 3, xp = cx + 3, ha = sc1(g.ass), hp = sc1(g.pag), hm = sc1(g.meta), at = g.ating || 0;
      return `<rect x="${xa}" y="${base1 - ha}" width="${bw}" height="${ha}" rx="5" fill="${Y}"/>${tx(xa + bw / 2, base1 - ha - 7, int(g.ass), { s: 14, c: Y })}
        <rect x="${xp}" y="${base1 - hp}" width="${bw}" height="${hp}" rx="5" fill="${G}"/>${tx(xp + bw / 2, base1 - hp - 7, int(g.pag), { s: 14, c: G })}
        ${g.meta ? `<line x1="${xa - 8}" x2="${xp + bw + 8}" y1="${base1 - hm}" y2="${base1 - hm}" stroke="#fff" stroke-width="2.5" stroke-dasharray="6 4"/>${tx(xp + bw + 10, base1 - hm + 4, int(Math.round(g.meta)), { a: 'start', s: 11, c: '#d8d8de', w: 600 })}` : ''}
        ${tx(cx, base1 + 22, first(g.nome), { s: 14 })}
        <rect x="${cx - 30}" y="${base1 + 32}" width="60" height="22" rx="11" fill="${at >= (v1.ritmo ?? 1) ? G : O}"/>${tx(cx, base1 + 48, pc(at), { s: 13, c: '#1e1e20', w: 800 })}`; }).join('')}</svg>`;
  // 2. engajamento
  const eng = [...L.filter(g => g.metaVend), { nome: 'Total geral', vendReal: engT, metaVend: engM, tot: 1 }].map(g => { const p = g.metaVend ? g.vendReal / g.metaVend : 0, w = Math.min(100, p * 100);
    return `<div class="er${g.tot ? ' tot' : ''}"><span class="en">${g.tot ? 'TOTAL' : first(g.nome)}</span><span class="eb"><i style="width:${w}%"><em>${g.vendReal}/${g.metaVend}</em></i>${p < 1 ? `<u style="width:${100 - w}%"></u>` : ''}</span><b class="${p >= 1 ? 'ok' : 'lo'}">${pc(p)}</b></div>`; }).join('');
  // 3. entrega diária
  const meta = Math.max(0, +(store.edMeta ?? 12) || 0), dia = ed.dia || 1;
  const gers = L.map(g => g.nome).filter(n => !semDestaque(n)), cnt = Object.fromEntries(gers.map(g => [g, 0]));
  for (const a of D.assinados) if (a.ass.getUTCDate() === dia && a.ger in cnt) cnt[a.ger]++;
  const vals = gers.map(g => cnt[g]), W3 = 560, H3 = 300, mx3 = Math.max(meta, ...vals, 1) * 1.2, X3 = i => 34 + i * (W3 - 68) / Math.max(1, gers.length - 1), Y3 = v => 20 + (1 - v / mx3) * (H3 - 70);
  const pl = (vs, c) => `<polyline points="${vs.map((v, i) => `${X3(i)},${Y3(v)}`).join(' ')}" fill="none" stroke="${c}" stroke-width="4" stroke-linejoin="round"/>`;
  const area = vs => `<polygon points="${X3(0)},${Y3(0)} ${vs.map((v, i) => `${X3(i)},${Y3(v)}`).join(' ')} ${X3(vs.length - 1)},${Y3(0)}" fill="${G}" fill-opacity="0.18"/>`;
  const dots = (vs, cf) => vs.map((v, i) => `<circle cx="${X3(i)}" cy="${Y3(v)}" r="15" fill="${cf(v)}" stroke="#2e2e32" stroke-width="3"/>${tx(X3(i), Y3(v) + 5, v, { s: 13, c: '#1e1e20', w: 800 })}`).join('');
  const svg3 = `<svg viewBox="0 0 ${W3} ${H3}" width="${W3}" height="${H3}" xmlns="http://www.w3.org/2000/svg">
    ${[0, 1, 2, 3, 4].map(i => `<line x1="14" x2="${W3 - 14}" y1="${20 + i * (H3 - 70) / 4}" y2="${20 + i * (H3 - 70) / 4}" stroke="#3d3d41"/>`).join('')}
    ${area(vals)}${meta ? pl(gers.map(() => meta), Y) : ''}${pl(vals, G)}
    ${meta ? dots(gers.map(() => meta), () => Y) : ''}${dots(vals, v => v >= meta ? G : O)}
    ${gers.map((g, i) => tx(X3(i), H3 - 22, first(g), { s: 12 })).join('')}</svg>`;
  const totD = vals.reduce((a, b) => a + b, 0), bateu = vals.filter(v => v >= meta).length;
  // 4. top 10 por pagamentos
  const rk = new Map();
  for (const p of D.pagamentos) { if (p.ger === D.SV) continue; if (!rk.has(p.vend)) rk.set(p.vend, { vend: p.vend, ger: p.ger, n: 0, s: 0 }); const r = rk.get(p.vend); r.n++; r.s += p.capex; }
  const tops = [...rk.values()].sort((a, b) => b.n - a.n || b.s - a.s).slice(0, 10), mx4 = tops[0]?.n || 1;
  const topH = tops.map((r, i) => `<div class="tr"><span class="tp">${i + 1}</span><div class="tn"><b>${esc(r.vend)}</b><small>${esc(first(r.ger))} · ${brl(r.s)}</small></div><span class="tb"><i style="width:${Math.max(8, r.n / mx4 * 100)}%">${r.n}</i></span></div>`).join('');
  // 5. pendências por gerente (barras empilhadas por status)
  const SH = [['Proposta | Pendência documentos', 'Pend. docs', '#e8505b'], ['Proposta | Aguardando assinatura', 'Ag. assinatura', Y], ['Proposta | Contrato pendente', 'Cont. pend.', B], ['Proposta | Analisando documentos', 'Em análise', '#a78bfa'], ['Proposta | Proposta aprovada pela mesa', 'Aprov. mesa', G]];
  const pv = (g, st) => D.pendencias.filter(p => (g == null || p.ger === g) && (st == null || p.st === st));
  const gp = [...L.map(g => g.nome), D.SV].filter(g => pv(g, null).length), mx5 = Math.max(1, ...gp.map(g => pv(g, null).length));
  const pend = gp.map(g => { const n = pv(g, null).length;
    return `<div class="pr"><span class="pn">${g === D.SV ? 'SEM VÍNCULO' : first(g)}</span><span class="ps" style="width:${n / mx5 * 62}%">${SH.map(([st, , c]) => { const k = pv(g, st).length; return k ? `<i style="flex:${k};background:${c}">${k}</i>` : ''; }).join('')}</span><b>${n}</b><small>${brl(pv(g, null).reduce((a, p) => a + p.total, 0))}</small></div>`; }).join('');
  const leg = SH.map(([st, l, c]) => `<span><i style="background:${c}"></i>${l} ${pv(null, st).length}</span>`).join('');
  const k = (t, v, e, c) => `<div class="dk" style="--k:${c}"><span>${t}</span><strong>${v}</strong><em>${e}</em></div>`;
  return `<div class="dh"><img src="${BEL_LOGO}" alt="Crédito Belenergy"><div class="dt"><h1>Dashboard <span>comercial</span></h1><p>${esc(MESES[mo - 1])} de ${y} · base atualizada até ${refTxt}</p></div></div>
    <div class="dks">${k('Pagamentos F1', int(v1.pag), `de ${int(Math.round(v1.meta))} · ${pc(v1.ating)} da meta`, G)}${k('Assinaturas', int(D.assinados.length), brl(D.assinados.reduce((a, p) => a + p.total, 0)), Y)}${k('Faturado', brl(fatPag), 'pagamentos F1 do mês', B)}${k('Engajamento', pc(engM ? engT / engM : 0), `${engT} de ${engM} vendedores`, '#a78bfa')}${k('Pendências', int(D.pendencias.length), brl(D.pendencias.reduce((a, p) => a + p.total, 0)), '#e8505b')}</div>
    <div class="dg r1">${card(`Assinados x pagos por gerente <span class="lg"><i style="background:${Y}"></i>Assinaturas <i style="background:${G}"></i>Pagamentos <i class="ds"></i>Meta</span>`, svg1)}${card('Engajamento de vendedores', `<div class="eng">${eng}</div>`)}</div>
    <div class="dg r2">${card(`Entrega diária · ${f2(dia)}/${f2(mo)}`, `<p class="sub">${totD} assinaturas · ${bateu} de ${gers.length} bateram a meta de ${meta} <span class="lg"><i style="background:${Y}"></i>Meta <i style="background:${G}"></i>Assinaturas</span></p>${svg3}`)}
      ${card('Top 10 vendedores · pagamentos', `<div class="tops">${topH}</div>`)}
      ${card('Pendências por gerente', `<div class="leg">${leg}</div><div class="pend">${pend}</div>`)}</div>
    <div class="df"><span>Relatório Gerencial · uso interno</span><span>By <b class="c1">CONECTE</b><b class="c2">PAG</b></span></div>`;
}
async function gerarDash() {
  const btn = $('dashBtn'), m = $('dashMsg'); if (!lastD) return;
  btn.disabled = true; const old = btn.textContent; btn.textContent = 'Gerando dash…'; m.textContent = '';
  const root = document.createElement('div'); root.id = 'dashr';
  try {
    if (!window.html2canvas) await loadJs((window.PDF_LIBS || [])[1]);
    if (document.fonts?.ready) await document.fonts.ready;
    root.innerHTML = dashHtml(); document.body.appendChild(root);
    await Promise.all([...root.querySelectorAll('img')].map(i => i.decode().catch(() => {})));
    svgInline(root); await Promise.all([...root.querySelectorAll('img')].map(i => i.decode().catch(() => {})));
    const cv = await window.html2canvas(root, { scale: 1.5, backgroundColor: '#262628', logging: false });
    const blob = await new Promise(r => cv.toBlob(r, 'image/png')), name = `Dash ${lastCfg.month} (${new Date().toLocaleDateString('pt-BR').replace(/\//g, '-')}).png`;
    let dl = null; try { dl = await window.claude?.use?.('downloads'); } catch (e) {}
    if (dl) { try { await dl.save({ filename: name, data: blob }); m.textContent = 'Dash salvo.'; } catch (e) { m.textContent = e?.code === 'declined' ? 'Download cancelado.' : 'Não foi possível baixar aqui.'; } }
    else { const a = document.createElement('a'); a.href = URL.createObjectURL(blob); a.download = name; document.body.appendChild(a); a.click(); a.remove(); m.textContent = 'Dash baixado. Confira a pasta de downloads do navegador.'; }
  } catch (e) { console.error(e); m.textContent = e?.message === 'lib' ? 'Não foi possível carregar o gerador de imagem. Verifique a conexão.' : 'Erro ao gerar o dash: ' + (e?.message || e); }
  finally { root.remove(); btn.disabled = false; btn.textContent = old; }
}

}
