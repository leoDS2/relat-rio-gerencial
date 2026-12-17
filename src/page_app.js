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

let props = null, vends = null, lastBlob = null, lastName = '';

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

function setStatus(n, cls, txt) { const d = $('d' + n); d.classList.remove('done', 'err'); if (cls) d.classList.add(cls); $('s' + n).textContent = txt; }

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
    } else {
      if (!rows.length || !('CNPJ' in rows[0]) || !('Gerente' in rows[0])) { vends = null; setStatus(n, 'err', 'Esperava as colunas CNPJ, Vendedor, Gerente e Atendente.'); }
      else { vends = rows; setStatus(n, 'done', `${file.name} · ${int(rows.length)} CNPJs`); }
    }
  } catch (e) { setStatus(n, 'err', 'Não consegui ler este arquivo. Confira se é o .xlsx certo.'); }
  $('go').disabled = !(props && vends);
  $('hint').textContent = props && vends ? 'Tudo pronto. Clique em Gerar relatório.' : 'Envie as duas bases para liberar o botão.';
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
  const L = d.linhas, T = f => L.reduce((a, g) => a + f(g), 0);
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
  $('res').innerHTML = `
    <div class="hero">${gauge(ating, ritmo)}
      <div><h2>${esc(MESES[mo - 1])} de ${esc(y)}: ${int(pag)} pagamentos de ${int(Math.round(meta))} da meta (${Math.round(ating * 100)}%)</h2>
      <p class="hint">${ritmo != null ? `Ritmo esperado até ${esc(refTxt)}: ${Math.round(ritmo * 100)}% da meta (${int(Math.round(meta * ritmo))} pagamentos). ${ating >= ritmo ? `<b class="up">Acima do ritmo em ${int(Math.round(pag - meta * ritmo))} pagamentos.</b>` : `<b class="down">Faltam ${int(Math.round(meta * ritmo - pag))} pagamentos para alcançar o ritmo.</b>`} ` : ''}Faltam ${int(Math.max(0, Math.round(meta - pag)))} pagamentos para bater a meta do mês.</p></div></div>
    <div class="kpis">
      <div class="kpi"><span>Pagamentos F1</span><strong>${int(pag)}</strong><em>${brl(fat)} faturado</em></div>
      <div class="kpi"><span>Assinaturas no mês</span><strong>${int(d.assinados.length)}</strong><em>${int(T(g => g.naoPagos))} ainda não pagas</em></div>
      <div class="kpi"><span>Vendedores engajados</span><strong>${int(d.engajamento.length)}</strong><em>meta ${int(T(g => g.metaVend))} · ${T(g => g.metaVend) ? Math.round(d.engajamento.length / T(g => g.metaVend) * 100) : 0}% atingido</em></div>
      <div class="kpi"><span>Pendências comerciais</span><strong>${int(pendN)}</strong><em>${brl(pendV)}</em></div>
    </div>
    ${d.warnings.map(w => `<p class="warn">${esc(w)}</p>`).join('')}
    <div class="dl"><p><b>${esc(lastName)}</b><br><span class="hint">9 abas, com a formatação e as fórmulas do relatório original.</span></p>
      <button class="pri" id="baixar">Baixar planilha</button></div>
    <p class="hint" id="dlmsg"></p>
    <div class="scroll"><table class="stack"><thead><tr><th>Gerente</th><th>Meta</th><th>Assinaturas</th><th>Pagamentos</th><th>Atingido</th><th>Pend. pagamento</th><th>Faturado</th><th>Vendedores</th></tr></thead>
    <tbody>${L.map(g => `<tr><td>${esc(g.nome)}</td><td>${int(Math.round(g.meta))}</td><td>${int(g.ass)}</td><td>${int(g.pag)}</td><td>${bar(g.ating || 0)}</td><td>${int(g.naoPagos)}</td><td>${brl(g.fatPag)}</td><td>${g.vendReal} de ${g.metaVend}</td></tr>`).join('')}</tbody>
    <tfoot><tr><td>Total geral</td><td>${int(Math.round(meta))}</td><td>${int(T(g => g.ass))}</td><td>${int(pag)}</td><td>${bar(ating)}</td><td>${int(T(g => g.naoPagos))}</td><td>${brl(fat)}</td><td>${T(g => g.vendReal)} de ${T(g => g.metaVend)}</td></tr></tfoot></table></div>
    <section class="top"><div class="toph"><h2>Top 10 vendedores</h2>
      <div class="seg" role="group" aria-label="Ordenar ranking"><button id="tq" aria-pressed="true">Por pagamentos</button><button id="tf" aria-pressed="false">Por faturado</button><button id="ta" aria-pressed="false">Por assinaturas</button></div></div>
      <ol id="topl"></ol></section>
    <p class="hint">Pendências por status: ${d.PEND.map((s, i) => `${esc(s.replace('Proposta | ', ''))} ${st(i)}`).join(' · ')}.</p>`;
  $('res').hidden = false;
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

function gauge(v, r) {
  const pt = f => { const a = Math.PI * (1 - Math.min(Math.max(f, 0), 1)); return [100 + 80 * Math.cos(a), 100 - 80 * Math.sin(a)]; };
  const arc = 'M20 100 A80 80 0 0 1 180 100';
  let mk = '';
  if (r != null) { const a = Math.PI * (1 - Math.min(r, 1)), x1 = 100 + 64 * Math.cos(a), y1 = 100 - 64 * Math.sin(a), x2 = 100 + 98 * Math.cos(a), y2 = 100 - 98 * Math.sin(a);
    mk = `<line x1="${x1.toFixed(1)}" y1="${y1.toFixed(1)}" x2="${x2.toFixed(1)}" y2="${y2.toFixed(1)}" class="gm"/><text x="${x2.toFixed(1)}" y="${(y2 - 4).toFixed(1)}" class="gl" text-anchor="${r < .4 ? 'end' : r > .6 ? 'start' : 'middle'}">ritmo ${Math.round(r * 100)}%</text>`; }
  const cls = r == null || v >= r ? 'gv ok' : 'gv lo';
  return `<svg class="gauge" viewBox="-20 -22 240 140" role="img" aria-label="Meta atingida: ${Math.round(v * 100)}%">
    <path d="${arc}" class="gb" pathLength="100"/><path d="${arc}" class="${cls}" pathLength="100" stroke-dasharray="${Math.min(v, 1) * 100} 100"/>${mk}
    <text x="100" y="88" class="gp" text-anchor="middle">${Math.round(v * 100)}%</text><text x="100" y="108" class="gs" text-anchor="middle">da meta</text>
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

// eventos
for (const n of [1, 2]) {
  const inp = $('f' + n), d = $('d' + n);
  inp.addEventListener('change', () => onFile(n, inp.files[0]));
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
}
