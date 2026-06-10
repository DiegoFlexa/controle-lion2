<!DOCTYPE html>
<html lang="pt-BR">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>Lion Mining – Registro de Viagens</title>
<script src="https://cdnjs.cloudflare.com/ajax/libs/xlsx/0.18.5/xlsx.min.js"></script>
<style>
*{margin:0;padding:0;box-sizing:border-box}
body{font-family:'Segoe UI',sans-serif;background:linear-gradient(135deg,#667eea,#764ba2);min-height:100vh;padding:10px}
.container{max-width:520px;margin:0 auto;background:#fff;border-radius:15px;box-shadow:0 20px 60px rgba(0,0,0,.3);overflow:hidden}
.header{background:linear-gradient(135deg,#667eea,#764ba2);color:#fff;padding:18px;text-align:center;position:relative}
.header h1{font-size:22px;margin-bottom:4px}
.header p{font-size:12px;opacity:.9}
.sync-dot{display:inline-block;width:8px;height:8px;border-radius:50%;background:#4cff91;margin-right:5px;vertical-align:middle}
.sync-dot.syncing{background:#ffc107;animation:pulse 1s infinite}
.sync-dot.error{background:#ff4757}
@keyframes pulse{0%,100%{opacity:1}50%{opacity:.3}}
.tabs{display:flex;background:#f8f9fa;border-bottom:2px solid #eee}
.tab-btn{flex:1;padding:12px 2px;background:none;border:none;cursor:pointer;font-weight:600;font-size:11px;color:#666;border-bottom:3px solid transparent;margin-bottom:-2px;transition:.2s}
.tab-btn.active{color:#667eea;border-bottom-color:#667eea;background:#fff}
.tab-content{display:none;padding:18px;animation:fi .25s}
.tab-content.active{display:block}
@keyframes fi{from{opacity:0}to{opacity:1}}
.form-group{margin-bottom:14px}
label{display:block;margin-bottom:5px;font-weight:600;color:#333;font-size:13px}
input,select{width:100%;padding:11px;border:2px solid #ddd;border-radius:8px;font-size:14px;font-family:inherit;transition:.2s}
input:focus{outline:none;border-color:#667eea;box-shadow:0 0 0 3px rgba(102,126,234,.1)}
.row{display:grid;grid-template-columns:1fr 1fr;gap:10px}
.btn{width:100%;padding:13px;border:none;border-radius:8px;font-weight:600;cursor:pointer;font-size:14px;transition:.2s;margin-top:8px}
.btn-primary{background:linear-gradient(135deg,#667eea,#764ba2);color:#fff}
.btn-primary:hover{transform:translateY(-2px);box-shadow:0 8px 20px rgba(102,126,234,.35)}
.btn-primary:disabled{opacity:.6;transform:none;cursor:not-allowed}
.btn-secondary{background:#eee;color:#333}
.btn-danger{background:#ff4757;color:#fff}
.alert{padding:11px;border-radius:8px;margin-bottom:12px;font-size:13px;font-weight:500}
.alert-success{background:#d4edda;color:#155724}
.alert-error{background:#f8d7da;color:#721c24}
.card{background:#f8f9fa;border-left:4px solid #667eea;padding:12px;margin-bottom:10px;border-radius:6px;font-size:12px}
.card.pending{background:#fff9e6;border-left-color:#ffc107}
.card-header{font-weight:700;color:#333;font-size:13px;margin-bottom:6px;display:flex;justify-content:space-between;align-items:center}
.card-grid{display:grid;grid-template-columns:1fr 1fr;gap:6px;margin-top:6px}
.card-item{background:#fff;padding:6px;border-radius:4px}
.card-item-label{color:#888;font-size:11px}
.card-item-value{color:#333;font-weight:600;margin-top:2px}
.badge{padding:3px 8px;border-radius:12px;font-size:11px;font-weight:600}
.badge-ok{background:#d4edda;color:#155724}
.badge-warn{background:#fff3cd;color:#856404}
.stats-grid{display:grid;grid-template-columns:1fr 1fr;gap:10px;margin-bottom:18px}
.stat{background:linear-gradient(135deg,#667eea,#764ba2);color:#fff;padding:14px;border-radius:8px;text-align:center}
.stat-label{font-size:11px;opacity:.85;margin-bottom:4px}
.stat-value{font-size:26px;font-weight:700}
.empty{text-align:center;padding:36px 20px;color:#aaa}
.empty-icon{font-size:44px;margin-bottom:8px}
.search{margin-bottom:12px}
.filter-row{display:flex;gap:8px;margin-bottom:12px;overflow-x:auto;padding-bottom:4px}
.filter-btn{padding:5px 12px;border:2px solid #ddd;background:#fff;border-radius:20px;cursor:pointer;font-size:12px;white-space:nowrap;transition:.2s}
.filter-btn.active{background:#667eea;color:#fff;border-color:#667eea}
.modal{display:none;position:fixed;inset:0;background:rgba(0,0,0,.5);z-index:1000;align-items:center;justify-content:center;padding:16px}
.modal.open{display:flex}
.modal-box{background:#fff;border-radius:14px;padding:20px;width:100%;max-width:400px;max-height:85vh;overflow-y:auto}
.modal-close{float:right;font-size:22px;cursor:pointer;color:#aaa;line-height:1}
.export-row{display:grid;grid-template-columns:1fr 1fr;gap:10px}
.note{font-size:11px;color:#999;margin-top:4px}
.info-box{padding:11px;border-radius:8px;margin-bottom:14px;font-size:12px}
.info-blue{background:#e7f3ff;color:#0066cc}
.info-yellow{background:#fff3cd;color:#856404}
.spinner{display:inline-block;width:14px;height:14px;border:2px solid #fff;border-top-color:transparent;border-radius:50%;animation:spin 0.7s linear infinite;vertical-align:middle;margin-right:6px}
@keyframes spin{to{transform:rotate(360deg)}}
.loading-overlay{text-align:center;padding:40px;color:#667eea;font-weight:600}
</style>
</head>
<body>
<div class="container">
  <div class="header">
    <h1>🚚 LION MINING</h1>
    <p><span class="sync-dot" id="sync-dot"></span><span id="sync-label">Conectando…</span></p>
  </div>

  <div class="tabs">
    <button class="tab-btn active" onclick="goTab('entrada',this)">📥 Entrada</button>
    <button class="tab-btn" onclick="goTab('saida',this)">📤 Saída</button>
    <button class="tab-btn" onclick="goTab('historico',this)">📋 Histórico</button>
    <button class="tab-btn" onclick="goTab('stats',this)">📊 Stats</button>
    <button class="tab-btn" onclick="goTab('export',this)">💾 Export</button>
  </div>

  <!-- ENTRADA -->
  <div id="entrada" class="tab-content active">
    <div id="alert-ent"></div>
    <div class="info-box info-blue">✅ Registre a chegada do caminhão ao pátio</div>
    <div class="form-group">
      <label>🔶 Placa do Cavalo *</label>
      <input id="ent-placa" placeholder="Ex: QXJ9H00" maxlength="8" style="text-transform:uppercase">
    </div>
    <div class="row">
      <div class="form-group">
        <label>📅 Data Chegada *</label>
        <input type="date" id="ent-data">
      </div>
      <div class="form-group">
        <label>🕐 Hora Chegada *</label>
        <input type="time" id="ent-hora">
      </div>
    </div>
    <div class="form-group">
      <label>📝 Nota (opcional)</label>
      <input id="ent-nota" placeholder="Ex: avaria, amassado…">
    </div>
    <button class="btn btn-primary" id="btn-ent" onclick="registrarEntrada()">✅ Registrar Entrada</button>
    <button class="btn btn-secondary" onclick="limparEntrada()">🔄 Limpar</button>
    <p class="note" style="margin-top:10px;text-align:center">🌐 Base compartilhada — dados visíveis para todos os usuários</p>
  </div>

  <!-- SAÍDA -->
  <div id="saida" class="tab-content">
    <div id="alert-sai"></div>
    <div class="info-box info-yellow">⚠️ Selecione o caminhão e informe peso e hora de saída</div>
    <div class="search"><input id="search-sai" placeholder="🔍 Buscar placa em andamento…" oninput="renderPending()"></div>
    <div id="pending-list"><div class="loading-overlay">⏳ Carregando…</div></div>
  </div>

  <!-- HISTÓRICO -->
  <div id="historico" class="tab-content">
    <div class="search"><input id="search-hist" placeholder="🔍 Buscar placa…" oninput="renderHist()"></div>
    <div class="filter-row">
      <button class="filter-btn active" onclick="setFilter('todos',this)">Todos</button>
      <button class="filter-btn" onclick="setFilter('hoje',this)">Hoje</button>
      <button class="filter-btn" onclick="setFilter('semana',this)">7 dias</button>
      <button class="filter-btn" onclick="setFilter('mes',this)">30 dias</button>
    </div>
    <div id="hist-list"><div class="loading-overlay">⏳ Carregando…</div></div>
  </div>

  <!-- STATS -->
  <div id="stats" class="tab-content">
    <div id="stats-box"><div class="loading-overlay">⏳ Carregando…</div></div>
  </div>

  <!-- EXPORT -->
  <div id="export" class="tab-content">
    <div class="info-box info-blue"><strong>📊 Exportar Dados</strong><br><span style="color:#444">Exporte a base compartilhada para Excel ou CSV.</span></div>
    <div class="export-row">
      <button class="btn btn-primary" onclick="exportCSV()">📥 CSV</button>
      <button class="btn btn-primary" onclick="exportXLSX()">📥 Excel</button>
    </div>
    <button class="btn btn-danger" onclick="clearAll()" style="margin-top:16px">🗑️ Limpar Todos os Dados</button>
    <p class="note" style="text-align:center;margin-top:8px">⚠️ Apaga a base de TODOS os usuários</p>
  </div>
</div>

<!-- MODAL SAÍDA -->
<div class="modal" id="modal-sai">
  <div class="modal-box">
    <span class="modal-close" onclick="closeModal()">✕</span>
    <h2 style="margin-bottom:14px;color:#333">📤 Registrar Saída</h2>
    <div id="modal-info" class="info-box info-blue" style="margin-bottom:14px"></div>
    <div class="form-group"><label>📅 Data Saída *</label><input type="date" id="mod-data"></div>
    <div class="form-group"><label>🕐 Hora Saída *</label><input type="time" id="mod-hora"></div>
    <div class="form-group"><label>⚖️ Peso (kg)</label><input type="number" id="mod-peso" placeholder="Ex: 45000" step="100" min="0"></div>
    <div class="form-group"><label>📝 Nota adicional</label><input id="mod-nota" placeholder="Ex: descarregamento ok"></div>
    <div class="info-box info-blue" style="margin-bottom:14px">⏱️ Tempo: <strong id="mod-tempo">--</strong> min</div>
    <button class="btn btn-primary" id="btn-sai" onclick="confirmarSaida()">✅ Confirmar Saída</button>
    <button class="btn btn-secondary" onclick="closeModal()">❌ Cancelar</button>
  </div>
</div>

<script>
// ── KEYS ──────────────────────────────────────────────
const KEY_ENT = 'lion:entradas';
const KEY_VIA = 'lion:viagens';

// ── STATE ──────────────────────────────────────────────
let entradas = [];
let viagens  = [];
let filtro   = 'todos';
let modalId  = null;

// ── SYNC STATUS ───────────────────────────────────────
function setSyncStatus(status){
  const dot   = document.getElementById('sync-dot');
  const label = document.getElementById('sync-label');
  dot.className = 'sync-dot';
  if(status==='ok'){    dot.classList.add('');       label.textContent='Base Online ✓'; }
  if(status==='sync'){  dot.classList.add('syncing');label.textContent='Sincronizando…'; }
  if(status==='error'){ dot.classList.add('error');  label.textContent='Erro de conexão'; }
}

// ── STORAGE HELPERS ───────────────────────────────────
async function loadAll(){
  setSyncStatus('sync');
  try {
    const [rE, rV] = await Promise.all([
      window.storage.get(KEY_ENT, true),
      window.storage.get(KEY_VIA, true)
    ]);
    entradas = rE ? JSON.parse(rE.value) : [];
    viagens  = rV ? JSON.parse(rV.value) : [];
    setSyncStatus('ok');
  } catch(e){
    // chaves vazias lançam erro — trata como array vazio
    try { const r = await window.storage.get(KEY_ENT, true); entradas = r ? JSON.parse(r.value) : []; } catch(_){ entradas=[]; }
    try { const r = await window.storage.get(KEY_VIA, true); viagens  = r ? JSON.parse(r.value) : []; } catch(_){ viagens=[]; }
    setSyncStatus('ok');
  }
}

async function saveEntradas(){
  setSyncStatus('sync');
  try { await window.storage.set(KEY_ENT, JSON.stringify(entradas), true); setSyncStatus('ok'); }
  catch(e){ setSyncStatus('error'); throw e; }
}

async function saveViagens(){
  setSyncStatus('sync');
  try { await window.storage.set(KEY_VIA, JSON.stringify(viagens), true); setSyncStatus('ok'); }
  catch(e){ setSyncStatus('error'); throw e; }
}

// ── INIT ──────────────────────────────────────────────
(async function init(){
  document.getElementById('ent-data').value = today();
  await loadAll();
  renderPending();
  renderHist();
  renderStats();
  // auto-refresh a cada 15s
  setInterval(async ()=>{
    await loadAll();
    renderPending();
    renderHist();
    renderStats();
  }, 15000);
})();

// ── TABS ──────────────────────────────────────────────
function goTab(id, btn){
  document.querySelectorAll('.tab-content').forEach(el=>el.classList.remove('active'));
  document.querySelectorAll('.tab-btn').forEach(el=>el.classList.remove('active'));
  document.getElementById(id).classList.add('active');
  btn.classList.add('active');
  if(id==='saida')    renderPending();
  if(id==='historico')renderHist();
  if(id==='stats')    renderStats();
}

// ── ALERT ──────────────────────────────────────────────
function showAlert(id, msg, type='success'){
  const el = document.getElementById(id);
  el.innerHTML = `<div class="alert alert-${type}">${msg}</div>`;
  setTimeout(()=>{ el.innerHTML=''; }, 4000);
}

function setLoading(btnId, loading){
  const btn = document.getElementById(btnId);
  if(!btn) return;
  btn.disabled = loading;
  btn.innerHTML = loading
    ? `<span class="spinner"></span>Salvando…`
    : (btnId==='btn-ent' ? '✅ Registrar Entrada' : '✅ Confirmar Saída');
}

// ── ENTRADA ───────────────────────────────────────────
async function registrarEntrada(){
  const placa = document.getElementById('ent-placa').value.trim().toUpperCase();
  const data  = document.getElementById('ent-data').value;
  const hora  = document.getElementById('ent-hora').value;
  const nota  = document.getElementById('ent-nota').value.trim();
  if(!placa){ showAlert('alert-ent','❌ Informe a placa','error'); return; }
  if(!data)  { showAlert('alert-ent','❌ Informe a data','error'); return; }
  if(!hora)  { showAlert('alert-ent','❌ Informe a hora','error'); return; }

  setLoading('btn-ent', true);
  try {
    await loadAll(); // garantir dados mais recentes
    entradas.push({ id: Date.now(), placa, data, hora, nota, ts: new Date().toISOString() });
    await saveEntradas();
    showAlert('alert-ent','✅ Entrada registrada e salva na base!');
    limparEntrada();
  } catch(e){
    showAlert('alert-ent','❌ Erro ao salvar. Tente novamente.','error');
  } finally {
    setLoading('btn-ent', false);
  }
}

function limparEntrada(){
  document.getElementById('ent-placa').value='';
  document.getElementById('ent-hora').value='';
  document.getElementById('ent-nota').value='';
  document.getElementById('ent-data').value=today();
}

// ── PENDING ───────────────────────────────────────────
function renderPending(){
  const q = (document.getElementById('search-sai').value||'').toUpperCase();
  const list = entradas.filter(e=>!q||e.placa.includes(q)).sort((a,b)=>b.id-a.id);
  const c = document.getElementById('pending-list');
  if(!list.length){
    c.innerHTML=`<div class="empty"><div class="empty-icon">📭</div>Nenhum caminhão em andamento</div>`;
    return;
  }
  c.innerHTML = list.map(e=>{
    const min = Math.round((Date.now()-new Date(e.ts))/60000);
    return `<div class="card pending">
      <div class="card-header">${e.placa}<span class="badge badge-warn">${min} min</span></div>
      <div class="card-grid">
        <div class="card-item"><div class="card-item-label">Chegada</div><div class="card-item-value">${e.data} ${e.hora}</div></div>
        <div class="card-item"><div class="card-item-label">Aguardando</div><div class="card-item-value">${min} min</div></div>
      </div>
      ${e.nota?`<div class="note">📝 ${e.nota}</div>`:''}
      <button class="btn btn-primary" onclick="openModal(${e.id})" style="font-size:12px;padding:8px;margin-top:8px">📤 Registrar Saída</button>
      <button class="btn btn-danger" onclick="cancelarEntrada(${e.id})" style="font-size:11px;padding:6px;margin-top:6px">🗑️ Cancelar</button>
    </div>`;
  }).join('');
}

async function cancelarEntrada(id){
  if(!confirm('Cancelar esta entrada?')) return;
  await loadAll();
  entradas = entradas.filter(e=>e.id!==id);
  await saveEntradas();
  showAlert('alert-sai','✅ Entrada cancelada');
  renderPending();
}

// ── MODAL ─────────────────────────────────────────────
function openModal(id){
  const ent = entradas.find(e=>e.id===id);
  if(!ent) return;
  modalId = id;
  document.getElementById('modal-info').innerHTML =
    `<strong>Placa: ${ent.placa}</strong><br>Chegada: ${ent.data} ${ent.hora}`;
  document.getElementById('mod-data').value = ent.data;
  document.getElementById('mod-hora').value = '';
  document.getElementById('mod-peso').value = '';
  document.getElementById('mod-nota').value = '';
  document.getElementById('mod-tempo').textContent = '--';
  document.getElementById('btn-sai').disabled = false;
  document.getElementById('btn-sai').innerHTML = '✅ Confirmar Saída';

  const calc = ()=>{
    const ds = document.getElementById('mod-data').value;
    const hs = document.getElementById('mod-hora').value;
    if(ds && hs){
      const diff = (new Date(`${ds}T${hs}`) - new Date(`${ent.data}T${ent.hora}`))/60000;
      document.getElementById('mod-tempo').textContent = diff>=0 ? Math.round(diff) : '❌ Inválido';
    }
  };
  document.getElementById('mod-data').oninput = calc;
  document.getElementById('mod-hora').oninput = calc;
  document.getElementById('modal-sai').classList.add('open');
}

function closeModal(){ document.getElementById('modal-sai').classList.remove('open'); modalId=null; }

async function confirmarSaida(){
  const ent = entradas.find(e=>e.id===modalId);
  if(!ent){ closeModal(); return; }
  const ds = document.getElementById('mod-data').value;
  const hs = document.getElementById('mod-hora').value;
  const peso= document.getElementById('mod-peso').value;
  const nota= document.getElementById('mod-nota').value.trim();
  if(!ds||!hs){ alert('Informe data e hora de saída'); return; }
  const dtE = new Date(`${ent.data}T${ent.hora}`);
  const dtS = new Date(`${ds}T${hs}`);
  if(dtS<=dtE){ alert('Hora de saída deve ser após a chegada'); return; }

  setLoading('btn-sai', true);
  try {
    await loadAll();
    viagens.push({
      id: Date.now(), placa: ent.placa,
      data_chegada: ent.data, hora_chegada: ent.hora,
      data_saida: ds, hora_saida: hs,
      peso: peso ? parseInt(peso) : null,
      nota_entrada: ent.nota, nota_saida: nota,
      ts: new Date().toISOString()
    });
    entradas = entradas.filter(e=>e.id!==modalId);
    await Promise.all([saveEntradas(), saveViagens()]);
    showAlert('alert-sai','✅ Saída registrada e salva na base!');
    closeModal();
    renderPending();
    renderHist();
    renderStats();
  } catch(e){
    alert('Erro ao salvar. Tente novamente.');
  } finally {
    setLoading('btn-sai', false);
  }
}

// ── HISTÓRICO ─────────────────────────────────────────
function setFilter(f, btn){
  filtro = f;
  document.querySelectorAll('.filter-btn').forEach(b=>b.classList.remove('active'));
  btn.classList.add('active');
  renderHist();
}

function renderHist(){
  const q = (document.getElementById('search-hist').value||'').toUpperCase();
  const agora = Date.now();
  const limites = { hoje:-1, semana:7*86400000, mes:30*86400000, todos:Infinity };

  let lista = viagens.filter(v=>{
    const okQ = !q || v.placa.includes(q);
    const dt = new Date(v.ts);
    let okD = true;
    if(filtro==='hoje')  okD = dt.toDateString()===new Date().toDateString();
    else if(filtro!=='todos') okD = (agora-dt) <= limites[filtro];
    return okQ && okD;
  }).sort((a,b)=>b.id-a.id);

  const c = document.getElementById('hist-list');
  if(!lista.length){ c.innerHTML=`<div class="empty"><div class="empty-icon">📭</div>Nenhuma viagem no período</div>`; return; }
  c.innerHTML = lista.map(v=>{
    const min = Math.round((new Date(`${v.data_saida}T${v.hora_saida}`)-new Date(`${v.data_chegada}T${v.hora_chegada}`))/60000);
    const tons = v.peso ? (v.peso/1000).toFixed(2)+' t' : 'N/A';
    return `<div class="card">
      <div class="card-header">${v.placa}<span class="badge badge-ok">${min} min</span></div>
      <div class="card-grid">
        <div class="card-item"><div class="card-item-label">Chegada</div><div class="card-item-value">${v.data_chegada} ${v.hora_chegada}</div></div>
        <div class="card-item"><div class="card-item-label">Saída</div><div class="card-item-value">${v.data_saida} ${v.hora_saida}</div></div>
        <div class="card-item"><div class="card-item-label">Peso</div><div class="card-item-value">${tons}</div></div>
        <div class="card-item"><div class="card-item-label">Tempo</div><div class="card-item-value">${min} min</div></div>
      </div>
      ${v.nota_entrada?`<div class="note">📥 ${v.nota_entrada}</div>`:''}
      ${v.nota_saida?`<div class="note">📤 ${v.nota_saida}</div>`:''}
      <div class="note">Registrado: ${new Date(v.ts).toLocaleString('pt-BR')}</div>
      <button class="btn btn-danger" onclick="deletarViagem(${v.id})" style="font-size:11px;padding:6px;margin-top:8px">🗑️ Deletar</button>
    </div>`;
  }).join('');
}

async function deletarViagem(id){
  if(!confirm('Deletar esta viagem?')) return;
  await loadAll();
  viagens = viagens.filter(v=>v.id!==id);
  await saveViagens();
  renderHist();
  renderStats();
}

// ── STATS ─────────────────────────────────────────────
function renderStats(){
  const c = document.getElementById('stats-box');
  if(!viagens.length){ c.innerHTML=`<div class="empty"><div class="empty-icon">📊</div>Nenhum dado disponível</div>`; return; }
  const total   = viagens.length;
  const placas  = new Set(viagens.map(v=>v.placa)).size;
  const pesoTot = viagens.reduce((s,v)=>s+(v.peso||0),0);
  const tempoMed= Math.round(viagens.reduce((s,v)=>{
    return s+(new Date(`${v.data_saida}T${v.hora_saida}`)-new Date(`${v.data_chegada}T${v.hora_chegada}`));
  },0)/total/60000);
  const cnt={};
  viagens.forEach(v=>{ cnt[v.placa]=(cnt[v.placa]||0)+1; });
  const [topP,topQ] = Object.entries(cnt).sort((a,b)=>b[1]-a[1])[0];
  c.innerHTML=`
    <div class="stats-grid">
      <div class="stat"><div class="stat-label">VIAGENS</div><div class="stat-value">${total}</div></div>
      <div class="stat"><div class="stat-label">PLACAS</div><div class="stat-value">${placas}</div></div>
      <div class="stat"><div class="stat-label">PESO TOTAL</div><div class="stat-value">${(pesoTot/1000).toFixed(1)}</div><div class="stat-label">toneladas</div></div>
      <div class="stat"><div class="stat-label">TEMPO MÉDIO</div><div class="stat-value">${tempoMed}</div><div class="stat-label">minutos</div></div>
    </div>
    <div class="info-box info-blue">🏆 <strong>Maior frequência:</strong> ${topP} — ${topQ} viagem${topQ>1?'s':''}</div>`;
}

// ── EXPORT ────────────────────────────────────────────
function buildRows(){
  return viagens.map(v=>{
    const min=Math.round((new Date(`${v.data_saida}T${v.hora_saida}`)-new Date(`${v.data_chegada}T${v.hora_chegada}`))/60000);
    return{Placa:v.placa,'Data Chegada':v.data_chegada,'Hora Chegada':v.hora_chegada,
      'Data Saída':v.data_saida,'Hora Saída':v.hora_saida,'Peso (kg)':v.peso||'',
      'Tempo (min)':min,'Nota Entrada':v.nota_entrada||'','Nota Saída':v.nota_saida||''};
  });
}
function exportCSV(){
  if(!viagens.length){ alert('Nenhum dado para exportar'); return; }
  const rows=buildRows(), cols=Object.keys(rows[0]);
  const csv=[cols.join(','),...rows.map(r=>cols.map(k=>`"${r[k]}"`).join(','))].join('\n');
  dl(new Blob([csv],{type:'text/csv;charset=utf-8;'}),`viagens_${today()}.csv`);
}
function exportXLSX(){
  if(!viagens.length){ alert('Nenhum dado para exportar'); return; }
  const ws=XLSX.utils.json_to_sheet(buildRows());
  const wb=XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb,ws,'Viagens');
  XLSX.writeFile(wb,`viagens_${today()}.xlsx`);
}
function dl(blob,name){ const a=document.createElement('a'); a.href=URL.createObjectURL(blob); a.download=name; a.click(); }
function today(){ return new Date().toISOString().split('T')[0]; }

async function clearAll(){
  if(!confirm('Apagar TODOS os dados da base compartilhada?')) return;
  if(!confirm('Tem certeza? Isso afeta TODOS os usuários.')) return;
  try {
    await Promise.all([
      window.storage.delete(KEY_ENT, true),
      window.storage.delete(KEY_VIA, true)
    ]);
    entradas=[]; viagens=[];
    renderPending(); renderHist(); renderStats();
    alert('✅ Base limpa com sucesso');
  } catch(e){ alert('Erro ao limpar dados'); }
}
</script>
</body>
</html>
