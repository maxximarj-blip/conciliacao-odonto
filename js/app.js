/* =====================================================================
   Conciliação de Produção Odontológica — app (Supabase + GitHub Pages)
   ===================================================================== */
(() => {
const $ = s => document.querySelector(s);
const esc = s => String(s ?? '').replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
const brl = v => (+v || 0).toLocaleString('pt-BR', { style: 'currency', currency: 'BRL' });
const n0 = v => (+v || 0).toLocaleString('pt-BR');
const dtf = v => v ? new Date(v).toLocaleString('pt-BR', { day: '2-digit', month: '2-digit', year: '2-digit', hour: '2-digit', minute: '2-digit' }) : '—';
const GENERIC = /cl[ií]nico geral|sem dentista|n[aã]o informado|avalia[cç][aã]o|^$/i;
const FORMAS = { percentual: 'Percentual', diaria: 'Diária fixa', fixo: 'Fixo mensal' };
const MESES = ['Janeiro', 'Fevereiro', 'Março', 'Abril', 'Maio', 'Junho', 'Julho', 'Agosto', 'Setembro', 'Outubro', 'Novembro', 'Dezembro'];
const compLabel = c => { if (!c) return ''; const [y, m] = String(c).split('-'); return `${MESES[+m - 1]}/${y}`; };

const CFG = window.APP_CONFIG || {};
const S = {
  user: null, perfil: null,
  cad: { dentistas: [], especialidades: [], regras: [] },
  conc: null,          // linha da tabela conciliacoes (ou {competencia, novo:true})
  ro: false,           // competência fechada → somente leitura
  sys: null, denFiles: [],
  situacoes: [], sitBase: new Set(),
  overrides: {}, overridesAuto: {}, aprovadas: {}, pagamentos: [], decAtend: {}, diarias: {}, resolucoes: {}, lancamentos: {}, splits: {}, pendView: { dent: '', q: '', page: 0, f: 'abertas' },
  result: null, view: { orig: 'todas', dent: '', q: '', page: 0 }, divView: { f: 'pend', page: 0 },
  editId: null, audFiltro: '',
};

/* ===================== Supabase ===================== */
if (!CFG.supabaseUrl || !CFG.supabaseAnonKey || /SEU-PROJETO|COLE_AQUI/.test(CFG.supabaseUrl + CFG.supabaseAnonKey)) {
  document.body.innerHTML = `<div style="max-width:560px;margin:80px auto;font-family:Manrope,sans-serif;padding:24px;background:#fff;border-radius:14px;border:1px solid #dfe8e6">
    <h2 style="margin-top:0">Falta configurar o Supabase</h2><p>Edite o arquivo <b>js/config.js</b> com a URL e a chave <i>anon public</i> do seu projeto (Supabase → Project Settings → API) e publique de novo.</p></div>`;
  return;
}
const sb = window.supabase.createClient(CFG.supabaseUrl, CFG.supabaseAnonKey, { auth: { persistSession: true, autoRefreshToken: true } });
const BUCKET = 'planilhas';
async function q(promise, msg) {
  const { data, error } = await promise;
  if (error) { console.error(error); throw new Error((msg ? msg + ': ' : '') + (error.message || 'erro')); }
  return data;
}
function setSave(t, err) { const el = $('#saveState'); el.textContent = t; el.style.color = err ? '#ffb4ab' : ''; }
const fail = e => { toast(e.message || String(e)); setSave('erro ao salvar', true); };

/* ===================== UI utils ===================== */
function toast(t) { const el = $('#toast'); el.textContent = t; el.classList.add('on'); clearTimeout(el._t); el._t = setTimeout(() => el.classList.remove('on'), 3200); }
function dialog(title, text, { input = false, placeholder = '', okText = 'Confirmar', required = false } = {}) {
  return new Promise(res => {
    $('#mTitle').textContent = title; $('#mText').textContent = text; $('#mYes').textContent = okText;
    const inp = $('#mInput'); inp.classList.toggle('hide', !input); inp.value = ''; inp.placeholder = placeholder;
    $('#modal').classList.add('on'); if (input) setTimeout(() => inp.focus(), 50);
    const done = v => { $('#modal').classList.remove('on'); $('#mYes').onclick = $('#mNo').onclick = null; res(v); };
    $('#mYes').onclick = () => { if (input && required && !inp.value.trim()) { inp.focus(); return; } done(input ? inp.value.trim() : true); };
    $('#mNo').onclick = () => done(input ? null : false);
  });
}
const TABS = ['conc', 'res', 'pend', 'glosa', 'dent', 'esp', 'hist'];
function showTab(t) {
  document.querySelectorAll('#tabs button').forEach(b => b.classList.toggle('on', b.dataset.tab === t));
  TABS.forEach(x => $('#tab-' + x).classList.toggle('hide', x !== t));
  if (t === 'hist') loadHistorico();
  if (t === 'glosa') renderGlosa();
  window.scrollTo(0, 0);
}
document.querySelectorAll('#tabs button').forEach(b => b.onclick = () => showTab(b.dataset.tab));
function setupDrop(dropEl, inputEl, onFiles) {
  inputEl.onchange = () => { const f = [...inputEl.files]; inputEl.value = ''; if (!S.ro) onFiles(f); };
  ['dragenter', 'dragover'].forEach(ev => dropEl.addEventListener(ev, e => { e.preventDefault(); dropEl.classList.add('over'); }));
  ['dragleave', 'drop'].forEach(ev => dropEl.addEventListener(ev, e => { e.preventDefault(); dropEl.classList.remove('over'); }));
  dropEl.addEventListener('drop', e => { if (!S.ro) onFiles([...e.dataTransfer.files]); });
}
async function parseBook(buf) {
  const wb = XLSX.read(buf, { type: 'array', cellDates: true });
  return wb.SheetNames.map(n => ({ name: n, rows: XLSX.utils.sheet_to_json(wb.Sheets[n], { header: 1, raw: true, defval: null }) }));
}
const safeName = n => n.normalize('NFD').replace(/[̀-ͯ]/g, '').replace(/[^\w.\-]+/g, '_').slice(-120);
const espById = id => S.cad.especialidades.find(e => e.id === id);
const dentById = id => S.cad.dentistas.find(d => d.id === id);
const ativos = () => S.cad.dentistas.filter(d => d.ativo).sort((a, b) => a.nome.localeCompare(b.nome));
const dentOpts = (sel, blank = '— selecione —') => `<option value="">${blank}</option>` + ativos().map(d => `<option value="${d.id}" ${d.id === sel ? 'selected' : ''}>${esc(d.nome)}</option>`).join('')
  + (sel && dentById(sel) && !dentById(sel).ativo ? `<option value="${sel}" selected>${esc(dentById(sel).nome)} (inativo)</option>` : '');

/* ===================== Login ===================== */
$('#loginClinica').textContent = CFG.clinica ? `${CFG.clinica} · comissões` : 'Odontológica · comissões';
$('#loginForm').onsubmit = async e => {
  e.preventDefault();
  $('#lgBtn').disabled = true; $('#lgMsg').textContent = 'Entrando…';
  const { error } = await sb.auth.signInWithPassword({ email: $('#lgEmail').value.trim(), password: $('#lgSenha').value });
  $('#lgBtn').disabled = false;
  if (error) { $('#lgMsg').textContent = /invalid/i.test(error.message) ? 'E-mail ou senha inválidos.' : error.message; return; }
  $('#lgMsg').textContent = '';
};
$('#btnSair').onclick = async () => { await sb.auth.signOut(); location.reload(); };
/* ----- Solicitar acesso / Esqueci minha senha ----- */
let reqTipo = 'acesso';
function abrirReq(tipo) {
  reqTipo = tipo;
  $('#loginForm').classList.add('hide'); $('#reqForm').classList.remove('hide');
  $('#reqTitle').textContent = tipo === 'acesso' ? 'Solicitar acesso' : 'Esqueci minha senha';
  $('#reqHint').textContent = tipo === 'acesso' ? 'Preencha seus dados. O administrador vai analisar e enviar o acesso para o seu e-mail.' : 'Informe o e-mail cadastrado. O administrador vai redefinir sua senha e te avisar por e-mail.';
  $('#reqNomeBox').classList.toggle('hide', tipo !== 'acesso'); $('#reqNome').required = tipo === 'acesso';
  $('#reqMsgBox').querySelector('span').textContent = tipo === 'acesso' ? 'Função / observação' : 'Observação (opcional)';
  $('#reqEmail').value = $('#lgEmail').value || ''; $('#reqOut').textContent = ''; $('#reqBtn').disabled = false;
  setTimeout(() => (tipo === 'acesso' ? $('#reqNome') : $('#reqEmail')).focus(), 50);
}
$('#lnkAcesso').onclick = e => { e.preventDefault(); abrirReq('acesso'); };
$('#lnkSenha').onclick = e => { e.preventDefault(); abrirReq('senha'); };
$('#lnkVoltar').onclick = e => { e.preventDefault(); $('#reqForm').classList.add('hide'); $('#loginForm').classList.remove('hide'); };
$('#reqForm').onsubmit = async e => {
  e.preventDefault();
  const out = $('#reqOut');
  const dados = { tipo: reqTipo, nome: reqTipo === 'acesso' ? $('#reqNome').value.trim() : null, email: $('#reqEmail').value.trim().toLowerCase(), mensagem: $('#reqMsg').value.trim() || null };
  if (reqTipo === 'acesso' && !dados.nome) { out.style.color = 'var(--bad)'; out.textContent = 'Informe seu nome.'; return; }
  $('#reqBtn').disabled = true; out.style.color = 'var(--ink2)'; out.textContent = 'Enviando…';
  const { error } = await sb.from('solicitacoes').insert(dados);
  if (error) { $('#reqBtn').disabled = false; out.style.color = 'var(--bad)'; out.textContent = /Muitas/.test(error.message) ? error.message : /check constraint|email/i.test(error.message) ? 'Confira o e-mail digitado.' : 'Não foi possível enviar agora. Tente novamente.'; return; }
  out.style.color = 'var(--ok)'; out.textContent = '✓ Solicitação enviada! Você receberá o retorno por e-mail.';
  $('#reqNome').value = ''; $('#reqMsg').value = '';
};

/* ----- Painel de solicitações (admin) ----- */
let solFiltro = 'pendente';
async function contarSolicitacoes() {
  if (S.perfil?.papel !== 'admin') return;
  const { count } = await sb.from('solicitacoes').select('id', { count: 'exact', head: true }).eq('status', 'pendente');
  $('#btnSol').classList.remove('hide'); $('#solCnt').textContent = count ? `(${count})` : '';
}
$('#btnSol').onclick = () => { $('#solModal').classList.add('on'); carregarSolicitacoes(); };
$('#solFechar').onclick = () => $('#solModal').classList.remove('on');
document.querySelectorAll('#segSol button').forEach(b => b.onclick = () => { document.querySelectorAll('#segSol button').forEach(x => x.classList.toggle('on', x === b)); solFiltro = b.dataset.s; carregarSolicitacoes(); });
const senhaTemp = () => { const c = 'ABCDEFGHJKLMNPQRSTUVWXYZabcdefghjkmnpqrstuvwxyz23456789'; let s = ''; const a = crypto.getRandomValues(new Uint32Array(10)); a.forEach(n => s += c[n % c.length]); return s; };
async function carregarSolicitacoes() {
  const el = $('#solList'); el.innerHTML = '<p class="muted">Carregando…</p>';
  try {
    const rows = await q(sb.from('solicitacoes').select('*').eq('status', solFiltro).order('criado_em', { ascending: false }).limit(100), 'Solicitações');
    if (!rows.length) { el.innerHTML = `<p class="empty">${solFiltro === 'pendente' ? '✓ Nenhuma solicitação pendente.' : 'Nada aqui.'}</p>`; return; }
    el.innerHTML = rows.map(r => {
      const pw = senhaTemp();
      const sqlSenha = `update auth.users set encrypted_password = extensions.crypt('${pw}', extensions.gen_salt('bf')), updated_at = now()\nwhere email = '${r.email}';`;
      return `<div class="sol"><div class="top"><span class="pill ${r.tipo === 'acesso' ? 'novo' : 'rasc'}">${r.tipo === 'acesso' ? 'Solicitar acesso' : 'Esqueci minha senha'}</span>
        <b>${esc(r.nome || r.email)}</b><span class="muted">${esc(r.email)}</span><span class="sp"></span><span class="muted" style="font-size:12px">${dtf(r.criado_em)}</span></div>
        ${r.mensagem ? `<div style="margin-top:6px;font-size:13px">${esc(r.mensagem)}</div>` : ''}
        ${r.status === 'pendente' ? (r.tipo === 'acesso'
          ? `<div class="muted" style="font-size:12.5px;margin-top:8px">Para liberar: Supabase → <b>Authentication → Users → Add user</b> → e-mail <b>${esc(r.email)}</b>, senha <b class="mono">${pw}</b>, marque <i>Auto Confirm User</i>. Depois envie a senha à pessoa e marque como atendida.</div>`
          : `<div class="muted" style="font-size:12.5px;margin-top:8px">Rode no Supabase → <b>SQL Editor</b> (senha temporária já gerada) e envie a nova senha à pessoa:</div><pre>${esc(sqlSenha)}</pre>`)
          + `<div class="row" style="margin-top:8px;gap:6px"><button class="btn sm" data-copy="${esc(r.tipo === 'acesso' ? `E-mail: ${r.email}\nSenha: ${pw}` : sqlSenha)}">Copiar ${r.tipo === 'acesso' ? 'dados' : 'SQL'}</button><button class="btn sm" data-msg="${esc(`Olá${r.nome ? ', ' + r.nome.split(' ')[0] : ''}! ${r.tipo === 'acesso' ? 'Seu acesso' : 'Sua senha'} ao sistema de Conciliação foi ${r.tipo === 'acesso' ? 'liberado' : 'redefinida'}.\n\nEndereço: ${location.href.split('#')[0]}\nE-mail: ${r.email}\nSenha: ${pw}\n\nRecomendamos guardar esta senha em local seguro.`)}">Copiar mensagem p/ enviar</button><span class="sp"></span>
            <button class="btn sm ghost danger" data-st="recusada" data-id="${r.id}">Recusar</button><button class="btn sm pri" data-st="atendida" data-id="${r.id}">Marcar como atendida</button></div>`
        : `<div class="muted" style="font-size:12px;margin-top:6px">${r.status === 'atendida' ? '✓ Atendida' : '✕ Recusada'} em ${dtf(r.atualizado_em)}${r.observacao ? ' · ' + esc(r.observacao) : ''}</div>`}</div>`;
    }).join('');
    el.querySelectorAll('[data-copy],[data-msg]').forEach(b => b.onclick = async () => { try { await navigator.clipboard.writeText(b.dataset.copy ?? b.dataset.msg); toast('Copiado'); } catch { toast('Não consegui copiar; selecione o texto manualmente.'); } });
    el.querySelectorAll('[data-st]').forEach(b => b.onclick = async () => {
      const obs = await dialog(b.dataset.st === 'atendida' ? 'Marcar como atendida?' : 'Recusar solicitação?', 'Fica registrado na auditoria.', { input: true, placeholder: 'Observação (opcional)', okText: 'Confirmar' });
      if (obs === null) return;
      try { await q(sb.from('solicitacoes').update({ status: b.dataset.st, observacao: obs || null }).eq('id', b.dataset.id), 'Atualizar'); toast('Solicitação atualizada'); carregarSolicitacoes(); contarSolicitacoes(); } catch (e) { fail(e); }
    });
  } catch (e) { el.innerHTML = `<p class="muted">${esc(e.message)}</p>`; }
}

let started = false;
sb.auth.onAuthStateChange((ev, session) => {
  if (session?.user && !started) { started = true; S.user = session.user; boot(); }
  if (!session) { $('#login').classList.remove('hide'); }
});
(async () => { const { data } = await sb.auth.getSession(); if (!data.session) $('#login').classList.remove('hide'); })();

async function boot() {
  $('#login').classList.add('hide');
  try {
    S.perfil = await q(sb.from('perfis').select('*').eq('id', S.user.id).maybeSingle());
    $('#userChip').innerHTML = `<b>${esc(S.perfil?.nome || S.user.email)}</b> · ${S.perfil?.papel === 'admin' ? 'admin' : 'operador'}`;
    await loadCadastro();
    contarSolicitacoes();
    const d = new Date(); d.setMonth(d.getMonth() - 1);
    $('#compMes').value = `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}`;
    await abrirCompetencia($('#compMes').value);
  } catch (e) { toast(e.message); }
}

/* ===================== Cadastro (Supabase) ===================== */
async function loadCadastro() {
  const [esp, den] = await Promise.all([
    q(sb.from('especialidades').select('*').order('criado_em'), 'Especialidades'),
    q(sb.from('dentistas').select('*').order('nome'), 'Dentistas'),
  ]);
  try { S.cad.regras = (await q(sb.from('regras_procedimento').select('*').order('criado_em'), 'Regras')).map(r => ({ id: r.id, termo: r.termo, dentistaId: r.dentista_id, ativo: r.ativo })); }
  catch (e) { S.cad.regras = []; console.warn('Tabela regras_procedimento ausente — rode o schema.sql', e); }
  S.cad.especialidades = esp.map(e => ({ id: e.id, nome: e.nome, forma: e.forma, valor: Number(e.valor), ativo: e.ativo }));
  S.cad.dentistas = den.map(d => ({ id: d.id, nome: d.nome, aliases: d.aliases || '', especialidadeId: d.especialidade_id, forma: d.forma || null, valor: d.valor == null ? null : Number(d.valor), ativo: d.ativo }));
  renderDentistas(); renderEsp(); renderDen(); renderRegras(); checkReady();
}
async function cadChanged() {
  await loadCadastro();
  if (S.result) run(false);
}

/* ===================== Competência ===================== */
$('#compMes').onchange = () => { if ($('#compMes').value) abrirCompetencia($('#compMes').value); };
function resetEstado() {
  S.sys = null; S.denFiles = []; S.situacoes = []; S.sitBase = new Set();
  S.overrides = {}; S.overridesAuto = {}; S.aprovadas = {}; S.pagamentos = []; S.decAtend = {}; S.decGuia = {}; S.decGuiaAuto = {}; S.trava = {}; S.diarias = {}; S.resolucoes = {}; S.lancamentos = {}; S.splits = {}; S.result = null;
  S.conciliado = false; S.conciliadoSalvo = false; S.glosaDec = {}; S.glosa = null; S.hist = { sis: {}, sisAt: {}, inf: {}, ok: false };
  S.undoLote = []; S.pendPagas = []; S.transferidas = {};
  S.view = { orig: 'todas', dent: '', q: '', page: 0 }; S.divView = { f: 'pend', page: 0 };
  $('#tolDiv').value = 1; $('#limClin').value = 21; $('#limModo').value = 'atendimento';
}
async function abrirCompetencia(mes) {
  const comp = mes + '-01';
  try { await flushNow(); } catch {}
  document.body.classList.add('loading'); setSave('carregando…');
  try {
    resetEstado();
    const c = await q(sb.from('conciliacoes').select('*').eq('competencia', comp).maybeSingle(), 'Conciliação');
    S.conc = c || { competencia: comp, novo: true };
    if (c) {
      const regras = c.regras || {}, dec = c.decisoes || {};
      S.overrides = dec.overrides || {}; S.diarias = dec.diarias || {}; S.resolucoes = dec.resolucoes || {}; S.lancamentos = dec.lancamentos || {}; S.splits = dec.splits || {}; S.overridesAuto = dec.overridesAuto || {}; S.aprovadas = dec.aprovadas || {}; S.pagamentos = dec.pagamentos || []; S.decAtend = dec.decAtend || {}; S.decGuia = dec.decGuia || {}; S.decGuiaAuto = dec.decGuiaAuto || {}; S.trava = dec.trava || {}; S.conciliadoSalvo = !!dec.conciliado; S.glosaDec = dec.glosaDec || {};
      if (regras.tolDiv != null) $('#tolDiv').value = regras.tolDiv;
      $('#limClin').value = regras.limClin ?? 21; $('#limModo').value = regras.limModo || 'atendimento';
      const arqs = await q(sb.from('conciliacao_arquivos').select('*').eq('conciliacao_id', c.id).eq('ativo', true).order('enviado_em'), 'Arquivos');
      const sysA = arqs.filter(a => a.tipo === 'sistema').pop();
      if (sysA) {
        const sheets = await baixarPlanilha(sysA.storage_path);
        montarSistema(sysA.nome, sheets, sysA.id, regras);
      }
      const gA = arqs.filter(a => a.tipo === 'glosa').pop();
      if (gA) { try { montarGlosa(gA.nome, await baixarPlanilha(gA.storage_path), gA.id); } catch (e) { console.warn('glosa', e); } }
      for (const a of arqs.filter(x => x.tipo === 'dentista')) {
        const sheets = await baixarPlanilha(a.storage_path);
        const df = { id: a.id, arquivoId: a.id, name: a.nome, sheets, dentistaId: a.dentista_id || '' };
        analyzeDen(df, false); S.denFiles.push(df);
      }
    }
    S.ro = S.conc.status === 'fechada'; S.conciliado = !!S.conciliadoSalvo; S.conciliadoSalvo = false;
    await carregarPendPagas();
    if (S.sys) run(false); else renderResult();
    renderAllConc(); renderCompBar();
    if (S.sys) atualizarHistorico(false);
    if (S.glosa) buscarExecGlosa();
    setSave(c ? 'tudo salvo' : '');
  } catch (e) { toast(e.message); setSave('erro', true); }
  document.body.classList.remove('loading');
}
async function baixarPlanilha(path) {
  const blob = await q(sb.storage.from(BUCKET).download(path), 'Baixar planilha');
  return parseBook(await blob.arrayBuffer());
}
async function garantirConciliacao() {
  if (S.conc && !S.conc.novo) return S.conc;
  const row = await q(sb.from('conciliacoes').insert({ competencia: S.conc.competencia, regras: regrasAtuaisFull(), decisoes: decisoesAtuais() }).select().single(), 'Criar competência');
  S.conc = row; renderCompBar(); return row;
}
async function enviarArquivo(file, tipo, dentistaId) {
  const c = await garantirConciliacao();
  const path = `${c.id}/${Date.now()}_${tipo}_${safeName(file.name)}`;
  await q(sb.storage.from(BUCKET).upload(path, file, { upsert: false, contentType: file.type || 'application/octet-stream' }), 'Enviar arquivo');
  return q(sb.from('conciliacao_arquivos').insert({ conciliacao_id: c.id, tipo, nome: file.name, dentista_id: dentistaId || null, storage_path: path, tamanho: file.size }).select().single(), 'Registrar arquivo');
}
const regrasAtuais = () => ({ sitBase: [...S.sitBase], tolDiv: Math.max(0, +$('#tolDiv').value || 0), limClin: Math.max(0, +$('#limClin').value || 0), limModo: $('#limModo').value });
const dentClinica = () => S.cad.dentistas.find(d => d.ativo && Core.norm(d.nome) === 'clinica');
function ortodontistas() { return S.cad.dentistas.filter(d => d.ativo && /ortodont/.test(Core.norm(S.cad.especialidades.find(e => e.id === d.especialidadeId)?.nome))).map(d => d.id); }
function regraValorAtual() { const d = dentClinica(), lim = Math.max(0, +$('#limClin').value || 0); return d && lim ? { limite: lim, dentistaId: d.id, modo: $('#limModo').value } : null; }
const decisoesAtuais = () => ({ overrides: S.overrides, diarias: S.diarias, resolucoes: S.resolucoes, lancamentos: S.lancamentos, splits: S.splits, overridesAuto: S.overridesAuto, aprovadas: S.aprovadas, pagamentos: S.pagamentos, decAtend: S.decAtend, decGuia: S.decGuia, decGuiaAuto: S.decGuiaAuto, trava: S.trava || {}, conciliado: !!S.conciliado, glosaDec: S.glosaDec || {} });
const totaisAtuais = () => {
  if (!S.result) return {};
  const T = S.result.tot;
  return { producao: +T.producao.toFixed(2), base: +T.base.toFixed(2), comissao: +T.comissao.toFixed(2), ajustes: +T.ajustes.toFixed(2), linhas: T.linhas, guias: T.guias, pendencias: T.pendencias, dentistas: S.result.resumo.length, arquivosDentistas: S.denFiles.filter(f => f.dentistaId).length };
};
const resumoAtual = () => (S.result?.resumo || []).map(r => ({ ...r, producao: +r.producao.toFixed(2), base: +r.base.toFixed(2), ajustes: +r.ajustes.toFixed(2), comissao: +r.comissao.toFixed(2) }));

let saveTimer = null, saving = false, again = false;
function salvar() {
  if (S.ro || !S.conc || S.conc.novo) return;
  setSave('salvando…');
  clearTimeout(saveTimer); saveTimer = setTimeout(flush, 900);
}
async function flush() {
  if (saving) { again = true; return; }
  saving = true;
  try {
    const row = await q(sb.from('conciliacoes').update({ regras: regrasAtuaisFull(), decisoes: decisoesAtuais(), totais: totaisAtuais(), arquivo_sistema: S.sys?.fileName || null }).eq('id', S.conc.id).select().single(), 'Salvar');
    S.conc = row; setSave('✓ tudo salvo');
  } catch (e) { fail(e); }
  saving = false;
  if (again) { again = false; flush(); }
}
async function flushNow() { clearTimeout(saveTimer); if (S.conc && !S.conc.novo && !S.ro) await flush(); }

function renderCompBar() {
  const c = S.conc; if (!c) return;
  const adm = S.perfil?.papel === 'admin';
  const st = c.novo ? '<span class="pill novo">Nova — suba a planilha do sistema</span>' : c.status === 'fechada' ? `<span class="pill fech">✓ Fechada</span>` : '<span class="pill rasc">● Rascunho</span>';
  $('#compStatus').innerHTML = `${st}${c.novo ? '' : `<span class="muted" style="font-size:12px">versão ${c.versao} · atualizado ${dtf(c.atualizado_em)}</span>`}`;
  $('#btnVersao').classList.toggle('hide', !!c.novo || S.ro);
  $('#btnFechar').classList.toggle('hide', !!c.novo || S.ro);
  $('#btnReabrir').classList.toggle('hide', !S.ro || !adm);
  $('#btnFechar').disabled = !S.result;
  const b = $('#roBanner');
  b.classList.toggle('hide', !S.ro);
  if (S.ro) b.innerHTML = `🔒 <b>${compLabel(c.competencia)}</b> está fechada desde ${dtf(c.fechada_em)}. Tudo fica somente leitura. ${adm ? 'Para corrigir, use <b>Reabrir</b> (o motivo fica registrado).' : 'Para corrigir, peça a um administrador para reabrir.'}`;
  document.body.classList.toggle('ro', S.ro);
}
$('#btnVersao').onclick = async () => {
  if (!S.result) { toast('Faça a conciliação primeiro.'); return; }
  const obs = await dialog('Salvar versão', `Grava uma foto de ${compLabel(S.conc.competencia)} no histórico (decisões, totais e comissões).`, { input: true, placeholder: 'Observação (opcional)', okText: 'Salvar versão' });
  if (obs === null) return;
  try { await flushNow(); const v = await q(sb.rpc('salvar_versao', { p_id: S.conc.id, p_totais: totaisAtuais(), p_resumo: resumoAtual(), p_observacao: obs || null }), 'Salvar versão'); S.conc.versao = v; renderCompBar(); toast(`Versão ${v} gravada`); }
  catch (e) { fail(e); }
};
$('#btnFechar').onclick = async () => {
  if (!S.result) { toast('Faça a conciliação primeiro.'); return; }
  const T = S.result.tot;
  const nPend = (S.linhasConf || []).filter(ehPend).length;
  const aviso = nPend ? `\n\n⚠ Ainda há ${nPend} pendência(s) sem decisão na conferência das guias. Elas ficarão fora da comissão.` : '';
  const obs = await dialog(`Fechar ${compLabel(S.conc.competencia)}?`, `Comissão total: ${brl(T.comissao)} para ${S.result.resumo.length} dentista(s).\nDepois de fechada, a competência fica travada e as comissões vão para o histórico.${aviso}`, { input: true, placeholder: 'Observação do fechamento (opcional)', okText: 'Fechar competência' });
  if (obs === null) return;
  try {
    await flushNow();
    const v = await q(sb.rpc('fechar_conciliacao', { p_id: S.conc.id, p_totais: totaisAtuais(), p_resumo: resumoAtual(), p_detalhe: detalheCompacto(), p_observacao: obs || null }), 'Fechar');
    clearTimeout(saveTimer); S.ro = true;
    toast(`Competência fechada (versão ${v})`);
    await abrirCompetencia($('#compMes').value);
  } catch (e) { fail(e); }
};
$('#btnReabrir').onclick = async () => {
  const motivo = await dialog(`Reabrir ${compLabel(S.conc.competencia)}?`, 'O fechamento atual continua guardado no histórico. Informe o motivo da reabertura.', { input: true, placeholder: 'Motivo (obrigatório)', okText: 'Reabrir', required: true });
  if (!motivo) return;
  try { await q(sb.rpc('reabrir_conciliacao', { p_id: S.conc.id, p_motivo: motivo }), 'Reabrir'); toast('Competência reaberta'); await abrirCompetencia($('#compMes').value); }
  catch (e) { fail(e); }
};
function detalheCompacto() {
  return S.result.linhas.map(l => ({ g: l.guiaRaw, a: l.atendimento, d: l.dia, p: l.paciente, pr: l.procedimento, s: l.situacao, ds: l.dentistaSistema, e: l.executorId, en: dentById(l.executorId)?.nome || null, o: l.origem, c: l.comissionavel, v: l.valor, ob: l.obs || undefined, sp: l.split || undefined, pg: linhaPgto(l.id) || undefined }));
}

/* ===================== 1. sistema ===================== */
setupDrop($('#dropSys'), $('#fileSys'), async files => {
  const f = files[0]; if (!f) return;
  try {
    const sheets = await parseBook(await f.arrayBuffer());
    const analysis = Core.analyzeSystemWorkbook(sheets);
    if (!analysis[0] || analysis[0].score < 10) { toast('Não encontrei uma coluna de guia nessa planilha.'); return; }
    const temDecisoes = Object.keys(S.overrides).length + Object.keys(S.resolucoes).length + Object.keys(S.lancamentos).length;
    if (S.sys && !await dialog('Substituir a planilha do sistema?', `A atual (${S.sys.fileName}) fica guardada no histórico.${temDecisoes ? `\nAs ${temDecisoes} decisão(ões) desta competência serão zeradas, pois dependem das linhas da planilha.` : ''}`, { okText: 'Substituir' })) return;
    setSave('enviando arquivo…');
    const antigo = S.sys?.arquivoId;
    const arq = await enviarArquivo(f, 'sistema');
    if (antigo) await q(sb.from('conciliacao_arquivos').update({ ativo: false }).eq('id', antigo), 'Arquivo anterior');
    S.overrides = {}; S.overridesAuto = {}; S.aprovadas = {}; S.pagamentos = []; S.decAtend = {}; S.decGuia = {}; S.decGuiaAuto = {}; S.trava = {}; S.diarias = {}; S.resolucoes = {}; S.lancamentos = {}; S.splits = {}; S.result = null;
    S.conciliado = false; montarSistema(f.name, sheets, arq.id, null);
    S.denFiles.forEach(df => analyzeDen(df, false));
    renderAllConc(); run(false); salvar();
    toast('Produção do sistema carregada e guardada');
  } catch (e) { fail(e); }
});
function montarSistema(fileName, sheets, arquivoId, regras) {
  const analysis = Core.analyzeSystemWorkbook(sheets);
  const pref = regras?.aba && analysis.find(a => a.name === regras.aba) || analysis[0];
  S.sys = { fileName, sheets, analysis, arquivoId, sel: pref.name, map: { ...(regras?.map || pref.map) }, headerIndex: regras?.headerIndex ?? pref.headerIndex };
  buildSys(regras?.sitBase);
}
function buildSys(sitSalvas) {
  const sh = S.sys.sheets.find(s => s.name === S.sys.sel);
  S.sys.rows = Core.buildSystemRows(sh.rows, S.sys.headerIndex, S.sys.map);
  S.sys.guiaSet = new Set(S.sys.rows.map(r => r.guia));
  S.sys.atSet = new Set(S.sys.rows.map(r => r.atendimento).filter(Boolean));
  const ehPend = r => /pend/i.test(r.situacao || '') || /pend/i.test(r.status || '');
  S.sys.pendRows = S.sys.rows.filter(ehPend);
  S.situacoes = [...new Set(S.sys.rows.filter(r => !ehPend(r)).map(r => r.situacao))];
  S.sitBase = Array.isArray(sitSalvas) ? new Set(sitSalvas.filter(x => S.situacoes.includes(x))) : new Set(S.situacoes.filter(s => !/pend|glos|negad|cancel|recus/i.test(s)));
  renderSit();
}
const regrasAtuaisFull = () => ({ ...regrasAtuais(), aba: S.sys?.sel, map: S.sys?.map, headerIndex: S.sys?.headerIndex });
function renderSys() {
  const el = $('#sysInfo');
  if (!S.sys) { el.innerHTML = ''; return; }
  const rows = S.sys.rows.filter(r => !S.sys.pendRows.includes(r));
  const ds = S.sys.rows.map(r => r.data).filter(Boolean).sort((a, b) => a - b);
  const per = ds.length ? `${ds[0].toLocaleDateString('pt-BR')} a ${ds[ds.length - 1].toLocaleDateString('pt-BR')}` : '—';
  const sh = S.sys.sheets.find(s => s.name === S.sys.sel);
  const header = sh.rows[S.sys.headerIndex] || [];
  const F = { guia: 'Nº da guia *', dentista: 'Dentista', valor: 'Valor *', data: 'Data', situacao: 'Situação', procedimento: 'Procedimento', paciente: 'Paciente', convenio: 'Convênio', atendimento: 'ID atendimento', obs: 'Motivo / observação' };
  const colOpts = k => `<option value="">— não usar —</option>` + header.map((h, i) => `<option value="${i}" ${S.sys.map[k] === i ? 'selected' : ''}>${esc(h || 'Coluna ' + (i + 1))}</option>`).join('');
  el.innerHTML = `
    <div class="row" style="margin-top:14px"><span class="chip ok" title="Guardado no histórico">✓ ${esc(S.sys.fileName)}</span><span class="sp"></span>
      <label class="fld" style="width:230px"><span>Aba usada</span><select class="inp" id="sysSheet">${S.sys.analysis.filter(a => a.score > 0).map(a => `<option ${a.name === S.sys.sel ? 'selected' : ''}>${esc(a.name)}</option>`).join('')}</select></label></div>
    <div class="meta"><div><span>Linhas no movimento</span><b>${n0(rows.length)}</b></div><div><span>Guias</span><b>${n0(new Set(rows.map(r => r.guia)).size)}</b></div><div><span>Produção</span><b>${brl(rows.reduce((a, r) => a + r.valor, 0))}</b></div><div><span>Período</span><b style="font-size:12px">${per}</b></div></div>
    ${S.sys.pendRows.length ? `<div class="notice warn" style="margin-top:10px">${n0(S.sys.pendRows.length)} linha(s) com status <b>Pendente</b> (${brl(S.sys.pendRows.reduce((a, r) => a + r.valor, 0))}) ficam <b>fora do movimento</b> até o pagamento ser aprovado na aba <b>Guias pendentes</b>.</div>` : ''}
    <div class="chips" style="margin-top:10px">${Object.keys(F).map(k => `<span class="chip ${S.sys.map[k] !== undefined ? 'ok' : 'miss'}">${S.sys.map[k] !== undefined ? '✓' : '✕'} ${F[k].replace(' *', '')}</span>`).join('')}</div>
    <details class="map"><summary>Ajustar colunas manualmente</summary><div class="mapgrid">${Object.keys(F).map(k => `<label class="fld"><span>${F[k]}</span><select class="inp" data-map="${k}">${colOpts(k)}</select></label>`).join('')}</div></details>`;
  const afterChange = () => { S.denFiles.forEach(df => analyzeDen(df, false)); renderAllConc(); if (S.result) run(false); salvarRegras(); };
  $('#sysSheet').onchange = e => { const a = S.sys.analysis.find(x => x.name === e.target.value); S.sys.sel = a.name; S.sys.map = { ...a.map }; S.sys.headerIndex = a.headerIndex; buildSys(); afterChange(); };
  el.querySelectorAll('[data-map]').forEach(s => s.onchange = () => { const k = s.dataset.map; if (s.value === '') delete S.sys.map[k]; else S.sys.map[k] = +s.value; buildSys([...S.sitBase]); afterChange(); });
}
function salvarRegras() { salvar(); }
function renderSit() {
  const box = $('#sitBox');
  if (!S.situacoes.length) { box.innerHTML = '<span class="muted">Carregue a planilha do sistema.</span>'; return; }
  box.innerHTML = S.situacoes.map(s => {
    const n = S.sys.rows.filter(r => r.situacao === s && !S.sys.pendRows.includes(r)); const v = n.reduce((a, r) => a + r.valor, 0);
    return `<label class="chk"><input type="checkbox" data-sit="${esc(s)}" ${S.sitBase.has(s) ? 'checked' : ''}>${esc(s)} <span class="muted mono" style="font-size:11px">${n.length} · ${brl(v)}</span></label>`;
  }).join('');
  if (S.sys.pendRows.length) box.insertAdjacentHTML('beforeend', `<span class="chip" title="Status Pendente nunca entra no movimento">🔒 Pendentes: fora do movimento · ${n0(S.sys.pendRows.length)} · ${brl(S.sys.pendRows.reduce((a, r) => a + r.valor, 0))}</span>`);
  box.querySelectorAll('[data-sit]').forEach(c => c.onchange = () => { c.checked ? S.sitBase.add(c.dataset.sit) : S.sitBase.delete(c.dataset.sit); if (S.result) run(false); salvar(); });
  applyRO();
}

/* ===================== 2. planilhas dos dentistas ===================== */
setupDrop($('#dropDen'), $('#fileDen'), async files => {
  let ok = 0;
  setSave('enviando arquivos…');
  for (const f of files) {
    try {
      const sheets = await parseBook(await f.arrayBuffer());
      const df = { name: f.name, sheets, dentistaId: Core.guessDentistFromFilename(f.name, ativos())?.id || '' };
      analyzeDen(df, true);
      const arq = await enviarArquivo(f, 'dentista', df.dentistaId);
      df.id = df.arquivoId = arq.id;
      S.denFiles.push(df); ok++;
    } catch (e) { fail(new Error(`${f.name}: ${e.message}`)); }
  }
  if (ok) { toast(`${ok} planilha(s) de dentista carregada(s) e guardada(s)`); S.conciliado = false; }
  renderDen(); checkReady(); if (S.result) run(false); salvar();
});
function analyzeDen(df, guessDent) {
  const a = Core.analyzeDentistWorkbook(df.sheets, S.sys?.guiaSet || new Set(), S.sys?.atSet || new Set());
  Object.assign(df, { guias: a.guias || [], hits: a.hits || 0, col: a.col, header: a.header, sheet: a.sheet, itens: a.itens || [], atendExtra: a.atendExtra || [], atHeader: a.atHeader, temValor: a.temValor });
  for (const s of df.sheets) {
    const h = Core.findHeaderRow(s.rows); if (h.index < 0) continue;
    const ci = (s.rows[h.index] || []).findIndex(c => /dentista|profissional/i.test(String(c ?? '')));
    if (ci < 0) continue;
    const names = [...new Set(s.rows.slice(h.index + 1).map(r => String(r?.[ci] ?? '').trim()).filter(Boolean))];
    if (names.length === 1) {
      df.nomeInformado = names[0];
      if (guessDent && !df.dentistaId) { const d = Core.matchDentist(names[0], ativos()) || Core.guessDentistFromText(names[0], ativos()); if (d) df.dentistaId = d.id; }
      break;
    }
  }
}
function renderDen() {
  const el = $('#denList');
  if (!S.denFiles.length) { el.innerHTML = ''; return; }
  el.innerHTML = `<table class="t" style="margin-top:12px"><colgroup><col style="width:34%"><col style="width:20%"><col style="width:36%"><col style="width:10%"></colgroup>
    <thead><tr><th>Arquivo</th><th class="num">Guias · cruzadas</th><th>Dentista</th><th></th></tr></thead><tbody>
    ${S.denFiles.map(f => {
      const pct = f.guias.length ? Math.round(f.hits / f.guias.length * 100) : 0;
      return `<tr><td title="${esc(f.name)}"><b>${esc(f.name)}</b><div class="muted" style="font-size:11px">${f.sheet ? esc(f.sheet) + ' · ' + esc(f.header || 'col ' + (f.col + 1)) + (f.atHeader ? ' + ' + esc(f.atHeader) : '') : 'coluna de guia não encontrada'}${f.nomeInformado ? ' · ' + esc(f.nomeInformado) : ''}</div></td>
      <td class="num">${n0(f.guias.length)} · <span style="color:${!S.sys ? 'var(--muted)' : pct >= 70 ? 'var(--ok)' : pct >= 30 ? 'var(--warn)' : 'var(--bad)'}">${S.sys ? n0(f.hits) : '–'}</span>${f.atendExtra?.length ? `<div class="muted" style="font-size:11px">+${f.atendExtra.length} por atend.</div>` : ''}</td>
      <td><select class="inp" data-fd="${f.id}" style="${f.dentistaId ? '' : 'border-color:var(--bad)'}">${dentOpts(f.dentistaId)}</select></td>
      <td style="text-align:right"><button class="btn ghost sm danger" data-rm="${f.id}" title="Remover (fica guardado no histórico)">✕</button></td></tr>`;
    }).join('')}</tbody></table>
    ${ativos().length ? '' : '<div class="notice warn">Cadastre os dentistas na aba <b>Dentistas</b> para vincular cada planilha.</div>'}`;
  el.querySelectorAll('[data-fd]').forEach(s => s.onchange = async () => {
    const f = S.denFiles.find(x => x.id === s.dataset.fd); f.dentistaId = s.value; S.conciliado = false;
    renderDen(); checkReady(); if (S.result) run(false);
    try { await q(sb.from('conciliacao_arquivos').update({ dentista_id: s.value || null }).eq('id', f.arquivoId), 'Vincular dentista'); salvar(); } catch (e) { fail(e); }
  });
  el.querySelectorAll('[data-rm]').forEach(b => b.onclick = async () => {
    const f = S.denFiles.find(x => x.id === b.dataset.rm);
    if (!await dialog('Remover planilha?', `${f.name} sai desta conciliação, mas continua guardada no histórico.`, { okText: 'Remover' })) return;
    try { await q(sb.from('conciliacao_arquivos').update({ ativo: false }).eq('id', f.arquivoId), 'Remover'); } catch (e) { fail(e); return; }
    S.denFiles = S.denFiles.filter(x => x !== f); S.conciliado = false; if (f.dentistaId && !S.denFiles.some(x => x.dentistaId === f.dentistaId)) Object.keys(S.trava || {}).forEach(k => { if (S.trava[k].dentistaId === f.dentistaId) delete S.trava[k]; }); renderDen(); checkReady(); if (S.result) run(false); salvar();
  });
  applyRO();
}
function checkReady() {
  const btn = $('#btnRun'), msg = $('#readyMsg');
  if (!S.sys) { btn.disabled = true; msg.textContent = 'Falta a planilha do sistema.'; return; }
  const semDent = S.denFiles.filter(f => !f.dentistaId).length;
  btn.disabled = false;
  msg.innerHTML = semDent ? `<span style="color:var(--warn)">⚠ ${semDent} planilha(s) sem dentista vinculado — serão ignoradas.</span>` : `${n0(S.sys.rows.length)} linhas do sistema · ${S.denFiles.length} planilha(s) de dentista`;
}
$('#btnRun').onclick = async () => { S.conciliado = true; run(true); salvar(); await flushNow().catch(() => {}); atualizarHistorico(true); };
$('#tolDiv').onchange = () => { if (S.result) run(false); salvar(); };
$('#limClin').onchange = $('#limModo').onchange = () => { if (S.result) run(false); salvar(); };

/* ===================== conciliação ===================== */
function run(go) {
  if (!S.sys) return;
  S.result = Core.reconcile({
    systemRows: S.sys.rows, dentistFiles: S.denFiles.filter(f => f.dentistaId), dentistas: S.cad.dentistas, especialidades: S.cad.especialidades,
    situacoesBase: [...S.sitBase], overrides: S.overrides, diariasOverride: S.diarias, resolucoes: S.resolucoes, lancamentos: S.lancamentos, splits: S.splits, regrasProc: S.cad.regras.filter(r => r.ativo && dentById(r.dentistaId)?.ativo), aprovadas: S.aprovadas, decAtend: { ...S.decAtend, ...decisoesGuiaParaMotor() }, tolDiv: Math.max(0, +$('#tolDiv').value || 0), glosas: glosasParaMotor(), pendPagas: pendPagasParaMotor(), regraValor: regraValorAtual(), regraOrto: { ids: ortodontistas() },
  });
  renderResult(); renderCompBar(); if (!$('#tab-glosa').classList.contains('hide')) renderGlosa();
  if (go) { S.view.page = 0; showTab('res'); }
}
function renderResult() {
  const R = (S.conciliado || S.ro) ? S.result : null;
  $('#resEmpty').classList.toggle('hide', !!R); $('#resBody').classList.toggle('hide', !R);
  if (!R) { $('#resSub').textContent = ''; $('#resEmpty').innerHTML = S.result ? '<b>Clique em "Conciliar e calcular comissões"</b>As planilhas estão carregadas. Vá na aba <b>Conciliação</b> e clique no botão para ver o resultado.' : '<b>Nenhuma conciliação ainda</b>Suba as planilhas na aba Conciliação e clique em "Conciliar e calcular comissões".'; return; }
  const T = R.tot;
  $('#resSub').textContent = `${compLabel(S.conc?.competencia)}${S.ro ? ' · 🔒 fechada' : ''} · ${S.sys.fileName} · ${S.denFiles.filter(f => f.dentistaId).length} planilha(s) de dentista`;
  const pId = T.linhas ? T.identificadas / T.linhas * 100 : 0;
  const w = v => (T.linhas ? v / T.linhas * 100 : 0) + '%';
  $('#kpis').innerHTML = `
    <div class="kpi"><span>Produção total</span><b>${brl(T.producao)}</b><small>${n0(T.guias)} guias · ${n0(T.linhas)} linhas</small></div>
    <div class="kpi"><span>Base comissionável</span><b>${brl(T.base)}</b><small>${[...S.sitBase].join(', ') || 'todas as situações'}${T.aprovadasQtd ? ` + ${n0(T.aprovadasQtd)} pendência(s) aprovada(s)` : ''}${T.ajustes ? ' · ajustes ' + brl(T.ajustes) : ''}</small></div>
    <div class="kpi hl"><span>Comissão total</span><b>${brl(T.comissao)}</b><small>${R.resumo.length} dentistas</small></div>
    <div class="kpi"><span>Linhas identificadas</span><b>${pId.toFixed(1).replace('.', ',')}%</b>
      <div class="bar2"><i style="width:${w(T.viaDentista)};background:var(--ok)"></i><i style="width:${w(T.viaSistema)};background:var(--info)"></i><i style="width:${w(T.manual)};background:#6b46c1"></i><i style="width:${w(T.conflitos)};background:var(--warn)"></i></div></div>
    <div class="kpi ${T.naoIdent + T.conflitos ? 'bad' : ''}"><span>Sem executor</span><b>${brl(T.naoIdentValor)}</b><small>${n0(T.naoIdent)} linhas · ${n0(T.conflitos)} conflitos</small></div>
    <div class="kpi ${T.pendencias ? 'bad' : ''}" style="cursor:pointer" id="kpiPend"><span>Pendências p/ decidir</span><b>${n0(T.pendencias)}</b><small>${n0(T.divPend)} diverg. · ${n0(T.neAbertos)} não localiz. · ${n0(T.conflitos)} confl.</small></div>`;
  renderFiltroGlobal(); renderResumo(); renderPainel(); renderPend();
  $('#kpiPend').onclick = () => { S.painel.f = 'pend'; S.painel.page = 0; renderPainel(); $('#cardPainel').scrollIntoView({ behavior: 'smooth', block: 'start' }); };
  applyRO();
}
function renderResumo() {
  const rows = S.result.resumo.filter(r => !S.gf.dent || S.gf.dent === '_none' || r.dentistaId === S.gf.dent);
  const tot = k => rows.reduce((a, r) => a + r[k], 0);
  $('#tblResumo').innerHTML = `<colgroup><col style="width:15%"><col style="width:8%"><col style="width:10%"><col style="width:5%"><col style="width:5%"><col style="width:10%"><col style="width:8%"><col style="width:8%"><col style="width:10%"><col style="width:6%"><col style="width:9%"><col style="width:6%"></colgroup>
  <thead><tr><th>Dentista</th><th>Especialidade</th><th>Remuneração</th><th class="num">Guias</th><th class="num">Proc.</th><th class="num">Produção</th><th class="num" title="Ajustes de divergência e lançamentos não localizados atribuídos">Ajustes</th><th class="num" title="Glosas descontadas (aba Glosas)">Glosas</th><th class="num">Base</th><th class="num">Diárias</th><th class="num">Comissão</th><th class="num">Pgto</th></tr></thead>
  <tbody>${rows.length ? rows.map(r => `<tr style="cursor:pointer" data-dent="${r.dentistaId}" title="Conferir informado × apurado de ${esc(r.nome)}">
    <td><b style="color:var(--brand);text-decoration:underline;text-underline-offset:3px">${esc(r.nome)}</b></td><td>${esc(r.especialidade)}</td>
    <td>${r.forma === 'percentual' ? r.valorRef + '% da base' : r.forma === 'diaria' ? brl(r.valorRef) + '/dia' : brl(r.valorRef) + ' fixo'}</td>
    <td class="num">${n0(r.guias)}</td><td class="num">${n0(r.procs)}</td><td class="num">${brl(r.producao)}</td><td class="num" style="color:${r.ajustes ? 'var(--ink)' : 'var(--muted)'}">${r.ajustes ? brl(r.ajustes) : '—'}</td><td class="num" style="color:${r.glosas ? 'var(--bad)' : 'var(--muted)'}">${r.glosas ? brl(r.glosas) : '—'}</td><td class="num">${brl(r.base)}</td>
    <td class="num">${r.forma === 'diaria' ? `<input class="inp num" type="number" min="0" step="1" value="${r.diarias}" data-dia="${r.dentistaId}" title="Calculado: ${r.diariasCalc}" style="width:60px;text-align:right">` : `<span class="muted">${r.diariasCalc}</span>`}</td>
    <td class="num"><b>${brl(r.comissao)}</b></td><td class="num">${pgtoTxt(r.dentistaId)}</td></tr>`).join('') : `<tr><td colspan="12" class="empty">Nenhum dentista identificado. Confira o cadastro e os vínculos das planilhas.</td></tr>`}</tbody>
  <tfoot><tr><td>Total</td><td></td><td></td><td class="num">${n0(tot('guias'))}</td><td class="num">${n0(tot('procs'))}</td><td class="num">${brl(tot('producao'))}</td><td class="num">${brl(tot('ajustes'))}</td><td class="num">${brl(tot('glosas'))}</td><td class="num">${brl(tot('base'))}</td><td></td><td class="num">${brl(tot('comissao'))}</td><td></td></tr></tfoot>`;
  $('#tblResumo').querySelectorAll('tr[data-dent]').forEach(tr => tr.onclick = e => {
    if (e.target.tagName === 'INPUT') return;
    abrirConferencia(tr.dataset.dent);
  });
  renderPgInfo();
  $('#tblResumo').querySelectorAll('[data-dia]').forEach(i => i.onchange = () => { S.diarias[i.dataset.dia] = Math.max(0, +i.value || 0); run(false); salvar(); });
}
/* ===================== conferência do dentista ===================== */
const ST_LBL = { ok: '✓ Conciliado', dif: '≠ Diferença', so_sistema: 'Só no sistema', outro: 'Apurado p/ outro / sem executor', pendente: 'Pendente no sistema', nao_localizado: 'Não localizado no sistema' };
const ST_CURTO = { ok: '✓ Conciliado', dif: '≠ Diferença', so_sistema: 'Só no sistema', outro: 'Com outro dentista', pendente: 'Pendente', nao_localizado: 'Não está no sistema', glosa: 'Glosa', pend_paga: 'Pendência paga' };
ST_LBL.glosa = 'Glosa descontada'; ST_LBL.pend_paga = 'Pendência de outro mês';
function remDent(id) { const d = dentById(id), esp = d ? S.cad.especialidades.find(e => e.id === d.especialidadeId) : null; return { forma: d?.forma || esp?.forma || 'percentual', valor: Number(d?.valor ?? esp?.valor ?? 0) }; }
const tagDm = r => r.status === 'outro' && (r.det?.executores || []).every(x => x === null) ? 'Aguardando decisão' : ST_CURTO[r.status];
function comissaoLinha(id, base) { const r = remDent(id); return r.forma === 'percentual' ? base * r.valor / 100 : null; }
function situacaoDet(r, id) {
  const nm = x => dentById(x)?.nome || '?';
  const origem = (r.origens || []).map(o => ({ regra: 'por regra de procedimento', sistema: 'pelo Resp. no sistema', manual: 'por decisão manual', split: 'por divisão entre dentistas', lancamento: 'por decisão (lançamento fora do sistema)', ajuste: 'com ajuste para o valor informado', dentista: 'pela sua produção', atendimento: 'pela sua produção (atendimento)', aprovada: 'pendência aprovada' }[o])).filter(Boolean);
  switch (r.status) {
    case 'ok': return r.ajusteInf ? `Conciliado com ajuste na conferência: o sistema tinha ${brl(r.sisLinhas || 0)} e foi pago ${brl(r.apurado)}. Comissão sobre ${brl(r.base)}.` : `Conciliado. Comissão sobre ${brl(r.base)}.`;
    case 'dif': return `Comissão sobre ${brl(r.base)} (${r.ajusteInf ? `ajustado na conferência; o sistema tinha ${brl(r.sisLinhas || 0)}` : 'valor do sistema'}). Diferença entre informado e sistema: ${brl(r.dif)}.`;
    case 'outro': { const ex = r.det?.executores || []; const ps = (r.det?.splits || []).filter(p => p.dentistaId).map(p => `${nm(p.dentistaId)} ${p.pct}%`);
      return ex.includes(null) && ex.length === 1 ? 'Sem executor definido: aguardando decisão da clínica.' : `Associado a ${[...ex.filter(x => x && x !== 'split').map(nm), ...(ps.length ? ['divisão: ' + ps.join(', ')] : [])].join(', ') || '—'}${ex.includes(null) ? '; parte do atendimento ainda sem executor (aguardando decisão)' : ''}.`; }
    case 'pendente': return `Pendente no sistema da clínica: ${(r.det?.motivos || []).map(m => m.replace(/[.\s]+$/, '')).join('; ') || 'sem motivo informado'}. Fica fora da comissão até a aprovação do pagamento.`;
    case 'nao_localizado': { const d = r.det?.decisao; return !d ? 'A guia não está na planilha da clínica deste mês: aguardando decisão.' : d.descartado ? `Não considerado neste mês${d.motivo ? ` (${d.motivo})` : ''}.` : d.dentistaId === id ? `Não está no sistema; pago a você pelo valor informado (${brl(d.valor ?? r.informado)}).` : `Não está no sistema; atribuído a ${nm(d.dentistaId)}.`; }
    case 'so_sistema': return `Lançado pela clínica e atribuído a você ${origem.join(', ') || ''}. Comissão sobre ${brl(r.base)}.`;
    case 'glosa': return `Glosa do convênio descontada da base: ${r.procSis.join('; ')}.`;
    case 'pend_paga': return `Pendência de ${r.pendPaga} aprovada para pagamento nesta competência. Comissão sobre ${brl(r.base)}.`;
  }
  return '';
}
let dmState = { id: null, f: 'todas' };
function irParaLinha(q) {
  if (!q) return;
  $('#dentModal').classList.remove('on'); S.painel.f = 'todos'; setFiltroGlobal('', q); showTab('res');
  setTimeout(() => { $('#cardPainel').scrollIntoView({ behavior: 'smooth', block: 'start' }); $('#tblPainel').querySelectorAll('tbody tr').forEach(tr => { tr.classList.remove('flash'); void tr.offsetWidth; tr.classList.add('flash'); }); }, 60);
  toast(`Mostrando a conferência de "${q}". Para ver tudo de novo, clique em "limpar" no topo.`);
}
$('#dmTbl').addEventListener('click', e => { const a = e.target.closest('[data-dmgo]'); if (!a) return; e.preventDefault(); irParaLinha(a.dataset.dmgo); });
function abrirConferencia(id) { dmState = { id, f: 'todas' }; renderConferencia(); $('#dentModal').classList.add('on'); }
$('#dmFechar').onclick = () => $('#dentModal').classList.remove('on');
$('#dmDet').onclick = () => { $('#dentModal').classList.remove('on'); S.painel.f = 'todos'; setFiltroGlobal(dmState.id, ''); showTab('res'); setTimeout(() => $('#cardPainel').scrollIntoView({ behavior: 'smooth', block: 'start' }), 50); };
function renderConferencia() {
  const id = dmState.id, d = dentById(id);
  const C = Core.compararDentista({ dentistaId: id, dentistFiles: S.denFiles.filter(f => f.dentistaId), result: S.result, systemRows: S.sys.rows, tol: Math.max(0, +$('#tolDiv').value || 0) });
  const conc = C.temPlanilha && C.difs + C.outro + C.naoLocalizado + C.soSistema + C.pendente === 0;
  $('#dmTitle').textContent = d?.nome || '—';
  $('#dmStatus').innerHTML = !C.temPlanilha ? '<span class="pill novo">Sem planilha do dentista</span>' : conc ? '<span class="pill fech">✓ Conciliado</span>' : '<span class="pill rasc">≠ Não conciliado</span>';
  $('#dmHint').textContent = C.temPlanilha
    ? 'Comparação por atendimento entre o que o dentista informou na planilha de produção e o que foi apurado no sistema para ele (linhas atribuídas, divisões e ajustes). Guias pendentes em aberto não entram no apurado.'
    : 'Este dentista não enviou planilha de produção nesta competência: tudo que aparece foi apurado pelo sistema (regras, Resp. no sistema ou atribuição manual).';
  const k = (t, v, sub, cls = '') => `<div class="kpi ${cls}"><span>${t}</span><b>${v}</b><small>${sub}</small></div>`;
  const rsD = S.result.resumo.find(x => x.dentistaId === id), remD = remDent(id);
  $('#dmKpis').innerHTML = k('Atendimentos', n0(C.rows.filter(r => !r.glosa).length), `${n0(C.rows.filter(r => r.base).length)} entram na comissão`)
    + k('Conciliados', `${n0(C.ok)} de ${n0(C.rows.filter(r => !r.glosa).length)}`, `${n0(C.difs)} com diferença · ${n0(C.outro + C.pendente + C.naoLocalizado)} fora da comissão`)
    + k('Glosas descontadas', brl(C.glosas || 0), C.glosas ? 'reduzem o valor considerado' : 'nenhuma neste mês')
    + k('Valor considerado', brl(rsD?.base || 0), 'base de cálculo da comissão')
    + k('Comissão apurada', brl(rsD?.comissao || 0), remD.forma === 'percentual' ? `${remD.valor}% de ${brl(rsD?.base || 0)}` : remD.forma === 'diaria' ? `${rsD?.diarias || 0} diária(s) × ${brl(remD.valor)}` : 'valor fixo', 'ok');
  const tabs = [['todas', 'Todos', C.rows.length], ['ok', ST_LBL.ok, C.ok], ['dif', ST_LBL.dif, C.difs], ['so_sistema', ST_LBL.so_sistema, C.soSistema], ['outro', 'Com outro dentista', C.outro], ['pendente', 'Pendente', C.pendente], ['nao_localizado', 'Não está no sistema', C.naoLocalizado], ['glosa', 'Glosas', C.rows.filter(r => r.glosa).length]].filter(t => t[0] === 'todas' || t[2]);
  $('#dmSeg').innerHTML = tabs.map(([kk, t, c]) => `<button class="${dmState.f === kk ? 'on' : ''}" data-dmf="${kk}">${t}<em>${c}</em></button>`).join('');
  $('#dmSeg').querySelectorAll('button').forEach(b => b.onclick = () => { dmState.f = b.dataset.dmf; renderConferencia(); });
  dmState.C = C;
  const rows = C.rows.filter(r => dmState.f === 'todas' || r.status === dmState.f);
  const com = r => comissaoLinha(id, r.base);
  $('#dmTbl').innerHTML = `<colgroup><col style="width:17%"><col style="width:12%"><col style="width:27%"><col style="width:10%"><col style="width:9%"><col style="width:25%"></colgroup>
    <thead><tr><th>Atendimento / paciente</th><th>Guia(s)</th><th>Procedimentos (informado · apurado)</th><th class="num" title="Valor que entra no cálculo da comissão">Valor considerado</th><th class="num">Comissão</th><th>Situação</th></tr></thead>
    <tbody>${rows.length ? rows.map(r => `<tr>
      <td class="two"><a href="#" class="dmgo" data-dmgo="${esc(r.tipoRef === 'a' ? r.ref : (r.guiasSis[0] || r.guiasInf[0] || r.paciente || ''))}" title="Abrir esta linha na conferência das guias"><span class="l"><span class="mono" style="font-size:12px">${r.tipoRef === 'a' ? esc(r.ref) : '—'}</span> · ${esc(r.paciente || '—')}</span></a><small>${r.data ? new Date(r.data).toLocaleDateString('pt-BR') : ''}</small></td>
      <td class="two"><span class="l mono" style="font-size:12px">${esc(r.guiasInf.join(', ') || '—')}</span><small class="mono">${r.guiasSis.length ? 'sist.: ' + esc(r.guiasSis.join(', ')) : ''}</small></td>
      <td class="two"><span class="l">${esc(r.procInf.join('; ') || '—')}</span><small>${esc(r.procSis.join('; ') || '—')}</small></td>
      <td class="num" style="color:${r.base ? (r.base < 0 ? 'var(--bad)' : 'var(--ink)') : 'var(--muted)'}">${r.base ? brl(r.base) : '—'}</td>
      <td class="num"><b style="color:${com(r) < 0 ? 'var(--bad)' : 'var(--ink)'}">${com(r) == null ? '—' : com(r) ? brl(com(r)) : '—'}</b></td>
      <td><span class="tag st-${r.status === 'glosa' ? 'nao_localizado' : r.status === 'pend_paga' ? 'ok' : r.status}">${tagDm(r)}</span><div style="font-size:11.5px;line-height:1.35;margin-top:4px;color:var(--ink2)">${esc(situacaoDet(r, id))}</div></td></tr>`).join('') : '<tr><td colspan="6" class="empty">Nada neste filtro.</td></tr>'}</tbody>
    <tfoot><tr><td colspan="3">${n0(rows.length)} linha(s) · clique no atendimento para abrir a linha na conferência</td><td class="num">${brl(rows.reduce((a, r) => a + r.base, 0))}</td><td class="num">${remDent(id).forma === 'percentual' ? brl(rows.reduce((a, r) => a + (com(r) || 0), 0)) : '—'}</td><td></td></tr></tfoot>`;
}

/* ===================== enviado para pagamento ===================== */
function linhasDoDentista(id) { return S.result.linhas.filter(l => l.executorId === id || (l.origem === 'split' && (l.split || []).some(p => p.dentistaId === id))); }
function pgtoDe(id) { return S.pagamentos.filter(p => p.dentistas.some(x => x.id === id)).sort((a, b) => b.em.localeCompare(a.em))[0] || null; }
function linhaPgto(lid) { const p = S.pagamentos.filter(pg => pg.linhas.includes(lid)).sort((a, b) => b.em.localeCompare(a.em))[0]; return p ? p.data : null; }
const dataBR = d => d ? d.split('-').reverse().join('/') : '';
function pgtoTxt(id) {
  const p = pgtoDe(id); if (!p) return '<span class="muted">—</span>';
  const ls = linhasDoDentista(id); const pend = ls.filter(l => !linhaPgto(l.id)).length;
  return `<span title="Enviado em ${dataBR(p.data)} por ${esc(p.por)}${pend ? ` · ${pend} linha(s) nova(s) ainda não enviadas` : ''}" style="color:${pend ? 'var(--warn)' : 'var(--ok)'};font-weight:700;font-size:12px">${dataBR(p.data).slice(0, 5)}${pend ? '*' : ''}</span>`;
}
function renderPgInfo() {
  const n = S.pagamentos.length;
  $('#pgInfo').innerHTML = n ? `último envio: <b>${dataBR(S.pagamentos[n - 1].data)}</b> (${n0(S.pagamentos[n - 1].dentistas.length)} dentista(s)) · <a href="#" id="pgUndo" style="color:var(--bad)">desfazer</a>` : '';
  $('#btnPgto').disabled = S.ro || !S.result?.resumo.length;
  const u = $('#pgUndo'); if (u) u.onclick = async e => {
    e.preventDefault(); if (S.ro) return;
    const p = S.pagamentos[S.pagamentos.length - 1];
    if (!await dialog('Desfazer o último envio para pagamento?', `Envio de ${dataBR(p.data)} para ${p.dentistas.map(x => x.nome).join(', ')}. As transações deixam de ter essa data de pagamento.`, { okText: 'Desfazer envio' })) return;
    S.pagamentos.pop(); run(false); salvar(); toast('Envio para pagamento desfeito');
  };
}
$('#btnPgto').onclick = () => {
  if (S.ro || !S.result) return;
  const R = S.result.resumo;
  $('#pgData').value = new Date().toISOString().slice(0, 10);
  $('#pgLista').innerHTML = `<table class="t"><colgroup><col style="width:8%"><col style="width:44%"><col style="width:18%"><col style="width:16%"><col style="width:14%"></colgroup>
    <thead><tr><th></th><th>Dentista</th><th class="num">Comissão</th><th class="num">Linhas</th><th class="num">Já enviado</th></tr></thead><tbody>
    ${R.map(r => { const p = pgtoDe(r.dentistaId); return `<tr><td><input type="checkbox" data-pgd="${r.dentistaId}" ${p ? '' : 'checked'} style="accent-color:var(--brand)"></td><td><b>${esc(r.nome)}</b></td><td class="num">${brl(r.comissao)}</td><td class="num">${n0(linhasDoDentista(r.dentistaId).length)}</td><td class="num">${p ? dataBR(p.data) : '—'}</td></tr>`; }).join('')}</tbody></table>`;
  const upd = () => { const ids = [...document.querySelectorAll('[data-pgd]:checked')].map(x => x.dataset.pgd); $('#pgTotal').textContent = `${ids.length} dentista(s) · comissão ${brl(R.filter(r => ids.includes(r.dentistaId)).reduce((a, r) => a + r.comissao, 0))}`; };
  document.querySelectorAll('[data-pgd]').forEach(x => x.onchange = upd);
  $('#pgTodos').onclick = () => { document.querySelectorAll('[data-pgd]').forEach(x => x.checked = true); upd(); };
  $('#pgNenhum').onclick = () => { document.querySelectorAll('[data-pgd]').forEach(x => x.checked = false); upd(); };
  $('#pgMsg').textContent = ''; upd(); $('#pgModal').classList.add('on');
};
$('#pgCancel').onclick = () => $('#pgModal').classList.remove('on');
$('#pgOk').onclick = () => {
  const data = $('#pgData').value; const ids = [...document.querySelectorAll('[data-pgd]:checked')].map(x => x.dataset.pgd);
  if (!data) { $('#pgMsg').textContent = 'Informe a data do pagamento.'; return; }
  if (!ids.length) { $('#pgMsg').textContent = 'Selecione pelo menos um dentista.'; return; }
  const R = S.result.resumo;
  const linhas = [...new Set(ids.flatMap(id => linhasDoDentista(id).map(l => l.id)))];
  S.pagamentos.push({ id: Date.now().toString(36), data, em: new Date().toISOString(), por: S.user?.email || '',
    dentistas: ids.map(id => { const r = R.find(x => x.dentistaId === id); return { id, nome: r?.nome || dentById(id)?.nome, comissao: +(r?.comissao || 0).toFixed(2), producao: +(r?.producao || 0).toFixed(2) }; }), linhas });
  $('#pgModal').classList.remove('on'); run(false); salvar();
  toast(`${n0(linhas.length)} transação(ões) de ${ids.length} dentista(s) marcadas com pagamento em ${dataBR(data)}`);
};

const ORIG = [['todas', 'Todas'], ['dentista', 'Via guia'], ['atendimento', 'Via atendimento'], ['sistema', 'Via sistema'], ['manual', 'Manual'], ['nao_identificado', 'Sem executor'], ['conflito', 'Conflito'], ['split', 'Dividida'], ['regra', 'Por regra'], ['aprovada', 'Pendência aprovada'], ['alerta', 'Com alerta']];
const ORIG_LBL = { dentista: 'Dentista (guia)', atendimento: 'Dentista (atendimento)', sistema: 'Sistema', manual: 'Manual', nao_identificado: 'Sem executor', conflito: 'Conflito', split: 'Dividida entre dentistas', regra: 'Regra por procedimento' };
/* ===================== conferência das guias (uma linha por guia) ===================== */
const DEC = { pendente: '⚠ Pendente', sistema: 'Manter sistema', informado: 'Usar valor informado', split: '÷ Dividir entre dentistas' };
const RST = { match: ['✓ Match', 'st-ok'], dois: ['⚠ Dois dentistas informaram', 'st-outro'], valor: ['≠ Divergência de valor', 'st-dif'],
  nao_planilha: ['Não encontrado na planilha', 'st-so_sistema'], sistema: ['✓ Pago pelo sistema', 'st-ok'], nao_sistema: ['Não encontrado no sistema', 'st-nao_localizado'], resolvido: ['✓ Resolvido', 'st-ok'] };
const ehPend = o => o.st === 'dois' || o.st === 'valor' || o.st === 'nao_sistema' || (o.st === 'nao_planilha' && o.semExec);
const noFiltro = (o, f) => f === 'todos' || (f === 'pend' ? ehPend(o) : f === 'nao' ? (o.st === 'nao_planilha' || o.st === 'nao_sistema') : f === 'match' ? (o.st === 'match' || o.st === 'sistema') : o.st === f);
const RSEG = [['pend', '⚠ Pendências'], ['todos', 'Todas'], ['match', '✓ Match'], ['dois', 'Dois dentistas informaram'], ['valor', 'Divergência de valor'], ['nao', 'Não encontrado'], ['resolvido', 'Resolvido']];
S.painel = { f: 'pend', page: 0 };
S.gf = { dent: '', q: '' };
if (!S.decGuia) S.decGuia = {};
if (!S.decGuiaAuto) S.decGuiaAuto = {};
const tolV = () => Math.max(0.05, +$('#tolDiv').value || 0);
const ehRegraProc = p => S.cad.regras.some(r => r.ativo && dentById(r.dentistaId)?.ativo && Core.norm(p).includes(Core.norm(r.termo)));
/* valor informado por guia (independe do cálculo) */
function infPorGuia() {
  if (!S.sys) return {};
  const sysGuias = S.sys.guiaSet, sysAt = S.sys.atSet;
  const porAt = {}; S.sys.rows.forEach(r => { if (!r.atendimento) return; (porAt[r.atendimento] = porAt[r.atendimento] || {}); const g = porAt[r.atendimento]; if (!ehRegraProc(r.procedimento)) g[r.guia] = (g[r.guia] || 0) + r.valor; });
  const M = {};
  S.denFiles.filter(f => f.dentistaId).forEach(f => (f.itens || []).forEach(it => {
    let k = null, viaAt = false;
    if (it.guia && sysGuias.has(it.guia)) k = 'g:' + it.guia;
    else if (it.atend && sysAt.has(it.atend)) { const gs = Object.entries(porAt[it.atend] || {}).sort((a, b) => b[1] - a[1]); if (!gs.length) return; k = 'g:' + gs[0][0]; viaAt = true; }
    else return;
    const o = ((M[k] = M[k] || {})[f.dentistaId] = M[k][f.dentistaId] || { valor: 0, procs: [], viaAt: false });
    o.valor += it.valor || 0; if (it.procedimento) o.procs.push(it.procedimento); if (viaAt) o.viaAt = true;
  }));
  return M;
}
/* decisões por guia → parâmetro do motor (com o valor informado já resolvido) */
function decisoesGuiaParaMotor() {
  const inf = infPorGuia(), out = {};
  Object.entries(S.trava || {}).forEach(([k, t]) => { if (!S.decGuia[k]?.destino && dentById(t.dentistaId)) out[k] = { valor: 'sistema', destino: { tipo: 'dentista', dentistaId: t.dentistaId }, alvo: null }; });
  Object.entries(S.decGuia).forEach(([k, d]) => {
    if (!d?.destino) return;
    const i = inf[k] || {}; const vals = Object.values(i).map(o => o.valor);
    if (d.valor === 'livre') { out[k] = { valor: 'informado', destino: d.destino, alvo: +d.livre || 0 }; return; }
    const alvo = d.valor === 'informado' ? (d.destino.tipo === 'dentista' && i[d.destino.dentistaId] ? i[d.destino.dentistaId].valor : (vals.length ? Math.max(...vals) : null)) : null;
    out[k] = { valor: d.valor || 'sistema', destino: d.destino, alvo };
  });
  return out;
}
function buildLinhasConf() {
  const R = S.result, inf = infPorGuia(), M = new Map();
  R.linhas.forEach(l => {
    const k = (l.regra ? 'r:' : 'g:') + l.guia;
    if (!M.has(k)) M.set(k, { k, guia: l.guiaRaw, data: l.data, paciente: l.paciente, lines: [], procs: [], resp: new Set(), regra: !!l.regra });
    const o = M.get(k); o.lines.push(l); o.procs.push(l.procedimento); o.resp.add(l.dentistaSistema);
  });
  Object.entries(inf).forEach(([k, i]) => { const tgt = M.get(k) || M.get('r:' + k.slice(2)); if (tgt) tgt.inf = i; });
  const rSisBy = {}; M.forEach(o => { if (o.regra) rSisBy[o.k.slice(2)] = o.lines.reduce((a, l) => a + l.valor, 0); });
  const rows = [...M.values()].map(o => {
    o.inf = o.inf || {};
    o.sis = o.lines.reduce((a, l) => a + l.valor, 0);
    const ex = new Set(); let semEx = false; o.lines.forEach(l => { if (l.executorId) ex.add(l.executorId); else if (l.origem === 'split') (l.split || []).forEach(p => ex.add(p.dentistaId)); else semEx = true; });
    o.executores = [...ex]; o.semExec = semEx; o.split = o.lines.some(l => l.origem === 'split');
    const ids = Object.keys(o.inf); o.nInf = ids.length; o.infIds = ids;
    o.maxInf = ids.length ? Math.max(...ids.map(id => o.inf[id].valor)) : null;
    o.dec = S.decGuia[o.k] || null;
    o.trava = !o.dec?.destino && S.trava?.[o.k] && dentById(S.trava[o.k].dentistaId) ? S.trava[o.k] : null;
    const ref = o.trava && o.inf[o.trava.dentistaId] ? o.inf[o.trava.dentistaId].valor : o.maxInf;
    o.dif = o.nInf ? ref - o.sis : 0;
    // o dentista pode informar a guia inteira, incluindo a consulta que vai para a CLINICA pela regra
    const rSis = !o.regra ? rSisBy[o.k.slice(2)] || 0 : 0;
    if (o.nInf && rSis && Math.abs(o.dif) > tolV() && Math.abs(ref - o.sis - rSis) <= tolV()) { o.dif = 0; o.inclRegra = rSis; }
    if (o.dec?.destino) o.st = 'resolvido';
    else if (o.trava) { o.st = 'match'; o.outrosInf = ids.filter(id => id !== o.trava.dentistaId); }
    else if (o.regra) { o.st = 'match'; o.porRegra = true; }
    else if (o.nInf >= 2) o.st = 'dois';
    else if (o.nInf === 1 && Math.abs(o.dif) > tolV()) o.st = 'valor';
    else if (o.nInf === 1) o.st = 'match';
    else o.st = semEx ? 'nao_planilha' : 'sistema';
    o.resp = [...o.resp];
    o.busca = Core.norm([o.guia, o.paciente, ...o.procs, ...o.resp, o.lines[0]?.atendimento].join(' '));
    return o;
  });
  // conferência pelo atendimento: o dentista costuma informar 1 guia para o atendimento todo, e o sistema divide em várias
  const porAt = {};
  rows.forEach(o => { const at = o.lines[0]?.atendimento; if (at && !o.regra) (porAt[at] = porAt[at] || []).push(o); });
  Object.values(porAt).forEach(rs => {
    if (rs.length < 2) return;
    const dents = new Set(rs.flatMap(o => [...o.infIds, ...o.executores]));
    dents.forEach(D => {
      const inf = rs.reduce((a, o) => a + (o.inf[D]?.valor || 0), 0);
      if (!inf) return;
      const sis = rs.reduce((a, o) => a + o.lines.filter(l => l.executorId === D).reduce((x, l) => x + l.valor, 0), 0);
      if (Math.abs(inf - sis) > tolV()) return;
      const gs = rs.filter(o => o.inf[D] || o.executores.includes(D));
      gs.forEach(o => {
        if (o.dec?.destino || o.nInf >= 2) return;
        if (['valor', 'nao_planilha', 'sistema', 'match'].includes(o.st) && (o.inf[D] || (o.executores.length === 1 && o.executores[0] === D && !o.semExec))) {
          o.st = 'match'; o.viaAt = { dentistaId: D, guias: rs.map(x => x.guia), inf, sis };
        }
      });
    });
  });
  // o que bateu fica travado: uma planilha carregada depois não reabre a guia
  if (S.conciliado && !S.ro) {
    let novos = 0;
    rows.forEach(o => { if (o.st === 'match' && !o.trava && !o.porRegra && !o.dec) { const D = o.viaAt?.dentistaId || (o.nInf === 1 ? o.infIds[0] : null); if (D) { S.trava[o.k] = { dentistaId: D, em: new Date().toISOString() }; o.trava = S.trava[o.k]; novos++; } } });
    if (novos) setTimeout(salvar, 0);
  }
  R.naoEncontradas.forEach(x => rows.push({ k: x.id, ne: x, guia: x.guia || ('atend. ' + x.atend), data: x.data, paciente: x.paciente, procs: [x.procedimento], resp: [], lines: [], sis: 0,
    inf: { [x.informanteId]: { valor: x.valor || 0, procs: [x.procedimento] } }, infIds: [x.informanteId], nInf: 1, maxInf: x.valor || 0, dif: x.valor || 0, executores: x.decisao?.dentistaId ? [x.decisao.dentistaId] : [],
    st: x.decisao?.dentistaId || x.decisao?.descartado ? 'resolvido' : 'nao_sistema', busca: Core.norm([x.guia, x.atend, x.paciente, x.procedimento].join(' ')) }));
  return rows;
}
function linhasFiltradas(all) {
  const qq = Core.norm(S.gf.q), D = S.gf.dent;
  const nomeD = D && D !== '_none' ? dentById(D) : null;
  return all.filter(o => (!D || (D === '_none' ? o.semExec : o.executores.includes(D) || o.infIds.includes(D) || (nomeD && o.resp.some(r => Core.matchDentist(r, [nomeD]))))) && (!qq || o.busca.includes(qq)));
}
function renderFiltroGlobal() {
  const opts = `<option value="">Todos os dentistas</option><option value="_none">— guias sem executor —</option>` + ativos().map(d => `<option value="${d.id}">${esc(d.nome)}</option>`).join('');
  $('#gDent').innerHTML = opts; $('#gDent').value = S.gf.dent;
  if ($('#gBusca').value !== S.gf.q) $('#gBusca').value = S.gf.q;
  const nome = S.gf.dent === '_none' ? 'guias sem executor' : dentById(S.gf.dent)?.nome;
  $('#gInfo').innerHTML = S.gf.dent || S.gf.q ? `Filtrando ${nome ? '<b>' + esc(nome) + '</b>' : ''}${S.gf.q ? ` “${esc(S.gf.q)}”` : ''} em todas as tabelas · <a href="#" id="gLimpar">limpar</a>` : '';
  const lk = $('#gLimpar'); if (lk) lk.onclick = e => { e.preventDefault(); setFiltroGlobal('', ''); };
}
function setFiltroGlobal(dent, q) { S.gf.dent = dent; S.gf.q = q; S.painel.page = 0; S.pendView.dent = dent === '_none' ? '_' : dent; S.pendView.page = 0; renderResult(); }
$('#gDent').onchange = e => setFiltroGlobal(e.target.value, S.gf.q);
let gTimer = null; $('#gBusca').oninput = e => { clearTimeout(gTimer); gTimer = setTimeout(() => { S.gf.q = e.target.value; S.painel.page = 0; renderFiltroGlobal(); renderPainel(); }, 250); };

function execSelect(o) {
  if (o.ne) { const d = o.ne.decisao || {}; const sel = d.descartado ? '_x' : (d.dentistaId || '');
    return `<select class="inp" data-ne="${esc(o.ne.id)}" style="${sel ? '' : 'border-color:var(--warn)'}"><option value="">⚠ atribuir a…</option><option value="_x" ${sel === '_x' ? 'selected' : ''}>Não considerar</option>${ativos().map(dd => `<option value="${dd.id}" ${dd.id === sel ? 'selected' : ''}>${esc(dd.nome)}${dd.id === o.ne.informanteId ? ' (informou)' : ''}</option>`).join('')}</select>`; }
  const d = o.dec?.destino;
  const cur = d ? (d.tipo === 'split' ? '_split' : d.dentistaId) : o.split ? '_cur' : o.executores.length === 1 && !o.semExec ? o.executores[0] : '';
  const curTxt = o.split ? '÷ ' + partesTxt(o.lines.find(l => l.split)?.split) : '';
  const opts = [...o.infIds, ...ativos().map(x => x.id).filter(id => !o.infIds.includes(id))];
  return `<select class="inp" data-gx="${esc(o.k)}" style="${cur ? '' : 'border-color:var(--warn)'}">
    ${cur ? '' : `<option value="" selected>${o.nInf >= 2 ? '⚠ escolher…' : '— sem executor —'}</option>`}
    ${cur === '_cur' ? `<option value="_cur" selected>${esc(curTxt)}</option>` : ''}
    ${opts.map(id => `<option value="${id}" ${cur === id ? 'selected' : ''}>${esc(dentById(id)?.nome || '?')}${o.inf[id] ? ` (informou)` : ''}</option>`).join('')}
    <option value="_split" ${cur === '_split' ? 'selected' : ''}>${cur === '_split' ? '÷ ' + esc(partesTxt(d.partes)) : '÷ Dividir entre dentistas…'}</option></select>`;
}
function linhaSelect(o, l) {
  const cur = l.origem === 'split' ? '_cur' : l.executorId || '';
  const opts = [...o.infIds, ...ativos().map(x => x.id).filter(id => !o.infIds.includes(id))];
  return `<select class="inp" data-lx="${esc(l.id)}" data-k="${esc(o.k)}" style="${cur ? '' : 'border-color:var(--warn)'}">
    ${cur ? '' : `<option value="" selected>${o.nInf >= 2 ? '⚠ escolher…' : '— sem executor —'}</option>`}
    ${cur === '_cur' ? `<option value="_cur" selected>÷ ${esc(partesTxt(l.split))}</option>` : ''}
    ${opts.map(id => `<option value="${id}" ${cur === id ? 'selected' : ''}>${esc(dentById(id)?.nome || '?')}${o.inf[id] ? ' (informou)' : ''}</option>`).join('')}
    <option value="_split">÷ Dividir a guia toda…</option></select>`;
}
function valorSelect(o) {
  if (o.dec?.destino?.tipo === 'linhas' && !(Math.abs(o.dif) > tolV() && o.nInf)) return '<span class="muted" style="font-size:12px">sistema</span>';
  if (o.ne) return `<span class="muted" style="font-size:12px">informado</span>`;
  if (!o.nInf || (o.regra && !o.dec && Math.abs(o.dif) <= tolV())) return '<span class="muted">—</span>';
  const v = o.dec?.valor || (o.st === 'resolvido' && Math.abs(o.dif) > tolV() ? 'sistema' : '');
  const precisa = Math.abs(o.dif) > tolV();
  if (!precisa && !v) return '<span class="muted" style="font-size:12px">igual</span>';
  return `<select class="inp" data-gv="${esc(o.k)}" style="${v ? '' : 'border-color:var(--warn)'}"><option value="" ${v ? '' : 'selected'}>⚠ escolher</option><option value="informado" ${v === 'informado' ? 'selected' : ''}>Informado ${brl(o.maxInf)}</option><option value="sistema" ${v === 'sistema' ? 'selected' : ''}>Sistema ${brl(o.sis)}</option>${v === 'livre' ? `<option value="livre" selected>Valor livre ${brl(o.dec.livre)}</option>` : ''}<option value="_livre">✎ ${v === 'livre' ? 'Alterar valor livre…' : 'Outro valor…'}</option></select>`;
}
function renderPainel() {
  const all = buildLinhasConf(); S.linhasConf = all;
  const base = linhasFiltradas(all), P = S.painel;
  const cnt = k => base.filter(o => noFiltro(o, k)).length;
  $('#segPainel').innerHTML = RSEG.map(([k, t]) => `<button class="${P.f === k ? 'on' : ''}" data-pf="${k}">${t}<em>${n0(cnt(k))}</em></button>`).join('');
  $('#segPainel').querySelectorAll('button').forEach(b => b.onclick = () => { P.f = b.dataset.pf; P.page = 0; renderPainel(); });
  const ord = { dois: 0, valor: 1, nao_sistema: 2, nao_planilha: 3 };
  const list = base.filter(o => noFiltro(o, P.f))
    .sort((a, b) => ((ord[a.st] ?? 9) - (ord[b.st] ?? 9)) || Math.abs(b.dif) - Math.abs(a.dif) || ((a.data || 0) - (b.data || 0)));
  const PG = 50, pages = Math.max(1, Math.ceil(list.length / PG)); if (P.page >= pages) P.page = pages - 1;
  const sl = list.slice(P.page * PG, (P.page + 1) * PG);
  const infCell = o => (!o.nInf && o.viaAt) ? `<span class="muted" style="font-size:11px" title="Atendimento ${esc(o.lines[0]?.atendimento)}: informado ${brl(o.viaAt.inf)} nas guias ${esc(o.viaAt.guias.join(', '))}">pelo atendimento</span>` : !o.nInf ? '<span class="muted">—</span>' : o.infIds.map(id => `<div style="line-height:1.25;margin:2px 0" title="${esc(dentById(id)?.nome)}: ${esc((o.inf[id].procs || []).join('; '))}${o.inf[id].viaAt ? ' (informado pelo atendimento)' : ''}"><span style="white-space:nowrap">${brl(o.inf[id].valor)}</span><br><span class="muted" style="font-family:Manrope;font-size:11px;white-space:normal">${esc(dentById(id)?.nome || '?')}</span></div>`).join('');
  // a guia aparece linha a linha (um procedimento por linha), como na planilha da clínica;
  // informado, diferença, status e valor a pagar valem para o grupo da guia
  const naPag = new Set(sl.map(o => o.k));
  const blocos = [];
  sl.forEach(o => {
    if (o.regra && naPag.has('g:' + o.k.slice(2))) return;
    const irmao = !o.ne && !o.regra ? all.find(x => x.k === 'r:' + o.k.slice(2)) : null;
    blocos.push([o, ...(irmao ? [irmao] : [])]);
  });
  const statusCell = o => `<span class="tag ${RST[o.st][1]}" title="${o.nInf >= 2 ? `${o.nInf} dentistas informaram a guia na produção` : o.viaAt ? `Conferido pelo atendimento ${o.lines[0]?.atendimento}: informado ${brl(o.viaAt.inf)} = sistema ${brl(o.viaAt.sis)} (guias ${o.viaAt.guias.join(', ')})` : ''}">${RST[o.st][0]}${o.viaAt ? '*' : ''}</span>${o.dec || (o.trava && o.outrosInf?.length) ? ` <button class="btn ghost sm" data-gu="${esc(o.k)}" title="${o.dec ? 'Desfazer decisão' : 'Destravar: volta a ser conferida com todos que informaram'}" style="padding:2px 6px">↺</button>` : ''}${(() => { const sg = sugestaoHist(o); const t = o.inclRegra && !o.trava ? `valor informado inclui a consulta da mesma guia (${brl(o.inclRegra)})` : o.trava && o.outrosInf?.length ? `🔒 travada com ${dentById(o.trava.dentistaId)?.nome || ''} · ${o.outrosInf.map(id => dentById(id)?.nome || '?').join(', ')} também informou, não altera` : o.porRegra ? (o.lines.find(l => l.regraTxt)?.regraTxt || 'definida por regra') : o.st === 'sistema' ? `não está na planilha do dentista; pago a ${dentById(o.executores[0])?.nome || ''} (Resp. no sistema)` : o.st === 'nao_planilha' ? '⚠ escolha quem fez em Executor' : ''; return (sg || t) ? `<div class="muted" style="font-size:11px;line-height:1.3;margin-top:3px">${sg ? `<span style="color:var(--info)">↪ ${esc(sg.txt)}</span>` : esc(t)}</div>` : ''; })()}${o.st === 'resolvido' ? `<div class="muted" style="font-size:11px;line-height:1.3;margin-top:3px">${o.dec?.destino ? (o.dec.destino.tipo === 'split' ? 'dividida entre dentistas' : o.dec.destino.tipo === 'linhas' ? 'executor escolhido por procedimento' : 'executor escolhido') : 'executor associado'}${o.nInf && Math.abs(o.dif) > tolV() ? ` · paga ${o.dec?.valor === 'livre' ? `o valor livre ${brl(o.dec.livre)}` : `o valor ${o.dec?.valor === 'informado' ? 'informado' : 'do sistema'}`}` : ''}</div>` : ''}`;
  const difCell = o => `<td class="num" style="color:${!o.nInf || o.viaAt || Math.abs(o.dif) <= tolV() ? 'var(--muted)' : o.dif > 0 ? 'var(--bad)' : 'var(--info)'}" ROWSPAN>${o.viaAt ? `<span title="Bate pelo atendimento">≈ 0</span>` : o.nInf ? brl(o.dif) : '—'}</td>`;
  const html = blocos.map(bl => {
    const total = bl.reduce((a, o) => a + Math.max(1, o.lines.length), 0), o0 = bl[0];
    let first = true;
    return bl.map((o, gi) => { const ls = o.ne ? [null] : o.lines; return ls.map((l, li) => {
      const rs = ` rowspan="${ls.length}"`, cells = [];
      if (first) { first = false;
        cells.push(`<td class="two" rowspan="${total}"><span class="l mono" style="font-size:12px">${esc(o0.guia)}</span><small>${o0.data ? new Date(o0.data).toLocaleDateString('pt-BR').slice(0, 5) : ''}${o0.lines[0]?.atendimento ? ' · ' + esc(o0.lines[0].atendimento) : ''}${total > 1 ? ` · ${total} proc.` : ''}</small></td>`,
          `<td rowspan="${total}">${esc(o0.paciente || '—')}</td>`); }
      if (!l) cells.push('<td class="muted">—</td>', `<td>${esc(o.procs[0] || '—')}</td>`, `<td>${execSelect(o)}</td>`, '<td class="num"><span class="muted">—</span></td>');
      else cells.push(`<td class="${!l.dentistaSistema || GENERIC.test(l.dentistaSistema) ? 'muted' : ''}">${esc(l.dentistaSistema || '—')}</td>`, `<td>${esc(l.procedimento || '—')}</td>`, `<td>${linhaSelect(o, l)}</td>`, `<td class="num">${brl(l.valor)}</td>`);
      if (li === 0) cells.push(`<td class="num"${rs}>${o.regra && !o.nInf ? '<span class="muted">—</span>' : infCell(o)}</td>`, difCell(o).replace('ROWSPAN', rs), `<td${rs}>${statusCell(o)}</td>`, `<td${rs}>${valorSelect(o)}</td>`);
      return `<tr class="${li === 0 && gi > 0 ? 'sub' : ''} ${li > 0 ? 'cont' : ''}">${cells.join('')}</tr>`;
    }).join(''); }).join('');
  }).join('');
  const nLinhas = blocos.reduce((a, bl) => a + bl.reduce((x, o) => x + Math.max(1, o.lines.length), 0), 0);
  $('#tblPainel').innerHTML = `<colgroup><col style="width:7%"><col style="width:10%"><col style="width:10%"><col style="width:15%"><col style="width:13%"><col style="width:7%"><col style="width:11%"><col style="width:7%"><col style="width:9%"><col style="width:11%"></colgroup>
    <thead><tr><th>Guia</th><th>Paciente</th><th>Resp. no sistema</th><th>Procedimento</th><th>Executor</th><th class="num">Sistema</th><th class="num">Informado</th><th class="num">Dif.</th><th>Status</th><th>Valor a pagar</th></tr></thead>
    <tbody>${html || `<tr><td colspan="10" class="empty">${P.f === 'pend' ? '✓ Nenhuma pendência neste filtro.' : 'Nada neste filtro.'}</td></tr>`}</tbody>
    <tfoot><tr><td colspan="5">${n0(list.length)} guia(s) · ${n0(nLinhas)} procedimento(s) nesta página</td><td class="num">${brl(list.reduce((a, o) => a + o.sis, 0))}</td><td class="num">${brl(list.reduce((a, o) => a + (o.maxInf || 0), 0))}</td><td></td><td></td><td></td></tr></tfoot>`;
  $('#pagerPainel').innerHTML = `<span>${n0(list.length)} guia(s)</span><span class="sp"></span><button class="btn sm" ${P.page ? '' : 'disabled'} data-pp="-1">‹</button><span>pág. ${P.page + 1} de ${pages}</span><button class="btn sm" ${P.page < pages - 1 ? '' : 'disabled'} data-pp="1">›</button>`;
  $('#pagerPainel').querySelectorAll('[data-pp]').forEach(b => b.onclick = () => { P.page += +b.dataset.pp; renderPainel(); });
  // KPI de pendências a partir da tabela
  const pend = all.filter(ehPend);
  const kp = $('#kpiPend'); if (kp) { kp.classList.toggle('bad', pend.length > 0); kp.querySelector('b').textContent = n0(pend.length);
    kp.querySelector('small').textContent = `${n0(pend.filter(o => o.st === 'dois').length)} dois dentistas · ${n0(pend.filter(o => o.st === 'valor').length)} diverg. de valor · ${n0(pend.filter(o => o.st === 'nao_planilha' || o.st === 'nao_sistema').length)} não encontrados`; }
  bindConf($('#tblPainel'));
  renderAjuda(list);
  applyRO();
}
function bindConf(T) {
  const row = k => S.linhasConf.find(o => o.k === k);
  const setDec = (k, patch) => { const d = { ...(S.decGuia[k] || {}), ...patch }; if (!d.destino && !d.valor) delete S.decGuia[k]; else S.decGuia[k] = d; delete S.decGuiaAuto[k]; run(false); salvar(); };
  const split = async (o, valor) => {
    const cur = o.dec?.destino?.tipo === 'split' ? o.dec.destino.partes : o.nInf >= 2 ? o.infIds.map(id => ({ dentistaId: id, pct: +(100 / o.nInf).toFixed(2) })) : [{ dentistaId: o.infIds[0] || o.executores[0] || '', pct: 50 }, { dentistaId: '', pct: 50 }];
    const r = await abrirSplit({ titulo: `Dividir a guia ${o.guia}`, hint: `${o.paciente || ''} · ${o.procs.join('; ')}`, total: valor === 'informado' && o.maxInf != null ? o.maxInf : o.sis, partes: cur, podeRemover: false });
    if (!r) { renderPainel(); return; }
    o.lines.forEach(y => delete S.overrides[y.id]);
    setDec(o.k, { destino: { tipo: 'split', partes: r.partes }, valor: valor || o.dec?.valor || (Math.abs(o.dif) > tolV() ? undefined : 'sistema') });
  };
  T.querySelectorAll('[data-gx]').forEach(x => x.onchange = () => {
    const o = row(x.dataset.gx); if (x.value === '_cur') return;
    if (x.value === '_split') { split(o, o.dec?.valor); return; }
    if (o.lines.some(l => linhaPgto(l.id))) toast('Atenção: esta guia já foi enviada para pagamento.');
    setDec(o.k, { destino: { tipo: 'dentista', dentistaId: x.value }, valor: o.dec?.valor || (Math.abs(o.dif) > tolV() && o.nInf ? undefined : 'sistema') });
  });
  T.querySelectorAll('[data-lx]').forEach(x => x.onchange = () => {
    const o = row(x.dataset.k), l = o.lines.find(y => String(y.id) === x.dataset.lx), v = x.value;
    if (v === '_cur' || !l) return;
    if (v === '_split') { split(o, o.dec?.valor); return; }
    if (o.lines.some(y => linhaPgto(y.id))) toast('Atenção: esta guia já foi enviada para pagamento.');
    const outras = o.lines.filter(y => y !== l && !y.pend);
    if (!outras.length || outras.every(y => (S.overrides[y.id] ?? y.executorId) === v && y.origem !== 'split')) {
      o.lines.forEach(y => delete S.overrides[y.id]);
      setDec(o.k, { destino: { tipo: 'dentista', dentistaId: v }, valor: o.dec?.valor || (Math.abs(o.dif) > tolV() && o.nInf ? undefined : 'sistema') });
    } else {
      o.lines.forEach(y => { if (y !== l && S.overrides[y.id] === undefined) S.overrides[y.id] = y.origem === 'split' ? '' : (y.executorId || ''); });
      S.overrides[l.id] = v; delete S.overridesAuto?.[l.id];
      setDec(o.k, { destino: { tipo: 'linhas' }, valor: 'sistema' });
      toast('Executor definido só para este procedimento.');
    }
  });
  T.querySelectorAll('[data-gv]').forEach(x => x.onchange = async () => {
    const o = row(x.dataset.gv);
    if (x.value === '_livre') {
      const r = await dialog(`Valor a pagar da guia ${o.guia}`, `Sistema: ${brl(o.sis)} · Informado: ${brl(o.maxInf)}\nDigite o valor que deve entrar na comissão (ex.: 85,50).`, { input: true, placeholder: '0,00', okText: 'Usar este valor', required: true });
      if (r === null) { renderPainel(); return; }
      const n = Number(String(r).replace(/[^\d,.-]/g, '').replace(/\.(?=\d{3}(\D|$))/g, '').replace(',', '.'));
      if (!isFinite(n) || n < 0) { toast('Valor inválido.'); renderPainel(); return; }
      let destino = o.dec?.destino; if (!destino && o.nInf === 1) destino = { tipo: 'dentista', dentistaId: o.infIds[0] };
      if (!destino) { S.decGuia[o.k] = { ...(S.decGuia[o.k] || {}), valor: 'livre', livre: n }; toast('Agora escolha o executor (associar a um dentista ou dividir).'); renderPainel(); salvar(); return; }
      setDec(o.k, { valor: 'livre', livre: n, destino }); return;
    }
    const valor = x.value || undefined;
    let destino = o.dec?.destino;
    if (valor && !destino && o.nInf === 1) destino = { tipo: 'dentista', dentistaId: o.infIds[0] };
    if (valor && !destino) { S.decGuia[o.k] = { ...(S.decGuia[o.k] || {}), valor }; toast('Agora escolha o executor (associar a um dentista ou dividir).'); renderPainel(); salvar(); return; }
    setDec(o.k, { valor, destino });
  });
  T.querySelectorAll('[data-gu]').forEach(b => b.onclick = () => { const k = b.dataset.gu; if (S.decGuia[k]) { delete S.decGuia[k]; delete S.decGuiaAuto[k]; (row(k)?.lines || []).forEach(y => delete S.overrides[y.id]); toast('Decisão desfeita'); } else { delete S.trava[k]; S.travaOff = S.travaOff || {}; toast('Guia destravada: volta a ser conferida com todos que informaram'); } run(false); salvar(); });
  T.querySelectorAll('[data-ne]').forEach(sl => sl.onchange = () => {
    const id = sl.dataset.ne, x = S.result.naoEncontradas.find(y => y.id === id), cur = S.lancamentos[id] || {};
    if (!sl.value) delete S.lancamentos[id]; else if (sl.value === '_x') S.lancamentos[id] = { descartado: true }; else S.lancamentos[id] = { dentistaId: sl.value, valor: cur.valor ?? x.valor ?? 0 };
    run(false); salvar();
  });
}
/* ===== ações em massa ===== */
/* ===================== glosas ===================== */
const GSIT = { recusado: ['Recusado', 'st-nao_localizado'], sem_recurso: ['Não tem como recusar', 'st-nao_localizado'], pendencia: ['Com pendência (recurso)', 'st-dif'], outro: ['Outro', 'st-so_sistema'] };
const GACAO = { descontar: 'Descontar', aguardar: 'Aguardar recurso', nao: 'Não descontar' };
S.gloView = { f: 'todas', dent: '', q: '', page: 0 };
function montarGlosa(nome, sheets, arquivoId) {
  const a = Core.analyzeGlosaWorkbook(sheets);
  S.glosa = { nome, arquivoId, itens: a.itens, lotes: a.lotes, hist: {} };
}
async function buscarExecGlosa() {
  if (!S.glosa) return;
  const gs = [...new Set(S.glosa.itens.map(i => i.guia).filter(Boolean))], H = {};
  try {
    for (let i = 0; i < gs.length; i += 80) {
      const r = await sb.from('guias_index').select('competencia,guia,dentista_id,paciente,valor').eq('tipo', 'sistema').in('guia', gs.slice(i, i + 80)).order('competencia', { ascending: false });
      if (r.error) throw r.error;
      r.data.forEach(x => (H[x.guia] = H[x.guia] || []).push(x));
    }
  } catch (e) { console.warn('glosa índice', e); }
  S.glosa.hist = H;
  if (S.result) run(false); else renderGlosa();
}
function glosaInfo(it) {
  const dec = S.glosaDec[it.id] || {};
  let exec = null, fonte = '', paciente = '';
  const cur = S.result ? [...S.result.linhas, ...S.result.pendentes].find(l => l.guia === it.guia && l.executorId) : null;
  const hs = (S.glosa?.hist[it.guia] || []).filter(h => h.dentista_id);
  const regra = S.cad.regras.find(r => r.ativo && dentById(r.dentistaId)?.ativo && Core.norm(it.procedimento).includes(Core.norm(r.termo)));
  if (dec.dentistaId) { exec = dec.dentistaId === '_x' ? null : dec.dentistaId; fonte = 'escolhido por você'; }
  else if (regra) { exec = regra.dentistaId; fonte = `regra: ${regra.termo}`; }
  else if (/manutencao de aparelho/.test(Core.norm(it.procedimento)) && ortodontistas().length) { const os = ortodontistas().map(dentById); const d = os.length === 1 ? os[0] : Core.matchDentist(it.dentistaArq, os); if (d) { exec = d.id; fonte = 'regra: manutenção de aparelho (ortodontia)'; } }
  else if (regraValorAtual() && it.valor < regraValorAtual().limite) { exec = regraValorAtual().dentistaId; fonte = `regra: valor abaixo de ${brl(regraValorAtual().limite)}`; }
  else if (cur) { exec = cur.executorId; fonte = 'executor na conciliação deste mês'; paciente = cur.paciente; }
  else if (hs.length) { exec = hs[0].dentista_id; fonte = `executor em ${compLabel(String(hs[0].competencia).slice(0, 10))}`; paciente = hs[0].paciente; }
  else { const d = it.dentistaArq && !GENERIC.test(it.dentistaArq) ? Core.matchDentist(it.dentistaArq, ativos()) : null; if (d) { exec = d.id; fonte = 'dentista responsável no arquivo de glosas'; } }
  if (!paciente) paciente = (S.glosa?.hist[it.guia] || [])[0]?.paciente || '';
  const padrao = it.sit === 'recusado' || it.sit === 'sem_recurso' ? 'descontar' : 'aguardar';
  const acao = dec.acao || padrao;
  const d = dentById(exec), esp = d ? S.cad.especialidades.find(e => e.id === d.especialidadeId) : null;
  const forma = d?.forma || esp?.forma || 'percentual', pct = Number(d?.valor ?? esp?.valor ?? 0);
  const impacto = acao === 'descontar' && exec && forma === 'percentual' ? -it.valor * pct / 100 : 0;
  return { exec, fonte, paciente, acao, padrao, impacto, forma, pct };
}
function glosasParaMotor() {
  if (!S.glosa) return [];
  return S.glosa.itens.map(it => ({ it, g: glosaInfo(it) })).filter(x => x.g.acao === 'descontar' && x.g.exec).map(({ it, g }) => ({ id: it.id, dentistaId: g.exec, valor: it.valor, guia: it.guiaRaw, paciente: g.paciente, procedimento: it.procedimento }));
}
function renderGlosa() {
  const G = S.glosa, V = S.gloView;
  $('#glosaArq').innerHTML = G ? `<div class="row" style="margin-top:12px;gap:8px"><span class="chip ok">✓ ${esc(G.nome)}</span>${G.lotes.map(l => `<span class="chip">${esc(l.nome)}: ${n0(l.n)} guia(s) · ${brl(l.total)}</span>`).join('')}<span class="sp"></span><button class="btn sm ghost danger" id="gloRemover" ${S.ro ? 'disabled' : ''}>Remover arquivo</button></div>` : '';
  $('#glosaBody').classList.toggle('hide', !G);
  $('#glosaEmpty').classList.toggle('hide', !!S.conc && !S.conc.novo && !!G);
  $('#glosaEmpty').innerHTML = !S.conc || S.conc.novo ? '<b>Abra a competência primeiro</b>Na aba Conciliação, escolha o mês e suba a planilha do sistema. Depois volte aqui para subir as glosas.' : '<b>Nenhum arquivo de glosas neste mês</b>Suba o arquivo acima (.xlsx, .xls ou .csv). Ele precisa ter as colunas Número da Guia, Situação e Valor.';
  const rm = $('#gloRemover'); if (rm) rm.onclick = async () => {
    if (!await dialog('Remover arquivo de glosas?', 'As glosas saem deste mês e os descontos na comissão são desfeitos. O arquivo continua guardado no histórico.', { okText: 'Remover' })) return;
    try { await q(sb.from('conciliacao_arquivos').update({ ativo: false }).eq('id', G.arquivoId), 'Remover glosas'); S.glosa = null; S.glosaDec = {}; if (S.result) run(false); salvar(); renderGlosa(); toast('Arquivo de glosas removido'); } catch (e) { fail(e); }
  };
  if (!G) return;
  const all = G.itens.map(it => ({ it, g: glosaInfo(it) }));
  const soma = xs => xs.reduce((a, x) => a + x.it.valor, 0);
  const by = k => all.filter(x => x.it.sit === k);
  const desc = all.filter(x => x.g.acao === 'descontar' && x.g.exec), impacto = all.reduce((a, x) => a + x.g.impacto, 0);
  const semExec = all.filter(x => !x.g.exec);
  const k = (t, v, sub, cls = '') => `<div class="kpi ${cls}"><span>${t}</span><b>${v}</b><small>${sub}</small></div>`;
  $('#glosaKpis').innerHTML = k('Total glosado', brl(soma(all)), `${n0(all.length)} guia(s)`) + k('Recusado', brl(soma(by('recusado'))), `${n0(by('recusado').length)} guia(s) · perda definitiva`)
    + k('Não tem como recusar', brl(soma(by('sem_recurso'))), `${n0(by('sem_recurso').length)} guia(s) · perda definitiva`) + k('Com pendência', brl(soma(by('pendencia'))), `${n0(by('pendencia').length)} guia(s) · ainda dá para recorrer`)
    + k('Descontado na comissão', brl(impacto), `${n0(desc.length)} guia(s) · ${brl(soma(desc))} saem da base`, impacto ? 'bad' : '') + k('Sem executor', n0(semExec.length), semExec.length ? 'escolha o executor na linha' : 'todas identificadas', semExec.length ? 'bad' : '');
  $('#glosaAjuda').innerHTML = `<div class="aj-txt"><b>Como funciona:</b> o convênio não pagou essas guias. O sistema acha quem executou cada uma (pela conciliação deste mês, pelos meses anteriores ou pelo dentista do arquivo) e:
    <ul style="margin:6px 0 0 18px;padding:0"><li><b>Recusado</b> e <b>Não tem como recusar</b>: perda definitiva, então a glosa é <b>descontada da comissão</b> de quem executou neste mês.</li><li><b>Com pendência</b>: ainda dá para recorrer, então fica <b>aguardando</b>. Se o recurso for negado, mude a Ação para "Descontar".</li></ul>
    <p class="aj-obs">Você pode trocar o Executor e a Ação em qualquer linha. O desconto aparece na coluna Glosas da comissão (aba Resultado). Desconte cada glosa em um mês só.</p></div>${S.result ? '' : '<p class="aj-obs" style="color:var(--warn)">⚠ Faça a conciliação do mês para os descontos entrarem na comissão.</p>'}`;
  const segs = [['todas', 'Todas', all.length], ['recusado', 'Recusado', by('recusado').length], ['sem_recurso', 'Não tem como recusar', by('sem_recurso').length], ['pendencia', 'Com pendência', by('pendencia').length], ['descontar', 'Descontadas', desc.length], ['sem_exec', 'Sem executor', semExec.length]];
  $('#segGlosa').innerHTML = segs.map(([kk, t, c]) => `<button class="${V.f === kk ? 'on' : ''}" data-gf="${kk}">${t}<em>${n0(c)}</em></button>`).join('');
  $('#segGlosa').querySelectorAll('button').forEach(b => b.onclick = () => { V.f = b.dataset.gf; V.page = 0; renderGlosa(); });
  $('#gloDent').innerHTML = `<option value="">Todos os executores</option>` + ativos().map(d => `<option value="${d.id}">${esc(d.nome)}</option>`).join(''); $('#gloDent').value = V.dent;
  const qq = Core.norm(V.q);
  const list = all.filter(x => (V.f === 'todas' || (V.f === 'descontar' ? x.g.acao === 'descontar' && x.g.exec : V.f === 'sem_exec' ? !x.g.exec : x.it.sit === V.f)) && (!V.dent || x.g.exec === V.dent)
    && (!qq || Core.norm([x.it.guiaRaw, x.it.atend, x.g.paciente, x.it.procedimento, x.it.dentistaArq, x.it.motivo, x.it.lote].join(' ')).includes(qq)));
  S.gloList = list;
  const PG = 50, pages = Math.max(1, Math.ceil(list.length / PG)); if (V.page >= pages) V.page = pages - 1;
  const sl = list.slice(V.page * PG, (V.page + 1) * PG);
  $('#tblGlosa').innerHTML = `<colgroup><col style="width:9%"><col style="width:10%"><col style="width:12%"><col style="width:10%"><col style="width:14%"><col style="width:10%"><col style="width:12%"><col style="width:7%"><col style="width:6%"><col style="width:10%"></colgroup>
    <thead><tr><th>Guia</th><th>Paciente</th><th>Procedimento</th><th>Dentista no arquivo</th><th>Executor</th><th>Situação</th><th>Motivo</th><th class="num">Valor</th><th class="num" title="Quanto sai da comissão do executor">Comissão</th><th>Ação</th></tr></thead>
    <tbody>${sl.length ? sl.map(({ it, g }) => `<tr>
      <td class="two"><span class="l mono" style="font-size:12px">${esc(it.guiaRaw)}</span><small>${it.data ? new Date(it.data).toLocaleDateString('pt-BR', { timeZone: 'UTC' }).slice(0, 5) : ''}${it.atend ? ' · ' + esc(it.atend) : ''} · ${esc(it.lote.replace(/^glosas? de /i, ''))}</small></td>
      <td>${esc(g.paciente || '—')}</td><td>${esc(it.procedimento || '—')}${it.convenio ? `<div class="muted" style="font-size:11px">${esc(it.convenio)}</div>` : ''}</td>
      <td class="${!it.dentistaArq || GENERIC.test(it.dentistaArq) ? 'muted' : ''}">${esc(it.dentistaArq || '—')}</td>
      <td><select class="inp" data-gle="${esc(it.id)}" style="${g.exec ? '' : 'border-color:var(--warn)'}"><option value="_x" ${g.exec ? '' : 'selected'}>${g.exec ? '— sem executor —' : '⚠ escolher…'}</option>${ativos().map(d => `<option value="${d.id}" ${d.id === g.exec ? 'selected' : ''}>${esc(d.nome)}</option>`).join('')}</select>${g.exec ? `<div class="muted" style="font-size:11px;margin-top:3px">${esc(g.fonte)}</div>` : ''}</td>
      <td><span class="tag ${GSIT[it.sit][1]}">${esc(it.situacao || GSIT[it.sit][0])}</span></td>
      <td style="font-size:12px">${esc(it.motivo || '—')}</td>
      <td class="num">${brl(it.valor)}</td><td class="num" style="color:${g.impacto ? 'var(--bad)' : 'var(--muted)'}" title="${g.exec && g.forma !== 'percentual' ? 'Executor não ganha por %: a glosa não muda a comissão' : g.exec ? g.pct + '% do valor' : ''}">${g.impacto ? brl(g.impacto) : '—'}</td>
      <td><select class="inp" data-gla="${esc(it.id)}">${Object.entries(GACAO).map(([kk, t]) => `<option value="${kk}" ${g.acao === kk ? 'selected' : ''}>${t}</option>`).join('')}</select></td></tr>`).join('') : '<tr><td colspan="10" class="empty">Nada neste filtro.</td></tr>'}</tbody>
    <tfoot><tr><td colspan="7">${n0(list.length)} guia(s)</td><td class="num">${brl(list.reduce((a, x) => a + x.it.valor, 0))}</td><td class="num">${brl(list.reduce((a, x) => a + x.g.impacto, 0))}</td><td></td></tr></tfoot>`;
  $('#pagerGlosa').innerHTML = `<span>${n0(list.length)} guia(s)</span><span class="sp"></span><button class="btn sm" ${V.page ? '' : 'disabled'} data-gp="-1">‹</button><span>pág. ${V.page + 1} de ${pages}</span><button class="btn sm" ${V.page < pages - 1 ? '' : 'disabled'} data-gp="1">›</button>`;
  $('#pagerGlosa').querySelectorAll('[data-gp]').forEach(b => b.onclick = () => { V.page += +b.dataset.gp; renderGlosa(); });
  const setDec = (id, patch) => { S.glosaDec[id] = { ...(S.glosaDec[id] || {}), ...patch }; if (S.result) run(false); else renderGlosa(); salvar(); };
  $('#tblGlosa').querySelectorAll('[data-gle]').forEach(x => x.onchange = () => setDec(x.dataset.gle, { dentistaId: x.value }));
  $('#tblGlosa').querySelectorAll('[data-gla]').forEach(x => x.onchange = () => setDec(x.dataset.gla, { acao: x.value }));
  if (S.ro) document.querySelectorAll('#tab-glosa select:not(#gloDent), #tab-glosa input[type=file], #gloRemover').forEach(el => el.disabled = true);
}
$('#gloDent').onchange = e => { S.gloView.dent = e.target.value; S.gloView.page = 0; renderGlosa(); };
let gloT = null; $('#gloBusca').oninput = e => { clearTimeout(gloT); gloT = setTimeout(() => { S.gloView.q = e.target.value; S.gloView.page = 0; renderGlosa(); }, 250); };
$('#gloExport').onclick = () => {
  const L = S.gloList || []; const wb = XLSX.utils.book_new();
  abaXlsx(wb, L.map(({ it, g }) => ({ Lote: it.lote, Guia: it.guiaRaw, Atendimento: it.atend, 'Data de atendimento': it.data ? new Date(it.data).toLocaleDateString('pt-BR', { timeZone: 'UTC' }) : '', Paciente: g.paciente, Procedimento: it.procedimento, Convênio: it.convenio, 'Dentista no arquivo': it.dentistaArq, Executor: dentById(g.exec)?.nome || '', 'Executor identificado por': g.exec ? g.fonte : '', Situação: it.situacao, Motivo: it.motivo, Valor: +it.valor.toFixed(2), Ação: GACAO[g.acao], 'Impacto na comissão': +g.impacto.toFixed(2) })), 'Glosas');
  XLSX.writeFile(wb, `Glosas_${nomeArq(compLabel(S.conc.competencia))}.xlsx`);
};
setupDrop($('#dropGlosa'), $('#fileGlosa'), async files => {
  const f = files[0]; if (!f) return;
  if (!S.conc || S.conc.novo && !S.sys) { toast('Abra a competência e suba a planilha do sistema primeiro.'); return; }
  try {
    const sheets = await parseBook(await f.arrayBuffer());
    const a = Core.analyzeGlosaWorkbook(sheets);
    if (!a.itens.length) { await dialog('Não achei glosas nesse arquivo', 'O arquivo precisa ter uma aba com as colunas Número da Guia, Situação e Valor (como "Glosas de Agosto").', { okText: 'Entendi' }); return; }
    const antigo = S.glosa?.arquivoId;
    const arq = await enviarArquivo(f, 'glosa');
    if (antigo) await q(sb.from('conciliacao_arquivos').update({ ativo: false }).eq('id', antigo), 'Arquivo anterior');
    montarGlosa(f.name, sheets, arq.id); S.glosaDec = {};
    salvar(); toast(`${n0(a.itens.length)} glosa(s) carregadas`);
    await buscarExecGlosa(); renderGlosa();
  } catch (e) { fail(e); }
});

/* ===================== índice de guias + busca no histórico ===================== */
const ymd = d => { if (!d) return null; const x = d instanceof Date ? d : new Date(d); if (isNaN(x)) return null; return `${x.getFullYear()}-${String(x.getMonth() + 1).padStart(2, '0')}-${String(x.getDate()).padStart(2, '0')}`; };
const r2 = v => v == null || isNaN(+v) ? null : Math.round(+v * 100) / 100;
async function gravarIndice() {
  if (!S.conc?.id || S.conc.novo || !S.sys || !S.result) return;
  const cid = S.conc.id, comp = S.conc.competencia, rows = [];
  [...S.result.linhas, ...S.result.pendentes.filter(l => l.pend)].forEach(l => rows.push({ conciliacao_id: cid, competencia: comp, tipo: 'sistema', guia: l.guia || null, atendimento: l.atendimento || null, dentista_id: l.executorId || null, dentista_nome: l.dentistaSistema || null, paciente: l.paciente || null, procedimento: l.procedimento || null, valor: r2(l.valor), data: ymd(l.data), situacao: l.situacao || null }));
  S.denFiles.filter(f => f.dentistaId).forEach(f => (f.itens || []).forEach(it => rows.push({ conciliacao_id: cid, competencia: comp, tipo: 'informado', guia: it.guia || null, atendimento: it.atend || null, dentista_id: f.dentistaId, dentista_nome: dentById(f.dentistaId)?.nome || null, paciente: it.paciente || null, procedimento: it.procedimento || null, valor: r2(it.valor), data: ymd(it.data), situacao: null })));
  const del = await sb.from('guias_index').delete().eq('conciliacao_id', cid); if (del.error) throw del.error;
  for (let i = 0; i < rows.length; i += 500) { const r = await sb.from('guias_index').insert(rows.slice(i, i + 500)); if (r.error) throw r.error; }
}
async function garantirIndice() {
  if (!S.conc?.id || S.conc.novo || !S.result) return;
  const r = await sb.from('guias_index').select('id', { count: 'exact', head: true }).eq('conciliacao_id', S.conc.id);
  if (r.error) throw r.error;
  if (!r.count) await gravarIndice();
}
async function carregarHistorico() {
  const H = { sis: {}, sisAt: {}, inf: {}, ok: false }; S.hist = H;
  if (!S.result) return;
  const info = $('#histInfo');
  try {
    const cid = S.conc?.id || '00000000-0000-0000-0000-000000000000';
    const ne = S.result.naoEncontradas;
    const gNE = [...new Set(ne.map(x => x.guiaN).filter(Boolean))], aNE = [...new Set(ne.map(x => x.atend).filter(Boolean))];
    const gNP = [...new Set((S.linhasConf || buildLinhasConf()).filter(o => o.st === 'nao_planilha' || o.st === 'sistema').map(o => o.lines[0]?.guia).filter(Boolean))];
    const busca = async (tipo, col, vals, alvo) => {
      for (let i = 0; i < vals.length; i += 80) {
        const r = await sb.from('guias_index').select('competencia,guia,atendimento,dentista_id,dentista_nome,valor').eq('tipo', tipo).in(col, vals.slice(i, i + 80)).neq('conciliacao_id', cid).order('competencia', { ascending: false });
        if (r.error) throw r.error;
        r.data.forEach(x => { const k = x[col]; (alvo[k] = alvo[k] || []).push(x); });
      }
    };
    await busca('sistema', 'guia', gNE, H.sis); await busca('sistema', 'atendimento', aNE, H.sisAt); await busca('informado', 'guia', gNP, H.inf);
    H.ok = true;
    const n = Object.keys(H.sis).length + Object.keys(H.sisAt).length + Object.keys(H.inf).length;
    if (info) info.textContent = `🔎 Busca nos outros meses: ${n0(n)} guia(s) encontradas`;
  } catch (e) { if (info) info.textContent = '⚠ Busca nos outros meses indisponível (rode o SQL da atualização)'; console.warn(e); }
  if (S.result) renderPainel();
}
async function atualizarHistorico(regravar) {
  try { if (regravar) await gravarIndice(); else await garantirIndice(); } catch (e) { console.warn('índice', e); }
  await carregarHistorico();
}

/* ===================== o que fazer (ações em lote explicadas) ===================== */
S.undoLote = []; S.hist = S.hist || { sis: {}, sisAt: {}, inf: {}, ok: false };
const compTxt = c => c ? compLabel(String(c).slice(0, 10)) : '';
function sugestaoHist(o) {
  if (o.st === 'nao_sistema') {
    const x = o.ne, hs = (S.hist.sis[x.guiaN] || []).concat(x.atend ? S.hist.sisAt[x.atend] || [] : []);
    if (hs.length) return { tipo: 'outro_mes', txt: `Está na planilha da clínica de ${compTxt(hs[0].competencia)}`, comp: hs[0].competencia };
    return S.hist.ok ? { tipo: 'nenhum', txt: 'Não aparece em nenhum outro mês carregado' } : null;
  }
  if (o.st === 'nao_planilha' || o.st === 'sistema') {
    const hs = (S.hist.inf[o.lines[0]?.guia] || []).filter(h => dentById(h.dentista_id)?.ativo);
    if (hs.length) return { tipo: 'informado_outro_mes', txt: `Informada por ${dentById(hs[0].dentista_id).nome} na produção de ${compTxt(hs[0].competencia)}`, dentistaId: hs[0].dentista_id };
    return null;
  }
  return null;
}
function respCadastrado(o) { const r = o.resp.filter(x => !GENERIC.test(x)); return r.map(x => Core.matchDentist(x, ativos())).find(Boolean) || null; }
function lote(titulo, texto, okText, aplicar) {
  return async () => {
    if (S.ro) return;
    if (!await dialog(titulo, texto, { okText })) return;
    S.undoLote.push(JSON.stringify({ decGuia: S.decGuia, decGuiaAuto: S.decGuiaAuto, lancamentos: S.lancamentos }));
    const n = aplicar();
    run(false); salvar(); toast(`${n0(n)} guia(s) resolvidas. Se precisar, use "Desfazer última ação".`);
  };
}
function renderAjuda(list) {
  const el = $('#painelAjuda'); if (!el) return;
  const P = S.painel, all = linhasFiltradas(S.linhasConf || []), pend = all.filter(ehPend);
  const filtro = S.gf.dent || S.gf.q ? '<p class="aj-obs">As ações valem só para as guias do filtro atual (dentista/busca no topo da tela).</p>' : '';
  const btn = (id, txt, n, pri) => `<button class="btn sm ${pri ? 'pri' : ''}" id="${id}" ${!n || S.ro ? 'disabled' : ''}>${txt} <b>(${n0(n)})</b></button>`;
  const undo = S.undoLote.length ? `<button class="btn sm ghost" id="ajUndo">↺ Desfazer última ação em lote</button>` : '';
  const c = k => pend.filter(o => o.st === k).length;
  let h = '';
  if (P.f === 'pend') {
    const nNao = pend.filter(o => o.st === 'nao_planilha' || o.st === 'nao_sistema').length;
    h = pend.length ? `<b>${n0(pend.length)} guia(s) precisam da sua decisão.</b> Clique em um tipo para ver o que fazer:
      <div class="aj-tipos">${c('dois') ? `<a href="#" data-aj="dois">⚠ Dois dentistas informaram <b>${n0(c('dois'))}</b></a>` : ''}${c('valor') ? `<a href="#" data-aj="valor">≠ Divergência de valor <b>${n0(c('valor'))}</b></a>` : ''}${nNao ? `<a href="#" data-aj="nao">Não encontrado <b>${n0(nNao)}</b></a>` : ''}</div>`
      : '<b>✓ Nenhuma pendência.</b> Todas as guias bateram ou já foram decididas. Confira a comissão e feche o mês.';
  } else if (P.f === 'dois') {
    h = `<b>Dois dentistas informaram a mesma guia.</b> Só você sabe quem fez, então a decisão é linha a linha:
      <ol><li>Na coluna <b>Executor</b>, escolha o dentista que atendeu.</li><li>Se os dois atenderam, escolha <b>÷ Dividir entre dentistas</b> e informe a parte de cada um.</li><li>Se o valor for diferente do sistema, escolha também o <b>Valor a pagar</b>.</li></ol>`;
  } else if (P.f === 'valor') {
    const vs = all.filter(o => o.st === 'valor');
    h = `<b>O valor que o dentista informou é diferente do valor do sistema.</b> Escolha qual valor vale para a comissão. Pode ser linha a linha (coluna <b>Valor a pagar</b>) ou todas de uma vez:
      <div class="aj-acoes">${btn('ajValSis', 'Pagar o valor do sistema em todas', vs.length, true)}${btn('ajValInf', 'Pagar o valor que o dentista informou em todas', vs.length)}</div>${filtro}`;
  } else if (P.f === 'nao') {
    const np = all.filter(o => o.st === 'nao_planilha' && o.semExec), ns = all.filter(o => o.st === 'nao_sistema');
    const npHist = np.filter(o => sugestaoHist(o)?.dentistaId), npResp = np.filter(o => !sugestaoHist(o)?.dentistaId && respCadastrado(o));
    const nsOutro = ns.filter(o => sugestaoHist(o)?.tipo === 'outro_mes'), nsResto = ns.filter(o => sugestaoHist(o)?.tipo !== 'outro_mes');
    const semSug = np.length - npHist.length - npResp.length;
    h = `<div class="aj-grid"><div><b>Está na planilha da clínica, mas nenhum dentista informou</b> <span class="muted">(${n0(np.length)} sem executor)</span>
        <p>O sistema procurou essas guias nas produções dos outros meses.</p>
        <div class="aj-acoes">${btn('ajNpHist', 'Dar para quem informou em outro mês', npHist.length, true)}${btn('ajNpResp', 'Dar para o Resp. no sistema', npResp.length)}</div>
        ${semSug ? `<p class="aj-obs">${n0(semSug)} guia(s) têm responsável genérico (ex.: Clínico Geral) e não foram achadas em outro mês: escolha o <b>Executor</b> na linha.</p>` : ''}</div>
      <div><b>O dentista informou, mas a guia não está na planilha da clínica deste mês</b> <span class="muted">(${n0(ns.length)})</span>
        <p>O sistema procurou essas guias nas planilhas da clínica dos outros meses.</p>
        <div class="aj-acoes">${btn('ajNsOutro', 'Não considerar as que já estão em outro mês', nsOutro.length, true)}${btn('ajNsPagar', 'Pagar a quem informou as demais', nsResto.length)}${btn('ajNsNada', 'Não considerar todas', ns.length)}</div>
        <p class="aj-obs">Ou decida na linha, na coluna <b>Executor</b> (escolha o dentista ou "Não considerar").</p></div></div>${filtro}`;
    S._aj = { npHist, npResp, nsOutro, nsResto, ns };
  } else if (P.f === 'match') {
    h = '<b>Guias que bateram:</b> um dentista informou e o valor confere com o sistema (Match* = confere somando as guias do mesmo atendimento). Também entram aqui as guias definidas por regra (ex.: Consulta → CLINICA) e as <b>pagas pelo sistema</b>: o dentista não informou, mas a clínica lançou com ele como responsável, então ele recebe. Nada a fazer.';
  } else if (P.f === 'resolvido') {
    h = '<b>Guias que você já decidiu.</b> Embaixo do status aparece o que foi decidido. Para mudar uma, clique no ↺ ao lado do status.';
  } else {
    h = 'Todas as guias do mês. Use os filtros acima para ver cada tipo e o que fazer.';
  }
  el.innerHTML = `<div class="aj-txt">${h}</div>${undo ? `<div class="aj-acoes">${undo}</div>` : ''}`;
  el.querySelectorAll('[data-aj]').forEach(a => a.onclick = e => { e.preventDefault(); P.f = a.dataset.aj; P.page = 0; renderPainel(); });
  const on = (id, fn) => { const b = $('#' + id); if (b) b.onclick = fn; };
  const vs = all.filter(o => o.st === 'valor');
  const setV = valor => () => { vs.forEach(o => { S.decGuia[o.k] = { valor, destino: { tipo: 'dentista', dentistaId: o.infIds[0] } }; }); return vs.length; };
  on('ajValSis', lote('Pagar o valor do sistema?', `As ${n0(vs.length)} guia(s) com divergência de valor vão para o dentista que informou, com o valor que a clínica faturou.`, 'Pagar valor do sistema', setV('sistema')));
  on('ajValInf', lote('Pagar o valor informado?', `As ${n0(vs.length)} guia(s) com divergência de valor vão para o dentista que informou, com o valor que ele informou.`, 'Pagar valor informado', setV('informado')));
  const A = S._aj || {};
  on('ajNpHist', lote('Dar para quem informou em outro mês?', `${n0(A.npHist?.length)} guia(s) da clínica foram informadas por um dentista na produção de outro mês. Elas vão para esse dentista, com o valor do sistema.`, 'Aplicar', () => { A.npHist.forEach(o => { S.decGuia[o.k] = { valor: 'sistema', destino: { tipo: 'dentista', dentistaId: sugestaoHist(o).dentistaId } }; S.decGuiaAuto[o.k] = true; }); return A.npHist.length; }));
  on('ajNpResp', lote('Dar para o Resp. no sistema?', `${n0(A.npResp?.length)} guia(s) vão para o dentista que a clínica lançou como responsável, com o valor do sistema. Consultas continuam com a CLINICA.`, 'Aplicar', () => { A.npResp.forEach(o => { S.decGuia[o.k] = { valor: 'sistema', destino: { tipo: 'dentista', dentistaId: respCadastrado(o).id } }; S.decGuiaAuto[o.k] = true; }); return A.npResp.length; }));
  on('ajNsOutro', lote('Não considerar neste mês?', `${n0(A.nsOutro?.length)} lançamento(s) informados pelo dentista já estão na planilha da clínica de outro mês. Eles ficam fora deste mês (são pagos no mês em que a clínica lançou).`, 'Não considerar', () => { A.nsOutro.forEach(o => { S.lancamentos[o.ne.id] = { descartado: true, motivo: 'em outra competência' }; }); return A.nsOutro.length; }));
  on('ajNsPagar', lote('Pagar a quem informou?', `${n0(A.nsResto?.length)} lançamento(s) não estão na planilha da clínica de nenhum mês carregado. Eles entram na comissão de quem informou, com o valor informado. Confira antes: a clínica pode não ter faturado essas guias.`, 'Pagar a quem informou', () => { A.nsResto.forEach(o => { S.lancamentos[o.ne.id] = { dentistaId: o.ne.informanteId, valor: o.ne.valor ?? 0 }; }); return A.nsResto.length; }));
  on('ajNsNada', lote('Não considerar nenhuma?', `Os ${n0(A.ns?.length)} lançamento(s) informados pelos dentistas que não estão na planilha da clínica deste mês ficam fora da comissão. Dá para mudar depois, linha a linha, ou com "Desfazer última ação em lote".`, 'Não considerar todas', () => { A.ns.forEach(o => { S.lancamentos[o.ne.id] = { descartado: true }; }); return A.ns.length; }));
  on('ajUndo', () => { const u = S.undoLote.pop(); if (!u) return; const o = JSON.parse(u); S.decGuia = o.decGuia; S.decGuiaAuto = o.decGuiaAuto; S.lancamentos = o.lancamentos; run(false); salvar(); toast('Última ação em lote desfeita'); });
}

/* ===================== divisão entre dentistas ===================== */
const partesTxt = partes => (partes || []).filter(p => p.dentistaId).map(p => `${dentById(p.dentistaId)?.nome || '?'} ${String(Math.round(p.pct * 100) / 100).replace('.', ',')}%`).join(' · ');
function abrirSplit({ titulo, hint, total, totalInf = null, base = 'sistema', partes, podeRemover }) {
  return new Promise(res => {
    let P = partes.map(p => ({ dentistaId: p.dentistaId || '', pct: +p.pct || 0 }));
    let B = base;
    const totalAtual = () => (B === 'informado' && totalInf != null ? totalInf : total);
    $('#spTitle').textContent = titulo; $('#spHint').textContent = hint || ''; $('#spMsg').textContent = '';
    $('#spBase').classList.toggle('hide', totalInf == null);
    $('#spRemover').classList.toggle('hide', !podeRemover);
    const draw = () => {
      if (totalInf != null) {
        $('#spBaseSeg').innerHTML = [['sistema', `Sistema ${brl(total)}`], ['informado', `Informado ${brl(totalInf)}`]].map(([k, t]) => `<button class="${B === k ? 'on' : ''}" data-b="${k}">${t}</button>`).join('');
        $('#spBaseSeg').querySelectorAll('button').forEach(b => b.onclick = () => { B = b.dataset.b; draw(); });
      }
      $('#spTbl').innerHTML = `<colgroup><col style="width:52%"><col style="width:18%"><col style="width:22%"><col style="width:8%"></colgroup>
        <thead><tr><th>Dentista</th><th class="num">%</th><th class="num">Valor</th><th></th></tr></thead>
        <tbody>${P.map((p, i) => `<tr><td><select class="inp" data-spd="${i}">${dentOpts(p.dentistaId)}</select></td>
          <td><input class="inp num" type="number" min="0" max="100" step="0.01" data-spp="${i}" value="${p.pct}" style="text-align:right"></td>
          <td class="num">${brl(totalAtual() * p.pct / 100)}</td>
          <td style="text-align:right">${P.length > 2 ? `<button class="btn ghost sm danger" data-spx="${i}">✕</button>` : ''}</td></tr>`).join('')}</tbody>`;
      const soma = P.reduce((a, p) => a + (+p.pct || 0), 0);
      $('#spSoma').innerHTML = `Total: <b style="color:${Math.abs(soma - 100) < 0.01 ? 'var(--ok)' : 'var(--bad)'}">${String(Math.round(soma * 100) / 100).replace('.', ',')}%</b> · ${brl(totalAtual() * soma / 100)} de ${brl(totalAtual())}`;
      $('#spTbl').querySelectorAll('[data-spd]').forEach(x => x.onchange = () => { P[+x.dataset.spd].dentistaId = x.value; });
      $('#spTbl').querySelectorAll('[data-spp]').forEach(x => x.onchange = () => { P[+x.dataset.spp].pct = Math.max(0, Math.min(100, +x.value || 0)); draw(); });
      $('#spTbl').querySelectorAll('[data-spx]').forEach(x => x.onclick = () => { P.splice(+x.dataset.spx, 1); draw(); });
    };
    $('#spAdd').onclick = () => { P.push({ dentistaId: '', pct: 0 }); draw(); };
    $('#spIgual').onclick = () => { const n = P.length; P.forEach((p, i) => p.pct = i < n - 1 ? Math.floor(10000 / n) / 100 : Math.round((100 - Math.floor(10000 / n) / 100 * (n - 1)) * 100) / 100); draw(); };
    const fim = v => { $('#splitModal').classList.remove('on'); res(v); };
    $('#spCancel').onclick = () => fim(null);
    $('#spRemover').onclick = () => fim({ remover: true });
    $('#spOk').onclick = () => {
      const ps = P.filter(p => p.dentistaId && p.pct > 0);
      const soma = ps.reduce((a, p) => a + p.pct, 0);
      const ids = ps.map(p => p.dentistaId);
      if (ps.length < 2) { $('#spMsg').textContent = 'Escolha pelo menos dois dentistas com percentual.'; return; }
      if (new Set(ids).size !== ids.length) { $('#spMsg').textContent = 'O mesmo dentista aparece duas vezes.'; return; }
      if (Math.abs(soma - 100) > 0.01) { $('#spMsg').textContent = `Os percentuais somam ${String(Math.round(soma * 100) / 100).replace('.', ',')}%; precisam fechar 100%.`; return; }
      fim({ partes: ps, base: B });
    };
    draw(); $('#splitModal').classList.add('on');
  });
}

/* ===================== guias pendentes ===================== */
$('#pFDent').onchange = e => { const v = e.target.value; setFiltroGlobal(v === '_' ? '_none' : v, S.gf.q); };
$('#pFBusca').oninput = e => { S.pendView.q = e.target.value; S.pendView.page = 0; renderPend(); };
const execTxt = l => l.origem === 'split' ? '÷ ' + partesTxt(l.split) : (dentById(l.executorId)?.nome || '— sem executor —');
function renderPend() {
  const R = S.result;
  $('#pendEmpty').classList.toggle('hide', !!R); $('#pendBody').classList.toggle('hide', !R);
  const cnt = $('#cntPend');
  if (!R) { cnt.style.display = 'none'; return; }
  const TODAS = R.pendentes, P = TODAS.filter(l => l.pend && !transf(l)), A = TODAS.filter(l => l.aprovado || transf(l));
  cnt.textContent = P.length; cnt.style.display = P.length ? '' : 'none';
  const nTr = TODAS.filter(l => transf(l)).length, PP = S.pendPagas || [];
  $('#pendChips').innerHTML = `<span class="chip miss">🔒 Em aberto: ${n0(P.length)} · <b>${brl(P.reduce((a, l) => a + (+l.valor || 0), 0))}</b> · fora do movimento</span>
    <span class="chip ok">✓ Pagamento aprovado: ${n0(A.length - nTr)} · <b>${brl(R.tot.aprovadasValor)}</b> · entram na comissão deste mês</span>${nTr ? `<span class="chip">↪ Aprovadas para outro mês: ${n0(nTr)}</span>` : ''}${S.pendPagasOk === false ? '<span class="chip miss">⚠ Rode o SQL da atualização 2026.12.17 para pagar pendências em outro mês</span>' : ''}`;
  $('#pendRecebidas').classList.toggle('hide', !PP.length);
  if (PP.length) $('#pendRecebidas').innerHTML = `<div class="row" style="margin-bottom:8px"><h3 style="margin:0">Pendências de outros meses pagas nesta competência</h3><span class="sp"></span><span class="muted" style="font-size:12px">${n0(PP.length)} guia(s) · ${brl(PP.reduce((a, p) => a + (+p.valor || 0), 0))} · já entram na comissão</span></div>
    <table class="t"><colgroup><col style="width:12%"><col style="width:11%"><col style="width:16%"><col style="width:20%"><col style="width:16%"><col style="width:10%"><col style="width:15%"></colgroup>
    <thead><tr><th>Mês de origem</th><th>Guia</th><th>Paciente</th><th>Procedimento</th><th>Executor</th><th class="num">Valor</th><th style="text-align:right">Aprovado</th></tr></thead>
    <tbody>${PP.map(p => `<tr><td>${compLabel(p.origem_competencia)}</td><td class="mono" style="font-size:12px">${esc(p.guia || '—')}</td><td>${esc(p.paciente || '—')}</td><td>${esc(p.procedimento || '—')}<div class="muted" style="font-size:11px">${esc(p.motivo || '')}</div></td><td>${esc(dentById(p.dentista_id)?.nome || '—')}</td><td class="num">${brl(p.valor)}</td>
      <td style="text-align:right"><div class="row" style="gap:6px;justify-content:flex-end;flex-wrap:nowrap"><div class="muted" style="font-size:11px;line-height:1.2">${dtf(p.criado_em)}<br>${esc(p.criado_por || '')}</div>${S.ro ? '' : `<button class="btn ghost sm" data-ppdel="${p.id}" title="Desfazer">↺</button>`}</div></td></tr>`).join('')}</tbody></table>`;
  $('#pendRecebidas').querySelectorAll('[data-ppdel]').forEach(b => b.onclick = () => { const x = PP.find(p => p.id === b.dataset.ppdel); if (x) desfazerTransf(x); });
  // por executor / por motivo (somente em aberto)
  const byE = {};
  P.forEach(l => {
    if (l.origem === 'split') (l.split || []).forEach(p => { const k = p.dentistaId; const o = byE[k] || (byE[k] = { nome: dentById(k)?.nome || '?', n: 0, v: 0 }); o.n++; o.v += l.valor * p.pct / 100; });
    else { const k = l.executorId || '_'; const o = byE[k] || (byE[k] = { nome: dentById(l.executorId)?.nome || '— sem executor —', n: 0, v: 0 }); o.n++; o.v += l.valor; }
  });
  const eRows = Object.entries(byE).sort((a, b) => b[1].v - a[1].v);
  $('#tblPendDent').innerHTML = `<colgroup><col style="width:52%"><col style="width:18%"><col style="width:30%"></colgroup><thead><tr><th>Executor (em aberto)</th><th class="num">Linhas</th><th class="num">Valor</th></tr></thead>
    <tbody>${eRows.map(([k, o]) => `<tr style="cursor:pointer" data-pe="${k}"><td>${k === '_' ? '<span class="muted">— sem executor —</span>' : '<b>' + esc(o.nome) + '</b>'}</td><td class="num">${n0(o.n)}</td><td class="num">${brl(o.v)}</td></tr>`).join('') || '<tr><td colspan="3" class="empty">Nenhuma guia pendente em aberto 🎉</td></tr>'}</tbody>`;
  $('#tblPendDent').querySelectorAll('[data-pe]').forEach(tr => tr.onclick = () => setFiltroGlobal(tr.dataset.pe === '_' ? '_none' : tr.dataset.pe, S.gf.q));
  const byM = {};
  P.forEach(l => { const txt = (l.obs || '').replace(/[.\s]+$/, ''); const k = Core.norm(txt) || '_'; const o = byM[k] || (byM[k] = { nome: txt || '(sem motivo informado)', n: 0, v: 0 }); o.n++; o.v += l.valor; });
  const mRows = Object.entries(byM).map(([k, o]) => [o.nome, o]).sort((a, b) => b[1].n - a[1].n);
  $('#tblPendMot').innerHTML = `<colgroup><col style="width:66%"><col style="width:12%"><col style="width:22%"></colgroup><thead><tr><th>Motivo (em aberto)</th><th class="num">Linhas</th><th class="num">Valor</th></tr></thead>
    <tbody>${mRows.slice(0, 12).map(([k, o]) => `<tr><td title="${esc(k)}">${esc(k)}</td><td class="num">${n0(o.n)}</td><td class="num">${brl(o.v)}</td></tr>`).join('') || '<tr><td colspan="3" class="empty">—</td></tr>'}${mRows.length > 12 ? `<tr><td colspan="3" class="muted" style="font-size:12px">+ ${mRows.length - 12} outros motivos (veja a lista abaixo)</td></tr>` : ''}</tbody>`;
  // filtros
  const V = S.pendView;
  $('#segPend').innerHTML = [['abertas', 'Em aberto', P.length], ['aprovadas', 'Aprovadas', A.length], ['todas', 'Todas', TODAS.length]].map(([k, t, c]) => `<button class="${V.f === k ? 'on' : ''}" data-pf="${k}">${t}<em>${c}</em></button>`).join('');
  $('#segPend').querySelectorAll('button').forEach(b => b.onclick = () => { V.f = b.dataset.pf; V.page = 0; renderPend(); });
  $('#pFDent').innerHTML = `<option value="">Todos os executores</option><option value="_">— sem executor —</option>` + ativos().map(d => `<option value="${d.id}">${esc(d.nome)}</option>`).join('');
  $('#pFDent').value = V.dent;
  const qq = Core.norm(V.q);
  const base = V.f === 'abertas' ? P : V.f === 'aprovadas' ? A : TODAS;
  const list = base.filter(l => (!V.dent || (V.dent === '_' ? !l.executorId && l.origem !== 'split' : l.executorId === V.dent || (l.split || []).some(p => p.dentistaId === V.dent)))
    && (!qq || Core.norm([l.guiaRaw, l.atendimento, l.paciente, l.procedimento, l.obs, l.dentistaSistema].join(' ')).includes(qq)));
  S.pendExp = { list, eRows, mRows, f: V.f };
  const aprovaveis = list.filter(l => l.pend && !transf(l) && (l.executorId || l.origem === 'split'));
  $('#pBulk').textContent = `✓ Aprovar pgto das filtradas com executor (${n0(aprovaveis.length)})`;
  $('#pBulk').disabled = !aprovaveis.length;
  const PG = 50, pages = Math.max(1, Math.ceil(list.length / PG)); if (V.page >= pages) V.page = pages - 1;
  const sl = list.slice(V.page * PG, (V.page + 1) * PG);
  $('#tblPend').innerHTML = `<colgroup><col style="width:8%"><col style="width:12%"><col style="width:11%"><col style="width:15%"><col style="width:14%"><col style="width:17%"><col style="width:8%"><col style="width:15%"></colgroup>
    <thead><tr><th>Guia</th><th>Paciente</th><th>Resp. no sistema</th><th>Procedimento</th><th>Executor</th><th>Motivo da pendência</th><th class="num">Valor</th><th style="text-align:right">Ação</th></tr></thead>
    <tbody>${sl.length ? sl.map(l => { const ap = S.aprovadas[l.id]; return `<tr style="${l.aprovado ? 'background:var(--okSoft)' : ''}"><td class="two"><span class="l mono" style="font-size:12px">${esc(l.guiaRaw)}</span><small>${l.data ? l.data.toLocaleDateString('pt-BR').slice(0, 5) : ''}${l.atendimento ? ' · ' + esc(l.atendimento) : ''}</small></td>
      <td>${esc(l.paciente || '—')}</td>
      <td class="${!l.dentistaSistema || GENERIC.test(l.dentistaSistema) ? 'muted' : ''}">${esc(l.dentistaSistema || '—')}</td>
      <td title="${esc(l.procedimento)}">${esc(l.procedimento || '—')}</td>
      <td title="${esc(l.alerta || l.regraTxt || ORIG_LBL[l.origem] || '')}"><select class="inp" data-pov="${l.id}" ${S.ro ? 'disabled' : ''} style="${l.executorId || l.origem === 'split' ? '' : 'border-color:var(--warn)'}">${l.origem === 'split' ? `<option value="_cur" selected>÷ ${esc(partesTxt(l.split))}</option>` : ''}${dentOpts(l.executorId, '— sem executor —')}</select></td>
      <td class="two"><span class="l" title="${esc(l.obs)}">${esc(l.obs || '—')}</span><small>${esc(l.status || l.situacao)}</small></td><td class="num">${brl(l.valor)}</td>
      <td style="text-align:right">${transf(l) ? `<div class="row" style="gap:6px;justify-content:flex-end;flex-wrap:nowrap"><div style="text-align:right;line-height:1.2" title="${esc(transf(l).criado_por || '')}"><b style="color:var(--ok);font-size:12px">✓ Pago em ${compLabel(transf(l).destino_competencia)}</b><div class="muted" style="font-size:11px">${esc(dentById(transf(l).dentista_id)?.nome || '')} · ${brl(transf(l).valor)}</div></div><button class="btn ghost sm" data-detr="${l.id}" title="Desfazer">↺</button></div>` : l.aprovado ? `<div class="row" style="gap:6px;justify-content:flex-end;flex-wrap:nowrap"><div style="text-align:right;line-height:1.2" title="${esc(ap?.por || '')}"><b style="color:var(--ok);font-size:12px">✓ Aprovado</b><div class="muted" style="font-size:11px">${ap?.em ? dtf(ap.em) : ''}</div></div><button class="btn ghost sm" data-desap="${l.id}" ${S.ro ? 'disabled' : ''} title="Desfazer aprovação">↺</button></div>` : `<button class="btn sm pri" data-apr="${l.id}">Aprovar pgto</button>`}</td></tr>`; }).join('') : `<tr><td colspan="8" class="empty">${V.f === 'abertas' ? 'Nenhuma guia pendente em aberto.' : 'Nenhuma guia neste filtro.'}</td></tr>`}</tbody>`;
  const T = $('#tblPend');
  T.querySelectorAll('[data-pov]').forEach(x => x.onchange = () => { if (x.value === '_cur') return; S.overrides[x.dataset.pov] = x.value; delete S.overridesAuto[x.dataset.pov]; run(false); salvar(); });
  T.querySelectorAll('[data-apr]').forEach(b => b.onclick = () => { const l = TODAS.find(x => x.id === +b.dataset.apr); if (l) abrirAprovacao([l]); });
  T.querySelectorAll('[data-detr]').forEach(b => b.onclick = () => { const l = TODAS.find(x => x.id === +b.dataset.detr); if (l && transf(l)) desfazerTransf(transf(l)); });
  T.querySelectorAll('[data-desap]').forEach(b => b.onclick = () => { delete S.aprovadas[b.dataset.desap]; run(false); salvar(); toast('Aprovação desfeita: a guia voltou para pendente'); });
  $('#pagerPend').innerHTML = `<span>${n0(list.length)} linhas · ${brl(list.reduce((a, l) => a + l.valor, 0))}</span><span class="sp"></span>
    <button class="btn sm" ${V.page ? '' : 'disabled'} data-pp="-1">‹</button><span>pág. ${V.page + 1} de ${pages}</span><button class="btn sm" ${V.page < pages - 1 ? '' : 'disabled'} data-pp="1">›</button>`;
  $('#pagerPend').querySelectorAll('[data-pp]').forEach(b => b.onclick = () => { V.page += +b.dataset.pp; renderPend(); });
  $('#pBulk').onclick = () => { if (aprovaveis.length) abrirAprovacao(aprovaveis); };
}

/* ===================== pagar pendência em outra competência ===================== */
async function carregarPendPagas() {
  S.pendPagas = []; S.transferidas = {};
  try {
    const r1 = await sb.from('pendencias_pagas').select('*').eq('destino_competencia', S.conc.competencia).order('criado_em');
    if (r1.error) throw r1.error; S.pendPagas = r1.data || [];
    if (S.conc.id) { const r2 = await sb.from('pendencias_pagas').select('*').eq('origem_conciliacao_id', S.conc.id); if (r2.error) throw r2.error; (r2.data || []).forEach(x => { S.transferidas[x.linha_id] = x; }); }
    S.pendPagasOk = true;
  } catch (e) { S.pendPagasOk = false; console.warn('pendencias_pagas', e); }
}
const pendPagasParaMotor = () => (S.pendPagas || []).map(p => ({ id: p.id, dentistaId: p.dentista_id, valor: +p.valor || 0, guia: p.guia, paciente: p.paciente, procedimento: p.procedimento, origemComp: compLabel(p.origem_competencia) }));
const transf = l => (S.transferidas || {})[String(l.id)];
const mesMais = (ym, n) => { const [y, m] = ym.split('-').map(Number); const d = new Date(y, m - 1 + n, 1); return `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}`; };
function valorInformado(l, dId) {
  let v = 0; const fs = S.denFiles.filter(f => f.dentistaId === dId);
  fs.forEach(f => (f.itens || []).forEach(it => { if (it.guia && it.guia === l.guia) v += +it.valor || 0; }));
  if (!v && l.atendimento) fs.forEach(f => (f.itens || []).forEach(it => { if (!it.guia && it.atend === l.atendimento) v += +it.valor || 0; }));
  return v;
}
const lerValor = t => { const n = Number(String(t ?? '').replace(/[^\d,.-]/g, '').replace(/\.(?=\d{3}(\D|$))/g, '').replace(',', '.')); return isFinite(n) ? n : NaN; };
async function abrirAprovacao(lines) {
  const um = lines.length === 1, l0 = lines[0], atual = S.conc.competencia.slice(0, 7);
  let concs = [];
  try { concs = await q(sb.from('conciliacoes').select('competencia,status'), 'Competências'); } catch (e) { fail(e); return; }
  const stat = {}; concs.forEach(c => { stat[c.competencia.slice(0, 7)] = c.status; });
  const execPad = l => l.executorId || (l.split || [])[0]?.dentistaId || '';
  const valPad = (l, d) => +l.valor || valorInformado(l, d) || 0;
  $('#apvTitulo').textContent = um ? `Aprovar pagamento da guia ${l0.guiaRaw}` : `Aprovar pagamento de ${n0(lines.length)} guias`;
  $('#apvInfo').textContent = um ? `${l0.paciente || ''} · ${l0.procedimento || ''}\nPendência: ${l0.obs || l0.status || '—'}\nValor no sistema: ${brl(l0.valor)}` : `Cada guia vai para o seu executor. Guias com valor R$ 0,00 no sistema usam o valor que o dentista informou na produção.`;
  $('#apvExecWrap').classList.toggle('hide', !um); $('#apvValorWrap').classList.toggle('hide', !um);
  if (um) {
    $('#apvExec').innerHTML = `<option value="">— escolha o dentista —</option>` + ativos().map(d => `<option value="${d.id}">${esc(d.nome)}</option>`).join('');
    $('#apvExec').value = execPad(l0);
    const pv = () => { $('#apvValor').value = valPad(l0, $('#apvExec').value).toFixed(2).replace('.', ','); };
    pv(); $('#apvExec').onchange = pv;
  }
  let pad = S.ro ? mesMais(atual, 1) : atual;
  while (stat[pad] === 'fechada') pad = mesMais(pad, 1);
  $('#apvComp').value = pad;
  const info = () => { const v = $('#apvComp').value; const st = stat[v];
    $('#apvCompInfo').innerHTML = !v ? '' : v === atual ? (S.ro ? '<span style="color:var(--bad)">Esta competência está fechada: escolha outra.</span>' : 'Esta competência: a guia entra na comissão deste mês.')
      : st === 'fechada' ? '<span style="color:var(--bad)">Competência fechada: escolha outra.</span>' : st ? `${compLabel(v + '-01')} (aberta): a guia sai das pendências daqui e entra na comissão de lá.` : `${compLabel(v + '-01')} ainda não foi criada: a guia entra na comissão quando o mês for aberto.`; };
  info(); $('#apvComp').oninput = info;
  $('#apvModal').classList.add('on');
  const fechar = () => $('#apvModal').classList.remove('on');
  $('#apvNao').onclick = fechar;
  $('#apvSim').onclick = async () => {
    const v = $('#apvComp').value;
    if (!v) { toast('Escolha a competência.'); return; }
    if ((v === atual && S.ro) || stat[v] === 'fechada') { toast('Essa competência está fechada. Escolha outra.'); return; }
    const itens = lines.map(l => { const d = um ? $('#apvExec').value : execPad(l); return { l, d, valor: um ? lerValor($('#apvValor').value) : valPad(l, d) }; });
    if (itens.some(x => !x.d)) { toast('Escolha o dentista executor.'); return; }
    if (itens.some(x => !isFinite(x.valor) || x.valor < 0)) { toast('Valor inválido.'); return; }
    const em = new Date().toISOString(), por = S.user?.email || '';
    try {
      if (v === atual) {
        itens.forEach(({ l, d, valor }) => { if (l.origem !== 'split' || um) { S.overrides[l.id] = d; delete S.overridesAuto[l.id]; } S.aprovadas[l.id] = { em, por, ...(Math.abs(valor - (+l.valor || 0)) > 0.004 ? { valor } : {}) }; });
        fechar(); run(false); salvar();
        toast(um ? `Guia ${l0.guiaRaw} aprovada: ${brl(itens[0].valor)} entrou na comissão de ${dentById(itens[0].d)?.nome || ''}` : `${n0(itens.length)} guia(s) aprovada(s) neste mês`);
      } else {
        if (!S.conc.id) { toast('Salve a competência antes (suba a planilha do sistema).'); return; }
        const rows = itens.map(({ l, d, valor }) => ({ origem_conciliacao_id: S.conc.id, origem_competencia: S.conc.competencia, destino_competencia: v + '-01', linha_id: String(l.id), guia: l.guiaRaw, atendimento: l.atendimento || null, paciente: l.paciente || null, procedimento: l.procedimento || null, motivo: l.obs || null, dentista_id: d, valor: Math.round(valor * 100) / 100, criado_por: por }));
        const r = await q(sb.from('pendencias_pagas').upsert(rows, { onConflict: 'origem_conciliacao_id,linha_id' }).select('*'), 'Aprovar em outra competência');
        (r || []).forEach(x => { S.transferidas[x.linha_id] = x; });
        itens.forEach(({ l }) => { delete S.aprovadas[l.id]; });
        fechar(); if (!S.ro) salvar(); run(false);
        toast(`${n0(itens.length)} guia(s) aprovada(s) para pagamento em ${compLabel(v + '-01')}`);
      }
    } catch (e) { fail(e); }
  };
}
async function desfazerTransf(x) {
  if (!await dialog('Desfazer aprovação?', `A guia ${x.guia} sai da comissão de ${compLabel(x.destino_competencia)} e volta a ser pendência de ${compLabel(x.origem_competencia)}.`, { okText: 'Desfazer' })) return;
  try {
    await q(sb.from('pendencias_pagas').delete().eq('id', x.id), 'Desfazer');
    delete S.transferidas[x.linha_id]; S.pendPagas = (S.pendPagas || []).filter(p => p.id !== x.id);
    run(false); toast('Aprovação desfeita');
  } catch (e) { fail(e); }
}

/* somente leitura quando fechada */
function applyRO() {
  if (!S.ro) { ['#tolDiv', '#limClin', '#limModo', '#fileSys', '#fileDen'].forEach(x => { const el = $(x); if (el) el.disabled = false; }); return; }
  document.querySelectorAll('#tab-conc input, #tab-conc select, #tab-res select:not(#gDent), #tab-res input:not(#gBusca), #btnRun, #btnPgto, #painelAjuda button, [data-rm], [data-dse]').forEach(el => { if (el.id !== 'compMes') el.disabled = true; });
}
function renderAllConc() { applyRO(); renderSys(); renderSit(); renderDen(); checkReady(); renderResult(); renderSugestoes(); renderRegras(); applyRO(); }

/* ===================== exportar ===================== */
const nomeArq = t => t.normalize('NFD').replace(/[\u0300-\u036f]/g, '').replace(/[^A-Za-z0-9_-]+/g, '_').replace(/_+/g, '_');
const autoCols = rows => { const ks = Object.keys(rows[0] || {}); return ks.map(k => ({ wch: Math.min(60, Math.max(k.length, ...rows.map(r => String(r[k] ?? '').length)) + 2) })); };
function abaXlsx(wb, rows, nome) { const ws = XLSX.utils.json_to_sheet(rows.length ? rows : [{ '': 'Nada neste filtro' }]); ws['!cols'] = autoCols(rows); XLSX.utils.book_append_sheet(wb, ws, nome); }
$('#pExport').onclick = () => {
  const E = S.pendExp; if (!E) { toast('Nada para exportar.'); return; }
  const wb = XLSX.utils.book_new();
  abaXlsx(wb, E.list.map(l => ({ Data: l.data ? l.data.toLocaleDateString('pt-BR') : '', Guia: l.guiaRaw, Atendimento: l.atendimento, Paciente: l.paciente, 'Resp. no sistema': l.dentistaSistema, Procedimento: l.procedimento, Executor: execTxt(l), 'Motivo da pendência': l.obs || '', Status: l.status || l.situacao, Valor: +(+l.valor || 0).toFixed(2), 'Pgto aprovado': transf(l) ? 'Sim, em ' + compLabel(transf(l).destino_competencia) : l.aprovado ? 'Sim' : 'Não', 'Aprovado em': transf(l) ? new Date(transf(l).criado_em).toLocaleString('pt-BR') : S.aprovadas[l.id]?.em ? new Date(S.aprovadas[l.id].em).toLocaleString('pt-BR') : '', 'Aprovado por': transf(l)?.criado_por || S.aprovadas[l.id]?.por || '' })), 'Guias pendentes');
  abaXlsx(wb, E.eRows.map(([k, o]) => ({ 'Executor (em aberto)': k === '_' ? '— sem executor —' : o.nome, Linhas: o.n, Valor: +o.v.toFixed(2) })), 'Por executor');
  abaXlsx(wb, E.mRows.map(([k, o]) => ({ 'Motivo (em aberto)': k, Linhas: o.n, Valor: +o.v.toFixed(2) })), 'Por motivo');
  XLSX.writeFile(wb, `Guias_pendentes_${nomeArq(compLabel(S.conc.competencia))}${E.f === 'abertas' ? '_em_aberto' : E.f === 'aprovadas' ? '_aprovadas' : ''}.xlsx`);
};
$('#dmExport').onclick = () => {
  const C = dmState.C; if (!C) return;
  const id = dmState.id, d = dentById(id), wb = XLSX.utils.book_new(), rs = S.result.resumo.find(x => x.dentistaId === id), rem = remDent(id);
  const com = r => comissaoLinha(id, r.base);
  abaXlsx(wb, [
    { Item: 'Dentista', Valor: d?.nome || '' }, { Item: 'Competência', Valor: compLabel(S.conc.competencia) }, { Item: 'Emitido em', Valor: new Date().toLocaleString('pt-BR') },
    { Item: 'Remuneração', Valor: rem.forma === 'percentual' ? `${rem.valor}% da base` : rem.forma === 'diaria' ? `${brl(rem.valor)} por diária` : 'valor fixo' },
    { Item: 'Situação', Valor: !C.temPlanilha ? 'Sem planilha do dentista' : (C.difs + C.outro + C.naoLocalizado + C.soSistema + C.pendente === 0 ? 'Conciliado' : 'Não conciliado') },
    { Item: 'Glosas descontadas', Valor: +(C.glosas || 0).toFixed(2) }, { Item: 'Valor considerado (base da comissão)', Valor: +(rs?.base || 0).toFixed(2) },
    ...(rem.forma === 'diaria' ? [{ Item: 'Diárias', Valor: rs?.diarias || 0 }] : []),
    { Item: 'Comissão apurada', Valor: +(rs?.comissao || 0).toFixed(2) },
    { Item: 'Atendimentos conciliados', Valor: `${C.ok} de ${C.rows.filter(r => !r.glosa).length}` }, { Item: 'Com diferença', Valor: C.difs }, { Item: 'Só no sistema', Valor: C.soSistema },
    { Item: 'Com outro dentista', Valor: C.outro }, { Item: 'Pendente', Valor: C.pendente }, { Item: 'Não está no sistema', Valor: C.naoLocalizado }], 'Resumo');
  abaXlsx(wb, C.rows.map(r => ({ Data: r.data ? new Date(r.data).toLocaleDateString('pt-BR') : '', Atendimento: r.tipoRef === 'a' ? r.ref : '', Paciente: r.paciente || '', 'Guia(s) informada(s)': r.guiasInf.join(', '), 'Guia(s) no sistema': r.guiasSis.join(', '), 'Procedimento informado': r.procInf.join('; '), 'Procedimento apurado': r.procSis.join('; '), 'Valor considerado': +r.base.toFixed(2), Comissão: com(r) == null ? '' : +com(r).toFixed(2), Situação: tagDm(r), Detalhe: situacaoDet(r, id) })), 'Extrato');
  XLSX.writeFile(wb, `Conferencia_${nomeArq(d?.nome || 'dentista')}_${nomeArq(compLabel(S.conc.competencia))}.xlsx`);
};
$('#dmPdf').onclick = () => {
  const C = dmState.C; if (!C) return;
  if (!window.jspdf?.jsPDF) { toast('Gerador de PDF não carregou. Recarregue a página (Ctrl+Shift+R).'); return; }
  const lat = t => String(t ?? '').replace(/≠/g, '').replace(/[→↪]/g, '>').replace(/[–—]/g, '-').replace(/[^\x00-\xFF]/g, '').trim();
  const id = dmState.id, d = dentById(id), rs = S.result.resumo.find(x => x.dentistaId === id), rem = remDent(id), com = r => comissaoLinha(id, r.base);
  const doc = new window.jspdf.jsPDF({ orientation: 'landscape', unit: 'mm', format: 'a4' }), W = doc.internal.pageSize.getWidth();
  const verde = [14, 107, 99], cinza = [110, 130, 128];
  doc.setFillColor(...verde); doc.rect(0, 0, W, 22, 'F');
  doc.setTextColor(255); doc.setFont('helvetica', 'bold'); doc.setFontSize(15); doc.text(lat(`Extrato de produção e comissão · ${compLabel(S.conc.competencia)}`), 12, 10);
  doc.setFont('helvetica', 'normal'); doc.setFontSize(9.5); doc.text(lat(`${window.APP_CONFIG?.clinica || ''} · emitido em ${new Date().toLocaleString('pt-BR')} por ${S.perfil?.nome || S.user?.email || ''}`), 12, 17);
  doc.setTextColor(15, 42, 46); doc.setFont('helvetica', 'bold'); doc.setFontSize(13); doc.text(lat(d?.nome || ''), 12, 31);
  doc.setFont('helvetica', 'normal'); doc.setFontSize(9.5); doc.setTextColor(...cinza);
  const remTxt = rem.forma === 'percentual' ? `${rem.valor}% da base comissionável` : rem.forma === 'diaria' ? `${brl(rem.valor)} por diária` : 'valor fixo';
  const situ = !C.temPlanilha ? 'Sem planilha do dentista' : (C.difs + C.outro + C.naoLocalizado + C.soSistema + C.pendente === 0 ? 'Conciliado' : 'Não conciliado');
  doc.text(lat(`Remuneração: ${remTxt} · Situação: ${situ} · ${C.ok} de ${C.rows.filter(r => !r.glosa).length} atendimentos conciliados`), 12, 36.5);
  const caixas = [['Atendimentos', `${C.ok} de ${C.rows.filter(r => !r.glosa).length} conciliados`], ['Glosas descontadas', brl(C.glosas || 0)], ['Valor considerado', brl(rs?.base || 0)],
    [rem.forma === 'diaria' ? `Comissão (${rs?.diarias || 0} diárias)` : 'Comissão apurada', brl(rs?.comissao || 0)]];
  const bw = (W - 24 - 3 * 3) / 4;
  caixas.forEach(([t, v], i) => { const x = 12 + i * (bw + 3), last = i === caixas.length - 1;
    doc.setDrawColor(223, 232, 230); doc.setFillColor(...(last ? verde : [247, 251, 250])); doc.roundedRect(x, 41, bw, 15, 2, 2, 'FD');
    doc.setFontSize(7.5); doc.setTextColor(...(last ? [255, 255, 255] : cinza)); doc.text(lat(t.toUpperCase()), x + 3, 46);
    doc.setFontSize(11.5); doc.setFont('helvetica', 'bold'); doc.setTextColor(...(last ? [255, 255, 255] : [15, 42, 46])); doc.text(lat(v), x + 3, 52.5); doc.setFont('helvetica', 'normal'); });
  const body = C.rows.map(r => [r.data ? new Date(r.data).toLocaleDateString('pt-BR') : '', lat(r.tipoRef === 'a' ? r.ref : ''), lat(r.paciente || ''),
    lat([r.guiasInf.join(', '), r.guiasSis.length ? 'sist.: ' + r.guiasSis.join(', ') : ''].filter(Boolean).join('\n')),
    lat(r.procInf.join('; ') || '-'), lat(r.procSis.join('; ') || '-'), r.base ? brl(r.base) : '-',
    com(r) ? brl(com(r)) : '-', lat((() => { const t = tagDm(r).replace('≠ ', '').replace('✓ ', ''), det = situacaoDet(r, id); return det.startsWith(t) ? det : `${t}: ${det}`; })())]);
  const tc = k => brl(C.rows.filter(r => !r.glosa || k !== 'informado').reduce((a, r) => a + (r[k] || 0), 0));
  doc.autoTable({ startY: 61, head: [['Data', 'Atend.', 'Paciente', 'Guia(s)', 'Proc. informado', 'Proc. apurado', 'Valor considerado', 'Comissão', 'Situação']], body,
    foot: [['', '', `${C.rows.length} linha(s)`, '', '', '', brl(C.rows.reduce((a, r) => a + r.base, 0)), rem.forma === 'percentual' ? brl(C.rows.reduce((a, r) => a + (com(r) || 0), 0)) : '-', '']],
    theme: 'grid', styles: { font: 'helvetica', fontSize: 7, cellPadding: 1.4, overflow: 'linebreak', lineColor: [223, 232, 230], lineWidth: 0.2, textColor: [15, 42, 46], valign: 'middle' },
    headStyles: { fillColor: verde, textColor: 255, fontSize: 7.2 }, footStyles: { fillColor: [238, 243, 242], textColor: [15, 42, 46], fontStyle: 'bold' }, alternateRowStyles: { fillColor: [250, 252, 252] },
    columnStyles: { 0: { cellWidth: 17 }, 1: { cellWidth: 15 }, 2: { cellWidth: 32 }, 3: { cellWidth: 26 }, 4: { cellWidth: 34 }, 5: { cellWidth: 42 }, 6: { cellWidth: 20, halign: 'right' }, 7: { cellWidth: 18, halign: 'right', fontStyle: 'bold' }, 8: { cellWidth: 'auto' } },
    margin: { left: 12, right: 12, bottom: 14 },
    didDrawPage: () => { const n = doc.internal.getNumberOfPages(), H = doc.internal.pageSize.getHeight(); doc.setFontSize(7.5); doc.setTextColor(...cinza);
      doc.text(lat(`${d?.nome || ''} · ${compLabel(S.conc.competencia)} · Comissão apurada ${brl(rs?.comissao || 0)}`), 12, H - 6); doc.text(`Página ${n}`, W - 12, H - 6, { align: 'right' }); } });
  doc.save(`Extrato_${nomeArq(d?.nome || 'dentista')}_${nomeArq(compLabel(S.conc.competencia))}.pdf`);
};
function planilhaModelo() {
  const comp = S.conc?.competencia ? compLabel(S.conc.competencia) : '';
  const cab = ['ID Atendimento', 'Paciente', 'Dentista Executor', 'Data de Atendimento', 'Especialidade', 'Procedimento', 'Convênio', 'Nº da Guia', 'Valor'];
  const wb = XLSX.utils.book_new();
  const ws = XLSX.utils.aoa_to_sheet([cab]);
  ws['!cols'] = [14, 34, 24, 16, 16, 40, 18, 16, 12].map(w => ({ wch: w }));
  ws['!autofilter'] = { ref: 'A1:I1' };
  XLSX.utils.book_append_sheet(wb, ws, 'Produção');
  const inst = [
    [`Planilha de produção do dentista${comp ? ' · ' + comp : ''} · ${window.APP_CONFIG?.clinica || ''}`], [],
    ['Como preencher'],
    ['1. Use a aba "Produção". Uma linha por guia atendida (ou por procedimento, se preferir).'],
    ['2. Nº da Guia é o campo mais importante: copie exatamente como está na guia do convênio.'],
    ['3. Se não tiver o número da guia, preencha o ID Atendimento (número do atendimento no sistema da clínica).'],
    ['4. Valor: o valor da guia/procedimento que você realizou (use vírgula ou ponto para os centavos).'],
    ['5. Data de Atendimento no formato dd/mm/aaaa.'],
    ['6. Não mude os nomes das colunas nem a ordem. Não deixe linhas em branco no meio da lista.'],
    ['7. Salve com o seu nome no arquivo (ex.: Producao_Dra_Fulana_Outubro.xlsx) e envie para a clínica.'], [],
    ['Exemplo (não copie para a aba Produção)'], cab,
    ['EXEMPLO', 'Maria da Silva', 'Dra Fulana de Tal', '01/10/2026', 'Clínico', 'Limpeza + Restauração', 'ODONTOPREV', 'EXEMPLO1', 105.72],
    ['EXEMPLO', 'João Souza', 'Dra Fulana de Tal', '02/10/2026', 'Clínico', 'Restauração em resina 1 face', 'SULAMERICA', 'EXEMPLO2', 21.45],
  ];
  const wi = XLSX.utils.aoa_to_sheet(inst); wi['!cols'] = [{ wch: 16 }, { wch: 22 }, { wch: 20 }, { wch: 16 }, { wch: 14 }, { wch: 30 }, { wch: 14 }, { wch: 14 }, { wch: 10 }];
  XLSX.utils.book_append_sheet(wb, wi, 'Instruções');
  XLSX.writeFile(wb, `Planilha_modelo_producao${comp ? '_' + nomeArq(comp) : ''}.xlsx`);
}
$('#btnModelo').onclick = planilhaModelo;
$('#btnExport').onclick = () => {
  if (!S.result) { toast('Faça a conciliação primeiro.'); return; }
  exportarExcel(S.result, `Conciliacao_${compLabel(S.conc.competencia).replace('/', '_')}${S.ro ? '_fechada' : ''}.xlsx`);
};
function exportarExcel(R, nomeArquivo) {
  const nm = id => dentById(id)?.nome || '';
  const wb = XLSX.utils.book_new();
  const res = R.resumo.map(r => ({ Dentista: r.nome, Especialidade: r.especialidade, Remuneração: FORMAS[r.forma], 'Valor/%': r.valorRef, Guias: r.guias, Procedimentos: r.procs, Produção: +(+r.producao).toFixed(2), Ajustes: +(+r.ajustes || 0).toFixed(2), Glosas: +(+r.glosas || 0).toFixed(2), 'Base comissionável': +(+r.base).toFixed(2), Diárias: r.forma === 'diaria' ? r.diarias : '', Comissão: +(+r.comissao).toFixed(2), 'Enviado p/ pgto': r.dentistaId && S.pagamentos ? dataBR(pgtoDe(r.dentistaId)?.data || '') : '' }));
  res.push({ Dentista: 'TOTAL', Produção: +R.resumo.reduce((a, r) => a + +r.producao, 0).toFixed(2), Ajustes: +R.resumo.reduce((a, r) => a + (+r.ajustes || 0), 0).toFixed(2), Glosas: +R.resumo.reduce((a, r) => a + (+r.glosas || 0), 0).toFixed(2), 'Base comissionável': +R.resumo.reduce((a, r) => a + +r.base, 0).toFixed(2), Comissão: +R.resumo.reduce((a, r) => a + +r.comissao, 0).toFixed(2) });
  const ws1 = XLSX.utils.json_to_sheet(res); ws1['!cols'] = [28, 14, 14, 9, 8, 12, 13, 12, 12, 16, 8, 13].map(w => ({ wch: w }));
  XLSX.utils.book_append_sheet(wb, ws1, 'Comissões');
  if (R.linhas) {
    const det = R.linhas.map(l => ({ Data: l.data ? l.data.toLocaleDateString('pt-BR') : (l.d || ''), Guia: l.guiaRaw ?? l.g, Atendimento: l.atendimento ?? l.a, Procedimento: l.procedimento ?? l.pr, Paciente: l.paciente ?? l.p, Situação: l.situacao ?? l.s, 'Resp. no sistema': l.dentistaSistema ?? l.ds, Executor: l.en ?? (l.origem === 'split' ? 'Dividida: ' + partesTxt(l.split) : nm(l.executorId)), Origem: ORIG_LBL[l.origem ?? l.o], Comissionável: (l.comissionavel ?? l.c) ? 'Sim' : 'Não', Valor: l.valor ?? l.v, 'Data pgto': l.id != null && S.pagamentos ? dataBR(linhaPgto(l.id) || '') : '', Observação: l.alerta || '' }));
    XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(det), 'Detalhamento');
    if (R.pendentes?.length) XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(R.pendentes.map(l => ({ Data: l.data ? l.data.toLocaleDateString('pt-BR') : '', Guia: l.guiaRaw, Atendimento: l.atendimento, Paciente: l.paciente, Procedimento: l.procedimento, Executor: execTxt(l), 'Motivo da pendência': l.obs || '', Status: l.status || l.situacao, Valor: l.valor, 'Pgto aprovado': l.aprovado ? 'Sim' : 'Não', 'Aprovado em': S.aprovadas[l.id]?.em ? new Date(S.aprovadas[l.id].em).toLocaleString('pt-BR') : '', 'Aprovado por': S.aprovadas[l.id]?.por || '' }))), 'Guias pendentes');
  }
  if (R.divergencias?.length) XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(R.divergencias.map(d => ({ Atendimento: d.atendimento, 'Guia(s) informada(s)': d.guia, Paciente: d.paciente, 'Informado por': nm(d.informanteId), 'Procedimento informado': d.procInformado, 'Procedimento no sistema': d.procSistema, 'Valor informado': +d.informado.toFixed(2), 'Valor no sistema': +d.sistema.toFixed(2), Diferença: +d.dif.toFixed(2), Decisão: DEC[d.resolucao?.decisao || 'pendente'].replace('⚠ ', ''), 'Atribuído a': d.resolucao ? nm(d.resolucao.dentistaId) : '' }))), 'Divergências');
  if (R.naoEncontradas?.length) XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(R.naoEncontradas.map(x => ({ Data: x.data ? x.data.toLocaleDateString('pt-BR') : '', Guia: x.guia, Atendimento: x.atend, Paciente: x.paciente, Procedimento: x.procedimento, 'Valor informado': x.valor ?? '', 'Informado por': nm(x.informanteId), Decisão: x.decisao?.dentistaId ? 'Atribuído' : x.decisao?.descartado ? 'Não considerar' : 'Pendente', 'Atribuído a': nm(x.decisao?.dentistaId), 'Valor considerado': x.decisao?.dentistaId ? x.decisao.valor : '', Arquivo: x.arquivo }))), 'Não localizados');
  if (R.extras?.length) XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(R.extras.map(e => ({ Tipo: e.tipo === 'ajuste' ? 'Ajuste de divergência' : e.tipo === 'split' ? 'Divisão entre dentistas' : 'Lançamento não localizado', Comissionável: e.comissionavel === false ? 'Não' : 'Sim', Dentista: nm(e.dentistaId), Referência: e.ref, Paciente: e.paciente, Descrição: e.descricao, Valor: +e.valor.toFixed(2) }))), 'Ajustes');
  XLSX.writeFile(wb, nomeArquivo);
}

/* ===================== cadastro de dentistas ===================== */
function espOpts(sel) { return S.cad.especialidades.filter(e => e.ativo || e.id === sel).map(e => `<option value="${e.id}" ${e.id === sel ? 'selected' : ''}>${esc(e.nome)}</option>`).join(''); }
function updValLabel() {
  const f = $('#dForma').value || espById($('#dEsp').value)?.forma || 'percentual';
  $('#dValLbl').textContent = f === 'percentual' ? 'Percentual (%)' : f === 'diaria' ? 'Valor da diária (R$)' : 'Valor mensal (R$)';
  const e = espById($('#dEsp').value);
  $('#dValor').placeholder = !$('#dForma').value && e ? `padrão: ${e.forma === 'percentual' ? e.valor + '%' : brl(e.valor)}` : '';
}
$('#dEsp').onchange = updValLabel; $('#dForma').onchange = updValLabel;
function resetForm() {
  S.editId = null; $('#dNome').value = ''; $('#dAlias').value = ''; $('#dForma').value = ''; $('#dValor').value = '';
  $('#dSave').textContent = 'Adicionar'; $('#dCancel').classList.add('hide'); updValLabel();
}
$('#dCancel').onclick = resetForm;
$('#dSave').onclick = async () => {
  const nome = $('#dNome').value.trim();
  if (!nome) { toast('Informe o nome do dentista.'); $('#dNome').focus(); return; }
  if (S.cad.dentistas.find(d => d.ativo && d.id !== S.editId && Core.nameKey(d.nome) === Core.nameKey(nome))) { toast('Já existe um dentista ativo com esse nome.'); return; }
  const v = $('#dValor').value;
  const row = { nome, aliases: $('#dAlias').value.trim() || null, especialidade_id: $('#dEsp').value || null, forma: $('#dForma').value || null, valor: v === '' ? null : +v };
  if (row.forma && row.valor === null) { toast('Informe o valor/percentual da forma escolhida.'); return; }
  $('#dSave').disabled = true;
  try {
    if (S.editId) await q(sb.from('dentistas').update(row).eq('id', S.editId), 'Salvar dentista');
    else await q(sb.from('dentistas').insert(row), 'Cadastrar dentista');
    toast(S.editId ? 'Dentista atualizado' : 'Dentista cadastrado'); resetForm(); await cadChanged();
  } catch (e) { fail(e); }
  $('#dSave').disabled = false;
};
function regra(d) {
  const e = espById(d.especialidadeId);
  const f = d.forma || e?.forma || 'percentual'; const v = d.valor ?? e?.valor ?? 0;
  return { f, v, txt: f === 'percentual' ? `${v}%` : f === 'diaria' ? `${brl(v)} / dia` : `${brl(v)} / mês`, padrao: !d.forma };
}
$('#showInativos').onchange = () => renderDentistas();
function renderDentistas() {
  $('#cntDent').textContent = ativos().length;
  const cur = $('#dEsp').value; $('#dEsp').innerHTML = espOpts(cur || S.cad.especialidades.find(e => e.ativo)?.id); updValLabel();
  const list = S.cad.dentistas.filter(d => d.ativo || $('#showInativos').checked).sort((a, b) => (b.ativo - a.ativo) || a.nome.localeCompare(b.nome));
  $('#tblDent').innerHTML = `<colgroup><col style="width:24%"><col style="width:26%"><col style="width:15%"><col style="width:12%"><col style="width:10%"><col style="width:13%"></colgroup>
  <thead><tr><th>Dentista</th><th>Nomes no sistema</th><th>Especialidade</th><th>Remuneração</th><th class="num">Valor / %</th><th></th></tr></thead>
  <tbody>${list.length ? list.map(d => { const r = regra(d); return `<tr style="${d.ativo ? '' : 'opacity:.55'}">
    <td><b>${esc(d.nome)}</b>${d.ativo ? '' : ' <span class="tag nao_identificado">inativo</span>'}</td><td class="muted" title="${esc(d.aliases)}">${esc(d.aliases || '—')}</td>
    <td>${esc(espById(d.especialidadeId)?.nome || '—')}</td><td>${FORMAS[r.f]}${r.padrao ? ' <span class="muted" style="font-size:11px">(padrão)</span>' : ''}</td>
    <td class="num">${r.txt}</td>
    <td style="text-align:right">${d.ativo ? `<button class="btn ghost sm" data-ed="${d.id}">Editar</button><button class="btn ghost sm danger" data-ina="${d.id}" title="Inativar">Inativar</button>` : `<button class="btn ghost sm" data-rea="${d.id}">Reativar</button>`}</td></tr>`; }).join('')
    : `<tr><td colspan="6" class="empty"><b>Nenhum dentista cadastrado</b>Use o formulário acima ou cadastre a partir dos nomes encontrados na produção.</td></tr>`}</tbody>`;
  $('#tblDent').querySelectorAll('[data-ed]').forEach(b => b.onclick = () => {
    const d = dentById(b.dataset.ed); S.editId = d.id;
    $('#dNome').value = d.nome; $('#dAlias').value = d.aliases || ''; $('#dEsp').value = d.especialidadeId || ''; $('#dForma').value = d.forma || ''; $('#dValor').value = d.valor ?? '';
    $('#dSave').textContent = 'Salvar alterações'; $('#dCancel').classList.remove('hide'); updValLabel(); window.scrollTo({ top: 0, behavior: 'smooth' }); $('#dNome').focus();
  });
  $('#tblDent').querySelectorAll('[data-ina]').forEach(b => b.onclick = async () => {
    const d = dentById(b.dataset.ina);
    if (!await dialog('Inativar dentista?', `${d.nome} sai das listas, mas continua no histórico das competências.`, { okText: 'Inativar' })) return;
    try { await q(sb.from('dentistas').update({ ativo: false }).eq('id', d.id), 'Inativar'); if (S.editId === d.id) resetForm(); await cadChanged(); } catch (e) { fail(e); }
  });
  $('#tblDent').querySelectorAll('[data-rea]').forEach(b => b.onclick = async () => { try { await q(sb.from('dentistas').update({ ativo: true }).eq('id', b.dataset.rea), 'Reativar'); await cadChanged(); } catch (e) { fail(e); } });
  renderSugestoes();
}
function renderSugestoes() {
  const el = $('#sugCard');
  if (!S.sys) { el.innerHTML = `<h3 style="margin:0 0 4px">Cadastro rápido</h3><p class="hint" style="margin:0">Carregue a planilha do sistema na aba Conciliação para ver os nomes de dentistas encontrados e cadastrá-los com um clique.</p>`; return; }
  const counts = {};
  S.sys.rows.forEach(r => { counts[r.dentistaSistema] = (counts[r.dentistaSistema] || 0) + r.valor; });
  const names = Object.keys(counts).filter(n => !Core.matchDentist(n, ativos()));
  const reais = names.filter(n => !GENERIC.test(n)).sort((a, b) => counts[b] - counts[a]);
  const gen = names.filter(n => GENERIC.test(n));
  el.innerHTML = `<h3 style="margin:0 0 4px">Nomes encontrados na produção sem cadastro</h3>
    <p class="hint">Clique para preencher o formulário. ${gen.length ? `Os genéricos (${gen.map(esc).join(', ')}) não precisam de cadastro: são resolvidos pelas planilhas dos dentistas.` : ''}</p>
    <div class="chips">${reais.length ? reais.map(n => `<button class="chip" style="cursor:pointer;border-color:var(--line)" data-sug="${esc(n)}">+ ${esc(n)} <span class="mono muted" style="font-size:11px">${brl(counts[n])}</span></button>`).join('') : '<span class="chip ok">✓ Todos os dentistas da produção estão cadastrados</span>'}</div>`;
  el.querySelectorAll('[data-sug]').forEach(b => b.onclick = () => { resetForm(); $('#dNome').value = b.dataset.sug; showTab('dent'); $('#dEsp').focus(); });
}

/* ===================== regras por procedimento ===================== */
function renderRegras() {
  $('#rgDent').innerHTML = dentOpts('', '— escolha o dentista —');
  const sug = S.sys ? [...new Set(S.sys.rows.map(r => r.procedimento).filter(Boolean))].sort() : [];
  $('#rgSug').innerHTML = sug.slice(0, 300).map(p => `<option value="${esc(p)}">`).join('');
  const regs = S.cad.regras.filter(r => r.ativo);
  const conta = r => S.sys ? S.sys.rows.filter(x => Core.norm(x.procedimento).includes(Core.norm(r.termo))).length : null;
  $('#tblRegras').innerHTML = `<colgroup><col style="width:44%"><col style="width:30%"><col style="width:14%"><col style="width:12%"></colgroup>
    <thead><tr><th>Procedimento contém</th><th>Executor</th><th class="num">Linhas na competência</th><th></th></tr></thead>
    <tbody>${regs.length ? regs.map(r => { const d = dentById(r.dentistaId); const n = conta(r); return `<tr>
      <td><b>${esc(r.termo)}</b></td><td>${esc(d?.nome || '—')}${d && !d.ativo ? ' <span class="tag nao_identificado">inativo — regra parada</span>' : ''}</td>
      <td class="num">${n == null ? '<span class="muted">—</span>' : n0(n)}</td>
      <td style="text-align:right"><button class="btn ghost sm danger" data-rgx="${r.id}">Inativar</button></td></tr>`; }).join('')
      : '<tr><td colspan="4" class="empty">Nenhuma regra. Ex.: "Consulta Odontológica" → CLINICA.</td></tr>'}</tbody>`;
  $('#tblRegras').querySelectorAll('[data-rgx]').forEach(b => b.onclick = async () => {
    const r = S.cad.regras.find(x => x.id === b.dataset.rgx);
    if (!await dialog('Inativar regra?', `"${r.termo}" deixa de ser aplicada a partir de agora. Competências já fechadas não mudam.`, { okText: 'Inativar' })) return;
    try { await q(sb.from('regras_procedimento').update({ ativo: false }).eq('id', r.id), 'Inativar regra'); await cadChanged(); toast('Regra inativada'); } catch (e) { fail(e); }
  });
}
$('#rgAdd').onclick = async () => {
  const termo = $('#rgTermo').value.trim(), dentista_id = $('#rgDent').value;
  if (termo.length < 2) { toast('Informe o texto do procedimento.'); $('#rgTermo').focus(); return; }
  if (!dentista_id) { toast('Escolha o dentista executor.'); return; }
  if (S.cad.regras.some(r => r.ativo && Core.norm(r.termo) === Core.norm(termo))) { toast('Já existe uma regra ativa para esse procedimento.'); return; }
  try { await q(sb.from('regras_procedimento').insert({ termo, dentista_id }), 'Criar regra'); $('#rgTermo').value = ''; await cadChanged(); toast('Regra criada e aplicada'); } catch (e) { fail(e); }
};

/* ===================== especialidades ===================== */
function renderEsp() {
  const used = id => S.cad.dentistas.filter(d => d.ativo && d.especialidadeId === id).length;
  const list = S.cad.especialidades.filter(e => e.ativo);
  $('#tblEsp').innerHTML = `<colgroup><col style="width:34%"><col style="width:26%"><col style="width:22%"><col style="width:10%"><col style="width:8%"></colgroup>
  <thead><tr><th>Especialidade</th><th>Forma de remuneração</th><th class="num">Valor / %</th><th class="num">Dentistas</th><th></th></tr></thead>
  <tbody>${list.map(e => `<tr>
    <td><input class="inp" data-en="${e.id}" value="${esc(e.nome)}"></td>
    <td><select class="inp" data-ef="${e.id}">${Object.entries(FORMAS).map(([k, v]) => `<option value="${k}" ${e.forma === k ? 'selected' : ''}>${v}</option>`).join('')}</select></td>
    <td><div class="row" style="gap:6px;flex-wrap:nowrap;justify-content:flex-end"><span class="muted">${e.forma === 'percentual' ? '%' : 'R$'}</span><input class="inp num" type="number" step="0.01" min="0" data-ev="${e.id}" value="${e.valor}" style="width:120px;text-align:right"></div></td>
    <td class="num">${used(e.id)}</td>
    <td style="text-align:right"><button class="btn ghost sm danger" data-edel="${e.id}" ${used(e.id) ? 'disabled title="Em uso por dentistas ativos"' : 'title="Inativar"'}>✕</button></td></tr>`).join('')}</tbody>`;
  const T = $('#tblEsp');
  const upd = async (id, patch) => { try { await q(sb.from('especialidades').update(patch).eq('id', id), 'Especialidade'); await cadChanged(); toast('Especialidade atualizada'); } catch (e) { fail(e); } };
  T.querySelectorAll('[data-en]').forEach(i => i.onchange = () => upd(i.dataset.en, { nome: i.value.trim() || 'Sem nome' }));
  T.querySelectorAll('[data-ef]').forEach(i => i.onchange = () => upd(i.dataset.ef, { forma: i.value }));
  T.querySelectorAll('[data-ev]').forEach(i => i.onchange = () => upd(i.dataset.ev, { valor: Math.max(0, +i.value || 0) }));
  T.querySelectorAll('[data-edel]').forEach(b => b.onclick = async () => {
    const e = espById(b.dataset.edel);
    if (!await dialog('Inativar especialidade?', e.nome, { okText: 'Inativar' })) return;
    upd(e.id, { ativo: false });
  });
}
$('#eAdd').onclick = async () => { try { await q(sb.from('especialidades').insert({ nome: 'Nova especialidade', forma: 'percentual', valor: 0 }), 'Especialidade'); await cadChanged(); } catch (e) { fail(e); } };

/* ===================== selects sem corte (texto quebra linha) ===================== */
function envolverSelects(root) {
  root.querySelectorAll('table select.inp:not([data-fs])').forEach(sel => {
    sel.dataset.fs = '1';
    const w = document.createElement('div'); w.className = 'fsel';
    if (sel.getAttribute('style')?.includes('--warn')) w.classList.add('warn');
    sel.parentNode.insertBefore(w, sel); w.appendChild(sel);
    const lb = document.createElement('span'); w.insertBefore(lb, sel);
    const upd = () => { lb.textContent = sel.options[sel.selectedIndex]?.text || '—'; w.classList.toggle('dis', sel.disabled); };
    upd(); sel.addEventListener('change', upd);
    new MutationObserver(upd).observe(sel, { attributes: true, attributeFilter: ['disabled'] });
  });
}
new MutationObserver(() => envolverSelects(document)).observe(document.body, { childList: true, subtree: true });

/* ===================== histórico ===================== */
/* ===================== apagar por competência / arquivo ===================== */
const TIPO_ARQ = { sistema: 'Planilha do sistema', dentista: 'Produção do dentista', glosa: 'Glosas' };
S.apComp = '';
async function removerStorage(paths) {
  let falhou = 0;
  for (let i = 0; i < paths.length; i += 500) { const { error } = await sb.storage.from(BUCKET).remove(paths.slice(i, i + 500)); if (error) falhou += Math.min(500, paths.length - i); }
  return falhou;
}
async function renderApagar(concs) {
  const sel = $('#apComp');
  sel.innerHTML = `<option value="">— escolha —</option>` + concs.map(c => `<option value="${c.id}">${compLabel(c.competencia)}${c.status === 'fechada' ? ' · fechada' : ''}</option>`).join('');
  if (concs.some(c => c.id === S.apComp)) sel.value = S.apComp; else S.apComp = '';
  sel.onchange = () => { S.apComp = sel.value; renderApagarArquivos(concs); };
  renderApagarArquivos(concs);
}
async function renderApagarArquivos(concs) {
  const el = $('#apArquivos'), c = concs.find(x => x.id === S.apComp);
  if (!c) { el.innerHTML = ''; return; }
  el.innerHTML = '<p class="muted">carregando arquivos…</p>';
  let arqs = [];
  try { arqs = await q(sb.from('conciliacao_arquivos').select('id,tipo,nome,dentista_id,ativo,enviado_em,tamanho,storage_path').eq('conciliacao_id', c.id).order('tipo').order('enviado_em', { ascending: false }), 'Arquivos'); } catch (e) { fail(e); return; }
  const fech = c.status === 'fechada';
  el.innerHTML = `<table class="t" id="apTbl"><colgroup><col style="width:5%"><col style="width:17%"><col style="width:34%"><col style="width:18%"><col style="width:14%"><col style="width:12%"></colgroup>
    <thead><tr><th><input type="checkbox" id="apTodos" ${fech || !arqs.length ? 'disabled' : ''} title="Marcar todos"></th><th>Tipo</th><th>Arquivo</th><th>Dentista</th><th>Enviado em</th><th>Situação</th></tr></thead>
    <tbody>${arqs.length ? arqs.map(a => `<tr><td><input type="checkbox" data-apa="${a.id}" ${fech ? 'disabled' : ''}></td><td>${TIPO_ARQ[a.tipo] || a.tipo}</td><td><b>${esc(a.nome)}</b>${a.tamanho ? `<div class="muted" style="font-size:11px">${(a.tamanho / 1024).toFixed(0)} KB</div>` : ''}</td>
      <td>${esc(dentById(a.dentista_id)?.nome || '—')}</td><td class="muted" style="font-size:12px">${dtf(a.enviado_em)}</td><td>${a.ativo ? '<span class="pill fech">Em uso</span>' : '<span class="pill novo">Substituído</span>'}</td></tr>`).join('') : '<tr><td colspan="6" class="empty">Nenhum arquivo guardado nesta competência.</td></tr>'}</tbody></table>
    ${fech ? '<p class="aj-obs" style="color:var(--warn)">🔒 Competência fechada: para apagar arquivos, reabra a competência primeiro. A competência inteira pode ser apagada.</p>' : ''}
    <div class="row" style="margin-top:12px;gap:8px;flex-wrap:wrap"><span class="muted" id="apSelInfo" style="font-size:12.5px"></span><span class="sp"></span>
      <button class="btn" id="apArqBtn" disabled>Apagar arquivos selecionados</button>
      <button class="btn" id="apCompBtn" style="background:#b42318;border-color:#b42318;color:#fff">Apagar a competência ${esc(compLabel(c.competencia))} inteira…</button></div>`;
  const marcados = () => [...el.querySelectorAll('[data-apa]:checked')].map(x => x.dataset.apa);
  const upd = () => { const n = marcados().length; $('#apArqBtn').disabled = !n; $('#apArqBtn').textContent = `Apagar arquivos selecionados${n ? ` (${n})` : ''}`; $('#apSelInfo').textContent = n ? `${n} arquivo(s) marcado(s)` : 'Marque os arquivos que quer apagar'; };
  el.querySelectorAll('[data-apa]').forEach(x => x.onchange = upd);
  const t = $('#apTodos'); if (t) t.onchange = () => { el.querySelectorAll('[data-apa]').forEach(x => x.checked = t.checked); upd(); };
  upd();
  $('#apArqBtn').onclick = async () => {
    const ids = marcados(); const sel = arqs.filter(a => ids.includes(a.id));
    const temSis = sel.some(a => a.tipo === 'sistema' && a.ativo);
    if (!await dialog(`Apagar ${sel.length} arquivo(s) de ${compLabel(c.competencia)}?`, sel.map(a => `• ${TIPO_ARQ[a.tipo]}: ${a.nome}`).join('\n') + `\n\n${temSis ? '⚠ A planilha do sistema em uso será apagada: suba outra para conciliar o mês de novo.\n' : ''}As decisões do mês ficam guardadas. Será preciso clicar em "Conciliar e calcular comissões" de novo.\nNão tem como desfazer.`, { okText: 'Apagar arquivos' })) return;
    try {
      const r = await q(sb.rpc('apagar_arquivos', { p_ids: ids }), 'Apagar arquivos');
      const falhou = await removerStorage(r?.arquivos || []);
      toast(`${sel.length - falhou} arquivo(s) apagado(s)${falhou ? ` · ${falhou} não saíram do Storage` : ''}`);
      if (S.conc?.id === c.id) { clearTimeout(saveTimer); S.conc = null; await abrirCompetencia(c.competencia.slice(0, 7)); }
      loadHistorico();
    } catch (e) { fail(e); }
  };
  $('#apCompBtn').onclick = async () => {
    const conf = await dialog(`Apagar ${compLabel(c.competencia)} inteira?`, `Apaga a competência ${compLabel(c.competencia)}${fech ? ' (FECHADA)' : ''}: decisões, versões, comissões fechadas, pagamentos e os ${arqs.length} arquivo(s) guardados.\nAs outras competências não mudam. Não tem como desfazer.\n\nDigite APAGAR para confirmar.`, { input: true, placeholder: 'APAGAR', okText: 'Apagar competência', required: true });
    if (conf === null) return;
    if (conf.trim().toUpperCase() !== 'APAGAR') { toast('Confirmação incorreta. Nada foi apagado.'); return; }
    try {
      const r = await q(sb.rpc('apagar_competencia', { p_id: c.id, p_confirmacao: conf }), 'Apagar competência');
      const falhou = await removerStorage(r?.arquivos || []);
      toast(`${compLabel(c.competencia)} apagada${falhou ? ` · ${falhou} arquivo(s) não saíram do Storage` : ''}`);
      S.apComp = '';
      if (S.conc?.id === c.id) { clearTimeout(saveTimer); S.conc = null; await abrirCompetencia(c.competencia.slice(0, 7)); }
      loadHistorico();
    } catch (e) { fail(e); }
  };
}
const togAud = () => { const c = $('#cardAud'); c.classList.toggle('fechado'); $('#audToggle').textContent = c.classList.contains('fechado') ? '▸' : '▾'; $('#audResumo').textContent = c.classList.contains('fechado') ? 'clique para ver quem mudou o quê' : ''; };
$('#audToggle').onclick = togAud; $('#audTitulo').onclick = togAud; $('#audResumo').textContent = 'clique para ver quem mudou o quê';
async function loadHistorico() {
  const admin = S.perfil?.papel === 'admin'; $('#cardApagar').classList.toggle('hide', !admin);
  try {
    const [concs, vig] = await Promise.all([
      q(sb.from('conciliacoes').select('id,competencia,status,versao,totais,arquivo_sistema,atualizado_em,fechada_em').order('competencia', { ascending: false }), 'Histórico'),
      q(sb.from('comissoes_vigentes').select('competencia,dentista_id,dentista_nome,comissao,producao').order('competencia', { ascending: false }).limit(2000), 'Comissões'),
    ]);
    if (admin) renderApagar(concs);
    $('#tblConc').innerHTML = `<colgroup><col style="width:14%"><col style="width:11%"><col style="width:7%"><col style="width:13%"><col style="width:13%"><col style="width:9%"><col style="width:15%"><col style="width:18%"></colgroup>
      <thead><tr><th>Competência</th><th>Status</th><th class="num">Versão</th><th class="num">Produção</th><th class="num">Comissão</th><th class="num">Pendências</th><th>Atualizado</th><th></th></tr></thead>
      <tbody>${concs.length ? concs.map(c => `<tr><td><b>${compLabel(c.competencia)}</b></td>
        <td>${c.status === 'fechada' ? '<span class="pill fech">✓ Fechada</span>' : '<span class="pill rasc">● Rascunho</span>'}</td>
        <td class="num">${c.versao}</td><td class="num">${brl(c.totais?.producao)}</td><td class="num"><b>${brl(c.totais?.comissao)}</b></td><td class="num">${c.totais?.pendencias ?? '—'}</td>
        <td class="muted" style="font-size:12px">${dtf(c.atualizado_em)}</td>
        <td style="text-align:right"><button class="btn sm ghost" data-vers="${c.id}" data-comp="${c.competencia}">Versões</button><button class="btn sm" data-abrir="${c.competencia}">Abrir</button></td></tr>`).join('')
      : '<tr><td colspan="8" class="empty">Nenhuma competência ainda.</td></tr>'}</tbody>`;
    $('#tblConc').querySelectorAll('[data-abrir]').forEach(b => b.onclick = async () => { $('#compMes').value = b.dataset.abrir.slice(0, 7); showTab('conc'); await abrirCompetencia($('#compMes').value); });
    $('#tblConc').querySelectorAll('[data-vers]').forEach(b => b.onclick = () => loadVersoes(b.dataset.vers, b.dataset.comp));
    // pivot de comissões
    const comps = [...new Set(vig.map(v => v.competencia))].sort().reverse().slice(0, 6).reverse();
    const dents = {};
    vig.filter(v => comps.includes(v.competencia)).forEach(v => { const k = v.dentista_id || v.dentista_nome; (dents[k] = dents[k] || { nome: v.dentista_nome, m: {} }).m[v.competencia] = +v.comissao; });
    const rows = Object.values(dents).sort((a, b) => a.nome.localeCompare(b.nome));
    const w = comps.length ? Math.floor(60 / (comps.length + 1)) : 60;
    $('#tblPivot').innerHTML = comps.length ? `<colgroup><col style="width:40%">${comps.map(() => `<col style="width:${w}%">`).join('')}<col style="width:${w}%"></colgroup>
      <thead><tr><th>Dentista</th>${comps.map(c => `<th class="num">${compLabel(c).replace(/^(\w{3})\w*/, '$1')}</th>`).join('')}<th class="num">Total</th></tr></thead>
      <tbody>${rows.map(r => `<tr><td><b>${esc(r.nome)}</b></td>${comps.map(c => `<td class="num">${r.m[c] != null ? brl(r.m[c]) : '<span class="muted">—</span>'}</td>`).join('')}<td class="num"><b>${brl(Object.values(r.m).reduce((a, b) => a + b, 0))}</b></td></tr>`).join('')}</tbody>
      <tfoot><tr><td>Total</td>${comps.map(c => `<td class="num">${brl(rows.reduce((a, r) => a + (r.m[c] || 0), 0))}</td>`).join('')}<td class="num">${brl(rows.reduce((a, r) => a + Object.values(r.m).reduce((x, y) => x + y, 0), 0))}</td></tr></tfoot>`
      : '<tbody><tr><td class="empty">Nenhuma competência fechada ainda.</td></tr></tbody>';
    loadAuditoria();
  } catch (e) { toast(e.message); }
}
async function loadVersoes(id, comp) {
  try {
    const vs = await q(sb.from('conciliacao_versoes').select('id,versao,tipo,totais,observacao,salvo_por_email,salvo_em').eq('conciliacao_id', id).order('versao', { ascending: false }), 'Versões');
    $('#cardVers').classList.remove('hide'); $('#versTitle').textContent = `Versões de ${compLabel(comp)}`;
    const TP = { salvamento: 'Salvamento', fechamento: '🔒 Fechamento', reabertura: '↺ Reabertura' };
    $('#tblVers').innerHTML = `<colgroup><col style="width:7%"><col style="width:14%"><col style="width:15%"><col style="width:18%"><col style="width:12%"><col style="width:22%"><col style="width:12%"></colgroup>
      <thead><tr><th class="num">Versão</th><th>Tipo</th><th>Quando</th><th>Quem</th><th class="num">Comissão</th><th>Observação</th><th></th></tr></thead>
      <tbody>${vs.length ? vs.map(v => `<tr><td class="num">${v.versao}</td><td>${TP[v.tipo]}</td><td class="muted" style="font-size:12px">${dtf(v.salvo_em)}</td><td title="${esc(v.salvo_por_email)}">${esc(v.salvo_por_email || '—')}</td>
        <td class="num">${brl(v.totais?.comissao)}</td><td title="${esc(v.observacao)}">${esc(v.observacao || '—')}</td>
        <td style="text-align:right">${v.tipo !== 'reabertura' ? `<button class="btn sm" data-xv="${v.id}">⬇ Excel</button>` : ''}</td></tr>`).join('') : '<tr><td colspan="7" class="empty">Nenhuma versão gravada. Use "Salvar versão" ou "Fechar competência".</td></tr>'}</tbody>`;
    $('#tblVers').querySelectorAll('[data-xv]').forEach(b => b.onclick = async () => {
      try {
        const v = await q(sb.from('conciliacao_versoes').select('*').eq('id', b.dataset.xv).single(), 'Versão');
        exportarExcel({ resumo: v.resumo || [], linhas: v.detalhe || null }, `Conciliacao_${compLabel(comp).replace('/', '_')}_v${v.versao}.xlsx`);
      } catch (e) { toast(e.message); }
    });
    $('#cardVers').scrollIntoView({ behavior: 'smooth', block: 'start' });
  } catch (e) { toast(e.message); }
}
document.querySelectorAll('#segAud button').forEach(b => b.onclick = () => { document.querySelectorAll('#segAud button').forEach(x => x.classList.toggle('on', x === b)); S.audFiltro = b.dataset.a; loadAuditoria(); });
const TAB_LBL = { regras_procedimento: 'Regra', solicitacoes: 'Solicitação', conciliacoes: 'Conciliação', conciliacao_arquivos: 'Arquivo', dentistas: 'Dentista', especialidades: 'Especialidade' };
const IGN = new Set(['atualizado_em', 'atualizado_por', 'criado_em', 'criado_por', 'totais', 'id']);
function descAud(a) {
  const d = a.depois || {}, b = a.antes || {};
  const ref = a.tabela === 'conciliacoes' ? compLabel(d.competencia || b.competencia) : a.tabela === 'conciliacao_arquivos' ? (d.nome || b.nome) : (d.nome || b.nome);
  if (a.acao === 'insert') return `${ref}: criado`;
  const ch = Object.keys(d).filter(k => !IGN.has(k) && JSON.stringify(d[k]) !== JSON.stringify(b[k]));
  const fmt = k => {
    if (k === 'decisoes') { const c = x => Object.keys(x?.resolucoes || {}).length + Object.keys(x?.lancamentos || {}).length + Object.keys(x?.overrides || {}).length; return `decisões (${c(b.decisoes)} → ${c(d.decisoes)})`; }
    if (k === 'status') return `status ${b.status} → ${d.status}`;
    if (k === 'ativo') return d.ativo ? 'reativado' : 'inativado/removido';
    if (k === 'dentista_id') return `dentista → ${dentById(d.dentista_id)?.nome || '—'}`;
    if (['valor', 'forma', 'nome', 'aliases', 'versao'].includes(k)) return `${k}: ${b[k] ?? '—'} → ${d[k] ?? '—'}`;
    return k;
  };
  return `${ref}: ${ch.map(fmt).join(', ') || 'totais recalculados'}`;
}
async function loadAuditoria() {
  try {
    let qy = sb.from('auditoria').select('*').order('em', { ascending: false }).limit(80);
    if (S.audFiltro) qy = qy.eq('tabela', S.audFiltro);
    const rows = await q(qy, 'Auditoria');
    $('#tblAud').innerHTML = `<colgroup><col style="width:14%"><col style="width:13%"><col style="width:20%"><col style="width:53%"></colgroup>
      <thead><tr><th>Quando</th><th>Onde</th><th>Quem</th><th>O que mudou</th></tr></thead>
      <tbody>${rows.length ? rows.map(a => `<tr><td class="muted" style="font-size:12px">${dtf(a.em)}</td><td>${TAB_LBL[a.tabela] || a.tabela}</td><td title="${esc(a.usuario_email)}">${esc(a.usuario_email || 'sistema')}</td><td title="${esc(descAud(a))}">${esc(descAud(a))}</td></tr>`).join('') : '<tr><td colspan="4" class="empty">Sem registros.</td></tr>'}</tbody>`;
  } catch (e) { toast(e.message); }
}
})();
