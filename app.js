{
const CFG = window.NS_CONFIG || {};
const $ = id => document.getElementById(id);
const brl = v => v.toLocaleString('pt-BR', { style: 'currency', currency: 'BRL' });
const MES = ['jan.','fev.','mar.','abr.','mai.','jun.','jul.','ago.','set.','out.','nov.','dez.'];
const p2 = n => String(n).padStart(2, '0');
const fmtD = s => { const d = new Date(s), h = p2(d.getHours()), m = p2(d.getMinutes());
  return `${d.getDate()} de ${MES[d.getMonth()]} de ${d.getFullYear()}` + (h + m !== '0000' ? ` ${h}:${m}` : ''); };
const store = {
  get(k, d) { try { const v = localStorage.getItem('ns_' + k); return v == null ? d : JSON.parse(v); } catch (e) { return d; } },
  set(k, v) { try { localStorage.setItem('ns_' + k, JSON.stringify(v)); } catch (e) {} }
};
let data = store.get('dados', null);
let tipo = 'todos', dias = store.get('dias', 30), oculto = store.get('oculto', false);

function render() {
  const L = (data && data.lancamentos) || [];
  const ini = data ? data.saldoInicial : (CFG.saldoInicial || 5900);
  const doMes = L.filter(x => x.i == null || x.i >= -1);
  const saidas = doMes.filter(x => x.t === 's').reduce((a, x) => a + x.v, 0);
  const entr = doMes.filter(x => x.t === 'e' && x.i >= 0).reduce((a, x) => a + x.v, 0);
  const saldo = data && typeof data.saldo === 'number' ? data.saldo : ini + entr - saidas;
  $('saldo').textContent = !data ? 'R$ --' : oculto ? 'R$ ••••••' : brl(saldo);
  $('meta').textContent = data ? `Gasto em ${data.mes}: ${oculto ? '••••' : brl(saidas)} de ${brl(ini)}` : '';
  const lim = new Date(); lim.setHours(0, 0, 0, 0); lim.setDate(lim.getDate() - dias);
  const rows = L.filter(x => (tipo === 'todos' || x.t === tipo) && new Date(x.d) >= lim).sort((a, b) => b.d.localeCompare(a.d) || (b.i || 0) - (a.i || 0));
  $('period').textContent = data ? `Últimos ${dias} dias · ${rows.length} lançamento${rows.length === 1 ? '' : 's'}` : '';
  $('fdot').hidden = dias === 30;
  const ul = $('list'); ul.textContent = '';
  if (!data) return;
  if (!rows.length) { const e = document.createElement('li'); e.className = 'empty'; e.style.display = 'block'; e.textContent = 'Nenhum lançamento neste período.'; ul.append(e); return; }
  for (const x of rows) {
    const li = document.createElement('li');
    const n = document.createElement('div'); n.className = 'n';
    const b = document.createElement('b'); b.textContent = x.n;
    const s = document.createElement('span'); s.textContent = fmtD(x.d); n.append(b, s);
    const v = document.createElement('div'); v.className = 'v' + (x.t === 'e' ? ' in' : '');
    v.textContent = (x.t === 'e' ? '+ ' : '') + (oculto ? 'R$ •••' : brl(x.v));
    li.append(n, v); ul.append(li);
  }
}

document.querySelectorAll('.seg button').forEach(b => b.addEventListener('click', () => {
  tipo = b.dataset.t; document.querySelectorAll('.seg button').forEach(o => o.setAttribute('aria-pressed', String(o === b))); render(); }));
$('eye').addEventListener('click', () => { oculto = !oculto; store.set('oculto', oculto); render(); });
const sheet = $('sheet');
$('filt').addEventListener('click', () => {
  document.querySelectorAll('.chip').forEach(c => c.setAttribute('aria-pressed', String(+c.dataset.d === dias)));
  sheet.classList.add('on'); document.querySelector('.chip[aria-pressed=true]')?.focus(); });
sheet.addEventListener('click', e => { if (e.target === sheet) sheet.classList.remove('on'); });
document.addEventListener('keydown', e => { if (e.key === 'Escape') sheet.classList.remove('on'); });
document.querySelectorAll('.chip').forEach(c => c.addEventListener('click', () => {
  dias = +c.dataset.d; store.set('dias', dias); sheet.classList.remove('on'); render(); }));

/* ---------- Login Microsoft e leitura da planilha ---------- */
const SCOPES = ['Files.Read.All'];
const gate = (titulo, texto, botao, acao) => {
  const g = $('gate'); g.textContent = ''; g.hidden = false;
  const b = document.createElement('b'); b.textContent = titulo; g.append(b);
  if (texto) { const p = document.createElement('div'); p.textContent = texto; g.append(p); }
  if (botao) { const k = document.createElement('button'); k.className = 'btn pri'; k.textContent = botao; k.addEventListener('click', acao); g.append(k); }
};
const msg = t => { $('msg').textContent = t || ''; };
const shareId = u => 'u!' + btoa(unescape(encodeURIComponent(u))).replace(/=+$/, '').replace(/\//g, '_').replace(/\+/g, '-');
const enc = p => p.split('/').map(encodeURIComponent).join('/');
let pca = null, conta = null;

async function token() {
  try { return (await pca.acquireTokenSilent({ scopes: SCOPES, account: conta })).accessToken; } catch (e) {}
  /* sessão renovada sem tela, usando o login da Microsoft guardado no navegador */
  try { return (await pca.ssoSilent({ scopes: SCOPES, loginHint: conta.username })).accessToken; } catch (e) {}
  /* último recurso: ida e volta rápida na Microsoft; com "Mantenha-me conectado" ela não pede senha */
  await pca.acquireTokenRedirect({ scopes: SCOPES, account: conta, loginHint: conta.username }); return null;
}
const G = 'https://graph.microsoft.com/v1.0';
async function api(tk, path) {
  const r = await fetch(G + path, { headers: { Authorization: 'Bearer ' + tk }, cache: 'no-store' });
  if (!r.ok) { const e = new Error(r.status === 404 ? 'Planilha não encontrada.' : r.status === 403 ? 'Esta conta não tem acesso à planilha.' : `Erro ${r.status} ao abrir a planilha.`); e.status = r.status; throw e; }
  return r;
}
const ehPlanilha = it => it && it.file && /controle de despesa/i.test(it.name) && /\.xls[xm]$/i.test(it.name);
const melhor = lst => lst.filter(ehPlanilha).sort((x, y) => (String(y.name).includes(String(new Date().getFullYear())) - String(x.name).includes(String(new Date().getFullYear()))) || String(y.lastModifiedDateTime).localeCompare(String(x.lastModifiedDateTime)))[0];
/* Acha a planilha sem precisar de link: 1) link salvo, 2) busca no OneDrive de quem entrou, 3) arquivos compartilhados com essa conta. */
async function localizar(tk) {
  const link = store.get('link', '') || CFG.shareUrl;
  if (link) { try { const it = await (await api(tk, `/shares/${shareId(link.trim())}/driveItem?$select=id,name,parentReference`)).json(); return { d: it.parentReference.driveId, i: it.id }; } catch (e) {} }
  try { const it = await (await api(tk, `/me/drive/root:/${enc(CFG.filePath)}?$select=id,name,parentReference,file`)).json(); return { d: it.parentReference.driveId, i: it.id }; } catch (e) {}
  try { const r = await (await api(tk, `/me/drive/root/search(q='Controle de despesas')?$select=id,name,parentReference,file,lastModifiedDateTime&$top=50`)).json();
    const it = melhor(r.value || []); if (it) return { d: it.parentReference.driveId, i: it.id }; } catch (e) {}
  try { const r = await (await api(tk, `/me/drive/sharedWithMe`)).json();
    const it = melhor((r.value || []).map(x => ({ ...x, ...(x.remoteItem || {}), file: (x.remoteItem || x).file }))); if (it) return { d: it.parentReference.driveId, i: it.id }; } catch (e) {}
  return null;
}
async function baixar(tk) {
  let loc = store.get('arquivo', null);
  for (let tent = 0; tent < 2; tent++) {
    if (!loc) { loc = await localizar(tk); if (!loc) { const e = new Error('Não encontrei a planilha nesta conta.'); e.semArquivo = true; throw e; } store.set('arquivo', loc); }
    try {
      const meta = await (await api(tk, `/drives/${loc.d}/items/${loc.i}?$select=name,lastModifiedDateTime`)).json();
      const buf = await (await api(tk, `/drives/${loc.d}/items/${loc.i}/content`)).arrayBuffer();
      return { buf, salvo: meta.lastModifiedDateTime };
    } catch (e) { if (e.status === 404 || e.status === 403) { store.set('arquivo', null); loc = null; continue; } throw e; }
  }
  throw new Error('Não consegui abrir a planilha.');
}
async function atualizar() {
  const btn = $('upd'); if (btn.disabled) return; btn.disabled = true; btn.classList.add('busy'); msg('Atualizando…');
  try {
    const tk = await token(); if (!tk) return;
    const { buf, salvo } = await baixar(tk);
    const wb = XLSX.read(buf, { type: 'array', cellDates: true });
    const aba = wb.SheetNames.find(n => n.trim().toLowerCase() === (CFG.aba || 'Ticket').toLowerCase()) || wb.SheetNames.find(n => /ticket/i.test(n));
    if (!aba) throw new Error('Não achei a aba Ticket na planilha.');
    const g = XLSX.utils.sheet_to_json(wb.Sheets[aba], { header: 1, raw: true, defval: null });
    data = NS_parse(g, CFG); data.salvo = salvo; store.set('dados', data); render();
    const a = new Date(), sv = salvo ? new Date(salvo) : null;
    msg(`Atualizado às ${p2(a.getHours())}:${p2(a.getMinutes())}` + (sv ? ` · planilha salva em ${sv.getDate()}/${p2(sv.getMonth()+1)} às ${p2(sv.getHours())}:${p2(sv.getMinutes())}` : ''));
  } catch (e) {
    if (e && e.semArquivo) { pedirLink(); return; }
    msg((e && e.message ? e.message : 'Não consegui atualizar.') + (data ? ' Mostrando o último saldo salvo.' : ''));
  } finally { btn.disabled = false; btn.classList.remove('busy'); }
}
function pedirLink() {
  $('upd').hidden = true;
  gate('Qual planilha?', 'Não encontrei a planilha nesta conta. Cole o link de compartilhamento da planilha do OneDrive (Compartilhar > Copiar link). Fica salvo só neste aparelho.');
  const g = $('gate'), i = document.createElement('input');
  i.type = 'url'; i.id = 'lnk'; i.placeholder = 'https://1drv.ms/...'; i.autocomplete = 'off';
  i.style.cssText = 'font:inherit;font-size:16px;min-height:44px;padding:0 12px;border:1.5px solid var(--line);border-radius:6px;background:transparent;color:var(--ink);width:100%';
  const k = document.createElement('button'); k.className = 'btn pri'; k.textContent = 'Salvar';
  k.addEventListener('click', () => { const v = i.value.trim(); if (!/^https:\/\/(1drv\.ms|onedrive\.live\.com|[\w.-]+\.sharepoint\.com)\//.test(v)) { msg('Esse não parece um link do OneDrive.'); return; }
    store.set('link', v); store.set('arquivo', null); msg(''); logado(); });
  g.append(i, k);
}
function logado() {
  $('gate').hidden = true; $('upd').hidden = false; $('acct').hidden = false;
  $('who').textContent = 'Conectado como ' + (conta.name || conta.username);
  if (data) msg(`Última atualização: ${fmtD(data.atualizado)}.`);
  atualizar();
}
async function iniciar() {
  render();
  if (!CFG.clientId) { gate('App ainda não configurado', 'Falta preencher o ID do aplicativo Microsoft no arquivo config.js.'); return; }
  if (!window.msal || !window.XLSX) { gate('Sem conexão', 'Abra o app com internet para carregar.'); return; }
  const base = location.origin + location.pathname.replace(/index\.html$/, '');
  pca = new msal.PublicClientApplication({
    auth: { clientId: CFG.clientId, authority: 'https://login.microsoftonline.com/consumers', redirectUri: base, postLogoutRedirectUri: base },
    cache: { cacheLocation: 'localStorage' }
  });
  try {
    await pca.initialize();
    const r = await pca.handleRedirectPromise();
    conta = (r && r.account) || pca.getAllAccounts()[0] || null;
  } catch (e) { msg('Falha no login: ' + (e.errorMessage || e.message || e)); }
  if (conta) { pca.setActiveAccount(conta); logado(); }
  else gate('Entre com sua conta Microsoft', 'Use a conta que tem acesso ao OneDrive com a planilha. É só na primeira vez neste aparelho.', 'Entrar com Microsoft',
    () => pca.loginRedirect({ scopes: SCOPES, prompt: 'select_account' }));
}
$('upd').addEventListener('click', atualizar);
$('sair').addEventListener('click', () => { store.set('dados', null); store.set('link', ''); store.set('arquivo', null); pca && pca.logoutRedirect({ account: conta }); });
document.addEventListener('visibilitychange', () => { if (!document.hidden && conta && !$('upd').disabled) atualizar(); });
try { navigator.storage && navigator.storage.persist && navigator.storage.persist(); } catch (e) {}
iniciar();
setInterval(() => { if (!document.hidden && conta && !$('upd').disabled) atualizar(); }, 60000);
if ('serviceWorker' in navigator) navigator.serviceWorker.register('sw.js').catch(() => {});
}
