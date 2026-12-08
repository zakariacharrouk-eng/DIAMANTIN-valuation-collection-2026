{
/* ============ Outils ============ */
const $ = s => document.querySelector(s), $$ = s => [...document.querySelectorAll(s)];
const esc = s => String(s ?? '').replace(/[&<>"']/g, c => ({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));
const slug = s => String(s||'').normalize('NFD').replace(/[̀-ͯ]/g,'').toLowerCase().replace(/[^a-z0-9]+/g,'-').replace(/^-|-$/g,'') || 'x';
const pad = n => String(n).padStart(2,'0');
const today = () => { const d = new Date(); return d.getFullYear()+'-'+pad(d.getMonth()+1)+'-'+pad(d.getDate()); };
const nowISO = () => new Date().toISOString();
const hm = iso => { const d = new Date(iso); return isNaN(d) ? '' : pad(d.getHours())+':'+pad(d.getMinutes()); };
const dfr = iso => { if(!iso) return '—'; const d = new Date(iso.length===10 ? iso+'T12:00' : iso); return isNaN(d) ? iso : d.toLocaleDateString('fr-FR'); };
const fmt = (n,d=2) => n==null || isNaN(n) ? '—' : n.toFixed(d).replace('.',',');
const pct = n => n==null || isNaN(n) ? '—' : Math.round(n)+' %';
const mean = a => a.length ? a.reduce((x,y)=>x+y,0)/a.length : null;
const num = v => { if(v==null || v==='') return null; if(typeof v==='number') return v; const n = parseFloat(String(v).replace(/[^\d,.-]/g,'').replace(/\s/g,'').replace(',','.')); return isNaN(n) ? null : n; };
const LS = { get(k,d){ try{ const v = localStorage.getItem(k); return v==null ? d : JSON.parse(v); }catch(e){ return d; } }, set(k,v){ try{ localStorage.setItem(k, JSON.stringify(v)); }catch(e){} } };
const CRIT = [
  ['prix','PRIX','Comment évaluez-vous le positionnement du prix par rapport à la clientèle de votre magasin ?', ['Beaucoup trop cher','Trop cher','Acceptable','Bien positionné','Très attractif']],
  ['qualite','QUALITÉ','Comment jugez-vous la qualité globale de l\'article et de ses finitions ?', ['Très mauvaise qualité','Mauvaise qualité','Acceptable','Bonne qualité','Très bonne qualité']],
  ['matiere','MATIÈRE','Comment évaluez-vous la matière, son toucher, son confort et sa qualité perçue ?', ['Très mauvaise matière','Mauvaise matière','Acceptable','Bonne matière','Très bonne matière']],
  ['couleur','COULEUR','Comment jugez-vous le choix et l\'attractivité de la couleur ?', ['Couleur inappropriée','Mauvaises couleurs','Acceptable','Bonnes couleurs','Très bonnes couleurs']]];
const SCALE = ['Très insuffisant','Insuffisant','Moyen','Bon','Excellent'];
const DEF = {topMin:4, topReco:70, flopMax:2.75, flopReco:40, weak:3, minN:1};
const CLS = {top:['TOP','c-top'], mid:['À AMÉLIORER','c-mid'], flop:['FLOP','c-flop'], na:['Trop peu d\'avis','']};
const S = { base:[], over:{}, arts:[], byId:{}, stores:[], settings:{...DEF}, db:null, user:null, dl:null, assets:null, admin:false, uid:null,
  sess:null, list:[], idx:0, mine:new Map(), all:new Map(), demo:false, histAll:false, sort:['avg',-1], pickColl:null };
const status = (m) => { const el = $('#status'); el.textContent = m || ''; el.classList.toggle('hide', !m); };
const loadLib = (() => { const c = {}; return u => c[u] ||= new Promise((ok,ko) => { const s = document.createElement('script'); s.src = u; s.onload = ok; s.onerror = () => { delete c[u]; ko(new Error('lib')); }; document.head.appendChild(s); }); })();
const XLSX_URL = 'https://cdnjs.cloudflare.com/ajax/libs/xlsx/0.18.5/xlsx.full.min.js';
const JSPDF_URL = 'https://cdnjs.cloudflare.com/ajax/libs/jspdf/2.5.1/jspdf.umd.min.js';
const AT_URL = 'https://cdnjs.cloudflare.com/ajax/libs/jspdf-autotable/3.8.2/jspdf.plugin.autotable.min.js';
const thHtml = a => a.thumb ? `<img class="th" src="${esc(a.thumb)}" alt="" loading="lazy">` : a.sp!=null ? `<span class="th" style="background:url(thumbs.jpg) ${-(a.sp%20)*40}px ${-Math.floor(a.sp/20)*44}px/800px 704px no-repeat"></span>` : a.img ? `<img class="th" src="${esc(a.img)}" alt="" loading="lazy">` : '<span class="th"></span>';
const colorTokens = c => String(c||'').toLowerCase().replace(/fushia/g,'fuchsia').split(/\s+et\s+|[-\/+,;&]|\s{2,}/).map(t=>t.trim()).filter(t=>t.length>2 && /[a-z]/.test(t));
function twoStep(btn, label, fn){ if(btn.dataset.arm){ delete btn.dataset.arm; fn(); return; } const old = btn.textContent; btn.dataset.arm = 1; btn.textContent = label; setTimeout(()=>{ if(btn.dataset.arm){ delete btn.dataset.arm; btn.textContent = old; } }, 3500); }

/* ============ Catalogue (BOOK 2026 + modifications de l'équipe Produit) ============ */
function rebuild(){
  const out = [];
  const clean = o => Object.fromEntries(Object.entries(o||{}).filter(([k,v])=>v!=='' && v!=null));
  for(const b of S.base){ const o = S.over[b.id]; if(o && o.deleted) continue; out.push({...b, ...clean(o), id:b.id}); }
  for(const [id,o] of Object.entries(S.over)) if(!S.base.some(b=>b.id===id) && !o.deleted) out.push({actif:true, ...clean(o), id});
  out.forEach(a => { if(a.actif===undefined) a.actif = true; a.pvp = num(a.pvp); });
  S.arts = out; S.byId = Object.fromEntries(out.map(a=>[a.id,a]));
}
const collections = (onlyActive=true) => { const m = new Map(); for(const a of S.arts) if(!onlyActive || a.actif) m.set(a.collection, (m.get(a.collection)||0)+1); return [...m]; };
const familles = () => [...new Set(S.arts.map(a=>a.famille).filter(Boolean))].sort((a,b)=>a.localeCompare(b,'fr'));

/* ============ Démarrage ============ */
const API = String(window.DMT_API || '').trim();
async function api(action, q={}, body=null){
  if(!API) throw {code:'noapi'};
  const ctl = new AbortController(), t = setTimeout(()=>ctl.abort(), 30000);
  try{
    const r = body ? await fetch(API, {method:'POST', headers:{'Content-Type':'text/plain;charset=utf-8'}, body: JSON.stringify({action, ...body}), signal:ctl.signal})
                   : await fetch(API+'?'+new URLSearchParams({action, ...q, t: Date.now()}), {signal:ctl.signal});
    const j = await r.json(); if(!j.ok) throw j; return j;
  }catch(e){ throw (e && e.code) ? e : {code:'reseau'}; } finally{ clearTimeout(t); }
}
async function boot(){
  $('#i-date').value = today();
  try{ const r = await fetch('articles.json'); S.base = await r.json(); }catch(e){ status('Le catalogue n\'a pas pu être chargé. Rechargez la page.'); }
  if(!API){ S.over = LS.get('dmt-over',{}); S.stores = LS.get('dmt-stores',[]); S.admin = true; status('Mode démonstration : l\'application n\'est pas encore reliée à Google Sheets (voir config.js). Les données restent sur cet appareil.'); }
  rebuild(); renderId(); showAdminNav(); route();
  if(API){ try{ await loadConfig(); }catch(e){ status('Connexion à Google Sheets impossible pour le moment. Vérifiez votre connexion internet puis rechargez la page.'); } }
  const k = LS.get('dmt-admin-key',''); if(API && k) await adminLogin(k, true);
  showAdminNav(); route(); flushPending();
}
async function loadConfig(){
  const c = await api('config'); S.over = {}; (c.articles||[]).forEach(a => S.over[a.id] = a);
  S.stores = (c.stores||[]).sort((a,b)=>(a.nom||'').localeCompare(b.nom||'','fr')); S.settings = {...DEF, ...(c.settings||{})};
  checkCampaign(); rebuild(); renderStoreSelect(); if(!S.sess) renderId(); refresh();
}
function clearLocalAnswers(){ try{ Object.keys(localStorage).filter(k=>k.startsWith('dmt-ev-') || k==='dmt-pending').forEach(k=>localStorage.removeItem(k)); }catch(e){} }
function checkCampaign(){ const c = S.settings.campagne; if(c==null) return; const old = LS.get('dmt-camp', null);
  if(old!==null && old!==c){ clearLocalAnswers(); if(S.sess){ S.sess = null; S.mine = new Map(); show('id'); status('Une nouvelle campagne d\'évaluation a démarré : le questionnaire repart de zéro.'); } }
  LS.set('dmt-camp', c); }
async function adminLogin(key, silent){
  try{ const r = await api('all',{key}); S.adminKey = key; S.admin = true; LS.set('dmt-admin-key', key); setAll(r); showAdminNav(); return true; }
  catch(e){ if(!silent) $('#adm-err').textContent = e.code==='key' ? 'Clé incorrecte.' : 'Connexion à Google Sheets impossible. Réessayez.'; if(e.code==='key') LS.set('dmt-admin-key',''); return false; }
}
function setAll(r){ S.all = new Map((r.evals||[]).map(e=>[e.id,e])); if(r.stores) S.stores = r.stores.sort((a,b)=>(a.nom||'').localeCompare(b.nom||'','fr')); S.lastSync = nowISO(); }
async function reloadAll(btn){ if(!S.adminKey) return; if(btn){ btn.disabled = true; btn.textContent = 'Actualisation…'; }
  try{ setAll(await api('all',{key:S.adminKey})); await loadConfig().catch(()=>{}); refresh(); }catch(e){ status('Actualisation impossible ('+(e.code||'connexion')+').'); }
  finally{ if(btn){ btn.disabled = false; btn.textContent = 'Actualiser'; } } }
const showAdminNav = () => $$('.adm').forEach(e=>e.classList.toggle('hide', !S.admin));
setInterval(()=>{ if(S.adminKey && cur()==='dashboard' && !document.hidden) reloadAll(); }, 120000);
$('#adm-form').addEventListener('submit', async e => { e.preventDefault(); const b = $('#adm-go'); b.disabled = true; $('#adm-err').textContent = '';
  if(await adminLogin($('#adm-key').value.trim())) route(); b.disabled = false; });
const cur = () => (location.hash||'#gerante').slice(1);
function route(){
  $('#layer').innerHTML = '';
  let v = cur(); if(!['gerante','dashboard','admin'].includes(v)) v = 'gerante';
  const need = v!=='gerante' && !S.admin;
  ['gerante','dashboard','admin'].forEach(x => $('#v-'+x).classList.toggle('hide', need || x!==v));
  $('#v-login').classList.toggle('hide', !need);
  $$('#nav a').forEach(a => a.toggleAttribute('aria-current', a.dataset.v===v));
  if(need) return;
  if(v==='dashboard') renderDash(); if(v==='admin') renderAdmin();
}
function refresh(){ const v = cur(); if(v==='dashboard') renderDash(); else if(v==='admin') renderAdmin(); else if(!S.sess) renderId(); }
addEventListener('hashchange', route);

/* ============ Espace Gérante : identification ============ */
function renderStoreSelect(){
  const sel = $('#i-store'), free = $('#i-store-free'), memo = LS.get('dmt-id',{});
  if(!S.stores.length){ sel.classList.add('hide'); free.classList.remove('hide'); free.required = true; if(memo.magasin && !free.value) free.value = memo.magasin; $('#i-code-wrap').classList.add('hide'); return; }
  sel.classList.remove('hide'); free.classList.add('hide'); free.required = false;
  const v = sel.value || memo.storeId || '';
  sel.innerHTML = '<option value="">— Choisir votre magasin —</option>' + S.stores.map(s=>`<option value="${esc(s.id)}">${esc(s.nom)} — ${esc(s.ville)}</option>`).join('');
  sel.value = [...sel.options].some(o=>o.value===v) ? v : '';
  const st = S.stores.find(x=>x.id===sel.value); $('#i-code-wrap').classList.toggle('hide', !(st && st.hasCode));
}
function renderId(){
  const memo = LS.get('dmt-id',{});
  if(memo.gerante && !$('#i-gerante').value) $('#i-gerante').value = memo.gerante;
  if(memo.ville && !$('#i-ville').value) $('#i-ville').value = memo.ville;
  renderStoreSelect();
  S.pickColl ||= memo.collection || null;
  $('#i-colls').innerHTML = collections().map(([c,n]) => `<button type="button" class="coll" data-c="${esc(c)}" aria-pressed="${c===S.pickColl}"><b>${esc(c)}</b><small>${n} article${n>1?'s':''}</small></button>`).join('');
}
$('#i-store').addEventListener('change', e => { const s = S.stores.find(x=>x.id===e.target.value); if(s) $('#i-ville').value = s.ville || ''; $('#i-code-wrap').classList.toggle('hide', !(s && s.hasCode)); });
$('#i-colls').addEventListener('click', e => { const b = e.target.closest('.coll'); if(!b) return; S.pickColl = b.dataset.c; $$('#i-colls .coll').forEach(x=>x.setAttribute('aria-pressed', x===b)); });
$('#idform').addEventListener('submit', async e => {
  e.preventDefault();
  const sel = $('#i-store'), useFree = sel.classList.contains('hide');
  const st = useFree ? null : S.stores.find(s=>s.id===sel.value);
  const magasin = useFree ? $('#i-store-free').value.trim() : st && st.nom;
  const ville = $('#i-ville').value.trim(), gerante = $('#i-gerante').value.trim(), code = $('#i-code').value.trim();
  const err = m => { $('#i-err').textContent = m; };
  if(!gerante) return err('Indiquez votre nom.'); if(!magasin) return err('Choisissez votre magasin.'); if(!ville) return err('Indiquez la ville.');
  if(st && st.hasCode && !code) return err('Saisissez le code d\'accès de votre magasin.'); if(!S.pickColl) return err('Choisissez la collection à évaluer.');
  err('');
  const storeId = st ? st.id : slug(magasin+'-'+ville);
  S.sess = { gerante, storeId, magasin, ville, date: $('#i-date').value || today(), collection: S.pickColl, code };
  $('#i-go').disabled = true; $('#i-go').textContent = 'Chargement de vos réponses…';
  try{ await loadMine(storeId); }
  catch(x){ $('#i-go').disabled = false; $('#i-go').textContent = 'Commencer l\'évaluation'; S.sess = null; return err(x.code==='code' ? 'Code d\'accès incorrect pour ce magasin.' : 'Ce magasin n\'est pas reconnu. Rechargez la page et choisissez-le dans la liste.'); }
  LS.set('dmt-id', {...S.sess, code: undefined});
  $('#i-go').disabled = false; $('#i-go').textContent = 'Commencer l\'évaluation';
  S.list = S.arts.filter(a => a.actif && a.collection===S.sess.collection);
  const first = S.list.findIndex(a => !isComplete(S.mine.get(a.id)));
  S.idx = first<0 ? 0 : first;
  show('eval'); renderEval();
  if(API && !S.list.some(a=>isStarted(S.mine.get(a.id)))) api('validate',{},{code, session:{storeId, magasin, ville, gerante, collection:S.sess.collection, statut:'en cours', complets: S.list.filter(a=>isComplete(S.mine.get(a.id))).length, total:S.list.length}}).catch(()=>{});
});
async function loadMine(storeId){
  S.mine = new Map();
  const local = LS.get('dmt-ev-'+storeId, {});
  for(const [k,v] of Object.entries(local)) S.mine.set(v.articleId, v);
  if(API){
    try{
      const r = await api('mine',{store:storeId, code:S.sess.code||''});
      (r.evals||[]).forEach(v => { const l = S.mine.get(v.articleId); if(!l || (v.updatedAt||'') >= (l.updatedAt||'')) S.mine.set(v.articleId, v); });
    }catch(e){ if(e.code==='code' || e.code==='store') throw e; status('Vos réponses enregistrées n\'ont pas pu être relues depuis Google Sheets. Celles de cet appareil sont affichées.'); }
  }
}
const show = w => { $('#g-id').classList.toggle('hide', w!=='id'); $('#g-eval').classList.toggle('hide', w!=='eval'); $('#g-recap').classList.toggle('hide', w!=='recap'); scrollTo(0,0); };
const isComplete = e => !!e && CRIT.every(([k])=>e[k]>=1) && (e.reco==='oui' || e.reco==='non');
const isStarted = e => !!e && (CRIT.some(([k])=>e[k]>=1) || e.reco || e.commentaire || e.prixIdeal);

/* ============ Espace Gérante : fiche article ============ */
function renderEval(){
  const L = S.list, a = L[S.idx]; if(!a){ $('#e-sheet').innerHTML = '<p>Aucun article actif dans cette collection.</p>'; return; }
  const e = S.mine.get(a.id) || {};
  $('#e-coll').textContent = S.sess.collection;
  $('#e-who').textContent = `${S.sess.gerante} · ${S.sess.magasin} (${S.sess.ville}) · ${dfr(S.sess.date)}`;
  renderProgress();
  const other = e.gerante && e.gerante !== S.sess.gerante ? `<p class="note" style="font-size:14px">Cet article a déjà été évalué pour votre magasin par ${esc(e.gerante)} le ${dfr(e.updatedAt)}. Une seule évaluation est conservée par magasin : vos modifications la remplaceront.</p>` : '';
  const specs = [['Famille',a.famille],['Collection',a.collection],['Thème',a.theme],['Prix de vente (PVP)', a.pvp!=null ? fmt(a.pvp,0)+' DH' : 'Non communiqué'],['Matière',a.matiere],['Couleur',a.couleur],['Tailles',a.taille],['Caractéristiques',a.autres]].filter(x=>x[1]);
  $('#e-sheet').innerHTML = `
   <div class="photo" id="e-photo" title="Agrandir">${a.img ? `<img src="${esc(a.img)}" alt="${esc(a.name)}">` : '<div style="aspect-ratio:3/4;display:grid;place-items:center" class="mute">Photo non disponible</div>'}<span class="zoomhint">Agrandir</span></div>
   <div class="pid">
    <span class="ref">${esc(a.ref)} · ${S.idx+1} / ${L.length}</span>
    <h2>${esc(a.name)}</h2>
    <dl class="specs">${specs.map(([k,v])=>`<dt>${k}</dt><dd>${esc(v)}</dd>`).join('')}</dl>
    ${other}
    ${CRIT.map(([k,t,q,sc]) => `<div class="crit"><h3>${t}</h3><p>${q}</p><div class="sc" data-k="${k}" role="radiogroup" aria-label="${t}">${(sc||SCALE).map((l,i)=>`<button type="button" data-v="${i+1}" aria-pressed="${e[k]===i+1}"><b>${i+1}</b><small>${l}</small></button>`).join('')}</div></div>`).join('')}
    <div class="crit"><h3>RECOMMANDATION</h3><p>Recommandez-vous la commercialisation de cet article ?</p><div class="yn"><button type="button" data-v="oui" aria-pressed="${e.reco==='oui'}">Oui</button><button type="button" data-v="non" aria-pressed="${e.reco==='non'}">Non</button></div></div>
    <div class="crit"><label class="f">Quel serait votre prix de vente idéal ? <span class="mute" style="font-weight:400">(facultatif, en DH)</span><input id="e-ideal" type="number" inputmode="decimal" min="0" step="1" value="${e.prixIdeal ?? ''}" placeholder="Ex. 590"></label></div>
    <div class="crit"><label class="f">Commentaire libre<textarea id="e-com" placeholder="Points forts, points faibles, retours clientes…">${esc(e.commentaire||'')}</textarea></label></div>
   </div>`;
  $('#e-prev').disabled = S.idx===0;
  $('#e-next').textContent = S.idx===L.length-1 ? 'Terminer →' : 'Article suivant →';
  $('#e-saved').textContent = e.updatedAt ? 'Enregistré · '+hm(e.updatedAt) : '';
  const sb = $('#e-strip').children[S.idx]; if(sb) sb.scrollIntoView({block:'nearest', inline:'center'});
}
function renderProgress(){
  const L = S.list, done = L.filter(a=>isComplete(S.mine.get(a.id))).length;
  $('#e-progtxt').textContent = `${done} article${done>1?'s':''} évalué${done>1?'s':''} sur ${L.length}`;
  $('#e-prog').style.width = (L.length ? done/L.length*100 : 0)+'%';
  $('#e-strip').innerHTML = L.map((a,i)=>{ const e = S.mine.get(a.id); return `<button type="button" data-i="${i}" class="${isComplete(e)?'ok':isStarted(e)?'part':''}" ${i===S.idx?'aria-current="true"':''} title="${esc(a.ref+' — '+a.name)}">${i+1}</button>`; }).join('');
}
function patch(p){
  const a = S.list[S.idx], prev = S.mine.get(a.id) || {};
  const e = {...prev, ...p, id: S.sess.storeId+'__'+a.id, storeId: S.sess.storeId, magasin: S.sess.magasin, ville: S.sess.ville, gerante: S.sess.gerante, date: S.sess.date,
    articleId: a.id, ref: a.ref, name: a.name, famille: a.famille, collection: a.collection, updatedAt: nowISO(), campagne: S.settings.campagne ?? null };
  e.complete = isComplete(e);
  S.mine.set(a.id, e); renderProgress(); queueSave(e);
}
const timers = {}, chains = {};
function queueSave(e){
  $('#e-saved').textContent = 'Enregistrement…';
  const local = LS.get('dmt-ev-'+e.storeId, {}); local[e.articleId] = e; LS.set('dmt-ev-'+e.storeId, local);
  clearTimeout(timers[e.id]); timers[e.id] = setTimeout(() => writeEval(e.id), 600);
}
function writeEval(id){
  const e = [...S.mine.values()].find(x=>x.id===id); if(!e) return;
  if(!API){ $('#e-saved').textContent = 'Enregistré sur cet appareil (démonstration)'; return; }
  const code = S.sess && S.sess.code || '';
  chains[id] = (chains[id]||Promise.resolve()).then(() => api('save',{},{code, eval:e})).then(() => {
    delPending(id); if(S.list[S.idx] && S.list[S.idx].id===e.articleId) $('#e-saved').textContent = 'Enregistré · '+hm(e.updatedAt);
  }).catch(err => { if(err.code==='campagne'){ delPending(id); $('#e-saved').textContent = 'Une nouvelle campagne a démarré : rechargez la page'; return; } if(err.code==='code' || err.code==='store'){ $('#e-saved').textContent = 'Enregistrement refusé : code magasin incorrect'; return; } addPending({...e, _code:code}); $('#e-saved').textContent = 'Gardé sur cet appareil, envoi dès le retour de la connexion'; });
}
const addPending = e => { const p = LS.get('dmt-pending',{}); p[e.id] = e; LS.set('dmt-pending',p); };
const delPending = id => { const p = LS.get('dmt-pending',{}); if(p[id]){ delete p[id]; LS.set('dmt-pending',p); } };
let flushing = false;
async function flushPending(){ if(!API || flushing) return; flushing = true; const p = LS.get('dmt-pending',{});
  for(const e of Object.values(p)){ const {_code, ...ev} = e; try{ await api('save',{},{code:_code||'', eval:ev}); delPending(e.id); }catch(x){ if(x.code==='code'||x.code==='store'||x.code==='campagne') delPending(e.id); else break; } }
  flushing = false; }
setInterval(flushPending, 30000); addEventListener('online', flushPending);

$('#e-sheet').addEventListener('click', ev => {
  const b = ev.target.closest('button');
  if(ev.target.closest('#e-photo')){ const a = S.list[S.idx]; if(a.img){ $('#layer').innerHTML = `<div class="lb" id="lb"><img src="${esc(a.img)}" alt="${esc(a.name)}"></div>`; $('#lb').onclick = () => $('#layer').innerHTML = ''; } return; }
  if(!b) return;
  const g = b.parentElement;
  if(g.classList.contains('sc')){ const v = +b.dataset.v; [...g.children].forEach(x=>x.setAttribute('aria-pressed', x===b)); patch({[g.dataset.k]: v}); }
  else if(g.classList.contains('yn')){ [...g.children].forEach(x=>x.setAttribute('aria-pressed', x===b)); patch({reco: b.dataset.v}); }
});
$('#e-sheet').addEventListener('input', ev => {
  if(ev.target.id==='e-ideal') patch({prixIdeal: num(ev.target.value)});
  if(ev.target.id==='e-com') patch({commentaire: ev.target.value});
});
const go = i => { S.idx = Math.max(0, Math.min(S.list.length-1, i)); renderEval(); scrollTo({top: $('#g-eval').offsetTop, behavior:'smooth'}); };
$('#e-prev').onclick = () => go(S.idx-1);
$('#e-next').onclick = () => S.idx===S.list.length-1 ? recap() : go(S.idx+1);
$('#e-strip').addEventListener('click', e => { const b = e.target.closest('button'); if(b) go(+b.dataset.i); });
$('#e-change').onclick = () => { S.sess = null; show('id'); renderId(); };
$('#e-recap').onclick = () => recap();
addEventListener('keydown', e => { if($('#g-eval').classList.contains('hide') || /INPUT|TEXTAREA|SELECT/.test(e.target.tagName)) return; if(e.key==='ArrowRight') $('#e-next').click(); if(e.key==='ArrowLeft' && S.idx>0) go(S.idx-1); if(e.key==='Escape') $('#layer').innerHTML=''; });

function recap(){
  const L = S.list, rows = L.map((a,i)=>({a,i,e:S.mine.get(a.id)})), done = rows.filter(r=>isComplete(r.e)).length, miss = rows.filter(r=>!isComplete(r.e));
  $('#r-body').innerHTML = `<h1 style="font-size:clamp(28px,4vw,40px)">Récapitulatif — ${esc(S.sess.collection)}</h1>
   <p class="mute">${esc(S.sess.magasin)} · ${esc(S.sess.gerante)}</p>
   <div class="kpis"><div class="kpi"><b>${done} / ${L.length}</b><span>articles évalués</span></div><div class="kpi"><b>${rows.filter(r=>r.e&&r.e.reco==='oui').length}</b><span>recommandés</span></div><div class="kpi"><b>${rows.filter(r=>r.e&&r.e.reco==='non').length}</b><span>non recommandés</span></div></div>
   ${miss.length ? `<div class="note"><b>${miss.length} article${miss.length>1?'s':''} à compléter</b> (les 4 notes et la recommandation sont nécessaires) :<div style="display:flex;flex-wrap:wrap;gap:6px;margin-top:8px">${miss.map(r=>`<button class="btn sm" data-i="${r.i}">${r.i+1}. ${esc(r.a.name)}</button>`).join('')}</div></div>` : '<div class="note"><b>Toutes les fiches sont complètes. Merci !</b></div>'}
   <div class="scroll" style="margin-top:16px"><table class="t stack"><thead><tr><th>#</th><th>Article</th>${CRIT.map(c=>`<th class="n">${c[1]}</th>`).join('')}<th>Reco.</th><th class="n">Prix idéal</th></tr></thead><tbody>${rows.map(r=>`<tr class="cl" data-i="${r.i}"><td>${r.i+1}</td><td>${esc(r.a.name)}</td>${CRIT.map(([k])=>`<td class="n">${r.e&&r.e[k]||'—'}</td>`).join('')}<td>${r.e&&r.e.reco ? (r.e.reco==='oui'?'Oui':'Non') : '—'}</td><td class="n">${r.e&&r.e.prixIdeal!=null ? fmt(r.e.prixIdeal,0)+' DH':'—'}</td></tr>`).join('')}</tbody></table></div>
   <div style="display:flex;gap:10px;flex-wrap:wrap;margin-top:18px"><button class="btn" id="r-back">← Revenir aux fiches</button><button class="btn pri" id="r-ok">Valider mes évaluations</button></div><p id="r-msg" class="mute" role="status"></p>`;
  show('recap');
  $('#r-body').onclick = ev => { const t = ev.target.closest('[data-i]'); if(t){ show('eval'); go(+t.dataset.i); } };
  $('#r-back').onclick = () => { show('eval'); renderEval(); };
  $('#r-ok').onclick = async () => {
    const msg = $('#r-msg'); msg.textContent = 'Validation en cours…';
    for(const id of Object.keys(timers)){ clearTimeout(timers[id]); writeEval(id); }
    await Promise.all(Object.values(chains)).catch(()=>{});
    if(API) await api('validate',{},{code:S.sess.code||'', session:{storeId:S.sess.storeId, magasin:S.sess.magasin, ville:S.sess.ville, gerante:S.sess.gerante, collection:S.sess.collection, statut: miss.length?'validée partiellement':'validée', complets: done, total: L.length}}).catch(()=>{});
    const pend = Object.keys(LS.get('dmt-pending',{})).length;
    msg.textContent = pend ? `${pend} réponse(s) n'ont pas encore pu être envoyées (connexion). Gardez cette page ouverte ou revenez plus tard : l'envoi reprendra automatiquement.` : `Merci ${S.sess.gerante} ! ${done} évaluation${done>1?'s':''} transmise${done>1?'s':''} à l'équipe Produit. Vous pouvez encore les modifier tant que la collection est ouverte.`;
  };
}

/* ============ Analyse ============ */
function rng(seed){ return () => { seed |= 0; seed = seed + 0x6D2B79F5 | 0; let t = Math.imul(seed ^ seed >>> 15, 1 | seed); t = t + Math.imul(t ^ t >>> 7, 61 | t) ^ t; return ((t ^ t >>> 14) >>> 0) / 4294967296; }; }
let demoCache = null;
function demoEvals(){
  if(demoCache) return demoCache;
  const r = rng(2026), stores = [['Casablanca Maârif','Casablanca'],['Casablanca Anfa','Casablanca'],['Rabat Agdal','Rabat'],['Marrakech Guéliz','Marrakech'],['Fès Ville Nouvelle','Fès'],['Tanger Centre','Tanger'],['Agadir Talborjt','Agadir']];
  const g = () => (r()+r()+r()-1.5)*1.4, out = [];
  const arts = S.arts.filter(a=>a.actif);
  const lat = Object.fromEntries(arts.map(a=>[a.id, {b:3.35+g()*.9, p:g()*.7, q:g()*.5, m:g()*.5, c:g()*.8}]));
  stores.forEach(([nom,ville],si) => { const sev = g()*.4; arts.forEach(a => { if(r()<.18) return; const L = lat[a.id], cl = x => Math.max(1, Math.min(5, Math.round(x)));
    const e = {storeId:'demo-'+si, magasin:nom, ville, gerante:'Gérante démo '+(si+1), date:today(), articleId:a.id, ref:a.ref, name:a.name, famille:a.famille, collection:a.collection,
      prix:cl(L.b+L.p+sev+g()*.8), qualite:cl(L.b+L.q+sev+g()*.7), matiere:cl(L.b+L.m+sev+g()*.7), couleur:cl(L.b+L.c+sev+g()*.9), commentaire:'', updatedAt:nowISO()};
    const m = (e.prix+e.qualite+e.matiere+e.couleur)/4; e.reco = m+g()*.9 >= 3.3 ? 'oui' : 'non'; e.complete = true;
    if(a.pvp) e.prixIdeal = Math.round(a.pvp*(0.8+e.prix*0.05)/10)*10;
    if(r()<.15) e.commentaire = ['Très demandé par nos clientes.','Finitions à revoir au niveau des manches.','La couleur claire se salit vite en vitrine.','Bon rapport qualité-prix.','Tissu un peu fin pour la saison.','Coupe appréciée, prévoir plus de grandes tailles.'][Math.floor(r()*6)];
    out.push(e); }); });
  return demoCache = out;
}
function filtered(){
  const src = S.demo ? demoEvals() : [...S.all.values()];
  const fc = $('#f-coll').value, ff = $('#f-fam').value, fs = $('#f-store').value, fv = $('#f-ville').value, q = $('#f-q').value.trim().toLowerCase();
  return src.filter(e => { const a = S.byId[e.articleId] || e;
    return (!fc || a.collection===fc) && (!ff || a.famille===ff) && (!fs || e.storeId===fs) && (!fv || e.ville===fv) && (!q || (a.name+' '+a.ref).toLowerCase().includes(q)); });
}
function classify(s){ const P = S.settings; if(s.n < P.minN) return 'na'; if(s.avg >= P.topMin && s.reco >= P.topReco) return 'top'; if(s.avg < P.flopMax || s.reco < P.flopReco) return 'flop'; return 'mid'; }
function analyse(evs){
  const comp = evs.filter(e=>e.complete), by = new Map();
  for(const e of comp){ let s = by.get(e.articleId); if(!s){ const a = S.byId[e.articleId] || {id:e.articleId, ref:e.ref, name:e.name, famille:e.famille, collection:e.collection}; s = {a, ev:[], stores:new Set()}; by.set(e.articleId, s); } s.ev.push(e); s.stores.add(e.storeId); }
  const arts = [...by.values()].map(s => { const o = {a:s.a, n:s.ev.length, ev:s.ev}; CRIT.forEach(([k])=>o[k]=mean(s.ev.map(e=>e[k]))); o.avg = mean(CRIT.map(([k])=>o[k])); o.reco = s.ev.filter(e=>e.reco==='oui').length/s.ev.length*100;
    const ids = s.ev.map(e=>e.prixIdeal).filter(v=>v!=null && v>0); o.ideal = ids.length ? mean(ids) : null; o.potentiel = (o.avg/5*0.6 + o.reco/100*0.4)*100; o.cls = classify(o);
    o.weakest = CRIT.map(([k,t])=>[t,o[k]]).sort((x,y)=>x[1]-y[1])[0]; return o; }).sort((x,y)=>y.avg-x.avg || y.reco-x.reco);
  arts.forEach((o,i)=>o.rank=i+1);
  const crit = CRIT.map(([k,t])=>[t, mean(comp.map(e=>e[k]))]);
  const group = (key) => { const m = new Map(); for(const e of comp){ const kv = key(e); if(!kv) continue; let g = m.get(kv); if(!g){ g = {k:kv, ev:[], arts:new Set(), stores:new Set()}; m.set(kv,g); } g.ev.push(e); g.arts.add(e.articleId); g.stores.add(e.storeId); }
    return [...m.values()].map(g=>{ const o = {k:g.k, n:g.ev.length, na:g.arts.size, ns:g.stores.size}; CRIT.forEach(([k])=>o[k]=mean(g.ev.map(e=>e[k]))); o.avg = mean(CRIT.map(([k])=>o[k])); o.reco = g.ev.filter(e=>e.reco==='oui').length/g.ev.length*100; o.ville = g.ev[0].ville; o.magasin = g.ev[0].magasin; return o; }).sort((x,y)=>y.avg-x.avg); };
  const fam = group(e => (S.byId[e.articleId]||e).famille), store = group(e => e.storeId), ville = group(e => e.ville);
  const cm = new Map(); for(const e of comp){ for(const t of new Set(colorTokens((S.byId[e.articleId]||{}).couleur))){ const g = cm.get(t) || []; g.push(e.couleur); cm.set(t,g); } }
  const colors = [...cm].filter(([,v])=>v.length>=2).map(([k,v])=>({k, n:v.length, avg:mean(v)})).sort((x,y)=>y.avg-x.avg || y.n-x.n);
  const all = comp.length ? mean(comp.map(e=>(e.prix+e.qualite+e.matiere+e.couleur)/4)) : null, reco = comp.length ? comp.filter(e=>e.reco==='oui').length/comp.length*100 : null;
  return {evs, comp, arts, crit, fam, store, ville, colors, all, reco, stores: new Set(comp.map(e=>e.storeId)).size};
}
function synthesis(R){
  const P = S.settings, ok = R.arts.filter(o=>o.cls!=='na'), nm = o => `${o.a.name} (${o.a.ref})`;
  const priceIssue = ok.filter(o => o.prix < P.weak || (o.ideal && o.a.pvp && o.ideal < o.a.pvp*0.9)).sort((x,y)=>x.prix-y.prix);
  const qm = ok.filter(o => o.qualite < P.weak || o.matiere < P.weak).sort((x,y)=>Math.min(x.qualite,x.matiere)-Math.min(y.qualite,y.matiere));
  const rew = ok.filter(o => o.cls==='mid' || o.cls==='flop').sort((x,y)=>x.avg-y.avg);
  return [
    ['Articles les mieux appréciés', ok.slice(0,5).map(o=>`${nm(o)} — ${fmt(o.avg)}/5, ${pct(o.reco)} de recommandation`)],
    ['Meilleur potentiel commercial', [...ok].sort((x,y)=>y.potentiel-x.potentiel).slice(0,5).map(o=>`${nm(o)} — indice ${Math.round(o.potentiel)}/100`), 'Indice = 60 % note moyenne + 40 % taux de recommandation'],
    ['Articles avec un problème de prix', priceIssue.slice(0,8).map(o=>`${nm(o)} — prix ${fmt(o.prix)}/5${o.ideal && o.a.pvp ? `, prix idéal ${fmt(o.ideal,0)} DH pour un PVP de ${fmt(o.a.pvp,0)} DH` : ''}`), priceIssue.length>8 ? `+ ${priceIssue.length-8} autres` : ''],
    ['Faiblesses de qualité ou de matière', qm.slice(0,8).map(o=>`${nm(o)} — qualité ${fmt(o.qualite)}, matière ${fmt(o.matiere)}`), qm.length>8 ? `+ ${qm.length-8} autres` : ''],
    ['Couleurs les plus appréciées', R.colors.slice(0,6).map(c=>`${c.k.charAt(0).toUpperCase()+c.k.slice(1)} — ${fmt(c.avg)}/5 (${c.n} avis)`), R.colors.length>3 ? 'Moins appréciées : '+R.colors.slice(-3).reverse().map(c=>`${c.k} ${fmt(c.avg)}`).join(', ') : ''],
    ['Articles à retravailler', rew.slice(0,8).map(o=>`${nm(o)} — ${CLS[o.cls][0]}, point faible : ${o.weakest[0].toLowerCase()} ${fmt(o.weakest[1])}`), rew.length>8 ? `+ ${rew.length-8} autres` : ''],
    ['Recommandés pour la validation finale', ok.filter(o=>o.cls==='top').slice(0,12).map(o=>`${nm(o)} — ${fmt(o.avg)}/5, ${pct(o.reco)}`), (()=>{ const n = ok.filter(o=>o.cls==='top').length; return n>12 ? `${n} articles TOP au total` : ''; })()]];
}

/* ============ Tableau de bord ============ */
function fillSel(sel, first, items){ const v = sel.value; sel.innerHTML = `<option value="">${first}</option>` + items.map(([val,lab])=>`<option value="${esc(val)}">${esc(lab)}</option>`).join(''); if([...sel.options].some(o=>o.value===v)) sel.value = v; }
const scoreColor = v => v==null ? 'transparent' : `hsl(${Math.round((v-1)/4*130)} 55% ${v>2.2&&v<3.6?40:36}%)`;
let R = null;
function renderDash(){
  const src = S.demo ? demoEvals() : [...S.all.values()];
  fillSel($('#f-coll'),'Toutes les collections', collections(false).map(([c])=>[c,c]));
  fillSel($('#f-fam'),'Toutes les familles', familles().map(f=>[f,f]));
  const st = new Map(); src.forEach(e=>st.set(e.storeId, `${e.magasin} — ${e.ville}`)); fillSel($('#f-store'),'Tous les magasins', [...st].sort((a,b)=>a[1].localeCompare(b[1],'fr')));
  fillSel($('#f-ville'),'Toutes les villes', [...new Set(src.map(e=>e.ville))].sort().map(v=>[v,v]));
  $('#d-demo').classList.toggle('hide', !S.demo);
  R = analyse(filtered());
  const c = {top:0, mid:0, flop:0}; R.arts.forEach(o=>{ if(c[o.cls]!=null) c[o.cls]++; });
  const nArt = S.arts.filter(a=>a.actif && (!$('#f-coll').value || a.collection===$('#f-coll').value)).length;
  $('#d-subtitle').textContent = `${R.comp.length} évaluations complètes · ${R.stores} magasin${R.stores>1?'s':''} · mis à jour à ${hm(nowISO())}`;
  $('#d-kpis').innerHTML = [[R.comp.length,'évaluations complètes'],[R.stores,'magasins participants'],[`${R.arts.length}<small style="font-size:.5em"> / ${nArt}</small>`,'articles évalués'],[fmt(R.all),'note moyenne / 5'],[pct(R.reco),'recommandations positives'],[c.top,'articles TOP'],[c.mid,'à améliorer'],[c.flop,'articles FLOP']]
    .map(([v,l])=>`<div class="kpi"><b>${v}</b><span>${l}</span></div>`).join('');
  const empty = !R.comp.length; $('#d-empty').classList.toggle('hide', !empty); $('#d-body').classList.toggle('hide', empty); if(empty) return;
  $('#d-syn').innerHTML = synthesis(R).map(([t,items,note])=>`<article><h4>${esc(t)}</h4>${items.length ? `<ul>${items.map(i=>`<li>${esc(i)}</li>`).join('')}</ul>` : '<p class="mute" style="margin:0;font-size:14px">Aucun article concerné.</p>'}${note?`<p class="mute" style="font-size:12.5px;margin:6px 0 0">${esc(note)}</p>`:''}</article>`).join('');
  const rankRow = (o,i) => `<div class="rank" data-id="${esc(o.a.id)}"><span class="i">${i+1}</span>${thHtml(o.a)}<span><b>${esc(o.a.name)}</b><br><small class="mute">${esc(o.a.ref)} · ${esc(o.a.famille||'')} · ${o.n} avis · ${pct(o.reco)} reco.</small></span><span class="tag ${CLS[o.cls][1]}">${fmt(o.avg)}</span></div>`;
  $('#d-top').innerHTML = R.arts.slice(0,10).map(rankRow).join('');
  $('#d-flop').innerHTML = [...R.arts].reverse().slice(0,10).map(rankRow).join('');
  $('#d-crit').innerHTML = R.crit.map(([t,v])=>`<div class="bar"><span class="l">${t}</span><span class="t"><i class="c-g" style="width:${v/5*100}%"></i></span><span class="v">${fmt(v)}</span></div>`).join('');
  $('#d-colors').innerHTML = R.colors.slice(0,8).map(c=>`<div class="bar"><span class="l">${esc(c.k.charAt(0).toUpperCase()+c.k.slice(1))} <small class="mute">(${c.n})</small></span><span class="t"><i class="c-gold" style="width:${c.avg/5*100}%"></i></span><span class="v">${fmt(c.avg)}</span></div>`).join('') || '<p class="mute" style="font-size:14px">Pas encore assez d\'avis.</p>';
  const hist = S.histAll ? R.arts : R.arts.slice(0,25);
  $('#d-hist').innerHTML = hist.map(o=>`<div class="bar" data-id="${esc(o.a.id)}" style="cursor:pointer"><span class="l" title="${esc(o.a.name)}">${esc(o.a.name)}</span><span class="t"><i class="${CLS[o.cls][1]||'c-g'}" style="width:${o.avg/5*100}%"></i></span><span class="v">${fmt(o.avg)}</span></div>`).join('');
  $('#d-hist-more').classList.toggle('hide', R.arts.length<=25); $('#d-hist-more').textContent = S.histAll ? 'Afficher les 25 premiers' : `Voir les ${R.arts.length} articles`;
  const rs = $('#d-radar-sel'), rv = rs.value; rs.innerHTML = R.arts.map(o=>`<option value="${esc(o.a.id)}">${esc(o.a.name)} — ${fmt(o.avg)}</option>`).join(''); if(R.arts.some(o=>o.a.id===rv)) rs.value = rv; drawRadar();
  $('#d-fam').innerHTML = `<thead><tr><th>Famille</th><th class="n">Articles</th><th class="n">Avis</th>${CRIT.map(c=>`<th class="n">${c[1]}</th>`).join('')}<th class="n">Moy.</th><th class="n">Reco.</th></tr></thead><tbody>${R.fam.map(f=>`<tr><td>${esc(f.k)}</td><td class="n">${f.na}</td><td class="n">${f.n}</td>${CRIT.map(([k])=>`<td class="n">${fmt(f[k],1)}</td>`).join('')}<td class="n"><b>${fmt(f.avg)}</b></td><td class="n">${pct(f.reco)}</td></tr>`).join('')}</tbody>`;
  $('#d-store').innerHTML = `<thead><tr><th>Magasin</th><th>Ville</th><th class="n">Articles notés</th><th class="n">Moy. attribuée</th><th class="n">Reco.</th></tr></thead><tbody>${R.store.map(s=>`<tr><td>${esc(s.magasin)}</td><td>${esc(s.ville)}</td><td class="n">${s.n}</td><td class="n"><b>${fmt(s.avg)}</b></td><td class="n">${pct(s.reco)}</td></tr>`).join('')}</tbody>`;
  $('#d-ville').innerHTML = '<b style="font-size:14px">Par ville</b>' + R.ville.map(v=>`<div class="bar"><span class="l">${esc(v.k)} <small class="mute">(${v.ns} mag.)</small></span><span class="t"><i class="c-gold" style="width:${v.avg/5*100}%"></i></span><span class="v">${fmt(v.avg)}</span></div>`).join('');
  const cols = [...R.arts].sort((x,y)=>y.n-x.n).slice(0,40).sort((x,y)=>y.avg-x.avg), cell = new Map(); R.comp.forEach(e=>cell.set(e.storeId+'|'+e.articleId, (e.prix+e.qualite+e.matiere+e.couleur)/4));
  $('#d-hm').innerHTML = `<thead><tr><th></th>${cols.map(o=>`<th class="v" title="${esc(o.a.name)}">${esc(o.a.name.length>18?o.a.name.slice(0,17)+'…':o.a.name)}</th>`).join('')}<th class="v">Moyenne magasin</th></tr></thead><tbody>${R.store.map(s=>`<tr><th style="text-align:right">${esc(s.magasin)}</th>${cols.map(o=>{ const v = cell.get(s.k+'|'+o.a.id); return `<td style="background:${scoreColor(v)}" title="${esc(s.magasin+' · '+o.a.name)}">${v==null?'':fmt(v,1)}</td>`; }).join('')}<td style="background:${scoreColor(s.avg)}">${fmt(s.avg,1)}</td></tr>`).join('')}</tbody>`;
  renderTable();
}
const TCOLS = [['rank','#',1],['img','',0],['ref','Réf.',0],['name','Article',0],['famille','Famille',0],['n','Gérantes',1],['prix','Prix',1],['qualite','Qualité',1],['matiere','Matière',1],['couleur','Couleur',1],['avg','Moyenne',1],['reco','% reco.',1],['ideal','Prix idéal',1],['pvp','PVP',1],['cls','Classe',0]];
function renderTable(){
  const [k,d] = S.sort, val = o => ({ref:o.a.ref, name:o.a.name, famille:o.a.famille, pvp:o.a.pvp, cls:['top','mid','flop','na'].indexOf(o.cls)}[k] ?? o[k]);
  const rows = [...R.arts].sort((x,y)=>{ const a = val(x), b = val(y); if(a==null) return 1; if(b==null) return -1; return (typeof a==='string' ? a.localeCompare(b,'fr') : a-b)*d; });
  $('#d-table').innerHTML = `<thead><tr>${TCOLS.map(([c,l,n])=>`<th data-k="${c}" class="${n?'n':''}">${l}${S.sort[0]===c?(S.sort[1]>0?' ▲':' ▼'):''}</th>`).join('')}</tr></thead><tbody>${rows.map(o=>`<tr class="cl" data-id="${esc(o.a.id)}"><td class="n">${o.rank}</td><td>${thHtml(o.a)}</td><td>${esc(o.a.ref)}</td><td>${esc(o.a.name)}</td><td>${esc(o.a.famille||'')}</td><td class="n">${o.n}</td>${CRIT.map(([c])=>`<td class="n">${fmt(o[c],1)}</td>`).join('')}<td class="n"><b>${fmt(o.avg)}</b></td><td class="n">${pct(o.reco)}</td><td class="n">${o.ideal?fmt(o.ideal,0)+' DH':'—'}</td><td class="n">${o.a.pvp!=null?fmt(o.a.pvp,0)+' DH':'—'}</td><td>${o.cls==='na'?'<small class="mute">—</small>':`<span class="tag ${CLS[o.cls][1]}">${CLS[o.cls][0]}</span>`}</td></tr>`).join('')}</tbody>`;
}
$('#d-table').addEventListener('click', e => { const th = e.target.closest('th[data-k]'); if(th && th.dataset.k!=='img'){ const k = th.dataset.k; S.sort = [k, S.sort[0]===k ? -S.sort[1] : (['ref','name','famille','rank','cls'].includes(k)?1:-1)]; renderTable(); } });
const radarSvg = $('#d-radar');
function drawRadar(){
  if(!R || !R.arts.length) return; const o = R.arts.find(x=>x.a.id===$('#d-radar-sel').value) || R.arts[0];
  const W = radarSvg.clientWidth, H = radarSvg.clientHeight, cx = W/2, cy = H/2+4, rad = Math.min(W/2-95, H/2-34), ang = i => -Math.PI/2 + i*Math.PI/2;
  const P = (v,i) => [cx+Math.cos(ang(i))*rad*v/5, cy+Math.sin(ang(i))*rad*v/5];
  const poly = vals => vals.map((v,i)=>P(v||0,i).join(',')).join(' ');
  const avgv = R.crit.map(c=>c[1]), vals = CRIT.map(([k])=>o[k]);
  let s = `<svg viewBox="0 0 ${W} ${H}">`;
  for(let l=1;l<=5;l++) s += `<polygon points="${poly([l,l,l,l])}" fill="none" stroke="var(--line)"/>`;
  CRIT.forEach((c,i)=>{ const [x,y] = P(5,i), [lx,ly] = P(5.45,i), anc = i===1?'start':i===3?'end':'middle'; s += `<line x1="${cx}" y1="${cy}" x2="${x}" y2="${y}" stroke="var(--line)"/><text x="${lx}" y="${ly+(i===0?-2:i===2?12:4)}" text-anchor="${anc}" font-size="12.5" font-weight="600" fill="var(--ink)">${c[1]} ${fmt(vals[i],1)}</text>`; });
  s += `<polygon points="${poly(avgv)}" fill="none" stroke="var(--mute)" stroke-dasharray="4 3" stroke-width="1.5"/><polygon points="${poly(vals)}" fill="var(--gold)" fill-opacity=".28" stroke="var(--gold)" stroke-width="2.5"/>`;
  vals.forEach((v,i)=>{ const [x,y] = P(v||0,i); s += `<circle cx="${x}" cy="${y}" r="4" fill="var(--gold)"/>`; });
  radarSvg.innerHTML = s+'</svg>';
}
const radarRO = new ResizeObserver(drawRadar); radarRO.observe(radarSvg);
$('#d-radar-sel').onchange = drawRadar;
$('#d-hist-more').onclick = () => { S.histAll = !S.histAll; renderDash(); };
$('#d-filters').addEventListener('input', e => { if(e.target.id==='f-demo'){ S.demo = e.target.checked; } renderDash(); });
$('#v-dashboard').addEventListener('click', e => { const t = e.target.closest('[data-id]'); if(t && !e.target.closest('select')) drawer(t.dataset.id); });
function drawer(id){
  const o = R && R.arts.find(x=>x.a.id===id); if(!o) return; const a = o.a;
  $('#layer').innerHTML = `<div class="scrim" id="dr-x"></div><aside class="drawer" role="dialog" aria-label="${esc(a.name)}">
   <button class="btn sm" id="dr-c" style="float:right">Fermer</button><span class="ref">${esc(a.ref)}</span><h2 style="font-size:28px">${esc(a.name)}</h2>
   <p class="mute" style="margin:4px 0 12px">${esc(a.famille||'')} · ${esc(a.collection||'')} · ${a.pvp!=null?fmt(a.pvp,0)+' DH':'PVP non renseigné'}</p>
   ${a.img?`<img src="${esc(a.img)}" alt="" style="width:100%;border-radius:12px;background:var(--soft)">`:''}
   <div class="kpis"><div class="kpi"><b>${fmt(o.avg)}</b><span>moyenne · rang ${o.rank}</span></div><div class="kpi"><b>${pct(o.reco)}</b><span>recommandent</span></div><div class="kpi"><b>${o.n}</b><span>gérantes</span></div></div>
   <div class="bars">${CRIT.map(([k,t])=>`<div class="bar"><span class="l">${t}</span><span class="t"><i class="c-g" style="width:${o[k]/5*100}%"></i></span><span class="v">${fmt(o[k])}</span></div>`).join('')}</div>
   <h3 style="font-size:20px;margin-top:18px">Avis des magasins</h3>
   ${o.ev.sort((x,y)=>(x.magasin||'').localeCompare(y.magasin||'','fr')).map(e=>`<div class="cm"><b>${esc(e.magasin)}</b> <span class="mute">${esc(e.ville)} · ${esc(e.gerante)}</span><br>Prix ${e.prix} · Qualité ${e.qualite} · Matière ${e.matiere} · Couleur ${e.couleur} · <b>${e.reco==='oui'?'Recommande':'Ne recommande pas'}</b>${e.prixIdeal?` · prix idéal ${fmt(e.prixIdeal,0)} DH`:''}${e.commentaire?`<br><i>« ${esc(e.commentaire)} »</i>`:''}</div>`).join('')}
  </aside>`;
  const close = () => $('#layer').innerHTML = ''; $('#dr-x').onclick = close; $('#dr-c').onclick = close; $('#dr-c').focus();
}

/* ============ Exports ============ */
async function saveFile(filename, data, btn){
  try{ const u = URL.createObjectURL(new Blob([data])); const l = document.createElement('a'); l.href = u; l.download = filename; document.body.appendChild(l); l.click(); l.remove(); setTimeout(()=>URL.revokeObjectURL(u), 4000); }
  catch(e){ status('Le fichier n\'a pas pu être enregistré.'); }
}
const filterLabel = () => ['f-coll','f-fam','f-store','f-ville'].map(id=>{ const s = $('#'+id); return s.value ? s.options[s.selectedIndex].text : ''; }).concat($('#f-q').value?['« '+$('#f-q').value+' »']:[]).filter(Boolean).join(' · ') || 'Aucun filtre (toutes les évaluations)';
const stamp = () => today();
function evalRows(evs){ return evs.map(e=>{ const a = S.byId[e.articleId] || e; return {'Date':e.date, 'Gérante':e.gerante, 'Magasin':e.magasin, 'Ville':e.ville, 'Collection':a.collection, 'Référence':a.ref, 'Désignation':a.name, 'Famille':a.famille, 'PVP (DH)':a.pvp ?? '', 'Prix':e.prix ?? '', 'Qualité':e.qualite ?? '', 'Matière':e.matiere ?? '', 'Couleur':e.couleur ?? '', 'Moyenne':e.complete ? +((e.prix+e.qualite+e.matiere+e.couleur)/4).toFixed(2) : '', 'Recommandation':e.reco==='oui'?'Oui':e.reco==='non'?'Non':'', 'Prix idéal (DH)':e.prixIdeal ?? '', 'Commentaire':e.commentaire || '', 'Fiche complète':e.complete?'Oui':'Non', 'Dernière mise à jour':e.updatedAt ? new Date(e.updatedAt).toLocaleString('fr-FR') : ''}; }); }
const sheet = (rows, widths) => { const ws = XLSX.utils.json_to_sheet(rows); if(rows.length) ws['!cols'] = Object.keys(rows[0]).map(k=>({wch: Math.min(48, Math.max(8, (widths&&widths[k]) || k.length+2, ...rows.slice(0,200).map(r=>String(r[k]??'').length+1)))})); return ws; };
$('#x-resp').onclick = async e => { const b = e.currentTarget; try{ await loadLib(XLSX_URL); }catch(x){ return status('La bibliothèque Excel n\'a pas pu être chargée.'); }
  const wb = XLSX.utils.book_new(); XLSX.utils.book_append_sheet(wb, sheet(evalRows(filtered())), 'Réponses'); XLSX.utils.book_append_sheet(wb, sheet([{'Filtres':filterLabel(), 'Export du':stamp(), 'Données':S.demo?'FICTIVES (aperçu)':'Réelles'}]), 'Infos');
  saveFile(`DIAMANTINE_reponses_${stamp()}.xlsx`, XLSX.write(wb,{type:'array',bookType:'xlsx'}), b); };
$('#x-syn').onclick = async e => { const b = e.currentTarget; try{ await loadLib(XLSX_URL); }catch(x){ return status('La bibliothèque Excel n\'a pas pu être chargée.'); }
  const wb = XLSX.utils.book_new(), r = R, P = S.settings;
  XLSX.utils.book_append_sheet(wb, sheet(r.arts.map(o=>({'Rang':o.rank,'Référence':o.a.ref,'Désignation':o.a.name,'Famille':o.a.famille,'Collection':o.a.collection,'Nb gérantes':o.n,'Prix':+o.prix.toFixed(2),'Qualité':+o.qualite.toFixed(2),'Matière':+o.matiere.toFixed(2),'Couleur':+o.couleur.toFixed(2),'Moyenne':+o.avg.toFixed(2),'% recommandation':Math.round(o.reco),'Prix idéal moyen':o.ideal?Math.round(o.ideal):'','PVP':o.a.pvp ?? '','Potentiel /100':Math.round(o.potentiel),'Point faible':o.weakest[0],'Classification':CLS[o.cls][0]}))), 'Articles');
  XLSX.utils.book_append_sheet(wb, sheet(r.crit.map(([t,v])=>({'Critère':t,'Note moyenne':+(v||0).toFixed(2)}))), 'Critères');
  const g = (rows,first) => rows.map(x=>({[first]:x.k==null?'':x.magasin&&first==='Magasin'?x.magasin:x.k, ...(first==='Magasin'?{'Ville':x.ville}:{}), 'Évaluations':x.n, 'Articles':x.na, 'Prix':+x.prix.toFixed(2),'Qualité':+x.qualite.toFixed(2),'Matière':+x.matiere.toFixed(2),'Couleur':+x.couleur.toFixed(2),'Moyenne':+x.avg.toFixed(2),'% recommandation':Math.round(x.reco)}));
  XLSX.utils.book_append_sheet(wb, sheet(g(r.fam,'Famille')), 'Familles'); XLSX.utils.book_append_sheet(wb, sheet(g(r.store,'Magasin')), 'Magasins'); XLSX.utils.book_append_sheet(wb, sheet(g(r.ville,'Ville')), 'Villes');
  XLSX.utils.book_append_sheet(wb, sheet(r.colors.map(c=>({'Couleur':c.k,'Avis':c.n,'Note couleur moyenne':+c.avg.toFixed(2)}))), 'Couleurs');
  const syn = []; synthesis(r).forEach(([t,items,note])=>{ syn.push({'Question':t,'Réponse':items.length?items[0]:'Aucun article concerné'}); items.slice(1).forEach(i=>syn.push({'Question':'','Réponse':i})); if(note) syn.push({'Question':'','Réponse':note}); });
  syn.push({'Question':'','Réponse':''}, {'Question':'Filtres','Réponse':filterLabel()}, {'Question':'Règles','Réponse':`TOP : moyenne ≥ ${P.topMin} et reco ≥ ${P.topReco} % · FLOP : moyenne < ${P.flopMax} ou reco < ${P.flopReco} %`}, {'Question':'Données','Réponse':S.demo?'FICTIVES (aperçu)':'Réelles'});
  XLSX.utils.book_append_sheet(wb, sheet(syn,{'Réponse':90}), 'Synthèse');
  saveFile(`DIAMANTINE_synthese_${stamp()}.xlsx`, XLSX.write(wb,{type:'array',bookType:'xlsx'}), b); };
const pdfTxt = s => String(s ?? '').replace(/[—–]/g,'-').replace(/[«»]/g,'"').replace(/[’]/g,"'").replace(/…/g,'...').replace(/≥/g,'>=').replace(/[^\x20-\xFF\n]/g,'');
$('#x-pdf').onclick = async e => { const b = e.currentTarget;
  try{ await loadLib(JSPDF_URL); await loadLib(AT_URL); }catch(x){ return status('La bibliothèque PDF n\'a pas pu être chargée.'); }
  const { jsPDF } = window.jspdf, d = new jsPDF({unit:'mm', format:'a4'}), r = R, G = [138,101,52], O = [200,160,105], W = 210;
  let y = 0;
  const head = t => { if(y > 250){ d.addPage(); y = 18; } d.setFont('helvetica','bold'); d.setFontSize(13); d.setTextColor(...G); d.text(pdfTxt(t), 14, y); y += 2; d.setDrawColor(...O); d.line(14, y, 196, y); y += 6; d.setTextColor(30); d.setFont('helvetica','normal'); d.setFontSize(9.5); };
  d.setFillColor(...G); d.rect(0,0,W,34,'F'); d.setTextColor(255); d.setFont('helvetica','bold'); d.setFontSize(22); d.text('DIAMANTINE', 14, 16); d.setFont('helvetica','normal'); d.setFontSize(11); d.text(pdfTxt('Rapport d\'analyse — évaluation des articles par les gérantes'), 14, 25);
  d.setFontSize(9); d.text(pdfTxt(`Édité le ${new Date().toLocaleDateString('fr-FR')}`), 196, 25, {align:'right'});
  y = 42; d.setTextColor(60); d.setFontSize(9); d.text(d.splitTextToSize(pdfTxt('Périmètre : '+filterLabel()+(S.demo?' — DONNÉES FICTIVES (aperçu)':'')), 182), 14, y); y += 8;
  const c = {top:0,mid:0,flop:0}; r.arts.forEach(o=>{ if(c[o.cls]!=null) c[o.cls]++; });
  const k = [[r.comp.length,'évaluations'],[r.stores,'magasins'],[r.arts.length,'articles évalués'],[fmt(r.all),'note moyenne /5'],[pct(r.reco),'recommandation'],[`${c.top} / ${c.mid} / ${c.flop}`,'TOP / À amél. / FLOP']];
  k.forEach(([v,l],i)=>{ const x = 14+i*30.5; d.setFillColor(246,243,238); d.roundedRect(x, y, 28.5, 18, 2, 2, 'F'); d.setTextColor(...G); d.setFont('helvetica','bold'); d.setFontSize(12); d.text(pdfTxt(String(v)), x+3, y+8); d.setFont('helvetica','normal'); d.setFontSize(7.5); d.setTextColor(90); d.text(pdfTxt(l), x+3, y+14); });
  y += 26; head('Note moyenne par critère');
  r.crit.forEach(([t,v])=>{ d.setTextColor(30); d.text(pdfTxt(t), 14, y+3.5); d.setFillColor(238,234,228); d.rect(42, y, 130, 5, 'F'); d.setFillColor(...G); d.rect(42, y, 130*(v||0)/5, 5, 'F'); d.text(fmt(v), 176, y+3.8); y += 8; }); y += 4;
  head('Synthèse et aide à la décision');
  synthesis(r).forEach(([t,items,note])=>{ if(y > 265){ d.addPage(); y = 18; } d.setFont('helvetica','bold'); d.setTextColor(...G); d.text(pdfTxt(t), 14, y); y += 5; d.setFont('helvetica','normal'); d.setTextColor(30);
    (items.length?items:['Aucun article concerné.']).concat(note?[note]:[]).forEach(i=>{ const L = d.splitTextToSize(pdfTxt('• '+i), 178); if(y + L.length*4.2 > 285){ d.addPage(); y = 18; } d.text(L, 17, y); y += L.length*4.2; }); y += 3; });
  const tbl = (title, h, body, opt={}) => { head(title); d.autoTable({startY:y, head:[h], body:body.map(row=>row.map(pdfTxt)), theme:'grid', styles:{fontSize:8, cellPadding:1.6}, headStyles:{fillColor:G, textColor:255}, alternateRowStyles:{fillColor:[248,246,242]}, margin:{left:14,right:14}, ...opt}); y = d.lastAutoTable.finalY + 10; };
  const ar = o => [o.rank, o.a.ref, o.a.name, o.a.famille||'', o.n, fmt(o.prix,1), fmt(o.qualite,1), fmt(o.matiere,1), fmt(o.couleur,1), fmt(o.avg), pct(o.reco), CLS[o.cls][0]];
  const AH = ['#','Réf.','Article','Famille','Avis','Prix','Qual.','Mat.','Coul.','Moy.','Reco','Classe'];
  tbl('TOP 10', AH, r.arts.slice(0,10).map(ar)); tbl('FLOP 10', AH, [...r.arts].reverse().slice(0,10).map(ar));
  tbl('Comparaison par famille', ['Famille','Articles','Avis','Prix','Qual.','Mat.','Coul.','Moy.','Reco'], r.fam.map(f=>[f.k,f.na,f.n,fmt(f.prix,1),fmt(f.qualite,1),fmt(f.matiere,1),fmt(f.couleur,1),fmt(f.avg),pct(f.reco)]));
  tbl('Classement par magasin', ['Magasin','Ville','Avis','Moy. attribuée','Reco'], r.store.map(s=>[s.magasin,s.ville,s.n,fmt(s.avg),pct(s.reco)]));
  tbl('Classement par ville', ['Ville','Magasins','Avis','Moyenne','Reco'], r.ville.map(v=>[v.k,v.ns,v.n,fmt(v.avg),pct(v.reco)]));
  tbl('Résultats détaillés par article', AH, r.arts.map(ar), {didParseCell: h => { if(h.section==='body' && h.column.index===11){ const v = h.cell.raw; h.cell.styles.textColor = v==='TOP'?[31,122,90]:v==='FLOP'?[178,58,58]:[150,100,30]; h.cell.styles.fontStyle = 'bold'; } }});
  const n = d.getNumberOfPages(); for(let i=1;i<=n;i++){ d.setPage(i); d.setFontSize(8); d.setTextColor(140); d.text(`DIAMANTINE - Rapport d'évaluation - page ${i}/${n}`, 105, 292, {align:'center'}); }
  saveFile(`DIAMANTINE_rapport_${stamp()}.pdf`, d.output('arraybuffer'), b); };

/* ============ Administration ============ */
let aTab = 'art';
$('#a-tabs').addEventListener('click', e => { const b = e.target.closest('[data-t]'); if(!b) return; aTab = b.dataset.t; $$('#a-tabs button').forEach(x=>x.setAttribute('aria-selected', x===b)); ['art','imp','sto','suivi','par'].forEach(t=>$('#a-'+t).classList.toggle('hide', t!==aTab)); renderAdmin(); });
function renderAdmin(){
  if(aTab==='art') renderArts(); if(aTab==='sto') renderStores(); if(aTab==='suivi') renderSuivi();
  if(aTab==='par'){ for(const k of Object.keys(DEF)){ const el = $('#p-'+k); if(document.activeElement!==el) el.value = S.settings[k]; } }
}
function renderArts(){
  fillSel($('#a-coll'),'Toutes les collections', collections(false).map(([c])=>[c,c])); fillSel($('#a-fam'),'Toutes les familles', familles().map(f=>[f,f]));
  const q = $('#a-q').value.trim().toLowerCase(), fc = $('#a-coll').value, ff = $('#a-fam').value;
  const list = S.arts.filter(a => (!fc || a.collection===fc) && (!ff || a.famille===ff) && (!q || [a.ref,a.name,a.matiere,a.couleur].join(' ').toLowerCase().includes(q)));
  const noPvp = S.arts.filter(a=>a.actif && a.pvp==null).length;
  $('#a-count').textContent = `${list.length} article${list.length>1?'s':''} affiché${list.length>1?'s':''} · ${S.arts.filter(a=>a.actif).length} actifs au total` + (noPvp ? ` · ${noPvp} sans PVP` : '');
  const act = document.activeElement && document.activeElement.dataset && document.activeElement.dataset.pvp;
  if(act) return; // ne pas reconstruire pendant la saisie d'un prix
  $('#a-table').innerHTML = `<thead><tr><th></th><th>Réf.</th><th>Désignation</th><th>Famille</th><th>Collection</th><th class="n">PVP (DH)</th><th>Matière</th><th>Couleur</th><th>Actif</th><th></th></tr></thead><tbody>${list.map(a=>`<tr><td>${thHtml(a)}</td><td>${esc(a.ref)}</td><td><b>${esc(a.name)}</b></td><td>${esc(a.famille)}</td><td>${esc(a.collection)}</td><td class="n"><input class="pvp" data-pvp="${esc(a.id)}" type="number" min="0" step="1" value="${a.pvp ?? ''}" aria-label="PVP ${esc(a.name)}"></td><td>${esc(a.matiere)}</td><td>${esc(a.couleur)}</td><td><input type="checkbox" data-act="${esc(a.id)}" ${a.actif?'checked':''} aria-label="Actif" style="width:20px;height:20px"></td><td><button class="btn sm" data-edit="${esc(a.id)}">Modifier</button></td></tr>`).join('')}</tbody>`;
}
['#a-q','#a-coll','#a-fam'].forEach(s=>$(s).addEventListener('input', renderArts));
const overChain = {};
function saveOver(id, p, silent){
  const base = S.base.find(b=>b.id===id), next = {...(S.over[id]||{}), ...p};
  if(!base) next.custom = true;
  S.over[id] = next; rebuild();
  if(!API){ LS.set('dmt-over', S.over); return Promise.resolve(); }
  if(silent) return Promise.resolve();
  return overChain[id] = (overChain[id]||Promise.resolve()).then(()=>api('saveArticle',{},{key:S.adminKey, id, data:next})).catch(e=>status('Modification non enregistrée dans Google Sheets ('+(e.code||'erreur')+').'));
}
$('#a-table').addEventListener('change', e => {
  const t = e.target;
  if(t.dataset.pvp) saveOver(t.dataset.pvp, {pvp: num(t.value)});
  if(t.dataset.act) saveOver(t.dataset.act, {actif: t.checked});
});
$('#a-table').addEventListener('focusout', e => { if(e.target.dataset.pvp) setTimeout(renderArts, 50); });
$('#a-table').addEventListener('click', e => { const b = e.target.closest('[data-edit]'); if(b) editArt(b.dataset.edit); });
$('#a-new').onclick = () => editArt(null);
function editArt(id){
  const a = id ? S.byId[id] : {ref:'', name:'', famille:'', collection: $('#a-coll').value || '', theme:'', pvp:null, matiere:'', couleur:'', taille:'', autres:'', actif:true};
  const isBase = id && S.base.some(b=>b.id===id), F = [['ref','Référence article'],['name','Désignation'],['famille','Famille de produit','fams'],['collection','Collection','colls'],['theme','Thème'],['pvp','Prix de vente public (DH)'],['matiere','Matière / composition'],['couleur','Couleur(s)'],['taille','Tailles'],['autres','Autres caractéristiques techniques']];
  $('#layer').innerHTML = `<div class="modal"><div role="dialog" aria-label="Fiche article"><h2 style="font-size:26px;margin-bottom:12px">${id?'Modifier l\'article':'Nouvel article'}</h2>
   <form id="m-f"><div class="grid2" style="margin:0 0 14px">${F.map(([k,l,dl])=>`<label class="f">${l}<input name="${k}" ${k==='pvp'?'type="number" min="0" step="1"':''} ${dl?`list="${dl}"`:''} value="${esc(a[k] ?? '')}" ${k==='name'||k==='collection'?'required':''}></label>`).join('')}</div>
   <datalist id="fams">${familles().map(f=>`<option value="${esc(f)}">`).join('')}</datalist><datalist id="colls">${collections(false).map(([c])=>`<option value="${esc(c)}">`).join('')}</datalist>
   <div style="display:flex;gap:14px;align-items:center;flex-wrap:wrap;margin-bottom:14px"><img id="m-img" class="th" src="${esc(a.thumb||a.img||"")}" alt="" style="width:70px;height:90px;object-fit:contain"><label class="f" style="flex:1;min-width:220px">Photo : lien https d'une image (facultatif)<input name="photo" type="url" placeholder="https://…" value="${esc(a.thumb||'')}"></label><label style="display:flex;gap:8px;align-items:center"><input type="checkbox" name="actif" ${a.actif?'checked':''} style="width:20px;height:20px"> Article actif (proposé aux gérantes)</label></div>
   <div style="display:flex;gap:8px;flex-wrap:wrap"><button class="btn pri">Enregistrer</button><button type="button" class="btn" id="m-x">Annuler</button>${isBase&&S.over[id]?'<button type="button" class="btn" id="m-reset" style="margin-left:auto">Rétablir la fiche du BOOK</button>':''}${id&&!isBase?'<button type="button" class="btn" id="m-del" style="margin-left:auto;color:var(--flop)">Supprimer l\'article</button>':''}</div></form></div></div>`;
  $('#m-x').onclick = () => $('#layer').innerHTML = '';
  if($('#m-reset')) $('#m-reset').onclick = ev => twoStep(ev.target, 'Confirmer ?', async () => { delete S.over[id]; rebuild(); if(API) await api('deleteArticle',{},{key:S.adminKey, id}).catch(()=>{}); else LS.set('dmt-over', S.over); $('#layer').innerHTML=''; renderArts(); });
  if($('#m-del')) $('#m-del').onclick = ev => twoStep(ev.target, 'Confirmer la suppression ?', async () => { await saveOver(id,{deleted:true}); $('#layer').innerHTML=''; renderArts(); });
  $('#m-f').onsubmit = async ev => { ev.preventDefault(); const fd = new FormData(ev.target), p = {};
    F.forEach(([k])=>p[k] = k==='pvp' ? num(fd.get(k)) : String(fd.get(k)||'').trim()); p.actif = fd.get('actif')==='on';
    const ph = String(fd.get('photo')||'').trim(); if(ph && !/^https:\/\//.test(ph)){ alertIn(ev.target, 'Le lien de la photo doit commencer par https://'); return; } if(ph){ p.img = ph; p.thumb = ph; } else if(a.thumb){ p.img = ''; p.thumb = ''; }
    const nid = id || ('A-'+Date.now().toString(36).toUpperCase());
    if(!p.ref) p.ref = nid;
    if(S.arts.some(x=>x.id!==nid && x.ref.toLowerCase()===p.ref.toLowerCase())){ alertIn(ev.target, 'Cette référence existe déjà.'); return; }
    await saveOver(nid, p); $('#layer').innerHTML = ''; renderArts(); };
}
const alertIn = (form, m) => { let p = form.querySelector('.ferr'); if(!p){ p = document.createElement('p'); p.className = 'ferr'; p.style.color = 'var(--flop)'; form.appendChild(p); } p.textContent = m; };

/* Import Excel */
const HMAP = {ref:['reference','ref','code','code article','reference article'], name:['designation','nom','article','libelle','designation article'], famille:['famille','famille de produit','categorie'], collection:['collection','collection / theme'], theme:['theme','thematique'], pvp:['pvp','prix','prix de vente','prix de vente public','prix ttc'], matiere:['matiere','composition','tissu','matiere / composition'], couleur:['couleur','couleurs','coloris'], taille:['taille','tailles'], autres:['caracteristiques','autres','autres caracteristiques','caracteristiques techniques'], actif:['actif']};
const normH = h => slug(h).replace(/-/g,' ');
$('#imp-tpl').onclick = async e => { const b = e.currentTarget; try{ await loadLib(XLSX_URL); }catch(x){ return status('La bibliothèque Excel n\'a pas pu être chargée.'); }
  const rows = S.arts.map(a=>({'Référence':a.ref,'Désignation':a.name,'Famille':a.famille,'Collection':a.collection,'Thème':a.theme,'PVP':a.pvp ?? '','Matière':a.matiere,'Couleur':a.couleur,'Taille':a.taille,'Caractéristiques':a.autres||'','Actif':a.actif?'Oui':'Non'}));
  const wb = XLSX.utils.book_new(); XLSX.utils.book_append_sheet(wb, sheet(rows), 'Articles'); saveFile(`DIAMANTINE_catalogue_${stamp()}.xlsx`, XLSX.write(wb,{type:'array',bookType:'xlsx'}), b); };
$('#imp-file').onchange = async e => {
  const file = e.target.files[0]; e.target.value = ''; if(!file) return; const box = $('#imp-prev'); box.innerHTML = '<p>Lecture du fichier…</p>';
  try{ await loadLib(XLSX_URL); }catch(x){ box.innerHTML = '<p>La bibliothèque Excel n\'a pas pu être chargée.</p>'; return; }
  let raw; try{ const wb = XLSX.read(await file.arrayBuffer()); raw = XLSX.utils.sheet_to_json(wb.Sheets[wb.SheetNames[0]], {defval:''}); }catch(x){ box.innerHTML = '<p>Ce fichier ne peut pas être lu. Utilisez un fichier .xlsx, .xls ou .csv.</p>'; return; }
  const keyOf = h => { const n = normH(h); for(const [k,al] of Object.entries(HMAP)) if(al.includes(n)) return k; return null; };
  const ops = [], skipped = []; const refIdx = new Map(S.arts.map(a=>[a.ref.toLowerCase(), a])), nameIdx = new Map(S.arts.map(a=>[a.name.toLowerCase(), a]));
  raw.forEach((r,i) => { const p = {}; for(const [h,v] of Object.entries(r)){ const k = keyOf(h); if(k && String(v).trim()!=='') p[k] = k==='pvp' ? num(v) : k==='actif' ? !/^(non|no|0|false|n)$/i.test(String(v).trim()) : String(v).trim(); }
    if(!p.ref && !p.name){ skipped.push(i+2); return; }
    const ex = (p.ref && refIdx.get(p.ref.toLowerCase())) || (!p.ref && p.name && nameIdx.get(p.name.toLowerCase()));
    if(ex) ops.push({type:'maj', id:ex.id, p, a:ex}); else if(p.name && p.collection) ops.push({type:'new', p}); else skipped.push(i+2); });
  const nU = ops.filter(o=>o.type==='maj').length, nN = ops.length-nU;
  box.innerHTML = `<div class="panel"><h3>Aperçu de l'import</h3><p class="sub">${esc(file.name)} · ${raw.length} lignes lues</p><p><b>${nU}</b> article(s) mis à jour · <b>${nN}</b> nouvel(s) article(s) · ${skipped.length} ligne(s) ignorée(s)${skipped.length?` (lignes ${skipped.slice(0,12).join(', ')}${skipped.length>12?'…':''} : il manque la référence/désignation ou la collection pour un nouvel article)`:''}</p>
   <div class="scroll"><table class="t"><thead><tr><th>Action</th><th>Réf.</th><th>Désignation</th><th>Champs importés</th></tr></thead><tbody>${ops.slice(0,15).map(o=>`<tr><td>${o.type==='maj'?'Mise à jour':'Création'}</td><td>${esc(o.p.ref||o.a&&o.a.ref||'')}</td><td>${esc(o.p.name||o.a&&o.a.name||'')}</td><td>${esc(Object.entries(o.p).map(([k,v])=>k+' : '+v).join(' · '))}</td></tr>`).join('')}</tbody></table></div>${ops.length>15?`<p class="mute">… et ${ops.length-15} autres lignes.</p>`:''}
   <div style="display:flex;gap:8px;margin-top:12px"><button class="btn pri" id="imp-go" ${ops.length?'':'disabled'}>Importer ${ops.length} article(s)</button><button class="btn" id="imp-x">Annuler</button></div><p id="imp-msg" class="mute"></p></div>`;
  $('#imp-x').onclick = () => box.innerHTML = '';
  $('#imp-go').onclick = async () => { $('#imp-go').disabled = true; const msg = $('#imp-msg'); msg.textContent = 'Import en cours…'; const items = [];
    ops.forEach((o,k) => { const id = o.type==='maj' ? o.id : 'A-'+Date.now().toString(36).toUpperCase()+k; const p = {...o.p}; if(o.type==='new'){ p.ref ||= id; if(p.actif===undefined) p.actif = true; } saveOver(id, p, true); items.push({id, data:S.over[id]}); });
    try{ if(API) await api('saveArticles',{},{key:S.adminKey, items}); msg.textContent = `Import terminé : ${items.length} article(s) enregistré(s) dans Google Sheets.`; }catch(x){ msg.textContent = 'Échec de l\'enregistrement dans Google Sheets ('+(x.code||'erreur')+'). Réessayez.'; }
    renderArts(); };
};

$('#imp-sheet').onclick = ev => { const b = ev.currentTarget; twoStep(b, 'Confirmer la copie des '+S.arts.length+' articles ?', async () => { b.disabled = true; b.textContent = 'Copie en cours…';
  const items = S.arts.map(a => ({id:a.id, data:{ref:a.ref, name:a.name, famille:a.famille, collection:a.collection, theme:a.theme, pvp:a.pvp, matiere:a.matiere, couleur:a.couleur, taille:a.taille, autres:a.autres||'', actif:a.actif, img:a.thumb||'', deleted:false}}));
  try{ if(API) await api('saveArticles',{},{key:S.adminKey, items}); b.textContent = 'Catalogue copié ('+items.length+' articles)'; }catch(x){ b.textContent = 'Échec, réessayer'; } b.disabled = false; }); };
$('#d-refresh').onclick = e => reloadAll(e.currentTarget);

/* Magasins */
function renderStores(){
  const cnt = new Map(); for(const e of S.all.values()) cnt.set(e.storeId, (cnt.get(e.storeId)||0)+1);
  const free = [...new Map([...S.all.values()].filter(e=>!S.stores.some(s=>s.id===e.storeId)).map(e=>[e.storeId,e])).values()];
  $('#s-table').innerHTML = `<thead><tr><th>Magasin</th><th>Ville</th><th>Code d'accès</th><th class="n">Évaluations reçues</th><th></th></tr></thead><tbody>${S.stores.map(s=>`<tr><td><b>${esc(s.nom)}</b></td><td>${esc(s.ville)}</td><td>${esc(s.code||'—')}</td><td class="n">${cnt.get(s.id)||0}</td><td><button class="btn sm" data-sdel="${esc(s.id)}">Retirer</button></td></tr>`).join('') || '<tr><td colspan="5" class="mute">Aucun magasin enregistré.</td></tr>'}
   ${free.map(e=>`<tr><td>${esc(e.magasin)} <small class="mute">(saisi librement)</small></td><td>${esc(e.ville)}</td><td>—</td><td class="n">${cnt.get(e.storeId)}</td><td><button class="btn sm" data-sadd="${esc(e.storeId)}">Ajouter à la liste</button></td></tr>`).join('')}</tbody>`;
}
async function putStore(s){ if(API){ try{ await api('saveStore',{},{key:S.adminKey, store:s}); await reloadAll(); }catch(x){ status('Magasin non enregistré ('+(x.code||'erreur')+').'); } } else { S.stores = S.stores.filter(x=>x.id!==s.id).concat([{...s, hasCode:!!s.code}]); LS.set('dmt-stores', S.stores); renderStores(); renderStoreSelect(); } }
$('#s-form').onsubmit = async e => { e.preventDefault(); const nom = $('#s-nom').value.trim(), ville = $('#s-ville').value.trim(), code = $('#s-code').value.trim().toUpperCase(); if(!nom||!ville) return;
  await putStore({id: slug(nom+'-'+ville), nom, ville, code}); $('#s-nom').value = ''; $('#s-ville').value = ''; $('#s-code').value = ''; $('#s-nom').focus(); };
$('#s-gen').onclick = () => { $('#s-code').value = Math.random().toString(36).slice(2,8).toUpperCase(); };
$('#s-table').addEventListener('click', e => { const d = e.target.closest('[data-sdel]'), a = e.target.closest('[data-sadd]');
  if(d) twoStep(d, 'Confirmer ?', async () => { if(API){ await api('deleteStore',{},{key:S.adminKey, id:d.dataset.sdel}).catch(()=>{}); await reloadAll(); } else { S.stores = S.stores.filter(s=>s.id!==d.dataset.sdel); LS.set('dmt-stores', S.stores); renderStores(); } });
  if(a){ const ev = [...S.all.values()].find(x=>x.storeId===a.dataset.sadd); if(ev) putStore({id:ev.storeId, nom:ev.magasin, ville:ev.ville, code:''}); } });

/* Suivi */
function renderSuivi(){
  const g = new Map(); for(const e of S.all.values()){ const k = e.storeId+'|'+e.collection; let x = g.get(k); if(!x){ x = {storeId:e.storeId, magasin:e.magasin, ville:e.ville, collection:e.collection, gerantes:new Set(), done:0, part:0, last:'', ids:[]}; g.set(k,x); } x.gerantes.add(e.gerante); x.ids.push(e.id); e.complete ? x.done++ : x.part++; if((e.updatedAt||'')>x.last) x.last = e.updatedAt; }
  const tot = Object.fromEntries(collections().map(([c,n])=>[c,n]));
  const rows = [...g.values()].sort((a,b)=>b.last.localeCompare(a.last));
  $('#su-table').innerHTML = `<thead><tr><th>Magasin</th><th>Ville</th><th>Gérante(s)</th><th>Collection</th><th class="n">Complètes</th><th class="n">En cours</th><th class="n">Avancement</th><th>Dernière activité</th><th></th></tr></thead><tbody>${rows.map(x=>{ const t = tot[x.collection]||0, p = t ? Math.round(x.done/t*100) : 0; return `<tr><td><b>${esc(x.magasin)}</b></td><td>${esc(x.ville)}</td><td>${esc([...x.gerantes].join(', '))}</td><td>${esc(x.collection)}</td><td class="n">${x.done}</td><td class="n">${x.part}</td><td class="n">${p} %</td><td>${x.last?new Date(x.last).toLocaleString('fr-FR'):'—'}</td><td><button class="btn sm" data-reset="${esc(x.storeId+'|'+x.collection)}">Effacer</button></td></tr>`; }).join('') || '<tr><td colspan="9" class="mute">Aucune évaluation reçue pour le moment.</td></tr>'}</tbody>`;
  $('#su-table').onclick = e => { const b = e.target.closest('[data-reset]'); if(!b) return; twoStep(b, 'Effacer ces réponses ?', async () => { const x = g.get(b.dataset.reset); b.disabled = true; try{ await api('deleteEvals',{},{key:S.adminKey, ids:x.ids}); }catch(err){ status('Suppression impossible ('+(err.code||'erreur')+').'); } await reloadAll(); }); };
}

/* Nouvelle campagne */
$('#nc-go').onclick = ev => { const b = ev.currentTarget, msg = $('#nc-msg'); twoStep(b, 'Confirmer : effacer toutes les réponses ?', async () => {
  b.disabled = true; msg.textContent = 'Remise à zéro en cours…';
  try{
    if(API){ const r = await api('newCampaign',{},{key:S.adminKey, archive: $('#nc-arch').checked}); S.settings.campagne = r.campagne; LS.set('dmt-camp', r.campagne);
      msg.textContent = 'Nouvelle campagne n° '+r.campagne+' démarrée. ' + (r.archived ? 'Les anciennes réponses sont conservées dans l\'onglet « '+r.archived+' » du Google Sheet.' : 'Les anciennes réponses ont été supprimées.'); }
    else { S.all = new Map(); msg.textContent = 'Réponses de démonstration effacées.'; }
    clearLocalAnswers(); S.sess = null; S.mine = new Map(); show('id'); await reloadAll();
  }catch(x){ msg.textContent = 'Échec de la remise à zéro ('+(x.code||'erreur')+'). Si le message est « action », mettez à jour le script Google (voir LISEZMOI).'; }
  b.disabled = false; }); };

/* Paramètres */
$('#p-form').onsubmit = async e => { e.preventDefault(); const p = {}; for(const k of Object.keys(DEF)) p[k] = num($('#p-'+k).value) ?? DEF[k];
  S.settings = {...S.settings, ...p}; $('#p-ok').textContent = 'Enregistrement…';
  try{ if(API) await api('saveSettings',{},{key:S.adminKey, settings:p}); $('#p-ok').textContent = 'Paramètres enregistrés.'; }catch(x){ $('#p-ok').textContent = 'Échec de l\'enregistrement.'; } };

boot();
}
