/* ACQ Compliance Tracker — shared by the team page (/) and the admin page (/admin/). */
{
const MODE = document.body.dataset.mode === 'admin' ? 'admin' : 'team';
const API = (window.ACQ_CONFIG && window.ACQ_CONFIG.apiUrl) || '';
const $ = s => document.querySelector(s);
const esc = v => String(v ?? '').replace(/[&<>"']/g, c => ({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));
const FREQ = {M:{l:'Monthly',n:1},Q:{l:'Quarterly',n:3},S:{l:'Every 6 months',n:6},A:{l:'Annual',n:12},N:{l:'As needed'},X:{l:'Not applicable'}};
const PW_KEY = 'acq.pw.' + MODE;
const ls = {get(k){try{return localStorage.getItem('acq.'+k)}catch(e){return null}}, set(k,v){try{localStorage.setItem('acq.'+k,v)}catch(e){}}};
const pad = n => String(n).padStart(2,'0');
const iso = d => d.getFullYear()+'-'+pad(d.getMonth()+1)+'-'+pad(d.getDate());
const parse = s => {if(typeof s!=='string'||!/^\d{4}-\d{2}-\d{2}$/.test(s))return null;const[y,m,d]=s.split('-').map(Number);return new Date(y,m-1,d)};
const addM = (d,n) => {const r=new Date(d.getFullYear(),d.getMonth()+n,1);r.setDate(Math.min(d.getDate(),new Date(r.getFullYear(),r.getMonth()+1,0).getDate()));return r};
const today = () => {const d=new Date();return new Date(d.getFullYear(),d.getMonth(),d.getDate())};
const fmt = d => d ? d.toLocaleDateString(undefined,{month:'short',day:'numeric',year:'numeric'}) : '';
const MON = d => d.toLocaleDateString(undefined,{month:'long',year:'numeric'});

let pw = '', tasks = new Map(), hist = new Map(), loaded = false;
let view = ls.get('view') || 'timeline', fSec = '', fOwner = ls.get('owner.'+MODE) || '', fSt = '', q = '';
let openId = null, calM = null, pend = false, confirmDel = null, adding = false, me = ls.get('me') || '';

/* ---------- API ---------- */
async function api(action, extra) {
  if (!API || API.includes('PASTE')) throw {error:'no_api'};
  let r;
  try {
    r = await fetch(API, {method:'POST', headers:{'Content-Type':'text/plain;charset=utf-8'}, body:JSON.stringify({action, pw, need: MODE==='admin' ? 'admin' : '', ...(extra||{})})});
  } catch (e) { throw {error:'network'} }
  let j; try { j = await r.json() } catch (e) { throw {error:'network'} }
  if (!j.ok) { if (j.error === 'bad_password' && loaded) signOut('Your password no longer works. Sign in again.'); throw j }
  return j;
}
const ERR = {network:"Couldn't reach the tracker. Check your connection and try again.", bad_password:'That password is not right.', no_api:'The site is not connected to its Google Sheet yet (config.js).', bad_date:'Pick a date that is today or earlier.', need_name:'Enter who completed it.', admin_only:'Only admins can do that.', too_late:'Too late to undo. Ask an admin to fix it in the Sheet.', not_custom:'Only tasks you added can be deleted.', server:'The tracker hit an error. Try again.'};
const errMsg = e => ERR[e && e.error] || ERR.server;

async function load(quiet) {
  try {
    const j = await api('list');
    tasks = new Map(j.tasks.map(t => [t.id, t]));
    loaded = true; $('#conn').textContent = 'Synced ' + new Date().toLocaleTimeString([], {hour:'numeric', minute:'2-digit'});
    render(true);
  } catch (e) { if (!quiet) toast(errMsg(e), true); else $('#conn').textContent = 'Offline — retrying'; }
}

/* ---------- Sign in ---------- */
function showLogin(msg) {
  $('#app').hidden = true; $('#tiles').hidden = true; $('#login').hidden = false;
  $('#lerr').textContent = msg || ''; $('#conn').textContent = 'Signed out'; $('#signout').hidden = true;
  setTimeout(() => $('#lpw').focus(), 0);
}
function signOut(msg) {
  pw = ''; loaded = false; tasks.clear(); hist.clear();
  try { localStorage.removeItem(PW_KEY); sessionStorage.removeItem(PW_KEY) } catch (e) {}
  showLogin(msg);
}
async function signIn(p, remember) {
  pw = p; $('#lerr').textContent = ''; $('#lgo').disabled = true; $('#lgo').textContent = 'Checking…';
  try {
    const j = await api('list');
    tasks = new Map(j.tasks.map(t => [t.id, t])); loaded = true;
    try { (remember ? localStorage : sessionStorage).setItem(PW_KEY, p) } catch (e) {}
    $('#login').hidden = true; $('#app').hidden = false; $('#tiles').hidden = false; $('#signout').hidden = false;
    $('#conn').textContent = 'Synced ' + new Date().toLocaleTimeString([], {hour:'numeric', minute:'2-digit'});
    render(true);
  } catch (e) { pw = ''; showLogin(e && e.error === 'bad_password' ? (MODE==='admin' ? 'That is not the admin password.' : 'That password is not right.') : errMsg(e)); }
  $('#lgo').disabled = false; $('#lgo').textContent = 'Sign in';
}
$('#login').addEventListener('submit', e => { e.preventDefault(); const p = $('#lpw').value; if (p) signIn(p, $('#lrem').checked) });
$('#signout').addEventListener('click', () => signOut(''));

/* ---------- Derived state ---------- */
function info(t) {
  const f = FREQ[t.freq]; let next = null, st;
  if (!f) st = 'unset'; else if (t.freq === 'X') st = 'na'; else if (t.freq === 'N') st = 'asneeded';
  else { next = parse(t.next) || (parse(t.last) ? addM(parse(t.last), f.n) : null);
    if (!next) st = 'nodate'; else { const d = Math.round((next - today()) / 864e5); st = d < 0 ? 'overdue' : d <= 30 ? 'soon' : 'ok' } }
  return {next, st, last: parse(t.last)};
}
function base() {
  const qq = q.trim().toLowerCase();
  return [...tasks.values()].filter(t => (!fSec || String(t.sec) === fSec) && (!fOwner || (fOwner === '__none' ? !t.owner : (t.owner||'').toLowerCase() === fOwner.toLowerCase())) && (!qq || (t.std+' '+t.text+' '+(t.owner||'')).toLowerCase().includes(qq)))
    .sort((a,b) => (a.order||0) - (b.order||0)).map(t => ({t, i: info(t)}));
}
const owners = () => [...new Set([...tasks.values()].map(t => (t.owner||'').trim()).filter(Boolean))].sort((a,b) => a.localeCompare(b));

function fillFilters() {
  const secs = [...new Set([...tasks.values()].map(t => t.sec))].sort((a,b) => a-b);
  $('#fSec').innerHTML = '<option value="">All sections</option>' + secs.map(s => `<option value="${esc(s)}"${String(s)===fSec?' selected':''}>Section ${esc(s)}</option>`).join('');
  const os = owners(); if (fOwner && fOwner !== '__none' && !os.some(o => o.toLowerCase() === fOwner.toLowerCase())) os.push(fOwner);
  $('#fOwner').innerHTML = '<option value="">Everyone</option><option value="__none"'+(fOwner==='__none'?' selected':'')+'>Unassigned</option>' + os.map(o => `<option${o.toLowerCase()===fOwner.toLowerCase()?' selected':''}>${esc(o)}</option>`).join('');
  $('#owl').innerHTML = owners().map(o => `<option value="${esc(o)}">`).join('');
}
function counts(items) {
  const c = {overdue:0, soon:0, ok:0, unset:0, asneeded:0, na:0};
  for (const {i} of items) { if (i.st === 'nodate') c.unset++; else c[i.st]++ }
  for (const k in c) $('#c-'+k).textContent = c[k];
  document.querySelectorAll('.tile').forEach(b => b.setAttribute('aria-pressed', String(b.dataset.st === fSt)));
}

/* ---------- Rendering ---------- */
function dueLabel(i) {
  if (i.st==='unset') return '<span class="pill">Frequency not set</span>'; if (i.st==='na') return '<span class="pill">Not applicable</span>';
  if (i.st==='asneeded') return '<span class="pill">As needed</span>'; if (i.st==='nodate') return '<span class="pill">Needs a due date</span>';
  const d = Math.round((i.next - today()) / 864e5);
  return `<span class="pill p-${i.st}">${esc(d < 0 ? 'Overdue · '+fmt(i.next) : d === 0 ? 'Due today' : 'Due '+fmt(i.next))}</span>`;
}
function ctl(t, i) {
  return `<div class="ctl"><select class="f fq" data-id="${esc(t.id)}" aria-label="Frequency for ${esc(t.std)}"><option value="">Set frequency…</option>${Object.entries(FREQ).map(([k,f]) => `<option value="${k}"${t.freq===k?' selected':''}>${f.l}</option>`).join('')}</select>
  <input class="f ow" data-id="${esc(t.id)}" list="owl" placeholder="Owner" maxlength="80" value="${esc(t.owner||'')}" aria-label="Owner for ${esc(t.std)}">
  ${FREQ[t.freq]?.n ? `<input class="f nd" type="date" data-id="${esc(t.id)}" value="${i.next?iso(i.next):''}" aria-label="Next due date for ${esc(t.std)}">` : ''}${i.st==='unset'?'':dueLabel(i)}</div>`;
}
function row(t, i) {
  const open = openId === t.id, f = FREQ[t.freq];
  return `<article class="row" id="r-${esc(t.id)}"><div class="rh">
  <button class="tg" data-act="toggle" data-id="${esc(t.id)}" aria-expanded="${open}"><span class="std">${esc(t.std)}</span><span class="tx">${esc(t.text)}${t.cond?`<small>${esc(t.cond)}</small>`:''}</span></button>
  ${MODE==='admin' ? ctl(t,i) : `<div class="meta"><span class="own${t.owner?'':' none'}">${esc(t.owner||'Unassigned')}</span>${f?`<span>${esc(f.l)}</span>`:''}${dueLabel(i)}</div>`}
  </div>${open ? detail(t,i) : ''}</article>`;
}
function detail(t, i) {
  const f = FREQ[t.freq], h = hist.get(t.id);
  const hh = h === 'err' ? "<p>Couldn't load history.</p>" : !h ? '<p>Loading history…</p>' : !h.length ? '<p style="color:var(--mut)">No completions logged yet.</p>' :
    '<ul class="hist">' + h.map(r => `<li><time>${esc(fmt(parse(r.date)))}</time> · ${esc(r.by)}${r.note?` — ${esc(r.note)}`:''}</li>`).join('') + '</ul>';
  const verb = t.freq === 'N' ? 'Log an occurrence' : 'Mark done';
  return `<div class="det"><div>
    <h3>Details</h3><dl>
    <dt>Standard</dt><dd>${esc(t.std)} · Section ${esc(t.sec)}</dd>
    <dt>Owner</dt><dd>${esc(t.owner||'Unassigned')}</dd>
    <dt>Frequency</dt><dd>${esc(f?f.l:'Not set yet')}</dd>
    <dt>Last done</dt><dd>${i.last ? esc(fmt(i.last)) + (t.lastBy ? ' by '+esc(t.lastBy) : '') : 'Never logged'}</dd>
    ${f && f.n ? `<dt>Next due</dt><dd>${i.next ? esc(fmt(i.next)) : 'Not set'}</dd>` : ''}
    </dl>
    <h3 style="margin-top:16px">History</h3>${hh}
    ${MODE==='admin' && t.custom ? `<p style="margin-top:14px"><button class="btn danger" data-act="del" data-id="${esc(t.id)}">${confirmDel===t.id?'Click again to delete this task':'Delete custom task'}</button></p>` : ''}
  </div>
  <form class="done" data-id="${esc(t.id)}"><h3>${verb}</h3>
    <label for="dd-${esc(t.id)}">Date completed</label><input class="f" id="dd-${esc(t.id)}" name="date" type="date" value="${iso(today())}" max="${iso(today())}" required>
    <label for="db-${esc(t.id)}">Completed by</label><input class="f" id="db-${esc(t.id)}" name="by" list="owl" maxlength="80" required value="${esc(me || (MODE==='team' ? t.owner||'' : ''))}" autocomplete="name">
    <label for="dn-${esc(t.id)}">Note or where the proof is filed (optional)</label><textarea id="dn-${esc(t.id)}" name="note" maxlength="500" placeholder="e.g. Reviewed with leadership; minutes in Drive › Compliance › 2026"></textarea>
    <p class="phi">Don't enter patient names or other PHI here.</p>
    <p style="margin:10px 0 0;display:flex;justify-content:flex-end"><button class="btn pri" type="submit">${verb}</button></p>
    ${f && f.n ? `<p class="phi">Next due is set one cycle (${esc(f.l.toLowerCase())}) after the date you enter.</p>` : ''}</form>
  </div>`;
}
function timeline(items) {
  if (!items.length) return `<p class="empty">${tasks.size ? 'No tasks match these filters.' : 'No tasks yet.'}</p>`;
  const g = new Map(), T = today(), lim = addM(new Date(T.getFullYear(), T.getMonth(), 1), 12);
  const put = (k,h,x,c='') => { if (!g.has(k)) g.set(k, {h, c, x:[]}); g.get(k).x.push(x) };
  for (const x of items.slice().sort((a,b) => (a.i.next||0) - (b.i.next||0))) { const {st, next} = x.i;
    if (st === 'overdue') put('0','Overdue',x,'overdue');
    else if (st === 'soon' || st === 'ok') { if (next >= lim) put('2','Later',x); else put('1'+iso(next).slice(0,7), MON(next), x) } }
  for (const x of items) { const st = x.i.st;
    if (st==='nodate') put('3','Needs a due date',x); if (st==='unset') put('4','Frequency not set',x); if (st==='asneeded') put('5','As needed',x); if (st==='na') put('6','Not applicable',x) }
  return [...g.entries()].sort((a,b) => a[0] < b[0] ? -1 : 1).map(([k,v]) => `<section class="grp ${v.c}"><h2>${esc(v.h)}<small>${v.x.length} task${v.x.length>1?'s':''}</small></h2>${v.x.map(x => row(x.t, x.i)).join('')}</section>`).join('');
}
function calendar(items) {
  const T = today(); const m = calM || new Date(T.getFullYear(), T.getMonth(), 1); calM = m;
  const y = m.getFullYear(), mo = m.getMonth(), first = new Date(y,mo,1), last = new Date(y,mo+1,0), by = {};
  let over = 0;
  for (const {t,i} of items) { if (!i.next) continue; const n = FREQ[t.freq].n; if (i.st === 'overdue') over++;
    for (let k = 0; k < 240; k++) { const d = addM(i.next, k*n); if (d > last) break;
      if (d >= first) (by[d.getDate()] || (by[d.getDate()] = [])).push({t, st: k ? (d < T ? 'overdue' : Math.round((d-T)/864e5) <= 30 ? 'soon' : 'ok') : i.st, proj: k > 0}) } }
  const W = ['Sun','Mon','Tue','Wed','Thu','Fri','Sat']; let cells = W.map(w => `<div class="dow">${w}</div>`).join('');
  for (let i = 0; i < first.getDay(); i++) cells += '<div class="day blank"></div>';
  for (let d = 1; d <= last.getDate(); d++) { const dt = new Date(y,mo,d), L = by[d] || [];
    cells += `<div class="day${+dt===+T?' today':''}${L.length?'':' none'}"><span class="n" data-w="${W[dt.getDay()]}">${d}</span>${L.map(x => `<button class="chip c-${x.st}${x.proj?' proj':''}" data-act="goto" data-id="${esc(x.t.id)}" title="${esc(x.t.std+' '+x.t.text)}"><b>${esc(x.t.std)}</b> ${esc(x.t.text)}</button>`).join('')}</div>` }
  const none = !Object.keys(by).length;
  return `<div class="calh"><h2>${esc(MON(m))}</h2><button class="btn" data-act="cal" data-d="-1" aria-label="Previous month">‹ Prev</button><button class="btn" data-act="cal" data-d="0">Today</button><button class="btn" data-act="cal" data-d="1" aria-label="Next month">Next ›</button></div>
  ${over ? `<p class="note"><b>${over} overdue task${over>1?'s':''}</b> in this view. They show on their original due dates; the Timeline lists them first.</p>` : ''}
  ${none ? '<p class="note">Nothing is due this month for these filters. Tasks appear here once they have a frequency and a due date.</p>' : '<p class="phi" style="margin:-4px 0 10px">Italic entries are projected future cycles.</p>'}
  <div class="cal">${cells}</div>`;
}
function busy() {
  const a = document.activeElement;
  if (a && a.closest && a.closest('#out') && (a.matches('input,textarea') || a.closest('form.done'))) return true;
  const fm = document.querySelector('#out form.done'); return !!(fm && (fm.note.value.trim() || fm.date.value !== iso(today())));
}
function render(soft) {
  if (!loaded) return;
  if (soft === true && busy()) { pend = true; return }
  pend = false; const a = document.activeElement, fk = a && a.closest && a.closest('#out') && a.dataset.id ? [a.dataset.id, a.className] : null;
  fillFilters(); const all = base(); counts(all);
  const items = fSt ? all.filter(x => fSt === 'unset' ? (x.i.st === 'unset' || x.i.st === 'nodate') : x.i.st === fSt) : all;
  document.querySelectorAll('[data-view]').forEach(b => b.setAttribute('aria-pressed', String(b.dataset.view === view)));
  let note = '';
  if (!tasks.size) note = '<p class="note"><b>The task list is empty.</b> In the Google Sheet, run Compliance Tracker › 1. Set up sheet.</p>';
  else if (MODE === 'admin' && all.some(x => x.i.st === 'unset')) note = '<p class="note"><b>Admin:</b> choose a frequency and type an owner for each task. Each change saves on its own. The first due date defaults to one cycle from today; change it with the date box.</p>';
  else if (MODE === 'team' && !fOwner && owners().length) note = '<p class="note">Tip: pick your name in the <b>Everyone</b> menu to see only your tasks.</p>';
  $('#msg').innerHTML = note;
  $('#out').innerHTML = view === 'calendar' ? calendar(items) : timeline(items);
  if (fk) { const el = [...document.querySelectorAll('#out [data-id]')].find(x => x.dataset.id === fk[0] && x.className === fk[1]); if (el) el.focus({preventScroll:true}) }
  if (openId && !hist.has(openId)) loadHist(openId);
}
async function loadHist(id) {
  hist.set(id, null);
  try { const j = await api('history', {id}); hist.set(id, j.rows) } catch (e) { hist.set(id, 'err') }
  render(true);
}

let tt; function toast(msg, err, undo) {
  const el = $('#toast'); el.className = 'toast' + (err ? ' err' : ''); el.innerHTML = '';
  const s = document.createElement('span'); s.textContent = msg; el.append(s);
  if (undo) { const b = document.createElement('button'); b.textContent = 'Undo'; b.onclick = () => { el.hidden = true; undo() }; el.append(b) }
  el.hidden = false; clearTimeout(tt); tt = setTimeout(() => el.hidden = true, undo ? 10000 : 4000);
}
const put = t => { if (t && t.id) { const o = tasks.get(t.id) || {}; tasks.set(t.id, {...o, ...t, sec: Number(t.sec)||o.sec, order: Number(t.order)||o.order, custom: t.custom === 'yes' || t.custom === true}) } };

async function update(id, fields, msg) {
  try { const j = await api('update', {id, fields}); put(j.task); render(true); toast(msg || 'Saved.') }
  catch (e) { toast(errMsg(e), true); render(true) }
}
async function complete(id, date, by, note) {
  const t = tasks.get(id);
  try {
    const j = await api('complete', {id, date, by, note}); put(j.task); hist.delete(id); me = by; ls.set('me', by); render();
    toast(`Logged ${t.std} for ${fmt(parse(date))}.`, false, async () => {
      try { await api('undo', {logId: j.logId}); hist.delete(id); await load(); toast('Undone.') } catch (e) { toast(errMsg(e), true) } });
  } catch (e) { toast(errMsg(e), true) }
}

/* ---------- Events ---------- */
$('#tiles').addEventListener('click', e => { const b = e.target.closest('.tile'); if (!b) return; fSt = fSt === b.dataset.st ? '' : b.dataset.st; if (view === 'calendar' && ['unset','asneeded','na'].includes(fSt)) view = 'timeline'; render() });
document.querySelector('.seg').addEventListener('click', e => { const b = e.target.closest('[data-view]'); if (!b) return; view = b.dataset.view; ls.set('view', view); render() });
$('#q').addEventListener('input', e => { q = e.target.value; render() });
$('#fSec').addEventListener('change', e => { fSec = e.target.value; render() });
$('#fOwner').addEventListener('change', e => { fOwner = e.target.value; ls.set('owner.'+MODE, fOwner); render() });
$('#out').addEventListener('click', e => { const b = e.target.closest('[data-act]'); if (!b) return; const id = b.dataset.id, a = b.dataset.act;
  if (a === 'toggle') { openId = openId === id ? null : id; confirmDel = null; render() }
  else if (a === 'goto') { view = 'timeline'; fSt = ''; openId = id; render(); requestAnimationFrame(() => document.getElementById('r-'+id)?.scrollIntoView({block:'center'})) }
  else if (a === 'cal') { const d = +b.dataset.d, T = today(); calM = d ? new Date(calM.getFullYear(), calM.getMonth()+d, 1) : new Date(T.getFullYear(), T.getMonth(), 1); render() }
  else if (a === 'del') { if (confirmDel !== id) { confirmDel = id; render(); return } confirmDel = null; openId = null;
    api('delete', {id}).then(() => { tasks.delete(id); render(); toast('Task deleted.') }).catch(e => toast(errMsg(e), true)) } });
$('#out').addEventListener('change', e => { const el = e.target, id = el.dataset.id; if (!id || MODE !== 'admin') return; const t = tasks.get(id);
  if (el.classList.contains('fq')) update(id, {freq: el.value});
  else if (el.classList.contains('ow')) { const v = el.value.trim().slice(0,80); if (v !== (t.owner||'')) update(id, {owner: v}, v ? 'Owner saved.' : 'Owner cleared.') }
  else if (el.classList.contains('nd')) { if (parse(el.value)) update(id, {next: el.value}, 'Due date saved.') } });
$('#out').addEventListener('submit', e => { e.preventDefault(); const fm = e.target, id = fm.dataset.id, d = fm.date.value, by = fm.by.value.trim();
  if (!parse(d)) return; if (!by) { fm.by.focus(); return }
  const btn = fm.querySelector('[type=submit]'), label = btn.textContent; btn.disabled = true; btn.textContent = 'Saving…';
  complete(id, d, by.slice(0,80), fm.note.value.trim().slice(0,500)).finally(() => { if (btn.isConnected) { btn.disabled = false; btn.textContent = label } }) });
$('#out').addEventListener('focusout', () => { if (pend) setTimeout(() => { if (pend) render(true) }, 150) });
setInterval(() => { if (pend) render(true) }, 5000);
setInterval(() => { if (loaded && document.visibilityState === 'visible') load(true) }, 60000);
document.addEventListener('visibilitychange', () => { if (loaded && document.visibilityState === 'visible') load(true) });

/* Admin: add a task */
if (MODE === 'admin') {
  $('#addT').addEventListener('click', () => { adding = !adding; drawAdd() });
}
function drawAdd() {
  const box = $('#addBox'); box.hidden = !adding; $('#addT').textContent = adding ? 'Close' : 'Add task'; if (!adding) { box.innerHTML = ''; return }
  box.innerHTML = `<form class="add" id="addF"><h2 class="wide" style="font-size:20px">Add a task</h2>
  <label>Standard<input class="f" name="std" required maxlength="12" placeholder="4.02"></label>
  <label>Section<select class="f" name="sec">${[1,2,3,4,5,6,7,8,9].map(n => `<option>${n}</option>`).join('')}</select></label>
  <label>Owner<input class="f" name="owner" list="owl" maxlength="80"></label>
  <label class="wide">Requirement<input class="f" name="text" required maxlength="400"></label>
  <label>Frequency<select class="f" name="freq"><option value="">Set later</option>${Object.entries(FREQ).map(([k,f]) => `<option value="${k}">${f.l}</option>`).join('')}</select></label>
  <label>First due date<input class="f" type="date" name="next"></label>
  <div class="acts"><button class="btn" type="button" id="addX">Cancel</button><button class="btn pri" type="submit">Add task</button></div></form>`;
  $('#addX').onclick = () => { adding = false; drawAdd() };
  $('#addF').onsubmit = async e => { e.preventDefault(); const F = e.target;
    try { await api('add', {task: {std: F.std.value.trim(), sec: F.sec.value, text: F.text.value.trim(), owner: F.owner.value.trim(), freq: F.freq.value, next: F.next.value}});
      adding = false; drawAdd(); await load(); toast('Task added.') } catch (err) { toast(errMsg(err), true) } };
}

/* Export */
$('#exp').addEventListener('click', () => {
  const L = {overdue:'Overdue', soon:'Due soon', ok:'On track', unset:'Frequency not set', nodate:'Needs date', asneeded:'As needed', na:'Not applicable'};
  const rows = [['Standard','Section','Requirement','Owner','Frequency','Last completed','Completed by','Next due','Status','Last note']];
  for (const {t,i} of base()) rows.push([t.std, t.sec, t.text, t.owner||'', FREQ[t.freq]?.l||'', i.last?iso(i.last):'', t.lastBy||'', i.next?iso(i.next):'', L[i.st], t.lastNote||'']);
  const csv = rows.map(r => r.map(v => { v = String(v); if (/^[=+\-@]/.test(v)) v = "'" + v; return '"' + v.replace(/"/g,'""') + '"' }).join(',')).join('\r\n');
  const a = document.createElement('a'); a.href = URL.createObjectURL(new Blob(['﻿' + csv], {type:'text/csv'}));
  a.download = 'acq-compliance-tracker-' + iso(today()) + '.csv'; document.body.append(a); a.click(); a.remove();
});

/* Boot */
{
  let saved = ''; try { saved = sessionStorage.getItem(PW_KEY) || localStorage.getItem(PW_KEY) || '' } catch (e) {}
  if (!API || API.includes('PASTE')) showLogin(ERR.no_api);
  else if (saved) { $('#login').hidden = true; $('#conn').textContent = 'Signing in…'; signIn(saved, !!(function(){try{return localStorage.getItem(PW_KEY)}catch(e){return null}})()) }
  else showLogin('');
}
}
