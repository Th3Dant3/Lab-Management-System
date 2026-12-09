"use strict";
/* PPC.js: one file, two jobs. (1) Opened from the LMS at github.io, PPC.html is your launcher: it checks the LMS session and opens
   the secure app. (2) Loaded by Google's tiny shell inside the secure app, it is the whole dashboard. Everything about how the
   page looks and behaves lives here in GitHub. The server trusts nothing on this page: every action is re-checked against PPC_USERS and
   your role. Every value that comes from the sheet is inserted with textContent, never as HTML. */
const APP_NAME = "PPC Document Control · Phase 1 RC3 TEST";          // the name shown everywhere on this page. Change this one line to rename it.
const LMS_URL = "https://th3dant3.github.io/Lab-Management-System/index.html";
const PPC_SECURE_URL = "https://script.google.com/a/macros/zennioptical.com/s/AKfycbybKUJ9OP708EbnplRJVrGPy9aenOEz07ZOWUEPJ8PrVCQprd6X2dFTffOxxpkXsqIiFg/exec"; // Confirmed test deployment URL. Never use production.
const EMBED = true;                 // true: the dashboard opens INSIDE this page (the address bar stays on github.io). false: it opens in its own tab, as before.
const EMBED_TIMEOUT_MS = 15000;     // if nothing reports back by then, show how to open it in a new tab
const PARENT_ORIGIN = "https://th3dant3.github.io";   // the only website allowed to frame the secure app
const SELF_SRC = (document.currentScript && document.currentScript.src) || "";
const ASSET_BASE = SELF_SRC.replace(/[^\/]*$/, "");
const ASSET_NAME = (SELF_SRC.split("/").pop().split("?")[0] || "PPC.js").replace(/\.js$/i, "");   // PPC: the layout lives in PPC.html next to this file
const $ = (s, r) => (r || document).querySelector(s);
const $$ = (s, r) => Array.from((r || document).querySelectorAll(s));
function h(tag, props, kids) {
  const e = document.createElement(tag);
  if (props) for (const k in props) {
    const v = props[k];
    if (v == null || v === false) continue;
    if (k === 'class') e.className = v;
    else if (k === 'text') e.textContent = v;
    else if (k.slice(0, 2) === 'on') e.addEventListener(k.slice(2), v);
    else e.setAttribute(k, v === true ? '' : v);
  }
  (Array.isArray(kids) ? kids : kids == null ? [] : [kids]).forEach(c => { if (c != null && c !== false) e.append(c); });
  return e;
}
function setKids(el, kids) { el.replaceChildren(...kids.filter(k => k != null && k !== false)); }
const MON = ['Jan','Feb','Mar','Apr','May','Jun','Jul','Aug','Sep','Oct','Nov','Dec'];
function fmtDate(s) { const m = /^(\d{4})-(\d{2})-(\d{2})/.exec(s || ''); return m ? MON[+m[2] - 1] + ' ' + (+m[3]) + ', ' + m[1] : ''; }
function todayUTC() { const d = new Date(); return Date.UTC(d.getFullYear(), d.getMonth(), d.getDate()); }
function daysSince(s) { const m = /^(\d{4})-(\d{2})-(\d{2})/.exec(s || ''); return m ? Math.round((todayUTC() - Date.UTC(+m[1], +m[2] - 1, +m[3])) / 86400000) : null; }
function pl(n, w) { return n + ' ' + w + (n === 1 ? '' : 's'); }
function yearOf(s) { const m = /^(\d{4})-/.exec(s || ''); return m ? m[1] : 'No date'; }

/* ---------- talking to the server (google.script.run; Google already signed you in when you opened this page) ---------- */
let D = null;
class ApiError extends Error { constructor(code, msg) { super(msg); this.code = code; } }
function ppcAccessRole(role) {
  const names={ADMIN:'Administrator',DIRECTOR:'Director',SPECIALIST:'Specialist',MANAGER:'Manager',PRODUCTION_MANAGER:'Production Manager',DI_MANAGER:'D&I Manager',SAFETY_MAINTENANCE_MANAGER:'Safety & Maintenance Manager',ENGINEER_MANAGER:'Engineering Manager',SUPERVISOR:'Supervisor',PRODUCTION_SUPERVISOR:'Production Supervisor',DI_SUPERVISOR:'D&I Supervisor',MAINTENANCE_SUPERVISOR:'Maintenance Supervisor',REQUESTOR:'Requester'};
  return names[role] || String(role||'').replace(/_/g,' ');
}
function ppcAccessProfile(user) {
  if(!user || typeof user.name!=='string' || typeof user.role!=='string')return;
  const name=user.name.trim().slice(0,150),role=ppcAccessRole(user.role).slice(0,100);
  if(!name||!role)return;
  for(const id of ['accessWelcome','secureWelcome']){const e=document.getElementById(id);if(e)e.textContent='Welcome, '+name;}
  for(const id of ['accessLegend','secureRole']){const e=document.getElementById(id);if(e)e.textContent=role;}
}
function ppcNotifyHost(kind,user){
  const message={ppc:kind};
  if(user&&typeof user.name==='string'&&typeof user.role==='string')message.profile={name:user.name,role:user.role};
  // Google may nest the actual HTML-service frame inside its own wrapper.
  // Only deliver to the configured LMS origin, never to a wildcard origin.
  try{let w=window;for(let i=0;i<12&&w!==w.parent;i++){w=w.parent;w.postMessage(message,PARENT_ORIGIN);}}catch(e){}
}
function setGate(msg, err) { const g = $('#gateStatus'); g.textContent = msg; g.classList.toggle('err', !!err); $('#retry').hidden = !err; }
function api(action, args) {
  const started=performance.now();
  return new Promise((resolve, reject) => {
    if (!(window.google && google.script && google.script.run)) return reject(new ApiError('NOT_HOSTED', 'Open this page from the PPC button in the LMS.'));
    google.script.run
      .withSuccessHandler(r => { if(r&&r.performance) console.info("PPC timing",action,{roundTripMs:Math.round(performance.now()-started),...r.performance}); if (r && r.ok) resolve(r.data); else { const er = (r && r.error) || {}; reject(new ApiError(er.code || 'SERVER', er.message || 'Unexpected reply from the server.')); } })
      .withFailureHandler(() => reject(new ApiError('NETWORK', 'Could not reach the PPC server. Reload the page. If it keeps happening, sign in to Google again.')))
      .ppcCall(action, args || {});
  });
}
function gateError(e) {
  const m = {
    FORBIDDEN: 'Your Google account is not set up for PPC. Ask the administrator to add you to PPC_USERS.',
    API_OFF: 'The PPC web page is switched off by the administrator.'
  };
  setGate(m[e.code] || e.message, true);
  $('#gate').hidden = false; $('#shellStaff').hidden = true; $('#shellReq').hidden = true; ppcNotifyHost('access-error');
}
async function loadApp(early) {
  setGate('Loading your PPC requests...');
  try { if(early){const r=await early;if(r.error)throw r.error;D=r.data;}else D=await api('bootstrap'); if(D.version!=='8.1.0')throw new ApiError('VERSION','PPC frontend and backend versions differ. Ask the administrator to complete the V8.1.0 deployment.'); } catch (e) { gateError(e); return; }
  ppcAccessProfile(D.user); ppcNotifyHost('profile',D.user);
  try { showApp(); ppcNotifyHost('ready',D.user); } catch(e) { gateError(e); }
}
async function refresh() { D = await api('bootstrap'); reqSel = null; renderCurrent(); }

/* ---------- shared pieces ---------- */
const STATUS_COLS = [
  { status: 'Not Started', title: 'Not started', cls: '' },
  { status: 'In Progress', title: 'In progress', cls: 'draft' },
  { status: 'Ready for Signature', title: 'Ready for signature', cls: 'sign' },
  { status: 'Completed', title: 'Completed', cls: 'route' },
  { status: 'Published', title: 'Published', cls: 'done' }
];
const ADMIN_ONLY = ['Ready for Signature', 'Completed', 'Published'];   // only an administrator may set these (the server enforces it too)
/* The age clock. It runs while a PPC is In Progress, counted from the day it became In Progress.
   0 to 15 days: green. 16 to 29 days: yellow. 30 days or more: Overdue. */
const CLOCK_GREEN_MAX = 15, CLOCK_YELLOW_MAX = 29;
function isPending(r) { return /^PENDING-/.test((r && r.number) || ''); }
function clockStart(r) { return r.progressStart || r.submitted || ''; }
function clockDays(r) { return r.status === 'In Progress' ? daysSince(clockStart(r)) : null; }
function clockBand(d) { return d === null ? '' : d <= CLOCK_GREEN_MAX ? 'green' : d <= CLOCK_YELLOW_MAX ? 'yellow' : 'overdue'; }
const BAND_RANK = { green: 0, yellow: 1, overdue: 2, '': 3 };
/* Cards are ordered green, then yellow, then overdue, and within a colour the fewest days first.
   Rows with no running clock (not started, completed, published) come last, newest first. */
function byBand(a, b) {
  const da = clockDays(a), db = clockDays(b), r = BAND_RANK[clockBand(da)] - BAND_RANK[clockBand(db)];
  if (r) return r;
  if (da !== null && db !== null) return da - db;
  return (b.submitted || '').localeCompare(a.submitted || '');
}
const collapsed = { 'In Progress': true };            // which board columns are closed, remembered while the page is open. In progress starts closed: a click shows its documents
const IP_SHORT = { green: '0 to 15 days', yellow: '16 to 29 days', overdue: 'Overdue' };   // labels for the closed In progress column
const bandShut = {};                                   // which colour groups inside In progress are closed
const BANDS = [['green', '0 to 15 days'], ['yellow', '16 to 29 days'], ['overdue', '30 days or more, Overdue']];
const deptOpen = {};                                   // which department groups are open on the Published page
function clockBar(d) { const s = h('span'); s.style.width = Math.min(100, Math.max(2, Math.round(d / 30 * 100))) + '%'; return h('div', { class: 'age ' + clockBand(d), role: 'img', 'aria-label': d + ' days in progress, ' + clockBand(d) }, s); }
function ageBar(days, maxD) { const s = h('span'); s.style.width = (maxD ? Math.max(2, Math.round(days / maxD * 100)) : 0) + '%'; return h('div', { class: 'age', role: 'img', 'aria-label': days + ' days open' }, s); }
function btn(label, o) { o = o || {}; return h('button', { type: 'button', class: 'btn' + (o.quiet ? ' quiet' : '') + (o.primary ? ' primary' : ''), disabled: o.disabled, title: o.title, onclick: o.onclick, 'data-open': o.open, 'data-ppc': o.ppc }, label); }
function table(heads, rows, empty) {
  if (!rows.length) return h('p', { class: 'empty', text: empty });
  return h('div', { class: 'scroll' }, h('table', null, [h('thead', null, h('tr', null, heads.map(x => h('th', { text: x })))), h('tbody', null, rows)]));
}
function td(content, cls) { return h('td', { class: cls }, content); }
function openRows() { return D.register.filter(r => r.status !== 'Completed' && r.status !== 'Published'); }   // work still going: not started, in progress, ready for signature
function pendingRows() { return openRows().filter(isPending).concat(D.needsNumber); }
function maxAge() { const a = openRows().map(clockDays).filter(x => x !== null); return a.length ? Math.max.apply(null, a) : 0; }
const EDIT_STAGES = ['Request Submitted', 'Proposal Review', 'Testing', 'WI Draft', 'Approval / Routing', 'Published'];
/* Edit one numbered PPC. Only status, stage, due date, blocker and the two notes can change here, and the server enforces that.
   "In Routing" and "Published" are offered only if the PPC is already there, because they have their own rules and buttons. */
function openEdit(r) {
  if (!D.can.edit) return;
  const locked=r.status==='Not Started'&&r.review&&!['SUBMITTED','REGULAR'].includes(r.review.state);
  const invalid = !STATUS_COLS.some(c => c.status === r.status);
  const stSel = h('select', { id: 'edStatus' }, [invalid ? h('option', { value: '', text: 'Choose a status' }) : null].concat(STATUS_COLS.map(c => h('option', { value: c.status, text: c.title, disabled: !D.can.allStatuses && ADMIN_ONLY.indexOf(c.status) >= 0 && r.status !== c.status }))));
  stSel.value = invalid ? '' : r.status; if(locked)stSel.disabled=true;
  const stages = EDIT_STAGES.slice(); if (stages.indexOf(r.stage || '') < 0) stages.unshift(r.stage || '');
  const sgSel = h('select', { id: 'edStage' }, stages.map(s => h('option', { value: s, text: s || 'Not set', disabled: s === 'Published' && r.stage !== 'Published' })));
  sgSel.value = r.stage || ''; if(locked)sgSel.disabled=true;
  const due = h('input', { id: 'edDue', type: 'date', value: r.due || '' });
  const blocker = h('input', { id: 'edBlocker', type: 'text', maxlength: '600', value: r.blocker || '' });
  const pub = h('textarea', { id: 'edPublic', maxlength: '1500' }); pub.value = r.publicNotes || '';
  const internal = h('textarea', { id: 'edInternal', maxlength: '1500' }); internal.value = r.internalNotes || '';
  const msg = h('p', { class: 'editmsg', role: 'status' });
  const setMsg = (t, err) => { msg.textContent = t; msg.classList.toggle('err', !!err); };
  const syncStage = () => { Array.from(sgSel.options).forEach(o => { if (o.value === 'Published') o.disabled = stSel.value !== 'Published' && r.stage !== 'Published'; }); };
  stSel.addEventListener('change', () => {
    const s = stSel.value; let d = ({ 'Not Started': 'Request Submitted', 'Ready for Signature': 'Approval / Routing', 'Completed': 'Approval / Routing', 'Published': 'Published' })[s];
    if (s === 'In Progress') d = ['Proposal Review', 'Testing', 'WI Draft'].indexOf(sgSel.value) >= 0 ? sgSel.value : 'WI Draft';
    syncStage(); if (d) sgSel.value = d;
  });
  const onKey = e => { if (e.key === 'Escape' && !document.querySelector('.lightbox')) close(); };   // Escape closes the image viewer first, never this panel underneath it
  const close = () => { ov.remove(); document.removeEventListener('keydown', onKey); };
  let save;
  const commit = async () => {
    const ch = {};
    if (invalid && !stSel.value) { setMsg('Choose a status for this PPC.', true); return; }
    if (stSel.value && stSel.value !== r.status) ch.status = stSel.value;
    if (sgSel.value !== (r.stage || '')) ch.stage = sgSel.value;
    if (due.value !== (r.due || '')) ch.due = due.value;
    if (blocker.value !== (r.blocker || '')) ch.blocker = blocker.value;
    if (pub.value !== (r.publicNotes || '')) ch.publicNotes = pub.value;
    if (internal.value !== (r.internalNotes || '')) ch.internalNotes = internal.value;
    if (!Object.keys(ch).length) { setMsg('Nothing was changed.', true); return; }
    save.disabled = true; setMsg('Saving...');
    try {
      await api('updatePpc', { number: r.number, changes: ch, expect: { status: r.status, stage: r.stage } });
      FLASH = 'Saved ' + r.number + (ch.status ? '. Status is now ' + ch.status + '.' : '.'); close(); await refresh();
    } catch (e) { setMsg(e.code === 'WRITES_OFF' ? 'Saving from this page is switched off for now. Nothing was saved.' : e.message, true); save.disabled = false; }
  };
  save = btn('Save changes', { primary: true, onclick: commit });
  /* The five steps, in order, with one button that moves this PPC on by exactly one. A PPC starts at Not Started
     when it is submitted and ends at Published. Saving a step saves anything else typed in this panel at the same time. */
  const here = STATUS_COLS.findIndex(c => c.status === r.status);
  const stepTo = async (to) => {
    stSel.value = to; stSel.dispatchEvent(new Event('change'));
    setMsg('Moving to ' + to + '...');
    await commit();
  };
  const stepRow = h('ol', { class: 'steps' }, STATUS_COLS.map((c, i) => h('li', {
    class: (here < 0 ? '' : i < here ? 'done' : i === here ? 'now' : ''), 'aria-current': i === here ? 'step' : null
  }, [h('span', { class: 'sn', text: String(i + 1) }), h('span', { text: c.title })])));
  const next = here >= 0 && here < STATUS_COLS.length - 1 ? STATUS_COLS[here + 1] : null;
  const back = here > 0 ? STATUS_COLS[here - 1] : null;
  const blocked = s => (locked&&s.status!=='Not Started')||(!D.can.allStatuses && ADMIN_ONLY.indexOf(s.status) >= 0);
  const stepBtns = h('div', { class: 'stepbtns' }, [
    next ? btn('Move to ' + next.title, { primary: true, disabled: blocked(next), title: blocked(next) ? 'Only an administrator can set ' + next.status + '.' : '', onclick: () => stepTo(next.status) }) : h('span', { class: 'mut', text: 'This PPC is Published. It is the last step.' }),
    back ? btn('Back to ' + back.title, { quiet: true, disabled: blocked(back), title: blocked(back) ? 'Only an administrator can set ' + back.status + '.' : '', onclick: () => stepTo(back.status) }) : null,
    here < 0 ? h('span', { class: 'mut', text: 'This status is not one of the five, so choose one below first.' }) : null]);
  const stepper = h('section', { class: 'stepper' }, [h('h3', { class: 'nh', text: 'Where it is' }), stepRow, stepBtns,
    next && !blocked(next) ? h('p', { class: 'mut small', text: 'Or pick any status below to jump straight to it.' }) : null]);
  const field = (label, el, note) => h('label', null, [label, el, note ? h('small', { text: note }) : null]);
  const ov = h('div', { class: 'wz-overlay editov', role: 'dialog', 'aria-modal': 'true', 'aria-label': 'Edit ' + r.number }, h('div', { class: 'editbox' }, [
    h('h2', { text: r.number }), h('p', { class: 'sub', text: (r.title || 'Title not recorded') + (r.wi ? ' (' + r.wi + ')' : '') }),
    locked?h('p',{class:'warnbox',text:'Counterpart supervisor approval is required before this PPC can advance.'}):null,stepper,
    field('Status', stSel, D.can.allStatuses ? 'In progress starts the age clock. Completed and Published stamp today\'s date if none is set.' : 'Ready for signature, Completed and Published can be set by an administrator only.'), field('Stage', sgSel),
    field('Due date', due), field('Blocker or next action', blocker),
    field('Public update (requesters see this, and it is emailed when the PPC is routed or published)', pub), field('Internal notes (staff only)', internal),
    msg, h('div', { class: 'actions' }, [save, btn('Cancel', { quiet: true, onclick: close })]),
    D.can.attach ? attachPanel(r.number, { canAdd: true, canDelete: true }) : h('p', { class: 'mut small', text: 'Images are not set up yet. An administrator must run setupPpcAttachmentsV7.' })]));
  ov.addEventListener('click', e => { if (e.target === ov) close(); });
  document.addEventListener('keydown', onKey); document.body.append(ov); stSel.focus();
}
const IMG_TYPES = ['image/png', 'image/jpeg', 'image/gif', 'image/webp'];
const IMG_MAX_BYTES = 4 * 1024 * 1024;
function fileToBase64(file) {
  return new Promise((resolve, reject) => {
    const fr = new FileReader();
    fr.onload = () => { const s = String(fr.result || ''); const i = s.indexOf(','); resolve(i >= 0 ? s.slice(i + 1) : ''); };
    fr.onerror = () => reject(new Error('That file could not be read.'));
    fr.readAsDataURL(file);
  });
}
/* Images chosen while filling in a form, before the PPC or test exists. Nothing is sent until the record is created,
   so a half-finished form never leaves files behind. After it is created the staged images are uploaded one by one. */
function stageImages(label) {
  const picked = [], list = h('div', { class: 'staged' }), msg = h('p', { class: 'attachmsg', role: 'status' });
  const setMsg = (t, err) => { msg.textContent = t || ''; msg.classList.toggle('err', !!err); };
  function draw() {
    if (!picked.length) { setKids(list, [h('p', { class: 'mut', text: 'No images chosen yet.' })]); return; }
    setKids(list, picked.map((f, i) => h('div', { class: 'stagerow' }, [
      h('span', { class: 'fn', text: f.name || 'screenshot.png' }),
      h('span', { class: 'mut', text: Math.max(1, Math.round(f.size / 1024)) + ' KB' }),
      btn('Remove', { quiet: true, onclick: () => { picked.splice(i, 1); draw(); setMsg(''); } })])));
  }
  function take(file) {
    if (!file) { setMsg('Choose an image first.', true); return false; }
    if (IMG_TYPES.indexOf(file.type) < 0) { setMsg('Only PNG, JPEG, GIF and WebP images can be attached.', true); return false; }
    if (file.size > IMG_MAX_BYTES) { setMsg('That image is ' + (Math.round(file.size / 1048576 * 10) / 10) + ' MB. The limit is 4 MB.', true); return false; }
    if (picked.length >= 20) { setMsg('You can attach 20 images. Remove one first.', true); return false; }
    picked.push(file); draw(); setMsg('Added ' + (file.name || 'screenshot.png') + '. It is uploaded when you submit.');
    return true;
  }
  const input = h('input', { type: 'file', accept: IMG_TYPES.join(',') });
  const add = btn('Add image', { onclick: () => { if (take(input.files && input.files[0])) input.value = ''; } });
  const paste = h('div', { class: 'pastebox', tabindex: '0', title: 'Click here, then press Ctrl+V to paste a screenshot' }, 'Or click here and press Ctrl+V to paste a screenshot');
  paste.addEventListener('paste', e => {
    const files = (e.clipboardData && e.clipboardData.files) || [];
    if (!files.length) { setMsg('There is no image on the clipboard. Take a screenshot first.', true); return; }
    e.preventDefault(); take(files[0]);
  });
  const wrap = h('section', { class: 'attach stage' }, [h('h3', { class: 'nh', text: label || 'Images (optional)' }), list,
    h('div', { class: 'attachadd' }, [input, add]), paste, msg,
    h('p', { class: 'mut small', text: 'PNG, JPEG, GIF or WebP, up to 4 MB each. They are uploaded only when you submit, and only people allowed to see this request can view them.' })]);
  draw();
  /* Upload everything that was staged. Returns a short message about anything that failed, so a lost image is never silent. */
  wrap.upload = async (number, test) => {
    const failed = [];
    for (let i = 0; i < picked.length; i++) {
      const f = picked[i];
      try {
        const data = await fileToBase64(f);
        await api('addAttachment', { number: number, test: test || '', name: f.name || 'screenshot.png', data: data });
      } catch (e) { failed.push((f.name || 'an image') + ' (' + e.message + ')'); }
    }
    const done = picked.length - failed.length;
    picked.length = 0; draw();
    return { done: done, failed: failed };
  };
  wrap.count = () => picked.length;
  wrap.clear = () => { picked.length = 0; draw(); setMsg(''); };
  return wrap;
}
/* Images for one PPC. The server re-checks who you are on every list, every view and every upload, so this panel
   only decides what to show. Pictures are fetched one at a time and never cached on disk. */
function attachPanel(ppc, opts) {
  opts = opts || {};
  const testId = opts.test || '';
  const grid = h('div', { class: 'thumbs' }), msg = h('p', { class: 'attachmsg', role: 'status' });
  const setMsg = (t, err) => { msg.textContent = t || ''; msg.classList.toggle('err', !!err); };
  const wrap = h('section', { class: 'attach' }, [h('h3', { class: 'nh', text: opts.title || 'Images' }), grid, msg]);
  let busy = false;
  async function open(it) {
    const box = h('div', { class: 'lightbox', role: 'dialog', 'aria-modal': 'true', 'aria-label': it.name });
    const close = () => { box.remove(); document.removeEventListener('keydown', onKey); };
    const onKey = e => { if (e.key === 'Escape') close(); };
    const body = h('div', { class: 'lbbody' }, h('p', { class: 'mut', text: 'Loading ' + it.name + '...' }));
    box.append(h('div', { class: 'lbbar' }, [h('b', { text: it.name }), h('span', { class: 'grow' }), btn('Close', { quiet: true, onclick: close })]), body);
    box.addEventListener('click', e => { if (e.target === box) close(); });
    document.addEventListener('keydown', onKey); document.body.append(box);
    try {
      const full = await api('getAttachment', { id: it.id });
      setKids(body, [h('img', { src: full.dataUrl, alt: it.caption || it.name }), it.caption ? h('p', { class: 'cap', text: it.caption }) : null]);
    } catch (e) { setKids(body, [h('p', { class: 'err', text: e.message })]); }
  }
  async function load() {
    setKids(grid, [h('p', { class: 'mut', text: 'Loading images...' })]);
    let items = [];
    try { items = (await api('listAttachments', { number: ppc, test: testId })).items || []; }
    catch (e) { setKids(grid, [h('p', { class: 'err', text: e.message })]); return; }
    if (!items.length) setKids(grid, [h('p', { class: 'mut', text: 'No images yet.' })]);
    else setKids(grid, items.map(it => {
      const fig = h('figure', { class: 'thumb' });
      const img = h('img', { alt: it.caption || it.name });
      const btns = [btn('View', { quiet: true, onclick: () => open(it) })];
      if (opts.canDelete) btns.push(btn('Delete', { quiet: true, onclick: async () => {
        if (!confirm('Delete ' + it.name + '? It is removed from this PPC and moved to the Drive bin.')) return;
        try { await api('deleteAttachment', { id: it.id }); setMsg('Deleted ' + it.name + '.'); load(); }
        catch (e) { setMsg(e.message, true); } } }));
      fig.append(img, h('figcaption', null, [h('span', { class: 'fn', text: it.caption || it.name }), h('span', { class: 'mut', text: Math.max(1, Math.round(it.bytes / 1024)) + ' KB, added by ' + it.by.split('@')[0] + (it.at ? ' on ' + fmtDate(it.at) : '') }), h('span', { class: 'tb' }, btns)]));
      let triedFull = false;
      const giveUp = () => { if (img.isConnected) img.replaceWith(h('div', { class: 'nothumb', text: 'Preview unavailable' })); };
      img.addEventListener('error', () => {            // Drive's small preview can be missing or unreadable; fall back to the real image once
        if (triedFull) { giveUp(); return; }
        triedFull = true;
        api('getAttachment', { id: it.id }).then(f => { img.src = f.dataUrl; }).catch(giveUp);
      });
      api('getAttachment', { id: it.id, size: 'thumb' }).then(t => { img.src = t.dataUrl; }).catch(giveUp);
      return fig;
    }));
  }
  async function send(file, caption) {
    if (busy) return;
    if (!file) { setMsg('Choose an image first.', true); return; }
    if (IMG_TYPES.indexOf(file.type) < 0) { setMsg('Only PNG, JPEG, GIF and WebP images can be attached.', true); return; }
    if (file.size > IMG_MAX_BYTES) { setMsg('That image is ' + (Math.round(file.size / 1048576 * 10) / 10) + ' MB. The limit is 4 MB.', true); return; }
    busy = true; setMsg('Uploading ' + (file.name || 'image') + '...');
    try {
      const data = await fileToBase64(file);
      await api('addAttachment', { number: ppc, test: testId, name: file.name || 'screenshot.png', data: data, caption: caption || '' });
      setMsg('Added ' + (file.name || 'image') + '.'); await load();
    } catch (e) { setMsg(e.code === 'WRITES_OFF' ? 'Saving from this page is switched off for now. Nothing was uploaded.' : e.message, true); }
    busy = false;
  }
  if (opts.canAdd) {
    const input = h('input', { type: 'file', id: 'imgFile-' + ppc + (testId ? '-' + testId : ''), accept: IMG_TYPES.join(',') });
    const cap = h('input', { type: 'text', maxlength: '300', placeholder: 'What does this image show? (optional)' });
    const add = btn('Add image', { onclick: async () => { await send(input.files && input.files[0], cap.value); input.value = ''; cap.value = ''; } });
    const paste = h('div', { class: 'pastebox', tabindex: '0', title: 'Click here, then press Ctrl+V to paste a screenshot' }, 'Or click here and press Ctrl+V to paste a screenshot');
    paste.addEventListener('paste', async e => {
      const items = (e.clipboardData && e.clipboardData.files) || [];
      if (!items.length) { setMsg('There is no image on the clipboard. Take a screenshot first.', true); return; }
      e.preventDefault(); await send(items[0], cap.value); cap.value = '';
    });
    wrap.append(h('div', { class: 'attachadd' }, [input, cap, add]), paste);
  }
  wrap.append(h('p', { class: 'mut small', text: 'PNG, JPEG, GIF or WebP, up to 4 MB each, 20 per PPC. Images are kept in the document control Drive folder and are only shown to people allowed to see this PPC.' }));
  load();
  return wrap;
}
/* A standalone Images window, used for a test and anywhere else that has no edit panel. */
function openImages(ppc, test, title) {
  const onKey = e => { if (e.key === 'Escape' && !document.querySelector('.lightbox')) close(); };
  const close = () => { ov.remove(); document.removeEventListener('keydown', onKey); };
  const ov = h('div', { class: 'wz-overlay editov', role: 'dialog', 'aria-modal': 'true', 'aria-label': title || 'Images' },
    h('div', { class: 'editbox' }, [h('h2', { text: title || 'Images' }), h('p', { class: 'sub', text: ppc }),
      attachPanel(ppc, { test: test, canAdd: true, canDelete: true, title: 'Images' }),
      h('div', { class: 'actions' }, btn('Close', { quiet: true, onclick: close }))]));
  ov.addEventListener('click', e => { if (e.target === ov) close(); });
  document.addEventListener('keydown', onKey); document.body.append(ov);
}
const NOT_BUILT = 'Not switched on yet. This button needs a backend step that is built after sign-in is confirmed.';

/* ---------- staff views ---------- */
/* R11: preferences are presentation-only, scoped to authenticated account. */
const PPC_APPEARANCES = [['original','Original PPC'],['98','Windows 98 Classic'],['xp','Windows XP Luna'],['future','Future Command Center']];
const PPC_SCHEMES = [['original','Original Beige','#584a2d','#e5ddc7'],['blue','Royal Blue','#2456ad','#dce8fa'],['green','Olive Green','#526b36','#dce5cd'],['silver','Silver','#666d83','#dfe2e9'],['teal','Zenni Teal','#17696d','#d4e8e7'],['purple','Royal Purple','#67449a','#e6dcf4'],['dark','Midnight','#34445e','#1d293b'],['red','Crimson','#943c3c','#edd9d5'],['cyan','Cyber Cyan','#087f98','#142b39']];
let ppcAppearance = {style:'original',scheme:'original'};
function ppcAppearanceKey(){const email=String(D?.user?.email||'').trim().toLowerCase();return email?'ppc.appearance.v1:'+email:null;}
function ppcValidAppearance(v){return {style:PPC_APPEARANCES.some(x=>x[0]===v?.style)?v.style:'original',scheme:PPC_SCHEMES.some(x=>x[0]===v?.scheme)?v.scheme:'original'};}
function ppcApplyAppearance(v,save=false){ppcAppearance=ppcValidAppearance(v);for(const id of ['shellStaff','shellReq']){const el=document.getElementById(id);if(!el)continue;el.dataset.ppcStyle=ppcAppearance.style;el.dataset.ppcScheme=ppcAppearance.scheme;}if(save){try{const key=ppcAppearanceKey();if(key)localStorage.setItem(key,JSON.stringify(ppcAppearance));}catch(e){/* storage may be blocked in embedded browsers */}}}
function ppcRestoreAppearance(){let v=null;try{const key=ppcAppearanceKey();if(key)v=JSON.parse(localStorage.getItem(key)||'null');}catch(e){}ppcApplyAppearance(v);}
function ppcAppearanceControls(){const box=h('div',{class:'ppc-theme-settings'}),styles=h('div',{class:'ppc-theme-options'}),colors=h('div',{class:'ppc-theme-options'}),status=h('p',{class:'mut',role:'status'});const draw=()=>{styles.replaceChildren(...PPC_APPEARANCES.map(([id,label])=>h('button',{type:'button',class:'ppc-theme-choice','aria-pressed':String(ppcAppearance.style===id),onclick:()=>{ppcApplyAppearance({...ppcAppearance,style:id},true);draw();}},label)));colors.replaceChildren(...PPC_SCHEMES.map(([id,label,a,b])=>{const sw=h('span',{class:'ppc-theme-swatch','aria-hidden':'true'});sw.style.background='linear-gradient(90deg,'+a+' 65%,'+b+' 65%)';return h('button',{type:'button',class:'ppc-theme-choice','aria-pressed':String(ppcAppearance.scheme===id),onclick:()=>{ppcApplyAppearance({...ppcAppearance,scheme:id},true);draw();}},[sw,label]);}));status.textContent='Current appearance: '+PPC_APPEARANCES.find(x=>x[0]===ppcAppearance.style)[1]+' / '+PPC_SCHEMES.find(x=>x[0]===ppcAppearance.scheme)[1];};box.append(h('h2',{text:'Interface design'}),styles,h('h2',{text:'Color scheme'}),colors,status,btn('Restore original appearance',{onclick:()=>{ppcApplyAppearance({style:'original',scheme:'original'},true);draw();}}),btn('View PPC Dashboard',{onclick:()=>{if(D.view==='staff')show('overview');else renderRequester();}}),h('p',{class:'mut',text:'Changes apply instantly to both dashboards. Preferences are saved in this browser when storage is available. Official SOP forms and secure access retain their original design.'}));draw();return box;}
function ppcAppearanceView(){return h('section',{class:'view',id:'v-appearance'},[h('h1',{text:'Appearance Settings'}),h('p',{class:'lead',text:'Personalize your workspace without changing its workflow.'}),ppcAppearanceControls()]);}
function ppcRequesterAppearance(){const root=$('#rview');const existing=$('#ppc-requester-appearance');if(existing){existing.remove();return;}root.prepend(h('section',{id:'ppc-requester-appearance'},[h('h2',{text:'Appearance Settings'}),ppcAppearanceControls()]));}
const VIEWS = [['overview', 'PPC Dashboard'], ['tests', 'PPC Dashboard TEST'], ['guide', 'Quick Start Guide'], ['published', 'Published documents'], ['missing', 'Missing PPC, need update'], ['routing', 'Completed PPC\'s Ready for Signatures'], ['updates', 'Update requests'], ['years', 'Year records'], ['appearance', 'Appearance Settings']];
let currentView = 'overview', currentYear = null, mailSel = null, mailEv = 'routed';
function token(r, cls) {
  const kids = [h('p', { class: 'num', text: isPending(r) ? 'PPC number pending' : r.number }), h('p', { class: 'ttl', text: r.title || 'Title not recorded' }), h('p', { class: 'who', text: (r.requestor || 'Requester not recorded') + (r.wi ? ', ' + r.wi : '') })];
  if (r.stage) kids.push(h('p', { class: 'sub', text: r.stage }));
  const d = clockDays(r);
  if (d !== null) {
    const band = clockBand(d);
    kids.push(clockBar(d));
    kids.push(h('p', { class: 'days ' + band, title: r.progressStart ? '' : 'Counted from the submitted date, because the day it became In Progress was not recorded.' }, [d + (d === 1 ? ' day' : ' days') + ' in progress', band === 'overdue' ? h('span', { class: 'flagover', text: 'Overdue' }) : null]));
  } else if (r.status === 'Completed' && r.routing) kids.push(h('p', { class: 'days', text: 'Completed ' + fmtDate(r.routing) }));
  else if (r.status === 'Published' && r.published) kids.push(h('p', { class: 'days', text: 'Published ' + fmtDate(r.published) }));
  else if (r.submitted) kids.push(h('p', { class: 'days', text: 'Submitted ' + fmtDate(r.submitted) }));
  const pics = (D.imageCounts || {})[r.number] || 0;
  if (pics) kids.push(h('p', { class: 'haspic', text: pics === 1 ? '1 image' : pics + ' images' }));
  if(r.status==='Not Started'&&r.review){const ok=['SUBMITTED','REGULAR'].includes(r.review.state);kids.push(h('p',{class:'v802review '+(ok?'ready':'waiting'),text:ok?(r.review.state==='REGULAR'?'Regular workflow — ready to start':'Required approvals complete — ready to start'):r.review.state==='CORRECTION'?'Returned for correction':r.review.state==='REVIEW_REQUIRED'?'Administrator reconciliation required':r.review.state==='REVIEW_ASSIGNMENT'?'Awaiting Specialist / Admin review':'Supervisor approvals: '+r.review.approved+' / '+r.review.required}),r.review.canOpen?btn(D.can.management?'Review PPC':'Open PPC document',{onclick:()=>D.can.management?openV8Queue(r.number):openOwnPpc808(r.number)}):null);}
  if (D.can.edit) kids.push(h('button', { type: 'button', class: 'tokedit', onclick: () => openEdit(r) }, 'Edit'));
  return h('li', { class: 'tok ' + cls }, kids);
}
function vOverview() {
  const open = openRows(), pend = pendingRows(), numbered = open.filter(r => !isPending(r)), maxD = maxAge(), openTotal = open.length + D.needsNumber.length;
  const pubRows = D.register.filter(r => r.status === 'Published'), pubTotal = D.published.length + pubRows.length;
  const overdue = open.filter(r => clockBand(clockDays(r)) === 'overdue');
  const items = [];
  if (overdue.length) items.push([h('span', null, [h('b', { text: pl(overdue.length, 'PPC') + ' ' + (overdue.length === 1 ? 'is' : 'are') + ' overdue (30 days or more in progress): ' }), overdue.map(r => (isPending(r) ? (r.wi || r.title || 'pending request') : r.number) + ' (' + clockDays(r) + ' days)').join(', ') + '.']), null, null, 'red']);
  if (pend.length) items.push([h('span', null, [h('b', { text: pl(pend.length, 'open request') + ' ' + (pend.length === 1 ? 'has' : 'have') + ' no PPC number.' }), ' The longest has waited ' + Math.max.apply(null, pend.map(r => daysSince(clockStart(r)) || 0)) + ' days.']), 'Open Missing PPC, need update', 'missing', '']);
  const noTest = numbered.filter(r => r.stage === 'Testing' && !D.tests.some(t => t.ppc === r.number));
  if (noTest.length) items.push([h('span', null, [h('b', { text: pl(noTest.length, 'PPC') + ' ' + (noTest.length === 1 ? 'is' : 'are') + ' in the Testing stage with no test recorded: ' }), noTest.map(r => r.number).join(' and ') + '. Without a test end date, no reminder can be sent.']), 'Open PPC Testing Dashboard', 'tests', 'amber']);
  const sign = open.filter(r => r.status === 'Ready for Signature');
  if (sign.length) items.push([h('span', null, [h('b', { text: pl(sign.length, 'PPC') + ' ' + (sign.length === 1 ? 'is' : 'are') + ' ready for signature: ' }), sign.map(r => r.number).join(', ') + '.']), 'Open Completed PPC\'s Ready for Signatures', 'routing', 'blue']);
  const odd = D.register.filter(r => !STATUS_COLS.some(c => c.status === r.status));
  const att = h('section', null, [h('h2', { text: 'Needs attention' }), items.length ? h('ul', { class: 'attn' }, items.map(i => h('li', null, [h('div', null, [h('span', { class: 'dot ' + i[3] }), i[0]]), i[1] ? h('a', { class: 'btn', href: '#' + i[2], onclick: e => { e.preventDefault(); show(i[2]); } }, i[1]) : null]))) : h('p', { class: 'empty', text: 'Nothing needs attention right now.' })]);
  const colFor = c => {
    const rows = (c.status === 'Published' ? pubRows : D.register.filter(r => r.status === c.status)).slice().sort(byBand);
    const count = c.status === 'Published' ? pubTotal : rows.length;
    const shut = !!collapsed[c.status];
    const head = h('button', { type: 'button', class: 'colhead', 'aria-expanded': String(!shut), title: (shut ? 'Open' : 'Close') + ' the ' + c.title + ' column',
      onclick: () => { collapsed[c.status] = !shut; rebuild('overview'); } },
      [h('span', { class: 'caret', 'aria-hidden': 'true', text: shut ? '+' : '\u2212' }), h('h3', { text: c.title }), h('span', { class: 'c', text: String(count) })]);
    if (shut && c.status === 'In Progress') {   // closed, but the counts per age range stay visible, so Overdue is never hidden
      const sum = BANDS.map(p => { const n = rows.filter(r => clockBand(clockDays(r)) === p[0]).length;
        return h('li', { class: 'ipsum ' + p[0] + (n ? ' hot' : '') }, [h('span', { class: 'sw ' + p[0], 'aria-hidden': 'true' }), h('span', { class: 'bl', text: IP_SHORT[p[0]] }), h('span', { class: 'n', text: String(n) })]); });
      const noClock = rows.filter(r => clockDays(r) === null).length;
      if (noClock) sum.push(h('li', { class: 'ipsum' }, [h('span', { class: 'bl', text: 'No start date' }), h('span', { class: 'n', text: String(noClock) })]));
      return h('div', { class: 'col ' + c.cls + ' collapsed' }, [head, h('ul', { class: 'ipsums', 'aria-label': 'In progress by age' }, sum),
        count ? h('button', { type: 'button', class: 'btn ipshow', onclick: () => { collapsed[c.status] = false; rebuild('overview'); } }, count === 1 ? 'Show 1 document' : 'Show ' + count + ' documents') : h('p', { class: 'none small', text: 'Nothing in progress.' })]);
    }
    if (shut) return h('div', { class: 'col ' + c.cls + ' collapsed' }, [head, h('p', { class: 'none', text: count === 1 ? '1 hidden' : count + ' hidden' })]);
    if (c.status === 'In Progress') {
      const kids = [head];
      BANDS.forEach(p => {
        const key = p[0], list = rows.filter(r => clockBand(clockDays(r)) === key), shutB = bandShut[key] === true;
        const bh = h('button', { type: 'button', class: 'bandhead ' + key, 'aria-expanded': String(!shutB), title: (shutB ? 'Open' : 'Close') + ' ' + p[1],
          onclick: () => { bandShut[key] = !shutB; rebuild('overview'); } },
          [h('span', { class: 'caret', 'aria-hidden': 'true', text: shutB ? '+' : '\u2212' }), h('span', { class: 'sw ' + key, 'aria-hidden': 'true' }), h('span', { class: 'bl', text: p[1] }), h('span', { class: 'n', text: String(list.length) })]);
        kids.push(h('div', { class: 'band ' + key }, [bh, shutB ? null : (list.length ? h('ul', null, list.map(r => token(r, c.cls))) : h('p', { class: 'none small', text: 'None in this range.' }))]));
      });
      const noClock = rows.filter(r => clockDays(r) === null);
      if (noClock.length) kids.push(h('div', { class: 'band' }, [h('p', { class: 'bandplain', text: pl(noClock.length, 'with no start date recorded') }), h('ul', null, noClock.map(r => token(r, c.cls)))]));
      return h('div', { class: 'col ' + c.cls }, kids);
    }
    if (c.status === 'Published') return h('div', { class: 'col done' }, [head, rows.length ? h('ul', null, rows.slice(0, 8).map(r => token(r, 'done'))) : null,
      h('div', { class: 'arch' }, [h('p', { text: D.published.length + ' older completed requests are not on this board.' }), h('a', { class: 'btn', href: '#published', onclick: e => { e.preventDefault(); show('published'); } }, 'See all published documents')])]);
    return h('div', { class: 'col ' + c.cls }, [head, rows.length ? h('ul', null, rows.map(r => token(r, c.cls))) : h('p', { class: 'none', text: ({ 'Not Started': 'No PPC is waiting to start.', 'Ready for Signature': 'No PPC is waiting for management signatures.', 'Completed': 'No PPC is marked Completed.' })[c.status] || 'Nothing here.' })]);
  };
  const cols = STATUS_COLS.map(colFor);
  const flow = h('div', { class: 'flow' }, cols);
  flow.style.gridTemplateColumns = STATUS_COLS.map(c => collapsed[c.status] ? 'minmax(118px,0.34fr)' : 'minmax(0,1fr)').join(' ');   // a closed column keeps enough room for its heading to read properly
  return h('div', { class: 'view', id: 'v-overview' }, [h('h1', { text: APP_NAME }),
    h('p', { class: 'lead' }, [h('strong', { text: pl(openTotal, 'request') + (openTotal === 1 ? ' is' : ' are') + ' open. ' }), numbered.length + ' ' + (numbered.length === 1 ? 'has' : 'have') + ' a PPC number and ' + pend.length + ' ' + (pend.length === 1 ? 'is' : 'are') + ' still waiting for one.' + (overdue.length ? ' ' + overdue.length + ' ' + (overdue.length === 1 ? 'is' : 'are') + ' overdue.' : '') + (maxD ? ' The longest in progress has been going ' + maxD + ' days.' : '')]),
    odd.length ? h('div', { class: 'banner' }, [pl(odd.length, 'register row') + ' ' + (odd.length === 1 ? 'has' : 'have') + ' a status that is not one of the five (' + odd.map(r => (isPending(r) ? 'pending ' + (r.wi || '') : r.number) + ' says "' + r.status + '"').join('; ') + '), so ' + (odd.length === 1 ? 'it is' : 'they are') + ' not shown on the board. ', ...(D.can.edit ? odd.map(r => btn('Fix ' + (isPending(r) ? (r.wi || 'pending request') : r.number), { onclick: () => openEdit(r) })) : ['Ask someone who can edit to fix it.'])]) : null,
    h('section', { class: 'boardfirst' }, [h('h2', { text: 'Where the PPCs are' }), h('p', { class: 'hint', text: 'The age clock runs while a PPC is In Progress, counted from the day it became In Progress. The In progress column opens closed with its counts showing; click its heading to show the documents. Click any column heading, or a colour heading, to close it.' }), flow]),
    att]);
}
function vMissing() {
  const need = pendingRows();
  const rows = need.map(r => { const d = r.status === 'In Progress' ? clockDays(r) : daysSince(r.submitted); const inReg = D.register.indexOf(r) >= 0; return h('tr', null, [td([h('b', { text: r.wi || 'No WI recorded' }), h('br'), h('span', { class: 'mut', text: r.title || 'Title not recorded' })]), td(r.requestor || ''), td(fmtDate(r.submitted)), td(d === null ? '' : [r.status === 'In Progress' ? clockBar(d) : null, h('span', { class: 'n', text: String(d) })], 'bar'), td(r.status + (r.stage ? ', ' + r.stage : '')), td([btn('Issue PPC number', { disabled: true, title: NOT_BUILT }), ' ', btn('Close request', { quiet: true, disabled: true, title: NOT_BUILT }), D.can.edit && inReg ? ' ' : null, D.can.edit && inReg ? btn('Edit', { quiet: true, onclick: () => openEdit(r) }) : null], 'act')]); });
  return h('div', { class: 'view', id: 'v-missing', hidden: true }, [h('h1', { text: 'Missing PPC, need update' }),
    h('p', { class: 'lead' }, [h('strong', { text: need.length ? pl(need.length, 'open request') + ' ' + (need.length === 1 ? 'has' : 'have') + ' no PPC number.' : 'Every open request has a PPC number.' }), need.length ? ' They are on the register with the status the source sheet gives them. New requests with no WI number will land here too.' : '']),
    h('section', null, [h('h2', { text: 'Decide each one' }), h('p', { class: 'hint', text: 'You can edit these now. Issue PPC number and Close request are switched on in a later step. No number is ever guessed.' }), table(['Request', 'Requested by', 'Submitted', 'Days in progress', 'Status, stage', 'Action'], rows, 'Nothing is waiting for a PPC number.')])]);
}
function vTests() {
  const open = openRows().filter(r => !isPending(r)), cfg = D.config, noTest = open.filter(r => r.stage === 'Testing' && !D.tests.some(t => t.ppc === r.number));
  const rows1 = noTest.map(r => h('tr', null, [td([h('b', { text: r.number }), h('br'), h('span', { class: 'mut', text: r.title })]), td(r.requestor || ''), td('No test recorded'), td(r.canTest&&D.can.test?btn('Create a PPC test', { open: 'test', ppc: r.number }):'View only', 'act')]));
  const rows2 = D.tests.map(t => { const d = daysSince(t.end); return h('tr', null, [td([h('b', { text: t.ppc }), h('br'), h('span', { class: 'mut', text: t.id })]), td([t.owner, h('br'), h('span', { class: 'mut', text: t.ownerEmail })]), td(fmtDate(t.end) + (d === null ? '' : d > 0 ? ', ended ' + pl(d, 'day') + ' ago' : d === 0 ? ', ends today' : ', ends in ' + pl(-d, 'day'))), td(t.result), td([D.can.test&&D.writes&&D.register.some(r=>r.number===t.ppc&&r.canTest)?btn('Edit test',{onclick:()=>openTest808(t.id)}):null,D.can.attach ? btn('Images' + (((D.imageCounts || {})[t.id]) ? ' (' + D.imageCounts[t.id] + ')' : ''), { quiet: true, onclick: () => openImages(t.ppc, t.id, 'Images for test ' + t.id) }) : null, ' ', btn('Send reminder now', { quiet: true, disabled: true, title: NOT_BUILT })], 'act')]); });
  const kv = [['Automatic check', 'Once a day, around 8 AM, after the daily trigger is installed.'], ['When it reminds', 'From ' + cfg.reminderLeadDays + ' days before the test end date, and every ' + cfg.reminderCooldownDays + ' days after it passes, until the PPC is published.'], ['Who gets it', 'The document specialist, or the requester if no specialist is recorded. Adding the test owner is a backend change.'], ['Minimum test length', cfg.minTestDays + ' calendar days, enforced by the server as well as the form.'], ['Email mode', cfg.emailMode === 'LIVE' ? 'Live. Reminders are emailed and logged.' : 'Dry run. Reminders are logged but not sent until PPC_CONFIG EMAIL_MODE is LIVE.']];
  return h('div', { class: 'view', id: 'v-tests', hidden: true }, [h('h1', { text: 'Active PPC test and reminders' }),
    h('p', { class: 'lead' }, [h('strong', { text: D.tests.length ? pl(D.tests.length, 'test') + ' recorded.' : 'No test has been recorded yet, so no reminder is scheduled.' })]),
    h('section', null, [h('h2', { text: 'PPCs in the Testing stage with no test record' }), table(['PPC', 'Requested by', 'Test', 'Action'], rows1, 'Every PPC in the Testing stage has a test.')]),
    h('section', null, [h('h2', { text: 'Recorded tests' }), table(['PPC and test', 'Owner', 'Ends', 'Result', 'Action'], rows2, 'No tests recorded.')]),
    h('section', null, [h('h2', { text: 'How reminders work' }), h('dl', { class: 'kv' }, kv.flatMap(p => [h('dt', { text: p[0] }), h('dd', { text: p[1] })]))])]);
}
function mailBox() {
  const r = D.register.find(x => x.number === mailSel), box = h('div', { id: 'mailbox' });
  if (!r) return box;
  const note = r.publicNotes || '', imported = /^Imported from legacy source/.test(note);
  box.append(h('p', { class: 'mailhead' }, ['To: ', h('b', { text: r.requestorEmail || '(no email on file, nothing would be sent)' }), h('br'), 'Subject: ', h('b', { text: 'PPC ' + mailEv + ': ' + r.number })]),
    h('div', { class: 'mail', text: 'PPC ' + r.number + '\nDocument: ' + (r.title || '') + '\nStage: ' + (mailEv === 'published' ? 'Published' : 'Approval / Routing') + '\nPublic update: ' + (note || 'Please contact your document specialist.') }));
  if (imported) box.append(h('p', { class: 'warnbox', text: 'The public update is still the import note. Write a real update, or clear it, before email goes live. When it is blank, the email says "Please contact your document specialist."' }));
  box.append(h('p', { class: 'mut', text: 'Sent from the script owner\'s Google account. Email mode: ' + (D.config.emailMode === 'LIVE' ? 'Live.' : 'Dry run, so nothing is sent yet.') + ' Every attempt is logged in PPC_AUDIT.' }));
  return box;
}
function vRouting() {
  const sign = D.register.filter(r => r.status === 'Ready for Signature').slice().sort((a, b) => (a.submitted || '').localeCompare(b.submitted || ''));   // oldest submitted first
  const done = D.register.filter(r => r.status === 'Completed'); if ((!mailSel || !done.some(r => r.number === mailSel)) && done.length) mailSel = done[0].number;
  const who = r => td([r.requestor || '', h('br'), h('span', { class: 'mut', text: r.requestorEmail || 'no email on file' })]);
  const rowsS = sign.map(r => h('tr', null, [td([h('b', { text: isPending(r) ? 'PPC number pending' : r.number }), h('br'), h('span', { class: 'mut', text: r.title || 'Title not recorded' })]), who(r), td([r.submitted ? fmtDate(r.submitted) : 'Not recorded', r.stage ? h('br') : null, r.stage ? h('span', { class: 'mut', text: r.stage }) : null]), td([D.can.edit ? btn('Edit', { quiet: true, onclick: () => openEdit(r) }) : null], 'act')]));
  const rows = done.map(r => { const d = daysSince(r.routing); return h('tr', null, [td([h('b', { text: r.number }), h('br'), h('span', { class: 'mut', text: r.title })]), who(r), td(r.routing ? [fmtDate(r.routing), h('br'), h('span', { class: 'mut', text: d + ' days ago' })] : 'No completed date'), td([btn('Preview email', { quiet: true, onclick: () => { mailSel = r.number; renderMail(); } }), ' ', D.can.edit ? btn('Edit', { quiet: true, onclick: () => openEdit(r) }) : null, ' ', btn('Send email', { disabled: true, title: NOT_BUILT })], 'act')]); });
  const seg = (ev, label) => h('button', { type: 'button', class: 'seg' + (mailEv === ev ? ' on' : ''), 'aria-pressed': String(mailEv === ev), onclick: () => { mailEv = ev; renderMail(); } }, label);
  return h('div', { class: 'view', id: 'v-routing', hidden: true }, [h('h1', { text: 'Completed PPC\'s Ready for Signatures' }),
    h('p', { class: 'lead' }, [h('strong', { text: pl(sign.length, 'PPC') + (sign.length === 1 ? ' is' : ' are') + ' ready for signature and ' + done.length + (done.length === 1 ? ' is' : ' are') + ' Completed.' }), ' Setting a status from the Edit panel does not send email. The email buttons are switched on in a later step.']),
    h('section', null, [h('h2', { text: 'Ready for signature' }), h('p', { class: 'hint', text: 'Waiting for management signatures, oldest request first. Recording signatures from this page is not built yet.' }), table(['PPC', 'Requested by', 'Submitted, stage', 'Action'], rowsS, 'No PPC is waiting for management signatures.')]),
    h('section', null, [h('h2', { text: 'Completed' }), table(['PPC', 'Requested by', 'Completed on', 'Action'], rows, 'No PPC is marked Completed.')]),
    h('section', null, [h('h2', { text: 'Email the requester will receive' }), h('div', { class: 'tabs2', role: 'group', 'aria-label': 'Email event' }, [seg('routed', 'Completed'), seg('published', 'Published')]), mailBox()])]);
}
function renderMail() { const v = $('#v-routing'); if (!v) return; const old = v.children[3]; const fresh = vRouting(); v.replaceWith(fresh); fresh.hidden = currentView !== 'routing'; }
let pubFilter = '';
function deptLabel(code) { const c = String(code || '').trim(); if (!c) return 'No department recorded'; const hit = (D.departments || []).filter(d => d.code === c)[0]; return hit ? hit.label + ' (' + c + ')' : c; }
function vPublished() {
  const all = D.published.concat(D.register.filter(r => r.status === 'Published'));
  const q = pubFilter.trim().toLowerCase();
  const match = r => !q || [r.number, r.title, r.wi, r.requestor, r.specialist].some(v => String(v || '').toLowerCase().indexOf(q) >= 0);
  const rows = all.filter(match);
  const groups = {}; rows.forEach(r => { const k = deptLabel(r.department); (groups[k] = groups[k] || []).push(r); });
  const names = Object.keys(groups).sort((a, b) => groups[b].length - groups[a].length || a.localeCompare(b));
  const dated = rows.filter(r => r.published).length;
  const box = h('input', { type: 'search', id: 'pubSearch', placeholder: 'Search PPC number, title, WI, requester or specialist', value: pubFilter });
  box.addEventListener('input', () => { pubFilter = box.value; rebuild('published'); const el = $('#pubSearch'); if (el) { el.focus(); el.setSelectionRange(el.value.length, el.value.length); } });
  const sections = names.map(name => {
    const list = groups[name].slice().sort((a, b) => (b.published || '').localeCompare(a.published || '') || (b.submitted || '').localeCompare(a.submitted || ''));
    const open = q ? true : !!deptOpen[name];
    const head = h('button', { type: 'button', class: 'dephead', 'aria-expanded': String(open), onclick: () => { deptOpen[name] = !open; rebuild('published'); } },
      [h('span', { class: 'caret', 'aria-hidden': 'true', text: open ? '\u2212' : '+' }), h('b', { text: name }), h('span', { class: 'n', text: String(list.length) })]);
    if (!open) return h('section', { class: 'depgroup' }, head);
    const trs = list.map(r => h('tr', null, [td(h('b', { text: r.number || 'No PPC number' })), td(r.wi || ''), td(r.title || h('span', { class: 'mut', text: 'Title not recorded' })), td(r.requestor || ''), td(r.specialist || ''), td(r.published ? fmtDate(r.published) : h('span', { class: 'mut', text: 'No date recorded' }))]));
    return h('section', { class: 'depgroup' }, [head, table(['PPC number', 'Work instruction', 'Title', 'Requested by', 'Specialist', 'Published'], trs, 'None.')]);
  });
  return h('div', { class: 'view', id: 'v-published', hidden: true }, [h('h1', { text: 'Published documents' }),
    h('p', { class: 'lead' }, [h('strong', { text: pl(all.length, 'published document') + '.' }), ' Grouped by department. ' + dated + ' of ' + rows.length + ' shown ' + (dated === 1 ? 'has' : 'have') + ' a published date recorded.']),
    h('div', { class: 'pubtools' }, [box, btn('Open every department', { quiet: true, onclick: () => { names.forEach(n => { deptOpen[n] = true; }); rebuild('published'); } }), btn('Close every department', { quiet: true, onclick: () => { names.forEach(n => { deptOpen[n] = false; }); rebuild('published'); } }), btn('Download as CSV', { quiet: true, onclick: () => downloadPublished(rows) })]),
    q && !rows.length ? h('p', { class: 'empty', text: 'Nothing matches "' + pubFilter + '".' }) : null,
    h('section', null, sections)]);
}
function downloadPublished(list) {
  const heads = ['Department', 'PPC number', 'Work instruction', 'Title', 'Requested by', 'Specialist', 'Published'];
  const lines = [heads].concat(list.slice().sort((a, b) => deptLabel(a.department).localeCompare(deptLabel(b.department)) || (b.published || '').localeCompare(a.published || ''))
    .map(r => [deptLabel(r.department), r.number || '', r.wi || '', r.title || '', r.requestor || '', r.specialist || '', fmtDate(r.published)])).map(r => r.map(csvCell).join(','));
  const a = h('a', { href: URL.createObjectURL(new Blob([lines.join('\r\n')], { type: 'text/csv' })), download: 'ppc-published-by-department.csv' });
  document.body.append(a); a.click(); a.remove();
}
/* The quick start guide. Each role is shown only the parts that apply to it, and the rules and numbers are read
   from the live settings rather than written out, so the guide cannot drift away from how the system behaves. */
function vGuide() {
  const c=D.can||{}, cfg=D.config||{}, role=D.user.role;
  const title=String(role||'').toLowerCase().split('_').map(x=>x.charAt(0).toUpperCase()+x.slice(1)).join(' ');
  const sec=(heading,kids)=>h('section',null,[h('h2',{text:heading}),...kids]);
  const para=text=>h('p',{text});
  const steps=items=>h('ol',{class:'steps4'},items.map(text=>h('li',{text})));
  const dl=pairs=>h('dl',{class:'kv'},pairs.flatMap(([k,v])=>[h('dt',{text:k}),h('dd',{text:v})]));
  const out=[h('h1',{text:'Quick Start Guide'}),h('p',{class:'lead',text:'Instructions for your signed-in PPC account. Available actions depend on your role, department, assignment and document status.'}),h('div',{class:'guide810account'},[h('b',{text:D.user.name}),para(title+' · '+D.user.email),para(D.writes?'Saving enabled — individual permissions still apply.':'Read-only mode — saving and approval actions are disabled.'),para('Email mode: '+(cfg.emailMode||'Not reported'))])];
  out.push(sec('Choose your dashboard',[dl([['PPC Dashboard — SOP-06-01','Process change requests, supervisor approvals and document publication.'],['PPC Dashboard TEST — SOP-06-02','Testing proposals, management authorization, results and final decisions.']]),h('div',{class:'actions'},[btn('Open PPC Dashboard',{onclick:()=>show('overview')}),btn('Open PPC Dashboard TEST',{onclick:()=>show('tests')})])]));
  if(c.request)out.push(sec('Create a PPC request — SOP-06-01',[steps(['Open PPC Dashboard and select New PPC request. Choose department and enter the existing WI number(s). New requests require a valid WI for automatic numbering; GLG supplies WI numbers.','Optionally select previous Approved or Terminated test references. A terminated test is evidence, not approval.','Complete the original proposal form, including description, justification and impact assessment. Review and submit.','The numbered PPC stays Not Started until the required weekday and weekend supervisor approvals are recorded for each affected operational group. No initial manager approval is required.','If returned for correction, reopen the document, revise and resubmit. Earlier decisions remain in history but do not authorize the new revision.'])]));
  if(c.supervisorApproval)out.push(sec('Supervisor — counterpart approvals',[steps(['Open PPC Dashboard → Counterpart Supervisor Approvals.','Open the complete PPC document and verify the department, WI, description, justification and impacts.','For a pending slot assigned to your account, select Approve and then Confirm approval, or Return for correction with a reason.','Your own submission counts for your assigned shift when valid coverage is established. The opposite shift must still approve. Missing coverage goes to Specialist/Admin; never approve on someone else’s behalf.'])]));
  if(c.edit)out.push(sec('Document Control — PPC status changes',[para('Only advance a new request after its required supervisor approvals are complete.'),steps(['Open the PPC card and choose Edit. Use the available status and workflow stage controls.','Not Started → In Progress → Ready for Signature → Completed → Published. In Progress starts the aging clock.','Final routing approval is separate from initial supervisor approval. Follow the existing routing requirements.']),para(c.allStatuses?'Your account can set the administrator-only statuses, subject to workflow gates.':'Ready for Signature, Completed and Published status changes are restricted to administrators.')]));
  out.push(sec('Read the PPC board',[para('Select a column heading to expand or collapse its documents. The In Progress clock uses the date processing began.'),h('ul',{class:'clocklegend'},[['green','0–15 days'],['yellow','16–29 days'],['overdue','30 days or more']].map(([cl,t])=>h('li',null,[h('span',{class:'sw '+cl}),t])))]));
  if(c.test)out.push(sec('Create and conduct a PPC Test — SOP-06-02',[steps(['Open PPC Dashboard TEST → New PPC Test. Select an existing PPC for automatic filling, or choose Standalone without a PPC reference.','Complete Test Setup and both pages of the original SOP-06-02 form. Enter test dates, reason, POC, definition, resources and measurable expected results.','Review & Submit. The test remains locked while Specialist/Admin assigns managers and the required initial signatures are collected.','Once authorized, open the test and select Start authorized testing if available to your account.','Enter actual results on Page 2, answer Impacts Revised? and Test Successful?, and save results. Add results evidence while testing is In Progress; existing supporting documents can also be attached during initial submission.','Submit results for final review. Initial signatures authorize testing only; final signatures determine the outcome. Approved and Terminated tests can be referenced in a later PPC request.']),para('Minimum testing timeline: '+(cfg.minTestDays||14)+' calendar days. Editing the authorized plan resets authorization; changes to results reset final signatures. Test actions are scoped to your account and the current revision.') ]));
  if(c.attach&&c.test)out.push(sec('Testing evidence — Page 2',[steps(['Attach supporting files on Page 2 of the new-test wizard, or reopen a test before manager assignment. During authorized testing, save edited results before uploading results evidence.','Choose an image, PDF, Word (.docx) or Excel (.xlsx) file, or drag it into the evidence area.','For a screenshot on Windows, press Windows + Shift + S, select the area, click the paste area, then press Ctrl + V.','Add an optional caption and select Upload evidence. Reopen the saved attachment to view or download it.']),para('Limit: 4 MB per file, 20 files per revision. Evidence is revision-bound. Initial submission allows 4 MB total; after creation, eligible accounts can upload up to 4 MB per file. Uploads are locked during signature review and after finalization.')]));
  if(c.testManagerApproval)out.push(sec('Manager — electronic signatures',[steps(['Open PPC Dashboard TEST and choose My signatures in the filter. Open the assigned SOP-06-02 document.','Initial authorization: review the proposed test, timeline, measurable results and risks before signing.','Final management approval: review actual results, evidence, impact changes and comments independently of initial authorization.','In the appropriate signature section, check the explicit consent box and select Approve & electronically sign. To reject, enter a reason and select the relevant rejection action.','The system records your authenticated identity, timestamp and document fingerprint. Once the required threshold is met, remaining signatures are not required. Never sign for another employee.']),para('A rejection at initial authorization returns the proposal for correction; a final rejection terminates the test. Your manager role alone does not grant permission to sign unassigned tests.')]));
  if(c.review)out.push(sec('Specialist / Admin — PPC review and exceptions',[steps(['Open PPC Dashboard → PPC Review. Inspect submitted documents and coverage history.','Resolve genuinely missing shift coverage by selecting an independent eligible substitute supervisor with a documented reason. Do not replace supervisor approval with manager approval.','Return incomplete proposals for correction when appropriate. Review revised documents and their approval history.'])]));
  if(c.testReview)out.push(sec('Specialist / Admin — test review and manager assignment',[steps(['Open PPC Dashboard TEST and filter by Test review queue. Open the complete SOP-06-02.','Under Initial Management Authorization, select Assign managers. Choose eligible managers, the required signature count and enter an assignment reason.','For example, select two managers and require one signature if either may authorize. The number required cannot exceed the number selected.','After results are submitted, review Page 2 and assign managers under Final Management Approval. The final signature requirement is independent of initial authorization.','Reassignment resets the applicable signatures. Return incomplete documents for correction with a reason; inspect the audit history before proceeding.','For finalized tests, use Link reference when appropriate to associate an existing PPC without changing the Test ID.'])]));
  if(c.allStatuses)out.push(sec('Administrator — access and settings',[dl([['User management','Open PPC Review to manage PPC_USERS. Verify role, department, shift, Enabled and Can Approve.'],['Write control','PPC_API_WRITES controls saving. Keep OFF during deployment or troubleshooting.'],['Email','EMAIL_MODE in PPC_CONFIG controls delivery; use DRY_RUN for testing.'],['Access control','PPC_API_ENABLED is the application kill switch. Server checks remain authoritative.']])]));
  out.push(sec('Other sidebar pages',[dl([['Published documents','Search published documents by department and export the list.'],['Missing PPC, need update','Review records awaiting a PPC number.'],["Completed PPC’s Ready for Signatures",'Review final routing and signature queues for SOP-06-01.'],['Update requests','Not implemented yet.'],['Year records','Browse, print and export requests by year.']])]));
  return h('div',{class:'view guide',id:'v-guide',hidden:true},out);
}
/* A short guide for requesters, shown on their own page. It explains only what they can see and do. */
function requesterGuide() {
  const open = !!requesterGuide.open;
  const head = h('button', { type: 'button', class: 'dephead', 'aria-expanded': String(open), onclick: () => { requesterGuide.open = !open; renderRequester(); } },
    [h('span', { class: 'caret', 'aria-hidden': 'true', text: open ? '\u2212' : '+' }), h('b', { text: 'How this page works' })]);
  if (!open) return h('section', { class: 'depgroup reqguide' }, head);
  return h('section', { class: 'depgroup reqguide' }, [head, h('div', { class: 'reqguidebody' }, [
    h('p', { text: 'This page lists the document change requests recorded under your email address, and the stage each one has reached.' }),
    h('dl', { class: 'kv' }, [['Not started', 'Received by document control and awaiting work.'],
      ['In progress', 'Being drafted or tested.'], ['Complete', 'Published, or completed and awaiting publication.']]
      .flatMap(p => [h('dt', { text: p[0] }), h('dd', { text: p[1] })])),
    h('p', { text: 'Select a request to see its progress and the latest note from document control. Internal working notes are not shown here.' }),
    D.can.attach ? h('p', { text: 'Photographs may be added to your own requests from the Images panel, using either a file or Ctrl+V to paste a screenshot. PNG, JPEG, GIF and WebP are accepted, up to 4 MB each.' }) : null,
    h('p', { class: 'mut', text: 'Requesting an update from this page is not yet available. Contact document control directly in the meantime.' })])]);
}
function vUpdates() {
  return h('div', { class: 'view', id: 'v-updates', hidden: true }, [h('h1', { text: 'Update requests' }), h('p', { class: 'lead' }, [h('strong', { text: 'Not built yet.' }), ' Requesters cannot ask for an update from the page until this exists.']),
    h('section', null, [h('h2', { text: 'The plan' }), h('ol', { class: 'steps4' }, ['A requester opens a request on their page and chooses Request an update.', 'It appears here, and the document specialist gets an email.', 'You write a short public update on the PPC. Internal notes are never shown to requesters.', 'You mark it answered, and the requester gets an email with the status and your note.'].map(t => h('li', { text: t })))])]);
}
function allRows() {
  return [].concat(D.register.map(r => Object.assign({ tab: (r.status === 'Completed' || r.status === 'Published') ? 'published' : (isPending(r) ? 'needsNumber' : 'register') }, r)), D.published.map(r => Object.assign({ tab: 'published' }, r)), D.blocked.map(r => Object.assign({ tab: 'blocked' }, r)), D.needsNumber.map(r => Object.assign({ tab: 'needsNumber' }, r)));
}
function yearStats(rows) {
  const s = { total: rows.length, done: 0, doneDated: 0, open: 0, need: 0, blocked: 0 };
  rows.forEach(r => { if (r.tab === 'published') { s.done++; if (r.published) s.doneDated++; } else if (r.tab === 'blocked') s.blocked++; else if (r.tab === 'needsNumber') s.need++; else s.open++; });
  return s;
}
function rowStatus(r) { return r.tab === 'published' ? (r.status === 'Completed' ? 'Completed' : 'Published') : r.tab === 'blocked' ? 'Marked blocked' : r.tab === 'needsNumber' ? 'In progress, no PPC number' : (r.status || 'Open'); }
function vYears() {
  const rows = allRows(), by = {}; rows.forEach(r => { (by[yearOf(r.submitted)] = by[yearOf(r.submitted)] || []).push(r); });
  const years = Object.keys(by).sort(); if (!currentYear || !by[currentYear]) currentYear = years.filter(y => y !== 'No date').pop() || years[0];
  const idx = years.map(y => { const s = yearStats(by[y]); return h('tr', null, [td(h('b', { text: y })), td(String(s.total)), td(String(s.done)), td(String(s.open)), td(String(s.need)), td(String(s.blocked)), td(s.doneDated + ' of ' + s.done)]); });
  const s = currentYear ? yearStats(by[currentYear]) : null, facts = [], open = s ? s.open + s.need : 0;
  if (s) {
    facts.push(h('li', null, [h('b', { text: s.done + ' of ' + pl(s.total, 'request') + (s.done === 1 ? ' is' : ' are') + ' complete.' })]));
    if (s.done && s.doneDated < s.done) facts.push(h('li', null, [h('b', { text: (s.done - s.doneDated) + ' of those have no published date' }), ' in the notes, so their completion month is unknown.' + (s.doneDated ? ' The other ' + s.doneDated + ' do.' : '')]));
    if (s.open) facts.push(h('li', null, [h('b', { text: pl(s.open, 'PPC') + (s.open === 1 ? ' is' : ' are') + ' in progress.' })]));
    if (s.need) facts.push(h('li', null, [h('b', { text: pl(s.need, 'open request') + (s.need === 1 ? ' has' : ' have') + ' no PPC number.' })]));
    if (s.blocked) facts.push(h('li', null, [h('b', { text: pl(s.blocked, 'request') + (s.blocked === 1 ? ' is' : ' are') + ' marked blocked.' })]));
    if (!open) facts.push(h('li', null, [h('b', { text: 'Nothing is open.' }), s.blocked ? ' Close or resolve the blocked rows to finish this record.' : '']));
  }
  const yb = years.map(y => h('button', { type: 'button', class: 'seg' + (y === currentYear ? ' on' : ''), 'aria-pressed': String(y === currentYear), onclick: () => { currentYear = y; rebuild('years'); } }, y));
  let bar = null;
  if (s && s.total) { bar = h('div', { class: 'split tall', role: 'img', 'aria-label': 'Split of ' + currentYear }); [['done', s.done], ['draft', s.open], ['steel', s.need], ['block', s.blocked]].forEach(p => { if (p[1]) { const i = h('i', { class: p[0] }); i.style.width = (p[1] / s.total * 100) + '%'; bar.append(i); } }); }
  return h('div', { class: 'view', id: 'v-years', hidden: true }, [h('h1', { text: 'Year records' }), h('p', { class: 'lead', text: 'Each request belongs to the year it was submitted. A request submitted in one year and finished in the next stays in the year it was submitted.' }),
    h('section', null, [h('h2', { text: 'All years' }), table(['Year', 'Requests', 'Completed', 'In progress, numbered', 'Missing PPC number', 'Marked blocked', 'Completed with a published date'], idx, 'No requests yet.')]),
    s ? h('section', null, [h('div', { class: 'yr-head' }, [h('h2', { text: 'Open one year' }), h('div', { role: 'group', 'aria-label': 'Choose a year' }, yb)]), h('h3', { class: 'ytitle', text: currentYear + ' record' }), h('p', { class: 'state', text: open ? 'Open: ' + pl(open, 'request') + ' still in progress' : 'Nothing open' }), bar, h('ul', { class: 'facts' }, facts),
      h('div', { class: 'tools' }, [btn('Print year record', { onclick: () => printRecord(by[currentYear]) }), btn('Download as CSV', { quiet: true, onclick: () => downloadCsv(by[currentYear]) })])]) : null]);
}
function recordRows(list) { return list.slice().sort((a, b) => (a.submitted || '').localeCompare(b.submitted || '')).map(r => [r.number || 'Pending', r.wi || '', r.title || '', r.requestor || '', fmtDate(r.submitted), rowStatus(r), fmtDate(r.published)]); }
const RECORD_HEADS = ['PPC number', 'Work instruction', 'Title', 'Requested by', 'Submitted', 'Status', 'Published'];
function printRecord(list) {
  const pa = $('#printArea'); pa.replaceChildren(h('h1', { text: 'PPC record, ' + currentYear }), h('p', { text: pl(list.length, 'request') + '. Printed ' + fmtDate(new Date().toISOString().slice(0, 10)) + ' by ' + D.user.name + '.' }), table(RECORD_HEADS, recordRows(list).map(r => h('tr', null, r.map(c => h('td', { text: c })))), ''));
  document.body.classList.add('printing-record'); window.print();
}
function csvCell(v) { let s = String(v == null ? '' : v); if (/^[=+\-@\t\r]/.test(s)) s = "'" + s; return '"' + s.replace(/"/g, '""') + '"'; }
function downloadCsv(list) {
  const lines = [RECORD_HEADS].concat(recordRows(list)).map(r => r.map(csvCell).join(','));
  const a = h('a', { href: URL.createObjectURL(new Blob([lines.join('\r\n')], { type: 'text/csv' })), download: 'ppc-record-' + currentYear + '.csv' }); document.body.append(a); a.click(); a.remove();
}
window.addEventListener('afterprint', () => document.body.classList.remove('printing-record', 'printing-wz'));
const BUILDERS = { overview: vOverview, guide: vGuide, published: vPublished, missing: vMissing, tests: v810TestingView, routing: vRouting, updates: vUpdates, years: vYears, appearance: ppcAppearanceView };
function rebuild(id) { const old = $('#v-' + id); const fresh = BUILDERS[id](); old.replaceWith(fresh); fresh.hidden = currentView !== id; }
function show(id) {
  if (!BUILDERS[id]) id = 'overview'; currentView = id;
  if(!$('#v-'+id)){const fresh=BUILDERS[id]();$('#views').append(fresh);wireOpeners();}
  $$('#views .view').forEach(v => { v.hidden = v.id !== 'v-' + id; });
  $$('#nav a').forEach(a => { if (a.dataset.view === id) a.setAttribute('aria-current', 'page'); else a.removeAttribute('aria-current'); });
  try { history.replaceState(null, '', '#' + id); } catch (e) { /* the page lives in a sandboxed frame; the address bar is not ours */ } window.scrollTo(0, 0); if(id==='tests'){v810LoadTests();} v810Topbar();
}
let FLASH = '';
function banner(el) {
  el.classList.toggle('ok', !!FLASH);
  if (FLASH) { el.hidden = false; el.textContent = FLASH; FLASH = ''; return; }
  el.hidden = D.writes; if (!D.writes) el.textContent = 'Read-only for now. You can look around and fill in the forms, but nothing is saved from this page yet, including edits.';
}
function renderStaff() {
  $('#nav').replaceChildren(...VIEWS.map(v => h('a', { href: '#' + v[0], 'data-view': v[0], onclick: e => { e.preventDefault(); show(v[0]); } }, [v[1], v[0] === 'missing' && D.needsNumber.length ? h('span', { class: 'b', text: String(D.needsNumber.length) }) : null])));
  setKids($('#topbar'), [D.can.test ? btn('PPC Testing Dashboard',{onclick:()=>show('tests')}) : null, D.can.request ? btn('New PPC request', { open: 'request', primary: true }) : null]);
  $('#who').textContent = D.user.name + ', ' + D.user.role.toLowerCase();
  banner($('#banner')); $('#views').replaceChildren();
  wireOpeners(); show(currentView || (location.hash || '').slice(1));
}

/* ---------- requester view ---------- */
const STEPS = ['Request received', 'In progress', 'Ready for signature', 'Completed', 'Published'];
let reqSel = null;
function whereText(r) {
  if (r.tab === 'blocked') return 'On hold';
  if (r.status === 'Published' || r.tab === 'published') return 'Published' + (r.published ? ' ' + fmtDate(r.published) : '');
  if (r.status === 'Completed') return 'Completed' + (r.routing ? ' ' + fmtDate(r.routing) : '');
  if (r.numberPending) return 'In progress, waiting for a PPC number from document control';
  if (r.status === 'Ready for Signature') return 'Waiting for management signatures';
  if (r.status === 'Not Started') return 'Not started yet';
  return r.stage === 'Testing' ? 'In progress, testing' : 'In progress, drafting the work instruction';
}
function renderRequester() {
  $('#rwho').textContent = D.user.name; banner($('#rbanner'));
  setKids($('#rtop'), [D.can.request ? btn('New PPC request', { open: 'request', primary: true }) : null, btn('Appearance Settings',{onclick:ppcRequesterAppearance})]);
  const mine = D.mine, cnt = s => mine.filter(r => r.state === s).length;
  const row = r => h('li', null, h('button', { type: 'button', class: 'req', 'aria-pressed': String(reqSel === r), onclick: () => { reqSel = r; renderRequester(); if (window.innerWidth < 980) $('#detail').scrollIntoView({ behavior: 'smooth', block: 'start' }); } }, [
    h('span', { class: 'rn' }, [h('b', { text: r.number || '' }), r.number ? null : h('span', { class: 'mut', text: 'PPC number pending' }), h('br'), h('span', { class: 'mut', text: r.wi })]), h('span', { class: 'rt', text: r.title || 'Title not recorded' }), h('span', { class: 'rd', text: fmtDate(r.submitted) }), h('span', { class: 'chip2 ' + (r.state === 'Complete' ? 'c' : 'p'), text: r.state })]));
  const group = (name) => { const l = mine.filter(r => r.state === name); return l.length ? [h('h3', { class: 'gh' }, [name + ' ', h('span', { class: 'mut', text: String(l.length) })]), h('ul', { class: 'reqs' }, l.map(row))] : []; };
  const det = h('aside', { class: 'detail', id: 'detail', 'aria-live': 'polite' });
  if (!reqSel) det.append(h('h2', { text: mine.length ? 'Choose a request' : 'No requests yet' }), h('p', { class: 'sub', text: mine.length ? 'Select one on the left to see its progress.' : 'Nothing is recorded under your email address.' }));
  else {
    const r = reqSel; det.append(h('h2', { text: r.number || 'PPC number pending' }), h('p', { class: 'sub', text: (r.title || 'Title not recorded') + (r.wi ? ' (' + r.wi + ')' : '') + ', submitted ' + fmtDate(r.submitted) }),
      h('ol', { class: 'tl' }, STEPS.map((s, i) => h('li', { class: i < r.step ? 'done' : i === r.step ? 'now' : '', text: s }))),
      h('p', null, [h('b', { text: 'Where it is: ' }), whereText(r)]), h('h3', { class: 'nh', text: 'Latest note from document control' }),
      r.publicNotes && !/^Imported from legacy source/.test(r.publicNotes) ? h('p', { class: 'note2', text: r.publicNotes }) : h('p', { class: 'note2 mut', text: 'No update has been written yet.' }),
      h('p', { class: 'mut', text: 'Asking document control for an update from this page is not built yet.' }));
    if (D.can.attach && r.number) det.append(attachPanel(r.number, { canAdd: true, canDelete: true }));
    else if (D.can.attach) det.append(h('p', { class: 'mut small', text: 'Images can be added once document control gives this request a PPC number.' }));
  }
  setKids($('#rview'), [h('h1', { text: 'My requests' }), h('p', { class: 'lead' }, ['You have ', h('strong', { text: pl(mine.length, 'request') }), '. Pick one to see where it is.']),
    h('p', { class: 'keyline' }, ['Not started', 'In progress', 'Complete'].map(s => h('span', null, [h('b', { text: String(cnt(s)) }), s]))),
    D.can.request ? null : h('p', { class: 'mut', text: 'Sending a new request from this page is not turned on for your account.' }),
    h('div', { class: 'cols' }, [h('div', null, [].concat(group('In progress'), group('Complete'), mine.length ? [] : [h('p', { class: 'empty', text: 'No requests found.' })], [requesterGuide()])), det])]);
  wireOpeners();
}
function renderCurrent() { if (!D) return; if (D.view === 'staff') renderStaff(); else renderRequester(); const top=$(D.view==='staff'?'#topbar':'#rtop'); if(D.can.review)top.append(btn('PPC Review',{primary:true,onclick:()=>openV8Queue()}));if(D.can.supervisorApproval)top.append(btn('Counterpart Supervisor Approvals',{primary:true,onclick:()=>openV8Queue()})); v810Topbar(); top.append(btn('Inactivity Monitor',{quiet:true,onclick:ppc820eOpen})); }
function showApp() {
  if (!WZ.request) initWizards();
  $('#gate').hidden = true; $('#shellStaff').hidden = D.view !== 'staff'; $('#shellReq').hidden = D.view !== 'requester';
  ppcRestoreAppearance(); document.title = APP_NAME + ', Zenni USA'; renderCurrent();
}

/* ---------- wizards (your 3-step format) ---------- */
const openers = new WeakSet();
function wireOpeners() { $$('[data-open]').forEach(b => { if (openers.has(b)) return; openers.add(b); b.addEventListener('click', () => (b.dataset.open === 'request' ? WZ.request : {open:(_,ppc)=>v810NewTest(ppc)}).open(b, b.dataset.ppc || null)); }); }
const WZ = {};
async function openTest808(id){return v810OpenTest(id);}
function ppcsForWizard() { const src = D.view === 'staff' ? D.register : D.mine.filter(m => m.tab === 'register' && m.number); return src.filter(r => r.canTest===true && r.number && !isPending(r)).map(r => ({ n: r.number, dept: r.number.split('-')[1], title: r.title, wi: r.wi, status: r.status })); }
/** Reference list for a NEW request: every PPC in the department, open or closed, from the register, Published and Blocked tabs,
 * plus published records that never had a PPC number (picked by their WI). The server checks the choice again on submit. */
function refsForWizard(dept) {
  if (D.view !== 'staff' || !dept) return [];
  const out = [], seen = new Set(), noNum = new Map();
  const deptOf = r => (r.number && !isPending(r)) ? r.number.split('-')[1] : ((String(r.wi || '').match(/WI-([A-Z]{2,8})-/i) || [])[1] || '').toUpperCase();
  const add = (r, src) => {
    if (deptOf(r) !== dept) return;
    const status = src === 'published' ? 'Published' : src === 'blocked' ? 'Blocked' : (r.status || 'No status');
    const grp = src === 'blocked' ? 'blocked' : (status === 'Published' || status === 'Completed') ? 'closed' : 'open';
    const date = r.published || r.routing || r.submitted || '';
    if (r.number && !isPending(r)) { if (seen.has(r.number)) return; seen.add(r.number); out.push({ v: r.number, label: r.number, grp, status, title: r.title || '', wi: r.wi || '', date }); return; }
    if (src !== 'published') return;                       // an open request without a number is not a reference
    const w = ((String(r.wi || '').match(/WI-[A-Z]{2,8}-\d{1,6}/i) || [])[0] || '').toUpperCase(); if (!w) return;
    const old = noNum.get(w);
    if (!old || date > old.date) noNum.set(w, { v: 'WI:' + w, label: w, grp: 'closed', status: 'Published, no PPC number', title: r.title || '', wi: r.wi || w, date });
  };
  D.register.forEach(r => add(r, 'register')); (D.published || []).forEach(r => add(r, 'published')); (D.blocked || []).forEach(r => add(r, 'blocked'));
  noNum.forEach(x => out.push(x));
  return out.sort((a, b) => (b.date || '').localeCompare(a.date || '') || a.label.localeCompare(b.label));   // newest first
}
function wizard(ov, o) {
  const wz = $('.wz', ov); let step = 1, opener = null;
  const label = $('[data-label]', wz);
  function set(n, force) {
    if ((o.busy && o.busy()) || n < 1 || n > 3) return;
    if (!force && n > step) { const e = step === 1 ? o.v1() : []; if (e.length) { label.textContent = e[0]; return; } }
    step = n; wz.dataset.step = n;
    $$('[data-go]', wz).forEach(b => { const k = +b.dataset.go; b.classList.toggle('on', k === n); b.classList.toggle('done', k < n); });
    $('[data-back]', wz).style.visibility = n === 1 ? 'hidden' : 'visible'; label.textContent = 'Step ' + n + ' of 3';
    const nx = $('[data-next]', wz); nx.textContent = n === 1 ? o.l1 : n === 2 ? 'Next: Review & Submit →' : (typeof o.submit==='function'?o.submit():o.submit); nx.disabled = false;
    if (n === 3) o.review(); ov.scrollTop = 0;
  }
  $('[data-next]', wz).addEventListener('click', () => { if (step < 3) set(step + 1); else o.send(); });
  $('[data-back]', wz).addEventListener('click', () => set(step - 1, true));
  $$('[data-go]', wz).forEach(b => b.addEventListener('click', () => { const k = +b.dataset.go; if (k <= step) set(k, true); else if (k === step + 1) set(k); }));
  const close = () => { if (o.busy && o.busy()) return; ov.hidden = true; if (opener && opener.focus) opener.focus(); };
  $$('[data-close]', wz).forEach(b => b.addEventListener('click', close));
  $('[data-print]', wz).addEventListener('click', () => { if(o.busy && o.busy())return; set(2, true); document.body.classList.add('printing-wz'); window.print(); });
  ov.addEventListener('click', e => { if (e.target === ov) close(); });
  document.addEventListener('keydown', e => { if (e.key === 'Escape' && !ov.hidden) close(); });
  ['input', 'change'].forEach(t => ov.addEventListener(t, () => { if (!/^Step \d of 3$/.test(label.textContent)) label.textContent = 'Step ' + step + ' of 3'; }));
  $$('form', ov).forEach(f => f.addEventListener('submit', e => e.preventDefault()));
  return { close, open(btn, pre) { if(o.busy && o.busy())return; if (ov.id==='rqOverlay' && pre && typeof pre==='object' && pre.number) { openV805Document(pre, refresh, true); return; } opener = btn || null; ov.hidden = false; if (o.reset) o.reset(pre); set(1, true); const f = ov.querySelector('select,input'); if (f) f.focus(); } };
}
function initWizards() {
  const rq = $('#rqOverlay'), ts = $('#tsOverlay'), esc = null;
  const dept = $('#rqDept'), act = $('#rqAction'), ex = $('#rqExist'), wi = $('#rqWi'), meth = $('#rqMethod'), man = $('#rqManual'), prev = $('#rqPrev');
  for(const sel of [dept,$('#tsDept')]){for(const d of D.departments){if(!Array.from(sel.options).some(o=>o.value===d.code))sel.append(h('option',{value:d.code,text:d.label+' — '+d.code}));}}
  const pad = n => ('000' + n).slice(-3), val = s => $(s).value;
  const refNow = () => act.value === 'REF' && ex.value ? refsForWizard(dept.value).find(x => x.v === ex.value) || null : null;
  function fillEx() {
    const d = dept.value, l = refsForWizard(d), cut = s => s.length > 60 ? s.slice(0, 60) + '...' : s;
    const opt = p => h('option', { value: p.v, text: p.label + ' · ' + cut(p.title || 'no title') + ' · ' + p.status + (p.grp === 'closed' && p.date ? ' ' + fmtDate(p.date) : '') });
    const grp = (k, t) => { const xs = l.filter(p => p.grp === k); return xs.length ? [h('optgroup', { label: t + ' (' + xs.length + ')' }, xs.map(opt))] : []; };
    ex.replaceChildren(h('option', { value: '', text: !d ? 'Choose a department first' : (l.length ? 'Select the reference PPC' : 'No earlier PPC in this department') }), ...grp('closed', 'Published / Completed'), ...grp('open', 'Still open'), ...grp('blocked', 'Blocked'));
  }
  function numText() {
    if(revisionDraft&&revisionDraft.number)return revisionDraft.number;
    const d = dept.value, a = act.value; if (!d) return 'Choose a department';
    if (a === 'REF' && !ex.value) return 'Select the reference PPC';
    if (meth.value === 'MANUAL') return man.value.trim().toUpperCase() || 'Enter a manual PPC number';
    const m = wi.value.match(/WI-([A-Za-z]{2,8})-(\d{1,6})/);
    if (!m) return 'Not issued yet. Document control adds the WI number first. The app never guesses one.';
    if (m[1].toUpperCase() !== d) return 'The WI says ' + m[1].toUpperCase() + ' but the department is ' + d + '. Fix one of them.';
    return D.year + '-' + d + '-' + pad(m[2]) + '-' + D.nextSequence + ' (preview only, the final number is issued on submit)';
  }
  function rqRefresh() {
    const a = act.value, ref = refNow(); $('#rqExistWrap').hidden = a !== 'REF'; $('#rqManualWrap').hidden = meth.value !== 'MANUAL'; wi.readOnly = false;
    if (a === 'REF') { wi.placeholder = 'Loaded from the reference PPC. You can add or change WI numbers.'; $('#rqWiHelp').textContent = 'The WI number(s) load from the reference PPC. This is still a NEW request: it gets its own new PPC number.'; }
    else { wi.placeholder = 'Example: WI-SUR-246 (leave blank if the document is new)'; $('#rqWiHelp').textContent = 'Existing document: enter its WI number. New document: leave blank.'; }
    const t = numText();
    prev.textContent = t + (ref ? '. Reference: ' + ref.label + ' (' + ref.status + ')' + (ref.grp === 'open' ? '. Note: that PPC is still ' + ref.status + ', so this document would have two changes in progress at once.' : '') : '');
    $('#rqPpcPrint').value = t.split(' (')[0].split('. ')[0]; $('#rqWiPrint').value = wi.value;
  }
  dept.addEventListener('change', () => { fillEx(); rqRefresh(); }); [act, meth].forEach(e => e.addEventListener('change', rqRefresh));
  let rqPrefill = '';   // the title last copied from a reference; a title the person typed is never replaced
  ex.addEventListener('change', () => {
    const r = refNow(), title = $('#rqChTitle');
    if (r) { wi.value = r.wi; if (!title.value.trim() || title.value === rqPrefill) { title.value = r.title; rqPrefill = r.title; } $('#rqType').value = 'Existing Process Revision'; }
    rqRefresh();
  }); [wi, man].forEach(e => e.addEventListener('input', rqRefresh));
  const rqStage = stageImages('Images (optional)');
  $('#rqForm').append(h('p',{class:'wz-hint',text:'Images can be attached to the numbered PPC after submitting.'}));
  const affected=h('fieldset',{id:'v8Areas',class:'v8areas'},[h('legend',{text:'Additional affected work areas'}),...D.departments.filter(d=>d.code!=='GEN').map(d=>h('label',null,[h('input',{type:'checkbox',value:d.code}),d.label])),h('small',{text:'The requesting department and departments in the WI list are included automatically. Both assigned shift supervisors must approve each affected group. Missing coverage requires Document Control review.'})]);
  $('#rqMethodWrap').before(affected); const testRefs=h('fieldset',{id:'v810Refs',class:'v8areas'}); $('#rqMethodWrap').before(testRefs);
  let revisionDraft=null, rqBusy=false;
  WZ.request = wizard(rq, {
    busy:()=>rqBusy,
    l1: 'Next: Fill Request Form →', submit: () => revisionDraft?'Resubmit corrected proposal':'Submit PPC — Not Started',
    reset(pre) { v810FillRefs(testRefs); revisionDraft=pre&&pre.id?pre:null; $$('#v8Areas input').forEach(x=>x.checked=false); dept.value = ''; act.value = 'NEW'; meth.value = 'AUTO'; man.value = ''; wi.value = ''; rqPrefill = ''; $('#rqForm').reset(); rqStage.clear(); $('#rqDone').hidden = true; $('#rqDate').value = new Date().toISOString().slice(0, 10); $('#rqInit').value = D.user.name; $('#rqEmail').value = D.user.email; $('.wz-nav [data-next]', rq).disabled = false; fillEx(); if(revisionDraft){const f=revisionDraft.form;dept.value=f.department;fillEx();act.value=f.reference?'REF':'NEW';if(f.reference&&!Array.from(ex.options).some(o=>o.value===f.reference))ex.append(h('option',{value:f.reference,text:f.reference}));ex.value=f.reference||'';wi.value=f.wiNumbers||'';meth.value=f.assignment==='MANUAL'?'MANUAL':'AUTO';man.value=f.manualPpc||'';const fields={rqInit:'requestor',rqEmail:'email',rqChTitle:'title',rqDesc:'description',rqJust:'justification',rqDate:'requestDate',rqDue:'dueDate',rqMgr:'manager',rqPoc:'poc',rqType:'changeType',rqEffort:'effort',rqImpQ:'impactQuality',rqImpC:'impactCost',rqImpS:'impactSchedule',rqImpR:'impactResources',rqImpO:'impactOther'};Object.keys(fields).forEach(k=>$('#'+k).value=f[fields[k]]||'');$$('input[name=prio]',rq).forEach(el=>el.checked=el.value===f.formPriority);$$('#v8Areas input').forEach(el=>el.checked=revisionDraft.areas.includes(el.value));} rqRefresh(); },
    v1() { const e = []; if (!dept.value) e.push('Select a requesting department.'); if (act.value === 'REF' && !ex.value) e.push('Choose the reference PPC.'); if (meth.value === 'MANUAL' && !/^\d{4}-[A-Z]{2,8}-\d{3,6}-\d{1,6}$/.test(man.value.trim().toUpperCase())) e.push('Enter a manual number like 2026-SUR-246-014.'); if (/^The WI says/.test(numText())) e.push('The WI department does not match.'); return e; },
    review() {
      const f = [['Additional affected areas', $$('#v8Areas input:checked').map(x=>x.value).join(', ') || 'None selected'],['Approval requirement','Weekday and Weekend supervisor approval'],['Department', dept.value ? dept.options[dept.selectedIndex].text : 'Not selected'], ['WI number(s)', wi.value || 'None yet'], ['PPC mode', act.value === 'REF' ? 'New PPC, reference ' + ((refNow() || {}).label || 'not chosen') : 'New PPC'], ['PPC number', numText()], ['Initiator', val('#rqInit') || 'Missing'], ['Change title', val('#rqChTitle') || 'Missing'], ['Target date', val('#rqDue') || 'Not provided'], ['Description', val('#rqDesc') || 'Missing'], ['Justification', val('#rqJust') || 'Missing'], ['Email for updates', val('#rqEmail') || 'Missing'], ['Images', rqStage.count() ? pl(rqStage.count(), 'image') + ', uploaded when you submit' : 'None']];
      $('#rqRev').replaceChildren(...f.flatMap(r => [h('dt', { text: r[0] }), h('dd', { text: r[1] })]));
      const m = []; if (!val('#rqInit').trim()) m.push('Initiator'); if (!val('#rqChTitle').trim()) m.push('Change title'); if (!val('#rqDesc').trim()) m.push('Description'); if (!val('#rqJust').trim()) m.push('Justification'); if (!val('#rqEmail').trim()) m.push('Email');
      const mm = $('#rqMiss'); mm.textContent = m.length ? 'Please complete: ' + m.join(', ') + '.' : 'All core fields are entered. Check the details, then submit.'; mm.className = m.length ? 'wz-miss' : 'wz-ok'; $('#rqDone').hidden = true;
    },
    async send() {
      if(rqBusy)return;
      const out = $('#rqDone'), nx = $('.wz-nav [data-next]', rq); out.hidden = false; if(revisionDraft&&revisionDraft.number){out.textContent='This PPC already has a number. Open its complete document to save a revision.';return;} out.textContent = 'Saving...'; rqBusy=true; nx.disabled = true;
      const controls=$$('[data-back],[data-go],[data-close],[data-print]',rq); controls.forEach(b=>b.disabled=true);
      let r;
      try {
        r = await api('submitRequest', { testReferences: $$('#v810Refs input:checked').map(x=>x.value), areas: $$('#v8Areas input:checked').map(x=>x.value), revisionId:revisionDraft?revisionDraft.id:'', expectedRevision:revisionDraft?revisionDraft.revision:null, ppcAction: 'NEW', reference: act.value === 'REF' ? ex.value : '', department: dept.value, wiNumbers: wi.value.trim(), assignment: meth.value, manualPpc: man.value.trim(), requestor: val('#rqInit').trim(), email: val('#rqEmail').trim(), title: val('#rqChTitle').trim(), description: val('#rqDesc'), justification: val('#rqJust'), formPriority: ($('input[name=prio]:checked', rq) || {}).value || 'Low', requestDate: val('#rqDate'), dueDate: val('#rqDue'), manager: val('#rqMgr'), poc: val('#rqPoc'), changeType: val('#rqType'), effort: val('#rqEffort'), impactQuality: val('#rqImpQ'), impactCost: val('#rqImpC'), impactSchedule: val('#rqImpS'), impactResources: val('#rqImpR'), impactOther: val('#rqImpO') });
      } catch (e) {
        rqBusy=false; controls.forEach(b=>b.disabled=false);
        out.textContent = e.code === 'WRITES_OFF' ? 'Saving from this page is switched off for now. Nothing was saved.' : e.code==='NETWORK' ? 'Submission could not be confirmed. Check the dashboard before trying again.' : e.message;
        nx.disabled = e.code==='NETWORK'; return;
      }
      // The write succeeded. A failed refresh must never be treated as a failed submission.
      const notice='PPC '+r.id+' submitted successfully. Awaiting counterpart supervisor approval or coverage review.';
      rqBusy=false; controls.forEach(b=>b.disabled=false); WZ.request.close(); rqBusy=true;
      const target=()=>$(D.view==='staff'?'#banner':'#rbanner');
      FLASH=notice; banner(target());
      try { if(D.view==='staff')currentView='overview'; FLASH=notice; await refresh(); }
      catch(e){FLASH=notice+' Dashboard refresh failed. Reload the page to view the saved PPC; do not submit again.';banner(target());}
      finally{rqBusy=false;}
    }
  });

}

/* ---------- launcher (what PPC.html does when you open it from the LMS) ---------- */
function flag(v) { return v === true || v === 1 || (typeof v === 'string' && ['true', 'yes', '1'].includes(v.toLowerCase().trim())); }
/* Browser storage can be unreadable: a privacy setting, or a frame the browser treats as third party. Reading it must
   never throw, or the entry page would stall with nothing on screen. */
let SS_BLOCKED = false;
function ssGet(k) { try { return sessionStorage.getItem(k); } catch (e) { SS_BLOCKED = true; return null; } }
function readSS(k) { try { return JSON.parse(ssGet(k) || 'null') || {}; } catch (e) { return {}; } }
/* The LMS stores its session in this tab before opening PPC. This reads a display name from it when one is there,
   checking the shapes an LMS commonly uses. It never invents one: with nothing to read, the page says so. */
function lmsWho() {
  const pick = o => {
    if (!o || typeof o !== 'object') return '';
    const direct = o.displayName || o.display_name || o.fullName || o.full_name || o.name || o.user_name || o.username || o.email || o.userEmail || o.user_email || '';
    if (typeof direct === 'string' && direct.trim()) return direct.trim();
    for (const k of ['user', 'profile', 'account', 'session', 'identity']) { const v = pick(o[k]); if (v) return v; }
    return '';
  };
  for (const k of ['lms_user', 'lms_profile', 'lms_account', 'lms_session', 'lms_identity', 'lms_visibility']) { const v = pick(readSS(k)); if (v) return v; }
  for (const k of ['lms_display_name', 'lms_name', 'lms_user_name', 'lms_full_name', 'lms_email', 'lms_user_email']) {
    const v = ssGet(k); if (v && v.trim() && v.trim() !== 'null') return v.trim().replace(/^"|"$/g, '');
  }
  return '';
}
function lmsProblem() {
  const flagv = ssGet('lms_logged_in');
  if (SS_BLOCKED) return 'This tab cannot read the LMS session, because the browser is blocking site storage here. Open PPC from the LMS dashboard, or allow storage for this site.';
  if (flagv !== 'true') return 'No active LMS login in this tab. Return to LMS login, then open PPC from the dashboard.';
  const vis = readSS('lms_visibility');
  const dept = Object.assign({}, vis.departments || {}, readSS('lms_departments'));
  const feat = Object.assign({}, vis.features || {}, readSS('lms_features'));
  if (!flag(dept.PPC_Document_Control) || !flag(feat.PPC_Document_Control_ViewHub)) return "PPC isn't enabled in this LMS session. Check the existing LMS permissions and sign back in.";
  return '';
}
function launcherMode() {
  const open = $('#open'); if (!open) return;
  document.title = APP_NAME + ', Zenni USA';
  const problem = lmsProblem();
  $('#accessWelcome').textContent = 'Welcome';
  $('#accessLegend').textContent = problem ? 'Access unavailable' : 'Preparing your workspace';
  $('#checks').textContent = problem || 'LMS session and local access flags checked. Connecting to secure Google workspace…';
  $('#statusbar').textContent = problem ? 'Return to LMS to continue.' : 'Verifying your Google identity and PPC permissions…';
  $('#launcher').classList.toggle('access-denied', !!problem);
  if (problem) return;
  // Unconfigured test launcher must not open an empty iframe or pretend to verify identity.
  if (!/^https:\/\/script\.google\.com\/(?:a\/macros\/[A-Za-z0-9.-]+\/|macros\/)s\/[A-Za-z0-9_-]+\/exec$/.test(PPC_SECURE_URL)) {
    $('#checks').textContent='LMS session checked. Test secure deployment URL has not been configured.';
    $('#statusbar').textContent='Open your existing test Apps Script deployment directly, or ask the administrator to configure PPC_SECURE_URL.';
    $('#launcher').classList.add('access-denied');
    const progress=$('.access-progress');if(progress)progress.hidden=true;
    const auto=$('.xp-auto');if(auto)auto.textContent='Test connection requires configuration';
    return;
  }
  open.disabled = false;
  open.addEventListener('click', () => window.location.assign(PPC_SECURE_URL));
  if (EMBED) showEmbed(); else window.location.assign(PPC_SECURE_URL);
}

const GOOGLE_ORIGIN = /^https:\/\/([a-z0-9-]+\.)*(google\.com|googleusercontent\.com)$/;
function showEmbed() {
  if ($('#embedWrap')) return;
  const launcher = $('#launcher');
  const hint = h('span', { class: 'embedhint', text: 'Loading secure PPC…' });
  const frame = h('iframe', { id: 'ppcFrame', title: APP_NAME, referrerpolicy: 'no-referrer' });
  const bar = h('div', { class: 'embedbar' }, [h('b', { text: APP_NAME }), hint, h('span', { class: 'grow' }), h('a', { href: PPC_SECURE_URL, target: '_blank', rel: 'noopener' }, 'Open in a new tab'), h('a', { href: 'index.html' }, 'Return to the LMS')]);
  const wrap=h('div',{id:'embedWrap',class:'embedwrap access-loading'},[bar,frame]);
  let timer;
  const reveal = (message) => { clearTimeout(timer); launcher.hidden=true; wrap.classList.remove('access-loading'); wrap.removeAttribute('inert'); hint.textContent=message||''; };
  const fromFrame = source => { try { let w=source; for(let i=0;w&&i<12;i++){if(w===frame.contentWindow)return true;if(w===w.parent)return false;w=w.parent;} }catch(e){} return false; };
  const receive=e=>{
    if(!GOOGLE_ORIGIN.test(e.origin)||!fromFrame(e.source)||!e.data)return;
    if(e.data.ppc==='profile'||e.data.ppc==='ready'){
      ppcAccessProfile(e.data.profile);
      $('#checks').textContent='Google identity and PPC permissions verified.';
      $('#statusbar').textContent='Opening your dashboard automatically…';
    }
    if(e.data.ppc==='ready'){reveal('');window.removeEventListener('message',receive);}
    else if(e.data.ppc==='access-error'){
      clearTimeout(timer);$('#statusbar').textContent='Secure access needs attention. Open the secure app directly to see the message.';
      $('#launcher').classList.add('access-denied');
    }
  };
  window.addEventListener('message',receive);
  // A slow server is not a reason to reveal a second loading screen or stop listening.
  timer=setTimeout(()=>{$('#statusbar').textContent='Still connecting. If Google sign-in is blocked, open the secure app directly.';},EMBED_TIMEOUT_MS);
  wrap.setAttribute('inert','');document.body.append(wrap);frame.src=PPC_SECURE_URL;
}
/* The secure app can be framed by Google (its own wrapper) and by your LMS site, and by nobody else. If any other site frames it, it refuses to draw anything. */
function framedByStranger() {
  try { const ao = window.location.ancestorOrigins; if (!ao) return false; for (let i = 0; i < ao.length; i++) { if (ao[i] !== PARENT_ORIGIN && !GOOGLE_ORIGIN.test(ao[i])) return true; } return false; } catch (e) { return false; }
}

/* ---------- start ---------- */
async function boot() {
  if (!(window.google && google.script && google.script.run)) { launcherMode(); return; }   // not inside Google's secure app: act as the launcher
  if (framedByStranger()) { document.body.textContent = 'This page can only be shown inside the Zenni LMS.'; return; }
  const verifiedProfile=window.PPC_ACCESS_PROFILE;
  if(verifiedProfile)ppcNotifyHost('profile',verifiedProfile);
  const bootNote = document.getElementById('boot'); if (bootNote) bootNote.remove();
  // Data and public layout download run concurrently. No employee records are cached in browser storage.
  const bootStarted=performance.now(),early=api('bootstrap').then(data=>({data}),error=>({error}));
  try {
    const layoutUrl=ASSET_BASE+ASSET_NAME+'.html?v=820rc3speed1';
    const layoutStart=performance.now();
    const prefetched=window.PPC_LAYOUT_URL===layoutUrl&&window.PPC_LAYOUT_FLIGHT ? await window.PPC_LAYOUT_FLIGHT : null;
    let layoutText;
    if(prefetched&&typeof prefetched.text==='string')layoutText=prefetched.text;
    else {const res=await fetch(layoutUrl,{credentials:'omit'});if(!res.ok)throw new Error('HTTP '+res.status);layoutText=await res.text();}
    const tpl = new DOMParser().parseFromString(layoutText, 'text/html').querySelector('template#app-layout');
    console.info('PPC layout timing',{waitMs:Math.round(performance.now()-layoutStart),prefetched:!!(prefetched&&typeof prefetched.text==='string')});
    if (!tpl || tpl.dataset.ppcVersion!=='8.1.0') throw new Error('layout version mismatch');
    document.body.insertAdjacentHTML('beforeend', tpl.innerHTML);     // our own file from our own repo
  } catch (e) { document.body.textContent = 'The page could not load its layout (' + ASSET_NAME + '.html). Check that PPC.html, PPC.css and PPC.js on GitHub are all the new versions.'; ppcNotifyHost('access-error'); return; }
  $$('a[data-lms]').forEach(a => { a.href = LMS_URL; a.target = '_top'; });
  ppcAccessProfile(verifiedProfile);
  $('#retry').addEventListener('click', ()=>loadApp());
  await loadApp(early);
  console.info('PPC startup timing',{shellServerMs:window.PPC_SHELL_MS??null,bootMs:Math.round(performance.now()-bootStarted)});

}
async function openOwnPpc808(number){try{const v=await api('v8View',{number});const d=v.drafts.find(x=>x.number===number);if(!d)throw Error('Document unavailable.');openV805Document(d,refresh);}catch(e){const b=h('div',{class:'wz-overlay editov'},h('div',{class:'editbox'},[h('p',{text:e.message}),btn('Close',{onclick:()=>b.remove()})]));document.body.append(b);}}
async function openV8Queue(number){
 if(!D.can.management)return;
 const ov=h('div',{class:'wz-overlay editov',role:'dialog','aria-modal':'true','aria-label':D.can.review?'PPC Review':'Counterpart Supervisor Approvals'}),panel=h('div',{class:'editbox v8panel'});ov.append(panel);document.body.append(ov);
 const close=()=>ov.remove(),status=h('p',{class:'editmsg',role:'status',text:'Loading approval queue...'}),body=h('div');panel.append(h('div',{class:'v8head'},[h('div',null,[h('h2',{text:(D.can.review?'PPC Review':'Counterpart Supervisor Approvals')+' · V8.1.0'}),h('p',{class:'mut',text:'SOP-06-01 · Weekday / Weekend counterpart approval'})]),btn('Close',{onclick:close})]),status,body);
 let busy=false;const run=async(action,args)=>{if(busy)return;busy=true;status.classList.remove('err');status.textContent='Saving...';try{await api(action,args);await draw();await refresh();status.textContent='Saved successfully.';}catch(e){status.textContent=e.message;status.classList.add('err');}finally{busy=false;}};
 async function draw(){const v=await api('v8View',number?{number}:{});status.classList.remove('err');status.textContent='';body.replaceChildren();
 if(D.user.role==='ADMIN'&&!number)body.append(v803UsersPanel(v,run));
 const list=h('div',{class:'v8drafts'});body.append(h('h3',{text:D.can.review?'PPC requests and coverage history':'Assigned PPC requests'}),list);
 const ds=v.drafts.filter(d=>!number||d.number===number);if(!ds.length)list.append(h('p',{class:'mut',text:'No matching reviews visible to your account.'}));
 for(const d of ds){const f=d.form,detail=btn('Open complete PPC document',{primary:true,onclick:()=>openV805Document(d,async()=>{await draw();await refresh();})});
 const labels={REVIEW_ASSIGNMENT:'AWAITING SPECIALIST / ADMIN REVIEW',PENDING:'AWAITING SUPERVISOR APPROVALS',SUBMITTED:'APPROVED — READY TO START',CORRECTION:'RETURNED FOR CORRECTION',REGULAR:'LEGACY REGULAR WORKFLOW'};
 const box=h('section',{class:'v8draft'},[h('div',{class:'v8head'},[h('h3',{text:f.title}),h('span',{class:'chip',text:labels[d.state]||d.state})]),h('p',{class:'mut',text:d.id+' · Revision '+d.revision+' · '+d.name+' · '+d.areas.join(', ')}),h('p',{class:'mut',text:'Last activity: '+new Date(d.activity).toLocaleString()+(d.number?' · PPC '+d.number:'')}),detail,btn('Related tests',{onclick:()=>v810Linked(d.number)}),d.error?h('p',{class:'warnbox',text:d.error}):null,d.identityError?h('p',{class:'warnbox',text:d.identityError}):null]);
 if(D.writes&&d.canRequeue)box.append(v810Coverage(d,v.substituteCandidates||[],run));
 if(d.slots.length){const approved=d.slots.filter(s=>s.decision==='APPROVED').length;box.append(h('p',{class:'v809progress',text:approved+' / '+(d.required??d.slots.length)+' required approvals · '+d.slots.length+' assigned'+(d.state==='CORRECTION'?' (not valid for next revision)':'')}));if(d.slots[0].note)box.append(h('p',{class:'mut',text:'Assignment reason: '+d.slots[0].note+' · Assigned by '+d.slots[0].assignedBy}));}
 for(const s of d.slots){const row=h('div',{class:'v8slot'},[h('b',{text:s.name||s.email||'Missing shift supervisor'}),h('span',{text:s.department+' · '+s.shift+' · '+(s.role?s.role+' · ':'')+(s.email||'No eligible reviewer')}),h('span',{class:'chip '+(s.decision==='REJECTED'?'r':s.decision==='PENDING'?'a':''),text:s.decision==='APPROVED'&&d.state==='CORRECTION'?'PREVIOUS APPROVAL — RESET ON RESUBMISSION':s.decision==='NO_LONGER_REQUIRED'?'NO LONGER REQUIRED':s.decision}),s.comment?h('p',{text:s.comment}):null]);
 if(D.writes&&d.canDecide&&!d.identityError&&d.state==='PENDING'&&['WEEKDAY','WEEKEND'].includes(s.shift)&&s.decision==='PENDING'&&s.email===D.user.email){const c=h('textarea',{placeholder:'Comment (required for rejection)',maxlength:'1000'});row.append(c,h('div',{class:'actions'},[btn('Approve',{primary:true,onclick:e=>{const b=e.currentTarget;if(b.dataset.confirm!=='yes'){b.dataset.confirm='yes';b.textContent='Confirm approval';return;}run('v8Decide',{id:d.id,revision:d.revision,department:s.department,shift:s.shift,decision:'APPROVED',comment:c.value});}}),btn('Return for correction',{onclick:()=>run('v8Decide',{id:d.id,revision:d.revision,department:s.department,shift:s.shift,decision:'REJECTED',comment:c.value})})]));}box.append(row);}
 if(D.writes&&d.canEdit)box.append(btn(d.owner===D.user.email?'Edit / save revision':'Edit document / return to requester',{onclick:()=>openV805Document(d,async()=>{await draw();await refresh();},true)}));else if(D.writes&&!d.number&&d.owner===D.user.email&&d.state==='CORRECTION')box.append(btn('Revise and resubmit',{primary:true,onclick:()=>{close();WZ.request.open(null,d);}}));
 if(D.writes&&d.canReturn){const c=h('textarea',{placeholder:'Reason for returning this request',maxlength:'1000',rows:2});box.append(h('details',{class:'v809return'},[h('summary',{text:'Return for correction'}),c,btn('Return to requester',{onclick:()=>run('v8Return',{id:d.id,revision:d.revision,state:d.state,comment:c.value})})]));}
 if(d.history&&d.history.length)box.append(h('details',{class:'v809history'},[h('summary',{text:'Previous revision decisions ('+d.history.length+')'}),...d.history.map(a=>h('p',{class:'mut',text:'Revision '+a.revision+' · '+a.email+' · '+a.decision+' · '+a.at+(a.comment?' · '+a.comment:'')}))]));
 list.append(box);}
 }
 try{await draw();}catch(e){status.textContent=e.message;status.classList.add('err');}
}
function openV805Document(d,onSaved,startEdit){
 const source=$('#rqForm');if(!source)return;
 const form=source.cloneNode(true);form.querySelectorAll('.wz-hint,.attach.stage').forEach(n=>n.remove());
 const mapping={rqInit:'requestor',rqMgr:'manager',rqDate:'requestDate',rqDue:'dueDate',rqWiPrint:'wiNumbers',rqPpcPrint:'number',rqChTitle:'title',rqDesc:'description',rqJust:'justification',rqImpQ:'impactQuality',rqImpC:'impactCost',rqImpS:'impactSchedule',rqImpR:'impactResources',rqImpO:'impactOther',rqEmail:'email',rqPoc:'poc',rqType:'changeType',rqEffort:'effort'};
 const fixed=new Set(['requestor','email','requestDate','wiNumbers','number']);const fields={};
 for(const [id,key] of Object.entries(mapping)){const el=form.querySelector('#'+id);if(!el)continue;el.value=key==='number'?d.number||'Not issued':d.form[key]||'';fields[key]=el;}
 const radios=Array.from(form.querySelectorAll('input[name=prio]'));radios.forEach(e=>{e.checked=e.value===d.form.formPriority;e.name='v805DocumentPriority';});
 form.removeAttribute('id');form.querySelectorAll('[id]').forEach(e=>e.removeAttribute('id'));form.addEventListener('submit',e=>e.preventDefault());
 const editable=!!(D.writes&&d.canEdit&&!d.identityError),owner=d.owner===D.user.email;
 const ov=h('div',{class:'wz-overlay v805doc',role:'dialog','aria-modal':'true','aria-label':'SOP-06-01 complete PPC document'});
 const panel=h('div',{class:'wz v805paper'}), msg=h('p',{class:'v805msg',role:'status'});let editing=false,busy=false,saved=false,dirty=false,discardArmed=false;
 const close=()=>{if(busy)return;if(editing&&dirty&&!saved&&!discardArmed){discardArmed=true;msg.textContent='Unsaved changes. Click Close again to discard, or Save to keep them.';return;}document.removeEventListener('keydown',key,true);ov.remove();};
 const key=e=>{if(e.key==='Escape'&&Array.from(document.querySelectorAll('.v805doc')).pop()===ov){e.stopImmediatePropagation();close();}};
 const edit=btn('Edit document',{primary:true,disabled:!editable,onclick:()=>setEdit(true)});
 const save=btn(owner?'Save & resubmit for review':'Save correction & return to requester',{primary:true,onclick:async()=>{
  if(busy||!editing||!editable)return;const changes={};for(const [k,el] of Object.entries(fields)){if(!fixed.has(k))changes[k]=el.value;}
  changes.formPriority=(radios.find(e=>e.checked)||{}).value||'Low';
  if(!changes.title.trim()||!changes.description.trim()||!changes.justification.trim()){msg.textContent='Title, description and justification are required.';return;}
  // The labeled Save button is the explicit action; no cross-origin browser dialog.
  busy=true;save.disabled=true;msg.textContent='Saving document revision...';
  try{const r=await api('v805EditProposal',{revisionId:d.id,expectedRevision:d.revision,changes});saved=true;dirty=false;setEdit(false);edit.disabled=true;msg.textContent=owner?'Revision '+(r.revision||Number(d.revision)+1)+' saved. '+'Awaiting counterpart supervisor approval or coverage review.':'Correction saved. Original requester must review and resubmit.';try{await onSaved();}catch(e){msg.textContent+=' Refresh the dashboard to see the latest state.';}}catch(e){msg.textContent=e.message;save.disabled=false;}finally{busy=false;}
 }});
 function setEdit(v){editing=!!v&&editable&&!saved;form.classList.toggle('v807editing',editing);for(const [k,el] of Object.entries(fields)){const lock=!editing||fixed.has(k);el.disabled=el.tagName==='SELECT'&&lock;if(el.tagName!=='SELECT')el.readOnly=lock;el.classList.toggle('v807editable',!lock);}radios.forEach(e=>e.disabled=!editing);save.hidden=!editing;edit.hidden=editing||!editable||saved;msg.textContent=editing?(owner?'EDIT MODE — blue fields are editable. Save creates a new revision and returns it to Specialist / Admin review.':'EDIT MODE — blue fields are editable. Save returns your correction to the requester; it does not approve the PPC.'):'Original submitted SOP-06-01 · read only';if(editing&&fields.title)fields.title.focus({preventScroll:true});}
 form.addEventListener('input',()=>{if(editing){dirty=true;discardArmed=false;}});form.addEventListener('change',()=>{if(editing){dirty=true;discardArmed=false;}});
 form.append(h('p',{class:'mut',text:'Testing references: '+(d.form.testReferences||[]).map(t=>t.id+' ('+t.status+')').join(', ')})); panel.append(h('div',{class:'wz-bar'},[h('h2',{text:'Existing PPC · SOP-06-01 · V8.1.0'}),h('button',{class:'wz-white',type:'button',onclick:close},'Close')]),h('div',{class:'v805meta'},[h('b',{text:(d.number||'Unnumbered proposal')+' · Revision '+d.revision}),h('p',{text:'Requester: '+d.name+' · Affected areas: '+d.areas.join(', ')}),h('p',{text:'Department: '+(d.form.department||'Not recorded')+' · WI: '+(d.form.wiNumbers||'Not recorded')+' · Existing PPC — number retained'}),d.identityError?h('p',{class:'v805reason',text:d.identityError}):null,d.error?h('p',{class:'v805reason',text:d.error}):null]),h('div',{class:'v805sheet'},form),h('div',{class:'v805actions'},[msg,edit,save,btn('Close',{onclick:close})]));ov.append(panel);document.body.append(ov);document.addEventListener('keydown',key,true);setEdit(!!startEdit&&editable);
}
function v803UsersPanel(v,run){const users=v.users||[],roles=['PRODUCTION_SUPERVISOR','DI_SUPERVISOR','MAINTENANCE_SUPERVISOR','PRODUCTION_MANAGER','DI_MANAGER','SAFETY_MAINTENANCE_MANAGER','ENGINEER_MANAGER','MANAGER','SUPERVISOR','SPECIALIST','DIRECTOR','REQUESTOR'];const pick=h('select',null,[h('option',{value:'',text:'Add employee'}),...users.map(u=>h('option',{value:u.email,text:u.name+' — '+u.role}))]);const email=h('input',{type:'email'}),name=h('input'),role=h('select',null,roles.concat('ADMIN').map(r=>h('option',{value:r,text:r}))),department=h('input',{placeholder:'SUR, AR'}),shift=h('select',null,['','WEEKDAY','WEEKEND','BOTH'].map(r=>h('option',{value:r,text:r||'Not assigned'}))),username=h('input'),enabled=h('input',{type:'checkbox'}),approve=h('input',{type:'checkbox'});const save=btn('Save employee',{primary:true,onclick:()=>run('v803UserSave',{email:email.value,name:name.value,role:role.value,department:department.value,shift:shift.value,username:username.value,enabled:enabled.checked,approve:approve.checked})});function fill(){const u=users.find(x=>x.email===pick.value);email.value=u?u.email:'';email.readOnly=!!u;name.value=u?u.name:'';role.value=u?u.role:'REQUESTOR';department.value=u?u.department:'';shift.value=u?u.shift:'';username.value=u?u.username:'';enabled.checked=u?u.enabled:false;approve.checked=u?u.approve:false;save.disabled=!!(u&&u.role==='ADMIN');}pick.addEventListener('change',fill);fill();const field=(t,e)=>h('label',null,[t,e]);return h('details',{open:true},[h('summary',{text:'Administrator · PPC User Management'}),h('p',{class:'mut',text:'Single employee record in PPC_USERS. LMS username is a reference only; the original LMS login is unchanged. Admin accounts are edited in the sheet only.'}),h('div',{class:'v8slot'},[field('Employee',pick),field('Zenni email',email),field('Display name',name),field('Role',role),field('Departments (comma-separated codes)',department),field('Shift',shift),field('LMS Username',username),field('Dashboard enabled',enabled),field('Can approve',approve),save])]);}

/* V8.1.0: separate testing workspace. All mutations use the versioned server API. */
let T810=null, TF810='', TS810='All', T810Flight=null, T810ContextFlight=null;
// Coalesce simultaneous reads, not completed responses. A later opening always checks fresh permissions/data.
function v810FetchDashboard(){if(T810Flight)return T810Flight;const p=api('testDashboard');T810Flight=p;const clear=()=>{if(T810Flight===p)T810Flight=null;};p.then(clear,clear);return p;}
// A form needs the live catalog and permission context, not every test summary. If the board is already loading, share that request.
function v810FetchFormContext(){if(T810Flight)return T810Flight;if(T810ContextFlight)return T810ContextFlight;const p=api('testFormContext').catch(e=>{if(e.code==='BAD_ACTION'){console.warn('PPC R5 backend is not deployed; using full test dashboard.');return v810FetchDashboard();}throw e;});T810ContextFlight=p;const clear=()=>{if(T810ContextFlight===p)T810ContextFlight=null;};p.then(clear,clear);return p;}
const ST810=['Not Started','In Progress','Awaiting Review','Approved','Terminated'];
const STATE810={REVIEW_ASSIGNMENT:'Awaiting manager assignment',AWAITING_SIGNATURE:'Awaiting initial signatures',AUTHORIZED:'Authorized — ready to start',CORRECTION:'Returned for correction',IN_PROGRESS:'Testing in progress',RESULTS_REVIEW:'Awaiting final manager assignment',AWAITING_FINAL_SIGNATURE:'Awaiting final signatures',APPROVED:'Approved',TERMINATED:'Terminated',LEGACY:'Legacy / Unverified'};
function v810Modal(title){const ov=h('div',{class:'wz-overlay editov v810overlay',role:'dialog','aria-modal':'true','aria-label':title}),body=h('div',{class:'v810body'}),msg=h('p',{class:'editmsg',role:'status'}),panel=h('div',{class:'editbox v810panel'},[h('div',{class:'v8head'},[h('h2',{text:title}),btn('Close',{onclick:()=>ov.remove()})]),msg,body]);ov.append(panel);document.body.append(ov);return {ov,body,msg};}
function v810Error(m,e){m.msg.textContent=e.message||String(e);m.msg.classList.add('err');}
function v810Field(label,value='',type='text',required=false){const e=h(type==='textarea'?'textarea':'input',{type:type==='textarea'?null:type,required,rows:type==='textarea'?3:null});e.value=value==null?'':value;return {e,node:h('label',{class:'v810field'},[label,e])};}
function v810Select(label,opts,value){const e=h('select',null,opts.map(([v,t])=>h('option',{value:v,text:t})));if(value!=null)e.value=value;return {e,node:h('label',{class:'v810field'},[label,e])};}
function v810FillRefs(box){box.replaceChildren(h('legend',{text:'Optional previous testing references'}));const refs=D.testReferences||[];if(!refs.length)box.append(h('p',{class:'mut',text:'No approved or terminated tests available.'}));else refs.forEach(t=>box.append(h('label',{class:'v810check'},[h('input',{type:'checkbox',value:t.id}),h('span',{text:t.title+' · '+t.state+' · '+t.id})])));}
function v810Coverage(d,users,run){const note=v810Field('Coverage review reason','','textarea',true),fields=[];const box=h('details',{class:'v809assign'},[h('summary',{text:'Resolve supervisor coverage / requeue'}),h('p',{class:'mut',text:'Requeue resets approvals. Select substitutes only for missing slots; the server validates independence.'})]);d.slots.filter(s=>!s.email).forEach(s=>{const f=v810Select(s.department+' '+s.shift,[['','Use automatic coverage'],...users.filter(u=>[s.shift,'BOTH'].includes(u.shift)).map(u=>[u.email,u.name+' · '+u.shift])]);fields.push({s,f});box.append(f.node);});box.append(note.node,btn('Requeue supervisor approvals',{onclick:()=>run('ppcRequeue',{id:d.id,revision:d.revision,note:note.e.value,substitutes:fields.filter(x=>x.f.e.value).map(x=>({department:x.s.department,shift:x.s.shift,email:x.f.e.value}))})}));return box;}
function v810TestingView(){return h('section',{class:'view',id:'v-tests'},[h('h1',{text:'PPC Dashboard TEST'}),h('p',{class:'lead',text:'Proposal of Process Change Testing — SOP-06-02'}),h('div',{id:'v810TestRoot'},h('p',{text:'Open this workspace to load tests.'}))]);}
let T810LoadGeneration=0;
async function v810LoadTests(){const root=$('#v810TestRoot');if(!root)return;const generation=++T810LoadGeneration;root.textContent='Loading testing workspace…';try{const data=await v810FetchDashboard();if(!root.isConnected||generation!==T810LoadGeneration)return;T810=data;v810DrawTests(root);}catch(e){if(root.isConnected&&generation===T810LoadGeneration)root.textContent=e.message;}}
function v810DrawTests(root){const t=T810;if(!t)return;const search=h('input',{type:'search',placeholder:'Search Test ID, PPC, WI, department or title','aria-label':'Search tests'});search.value=TF810;const list=h('div',{class:'v810cards'});const draw=()=>{TF810=search.value;const q=TF810.toLowerCase();const rows=[...t.tests,...t.legacy].filter(x=>(TS810==='All'||(TS810==='My signatures'?x.awaitingMySignature:TS810==='Review queue'?['REVIEW_ASSIGNMENT','RESULTS_REVIEW'].includes(x.state):x.status===TS810))&&[x.id,x.ppc,x.wi,x.title,x.department,x.owner].join(' ').toLowerCase().includes(q));list.replaceChildren(...rows.map(x=>h('article',{class:'v810card'},[h('span',{class:'chip',text:x.status}),h('h3',{text:x.title||x.reason}),h('p',{class:'mut',text:x.department+' · '+(x.ppc||'Standalone')+' · '+(x.wi||'No WI')}),h('p',{text:STATE810[x.state]||x.state}),h('p',{class:'mut',text:'Owner: '+x.owner+' · '+x.start+' → '+x.end}),x.initial?h('p',{text:'Authorization '+x.initial.approved+'/'+x.initial.required+' · Final '+x.final.approved+'/'+x.final.required}):null,h('small',{text:x.id}),btn('Open SOP-06-02',{primary:true,onclick:()=>v810OpenTest(x.id)})])));if(!rows.length)list.append(h('p',{class:'mut',text:'No matching tests.'}));};search.addEventListener('input',draw);const filter=v810Select('Filter',[['All','All tests'],...ST810.map(s=>[s,s]),['Legacy / Unverified','Legacy / Unverified'],...(t.can.review?[['Review queue','Test review queue']]:[]),...(t.can.sign?[['My signatures','My signatures']]:[])],TS810);filter.e.onchange=()=>{TS810=filter.e.value;draw();};root.replaceChildren(h('div',{class:'actions'},[btn('PPC Dashboard',{onclick:()=>show('overview')}),btn('New PPC Test',{primary:true,disabled:!t.writes,onclick:()=>v810NewTest()}),btn('Refresh',{onclick:v810LoadTests})]),h('div',{class:'v810stats'},ST810.map(s=>h('button',{class:'v810stat',type:'button',onclick:()=>{TS810=s;filter.e.value=s;draw();}},[h('b',{text:String(t.counts[s]||0)}),h('span',{text:s})]))),h('div',{class:'v810filters'},[search,filter.node]),list);draw();}
function v810Catalog(t){return [['','Standalone — no PPC reference'],...t.ppcs.filter(x=>!x.ambiguous&&!x.invalidDepartment).map(x=>[x.number,x.number+' · '+x.title+' · '+x.status])];}

/* V8.1.0 UI R2 — reproduce the supplied SOP-06-02 v0 form, with server-verified signatures only.
 * Application actions and assignment controls remain outside the controlled paper document. */
const V810_SOP_LOGO='data:image/png;base64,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';
function v810PaperPage(n){const page=h('article',{class:'paper v810paper','data-sop-page':String(n)});page.append(h('header',{class:'dochead'},[h('div',{class:'dl'},h('img',{class:'v810logo',src:V810_SOP_LOGO,alt:'ZENNI — Eyewear for Everyone'})),h('div',{class:'dm'},[h('div',null,[h('b',{text:'Title: '}),'Proposal of Process Change Testing']),h('div',null,[h('span',null,[h('b',{text:'Doc. #: '}),'SOP-06-02']),h('span',null,[h('b',{text:'Ver.: '}),'0']),h('span',{text:'Page '+n+' of 2'})])]) ]));return page;}
function v810PaperFooter(page,meta){page.append(h('footer',{class:'pfoot',text:'Zenni Optical Form. Users must verify the revision of this document before use.'}));if(meta&&meta.id)page.append(h('div',{class:'v810recordref',text:'Application record: '+meta.id+' · Record revision '+meta.version+(meta.planRevision?' · Plan revision '+meta.planRevision:'')+(meta.resultsRevision?' · Results revision '+meta.resultsRevision:'')}));}
function v810PaperCell(v,cls='',span=1){return h('td',{class:cls,colspan:span},v instanceof Node?v:h('div',{class:'v810value',text:v==null?'':String(v)}));}
function v810PaperRow(...cells){return h('tr',null,cells);}
function v810PaperBar(text,grey=false){return v810PaperRow(h('th',{class:'v810paperbar'+(grey?' grey':''),colspan:3,text}));}
function v810PaperTable(rows){return h('table',{class:'v810papertable'},[h('colgroup',null,[h('col',{style:'width:26%'}),h('col',{style:'width:45%'}),h('col',{style:'width:29%'})]),h('tbody',null,rows)]);}
function v810PaperLabel(text){return v810PaperCell(text,'v810paperlabel');}
function v810PaperFieldRow(label,value,cls=''){return v810PaperRow(v810PaperLabel(label),v810PaperCell(value,cls,2));}
function v810SignatureGrid(phase){const rows=[],people=phase?(phase.managers||[]):[];const total=Math.max(3,people.length);for(let i=0;i<total;i++){const m=people[i],sig=m&&m.signature;let who='',role='',date='',detail='';if(sig){who=sig.name||m.name;role=sig.role||m.role;date=v810SignatureDate(sig.at);detail=(sig.decision==='APPROVED'?'Approved':'Rejected')+' · Electronically signed';}else if(m){detail=(m.decision==='PENDING'?'Awaiting signature':String(m.decision||'').replaceAll('_',' ').toLowerCase())+' — '+m.name;role=m.role||'';}rows.push(h('div',{class:'v810sigrow'},[h('div',null,[h('div',{class:'v810sigline',text:who}),detail?h('small',{class:'v810sigstatus',text:detail}):null]),h('div',{class:'v810sigline',text:role.replaceAll('_',' ')}),h('div',{class:'v810sigline',text:date})]));}return h('div',{class:'v810sigblock'},[h('div',{class:'v810sigrow v810sighead'},[h('b',{class:'v810sigheadwide',text:'Applicable Management Signatures:'}),h('b',{text:'Date:'})]),...rows,h('div',{class:'v810sigrow v810sigfoot'},[h('span'),h('span',{text:'Title (Please Print)'}),h('span')]),phase?h('small',{class:'v810sigcaption',text:phase.approved+' / '+phase.required+' required signatures · verified by authenticated PPC account'}):h('small',{class:'v810sigcaption',text:'No electronic signatures recorded.'})]);}
function v810PaperChecks(items){return h('div',{class:'v810paperchecks'},items.map(([on,label])=>h('span',null,[h('span',{class:'v810boxmark','aria-label':on?'Checked':'Not checked',text:on?'☑':'☐'}),' '+label])));}
function v810PaperControl(f,label){f.setAttribute('aria-label',label);return f;}
let v810ChoiceSequence=0;
function v810PaperRadio(label,items,initial){const group=h('div',{class:'v810paperchoices',role:'radiogroup','aria-label':label});const name='v810-choice-'+(++v810ChoiceSequence);for(const [v,t] of items){const input=h('input',{type:'radio',name,value:v});input.checked=String(initial??'')===String(v);group.append(h('label',null,[input,h('span',{text:t})]));}Object.defineProperty(group,'value',{get(){return group.querySelector('input:checked')?.value||'';},set(v){group.querySelectorAll('input').forEach(i=>i.checked=i.value===String(v));}});return {e:group};}
function v810SopDate(v){const m=/^(\d{4})-(\d{2})-(\d{2})$/.exec(String(v||''));return m?m[2]+'/'+m[3]+'/'+m[1]:String(v||'');}
function v810SignatureDate(at){if(!at)return '';const date=new Date(at);if(!Number.isFinite(date.valueOf()))return String(at);return new Intl.DateTimeFormat('en-US',{timeZone:'America/New_York',year:'numeric',month:'2-digit',day:'2-digit'}).format(date);}

function v810PaperPage1(p,phase,fields={},meta){const val=k=>fields[k]||p[k]||'',page=v810PaperPage(1),dates=h('div',{class:'v810datepair'},fields.start?[v810PaperControl(fields.start,'Test start'),' — ',v810PaperControl(fields.end,'Test end')]:[v810SopDate(p.start),' — ',v810SopDate(p.end)]),tn=fields.testNumber?v810PaperControl(fields.testNumber,'Test number'):v810PaperChecks([1,2,3,4,5].map(n=>[Number(p.testNumber)===n,String(n)]));
const rows=[v810PaperBar('Test for Change',true),v810PaperBar('Test Details'),v810PaperFieldRow('Test Reason:',val('reason'),'v810medium'),v810PaperRow(v810PaperLabel('Main POC for Test:'),v810PaperCell(val('poc')),v810PaperCell(h('div',{class:'v810ppcno'},[h('b',{text:'PPC No.'}),h('small',{text:'(Doc Control Use Only)'}),h('div',{class:'v810value',text:p.ppc||'Standalone — no PPC reference'})]))),v810PaperFieldRow('Test Timeline (Dates):',dates),v810PaperRow(v810PaperCell(v810SignatureGrid(phase),'v810signaturecell',3)),v810PaperBar('Test Parameters & Results'),v810PaperFieldRow('Test Number:',tn),v810PaperFieldRow('Define the Test:',val('defineTest'),'v810tall'),v810PaperFieldRow('Test Variants (Variant Date/Description):',val('variants'),'v810medium'),v810PaperFieldRow('Test Timeline (Hours/Dates):',val('timeline'),'v810medium'),v810PaperFieldRow('Test Resources Needed:',val('resources'),'v810medium'),v810PaperFieldRow('Expected Test Results (Must be a measurable result):',val('expected'),'v810tall')];
const table=v810PaperTable(rows);page.append(table);if(fields.ppc){const refText=table.querySelector('.v810ppcno .v810value');const sync=()=>refText.textContent=fields.ppc.value||'Standalone — no PPC reference';fields.ppc.addEventListener('change',sync);sync();}v810PaperFooter(page,meta);return page;}
function v810PaperPage2(d,phase,fields={},meta=d){const r=d.results||{},page=v810PaperPage(2),val=k=>fields[k]||r[k]||'',actual=h('div',{class:'v810resultsarea'},[h('p',{class:'v810formhint',text:'Share links/data/screenshots/pictures/etc. that demonstrate test results.'}),typeof val('actual')==='string'?h('div',{class:'v810value v810actual',text:val('actual')}):val('actual'),h('div',{class:'v810evidence'},[h('b',{text:'Evidence link: '}),typeof val('evidence')==='string'?h('span',{text:val('evidence')}):val('evidence')]),...(fields.evidenceControls?[fields.evidenceControls]:[...((d.plan||{}).attachments||[]),...(r.attachments||[])].map(x=>h('p',{class:'v810evidence',text:(x.name||'Evidence file')+(x.caption?' — '+x.caption:'')})))]),comments=h('div',null,[typeof val('comments')==='string'?h('div',{class:'v810value',text:val('comments')}):val('comments'),...(phase?(phase.managers||[]).filter(x=>x.signature&&x.signature.comment).map(x=>h('p',{class:'v810decisioncomment',text:x.signature.name+' ('+x.signature.decision+'): '+x.signature.comment})):[])]);
const impacts=fields.impactsRevised||v810PaperChecks([[r.impactsRevised===true,'Yes'],[r.impactsRevised===false,'No, initial impact assessment is correct.']]),successful=fields.successful||v810PaperChecks([[r.successful===true,'Yes'],[r.successful===false,'No, requires further testing.']]);page.append(v810PaperTable([v810PaperFieldRow('Test Results:',actual,'v810resultcell'),v810PaperFieldRow('Impacts Revised?',impacts),v810PaperFieldRow('Test Successful?',successful),v810PaperBar('Final Management Approval'),v810PaperRow(v810PaperCell(v810PaperChecks([[d.state==='APPROVED','Accepted/Approved'],[d.state==='TERMINATED','Rejected/Not Approved – provide justification below']]),'',3)),v810PaperRow(v810PaperCell(v810SignatureGrid(phase),'v810signaturecell',3)),v810PaperRow(v810PaperCell(h('div',{class:'v810comments'},[h('b',{text:'Comments:'}),comments]),'v810tall',3))]));v810PaperFooter(page,meta);return page;}
function v810PrintSaved(d,initial,final,meta=d){const area=$('#printArea');area.replaceChildren(v810PaperPage1(d.plan,initial,{},meta),v810PaperPage2(d,final,{},meta));document.body.classList.add('printing-record','printing-v810');window.print();}
window.addEventListener('afterprint',()=>{document.body.classList.remove('printing-v810');});

function v810PlanForm(m,t,plan,locked=false){const p=plan||{},fields={},setup=h('div',{class:'v810section v810setup'},h('h3',{text:'Test setup — application information'})),add=(k,l,type='text',req=false,group)=>{const f=v810Field(l,p[k],type,req);fields[k]=v810PaperControl(f.e,l);if(group)group.append(f.node);};const ref=v810Select('PPC reference',v810Catalog(t),p.ppc||'');const dept=v810Select('Department',[['','Choose department'],...D.departments.map(d=>[d.code,d.label])],p.department||'');fields.ppc=ref.e;fields.department=dept.e;setup.append(ref.node,dept.node);add('wi','WI number(s)','text',false,setup);add('title','Testing title','text',true,setup);add('reason','Test reason','textarea',true);add('poc','Main POC for Test','text',true);add('start','Test start','date',true);add('end','Test end','date',true);const tn=v810PaperRadio('Test number',[1,2,3,4,5].map(n=>[String(n),String(n)]),String(p.testNumber||1));fields.testNumber=tn.e;add('defineTest','Define the Test','textarea',true);add('variants','Test Variants (Variant Date/Description)','textarea');add('timeline','Test Timeline (Hours/Dates)','textarea');add('resources','Test Resources Needed','textarea');add('expected','Expected measurable test results','textarea',true);if(!p.poc)fields.poc.value=D.user.name;const fill=()=>{const x=t.ppcs.find(y=>y.number===ref.e.value);dept.e.disabled=!!x||locked;fields.wi.readOnly=!!x;if(x){dept.e.value=x.department;fields.wi.value=x.wi||'';fields.title.value=x.title||'';fields.reason.value=x.description||'';fields.poc.value=x.poc||D.user.name;}};ref.e.onchange=fill;if(locked){ref.e.disabled=true;dept.e.disabled=true;fields.wi.readOnly=!!p.ppc;}else fill();setup.append(h('p',{class:'mut',text:'Minimum planned duration: '+t.config.minTestDays+' calendar days.'}));m.body.append(setup,v810PaperPage1(p,null,fields),h('p',{class:'mut',text:'Page 2 is completed after initial management authorization. No signatures are carried into a revised proposal.'}),v810PaperPage2({results:{},state:'REVIEW_ASSIGNMENT'},null));return ()=>Object.fromEntries(Object.entries(fields).map(([k,e])=>[k,e.value]));}
function v810ProposalEvidenceQueue(){
  const queued=[],box=h('div',{class:'v810evidencebox'}),status=h('p',{role:'status',class:'attachmsg'}),list=h('div'),file=h('input',{type:'file',multiple:true,accept:'image/png,image/jpeg,image/gif,image/webp,.pdf,.docx,.xlsx','aria-label':'Choose supporting evidence'}),paste=h('div',{class:'v810paste',tabindex:'0',role:'group','aria-label':'Paste screenshot or drop evidence',text:'Click here and press Ctrl+V to paste a screenshot, or drag files here.'});
  const draw=()=>{list.replaceChildren(...queued.map((item,i)=>h('div',{class:'v810evrow'},[h('span',{text:item.name+' · '+Math.ceil(item.file.size/1024)+' KB'}),btn('Remove',{onclick:()=>{queued.splice(i,1);draw();status.textContent='File removed.';}})])));};
  const pick=files=>{let rejected=[];for(const f of files){if(!f.size||f.size+queued.reduce((n,x)=>n+x.file.size,0)>4*1024*1024||queued.length>=20){rejected.push(f.name||'Screenshot');continue;}if(!/\.(png|jpe?g|gif|webp|pdf|docx|xlsx)$/i.test(f.name||'')&&!/^image\/(png|jpeg|gif|webp)$/.test(f.type)){rejected.push(f.name||'Unsupported file');continue;}queued.push({file:f,name:f.name||'Screenshot.png'});}draw();status.textContent=rejected.length?'Not added (type, empty file, or 4 MB total limit): '+rejected.join(', '):queued.length+' file(s) ready to submit.';};
  file.onchange=()=>{pick(Array.from(file.files));file.value='';};paste.onpaste=e=>{const fs=Array.from(e.clipboardData?.items||[]).filter(x=>x.kind==='file'&&x.type.startsWith('image/')).map(x=>x.getAsFile()).filter(Boolean);if(fs.length){e.preventDefault();pick(fs);}else status.textContent='Copy a screenshot first, then paste here.';};paste.ondragover=e=>e.preventDefault();paste.ondrop=e=>{e.preventDefault();pick(Array.from(e.dataTransfer.files));};
  box.append(h('b',{text:'Supporting evidence — testing proposal'}),h('small',{text:'Attach existing documents or screenshots for initial management review. Actual results remain locked until testing is authorized.'}),file,paste,list,status,h('small',{text:'PNG, JPEG, GIF, WebP, PDF, DOCX, XLSX · 4 MB total at initial submission. More files may be added before manager assignment (20 total per revision).'}));
  return {box,names:()=>queued.map(x=>x.name),payload:()=>Promise.all(queued.map(async x=>({name:x.name,data:await fileToBase64(x.file)})))};
}
async function v810NewTest(ppc){
  const m=v810Modal('New PPC Test · SOP-06-02');
  try{
    const t=await v810FetchFormContext();if(!m.ov.isConnected)return;
    const values=v810PlanForm(m,t,{ppc:ppc||''});
    const [setup,page1,hint,page2]=Array.from(m.body.children);
    const proposalEvidence=v810ProposalEvidenceQueue();
    if(t.writes&&D.can.attach&&t.config.proposalEvidence===true)page2.querySelector(".v810resultsarea").append(proposalEvidence.box);else page2.querySelector(".v810resultsarea").append(h("p",{class:"mut",text:!t.writes?"Uploads unavailable: read-only mode.":!D.can.attach?"Evidence storage is not configured.":"Proposal evidence requires the UI R4 backend update."}));
    const button=(label,cls,fn)=>h('button',{type:'button',class:cls,onclick:fn},label);
    const panel=h('div',{class:'wz v810panel v810wizard','data-step':'1'});
    m.ov.classList.remove('editov');m.ov.classList.add('v810wizardoverlay');
    const print=button('Print / PDF','wz-white',()=>v810PrintSaved({plan:{...values(),attachments:proposalEvidence.names().map(name=>({name}))},results:{}},null,null,{}));
    const close=button('×','wz-x',()=>{if(!busy)m.ov.remove();});close.setAttribute('aria-label','Close');
    const header=h('div',{class:'wz-bar'},[h('h2',{text:'New PPC Test · SOP-06-02'}),h('div',null,[print,close])]);
    const labels=['1 · Test Setup','2 · Fill Testing Form','3 · Review & Submit'];
    const tabs=labels.map((label,i)=>button(label,'',()=>go(i+1)));
    const nav=h('div',{class:'wz-tabs','aria-label':'Testing form steps'},tabs);
    const card=(n,title,kids)=>h('section',{class:'wz-card v810step','data-panel':String(n)},[h('div',{class:'wz-ch'},[h('b',{text:title}),h('span',{text:n===2?'SOP-06-02 · Ver. 0':'Step '+n+' of 3'})]),...kids]);
    setup.className='wz-f v810setup';setup.querySelector('h3')?.remove();
    hint.className='wz-hint';hint.textContent='Page 2 retains the official form. Supporting proposal evidence can be attached now. Actual results and final signatures become available after authorization and testing begins.';
    const review=h('div',{class:'wz-f v810review'});
    const body=h('div',{class:'wz-body v810wizardbody'},[card(1,'1 · Test Setup',[setup]),card(2,'2 · Proposal of Process Change Testing',[page1,hint,page2]),card(3,'3 · Review & Submit',[review])]);
    let step=1,busy=false;
    const back=button('← Back','wz-out',()=>go(step-1)), counter=h('span'), next=button('Continue →','wz-blue',()=>step===3?submit():go(step+1));
    m.msg.className='v810wizardmsg';m.msg.setAttribute('aria-live','polite');
    panel.append(header,nav,m.msg,body,h('div',{class:'wz-nav'},[back,counter,next]));m.ov.replaceChildren(panel);
    function error(text){m.msg.textContent=text;m.msg.classList.add('err');}
    function valid(n){const v=values();if(n===1){if(!v.department)return 'Select a testing department.';if(!v.title.trim())return 'Enter a testing title.';if(!v.ppc&&v.wi.trim()){const wis=v.wi.toUpperCase().split(/[,;\n]+/).map(x=>x.trim()).filter(Boolean);if(!wis.length||wis.some(x=>!/^WI-[A-Z]{2,8}-\d{1,6}$/.test(x)))return 'Enter valid WI numbers or leave blank.';if(wis[0].split('-')[1]!==v.department)return 'Primary WI must match the testing department.';}}
      if(n===2){for(const [key,label] of [['reason','Test reason'],['poc','Main POC for Test'],['start','Test start'],['end','Test end'],['defineTest','Define the Test'],['expected','Expected measurable test results']])if(!String(v[key]||'').trim())return label+' is required.';const days=(Date.parse(v.end)-Date.parse(v.start))/86400000;if(!Number.isFinite(days)||days<Number(t.config.minTestDays))return 'Testing timeline must span at least '+t.config.minTestDays+' calendar days.';}return '';}
    function drawReview(){const v=values(),rows=[['PPC reference',v.ppc||'Standalone — no PPC reference'],['Department',v.department],['WI number(s)',v.wi||'Not assigned'],['Testing title',v.title],['Test reason',v.reason],['Main POC',v.poc],['Test timeline',v.start+' → '+v.end],['Test number',v.testNumber],['Define the Test',v.defineTest],['Variants',v.variants],['Timeline details',v.timeline],['Resources',v.resources],['Expected measurable results',v.expected],['Supporting evidence',proposalEvidence.names().join(', ')||'None']];review.replaceChildren(h('dl',{class:'v810reviewgrid'},rows.flatMap(([k,v])=>[h('dt',{text:k}),h('dd',{text:v||'—'})])),h('p',{class:'wz-info',text:'Submitting sends the proposal to Specialist / Admin for manager assignment. Testing remains locked until the required electronic signatures are recorded.'}));}
    function go(n){if(busy||n<1||n>3)return;if(n>step){for(let i=step;i<n;i++){const issue=valid(i);if(issue){error(issue);return;}}}step=n;panel.dataset.step=String(n);m.msg.textContent='';m.msg.classList.remove('err');tabs.forEach((tab,i)=>{tab.className=i+1===n?'on':i+1<n?'done':'';if(i+1===n)tab.setAttribute('aria-current','step');else tab.removeAttribute('aria-current');});back.disabled=n===1;next.textContent=n===3?'Submit PPC Test — Not Started':'Continue →';next.disabled=n===3&&!t.writes;counter.textContent='Step '+n+' of 3';if(n===3)drawReview();body.scrollTop=0;}
    async function submit(){if(busy||!t.writes)return;const issue=valid(1)||valid(2);if(issue){error(issue);return;}busy=true;next.disabled=true;back.disabled=true;close.disabled=true;tabs.forEach(x=>x.disabled=true);m.msg.textContent='Submitting…';try{const r=await api('testCreate',{...values(),proposalEvidence:await proposalEvidence.payload()});T810Flight=null;m.ov.remove();show('tests');await v810OpenTest(r.id||r.testId);}catch(e){error(e.message||String(e));busy=false;next.disabled=false;back.disabled=false;close.disabled=false;tabs.forEach(x=>x.disabled=false);}}
    go(1);
  }catch(e){v810Error(m,e);}
}
function v810DataTable(obj){return h('dl',{class:'v810dl'},Object.entries(obj||{}).flatMap(([k,v])=>[h('dt',{text:k}),h('dd',{text:v==null?'—':typeof v==='object'?JSON.stringify(v):String(v)})]));}
async function v810Linked(ppc){const m=v810Modal('Related PPC Tests');try{const r=await api('linkedTests',{ppc});m.body.append(...[...r.tests,...r.legacy].map(t=>btn(t.title+' · '+t.status,{onclick:()=>v810OpenTest(t.id)})));if(!r.tests.length&&!r.legacy.length)m.body.append(h('p',{text:'No linked tests.'}));}catch(e){v810Error(m,e);}}
async function v810OpenTest(id,historyVersion,openPage=0){const m=v810Modal('SOP-06-02 — Proposal of Process Change Testing');try{m.msg.textContent='Loading test document…';const a=await api('testGet',{testId:id,includeContext:true,...(historyVersion?{historyVersion}:{})});if(!m.ov.isConnected)return;const t=a.legacy?null:(a.context||await v810FetchFormContext());if(!m.ov.isConnected)return;m.msg.textContent='';if(a.legacy){m.body.append(h('p',{class:'warnbox',text:a.notice}),v810DataTable(a.record),v810DataTable(a.details));return;}const d=a.document,s=a.summary,c=a.capabilities||{},base={testId:id,version:s.version};let busy=false;const run=async(action,args)=>{if(busy)return;busy=true;const controls=$$('button,input,select,textarea',m.body),prior=controls.map(e=>e.disabled);controls.forEach(e=>e.disabled=true);m.msg.textContent='Saving…';m.msg.classList.remove('err');try{const saved=await api(action,{...base,...args});T810Flight=null;m.ov.remove();if(saved.projectionWarning){const w=v810Modal('Saved with a warning');w.body.append(h('p',{text:saved.projectionWarning}));}if(currentView==='tests')v810LoadTests();await v810OpenTest(id,undefined,Math.max(0,Array.from(m.ov.querySelectorAll('.v810savednav button')).findIndex(b=>b.getAttribute('aria-current')==='location')));}catch(e){v810Error(m,e);controls.forEach((e,i)=>e.disabled=prior[i]);}finally{busy=false;}};const allowed=k=>t.writes&&!a.historical&&c[k];const section=(title,kids)=>h('section',{class:'v810section'},[h('h3',{text:title}),...kids]);m.body.append(h('h2',{text:s.title}),h('p',{class:'mut',text:s.id+' · Revision '+s.version+' · '+(STATE810[s.state]||s.state)}),...(a.historical?[h('p',{class:'warnbox',text:'Historical version — read only'})]:[]),h('p',{class:'v810meta',text:'Department: '+d.plan.department+' · WI: '+(d.plan.wi||'Not assigned')+' · Initiator: '+d.ownerName}),v810PaperPage1(d.plan,a.initial,{},s));
function phasePanel(phase,v){const title=phase==='INITIAL'?'Applicable Management Signatures — Initial Authorization':'Final Management Approval';const box=section(title,[]);if(!v)box.append(h('p',{class:'mut',text:'Managers not assigned yet.'}));else{box.append(h('p',{text:v.approved+' / '+v.required+' required signatures · '+v.assigned+' assigned'}),...v.managers.map(x=>h('div',{class:'v810signature'},[h('b',{text:x.name}),h('span',{text:x.role+' · '+x.decision}),x.signature?h('small',{text:x.signature.email+' · '+x.signature.at+' · '+x.signature.meaning+' · '+(x.signature.comment||'')}):null])),h('details',null,[h('summary',{text:'Document fingerprint'}),h('p',{class:'v810hash',text:v.documentHash})]));if(t.writes&&!a.historical&&v.canSign){const consent=h('input',{type:'checkbox'}),comment=v810Field('Decision comment (required when rejecting)','','textarea');const approve=btn('Approve & electronically sign',{primary:true,disabled:true,onclick:()=>run('testSign',{phase,decision:'APPROVED',consent:consent.checked,documentHash:v.documentHash,comment:comment.e.value})}),reject=btn(phase==='INITIAL'?'Reject & return for correction':'Reject & terminate test',{disabled:true,onclick:()=>run('testSign',{phase,decision:'REJECTED',consent:consent.checked,documentHash:v.documentHash,comment:comment.e.value})});consent.onchange=()=>{approve.disabled=!consent.checked;reject.disabled=!consent.checked;};box.append(h('label',{class:'v810check'},[consent,h('span',{text:'I reviewed this document and explicitly authorize my electronic signature for this '+(phase==='INITIAL'?'testing authorization':'final results decision')+'. Signed as '+D.user.name+' ('+D.user.email+').'})]),comment.node,h('div',{class:'actions'},[approve,reject]));}}
if(allowed(phase==='INITIAL'?'assignInitial':'assignFinal')){const candidates=t.managers.filter(x=>x.email!==s.ownerEmail),selected=new Set(v?v.managers.map(x=>x.email):[]),note=v810Field('Assignment reason',v?v.assignmentReason:'','textarea',true),count=v810Select('Required signatures',Array.from({length:Math.min(20,candidates.length)},(_,i)=>[String(i+1),String(i+1)]),String(v?v.required:1)),list=h('div',{class:'v809choices v810managerchoices'}),status=h('p',{role:'status'});const send=btn('Assign & send for signature',{primary:true,onclick:()=>run('testAssign',{phase,count:Number(count.e.value),emails:[...selected],note:note.e.value})});const update=()=>{const required=Number(count.e.value);status.textContent=selected.size+' selected · '+required+' required'+(selected.size>=required&&required>0?' — any '+required+' of '+selected.size+' can sign':' — select additional managers');send.disabled=!note.e.value.trim()||required<1||selected.size<required||selected.size>20;};if(!candidates.length)list.append(h('p',{class:'mut',text:'No eligible managers are configured in PPC_USERS.'}));for(const x of candidates){const cb=h('input',{type:'checkbox',value:x.email});cb.checked=selected.has(x.email);cb.onchange=()=>{cb.checked?selected.add(x.email):selected.delete(x.email);update();};list.append(h('label',{class:'v809choice'},[cb,h('span',null,[h('b',{text:x.name}),h('small',{text:x.role+' · '+x.department}),h('small',{text:x.email})])]));}count.e.onchange=update;note.e.oninput=update;update();box.append(h('details',{open:!v},[h('summary',{text:v?'Reassign managers (resets signatures)':'Assign managers'}),count.node,list,note.node,status,send]));}return box;}
const actionArea=h('div',{class:'v810operations'}),initialControls=phasePanel('INITIAL',a.initial),finalControls=phasePanel('FINAL',a.final);
if(allowed('editPlan'))m.body.append(btn('Revise testing proposal',{onclick:()=>{const edit=v810Modal('Revise SOP-06-02 proposal');const values=v810PlanForm(edit,t,d.plan,true),note=v810Field('Revision reason — changes reset authorization and results','','textarea',true);edit.body.append(note.node,btn('Save revision & restart approval',{primary:true,onclick:async()=>{const changes=values();delete changes.ppc;delete changes.department;edit.ov.remove();await run('testRevise',{changes,note:note.e.value});}}));}}));if(allowed('start'))m.body.append(btn('Start authorized testing',{primary:true,onclick:()=>run('testStart',{})}));
const res=d.results||{},resultFields={};let evidenceDirty=()=>false;const results=section('Testing results & evidence actions',[]);if(allowed('editResults')){const actual=v810Field('Actual results',res.actual,'textarea'),evidence=v810Field('Evidence HTTPS link',res.evidence,'url'),comments=v810Field('Comments',res.comments,'textarea'),imp=v810PaperRadio('Impacts Revised?',[['true','Yes'],['false','No, initial impact assessment is correct.']],res.impactsRevised==null?'':String(res.impactsRevised)),success=v810PaperRadio('Test Successful?',[['true','Yes'],['false','No, requires further testing.']],res.successful==null?'':String(res.successful));const bool=x=>x===''?null:x==='true',payload=submit=>({actual:actual.e.value,evidence:evidence.e.value,comments:comments.e.value,impactsRevised:bool(imp.e.value),successful:bool(success.e.value),submit});evidenceDirty=()=>{const p=payload(false);return ['actual','evidence','comments','impactsRevised','successful'].some(k=>(p[k]??'')!==(res[k]??''));};Object.assign(resultFields,{actual:v810PaperControl(actual.e,'Actual results'),evidence:v810PaperControl(evidence.e,'Evidence HTTPS link'),impactsRevised:v810PaperControl(imp.e,'Impacts Revised?'),successful:v810PaperControl(success.e,'Test Successful?'),comments:v810PaperControl(comments.e,'Comments')});results.append(h('p',{class:'mut',text:'Edit results directly on Page 2, then save or submit below. Saving results changes the results revision and resets any final signatures. Save text before adding evidence.'}),h('div',{class:'actions'},[btn('Save results',{onclick:()=>run('testSaveResults',payload(false))}),btn('Submit results for final review',{primary:true,onclick:()=>run('testSaveResults',payload(true))})]));}
const evidenceBox=h('div',{class:'v810evidencebox'}),evStatus=h('p',{class:'attachmsg',role:'status'});evidenceBox.append(h('b',{text:'Supporting evidence'}));
const evidenceAction=(action,args)=>{if(evidenceDirty()){evStatus.textContent='Save your edited results first using Save results, then add or remove evidence.';return;}return run(action,args);};
const proposalFiles=d.plan.attachments||[],allEvidence=[...proposalFiles,...(res.attachments||[])],proposalPhase=['REVIEW_ASSIGNMENT','CORRECTION'].includes(s.state);
for(const img of allEvidence){const row=h('div',{class:'v810evrow'},[h('span',null,[h('b',{text:img.name}),h('small',{text:(proposalFiles.includes(img)?'Proposal evidence':'Results evidence')+' · '+(img.caption||'')+' · '+Math.ceil(img.bytes/1024)+' KB'})])]);row.append(btn(/^image\//.test(img.type)?'View image':'Download file',{onclick:async()=>{try{const r=await api('testEvidenceRead',{testId:id,id:img.id,historyVersion:s.version});const v=v810Modal(img.name);if(/^image\/(png|jpeg|gif|webp)$/.test(r.type)){v.body.append(h('img',{src:r.dataUrl,alt:img.caption||img.name,class:'v810image'}));}else{const raw=atob(r.dataUrl.split(',')[1]),bytes=Uint8Array.from(raw,x=>x.charCodeAt(0)),url=URL.createObjectURL(new Blob([bytes],{type:'application/octet-stream'}));const link=h('a',{href:url,download:img.name,class:'btn',text:'Download '+img.name});v.body.append(h('p',{text:'Document evidence is downloaded rather than previewed. Open only files you trust.'}),link);v.ov.querySelector('.v8head button').addEventListener('click',()=>URL.revokeObjectURL(url));}}catch(e){evStatus.textContent=e.message;}}}));if(allowed('attachEvidence')&&(proposalPhase===proposalFiles.includes(img)))row.append(btn('Remove',{onclick:()=>evidenceAction('testEvidenceRemove',{id:img.id})}));evidenceBox.append(row);}
if(!allEvidence.length)evidenceBox.append(h('p',{class:'mut',text:'No evidence attached.'}));
if(allowed('attachEvidence')&&D.can.attach){const file=h('input',{type:'file',accept:'image/png,image/jpeg,image/gif,image/webp,.pdf,.docx,.xlsx','aria-label':'Choose evidence file'}),cap=v810Field('Evidence caption'),paste=h('div',{class:'v810paste',tabindex:'0',role:'group','aria-label':'Paste screenshot here',text:'Click here, then press Ctrl+V (or Command+V) to paste a screenshot. You can also drop a file here.'});let chosen=null;const pick=f=>{if(!f)return; if(f.size>4*1024*1024){evStatus.textContent='File exceeds 4 MB.';return;}chosen=f;evStatus.textContent='Ready to upload: '+(f.name||'Screenshot');};file.onchange=()=>pick(file.files[0]);paste.onpaste=e=>{const f=Array.from(e.clipboardData?.items||[]).find(x=>x.kind==='file'&&x.type.startsWith('image/'))?.getAsFile();if(f){e.preventDefault();pick(f);}else evStatus.textContent='Copy a screenshot first, then paste here.';};paste.ondragover=e=>e.preventDefault();paste.ondrop=e=>{e.preventDefault();pick(e.dataTransfer.files[0]);};const upload=btn('Upload evidence',{onclick:async()=>{try{if(!chosen)throw Error('Choose a file or paste a screenshot first.');if(evidenceDirty())throw Error('Save your edited results before uploading evidence.');await evidenceAction('testEvidenceUpload',{name:chosen.name||'Screenshot.png',caption:cap.e.value,data:await fileToBase64(chosen)});}catch(e){evStatus.textContent=e.message;}}});evidenceBox.append(file,paste,cap.node,upload,h('small',{text:'Images, PDF, Word (.docx), Excel (.xlsx) · 4 MB per file · 20 files per revision.'}));}else evidenceBox.append(h('small',{text:!D.can.attach?'Evidence storage is not configured.':!t.writes?'Uploads unavailable: read-only mode.':a.historical?'Historical version: evidence is read-only.':'Evidence is locked during signature review or after finalization; uploads are available before manager assignment and during authorized testing for eligible users.'}));evidenceBox.append(evStatus);resultFields.evidenceControls=evidenceBox;results.append(h('p',{text:'Evidence uploads and downloads are available directly on Page 2.'}));m.body.insertBefore(v810PaperPage2(d,a.final,resultFields,s),Array.from(m.body.children).find(e=>e.tagName==='BUTTON')||null);m.body.append(actionArea);actionArea.append(h('h2',{text:'Workflow actions — not part of the printed SOP'}),initialControls,results,finalControls);const panel=m.body.parentElement;panel.classList.add('v810saved');const head=panel.querySelector('.v8head');head.classList.add('v810savedhead');const tools=h('div',{class:'v810headtools'},[btn('Print / PDF',{onclick:()=>v810PrintSaved(d,a.initial,a.final,s)})]);tools.append(head.querySelector('button'));head.append(tools);const pages=[m.body.querySelector('[data-sop-page="1"]'),m.body.querySelector('[data-sop-page="2"]'),actionArea];const labels=['Page 1 — Test Details','Page 2 — Results & Evidence','Workflow Actions'];const jumps=h('nav',{class:'v810docnav v810savednav','aria-label':'Testing document navigation'});const navButtons=labels.map((label,i)=>btn(label,{onclick:()=>{const target=pages[i];m.body.scrollTop+=target.getBoundingClientRect().top-m.body.getBoundingClientRect().top-8;selectNav(i);}}));function selectNav(i){navButtons.forEach((b,k)=>{b.classList.toggle('primary',i===k);if(i===k)b.setAttribute('aria-current','location');else b.removeAttribute('aria-current');});}jumps.append(...navButtons);panel.insertBefore(jumps,m.body);selectNav(0);if(openPage>0&&navButtons[openPage])requestAnimationFrame(()=>navButtons[openPage].click());let queued=false;m.body.addEventListener('scroll',()=>{if(queued)return;queued=true;requestAnimationFrame(()=>{queued=false;const top=m.body.getBoundingClientRect().top+24;let i=0;pages.forEach((page,k)=>{if(page.getBoundingClientRect().top<=top)i=k;});selectNav(i);});},{passive:true});
if(allowed('returnForCorrection')){const n=v810Field('Return reason','','textarea',true);m.body.append(section('Document Control correction',[n.node,btn('Return for correction',{onclick:()=>run('testReturn',{note:n.e.value})})]));}if(allowed('linkReference')){const p=v810Select('Reference PPC',v810Catalog(t)),n=v810Field('Reference reason','','textarea',true);m.body.append(section('Link finalized test to PPC',[p.node,n.node,btn('Link reference',{onclick:()=>run('testLink',{ppc:p.e.value,note:n.e.value})})]));}m.body.append(section('Related PPCs',[...((d.relatedPpcs||[]).concat(a.referencedBy||[])).map(x=>h('p',{text:x.ppc+' · '+(x.reason||x.source||'Linked')}))]),h('details',null,[h('summary',{text:'Revision & signature audit history ('+a.history.length+')'}),...a.history.map(x=>h('div',{class:'v810signature'},[h('span',{text:'v'+x.version+' · '+x.action+' · '+x.actor+' · '+x.at}),btn('View revision',{onclick:()=>v810OpenTest(id,x.version)})]))]),btn('Print saved SOP-06-02 / PDF',{onclick:()=>v810PrintSaved(d,a.initial,a.final,s)}));}catch(e){v810Error(m,e);}}
function v810Topbar(){if(!D||D.view!=='staff')return;const top=$('#topbar');if(!top)return; if(currentView==='tests'){top.replaceChildren(btn('PPC Dashboard — SOP-06-01',{onclick:()=>{currentView='overview';renderCurrent();}}));}else if(top.textContent==='PPC Dashboard — SOP-06-01'){renderCurrent();}}
boot();

/* RC3: read-only production monitor and explicit synthetic test controls. */
async function ppc820eOpen(){
  const body=h('div',null,h('p',{class:'mut',text:'Loading inactivity records…'}));
  const close=()=>overlay.remove();
  const overlay=h('div',{class:'wz-overlay editov',role:'dialog','aria-modal':'true','aria-label':'Inactivity Monitor'},h('div',{class:'editbox'},[h('h2',{text:'Inactivity Monitor'}),h('p',{class:'sub',text:'Phase 1 RC3 · Isolated test release'}),body,btn('Close',{quiet:true,onclick:close})]));
  document.body.append(overlay);
  try{const x=await api('inactivityMonitor');if(!overlay.isConnected)return;const labels={FIRST:'First warning due',FINAL:'Final warning due',NONE:'Within first 7 days',WAIT:'Waiting for grace period',ELIGIBLE_FOR_REVIEW:'Closure review only',WAIT_PROMISED_DATE:'Waiting for promised date',REVIEW:'Manual review'};
    const children=[h('p',{class:'warnbox',text:x.testMode?'TEST COPY — only the synthetic fixture can be closed or reopened. Its closure uses fictional warning receipts, never the production ledger. No lifecycle notifications are sent.':'Production closure and reopening disabled. Read-only view.'}),h('p',{class:'mut',text:x.scope==='DOCUMENT_CONTROL'?'Document Control view':'Your requests only'}),h('p',{text:'Warnings: '+(x.warningEnabled?x.warningMode:'Disabled')}),h('h3',{text:'Waiting for requester ('+x.rows.length+')'}),table(['PPC','Title','Days','First','Final','Next action','Earliest closure'],x.rows.map(r=>h('tr',null,[td(r.number),td(r.title),td(String(r.days)),td(r.first),td(r.final),td(labels[r.action]||r.action),td(r.earliest||'—')])),'No requester-action records.'),h('h3',{text:'Closed inactive ('+x.closed.length+')'}),table(['PPC','Revision'],x.closed.map(r=>h('tr',null,[td(r.number),td(String(r.revision))])),'No closed records.')];
    if(x.fixture){const f=x.fixture,reason=h('textarea',{maxlength:'1000',placeholder:'Enter a reopening or decision reason'}),msg=h('p',{class:'editmsg',role:'status'}),buttons=[];let busy=false;
      const submit=async(action,extra)=>{if(busy)return;if(action!=='inactivityTestClose'&&!reason.value.trim()){msg.textContent='Enter a reason.';return;}busy=true;buttons.forEach(b=>b.disabled=true);msg.textContent='Saving synthetic transaction…';try{await api(action,{number:f.number,revision:f.revision,cycle:f.cycle,reason:reason.value.trim(),...extra});if(overlay.isConnected){close();await refresh();ppc820eOpen();}}catch(e){msg.textContent=e.message+' — reopen the monitor before retrying.';msg.classList.add('err');}};
      if(f.canClose)buttons.push(btn('Close synthetic PPC',{primary:true,onclick:()=>submit('inactivityTestClose',{})}));if(f.canRequest)buttons.push(btn('Request to Reopen',{primary:true,onclick:()=>submit('inactivityTestRequest',{})}));if(f.canDecide){buttons.push(btn('Approve reopening',{primary:true,onclick:()=>submit('inactivityTestDecision',{decision:'APPROVE',requestId:f.request.id})}),btn('Decline reopening',{onclick:()=>submit('inactivityTestDecision',{decision:'DECLINE',requestId:f.request.id})}));}
      children.push(h('section',{class:'stepper'},[h('h3',{text:'Synthetic lifecycle · '+f.number}),h('p',{text:'State: '+f.state}),f.request?h('p',{text:'Pending reopening: '+f.request.reason}):null,(f.canRequest||f.canDecide)?h('label',null,['Required reason',reason]):null,h('div',{class:'actions'},buttons),msg]));}
    setKids(body,children);
  }catch(e){setKids(body,[h('p',{class:'warnbox',text:'Inactivity preview unavailable: '+e.message})]);}
}
