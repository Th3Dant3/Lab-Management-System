"use strict";
/* PPC.js: one file, two jobs. (1) Opened from the LMS at github.io, PPC.html is your launcher: it checks the LMS session and opens
   the secure app. (2) Loaded by Google's tiny shell inside the secure app, it is the whole dashboard. Everything about how the
   page looks and behaves lives here in GitHub. The server trusts nothing on this page: every action is re-checked against PPC_USERS and
   your role. Every value that comes from the sheet is inserted with textContent, never as HTML. */
const APP_NAME = "PPC Document Control · V8.1.0";          // the name shown everywhere on this page. Change this one line to rename it.
const LMS_URL = "https://th3dant3.github.io/Lab-Management-System/index.html";
const PPC_SECURE_URL = "https://script.google.com/a/macros/zennioptical.com/s/AKfycbybKUJ9OP708EbnplRJVrGPy9aenOEz07ZOWUEPJ8PrVCQprd6X2dFTffOxxpkXsqIiFg/exec";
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
function setGate(msg, err) { const g = $('#gateStatus'); g.textContent = msg; g.classList.toggle('err', !!err); $('#retry').hidden = !err; }
function api(action, args) {
  return new Promise((resolve, reject) => {
    if (!(window.google && google.script && google.script.run)) return reject(new ApiError('NOT_HOSTED', 'Open this page from the PPC button in the LMS.'));
    google.script.run
      .withSuccessHandler(r => { if (r && r.ok) resolve(r.data); else { const er = (r && r.error) || {}; reject(new ApiError(er.code || 'SERVER', er.message || 'Unexpected reply from the server.')); } })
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
  $('#gate').hidden = false; $('#shellStaff').hidden = true; $('#shellReq').hidden = true;
}
async function loadApp() {
  setGate('Loading your PPC requests...');
  try { D = await api('bootstrap'); if(D.version!=='8.1.0')throw new ApiError('VERSION','PPC frontend and backend versions differ. Ask the administrator to complete the V8.1.0 deployment.'); } catch (e) { gateError(e); return; }
  showApp();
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
const VIEWS = [['overview', 'Dashboard'], ['guide', 'Quick start guide'], ['published', 'Published documents'], ['missing', 'Missing PPC, need update'], ['tests', 'PPC Testing — SOP-06-02'], ['routing', 'Completed PPC\'s Ready for Signatures'], ['updates', 'Update requests'], ['years', 'Year records']];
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
  const cfg = D.config, role = D.user.role, isAdmin = !!D.can.allStatuses;
  const title = ({ ADMIN: 'administrator', DIRECTOR: 'director', MANAGER: 'manager', SPECIALIST: 'document specialist', SUPERVISOR: 'supervisor', REQUESTOR: 'requester' })[role] || role.toLowerCase();
  const sec = (heading, kids) => h('section', null, [h('h2', { text: heading })].concat(kids.filter(Boolean)));
  const dl = (pairs) => h('dl', { class: 'kv' }, pairs.filter(Boolean).flatMap(p => [h('dt', { text: p[0] }), h('dd', null, p[1])]));
  const steps = (items) => h('ol', { class: 'steps4' }, items.filter(Boolean).map(t => h('li', null, t)));
  const out = [h('h1', { text: 'Quick start guide' }),
    h('p', { class: 'lead' }, ['Prepared for ', h('strong', { text: D.user.name }), ', ' + title + '. It covers the parts of the system your account is able to use.',
      D.writes ? '' : ' The page is currently read-only, so changes cannot be saved.'])];

  /* Sending a request: everyone who is allowed to create one. */
  if (D.can.request) out.push(sec('Submitting a request', [
    steps(['Select New PPC request. Choose the requesting department and the work instruction number, if the document already exists.',
      'Complete the SOP-06-01 proposal form. The initiator, change title, description, justification and contact email are required.',
      'Attach any photographs at the foot of the form. They are uploaded when the request is submitted.',
      'Review the summary and submit. A PPC number is issued at that point and the request is recorded as Not started.']),
    h('p', { class: 'mut', text: 'A request without a work instruction number is held in Missing PPC, need update until document control assigns one. The system does not generate work instruction numbers, as these come from GLG.' })]));

  /* The five steps: anyone who can edit needs this. */
  if (D.can.edit) out.push(sec('The five stages of a PPC', [
    h('p', { class: 'hint', text: 'A PPC occupies one stage at any time. It is recorded as Not started on submission and concludes at Published.' }),
    h('ol', { class: 'steps' }, STATUS_COLS.map((c, i) => h('li', null, [h('span', { class: 'sn', text: String(i + 1) }), h('span', { text: c.title })]))),
    dl([['Advancing a PPC', 'Select Edit on the record, then use the button at the head of the panel. It advances the PPC by one stage and saves any other changes made in the panel at the same time.'],
      ['Reversing a stage', 'The Back button returns the PPC to the previous stage, for corrections.'],
      ['Your authority', isAdmin ? 'As an administrator you may set any of the five stages.' : 'You may set Not started and In progress. Ready for signature, Completed and Published are reserved for administrators.'],
      ['Recorded automatically', 'Reaching In progress starts the age clock. Reaching Completed or Published records that date if one is not already held.']])]));
  else out.push(sec('How work progresses', [
    h('p', { class: 'hint', text: 'Document control moves each PPC through five stages. Your account has view access, so the board shows progress but cannot change it.' }),
    h('ol', { class: 'steps' }, STATUS_COLS.map((c, i) => h('li', null, [h('span', { class: 'sn', text: String(i + 1) }), h('span', { text: c.title })])))]));

  /* Reading the board: everyone. */
  out.push(sec('Reading the board', [
    h('p', { class: 'hint', text: 'The age clock runs only while a PPC is In progress and is counted from the date it reached that stage.' }),
    h('ul', { class: 'clocklegend' }, [['green', '0 to 15 days'], ['yellow', '16 to 29 days'], ['overdue', '30 days or more, shown as Overdue']].map(p => h('li', null, [h('span', { class: 'sw ' + p[0] }), p[1]]))),
    h('p', { class: 'mut', text: 'The In progress column opens closed, showing only the count in each of those three ranges. Select its heading to show the documents. Once open, it lists them from green through to overdue. Selecting any column heading, or a range heading, closes it and gives the remaining columns more width.' })]));

  /* Recording a test: only those who may. */
  if (D.can.test) out.push(sec('Recording a test', [
    steps(['Select New PPC test at the top of the page, or Create a PPC test against a PPC listed on Active PPC test and reminders.',
      'Choose the PPC, then set the test dates and the person responsible.',
      'Complete the SOP-06-02 form and attach any photographs at the foot of it.',
      'Review and submit. The test is linked to the PPC and its end date is recorded.']),
    dl([['Minimum duration', cfg.minTestDays + ' calendar days. This is enforced by the form and again by the server.'],
      ['Reminders', 'Issued from ' + cfg.reminderLeadDays + ' days before the test end date and repeated every ' + cfg.reminderCooldownDays + ' days once it has passed.'],
      ['Current email setting', cfg.emailMode === 'LIVE' ? 'Live. Reminders and notifications are sent and recorded.' : 'Dry run. Reminders are recorded but not sent.']])]));

  /* Images: anyone who can attach. */
  if (D.can.attach) out.push(sec('Attaching photographs', [
    steps([D.can.request ? 'On a new request' + (D.can.test ? ' or test' : '') + ', use the Images panel at the foot of the form. Files are uploaded when the record is submitted.' : null,
      D.can.edit ? 'On an existing record, select Edit and scroll to Images.' : 'Images already held against a PPC are shown when document control opens the record. Your account cannot add to an existing PPC.',
      'Select a file, or use the paste area and press Ctrl+V to insert a screenshot from the clipboard.',
      'Select View to open an image at full size' + (D.can.edit ? ', or Delete to remove it.' : '. Images you added yourself can be deleted.')]),
    h('p', { class: 'mut', text: 'Accepted formats are PNG, JPEG, GIF and WebP, up to 4 MB per file and 20 per record. SVG files are not accepted. Images are visible only to those permitted to see the PPC.' })]));

  /* The pages: describe only what this role will actually use. */
  const pages = [['Dashboard', 'The stage board, with items requiring attention listed beneath it.'],
    ['Quick start guide', 'This page.'],
    ['Published documents', 'Completed documents grouped by department, with a search facility and a CSV export.'],
    ['Missing PPC, need update', 'Open requests received before PPC numbering began.' + (D.can.edit ? ' These can be edited; number assignment is not yet available.' : ' View only for your account.')],
    ['Active PPC test and reminders', 'PPCs at the Testing stage and the tests recorded against them.' + (D.can.test ? ' Each test holds its own images.' : ' View only for your account.')],
    ['Completed PPC\'s Ready for Signatures', 'PPCs waiting for management signatures, then PPCs marked Completed with a preview of the notification a requester would receive.' + (D.can.edit ? ' Sending is not yet available.' : ' View only for your account.')],
    ['Update requests', 'Not yet available.'],
    ['Year records', 'Requests grouped by year of submission, with a printable record and a CSV export.']];
  out.push(sec('The pages in the menu', [dl(pages)]));

  /* Administrator-only settings. */
  if (isAdmin) out.push(sec('Administrator settings', [
    dl([['Saving from this page', D.writes ? 'Enabled. Set the script property PPC_API_WRITES to OFF to suspend it.' : 'Suspended. Set the script property PPC_API_WRITES to ON to enable saving.'],
      ['Email', 'Controlled by EMAIL_MODE in the PPC_CONFIG tab. It is currently ' + (cfg.emailMode === 'LIVE' ? 'LIVE.' : 'DRY_RUN, so nothing is sent.')],
      ['Roles', 'Held in the PPC_USERS tab. A requester sees only their own requests and never the internal notes.'],
      ['Suspending the page', 'Set PPC_API_ENABLED to OFF to close the page to all users.']])]));
  return h('div', { class: 'view guide', id: 'v-guide', hidden: true }, out);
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
const BUILDERS = { overview: vOverview, guide: vGuide, published: vPublished, missing: vMissing, tests: v810TestingView, routing: vRouting, updates: vUpdates, years: vYears };
function rebuild(id) { const old = $('#v-' + id); const fresh = BUILDERS[id](); old.replaceWith(fresh); fresh.hidden = currentView !== id; }
function show(id) {
  if (!BUILDERS[id]) id = 'overview'; currentView = id;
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
  banner($('#banner')); $('#views').replaceChildren(...Object.keys(BUILDERS).map(id => BUILDERS[id]()));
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
  setKids($('#rtop'), [D.can.request ? btn('New PPC request', { open: 'request', primary: true }) : null]);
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
function renderCurrent() { if (!D) return; if (D.view === 'staff') renderStaff(); else renderRequester(); const top=$(D.view==='staff'?'#topbar':'#rtop'); if(D.can.review)top.append(btn('PPC Review',{primary:true,onclick:()=>openV8Queue()}));if(D.can.supervisorApproval)top.append(btn('Counterpart Supervisor Approvals',{primary:true,onclick:()=>openV8Queue()})); v810Topbar(); }
function showApp() {
  if (!WZ.request) initWizards();
  $('#gate').hidden = true; $('#shellStaff').hidden = D.view !== 'staff'; $('#shellReq').hidden = D.view !== 'requester';
  document.title = APP_NAME + ', Zenni USA'; renderCurrent();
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
    if (n < 1 || n > 3) return;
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
  const close = () => { ov.hidden = true; if (opener && opener.focus) opener.focus(); };
  $$('[data-close]', wz).forEach(b => b.addEventListener('click', close));
  $('[data-print]', wz).addEventListener('click', () => { set(2, true); document.body.classList.add('printing-wz'); window.print(); });
  ov.addEventListener('click', e => { if (e.target === ov) close(); });
  document.addEventListener('keydown', e => { if (e.key === 'Escape' && !ov.hidden) close(); });
  ['input', 'change'].forEach(t => ov.addEventListener(t, () => { if (!/^Step \d of 3$/.test(label.textContent)) label.textContent = 'Step ' + step + ' of 3'; }));
  $$('form', ov).forEach(f => f.addEventListener('submit', e => e.preventDefault()));
  return { open(btn, pre) { if (ov.id==='rqOverlay' && pre && typeof pre==='object' && pre.number) { openV805Document(pre, refresh, true); return; } opener = btn || null; ov.hidden = false; if (o.reset) o.reset(pre); set(1, true); const f = ov.querySelector('select,input'); if (f) f.focus(); } };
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
  let revisionDraft=null;
  WZ.request = wizard(rq, {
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
      const out = $('#rqDone'), nx = $('.wz-nav [data-next]', rq); out.hidden = false; if(revisionDraft&&revisionDraft.number){out.textContent='This PPC already has a number. Open its complete document to save a revision.';return;} out.textContent = 'Saving...'; nx.disabled = true;
      try {
        const r = await api('submitRequest', { testReferences: $$('#v810Refs input:checked').map(x=>x.value), areas: $$('#v8Areas input:checked').map(x=>x.value), revisionId:revisionDraft?revisionDraft.id:'', expectedRevision:revisionDraft?revisionDraft.revision:null, ppcAction: 'NEW', reference: act.value === 'REF' ? ex.value : '', department: dept.value, wiNumbers: wi.value.trim(), assignment: meth.value, manualPpc: man.value.trim(), requestor: val('#rqInit').trim(), email: val('#rqEmail').trim(), title: val('#rqChTitle').trim(), description: val('#rqDesc'), justification: val('#rqJust'), formPriority: ($('input[name=prio]:checked', rq) || {}).value || 'Low', requestDate: val('#rqDate'), dueDate: val('#rqDue'), manager: val('#rqMgr'), poc: val('#rqPoc'), changeType: val('#rqType'), effort: val('#rqEffort'), impactQuality: val('#rqImpQ'), impactCost: val('#rqImpC'), impactSchedule: val('#rqImpS'), impactResources: val('#rqImpR'), impactOther: val('#rqImpO') });
        out.textContent = 'Submitted: ' + r.id + '. Visible in Not Started. '+'Awaiting counterpart supervisor approval or coverage review.';
        await refresh();
      } catch (e) { out.textContent = e.code === 'WRITES_OFF' ? 'Saving from this page is switched off for now. Nothing was saved.' : e.message; nx.disabled = false; }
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
  $$('[data-appname]').forEach(el => { el.textContent = APP_NAME; });
  const problem = lmsProblem(), who = lmsWho();
  const line = (state, text) => h('div', { class: 'chk ' + state }, [h('span', { class: 'mk', 'aria-hidden': 'true', text: state === 'ok' ? '\u2713' : '\u00d7' }), h('span', { text: text })]);
  $('#accessLegend').textContent = problem ? 'Access denied' : 'Access granted';
  setKids($('#checks'), [problem ? line('bad', problem) : line('ok', who ? 'Welcome, ' + who + '.' : 'Welcome.')]);
  $('#statusbar').textContent = problem ? 'Access denied' : 'Access granted';
  if (problem) return;
  open.disabled = false;
  open.addEventListener('click', () => { if (open.disabled) return; if (EMBED) showEmbed(); else window.location.assign(PPC_SECURE_URL); });
}

const GOOGLE_ORIGIN = /^https:\/\/([a-z0-9-]+\.)*(google\.com|googleusercontent\.com)$/;
function showEmbed() {
  $('#launcher').hidden = true;
  const hint = h('span', { class: 'embedhint', text: 'Loading the secure PPC application...' });
  const frame = h('iframe', { id: 'ppcFrame', title: APP_NAME, src: PPC_SECURE_URL, referrerpolicy: 'no-referrer' });
  const bar = h('div', { class: 'embedbar' }, [h('b', { text: APP_NAME }), hint, h('span', { class: 'grow' }), h('a', { href: PPC_SECURE_URL, target: '_blank', rel: 'noopener' }, 'Open in a new tab'), h('a', { href: 'index.html' }, 'Return to the LMS')]);
  document.body.append(h('div', { id: 'embedWrap', class: 'embedwrap' }, [bar, frame]));
  const timer = setTimeout(() => { hint.textContent = 'This is taking a while. If nothing appears, your browser may be blocking Google sign-in inside this page. Use "Open in a new tab".'; hint.classList.add('warn'); }, EMBED_TIMEOUT_MS);
  window.addEventListener('message', e => { if (GOOGLE_ORIGIN.test(e.origin) && e.data && e.data.ppc === 'ready') { clearTimeout(timer); hint.textContent = ''; } });
}
/* The secure app can be framed by Google (its own wrapper) and by your LMS site, and by nobody else. If any other site frames it, it refuses to draw anything. */
function framedByStranger() {
  try { const ao = window.location.ancestorOrigins; if (!ao) return false; for (let i = 0; i < ao.length; i++) { if (ao[i] !== PARENT_ORIGIN && !GOOGLE_ORIGIN.test(ao[i])) return true; } return false; } catch (e) { return false; }
}

/* ---------- start ---------- */
async function boot() {
  if (!(window.google && google.script && google.script.run)) { launcherMode(); return; }   // not inside Google's secure app: act as the launcher
  if (framedByStranger()) { document.body.textContent = 'This page can only be shown inside the Zenni LMS.'; return; }
  const bootNote = document.getElementById('boot'); if (bootNote) bootNote.remove();
  try {
    const res = await fetch(ASSET_BASE + ASSET_NAME + '.html?v=8100', { credentials: 'omit' });
    if (!res.ok) throw new Error('HTTP ' + res.status);
    const tpl = new DOMParser().parseFromString(await res.text(), 'text/html').querySelector('template#app-layout');
    if (!tpl || tpl.dataset.ppcVersion!=='8.1.0') throw new Error('layout version mismatch');
    document.body.insertAdjacentHTML('beforeend', tpl.innerHTML);     // our own file from our own repo
  } catch (e) { document.body.textContent = 'The page could not load its layout (' + ASSET_NAME + '.html). Check that PPC.html, PPC.css and PPC.js on GitHub are all the new versions.'; return; }
  $$('a[data-lms]').forEach(a => { a.href = LMS_URL; a.target = '_top'; });
  $('#retry').addEventListener('click', loadApp);
  await loadApp();
  try { window.top.postMessage({ ppc: 'ready' }, '*'); } catch (e) { /* nothing to tell */ }   // carries no data; the launcher only listens to Google origins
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
let T810=null, TF810='', TS810='All';
const ST810=['Not Started','In Progress','Awaiting Review','Approved','Terminated'];
const STATE810={REVIEW_ASSIGNMENT:'Awaiting manager assignment',AWAITING_SIGNATURE:'Awaiting initial signatures',AUTHORIZED:'Authorized — ready to start',CORRECTION:'Returned for correction',IN_PROGRESS:'Testing in progress',RESULTS_REVIEW:'Awaiting final manager assignment',AWAITING_FINAL_SIGNATURE:'Awaiting final signatures',APPROVED:'Approved',TERMINATED:'Terminated',LEGACY:'Legacy / Unverified'};
function v810Modal(title){const ov=h('div',{class:'wz-overlay editov v810overlay',role:'dialog','aria-modal':'true','aria-label':title}),body=h('div',{class:'v810body'}),msg=h('p',{class:'editmsg',role:'status'}),panel=h('div',{class:'editbox v810panel'},[h('div',{class:'v8head'},[h('h2',{text:title}),btn('Close',{onclick:()=>ov.remove()})]),msg,body]);ov.append(panel);document.body.append(ov);return {ov,body,msg};}
function v810Error(m,e){m.msg.textContent=e.message||String(e);m.msg.classList.add('err');}
function v810Field(label,value='',type='text',required=false){const e=h(type==='textarea'?'textarea':'input',{type:type==='textarea'?null:type,required,rows:type==='textarea'?3:null});e.value=value==null?'':value;return {e,node:h('label',{class:'v810field'},[label,e])};}
function v810Select(label,opts,value){const e=h('select',null,opts.map(([v,t])=>h('option',{value:v,text:t})));if(value!=null)e.value=value;return {e,node:h('label',{class:'v810field'},[label,e])};}
function v810FillRefs(box){box.replaceChildren(h('legend',{text:'Optional previous testing references'}));const refs=D.testReferences||[];if(!refs.length)box.append(h('p',{class:'mut',text:'No approved or terminated tests available.'}));else refs.forEach(t=>box.append(h('label',{class:'v810check'},[h('input',{type:'checkbox',value:t.id}),h('span',{text:t.title+' · '+t.state+' · '+t.id})])));}
function v810Coverage(d,users,run){const note=v810Field('Coverage review reason','','textarea',true),fields=[];const box=h('details',{class:'v809assign'},[h('summary',{text:'Resolve supervisor coverage / requeue'}),h('p',{class:'mut',text:'Requeue resets approvals. Select substitutes only for missing slots; the server validates independence.'})]);d.slots.filter(s=>!s.email).forEach(s=>{const f=v810Select(s.department+' '+s.shift,[['','Use automatic coverage'],...users.filter(u=>[s.shift,'BOTH'].includes(u.shift)).map(u=>[u.email,u.name+' · '+u.shift])]);fields.push({s,f});box.append(f.node);});box.append(note.node,btn('Requeue supervisor approvals',{onclick:()=>run('ppcRequeue',{id:d.id,revision:d.revision,note:note.e.value,substitutes:fields.filter(x=>x.f.e.value).map(x=>({department:x.s.department,shift:x.s.shift,email:x.f.e.value}))})}));return box;}
function v810TestingView(){return h('section',{class:'view',id:'v-tests'},[h('h1',{text:'PPC Testing Dashboard'}),h('p',{class:'lead',text:'Proposal of Process Change Testing — SOP-06-02'}),h('div',{id:'v810TestRoot'},h('p',{text:'Open this workspace to load tests.'}))]);}
async function v810LoadTests(){const root=$('#v810TestRoot');if(!root)return;root.textContent='Loading testing workspace…';try{T810=await api('testDashboard');if(!root.isConnected)return;v810DrawTests(root);}catch(e){root.textContent=e.message;}}
function v810DrawTests(root){const t=T810;if(!t)return;const search=h('input',{type:'search',placeholder:'Search Test ID, PPC, WI, department or title','aria-label':'Search tests'});search.value=TF810;const list=h('div',{class:'v810cards'});const draw=()=>{TF810=search.value;const q=TF810.toLowerCase();const rows=[...t.tests,...t.legacy].filter(x=>(TS810==='All'||(TS810==='My signatures'?x.awaitingMySignature:TS810==='Review queue'?['REVIEW_ASSIGNMENT','RESULTS_REVIEW'].includes(x.state):x.status===TS810))&&[x.id,x.ppc,x.wi,x.title,x.department,x.owner].join(' ').toLowerCase().includes(q));list.replaceChildren(...rows.map(x=>h('article',{class:'v810card'},[h('span',{class:'chip',text:x.status}),h('h3',{text:x.title||x.reason}),h('p',{class:'mut',text:x.department+' · '+(x.ppc||'Standalone')+' · '+(x.wi||'No WI')}),h('p',{text:STATE810[x.state]||x.state}),h('p',{class:'mut',text:'Owner: '+x.owner+' · '+x.start+' → '+x.end}),x.initial?h('p',{text:'Authorization '+x.initial.approved+'/'+x.initial.required+' · Final '+x.final.approved+'/'+x.final.required}):null,h('small',{text:x.id}),btn('Open SOP-06-02',{primary:true,onclick:()=>v810OpenTest(x.id)})])));if(!rows.length)list.append(h('p',{class:'mut',text:'No matching tests.'}));};search.addEventListener('input',draw);const filter=v810Select('Filter',[['All','All tests'],...ST810.map(s=>[s,s]),['Legacy / Unverified','Legacy / Unverified'],...(t.can.review?[['Review queue','Test review queue']]:[]),...(t.can.sign?[['My signatures','My signatures']]:[])],TS810);filter.e.onchange=()=>{TS810=filter.e.value;draw();};root.replaceChildren(h('div',{class:'actions'},[btn('PPC Dashboard',{onclick:()=>show('overview')}),btn('New PPC Test',{primary:true,disabled:!t.writes,onclick:()=>v810NewTest()}),btn('Refresh',{onclick:v810LoadTests})]),h('div',{class:'v810stats'},ST810.map(s=>h('button',{class:'v810stat',type:'button',onclick:()=>{TS810=s;filter.e.value=s;draw();}},[h('b',{text:String(t.counts[s]||0)}),h('span',{text:s})]))),h('div',{class:'v810filters'},[search,filter.node]),list);draw();}
function v810Catalog(t){return [['','Standalone — no PPC reference'],...t.ppcs.filter(x=>!x.ambiguous&&!x.invalidDepartment).map(x=>[x.number,x.number+' · '+x.title+' · '+x.status])];}
function v810PlanForm(m,t,plan,locked=false){const p=plan||{},fields={},add=(k,l,type='text',req=false)=>{const f=v810Field(l,p[k],type,req);fields[k]=f.e;m.body.append(f.node);};const ref=v810Select('PPC reference',v810Catalog(t),p.ppc||'');const dept=v810Select('Department',[['','Choose department'],...D.departments.map(d=>[d.code,d.label])],p.department||'');fields.ppc=ref.e;fields.department=dept.e;m.body.append(ref.node,dept.node);add('wi','WI number(s)');add('title','Testing title','text',true);add('reason','Test reason','textarea',true);add('poc','Main POC for Test','text',true);add('start','Test start','date',true);add('end','Test end','date',true);const tn=v810Select('Test number',[1,2,3,4,5].map(n=>[String(n),String(n)]),String(p.testNumber||1));fields.testNumber=tn.e;m.body.append(tn.node,h('h3',{text:'Test Parameters & Results'}));add('defineTest','Define the Test','textarea',true);add('variants','Test Variants (Variant Date/Description)','textarea');add('timeline','Test Timeline (Hours/Dates)','textarea');add('resources','Test Resources Needed','textarea');add('expected','Expected measurable test results','textarea',true);if(!p.poc)fields.poc.value=D.user.name;const fill=()=>{const x=t.ppcs.find(y=>y.number===ref.e.value);dept.e.disabled=!!x||locked;fields.wi.readOnly=!!x;if(x){dept.e.value=x.department;fields.wi.value=x.wi||'';fields.title.value=x.title||'';fields.reason.value=x.description||'';fields.poc.value=x.poc||D.user.name;}};ref.e.onchange=fill;if(locked){ref.e.disabled=true;dept.e.disabled=true;fields.wi.readOnly=!!p.ppc;}else fill();m.body.append(h('p',{class:'mut',text:'Minimum planned duration: '+t.config.minTestDays+' calendar days.'}));return ()=>Object.fromEntries(Object.entries(fields).map(([k,e])=>[k,e.value]));}
async function v810NewTest(ppc){const m=v810Modal('New PPC Test — SOP-06-02');try{const t=await api('testDashboard');const values=v810PlanForm(m,t,{ppc:ppc||''});const save=btn('Submit test for management authorization',{primary:true,disabled:!t.writes,onclick:async()=>{save.disabled=true;try{const r=await api('testCreate',values());m.ov.remove();show('tests');await v810OpenTest(r.id||r.testId);}catch(e){v810Error(m,e);save.disabled=false;}}});m.body.append(save);}catch(e){v810Error(m,e);}}
function v810DataTable(obj){return h('dl',{class:'v810dl'},Object.entries(obj||{}).flatMap(([k,v])=>[h('dt',{text:k}),h('dd',{text:v==null?'—':typeof v==='object'?JSON.stringify(v):String(v)})]));}
async function v810Linked(ppc){const m=v810Modal('Related PPC Tests');try{const r=await api('linkedTests',{ppc});m.body.append(...[...r.tests,...r.legacy].map(t=>btn(t.title+' · '+t.status,{onclick:()=>v810OpenTest(t.id)})));if(!r.tests.length&&!r.legacy.length)m.body.append(h('p',{text:'No linked tests.'}));}catch(e){v810Error(m,e);}}
async function v810OpenTest(id,historyVersion){const m=v810Modal('SOP-06-02 — Proposal of Process Change Testing');try{const a=await api('testGet',{testId:id,...(historyVersion?{historyVersion}:{})});if(a.legacy){m.body.append(h('p',{class:'warnbox',text:a.notice}),v810DataTable(a.record),v810DataTable(a.details));return;}const d=a.document,s=a.summary,c=a.capabilities||{},t=await api('testDashboard'),base={testId:id,version:s.version};let busy=false;const run=async(action,args)=>{if(busy)return;busy=true;const controls=$$('button,input,select,textarea',m.body),prior=controls.map(e=>e.disabled);controls.forEach(e=>e.disabled=true);m.msg.textContent='Saving…';m.msg.classList.remove('err');try{const saved=await api(action,{...base,...args});m.ov.remove();if(saved.projectionWarning){const w=v810Modal('Saved with a warning');w.body.append(h('p',{text:saved.projectionWarning}));}if(currentView==='tests')await v810LoadTests();await v810OpenTest(id);}catch(e){v810Error(m,e);controls.forEach((e,i)=>e.disabled=prior[i]);}finally{busy=false;}};const allowed=k=>t.writes&&!a.historical&&c[k];const section=(title,kids)=>h('section',{class:'v810section'},[h('h3',{text:title}),...kids]);m.body.append(h('h2',{text:s.title}),h('p',{class:'mut',text:s.id+' · Revision '+s.version+' · '+(STATE810[s.state]||s.state)}),...(a.historical?[h('p',{class:'warnbox',text:'Historical version — read only'})]:[]),section('Test Details',[v810DataTable({'PPC No.':d.plan.ppc||'Standalone','Department':d.plan.department,'WI':d.plan.wi,'Initiator':d.ownerName,'Test Reason':d.plan.reason,'Main POC for Test':d.plan.poc,'Test Timeline (Dates)':d.plan.start+' → '+d.plan.end})]));
function phasePanel(phase,v){const title=phase==='INITIAL'?'Applicable Management Signatures — Initial Authorization':'Final Management Approval';const box=section(title,[]);if(!v)box.append(h('p',{class:'mut',text:'Managers not assigned yet.'}));else{box.append(h('p',{text:v.approved+' / '+v.required+' required signatures · '+v.assigned+' assigned'}),...v.managers.map(x=>h('div',{class:'v810signature'},[h('b',{text:x.name}),h('span',{text:x.role+' · '+x.decision}),x.signature?h('small',{text:x.signature.email+' · '+x.signature.at+' · '+x.signature.meaning+' · '+(x.signature.comment||'')}):null])),h('details',null,[h('summary',{text:'Document fingerprint'}),h('p',{class:'v810hash',text:v.documentHash})]));if(t.writes&&!a.historical&&v.canSign){const consent=h('input',{type:'checkbox'}),comment=v810Field('Decision comment (required when rejecting)','','textarea');const approve=btn('Approve & electronically sign',{primary:true,disabled:true,onclick:()=>run('testSign',{phase,decision:'APPROVED',consent:consent.checked,documentHash:v.documentHash,comment:comment.e.value})}),reject=btn(phase==='INITIAL'?'Reject & return for correction':'Reject & terminate test',{disabled:true,onclick:()=>run('testSign',{phase,decision:'REJECTED',consent:consent.checked,documentHash:v.documentHash,comment:comment.e.value})});consent.onchange=()=>{approve.disabled=!consent.checked;reject.disabled=!consent.checked;};box.append(h('label',{class:'v810check'},[consent,h('span',{text:'I reviewed this document and explicitly authorize my electronic signature for this '+(phase==='INITIAL'?'testing authorization':'final results decision')+'. Signed as '+D.user.name+' ('+D.user.email+').'})]),comment.node,h('div',{class:'actions'},[approve,reject]));}}
if(allowed(phase==='INITIAL'?'assignInitial':'assignFinal')){const candidates=t.managers.filter(x=>x.email!==s.ownerEmail),selected=new Set(v?v.managers.map(x=>x.email):[]),note=v810Field('Assignment reason',v?v.assignmentReason:'','textarea',true),count=v810Select('Required signatures',Array.from({length:Math.min(20,candidates.length)},(_,i)=>[String(i+1),String(i+1)]),String(v?v.required:1)),list=h('div',{class:'v809choices'}),status=h('p',{role:'status'});const send=btn('Assign & send for signature',{primary:true,onclick:()=>run('testAssign',{phase,count:Number(count.e.value),emails:[...selected],note:note.e.value})});const update=()=>{status.textContent=selected.size+' selected · '+count.e.value+' required';send.disabled=!note.e.value.trim()||Number(count.e.value)<1||selected.size<Number(count.e.value)||selected.size>20;};for(const x of candidates){const cb=h('input',{type:'checkbox',value:x.email});cb.checked=selected.has(x.email);cb.onchange=()=>{cb.checked?selected.add(x.email):selected.delete(x.email);update();};list.append(h('label',{class:'v809choice'},[cb,h('span',null,[h('b',{text:x.name}),h('small',{text:x.role+' · '+x.department}),h('small',{text:x.email})])]));}count.e.onchange=update;note.e.oninput=update;update();box.append(h('details',{open:!v},[h('summary',{text:v?'Reassign managers (resets signatures)':'Assign managers'}),count.node,list,note.node,status,send]));}return box;}
m.body.append(phasePanel('INITIAL',a.initial),section('Test Parameters & Results',[v810DataTable({'Test Number':d.plan.testNumber,'Define the Test':d.plan.defineTest,'Test Variants':d.plan.variants,'Test Timeline (Hours/Dates)':d.plan.timeline,'Test Resources Needed':d.plan.resources,'Expected measurable results':d.plan.expected})]));
if(allowed('editPlan'))m.body.append(btn('Revise testing proposal',{onclick:()=>{const edit=v810Modal('Revise SOP-06-02 proposal');const values=v810PlanForm(edit,t,d.plan,true),note=v810Field('Revision reason — changes reset authorization and results','','textarea',true);edit.body.append(note.node,btn('Save revision & restart approval',{primary:true,onclick:async()=>{const changes=values();delete changes.ppc;delete changes.department;edit.ov.remove();await run('testRevise',{changes,note:note.e.value});}}));}}));if(allowed('start'))m.body.append(btn('Start authorized testing',{primary:true,onclick:()=>run('testStart',{})}));
const res=d.results||{};const results=section('Page 2 — Test Results',[]);if(allowed('editResults')){const actual=v810Field('Actual results',res.actual,'textarea'),evidence=v810Field('Evidence HTTPS link',res.evidence,'url'),comments=v810Field('Comments',res.comments,'textarea'),yn=[['','Select'],['true','Yes'],['false','No']],imp=v810Select('Impacts Revised?',yn,res.impactsRevised==null?'':String(res.impactsRevised)),success=v810Select('Test Successful?',yn,res.successful==null?'':String(res.successful));const bool=x=>x===''?null:x==='true',payload=submit=>({actual:actual.e.value,evidence:evidence.e.value,comments:comments.e.value,impactsRevised:bool(imp.e.value),successful:bool(success.e.value),submit});results.append(actual.node,evidence.node,imp.node,success.node,comments.node,h('p',{class:'mut',text:'Saving results changes the results revision and resets any final signatures. Save text before adding evidence.'}),h('div',{class:'actions'},[btn('Save results',{onclick:()=>run('testSaveResults',payload(false))}),btn('Submit results for final review',{primary:true,onclick:()=>run('testSaveResults',payload(true))})]));}else results.append(v810DataTable({'Actual results':res.actual,'Evidence link':res.evidence,'Impacts Revised?':res.impactsRevised,'Test Successful?':res.successful,'Comments':res.comments}));
for(const img of res.attachments||[]){const row=h('div',{class:'v810signature'},[h('b',{text:img.name}),h('small',{text:img.caption||''})]);row.append(btn('View evidence',{onclick:async()=>{try{const r=await api('testEvidenceRead',{testId:id,id:img.id,historyVersion:s.version});const v=v810Modal(img.name);v.body.append(h('img',{src:r.dataUrl,alt:img.caption||img.name,class:'v810image'}));}catch(e){v810Error(m,e);}}}));if(allowed('attachEvidence'))row.append(btn('Remove from current revision',{onclick:()=>run('testEvidenceRemove',{id:img.id})}));results.append(row);}if(allowed('attachEvidence')){const file=h('input',{type:'file',accept:'image/png,image/jpeg,image/gif,image/webp'}),cap=v810Field('Evidence caption');results.append(file,cap.node,btn('Upload evidence image',{onclick:async()=>{try{const f=file.files[0];if(!f||f.size>4*1024*1024)throw Error('Select an image up to 4 MB.');await run('testEvidenceUpload',{name:f.name,caption:cap.e.value,data:await fileToBase64(f)});}catch(e){v810Error(m,e);}}}));}m.body.append(results,phasePanel('FINAL',a.final));
if(allowed('returnForCorrection')){const n=v810Field('Return reason','','textarea',true);m.body.append(section('Document Control correction',[n.node,btn('Return for correction',{onclick:()=>run('testReturn',{note:n.e.value})})]));}if(allowed('linkReference')){const p=v810Select('Reference PPC',v810Catalog(t)),n=v810Field('Reference reason','','textarea',true);m.body.append(section('Link finalized test to PPC',[p.node,n.node,btn('Link reference',{onclick:()=>run('testLink',{ppc:p.e.value,note:n.e.value})})]));}m.body.append(section('Related PPCs',[...((d.relatedPpcs||[]).concat(a.referencedBy||[])).map(x=>h('p',{text:x.ppc+' · '+(x.reason||x.source||'Linked')}))]),h('details',null,[h('summary',{text:'Revision & signature audit history ('+a.history.length+')'}),...a.history.map(x=>h('div',{class:'v810signature'},[h('span',{text:'v'+x.version+' · '+x.action+' · '+x.actor+' · '+x.at}),btn('View revision',{onclick:()=>v810OpenTest(id,x.version)})]))]),btn('Print current document',{onclick:()=>{const area=$('#printArea');area.replaceChildren(m.body.cloneNode(true));area.querySelectorAll('button,input[type=file]').forEach(x=>x.remove());window.print();}}));}catch(e){v810Error(m,e);}}
function v810Topbar(){if(!D||D.view!=='staff')return;const top=$('#topbar');if(!top)return; if(currentView==='tests'){top.replaceChildren(btn('PPC Dashboard — SOP-06-01',{onclick:()=>{currentView='overview';renderCurrent();}}));}else if(top.textContent==='PPC Dashboard — SOP-06-01'){renderCurrent();}}
boot();
