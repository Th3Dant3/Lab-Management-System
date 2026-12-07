/* =====================================================
   TRUE CURVE — UPGRADED JS v2
   Clean architecture, search, count-up KPIs,
   status badges, stagger animation
===================================================== */

const API = "https://script.google.com/macros/s/AKfycbzuUpwsa2VTGjxeSP3wVV-x2Z4yMkGH_eYS86VpFH0CzC2Ii5S5U2ag-S5d89RZ8oHJ/exec";

/* ─── STATE ─── */

const esc = v => String(v ?? "").replace(/[&<>"']/g, ch => ({"&":"&amp;","<":"&lt;",">":"&gt;",'"':"&quot;","'":"&#39;"}[ch]));
const state = {
  year:    "2026",
  mode:    "production",
  view:    "material",
  query:   "",
  rows:    [],
  loading: false
};

/* ─── STATUS BADGE MAP ─── */
// Keys are always lowercased for case-insensitive matching

const STATUS_MAP = {
  "active":              { cls: "badge-active",    label: "Active"             },
  "shipped":             { cls: "badge-shipped",   label: "Shipped"            },
  "mailroom":            { cls: "badge-shipped",   label: "Mailroom"           },
  "escalated":           { cls: "badge-escalated", label: "Escalated"          },
  "breakage to picking": { cls: "badge-escalated", label: "Breakage to Picking"},
  "test":                { cls: "badge-test",       label: "Test"              },
  "cancel":              { cls: "badge-cancel",    label: "Cancel"             },
};

function statusBadge(raw) {
  if (!raw) return "";
  const key = raw.trim().toLowerCase();
  const map = STATUS_MAP[key] || null;
  if (map) return `<span class="badge ${map.cls}">${map.label}</span>`;
  // fallback: render as-is with a neutral style
  return `<span class="badge badge-cancel">${esc(raw)}</span>`;
}

/* ─── COUNT-UP ANIMATION ─── */

function countUp(el, target, duration = 800) {
  if (document.documentElement.dataset.motion === "Off" || matchMedia("(prefers-reduced-motion: reduce)").matches) { el.textContent=target; return; }
  const token = Symbol(); el._counter=token;
  const start = performance.now();
  const from = parseInt(el.textContent) || 0;
  function step(now) {
    if(el._counter!==token) return;
    const progress = Math.min((now - start) / duration, 1);
    const ease = 1 - Math.pow(1 - progress, 3); // ease-out cubic
    el.textContent = Math.round(from + (target - from) * ease);
    if (progress < 1) requestAnimationFrame(step);
  }
  requestAnimationFrame(step);
}

/* ─── STATUS HELPERS ─── */

// Case-insensitive status check
const is = (row, ...statuses) =>
  statuses.some(s => (row.status || "").trim().toLowerCase() === s.toLowerCase());

const DONE_STATUSES    = ["Shipped", "Mailroom"];
const TEST_STATUSES    = ["Test"];
const CANCEL_STATUSES  = ["Cancel"];
const SKIP_STATUSES    = [...DONE_STATUSES, ...TEST_STATUSES, ...CANCEL_STATUSES];

/* ─── KPI UPDATE ─── */

function updateKPIs() {
  const all = state.rows;
  const kpis = {
    "k-total":     all.length,
    "k-active":    all.filter(r => !is(r, ...SKIP_STATUSES)).length,
    "k-completed": all.filter(r => is(r, ...DONE_STATUSES)).length,
    "k-adjusted":  all.filter(r => r.adjustment && String(r.adjustment).trim().toLowerCase() !== "no adjustment").length,
    "k-escalated": all.filter(r => is(r, "Escalated", "Breakage to Picking")).length,
    "k-test":      all.filter(r => is(r, ...TEST_STATUSES)).length,
    "k-cancel":    all.filter(r => is(r, ...CANCEL_STATUSES)).length,
  };
  Object.entries(kpis).forEach(([id, val]) => {
    const el = document.getElementById(id);
    if (el) countUp(el, val);
  });
}

/* ─── FILTER ROWS ─── */

function getFilteredRows() {
  let rows = [...state.rows];

  // mode filter
  if (state.mode === "production") {
    rows = rows.filter(r => !is(r, ...TEST_STATUSES, ...CANCEL_STATUSES));
  } else if (state.mode === "completed") {
    rows = rows.filter(r => is(r, ...DONE_STATUSES));
  } else if (state.mode === "test") {
    rows = rows.filter(r => is(r, ...TEST_STATUSES, ...CANCEL_STATUSES));
  }

  // search filter
  if (state.query) {
    const q = state.query.toLowerCase();
    rows = rows.filter(r =>
      (r.rx       || "").toLowerCase().includes(q) ||
      (r.sku      || "").toLowerCase().includes(q) ||
      (r.material || "").toLowerCase().includes(q) ||
      (r.status   || "").toLowerCase().includes(q) || [r.adjustment,r.adjustment2,r.adjustment3,r.adjustment4,r.powerNotes,r.secondaryNotes].some(v=>String(v??"").toLowerCase().includes(q))
    );
  }

  return rows;
}

/* ─── ROW HTML ─── */

function rowHTML(r) {
  return `
    <td>${esc(r.rx)}</td>
    <td>${esc(r.sku)}</td>
    <td>${esc(r.tcLms)}</td>
    <td>${esc(r.tcAfter)}</td>
    <td>${esc(r.material)}</td>
    <td>${statusBadge(r.status)}</td>
    <td>${esc(r.dateShipped)}</td>
    <td>${esc(r.breakage)}</td>
    <td class="adjustment">${esc(r.adjustment)}</td><td>${delta(r) === null ? "—" : signed(delta(r))}</td>
  `;
}

/* ─── RENDER FLAT ─── */

function renderFlat(rows, tbody) {
  rows.forEach((r, i) => {
    const tr = document.createElement("tr");
    tr.innerHTML = rowHTML(r);
    tr.tabIndex = 0; tr.addEventListener("click", () => showDetail(r)); tr.addEventListener("keydown", e => { if(e.key === "Enter") showDetail(r); });
    tr.style.animationDelay = `${Math.min(i * 20, 600)}ms`;
    tbody.appendChild(tr);
  });
}

/* ─── RENDER BY MATERIAL ─── */

function renderByMaterial(rows, tbody) {
  // group
  const groups = rows.reduce((acc, r) => {
    const key = r.material || "Unknown";
    if (!acc[key]) acc[key] = [];
    acc[key].push(r);
    return acc;
  }, Object.create(null));

  // sort groups by count desc
  const sorted = Object.entries(groups).sort((a, b) => b[1].length - a[1].length || a[0].localeCompare(b[0]));

  sorted.forEach(([material, items]) => {
    // count escalated in this group
    const escalatedCount = items.filter(r => is(r, "Escalated", "Breakage to Picking")).length;

    const groupRow = document.createElement("tr");
    groupRow.className = "group-row";
    groupRow.dataset.open = "false"; groupRow.tabIndex=0; groupRow.setAttribute("aria-expanded","false"); groupRow.addEventListener("keydown",e=>{if(e.key==="Enter" || e.key===" "){e.preventDefault();groupRow.click();}});
    groupRow.style.animationDelay = "0ms";

    const critBadge = escalatedCount > 0
      ? `<span class="group-crit">${escalatedCount} escalated</span>`
      : "";

    groupRow.innerHTML = `
      <td colspan="10">
        <span class="arrow">▶</span>
        ${esc(material)}
        <span class="group-count">(${items.length})</span>
        ${critBadge}
      </td>
    `;

    tbody.appendChild(groupRow);

    const detailRows = items.map((r, i) => {
      const tr = document.createElement("tr");
      tr.classList.add("detail-row", "hidden");
      tr.innerHTML = rowHTML(r);
    tr.tabIndex = 0; tr.addEventListener("click", () => showDetail(r)); tr.addEventListener("keydown", e => { if(e.key === "Enter") showDetail(r); });
      tr.style.animationDelay = `${i * 18}ms`;
      tbody.appendChild(tr);
      return tr;
    });

    groupRow.addEventListener("click", () => {
      const isOpen = groupRow.dataset.open === "true";
      groupRow.dataset.open = String(!isOpen); groupRow.setAttribute("aria-expanded",String(!isOpen));
      groupRow.querySelector(".arrow").style.transform = isOpen ? "" : "rotate(90deg)";
      detailRows.forEach(tr => {
        tr.classList.toggle("hidden", isOpen);
        if (!isOpen) {
          // re-trigger stagger animation when opening
          tr.style.animation = "none";
          tr.offsetHeight; // reflow
          tr.style.animation = "";
        }
      });
    });
  });
}

/* ─── RENDER ─── */

function render() {
  if(state.loading) return;
  const tbody = document.getElementById("table-body");
  tbody.innerHTML = "";

  const rows = getFilteredRows();

  // row count
  const countEl = document.getElementById("row-count");
  if (countEl) {
    countEl.innerHTML = rows.length > 0
      ? `<span>${rows.length}</span> record${rows.length !== 1 ? "s" : ""}`
      : `<span>0</span> records`;
  }

  if (!rows.length) {
    const tr = document.createElement("tr");
    tr.className = "empty-row";
    tr.innerHTML = `<td colspan="10">No records match the current filters.</td>`;
    tbody.appendChild(tr);
    return;
  }

  if (state.view === "material") {
    renderByMaterial(rows, tbody);
  } else {
    renderFlat(rows, tbody);
  }
}

/* ─── LOAD DATA ─── */

let requestId=0, controller;
const startup=document.getElementById('startup-loader');
const startupText=document.getElementById('startup-text');
const startupActions=document.getElementById('startup-actions');
let startupDone=false;
const startupStarted=performance.now();
function startupStage(text){if(!startupDone)startupText.textContent=text;}
document.getElementById('startup-retry').onclick=()=>{startupActions.hidden=true;loadData();};
async function loadData() {
  const id=++requestId; controller?.abort(); controller=new AbortController();
  state.loading=true; state.loaded=false; state.rows=[]; if(!document.getElementById('report-date').value.startsWith(state.year))setReportDate(); startupStage('Connecting to secure tracker…');
  const tbody=document.getElementById('table-body');
  const status=document.getElementById('load-status');
  status.textContent=`Loading ${state.year}…`;
  for(const name of ['charts','daily-content','material-charts','curve-charts','quality-charts','overview-alerts'])document.getElementById(name).innerHTML='<p class="section-note">Loading selected year…</p>'; 
  document.getElementById('row-count').textContent='';
  tbody.innerHTML='<tr class="loading-row"><td colspan="10">Loading data…</td></tr>';
  document.querySelectorAll('.metric strong').forEach(el=>{el._counter=null;el.textContent='—';});
  try {
    const json=await readViaBridge(state.year,controller.signal);
    if(json.error || !Array.isArray(json.rows)) throw Error(json.error || 'Invalid API response');
    if(id!==requestId) return;
    startupStage('Building dashboard…');
    state.rows=json.rows; state.loading=false; state.loaded=true;
    updateKPIs(); render(); renderCharts();
    status.textContent=`${state.year} · ${state.rows.length} records · Updated ${new Date().toLocaleTimeString()}`;
    if(!startupDone){startupDone=true;startup.hidden=true;console.info('True Curve initial load (ms):',Math.round(performance.now()-startupStarted));setTimeout(()=>{if(!editorNonce)prepareEditor();},250);}
  } catch(err) {
    if(id!==requestId) return;
    state.loading=false; state.loaded=false; if(!startupDone){startupStage('Connection failed: '+err.message);startupActions.hidden=false;} status.textContent='Load failed: '+err.message; for(const name of ['charts','daily-content','material-charts','curve-charts','quality-charts','overview-alerts'])document.getElementById(name).innerHTML='<p class="section-note">Unable to load data. Use Refresh.</p>'; 
    tbody.innerHTML='<tr class="empty-row"><td colspan="10">Unable to load data. Use Refresh to retry.</td></tr>';
  }
}

/* ─── TAB WIRING ─── */

function wireTab(selector, stateKey) {
  document.querySelectorAll(selector).forEach(btn => {
    btn.addEventListener("click", () => {
      document.querySelectorAll(selector).forEach(b => b.classList.remove("active"));
      btn.classList.add("active");
      state[stateKey] = btn.dataset[stateKey];
      if (stateKey === "year") {
        loadData();
      } else {
        render();
      }
    });
  });
}

wireTab(".tabs-year .tab",  "year");
wireTab(".tabs-mode .tab",  "mode");
wireTab(".tabs-view .tab",  "view");

/* ─── SEARCH WIRING ─── */

const searchInput = document.getElementById("search-input");
let searchTimer = null;

if (searchInput) {
  searchInput.addEventListener("input", () => {
    clearTimeout(searchTimer);
    searchTimer = setTimeout(() => {
      state.query = searchInput.value.trim();
      render();
    }, 180);
  });
}

/* ─── INIT ─── */


const num = v => v == null || String(v).trim()==='' || !Number.isFinite(Number(v)) ? null : Number(v);
const delta = r => num(r.tcLms)===null || num(r.tcAfter)===null ? null : num(r.tcAfter)-num(r.tcLms);
const signed = n => `${n>0.000001?'+':''}${(Math.abs(n)<0.000001?0:n).toFixed(2)}`;
function tally(rows,key,weight=()=>1){ const m=new Map(); for(const r of rows){const k=key(r)||'Unknown';m.set(k,(m.get(k)||0)+weight(r));}return [...m].sort((a,b)=>b[1]-a[1]); }
function bars(title,items,note=''){
 const max=Math.max(1,...items.map(x=>x[1]));
 return `<article class="chart-panel"><h3>${esc(title)}</h3><p>${esc(note)}</p>${items.length?items.map(([k,v])=>`<div class="bar-row"><div><span>${esc(k)}</span><b>${v}</b></div><div class="track"><i style="width:${Math.max(0,v/max*100)}%"></i></div></div>`).join(''):'<p>No usable records</p>'}</article>`;
}
function pie(title,items,note='') {
 const total=items.reduce((a,x)=>a+x[1],0), colors=['#4779e8','#16a36e','#e7a821','#8795a9']; let offset=0;
 const segments=items.map(([k,v],i)=>{const start=offset;offset+=total?v/total*100:0;return `${colors[i]} ${start}% ${offset}%`;});
 return `<article class="chart-panel"><h3>${esc(title)}</h3><p>${esc(note)}</p><div class="donut-wrap"><div class="donut" style="background:${total?'conic-gradient('+segments.join(',')+')':'var(--surface2)'}"><div><strong>${total}</strong><small>RX records</small></div></div><div class="legend">${items.map(([k,v],i)=>`<div><i style="background:${colors[i]}"></i><span>${esc(k)}</span><b>${v}</b><small>${total?(v/total*100).toFixed(1):0}%</small></div>`).join('')}</div></div></article>`;
}
function columns(title, labels, series, note='') {
 const max=Math.max(1,...series.flatMap(s=>s.values)), w=640,h=230,left=42,top=18,bottom=44,plot=h-top-bottom,step=(w-left-12)/labels.length,bw=Math.min(26,step/(series.length+1));
 const grid=Array.from({length:5},(_,i)=>{const y=top+plot*i/4;return `<line x1="${left}" y1="${y}" x2="${w-10}" y2="${y}" stroke="var(--border-hi)"/><text x="${left-7}" y="${y+4}" text-anchor="end">${Number((max*(1-i/4)).toFixed(2))}</text>`}).join('');
 const marks=labels.map((l,i)=>{const x=left+(i+.5)*step;return `<text x="${x}" y="${h-20}" text-anchor="middle">${esc(l)}</text>`+series.map((s,j)=>{const v=s.values[i],height=v/max*plot;return `<rect x="${x+(j-series.length/2)*bw}" y="${top+plot-height}" width="${bw-2}" height="${height}" rx="2" fill="${s.color}"><title>${esc(l)} · ${esc(s.name)}: ${v}</title></rect>`}).join('')}).join('');
 return `<article class="chart-panel"><h3>${esc(title)}</h3><p>${esc(note)}</p><svg class="plot" viewBox="0 0 ${w} ${h}" role="img" aria-label="${esc(title)}">${grid}${marks}</svg><div class="plot-legend">${series.map(s=>`<span><i style="background:${s.color}"></i>${esc(s.name)}</span>`).join('')}</div></article>`;
}
const adjustmentKey=r=>{const v=String(r.adjustment||'').trim();return /^no\s+adju?s?t?ment$/i.test(v)||/^no adjustment$/i.test(v)?'No Adjustment':v||'Not recorded';};
function renderCharts(){
 const rows=state.rows,d=rows.map(delta).filter(v=>v!==null), done=rows.filter(r=>is(r,...DONE_STATUSES)), active=rows.filter(r=>!is(r,...SKIP_STATUSES)), escalated=rows.filter(r=>is(r,'Escalated','Breakage to Picking'));
 const statuses=[['Completed',done.length],['Active',active.length],['Test',rows.filter(r=>is(r,'Test')).length],['Cancel',rows.filter(r=>is(r,'Cancel')).length]];
 const labels=Array.from({length:12},(_,i)=>new Date(2020,i,1).toLocaleString('en',{month:'short'}));
 const monthCounts=key=>labels.map((_,i)=>rows.filter(r=>String(r[key]||'').slice(0,7)===`${state.year}-${String(i+1).padStart(2,'0')}`).length);
 const bins=[['Below LMS TC',d.filter(v=>v<-.000001).length],['Equal to LMS TC',d.filter(v=>Math.abs(v)<=.000001).length],['Above LMS TC',d.filter(v=>v>.000001).length]];
 const mean=d.length?signed(d.reduce((a,b)=>a+b,0)/d.length):'—';
 const validBreak=rows.filter(r=>num(r.breakage)!==null&&num(r.breakage)>=0);
 const durations=done.filter(r=>r.dateRcvd&&r.dateShipped).map(r=>(Date.parse(r.dateShipped)-Date.parse(r.dateRcvd))/86400000).filter(n=>Number.isFinite(n)&&n>=0);
 const avg=durations.length?(durations.reduce((a,b)=>a+b,0)/durations.length).toFixed(1):'—';
 document.getElementById('charts').innerHTML=pie('RX status',statuses,'Active includes escalated cases')+columns('Monthly activity',labels,[{name:'Received',values:monthCounts('dateRcvd'),color:'#4779e8'},{name:'Shipped date recorded',values:monthCounts('dateShipped'),color:'#16a36e'}],`${rows.length-monthCounts('dateRcvd').reduce((a,b)=>a+b,0)} records outside year or missing received date`)+bars('Most reported materials',tally(rows,r=>r.material).slice(0,5),'Top 5 case counts')+`<article class="chart-panel"><h3>Operational snapshot</h3><p>Selected year · current status</p><div class="snapshot"><div><strong>${rows.length?(done.length/rows.length*100).toFixed(1)+'%':'—'}</strong><small>Completed share</small></div><div><strong>${avg}</strong><small>Mean resolution days</small></div><div><strong>${mean}</strong><small>Mean TC deviation</small></div><div><strong>${validBreak.reduce((a,r)=>a+num(r.breakage),0)}</strong><small>Recorded breakages</small></div></div></article>`;
 document.getElementById('overview-alerts').innerHTML=`<article class="chart-panel alerts"><h3>Attention center · ${escalated.length} escalated</h3><p>Current status, not historical backlog</p>${active.length?active.map(r=>`<button class="alert-record" data-rx-index="${rows.indexOf(r)}"><b>${esc(r.rx)}</b><span>${esc(r.material)}</span>${statusBadge(r.status)}</button>`).join(''):'<p>No active records</p>'}</article>`;
 document.getElementById('material-charts').innerHTML=bars('Top materials',tally(rows,r=>r.material).slice(0,10),'Top 10 recorded cases')+bars('Top lens SKUs',tally(rows,r=>r.sku).slice(0,10),'Top 10 recorded cases');
 document.getElementById('curve-charts').innerHTML=columns('True Curve deviation',bins.map(x=>x[0].split(' ')[0]),[{name:'Numeric pairs',values:bins.map(x=>x[1]),color:'var(--accent)'}],`${d.length} numeric pairs · mean Δ ${mean}`)+bars('Adjustment breakdown',tally(rows,adjustmentKey).slice(0,10),'Recorded adjustment values · common no-adjustment spelling merged');
 document.getElementById('quality-charts').innerHTML=bars('Breakage by material',tally(validBreak,r=>r.material,r=>num(r.breakage)).slice(0,10),`${validBreak.length} records with numeric breakage counts`)+`<article class="chart-panel"><h3>Resolution time</h3><p>Received to shipped · valid completed records only</p><strong class="big-number">${avg} days</strong><p>${durations.length} usable date pairs</p></article>`;
 renderDaily();
}
const localDate=d=>`${d.getFullYear()}-${String(d.getMonth()+1).padStart(2,'0')}-${String(d.getDate()).padStart(2,'0')}`;
function setReportDate(){const now=localDate(new Date()), el=document.getElementById('report-date');el.min=state.year+'-01-01';el.max=state.year+'-12-31';if(!el.value.startsWith(state.year))el.value=now.startsWith(state.year)?now:el.max;}
function renderDaily(){if(state.loading||!state.loaded)return;const date=document.getElementById('report-date').value;if(!date)return;const rows=state.rows, received=rows.filter(r=>r.dateRcvd===date), shipped=rows.filter(r=>r.dateShipped===date&&is(r,...DONE_STATUSES));const dates=Array.from({length:7},(_,i)=>{const d=new Date(date+'T12:00:00');d.setDate(d.getDate()-6+i);return localDate(d)});const days=dates.map(d=>d.slice(5));const count=(key,d)=>rows.filter(r=>r[key]===d&&(key!=='dateShipped'||is(r,...DONE_STATUSES))).length;
 document.getElementById('daily-content').innerHTML=`<div class="daily-metrics">${[['Received',received.length],['Completed with shipped date',shipped.length],['Distinct received materials',new Set(received.map(r=>r.material).filter(Boolean)).size],['Received cases currently active',received.filter(r=>!is(r,...SKIP_STATUSES)).length]].map(([k,v])=>`<article class="metric"><span>${k}</span><strong>${v}</strong></article>`).join('')}</div><div class="chart-grid detail-grid">${columns('7-day activity',days,[{name:'Received',values:dates.map(d=>count('dateRcvd',d)),color:'#4779e8'},{name:'Completed / shipped',values:dates.map(d=>count('dateShipped',d)),color:'#16a36e'}],'Selected sheet only · adjacent-year data not loaded')}${bars('Materials received',tally(received,r=>r.material).slice(0,10),'Selected date')}</div><article class="chart-panel alerts"><h3>Daily RX activity</h3><p>Current status shown · select an RX to investigate</p>${[...new Set([...received,...shipped])].map(r=>`<button class="alert-record" data-rx-index="${rows.indexOf(r)}"><b>${esc(r.rx)}</b><span>${esc(r.material)} · ${r.dateRcvd===date?'Received':''}${r.dateRcvd===date&&r.dateShipped===date?' / ':''}${r.dateShipped===date?'Shipped date':''}</span>${statusBadge(r.status)}</button>`).join('')||'<p>No dated activity found in this sheet.</p>'}</article>`;
}
function openPage(page){document.querySelectorAll('[data-panel]').forEach(p=>p.hidden=p.dataset.panel!==page);document.querySelectorAll('[data-page]').forEach(b=>{b.classList.toggle('selected',b.dataset.page===page);b.setAttribute('aria-current',b.dataset.page===page?'page':'false')});document.getElementById('year-metrics').hidden=page!=='overview';}
 document.querySelectorAll('[data-page]').forEach(b=>b.onclick=()=>openPage(b.dataset.page));document.getElementById('report-date').onchange=renderDaily;document.addEventListener('click',e=>{const b=e.target.closest('[data-rx-index]');if(b&&state.rows[Number(b.dataset.rxIndex)])showDetail(state.rows[Number(b.dataset.rxIndex)]);});
 for(const [id,open] of [['expand-groups',true],['collapse-groups',false]])document.getElementById(id).onclick=()=>document.querySelectorAll('.group-row').forEach(r=>{if((r.dataset.open==='true')!==open)r.click()});
function showDetail(r){selectedEditRx=r.rx;selectedEditYear=state.year;document.getElementById('detail-content').innerHTML=[['RX',r.rx],['Lens SKU',r.sku],['Material',r.material],['Status',r.status],['LMS TC',r.tcLms],['After GEN/HC TC',r.tcAfter],['Deviation',delta(r)===null?'—':signed(delta(r))],['Received',r.dateRcvd],['Shipped',r.dateShipped],['Breakage',r.breakage],['1st Adjustment',r.adjustment],['2nd Adjustment',r.adjustment2],['3rd Adjustment',r.adjustment3],['4th Adjustment',r.adjustment4],['Power Notes',r.powerNotes??'Available in authorized editor'],['Secondary Notes',r.secondaryNotes??'Available in authorized editor']].map(([k,v])=>`<div class="detail-field"><span>${esc(k)}</span><b>${esc(v??'—')}</b></div>`).join(''); document.getElementById('rx-detail').showModal();}
const themes={'Original Zenni':'original','Future Command Center':'future','Professional Light':'light','Windows 98':'win98','Windows XP':'xp','Midnight OLED':'oled'};
const accents={'Default':'','Blue':'#2563eb','Cyan':'#0891b2','Green':'#15803d','Purple':'#9333ea','Gold':'#a16207','Red':'#dc2626','Orange':'#c2410c','Pink':'#db2777'};
const defaults={theme:'Original Zenni',accent:'Default',motion:'Standard'};let prefs={...defaults};try{prefs={...defaults,...JSON.parse(localStorage.getItem('trueCurveAppearanceV2')||'{}')}}catch{}
const themeSelect=document.getElementById('theme-select'),accentSelect=document.getElementById('accent-select'),motionSelect=document.getElementById('motion-select');
for(const k of Object.keys(themes))themeSelect.add(new Option(k,k));for(const k of Object.keys(accents))accentSelect.add(new Option(k,k));
function applyPrefs(){ if(!Object.hasOwn(themes,prefs.theme))prefs.theme=defaults.theme;if(!Object.hasOwn(accents,prefs.accent))prefs.accent='Default';if(!['Off','Subtle','Standard','Enhanced'].includes(prefs.motion))prefs.motion='Standard';const root=document.documentElement;root.dataset.theme=themes[prefs.theme];root.dataset.motion=prefs.motion;if(accents[prefs.accent])root.style.setProperty('--accent',accents[prefs.accent]);else root.style.removeProperty('--accent');themeSelect.value=prefs.theme;accentSelect.value=prefs.accent;motionSelect.value=prefs.motion;try{localStorage.setItem('trueCurveAppearanceV2',JSON.stringify(prefs))}catch{} }
for(const [el,k] of [[themeSelect,'theme'],[accentSelect,'accent'],[motionSelect,'motion']])el.addEventListener('change',()=>{prefs[k]=el.value;applyPrefs()});
for(const [name,key] of Object.entries(themes)){const btn=document.createElement('button');btn.className='theme-tile';btn.dataset.preview=key;btn.textContent=name;btn.onclick=()=>{prefs.theme=name;applyPrefs()};document.getElementById('theme-preview').append(btn);}
document.getElementById('settings').onclick=()=>document.getElementById('appearance').showModal();document.getElementById('close-settings').onclick=()=>document.getElementById('appearance').close();document.getElementById('close-detail').onclick=()=>document.getElementById('rx-detail').close();document.getElementById('reset-settings').onclick=()=>{prefs={...defaults};applyPrefs()};document.getElementById('refresh').onclick=loadData;
applyPrefs();

// Secure editor is a separate Google Apps Script web app.
const EDITOR_URL = "https://script.google.com/a/macros/zennioptical.com/s/AKfycbyabKPR2bgTYGvf-5FMbeyVu9AtKe1WIliaQ9RtF0OVQw7J8MIz3Zrj_y9FQHcliDJ8dA/exec";
let selectedEditRx = "";
let selectedEditYear = "";
const editorDialog=document.getElementById('rx-editor');
const editorFrame=document.getElementById('editor-frame');
const editorStatus=document.getElementById('editor-state');
let editorNonce='', editorPeer=null, editorOrigin='', editorTimer, editorReady=false, editorBusy=false, editorPending=null, editorSeq=0;
const editorLoading=document.getElementById('editor-loading');
const editorLoadingText=document.getElementById('editor-loading-text');
const editorRetry=document.getElementById('editor-retry');
function editorStage(text,loading=true){editorStatus.textContent=text;editorLoadingText.textContent=text;editorLoading.hidden=!loading;editorFrame.hidden=loading;editorRetry.hidden=true;}
function prepareEditor(){
 const url=new URL(EDITOR_URL);
 editorNonce=Array.from(crypto.getRandomValues(new Uint8Array(16)),v=>v.toString(16).padStart(2,'0')).join('');
 editorPeer=null;editorOrigin='';editorReady=false;editorBusy=false;
 for(const [k,v] of Object.entries({embed:'1',parentOrigin:location.origin,nonce:editorNonce,warm:'1'}))url.searchParams.set(k,v);
 editorFrame.src=url.href;
}
function sendEditorOpen(){
 if(!editorReady||!editorPending||editorBusy)return;
 if(editorPending.sent)return;editorPending.sent=true;document.getElementById('close-editor').disabled=true;editorPeer.postMessage({type:'tc-editor-open',nonce:editorNonce,mode:editorPending.mode,rx:editorPending.rx,year:editorPending.year,id:editorPending.id},editorOrigin);
}
function armEditorTimeout(){clearTimeout(editorTimer);editorTimer=setTimeout(()=>{if(!editorDialog.open)return;editorStage('Editor connection is taking longer than expected.');editorRetry.hidden=false;document.getElementById('close-editor').disabled=editorBusy;},20000);}
function openEditor(mode,rx='',year=state.year){
 if(editorBusy||editorDialog.open)return;
 const detail=document.getElementById('rx-detail');if(detail.open)detail.close();
 editorPending={mode,rx,year,id:++editorSeq,sent:false};editorStage(editorReady?'Loading RX details…':'Connecting to secure editor…');editorDialog.showModal();
 if(!editorNonce)prepareEditor();sendEditorOpen();armEditorTimeout();
}
function closeEditor(refresh=false){clearTimeout(editorTimer);editorPending=null;document.getElementById('close-editor').disabled=false;if(editorDialog.open)editorDialog.close();if(refresh){loadData();document.getElementById('load-status').textContent='Saved. Refreshing dashboard…';}}
window.addEventListener('message',e=>{
 const d=e.data;if(!editorNonce||!d||d.nonce!==editorNonce)return;
 if(!/^https:\/\/(?:script\.google\.com|[a-z0-9-]+-script\.googleusercontent\.com|script\.googleusercontent\.com)$/.test(e.origin))return;
 if(d.type==='tc-editor-hello'&&!editorPeer){editorPeer=e.source;editorOrigin=e.origin;editorPeer.postMessage({type:'tc-editor-approve',nonce:editorNonce},editorOrigin);return;}
 if(e.source!==editorPeer||e.origin!==editorOrigin)return;
 if(d.type==='tc-editor-ready'){editorReady=true;sendEditorOpen();return;}
 if(!editorPending||d.id!==editorPending.id)return;
 if(d.type==='tc-editor-busy'){editorBusy=!!d.busy;document.getElementById('close-editor').disabled=editorBusy;return;}
 if(d.type==='tc-editor-opened'){clearTimeout(editorTimer);editorStage('Secure editor connected.',false);document.getElementById('close-editor').disabled=editorBusy;return;}
 if(d.type==='tc-editor-saved'){editorBusy=false;document.getElementById('close-editor').disabled=false;closeEditor(true);}
 if(d.type==='tc-editor-cancel'){editorBusy=false;closeEditor();}
});
editorRetry.onclick=()=>{if(editorBusy||!editorPending)return;editorPending.sent=false;prepareEditor();editorStage('Reconnecting securely…');armEditorTimeout();};
document.getElementById('close-editor').onclick=()=>{if(editorBusy||document.getElementById('close-editor').disabled)return;if(confirm('Close editor? Unsaved changes may be lost.'))closeEditor();};
editorDialog.addEventListener('cancel',e=>{e.preventDefault();document.getElementById('close-editor').click();});
document.getElementById('manage-rx').onclick=()=>openEditor('edit');
document.getElementById('add-rx').onclick=()=>openEditor('add');
document.getElementById('edit-rx').onclick=()=>{if(selectedEditRx)openEditor('edit',selectedEditRx,selectedEditYear);};
// Persistent authenticated read bridge; no cross-origin fetch.
let readFrame, readNonce, readPeer, readOrigin, readReady=false, readSeq=0;
const pendingReads=new Map();
function resetReadBridge(){
 if(readFrame)readFrame.remove();
 readFrame=null;readPeer=null;readOrigin=null;readReady=false;readNonce=null;
}
function dispatchRead(id,job){
 if(!readReady||job.sent)return;
 job.sent=true;readPeer.postMessage({type:'tc-read-request',nonce:readNonce,id,year:job.year},readOrigin);
}
window.addEventListener('message',e=>{
 const d=e.data;if(!readFrame||!d||d.nonce!==readNonce)return;
 if(!/^https:\/\/(?:script\.google\.com|[a-z0-9-]+-script\.googleusercontent\.com|script\.googleusercontent\.com)$/.test(e.origin))return;
 if(d.type==='tc-read-hello'&&!readPeer){readPeer=e.source;readOrigin=e.origin;readPeer.postMessage({type:'tc-read-approve',nonce:readNonce},readOrigin);return;}
 if(e.source!==readPeer||e.origin!==readOrigin)return;
 if(d.type==='tc-read-ready'){startupStage('Retrieving tracker records…');readReady=true;for(const [id,job] of pendingReads)dispatchRead(id,job);}
 if(d.type==='tc-read-result'){const job=pendingReads.get(d.id);if(job)job.finish(d.error?new Error(d.error):null,d.data);}
});
function readViaBridge(year,signal){
 return new Promise((resolve,reject)=>{
  if(signal.aborted){reject(new Error('Request canceled'));return;}
  const id=++readSeq;
  const job={year,sent:false,finish(error,data){clearTimeout(timer);signal.removeEventListener('abort',abort);pendingReads.delete(id);error?reject(error):resolve(data);}};
  const abort=()=>job.finish(new Error('Request canceled'));
  const timer=setTimeout(()=>{job.finish(new Error('Secure read timed out. Check Zenni sign-in, deployment and allowed origin.'));if(!pendingReads.size)resetReadBridge();},30000);
  pendingReads.set(id,job);signal.addEventListener('abort',abort,{once:true});
  if(!readFrame){
   readNonce=Array.from(crypto.getRandomValues(new Uint8Array(16)),v=>v.toString(16).padStart(2,'0')).join('');
   const url=new URL(EDITOR_URL);for(const [k,v] of Object.entries({bridge:'1',embed:'1',parentOrigin:location.origin,nonce:readNonce}))url.searchParams.set(k,v);
   readFrame=document.createElement('iframe');readFrame.title='Authenticated tracker connection';readFrame.hidden=true;readFrame.src=url.href;document.body.appendChild(readFrame);
  }
  dispatchRead(id,job);
 });
}
loadData();
