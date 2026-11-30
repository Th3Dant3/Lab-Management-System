document.addEventListener("DOMContentLoaded", () => {

  const API_URL =
    "https://script.google.com/macros/s/AKfycbzb9LNa7_5dfr7lfFf_MCkHVamM3T5Sw7iByx58WKgWCGvvl6ysZZyIsEBWppuCL3A/exec";

  let lastData    = null;
  let requestSeq = 0, currentTab = "reasons", casePage = 0, caseResults = [];
  let backlog = null, backlogState = "idle", backlogSeq = 0, agingPage = 0, agingResults = [];
  let currentYear = "all";
  let delayFilter = "all";
  let chartScan      = null;
  let chartArrival   = null;
  let chartEvaluated = null;

  /* ── HELPERS ── */
  const safe    = v => Number.isFinite(Number(v)) ? Number(v) : 0;
  const fmtInt  = v => safe(v).toLocaleString("en-US");
  const fmtPct  = v => `${safe(v).toFixed(0)}%`;
  const fmtDec  = (v, d = 2) => safe(v).toFixed(d);
  const esc     = s => String(s ?? "")
    .replaceAll("&","&amp;").replaceAll("<","&lt;")
    .replaceAll(">","&gt;").replaceAll('"',"&quot;")
    .replaceAll("'","&#39;");
  const getDate = () => document.getElementById("dateFilter")?.value?.trim() || "all";
  const set     = (id, v) => { const e = document.getElementById(id); if (e) e.textContent = v; };

  const motionEnabled = () => document.documentElement.dataset.motion !== "off" && !matchMedia("(prefers-reduced-motion: reduce)").matches;
  const counters = new Map();
  function animateNumber(id, value) {
    const el = document.getElementById(id); if (!el) return;
    const target = String(value), m = /^([\d,]+)(%?)$/.exec(target);
    if(counters.has(id)) cancelAnimationFrame(counters.get(id));
    el.textContent = target;
    if(!motionEnabled() || !m || document.hidden) return;
    const end = Number(m[1].replaceAll(",","")), start=performance.now();
    const tick=now=>{if(!motionEnabled() || document.hidden){el.textContent=target;counters.delete(id);return;}const p=Math.min(1,(now-start)/950);el.textContent=p===1?target:Math.round(end*(1-Math.pow(1-p,3))).toLocaleString("en-US")+m[2];if(p<1)counters.set(id,requestAnimationFrame(tick));else counters.delete(id);};
    counters.set(id,requestAnimationFrame(tick));
  }
  function replayEntrance(el) { if(!el||!motionEnabled())return;el.classList.remove("ih-enter");void el.offsetWidth;el.classList.add("ih-enter"); }
  // V1.8: coalesce identical in-flight reads; keep completed responses out of persistent storage.
  const pendingReads = new Map();
  async function readTracker(url) {
    if (pendingReads.has(url)) return pendingReads.get(url);
    const controller = new AbortController();
    const timer = setTimeout(()=>controller.abort(), 45000);
    const task = (async()=>{const res=await fetch(url,{cache:"no-store",signal:controller.signal});if(!res.ok)throw Error(`HTTP ${res.status}`);return res.json();})();
    pendingReads.set(url,task);
    try{return await task;}finally{clearTimeout(timer);if(pendingReads.get(url)===task)pendingReads.delete(url);}
  }
  function debounce(fn,delay=160){let timer;return (...args)=>{clearTimeout(timer);timer=setTimeout(()=>fn(...args),delay);};}
  /* ── LOAD ── */
  async function load() {
    const seq = ++requestSeq;
    const url = `${API_URL}?date=${encodeURIComponent(getDate())}&year=${encodeURIComponent(currentYear)}`;
    setConnection("Loading…", "loading");
    try {
      const data = await readTracker(url);
      if (data.error || !Array.isArray(data.rows) || !Number.isFinite(Number(data.total))) throw new Error(data.error || "Invalid response");
      if (seq !== requestSeq) return;
      lastData = data;
      casePage = 0;
      render(data);
      if(currentTab === "reasons") {
        replayEntrance(document.querySelector(".hero-row"));
        replayEntrance(document.querySelector(".intel-overview-grid"));
        animateNumber("activeHolds",fmtInt(data.active));
        animateNumber("evaluatedCount",fmtInt(data.evaluated));
        animateNumber("coveragePct",fmtPct(data.coverage));
      }
      setConnection("Connected · report received", "ok");
      switchMainTab(currentTab);
      if (getDate() === "all" && currentYear === "all") { ++backlogSeq; backlog = data.rows; backlogState = "ready"; renderAging(); } else if(currentTab === "cases") loadBacklog();
    } catch(e) {
      if (seq !== requestSeq) return;
      setConnection(lastData ? "Refresh failed · previous report shown" : "Connection failed · no report", "error");
      console.error("LOAD ERROR:", e);
    }
  }
  function setConnection(text, state) {
    set("connectionState", text);
    const el = document.querySelector(".nav-live");
    if(el) el.dataset.state = state;
    document.documentElement.dataset.connection = state;
  }
  function journeyMetrics(r) {
    const transitDays = daysBetween(r.scanDate, r.arrived);
    const investigationDays = daysBetween(r.arrived, r.completed);
    const totalDays = transitDays !== null && investigationDays !== null ? transitDays + investigationDays : null;
    return { transitDays, investigationDays, totalDays };
  }
  const historyBands = {zero:["Under 1 day","#79e9d7"],short:["1–2 days","#47d99b"],medium:["Over 2–5 days","#f4b84b"],long:["Over 5 days","#ff5470"],unknown:["Unavailable","#93a9c7"]};
  function historyValue(r, mode) {
    const m=journeyMetrics(r);
    // Arrival buckets use the API's fractional delay, matching Arrival Delay.
    if(mode === "arrival") {
      if(m.transitDays === null) return null;
      const raw=r.daysToArrive;
      return raw !== "" && raw != null && Number.isFinite(Number(raw)) && Number(raw)>=0 ? Number(raw) : m.transitDays;
    }
    return mode === "investigation" ? m.investigationDays : m.totalDays;
  }
  function historyBucket(v) { return v===null ? "unknown" : v<1 ? "zero" : v<=2 ? "short" : v<=5 ? "medium" : "long"; }
  let causeSelection = null, causeGroups = [], exactCaseReason = null, exactCaseShift = null;
  const reasonKey = r => String(r.reason ?? "").trim();
  function buildCauseGroups(rows) {
    const map = new Map();
    for(const r of rows) {
      if(!r.completed) continue;
      const key=reasonKey(r); if(!map.has(key)) map.set(key,{key,count:0,transit:0,hold:0,journey:0,nt:0,nh:0,nj:0,over5:0,dest:new Map()});
      const g=map.get(key), t=historyValue(r,"arrival"), m=journeyMetrics(r); g.count++;
      if(t!==null){g.transit+=t;g.nt++;}
      if(m.investigationDays!==null){g.hold+=m.investigationDays;g.nh++;}
      if(m.totalDays!==null){g.journey+=m.totalDays;g.nj++;if(m.totalDays>5)g.over5++;}
      const dest=String(r.sentBack||"Not recorded");g.dest.set(dest,(g.dest.get(dest)||0)+1);
    }
    return [...map.values()];
  }
  function renderCauses() {
    const groups=buildCauseGroups(lastData?.rows||[]), total=groups.reduce((a,g)=>a+g.count,0), known=groups.filter(g=>g.key), top=[...known].sort((a,b)=>b.count-a.count)[0];
    const kpis=[["Completed records",total],["Distinct recorded reasons",known.length],["Leading reason",top?.key||"—"],["Missing reason",groups.find(g=>!g.key)?.count||0]];
    document.getElementById("causeKpis").innerHTML=kpis.map(([k,v])=>`<div class="cause-panel"><small>${esc(k)}</small><strong>${lastData?esc(v):"—"}</strong></div>`).join("");
    const q=document.getElementById("causeSearch").value.toLowerCase().trim(), sort=document.getElementById("causeSort").value;
    const score=g=>sort==="avg"?(g.nj?g.journey/g.nj:-1):sort==="transit"?(g.nt?g.transit:-1):sort==="hold"?(g.nh?g.hold:-1):g.count;
    causeGroups=groups.filter(g=>(g.key||"Not recorded").toLowerCase().includes(q)).sort((a,b)=>score(b)-score(a)||b.count-a.count||a.key.localeCompare(b.key));
    if(!causeGroups.some(g=>g.key===causeSelection))causeSelection=causeGroups[0]?.key??null;
    document.getElementById("causeRank").innerHTML=causeGroups.map((g,i)=>`<button class="cause-row ${g.key===causeSelection?'selected':''}" data-cause="${i}" aria-pressed="${g.key===causeSelection}"><span><b>${esc(g.key||"Not recorded")}</b><small>${fmtInt(g.count)} cases · ${total?(100*g.count/total).toFixed(1):0}%</small></span><span class="cause-bar"><i style="width:${total?100*g.count/total:0}%"></i></span><strong>${score(g)<0?'—':sort==='count'?fmtInt(g.count):score(g).toFixed(1)+'d'}</strong></button>`).join("")||'<p class="aging-note">No matching completed records.</p>';
    const g=causeGroups.find(g=>g.key===causeSelection), detail=document.getElementById("causeDetail");
    if(!g){detail.textContent="Select a reason when records are available.";return;}
    const metric=(label,sum,n)=>`<div><small>${label}</small><strong>${n?(sum/n).toFixed(2)+'d':'—'}</strong><small>${n} of ${g.count} valid records</small></div>`;
    detail.innerHTML=`<small>SELECTED REASON</small><h3>${esc(g.key||"Not recorded")}</h3><div class="cause-metrics">${metric('Avg. arrival delay',g.transit,g.nt)}${metric('Avg. investigation',g.hold,g.nh)}${metric('Avg. total journey',g.journey,g.nj)}<div><small>Journey over 5 days</small><strong>${g.nj?g.over5:'—'}</strong><small>${g.nj} valid journeys</small></div></div><h3>Return destinations</h3>${[...g.dest].sort((a,b)=>b[1]-a[1]).map(([k,v])=>`<div class="cause-destination"><span>${esc(k)}</span><b>${v}</b></div>`).join("")}<p class="aging-note">Arrival uses recorded fractional days; investigation and total journey use calendar days. Summed days measure recorded case time, not lost production hours.</p><button class="case-open" id="causeOpenCases">View matching RX cases →</button>`;
  }
  function renderCases() {
    const q = (document.getElementById("caseSearch").value || "").trim().toLowerCase();
    const status = document.getElementById("caseStatus").value;
    const mode=document.getElementById("historyMode").value, band=document.getElementById("historyBand").value, sort=document.getElementById("historySort").value;
    const source=(lastData?.rows || []).filter(r => (exactCaseShift===null||shiftMatches(r,exactCaseShift)) && (exactCaseReason===null||reasonKey(r)===exactCaseReason) && (status === "all" || (status === "complete" ? !!r.completed : !r.completed)) && [r.rx,r.reason,r.operator,r.sentBack,r.evaluatedBy].some(v=>String(v??"").toLowerCase().includes(q)));
    document.getElementById("caseShiftFilter").hidden=exactCaseShift===null; set("caseShiftLabel",exactCaseShift?`Shift: ${exactCaseShift.label}`:"");
    const tag=document.getElementById("caseReasonFilter"); tag.hidden=exactCaseReason===null; set("caseReasonLabel",exactCaseReason===null?"":`Reason: ${exactCaseReason||"Not recorded"}`);
    const counts=Object.fromEntries(Object.keys(historyBands).map(k=>[k,0]));
    source.forEach(r=>counts[historyBucket(historyValue(r,mode))]++);
    document.getElementById("historyCards").innerHTML=Object.entries(historyBands).map(([k,[label,color]])=>`<button type="button" class="aging-card history-card ${band===k?'selected':''}" data-history="${k}" aria-pressed="${band===k}" style="--signal:${color}"><span>${label}</span><strong>${lastData?fmtInt(counts[k]):'—'}</strong><small>${source.length?(counts[k]/source.length*100).toFixed(1):'0.0'}% of matching records</small></button>`).join("");
    document.getElementById("historyBar").innerHTML=Object.entries(historyBands).map(([k,[label,color]])=>`<span title="${label}: ${counts[k]}" style="width:${source.length?counts[k]/source.length*100:0}%;background:${color}"></span>`).join("");
    set("historySummary",lastData?`${fmtInt(source.length)} matching report records · ${fmtInt(counts.short+counts.medium+counts.long)} with at least one day in selected aging mode. ${mode==='arrival'?'Arrival buckets use recorded fractional days; table journey badges use calendar days.':'Calendar-day differences; incomplete or invalid intervals are unavailable.'}`:"Waiting for report data.");
    caseResults=source.filter(r=>band==='all'||historyBucket(historyValue(r,mode))===band);
    if(sort!=='original') caseResults.sort((a,b)=>{const x=historyValue(a,mode),y=historyValue(b,mode);return x===null?(y===null?0:1):y===null?-1:sort==='longest'?y-x:x-y;});
    const pages = Math.max(1, Math.ceil(caseResults.length/25));
    casePage = Math.max(0,Math.min(casePage,pages-1));
    set("caseCount", `${caseResults.length.toLocaleString()} records`);
    set("casePage", `${casePage+1} / ${pages}`);
    document.getElementById("casePrev").disabled = casePage===0;
    document.getElementById("caseNext").disabled = casePage>=pages-1;
    document.getElementById("caseRows").innerHTML = caseResults.slice(casePage*25,casePage*25+25).map((r,i)=>{
      const m = journeyMetrics(r);
      return `<tr><td>${esc(r.rx)}</td><td><span class="case-state ${r.completed?"done":"pending"}">${r.completed?"Completed":"Open record"}</span></td><td>${esc(r.reason||"—")}</td><td>${gapBadge(m.transitDays)}</td><td>${gapBadge(m.investigationDays)}</td><td>${gapBadge(m.totalDays)}</td><td><button class="case-open" data-case="${casePage*25+i}">Inspect</button></td></tr>`;
    }).join("") || '<tr><td colspan="7">No matching records in this report.</td></tr>';
    set("caseDetail", "Select a case to inspect its recorded journey.");
  }
  function inspectCase(r, target = "caseDetail") {
    if(!r) return;
    const m = journeyMetrics(r);
    const detail = document.getElementById(target);
    detail.hidden = false;
    detail.innerHTML = `<small>RECORDED CASE</small><h3>RX ${esc(r.rx)}</h3>` + [
      ["Transit time", m.transitDays === null ? "Not available" : `${m.transitDays} day${m.transitDays===1?"":"s"}`],
      ["Investigation time", m.investigationDays === null ? "Not available" : `${m.investigationDays} day${m.investigationDays===1?"":"s"}`],
      ["Total journey", m.totalDays === null ? "Not available" : `${m.totalDays} day${m.totalDays===1?"":"s"}`],
      ["Previous scan",r.scanDate],
      ["Arrived at IH",r.arrived],
      ["Completed",r.completed],
      ["Reason",r.reason],
      ["Returned to",r.sentBack],
      ["Evaluator",r.evaluatedBy],
      ["Operator",r.operator],
      ["Shift",r.shift]
    ].map(([k,v])=>`<div class="case-step"><small>${esc(k)}</small><b>${esc(v||"Not recorded")}</b></div>`).join("");
  }


  // Independent all-time read: report filters must never hide older open cases.
  async function loadBacklog() {
    const seq = ++backlogSeq;
    backlogState = "loading"; renderAging();
    try {
      const d = await readTracker(`${API_URL}?date=all&year=all`);
      if(d.error || !Array.isArray(d.rows) || d.selectedDate !== "all") throw new Error("Invalid all-time response");
      if(seq !== backlogSeq) return;
      backlog = d.rows; backlogState = "ready"; agingPage = 0;
    } catch(e) { if(seq !== backlogSeq) return; backlogState = "error"; console.error("Backlog read failed",e); }
    renderAging();
  }
  function calendarSerial(value) {
    const m = /^(\d{1,2})\/(\d{1,2})\/(\d{4})$/.exec(String(value||""));
    if(!m) return null;
    const y=+m[3], mo=+m[1], d=+m[2], t=Date.UTC(y,mo-1,d), check=new Date(t);
    return check.getUTCFullYear()===y && check.getUTCMonth()===mo-1 && check.getUTCDate()===d ? t/86400000 : null;
  }
  function todaySerial() {
    const parts = new Intl.DateTimeFormat("en-US",{timeZone:"America/New_York",year:"numeric",month:"2-digit",day:"2-digit"}).formatToParts(new Date());
    const v = Object.fromEntries(parts.map(p=>[p.type,p.value]));
    return calendarSerial(`${v.month}/${v.day}/${v.year}`);
  }
  function riskRecord(r, today) {
    const stage = r.arrived ? "received" : r.scanDate ? "transit" : "unknown";
    const start = calendarSerial(r.arrived || r.scanDate);
    const age = start===null || today===null || start>today ? null : today-start;
    const risk = age===null ? "unknown" : age===0 ? "normal" : age===1 ? "watch" : age===2 ? "critical" : "escalation";
    return {...r,stage,age,risk};
  }
  const riskLabels={normal:"Normal",watch:"Watch",critical:"Critical",escalation:"Escalation",unknown:"Unknown age"};
  const stageLabels={received:"Awaiting evaluation",transit:"Awaiting arrival",unknown:"Unknown stage"};
  function renderAging() {
    renderRecovery();
    const ready=backlogState==="ready", has=Array.isArray(backlog);
    set("agingStatus", ready ? "All-time tracker response received · open records only" : backlogState==="loading" ? "Refreshing backlog… previous snapshot may be shown" : backlogState==="error" ? "Backlog refresh failed · previous snapshot, if available" : "Waiting for backlog data");
    const today=todaySerial();
    const rows=(backlog||[]).filter(r=>!r.completed).map(r=>riskRecord(r,today)).sort((a,b)=>(b.age??-1)-(a.age??-1));
    set("backlogCompact",ready?`${rows.length} reported open records`:backlogState==="error"?"Refresh failed":"Refreshing / waiting");
    const counts={normal:0,watch:0,critical:0,escalation:0,unknown:0}; rows.forEach(r=>counts[r.risk]++);
    document.getElementById("agingCards").innerHTML=Object.keys(counts).map(k=>`<button type="button" class="aging-card ${k}" data-risk="${k}"><span>${riskLabels[k]}</span><strong>${has?counts[k]:"—"}</strong><small>${({normal:"0 days",watch:"1 day",critical:"2 days",escalation:"3+ days",unknown:"Date unavailable"})[k]}</small></button>`).join("");
    set("agingStages",has?`${rows.length} open records · ${rows.filter(r=>r.stage==="transit").length} awaiting arrival · ${rows.filter(r=>r.stage==="received").length} awaiting evaluation · ${rows.filter(r=>r.stage==="unknown").length} unknown stage`:"Backlog unavailable");
    set("agingOldest",has&&rows[0]?.age!=null?`Oldest stage age: ${rows[0].age}d`:"Oldest stage age: —");
    const risk=document.getElementById("agingFilter").value, stage=document.getElementById("agingStage").value;
    agingResults=rows.filter(r=>(risk==="all"||r.risk===risk)&&(stage==="all"||r.stage===stage));
    const pages=Math.max(1,Math.ceil(agingResults.length/25)); agingPage=Math.max(0,Math.min(agingPage,pages-1));
    set("agingPage",`${agingPage+1} / ${pages} · ${agingResults.length} records`);
    document.getElementById("agingPrev").disabled=agingPage===0; document.getElementById("agingNext").disabled=agingPage>=pages-1;
    document.getElementById("agingRows").innerHTML=agingResults.slice(agingPage*25,agingPage*25+25).map((r,i)=>`<tr><td>${esc(r.rx)}</td><td>${stageLabels[r.stage]}</td><td>${r.age===null?"—":r.age+"d"}</td><td><span class="risk-text ${r.risk}">${riskLabels[r.risk]}</span></td><td>${esc(r.reason||"—")}</td><td><button class="case-open" data-aging-index="${agingPage*25+i}">Inspect</button></td></tr>`).join("")||`<tr><td colspan="6">${!has?"Backlog not loaded":rows.length?"No matching open records":"No open records returned by tracker"}</td></tr>`;
    document.getElementById("agingDetail").hidden=true;
  }
  document.getElementById("agingRefresh").addEventListener("click",loadBacklog);
  ["agingFilter","agingStage"].forEach(id=>document.getElementById(id).addEventListener("change",()=>{agingPage=0;renderAging();}));
  document.getElementById("agingPrev").addEventListener("click",()=>{agingPage--;renderAging();});
  document.getElementById("agingNext").addEventListener("click",()=>{agingPage++;renderAging();});
  document.getElementById("agingCards").addEventListener("click",e=>{const b=e.target.closest("[data-risk]");if(b){document.getElementById("agingFilter").value=b.dataset.risk;agingPage=0;renderAging();}});
  document.getElementById("agingRows").addEventListener("click",e=>{const b=e.target.closest("[data-aging-index]");if(b)inspectCase(agingResults[+b.dataset.agingIndex],"agingDetail");});

  /* ── RENDER ── */
  function render(d) {
    const total    = safe(d.total);
    const evalBase = safe(getDate() === "all" ? d.evaluated : d.evaluatedToday);

    /* header mirror */
    set("headerStatus",      safe(d.active) === 0 ? "0 REPORTED" : `${fmtInt(d.active)} ACTIVE`);
    set("headerActiveHolds", fmtInt(d.active));
    set("headerCoverage",   fmtPct(d.coverage));
    set("headerAvgDelay",   `${fmtDec(d.avgArrivalDelayDays)}d`);
    set("headerSync",       d.lastUpdated || "—");

    /* primary KPIs */
    set("activeHolds",    fmtInt(d.active));
    set("evaluatedCount", fmtInt(d.evaluated));
    set("coveragePct",    fmtPct(d.coverage));
    set("lastUpdated",    d.lastUpdated || "—");

    /* active holds bar */
    const bar = document.getElementById("activeBar");
    if (bar) {
      const pct = safe(d.evaluated) > 0
        ? Math.min(safe(d.active) / safe(d.evaluated) * 100, 100) : 0;
      setTimeout(() => { bar.style.width = pct + "%"; }, 200);
    }

    /* secondary KPIs */
    set("avgInvestigationTime", `${fmtDec(d.avgInvestigationDays)}d / ${fmtDec(d.avgInvestigationHours)}h`);
    set("arrivedToday",         fmtInt(d.arrived));
    set("evaluatedToday",       fmtInt(d.evaluatedToday));
    set("priorDayIntake",       fmtInt(d.priorDayIntake));
    set("avgArrivalDelayDays",  `${fmtDec(d.avgArrivalDelayDays)} days`);
    set("oldestInvestigation",  d.oldestInvestigation || "—");
    set("latestInvestigation",  d.latestInvestigation || "—");

    renderShifts(d.shiftStats || []);
    renderShiftIntel(d.rows || []);
    renderPills("reasonBubbles",   d.reasonsTop10,  evalBase || total);
    renderPills("sentBackBubbles", d.sentBackTop10, evalBase || total);
    renderDelay(d);
    renderIntelligenceOverview(d);
    renderCauses();
    renderCases();
    // Charts render on-demand when Trend tab is clicked
  }

  /* ── SHIFTS ── */
  const shiftLabel = r => String(r.shift ?? "").trim() || "Not recorded";
  function shiftGroup(r) {
    const v=shiftLabel(r).toLowerCase();
    if (/\bweekend\b|^we$/.test(v) && !/\bweekday\b/.test(v)) return "Weekend";
    if (/\bweekday\b|^wd$/.test(v) && !/\bweekend\b/.test(v)) return "Weekday";
    return "Other / unassigned";
  }
  function shiftMatches(r,f){return f.type==="group"?shiftGroup(r)===f.label:shiftLabel(r)===f.label;}
  function shiftAggregate(rows) {
    const a={count:0,transit:0,nt:0,hold:0,nh:0,same:0,journey:0,nj:0,long:0,bands:[0,0,0,0]};
    for(const r of rows){if(!r.completed)continue; a.count++;const m=journeyMetrics(r),t=historyValue(r,"arrival");
      if(t!==null){a.transit+=t;a.nt++;}
      if(m.investigationDays!==null){a.hold+=m.investigationDays;a.nh++;if(m.investigationDays===0)a.same++;a.bands[m.investigationDays===0?0:m.investigationDays<=2?1:m.investigationDays<=5?2:3]++;}
      if(m.totalDays!==null){a.journey+=m.totalDays;a.nj++;if(m.totalDays>5)a.long++;}
    }return a;
  }
  let shiftLinks=[];
  function renderShiftIntel(rows){
    const done=rows.filter(r=>r.completed), all=shiftAggregate(done), groups=["Weekday","Weekend","Other / unassigned"];
    const avg=(v,n)=>n?(v/n).toFixed(2)+"d":"—", pct=(v,n)=>n?(100*v/n).toFixed(1)+"%":"—";
    const kpis=[["Completed records",fmtInt(all.count)],["Same-day resolution",pct(all.same,all.nh)],["Average investigation",avg(all.hold,all.nh)],["Unassigned / other",fmtInt(done.filter(r=>shiftGroup(r)===groups[2]).length)]];
    document.getElementById("shiftIntelKpis").innerHTML=kpis.map(([k,v])=>`<div class="cause-panel"><small>${k}</small><strong>${v}</strong></div>`).join("");
    shiftLinks=groups.map(label=>({type:"group",label}));
    document.getElementById("shiftIntelCards").innerHTML=groups.map((g,i)=>{const a=shiftAggregate(done.filter(r=>shiftGroup(r)===g));return `<article class="cause-panel shift-intel-card"><small>RECORDED SHIFT GROUP</small><h2>${g}</h2><div class="shift-intel-number">${fmtInt(a.count)}</div><small>${pct(a.count,all.count)} of completed records</small><div class="sh-track"><div class="sh-fill" style="width:${all.count?100*a.count/all.count:0}%"></div></div><div class="cause-metrics"><div><small>Same-day resolution</small><strong>${pct(a.same,a.nh)}</strong><small>${a.nh} valid intervals</small></div><div><small>Avg transit</small><strong>${avg(a.transit,a.nt)}</strong><small>${a.nt} valid intervals</small></div><div><small>Avg investigation</small><strong>${avg(a.hold,a.nh)}</strong></div><div><small>Avg total journey</small><strong>${avg(a.journey,a.nj)}</strong><small>${a.nj} valid journeys</small></div></div><small>Investigation aging · calendar days</small><div class="shift-bands">${a.bands.map((v,k)=>`<div><small>${["0d","1–2d","3–5d","6+d"][k]}</small><b>${v}</b></div>`).join("")}</div><small>${a.count-a.nh} unavailable intervals · ${a.long} valid journeys over 5 days</small><button class="case-open" data-shift-link="${i}" ${a.count?'':'disabled'}>View matching RX cases →</button></article>`}).join("");
    const labels=[...new Set(done.map(shiftLabel))].sort();
    document.getElementById("shiftIntelRows").innerHTML=labels.map(label=>{const a=shiftAggregate(done.filter(r=>shiftLabel(r)===label)),i=shiftLinks.push({type:"label",label})-1;return `<tr><td>${esc(label)}</td><td>${a.count}</td><td>${pct(a.count,all.count)}</td><td>${pct(a.same,a.nh)}</td><td>${avg(a.transit,a.nt)}</td><td>${avg(a.hold,a.nh)}</td><td><button class="case-open" data-shift-link="${i}">Inspect cases</button></td></tr>`}).join("")||'<tr><td colspan="7">No completed records in this report.</td></tr>';
  }
  document.getElementById("shiftPanel").addEventListener("click",e=>{const b=e.target.closest("[data-shift-link]");if(!b)return;exactCaseShift=shiftLinks[Number(b.dataset.shiftLink)];exactCaseReason=null;document.getElementById("caseSearch").value="";document.getElementById("caseStatus").value="complete";document.getElementById("historyBand").value="all";casePage=0;renderCases();switchMainTab("cases");});
  document.getElementById("caseShiftClear").addEventListener("click",()=>{exactCaseShift=null;casePage=0;renderCases();});
  function renderShifts(rows) {
    const wrap = document.getElementById("shiftStatsWrap");
    if (!wrap) return;
    if (!rows.length) {
      wrap.innerHTML = `<div class="empty-state">No shift data</div>`;
      return;
    }
    const max = Math.max(...rows.map(r => safe(r.count)));
    wrap.innerHTML = rows.map(r => {
      const rawShift = String(r.shift || "").trim();
      const isError = !rawShift || rawShift === "#VALUE!" || rawShift.toUpperCase() === "ERROR";
      const shiftLabel = isError ? "Unassigned / Data Error" : rawShift;
      const shiftClass = isError ? "shift-error" :
        /weekend/i.test(rawShift) ? "shift-weekend" : "shift-weekday";

      return `
      <div class="shift-row ${shiftClass}">
        <div class="shift-head">
          <div class="shift-avatar">${isError ? "!" : /weekend/i.test(rawShift) ? "▦" : "●"}</div>
          <div>
            <div class="sh-name">${esc(shiftLabel)}</div>
            <div class="shift-count"><span>${fmtInt(r.count)}</span> Investigations</div>
          </div>
        </div>

        <div class="shift-performance-main">
          <div class="shift-percent">${fmtDec(r.percent,1)}% <span>of evaluated</span></div>
          <div class="sh-track">
            <div class="sh-fill" style="width:${max ? Math.round(safe(r.count)/max*100) : 0}%"></div>
          </div>
          <div class="shift-mini-grid">
            <div><span>Same Day</span><b>${fmtDec(r.sameDayPercent,1)}%</b></div>
            <div><span>Prior Day</span><b>${fmtDec(r.priorDayPercent,1)}%</b></div>
            <div><span>Avg Delay</span><b>${fmtDec(r.avgDelay,2)}d</b></div>
            <div><span>Avg Investigation</span><b>${fmtDec(r.avgInvestigationDays,2)}d</b></div>
          </div>
        </div>
      </div>`;
    }).join("");
  }

  /* ── PILLS ── */
  function renderPills(target, rows, total) {
    const wrap = document.getElementById(target);
    if (!wrap) return;
    if (!rows?.length) {
      wrap.innerHTML = `<div class="empty-state" style="padding:16px 22px;">No data available</div>`;
      return;
    }
    const max = rows[0]?.count || 1;
    wrap.innerHTML = rows.map((item, i) => {
      const pct = total ? (safe(item.count) / safe(total)) * 100 : 0;
      return `
        <div class="pill">
          <div class="pill-rank">${i + 1}</div>
          <div class="pill-name">${esc(item.name)}</div>
          <div class="pill-track">
            <div class="pill-fill" style="width:${(safe(item.count)/max*100).toFixed(1)}%"></div>
          </div>
          <div class="pill-pct">${pct.toFixed(1)}%</div>
          <div class="pill-cnt">${fmtInt(item.count)}</div>
        </div>`;
    }).join("");
  }

  /* ── DELAY ── */
  function applyDelayFilter(rows) {
    return (rows || []).filter(r => {
      const v = safe(r.daysToArrive);
      if (delayFilter === "1-2") return v >= 1 && v <= 2;
      if (delayFilter === "3-5") return v >  2 && v <= 5;
      if (delayFilter === "5+")  return v >  5;
      return true;
    });
  }

  function renderDelay(d) {
    const rows = applyDelayFilter(d.delayRows || []);
    let b12 = 0, b35 = 0, b5p = 0;
    rows.forEach(r => {
      const v = safe(r.daysToArrive);
      if      (v >= 1 && v <= 2) b12++;
      else if (v >  2 && v <= 5) b35++;
      else if (v >  5)           b5p++;
    });
    set("bucket-1-2",   b12);
    set("bucket-3-5",   b35);
    set("bucket-5plus", b5p);

    /* by dept */
    const map = {};
    rows.forEach(r => {
      const k = r.sentBack || "Unknown";
      const v = safe(r.daysToArrive);
      if (!map[k]) map[k] = { count: 0, total: 0, max: 0 };
      map[k].count++;
      map[k].total += v;
      if (v > map[k].max) map[k].max = v;
    });
    const dept = Object.entries(map)
      .map(([k, v]) => ({ name: k, count: v.count, avg: (v.total/v.count).toFixed(1), max: v.max.toFixed(1) }))
      .sort((a, b) => b.count - a.count);

    const dw = document.getElementById("delayByDept");
    if (dw) {
      if (!dept.length) {
        dw.innerHTML = `<div class="empty-state" style="padding:16px 22px;">No delay data</div>`;
      } else {
        const mx = dept[0].count;
        dw.innerHTML = dept.map((r, i) => `
          <div class="pill">
            <div class="pill-rank">${i + 1}</div>
            <div class="pill-name">${esc(r.name)}</div>
            <div class="pill-track">
              <div class="pill-fill" style="width:${Math.round(r.count/mx*100)}%"></div>
            </div>
            <div class="pill-pct" style="min-width:120px;text-align:right;font-size:10px;">
              avg ${r.avg}d &nbsp;·&nbsp; max ${r.max}d
            </div>
            <div class="pill-cnt">${fmtInt(r.count)}</div>
          </div>`).join("");
      }
    }

    /* timeline table */
    const tbody = document.getElementById("delayTableBody");
    if (tbody) {
      const sorted = [...rows].sort((a, b) => safe(b.daysToArrive) - safe(a.daysToArrive));
      const grps = { "1-2": [], "3-5": [], "5+": [] };
      sorted.forEach(r => {
        const v = safe(r.daysToArrive);
        if      (v >= 1 && v <= 2) grps["1-2"].push(r);
        else if (v >  2 && v <= 5) grps["3-5"].push(r);
        else if (v >  5)           grps["5+"].push(r);
      });

      let html = "";
      Object.entries(grps).forEach(([range, list]) => {
        if (!list.length) return;
        const id  = `grp-${range.replace("+","p").replace("-","")}`;
        const col = range === "5+" ? "#ff4d6a" : range === "3-5" ? "#f5a623" : "#00e87a";
        html += `
          <tr class="grp-hdr-row" data-target="${id}">
            <td colspan="5">
              <span class="tog">▶</span>${range} days (${list.length})
            </td>
          </tr>`;
        html += list.map(r => {
          const v   = safe(r.daysToArrive);
          const cls = v > 5 ? "hi" : v >= 3 ? "mid" : "low";
          return `
            <tr class="grp-row ${id}" style="display:none;">
              <td>${esc(r.rx)}</td>
              <td>${esc(r.sentBack)}</td>
              <td>${esc(r.scanDate)}</td>
              <td>${esc(r.arrived)}</td>
              <td><span class="dbadge ${cls}">${v}d</span></td>
            </tr>`;
        }).join("");
      });

      tbody.innerHTML = html || `
        <tr><td colspan="5" style="color:#1e1e1e;padding:14px 22px;font-size:12px;">
          No delay records
        </td></tr>`;

      document.querySelectorAll(".grp-hdr-row").forEach(h => {
        h.onclick = () => {
          const gRows = document.querySelectorAll("." + h.dataset.target);
          const icon  = h.querySelector(".tog");
          const open  = gRows[0]?.style.display !== "none";
          gRows.forEach(r => { r.style.display = open ? "none" : "table-row"; });
          if (icon) icon.textContent = open ? "▶" : "▼";
        };
      });
    }
  }


  /* ── COMMAND INTELLIGENCE OVERVIEW ── */
  function renderIntelligenceOverview(d) {
    renderReturnedSummary(d);
    renderDelaySummaryCompact(d);
    renderMiniTrend(d);
    renderJourneySummary(d);
  }

  function renderReturnedSummary(d) {
    const rows = (d.sentBackTop10 || []).slice(0, 4);
    const total = rows.reduce((sum, r) => sum + safe(r.count), 0) || safe(d.evaluated) || safe(d.total);
    set("returnedTotal", fmtInt(total));

    const colors = ["#16a7ff", "#9b51e0", "#35d17b", "#f5a623"];
    const sumTop = rows.reduce((sum, r) => sum + safe(r.count), 0);
    let cursor = 0;
    const stops = [];
    rows.forEach((r, i) => {
      const pct = sumTop ? (safe(r.count) / sumTop) * 100 : 0;
      stops.push(`${colors[i]} ${cursor.toFixed(1)}% ${(cursor + pct).toFixed(1)}%`);
      cursor += pct;
    });

    const donut = document.getElementById("returnedDonut");
    if (donut) {
      donut.style.background = stops.length
        ? `conic-gradient(${stops.join(",")})`
        : "conic-gradient(#16324a 0 100%)";
    }

    const legend = document.getElementById("returnedLegend");
    if (legend) {
      legend.innerHTML = rows.map((r, i) => {
        const pct = total ? safe(r.count) / total * 100 : 0;
        return `<div class="intel-leg-row">
          <i style="background:${colors[i]}"></i>
          <span>${esc(r.name)}</span>
          <b>${pct.toFixed(1)}%</b>
          <em>${fmtInt(r.count)}</em>
        </div>`;
      }).join("");
    }
  }

  function renderDelaySummaryCompact(d) {
    const rows = d.delayRows || [];
    let b12 = 0, b35 = 0, b5p = 0;
    rows.forEach(r => {
      const v = safe(r.daysToArrive);
      if (v >= 1 && v <= 2) b12++;
      else if (v > 2 && v <= 5) b35++;
      else if (v > 5) b5p++;
    });
    const total = b12 + b35 + b5p;
    const pct = v => total ? (v / total * 100) : 0;

    set("delayTotal", fmtInt(total));
    set("compactDelay12", fmtInt(b12));
    set("compactDelay35", fmtInt(b35));
    set("compactDelay5p", fmtInt(b5p));
    set("compactDelay12Pct", pct(b12).toFixed(1) + "%");
    set("compactDelay35Pct", pct(b35).toFixed(1) + "%");
    set("compactDelay5pPct", pct(b5p).toFixed(1) + "%");

    const ring = document.getElementById("delayDonut");
    if (ring) {
      const p1 = pct(b12);
      const p2 = p1 + pct(b35);
      ring.style.background = `conic-gradient(
        #26db76 0 ${p1}%,
        #f5a623 ${p1}% ${p2}%,
        #ff4d6a ${p2}% 100%
      )`;
    }
  }

  function trendMapFromRows(rows) {
    const map = {};
    (rows || []).forEach(r => {
      if (!r.scanDate) return;
      const p = String(r.scanDate).split("/");
      if (p.length !== 3) return;
      const key = `${p[2]}-${p[0].padStart(2,"0")}-${p[1].padStart(2,"0")}`;
      map[key] = (map[key] || 0) + 1;
    });
    return map;
  }

  function renderMiniTrend(d) {
    const scan = trendMapFromRows(d.rows || []);
    const arrive = d.trend || {};
    const evaluated = d.evaluatedTrend || {};
    const keys = [...new Set([
      ...Object.keys(scan), ...Object.keys(arrive), ...Object.keys(evaluated)
    ])].sort().slice(-12);

    const wrap = document.getElementById("miniTrendBars");
    if (!wrap) return;
    if (!keys.length) {
      wrap.innerHTML = `<div class="mini-empty">No trend data</div>`;
      return;
    }

    const max = Math.max(1, ...keys.flatMap(k => [
      safe(scan[k]), safe(arrive[k]), safe(evaluated[k])
    ]));

    wrap.innerHTML = keys.map(k => `
      <div class="mini-day" title="${esc(k)}">
        <div class="mini-bar-group">
          <i class="scan" style="height:${Math.max(3, safe(scan[k])/max*100)}%"></i>
          <i class="arrive" style="height:${Math.max(3, safe(arrive[k])/max*100)}%"></i>
          <i class="eval" style="height:${Math.max(3, safe(evaluated[k])/max*100)}%"></i>
        </div>
        <span>${k.slice(5).replace("-","/")}</span>
      </div>
    `).join("");
  }

  function renderJourneySummary(d) {
    const rows = (d.rows || []).filter(r => r.scanDate || r.arrived || r.completed);
    const arrived = rows.filter(r => r.arrived).length;
    const resolved = rows.filter(r => r.completed).length;
    set("miniJourneyScan", fmtInt(rows.filter(r => r.scanDate).length));
    set("miniJourneyArrived", fmtInt(arrived));
    set("miniJourneyResolved", fmtInt(resolved));
    set("miniJourneyAvg", `${fmtDec(d.avgInvestigationDays)}d`);
  }

  /* ── CHARTS ── */
  function renderChart(canvasId, key, trendObj, color, bg) {
    const canvas = document.getElementById(canvasId);
    if (!canvas) return;

    const entries = Object.entries(trendObj)
      .sort((a, b) => a[0].localeCompare(b[0]))
      .slice(-45);
    if (!entries.length) return;

    const labels = entries.map(e => {
      const [, m, d] = e[0].split("-");
      return `${m}/${d}`;
    });
    const values = entries.map(e => e[1]);

    const prev = key === "arrival" ? chartArrival : key === "scan" ? chartScan : chartEvaluated;
    if (prev) { prev.destroy(); }

    const cfg = {
      type: "bar",
      data: {
        labels,
        datasets: [{
          data:            values,
          backgroundColor: bg,
          borderColor:     color,
          borderWidth:     1,
          borderRadius:    2,
          borderSkipped:   "bottom",
          barPercentage:   0.85,
          categoryPercentage: 0.9
        }]
      },
      options: {
        animation: motionEnabled() ? {duration: 1000, easing: "easeOutQuart"} : false,
        responsive:          true,
        maintainAspectRatio: false,
        plugins: {
          legend: { display: false },
          tooltip: {
            backgroundColor: getComputedStyle(document.documentElement).getPropertyValue("--surface").trim(),
            borderColor:     getComputedStyle(document.documentElement).getPropertyValue("--border").trim(),
            borderWidth:     1,
            titleColor:      color,
            bodyColor:       getComputedStyle(document.documentElement).getPropertyValue("--t-mid").trim(),
            titleFont:       { size: 10, weight: "700" },
            bodyFont:        { size: 11, weight: "700" },
            callbacks: {
              title: items => entries[items[0].dataIndex][0],
              label: item  => ` ${item.raw} records`
            }
          }
        },
        scales: {
          x: {
            ticks: { color: getComputedStyle(document.documentElement).getPropertyValue("--t-mid").trim(), font: { size: 9, weight: "600" }, maxTicksLimit: 12, maxRotation: 0, autoSkip: true },
            grid:  { color: getComputedStyle(document.documentElement).getPropertyValue("--border").trim() },
            border:{ color: getComputedStyle(document.documentElement).getPropertyValue("--border").trim() }
          },
          y: {
            ticks:       { color: getComputedStyle(document.documentElement).getPropertyValue("--t-mid").trim(), font: { size: 9, weight: "600" } },
            grid:        { color: getComputedStyle(document.documentElement).getPropertyValue("--border").trim() },
            border:      { color: getComputedStyle(document.documentElement).getPropertyValue("--border").trim() },
            beginAtZero: true
          }
        }
      }
    };

    if (typeof Chart === "undefined") return;
    const inst = new Chart(canvas, cfg);
    if (key === "arrival")   chartArrival   = inst;
    else if (key === "scan") chartScan      = inst;
    else                     chartEvaluated = inst;
  }

  /* ── TABS ── */
  function switchMainTab(tab) {
    const changedWorkspace = currentTab !== tab;
    currentTab = tab;
    const titles = {reasons:"Investigation Overview",cases:"RX Case Center",root:"Root Cause Intelligence",shifts:"Shift Performance",trend:"Trends & History",pipeline:"Job Journey",sent:"Return Destinations",delay:"Arrival Delay",reports:"Management Reports",recovery:"Recovery Simulator"};
    set("workspaceTitle",titles[tab] || "Investigation");
    document.querySelectorAll("[data-workspace]").forEach(b=>{const selected=b.dataset.workspace===tab || (b.dataset.workspace==="root" && ["sent","delay"].includes(tab));b.classList.toggle("active",selected);b.setAttribute("aria-current",selected?"page":"false");});
    document.querySelectorAll("[data-overview]").forEach(el=>el.hidden=tab!=="reasons");
    const shiftPanel=document.getElementById("shiftPanel"); shiftPanel.hidden=tab!=="shifts"; if(tab==="shifts")shiftPanel.classList.add("open");
    document.getElementById("casesView").style.display=tab==="cases"?"block":"none";
    document.getElementById("rootView").style.display=tab==="root"?"block":"none";
    document.getElementById("insHeader").style.display=["cases","root","shifts","reports","recovery"].includes(tab)?"none":"flex";
    const views = {
      reasons:  document.getElementById("reasonsView"),
      sent:     document.getElementById("sentBackView"),
      delay:    document.getElementById("delayView"),
      trend:    document.getElementById("trendView"),
      pipeline: document.getElementById("pipelineView")
    };
    Object.entries(views).forEach(([k, el]) => {
      if (el) el.style.display = k === tab ? "block" : "none";
    });
    document.getElementById("tabReasons")?.classList.toggle("active",   tab === "reasons");
    document.getElementById("tabSentBack")?.classList.toggle("active",  tab === "sent");
    document.getElementById("tabDelay")?.classList.toggle("active",     tab === "delay");
    document.getElementById("tabTrend")?.classList.toggle("active",     tab === "trend");
    document.getElementById("tabPipeline")?.classList.toggle("active",  tab === "pipeline");

    if (tab === "trend") {
      setTimeout(() => {
        if (!lastData || currentTab !== "trend") return;

        // Build scan trend from rows (col D) since API doesn't send it separately
        const scanTrend = {};
        (lastData.rows || []).forEach(r => {
          if (!r.scanDate) return;
          // scanDate comes as MM/dd/yyyy — convert to yyyy-MM-dd for sorting
          const parts = r.scanDate.split("/");
          if (parts.length === 3) {
            const key = `${parts[2]}-${parts[0].padStart(2,"0")}-${parts[1].padStart(2,"0")}`;
            scanTrend[key] = (scanTrend[key] || 0) + 1;
          }
        });

        renderChart("scanTrendChart",      "scan",     scanTrend,                    getComputedStyle(document.documentElement).getPropertyValue("--accent").trim(), "rgba(96,165,250,.15)");
        renderChart("arrivalTrendChart",   "arrival",  lastData.trend          || {}, "#00e87a", "rgba(0,232,122,.18)");
        renderChart("evaluatedTrendChart", "evaluated",lastData.evaluatedTrend || {}, "#f5a623", "rgba(245,166,35,.18)");
      }, 80);
    }
    if (tab === "cases") { renderAging(); if(backlogState === "idle") loadBacklog(); }
    if (tab === "pipeline" && lastData) renderPipeline(lastData);
    document.getElementById("reportsView").hidden=tab!=="reports";
    document.querySelector(".insights-wrap").hidden=["reports","recovery"].includes(tab);
    document.getElementById("recoveryView").hidden=tab!=="recovery";
    if(tab==="recovery"){renderRecovery(); if(backlogState==="idle"||backlogState==="error")loadBacklog();}
    if(tab==="reports" && (reportState==="idle"||reportState==="error")) loadReports();
    if(changedWorkspace){const ids={cases:"casesView",root:"rootView",shifts:"shiftPanel",trend:"trendView",pipeline:"pipelineView",reports:"reportsView",recovery:"recoveryView",reasons:"reasonsView",sent:"sentBackView",delay:"delayView"};const target=document.getElementById(ids[tab]);if(target)replayEntrance(target);if(tab==="reasons"){replayEntrance(document.querySelector(".hero-row"));replayEntrance(document.querySelector(".intel-overview-grid"));}}
  }

  function switchDelayTab(tab) {
    document.getElementById("delaySummaryView").style.display = tab === "summary" ? "block" : "none";
    document.getElementById("delayDeptView").style.display    = tab === "dept"    ? "block" : "none";
    document.getElementById("delayTableView").style.display   = tab === "table"   ? "block" : "none";
    document.getElementById("delayTabSummary")?.classList.toggle("active", tab === "summary");
    document.getElementById("delayTabDept")?.classList.toggle("active",    tab === "dept");
    document.getElementById("delayTabTable")?.classList.toggle("active",   tab === "table");
  }


  document.addEventListener("click", (e) => {
    const btn = e.target.closest("[data-open-tab]");
    if (!btn) return;
    switchMainTab(btn.dataset.openTab);
  });

  document.querySelectorAll("[data-workspace]").forEach(b=>b.addEventListener("click",()=>switchMainTab(b.dataset.workspace)));
  document.getElementById("opsRefresh").addEventListener("click",load);
  ["historyMode","historyBand","historySort"].forEach(id=>document.getElementById(id).addEventListener("change",()=>{casePage=0;renderCases();}));
  document.getElementById("historyCards").addEventListener("click",e=>{const b=e.target.closest("[data-history]");if(b){const f=document.getElementById("historyBand");f.value=f.value===b.dataset.history?"all":b.dataset.history;casePage=0;renderCases();}});
  ["causeSearch","causeSort"].forEach(id=>document.getElementById(id).addEventListener(id==="causeSearch"?"input":"change",id==="causeSearch"?debounce(renderCauses):renderCauses));
  document.getElementById("causeRank").addEventListener("click",e=>{const b=e.target.closest("[data-cause]");if(b){causeSelection=causeGroups[Number(b.dataset.cause)].key;renderCauses();}});
  document.getElementById("causeDetail").addEventListener("click",e=>{if(e.target.closest("#causeOpenCases")){exactCaseShift=null;exactCaseReason=causeSelection;document.getElementById("caseSearch").value="";document.getElementById("caseStatus").value="complete";document.getElementById("historyBand").value="all";casePage=0;renderCases();switchMainTab("cases");}});
  document.getElementById("caseReasonClear").addEventListener("click",()=>{exactCaseReason=null;casePage=0;renderCases();});
  document.getElementById("caseSearch").addEventListener("input",debounce(()=>{casePage=0;renderCases();}));
  document.getElementById("caseStatus").addEventListener("change",()=>{casePage=0;renderCases();});
  document.getElementById("casePrev").addEventListener("click",()=>{casePage--;renderCases();});
  document.getElementById("caseNext").addEventListener("click",()=>{casePage++;renderCases();});
  document.getElementById("caseRows").addEventListener("click",e=>{const b=e.target.closest("[data-case]");if(b)inspectCase(caseResults[Number(b.dataset.case)]);});
  /* ── EVENTS ── */
  document.getElementById("tabReasons")?.addEventListener("click",   () => switchMainTab("reasons"));
  document.getElementById("tabSentBack")?.addEventListener("click",  () => switchMainTab("sent"));
  document.getElementById("tabDelay")?.addEventListener("click",     () => switchMainTab("delay"));
  document.getElementById("tabTrend")?.addEventListener("click",     () => switchMainTab("trend"));
  document.getElementById("tabPipeline")?.addEventListener("click",  () => switchMainTab("pipeline"));

  document.getElementById("delayTabSummary")?.addEventListener("click", () => switchDelayTab("summary"));
  document.getElementById("delayTabDept")?.addEventListener("click",    () => switchDelayTab("dept"));
  document.getElementById("delayTabTable")?.addEventListener("click",   () => switchDelayTab("table"));

  document.querySelectorAll(".delay-filter").forEach(el => {
    el.addEventListener("click", () => {
      const sel = el.dataset.range;
      delayFilter = delayFilter === sel ? "all" : sel;
      document.querySelectorAll(".delay-filter").forEach(x => x.classList.remove("active"));
      if (delayFilter !== "all") el.classList.add("active");
      if (lastData) renderDelay(lastData);
    });
  });

  document.getElementById("dateFilter")?.addEventListener("change", load);

  document.getElementById("clearDate")?.addEventListener("click", () => {
    const df = document.getElementById("dateFilter");
    if (df) df.value = "";
    load();
  });

  document.querySelectorAll(".fb-yr").forEach(btn => {
    btn.addEventListener("click", () => {
      currentYear = btn.dataset.year;
      document.querySelectorAll(".fb-yr").forEach(b => b.classList.remove("active"));
      btn.classList.add("active");
      const df = document.getElementById("dateFilter");
      if (df) df.value = "";
      load();
    });
  });

  /* ── PIPELINE ── */
  function daysBetween(a,b) {
    const x=calendarSerial(a),y=calendarSerial(b);
    return x===null||y===null||y<x?null:y-x;
  }

  function gapBadge(days) {
    if (days === null || days === undefined) return `<span class="dt-cell">—</span>`;
    const cls = days <= 1 ? "gbadge gbadge-ok" : days <= 3 ? "gbadge gbadge-warn" : "gbadge gbadge-bad";
    return `<span class="${cls}">${days}d</span>`;
  }

  function renderPipeline(d) {
    // Use rows that match current filter window (same rows shown in other tabs)
    const rows = (d.rows || []).filter(r => r.scanDate && r.arrived);
    if (!rows.length) {
      const tbody = document.getElementById("pipelineTableBody");
      if (tbody) tbody.innerHTML = `<tr><td colspan="8" class="pipe-empty">No journey data available</td></tr>`;
      return;
    }

    let totalScan = 0, countScan = 0, totalHold = 0, countHold = 0, maxTotal = 0;

    const processed = rows.map(r => {
      const scanGap = daysBetween(r.scanDate, r.arrived);

      // Compute hold from arrived→completed dates — most accurate
      // Fall back to col G if dates unavailable
      let holdDays = null;
      if (r.arrived && r.completed) {
        holdDays = daysBetween(r.arrived, r.completed);
      } else if (r.duration !== null && r.duration !== "" && r.duration !== undefined) {
        holdDays = Math.round(Number(r.duration));
      }

      if (scanGap  !== null) { totalScan += scanGap;  countScan++; }
      if (holdDays !== null) { totalHold += holdDays; countHold++; }

      const tot = (scanGap || 0) + (holdDays || 0);
      if (tot > maxTotal) maxTotal = tot;
      return { ...r, scanGap, holdDays, tot };
    });

    const set = (id, v) => { const el = document.getElementById(id); if (el) el.textContent = v; };
    set("pipeTotal",     fmtInt(rows.length));
    set("pipeArrived",   fmtInt(rows.filter(r => r.arrived).length));
    set("pipeCompleted", fmtInt(rows.filter(r => r.completed).length));
    set("pipeGap1", countScan >= 0 ? `${(countScan ? totalScan/countScan : 0).toFixed(1)}d avg` : "—");
    set("pipeGap2", countHold >= 0 ? `${(countHold ? totalHold/countHold : 0).toFixed(1)}d avg` : "—");

    // Show most recent 60 rows sorted newest first
    const tbody = document.getElementById("pipelineTableBody");
    if (!tbody) return;

    const display = [...processed].sort((a, b) => {
      const da = new Date(a.arrived || a.scanDate || "");
      const db = new Date(b.arrived || b.scanDate || "");
      return db - da;
    }).slice(0, 60);
    const mx = maxTotal || 10;

    tbody.innerHTML = display.map(r => {
      const sg = r.scanGap, hd = r.holdDays;
      const scanW  = Math.max(sg  !== null ? Math.round(sg  / mx * 80) : 5, 5);
      const holdW  = Math.max(hd  !== null ? Math.round(hd  / mx * 80) : 5, 5);
      const restW  = Math.max(100 - scanW - holdW - 4, 0);

      return `
        <tr>
          <td><span class="rx-cell">${esc(r.rx)}</span></td>
          <td><span class="sent-cell">${esc(r.sentBack || "—")}</span></td>
          <td><span class="dt-cell">${esc(r.scanDate || "—")}</span></td>
          <td>${gapBadge(sg)}</td>
          <td><span class="dt-cell">${esc(r.arrived || "—")}</span></td>
          <td>${gapBadge(hd)}</td>
          <td><span class="dt-cell">${esc(r.completed || "—")}</span></td>
          <td>
            <div class="jbar">
              <div class="jbar-scan" style="width:${scanW}%">${sg !== null ? sg + "d" : ""}</div>
              <div class="jbar-marker"></div>
              <div class="jbar-hold" style="width:${holdW}%">${hd !== null ? hd + "d" : ""}</div>
            </div>
          </td>
        </tr>`;
    }).join("");
  }


  // Management reporting uses independent all-time rows so events crossing a year boundary are retained.
  let reportData=null, reportState="idle", reportSeq=0, reportSnapshot=null, reportReceived="";
  const reportEl=id=>document.getElementById(id);
  const isoDay=n=>new Date(n*86400000).toISOString().slice(0,10);
  function reportWindow(day,mode){const start=mode==="weekly"?day-((new Date(day*86400000).getUTCDay()+6)%7):day;return {start,end:start+(mode==="weekly"?6:0)};}
  function reportSummary(rows,start,end){
    const days=Array.from({length:end-start+1},(_,i)=>({date:isoDay(start+i),scan:0,arrival:0,completed:0,sum:0,n:0}));
    const reasons=new Map(),destinations=new Map(),shifts=new Map();let sum=0,n=0,same=0,transit=0,nt=0;
    const add=(map,label)=>{label=String(label||"Unrecorded");map.set(label,(map.get(label)||0)+1);};
    const inRange=x=>x!==null&&x>=start&&x<=end;
    for(const r of rows){const a=calendarSerial(r.scanDate),b=calendarSerial(r.arrived),c=calendarSerial(r.completed);
      if(inRange(a))days[a-start].scan++;
      if(inRange(b))days[b-start].arrival++;
      if(!inRange(c))continue;
      const d=days[c-start];d.completed++;add(reasons,r.reason);add(destinations,r.sentBack);add(shifts,r.shift);
      if(b!==null&&c>=b){const v=c-b;sum+=v;n++;same+=Number(v===0);d.sum+=v;d.n++;}
      if(a!==null&&b!==null&&b>=a){transit+=b-a;nt++;}
    }
    const totals=days.reduce((a,d)=>({scan:a.scan+d.scan,arrival:a.arrival+d.arrival,completed:a.completed+d.completed}),{scan:0,arrival:0,completed:0});
    return {days,totals,sum,n,same,transit,nt,reasons,destinations,shifts};
  }
  async function loadReports(){const seq=++reportSeq;reportState="loading";renderReports();try{const d=await readTracker(`${API_URL}?date=all&year=all`);if(d.error||!Array.isArray(d.rows)||d.selectedDate!=="all")throw Error("Invalid all-time response");if(seq!==reportSeq)return;reportData=d.rows;reportReceived=new Date().toLocaleString("en-US",{timeZone:"America/New_York"});reportState="ready";}catch(e){if(seq!==reportSeq)return;reportState="error";console.error("Management report read failed",e);}renderReports();}
  function renderReports(){const input=reportEl("reportDate");const day=Date.parse(input.value+"T00:00:00Z")/86400000;const ready=reportState==="ready";reportEl("reportExport").disabled=!ready;reportEl("reportPrint").disabled=!ready;
    set("reportStatus",ready?`Tracker response received ${reportReceived} ET · independent of global report filters`:reportState==="loading"?"Loading tracker records…":reportState==="error"?"Refresh failed · previous snapshot, if available":"Waiting for report data");
    if(!Number.isFinite(day)||!reportData){reportSnapshot=null;reportEl("reportExport").disabled=true;reportEl("reportPrint").disabled=true;for(const id of ["reportPeriod","reportKpis","reportFlow","reportReasons","reportDestinations","reportShifts","reportRows"])reportEl(id).textContent="";return;}
    const {start,end}=reportWindow(day,reportEl("reportMode").value);const q=reportSummary(reportData,start,end);reportSnapshot={...q,start,end};set("reportPeriod",start===end?isoDay(start):`${isoDay(start)} — ${isoDay(end)}`);
    const avg=(s,n)=>n?`${(s/n).toFixed(2)}d`:"—";const pct=(n,d)=>d?`${(100*n/d).toFixed(1)}%`:"—";
    const kpis=[["Previous scans",fmtInt(q.totals.scan)],["Arrivals",fmtInt(q.totals.arrival)],["Completed",fmtInt(q.totals.completed)],["Avg investigation",avg(q.sum,q.n)],["Same-day resolution",pct(q.same,q.n)],["Avg transit · completed",avg(q.transit,q.nt)]];
    reportEl("reportKpis").innerHTML=kpis.map(([k,v])=>`<div class="cause-panel"><small>${k}</small><strong>${v}</strong></div>`).join("");
    const max=Math.max(1,...q.days.flatMap(d=>[d.scan,d.arrival,d.completed]));reportEl("reportFlow").innerHTML=q.days.map(d=>`<div class="report-day"><b>${d.date}</b>${[["Scan",d.scan,"#60a5fa"],["Arrival",d.arrival,"#79e9d7"],["Completed",d.completed,"#f4b84b"]].map(([label,v,c])=>`<div class="report-bar"><span>${label}</span><i><em style="width:${v/max*100}%;background:${c}"></em></i><b>${v}</b></div>`).join("")}</div>`).join("");
    for(const [id,map] of [["reportReasons",q.reasons],["reportDestinations",q.destinations],["reportShifts",q.shifts]])reportEl(id).innerHTML=[...map].sort((a,b)=>b[1]-a[1]).slice(0,10).map(([k,v])=>`<div class="report-rank"><span>${esc(k)}</span><b>${v} · ${pct(v,q.totals.completed)}</b></div>`).join("")||"<p>No completed cases in this period.</p>";
    reportEl("reportRows").innerHTML=q.days.map(d=>`<tr><td>${d.date}</td><td>${d.scan}</td><td>${d.arrival}</td><td>${d.completed}</td><td>${avg(d.sum,d.n)}</td></tr>`).join("");
  }
  reportEl("reportDate").value=isoDay(todaySerial());
  ["reportMode","reportDate"].forEach(id=>reportEl(id).addEventListener("change",renderReports));
  for(const [id,sign] of [["reportPrev",-1],["reportNext",1]])reportEl(id).addEventListener("click",()=>{const d=Date.parse(reportEl("reportDate").value+"T00:00:00Z")/86400000;if(Number.isFinite(d)){reportEl("reportDate").value=isoDay(d+sign*(reportEl("reportMode").value==="weekly"?7:1));renderReports();}});
  reportEl("reportRefresh").addEventListener("click",loadReports);
  reportEl("reportExport").addEventListener("click",()=>{if(reportState!=="ready"||!reportSnapshot)return;const q=reportSnapshot;const csv=[["Date","Previous scans","Arrivals","Completed","Avg investigation days","Valid investigation intervals"],...q.days.map(d=>[d.date,d.scan,d.arrival,d.completed,d.n?(d.sum/d.n).toFixed(2):"",d.n])].map(r=>r.join(",")).join("\r\n");const url=URL.createObjectURL(new Blob([csv],{type:"text/csv;charset=utf-8"}));const a=document.createElement("a");a.href=url;a.download=`Investigation_Report_${isoDay(q.start)}_${isoDay(q.end)}.csv`;a.click();setTimeout(()=>URL.revokeObjectURL(url),1000);});
  reportEl("reportPrint").addEventListener("click",()=>{if(reportState==="ready"&&reportSnapshot)window.print();});

  // V1.5: independent scenario, never writes to the tracker.
  function recoveryPlan(start,staff,rate,hours,incoming,days){
    const capacity=Math.floor(staff*rate*hours), rows=[]; let remaining=start, cleared=start===0?0:null;
    for(let day=1;day<=days;day++){const opening=remaining, done=Math.min(opening+incoming,capacity);remaining=opening+incoming-done;rows.push({day,opening,incoming,done,remaining});if(remaining===0&&cleared===null)cleared=day;}
    return {capacity,rows,remaining,cleared,net:capacity-incoming};
  }
  function renderRecovery(){
    const el=id=>document.getElementById(id); if(!el("recSource"))return;
    const ready=backlogState==="ready"&&Array.isArray(backlog), open=ready?backlog.filter(r=>!r.completed):null;
    set("recoveryStatus",ready?"All-time tracker response received · independent of report filters":backlogState==="error"?"Backlog refresh failed · live baseline unavailable": "Waiting for all-time tracker response");
    el("recoveryLive").innerHTML=[["Reported open records",open?.length],["Awaiting arrival",open?.filter(r=>!r.arrived&&r.scanDate).length],["Awaiting evaluation",open?.filter(r=>r.arrived).length]].map(([k,v])=>`<div class="cause-panel"><small>${k}</small><strong>${v==null?"—":fmtInt(v)}</strong></div>`).join("");
    const manual=el("recSource").value==="manual";el("recManual").disabled=!manual;
    const fields=["recStaff","recRate","recHours","recIncoming","recDays",...(manual?["recManual"]:[])];
    const valid=fields.every(id=>el(id).value!==""&&el(id).checkValidity()&&Number.isFinite(Number(el(id).value)));
    const start=manual?Number(el("recManual").value):open?.length;
    if(!valid||start==null){el("recKpis").textContent="";el("recChart").textContent="";el("recRows").textContent="";set("recMessage",!valid?"Enter valid nonnegative assumptions within the specified limits.":"Live backlog unavailable. Refresh or choose a manual scenario.");return;}
    const q=recoveryPlan(start,...["recStaff","recRate","recHours","recIncoming","recDays"].map(id=>Number(el(id).value)));
    el("recKpis").innerHTML=[["Daily capacity",fmtInt(q.capacity)],["Net daily capacity",fmtInt(q.net)],["Ending backlog",fmtInt(q.remaining)],["First zero backlog",q.cleared===0?"Already zero":q.cleared===null?"Not within horizon":`Day ${q.cleared}`]].map(([k,v])=>`<div><small>${k}</small><strong>${v}</strong></div>`).join("");
    set("recMessage",q.net<0?"Incoming workload exceeds capacity; backlog grows.":q.net===0?"Capacity matches arrivals; existing backlog cannot shrink.":"Capacity exceeds incoming workload; backlog can shrink if assumptions hold.");
    const max=Math.max(1,start,...q.rows.map(r=>r.remaining));const points=[{day:0,remaining:start},...q.rows];el("recChart").innerHTML=`<svg viewBox="0 0 600 150" role="img" aria-label="Projected ending backlog by day" style="width:100%;height:auto"><path d="M 20 130 H 580" stroke="#526577" fill="none"/><polyline points="${points.map((r,i)=>`${20+i/(points.length-1)*560},${130-r.remaining/max*110}`).join(" ")}" fill="none" stroke="#79e9d7" stroke-width="3"/><text x="20" y="145" fill="#aabaca" font-size="11">Day 0</text><text x="580" y="145" text-anchor="end" fill="#aabaca" font-size="11">Day ${q.rows.length}</text></svg>`;
    el("recRows").innerHTML=q.rows.map(r=>`<tr><td>${r.day}</td><td>${fmtInt(r.opening)}</td><td>${fmtInt(r.incoming)}</td><td>${fmtInt(r.done)}</td><td>${fmtInt(r.remaining)}</td></tr>`).join("");
  }
  document.getElementById("recoveryRefresh").addEventListener("click",loadBacklog);
  for(const id of ["recSource","recManual","recStaff","recRate","recHours","recIncoming","recDays"])document.getElementById(id).addEventListener("input",renderRecovery);
  document.getElementById("recReset").addEventListener("click",()=>{for(const [id,v] of Object.entries({recSource:"live",recManual:0,recStaff:2,recRate:2,recHours:8,recIncoming:10,recDays:7}))document.getElementById(id).value=v;renderRecovery();});

  /* V1.6: personal overview layout (no API or data persistence) */
  const layoutKey = "IH_OVERVIEW_LAYOUT_V1";
  const layoutNames = {root:"Investigation drivers",returned:"Return destinations",delay:"Arrival delay",trend:"30-day trend",journey:"Job journey"};
  const layoutKeys = Object.keys(layoutNames);
  const layoutGrid = document.querySelector("#reasonsView .intel-overview-grid");
  const layoutNodes = Object.fromEntries(layoutKeys.map(k=>[k,layoutGrid.querySelector(".intel-"+k)]));
  function normalizeLayout(raw) {
    raw = raw && typeof raw === "object" ? raw : {};
    const order = [...new Set((Array.isArray(raw.order)?raw.order:[]).filter(k=>layoutKeys.includes(k)))];
    layoutKeys.forEach(k=>{if(!order.includes(k))order.push(k);});
    const hidden = [...new Set((Array.isArray(raw.hidden)?raw.hidden:[]).filter(k=>layoutKeys.includes(k)))];
    if(hidden.length===layoutKeys.length)hidden.pop();
    const wide = [...new Set((Array.isArray(raw.wide)?raw.wide:[]).filter(k=>layoutKeys.includes(k)))];
    return {order,hidden,wide,columns:["auto","1","2","3"].includes(raw.columns)?raw.columns:"auto",density:raw.density==="compact"?"compact":"comfortable"};
  }
  let layoutPrefs;
  try { layoutPrefs=normalizeLayout(JSON.parse(localStorage.getItem(layoutKey)||"null")); } catch(e){layoutPrefs=normalizeLayout(null);}
  function applyLayout(focusId) {
    layoutGrid.dataset.columns=layoutPrefs.columns; layoutGrid.dataset.density=layoutPrefs.density;
    layoutPrefs.order.forEach(k=>{const n=layoutNodes[k];layoutGrid.appendChild(n);n.hidden=layoutPrefs.hidden.includes(k);n.classList.toggle("layout-wide",layoutPrefs.wide.includes(k));});
    document.getElementById("layoutColumns").value=layoutPrefs.columns;
    document.getElementById("layoutDensity").value=layoutPrefs.density;
    document.getElementById("layoutOptions").innerHTML=layoutPrefs.order.map((k,i)=>`<div class="layout-option"><label><input type="checkbox" id="layout-show-${k}" data-layout-show="${k}" ${layoutPrefs.hidden.includes(k)?"":"checked"}> ${layoutNames[k]}</label><label><input type="checkbox" id="layout-wide-${k}" data-layout-wide="${k}" ${layoutPrefs.wide.includes(k)?"checked":""}> Full width</label><div><button type="button" id="layout-up-${k}" data-layout-move="${k}" data-step="-1" aria-label="Move ${layoutNames[k]} up" ${i===0?"disabled":""}>↑</button><button type="button" id="layout-down-${k}" data-layout-move="${k}" data-step="1" aria-label="Move ${layoutNames[k]} down" ${i===layoutKeys.length-1?"disabled":""}>↓</button></div></div>`).join("");
    if(focusId)document.getElementById(focusId)?.focus();
  }
  function saveLayout(focusId){layoutPrefs=normalizeLayout(layoutPrefs);applyLayout(focusId);try{localStorage.setItem(layoutKey,JSON.stringify(layoutPrefs));set("layoutStatus","Saved on this browser");}catch(e){set("layoutStatus","Session only · storage unavailable");}}
  document.getElementById("layoutColumns").addEventListener("change",e=>{layoutPrefs.columns=e.target.value;saveLayout();});
  document.getElementById("layoutDensity").addEventListener("change",e=>{layoutPrefs.density=e.target.value;saveLayout();});
  document.getElementById("layoutReset").addEventListener("click",()=>{layoutPrefs=normalizeLayout(null);saveLayout();});
  document.getElementById("layoutOptions").addEventListener("change",e=>{const b=e.target,k=b.dataset.layoutShow||b.dataset.layoutWide;if(!layoutKeys.includes(k))return;if(b.dataset.layoutShow){if(!b.checked&&layoutPrefs.hidden.length===layoutKeys.length-1){b.checked=true;set("layoutStatus","Keep at least one card visible");return;}layoutPrefs.hidden=layoutPrefs.hidden.filter(x=>x!==k);if(!b.checked)layoutPrefs.hidden.push(k);}else{layoutPrefs.wide=layoutPrefs.wide.filter(x=>x!==k);if(b.checked)layoutPrefs.wide.push(k);}saveLayout(b.id);});
  document.getElementById("layoutOptions").addEventListener("click",e=>{const b=e.target.closest("[data-layout-move]");if(!b)return;const i=layoutPrefs.order.indexOf(b.dataset.layoutMove),n=i+Number(b.dataset.step);if(i<0||n<0||n>=layoutKeys.length)return;[layoutPrefs.order[i],layoutPrefs.order[n]]=[layoutPrefs.order[n],layoutPrefs.order[i]];saveLayout(b.id);});
  applyLayout();

  /* ── INIT ── */
  switchMainTab("reasons");
  switchDelayTab("summary");
  load();

});
// V1.7 appearance preferences, independent of live data.
document.addEventListener("DOMContentLoaded",()=>{
 const root=document.documentElement, dialog=document.getElementById("appearanceDialog"), toggle=document.getElementById("sidebarToggle"), motion=document.getElementById("motionToggle"), choices=document.getElementById("themeChoices");
 const themes=[["blue","Executive Blue","#60a5fa"],["teal","Midnight Teal","#79e9d7"],["amber","Industrial Amber","#f5b942"],["purple","Intelligence Purple","#b49aff"],["light","Corporate Light","#007d86"],["graphite","Graphite","#e5e7eb"]];
 const apply=()=>{toggle.setAttribute("aria-expanded",String(matchMedia("(max-width:760px)").matches?root.dataset.mobileMenu==="open":root.dataset.sidebar!=="compact"));motion.checked=root.dataset.motion!=="off";choices.querySelectorAll("button").forEach(b=>b.setAttribute("aria-pressed",String(b.dataset.themeChoice===(root.dataset.theme||"blue"))));try{localStorage.setItem("ihAppearance17",JSON.stringify({theme:root.dataset.theme||"blue",motion:motion.checked,collapsed:root.dataset.sidebar==="compact"}));}catch(e){}; if(typeof Chart!=="undefined"&&Chart.getChart){const s=getComputedStyle(root), val=k=>s.getPropertyValue(k).trim();document.querySelectorAll("canvas").forEach(canvas=>{const chart=Chart.getChart(canvas);if(!chart)return;chart.stop();chart.options.animation=root.dataset.motion!=="off"&&!matchMedia("(prefers-reduced-motion: reduce)").matches?{duration:1000,easing:"easeOutQuart"}:false;for(const scale of Object.values(chart.options.scales||{})){if(scale.ticks)scale.ticks.color=val("--t-mid");if(scale.grid)scale.grid.color=val("--border");if(scale.border)scale.border.color=val("--border");}if(canvas.id==="scanTrendChart"&&chart.data.datasets[0])chart.data.datasets[0].borderColor=val("--accent");const tip=chart.options.plugins?.tooltip;if(tip){tip.backgroundColor=val("--surface");tip.bodyColor=val("--t-hi");tip.titleColor=val("--t-hi");tip.borderColor=val("--border");}chart.update("none");});}};
 choices.innerHTML=themes.map(([id,name,color])=>`<button type="button" class="theme-choice" data-theme-choice="${id}" aria-pressed="false"><span class="theme-swatch" style="background:${color}"></span>${name}</button>`).join("");
 choices.addEventListener("click",e=>{const b=e.target.closest("[data-theme-choice]");if(b){root.dataset.theme=b.dataset.themeChoice;apply();}});const mobile=matchMedia("(max-width:760px)");const closeMenu=()=>{root.dataset.mobileMenu="closed";if(mobile.matches)toggle.setAttribute("aria-expanded","false");};toggle.addEventListener("click",()=>{if(mobile.matches){const open=root.dataset.mobileMenu!=="open";root.dataset.mobileMenu=open?"open":"closed";toggle.setAttribute("aria-expanded",String(open));}else{root.dataset.sidebar=root.dataset.sidebar==="compact"?"full":"compact";apply();}});document.querySelectorAll("[data-workspace]").forEach(b=>b.addEventListener("click",closeMenu));document.getElementById("mobileScrim").addEventListener("click",closeMenu);document.addEventListener("keydown",e=>{if(e.key==="Escape"&&root.dataset.mobileMenu==="open"){closeMenu();toggle.focus();}});mobile.addEventListener("change",()=>{closeMenu();apply();});motion.addEventListener("change",()=>{root.dataset.motion=motion.checked?"on":"off";apply();});document.getElementById("appearanceOpen").addEventListener("click",()=>dialog.showModal());document.getElementById("appearanceClose").addEventListener("click",()=>dialog.close());document.getElementById("appearanceReset").addEventListener("click",()=>{root.dataset.theme="blue";root.dataset.sidebar="full";root.dataset.motion="on";apply();});apply();
});
