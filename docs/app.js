const $ = id => document.getElementById(id);
const clamp = (v, lo, hi) => Math.max(lo, Math.min(hi, v));
const pct = (x, d=1) => x == null || Number.isNaN(Number(x)) ? '—' : `${(Number(x)*100).toFixed(d)}%`;
const num = (x, d=2) => x == null || Number.isNaN(Number(x)) ? '—' : Number(x).toLocaleString('en-IN',{minimumFractionDigits:d,maximumFractionDigits:d});
const fmtDate = s => s ? new Date(`${s}T00:00:00`).toLocaleDateString('en-IN',{day:'2-digit',month:'short',year:'numeric'}) : '—';
const signedPct = (x, d=1) => x == null || Number.isNaN(Number(x)) ? '—' : `${Number(x)>=0?'+':''}${(Number(x)*100).toFixed(d)}%`;
const signedPoints = (x, d=1) => x == null || Number.isNaN(Number(x)) ? '—' : `${Number(x)>=0?'+':''}${Number(x).toFixed(d)}`;

let catalog = null;
let latestBundle = null;
let backtestBundle = null;
let allHistory = [];
let selectedSlug = null;
let compositionManifest = {indices:{}};
const compositionDatasetCache = {};
let compositionView = "holdings";

const APP_CACHE_PREFIX = 'ivt-cache-v2:';
const sleep = ms => new Promise(resolve => window.setTimeout(resolve, ms));

function setLoadProgress(value, failed=false){
  const v=clamp(Number(value)||0,0,100);
  document.documentElement.style.setProperty('--app-load-progress',`${v}%`);
  document.documentElement.classList.toggle('app-load-failed',!!failed);
  if(v<100) document.documentElement.classList.remove('app-ready');
}

function finishLoadProgress(){
  setLoadProgress(100);
  window.setTimeout(()=>document.documentElement.classList.add('app-ready'),260);
}

async function fetchResource(url, type='json', {attempts=4, timeoutMs=8000}={}){
  let lastError=null;
  for(let attempt=0; attempt<attempts; attempt++){
    const controller=new AbortController();
    const timer=window.setTimeout(()=>controller.abort(),timeoutMs);
    try{
      // Retry requests use a cache-busting query parameter. This helps during
      // the short GitHub Pages/CDN propagation window after a deployment.
      const sep=url.includes('?')?'&':'?';
      const requestUrl=attempt===0 ? url : `${url}${sep}retry=${Date.now()}-${attempt}`;
      const r=await fetch(requestUrl,{cache:'no-store',signal:controller.signal});
      if(!r.ok) throw new Error(`${url} HTTP ${r.status}`);
      return type==='text' ? await r.text() : await r.json();
    }catch(e){
      lastError=e;
      if(attempt<attempts-1) await sleep([250,650,1300,2200][attempt]||2200);
    }finally{
      window.clearTimeout(timer);
    }
  }
  throw lastError || new Error(`Unable to load ${url}`);
}

function cacheWrite(key,value){
  try{
    const payload=typeof value==='string' ? {kind:'text',value} : {kind:'json',value};
    localStorage.setItem(APP_CACHE_PREFIX+key,JSON.stringify({saved_at:Date.now(),payload}));
  }catch(_e){}
}

function cacheRead(key){
  try{
    const raw=localStorage.getItem(APP_CACHE_PREFIX+key);
    if(!raw) return null;
    const parsed=JSON.parse(raw);
    return parsed?.payload?.value ?? null;
  }catch(_e){ return null; }
}

function displayQuintile(q){
  const map={'Q1 Cheapest':'Cheapest 20%','Q2':'20–40%','Q3':'40–60%','Q4':'60–80%','Q5 Most Expensive':'Most expensive 20%'};
  return map[q] || q || '—';
}

function csvParse(text){
  const lines = String(text||'').trim().split(/\r?\n/);
  if(lines.length<2) return [];
  const heads=lines[0].split(',');
  return lines.slice(1).filter(Boolean).map(line=>{
    const a=line.split(','); const o={}; heads.forEach((h,i)=>o[h]=a[i]??''); return o;
  });
}

function setFreshness(asOf){
  const footer=$('lastUpdatedText');
  if(footer) footer.textContent=`Last updated on ${fmtDate(asOf)}`;
  if($('headerAsOf')) $('headerAsOf').textContent=fmtDate(asOf);
}

function setSignalTone(signal){
  if(signal){
    document.body.dataset.signal=signal.toLowerCase();
    $('score').className=`signal-score ${signal}`;
    $('stickyScore').className=`sticky-score ${signal}`;
  } else {
    document.body.removeAttribute('data-signal');
    $('score').className='signal-score';
    $('stickyScore').className='sticky-score';
  }
  if($('heroSignal')){
    $('heroSignal').textContent=signal||'Unavailable';
    $('heroSignal').className=`badge ${signal||''}`;
  }
}

function animateNumber(el,target,duration=650,decimals=1){
  if(!el || target==null || target==='' || !Number.isFinite(Number(target))){ if(el) el.textContent='—'; return; }
  if(window.matchMedia('(prefers-reduced-motion: reduce)').matches){el.textContent=Number(target).toFixed(decimals);return;}
  const final=Number(target), start=performance.now(), ease=t=>1-Math.pow(1-t,3);
  const frame=now=>{const t=clamp((now-start)/duration,0,1);el.textContent=(final*ease(t)).toFixed(decimals);if(t<1)requestAnimationFrame(frame);};
  requestAnimationFrame(frame);
}

function setDial(score){
  const available=score!=null && score!=='' && Number.isFinite(Number(score));
  const s=available?clamp(Number(score),0,100):50;
  const theta=Math.PI-(s/100)*Math.PI;
  const cx=110+80*Math.cos(theta), cy=110-80*Math.sin(theta);
  ['dialMarker','dialMarkerHalo'].forEach(id=>{const el=$(id);if(el){el.setAttribute('cx',cx.toFixed(2));el.setAttribute('cy',cy.toFixed(2));el.style.opacity=available?'1':'0';}});
  document.querySelector('.score-dial')?.setAttribute('aria-label',available?`Composite valuation score ${Number(score).toFixed(1)} out of 100`:'Composite valuation score unavailable');
}

function scoreBufferText(x){
  if(x.composite_score==null || !x.signal) return '—';
  const s=Number(x.composite_score);
  if(x.signal==='BUY') return `+${Math.max(0,s-70).toFixed(1)} pts vs 70`;
  if(x.signal==='SELL') return `${Math.max(0,40-s).toFixed(1)} pts below 40`;
  return `${Math.min(Math.max(0,s-40),Math.max(0,70-s)).toFixed(1)} pts to nearest edge`;
}

function nextBoundaryText(x){
  const b=x.signal_boundaries; if(!b || !x.signal) return '—';
  if(x.signal==='BUY') return `${Number(b.buy_hold.pe).toFixed(2)}× · ${signedPct(b.buy_hold.move_from_current)}`;
  if(x.signal==='SELL') return `${Number(b.hold_sell.pe).toFixed(2)}× · ${signedPct(b.hold_sell.move_from_current)}`;
  const a=b.buy_hold,c=b.hold_sell;
  return Math.abs(Number(a.move_from_current))<=Math.abs(Number(c.move_from_current))?`${Number(a.pe).toFixed(2)}× · ${signedPct(a.move_from_current)}`:`${Number(c.pe).toFixed(2)}× · ${signedPct(c.move_from_current)}`;
}

function setStrip(ids,current,bh,hs){
  if(!bh || !hs || current==null){
    [ids.buyHoldTick,ids.holdSellTick,ids.currentTick].forEach(id=>{const el=$(id);if(el)el.style.display='none';});
    return;
  }
  [ids.buyHoldTick,ids.holdSellTick,ids.currentTick].forEach(id=>{const el=$(id);if(el)el.style.display='block';});
  const vals=[Number(current),Number(bh.pe),Number(hs.pe)],lo=Math.min(...vals),hi=Math.max(...vals),span=Math.max(.5,hi-lo),min=lo-span*.28,max=hi+span*.20;
  const pos=v=>clamp((Number(v)-min)/(max-min)*100,0,100),pBh=pos(bh.pe),pHs=pos(hs.pe),pCur=pos(current);
  $(ids.buyHoldTick).style.left=`${pBh}%`;$(ids.holdSellTick).style.left=`${pHs}%`;$(ids.currentTick).style.left=`${pCur}%`;
  const curSpan=$(ids.currentTick).querySelector('span'); if(curSpan)curSpan.innerHTML=`Current <b>${Number(current).toFixed(2)}×</b>`;
  const zones=$(ids.wrap)?.querySelector('.boundary-zones');
  if(zones){zones.children[0].style.width=`${pBh}%`;zones.children[1].style.width=`${Math.max(0,pHs-pBh)}%`;zones.children[2].style.width=`${Math.max(0,100-pHs)}%`;}
  $(ids.min).textContent=`${min.toFixed(1)}×`;$(ids.max).textContent=`${max.toFixed(1)}×`;
}

function sparkRows(slug,current){
  const rows=allHistory.filter(r=>r.slug===slug);
  if(!rows.length || rows[rows.length-1].date!==current.as_of) rows.push({date:current.as_of,close:current.nifty_close,pe:current.pe,pe_percentile:current.pe_percentile,yoy_eps_growth:current.yoy_eps_growth,composite_score:current.composite_score,signal:current.signal});
  return rows.slice(-30);
}

function drawSparkline(id,rows,key){
  const host=$(id); if(!host)return;
  const vals=rows.map(r=>Number(r[key])).filter(Number.isFinite); if(!vals.length){host.innerHTML='';return;}
  const W=160,H=34,p=3;let lo=Math.min(...vals),hi=Math.max(...vals);if(lo===hi){lo-=1;hi+=1;}const pad=(hi-lo)*.18;lo-=pad;hi+=pad;
  const x=i=>p+(vals.length===1?(W-2*p):i/(vals.length-1)*(W-2*p)),y=v=>p+(hi-v)/(hi-lo)*(H-2*p);
  const path=vals.map((v,i)=>`${i?'L':'M'} ${x(i).toFixed(1)} ${y(v).toFixed(1)}`).join(' '),lx=x(vals.length-1),ly=y(vals[vals.length-1]);
  const area=vals.length>1?`${path} L ${lx.toFixed(1)} ${(H-p).toFixed(1)} L ${x(0).toFixed(1)} ${(H-p).toFixed(1)} Z`:'';
  host.innerHTML=`<svg viewBox="0 0 ${W} ${H}" preserveAspectRatio="none"><path class="spark-area" d="${area}"></path><path class="spark-path" d="${path}"></path><circle class="spark-dot" cx="${lx.toFixed(1)}" cy="${ly.toFixed(1)}" r="2.4"></circle></svg>`;
}

function renderSparklines(slug,current){
  const rows=sparkRows(slug,current),ready=rows.length>=5;
  ['sparkNifty','sparkPe','sparkPercentile','sparkEps'].forEach(id=>{const h=$(id);const card=h?.closest('.spark-card');if(card)card.classList.toggle('sparkline-ready',ready);if(h&&!ready)h.innerHTML='';});
  if(!ready)return;
  drawSparkline('sparkNifty',rows,'close');drawSparkline('sparkPe',rows,'pe');drawSparkline('sparkPercentile',rows,'pe_percentile');drawSparkline('sparkEps',rows,'yoy_eps_growth');
}

function scoreHistoryChart(rows){
  const scores=rows.map(r=>Number(r.composite_score));
  let low=Math.max(0,Math.floor((Math.min(...scores)-3)/5)*5);
  let high=Math.min(100,Math.ceil((Math.max(...scores)+3)/5)*5);
  if(high-low<10){if(low===0)high=10;else if(high===100)low=90;else{low=Math.max(0,low-5);high=Math.min(100,high+5);}}
  const span=high-low,step=span<=25?5:span<=50?10:20;
  const y=v=>(high-v)/span*100,x=i=>2+i/(rows.length-1)*96;
  const values=new Set([low,high]);
  for(let v=Math.ceil(low/step)*step;v<=high;v+=step)values.add(v);
  [40,70].filter(v=>v>low&&v<high).forEach(v=>values.add(v));
  const ticks=[...values].sort((a,b)=>a-b);
  const zones=[[0,40,'SELL'],[40,70,'HOLD'],[70,100,'BUY']].map(([start,end,signal])=>{
    const bottom=Math.max(low,start),top=Math.min(high,end);
    return top>bottom?`<div class="score-chart-zone ${signal}" style="top:${y(top)}%;height:${(top-bottom)/span*100}%"></div>`:'';
  }).join('');
  const grid=ticks.map(v=>`<div class="score-chart-gridline ${v===40||v===70?'boundary':''}" style="top:${y(v)}%"></div>`).join('');
  const labels=ticks.map(v=>`<span style="top:${y(v)}%">${v}</span>`).join('');
  const path=rows.map((r,i)=>`${i?'L':'M'} ${(x(i)*10).toFixed(2)} ${(y(Number(r.composite_score))*1.8).toFixed(2)}`).join(' ');
  const pointStep=Math.max(1,Math.ceil(rows.length/24));
  const points=rows.map((r,i)=>{
    if(i%pointStep!==0&&i!==rows.length-1)return '';
    const score=Number(r.composite_score).toFixed(1),label=`${fmtDate(r.date)} · Score ${score}${r.signal?` · ${r.signal}`:''}`;
    return `<button type="button" class="score-chart-point ${i===rows.length-1?'latest':''}" style="left:${x(i)}%;top:${y(Number(r.composite_score))}%" data-label="${label}" data-edge="${i/(rows.length-1)<.35?'start':i/(rows.length-1)>.65?'end':''}" aria-label="${label}"></button>`;
  }).join('');
  const first=rows[0],latest=rows[rows.length-1];
  const change=Number(latest.composite_score)-Number(first.composite_score);
  const mid=rows[Math.floor((rows.length-1)/2)];
  return `<div class="score-history-chart">
    <div class="score-chart-head"><div><span class="score-chart-caption">Latest · ${fmtDate(latest.date)}</span><strong>${Number(latest.composite_score).toFixed(1)}</strong></div><div class="score-chart-change">${signedPoints(change)} points <span>since ${fmtDate(first.date)}</span></div></div>
    <div class="score-chart-stage" role="group" aria-label="Composite score history from ${fmtDate(first.date)} to ${fmtDate(latest.date)}; vertical scale ${low} to ${high}">
      <div class="score-chart-y-axis">${labels}</div>
      <div class="score-chart-plot">${zones}${grid}<svg viewBox="0 0 1000 180" preserveAspectRatio="none" aria-hidden="true"><path d="${path}" fill="none" stroke="#78b5ff" stroke-width="2.5" stroke-linecap="round" stroke-linejoin="round" vector-effect="non-scaling-stroke"/></svg>${points}</div>
    </div>
    <div class="score-chart-x-axis"><span>${fmtDate(first.date)}</span><span>${fmtDate(mid.date)}</span><span>${fmtDate(latest.date)}</span></div>
    <p class="score-chart-note">Zoomed vertical scale ${low}–${high} for detail · Full score range 0–100</p>
  </div>`;
}

function renderHistory(slug,current){
  const historyRows=allHistory.filter(r=>r.slug===slug);
  if(current.as_of && historyRows[historyRows.length-1]?.date!==current.as_of){
    historyRows.push({date:current.as_of,pe:current.pe,composite_score:current.composite_score,signal:current.signal});
  }
  const rows=historyRows.filter(r=>r.composite_score!=null && r.composite_score!=='' && Number.isFinite(Number(r.composite_score))).slice(-120);
  const host=$('scoreHistoryHost'),mode=$('scoreHistoryMode');
  const minPoints=2;
  if(rows.length>=minPoints){
    mode.textContent=`${rows.length} observations`; mode.className='history-mode';
    host.innerHTML=scoreHistoryChart(rows);
  } else {
    mode.textContent=`${rows.length}/${minPoints} observations`;
    const score=current.composite_score==null?NaN:Number(current.composite_score),change5=rows.length>=6?score-Number(rows[rows.length-6].composite_score):null,range20=rows.length>=20?rows.slice(-20).map(r=>Number(r.composite_score)):null;
    let days=1;for(let i=rows.length-1;i>0;i--){if(rows[i].signal===current.signal)days++;else break;}
    host.innerHTML=`<div class="score-summary"><div class="summary-score ${current.signal||''}">${Number.isFinite(score)?score.toFixed(1):'—'}</div><div class="summary-stat-grid"><div class="summary-stat"><span>5-day change</span><strong>${change5==null?'—':signedPoints(change5)}</strong></div><div class="summary-stat"><span>20-day range</span><strong>${range20?`${Math.min(...range20).toFixed(1)}–${Math.max(...range20).toFixed(1)}`:'—'}</strong></div><div class="summary-stat"><span>Days in current signal</span><strong>${current.signal?days:'—'}</strong></div></div></div>`;
  }
  const log=historyRows.slice(-5).reverse();
  $('historyBody').innerHTML=(log.length?log:[{date:current.as_of,pe:current.pe,composite_score:current.composite_score,signal:current.signal}]).map(r=>`<tr><td>${fmtDate(r.date)}</td><td>${r.pe?Number(r.pe).toFixed(2)+'×':'—'}</td><td class="log-score ${r.signal||''}">${r.composite_score?Number(r.composite_score).toFixed(1):'—'}</td><td>${r.signal?`<span class="badge ${r.signal}">${r.signal}</span>`:'—'}</td></tr>`).join('');
}

function renderBacktest(slug,current){
  const bt=backtestBundle?.indices?.[slug] || {rows:[],meta:{}};
  const meta=bt.meta||{}, rows=bt.rows||[];
  $('backtestMeta').textContent=meta.valid_pe_quarters?`${meta.valid_pe_quarters} PE-bearing quarter-end observations · ${meta.first_quarter||''} to ${meta.last_quarter||''}`:'Insufficient historical P/E observations.';
  $('backtestBody').innerHTML=rows.map(r=>{const isCurrent=r.quintile===current.valuation_quintile;const f=v=>pct(v,1);return `<tr class="${isCurrent?'current':''}"><td>${displayQuintile(r.quintile)}${isCurrent?'<span class="current-badge">CURRENT</span>':''}</td><td>${f(r.median_1y)}</td><td>${f(r.median_3y)}</td><td>${f(r.median_5y)}</td><td>${f(r.median_10y)}</td><td>${f(r.loss_3y)}</td><td>${r.n_3y??0}</td></tr>`;}).join('') || '<tr><td colspan="7">Insufficient history for a reliable backtest.</td></tr>';

  const chart=$('backtestChart');
  if(!chart) return;
  const values=rows.map(r=>Number(r.median_3y)).filter(Number.isFinite);
  if(!values.length){chart.innerHTML='<div class="empty-history">Not enough 3-year history for the visual.</div>';return;}
  const max=Math.max(...values.map(v=>Math.max(v,0)),.01);
  chart.innerHTML=rows.map(r=>{
    const v=Number(r.median_3y), isCurrent=r.quintile===current.valuation_quintile;
    const h=Number.isFinite(v)?clamp(Math.max(0,v)/max*100,2,100):0;
    return `<div class="backtest-bar-item ${isCurrent?'current':''}"><div class="backtest-bar-track"><div class="backtest-bar-fill" style="height:${h}%"></div></div><div class="backtest-bar-value">${pct(r.median_3y,1)}</div><div class="backtest-bar-label">${displayQuintile(r.quintile)}</div></div>`;
  }).join('');
}


function sumCompositionWeights(rows){
  return (rows||[]).reduce((sum,row)=>sum+(Number(row?.weight)||0),0);
}

function compositionCoverageValue(data){
  if(!data) return null;
  if(data.weight_coverage==null && !(data.holdings||[]).some(row=>row.weight!=null)) return null;
  const explicit=Number(data.weight_coverage);
  if(Number.isFinite(explicit)) return explicit;
  return sumCompositionWeights(data.holdings);
}

function compositionTop10Value(data){
  if(!data) return null;
  if(data.top10_weight==null && !(data.holdings||[]).some(row=>row.weight!=null)) return null;
  const explicit=Number(data.top10_weight);
  if(Number.isFinite(explicit)) return explicit;
  return sumCompositionWeights([...(data.holdings||[])].sort((a,b)=>(Number(b.weight)||0)-(Number(a.weight)||0)).slice(0,10));
}

async function loadCompositionManifest(){
  try{
    const manifest=await fetchResource('data/composition/manifest.json','json',{attempts:2,timeoutMs:5000});
    compositionManifest=manifest||{indices:{}};
    cacheWrite('compositionManifest',compositionManifest);
  }catch(err){
    compositionManifest=cacheRead('compositionManifest')||{indices:{}};
    console.warn('Composition manifest unavailable.',err);
  }
}

async function getCompositionData(slug){
  if(Object.prototype.hasOwnProperty.call(compositionDatasetCache,slug)) return compositionDatasetCache[slug];
  const entry=compositionManifest?.indices?.[slug];
  if(!entry?.file){ compositionDatasetCache[slug]=null; return null; }
  try{
    const data=await fetchResource(`data/composition/${entry.file}`,'json',{attempts:2,timeoutMs:5000});
    compositionDatasetCache[slug]=data;
    return data;
  }catch(err){
    console.warn(`Composition data unavailable for ${slug}.`,err);
    compositionDatasetCache[slug]=null;
    return null;
  }
}

function setCompositionSummary(values={}){
  $('compositionCountLabel').textContent=values.countLabel||'Constituents in source';
  $('compositionCount').textContent=values.count||'—';
  $('compositionCoverage').textContent=values.coverage||'—';
  $('compositionTop10').textContent=values.top10||'—';
  $('compositionSourceType').textContent=values.sourceType||'—';
  $('compositionAsOf').textContent=values.asOf||'—';
  const source=$('compositionSource');
  source.textContent=values.source?'Official NSE source':'—';
  source.title=values.source||'';
  source.setAttribute('aria-label',values.source||'Composition source unavailable');
  const sourceUrl=values.sourceUrl;
  let safeUrl='';
  try{
    const url=new URL(sourceUrl);
    if(url.protocol==='https:' && ['www.niftyindices.com','niftyindices.com'].includes(url.hostname)) safeUrl=url.href;
  }catch(_e){}
  if(safeUrl){ source.href=safeUrl; source.hidden=false; }
  else { source.removeAttribute('href'); source.hidden=!values.source; }
}

function setCompositionNotice(message=''){
  const note=$('compositionNotice');
  if(!note) return;
  note.hidden=!message;
  note.textContent=message||'';
}

function setCompositionHead(view){
  const head=$('compositionHeadRow');
  if(!head) return;
  head.closest('table').dataset.view=view;
  head.innerHTML=view==='sectors'
    ? '<th>#</th><th>Sector</th><th>Constituents</th><th>Share of stocks</th><th>Weight</th>'
    : '<th>#</th><th>Name</th><th>Symbol</th><th>Sector / industry</th><th>Weight</th>';
}

function escapeCompositionText(value){
  return String(value??'—').replace(/[&<>"']/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));
}

function renderCompositionChartRows(rows, view, hasWeights, hostId='compositionChart'){
  const host=$(hostId);
  if(!host) return;
  if(view==='holdings' && !hasWeights){
    host.innerHTML='<div class="empty-history">Constituent weights are not published in this source. Browse the stock list below.</div>';
    return;
  }
  if(!rows.length){
    host.innerHTML='<div class="empty-history">No matching rows for the current selection.</div>';
    return;
  }
  let topRows=rows.slice(0,10);
  if(view==='sectors' && rows.length>9){
    const others=rows.slice(8);
    topRows=[...rows.slice(0,8),{
      name:'Other sectors',
      count:others.every(row=>row.count!=null)?others.reduce((sum,row)=>sum+row.count,0):null,
      weight:hasWeights?sumCompositionWeights(others):null,
      stock_share:others.reduce((sum,row)=>sum+(Number(row.stock_share)||0),0)
    }];
  }
  const value=row=>Number(hasWeights?row.weight:row.stock_share)||0;
  const max=Math.max(...topRows.map(value),0.01);
  host.innerHTML=`<div class="composition-chart-head"><h3>${view==='sectors'?'Sector allocation':`Top ${Math.min(10,rows.length)} stocks`}</h3><small>${hasWeights?'Published weight':'Share of stock count'} · bar scale 0–${max.toFixed(1)}%</small></div><div class="composition-bars">${topRows.map(row=>{
    const amount=value(row);
    const label=escapeCompositionText(view==='sectors' ? row.name : (row.name||row.symbol||'—'));
    const sublabel=view==='sectors' ? (row.count==null?'Official sector weight':`${row.count} stocks`) : (row.symbol||'—');
    return `<div class="composition-bar-row" title="${label} · ${escapeCompositionText(sublabel)} · ${amount.toFixed(2)}%"><div class="composition-bar-copy"><strong>${label}</strong><span class="sr-only">${escapeCompositionText(sublabel)}</span></div><div class="composition-bar-value">${amount.toFixed(2)}%</div><div class="composition-bar-track"><div class="composition-bar-fill" style="width:${clamp(amount/max*100,0,100)}%"></div></div></div>`;
  }).join('')}</div>`;
}

function renderCompositionCharts(data){
  const hasWeights=compositionCoverageValue(data)!=null;
  const holdings=[...(data.holdings||[])].sort((a,b)=>(Number(b.weight)||0)-(Number(a.weight)||0));
  const sectors=[...(data.sectors||[])].sort((a,b)=>hasWeights?(Number(b.weight)||0)-(Number(a.weight)||0):(b.count||0)-(a.count||0));
  renderCompositionChartRows(holdings,'holdings',hasWeights,'compositionChart');
  renderCompositionChartRows(sectors,'sectors',hasWeights,'compositionSectorChart');
}

function renderCompositionTableRows(data){
  const q=($('compositionSearch')?.value||'').trim().toLowerCase();
  const body=$('compositionBody');
  if(!body) return;
  const hasWeights=compositionCoverageValue(data)!=null;

  if(compositionView==='sectors'){
    const sectors=data?.sectors||[];
    const rows=[...sectors].sort((a,b)=>hasWeights?(Number(b.weight)||0)-(Number(a.weight)||0):(b.count||0)-(a.count||0))
      .filter(row=>!q || `${row.name||''} ${row.count||''}`.toLowerCase().includes(q));
    setCompositionHead('sectors');
    if(!sectors.length){
      body.innerHTML='<tr><td colspan="5">Sector / industry split unavailable from the current source file.</td></tr>';
      return;
    }
    body.innerHTML=rows.length ? rows.map((row,idx)=>`<tr><td>${idx+1}</td><td><strong>${escapeCompositionText(row.name)}</strong></td><td>${row.count ?? '—'}</td><td>${row.count==null?'—':pct(row.count/(data.stock_count||data.holdings?.length||1),1)}</td><td>${row.weight==null?'—':Number(row.weight).toFixed(2)+'%'}</td></tr>`).join('') : '<tr><td colspan="5">No sectors match the current search.</td></tr>';
    return;
  }

  const rows=[...(data?.holdings||[])].sort((a,b)=>hasWeights?(Number(b.weight)||0)-(Number(a.weight)||0):String(a.name).localeCompare(String(b.name)))
    .filter(row=>!q || `${row.name||''} ${row.symbol||''} ${row.sector||''}`.toLowerCase().includes(q));
  setCompositionHead('holdings');
  body.innerHTML=rows.length ? rows.map((row,idx)=>`<tr><td>${idx+1}</td><td><strong>${escapeCompositionText(row.name)}</strong></td><td>${escapeCompositionText(row.symbol)}</td><td>${escapeCompositionText(row.sector)}</td><td>${row.weight==null?'—':Number(row.weight).toFixed(2)+'%'}</td></tr>`).join('') : '<tr><td colspan="5">No constituents match the current search.</td></tr>';
}

function renderCompositionUnavailable(message,meta='Composition data is not yet available for the selected index.') {
  $('compositionMeta').textContent=meta;
  setCompositionNotice(message||'');
  setCompositionSummary();
  setCompositionHead(compositionView);
  ['compositionChart','compositionSectorChart'].forEach(id=>{if($(id))$(id).innerHTML='<div class="empty-history">Composition dataset unavailable.</div>';});
  const body=$('compositionBody'); if(body) body.innerHTML='<tr><td colspan="5">Composition dataset unavailable for the selected index.</td></tr>';
}

async function renderComposition(slug){
  const entry=compositionManifest?.indices?.[slug];
  if(!entry?.available || !entry?.file){
    renderCompositionUnavailable(entry?.reason || 'Official index constituents are currently unavailable.','Index constituents from NSE Indices.');
    return;
  }

  $('compositionMeta').textContent='Loading composition…';
  setCompositionNotice('');
  ['compositionChart','compositionSectorChart'].forEach(id=>{if($(id))$(id).innerHTML='<div class="empty-history">Loading composition…</div>';});
  const body=$('compositionBody'); if(body) body.innerHTML='<tr><td colspan="5">Loading composition…</td></tr>';

  const data=await getCompositionData(slug);
  if(slug!==selectedSlug) return;
  if(!data){
    renderCompositionUnavailable('The manifest entry exists, but the underlying dataset could not be loaded.');
    return;
  }

  const totalCount=data.stock_count || data.holdings?.length || 0;
  const coverage=compositionCoverageValue(data);
  const top10=compositionTop10Value(data);
  setCompositionSummary({
    countLabel: 'Constituents',
    count: `${data.holdings?.length||0}${totalCount?` / ${totalCount}`:''}`,
    coverage: coverage==null?'—':`${coverage.toFixed(1)}%`,
    top10: top10==null?'—':`${top10.toFixed(1)}%`,
    sourceType: coverage==null?'Members only':data.completeness==='full'?'Full weights':'Partial weights',
    asOf: data.as_of?fmtDate(data.as_of):(data.retrieved_on?`Retrieved ${fmtDate(data.retrieved_on)}`:'—'),
    source: data.source || entry.label || '—',
    sourceUrl: data.source_url
  });

  $('compositionMeta').textContent=`${data.index_name || latestBundle?.indices?.[slug]?.index_name || 'Selected index'} · Official index composition`;
  setCompositionNotice([data.coverage_note,data.refresh_note].filter(Boolean).join(' ') || (data.source_type==='sample' ? 'Sample data file loaded for UI demonstration.' : ''));
  $('compositionNotice').classList.toggle('is-warning',!!data.retained_previous_snapshot || coverage==null || data.completeness!=='full');
  renderCompositionCharts(data);
  renderCompositionTableRows(data);
}

function installCompositionControls(){
  $('compositionSearch')?.addEventListener('input',()=>{ if(selectedSlug) renderComposition(selectedSlug); });
  document.querySelectorAll('[data-composition-view]').forEach(btn=>btn.addEventListener('click',()=>{
    compositionView=btn.dataset.compositionView||'holdings';
    document.querySelectorAll('[data-composition-view]').forEach(node=>{node.classList.toggle('active',node===btn);node.setAttribute('aria-pressed',String(node===btn));});
    if(selectedSlug) renderComposition(selectedSlug);
  }));
}

function renderAvailability(x){
  const b=$('availabilityBanner');
  if(x.pe==null){b.hidden=false;b.textContent='Current aggregate P/E is unavailable for this index, so the live score is not computed.';}
  else if(x.composite_score==null){b.hidden=false;b.textContent='This index does not yet have enough comparable P/E / earnings history for a live score. Historical data will continue to accumulate automatically.';}
  else b.hidden=true;
}

function clearThresholds(){
  ['ovBuyHoldPe','ovHoldSellPe','buyHoldPe','holdSellPe','buyHoldNifty','holdSellNifty','buyHoldMove','holdSellMove','boundaryMin','boundaryMax','ovBoundaryMin','ovBoundaryMax'].forEach(id=>{if($(id))$(id).textContent='—';});
}

function updateExcelDownload(x, slug){
  const link=$('indexExcelDownload'), text=$('indexExcelText');
  if(!link) return;
  link.href=`downloads/indices/${encodeURIComponent(slug)}.xlsx`;
  link.setAttribute('download',`${x.index_name} Valuation Tracker.xlsx`);
  link.setAttribute('aria-label',`Download ${x.index_name} Excel model`);
  link.title=`Download ${x.index_name} Excel model`;
  if(text) text.textContent='Excel';
}

function renderSelected(slug){
  const x=latestBundle?.indices?.[slug]; if(!x)return;
  selectedSlug=slug; $('indexSelect').value=slug;
  try{localStorage.setItem('niftySelectedIndex',slug);}catch(_e){}
  const u=new URL(window.location.href);
  if(slug==='nifty-50') u.searchParams.delete('index');
  else u.searchParams.set('index',slug);
  history.replaceState(null,'',u);
  $('desktopIndexTitle').textContent='Index Valuation Tracker'; $('stickyTitle').textContent=x.index_name;
  $('selectedIndexTitle').textContent=x.index_name;
  $('stickyTitle').title=x.index_name;
  if($('heroIndexName')) $('heroIndexName').textContent=x.index_name;
  if($('heroIndexGroup')) $('heroIndexGroup').textContent=x.group||'NSE Equity Index';
  if($('indexSummaryLine')) $('indexSummaryLine').textContent=x.group||'NSE Equity Index';
  document.title=`${x.index_name} | Index Valuation Tracker`;
  updateExcelDownload(x,slug);
  setFreshness(x.as_of);setSignalTone(x.signal);renderAvailability(x);
  animateNumber($('score'),x.composite_score,220,1);setDial(x.composite_score);
  $('scoreBuffer').textContent=scoreBufferText(x);$('nextBoundary').textContent=nextBoundaryText(x);
  $('nifty').textContent=num(x.nifty_close,2);$('pe').textContent=x.pe?`${Number(x.pe).toFixed(2)}×`:'—';$('percentile').textContent=pct(x.pe_percentile,1);$('quintile').textContent=displayQuintile(x.valuation_quintile);$('epsGrowth').textContent=pct(x.yoy_eps_growth,1);
  $('peVsMedian').textContent=x.era_median_pe?`vs median ${Number(x.era_median_pe).toFixed(2)}×`:'—';
  const d=x.pe&&x.era_median_pe?Number(x.pe)/Number(x.era_median_pe)-1:null;$('peDelta').className='micro-chip';$('peDelta').textContent=signedPct(d);if(d!=null)$('peDelta').classList.add(d<=0?'positive':'negative');$('percentileMarker').style.left=`${x.pe_percentile==null?50:clamp(Number(x.pe_percentile)*100,0,100)}%`;
  $('stickyNifty').textContent=num(x.nifty_close,0);$('stickyPe').textContent=x.pe?`${Number(x.pe).toFixed(2)}×`:'—';$('stickyScore').textContent=x.composite_score==null?'—':Number(x.composite_score).toFixed(1);
  $('valuationScore').textContent=x.valuation_score==null?'—':Number(x.valuation_score).toFixed(1);$('growthScore').textContent=x.growth_score==null?'—':Number(x.growth_score).toFixed(1);$('valuationBar').style.width=`${x.valuation_score==null?0:clamp(Number(x.valuation_score),0,100)}%`;$('growthBar').style.width=`${x.growth_score==null?0:clamp(Number(x.growth_score),0,100)}%`;
  $('earningsYield').textContent=pct(x.earnings_yield,2);$('medianPe').textContent=x.era_median_pe?`${Number(x.era_median_pe).toFixed(2)}×`:'—';$('impliedEps').textContent=num(x.implied_eps,1);
  $('ovCurrentPe').textContent=x.pe?`${Number(x.pe).toFixed(2)}×`:'—';$('currentBoundaryPe').textContent=x.pe?`${Number(x.pe).toFixed(2)}× P/E`:'—';$('currentBoundaryNifty').textContent=`INDEX ${num(x.nifty_close,0)}`;
  clearThresholds();
  const b=x.signal_boundaries;
  if(b&&x.pe){
    $('ovBuyHoldPe').textContent=`${Number(b.buy_hold.pe).toFixed(2)}×`;$('ovHoldSellPe').textContent=`${Number(b.hold_sell.pe).toFixed(2)}×`;
    $('buyHoldPe').textContent=`${Number(b.buy_hold.pe).toFixed(2)}× P/E`;$('buyHoldNifty').textContent=`INDEX ${num(b.buy_hold.nifty_level,0)}`;$('buyHoldMove').textContent=`${signedPct(b.buy_hold.move_from_current)} vs current`;
    $('holdSellPe').textContent=`${Number(b.hold_sell.pe).toFixed(2)}× P/E`;$('holdSellNifty').textContent=`INDEX ${num(b.hold_sell.nifty_level,0)}`;$('holdSellMove').textContent=`${signedPct(b.hold_sell.move_from_current)} vs current`;
    setStrip({wrap:'overviewBoundaryStrip',buyHoldTick:'ovBuyHoldTick',holdSellTick:'ovHoldSellTick',currentTick:'ovCurrentPeTick',min:'ovBoundaryMin',max:'ovBoundaryMax'},x.pe,b.buy_hold,b.hold_sell);
    setStrip({wrap:'boundaryStrip',buyHoldTick:'buyHoldTick',holdSellTick:'holdSellTick',currentTick:'currentPeTick',min:'boundaryMin',max:'boundaryMax'},x.pe,b.buy_hold,b.hold_sell);
  } else {
    setStrip({wrap:'overviewBoundaryStrip',buyHoldTick:'ovBuyHoldTick',holdSellTick:'ovHoldSellTick',currentTick:'ovCurrentPeTick',min:'ovBoundaryMin',max:'ovBoundaryMax'},null,null,null);
    setStrip({wrap:'boundaryStrip',buyHoldTick:'buyHoldTick',holdSellTick:'holdSellTick',currentTick:'currentPeTick',min:'boundaryMin',max:'boundaryMax'},null,null,null);
  }
  renderSparklines(slug,x);renderBacktest(slug,x);renderReturnExpectations();renderHistory(slug,x);renderComposition(slug);
  if(document.querySelector('#tab-heatmap[aria-selected="true"]'))renderHeatmap();
  $('coverageStats').innerHTML=`<div><span>Monthly P/E observations</span><strong>${x.live_pe_history_months||0}</strong></div><div><span>Quarter-end P/E observations</span><strong>${x.backtest_valid_pe_quarters||0}</strong></div>`;
}

function buildSelector(){
  const sel=$('indexSelect');sel.innerHTML='';
  const groups={};catalog.items.forEach(i=>(groups[i.group]??=[]).push(i));
  catalog.groups.forEach(g=>{if(!groups[g]?.length)return;const og=document.createElement('optgroup');og.label=g;groups[g].forEach(i=>{const o=document.createElement('option');o.value=i.slug;o.textContent=i.status==='ok'?i.name:`${i.name} · ${i.status==='pe_unavailable'?'P/E unavailable':'limited history'}`;og.appendChild(o);});sel.appendChild(og);});
  sel.addEventListener('change',()=>renderSelected(sel.value));
}

function heatmapTrend(x, previous){
  const signalRank={SELL:0,HOLD:1,BUY:2};
  if(signalRank[x.signal]==null || signalRank[previous?.signal]==null){
    return '<span class="signal-trend unavailable" role="img" aria-label="No previous signal available" title="No previous signal available">—</span>';
  }
  const direction=signalRank[x.signal]>signalRank[previous.signal]?'up':signalRank[x.signal]<signalRank[previous.signal]?'down':'flat';
  const arrow={up:'↑',down:'↓',flat:'→'}[direction];
  const label=direction==='flat'
    ? `Signal stayed ${x.signal} since ${fmtDate(previous.date)}`
    : `Signal ${direction==='up'?'improved':'weakened'} from ${previous.signal} to ${x.signal} since ${fmtDate(previous.date)}`;
  return `<span class="signal-trend ${direction}" role="img" aria-label="${escapeCompositionText(label)}" title="${escapeCompositionText(label)}">${arrow}</span>`;
}

function displayGroup(group){
  return ({'Broad Market':'Broad market','Sectoral':'Sector','Strategy / Thematic / Other':'Strategy / thematic'})[group]||group||'—';
}

function renderReturnExpectations(){
  if(!catalog || !latestBundle?.indices) return;
  const years=Number($('returnHorizon')?.value||3);
  const rows=catalog.items.map(item=>{
    const current=latestBundle.indices[item.slug]||{};
    const stale=!backtestBundle?.as_of || backtestBundle.as_of!==current.as_of;
    const band=stale?null:backtestBundle?.indices?.[item.slug]?.rows?.find(r=>r.quintile===current.valuation_quintile);
    const value=band?.[`median_${years}y`];
    const rate=value==null?null:Number(value);
    const n=Number(band?.[`n_${years}y`]||0);
    return {item,current,stale,rate:Number.isFinite(rate)&&n>=5?rate:null,n};
  });
  const ranked=rows.filter(row=>row.rate!=null).sort((a,b)=>b.rate-a.rate||a.item.name.localeCompare(b.item.name));
  const unranked=rows.filter(row=>row.rate==null).sort((a,b)=>a.item.name.localeCompare(b.item.name));
  const scoreText=x=>x==null||!Number.isFinite(Number(x))?'—':Number(x).toFixed(1);
  const staleCount=rows.filter(row=>row.stale).length;
  $('returnSummary').textContent=`${ranked.length} of ${rows.length} indices ranked for ${years} ${years===1?'year':'years'} · Data as of ${fmtDate(latestBundle.as_of)} · Same median price returns as the Historical Returns tab${staleCount?` · ${staleCount} awaiting matching backtest data`:''}`;
  $('returnBody').innerHTML=ranked.map(({item,current,rate,n},i)=>{
    const total=Math.pow(1+rate,years)-1;
    const name=escapeCompositionText(item.name);
    const signal=['BUY','HOLD','SELL'].includes(current.signal)?current.signal:'';
    return `<tr class="${item.slug===selectedSlug?'selected':''}"><td class="return-rank">${i+1}</td><td><button type="button" class="return-index-link" data-slug="${escapeCompositionText(item.slug)}" aria-label="Open ${name} dashboard">${name}</button><small>${escapeCompositionText(item.group||'')}</small></td><td class="return-band">${displayQuintile(current.valuation_quintile)}</td><td><span class="return-score ${signal}">${scoreText(current.composite_score)}</span></td><td class="return-value ${rate<0?'negative':'positive'}">${signedPct(rate)}</td><td class="return-total">${signedPct(total)}</td><td class="return-sample">${n}</td></tr>`;
  }).join('')||'<tr><td colspan="7" class="empty-history">No indices have five completed backtest returns in their current band for this horizon.</td></tr>';
  $('returnUnrankedCount').textContent=`${unranked.length} ${unranked.length===1?'index':'indices'} with fewer than five returns for this horizon`;
  $('returnUnrankedList').innerHTML=unranked.map(({item,stale,n})=>`<span>${escapeCompositionText(item.name)} <b>${stale?'Backtest date does not match':`${n} completed ${n===1?'return':'returns'}`}</b></span>`).join('')||'<span>All tracked indices have at least five completed returns in their current valuation bands.</span>';
  $('returnBody').querySelectorAll('.return-index-link').forEach(button=>button.addEventListener('click',()=>{
    renderSelected(button.dataset.slug);activateTab('overview');window.scrollTo({top:0,behavior:'smooth'});
  }));
}

function renderHeatmap(){
  const body=$('heatmapBody');
  if(!catalog || !latestBundle?.indices){
    if(body) body.innerHTML='<tr><td colspan="8" class="heatmap-loading-row">Loading index data…</td></tr>';
    return;
  }
  const search=($('heatmapSearch').value||'').toLowerCase(),group=$('heatmapGroup').value,sort=$('heatmapSort')?.value||'score-desc';
  const rows=catalog.items.map(i=>({...i,...latestBundle.indices[i.slug],composition:compositionManifest?.indices?.[i.slug]||{}})).filter(x=>(group==='All'||x.group===group)&&(!search||x.name.toLowerCase().includes(search)));
  const n=v=>v==null || String(v).trim()==='' || !Number.isFinite(Number(v))?null:Number(v);
  const previousBySlug=new Map();
  for(const row of allHistory){
    const asOf=latestBundle.indices[row.slug]?.as_of;
    const previous=previousBySlug.get(row.slug);
    if(asOf && row.date && row.date<asOf && ['BUY','HOLD','SELL'].includes(row.signal) && (!previous || row.date>previous.date)) previousBySlug.set(row.slug,row);
  }
  const sorters={
    'score-desc':(a,b)=>(n(b.composite_score)??-Infinity)-(n(a.composite_score)??-Infinity),
    'valuation-asc':(a,b)=>(n(a.pe_percentile)??Infinity)-(n(b.pe_percentile)??Infinity),
    'eps-desc':(a,b)=>(n(b.yoy_eps_growth)??-Infinity)-(n(a.yoy_eps_growth)??-Infinity),
    'pe-asc':(a,b)=>(n(a.pe)??Infinity)-(n(b.pe)??Infinity),
    'concentration-desc':(a,b)=>(n(b.composition?.top10_weight)??-Infinity)-(n(a.composition?.top10_weight)??-Infinity),
    'name-asc':(a,b)=>a.name.localeCompare(b.name)
  };
  rows.sort(sorters[sort]||sorters['score-desc']);
  $('heatmapBody').innerHTML=rows.map(x=>{
    const pp=n(x.pe_percentile), width=pp==null?0:clamp(pp*100,0,100);
    const top10=n(x.composition?.top10_weight);
    return `<tr data-slug="${escapeCompositionText(x.slug)}" class="${x.slug===selectedSlug?'selected':''}"><td><button type="button" class="index-table-link" aria-label="Open ${escapeCompositionText(x.name)} dashboard">${escapeCompositionText(x.name)}</button></td><td class="muted-cell"><span title="${escapeCompositionText(x.group)}">${escapeCompositionText(displayGroup(x.group))}</span></td><td>${x.pe?Number(x.pe).toFixed(2)+'×':'—'}</td><td><div class="heatmap-percentile"><span>${pct(x.pe_percentile,1)}</span><i><b style="width:${width}%"></b></i></div></td><td>${pct(x.yoy_eps_growth,1)}</td><td>${top10==null?'<span title="Constituent weights unavailable">—</span>':top10.toFixed(1)+'%'}</td><td class="score-cell ${x.signal||''}">${x.composite_score==null?'—':Number(x.composite_score).toFixed(1)}</td><td>${x.signal?`<span class="signal-with-trend"><span class="badge ${x.signal}">${x.signal}</span>${heatmapTrend(x,previousBySlug.get(x.slug))}</span>`:'—'}</td></tr>`;
  }).join('');
  $('heatmapBody').querySelectorAll('tr[data-slug]').forEach(tr=>tr.addEventListener('click',()=>{renderSelected(tr.dataset.slug);activateTab('overview');window.scrollTo({top:0,behavior:'smooth'});}));
}

function activateTab(name,scrollToTop=false){
  const buttons=[...document.querySelectorAll('.tab-button')];
  const active=buttons.find(button=>button.dataset.tab===name)||buttons[0];
  if(!active)return;
  name=active.dataset.tab;
  buttons.forEach(button=>{
    const selected=button===active;
    button.classList.toggle('active',selected);
    button.setAttribute('aria-selected',String(selected));
    button.tabIndex=selected?0:-1;
  });
  document.querySelectorAll('.tab-panel').forEach(panel=>panel.classList.toggle('active',panel.dataset.panel===name));
  try{localStorage.setItem('niftyActiveTab',name);}catch(_e){}
  if(name==='heatmap' && catalog && latestBundle?.indices)renderHeatmap();
  if(name==='returns' && catalog && latestBundle?.indices)renderReturnExpectations();
  const nav=active.closest('.tab-nav');
  if(nav && nav.scrollWidth>nav.clientWidth){
    const navRect=nav.getBoundingClientRect(), activeRect=active.getBoundingClientRect();
    if(activeRect.left<navRect.left)nav.scrollLeft-=navRect.left-activeRect.left;
    else if(activeRect.right>navRect.right)nav.scrollLeft+=activeRect.right-navRect.right;
  }
  updateTabScrollHint();
  if(scrollToTop)window.scrollTo({top:0,behavior:'auto'});
}
function updateTabScrollHint(){
  const nav=document.querySelector('.tab-nav'), hint=$('tabScrollHint');
  if(!nav || !hint) return;
  hint.hidden=nav.scrollWidth<=nav.clientWidth+8 || nav.scrollLeft+nav.clientWidth>=nav.scrollWidth-8;
}
function initTabs(){
  const nav=document.querySelector('.tab-nav');
  document.querySelectorAll('.tab-button').forEach(b=>b.addEventListener('click',()=>activateTab(b.dataset.tab,true)));
  nav?.addEventListener('keydown',event=>{
    const buttons=[...nav.querySelectorAll('.tab-button')], current=buttons.indexOf(document.activeElement);
    if(current<0)return;
    let next;
    if(event.key==='ArrowRight')next=(current+1)%buttons.length;
    else if(event.key==='ArrowLeft')next=(current-1+buttons.length)%buttons.length;
    else if(event.key==='Home')next=0;
    else if(event.key==='End')next=buttons.length-1;
    else return;
    event.preventDefault();
    activateTab(buttons[next].dataset.tab,true);
    buttons[next].focus({preventScroll:true});
  });
  nav?.addEventListener('scroll',updateTabScrollHint,{passive:true});
  addEventListener('resize',updateTabScrollHint,{passive:true});
  let name='overview';try{name=localStorage.getItem('niftyActiveTab')||'overview';}catch(_e){}activateTab(name);
  updateTabScrollHint();
}
function installSticky(){const s=$('stickySummary'),topbar=document.querySelector('.topbar');if(!s||!topbar)return;const u=()=>{const show=topbar.getBoundingClientRect().bottom<0;s.classList.toggle('visible',show);s.setAttribute('aria-hidden',show?'false':'true');};u();addEventListener('scroll',u,{passive:true});addEventListener('resize',u,{passive:true});}

async function loadLegacyFallback(){
  let done=0;
  const bump=()=>setLoadProgress(30+(++done/3)*38);
  const tasks=[
    fetchResource('data/latest.json','json').finally(bump),
    fetchResource('data/history.csv','text').finally(bump),
    fetchResource('data/backtest_summary.json','json').finally(bump)
  ];
  const [l,h,b]=await Promise.all(tasks);
  const slug='nifty-50';
  catalog={default_slug:slug,groups:['Broad Market'],items:[{slug,name:'NIFTY 50',group:'Broad Market',status:'ok'}]};
  latestBundle={indices:{[slug]:{...l,index_name:'NIFTY 50',group:'Broad Market',slug}}};
  backtestBundle={indices:{[slug]:b}};
  allHistory=csvParse(h).map(r=>({...r,slug,close:r.nifty_close||r.close}));
}

async function loadMultiIndexData(){
  let completed=0;
  const bump=()=>setLoadProgress(28+(++completed/4)*46);
  const defs=[
    ['catalog','data/multi_index_catalog.json','json'],
    ['latest','data/multi_index_latest.json','json'],
    ['backtests','data/multi_index_backtests.json','json'],
    ['history','data/multi_index_history.csv','text']
  ];
  const results=await Promise.allSettled(defs.map(([key,url,type])=>
    fetchResource(url,type).then(value=>{cacheWrite(key,value);return value;}).finally(bump)
  ));
  const loaded={};
  defs.forEach(([key],i)=>{
    if(results[i].status==='fulfilled') loaded[key]=results[i].value;
    else loaded[key]=cacheRead(key);
  });

  // Catalog + latest are the minimum required to render the selector/heatmap.
  if(!loaded.catalog || !loaded.latest) throw new Error('Critical multi-index data unavailable');
  catalog=loaded.catalog;
  latestBundle=loaded.latest;
  backtestBundle=loaded.backtests || {indices:{}};
  allHistory=loaded.history ? csvParse(loaded.history) : [];
}

function showFatalLoadError(error){
  setLoadProgress(100,true);
  const shell=document.querySelector('.shell');
  if(!shell) return;
  const old=document.querySelector('.load-failure-banner');
  if(old) old.remove();
  shell.insertAdjacentHTML('afterbegin',`<div class="error load-failure-banner">Dashboard data could not be loaded. <button type="button" id="retryDashboardLoad">Retry</button></div>`);
  $('retryDashboardLoad')?.addEventListener('click',()=>window.location.reload());
  console.error(error);
}

async function boot(){
  setLoadProgress(4);
  initTabs();
  installCompositionControls();
  setLoadProgress(10);
  setLoadProgress(22);
  try{
    try{
      await loadMultiIndexData();
    }catch(_multiErr){
      console.warn('Multi-index bundle unavailable; trying NIFTY 50 fallback.',_multiErr);
      await loadLegacyFallback();
    }

    setLoadProgress(74);
    await loadCompositionManifest();
    setLoadProgress(78);
    buildSelector();
    $('heatmapSearch').addEventListener('input',renderHeatmap);
    $('heatmapGroup').addEventListener('change',renderHeatmap);
    $('heatmapSort')?.addEventListener('change',renderHeatmap);
    $('returnHorizon')?.addEventListener('change',renderReturnExpectations);
    setLoadProgress(86);

    const requestedSlug=new URLSearchParams(location.search).get('index');
    let slug=(requestedSlug && latestBundle.indices[requestedSlug]) ? requestedSlug : 'nifty-50';
    if(!latestBundle.indices[slug]) slug=catalog.default_slug;
    renderSelected(slug);
    setLoadProgress(94);
    renderHeatmap();
    installSticky();
    finishLoadProgress();
  }catch(e){
    showFatalLoadError(e);
  }
}
boot();

