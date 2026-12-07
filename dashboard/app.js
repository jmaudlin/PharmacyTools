
let filledData=null, remitData=null, charts={};


// ── File handling ─────────────────────────────────────────────────────────────
function setupDrop(zoneId,inputId,nameId,key){
  const zone=document.getElementById(zoneId), input=document.getElementById(inputId);
  ['dragenter','dragover'].forEach(e=>zone.addEventListener(e,ev=>{ev.preventDefault();zone.classList.add('drag-over')}));
  ['dragleave','drop'].forEach(e=>zone.addEventListener(e,ev=>{ev.preventDefault();zone.classList.remove('drag-over')}));
  zone.addEventListener('drop',e=>handleFile(e.dataTransfer.files[0],zone,nameId,key));
  input.addEventListener('change',()=>handleFile(input.files[0],zone,nameId,key));
}

async function handleFile(file,zone,nameId,key){
  if(!file) return;
  const buf=await file.arrayBuffer();
  const wb=XLSX.read(buf,{type:'array',cellDates:true});
  if(key==='filled'){
    const raw=XLSX.utils.sheet_to_json(wb.Sheets[wb.SheetNames[0]],{defval:null});
    filledData=raw.filter(r=>{
      const drug=String(r['Drug']??'').trim();
      const rxNum=String(r['Rx Number']??'').trim().replace(/\.0$/,'');
      const hasDate=r['Date']!=null;
      // Reject: no drug name, looks like a header echo, no valid Rx number, no date
      if(!drug || drug.toLowerCase()==='drug') return false;
      if(!rxNum || rxNum==='0' || isNaN(Number(rxNum))) return false;
      if(!hasDate) return false;
      return true;
    });
    filledData._rawCount = raw.length; // stash for logging
  } else {
    const ws=wb.Sheets[wb.SheetNames[0]];
    const raw=XLSX.utils.sheet_to_json(ws,{header:1,defval:null});
    let h=0;
    for(let i=0;i<Math.min(10,raw.length);i++) if(raw[i]&&String(raw[i][0]).toLowerCase().includes('processor')){h=i;break}
    const hdrs=raw[h];
    remitData=raw.slice(h+1).map(row=>{const o={};hdrs.forEach((k,i)=>o[k]=row[i]??null);return o}).filter(r=>r['Processor']);
  }
  zone.classList.add('loaded');
  document.getElementById(nameId).textContent='✓ '+file.name;
  if(filledData&&remitData) document.getElementById('analyzeBtn').classList.add('ready');
}

function sp(pct,msg){document.getElementById('progressFill').style.width=pct+'%';document.getElementById('progressText').textContent=msg}
const tick=()=>new Promise(r=>setTimeout(r,30));

// ── Helpers ───────────────────────────────────────────────────────────────────
const N=v=>isNaN(parseFloat(v))?0:parseFloat(v);
const $m=n=>'$'+Math.abs(n).toLocaleString('en-US',{minimumFractionDigits:2,maximumFractionDigits:2});
const $f=n=>n>=1e6?`$${(n/1e6).toFixed(2)}M`:n>=1e3?`$${(n/1e3).toFixed(1)}K`:`$${n.toFixed(2)}`;
const NF=n=>n.toLocaleString('en-US');
function sb(s){
  const c=s==='Paid in Full'?'bg':(s.includes('Partial')||s==='Underpaid')?'ba':(s==='Denied'||s==='No Remittance Found'||s==='No Payment')?'br':'bm';
  return`<span class="badge ${c}">${s}</span>`;
}

// ── Reconciliation ────────────────────────────────────────────────────────────
function reconcile(){
  const rMap={};
  for(const r of remitData){
    const rx=String(r['Rx']??'').trim().replace(/\.0$/,'');
    if(!rx) continue;
    if(!rMap[rx]) rMap[rx]={paid:0,paidC:0,deniedC:0,revC:0,procs:new Set()};
    const m=rMap[rx], amt=N(r['AmtPaid']), st=String(r['PayerStatus']??'').trim();
    m.paid+=amt;
    if(st==='Paid') m.paidC++;
    if(st==='Denied') m.deniedC++;
    if(st==='Reversed') m.revC++;
    if(r['Processor']) m.procs.add(String(r['Processor']).trim());
  }

  const insRx=filledData.filter(r=>N(r['Ins. Due'])>0);

  const merged=insRx.map(r=>{
    const rxNum=String(r['Rx Number']??'').trim().replace(/\.0$/,'');
    const insDue=N(r['Ins. Due']);
    const actCost=N(r['Actual Cost']);  // true outflow
    const copay=N(r['Copay / Patient Pay']);
    const m=rMap[rxNum]||null;
    const paid=m?m.paid:null;

    let status;
    if(paid===null){status='No Remittance Found'}
    else{
      const d=m.deniedC,v=m.revC;
      if(d>0&&paid<=0) status='Denied';
      else if(v>0&&paid<=0) status='Reversed';
      else if(d>0||v>0) status='Partially Denied/Reversed';
      else if(paid>=insDue*0.99) status='Paid in Full';
      else if(paid>0) status='Underpaid';
      else status='No Payment';
    }
    const gap=insDue-(paid??0);
    const trueMargin=insDue+copay-actCost;    return{drug:r['Drug']||'',rxNum,insDue,actCost,copay,paid:paid??0,status,gap,trueMargin,
           processors:m?[...m.procs].join(', '):'',date:r['Date']||null};
  });

  return{merged,insRx};
}

function buildSummaries(merged,allRows){
  const so=['No Remittance Found','Denied','No Payment','Reversed','Underpaid','Partially Denied/Reversed','Paid in Full'];
  const sMap={};
  so.forEach(s=>sMap[s]={cnt:0,due:0,paid:0,gap:0,trueMargin:0,copay:0});
  for(const r of merged){
    const s=sMap[r.status]||(sMap[r.status]={cnt:0,due:0,paid:0,gap:0,trueMargin:0});
    s.cnt++;s.due+=r.insDue;s.paid+=r.paid;s.gap+=r.gap;s.trueMargin+=r.trueMargin;s.copay+=r.copay||0;
  }

  const pMap={};
  for(const r of remitData){
    const p=String(r['Processor']??'').trim();
    if(!p) continue;
    if(!pMap[p]) pMap[p]={total:0,paidC:0,deniedC:0,revC:0,amtPaid:0};
    const m=pMap[p],st=String(r['PayerStatus']??'').trim();
    m.total++;
    if(st==='Paid'){m.paidC++;m.amtPaid+=N(r['AmtPaid'])}
    if(st==='Denied') m.deniedC++;
    if(st==='Reversed') m.revC++;
  }
  const procs=Object.entries(pMap).map(([name,v])=>({name,...v,payRate:v.total?v.paidC/v.total*100:0})).sort((a,b)=>b.amtPaid-a.amtPaid);

  // Top unpaid (by gap)
  const dgap={};
  for(const r of merged){
    if(r.gap<=0) continue;
    if(!dgap[r.drug]) dgap[r.drug]={cnt:0,gap:0,actCost:0,trueMargin:0,copay:0};
    dgap[r.drug].cnt++;dgap[r.drug].gap+=r.gap;dgap[r.drug].actCost+=r.actCost;dgap[r.drug].trueMargin+=r.trueMargin;dgap[r.drug].copay+=r.copay||0;
  }
  const topGap=Object.entries(dgap).map(([d,v])=>({drug:d,...v})).sort((a,b)=>b.gap-a.gap).slice(0,10);

  // True loss leaders (all rx, profitable = true_margin > 0 means actual cost < retail+copay)
  const dloss={};
  for(const r of allRows){
    const actC=N(r['Actual Cost']),retail=N(r['Retail']),copay=N(r['Copay / Patient Pay']);
    const tm=retail+copay-actC;
    if(tm>=0) continue;
    const d=r['Drug']||'';
    if(!dloss[d]) dloss[d]={cnt:0,loss:0};
    dloss[d].cnt++;dloss[d].loss+=tm;
  }
  const lossLeaders=Object.entries(dloss).map(([d,v])=>({drug:d,...v})).sort((a,b)=>a.loss-b.loss).slice(0,8);


  // Margin stars (ins Rx)
  const dmar={};
  for(const r of merged){
    if(!dmar[r.drug]) dmar[r.drug]={cnt:0,trueMargin:0,gap:0,copay:0};
    dmar[r.drug].cnt++;dmar[r.drug].trueMargin+=r.trueMargin;dmar[r.drug].gap+=r.gap;dmar[r.drug].copay+=r.copay||0;
  }
  const marginStars=Object.entries(dmar).map(([d,v])=>({drug:d,...v})).sort((a,b)=>b.trueMargin-a.trueMargin).slice(0,8);

  // Profitability counts
  let profA=0,lossA=0;
  for(const r of allRows){
    const retail=N(r['Retail']),copay=N(r['Copay / Patient Pay']);
    if(retail+copay-N(r['Actual Cost'])>=0) profA++; else lossA++;
  }

  return{sMap,so,procs,topGap,lossLeaders,marginStars,profA,lossA};
}

// ── Render ────────────────────────────────────────────────────────────────────
async function renderDashboard(merged,insRx,precomputedPBM=null){
  function step(name, fn){
    try{ fn(); }
    catch(e){
      const msg = `Step: ${name}\n\nError: ${e.message}\n\nStack:\n${e.stack||'(none)'}`;
      document.getElementById('errorMsg').textContent = msg;
      document.getElementById('errorOverlay').style.display = 'flex';
      log('CRASH in ' + name + ': ' + e.message, 'error');
      throw e;
    }
  }
  const allRows=filledData;
  log('render: building summaries…','dim');
  log('render: buildSummaries…','dim');
  const{sMap,so,procs,topGap,lossLeaders,marginStars,profA,lossA}=buildSummaries(merged,allRows);
  log('render: calculating totals…','dim');

  const totalDue   =insRx.reduce((a,r)=>a+N(r['Ins. Due']),0);
  const totalPaid  =merged.reduce((a,r)=>a+r.paid,0);
  const totalActual=allRows.reduce((a,r)=>a+N(r['Actual Cost']),0);
  const trueMargPot=merged.reduce((a,r)=>a+r.trueMargin,0);
  const recovery   =totalDue?totalPaid/totalDue*100:0;
  const actionable =merged.filter(r=>r.gap>0);
  const actGap     =actionable.reduce((a,r)=>a+r.gap,0);

  let period='Current Period';
  try{
    const validDate=allRows.map(r=>new Date(r['Date'])).find(d=>!isNaN(d?.getTime()));
    if(validDate) period=validDate.toLocaleDateString('en-US',{month:'long',year:'numeric'});
  }catch(e){log('Date detection error: '+e.message,'warn');}

  log('render: header + KPIs…','dim');
  document.getElementById('reportPeriod').textContent=`Insurance Reconciliation Report · ${period}`;
  document.getElementById('hdrRecovery').textContent=recovery.toFixed(1)+'%';

  // KPI row 1
  document.getElementById('k1').textContent=NF(allRows.length);
  document.getElementById('k1s').textContent=period;
  document.getElementById('k2').textContent=NF(insRx.length);
  document.getElementById('k2s').textContent=(insRx.length/allRows.length*100).toFixed(1)+'% of all fills';
  document.getElementById('k3').textContent=$f(totalDue);
  document.getElementById('k4').textContent=$f(totalPaid);
  document.getElementById('k5').textContent=$f(actGap);
  document.getElementById('k5s').textContent=NF(actionable.length)+' prescriptions';

  // KPI row 2
  const insActual=insRx.reduce((a,r)=>a+N(r['Actual Cost']),0);
  document.getElementById('k6').textContent=$f(insActual);
  document.getElementById('k7').textContent=$f(trueMargPot);
  document.getElementById('k7s').textContent=`if all insurance claims fully collected`;
  document.getElementById('k8').textContent=NF(lossA);
  document.getElementById('k8s').textContent=`${(lossA/(profA+lossA)*100).toFixed(1)}% of all fills`;
  document.getElementById('k9').textContent=(profA/(profA+lossA)*100).toFixed(1)+'%';
  document.getElementById('k9s').textContent=`${NF(lossA)} Rx still at loss (${(lossA/(profA+lossA)*100).toFixed(1)}%)`;

  // Alerts
  const noRem=sMap['No Remittance Found'];
  document.getElementById('alertRed').innerHTML=
    `<strong>${$m(actGap)} in unpaid claims across ${NF(actionable.length)} prescriptions.</strong>
     ${NF(noRem?.cnt??0)} Rx totaling <strong>${$m(noRem?.gap??0)}</strong> have no remittance on record.
     True margin potential of <strong>${$m(trueMargPot)}</strong> is at risk until these are resolved.`;

  // Recovery card
  document.getElementById('recBig').textContent=recovery.toFixed(1)+'%';
  document.getElementById('recBig').style.color=recovery>=85?'#5dd690':recovery>=60?'#f4a025':'#ff7070';
  document.getElementById('recBar').style.background=recovery>=85?'linear-gradient(90deg,var(--green),var(--teal))':recovery>=60?'linear-gradient(90deg,var(--amber),var(--gold))':'linear-gradient(90deg,var(--red),var(--amber))';
  setTimeout(()=>{document.getElementById('recBar').style.width=Math.min(recovery,100)+'%';},150);
  document.getElementById('recNote').innerHTML=
    `Industry target is <strong>85–95%</strong>. At ${recovery.toFixed(1)}% recovery, <strong>${$m(trueMargPot-totalPaid+insActual)}</strong>
     of true margin is sitting uncollected. Every percentage point recovered is worth ~<strong>${$m(totalDue/100)}</strong>.`;
  // Revenue Flow card
  const _rfItems=[
    {label:'Actual Drug Cost', val:totalActual, color:'#C0392B'},
    {label:'Total Ins. Due',   val:totalDue,    color:'#14a3a8'},
    {label:'Currently Paid',   val:totalPaid,   color:'#27AE60'},
    {label:'Copay Collected',  val:insRx.reduce((a,r)=>a+N(r['Copay / Patient Pay']),0), color:'#F4A025'},
  ];
  const _rfMax=Math.max(..._rfItems.map(i=>i.val));
  document.getElementById('revenueFlow').innerHTML=_rfItems.map(i=>`
    <div class="cost-row">
      <div class="cost-row-label">${i.label}</div>
      <div class="cost-bar-track">
        <div class="cost-bar-fill" style="width:${(i.val/_rfMax*100).toFixed(1)}%;background:${i.color}">${$f(i.val)}</div>
      </div>
    </div>`).join('');
  log('render: revenue flow…','dim');
  document.getElementById('revenueNote').innerHTML=
    `Drug cost is <strong>${$m(totalActual)}</strong>. Insurance owes <strong>${$m(totalDue)}</strong>
     but only <strong>${$m(totalPaid)}</strong> has been collected — <strong>${$m(actGap)}</strong> outstanding.
     Add copay of <strong>${$m(_rfItems[3].val)}</strong> and true margin potential is <strong>${$m(trueMargPot)}</strong>.`;

  // Status table
  log('render: status table…','dim');
  log('render: status table…','dim');
  const stb=document.getElementById('statusTableBody');stb.innerHTML='';
  so.forEach(s=>{
    const r=sMap[s];if(!r||r.cnt===0)return;
    const gp=r.gap<0,mp=r.trueMargin>0;
    stb.innerHTML+=`<tr>
      <td>${sb(s)}</td><td>${NF(r.cnt)}</td><td>${$m(r.due)}</td>
      <td>${$m(r.paid)}</td>
      <td style="color:${r.copay>0?'#f4a025':'var(--faint)'}">${r.copay>0?$m(r.copay):'—'}</td>
      <td class="${gp?'gn':'gp'}">${gp?'–':''}${$m(Math.abs(r.gap))}</td>
      <td class="${mp?'gn':'gp'}">${$m(r.trueMargin)}</td>
    </tr>`;
  });

  // Await a full browser layout pass before creating charts
  await new Promise(r=>requestAnimationFrame(r));

  // Donut
  log('render: donut chart…','dim');
  (()=>{let el=document.getElementById('donutChart');const chain=[];while(el){const cs=window.getComputedStyle(el);const r=el.getBoundingClientRect();chain.push(`${el.tagName}#${el.id||''}${el.className?'.'+String(el.className).trim().split(' ')[0]:''} display=${cs.display} w=${Math.round(r.width)} h=${Math.round(r.height)}`);el=el.parentElement;if(chain.length>10)break;}console.log('[ancestor-chain]\n'+chain.join('\n'));})();
  if(charts.donut) charts.donut.destroy();
  charts.donut=new Chart(document.getElementById('donutChart').getContext('2d'),{
    type:'doughnut',
    data:{labels:so.filter(s=>sMap[s]?.cnt>0),datasets:[{data:so.filter(s=>sMap[s]?.cnt>0).map(s=>sMap[s].cnt),
      backgroundColor:['#C0392B','#e74c3c','#b03020','#e67e22','#f4a025','#3498db','#27AE60'],
      borderColor:'#1a2a3e',borderWidth:3,hoverOffset:8}]},
    options:{cutout:'68%',responsive:true,maintainAspectRatio:false,
      plugins:{legend:{position:'right',labels:{color:'#7a95b0',font:{family:'DM Sans',size:10},padding:9,boxWidth:10}},
      tooltip:{callbacks:{label:ctx=>` ${ctx.label}: ${ctx.raw.toLocaleString()} Rx`}}}}
  });

  log('render: gap bar chart…','dim');
  if(charts.gapBar) charts.gapBar.destroy();
  const as=so.filter(s=>sMap[s]?.gap>0);
  charts.gapBar=new Chart(document.getElementById('gapBar').getContext('2d'),{
    type:'bar',
    data:{labels:as.map(s=>s.replace('No Remittance Found','No Remittance').replace('Partially Denied/Reversed','Partially Denied')),
      datasets:[{data:as.map(s=>sMap[s].gap),backgroundColor:['#C0392B','#e74c3c','#b03020','#e67e22','#f4a025'],borderRadius:5,borderSkipped:false}]},
    options:{indexAxis:'y',responsive:true,maintainAspectRatio:false,plugins:{legend:{display:false},
      tooltip:{callbacks:{label:ctx=>` ${$m(ctx.raw)}`}}},
      scales:{x:{ticks:{color:'#7a95b0',font:{size:9},callback:v=>$f(v)},grid:{color:'rgba(255,255,255,0.05)'},border:{color:'transparent'}},
        y:{ticks:{color:'#a0b4c8',font:{size:9}},grid:{display:false},border:{color:'transparent'}}}}
  });

  log('render: drug lists…','dim');
  // Unpaid list (with true margin indicator)
  const ul=document.getElementById('unpaidList');ul.innerHTML='';
  topGap.forEach((d,i)=>{
    const mgn=d.trueMargin;
    const mColor=mgn>0?'#5dd690':'#ff8080';
    const mLabel=mgn>0?`+${$m(mgn)} margin`:`${$m(mgn)} loss if paid`;
    const copayNote=d.copay>0?` · copay ${$m(d.copay)}`:'';
    ul.innerHTML+=`<li class="di">
      <div class="dr">${i+1}</div>
      <div><div class="dn">${d.drug}</div><div class="ds">${d.cnt} Rx · ${mLabel}${copayNote}</div></div>
      <div class="dv" style="color:#ff8080">${$m(d.gap)}</div>
    </li>`;
  });

  // Loss leaders (true, at actual cost)
  const ll=document.getElementById('lossList');ll.innerHTML='';
  lossLeaders.forEach((d,i)=>{
    ll.innerHTML+=`<li class="di">
      <div class="dr">${i+1}</div>
      <div><div class="dn">${d.drug}</div><div class="ds">${NF(d.cnt)} fills · actual cost exceeds revenue</div></div>
      <div class="dv" style="color:#ff7070">${$m(d.loss)}</div>
    </li>`;
  });
  document.getElementById('lossNote').innerHTML=
    `${NF(lossA)} Rx (${(lossA/(profA+lossA)*100).toFixed(1)}%) are unprofitable even at actual contract cost.
     These drugs have structural pricing issues — the actual drug cost exceeds what insurance + copay covers.
     <strong>Consider prior-auth review or formulary alternatives.</strong>`;

  log('render: profitability chart…','dim');
  if(charts.profit) charts.profit.destroy();
  charts.profit=new Chart(document.getElementById('profitChart').getContext('2d'),{
    type:'doughnut',
    data:{labels:[`Profitable at actual cost (${NF(profA)})`,`Loss at actual cost (${NF(lossA)})`],
      datasets:[{data:[profA,lossA],backgroundColor:['#27AE60','#C0392B'],borderColor:'#1a2a3e',borderWidth:3,hoverOffset:6}]},
    options:{cutout:'60%',responsive:true,maintainAspectRatio:false,
      plugins:{legend:{position:'bottom',labels:{color:'#7a95b0',font:{family:'DM Sans',size:9},padding:8,boxWidth:10}},
      tooltip:{callbacks:{label:ctx=>` ${ctx.label}: ${NF(ctx.raw)} Rx`}}}}
  });
  document.getElementById('profitNote').innerHTML=
    `<strong>${(profA/(profA+lossA)*100).toFixed(1)}%</strong> of all fills are profitable at actual cost. <strong>${NF(lossA)}</strong> fills (${(lossA/(profA+lossA)*100).toFixed(1)}%) have an actual drug cost that exceeds revenue — these need formulary or pricing review.`;

  log('render: margin stars…','dim');
  const ms=document.getElementById('marginList');ms.innerHTML='';
  marginStars.forEach((d,i)=>{
    const gapNote=d.gap>0?` · ${$m(d.gap)} still unpaid`:'';
    const copayMarg=d.copay>0?` · ${$m(d.copay)} copay`:'';
    ms.innerHTML+=`<li class="di">
      <div class="dr">${i+1}</div>
      <div><div class="dn">${d.drug}</div><div class="ds">${NF(d.cnt)} Rx${gapNote}${copayMarg}</div></div>
      <div class="dv" style="color:#5dd690">${$m(d.trueMargin)}</div>
    </li>`;
  });

  log('render: processor table…','dim');
  document.getElementById('procHeadline').textContent=`All ${procs.length} Insurance Processors — Pay Rate & Denial Analysis`;
  const pb=document.getElementById('procTableBody');pb.innerHTML='';
  procs.forEach(p=>{
    const pct=p.payRate,bc=pct>=90?'#27AE60':pct>=70?'#f4a025':'#C0392B',rc=pct>=90?'bg':pct>=70?'ba':'br';
    pb.innerHTML+=`<tr>
      <td><strong style="font-size:0.79rem">${p.name}</strong></td>
      <td>${NF(p.total)}</td><td>${NF(p.paidC)}</td>
      <td><span style="color:${p.deniedC>0?'#ff8080':'#7a95b0'}">${NF(p.deniedC)}</span></td>
      <td><span style="color:${p.revC>0?'#f4a025':'#7a95b0'}">${NF(p.revC)}</span></td>
      <td>${$m(p.amtPaid)}</td>
      <td><div class="pbw"><div class="pbb"><div class="pbf" style="width:${pct}%;background:${bc}"></div></div>
        <span class="badge ${rc}" style="min-width:42px;text-align:center">${pct.toFixed(1)}%</span></div></td>
    </tr>`;
  });

  document.getElementById('footerLeft').textContent=`Mahaska Drug Inc. · Uploaded files · ${period}`;

  log('render: PBM analysis…','dim');
  const pbmData=precomputedPBM||buildPBMAnalysis(merged,allRows);
  renderPBMSection(merged,allRows,pbmData);
  await renderExtendedAnalytics(merged,insRx,allRows,pbmData);

  // Wire all click handlers after DOM is built
  log('render: wiring click handlers…','dim');
  wireClickHandlers(merged,insRx,allRows,sMap,so,procs,topGap,lossLeaders,marginStars,profA,lossA);


}

// ── Extended Analytics ────────────────────────────────────────────────────────
async function renderExtendedAnalytics(merged, insRx, allRows, pbmData){
  log('render: extended analytics…','dim');

  // 1. Copay Collection Rate
  const withCopay=insRx.filter(r=>N(r['Copay / Patient Pay'])>0);
  const noCopay=insRx.filter(r=>!(N(r['Copay / Patient Pay'])>0));
  const copayAmt=withCopay.reduce((a,r)=>a+N(r['Copay / Patient Pay']),0);
  if(charts.copayDonut) charts.copayDonut.destroy();
  charts.copayDonut=new Chart(document.getElementById('copayDonut').getContext('2d'),{
    type:'doughnut',
    data:{labels:['Copay Collected','No Copay (Waived / Zero)'],datasets:[{
      data:[withCopay.length,noCopay.length],
      backgroundColor:['#27AE60','rgba(122,149,176,0.3)'],
      borderColor:'#1a2a3e',borderWidth:3,hoverOffset:8}]},
    options:{cutout:'65%',responsive:true,maintainAspectRatio:false,
      plugins:{legend:{position:'right',labels:{color:'#7a95b0',font:{family:'DM Sans',size:10},padding:8,boxWidth:10}},
        tooltip:{callbacks:{label:ctx=>`${ctx.label}: ${NF(ctx.raw)} Rx`}}}}
  });
  document.getElementById('copayRateNote').innerHTML=
    `<strong>${(withCopay.length/(insRx.length||1)*100).toFixed(1)}%</strong> of insurance Rx include a patient copay, totaling <strong>${$m(copayAmt)}</strong>. The remaining <strong>${NF(noCopay.length)}</strong> Rx had $0 copay — verify these are not improperly waived, as copay waivers can trigger compliance risk with certain payers.`;

  // 2. Claim Age Buckets
  const today=new Date();
  const unpaidMerged=merged.filter(r=>r.gap>0);
  const ageKeys=['0\u201330 days','31\u201360 days','61\u201390 days','91+ days'];
  const ageBuckets={};ageKeys.forEach(k=>{ageBuckets[k]={rows:[],dollars:0};});
  unpaidMerged.forEach(r=>{
    if(!r.date) return;
    const d=new Date(r.date);if(isNaN(d)) return;
    const days=Math.floor((today-d)/864e5);
    const k=days<=30?ageKeys[0]:days<=60?ageKeys[1]:days<=90?ageKeys[2]:ageKeys[3];
    ageBuckets[k].rows.push(r);ageBuckets[k].dollars+=r.gap;
  });
  const ageCounts=ageKeys.map(k=>ageBuckets[k].rows.length);
  const ageColors=['#27AE60','#f4a025','#e67e22','#C0392B'];
  if(charts.ageBar) charts.ageBar.destroy();
  charts.ageBar=new Chart(document.getElementById('ageBar').getContext('2d'),{
    type:'bar',
    data:{labels:ageKeys,datasets:[{data:ageCounts,backgroundColor:ageColors,borderRadius:5,borderSkipped:false}]},
    options:{responsive:true,maintainAspectRatio:false,
      plugins:{legend:{display:false},tooltip:{callbacks:{label:ctx=>`${NF(ctx.raw)} Rx \u00b7 ${$m(ageBuckets[ageKeys[ctx.dataIndex]].dollars)}`}}},
      scales:{x:{ticks:{color:'#a0b4c8',font:{size:10}},grid:{display:false},border:{color:'transparent'}},
        y:{ticks:{color:'#7a95b0',font:{size:10}},grid:{color:'rgba(255,255,255,0.05)'},border:{color:'transparent'}}}}
  });
  const over90=ageBuckets[ageKeys[3]];
  document.getElementById('ageNote').innerHTML=
    `<strong>${NF(over90.rows.length)}</strong> unpaid claims are over 90 days old, totaling <strong>${$m(over90.dollars)}</strong>. Claims past 90 days are typically beyond appeal windows — review for write-off vs. escalation.`;

  // 3. Network Participation
  function tierOf(proc){
    const p=String(proc||'').trim();
    if(VERT_INT_PBMS.includes(p)) return 'Vert. Integrated PBMs';
    if(SWITCH_NETWORKS.includes(p)) return 'Switching Networks';
    return 'Independent';
  }
  const tierVol={'Vert. Integrated PBMs':0,'Switching Networks':0,'Independent':0};
  const tierRev={'Vert. Integrated PBMs':0,'Switching Networks':0,'Independent':0};
  merged.forEach(r=>{const t=tierOf(r.processors);tierVol[t]++;tierRev[t]+=r.paid;});
  const tierLabs=Object.keys(tierVol);
  const totVol=merged.length||1;
  const totRev=merged.reduce((a,r)=>a+r.paid,0)||1;
  if(charts.networkBar) charts.networkBar.destroy();
  charts.networkBar=new Chart(document.getElementById('networkBar').getContext('2d'),{
    type:'bar',
    data:{labels:tierLabs,datasets:[
      {label:'Volume %',data:tierLabs.map(t=>+(tierVol[t]/totVol*100).toFixed(1)),backgroundColor:'rgba(13,115,119,0.75)',borderRadius:4,borderSkipped:false},
      {label:'Revenue %',data:tierLabs.map(t=>+(tierRev[t]/totRev*100).toFixed(1)),backgroundColor:'rgba(244,160,37,0.75)',borderRadius:4,borderSkipped:false}
    ]},
    options:{responsive:true,maintainAspectRatio:false,
      plugins:{legend:{position:'top',labels:{color:'#7a95b0',font:{family:'DM Sans',size:10},padding:8,boxWidth:10}},
        tooltip:{callbacks:{label:ctx=>`${ctx.dataset.label}: ${ctx.raw}%`}}},
      scales:{x:{ticks:{color:'#a0b4c8',font:{size:9}},grid:{display:false},border:{color:'transparent'}},
        y:{max:100,ticks:{color:'#7a95b0',font:{size:9},callback:v=>v+'%'},grid:{color:'rgba(255,255,255,0.05)'},border:{color:'transparent'}}}}
  });

  // 4. Period-Over-Period Trend
  let trendPeriods=[];
  try{
    const idxRaw=localStorage.getItem('recon:index');
    if(idxRaw){
      const idxArr=JSON.parse(idxRaw);
      for(const item of idxArr.slice(-12)){
        try{
          const raw=localStorage.getItem('recon:'+item.id);
          if(!raw) continue;
          const data=JSON.parse(raw);
          const rows=(data.slimM||[]).map(a=>({insDue:Number(a[3])||0,paid:Number(a[5])||0,gap:Number(a[7])||0}));
          const due=rows.reduce((s,r)=>s+r.insDue,0);
          const pd=rows.reduce((s,r)=>s+r.paid,0);
          const gp=rows.reduce((s,r)=>s+(r.gap>0?r.gap:0),0);
          trendPeriods.push({label:item.label||item.id,recovery:due?pd/due*100:0,gap:gp,pbmToll:data.pbmToll||0});
        }catch(_){}
      }
    }
  }catch(_){}
  const curDue=merged.reduce((a,r)=>a+r.insDue,0);
  const curPaid=merged.reduce((a,r)=>a+r.paid,0);
  const curGap=merged.filter(r=>r.gap>0).reduce((a,r)=>a+r.gap,0);
  const curLabel=(document.getElementById('reportPeriod')?.textContent?.split('\u00b7')[1]?.trim())||'Current';
  if(!trendPeriods.some(t=>t.label===curLabel))
    trendPeriods.push({label:curLabel,recovery:curDue?curPaid/curDue*100:0,gap:curGap,pbmToll:pbmData?.pbmToll||0});
  if(charts.trendLine) charts.trendLine.destroy();
  const trendNote=document.getElementById('trendNote');
  const trendCanvas=document.getElementById('trendLine');
  if(trendPeriods.length<2){
    trendCanvas.style.display='none';
    trendNote.innerHTML='Save a reconciliation each period to build a trend. Once two or more periods are saved, this chart will show recovery rate, unpaid gap, and PBM toll month-over-month.';
  } else {
    trendCanvas.style.display='';trendNote.innerHTML='';
    charts.trendLine=new Chart(trendCanvas.getContext('2d'),{
      type:'line',
      data:{labels:trendPeriods.map(t=>t.label),datasets:[
        {label:'Recovery %',data:trendPeriods.map(t=>+t.recovery.toFixed(1)),borderColor:'#27AE60',backgroundColor:'rgba(39,174,96,0.1)',tension:0.3,yAxisID:'yP',pointRadius:5},
        {label:'Unpaid Gap $',data:trendPeriods.map(t=>Math.round(t.gap)),borderColor:'#C0392B',backgroundColor:'rgba(192,57,43,0.1)',tension:0.3,yAxisID:'yD',pointRadius:5},
        {label:'PBM Toll $',data:trendPeriods.map(t=>Math.round(t.pbmToll)),borderColor:'#f4a025',backgroundColor:'rgba(244,160,37,0.1)',tension:0.3,yAxisID:'yD',pointRadius:5}
      ]},
      options:{responsive:true,maintainAspectRatio:false,
        plugins:{legend:{position:'top',labels:{color:'#7a95b0',font:{family:'DM Sans',size:10},padding:8,boxWidth:10}},
          tooltip:{callbacks:{label:ctx=>ctx.dataset.yAxisID==='yP'?` ${ctx.raw}%`:` ${$m(ctx.raw)}`}}},
        scales:{
          x:{ticks:{color:'#a0b4c8',font:{size:10}},grid:{display:false},border:{color:'transparent'}},
          yP:{position:'left',ticks:{color:'#7a95b0',font:{size:9},callback:v=>v+'%'},grid:{color:'rgba(255,255,255,0.05)'},border:{color:'transparent'}},
          yD:{position:'right',ticks:{color:'#7a95b0',font:{size:9},callback:v=>$f(v)},grid:{display:false},border:{color:'transparent'}}}}
    });
  }

  // 5. Quantity / Days Supply Proxy
  const qtyMap={};
  allRows.forEach(r=>{qtyMap[String(r['Rx Number']||'').trim().replace(/\.0$/,'')]=N(r['Quan.']);});
  const qBuckets={'1\u201330':{rows:[],paid:0},'31\u201360':{rows:[],paid:0},'61\u201390':{rows:[],paid:0},'91\u2013180':{rows:[],paid:0},'181+':{rows:[],paid:0}};
  merged.forEach(r=>{
    const qty=qtyMap[String(r.rxNum||'').trim().replace(/\.0$/,'')]||0;
    const k=qty<=30?'1\u201330':qty<=60?'31\u201360':qty<=90?'61\u201390':qty<=180?'91\u2013180':'181+';
    qBuckets[k].rows.push(r);
    if(r.status==='Paid in Full'||r.paid>0) qBuckets[k].paid++;
  });
  const qLabs=Object.keys(qBuckets).filter(k=>qBuckets[k].rows.length>0);
  const qRates=qLabs.map(k=>qBuckets[k].rows.length?+(qBuckets[k].paid/qBuckets[k].rows.length*100).toFixed(1):0);
  const qCounts=qLabs.map(k=>qBuckets[k].rows.length);
  if(charts.qtyBar) charts.qtyBar.destroy();
  charts.qtyBar=new Chart(document.getElementById('qtyBar').getContext('2d'),{
    type:'bar',
    data:{labels:qLabs,datasets:[{label:'Pay Rate %',data:qRates,
      backgroundColor:qRates.map(r=>r>=85?'rgba(39,174,96,0.75)':r>=70?'rgba(244,160,37,0.75)':'rgba(192,57,43,0.75)'),
      borderRadius:5,borderSkipped:false}]},
    options:{responsive:true,maintainAspectRatio:false,
      plugins:{legend:{display:false},tooltip:{callbacks:{label:ctx=>`Pay Rate: ${ctx.raw}% (${NF(qCounts[ctx.dataIndex])} Rx)`}}},
      scales:{
        x:{ticks:{color:'#a0b4c8',font:{size:10}},grid:{display:false},border:{color:'transparent'},
          title:{display:true,text:'Quantity Dispensed (Units)',color:'#7a95b0',font:{size:10}}},
        y:{max:100,ticks:{color:'#7a95b0',font:{size:10},callback:v=>v+'%'},grid:{color:'rgba(255,255,255,0.05)'},border:{color:'transparent'}}}}
  });
  document.getElementById('qtyNote').innerHTML=`Quantity dispensed is a proxy for days supply. Patterns in pay rate across quantity tiers may indicate PBM restrictions on extended fills or high-quantity compounds. Variations by drug type are expected.`;

  // 6. Denial Reason Codes
  const reasonCols=['RejectCode','Reject Code','DenialReason','Denial Reason','RejectReason','Additional Message','Reject Description'];
  const reasonCol=remitData&&remitData.length?reasonCols.find(c=>c in (remitData[0]||{})):null;
  const denialContent=document.getElementById('denialContent');
  const denialWrap=document.getElementById('denialChartWrap');
  if(!reasonCol){
    denialWrap.style.display='none';
    denialContent.innerHTML=`<div class="infobox" style="margin-top:8px;font-size:0.78rem">Denial reason code column not detected in remittance data. Common column names searched: <em>${reasonCols.join(', ')}</em>. If your export includes denial codes, ensure the column matches one of these names.</div>`;
  } else {
    const rCounts={};
    remitData.forEach(r=>{
      const st=String(r['PayerStatus']||r['Status']||'').toLowerCase();
      if(!st.includes('denied')&&!st.includes('reject')) return;
      const code=String(r[reasonCol]||'Unknown').trim()||'Unknown';
      rCounts[code]=(rCounts[code]||0)+1;
    });
    const topR=Object.entries(rCounts).sort((a,b)=>b[1]-a[1]).slice(0,10);
    if(!topR.length){
      denialWrap.style.display='none';
      denialContent.innerHTML=`<div class="infobox" style="margin-top:8px;font-size:0.78rem">No denial reason codes found for this period.</div>`;
    } else {
      denialWrap.style.display='';denialContent.innerHTML='';
      if(charts.denialBar) charts.denialBar.destroy();
      charts.denialBar=new Chart(document.getElementById('denialBar').getContext('2d'),{
        type:'bar',
        data:{labels:topR.map(([k])=>k),datasets:[{data:topR.map(([,v])=>v),backgroundColor:'rgba(192,57,43,0.75)',borderRadius:5,borderSkipped:false}]},
        options:{indexAxis:'y',responsive:true,maintainAspectRatio:false,
          plugins:{legend:{display:false},tooltip:{callbacks:{label:ctx=>` ${NF(ctx.raw)} denials`}}},
          scales:{
            x:{ticks:{color:'#7a95b0',font:{size:10}},grid:{color:'rgba(255,255,255,0.05)'},border:{color:'transparent'}},
            y:{ticks:{color:'#a0b4c8',font:{size:10}},grid:{display:false},border:{color:'transparent'}}}}
      });
    }
  }
  log('render: extended analytics \u2713','ok');
}

// ── Verbose log ───────────────────────────────────────────────────────────────
function log(msg, type='info'){
  const body = document.getElementById('logBody');
  if(!body) return;
  const ts = new Date().toLocaleTimeString('en-US',{hour12:false,hour:'2-digit',minute:'2-digit',second:'2-digit'});
  const line = document.createElement('div');
  line.className = 'log-'+type;
  line.textContent = `[${ts}] ${msg}`;
  body.appendChild(line);
  body.scrollTop = body.scrollHeight;
}

function toggleLog(btn){
  btn.classList.toggle('open');
  document.getElementById('logPanel').classList.toggle('open');
}

// ── Main ──────────────────────────────────────────────────────────────────────
async function runAnalysis(){
  document.getElementById('progressArea').style.display='block';
  document.getElementById('analyzeBtn').style.opacity='0.5';
  document.getElementById('analyzeBtn').style.pointerEvents='none';
  document.getElementById('logBody').innerHTML='';

  try {
    await tick(); sp(10,'Reading Rx Filled file…');
    log(`Rx Filled loaded — ${filledData.length.toLocaleString()} rows`, 'ok');
    const stripped = (filledData._rawCount||filledData.length) - filledData.length;
    if(stripped > 0) log(`Stripped ${stripped} non-prescription row${stripped>1?'s':''} (totals, blanks, headers)`, 'warn');
    log(`Columns: ${Object.keys(filledData[0]||{}).join(', ')}`, 'dim');

    await tick(); sp(20,'Reading Remittance file…');
    log(`Remittance loaded — ${remitData.length.toLocaleString()} rows`, 'ok');
    // Normalize inconsistent processor name spellings
    remitData.forEach(r=>{ if(r['Processor']==='Optum Rx') r['Processor']='OptumRx'; });
    log(`Processors found: ${[...new Set(remitData.map(r=>r['Processor']).filter(Boolean))].length}`, 'dim');

    await tick(); sp(30,'Checking required columns…');
    const requiredFilled = ['Rx Number','Ins. Due','Actual Cost','Drug','Date'];
    const missingFilled = requiredFilled.filter(c=>!(c in (filledData[0]||{})));
    if(missingFilled.length){
      missingFilled.forEach(c=>log(`Missing column in Rx Filled: "${c}"`, 'error'));
      throw new Error(`Rx Filled missing columns: ${missingFilled.join(', ')}`);
    }
    log(`Required Rx Filled columns: ✓`, 'ok');
    const requiredRemit = ['Rx','AmtPaid','PayerStatus','Processor'];
    const missingRemit = requiredRemit.filter(c=>!(c in (remitData[0]||{})));
    if(missingRemit.length){
      missingRemit.forEach(c=>log(`Missing column in Remittance: "${c}"`, 'error'));
      throw new Error(`Remittance missing columns: ${missingRemit.join(', ')}`);
    }
    log(`Required Remittance columns: ✓`, 'ok');

    await tick(); sp(40,'Indexing remittance by Rx number…');
    log(`Building remittance lookup map…`, 'step');
    const insRxCount = filledData.filter(r=>N(r['Ins. Due'])>0).length;
    log(`Insurance Rx to reconcile: ${insRxCount.toLocaleString()}`, 'info');

    await tick(); sp(55,'Matching prescriptions to payments…');
    log(`Running reconciliation…`, 'step');
    let merged, insRx;
    try {
      const result = reconcile();
      merged = result.merged;
      insRx  = result.insRx;
    } catch(e) {
      log(`reconcile() threw: ${e.message}`, 'error');
      log(e.stack||'(no stack)', 'dim');
      throw e;
    }
    log(`Reconciled ${merged.length.toLocaleString()} insurance Rx`, 'ok');
    const badDates = merged.filter(r=>r.date && isNaN(new Date(r.date).getTime())).length;
    if(badDates > 0) log(`${badDates} Rx have unparseable dates — will show as "—" in detail views`, 'warn');
    else log(`All Rx dates parsed successfully`, 'dim');

    const statusCounts = {};
    merged.forEach(r=>{ statusCounts[r.status]=(statusCounts[r.status]||0)+1; });
    Object.entries(statusCounts).sort((a,b)=>b[1]-a[1]).forEach(([s,n])=>
      log(`  ${s}: ${n.toLocaleString()}`, s.includes('Found')||s==='Denied'?'warn':'dim'));

    const paid   = merged.reduce((a,r)=>a+r.paid,0);
    const due    = insRx.reduce((a,r)=>a+N(r['Ins. Due']),0);
    const gap    = merged.filter(r=>r.gap>0).reduce((a,r)=>a+r.gap,0);
    log(`Total ins. due: $${due.toLocaleString('en-US',{minimumFractionDigits:2,maximumFractionDigits:2})}`, 'info');
    log(`Total paid:     $${paid.toLocaleString('en-US',{minimumFractionDigits:2,maximumFractionDigits:2})}`, 'info');
    log(`Unpaid gap:     $${gap.toLocaleString('en-US',{minimumFractionDigits:2,maximumFractionDigits:2})}`, gap>0?'warn':'ok');

    await tick(); sp(70,'Building summaries…');
    log(`Building status and processor summaries…`, 'step');
    await tick(); sp(82,'Rendering charts…');
    log(`Rendering dashboard…`, 'step');
    document.getElementById('uploadScreen').style.display='none';
    document.getElementById('dashboard').style.display='block';
    await tick();
    try {
      await renderDashboard(merged, insRx);
    } catch(e) {
      document.getElementById('dashboard').style.display='none';
      document.getElementById('uploadScreen').style.display='flex';
      log(`renderDashboard() threw: ${e.message}`, 'error');
      log(e.stack||'(no stack)', 'dim');
      throw e;
    }
    log(`Charts rendered ✓`, 'ok');

    await tick(); sp(95,'Wiring interactions…');
    if(remitData) log(`PBM toll this period: ${$m(buildPBMAnalysis(merged,filledData).pbmToll)} (denials + clawbacks + below-NADAC)`,'warn');
    log(`Click handlers wired ✓`, 'ok');

    sp(100,'Complete ✓');
    log(`Reconciliation complete`, 'ok');

  } catch(e) {
    sp(0,'');
    document.getElementById('progressText').textContent='❌ Error — see verbose output below';
    document.getElementById('progressFill').style.background='var(--red)';
    log(`FATAL: ${e.message}`, 'error');
    // Auto-open log on error
    const tog = document.getElementById('logToggle');
    if(!tog.classList.contains('open')) toggleLog(tog);
    // Re-enable button so user can retry
    document.getElementById('analyzeBtn').style.opacity='1';
    document.getElementById('analyzeBtn').style.pointerEvents='auto';
  }
}

function resetToUpload(){
  filledData=remitData=null;
  ['dropFilled','dropRemit'].forEach(id=>document.getElementById(id).classList.remove('loaded'));
  ['filledName','remitName'].forEach(id=>document.getElementById(id).textContent='—');
  ['fileFilled','fileRemit'].forEach(id=>document.getElementById(id).value='');
  document.getElementById('analyzeBtn').classList.remove('ready');
  document.getElementById('progressArea').style.display='none';
  document.getElementById('dashboard').style.display='none';
  document.getElementById('uploadScreen').style.display='flex';
  Object.values(charts).forEach(c=>c?.destroy());charts={};
}

// ── PBM Classification ────────────────────────────────────────────────────────
const VERT_INT_PBMS  = ['CVS Caremark','OptumRx','Optum Rx','Prime Therapeutics'];
const SWITCH_NETWORKS  = ['McKesson*','Savrx','Change Healthcare'];
const ALL_PBMS  = [...VERT_INT_PBMS,...SWITCH_NETWORKS];
function pbmType(p){ return VERT_INT_PBMS.includes(p)?'Vertically Integrated PBM':SWITCH_NETWORKS.includes(p)?'Switching Network':'Independent'; }
function isPBM(p){ return ALL_PBMS.includes(p); }

function buildPBMAnalysis(merged, allRows){
  const nadacMap={};
  allRows.forEach(r=>{
    const rx=String(r['Rx Number']??'').trim().replace(/\.0$/,'');
    nadacMap[rx]={nadac:N(r['NADAC Based Cost']),actCost:N(r['Actual Cost']),drug:r['Drug']||''};
  });

  // Clawbacks: Reversed + negative AmtPaid
  const clawbackByProc={};
  remitData.forEach(r=>{
    if(String(r['PayerStatus']||'').trim()!=='Reversed') return;
    const amt=N(r['AmtPaid']); if(amt>=0) return;
    const proc=String(r['Processor']||'').trim();
    if(!clawbackByProc[proc]) clawbackByProc[proc]={count:0,total:0,pbm:isPBM(proc),rows:[]};
    clawbackByProc[proc].count++;
    clawbackByProc[proc].total+=amt;
    clawbackByProc[proc].rows.push(r);
  });
  const clawbacks=Object.entries(clawbackByProc)
    .map(([p,v])=>({proc:p,count:v.count,total:Math.abs(v.total),pbm:v.pbm,rows:v.rows}))
    .sort((a,b)=>b.total-a.total);

  // Below-NADAC: Paid rows where AmtPaid < NADAC Based Cost
  const belowNadacByProc={};
  const belowNadacRows=[];
  remitData.forEach(r=>{
    if(String(r['PayerStatus']||'').trim()!=='Paid') return;
    const rx=String(r['Rx']??'').trim();
    const nd=nadacMap[rx]; if(!nd||nd.nadac<=0) return;
    const paid=N(r['AmtPaid']);
    const shortfall=nd.nadac-paid; if(shortfall<=0) return;
    const proc=String(r['Processor']||'').trim();
    if(!belowNadacByProc[proc]) belowNadacByProc[proc]={count:0,shortfall:0,pbm:isPBM(proc)};
    belowNadacByProc[proc].count++;
    belowNadacByProc[proc].shortfall+=shortfall;
    belowNadacRows.push({...r, shortfall, nadac:nd.nadac, drug:nd.drug, proc});
  });
  const belowNadac=Object.entries(belowNadacByProc)
    .map(([p,v])=>({proc:p,count:v.count,shortfall:v.shortfall,pbm:v.pbm}))
    .sort((a,b)=>b.shortfall-a.shortfall);

  // Payment lag
  const lagByProc={};
  remitData.forEach(r=>{
    if(String(r['PayerStatus']||'').trim()!=='Paid') return;
    const fd=new Date(r['FillDate']), pd=new Date(r['PaymentDate']);
    if(isNaN(fd.getTime())||isNaN(pd.getTime())) return;
    const days=Math.round((pd-fd)/(864e5));
    if(days<0||days>365) return;
    const proc=String(r['Processor']||'').trim();
    if(!lagByProc[proc]) lagByProc[proc]={days:[],pbm:isPBM(proc),type:pbmType(proc)};
    lagByProc[proc].days.push(days);
  });
  const lagList=Object.entries(lagByProc).map(([p,v])=>{
    const s=[...v.days].sort((a,b)=>a-b);
    return{proc:p,avg:+(s.reduce((a,b)=>a+b,0)/s.length).toFixed(1),
      median:s[Math.floor(s.length/2)]||0,count:s.length,pbm:v.pbm,type:v.type};
  }).sort((a,b)=>a.avg-b.avg);

  // Group stats (PBM type level)
  const grpStats={'Vertically Integrated PBM':{total:0,paid:0,denied:0,reversed:0,amtPaid:0},
                  'Switching Network':{total:0,paid:0,denied:0,reversed:0,amtPaid:0},
                  'Independent':{total:0,paid:0,denied:0,reversed:0,amtPaid:0}};
  remitData.forEach(r=>{
    const t=pbmType(String(r['Processor']||'').trim());
    const st=String(r['PayerStatus']||'').trim();
    grpStats[t].total++;
    if(st==='Paid'){grpStats[t].paid++;grpStats[t].amtPaid+=N(r['AmtPaid']);}
    if(st==='Denied')   grpStats[t].denied++;
    if(st==='Reversed') grpStats[t].reversed++;
  });

  // Denied $ by PBM
  let pbmDeniedAmt=0;
  merged.forEach(r=>{
    if(r.status==='Denied'&&r.processors.split(', ').some(p=>isPBM(p)))
      pbmDeniedAmt+=r.insDue;
  });

  const totalClawback=clawbacks.filter(c=>c.pbm).reduce((a,c)=>a+c.total,0);
  const totalBelowNadac=belowNadac.filter(b=>b.pbm).reduce((a,b)=>a+b.shortfall,0);
  const pbmToll=pbmDeniedAmt+totalClawback+totalBelowNadac;

  return{clawbacks,belowNadac,belowNadacRows,lagList,grpStats,pbmDeniedAmt,totalClawback,totalBelowNadac,pbmToll};
}

function renderPBMSection(merged, allRows, pbm){
  const{clawbacks,belowNadac,belowNadacRows,lagList,grpStats,pbmDeniedAmt,totalClawback,totalBelowNadac,pbmToll}=pbm;
  const bigPBM=grpStats['Vertically Integrated PBM'], indep=grpStats['Independent'];
  const pbmPayRate=bigPBM.total?(bigPBM.paid/bigPBM.total*100):0;
  const pbmDenyRate=bigPBM.total?(bigPBM.denied/bigPBM.total*100):0;
  const indPayRate=indep.total?(indep.paid/indep.total*100):0;
  const indDenyRate=indep.total?(indep.denied/indep.total*100):0;
  const cvsCB=clawbacks.find(c=>c.proc==='CVS Caremark');

  document.getElementById('pbmAlertText').innerHTML=
    `<strong>Estimated PBM impact this period: ${$m(pbmToll)}.</strong>
     Vertically Integrated PBMs deny <strong>${pbmDenyRate.toFixed(1)}%</strong> of claims vs
     <strong>${indDenyRate.toFixed(1)}%</strong> for independent processors — a
     <strong>${(pbmDenyRate/Math.max(indDenyRate,0.1)).toFixed(0)}×</strong> higher denial rate.
     CVS Caremark alone clawed back <strong>${$m(cvsCB?.total||0)}</strong> after initially paying it.`;

  document.getElementById('pbmToll').textContent=$f(pbmToll);
  document.getElementById('pbmDenialRate').textContent=pbmDenyRate.toFixed(1)+'%';
  document.getElementById('pbmDenialRateSub').textContent=`vs ${indDenyRate.toFixed(1)}% independent — ${(pbmDenyRate/Math.max(indDenyRate,0.1)).toFixed(0)}× higher`;
  document.getElementById('pbmClawback').textContent=$f(totalClawback);
  document.getElementById('pbmClawbackSub').textContent=`${clawbacks.filter(c=>c.pbm).reduce((a,c)=>a+c.count,0).toLocaleString()} reversal events from PBMs`;
  document.getElementById('pbmBelowNadac').textContent=$f(totalBelowNadac);
  document.getElementById('pbmBelowNadacSub').textContent=`${belowNadac.filter(b=>b.pbm).reduce((a,b)=>a+b.count,0).toLocaleString()} Rx paid below federal benchmark`;

  // PBM vs Independent comparison bars
  const rows=[
    {label:'Pay Rate',    pbmV:pbmPayRate, indV:indPayRate, fmt:v=>v.toFixed(1)+'%', goodHigh:true},
    {label:'Denial Rate', pbmV:pbmDenyRate,indV:indDenyRate,fmt:v=>v.toFixed(1)+'%', goodHigh:false},
    {label:'Avg Pmt Lag',
      pbmV:lagList.filter(l=>l.type==='Vertically Integrated PBM').reduce((s,l,_,a)=>s+l.avg/a.length,0),
      indV:lagList.filter(l=>l.type==='Independent').reduce((s,l,_,a)=>s+l.avg/a.length,0),
      fmt:v=>v.toFixed(1)+' d', goodHigh:false},
  ];
  document.getElementById('pbmVsIndep').innerHTML=rows.map(row=>{
    const mx=Math.max(row.pbmV,row.indV)||1;
    const pbmBad=row.goodHigh?(row.pbmV<row.indV):(row.pbmV>row.indV);
    return`<div class="pbm-compare-row">
      <div class="pbm-compare-label">${row.label}</div>
      <div class="pbm-compare-bars">
        <div class="pbm-bar-line">
          <div class="pbm-bar-name" style="color:${pbmBad?'#ff8080':'#f4a025'}">Vertically Integrated PBMs</div>
          <div class="pbm-bar-track"><div class="pbm-bar-fill" style="width:${(row.pbmV/mx*100).toFixed(1)}%;background:${pbmBad?'#C0392B':'#f4a025'}"></div></div>
          <div class="pbm-bar-val" style="color:${pbmBad?'#ff8080':'#f4a025'}">${row.fmt(row.pbmV)}</div>
        </div>
        <div class="pbm-bar-line">
          <div class="pbm-bar-name" style="color:#5dd690">Independent</div>
          <div class="pbm-bar-track"><div class="pbm-bar-fill" style="width:${(row.indV/mx*100).toFixed(1)}%;background:#27AE60"></div></div>
          <div class="pbm-bar-val" style="color:#5dd690">${row.fmt(row.indV)}</div>
        </div>
      </div>
    </div>`;
  }).join('');

  // Clawback list
  const cl=document.getElementById('clawbackList');cl.innerHTML='';
  clawbacks.slice(0,8).forEach((c,i)=>{
    const tag=c.pbm?`<span class="badge br" style="font-size:0.6rem;padding:1px 5px;margin-left:4px">PBM</span>`:'';
    cl.insertAdjacentHTML('beforeend',`<li class="di clickable" id="cb-row-${i}">
      <div class="dr">${i+1}</div>
      <div><div class="dn">${c.proc}${tag}</div><div class="ds">${NF(c.count)} reversals clawed back</div></div>
      <div class="dv" style="color:#ff8080">−${$m(c.total)}</div>
    </li>`);
    document.getElementById(`cb-row-${i}`)?.addEventListener('click',()=>{
      const rows=c.rows.map(r=>({
        date:r['PaymentDate']||null, rxNum:String(r['Rx']||''), drug:nadacDrugName(r['Rx'],allRows),
        insDue:N(r['AmtDue']), actCost:0, paid:N(r['AmtPaid']),
        gap:-N(r['AmtPaid']), trueMargin:0, status:'Reversed', processors:c.proc
      }));
      showDrillDown(`Clawbacks: ${c.proc}`,`${NF(c.count)} reversals — ${$m(c.total)} taken back`,rows,'insurance');
    });
  });
  document.getElementById('clawbackNote').innerHTML=
    `Total recouped across all processors: <strong>${$m(clawbacks.reduce((a,c)=>a+c.total,0))}</strong>.
     PBM reversals are often DIR (Direct &amp; Indirect Remuneration) fees applied <em>retroactively</em> —
     money paid, then taken back months later without appeal rights.`;

  // Below-NADAC list
  const bn=document.getElementById('belowNadacList');bn.innerHTML='';
  belowNadac.slice(0,8).forEach((b,i)=>{
    const tag=b.pbm?`<span class="badge br" style="font-size:0.6rem;padding:1px 5px;margin-left:4px">PBM</span>`:'';
    bn.insertAdjacentHTML('beforeend',`<li class="di clickable" id="bn-row-${i}">
      <div class="dr">${i+1}</div>
      <div><div class="dn">${b.proc}${tag}</div><div class="ds">${NF(b.count)} Rx paid below NADAC</div></div>
      <div class="dv" style="color:#ff8080">−${$m(b.shortfall)}</div>
    </li>`);
    document.getElementById(`bn-row-${i}`)?.addEventListener('click',()=>{
      const rows=belowNadacRows.filter(r=>r.proc===b.proc).map(r=>({
        date:r['FillDate']||null, rxNum:String(r['Rx']||''), drug:r.drug,
        insDue:r.nadac, actCost:r.nadac, paid:N(r['AmtPaid']),
        gap:r.shortfall, trueMargin:0, status:'Underpaid (Below NADAC)', processors:b.proc
      }));
      showDrillDown(`Below-NADAC: ${b.proc}`,`${NF(b.count)} Rx — ${$m(b.shortfall)} below federal benchmark`,rows,'insurance');
    });
  });
  document.getElementById('belowNadacNote').innerHTML=
    `NADAC is the <strong>federal drug cost benchmark</strong>. When a PBM pays below NADAC,
     they're reimbursing less than what CMS says the drug costs — using proprietary MAC lists
     to shift margin from your pharmacy to their bottom line.`;

  // Payment lag chart
  if(charts.lag) charts.lag.destroy();
  const lagData=lagList.filter(l=>l.count>=5).sort((a,b)=>b.avg-a.avg).slice(0,12);
  charts.lag=new Chart(document.getElementById('lagChart').getContext('2d'),{
    type:'bar',
    data:{labels:lagData.map(l=>l.proc),
      datasets:[{label:'Avg Days',data:lagData.map(l=>l.avg),
        backgroundColor:lagData.map(l=>isPBM(l.proc)?'rgba(192,57,43,0.8)':'rgba(39,174,96,0.8)'),
        borderRadius:4,borderSkipped:false}]},
    options:{indexAxis:'y',responsive:true,maintainAspectRatio:false,
      plugins:{legend:{display:false},
        tooltip:{callbacks:{label:ctx=>`${ctx.raw} days avg (${lagData[ctx.dataIndex].count} claims)`}}},
      scales:{
        x:{ticks:{color:'#7a95b0',font:{size:9},callback:v=>v+'d'},
           grid:{color:'rgba(255,255,255,0.05)'},border:{color:'transparent'}},
        y:{ticks:{color:lagData.map(l=>isPBM(l.proc)?'#ff8080':'#5dd690'),font:{size:9}},
           grid:{display:false},border:{color:'transparent'}}
      }
  }});
}

function nadacDrugName(rx, allRows){
  const r=allRows.find(row=>String(row['Rx Number']||'').trim().replace(/\.0$/,'')==String(rx||'').trim());
  return r?.['Drug']||'—';
}

function printDashboard(){
  // Briefly set document title so the PDF filename is meaningful
  const orig=document.title;
  const period=document.getElementById('reportPeriod')?.textContent||'Reconciliation';
  document.title=`Mahaska Drug — ${period}`;
  window.print();
  document.title=orig;
}


// ══════════════════════════════════════════════════════════════════════════════
// SAVE / LOAD RECONCILIATIONS
// ══════════════════════════════════════════════════════════════════════════════
function genId(){ return Date.now().toString(36)+Math.random().toString(36).slice(2,6); }

// Slim a merged row for storage
function slimM(r){
  return{g:r.drug,n:r.rxNum,i:+r.insDue.toFixed(2),a:+r.actCost.toFixed(2),
    c:+r.copay.toFixed(2),p:+r.paid.toFixed(2),s:r.status,
    x:+r.gap.toFixed(2),m:+r.trueMargin.toFixed(2),
    o:r.processors||'',d:r.date?new Date(r.date).toISOString().slice(0,10):null};
}
// Expand a slim merged row
function expandM(r){
  return{drug:r.g,rxNum:r.n,insDue:r.i,actCost:r.a,copay:r.c,paid:r.p,
    status:r.s,gap:r.x,trueMargin:r.m,processors:r.o,date:r.d};
}
// Slim a filled row for storage
function slimF(r){
  return{g:r['Drug']||'',n:String(r['Rx Number']||'').replace(/\.0$/,''),
    d:r['Date']?new Date(r['Date']).toISOString().slice(0,10):null,
    a:+N(r['Actual Cost']).toFixed(2),re:+N(r['Retail']).toFixed(2),
    c:+N(r['Copay / Patient Pay']).toFixed(2),
    nb:+N(r['NADAC Based Cost']).toFixed(2),i:+N(r['Ins. Due']).toFixed(2)};
}
// Expand a slim filled row
function expandF(r){
  return{'Drug':r.g,'Rx Number':r.n,'Date':r.d,'Actual Cost':r.a,
    'Retail':r.re,'Copay / Patient Pay':r.c,'NADAC Based Cost':r.nb,'Ins. Due':r.i};
}
// Slim PBM rows for storage
function slimPBM(pbm){
  const clawbacks=pbm.clawbacks.map(c=>({...c,
    rows:(c.rows||[]).map(r=>({
      rx:String(r['Rx']||''),amt:+N(r['AmtPaid']).toFixed(2),
      due:+N(r['AmtDue']).toFixed(2),
      pd:r['PaymentDate']?new Date(r['PaymentDate']).toISOString().slice(0,10):null
    }))
  }));
  const belowNadacRows=(pbm.belowNadacRows||[]).map(r=>({
    rx:String(r['Rx']||''),amt:+N(r['AmtPaid']).toFixed(2),
    na:+N(r.nadac).toFixed(2),g:r.drug||'',p:r.proc||'',
    fd:r['FillDate']?new Date(r['FillDate']).toISOString().slice(0,10):null
  }));
  const{clawbackRows:_c,belowNadacRows:_b,...rest}=pbm;
  return{...rest,clawbacks,belowNadacRows};
}
// Expand slim PBM back to original shape
function expandPBM(pbm){
  const clawbacks=pbm.clawbacks.map(c=>({...c,
    rows:(c.rows||[]).map(r=>({
      'Rx':r.rx,'AmtPaid':r.amt,'AmtDue':r.due,'PaymentDate':r.pd,'Processor':c.proc
    }))
  }));
  const belowNadacRows=(pbm.belowNadacRows||[]).map(r=>({
    'Rx':r.rx,'AmtPaid':r.amt,nadac:r.na,drug:r.g,proc:r.p,'FillDate':r.fd
  }));
  return{...pbm,clawbacks,belowNadacRows};
}

async function saveReconciliation(){
  if(!_globalMerged||!_globalMerged.length){
    alert('Run a reconciliation first.');return;
  }
  const btn=document.getElementById('saveBtn');
  btn.textContent='💾 Saving…';btn.disabled=true;
  try{
    const period=document.getElementById('reportPeriod')?.textContent?.replace('Insurance Reconciliation Report · ','')||'Unknown Period';
    const label=prompt('Save as:',period);
    if(label===null){btn.textContent='💾 Save';btn.disabled=false;return;}
    const id=genId();
    log(`Saving reconciliation "${label||period}"…`,'step');
    const pbmRaw=buildPBMAnalysis(_globalMerged,filledData||[]);
    const saveData={
      id,label:label||period,period,savedAt:new Date().toISOString(),
      recoveryRate:parseFloat(document.getElementById('hdrRecovery')?.textContent||'0'),
      merged:_globalMerged.map(slimM),
      allRowsSlim:(filledData||[]).map(slimF),
      pbmData:slimPBM(pbmRaw)
    };
    const json=JSON.stringify(saveData);
    log(`Stored data size: ~${(json.length/1024).toFixed(0)}KB`,'dim');
    await window.storage.set('recon:'+id, json);
    // Update index
    let index=[];
    try{const r=await window.storage.get('recon:index');if(r)index=JSON.parse(r.value);}catch(_){}
    index.unshift({id,label:saveData.label,period,savedAt:saveData.savedAt,
      recoveryRate:saveData.recoveryRate});
    await window.storage.set('recon:index',JSON.stringify(index));
    btn.textContent='✓ Saved!';
    log(`Saved as "${saveData.label}" (id: ${id})`,'ok');
    setTimeout(()=>{btn.textContent='💾 Save';btn.disabled=false;},2000);
    renderSavedList(index);
  }catch(e){
    log('Save failed: '+e.message,'error');
    alert('Save failed: '+e.message);
    btn.textContent='💾 Save';btn.disabled=false;
  }
}

async function initSavedList(){
  try{
    const r=await window.storage.get('recon:index');
    renderSavedList(r?JSON.parse(r.value):[]);
  }catch(e){renderSavedList([]);}
}

function renderSavedList(index){
  const listEl=document.getElementById('savedList');
  const emptyEl=document.getElementById('savedEmpty');
  const countEl=document.getElementById('savedCount');
  if(!listEl) return;
  if(countEl){countEl.textContent=index.length;countEl.style.display=index.length?'inline':'none';}
  if(!index.length){
    if(emptyEl) emptyEl.style.display='block';
    listEl.innerHTML='';return;
  }
  if(emptyEl) emptyEl.style.display='none';
  listEl.innerHTML=index.map(item=>{
    const dt=new Date(item.savedAt).toLocaleDateString('en-US',{month:'short',day:'numeric',year:'numeric',hour:'2-digit',minute:'2-digit'});
    const rc=item.recoveryRate||0;
    const rcColor=rc>=85?'#5dd690':rc>=60?'#f4a025':'#ff7070';
    return`<div class="saved-item" id="saved-${item.id}">
      <div class="saved-item-info">
        <div class="saved-item-label">${item.label}</div>
        <div class="saved-item-meta">Saved ${dt}</div>
      </div>
      <div class="saved-item-stats">
        <span class="saved-stat" style="color:${rcColor}">${rc.toFixed(1)}% recovery</span>
      </div>
      <div class="saved-item-btns">
        <button class="saved-btn saved-btn-load" onclick="loadReconciliation('${item.id}')">Open</button>
        <button class="saved-btn saved-btn-del" onclick="deleteSaved('${item.id}')">✕</button>
      </div>
    </div>`;
  }).join('');
}

async function loadReconciliation(id){
  const rowEl=document.getElementById('saved-'+id);
  const loadBtn=rowEl?.querySelector('.saved-btn-load');
  if(loadBtn){loadBtn.textContent='Opening…';loadBtn.disabled=true;}
  try{
    const r=await window.storage.get('recon:'+id);
    if(!r) throw new Error('Save not found');
    const data=JSON.parse(r.value);
    // Reconstruct state
    filledData=data.allRowsSlim.map(expandF);
    filledData._rawCount=filledData.length;
    const merged=data.merged.map(expandM);
    const insRx=filledData.filter(row=>N(row['Ins. Due'])>0);
    _globalMerged=merged; _globalAllRows=filledData;
    // Show dashboard
    document.getElementById('uploadScreen').style.display='none';
    document.getElementById('dashboard').style.display='block';
    renderDashboard(merged,insRx,expandPBM(data.pbmData));
  }catch(e){
    console.error('Load failed:',e);
    alert('Could not open: '+e.message);
    if(loadBtn){loadBtn.textContent='Open';loadBtn.disabled=false;}
  }
}

async function deleteSaved(id){
  if(!confirm('Delete this saved reconciliation?')) return;
  try{
    await window.storage.delete('recon:'+id);
    let index=[];
    try{const r=await window.storage.get('recon:index');if(r)index=JSON.parse(r.value);}catch(_){}
    index=index.filter(i=>i.id!==id);
    await window.storage.set('recon:index',JSON.stringify(index));
    renderSavedList(index);
  }catch(e){alert('Delete failed: '+e.message);}
}

// Initialise saved list on page load
// Storage shim: use window.storage if available (Claude.ai), else fall back to localStorage
if(!window.storage){
  window.storage={
    get:async(key)=>{const v=localStorage.getItem(key);return v?{key,value:v}:null;},
    set:async(key,val)=>{localStorage.setItem(key,val);return{key,value:val};},
    delete:async(key)=>{localStorage.removeItem(key);return{key,deleted:true};}
  };
}

initSavedList();

setupDrop('dropFilled','fileFilled','filledName','filled');
setupDrop('dropRemit','fileRemit','remitName','remit');

// ══════════════════════════════════════════════════════════════════════════════
// DRILL-DOWN ENGINE
// ══════════════════════════════════════════════════════════════════════════════
let _drillAllRows=[], _drillSortCol=null, _drillSortDir=1, _drillFilter='';
let _globalMerged=[], _globalAllRows=[];

// Column definitions
const COLS_INS=[
  {k:'date',   l:'Date',       fmt:v=>{if(!v) return '—'; const d=new Date(v); return isNaN(d.getTime())?'—':d.toLocaleDateString('en-US',{month:'short',day:'numeric',year:'2-digit'});}, l:true},
  {k:'rxNum',  l:'Rx #',       fmt:v=>v},
  {k:'drug',   l:'Drug',       fmt:v=>v, left:true},
  {k:'insDue', l:'Ins. Due',   fmt:v=>$m(v), num:true},
  {k:'actCost',l:'Actual Cost',fmt:v=>$m(v), num:true},
  {k:'paid',   l:'Paid',       fmt:v=>$m(v), num:true},
  {k:'copay', l:'Copay',      fmt:v=>N(v)>0?$m(v):'—', num:true, clr:v=>N(v)>0?'#f4a025':''},
  {k:'gap',    l:'Gap',        fmt:v=>$m(v), num:true, clr:v=>v>0.01?'#ff8080':v<-0.01?'#5dd690':''},
  {k:'trueMargin',l:'True Margin',fmt:v=>$m(v),num:true,clr:v=>v>0?'#5dd690':v<0?'#ff8080':''},
  {k:'status', l:'Status',     fmt:v=>v, left:true},
  {k:'processors',l:'Processor',fmt:v=>v||'—',left:true},
];
const COLS_ALL=[
  {k:'date',   l:'Date',       fmt:v=>{if(!v) return '—'; const d=new Date(v); return isNaN(d.getTime())?'—':d.toLocaleDateString('en-US',{month:'short',day:'numeric',year:'2-digit'});}, left:true},
  {k:'rxNum',  l:'Rx #',       fmt:v=>v},
  {k:'drug',   l:'Drug',       fmt:v=>v, left:true},
  {k:'retail', l:'Retail',     fmt:v=>$m(v), num:true},
  {k:'copay',  l:'Copay',      fmt:v=>$m(v), num:true},
  {k:'actCost',l:'Actual Cost',fmt:v=>$m(v), num:true},
  {k:'trueMargin',l:'True Margin',fmt:v=>$m(v),num:true,clr:v=>v>0?'#5dd690':v<0?'#ff8080':''},
];
let _activeCols = COLS_INS;

function toAllRow(r){
  const retail=N(r['Retail']),copay=N(r['Copay / Patient Pay']),actCost=N(r['Actual Cost']);
  return{date:r['Date']||null,rxNum:String(r['Rx Number']??'').trim().replace(/\.0$/,''),
    drug:r['Drug']||'',retail,copay,actCost,trueMargin:retail+copay-actCost};
}

function showDrillDown(title, sub, rows, mode='insurance'){
  _drillAllRows=[...rows];
  _activeCols = mode==='insurance'?COLS_INS:COLS_ALL;
  _drillSortCol=null; _drillSortDir=1; _drillFilter='';
  document.getElementById('drillTitleText').textContent=title;
  document.getElementById('drillSubText').textContent=sub;
  document.getElementById('drillSearch').value='';
  renderDrillTable();
  const ov=document.getElementById('drillOverlay'), pan=document.getElementById('drillPanel');
  ov.style.display='block';
  requestAnimationFrame(()=>{ov.classList.add('active');pan.classList.add('open')});
  document.body.style.overflow='hidden';
}

function closeDrillDown(){
  const ov=document.getElementById('drillOverlay'), pan=document.getElementById('drillPanel');
  ov.classList.remove('active'); pan.classList.remove('open');
  setTimeout(()=>{ov.style.display='none'; document.body.style.overflow=''},320);
}

function filterDrill(q){ _drillFilter=q.toLowerCase(); renderDrillTable(); }

function sortDrill(colKey){
  if(_drillSortCol===colKey) _drillSortDir*=-1;
  else{_drillSortCol=colKey; _drillSortDir=1;}
  renderDrillTable();
}

function renderDrillTable(){
  const cols=_activeCols;
  let rows=[..._drillAllRows];

  // Filter
  if(_drillFilter){
    rows=rows.filter(r=>Object.values(r).some(v=>String(v??'').toLowerCase().includes(_drillFilter)));
  }

  // Sort
  if(_drillSortCol){
    rows.sort((a,b)=>{
      const va=a[_drillSortCol]??0, vb=b[_drillSortCol]??0;
      return typeof va==='number'?(va-vb)*_drillSortDir:String(va).localeCompare(String(vb))*_drillSortDir;
    });
  }

  // Summary bar
  const isIns=cols===COLS_INS;
  const sumEl=document.getElementById('drillSummary');
  if(isIns){
    const due=rows.reduce((a,r)=>a+(r.insDue||0),0);
    const paid=rows.reduce((a,r)=>a+(r.paid||0),0);
    const gap=rows.reduce((a,r)=>a+(r.gap||0),0);
    const tm=rows.reduce((a,r)=>a+(r.trueMargin||0),0);
    sumEl.innerHTML=
      `<div class="dsi"><div class="dsi-label">Prescriptions</div><div class="dsi-val">${NF(rows.length)}</div></div>`+
      `<div class="dsi"><div class="dsi-label">Ins. Due</div><div class="dsi-val" style="color:#7fb3d3">${$m(due)}</div></div>`+
      `<div class="dsi"><div class="dsi-label">Paid</div><div class="dsi-val" style="color:#5dd690">${$m(paid)}</div></div>`+
      `<div class="dsi"><div class="dsi-label">Copay Collected</div><div class="dsi-val" style="color:#f4a025">${$m(rows.reduce((a,r)=>a+(r.copay||0),0))}</div></div>`+
      `<div class="dsi"><div class="dsi-label">Gap</div><div class="dsi-val" style="color:${gap>0?'#ff8080':'#5dd690'}">${$m(gap)}</div></div>`+
      `<div class="dsi"><div class="dsi-label">True Margin</div><div class="dsi-val" style="color:${tm>=0?'#5dd690':'#ff8080'}">${$m(tm)}</div></div>`;
  } else {
    const ac=rows.reduce((a,r)=>a+(r.actCost||0),0);
    const tm=rows.reduce((a,r)=>a+(r.trueMargin||0),0);
    
    const pct=rows.length?(rows.filter(r=>r.trueMargin>=0).length/rows.length*100):0;
    sumEl.innerHTML=
      `<div class="dsi"><div class="dsi-label">Prescriptions</div><div class="dsi-val">${NF(rows.length)}</div></div>`+
      `<div class="dsi"><div class="dsi-label">Actual Cost</div><div class="dsi-val" style="color:#7fb3d3">${$m(ac)}</div></div>`+
      `<div class="dsi"><div class="dsi-label">True Margin</div><div class="dsi-val" style="color:${tm>=0?'#5dd690':'#ff8080'}">${$m(tm)}</div></div>`+
      `<div class="dsi"><div class="dsi-label">Profitable</div><div class="dsi-val" style="color:#5dd690">${pct.toFixed(0)}%</div></div>`;
  }

  // Headers
  document.getElementById('drillThead').innerHTML='<tr>'+cols.map(c=>{
    const sc=_drillSortCol===c.k?(_drillSortDir===1?'sort-asc':'sort-desc'):'';
    return`<th class="${sc}" onclick="sortDrill('${c.k}')" style="${c.left||c.l?'text-align:left':'text-align:right'}">${c.l}</th>`;
  }).join('')+'</tr>';

  // Body
  document.getElementById('drillTbody').innerHTML=rows.map(r=>'<tr>'+cols.map(c=>{
    const val=r[c.k]; const fmt=c.fmt?c.fmt(val):(val??'—');
    const clr=c.clr?c.clr(val):'';
    const align=c.left||c.l?'dt-l':'dt-r';
    return`<td class="${align}" style="${clr?`color:${clr}`:''}">${fmt}</td>`;
  }).join('')+'</tr>').join('');

  document.getElementById('drillRowCount').textContent=`${NF(rows.length)} of ${NF(_drillAllRows.length)} rows`;
}

function exportDrillCSV(){
  const cols=_activeCols, rows=_drillAllRows;
  const lines=[cols.map(c=>c.l).join(',')];
  rows.forEach(r=>lines.push(cols.map(c=>{
    const v=c.fmt?c.fmt(r[c.k]):(r[c.k]??'');
    const s=String(v).replace(/[$,]/g,'').trim();
    return /[, "']/.test(s)?`"${s}"`:s;
  }).join(',')));
  const a=Object.assign(document.createElement('a'),{href:URL.createObjectURL(new Blob([lines.join('\n')],{type:'text/csv'})),download:'mahaska_drill.csv'});
  a.click();
}

document.addEventListener('keydown',e=>{ if(e.key==='Escape') closeDrillDown(); });

// ── Wire up click handlers after render ───────────────────────────────────────
function wireClickHandlers(merged, insRx, allRows, sMap, so, procs, topGap, lossLeaders, marginStars, profA, lossA){
  _globalMerged=merged; _globalAllRows=allRows;

  // ── KPI cards ──
  const kpiDefs=[
    ['k1', ()=>showDrillDown('All Filled Prescriptions','Every Rx dispensed in this period',allRows.map(toAllRow),'allrx')],
    ['k2', ()=>showDrillDown('Insurance Prescriptions','All Rx with an insurance component',merged,'insurance')],
    ['k3', ()=>showDrillDown('Insurance Due','All Rx where insurance reimbursement is expected',merged,'insurance')],
    ['k4', ()=>showDrillDown('Paid Claims','Rx where at least partial insurance payment was received',merged.filter(r=>r.paid>0),'insurance')],
    ['k5', ()=>showDrillDown('Actionable Unpaid Gap','Rx with a positive outstanding balance',merged.filter(r=>r.gap>0),'insurance')],
    ['k6', ()=>showDrillDown('Actual Drug Cost','All fills — true outflow at contract pricing',allRows.map(toAllRow),'allrx')],
    ['k7', ()=>showDrillDown('True Margin Potential','Insurance Rx margin if all claims fully collected',merged,'insurance')],
    ['k8', ()=>showDrillDown('Loss-Making Fills','Fills where actual drug cost exceeds total revenue',allRows.filter(r=>N(r['Actual Cost'])>N(r['Retail'])+N(r['Copay / Patient Pay'])).map(toAllRow),'allrx')],
    ['k9', ()=>showDrillDown('Profitability at Actual Cost','All Rx broken down by actual cost vs revenue',allRows.map(toAllRow),'allrx')],
  ];
  kpiDefs.forEach(([id,fn])=>{
    const el=document.getElementById(id)?.closest('.kpi-card');
    if(el){el.classList.add('clickable');el.addEventListener('click',fn);}
  });

  // ── Status table rows ──
  document.querySelectorAll('#statusTableBody tr').forEach((tr,i)=>{
    const statusName=so.filter(s=>sMap[s]?.cnt>0)[i];
    if(!statusName) return;
    tr.classList.add('clickable');
    tr.addEventListener('click',()=>showDrillDown(
      `Status: ${statusName}`, `${NF(sMap[statusName].cnt)} prescriptions`,
      merged.filter(r=>r.status===statusName),'insurance'));
  });

  // ── Processor table rows ──
  document.querySelectorAll('#procTableBody tr').forEach((tr,i)=>{
    const proc=procs[i];
    if(!proc) return;
    tr.classList.add('clickable');
    tr.addEventListener('click',()=>showDrillDown(
      `Processor: ${proc.name}`, `${NF(proc.total)} total claims · ${proc.payRate.toFixed(1)}% pay rate`,
      merged.filter(r=>r.processors&&r.processors.split(', ').includes(proc.name)),'insurance'));
  });

  // ── Drug lists ──
  function wireDrugList(listId, dataArr, mode='insurance'){
    document.querySelectorAll(`#${listId} .di`).forEach((li,i)=>{
      const item=dataArr[i]; if(!item) return;
      li.classList.add('clickable');
      li.addEventListener('click',()=>{
        if(mode==='insurance'){
          showDrillDown(item.drug,`${NF(item.cnt)} insurance Rx`,
            merged.filter(r=>r.drug===item.drug),'insurance');
        } else {
          showDrillDown(item.drug,`${NF(item.cnt)} fills`,
            allRows.filter(r=>(r['Drug']||'')===item.drug).map(toAllRow),'allrx');
        }
      });
    });
  }
  wireDrugList('unpaidList', topGap, 'insurance');
  wireDrugList('lossList',   lossLeaders, 'allrx');
  wireDrugList('marginList', marginStars, 'insurance');

  // ── Donut chart — click segment ──
  charts.donut.options.onClick=(evt,els)=>{
    if(!els.length) return;
    const label=charts.donut.data.labels[els[0].index];
    const rows=merged.filter(r=>r.status===label);
    showDrillDown(`Status: ${label}`,`${NF(rows.length)} prescriptions`,rows,'insurance');
  };
  charts.donut.options.plugins.legend.onClick=(e,item,legend)=>{
    const label=item.text;
    const rows=merged.filter(r=>r.status===label);
    showDrillDown(`Status: ${label}`,`${NF(rows.length)} prescriptions`,rows,'insurance');
  };
  charts.donut.update();

  // ── Gap bar chart — click bar ──
  const gapStatuses=so.filter(s=>sMap[s]?.gap>0);
  charts.gapBar.options.onClick=(evt,els)=>{
    if(!els.length) return;
    const status=gapStatuses[els[0].index];
    const rows=merged.filter(r=>r.status===status);
    showDrillDown(`Gap: ${status}`,`${NF(rows.length)} prescriptions · ${$m(sMap[status].gap)} outstanding`,rows,'insurance');
  };
  charts.gapBar.update();

  // ── Profitability chart ──
  charts.profit.options.onClick=(evt,els)=>{
    if(!els.length) return;
    const isProfitable=els[0].index===0;
    const filtered=allRows.filter(r=>{
      const retail=N(r['Retail']),copay=N(r['Copay / Patient Pay']),ac=N(r['Actual Cost']);
      return isProfitable?(retail+copay-ac>=0):(retail+copay-ac<0);
    });
    showDrillDown(
      isProfitable?'Profitable Fills':'Loss-Making Fills',
      `${NF(filtered.length)} Rx at actual contract cost`,
      filtered.map(toAllRow),'allrx');
  };
  charts.profit.update();

  // ── Revenue Flow card ──
  document.getElementById('revenueFlowCard')?.addEventListener('click',()=>
    showDrillDown('Revenue Flow Detail','All Rx — actual cost vs insurance and copay',allRows.map(toAllRow),'allrx'));

  // ── Recovery rate card ──
  document.querySelector('.rec-bar-bg')?.closest('.cc')?.classList.add('clickable');
  document.querySelector('.rec-bar-bg')?.closest('.cc')?.addEventListener('click',()=>
    showDrillDown('Insurance Recovery Detail','All insurance Rx — recovery status',merged,'insurance'));

  // ── Cost comparison card ──
  document.getElementById('costCompare')?.closest('.cc')?.classList.add('clickable');
  document.getElementById('costCompare')?.closest('.cc')?.addEventListener('click',()=>
    showDrillDown('Cost Reality — All Rx','System estimate vs actual contract cost per prescription',allRows.map(toAllRow),'allrx'));

  // ── Alert banners ──
  document.getElementById('alertRed')?.addEventListener('click',()=>
    showDrillDown('Actionable Unpaid Claims','All prescriptions with outstanding insurance balance',merged.filter(r=>r.gap>0),'insurance'));
  document.getElementById('alertRed').style.cursor='pointer';

  // ── Extended analytics click handlers ──
  // Copay donut
  if(charts.copayDonut){
    charts.copayDonut.options.onClick=(evt,els)=>{
      if(!els.length) return;
      const hasCopay=els[0].index===0;
      const rows=insRx.filter(r=>hasCopay?N(r['Copay / Patient Pay'])>0:!(N(r['Copay / Patient Pay'])>0));
      const mRows=rows.map(r=>{const m=merged.find(x=>String(x.rxNum||'').trim()===String(r['Rx Number']||'').trim().replace(/\.0$/,''));return m||null;}).filter(Boolean);
      showDrillDown(hasCopay?'Copay Collected':'No Copay / Waived',`${NF(rows.length)} insurance Rx`,mRows,'insurance');
    };
    charts.copayDonut.update();
  }

  // Claim age bars
  const ageKeys2=['0–30 days','31–60 days','61–90 days','91+ days'];
  if(charts.ageBar){
    charts.ageBar.options.onClick=(evt,els)=>{
      if(!els.length) return;
      const key=ageKeys2[els[0].index];
      const today2=new Date();
      const rows=merged.filter(r=>{
        if(r.gap<=0||!r.date) return false;
        const d=new Date(r.date);if(isNaN(d)) return false;
        const days=Math.floor((today2-d)/864e5);
        return key==='0–30 days'?days<=30:key==='31–60 days'?days<=60&&days>30:key==='61–90 days'?days<=90&&days>60:days>90;
      });
      showDrillDown(`Unpaid Claims: ${key}`,`${NF(rows.length)} unpaid prescriptions`,rows,'insurance');
    };
    charts.ageBar.update();
  }

  // Qty bar
  if(charts.qtyBar){
    const qLabs2=Object.keys({'1–30':1,'31–60':1,'61–90':1,'91–180':1,'181+':1});
    const qtyMap2={};
    allRows.forEach(r=>{qtyMap2[String(r['Rx Number']||'').trim().replace(/\.0$/,'')]=N(r['Quan.']);});
    charts.qtyBar.options.onClick=(evt,els)=>{
      if(!els.length) return;
      const label=charts.qtyBar.data.labels[els[0].index];
      const [lo,hi]=label==='181+'?[181,99999]:label.split('–').map(Number);
      const rows=merged.filter(r=>{
        const qty=qtyMap2[String(r.rxNum||'').trim().replace(/\.0$/,'')]||0;
        return qty>=lo&&qty<=(hi||lo);
      });
      showDrillDown(`Quantity ${label}`,`${NF(rows.length)} insurance Rx`,rows,'insurance');
    };
    charts.qtyBar.update();
  }
}


