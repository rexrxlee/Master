'use strict';
const ROADMAP_SHEET='Fintrack Roadmap';
let roadmapState=null, roadmapRevision=0, roadmapLoaded=false, roadmapDirty=false;
const el=id=>document.getElementById(id);
const money=v=>v===null||v===undefined?'Not entered':new Intl.NumberFormat('en-SG',{style:'currency',currency:'SGD',maximumFractionDigits:2}).format(v);
const esc=v=>String(v??'').replace(/[&<>"']/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));
const table=(heads,rows)=>'<div class="rm-scroll"><table class="rm-table"><thead><tr>'+heads.map(x=>'<th>'+esc(x)+'</th>').join('')+'</tr></thead><tbody>'+rows.map(row=>'<tr>'+row.map(x=>'<td>'+esc(x)+'</td>').join('')+'</tr>').join('')+'</tbody></table></div>';
function status(message,error=false){el('rmStatus').textContent=message;el('rmStatus').classList.toggle('error',error);}
function markDirty(){roadmapDirty=true;el('rmSave').disabled=!roadmapLoaded;status('Unsaved roadmap changes — active goals are untouched.');}
const fieldLabels={ownOA:'Your CPF OA',ownSA:'Your CPF SA',ownMA:'Your MediSave',partnerOA:"Partner CPF OA",partnerSA:"Partner CPF SA",partnerMA:"Partner MediSave",fintrackNetAssets:'Fintrack net assets (snapshot)',homeEstimate:'HDB estimated value',mortgage:'Mortgage outstanding',stockReported:'Stocks reported amount',emergencyCash:'Cash-backed emergency savings',emergencyFloor:'Emergency safety floor',takeHome:'Your monthly take-home',partnerTemporary:'Temporary partner income',baselineExpenses:'Baseline monthly expenses (excluding childcare & annual obligations)',childcare:'Monthly childcare',annualObligations:'Annual insurance & tax reserves',childAccidentAnnual:'Proposed child accident annual premium',childcareStress:'Extra childcare / expense stress',instalmentsEnding:'Monthly instalments ending',payoutAge:'Assumed CPF payout age',retirementMonthly:'Retirement spending (today’s dollars)'};
function renderFields(){
 const holder=el('rmFields');holder.replaceChildren();if(!roadmapState)return;
 for(const section of ['figures','assumptions'])for(const [key,value] of Object.entries(roadmapState[section])){
  const label=document.createElement('label'),input=document.createElement('input');label.textContent=fieldLabels[key]||key;input.type='number';input.min='0';input.step='0.01';input.value=value??'';
  input.addEventListener('change',()=>{const next=input.value===''?null:input.valueAsNumber;if(next!==null&&(!Number.isFinite(next)||next<0)){input.value=roadmapState[section][key]??'';return;}roadmapState[section][key]=next;el('rmJson').value=JSON.stringify(roadmapState,null,2);renderRoadmap();markDirty();});label.append(input);holder.append(label);
 }
}
function renderRoadmap(){
 const p=roadmapState;if(!p){el('rmContent').hidden=true;return;}el('rmContent').hidden=false;
 const f=p.figures,a=p.assumptions;
 const d=RoadmapEngine.calculate(p,el('rmPartner').checked,Number(el('rmExtras').value)||0);
 const shortMoney=v=>v===null||v===undefined?'Not entered':new Intl.NumberFormat('en-SG',{style:'currency',currency:'SGD',maximumFractionDigits:0}).format(v);
 const hasProgress=Number.isFinite(f.emergencyCash)&&Number.isFinite(a.emergencyFloor)&&a.emergencyFloor>0;
 const progress=hasProgress?Math.max(0,Math.min(100,f.emergencyCash/a.emergencyFloor*100)):0;
 const focusTitle=!hasProgress?'Set an emergency savings floor':d.emergencyGap>0?'Rebuild your emergency fund':'Protect your savings and build wealth';
 const focusBody=!hasProgress?'Enter your cash-backed savings and initial target to track your first milestone.':d.emergencyGap>0?'Prioritise essentials, settle upcoming bills and pause unnecessary purchases.':'Keep the safety floor intact while funding protection, family needs and future goals.';
 el('rmDate').textContent='Planning snapshot · '+p.snapshotDate+' · Actuals and forecasts are separate';
 el('rmFocus').innerHTML='<span class="rm-tag">Snapshot priority</span><h2>'+esc(focusTitle)+'</h2><p class="rm-muted">'+esc(focusBody)+'</p>'+(hasProgress?'<div class="rm-progress"><div class="rm-progress-label"><span>Initial emergency floor</span><strong>'+esc(shortMoney(f.emergencyCash))+' / '+esc(shortMoney(a.emergencyFloor))+'</strong></div><div class="rm-track" role="progressbar" aria-label="Emergency safety floor" aria-valuemin="0" aria-valuemax="100" aria-valuenow="'+Math.round(progress)+'"><div class="rm-fill" style="width:'+progress+'%"></div></div><span class="rm-gap">'+(d.emergencyGap>0?esc(shortMoney(d.emergencyGap))+' to go · '+Math.round(progress)+'% funded':'Initial floor reached')+'</span></div>':'');
 const nextYear=Number(p.snapshotDate.slice(0,4))+1;
 const stages=[
   {when:'Now · '+nextYear,title:'Stabilise',items:['Protect essentials and rebuild the emergency floor','Verify insurance and child benefits','Avoid new unnecessary instalments']},
   {when:'Next · '+(nextYear+1)+' onward',title:'Build wealth',items:['Complete the full emergency and household reserves','Fund lifestyle and education goals sustainably','Invest gradually once cash flow is stable']},
   {when:'Later · age 55–60',title:'Financial freedom',items:['Prepare for education and mortgage milestones','Aim for the option to retire at 55','Use 58–60 as a more conservative alternative']}
 ];
 el('rmTimeline').innerHTML=stages.map(s=>'<li class="rm-stage"><span class="rm-dot" aria-hidden="true"></span><small>'+esc(s.when)+'</small><h3>'+esc(s.title)+'</h3><ul>'+s.items.map(x=>'<li>'+esc(x)+'</li>').join('')+'</ul></li>').join('');
 el('rmCards').innerHTML=[['Estimated net worth',d.netWorth],['Combined CPF',d.cpf],['Cash-backed emergency savings',f.emergencyCash]].map(([label,value])=>'<span>'+esc(label)+'<strong>'+esc(money(value))+'</strong></span>').join('');
 el('rmAssets').innerHTML=table(['Snapshot item','Amount','Status'],[['Fintrack net assets',money(f.fintrackNetAssets),'Reported net assets, includes claims / child balances'],['CPF — primary earner',money(d.own),'Reported'],['CPF — partner',money(d.partner),'Reported'],['Home estimate',money(f.homeEstimate),'Unverified valuation'],['Outstanding mortgage',money(f.mortgage),'Reported liability'],['Home equity',money(d.equity),'Estimate'],['Stocks',money(f.stockReported),'Reported amount, not market value']]);
 el('rmOutlookNote').textContent=(el('rmPartner').checked?'Temporary partner income included':'Single-income baseline')+' · before new goals and investing.';
 const maxScenario=Math.max(1,...d.scenarios.map(([,value])=>Number.isFinite(value)?Math.abs(value):0));
 el('rmCash').innerHTML=d.scenarios.map(([name,value])=>{const tone=name.toLowerCase();const width=Number.isFinite(value)?Math.abs(value)/maxScenario*100:0;return '<div><div class="rm-bar-label '+tone+'"><span>'+esc(name)+'</span><strong>'+esc(shortMoney(value))+'</strong></div><div class="rm-bar-track" aria-hidden="true"><div class="rm-bar-fill '+tone+(value<0?' deficit':'')+'" style="width:'+width+'%"></div></div></div>';}).join('');
 el('rmIncome').textContent='Monthly income used: '+money(d.monthlyIncome)+'. Capacity is before new discretionary goals and investing; existing annual obligations and the proposed child accident premium are included. No bonus or salary increase assumed.';
 el('rmRetirement').innerHTML=table(['Retirement age','Bridge years','Bridge fund in today’s dollars'],d.retirement.map(r=>[r.age,r.bridgeYears??'Unknown',money(r.target)]));
 el('rmGoals').innerHTML=table(['Goal / expense','Target / provision','Treatment','Notes'],p.goals);
 el('rmBenefits').innerHTML=table(['Benefit','Amount / timing','Status / treatment'],p.benefits);
 el('rmCoverage').innerHTML=table(['Coverage','Status','Action'],p.coverage);
 el('rmBank').innerHTML=table(['Product','Use / rule','Notes'],p.bankRules);
 el('rmActions').replaceChildren(...p.actions.map((row,i)=>{
   const label=document.createElement('label');label.className='rm-check';
   const check=document.createElement('input');check.type='checkbox';check.checked=!!row[2];check.addEventListener('change',()=>{roadmapState.actions[i][2]=check.checked;el('rmJson').value=JSON.stringify(roadmapState,null,2);el('rmActionCount').textContent=roadmapState.actions.filter(row=>row[2]).length+' of '+roadmapState.actions.length+' complete';markDirty();});
   const span=document.createElement('span');span.textContent=row[0]+' — '+row[1];label.append(check,span);return label;
 }));
 el('rmActionCount').textContent=p.actions.filter(row=>row[2]).length+' of '+p.actions.length+' complete';
 el('rmNotes').textContent=p.notes||'';
}
async function sheetExists(){
 const token=await getToken();if(!token)throw Error('Sign in before opening the roadmap.');
 const url='https://graph.microsoft.com/v1.0/me/drive/root:/'+getEncodedExcelPath()+':/workbook/worksheets?$select=name';
 const result=await graphGetJson(url,token);
 if(!Array.isArray(result.value))throw Error('Could not verify workbook sheets.');
 return result.value.some(s=>s.name===ROADMAP_SHEET);
}
async function loadRoadmap(){
 if(roadmapDirty&&!confirm('Discard unsaved roadmap edits and reload?'))return;
 roadmapLoaded=false;el('rmSave').disabled=true;el('rmImport').disabled=true;status('Loading private Excel roadmap…');
 try{
  const exists=await sheetExists();
  const saved=exists?RoadmapEngine.decode((await readExcelRange(ROADMAP_SHEET,'A1:B1')).values):null;
  roadmapState=saved?.plan||null;roadmapRevision=saved?.revision||0;roadmapLoaded=true;roadmapDirty=false;
  el('rmJson').value=roadmapState?JSON.stringify(roadmapState,null,2):'';el('rmImport').disabled=false;
  renderRoadmap();renderFields();el('rmEditor').open=!saved;status(saved?'Saved in private Excel · revision '+roadmapRevision:'No roadmap yet. Import a dated plan to get started.');
 }catch(e){status('Could not load roadmap: '+e.message,true);}
}
function applyRoadmap(){
 if(!roadmapLoaded)return;
 try{const p=RoadmapEngine.validate(JSON.parse(el('rmJson').value));roadmapState=p;renderRoadmap();renderFields();markDirty();}catch(e){status('Plan was not applied: '+e.message,true);}
}
async function saveRoadmap(){
 if(!roadmapLoaded||!roadmapState||!roadmapDirty)return;
 // Import is explicit, so text edits cannot silently replace the displayed plan.
 try{const edited=RoadmapEngine.validate(JSON.parse(el('rmJson').value));if(JSON.stringify(edited)!==JSON.stringify(roadmapState))throw Error('Apply the edited plan before saving.');}catch(e){status(e.message,true);return;}
 el('rmSave').disabled=true;el('rmImport').disabled=true;
 try{
  const plan=JSON.parse(JSON.stringify(roadmapState)), expected=roadmapRevision;
  const stored=await withExcelWriteTransaction(async()=>{
   if(!await sheetExists())await addExcelWorksheet(ROADMAP_SHEET);
   const live=RoadmapEngine.decode((await readExcelRangeNow(ROADMAP_SHEET,'A1:B1')).values);
   const values=RoadmapEngine.encode(plan,live,expected);
   await writeVerifiedExcelRange(ROADMAP_SHEET,'A1:B1',values);
   return RoadmapEngine.decode(values);
  });
  roadmapRevision=stored.revision;roadmapState=stored.plan;roadmapDirty=false;status('Saved and verified in private Excel · revision '+roadmapRevision);
 }catch(e){status('Save not confirmed: '+e.message+' Reload before retrying.',true);el('rmSave').disabled=false;}
 finally{el('rmImport').disabled=false;}
}
function initRoadmap(){
 initGlobalNav();el('rmImport').addEventListener('click',applyRoadmap);el('rmSave').addEventListener('click',saveRoadmap);el('rmReload').addEventListener('click',async()=>{await loadRoadmap();await refreshDailyOverview();});
 el('rmPartner').addEventListener('change',renderRoadmap);el('rmExtras').addEventListener('input',renderRoadmap);
 el('dailyRefresh').addEventListener('click',refreshDailyOverview);
 el('riskWatch').addEventListener('click',event=>{
  if(!event.target.closest('[data-open-target]'))return;
  el('journeyPlans').parentElement.open=true;el('journeyPlans').scrollIntoView({block:'start'});
 });
 el('dailyAmounts').addEventListener('click',()=>{
  const button=el('dailyAmounts'),show=button.getAttribute('aria-pressed')!=='true';
  button.setAttribute('aria-pressed',String(show));button.textContent=show?'Hide amounts':'Show amounts';
  el('visualFinance').classList.toggle('show-amounts',show);
 });
 el('dailyRefresh').disabled=true;
 loadRoadmap().finally(refreshDailyOverview);
 // Refresh once when an open page crosses into a new Singapore day, not on every tab switch.
 document.addEventListener('visibilitychange',()=>{if(!document.hidden&&dailyLoadedDay&&dailyLoadedDay!==dailyDay())refreshDailyOverview();});
 setInterval(()=>{if(!document.hidden&&dailyLoadedDay&&dailyLoadedDay!==dailyDay())refreshDailyOverview();},60000);
}

// Read-only overview, refreshed from the current workbook. Remains independent
// of the manually edited planning snapshot below it.
let dailyInFlight=false,dailyLoadedDay='';
const dailyDay=()=>new Date().toLocaleDateString('en-SG',{timeZone:'Asia/Singapore'});
const dailyMoney=n=>Number.isFinite(n)?new Intl.NumberFormat('en-SG',{style:'currency',currency:'SGD',minimumFractionDigits:2,maximumFractionDigits:2}).format(n):'—';
// Use exact same saved-record figures as the original daily overview, but
// let the graphics communicate progress before exposing any dollar amounts.
function vfPct(used,target){
 return target>0?Math.max(0,Math.min(100,used/target*100)):used>0?100:0;
}
function vfRing(pct,label,inner,tone){
 return '<div class="vf-ring" role="progressbar" aria-label="'+esc(label)+'" aria-valuemin="0" aria-valuemax="100" aria-valuenow="'+Math.round(pct)+'" style="--pct:'+pct+'%;--tone:'+tone+'"><div class="vf-ring-inner">'+inner+'</div></div>';
}
function vfGoalStatus(g){
 if(g.risk)return ['risk','At risk'];
 if(g.conditional>.005)return ['warn','Conditional funding'];
 if(g.covered)return ['ok','Funded in plan'];
 if(g.status==='On track by month')return ['ok','Forecast on track'];
 if(g.status==='No deadline')return ['warn','Set deadline'];
 if(g.status==='Beyond forecast')return ['','Beyond forecast'];
 return ['','Not started'];
}
function vfGoalRow(g){
 const [tone,status]=vfGoalStatus(g),pct=vfPct(g.saved,g.target);
 return '<div class="vf-goal-row"><i class="vf-goal-dot '+tone+'" aria-hidden="true"></i><div class="vf-goal-copy"><b title="'+esc(g.name)+'">'+esc(g.name)+'</b><small>'+esc(g.group||'Wants')+' · '+esc(status)+'</small></div><div class="vf-goal-progress"><div class="vf-goal-track" role="progressbar" aria-label="'+esc(g.name)+' recorded progress" aria-valuemin="0" aria-valuemax="100" aria-valuenow="'+Math.round(pct)+'"><div class="vf-goal-fill '+tone+'" style="width:'+pct+'%"></div></div><span class="vf-exact vf-goal-amount">'+esc(dailyMoney(g.saved))+' / '+esc(dailyMoney(g.target))+'</span>'+(g.deadline?'<span class="vf-exact vf-goal-amount">Due '+esc(g.deadline)+'</span>':'')+'</div></div>';
}
function vfBudgetGauge(label,s){
 const pct=vfPct(s.spent,s.allocated),risk=s.balance<-.005,warn=!risk&&pct>=85,known=s.allocated>0||s.spent>0;
 const status=risk?'Over budget':!known?'No budget set':warn?'Near limit':'Within budget';
 const tone=risk?'var(--vf-red)':warn?'#d4a04d':'var(--vf-teal)';
 return '<div class="vf-gauge '+(risk?'risk':warn?'warn':'')+'">'+vfRing(pct,label+' budget used','<strong aria-hidden="true">'+(risk?'!':warn?'!':known?'✓':'—')+'</strong><small>used</small>',tone)+'<b>'+esc(label)+'</b><span class="vf-gauge-label">'+status+'</span><span class="vf-exact">'+esc(dailyMoney(s.spent))+' / '+esc(dailyMoney(s.allocated))+'</span></div>';
}
// The watchlist separates observed funding shortfalls from planning gaps.
function buildRiskWatch(d,policy=null){
 const out=[],floor=d.floor,b=d.budget;
 if(floor.target>0&&floor.gap>.005)out.push({title:'Emergency fund',level:'red',status:'Funding gap',detail:'Cash-backed floor below target',href:'goals.html',amount:dailyMoney(floor.gap)+' to initial floor'});
 else if(floor.target<=0)out.push({title:'Emergency fund',level:'warn',status:'Needs a target',detail:'No protected safety floor set.',href:'goals.html'});
 const needs=d.goals.filter(g=>g.group==='Needs'&&!g.covered);
 const risky=needs.filter(g=>g.risk),conditional=needs.filter(g=>!g.risk&&g.conditional>.005&& !/^emergency fund$/i.test(g.name.trim()));
 const affected=risky.length?risky:conditional;
 if(affected.length)out.push({title:'Essential goals',level:risky.length?'red':'warn',status:risky.length?'Deadline at risk':'Conditional funding',detail:affected.slice(0,2).map(g=>g.name).join(' · ')+(affected.length>2?' · and others':''),href:'goals.html'});
 // Distinguish milestone timing from adequacy of the illustrative target.
 for(const [title,pattern] of [['Child education',/\b(education|university|tertiary|college|degree)\b/i],['Retirement at 55',/\b(retirement|retire)\b/i]]){
   const g=d.goals.find(x=>pattern.test(x.name)), target=policy?.longTerm?.find(x=>g?.name===x.name)||policy?.longTerm?.find(x=>pattern.test(x.name));
   if(target&&typeof JourneyEngine!=='undefined'){
     const a=JourneyEngine.longStatus(g,target);
     const risk=g?.risk;
     out.push({title,level:risk?'red':a.ultimate.tone,status:risk?'Milestone at risk':a.ultimate.label,detail:'Milestone: '+a.milestone.label,amount:dailyMoney(a.saved)+' / '+dailyMoney(target.ultimate)+' illustrative target',progress:a.progress,target:true});
   }else{
     const risk=!!g?.risk,conditional=g?.conditional>.005;
     out.push({title,level:risk?'red':'warn',status:risk?'Milestone at risk':conditional?'Conditional funding':g?'Set long-term target':'Not started',detail:g?'Set an illustrative ultimate target separate from the milestone.':'No dedicated goal found.',href:'goals.html'});
   }
 }
 if(d.unassigned<-.005)out.push({title:'Cash flow',level:'red',status:'Assignment shortfall',detail:'Assignments exceed funds',amount:dailyMoney(-d.unassigned)+' short',href:'goals.html'});
 else if(d.nextDeficit>.005)out.push({title:'Cash flow',level:'red',status:'Projected shortfall',detail:'Next month’s Goals forecast shows a deficit.',amount:dailyMoney(d.nextDeficit)+' projected deficit',href:'goals.html'});
 else if(b.total.over>.005)out.push({title:'Cash flow',level:'warn',status:'Over budget',detail:'Monthly budget exceeded',amount:dailyMoney(b.total.over)+' over',href:'monthly-budget.html'});
 const rank={red:0,warn:1,neutral:2,ok:3};
 return out.sort((a,b)=>rank[a.level]-rank[b.level]);
}
function renderRiskWatch(d,policy){
 el('riskWatch').innerHTML=buildRiskWatch(d,policy).map(item=>{
  const content='<span class="vf-risk-title">'+esc(item.title)+'</span><span class="vf-risk-state '+item.level+'"><i class="vf-risk-mark" aria-hidden="true">'+(item.level==='red'?'!':item.level==='warn'?'!':item.level==='ok'?'✓':'?')+'</i>'+esc(item.status)+'</span><span class="vf-risk-detail">'+esc(item.detail)+'</span>'+(Number.isFinite(item.progress)?'<div class="vf-mini-track" role="progressbar" aria-label="'+esc(item.title)+' ultimate target progress" aria-valuemin="0" aria-valuemax="100" aria-valuenow="'+Math.round(item.progress)+'"><i style="width:'+item.progress+'%"></i></div>':'')+(item.amount?'<span class="vf-exact">'+esc(item.amount)+'</span>':'');
  const link=item.target?'<button type="button" data-open-target class="vf-risk-link">'+content+'</button>':'<a class="vf-risk-link" href="'+item.href+'">'+content+'</a>';
  return '<li class="vf-risk-item">'+link+'</li>';
 }).join('');
}
function renderJourney(d,policy){
 const holder=el('journeySteps'), note=el('journeyNote'), planned=el('journeyPlans');
 const j=JourneyEngine.steps(d,policy);
 if(!j){holder.innerHTML='<li class="vf-journey-step"><div><h3>Complete planning assumptions</h3><p>No personalised investment sequence is available yet.</p></div></li>';note.textContent='';planned.innerHTML='';return;}
 const dollars=n=>dailyMoney(n).replace(/\.00$/,'');
 const date=v=>v?'Forecast: '+v:'Beyond forecast';
 function row(title,state,body,meta,link){
   return '<li class="vf-journey-step '+state+'"><span class="vf-journey-node" aria-hidden="true">'+(state==='done'?'✓':state==='now'?'●':'○')+'</span><div><h3>'+esc(title)+'</h3><p>'+esc(body)+'</p><small>'+esc(meta)+'</small></div>'+(link?'<a href="'+link+'">Review ↗</a>':'')+'</li>';
 }
 let currentAssigned=false;
 const status=gap=>{if(gap!==null&&gap<=.005)return 'done';if(!currentAssigned){currentAssigned=true;return 'now';}return 'later';};
 let out=row('Reach your initial safety floor',status(j.floor.gap),j.floor.gap>.005?'Save '+dollars(j.floor.gap)+' in accessible cash':'Funded',date(j.floor.date)+(j.floor.next>0?' · next month forecast '+dollars(j.floor.next):''),'goals.html');
 out+=row('Complete the full emergency fund',status(j.emergency.gap),j.emergency.gap===null?'Set your emergency target.':j.emergency.gap>0?'Save another '+dollars(Math.max(0,j.emergency.gap-j.floor.gap))+' after the initial floor (total remaining '+dollars(j.emergency.gap)+').':'Funded',date(j.emergency.date),'goals.html');
 for(const a of j.reserves)out+=row(a.name,status(a.gap),a.gap>0?'Save '+dollars(a.gap)+' more':'Funded',date(a.date)+(a.next>0?' · next month '+dollars(a.next):''),'goals.html');
 out+=row('Build education and retirement milestones','later','Fund milestones · review annually','See goal progress','goals.html');
 out+=row('Build a separate fixed-deposit pot','later','Save '+dollars(j.deposit.target)+' separate surplus · after bills and reserves',j.deposit.date?'Earliest illustrative accumulation: '+j.deposit.date:'Not yet supported',null);
 out+=row('Start regular retirement contributions','later','Up to '+dollars(j.invest.amount)+'/mo · after reserves, deposit and 3 months of reliable surplus',j.invest.date?'Earliest illustrative review: '+j.invest.date:'Not yet supported',null);
 holder.innerHTML=out;
 note.textContent='Single income: '+dollars(j.income)+'/mo · no bonus, raise or positive boosts · '+dollars(j.buffer)+'/mo spare-cash margin. Estimates only; no automatic transfers. Retains existing allocations and expense reductions.';
 const annual=j.annual.map(a=>'<section class="vf-plan-row"><div><b>'+esc(a.name)+'</b><small>Annual · within '+esc(a.category)+' budget</small></div><strong>'+esc(dollars(a.target))+'/yr</strong><details><summary>Care schedule</summary>'+a.items.map(i=>'<p>'+esc(i[0])+' · '+esc(i[1])+' · '+esc(dollars(i[2]))+'</p>').join('')+'<p>Review actual coverage and roll over only available cash; no duplicate goal assignment.</p></details></section>').join('');
 const long=j.long.map(a=>{
   const goal=d.goals.find(g=>g.name===a.name),status=JourneyEngine.longStatus(goal,a);
   const bar=(label,amount,target,pct,tone,text)=>'<div class="vf-target-progress"><div><b>'+esc(label)+'</b><span class="vf-target-state '+tone+'">'+esc(text)+'</span></div><div class="vf-goal-track" role="progressbar" aria-label="'+esc(a.name+' '+label)+'" aria-valuemin="0" aria-valuemax="100" aria-valuenow="'+Math.round(pct)+'"><div class="vf-goal-fill '+tone+'" style="width:'+pct+'%"></div></div><small>'+esc(dollars(amount))+' / '+esc(dollars(target))+' · '+Math.round(pct)+'% saved</small></div>';
   return '<section class="vf-plan-row vf-target-card"><div><b>'+esc(a.name)+'</b><small>'+esc(a.due)+'</small></div><span></span>'+bar('Next milestone',status.saved,status.active,status.milestoneProgress,status.milestone.tone,status.milestone.label)+(a.completion?'<p>Milestone forecast: '+esc(a.completion)+'</p>':'')+bar('Illustrative ultimate target',status.saved,a.ultimate,status.progress,status.ultimate.tone,status.ultimate.label)+'<p>'+esc(status.ultimate.detail)+(status.beyond>.005?' '+esc(dollars(status.beyond))+' beyond the current milestone.':'')+'</p><details><summary>Planning assumption</summary><p>'+esc(a.description)+'</p></details></section>';
 }).join('');
 planned.innerHTML='<h3>Annual care plans</h3>'+annual+'<h3>Long-term milestones</h3>'+long;
}

function renderDailyOverview(d,policy=null){
 if(typeof JourneyEngine!=="undefined")renderJourney(d,policy);
 renderRiskWatch(d,policy);
 const b=d.budget,floor=d.floor,over=[...b.bills.rows,...b.monthly.rows].filter(r=>r.over>.005).sort((a,b)=>b.over-a.over);
 const needs=d.goals.filter(g=>g.group==='Needs'&&!g.covered),atRisk=needs.find(g=>g.risk||g.conditional>.005);
 const shortfall=d.unassigned<-.005,belowFloor=floor.target>0&&floor.gap>.005,noFloor=floor.target<=0;
 const materialOver=over.some(r=>r.over>=10)||b.total.over>.005;
 const focus=shortfall?'Reconcile your funding':noFloor?'Set your safety net':belowFloor?'Rebuild your safety net':atRisk||materialOver?'Protect your progress':'Keep your plan steady';
 const subtitle=shortfall?'Reconcile assignments first.':noFloor?'Set a cash-backed floor.':belowFloor?'Restore cash reserves first.':atRisk||materialOver?'Protect essential goals.':'Maintain your safety floor.';
 const actions=[];
 if(shortfall)actions.push(['Reconcile goal assignments','Review available funds','goals.html']);
 if(noFloor)actions.push(['Set an emergency floor','Check safety settings in Goals','goals.html']);
 if(belowFloor)actions.push(['Prioritise emergency savings','Keep discretionary commitments flexible','goals.html']);
 if(atRisk)actions.push(['Review '+atRisk.name,'Check funding and deadline','goals.html']);
 if(materialOver)actions.push(['Review '+(over[0]?.category||'monthly spending'),'Check budget overspend','monthly-budget.html']);
 if(!actions.length&&d.nextDeficit>.005)actions.push(['Check next month’s cash flow','Review projected shortfall','goals.html']);
 if(!actions.length&&needs.length)actions.push(['Keep essential goals on track','Check upcoming funding needs','goals.html']);
 if(!actions.length)actions.push(['Protect your cash reserve','Review obligations before new purchases','goals.html']);
 const pct=vfPct(floor.funded,floor.target);
 const heroRing=vfRing(pct,'Cash-backed emergency floor','<strong>'+(noFloor?'—':Math.round(pct)+'%')+'</strong><small>Safety net</small>',belowFloor?'#e2b55c':'#79dfba');
 el('dailyAdvice').innerHTML='<div class="vf-focus">'+heroRing+'<div><p class="vf-eyebrow">Current focus</p><h2>'+esc(focus)+'</h2><p>'+esc(subtitle)+'</p>'+(noFloor?'':'<p class="vf-exact">'+esc(dailyMoney(floor.funded))+' of '+esc(dailyMoney(floor.target))+(belowFloor?' · '+esc(dailyMoney(floor.gap))+' to go':' · Initial floor reached')+'</p>')+'</div></div><div class="vf-actions"><h3>What to do next</h3>'+actions.slice(0,3).map(([title,sub,href])=>'<a class="vf-action" href="'+href+'"><span class="vf-action-mark" aria-hidden="true">↗</span><span><strong>'+esc(title)+'</strong><small>'+esc(sub)+'</small></span></a>').join('')+'</div>';
 el('dailyBudgetTitle').textContent=d.month+' budget';
 el('dailyBudget').innerHTML='<div class="vf-gauges">'+vfBudgetGauge('Bills',b.bills)+vfBudgetGauge('Monthly expenses',b.monthly)+'</div>'+(over.length?'<div class="vf-budget-alert"><b>Budget alerts</b> · '+esc(over.slice(0,2).map(r=>r.category).join(', '))+(over.length>2?' and others':'')+'<span class="vf-exact">'+esc(over.slice(0,2).map(r=>dailyMoney(r.over)+' over').join(' · '))+'</span></div>':'<p class="vf-note" style="margin-top:10px">No category overspend recorded.</p>');
 const active=d.goals.filter(g=>!g.covered),done=d.goals.filter(g=>g.covered);
 const categories=typeof JourneyEngine!=='undefined'?JourneyEngine.categories:[{id:'short',label:'Active goals'}];
 const group=(label,rows)=>rows.length?'<div class="vf-goal-group">'+label+'</div>'+rows.map(vfGoalRow).join(''):'';
 el('dailyGoals').innerHTML=categories.map(c=>group(c.label,active.filter(g=>(typeof JourneyEngine!=='undefined'?JourneyEngine.category(g,policy):'short')===c.id))).join('')+(active.length?'':'<p class="vf-note">No unfinished goals in the saved plan.</p>')+(done.length?'<details class="vf-more"><summary>Funded goals</summary>'+categories.map(c=>group(c.label,done.filter(g=>(typeof JourneyEngine!=='undefined'?JourneyEngine.category(g,policy):'short')===c.id))).join('')+'</details>':'');
 const max=Math.max(1,...d.recent.map(r=>r.amount));
 el('dailyRecent').innerHTML=d.recent.length?d.recent.map(r=>'<div class="vf-spend-row"><div class="vf-spend-label"><span title="'+esc(r.name)+'">'+esc(r.name)+'</span><span class="vf-exact vf-spend-amount">'+esc(dailyMoney(r.amount))+'</span></div><div class="vf-spend-track" role="img" aria-label="'+esc(r.name)+' relative spending"><div class="vf-spend-fill" style="width:'+Math.max(0,Math.min(100,r.amount/max*100))+'%"></div></div></div>').join(''):'<p class="vf-note">No recent recorded expenses.</p>';
 el('dailyStatus').textContent='Updated '+new Date(d.asOf).toLocaleString('en-SG',{timeZone:'Asia/Singapore',dateStyle:'medium',timeStyle:'short'})+' SGT';
 el('dailyBody').hidden=false;
}
async function refreshDailyOverview(){
 if(dailyInFlight)return;
 dailyInFlight=true;el('dailyRefresh').disabled=true;el('dailyBody').hidden=true;el('dailyStatus').textContent='Reading latest saved Fintrack records…';
 try{
  const workbook=XLSX.read(await downloadExcelFile(true),{type:'array'});
  await Promise.all([import('./insurance-engine.js?v=month-overrides-1'),import('./tax-engine.js?v=tax-2'),import('./tax-storage.js?v=tax-2'),import('./property-tax-engine.js?v=1'),import('./property-tax-storage.js?v=1')]);
  await import('./goals.js?v=horizontal-forecast-2');
  const sheet=workbook.Sheets[ROADMAP_SHEET];
  let policy=null;
  try{policy=JourneyEngine.validate(RoadmapEngine.decode([[sheet?.A1?.v,sheet?.B1?.v]])?.plan?.journey);}catch{}
  const result=await window.calculateFinancePlanFromWorkbook(workbook,{dailyOverview:true,roadmapPolicy:policy});
  if(!result.daily)throw Error('Daily overview unavailable.');
  renderDailyOverview(result.daily,policy);dailyLoadedDay=dailyDay();
  try{
   const savedPlan=await window.calculateFinancePlanFromWorkbook(workbook,{forecastView:true});
   setupRoadmapForecast(savedPlan.forecast);
  }catch(forecastError){el('forecastStatus').textContent='Goal forecast unavailable · refresh to retry';console.error(forecastError);}
 }catch(e){el('dailyStatus').textContent='Daily overview unavailable. Refresh to retry; no financial records were changed.';console.error('Daily overview failed',e);}
 finally{dailyInFlight=false;el('dailyRefresh').disabled=false;}
}


// Visualization only: the unchanged Goals allocator provides every value.
let savedForecast=null,activeForecast=null,forecastMonthIndex=0;
function setupRoadmapForecast(plan){
 if(!plan)throw Error('No forecast');
 savedForecast=activeForecast=plan;forecastMonthIndex=0;
 el('forecastDelta').value=0;el('forecastScenarioStatus').textContent='';el('forecastRoomResult').textContent='';
 el('forecastSource').innerHTML='<option value="">All funds</option>'+plan.goals.map(g=>'<option value="'+g.index+'">'+esc(g.name)+'</option>').join('');
 el('forecastStatus').textContent='Forecast · includes configured income and adjustments';
 el('forecastHorizon').onchange=()=>{forecastMonthIndex=0;renderForecastChart();};
 el('forecastReset').onclick=()=>{activeForecast=savedForecast;el('forecastDelta').value=0;el('forecastStatus').textContent='Forecast · includes configured income and adjustments';el('forecastScenarioStatus').textContent='';renderForecastChart();};
 el('forecastApply').onclick=()=>{
  const delta=Number(el('forecastDelta').value);
  if(!Number.isFinite(delta)||delta < -savedForecast.cash){el('forecastScenarioStatus').textContent='Cash removal exceeds available cash.';return;}
  try{
   const result=window.previewRoadmapGoalCash(delta);
   if(!result){el('forecastScenarioStatus').textContent='Preview unavailable';return;}
   activeForecast=result.forecast;el('forecastStatus').textContent='Preview · '+dailyMoney(Math.abs(delta))+(delta<0?' removed':delta>0?' added':' change');
   const gaps=[result.floorGap>.005?'Safety floor '+dailyMoney(result.floorGap):'',result.cashGap>.005?'Cash gap '+dailyMoney(result.cashGap):'',result.carryGap>.005?'Monthly deficit '+dailyMoney(result.carryGap):''].filter(Boolean);
   el('forecastScenarioStatus').innerHTML='<div class="vf-forecast-status '+(result.ok?'':'bad')+'">'+(result.ok?'✓ All checked targets covered':'! Plan needs attention')+(gaps.length?' · '+esc(gaps.join(' · ')):'')+'</div>';
   renderForecastChart();
  }catch(e){el('forecastScenarioStatus').textContent='Preview unavailable';console.error(e);}
 };
 el('forecastRoom').onclick=()=>{const output=el('forecastRoomResult');output.textContent='Checking…';requestAnimationFrame(()=>{try{const source=el('forecastSource').value;output.textContent=dailyMoney(window.roadmapGoalSpendingRoom(source===''?null:Number(source)));}catch(e){output.textContent='Unavailable';console.error(e);}});};
 renderForecastChart();
}
function renderForecastChart(){
 const plan=activeForecast;if(!plan)return;
 const months=plan.months.slice(0,Number(el('forecastHorizon').value)||24);
 const rows=plan.timelineRows;
 forecastMonthIndex=Math.min(forecastMonthIndex,Math.max(0,months.length-1));
 const chart=el('forecastChart');
 // Use integer cents for the visible cells and sum those cents for the header.
 const cents=n=>Math.round(Math.max(0,Number(n)||0)*100);
 const money=n=>esc(dailyMoney(n/100));
 const values=rows.map(r=>months.map((_,i)=>cents(r.allocations[i])+(i===0?cents(r.assigned):0)));
 const totals=months.map((_,i)=>values.reduce((sum,r)=>sum+r[i],0));
 const header='<thead><tr><th scope="col" class="vf-timeline-label">Goal / funding timing<small>Saved / target</small></th>'+months.map((m,i)=>'<th scope="col"><button class="vf-timeline-month" type="button" data-month="'+i+'" aria-pressed="'+(i===forecastMonthIndex)+'"><span>'+esc(m.label)+'</span><b>'+money(totals[i])+'</b>'+(i===0?'<small>Assigned + planned</small>':'')+'</button></th>').join('')+'</tr></thead>';
 const body=['Needs','Wants'].map(group=>{
  const members=rows.map((r,i)=>({r,i})).filter(({r})=>r.group===group);
  if(!members.length)return '';
  return '<tbody aria-label="'+group+'"><tr class="vf-timeline-group"><th scope="rowgroup" colspan="1">'+group+'</th><td colspan="'+months.length+'"></td></tr>'+members.map(({r,i})=>{
    const ratio=r.target>0?Math.min(100,Math.max(0,100*r.saved/r.target)):0;
    const pct=ratio<100?Math.min(99.9,Math.round(ratio*10)/10):100;
    const status=r.gap>.005?'Short '+dailyMoney(r.gap):r.unknown?'Deadline unverified':r.completion?'Funded: '+r.completion:'Not fully funded';
    const tone=r.gap>.005?'late':r.unknown?'unknown':'';
    return '<tr class="vf-timeline-row"><th scope="row" class="vf-timeline-label"><strong>'+esc(r.name)+'</strong><small class="'+tone+'">'+esc(status)+'</small><small>'+esc(dailyMoney(r.saved))+' / '+esc(dailyMoney(r.target))+'</small><span class="vf-timeline-progress"><i style="width:'+pct+'%"></i><b>'+pct+'%</b></span></th>'+months.map((m,j)=>{
      const amount=values[i][j],deadline=r.deadlines.includes(j)||(j===0&&r.deadlines.some(d=>Number.isFinite(d)&&d<0)),assigned=j===0?cents(r.assigned):0,planned=cents(r.allocations[j]);
      const description=r.name+' · '+m.label+' · '+(j===0?'Assigned '+dailyMoney(assigned/100)+'; proposed '+dailyMoney(planned/100):dailyMoney(amount/100))+(deadline?' · funding deadline':'');
      return '<td class="'+(deadline?'vf-deadline':'')+'" title="'+esc(description)+'"><span class="vf-timeline-chunk '+(amount?(tone==='late'?'late':tone==='unknown'?'unknown':'funding'):'empty')+'">'+(amount?money(amount):'—')+'</span>'+(j===0&&assigned&&planned?'<small class="vf-timeline-split">'+money(assigned)+' + '+money(planned)+'</small>':'')+(deadline?'<small class="vf-timeline-due">Due</small>':'')+'</td>';
    }).join('')+'</tr>';
  }).join('')+'</tbody>';
 }).join('');
 const scroll=chart.scrollLeft;
 chart.innerHTML='<table class="vf-timeline-table" aria-label="Horizontal financial forecast by goal and month">'+header+body+'</table>';
 chart.scrollLeft=scroll;
 chart.onclick=event=>{const button=event.target.closest('[data-month]');if(!button)return;forecastMonthIndex=Number(button.dataset.month);chart.querySelectorAll('[data-month]').forEach(b=>b.setAttribute('aria-pressed',String(b===button)));renderForecastMonth(months[forecastMonthIndex],forecastMonthIndex===0?rows.reduce((s,r)=>s+r.assigned,0):null);};
 renderForecastMonth(months[forecastMonthIndex],forecastMonthIndex===0?rows.reduce((s,r)=>s+r.assigned,0):null);
 el('forecastCompletion').innerHTML=plan.goals.map(g=>'<div class="vf-month-row"><span>'+esc(g.name)+'</span><b class="vf-forecast-chip">'+esc(g.gap>.005?'! '+dailyMoney(g.gap)+' short':g.unknown?'Outside forecast':g.completion||'Not funded')+'</b></div>').join('');
}
function renderForecastMonth(m,assigned=null){
 if(!m){el('forecastMonth').textContent='No future months';return;}
 const metric=(label,n)=>'<div><small>'+esc(label)+'</small><b>'+esc(dailyMoney(n))+'</b></div>';
 const max=Math.max(1,...m.goals.map(g=>g.amount));
 el('forecastMonth').innerHTML='<div class="vf-chart-legend"><span><i class="vf-need"></i>Needs</span><span><i class="vf-want"></i>Wants</span></div><h3>'+esc(m.label)+' · '+(assigned!==null?'Current month':m.received?'Received salary':'Forecast')+'</h3><div class="vf-month-metrics">'+(assigned!==null?metric('Already assigned',assigned)+metric('Proposed allocation',m.total):metric('Income',m.salary)+metric('Budget',m.budget)+metric('To goals',m.total))+(m.adjustment?metric('Adjustment',m.adjustment):'')+(m.surplusIn>.005?metric('Carry-in',m.surplusIn):'')+(m.unallocated>.005?metric('Carry-out',m.unallocated):'')+(m.deficit>.005?metric('Shortfall',m.deficit):'')+'</div><div class="vf-month-split">'+m.goals.filter(g=>g.amount>.005).map(g=>'<div><div class="vf-month-row"><span>'+esc(g.name)+(g.advance>.005?' <small>(incl. advance)</small>':'')+'</span><b>'+esc(dailyMoney(g.amount))+'</b></div><div class="vf-mini-track"><i style="width:'+Math.min(100,100*g.amount/max)+'%;background:'+(g.group==='Needs'?'#248e7d':'#8da6da')+'"></i></div></div>').join('')+'</div>';
}
