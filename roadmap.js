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
 el('rmFocus').innerHTML='<span class="rm-tag">Your next move</span><h2>'+esc(focusTitle)+'</h2><p class="rm-muted">'+esc(focusBody)+'</p>'+(hasProgress?'<div class="rm-progress"><div class="rm-progress-label"><span>Initial emergency floor</span><strong>'+esc(shortMoney(f.emergencyCash))+' / '+esc(shortMoney(a.emergencyFloor))+'</strong></div><div class="rm-track" role="progressbar" aria-label="Emergency safety floor" aria-valuemin="0" aria-valuemax="100" aria-valuenow="'+Math.round(progress)+'"><div class="rm-fill" style="width:'+progress+'%"></div></div><span class="rm-gap">'+(d.emergencyGap>0?esc(shortMoney(d.emergencyGap))+' to go · '+Math.round(progress)+'% funded':'Initial floor reached')+'</span></div>':'');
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
 initGlobalNav();el('rmImport').addEventListener('click',applyRoadmap);el('rmSave').addEventListener('click',saveRoadmap);el('rmReload').addEventListener('click',loadRoadmap);
 el('rmPartner').addEventListener('change',renderRoadmap);el('rmExtras').addEventListener('input',renderRoadmap);
 loadRoadmap();
}
