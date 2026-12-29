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
 el('rmDate').textContent='Snapshot as at '+p.snapshotDate+' · update inputs after each review.';
 el('rmCards').innerHTML=[['Estimated working family net worth',d.netWorth,'Excludes partner last-resort reserve; home is an area estimate'],['Combined CPF savings',d.cpf,'Restricted retirement, health and housing balances'],['Cash-backed emergency fund',f.emergencyCash,'Not the same as bank balances or pending claims'],['Emergency safety-floor gap',d.emergencyGap,'Part of the existing emergency target']].map(([l,v,n])=>'<div class="rm-kpi"><span>'+esc(l)+'</span><strong>'+esc(money(v))+'</strong><small>'+esc(n)+'</small></div>').join('');
 el('rmAssets').innerHTML=table(['Snapshot item','Amount','Status'],[['Fintrack net assets',money(f.fintrackNetAssets),'Reported net assets, includes claims / child balances'],['CPF — primary earner',money(d.own),'Reported'],['CPF — partner',money(d.partner),'Reported'],['Home estimate',money(f.homeEstimate),'Unverified valuation'],['Outstanding mortgage',money(f.mortgage),'Reported liability'],['Home equity',money(d.equity),'Estimate'],['Stocks',money(f.stockReported),'Reported amount, not market value']]);
 el('rmCash').innerHTML=table(['Scenario','Monthly capacity','12 months, illustrative'],d.scenarios.map(([name,value])=>[name,money(value),money(value===null?null:value*12)]));
 el('rmIncome').textContent='Monthly income used: '+money(d.monthlyIncome)+'. Capacity is before new discretionary goals and investing; existing annual obligations and the proposed child accident premium are included. No bonus or salary increase assumed.';
 el('rmRetirement').innerHTML=table(['Retirement age','Bridge years','Bridge fund in today’s dollars'],d.retirement.map(r=>[r.age,r.bridgeYears??'Unknown',money(r.target)]));
 el('rmGoals').innerHTML=table(['Goal / expense','Target / provision','Treatment','Notes'],p.goals);
 el('rmBenefits').innerHTML=table(['Benefit','Amount / timing','Status / treatment'],p.benefits);
 el('rmCoverage').innerHTML=table(['Coverage','Status','Action'],p.coverage);
 el('rmBank').innerHTML=table(['Product','Use / rule','Notes'],p.bankRules);
 el('rmActions').replaceChildren(...p.actions.map((row,i)=>{
   const label=document.createElement('label');label.className='rm-check';
   const check=document.createElement('input');check.type='checkbox';check.checked=!!row[2];check.addEventListener('change',()=>{roadmapState.actions[i][2]=check.checked;el('rmJson').value=JSON.stringify(roadmapState,null,2);markDirty();});
   const span=document.createElement('span');span.textContent=row[0]+' — '+row[1];label.append(check,span);return label;
 }));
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
