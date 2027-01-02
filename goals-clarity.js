// One presentation model: cash today, progress already recorded, and future funding
// are separate. All forecast numbers come from the same allocator.
function goalDisplayGroup(goal,index){
  const group=goal.group || goalsData[index]?.group;
  return goalFundingGroup({...goal,group});
}
function goalGroupedTableBodies(entries,render){
  return ['Needs','Wants'].map(group=>{
    const members=entries.filter(({g,i})=>goalDisplayGroup(g,i)===group);
    return members.length?`<tbody aria-label="${group}"><tr class="gc-group-row"><th colspan="3" scope="rowgroup">${group}<small>${group==='Needs'?'Essential goals':'Lifestyle & optional goals'}</small></th></tr>${members.map(render).join('')}</tbody>`:'';
  }).join('');
}
function clarityCategories(){
  const types=typeof JourneyEngine!=='undefined'?JourneyEngine.categories:[{id:'short',label:'Goals',detail:'Existing goals'}];
  return types.map(type=>({...type,members:goalsData.map((g,i)=>({g,i})).filter(({g})=>(typeof JourneyEngine!=='undefined'?JourneyEngine.category(g,window.fintrackJourneyPolicy):'short')===type.id)})).filter(t=>t.members.length);
}
function clarityGroupedGoalCards(){
  return clarityCategories().map(type=>`<section class="gc-setup-group" aria-label="${escapeHtml(type.label)}"><h2>${escapeHtml(type.label)}</h2><div class="gc-setup-list">${type.members.map(({g,i})=>clarityGoalCard(g,i)).join('')}</div></section>`).join('')||'<p class="gc-note">No goals yet. Add a goal above.</p>';
}
function clarityCash(dep) {
  return {...goalFundingReconciliation(dep),reserved:compactMoney(ccOwed+dep.remainingBudget+dep.futureSalaryHold)};
}

function clarityGoalRows(model) {
  const funding=model.assignmentFunding||goalAssignmentFunding();
  return model.goalState.map((state,idx)=>{
    const goal=goalsData[idx], insurance=!!state.insuranceMilestones;
    const month=Math.min(model.MONTHS-1,Math.max(0,state.deadlineMo??17));
    const sum=a=>compactMoney((a||[]).slice(0,month+1).reduce((s,n)=>s+(n||0),0));
    const base=insurance?state.insuranceCurrentBase:model.allocationBaseData[idx];
    const boosts=insurance?state.insuranceCurrentAdjustments:model.allocationCashflowData[idx];
    const assigned=compactMoney(Math.max(0,+goal.manualSaved||0));
    const backing=funding[idx];
    const recorded=insurance?0:compactRecordedForGoal(idx);
    const now=compactMoney(Math.min(state.effectiveTarget,assigned+recorded));
    const proposed=compactMoney(base?.[0]||0);
    const future=compactMoney(sum(base)-proposed+sum(boosts));
    const projected=compactMoney(model.progressDollars[idx][month]);
    const target=compactMoney(state.effectiveTarget);
    const gap=compactMoney(insurance?state.insuranceGap:Math.max(0,target-projected));
    const unknown=insurance?state.insuranceUnverified:state.deadlineMo===null||state.deadlineMo>=model.MONTHS;
    const status=unknown?'Check deadline':gap>=.01?'Shortfall':state.initialSaved>=target?(backing.unbacked>.005?'Assignment not fully funded':backing.claims>.005?'Covered incl. pending claims':'Covered now'):'On track · forecast';
    return {idx,name:state.name,insurance,state,assigned,backing,recorded,now,proposed,future,projected,target,gap,unknown,status,month};
  });
}
function clarityCashHTML(dep) {
  const cash=clarityCash(dep);
  const line=(label,value,cls='')=>`<div class="gc-ledger-row ${cls}"><span>${label}</span><b>${formatCurrency(value)}</b></div>`;
  const earlyRows=(dep.futureSalaryGoalBuckets||[]).map(b=>line('Of which: '+escapeHtml(b.label||b.monthKey)+' savings received early',b.goalBucket)).join('');
  const budgetRows=(dep.futureSalaryHoldDetails||[]).map(b=>line('− '+escapeHtml(b.label||b.monthKey)+' budget protected',b.budgetReserve??b.reserve)).join('');
  return `<section class="gc-cash" aria-label="Cash reconciliation"><div class="gc-kpis">
    <div class="gc-kpi primary"><span>Assignable goal funds · including claims</span><strong>${formatCurrency(cash.assignable)}</strong><small>${formatCurrency(dep.deployable)} received cash + ${formatCurrency(dep.claimReceivableForGoals)} pending claims${cash.protection.total>.005?' − '+formatCurrency(cash.protection.total)+' reserved cashflow':''}</small>${dep.futureSalaryGoalBucketTotal>.005?`<small>Includes ${formatCurrency(dep.futureSalaryGoalBucketTotal)} received savings for future months</small>`:''}</div>
    <div class="gc-kpi"><span>Assigned to goals</span><strong>${formatCurrency(cash.assigned)}</strong><small>Includes expected claims</small></div>
    <div class="gc-kpi ${cash.free<0?'warning':''}"><span>${cash.free<0?'Over-assigned':'Unassigned after commitments'}</span><strong>${formatCurrency(Math.abs(cash.free))}</strong><small>${cash.free<0?'Reduce assignments before saving':'Available to assign'}</small></div>
    </div><details class="gc-reconcile"><summary>Reconcile goal funds <span>Bank balances → available goal funds</span></summary><div class="gc-reconcile-grid"><div>
    ${line('Selected account balances',dep.rawSavings)}
    ${line('− Credit cards owed',ccOwed)}
    ${line('− Bills still to pay (selected funding accounts)',dep.unpaidGoalBills)}
    <p>${formatCurrency(dep.externallyFundedBills||0)} of unpaid bills funded outside selected accounts are not deducted.</p>
    ${line('− Monthly expenses still reserved',dep.remainingMonthlyExpenseBudget)}
    ${budgetRows||line('− Future-month budgets protected',dep.futureSalaryHold)}
    ${dep.currentCashShortfall>.005?line('= Cash balance after protections',-dep.currentCashShortfall,'total'):''}
    ${line('= Cash for goals after protections',dep.deployable,'total')}
    ${dep.currentCashShortfall>.005?`<p class="gc-alert">Cash shortfall: ${formatCurrency(dep.currentCashShortfall)}. Future income must cover this before goals.</p>`:''}
    ${line('Of which: current-month cash',dep.currentMonthCash??dep.deployable)}${earlyRows}
    </div><div>
    ${line('Cash for goals today (before cashflow commitments)',dep.deployable)}
    ${line('+ Pending claims',dep.claimReceivableForGoals)}
    ${line('= Goal funds before cashflow commitments',cash.gross,'total')}
    ${cash.protection.rows.filter(r=>r.reserved>.005).map(r=>line('− '+escapeHtml(formatMonthKeyLabel(r.monthKey))+' · '+escapeHtml(r.label)+' (reserved)',r.reserved)).join('')}
    ${line('= Assignable goal funds',cash.assignable,'total')}
    ${line('− Assigned to goals',cash.assigned)}
    ${line(cash.free<0?'= Over-assigned after commitments':'= Genuinely unassigned funds',cash.free,'total')}
    <p><b>${formatCurrency(dep.claimReceivableForGoals)} pending claims included in total goal funds.</b> Claims are not cash until received. Assignments earmark funds; they do not move money.</p>
    <p>Received future-month savings are assignable now, but count as contributions in their salary month, after that month's cashflow adjustments. The month allocation is recalculated from the current balances and assignment priorities; no second deposit is assumed. Reserved cashflow is already deducted in the monthly forecast, not deducted again.</p>${cash.protection.unfunded>.005?'<p class="gc-alert">'+formatCurrency(cash.protection.unfunded)+' of scheduled costs exceed their received-month funding and remain in the forecast.</p>':''}</div></div></details></section>`;
}
function clarityGoalCard(goal,idx) {
  const name=escapeHtml(goal.name),assigned=compactTotalAssignedForGoal(idx);
  return `<article class="gc-setup-row" id="compactGoal_${idx}">
    <div class="gc-setup-line">
      <div class="gc-setup-name"><strong>${name}</strong><small>${escapeHtml(goal.group||'Wants')} · ${escapeHtml(goal.urgency||'Medium')}</small></div>
      <div class="gc-setup-stat"><small>Target incl. buffer</small><b id="gcTarget_${idx}">${formatCurrency(compactGoalTargetWithBuffer(idx))}</b></div>
      <div class="gc-setup-stat"><small>Deadline</small><b id="gcDue_${idx}">${goal.endDate?escapeHtml(formatDateDisplay(goal.endDate)):'—'}</b></div>
      <label class="gc-setup-assignment"><span>Assigned ($)</span><input id="gcCash_${idx}" aria-label="Assigned funds for ${name}" type="number" min="0" step="0.01" value="${(+goal.manualSaved||0).toFixed(2)}" oninput="assignClarityCash(${idx},this.value)"></label>
      <input type="hidden" id="cgSlider_${idx}" value="${assigned}"><input type="hidden" id="cgAmount_${idx}" value="${assigned}">
      <button class="gc-edit-toggle" type="button" aria-expanded="false" aria-controls="gcEdit_${idx}" onclick="toggleClarityEdit(${idx},this)">Edit</button>
    </div>
    <div class="gc-setup-edit" id="gcEdit_${idx}" hidden>${compactGoalSetupRow(goal,idx)}</div>
  </article>`;
}
function toggleClarityEdit(idx,button){
  const panel=document.getElementById('gcEdit_'+idx);
  panel.hidden=!panel.hidden;button.setAttribute('aria-expanded',String(!panel.hidden));button.textContent=panel.hidden?'Edit':'Done';
}
function assignClarityCash(idx,value) {
  if(value==='')return;
  const amount=Number(value);if(!Number.isFinite(amount))return;
  assignCompactGoal(idx,Math.max(0,amount)+compactRecordedForGoal(idx));
}
function renderClarityPage() {
  compactNormaliseManualAssignments();if(!compactSavedPlan)captureCompactSavedPlan();
  const today=toDateInputValue(new Date());
  const container=document.getElementById('goalsContainer');
  const openEdits=goalsData.map((g,i)=>document.getElementById('gcEdit_'+i)?.hidden===false);
  const expanded=['gcAdd','gcAccounts','gcAdjustments'].filter(id=>document.getElementById(id)?.open);
  container.innerHTML=`<div class="gc-setup-toolbar"><div><h2>Manage goals</h2><small>Assignments are a preview until saved.</small></div><div class="gc-toolbar-actions"><a class="gc-roadmap-link" href="roadmap.html#goalForecast">Financial forecast ↗</a><button class="btn-primary" onclick="compactSmartAssign()">Suggest assignments</button></div></div>
  <div id="compactGoalSummary"></div><div id="gcOverall" aria-live="polite"></div>
  <details class="gc-panel gc-compact-panel" id="gcAdd"><summary>＋ Add a goal</summary><form class="cg-add-form" onsubmit="event.preventDefault();addCompactGoal(this)"><label>Goal name<input name="name" required maxlength="100"></label><label>Target ($)<input name="target" type="number" min="0.01" step="0.01" required></label><label>Start<input name="start" type="date" value="${today}" required></label><label>Deadline<input name="end" type="date" required></label><label>Priority<select name="urgency">${compactPriorityOptions('Medium')}</select></label><label>Group<select name="group">${compactGroupOptions('Wants')}</select></label><button type="submit" class="btn-primary">Add goal</button><p class="cg-form-message" role="status"></p></form></details>
  <div id="compactGoalRows">${clarityGroupedGoalCards()}</div>
  <details class="gc-panel gc-compact-panel" id="gcAccounts"><summary>Funding accounts</summary><div class="cg-accounts">${allAccounts.filter(a=>a.type==='Savings').map(a=>`<label><input type="checkbox" value="${escapeHtml(a.name)}" ${goalSavingsAccts.includes(a.name)?'checked':''} onchange="toggleGoalAccount(this)">${escapeHtml(a.name)} <strong>${formatCurrency(savingsBalances[a.name]||0)}</strong></label>`).join('')}</div></details>
  <details class="gc-panel gc-compact-panel" id="gcAdjustments"><summary>Forecast adjustments</summary><small>Forecast only · excludes pending claims</small><div id="compactAdjustments"></div></details>
  <footer class="gc-save"><span id="goalsAutosaveStatus" role="status"></span><div><button id="compactResetPlan" class="btn-secondary" onclick="resetCompactPlan()">Reset preview</button><button id="compactSavePlan" class="btn-primary" onclick="saveCompactPlan()">Save plan</button></div></footer>`;
  expanded.forEach(id=>{document.getElementById(id).open=true;});
  openEdits.forEach((open,i)=>{if(open){const button=document.querySelector?.('[aria-controls="gcEdit_'+i+'"]');if(button)toggleClarityEdit(i,button);}});
  renderIncomeBoostsPanel(document.getElementById('compactAdjustments'));
  refreshCompactGoalForecast();updateCompactSaveStatus();
}
function renderClarityForecast() {
  const dep=computeDeployableBalance(),cash=clarityCash(dep),floor=emergencyFloorStatus(dep);
  const summary=document.getElementById('compactGoalSummary');
  if(!summary)return;
  const reconcile=summary.querySelector?.('.gc-reconcile')?.open;
  summary.innerHTML=clarityCashHTML(dep);
  if(reconcile&&summary.querySelector)summary.querySelector('.gc-reconcile').open=true;
  const warning=document.getElementById('gcOverall');
  const notes=[];
  if(cash.free<-.005)notes.push('Over-assigned by '+formatCurrency(-cash.free));
  if(floor.gap>.005)notes.push('Emergency safety floor: '+formatCurrency(floor.gap)+' still needed');
  warning.innerHTML=notes.length?`<div class="gc-setup-warning">${escapeHtml(notes.join(' · '))} <a href="roadmap.html">View roadmap ↗</a></div>`:'';
  goalsData.forEach((goal,i)=>{
    document.getElementById('gcTarget_'+i).textContent=formatCurrency(compactGoalTargetWithBuffer(i));
    document.getElementById('gcDue_'+i).textContent=goal.endDate?formatDateDisplay(goal.endDate):'—';
    const input=document.getElementById('gcCash_'+i);if(document.activeElement!==input)input.value=(+goal.manualSaved||0).toFixed(2);
  });
  updateCompactSaveStatus();
}
// Round an entire displayed column together so its visible parts equal its total.
function clarityRoundedParts(values) {
  const cents=values.map(n=>Math.floor(Math.max(0,n)*100+1e-7));
  let left=Math.round(values.reduce((s,n)=>s+Math.max(0,n),0)*100)-cents.reduce((s,n)=>s+n,0);
  const order=values.map((n,i)=>({i,f:n*100-cents[i]})).sort((a,b)=>b.f-a.f);
  for(let i=0;i<left;i++)cents[order[i%order.length].i]++;
  return cents.map(n=>n/100);
}
function clarityMonthlyLedgerRow(label,amount,detail='',sign=false,cls='') {
  const value=Number(amount)||0;
  return `<div class="gc-ledger-row ${cls}"><span>${escapeHtml(label)}${detail?`<small>${escapeHtml(detail)}</small>`:''}</span><b>${sign&&value>0?'+ ':value<0?'− ':''}${formatCurrency(Math.abs(value))}</b></div>`;
}
function claritySalaryBreakdown(ledger,monthDate) {
  if(ledger.recordedSalary>0){
    const rows=getRecordedFutureSalaryRows(monthDate);
    return `<details><summary>Recorded salary detail · ${formatCurrency(ledger.recordedSalary)}</summary><p>Salary already received for this month, not a new forecast deposit.</p>${rows.map(row=>clarityMonthlyLedgerRow(clean(row["Transaction"])||'Salary',getAmount(row["Amount"]),clean(row["Account"]))).join('')}</details>`;
  }
  const rows=historicalStats.salarySampleRows||[],count=historicalStats.salarySampleCount||0;
  return `<details><summary>How income is estimated</summary><p>Salary income paid into selected funding accounts only, from the last 12 completed months. Months with no positive salary and unusually high salary months are excluded. Other configured income is listed under cashflow adjustments.</p>${rows.map(r=>clarityMonthlyLedgerRow(formatMonthKeyLabel(r.month),r.amount,r.included?'Included in average':r.reason)).join('')}${count?clarityMonthlyLedgerRow('Included salary total',historicalStats.salarySampleTotal)+clarityMonthlyLedgerRow('Average ÷ '+count+' included months',ledger.salary,'Recurring salary estimate',false,'total'):clarityMonthlyLedgerRow('Recurring salary estimate',ledger.salary,count?'':'No recorded salary sample available')}</details>`;
}
function clarityAdjustmentBreakdown(ledger) {
  const rows=ledger.adjustmentRows||[],included=rows.filter(r=>r.included);
  const plus=included.reduce((s,r)=>s+Math.max(0,r.amount),0);
  const minus=included.reduce((s,r)=>s+Math.min(0,r.amount),0);
  const cadence={once:'One-time',monthly:'Monthly',yearly:'Yearly'};
  return `<div class="gc-month-subsection"><h4>Cashflow adjustments</h4>${rows.length?rows.map(r=>clarityMonthlyLedgerRow(r.label,r.amount,(cadence[r.frequency]||'')+' · '+r.destination+(r.included?'':' · Excluded: goal not found'),true)).join(''):'<p>No cashflow adjustments this month.</p>'}${included.length?clarityMonthlyLedgerRow('Total additions',plus,'',true)+clarityMonthlyLedgerRow('Total reductions',minus,'',true):''}${clarityMonthlyLedgerRow('Net cashflow adjustment',ledger.adjustment,'',true,'total')}</div>`;
}
function renderClarityMonthly(model) {
  if(!model)return;
  const months=Math.min(model.MONTHS,Number(document.getElementById('gcHorizon')?.value||12));
  const dep=computeDeployableBalance(),cash=clarityCash(dep);
  let html='<div class="gc-months">';
  for(let m=0;m<months;m++){
    const ledger=model.monthLedger[m];
    const parts=clarityRoundedParts([...model.allocationData.map(a=>a[m]||0),model.unallocatedData[m]||0]);
    const allocated=compactMoney(parts.slice(0,-1).reduce((s,n)=>s+n,0));
    const opening=ledger.openingAssigned||0;
    const unbacked=m===0?Math.max(0,cash.assigned-cash.gross):0;
    const splitTotal=compactMoney(ledger.available+opening);
    const available=compactMoney(splitTotal-unbacked);
    const summary=m===0?'Current-month funds · proposed split':ledger.recordedSalary?'Received salary · advance assignments':ledger.surplusIn>.005?'Income + earlier unused funds':'Income forecast · after budget';
    html+=`<details class="gc-month" ${m===0?'open':''}><summary><span><b>${escapeHtml(model.fullLabels[m])}</b><small>${summary}</small></span><strong>${formatCurrency(available)}</strong></summary><div class="gc-month-body"><div class="gc-month-source"><h4>Money available</h4>`;
    const line=clarityMonthlyLedgerRow;
    if(m===0){
      html+=line('Current-month cash',dep.currentMonthCash??dep.deployable)+line('Pending claims',dep.claimReceivableForGoals||0,'Expected reimbursements, not received cash',true)+line('Current-month goal funds',CashRules.planningTotal(dep.currentMonthCash??dep.deployable,dep.claimReceivableForGoals),'',false,'total')+line('Already assigned to this month',-opening)+line('Unassigned funds for this month',ledger.base)+(unbacked>.005?line('Unfunded opening assignments',unbacked,'Must be covered by future income or reduced',true):'');
    }else{
      const monthDate=new Date(model.today.getFullYear(),model.today.getMonth()+m,1);
      html+=line(ledger.recordedSalary?'Salary received early':'Estimated recurring salary',ledger.salary)+claritySalaryBreakdown(ledger,monthDate)+line('Budget reserve',-ledger.budget);
      const breakdown=getFutureMonthBudgetBreakdown(monthDate);
      html+=`<details><summary>Budget reserve breakdown</summary><p>Regular budgets with month overrides, less spending already recorded for that month. Bills funded outside selected accounts are excluded.</p>${[['Bill',breakdown.bills],['Monthly expense',breakdown.monthly]].map(([label,rows])=>rows.map(row=>line(label+': '+row.category,row.allocated)+(Math.abs(row.spent||0)>.005?line('Already recorded: '+row.category,-row.spent):'')).join('')).join('')}</details>`;
      const protectedSurplus=Math.max(0,ledger.salary-ledger.budget-ledger.base);
      if(ledger.recordedSalary&&protectedSurplus>.005)html+=line('Early salary surplus absorbed by existing cash shortfall',-protectedSurplus);
      html+=line('Income available after budget',ledger.base,'Before cashflow adjustments',false,'total');
    }
    if(ledger.advanceRequested>.005)html+=line('Advance assignments made today',ledger.advanceRequested,'Included in this month, not extra cash')+line('Of which: funded after adjustments',ledger.advanceAssigned);
    if(ledger.surplusIn>.005)html+=line('Unused funds carried from earlier months',ledger.surplusIn,'Not new income',true);
    html+=clarityAdjustmentBreakdown(ledger);
    if(ledger.budgetDeficit>.005)html+=line('This month’s budget shortfall',-ledger.budgetDeficit);
    if(ledger.carryIn>.005)html+=line(m===0?'Opening cash and assignment shortfall':'Earlier cash and assignment shortfall',-ledger.carryIn);
    if(ledger.carryOut>.005)html+=line('Uncovered shortfall carried forward',ledger.carryOut,'Reconciliation only; not income or spendable cash',true);
    html+=`<div class="gc-ledger-row total"><span>${m===0&&unbacked>.005?'Funded portion of split':'Available for this split'}</span><b>${formatCurrency(available)}</b></div>${ledger.carryOut>.005?`<p class="gc-alert">${formatCurrency(ledger.carryOut)} shortfall carries forward.</p>`:''}</div><div class="gc-month-dest"><h4>${m===0?'Proposed assignments':'Planned contributions'}</h4>`;
    model.goalState.forEach((g,i)=>{const n=compactMoney(parts[i]+(m===0?Number(g.manualAssigned||0):0));if(n>.005)html+=`<div class="gc-ledger-row"><span>${escapeHtml(g.name)}${g.insuranceMilestones?'<small>Includes renewals as their saving windows open</small>':''}${model.advanceAllocationData?.[i]?.[m]>.005?'<small>Includes '+formatCurrency(model.advanceAllocationData[i][m])+' assigned in advance</small>':''}</span><b>${formatCurrency(n)}</b></div>`;});
    html+=`<div class="gc-ledger-row"><span>${ledger.reservedForFutureNeeds>.005?'Reserved for unfinished Needs · carried forward':'Unallocated · carried forward'}</span><b>${formatCurrency(parts.at(-1))}</b></div><div class="gc-ledger-row total"><span>${unbacked>.005?'Total planned (includes unfunded)':'Total'}</span><b>${formatCurrency(compactMoney(allocated+opening+parts.at(-1)))}</b></div></div></div></details>`;
  }
  document.getElementById('compactGoalTimeline').innerHTML=html+'</div><p class="gc-note">The same forecast powers the goal cards and this monthly split. Cashflow additions first cover cash shortfalls. Wants can receive flexible funds earlier only after the emergency cash floor is forecast funded and every buffered Need and recurring payment remains covered by its deadline. Future recurring Needs keep separate saving windows. Wants-directed additions join shared funding while Needs are unfinished. Unused funds roll into the next month; they are not new income. Only add adjustments for money not already recorded. Amounts are rounded together so displayed totals reconcile. Insurance and annual property tax contributions include renewals in the earliest unpaid payment year and following year only; they do not increase the next-payment target.</p>';
}
renderCompactGoalsPage=renderClarityPage;
renderGoalsPage=renderClarityPage;
renderCompactGoalForecast=renderClarityForecast;
updateCompactAllocationSummary=renderClarityForecast;
// Suggestions use the same deadline/priority allocator as the forecast, not a
// second weighted algorithm. Cash and pending claims are assignable; future salary boosts are not.
compactSmartAssign=function(){
  goalsData.forEach(g=>{g.manualSaved=0;});
  const parts=withGoalCalculationCache(()=>{
    const received=buildGoalProjectionModel(18,60,true);
    const strict=clarityRoundedParts(received.allocationBaseData.map(a=>a.slice(0,received.lastReceivedMonth+1).reduce((sum,n)=>sum+n,0)));
    const forecast=buildGoalProjectionModel(18,60);
    const validateFloor=parts=>{
      goalsData.forEach((g,i)=>{g.manualSaved=parts[i];});
      if(emergencyFloorStatus().gap>.005){
        // No suggestion may assign optional funds while the actual floor is short.
        return parts.map((n,i)=>goalFundingGroup(goalsData[i])==="Wants"?0:n);
      }
      return parts;
    };
    if(!forecast.needsOnTrack)return validateFloor(strict);
    // Use the full forecast as a deadline certificate, but only earmark
    // money already received (plus claims). Never assign estimated income.
    const limit=Math.max(0,goalFundingReconciliation().assignable);
    let assigned=0,realPool=0,deficit=received.monthLedger[0].carryIn;
    const proposed=goalsData.map(()=>0);
    for(let m=0;m<=received.lastReceivedMonth;m++){
      const l=received.monthLedger[m];
      const net=realPool+l.base+received.cashflowReductionData[m]-l.budgetDeficit-deficit;
      realPool=Math.max(0,net);deficit=Math.max(0,-net);
      const desired=forecast.allocationBaseData.map(a=>a[m]||0);
      const sum=desired.reduce((a,b)=>a+b,0);
      const usable=Math.min(realPool,Math.max(0,limit-assigned),sum);
      if(sum>0)desired.forEach((n,i)=>{proposed[i]+=n*usable/sum;});
      assigned+=usable;realPool-=usable;
    }
    const rounded=clarityRoundedParts(proposed);
    goalsData.forEach((g,i)=>{g.manualSaved=rounded[i];});
    // Saved amounts have deterministic month attribution. Re-run that
    // exact representation before showing a suggestion, not just the
    // tentative monthly split; fall back if any Need is endangered.
    const checked=buildGoalProjectionModel(18,60);
    return checked.needsOnTrack && (emergencyFloorStatus().gap<.005 || !rounded.some((n,i)=>n>.005&&goalFundingGroup(goalsData[i])==="Wants"))?rounded:validateFloor(strict);
  });
  goalsData.forEach((g,i)=>{g.manualSaved=parts[i];});
  renderClarityPage();updateCompactSaveStatus();
};
