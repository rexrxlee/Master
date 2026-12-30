// One presentation model: cash today, progress already recorded, and future funding
// are separate. All forecast numbers come from the same allocator.
let goalView = 'overview';
let goalClarityModel = null;
function switchGoalView(view) {
  if (!['overview','monthly','settings'].includes(view)) return;
  goalView = view;
  document.querySelectorAll('[data-goal-view]').forEach(el => { el.hidden = el.dataset.goalView !== view; });
  document.querySelectorAll('[data-goal-tab]').forEach(el => { el.setAttribute('aria-selected',String(el.dataset.goalTab === view)); });
}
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
  return clarityCategories().map(type=>`<section class="gc-goal-section" aria-label="${escapeHtml(type.label)}"><h3>${escapeHtml(type.label)}<small>${escapeHtml(type.detail)}</small></h3><div class="gc-goal-grid">${type.members.map(({g,i})=>clarityGoalCard(g,i)).join('')}</div></section>`).join('')||'<p>No goals yet. Add one in Settings.</p>';
}
function clarityGroupedSettings(){
 return clarityCategories().map(type=>`<section class="gc-goal-section" aria-label="${escapeHtml(type.label)} settings"><h3>${escapeHtml(type.label)}</h3>${type.members.map(({g,i})=>`<details class="gc-setting"><summary>${escapeHtml(g.name)} · ${escapeHtml(g.group||'Wants')}</summary>${compactGoalSetupRow(g,i)}</details>`).join('')}</section>`).join('');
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
    <div class="gc-kpi"><span>Assigned to goals</span><strong>${formatCurrency(cash.assigned)}</strong><small>Cash and expected claims earmarked in this plan</small></div>
    <div class="gc-kpi ${cash.free<0?'warning':''}"><span>${cash.free<0?'Over-assigned':'Unassigned after commitments'}</span><strong>${formatCurrency(Math.abs(cash.free))}</strong><small>${cash.free<0?'Reduce assignments before saving':'Available to assign in your plan'}</small></div>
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
  const recorded=compactRecordedForGoal(idx),assigned=compactTotalAssignedForGoal(idx);
  const long=window.fintrackJourneyPolicy?.longTerm?.find(t=>t.name===goal.name);
  const milestone=long?`<div id="gcUltimate_${idx}" class="gc-ultimate"></div>`:"";
  return `<article class="gc-goal-card" id="compactGoal_${idx}"><div class="gc-goal-top"><div><span class="gc-eyebrow">${escapeHtml(goal.group||'Wants')} · ${escapeHtml(goal.urgency||'Medium')}</span><h3>${escapeHtml(goal.name)}</h3></div><span class="gc-pill" id="cgPill_${idx}">Checking</span></div>
    <div id="gcNumbers_${idx}" class="gc-goal-numbers"></div><div class="gc-progress"><span id="cgBar_${idx}"></span></div><p class="gc-result" id="cgStatus_${idx}"></p>${milestone}
    <details class="gc-assign"><summary>Adjust assignment <b id="cgAssignedMetric_${idx}">${formatCurrency(assigned)}</b></summary><div class="gc-assign-input"><label>Assigned funds ($)<input id="gcCash_${idx}" type="number" min="0" step="0.01" value="${(+goal.manualSaved||0).toFixed(2)}" oninput="assignClarityCash(${idx},this.value)"></label><input hidden id="cgSlider_${idx}" value="${assigned}"><input hidden id="cgAmount_${idx}" value="${assigned}"></div>${recorded>0?`<p>${formatCurrency(recorded)} of earlier recorded progress is shown separately from assigned cash.</p>`:''}<p>Preview only until you save. This does not transfer money.</p></details>
    <details class="gc-details"><summary>${goal.insuranceManaged?'Premium checkpoints & forecast':goal.propertyTaxAnnual?'Tax checkpoints & forecast':'Forecast calculation'}</summary><div id="gcBreakdown_${idx}"></div></details></article>`;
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
  container.innerHTML=`<nav class="gc-tabs" aria-label="Goal views"><button data-goal-tab="overview" onclick="switchGoalView('overview')">Overview</button><button data-goal-tab="monthly" onclick="switchGoalView('monthly')">Monthly plan</button><button data-goal-tab="settings" onclick="switchGoalView('settings')">Settings</button></nav>
  <div data-goal-view="overview"><div id="compactGoalSummary"></div><div id="gcOverall" aria-live="polite"></div><div id="gcSafetyFloor" aria-live="polite"></div>${typeof compactAnnualPlan==="function"?compactAnnualPlan():""}<div id="goalInsights"></div><div class="gc-section-head"><div><h2>Your goals</h2><p>Grouped by purpose and time horizon. Needs/Wants remain funding priorities; the emergency safety floor must be funded before new Wants. Suggestions are preview only.</p></div><button class="btn-primary" onclick="compactSmartAssign()">Suggest assignments</button></div><div id="compactAssignTotal" class="gc-note"></div><div id="compactGoalRows">${clarityGroupedGoalCards()}</div></div>
  <div data-goal-view="monthly" hidden><section class="gc-panel"><div class="gc-section-head"><div><h2>Where each month’s money goes</h2><p>Received savings can be assigned today; early salary stays in its salary month. Future income is estimated.</p></div><label>Show<select id="gcHorizon" onchange="renderClarityMonthly(goalClarityModel)"><option value="12">12 months</option><option value="24">24 months</option><option value="60">Full forecast</option></select></label></div><div id="compactGoalTimeline"></div></section></div>
  <div data-goal-view="settings" hidden><section class="gc-panel"><h2>Funding accounts</h2><p>Only selected savings accounts fund this plan.</p><div class="cg-accounts">${allAccounts.filter(a=>a.type==='Savings').map(a=>`<label><input type="checkbox" value="${escapeHtml(a.name)}" ${goalSavingsAccts.includes(a.name)?'checked':''} onchange="toggleGoalAccount(this)">${escapeHtml(a.name)} <strong>${formatCurrency(savingsBalances[a.name]||0)}</strong></label>`).join('')}</div></section>
  <section class="gc-panel"><h2>Forecast adjustments</h2><p>Expected bonuses and changes to future saving capacity. Pending claims are not automatically included.</p><div id="compactAdjustments"></div></section>
  <details class="gc-panel"><summary>Add a goal</summary><form class="cg-add-form" onsubmit="event.preventDefault();addCompactGoal(this)"><label>Goal name<input name="name" required maxlength="100"></label><label>Target ($)<input name="target" type="number" min="0.01" step="0.01" required></label><label>Start<input name="start" type="date" value="${today}" required></label><label>Deadline<input name="end" type="date" required></label><label>Priority<select name="urgency">${compactPriorityOptions('Medium')}</select></label><label>Group<select name="group">${compactGroupOptions('Wants')}</select></label><button type="submit" class="btn-primary">Add goal</button><p class="cg-form-message" role="status"></p></form></details>
  <section class="gc-panel"><h2>Goal settings</h2>${clarityGroupedSettings()}</section></div>
  <footer class="gc-save"><span id="goalsAutosaveStatus" role="status"></span><div><button id="compactResetPlan" class="btn-secondary" onclick="resetCompactPlan()">Reset preview</button><button id="compactSavePlan" class="btn-primary" onclick="saveCompactPlan()">Save plan</button></div></footer>`;
  renderIncomeBoostsPanel(document.getElementById('compactAdjustments'));
  switchGoalView(goalView);refreshCompactGoalForecast();updateCompactSaveStatus();
}
function renderClarityForecast() {
  const dep=computeDeployableBalance(),cash=clarityCash(dep),model=buildGoalProjectionModel(18,60);goalClarityModel=model;
  const rows=clarityGoalRows(model);
  const floor=emergencyFloorStatus(dep),floorHost=document.getElementById('gcSafetyFloor');
  if(floorHost)floorHost.innerHTML=floor.target>0?`<section class="gc-panel"><h3>Emergency fund safety floor</h3><div class="gc-ledger-row"><span>Received cash assigned toward safety floor</span><b>${formatCurrency(floor.funded)} / ${formatCurrency(floor.target)}</b></div><div class="gc-progress"><span style="width:${Math.min(100,100*floor.funded/floor.target)}%"></span></div><p>${floor.gap>.005?formatCurrency(floor.gap)+' still needed. New Wants funding and spending room are restricted until the floor is funded.':'Safety floor funded. Wants may receive safe surplus.'} ${model.emergencyFloor.readyAt>=0?'Forecast floor reached: '+escapeHtml(model.monthLabel(model.emergencyFloor.readyAt,true))+'.':'Floor not reached within forecast.'} This is part of the emergency fund target, not extra savings. Pending claims and past spending do not count.</p></section>`:'';

  document.getElementById('compactGoalSummary').innerHTML=clarityCashHTML(dep);
  const short=rows.filter(r=>r.gap>=.01),unknown=rows.filter(r=>r.unknown);
  document.getElementById('gcOverall').innerHTML=`<div class="gc-status ${cash.free<-.005||short.length?'attention':''}"><b>${cash.free<-.005?'Your assignments exceed available goal funds':short.length?`${short.length} goal${short.length===1?' needs':'s need'} attention`:unknown.length?'Some deadlines need checking':'Your goals are forecast on track'}</b><span>${cash.free<-.005?`Reduce assignments by ${formatCurrency(-cash.free)}.`:short.length?short.map(r=>`${escapeHtml(r.name)}: ${formatCurrency(r.gap)} projected shortfall`).join(' · '):'Based on your current income estimate, budgets and adjustments. Future money is not guaranteed.'}</span></div>`;
  document.getElementById('compactAssignTotal').textContent=`${formatCurrency(Math.max(0,cash.free))} unassigned after cashflow commitments (cash + pending claims). Needs first · suggested allocations are a preview until you save.`;
  rows.forEach(r=>{
    const goal=goalsData[r.idx];
    const long=window.fintrackJourneyPolicy?.longTerm?.find(t=>t.name===goal.name);
    const cashBacked=Math.max(0,Math.min(r.target,r.state.initialSaved-(r.backing.claims||0)-(r.backing.unbacked||0)));
    const conditional=(r.backing.claims||0)+(r.backing.unbacked||0)+(r.backing.early||0);
    const status=typeof JourneyEngine!=='undefined'?JourneyEngine.milestoneStatus({target:r.target,cashBacked,conditional,risk:r.gap>=.01,unknown:r.unknown,deadline:goal.endDate,status:r.unknown?(goal.endDate?'Beyond forecast':'No deadline'):r.status}):{label:r.status,tone:r.gap>=.01?'red':'neutral'};
    const pill=document.getElementById(`cgPill_${r.idx}`);pill.textContent=cash.free<-.005?'Over-assigned':status.label+(long?' · milestone':'');pill.classList.toggle('warning',cash.free<-.005||status.tone==='red'||status.tone==='warn');
    const ultimateHost=document.getElementById(`gcUltimate_${r.idx}`);
    if(long&&ultimateHost&&typeof JourneyEngine!=='undefined'){
      const a=JourneyEngine.longStatus({target:r.target,cashBacked,conditional,risk:r.gap>=.01,unknown:r.unknown,deadline:goal.endDate,status:r.unknown?(goal.endDate?'Beyond forecast':'No deadline'):r.status},long);
      ultimateHost.innerHTML=`<div class="gc-ultimate-title"><span>Illustrative ultimate target</span><b>${escapeHtml(a.ultimate.label)}</b></div><div class="gc-progress" role="progressbar" aria-label="${escapeHtml(goal.name)} ultimate target progress" aria-valuemin="0" aria-valuemax="100" aria-valuenow="${Math.round(a.progress)}"><span style="width:${a.progress}%"></span></div><p>${formatCurrency(a.saved)} / ${formatCurrency(long.ultimate)} · ${escapeHtml(long.due)}</p><small>${escapeHtml(a.ultimate.detail)}${a.beyond>.005?' '+formatCurrency(a.beyond)+' beyond this milestone.':''}</small>`;
    }
    const due=r.insurance?(r.state.recurringKind==='propertyTax'?'Annual December payments':'Separate premium deadlines'):goal.endDate?`By ${formatDateDisplay(goal.endDate)}`:'No deadline set';
    document.getElementById(`gcNumbers_${r.idx}`).innerHTML=`<div><small>Assigned funds</small><b>${formatCurrency(r.assigned)}</b></div><div><small>${long?'Next milestone':'Target'}${goal.goalBuffer?' incl. buffer':''}</small><b>${formatCurrency(r.target)}</b></div><div><small>Still to cover today</small><b>${formatCurrency(Math.max(0,r.target-r.now))}</b></div>`;
    document.getElementById(`cgBar_${r.idx}`).style.width=Math.min(100,100*r.now/Math.max(1,r.target))+'%';
    document.getElementById(`cgStatus_${r.idx}`).textContent=`${due} · ${r.insurance?(r.state.recurringKind==='propertyTax'?'Next tax payment':'Next premium cycle'): 'Projected by deadline'}: ${formatCurrency(r.projected)}${r.recorded?` · ${formatCurrency(r.recorded)} earlier recorded progress`:''}`;
    const line=(label,n)=>`<div class="gc-ledger-row"><span>${label}</span><b>${formatCurrency(n)}</b></div>`;
    const earlyFunded=compactMoney((model.advanceAllocationData?.[r.idx]||[]).slice(0,r.month+1).reduce((s,n)=>s+n,0));
    let detail=`<h4>Assigned today</h4>${line('Current-month cash',r.backing.cash-r.backing.early)}${Object.entries(r.backing.months).map(([month,amount])=>line('+ Advance assignment · '+escapeHtml(formatMonthKeyLabel(month)),amount)).join('')}${line('+ Expected claims',r.backing.claims)}${r.backing.unbacked>.005?line('+ Unfunded assignment',r.backing.unbacked):''}${line('= Total assigned',r.assigned)}
    <h4>Forecast to target date</h4>${line('Opening progress (excludes advance assignments)',Math.min(r.state.effectiveTarget,r.state.initialSaved))}${line('+ Proposed current-month allocation',r.proposed)}${line('+ Future monthly contributions',r.future)}${line('= Projected funding at deadline',r.projected)}${line('Target',r.target)}
    ${r.backing.early>.005&&!r.insurance?`<p>${formatCurrency(earlyFunded)} of advance assignments is included in future monthly contributions by the target date, after cashflow adjustments. It is not added twice.</p>`:''}<p>Projected progress is capped at the target including its buffer. Expected claims and future income remain conditional.</p>`;

    if(r.insurance){detail+=`<div class="gc-table-wrap"><table><thead><tr><th>Ready by</th><th>${r.state.recurringKind==='propertyTax'?'Tax payment':'Premiums'}</th><th>Projected</th><th>Status</th></tr></thead><tbody>${r.state.insuranceMilestones.map(m=>`<tr><td>${escapeHtml(m.fundBy)}${m.current?'':' · renewal'}</td><td>${formatCurrency(m.amount)}</td><td>${formatCurrency(m.projected)}</td><td>${!m.inRange?'Beyond range':m.gap>=.01?formatCurrency(m.gap)+' short':'On track'}</td></tr>`).join('')}</tbody></table></div><p>${r.state.recurringKind==='propertyTax'?'Future annual tax is estimated at the current bill amount.':'Premium funding is scheduled at least 30 days before payment.'} The target above covers only the next payment cycle. The shared forecast includes payment years ${r.state.recurringForecastYears.join(" and ")}. The window advances after the earlier year is fully paid.</p>`;}
    document.getElementById(`gcBreakdown_${r.idx}`).innerHTML=detail;
    document.getElementById(`cgAssignedMetric_${r.idx}`).textContent=formatCurrency(r.assigned);
    const input=document.getElementById(`gcCash_${r.idx}`);if(document.activeElement!==input)input.value=r.assigned.toFixed(2);
  });
  renderClarityMonthly(model);if(typeof renderGoalInsights==='function')renderGoalInsights(model);updateCompactSaveStatus();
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
updateCompactAllocationSummary=function(){document.getElementById('compactGoalSummary').innerHTML=clarityCashHTML(computeDeployableBalance());updateCompactSaveStatus();};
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
