const assert=require('node:assert/strict'),fs=require('node:fs'),vm=require('node:vm');
class Clock extends Date{constructor(...a){super(...(a.length?a:['2026-12-25T04:00:00Z']));}static now(){return +new Date('2026-12-25T04:00:00Z');}}
const c=vm.createContext({console,Date:Clock,Intl,setTimeout,clearTimeout,localStorage:{getItem:()=>null,setItem(){}},document:{addEventListener(){},getElementById:()=>null,querySelectorAll:()=>[]},CONFIG:{sheetName:'Transactions'}});
c.window=c;c.addEventListener=()=>{};
for(const f of ['cash-rules.js','business.js','insurance-engine.js','goals.js','goals-compact.js','goals-clarity.js','goals-insights.js'])vm.runInContext(fs.readFileSync(f,'utf8'),c);
const run=s=>vm.runInContext(s,c);
run(`allAccounts=[];allTxForGoals=[];goalSavingsAccts=[];budgetSummary={billsRows:[],monthlyRows:[]};goalsInsuranceState=null;ccOwed=0;incomeBoosts=[];historicalStats.avgMonthlyIncome=300;
var cash=600, monthly=300;
computeDeployableBalance=()=>({deployable:cash,claimReceivableForGoals:0,currentCashShortfall:0,futureSalaryGoalBuckets:[]});
getPlannedSavingsForMonth=()=>monthly;getNextMonthPlannedSavings=()=>monthly;
var need=(name,target,extra={})=>({name,group:'Needs',target,manualSaved:0,urgency:'Medium',endDate:'2028-01-31',...extra});
var want=(name,target,extra={})=>({name,group:'Wants',target,manualSaved:0,urgency:'Critical',priority:1,endDate:'2027-01-31',monthlyAlloc:10000,...extra});
var model;
goalsData=[want('Example device',1200),need('Essential reserve',16000,{goalBuffer:10}),need('Example bill',400,{endDate:'2027-01-31'})];model=buildGoalProjectionModel(18,24);`);
assert.equal(c.model.allocationData[0].reduce((s,n)=>s+n,0),0,'Forced/early Want may not take shared funding while any Need remains incomplete');
assert.ok(c.model.progressDollars[1][13]<17600);assert.equal(c.model.progressDollars[2][1],400,'Near-term Need funded within its deadline');
assert.equal(run('getPrioritizedGoalIndexes().at(-1)'),0);
assert.equal(run('getCompactFundingOrder().at(-1)'),0);
// The actual preview button reallocates from an old saved Want, without calling save.
run(`goalsData[0].manualSaved=600;renderClarityPage=()=>{};updateCompactSaveStatus=()=>{};persistGoalsToExcel=()=>{throw Error('Unexpected save');};compactSmartAssign();`);
assert.equal(run('goalsData[0].manualSaved'),0);assert.equal(run('goalsData[1].manualSaved+goalsData[2].manualSaved'),600);
run(`cash=1000;monthly=100;goalsData=[want('Example device',300),need('Essential reserve',500,{goalBuffer:20}),need('Example future need',300,{startDate:'2027-05-01',endDate:'2027-12-31'})];model=buildGoalProjectionModel(18,24);`);
assert.equal(c.model.progressDollars[1][13],600);assert.equal(c.model.progressDollars[2][12],300);
assert.equal(c.model.allocationData[0][0],300,'Safe future coverage allows Want today');
assert.equal(c.model.goalState[0].completedAt,0);assert.equal(c.model.needsOnTrack,true);
run('compactSmartAssign();model=buildGoalProjectionModel(18,60);');
assert.equal(run('goalsData[0].manualSaved'),300,'Suggestion also uses deadline-safe surplus');
assert.equal(run('goalsData.reduce((s,g)=>s+g.manualSaved,0)'),1000);
assert.ok(c.model.needsOnTrack);
// A directed Want boost must not bypass Needs; it appears in the source ledger.
run(`cash=0;monthly=0;goalsData=[want('Example device',500),need('Essential reserve',1000)];incomeBoosts=[{label:'Extra income',kind:'boost',amount:350,frequency:'once',fromMonth:'2027-01',toGoal:'Example device'}];model=buildGoalProjectionModel(18,24);`);
assert.equal(c.model.allocationData[0][1],0);assert.equal(c.model.allocationCashflowData[1][1],350);assert.match(c.model.monthLedger[1].adjustmentRows[0].destination,/Needs first/);
run(`cash=1000;monthly=0;incomeBoosts=[];goalsData=[want('Example device',400),need('Example annual tax',300,{propertyTaxAnnual:true,endDate:'2027-03-31'})];model=buildGoalProjectionModel(18,36);`);
const checkpoints=c.model.goalState[1].insuranceMilestones;
assert.equal(checkpoints.length,2);assert.ok(checkpoints.every(m=>m.gap<.005));assert.equal(c.model.allocationData[0][0],400);assert.equal(c.model.monthLedger[0].reservedForFutureNeeds,300);
assert.equal(c.model.goalState[0].completedAt,0);assert.equal(c.model.goalState[1].recurringForecastUntil,'2028-12-31');
for(const l of c.model.monthLedger)assert.ok(Math.abs(l.available-l.allocated-l.unallocated)<1e-7,'Pool conservation with reserved Needs');
// Explicit group is authoritative; legacy classification and opening cash backing obey group.
run(`goalsData=[want('Emergency holiday',100,{manualSaved:100}),need('Required bill',200,{manualSaved:200})];cash=200;model=buildGoalProjectionModel(18,24);var funding=goalAssignmentFunding();`);
assert.equal(c.funding[1].cash,200);assert.equal(c.funding[0].unbacked,100);assert.equal(run("goalFundingGroup({name:'Emergency fund'})"),'Needs');
assert.equal(run("goalFundingGroup({name:'Emergency holiday',group:'Wants'})"),'Wants');
assert.equal(run('goalsData[0].manualSaved'),100,'Forecast must not modify saved assignments');
// Positive estimates can demonstrate deadline feasibility, but cannot become saved cash.
run(`cash=100;monthly=0;goalsData=[want('Example device',300),need('Essential reserve',500,{goalBuffer:20})];incomeBoosts=[{label:'Future income',kind:'boost',amount:800,frequency:'once',fromMonth:'2027-01',toGoal:'any'}];model=buildGoalProjectionModel(18,60);compactSmartAssign();`);
assert.equal(run('goalsData.reduce((s,g)=>s+g.manualSaved,0)'),100);
assert.equal(run('goalsData[0].manualSaved'),100,'Future forecast cash may protect Needs but never increase current assignments');
assert.equal(run('buildGoalProjectionModel(18,60).needsOnTrack'),true);
// Randomized fictional scenarios: every relaxed plan must preserve buffered checkpoints,
// each month and each source must reconcile, and no forecast income becomes an assignment.
let seed=78;const rand=n=>(seed=(Math.imul(seed,1664525)+1013904223)>>>0)%n;
for(let k=0;k<160;k++){
  run(`cash=${rand(2000)};monthly=${rand(500)};incomeBoosts=[];goalsData=[want('Device',${rand(900)+1}),want('Holiday',${rand(900)+1},{endDate:'2027-07-31'}),need('Reserve',${rand(3000)+1},{goalBuffer:10}),need('Bill',${rand(600)+1},{endDate:'2027-02-28'}),need('Annual tax',${rand(400)+1},{propertyTaxAnnual:true,endDate:'2027-04-30'})];model=buildGoalProjectionModel(18,60);`);
  const m=c.model;
  for(let i=0;i<m.MONTHS;i++){
    const l=m.monthLedger[i],near=(a,b)=>assert.ok(Math.abs(a-b)<1e-6,`${k}/${i}: ${a} != ${b}`);
    near(l.available,l.allocated+l.unallocated);
    near(l.available,l.base+l.surplusIn+l.adjustment-l.carryIn-l.budgetDeficit+l.carryOut);
    near(l.allocated,m.allocationData.reduce((s,a)=>s+a[i],0));
    near(l.unallocated,m.unallocatedBaseData[i]+m.unallocatedCashflowData[i]);
    for(let j=0;j<m.goalState.length;j++){near(m.allocationData[j][i],m.allocationBaseData[j][i]+m.allocationCashflowData[j][i]);assert.ok(m.allocationData[j][i]>=-1e-6);}
  }
  if(m.needsOnTrack)for(let j=0;j<m.goalState.length;j++){
    const g=m.goalState[j];if(g.group!=='Needs')continue;
    if(g.insuranceMilestones)assert.ok(g.insuranceMilestones.every(x=>x.gap<.005));
    else assert.ok(m.progressDollars[j][g.deadlineMo]>=g.effectiveTarget-.005);
  }
  run('compactSmartAssign();');assert.ok(run('goalsData.reduce((s,g)=>s+g.manualSaved,0)<=cash+.005'));
  if(m.needsOnTrack)assert.equal(run('buildGoalProjectionModel(18,60).needsOnTrack'),true);
}
console.log('Needs-first: forced Wants, earlier Wants deadlines, buffered and future Needs, suggestion preview, directed additions, independent annual stages, cash conservation and cash backing passed.');
