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
assert.equal(c.model.progressDollars[1][0],600);assert.equal(c.model.progressDollars[2][0],300);assert.equal(c.model.allocationData[0][0],100,'Only surplus after all buffered Needs goes to Wants');
assert.equal(c.model.goalState[0].completedAt,2);
// A directed Want boost must not bypass Needs; it appears in the source ledger.
run(`cash=0;monthly=0;goalsData=[want('Example device',500),need('Essential reserve',1000)];incomeBoosts=[{label:'Extra income',kind:'boost',amount:350,frequency:'once',fromMonth:'2027-01',toGoal:'Example device'}];model=buildGoalProjectionModel(18,24);`);
assert.equal(c.model.allocationData[0][1],0);assert.equal(c.model.allocationCashflowData[1][1],350);assert.match(c.model.monthLedger[1].adjustmentRows[0].destination,/Needs first/);
run(`cash=1000;monthly=0;incomeBoosts=[];goalsData=[want('Example device',400),need('Example annual tax',300,{propertyTaxAnnual:true,endDate:'2027-03-31'})];model=buildGoalProjectionModel(18,36);`);
const checkpoints=c.model.goalState[1].insuranceMilestones;
assert.equal(checkpoints.length,2);assert.ok(checkpoints.every(m=>m.gap<.005));assert.equal(c.model.allocationData[0][0],0);assert.equal(c.model.monthLedger[0].reservedForFutureNeeds,700);
assert.equal(c.model.goalState[0].completedAt,4);assert.equal(c.model.goalState[1].recurringForecastUntil,'2028-12-31');
for(const l of c.model.monthLedger)assert.ok(Math.abs(l.available-l.allocated-l.unallocated)<1e-7,'Pool conservation with reserved Needs');
// Explicit group is authoritative; legacy classification and opening cash backing obey group.
run(`goalsData=[want('Emergency holiday',100,{manualSaved:100}),need('Required bill',200,{manualSaved:200})];cash=200;model=buildGoalProjectionModel(18,24);var funding=goalAssignmentFunding();`);
assert.equal(c.funding[1].cash,200);assert.equal(c.funding[0].unbacked,100);assert.equal(run("goalFundingGroup({name:'Emergency fund'})"),'Needs');
assert.equal(run("goalFundingGroup({name:'Emergency holiday',group:'Wants'})"),'Wants');
assert.equal(run('goalsData[0].manualSaved'),100,'Forecast must not modify saved assignments');
console.log('Needs-first: forced Wants, earlier Wants deadlines, buffered and future Needs, suggestion preview, directed additions, independent annual stages, cash conservation and cash backing passed.');
