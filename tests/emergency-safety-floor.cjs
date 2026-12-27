const assert=require('node:assert/strict'),fs=require('node:fs'),vm=require('node:vm');
class Clock extends Date{constructor(...a){super(...(a.length?a:['2026-12-27T04:00:00Z']));}static now(){return +new Date('2026-12-27T04:00:00Z');}}
const c=vm.createContext({console,Date:Clock,Intl,setTimeout,clearTimeout,localStorage:{getItem:()=>null,setItem(){}},document:{addEventListener(){},getElementById:()=>null,querySelectorAll:()=>[]},CONFIG:{sheetName:'Transactions'}});
c.window=c;c.addEventListener=()=>{};
for(const f of ['cash-rules.js','business.js','insurance-engine.js','goals.js','goals-compact.js','goals-clarity.js','goals-insights.js'])vm.runInContext(fs.readFileSync(f,'utf8'),c);
const run=s=>vm.runInContext(s,c);
run(`allAccounts=[];allTxForGoals=[];goalSavingsAccts=[];budgetSummary={billsRows:[],monthlyRows:[]};goalsInsuranceState=null;ccOwed=0;incomeBoosts=[];historicalStats.avgMonthlyIncome=2000;
var cash=4000,claims=3000,monthly=2000,early=0,holds=[];
computeDeployableBalance=()=>({rawSavings:cash+early,deployable:cash+early,currentMonthCash:cash,claimReceivableForGoals:claims,currentCashShortfall:0,futureSalaryHold:0,futureSalaryHoldDetails:holds,futureSalaryGoalBuckets:early?[{monthKey:'2027-01',goalBucket:early}]:[],unpaidGoalBills:0,remainingMonthlyExpenseBudget:0});
getPlannedSavingsForMonth=()=>monthly;getNextMonthPlannedSavings=()=>monthly;
var g=(name,target,endDate,group,extra={})=>({name,target,endDate,group,manualSaved:0,urgency:'Medium',...extra});
var prevent=()=>{goalsData=[g('Device',1000,'2027-04-01','Wants'),g('Emergency Fund',15000,'2028-12-01','Needs',{safetyFloor:10000}),g('Upcoming bill',1000,'2027-01-01','Needs')];};
renderClarityPage=()=>{};updateCompactSaveStatus=()=>{};persistGoalsToExcel=()=>{throw Error('Unexpected save');};
prevent();var model=buildGoalProjectionModel(18,60);`);
assert.equal(c.model.allocationData[0][0],0);
assert.equal(c.model.allocationData[2][0],1000);
assert.equal(c.model.emergencyFloor.progress[0],3000,'Claims do not fill the floor');
assert.ok(c.model.emergencyFloor.readyAt>0);
for(let m=0;m<c.model.emergencyFloor.readyAt;m++)assert.equal(c.model.allocationData[0][m],0);
assert.ok(c.model.allocationData[0].some(n=>n>0),'Wants resume when floor is funded');
assert.equal(run('goalSpendingRoom()'),0);
run('compactSmartAssign();');
assert.equal(run('goalsData[0].manualSaved'),0);
assert.equal(run('emergencyFloorStatus().funded'),3000);
assert.equal(run('goalSpendingRoom()'),0);
// Existing assignments preserved; a fully received floor permits spending surplus.
run(`cash=14000;claims=0;prevent();goalsData[1].manualSaved=10000;goalsData[2].manualSaved=1000;model=buildGoalProjectionModel(18,60);`);
assert.equal(run('emergencyFloorStatus().funded'),10000);
assert.ok(run('goalSpendingRoom()')>0);
assert.ok(run('goalSpendingRoom()')<=4000.01);
assert.equal(run('goalSpendScenario(5000).ok'),false);
assert.equal(run('goalsData[1].manualSaved'),10000);
// Received advance salary qualifies for actual backing but remains in January.
run(`cash=8000;early=3500;holds=[{monthKey:'2027-01',futureSalary:3500,budgetReserve:0}];claims=0;prevent();goalsData[1].manualSaved=10000;goalsData[2].manualSaved=1000;model=buildGoalProjectionModel(18,60);`);
assert.equal(run('emergencyFloorStatus().funded'),10000);
assert.ok(c.model.emergencyFloor.progress[0]<10000);assert.equal(c.model.emergencyFloor.progress[1],10000);
assert.ok(c.model.monthLedger[1].advanceAssigned>0);
assert.equal(c.model.allocationData[0][0],0);
// Reserved cashflow reduces actual floor coverage, and cannot be assigned twice.
run(`incomeBoosts=[{label:'cost',kind:'reduce',frequency:'once',amount:1000,fromMonth:'2027-01',toGoal:'any'}];model=buildGoalProjectionModel(18,60);`);
assert.ok(run('emergencyFloorStatus().funded')<=9500.01);assert.equal(run('goalSpendingRoom()'),0);
for(const l of c.model.monthLedger)assert.ok(Math.abs(l.available-l.allocated-l.unallocated)<1e-6);
// Explicit opt-out restores normal deadline-aware allocation and target is unchanged.
run(`early=0;holds=[];cash=4000;claims=0;incomeBoosts=[];prevent();goalsData[1].safetyFloor=0;model=buildGoalProjectionModel(18,60);`);
assert.equal(c.model.emergencyFloor.target,0);assert.equal(c.model.goalState[1].baseTarget,15000);
assert.equal(run('readEmergencyFloorCell("")'),10000);
assert.equal(run('readEmergencyFloorCell(JSON.stringify({kind:"emergency-safety-floor",amount:0}))'),0);
assert.equal(run('emergencyFloorValue({target:5000,safetyFloor:10000})'),5000);
console.log('Emergency safety floor: immediate Needs, claims exclusion, future forecast timing, suggestions, spending room, early received salary, scheduled costs, opt-out and target preservation passed.');
