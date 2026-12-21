const assert=require('node:assert/strict'),fs=require('node:fs'),vm=require('node:vm');
class Clock extends Date{constructor(...args){super(...(args.length?args:['2026-10-15T04:00:00Z']));}}
function context(files){const c=vm.createContext({console,Date:Clock,Intl,setTimeout,clearTimeout,localStorage:{getItem:()=>null,setItem(){}},document:{addEventListener(){},getElementById:()=>null,querySelectorAll:()=>[]},CONFIG:{sheetName:'Transactions'}});c.window=c;c.addEventListener=()=>{};for(const f of files)vm.runInContext(fs.readFileSync(f,'utf8'),c);return c;}
const c=context(['cash-rules.js','business.js','insurance-engine.js','goals.js','goals-compact.js','goals-clarity.js','goals-insights.js']);
const b=context(['cash-rules.js','business.js','budget.js']);
const run=s=>vm.runInContext(s,c);
const near=(a,b,msg)=>assert.ok(Math.abs(a-b)<1e-6,msg||`${a} != ${b}`);
run(`allAccounts=[{name:'Bank',type:'Savings'},{name:'Restricted',type:'Savings'},{name:'Card',type:'Credit Card'}];
goalSavingsAccts=['Bank'];ccOwed=0;budgetSummary={billsRows:[{category:'Rent',allocated:700}],monthlyRows:[{category:'Food',allocated:300}]};
goalsInsuranceState=null;goalsData=[{name:'Goal A',target:30000,manualSaved:0,endDate:'2028-12-31'}];incomeBoosts=[];
historicalStats.avgMonthlyIncome=1700;
allTxForGoals=[{Date:'2026-11-01',Account:'Bank',Amount:600,'Main Category':'Income','Sub Category':'Salary'},{Date:'2026-11-02',Account:'Bank',Amount:150,'Main Category':'Bills','Sub Category':'Rent'},{Date:'2026-11-03',Account:'Bank',Amount:50,'Main Category':'Monthly Expenses','Sub Category':'Food'},{Date:'2026-11-04',Account:'Bank',Amount:50,'Main Category':'Monthly Expenses','Sub Category':'Unbudgeted'}];
savingsBalances=computeAccountBalances(allTxForGoals);this.dep=computeDeployableBalance();this.model=buildGoalProjectionModel(18,36);`);
assert.equal(c.dep.futureSalaryHold,600);
assert.equal(c.model.monthLedger[1].budget,750,'Prebooked future expenses reduce the remaining reserve exactly once');
assert.equal(c.model.monthLedger[1].budgetDeficit,150,'Partial early salary shortfall included');
assert.equal(c.model.monthLedger[1].available,0);
assert.equal(c.model.monthLedger[2].available,0);assert.equal(c.model.monthLedger[2].carryOut,700,'Current balance deficit and early salary shortage both reduce future allocation');assert.equal(c.model.monthLedger[4].available,700);
b.rows=run('allTxForGoals');b.accounts=run('allAccounts');
const bp=vm.runInContext(`budgetAccountTypes=accounts;budgetTransactions=rows;billsBudget=[{type:'Bills',category:'Rent',allocated:700}];monthlyBudget=[{type:'Monthly Expenses',category:'Food',allocated:300}];extraAllowanceAccounts=['Bank'];getExtraAllowanceFundingPosition()`,b);
assert.equal(bp.cashLeft,c.dep.deployable);assert.equal(bp.nextMonthBudgetBlock,c.dep.futureSalaryHold);
run(`allTxForGoals=[{Date:'2026-09-15',Account:'Bank',Amount:1700,'Main Category':'Income','Sub Category':'Salary'},{Date:'2026-09-15',Account:'Restricted',Amount:7000,'Main Category':'Income','Sub Category':'Salary'},{Date:'2026-09-15',Account:'Bank',Amount:900,'Main Category':'Income','Sub Category':'Salary','Expense For':'Side business'},{Date:'2026-09-15',Account:'Bank',Amount:500,'Main Category':'Income','Sub Category':'Bonus'}];
this.stats=computeHistoricalStats(allTxForGoals);`);
assert.equal(c.stats.avgMonthlyIncome,1700,'Restricted or business salary cannot inflate the available-income estimate');
run(`allTxForGoals=[];savingsBalances={Bank:1500};budgetSummary={billsRows:[],monthlyRows:[]};goalsData=[{name:'Goal A',target:100,manualSaved:0,endDate:'2026-10-31'}];historicalStats.avgMonthlyIncome=100;
incomeBoosts=[{label:'Future cost',kind:'reduce',amount:300,frequency:'once',fromMonth:'2026-11',toGoal:'any'}];model=buildGoalProjectionModel(18,36);`);
assert.equal(c.model.monthLedger[0].unallocated,1400);
assert.equal(c.model.monthLedger[1].surplusIn,1400);
assert.equal(c.model.monthLedger[1].unallocated,1200);
assert.equal(c.model.monthLedger[1].carryOut,0,'Previous surplus absorbs later cost');
assert.equal(c.model.monthLedger[1].base,100,'Surplus is not labelled new income');
const dup=vm.runInContext(`budgetTransactions=[{Date:'2026-10-02',Amount:150,'Main Category':'Bills','Sub Category':'Rent'}];computeBudgetSectionRows([{type:'Bills',category:'Rent',allocated:100},{type:'Bills',category:'rent',allocated:100}],'Bills')`,b);
assert.equal(dup.reduce((s,r)=>s+r.spent,0),150);
assert.equal(dup.reduce((s,r)=>s+r.balance,0),50);
// Deterministic randomized tests, fictional amounts only. A monthly ledger must
// conserve money globally as well as within every month and every goal.
let seed=123456;const rnd=n=>{seed=(Math.imul(seed,1664525)+1013904223)>>>0;return seed%n;};
for(let i=0;i<300;i++){
  c.fixture={cash:rnd(5000),salary:rnd(2500),budget:rnd(2000),assigned:rnd(1500),boost:rnd(1000),reduce:rnd(1000),target:rnd(8000)+10};
  run(`allTxForGoals=[];savingsBalances={Bank:fixture.cash};ccOwed=0;goalsInsuranceState=null;budgetSummary={billsRows:[],monthlyRows:[{category:'Expenses',allocated:fixture.budget}]};historicalStats.avgMonthlyIncome=fixture.salary;
  goalsData=[{name:'Goal A',target:fixture.target,manualSaved:fixture.assigned,endDate:'2027-08-31'},{name:'Goal B',target:1500,manualSaved:0,startDate:'2027-03-01',endDate:'2027-12-31'}];
  incomeBoosts=[{label:'Extra',kind:'boost',amount:fixture.boost,frequency:'once',fromMonth:'2026-12',toGoal:'Goal B'},{label:'Cost',kind:'reduce',amount:fixture.reduce,frequency:'monthly',fromMonth:'2026-11',toMonth:'2027-01',toGoal:'any'}];
  model=buildGoalProjectionModel(18,24);`);
  const m=c.model;let previousSurplus=0,previousDeficit=m.monthLedger[0].carryIn;
  for(let j=0;j<m.MONTHS;j++){
    const l=m.monthLedger[j];near(l.surplusIn,previousSurplus);near(l.carryIn,previousDeficit);
    near(l.available,l.base+l.surplusIn+l.adjustment-l.budgetDeficit-l.carryIn+l.carryOut,'Source conservation');
    near(l.available,l.allocated+l.unallocated,'Destination conservation');
    near(l.allocated,m.allocationData.reduce((s,a)=>s+a[j],0));
    assert.ok(l.unallocated>=0&&l.carryOut>=0&&!(l.unallocated>1e-6&&l.carryOut>1e-6));
    for(let gi=0;gi<m.goalState.length;gi++)assert.ok(m.progressDollars[gi][j]<=m.goalState[gi].effectiveTarget+1e-6);
    previousSurplus=l.unallocated;previousDeficit=l.carryOut;
  }
}
console.log('Forecast robustness: early salary shortfall, prebooked bills/expenses, scoped income, surplus rollover, duplicate budget categories and 300 randomized ledgers passed.');
