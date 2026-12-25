const assert=require('node:assert/strict'),fs=require('node:fs'),vm=require('node:vm');
class Clock extends Date{constructor(...a){super(...(a.length?a:['2026-12-21T04:00:00Z']));}}
function context(files){
  const c=vm.createContext({console,Date:Clock,Intl,setTimeout,clearTimeout,localStorage:{getItem:()=>null,setItem(){}},document:{addEventListener(){},getElementById:()=>null,querySelectorAll:()=>[]},CONFIG:{sheetName:'Transactions'}});
  c.window=c;c.addEventListener=()=>{};for(const f of files)vm.runInContext(fs.readFileSync(f,'utf8'),c);return c;
}
const common=['cash-rules.js','business.js'],b=context([...common,'budget.js']),g=context([...common,'insurance-engine.js','goals.js','goals-compact.js','goals-clarity.js']);
const accounts=[{name:'Bank',type:'Savings'},{name:'Restricted',type:'Savings'},{name:'Card',type:'Credit Card'},{name:'Overdraft',type:'Savings'}];
const bills=[{type:'Bills',category:'Rent',allocated:600,fundingAccount:'Bank'},{type:'Bills',category:'School',allocated:250,fundingAccount:'Restricted'},{type:'Bills',category:'Expired',allocated:400,endDate:'2026-11-30'}];
const monthly=[{type:'Monthly Expenses',category:'Food',allocated:400,monthOverrides:{'2027-01':3000}}];
const rows=[{Date:'2026-12-01',Transaction:'Opening Balance',Account:'Bank',Amount:8000},{Date:'2026-12-01',Transaction:'Opening Balance',Account:'Overdraft',Amount:-100},{Date:'2026-12-01',Transaction:'Opening Balance',Account:'Card',Amount:1800},{Date:'2027-01-01',Transaction:'January Salary',Account:'Bank',Amount:5000,'Main Category':'Income','Sub Category':'Salary'},{Date:'2026-11-01',Transaction:'Claim',Amount:900,'Claim Status':'Pending','Claimable':'Yes','Claim Amount':900}];
for(const c of [b,g])Object.assign(c,{accounts,bills,monthly,rows});
const br=vm.runInContext('budgetAccountTypes=accounts;budgetTransactions=rows;billsBudget=bills;monthlyBudget=monthly;extraAllowanceAccounts=CashRules.fundingAccounts("bank|Overdraft",accounts);getExtraAllowanceFundingPosition()',b);
const gr=vm.runInContext('allAccounts=accounts;allTxForGoals=rows;budgetSummary={billsRows:bills,monthlyRows:monthly};goalSavingsAccts=CashRules.fundingAccounts("bank|Overdraft",accounts);savingsBalances=computeAccountBalances(rows);ccOwed=computeCCOwed(rows);computeDeployableBalance()',g);
for(const [actual,expected] of [[br.cashLeft,6500],[gr.deployable,6500],[br.currentMonthCash,5100],[gr.currentMonthCash,5100],[br.claimsComingBack,900],[gr.claimReceivableForGoals,900],[br.nextMonthBudgetBlock,3600],[gr.futureSalaryHold,3600],[br.futureSalarySavings,1400],[gr.futureSalaryGoalBucketTotal,1400]])assert.equal(actual,expected);
vm.runInContext('goalsData=[{name:"Emergency Fund",target:20000,manualSaved:6300,endDate:"2028-12-31"}];historicalStats.avgMonthlyIncome=5000;incomeBoosts=[{label:"Parents",kind:"reduce",amount:500,frequency:"once",fromMonth:"2027-01",toGoal:"any"}];this.model=buildGoalProjectionModel(18,36)',g);
assert.ok(Math.abs(g.model.monthLedger[0].carryOut-0)<1e-7);
assert.ok(Math.abs(g.model.monthLedger[1].available-900)<1e-7);
const edge=vm.runInContext(`CashRules.futureSalaryHold([
{Date:'2027-01-01',Account:'Bank',Amount:300,'Main Category':'Income','Sub Category':'Salary'},
{Date:'2027-12-01',Account:'Bank',Amount:500,'Main Category':'Income','Sub Category':'Salary'},
{Date:'2027-02-01',Account:'Bank',Amount:1000,'Main Category':'Income','Sub Category':'Bonus',Transaction:'Salary bonus'},
{Date:'2027-03-01',Account:'Restricted',Amount:1000,'Main Category':'Income','Sub Category':'Salary'}],
['Bank'],parseBudgetDate,CashRules.isSalary,d=>d.getMonth()===0?600:0)`,b);
assert.equal(edge.total,300);assert.equal(edge.futureSalary,800);assert.equal(edge.details.length,2);
assert.equal(vm.runInContext('CashRules.cashPosition(1000,0,0,0,{total:300,details:[{futureSalary:300,reserve:300},{futureSalary:500,reserve:0}]}).cash',b),200);
console.log('Budget and Goals reconcile signed balances, selected accounts, expired budgets, early salary, zero-reserve future months, claims, and opening assignment shortfall.');

// Identical fictional scheduled reduction across all pages. Budget reads the
// persisted adjustment metadata; Goals previews its current local plan.
const reserveBudget=vm.runInContext(`budgetCashflowAdjustments=CashRules.adjustmentRows(JSON.stringify([{label:"Example commitment",kind:"reduce",amount:320,frequency:"monthly",fromMonth:"2027-01"},{label:"Estimated bonus",kind:"boost",amount:900,fromMonth:"2027-01"}]));getExtraAllowanceFundingPosition()`,b);
const reserveGoals=vm.runInContext(`incomeBoosts=[{label:"Example commitment",kind:"reduce",amount:320,frequency:"monthly",fromMonth:"2027-01"},{label:"Estimated bonus",kind:"boost",amount:900,fromMonth:"2027-01",toGoal:"any"}];goalsData[0].manualSaved=7080;goalFundingReconciliation()`,g);
assert.equal(reserveBudget.cashflow.total,320);
assert.equal(reserveGoals.protection.total,320);
assert.equal(reserveBudget.assignableGoalFunds,7080);
assert.equal(reserveGoals.assignable,7080);
assert.equal(reserveGoals.free,0);
assert.equal(reserveGoals.gross,7400);
assert.equal(vm.runInContext('goalsData[0].manualSaved',g),7080);
const reconciliationHTML=vm.runInContext('clarityCashHTML(computeDeployableBalance())',g);
assert.match(reconciliationHTML,/Example commitment \(reserved\)/);
assert.match(reconciliationHTML,/Genuinely unassigned funds/);
const limited=vm.runInContext(`CashRules.cashflowProtection(50,25,[{monthKey:"2027-01",goalBucket:100},{monthKey:"2027-12",goalBucket:200}],[{type:"expense",amount:-80,frequency:"once",fromMonth:"December 2026"},{kind:"reduce",amount:150,recurrence:"annually",fromMonth:"January 2027"},{kind:"boost",amount:500,fromMonth:"2027-01"},{kind:"reduce",amount:20,frequency:"monthly",fromMonth:"2027-02",toMonth:"2027-03"}])`,b);
assert.equal(limited.total,175);
assert.equal(limited.cashReserved,150);
assert.equal(limited.unfunded,55);
assert.equal(limited.planning,200);
console.log('Cashflow reconciliation: same reserve on Budget and Goals, ignores increases and unreceived months, handles conditional claims, shortages, yearly and legacy cadence.');
