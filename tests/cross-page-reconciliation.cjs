const assert=require('node:assert/strict'),fs=require('node:fs'),vm=require('node:vm');
class Clock extends Date{constructor(...a){super(...(a.length?a:['2026-12-21T04:00:00Z']));}}
function context(files){
  const c=vm.createContext({console,Date:Clock,Intl,setTimeout,clearTimeout,localStorage:{getItem:()=>null,setItem(){}},document:{addEventListener(){},getElementById:()=>null,querySelectorAll:()=>[]},CONFIG:{sheetName:'Transactions'}});
  c.window=c;c.addEventListener=()=>{};for(const f of files)vm.runInContext(fs.readFileSync(f,'utf8'),c);return c;
}
const common=['cash-rules.js','business.js'],b=context([...common,'budget.js']),g=context([...common,'insurance-engine.js','goals.js','goals-compact.js','goals-clarity.js']);
const accounts=[{name:'Bank',type:'Savings'},{name:'Restricted',type:'Savings'},{name:'Card',type:'Credit Card'},{name:'Overdraft',type:'Savings'}];
const bills=[{type:'Bills',category:'Rent',allocated:794.09,fundingAccount:'Bank'},{type:'Bills',category:'School',allocated:765.1,fundingAccount:'Restricted'},{type:'Bills',category:'Expired',allocated:400,endDate:'2026-11-30'}];
const monthly=[{type:'Monthly Expenses',category:'Food',allocated:777.44,monthOverrides:{'2027-01':3816.01}}];
const rows=[{Date:'2026-12-01',Transaction:'Opening Balance',Account:'Bank',Amount:11437.38},{Date:'2026-12-01',Transaction:'Opening Balance',Account:'Overdraft',Amount:-100},{Date:'2026-12-01',Transaction:'Opening Balance',Account:'Card',Amount:2154.18},{Date:'2027-01-01',Transaction:'January Salary',Account:'Bank',Amount:6157,'Main Category':'Income','Sub Category':'Salary'},{Date:'2026-11-01',Transaction:'Claim',Amount:1677.72,'Claim Status':'Pending','Claimable':'Yes','Claim Amount':1677.72}];
for(const c of [b,g])Object.assign(c,{accounts,bills,monthly,rows});
const br=vm.runInContext('budgetAccountTypes=accounts;budgetTransactions=rows;billsBudget=bills;monthlyBudget=monthly;extraAllowanceAccounts=CashRules.fundingAccounts("bank|Overdraft",accounts);getExtraAllowanceFundingPosition()',b);
const gr=vm.runInContext('allAccounts=accounts;allTxForGoals=rows;budgetSummary={billsRows:bills,monthlyRows:monthly};goalSavingsAccts=CashRules.fundingAccounts("bank|Overdraft",accounts);savingsBalances=computeAccountBalances(rows);ccOwed=computeCCOwed(rows);computeDeployableBalance()',g);
for(const [actual,expected] of [[br.cashLeft,7611.67],[gr.deployable,7611.67],[br.claimsComingBack,1677.72],[gr.claimReceivableForGoals,1677.72],[br.nextMonthBudgetBlock,4610.1],[gr.futureSalaryHold,4610.1],[br.futureSalarySavings,1546.9],[gr.futureSalaryGoalBucketTotal,1546.9]])assert.equal(actual,expected);
vm.runInContext('goalsData=[{name:"Emergency Fund",target:20000,manualSaved:9521.59,endDate:"2028-12-31"}];historicalStats.avgMonthlyIncome=6157;incomeBoosts=[{label:"Parents",kind:"reduce",amount:500,frequency:"once",fromMonth:"2027-01",toGoal:"any"}];this.model=buildGoalProjectionModel(18,36)',g);
assert.ok(Math.abs(g.model.monthLedger[0].carryOut-232.2)<1e-7);
assert.ok(Math.abs(g.model.monthLedger[1].available-814.7)<1e-7);
const edge=vm.runInContext(`CashRules.futureSalaryHold([
{Date:'2027-01-01',Account:'Bank',Amount:300,'Main Category':'Income','Sub Category':'Salary'},
{Date:'2027-12-01',Account:'Bank',Amount:500,'Main Category':'Income','Sub Category':'Salary'},
{Date:'2027-02-01',Account:'Bank',Amount:1000,'Main Category':'Income','Sub Category':'Bonus',Transaction:'Salary bonus'},
{Date:'2027-03-01',Account:'Restricted',Amount:1000,'Main Category':'Income','Sub Category':'Salary'}],
['Bank'],parseBudgetDate,CashRules.isSalary,d=>d.getMonth()===0?600:0)`,b);
assert.equal(edge.total,300);assert.equal(edge.futureSalary,800);assert.equal(edge.details.length,2);
assert.equal(vm.runInContext('CashRules.cashPosition(1000,0,0,0,{total:300,details:[{futureSalary:300,reserve:300},{futureSalary:500,reserve:0}]}).cash',b),200);
console.log('Budget and Goals reconcile signed balances, selected accounts, expired budgets, early salary, zero-reserve future months, claims, and opening assignment shortfall.');
