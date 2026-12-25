const assert=require('node:assert/strict'),fs=require('node:fs'),vm=require('node:vm');
class Clock extends Date{constructor(...args){super(...(args.length?args:['2026-09-15T04:00:00Z']));}}
function ctx(files){const elements=new Map();const element=id=>{if(!elements.has(id))elements.set(id,{value:'',textContent:'',innerHTML:'',dataset:{},classList:{toggle(){}},addEventListener(){}});return elements.get(id);};const c=vm.createContext({console,Date:Clock,Intl,setTimeout,clearTimeout,localStorage:{getItem:()=>null,setItem(){}},document:{addEventListener(){},getElementById:element,querySelectorAll:()=>[]},CONFIG:{sheetName:'Transactions'}});c.window=c;c.addEventListener=()=>{};for(const f of files)vm.runInContext(fs.readFileSync(f,'utf8'),c);return {c,element};}
(async()=>{
 const {c:g}=ctx(['cash-rules.js','business.js','insurance-engine.js','goals.js']);
 const rows=[{Date:'2026-08-01',Account:'Bank',Amount:2300,'Main Category':'Income','Sub Category':'Salary'},{Date:'2026-09-01',Account:'Bank',Amount:2500,Transaction:'Opening Balance'},{Date:'2026-10-01',Account:'Bank',Amount:2000,'Main Category':'Income','Sub Category':'Salary'}];
 g.rows=rows;g.XLSX={utils:{sheet_to_json:()=>[[],[,,,,,,,,,'Bank','Savings']]}};
 vm.runInContext(`refreshGoalBudgetSummaryFromSheet=()=>{budgetSummary={billsRows:[{category:'Rent',allocated:700}],monthlyRows:[{category:'Food',allocated:300}]};};readAllTx=()=>rows;readGoalsFromSheet=()=>[{name:'Emergency Fund',target:10000,manualSaved:1000,endDate:'2028-01-01'}];loadIncomeBoosts=()=>{incomeBoosts=[{label:'Future cost',kind:'reduce',amount:200,frequency:'monthly',fromMonth:'2026-10',toGoal:'any'}];};`,g);
 const forecast=await g.calculateFinancePlanFromWorkbook({Sheets:{'Budget Setup':{AD2:{v:'Bank'}},Transactions:{}}});
 assert.equal(forecast.nextSalary,2000);assert.equal(forecast.nextSalaryRecorded,true);
 assert.equal(forecast.nextBudget,1000);assert.equal(forecast.nextAdjustment,-200);assert.equal(forecast.nextAvailable,800,'Next month cash flow is calculated by the shared ledger');
 assert.equal(forecast.cashflowReserved,200);assert.equal(forecast.assignableGoalFunds,2300);assert.equal(forecast.unassignedGoalFunds,1300);assert.equal(forecast.freeCash,2300);
 assert.equal(forecast.emergencySaved,1000);assert.equal(forecast.assigned,1000);
 const {c:d,element}=ctx(['cash-rules.js','business.js','dashboard.js']);d.fixture=forecast;
 vm.runInContext(`financeForecast=fixture;financePlanGoalCash=fixture.freeCash;financePlanMonthlyBudget=fixture.monthlySpend;financePlanEmergencyTarget=fixture.emergencyTarget;financePlanEmergencyDeadline=fixture.emergencyDeadline;renderPlanMilestones=()=>{};renderPlanGoalsTable=()=>{};renderPlanPriorityList=()=>{};renderCpfGuidance=()=>{};renderFinanceManagementPlan();`,d);
 assert.match(element('planAssignedNote').textContent,/200.00 reserved/);assert.match(element('planTakeHome').textContent,/2,000/);assert.match(element('planMonthlySurplus').textContent,/800/);assert.match(element('planEmergencyNote').textContent,/9,000/);
 assert.equal(element('planTaxSaving').textContent,'Enter gross salary');
 element('planGrossSalaryInput').value='4000';element('planInvestmentInput').value='100';
 vm.runInContext('renderFinanceManagementPlan(false)',d);
 assert.match(element('planMonthlySurplus').textContent,/800/,'Manual gross salary never overrides the shared forecast');
 assert.match(element('planInvestmentPreview').textContent,/700/);
 console.log('Dashboard Plan matches the shared Goals forecast and separates optional calculator inputs.');
})().catch(e=>{console.error(e);process.exitCode=1;});
