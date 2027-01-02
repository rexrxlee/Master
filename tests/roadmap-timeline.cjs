const assert=require('node:assert/strict'),fs=require('node:fs'),vm=require('node:vm');
class Clock extends Date{constructor(...a){super(...(a.length?a:['2027-01-02T04:00:00Z']));}static now(){return +new Date('2027-01-02T04:00:00Z');}}
const elements=new Map();
for(const id of ['forecastChart','forecastMonth','forecastCompletion','forecastDelta','forecastScenarioStatus','forecastRoomResult','forecastSource','forecastStatus','forecastHorizon','forecastReset','forecastApply','forecastRoom'])elements.set(id,{value:'',innerHTML:'',textContent:'',scrollLeft:0});
elements.get('forecastHorizon').value='24';
const ctx=vm.createContext({console,Date:Clock,Intl,setTimeout,clearTimeout,localStorage:{getItem:()=>null,setItem(){}},document:{addEventListener(){},getElementById:id=>elements.get(id)||null,querySelectorAll:()=>[]},CONFIG:{sheetName:'Transactions'}});
ctx.window=ctx;ctx.addEventListener=()=>{};
for(const f of ['cash-rules.js','business.js','insurance-engine.js','goals.js','roadmap.js'])vm.runInContext(fs.readFileSync(f,'utf8'),ctx);
const run=s=>vm.runInContext(s,ctx);
run(`allAccounts=[{name:'Savings',type:'Savings'}];goalSavingsAccts=['Savings'];savingsBalances={Savings:2500};allTxForGoals=[];ccOwed=0;incomeBoosts=[];budgetSummary={billsRows:[],monthlyRows:[]};historicalStats.avgMonthlyIncome=1000;
goalsInsuranceState={version:1,linkedName:'Insurance',policies:[{id:'a',description:'Example premium',number:'TEST',funding:'Cash',premium:900,start:'2025-06-01',due:'2027-06-01',annual:true,increment:0}],history:[]};
goalsData=[{name:'Emergency <test>',group:'Needs',target:10000,manualSaved:1000,goalBuffer:5,endDate:'2028-01-31'},{name:'Insurance',group:'Needs',insuranceManaged:true,target:900,manualSaved:200,goalBuffer:0},{name:'Holiday',group:'Wants',target:2000,manualSaved:100,goalBuffer:0,endDate:'2028-06-30'}];
var before=JSON.stringify(goalsData),model=buildGoalProjectionModel(18,60),plan=buildRoadmapForecastView(model);setupRoadmapForecast(plan);`);
const {model,plan}=ctx;
assert.equal(plan.months.length,model.MONTHS,'Current month and all remaining forecast months');
assert.equal(plan.timelineRows.filter(r=>r.name.startsWith('Insurance ')).length,2,'Separate years, not duplicated parent');
assert.equal(plan.timelineRows[0].target,10500);
for(let m=0;m<model.MONTHS;m++){
 const timeline=plan.timelineRows.reduce((n,r)=>n+r.allocations[m],0);
 assert.ok(Math.abs(timeline-plan.months[m].total)<.005,'Allocation conservation in month '+m);
}
assert.equal(plan.timelineRows.reduce((s,r)=>s+r.assigned,0),model.monthLedger[0].openingAssigned);
const html=elements.get('forecastChart').innerHTML;
for(const label of ['Horizontal financial forecast','Emergency &lt;test&gt;','Insurance 2027','Insurance 2028','Assigned + planned','vf-deadline','vf-timeline-progress'])assert.ok(html.includes(label),label);
assert.equal((html.match(/data-month=/g)||[]).length,Math.min(24,plan.months.length));
elements.get('forecastHorizon').value='12';elements.get('forecastHorizon').onchange();
assert.equal((elements.get('forecastChart').innerHTML.match(/data-month=/g)||[]).length,12);
elements.get('forecastDelta').value='100';elements.get('forecastApply').onclick();
assert.match(elements.get('forecastStatus').textContent,/Preview/);
elements.get('forecastReset').onclick();assert.match(elements.get('forecastStatus').textContent,/Forecast/);
assert.equal(run('JSON.stringify(goalsData)'),ctx.before,'Forecast and scenarios never save or mutate assignments');
console.log('Horizontal forecast: current month, 24/12 month views, recurring years, buffered targets, monthly reconciliation, escaped labels, deadline markers, preview and reset passed.');
