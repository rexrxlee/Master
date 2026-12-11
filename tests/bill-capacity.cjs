const assert = require('node:assert/strict'), fs = require('node:fs'), vm = require('node:vm');
const source = file => fs.readFileSync(file, 'utf8');
const bills = Array.from({length:20}, (_,i)=>['Bill '+(i+1),i+1]);
const monthly = Array.from({length:12}, (_,i)=>['Expense '+(i+1),10]);
const sheet = {};
const xlsx = {utils:{sheet_to_json:(_, {range})=>{
  const rows = range.startsWith('A') ? bills : monthly;
  const end = Number(range.match(/\d+$/)[0]);
  return rows.slice(0,end-1).map(row=>range.startsWith('A2:A') ? [row[0]] : row);
}}};
const context = vm.createContext({console, XLSX:xlsx, localStorage:{getItem:()=>null}, document:{addEventListener(){},getElementById:()=>({})},window:{addEventListener(){}},clearTimeout,setTimeout,log(){},alert(){},writeExcelRanges:async rows=>{context.saved=rows;}});
vm.runInContext(source('budget.js'), context);
(async()=>{
  vm.runInContext("billsBudget=readBudgetSection({},'A2:B21','Bills');monthlyBudget=readBudgetSection({},'F2:G13','Monthly Expenses');",context);
  await context.saveBudgetSetupToExcel({silent:true});
  assert.equal(context.saved[0].rangeAddress,'A2:B21');
  assert.equal(context.saved[0].values.length,20);
  assert.equal(context.saved[0].values[19][0],'Bill 20');
  assert.equal(context.saved[1].rangeAddress,'F2:G13');
  assert.equal(context.saved[1].values.length,12);
  const extract = (file,name)=>source(file).match(new RegExp('function '+name+'\\([^]*?\\n}'))[0];
  const tx = vm.createContext({XLSX:xlsx});
  vm.runInContext(extract('add-transaction.js','readCategories'),tx);
  assert.equal(tx.readCategories(sheet).Bills.length,20);
  assert.equal(tx.readCategories(sheet)['Monthly Expenses'].length,12);
  assert.match(source('goals.js'),/readBudgetSection\(budgetSheet, "A2:B21", "Bills"\)/);
  const inputs={billsSubCategoryInput:{value:'New bill'},billsAllocatedInput:{value:'10'}};
  const ui=vm.createContext({billsBudget:bills.slice(0,15),monthlyBudget:monthly.slice(),document:{getElementById:id=>inputs[id]},renderBudget(){},markBudgetSetupDirty(){},alert:msg=>ui.message=msg});
  vm.runInContext(source('monthly-budget.html').match(/function addBudgetItemFor\(type\) \{[^]*?\n    \}/)[0],ui);
  for(let i=0;i<6;i++){inputs.billsSubCategoryInput.value='New '+i;inputs.billsAllocatedInput.value='10';ui.addBudgetItemFor('Bills');}
  assert.equal(ui.billsBudget.length,20);
  assert.match(ui.message,/Maximum 20/);
  console.log('20 bill slots: save, transaction categories, Goals range, and UI cap passed.');
})().catch(e=>{console.error(e);process.exitCode=1;});
