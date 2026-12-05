const assert = require('node:assert/strict');
require('../property-tax-engine.js');
require('../property-tax-storage.js');
const store = global.FinPropertyTaxStore;
FinPropertyTax.today = () => '2026-12-05';
let state = store.parse(), goal = [], ledger = [], interrupt = true;
state.annualDecember = true;
state.years[2026].actual = '240.85';
global.CONFIG = {sheetName:'Transactions'};
global.readBudgetSetupRange = async range => range === 'J2:J30' ? {values:[['Savings']]} :
  {values:[Array.from({length:21},(_,i) => i===20 ? JSON.stringify(state) : goal[i] || '')]};
global.writeBudgetSetupRange = async (_,v) => {state=JSON.parse(v[0][0]);};
global.downloadExcelFile = async () => null;
global.XLSX = {read:()=>({Sheets:{Transactions:{}}}),utils:{sheet_to_json:()=>ledger,decode_range:()=>({e:{r:ledger.length}})}};
global.readExcelRange = async () => ({values:[[]]});
global.writeExcelRange = async (_,address,values) => {ledger.push(values[0]);};
global.writeExcelRanges = async updates => {
  if (interrupt) {interrupt=false;throw Error('interrupted');}
  for(const update of updates) {
    if(update.rangeAddress==='AM2') state=JSON.parse(update.values[0][0]);
    else goal=update.values[0];
  }
};
(async()=>{
  await assert.rejects(store.save(structuredClone(state),0,true,'Unknown'),/account/);
  await assert.rejects(store.save(structuredClone(state),0,true,'Savings'),/interrupted/);
  await store.recover();
  assert.equal(ledger.length,1);
  assert.deepEqual(ledger[0].slice(2,6),[240.85,'Saving Goals','Goal: Property Tax 2026','Savings']);
  assert.equal(state.years[2026].account,'Savings');
  assert.equal(goal[5],'2027-12-31');
  assert.equal(goal[1],240.85);
  await assert.rejects(store.save(structuredClone(state),0,true,'Savings'),/changed/);
})().catch(e=>{console.error(e);process.exitCode=1;});
