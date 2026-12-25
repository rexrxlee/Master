const assert=require('node:assert/strict'),vm=require('node:vm'),fs=require('node:fs'),{performance}=require('node:perf_hooks');
let renders=0,html='',timerId=0;
const timers=new Map(),dynamic=new Map();
function classList(){const set=new Set();return {contains:x=>set.has(x),remove:x=>set.delete(x),toggle:(x,on)=>on?set.add(x):set.delete(x)};}
const elements={
  txFilterText:{value:''},txFilterMainCat:{value:''},recentTxBadge:{textContent:''},
  txSearchPagination:{hidden:true},txSearchPageLabel:{textContent:''},txSearchPrev:{disabled:false},txSearchNext:{disabled:false},
  txTableBody:{get innerHTML(){return html;},set innerHTML(value){html=value;renders++;dynamic.clear();for(const [,id] of value.matchAll(/id="tx-row-(\d+)"/g))dynamic.set('tx-row-'+id,{classList:classList(),insertAdjacentHTML(where,markup){assert.equal(where,'afterend');assert.match(markup,new RegExp('id="edit-desc-'+id+'"'));dynamic.set('tx-edit-'+id,{classList:classList(),markup});}});}}
};
const c=vm.createContext({console,document:{addEventListener(){},getElementById:id=>elements[id]||dynamic.get(id)},window:{addEventListener(){}},setTimeout:(fn,ms)=>{assert.equal(ms,200);timers.set(++timerId,fn);return timerId;},clearTimeout:id=>timers.delete(id),isBusinessAccount:a=>a.type==='Business'});
vm.runInContext(fs.readFileSync('add-transaction.js','utf8'),c);
const run=s=>vm.runInContext(s,c);
run(`categories={'Monthly Expenses':['Food']};accounts=[{name:'Example Bank',type:'Savings'},{name:'Example Business',type:'Business'}];
  recentRows=Array.from({length:100000},(_,i)=>({_rowIndex:i+2,date:i===99999?'2025-01-01':'2026-12-01',transaction:'Example purchase '+i,amount:i+1,mainCat:i%2?'Bills':'Monthly Expenses',subCat:'Food',account:'Example Bank',claimAccount:i===99999?'Unique destination':'',expenseFor:i===99999?'Example Business':'',claimable:'',claimStatus:'',claimAmount:''}));
  recentRows.push({...recentRows[0],_rowIndex:200000,date:'invalid'});
  renderAccountBalanceGlance=()=>{};renderBusinessPaymentSplit=()=>{};`);
const rowCount=()=>[...html.matchAll(/id="tx-row-\d+"/g)].length;
let t=performance.now();c.renderRecentTransactions();const buildMs=performance.now()-t;
assert.equal(rowCount(),50);assert.equal(elements.txSearchPagination.hidden,true);assert.doesNotMatch(html,/id="tx-edit-/);
const originalIndex=run('txSearchIndex');
elements.txFilterText.value='e';c.scheduleTxFilter();elements.txFilterText.value='ex';c.scheduleTxFilter();elements.txFilterText.value='example';c.scheduleTxFilter();
assert.equal(timers.size,1);assert.equal(renders,1,'Typing does not rebuild table');
t=performance.now();const [timer,fn]=[...timers][0];timers.delete(timer);fn();const searchMs=performance.now()-t;
assert.equal(renders,2);assert.equal(run('txSearchIndex'),originalIndex);assert.equal(run('filteredRecentRows.length'),100000);assert.equal(rowCount(),50);assert.equal(elements.recentTxBadge.textContent,'1–50 of 100000 matches');assert.equal(elements.txSearchPagination.hidden,false);assert.equal(elements.txSearchPrev.disabled,true);assert.equal(elements.txSearchNext.disabled,false);
c.changeTxSearchPage(1);assert.equal(rowCount(),50);assert.equal(elements.recentTxBadge.textContent,'51–100 of 100000 matches');assert.match(html,/id="tx-row-52"/);assert.doesNotMatch(html,/id="tx-edit-/);
c.toggleEditPanel(52);assert.equal(run('openEditPanel'),52);assert.equal(dynamic.get('tx-edit-52').classList.contains('open'),true);assert.match(dynamic.get('tx-edit-52').markup,/id="edit-amt-52" value="51"/);
c.toggleEditPanel(53);assert.equal(dynamic.get('tx-edit-52').classList.contains('open'),false);assert.equal(run('openEditPanel'),53);c.toggleEditPanel(53);assert.equal(run('openEditPanel'),null);
c.changeTxSearchPage(9999);assert.match(html,/id="tx-row-100001"/);assert.equal(elements.txSearchNext.disabled,true);
elements.txFilterText.value='unique destination';c.applyTxFilter();assert.equal(rowCount(),1);assert.match(html,/id="tx-row-100001"/);assert.equal(elements.txSearchPagination.hidden,true);
elements.txFilterText.value='example business';c.applyTxFilter();assert.equal(rowCount(),1);assert.match(html,/id="tx-row-100001"/);
elements.txFilterText.value='food';elements.txFilterMainCat.value='Bills';c.applyTxFilter();assert.equal(run('filteredRecentRows.length'),50000);
elements.txFilterText.value='no match';c.scheduleTxFilter();c.clearTxFilter();assert.equal(timers.size,0);assert.equal(rowCount(),50);
run("recentRows[0].transaction='Renamed sample';");c.renderRecentTransactions();assert.notEqual(run('txSearchIndex'),originalIndex);
elements.txFilterText.value='renamed sample';c.applyTxFilter();assert.equal(rowCount(),1);assert.match(html,/id="tx-row-2"/);
run('recentRows=recentRows.filter(r=>r._rowIndex!==2)');c.renderRecentTransactions();assert.equal(rowCount(),0);assert.match(html,/No transactions match/);
assert.match(fs.readFileSync('add-transaction.html','utf8'),/oninput="scheduleTxFilter\(\)"/);
assert.match(fs.readFileSync('add-transaction.html','utf8'),/add-transaction\.js\?v=fast-search-1/);
console.log(`Search: 100,000 dated rows; index build ${buildMs.toFixed(0)}ms; broad search+50-row HTML ${searchMs.toFixed(0)}ms; debounce, paging, lazy edit controls, full-history fields, filters, clear, edit/delete invalidation passed.`);
