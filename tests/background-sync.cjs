const assert = require('node:assert/strict'), vm = require('node:vm'), fs = require('node:fs');
const elements = new Map(), listeners = {}, calls = [];
const draft = {value:'Unsubmitted example', focus(){throw Error('Unexpected focus');}};
let now = 1000000, revision = 'content-v1', fail = false, authFail = false, pendingResponse = null;
const document = {
  readyState:'loading', visibilityState:'visible', activeElement:draft,
  body:{appendChild(el){elements.set(el.id,el);}},
  createElement(){return {style:{},setAttribute(){},hidden:false,textContent:''};},
  getElementById(id){return elements.get(id)||null;},
  addEventListener(type,fn){listeners['document:'+type]=fn;}
};
const window = {scrollY:321,addEventListener(type,fn){listeners['window:'+type]=fn;},
  setInterval(fn,ms){assert.equal(ms,60000);listeners.timer=fn;}};
const context = vm.createContext({console,document,window,Date:{now:()=>now},
  CONFIG:{filePath:'Example.xlsx',scopes:['Files.ReadWrite']},
  msal:{PublicClientApplication:class {
    getActiveAccount(){return {id:'account'};}
    async acquireTokenSilent(){if(authFail)throw Error('Interaction required');return {accessToken:'test-token'};}
    acquireTokenRedirect(){throw Error('Unexpected redirect');}
  }},
  fetch:async(url,options)=>{
    calls.push({url,options});
    assert.match(url,/Example\.xlsx\?\$select=id,cTag,eTag$/);
    assert.equal(options.method,'GET');assert.equal(options.cache,'no-store');
    if(pendingResponse)await pendingResponse;
    if(fail)return {ok:false,status:429};
    return {ok:true,json:async()=>({id:'file',cTag:revision,eTag:'metadata-only'})};
  }
});
vm.runInContext(fs.readFileSync('onedrive.js','utf8'),context);
const run = code=>vm.runInContext(code,context);
const originalDownload=context.downloadExcelFile;
const focus=()=>listeners['window:focus']();
const advance=()=>{now+=61000;};
(async()=>{
  run(`msalReady=true; rememberExcelViewRevision(excelMetadataRevision({id:'file',cTag:'content-v1'}));
       excelSnapshotBytes={original:true};excelSnapshotBook={original:true};
       excelObservedCells.set('Budget Setup!A1',42);withExcelBusy=()=>{throw Error('Background busy UI');};
       downloadExcelFile=()=>{throw Error('Background full download');};`);
  // Returning quickly or repeatedly is a no-op.
  await focus();await listeners['document:visibilitychange']();assert.equal(calls.length,0);
  advance();document.visibilityState='hidden';await listeners.timer();assert.equal(calls.length,0);
  document.visibilityState='visible';run('excelBusyDepth=1');await focus();assert.equal(calls.length,0);
  run('excelBusyDepth=0');await focus();assert.equal(calls.length,1);
  assert.equal(elements.size,0,'Unchanged content has no notice');
  advance();revision='content-v2';await Promise.all([focus(),listeners['document:visibilitychange'](),listeners.timer()]);
  assert.equal(calls.length,2,'Only one metadata check per interval');
  assert.equal(elements.get('excelUpdateNotice').hidden,false);
  assert.equal(document.activeElement,draft);assert.equal(draft.value,'Unsubmitted example');assert.equal(window.scrollY,321);
  assert.equal(run("excelObservedCells.get('Budget Setup!A1')"),42);
  assert.equal(run('excelSnapshotBytes.original&&excelSnapshotBook.original'),true);
  assert.match(run('excelViewRevision'),/content-v1/,'Never rebase stale-write protection');
  advance();fail=true;await focus();assert.equal(elements.get('excelUpdateNotice').hidden,false);
  fail=false;advance();authFail=true;await focus();assert.equal(calls.length,3);authFail=false;
  // A response from an earlier view cannot raise a stale notice after a reload.
  advance();let release;pendingResponse=new Promise(resolve=>{release=resolve;});
  const earlier=focus();await new Promise(resolve=>setImmediate(resolve));
  assert.equal(calls.length,4);
  run("rememberExcelViewRevision(excelMetadataRevision({id:'file',cTag:'content-v3'}))");
  release();await earlier;pendingResponse=null;
  assert.equal(elements.get('excelUpdateNotice').hidden,true);
  // A successful manual download advances the baseline and clears the notice.
  run(`withExcelFileLock=async fn=>fn();withExcelBusy=async(_,fn)=>fn();
       getToken=async()=> 'token';graphGetJson=async()=>({id:'file',cTag:'content-v4','@microsoft.graph.downloadUrl':'https://example.test/file'});
       excelRequest=async()=>({arrayBuffer:async()=>new ArrayBuffer(4)});
       reconcileExcelDownload=async bytes=>bytes;`);
  context.downloadExcelFile=originalDownload;
  run('setExcelUpdateNotice(true)');await context.downloadExcelFile(true);
  assert.match(run('excelViewRevision'),/content-v4/);assert.equal(elements.get('excelUpdateNotice').hidden,true);
  assert.equal(run('excelObservedCells.size'),0,'Explicit reload rebases observed cells');
  for(const page of ['dashboard.js','add-transaction.js','budget.js','goals.js','setup.js','accounts.js']){
    assert.doesNotMatch(fs.readFileSync(page,'utf8'),/addEventListener\(\s*['"](?:focus|visibilitychange)['"]/);
  }
  for(const page of ['index','add-transaction','monthly-budget','goals','accounts','setup','tax','insurance']){
    assert.match(fs.readFileSync(page+'.html','utf8'),/onedrive\.js\?v=quiet-sync-1/);
  }
  console.log('Quiet sync: tab focus, coalescing, hidden/busy skip, draft and scroll preservation, unchanged save baseline, offline/auth handling, stale response guard, manual reload and all page versions passed.');
})().catch(error=>{console.error(error);process.exitCode=1;});
