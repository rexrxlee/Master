const assert=require('node:assert/strict'),vm=require('node:vm'),fs=require('node:fs');
const S=fs.readFileSync('onedrive.js','utf8'),T=fs.readFileSync('add-transaction.js','utf8');
const db=new Map(), settings=new Map(), locks=new Map();let lockCount=0,failStatus=false;
const col=s=>[...s].reduce((v,c)=>v*26+c.charCodeAt(0)-64,0)-1;
const decode=s=>{const m=s.match(/^([A-Z]+)(\d+)$/);return {r:+m[2]-1,c:col(m[1])}};
const encode=({r,c})=>String.fromCharCode(65+c)+(r+1);
const vals=(sheet,address)=>{const [a,b=a]=address.split(':').map(decode);return Array.from({length:b.r-a.r+1},(_,i)=>Array.from({length:b.c-a.c+1},(_,j)=>sheet.get((a.r+i)+':'+(a.c+j))??''));};
const set=(sheet,address,values)=>{const a=decode(address.split(':')[0]);values.forEach((row,r)=>row.forEach((v,c)=>sheet.set((a.r+r)+':'+(a.c+c),v)));};
set(db,'A1:L1',[['Date','Transaction','Amount','Main Category','Sub Category','Account','Claimable','Pending','Claim Amount','Claim Account','Expense For','']]);
const expense=['2026-11-09','Dental',172.2,'Monthly Expenses','Medical','Card','Yes','Pending',172.2,'Bank','',''];
set(db,'A2:L2',[expense]);set(db,'A3:L3',[['2026-11-10','Other dental',100,'Monthly Expenses','Medical','Card','Yes','Pending',100,'Bank','','']]);
set(settings,'A1:A1',[[20]]);
const clone=x=>JSON.parse(JSON.stringify(x));
const ok=data=>({ok:true,json:async()=>clone(data)}),bad=(status,detail)=>({ok:false,status,text:async()=>detail,headers:{get:()=>null}});
function context(){
 const ls=new Map();
 const c=vm.createContext({console, setTimeout:(fn)=>setTimeout(fn,1),clearTimeout, CONFIG:{filePath:'Master.xlsx',sheetName:'Transaction'},
 msal:{PublicClientApplication:class{}},document:{readyState:'loading',addEventListener(){},getElementById(){return null}},window:{addEventListener(){}},
 XLSX:{utils:{decode_cell:decode,encode_cell:encode},SSF:{parse_date_code(){throw Error('not used')}}},localStorage:{getItem:k=>ls.get(k)||null,setItem:(k,v)=>ls.set(k,v),removeItem:k=>ls.delete(k)}});
 vm.runInContext(S,c);vm.runInContext(T,c);
 vm.runInContext("withExcelBusy=async(_,fn)=>fn();setExcelBusyMessage=()=>{};getToken=async()=> 'token';excelFileScope=()=> 'scope';invalidateExcelDownloadCache=async()=>{};",c);
 c.fetch=async(url,o)=>{
  if(url.endsWith('/root/children')){
   const name=JSON.parse(o.body).name;
   assert.equal(JSON.parse(o.body)['@microsoft.graph.conflictBehavior'],'fail');
   if(locks.has(name))return bad(409,'nameAlreadyExists');
   const id='lock'+(++lockCount);locks.set(name,id);return ok({name,id});
  }
  if(o.method==='DELETE'){for(const [name,id] of locks)if(url.endsWith('/'+id)){locks.delete(name);return ok({});}return bad(404,'missing');}
  if(url.endsWith('/createSession'))return ok({id:'session'+lockCount});
  if(url.endsWith('/closeSession'))return ok({});
  if(url.includes('usedRange(valuesOnly=true)'))return ok({rowIndex:0,rowCount:Math.max(...[...db.keys()].map(k=>+k.split(':')[0]))+1});
  const address=url.match(/range\(address='([^']+)'\)/)?.[1];assert.ok(address,url);
  const sheet=url.includes("Budget Setup")?settings:db;
  if(o.method==='PATCH'){
   if(failStatus&&address==='H3:J3'){failStatus=false;return bad(400,'interrupted');}
   set(sheet,address,JSON.parse(o.body).values);
  }
  return ok({values:vals(sheet,address)});
 };
 return c;
}
(async()=>{
 const a=context(),b=context();
 const staleA=a.rowToRecentTransaction(expense,2),staleB=b.rowToRecentTransaction(expense,2);
 const results=await Promise.all([a.recordClaimOnce(2,staleA,'Bank','2026-12-19'),b.recordClaimOnce(2,staleB,'Bank','2026-12-21')]);
 assert.equal(results.filter(x=>x.alreadyClaimed).length,1);
 assert.equal(vals(db,'H2:H2')[0][0],'Claimed');
 assert.equal([...db.values()].filter(v=>v==='Claim received: Dental').length,1);
 assert.equal(locks.size,0);
 // Two stale browsers adding transactions cannot target the same row.
 const positions=await Promise.all([a.appendExcelRows([['2026-12-21','A',5,'Income','','Bank']]),b.appendExcelRows([['2026-12-21','B',7,'Income','','Bank']])]);
 assert.notEqual(positions[0],positions[1]);assert.equal(vals(db,'B'+positions[0])[0][0],'A');assert.equal(vals(db,'B'+positions[1])[0][0],'B');
 // Receipt persisted but status write failed. Retry from the other PC on
 // another date must finish the same receipt, not create a replacement.
 const other=a.rowToRecentTransaction(vals(db,'A3:L3')[0],3);failStatus=true;
 await assert.rejects(a.recordClaimOnce(3,other,'Bank','2026-12-19'),/interrupted/);
 assert.equal(vals(db,'H3:H3')[0][0],'Pending');assert.equal(locks.size,0);
 await b.recordClaimOnce(3,other,'Bank','2026-12-21');
 assert.equal(vals(db,'H3:H3')[0][0],'Claimed');
 assert.equal([...db.values()].filter(v=>v==='Claim received: Other dental').length,1);
 // A stale setup edit cannot overwrite a concurrent edit.
 await a.readExcelRange('Budget Setup','A1:A1');await b.readExcelRange('Budget Setup','A1:A1');
 await a.writeExcelRange('Budget Setup','A1:A1',[[25]]);
 await assert.rejects(b.writeExcelRange('Budget Setup','A1:A1',[[30]]),/Another device changed/);
 assert.equal(vals(settings,'A1:A1')[0][0],25);
 // Reload after a conflict permits a fresh intentional edit.
 await b.readExcelRange('Budget Setup','A1:A1');await b.writeExcelRange('Budget Setup','A1:A1',[[30]]);
 assert.equal(vals(settings,'A1:A1')[0][0],30);
 assert.equal(locks.size,0);
 console.log('Cross-device: simultaneous/stale claims, fresh append rows, interrupted receipt recovery, stale settings rejection and lock release passed.');
})().catch(e=>{console.error(e);process.exitCode=1});
