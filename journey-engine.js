(function(root){
'use strict';
const validNum=n=>typeof n==='number'&&Number.isFinite(n)&&n>=0;
function validate(p){
 if(!p||p.version!==1||!validNum(p.incomeCap)||p.incomeCap<=0||!validNum(p.cashBuffer)||!validNum(p.depositTarget)||p.depositTarget<=0||!validNum(p.investMonthly)||p.investMonthly<=0||!Array.isArray(p.annual)||!Array.isArray(p.longTerm))return null;
 if(!p.annual.every(a=>typeof a.name==='string'&&typeof a.category==='string'&&validNum(a.target)&&Array.isArray(a.items)&&a.items.every(i=>Array.isArray(i)&&typeof i[0]==='string'&&typeof i[1]==='string'&&validNum(i[2]))&&Math.abs(a.items.reduce((n,i)=>n+i[2],0)-a.target)<.01))return null;
 if(!p.longTerm.every(a=>typeof a.name==='string'&&validNum(a.ultimate)&&typeof a.due==='string'&&typeof a.description==='string'))return null;
 return p;
}
const categories=[
 {id:'annual',label:'Annual & recurring',detail:'Repeating bills and seasonal expenses'},
 {id:'short',label:'Short-term goals',detail:'One-off purchases and plans within two years'},
 {id:'long',label:'Long-term reserves',detail:'Safety reserves and multi-year saving goals'},
 {id:'milestone',label:'Long-term milestones',detail:'Next funding step toward a larger target'}
];
function category(goal,policy){
 const t=policy?.longTerm?.find(x=>x.name===goal.name);
 if(t)return goal.target<t.ultimate-.005?'milestone':'long';
 const name=String(goal.name||''),notes=String(goal.notes||'');
 if(goal.recurring||goal.insuranceManaged||goal.propertyTaxAnnual||goal.taxManaged||/\b(annual|yearly|tax|insurance|angbao|ang bao)\b/i.test(name)||/^annual\b/i.test(notes))return 'annual';
 if(/\b(emergency|reserve|retirement|education|university)\b/i.test(name))return 'long';
 const a=String(goal.startDate||''),b=String(goal.endDate||goal.deadline||'');
 if(/^\d{4}-\d{2}/.test(a)&&/^\d{4}-\d{2}/.test(b)){
   const month=x=>Number(x.slice(0,4))*12+Number(x.slice(5,7));
   if(month(b)-month(a)>24)return 'long';
 }
 return 'short';
}
function milestoneStatus(g){
 if(!g||!validNum(g.target)||g.target<=0)return {label:'Not started',tone:'neutral',detail:'Set a milestone target.'};
 if(g.risk)return {label:'At risk',tone:'red',detail:'Forecast is short at the milestone deadline.'};
 if(g.conditional>.005)return {label:'Conditional funding',tone:'warn',detail:'Some progress relies on claims or advance assignments.'};
 if(validNum(g.cashBacked)&&g.cashBacked>=g.target-.005)return {label:'Funded',tone:'ok',detail:'Recorded cash-backed milestone reached.'};
 if(g.status==='On track by month'||g.status==='On track · forecast'||g.onTrack===true)return {label:'On track',tone:'ok',detail:'Forecast on track; not yet fully saved.'};
 if(g.status==='No deadline')return {label:'Set deadline',tone:'warn',detail:'A deadline is needed to assess timing.'};
 if(g.status==='Beyond forecast'||g.unknown)return {label:'Beyond forecast',tone:'neutral',detail:'Deadline is outside the available projection.'};
 if((g.cashBacked||0)<=.005)return {label:'Not started',tone:'neutral',detail:'No cash-backed progress recorded.'};
 return {label:'Funding plan needed',tone:'warn',detail:'Confirm funding schedule and deadline.'};
}
function longStatus(g,t){
 const milestone=milestoneStatus(g);
 const saved=validNum(g?.cashBacked)?Math.min(g.cashBacked,t.ultimate):0;
 const active=validNum(g?.target)?g.target:0;
 const gap=Math.max(0,t.ultimate-saved);
 const beyond=Math.max(0,t.ultimate-active);
 // An active milestone is only the planned amount, not the full long-range
 // funding schedule. Never extrapolate its temporary contribution as a promise.
 let ultimate;
 if(!g)ultimate={label:'Not started',tone:'neutral',detail:'No dedicated goal exists.'};
 else if(saved>=t.ultimate-.005)ultimate={label:'Target funded',tone:'ok',detail:'Recorded progress reaches this illustrative target only.'};
 else if(beyond>.005)ultimate={label:'Underfunded',tone:'warn',detail:'Current plan covers only a milestone; further funding is needed.'};
 else if(milestone.label==='At risk')ultimate={label:'At risk',tone:'red',detail:'Forecast misses the planned target deadline.'};
 else if(milestone.label==='On track'){
   const year=String(t.due||'').match(/^\d{4}/)?.[0], deadline=String(g.deadline||g.endDate||'');
   if(year&&(!/^\d{4}-\d{2}-\d{2}$/.test(deadline)||deadline.slice(0,4)>year))ultimate={label:'At risk',tone:'red',detail:'Current milestone deadline does not establish funding by the ultimate target year.'};
   else ultimate={label:'On track',tone:'ok',detail:'Forecast on track for this illustrative target, not a lifetime readiness verdict.'};
 }
 else ultimate={label:milestone.label,tone:milestone.tone,detail:milestone.detail};
 return {milestone,ultimate,saved,active,beyond,gap,progress:t.ultimate>0?Math.min(100,saved/t.ultimate*100):0,milestoneProgress:active>0?Math.min(100,saved/active*100):0};
}

function steps(d,p){
 if(!validate(p)||!d.projection)return null;
 const q=d.projection, goals=d.goals||[], byName=name=>goals.find(g=>g.name===name), floor=d.floor;
 const completion=g=>g&&g.completionLabel||null;
 const emergency=goals.find(g=>/^emergency fund$/i.test(g.name));
 const essential=goals.filter(g=>g.group==='Needs'&&!g.recurring);
 const allGoals=goals.filter(g=>!g.recurring);
 const allReady=allGoals.every(g=>g.covered)&&!goals.some(g=>g.risk||g.conditional>.005);
 const futureReady=allGoals.every(g=>g.completionMonth!==null&&g.completionMonth!==undefined)&&!goals.some(g=>g.risk);
 const requiredMo=futureReady?Math.max(0,...allGoals.map(g=>g.completionMonth),q.floorReadyMonth??Infinity):Infinity;
 const currentBlocked=floor.gap>.005||d.unassigned<-.005||d.nextDeficit>.005||!allReady||floor.target<=0;
 const cashConfirmed=Math.max(0,q.cashUnassigned||0);
 let accumulated=0,depositAt=null,investAt=null,streak=0, monthly=0;
 // No forecast money is actually in the bank. Only forecast fresh monthly
 // surplus after existing goal allocations, expense reductions and a buffer.
 // Count it once; never reuse carry-over or expected positive boosts.
 for(const m of q.months||[]){
   if(m.index<=requiredMo||m.deficit>.005){streak=0;continue;}
   const surplus=Math.max(0,m.freshSurplus-p.cashBuffer);
   if(depositAt===null){
     accumulated+=surplus;
     if(accumulated>=p.depositTarget-.005){depositAt=m.label;streak=0;}
     continue;
   }
   if(surplus>=p.investMonthly){streak++;if(streak>=3&&investAt===null){investAt=m.label;monthly=p.investMonthly;}}
   else streak=0;
 }
 const fullGap=emergency?Math.max(0,emergency.target-Math.max(emergency.cashBacked,floor.funded)):null;
 const reserveGoals=essential.filter(g=>/reserve|emergency/i.test(g.name)&&g!==emergency);
 const long=p.longTerm.map(t=>{const g=byName(t.name);return {...t,saved:g?.cashBacked??0,first:g?.target??null,gap:g?Math.max(0,g.target-g.cashBacked):null,completion:completion(g),risk:!!g?.risk};});
 return {floor:{gap:floor.gap,target:floor.target,date:q.floorReadyLabel||null,next:q.floorNext||0},emergency:{gap:fullGap,target:emergency?.target??null,date:completion(emergency),next:emergency?.nextAllocation??0},reserves:reserveGoals.map(g=>({name:g.name,gap:Math.max(0,g.target-g.cashBacked),target:g.target,date:completion(g),next:g.nextAllocation??0})),long,annual:p.annual,deposit:{target:p.depositTarget,date:depositAt,available:cashConfirmed,blocked:currentBlocked||cashConfirmed<p.depositTarget},invest:{amount:p.investMonthly,date:investAt,blocked:true,monthly},income:q.income,buffer:p.cashBuffer,horizon:q.months?.at(-1)?.label||null};
}
const api={validate,steps,categories,category,milestoneStatus,longStatus};if(typeof module!=='undefined'&&module.exports)module.exports=api;else root.JourneyEngine=api;
})(typeof window==='undefined'?globalThis:window);
