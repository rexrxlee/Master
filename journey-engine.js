(function(root){
'use strict';
const validNum=n=>typeof n==='number'&&Number.isFinite(n)&&n>=0;
function validate(p){
 if(!p||p.version!==1||!validNum(p.incomeCap)||p.incomeCap<=0||!validNum(p.cashBuffer)||!validNum(p.depositTarget)||p.depositTarget<=0||!validNum(p.investMonthly)||p.investMonthly<=0||!Array.isArray(p.annual)||!Array.isArray(p.longTerm))return null;
 if(!p.annual.every(a=>typeof a.name==='string'&&typeof a.category==='string'&&validNum(a.target)&&Array.isArray(a.items)&&a.items.every(i=>Array.isArray(i)&&typeof i[0]==='string'&&typeof i[1]==='string'&&validNum(i[2]))&&Math.abs(a.items.reduce((n,i)=>n+i[2],0)-a.target)<.01))return null;
 if(!p.longTerm.every(a=>typeof a.name==='string'&&validNum(a.ultimate)&&typeof a.due==='string'&&typeof a.description==='string'))return null;
 return p;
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
const api={validate,steps};if(typeof module!=='undefined'&&module.exports)module.exports=api;else root.JourneyEngine=api;
})(typeof window==='undefined'?globalThis:window);
