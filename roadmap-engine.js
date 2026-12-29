(function(root){
  'use strict';
  const MARKER='Fintrack roadmap v1';
  const n=(v)=>typeof v==='number'&&Number.isFinite(v)?v:null;
  const sum=(...xs)=>xs.every(x=>n(x)!==null)?xs.reduce((a,b)=>a+b,0):null;
  const round=x=>x===null?null:Math.round((x+Number.EPSILON)*100)/100;
  function validate(p){
    if(!p||p.version!==1||typeof p.snapshotDate!=='string'||!/^\d{4}-\d{2}-\d{2}$/.test(p.snapshotDate))throw Error('Invalid roadmap: a dated version 1 plan is required.');
    if(!p.figures||!p.assumptions||!Array.isArray(p.goals)||!Array.isArray(p.benefits)||!Array.isArray(p.actions)||!Array.isArray(p.coverage)||!Array.isArray(p.bankRules))throw Error('Invalid roadmap sections.');
    const check=(obj)=>{for(const [key,v] of Object.entries(obj)){if(v!==null&&(!Number.isFinite(v)||v<0))throw Error('Enter a non-negative number for '+key);}};
    check(p.figures);check(p.assumptions);
    for(const key of ['goals','benefits','actions','coverage','bankRules'])if(p[key].some(r=>!Array.isArray(r)||r.some(v=>!['string','number','boolean'].includes(typeof v)&&v!==null)))throw Error('Invalid '+key+' row.');
    if(JSON.stringify(p).length>29000)throw Error('Plan is too large for a safe Excel cell.');
    return p;
  }
  function calculate(p,includeTemporary=false,extra=0){
    validate(p);const f=p.figures,a=p.assumptions;
    const own=sum(f.ownOA,f.ownSA,f.ownMA),partner=sum(f.partnerOA,f.partnerSA,f.partnerMA);
    const cpf=sum(own,partner),equity=sum(f.homeEstimate,f.mortgage===null?null:-f.mortgage);
    const netWorth=sum(f.fintrackNetAssets,cpf,equity,f.stockReported);
    const emergencyGap=f.emergencyCash===null||a.emergencyFloor===null?null:Math.max(0,a.emergencyFloor-f.emergencyCash);
    const monthlyIncome=sum(a.takeHome,includeTemporary?a.partnerTemporary:0);
    const base=sum(monthlyIncome,a.baselineExpenses===null?null:-a.baselineExpenses,a.childcare===null?null:-a.childcare,a.annualObligations===null?null:-a.annualObligations/12,a.childAccidentAnnual===null?null:-a.childAccidentAnnual/12,-Math.max(0,Number(extra)||0));
    const scenarios=[
      ['Conservative',round(sum(base,a.childcareStress===null?null:-a.childcareStress))],
      ['Realistic',round(base)],
      ['Optimistic',round(sum(base,a.instalmentsEnding))]
    ];
    const retirement=[55,58,60].map(age=>{
      const bridgeYears=a.payoutAge===null?null:Math.max(0,a.payoutAge-age);
      const target=bridgeYears===null||a.retirementMonthly===null?null:round(bridgeYears*a.retirementMonthly*12);
      return {age,bridgeYears,target};
    });
    return {own:round(own),partner:round(partner),cpf:round(cpf),equity:round(equity),netWorth:round(netWorth),emergencyGap:round(emergencyGap),monthlyIncome:round(monthlyIncome),scenarios,retirement};
  }
  function decode(values){
    const [marker,payload]=values?.[0]||[];
    if(!marker&&!payload)return null;
    if(marker!==MARKER||!payload)throw Error('An unrecognised roadmap record exists; no data was overwritten.');
    const envelope=JSON.parse(String(payload));
    if(!Number.isInteger(envelope.revision)||envelope.revision<1)throw Error('Invalid saved roadmap revision.');
    validate(envelope.plan);return envelope;
  }
  function encode(plan,current,expected){
    if((current?.revision||0)!==expected)throw Error('The roadmap changed on another device. Reload before saving.');
    validate(plan);
    return [[MARKER,JSON.stringify({revision:expected+1,plan})]];
  }
  const api={MARKER,validate,calculate,decode,encode};
  if(typeof module!=='undefined'&&module.exports)module.exports=api;else root.RoadmapEngine=api;
})(typeof window==='undefined'?globalThis:window);
