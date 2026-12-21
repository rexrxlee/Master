// Shared cash protections for Budget and Goals. All amounts use integer cents.
const CashRules = (() => {
  const key=v=>String(v??'').trim().toLowerCase();
  const cents=v=>Math.round((Number(String(v??0).replace(/[$,]/g,''))||0)*100);
  function cardDebt(accounts,transactions,parseDate) {
    const savings=new Set(accounts.filter(a=>key(a.type||'Savings')==='savings').map(a=>key(a.name)));
    const configured=accounts.filter(a=>key(a.type)==='credit card').map(a=>key(a.name));
    const names=[...new Set(transactions.map(r=>key(r.Account)).filter(Boolean))].filter(n=>configured.length?configured.includes(n):!savings.has(n));
    return names.reduce((total,name)=>{
      const rows=transactions.filter(r=>key(r.Account)===name), opening=rows.find(r=>key(r.Transaction)==='opening balance');
      const date=opening?parseDate(opening.Date):null;
      let owed=opening?cents(opening.Amount):0;
      for(const r of rows){
        if(key(r.Transaction)==='opening balance')continue;
        if(date){const d=parseDate(r.Date);if(!d||d<date)continue;}
        const main=key(r['Main Category']),sub=key(r['Sub Category']),amount=cents(r.Amount);
        if(main==='income')owed-=Math.abs(amount);
        else if(main==='transfer'){
          if(['transfer in','cc payment in'].includes(sub))owed-=Math.abs(amount);
          else if(['transfer out','cc payment out'].includes(sub))owed+=Math.abs(amount);
        } else owed+=amount;
      }
      // A credit on one card cannot settle a different card's debt.
      return total+Math.max(0,owed);
    },0)/100;
  }
  function protectsBill(account,selected,accounts) {
    if(!key(account))return true; // Unknown funding must not silently release cash.
    return selected.some(n=>key(n)===key(account)) || accounts.some(a=>key(a.name)===key(account)&&key(a.type)==='credit card');
  }
  // Reserve bills funded by selected cash accounts or credit cards; protect unknown funding.
  function billReserve(rows,selected,accounts){return rows.reduce((sum,r)=>sum+(protectsBill(r.fundingAccount,selected,accounts)?Math.max(0,cents(r.balance)):0),0)/100;}
  function budgetMonth(date=new Date()){return date.getFullYear()+'-'+String(date.getMonth()+1).padStart(2,'0');}
  function activeBudget(row,date=new Date()){
    const end=row.endDate?new Date(row.endDate+"T23:59:59"):null;
    return !end||Number.isNaN(+end)||end>=new Date(date.getFullYear(),date.getMonth(),1);
  }
  function budgetAmount(row,date=new Date()){
    if(!activeBudget(row,date))return 0;
    const value=row.monthOverrides?.[budgetMonth(date)];
    return value!==undefined&&value!==null&&value!==''&&Number.isFinite(Number(value))&&Number(value)>=0?Number(value):Math.max(0,Number(row.allocated)||0);
  }
  function planningTotal(cash,claims){return (cents(cash)+cents(claims))/100;}

  function monthlyReserve(rows){return Math.max(0,rows.reduce((sum,r)=>sum+cents(r.balance),0))/100;}
  function pendingClaims(rows){
    return rows.reduce((sum,r)=>{
      const field=n=>r[Object.keys(r).find(k=>key(k).replace(/[^a-z]/g,'')===n)];
      if(key(field('claimstatus'))!=='pending')return sum;
      const amount=Math.abs(cents(field('amount'))),claim=Math.abs(cents(field('claimamount')));
      return sum+Math.min(amount,claim||amount);
    },0)/100;
  }
  function fundingAccounts(value,accounts){
    const selected=new Set(String(value??'').split('|').map(key).filter(Boolean));
    return accounts.filter(a=>key(a.type||'Savings')==='savings'&&selected.has(key(a.name))).map(a=>String(a.name).trim());
  }
  // Future-dated expenses are already included in account balances. Reserve only
  // the unpaid part of those months' budgets, just as for the current month.
  function futureSpending(rows,parseDate,expenseImpact,today=new Date()){
    const months=new Map(),current=budgetMonth(today);
    for(const row of rows){
      const type=key(row["Main Category"]);
      if(type!=="bills"&&type!=="monthly expenses")continue;
      const date=parseDate(row.Date);
      if(!date||budgetMonth(date)<=current)continue;
      const month=budgetMonth(date),category=key(row["Sub Category"]);
      if(!months.has(month))months.set(month,new Map());
      const map=months.get(month),id=type+"|"+category;
      map.set(id,(map.get(id)||0)+cents(expenseImpact(row)));
    }
    return months;
  }
  function futureBudget(monthDate,bills,monthly,selected,accounts,spending){
    const active=row=>activeBudget(row,monthDate);
    const booked=spending?.get(budgetMonth(monthDate))||new Map();
    const build=(rows,type)=>{
      const grouped=new Map();
      for(const row of rows){
        const category=key(row.category);
        if(!grouped.has(category))grouped.set(category,{...row,allocated:0});
        grouped.get(category).allocated+=budgetAmount(row,monthDate);
      }
      const result=[...grouped.values()].map(row=>{
        const spent=(booked.get(type+"|"+key(row.category))||0)/100;
        return {...row,spent,balance:(cents(row.allocated)-cents(spent))/100};
      });
      // Unbudgeted monthly expenses still consume the shared monthly pot.
      if(type==="monthly expenses")for(const [id,spent] of booked){
        if(!id.startsWith(type+"|"))continue;
        const category=id.slice(type.length+1);
        if(!grouped.has(category))result.push({category:category||"(Uncategorised)",allocated:0,spent:spent/100,balance:-spent/100});
      }
      return result;
    };
    const billRows=build(bills.filter(active).filter(r=>protectsBill(r.fundingAccount,selected,accounts)),"bills");
    const monthlyRows=build(monthly.filter(active),"monthly expenses");
    const total=planningTotal(billRows.reduce((sum,r)=>sum+Math.max(0,cents(r.balance)),0)/100,monthlyReserve(monthlyRows));
    return {bills:billRows,monthly:monthlyRows,total};
  }
  function futureSalaryHold(rows,selected,parseDate,isSalary,budgetForMonth,today=new Date()){
    const names=new Set(selected.map(key)), months=new Map(), current=budgetMonth(today);
    for(const row of rows){
      const date=parseDate(row.Date), amount=cents(row.Amount);
      if(!date||budgetMonth(date)<=current||!names.has(key(row.Account))||!isSalary(row)||amount<=0)continue;
      const month=budgetMonth(date);months.set(month,(months.get(month)||0)+amount);
    }
    const details=[...months].sort(([a],[b])=>a.localeCompare(b)).map(([monthKey,amount])=>{
      const [year,month]=monthKey.split('-').map(Number);
      const budget=Math.max(0,cents(budgetForMonth(new Date(year,month-1,1))));
      const reserve=Math.min(amount,budget)/100;
      return {monthKey,futureSalary:amount/100,budgetForMonth:budget/100,budgetReserve:reserve,reserve};
    });
    return {details,total:details.reduce((sum,r)=>sum+cents(r.reserve),0)/100,futureSalary:[...months.values()].reduce((a,b)=>a+b,0)/100};
  }
  function cashPosition(savings,debt,bills,monthly,hold){
    const before=cents(savings)-cents(debt)-cents(bills)-cents(monthly)-cents(hold.total);
    let remaining=Math.max(0,before);
    const buckets=hold.details.map(r=>{
      const surplus=Math.max(0,cents(r.futureSalary)-cents(r.budgetReserve??r.reserve));
      const bucket=Math.min(surplus,remaining);remaining-=bucket;
      return {...r,surplus:surplus/100,goalBucket:bucket/100};
    });
    return {before:before/100,shortfall:Math.max(0,-before)/100,afterBudget:Math.max(0,before)/100,buckets,bucketTotal:(Math.max(0,before)-remaining)/100,cash:remaining/100};
  }
  function isSalary(row){return key(row["Main Category"])==="income"&&(key(row["Sub Category"])==="salary"||(!key(row["Sub Category"])&&key(row.Transaction)==="salary"));}
  return {activeBudget,isSalary,fundingAccounts,futureSpending,futureBudget,futureSalaryHold,cashPosition,budgetMonth,budgetAmount,planningTotal,cents,cardDebt,protectsBill,billReserve,monthlyReserve,pendingClaims};
})();
