(function(root) {
  function parse(value) {
    if (!value) { const year=+FinPropertyTax.today().slice(0,4);return {version:1,revision:0,activeYear:year,linkedName:'',years:{[year]:FinPropertyTax.newRecord(year)}}; }
    const state = JSON.parse(String(value));
    if (state.version !== 1 || !state.years?.[state.activeYear]) throw new Error('The saved tax record cannot be read. No data was changed.');
    const active = state.years[state.activeYear];
    if (!active.paymentYear && state.years[state.activeYear - 1]?.paid) active.paymentYear = Number(active.year);
    return state;
  }
  function paymentYear(record, today) {
    if (record.paymentYear) return record.paymentYear;
    return Math.min(Number(record.year), Number(today.slice(0,4)));
  }
  function prepare(state, rows, paid, today) {
    let next = JSON.parse(JSON.stringify(state));
    const record = next.years[next.activeYear];
    if (state.annualDecember) {
      record.paymentYear = paymentYear(record,today);
      record.dueOverride = record.paymentYear + '-12-31';
    }
    FinPropertyTax.calculate(record);
    if (record.dueOverride) FinPropertyTax.dueDate(record.dueOverride);
    const due = FinPropertyTax.deadline(record);
    if (record.billDate && due && due < record.billDate) throw new Error('Payment deadline must not be before the bill date.');
    let index = next.linkedName ? rows.findIndex(row => String(row[0] || '').trim() === next.linkedName) : -1;
    if (next.linkedName && index < 0) throw new Error('The linked goal was renamed or removed. Reload and select a goal.');
    if (index < 0) index = rows.findIndex(row => !String(row[0] || '').trim());
    if (index < 0) throw new Error('All 19 goal slots are in use. Free a slot before linking Property Tax.');
    let goal = Array.from({length:11}, (_,i) => rows[index]?.[i] ?? '');
    if (state.annualDecember && next.linkedName === FinPropertyTax.goalName(record.year)) {
      next.linkedName = FinPropertyTax.goalName(record.paymentYear);
    }
    if (paid) {
      record.goalSnapshot = goal;
      next = FinPropertyTax.completeYear(next,today);
      if (state.annualDecember) {
        const following = next.years[next.activeYear];
        following.actual = next.years[record.year].finalEstimate;
        following.paymentYear = record.paymentYear + 1;
        following.dueOverride = following.paymentYear + '-12-31';
      }
      next.linkedName = FinPropertyTax.goalName(next.years[next.activeYear].paymentYear || next.activeYear);
      goal = [next.linkedName,0,0,0,today,'','Critical','','#2563eb',0,1];
    } else if (!next.linkedName) {
      next.linkedName = FinPropertyTax.goalName(next.years[next.activeYear].paymentYear || next.activeYear);
      goal = [next.linkedName,0,0,0,today,'','Critical','','#2563eb',0,1];
    }
    if (rows.some((row,i) => i !== index && String(row[0] || '').trim() === next.linkedName)) throw new Error('A goal with this tax year name already exists. Select it instead.');
    const active = next.years[next.activeYear];
    goal[0] = next.linkedName;
    goal[1] = FinPropertyTax.calculate(active).netTax;
    goal[5] = FinPropertyTax.deadline(active);
    goal[7] = 'Managed by Property Tax. '+(FinPropertyTax.calculate(active).provisional?'Provisional savings target copied from previous bill; update AV or actual bill.':'Review estimate against your IRAS bill.');
    if (state.annualDecember) goal[7] = 'Annual property tax. Repeats every December.';
    goal[9] = 0;
    next.revision = Number(state.revision || 0) + 1;
    return {state:next,index,goal};
  }
  async function save(state, expectedRevision, paid, account) {
    const live = await readBudgetSetupRange('S2:AM20');
    const rows = Array.from({length:19},(_,i) => live.values?.[i]?.slice(0,11) || []);
    const current = parse(live.values?.[0]?.[20]);
    if (current.pendingGoal) throw new Error('A previous tax save needs recovery. Reload the Tax page first.');
    const personal=JSON.parse(live.values?.[0]?.[18]||'{}'), insurance=JSON.parse(live.values?.[0]?.[19]||'{}');
    if(personal.pendingGoal||insurance.pending)throw Error('Recover the other managed goal save first.');
    if (state.annualDecember && !state.linkedName) {
      const year = paymentYear(state.years[state.activeYear],FinPropertyTax.today());
      const existing = rows.find(row => row[0] === FinPropertyTax.goalName(year));
      if (existing) state.linkedName = existing[0];
    }
    if(state.linkedName&&(state.linkedName===personal.linkedName||state.linkedName===insurance.linkedName))throw Error('That goal is already managed by Tax or Insurance.');
    if (Number(current.revision || 0) !== Number(expectedRevision || 0)) throw new Error('Tax settings changed in another page. Reload before saving.');
    const today = FinPropertyTax.today();
    let transaction;
    if (paid && state.annualDecember) {
      const accounts = await readBudgetSetupRange('J2:J30');
      if (!account || !accounts.values.some(row => String(row[0] || '').trim() === account)) throw Error('Choose a payment account.');
      const record = state.years[state.activeYear];
      const year = paymentYear(record,today);
      if (year > Number(today.slice(0,4))) throw Error('The next annual payment opens in ' + year + '.');
      const amount = FinPropertyTax.calculate(record).netTax;
      if (!(amount > 0)) throw Error('Enter a positive bill amount.');
      const name = state.linkedName && state.linkedName !== FinPropertyTax.goalName(record.year) ? state.linkedName : FinPropertyTax.goalName(year);
      transaction = [today,'Property tax ' + year + ' [' + crypto.randomUUID() + ']',amount,'Saving Goals','Goal: ' + name,account,'','','',''];
    }
    const result = prepare(state,rows,paid,today);
    // Metadata is authoritative; a retry repairs a partially completed goal update.
    result.state.pendingGoal = {index:result.index,values:result.goal,previous:rows[result.index]};
    if (transaction) {
      result.state.years[state.activeYear].account = account;
      result.state.pendingGoal.transaction = transaction;
      await writeBudgetSetupRange('AM2',[[JSON.stringify(result.state)]]);
      return recover();
    }
    const completed = JSON.parse(JSON.stringify(result.state));
    delete completed.pendingGoal;
    await writeExcelRanges([
      {sheetName:'Budget Setup',rangeAddress:'AM2',values:[[JSON.stringify(result.state)]]},
      {sheetName:'Budget Setup',rangeAddress:`S${result.index+2}:AC${result.index+2}`,values:[result.goal]},
      {sheetName:'Budget Setup',rangeAddress:'AM2',values:[[JSON.stringify(completed)]]}
    ]);
    return completed;
  }
  async function recover() {
    const live = await readBudgetSetupRange('S2:AM20');
    const state = parse(live.values?.[0]?.[20]);
    const pending = state.pendingGoal;
    if (!pending) return state;
    const equal = (a,b) => Array.from({length:11},(_,i) => String(a?.[i] ?? '')).join('\u001f') === Array.from({length:11},(_,i) => String(b?.[i] ?? '')).join('\u001f');
    const row = live.values?.[pending.index];
    if (!equal(row,pending.previous) && !equal(row,pending.values)) throw new Error('The goal changed during an interrupted tax save. No goal was overwritten. Resolve the conflicting goal before retrying.');
    if (pending.transaction) {
      const book = XLSX.read(await downloadExcelFile(true),{type:'array'});
      const sheet = book.Sheets[CONFIG.sheetName];
      if (!sheet) throw Error('Transaction sheet missing.');
      const entries = XLSX.utils.sheet_to_json(sheet,{header:1});
      if (!entries.some(entry => entry[1] === pending.transaction[1])) {
        const target = XLSX.utils.decode_range(sheet['!ref'] || 'A1').e.r + 2;
        const address = 'A' + target + ':J' + target;
        const fresh = await readExcelRange(CONFIG.sheetName,address);
        if (fresh.values?.[0]?.some(v => v !== '' && v != null)) throw Error('Transaction list changed. Reload to finish recording payment.');
        await writeExcelRange(CONFIG.sheetName,address,[pending.transaction]);
      }
    }
    delete state.pendingGoal;
    await writeExcelRanges([
      {sheetName:'Budget Setup',rangeAddress:`S${pending.index+2}:AC${pending.index+2}`,values:[pending.values]},
      {sheetName:'Budget Setup',rangeAddress:'AM2',values:[[JSON.stringify(state)]]}
    ]);
    return state;
  }
  const exclusive = action => root.navigator?.locks
    ? root.navigator.locks.request('fintrack-property-tax',action) : action();
  root.FinPropertyTaxStore = {parse,prepare,paymentYear,
    save: (...args) => exclusive(() => save(...args)),
    recover: () => exclusive(recover)
  };
})(typeof window === 'undefined' ? globalThis : window);
