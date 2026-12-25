let budgetAccountTypes = [];
let budgetTransactions = [];
let budgetCashflowAdjustments = [];
let billsBudget = [];
let monthlyBudget = [];
let budgetAutoSaveTimer = null;
let budgetAutoSaveInFlight = false;
let budgetEditRevision = 0;
let budgetSetupDirty = false;
let extraAllowanceAccounts = [];
let fundingSelectionDirty = false;
let fundingSelectionRevision = 0;

const BUDGET_SHEET = "Budget Setup";
const BUDGET_PROJECTION_STORAGE_KEY = "fintrackBudgetProjectionAssumptions";
const BUDGET_PROJECTION_RATE_LEVELS = {
  low: { label: "Low", multiplier: 0.65 },
  medium: { label: "Med", multiplier: 1 },
  high: { label: "High", multiplier: 1.35 }
};
let budgetProjectionAssumptions = loadBudgetProjectionAssumptions();

async function loadBudgetPage(forceRefresh = false) {
  try {
    clearOutput();

    log("Downloading Excel file...");
    const arrayBuffer = await downloadExcelFile(forceRefresh);

    const workbook = XLSX.read(arrayBuffer, { type: "array" });

    const transactionSheet = workbook.Sheets[CONFIG.sheetName];
    const budgetSheet = workbook.Sheets[BUDGET_SHEET];

    if (!transactionSheet) throw new Error("Sheet not found: " + CONFIG.sheetName);
    if (!budgetSheet)      throw new Error("Sheet not found: " + BUDGET_SHEET);

    budgetTransactions = readTransactionSheet(transactionSheet);
    budgetCashflowAdjustments=CashRules.adjustmentRows(budgetSheet.AF2?.v);
    billsBudget        = readBudgetSection(budgetSheet, "A2:B21", "Bills");
    monthlyBudget      = readBudgetSection(budgetSheet, "F2:G13", "Monthly Expenses");
    applyBudgetFundingMap(budgetSheet);
    accountsList       = readAccountsSection(budgetSheet, "J2:J10");
    budgetAccountTypes = XLSX.utils.sheet_to_json(budgetSheet, {header: 1, range: "J2:K10"}).map(row => ({name: row[0], type: row[1]}));

    extraAllowanceAccounts = CashRules.fundingAccounts(budgetSheet["AD2"]?.v,budgetAccountTypes);
    fundingSelectionDirty = false;
    renderBudget();
    log("Budget page loaded.");
  } catch (err) {
    log("ERROR: " + err.message);
    alert(err.message);
    console.error(err);
  }
}

function clean(value) {
  return String(value ?? "").trim();
}

function loadBudgetProjectionAssumptions() {
  try {
    const saved = JSON.parse(localStorage.getItem(BUDGET_PROJECTION_STORAGE_KEY) || "{}");
    return saved && typeof saved === "object" ? saved : {};
  } catch (err) {
    console.warn("Projection assumptions could not be loaded.", err);
    return {};
  }
}

function saveBudgetProjectionAssumptions() {
  try {
    localStorage.setItem(BUDGET_PROJECTION_STORAGE_KEY, JSON.stringify(budgetProjectionAssumptions));
  } catch (err) {
    console.warn("Projection assumptions could not be saved.", err);
  }
}

function getBudgetProjectionAssumption(category) {
  const key = budgetCategoryKey(category);
  const saved = budgetProjectionAssumptions[key] || {};
  const rate = BUDGET_PROJECTION_RATE_LEVELS[saved.rate] ? saved.rate : "medium";
  return {
    includeFuture: saved.includeFuture !== false,
    rate
  };
}

function updateProjectionInclude(encodedKey, checked) {
  const key = decodeURIComponent(encodedKey);
  const saved = budgetProjectionAssumptions[key] || {};
  budgetProjectionAssumptions[key] = {
    ...saved,
    includeFuture: Boolean(checked),
    rate: BUDGET_PROJECTION_RATE_LEVELS[saved.rate] ? saved.rate : "medium"
  };
  saveBudgetProjectionAssumptions();
  renderBudgetProjectionPanel(monthlyBudget.map(item => computeBudgetRow(item)));
}

function updateProjectionRate(encodedKey, rate) {
  if (!BUDGET_PROJECTION_RATE_LEVELS[rate]) return;
  const key = decodeURIComponent(encodedKey);
  const saved = budgetProjectionAssumptions[key] || {};
  budgetProjectionAssumptions[key] = {
    ...saved,
    includeFuture: saved.includeFuture !== false,
    rate
  };
  saveBudgetProjectionAssumptions();
  renderBudgetProjectionPanel(monthlyBudget.map(item => computeBudgetRow(item)));
}

function readTransactionSheet(sheet) {
  const rows = XLSX.utils.sheet_to_json(sheet, { header: 1, blankrows: false });
  const headers = rows[0].map(h => clean(h));
  const canonicalHeaders = [
    "Date",
    "Transaction",
    "Amount",
    "Main Category",
    "Sub Category",
    "Account",
    "Claimable",
    "Claim Status",
    "Claim Amount",
    "Claim Account"
  ];

  return rows.slice(1).map(row => {
    const obj = {};
    headers.forEach((header, index) => { if (header) obj[header] = row[index]; });
    canonicalHeaders.forEach((header, index) => {
      if (obj[header] === undefined && row[index] !== undefined) obj[header] = row[index];
    });
    return obj;
  });
}

function readBudgetSection(sheet, range, type) {
  const rows = XLSX.utils.sheet_to_json(sheet, { header: 1, range, blankrows: false });
  return rows
    .map(row => ({ type, category: clean(row[0]), allocated: toNumber(row[1]) }))
    .filter(item => item.category !== "");
}

function budgetFundingKey(type, category) {
  return clean(type).toLowerCase() + "|" + clean(category).toLowerCase();
}

function applyBudgetFundingMap(sheet) {
  let map = {};
  try { map = JSON.parse(String(sheet["AE2"]?.v || "{}")); } catch (_) {}
  [...billsBudget, ...monthlyBudget].forEach(item => {
    const saved = map[budgetFundingKey(item.type, item.category)];
    if (saved && typeof saved === "object") {
      item.fundingAccount = clean(saved.fundingAccount || "");
      item.endDate = clean(saved.endDate || "");
      item.monthOverrides = saved.monthOverrides || {};
    } else {
      // Backwards compatibility with the original account-only string format.
      item.fundingAccount = clean(saved || "");
      item.endDate = "";
    }
  });
}

function updateBudgetMonthOverride(type,index,value){
  const item=(type==='Bills'?billsBudget:monthlyBudget)[index],month=CashRules.budgetMonth();
  if(!item.monthOverrides)item.monthOverrides={};
  if(value==='')delete item.monthOverrides[month];
  else {const amount=Number(value);if(!Number.isFinite(amount)||amount<0){alert('Enter a non-negative amount, or clear to use the regular budget.');renderBudget();return;}item.monthOverrides[month]=amount;}
  renderBudget();markBudgetSetupDirty();
}

function updateBudgetEndDate(type, index, value) {
  (type === "Bills" ? billsBudget : monthlyBudget)[index].endDate = clean(value);
  renderBudget();
  markBudgetSetupDirty();
}

function updateBudgetFundingAccount(type, index, value) {
  (type === "Bills" ? billsBudget : monthlyBudget)[index].fundingAccount = clean(value);
  renderBudget();
  markBudgetSetupDirty();
}

function renderBudgetFundingOptions(selected) {
  const names = (budgetAccountTypes || []).map(a => clean(a.name)).filter(Boolean);
  return ['<option value="">Select account…</option>']
    .concat(names.map(name => `<option value="${escapeHtml(name)}" ${accountKey(name) === accountKey(selected) ? "selected" : ""}>${escapeHtml(name)}</option>`))
    .join("");
}

function accountKey(name) { return clean(name).toLowerCase().replace(/\s+/g, " "); }
function fieldKey(value) { return clean(value).toLowerCase().replace(/[^a-z0-9]/g, ""); }


function addBudgetItem() {
  const type      = document.getElementById("budgetType").value;
  const category  = clean(document.getElementById("subCategoryInput").value);
  const allocated = Number(document.getElementById("allocatedInput").value);

  if (!category || isNaN(allocated)) { alert("Please enter Sub Category and Allocated."); return; }

  const list = type === "Bills" ? billsBudget : monthlyBudget;
  const maxRows = type === "Bills" ? 20 : 12;
  if (list.some(item=>budgetCategoryKey(item.category)===budgetCategoryKey(category))) { alert("This subcategory already exists in this section."); return; }
  if (allocated<0) { alert("Budget amounts must be non-negative."); return; }
  if (list.length >= maxRows) { alert(`Maximum ${maxRows} rows allowed for this section.`); return; }

  list.push({ type, category, allocated, fundingAccount: "", endDate: "" });
  document.getElementById("subCategoryInput").value = "";
  document.getElementById("allocatedInput").value   = "";
  renderBudget();
  markBudgetSetupDirty();
}

function deleteBudgetItem(type, index) {
  const list = type === "Bills" ? billsBudget : monthlyBudget;
  const [removed] = list.splice(index, 1);
  if (type === "Monthly Expenses" && removed) {
    delete budgetProjectionAssumptions[budgetCategoryKey(removed.category)];
    saveBudgetProjectionAssumptions();
  }
  renderBudget();
  markBudgetSetupDirty();
}

function updateBudgetCategory(type, index, value) {
  const list = type === "Bills" ? billsBudget : monthlyBudget;
  const oldKey = budgetCategoryKey(list[index].category);
  const category = clean(value);
  if(!category||list.some((item,i)=>i!==index&&budgetCategoryKey(item.category)===budgetCategoryKey(category))){alert("Use a unique, non-empty subcategory.");renderBudget();return;}
  list[index].category = category;
  if (type === "Monthly Expenses") {
    const newKey = budgetCategoryKey(category);
    if (oldKey && oldKey !== newKey && budgetProjectionAssumptions[oldKey]) {
      if (newKey && !budgetProjectionAssumptions[newKey]) {
        budgetProjectionAssumptions[newKey] = budgetProjectionAssumptions[oldKey];
      }
      delete budgetProjectionAssumptions[oldKey];
      saveBudgetProjectionAssumptions();
    }
  }
  renderBudget();
  markBudgetSetupDirty();
}

function updateBudgetAllocated(type, index, value) {
  const allocated=Number(value);
  if(!Number.isFinite(allocated)||allocated<0){alert("Budget amounts must be non-negative.");renderBudget();return;}
  (type === "Bills" ? billsBudget : monthlyBudget)[index].allocated = allocated;
  renderBudget();
  markBudgetSetupDirty();
}

function renderBudget() {
  const computedBills   = computeBudgetSectionRows(billsBudget, "Bills");
  const computedMonthly = computeBudgetSectionRows(monthlyBudget, "Monthly Expenses");

  renderBudgetTable("billsTable",   "Bills",            computedBills);
  renderBudgetTable("monthlyTable", "Monthly Expenses", computedMonthly);
  updateBudgetCards(computedBills, computedMonthly);
  renderBudgetVisualPanel(computedBills, computedMonthly);
  renderBudgetProjectionPanel(computedMonthly);
  renderBudgetPressurePanel(computedBills, computedMonthly);
  renderCashLeftPanel();
}

function renderCashLeftPanel() {
  const el = document.getElementById("cashLeftPanel");
  if (!el) return;
  const funding = getExtraAllowanceFundingPosition();
  const accountRows = funding.accounts.length
    ? funding.accounts.map(account => `
        <label class="extra-allowance-account">
          <input type="checkbox" ${account.selected ? "checked" : ""} onchange="toggleExtraAllowanceAccount('${encodeURIComponent(account.name)}', this.checked)">
          <span>${escapeHtml(account.name)}</span>
          <strong>${formatCurrency(account.balance)}</strong>
        </label>`).join("")
    : `<p class="extra-allowance-empty">Add Savings accounts in Accounts & Setup first.</p>`;
  const impactClass = funding.cashLeft > 0 ? "ok" : "danger";
  const impactTitle = funding.cashLeft > 0 ? "Cash left" : "No cash left";
  const protectedText = funding.futureSalaryReceived
    ? "card payments, current bills, remaining monthly expenses, and future-month budgets"
    : "card payments, current bills, and remaining monthly expenses";
  const impactText = funding.cashLeft > 0
    ? `${formatCurrency(funding.cashLeft)} remains after protecting ${protectedText}.`
    : `Selected accounts are fully used after protecting ${protectedText}.`;
  el.innerHTML = `
    <div class="extra-allowance-card">
      <div class="extra-allowance-funding">
        <div class="extra-allowance-funding-head">
          <div>
            <strong>Cash left</strong>
            <p>Cash after card debt and protected budgets, before scheduled cashflow commitments. Pending claims are excluded from cash until received. Selected funding accounts are shared with Goals.</p>
          </div>
        </div>
        <div class="extra-allowance-account-list">${accountRows}</div>
      </div>
      <div class="extra-allowance-impact ${impactClass}">
        <strong>${impactTitle}</strong>
        <p>${impactText}</p>
        <div>
          <span>Selected account cash <b>${formatCurrency(funding.available)}</b></span>
          <span>Credit card owed <b>-${formatCurrency(funding.creditCardOwed)}</b></span>
          <span>Unpaid bills funded outside selected accounts (not deducted) <b>${formatCurrency(funding.externallyFundedBills)}</b></span>
          <span>Current bills protected <b>-${formatCurrency(funding.currentBillsProtected)}</b></span>
          <span>Monthly expenses left protected <b>-${formatCurrency(funding.monthlyExpensesProtected)}</b></span>
          <span>Future salary budgets protected <b>-${formatCurrency(funding.nextMonthBudgetBlock)}</b></span>
          <span>Cash before cashflow commitments (including early savings) <b>${formatCurrency(funding.cashLeft)}</b></span>
          <span>Of which: current-month cash <b>${formatCurrency(funding.currentMonthCash)}</b></span>
          ${funding.futureSalaryBuckets.map(b=>`<span>Of which: ${escapeHtml(b.monthKey)} savings received early <b>${formatCurrency(b.goalBucket)}</b></span>`).join("")}
          <span>Goal funds before cashflow commitments (including claims) <b>${formatCurrency(CashRules.planningTotal(funding.cashLeft,funding.claimsComingBack))}</b></span>
          ${funding.cashflow.rows.filter(r=>r.reserved>.005).map(r=>`<span>${escapeHtml(r.monthKey)} · ${escapeHtml(r.label)} (reserved) <b>-${formatCurrency(r.reserved)}</b></span>`).join("")}
          <span>Assignable cash after cashflow commitments <b>${formatCurrency(funding.cashLeft-funding.cashflow.cashReserved)}</b></span>
          <span>Assignable goal funds including claims <b>${formatCurrency(funding.assignableGoalFunds)}</b></span>
          <span>Pending claims (not cash) <b>${formatCurrency(funding.claimsComingBack)}</b></span>

        </div>
      </div>
    </div>`;
}

function toggleExtraAllowanceAccount(encodedName, checked) {
  const name = decodeURIComponent(encodedName);
  if (checked) {
    if (!extraAllowanceAccounts.some(account => accountKey(account) === accountKey(name))) {
      extraAllowanceAccounts.push(name);
    }
  } else {
    extraAllowanceAccounts = extraAllowanceAccounts.filter(account => accountKey(account) !== accountKey(name));
  }
  fundingSelectionDirty = true;
  fundingSelectionRevision++;
  renderBudget();
  markBudgetSetupDirty();
}

function getExtraAllowanceFundingPosition() {
  const balances = computeBudgetAccountBalances();
  const selectedKeys = new Set(extraAllowanceAccounts.map(accountKey));
  const savingsAccounts = (budgetAccountTypes || [])
    .filter(account => clean(account.name) && clean(account.type || "Savings").toLowerCase() === "savings")
    .map(account => {
      const balance = balances[account.name] || 0;
      const selected = selectedKeys.has(accountKey(account.name));
      return { name: account.name, balance, selected };
    });
  const selected = savingsAccounts.filter(account => account.selected);
  const available = selected.reduce((sum, account) => sum + account.balance, 0);
  const selectedAccountNames = selected.map(account => account.name);
  const creditCardOwed = computeBudgetCreditCardOwed();
  const currentBillsProtected = computeCurrentBillsProtected(selectedAccountNames);
  const externallyFundedBills = Math.max(0, computeBudgetSectionRows(billsBudget,"Bills").reduce((sum,row)=>sum+Math.max(0,CashRules.cents(row.balance)),0)/100-currentBillsProtected);
  const futureSpending=CashRules.futureSpending(budgetTransactions,parseBudgetDate,getBudgetImpactAmount);
  const hold = CashRules.futureSalaryHold(budgetTransactions,selectedAccountNames,parseBudgetDate,row=>isBudgetSalaryIncomeRow(row)&&!isBusinessTransaction(row,budgetAccountTypes),
    date=>CashRules.futureBudget(date,billsBudget,monthlyBudget,selectedAccountNames,budgetAccountTypes,futureSpending).total);
  const claimsComingBack = CashRules.pendingClaims(budgetTransactions);
  const monthlyExpensesProtected = CashRules.monthlyReserve(computeBudgetSectionRows(monthlyBudget, "Monthly Expenses"));
  const position = CashRules.cashPosition(available,creditCardOwed,currentBillsProtected,monthlyExpensesProtected,hold);
  const cashflow=CashRules.cashflowProtection(position.cash,claimsComingBack,position.buckets,budgetCashflowAdjustments);
  return { accounts: savingsAccounts, selected, available, creditCardOwed, currentBillsProtected, externallyFundedBills, futureSalaryReceived:hold.futureSalary>0, nextMonthBudgetBlock:hold.total, futureSalarySavings:position.bucketTotal, monthlyExpensesProtected, claimsComingBack, currentMonthCash:position.cash, futureSalaryBuckets:position.buckets, cashLeft:position.afterBudget, cashflow, assignableGoalFunds:cashflow.planning };
}

function computeCurrentBillsProtected(selectedAccountNames = []) {
  return CashRules.billReserve(computeBudgetSectionRows(billsBudget, "Bills"), selectedAccountNames, budgetAccountTypes);
}

function computeBudgetCreditCardOwed() {
  return CashRules.cardDebt(budgetAccountTypes, budgetTransactions, parseBudgetDate);
}

function isBudgetSalaryIncomeRow(row) {
  return CashRules.isSalary(row);
}

function computePendingClaimsForAccounts(accountNames = []) {
  if (!accountNames.length) return 0;
  const accountKeys = new Set(accountNames.map(accountKey));
  return budgetTransactions.reduce((sum, row) => {
    const status = clean(getBudgetRowValue(row, "Claim Status")).toLowerCase();
    if (status !== "pending") return sum;
    const claimAmount = getBudgetClaimAmount(row);
    if (claimAmount <= 0) return sum;
    const claimAccount = getBudgetClaimAccount(row);
    if (claimAccount && !accountKeys.has(accountKey(claimAccount))) return sum;
    return sum + claimAmount;
  }, 0);
}

function getBudgetRowValue(row, field) {
  const wanted = fieldKey(field);
  const key = Object.keys(row).find(k => fieldKey(k) === wanted);
  return key ? row[key] : "";
}

function getBudgetClaimAccount(row) {
  return clean(
    getBudgetRowValue(row, "Claim Account") ||
    getBudgetRowValue(row, "Claim Paid To") ||
    getBudgetRowValue(row, "Claim Paid") ||
    getBudgetRowValue(row, "Paid To")
  );
}

function getBudgetClaimAmount(row) {
  const expenseAmount = Math.abs(getSignedBudgetAmount(row["Amount"]));
  const storedClaimAmount = Math.abs(getSignedBudgetAmount(getBudgetRowValueStrict(row, "Claim Amount")));
  return Math.min(expenseAmount, storedClaimAmount > 0 ? storedClaimAmount : expenseAmount);
}

function getBudgetRowValueStrict(row, field) {
  const wanted = fieldKey(field);
  const key = Object.keys(row).find(k => fieldKey(k) === wanted);
  return key ? row[key] : "";
}

function computeBudgetAccountBalances() {
  const savingsNames = (budgetAccountTypes || [])
    .filter(account => clean(account.name) && clean(account.type || "Savings").toLowerCase() === "savings")
    .map(account => account.name);
  const balances = {};
  savingsNames.forEach(account => {
    const accountRows = budgetTransactions.filter(row => clean(row["Account"]) === account);
    const openingRow = accountRows.find(row => clean(row["Transaction"]) === "Opening Balance");
    const openingBalance = openingRow ? getSignedBudgetAmount(openingRow["Amount"]) : 0;
    const openingDate = openingRow ? parseBudgetDate(openingRow["Date"]) : null;
    const subsequent = accountRows.filter(row => {
      if (clean(row["Transaction"]) === "Opening Balance") return false;
      if (!openingDate) return true;
      const d = parseBudgetDate(row["Date"]);
      return d && d >= openingDate;
    });
    balances[account] = openingBalance + subsequent.reduce((sum, row) => sum + getBudgetAccountBalanceImpact(row), 0);
  });
  return balances;
}

function getBudgetAccountBalanceImpact(row) {
  const amount = Math.abs(getSignedBudgetAmount(row["Amount"]));
  const main = clean(row["Main Category"]).toLowerCase();
  const sub = clean(row["Sub Category"]).toLowerCase();
  if (main === "income") return amount;
  if (main === "transfer") {
    if (sub === "transfer in" || sub === "cc payment in") return amount;
    if (sub === "transfer out" || sub === "cc payment out") return -amount;
    return 0;
  }
  return -getSignedBudgetAmount(row["Amount"]);
}

function getSignedBudgetAmount(value) {
  if (typeof value === "number") return value;
  const n = Number(String(value).replace(/[$,]/g, "").trim());
  return isNaN(n) ? 0 : n;
}

function parsePipeList(value) {
  return String(value ?? "").split("|").map(item => item.trim()).filter(Boolean);
}

function computeBudgetRow(item) {
  const spent = calculateSpentForCurrentMonth(item.type, item.category);
  const allocated=CashRules.budgetAmount(item);
  return { ...item, baseAllocated:item.allocated, allocated, spent, balance: allocated - spent };
}

function computeBudgetSectionRows(items, type) {
  const rows = items.map(item => computeBudgetRow(item));
  const groups=new Map();
  rows.forEach(row=>{const k=budgetCategoryKey(row.category);if(!groups.has(k))groups.set(k,[]);groups.get(k).push(row);});
  for(const group of groups.values())if(group.length>1){
    let remaining=CashRules.cents(group[0].spent);
    group.forEach((row,i)=>{
      const used=i===group.length-1?remaining:Math.min(Math.max(0,remaining),Math.max(0,CashRules.cents(row.allocated)));
      remaining-=used;row.spent=used/100;row.balance=(CashRules.cents(row.allocated)-used)/100;
    });
  }
  const known = new Set(items.map(item => budgetCategoryKey(item.category)));
  budgetTransactions.forEach(transaction => {
    if (clean(transaction["Main Category"]).toLowerCase() !== type.toLowerCase()) return;
    const category = clean(transaction["Sub Category"]);
    const key = budgetCategoryKey(category);
    if (known.has(key)) return;
    known.add(key);
    const row = computeBudgetRow({ type, category, allocated: 0, isUnbudgeted: true });
    if (row.spent !== 0) rows.push(row);
  });
  return rows;
}

/**
 * Calculates spending for the current month.
 * Claimable rows count for the portion that cannot be reimbursed.
 * They still affect account/card balances elsewhere until the reimbursement arrives.
 */
function calculateSpentForCurrentMonth(mainCategory, subCategory) {
  const today        = new Date();
  const currentYear  = today.getFullYear();
  const currentMonth = today.getMonth();

  return budgetTransactions
    .filter(row => {
      const rowDate = parseBudgetDate(row["Date"]);
      if (!rowDate) return false;

      const isCurrentMonth =
        rowDate.getFullYear() === currentYear &&
        rowDate.getMonth()    === currentMonth;

      return isCurrentMonth && matchesBudgetCategory(row, mainCategory, subCategory);
    })
    .reduce((sum, row) => sum + getBudgetImpactAmount(row), 0);
}

function matchesBudgetCategory(row, mainCategory, subCategory) {
  return (
    clean(row["Main Category"]).toLowerCase() === clean(mainCategory).toLowerCase() &&
    clean(row["Sub Category"]).toLowerCase()  === clean(subCategory).toLowerCase()
  );
}

function renderBudgetTable(tableId, type, rows) {
  const table = document.getElementById(tableId);
  const isBills = type === "Bills";

  table.innerHTML = `
    <tr>
      <th>${type}</th>
      <th>Regular / month</th><th>This month only<br><small>Clears automatically next month</small></th>
      ${isBills ? `<th>Paid from</th><th>Ending date</th>` : ""}
      <th>Spent</th>
      <th>Balance</th>
      <th></th>
    </tr>`;

  let totalAllocated = 0, totalSpent = 0, totalBalance = 0;

  rows.forEach((row, index) => {
    totalAllocated += row.allocated;
    totalSpent     += row.spent;
    totalBalance   += row.balance;

    const tr = document.createElement("tr");
    if (row.isUnbudgeted) {
      tr.innerHTML = `<td data-label="${type}">${escapeHtml(row.category || "(Uncategorised)")} (unbudgeted)</td>
        <td data-label="Allocated">${formatCurrency(0)}</td><td></td>
        ${isBills ? "<td></td><td></td>" : ""}
        <td data-label="Spent">${formatCurrency(row.spent)}</td>
        <td data-label="Balance" style="color:var(--red)">${formatCurrency(row.balance)}</td><td></td>`;
      table.appendChild(tr);
      return;
    }
    tr.innerHTML = `
      <td data-label="${type}"><input value="${escapeHtml(row.category)}" onchange="updateBudgetCategory('${type}', ${index}, this.value)"></td>
      <td data-label="Allocated"><input type="number" step="0.01" value="${row.baseAllocated ?? row.allocated}" onchange="updateBudgetAllocated('${type}', ${index}, this.value)"></td>
      <td data-label="This month only"><input type="number" min="0" step="0.01" value="${row.monthOverrides?.[CashRules.budgetMonth()] ?? ''}" placeholder="Use regular" aria-label="This month only for ${escapeHtml(row.category)}" onchange="updateBudgetMonthOverride('${type}', ${index}, this.value)"><small>${CashRules.budgetMonth()} · effective ${formatCurrency(row.allocated)}</small></td>
      ${isBills ? `<td data-label="Paid from"><select onchange="updateBudgetFundingAccount('${type}', ${index}, this.value)">${renderBudgetFundingOptions(row.fundingAccount)}</select></td><td data-label="Ending date"><input type="date" value="${escapeHtml(row.endDate || "")}" onchange="updateBudgetEndDate('${type}', ${index}, this.value)" aria-label="Ending date for ${escapeHtml(row.category)}"></td>` : ""}
      <td data-label="Spent">${formatCurrency(row.spent)}</td>
      <td data-label="Balance" style="color:${row.balance < 0 ? '#c0392b' : 'inherit'}">${formatCurrency(row.balance)}</td>
      <td data-label=""><button type="button" onclick="deleteBudgetItem('${type}', ${index})">Delete</button></td>`;
    table.appendChild(tr);
  });

  const totalRow = document.createElement("tr");
  totalRow.className = "total-row";
  totalRow.innerHTML = `
    <td><strong>Total</strong></td>
    <td><strong>${formatCurrency(totalAllocated)} effective</strong></td><td></td>
    ${isBills ? `<td></td><td></td>` : ""}
    <td><strong>${formatCurrency(totalSpent)}</strong></td>
    <td style="color:${totalBalance < 0 ? '#c0392b' : 'inherit'}"><strong>${formatCurrency(totalBalance)}</strong></td>
    <td></td>`;
  table.appendChild(totalRow);
}

function renderBudgetVisualPanel(billsRows, monthlyRows) {
  const container = document.getElementById("budgetVisualPanel");
  if (!container) return;

  const allRows = [...billsRows, ...monthlyRows];
  const bills = summariseBudgetRows(billsRows);
  const monthly = summariseBudgetRows(monthlyRows);
  const total = summariseBudgetRows(allRows);
  const monthlyReservePlan = buildMonthlyReallocationPlan(monthly, {});
  const monthlyReserveMap = buildBillCoverageMap(monthlyReservePlan);
  container.innerHTML = `
    <div class="budget-visual-panel">
      <div class="bv-header">
        <div>
          <h2>Budget Visuals</h2>
          <p>Allocated, spent, balance left, and overspend by category.</p>
        </div>
      </div>
      <div class="bv-summary-grid">
        ${renderBudgetSummaryMeter("Total Budget", total)}
        ${renderBudgetSummaryMeter("Bills", bills)}
        ${renderBudgetSummaryMeter("Monthly Expenses", monthly)}
      </div>
      ${renderBudgetOverspendBanner(bills, monthly)}
      <div class="bv-legend">
        <span><i class="spent"></i> Spent inside budget</span>
        <span><i class="reserve"></i> Reserved</span>
        <span><i class="balance"></i> Balance left</span>
        <span><i class="over"></i> Overspent</span>
      </div>
      <div class="bv-section-grid">
        <div>
          <div class="bv-section-title">Bills</div>
          <div class="bv-rows">${renderBudgetVisualRows(billsRows)}</div>
        </div>
        <div>
          <div class="bv-section-title">Monthly Expenses</div>
          <div class="bv-rows">
            ${renderBudgetVisualRows(monthlyRows, monthlyReserveMap)}
          </div>
        </div>
      </div>
    </div>`;
}

function renderBudgetSummaryMeter(label, summary, reserved = 0) {
  const balanceClass = summary.balance < 0 ? "red" : "green";
  const reserveText = reserved > 0
    ? `<span class="bv-reserve-text">${formatCurrency(reserved)} reserved</span>`
    : "";
  return `
    <div class="bv-summary">
      <div class="bv-summary-top">
        <span class="bv-summary-label">${escapeHtml(label)}</span>
        <strong class="bv-summary-value ${balanceClass}">${formatCurrency(summary.balance)}</strong>
      </div>
      ${renderBudgetMeter(summary, reserved)}
      <div class="bv-summary-detail">
        <span>${formatCurrency(summary.spent)} spent</span>
        <span>${formatCurrency(summary.allocated)} allocated</span>
        ${reserveText}
      </div>
    </div>`;
}

function renderBudgetVisualRows(rows, reserveMap = {}) {
  if (!rows.length) return `<div class="bp-muted">No budget rows yet.</div>`;

  return [...rows]
    .map(row => ({ ...row, over: Math.max(0, row.spent - row.allocated) }))
    .sort((a, b) => b.over - a.over || (b.spent / Math.max(b.allocated, 1)) - (a.spent / Math.max(a.allocated, 1)))
    .map(row => {
      const reserved = Math.min(Math.max(0, reserveMap[budgetCategoryKey(row.category)] || 0), Math.max(0, row.balance));
      const freeBalance = Math.max(0, row.balance - reserved);
      const displayBalance = reserved > 0 ? freeBalance : row.balance;
      const balanceClass = displayBalance < 0 ? "red" : "green";
      const rowClass = row.balance < 0 ? "bv-row over" : "bv-row";
      const reserveDetail = reserved > 0
        ? `<span>${formatCurrency(reserved)} reserved · ${formatCurrency(freeBalance)} balance left</span>`
        : `<span>${formatCurrency(row.allocated)} allocated</span>`;
      return `
        <div class="${rowClass}">
          <div class="bv-row-top">
            <span class="bv-row-name">${escapeHtml(row.category)}</span>
            <strong class="bv-row-balance ${balanceClass}">${formatCurrency(displayBalance)}</strong>
          </div>
          ${renderBudgetMeter(row, reserved)}
          <div class="bv-row-detail">
            <span>${formatCurrency(row.spent)} spent</span>
            ${reserveDetail}
          </div>
        </div>`;
    }).join("");
}

function renderBudgetMeter(row, reserved = 0, options = {}) {
  const spentInside = Math.min(Math.max(0, row.spent), Math.max(0, row.allocated));
  const balanceLeft = Math.max(0, row.allocated - row.spent);
  const reserve = options.reserveBeyondBalance
    ? Math.max(0, reserved)
    : Math.min(Math.max(0, reserved), balanceLeft);
  const freeBalance = Math.max(0, balanceLeft - reserve);
  const overspent = options.hideOverWhenReserved ? 0 : Math.max(0, row.spent - row.allocated);
  const scale = Math.max(spentInside + reserve + freeBalance + overspent, row.allocated, row.spent, 1);
  const spentPct = (spentInside / scale) * 100;
  const reservePct = (reserve / scale) * 100;
  const balancePct = (freeBalance / scale) * 100;
  const overPct = (overspent / scale) * 100;
  const emptyClass = row.allocated <= 0 && row.spent <= 0 ? " empty" : "";

  return `
    <div class="bv-meter${emptyClass}" aria-label="${escapeHtml(row.category || "Budget")} budget meter">
      <span class="bv-seg spent" style="width:${spentPct.toFixed(2)}%;"></span>
      <span class="bv-seg reserve" style="width:${reservePct.toFixed(2)}%;"></span>
      <span class="bv-seg balance" style="width:${balancePct.toFixed(2)}%;"></span>
      <span class="bv-seg over" style="width:${overPct.toFixed(2)}%;"></span>
    </div>`;
}

function renderBudgetOverspendBanner(bills, monthly) {
  const categoryOver = monthly.categoryOver;
  if (categoryOver <= 0) return "";
  const unusedBudget = monthly.positiveBalance;
  const monthlyOver = monthly.over;

  const overRows = monthly.rows
    .filter(row => row.over > 0)
    .map(row => `
        <div class="bv-cover-row">
          <span>${escapeHtml(row.category)}</span>
          <strong>${formatCurrency(row.over)}</strong>
        </div>`)
    .join("");
  return `
    <div class="bv-cover-banner danger">
      <div class="bv-cover-main">
        <span>Monthly Expenses Overspend (net)</span>
        <strong>${formatCurrency(monthlyOver)}</strong>
      </div>
      <div class="bv-cover-list">
        <div class="bv-cover-row">
          <span>Category overspend total</span>
          <strong>${formatCurrency(categoryOver)}</strong>
        </div>
        <div class="bv-cover-row">
          <span>Offset by unused monthly budget</span>
          <strong>${formatCurrency(Math.min(categoryOver, unusedBudget))}</strong>
        </div>
        <p class="kpi-note">Category overspend minus the unused-budget offset equals net monthly overspend. Bills are excluded.</p>
        <p class="kpi-note">Overspent category breakdown:</p>
        ${overRows}
      </div>
    </div>`;
}

function renderBudgetProjectionPanel(monthlyRows) {
  const container = document.getElementById("budgetProjectionPanel");
  if (!container) return;

  const projection = buildMonthlyProjection(monthlyRows);
  const projectedBalanceClass = projection.totalProjectedBalance >= 0 ? "green" : "red";
  const badgeClass = projection.totalProjectedBalance >= 0 ? "" : " over";
  const badgeText = projection.totalProjectedBalance >= 0
    ? `Projected ${formatCurrency(projection.totalProjectedBalance)} under`
    : `Projected ${formatCurrency(Math.abs(projection.totalProjectedBalance))} over`;

  const rowsHtml = projection.rows.length
    ? projection.rows.map(renderProjectionRow).join("")
    : `<div class="bp-muted">No monthly expense budget rows yet.</div>`;

  container.innerHTML = `
    <div class="budget-projection-panel">
      <div class="bproj-header">
        <div>
          <h2>Monthly Expense Projection</h2>
          <p>Expected month-end spend using usual timing or daily pace, adjusted by your category assumptions.</p>
        </div>
        <span class="bproj-badge${badgeClass}">${badgeText}</span>
      </div>
      <div class="bproj-grid">
        <div class="bproj-summary">
          <span>Projected Spend</span>
          <strong>${formatCurrency(projection.totalProjectedSpend)}</strong>
        </div>
        <div class="bproj-summary">
          <span>Monthly Allocation</span>
          <strong>${formatCurrency(projection.totalAllocated)}</strong>
        </div>
        <div class="bproj-summary">
          <span>Projected Balance</span>
          <strong class="${projectedBalanceClass}">${formatCurrency(projection.totalProjectedBalance)}</strong>
        </div>
      </div>
      <div class="bproj-rows">${rowsHtml}</div>
    </div>`;
}

function buildMonthlyProjection(rows) {
  const today = new Date();
  const dayOfMonth = Math.max(1, today.getDate());
  const daysInMonth = new Date(today.getFullYear(), today.getMonth() + 1, 0).getDate();
  const projectedRows = rows.map(row => {
    const dailyAverage = row.spent / dayOfMonth;
    const dailyProjectedSpend = dailyAverage * daysInMonth;
    const timing = buildCategorySpendingTiming(row.type, row.category, today, dayOfMonth);
    const usesHistoricalTiming = timing.months >= 2;
    const baseProjectedSpend = usesHistoricalTiming
      ? Math.max(row.spent, row.spent + timing.medianRemaining)
      : dailyProjectedSpend;
    const baseRemaining = Math.max(0, baseProjectedSpend - row.spent);
    const assumption = getBudgetProjectionAssumption(row.category);
    const rateConfig = BUDGET_PROJECTION_RATE_LEVELS[assumption.rate] || BUDGET_PROJECTION_RATE_LEVELS.medium;
    const adjustedRemaining = assumption.includeFuture ? baseRemaining * rateConfig.multiplier : 0;
    const projectedSpend = row.spent + adjustedRemaining;
    const projectedBalance = row.allocated - projectedSpend;
    return {
      ...row,
      dailyAverage,
      dailyProjectedSpend,
      baseProjectedSpend,
      baseRemaining,
      adjustedRemaining,
      projectionAssumption: assumption,
      projectionRateLabel: rateConfig.label,
      projectionRateMultiplier: rateConfig.multiplier,
      projectedSpend,
      projectedBalance,
      projectionMethod: usesHistoricalTiming ? "history" : "daily",
      historicalMonths: timing.months,
      historicalRemaining: timing.medianRemaining,
      historicalProgressRatio: timing.medianProgressRatio
    };
  }).sort((a, b) => a.projectedBalance - b.projectedBalance || b.projectedSpend - a.projectedSpend);

  return {
    rows: projectedRows,
    dayOfMonth,
    daysInMonth,
    totalAllocated: projectedRows.reduce((sum, row) => sum + row.allocated, 0),
    totalProjectedSpend: projectedRows.reduce((sum, row) => sum + row.projectedSpend, 0),
    totalProjectedBalance: projectedRows.reduce((sum, row) => sum + row.projectedBalance, 0)
  };
}

function buildCategorySpendingTiming(mainCategory, subCategory, today, cutoffDay) {
  const currentMonthStart = new Date(today.getFullYear(), today.getMonth(), 1);
  const monthsByKey = {};

  budgetTransactions.forEach(row => {
    const rowDate = parseBudgetDate(row["Date"]);
    if (!rowDate || rowDate >= currentMonthStart) return;
    if (!matchesBudgetCategory(row, mainCategory, subCategory)) return;

    const amount = getBudgetImpactAmount(row);
    if (amount === 0) return;

    const year = rowDate.getFullYear();
    const month = rowDate.getMonth();
    const key = `${year}-${String(month + 1).padStart(2, "0")}`;
    const monthCutoffDay = Math.min(cutoffDay, new Date(year, month + 1, 0).getDate());

    if (!monthsByKey[key]) {
      monthsByKey[key] = {
        monthStart: new Date(year, month, 1),
        total: 0,
        throughCutoff: 0
      };
    }

    monthsByKey[key].total += amount;
    if (rowDate.getDate() <= monthCutoffDay) {
      monthsByKey[key].throughCutoff += amount;
    }
  });

  const months = Object.values(monthsByKey)
    .filter(month => month.total > 0)
    .sort((a, b) => b.monthStart - a.monthStart)
    .slice(0, 12);

  if (!months.length) {
    return { months: 0, medianRemaining: 0, medianProgressRatio: null };
  }

  const remaining = months.map(month => Math.max(0, month.total - month.throughCutoff));
  const progress = months.map(month => Math.min(1, Math.max(0, month.throughCutoff / month.total)));

  return {
    months: months.length,
    medianRemaining: medianNumber(remaining),
    medianProgressRatio: medianNumber(progress)
  };
}

function medianNumber(values) {
  const sorted = values
    .map(Number)
    .filter(value => Number.isFinite(value))
    .sort((a, b) => a - b);

  if (!sorted.length) return 0;
  const middle = Math.floor(sorted.length / 2);
  return sorted.length % 2
    ? sorted[middle]
    : (sorted[middle - 1] + sorted[middle]) / 2;
}

function renderProjectionRateControls(row, encodedKey) {
  const assumption = row.projectionAssumption || getBudgetProjectionAssumption(row.category);
  const disabled = assumption.includeFuture ? "" : " disabled";
  return `
    <div class="bproj-rate-group" role="group" aria-label="Spending rate for ${escapeHtml(row.category)}">
      ${Object.entries(BUDGET_PROJECTION_RATE_LEVELS).map(([rate, config]) => `
        <button
          type="button"
          class="bproj-rate-btn${assumption.rate === rate ? " active" : ""}"
          onclick="updateProjectionRate('${encodedKey}', '${rate}')"
          ${disabled}
        >${config.label}</button>`).join("")}
    </div>`;
}

function getProjectionPaceDetail(row) {
  const assumption = row.projectionAssumption || getBudgetProjectionAssumption(row.category);
  if (!assumption.includeFuture) return "no more projected spend";

  const rateLabel = (row.projectionRateLabel || "Med").toLowerCase();
  if (row.projectionMethod === "history") {
    return `${formatCurrency(row.adjustedRemaining)} more expected based on past ${row.historicalMonths} months (${rateLabel})`;
  }

  const adjustedDailyAverage = row.dailyAverage * (row.projectionRateMultiplier || 1);
  return `${formatCurrency(adjustedDailyAverage)}/day expected for rest of month (${rateLabel})`;
}

function renderProjectionRow(row) {
  const assumption = row.projectionAssumption || getBudgetProjectionAssumption(row.category);
  const categoryKey = budgetCategoryKey(row.category);
  const encodedKey = encodeURIComponent(categoryKey);
  const balanceClass = row.projectedBalance >= 0 ? "green" : "red";
  const scale = Math.max(row.allocated, row.projectedSpend, 1);
  const fillPct = Math.min(100, (row.projectedSpend / scale) * 100);
  const budgetPct = Math.min(100, (row.allocated / scale) * 100);
  const paceDetail = getProjectionPaceDetail(row);
  const checked = assumption.includeFuture ? " checked" : "";
  return `
    <div class="bproj-row${assumption.includeFuture ? "" : " paused"}">
      <div class="bproj-row-top">
        <label class="bproj-row-toggle">
          <input type="checkbox"${checked} onchange="updateProjectionInclude('${encodedKey}', this.checked)" aria-label="Project future spend for ${escapeHtml(row.category)}">
          <span class="bproj-check-box" aria-hidden="true"></span>
          <span class="bproj-row-name">${escapeHtml(row.category)}</span>
        </label>
        <div class="bproj-row-side">
          ${renderProjectionRateControls(row, encodedKey)}
          <strong class="bproj-row-val ${balanceClass}">${formatCurrency(row.projectedBalance)}</strong>
        </div>
      </div>
      <div class="bproj-track">
        <span class="bproj-fill ${row.projectedBalance < 0 ? "over" : ""}" style="width:${fillPct.toFixed(2)}%;"></span>
        <span class="bproj-budget-line" style="left:${budgetPct.toFixed(2)}%;"></span>
      </div>
      <div class="bproj-row-detail">
        <span>${formatCurrency(row.spent)} spent - ${paceDetail}</span>
        <span>${formatCurrency(row.projectedSpend)} projected vs ${formatCurrency(row.allocated)}</span>
      </div>
    </div>`;
}

function scheduleBudgetAutoSave(delay = 700) {
  markBudgetSetupDirty();
}

function markBudgetSetupDirty() {
  budgetEditRevision++;
  budgetSetupDirty = true;
  clearTimeout(budgetAutoSaveTimer);
  setBudgetAutoSaveStatus("Unsaved changes", "warn");
}

function setBudgetAutoSaveStatus(message, tone = "") {
  const el = document.getElementById("budgetAutosaveStatus");
  if (!el) return;
  el.textContent = message;
  el.className = "autosave-status" + (tone ? " " + tone : "");
}

async function saveBudgetSetupToExcel(options = {}) {
  if (budgetAutoSaveInFlight) {
    setBudgetAutoSaveStatus("Save already running...", "warn");
    return;
  }

  const silent = options.silent === true;
  budgetAutoSaveInFlight = true;
  try {
    setBudgetAutoSaveStatus("Saving...");
    log("Saving Budget Setup to Excel...");
    const savedRevision=budgetEditRevision;
    const snapshot=[
      {sheetName:'Budget Setup',rangeAddress:'A2:B21',values:buildSaveValues(billsBudget,20)},
      {sheetName:'Budget Setup',rangeAddress:'F2:G13',values:buildSaveValues(monthlyBudget,12)},
      {sheetName:'Budget Setup',rangeAddress:'AE2:AE2',values:[[JSON.stringify(buildBudgetFundingMap())]]}
    ];
    const selectionRevision=fundingSelectionRevision;
    if(fundingSelectionDirty) snapshot.push({sheetName:BUDGET_SHEET,rangeAddress:"AD2:AD2",values:[[extraAllowanceAccounts.join("|")]]});
    await writeExcelRanges(snapshot);
    if(selectionRevision===fundingSelectionRevision) fundingSelectionDirty=false;
    budgetSetupDirty = savedRevision !== budgetEditRevision;
    setBudgetAutoSaveStatus(budgetSetupDirty ? "Newer changes still need saving" : "Saved to Excel", budgetSetupDirty ? "warn" : "ok");
    if (!silent) alert(budgetSetupDirty ? "Budget saved. Newer changes still need saving." : "Budget saved to Excel.");
    log("Budget saved.");
  } catch (err) {
    setBudgetAutoSaveStatus("Save failed", "error");
    log("SAVE ERROR: " + err.message);
    if (!silent) alert(err.message);
    console.error(err);
  } finally {
    budgetAutoSaveInFlight = false;
  }
}

function buildBudgetFundingMap() {
  const map = {};
  [...billsBudget,...monthlyBudget].forEach(item=>{
    if(clean(item.category)&&(clean(item.fundingAccount)||clean(item.endDate)||Object.keys(item.monthOverrides||{}).length)){
      map[budgetFundingKey(item.type,item.category)]={fundingAccount:clean(item.fundingAccount||''),endDate:clean(item.endDate||''),monthOverrides:item.monthOverrides||{}};
    }
  });
  return map;
}

function buildSaveValues(list, rows = 12) {
  const values = list.map(item => [item.category, item.allocated]);
  while (values.length < rows) values.push(["", ""]);
  return values;
}

function calculateBillCoverage(billsRows, monthlyRows) {
  const bills = summariseBudgetRows(billsRows);
  const monthly = summariseBudgetRows(monthlyRows);
  const billsLeft = bills.positiveBalance;
  const totalBalance = bills.balance + monthly.balance;
  return {
    billsLeft,
    monthlyOverspend: monthly.over,
    // Budget-based shortfall, not an account balance or unpaid-invoice lookup.
    makeupAmount: Math.max(0, billsLeft - totalBalance)
  };
}

function updateBudgetCards(billsRows, monthlyRows) {
  const rows = [...billsRows, ...monthlyRows];
  const bills = summariseBudgetRows(billsRows);
  const monthly = summariseBudgetRows(monthlyRows);
  const monthlyFreeBalance = monthly.balance;
  const totalAllocated = rows.reduce((s, r) => s + r.allocated, 0);
  const totalSpent     = rows.reduce((s, r) => s + r.spent,     0);
  const totalBalance   = rows.reduce((s, r) => s + r.balance,   0);
  const coverage = calculateBillCoverage(billsRows, monthlyRows);

  const foodRow     = monthlyRows.find(r => clean(r.category).toLowerCase() === "food");
  const foodBalance = foodRow ? foodRow.balance : 0;
  const daysLeft    = getDaysRemainingInMonth();
  const monthlyIsOverspent = monthly.balance < 0;
  const foodPerDay = Math.max(0, Math.min(foodBalance, monthlyFreeBalance)) / daysLeft;
  const monthlyPerDay = monthlyIsOverspent ? 0 : monthlyFreeBalance / daysLeft;

  setCurrencyValue("totalAllocated", totalAllocated);
  setCurrencyValue("totalSpent", totalSpent, "red");
  setCurrencyValue("totalBalance", totalBalance, totalBalance < 0 ? "red" : "green");
  setCurrencyValue("billsLeftTotal", coverage.billsLeft);
  setCurrencyValue("monthlyOverspend", coverage.monthlyOverspend, coverage.monthlyOverspend > 0 ? "red" : "green");
  setCurrencyValue("billMakeupAmount", coverage.makeupAmount, coverage.makeupAmount > 0 ? "red" : "green");
  setCurrencyValue("foodPerDay", foodPerDay, foodPerDay <= 0 ? "red" : "green");
  setCurrencyValue("monthlyPerDay", monthlyPerDay, monthlyPerDay <= 0 ? "red" : "green");
  setTextValue(
    "monthlyPerDayNote",
    monthlyIsOverspent
      ? "Monthly expenses are overspent; any more spending eats into cash left."
      : "Monthly expenses only; bills excluded."
  );
}

function setCurrencyValue(id, value, tone = "") {
  const el = document.getElementById(id);
  if (!el) return;
  el.innerText = formatCurrency(value);
  el.style.color = tone === "red" ? "var(--red)" : tone === "green" ? "var(--green)" : "";
}

function setTextValue(id, value) {
  const el = document.getElementById(id);
  if (!el) return;
  el.innerText = value;
}

function renderBudgetPressurePanel(billsRows, monthlyRows) {
  const container = document.getElementById("budgetPressurePanel");
  if (!container) return;

  const bills = summariseBudgetRows(billsRows);
  const monthly = summariseBudgetRows(monthlyRows);
  const coverage = calculateBillCoverage(billsRows, monthlyRows);
  const total = {
    allocated: bills.allocated + monthly.allocated,
    spent: bills.spent + monthly.spent,
    balance: bills.balance + monthly.balance
  };
  total.over = Math.max(0, total.spent - total.allocated);

  const isOverBudget = total.balance < 0;
  const overMonthly = monthly.rows.filter(row => row.over > 0).slice(0, 4);
  const billsCategoryOver = bills.rows.reduce((sum, row) => sum + row.over, 0);
  const monthlyCategoryOver = monthly.rows.reduce((sum, row) => sum + row.over, 0);
  const monthlyNames = overMonthly.map(row => row.category).slice(0, 3).join(", ");
  const actions = [];

  if (billsCategoryOver > 0) {
    const billAction = bills.balance < 0
      ? "Top up the bill budget or reduce goal allocations before cutting required payments."
      : "Move allocation from under-used bill lines, or top up the bill budget if this is a permanent increase.";
    actions.push(`
      <div class="bp-action danger">
        <strong>Protect bills first.</strong>
        Bill categories are ${formatCurrency(billsCategoryOver)} over. These are fixed commitments. ${billAction}
      </div>`);
  } else {
    actions.push(`
      <div class="bp-action ok">
        <strong>Bills remaining.</strong>
        ${formatCurrency(coverage.billsLeft)} of bill allocations remains. ${coverage.makeupAmount > 0 ? `The remaining total budget is short by ${formatCurrency(coverage.makeupAmount)} to cover this.` : "The remaining total budget covers this; actual payment cash depends on your accounts."}
      </div>`);
  }

  if (monthly.over > 0) {
    actions.push(`
      <div class="bp-action warn">
        <strong>Trim flexible spend next.</strong>
        Monthly expenses are ${formatCurrency(monthly.over)} over overall, after unused monthly allocations offset category overruns of ${formatCurrency(monthlyCategoryOver)}${monthlyNames ? `, led by ${escapeHtml(monthlyNames)}` : ""}.
      </div>`);
  } else {
    actions.push(`
      <div class="bp-action ok">
        <strong>Monthly expenses are within plan.</strong>
        Flexible spending still has ${formatCurrency(Math.max(0, monthly.balance))} left overall.${monthlyCategoryOver > 0 ? ` Individual category overruns of ${formatCurrency(monthlyCategoryOver)} are covered by unused monthly allocations.` : ""}
      </div>`);
  }

  if (isOverBudget) {
    actions.push(`
      <div class="bp-action danger">
        <strong>You are drawing from savings or future card payment capacity.</strong>
        The month is ${formatCurrency(total.over)} over budget. Pause non-urgent goal top-ups until this is absorbed.
      </div>`);
  }

  container.innerHTML = `
    <div class="budget-pressure-panel ${isOverBudget ? "danger" : "ok"}">
      <div class="budget-pressure-header">
        <h2>Budget Pressure</h2>
        <span>What to do next</span>
      </div>
      <div class="bp-actions compact">
        ${actions.join("")}
      </div>
    </div>`;
}

function buildBillReallocationPlan(bills, monthly) {
  let remaining = bills.rows.reduce((sum, row) => sum + row.over, 0);
  const cuts = [];
  if (remaining <= 0) return { cuts, uncovered: 0 };

  monthly.rows
    .filter(row => row.balance > 0)
    .sort((a, b) => a.spent - b.spent || b.balance - a.balance)
    .forEach(row => {
      if (remaining <= 0) return;
      const cut = Math.min(row.balance, remaining);
      if (cut <= 0) return;
      cuts.push({ category: row.category, cut, reason: "bill overspend" });
      remaining = Math.max(0, remaining - cut);
    });

  return { cuts, uncovered: remaining };
}

function buildMonthlyReallocationPlan(monthly, existingReserveMap = {}) {
  let remaining = monthly.rows.reduce((sum, row) => sum + row.over, 0);
  const cuts = [];
  if (remaining <= 0) return { cuts, uncovered: 0 };

  monthly.rows
    .filter(row => row.balance > 0)
    .sort((a, b) => a.spent - b.spent || b.balance - a.balance)
    .forEach(row => {
      if (remaining <= 0) return;
      const key = budgetCategoryKey(row.category);
      const alreadyReserved = Math.max(0, existingReserveMap[key] || 0);
      const availableBalance = Math.max(0, row.balance - alreadyReserved);
      const cut = Math.min(availableBalance, remaining);
      if (cut <= 0) return;
      cuts.push({ category: row.category, cut, reason: "monthly overspend" });
      remaining = Math.max(0, remaining - cut);
    });

  return { cuts, uncovered: remaining };
}

function buildBillCoverageMap(plan) {
  return plan.cuts.reduce((map, cut) => {
    const key = budgetCategoryKey(cut.category);
    map[key] = (map[key] || 0) + cut.cut;
    return map;
  }, {});
}

function mergeReserveMaps(...maps) {
  return maps.reduce((merged, map) => {
    Object.entries(map || {}).forEach(([key, value]) => {
      merged[key] = (merged[key] || 0) + value;
    });
    return merged;
  }, {});
}

function budgetCategoryKey(category) {
  return clean(category).toLowerCase();
}

function summariseBudgetRows(rows) {
  const sortedRows = [...rows]
    .map(row => ({ ...row, balance: row.allocated - row.spent, over: Math.max(0, row.spent - row.allocated) }))
    .sort((a, b) => b.over - a.over || b.spent - a.spent);
  const allocated = sortedRows.reduce((sum, row) => sum + row.allocated, 0);
  const spent = sortedRows.reduce((sum, row) => sum + row.spent, 0);
  const balance = allocated - spent;
  return {
    rows: sortedRows,
    allocated,
    spent,
    balance,
    categoryOver: sortedRows.reduce((sum, row) => sum + row.over, 0),
    positiveBalance: sortedRows.reduce((sum, row) => sum + Math.max(0, row.balance), 0),
    over: Math.max(0, spent - allocated)
  };
}

function getDaysRemainingInMonth() {
  const today   = new Date();
  const lastDay = new Date(today.getFullYear(), today.getMonth() + 1, 0);
  return Math.max(lastDay.getDate() - today.getDate() + 1, 1);
}

function parseBudgetDate(value) {
  if (!value) return null;
  if (value instanceof Date) return value;
  if (typeof value === "number") {
    const d = XLSX.SSF.parse_date_code(value);
    return new Date(d.y, d.m - 1, d.d);
  }
  const s = String(value).trim();
  // DD/MM/YYYY — our stored format
  const ddmmyyyy = s.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/);
  if (ddmmyyyy) return new Date(Number(ddmmyyyy[3]), Number(ddmmyyyy[2])-1, Number(ddmmyyyy[1]));
  // YYYY-MM-DD ISO — parse parts manually, never pass to new Date() to avoid UTC shift
  const iso = s.match(/^(\d{4})-(\d{2})-(\d{2})$/);
  if (iso) return new Date(Number(iso[1]), Number(iso[2])-1, Number(iso[3]));
  return null;
}

function getAmount(value) {
  const n = Number(String(value).replace(/[$,]/g, ""));
  return isNaN(n) ? 0 : n;
}

function getBudgetImpactAmount(row) {
  if (isBusinessTransaction(row, budgetAccountTypes)) return 0;
  const amount = getAmount(row["Amount"]);
  const claimableKey = Object.keys(row).find(k => k.trim().toLowerCase() === "claimable") || "Claimable";
  const claimable = clean(row[claimableKey]).toLowerCase();
  if (claimable !== "yes") return amount;

  const claimAmountKey = Object.keys(row).find(k => k.trim().toLowerCase() === "claim amount") || "Claim Amount";
  const storedClaimAmount = getAmount(row[claimAmountKey]);
  const claimAmount = Math.min(amount, storedClaimAmount > 0 ? storedClaimAmount : amount);
  return Math.max(0, amount - claimAmount);
}

function toNumber(value) {
  const n = Number(String(value).replace(/[$,]/g, ""));
  return isNaN(n) ? 0 : n;
}

function formatCurrency(value) {
  return value.toLocaleString("en-SG", {
    style: "currency", currency: "SGD",
    minimumFractionDigits: 2, maximumFractionDigits: 2
  });
}

function escapeHtml(value) {
  return String(value)
    .replaceAll("&","&amp;").replaceAll("<","&lt;")
    .replaceAll(">","&gt;").replaceAll('"',"&quot;");
}

let accountsList = [];

function readAccountsSection(sheet, range) {
  const rows = XLSX.utils.sheet_to_json(sheet, { header: 1, range, blankrows: false });
  return rows.map(row => clean(row[0])).filter(name => name !== "");
}
