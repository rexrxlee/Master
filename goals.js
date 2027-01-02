let goalsInsuranceRevision = 0, goalsInsuranceState = null;
// ═══════════════════════════════════════════════════════════════════
//  GOALS PAGE — Fintrack  (goals.js)
//
//  Excel storage: Budget Setup, columns S onwards (S2:AC20)
//  Col S=name, T=target, U=manualSaved, V=monthlyAlloc,
//      W=startDate, X=endDate, Y=urgency, Z=notes, AA=color,
//      AB=goalBuffer (extra $ above target as personal buffer),
//      AC=priority (was AB before)
//
//  "Goal Savings Accounts" stored in Budget Setup col AD2:AD2
//  (pipe-separated list of account names selected as savings-eligible)
// ═══════════════════════════════════════════════════════════════════

const GOALS_RANGE       = "S2:AC20";  // 11 cols × 19 rows
const GOAL_ACCTS_RANGE  = "AD2:AD2";  // single cell, pipe-separated
const MAX_GOALS         = 19;

// Register Chart.js plugins if available
if (typeof Chart !== "undefined" && typeof ChartDataLabels !== "undefined") {
  Chart.register(ChartDataLabels);
}

let goalsData       = [];
let loadedEmergencyFloorCell = "";
const DEFAULT_EMERGENCY_FLOOR = 10000;
function emergencyFloorValue(goal){
  return Math.min(Math.max(0,Number(goal?.target)||0),Math.max(0,Number(goal?.safetyFloor)||0));
}
function emergencyFloorStatus(dep=computeDeployableBalance(),funding=goalAssignmentFunding(dep)){
  const idx=goalsData.findIndex(g=>emergencyFloorValue(g)>0);
  if(idx<0)return {idx:-1,target:0,funded:0,gap:0};
  const target=emergencyFloorValue(goalsData[idx]),protection=goalCashflowProtection(dep);
  const available=Math.max(0,dep.deployable-protection.cashReserved);
  const over=Math.max(0,funding.reduce((n,p)=>n+p.cash,0)-available);
  const funded=Math.min(target,Math.max(0,(funding[idx]?.cash||0)-over));
  return {idx,target,funded,gap:Math.max(0,target-funded)};
}
function readEmergencyFloorCell(value){
  if(value===undefined||value===null||value==="")return DEFAULT_EMERGENCY_FLOOR;
  try{const data=JSON.parse(String(value));if(data?.kind==="emergency-safety-floor" && Number.isFinite(data.amount)&&data.amount>=0)return data.amount;}catch{}
  return DEFAULT_EMERGENCY_FLOOR;
}
let goalsTaxRevision = 0;
let goalsPropertyTaxRevision = 0;
let allTxForGoals   = [];
let allAccounts     = [];          // { name, type } from col J/K
let goalSavingsAccts = [];         // names of accounts chosen for goals
let historicalStats = { avgMonthlyIncome:0, avgMonthlyExpenses:0, avgMonthlySavings:0, months:0, salaryOutlierCount:0, salaryOutlierMonths:[] };
let budgetSummary   = { billsTotal:0, monthlyTotal:0, billsRows:[], monthlyRows:[] };
let ccOwed          = 0;           // total credit-card balance owed
let savingsBalances = {};          // { accountName: balance } from transactions
let goalsAutoSaveTimer = null;
let goalsAutoSaveInFlight = false;
let incomeBoostsDirty = false;
let holdFutureSalaryBudget = localStorage.getItem("holdFutureSalaryBudget") !== "false";
let futureSalaryBudgetOverride = null;
const futureSalaryBudgetOverrideRaw = localStorage.getItem("futureSalaryBudgetOverride");
if (futureSalaryBudgetOverrideRaw !== null && futureSalaryBudgetOverrideRaw !== "") {
  const parsedFutureSalaryBudgetOverride = Number(futureSalaryBudgetOverrideRaw);
  if (Number.isFinite(parsedFutureSalaryBudgetOverride) && parsedFutureSalaryBudgetOverride >= 0) {
    futureSalaryBudgetOverride = parsedFutureSalaryBudgetOverride;
  }
}

// ─── Entry Point ──────────────────────────────────────────────────

// Imported as a module by the dashboard to keep the Goals calculation isolated.
window.calculateFinancePlanFromWorkbook = async function(workbook, { dailyOverview = false, roadmapPolicy = null, forecastView = false } = {}) {
  const sheet = workbook.Sheets["Budget Setup"];
  const transactions = workbook.Sheets[CONFIG.sheetName];
  if (!sheet || !transactions) throw new Error("Goal budget data is unavailable.");
  const rows = XLSX.utils.sheet_to_json(sheet, { header: 1, blankrows: false });
  allAccounts = rows.slice(1)
    .map(row => ({ name: String(row[9] ?? "").trim(), type: String(row[10] ?? "Savings").trim() }))
    .filter(account => account.name);
  goalSavingsAccts = CashRules.fundingAccounts(sheet.AD2?.v,allAccounts);
  refreshGoalBudgetSummaryFromSheet(sheet);
  allTxForGoals = readAllTx(transactions);
  savingsBalances = computeAccountBalances(allTxForGoals);
  ccOwed = computeCCOwed(allTxForGoals);
  holdFutureSalaryBudget = localStorage.getItem("holdFutureSalaryBudget") !== "false";
  const override = localStorage.getItem("futureSalaryBudgetOverride");
  futureSalaryBudgetOverride = override !== null && override !== "" && Number.isFinite(Number(override)) && Number(override) >= 0
    ? Number(override) : null;
  historicalStats=computeHistoricalStats(allTxForGoals);
  goalsData=readGoalsFromSheet(sheet);
  loadIncomeBoosts(sheet);
  // Roadmap-only stress projection: do not change the normal Goals forecast,
  // user settings or workbook. Exclude uncertain positive adjustments.
  const conservative = dailyOverview && roadmapPolicy && Number.isFinite(roadmapPolicy.incomeCap) && roadmapPolicy.incomeCap>0;
  if(conservative){
    historicalStats={...historicalStats,avgMonthlyIncome:Math.min(historicalStats.avgMonthlyIncome||roadmapPolicy.incomeCap,roadmapPolicy.incomeCap)};
    incomeBoosts=incomeBoosts.filter(b=>_boostSignedAmount(b)<0);
  }
  return withGoalCalculationCache(()=>{
    const position=computeDeployableBalance();
    const emergencyGoal=goalsData.find(goal=>accountKey(goal.name)==="emergency fund");
    const emergencyTarget=emergencyGoal?emergencyGoal.target*(1+(Number(emergencyGoal.goalBuffer)||0)/100):null;
    const emergencySaved=emergencyGoal?Math.min(emergencyTarget,Math.max(0,Number(emergencyGoal.manualSaved)||0)+Math.max(0,getSavedViaTransactions(emergencyGoal.name))):0;
    const model=buildGoalProjectionModel(18,60),next=model.monthLedger[1],reconciliation=goalFundingReconciliation(position);
    return {
      freeCash:(CashRules.cents(position.deployable)-CashRules.cents(reconciliation.protection.cashReserved))/100,cashBeforeCashflow:position.deployable,earlySavings:position.futureSalaryGoalBucketTotal, currentMonthCash:position.currentMonthCash,goalFunds:goalAssignableFunds(position),
      assigned:reconciliation.assigned,cashflowReserved:reconciliation.protection.total,assignableGoalFunds:reconciliation.assignable,unassignedGoalFunds:reconciliation.free,
      monthlySpend:position.budgetPosition.total.allocated,
      nextSalary:next.salary,nextSalaryRecorded:next.recordedSalary>0,nextBudget:next.budget,
      nextAdjustment:next.adjustment,nextAvailable:next.available,nextDeficit:next.carryOut,
      nextMonth:model.fullLabels[1],salarySampleCount:historicalStats.salarySampleCount,
      emergencyTarget,emergencySaved,emergencyDeadline:emergencyGoal?.endDate||"",
      ...(forecastView ? {forecast:buildRoadmapForecastView(model)} : {}),
      ...(dailyOverview ? {daily:buildRoadmapDailyOverview(position,model,reconciliation,conservative?roadmapPolicy:null)} : {})
    };
  });
};

// Read-only daily view for the roadmap. No assignments or workbook cells are changed.
function buildRoadmapDailyOverview(position, model, reconciliation, policy=null) {
  const now=new Date(), today=new Date(now.getFullYear(),now.getMonth(),now.getDate());
  const budget=position.budgetPosition;
  const recent=allTxForGoals.map((row,index)=>({row,index,date:parseExcelDate(row["Date"])}))
    .filter(({row,date})=>date && date<=now && !["income","transfer"].includes(clean(row["Main Category"]).toLowerCase()) && getSignedAmount(row["Amount"])>0)
    .sort((a,b)=>b.date-a.date||b.index-a.index).slice(0,4)
    .map(({row,date})=>({date:date.toLocaleDateString("en-SG",{day:"numeric",month:"short"}),name:clean(row["Transaction"])||clean(row["Sub Category"])||"Expense",category:clean(row["Sub Category"]),amount:getSignedAmount(row["Amount"])}));
  const goals=model.goalState.map((g,i)=>{
    const target=Math.max(0,g.effectiveTarget), saved=Math.max(0,g.initialSaved), deadline=g.deadlineMo;
    const funding=model.assignmentFunding[i]||{};
    const conditional=Math.max(0,(funding.claims||0)+(funding.unbacked||0)+(funding.early||0));
    const recurringRisk=g.insuranceGap>0.005||g.insuranceUnverified;
    const covered=saved>=target-.005;
    const projected=deadline!==null&&deadline>=0&&deadline<model.MONTHS ? model.progressDollars[i][deadline] : null;
    const short=projected===null?null:Math.max(0,target-projected);
    const risk=recurringRisk||(!covered&&(deadline!==null&&deadline<0||short>.005));
    const status=recurringRisk?"Review recurring payments":risk?"Deadline or buffer at risk":conditional>.005?"Includes conditional funding":covered?"Funded in plan":deadline===null?"No deadline":projected===null?"Beyond forecast": "On track by month";
    const completionMonth=Number.isInteger(g.completedAt)&&g.completedAt>=0&&g.completedAt<model.MONTHS?g.completedAt:null;
    return {name:g.name,group:g.group,target,saved,conditional,status,risk,deadline:goalsData[i]?.endDate||"",covered:covered&&!risk&&!conditional,
      recurring:!!g.recurringKind,taxManaged:!!goalsData[i]?.taxManaged,startDate:goalsData[i]?.startDate||"",endDate:goalsData[i]?.endDate||"",notes:goalsData[i]?.notes||"",cashBacked:Math.max(0,Math.min(target,saved-(funding.claims||0)-(funding.unbacked||0))),completionMonth,completionLabel:completionMonth===null?null:model.fullLabels[completionMonth],nextAllocation:Math.max(0,model.allocationData[i]?.[1]||0)};
  }).sort((a,b)=>Number(b.group==="Needs")-Number(a.group==="Needs")||Number(b.risk)-Number(a.risk)||Number(a.covered)-Number(b.covered)||(a.deadline||"9999").localeCompare(b.deadline||"9999"));
  const projection=policy?{
    income:historicalStats.avgMonthlyIncome,
    floorReadyMonth:model.emergencyFloor.readyAt>=0?model.emergencyFloor.readyAt:null,
    floorReadyLabel:model.emergencyFloor.readyAt>=0?model.fullLabels[model.emergencyFloor.readyAt]:null,
    floorNext:Math.max(0,(model.emergencyFloor.progress?.[1]||0)-(model.emergencyFloor.progress?.[0]||0)),
    cashUnassigned:Math.max(0,Math.min(reconciliation.free,(position.currentMonthCash??0)-reconciliation.protection.cashReserved-reconciliation.assigned)),
    months:model.monthLedger.slice(1).map((l,i)=>({index:i+1,label:model.fullLabels[i+1],deficit:l.carryOut||0,
      freshSurplus:Math.max(0,Math.min(l.base||0,Math.max(0,historicalStats.avgMonthlyIncome-l.budget+Math.min(0,l.adjustment||0)))-Math.max(0,l.allocated||0))}))
  }:null;
  return {projection,month:now.toLocaleDateString("en-SG",{month:"long",year:"numeric"}),floor:emergencyFloorStatus(position,goalAssignmentFunding(position)),budget,goals,recent,unassigned:reconciliation.free,cashAfterReserve:Math.max(0,position.deployable-reconciliation.protection.cashReserved),nextDeficit:model.monthLedger[1]?.carryOut,asOf:now.toISOString()};
}

async function loadGoalsPage(forceRefresh = false) {
  if (typeof compactPlanChanged === "function" && compactPlanChanged() &&
      !confirm("Reload and discard your unsaved goal plan?")) return;
  try {
    clearOutput();
    log("Downloading Excel file...");
    const arrayBuffer = await downloadExcelFile(forceRefresh);
    const workbook    = XLSX.read(arrayBuffer, { type:"array" });
    const budgetSheet = workbook.Sheets["Budget Setup"];
    const txSheet     = workbook.Sheets[CONFIG.sheetName];
    if (!budgetSheet) throw new Error("Sheet not found: Budget Setup");
    if (!txSheet)     throw new Error("Sheet not found: " + CONFIG.sheetName);

    // Read accounts
    const allRows = XLSX.utils.sheet_to_json(budgetSheet, { header:1, blankrows:false });
    allAccounts = allRows.slice(1)
      .map(row => ({ name:String(row[9]??"").trim(), type:String(row[10]??"Savings").trim() }))
      .filter(a => a.name !== "");

    // Read which accounts are designated for goals
    goalSavingsAccts = CashRules.fundingAccounts(budgetSheet.AD2?.v,allAccounts);

    // Budget totals from the freshly downloaded workbook.
    // Goals must always use the latest funding accounts / ending dates without
    // requiring the user to press "Pull Budget" manually.
    refreshGoalBudgetSummaryFromSheet(budgetSheet);

    // Transactions
    allTxForGoals   = readAllTx(txSheet);
    historicalStats = computeHistoricalStats(allTxForGoals);
    savingsBalances = computeAccountBalances(allTxForGoals);
    ccOwed          = computeCCOwed(allTxForGoals);
    const pendingClaimsForGoals = computePendingClaimSummary(allTxForGoals);
    log(`Pending claims detected: ${pendingClaimsForGoals.count} row(s), ${formatCurrency(pendingClaimsForGoals.total)}.`);

    // Read-only annual / long-range planning overlays from the private workbook.
    window.fintrackJourneyPolicy=null;
    try{
      const sheet=workbook.Sheets["Fintrack Roadmap"];
      const plan=JSON.parse(String(sheet?.B1?.v||"{}")).plan;
      if(sheet?.A1?.v==="Fintrack roadmap v1" && typeof JourneyEngine!=="undefined")window.fintrackJourneyPolicy=JourneyEngine.validate(plan?.journey);
    }catch{}
    // Goals
    goalsData = readGoalsFromSheet(budgetSheet);
    loadIncomeBoosts(budgetSheet);
    if (typeof captureCompactSavedPlan === "function") captureCompactSavedPlan();

    renderGoalsPage();
    log("Goals loaded.");
  } catch(err) {
    log("ERROR: " + err.message);
    console.error(err);
  }
}

// ─── Date Utilities (needed by data readers) ──────────────────────

function _parseGoalDateValue(value) {
  if (!value && value !== 0) return null;
  if (typeof value === "number" && value > 1000) {
    try { const d = XLSX.SSF.parse_date_code(value); return new Date(d.y, d.m-1, d.d); } catch { return null; }
  }
  const s = String(value).trim();
  const iso = s.match(/^(\d{4})-(\d{2})-(\d{2})$/);
  if (iso) return new Date(+iso[1], +iso[2]-1, +iso[3]);
  const ddmm = s.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/);
  if (ddmm) return new Date(+ddmm[3], +ddmm[2]-1, +ddmm[1]);
  return null;
}

function _goalDateToInputValue(value) {
  const d = _parseGoalDateValue(value);
  if (!d) return "";
  return d.getFullYear() + "-" + String(d.getMonth()+1).padStart(2,"0") + "-" + String(d.getDate()).padStart(2,"0");
}

function countGoalContributionMonthsBeforeDeadline(deadlineDate, startDate=new Date()) {
  if (!deadlineDate) return 0;

  const today = new Date();
  const cleanToday = new Date(today.getFullYear(), today.getMonth(), today.getDate());
  const rawStart = startDate || cleanToday;
  const start = rawStart < cleanToday
    ? cleanToday
    : new Date(rawStart.getFullYear(), rawStart.getMonth(), rawStart.getDate());
  const deadline = new Date(deadlineDate.getFullYear(), deadlineDate.getMonth(), deadlineDate.getDate());

  if (deadline <= start) return 0;

  const startsInCurrentMonth = start.getFullYear() === cleanToday.getFullYear() && start.getMonth() === cleanToday.getMonth();
  let cursor = startsInCurrentMonth || start.getDate() > 1
    ? new Date(start.getFullYear(), start.getMonth() + 1, 1)
    : new Date(start.getFullYear(), start.getMonth(), 1);

  let months = 0;
  let guard = 0;
  while (cursor < deadline && guard < 240) {
    months += 1;
    cursor = new Date(cursor.getFullYear(), cursor.getMonth() + 1, 1);
    guard += 1;
  }
  return months;
}

// ─── Data Readers ─────────────────────────────────────────────────

function readAllTx(sheet) {
  const rows    = XLSX.utils.sheet_to_json(sheet, { header:1, blankrows:false });
  const headers = rows[0].map(h => String(h??"").trim());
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
    "Claim Account",
    "Expense For"
  ];
  return rows.slice(1).map(row => {
    const obj = {};
    headers.forEach((h,i) => {
      if (h) obj[h] = row[i];
    });
    canonicalHeaders.forEach((h,i) => {
      if (obj[h] === undefined && row[i] !== undefined) obj[h] = row[i];
    });
    return obj;
  });
}

function readBudgetFundingMap(sheet) {
  try { return JSON.parse(String(sheet["AE2"]?.v || "{}")); } catch (_) { return {}; }
}

function budgetFundingKey(type, category) {
  return clean(type).toLowerCase() + "|" + clean(category).toLowerCase();
}

function readBudgetSection(sheet, range, type) {
  const fundingMap = readBudgetFundingMap(sheet);
  const rows = XLSX.utils.sheet_to_json(sheet, { header:1, range, blankrows:false });
  return rows.map(row => {
    const category = String(row[0] ?? "").trim();
    const saved = fundingMap[budgetFundingKey(type, category)];
    return {
      category,
      allocated: Number(row[1] ?? 0) || 0,
      monthOverrides: saved && typeof saved === "object" ? saved.monthOverrides || {} : {},
      fundingAccount: clean(saved && typeof saved === "object" ? saved.fundingAccount || "" : saved || ""),
      endDate: clean(saved && typeof saved === "object" ? saved.endDate || "" : "")
    };
  }).filter(r => r.category !== "");
}

async function refreshGoalBudgetMetadataFromExcel() {
  // Goal writes and Budget writes share the same worksheet. Always re-read the
  // dedicated Budget metadata cell after a Goal save so the in-memory forecast
  // cannot keep stale funding-account / ending-date information.
  const result = await readBudgetSetupRange("AE2:AE2");
  const value = result?.values?.[0]?.[0] ?? "";
  const metadataSheet = { AE2: { v: value } };
  const fundingMap = readBudgetFundingMap(metadataSheet);

  const apply = (rows, type) => (rows || []).map(row => {
    const saved = fundingMap[budgetFundingKey(type, row.category)];
    return {
      ...row,
      monthOverrides: saved && typeof saved === "object" ? saved.monthOverrides || {} : {},
      fundingAccount: clean(saved && typeof saved === "object" ? saved.fundingAccount || "" : saved || ""),
      endDate: clean(saved && typeof saved === "object" ? saved.endDate || "" : "")
    };
  });

  budgetSummary.billsRows = apply(budgetSummary.billsRows, "Bills");
  budgetSummary.monthlyRows = apply(budgetSummary.monthlyRows, "Monthly Expenses");
}

function refreshGoalBudgetSummaryFromSheet(budgetSheet) {
  const billsRows = readBudgetSection(budgetSheet, "A2:B21", "Bills");
  const monthlyRows = readBudgetSection(budgetSheet, "F2:G13", "Monthly Expenses");
  budgetSummary.billsTotal = billsRows.reduce((s,r)=>s+r.allocated,0);
  budgetSummary.monthlyTotal = monthlyRows.reduce((s,r)=>s+r.allocated,0);
  budgetSummary.billsRows = billsRows;
  budgetSummary.monthlyRows = monthlyRows;
}

function readGoalsFromSheet(sheet) {
  goalsInsuranceState = FinInsurance.parse(sheet.AL2?.v);
  if (goalsInsuranceState.pending) throw new Error('Open Insurance and reload to recover an interrupted payment.');
  goalsInsuranceRevision = goalsInsuranceState.revision;

  const propertyTax = typeof FinPropertyTaxStore !== 'undefined' ? FinPropertyTaxStore.parse(sheet.AM2?.v) : null;
  if(propertyTax?.pendingGoal)throw Error('Open Tax to recover the interrupted Property Tax save.');
  goalsPropertyTaxRevision=Number(propertyTax?.revision||0);
  const tax = typeof FinTaxStore !== 'undefined' ? FinTaxStore.parse(sheet.AK2?.v) : null;
  if (tax?.pendingGoal) throw new Error('An interrupted tax save needs recovery. Open Personal Tax and reload before editing Goals.');
  goalsTaxRevision = Number(tax?.revision || 0);
  let groups = {};
  try { groups = JSON.parse(String(sheet.AG2?.v || "{}")) || {}; } catch { /* Older workbooks have no groups. */ }
  loadedEmergencyFloorCell=String(sheet.AN2?.v??"");
  const rows = XLSX.utils.sheet_to_json(sheet, { header:1, range:GOALS_RANGE, blankrows:false });
  return rows.map(row => ({
    name:        String(row[0] ?? "").trim(),
    insuranceManaged: !!goalsInsuranceState.linkedName && String(row[0] ?? "").trim() === goalsInsuranceState.linkedName,
    propertyTaxManaged: !!propertyTax?.linkedName && String(row[0]??'').trim()===propertyTax.linkedName,
    propertyTaxAnnual: !!propertyTax?.annualDecember && !!propertyTax.linkedName && String(row[0]??'').trim()===propertyTax.linkedName,
    taxManaged:  !!tax?.linkedName && String(row[0] ?? '').trim() === tax.linkedName,
    group:       groups[String(row[0] ?? "").trim()] === "Wants" ? "Wants" : groups[String(row[0] ?? "").trim()] === "Needs" ? "Needs" : (/tax|insurance|emergency/i.test(String(row[0] ?? "")) ? "Needs" : "Wants"),
    target:      row[0] === goalsInsuranceState.linkedName ? FinInsurance.plan(goalsInsuranceState).amount : Number(row[1] ?? 0) || 0,
    manualSaved: Math.round((Number(row[2] ?? 0) || 0) * 100) / 100,
    monthlyAlloc:Number(row[3] ?? 0)  || 0,
    startDate:   _goalDateToInputValue(row[4]),  // normalize to YYYY-MM-DD
    endDate:     row[0] === goalsInsuranceState.linkedName ? FinInsurance.plan(goalsInsuranceState).lastDue : _goalDateToInputValue(row[5]),   // normalize to YYYY-MM-DD
    urgency:     String(row[6] ?? "Medium").trim() || "Medium",
    notes:       String(row[7] ?? "").trim(),
    color:       String(row[8] ?? "#4caf50").trim() || "#4caf50",
    goalBuffer:  Number(row[9] ?? 0)  || 0,   // extra % buffer above target (0-100)
    priority:    Number(row[10] ?? 0) || 0,
    ...(accountKey(row[0])==="emergency fund"?{safetyFloor:readEmergencyFloorCell(loadedEmergencyFloorCell)}:{}),
  })).filter(g => g.name !== "");
}

function getSignedAmount(value) {
  if (typeof value === "number") return value;
  const n = Number(String(value).replace(/\$/g, "").replace(/,/g, "").trim());
  return isNaN(n) ? 0 : n;
}

function getAccountBalanceImpact(row) {
  const amount = Math.abs(getSignedAmount(row["Amount"]));
  const main = clean(row["Main Category"]).toLowerCase();
  const sub = clean(row["Sub Category"]).toLowerCase();

  if (main === "income") return amount;
  if (main === "transfer") {
    if (sub === "transfer in" || sub === "cc payment in") return amount;
    if (sub === "transfer out" || sub === "cc payment out") return -amount;
    return 0;
  }
  return -getSignedAmount(row["Amount"]);
}

function getCreditCardTransferOwedImpact(row) {
  const amount = Math.abs(getSignedAmount(row["Amount"]));
  const sub = clean(row["Sub Category"]).toLowerCase();
  if (sub === "transfer in" || sub === "cc payment in") return -amount;
  if (sub === "transfer out" || sub === "cc payment out") return amount;
  return 0;
}

// Assignable plan funds include pending reimbursements; spendable cash does not.
function goalAssignableFunds(dep=computeDeployableBalance()) {
  return CashRules.planningTotal(dep.deployable,dep.claimReceivableForGoals||0);
}
// Reconciliation only: the forecast already deducts these costs month by month.
function goalCashflowProtection(dep=computeDeployableBalance()) {
  return CashRules.cashflowProtection(dep.currentMonthCash??dep.deployable,dep.claimReceivableForGoals||0,dep.futureSalaryGoalBuckets||[],incomeBoosts);
}
function goalFundingReconciliation(dep=computeDeployableBalance()) {
  const protection=goalCashflowProtection(dep);
  const assigned=goalsData.reduce((sum,g)=>sum+Math.max(0,CashRules.cents(g.manualSaved)),0)/100;
  const gross=goalAssignableFunds(dep);
  const assignable=(CashRules.cents(gross)-CashRules.cents(protection.total))/100;
  return {gross,assignable,assigned,free:(CashRules.cents(assignable)-CashRules.cents(assigned))/100,protection};
}
// Assignments remain a single synchronized workbook amount. Derive the month
// attribution deterministically from received funds, without writing extra metadata.
function goalAssignmentFunding(dep=computeDeployableBalance()) {
  const buckets=(dep.futureSalaryGoalBuckets||[]).map(b=>({monthKey:b.monthKey,left:Math.max(0,CashRules.cents(b.goalBucket))})).sort((a,b)=>a.monthKey.localeCompare(b.monthKey));
  let cash=Math.max(0,CashRules.cents(dep.currentMonthCash??dep.deployable)),claims=Math.max(0,CashRules.cents(dep.claimReceivableForGoals));
  const parts=goalsData.map(()=>({cash:0,claims:0,unbacked:0,early:0,months:{}}));
  const today=new Date(), offset=key=>{const [y,m]=String(key).split('-').map(Number);return (y-today.getFullYear())*12+m-1-today.getMonth();};
  const horizon=Math.max(0,...buckets.map(b=>offset(b.monthKey)))+1;
  const reductions=Array(horizon).fill(0);
  for(const boost of incomeBoosts){
    const amount=_boostSignedAmount(boost);
    if(amount<0)_forEachBoostActiveMonth(boost,horizon,offset,m=>{reductions[m]-=CashRules.cents(amount);});
  }
  for(const bucket of buckets){
    const m=offset(bucket.monthKey);
    const insurance=goalsInsuranceState?.linkedName?CashRules.cents(insuranceReserveForMonth(new Date(today.getFullYear(),today.getMonth()+m,1))):0;
    bucket.safe=Math.max(0,bucket.left-(reductions[m]||0)-insurance);
  }
  const order=getPrioritizedGoalIndexes();
  const remaining=goalsData.map(g=>Math.max(0,CashRules.cents(g.manualSaved)));
  const useBucket=(i,bucket,limit)=>{
    const used=Math.min(remaining[i],bucket.left,limit);
    if(!used)return;
    bucket.left-=used;remaining[i]-=used;
    const part=parts[i];part.months[bucket.monthKey]=(part.months[bucket.monthKey]||0)+used/100;part.early+=used/100;part.cash+=used/100;
    bucket.safe=Math.max(0,bucket.safe-used);
  };
  // Earmark real cash for the emergency floor before optional/later assignments,
  // after immediate Needs. Claims never count toward the cash-only floor.
  const floorIndex=goalsData.findIndex(g=>emergencyFloorValue(g)>0);
  if(floorIndex>=0){
    const near=order.filter(i=>i!==floorIndex && goalFundingGroup(goalsData[i])==="Needs" && goalsData[i].endDate && offset(String(goalsData[i].endDate).slice(0,7))<=1);
    const useCash=(i,limit)=>{
      const used=Math.min(cash,remaining[i],limit);cash-=used;remaining[i]-=used;parts[i].cash+=used/100;
      return limit-used;
    };
    for(const i of near)useCash(i,remaining[i]);
    let floorLeft=useCash(floorIndex,CashRules.cents(emergencyFloorValue(goalsData[floorIndex])));
    for(const bucket of buckets){
      const before=remaining[floorIndex];
      useBucket(floorIndex,bucket,Math.min(floorLeft,bucket.safe));
      floorLeft-=before-remaining[floorIndex];
    }
  }
  // Assign current-month funding first, then each early month net of known
  // reductions. Never use an estimated positive adjustment as received cash.
  for(const i of order){
    const current=Math.min(cash,remaining[i]);cash-=current;remaining[i]-=current;
    const claim=Math.min(claims,remaining[i]);claims-=claim;remaining[i]-=claim;
    parts[i].cash+=current/100;parts[i].claims=claim/100;
    for(const bucket of buckets)useBucket(i,bucket,bucket.safe);
  }
  // Existing manual allocations can exceed safe advance capacity. Retain the
  // earmark in its month; the forecast explicitly reports the unfunded part.
  for(const i of order){
    for(const bucket of buckets)useBucket(i,bucket,bucket.left);
    parts[i].unbacked=remaining[i]/100;
  }
  return parts;
}

function computeAccountBalances(txData) {
  // Mirrors dashboard.js: opening balance plus signed account movement from opening date onwards.
  const savingsNames = allAccounts
    .filter(a => clean(a.type || "Savings").toLowerCase() === "savings")
    .map(a => a.name);
  const balances = {};

  savingsNames.forEach(account => {
    const accountRows = txData.filter(row => clean(row["Account"]) === account);

    const openingRow     = accountRows.find(row => clean(row["Transaction"]) === "Opening Balance");
    const openingBalance = openingRow ? getSignedAmount(openingRow["Amount"]) : 0;
    const openingDate    = openingRow ? parseExcelDate(openingRow["Date"]) : null;

    const subsequent = accountRows.filter(row => {
      if (clean(row["Transaction"]) === "Opening Balance") return false;
      if (!openingDate) return true;
      const d = parseExcelDate(row["Date"]);
      return d && d >= openingDate;
    });

    const movement = subsequent.reduce((sum, row) => sum + getAccountBalanceImpact(row), 0);

    balances[account] = openingBalance + movement;
  });

  return balances;
}

function computeCCOwed(txData) {
  return CashRules.cardDebt(allAccounts, txData, parseExcelDate);
}

function getCreditCardAccountsInData(txData) {
  const savingsNames = new Set(allAccounts
    .filter(a => clean(a.type || "Savings").toLowerCase() === "savings")
    .map(a => accountKey(a.name)));
  const creditCardNames = allAccounts
    .filter(a => clean(a.type).toLowerCase() === "credit card")
    .map(a => accountKey(a.name));
  const allAccountsInData = [...new Set((txData || []).map(row => clean(row["Account"])).filter(Boolean))];
  return creditCardNames.length > 0
    ? allAccountsInData.filter(a => creditCardNames.includes(accountKey(a)))
    : allAccountsInData.filter(a => !savingsNames.has(accountKey(a)));
}

function computeHistoricalStats(txData) {
  const monthlyIncome = {}, monthlyExpenses = {};
  const salaryAccounts=new Set(goalSavingsAccts.map(accountKey));
  const referenceMonths = getLastCompleteMonthKeys(12);
  const referenceMonthSet = new Set(referenceMonths);
  const [cutoffYear, cutoffMonth] = referenceMonths[0].split("-").map(Number);
  const cutoff = new Date(cutoffYear, cutoffMonth - 1, 1);
  const today = new Date();
  const currentMonthStart = new Date(today.getFullYear(), today.getMonth(), 1);

  txData.forEach(row => {
    const date = parseExcelDate(row["Date"]);
    if (!date) return;
    if (date < cutoff) return;
    if (date >= currentMonthStart) return; // current/future months are not complete
    const key = date.getFullYear() + "-" + String(date.getMonth()+1).padStart(2,"0");
    if (!referenceMonthSet.has(key)) return;
    const cat = clean(row["Main Category"]).toLowerCase();
    if (cat === "transfer") return;
    const amt = getAmount(row["Amount"]);
    if (cat === "income") {
      if (!isSalaryIncomeRow(row)||!salaryAccounts.has(accountKey(row["Account"]))||isBusinessTransaction(row,allAccounts)) return;
      monthlyIncome[key] = (monthlyIncome[key]||0) + amt;
      return;
    }
    if (cat === "saving goals") return;

    const expenseAmount = getClaimAdjustedExpenseAmount(row);
    if (expenseAmount === 0) return;
    monthlyExpenses[key] = (monthlyExpenses[key]||0) + expenseAmount;
  });
  const months = referenceMonths.length || 1;
  const salaryStats = computeRecurringSalaryStats(monthlyIncome, referenceMonths);
  const avgIncome   = salaryStats.recurringMonthly;
  const avgExpenses = referenceMonths.reduce((s, key)=>s + (monthlyExpenses[key] || 0), 0) / months;
  return {
    avgMonthlyIncome:avgIncome,
    avgMonthlyExpenses:avgExpenses,
    avgMonthlySavings:avgIncome-avgExpenses,
    months,
    salaryOutlierCount: salaryStats.outlierCount,
    salaryOutlierMonths: salaryStats.outlierMonths,
    salarySampleRows: salaryStats.sampleRows,
    salarySampleTotal: salaryStats.sampleTotal,
    salarySampleCount: salaryStats.sampleCount
  };
}

function getLastCompleteMonthKeys(count) {
  const today = new Date();
  return Array.from({ length: count }, (_, idx) => {
    const date = new Date(today.getFullYear(), today.getMonth() - count + idx, 1);
    return date.getFullYear() + "-" + String(date.getMonth() + 1).padStart(2, "0");
  });
}

function computeRecurringSalaryStats(monthlyIncome, referenceMonths = Object.keys(monthlyIncome).sort()) {
  const entries = referenceMonths
    .map(key => [key, monthlyIncome[key] || 0])
    .filter(([, amount]) => amount > 0)
    .sort(([a], [b]) => a.localeCompare(b));
  if (entries.length === 0) {
    return { recurringMonthly:0, outlierCount:0, outlierMonths:[], sampleRows:referenceMonths.map(month=>({month,amount:monthlyIncome[month]||0,included:false,reason:"No salary recorded"})), sampleTotal:0, sampleCount:0 };
  }

  const values = entries.map(([, amount]) => amount);
  const median = medianNumber(values);
  const mad = medianNumber(values.map(amount => Math.abs(amount - median)));
  const normalValues = [];
  const outlierMonths = [], excludedKeys = new Set();

  entries.forEach(([monthKey, amount]) => {
    if (isHighSalaryOutlier(amount, median, mad)) {
      outlierMonths.push(formatMonthKeyLabel(monthKey));
      excludedKeys.add(monthKey);
    } else {
      normalValues.push(amount);
    }
  });

  const recurringValues = normalValues.length ? normalValues : values;
  const sampleTotal=recurringValues.reduce((sum,amount)=>sum+amount,0);
  return {
    recurringMonthly: sampleTotal / recurringValues.length,
    sampleTotal, sampleCount:recurringValues.length,
    sampleRows:referenceMonths.map(month=>({month,amount:monthlyIncome[month]||0,included:(monthlyIncome[month]||0)>0&&(!normalValues.length||!excludedKeys.has(month)),reason:(monthlyIncome[month]||0)<=0?"No positive salary recorded":normalValues.length&&excludedKeys.has(month)?"Salary spike — excluded":""})),
    outlierCount: outlierMonths.length,
    outlierMonths
  };
}

function isHighSalaryOutlier(amount, median, mad) {
  if (median <= 0 || amount <= median) return false;
  if (mad > 0) {
    const robustZ = (amount - median) / (1.4826 * mad);
    return robustZ > 3.5 && amount > median * 1.25;
  }
  return amount > median * 1.35 && (amount - median) >= 500;
}

function medianNumber(values) {
  const sorted = values.filter(Number.isFinite).slice().sort((a, b) => a - b);
  if (!sorted.length) return 0;
  const mid = Math.floor(sorted.length / 2);
  return sorted.length % 2 ? sorted[mid] : (sorted[mid - 1] + sorted[mid]) / 2;
}

function getHistoricalStatsAccountKeys(txData) {
  const selectedAccountKeys = new Set(goalSavingsAccts.map(accountKey));
  const scopedAccountKeys = new Set(selectedAccountKeys);
  if (selectedAccountKeys.size === 0) return scopedAccountKeys;

  const ccAccountKeys = new Set(getCreditCardAccountsInData(txData).map(accountKey));
  const selectedCcPaymentKeys = new Set();

  (txData || []).forEach(row => {
    if (!selectedAccountKeys.has(accountKey(row["Account"]))) return;
    if (clean(row["Main Category"]).toLowerCase() !== "transfer") return;
    if (clean(row["Sub Category"]).toLowerCase() !== "cc payment out") return;
    selectedCcPaymentKeys.add(paymentMatchKey(row));
  });

  (txData || []).forEach(row => {
    const rowAccountKey = accountKey(row["Account"]);
    if (!ccAccountKeys.has(rowAccountKey)) return;
    if (clean(row["Main Category"]).toLowerCase() !== "transfer") return;
    if (clean(row["Sub Category"]).toLowerCase() !== "cc payment in") return;
    if (selectedCcPaymentKeys.has(paymentMatchKey(row))) scopedAccountKeys.add(rowAccountKey);
  });

  return scopedAccountKeys;
}

function paymentMatchKey(row) {
  const date = parseExcelDate(row["Date"]);
  const dateKey = date
    ? date.getFullYear() + "-" + String(date.getMonth() + 1).padStart(2, "0") + "-" + String(date.getDate()).padStart(2, "0")
    : clean(row["Date"]);
  return dateKey + "|" + getAmount(row["Amount"]).toFixed(2);
}

function isSalaryIncomeRow(row) {
  return CashRules.isSalary(row);
}

// ─── Available Balance Calculation ────────────────────────────────
let goalCalculationCache = null;
const goalMonthFormatters = [
  new Intl.DateTimeFormat("en-SG", { month: "short", year: "2-digit" }),
  new Intl.DateTimeFormat("en-SG", { month: "short", year: "numeric" })
];

// These inputs stay fixed during one synchronous forecast, including its what-if runs.
function withGoalCalculationCache(work) {
  if (goalCalculationCache) return work();
  goalCalculationCache = new Map();
  try { return work(); } finally { goalCalculationCache = null; }
}

function cachedGoalCalculation(key, calculate) {
  if (!goalCalculationCache) return calculate();
  if (!goalCalculationCache.has(key)) goalCalculationCache.set(key, calculate());
  return goalCalculationCache.get(key);
}

function computeDeployableBalance() {
  return cachedGoalCalculation("deployable", calculateDeployableBalance);
}

function calculateDeployableBalance() {
  // Step 1: sum balances of goal-eligible savings accounts
  let rawSavings = 0;
  goalSavingsAccts.forEach(name => {
    rawSavings += savingsBalances[name] || 0;
  });

  // Pending reimbursements can be earmarked conditionally, never treated as received cash.
  const ccAccounts = getCreditCardAccountsInData(allTxForGoals);
  const ccClaimReceivable = computePendingClaimReceivableForAccounts(allTxForGoals, ccAccounts);
  const savingsClaimReceivable = computePendingClaimReceivableForAccounts(allTxForGoals, goalSavingsAccts);
  const pendingClaimSummary = computePendingClaimSummary(allTxForGoals);
  const claimReceivableForGoals = pendingClaimSummary.total;
  const ccOwedForGoals = Math.max(0, ccOwed - ccClaimReceivable);
  const afterCC = rawSavings - ccOwed;

  // Step 3: protect cash still needed this month.
  // - Bills: hold the unpaid balance only when the configured funding account is a Goal account.
  // - Monthly expenses: hold any positive remaining shared budget.
  // Actual overspend is already reflected in savings balances / credit-card debt, so adding it
  // again here would double-count the same spending.
  const budgetPosition       = computeCurrentMonthBudgetPosition();
  const monthlyBudgetBalance = budgetPosition.total.balance;
  const unpaidGoalBills = CashRules.billReserve(budgetPosition.bills.rows, goalSavingsAccts, allAccounts);
  const remainingMonthlyExpenseBudget = CashRules.monthlyReserve(budgetPosition.monthly.rows);
  const remainingBudgetReserve = unpaidGoalBills + remainingMonthlyExpenseBudget;

  // Step 4: future-dated salary is already in account balances, but should
  // protect only its budget; savings are assignable now, timed to their salary month.
  const futureSalaryHold = computeFutureSalaryHold();
  const position = CashRules.cashPosition(rawSavings,ccOwed,unpaidGoalBills,remainingMonthlyExpenseBudget,futureSalaryHold);
  const deployableBeforeFloor = position.before;
  const currentCashShortfall = position.shortfall;
  const deployableAfterFutureBudget = position.afterBudget;
  const futureSalaryGoalBuckets = position.buckets;
  const futureSalaryGoalBucketTotal = position.bucketTotal;
  const deployable = position.afterBudget;

  return {
    rawSavings,
    afterCC,
    ccOwedForGoals,
    ccClaimReceivable,
    savingsClaimReceivable,
    pendingClaimRows: pendingClaimSummary.count,
    claimReceivableForGoals,
    remainingBudget: remainingBudgetReserve,
    unpaidGoalBills,
    externallyFundedBills: Math.max(0, budgetPosition.bills.rows.reduce((sum,row)=>sum+Math.max(0,CashRules.cents(row.balance)),0)/100-unpaidGoalBills),
    remainingMonthlyExpenseBudget,
    extraAllowance: 0,
    extraAllowanceUsed: 0,
    extraAllowanceReserve: 0,
    monthlyBudgetBalance,
    futureSalaryHold: futureSalaryHold.total,
    futureSalaryHoldDetails: futureSalaryHold.details,
    futureSalaryGoalBuckets,
    futureSalaryGoalBucketTotal,
    futureSalaryTotal: futureSalaryHold.futureSalary,
    deployableAfterFutureBudget,
    currentMonthCash: position.cash,
    budgetPosition,
    deployableBeforeFloor,
    currentCashShortfall,
    deployable
  };
}

function buildFutureSalaryGoalBuckets(details = [], availableAfterFutureBudget = 0) {
  let remaining = Math.max(0, Number(availableAfterFutureBudget) || 0);
  return (details || []).map(item => {
    const surplus = Math.max(0, Number(item.futureSalary || 0) - Number(item.budgetReserve || item.reserve || 0));
    const goalBucket = Math.min(surplus, remaining);
    remaining = Math.max(0, remaining - goalBucket);
    return { ...item, surplus, goalBucket };
  });
}

function computeCurrentMonthBudgetPosition() {
  return computeBudgetPositionForMonth(new Date());
}

function isBudgetItemActiveForMonth(row, monthDate) {
  return CashRules.activeBudget(row,monthDate);
}

function computeBudgetPositionForMonth(monthDate) {
  const targetYear = monthDate.getFullYear();
  const targetMonth = monthDate.getMonth();
  const isTargetMonthExpense = row => {
    const d = parseExcelDate(row["Date"]);
    if (!d || d.getMonth() !== targetMonth || d.getFullYear() !== targetYear) return false;
    const cat = clean(row["Main Category"]).toLowerCase();
    return cat !== "income" && cat !== "transfer" && cat !== "saving goals";
  };

  const categoryLabels=new Map();
  const categoryKey=name=>clean(name).toLowerCase();
  const spentByType = {
    bills: new Map(),
    monthly: new Map()
  };

  allTxForGoals.filter(isTargetMonthExpense).forEach(row => {
    const main = clean(row["Main Category"]).toLowerCase();
    const bucket = main === "bills"
      ? "bills"
      : main === "monthly expenses"
        ? "monthly"
        : "";
    if (!bucket) return;

    const impactAmount = getClaimAdjustedExpenseAmount(row);
    if (impactAmount === 0) return;

    const subCategory = categoryKey(row["Sub Category"]);
    if(!categoryLabels.has(subCategory))categoryLabels.set(subCategory,clean(row["Sub Category"])||"(Uncategorised)");
    spentByType[bucket].set(
      subCategory,
      (spentByType[bucket].get(subCategory) || 0) + impactAmount
    );
  });

  const buildSection = (type, budgetRows, spentMap) => {
    const allocatedByCategory = new Map();
    const fundingByCategory = new Map();
    budgetRows.forEach(row => {
      const k=categoryKey(row.category);categoryLabels.set(k,row.category);
      allocatedByCategory.set(k, (allocatedByCategory.get(k) || 0) + CashRules.budgetAmount(row,monthDate));
      if (row.fundingAccount) fundingByCategory.set(k, row.fundingAccount);
    });

    const categoryNames = [...new Set([...allocatedByCategory.keys(), ...spentMap.keys()])];
    const rows = categoryNames.map(category => {
      const allocated = allocatedByCategory.get(category) || 0;
      const spent = spentMap.get(category) || 0;
      const balance = allocated - spent;
      const configuredFundingAccount = fundingByCategory.get(category) || "";
      const isMonthlyExpense = type === "monthly";
      const accountScope = { reserve: isMonthlyExpense || CashRules.protectsBill(configuredFundingAccount, goalSavingsAccts, allAccounts), source: configuredFundingAccount ? "budget-setting" : "unknown-account", account: configuredFundingAccount };
      // Monthly expenses are a shared reserve because their payment account varies.
      // Negative balances stay in the pool, so overspending reduces other remaining
      // monthly-expense budget before anything is considered available for Goals.
      const goalReserve = accountScope.reserve ? balance : 0;
      return {
        category:categoryLabels.get(category)||category,
        allocated,
        spent,
        balance,
        goalReserve,
        fundingAccount: configuredFundingAccount,
        accountScope,
        over: Math.max(0, spent - allocated),
        isUnbudgeted: allocated <= 0 && spent > 0
      };
    }).sort((a, b) => b.over - a.over || b.spent - a.spent);

    const allocated = rows.reduce((sum, row) => sum + row.allocated, 0);
    const spent = rows.reduce((sum, row) => sum + row.spent, 0);
    const balance = allocated - spent;
    const goalReserveRaw = rows.reduce((sum, row) => sum + row.goalReserve, 0);
    return { rows, allocated, spent, balance, goalReserve: Math.max(0, goalReserveRaw), goalReserveRaw, over: Math.max(0, spent - allocated) };
  };

  const bills = buildSection("bills", (budgetSummary.billsRows || []), spentByType.bills);
  const monthly = buildSection("monthly", (budgetSummary.monthlyRows || []), spentByType.monthly);
  const total = {
    allocated: bills.allocated + monthly.allocated,
    spent: bills.spent + monthly.spent,
    balance: bills.balance + monthly.balance,
    goalReserve: Math.max(0, (bills.goalReserveRaw || 0) + (monthly.goalReserveRaw || 0))
  };
  total.over = Math.max(0, total.spent - total.allocated);

  return { bills, monthly, total };
}

function getBudgetCategoryGoalAccountScope(type, category, targetYear, targetMonth) {
  const eligibleAccountKeys = new Set(goalSavingsAccts.map(accountKey));
  if (!eligibleAccountKeys.size) {
    return { reserve: true, source: "no-goal-accounts" };
  }

  const mainCategory = type === "bills" ? "bills" : "monthly expenses";
  const categoryKey = clean(category).toLowerCase();
  const matchingRows = allTxForGoals
    .map(row => ({ row, date: parseExcelDate(row["Date"]) }))
    .filter(item => item.date)
    .filter(item => clean(item.row["Main Category"]).toLowerCase() === mainCategory)
    .filter(item => clean(item.row["Sub Category"]).toLowerCase() === categoryKey)
    .filter(item => getClaimAdjustedExpenseAmount(item.row) > 0);

  const currentMonthRows = matchingRows.filter(item =>
    item.date.getFullYear() === targetYear && item.date.getMonth() === targetMonth
  );
  if (currentMonthRows.length) {
    const hasGoalAccountSpend = currentMonthRows.some(item => eligibleAccountKeys.has(accountKey(item.row["Account"])));
    return {
      reserve: hasGoalAccountSpend,
      source: hasGoalAccountSpend ? "current-goal-account" : "current-other-account"
    };
  }

  const monthEnd = new Date(targetYear, targetMonth + 1, 0, 23, 59, 59, 999);
  const mostRecent = matchingRows
    .filter(item => item.date <= monthEnd)
    .sort((a, b) => b.date - a.date)[0];

  if (!mostRecent) {
    return { reserve: true, source: "unknown-account" };
  }

  const isGoalAccount = eligibleAccountKeys.has(accountKey(mostRecent.row["Account"]));
  return {
    reserve: isGoalAccount,
    source: isGoalAccount ? "historical-goal-account" : "historical-other-account",
    account: clean(mostRecent.row["Account"])
  };
}

function computeFutureSalaryHold() {
   const hold=CashRules.futureSalaryHold(allTxForGoals,goalSavingsAccts,parseExcelDate,row=>isSalaryIncomeRow(row)&&!isBusinessTransaction(row,allAccounts),computeFutureMonthBudgetReserve);
  hold.details=hold.details.map(item=>({...item,label:formatMonthKeyLabel(item.monthKey)}));
  return hold;
}

function computeFutureMonthBudgetReserve(monthDate) {
  return cachedGoalCalculation("budget:" + monthDate.getTime(), () => calculateFutureMonthBudgetReserve(monthDate));
}

function calculateFutureMonthBudgetReserve(monthDate) {
  return getFutureMonthBudgetBreakdown(monthDate).total;
}

function getFutureMonthBudgetBreakdown(monthDate) {
  const spending=cachedGoalCalculation("future-spending",()=>CashRules.futureSpending(allTxForGoals,parseExcelDate,getClaimAdjustedExpenseAmount));
  return CashRules.futureBudget(monthDate,budgetSummary.billsRows||[],budgetSummary.monthlyRows||[],goalSavingsAccts,allAccounts,spending);
}

function setHoldFutureSalaryBudget(enabled) {
  holdFutureSalaryBudget = !!enabled;
  localStorage.setItem("holdFutureSalaryBudget", holdFutureSalaryBudget ? "true" : "false");
  if (typeof refreshCompactGoalForecast === "function") refreshCompactGoalForecast();
  else if (typeof renderGoalsPage === "function") renderGoalsPage();
}

function setFutureSalaryBudgetOverride(value) {
  const raw = String(value ?? "").trim();
  const amount = raw === "" ? NaN : Number(raw);
  futureSalaryBudgetOverride = Number.isFinite(amount) && amount >= 0 ? amount : null;
  if (futureSalaryBudgetOverride === null) {
    localStorage.removeItem("futureSalaryBudgetOverride");
  } else {
    localStorage.setItem("futureSalaryBudgetOverride", String(futureSalaryBudgetOverride));
  }
  if (typeof refreshCompactGoalForecast === "function") refreshCompactGoalForecast();
  else if (typeof renderGoalsPage === "function") renderGoalsPage();
}

async function pullGoalBudgetFromExcel() {
  const status = document.getElementById("compactBudgetPullStatus");
  if (status) status.textContent = "Pulling Budget page...";
  try {
    const arrayBuffer = await downloadExcelFile(true);
    const workbook = XLSX.read(arrayBuffer, { type:"array" });
    const budgetSheet = workbook.Sheets["Budget Setup"];
    if (!budgetSheet) throw new Error("Sheet not found: Budget Setup");
    refreshGoalBudgetSummaryFromSheet(budgetSheet);
    setFutureSalaryBudgetOverride("");
    if (typeof refreshCompactGoalForecast === "function") refreshCompactGoalForecast();
    else if (typeof renderGoalsPage === "function") renderGoalsPage();
    const nextStatus = document.getElementById("compactBudgetPullStatus");
    if (nextStatus) nextStatus.textContent = "Budget pulled from Excel";
  } catch (err) {
    if (status) status.textContent = "Pull failed";
    alert("Failed to pull Budget page: " + err.message);
  }
}

function monthKeyFromDate(date) {
  return date.getFullYear() + "-" + String(date.getMonth() + 1).padStart(2, "0");
}

function formatMonthKeyLabel(monthKey) {
  const [year, month] = String(monthKey).split("-").map(Number);
  if (!Number.isFinite(year) || !Number.isFinite(month)) return monthKey;
  return new Date(year, month - 1, 1).toLocaleDateString("en-SG", { month:"short", year:"numeric" });
}

function computePendingClaimReceivableForAccounts(txData, accountNames) {
  const affectedAccounts = new Set((accountNames || []).map(accountKey));
  return (txData || []).reduce((sum, row) => {
    if (!affectedAccounts.has(accountKey(getClaimReceivableAccount(row)))) return sum;
    return sum + getPendingClaimReceivableAmount(row);
  }, 0);
}

function computePendingClaimSummary(txData) {
  return {total:CashRules.pendingClaims(txData||[]),count:(txData||[]).filter(row=>CashRules.pendingClaims([row])>0).length};
}

function computeGoalClaimRisk(dep, totalAssigned) {
  const pendingClaims = Math.max(0, dep.claimReceivableForGoals || 0);
  const cashOnlyDeployable = dep.deployable;
  const cashOnlyUnassigned = cashOnlyDeployable - totalAssigned;
  const assignedFromPendingClaims = goalAssignmentFunding(dep).reduce((sum,p)=>sum+p.claims,0);

  return {
    pendingClaims,
    cashOnlyDeployable,
    cashOnlyUnassigned,
    assignedFromPendingClaims
  };
}

function claimRiskMessage(risk) {
  if (risk.assignedFromPendingClaims > 0) {
    return `${formatCurrency(risk.assignedFromPendingClaims)} relies on pending claims. Cash-only balance: ${formatCurrency(risk.cashOnlyUnassigned)}.`;
  }
  return `Allocations are cash-covered. Cash-only balance: ${formatCurrency(risk.cashOnlyUnassigned)}.`;
}

function goalPriorityValue(goal) {
  return ({ Critical:0, High:1, Medium:2, Low:3 })[goal?.urgency] ?? 2;
}

function isForcePriorityGoal(goal) {
  return Number(goal?.priority || 0) > 0;
}

function goalDeadlineSortValue(goal) {
  if (Number.isFinite(goal?.deadlineMo)) return goal.deadlineMo;
  return goal?.endDate || null;
}

function goalOriginalIndex(goal) {
  return Number.isFinite(goal?.originalIdx) ? goal.originalIdx : (Number.isFinite(goal?.idx) ? goal.idx : 0);
}

// Funding group is a hard tier, not a display label. Explicit stored group
// wins; legacy goals use the same classification as the Goals UI.
function goalFundingGroup(goal) {
  if (goal?.group === "Needs" || goal?.group === "Wants") return goal.group;
  return goal?.insuranceManaged || goal?.propertyTaxManaged || goal?.taxManaged ||
    /tax|insurance|emergency/i.test(goal?.name || "") ? "Needs" : "Wants";
}

function compareGoalPriorityOrder(a, b) {
  const groupDiff = Number(goalFundingGroup(a) === "Wants") - Number(goalFundingGroup(b) === "Wants");
  if (groupDiff) return groupDiff;
  const forcedDiff = (isForcePriorityGoal(b) ? 1 : 0) - (isForcePriorityGoal(a) ? 1 : 0);
  if (forcedDiff !== 0) return forcedDiff;

  const aDeadline = goalDeadlineSortValue(a);
  const bDeadline = goalDeadlineSortValue(b);
  if (aDeadline !== null && bDeadline !== null) {
    if (aDeadline < bDeadline) return -1;
    if (aDeadline > bDeadline) return 1;
  }
  if (aDeadline !== null) return -1;
  if (bDeadline !== null) return 1;

  const uDiff = goalPriorityValue(a) - goalPriorityValue(b);
  if (uDiff !== 0) return uDiff;

  return goalOriginalIndex(a) - goalOriginalIndex(b);
}

function getPrioritizedGoalIndexes() {
  return goalsData
    .map((g, idx) => ({ ...g, originalIdx: idx }))
    .sort(compareGoalPriorityOrder)
    .map(g => g.originalIdx);
}

function computeGoalPendingClaimExposure(dep) {
  return goalAssignmentFunding(dep).map(p=>p.claims);
}

function buildAllocStatusTags(remaining, isFullyFunded, pendingExposure, baseRemaining=remaining) {
  const statusTag = isFullyFunded
    ? `<span class="alloc-done-tag">✓ Fully funded</span>`
    : baseRemaining > 0
      ? `<span class="alloc-need-tag">${formatCurrency(baseRemaining)} base left</span>`
      : remaining > 0
      ? `<span class="alloc-need-tag">${formatCurrency(remaining)} buffer left</span>`
      : `<span class="alloc-done-tag">✓ Done</span>`;
  const claimTag = pendingExposure > 0
    ? `<span class="alloc-claim-tag">${formatCurrency(pendingExposure)} claim-backed</span>`
    : "";
  return `<div class="alloc-tag-stack">${statusTag}${claimTag}</div>`;
}

// ─── Render Page ──────────────────────────────────────────────────

function renderGoalsPage() {
  const container = document.getElementById("goalsContainer");
  const fundingOpen = document.getElementById("goalFundingDetails")?.open || false;
  container.innerHTML = "";

  const today = new Date();
  const dep   = computeDeployableBalance();

  // ── 1. Account Selector ──
  const savingsAccountOptions = allAccounts.filter(a => a.type === "Savings");
  const selectedGoalAccountCount = goalSavingsAccts.length;
  const selectedGoalAccountBalance = goalSavingsAccts.reduce((sum, account) => sum + (savingsBalances[account] || 0), 0);
  const acctCheckboxes = savingsAccountOptions.map(a => {
    const checked = goalSavingsAccts.includes(a.name) ? "checked" : "";
    return `<label class="acct-check-label">
      <input type="checkbox" value="${escapeHtml(a.name)}" ${checked} onchange="toggleGoalAccount(this)">
      <span>${escapeHtml(a.name)}</span>
      <span class="acct-bal ${(savingsBalances[a.name]||0)>=0?'green':'red'}">${formatCurrency(savingsBalances[a.name]||0)}</span>
    </label>`;
  }).join("");

  container.innerHTML += `
    <details class="goals-panel acct-selector-panel collapsible-panel">
      <summary class="panel-header">
        <span class="panel-icon">▦</span>
        <h2>Goal Savings Accounts</h2>
        <span class="simple-account-summary">${selectedGoalAccountCount} selected · ${formatCurrency(selectedGoalAccountBalance)}</span>
        <span class="panel-caret">▾</span>
      </summary>
      <div class="acct-checklist">${acctCheckboxes || '<span style="color:var(--muted);font-size:13px;">No savings accounts found. Add them in <a href="accounts.html">Accounts & Setup</a>.</span>'}</div>
    </details>
  `;

  // ── 2. Available Balance + Fund Allocator ──
  const depClass = dep.deployable >= 0 ? "green" : "red";
  const totalAllocatedToGoals = goalsData.reduce((s,g)=>s+g.manualSaved,0);
  const unassigned = dep.deployable - totalAllocatedToGoals;
  const claimRisk = computeGoalClaimRisk(dep, totalAllocatedToGoals);
  const budgetBalance = dep.monthlyBudgetBalance || 0;
  const budgetIsOver = budgetBalance < 0;
  const futureReserve = Math.max(0, dep.futureSalaryHold || 0);
  const futureReserveDetails = dep.futureSalaryHoldDetails || [];
  const futureReserveBreakdown = futureReserveDetails
    .map(item => `${escapeHtml(item.label)}: ${formatCurrency(item.reserve)} held`)
    .join(" · ");
  const grossCapacity = dep.rawSavings + Math.max(0, claimRisk.pendingClaims || 0);
  const heldCapacity = Math.max(0, grossCapacity - dep.deployable);
  const capacityPct = grossCapacity > 0
    ? Math.min(100, Math.max(0, (dep.deployable / grossCapacity) * 100))
    : 0;
  const capacityChips = [
    claimRisk.pendingClaims > 0
      ? { kind:"in", label:"Pending claims", value:"+" + formatCurrency(claimRisk.pendingClaims), detail:"not received" }
      : null,
    ccOwed > 0
      ? { kind:"out", label:"Cards", value:"−" + formatCurrency(ccOwed) }
      : null,
    dep.remainingBudget > 0
      ? { kind:"out", label:"This month budget", value:"−" + formatCurrency(dep.remainingBudget) }
      : null,
    futureReserve > 0
      ? { kind:"out", label:"Future salary", value:"−" + formatCurrency(futureReserve), detail:futureReserveBreakdown }
      : null,
    budgetIsOver
      ? { kind:"warn", label:"Budget overrun", value:formatCurrency(budgetBalance) }
      : null
  ].filter(Boolean);
  const capacityChipHtml = capacityChips.length > 0
    ? capacityChips.map(chip => `
        <span class="capacity-chip ${chip.kind}">
          <span>${escapeHtml(chip.label)}</span>
          <strong>${chip.value}</strong>
          ${chip.detail ? `<small>${escapeHtml(chip.detail)}</small>` : ""}
        </span>`).join("")
    : `<span class="capacity-chip neutral"><span>No holds</span><strong>${formatCurrency(0)}</strong></span>`;
  const cashOnlyMetricHtml = claimRisk.pendingClaims > 0 ? `
        <div class="capacity-metric">
          <span>Cash-backed</span>
          <strong class="${claimRisk.cashOnlyDeployable>=0?'green':'red'}">${formatCurrency(claimRisk.cashOnlyDeployable)}</strong>
        </div>` : "";
  const claimCashMetricHtml = claimRisk.pendingClaims > 0 ? `
        <div class="capacity-metric claim-cash-metric ${claimRisk.cashOnlyUnassigned>=0?'':'warn-row'}" id="claimCashRow">
          <span id="claimCashLabel">${claimRisk.cashOnlyUnassigned>=0 ? "Cash-only left" : "Claim-backed"}</span>
          <strong class="${claimRisk.cashOnlyUnassigned>=0?'green':'red'}" id="liveCashOnlyUnassigned">${formatCurrency(claimRisk.cashOnlyUnassigned)}</strong>
        </div>
        <div class="claim-risk-note ${claimRisk.assignedFromPendingClaims>0?'active':'safe'}" id="claimRiskNote">
          <strong id="claimRiskTitle">${claimRisk.assignedFromPendingClaims>0 ? "Claim-backed allocation" : "Cash-covered allocation"}</strong>
          <span id="claimRiskBody">${claimRiskMessage(claimRisk)}</span>
        </div>` : "";
  const claimExposureByGoal = computeGoalPendingClaimExposure(dep);

  // Build per-goal allocator rows
  const allocatorRows = goalsData.map((g, idx) => {
    const savedViaGoalTx  = getSavedViaTransactions(g.name);
    const spentViaGoalTx  = getGoalSpentViaTransactions(g.name);
    const effectiveTarget = g.target * (1 + (g.goalBuffer || 0) / 100);
    const totalSaved      = g.manualSaved + savedViaGoalTx;
    const baseRemaining   = Math.max(0, g.target - totalSaved);
    const remaining       = Math.max(0, effectiveTarget - totalSaved);
    const pct             = effectiveTarget > 0 ? Math.min(100,(totalSaved/effectiveTarget)*100) : 0;
    const urgColor        = { Critical:"#dc2626", High:"#ea580c", Medium:"#ca8a04", Low:"#16a34a" };
    const overTarget      = totalSaved >= effectiveTarget;
    const pendingExposure = claimExposureByGoal[idx] || 0;
    const bufferLabel     = g.goalBuffer > 0 ? ` <span style="color:var(--muted);font-size:11px;">(+${g.goalBuffer}% buffer)</span>` : "";
    const priorityChecked = isForcePriorityGoal(g) ? "checked" : "";
    const priorityBadge = isForcePriorityGoal(g) ? `<span class="alloc-priority-badge">Forced</span>` : "";
    const spentText = spentViaGoalTx > 0 ? ` &nbsp;·&nbsp; ${formatCurrency(spentViaGoalTx)} already spent` : "";
    return `
      <div class="alloc-row" id="allocRow_${idx}">
        <div class="alloc-name-col">
          <span class="alloc-dot" style="background:${g.color};"></span>
          <div>
            <div class="alloc-name">${escapeHtml(g.name)}${bufferLabel} ${priorityBadge}</div>
            <div class="alloc-sub">${formatCurrency(totalSaved)} covered / ${formatCurrency(effectiveTarget)} target${spentText} &nbsp;·&nbsp; <span style="color:${urgColor[g.urgency]||'#ca8a04'}">${g.urgency}</span></div>
            <label class="alloc-force-label" title="Force this goal above urgency and deadline order">
              <input type="checkbox" ${priorityChecked} onchange="onPriorityChange(${idx}, this.checked)">
              <span>Force</span>
            </label>
          </div>
        </div>
        <div class="alloc-bar-col">
          <div class="alloc-pbar"><div class="alloc-pfill" style="width:${pct.toFixed(1)}%;background:${overTarget?'#16a34a':g.color};"></div></div>
          <span class="alloc-pct">${pct.toFixed(0)}%</span>
        </div>
        <div class="alloc-input-col">
          <div style="display:flex;gap:6px;align-items:center;">
            <div class="alloc-input-wrap">
              <span class="alloc-currency">$</span>
              <input class="alloc-input" type="number" step="1" min="0"
                id="allocAmt_${idx}" value="${g.manualSaved}"
                onchange="onAllocChange(${idx}, this.value)"
                oninput="onAllocInput(${idx}, this.value)">
            </div>
            <div class="alloc-buffer-inp-wrap" title="Extra % buffer above target (e.g. 5 = 5% extra)">
              <span class="alloc-currency" style="background:#fff7ed;color:#ea580c;border-color:#fed7aa;">+</span>
              <input class="alloc-input" type="number" step="1" min="0" max="100"
                id="allocBuf_${idx}" value="${g.goalBuffer||0}"
                placeholder="0"
                title="Personal buffer above target as % (e.g. 10 = 10% extra)"
                onchange="onBufferChange(${idx}, this.value)"
                style="width:60px;">
              <span style="font-size:11px;color:#ea580c;margin-left:2px;">%</span>
            </div>
          </div>
          <div id="allocTag_${idx}">
            ${buildAllocStatusTags(remaining, overTarget, pendingExposure, baseRemaining)}
          </div>
        </div>
      </div>`;
  }).join("");

  // Overspend alert
  const overspendAlert = unassigned < 0 ? `
    <div class="overspend-alert">
      <div class="overspend-icon">⚠️</div>
      <div class="overspend-body">
        <strong>Over-assigned by ${formatCurrency(Math.abs(unassigned))}</strong>
        <span>Your budget or CC balance changed and goals now exceed your available balance. Reduce allocations or add more savings.</span>
        <button class="btn-rebalance" onclick="smartAssign()">Rebalance</button>
      </div>
    </div>` : "";

  container.innerHTML += `
    <div class="goals-panel balance-panel">
      <div class="panel-header">
        <span class="panel-icon">◎</span>
        <h2>Allocate Funds</h2>
        <span class="panel-hint goals-autosave-status" id="allocAutosaveStatus">Autosaves to Excel</span>
      </div>
      ${overspendAlert}
      <div class="goals-summary-grid">
        <div class="summary-metric primary">
          <span>Available</span>
          <strong class="${depClass}">${formatCurrency(dep.deployable)}</strong>
        </div>
        <div class="summary-metric">
          <span>Allocated</span>
          <strong id="liveTotalAssigned">${formatCurrency(totalAllocatedToGoals)}</strong>
        </div>
        <div class="summary-metric ${unassigned>=0?'':'warn-row'}" id="unassignedMetric">
          <span>Unallocated</span>
          <strong class="${unassigned>=0?'green':'red'}" id="liveUnassigned">${formatCurrency(unassigned)}</strong>
        </div>
        ${claimCashMetricHtml}
      </div>
      <div class="balance-layout">
      <details class="capacity-details">
        <summary>
          <span>Balance details</span>
          <span>${formatCurrency(dep.rawSavings)} selected cash · ${formatCurrency(heldCapacity)} held back</span>
        </summary>
        <div class="capacity-details-body">
          <div class="capacity-flow">
            <div class="capacity-hero">
              <div>
                <span class="capacity-label">Available incl. reimbursements</span>
                <strong class="capacity-value ${depClass}">${formatCurrency(dep.deployable)}</strong>
                <span class="capacity-source">From ${formatCurrency(dep.rawSavings)} selected cash</span>
              </div>
              <div class="capacity-side">
                <span>Held back</span>
                <strong>${formatCurrency(heldCapacity)}</strong>
              </div>
            </div>
            <div class="capacity-meter" aria-label="Available capacity">
              <div class="capacity-meter-fill ${depClass}" style="width:${capacityPct.toFixed(1)}%;"></div>
            </div>
            <div class="capacity-meter-caption">
              <span>${capacityPct.toFixed(0)}% available</span>
              <span>${formatCurrency(grossCapacity)} gross capacity</span>
            </div>
            <div class="capacity-chips">${capacityChipHtml}</div>
          </div>
        </div>
      </details>

      ${goalsData.length > 0 ? `
      <div class="alloc-section">
        <div class="alloc-header">
          <span class="alloc-title">Goals</span>
          <div class="alloc-header-actions">
            <button class="btn-smart-assign" onclick="smartAssign()">Smart Assign</button>
          </div>
        </div>
        <div class="alloc-rows">${allocatorRows}</div>
        <div class="alloc-footer">
          <div class="alloc-unassigned-bar-wrap">
            <div class="alloc-unassigned-label">Unallocated: <strong id="liveUnassignedBar">${formatCurrency(unassigned)}</strong></div>
            <div class="alloc-ubar-track">
              <div class="alloc-ubar-fill ${unassigned>=0?'green':'red'}" id="liveUnassignedFill"
                style="width:${dep.deployable>0?Math.min(100,Math.max(0,(unassigned/dep.deployable)*100)).toFixed(1):0}%;"></div>
            </div>
          </div>
        </div>
      </div>` : ""}
      </div>
    </div>
  `;


  // ── 3. Add Goal Form ──
  container.innerHTML += `
    <div class="goals-panel add-goal-panel" id="addGoalPanel">
      <div class="panel-header" style="cursor:pointer;" onclick="toggleAddForm()">
        <span class="panel-icon">＋</span>
        <h2>Add New Goal</h2>
        <span class="panel-hint" id="addFormToggleHint">New goal</span>
      </div>
      <div id="addGoalFormBody" style="display:none;margin-top:16px;">
        <div class="goal-form-grid">
          <div class="gf-group full"><label>Goal Name</label><input type="text" id="gf_name" placeholder="e.g. Emergency Fund, Japan Trip, New Laptop"></div>
          <div class="gf-group"><label>Target Amount (SGD)</label><input type="number" id="gf_target" step="1" placeholder="10000" oninput="_updateAddGoalCalc()"></div>

          <div class="gf-group">
            <label>Target Deadline</label>
            <input type="date" id="gf_end" oninput="_updateAddGoalCalc()">
          </div>
          <div class="gf-group">
            <label>Start Date
              <span class="gf-label-hint" id="gf_start_hint" style="font-size:11px;font-weight:400;color:var(--muted);margin-left:6px;"></span>
            </label>
            <input type="date" id="gf_start" value="${toDateInputValue(today)}" oninput="_updateAddGoalCalc()">
            <div id="gf_start_suggestions" class="gf-suggestions" style="display:none;"></div>
          </div>

          <div class="gf-group">
            <label>Monthly Allocation (SGD)
              <span style="font-size:11px;font-weight:400;color:var(--muted);margin-left:6px;">auto-calculated</span>
            </label>
            <div class="gf-alloc-display" id="gf_alloc_display">
              <span class="gf-alloc-amount" id="gf_alloc_computed">—</span>
              <span class="gf-alloc-override-link" onclick="_toggleAllocOverride()">override</span>
            </div>
            <input type="number" id="gf_alloc" step="1" placeholder="override amount" style="display:none;margin-top:6px;">
            <input type="hidden" id="gf_alloc_final" value="0">
          </div>

          <div class="gf-group">
            <label>Priority</label>
            <select id="gf_urgency">
              <option value="Critical">🔴 Critical — must hit deadline</option>
              <option value="High">🟠 High — important, some flex</option>
              <option value="Medium" selected>🟡 Medium — steady progress</option>
              <option value="Low">🟢 Low — nice to have</option>
            </select>
          </div>
          <div class="gf-group">
            <label>Smart Assign Override</label>
            <label class="goal-force-check">
              <input type="checkbox" id="gf_priority">
              <span>Force above urgency</span>
            </label>
          </div>
          <div class="gf-group"><label>Color Tag (auto-assigned)</label><input type="color" id="gf_color" value="#4caf50" style="height:38px;padding:2px 4px;border-radius:6px;border:1px solid var(--border);width:100%;"></div>
          <div class="gf-group full"><label>Notes</label><input type="text" id="gf_notes" placeholder="Optional description or motivation"></div>
        </div>

        <!-- Calc summary -->
        <div id="gf_calc_summary" class="gf-calc-summary" style="display:none;"></div>

        <div style="display:flex;gap:10px;margin-top:16px;">
          <button class="btn-primary" onclick="addGoal()">Add Goal</button>
          <button class="btn-secondary" onclick="toggleAddForm()">Cancel</button>
        </div>
      </div>
    </div>
  `;

  // ── 6. Goal Cards ──
  const sorted = [...goalsData]
    .map((g,i) => ({...g, originalIdx:i}))
    .sort(compareGoalPriorityOrder);

  if (sorted.length === 0) {
    container.innerHTML += `<div class="goals-panel" style="padding:32px;text-align:center;color:var(--muted);">No goals yet — add your first one above!</div>`;
  } else {
    const goalsGrid = document.createElement("div");
    goalsGrid.className = "goals-grid";
    goalsGrid.id = "goalCardsGrid";
    container.appendChild(goalsGrid);
    sorted.forEach(goal => renderGoalCard(goal, goal.originalIdx, goalsGrid));
  }

  if (goalsData.length > 0) {
    const salaryOutlierNote = historicalStats.salaryOutlierCount > 0
      ? `<div class="stats-note">Excluded ${historicalStats.salaryOutlierCount} salary spike${historicalStats.salaryOutlierCount === 1 ? "" : "s"} from recurring income${historicalStats.salaryOutlierMonths?.length ? `: ${historicalStats.salaryOutlierMonths.map(escapeHtml).join(", ")}` : ""}.</div>`
      : "";
    container.insertAdjacentHTML("beforeend", `
      <details class="goals-panel analysis-panel collapsible-panel" id="goalInsightsPanel" ontoggle="if (this.open) refreshGoalInsightPanels()">
        <summary class="panel-header">
          <span class="panel-icon">▤</span>
          <h2>Analysis</h2>
          <span class="panel-hint">Savings pattern, checks, and forecast</span>
          <span class="panel-count-pill">${formatCurrency(historicalStats.avgMonthlySavings)}/mo avg savings</span>
          <span class="panel-caret">▾</span>
        </summary>
        <div class="collapsible-body analysis-stack" id="goalAnalysisBody">
          <details class="goals-panel stats-panel collapsible-panel">
            <summary class="panel-header">
              <span class="panel-icon">▥</span>
              <h2>Savings Pattern</h2>
              <span class="panel-count-pill">${historicalStats.months} months</span>
              <span class="panel-caret">▾</span>
            </summary>
            <div class="collapsible-body">
              <div class="stats-grid">
                <div class="stat-item"><span class="stat-l">Recurring salary</span><span class="stat-v green">${formatCurrency(historicalStats.avgMonthlyIncome)}</span></div>
                <div class="stat-item"><span class="stat-l">Avg expenses</span><span class="stat-v red">${formatCurrency(historicalStats.avgMonthlyExpenses)}</span></div>
                <div class="stat-item"><span class="stat-l">Avg savings</span><span class="stat-v ${historicalStats.avgMonthlySavings>=0?'green':'red'}">${formatCurrency(historicalStats.avgMonthlySavings)}</span></div>
                <div class="stat-item"><span class="stat-l">Budget committed</span><span class="stat-v">${formatCurrency(budgetSummary.billsTotal+budgetSummary.monthlyTotal)}/mo</span></div>
              </div>
              ${salaryOutlierNote}
            </div>
          </details>
          <div id="goalRealismRegion"></div>
          <div id="goalMotivationRegion"></div>
        </div>
      </details>
    `);
    const analysisBody = document.getElementById("goalAnalysisBody");
    if (analysisBody) {
      renderIncomeBoostsPanel(analysisBody);
      analysisBody.insertAdjacentHTML("beforeend", `<div id="goalForecastRegion"></div>`);
    }
  }

  // ── 7. Autosave status ──
  container.insertAdjacentHTML("beforeend", `
    <div style="margin-top:8px;padding-bottom:40px;display:flex;gap:12px;align-items:center;flex-wrap:wrap;">
      <span class="panel-hint goals-autosave-status" id="goalsAutosaveStatus">Autosaves to Excel</span>
    </div>
  `);

  const funding = document.createElement("details");
  funding.id = "goalFundingDetails";
  funding.className = "simple-details";
  funding.open = fundingOpen;
  funding.innerHTML = '<summary>Manage funding & accounts</summary><div class="simple-details-body"></div>';
  const fundingBody = funding.querySelector("div");
  [container.querySelector(".balance-panel"), container.querySelector(".acct-selector-panel")]
    .filter(Boolean).forEach(panel => fundingBody.appendChild(panel));
  const grid = document.getElementById("goalCardsGrid");
  const addPanel = document.getElementById("addGoalPanel");
  container.prepend(funding);
  funding.after(addPanel);
  if (grid) addPanel.after(grid);

  if (document.getElementById("goalInsightsPanel")?.open) refreshGoalInsightPanels();
}

const GOAL_COLORS = [
  "#4caf50","#2196f3","#9c27b0","#ff9800","#e91e63",
  "#00bcd4","#ff5722","#3f51b5","#8bc34a","#f44336",
  "#009688","#673ab7","#cddc39","#795548","#607d8b"
];

function getNextGoalColor() {
  const usedColors = new Set(goalsData.map(g => (g.color||"").toLowerCase()));
  const free = GOAL_COLORS.find(c => !usedColors.has(c.toLowerCase()));
  return free || GOAL_COLORS[goalsData.length % GOAL_COLORS.length];
}

function _refreshAllocUI() {
  const dep = computeDeployableBalance();
  const totalAssigned = goalsData.reduce((s,g)=>s+g.manualSaved, 0);
  const unassigned = dep.deployable - totalAssigned;
  const claimRisk = computeGoalClaimRisk(dep, totalAssigned);
  const claimExposureByGoal = computeGoalPendingClaimExposure(dep);
  const unassignedPct = dep.deployable > 0
    ? Math.min(100, Math.max(0, (unassigned / dep.deployable) * 100))
    : 0;

  const elTotal   = document.getElementById("liveTotalAssigned");
  const elUna     = document.getElementById("liveUnassigned");
  const elUnaBar  = document.getElementById("liveUnassignedBar");
  const elUnaFill = document.getElementById("liveUnassignedFill");
  const elCashOnly = document.getElementById("liveCashOnlyUnassigned");
  const claimCashLabel = document.getElementById("claimCashLabel");
  const claimCashRow = document.getElementById("claimCashRow");
  const claimRiskNote = document.getElementById("claimRiskNote");
  const claimRiskTitle = document.getElementById("claimRiskTitle");
  const claimRiskBody = document.getElementById("claimRiskBody");
  const unassignedMetric = document.getElementById("unassignedMetric");

  if (elTotal)   elTotal.textContent = formatCurrency(totalAssigned);
  if (elUna)     { elUna.textContent = formatCurrency(unassigned); elUna.className = unassigned>=0?"green":"red"; }
  if (elUnaBar)  { elUnaBar.textContent = formatCurrency(unassigned); }
  if (elUnaFill) { elUnaFill.style.width = unassignedPct.toFixed(1) + "%"; elUnaFill.className = "alloc-ubar-fill " + (unassigned>=0?"green":"red"); }
  if (elCashOnly) {
    elCashOnly.textContent = formatCurrency(claimRisk.cashOnlyUnassigned);
    elCashOnly.className = claimRisk.cashOnlyUnassigned>=0?"green":"red";
  }
  if (claimCashLabel) {
    claimCashLabel.textContent = claimRisk.cashOnlyUnassigned>=0 ? "Cash-only left" : "Claim-backed";
  }
  if (claimCashRow) {
    claimCashRow.className = "capacity-metric claim-cash-metric " + (claimRisk.cashOnlyUnassigned>=0 ? "" : "warn-row");
  }
  if (unassignedMetric) {
    unassignedMetric.className = "capacity-metric " + (unassigned>=0 ? "" : "warn-row");
  }
  if (claimRiskNote) {
    claimRiskNote.className = "claim-risk-note " + (claimRisk.assignedFromPendingClaims>0 ? "active" : "safe");
  }
  if (claimRiskTitle) {
    claimRiskTitle.textContent = claimRisk.assignedFromPendingClaims>0
      ? "Claim-backed allocation"
      : "Cash-covered allocation";
  }
  if (claimRiskBody) claimRiskBody.textContent = claimRiskMessage(claimRisk);

  // Show/hide overspend alert dynamically
  const alertEl = document.querySelector(".overspend-alert");
  if (alertEl) {
    alertEl.style.display = unassigned < 0 ? "flex" : "none";
    const strong = alertEl.querySelector("strong");
    if (strong) strong.textContent = "Over-assigned by " + formatCurrency(Math.abs(unassigned));
  }

  // Refresh per-goal remaining tags and progress
  goalsData.forEach((g, idx) => {
    const savedViaGoalTx  = getSavedViaTransactions(g.name);
    const spentViaGoalTx  = getGoalSpentViaTransactions(g.name);
    const effectiveTarget = g.target * (1 + (g.goalBuffer || 0) / 100);
    const totalSaved      = g.manualSaved + savedViaGoalTx;
    const baseRemaining   = Math.max(0, g.target - totalSaved);
    const remaining       = effectiveTarget - totalSaved;
    const pct             = effectiveTarget > 0 ? Math.min(100,(totalSaved/effectiveTarget)*100) : 0;
    const pendingExposure = claimExposureByGoal[idx] || 0;
    const row             = document.getElementById("allocRow_" + idx);
    if (!row) return;
    const fill     = row.querySelector(".alloc-pfill");
    const pctLabel = row.querySelector(".alloc-pct");
    const subLabel = row.querySelector(".alloc-sub");
    const tagDiv   = document.getElementById("allocTag_" + idx);
    if (fill)     { fill.style.width = pct.toFixed(1) + "%"; fill.style.background = totalSaved>=effectiveTarget?"#16a34a":g.color; }
    if (pctLabel)  pctLabel.textContent = pct.toFixed(0) + "%";
    if (subLabel) {
      const spentText = spentViaGoalTx > 0 ? " &nbsp;·&nbsp; " + formatCurrency(spentViaGoalTx) + " already spent" : "";
      subLabel.innerHTML = formatCurrency(totalSaved) + " covered / " + formatCurrency(effectiveTarget) + " target" + spentText + " &nbsp;·&nbsp; <span style='color:" + ({Critical:"#dc2626",High:"#ea580c",Medium:"#ca8a04",Low:"#16a34a"}[g.urgency]||"#ca8a04") + "'>" + g.urgency + "</span>";
    }
    if (tagDiv) {
      tagDiv.innerHTML = buildAllocStatusTags(remaining, totalSaved >= effectiveTarget, pendingExposure, baseRemaining);
    }
  });
}

function refreshGoalCardsGrid() {
  const grid = document.getElementById("goalCardsGrid");
  if (!grid) return;

  const sorted = [...goalsData]
    .map((g,i) => ({...g, originalIdx:i}))
    .sort(compareGoalPriorityOrder);

  grid.innerHTML = "";
  sorted.forEach(goal => renderGoalCard(goal, goal.originalIdx, grid));
}

function onAllocInput(idx, value) {
  const v = Math.max(0, parseFloat(value) || 0);
  goalsData[idx].manualSaved = v;
  // Clamp input to non-negative
  const inp = document.getElementById("allocAmt_" + idx);
  if (inp && parseFloat(inp.value) < 0) inp.value = 0;
  _refreshAllocUI();
  refreshGoalCardsGrid();
  scheduleGoalInsightRefresh();
  scheduleGoalsAutoSave();
}

function onAllocChange(idx, value) {
  const v = Math.max(0, parseFloat(value) || 0);
  goalsData[idx].manualSaved = v;
  const inp = document.getElementById("allocAmt_" + idx);
  if (inp) inp.value = v.toFixed(2);
  _refreshAllocUI();
  refreshGoalCardsGrid();
  scheduleGoalInsightRefresh();
  scheduleGoalsAutoSave();
}

function onBufferChange(idx, value) {
  const v = Math.min(100, Math.max(0, parseFloat(value) || 0));
  goalsData[idx].goalBuffer = v;
  const inp = document.getElementById("allocBuf_" + idx);
  if (inp) inp.value = v.toFixed(0);
  _refreshAllocUI();
  refreshGoalCardsGrid();
  scheduleGoalInsightRefresh();
  scheduleGoalsAutoSave();
}

function onPriorityChange(idx, checked) {
  if (!goalsData[idx]) return;
  goalsData[idx].priority = checked ? 1 : 0;
  renderGoalsPage();
  scheduleGoalsAutoSave();
}

/**
 * Smart Assign: fund base targets first, then use leftovers for each goal's buffer.
 * Cash is consumed first; if pending reimbursements are needed, the affected goal rows are tagged.
 * Any remaining deployable after all bases and buffers are filled stays as unassigned.
 */
function smartAssign() {
  const dep = computeDeployableBalance();
  const deployable = dep.deployable;
  if (deployable <= 0) {
    alert("No available balance to assign.");
    return;
  }

  let toDistribute = deployable;
  const prioritizedIndexes = getPrioritizedGoalIndexes();

  // Reset manual savings for goals that aren't already tx-covered
  goalsData.forEach((g, idx) => {
    const savedViaGoalTx  = getSavedViaTransactions(g.name);
    const effectiveTarget = g.target * (1 + (g.goalBuffer || 0) / 100);
    if (savedViaGoalTx < effectiveTarget) {
      goalsData[idx].manualSaved = 0;
    }
  });

  const forcedIndexes = prioritizedIndexes.filter(idx => isForcePriorityGoal(goalsData[idx]));
  const normalIndexes = prioritizedIndexes.filter(idx => !isForcePriorityGoal(goalsData[idx]));

  const assignToTarget = (indexes, targetForGoal) => {
    indexes.forEach(originalIdx => {
      if (toDistribute <= 0) return;

      const g = goalsData[originalIdx];
      const savedViaGoalTx = getSavedViaTransactions(g.name);
      const currentAssigned = goalsData[originalIdx].manualSaved || 0;
      const target = targetForGoal(g);
      const needManual = Math.max(0, target - savedViaGoalTx - currentAssigned);
      if (needManual <= 0) return;

      const assign = Math.min(toDistribute, needManual);
      goalsData[originalIdx].manualSaved = currentAssigned + assign;
      toDistribute = Math.max(0, toDistribute - assign);
    });
  };

  for (const group of ["Needs", "Wants"]) {
    const forced=forcedIndexes.filter(i=>goalFundingGroup(goalsData[i])===group);
    const normal=normalIndexes.filter(i=>goalFundingGroup(goalsData[i])===group);
    assignToTarget(forced, g => g.target);
    assignToTarget(forced, g => g.target * (1 + (g.goalBuffer || 0) / 100));
    assignToTarget(normal, g => g.target);
    assignToTarget(normal, g => g.target * (1 + (g.goalBuffer || 0) / 100));
  }

  // Update all input fields
  goalsData.forEach((g, idx) => {
    const inp = document.getElementById("allocAmt_" + idx);
    if (inp) inp.value = g.manualSaved.toFixed(2);
  });

  _refreshAllocUI();
  refreshGoalCardsGrid();
  refreshGoalInsightPanels();

  const totalAssigned = goalsData.reduce((s,g)=>s+g.manualSaved, 0);
  const remaining = dep.deployable - totalAssigned;
  const finalRisk = computeGoalClaimRisk(dep, totalAssigned);
  log("Smart Assign complete. Unallocated: " + formatCurrency(remaining) + (finalRisk.assignedFromPendingClaims > 0 ? " | claim-backed: " + formatCurrency(finalRisk.assignedFromPendingClaims) : ""));
  scheduleGoalsAutoSave(150);
}

async function saveAllocations() {
  try {
    log("Saving allocations...");
    await persistGoalsToExcel({ silent: false, includeBoosts: false });
    log("Allocations saved.");
    const btns = document.querySelectorAll(".alloc-footer .btn-primary");
    btns.forEach(b => { const orig = b.textContent; b.textContent = "✅ Saved!"; setTimeout(()=>{ b.textContent = orig; }, 2000); });
  } catch(err) {
    log("SAVE ERROR: " + err.message);
    alert("Failed to save: " + err.message);
  }
}

// ─── Savings Timeline Chart ────────────────────────────────────────
// Plots % progress (0–100%) per goal so all goals are visible on the same axis.
// Shows: actual progress line, linear "on-track" guide, deadline marker, deficit zone.
// Income boosts (scheduled budget savings) shift the monthly alloc from a set month.

let timelineChart = null;
let goalInsightsRefreshTimer = null;

function refreshGoalInsightPanels() {
  const insightsPanel = document.getElementById("goalInsightsPanel");
  if (insightsPanel && !insightsPanel.open) return;

  const realismRegion = document.getElementById("goalRealismRegion");
  const motivationRegion = document.getElementById("goalMotivationRegion");
  const forecastRegion = document.getElementById("goalForecastRegion");
  if (!realismRegion && !motivationRegion && !forecastRegion) return;

  const dep = computeDeployableBalance();

  if (realismRegion) {
    realismRegion.innerHTML = "";
    if (goalsData.length > 0) renderRealismCheck(realismRegion, dep);
  }

  if (motivationRegion) {
    motivationRegion.innerHTML = "";
    if (goalsData.length > 0) renderBudgetGoalMotivation(motivationRegion, dep);
  }

  if (forecastRegion) {
    if (timelineChart) {
      timelineChart.destroy();
      timelineChart = null;
    }
    forecastRegion.innerHTML = "";
    if (goalsData.length > 0) {
      renderSavingsTimeline(forecastRegion, dep);
      renderGoalGanttTimeline(forecastRegion);
    }
  }
}

function scheduleGoalInsightRefresh() {
  clearTimeout(goalInsightsRefreshTimer);
  goalInsightsRefreshTimer = setTimeout(refreshGoalInsightPanels, 220);
}

// ── Future Cashflow Changes ───────────────────────────────────────
// Stored separately from Budget metadata; saved to Excel in AF2
// Each item: { label, kind ("boost"|"reduce"), frequency ("monthly"|"once"|"yearly"), amount, fromMonth (YYYY-MM), toMonth (YYYY-MM or ""), toGoal (name or "any") }
// Monthly + blank toMonth means permanent. Once uses fromMonth only. Yearly repeats in the fromMonth calendar month.
let incomeBoosts = [];
const BOOSTS_RANGE = "AF2:AF2"; // single cell, JSON-stringified; AE2 is reserved for Budget metadata

function loadIncomeBoosts(budgetSheet) {
  const cell = budgetSheet["AF2"];
  try {
    const raw = cell ? String(cell.v ?? "").trim() : "";
    incomeBoosts = raw ? JSON.parse(raw) : [];
    incomeBoosts = _normaliseIncomeBoosts(incomeBoosts, false);
    incomeBoostsDirty = false;
  } catch {
    incomeBoosts = [];
    incomeBoostsDirty = false;
  }
}

async function saveIncomeBoosts() {
  try {
    incomeBoosts = _normaliseIncomeBoosts(incomeBoosts, true);
    await writeBudgetSetupRange(BOOSTS_RANGE, [[JSON.stringify(incomeBoosts)]]);
    incomeBoostsDirty = false;
    log("Cashflow changes saved.");
  } catch(err) {
    log("Cashflow save failed: " + err.message);
    throw err;
  }
}

function renderIncomeBoostsPanel(container) {
  const panel = document.createElement("details");
  panel.className = "goals-panel collapsible-panel";
  panel.id = "boostsPanel";
  _redrawBoostsPanel(panel);
  container.appendChild(panel);
}
function _normaliseBoostMonth(value) { return CashRules.adjustmentMonth(value); }

function _monthToDateValue(monthValue) {
  const m = _normaliseBoostMonth(monthValue);
  return m || "";
}

function _monthDisplayValue(monthValue, emptyLabel="") {
  const m = _normaliseBoostMonth(monthValue);
  return m ? formatMonthKeyLabel(m) : emptyLabel;
}

function _dateValueToMonth(dateValue) {
  return _normaliseBoostMonth(dateValue);
}

function _normaliseBoostKind(item) { return CashRules.adjustmentKind(item); }
function _normaliseBoostFrequency(item) { return CashRules.adjustmentFrequency(item); }

function _normaliseIncomeBoosts(list, dropEmpty=false) {
  return (Array.isArray(list) ? list : [])
    .map(b => {
      const kind = _normaliseBoostKind(b);
      const frequency = _normaliseBoostFrequency(b);
      return {
        ...b,
        kind,
        frequency,
        amount: Math.abs(Number(b?.amount || 0) || 0),
        fromMonth: _normaliseBoostMonth(b?.fromMonth),
        toMonth: frequency === "once" ? "" : _normaliseBoostMonth(b?.toMonth),
        toGoal: kind === "reduce" ? "any" : (b?.toGoal || "any")
      };
    })
    .filter(b => {
      if (!dropEmpty) return true;
      return clean(b.label) || b.amount > 0 || b.fromMonth || b.toMonth;
    });
}

function _boostSignedAmount(item) {
  const amount = Math.abs(Number(item?.amount || 0) || 0);
  return _normaliseBoostKind(item) === "reduce" ? -amount : amount;
}

function _boostAmountCadence(item) {
  const frequency = _normaliseBoostFrequency(item);
  if (frequency === "once") return "once";
  if (frequency === "yearly") return "/yr";
  return "/mo";
}

function _boostSignedAmountLabel(item) {
  const signed = _boostSignedAmount(item);
  const sign = signed < 0 ? "-" : "+";
  return `${sign}${formatCurrency(Math.abs(signed))}${_boostAmountCadence(item)}`;
}

function _forEachBoostActiveMonth(item, months, monthOffsetFromToday, callback) {
  const fromMonth = _normaliseBoostMonth(item?.fromMonth);
  if (!fromMonth || !item?.amount) return;

  const fromMoRaw = monthOffsetFromToday(fromMonth);
  if (fromMoRaw === null) return;

  const frequency = _normaliseBoostFrequency(item);
  const rawToMonth = frequency === "once" ? fromMonth : _normaliseBoostMonth(item?.toMonth);
  const toMoRaw = rawToMonth ? monthOffsetFromToday(rawToMonth) : months - 1;
  const toMo = Math.min(months - 1, toMoRaw === null ? months - 1 : toMoRaw);
  const fromMo = frequency === "once" ? fromMoRaw : Math.max(0, fromMoRaw);

  if (toMo < 0 || fromMo >= months || toMo < fromMo) return;

  for (let m = Math.max(0, fromMo); m <= toMo; m++) {
    if (frequency === "yearly" && ((m - fromMoRaw) % 12 !== 0)) continue;
    callback(m, item);
  }
}

function _isBoostActiveInMonth(item, monthIndex, months, monthOffsetFromToday) {
  let active = false;
  _forEachBoostActiveMonth(item, months, monthOffsetFromToday, m => {
    if (m === monthIndex) active = true;
  });
  return active;
}

function _openNativePicker(el) {
  if (!el || typeof el.showPicker !== "function") return;
  try { el.showPicker(); } catch {}
}

function _toggleBoostMonthPicker(index, field) {
  const hostId = `boostDateControl_${index}_${field}`;
  const host = document.getElementById(hostId);
  if (!host) return;
  const existing = host.querySelector(".boost-month-picker");
  _closeBoostMonthPickers();
  if (existing) return;

  const current = _normaliseBoostMonth(incomeBoosts[index]?.[field]) || _normaliseBoostMonth(incomeBoosts[index]?.fromMonth);
  const now = new Date();
  const year = current ? Number(current.slice(0, 4)) : now.getFullYear();
  _renderBoostMonthPicker(index, field, Number.isFinite(year) ? year : now.getFullYear());
}

function _closeBoostMonthPickers() {
  document.querySelectorAll(".boost-month-picker").forEach(el => el.remove());
}

function _renderBoostMonthPicker(index, field, year) {
  const host = document.getElementById(`boostDateControl_${index}_${field}`);
  if (!host) return;
  host.querySelector(".boost-month-picker")?.remove();
  const monthNames = ["Jan","Feb","Mar","Apr","May","Jun","Jul","Aug","Sep","Oct","Nov","Dec"];
  const current = _normaliseBoostMonth(incomeBoosts[index]?.[field]);
  const picker = document.createElement("div");
  picker.className = "boost-month-picker";
  picker.dataset.year = String(year);
  picker.innerHTML = `
    <div class="bmp-head">
      <button type="button" onclick="_shiftBoostPickerYear(${index}, '${field}', -1)">‹</button>
      <strong>${year}</strong>
      <button type="button" onclick="_shiftBoostPickerYear(${index}, '${field}', 1)">›</button>
    </div>
    <div class="bmp-grid">
      ${monthNames.map((label, monthIdx) => {
        const value = `${year}-${String(monthIdx + 1).padStart(2, "0")}`;
        return `<button type="button" class="${current === value ? "active" : ""}" onclick="_selectBoostMonth(${index}, '${field}', '${value}')">${label}</button>`;
      }).join("")}
    </div>
    ${field === "toMonth" ? `<button type="button" class="bmp-clear" onclick="_selectBoostMonth(${index}, '${field}', '')">No end</button>` : ""}
  `;
  host.appendChild(picker);
}

function _shiftBoostPickerYear(index, field, delta) {
  const host = document.getElementById(`boostDateControl_${index}_${field}`);
  const currentYear = Number(host?.querySelector(".boost-month-picker")?.dataset.year);
  const nextYear = (Number.isFinite(currentYear) ? currentYear : new Date().getFullYear()) + delta;
  _renderBoostMonthPicker(index, field, nextYear);
}

function _selectBoostMonth(index, field, monthValue) {
  _setBoostDate(index, field, monthValue);
  _closeBoostMonthPickers();
}

function _markIncomeBoostsDirty() {
  incomeBoostsDirty = true;
  const el = document.getElementById("boostAutosaveStatus");
  if (el) {
    el.textContent = "Unsaved cashflow";
    el.className = "panel-hint goals-autosave-status";
  }
}

function _setBoostDate(index, field, dateValue) {
  if (!incomeBoosts[index]) return;
  incomeBoosts[index][field] = _dateValueToMonth(dateValue);
  _redrawBoostsPanel(document.getElementById("boostsPanel"));
  scheduleGoalInsightRefresh();
  _markIncomeBoostsDirty();
}

function _setBoostKind(index, kind) {
  if (!incomeBoosts[index]) return;
  incomeBoosts[index].kind = kind === "reduce" ? "reduce" : "boost";
  if (incomeBoosts[index].kind === "reduce") incomeBoosts[index].toGoal = "any";
  _redrawBoostsPanel(document.getElementById("boostsPanel"));
  scheduleGoalInsightRefresh();
  _markIncomeBoostsDirty();
}

function _setBoostFrequency(index, frequency) {
  if (!incomeBoosts[index]) return;
  incomeBoosts[index].frequency = _normaliseBoostFrequency({ frequency });
  if (incomeBoosts[index].frequency === "once") incomeBoosts[index].toMonth = "";
  _redrawBoostsPanel(document.getElementById("boostsPanel"));
  scheduleGoalInsightRefresh();
  _markIncomeBoostsDirty();
}

function _setBoostLabel(index, value) {
  if (!incomeBoosts[index]) return;
  incomeBoosts[index].label = value;
  scheduleGoalInsightRefresh();
  _markIncomeBoostsDirty();
}

function _setBoostAmount(index, value) {
  if (!incomeBoosts[index]) return;
  incomeBoosts[index].amount = Math.abs(Number(value) || 0);
  scheduleGoalInsightRefresh();
  _markIncomeBoostsDirty();
}

function _setBoostGoal(index, value) {
  if (!incomeBoosts[index]) return;
  incomeBoosts[index].toGoal = value;
  scheduleGoalInsightRefresh();
  _markIncomeBoostsDirty();
}

function _addIncomeBoost(kind) {
  incomeBoosts.push({ label:"", kind, frequency:"monthly", amount:0, fromMonth:"", toMonth:"", toGoal:"any" });
  _redrawBoostsPanel(document.getElementById("boostsPanel"));
  scheduleGoalInsightRefresh();
  _markIncomeBoostsDirty();
}

function _deleteIncomeBoost(index) {
  incomeBoosts.splice(index, 1);
  _redrawBoostsPanel(document.getElementById("boostsPanel"));
  scheduleGoalInsightRefresh();
  _markIncomeBoostsDirty();
}

async function _saveIncomeBoostsFromPanel() {
  let status = document.getElementById("boostAutosaveStatus");
  try {
    if (status) {
      status.textContent = "Saving...";
      status.className = "panel-hint goals-autosave-status";
    }
    await saveIncomeBoosts();
    _redrawBoostsPanel(document.getElementById("boostsPanel"));
    refreshGoalInsightPanels();
    status = document.getElementById("boostAutosaveStatus");
    if (status) {
      status.textContent = "Saved to Excel";
      status.className = "panel-hint goals-autosave-status ok";
    }
  } catch(err) {
    status = document.getElementById("boostAutosaveStatus");
    if (status) {
      status.textContent = "Save failed";
      status.className = "panel-hint goals-autosave-status error";
    }
    alert("Failed to save cashflow: " + err.message);
  }
}

function _redrawBoostsPanel(panel) {
  if (!panel) return;
  const wasOpen = panel.open;
  const changeCount = incomeBoosts.length;
  const rows = incomeBoosts.map((b,i) => {
    b.kind = _normaliseBoostKind(b);
    b.frequency = _normaliseBoostFrequency(b);
    b.amount = Math.abs(Number(b.amount || 0) || 0);
    b.fromMonth = _normaliseBoostMonth(b.fromMonth);
    b.toMonth = b.frequency === "once" ? "" : _normaliseBoostMonth(b.toMonth);
    if (b.kind === "reduce") b.toGoal = "any";
    const isReduction = b.kind === "reduce";
    const isOnce = b.frequency === "once";
    const durationClass = b.frequency === "monthly" && !b.toMonth ? "permanent" : (isOnce ? "once" : "temporary");
    const cadence = _boostAmountCadence(b);
    const untilFieldHtml = isOnce ? "" : `
            <div class="boost-date-group">
              <span class="boost-date-label">Until</span>
              <div class="boost-date-control" id="boostDateControl_${i}_toMonth">
                <input class="boost-month-input" type="text" value="${_monthDisplayValue(b.toMonth, "No end")}" placeholder="No end" readonly
                  onclick="_toggleBoostMonthPicker(${i}, 'toMonth')">
                <button type="button" class="boost-date-btn" title="Open month picker" onclick="_toggleBoostMonthPicker(${i}, 'toMonth')">▾</button>
              </div>
            </div>`;
    return `
      <div class="boost-row" id="boostRow_${i}">
        <div class="boost-cell boost-label-cell">
          <input class="boost-input" value="${escapeHtml(b.label || "")}" placeholder="${isReduction ? "e.g. rent increase" : "e.g. PPHS ended"}"
            oninput="_setBoostLabel(${i}, this.value)">
        </div>
        <div class="boost-cell boost-kind-cell">
          <select class="boost-select boost-kind-select ${isReduction ? "reduce" : "boost"}" onchange="_setBoostKind(${i}, this.value)">
            <option value="boost" ${!isReduction ? "selected" : ""}>Increase savings</option>
            <option value="reduce" ${isReduction ? "selected" : ""}>Reduce savings</option>
          </select>
        </div>
        <div class="boost-cell boost-repeat-cell">
          <select class="boost-select" onchange="_setBoostFrequency(${i}, this.value)">
            <option value="monthly" ${b.frequency==="monthly"?"selected":""}>Monthly</option>
            <option value="once" ${b.frequency==="once"?"selected":""}>Once</option>
            <option value="yearly" ${b.frequency==="yearly"?"selected":""}>Yearly</option>
          </select>
        </div>
        <div class="boost-cell boost-amt-cell">
          <div class="boost-amt-wrap">
            <span class="boost-currency ${isReduction ? "reduce" : "boost"}">${isReduction ? "− $" : "+ $"}</span>
            <input class="boost-input boost-number" type="number" step="1" min="0" value="${b.amount}"
              oninput="_setBoostAmount(${i}, this.value)" placeholder="0">
            <span class="boost-per-mo">${cadence}</span>
          </div>
        </div>
        <div class="boost-cell boost-dates-cell">
          <div class="boost-dates-row">
            <div class="boost-date-group">
              <span class="boost-date-label">${isOnce ? "Month" : "From"}</span>
              <div class="boost-date-control" id="boostDateControl_${i}_fromMonth">
                <input class="boost-month-input" type="text" value="${_monthDisplayValue(b.fromMonth)}" placeholder="Pick month" readonly
                  onclick="_toggleBoostMonthPicker(${i}, 'fromMonth')">
                <button type="button" class="boost-date-btn" title="Open month picker" onclick="_toggleBoostMonthPicker(${i}, 'fromMonth')">▾</button>
              </div>
            </div>
            ${untilFieldHtml}
            <span class="boost-duration-tag ${durationClass}">
              ${_boostDurationLabel(b)}
            </span>
          </div>
        </div>
        <div class="boost-cell boost-goal-cell">
          <select class="boost-select" ${isReduction ? "disabled" : ""} onchange="_setBoostGoal(${i}, this.value)">
            <option value="any" ${b.toGoal==="any"?"selected":""}>${isReduction ? "Savings pool" : "Any goal (pool)"}</option>
            ${isReduction ? "" : goalsData.map(g=>`<option value="${escapeHtml(g.name)}" ${b.toGoal===g.name?"selected":""}>${escapeHtml(g.name)}</option>`).join("")}
          </select>
        </div>
        <div class="boost-cell boost-del-cell">
          <button class="boost-del-btn" onclick="_deleteIncomeBoost(${i})">✕</button>
        </div>
      </div>`;
  }).join("");

  panel.innerHTML = `
    <summary class="panel-header">
      <span class="panel-icon">⚡</span>
      <h2>Cashflow Adjustments</h2>
      <span class="panel-hint">Forecast only</span>
      <span class="panel-count-pill">${changeCount} change${changeCount === 1 ? "" : "s"}</span>
      <span class="panel-caret">▾</span>
    </summary>
    <div class="collapsible-body">
    <div class="boost-table-header">
      <span class="boost-th boost-label-cell">Label</span>
      <span class="boost-th boost-kind-cell">Type</span>
      <span class="boost-th boost-repeat-cell">Repeat</span>
      <span class="boost-th boost-amt-cell">Amount</span>
      <span class="boost-th boost-dates-cell">Active Period</span>
      <span class="boost-th boost-goal-cell">Affect</span>
      <span class="boost-th boost-del-cell"></span>
    </div>
    <div id="boostRows">${rows || '<div style="padding:14px 0;font-size:13px;color:var(--muted);">No cashflow adjustments yet.</div>'}</div>
    <div style="display:flex;gap:10px;margin-top:14px;flex-wrap:wrap;align-items:center;border-top:1px solid var(--border);padding-top:14px;">
      <button class="btn-secondary btn-sm" onclick="_addIncomeBoost('boost')">
        + Increase
      </button>
      <button class="btn-secondary btn-sm" onclick="_addIncomeBoost('reduce')">
        − Reduction
      </button>
      <button class="btn-primary btn-sm" onclick="_saveIncomeBoostsFromPanel()">Save cashflow</button>
      <span class="panel-hint goals-autosave-status ${incomeBoostsDirty ? "" : "ok"}" id="boostAutosaveStatus">${incomeBoostsDirty ? "Unsaved cashflow" : "Saved to Excel"}</span>
    </div>
    </div>
  `;
  panel.open = wasOpen;
}

function _boostDurationLabel(itemOrFrom, maybeToMonth) {
  const item = typeof itemOrFrom === "object"
    ? itemOrFrom
    : { fromMonth:itemOrFrom, toMonth:maybeToMonth, frequency:"monthly" };
  const fromMonth = _normaliseBoostMonth(item.fromMonth);
  const toMonth = _normaliseBoostMonth(item.toMonth);
  const frequency = _normaliseBoostFrequency(item);

  if (!fromMonth) return "Pick start";
  if (frequency === "once") return `Once in ${formatMonthKeyLabel(fromMonth)}`;
  if (frequency === "yearly") return toMonth ? `Yearly until ${formatMonthKeyLabel(toMonth)}` : "Yearly";
  if (!toMonth) return "Permanent";

  const [fy, fm] = fromMonth.split("-").map(Number);
  const [ty, tm] = toMonth.split("-").map(Number);
  const months = (ty - fy) * 12 + (tm - fm) + 1;

  if (!Number.isFinite(months) || months <= 0) return "⚠ Invalid";
  if (months === 1) return "1 month";
  return months + " months";
}

function getRecordedFutureSalaryForMonth(monthDate) {
  return cachedGoalCalculation("salary:" + monthKeyFromDate(monthDate), () => calculateRecordedFutureSalaryForMonth(monthDate));
}

function getRecordedFutureSalaryRows(monthDate) {
  const targetKey=monthKeyFromDate(monthDate),eligibleAccountKeys=new Set(goalSavingsAccts.map(accountKey));
  return (allTxForGoals||[]).filter(row=>{
    const date=parseExcelDate(row["Date"]);
    return date&&monthKeyFromDate(date)===targetKey&&eligibleAccountKeys.has(accountKey(row["Account"]))&&isSalaryIncomeRow(row)&&!isBusinessTransaction(row,allAccounts)&&getAmount(row["Amount"])>0;
  });
}

function calculateRecordedFutureSalaryForMonth(monthDate) {
  return getRecordedFutureSalaryRows(monthDate).reduce((sum,row)=>sum+getAmount(row["Amount"]),0);
}

function getPlannedSavingsForMonth(monthDate) {
  const salary = Math.max(0, Number(historicalStats.avgMonthlyIncome) || 0);
  const budget = computeFutureMonthBudgetReserve(monthDate);
  const recordedSalary = getRecordedFutureSalaryForMonth(monthDate);

  // A future-dated salary transaction is already inside today's account balance.
  // computeDeployableBalance already protects that month's budget from it, so the
  // projection must not add the same salary (or subtract its budget) a second time.
  if (recordedSalary > 0) return 0;
  return Math.max(0, salary - budget);
}

function getNextMonthPlannedSavings() {
  const today = new Date();
  const date=new Date(today.getFullYear(),today.getMonth()+1,1);
  const recorded=getRecordedFutureSalaryForMonth(date);
  if(recorded>0)return computeDeployableBalance().futureSalaryGoalBuckets?.find(x=>x.monthKey===monthKeyFromDate(date))?.goalBucket||0;
  return getPlannedSavingsForMonth(date);
}

function getPlannedSavingsSchedule(monthCount = 12) {
  const model=withGoalCalculationCache(()=>buildGoalProjectionModel(monthCount+1,Math.max(60,monthCount+1)));
  return model.monthLedger.slice(1,monthCount+1).map((ledger,i)=>{
    const date=new Date(model.today.getFullYear(),model.today.getMonth()+i+1,1);
    return {date,salary:historicalStats.avgMonthlyIncome,budget:ledger.budget,recordedSalary:ledger.recordedSalary,
      salaryForDisplay:ledger.salary,adjustment:ledger.adjustment,
      shortfallAbsorbed:Math.max(0,ledger.carryIn-ledger.carryOut),
      earlyShortfall:ledger.recordedSalary?Math.max(0,ledger.salary-ledger.budget-ledger.base):0,
      releasedToday:ledger.base,planned:ledger.available,surplusIn:ledger.surplusIn,carryIn:ledger.carryIn,carryOut:ledger.carryOut,budgetDeficit:ledger.budgetDeficit};
  });
}

function renderPlannedSavingsSchedule(monthCount = 12) {
  return getPlannedSavingsSchedule(monthCount).map(item => {
    const label = item.date.toLocaleDateString("en-SG", { month:"short", year:"numeric" });
    const signedAdj = Number(item.adjustment || 0);
    return `<span class="cg-plan-month">
      <b>${label}</b>
      <strong>${formatCurrency(item.planned)} for goals</strong>
      <span class="cg-salary-math">
        <em><small>Income after budget</small>${formatCurrency(item.releasedToday)}</em>
        ${item.surplusIn ? `<i>+</i><em><small>Earlier unused funds</small>${formatCurrency(item.surplusIn)}</em>` : ""}
        ${item.budgetDeficit ? `<i>−</i><em><small>Budget shortfall</small>${formatCurrency(item.budgetDeficit)}</em>` : ""}
        ${item.carryIn ? `<i>−</i><em><small>Earlier shortfall</small>${formatCurrency(item.carryIn)}</em>` : ""}
        ${item.carryOut ? `<i>+</i><em><small>Uncovered deficit</small>${formatCurrency(item.carryOut)}</em>` : ""}
        ${signedAdj ? `<i>${signedAdj > 0 ? "+" : "−"}</i><em><small>Adjustment</small>${formatCurrency(Math.abs(signedAdj))}</em>` : ""}
        <i>=</i>
        <em class="result"><small>Goal cash</small>${formatCurrency(item.planned)}</em>
      </span>
      ${item.recordedSalary > 0 ? `<small class="cg-recorded-note">${formatCurrency(item.budget)} is protected for ${label}${item.earlyShortfall ? `; ${formatCurrency(item.earlyShortfall)} was used by current overspend` : ""}. The remainder stays in this month bucket.</small>` : ""}
    </span>`;
  }).join("");
}
// Recurring bills share the same allocator, with two payment calendar years
// starting at the earliest unpaid payment year. Paying the last bill in that
// year advances the window; the passage of time alone does not.
function buildGoalProjectionModel(minMonths = 18, maxMonths = 48, receivedOnly = false) {
  const original=goalsData;
  if(!original.some(g=>g.insuranceManaged&&goalsInsuranceState?.linkedName||g.propertyTaxAnnual&&g.endDate&&g.target>0))return buildSingleDeadlineGoalProjectionModel(minMonths,maxMonths,receivedOnly);
  const now=FinInsurance.today();
  const schedules=new Map(),windows=new Map();
  function paymentWindow(gi,firstDue){
    const firstYear=Number((firstDue||now).slice(0,4)),lastYear=firstYear+1;
    const until=lastYear+"-12-31";
    windows.set(gi,{firstYear,lastYear,until,cutoffMo:Math.max(0,(lastYear-Number(now.slice(0,4)))*12+12-Number(now.slice(5,7)))});
    return until;
  }
  original.forEach((g,gi)=>{
    if(g.insuranceManaged&&goalsInsuranceState?.linkedName){
      const until=paymentWindow(gi,FinInsurance.nextEvents(goalsInsuranceState)[0]?.due);
      schedules.set(gi,FinInsurance.schedule(goalsInsuranceState,until,now));
    }else if(g.propertyTaxAnnual&&g.endDate&&g.target>0){
      const until=paymentWindow(gi,g.endDate),stages=[];
      let due=g.endDate, start=now;
      while(due<=until){
        stages.push({fundBy:due,start,amount:g.target,current:stages.length===0,paymentYear:due.slice(0,4),events:[{due,amount:g.target}]});
        start=new Date(Date.parse(due+'T12:00:00Z')+86400000).toISOString().slice(0,10);
        due=FinInsurance.year(due);
      }
      schedules.set(gi,stages);
    }
  });
  if(!schedules.size)return buildSingleDeadlineGoalProjectionModel(minMonths,maxMonths,receivedOnly);
  const expanded=[],mapping=original.map(()=>[]),stageByIndex=new Map();
  original.forEach((g,gi)=>{
    if(!schedules.has(gi)){mapping[gi].push(expanded.length);expanded.push(g);return;}
    let saved=Math.max(0,+g.manualSaved||0);
    const stages=schedules.get(gi),{until,cutoffMo}=windows.get(gi);
    // Keep the parent's cash assignment accounted for even when no payment
    // falls inside the horizon; the placeholder has no bill or funding target.
    const entries=stages.length?stages:[{fundBy:until,start:now,amount:0,current:true,excluded:true}];
    entries.forEach((stage,i)=>{
      const assigned=Math.min(saved,stage.amount);saved=Math.max(0,saved-assigned);
      const idx=expanded.length;mapping[gi].push(idx);stageByIndex.set(idx,stage);
      expanded.push({...g,group:goalFundingGroup(g),name:'\u001frecurring:'+gi+':'+i,recurringParent:g.name,recurringCutoffMo:cutoffMo,insuranceManaged:false,target:stage.amount,manualSaved:assigned,monthlyAlloc:0,goalBuffer:0,startDate:stage.start,endDate:stage.fundBy});
    });
    if(saved>0)expanded[mapping[gi][0]].manualSaved+=saved;
  });
  let model;
  try {goalsData=expanded;model=buildSingleDeadlineGoalProjectionModel(minMonths,maxMonths,receivedOnly);}
  finally {goalsData=original;}
  const sumSeries=(indices,key)=>Array.from({length:model.MONTHS},(_,m)=>indices.reduce((s,i)=>s+(model[key][i]?.[m]||0),0));
  const summed={...model,recurringYearRows:{},emergencyFloor:{...model.emergencyFloor,idx:mapping.findIndex(indices=>indices.includes(model.emergencyFloor.idx))}};
  for(const key of ['allocationData','allocationBaseData','allocationCashflowData','advanceAllocationData','requiredMonthlyData'])summed[key]=mapping.map(indices=>sumSeries(indices,key));
  summed.assignmentFunding=mapping.map(indices=>indices.reduce((part,i)=>{
    const other=model.assignmentFunding[i];
    for(const key of ['cash','claims','unbacked','early'])part[key]+=other[key];
    for(const [month,value] of Object.entries(other.months))part.months[month]=(part.months[month]||0)+value;
    return part;
  },{cash:0,claims:0,unbacked:0,early:0,months:{}}));
  summed.progressDollars=mapping.map((indices,gi)=>sumSeries(schedules.has(gi)?indices.filter(i=>stageByIndex.get(i).current):indices,'progressDollars'));
  summed.goalState=mapping.map((indices,gi)=>{
    if(!schedules.has(gi))return {...model.goalState[indices[0]],idx:gi};
    const g=original[gi],window=windows.get(gi),currentIndices=indices.filter(i=>stageByIndex.get(i).current),states=currentIndices.map(i=>model.goalState[i]);
    const milestones=indices.filter(i=>!stageByIndex.get(i).excluded).map(i=>{
      const stage=stageByIndex.get(i),state=model.goalState[i],deadline=state.deadlineMo;
      const month=Math.min(model.MONTHS-1,Math.max(0,deadline??0));
      return {...stage,deadlineMo:deadline,projected:model.progressDollars[i][month],gap:Math.max(0,stage.amount-model.progressDollars[i][month]),initialSaved:Math.min(state.initialSaved,stage.amount),completedAt:state.completedAt,inRange:deadline<model.MONTHS};
    });
    const currentTarget=milestones.filter(x=>x.current).reduce((s,x)=>s+x.amount,0);
    const currentProgress=summed.progressDollars[gi],completion=currentProgress.findIndex(x=>x>=currentTarget-0.005);
    const currentBase=sumSeries(currentIndices,'allocationBaseData'),currentAdjustments=sumSeries(currentIndices,'allocationCashflowData');
    const gap=milestones.filter(x=>x.inRange).reduce((s,x)=>s+x.gap,0),unverified=milestones.some(x=>!x.inRange);
    const yearGroups=new Map();
    for(const i of indices){
      const stage=stageByIndex.get(i);if(stage.excluded)continue;
      const year=stage.paymentYear;if(!yearGroups.has(year))yearGroups.set(year,[]);yearGroups.get(year).push(i);
    }
    const rows=[...yearGroups].map(([year,parts])=>{
      const yearStates=parts.map(i=>model.goalState[i]),checks=milestones.filter(m=>m.paymentYear===year);
      const name=g.insuranceManaged?g.name:g.name.replace(/\s+\d{4}$/,'');
      return {name:name+' '+year,paymentYear:year,initialSaved:checks.reduce((s,m)=>s+m.initialSaved,0),manualAssigned:yearStates.reduce((s,x)=>s+x.manualAssigned,0),advanceAssigned:yearStates.reduce((s,x)=>s+x.advanceAssigned,0),effectiveTarget:yearStates.reduce((s,x)=>s+x.effectiveTarget,0),deadlineMo:Math.max(...yearStates.map(x=>x.deadlineMo)),completedAt:yearStates.every(x=>x.completedAt!==null)?Math.max(...yearStates.map(x=>x.completedAt)):null,insuranceMilestones:checks,recurringKind:g.insuranceManaged?'insurance':'propertyTax',allocation:sumSeries(parts,'allocationData')};
    });
    summed.recurringYearRows[gi]=rows;
    if(g.insuranceManaged)summed.insuranceYearRows=rows;
    // Retain existing checkpoint fields for the shared UI and compatibility.
    return {...states[0],idx:gi,name:g.name,recurringForecastYears:[window.firstYear,window.lastYear],recurringForecastUntil:window.until,recurringKind:g.insuranceManaged?'insurance':'propertyTax',baseTarget:currentTarget,effectiveTarget:currentTarget,initialSaved:states.reduce((s,x)=>s+Math.min(x.initialSaved,x.baseTarget),0),manualAssigned:indices.reduce((s,i)=>s+model.goalState[i].manualAssigned,0),saved:currentProgress.at(-1),deadlineMo:milestones.length?Math.max(...states.map(x=>x.deadlineMo)):null,startMo:0,completedAt:completion<0?null:completion,baseCompletedAt:completion<0?null:completion,insuranceCurrentBase:currentBase,insuranceCurrentAdjustments:currentAdjustments,insuranceMilestones:milestones,insuranceUnverified:unverified,insuranceGap:gap,plannedTotal:summed.allocationData[gi].reduce((s,x)=>s+x,0)};
  });
  return summed;
}

function buildSingleDeadlineGoalProjectionModel(minMonths = 18, maxMonths = 48, receivedOnly = false) {
  const today = new Date();
  const forecastBaseMonthly = getNextMonthPlannedSavings();
  const urgOrder = { Critical:0, High:1, Medium:2, Low:3 };

  function monthOffsetFromToday(dateValue) {
    if (!dateValue) return null;
    const p = String(dateValue).split("-");
    if (p.length < 2) return null;
    const y = Number(p[0]);
    const m = Number(p[1]) - 1;
    if (!Number.isFinite(y) || !Number.isFinite(m)) return null;
    return (y - today.getFullYear()) * 12 + (m - today.getMonth());
  }

  function monthLabel(offset, longForm=false) {
    return goalMonthFormatters[longForm ? 1 : 0].format(new Date(today.getFullYear(), today.getMonth() + offset, 1));
  }

  function relativeDeadlineText(completedMo, deadlineMo) {
    if (completedMo === null || deadlineMo === null) return "";
    const diff = deadlineMo - completedMo;
    if (diff > 0) return `${diff} month${diff === 1 ? "" : "s"} early`;
    if (diff === 0) return "on deadline";
    return `${Math.abs(diff)} month${Math.abs(diff) === 1 ? "" : "s"} late`;
  }

  function compareProjection(a, b) {
    return compareGoalPriorityOrder(a.gs, b.gs);
  }

  const depForTimeline = computeDeployableBalance();
  const assignmentFunding = goalAssignmentFunding(depForTimeline);
  const assignmentOrder=getPrioritizedGoalIndexes();
  const earlySalaryVisualByMonth = new Map((depForTimeline.futureSalaryGoalBuckets||[]).map(b=>[b.monthKey,Math.max(0,Number(b.goalBucket)||0)]));
  const floorStatus=emergencyFloorStatus(depForTimeline,assignmentFunding);
  const floorIndex=floorStatus.idx;
  const floorTarget=floorStatus.target;
  let floorCash=Math.max(0,floorStatus.funded-(assignmentFunding[floorIndex]?.early||0));
  const earlyAssignedTotal = assignmentFunding.reduce((sum,p)=>sum+p.early,0);
  const goalState = goalsData.map((g, gi) => {
    const txSaved = getSavedViaTransactions(g.name);
    const spentViaGoalTx = getGoalSpentViaTransactions(g.name);
    const initialSaved = Math.max(0,(Number(g.manualSaved)||0)-assignmentFunding[gi].early) + txSaved;
    const bufferPct = Number(g.goalBuffer || 0) || 0;
    const effectiveTarget = g.target * (1 + bufferPct / 100);
    const rawStartMo = monthOffsetFromToday(g.startDate) ?? 0;
    const startMo = Math.max(0, rawStartMo);
    const deadlineMo = monthOffsetFromToday(g.endDate);
    const savedMonthlyAlloc = Number(g.monthlyAlloc || 0) || 0;
    const suggestedNoDeadlineAlloc = deadlineMo === null && savedMonthlyAlloc <= 0 && forecastBaseMonthly > 0
      ? Math.round(forecastBaseMonthly * 0.3)
      : 0;

    return {
      idx: gi,
      recurringParent: g.recurringParent,
      recurringCutoffMo: g.recurringCutoffMo,
      name: g.name,
      group: goalFundingGroup(g),
      color: g.color || "#4caf50",
      urgency: g.urgency || "Medium",
      priority: Number(g.priority || 0) || 0,
      baseTarget: g.target,
      bufferPct,
      effectiveTarget,
      spentViaGoalTx,
      initialSaved,
      manualAssigned:Math.max(0,(Number(g.manualSaved)||0)-assignmentFunding[gi].early),
      advanceAssigned:assignmentFunding[gi].early,
      saved: Math.min(initialSaved, effectiveTarget),
      monthlyAlloc: savedMonthlyAlloc || suggestedNoDeadlineAlloc,
      monthlyAllocIsSuggested: savedMonthlyAlloc <= 0 && suggestedNoDeadlineAlloc > 0,
      rawStartMo,
      startMo,
      deadlineMo,
      completedAt: initialSaved >= effectiveTarget ? 0 : null,
      baseCompletedAt: initialSaved >= g.target ? 0 : null,
      plannedTotal: 0,
      waitMonths: 0,
    };
  });

  const maxDeadline = goalState.reduce((mx, gs) => Math.max(mx, gs.deadlineMo ?? 0), 0);
  const maxCompletionGuess = goalState.reduce((mx, gs) => {
    const forecastTarget = gs.deadlineMo !== null ? gs.baseTarget : gs.effectiveTarget;
    const remaining = Math.max(0, forecastTarget - gs.initialSaved);
    const monthly = Math.max(1, gs.monthlyAlloc || forecastBaseMonthly || 1);
    return Math.max(mx, gs.startMo + Math.ceil(remaining / monthly));
  }, 0);
  const lastReceivedMonth=Math.max(0,...[...earlySalaryVisualByMonth.keys()].map(monthOffsetFromToday));
  const MONTHS = Math.max(minMonths, Math.min(maxMonths, Math.max(maxDeadline, maxCompletionGuess,lastReceivedMonth) + 6));

  const labels = Array.from({ length: MONTHS }, (_, m) => monthLabel(m));
  const fullLabels = Array.from({ length: MONTHS }, (_, m) => monthLabel(m, true));
  const poolBoost = Array(MONTHS).fill(0);
  const adjustmentRows=Array.from({length:MONTHS},()=>[]);
  const recurringBoost = new Map();
  goalState.forEach(gs=>{if(gs.recurringParent&&!recurringBoost.has(gs.recurringParent))recurringBoost.set(gs.recurringParent,Array(MONTHS).fill(0));});
  const goalBoost = {};
  goalState.forEach(gs => { goalBoost[gs.name] = Array(MONTHS).fill(0); });

  if (goalsInsuranceState?.linkedName) {
    for (let m = 0; m < MONTHS; m++) {
      const reserve=insuranceReserveForMonth(new Date(today.getFullYear(),today.getMonth()+m,1));
      poolBoost[m]-=reserve;
      if(reserve)adjustmentRows[m].push({label:"Insurance reserve",amount:-reserve,frequency:"monthly",destination:"Shared goal funds",included:true});
    }
  }
  incomeBoosts.forEach(b => {
    const signedAmount = _boostSignedAmount(b);
    if(receivedOnly && signedAmount>0)return;
    _forEachBoostActiveMonth(b, MONTHS, monthOffsetFromToday, m => {
      let included=true, destination="Shared goal funds";
      if (signedAmount < 0 || b.toGoal === "any") {
        poolBoost[m] += signedAmount;
      } else if (goalBoost[b.toGoal]) {
        goalBoost[b.toGoal][m] += signedAmount; destination=b.toGoal;
      } else if (recurringBoost.has(b.toGoal)) {
        recurringBoost.get(b.toGoal)[m] += signedAmount; destination=b.toGoal;
      } else {
        included=false; destination=b.toGoal||"Unassigned";
      }
      adjustmentRows[m].push({label:clean(b.label)|| (signedAmount<0?"Cashflow reduction":"Extra income"),amount:signedAmount,frequency:_normaliseBoostFrequency(b),destination,included});
    });
  });

  const allocationData = goalState.map(() => Array(MONTHS).fill(0));
  const allocationBaseData = goalState.map(() => Array(MONTHS).fill(0));
  const allocationCashflowData = goalState.map(() => Array(MONTHS).fill(0));
  const progressDollars = goalState.map(() => Array(MONTHS).fill(0));
  const requiredMonthlyData = goalState.map(() => Array(MONTHS).fill(null));
  const monthLedger = [];
  const unallocatedData = Array(MONTHS).fill(0);
  const unallocatedBaseData = Array(MONTHS).fill(0);
  const unallocatedCashflowData = Array(MONTHS).fill(0);
  const cashflowReductionData = Array(MONTHS).fill(0);
  const forecastStartMonth = 0;

  // Opening assignments consume only the current-month pool. Advance
  // assignments enter as contributions in their recorded salary month.
  const manualAssignedNow = goalsData.reduce((sum, goal) => sum + Math.max(0, Number(goal.manualSaved || 0)), 0);
  const openingAssigned = Math.max(0,manualAssignedNow-earlyAssignedTotal);
  const currentMonthFunds=CashRules.planningTotal(depForTimeline.currentMonthCash??depForTimeline.deployable,depForTimeline.claimReceivableForGoals||0);
  const currentUnassignedGoalCash=Math.max(0,currentMonthFunds-openingAssigned);
  const advanceAllocationData=goalState.map(()=>Array(MONTHS).fill(0));
  // Only flexible shared contributions may move between goals. Manual
  // earmarks and goal-directed additions retain their original attribution.
  const sharedBase=goalState.map(()=>Array(MONTHS).fill(0));
  const sharedCashflow=goalState.map(()=>Array(MONTHS).fill(0));

  let deficitCarry = Math.max(0, Number(depForTimeline.currentCashShortfall) || 0) + Math.max(0, (CashRules.cents(manualAssignedNow)-CashRules.cents(goalAssignableFunds(depForTimeline)))/100);
  let surplusCarry=0;
  let conditionalCarry=0;
  const unassignedClaims=Math.max(0,(depForTimeline.claimReceivableForGoals||0)-assignmentFunding.reduce((sum,p)=>sum+p.claims,0));
  const floorProgress=Array(MONTHS).fill(0);
  const floorReady=()=>floorCash>=floorTarget-.005;
  // Protected floor contributions cannot be swapped back out for Wants.
  const creditFloor=(gi,amount,m)=>{if(gi!==floorIndex)return 0;const used=Math.min(Math.max(0,amount),Math.max(0,floorTarget-floorCash));floorCash+=used;return used;};

  function allocateToGoal(gs, gi, m, amount, source="base", targetCap=gs.effectiveTarget) {
    if(gs.recurringParent && m>gs.recurringCutoffMo)return 0;
    const cappedTarget = Math.min(gs.effectiveTarget, Math.max(0, targetCap));
    const remaining = Math.max(0, cappedTarget - gs.saved);
    const used = Math.min(Math.max(0, amount), remaining);
    if (used <= 0) return 0;

    gs.saved += used;
    gs.plannedTotal += used;
    allocationData[gi][m] += used;
    if (source === "cashflow") {
      allocationCashflowData[gi][m] += used;
    } else {
      allocationBaseData[gi][m] += used;
    }

    if (gs.baseCompletedAt === null && gs.saved >= gs.baseTarget) gs.baseCompletedAt = m;
    if (gs.completedAt === null && gs.saved >= gs.effectiveTarget) {
      gs.saved = gs.effectiveTarget;
      gs.completedAt = m;
    }
    return used;
  }

  function goalItems() {
    return goalState.map((gs, gi) => ({ gs, gi }));
  }

  function activeForcedTargetItems(m) {
    return goalItems()
      .filter(({ gs }) => m >= gs.startMo && isForcePriorityGoal(gs) && gs.saved < gs.effectiveTarget);
  }

  function activeBaseItems(m) {
    return goalItems()
      .filter(({ gs }) => m >= gs.startMo && gs.saved < gs.effectiveTarget);
  }

  function activeDeadlineBufferItems(m) {
    return goalItems()
      .filter(({ gs }) => (
        m >= gs.startMo &&
        gs.deadlineMo !== null &&
        (m <= gs.deadlineMo || isForcePriorityGoal(gs)) &&
        gs.saved >= gs.baseTarget &&
        gs.saved < gs.effectiveTarget
      ));
  }

  function activeOpenBufferItems(m) {
    return goalItems()
      .filter(({ gs }) => m >= gs.startMo && gs.deadlineMo === null && gs.saved >= gs.baseTarget && gs.saved < gs.effectiveTarget);
  }

  function isForecastSatisfied(gs, m) {
    if (gs.saved < gs.baseTarget) return false;
    if (gs.saved >= gs.effectiveTarget) return true;
    return gs.deadlineMo !== null && m > gs.deadlineMo && !isForcePriorityGoal(gs);
  }

  function targetCapForMonth(gs, m) {
    return gs.deadlineMo !== null && m > gs.deadlineMo && !isForcePriorityGoal(gs)
      ? gs.baseTarget
      : gs.effectiveTarget;
  }

  const needIncomplete = () => goalState.some(gs =>
    gs.group === "Needs" && gs.saved < gs.effectiveTarget - 0.005);

  for (let m = 0; m < MONTHS; m++) {
    const isForecastMonth = m >= forecastStartMonth;
    const forecastMonthDate = new Date(today.getFullYear(), today.getMonth() + m, 1);
    // Each received salary bucket enters its own month, never the opening pool.
    const visualEarlySalarySurplus = m > 0
      ? (earlySalaryVisualByMonth.get(monthKeyFromDate(forecastMonthDate)) || 0)
      : 0;
    const plannedBaseForMonth = m === 0
      ? currentUnassignedGoalCash
      : (earlySalaryVisualByMonth.has(monthKeyFromDate(forecastMonthDate)) ? visualEarlySalarySurplus : receivedOnly ? 0 : getPlannedSavingsForMonth(forecastMonthDate));
    const recordedSalary=m===0?0:getRecordedFutureSalaryForMonth(forecastMonthDate);
    const salaryExpected = m === 0 ? 0 : (recordedSalary || Math.max(0, historicalStats.avgMonthlyIncome || 0));
    const budgetExpected = m === 0 ? 0 : computeFutureMonthBudgetReserve(forecastMonthDate);
    const budgetDeficit = m > 0 && (!receivedOnly || recordedSalary>0) ? Math.max(0, budgetExpected - salaryExpected) : 0;
    const carryIn = deficitCarry;
    const surplusIn=surplusCarry;
    const reduction = Math.max(0, -poolBoost[m]);
    const netBase = plannedBaseForMonth + surplusIn - reduction - carryIn - budgetDeficit;
    let basePool = Math.max(0, netBase);
    let conditionalBase=Math.min(basePool,m===0?unassignedClaims:conditionalCarry);
    deficitCarry = Math.max(0, -netBase);
    let cashflowPool = isForecastMonth ? Math.max(0, poolBoost[m]) : 0;
    const directed = [...recurringBoost.values()].reduce((sum,series)=>sum+series[m],0) + goalState.reduce((sum, gs) => sum + (goalBoost[gs.name][m] || 0), 0);
    // All incoming forecast cash first covers a real cash deficit.
    let deficitPaidByBoost = Math.min(cashflowPool, deficitCarry);
    cashflowPool -= deficitPaidByBoost; deficitCarry -= deficitPaidByBoost;
    const ledger = { openingAssigned:m===0?openingAssigned:0, advanceAssigned:0, advanceRequested:0, salary:salaryExpected, recordedSalary, budget:budgetExpected, base:plannedBaseForMonth, adjustmentRows:adjustmentRows[m], adjustment:poolBoost[m]+directed, carryIn, surplusIn, budgetDeficit, carryOut:0, available:0, allocated:0, unallocated:0 };
    const monthPoolAvailable = basePool + cashflowPool;
    const monthPoolUsed = Array(goalState.length).fill(0);
    cashflowReductionData[m] = isForecastMonth ? -Math.max(0, -poolBoost[m]) : 0;

    const allocateFromForecastPool = (gs, gi, amount, targetCap=gs.effectiveTarget, cashOnly=false) => {
      let requested = Math.max(0, amount);
      let usedTotal = 0;

      if (requested > 0 && basePool > 0) {
        const baseUsed = allocateToGoal(gs, gi, m, Math.min(cashOnly?Math.max(0,basePool-conditionalBase):basePool, requested), "base", targetCap);
        const actual=Math.min(baseUsed,Math.max(0,basePool-conditionalBase));
        conditionalBase=Math.max(0,conditionalBase-(baseUsed-actual));
        sharedBase[gi][m] += baseUsed-creditFloor(gi,actual,m);
        basePool -= baseUsed;
        requested -= baseUsed;
        usedTotal += baseUsed;
      }

      if (requested > 0 && cashflowPool > 0 && (!cashOnly||m>0)) {
        const cashflowUsed = allocateToGoal(gs, gi, m, Math.min(cashflowPool, requested), "cashflow", targetCap);
        sharedCashflow[gi][m] += cashflowUsed-creditFloor(gi,m>0?cashflowUsed:0,m);
        cashflowPool -= cashflowUsed;
        requested -= cashflowUsed;
        usedTotal += cashflowUsed;
      }

      return usedTotal;
    };

    // Respect existing manual earmarks, but only fund them from received
    // month cash after reductions and deficits. Any unfunded portion remains
    // a goal shortfall for the ordinary allocator, not fictitious progress.
    const key=monthKeyFromDate(forecastMonthDate);
    let advanceBudget=Math.min(floorTarget?Math.max(0,basePool-conditionalBase):basePool,visualEarlySalarySurplus);
    for(const gi of assignmentOrder){
      const requested=assignmentFunding[gi].months[key]||0;
      if(!requested)continue;
      ledger.advanceRequested+=requested;
      const gs=goalState[gi];
      const used=allocateToGoal(gs,gi,m,Math.min(advanceBudget,requested),"base");
      advanceBudget-=used;basePool-=used;monthPoolUsed[gi]+=used;creditFloor(gi,used,m);
      advanceAllocationData[gi][m]=used;ledger.advanceAssigned+=used;
    }

    for(const [parent,series] of recurringBoost){
      let directed=series[m];
      const paid=Math.min(directed,deficitCarry);directed-=paid;deficitCarry-=paid;
      const deferredWant = (needIncomplete()||!floorReady()) && goalState.some(gs=>gs.recurringParent===parent&&gs.group==="Wants");
      if(deferredWant){
        adjustmentRows[m].filter(row=>row.destination===parent&&row.amount>0).forEach(row=>{row.destination=parent+" → shared funds (Needs first)";});
        cashflowPool+=directed;continue;
      }
      goalItems().filter(({gs})=>gs.recurringParent===parent&&m>=gs.startMo).sort(compareProjection).forEach(({gs,gi})=>{
        const used=allocateToGoal(gs,gi,m,directed,"cashflow",gs.baseTarget);
        directed-=used;monthPoolUsed[gi]+=used;
      });
      cashflowPool+=directed;
    }

    goalState.forEach((gs, gi) => {
      let boost = goalBoost[gs.name][m] || 0;
      const paid = Math.min(boost, deficitCarry); boost -= paid; deficitCarry -= paid;
      const deferredWant = gs.group === "Wants" && (needIncomplete()||!floorReady());
      if (deferredWant && boost > 0) {
        adjustmentRows[m].filter(row=>row.destination===gs.name&&row.amount>0).forEach(row=>{row.destination=gs.name+" → shared funds (Needs first)";});
      }
      const used = !deferredWant && m >= gs.startMo && !isForecastSatisfied(gs,m)
        ? allocateToGoal(gs, gi, m, boost, "cashflow", targetCapForMonth(gs,m)) : 0;
      monthPoolUsed[gi] += used;
      creditFloor(gi,m>0?used:0,m);
      cashflowPool += boost - used;
    });

    const allocatePhase = (items, targetForGoal, options={}) => {
      const ordered = items.slice().sort(compareProjection);
      const useRequired = options.required !== false;
      const useMonthly = options.monthly !== false;
      const useSpillover = options.spillover !== false;
      const useRequiredContribution = options.requiredContribution !== false;
      const useMonthlyContribution = options.monthlyContribution !== false;

      if (useRequired) {
        ordered.forEach(({ gs, gi }) => {
          if (gs.deadlineMo === null) return;
          const targetCap = targetForGoal(gs);
          const monthsLeft = Math.max(1, gs.deadlineMo - m + 1);
          requiredMonthlyData[gi][m] = Math.max(0, targetCap - gs.saved) / monthsLeft;
        });
      }

      if (useMonthly) {
        ordered.forEach(({ gs, gi }) => {
          const availablePool = basePool + cashflowPool;
          if (availablePool <= 0) return;
          const targetCap = targetForGoal(gs);
          const required = requiredMonthlyData[gi][m] || 0;
          const desired = Math.max(
            useRequiredContribution ? required : 0,
            useMonthlyContribution ? (gs.monthlyAlloc || 0) : 0
          );
          if (desired <= 0) return;
          const used = allocateFromForecastPool(gs, gi, Math.min(availablePool, desired), targetCap);
          monthPoolUsed[gi] += used;
        });

        ordered.forEach(({ gs, gi }) => {
          const availablePool = basePool + cashflowPool;
          if (availablePool <= 0) return;
          const targetCap = targetForGoal(gs);
          const desired = Math.max(0, (gs.monthlyAlloc || 0) - monthPoolUsed[gi]);
          const used = allocateFromForecastPool(gs, gi, Math.min(availablePool, desired), targetCap);
          monthPoolUsed[gi] += used;
        });
      }

      if (useSpillover) {
        ordered.forEach(({ gs, gi }) => {
          const availablePool = basePool + cashflowPool;
          if (availablePool <= 0) return;
          const targetCap = targetForGoal(gs);
          const used = allocateFromForecastPool(gs, gi, availablePool, targetCap);
          monthPoolUsed[gi] += used;
        });
      }
    };

    // Finish the entire Needs tier before any Wants phase. Sorting alone
    // is insufficient: a Want's required/monthly contribution would otherwise
    // run before the Needs spillover phase. Future ordinary Needs may be
    // prefunded. Future recurring Needs retain their separate saving windows;
    // any unused cash is carried until those checkpoints can be funded.
    const allocateGroup = group => {
      const inGroup = items => items.filter(({gs}) => gs.group === group);
      allocatePhase(inGroup(activeForcedTargetItems(m)), gs => gs.effectiveTarget, { required:false, monthly:false, spillover:true });
      allocatePhase(inGroup(activeBaseItems(m)), gs => gs.effectiveTarget, { spillover:false, monthlyContribution:false });
      allocatePhase(inGroup(activeDeadlineBufferItems(m)), gs => gs.effectiveTarget, { monthly:false, spillover:true });
      allocatePhase(inGroup(activeBaseItems(m)), gs => gs.effectiveTarget, { required:false, requiredContribution:false, monthlyContribution:true, spillover:false });
      allocatePhase(inGroup(activeBaseItems(m)), gs => gs.effectiveTarget, { required:false, monthly:false, spillover:true });
      allocatePhase(inGroup(activeOpenBufferItems(m)), gs => gs.effectiveTarget, { required:false, monthly:false, spillover:true });

      if (basePool + cashflowPool > 0) {
        const futureGoals = inGroup(goalItems())
          .filter(({ gs }) => gs.saved < (group==="Needs" ? gs.effectiveTarget : gs.baseTarget) &&
            (!gs.recurringParent || m >= gs.startMo)).sort(compareProjection);
        futureGoals.forEach(({ gs, gi }) => {
          const availablePool = basePool + cashflowPool;
          if (availablePool <= 0) return;
          const used = allocateFromForecastPool(gs, gi, availablePool, group==="Needs" ? gs.effectiveTarget : gs.baseTarget);
          monthPoolUsed[gi] += used;
        });
      }
    };
    if(floorIndex>=0&&!floorReady()){
      // Immediate essential deadlines outrank the floor; do not fund Wants
      // with claims or anticipated income while the real cash floor is short.
      const urgent=goalItems().filter(({gs,gi})=>gi!==floorIndex&&gs.group==="Needs"&&gs.deadlineMo!==null&&gs.deadlineMo<=m+1&&m>=gs.startMo);
      allocatePhase(urgent,gs=>gs.effectiveTarget,{required:false,monthly:false,spillover:true});
      const gs=goalState[floorIndex];
      const capacity=Math.max(0,basePool-conditionalBase)+(m>0?cashflowPool:0);
      const requested=Math.min(capacity,Math.max(0,floorTarget-floorCash));
      allocateFromForecastPool(gs,floorIndex,requested,gs.effectiveTarget,true);
    }
    allocateGroup("Needs");
    if (!needIncomplete()&&floorReady()) allocateGroup("Wants");
    floorProgress[m]=floorCash;
    ledger.wantsDeferredForFloor=!floorReady();
    ledger.wantsDeferredForNeeds = needIncomplete()||!floorReady();
    ledger.reservedForFutureNeeds = ledger.wantsDeferredForNeeds ? Math.max(0,basePool+cashflowPool) : 0;

    ledger.carryOut = deficitCarry;
    ledger.allocated = allocationData.reduce((sum,row) => sum + row[m],0);
    ledger.unallocated = Math.max(0,basePool+cashflowPool);
    ledger.available = ledger.allocated + ledger.unallocated;
    surplusCarry=ledger.unallocated;
    conditionalCarry=conditionalBase;
    monthLedger.push(ledger);
    unallocatedBaseData[m] = Math.max(0, basePool);
    unallocatedCashflowData[m] = Math.max(0, cashflowPool);
    unallocatedData[m] = unallocatedBaseData[m] + unallocatedCashflowData[m];

    goalState.forEach((gs, gi) => {
      if (m >= gs.startMo && !isForecastSatisfied(gs, m) && monthPoolUsed[gi] <= 0 && monthPoolAvailable > 0) {
        gs.waitMonths += 1;
      }
      progressDollars[gi][m] = gs.saved;
    });
  }

  // The conservative Needs-first run is a funding certificate. Only relax
  // it when every buffered Need (including each annual checkpoint) is
  // covered by its deadline. Move flexible dollars, never create income,
  // delay a Need past its deadline, or borrow a future salary into today.
  const needsOnTrack=goalState.every((gs,i)=>gs.group!=="Needs" ||
    (gs.deadlineMo===null ? gs.initialSaved>=gs.effectiveTarget-.005 :
      gs.deadlineMo<MONTHS && progressDollars[i][Math.max(0,gs.deadlineMo)]>=gs.effectiveTarget-.005));
  if(!receivedOnly && needsOnTrack){
    const wants=goalItems().filter(({gs})=>gs.group==="Wants").sort(compareProjection);
    const needs=goalItems().filter(({gs})=>gs.group==="Needs" && gs.deadlineMo!==null && !isForcePriorityGoal(gs))
      .sort((a,b)=>b.gs.deadlineMo-a.gs.deadlineMo||compareProjection(a,b));
    const move=(series,source,from,to,m,amount)=>{
      series[from][m]-=amount;series[to][m]+=amount;
      source[from][m]-=amount;source[to][m]+=amount;
      allocationData[from][m]-=amount;allocationData[to][m]+=amount;
    };
    for(let m=0;m<MONTHS;m++){
      if(floorProgress[m]<floorTarget-.005)continue;
      for(const {gs:want,gi:w} of wants){
        if(m<want.startMo || (want.recurringParent && m>want.recurringCutoffMo))continue;
        // Spend money already carried in this month if the same dollars
        // would otherwise fund this Want later. The minimum carry proves
        // no intervening expense, reserve or contribution needs that cash.
        let carry=unallocatedData[m];
        for(let later=m+1;later<MONTHS && carry>.000001;later++){
          const amount=Math.min(carry,sharedBase[w][later]);
          if(amount>.000001){
            // Carry becomes base in the following month. Use its actual
            // source in the earlier month, keeping source totals balanced.
            const b=Math.min(amount,unallocatedBaseData[m]), c=amount-b;
            sharedBase[w][m]+=b;allocationBaseData[w][m]+=b;
            sharedCashflow[w][m]+=c;allocationCashflowData[w][m]+=c;
            sharedBase[w][later]-=amount;allocationBaseData[w][later]-=amount;
            allocationData[w][m]+=amount;allocationData[w][later]-=amount;
            unallocatedBaseData[m]-=b;unallocatedCashflowData[m]-=c;
            for(let k=m;k<later;k++){
              if(k>m){unallocatedBaseData[k]-=amount;monthLedger[k].surplusIn-=amount;}
              unallocatedData[k]-=amount;monthLedger[k].unallocated-=amount;
              if(k>m)monthLedger[k].available-=amount;
            }
            monthLedger[m].allocated+=amount;
            monthLedger[later].surplusIn-=amount;
            monthLedger[later].allocated-=amount;monthLedger[later].available-=amount;
            carry-=amount;
          }
          carry=Math.min(carry,unallocatedBaseData[later]);
        }
        for(const {gs:need,gi:n} of needs){
          // Never delay a contribution beyond the Need's own checkpoint.
          const last=Math.min(MONTHS-1,need.deadlineMo,need.recurringCutoffMo??Infinity);
          for(let later=Math.max(m+1,need.startMo);later<=last;later++){
            const sources=[[sharedBase,allocationBaseData],[sharedCashflow,allocationCashflowData]];
            for(const [earlierSeries,earlierSource] of sources)for(const [laterSeries,laterSource] of sources){
              const amount=Math.min(earlierSeries[n][m],laterSeries[w][later]);
              if(amount<=.000001)continue;
              move(earlierSeries,earlierSource,n,w,m,amount);
              move(laterSeries,laterSource,w,n,later,amount);
            }
          }
        }
      }
    }
    // Rebuild all derived timing/progress fields from the amended schedule.
    goalState.forEach((gs,i)=>{
      let saved=Math.min(gs.initialSaved,gs.effectiveTarget);
      gs.completedAt=saved>=gs.effectiveTarget-.000001?0:null;
      gs.baseCompletedAt=saved>=gs.baseTarget-.000001?0:null;
      gs.waitMonths=0;gs.plannedTotal=0;
      for(let m=0;m<MONTHS;m++){
        if(gs.deadlineMo!==null && m>=gs.startMo && saved<gs.effectiveTarget)
          requiredMonthlyData[i][m]=Math.max(0,gs.effectiveTarget-saved)/Math.max(1,gs.deadlineMo-m+1);
        gs.plannedTotal+=allocationData[i][m];
        saved=Math.min(gs.effectiveTarget,saved+allocationData[i][m]);
        progressDollars[i][m]=saved;
        if(gs.baseCompletedAt===null && saved>=gs.baseTarget-.000001)gs.baseCompletedAt=m;
        if(gs.completedAt===null && saved>=gs.effectiveTarget-.000001)gs.completedAt=m;
        if(m>=gs.startMo && saved<gs.effectiveTarget-.005 && allocationData[i][m]<=.000001 && monthLedger[m].available>0)gs.waitMonths++;
      }
      gs.saved=saved;
    });
    monthLedger.forEach((l,m)=>{
      l.wantsDeferredForNeeds=!!l.wantsDeferredForFloor;
      l.reservedForFutureNeeds=goalState.some((gs,i)=>gs.group==="Needs" && progressDollars[i][m]<gs.effectiveTarget-.005)?Math.max(0,l.unallocated):0;
    });
  }

  return {
    today,
    forecastBaseMonthly,
    goalState,
    MONTHS,
    needsOnTrack,
    emergencyFloor:{...floorStatus,progress:floorProgress,readyAt:floorTarget?floorProgress.findIndex(n=>n>=floorTarget-.005):0},
    pendingClaimsForPlan: depForTimeline.claimReceivableForGoals || 0,
    labels,
    fullLabels,
    poolBoost,
    allocationData,
    allocationBaseData,
    allocationCashflowData,
    advanceAllocationData,
    lastReceivedMonth,
    assignmentFunding,
    progressDollars,
    requiredMonthlyData,
    unallocatedData,
    unallocatedBaseData,
    unallocatedCashflowData,
    cashflowReductionData,
    monthLedger,
    forecastStartMonth,
    monthOffsetFromToday,
    monthLabel,
    relativeDeadlineText,
  };
}

function renderGoalGanttTimeline(container) {
  const model = buildGoalProjectionModel(18, 48);
  const { today, goalState, MONTHS, progressDollars, forecastBaseMonthly, poolBoost } = model;

  const finiteMax = values => values.filter(Number.isFinite).reduce((mx, v) => Math.max(mx, v), 0);
  const finiteMin = values => values.filter(Number.isFinite).reduce((mn, v) => Math.min(mn, v), 0);
  const startMoMin = finiteMin(goalState.map(gs => gs.rawStartMo));
  const displayStart = Math.max(-6, Math.min(0, startMoMin));
  const displayEnd = Math.min(
    MONTHS - 1,
    Math.max(12, finiteMax(goalState.map(gs => {
      const primaryCompletion = gs.deadlineMo !== null ? gs.baseCompletedAt : gs.completedAt;
      return Math.max(gs.deadlineMo ?? 0, primaryCompletion ?? 0, gs.startMo + 2);
    })) + 2)
  );
  const offsets = [];
  for (let mo = displayStart; mo <= displayEnd; mo++) offsets.push(mo);
  const monthCount = offsets.length || 1;
  const monthWidth = 74;
  const axisWidth = monthCount * monthWidth;
  const labelWidth = 230;
  const statusWidth = 280;
  const ganttMinWidth = labelWidth + axisWidth + statusWidth;
  const ganttStyle = `--gantt-axis-width:${axisWidth}px;--gantt-label-width:${labelWidth}px;--gantt-status-width:${statusWidth}px;min-width:${ganttMinWidth}px;`;
  const gridStyle = `--gantt-months:${monthCount};grid-template-columns:repeat(${monthCount}, minmax(${monthWidth}px, 1fr));`;
  const viewStartDate = new Date(today.getFullYear(), today.getMonth() + displayStart, 1);
  const viewEndDate = new Date(today.getFullYear(), today.getMonth() + displayEnd + 1, 1);
  const viewSpanMs = Math.max(1, viewEndDate - viewStartDate);

  function dateForMonthOffset(mo, mode="start") {
    if (mode === "end") return new Date(today.getFullYear(), today.getMonth() + mo + 1, 0);
    if (mode === "middle") return new Date(today.getFullYear(), today.getMonth() + mo, 15);
    return new Date(today.getFullYear(), today.getMonth() + mo, 1);
  }

  function pctForDate(dateObj) {
    if (!dateObj) return null;
    const d = new Date(dateObj.getFullYear(), dateObj.getMonth(), dateObj.getDate());
    return Math.max(0, Math.min(100, ((d - viewStartDate) / viewSpanMs) * 100));
  }

  function dateWithinView(dateObj) {
    if (!dateObj) return false;
    return dateObj >= viewStartDate && dateObj <= viewEndDate;
  }

  function pctStyle(value) {
    return `${Number(value).toFixed(3)}%`;
  }

  function ganttDateLabel(dateObj) {
    if (!dateObj) return "";
    return dateObj.toLocaleDateString("en-SG", { day:"2-digit", month:"short", year:"numeric" });
  }

  function pctForMonthCenter(mo) {
    if (!Number.isFinite(mo) || mo < displayStart || mo > displayEnd) return null;
    return pctForDate(dateForMonthOffset(mo, "middle"));
  }

  function goalBalanceForMonth(gs, gi, mo) {
    if (mo <= 0) return gs.initialSaved;
    return progressDollars[gi][Math.min(MONTHS - 1, mo)] ?? gs.saved;
  }

  function goalBalanceClass(gs, amount, mo) {
    const parts = [];
    if (mo === 0) parts.push("current");
    if (amount >= gs.effectiveTarget) parts.push("buffer-met");
    else if (gs.bufferPct > 0 && amount >= gs.baseTarget) parts.push("base-met");
    else parts.push("base-need");
    return parts.join(" ");
  }

  function goalBalanceTitle(gs, amount, mo) {
    const monthText = mo === 0 ? "Current balance" : `Forecast balance by end of ${model.monthLabel(mo, true)}`;
    const spentText = gs.spentViaGoalTx > 0
      ? `; ${formatCurrency(gs.spentViaGoalTx)} already spent from this goal`
      : "";
    if (amount >= gs.effectiveTarget) return `${monthText}: ${formatCurrency(amount)} - target and buffer met${spentText}`;
    if (gs.bufferPct > 0 && amount >= gs.baseTarget) {
      return `${monthText}: ${formatCurrency(amount)} - base target met; buffer still needs ${formatCurrency(Math.max(0, gs.effectiveTarget - amount))}${spentText}`;
    }
    return `${monthText}: ${formatCurrency(amount)} - ${formatCurrency(Math.max(0, gs.baseTarget - amount))} to base${spentText}`;
  }

  function goalBalanceCells(gs, gi) {
    const primaryCompletion = gs.deadlineMo !== null ? gs.baseCompletedAt : gs.completedAt;
    const valueEndMo = Math.max(gs.deadlineMo ?? displayEnd, primaryCompletion ?? (gs.deadlineMo !== null ? gs.deadlineMo : displayEnd), gs.startMo + 1);
    return offsets.map(mo => {
      if (mo < 0 || (mo !== 0 && mo < gs.startMo) || mo > valueEndMo) return `<span class="gantt-month-value-cell"></span>`;
      const amount = goalBalanceForMonth(gs, gi, mo);
      const prevAmount = mo > 0 ? goalBalanceForMonth(gs, gi, mo - 1) : null;
      const changedThisMonth = prevAmount === null || Math.abs(amount - prevAmount) > 0.005;
      const isCompletionMonth = mo > 0 && (mo === gs.baseCompletedAt || mo === gs.completedAt);
      const isCurrentMonth = mo === 0;
      const isMissedDeadlineMonth = gs.deadlineMo !== null && mo === gs.deadlineMo && amount < gs.baseTarget;
      if (!isCurrentMonth && !changedThisMonth && !isCompletionMonth && !isMissedDeadlineMonth) {
        return `<span class="gantt-month-value-cell"></span>`;
      }
      const cls = goalBalanceClass(gs, amount, mo);
      return `<span class="gantt-month-value-cell"><span class="gantt-month-value ${cls}" title="${escapeHtml(goalBalanceTitle(gs, amount, mo))}">${formatCurrencyShort(amount)}</span></span>`;
    }).join("");
  }

  function forecastFundingDateFor(gs, gi, targetAmount=gs.effectiveTarget, completedMoValue=gs.completedAt) {
    if (completedMoValue === null) return null;

    const completedMo = Math.max(0, Math.min(MONTHS - 1, completedMoValue));
    const monthStart = new Date(today.getFullYear(), today.getMonth() + completedMo, 1);
    const daysInMonth = new Date(monthStart.getFullYear(), monthStart.getMonth() + 1, 0).getDate();
    const savedBeforeMonth = completedMo > 0
      ? (progressDollars[gi][completedMo - 1] || gs.initialSaved)
      : gs.initialSaved;
    const remainingAtMonthStart = Math.max(0, targetAmount - savedBeforeMonth);
    const allocatedThisMonth = Math.max(0, model.allocationData?.[gi]?.[completedMo] || 0);

    if (remainingAtMonthStart <= 0) return monthStart;
    if (allocatedThisMonth <= 0) return dateForMonthOffset(completedMo, "middle");

    const fundedDay = Math.max(1, Math.min(daysInMonth, Math.ceil((remainingAtMonthStart / allocatedThisMonth) * daysInMonth)));
    return new Date(monthStart.getFullYear(), monthStart.getMonth(), fundedDay);
  }

  function ganttStatus(gs, gi) {
    const completion = gs.completedAt !== null ? model.monthLabel(gs.completedAt, true) : null;
    const baseCompletion = gs.baseCompletedAt !== null ? model.monthLabel(gs.baseCompletedAt, true) : null;
    const deadline = gs.deadlineMo !== null ? model.monthLabel(gs.deadlineMo, true) : null;
    const originalGoal = goalsData[gs.idx] || {};
    const deadlineDate = _parseGoalDateValue(originalGoal.endDate);
    const baseForecastDate = forecastFundingDateFor(gs, gi, gs.baseTarget, gs.baseCompletedAt);
    const bufferForecastDate = forecastFundingDateFor(gs, gi, gs.effectiveTarget, gs.completedAt);
    const bufferDetail = () => {
      if (gs.bufferPct <= 0) return "";
      if (gs.deadlineMo !== null) {
        const deadlineIdx = Math.max(0, Math.min(MONTHS - 1, gs.deadlineMo));
        const savedByDeadline = progressDollars[gi][deadlineIdx] || gs.initialSaved;
        const bufferShort = Math.max(0, gs.effectiveTarget - savedByDeadline);
        const bufferAdded = Math.max(0, Math.min(savedByDeadline, gs.effectiveTarget) - gs.baseTarget);
        if (bufferShort <= 0) {
          const bufferWhen = bufferForecastDate ? ganttDateLabel(bufferForecastDate) : deadline;
          return ` Buffer covered by ${bufferWhen}.`;
        }
        if (isForcePriorityGoal(gs)) {
          if (gs.completedAt !== null) {
            const bufferWhen = bufferForecastDate ? ganttDateLabel(bufferForecastDate) : completion;
            return ` Buffer keeps forced priority after deadline and completes around ${bufferWhen}.`;
          }
          return " Buffer keeps forced priority after deadline but is not fully forecast yet.";
        }
        if (bufferAdded > 0) {
          return ` Buffer adds ${formatCurrency(bufferAdded)} before deadline; ${formatCurrency(bufferShort)} remains optional.`;
        }
        return " Buffer is not funded before deadline.";
      }
      if (gs.completedAt === null) return " Buffer not forecast yet.";
      const bufferWhen = bufferForecastDate ? ganttDateLabel(bufferForecastDate) : completion;
      return ` Buffer forecast ${bufferWhen}.`;
    };

    if (gs.initialSaved >= gs.effectiveTarget) {
      return { cls:"ok", pill:"Already funded", detail:"Target and buffer are fully covered." };
    }

    if (gs.deadlineMo !== null && gs.deadlineMo < 0 && gs.initialSaved < gs.baseTarget) {
      return { cls:"danger", pill:"Overdue", detail:"Deadline has passed and the base target is not funded." };
    }

    if (gs.deadlineMo !== null) {
      const deadlineIdx = Math.max(0, Math.min(MONTHS - 1, gs.deadlineMo));
      const savedByDeadline = progressDollars[gi][deadlineIdx] || gs.initialSaved;
      const baseShort = Math.max(0, gs.baseTarget - savedByDeadline);
      const bufferShort = Math.max(0, gs.effectiveTarget - savedByDeadline);

      if (baseShort > 0) {
        return { cls:"danger", pill:"Misses deadline", detail:`Short ${formatCurrency(baseShort)} by ${deadline}.` };
      }
      if (gs.bufferPct > 0 && bufferShort <= 0) {
        const bufferWhen = bufferForecastDate ? ganttDateLabel(bufferForecastDate) : deadline;
        return { cls:"ok", pill:"Buffer covered", detail:`Base and buffer funded around ${bufferWhen}, before the ${deadline} deadline.` };
      }

      if (baseForecastDate && deadlineDate) {
        if (baseForecastDate <= deadlineDate) {
          return { cls:"ok", pill:"Base covered", detail:`Base funded around ${ganttDateLabel(baseForecastDate)}, before the ${ganttDateLabel(deadlineDate)} deadline.${bufferDetail()}` };
        }
        if (gs.baseCompletedAt !== null && gs.baseCompletedAt <= gs.deadlineMo) {
          return { cls:"warn", pill:"Exact-date risk", detail:`Base funds around ${ganttDateLabel(baseForecastDate)}, after the ${ganttDateLabel(deadlineDate)} deadline.${bufferDetail()}` };
        }
      }
      if (gs.baseCompletedAt !== null && gs.baseCompletedAt <= gs.deadlineMo) {
        const timing = model.relativeDeadlineText(gs.baseCompletedAt, gs.deadlineMo);
        const timingLabel = timing === "on deadline" ? "deadline month" : timing;
        return { cls:"ok", pill:"Base covered", detail:`Base funded ${baseCompletion}${timingLabel ? ` (${timingLabel})` : ""}.${bufferDetail()}` };
      }
      return { cls:"ok", pill:"Base covered", detail:`Base deadline ${deadline} is covered by forecast.${bufferDetail()}` };
    }

    if (gs.completedAt !== null) {
      return { cls:"neutral", pill:"No deadline", detail:bufferForecastDate ? `Forecast funded around ${ganttDateLabel(bufferForecastDate)}.` : `Forecast funded ${completion}.` };
    }

    return { cls:"neutral", pill:"No deadline", detail:"Set a deadline or allocation to judge timing." };
  }

  const displayGoals = goalState
    .map((gs, gi) => ({ gs, gi }))
    .sort((a, b) => {
      const forcedDiff = (isForcePriorityGoal(b.gs) ? 1 : 0) - (isForcePriorityGoal(a.gs) ? 1 : 0);
      if (forcedDiff !== 0) return forcedDiff;
      if (a.gs.deadlineMo !== null && b.gs.deadlineMo !== null && a.gs.deadlineMo !== b.gs.deadlineMo) return a.gs.deadlineMo - b.gs.deadlineMo;
      if (a.gs.deadlineMo !== null) return -1;
      if (b.gs.deadlineMo !== null) return 1;
      if (a.gs.rawStartMo !== b.gs.rawStartMo) return a.gs.rawStartMo - b.gs.rawStartMo;
      return a.gi - b.gi;
    });

  const rows = displayGoals.map(({ gs, gi }) => {
    const originalGoal = goalsData[gs.idx];
    const status = ganttStatus(gs, gi);
    const parsedStartDate = _parseGoalDateValue(originalGoal.startDate);
    const parsedDeadlineDate = _parseGoalDateValue(originalGoal.endDate);
    const startDateObj = parsedStartDate || today;
    const endDateObj = parsedDeadlineDate || (gs.completedAt !== null ? dateForMonthOffset(gs.completedAt, "end") : dateForMonthOffset(displayEnd, "end"));
    const barStartDate = startDateObj <= endDateObj ? startDateObj : endDateObj;
    const barEndDate = startDateObj <= endDateObj ? endDateObj : startDateObj;
    let barLeftPct = pctForDate(barStartDate) ?? 0;
    const barRightPct = pctForDate(barEndDate) ?? 100;
    let barWidthPct = Math.max(0.6, barRightPct - barLeftPct);
    if (barLeftPct + barWidthPct > 100) barLeftPct = Math.max(0, 100 - barWidthPct);
    const todayPct = dateWithinView(today) ? pctForDate(today) : null;
    const deadlinePct = parsedDeadlineDate && dateWithinView(parsedDeadlineDate) ? pctForDate(parsedDeadlineDate) : null;
    const baseCompletionPct = gs.bufferPct > 0 && gs.baseCompletedAt !== null && gs.baseCompletedAt !== gs.completedAt
      ? pctForMonthCenter(gs.baseCompletedAt)
      : null;
    const startLabel = originalGoal.startDate ? formatDateDisplay(originalGoal.startDate) : "Today";
    const endLabel = originalGoal.endDate
      ? formatDateDisplay(originalGoal.endDate)
      : (gs.completedAt !== null ? `Projected ${model.monthLabel(gs.completedAt, true)}` : "No deadline");
    const baseCompletionLabel = gs.baseCompletedAt !== null ? model.monthLabel(gs.baseCompletedAt, true) : "";
    const targetLabel = gs.bufferPct > 0
      ? `${formatCurrency(gs.baseTarget)} base + ${formatCurrency(gs.effectiveTarget - gs.baseTarget)} buffer`
      : formatCurrency(gs.effectiveTarget);

    return `
      <div class="gantt-row">
        <div class="gantt-label">
          <div class="gantt-title">
            <span class="gantt-dot" style="background:${gs.color};"></span>
            <strong>${escapeHtml(gs.name)}</strong>
          </div>
          <div class="gantt-meta">
            <span>${escapeHtml(gs.urgency)}</span>
            <span>${targetLabel}</span>
          </div>
        </div>
        <div class="gantt-track" style="${gridStyle}">
          ${todayPct !== null ? `<span class="gantt-line today" style="left:${pctStyle(todayPct)};" title="Today"></span>` : ""}
          <span class="gantt-bar ${status.cls}" style="left:${pctStyle(barLeftPct)};width:${pctStyle(barWidthPct)};background:${gs.color};" title="${escapeHtml(startLabel)} to ${escapeHtml(endLabel)}"></span>
          <div class="gantt-month-values" style="${gridStyle}">${goalBalanceCells(gs, gi)}</div>
          ${deadlinePct !== null ? `<span class="gantt-line deadline" style="left:${pctStyle(deadlinePct)};color:${gs.color};" title="Deadline: ${escapeHtml(endLabel)}"></span>` : ""}
          ${baseCompletionPct !== null ? `<span class="gantt-base-marker" style="left:${pctStyle(baseCompletionPct)};" title="Base met: ${escapeHtml(baseCompletionLabel)}">base</span>` : ""}
        </div>
        <div class="gantt-status">
          <span class="gantt-pill ${status.cls}">${status.pill}</span>
          <small>${status.detail}</small>
          <small>${escapeHtml(startLabel)} → ${escapeHtml(endLabel)}</small>
        </div>
      </div>`;
  }).join("");

  const counts = goalState.reduce((acc, gs, gi) => {
    const cls = ganttStatus(gs, gi).cls;
    acc[cls] = (acc[cls] || 0) + 1;
    return acc;
  }, {});
  const totalForecastUnassigned = model.unallocatedData.at(-1)||0;
  const monthHeader = offsets.map(mo => `<span class="gantt-month">${model.monthLabel(mo)}</span>`).join("");
  const forecastStartsLabel = model.monthLabel(model.forecastStartMonth || 1, true);
  const poolText = `${formatCurrency(forecastBaseMonthly)}/mo${poolBoost.some(v => v > 0) ? " + increases" : ""}${poolBoost.some(v => v < 0) ? " - reductions" : ""}`;

  const panelEl = document.createElement("details");
  panelEl.className = "goals-panel gantt-panel collapsible-panel";
  panelEl.innerHTML = `
    <summary class="panel-header">
      <span class="panel-icon">▤</span>
      <h2>Goal Date Timeline</h2>
      <span class="panel-hint">Deadline view</span>
      <span class="panel-count-pill">${counts.danger || 0} risks · ${counts.warn || 0} watch</span>
      <span class="panel-caret">▾</span>
    </summary>
    <div class="collapsible-body">
    <div class="timeline-forecast-note">Forecast starts <strong>${forecastStartsLabel}</strong>.</div>
    <div class="gantt-summary">
      <span class="gantt-stat"><strong>${counts.ok || 0}</strong> possible</span>
      <span class="gantt-stat"><strong>${counts.warn || 0}</strong> watch items</span>
      <span class="gantt-stat"><strong>${counts.danger || 0}</strong> deadline risk</span>
      <span class="gantt-stat"><strong>${formatCurrency(totalForecastUnassigned)}</strong> unallocated forecast</span>
      <span class="gantt-stat"><strong>${poolText}</strong> forecast pool from ${forecastStartsLabel}</span>
    </div>
    <div class="gantt-scroll">
      <div class="gantt" style="${ganttStyle}">
        <div class="gantt-months">
          <div class="gantt-corner">Goal</div>
          <div class="gantt-month-grid" style="${gridStyle}">${monthHeader}</div>
          <div class="gantt-status-head">Forecast status</div>
        </div>
        ${rows}
      </div>
    </div>
    <div class="gantt-legend">
      <span><i class="sample-bar"></i> start → deadline window</span>
      <span><i class="sample-line"></i> deadline</span>
      <span><i class="sample-value"></i> monthly goal balance</span>
      <span><i class="sample-base">base</i> base met, buffer pending</span>
      <span><i class="sample-line" style="border-left-style:solid;border-color:#111827;"></i> today</span>
    </div>
    </div>
  `;
  panelEl.open = true;
  container.appendChild(panelEl);
}

function renderSavingsTimelineStacked(container, dep) {
  return renderGoalGanttTimeline(container);
}

function renderSavingsTimeline(container, dep) {
  return renderSavingsTimelineStacked(container, dep);
  const today = new Date();

  function monthOffsetFromToday(dateValue) {
    if (!dateValue) return null;
    const p = String(dateValue).split("-");
    if (p.length < 2) return null;
    const y = Number(p[0]);
    const m = Number(p[1]) - 1;
    if (!Number.isFinite(y) || !Number.isFinite(m)) return null;
    return (y - today.getFullYear()) * 12 + (m - today.getMonth());
  }

  // ── Per-goal state ─────────────────────────────────────────────
  const depForTimeline = computeDeployableBalance();
  const assignmentFunding = goalAssignmentFunding(depForTimeline);
  const assignmentOrder=getPrioritizedGoalIndexes();
  const earlySalaryVisualByMonth = new Map((depForTimeline.futureSalaryGoalBuckets||[]).map(b=>[b.monthKey,Math.max(0,Number(b.goalBucket)||0)]));
  const earlyAssignedTotal = assignmentFunding.reduce((sum,p)=>sum+p.early,0);
  const goalState = goalsData.map((g, gi) => {
    const txSaved = getSavedViaTransactions(g.name);
    const spentViaGoalTx = getGoalSpentViaTransactions(g.name);
    const effectiveTarget = g.target * (1 + (g.goalBuffer || 0) / 100);
    const currentSaved = g.manualSaved + txSaved;

    let startMo = 0; // months from now
    if (g.startDate) {
      const p = g.startDate.split("-");
      if (p.length === 3) {
        const s = new Date(+p[0], +p[1]-1, 1);
        startMo = Math.max(0, (s.getFullYear()-today.getFullYear())*12 + (s.getMonth()-today.getMonth()));
      }
    }
    let deadlineMo = null;
    if (g.endDate) {
      const p = g.endDate.split("-");
      if (p.length === 3) {
        const e = new Date(+p[0], +p[1]-1, 1);
        deadlineMo = (e.getFullYear()-today.getFullYear())*12 + (e.getMonth()-today.getMonth());
      }
    }

    return {
      idx: gi,
      name: g.name,
      color: g.color,
      urgency: g.urgency,
      effectiveTarget,
      spentViaGoalTx,
      monthlyAlloc: g.monthlyAlloc || 0,
      startMo,
      deadlineMo,
      saved: currentSaved,
      completedAt: null,
    };
  });

  // ── Project horizon: cover all deadlines + some runway ─────────
  const maxDeadline = goalState.reduce((mx, gs) => Math.max(mx, gs.deadlineMo ?? 0), 0);
  const MONTHS = Math.max(24, Math.min(60, maxDeadline + 6));

  // ── Month labels ───────────────────────────────────────────────
  const labels = [];
  for (let i = 0; i <= MONTHS; i++) {
    const d = new Date(today.getFullYear(), today.getMonth() + i, 1);
    labels.push(d.toLocaleDateString("en-SG", { month:"short", year:"2-digit" }));
  }

  // ── Build per-month boost amounts per goal ─────────────────────
  // boostForGoal[m][goalName] = extra $ that month (from incomeBoosts)
  const baseMonthlyPool = Array(MONTHS+1).fill(0); // extra to "any" pool
  const boostForGoal = {}; // goalName -> array[MONTHS+1]
  goalState.forEach(gs => { boostForGoal[gs.name] = Array(MONTHS+1).fill(0); });

  incomeBoosts.forEach(b => {
    const signedAmount = _boostSignedAmount(b);
    _forEachBoostActiveMonth(b, MONTHS + 1, monthOffsetFromToday, m => {
      if (signedAmount < 0 || b.toGoal === "any") {
        baseMonthlyPool[m] += signedAmount;
      } else if (boostForGoal[b.toGoal] !== undefined) {
        boostForGoal[b.toGoal][m] += signedAmount;
      }
    });
  });

  // ── Simulate month by month ────────────────────────────────────
  // Each goal tracks % progress. We record both "actual" progress and "required" (linear guide).
  const progressData  = goalState.map(() => Array(MONTHS+1).fill(null)); // % 0–100
  const requiredData  = goalState.map(() => Array(MONTHS+1).fill(null)); // required % to be on track
  const deficitFlags  = goalState.map(() => Array(MONTHS+1).fill(false));
  const completions   = [];
  const forecastBaseMonthly = Math.max(0, historicalStats.avgMonthlySavings);
  const forecastAllocData = goalState.map(() => Array(MONTHS + 1).fill(0));
  const requiredMonthlyData = goalState.map(() => Array(MONTHS + 1).fill(null));

const urgencyRank = { Critical: 0, High: 1, Medium: 2, Low: 3 };

function projectionOrder(a, b) {
  const u = (urgencyRank[a.gs.urgency] ?? 2) - (urgencyRank[b.gs.urgency] ?? 2);
  if (u !== 0) return u;
  if (a.gs.deadlineMo !== null && b.gs.deadlineMo !== null) return a.gs.deadlineMo - b.gs.deadlineMo;
  if (a.gs.deadlineMo !== null) return -1;
  if (b.gs.deadlineMo !== null) return 1;
  return a.gi - b.gi;
}

  // Initialise month 0
  goalState.forEach((gs, gi) => {
    if (gs.startMo <= 0) {
      const pct = gs.effectiveTarget > 0 ? Math.min(100, (gs.saved / gs.effectiveTarget) * 100) : 100;
      progressData[gi][0] = parseFloat(pct.toFixed(2));
    }
    if (gs.deadlineMo !== null && gs.startMo <= 0) {
      // required at month 0 = % that should have been saved by now for linear track
      // (start → deadline, linear)
      const totalMonths = gs.deadlineMo - gs.startMo;
      const monthsElapsed = 0 - gs.startMo; // could be negative if started before now
      requiredData[gi][0] = totalMonths > 0
        ? parseFloat(Math.min(100, Math.max(0, (monthsElapsed / totalMonths) * 100)).toFixed(2))
        : 100;
    }
  });

  for (let m = 1; m <= MONTHS; m++) {
    let poolExtra = forecastBaseMonthly + baseMonthlyPool[m]; // forecasted monthly savings + any-goal boosts

    goalState.forEach((gs, gi) => {
      if (m < gs.startMo) { progressData[gi][m] = null; return; }
      if (gs.completedAt !== null) {
        progressData[gi][m] = 100;
        return;
      }

      const directBoost = boostForGoal[gs.name][m] || 0;
const monthsToDeadline = gs.deadlineMo !== null ? Math.max(1, gs.deadlineMo - m + 1) : null;
const remainingNow = Math.max(0, gs.effectiveTarget - gs.saved);
const requiredMonthly = monthsToDeadline ? remainingNow / monthsToDeadline : 0;

requiredMonthlyData[gi][m] = requiredMonthly || null;

const smartNeed = Math.max(gs.monthlyAlloc || 0, requiredMonthly || 0);
const fromPool = Math.min(poolExtra, smartNeed, remainingNow);
const alloc = directBoost + fromPool;

forecastAllocData[gi][m] = alloc;
poolExtra = Math.max(0, poolExtra - fromPool);
      gs.saved += alloc;

      // Absorb any pool extra
      if (poolExtra > 0 && gs.saved < gs.effectiveTarget) {
        const canAbsorb = Math.min(poolExtra, gs.effectiveTarget - gs.saved);
        gs.saved += canAbsorb;
        poolExtra -= canAbsorb;
      }

      if (gs.saved >= gs.effectiveTarget) {
        gs.saved = gs.effectiveTarget;
        gs.completedAt = m;
        completions.push({ m, name: gs.name, color: gs.color, target: gs.effectiveTarget });
      }

      const pct = gs.effectiveTarget > 0 ? Math.min(100, (gs.saved / gs.effectiveTarget) * 100) : 100;
      progressData[gi][m] = parseFloat(pct.toFixed(2));

      // Required % linear guide
      if (gs.deadlineMo !== null) {
        const totalMonths = gs.deadlineMo - gs.startMo;
        const elapsed = m - gs.startMo;
        const reqPct = totalMonths > 0 ? Math.min(100, (elapsed / totalMonths) * 100) : 100;
        requiredData[gi][m] = parseFloat(reqPct.toFixed(2));
        // Flag deficit: actual progress is below required
        deficitFlags[gi][m] = pct < reqPct - 1; // 1% grace
      }
    });
  }

  // ── Build chart datasets ───────────────────────────────────────
  const datasets = [];
  goalState.forEach((gs, gi) => {
    // Progress line — solid, filled under
    datasets.push({
      label: gs.name,
      data: progressData[gi],
      borderColor: gs.color,
      backgroundColor: gs.color + "22",
      fill: "origin",
      tension: 0.3,
      pointRadius: (ctx) => {
        const v = progressData[gi][ctx.dataIndex];
        if (v === null) return 0;
        if (v >= 100) return 8;
        if (gs.deadlineMo !== null && ctx.dataIndex === gs.deadlineMo) return 7;
        return 0; // hide intermediate dots — cleaner look
      },
      pointStyle: (ctx) => {
        if (progressData[gi][ctx.dataIndex] >= 100) return "star";
        if (gs.deadlineMo !== null && ctx.dataIndex === gs.deadlineMo) return "rectRot";
        return "circle";
      },
      pointBackgroundColor: (ctx) => {
        if (gs.deadlineMo !== null && ctx.dataIndex === gs.deadlineMo) {
          return deficitFlags[gi][ctx.dataIndex] ? "#dc2626" : "#16a34a";
        }
        return gs.color;
      },
      pointBorderColor: "#fff",
      pointBorderWidth: 2,
      borderWidth: 2.5,
      spanGaps: true,
      datalabels: { display: false },
      _goalIdx: gi,
      _isProgress: true,
      order: 2,
    });

    // Required / on-track guide (dashed, only for goals with deadline)
    if (gs.deadlineMo !== null) {
      datasets.push({
        label: gs.name + " (on-track guide)",
        data: requiredData[gi],
        borderColor: gs.color + "66",
        backgroundColor: "transparent",
        fill: false,
        tension: 0,
        pointRadius: 0,
        borderWidth: 1.5,
        borderDash: [5, 4],
        spanGaps: true,
        datalabels: { display: false },
        _isGuide: true,
        order: 3,
      });
    }
  });

  // ── Panel HTML ─────────────────────────────────────────────────
  const panelEl = document.createElement("div");
  panelEl.className = "goals-panel timeline-panel";
  panelEl.innerHTML = `
    <div class="panel-header">
      <span class="panel-icon">📈</span>
      <h2>Savings Timeline</h2>
      <span class="panel-hint">Filled area = projected progress · dashed = on-track pace · ◆ at deadline = met ✓ or deficit ✗ · ⚡ = income change period</span>
    </div>
    <div class="timeline-legend-custom" id="timelineLegend" style="display:flex;flex-wrap:wrap;gap:8px;margin-top:12px;margin-bottom:4px;"></div>
    <div class="timeline-forecast-note">
    Forecast pool: <strong>${formatCurrency(forecastBaseMonthly)}/mo</strong>
    · chart allocates by priority, earliest deadline, required monthly amount, and income boosts
    </div>
    <div class="chart-wrap" style="height:380px;position:relative;">
      <canvas id="goalTimelineChart"></canvas>
    </div>
    <div class="timeline-completion-list" id="timelineCompletions"></div>
  `;
  container.appendChild(panelEl);

  // Completion / deficit summary
  const compList = panelEl.querySelector("#timelineCompletions");
  const summaryRows = goalState.map(gs => {
    const gi = gs.idx;
    const completedAt = gs.completedAt;
    const hasDeadline = gs.deadlineMo !== null;
    const finalPct = progressData[gi][MONTHS] ?? 0;
    const atDeadlinePct = hasDeadline && gs.deadlineMo <= MONTHS ? (progressData[gi][gs.deadlineMo] ?? 0) : null;
    const deficit = atDeadlinePct !== null && atDeadlinePct < 99.5;

    let chip = "";
    if (completedAt !== null) {
      const d = new Date(today.getFullYear(), today.getMonth() + completedAt, 1);
      const lbl = d.toLocaleDateString("en-SG", { month:"short", year:"numeric" });
      const early = hasDeadline && gs.deadlineMo !== null && completedAt < gs.deadlineMo;
      chip = `<div class="timeline-comp-chip" style="border-left:3px solid ${gs.color};">
        <span class="tc-icon">${early ? "🚀" : "✓"}</span>
        <span class="tc-name">${escapeHtml(gs.name)}</span>
        <span class="tc-date">Completes ${lbl}${early ? " (early!)" : ""}</span>
        <span class="tc-val">${formatCurrency(gs.effectiveTarget)}</span>
      </div>`;
    } else if (deficit) {
      const shortfall = gs.effectiveTarget * (1 - atDeadlinePct/100);
      chip = `<div class="timeline-comp-chip" style="border-left:3px solid #dc2626;">
        <span class="tc-icon">⚠️</span>
        <span class="tc-name">${escapeHtml(gs.name)}</span>
        <span class="tc-date">Only ${atDeadlinePct.toFixed(0)}% by deadline — ${formatCurrency(shortfall)} short</span>
        <span class="tc-val" style="color:#dc2626;">Deficit</span>
      </div>`;
    } else if (gs.monthlyAlloc === 0) {
      chip = `<div class="timeline-comp-chip" style="border-left:3px solid #94a3b8;">
        <span class="tc-icon">⏸</span>
        <span class="tc-name">${escapeHtml(gs.name)}</span>
        <span class="tc-date">No monthly allocation set</span>
        <span class="tc-val" style="color:var(--muted);">${finalPct.toFixed(0)}% funded</span>
      </div>`;
    }
    return chip;
  }).join("");
  compList.innerHTML = summaryRows || `<div style="font-size:12.5px;color:var(--muted);padding:8px 0;">Set monthly allocations to see projections.</div>`;

  // ── Draw chart ─────────────────────────────────────────────────
  requestAnimationFrame(() => {
    const ctx = document.getElementById("goalTimelineChart");
    if (!ctx) return;
    if (timelineChart) { timelineChart.destroy(); timelineChart = null; }

    // Deadline annotations as vertical lines drawn on the datasets (no plugin needed)
    // We'll use a custom afterDraw plugin inline
    const deadlineLines = goalState
      .filter(gs => gs.deadlineMo !== null && gs.deadlineMo <= MONTHS)
      .map(gs => ({ mo: gs.deadlineMo, color: gs.color, name: gs.name }));

    const deadlinePlugin = {
      id: "deadlineLines",
      afterDraw(chart) {
        const { ctx: c, chartArea, scales } = chart;
        if (!chartArea) return;
        deadlineLines.forEach(dl => {
          const x = scales.x.getPixelForValue(dl.mo);
          if (x < chartArea.left || x > chartArea.right) return;
          c.save();
          c.strokeStyle = dl.color;
          c.lineWidth = 1.5;
          c.setLineDash([4, 3]);
          c.beginPath();
          c.moveTo(x, chartArea.top);
          c.lineTo(x, chartArea.bottom);
          c.stroke();
          c.setLineDash([]);
          // Label at top
          c.fillStyle = dl.color;
          c.font = "10px DM Sans, sans-serif";
          c.textAlign = "center";
          c.fillText("⏰ " + dl.name, x, chartArea.top - 4);
          c.restore();
        });
      }
    };

    // Income boost markers — show a ⚡ band for the active range
    const boostRanges = [];
    incomeBoosts.forEach(b => {
      _forEachBoostActiveMonth(b, MONTHS + 1, monthOffsetFromToday, m => {
        boostRanges.push({
          fromMo: m,
          toMo: m,
          label: b.label,
          amount: _boostSignedAmount(b),
          cadence: _boostAmountCadence(b),
          permanent: _normaliseBoostFrequency(b) === "monthly" && !b.toMonth
        });
      });
    });

    const boostPlugin = {
      id: "boostMarkers",
      afterDraw(chart) {
        const { ctx: c, chartArea, scales } = chart;
        if (!chartArea) return;
        boostRanges.forEach(br => {
          const x1 = scales.x.getPixelForValue(br.fromMo);
          const x2 = scales.x.getPixelForValue(Math.min(br.toMo, MONTHS));
          if (x1 > chartArea.right || x2 < chartArea.left) return;
          const cx1 = Math.max(chartArea.left, x1);
          const cx2 = Math.min(chartArea.right, x2);
          // Shaded band
          c.save();
          c.fillStyle = "rgba(139,92,246,0.07)";
          c.fillRect(cx1, chartArea.top, cx2 - cx1, chartArea.bottom - chartArea.top);
          // Left edge line
          c.strokeStyle = "#8b5cf6";
          c.lineWidth = 1.5;
          c.setLineDash([2, 4]);
          c.beginPath();
          c.moveTo(x1, chartArea.top);
          c.lineTo(x1, chartArea.bottom);
          c.stroke();
          c.setLineDash([]);
          // Label
          c.fillStyle = "#8b5cf6";
          c.font = "bold 10px DM Sans, sans-serif";
          c.textAlign = "left";
          const tag = "⚡ " + br.label + " " + (br.amount < 0 ? "-" : "+") + formatCurrency(Math.abs(br.amount)) + br.cadence;
          c.fillText(tag, Math.min(cx1 + 3, chartArea.right - 80), chartArea.bottom + 14);
          c.restore();
        });
      }
    };

    timelineChart = new Chart(ctx, {
      type: "line",
      data: { labels, datasets },
      plugins: [deadlinePlugin, boostPlugin],
      options: {
        responsive: true,
        maintainAspectRatio: false,
        layout: { padding: { top: 32, right: 20, bottom: 24, left: 4 } },
        interaction: { mode: "index", intersect: false },
        plugins: {
          legend: { display: false }, // we use our custom legend below
          datalabels: { display: false },
          tooltip: {
            backgroundColor: "rgba(15,23,42,0.92)",
            titleFont: { size: 12, weight: "600" },
            bodyFont: { size: 12 },
            padding: 12,
            callbacks: {
              title: items => "📅 " + labels[items[0].dataIndex],
              label: item => {
                if (item.dataset._isGuide) return null;
                const v = item.parsed.y;
                if (v === null || v === undefined) return null;
                const gs = goalState[item.dataset._goalIdx];
                if (!gs) return "  " + item.dataset.label + ": " + v.toFixed(1) + "%";
                const savedAmt = gs.effectiveTarget * (v / 100);
                const guideIdx = datasets.findIndex(d => d._isGuide && d.label === gs.name + " (on-track guide)");
                const reqPct = guideIdx >= 0 ? (datasets[guideIdx].data[item.dataIndex] ?? null) : null;
                let status = "";
                if (reqPct !== null) {
                  const diff = v - reqPct;
                  status = diff >= -1 ? "  ✓ ahead" : `  ⚠ ${Math.abs(diff).toFixed(0)}% behind pace`;
                }
                const planned = forecastAllocData[item.dataset._goalIdx]?.[item.dataIndex] || 0;
const required = requiredMonthlyData[item.dataset._goalIdx]?.[item.dataIndex] || 0;

return `  ${item.dataset.label}: ${v.toFixed(0)}% · ${formatCurrency(savedAmt)} · forecast ${formatCurrency(planned)}/mo${required ? " · required " + formatCurrency(required) + "/mo" : ""}${status}`;
              },
              afterBody: items => {
                const mo = items[0].dataIndex;
                const activeBoosts = incomeBoosts.filter(b => _isBoostActiveInMonth(b, mo, MONTHS + 1, monthOffsetFromToday));
                if (activeBoosts.length === 0) return [];
                return ["", "⚡ Income changes active:", ...activeBoosts.map(b => `  ${_boostSignedAmountLabel(b)} - ${b.label}`)];
              }
            }
          }
        },
        scales: {
          x: {
            ticks: { maxTicksLimit: 14, font: { size: 10 }, color: "#888" },
            grid: { color: "rgba(0,0,0,0.04)" },
          },
          y: {
            min: 0, max: 105,
            ticks: {
              callback: v => v <= 100 ? v + "%" : "",
              stepSize: 25,
              font: { size: 11 },
              color: "#888",
            },
            grid: {
              color: ctx => ctx.tick.value === 100 ? "rgba(39,174,96,0.35)" : "rgba(0,0,0,0.05)",
              lineWidth: ctx => ctx.tick.value === 100 ? 2 : 1,
            }
          }
        }
      }
    });

    // Build custom legend
    const legendEl = panelEl.querySelector("#timelineLegend");
    if (legendEl) {
      legendEl.innerHTML = goalState.map(gs => {
        const hasDeadline = gs.deadlineMo !== null;
        return `<div class="tl-legend-item">
          <span style="display:inline-block;width:12px;height:12px;border-radius:3px;background:${gs.color};opacity:0.85;flex-shrink:0;"></span>
          <span style="font-size:12.5px;font-weight:500;">${escapeHtml(gs.name)}</span>
          ${hasDeadline ? `<span style="font-size:11px;color:var(--muted);">deadline: ${labels[gs.deadlineMo] || ""}</span>` : `<span style="font-size:11px;color:var(--muted);">no deadline</span>`}
        </div>`;
      }).join("") + `<div class="tl-legend-item tl-legend-guide">
        <span style="display:inline-block;width:18px;height:2px;border-top:2px dashed #999;margin-top:5px;"></span>
        <span style="font-size:12px;color:var(--muted);">On-track pace (dashed)</span>
      </div>`;
    }
  });
}

function renderRealismCheck(container, dep) {
  const today   = new Date();
  const avgSave = Math.max(0, historicalStats.avgMonthlySavings);
  let issues    = [];
  let tips      = [];
  let totalMonthlyNeeded = 0;

  goalsData.forEach(goal => {
    const savedViaGoalTx = getSavedViaTransactions(goal.name);
    const totalSaved     = goal.manualSaved + savedViaGoalTx;
    const effectiveTarget = goal.target * (1 + (goal.goalBuffer || 0) / 100);
    const remaining      = Math.max(0, effectiveTarget - totalSaved);
    let monthsLeft       = null;

    if (goal.endDate) {
      const endParts = goal.endDate.split("-");
      if (endParts.length === 3) {
        const endObj = new Date(+endParts[0], +endParts[1]-1, +endParts[2]);
        if (endObj > today) {
          monthsLeft = countGoalContributionMonthsBeforeDeadline(endObj, today);
        }
      }
    }

    const reqMonthly = monthsLeft && monthsLeft > 0 ? remaining / monthsLeft : (goal.monthlyAlloc || 0);
    totalMonthlyNeeded += reqMonthly;

    if (avgSave > 0 && goal.urgency === "Critical" && monthsLeft !== null && reqMonthly > avgSave * 0.6) {
      issues.push(`🔴 <strong>${escapeHtml(goal.name)}</strong>: baseline need is ${formatCurrency(reqMonthly)}/mo — ${Math.round(reqMonthly/avgSave*100)}% of your salary-based avg savings.`);
    }
    if (goal.endDate && monthsLeft !== null && monthsLeft <= 0) {
      issues.push(`⏰ <strong>${escapeHtml(goal.name)}</strong>: deadline has passed. Update or archive this goal.`);
    }
  });

  if (totalMonthlyNeeded > avgSave) {
    const gap = totalMonthlyNeeded - avgSave;
    issues.push(`⚡ Baseline goal pace needs ${formatCurrency(totalMonthlyNeeded)}/mo vs salary-based avg savings of ${formatCurrency(avgSave)}/mo — <strong>${formatCurrency(gap)} gap</strong>.`);
    tips.push(`Forecasts below include cashflow adjustments; this check is the baseline view.`);
    tips.push(`💡 Close the baseline gap with lower monthly spending, more fixed income, or lower buffers on lower-priority goals.`);
  } else if (totalMonthlyNeeded > 0) {
    tips.push(`✅ Baseline goal pace is <strong>collectively achievable</strong> against your salary-based avg savings of ${formatCurrency(avgSave)}/mo.`);
  }

  if (dep.deployable < 0) {
    issues.push(`🚨 Available balance is negative (${formatCurrency(dep.deployable)}). You may be over-extended — check your CC bill and budget.`);
  }

  if (issues.length === 0 && tips.length === 0) return;

  const issueHtml = issues.map(i => `<div class="rc-issue">${i}</div>`).join("");
  const tipHtml   = tips.map(t => `<div class="rc-tip">${t}</div>`).join("");

  container.innerHTML += `
    <details class="goals-panel realism-panel collapsible-panel">
      <summary class="panel-header">
        <span class="panel-icon">!</span>
        <h2>Baseline Check</h2>
        <span class="panel-hint">${totalMonthlyNeeded > avgSave ? formatCurrency(totalMonthlyNeeded - avgSave) + "/mo gap" : "On baseline pace"}</span>
        <span class="panel-caret">▾</span>
      </summary>
      <div class="collapsible-body rc-body">
        ${issueHtml}
        ${tipHtml}
        <div class="rc-summary">
          <span>Baseline monthly need for goals + buffers:</span>
          <strong class="${totalMonthlyNeeded <= avgSave ? 'green':'red'}">${formatCurrency(totalMonthlyNeeded)}/mo</strong>
          <span>vs your salary-based avg savings</span>
          <strong>${formatCurrency(avgSave)}/mo</strong>
        </div>
      </div>
    </details>
  `;
}

function renderBudgetGoalMotivation(container, dep) {
  if (!container) return;

  const position = dep.budgetPosition || computeCurrentMonthBudgetPosition();
  const trend = computeFlexibleDailyTrend(position);
  const focusGoal = selectGoalForMotivation();
  const goalLabel = focusGoal ? escapeHtml(focusGoal.name) : "your next goal";
  const opportunity = buildDailyTrendOpportunity(trend);
  const impactText = buildGoalMomentumImpact(focusGoal, opportunity.amount, false);
  const chips = buildGoalMomentumChips(position, trend, focusGoal);

  container.innerHTML = `
    <details class="goals-panel motivation-panel collapsible-panel">
      <summary class="panel-header">
        <span class="panel-icon">↗</span>
        <h2>Goal Momentum</h2>
        <span class="panel-hint">${formatCurrency(trend.projectedBalance)} projected month-end balance</span>
        <span class="panel-caret">▾</span>
      </summary>
      <div class="collapsible-body">
      <div class="gm-grid">
        <div class="gm-hero">
          <div class="gm-kicker">${escapeHtml(opportunity.kicker)}</div>
          <h3>${escapeHtml(opportunity.title)}</h3>
          <p>${opportunity.body.replace("{goal}", `<strong>${goalLabel}</strong>`)}</p>
          <div class="gm-impact">${impactText}</div>
        </div>
        <div class="gm-side">
          <div class="gm-stat">
            <span>Actual flexible pace</span>
            <strong class="${trend.actualDaily <= trend.plannedDaily ? "green" : "red"}">${formatCurrency(trend.actualDaily)}/day</strong>
          </div>
          <div class="gm-stat">
            <span>Planned flexible pace</span>
            <strong>${formatCurrency(trend.plannedDaily)}/day</strong>
          </div>
          <div class="gm-stat">
            <span>Rest-of-month budget pace</span>
            <strong>${formatCurrency(trend.remainingDailyBudget)}/day</strong>
          </div>
          <div class="gm-stat">
            <span>Projected month-end balance</span>
            <strong class="${trend.projectedBalance >= 0 ? "green" : "red"}">${formatCurrency(trend.projectedBalance)}</strong>
          </div>
        </div>
      </div>
      ${chips}
      </div>
    </details>`;
}

function computeFlexibleDailyTrend(position) {
  const today = new Date();
  const daysElapsed = Math.max(1, today.getDate());
  const daysInMonth = new Date(today.getFullYear(), today.getMonth() + 1, 0).getDate();
  const daysLeft = Math.max(daysInMonth - today.getDate() + 1, 1);
  const allocated = Math.max(0, position.monthly.allocated || 0);
  const spent = Math.max(0, position.monthly.spent || 0);
  const balance = allocated - spent;
  const plannedDaily = allocated > 0 ? allocated / daysInMonth : 0;
  const actualDaily = spent / daysElapsed;
  const projectedSpent = actualDaily * daysInMonth;
  const projectedBalance = allocated - projectedSpent;
  const remainingDailyBudget = Math.max(0, balance / daysLeft);
  const dailyDelta = actualDaily - plannedDaily;
  const nudgeDaily = actualDaily > 0
    ? Math.min(actualDaily, Math.max(5, Math.min(25, actualDaily * 0.12)))
    : 0;

  return {
    allocated,
    spent,
    balance,
    daysElapsed,
    daysLeft,
    daysInMonth,
    plannedDaily,
    actualDaily,
    projectedSpent,
    projectedBalance,
    remainingDailyBudget,
    dailyDelta,
    nudgeDaily,
    nudgeByMonthEnd: nudgeDaily * daysLeft,
    topDailyRows: (position.monthly.rows || [])
      .filter(row => row.spent > 0)
      .sort((a, b) => b.spent - a.spent)
      .slice(0, 3)
      .map(row => ({ ...row, daily: row.spent / daysElapsed }))
  };
}

function buildDailyTrendOpportunity(trend) {
  if (trend.allocated <= 0) {
    return {
      amount: Math.max(0, trend.nudgeByMonthEnd),
      kicker: "Daily expense trend",
      title: "Add a monthly expenses budget to turn daily spending into goal signals",
      body: `Once flexible expenses have an allocation, this panel can compare actual daily spend with planned daily pace and estimate what can move into {goal}.`
    };
  }

  if (trend.spent <= 0) {
    return {
      amount: 0,
      kicker: "Daily expense trend",
      title: "No flexible expenses recorded yet this month",
      body: `As transactions come in, this will show whether your daily expense pace is creating extra room for {goal}.`
    };
  }

  if (trend.projectedBalance >= 0) {
    return {
      amount: trend.projectedBalance,
      kicker: "Under daily pace",
      title: `Flexible expenses are trending ${formatCurrency(trend.projectedBalance)} under budget`,
      body: `You are averaging ${formatCurrency(trend.actualDaily)}/day against a planned ${formatCurrency(trend.plannedDaily)}/day. If that pace holds, the projected leftover can move into {goal} at month end.`
    };
  }

  return {
    amount: trend.nudgeByMonthEnd,
    kicker: "Above daily pace",
    title: `Flexible expenses are running ${formatCurrency(Math.abs(trend.dailyDelta))}/day above plan`,
    body: `No zero-spend challenge needed. A practical ${formatCurrency(trend.nudgeDaily)}/day trim across flexible expenses for the remaining ${trend.daysLeft} day${trend.daysLeft === 1 ? "" : "s"} saves about ${formatCurrency(trend.nudgeByMonthEnd)} while you steer back toward budget.`
  };
}

function selectGoalForMotivation() {
  return goalsData
    .map((goal, idx) => ({ goal, idx, originalIdx:idx, remaining: getGoalRemainingAmount(goal) }))
    .filter(item => item.remaining > 0)
    .sort((a, b) => compareGoalPriorityOrder({ ...a.goal, originalIdx:a.idx }, { ...b.goal, originalIdx:b.idx }))[0]?.goal || goalsData[0] || null;
}

function getGoalRemainingAmount(goal) {
  if (!goal) return 0;
  const savedViaGoalTx = getSavedViaTransactions(goal.name);
  const totalSaved = goal.manualSaved + savedViaGoalTx;
  const effectiveTarget = goal.target * (1 + (goal.goalBuffer || 0) / 100);
  return Math.max(0, effectiveTarget - totalSaved);
}

function buildGoalMomentumImpact(goal, amount, recurring) {
  if (!goal || amount <= 0) return "Even a small saved amount makes the next goal easier.";

  const remaining = getGoalRemainingAmount(goal);
  const safeName = escapeHtml(goal.name);
  if (remaining <= 0) return `<strong>${safeName}</strong> is funded. Send this win to the next goal.`;

  const monthlyAlloc = Math.max(0, Number(goal.monthlyAlloc || 0) || 0);
  const pct = Math.min(100, (amount / remaining) * 100);

  if (recurring) {
    const boostedMonthly = monthlyAlloc + amount;
    if (boostedMonthly > 0) {
      const boostedMonths = Math.ceil(remaining / boostedMonthly);
      if (monthlyAlloc > 0) {
        const currentMonths = Math.ceil(remaining / monthlyAlloc);
        const fasterBy = Math.max(0, currentMonths - boostedMonths);
        if (fasterBy > 0) {
          return `<strong>${safeName}</strong> could move ${fasterBy} month${fasterBy === 1 ? "" : "s"} faster.`;
        }
      }
      return `<strong>${safeName}</strong> could finish in about ${boostedMonths} month${boostedMonths === 1 ? "" : "s"}.`;
    }
  }

  if (monthlyAlloc > 0) {
    const currentMonths = Math.ceil(remaining / monthlyAlloc);
    const afterBoostMonths = Math.ceil(Math.max(0, remaining - amount) / monthlyAlloc);
    const fasterBy = Math.max(0, currentMonths - afterBoostMonths);
    if (fasterBy > 0) {
      return `<strong>${safeName}</strong> could move ${fasterBy} month${fasterBy === 1 ? "" : "s"} closer.`;
    }
  }

  return `That covers <strong>${pct >= 10 ? pct.toFixed(0) : pct.toFixed(1)}%</strong> of <strong>${safeName}</strong>'s remaining gap.`;
}

function buildGoalMomentumChips(position, trend, focusGoal) {
  const focusRemaining = getGoalRemainingAmount(focusGoal);
  const chips = trend.topDailyRows.map(row => `
    <span class="gm-chip">${escapeHtml(row.category)} avg <strong>${formatCurrency(row.daily)}/day</strong></span>
  `);

  if (focusGoal) {
    chips.push(`<span class="gm-chip">${escapeHtml(focusGoal.name)} left <strong>${formatCurrency(focusRemaining)}</strong></span>`);
  }
  chips.push(`<span class="gm-chip">Days left <strong>${trend.daysLeft}</strong></span>`);
  chips.push(`<span class="gm-chip">Flexible spent <strong>${formatCurrency(position.monthly.spent)}</strong></span>`);

  return `<div class="gm-list">${chips.join("")}</div>`;
}

// ─── Individual Goal Card ──────────────────────────────────────────

function renderGoalCard(goal, idx, container) {
  const today       = new Date();
  const urgColor    = { Critical:"#dc2626", High:"#ea580c", Medium:"#ca8a04", Low:"#16a34a" };
  const urgIcon     = { Critical:"🔴", High:"🟠", Medium:"🟡", Low:"🟢" };
  const forcePriorityBadge = isForcePriorityGoal(goal)
    ? `<span class="deadline-badge priority">Forced</span>`
    : "";

  const savedViaGoalTx = getSavedViaTransactions(goal.name);
  const spentViaGoalTx = getGoalSpentViaTransactions(goal.name);
  const extraTxProgress = Math.max(0, savedViaGoalTx - spentViaGoalTx);
  const totalSaved     = goal.manualSaved + savedViaGoalTx;
  const bufferPct      = Number(goal.goalBuffer || 0) || 0;
  const bufferAmount   = goal.target * (bufferPct / 100);
  const effectiveTarget = goal.target + bufferAmount;
  const remaining      = Math.max(0, effectiveTarget - totalSaved);
  const requirementLeft = remaining;
  const baseRemaining  = Math.max(0, goal.target - totalSaved);
  const bufferRemaining = Math.max(0, effectiveTarget - Math.max(totalSaved, goal.target));
  const pct            = effectiveTarget > 0 ? Math.min(100, (totalSaved / effectiveTarget) * 100) : 0;
  const baseTargetMet  = totalSaved >= goal.target;
  const claimExposureByGoal = computeGoalPendingClaimExposure(computeDeployableBalance());
  const pendingExposure = claimExposureByGoal[idx] || 0;
  const claimBackedLine = pendingExposure > 0
    ? `<div class="goal-tx-line" style="color:#92400e;">${formatCurrency(pendingExposure)} of this allocation is claim-backed until reimbursement arrives.</div>`
    : "";

  // Deadline math
  let monthsLeft = null, endDateObj = null;
  if (goal.endDate) {
    const p = goal.endDate.split("-");
    if (p.length === 3) {
      endDateObj = new Date(+p[0], +p[1]-1, +p[2]);
      if (endDateObj > today) {
        monthsLeft = countGoalContributionMonthsBeforeDeadline(endDateObj, today);
      }
    }
  }

  const requiredMonthly = monthsLeft && monthsLeft > 0 ? remaining / monthsLeft : 0;
  let effectiveAlloc    = goal.monthlyAlloc;

  // Auto-suggest allocation
  let recommendation = "";
  const avgSave = Math.max(0, historicalStats.avgMonthlySavings);
  const totalOtherAlloc = goalsData.reduce((s,g,i) => i===idx ? s : s + g.monthlyAlloc, 0);
  const availableForThis = Math.max(0, avgSave - totalOtherAlloc);

  if (requiredMonthly > 0) {
    effectiveAlloc = effectiveAlloc || requiredMonthly;
    if (requiredMonthly > availableForThis) {
      recommendation = `⚠️ Need ${formatCurrency(requiredMonthly)}/mo to hit deadline but only ${formatCurrency(availableForThis)}/mo available after other goals. Consider reducing other allocations or extending deadline.`;
    } else {
      recommendation = `✅ On track — ${formatCurrency(requiredMonthly)}/mo needed to hit deadline, within your savings capacity.`;
    }
  } else if (!goal.monthlyAlloc && avgSave > 0 && availableForThis > 0) {
    const suggested = Math.round(availableForThis * 0.3);
    effectiveAlloc = suggested;
    recommendation = `💡 No deadline set. Suggested ${formatCurrency(suggested)}/mo based on ~30% of your ${formatCurrency(availableForThis)}/mo available capacity.`;
  } else if (!goal.monthlyAlloc) {
    recommendation = `💡 Set a monthly allocation or deadline to get a forecast.`;
  }
  const monthlyKpiAmount = requiredMonthly > 0
    ? requiredMonthly
    : (goal.monthlyAlloc || effectiveAlloc);

  // Forecast
  const monthsToTarget  = effectiveAlloc > 0 ? Math.ceil(remaining / effectiveAlloc) : null;
  const forecastDate    = monthsToTarget != null ? new Date(today.getFullYear(), today.getMonth() + monthsToTarget, 1) : null;
  const forecastDeadlineDelta = forecastDate && endDateObj
    ? (endDateObj.getFullYear() - forecastDate.getFullYear()) * 12 + (endDateObj.getMonth() - forecastDate.getMonth())
    : null;
  const forecastTimingText = forecastDeadlineDelta !== null
    ? (forecastDeadlineDelta > 0
      ? ` · ${forecastDeadlineDelta}mo early`
      : (forecastDeadlineDelta === 0 ? " · on deadline" : ` · ${Math.abs(forecastDeadlineDelta)}mo late`))
    : "";
  const forecastText    = forecastDate
    ? `${baseTargetMet && bufferRemaining > 0 ? "Buffer forecast" : "Projected funding"}: <strong>${forecastDate.toLocaleDateString("en-SG",{month:"short",year:"numeric"})}</strong> (${monthsToTarget} month${monthsToTarget===1?"":"s"}${forecastTimingText})`
    : `<span style="color:var(--muted);">Set a monthly allocation to get a forecast</span>`;

  // Deadline status
  let deadlineStatus = "";
  if (endDateObj) {
    if (endDateObj <= today) {
      deadlineStatus = `<span class="deadline-badge overdue">OVERDUE</span>`;
    } else if (baseTargetMet && bufferRemaining > 0) {
      deadlineStatus = `<span class="deadline-badge buffer">Base met, buffer pending</span>`;
    } else if (forecastDate && forecastDate > endDateObj) {
      const monthsBehind = (forecastDate.getFullYear()-endDateObj.getFullYear())*12+(forecastDate.getMonth()-endDateObj.getMonth());
      deadlineStatus = `<span class="deadline-badge behind">⚠️ ${monthsBehind}mo behind deadline</span>`;
    } else if (forecastDate) {
      deadlineStatus = forecastDeadlineDelta > 0
        ? `<span class="deadline-badge ontrack">✓ ${forecastDeadlineDelta}mo early</span>`
        : `<span class="deadline-badge ontrack">✓ On deadline</span>`;
    }
  }

  const daysToDeadline = endDateObj ? Math.ceil((endDateObj - today) / 86400000) : null;
  const deadlineLabel  = endDateObj
    ? `${formatDateDisplay(goal.endDate)} ${daysToDeadline !== null ? `(${daysToDeadline > 0 ? daysToDeadline+" days left" : "past due"})` : ""}`
    : "No deadline";
  const bufferLine = bufferPct > 0
    ? `<div class="goal-buffer-line ${baseTargetMet ? "ok" : ""}">
        ${baseTargetMet
          ? `Base target met. Forecast is now funding the ${formatCurrency(bufferAmount)} buffer.`
          : `Includes ${formatCurrency(bufferAmount)} buffer (${bufferPct}% above base target).`}
      </div>`
    : "";

  const div = document.createElement("div");
  div.className = "goal-card";
  div.dataset.goalName = goal.name;
  div.dataset.goalTarget = String(goal.target || 0);
  div.dataset.goalSaved = String(goal.manualSaved || 0);
  div.dataset.goalAlloc = String(goal.monthlyAlloc || 0);
  div.dataset.goalStart = goal.startDate || "";
  div.dataset.goalEnd = goal.endDate || "";
  div.dataset.goalUrgency = goal.urgency || "Medium";
  div.dataset.goalNotes = goal.notes || "";
  div.dataset.goalColor = goal.color || "";
  div.dataset.goalBuffer = String(goal.goalBuffer || 0);
  div.dataset.goalPriority = String(goal.priority || 0);
  div.style.cssText = `border-top: 3px solid ${urgColor[goal.urgency]||"#ca8a04"};`;
  div.innerHTML = `
    <div class="goal-card-top">
      <div style="display:flex;align-items:center;gap:8px;flex:1;min-width:0;">
        <span style="width:12px;height:12px;border-radius:50%;background:${goal.color};flex-shrink:0;display:inline-block;"></span>
        <strong style="font-size:15px;white-space:nowrap;overflow:hidden;text-overflow:ellipsis;">${escapeHtml(goal.name)}</strong>
        <span style="font-size:12px;font-weight:600;color:${urgColor[goal.urgency]||"#ca8a04"};white-space:nowrap;">${urgIcon[goal.urgency]||"🟡"} ${goal.urgency}</span>
        ${forcePriorityBadge}
        ${deadlineStatus}
      </div>
      <div style="display:flex;gap:6px;flex-shrink:0;">
        <button class="btn-icon" onclick="toggleGoalEdit(${idx})" title="Edit">✏️</button>
        <button class="btn-icon btn-icon-danger" onclick="deleteGoal(${idx})" title="Delete">🗑️</button>
      </div>
    </div>

    <div class="goal-kpis">
      <div class="gkpi"><span class="gkpi-l">Target</span><span class="gkpi-v">${formatCurrency(effectiveTarget)}</span></div>
      <div class="gkpi"><span class="gkpi-l">Allocated</span><span class="gkpi-v green">${formatCurrency(goal.manualSaved)}</span></div>
      <div class="gkpi"><span class="gkpi-l">Spent</span><span class="gkpi-v">${formatCurrency(spentViaGoalTx)}</span></div>
      <div class="gkpi"><span class="gkpi-l">Remaining</span><span class="gkpi-v ${requirementLeft>0?'red':''}">${formatCurrency(requirementLeft)}</span></div>
    </div>

    <div class="goal-progress-wrap">
      <div class="goal-pbar"><div class="goal-pfill" style="width:${pct.toFixed(1)}%;background:${goal.color};"></div></div>
      <span class="goal-pct-label">${pct.toFixed(1)}%</span>
    </div>

    <div class="goal-compact-meta">
      <span>Deadline <strong>${deadlineLabel}</strong></span>
    </div>

    <details class="goal-card-details">
      <summary>Forecast & details</summary>
      <div class="goal-card-detail-body">
        <p>${formatCurrency(totalSaved)} covered · ${formatCurrency(monthlyKpiAmount)}/month planned</p>
        <div class="goal-meta">
          ${goal.startDate ? `<span>Start: ${formatDateDisplay(goal.startDate)}</span>` : ""}
          ${goal.notes ? `<span>${escapeHtml(goal.notes)}</span>` : ""}
        </div>
        ${bufferLine}
        <div class="goal-forecast-line">${forecastText}</div>
        ${requiredMonthly > 0 ? `<div class="goal-req-line">Funding required: ${formatCurrency(requiredMonthly)}/mo to hit deadline</div>` : ""}
        ${bufferPct > 0 && baseRemaining <= 0 && bufferRemaining > 0 ? `<div class="goal-req-line">Buffer left: ${formatCurrency(bufferRemaining)}</div>` : ""}
        ${recommendation ? `<div class="goal-rec-line">${recommendation}</div>` : ""}
        ${claimBackedLine}
        ${spentViaGoalTx > 0 ? `<div class="goal-tx-line">${formatCurrency(spentViaGoalTx)} already spent from this goal. With saved money included, required left is ${formatCurrency(requirementLeft)}. ${formatCurrency(goal.manualSaved)} remains allocated.</div>` : ""}
        ${extraTxProgress > 0 ? `<div class="goal-tx-line">${formatCurrency(extraTxProgress)} tracked via other goal transactions.</div>` : ""}
      </div>
    </details>

    <!-- Edit Form -->
    <div id="editGoal_${idx}" class="goal-edit-form" style="display:none;">
      <div class="goal-form-grid" style="margin-top:12px;">
        <div class="gf-group full"><label>Goal Name</label><input type="text" id="eg_name_${idx}" value="${escapeHtml(goal.name)}"></div>
        <div class="gf-group"><label>Target (SGD)</label><input type="number" id="eg_target_${idx}" value="${goal.target}"></div>
        <div class="gf-group"><label>Manual Allocation (SGD)</label><input type="number" id="eg_saved_${idx}" value="${goal.manualSaved}" step="0.01"></div>
        <div class="gf-group"><label>Monthly Allocation (SGD)</label><input type="number" id="eg_alloc_${idx}" value="${goal.monthlyAlloc}"></div>
        <div class="gf-group"><label>Start Date</label><input type="date" id="eg_start_${idx}" value="${goal.startDate}"></div>
        <div class="gf-group"><label>Deadline</label><input type="date" id="eg_end_${idx}" value="${goal.endDate}"></div>
        <div class="gf-group">
          <label>Priority</label>
          <select id="eg_urgency_${idx}">
            <option value="Critical" ${goal.urgency==="Critical"?"selected":""}>🔴 Critical</option>
            <option value="High"     ${goal.urgency==="High"    ?"selected":""}>🟠 High</option>
            <option value="Medium"   ${goal.urgency==="Medium"  ?"selected":""}>🟡 Medium</option>
            <option value="Low"      ${goal.urgency==="Low"     ?"selected":""}>🟢 Low</option>
          </select>
        </div>
        <div class="gf-group"><label>Buffer % above target</label><input type="number" id="eg_buffer_${idx}" value="${goal.goalBuffer||0}" step="1" min="0" max="100" placeholder="0"></div>
        <div class="gf-group">
          <label>Smart Assign Override</label>
          <label class="goal-force-check">
            <input type="checkbox" id="eg_priority_${idx}" ${isForcePriorityGoal(goal) ? "checked" : ""}>
            <span>Force above urgency</span>
          </label>
        </div>
        <div class="gf-group"><label>Color</label><input type="color" id="eg_color_${idx}" value="${goal.color}" style="height:38px;padding:2px 4px;border-radius:6px;border:1px solid var(--border);width:100%;"></div>
        <div class="gf-group full"><label>Notes</label><input type="text" id="eg_notes_${idx}" value="${escapeHtml(goal.notes)}"></div>
      </div>
      <div style="display:flex;gap:8px;margin-top:12px;">
        <button class="btn-primary btn-sm" onclick="saveEditGoal(${idx})">Save</button>
        <button class="btn-secondary btn-sm" onclick="toggleGoalEdit(${idx})">Cancel</button>
      </div>
    </div>

    <div style="margin-top:10px;">
      <a class="btn-deduct btn-sm" href="add-transaction.html?goal=${encodeURIComponent(goal.name)}">Record goal expense</a>
    </div>
  `;
  container.appendChild(div);


}

// ─── Helpers ──────────────────────────────────────────────────────

function getSavedViaTransactions(goalName) {
  return cachedGoalCalculation("saved:" + goalName, () => calculateSavedViaTransactions(goalName));
}

function calculateSavedViaTransactions(goalName) {
  if (goalsInsuranceState?.linkedName === goalName) return 0; // Payments consume reserves; they never fund the next renewal.

  return allTxForGoals
    .filter(r => clean(r["Sub Category"]).toLowerCase() === ("goal: " + goalName).toLowerCase())
    .reduce((s,r) => s + getGoalTransactionProgressImpact(r), 0);
}

function getGoalTransactionProgressImpact(row) {
  const amount = getAmount(row["Amount"]);
  if (amount <= 0) return 0;

  const main = clean(row["Main Category"]).toLowerCase();
  if (main === "transfer") return 0;
  return amount;
}

function getGoalSpentViaTransactions(goalName) {
  return cachedGoalCalculation("spent:" + goalName, () => calculateGoalSpentViaTransactions(goalName));
}

function calculateGoalSpentViaTransactions(goalName) {
  return allTxForGoals
    .filter(r => clean(r["Sub Category"]).toLowerCase() === ("goal: " + goalName).toLowerCase())
    .filter(isGoalExpenseTransaction)
    .reduce((sum, row) => sum + getAmount(row["Amount"]), 0);
}

function isGoalExpenseTransaction(row) {
  const main = clean(row["Main Category"]).toLowerCase();
  return ["saving goal", "saving goals", "savings goal", "savings goals"].includes(main);
}

function roundGoalMoney(value) {
  return Math.round((Number(value) || 0) * 100) / 100;
}

function toggleAddForm() {
  const body = document.getElementById("addGoalFormBody");
  const hint = document.getElementById("addFormToggleHint");
  const open = body.style.display === "none";
  body.style.display = open ? "block" : "none";
  hint.textContent   = open ? "Click to collapse" : "Click to expand";
  if (open) {
    // Auto-assign next unused color
    const colorInput = document.getElementById("gf_color");
    if (colorInput) colorInput.value = getNextGoalColor();
    // Smart start date: today by default (user can override)
    const startInput = document.getElementById("gf_start");
    if (startInput && !startInput.value) startInput.value = toDateInputValue(new Date());
    _updateAddGoalCalc();
  }
}

function _toggleAllocOverride() {
  const input = document.getElementById("gf_alloc");
  const display = document.getElementById("gf_alloc_display");
  if (input.style.display === "none") {
    input.style.display = "block";
    display.style.display = "none";
    const finalVal = document.getElementById("gf_alloc_final").value;
    if (finalVal && Number(finalVal) > 0) input.value = finalVal;
  } else {
    input.style.display = "none";
    display.style.display = "flex";
    _updateAddGoalCalc();
  }
}

function _updateAddGoalCalc() {
  const target = parseFloat(document.getElementById("gf_target")?.value) || 0;
  const saved = 0;
  const endVal = document.getElementById("gf_end")?.value;
  const startVal = document.getElementById("gf_start")?.value;
  const avgSave = Math.max(0, historicalStats.avgMonthlySavings);
  const otherAlloc = goalsData.reduce((s,g) => s + (g.monthlyAlloc||0), 0);
  const available = Math.max(0, avgSave - otherAlloc);

  const remaining = Math.max(0, target - saved);
  const today = new Date();

  let computed = 0;
  let summaryHtml = "";
  const summaryEl = document.getElementById("gf_calc_summary");
  const allocEl   = document.getElementById("gf_alloc_computed");
  const startHintEl = document.getElementById("gf_start_hint");
  const suggestionsEl = document.getElementById("gf_start_suggestions");

  if (target <= 0) {
    if (allocEl) allocEl.textContent = "—";
    if (summaryEl) summaryEl.style.display = "none";
    if (suggestionsEl) suggestionsEl.style.display = "none";
    return;
  }

  // ── Monthly allocation calc ────────────────────────────────────
  if (endVal && startVal) {
    const endDate   = new Date(endVal + "T00:00:00");
    const startDate = new Date(startVal + "T00:00:00");
    const monthsFromStart = countGoalContributionMonthsBeforeDeadline(endDate, startDate);
    const monthsFromNow   = countGoalContributionMonthsBeforeDeadline(endDate, today);
    computed = monthsFromStart > 0 ? Math.ceil(remaining / monthsFromStart) : remaining;
    const monthsText = monthsFromStart > 0
      ? `over ${monthsFromStart} future month${monthsFromStart===1?"":"s"}`
      : "before the deadline";

    const onTime = computed <= available;
    const feasibility = available > 0
      ? (computed / available * 100).toFixed(0) + "% of your available " + formatCurrency(available) + "/mo savings capacity"
      : "no historical savings data";

    summaryHtml = `
      <div class="gf-calc-row ${onTime?'ok':'warn'}">
        <span class="gf-calc-icon">${onTime?'✅':'⚠️'}</span>
        <div class="gf-calc-body">
          <strong>${formatCurrency(computed)}/mo</strong> needed ${monthsText} to reach ${formatCurrency(target)} by ${endDate.toLocaleDateString("en-SG",{month:"short",year:"numeric"})}
          <div class="gf-calc-sub">That's ${feasibility}${onTime ? " — you can hit this!" : " — this exceeds your capacity. Extend the deadline or reduce the target."}</div>
          ${monthsFromNow !== monthsFromStart ? `<div class="gf-calc-sub">📌 Starting from your chosen start date (${monthsFromNow} future month${monthsFromNow===1?"":"s"} remain from today to deadline).</div>` : ""}
        </div>
      </div>`;
  } else if (endVal) {
    const endDate = new Date(endVal + "T00:00:00");
    const monthsLeft = countGoalContributionMonthsBeforeDeadline(endDate, today);
    const divisorMonths = Math.max(1, monthsLeft);
    computed = monthsLeft > 0 ? Math.ceil(remaining / monthsLeft) : remaining;

    // ── Start date suggestions ─────────────────────────────────
    // "Comfortable" = you could do it in half the time, so start that many months later
    // "Latest possible" = start just in time with your full available savings
    const latestMonths = available > 0 ? Math.max(1, Math.floor(remaining / available)) : divisorMonths;
    const comfortMonths = Math.max(1, Math.ceil(divisorMonths * 0.5));

    const latestStart = new Date(today.getFullYear(), today.getMonth() + Math.max(0, divisorMonths - latestMonths), 1);
    const comfortStart = new Date(today.getFullYear(), today.getMonth() + Math.max(0, divisorMonths - comfortMonths), 1);

    const lsStr = toDateInputValue(latestStart);
    const csStr = toDateInputValue(comfortStart);
    const nowStr = toDateInputValue(today);

    if (suggestionsEl) {
      suggestionsEl.style.display = "block";
      suggestionsEl.innerHTML = `
        <div class="gf-suggest-label">Start date suggestions:</div>
        <div class="gf-suggest-btns">
          <button class="gf-suggest-btn gf-suggest-now" onclick="document.getElementById('gf_start').value='${nowStr}';_updateAddGoalCalc();">
            <span class="gfs-icon">🚀</span>
            <span class="gfs-body"><span class="gfs-title">Start Today</span><span class="gfs-sub">${formatCurrency(computed)}/mo — spread it out</span></span>
          </button>
          ${csStr > nowStr ? `<button class="gf-suggest-btn gf-suggest-comfort" onclick="document.getElementById('gf_start').value='${csStr}';_updateAddGoalCalc();">
            <span class="gfs-icon">😌</span>
            <span class="gfs-body"><span class="gfs-title">Start ${comfortStart.toLocaleDateString("en-SG",{month:"short",year:"numeric"})}</span><span class="gfs-sub">halfway point — ${formatCurrency(Math.ceil(remaining/comfortMonths))}/mo</span></span>
          </button>` : ""}
          ${lsStr > csStr ? `<button class="gf-suggest-btn gf-suggest-late" onclick="document.getElementById('gf_start').value='${lsStr}';_updateAddGoalCalc();">
            <span class="gfs-icon">⏰</span>
            <span class="gfs-body"><span class="gfs-title">Start ${latestStart.toLocaleDateString("en-SG",{month:"short",year:"numeric"})}</span><span class="gfs-sub">latest possible — ${formatCurrency(available)}/mo (full capacity)</span></span>
          </button>` : ""}
        </div>
      `;
    }

    const onTime = computed <= available;
    const monthsText = monthsLeft > 0
      ? `over ${monthsLeft} future month${monthsLeft===1?"":"s"}`
      : "before the deadline";
    summaryHtml = `
      <div class="gf-calc-row ${onTime?'ok':'warn'}">
        <span class="gf-calc-icon">${onTime?'✅':'⚠️'}</span>
        <div class="gf-calc-body">
          <strong>${formatCurrency(computed)}/mo</strong> needed ${monthsText} to reach ${formatCurrency(target)}
          <div class="gf-calc-sub">${onTime ? "Within your capacity — pick a start date above to adjust the monthly amount." : "Exceeds your available " + formatCurrency(available) + "/mo. Start sooner, reduce target, or extend deadline."}</div>
        </div>
      </div>`;
  } else {
    // No deadline — suggest based on available capacity
    computed = available > 0 ? Math.round(available * 0.3) : 0;
    if (suggestionsEl) suggestionsEl.style.display = "none";
    summaryHtml = computed > 0
      ? `<div class="gf-calc-row ok"><span class="gf-calc-icon">💡</span><div class="gf-calc-body">No deadline — suggested <strong>${formatCurrency(computed)}/mo</strong> (30% of your ${formatCurrency(available)}/mo available). Set a deadline to get an exact number and start date suggestions.</div></div>`
      : `<div class="gf-calc-row neutral"><span class="gf-calc-icon">💡</span><div class="gf-calc-body">Set a target deadline to calculate the required monthly allocation and get smart start date suggestions.</div></div>`;
  }

  if (allocEl) allocEl.textContent = computed > 0 ? formatCurrency(computed) + "/mo" : "—";
  document.getElementById("gf_alloc_final").value = computed;
  // Keep override input in sync
  const overrideInp = document.getElementById("gf_alloc");
  if (overrideInp && overrideInp.style.display !== "none" && !overrideInp.dataset.manuallySet) {
    overrideInp.value = computed || "";
  }
  if (summaryEl) {
    summaryEl.style.display = summaryHtml ? "block" : "none";
    summaryEl.innerHTML = summaryHtml;
  }
  // Start date hint
  if (startHintEl && endVal) {
    const startDate = new Date((startVal||toDateInputValue(today)) + "T00:00:00");
    const endDate   = new Date(endVal + "T00:00:00");
    const mos = countGoalContributionMonthsBeforeDeadline(endDate, startDate);
    startHintEl.textContent = mos > 0 ? mos + " future month" + (mos === 1 ? "" : "s") + " to deadline" : "no future monthly slot before deadline";
  } else if (startHintEl) {
    startHintEl.textContent = "";
  }
}

function toggleGoalEdit(idx) {
  const el = document.getElementById("editGoal_" + idx);
  el.style.display = el.style.display === "none" ? "block" : "none";
}

async function toggleGoalAccount(checkbox) {
  const name = checkbox.value;
  if (checkbox.checked) {
    if (!goalSavingsAccts.includes(name)) goalSavingsAccts.push(name);
  } else {
    goalSavingsAccts = goalSavingsAccts.filter(n => n !== name);
  }
  historicalStats = computeHistoricalStats(allTxForGoals);
  renderGoalsPage();
  // Auto-save silently — no alert, just log
  try {
    await writeBudgetSetupRange("AD2:AD2", [[goalSavingsAccts.join("|")]]);
    await refreshGoalBudgetMetadataFromExcel();
    log("Account selection auto-saved.");
  } catch(err) {
    log("Auto-save failed: " + err.message);
  }
}

function buildGoalsSaveValues() {
  const values = goalsData.map(g => [
    g.name, g.target, Math.round((Number(g.manualSaved || 0)) * 100) / 100, g.monthlyAlloc,
    g.startDate, g.endDate, g.urgency, g.notes, g.color,
    g.goalBuffer || 0, g.priority
  ]);
  while (values.length < MAX_GOALS) values.push(["","","","","","","","","","",""]);
  return values;
}

function setGoalsAutoSaveStatus(message, tone = "") {
  ["goalsAutosaveStatus", "allocAutosaveStatus"].forEach(id => {
    const el = document.getElementById(id);
    if (!el) return;
    el.textContent = message;
    el.className = "panel-hint goals-autosave-status" + (tone ? " " + tone : "");
  });
}

function scheduleGoalsAutoSave(delay = 700) {
  clearTimeout(goalsAutoSaveTimer);
  setGoalsAutoSaveStatus("Saving soon...");
  goalsAutoSaveTimer = setTimeout(() => {
    persistGoalsToExcel({ silent: true, includeBoosts: false });
  }, delay);
}

function waitForGoalsAutoSaveIdle(timeoutMs = 5000) {
  const started = Date.now();
  return new Promise(resolve => {
    const check = () => {
      if (!goalsAutoSaveInFlight) {
        resolve(true);
        return;
      }
      if (Date.now() - started >= timeoutMs) {
        resolve(false);
        return;
      }
      setTimeout(check, 100);
    };
    check();
  });
}

async function persistGoalsToExcel(options = {}) {
  if (goalsAutoSaveInFlight) {
    if (options.waitForIdle === true) {
      const idle = await waitForGoalsAutoSaveIdle();
      if (idle) return persistGoalsToExcel({ ...options, waitForIdle: false });
    }
    scheduleGoalsAutoSave(1000);
    return false;
  }

  const silent = options.silent === true;
  const includeBoosts = options.includeBoosts === true;
  goalsAutoSaveInFlight = true;

  try {
    setGoalsAutoSaveStatus("Saving...");
    const liveManaged = (await readBudgetSetupRange('AK2:AN2')).values?.[0] || [];
    if (typeof FinTaxStore !== 'undefined') {
      const liveTax = FinTaxStore.parse(liveManaged[0]);
      if (liveTax.pendingGoal || Number(liveTax.revision || 0) !== goalsTaxRevision) {
        throw new Error('Personal Tax changed. Reload Goals before saving so the new tax year is preserved.');
      }
    }
    if(typeof FinPropertyTaxStore !== 'undefined'){const live=FinPropertyTaxStore.parse(liveManaged[2]);if(live.pendingGoal||Number(live.revision||0)!==goalsPropertyTaxRevision)throw Error('Property Tax changed. Reload Goals before saving.');}
    const liveInsurance = FinInsurance.parse(liveManaged[1]);
    if (liveInsurance.pending || liveInsurance.revision !== goalsInsuranceRevision) throw new Error('Insurance changed. Reload Goals before saving.');
    const updates = [
      { sheetName: "Budget Setup", rangeAddress: GOALS_RANGE, values: buildGoalsSaveValues() },
      { sheetName: "Budget Setup", rangeAddress: "AG2:AG2", values: [[JSON.stringify(Object.fromEntries(goalsData.map(goal => [goal.name, goal.group === "Needs" ? "Needs" : "Wants"])) )]] }
    ];
    const emergency=goalsData.find(g=>accountKey(g.name)==="emergency fund" && g.safetyFloor!==undefined);
    const changedFloor=emergency && Number(emergency.safetyFloor)!==readEmergencyFloorCell(loadedEmergencyFloorCell);
    const liveFloor=String(liveManaged[3]??"");
    if(changedFloor){
      if(liveFloor!==loadedEmergencyFloorCell)throw Error("Emergency safety floor changed on another device. Reload before saving.");
      if(liveFloor){let known=false;try{known=JSON.parse(liveFloor)?.kind==="emergency-safety-floor";}catch{}if(!known)throw Error("Budget Setup AN2 is already in use; safety floor could not be saved.");}
      updates.push({sheetName:"Budget Setup",rangeAddress:"AN2:AN2",values:[[JSON.stringify({kind:"emergency-safety-floor",amount:Number(emergency.safetyFloor)})]]});
    }
    if (includeBoosts) {
      incomeBoosts = _normaliseIncomeBoosts(incomeBoosts, true);
      updates.push({ sheetName: "Budget Setup", rangeAddress: BOOSTS_RANGE, values: [[JSON.stringify(incomeBoosts)]] });
    }
    await writeExcelRanges(updates);
    if(changedFloor)loadedEmergencyFloorCell=JSON.stringify({kind:"emergency-safety-floor",amount:Number(emergency.safetyFloor)});
    if (includeBoosts) incomeBoostsDirty = false;
    // A refresh failure must not misreport already-confirmed writes as failed.
    try { await refreshGoalBudgetMetadataFromExcel(); }
    catch (error) { log("Goals saved; budget metadata refresh pending: " + error.message); }
    setGoalsAutoSaveStatus("Saved to Excel", "ok");
    log("Goals saved.");
    return true;
  } catch (err) {
    setGoalsAutoSaveStatus("Save failed", "error");
    log("SAVE ERROR: " + err.message);
    if (!silent) throw err;
    return false;
  } finally {
    goalsAutoSaveInFlight = false;
  }
}

// ─── CRUD ─────────────────────────────────────────────────────────

async function addGoal() {
  const name   = document.getElementById("gf_name").value.trim();
  const target = parseFloat(document.getElementById("gf_target").value) || 0;
  const savedInput = document.getElementById("gf_saved");
  const saved  = savedInput ? (parseFloat(savedInput.value) || 0) : 0;
  const start  = document.getElementById("gf_start").value;
  const end    = document.getElementById("gf_end").value;
  const urg    = document.getElementById("gf_urgency").value;
  const notes  = document.getElementById("gf_notes").value.trim();
  const color  = document.getElementById("gf_color").value;
  const priority = document.getElementById("gf_priority")?.checked ? 1 : 0;

  // Use override input if visible, otherwise use computed value
  const overrideInp = document.getElementById("gf_alloc");
  const computedVal = parseFloat(document.getElementById("gf_alloc_final").value) || 0;
  const alloc = (overrideInp && overrideInp.style.display !== "none")
    ? (parseFloat(overrideInp.value) || 0)
    : computedVal;

  if (!name)   { alert("Please enter a goal name."); return; }
  if (target <= 0) { alert("Please enter a target amount."); return; }
  if (goalsData.length >= MAX_GOALS) { alert("Maximum " + MAX_GOALS + " goals."); return; }

  goalsData.push({ name, target, manualSaved:saved, monthlyAlloc:alloc, startDate:start, endDate:end, urgency:urg, notes, color, goalBuffer:0, priority });
  renderGoalsPage();
  await persistGoalsToExcel({ silent: true });
}

async function saveEditGoal(idx) {
  goalsData[idx] = {
    name:         document.getElementById("eg_name_"   +idx).value.trim(),
    target:       parseFloat(document.getElementById("eg_target_"+idx).value) || 0,
    manualSaved:  parseFloat(document.getElementById("eg_saved_" +idx).value) || 0,
    monthlyAlloc: parseFloat(document.getElementById("eg_alloc_" +idx).value) || 0,
    startDate:    document.getElementById("eg_start_"  +idx).value,
    endDate:      document.getElementById("eg_end_"    +idx).value,
    urgency:      document.getElementById("eg_urgency_"+idx).value,
    notes:        document.getElementById("eg_notes_"  +idx).value.trim(),
    color:        document.getElementById("eg_color_"  +idx).value,
    goalBuffer:   Math.min(100, Math.max(0, parseFloat(document.getElementById("eg_buffer_"+idx).value) || 0)),
    priority:     document.getElementById("eg_priority_"+idx)?.checked ? 1 : 0,
  };
  renderGoalsPage();
  await persistGoalsToExcel({ silent: true });
}

async function deleteGoal(idx) {
  if (!confirm(`Delete goal "${goalsData[idx].name}"?`)) return;
  goalsData.splice(idx, 1);
  renderGoalsPage();
  await persistGoalsToExcel({ silent: true });
}

// ─── Save to Excel ─────────────────────────────────────────────────

async function saveGoalsToExcel(options = {}) {
  try {
    log("Saving goals...");
    const saved = await persistGoalsToExcel(options);
    if (!saved) return;
    if (options.silent !== true) alert("Goals saved to Excel.");
    log("Done.");
  } catch(err) { log("SAVE ERROR: " + err.message); alert(err.message); }
}

// saveGoalAccountsToExcel removed — account selection now auto-saves on toggle

// ─── Utility ──────────────────────────────────────────────────────

function toDateInputValue(d) {
  return d.getFullYear() + "-" + String(d.getMonth()+1).padStart(2,"0") + "-" + String(d.getDate()).padStart(2,"0");
}

/** Parse a goal date value that might be an Excel serial number or a YYYY-MM-DD string */
function parseGoalDateValue(value) { return _parseGoalDateValue(value); }

/** Convert a raw goal date value (serial or string) to YYYY-MM-DD string for input[type=date] */
function goalDateToInputValue(value) { return _goalDateToInputValue(value); }

/** Display a goal date value in a human-readable format */
function formatDateDisplay(value) {
  if (!value) return "";
  const d = _parseGoalDateValue(value);
  if (!d) return String(value);
  return d.toLocaleDateString("en-SG", { day:"2-digit", month:"short", year:"numeric" });
}

function clean(v)    { return String(v??"").trim(); }
function accountKey(v) { return clean(v).toLowerCase().replace(/\s+/g, " "); }
function fieldKey(v) { return clean(v).toLowerCase().replace(/[^a-z0-9]/g, ""); }
function getAmount(v){ const n = Number(String(v).replace(/[$,]/g,"")); return isNaN(n) ? 0 : n; }
function getRowValue(row, fieldName) {
  const wanted = fieldKey(fieldName);
  const key = Object.keys(row || {}).find(k => fieldKey(k) === wanted);
  return key ? row[key] : undefined;
}
function isClaimableRow(row) {
  return clean(getRowValue(row, "Claimable")).toLowerCase() === "yes";
}
function getClaimAmount(row) {
  const expenseAmount = getAmount(getRowValue(row, "Amount"));
  const storedClaimAmount = getAmount(getRowValue(row, "Claim Amount"));
  const claimAmount = storedClaimAmount > 0 ? storedClaimAmount : expenseAmount;
  return Math.min(expenseAmount, claimAmount);
}
function getPendingClaimReceivableAmount(row) {
  if (!isClaimableRow(row)) return 0;
  if (clean(getRowValue(row, "Claim Status")).toLowerCase() !== "pending") return 0;
  return getClaimAmount(row);
}
function getClaimReceivableAccount(row) {
  return clean(getRowValue(row, "Claim Account"));
}
function getClaimAdjustedExpenseAmount(row) {
  if (isBusinessTransaction(row, allAccounts)) return 0;
  const amount = getAmount(row["Amount"]);
  if (!isClaimableRow(row)) return amount;
  return Math.max(0, amount - getClaimAmount(row));
}
function formatCurrency(v) {
  return v.toLocaleString("en-SG", { style:"currency", currency:"SGD", minimumFractionDigits:2, maximumFractionDigits:2 });
}
function formatCurrencyShort(v) {
  const n = Number(v) || 0;
  const abs = Math.abs(n);
  const sign = n < 0 ? "-" : "";
  if (abs < 1000) return `${sign}$${Math.round(abs).toLocaleString("en-SG")}`;

  const units = [
    { value: 1_000_000_000, suffix: "b" },
    { value: 1_000_000, suffix: "m" },
    { value: 1_000, suffix: "k" }
  ];
  const unit = units.find(u => abs >= u.value) || units[units.length - 1];
  const scaled = abs / unit.value;
  const decimals = scaled >= 100 ? 0 : 1;
  const text = scaled.toFixed(decimals).replace(/\.0$/, "");
  return `${sign}$${text}${unit.suffix}`;
}
function escapeHtml(v) {
  return String(v).replaceAll("&","&amp;").replaceAll("<","&lt;").replaceAll(">","&gt;").replaceAll('"',"&quot;");
}
function parseExcelDate(value) {
  if (!value) return null;
  if (value instanceof Date) return value;
  if (typeof value === "number") { const d = XLSX.SSF.parse_date_code(value); return new Date(d.y,d.m-1,d.d); }
  const s = String(value).trim();
  const ddmm = s.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/);
  if (ddmm) return new Date(+ddmm[3], +ddmm[2]-1, +ddmm[1]);
  const iso = s.match(/^(\d{4})-(\d{2})-(\d{2})$/);
  if (iso) return new Date(+iso[1], +iso[2]-1, +iso[3]);
  return null;
}

function insuranceReserveForMonth(month) {
  if (!goalsInsuranceState?.linkedName) return 0;
  return FinInsurance.reserve(goalsInsuranceState,month.getFullYear()+'-'+String(month.getMonth()+1).padStart(2,'0')+'-01');
}

function roadmapCompactMoney(value) {
  return Math.round((Number(value) || 0) * 100) / 100;
}
function roadmapCompactGoalTargetWithBuffer(idx) {
  const goal = goalsData[idx];
  return goal ? goal.target * (1 + (goal.goalBuffer || 0) / 100) : 0;
}
function roadmapCompactRecordedForGoal(idx) {
  const goal = goalsData[idx];
  if (!goal) return 0;
  return roadmapCompactMoney(Math.min(roadmapCompactGoalTargetWithBuffer(idx), Math.max(0, getSavedViaTransactions(goal.name))));
}
function roadmapCompactGoalDaysUntilDeadline(idx) {
  const goal = goalsData[idx];
  const deadline = _parseGoalDateValue(goal?.endDate);
  if (!deadline) return null;
  const today = new Date();
  today.setHours(0, 0, 0, 0);
  deadline.setHours(0, 0, 0, 0);
  return Math.ceil((deadline - today) / 86400000);
}
function roadmapCompactGoalNeedsCashNow(idx) {
  const days = roadmapCompactGoalDaysUntilDeadline(idx);
  return days !== null && days <= 31;
}
function roadmapCompactRequiredAssignedToday(idx) {
  if(goalsData[idx]?.insuranceManaged){const now=FinInsurance.today();const d=new Date(now+'T12:00:00Z');d.setUTCDate(d.getUTCDate()+31);const cutoff=d.toISOString().slice(0,10);return FinInsurance.funding(goalsInsuranceState,0,now).filter(m=>m.fundBy<=cutoff).reduce((s,m)=>s+m.amount,0);}
  if (!roadmapCompactGoalNeedsCashNow(idx)) return 0;
  return roadmapCompactMoney(Math.max(0, roadmapCompactGoalTargetWithBuffer(idx)));
}
function roadmapGetCompactFundingOrder() {
  return getPrioritizedGoalIndexes();
}
function roadmapGoalSpendScenario(amount, sourceIndex=null) {
  const originalCompute=computeDeployableBalance, dep=originalCompute();
  const saved=goalsData.map(g=>Number(g.manualSaved||0));
  const limit=sourceIndex===null?dep.deployable:Math.min(dep.deployable,goalAssignmentFunding(dep)[sourceIndex]?.cash||0);
  if(!Number.isFinite(amount)||amount>limit+.001||(amount<0&&sourceIndex!==null))return null;
  let remaining=amount;
  if(sourceIndex!==null){goalsData[sourceIndex].manualSaved=Math.max(0,saved[sourceIndex]-remaining);remaining=0;}
  else {
    remaining=Math.max(0,remaining-Math.max(0,dep.deployable-saved.reduce((s,n)=>s+n,0)));
    for(const i of roadmapGetCompactFundingOrder().slice().reverse()){
      const used=Math.min(remaining,saved[i]);goalsData[i].manualSaved=saved[i]-used;remaining-=used;
    }
  }
  try {
    computeDeployableBalance=()=>{
      if(!Number.isFinite(dep.rawSavings))return {...dep,deployable:Math.max(0,dep.deployable-amount)};
      const position=CashRules.cashPosition(dep.rawSavings-amount,ccOwed,dep.unpaidGoalBills,dep.remainingMonthlyExpenseBudget,{total:dep.futureSalaryHold,details:dep.futureSalaryHoldDetails||[]});
      return {...dep,rawSavings:dep.rawSavings-amount,deployable:position.afterBudget,currentMonthCash:position.cash,currentCashShortfall:position.shortfall,futureSalaryGoalBuckets:position.buckets,futureSalaryGoalBucketTotal:position.bucketTotal};
    };
    const model=buildGoalProjectionModel(18,60);
    const floor=emergencyFloorStatus(computeDeployableBalance());
    const floorGap=floor.gap;
    const assigned=goalsData.reduce((s,g)=>s+Number(g.manualSaved||0),0);
    const nearNeed=goalsData.reduce((s,g,i)=>s+Math.max(0,roadmapCompactRequiredAssignedToday(i)-roadmapCompactRecordedForGoal(i)),0);
    const ok=(amount<=0||floorGap<.005) && assigned<=goalAssignableFunds(dep)-amount+.001 && nearNeed<=goalAssignableFunds(dep)-amount+.001 &&
      !(dep.currentCashShortfall>0.005) && !model.monthLedger.some(m=>m.carryOut>.005) && model.goalState.every((g,i)=>{
        if(g.insuranceMilestones)return !g.insuranceUnverified&&g.insuranceMilestones.filter(m=>m.inRange).every(m=>m.gap<.005);
        if(g.deadlineMo===null||g.deadlineMo>=model.MONTHS)return false;
        return model.progressDollars[i][Math.max(0,g.deadlineMo)]>=g.effectiveTarget-.005;
      });
    return {ok,model,floorGap,cashGap:Math.max(0,assigned-(goalAssignableFunds(dep)-amount),nearNeed-(goalAssignableFunds(dep)-amount),dep.currentCashShortfall||0),carryGap:Math.max(0,...model.monthLedger.map(m=>m.carryOut||0))};
  } finally {computeDeployableBalance=originalCompute;goalsData.forEach((g,i)=>{g.manualSaved=saved[i];});}
}
function roadmapComputeSpendingRoom(sourceIndex=null) {
  const dep=computeDeployableBalance();
  if(emergencyFloorStatus(dep).gap>.005||!roadmapGoalSpendScenario(0,sourceIndex)?.ok)return 0;
  let lo=0,hi=Math.floor(Math.max(0,sourceIndex===null?dep.deployable:Math.min(dep.deployable,goalAssignmentFunding(dep)[sourceIndex]?.cash||0))*100);
  // Cent precision, checked at every trial against ALL deadlines and renewals.
  while(lo<hi){const mid=Math.ceil((lo+hi)/2);if(roadmapGoalSpendScenario(mid/100,sourceIndex)?.ok)lo=mid;else hi=mid-1;}
  return lo/100;
}


// Read-only presentation data from the same allocator. Current-month allocations
// are proposed; manual assignments exclude advance cash that appears in its salary month.
function buildRoadmapForecastView(model){
  const months=model.monthLedger.map((l,m)=>{
    const goals=model.goalState.map((g,j)=>({name:g.name,group:g.group,amount:Math.max(0,model.allocationData[j]?.[m]||0),advance:Math.max(0,model.advanceAllocationData?.[j]?.[m]||0)}));
    return {label:model.fullLabels[m],salary:l.salary,budget:l.budget,adjustment:l.adjustment,surplusIn:l.surplusIn,unallocated:l.unallocated,deficit:l.carryOut,received:!!l.recordedSalary,goals,total:goals.reduce((sum,g)=>sum+g.amount,0)};
  });
  const goals=model.goalState.map((g,i)=>{
    const deadline=g.deadlineMo,unknown=g.insuranceMilestones?!!g.insuranceUnverified:deadline===null||deadline>=model.MONTHS;
    const gap=g.insuranceMilestones?Math.max(0,...g.insuranceMilestones.filter(m=>m.inRange).map(m=>m.gap||0)):unknown?null:Math.max(0,g.effectiveTarget-(model.progressDollars[i]?.[Math.max(0,deadline)]||0));
    return {name:g.name,index:i,group:g.group,target:g.effectiveTarget,saved:Math.max(0,g.initialSaved),gap,unknown,completion:g.completedAt===null?null:model.fullLabels[g.completedAt]||null};
  });
  // Retain separate payment-year rows and exact monthly allocations; do not
  // mix the next-cycle target with later renewals, or count recorded spending.
  const timelineRows=model.goalState.flatMap((g,i)=>{
    const years=model.recurringYearRows?.[i];
    const rows=years?.length?years:[{...g,allocation:model.allocationData[i]}];
    return rows.map(row=>{
      const checkpoints=row.insuranceMilestones;
      const deadline=row.deadlineMo;
      const unknown=checkpoints?checkpoints.some(m=>!m.inRange):deadline===null||deadline>=model.MONTHS;
      const gap=checkpoints?Math.max(0,...checkpoints.filter(m=>m.inRange).map(m=>m.gap||0)):goals[i].gap;
      const assigned=Math.max(0,Number(row.manualAssigned)||0);
      return {name:row.name,index:i,group:g.group,target:Math.max(0,row.effectiveTarget||0),
        saved:Math.max(0,(row.initialSaved||0)+(row.advanceAssigned||0)),assigned,
        deadline,deadlines:checkpoints?checkpoints.map(m=>m.deadlineMo):deadline===null?[]:[deadline],
        gap,unknown,completion:row.completedAt===null?null:model.fullLabels[row.completedAt]||null,
        allocations:Array.from({length:model.MONTHS},(_,m)=>Math.max(0,row.allocation?.[m]||0))};
    });
  });
  return {months,goals,timelineRows,cash:Math.max(0,computeDeployableBalance().deployable)};
}
window.previewRoadmapGoalCash=function(delta){
  const result=withGoalCalculationCache(()=>roadmapGoalSpendScenario(-Number(delta)));
  return result?{ok:result.ok,floorGap:result.floorGap,cashGap:result.cashGap,carryGap:result.carryGap,forecast:buildRoadmapForecastView(result.model)}:null;
};
window.roadmapGoalSpendingRoom=function(index=null){return withGoalCalculationCache(()=>roadmapComputeSpendingRoom(index));};
