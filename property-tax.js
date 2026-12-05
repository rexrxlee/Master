let ptState, ptBusy = false;
const ptEl = id => document.getElementById(id);

function renderPropertyTax() {
  const record = ptState.years[ptState.activeYear];
  const year = FinPropertyTaxStore.paymentYear(record,FinPropertyTax.today());
  ptEl('ptCycle').textContent = 'Goal date: 31 December ' + year + '. Recording payment opens the following December goal.';
  try { ptEl('ptActual').value = FinPropertyTax.calculate(record).netTax; }
  catch { ptEl('ptActual').value = ''; }
  ptEl('ptAccount').value = '';
  ptEl('ptPay').disabled = year > Number(FinPropertyTax.today().slice(0,4));
  ptEl('ptHistory').replaceChildren(...Object.values(ptState.years).filter(r => r.paid).reverse().map(r => {
    const line = document.createElement('p');
    line.textContent = (r.paymentYear || r.year) + ' · ' + taxMoney(r.finalEstimate) + ' · Paid ' + r.paidDate + (r.account ? ' from ' + r.account : '');
    return line;
  }));
  ptEl('ptForm').hidden = false;
}

async function loadPropertyTax() {
  if (ptBusy) return;
  ptBusy = true;
  ptEl('ptForm').hidden = true;
  try {
    const book = XLSX.read(await downloadExcelFile(true),{type:'array'});
    const sheet = book.Sheets['Budget Setup'];
    if (!sheet) throw Error('Budget Setup is missing.');
    ptState = FinPropertyTaxStore.parse(sheet.AM2?.v);
    if (ptState.pendingGoal) ptState = await FinPropertyTaxStore.recover();
    const accounts = XLSX.utils.sheet_to_json(sheet,{header:1,range:'J2:J30'});
    ptEl('ptAccount').replaceChildren(new Option('Choose account',''), ...accounts.filter(r => r[0]).map(r => new Option(String(r[0]).trim())));
    renderPropertyTax();
    ptEl('ptMessage').textContent = '';
  } catch (e) { ptEl('ptMessage').textContent = e.message; }
  finally { ptBusy = false; }
}

ptEl('ptForm').addEventListener('submit', async event => {
  event.preventDefault();
  if (ptBusy) return;
  const paid = event.submitter === ptEl('ptPay');
  const account = ptEl('ptAccount').value;
  if (paid && !account) {
    ptEl('ptMessage').textContent = 'Choose the account you paid from.';
    ptEl('ptAccount').focus();
    return;
  }
  ptBusy = true;
  const form = ptEl('ptForm');
  const draft = structuredClone(ptState);
  draft.annualDecember = true;
  draft.years[draft.activeYear].actual = ptEl('ptActual').value;
  form.inert = true;
  try {
    ptState = await FinPropertyTaxStore.save(draft,ptState.revision,paid,account);
    renderPropertyTax();
    ptEl('ptMessage').textContent = paid ? 'Payment recorded from ' + account + '.' : 'Annual property tax goal saved.';
  } catch (e) { ptEl('ptMessage').textContent = e.message + ' Reload Property Tax before retrying.'; }
  finally { ptBusy = false; form.inert = false; }
});
