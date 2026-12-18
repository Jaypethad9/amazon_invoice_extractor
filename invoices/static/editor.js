mountPreview(document.querySelector('.original'));
const saved = JSON.parse(document.getElementById('saved-invoice').textContent);
const editor = document.querySelector('.editor form');
const confirmation = document.getElementById('save-confirmation');
const confirmSave = document.getElementById('confirm-save');
trackAction(confirmSave, 'edit');
editor.addEventListener('submit', (event) => {
  confirmation.querySelector('.outcome').hidden = true;
  event.preventDefault();
  document.getElementById('invoice-number').textContent = saved.number;
  reviewChanges();
  showPanel(confirmation, event.submitter);
});
document.getElementById('keep-editing').addEventListener('click', () => confirmation.close());
confirmSave.onclick = () => commitAction(editor, confirmSave, 'Updating…', confirmation);
const toCents = (value) => Math.round(Number(value) * 100);
const money = (cents) =>
  (cents / 100).toLocaleString('en-IN', { style: 'currency', currency: 'INR' });

function amounts() {
  const values = ['net', 'IGST', 'CGST', 'SGST'].map((k) => editor.elements[k].valueAsNumber);
  const [net, ...parts] = values.map(toCents);
  const tax = parts.reduce((a, b) => a + b, 0);
  return { tax, total: net + tax };
}

function reviewChanges() {
  const body = document.getElementById('changes');
  body.replaceChildren();
  function compare(label, before, after) {
    if (before === after) return;
    const row = body.insertRow();
    for (const value of [label, before, after]) row.insertCell().textContent = value || '(empty)';
  }
  for (const field of editor.querySelectorAll('input[name]:not([type=hidden]), textarea')) {
    const key = field.name;
    let before = saved[key] ?? '';
    let after = field.value.trim();
    if (field.type === 'number') {
      before = money(toCents(before));
      after = money(toCents(field.valueAsNumber));
    }
    if (key === 'gst' || key === 'buyer') after = after.toUpperCase();
    if (key === 'date' || key === 'issued') {
      after = after.replace(/^(\d{1,2})\.(\d{1,2})\.(\d{4})$/, (_, d, m, y) =>
        [d.padStart(2, '0'), m.padStart(2, '0'), y].join('.'),
      );
    }
    compare(field.labels[0].textContent.replace(/:$/, ''), before, after);
  }
  const month = Number(editor.elements.date.value.split('.')[1]);
  if (month >= 1 && month <= 12) {
    compare(
      'Month',
      saved.month,
      new Date(2000, month - 1, 1).toLocaleString('en', { month: 'long' }),
    );
  }
  const { tax, total } = amounts();
  compare('Tax amount', money(toCents(saved.tax)), money(tax));
  compare('Total amount', money(toCents(saved.total)), money(total));
  const unchanged = body.rows.length === 0;
  document.getElementById('change-list').hidden = unchanged;
  confirmSave.hidden = unchanged;
  document.getElementById('save-description').textContent = unchanged
    ? 'No changes to save.'
    : 'Review these changes before updating the invoice and future Excel exports.';
}

function updateTotals() {
  const { tax, total } = amounts();
  document.querySelector('output').textContent = Number.isFinite(total)
    ? 'Tax amount ' + money(tax) + ' · Total amount ' + money(total)
    : 'Complete all four amounts to see totals.';
}
editor.addEventListener('input', updateTotals);
updateTotals();
