const form = document.getElementById('upload');
const fileInput = document.getElementById('files');
const scan = document.getElementById('scan');
const search = document.getElementById('query');
const tabs = [...document.querySelectorAll('.bar button')];
const tables = document.querySelectorAll('.scroll table');

document.querySelector('.scroll').addEventListener('click', (event) => {
  const button = event.target.closest('button');
  if (!button) return;
  if (button.hasAttribute('aria-controls')) openInvoice(button);
  if (button.dataset.warning) confirmRemoval(button);
});

function openInvoice(button) {
  const dialog = document.getElementById(button.getAttribute('aria-controls'));
  dialog.showModal();
  dialog.scrollTop = dialog.querySelector('.detail-sections').scrollTop = 0;
  const release = mountPreview(dialog.querySelector('.original'));
  dialog.onclose = () => {
    release();
    dialog.removeEventListener('invoice-swipe', navigate);
  };
  function navigate({ detail: direction }) {
    const visible = [...tables[0].querySelectorAll('tr:not([hidden]) button[aria-controls]')];
    const adjacent = visible[visible.indexOf(button) + direction];
    if (!adjacent) return;
    dialog.close();
    openInvoice(adjacent);
  }
  dialog.addEventListener('invoice-swipe', navigate);
}

function confirmRemoval(button) {
  const modal = document.querySelector('#remove');
  modal.querySelector('p').textContent = button.dataset.warning;
  modal.querySelector('form').action = button.dataset.url;
  modal.querySelector('[name=ids]').value = button.dataset.ids || '';
  modal.querySelector('.outcome').hidden = true;
  showPanel(modal, button);
}
trackAction(scan, 'upload');
scan.onclick = () => {
  if (scan.dataset.state === 'ready') form.requestSubmit();
  else fileInput.click();
};
for (const dialog of document.querySelectorAll('#remove,#reset')) {
  const action = dialog.querySelector('form');
  const submit = action.querySelector('[name=confirm]');
  trackAction(submit, 'trash');
  action.onsubmit = (event) => {
    event.preventDefault();
    commitAction(action, submit, 'Deleting...', dialog);
  };
}

function updateSelection() {
  if (form.dataset.busy) return;
  form.querySelector('.outcome').hidden = true;
  form.querySelector('.scan-progress').hidden = true;
  const selected = [...fileInput.files];
  const count = selected.length;
  const extensions = fileInput.accept.split(",");
  const valid =
    count > 0 &&
    count <= 25 &&
    selected.every((f) => f.size <= 10 * 1024 ** 2 && extensions.some(ext => f.name.toLowerCase().endsWith(ext)));
  const status = document.getElementById('status');
  if (typeof browserOCR !== 'undefined') browserOCR.warmup(valid ? selected : []);
  if (!valid) status.textContent = 'Choose up to 25 files under 10 MB each';
  else status.textContent = count === 1 ? selected[0].name : count + ' files selected';
  buttonState(
    scan,
    valid ? 'ready' : 'idle',
    valid ? 'Scan invoices' : 'Choose files',
    durationFor('select', 185),
  );
  document.getElementById('clear').hidden = !count;
}
document.getElementById('clear').onclick = () => {
  if (typeof browserOCR !== 'undefined') browserOCR.warmup([]);
  fileInput.value = '';
  form.querySelector('.outcome').hidden = true;
  form.querySelector('.scan-progress').hidden = true;
  buttonState(scan, 'idle', 'Choose files', durationFor('select', 185));
  document.getElementById('clear').hidden = true;
  document.getElementById('status').textContent = 'Drop your invoices here';
};
fileInput.onchange = updateSelection;
const camera = document.getElementById('camera');
const takePhoto = document.getElementById('take-photo');
takePhoto.onclick = () => camera.click();
camera.onchange = () => {
  if (!camera.files.length || form.dataset.busy) return;
  const batch = new DataTransfer();
  for (const file of [...fileInput.files, ...camera.files]) batch.items.add(file);
  fileInput.files = batch.files;
  camera.value = '';
  updateSelection();
  form.scrollIntoView({ block: 'center' });
};
form.ondragover = (e) => {
  e.preventDefault();
  form.classList.add('over');
};
form.ondragleave = () => form.classList.remove('over');
form.ondrop = (e) => {
  e.preventDefault();
  if (form.dataset.busy) return;
  form.classList.remove('over');
  fileInput.files = e.dataTransfer.files;
  updateSelection();
};
const progressBox = form.querySelector('.scan-progress');
const meter = progressBox.querySelector('progress');
const counter = progressBox.querySelector('span');

function localProgress(label, stage, fraction) {
  scan.querySelector('.action-label').textContent = 'Scanning…';
  form.querySelector('.outcome').textContent = label;
  counter.textContent = stage;
  if (Number.isFinite(fraction)) {
    meter.max = 1;
    meter.value = fraction;
    counter.textContent += ' · ' + Math.round(fraction * 100) + '%';
  } else meter.removeAttribute('value');
}

async function prepareUpload(data, status, pending) {
  const started = performance.now();
  if (typeof browserOCR !== 'undefined') await browserOCR.prepare(data, localProgress, pending);
  if (data.has('browser_ocr')) {
    console.info('Folio · browser preparation (ms)', Math.round(performance.now() - started));
  }
  uploadStarted = performance.now();
  status.textContent = 'Uploading…';
  counter.textContent = 'Waiting for the server';
  meter.max = data.getAll('files').length;
  meter.value = 0;
}

let uploadStarted;
async function readScan(response, status, data) {
  const pending = [];
  const first = await scanStream(response, status, pending);
  if (!pending.length) return first;

  // Only resubmit deferred PDFs. The server already committed all other files.
  const files = data.getAll('files');
  const retry = new FormData();
  retry.set('csrfmiddlewaretoken', data.get('csrfmiddlewaretoken'));
  for (const event of pending) retry.append('files', files[event.deferred]);
  await prepareUpload(retry, status, pending);
  const next = await fetch(form.action, {
    method: 'POST', body: retry, headers: {Accept: 'application/x-ndjson'},
  });
  if (!next.ok || !next.headers.get('content-type')?.includes('application/x-ndjson'))
    throw new Error('Scan interrupted. Check file history before retrying.');
  const second = await scanStream(next, status, []);
  const added = first.added + second.added;
  const skipped = first.skipped + second.skipped;
  const error = [first.error, second.error].filter(Boolean).join(' ');
  return {
    title: added || skipped ? (error ? 'Review needed' : 'Scan complete') : '',
    message: 'Invoices added: ' + added + '. Duplicates skipped: ' + skipped + '.',
    error,
  };
}

async function scanStream(response, status, pending) {
  scan.querySelector('.action-label').textContent = 'Scanning…';
  const reader = response.body.getReader();
  const decoder = new TextDecoder();
  let buffer = '';
  let name = '';
  let finished = 0;
  while (true) {
    const chunk = await reader.read();
    if (chunk.done) throw new Error('Scan interrupted. Check file history before retrying.');
    buffer += decoder.decode(chunk.value, { stream: true });
    const lines = buffer.split('\n');
    buffer = lines.pop();
    for (const line of lines) {
      const event = JSON.parse(line);
      if (event.result) {
        const server = event.result.processingMs;
        if (Number.isFinite(server)) {
          console.info('Folio · scan timing (ms)', {
            server,
            transferAndWait: Math.max(0, Math.round(performance.now() - uploadStarted) - server),
          });
        }
        return event.result;
      }
      if (event.ocrPages) {
        pending.push(event);
        continue;
      }
      if (event.name) name = event.name;
      if (event.finished !== undefined) finished = event.finished;
      const fraction = event.count ? event.pages / event.count : 0;
      // The last page can finish before the database transaction commits.
      const completed = finished - pending.length;
      if (fraction < 1) meter.value = completed + fraction;
      counter.textContent = completed + ' of ' + meter.max + ' files processed';
      if (event.count) {
        counter.textContent += ' · ' + event.pages + ' of ' + event.count + ' pages processed';
      }
      if (event.name || event.count) {
        status.textContent = (fraction === 1 ? 'Saving ' : 'Scanning ') + name;
      } else {
        status.textContent = event.failed ? 'Files needing review · ' + event.failed : 'File processed';
      }
    }
  }
}

form.onsubmit = async (event) => {
  event.preventDefault();
  if (scan.dataset.state !== 'ready' || form.dataset.busy) return;
  progressBox.hidden = false;
  meter.max = fileInput.files.length;
  meter.value = 0;
  counter.textContent = 'Waiting for the server';
  takePhoto.disabled = true;
  await commitAction(form, scan, 'Preparing…', form, readScan, prepareUpload);
  takePhoto.disabled = Boolean(form.dataset.busy);
  if (!form.dataset.busy) progressBox.hidden = true;
};
tables.forEach((table) => {
  const headers = table.tHead.rows[0].cells;
  table.querySelectorAll('tbody td:not(:last-child)').forEach((cell) => {
    cell.dataset.label = headers[cell.cellIndex].textContent;
  });
});
tabs.forEach((tab, index) => {
  tab.addEventListener('click', () => selectTab(tab, index));
});

function selectTab(btn, index) {
  tabs.forEach((item) => {
    item.classList.toggle('active', item === btn);
    item.setAttribute('aria-pressed', item === btn);
  });
  tables.forEach((table, i) => {
    table.hidden = index !== i;
  });
  filterRows();
  window.history.replaceState(null, '', '#' + btn.id);
}

function followSection() {
  if (location.hash === '#history' || location.hash === '#invoices') {
    document.getElementById(location.hash.slice(1)).click();
  }
}
window.addEventListener('hashchange', followSection);
// Highlight plain values only. Keep controls and PDF links intact.
const searchableCells = [
  ...document.querySelectorAll('.scroll td[data-label], .invoice-code span'),
].filter((cell) => !cell.children.length);

function highlightMatches(term) {
  const matches = new RegExp(term.replace(/[.*+?^${}()|[\]\\]/g, '\\$&'), 'gi');
  for (const cell of searchableCells) {
    const text = cell.textContent;
    if (cell.querySelector('mark')) cell.textContent = text;
    if (!term || cell.closest('tr').hidden) continue;
    let at = 0;
    const fragment = document.createDocumentFragment();
    for (const match of text.matchAll(matches)) {
      const mark = document.createElement('mark');
      mark.textContent = match[0];
      fragment.append(text.slice(at, match.index), mark);
      at = match.index + match[0].length;
    }
    if (at) cell.replaceChildren(fragment, text.slice(at));
  }
}

const byId = (id) => document.getElementById(id);
const filters = byId('filters');
const invoices = [...tables[0].querySelectorAll('tr[data-id]')];
const selectVisible = byId('select-visible');
for (const row of invoices) {
  const [day, month, year] = row.dataset.date.split('.');
  row.dataset.ordered = [year, month.padStart(2, '0'), day.padStart(2, '0')].join('-');
}
const searchIndex = [...document.querySelectorAll('.scroll tbody tr')].map((row) => {
  const details = byId('details-' + row.dataset.id);
  return { row, text: (row.textContent + (details?.textContent || '')).toLowerCase() };
});

function inRange(row, start, end) {
  const date = row.dataset.ordered;
  return (!start || date >= start) && (!end || date <= end);
}

function filterRows() {
  const query = search.value.trim().toLowerCase();
  const values = filters ? Object.fromEntries(new FormData(filters)) : {};
  const active = Object.values(values).filter(Boolean).length;
  if (filters) {
    byId('tools').hidden = tables[0].hidden;
    byId('filter-toggle').textContent = active ? 'Filters (' + active + ')' : 'Filters';
  }
  for (const { row, text } of searchIndex) {
    row.hidden = !text.includes(query);
    if (!row.dataset.id) continue;
    const { seller, gst, total } = row.dataset;
    row.hidden ||=
      !inRange(row, values.start, values.end) ||
      !seller.toLowerCase().includes(values.seller.trim().toLowerCase()) ||
      !gst.toLowerCase().includes(values.gst.trim().toLowerCase()) ||
      (values.low !== '' && Number(total) < Number(values.low)) ||
      (values.high !== '' && Number(total) > Number(values.high));
    if (row.hidden) row.querySelector('.pick').checked = false;
  }
  highlightMatches(search.value.trim());
  byId('nothing').hidden = !!document.querySelector(
    '.scroll table:not([hidden]) tbody tr:not([hidden])',
  );
  if (filters) refreshSelection();
}

function selectedRows() {
  return invoices.filter((row) => !row.hidden && row.querySelector('.pick').checked);
}

function refreshSelection() {
  const visible = invoices.filter((row) => !row.hidden).length;
  const count = selectedRows().length;
  selectVisible.checked = visible > 0 && count === visible;
  selectVisible.indeterminate = count > 0 && count < visible;
  selectVisible.disabled = !visible;
  byId('selection-count').textContent = visible + ' shown / ' + count + ' selected';
  byId('batch').hidden = !count;
  byId('export-open').disabled = !visible;
  byId('bulk-status').hidden = true;
}

function enableTools() {
  const toggle = byId('filter-toggle');
  toggle.onclick = () => {
    filters.hidden = !filters.hidden;
    toggle.setAttribute('aria-expanded', !filters.hidden);
  };
  filters.oninput = filterRows;
  filters.onsubmit = (e) => e.preventDefault();
  filters.onreset = () => requestAnimationFrame(filterRows);
  tables[0].onchange = refreshSelection;
  selectVisible.onchange = () => {
    for (const row of invoices)
      row.querySelector('.pick').checked = !row.hidden && selectVisible.checked;
    refreshSelection();
  };
  const remove = byId('delete-selected');
  remove.onclick = () => {
    const rows = selectedRows();
    remove.dataset.ids = rows.map((row) => row.dataset.id).join(',');
    remove.dataset.url = '/bulk/';
    remove.dataset.warning =
      'Delete ' +
      rows.length +
      ' selected invoices? Source files are deleted only when no saved invoices remain in them.';
    confirmRemoval(remove);
  };

  const dialog = byId('export-options');
  const start = byId('from-date'),
    end = byId('to-date');
  const columns = [...dialog.querySelectorAll('input[type=checkbox]')];
  const excel = byId('excel-download');
  let scope = [];
  const exportRows = () => scope.filter((row) => inRange(row, start.value, end.value));
  const selectedColumns = () => columns.filter((c) => c.checked).map((c) => c.value);
  function summary() {
    const count = exportRows().length;
    const size = selectedColumns().length;
    byId('export-count').textContent =
      count +
      ' of ' +
      scope.length +
      ' ' +
      (selectedRows().length ? 'selected' : 'visible') +
      ' invoices / ' +
      size +
      ' columns';
    excel.disabled = !size || !count;
  }
  function openExport() {
    scope = selectedRows();
    if (!scope.length) scope = invoices.filter((row) => !row.hidden);
    start.value = filters.elements.start.value;
    end.value = filters.elements.end.value;
    summary();
    byId('excel-status').hidden = true;
    dialog.showModal();
    dialog.scrollTop = 0;
  }
  byId('export-open').onclick = byId('export-selected').onclick = openExport;
  dialog.oninput = summary;
  for (const id of ['all-columns', 'no-columns'])
    byId(id).onclick = () => {
      columns.forEach((c) => (c.checked = id === 'all-columns'));
      summary();
    };
  byId('cancel-export').onclick = () => dialog.close();
  excel.onclick = () => downloadBatch('excel', exportRows(), selectedColumns());
  byId('zip').onclick = () => byId('zip-options').showModal();
  byId('cancel-zip').onclick = () => byId('zip-options').close();
  byId('zip-download').onclick = () => downloadBatch('zip', selectedRows(), []);
  filterRows();
}

async function downloadBatch(action, rows, columns) {
  const data = new FormData();
  data.set('csrfmiddlewaretoken', form.elements.csrfmiddlewaretoken.value);
  data.set('action', action);
  data.set('ids', rows.map((row) => row.dataset.id).join(','));
  columns.forEach((key) => data.append('columns', key));
  const status = byId(action + '-status');
  const dialog = status.closest('dialog');
  const controls = [...dialog.querySelectorAll('button,input')].filter((el) => !el.disabled);
  controls.forEach((el) => (el.disabled = true));
  dialog.oncancel = (e) => e.preventDefault();
  status.hidden = false;
  status.textContent = 'Preparing download...';
  try {
    const response = await fetch('/bulk/', { method: 'POST', body: data });
    if (!response.ok || !response.headers.has('Content-Disposition')) throw new Error();
    const link = document.createElement('a');
    link.href = URL.createObjectURL(await response.blob());
    link.download = action === 'excel' ? 'Invoices.xlsx' : 'Invoices.zip';
    dialog.appendChild(link);
    link.click();
    link.remove();
    setTimeout(() => URL.revokeObjectURL(link.href), 60000);
    dialog.close();
    status.hidden = true;
    byId('bulk-status').hidden = false;
    byId('bulk-status').textContent = link.download + ' download started.';
  } catch {
    status.textContent = 'Download failed. Refresh the dashboard and try again.';
  } finally {
    controls.forEach((el) => (el.disabled = false));
    dialog.oncancel = null;
  }
}
search.oninput = filterRows;
if (filters) enableTools();
followSection();
