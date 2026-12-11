'use strict';

const dailyFiles = ['wms', 'chp', 'g1p'].map(id => document.getElementById(id));
const compareButton = document.getElementById('compare');
const exportButton = document.getElementById('export');
const resultBody = document.getElementById('results');
const resultStatus = document.getElementById('resultStatus');
let report = null;
let columnFilters = {};
let sortColumn = null;
let sortDirection = 1;
let cardFilter = null;
const headers = ['Item no', 'D365 Code', 'Row Type', 'Location', 'Lot Number', 'WMS-Bal', 'D365-Bal', 'Delta +/-', 'Accuracy', '%'];
const escapeText = value => String(value ?? '').replace(/[&<>"']/g, c => ({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));
const text = value => String(value ?? '').trim();
const key = value => text(value).toUpperCase();
const display = value => value === null || value === '' ? '-' : typeof value === 'number' ? value.toLocaleString('en-US', {maximumFractionDigits: 4}) : value;
const balanceRatio = (d365, wms) => d365 === null || wms === null || wms === 0 ? null : d365 / wms;

function quantity(value, source, row) {
  const raw = text(value).replace(/,/g, '');
  const number = Number(raw);
  if (!raw || !Number.isFinite(number)) throw new Error(`${source}: invalid quantity on row ${row}.`);
  return number;
}
function storage(value) {
  const raw = text(value).replace(/^\[[^\]]+\]\s*/, '').replace(/\s+/g, '').toUpperCase();
  const match = raw.match(/^([A-Z]+)-?0*(\d+)$/);
  return match ? `${match[1]}-${Number(match[2])}` : raw;
}
async function readRows(file) {
  const book = XLSX.read(await file.arrayBuffer(), {type:'array'});
  if (!book.SheetNames.length) throw new Error(`${file.name}: no worksheet found.`);
  return XLSX.utils.sheet_to_json(book.Sheets[book.SheetNames[0]], {header:1, defval:'', blankrows:true, raw:true});
}
function parseWms(rows) {
  const required = ['D365 CODE', 'พื้นที่จัดเก็บ', 'หมายเลขล๊อต', 'จำนวน'];
  const headerIndex = rows.findIndex(row => required.every(name => row.some(cell => key(cell) === name)));
  if (headerIndex < 0) throw new Error('WMS Stock: required D365 Code, storage area, lot and quantity columns were not found.');
  const header = rows[headerIndex].map(key);
  const idx = required.map(name => header.indexOf(name));
  const groups = new Map();
  rows.slice(headerIndex + 1).forEach((row, i) => {
    if (!text(row[idx[3]])) return;
    const code = key(row[idx[0]]), location = storage(row[idx[1]]), lot = text(row[idx[2]]);
    if (!code || !location || !lot) throw new Error(`WMS Stock: missing code, location or lot on row ${headerIndex + i + 2}.`);
    const amount = quantity(row[idx[3]], 'WMS Stock', headerIndex + i + 2);
    if (!groups.has(code)) groups.set(code, {total:0, locations:new Map()});
    const group = groups.get(code), locKey = JSON.stringify([location, lot]);
    group.total += amount;
    const entry = group.locations.get(locKey) || {location, lot, amount:0};
    entry.amount += amount; group.locations.set(locKey, entry);
  });
  if (!groups.size) throw new Error('WMS Stock: no stock rows found.');
  return groups;
}
function parseWip(rows, source) {
  const required = ['ITEM NUMBER', 'PROCESS NAME', 'BALANCE'];
  const headerIndex = rows.findIndex(row => required.every(name => row.some(cell => key(cell) === name)));
  if (headerIndex < 0) throw new Error(`${source}: required Item Number, Process Name and Balance columns were not found.`);
  const header = rows[headerIndex].map(key), idx = required.map(name => header.indexOf(name)), totals = new Map();
  rows.slice(headerIndex + 1).forEach((row, i) => {
    if (key(row[idx[1]]) !== 'RECS') return;
    const code = key(row[idx[0]]);
    if (!code) throw new Error(`${source}: missing Item Number on row ${headerIndex + i + 2}.`);
    totals.set(code, (totals.get(code) || 0) + quantity(row[idx[2]], source, headerIndex + i + 2));
  });
  return totals;
}
function buildReport(wms, chp, g1p) {
  const codes = [...new Set([...wms.keys(), ...chp.keys(), ...g1p.keys()])].sort();
  return codes.map(code => {
    const group = wms.get(code), hasD365 = chp.has(code) || g1p.has(code);
    const balance = hasD365 ? (chp.get(code) || 0) + (g1p.get(code) || 0) : null;
    const wmsBalance = group ? group.total : null;
    const delta = balance === null ? null : balance - (wmsBalance ?? 0);
    return {code, group, balance, wmsBalance, delta};
  }).filter(item => !(item.balance === 0 && (item.wmsBalance === 0 || item.wmsBalance === null)))
    .map((item, index) => ({...item, number:index + 1}));
}
function reportRows(data) {
  const rows = [];
  data.forEach(item => {
    rows.push([item.number,item.code,'Summary','','',item.wmsBalance,item.balance,item.delta,item.wmsBalance === null || item.balance === null ? '' : item.delta === 0 ? 'TRUE' : 'FALSE',balanceRatio(item.balance,item.wmsBalance)]);
    if (item.group) item.group.locations.forEach(loc => rows.push(['','','Location',loc.location,loc.lot,loc.amount,'','','','']));
  });
  const complete = data.every(item => item.wmsBalance !== null && item.balance !== null);
  const wmsTotal = data.reduce((sum,item) => sum + (item.wmsBalance ?? 0),0);
  const d365Total = data.reduce((sum,item) => sum + (item.balance ?? 0),0);
  const compared = data.filter(item => item.delta !== null);
  const totalDelta = compared.length ? compared.reduce((sum,item) => sum + item.delta,0) : null;
  rows.push([complete ? 'Total' : 'Total (calculated deltas)','','','','',wmsTotal,d365Total,totalDelta,complete && totalDelta !== null ? totalDelta === 0 ? 'TRUE' : 'FALSE' : '',balanceRatio(d365Total,wmsTotal)]);
  return rows;
}
function visibleReport() {
  if (!report) return [];
  const active = Object.entries(columnFilters).filter(([, value]) => value);
  const filtered = report.filter(item => {
    if (cardFilter === 'wms' && item.wmsBalance === null) return false;
    if (cardFilter === 'd365' && item.balance === null) return false;
    if (cardFilter === 'delta' && (item.delta === null || item.delta === 0)) return false;
    if (cardFilter === 'true' && (item.wmsBalance === null || item.balance === null || item.delta !== 0)) return false;
    if (cardFilter === 'false' && (item.wmsBalance === null || item.balance === null || item.delta === 0)) return false;
    if (cardFilter === 'missing' && item.wmsBalance !== null && item.balance !== null) return false;
    const rows = reportRows([item]).slice(0, -1);
    return active.every(([column, value]) => rows.some(row => {
      const cell = row[Number(column)];
      const formatted = Number(column) === 9 && typeof cell === 'number' ? `${(cell * 100).toFixed(2)}%` : display(cell);
      return String(formatted).toLowerCase().includes(value.toLowerCase());
    }));
  });
  if (sortColumn === null) return filtered;
  const sortValue = item => {
    const rows = reportRows([item]).slice(0, -1);
    const values = rows.map(row => row[sortColumn]).filter(value => value !== '' && value !== null && value !== undefined);
    if (!values.length) return null;
    return values.sort((a,b) => typeof a === 'number' && typeof b === 'number' ? a-b : String(a).localeCompare(String(b), undefined, {numeric:true}))[0];
  };
  return filtered.sort((a,b) => {
    const first = sortValue(a), second = sortValue(b);
    if (first === null || second === null) return first === second ? 0 : first === null ? 1 : -1;
    return sortDirection * (typeof first === 'number' && typeof second === 'number' ? first-second : String(first).localeCompare(String(second), undefined, {numeric:true}));
  });
}
function updateColumnHeaders() {
  document.querySelectorAll('.table-wrap thead th').forEach((th, index) => {
    const active = !!columnFilters[index] || sortColumn === index;
    const indicator = sortColumn === index ? (sortDirection === 1 ? '\u2191' : '\u2193') : '\u25be';
    th.setAttribute('aria-sort', sortColumn === index ? (sortDirection === 1 ? 'ascending' : 'descending') : 'none');
    th.innerHTML = `<button type="button" class="column-control${active ? ' is-active' : ''}" data-column="${index}" aria-label="Filter and sort ${escapeText(headers[index])}"><span>${escapeText(headers[index])}</span><span class="column-indicator" aria-hidden="true">${indicator}</span></button>`;
  });
}
document.querySelector('.table-wrap thead').addEventListener('click', async event => {
  const button = event.target.closest('.column-control');
  if (!button || !report) return;
  const index = Number(button.dataset.column);
  const result = await Swal.fire({
    title:`Filter ${headers[index]}`,
    input:'text', inputLabel:'Show groups containing', inputValue:columnFilters[index] || '',
    inputPlaceholder:'Enter a value', showCancelButton:true, showCloseButton:true,
    showDenyButton:true, confirmButtonText:'Apply filter', denyButtonText:'Sort A-Z / 0-9',
    cancelButtonText:'Cancel',
    footer:'Sort again to reverse the order. Totals and summary cards include all data.'
  });
  if (result.isConfirmed) columnFilters[index] = String(result.value || '').trim();
  else if (result.isDenied) { sortDirection = sortColumn === index ? -sortDirection : 1; sortColumn = index; }
  else return;
  renderReport();
});
updateColumnHeaders();
document.querySelectorAll('.compare-summary-card').forEach(card => card.addEventListener('click', () => {
  if (!report) return;
  const selected = card.dataset.cardFilter;
  cardFilter = selected === 'all' || cardFilter === selected ? null : selected;
  renderReport();
}));
function renderReport() {
  const allRows = reportRows(report);
  const total = allRows[allRows.length - 1];
  const visible = visibleReport();
  const rows = reportRows(visible).slice(0, -1);
  rows.push(total);
  updateColumnHeaders();
  document.querySelectorAll('.compare-summary-card').forEach(card => {
    card.disabled = false;
    card.setAttribute('aria-pressed', String(card.dataset.cardFilter === (cardFilter || 'all')));
  });
  document.getElementById('summaryCodes').textContent = display(report.length);
  document.getElementById('summaryTrue').textContent = display(report.filter(item => item.wmsBalance !== null && item.balance !== null && item.delta === 0).length);
  document.getElementById('summaryFalse').textContent = display(report.filter(item => item.wmsBalance !== null && item.balance !== null && item.delta !== 0).length);
  document.getElementById('summaryMissing').textContent = display(report.filter(item => item.wmsBalance === null || item.balance === null).length);
  document.getElementById('summaryWms').textContent = display(total[5]);
  document.getElementById('summaryD365').textContent = display(total[6]);
  const deltaCard = document.getElementById('summaryDelta');
  deltaCard.textContent = typeof total[7] === 'number' && total[7] > 0 ? `+${display(total[7])}` : display(total[7]);
  deltaCard.classList.toggle('negative', typeof total[7] === 'number' && total[7] < 0);
  const missing = report.filter(item => item.wmsBalance === null || item.balance === null).length;
  document.getElementById('summaryDeltaNote').textContent = 'Sum of calculated row deltas';
  resultBody.innerHTML = rows.map(row => `<tr${row[2] === 'Summary' || String(row[0]).startsWith('Total') ? ' class="summary"' : ''}>${row.map((value,i) => `<td${i >= 5 && i !== 8 ? ' class="num' + (i === 7 && typeof value === 'number' && value < 0 ? ' negative' : '') + '"' : ''}>${escapeText(value === '' ? '' : i === 9 && typeof value === 'number' ? `${(value * 100).toFixed(2)}%` : i === 7 && typeof value === 'number' && value > 0 ? `+${display(value)}` : display(value))}</td>`).join('')}</tr>`).join('');
  resultStatus.textContent = `${visible.length.toLocaleString()} of ${report.length.toLocaleString()} D365 codes shown${cardFilter ? ` (card filter: ${cardFilter.toUpperCase()})` : ''}${missing ? `; ${missing.toLocaleString()} missing from one source.` : '.'} Total Delta sums calculated rows; missing WMS is treated as zero. Missing D365 is not calculated.`;
}
function clearSummary() {
  columnFilters = {}; sortColumn = null; sortDirection = 1; cardFilter = null; updateColumnHeaders();
  document.querySelectorAll('.compare-summary-card').forEach(card => { card.disabled = true; card.setAttribute('aria-pressed', 'false'); });
  ['summaryCodes','summaryWms','summaryD365','summaryDelta','summaryTrue','summaryFalse','summaryMissing'].forEach(id => { document.getElementById(id).textContent = '-'; });
  document.getElementById('summaryDelta').classList.remove('negative');
  document.getElementById('summaryDeltaNote').textContent = 'Sum of calculated row deltas';
}
dailyFiles.forEach(input => input.addEventListener('change', () => {
  compareButton.disabled = !dailyFiles.every(field => field.files.length);
  report = null; exportButton.disabled = true; clearSummary();
  resultBody.innerHTML = '<tr><td class="empty" colspan="10">File selection changed. Compare files to update the report.</td></tr>';
  resultStatus.textContent = 'Select all three files and compare.';
}));
compareButton.addEventListener('click', async () => {
  if (typeof XLSX === 'undefined') return Swal.fire({icon:'error',title:'Excel library unavailable',text:'Check your connection and reload the page.'});
  compareButton.disabled = true;
  Swal.fire({title:'Comparing files...',allowOutsideClick:false,allowEscapeKey:false,showConfirmButton:false,didOpen:() => Swal.showLoading()});
  try {
    await new Promise(resolve => setTimeout(resolve, 30));
    const [wms, chp, g1p] = await Promise.all(dailyFiles.map(input => readRows(input.files[0])));
    report = buildReport(parseWms(wms), parseWip(chp,'CHP WIP'), parseWip(g1p,'G1P WIP'));
    renderReport(); exportButton.disabled = false;
    await Swal.fire({icon:'success',title:'Comparison ready',text:`Compared ${report.length.toLocaleString()} D365 codes.`,showCloseButton:true});
  } catch (error) { report = null; exportButton.disabled = true; clearSummary(); resultBody.innerHTML = '<tr><td class="empty" colspan="10">No comparison available.</td></tr>'; resultStatus.textContent = 'Comparison failed. Check the selected files and try again.'; await Swal.fire({icon:'error',title:'Could not compare files',text:error.message,showCloseButton:true}); }
  finally { compareButton.disabled = !dailyFiles.every(field => field.files.length); }
});
document.getElementById('clear').addEventListener('click', async () => {
  if (!dailyFiles.some(field => field.files.length)) return;
  const answer = await Swal.fire({icon:'question',title:'Clear this comparison?',text:'Selected files and results will be removed from this page.',showCancelButton:true,showCloseButton:true,confirmButtonText:'Clear'});
  if (!answer.isConfirmed) return;
  dailyFiles.forEach(field => { field.value = ''; }); report = null; compareButton.disabled = true; exportButton.disabled = true; clearSummary();
  resultBody.innerHTML = '<tr><td class="empty" colspan="10">No comparison yet.</td></tr>'; resultStatus.textContent = 'Select all three files to begin.';
});
exportButton.addEventListener('click', async () => {
  if (!report) return;
  const answer = await Swal.fire({icon:'question',title:'Export comparison?',showCancelButton:true,showCloseButton:true,confirmButtonText:'Export Excel'});
  if (!answer.isConfirmed) return;
  try {
    const sheet = XLSX.utils.aoa_to_sheet([headers,...reportRows(report)]);
    sheet['!cols'] = [10,18,13,14,18,16,16,16,14,10].map(wch => ({wch}));
    sheet['!autofilter'] = {ref:XLSX.utils.encode_range({s:{r:0,c:0},e:{r:reportRows(report).length,c:headers.length-1}})};
    for (let col=0; col<headers.length; col++) { const cell = sheet[XLSX.utils.encode_cell({r:0,c:col})]; if (cell) cell.s = {fill:{fgColor:{rgb:'A8490A'}},font:{bold:true,color:{rgb:'FFFFFF'}}}; }
    const rows = reportRows(report);
    rows.forEach((row,i) => { if (row[2] === 'Summary' || String(row[0]).startsWith('Total')) for(let col=0;col<headers.length;col++){const addr=XLSX.utils.encode_cell({r:i+1,c:col}); if(!sheet[addr]) sheet[addr]={t:'s',v:''}; sheet[addr].s={fill:{fgColor:{rgb:'FFF2E7'}},font:{bold:true}};} });
    rows.forEach((row,i) => { if (typeof row[9] === 'number') sheet[XLSX.utils.encode_cell({r:i+1,c:9})].z = '0.00%'; });
    rows.forEach((row,i) => { if (typeof row[7] === 'number') sheet[XLSX.utils.encode_cell({r:i+1,c:7})].z = '+#,##0.####;-#,##0.####;0'; });
    const book = XLSX.utils.book_new(); XLSX.utils.book_append_sheet(book,sheet,'Daily Compare');
    const now = new Date(), pad = n => String(n).padStart(2,'0');
    XLSX.writeFile(book,`SubStore_Daily_Compare_${now.getFullYear()}${pad(now.getMonth()+1)}${pad(now.getDate())}_${pad(now.getHours())}${pad(now.getMinutes())}${pad(now.getSeconds())}.xlsx`);
    await Swal.fire({icon:'success',title:'Export created',showCloseButton:true});
  } catch (error) { await Swal.fire({icon:'error',title:'Export failed',text:error.message,showCloseButton:true}); }
});
