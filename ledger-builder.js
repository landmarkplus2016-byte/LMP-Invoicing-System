/* ============================================================
   LMP Invoicing System — Ledger Builder (window.LedgerBuilder)
   Contractor Invoices › Deductions › "Add new invoices to the ledger".

   Reads the Contractor Inv folder:
     • "Inv. Process ….xlsx"  — one sheet per contractor: every invoice with its
       VF Inv, Portal No and Deduction total. This is the control list.
     • POC / RF-TX            — the invoice files. The deducted expense rows sit
       in a Date | Site ID | Job Code | Cost/Site … table, usually beside the
       invoice table in the same sheet, sometimes in another sheet.

   For every invoice of the control list that has a deduction amount and is not
   in the loaded ledger yet, it takes the table whose total equals that amount.
   The total check is what keeps out older versions of a file and Deduction
   sheets left over from a previous invoice. Anything that does not add up is
   reported and NOT added. The ledger is kept in the Contractor Inv folder itself
   (Khaled, Dec 2026): it is read from there, saved back there and used straight
   away. If it cannot be saved (open in Excel, no permission) it is downloaded.
   Invoices and Inv. Process are only read.
   ============================================================ */
(function () {
'use strict';

const $ = id => document.getElementById(id);
const TOLERANCE = 3;                    // LE — totals in Inv. Process are often rounded
const READ_TIMEOUT_MS = 60000;          // online-only Dropbox files are downloaded on read
const MAX_DEPTH = 8;

const text = v => String(v ?? '').replace(/\s+/g, ' ').trim();
const low  = v => text(v).toLowerCase();
const r2   = n => Math.round(n * 100) / 100;

// ---------------------------------------------------------------------------
// Names and numbers
// ---------------------------------------------------------------------------
const CONTRACTORS = [
  ['El-Khayal',     /khayal/],
  ['Upper Telecom', /upper/],
  ['New Plan',      /new\s*(plan|pkan)/],
  ['Connect',       /connect/],
  ['DAM Tel',       /\bdam\b/],
  ['Ekhteyar',      /[ie]kht/],
];
function contractorOf(v) {
  const s = low(v).replace(/[-_.]/g, ' ');
  const hit = CONTRACTORS.find(([, re]) => re.test(s));
  return hit ? hit[0] : null;
}
const numbersIn = v => (String(v ?? '').match(/\d+/g) || []).map(Number);

// ---------------------------------------------------------------------------
// Control list — Inv. Process
// ---------------------------------------------------------------------------
function readControl(wb) {
  const out = [];
  for (const name of wb.SheetNames) {
    const contractor = contractorOf(name);
    if (!contractor) continue;
    const all = XLSX.utils.sheet_to_json(wb.Sheets[name], { header: 1, defval: null, raw: true });
    const h = all.findIndex(r => r && r.some(c => low(c).startsWith('draft no')) && r.some(c => low(c) === 'deduction'));
    if (h < 0) continue;
    const t = all[h].map(low);
    const col = fn => t.findIndex(fn);
    const c = { draft: col(x => x.startsWith('draft no')), value: col(x => x === 'value'), vf: col(x => x.startsWith('vf inv')),
                portal: col(x => x.startsWith('portal')), age: col(x => x.startsWith('new')), type: col(x => x === 'type'), ded: col(x => x === 'deduction') };
    for (const r of all.slice(h + 1)) {
      if (!r || r[c.draft] == null || r[c.value] == null) continue;
      const get = k => (c[k] >= 0 ? r[c[k]] : null);
      out.push({ contractor, draft: get('draft'), vf: get('vf'), portal: get('portal'), age: text(get('age')), type: text(get('type')), ded: get('ded') });
    }
  }
  return out;
}
const invoiceNo = c => (text(c.portal) ? c.portal : 'Draft ' + text(c.draft));

// ---------------------------------------------------------------------------
// Deduction tables of one invoice workbook
// ---------------------------------------------------------------------------
function readTables(wb) {
  const out = [];
  for (const name of wb.SheetNames) {
    const all = XLSX.utils.sheet_to_json(wb.Sheets[name], { header: 1, defval: null, raw: true });
    all.forEach((head, i) => {
      if (!head) return;
      const t = Array.from(head, low);
      t.forEach((x, j) => {
        if (x !== 'date' || t[j + 1] !== 'site id' || t[j + 2] !== 'job code' || t[j + 3] !== 'cost/site') return;
        const comment = t.indexOf('comment', j + 4);
        const rows = [];
        for (const r of all.slice(i + 1)) {
          if (!r) continue;
          if (low(r[j]) === 'date') break;                       // next table below
          const [date, site, jc, cost, cat, sub, coord] = r.slice(j, j + 7);
          if (!text(site) || !text(jc) || typeof cost !== 'number' || !cost) continue;
          rows.push({ day: window.ConDeductions.daySerial(date), site: text(site), jc: text(jc), cost,
                      cat: text(cat), sub: text(sub), coord: text(coord), comment: comment >= 0 ? text(r[comment]) : '' });
        }
        if (rows.length) out.push({ sheet: name, rows, total: rows.reduce((s, r) => s + r.cost, 0) });
      });
    });
  }
  return out;
}
// Title cells above the invoice table, e.g. "Upper Telecom (364) - VF Inv (42)"
function titleOf(wb) {
  const all = XLSX.utils.sheet_to_json(wb.Sheets[wb.SheetNames[0]], { header: 1, defval: null, raw: true });
  return all.slice(0, 4).flat().filter(v => typeof v === 'string' && contractorOf(v)).join(' ');
}

// How well a file fits an invoice: its number in the file name / title, and the VF invoice in the folder / title
function fitScore(file, c, title) {
  const parts = file.path.split('/');
  const nums = new Set(numbersIn(parts[parts.length - 1]).concat(numbersIn(title)));
  const folders = new Set(parts.slice(0, -1).flatMap(numbersIn).concat(numbersIn(title)));
  const own = [c.portal, c.draft].some(n => numbersIn(n).some(x => nums.has(x)));
  const vf  = numbersIn(c.vf).some(x => folders.has(x));
  return (own ? 2 : 0) + (vf ? 2 : 0);
}

// ---------------------------------------------------------------------------
// Make rows agree with Total Expense, so that the app recognises them later:
// some dates are typed in the wrong year, some amounts are rounded, and the sub
// category is sometimes worded differently. Count-aware; ledger rows go first.
// ---------------------------------------------------------------------------
function alignRows(rows, ledgerRows, expenses) {
  if (!expenses) return 0;
  const used = new Set();
  const key = window.ConDeductions.comboKey;
  const dayMonth = s => { const d = new Date(Date.UTC(1899, 11, 30) + s * 86400000); return d.getUTCMonth() * 100 + d.getUTCDate(); };
  const tests = [
    (r, e) => e.day === r.day && Math.abs(e.cost - r.cost) < 0.006 && low(e.sub) === low(r.sub),
    (r, e) => Math.abs(e.cost - r.cost) < 0.006 && e.day != null && r.day != null && dayMonth(e.day) === dayMonth(r.day),
    (r, e) => e.day === r.day && Math.abs(e.cost - r.cost) < 1,
  ];
  const run = (list, combo, onHit) => {
    const open = new Set(list);
    for (const test of tests) for (const r of open) {
      const e = (expenses.byCombo.get(combo(r)) || []).find(x => !used.has(x) && low(x.cat) === low(r.cat) && test(r, x));
      if (e) { used.add(e); open.delete(r); onHit(r, e, test !== tests[0]); }
    }
  };
  let changed = 0;
  run(ledgerRows, r => r.combo, () => {});
  run(rows, r => key(r.site, r.jc), (r, e, differs) => {
    if (!differs) return;
    r.day = e.day; r.cost = e.cost; r.sub = e.sub; changed++;
  });
  return changed;
}

// ---------------------------------------------------------------------------
// Compare the control list with the ledger and collect the missing invoices
//   files — [{ path, mtime, read: async () => ArrayBuffer }]
// ---------------------------------------------------------------------------
async function collect(files, ledger, expenses, onProgress) {
  onProgress = onProgress || (() => {});
  const procs = files.filter(f => /(^|\/)inv\.? ?process/i.test(f.path) && !/\bold\b/i.test(f.path)).sort((a, b) => b.mtime - a.mtime);
  if (!procs.length) throw new Error('"Inv. Process" workbook not found. Pick the Contractor Inv folder itself, not POC or RF-TX.');
  const control = readControl(XLSX.read(await procs[0].read(), { type: 'array' }));
  if (!control.length) throw new Error('No invoices found in "' + procs[0].path + '".');

  const inLedger = new Set((ledger ? ledger.rows : []).map(l => (contractorOf(l.contractor) || l.contractor) + '|' + low(l.conInv)));
  const report = [], todo = [];
  for (const c of control) {
    const has = n => inLedger.has(c.contractor + '|' + low(n));
    const line = { ...c, invoice: invoiceNo(c), rows: 0, total: null, file: '', note: '' };
    report.push(line);
    if ((text(c.portal) && has(c.portal)) || has('Draft ' + text(c.draft))) line.status = 'in ledger';
    else if (c.ded == null || text(c.ded) === '') { line.status = 'waiting'; line.note = 'No deduction amount in Inv. Process yet'; }
    else if (typeof c.ded !== 'number' || !c.ded) line.status = 'none';
    else if (/retro/i.test(c.type)) { line.status = 'none'; line.note = 'Retro share, not expenses'; }
    else todo.push(line);
  }

  const invoices = files.filter(f => /(^|\/)(POC|RF-TX)\//i.test(f.path) && /\.xls[xmb]$/i.test(f.path));
  const opened = new Map();
  const open = async f => {
    if (!opened.has(f)) {
      try {
        const wb = XLSX.read(await f.read(), { type: 'array', cellDates: true });
        opened.set(f, { title: titleOf(wb), tables: readTables(wb) });
      } catch (e) { opened.set(f, { title: '', tables: [], error: (e && e.message) || String(e) }); }
    }
    return opened.get(f);
  };

  const added = [];
  let n = 0;
  for (const line of todo) {
    onProgress('Reading invoices… ' + (++n) + ' of ' + todo.length + ' (' + line.contractor + ' ' + line.invoice + ')');
    const cands = [], unread = [];
    for (const f of invoices.filter(x => contractorOf(x.path) === line.contractor)) {
      const quick = fitScore(f, line, '');
      if (!quick) continue;
      const o = await open(f);
      if (o.error) { unread.push(f.path + ' (' + o.error + ')'); continue; }
      const score = fitScore(f, line, o.title);
      o.tables.forEach(t => cands.push({ f, t, score, diff: Math.abs(t.total - line.ded) }));
    }
    const fits = cands.filter(x => x.diff < TOLERANCE).sort((a, b) => b.score - a.score || b.f.mtime - a.f.mtime || a.diff - b.diff);
    if (fits.length) {
      const { f, t } = fits[0];
      const rows = t.rows.map(r => ({ ...r, contractor: line.contractor, vf: line.vf, conInv: line.invoice, age: line.age }));
      added.push(...rows);
      Object.assign(line, { status: 'added', rows: rows.length, total: r2(t.total), file: f.path, mine: rows });
    } else {
      line.status = 'check';
      const near = cands.sort((a, b) => b.score - a.score || a.diff - b.diff)[0];
      line.note = unread.length ? 'Could not read ' + unread.join('; ')
        : near ? 'Rows found add up to ' + r2(near.t.total).toLocaleString() + ', not ' + r2(line.ded).toLocaleString()
        : 'No deduction rows found in its invoice file';
      if (near) line.file = near.f.path;
    }
  }
  const aligned = alignRows(added, ledger ? ledger.rows : [], expenses);
  report.forEach(l => { if (l.mine) { l.total = r2(l.mine.reduce((s, r) => s + r.cost, 0)); delete l.mine; } });
  return { report, added, aligned };
}

// ---------------------------------------------------------------------------
// Workbook — the loaded ledger with the new rows appended, or a new one
// ---------------------------------------------------------------------------
async function writeLedger(ledgerBuf, result) {
  const CD = window.ConDeductions;
  const wb = new ExcelJS.Workbook();
  if (ledgerBuf) await wb.xlsx.load(ledgerBuf);
  let ws = wb.worksheets.find(w => low(w.name) === 'deduction');
  if (!ws) {
    ws = wb.addWorksheet('Deduction', { views: [{ state: 'frozen', ySplit: 1 }] });
    ws.addRow(CD.LEDGER_COLS);
    ws.getRow(1).font = { bold: true };
    [12, 11, 12, 12, 12, 16, 20, 24, 15, 10, 12, 9, 20].forEach((w, i) => { ws.getColumn(i + 1).width = w; });
  }
  // columns by header text, so a ledger with moved columns still gets its values in the right place
  let headRow = 1;
  const plain = v => low(v && typeof v === 'object' && !(v instanceof Date) ? (v.richText ? v.richText.map(t => t.text).join('') : v.result) : v);
  const rowText = i => { const t = []; ws.getRow(i).eachCell((c, k) => { t[k] = plain(c.value); }); return t; };
  while (headRow < 40 && !(rowText(headRow).includes('site id') && rowText(headRow).includes('job code'))) headRow++;
  const head = rowText(headRow);
  const at = fn => head.findIndex(x => x && fn(x));
  const cols = {
    day: at(x => x === 'date'), site: at(x => x === 'site id'), jc: at(x => x === 'job code'), cost: at(x => x.startsWith('cost')),
    cat: at(x => x === 'category'), sub: at(x => /^sub.?category$/.test(x)), coord: at(x => x === 'coordinator'), comment: at(x => x === 'comment'),
    contractor: at(x => x === 'contractor'), vf: at(x => x.startsWith('vf inv')), conInv: at(x => x.includes('contractor') && x.includes('inv')),
    age: at(x => x === 'old/new'), concat: at(x => x === 'concat'),
  };
  // append after the last row that has a Site ID (a sheet can carry formatted blank rows)
  let last = headRow;
  for (let i = headRow + 1; i <= ws.rowCount; i++) if (text(ws.getRow(i).getCell(cols.site).value)) last = i;
  const thin = { style: 'thin', color: { argb: 'FFBFBFBF' } };
  for (const r of result.added) {
    const row = ws.getRow(++last);
    const vals = { ...r, day: r.day == null ? null : new Date(Date.UTC(1899, 11, 30) + r.day * 86400000),
                   site: /^[1-9]\d*$/.test(r.site) ? Number(r.site) : r.site, concat: r.site + '-' + r.jc };
    for (const [k, i] of Object.entries(cols)) {
      if (i < 1) continue;
      const cell = row.getCell(i);
      cell.value = vals[k] === '' || vals[k] == null ? null : vals[k];
      cell.border = { top: thin, left: thin, bottom: thin, right: thin };
      if (k === 'day') cell.numFmt = 'dd-mmm-yy';
      if (k === 'cost') cell.numFmt = '#,##0.00';
    }
  }
  if (ws.autoFilter) ws.autoFilter = { from: { row: headRow, column: 1 }, to: { row: last, column: head.length - 1 } };

  const old = wb.getWorksheet('Last Update');
  if (old) wb.removeWorksheet(old.id);
  const up = wb.addWorksheet('Last Update', { views: [{ state: 'frozen', ySplit: 1 }] });
  up.addRow(['Contractor', 'Draft No.', 'Contractor Invoice', 'VF INV', 'Deduction in Inv. Process', 'Added to ledger', 'Rows', 'Result', 'Note', 'File']);
  up.getRow(1).font = { bold: true };
  [15, 9, 12, 10, 16, 14, 8, 22, 60, 80].forEach((w, i) => { up.getColumn(i + 1).width = w; });
  result.report.filter(l => l.status === 'added' || l.status === 'check' || l.status === 'waiting')
    .forEach(l => up.addRow([l.contractor, l.draft, l.invoice, l.vf, l.ded, l.total, l.rows || null, RESULT_TEXT[l.status], l.note, l.file]));
  return wb.xlsx.writeBuffer();
}
const RESULT_TEXT = { added: 'Added', check: 'Not added — check', waiting: 'Not added — no amount yet' };

// The ledger kept in the folder itself (not in a subfolder): the newest one
const LEDGER_FILE = /^invoice-deductions[^/]*\.xls[xm]$/i;
const folderLedger = files => files.filter(f => LEDGER_FILE.test(f.path)).sort((a, b) => b.mtime - a.mtime)[0] || null;

// ---------------------------------------------------------------------------
// Folder → file list
// ---------------------------------------------------------------------------
function withTimeout(p, what) {
  let t;
  return Promise.race([p, new Promise((_, rej) => { t = setTimeout(() => rej(new Error(what + ': no answer, Dropbox may still be downloading it')), READ_TIMEOUT_MS); })])
    .finally(() => clearTimeout(t));
}
const wanted = name => /\.xls[xmb]$/i.test(name) && !name.startsWith('~$') && !/conflicted copy/i.test(name);
const asEntry = (path, file) => ({ path, mtime: file.lastModified, read: () => withTimeout(file.arrayBuffer(), file.name) });

async function walk(dir, prefix, depth, out) {
  for await (const e of dir.values()) {
    if (e.kind === 'directory') { if (depth > 0) await walk(e, prefix + e.name + '/', depth - 1, out); }
    else if (wanted(e.name)) out.push(asEntry(prefix + e.name, await withTimeout(e.getFile(), e.name)));
  }
  return out;
}
async function pickFolder() {
  if (typeof window.showDirectoryPicker === 'function') {
    const dir = await window.showDirectoryPicker({ id: 'lmp-contractor-inv', mode: 'readwrite' });
    setStatus('Looking for invoices in ' + dir.name + '…');
    return { dir, files: await walk(dir, '', MAX_DEPTH, []) };
  }
  return new Promise(res => {                                    // browsers without the folder picker
    const input = $('con-led-folder-input');
    input.value = '';
    input.onchange = () => res({ dir: null, files: [...input.files].filter(f => wanted(f.name))
      .map(f => asEntry(f.webkitRelativePath.split('/').slice(1).join('/'), f)) });
    input.click();
  });
}

// ---------------------------------------------------------------------------
// UI
// ---------------------------------------------------------------------------
const esc = s => String(s ?? '').replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
const money = n => (typeof n === 'number' ? n.toLocaleString(undefined, { minimumFractionDigits: 2, maximumFractionDigits: 2 }) : '');
function setStatus(msg) { const el = $('con-led-status'); if (el) el.textContent = msg; }

function renderReport(result) {
  const box = $('con-led-report');
  const order = { check: 0, added: 1, waiting: 2 };
  const rows = result.report.filter(l => l.status in order).sort((a, b) => order[a.status] - order[b.status]);
  box.innerHTML = !rows.length ? '' :
    '<table><thead><tr><th>Contractor</th><th>Invoice</th><th>VF Inv</th><th>Inv. Process</th><th>Added</th><th>Rows</th><th>Result</th></tr></thead><tbody>' +
    rows.map(l => '<tr class="con-led-' + l.status + '"><td>' + esc(l.contractor) + '</td><td>' + esc(l.invoice) + '</td><td>' + esc(l.vf) +
      '</td><td>' + money(l.ded) + '</td><td>' + money(l.total) + '</td><td>' + (l.rows || '') +
      '</td><td title="' + esc(l.file) + '">' + esc(RESULT_TEXT[l.status] + (l.note ? ': ' + l.note : '')) + '</td></tr>').join('') + '</tbody></table>';
}
function download(buf, name) {
  const a = document.createElement('a');
  a.href = URL.createObjectURL(new Blob([buf], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' }));
  a.download = name;
  document.body.appendChild(a); a.click(); a.remove();
  setTimeout(() => URL.revokeObjectURL(a.href), 10000);
}

// Save into the folder; false when that is not possible, so the caller downloads it
async function saveTo(dir, name, buf) {
  if (!dir) return false;
  try {
    const out = await (await dir.getFileHandle(name, { create: true })).createWritable();
    try { await out.write(buf); await out.close(); }
    catch (e) { await out.abort().catch(() => {}); throw e; }
    return true;
  } catch (e) { console.warn('Ledger not saved in the folder:', e); return false; }
}

async function run() {
  const btn = $('btn-con-led-build');
  btn.disabled = true;
  $('con-led-report').innerHTML = '';
  try {
    setStatus('Pick the Contractor Inv folder…');
    const { dir, files } = await pickFolder();
    const kept = folderLedger(files);
    if (kept) window.ConDeductions.loadLedger(await kept.read(), kept.path);   // the folder's ledger is the one to extend
    const { ledger, ledgerBuf, expenses } = window.ConDeductions.sources();
    const result = await collect(files, ledger, expenses, setStatus);
    renderReport(result);
    const count = s => result.report.filter(l => l.status === s).length;
    const rest = (count('check') ? ' ' + count('check') + ' not added, see the list below.' : '') +
                 (count('waiting') ? ' ' + count('waiting') + ' have no deduction amount in Inv. Process yet.' : '');
    if (!result.added.length) { setStatus('No new deductions to add.' + rest); return; }
    const buf = await writeLedger(ledgerBuf, result);
    const name = (ledger ? ledger.file.replace(/\.xls\w$/i, '') : 'Invoice-Deductions ' + new Date().getFullYear()) + '.xlsx';
    window.ConDeductions.loadLedger(buf, name);
    const saved = await saveTo(dir, name, buf);
    if (!saved) download(buf, name);
    setStatus('✅ Added ' + result.added.length.toLocaleString() + ' rows from ' + count('added') + ' invoices. The new ledger is in use now and was ' +
      (saved ? 'saved in ' + dir.name + ' as ' + name + '.'
             : 'downloaded as ' + name + ' because it could not be saved in the folder (is it open in Excel?). Move it to the Contractor Inv folder.') + (expenses ? '' : ' Dates and amounts were not compared with Total Expense because the expenses file is not loaded.') + rest);
  } catch (e) {
    setStatus(e && e.name === 'AbortError' ? '' : '✖ ' + ((e && e.message) || e));
  } finally {
    btn.disabled = false;
  }
}
const btn = $('btn-con-led-build');
if (btn) btn.addEventListener('click', run);

window.LedgerBuilder = { collect, writeLedger, contractorOf, folderLedger };

})();
