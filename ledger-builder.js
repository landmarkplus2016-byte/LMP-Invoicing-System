/* ============================================================
   LMP Invoicing System — Ledger Builder (window.LedgerBuilder)
   Contractor Invoices › Deductions › "Add new invoices to the ledger".

   The source is the invoice file that goes to the contractor (Khaled, Dec 2026).
   Inv. Process belongs to cost control and is not read.
     1. Scan the Contractor Inv folder (POC / RF-TX). An invoice's identity is its
        title, e.g. "El Khayal (Inv 336) (VF 267 - New)"; "Draft 43" = not final.
     2. Its deducted expense rows are the Date | Site ID | Job Code | Cost/Site …
        table beside the invoice, or else the one on another sheet.
     3. Invoices that are not in the ledger yet are listed with a tick box. Final
        invoices are ticked; drafts and anything doubtful are not.
     4. "Save" appends the ticked ones to Invoice-Deductions….xlsx, which is kept
        in the Contractor Inv folder. If it cannot be saved there (open in Excel,
        no permission) it is downloaded.
   Invoice files are only read.
   ============================================================ */
(function () {
'use strict';

const $ = id => document.getElementById(id);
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
// Which invoice is this file?
//   { no: 336 | 'Draft 43' | null, draft: bool, vf, age }
// ---------------------------------------------------------------------------
function identify(path, title) {
  const parts = path.split('/'), file = parts[parts.length - 1].replace(/\.xls\w$/i, '');
  const VF = /vf[^a-z0-9]*(?:inv[^a-z0-9]*)?(\d+)/i;
  const number = v => {
    const s = v.replace(new RegExp(VF.source, 'ig'), ' ');
    const draft = s.match(/draft[^0-9]{0,6}(\d+)/i), inv = s.match(/n[vr][^0-9]{0,6}(\d+)/i), bare = s.match(/\(\s*(\d+)\s*\)/);
    return inv ? { no: Number(inv[1]), draft: false } : draft ? { no: 'Draft ' + Number(draft[1]), draft: true }
         : bare ? { no: Number(bare[1]), draft: false } : null;
  };
  // The title decides; without a number there, the file name only makes it a draft
  const named = number(title) || (n => n && { ...n, draft: true })(number(file)) || { no: null, draft: true };
  const inTitle = title.match(VF);
  const folder = parts.slice(0, -1).filter(p => /vf|inv/i.test(p)).flatMap(numbersIn);
  const vf = folder.length === 1 ? folder[0] : inTitle ? Number(inTitle[1]) : folder[0] ?? null;
  const age = (title + ' ' + file).match(/\b(old|new)\b(?!\s*plan)/i);
  return { ...named, vf, age: age ? age[1][0].toUpperCase() + age[1].slice(1).toLowerCase() : '' };
}

// ---------------------------------------------------------------------------
// Deduction tables of one invoice workbook
// ---------------------------------------------------------------------------
function readTables(wb) {
  const out = [];
  wb.SheetNames.forEach((name, sheetNo) => {
    if (/already/i.test(name)) return;            // the app's own list of rows it skipped
    const all = XLSX.utils.sheet_to_json(wb.Sheets[name], { header: 1, defval: null, raw: true });
    const cancelled = all.flat().find(v => typeof v === 'string' && /cancel/i.test(v)) || '';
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
        out.push({ sheet: name, beside: sheetNo === 0, cancelled: text(cancelled), rows, total: rows.reduce((s, r) => s + r.cost, 0) });
      });
    });
  });
  return out;
}
// The table beside the invoice wins, even when it is empty (= no deductions): a
// second sheet is then usually left over from the file this one was copied from.
function pickTable(tables) {
  const beside = tables.filter(t => t.beside);
  if (beside.length) return beside.find(t => t.rows.length) || null;
  const filled = tables.filter(t => t.rows.length);
  return filled.find(t => /deduc/i.test(t.sheet)) || filled[0] || null;
}
// Title above the invoice table, e.g. "Upper Telecom (364) - VF Inv (42)"
function titleOf(wb) {
  const all = XLSX.utils.sheet_to_json(wb.Sheets[wb.SheetNames[0]], { header: 1, defval: null, raw: true });
  const top = all.slice(0, 4).flat().filter(v => typeof v === 'string');
  return text(top.filter(v => /\d/.test(v) && (contractorOf(v) || /inv|draft/i.test(v)))[0] || '');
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
    r.comment = r.comment || text(e.comment);      // the exported Deduction sheet has no Comment column
    if (!differs) return;
    r.day = e.day; r.cost = e.cost; r.sub = e.sub; changed++;
  });
  return changed;
}

// ---------------------------------------------------------------------------
// Find the invoices that are not in the ledger yet
//   files — [{ path, mtime, read: async () => ArrayBuffer }]
//   → { found: [invoice with rows, tick, notes], empty: [no deduction rows], changed: [in the ledger with another total], unread }
// ---------------------------------------------------------------------------
async function scan(files, ledger, expenses, onProgress) {
  onProgress = onProgress || (() => {});
  const books = files.filter(f => /(^|\/)(POC|RF-TX)\//i.test(f.path) && !/(^|\/)retro\//i.test(f.path) && contractorOf(f.path));
  if (!books.length) throw new Error('No contractor invoices found. Pick the Contractor Inv folder itself, not POC or RF-TX.');

  const all = [], unread = [];
  let done = 0;
  const openOne = async f => {
    try {
      const wb = XLSX.read(await f.read(), { type: 'array', cellDates: true });
      all.push({ path: f.path, dir: f.path.replace(/[^/]*$/, ''), name: f.path.split('/').pop(), mtime: f.mtime,
                 contractor: contractorOf(f.path), ...identify(f.path, titleOf(wb)), table: pickTable(readTables(wb)) });
    } catch (e) { unread.push(f.path + ' (' + ((e && e.message) || e) + ')'); }
    onProgress('Reading invoices… ' + (++done) + ' of ' + books.length);
  };
  const queue = books.slice();
  await Promise.all(Array.from({ length: 6 }, async () => { while (queue.length) await openOne(queue.shift()); }));

  // newest version of each invoice; a draft gives way to the final file made from it
  all.sort((a, b) => b.mtime - a.mtime || (a.path < b.path ? -1 : 1));
  const seen = new Set();
  const latest = all.filter(i => {
    if (i.no == null) return true;
    const k = i.contractor + '|' + i.no;
    return !seen.has(k) && seen.add(k);
  }).filter(i => !(i.draft && all.some(o => !o.draft && o.dir === i.dir && o.contractor === i.contractor &&
                                            numbersIn(o.name).some(n => numbersIn(i.name).includes(n)))));

  // some early invoices were still titled "Draft (258)" with their real number
  const inLedger = new Set((ledger ? ledger.rows : []).map(l => (contractorOf(l.contractor) || l.contractor) + '|' + low(l.conInv)));
  const known = i => i.no != null && (inLedger.has(i.contractor + '|' + low(i.no)) ||
    (i.draft && numbersIn(i.no)[0] >= 200 && inLedger.has(i.contractor + '|' + numbersIn(i.no)[0])));
  const fresh = latest.filter(i => !known(i));

  // rows deducted before: more times than the expense exists (or at all, without the expenses file)
  const CD = window.ConDeductions;
  const print = (combo, r) => [r.day, combo, r2(r.cost).toFixed(2), low(r.cat)].join('|');
  const tally = list => list.reduce((m, k) => m.set(k, (m.get(k) || 0) + 1), new Map());
  const before = tally((ledger ? ledger.rows : []).map(l => print(l.combo, l)));
  const exist  = tally((expenses ? expenses.rows : []).map(e => print(e.combo, e)));

  // invoices already in the ledger whose file was changed afterwards: only reported
  const changed = [];
  for (const i of latest) {
    if (i.draft || !i.table || i.table.cancelled || !known(i)) continue;
    const was = r2(ledger.rows.filter(l => (contractorOf(l.contractor) || l.contractor) === i.contractor && low(l.conInv) === low(i.no)).reduce((s, l) => s + l.cost, 0));
    if (Math.abs(was - i.table.total) > 3) changed.push({ contractor: i.contractor, no: i.no, path: i.path, was, now: r2(i.table.total) });
  }

  const found = [], empty = [];
  for (const i of fresh) {
    if (!i.table) { empty.push(i); continue; }
    const rows = i.table.rows.map(r => ({ ...r, contractor: i.contractor, vf: i.vf, conInv: i.no, age: i.age }));
    alignRows(rows, ledger ? ledger.rows : [], expenses);
    const mine = new Map();
    const again = rows.filter(r => {
      const k = print(CD.comboKey(r.site, r.jc), r);
      mine.set(k, (mine.get(k) || 0) + 1);
      return before.has(k) && before.get(k) + mine.get(k) > (exist.get(k) || 0);
    });
    if (i.no == null && again.length * 2 > rows.length) continue;   // side files of invoices added earlier
    const notes = [];
    if (i.no == null) notes.push('No invoice number in the title');
    else if (i.draft) notes.push('Still a draft: the title has no invoice number (Inv …)');
    if (i.table.cancelled) notes.push('The sheet says: ' + i.table.cancelled);
    if (again.length) notes.push(again.length + ' of ' + rows.length + ' rows are already in the ledger (' + r2(again.reduce((s, r) => s + r.cost, 0)).toLocaleString() + ')');
    const oddSheet = !i.table.beside && !/deduc/i.test(i.table.sheet);
    if (!i.table.beside) notes.push('Rows taken from sheet "' + i.table.sheet.trim() + '"');
    found.push({ ...i, rows, total: r2(rows.reduce((s, r) => s + r.cost, 0)), notes,
                 canAdd: i.no != null, tick: !i.draft && !i.table.cancelled && !oddSheet && again.length < rows.length });
  }
  return { found, empty, changed, unread };
}

// ---------------------------------------------------------------------------
// Workbook — the loaded ledger with the new rows appended, or a new one
// ---------------------------------------------------------------------------
async function writeLedger(ledgerBuf, invoices) {
  const added = invoices.flatMap(i => i.rows);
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
  for (const r of added) {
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
  up.addRow(['Contractor', 'Contractor Invoice', 'VF INV', 'Old/New', 'Rows', 'Total', 'Note', 'File']);
  up.getRow(1).font = { bold: true };
  [15, 12, 10, 9, 8, 14, 60, 80].forEach((w, i) => { up.getColumn(i + 1).width = w; });
  invoices.forEach(i => up.addRow([i.contractor, i.no, i.vf, i.age, i.rows.length, i.total, i.notes.join(' · '), i.path]));
  return wb.xlsx.writeBuffer();
}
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

let _scan = null;                       // { dir, kept, ledgerBuf, ledger, expenses, found }

function renderFound(result) {
  const box = $('con-led-report');
  const list = result.found.map((i, k) =>
    '<tr' + (i.tick ? '' : ' class="con-led-check"') + '><td><input type="checkbox" data-k="' + k + '"' + (i.tick ? ' checked' : '') + (i.canAdd ? '' : ' disabled') +
    ' aria-label="Add ' + esc(i.contractor + ' ' + (i.no ?? '')) + '"></td><td>' + esc(i.contractor) + '</td><td>' + esc(i.no ?? '—') + '</td><td>' + esc(i.vf) +
    '</td><td class="num">' + i.rows.length + '</td><td class="num">' + money(i.total) + '</td><td title="' + esc(i.path) + '">' + esc(i.name) +
    (i.notes.length ? '<div class="con-ded-note">' + esc(i.notes.join(' · ')) + '</div>' : '') + '</td></tr>').join('');
  box.innerHTML =
    (list ? '<table><thead><tr><th></th><th>Contractor</th><th>Invoice</th><th>VF Inv</th><th>Rows</th><th>Deductions</th><th>File</th></tr></thead><tbody>' + list + '</tbody></table>' +
            '<button id="btn-con-led-save" class="btn-primary"></button>' : '') +
    (result.changed.length ? '<p class="con-ded-note">Already in the ledger, but the invoice file now has another total (not changed in the ledger): ' +
      esc(result.changed.map(c => c.contractor + ' ' + c.no + ' ledger ' + money(c.was) + ', file ' + money(c.now)).join('; ')) + '</p>' : '') +
    (result.unread.length ? '<p class="con-ded-note">Could not be read: ' + esc(result.unread.join('; ')) + '</p>' : '') +
    (result.empty.length ? '<details class="con-ded-note"><summary>' + result.empty.length + ' other files have no deduction rows</summary>' +
      result.empty.map(i => esc(i.contractor + ' ' + (i.no ?? '') + ': ' + i.path)).join('<br>') + '</details>' : '');
  if (!list) return;
  const save = $('btn-con-led-save');
  const refresh = () => {
    const t = ticked();
    save.disabled = !t.length;
    save.textContent = 'Save ' + t.length + ' invoice' + (t.length === 1 ? '' : 's') + ' to the ledger (' + money(t.reduce((s, i) => s + i.total, 0)) + ')';
  };
  box.querySelectorAll('input[data-k]').forEach(cb => cb.addEventListener('change', refresh));
  save.addEventListener('click', saveTicked);
  refresh();
}
const ticked = () => [...$('con-led-report').querySelectorAll('input[data-k]:checked')].map(cb => _scan.found[Number(cb.dataset.k)]);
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
  _scan = null;
  $('con-led-report').innerHTML = '';
  try {
    setStatus('Pick the Contractor Inv folder…');
    const { dir, files } = await pickFolder();
    const kept = folderLedger(files);
    if (kept) window.ConDeductions.loadLedger(await kept.read(), kept.path);   // the folder's ledger is the one to extend
    const { ledger, ledgerBuf, expenses } = window.ConDeductions.sources();
    const result = await scan(files, ledger, expenses, setStatus);
    _scan = { dir, kept, ledger, ledgerBuf, expenses, found: result.found };
    renderFound(result);
    setStatus((result.found.length ? result.found.length + ' invoice(s) with deductions are not in the ledger yet. Tick the ones that are final, then save.'
                                   : 'Every invoice with deduction rows is already in the ledger.') +
      (ledger ? '' : ' No ledger was found in the folder, so a new one will be made.') +
      (expenses ? '' : ' Load the Analysis Tool file first if you want dates and amounts compared with Total Expense.'));
  } catch (e) {
    setStatus(e && e.name === 'AbortError' ? '' : '✖ ' + ((e && e.message) || e));
  } finally {
    btn.disabled = false;
  }
}

async function saveTicked() {
  const invoices = ticked();
  const { dir, kept, ledger, ledgerBuf } = _scan;
  $('btn-con-led-save').disabled = true;
  try {
    if (dir && kept) {                            // someone may have edited the ledger since the scan
      const now = await (await dir.getFileHandle(kept.path)).getFile();
      if (now.lastModified !== kept.mtime) throw new Error('The ledger file changed after the scan. Click "Add new invoices to the ledger" again.');
    }
    const buf = await writeLedger(ledgerBuf, invoices);
    const name = (ledger ? ledger.file.replace(/\.xls\w$/i, '') : 'Invoice-Deductions ' + new Date().getFullYear()) + '.xlsx';
    const saved = await saveTo(dir, name, buf);
    if (!saved) download(buf, name);
    window.ConDeductions.loadLedger(buf, name);
    $('con-led-report').innerHTML = '';
    setStatus('✅ Added ' + invoices.reduce((s, i) => s + i.rows.length, 0).toLocaleString() + ' rows from ' + invoices.map(i => i.contractor + ' ' + i.no).join(', ') +
      '. The ledger was ' + (saved ? 'saved in ' + dir.name + ' as ' + name + ' and is in use now.'
        : 'downloaded as ' + name + ' because it could not be saved in the folder (is it open in Excel?). Move it to the Contractor Inv folder.'));
    _scan = null;
  } catch (e) {
    setStatus('✖ ' + ((e && e.message) || e));
    $('btn-con-led-save').disabled = false;
  }
}
const btn = $('btn-con-led-build');
if (btn) btn.addEventListener('click', run);

window.LedgerBuilder = { scan, writeLedger, identify, contractorOf, folderLedger };

})();
