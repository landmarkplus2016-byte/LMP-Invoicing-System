// =============================================================================
// LMP Invoicing System — TSR Receiving
// Checks VF's feedback on one TSR submission against what we sent and against
// the tracking, then gives the updates to make:
//   1. Sent TSR vs feedback TSR (same rows of PO Break Down): what VF changed
//   2. Each feedback row → its tracking task (old Excel tracking and/or the new
//      tracking system's Excel export), matched by the TSR Sub# tag + Site +
//      Line Item — nothing is ever written into the TSR file
//   3. FAC / TOC → PO Status Received; REJ → PO Status REJ + VF comment (goes
//      back to be resubmitted once fixed); PAC → flagged, handled by hand;
//      any Qty / Line Item / Distance VF changed → the tracking takes VF's value
// Exports: Feedback Report, System Upload File (TSR feedback upload of the
// tracking system — new-system tasks only) and the Receiving Template with
// VF's accepted quantities.
// Shared rules come from tsr-core.js (window.TSRCore). Element IDs use tsrr-*.
// =============================================================================
(function () {
'use strict';
const C = window.TSRCore;
if (!C) { console.error('tsr-core.js must load before tsr-receiving-app.js'); return; }
const { str, escHtml, fmtEGP, fmtQty, round4, isBlank, siteKey, normHeader } = C;

const MARKER = 'LMP-TSR-FEEDBACK v1';       // row 1 of the System Upload File (checked by the tracking system)
const ACCEPTED = new Set(['FAC', 'TOC']);
const QTY_EPS = 0.0001;

// ---------------------------------------------------------------------------
// State
// ---------------------------------------------------------------------------
let _trk = null;          // old tracking (C.readTracking)
let _sent = null;         // TSR as sent (readTsrBook)
let _fb = null;           // TSR with VF feedback (readTsrBook)
let _sys = [];            // new-system exports [{ name, tasks }]
let _result = null;

const el = id => document.getElementById(id);
if (!el('panel-tsrrecv')) return;

// ---------------------------------------------------------------------------
// Readers
// ---------------------------------------------------------------------------
const PB_SHEET = 'PO Break Down- Contractor & Acc';

// Distance band → comparable key ("100km - 400km" → "100km-400km"); '' when blank
function bandKey(v) { return str(v).toLowerCase().replace(/\s+/g, ''); }
const ordinal = n => n + (n % 100 >= 11 && n % 100 <= 13 ? 'th' : ['th', 'st', 'nd', 'rd'][n % 10] || 'th');

// TSR workbook = C.readTsrFile + the cells this tab needs on every PO Break Down row:
// exact item text, Distance (error cell = #N/A), Facing, Certificate #, PRQ, stream,
// total, the feedback blocks ("<n>th Submission FeedBack") and VF's comment columns.
function readTsrBook(wb, fileName) {
  const tsr = C.readTsrFile(wb, fileName);
  const ws = wb.Sheets[C.findSheet(wb, PB_SHEET)];
  const pc = tsr.pbCol;
  const hdrRow = tsr.pbHeaderRow - 1;          // 0-based header row (Site ID / Item Description)
  const grpRow = hdrRow - 1;                    // row above: feedback block titles, comments
  const maxC = Math.min(XLSX.utils.decode_range(ws['!ref']).e.c, 160);
  const head = (r, c) => normHeader(C.cellV(ws, r, c));

  // Feedback blocks: n → { st, val, q }
  const blocks = new Map();
  let cTel = -1, cAcc = -1;
  for (let c = 20; c <= maxC; c++) {
    const h = head(grpRow, c);
    const m = h.match(/^(\d+)\s*(st|nd|rd|th)\s+submission\s+feedback$/);
    if (m) {
      const n = parseInt(m[1], 10);
      const val = head(grpRow, c + 1) === 'latest status' ? c + 2 : c + 1;
      blocks.set(n, { st: c, val, q: val + 1 });
    }
    if (cTel < 0 && h.includes('telecom services') && h.includes('comment')) cTel = c;
    if (cAcc < 0 && h === 'acceptance comments') cAcc = c;
  }
  let cTotal = -1;
  for (let c = 0; c <= 30; c++) if (head(hdrRow, c) === 'total value') { cTotal = c; break; }

  const text = (r, c) => {
    if (c < 0) return '';
    const cell = ws[XLSX.utils.encode_cell({ r, c })];
    if (!cell) return '';
    if (cell.t === 'e') return '#N/A';
    return cell.v instanceof Date ? cell.v : str(cell.v);
  };
  const num = (r, c) => {
    if (c < 0) return null;
    const cell = ws[XLSX.utils.encode_cell({ r, c })];
    if (!cell || cell.t === 'e' || cell.v === '' || cell.v == null) return null;
    const n = Number(cell.v);
    return isNaN(n) ? null : n;
  };

  for (const ex of tsr.existing) {
    const r = ex.excelRow - 1;
    ex.siteRaw = C.cellV(ws, r, pc.site);
    ex.distanceRaw = text(r, pc.distance);
    ex.facingRaw = text(r, pc.facing);
    ex.prq = text(r, pc.prq);
    ex.stream = text(r, pc.stream);
    ex.total = num(r, cTotal);
    ex.comment = [text(r, cTel), text(r, cAcc)].filter(x => x && !isBlank(x)).join(' / ');
    ex.fb = new Map();
    for (const [n, b] of blocks) {
      const st = str(text(r, b.st)).toUpperCase();
      ex.fb.set(n, { status: st, value: num(r, b.val), qty: num(r, b.q) });
    }
  }
  tsr.fbBlocks = blocks;
  tsr.fileName = fileName;
  tsr.hasComments = cTel >= 0 || cAcc >= 0;
  return tsr;
}

// Excel export of the new tracking system (a project tab or a role file):
// ID, Version, Project, Logical Site ID (or Site ID), Status, Quantity / Qty,
// Line Item, Acceptance Status, FAC Date, Certificate #, TSR Sub#, PO Status,
// PO number, VF Invoice #, LMP Comment — found by header name.
function readSystemExport(wb, fileName) {
  const tasks = [];
  let found = false;
  for (const name of wb.SheetNames) {
    const { rows, r0 } = C.sheetRows(wb.Sheets[name]);
    let hdr = -1;
    for (let i = 0; i < Math.min(rows.length, 10) && hdr < 0; i++) {
      const h = (rows[i] || []).map(normHeader);
      if (h.includes('id') && h.includes('line item') && h.some(t => t === 'logical site id' || t === 'site id')) hdr = i;
    }
    if (hdr < 0) continue;
    found = true;
    const h = rows[hdr].map(normHeader);
    const col = {
      id: h.indexOf('id'), version: h.indexOf('version'), project: h.indexOf('project'),
      coord: h.indexOf('coordinator'), jc: h.indexOf('job code'),
      site: C.findCol(h, [t => t === 'logical site id', t => t === 'site id']),
      status: h.indexOf('status'),
      qty: C.findCol(h, [t => t === 'quantity', t => t === 'qty', t => t === 'absolute quantity']),
      item: h.indexOf('line item'),
      accStatus: h.indexOf('acceptance status'), fac: h.indexOf('fac date'),
      cert: C.findCol(h, [t => t.startsWith('certificate')]),
      sub: C.findCol(h, [t => t.includes('tsr') && t.includes('sub')]),
      poStatus: h.indexOf('po status'), poNumber: h.indexOf('po number'),
      invoice: h.indexOf('vf invoice #'), comment: h.indexOf('lmp comment')
    };
    const miss = ['id', 'site', 'item', 'qty', 'sub'].filter(k => col[k] < 0);
    if (miss.length) throw new Error(fileName + ' (' + name + '): column(s) not found: ' + miss.join(', '));
    const get = (row, k) => (col[k] >= 0 ? row[col[k]] : null);
    for (let i = hdr + 1; i < rows.length; i++) {
      const row = rows[i] || [];
      const id = str(get(row, 'id'));
      const site = siteKey(get(row, 'site'));
      const item = str(get(row, 'item'));
      if (!id || !site || !item) continue;
      const q = Number(get(row, 'qty'));
      tasks.push({
        source: 'new', file: fileName, sheet: name, excelRow: i + r0 + 1,
        id, version: get(row, 'version'), project: str(get(row, 'project')), coordinator: str(get(row, 'coord')),
        jc: str(get(row, 'jc')), siteRaw: get(row, 'site'), site, facing: '', facingRaw: '',
        distanceRaw: '', factor: null,
        abs: isNaN(q) ? null : q, item, key: C.itemKey(item), code: C.itemCode(item),
        statusRaw: str(get(row, 'status')), status: C.statusClass(get(row, 'status')),
        accStatus: str(get(row, 'accStatus')), fac: get(row, 'fac'),
        cert: get(row, 'cert'), subRaw: str(get(row, 'sub')), sub: C.subKey(get(row, 'sub')),
        poStatus: str(get(row, 'poStatus')), poNumber: str(get(row, 'poNumber')),
        invoice: str(get(row, 'invoice')), lmpComment: str(get(row, 'comment'))
      });
    }
  }
  if (!found) throw new Error(fileName + ': not an export of the tracking system (needs ID, Logical Site ID and Line Item headers).');
  return tasks;
}

// Submission number written in a TSR Sub# tag: "1326 sub-2" → 2, "1326" → null
function tagSub(sub) {
  const m = str(sub).match(/sub\s*[-#.:]?\s*(\d+)/i);
  return m ? parseInt(m[1], 10) : null;
}

// ---------------------------------------------------------------------------
// Compare
// ---------------------------------------------------------------------------
function allTasks() {
  const old = _trk ? _trk.tasks.map(t => Object.assign(t, { source: 'old' })) : [];
  return old.concat(..._sys.map(s => s.tasks));
}

function submissionsWithFeedback(tsr) {
  const out = new Map();     // n → { rows, withFb }
  for (const ex of tsr.existing) {
    if (!ex.subNo) continue;
    const o = out.get(ex.subNo) || { rows: 0, withFb: 0 };
    o.rows++;
    if (fbOf(ex).status) o.withFb++;
    out.set(ex.subNo, o);
  }
  return out;
}

// Feedback of a row: its own submission's block, else the latest block that has a status
function fbOf(ex) {
  const own = ex.fb.get(ex.subNo);
  if (own && own.status) return Object.assign({ block: ex.subNo }, own);
  let best = null;
  for (const [n, f] of ex.fb) if (f.status && (!best || n > best.block)) best = Object.assign({ block: n }, f);
  return best || { block: null, status: '', value: null, qty: null };
}

const fmtVal = v => (v instanceof Date ? v.toISOString().slice(0, 10) : v == null ? '' : String(v));
const sameNum = (a, b) => a != null && b != null && Math.abs(Number(a) - Number(b)) < QTY_EPS;

function runCompare(subNo, tsrNo) {
  const fb = _fb, sent = _sent;
  const rows = fb.existing.filter(ex => ex.subNo === subNo);
  if (!rows.length) throw new Error('Submission #' + subNo + ' has no rows in the feedback TSR file.');
  const sentByRow = new Map(sent.existing.filter(ex => ex.subNo === subNo).map(ex => [ex.excelRow, ex]));

  // 1. Sent vs feedback (same PO Break Down row)
  const vfChanges = [];        // { ex, field, sent, now }
  const rowMismatch = [];      // rows whose Site differs between the two files
  for (const ex of rows) {
    const s = sentByRow.get(ex.excelRow);
    if (!s) { rowMismatch.push({ ex, why: 'Row not in the sent file as Submission #' + subNo }); continue; }
    if (s.site !== ex.site) { rowMismatch.push({ ex, why: 'Site differs (sent ' + str(s.siteRaw) + ')' }); continue; }
    ex.sent = s;
    const add = (field, a, b) => vfChanges.push({ ex, field, sent: a, now: b });
    if (!sameNum(s.qty, ex.qty)) add('Qty', s.qty, ex.qty);
    if (str(s.itemName) !== str(ex.itemName)) add('Line Item', s.itemName, ex.itemName);
    if (bandKey(s.distanceRaw) !== bandKey(ex.distanceRaw)) add('Distance', s.distanceRaw || '(blank)', ex.distanceRaw || '(blank)');
    if (siteKey(s.facingRaw) !== siteKey(ex.facingRaw)) add('Facing', s.facingRaw, ex.facingRaw);
    if (str(s.cert) !== str(ex.cert)) add('Certificate #', s.cert, ex.cert);
    if (str(s.prq) !== str(ex.prq)) add('CRQ/PRQ #', s.prq, ex.prq);
    if (str(s.stream) !== str(ex.stream)) add('General Stream', s.stream, ex.stream);
  }

  // 2. Feedback rows → tracking tasks
  const tasks = allTasks();
  const isThisTsr = C.tagTest(tsrNo);
  const tagged = tasks.filter(t => isThisTsr(t) && (tagSub(t.sub) === subNo || tagSub(t.sub) == null));
  const m1 = C.matchExisting({ existing: rows }, tagged, tsrNo);
  const used = new Set(m1.pairs.map(p => p.task));
  // Fallback: same Site + item, not tagged with another TSR
  const otherTsr = t => t.sub && !isThisTsr(t) && /\d{3,}/.test(t.sub);
  const loose = tasks.filter(t => !used.has(t) && !otherTsr(t));
  const m2 = C.matchExisting({ existing: m1.unmatched }, loose, tsrNo);
  const pairs = m1.pairs.map(p => ({ ex: p.ex, task: p.task, tagged: true }))
    .concat(m2.pairs.map(p => ({ ex: p.ex, task: p.task, tagged: false })))
    .sort((a, b) => a.ex.excelRow - b.ex.excelRow);
  const pairedTasks = new Set(pairs.map(p => p.task));
  const unmatched = m2.unmatched;
  const taggedNotIn = tagged.filter(t => tagSub(t.sub) === subNo && !pairedTasks.has(t));

  // Same Site + item tagged with this submission in BOTH trackings → never updated
  const bothKey = new Map();
  for (const t of tagged.filter(x => tagSub(x.sub) === subNo)) {
    const k = t.site + '|' + t.key;
    const o = bothKey.get(k) || new Set();
    o.add(t.source); bothKey.set(k, o);
  }

  // 3. Result per row
  const results = [];
  for (const p of pairs) {
    const { ex, task } = p;
    const f = fbOf(ex);
    const st = f.status;
    const r = { ex, task, tagged: p.tagged, status: st, value: f.value, accQty: f.qty, block: f.block,
                comment: ex.comment, updates: [], flags: [] };
    if ((bothKey.get(task.site + '|' + task.key) || new Set()).size > 1) {
      r.flags.push('Tagged with this submission in both the old tracking and the system — not updated, check by hand');
      r.both = true;
    }
    if (task.source === 'new' && task.invoice) { r.flags.push('Already invoiced (VF Invoice # ' + task.invoice + ') — the system will refuse changes'); r.invoiced = true; }
    if (!p.tagged) r.flags.push('Matched by Site + Line Item only — the task is not tagged ' + tsrNo + ' sub-' + subNo + ': check it is the right task' +
      (task.source === 'new' ? ' (left out of the System Upload File)' : ''));
    const up = (field, oldV, newV, note) => r.updates.push({ field, old: oldV, new: newV, note: note || '' });

    if (!st) r.flags.push('No feedback from VF yet');
    else if (ACCEPTED.has(st)) {
      if (str(task.poStatus).toLowerCase() !== 'received') up('PO Status', task.poStatus, 'Received');
    } else if (st === 'REJ') {
      if (str(task.poStatus).toUpperCase() !== 'REJ') up('PO Status', task.poStatus, 'REJ');
      const note = 'VF ' + tsrNo + ' sub-' + subNo + ' REJ' + (ex.comment ? ': ' + ex.comment : '');
      const oldC = task.source === 'new' ? task.lmpComment : '';
      if (!str(oldC).includes(note)) up('LMP Comment', oldC, oldC ? oldC + ' | ' + note : note);
      r.flags.push('Rejected — fix and resubmit' + (ex.comment ? ' (' + ex.comment + ')' : ''));
    } else if (st === 'PAC') {
      r.flags.push('PAC — 70 % accepted now, 30 % later as FAC: handle by hand');
    } else {
      r.flags.push('Status "' + st + '" — handle by hand');
    }

    // VF's values win — on accepted rows only (REJ: VF may zero the quantity; PAC: the tracking holds the 70 % part)
    if (ACCEPTED.has(st)) {
      if (ex.qty != null && !sameNum(task.abs, ex.qty)) up(task.source === 'new' ? 'Quantity' : 'Absolute Quantity', task.abs, ex.qty);
      if (ex.code && ex.code !== task.code && C.ITEM_ALIASES[ex.code] !== task.code && C.ITEM_ALIASES[task.code] !== ex.code) {
        up('Line Item', task.item, ex.itemName);
      }
      const vfBand = C.distanceFactor(ex.distanceRaw) != null ? ex.distanceRaw : '';
      if (vfBand) {
        if (task.source === 'old') {
          if (bandKey(task.distanceRaw) !== bandKey(vfBand)) up('Distance', task.distanceRaw, vfBand);
        } else if (ex.sent && bandKey(ex.sent.distanceRaw) !== bandKey(vfBand)) {
          up('Distance', isBlank(ex.sent.distanceRaw) || ex.sent.distanceRaw === '#N/A' ? '' : ex.sent.distanceRaw, vfBand,
             'site ' + str(ex.siteRaw) + ' — every row of the site');
        }
      }
    }
    results.push(r);
  }

  // Totals (every row of the submission, matched or not)
  const stOf = ex => fbOf(ex).status;
  const count = s => rows.filter(ex => stOf(ex) === s).length;
  const sentTotal = rows.reduce((s, ex) => s + ((ex.sent && ex.sent.total) || 0), 0);
  const sentNA = rows.filter(ex => ex.sent && ex.sent.total == null).length;
  const accTotal = rows.reduce((s, ex) => s + (fbOf(ex).value || 0), 0);
  const stats = {
    rows: rows.length, FAC: count('FAC'), TOC: count('TOC'), PAC: count('PAC'), REJ: count('REJ'),
    noFb: rows.filter(ex => !stOf(ex)).length,
    other: rows.filter(ex => stOf(ex) && !['FAC', 'TOC', 'PAC', 'REJ'].includes(stOf(ex))).length,
    sentTotal, sentNA, accTotal,
    updates: results.reduce((s, r) => s + (r.both ? 0 : r.updates.length), 0),
    unmatchedRej: m2.unmatched.filter(ex => stOf(ex) === 'REJ').length
  };

  return { tsrNo, subNo, rows, results, vfChanges, rowMismatch, unmatched, taggedNotIn, stats,
           poNo: str(el('tsrr-po').value) };
}

// ---------------------------------------------------------------------------
// UI helpers
// ---------------------------------------------------------------------------
function showError(msg) {
  const d = el('tsrr-error');
  d.textContent = msg; d.style.display = 'block';
  d.scrollIntoView({ behavior: 'smooth', block: 'center' });
}
function clearError() { const d = el('tsrr-error'); d.textContent = ''; d.style.display = 'none'; }
function showProgress(id, show) { const e = el(id); if (e) e.style.display = show ? 'block' : 'none'; }
function setStatus(t) { el('tsrr-export-status').textContent = t; }

function checkReady() {
  el('tsrr-btn-run').disabled = !(_fb && _sent && (_trk || _sys.length) && parseInt(el('tsrr-sub').value, 10) > 0 && str(el('tsrr-tsrno').value));
}

async function readBook(file) {
  const data = await file.arrayBuffer();
  return XLSX.read(data, { type: 'array', cellDates: true });
}

function wirePicker(key, onLoad, multi) {
  const btn = el('tsrr-btn-' + key), input = el('tsrr-input-' + key);
  btn.addEventListener('click', () => input.click());
  input.addEventListener('change', async (e) => {
    const files = Array.from(e.target.files || []);
    if (!files.length) return;
    clearError();
    showProgress('tsrr-' + key + '-progress', true);
    await new Promise(r => setTimeout(r, 20));
    try {
      const names = await onLoad(multi ? files : files[0]);
      el('tsrr-' + key + '-filename').textContent = names || files.map(f => f.name).join(', ');
      el('tsrr-card-' + key).classList.add('loaded');
    } catch (err) {
      console.error(err);
      showError('Failed to open ' + files.map(f => f.name).join(', ') + ': ' + err.message);
    } finally {
      showProgress('tsrr-' + key + '-progress', false);
      fillDefaults();
    }
  });
}

wirePicker('track', async f => { _trk = null; _trk = C.readTracking(await readBook(f)); });
wirePicker('sent', async f => { _sent = null; _sent = readTsrBook(await readBook(f), f.name); });
wirePicker('fb', async f => { _fb = null; _fb = readTsrBook(await readBook(f), f.name); });
wirePicker('sys', async files => {
  _sys = [];
  for (const f of files) _sys.push({ name: f.name, tasks: readSystemExport(await readBook(f), f.name) });
  return _sys.map(s => s.name + ' (' + s.tasks.length + ' rows)').join(', ');
}, true);
el('tsrr-btn-sys-clear').addEventListener('click', () => {
  _sys = []; el('tsrr-input-sys').value = '';
  el('tsrr-sys-filename').textContent = 'No file selected';
  el('tsrr-card-sys').classList.remove('loaded');
  checkReady();
});

function fillDefaults() {
  if (_fb) {
    if (!str(el('tsrr-tsrno').value)) el('tsrr-tsrno').value = _fb.tsrNo || '';
    const subs = submissionsWithFeedback(_fb);
    const withFb = [...subs].filter(([, o]) => o.withFb > 0).map(([n]) => n);
    if (!parseInt(el('tsrr-sub').value, 10) && withFb.length) el('tsrr-sub').value = Math.max(...withFb);
    el('tsrr-hint').textContent = 'Feedback file, TSR ' + (_fb.tsrNo || '?') + ': ' +
      [...subs].sort((a, b) => a[0] - b[0]).map(([n, o]) => 'Submission #' + n + ' — ' + o.rows + ' rows, ' +
        (o.withFb === o.rows ? 'all with feedback' : o.withFb + ' with feedback')).join(' · ') +
      (_fb.hasComments ? '' : '  ⚠ VF comment columns not found.');
  }
  if (!str(el('tsrr-po').value)) {
    const tag = str(el('tsrr-tsrno').value).toLowerCase();
    const po = allTasks().find(t => tag && t.sub.startsWith(tag) && /^\d{6,}$/.test(t.poNumber));
    if (po) el('tsrr-po').value = po.poNumber;
  }
  checkReady();
}
['tsrr-sub', 'tsrr-tsrno'].forEach(id => el(id).addEventListener('input', checkReady));

el('tsrr-btn-run').addEventListener('click', async () => {
  clearError();
  el('tsrr-results').style.display = 'none';
  el('tsrr-loading').style.display = 'flex';
  await new Promise(r => setTimeout(r, 30));
  try {
    _result = runCompare(parseInt(el('tsrr-sub').value, 10), str(el('tsrr-tsrno').value));
    renderResults(_result);
    el('tsrr-results').style.display = 'block';
    el('tsrr-results').scrollIntoView({ behavior: 'smooth' });
  } catch (err) {
    console.error(err);
    showError(err.message || 'An unexpected error occurred.');
  } finally {
    el('tsrr-loading').style.display = 'none';
  }
});

el('tsrr-btn-report').addEventListener('click', () => exportReport().catch(e => showError('Export failed: ' + e.message)));
el('tsrr-btn-system').addEventListener('click', () => exportSystem().catch(e => showError('Export failed: ' + e.message)));
el('tsrr-btn-recv').addEventListener('click', () => exportReceiving().catch(e => showError('Export failed: ' + e.message)));

// ---------------------------------------------------------------------------
// Render
// ---------------------------------------------------------------------------
const srcLabel = t => (t.source === 'new' ? 'System' : 'Old tracking');
const taskRef = t => (t.source === 'new' ? t.id : (t.id ? t.id + ' · ' : '') + 'row ' + t.excelRow);

function renderResults(res) {
  const s = res.stats;
  const stat = (label, value, amount, cls) =>
    '<div class="poc-stat-box ' + (cls || '') + '"><span class="poc-stat-label">' + label + '</span>' +
    '<span class="poc-stat-value">' + value + '</span><span class="poc-stat-amount">' + (amount || '') + '</span></div>';
  el('tsrr-col-info').textContent = [
    'TSR ' + res.tsrNo, 'Submission #' + res.subNo, res.rows.length + ' rows',
    _trk ? 'Old tracking ' + _trk.tasks.length + ' rows' : 'no old tracking',
    _sys.length ? 'System ' + _sys.reduce((n, x) => n + x.tasks.length, 0) + ' rows (' + _sys.length + ' file' + (_sys.length > 1 ? 's' : '') + ')' : 'no system export'
  ].join('  ·  ');

  const fromOld = res.results.filter(r => r.task.source === 'old' && r.updates.length && !r.both);
  const fromNew = res.results.filter(r => sysOk(r) && r.updates.length);
  let banners = '<div class="acc-banner acc-banner-ok">VF gave feedback on ' + (s.rows - s.noFb) + ' of ' + s.rows + ' rows: ' +
    s.FAC + ' FAC, ' + s.TOC + ' TOC, ' + s.PAC + ' PAC, ' + s.REJ + ' REJ' + (s.other ? ', ' + s.other + ' other' : '') +
    '. Accepted value ' + fmtEGP(s.accTotal) + ' — sent ' + fmtEGP(s.sentTotal) +
    (s.sentNA ? ' (+ ' + s.sentNA + ' rows that showed #N/A in the sent file)' : '') + '.</div>';
  if (res.unmatched.length) banners += '<div class="acc-banner acc-banner-fail">' + res.unmatched.length +
    ' TSR row' + (res.unmatched.length > 1 ? 's have' : ' has') + ' no task in the tracking (old or system) — see "Not matched"' +
    (s.unmatchedRej ? ', ' + s.unmatchedRej + ' of them REJ' : '') + '.</div>';
  const rejRows = res.rows.filter(ex => fbOf(ex).status === 'REJ');
  if (rejRows.length) banners += '<div class="acc-banner acc-banner-fail">REJ: ' + rejRows.map(ex => escHtml(str(ex.siteRaw) + ' ' + ex.code +
    (ex.comment ? ' (' + ex.comment + ')' : ''))).join(', ') + ' — fix and resubmit in a next submission.</div>';
  if (res.rowMismatch.length) banners += '<div class="acc-banner tso-banner-fix">' + res.rowMismatch.length +
    ' row' + (res.rowMismatch.length > 1 ? 's' : '') + ' could not be paired with the sent file — VF\'s changes for them are not listed.</div>';
  banners += '<div class="acc-banner tso-banner-fix">Updates: ' + fromOld.length + ' old-tracking row' + (fromOld.length === 1 ? '' : 's') +
    ' (update the Excel by hand from the Feedback Report) and ' + fromNew.length + ' system row' + (fromNew.length === 1 ? '' : 's') +
    ' (System Upload File → Radio & TX / FA & PTN › Excel › TSR feedback upload).</div>';

  el('tsrr-summary').innerHTML = '<div class="poc-stats-row acc-stats-row">' +
    stat('FAC / TOC', s.FAC + s.TOC, '', 'acc-stat-pass') +
    stat('REJ', s.REJ, 'back to resubmit', s.REJ ? 'acc-stat-fail' : '') +
    stat('PAC', s.PAC, 'by hand') +
    stat('Changed by VF', res.vfChanges.length, 'fields') +
    stat('Tracking updates', s.updates, 'fields') +
    stat('Not matched', res.unmatched.length, 'TSR rows', res.unmatched.length ? 'acc-stat-fail' : '') +
    '</div>' + banners;

  const section = (title, count, table, open) =>
    '<details class="tso-details"' + (open ? ' open' : '') + '><summary><span class="tso-sum-title">' + title + '</span>' +
    '<span class="tso-sum-count">' + count + '</span></summary><div class="table-wrapper">' + table + '</div></details>';
  const td = (v, cls) => '<td' + (cls ? ' class="' + cls + '"' : '') + '>' + escHtml(fmtVal(v)) + '</td>';

  // Updates per row (all rows with an update or a flag)
  const shown = res.results.filter(r => r.updates.length || r.flags.length);
  const upTable = '<table class="acc-table"><thead><tr><th>TSR Row</th><th>Site ID</th><th>Line Item (VF)</th><th>VF Status</th>' +
    '<th>Tracking</th><th>Task</th><th>Update</th><th>Notes</th></tr></thead><tbody>' +
    shown.map(r => '<tr class="' + (r.status === 'REJ' ? 'acc-row-fail' : r.updates.length ? '' : 'acc-sub') + '">' +
      td(r.ex.excelRow) + td(str(r.ex.siteRaw), 'acc-site') + td(r.ex.itemName, 'acc-item-col') + td(r.status || '—') +
      td(srcLabel(r.task)) + td(taskRef(r.task)) +
      '<td class="acc-notes-col">' + (r.both ? '<span class="acc-sub">not updated</span>' :
        r.updates.map(u => '<div class="acc-note"><strong>' + escHtml(u.field) + '</strong>: ' + escHtml(fmtVal(u.old) || '(blank)') +
          ' → ' + escHtml(fmtVal(u.new)) + (u.note ? ' <span class="acc-sub">(' + escHtml(u.note) + ')</span>' : '') + '</div>').join('')) + '</td>' +
      '<td class="acc-notes-col">' + r.flags.map(f => '<div class="acc-note">' + escHtml(f) + '</div>').join('') + '</td></tr>').join('') +
    '</tbody></table>';
  el('tsrr-updates-wrap').innerHTML = section('Tracking updates and flags', shown.length + ' rows', upTable, true);

  const vfTable = '<table class="acc-table"><thead><tr><th>TSR Row</th><th>Site ID</th><th>Line Item</th><th>Field</th><th>Sent</th><th>VF feedback</th></tr></thead><tbody>' +
    res.vfChanges.map(c => '<tr>' + td(c.ex.excelRow) + td(str(c.ex.siteRaw), 'acc-site') + td(c.ex.itemName, 'acc-item-col') +
      td(c.field) + td(c.sent) + td(c.now) + '</tr>').join('') + '</tbody></table>';
  el('tsrr-vf-wrap').innerHTML = res.vfChanges.length ? section('Changed by VF (sent file vs feedback file)', res.vfChanges.length + ' fields', vfTable, false) : '';

  const unTable = '<table class="acc-table"><thead><tr><th>Where</th><th>Row</th><th>Site ID</th><th>Line Item</th><th>Reason</th></tr></thead><tbody>' +
    res.unmatched.map(ex => '<tr class="acc-row-fail">' + td('TSR') + td(ex.excelRow) + td(str(ex.siteRaw), 'acc-site') + td(ex.itemName, 'acc-item-col') +
      td('No task with this Site + Line Item in the loaded tracking(s) — VF status ' + (fbOf(ex).status || 'none') +
        (fbOf(ex).status === 'REJ' && ex.comment ? ' (' + ex.comment + ')' : '')) + '</tr>').join('') +
    res.taggedNotIn.map(t => '<tr>' + td(srcLabel(t)) + td(taskRef(t)) + td(str(t.siteRaw), 'acc-site') + td(t.item, 'acc-item-col') +
      td('Tagged "' + t.subRaw + '" but not in Submission #' + res.subNo + ' of the TSR') + '</tr>').join('') +
    res.rowMismatch.map(m => '<tr>' + td('TSR') + td(m.ex.excelRow) + td(str(m.ex.siteRaw), 'acc-site') + td(m.ex.itemName, 'acc-item-col') + td(m.why) + '</tr>').join('') +
    '</tbody></table>';
  const nUn = res.unmatched.length + res.taggedNotIn.length + res.rowMismatch.length;
  el('tsrr-unmatched-wrap').innerHTML = nUn ? section('Not matched', nUn + ' rows', unTable, res.unmatched.length > 0) : '';

  el('tsrr-btn-report').disabled = false;
  el('tsrr-btn-system').disabled = !fromNew.length;
  el('tsrr-btn-recv').disabled = !_fb.receiving.length || !res.results.some(r => r.accQty > 0);
  setStatus('');
}

// ---------------------------------------------------------------------------
// Exports
// ---------------------------------------------------------------------------
const THIN = { style: 'thin', color: { argb: 'FFBFBFBF' } };
const BORDER = { top: THIN, left: THIN, bottom: THIN, right: THIN };
const fill = argb => ({ type: 'pattern', pattern: 'solid', fgColor: { argb } });
const XLSX_TYPE = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';
const fileTag = res => 'TSR_' + (res.tsrNo || 'TSR') + '_Sub-' + res.subNo;
const today = () => new Date().toISOString().slice(0, 10);

function headerSheet(wb, name, headers, widths) {
  const ws = wb.addWorksheet(name);
  headers.forEach((h, i) => { ws.getColumn(i + 1).width = widths[i] || 14; });
  const r = ws.addRow(headers);
  r.eachCell(c => { c.fill = fill('FF0070C0'); c.font = { bold: true, color: { argb: 'FFFFFFFF' } }; c.border = BORDER;
                    c.alignment = { horizontal: 'center', vertical: 'middle', wrapText: true }; });
  ws.views = [{ state: 'frozen', ySplit: 1 }];
  ws.autoFilter = { from: { row: 1, column: 1 }, to: { row: 1, column: headers.length } };
  return ws;
}
function addRow(ws, vals, argb) {
  const r = ws.addRow(vals.map(C.excelDate));
  r.eachCell({ includeEmpty: true }, c => {
    c.border = BORDER;
    if (c.value instanceof Date) c.numFmt = 'dd-mmm-yy';
    if (argb) c.fill = fill(argb);
  });
  return r;
}
const val = v => (v instanceof Date ? v : v == null ? '' : v);

async function exportReport() {
  const res = _result; if (!res) return;
  const wb = new ExcelJS.Workbook(); wb.creator = 'LMP Invoicing System';
  const s = res.stats;

  const sum = wb.addWorksheet('Summary');
  sum.getColumn(1).width = 38; sum.getColumn(2).width = 22;
  [['TSR', res.tsrNo], ['Submission', '#' + res.subNo], ['Rows in the submission', s.rows],
   ['FAC', s.FAC], ['TOC', s.TOC], ['PAC (by hand)', s.PAC], ['REJ (resubmit)', s.REJ], ['Other status', s.other],
   ['No feedback yet', s.noFb], ['Sent value (sent file)', round4(s.sentTotal)], ['Rows #N/A in the sent file', s.sentNA],
   ['Accepted value (feedback)', round4(s.accTotal)], ['Fields changed by VF', res.vfChanges.length],
   ['Tracking field updates', s.updates], ['TSR rows not matched', res.unmatched.length],
   ['Sent file', _sent ? _sent.fileName || '' : ''], ['Made', today()]]
    .forEach(([k, v]) => { const r = sum.addRow([k, v]); r.getCell(1).font = { bold: true }; });

  // Changes (every update)
  const H = ['Tracking', 'ID#', 'Tracking Row', 'Project', 'Site ID', 'Line Item (tracking)', 'Field', 'Old value', 'New value', 'Note',
             'VF Status', 'VF Comment', 'TSR Row'];
  const W = [13, 24, 10, 12, 11, 40, 16, 22, 22, 28, 9, 30, 8];
  const upRow = (r, u) => [srcLabel(r.task), val(r.task.id), r.task.source === 'old' ? r.task.excelRow : '', r.task.project || '',
    str(r.task.siteRaw), r.task.item, u.field, val(u.old), val(u.new), u.note, r.status, r.comment, r.ex.excelRow];
  const ch = headerSheet(wb, 'Changes', H, W);
  for (const r of res.results) for (const u of r.updates) addRow(ch, upRow(r, u), r.both ? 'FFF2F2F2' : null);
  const oldWs = headerSheet(wb, 'Old Tracking Updates', H, W);
  for (const r of res.results) if (r.task.source === 'old' && !r.both) for (const u of r.updates) addRow(oldWs, upRow(r, u), 'FFFFF2CC');
  const sysWs = headerSheet(wb, 'System Updates', H, W);
  for (const r of res.results) if (sysOk(r)) for (const u of r.updates) addRow(sysWs, upRow(r, u));

  // REJ / PAC / flags
  const FH = ['Tracking', 'ID#', 'Tracking Row', 'Site ID', 'Line Item', 'VF Status', 'VF Comment', 'Notes', 'TSR Row'];
  const FW = [13, 24, 10, 11, 40, 9, 34, 60, 8];
  const flagRow = r => [srcLabel(r.task), val(r.task.id), r.task.source === 'old' ? r.task.excelRow : '', str(r.task.siteRaw),
    r.task.item, r.status, r.comment, r.flags.join(' · '), r.ex.excelRow];
  const rej = headerSheet(wb, 'REJ', FH, FW);
  res.results.filter(r => r.status === 'REJ').forEach(r => addRow(rej, flagRow(r), 'FFFCE4D6'));
  res.unmatched.filter(ex => fbOf(ex).status === 'REJ').forEach(ex => addRow(rej, ['not matched', '', '', str(ex.siteRaw), ex.itemName,
    'REJ', ex.comment, 'No task in the loaded tracking(s) — fix and resubmit', ex.excelRow], 'FFFCE4D6'));
  const pac = headerSheet(wb, 'PAC', FH, FW);
  res.results.filter(r => r.status === 'PAC').forEach(r => addRow(pac, flagRow(r)));
  const fl = headerSheet(wb, 'Flags', FH, FW);
  res.results.filter(r => r.flags.length && r.status !== 'REJ' && r.status !== 'PAC').forEach(r => addRow(fl, flagRow(r)));

  // Changed by VF
  const vf = headerSheet(wb, 'Changed by VF', ['TSR Row', 'Site ID', 'Line Item (VF)', 'Field', 'Sent', 'VF feedback'], [8, 11, 44, 16, 26, 26]);
  res.vfChanges.forEach(c => addRow(vf, [c.ex.excelRow, str(c.ex.siteRaw), c.ex.itemName, c.field, val(c.sent), val(c.now)]));

  // Not matched
  const un = headerSheet(wb, 'Not Matched', ['Where', 'Row / ID#', 'Site ID', 'Line Item', 'Reason'], [13, 26, 11, 44, 60]);
  res.unmatched.forEach(ex => addRow(un, ['TSR', ex.excelRow, str(ex.siteRaw), ex.itemName, 'No task with this Site + Line Item in the loaded tracking(s)'], 'FFFCE4D6'));
  res.taggedNotIn.forEach(t => addRow(un, [srcLabel(t), taskRef(t), str(t.siteRaw), t.item, 'Tagged "' + t.subRaw + '" but not in Submission #' + res.subNo]));
  res.rowMismatch.forEach(m => addRow(un, ['TSR', m.ex.excelRow, str(m.ex.siteRaw), m.ex.itemName, m.why]));

  // All rows with their feedback
  const all = headerSheet(wb, 'All Rows', ['TSR Row', 'Site ID', 'Line Item (VF)', 'Qty (VF)', 'Distance (VF)', 'VF Status', 'Accepted Value',
    'Accepted Qty', 'VF Comment', 'Tracking', 'ID#', 'Tracking Row', 'PO Status now', 'TSR Sub# now'], [8, 11, 44, 9, 15, 9, 13, 11, 30, 13, 24, 10, 14, 14]);
  const byEx = new Map(res.results.map(r => [r.ex, r]));
  for (const ex of res.rows) {
    const r = byEx.get(ex), f = fbOf(ex);
    addRow(all, [ex.excelRow, str(ex.siteRaw), ex.itemName, ex.qty, ex.distanceRaw, f.status, f.value, f.qty, ex.comment,
      r ? srcLabel(r.task) : 'not matched', r ? val(r.task.id) : '', r && r.task.source === 'old' ? r.task.excelRow : '',
      r ? r.task.poStatus : '', r ? r.task.subRaw : ''], r ? null : 'FFFCE4D6');
  }

  const name = fileTag(res) + '_Feedback_' + today() + '.xlsx';
  C.downloadBlob(new Blob([await wb.xlsx.writeBuffer()], { type: XLSX_TYPE }), name);
  setStatus('✅ Downloaded ' + name);
}

// A system task goes into the System Upload File only when it is matched by its tag, is not in both
// trackings and is not invoiced (the system refuses invoiced rows anyway).
const sysOk = r => r.task.source === 'new' && r.tagged && !r.both && !r.invoiced;

// The file the tracking system's "TSR feedback upload" reads. Row 1 = marker, row 2 = headers.
function systemRows(res) {
  const out = [];
  for (const r of res.results) {
    if (!sysOk(r)) continue;
    for (const u of r.updates) {
      out.push([r.task.id, r.task.project, str(r.task.siteRaw), r.task.item, u.field,
        u.old == null ? '' : u.old, u.new == null ? '' : u.new, res.tsrNo, res.subNo, r.status, r.comment]);
    }
  }
  return out;
}
const SYSTEM_HEADERS = ['ID#', 'Project', 'Site ID', 'Line Item', 'Field', 'Old value', 'New value', 'TSR', 'Submission', 'VF Status', 'VF Comment'];

async function exportSystem() {
  const res = _result; if (!res) return;
  const rows = systemRows(res);
  if (!rows.length) throw new Error('No system task needs an update.');
  const wb = new ExcelJS.Workbook(); wb.creator = 'LMP Invoicing System';
  const ws = wb.addWorksheet('TSR Feedback');
  [24, 12, 11, 40, 14, 24, 24, 8, 11, 9, 34].forEach((w, i) => { ws.getColumn(i + 1).width = w; });
  ws.getCell('A1').value = MARKER;
  ws.getCell('A1').font = { bold: true, color: { argb: 'FF7F7F7F' } };
  ws.getCell('C1').value = 'TSR ' + res.tsrNo + ' Submission #' + res.subNo + ' — upload in the tracking system: Excel › TSR feedback upload. Do not edit.';
  const h = ws.getRow(2);
  SYSTEM_HEADERS.forEach((t, i) => { const c = h.getCell(i + 1); c.value = t; c.font = { bold: true, color: { argb: 'FFFFFFFF' } };
    c.fill = fill('FF0070C0'); c.border = BORDER; });
  rows.forEach(v => { const r = ws.addRow(v); r.eachCell({ includeEmpty: true }, c => { c.border = BORDER; }); });
  ws.views = [{ state: 'frozen', ySplit: 2 }];
  const name = fileTag(res) + '_System_Upload_' + today() + '.xlsx';
  C.downloadBlob(new Blob([await wb.xlsx.writeBuffer()], { type: XLSX_TYPE }), name);
  setStatus('✅ Downloaded ' + name + ' — ' + rows.length + ' field updates. Upload it in the tracking system: Radio & TX or FA & PTN › Excel › TSR feedback upload.');
}

// Receiving Template with VF's accepted quantities (same layout as the Planner's)
async function exportReceiving() {
  const res = _result; if (!res) return;
  const tsr = _fb;
  const qty = new Map();
  for (const r of res.results) {
    if (!(r.accQty > 0) || r.status === 'REJ') continue;
    const code = C.itemCode(r.ex.itemName);
    qty.set(code, (qty.get(code) || 0) + r.accQty);
  }
  for (const ex of res.unmatched) {          // VF accepted it even if the tracking misses it
    const f = fbOf(ex);
    if (f.qty > 0 && f.status !== 'REJ') { const code = C.itemCode(ex.itemName); qty.set(code, (qty.get(code) || 0) + f.qty); }
  }
  const lines = tsr.receiving.filter(x => (qty.get(x.code) || 0) > 0);
  const missing = [...qty.keys()].filter(k => !tsr.receiving.some(x => x.code === k));
  if (missing.length) throw new Error('Not in the TSR Receiving Template sheet: ' + missing.join(', '));

  const wb = new ExcelJS.Workbook(); wb.creator = 'LMP Invoicing System';
  const ws = wb.addWorksheet('Receiving');
  const F = { name: 'Aptos Narrow', size: 11 };
  const H = ['#', 'Vendor Name', 'Vendor ID', 'Description', 'Unit Cost', 'PO#', 'Line Row', 'QTY', 'Total Value', 'PO unit price', 'EVO Mat. No.', 'Stream Name'];
  const W = [5.55, 24.66, 11.33, 35, 10.89, 11, 10.55, 8.78, 11.78, 11.66, 19.33, 44.33];
  W.forEach((w, i) => { ws.getColumn(i + 1).width = w; });
  const hdr = ws.getRow(2);
  H.forEach((t, i) => { const c = hdr.getCell(i + 1); c.value = t; c.font = { ...F, bold: true }; c.fill = fill('FFC0E6F5');
                        if (i === 0) c.alignment = { horizontal: 'center' }; });
  const poNo = str(el('tsrr-po').value);
  const po = /^\d+$/.test(poNo) ? Number(poNo) : poNo;
  lines.forEach((x, i) => {
    const r = ws.getRow(3 + i);
    const vals = [i + 1, x.vendor, Number(x.vendorId) || x.vendorId, x.desc, x.cost, po, 1, round4(qty.get(x.code)), null, 1, x.evo, x.stream];
    vals.forEach((v, j) => { const c = r.getCell(j + 1); c.value = v; c.font = F; });
    r.getCell(9).value = { formula: 'E' + r.number + '*H' + r.number };
    [1, 7, 8, 9, 10].forEach(k => { r.getCell(k).alignment = { horizontal: 'center' }; });
    r.getCell(5).numFmt = '#,##0.00'; r.getCell(9).numFmt = '#,##0.00';
  });
  const tr = ws.getRow(3 + lines.length);
  for (let j = 1; j <= 12; j++) { const c = tr.getCell(j); c.font = { ...F, bold: true }; c.fill = fill('FFC0E6F5'); }
  tr.getCell(2).value = 'Grand Total';
  tr.getCell(9).value = { formula: 'SUM(I3:I' + (2 + lines.length) + ')' };
  tr.getCell(9).numFmt = '#,##0.00'; tr.getCell(9).alignment = { horizontal: 'center' };
  ws.autoFilter = 'A2:L' + (3 + lines.length);

  const name = 'Receiving Template LMP TSR ' + res.tsrNo + ' Sub-' + res.subNo + ' (accepted).xlsx';
  C.downloadBlob(new Blob([await wb.xlsx.writeBuffer()], { type: XLSX_TYPE }), name);
  const total = lines.reduce((s, x) => s + x.cost * qty.get(x.code), 0);
  setStatus('✅ Downloaded ' + name + ' — ' + lines.length + ' items, ' + fmtEGP(total) + ' at VF\'s accepted quantities' +
    (poNo ? '' : ' — PO# is blank, fill it in before sending.'));
}

// Exposed for testing in a headless browser
window.__tsrrDebug = {
  readTsrBook, readSystemExport, runCompare, systemRows, fbOf, tagSub,
  load(o) { if ('trk' in o) _trk = o.trk; if ('sent' in o) _sent = o.sent; if ('fb' in o) _fb = o.fb; if ('sys' in o) _sys = o.sys; },
  get result() { return _result; }
};
})();
