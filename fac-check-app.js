// =============================================================================
// LMP Invoicing System — FAC Check tab
// Every FAC the acceptance team mails (weekly "Acceptance Progress" thread, ATN
// FAC mails …) is checked against the Task Tracking file, the POC3 Tracking
// sheet and the tracking system's "My columns" files of the Acceptance role.
// Logic lives in fac-core.js (window.FACCore). All element IDs use fac-*.
// =============================================================================
(function () {
'use strict';

const C  = window.FACCore;
const el = id => document.getElementById(id);
if (!C || !el('panel-faccheck')) return;

let _mails   = [];     // File objects (.msg / .eml / .htm)
let _trk     = null;   // readTaskTracking
let _poc     = null;   // readPoc
let _sys     = [];     // readSystemFile results
let _results = null;   // last compare()
let _mailInfo = [];
let _filter  = 'todo';

const MAIL_EXT = /\.(msg|eml|html?)$/i;

// ---------------------------------------------------------------------------
// UI helpers
// ---------------------------------------------------------------------------
const esc = s => String(s == null ? '' : s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
function showError(msg) { const d = el('fac-error'); d.textContent = msg; d.style.display = 'block'; d.scrollIntoView({ behavior: 'smooth', block: 'center' }); }
function clearError() { const d = el('fac-error'); d.textContent = ''; d.style.display = 'none'; }
function progress(id, on) { const e = el(id); if (e) e.style.display = on ? 'block' : 'none'; }
function checkReady() { el('fac-btn-check').disabled = !(_mails.length && (_trk || _poc || _sys.length)); }

// ---------------------------------------------------------------------------
// Mail reading
// ---------------------------------------------------------------------------
let _MsgReader = null;
async function getMsgReader() {
  if (_MsgReader) return _MsgReader;
  const mod = await import('https://esm.sh/@kenjiuno/msgreader');
  let Cls = mod.default ?? mod.MsgReader ?? mod;
  if (typeof Cls !== 'function' && Cls && typeof Cls.default === 'function') Cls = Cls.default;
  _MsgReader = Cls;
  return _MsgReader;
}

function decodeQP(s) {
  return s.replace(/=\r?\n/g, '').replace(/=([0-9A-F]{2})/gi, (m, h) => String.fromCharCode(parseInt(h, 16)));
}
function bytesOf(bin) { const a = new Uint8Array(bin.length); for (let i = 0; i < bin.length; i++) a[i] = bin.charCodeAt(i) & 255; return a; }

// .eml: the text/html part (base64 or quoted-printable), its charset, its Date header
function emlHtml(text) {
  const dateM = text.match(/^Date:\s*(.+)$/mi);
  const parts = text.split(/\r?\n--[^\r\n]+/);
  for (const part of parts) {
    if (!/content-type:\s*text\/html/i.test(part)) continue;
    const cs  = (part.match(/charset=["']?([\w-]+)/i) || [])[1] || 'utf-8';
    const enc = (part.match(/content-transfer-encoding:\s*([\w-]+)/i) || [])[1] || '';
    const body = (part.match(/\r?\n\r?\n([\s\S]*)/) || [])[1] || '';
    let bin = body;
    if (/base64/i.test(enc)) bin = atob(body.replace(/[\r\n\s]/g, ''));
    else if (/quoted/i.test(enc)) bin = decodeQP(body);
    let html;
    try { html = new TextDecoder(cs).decode(bytesOf(bin)); } catch { html = new TextDecoder('utf-8').decode(bytesOf(bin)); }
    return { html, date: dateM ? new Date(dateM[1]) : null };
  }
  return { html: null, date: dateM ? new Date(dateM[1]) : null };
}

// One mail file → { rows, info }
async function readMail(file) {
  let html = null, date = null;
  if (/\.msg$/i.test(file.name)) {
    const Cls = await getMsgReader();
    const d = new Cls(await file.arrayBuffer()).getFileData();
    if (d.error) throw new Error(d.error);
    if (d.bodyHtml) html = d.bodyHtml;
    else if (d.html) html = new TextDecoder('utf-8').decode(d.html);
    else if (d.compressedRtf) html = C.rtfToHtml(C.decompressRtf(d.compressedRtf));
    if (!html && d.body) html = '<pre>' + esc(d.body) + '</pre>';
    date = d.clientSubmitTime || d.messageDeliveryTime || d.creationTime || null;
  } else if (/\.eml$/i.test(file.name)) {
    const r = emlHtml(await file.text()); html = r.html; date = r.date;
  } else {
    html = await file.text();
  }
  const own = C.isoDate(date ? new Date(date) : new Date(file.lastModified));
  const doc = new DOMParser().parseFromString(html || '<html></html>', 'text/html');
  const rows = C.factsFromDocument(doc, own, file.name);
  return { rows, info: { name: file.name, date: own, tables: doc.querySelectorAll('table').length, facRows: rows.filter(r => /^fac$/i.test(r.status)).length } };
}

// ---------------------------------------------------------------------------
// File pickers
// ---------------------------------------------------------------------------
function setMails(files, label) {
  _mails = files.filter(f => MAIL_EXT.test(f.name) && !f.name.startsWith('~$'));
  el('fac-mails-filename').textContent = _mails.length
    ? _mails.length + ' mail' + (_mails.length !== 1 ? 's' : '') + (label ? ' — ' + label : '')
    : 'No .msg / .eml mails found';
  el('fac-card-mails').classList.toggle('loaded', _mails.length > 0);
  checkReady();
}
el('fac-btn-mails').addEventListener('click', () => el('fac-input-mails').click());
el('fac-btn-mails-files').addEventListener('click', () => el('fac-input-mailfiles').click());
el('fac-input-mails').addEventListener('change', e => {
  const files = Array.from(e.target.files);
  setMails(files, files[0] && files[0].webkitRelativePath ? files[0].webkitRelativePath.split('/')[0] : '');
});
el('fac-input-mails').addEventListener('folderdrop', e => {
  const files = e.detail || [];
  setMails(files, files[0] && files[0].webkitRelativePath ? files[0].webkitRelativePath.split('/')[0] : '');
});
el('fac-input-mailfiles').addEventListener('change', e => setMails(Array.from(e.target.files), ''));

function wireWorkbook(btn, input, card, nameId, prog, onLoad) {
  el(btn).addEventListener('click', () => el(input).click());
  el(input).addEventListener('change', async e => {
    const file = e.target.files[0];
    if (!file) return;
    try {
      clearError(); progress(prog, true);
      await new Promise(r => setTimeout(r, 20));
      const wb = XLSX.read(await file.arrayBuffer(), { type: 'array', cellDates: true });
      onLoad(wb, file);
      el(nameId).textContent = file.name;
      el(card).classList.add('loaded');
    } catch (err) {
      showError('Failed to open ' + file.name + ': ' + err.message);
    } finally { progress(prog, false); checkReady(); }
  });
}
wireWorkbook('fac-btn-track', 'fac-input-track', 'fac-card-track', 'fac-track-filename', 'fac-track-progress',
  wb => { _trk = null; _trk = C.readTaskTracking(XLSX, wb); });
wireWorkbook('fac-btn-poc', 'fac-input-poc', 'fac-card-poc', 'fac-poc-filename', 'fac-poc-progress',
  wb => { _poc = null; _poc = C.readPoc(XLSX, wb); });

el('fac-btn-sys').addEventListener('click', () => el('fac-input-sys').click());
el('fac-input-sys').addEventListener('change', async e => {
  const files = Array.from(e.target.files);
  if (!files.length) return;
  clearError(); progress('fac-sys-progress', true);
  const ok = [], bad = [];
  for (const f of files) {
    try { ok.push(C.readSystemFile(XLSX, XLSX.read(await f.arrayBuffer(), { type: 'array', cellDates: true }), f.name)); }
    catch (err) { bad.push(err.message); }
  }
  _sys = ok;
  el('fac-sys-filename').textContent = ok.length ? ok.map(f => f.fileName).join(', ') : 'No file selected';
  el('fac-card-sys').classList.toggle('loaded', ok.length > 0);
  progress('fac-sys-progress', false);
  if (bad.length) showError(bad.join(' | '));
  checkReady();
});

// ---------------------------------------------------------------------------
// Run
// ---------------------------------------------------------------------------
el('fac-btn-check').addEventListener('click', async () => {
  clearError();
  el('fac-results').style.display = 'none';
  el('fac-loading').style.display = 'flex';
  await new Promise(r => setTimeout(r, 30));
  try {
    const from = el('fac-from').value || '';
    let all = []; _mailInfo = [];
    const bad = [];
    for (const f of _mails) {
      el('fac-loading-text').textContent = 'Reading ' + f.name + '…';
      await new Promise(r => setTimeout(r, 0));
      try { const m = await readMail(f); all = all.concat(m.rows); _mailInfo.push(m.info); }
      catch (err) { bad.push(f.name + ': ' + err.message); }
    }
    el('fac-loading-text').textContent = 'Comparing…';
    await new Promise(r => setTimeout(r, 0));
    let facs = C.facList(all);
    if (from) facs = facs.filter(x => !x.mailDate || x.mailDate >= from);
    if (!facs.length) throw new Error('No FAC rows found in the mails' + (from ? ' from ' + from : '') + '. The tables need a Site column and an Acceptance Status column.' + (bad.length ? ' ' + bad.join(' | ') : ''));
    _results = C.compare(facs, _trk, _poc, _sys);
    if (bad.length) showError('Some mails could not be read: ' + bad.join(' | '));
    render();
    el('fac-results').style.display = 'block';
    el('fac-results').scrollIntoView({ behavior: 'smooth' });
  } catch (err) {
    showError(err.message || 'An unexpected error occurred.');
  } finally {
    el('fac-loading').style.display = 'none';
  }
});

// ---------------------------------------------------------------------------
// Results
// ---------------------------------------------------------------------------
const FILTERS = {
  todo:    { label: 'To fix',          test: r => ['notfac', 'partial', 'missing'].includes(r.result) },
  details: { label: 'Details missing', test: r => r.result === 'details' },
  ok:      { label: 'Up to date',      test: r => r.result === 'ok' },
  all:     { label: 'All',             test: () => true }
};

function statBox(label, value, cls) {
  return '<div class="poc-stat-box ' + cls + '"><span class="poc-stat-label">' + label + '</span><span class="poc-stat-value">' + value + '</span></div>';
}

function render() {
  const res = _results;
  const n = k => res.filter(r => r.result === k).length;
  const loaded = [_trk && 'Task Tracking (' + _trk.rows.length + ' rows)', _poc && 'POC3 (' + _poc.rows.length + ' rows)',
    _sys.length && 'System: ' + _sys.map(f => f.fileName + ' (' + f.rows.length + ')').join(', ')].filter(Boolean).join(' · ');
  el('fac-col-info').textContent = _mailInfo.map(m => m.name + ' (' + m.date + ', ' + m.facRows + ' FAC rows)').join(' · ') + '   |   ' + loaded;
  el('fac-summary').innerHTML =
    '<div class="poc-stats-row acc-stats-row">' +
      statBox('FACs mailed', res.length, '') +
      statBox('Not marked FAC', n('notfac'), n('notfac') ? 'acc-stat-fail' : 'acc-stat-pass') +
      statBox('Partly updated', n('partial'), n('partial') ? 'acc-stat-fail' : 'acc-stat-pass') +
      statBox('Not found', n('missing'), n('missing') ? 'acc-stat-fail' : 'acc-stat-pass') +
      statBox('Details missing', n('details'), '') +
      statBox('Up to date', n('ok'), 'acc-stat-pass') +
    '</div>' +
    (_sys.length ? '<p class="card-hint">"Download system upload files" fills Acceptance Status = FAC and FAC Date (the mail date) on the Done rows of the mailed FACs that are not FAC yet. Upload them in the tracking system as Acceptance (Upload my columns).</p>' : '');
  el('fac-filters').innerHTML = Object.entries(FILTERS).map(([k, f]) =>
    '<button type="button" class="acc-chip' + (k === _filter ? ' active' : '') + '" data-f="' + k + '">' + f.label +
    ' (' + res.filter(f.test).length + ')</button>').join('');
  el('fac-btn-sysout').style.display = _sys.length ? '' : 'none';
  renderTable();
}

el('fac-filters').addEventListener('click', e => {
  const b = e.target.closest('[data-f]'); if (!b) return;
  _filter = b.dataset.f; render();
});

function sheetCell(v) {
  if (!v) return '<td class="fac-na">not loaded</td>';
  const cls = { ok: 'acc-badge-match', details: 'acc-badge-acc_only', partial: 'acc-badge-trk_only', notfac: 'acc-badge-mismatch', missing: 'fac-badge-missing' }[v.v];
  const rows = v.rows.length ? '<div class="acc-sub">rows ' + esc(v.rows.slice(0, 8).map(r => r.src === 'sys' ? (r.id || r.row) : r.row).join(', ')) + (v.rows.length > 8 ? '…' : '') + '</div>' : '';
  return '<td><span class="acc-badge ' + cls + '">' + esc(C.RESULT_LABEL[v.v]) + '</span>' + rows +
    (v.text && v.v !== 'ok' && v.text !== 'Not found' ? '<div class="acc-note">' + esc(v.text.replace(/^Not found: /, '')) + '</div>' : '') + '</td>';
}

function renderTable() {
  const rows = _results.filter(FILTERS[_filter].test);
  const wrap = el('fac-table-wrap');
  if (!rows.length) { wrap.innerHTML = '<p class="card-hint">Nothing in this list.</p>'; return; }
  let html = '<table class="acc-table"><thead><tr><th>Result</th><th>Mailed</th><th>Site</th><th>Face</th><th>Action</th>' +
    '<th>Task Tracking</th><th>POC3 Tracking</th><th>System</th></tr></thead><tbody>';
  for (const r of rows.slice(0, 1500)) {
    const ok = r.result === 'ok';
    html += '<tr class="' + (ok ? 'acc-row-pass' : r.result === 'details' ? '' : 'acc-row-fail') + '">' +
      '<td><strong>' + esc(C.RESULT_LABEL[r.result]) + '</strong></td>' +
      '<td>' + esc(r.fac.mailDate) + (r.fac.dates.length > 1 ? '<div class="acc-sub">also ' + esc(r.fac.dates.filter(d => d !== r.fac.mailDate).join(', ')) + '</div>' : '') + '</td>' +
      '<td class="acc-site">' + esc(r.fac.site) + '</td><td>' + esc(r.fac.face) + '</td>' +
      '<td class="acc-item-col">' + esc(r.fac.action) + (r.fac.project ? '<div class="acc-sub">' + esc(r.fac.project) + (r.fac.area ? ' · ' + esc(r.fac.area) : '') + '</div>' : '') + '</td>' +
      sheetCell(r.trk) + sheetCell(r.poc) + sheetCell(r.sys) + '</tr>';
  }
  html += '</tbody></table>';
  if (rows.length > 1500) html += '<p class="card-hint">First 1,500 shown — the Excel report has all of them.</p>';
  wrap.innerHTML = html;
}

// ---------------------------------------------------------------------------
// Downloads
// ---------------------------------------------------------------------------
function download(wb, name) {
  XLSX.writeFile(wb, name, { compression: true });
}
const stamp = () => new Date().toISOString().slice(0, 10);

el('fac-btn-report').addEventListener('click', () => {
  if (!_results) return;
  const sheets = C.reportSheets(_results, _mailInfo, null);
  const wb = XLSX.utils.book_new();
  sheets.forEach(s => {
    const ws = XLSX.utils.aoa_to_sheet(s.aoa);
    ws['!cols'] = s.cols.map(w => ({ wch: w }));
    if (s.name !== 'Summary') ws['!autofilter'] = { ref: XLSX.utils.encode_range({ s: { r: 0, c: 0 }, e: { r: Math.max(0, s.aoa.length - 1), c: s.aoa[0].length - 1 } }) };
    XLSX.utils.book_append_sheet(wb, ws, s.name);
  });
  download(wb, 'FAC_Check_' + stamp() + '.xlsx');
});

el('fac-btn-sysout').addEventListener('click', () => {
  if (!_results || !_sys.length) return;
  const changes = C.fillSystemFiles(XLSX, _results, _sys);
  const total = changes.reduce((n, x) => n + x.changes.length, 0);
  if (!total) { showError('Nothing to upload: every mailed FAC found in the system files is already FAC there.'); return; }
  for (const x of changes) {
    if (!x.changes.length) continue;
    download(x.file.wb, x.file.fileName.replace(/\.[^.]+$/, '') + '_FAC_' + stamp() + '.xlsx');
  }
  const wb = XLSX.utils.book_new();
  const s = C.reportSheets(_results, _mailInfo, changes).find(sh => sh.name === 'System updates');
  const ws = XLSX.utils.aoa_to_sheet(s.aoa); ws['!cols'] = s.cols.map(w => ({ wch: w }));
  XLSX.utils.book_append_sheet(wb, ws, 'System updates');
  download(wb, 'FAC_System_Updates_' + stamp() + '.xlsx');
  // The files are now filled in memory: read them again before another run
  _sys = []; el('fac-sys-filename').textContent = 'Downloaded — pick fresh files from the system for the next run';
  el('fac-card-sys').classList.remove('loaded'); el('fac-input-sys').value = '';
  checkReady();
});

})();
