// =============================================================================
// LMP Invoicing System — file-sources.js  ("My Files")
// Remembers where the user's files and folders are (File System Access API,
// Chrome / Edge) and loads them into every tab with one click.
//
//  • Each source is a file or folder handle saved in IndexedDB (this browser,
//    this computer). Nothing is uploaded anywhere.
//  • "Load My Files" re-reads the current version from disk and puts it into
//    each tab's own upload input — the same way drag & drop does (DataTransfer
//    + change event, or the `folderdrop` event for folder inputs) — so every
//    app loads it with its existing code.
//  • The tracking workbook is read and parsed once for all tabs: buffers of
//    source files are cached per file, and XLSX.read is cached per buffer.
// =============================================================================
(function () {
'use strict';

const SUPPORTED = typeof window.showOpenFilePicker === 'function' && typeof window.showDirectoryPicker === 'function';
const $ = id => document.getElementById(id);

// Sources and the inputs each one fills
const SOURCES = [
  { id: 'tracking', kind: 'file', label: 'Task Tracking File', hint: 'Total Task Tracking New 2026.xlsm', sheets: ['Invoicing Track'],
    usedBy: 'TSR Sub Prep · Validation · Sub Order · Planner · TSR Receiving · Contractor · Finance · Acceptance Check · FAC Check',
    inputs: ['tracking-input', 'tsrval-input-trk', 'tso-input-track', 'tsp-input-track',
             'con-track-input', 'con2-track-input', 'contxrx-track-input', 'fin-track-input', 'acc-input-track', 'tsrr-input-track',
             'fac-input-track'] },
  { id: 'mails', kind: 'dir', label: 'Acceptance Mails Folder', hint: 'Signed PDF › 2026 (Upper-Cairo / Alex / Delta)',
    usedBy: 'Sub Order · Planner', folderInputs: ['tso-input-folder', 'tsp-input-folder'] },
  { id: 'accsheet', kind: 'file', label: 'Acceptance Sheet', hint: 'Total Acceptance Tracking.xlsx', sheets: ['Total'],
    usedBy: 'Acceptance Check', inputs: ['acc-input-acc'] },
  { id: 'poc', kind: 'file', label: 'POC3 Tracking File', hint: 'POC3 Tracking', sheets: ['POC3 Tracking'],
    usedBy: 'POC Invoice Prep · Contractor (POC) · Finance (POC) · FAC Check', inputs: ['fileInput', 'con-poc-track-input', 'poc-track-input', 'fac-input-poc'] },
  { id: 'facmails', kind: 'dir', label: 'FAC Mails Folder', hint: 'Desktop › Acceptance Tasks (.msg / .eml)',
    usedBy: 'FAC Check', folderInputs: ['fac-input-mails'] },
  { id: 'expenses', kind: 'file', label: 'Expenses (Analysis Tool)', hint: 'Analysis Tool 2026.xlsm', sheets: ['Total Expense'],
    usedBy: 'Contractor Invoices — Deductions', inputs: ['con-ded-exp-input'] },
  { id: 'dedledger', kind: 'file', label: 'Deductions Ledger', hint: 'Invoice-Deductions 2026.xlsm', sheets: ['Deduction'],
    usedBy: 'Contractor Invoices — Deductions (rows already deducted)', inputs: ['con-ded-led-input'] },
  { id: 'tsrroot', kind: 'dir', label: 'TSR Root Folder', hint: 'Alya Sheets › TSR — then pick the TSR file below',
    usedBy: 'TSR file: Sub Prep · Validation · Sub Order · Planner · TSR Receiving (feedback file) — its Sub folder: Validation mails' }
];
const TSR_INPUTS    = ['tsr-input', 'tsrval-input-tsr', 'tso-input-tsr', 'tsp-input-tsr', 'tsrr-input-fb'];
const TSR_FOLDER_IN = ['tsrval-input-folder'];
const TSR_SHEETS    = ['Request Form - VF', 'PO Break Down- Contractor & Acc'];

// A wrong pick (e.g. another workbook from the same folder) must never reach the
// tabs: check the sheet names first (bookSheets = names only, fast even for 5 MB).
async function missingSheets(file, need, buf) {
  if (!need || !need.length || !window.XLSX) return { missing: [], names: [] };
  const data = buf || await _origArrayBuffer.call(file);
  let names = [];
  try { names = XLSX.read(data, { type: 'array', bookSheets: true }).SheetNames || []; } catch { names = []; }
  const have = new Set(names.map(n => n.trim().toLowerCase()));
  return { missing: need.filter(n => !have.has(n.toLowerCase())), names };
}
function wrongFileText(file, need, check) {
  return 'Wrong file: "' + file.name + '" has no ' + check.missing.map(m => '"' + m + '"').join(' / ') +
    ' sheet' + (check.names.length ? ' (it has: ' + check.names.slice(0, 6).join(', ') + (check.names.length > 6 ? '…' : '') + ')' : '') +
    '. Click Change and pick the right file.';
}

// ---------------------------------------------------------------------------
// IndexedDB — handles are structured-cloneable
// ---------------------------------------------------------------------------
const DB_NAME = 'lmp-invoicing', STORE = 'sources';
function db() {
  return new Promise((res, rej) => {
    const r = indexedDB.open(DB_NAME, 1);
    r.onupgradeneeded = () => r.result.createObjectStore(STORE);
    r.onsuccess = () => res(r.result);
    r.onerror = () => rej(r.error);
  });
}
async function idb(mode, fn) {
  const d = await db();
  return new Promise((res, rej) => {
    const tx = d.transaction(STORE, mode);
    const req = fn(tx.objectStore(STORE));
    tx.oncomplete = () => res(req && req.result);
    tx.onerror = () => rej(tx.error);
  });
}
const idbGet = k => idb('readonly', s => s.get(k));
const idbSet = (k, v) => idb('readwrite', s => s.put(v, k));
const idbDel = k => idb('readwrite', s => s.delete(k));

// ---------------------------------------------------------------------------
// Shared read: one buffer per source file, one parse per buffer + options
// ---------------------------------------------------------------------------
const _buffers = new Map();          // "name|size|lastModified" → Promise<ArrayBuffer>
const _shared  = new WeakSet();      // buffers that belong to source files
const _parsed  = new WeakMap();      // buffer → Map(optionsKey → workbook)
const fileKey  = f => f.name + '|' + f.size + '|' + f.lastModified;

const _origArrayBuffer = Blob.prototype.arrayBuffer;
File.prototype.arrayBuffer = function () {
  const p = _buffers.get(fileKey(this));
  return p || _origArrayBuffer.call(this);
};
function registerFile(file) {
  if (_buffers.has(fileKey(file))) return;
  const p = _origArrayBuffer.call(file).then(buf => { _shared.add(buf); return buf; });
  _buffers.set(fileKey(file), p);
}
function wrapXlsxRead() {
  if (!window.XLSX || XLSX.__lmpShared) return;
  const orig = XLSX.read;
  XLSX.read = function (data, opts) {
    if (!(data instanceof ArrayBuffer) || !_shared.has(data)) return orig.call(this, data, opts);
    const key = JSON.stringify(opts || {});
    let m = _parsed.get(data);
    if (!m) { m = new Map(); _parsed.set(data, m); }
    if (!m.has(key)) m.set(key, orig.call(this, data, opts));
    return m.get(key);
  };
  XLSX.__lmpShared = true;
}

// ---------------------------------------------------------------------------
// State + permissions
// ---------------------------------------------------------------------------
const state = {};                    // id → { handle, status, note }
let _tsrList = [];                   // [{ path, handle, dirHandle, dirPath, mtime }]
let _tsrSelected = '';

// Every disk / permission call gets a time limit. In the installed app window
// Chrome can leave requestPermission() pending with no visible prompt, and a
// file that Dropbox is still syncing (or replacing after a conflicted copy, or
// downloading because it is online-only) can leave getFile() / arrayBuffer()
// unanswered — either froze Load My Files for good (button greyed, nothing
// loads). Same fix as the TFC app's My Files.
const PERMISSION_TIMEOUT_MS = 15000;   // Chrome's Allow prompt
const OPEN_TIMEOUT_MS       = 20000;   // handle.getFile()
const READ_TIMEOUT_MS       = 60000;   // reading the bytes (5 MB tracking file)
const FOLDER_TIMEOUT_MS     = 90000;   // walking a folder
function withTimeout(promise, ms, what) {
  let t;
  const limit = new Promise((_, rej) => { t = setTimeout(() => {
    const e = new Error(what + ' did not answer in ' + Math.round(ms / 1000) + ' s');
    e.name = 'TimeoutError'; rej(e);
  }, ms); });
  return Promise.race([promise, limit]).finally(() => clearTimeout(t));
}

async function ensurePermission(handle, ask) {
  const opts = { mode: 'read' };
  try {
    if ((await withTimeout(handle.queryPermission(opts), 5000, 'queryPermission')) === 'granted') return 'granted';
    if (!ask) return 'prompt';
    const r = await withTimeout(handle.requestPermission(opts), PERMISSION_TIMEOUT_MS, 'requestPermission');
    return r === 'granted' ? 'granted' : 'denied';
  } catch (e) {
    if (e && e.name === 'TimeoutError') return 'timeout';
    return e && e.name === 'SecurityError' ? 'needs-click' : 'error';
  }
}

// A saved handle points at a path. When Dropbox resolves a conflict it may
// delete / rename / re-create the file at that path, so the handle can go
// stale or the file can be mid-write when we read it.
function readErrorText(e) {
  const n = e && e.name;
  if (n === 'NotFoundError' || n === 'InvalidStateError' || n === 'TypeMismatchError')
    return 'not found at its saved place — moved, renamed or replaced (e.g. a Dropbox "conflicted copy")? Click Change and pick it again';
  if (n === 'NotReadableError')
    return 'could not be read — locked, changed while reading, or Dropbox is still syncing it. Wait for Dropbox to finish, then Load again';
  if (n === 'TimeoutError')
    return 'no answer from the disk (' + e.message + ') — Dropbox may still be syncing / downloading it (online-only?). Wait for the Dropbox tick, then Load again, or click Change';
  if (n === 'NotAllowedError' || n === 'SecurityError')
    return 'access not allowed — click Change and pick it again';
  return (e && e.message) || String(e);
}
async function openFile(handle) {
  const file = await withTimeout(handle.getFile(), OPEN_TIMEOUT_MS, 'Opening ' + handle.name);
  registerFile(file);
  try {
    const buf = await withTimeout(file.arrayBuffer(), READ_TIMEOUT_MS, 'Reading ' + handle.name);
    return { file, buf };
  } catch (e) {
    _buffers.delete(fileKey(file));          // never hand a hung / failed read to a tab
    throw e;
  }
}

async function loadSaved() {
  for (const s of SOURCES) {
    const handle = await idbGet('h:' + s.id).catch(() => null);
    state[s.id] = { handle: handle || null, status: handle ? 'saved' : 'unset', note: '' };
  }
  _tsrSelected = (await idbGet('tsr:selected').catch(() => '')) || '';
}

// ---------------------------------------------------------------------------
// Folder reading
// ---------------------------------------------------------------------------
async function walk(dir, prefix, depth, out, filter) {
  for await (const entry of dir.values()) {
    if (entry.name.startsWith('~$') || entry.name.startsWith('.')) continue;
    if (entry.kind === 'file') {
      if (!filter || filter(entry.name)) out.push({ entry, path: prefix + '/' + entry.name });
    } else if (depth > 0) {
      await walk(entry, prefix + '/' + entry.name, depth - 1, out, filter);
    }
  }
  return out;
}

// File objects with webkitRelativePath = "Root/sub/…/name" (what folder inputs give)
async function folderFiles(dirHandle, rootName, depth, onlySub) {
  const found = [];
  for await (const entry of dirHandle.values()) {
    if (entry.name.startsWith('~$') || entry.name.startsWith('.')) continue;
    if (entry.kind === 'directory') {
      if (onlySub && !onlySub(entry.name)) continue;
      await walk(entry, rootName + '/' + entry.name, depth - 1, found);
    } else if (!onlySub) {
      found.push({ entry, path: rootName + '/' + entry.name });
    }
  }
  const files = [];
  for (const f of found) {
    const file = await f.entry.getFile();
    Object.defineProperty(file, 'webkitRelativePath', { value: f.path, configurable: true });
    files.push(file);
  }
  return files;
}

// TSR files under the TSR root: Root / <TSR#> / <Sub-n> / *.xlsb (up to 3 levels)
async function scanTsr(root) {
  const out = [];
  const found = await walk(root, '', 2, [], n => /\.xlsb$/i.test(n));
  for (const f of found) {
    const parts = f.path.split('/').filter(Boolean);
    let dirHandle = root;
    for (const p of parts.slice(0, -1)) dirHandle = await dirHandle.getDirectoryHandle(p);
    const file = await f.entry.getFile();
    out.push({ path: parts.join('/'), handle: f.entry, dirHandle, dirPath: parts.slice(0, -1).join('/'), mtime: file.lastModified });
  }
  out.sort((a, b) => b.mtime - a.mtime);
  return out;
}

// ---------------------------------------------------------------------------
// Filling the tabs' inputs
// ---------------------------------------------------------------------------
function setInputFile(id, file) {
  const input = $(id);
  if (!input) return false;
  const dt = new DataTransfer();
  dt.items.add(file);
  input.files = dt.files;
  input.dispatchEvent(new Event('change', { bubbles: true }));
  return true;
}
function setInputFolder(id, files) {
  const input = $(id);
  if (!input) return false;
  input.dispatchEvent(new CustomEvent('folderdrop', { detail: files }));
  return true;
}
const pause = ms => new Promise(r => setTimeout(r, ms));

// ---------------------------------------------------------------------------
// Load everything
// ---------------------------------------------------------------------------
let _busy = false;
async function loadAll() {
  if (!SUPPORTED) { showTab(); return; }
  if (_busy) return;
  const set = SOURCES.filter(s => state[s.id] && state[s.id].handle);
  if (!set.length) { showTab(); setStatus('Set your files first — pick each one once below.'); return; }
  _busy = true;
  wrapXlsxRead();
  setBusy(true);
  try {
    // 1. permissions (one browser prompt per source the first time in a session)
    const blocked = [];
    let timedOut = false;
    for (const s of set) {
      const st = state[s.id];
      if (timedOut) {          // don't wait 15 s per source once Chrome has stopped answering
        const q = await ensurePermission(st.handle, false);
        if (q === 'granted') { st.status = 'saved'; st.note = ''; continue; }
        st.status = 'blocked'; st.note = 'Chrome did not ask for access — click Change and pick it again';
        blocked.push(s.label); render(); continue;
      }
      setStatus('Waiting for Chrome\'s OK to read "' + st.handle.name + '" — choose Allow in the prompt…');
      const p = await ensurePermission(st.handle, true);
      if (p === 'timeout') timedOut = true;
      st.status = p === 'granted' ? 'saved' : 'blocked';
      st.note = p === 'granted' ? '' :
                p === 'needs-click' ? 'click Load again to allow' :
                p === 'timeout' ? 'Chrome did not ask for access — click Change and pick it again' :
                'access not allowed';
      if (p !== 'granted') blocked.push(s.label);
      render();
    }
    if (blocked.length && blocked.length === set.length) {
      setStatus(timedOut
        ? 'Chrome did not show its permission prompt. Click Change on each row and pick the same file / folder again — that gives access for this session — then click Load My Files.'
        : 'Chrome needs your OK to read: ' + blocked.join(', ') + '. Click Load My Files again and choose Allow.');
      return;
    }

    // 2. read files from disk (once) and hand them to every tab
    let done = 0;
    const log = [];
    for (const s of set) {
      const st = state[s.id];
      if (st.status !== 'saved') continue;
      try {
        if (s.kind === 'file') {
          setStatus('Reading ' + st.handle.name + '…');
          const { file, buf } = await openFile(st.handle);  // read once, now
          const chk = await missingSheets(file, s.sheets, buf);
          if (chk.missing.length) { st.status = 'error'; st.note = wrongFileText(file, s.sheets, chk); render(); continue; }
          for (const id of s.inputs) { setInputFile(id, file); await pause(30); }
          st.note = 'loaded ' + fmtTime(file.lastModified);
          log.push(file.name);
        } else if (s.id === 'mails' || s.id === 'facmails') {
          setStatus('Reading mails folder ' + st.handle.name + '…');
          const files = await withTimeout(folderFiles(st.handle, st.handle.name, 3), FOLDER_TIMEOUT_MS, 'Mails folder ' + st.handle.name);
          for (const id of s.folderInputs) { setInputFolder(id, files); await pause(30); }
          st.note = files.length + ' files';
          log.push(st.handle.name + ' (' + files.length + ' files)');
        } else if (s.id === 'tsrroot') {
          setStatus('Looking for TSR files in ' + st.handle.name + '…');
          _tsrList = await withTimeout(scanTsr(st.handle), FOLDER_TIMEOUT_MS, 'TSR folder ' + st.handle.name);
          renderTsrSelect();
          const pick = _tsrList.find(t => t.path === _tsrSelected) || _tsrList[0];
          if (!pick) { st.note = 'no .xlsb file found'; continue; }
          setStatus('Reading ' + pick.path + '…');
          const { file, buf } = await openFile(pick.handle);
          const chk = await missingSheets(file, TSR_SHEETS, buf);
          if (chk.missing.length) { st.status = 'error'; st.note = wrongFileText(file, TSR_SHEETS, chk) + ' (or choose another TSR file below)'; render(); continue; }
          for (const id of TSR_INPUTS) { setInputFile(id, file); await pause(30); }
          // its Sub folder's numbered mail folders → TSR Sub Validation
          const subName = pick.dirPath.split('/').pop() || st.handle.name;
          const subFiles = await withTimeout(folderFiles(pick.dirHandle, subName, 2, n => /^\d+$/.test(n.trim())), FOLDER_TIMEOUT_MS, 'TSR mail folders');
          if (subFiles.length) for (const id of TSR_FOLDER_IN) setInputFolder(id, subFiles);
          st.note = pick.path + (subFiles.length ? ' + ' + new Set(subFiles.map(f => f.webkitRelativePath.split('/')[1])).size + ' mail folders' : '');
          log.push(pick.path);
        }
        st.status = 'loaded';
        done++;
      } catch (e) {
        st.status = 'error';
        st.note = readErrorText(e);
      }
      render();
    }
    const when = new Date().toLocaleTimeString([], { hour: '2-digit', minute: '2-digit' });
    setStatus('Loaded ' + done + ' of ' + set.length + ' at ' + when + (blocked.length ? ' — still needs your OK: ' + blocked.join(', ') : '') + '.');
    $('btn-load-sources-note').textContent = 'Loaded ' + when;
  } finally {
    _busy = false;
    setBusy(false);
    render();
  }
}

// ---------------------------------------------------------------------------
// Picking / clearing sources
// ---------------------------------------------------------------------------
async function pick(id) {
  const s = SOURCES.find(x => x.id === id);
  try {
    let handle;
    if (s.kind === 'file') {
      [handle] = await window.showOpenFilePicker({ id: 'lmp-' + id, multiple: false,
        types: [{ description: 'Excel', accept: { 'application/octet-stream': ['.xlsm', '.xlsx', '.xls', '.xlsb'] } }] });
    } else {
      handle = await window.showDirectoryPicker({ id: 'lmp-' + id, mode: 'read' });
    }
    if (s.kind === 'file' && s.sheets) {
      setStatus('Checking ' + handle.name + '…');
      const { file, buf } = await openFile(handle);
      const chk = await missingSheets(file, s.sheets, buf);
      if (chk.missing.length) {
        const msg = wrongFileText(file, s.sheets, chk).replace('Click Change and pick the right file.', 'Not saved — pick ' + s.hint + '.');
        if (state[id]) state[id].note = msg;
        setStatus('✖ ' + s.label + ': ' + msg);
        render();
        return;
      }
    }
    await idbSet('h:' + id, handle);
    state[id] = { handle, status: 'saved', note: 'set — load to read it' };
    setStatus('✔ ' + s.label + ' set to ' + handle.name + '.');
    if (id === 'tsrroot') { _tsrList = await withTimeout(scanTsr(handle), FOLDER_TIMEOUT_MS, 'TSR folder ' + handle.name); renderTsrSelect(); }
    render();
  } catch (e) {
    if (e && e.name !== 'AbortError') setStatus('Could not set ' + s.label + ': ' + readErrorText(e));
  }
}
async function clear(id) {
  await idbDel('h:' + id);
  state[id] = { handle: null, status: 'unset', note: '' };
  if (id === 'tsrroot') { _tsrList = []; renderTsrSelect(); }
  render();
}

// ---------------------------------------------------------------------------
// UI
// ---------------------------------------------------------------------------
function fmtTime(ms) {
  const d = new Date(ms);
  return d.toLocaleDateString([], { day: '2-digit', month: 'short' }) + ' ' + d.toLocaleTimeString([], { hour: '2-digit', minute: '2-digit' });
}
function setStatus(t) { const e = $('src-status'); if (e) e.textContent = t; }
function setBusy(b) {
  [$('btn-load-sources'), $('src-btn-load')].forEach(x => { if (x) { x.disabled = b; x.classList.toggle('is-busy', b); } });
}
function showTab() {
  const btn = document.querySelector('.nav-item[data-tab="sources"]');
  if (btn) btn.click();
}
function esc(s) { return String(s == null ? '' : s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;'); }

const BADGE = { unset: ['Not set', 'src-badge-off'], saved: ['Saved', 'src-badge-saved'], loaded: ['Loaded', 'src-badge-ok'],
                blocked: ['Needs OK', 'src-badge-warn'], error: ['Problem', 'src-badge-bad'] };
function render() {
  const tb = $('src-rows');
  if (!tb) return;
  tb.innerHTML = SOURCES.map(s => {
    const st = state[s.id] || { status: 'unset' };
    const [txt, cls] = BADGE[st.status] || BADGE.unset;
    const where = st.handle ? (s.kind === 'dir' ? '📁 ' : '📄 ') + esc(st.handle.name) : '<span class="acc-sub">' + esc(s.hint) + '</span>';
    return '<tr><td><strong>' + esc(s.label) + '</strong><div class="acc-sub">' + esc(s.usedBy) + '</div></td>' +
      '<td>' + where + (st.note ? '<div class="acc-note">' + esc(st.note) + '</div>' : '') + '</td>' +
      '<td><span class="src-badge ' + cls + '">' + txt + '</span></td>' +
      '<td class="src-actions"><button class="btn-secondary src-pick" data-id="' + s.id + '">' + (st.handle ? 'Change' : 'Set') + '</button>' +
      (st.handle ? ' <button class="btn-secondary src-clear" data-id="' + s.id + '">Clear</button>' : '') + '</td></tr>';
  }).join('');
  tb.querySelectorAll('.src-pick').forEach(b => b.addEventListener('click', () => pick(b.dataset.id)));
  tb.querySelectorAll('.src-clear').forEach(b => b.addEventListener('click', () => clear(b.dataset.id)));
}
function renderTsrSelect() {
  const sel = $('src-tsr-select');
  if (!sel) return;
  const wrap = $('src-tsr-wrap');
  wrap.style.display = state.tsrroot && state.tsrroot.handle ? '' : 'none';
  if (!_tsrList.length) {
    sel.innerHTML = '<option value="">' + (state.tsrroot && state.tsrroot.handle ? 'Click Load My Files to list the TSR files' : '—') + '</option>';
    return;
  }
  const cur = _tsrList.find(t => t.path === _tsrSelected) ? _tsrSelected : _tsrList[0].path;
  sel.innerHTML = _tsrList.map(t => '<option value="' + esc(t.path) + '"' + (t.path === cur ? ' selected' : '') + '>' +
    esc(t.path.split('/').join('  ›  ')) + '   (' + fmtTime(t.mtime) + ')</option>').join('');
}

function init() {
  const panel = $('panel-sources');
  if (!panel) return;
  if (!SUPPORTED) {
    $('src-unsupported').style.display = 'block';
    $('src-main').style.display = 'none';
    const sb = $('btn-load-sources');
    if (sb) sb.title = 'Remembering files needs Chrome or Edge';
    return;
  }
  $('btn-load-sources').addEventListener('click', loadAll);
  $('src-btn-load').addEventListener('click', loadAll);
  $('src-tsr-select').addEventListener('change', async e => {
    _tsrSelected = e.target.value;
    await idbSet('tsr:selected', _tsrSelected);
    setStatus('TSR file set to ' + _tsrSelected.split('/').join(' › ') + ' — click Load My Files to load it.');
  });
  loadSaved().then(() => { render(); renderTsrSelect(); }).catch(e => setStatus('Saved files could not be read: ' + e.message));
}

// test hook (headless browser tests set handles without the picker)
window.LMPSources = {
  async setHandle(id, handle) { await idbSet('h:' + id, handle); state[id] = { handle, status: 'saved', note: '' }; render(); },
  async selectTsr(path) { _tsrSelected = path; await idbSet('tsr:selected', path); },
  loadAll, get state() { return state; }, get tsrList() { return _tsrList; }
};

if (document.readyState === 'loading') document.addEventListener('DOMContentLoaded', init); else init();
})();
