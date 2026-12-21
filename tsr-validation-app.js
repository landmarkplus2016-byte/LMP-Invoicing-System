// =============================================================================
// LMP Invoicing System — TSR Sub Validation logic
// Validates a TSR submission against the Excel or PDF attachment in each numbered mail folder
// attachments extracted from mail files.
// Wrapped in IIFE to avoid global namespace collisions.
// =============================================================================
(function () {

// ---------------------------------------------------------------------------
// State
// ---------------------------------------------------------------------------
let _tsrWorkbook  = null;
let _folderFiles  = [];
let _MsgReader    = null;   // cached @kenjiuno/msgreader
let _pdfJs        = null;   // cached PDF.js (pdfjsLib global)
let _trackingRows = null;   // master tracking rows with a Distance (optional)

// ---------------------------------------------------------------------------
// Helpers
// ---------------------------------------------------------------------------
const el = id => document.getElementById(id);

function normalizeStr(v) {
  if (v == null) return '';
  return String(v).trim();
}
function normalizeLower(v) { return normalizeStr(v).toLowerCase(); }

function colLetterToIndex(letter) {
  const s = letter.trim().toUpperCase();
  if (!/^[A-Z]+$/.test(s)) return -1;
  let idx = 0;
  for (let i = 0; i < s.length; i++) idx = idx * 26 + (s.charCodeAt(i) - 64);
  return idx - 1;
}
function colIndexToLetter(idx) {
  let letter = '', n = idx + 1;
  while (n > 0) {
    const rem = (n - 1) % 26;
    letter = String.fromCharCode(65 + rem) + letter;
    n = Math.floor((n - 1) / 26);
  }
  return letter;
}

function extractNumber(v) {
  if (v == null || v === '' || v instanceof Date) return null;
  if (typeof v === 'number') return Math.round(v);
  const m = String(v).match(/\d+/);
  return m ? parseInt(m[0], 10) : null;
}

function normalizeFolderNumber(v) {
  if (v == null || v === '' || v instanceof Date) return null;
  if (typeof v === 'number') return Math.round(v);
  const s = String(v).trim();
  const m = s.match(/(\d+)/);           // first number anywhere in the string
  return m ? parseInt(m[1], 10) : null;
}

// Name of the numbered mail sub-folder a picked file sits in (root/<n>/file),
// or null for a loose file in the root or a sub-folder whose name is not a
// plain number such as "12" or "12 TOC".
function mailSubFolder(file) {
  const parts = (file.webkitRelativePath || '').split('/');
  if (parts.length < 3) return null;
  const sub = parts[1].trim();
  return /^\d+(\s|$)/.test(sub) ? sub : null;
}

// Codes renamed between the old and new price lists — the same task, so they
// compare as one (same table as TSR Sub Order). Key = alternative code,
// value = the code it is treated as.
const ITEM_ALIASES = {
  DS07: 'DS09'   // "DS07 - Dismantle & Return Microwave Link or Dish" = "DS09 - Dismantle & Return Microwave Link"
};

// Items merged by description between the old and new price lists — checked
// before the code, because a merged item's new code may be reused or missing.
const isMacro = t => /macro\s*\/\s*mega\s+site/.test(t);
const hasFive = t => /\bfive\b|\(5\)/.test(t);
const ITEM_GROUPS = [
  { key: 'RF-MACRO-5PLUS', test: t => isMacro(t) && hasFive(t) },
  { key: 'RF-MACRO-UPTO4', test: t => isMacro(t) && /\b(three|four)\b|\([34]\)/.test(t) }
];
function itemGroupKey(desc) {
  const t = normalizeLower(desc);
  const g = ITEM_GROUPS.find(g => g.test(t));
  return g ? g.key : null;
}
function aliasCode(code) { return ITEM_ALIASES[code] || code; }

// Extract catalogue-code prefix for item matching: "EX06 - ..." → "EX06".
// Merged items resolve to their ITEM_GROUPS key and renamed codes go through
// ITEM_ALIASES ("DS07" → "DS09"), so old and new price-list names match.
function itemMatchKey(desc) {
  const group = itemGroupKey(desc);
  if (group) return group;
  const s = normalizeStr(desc);
  const m = s.match(/^([A-Za-z]{1,4}\d{1,3})\b/);
  return m ? aliasCode(m[1].toUpperCase()) : normalizeLower(s);
}

// Normalise an activity code so all punctuation variants map to the same key:
// "EX.01" → "EX01",  "EX-01" → "EX01",  "EX 01" → "EX01",  "EX01" → "EX01"
function normalizeActivityCode(code) {
  return String(code || '').replace(/[\s.\-_]/g, '').toUpperCase();
}

// Activity names of the TOC items, for PDFs that carry the name with (or
// instead of) the code: EX01 = Extra / Site Visit, EX02 = Additional Delivery.
const TOC_ACTIVITY_NAMES = [
  { code: 'EX01', test: t => /\b(extra|site)\s*visits?\b/.test(t) },
  { code: 'EX02', test: t => /\badditional\s*deliver(y|ies)\b/.test(t) }
];
function tocCodeFromName(text) {
  const t = normalizeLower(text);
  const n = TOC_ACTIVITY_NAMES.find(n => n.test(t));
  return n ? n.code : null;
}

// The activity code at the start of a PDF cell. The Activity code cell often
// carries the name too ("EX01 Site Visit", "EX.02 - Additional Delivery"), so
// only the leading code is kept: "EX01 Site Visit" → "EX01". No code at all →
// null.
function leadingActivityCode(text) {
  const m = normalizeStr(text).match(/^([A-Za-z]{1,4})\s*[.\-_]?\s*(\d{1,3})(?!\d)/);
  return m ? (m[1] + m[2]).toUpperCase() : null;
}

// Comparable key of a PDF row: merged-item group from its description, else
// the leading activity code with renamed codes aliased ("DS.07" → "DS09"),
// else (no code in the cell) the TOC code its name stands for ("Extra Visit"
// → "EX01", "Additional Delivery" → "EX02").
function pdfItemKey(r) {
  const group = itemGroupKey(r.item);
  if (group) return group;
  const code = leadingActivityCode(r.request) || leadingActivityCode(r.item);
  if (code) return aliasCode(code);
  return tocCodeFromName(r.request + ' ' + r.item) ||
         aliasCode(normalizeActivityCode(r.request));
}

// Distance band → quantity multiplier: "400km - 800km" → 1.2
const DISTANCE_MULTIPLIERS = {
  '0km-100km':   1.0,
  '100km-400km': 1.1,
  '400km-800km': 1.2,
  '>800km':      1.25
};
function distanceFactor(raw) {
  const k = normalizeLower(raw).replace(/\s+/g, '');
  return DISTANCE_MULTIPLIERS[k] ?? 1.0;
}
function toNumber(v) {
  if (typeof v === 'number') return v;
  const n = parseFloat(String(v ?? '').replace(/[,\s]/g, ''));
  return isNaN(n) ? 0 : n;
}
function fmtQty(n) {
  return (Math.round(n * 100) / 100).toLocaleString('en-US', { maximumFractionDigits: 2 });
}

// Site ID key: "U3844" → "U3844", 3688 → "3688", "0568" → "568"
function siteKey(v) {
  if (v == null || v === '') return '';
  if (typeof v === 'number') return String(Math.round(v));
  const s = String(v).toUpperCase().replace(/\s+/g, '').replace(/\.0+$/, '');
  return /^\d+$/.test(s) ? String(parseInt(s, 10)) : s;
}
const isBlankVal = v => { const s = normalizeLower(v); return !s || s === 'na' || s === 'n/a' || s === '-'; };

// Master tracking "Invoicing Track" → rows that carry a Distance
function readTrackingDistances(wb) {
  const name = wb.SheetNames.find(n => n.trim().toLowerCase() === 'invoicing track');
  if (!name) throw new Error('sheet "Invoicing Track" not found. Available: ' + wb.SheetNames.join(', '));
  const rows = XLSX.utils.sheet_to_json(wb.Sheets[name], { header: 1, defval: null });
  let hdr = -1;
  for (let i = 0; i < Math.min(rows.length, 30) && hdr < 0; i++) {
    const h = (rows[i] || []).map(c => normalizeLower(c instanceof Date ? '' : c));
    if (h.some(t => t.includes('logical site')) && h.some(t => t.includes('distance'))) hdr = i;
  }
  if (hdr < 0) throw new Error('no header row with both "Logical Site ID" and "Distance" in the first 30 rows.');
  const h = (rows[hdr] || []).map(c => normalizeLower(c instanceof Date ? '' : c));
  const find = test => h.findIndex(test);
  const c = {
    site:     find(t => t.includes('logical site')),
    facing:   find(t => t.includes('facing')),
    item:     find(t => t === 'line item' || t === 'line items'),
    cert:     find(t => t.includes('certificate')),
    distance: find(t => t.includes('distance')),
    status:   find(t => t === 'status')
  };
  const out = [];
  for (let i = hdr + 1; i < rows.length; i++) {
    const row = rows[i] || [];
    const distance = normalizeStr(row[c.distance]);
    const site     = siteKey(row[c.site]);
    if (!site || isBlankVal(distance)) continue;
    if (c.status >= 0 && normalizeLower(row[c.status]) === 'cancelled') continue;
    out.push({
      excelRow: i + 1, site, distance,
      facing: c.facing >= 0 && !isBlankVal(row[c.facing]) ? siteKey(row[c.facing]) : '',
      item:   c.item   >= 0 ? itemMatchKey(row[c.item]) : '',
      cert:   c.cert   >= 0 && !isBlankVal(row[c.cert]) ? normalizeLower(row[c.cert]) : ''
    });
  }
  return out;
}

// Distance for a TSR row whose Distance cell is blank, from the master tracking.
// Tries the most specific match first; a level is used only if every tracking
// row at that level agrees on the distance.
function lookupTrackingDistance(r) {
  if (!_trackingRows) return null;
  const site = siteKey(r.siteId), facing = isBlankVal(r.facing) ? '' : siteKey(r.facing);
  const item = itemMatchKey(r.itemDesc), cert = isBlankVal(r.cert) ? '' : normalizeLower(r.cert);
  const same = _trackingRows.filter(t => t.site === site);
  const levels = [
    ['Site + Item + Certificate #', t => cert && t.cert === cert && t.item === item],
    ['Site + Facing + Item',        t => facing && t.facing === facing && t.item === item],
    ['Site + Item',                 t => t.item === item],
    ['Site + Certificate #',        t => cert && t.cert === cert],
    ['Site + Facing',               t => facing && t.facing === facing],
    ['Site',                        () => true]
  ];
  for (const [label, test] of levels) {
    const hits = same.filter(test);
    if (!hits.length) continue;
    const bands = [...new Set(hits.map(t => normalizeLower(t.distance).replace(/\s+/g, '')))];
    if (bands.length === 1) {
      return { distance: hits[0].distance, source: 'Tracking (' + label + ', row ' + hits[0].excelRow + ')' };
    }
  }
  return null;
}

// TSR "Request Form - VF" → Map(item key → { desc, remaining }) or an error text
function readRequestForm(wb) {
  const ws = wb.Sheets['Request Form - VF'];
  if (!ws) return { error: 'Sheet "Request Form - VF" not found in the TSR file.' };
  const rows = XLSX.utils.sheet_to_json(ws, { header: 1, defval: null });
  let hdr = -1;
  for (let i = 0; i < rows.length && hdr < 0; i++) {
    if ((rows[i] || []).some(c => c && !(c instanceof Date) &&
        c.toString().toLowerCase().includes('item description'))) hdr = i;
  }
  if (hdr < 0) return { error: '"Request Form - VF": could not find the "Item Description" header row.' };
  let cItem = -1, cRem = -1, cQty = -1, cPrice = -1;
  (rows[hdr] || []).forEach((cell, c) => {
    if (cell == null || cell instanceof Date) return;
    const t = cell.toString().trim().toLowerCase();
    if (cItem  < 0 && t.includes('item description'))                  cItem  = c;
    if (cRem   < 0 && t.includes('remaining') && !t.includes('after')) cRem   = c;
    if (cQty   < 0 && (t === 'qty' || t === 'quantity'))               cQty   = c;
    if (cPrice < 0 && t.includes('unit price'))                        cPrice = c;
  });
  if (cRem < 0) return { error: '"Request Form - VF": no "Remaining" column in header row ' + (hdr + 1) + '.' };
  const items = new Map();   // item key → { desc, tsrQty, remaining, price }, in sheet order
  for (let i = hdr + 1; i < rows.length; i++) {
    const row  = rows[i] || [];
    const desc = normalizeStr(row[cItem]);
    if (!desc) continue;
    const key = itemMatchKey(desc);
    const cur = items.get(key) || { desc, tsrQty: 0, remaining: 0, price: 0 };
    cur.remaining += toNumber(row[cRem]);
    if (cQty   >= 0) cur.tsrQty += toNumber(row[cQty]);
    if (cPrice >= 0 && !cur.price) cur.price = toNumber(row[cPrice]);
    items.set(key, cur);
  }
  return { items, colItem: cItem, colRem: cRem, colQty: cQty, colPrice: cPrice, headerRow: hdr + 1 };
}

// Split a Site ID cell into its atomic tokens.
// PDF certificates write MW-link rows as a pair: "D7677 - 4637" → ["D7677", "4637"]
// while plain rows are a single token: "5227" → ["5227"]
function siteTokens(v) {
  return String(v == null ? '' : v).toUpperCase().split(/[^A-Z0-9]+/).filter(Boolean);
}

// How well a TSR row's Site ID / Facing # matches a PDF row's Site ID cell.
// Order matters: in the PDF pair the FIRST token is the Site ID and the second
// is the facing site, so a reversed pair is reported as an issue, not accepted.
// Returns { level, issue } — higher level = better match, 0 = no match.
//   4 = Site ID first and facing agrees (or the PDF carries no facing token)
//   3 = Site ID first, but the facing token differs
//   2 = Site ID and facing are the other way round in the PDF
//   1 = Site ID appears, but not as the first token
function siteMatchLevel(tsrRow, pdfRow) {
  const pt = siteTokens(pdfRow.siteId);
  if (!pt.length) return { level: 0, issue: null };
  const site   = siteTokens(tsrRow.siteId)[0] || null;
  const facing = siteTokens(tsrRow.facing)[0] || null;
  if (!site) return { level: 0, issue: null };

  if (pt[0] === site) {
    if (pt.length < 2 || !facing || pt[1] === facing) return { level: 4, issue: null };
    return {
      level: 3,
      issue: 'Facing # mismatch — TSR: "' + tsrRow.facing +
             '", PDF: "' + pt[1] + '" (in "' + pdfRow.siteId + '")'
    };
  }
  if (facing && pt[0] === facing && pt.includes(site)) {
    return {
      level: 2,
      issue: 'Site ID / Facing # reversed — PDF reads "' + pdfRow.siteId +
             '" but the Site ID must come first (TSR Site ID: "' + tsrRow.siteId +
             '", Facing #: "' + tsrRow.facing + '")'
    };
  }
  if (pt.includes(site)) {
    return {
      level: 1,
      issue: 'Site ID is not the first entry in the PDF cell "' + pdfRow.siteId +
             '" (TSR Site ID: "' + tsrRow.siteId + '")'
    };
  }
  return { level: 0, issue: null };
}

function escHtml(s) {
  return String(s)
    .replace(/&/g, '&amp;').replace(/</g, '&lt;')
    .replace(/>/g, '&gt;').replace(/"/g, '&quot;');
}
function showError(msg) {
  const d = el('tsrval-error');
  d.textContent = msg; d.style.display = 'block';
}
function clearError() {
  const d = el('tsrval-error');
  d.textContent = ''; d.style.display = 'none';
}
function showProgress(id, show) {
  const e = el(id); if (e) e.style.display = show ? 'block' : 'none';
}
function checkReady() {
  const ready = _tsrWorkbook !== null
    && _folderFiles.length > 0
    && el('tsrval-sub-number').value.trim() !== '';
  el('tsrval-btn-analyze').disabled = !ready;
}
function setLoadingText(txt) {
  const p = el('tsrval-loading').querySelector('p');
  if (p) p.textContent = txt;
}

// ---------------------------------------------------------------------------
// CDN Library loaders (on-demand)
// ---------------------------------------------------------------------------
async function getMsgReader() {
  if (_MsgReader) return _MsgReader;
  try {
    const mod = await import('https://esm.sh/@kenjiuno/msgreader');
    _MsgReader = mod.default ?? mod.MsgReader ?? mod;
    return _MsgReader;
  } catch { return null; }
}

async function getPdfJs() {
  if (_pdfJs) return _pdfJs;
  try {
    await new Promise((res, rej) => {
      const s = document.createElement('script');
      s.src = 'https://cdnjs.cloudflare.com/ajax/libs/pdf.js/3.11.174/pdf.min.js';
      s.onload = res; s.onerror = rej;
      document.head.appendChild(s);
    });
    const lib = window.pdfjsLib;
    if (!lib) return null;
    // Point worker to same CDN (has CORS headers)
    lib.GlobalWorkerOptions.workerSrc =
      'https://cdnjs.cloudflare.com/ajax/libs/pdf.js/3.11.174/pdf.worker.min.js';
    _pdfJs = lib;
    return _pdfJs;
  } catch { return null; }
}

// ---------------------------------------------------------------------------
// Attachment extractors — MSG / EML (Excel or PDF variants)
// ---------------------------------------------------------------------------
async function extractAttachmentFromMsg(file, extRegex) {
  const Cls = await getMsgReader();
  if (!Cls) return null;
  try {
    const buf  = await file.arrayBuffer();
    const rdr  = new Cls(buf);
    const info = rdr.getFileData();
    for (const att of (info.attachments || [])) {
      const ad   = rdr.getAttachment(att);
      const name = (ad.fileName || att.fileName || '').toLowerCase();
      if (extRegex.test(name))
        return { fileName: ad.fileName || att.fileName || 'attachment', data: ad.content };
    }
  } catch (e) { console.warn('MSG extract error:', e); }
  return null;
}

async function extractAttachmentFromEml(file, extRegex) {
  try {
    const text = await file.text();
    const bm   = text.match(/boundary=["']?([^\s"'\r\n;]+)["']?/i);
    if (!bm) return null;
    const boundary = bm[1];
    const parts = text.split(
      new RegExp('--' + boundary.replace(/[.*+?^${}()|[\]\\]/g, '\\$&'))
    );
    for (const part of parts) {
      if (!extRegex.test(part)) continue;
      const nm = part.match(/filename\*?=["']?(?:UTF-8'')?([^"'\r\n;]+)/i);
      if (!nm) continue;
      const fileName = decodeURIComponent(nm[1].trim());
      const b64m = part.match(/\r?\n\r?\n([\s\S]*)/);
      if (!b64m) continue;
      const b64 = b64m[1].replace(/[\r\n\s]/g, '');
      if (!b64) continue;
      const bin = atob(b64);
      const data = new Uint8Array(bin.length);
      for (let i = 0; i < bin.length; i++) data[i] = bin.charCodeAt(i);
      return { fileName, data };
    }
  } catch (e) { console.warn('EML extract error:', e); }
  return null;
}

const EXCEL_EXT = /\.(xlsx|xls|xlsb)$/i;
const PDF_EXT   = /\.pdf$/i;

async function extractFromMsg(file, extRegex) {
  return extractAttachmentFromMsg(file, extRegex);
}
async function extractFromEml(file, extRegex) {
  return extractAttachmentFromEml(file, extRegex);
}

// ---------------------------------------------------------------------------
// PDF table parser
// Strategy: find the header row by keywords, then for every data-row cell
// find its nearest header item by x-distance and classify by that header's
// text.  Columns with unrecognised headers (Activity code, Quantity, Area…)
// are silently ignored — no hardcoded column positions needed.
// ---------------------------------------------------------------------------
async function parsePdfToDataRows(pdfData) {
  const lib = await getPdfJs();
  if (!lib) throw new Error('PDF.js could not be loaded. Check your internet connection.');

  const pdf = await lib.getDocument({ data: pdfData }).promise;

  // Collect text items from all pages
  const allItems = [];
  for (let p = 1; p <= pdf.numPages; p++) {
    const page    = await pdf.getPage(p);
    const content = await page.getTextContent();
    const vp      = page.getViewport({ scale: 1 });
    for (const item of content.items) {
      if (!item.str?.trim()) continue;
      allItems.push({
        str:  item.str.trim(),
        x:    item.transform[4],
        y:    vp.height - item.transform[5],  // PDF y is bottom-up, flip
        page: p
      });
    }
  }
  if (!allItems.length) return [];

  // Group into row buckets by y-coordinate (tolerance ±3 pt, per page)
  const Y_TOL   = 3;
  const buckets = [];
  for (const item of allItems) {
    const b = buckets.find(b => b.page === item.page && Math.abs(b.avgY - item.y) <= Y_TOL);
    if (b) {
      b.items.push(item);
      b.avgY = b.items.reduce((s, i) => s + i.y, 0) / b.items.length;
    } else {
      buckets.push({ avgY: item.y, page: item.page, items: [item] });
    }
  }
  buckets.sort((a, b) => a.page !== b.page ? a.page - b.page : a.avgY - b.avgY);
  const rows = buckets.map(b => b.items.sort((a, c) => a.x - c.x));

  // Find header row — must contain "site" AND at least one of:
  //   "activity"  (TOC PDF:     Site ID | Activity code | Activity Description | Quantity)
  //   "item"      (regular PDF: Request # | Site_ID | Facing # | Item_Description | …)
  //   "request"   (regular PDF — same)
  let hdrIdx = -1;
  for (let i = 0; i < rows.length; i++) {
    const txt = rows[i].map(x => x.str.toLowerCase()).join(' ');
    if (txt.includes('site') &&
        (txt.includes('activity') || txt.includes('item') || txt.includes('request'))) {
      hdrIdx = i; break;
    }
  }
  if (hdrIdx < 0) throw new Error(
    'Could not find table header in PDF. ' +
    'Expected a row containing "Site" and "Activity" (or "Item"/"Request").'
  );

  // Classify each header cell into a logical column key.
  // "Activity code" → 'req' (reused for the activity code in TOC PDFs)
  // "Activity Description" / "Item Description" / "Item" → 'item'
  // Unrecognised headers (Quantity, Area, …) → null (ignored)
  const classifyHdr = (t) => {
    if (t.includes('site'))                                              return 'site';
    if (t.includes('activity') && t.includes('code'))                   return 'req';
    if (t.includes('activity') || t.includes('descript') ||
        t.includes('item'))                                              return 'item';
    if (t.includes('request'))                                          return 'req';
    if (t.includes('facing'))                                           return 'facing';
    return null;
  };

  const headerMap = rows[hdrIdx].map(h => ({ x: h.x, key: classifyHdr(h.str.toLowerCase()) }));

  // Extract data rows: each cell is assigned to its nearest header by x-distance,
  // then kept only if that header has a recognised key.
  const dataRows = [];
  for (let i = hdrIdx + 1; i < rows.length; i++) {
    if (!rows[i].length) continue;
    const cells = { req: [], site: [], facing: [], item: [] };

    for (const cell of rows[i]) {
      const nearestHdr = headerMap.reduce((best, h) =>
        Math.abs(h.x - cell.x) < Math.abs(best.x - cell.x) ? h : best
      );
      if (nearestHdr.key) cells[nearestHdr.key].push(cell.str);
    }

    const row = {
      pos:     dataRows.length,
      request: normalizeStr(cells.req.join(' ')),
      siteId:  normalizeStr(cells.site.join(' ')),
      facing:  normalizeStr(cells.facing.join(' ')),
      item:    normalizeStr(cells.item.join(' '))
    };
    if (row.siteId || row.request) dataRows.push(row);
  }
  return dataRows;
}

// ---------------------------------------------------------------------------
// Build folder data map
// Every sub-folder is numbered (1, 2, 3…) — FAC and TOC alike.
// Excel attachment preferred, PDF (Completion Certificate) accepted.
// Returns: Map<number, { type:'excel'|'pdf', fileName, data:Uint8Array }>
// ---------------------------------------------------------------------------
async function buildFolderDataMap(allFiles) {
  // Group uploaded files by sub-folder name
  const bySubFolder = new Map();
  for (const file of allFiles) {
    // Only files inside a numbered sub-folder count (root/<n>/file). Loose files
    // in the root (e.g. "Not in sub-1.xlsx") and non-numbered sub-folders
    // (e.g. "New folder") are ignored, so they can't hijack a folder number.
    const subName = mailSubFolder(file);
    if (subName == null) continue;
    if (!bySubFolder.has(subName)) bySubFolder.set(subName, []);
    bySubFolder.get(subName).push(file);
  }

  const dataMap = new Map();

  for (const [subName, files] of bySubFolder) {
    const fn = normalizeFolderNumber(subName);
    if (fn == null || dataMap.has(fn)) continue;

    // Direct Excel file
    const xlFile = files.find(f => EXCEL_EXT.test(f.name));
    if (xlFile) {
      const buf = await xlFile.arrayBuffer();
      dataMap.set(fn, { type: 'excel', fileName: xlFile.name, data: new Uint8Array(buf) });
      continue;
    }
    // Direct PDF file
    const pdfFile = files.find(f => PDF_EXT.test(f.name));
    if (pdfFile) {
      const buf = await pdfFile.arrayBuffer();
      dataMap.set(fn, { type: 'pdf', fileName: pdfFile.name, data: new Uint8Array(buf) });
      continue;
    }
    // .msg → extract Excel, else PDF attachment
    const msgFile = files.find(f => /\.msg$/i.test(f.name));
    if (msgFile) {
      const r = await extractFromMsg(msgFile, EXCEL_EXT);
      if (r) { dataMap.set(fn, { type: 'excel', ...r }); continue; }
      const p = await extractFromMsg(msgFile, PDF_EXT);
      if (p) { dataMap.set(fn, { type: 'pdf', ...p }); continue; }
    }
    // .eml → extract Excel, else PDF attachment
    const emlFile = files.find(f => /\.eml$/i.test(f.name));
    if (emlFile) {
      const r = await extractFromEml(emlFile, EXCEL_EXT);
      if (r) { dataMap.set(fn, { type: 'excel', ...r }); continue; }
      const p = await extractFromEml(emlFile, PDF_EXT);
      if (p) { dataMap.set(fn, { type: 'pdf', ...p }); continue; }
    }
  }

  return dataMap;
}

// ---------------------------------------------------------------------------
// File Picking — TSR File
// ---------------------------------------------------------------------------
el('tsrval-btn-tsr').addEventListener('click', () => el('tsrval-input-tsr').click());

el('tsrval-input-tsr').addEventListener('change', async (e) => {
  const file = e.target.files[0];
  if (!file) return;
  clearError();
  showProgress('tsrval-tsr-progress', true);
  el('tsrval-tsr-filename').textContent = 'Reading…';
  try {
    const data = await file.arrayBuffer();
    _tsrWorkbook = XLSX.read(data, { type: 'array', cellDates: true });
    el('tsrval-tsr-filename').textContent = file.name;
    el('tsrval-card-tsr').classList.add('loaded');
  } catch (err) {
    showError('Failed to open TSR file: ' + err.message);
    _tsrWorkbook = null;
    el('tsrval-tsr-filename').textContent = 'No file selected';
    el('tsrval-card-tsr').classList.remove('loaded');
  }
  showProgress('tsrval-tsr-progress', false);
  checkReady();
});

// ---------------------------------------------------------------------------
// File Picking — Master Tracking (optional, fills blank Distance)
// ---------------------------------------------------------------------------
el('tsrval-btn-trk').addEventListener('click', () => el('tsrval-input-trk').click());

el('tsrval-input-trk').addEventListener('change', async (e) => {
  const file = e.target.files[0];
  if (!file) return;
  clearError();
  showProgress('tsrval-trk-progress', true);
  el('tsrval-trk-filename').textContent = 'Reading…';
  try {
    const data = await file.arrayBuffer();
    _trackingRows = readTrackingDistances(XLSX.read(data, { type: 'array', cellDates: true }));
    el('tsrval-trk-filename').textContent =
      file.name + ' (' + _trackingRows.length + ' rows with a Distance)';
    el('tsrval-card-trk').classList.add('loaded');
  } catch (err) {
    showError('Failed to read tracking file: ' + err.message);
    _trackingRows = null;
    el('tsrval-trk-filename').textContent = 'Fills blank Distance for the quantity check';
    el('tsrval-card-trk').classList.remove('loaded');
  }
  showProgress('tsrval-trk-progress', false);
});

// ---------------------------------------------------------------------------
// File Picking — TSR Mails Folder
// ---------------------------------------------------------------------------
el('tsrval-btn-folder').addEventListener('click', () => el('tsrval-input-folder').click());

el('tsrval-input-folder').addEventListener('change', (e) => loadFolderFiles(Array.from(e.target.files)));

// A folder dragged onto the card arrives from the shared drag-drop handler in
// index.html, which rebuilds webkitRelativePath for every file it walks.
el('tsrval-input-folder').addEventListener('folderdrop', (e) => loadFolderFiles(e.detail));

function loadFolderFiles(files) {
  if (!files.length) return;
  clearError();
  showProgress('tsrval-folder-progress', true);
  setTimeout(() => {
    _folderFiles = files;
    const rootFolder  = files[0].webkitRelativePath.split('/')[0];
    const interesting = files.filter(f => /\.(xlsx|xls|xlsb|msg|eml|pdf)$/i.test(f.name)).length;
    el('tsrval-folder-filename').textContent =
      rootFolder + '  (' + interesting + ' mail/Excel/PDF file' +
      (interesting !== 1 ? 's' : '') + ' across ' + files.length + ' total)';
    el('tsrval-card-folder').classList.add('loaded');
    showProgress('tsrval-folder-progress', false);
    checkReady();
  }, 50);
}

// ---------------------------------------------------------------------------
// Inputs
// ---------------------------------------------------------------------------
el('tsrval-sub-number').addEventListener('input', checkReady);

// ---------------------------------------------------------------------------
// Validate Button
// ---------------------------------------------------------------------------
el('tsrval-btn-analyze').addEventListener('click', async () => {
  clearError();
  el('tsrval-loading').style.display = 'flex';
  el('tsrval-results').style.display = 'none';
  await new Promise(r => setTimeout(r, 50));
  try {
    await runValidation();
  } catch (err) {
    showError(err.message || 'An unexpected error occurred.');
  } finally {
    el('tsrval-loading').style.display = 'none';
  }
});

// ---------------------------------------------------------------------------
// Core Validation
// ---------------------------------------------------------------------------
async function runValidation() {
  const subNum = parseInt(el('tsrval-sub-number').value.trim(), 10);
  if (isNaN(subNum)) throw new Error('Please enter a valid submission number.');


  // ── 1. Parse TSR sheet ─────────────────────────────────────────────────────
  const tsrSheet = _tsrWorkbook.Sheets['PO Break Down- Contractor & Acc'];
  if (!tsrSheet) {
    const available = Object.keys(_tsrWorkbook.Sheets).join(', ');
    throw new Error('Sheet "PO Break Down- Contractor & Acc" not found. Available: ' + available);
  }

  const tsrRows = XLSX.utils.sheet_to_json(tsrSheet, { header: 1, defval: null });

  // Find column header row: must contain BOTH "item description" AND "site id"
  let hdrIdx = -1;
  for (let i = 0; i < tsrRows.length; i++) {
    const row = tsrRows[i];
    if (!row) continue;
    let hasItem = false, hasSite = false;
    for (const c of row) {
      if (!c || c instanceof Date) continue;
      const h = c.toString().toLowerCase().trim();
      if (h.includes('item description')) hasItem = true;
      if (h.includes('site id') || h === 'site_id' || h.includes('site_id')) hasSite = true;
    }
    if (hasItem && hasSite) { hdrIdx = i; break; }
  }
  if (hdrIdx < 0) throw new Error(
    'Cannot find column header row (needs both "Item Description" and "Site ID" in same row).'
  );

  const tsrHeader = tsrRows[hdrIdx];

  // Detect columns
  let colSiteId = -1, colFacing = -1, colItemDesc = -1, colCert = -1;
  let colSub = -1, colComments = -1, colConStatus = -1;
  let colDistance = -1, colQty = -1, colPrice = -1, colTotal = -1;

  for (let c = 0; c < tsrHeader.length; c++) {
    const raw = tsrHeader[c];
    if (raw == null || raw instanceof Date) continue;
    const h = raw.toString().trim().toLowerCase();
    if (colDistance  < 0 && h.includes('distance'))                                          colDistance  = c;
    if (colQty       < 0 && (h === 'qty' || h === 'quantity' || h === 'qty.'))               colQty       = c;
    if (colPrice     < 0 && h.includes('unit price'))                                        colPrice     = c;
    if (colTotal     < 0 && h.includes('total value'))                                       colTotal     = c;
    if (colSiteId    < 0 && (h === 'site id' || h === 'site_id' || h.includes('site id')))  colSiteId    = c;
    if (colFacing    < 0 && h.includes('facing'))                                            colFacing    = c;
    if (colItemDesc  < 0 && h.includes('item description'))                                  colItemDesc  = c;
    if (colCert      < 0 && h.includes('certificate'))                                       colCert      = c;
    if (colComments  < 0 && h.includes('contractor') && h.includes('comment'))              colComments  = c;
    if (colConStatus < 0 && h.includes('contractor') && h.includes('status'))               colConStatus = c;
    if (colSub < 0 && !h.includes('date') && (
        h.includes('submission') ||
        (h.includes('sub') && (h.includes('#') || h.includes('no') || h.includes('num')))
    )) colSub = c;
  }

  if (colSiteId    < 0) colSiteId    = 7;
  if (colFacing    < 0) colFacing    = 9;
  if (colItemDesc  < 0) colItemDesc  = 13;
  if (colCert      < 0) colCert      = 20;
  if (colConStatus < 0) colConStatus = 21;  // V
  if (colSub       < 0) colSub       = 22;  // W
  if (colComments  < 0) colComments  = 24;  // Y

  const colInfo = [
    'Header row: '  + (hdrIdx + 1),
    'Site ID: '     + colIndexToLetter(colSiteId),
    'Facing #: '    + colIndexToLetter(colFacing),
    'Item Desc: '   + colIndexToLetter(colItemDesc),
    'Cert #: '      + colIndexToLetter(colCert),
    'Con.Status: '  + colIndexToLetter(colConStatus),
    'Sub #: '       + colIndexToLetter(colSub),
    'Comments: '    + colIndexToLetter(colComments),
    'Distance: '    + (colDistance >= 0 ? colIndexToLetter(colDistance) : 'not found'),
    'Qty: '         + (colQty      >= 0 ? colIndexToLetter(colQty)      : 'not found')
  ].join(' | ');

  // ── 2. Filter rows for this submission ─────────────────────────────────────
  const filteredRows = [];
  for (let i = hdrIdx + 1; i < tsrRows.length; i++) {
    const row = tsrRows[i];
    if (!row || row.every(c => c == null || c === '' || (c instanceof Date && isNaN(c)))) continue;
    if (extractNumber(row[colSub]) !== subNum) continue;

    const rawComment  = normalizeStr(row[colComments]);
    const conStatus   = normalizeStr(row[colConStatus]).toUpperCase().trim();
    const isToc       = conStatus === 'TOC';

    // Folder key is the plain folder number in the comment, for FAC and TOC rows alike
    const folderKey = normalizeFolderNumber(rawComment);

    const qty      = colQty      >= 0 ? toNumber(row[colQty]) : 0;
    const base = {
      siteId:   normalizeStr(row[colSiteId]),
      facing:   normalizeStr(row[colFacing]),
      itemDesc: normalizeStr(row[colItemDesc]),
      cert:     normalizeStr(row[colCert])
    };

    // Distance: PO Break Down cell → master tracking → Total Value ÷ Unit Price
    let distance = colDistance >= 0 ? normalizeStr(row[colDistance]) : '';
    let factor = 1.0, distSource = 'PO Break Down';
    if (!isBlankVal(distance)) {
      factor = distanceFactor(distance);
    } else {
      distance = '';
      const trk = lookupTrackingDistance(base);
      if (trk) {
        distance = trk.distance; factor = distanceFactor(trk.distance); distSource = trk.source;
      } else {
        const price = colPrice >= 0 ? toNumber(row[colPrice]) : 0;
        const total = colTotal >= 0 ? toNumber(row[colTotal]) : 0;
        const ratio = price && qty ? total / (price * qty) : 0;
        const band  = Object.entries(DISTANCE_MULTIPLIERS).find(([, f]) => Math.abs(f - ratio) < 0.005);
        if (band) {
          factor = band[1]; distSource = 'Total Value ÷ (Unit Price × Qty) = ' + band[1];
        } else {
          distSource = 'Not found — factor 1.0 used' +
            (_trackingRows ? '' : ' (upload the master tracking to look it up)');
        }
      }
    }

    filteredRows.push({
      tsrExcelRow: i + 1,
      ...base,
      qty, distance, factor, distSource,
      distMissing: colDistance < 0 || distSource !== 'PO Break Down',
      actualQty:   qty * factor,
      isToc,
      folderKey,
      rawComment
    });
  }

  if (filteredRows.length === 0) {
    const sample = [];
    for (let i = hdrIdx + 1; i < Math.min(hdrIdx + 50, tsrRows.length); i++) {
      const v = (tsrRows[i] || [])[colSub];
      if (v != null && !(v instanceof Date) && v !== '') {
        const s = String(v);
        if (!sample.includes(s)) { sample.push(s); if (sample.length >= 5) break; }
      }
    }
    const hint = sample.length
      ? 'Column ' + colIndexToLetter(colSub) + ' sample: ' + sample.join(', ') + '.'
      : 'Column ' + colIndexToLetter(colSub) + ' appears empty near the header.';
    throw new Error(
      'No rows found for Submission #' + subNum + '. ' + hint +
      ''
    );
  }

  // ── 3. Extract attachments from mail files ─────────────────────────────────
  setLoadingText('Extracting attachments from mail files…');
  const folderDataMap = await buildFolderDataMap(_folderFiles);

  // ── 4. Group TSR rows by folder key ───────────────────────────────────────
  const groups = new Map();
  for (const row of filteredRows) {
    const key = row.folderKey;  // folder number, null if unknown
    if (!groups.has(key)) groups.set(key, []);
    groups.get(key).push(row);
  }

  // ── 5. Validate each group ─────────────────────────────────────────────────
  setLoadingText('Validating submission…');
  const folderResults = [];

  const sortedKeys = [...groups.keys()].sort((a, b) => {
    if (a == null) return 1; if (b == null) return -1;
    return a - b;
  });

  for (const folderKey of sortedKeys) {
    const groupRows = groups.get(folderKey);
    // TOC badge only — a TOC folder is routed and validated like any other folder
    const isTocGroup = groupRows.some(r => r.isToc);

    // Handle unknown folder key (null)
    if (folderKey == null) {
      folderResults.push({
        folderKey: null, isToc: false, fileName: null,
        globalError: 'Folder number could not be determined from Contractor Comments',
        rows: groupRows.map(r => ({
          ...r, status: 'error',
          issues: ['No folder number in Contractor Comments: "' + r.rawComment + '"'],
          excelPos: null
        }))
      });
      continue;
    }

    // Retrieve folder data
    const folderData = folderDataMap.get(folderKey);
    if (!folderData) {
      const inFolder = _folderFiles.filter(f => {
        const sub = mailSubFolder(f);
        return sub != null && normalizeFolderNumber(sub) === folderKey;
      });
      const found = inFolder.length
        ? 'Files found: ' + inFolder.map(f => f.name).join(', ')
        : 'No files found in that sub-folder.';
      folderResults.push({
        folderKey, isToc: isTocGroup, fileName: null,
        globalError:
          'Could not extract Excel or PDF' +
          ' from folder "' + folderKey + '". ' + found +
          ' (supports direct file, Outlook .msg, or .eml)',
        rows: groupRows.map(r => ({
          ...r, status: 'error',
          issues: ['No Excel/PDF data for folder "' + folderKey + '"'],
          excelPos: null
        }))
      });
      continue;
    }

    // Parse the attachment into data rows
    let dataRows;
    try {
      if (folderData.type === 'pdf') {
        setLoadingText('Parsing PDF for ' + folderKey + '…');
        dataRows = await parsePdfToDataRows(folderData.data);
      } else {
        // Excel
        const wb  = XLSX.read(folderData.data, { type: 'array', cellDates: false });
        const ws  = wb.Sheets[wb.SheetNames[0]];
        const raw = XLSX.utils.sheet_to_json(ws, { header: 1, defval: null });
        let exHdrIdx = 0;
        for (let i = 0; i < Math.min(raw.length, 20); i++) {
          if (raw[i].some(c => c && c.toString().toLowerCase().includes('request'))) {
            exHdrIdx = i; break;
          }
        }
        const exHdr = raw[exHdrIdx];
        let cReq = -1, cSite = -1, cFacing = -1, cItem = -1;
        for (let c = 0; c < exHdr.length; c++) {
          const h = (exHdr[c] ?? '').toString().trim().toLowerCase();
          if (cReq    < 0 && h.includes('request'))                                                cReq    = c;
          if (cSite   < 0 && (h.includes('site_id') || h.includes('site id') || h === 'site_id')) cSite   = c;
          if (cFacing < 0 && h.includes('facing'))                                                 cFacing = c;
          if (cItem   < 0 && h.includes('item') && h.includes('desc'))                            cItem   = c;
        }
        if (cReq    < 0) cReq    = 0;
        if (cSite   < 0) cSite   = 1;
        if (cFacing < 0) cFacing = 2;
        if (cItem   < 0) cItem   = 4;
        dataRows = raw.slice(exHdrIdx + 1)
          .map((row, idx) => ({
            pos:     idx,
            request: normalizeStr(row[cReq]),
            siteId:  normalizeStr(row[cSite]),
            facing:  normalizeStr(row[cFacing]),
            item:    normalizeStr(row[cItem])
          }))
          .filter(r => r.request !== '' || r.siteId !== '');
      }
    } catch (err) {
      folderResults.push({
        folderKey, isToc: isTocGroup, fileName: folderData.fileName,
        globalError: 'Failed to parse ' + folderData.type.toUpperCase() + ': ' + err.message,
        rows: groupRows.map(r => ({
          ...r, status: 'error',
          issues: ['Parse error: ' + err.message], excelPos: null
        }))
      });
      continue;
    }

    // ── Phase 1: Match each row ───────────────────────────────────────────────
    //
    // Excel attachments: key = Site ID + Facing # + Item code prefix
    //   e.g.  "4710 || HD4770 || TX04"
    //
    // PDF attachments (TOC folders AND numbered folders holding a Completion
    // Certificate): matched on Site ID + Activity code. The PDF Site ID cell may
    // be a single site ("5227") or an MW-link pair ("D7677 - 4637"), so sites are
    // compared token-wise against the TSR Site ID / Facing #. No Certificate #
    // check — the certificate PDF carries no Request #.
    //   TSR "EX01 - Site Visit" → itemMatchKey → "EX01"
    //   PDF "EX.01"             → normalizeActivityCode → "EX01"  ← same code
    const isPdfGroup = folderData.type === 'pdf';

    // Excel: pair every TSR row with its own mail row before checking anything.
    // The same Site + Facing + item can appear several times in one mail (e.g.
    // a hub site's TX16 for several links), each with its own Request #, so:
    //   pass 1 — same Site + Facing + item AND Request # = Certificate #
    //   pass 2 — same Site + Facing + item (Certificate # mismatch)
    //   pass 3 — same Site + item, Facing differs (Facing mismatch)
    // Each mail row is used once, so two TSR rows never share a mail line.
    const excelPair = new Map();   // tsrRow → { row, exact }
    const pairedBy  = new Map();   // mail row pos → tsrRow it was given to
    if (!isPdfGroup) {
      const siteOf = r => normalizeLower(r.siteId);
      const codeOf = r => itemMatchKey(r.item);
      const passes = [
        (t, r) => normalizeLower(r.facing) === normalizeLower(t.facing) &&
                  normalizeLower(r.request) === normalizeLower(t.cert),
        (t, r) => normalizeLower(r.facing) === normalizeLower(t.facing),
        (t, r) => normalizeLower(r.request) === normalizeLower(t.cert),
        ()     => true
      ];
      passes.forEach((ok, pass) => {
        for (const t of groupRows) {
          if (excelPair.has(t)) continue;
          const r = dataRows.find(r => !pairedBy.has(r.pos) &&
            siteOf(r) === normalizeLower(t.siteId) && codeOf(r) === itemMatchKey(t.itemDesc) && ok(t, r));
          if (r) { excelPair.set(t, { row: r, exact: pass < 2 }); pairedBy.set(r.pos, t); }
        }
      });
    }

    const validatedRows = [];
    for (const tsrRow of groupRows) {
      const issues = [];
      let status   = 'pass';
      let matchPos = null;

      let matched = null;
      if (isPdfGroup) {
        // Pick the PDF line whose activity code matches; among lines with the
        // same code standing, the best site match wins.
        const codeKey = itemMatchKey(tsrRow.itemDesc);   // e.g. "EX01", "TX03"
        let best = null, bestScore = -1;
        for (const r of dataRows) {
          const m = siteMatchLevel(tsrRow, r);
          if (!m.level) continue;
          const codeOk = pdfItemKey(r) === codeKey;
          // Activity code is the primary check: a code match outranks a better
          // site level, so the row is paired with the line it is really about.
          const score  = (codeOk ? 100 : 0) + m.level;
          if (score > bestScore) { bestScore = score; best = { row: r, ...m, codeOk }; }
        }
        if (best) {
          matchPos = best.row.pos;
          if (best.issue) { issues.push(best.issue); status = 'fail'; }
          if (best.codeOk) {
            matched = best.row;
          } else {
            issues.push(
              'Activity Code mismatch — TSR: "' + codeKey +
              '", PDF: "' + best.row.request + '" (read as: "' +
              pdfItemKey(best.row) + '") ' +
              'for Site ID "' + best.row.siteId + '"'
            );
            status = 'fail';
          }
        } else {
          issues.push(
            'Row not found in PDF — no match for ' +
            'Site ID "' + tsrRow.siteId + '"' +
            (tsrRow.facing ? ' / Facing "' + tsrRow.facing + '"' : '') +
            ' + Activity Code "' + codeKey + '" ' +
            '(from TSR item: "' + tsrRow.itemDesc + '")'
          );
          status = 'fail';
        }
      } else {
        const pair = excelPair.get(tsrRow);
        matched = pair && pair.exact ? pair.row : null;
      }

      if (!isPdfGroup) {
        if (!matched) {
          // Excel fallback: paired by Site ID + Item prefix only (Facing differs)
          const pair    = excelPair.get(tsrRow);
          const partial = pair ? pair.row : null;
          // Every mail row for this Site + item already belongs to another TSR row
          const taken = partial ? [] : dataRows.filter(r =>
            normalizeLower(r.siteId) === normalizeLower(tsrRow.siteId) &&
            itemMatchKey(r.item)     === itemMatchKey(tsrRow.itemDesc));
          if (partial) {
            issues.push('Facing # mismatch — TSR: "' + tsrRow.facing + '", file: "' + partial.facing + '"');
            if (normalizeLower(partial.request) !== normalizeLower(tsrRow.cert))
              issues.push('Certificate # mismatch — TSR: "' + tsrRow.cert + '", file (Request #): "' + partial.request + '"');
            matchPos = partial.pos;
          } else if (taken.length) {
            issues.push(
              'Duplicate — the file has ' + taken.length + ' row' + (taken.length !== 1 ? 's' : '') +
              ' for Site ID "' + tsrRow.siteId + '" + Item "' + itemMatchKey(tsrRow.itemDesc) +
              '" and ' + (taken.length !== 1 ? 'they are' : 'it is') + ' already matched to TSR row ' +
              taken.map(r => pairedBy.get(r.pos).tsrExcelRow).join(', ')
            );
          } else {
            issues.push(
              'Row not found — no match for ' +
              'Site ID "' + tsrRow.siteId + '" + ' +
              'Facing "' + (tsrRow.facing || '(blank)') + '" + ' +
              'Item "' + tsrRow.itemDesc + '"'
            );
          }
          status = 'fail';
        } else {
          matchPos = matched.pos;
          // Certificate # only checked for Excel attachments — a PDF has no Request #
          if (normalizeLower(matched.request) !== normalizeLower(tsrRow.cert)) {
            issues.push('Certificate # mismatch — TSR: "' + tsrRow.cert +
              '", file (Request #): "' + matched.request + '"');
            status = 'fail';
          }
        }
      }
      validatedRows.push({ ...tsrRow, status, issues, excelPos: matchPos });
    }

    // ── Phase 2: Bidirectional order check ────────────────────────────────────
    for (let i = 0; i < validatedRows.length; i++) {
      const posI = validatedRows[i].excelPos;
      if (posI === null) continue;

      for (let j = i + 1; j < validatedRows.length; j++) {
        const posJ = validatedRows[j].excelPos;
        if (posJ === null) continue;
        if (posJ < posI) {
          const ref = validatedRows[j].siteId + ' / ' + itemMatchKey(validatedRows[j].itemDesc);
          if (!validatedRows[i].issues.some(x => x.startsWith('Order error'))) {
            validatedRows[i].issues.push(
              'Order error — in the file this item (pos ' + (posI + 1) + ') comes ' +
              'after "' + ref + '" (pos ' + (posJ + 1) + '), but in the TSR it appears before it.'
            );
            validatedRows[i].status = 'fail';
          }
          break;
        }
      }
      for (let j = i - 1; j >= 0; j--) {
        const posJ = validatedRows[j].excelPos;
        if (posJ === null) continue;
        if (posJ > posI) {
          const ref = validatedRows[j].siteId + ' / ' + itemMatchKey(validatedRows[j].itemDesc);
          if (!validatedRows[i].issues.some(x => x.startsWith('Order error'))) {
            validatedRows[i].issues.push(
              'Order error — in the file this item (pos ' + (posI + 1) + ') comes ' +
              'before "' + ref + '" (pos ' + (posJ + 1) + '), but in the TSR it appears after it.'
            );
            validatedRows[i].status = 'fail';
          }
          break;
        }
      }
    }

    folderResults.push({
      folderKey, isToc: isTocGroup, isPdf: isPdfGroup,
      fileName: folderData.fileName,
      globalError: null, rows: validatedRows
    });
  }

  // ── 6. Quantity check ──────────────────────────────────────────────────────
  // Actual qty sent per item (PO Break Down Qty × distance factor), summed for
  // this submission, must fit in the item's Remaining qty on "Request Form - VF".
  const qtyCheck = buildQtyCheck(filteredRows, colQty, colDistance);

  // ── 7. Render ──────────────────────────────────────────────────────────────
  renderResults(subNum, filteredRows.length, folderResults, colInfo, qtyCheck);
}

// One Quantity Check line: TSR item f (or null) + this submission's rows it (or undefined)
function qtyLine(key, it, f) {
  const sentRows  = it ? it.rows : [];
  const sent      = it ? it.sent : 0;
  const remaining = f ? f.remaining : null;
  const balance   = f ? remaining - sent : null;
  const price     = f ? f.price : 0;
  let status = it ? 'pass' : 'idle', issue = '';
  if (it && !f) {
    status = 'fail'; issue = 'Item not found on "Request Form - VF"';
  } else if (it && balance < -1e-6) {
    status = 'fail'; issue = 'Exceeds remaining by ' + fmtQty(-balance);
  }
  const unknown = sentRows.filter(r => r.distMissing && !r.distance && !/^Total Value/.test(r.distSource)).length;
  if (unknown) issue = (issue ? issue + ' · ' : '') +
    unknown + ' row' + (unknown > 1 ? 's' : '') + ' with unknown distance (factor 1.0 used)';
  return {
    key, desc: it ? it.desc : f.desc, formDesc: f ? f.desc : '',
    rows: sentRows, rawQty: sentRows.reduce((s, r) => s + r.qty, 0), sent,
    tsrQty: f ? f.tsrQty : null, remaining, balance, price,
    sentValue: sent * price, balanceValue: balance == null ? null : balance * price,
    status, issue
  };
}

function buildQtyCheck(rows, colQty, colDistance) {
  if (colQty < 0) return { error: 'No "Qty" column found in "PO Break Down- Contractor & Acc" — quantity check skipped.' };
  const form = readRequestForm(_tsrWorkbook);
  if (form.error) return { error: form.error + ' Quantity check skipped.' };

  const byItem = new Map();   // item key → summary
  for (const r of rows) {
    const key = itemMatchKey(r.itemDesc);
    if (!byItem.has(key)) byItem.set(key, { key, desc: r.itemDesc, rows: [], sent: 0 });
    const it = byItem.get(key);
    it.rows.push(r);
    it.sent += r.actualQty;
  }
  // Every TSR item in Request Form order (catalogue lines with no TSR qty and
  // no remaining are skipped unless sent), then sent items missing from the form
  const items = [];
  for (const [key, f] of form.items) {
    const it = byItem.get(key);
    if (!it && !f.tsrQty && Math.abs(f.remaining) < 1e-9) continue;
    items.push(qtyLine(key, it, f));
  }
  for (const [key, it] of byItem) if (!form.items.has(key)) items.push(qtyLine(key, it, null));

  return {
    items,
    distRows: rows.filter(r => r.distMissing),
    note: 'Request Form - VF: header row ' + form.headerRow +
          ', Remaining column ' + colIndexToLetter(form.colRem) +
          (form.colQty   >= 0 ? ', Qty column ' + colIndexToLetter(form.colQty) : ', no Qty column') +
          (form.colPrice >= 0 ? ', Unit Price column ' + colIndexToLetter(form.colPrice) : ', no Unit Price column') +
          (colDistance < 0 ? ' | No Distance column on PO Break Down — every row looked up' : '') +
          (_trackingRows ? ' | Master tracking loaded (' + _trackingRows.length + ' rows with a Distance)'
                         : ' | Master tracking not loaded')
  };
}

// ---------------------------------------------------------------------------
// Render Results
// ---------------------------------------------------------------------------
el('tsrval-folder-results').addEventListener('click', e => {
  const btn = e.target.closest('[data-expand]');
  if (!btn) return;
  const open = btn.dataset.expand === 'open';
  el('tsrval-folder-results').querySelectorAll('details.tsrval-folder-section')
    .forEach(d => { d.open = open; });
});

function fmtMoney(n) {
  return n == null ? '&mdash;'
    : Number(n).toLocaleString('en-US', { minimumFractionDigits: 2, maximumFractionDigits: 2 });
}

function renderQtyCheck(qc) {
  if (qc.error) return `<div class="tsrval-global-error">&#9888; ${escHtml(qc.error)}</div>`;
  const failN = qc.items.filter(i => i.status === 'fail').length;
  const sentN = qc.items.filter(i => i.rows.length).length;
  const ok    = failN === 0;
  const sum   = f => qc.items.reduce((s, i) => s + (i[f] || 0), 0);
  const num   = (v, cls = '') => `<td class="tsrval-num${cls}">${v == null ? '&mdash;' : fmtQty(v)}</td>`;
  let html = `
    <details class="tsrval-folder-section tsrval-qty-section${ok ? ' tsrval-folder-ok' : ' tsrval-folder-fail'}"${ok ? '' : ' open'}>
      <summary class="tsrval-folder-header">
        <span class="tsrval-folder-title">&#128202; Quantity Check &mdash; <em>TSR balance after this submission</em></span>
        <span class="tsrval-folder-count">${sentN} sent of ${qc.items.length} TSR item${qc.items.length !== 1 ? 's' : ''}</span>
        <span class="tsrval-folder-badge ${ok ? 'tsrval-badge-pass' : 'tsrval-badge-fail'}">
          ${ok ? '&#10003; All Fit' : failN + ' issue' + (failN > 1 ? 's' : '')}
        </span>
      </summary>
      <div class="tsrval-col-info">&#8505;&nbsp;Sent qty = Qty &times; distance factor (0&ndash;100 km 1.0, 100&ndash;400 km 1.1, 400&ndash;800 km 1.2, &gt; 800 km 1.25), summed per item. Remaining is before this submission; Balance = Remaining &minus; Sent. ${escHtml(qc.note)}</div>
      <div class="table-wrapper">
        <table class="tsrval-table tsrval-qty-table">
          <thead><tr>
            <th>#</th><th>Item Description</th><th>TSR Qty</th><th>Remaining</th>
            <th>Rows</th><th>Qty</th><th>Sent (Actual)</th><th>Balance</th>
            <th>Unit Price</th><th>Sent Value</th><th>Balance Value</th><th>Status</th><th>Issues</th>
          </tr></thead>
          <tbody>`;
  qc.items.forEach((it, i) => {
    const badge = it.status === 'pass'
      ? '<span class="tsrval-badge tsrval-badge-pass">&#10003; Pass</span>'
      : it.status === 'fail'
        ? '<span class="tsrval-badge tsrval-badge-fail">&#10007; Fail</span>'
        : '<span class="tsrval-badge tsrval-badge-idle">Not sent</span>';
    const rowCls = it.status === 'pass' ? 'tsrval-row-pass' : it.status === 'fail' ? 'tsrval-row-fail' : 'tsrval-row-idle';
    const nameNote = it.formDesc && it.formDesc !== it.desc
      ? `<div class="tsrval-issue-item" style="color:#666">Request Form: ${escHtml(it.formDesc)}</div>` : '';
    const sent = it.rows.length > 0;
    html += `
            <tr class="${rowCls}">
              <td style="text-align:center">${i + 1}</td>
              <td class="tsrval-item-col">${escHtml(it.desc)}${nameNote}</td>
              ${num(it.tsrQty)}
              ${num(it.remaining)}
              <td style="text-align:center"${sent ? ` title="TSR rows ${it.rows.map(r => r.tsrExcelRow).join(', ')}"` : ''}>${sent ? it.rows.length : ''}</td>
              <td class="tsrval-num">${sent ? fmtQty(it.rawQty) : ''}</td>
              <td class="tsrval-num">${sent ? '<strong>' + fmtQty(it.sent) + '</strong>' : ''}</td>
              ${num(it.balance, it.balance != null && it.balance < -1e-6 ? ' tsrval-neg' : '')}
              <td class="tsrval-num">${it.price ? fmtMoney(it.price) : '&mdash;'}</td>
              <td class="tsrval-num">${sent && it.price ? fmtMoney(it.sentValue) : ''}</td>
              <td class="tsrval-num">${it.price ? fmtMoney(it.balanceValue) : '&mdash;'}</td>
              <td style="text-align:center">${badge}</td>
              <td class="tsrval-issues-col">${it.issue ? `<div class="tsrval-issue-item">&bull; ${escHtml(it.issue)}</div>` : ''}</td>
            </tr>`;
  });
  html += `
          </tbody>
          <tfoot><tr>
            <td></td><td>Total</td><td></td><td></td>
            <td style="text-align:center">${qc.items.reduce((s, i) => s + i.rows.length, 0)}</td>
            <td></td><td></td><td></td><td></td>
            <td class="tsrval-num">${fmtMoney(sum('sentValue'))}</td>
            <td class="tsrval-num">${fmtMoney(sum('balanceValue'))}</td>
            <td></td><td></td>
          </tr></tfoot>
        </table></div>`;

  // Rows whose Distance was blank on PO Break Down — where the factor came from
  if (qc.distRows.length) {
    html += `
      <div class="tsrval-col-info" style="margin-top:0.75rem">&#8505;&nbsp;${qc.distRows.length} row${qc.distRows.length !== 1 ? 's have' : ' has'} no Distance on PO Break Down &mdash; filled as below.</div>
      <div class="table-wrapper">
        <table class="tsrval-table">
          <thead><tr>
            <th>TSR Row</th><th>Site ID</th><th>Facing #</th><th>Item Description</th>
            <th>Qty</th><th>Distance used</th><th>Factor</th><th>Actual Qty</th><th>Source</th>
          </tr></thead>
          <tbody>`;
    for (const r of qc.distRows) {
      const unknown = /^Not found/.test(r.distSource);
      html += `
            <tr class="${unknown ? 'tsrval-row-fail' : 'tsrval-row-pass'}">
              <td style="text-align:center">${r.tsrExcelRow}</td>
              <td>${escHtml(r.siteId)}</td>
              <td>${escHtml(r.facing)}</td>
              <td class="tsrval-item-col">${escHtml(r.itemDesc)}</td>
              <td style="text-align:right">${fmtQty(r.qty)}</td>
              <td>${r.distance ? escHtml(r.distance) : '&mdash;'}</td>
              <td style="text-align:right">${r.factor}</td>
              <td style="text-align:right">${fmtQty(r.actualQty)}</td>
              <td class="tsrval-issues-col">${escHtml(r.distSource)}</td>
            </tr>`;
    }
    html += '</tbody></table></div>';
  }
  return html + '</details>';
}

function renderResults(subNum, totalRows, folderResults, colInfo, qtyCheck) {
  const allRows   = folderResults.flatMap(f => f.rows);
  const passCount = allRows.filter(r => r.status === 'pass').length;
  const failCount = allRows.filter(r => r.status !== 'pass').length;
  const qtyFail   = qtyCheck && qtyCheck.items ? qtyCheck.items.filter(i => i.status === 'fail').length : 0;
  const allOk     = failCount === 0 && qtyFail === 0;

  const summaryHtml = `
    <div class="tsrval-col-info">&#8505;&nbsp;${escHtml(colInfo)}</div>
    <div class="poc-stats-row tsrval-stats-row">
      <div class="poc-stat-box fin-stat-red">
        <span class="poc-stat-label">Submission #</span>
        <span class="poc-stat-value">${subNum}</span>
      </div>
      <div class="poc-stat-box poc-stat-total">
        <span class="poc-stat-label">Total Rows</span>
        <span class="poc-stat-value">${totalRows}</span>
      </div>
      <div class="poc-stat-box tsrval-stat-pass">
        <span class="poc-stat-label">Passed</span>
        <span class="poc-stat-value">${passCount}</span>
      </div>
      <div class="poc-stat-box tsrval-stat-fail">
        <span class="poc-stat-label">Failed</span>
        <span class="poc-stat-value">${failCount}</span>
      </div>
    </div>
    ${allOk
      ? '<div class="tsrval-all-ok">&#10003; All rows validated successfully.</div>'
      : '<div class="tsrval-has-errors">&#9888; ' +
        [failCount ? failCount + ' row issue' + (failCount > 1 ? 's' : '') : '',
         qtyFail ? qtyFail + ' quantity issue' + (qtyFail > 1 ? 's' : '') : ''].filter(Boolean).join(' and ') +
        ' found — review the details below before submitting.</div>'
    }
    ${qtyCheck ? renderQtyCheck(qtyCheck) : ''}`;

  let foldersHtml = '';
  for (const folder of folderResults) {
    const title    = folder.folderKey != null ? String(folder.folderKey) : 'Unknown Folder';
    const typeTag  = folder.isToc
      ? ' <span class="tsrval-toc-tag">TOC</span>'
      : (folder.isPdf ? ' <span class="tsrval-toc-tag">PDF</span>' : '');
    const filePart = folder.fileName ? ' &mdash; <em>' + escHtml(folder.fileName) + '</em>' : '';
    const passN    = folder.rows.filter(r => r.status === 'pass').length;
    const failN    = folder.rows.length - passN;
    const ok       = failN === 0;

    foldersHtml += `
      <details class="tsrval-folder-section${ok ? ' tsrval-folder-ok' : ' tsrval-folder-fail'}${folder.isToc ? ' tsrval-folder-toc' : ''}"${ok ? '' : ' open'}>
        <summary class="tsrval-folder-header">
          <span class="tsrval-folder-title">&#128193; ${escHtml(title)}${typeTag}${filePart}</span>
          <span class="tsrval-folder-count">${folder.rows.length} row${folder.rows.length !== 1 ? 's' : ''}</span>
          <span class="tsrval-folder-badge ${ok ? 'tsrval-badge-pass' : 'tsrval-badge-fail'}">
            ${ok ? '&#10003; All Pass' : failN + ' issue' + (failN > 1 ? 's' : '')}
          </span>
        </summary>`;

    if (folder.globalError)
      foldersHtml += `<div class="tsrval-global-error">&#9888; ${escHtml(folder.globalError)}</div>`;

    foldersHtml += `
        <div class="table-wrapper">
          <table class="tsrval-table">
            <thead><tr>
              <th>#</th><th>TSR Row</th><th>Site ID</th><th>Facing #</th>
              <th>Item Description</th><th>Certificate #</th><th>Status</th><th>Issues</th>
            </tr></thead>
            <tbody>`;

    folder.rows.forEach((row, i) => {
      const cls   = row.status === 'pass' ? 'tsrval-row-pass' : 'tsrval-row-fail';
      const badge = row.status === 'pass'
        ? '<span class="tsrval-badge tsrval-badge-pass">&#10003; Pass</span>'
        : '<span class="tsrval-badge tsrval-badge-fail">&#10007; Fail</span>';
      const issHtml = (row.issues || [])
        .map(s => `<div class="tsrval-issue-item">&bull; ${escHtml(s)}</div>`).join('');
      foldersHtml += `
              <tr class="${cls}">
                <td style="text-align:center">${i + 1}</td>
                <td style="text-align:center">${row.tsrExcelRow}</td>
                <td>${escHtml(row.siteId)}</td>
                <td>${escHtml(row.facing)}</td>
                <td class="tsrval-item-col">${escHtml(row.itemDesc)}</td>
                <td>${escHtml(row.cert)}</td>
                <td style="text-align:center">${badge}</td>
                <td class="tsrval-issues-col">${issHtml}</td>
              </tr>`;
    });

    foldersHtml += `</tbody></table></div></details>`;
  }

  el('tsrval-summary').innerHTML = summaryHtml;
  // Folders with issues start open, all-pass folders closed
  el('tsrval-folder-results').innerHTML = (folderResults.length > 1
    ? '<div class="tsrval-expand-bar">' +
        '<button type="button" class="acc-link-btn" data-expand="open">Expand all</button>' +
        '<button type="button" class="acc-link-btn" data-expand="close">Collapse all</button>' +
      '</div>'
    : '') + foldersHtml;
  el('tsrval-results').style.display = 'block';
  el('tsrval-results').scrollIntoView({ behavior: 'smooth' });
}

})();
