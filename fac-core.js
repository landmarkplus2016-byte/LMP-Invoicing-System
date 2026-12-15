// =============================================================================
// LMP Invoicing System — FAC Check core (no DOM wiring)
// Reads the acceptance team's FAC mails (.msg / .eml / .html), pulls every
// table row whose Acceptance Status is FAC, and checks each one against the
// Task Tracking file (Invoicing Track), the POC3 Tracking sheet and files
// downloaded from the tracking system ("My columns" files of the Acceptance
// role). Also fills those system files so the FACs can be uploaded back.
// Works in the browser (window.FACCore) and in Node (module.exports) for tests.
// =============================================================================
(function (root) {
'use strict';

// ---------------------------------------------------------------------------
// Small helpers
// ---------------------------------------------------------------------------
const str = v => v == null ? '' : String(v).replace(/[ ­​]/g, ' ').replace(/\s+/g, ' ').trim();
const fold = v => str(v).toLowerCase();

// Site ID key: "U3844" → "U3844", 3688 → "3688", "0568" → "568", "K0101 " → "K0101"
function siteKey(v) {
  if (v == null || v === '') return '';
  if (typeof v === 'number') return String(Math.round(v));
  const s = str(v).toUpperCase().replace(/[\s­]/g, '').replace(/\.0+$/, '');
  return /^\d+$/.test(s) ? String(parseInt(s, 10)) : s;
}
const BLANK_FACING = new Set(['', 'NA', 'N/A', 'NONE', '-', '0']);

// Catalogue code of a line item / mail action: "TX05 - MW Link XPIC 2+0" → "TX05".
// Only the "AB12 -" form counts, so "XPIC2+0" or "IP-EXP" give no code.
function itemCode(v) {
  const m = str(v).match(/^([A-Za-z]{2})\s*(\d{2})\s*(?:-|$)/);
  return m ? m[1].toUpperCase() + m[2] : '';
}

const isFac = v => fold(v) === 'fac';
const isCancelled = v => fold(v) === 'cancelled';

// Excel serial / Date / "dd-MMM-yy" → "YYYY-MM-DD" (or '')
function isoDate(v) {
  if (v == null || v === '') return '';
  if (v instanceof Date && !isNaN(v)) {
    return v.getFullYear() + '-' + String(v.getMonth() + 1).padStart(2, '0') + '-' + String(v.getDate()).padStart(2, '0');
  }
  if (typeof v === 'number') {
    const d = new Date(Math.round((v - 25569) * 86400000));
    return d.getUTCFullYear() + '-' + String(d.getUTCMonth() + 1).padStart(2, '0') + '-' + String(d.getUTCDate()).padStart(2, '0');
  }
  const d = new Date(str(v));
  return isNaN(d) ? str(v) : isoDate(d);
}
function serialOf(iso) {
  const m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(iso || '');
  return m ? Date.UTC(+m[1], +m[2] - 1, +m[3]) / 86400000 + 25569 : null;
}

// ---------------------------------------------------------------------------
// Compressed RTF (LZFu, MS-OXRTFCP) → RTF bytes
// ---------------------------------------------------------------------------
const RTF_PREBUF = '{\\rtf1\\ansi\\mac\\deff0\\deftab720{\\fonttbl;}{\\f0\\fnil \\froman \\fswiss \\fmodern \\fscript \\fdecor MS Sans SerifSymbolArialTimes New RomanCourier{\\colortbl\\red0\\green0\\blue0\r\n\\par \\pard\\plain\\f0\\fs20\\b\\i\\u\\tab\\tx';

function decompressRtf(buf) {
  const src = buf instanceof Uint8Array ? buf : new Uint8Array(buf);
  const dv = new DataView(src.buffer, src.byteOffset, src.byteLength);
  const compSize = dv.getUint32(0, true), rawSize = dv.getUint32(4, true), type = dv.getUint32(8, true);
  if (type === 0x414c454d) return src.slice(16, 16 + rawSize);            // 'MELA' = not compressed
  if (type !== 0x75465a4c) throw new Error('Unknown RTF compression');     // 'LZFu'
  const dict = new Uint8Array(4096);
  for (let i = 0; i < RTF_PREBUF.length; i++) dict[i] = RTF_PREBUF.charCodeAt(i);
  let wp = RTF_PREBUF.length;
  const out = new Uint8Array(rawSize + 16);
  let o = 0, p = 16;
  const end = Math.min(src.length, compSize + 4);
  outer:
  while (p < end) {
    const ctrl = src[p++];
    for (let bit = 0; bit < 8 && p < end; bit++) {
      if (ctrl & (1 << bit)) {
        const word = (src[p] << 8) | src[p + 1]; p += 2;
        const off = word >> 4, len = (word & 0xf) + 2;
        if (off === wp) break outer;
        for (let i = 0; i < len; i++) {
          const b = dict[(off + i) & 0xfff];
          if (o < out.length) out[o++] = b;
          dict[wp] = b; wp = (wp + 1) & 0xfff;
        }
      } else {
        const b = src[p++];
        if (o < out.length) out[o++] = b;
        dict[wp] = b; wp = (wp + 1) & 0xfff;
      }
    }
  }
  return out.slice(0, Math.min(o, rawSize));
}

// ---------------------------------------------------------------------------
// HTML encapsulated in RTF (\fromhtml, MS-OXRTFEX) → HTML string
// ---------------------------------------------------------------------------
function rtfToHtml(bytes) {
  const b = bytes instanceof Uint8Array ? bytes : new Uint8Array(bytes);
  let cp = 1252;
  const head = String.fromCharCode.apply(null, b.subarray(0, Math.min(b.length, 400)));
  const cpm = head.match(/\\ansicpg(\d+)/);
  if (cpm) cp = parseInt(cpm[1], 10);
  if (!/\\fromhtml/.test(head)) return null;
  let dec;
  try { dec = new TextDecoder('windows-' + cp); } catch { dec = new TextDecoder('windows-1252'); }

  const out = [];
  let pend = [];                                   // \'hh bytes waiting to be decoded
  const flush = () => { if (pend.length) { out.push(dec.decode(new Uint8Array(pend))); pend = []; } };
  const emit = s => { flush(); out.push(s); };

  // Group state: skip (ignored destination), tag (inside \*\htmltag), sup (\htmlrtf on), uc
  const stack = [];
  let st = { skip: false, tag: false, sup: false, uc: 1 };
  let skipChars = 0;
  const visible = () => !st.skip && (st.tag || !st.sup);
  let i = 0;
  const n = b.length;
  let destPending = false;                          // just saw "{\*"

  while (i < n) {
    const c = b[i];
    if (c === 0x7b) {                                // {
      stack.push(st); st = Object.assign({}, st); i++; destPending = false;
      if (b[i] === 0x5c && b[i + 1] === 0x2a) { destPending = true; i += 2; }
      continue;
    }
    if (c === 0x7d) {                                // }
      flush(); st = stack.pop() || st; i++; destPending = false; continue;
    }
    if (c === 0x5c) {                                // backslash
      const d = b[i + 1];
      if (d === 0x27) {                              // \'hh
        const hex = String.fromCharCode(b[i + 2], b[i + 3]);
        i += 4;
        if (skipChars > 0) { skipChars--; continue; }
        if (visible()) pend.push(parseInt(hex, 16));
        continue;
      }
      if (d === 0x5c || d === 0x7b || d === 0x7d) {  // \\ \{ \}
        i += 2;
        if (skipChars > 0) { skipChars--; continue; }
        if (visible()) emit(String.fromCharCode(d));
        continue;
      }
      if ((d >= 0x61 && d <= 0x7a) || (d >= 0x41 && d <= 0x5a)) {  // control word
        let j = i + 1, word = '';
        while (j < n && ((b[j] >= 0x61 && b[j] <= 0x7a) || (b[j] >= 0x41 && b[j] <= 0x5a))) word += String.fromCharCode(b[j++]);
        let num = '';
        if (b[j] === 0x2d) num += String.fromCharCode(b[j++]);
        while (j < n && b[j] >= 0x30 && b[j] <= 0x39) num += String.fromCharCode(b[j++]);
        if (b[j] === 0x20) j++;
        i = j;
        const param = num === '' ? null : parseInt(num, 10);
        if (destPending) {
          destPending = false;
          if (word === 'htmltag') { st.tag = true; continue; }
          st.skip = true; continue;                   // any other \* destination
        }
        switch (word) {
          case 'htmlrtf': st.sup = param !== 0; break;
          case 'fonttbl': case 'colortbl': case 'stylesheet': case 'info': case 'pict': st.skip = true; break;
          case 'uc': st.uc = param == null ? 1 : param; break;
          case 'u': {
            let cpnt = param; if (cpnt < 0) cpnt += 65536;
            if (visible()) emit(String.fromCharCode(cpnt));
            skipChars = st.uc; break;
          }
          case 'par': case 'line': if (visible()) emit('\r\n'); break;
          case 'tab': if (visible()) emit('\t'); break;
          default: break;
        }
        continue;
      }
      // other control symbol (\~ \- \_ \* …)
      i += 2;
      if (d === 0x7e && visible()) emit(' ');
      continue;
    }
    if (c === 0x0d || c === 0x0a) { i++; continue; }  // raw line breaks are not content
    if (skipChars > 0) { skipChars--; i++; continue; }
    if (visible()) pend.push(c);
    i++;
  }
  flush();
  return out.join('');
}

// ---------------------------------------------------------------------------
// Mail bodies → FAC rows
// ---------------------------------------------------------------------------
const SENT_RE = /\bSent:\s*(?:[A-Za-z]+,\s*)?([A-Za-z]+\s+\d{1,2},\s*\d{4})/;
const AREA_WORDS = /^(delta|cairo|giza|upper|alex|alexandria|cairo\s*&\s*giza|upper\s*egypt)$/i;

const HEADER_MAP = [
  ['site',    h => /^site( ?id)?$/.test(h) || h === 'site id'],
  ['face',    h => /^fac(e|ing)/.test(h)],
  ['action',  h => /^action$|line item|item desc/.test(h)],
  ['hub',     h => /^hub/.test(h)],
  ['project', h => /project/.test(h)],
  ['subarea', h => /sub ?area/.test(h)],
  ['area',    h => /^area$|^region$/.test(h)],
  ['status',  h => /status/.test(h)],
  ['wo',      h => /^wo$/.test(h)],
  ['no',      h => /^no\.?$/.test(h)]
];
function headerCols(cells) {
  const col = {};
  cells.forEach((c, i) => {
    const h = fold(c);
    for (const [k, test] of HEADER_MAP) if (col[k] == null && test(h)) { col[k] = i; break; }
  });
  return col.site != null && col.status != null ? col : null;
}

// Header row with the Site title missing ("Face | Action | … | Acceptance Status"):
// the first column holds the site, so it is read as Site and not as Face.
function headerNoSite(cells) {
  const col = {};
  cells.forEach((c, i) => {
    const h = fold(c);
    for (const [k, test] of HEADER_MAP) if (col[k] == null && test(h)) { col[k] = i; break; }
  });
  if (col.status == null || col.site != null || Object.keys(col).length < 3) return null;
  const used = new Set(Object.values(col));
  if (col.face === 0) { delete col.face; col.site = 0; return col; }
  if (!used.has(0)) { col.site = 0; return col; }
  return null;
}
function looksLikeHeader(cells) {
  return cells.filter(c => HEADER_MAP.some(([, test]) => test(fold(c)))).length >= 2;
}

function cellText(td) { return str(td.textContent); }

// One HTML document (a whole mail thread) → [{ site, face, action, project, area, status, mailDate }]
// Dates: rows before the first quoted "Sent:" line belong to the mail itself (ownDate).
function factsFromDocument(doc, ownDate, fileName) {
  const rows = [];
  let date = ownDate || '';
  let area = '';
  let lastCols = null;
  const nodes = doc.querySelectorAll('p, table');
  for (const node of nodes) {
    const tag = node.tagName.toLowerCase();
    if (tag === 'p') {
      if (node.closest('table')) continue;
      const t = str(node.textContent);
      const m = t.match(SENT_RE);
      if (m) { const d = isoDate(m[1]); if (d) date = d; area = ''; continue; }
      if (AREA_WORDS.test(t)) area = t;
      continue;
    }
    if (node.parentElement && node.parentElement.closest('table')) continue;   // nested table
    const trs = Array.from(node.querySelectorAll('tr')).filter(tr => tr.closest('table') === node);
    if (!trs.length) continue;
    // Cells widened by colspan are repeated so columns stay in line with the header
    const grid = trs.map(tr => Array.from(tr.children).filter(x => /^t[dh]$/i.test(x.tagName))
      .flatMap(td => { const n = Math.max(1, parseInt(td.getAttribute('colspan'), 10) || 1); const t = cellText(td); return [t].concat(Array(n - 1).fill('')); }));
    let cols = headerCols(grid[0]);
    let body = grid.slice(1);
    if (!cols) cols = headerNoSite(grid[0]);
    if (!cols) {
      if (looksLikeHeader(grid[0])) continue;
      // A table cut in two by Outlook: no header row, same width as the last one
      if (lastCols && grid[0].length === lastCols.width) { cols = lastCols; body = grid; }
      else continue;
    }
    cols.width = grid[0].length;
    lastCols = cols;
    for (const cells of body) {
      const get = k => cols[k] != null ? str(cells[cols[k]]) : '';
      const site = get('site');
      if (!site || /^site/i.test(site)) continue;
      rows.push({
        site, face: get('face'), action: get('action'), project: get('project'),
        area: get('area') || get('subarea') || area, status: get('status'),
        mailDate: date, file: fileName
      });
    }
  }
  return rows;
}

// Keep FAC rows only; one entry per site + face + action, with the first date it was mailed
function facList(rows) {
  const map = new Map();
  for (const r of rows) {
    if (!isFac(r.status)) continue;
    const key = siteKey(r.site) + '|' + siteKey(r.face) + '|' + fold(r.action);
    const prev = map.get(key);
    if (!prev) map.set(key, Object.assign({ dates: [r.mailDate] }, r));
    else {
      if (!prev.dates.includes(r.mailDate)) prev.dates.push(r.mailDate);
      if (r.mailDate && (!prev.mailDate || r.mailDate < prev.mailDate)) Object.assign(prev, r, { dates: prev.dates });
    }
  }
  return [...map.values()].sort((a, b) => (b.mailDate || '').localeCompare(a.mailDate || '') || a.site.localeCompare(b.site));
}

// ---------------------------------------------------------------------------
// Sheet readers (SheetJS workbook in, rows out)
// ---------------------------------------------------------------------------
function findSheet(wb, name) {
  return wb.SheetNames.find(n => fold(n) === fold(name)) || null;
}
function sheetAoa(XLSX, ws) {
  const rows = XLSX.utils.sheet_to_json(ws, { header: 1, defval: null, blankrows: true, raw: true });
  const r0 = ws['!ref'] ? XLSX.utils.decode_range(ws['!ref']).s.r : 0;
  return { rows, r0 };
}
function locate(rows, need, maxScan) {
  for (let i = 0; i < Math.min(rows.length, maxScan || 40); i++) {
    const h = (rows[i] || []).map(fold);
    if (need.every(t => h.some(x => x === t || x.includes(t)))) return i;
  }
  return -1;
}
function colOf(head, tests) {
  for (const t of tests) {
    const i = head.findIndex(h => typeof t === 'function' ? t(h) : h === t);
    if (i >= 0) return i;
  }
  return -1;
}

// Task Tracking — sheet "Invoicing Track"
function readTaskTracking(XLSX, wb) {
  const name = findSheet(wb, 'Invoicing Track');
  if (!name) throw new Error('Task Tracking file: sheet "Invoicing Track" not found.');
  const { rows, r0 } = sheetAoa(XLSX, wb.Sheets[name]);
  const hr = locate(rows, ['logical site', 'acceptance status']);
  if (hr < 0) throw new Error('Task Tracking file: header row (Logical Site ID + Acceptance Status) not found.');
  const head = rows[hr].map(fold);
  const c = {
    id: colOf(head, ['id#', 'id']), logical: colOf(head, ['logical site id', h => h.includes('logical site')]),
    physical: colOf(head, ['physical site id']), facing: colOf(head, ['facing']),
    item: colOf(head, ['line item']), status: colOf(head, ['status']),
    acc: colOf(head, ['acceptance status']), fac: colOf(head, ['fac date']),
    cert: colOf(head, ['certificate #', h => h.startsWith('certificate')]), week: colOf(head, ['acceptance week']),
    chk: colOf(head, ['status chk']), coord: colOf(head, ['coordinator'])
  };
  const out = [];
  for (let i = hr + 1; i < rows.length; i++) {
    const r = rows[i] || [];
    const g = k => c[k] >= 0 ? r[c[k]] : null;
    if (g('logical') == null && g('physical') == null) continue;
    if (isCancelled(g('status')) || isCancelled(g('chk'))) continue;
    out.push({
      src: 'trk', row: r0 + i + 1, id: str(g('id')), s: siteKey(g('logical')), p: siteKey(g('physical')),
      f: siteKey(g('facing')), siteRaw: str(g('logical')), facingRaw: str(g('facing')),
      item: str(g('item')), code: itemCode(g('item')), status: str(g('status')), coord: str(g('coord')),
      acc: str(g('acc')), fac: isoDate(g('fac')), cert: str(g('cert')), week: str(g('week'))
    });
  }
  return { sheet: name, headerRow: r0 + hr + 1, rows: out };
}

// POC3 Tracking — BH Sites-Invoice Tracking › "POC3 Tracking"
function readPoc(XLSX, wb) {
  const name = findSheet(wb, 'POC3 Tracking');
  if (!name) throw new Error('POC3 file: sheet "POC3 Tracking" not found.');
  const { rows, r0 } = sheetAoa(XLSX, wb.Sheets[name]);
  const hr = locate(rows, ['site id', 'acceptance status']);
  if (hr < 0) throw new Error('POC3 file: header row (Site ID + Acceptance Status) not found.');
  const head = rows[hr].map(fold);
  const c = {
    jc: colOf(head, ['job code']), site: colOf(head, ['site id']), acc: colOf(head, ['acceptance status']),
    cert: colOf(head, ['certificate']), fac: colOf(head, ['fac date']), item: colOf(head, ['line item']),
    inst: colOf(head, ['installation status']), mig: colOf(head, ['migration status'])
  };
  const out = [];
  for (let i = hr + 1; i < rows.length; i++) {
    const r = rows[i] || [];
    const g = k => c[k] >= 0 ? r[c[k]] : null;
    if (g('site') == null) continue;
    if (isCancelled(g('acc')) || isCancelled(g('inst'))) continue;
    out.push({
      src: 'poc', row: r0 + i + 1, s: siteKey(g('site')), siteRaw: str(g('site')), jc: str(g('jc')),
      item: str(g('item')), code: itemCode(g('item')), status: [str(g('inst')), str(g('mig'))].filter(Boolean).join(' / '),
      acc: str(g('acc')), fac: isoDate(g('fac')), cert: str(g('cert'))
    });
  }
  return { sheet: name, headerRow: r0 + hr + 1, rows: out };
}

// Tracking system — "Download my columns" file (Radio-TX / ATN / FA …).
// Kept whole so it can be written back with the FACs filled in.
function readSystemFile(XLSX, wb, fileName) {
  const name = wb.SheetNames.find(n => fold(n) !== 'read me');
  if (!name) throw new Error(fileName + ': no data sheet.');
  const ws = wb.Sheets[name];
  const { rows, r0 } = sheetAoa(XLSX, ws);
  const hr = locate(rows, ['acceptance status'], 10);
  if (hr < 0) throw new Error(fileName + ': no "Acceptance Status" column — download "My columns" as Acceptance in the tracking system.');
  const head = rows[hr].map(fold);
  const c = {
    id: colOf(head, ['id', 'id#']),
    site: colOf(head, ['logical site id', 'site id', 'site', h => h.includes('site')]),
    facing: colOf(head, ['facing']), item: colOf(head, ['line item']),
    acc: colOf(head, ['acceptance status']), fac: colOf(head, ['fac date']),
    cert: colOf(head, ['certificate #', h => h.startsWith('certificate')]),
    status: colOf(head, ['status', 'installation status'])
  };
  if (c.site < 0) throw new Error(fileName + ': no Site column.');
  const out = [];
  for (let i = hr + 1; i < rows.length; i++) {
    const r = rows[i] || [];
    const g = k => c[k] >= 0 ? r[c[k]] : null;
    if (g('site') == null) continue;
    out.push({
      src: 'sys', file: fileName, row: r0 + i + 1, r: r0 + i, id: str(g('id')), s: siteKey(g('site')), siteRaw: str(g('site')),
      f: siteKey(g('facing')), item: str(g('item')), code: itemCode(g('item')),
      acc: str(g('acc')), fac: isoDate(g('fac')), cert: str(g('cert')), status: str(g('status'))
    });
  }
  return { fileName, sheet: name, ws, wb, col: c, rows: out };
}

// ---------------------------------------------------------------------------
// Comparison
// ---------------------------------------------------------------------------
function indexBySite(rows, keys) {
  const m = new Map();
  for (const r of rows) for (const k of keys) {
    const v = r[k]; if (!v) continue;
    if (!m.has(v)) m.set(v, new Set());
    m.get(v).add(r);
  }
  return m;
}
const setOf = (m, k) => k && m.has(k) ? [...m.get(k)] : [];

// Rows of one sheet that belong to a mailed FAC. how = how they were found.
// System IDs carry their creation time ("ABRA-261204010917-8" = 2026-12-04): a task created
// after the FAC mail is another, newer task at the same site.
function idDate(id) {
  const m = /-(\d{2})(\d{2})(\d{2})\d{6}-/.exec(id || '');
  return m ? '20' + m[1] + '-' + m[2] + '-' + m[3] : '';
}

function candidates(idx, fac, hasFacing) {
  const s = siteKey(fac.site), f = siteKey(fac.face), code = itemCode(fac.action);
  const notNewer = r => r.src !== 'sys' || !fac.mailDate || !idDate(r.id) || idDate(r.id) <= fac.mailDate;
  let rows = setOf(idx, s).filter(notNewer), how = 'site';
  if (hasFacing && f && !BLANK_FACING.has(f)) {
    const both = rows.filter(r => r.f === f);
    const rev = setOf(idx, f).filter(r => r.f === s && notNewer(r));
    if (both.length || rev.length) { rows = both.concat(rev); how = 'site + facing'; }
    else {
      const blank = rows.filter(r => BLANK_FACING.has(r.f));
      if (blank.length) { rows = blank; how = 'site only (Facing blank in sheet)'; }
      else {
        return { rows: [], how: '', hint: rows.length ? 'site is there with facing ' + [...new Set(rows.map(r => r.facingRaw || r.f || 'blank'))].join(', ') : '' };
      }
    }
  }
  const notes = [];
  if (code && rows.length) {
    const same = rows.filter(r => r.code === code);
    if (same.length) { rows = same; how += ', item ' + code; }
    else {
      const have = [...new Set(rows.map(r => r.code).filter(c => /^(RF|TX)/.test(c)))];
      if (have.length) notes.push('Mail says ' + code + ', sheet has ' + have.join('/'));
    }
  }
  return { rows, how, notes, hint: '' };
}

// One sheet's verdict for one FAC
function verdict(c) {
  if (!c.rows.length) return { v: 'missing', text: c.hint ? 'Not found: ' + c.hint : 'Not found', rows: [] };
  const live = c.rows;
  const fac = live.filter(r => isFac(r.acc));
  const notes = (c.notes || []).slice();
  if (!fac.length) {
    const sts = [...new Set(live.map(r => r.acc || 'blank'))].join(', ');
    return { v: 'notfac', text: 'Not FAC (sheet says ' + sts + ')', rows: live, fix: live };
  }
  const gap = live.filter(r => !isFac(r.acc) && fold(r.status) === 'done' && !/^(toc|rej|pac)/i.test(r.acc));
  const noDate = fac.filter(r => !r.fac);
  const noCert = fac.filter(r => r.src === 'trk' ? (!r.cert || !r.week) : (r.src === 'poc' ? !r.cert : false));
  if (gap.length) notes.push(gap.length + ' Done line item(s) still blank: ' + gap.map(r => r.item ? r.code || r.item : '').filter(Boolean).join(', '));
  if (noDate.length) notes.push(noDate.length + ' FAC row(s) with no FAC Date');
  if (gap.length || noDate.length) return { v: 'partial', text: notes.join('; '), rows: live, fix: gap.concat(noDate) };
  if (noCert.length) notes.push(noCert.length + ' FAC row(s) with no ' + (noCert[0].src === 'trk' ? 'Certificate # / Acceptance Week' : 'Certificate'));
  if (notes.length) return { v: 'details', text: notes.join('; '), rows: live, fix: [] };
  return { v: 'ok', text: '', rows: live, fix: [] };
}

const RESULT_ORDER = ['notfac', 'partial', 'missing', 'details', 'ok'];
const RESULT_LABEL = {
  notfac: 'Not marked FAC', partial: 'Partly updated', missing: 'Not found',
  details: 'FAC, details missing', ok: 'Up to date'
};

// facs: from facList; trk/poc: reader results (or null); sys: [readSystemFile results]
function compare(facs, trk, poc, sysFiles) {
  const tIdx = trk ? indexBySite(trk.rows, ['s', 'p']) : null;
  const pIdx = poc ? indexBySite(poc.rows, ['s']) : null;
  const sRows = (sysFiles || []).flatMap(f => f.rows);
  const sIdx = sRows.length ? indexBySite(sRows, ['s']) : null;
  const sysHasFacing = sRows.some(r => r.f);

  return facs.map(fac => {
    const res = { fac };
    res.trk = tIdx ? verdict(candidates(tIdx, fac, true)) : null;
    res.poc = pIdx ? verdict(candidates(pIdx, fac, false)) : null;
    res.sys = sIdx ? verdict(candidates(sIdx, fac, sysHasFacing)) : null;

    // Overall: the best of the master sheets decides; the system counts when the task lives only there
    const masters = [res.trk, res.poc].filter(Boolean);
    const found = masters.filter(x => x.v !== 'missing');
    let pick;
    if (found.length) pick = found.sort((a, b) => RESULT_ORDER.indexOf(b.v) - RESULT_ORDER.indexOf(a.v))[0].v;
    else if (res.sys && res.sys.v !== 'missing') pick = res.sys.v;
    else pick = 'missing';
    res.result = pick;
    return res;
  }).sort((a, b) => RESULT_ORDER.indexOf(a.result) - RESULT_ORDER.indexOf(b.result) ||
    (b.fac.mailDate || '').localeCompare(a.fac.mailDate || ''));
}

// Fill the system files: Acceptance Status = FAC and FAC Date = mail date, on the rows of
// every mailed FAC that are not FAC yet (FAC Date kept when it is already filled for a FAC row).
// Returns [{ file, changes: [{ row, id, site, item, from, to, date }] }] and changes the sheets in place.
function fillSystemFiles(XLSX, results, sysFiles) {
  const byFile = new Map((sysFiles || []).map(f => [f, []]));
  const done = new Set();
  for (const r of results) {
    if (!r.sys || !r.sys.rows.length) continue;
    for (const row of r.sys.rows) {
      if (isFac(row.acc) && row.fac) continue;
      if (row.status && !/^done$/i.test(row.status) && !/done/i.test(row.status)) continue;   // not done yet: leave it
      const key = row.file + '|' + row.row;
      if (done.has(key)) continue;
      done.add(key);
      const f = sysFiles.find(x => x.fileName === row.file);
      if (!f) continue;
      const date = r.fac.mailDate;
      if (f.col.acc >= 0) setCell(XLSX, f.ws, row.r, f.col.acc, 'FAC');
      if (f.col.fac >= 0 && date && !(isFac(row.acc) && row.fac)) setCell(XLSX, f.ws, row.r, f.col.fac, serialOf(date), 'dd-mmm-yyyy');
      byFile.get(f).push({ row: row.row, id: row.id, site: row.siteRaw, item: row.item, from: row.acc || 'blank', to: 'FAC', date });
    }
  }
  return [...byFile.entries()].map(([f, changes]) => ({ file: f, changes }));
}
function setCell(XLSX, ws, r, c, v, z) {
  const ref = XLSX.utils.encode_cell({ r, c });
  ws[ref] = typeof v === 'number' ? { t: 'n', v, z } : { t: 's', v: String(v) };
  const rg = XLSX.utils.decode_range(ws['!ref']);
  if (r > rg.e.r) rg.e.r = r; if (c > rg.e.c) rg.e.c = c;
  ws['!ref'] = XLSX.utils.encode_range(rg);
}

// ---------------------------------------------------------------------------
// Report workbook (array-of-arrays per sheet)
// ---------------------------------------------------------------------------
function rowsText(v) { return v && v.rows.length ? v.rows.map(r => r.row).join(', ') : ''; }
function fixText(res, trk, poc) {
  const parts = [];
  const where = (v, label) => {
    if (!v) return;
    if (v.v === 'notfac') parts.push(label + ': set Acceptance Status = FAC + FAC Date on rows ' + v.rows.map(r => r.row).join(', '));
    else if (v.v === 'partial') parts.push(label + ': ' + v.text + ' (rows ' + v.fix.map(r => r.row).join(', ') + ')');
    else if (v.v === 'details') parts.push(label + ': ' + v.text);
  };
  where(res.trk, 'Task Tracking');
  where(res.poc, 'POC3');
  where(res.sys, 'System');
  if (res.result === 'missing') {
    const h = [res.trk, res.poc, res.sys].filter(Boolean).map(v => v.text).filter(t => t && t !== 'Not found');
    parts.push(h.length ? h.join('; ') : 'Site not found in any file');
  }
  return parts.join(' | ');
}

function reportSheets(results, mailsInfo, sysChanges) {
  const head = ['Result', 'What to fix', 'First mailed', 'Also mailed', 'Site', 'Face', 'Action / Item', 'Project', 'Area', 'Mail file',
    'Task Tracking', 'Task Tracking rows', 'POC3 Tracking', 'POC3 rows', 'System', 'System rows / IDs'];
  const line = r => [
    RESULT_LABEL[r.result], fixText(r), r.fac.mailDate, r.fac.dates.filter(d => d !== r.fac.mailDate).join(', '),
    r.fac.site, r.fac.face, r.fac.action, r.fac.project, r.fac.area, r.fac.file,
    r.trk ? (r.trk.v === 'ok' || r.trk.v === 'notfac' ? RESULT_LABEL[r.trk.v] : r.trk.text && r.trk.text !== 'Not found' ? RESULT_LABEL[r.trk.v] + ': ' + r.trk.text.replace(/^Not found: /, '') : RESULT_LABEL[r.trk.v]) : 'not loaded',
    rowsText(r.trk),
    r.poc ? RESULT_LABEL[r.poc.v] : 'not loaded', rowsText(r.poc),
    r.sys ? RESULT_LABEL[r.sys.v] : 'not loaded', r.sys ? r.sys.rows.map(x => x.id || x.row).join(', ') : ''
  ];
  const counts = RESULT_ORDER.map(k => [RESULT_LABEL[k], results.filter(r => r.result === k).length]);
  const sheets = [
    { name: 'Summary', aoa: [['FAC Check — ' + new Date().toISOString().slice(0, 10)], [], ['Result', 'FACs']].concat(counts)
        .concat([[], ['Mail file', 'Mail date', 'Tables read', 'FAC rows']]).concat(mailsInfo.map(m => [m.name, m.date, m.tables, m.facRows])),
      cols: [40, 14, 12, 10] },
    { name: 'To fix', aoa: [head].concat(results.filter(r => ['notfac', 'partial', 'missing'].includes(r.result)).map(line)) },
    { name: 'Details missing', aoa: [head].concat(results.filter(r => r.result === 'details').map(line)) },
    { name: 'All mailed FACs', aoa: [head].concat(results.map(line)) }
  ];
  if (sysChanges && sysChanges.some(x => x.changes.length)) {
    sheets.push({ name: 'System updates', aoa: [['System file', 'Row', 'ID', 'Site', 'Line Item', 'Was', 'Now', 'FAC Date']]
      .concat(sysChanges.flatMap(x => x.changes.map(c => [x.file.fileName, c.row, c.id, c.site, c.item, c.from, c.to, c.date]))) });
  }
  sheets.forEach(s => { if (!s.cols) s.cols = s.aoa[0].map((h, i) => Math.min(60, Math.max(10, ...s.aoa.slice(0, 300).map(r => String(r[i] == null ? '' : r[i]).length + 2)))); });
  return sheets;
}

const API = {
  siteKey, itemCode, idDate, isoDate, serialOf, decompressRtf, rtfToHtml, factsFromDocument, facList,
  readTaskTracking, readPoc, readSystemFile, compare, fillSystemFiles, reportSheets, fixText,
  RESULT_ORDER, RESULT_LABEL
};
if (typeof module !== 'undefined' && module.exports) module.exports = API;
else root.FACCore = API;

})(typeof window !== 'undefined' ? window : this);
