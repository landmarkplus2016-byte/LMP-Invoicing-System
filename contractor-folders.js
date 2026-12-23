/* ============================================================
   LMP Invoicing System — Contractor Folders (window.ContractorFolders)
   Export All Files (Contractor Invoices) saves each contractor file in
     Contractor Inv › POC or RF-TX › VF folder › contractor folder
   e.g. RF-TX\VF Inv.294\el khayal\El-Khayal Draft.xlsx

   Existing folders are recognised by VF number and contractor, however they are
   spelled ("VF  Inv 190", "Uppertelecom"); a missing one is created.
   An existing file is never replaced: the new one is saved as "… - copy 2.xlsx".
   ============================================================ */
(function () {

const DEPTH = 3;                                  // VF folders can sit in "1-Apr-26\VF INV. 43"
const NEW_NAMES = { 'El-Khayal': 'El Khayal', 'Ekhteyar': 'Ikhtyar', 'DAM Tel': 'DAM' };
let _top = null;                                  // the Contractor Inv folder, kept until the app is closed

const supported = () => typeof window.showDirectoryPicker === 'function';
const numbersIn = v => (String(v ?? '').match(/\d+/g) || []).map(Number);

async function subFolders(dir) {
  const out = [];
  for await (const e of dir.values()) if (e.kind === 'directory') out.push(e);
  return out;
}
async function childFolder(dir, name) {
  try { return await dir.getDirectoryHandle(name); } catch (e) { return null; }
}

// Ask for the Contractor Inv folder once. Call it straight from a click.
async function pick() {
  if (_top && (await _top.queryPermission({ mode: 'readwrite' })) === 'granted') return _top;
  const dir = await window.showDirectoryPicker({ id: 'lmp-contractor-inv', mode: 'readwrite' });
  if (!(await childFolder(dir, 'POC')) || !(await childFolder(dir, 'RF-TX')))
    throw new Error('"' + dir.name + '" has no POC and RF-TX folders. Pick the Contractor Inv folder itself.');
  return (_top = dir);
}

const isContractor = (folder, contractor) => {
  const of = window.LedgerBuilder.contractorOf;
  const want = of(contractor);
  return want ? of(folder) === want : folder.trim().toLowerCase() === contractor.trim().toLowerCase();
};

// Every folder of this VF invoice: "VF Inv.294", "Inv. 215", "VF Inv. 171 &172"…
async function vfFolders(dir, vf, path, depth) {
  const found = [], deeper = [];
  for (const d of await subFolders(dir)) {
    if (/vf|inv/i.test(d.name) && numbersIn(d.name).includes(vf)) found.push({ dir: d, path: path + ' › ' + d.name });
    else deeper.push(d);
  }
  if (depth > 1) for (const d of deeper) found.push(...await vfFolders(d, vf, path + ' › ' + d.name, depth - 1));
  return found;
}

// root — 'POC' | 'RF-TX' | null (either; the folder must then exist)
//   → { dir, path }, or null when there is nowhere certain to save
async function contractorFolder(top, root, vf, contractor) {
  let found = [];
  for (const r of root ? [root] : ['RF-TX', 'POC']) found.push(...await vfFolders(await top.getDirectoryHandle(r), vf, r, DEPTH));
  for (const f of found) {
    const own = (await subFolders(f.dir)).find(d => isContractor(d.name, contractor));
    if (own) return { dir: own, path: f.path + ' › ' + own.name };
  }
  if (!found.length) {
    if (!root) return null;
    const name = (root === 'POC' ? 'VF ' : 'VF Inv.') + vf;
    found = [{ dir: await (await top.getDirectoryHandle(root)).getDirectoryHandle(name, { create: true }), path: root + ' › ' + name }];
  }
  const name = NEW_NAMES[window.LedgerBuilder.contractorOf(contractor)] || contractor.replace(/[\\/:*?"<>|]/g, ' ').trim();
  return { dir: await found[0].dir.getDirectoryHandle(name, { create: true }), path: found[0].path + ' › ' + name };
}

async function freeName(dir, name) {
  const taken = new Set();
  for await (const e of dir.values()) taken.add(e.name.toLowerCase());
  const [, base, ext] = name.match(/^(.*?)(\.\w+)$/);
  let out = name;
  for (let n = 2; taken.has(out.toLowerCase()); n++) out = base + ' - copy ' + n + ext;
  return out;
}

// → "RF-TX › VF Inv.294 › el khayal › El-Khayal Draft.xlsx", or null when there is no folder for it
async function save(top, root, vf, contractor, name, buf) {
  const to = await contractorFolder(top, root, vf, contractor);
  if (!to) return null;
  const free = await freeName(to.dir, name);
  const out = await (await to.dir.getFileHandle(free, { create: true })).createWritable();
  try { await out.write(buf); await out.close(); }
  catch (e) { await out.abort().catch(() => {}); throw e; }
  return to.path + ' › ' + free;
}

window.ContractorFolders = { supported, pick, save, numbersIn };

})();
