/* ===== ส่วนที่ 1/10 ===== */
(() => {
'use strict';
/* ===================== ตัวช่วย ===================== */
const $ = s => document.querySelector(s), $$ = s => [...document.querySelectorAll(s)];
const esc = v => String(v == null ? '' : v).replace(/[&<>"']/g, c => ({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));
const CO = new Intl.Collator('th', { numeric: true, sensitivity: 'base' });   // Natural Sort: CS2 < CS10(() => {
'use strict';
/* ===================== ตัวช่วย ===================== */
const $ = s => document.querySelector(s), $$ = s => [...document.querySelectorAll(s)];
const esc = v => String(v == null ? '' : v).replace(/[&<>"']/g, c => ({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));
const CO = new Intl.Collator('th', { numeric: true, sensitivity: 'base' });   // Natural Sort: CS2 < CS10
const r2 = x => Math.round(x * 100) / 100;
const fmt = x => r2(x).toLocaleString('th-TH', { maximumFractionDigits: 2 });
const N = s => String(s == null ? '' : s).toLowerCase().replace(/[\s_.\-]/g, '');
let _u = 0; const uid = () => 'r' + Date.now().toString(36) + (_u++);
const DEF = { CS1: 72, CS2: 64, CS3: 72 };
function toast(m) { const t = $('#toast'); t.textContent = m; t.classList.add('on'); clearTimeout(t._t); t._t = setTimeout(() => t.classList.remove('on'), 2600); }
function modal(title, body, btns) {                                         // Modal กลาง (ใช้ Confirm ทุกจุด)
  const d = document.createElement('dialog');
  d.innerHTML = '<div class="p-4"><h3 class="font-semibold mb-2">' + esc(title) + '</h3><div class="mb-4">' + body + '</div><div class="flex gap-2 justify-end flex-wrap"></div></div>';
  btns.forEach(([l, c, fn]) => { const b = document.createElement('button'); b.className = 'btn ' + (c || ''); b.textContent = l; b.onclick = () => { d.close(); d.remove(); fn && fn(); }; d.lastChild.lastChild.appendChild(b); });
  d.addEventListener('cancel', () => d.remove()); document.body.appendChild(d); d.showModal();
}

/* ===================== สถานะ + บันทึกถาวร (IndexedDB) ===================== */
let topWh = '', sDay = '', rows = [], master = {}, logs = [], merges = [], cuts = [], fixes = [], tab = 'stock', limit = 200, sortK = 'lpn', sortD = 1, pm = {}, pa = {};
const flt = { spl: '', q: '', item: '', desc: '', lot: '', loc: '', lpn: '', wh: '', locz: '', locx: '', lpnt: '', lpnx: '', alloc: '', st: '', fs: '', ls: '' };
const idb = () => new Promise((ok, no) => { const r = indexedDB.open('wms_single', 1); r.onupgradeneeded = () => r.result.createObjectStore('kv'); r.onsuccess = () => ok(r.result); r.onerror = () => no(r.error); });
let svT; const save = () => { clearTimeout(svT); svT = setTimeout(async () => { try { const d = await idb(); d.transaction('kv', 'readwrite').objectStore('kv').put({ rows, master, logs, merges, cuts, fixes }, 'wms'); } catch (e) {} }, 400); };
async function load() {
  try { const d = await idb(); const s = await new Promise(ok => { const q = d.transaction('kv').objectStore('kv').get('wms'); q.onsuccess = () => ok(q.result); q.onerror = () => ok(null); });
    if (s) { rows = s.rows || []; master = s.master || {}; logs = s.logs || []; merges = s.merges || []; cuts = s.cuts || []; fixes = s.fixes || []; } } catch (e) {}
}
function log(type, r, ref) { logs.unshift({ at: new Date().toLocaleString('th-TH'), type, item: r.item, lpn: r.lpn, lot: r.lot, qty: r.qty, wh: r.wh, ref: ref || '' }); logs = logs.slice(0, 2000); }

/* ===================== Master Cap (ลำดับความสำคัญ) ===================== */
// 1) Master Cap บริษัทราย Item  2) Cap จากคอลัมน์ Pack  3) ค่าเริ่มต้นตามคลัง
const capOf = (it, wh) => { const m = master[it]; if (m && m.man && m.man[wh] > 0) return m.man[wh]; if (m && m.cap > 0 && m.capSrc === 'manual') return m.cap; const c = m && m.caps && m.caps[wh]; return c > 0 ? c : m && m.cap > 0 ? m.cap : m && m.pack > 0 ? m.pack : (DEF[wh] || 72); };   // แก้เอง > Cap แยกคลัง (Master Cap update) > Master > Pack > ค่าเริ่มต้น
const srcOf = it => { const m = master[it]; return m && m.cap > 0 ? (m.capSrc === 'manual' ? 'Master (แก้เอง)' : m.capSrc === 'stock' ? 'ไฟล์สต็อก' : m.caps ? 'Master update' : 'Master') : m && m.pack > 0 ? 'Pack' : 'ค่าเริ่มต้น'; };
const nameOf = (it, fb) => (master[it] && master[it].name) || fb || '';
const packCap = p => { const v = parseFloat(String(p || '').split('_').pop()); return v > 0 ? v : 0; };   // CS3_C06_12_72 -> 72

/* ===================== นำเข้า Excel / CSV ===================== */
const AL = { item: ['item', 'itemcode', 'material', 'sku'], desc: ['description', 'desc'], loc: ['location', 'loc'], lpn: ['lpn'],
  qty: ['caseonhand', 'onhand', 'qty'], lot: ['loterp', 'lot', 'lotnumber', 'lotno'], lot2: ['lotdld', 'lotdid', 'lotid'],
  wh: ['wh', 'warehouse'], alloc: ['allocated', 'allocatedqty', 'caseallocated', 'allocatedcase', 'allocqty', 'alloc'], cap: ['mastercap', 'cap'], pack: ['pack'], st: ['status'], ls: ['lotstatus'] };
function parse(aoa) {
  const h = aoa.findIndex(r => r.some(c => N(c) === 'lpn') && r.some(c => AL.item.includes(N(c))));   // หาแถวหัวตารางเอง
  if (h < 0) throw new Error('ไม่พบหัวตาราง (ต้องมีคอลัมน์ Item และ LPN)');
  const hn = aoa[h].map(N), col = {};
  for (const k in AL) for (const a of AL[k]) { const x = hn.indexOf(a); if (x >= 0) { col[k] = x; break; } }   // เรียงตามลำดับความสำคัญของชื่อคอลัมน์
  const g = (r, k) => col[k] === undefined ? '' : String(r[col[k]] == null ? '' : r[col[k]]).trim();
  const out = [], names = {};
  aoa.forEach((r, i) => {
    const t = String(r[0]).trim().match(/^(\d{5,})\s+(.+)$/);            // แถวหัวข้อ "รหัส ชื่อสินค้าเต็ม"
    if (t) { names[t[1]] = t[2]; return; }
    if (i <= h) return;
    const item = g(r, 'item'), lpn = g(r, 'lpn'); if (!item || !lpn) return;   // ข้ามแถวว่าง / แถวผลรวม
    const q = parseFloat(g(r, 'qty').replace(/,/g, ''));
    out.push({ id: uid(), item, desc: g(r, 'desc'), lot: g(r, 'lot') || '-', lot2: g(r, 'lot2'), loc: g(r, 'loc'), lpn,
      qty: r2(isNaN(q) ? 0 : q), wh: (g(r, 'wh') || 'CS2').toUpperCase(), st: col.st === undefined ? '' : (g(r, 'st').toUpperCase() || 'N/A'), ls: col.ls === undefined ? '' : (g(r, 'ls').toUpperCase() || 'N/A'),
      alloc: Math.max(0, r2(parseFloat(g(r, 'alloc').replace(/,/g, '')) || 0)), pack: packCap(g(r, 'pack')), cap: parseFloat(g(r, 'cap')) || 0 });
  });
  return { out, names, hasAlloc: col.alloc !== undefined, hasSt: col.st !== undefined || col.ls !== undefined };
}
async function readFile(f) {
  const wb = XLSX.read(await f.arrayBuffer(), { type: 'array' });
  let best = null;
  wb.SheetNames.forEach(n => { try { const p = parse(XLSX.utils.sheet_to_json(wb.Sheets[n], { header: 1, defval: '', blankrows: false })); if (!best || p.out.length > best.out.length) best = p; } catch (e) {} });
  if (!best || !best.out.length) throw new Error('ไม่พบข้อมูลสต็อกในไฟล์ (ต้องมีหัวคอลัมน์ Item และ LPN)');
  return best;
}
function applyImport(p, replace) {
  if (replace) rows = [];
  rows = rows.concat(p.out);
  p.out.forEach(r => { const m = master[r.item] || (master[r.item] = {}); if (r.pack) m.pack = r.pack; if (r.cap > 0 && m.capSrc !== 'base' && m.capSrc !== 'manual') { m.cap = r.cap; m.capSrc = 'stock'; } if (r.desc && !m.name) m.name = r.desc; });
  for (const k in p.names) (master[k] || (master[k] = {})).name = p.names[k];
  log('นำเข้า', { item: '', lpn: '', lot: '', qty: r2(p.out.reduce((a, r) => a + r.qty, 0)), wh: '' }, p.out.length + ' แถว');
  refresh(); toast('นำเข้า ' + p.out.length.toLocaleString() + ' แถว' + (p.hasAlloc ? '' : ' · ไฟล์ไม่มีคอลัมน์ Allocated (ถือเป็น 0)') + (p.hasSt ? '' : ' · ไฟล์ไม่มีคอลัมน์ Status (ไม่ใช้เป็นเงื่อนไข)'));
}

/* ===================== ตารางสต็อก ===================== */
const COLS = [['item', 'ITEM / ชื่อสินค้า'], ['lot', 'LOT'], ['loc', 'LOCATION / WH'], ['lpn', 'LPN'], ['qty', 'CASE ON HAND'], ['alloc', 'ALLOCATED'], ['pt', 'รวม LPN / CAP'], ['st', 'สถานะ'], ['', '']];
/* Allocated: พาเลทที่มี Allocated > 0 ห้ามนำไปรวมเลท / ตัดยอด (ต้องเป็น 0 เท่านั้น) */
const aOf = r => r.alloc > 0 ? r.alloc : 0;
const palFree = (item, lpn) => !(pa[item + '|' + lpn] > 0);
/* Status จากไฟล์: รวมเลท / ตัดยอด / จัดชุด ได้เฉพาะพาเลทที่ "ทุกแถว" มี Status = OK (ไฟล์ไม่มีคอลัมน์ Status = ไม่บังคับ) */
let lsAllow = (() => { try { const v = JSON.parse(localStorage.getItem('wms_ls_allow')); if (Array.isArray(v)) return v; } catch (e) {} return ['ACTIVE', 'GO1', 'GO2']; })();   // Lot Status ที่อนุญาต (ตั้งค่าเองได้)
const badList = r => { const a = [], s = String(r.st == null ? '' : r.st).trim().toUpperCase(), l = String(r.ls == null ? '' : r.ls).trim().toUpperCase();
  if (s && s !== 'OK') a.push('Status ' + s); if (l && !lsAllow.includes(l)) a.push('Lot ' + l); return a; };   // '' = ไฟล์ไม่มีคอลัมน์ → ไม่บังคับ
const stFile = r => badList(r).join(' · ');
const fOk = r => !badList(r).length;
const palFok = p => !(p.bad && p.bad.size);
const fsPass = r => !flt.fs || (flt.fs === 'ok' ? fOk(r) : !fOk(r));
const fsChip = r => { const s = String(r.st || '').toUpperCase(); return !s ? '<span class="sub">—</span>' : '<span class="chip ' + (s === 'OK' ? 'ok' : 'bad') + '">' + esc(s) + '</span>'; };
const lsChip = r => { const l = String(r.ls || '').toUpperCase(); return !l ? '<span class="sub">—</span>' : '<span class="chip ' + (lsAllow.includes(l) ? 'ok' : 'bad') + '">' + esc(l) + '</span>'; };
const palFs = p => palFok(p) ? '<span class="chip ok">OK</span>' : [...p.bad].map(s => '<span class="chip bad">' + esc(s) + '</span>').join(' ');
function stOk(r) { const z = flt.st; if (!z) return true; const x = (PMAP[r.item + '|' + r.lpn] || {}).st; return z === 'alloc' ? (x === 'partial' || x === 'full') : x === z; }
function allocOk(r, f = flt) { const z = f.alloc, free = palFree(r.item, r.lpn); return z === 'free' ? free : z === 'held' ? !free : true; }
/* ตัวกรองแบบ "ไม่เอา" ของ Location และ LPN (ใช้ร่วมกับตาราง, Export และจัดชุด) */
const terms = s => String(s).split(/[,\s]+/).map(x => x.trim().toUpperCase()).filter(Boolean);
/* ===== แถบตัวกรองในแท็บจัดชุด (o) และรวมเลท (m): คลัง / โซน / ไม่เอา Location / ประเภท LPN ===== */
const FS = { o: { wh: '', locz: '', locx: '', lpnt: '', lpnx: '' }, m: { wh: '', locz: '', locx: '', lpnt: '', lpnx: '' } };
const passF = (r, f) => (!f.wh || r.wh === f.wh) && locOk(r, f) && lpnOk(r, f);
function barHtml(k) {
  const sel = (f, l, o) => '<div class="flex flex-col"><span class="sub">' + l + '</span><select class="inp" data-fk="' + k + '" data-ff="' + f + '">' + o.map(x => '<option value="' + x[0] + '">' + x[1] + '</option>').join('') + '</select></div>';
  const txt = (f, l, p) => '<div class="flex flex-col"><span class="sub">' + l + '</span><input class="inp" style="width:170px" data-fk="' + k + '" data-ff="' + f + '" placeholder="' + p + '"></div>';
  return sel('wh', 'คลัง (WH)', [['', 'ทุกคลัง']]) +
    sel('locz', 'โซน Location', [['', 'ทุก Location'], ['nopk', 'ไม่เอา PICKTO'], ['nosg', 'ไม่เอา STAGE'], ['nopksg', 'ไม่เอา PICKTO + STAGE'], ['rack', 'เฉพาะ Rack ปกติ'], ['pk', 'เฉพาะ PICKTO'], ['sg', 'เฉพาะ STAGE']]) +
    txt('locx', 'ไม่เอา Location', 'เช่น 02A, CS3') +
    sel('lpnt', 'ประเภท LPN', [['', 'ทุกประเภท'], ['nonum', 'ไม่เอา LPN ตัวเลขล้วน'], ['num', 'เฉพาะ LPN ตัวเลขล้วน']]) +
    txt('lpnx', 'ไม่เอา LPN ขึ้นต้นด้วย', 'เช่น 00001784') +
    '<button class="btn" data-fk="' + k + '" data-fr="1">ล้างตัวกรอง</button>';
}
function locOk(r, f = flt) {
  const u = String(r.loc || '').toUpperCase(), pk = u.includes('PICKTO'), sg = u.includes('STAGE'), z = f.locz;
  if ((z === 'nopk' && pk) || (z === 'nosg' && sg) || (z === 'nopksg' && (pk || sg)) || (z === 'pk' && !pk) || (z === 'sg' && !sg) || (z === 'rack' && (pk || sg))) return false;
  const x = terms(f.locx); return !x.length || !x.some(t => u.includes(t));       // ไม่เอา Location ที่มีคำเหล่านี้
}
function lpnOk(r, f = flt) {
  const u = String(r.lpn || '').toUpperCase(), isNum = /^\d+$/.test(u), z = f.lpnt;   // LPN ตัวเลขล้วน เช่น 0000178433
  if ((z === 'nonum' && isNum) || (z === 'num' && !isNum)) return false;
  const x = terms(f.lpnx); return !x.length || !x.some(t => u.startsWith(t));          // ไม่เอา LPN ที่ขึ้นต้นด้วยคำเหล่านี้
}
const splOk = r => !flt.spl || (((PMAP[r.item + '|' + r.lpn] || {}).locs || { size: 1 }).size > 1) === (flt.spl === 'split');   // พาเลทที่มี LOT กระจายหลาย Location
function viewRows() {
  const q = flt.q.toLowerCase(), has = (v, f) => !f || String(v || '').toLowerCase().includes(f.toLowerCase());
  const out = rows.filter(r => (!q || [r.item, r.desc, r.lot, r.lot2, r.loc, r.lpn].some(v => String(v || '').toLowerCase().includes(q))) &&
    has(r.item, flt.item) && has(nameOf(r.item, r.desc), flt.desc) && has(r.lot + ' ' + r.lot2, flt.lot) && has(r.loc, flt.loc) && has(r.lpn, flt.lpn) && (!flt.wh || r.wh === flt.wh) && locOk(r) && lpnOk(r) && allocOk(r) && stOk(r) && fsPass(r) && splOk(r) && has(r.ls, flt.ls));
  return out.sort((a, b) => (sortK === 'qty' || sortK === 'alloc' ? (sortK === 'alloc' ? aOf(a) - aOf(b) : a.qty - b.qty) : CO.compare(String(a[sortK] || ''), String(b[sortK] || ''))) * sortD || CO.compare(a.lpn, b.lpn));
}
/* ===================== Status OK + ลำดับ Item ที่ควรทำก่อน ===================== */
let PAL = [], PMAP = {}, GRP = {}, _prio = null;
window.__WMS = { pal: () => PAL, rows: () => rows, master: () => master };
const ST = { ok: ['ok', 'OK'], merge: ['wn', 'รอรวม'], over: ['bad', 'เกิน Cap'], partial: ['bad', 'จองบางล็อต'], full: ['bad', 'จองทั้งพาเลท'], hold: ['wn', 'Status ไม่ผ่าน'] };
function calcStatus() {                                           // สถานะรายพาเลท: OK = เต็ม Cap หรือรวมต่อไม่ได้แล้ว
  const P = {}; _prio = null;
  rows.forEach(r => { const k = r.item + '|' + r.lpn, o = P[k] || (P[k] = { item: r.item, wh: r.wh, lpn: r.lpn, loc: r.loc || '', qty: 0, alloc: 0, bad: new Set(), n: 0, locs: new Set() }); o.n++; if (r.loc) o.locs.add(r.loc); if (!fOk(r)) o.bad.add(stFile(r)); o.qty = r2(o.qty + r.qty); o.alloc = r2(o.alloc + aOf(r)); });
  PAL = Object.values(P); PMAP = P; GRP = {};
  PAL.forEach(p => { const g = p.item + '|' + p.wh; (GRP[g] || (GRP[g] = { item: p.item, wh: p.wh, cap: capOf(p.item, p.wh), pals: [] })).pals.push(p); p.cap = GRP[g].cap; });
  Object.values(GRP).forEach(g => {
    const el = g.pals.filter(p => palFok(p) && p.alloc <= 0 && p.qty > 0 && p.qty <= g.cap + 1e-9).map(p => p.qty).sort((a, b) => a - b), m1 = el[0], m2 = el[1];
    g.pals.forEach(p => {
      if (!palFok(p)) p.st = 'hold';
      else if (p.alloc > 0) p.st = p.qty - p.alloc > 1e-9 ? 'partial' : 'full';
      else if (p.qty > g.cap + 1e-9) p.st = 'over';
      else if (Math.abs(p.qty - g.cap) < 1e-9) p.st = 'ok';
      else { const o = p.qty === m1 ? m2 : m1; p.st = o !== undefined && o <= r2(g.cap - p.qty) + 1e-9 ? 'merge' : 'ok'; }
    });
    g.ok = g.pals.every(p => p.st === 'ok' || p.st === 'hold');
  });
}
function stHtml(item, lpn) {
  const p = PMAP[item + '|' + lpn]; if (!p) return '';
  const c = ST[p.st];
  let h = '<span class="chip ' + c[0] + '">' + c[1] + (p.st === 'ok' && p.qty < p.cap - 1e-9 ? ' · รวมต่อไม่ได้' : '') + '</span>';
  if (p.st === 'partial') h += '<div class="sub" style="color:var(--bad)">ต้องเคลียร์ทั้งพาเลท · ไม่ถูกจองอีก ' + fmt(p.qty - p.alloc) + '</div>';
  else if (p.st === 'full') h += '<div class="sub" style="color:var(--bad)">รอหยิบจนหมด</div>';
  else if (p.st === 'hold') h += '<div class="sub" style="color:var(--wn)" title="Status/Lot Status ไม่ผ่านเงื่อนไข — ไม่นำไปรวม/ตัดยอด">🔒 ล็อก</div>';
  else if (p.st === 'over') h += '<div class="sub" style="color:var(--bad)">เกิน ' + fmt(p.qty - p.cap) + ' · แก้ที่แท็บ “แก้เกิน Cap”</div>';
  if (p.locs && p.locs.size > 1) h += '<div class="sub" style="color:var(--wn)" title="LOT ของพาเลทนี้อยู่หลายตำแหน่ง">📍 กระจาย ' + p.locs.size + ' Location: ' + esc([...p.locs].join(', ')) + '</div>';
  return h;
}
function getPrio() {                                              // ลำดับทำก่อน: ที่ตั้งเอง > พาเลทที่ว่างได้มากสุด > ติดปัญหามากสุด · OK อยู่ท้าย
  if (_prio) return _prio;
  const list = Object.values(GRP).map(g => {
    const el = g.pals.filter(p => palFok(p) && p.alloc <= 0 && p.qty > 0 && p.qty <= g.cap + 1e-9), sets = el.length ? pack(el, g.cap, 'bal').length : 0;
    return { key: g.item + '|' + g.wh, item: g.item, wh: g.wh, name: nameOf(g.item), cap: g.cap, pals: g.pals.length, freed: Math.max(0, el.length - sets),
      over: g.pals.filter(p => p.st === 'over').length, held: g.pals.filter(p => p.st === 'partial' || p.st === 'full').length, ok: g.ok, manual: (master[g.item] || {}).prio || 0 };
  });
  list.sort((a, b) => (a.ok - b.ok) || ((a.manual || 1e9) - (b.manual || 1e9)) || (b.freed - a.freed) || ((b.over + b.held) - (a.over + a.held)) || CO.compare(a.item, b.item) || CO.compare(a.wh, b.wh));
  let n = 0; const rank = {}, byItem = {};
  list.forEach(x => { if (!x.ok) { x.rank = ++n; rank[x.key] = n; if (!byItem[x.item]) byItem[x.item] = n; } else x.rank = 0; });
  return (_prio = { list, rank, byItem, todo: list.filter(x => !x.ok) });
}
function renderPrio() {
  const pr = getPrio(), pq = (($('#mpq') || {}).value || '').trim().toLowerCase(), top = pq ? pr.list.filter(x => (x.item + ' ' + x.name + ' ' + x.wh).toLowerCase().includes(pq)).slice(0, 50) : pr.todo.slice(0, 10);
  $('#mPrioSub').textContent = '— รอดำเนินการ ' + pr.todo.length + ' Item · OK แล้ว ' + (pr.list.length - pr.todo.length) + ' Item';
  $('#mPrio').innerHTML = top.length ? '<table><thead><tr><th>#</th><th>Item</th><th>WH</th><th class="r">ว่างได้ (พาเลท)</th><th class="r">เกิน Cap</th><th class="r">ติด Allocated</th><th>ลำดับ</th><th></th></tr></thead><tbody>' +
    top.map(x => '<tr><td class="mono"><b>' + (x.rank || '—') + '</b></td><td><span class="mono">' + esc(x.item) + '</span> ' + esc(x.name) + '</td><td>' + esc(x.wh) + '</td><td class="r mono">' + (x.freed || '—') + '</td><td class="r mono">' + (x.over || '—') + '</td><td class="r mono">' + (x.held || '—') + '</td><td>' +
      (x.ok ? '<span class="chip ok">OK แล้ว</span> ' : '') + (x.manual ? '<span class="chip wn">ตั้งเอง ' + x.manual + '</span>' : '<span class="sub">อัตโนมัติ</span>') + '</td><td><button class="btn s p" data-go="' + esc(x.key) + '">ทำ</button></td></tr>').join('') + '</tbody></table>'
    : '<div class="sub">' + (pq ? 'ไม่พบ Item ที่ค้นหา' : 'ทุก Item เป็น OK แล้ว') + '</div>';
  renderTop();
}
function renderTop() {                                              // Top 10 Item ที่มีพาเลท (Allocated = 0) มากสุด ในแต่ละ CS
  const by = {};
  Object.values(GRP).forEach(g => {
    const el = g.pals.filter(p => mOk(p) && p.qty > 0); if (!el.length) return;
    (by[g.wh] || (by[g.wh] = [])).push({ key: g.item + '|' + g.wh, item: g.item, name: nameOf(g.item), cap: g.cap, n: el.length, all: g.pals.length, ctn: r2(el.reduce((a, p) => a + p.qty, 0)), ok: g.ok });
  });
  const whs = Object.keys(by).sort(CO.compare); if (!whs.includes(topWh)) topWh = whs[0] || '';
  $('#mTopTabs').innerHTML = whs.map(w => '<button class="btn s' + (w === topWh ? ' p' : '') + '" data-tw="' + esc(w) + '">' + esc(w) + ' (' + by[w].length + ' Item)</button>').join('');
  const fr = {}; getPrio().list.forEach(x => { fr[x.key] = x.freed; });
  const list = (by[topWh] || []).sort((a, b) => b.n - a.n || b.ctn - a.ctn || CO.compare(a.item, b.item)).slice(0, 10);
  $('#mTopSub').textContent = topWh ? '— ' + topWh + ' · Top ' + list.length : '';
  $('#mTop').innerHTML = list.length ? '<table><thead><tr><th>#</th><th>Item</th><th class="r">พาเลท (Alloc = 0)</th><th class="r">พาเลททั้งหมด</th><th class="r">CTN รวม</th><th class="r">Cap</th><th class="r">ว่างได้ (พาเลท)</th><th>สถานะ</th><th></th></tr></thead><tbody>' +
    list.map((x, i) => '<tr><td class="mono"><b>' + (i + 1) + '</b></td><td><span class="mono">' + esc(x.item) + '</span> ' + esc(x.name) + '</td><td class="r mono"><b>' + x.n + '</b></td><td class="r mono">' + x.all + '</td><td class="r mono">' + fmt(x.ctn) + '</td><td class="r mono">' + fmt(x.cap) + '</td><td class="r mono">' + (fr[x.key] || '—') + '</td><td>' +
      (x.ok ? '<span class="chip ok">OK</span>' : '<span class="chip wn">รอรวม</span>') + '</td><td><button class="btn s p" data-go="' + esc(x.key) + '">ทำ</button></td></tr>').join('') + '</tbody></table>'
    : '<div class="sub">ไม่มีพาเลทที่ Allocated = 0</div>';
}
function refresh() {
  pm = {}; pa = {}; rows.forEach(r => { const k = r.item + '|' + r.lpn; pm[k] = r2((pm[k] || 0) + r.qty); pa[k] = r2((pa[k] || 0) + aOf(r)); });   // ยอดรวมรายพาเลท (Item + LPN)
  calcStatus();
  const whs = [...new Set(rows.map(r => r.wh))].sort(CO.compare), opt = '<option value="">ทุกคลัง</option>' + whs.map(w => '<option>' + esc(w) + '</option>').join('');
  ['#fWh', '#cWh'].forEach(s => { const e = $(s), v = e.value; e.innerHTML = opt; e.value = whs.includes(v) ? v : ''; });
  $$('[data-ff="wh"]').forEach(e => { const v = e.value; e.innerHTML = opt; e.value = whs.includes(v) ? v : ''; FS[e.dataset.fk].wh = e.value; });
  $('#kpi').innerHTML = [['SKU', new Set(rows.map(r => r.item)).size], ['พาเลท (LPN)', Object.keys(pm).length], ['แถวสต็อก', rows.length], ['Case On Hand รวม', fmt(rows.reduce((a, r) => a + r.qty, 0))],
    ['พาเลท OK', PAL.filter(p => p.st === 'ok').length.toLocaleString() + ' / ' + PAL.length.toLocaleString()], ['ต้องจัดการ', PAL.filter(p => p.st !== 'ok' && p.st !== 'hold').length.toLocaleString() + ' พาเลท'], ['Status ไม่ผ่าน (ข้าม)', PAL.filter(p => p.st === 'hold').length.toLocaleString() + ' พาเลท']]
    .map(([l, v], i) => { const n = parseInt(String(v).replace(/,/g, '')) || 0, cls = i === 4 && PAL.length && n === PAL.length ? ' kpi-ok' : i === 5 && n > 0 ? ' kpi-bad' : i === 6 && n > 0 ? ' kpi-wn' : '', t = typeof v === 'number' ? v.toLocaleString() : String(v).replace(/ พาเลท$/, '<span class="u">พาเลท</span>');
      return '<div class="card p-3' + cls + '"><div class="sub">' + l + '</div><div class="text-xl font-semibold mono">' + t + '</div></div>'; }).join('');
  const ov = PAL.filter(p => p.qty > p.cap + 1e-9).length; $('[data-t="fix"]').textContent = 'แก้เกิน Cap' + (ov ? ' (' + ov + ')' : '');
  render(); save();
}
function render() {
  renderRule();
  document.documentElement.style.setProperty('--hh', (matchMedia('(min-width:960px)').matches ? 0 : (document.querySelector('.hd') || {}).offsetHeight || 0) + 'px');
  document.body.classList.toggle('on-stock', tab === 'stock');
  if (tab === 'stock') {
    $('#hSort').innerHTML = COLS.map(([k, l]) => '<th class="' + (k === 'qty' || k === 'alloc' ? 'r ' : '') + (k && k !== 'pt' ? 'so' : '') + '" data-s="' + k + '">' + l + (sortK === k ? (sortD > 0 ? ' ▲' : ' ▼') : '') + '</th>').join('');
    const v = viewRows(), shown = pageSlice(v, '#q', 200, JSON.stringify([flt, sortK, sortD]));
    const vis = new Set(v.map(x => x.id)), vk = new Set(v.map(x => x.item + '|' + x.lpn)), hm = {};      // แถวของพาเลทเดียวกันที่ถูกตัวกรองซ่อน (เช่น LOT ค้าง STAGE)
    rows.forEach(r => { const k = r.item + '|' + r.lpn; if (vk.has(k) && !vis.has(r.id)) { const o = hm[k] || (hm[k] = { n: 0, q: 0, l: new Set() }); o.n++; o.q = r2(o.q + r.qty); o.l.add(r.loc || '—'); } });
    $('#cnt').textContent = v.length.toLocaleString() + ' แถว';
    { const ks = new Set(v.map(x => x.item + '|' + x.lpn)); let lk = 0, ov = 0; PAL.forEach(q => { if (ks.has(q.item + '|' + q.lpn)) { if (q.st === 'hold') lk++; else if (q.st === 'over') ov++; } });
      $('#sbInfo').innerHTML = 'แสดง <b>' + shown.length.toLocaleString() + '</b> จาก <b>' + v.length.toLocaleString() + '</b> แถว · <b>' + ks.size.toLocaleString() + '</b> พาเลท';
      $('#sbChips').innerHTML = (lk ? '<span class="chip wn" title="Status/Lot Status ไม่ผ่านเงื่อนไข">🔒 ล็อก ' + lk.toLocaleString() + '</span>' : '') + (ov ? '<span class="chip bad">เกิน Cap ' + ov.toLocaleString() + '</span>' : '') + (Object.keys(hm).length ? '<span class="chip bad" title="พาเลทที่มีแถว/LOT อื่นถูกตัวกรองซ่อนอยู่ — ยอด LPN / CAP คิดจากทั้งพาเลท">⚠ มี LOT ถูกซ่อน ' + Object.keys(hm).length.toLocaleString() + ' พาเลท</span>' : ''); }
    $('#tb').innerHTML = shown.length ? (() => { let pg = ''; const lp = new Set(PAL.filter(q => q.st === 'hold').map(q => q.item + '|' + q.lpn)); return shown.map(r => {
      const cap = capOf(r.item, r.wh), gk = r.item + '|' + r.lpn, t = pm[gk] || 0, first = gk !== pg, cl = t > cap + 1e-9 ? 'bad' : Math.abs(t - cap) < 1e-9 ? 'ok' : 'wn'; pg = gk;
      return '<tr class="' + (fOk(r) && !lp.has(gk) ? '' : 'lk ') + (first ? 'g1' : '') + '"><td><div class="mono"><b>' + esc(r.item) + '</b></div><div class="sub clip" title="' + esc(nameOf(r.item, r.desc)) + '">' + esc(nameOf(r.item, r.desc)) + '</div></td>' +
        '<td class="mono">' + esc(r.lot) + (r.lot2 ? '<div class="sub">' + esc(r.lot2) + '</div>' : '') + '</td>' +
        '<td>' + esc(r.loc || '—') + '<div class="sub">' + esc(r.wh) + '</div></td>' +
        '<td class="mono"><b>' + esc(r.lpn) + '</b>' + (r.from ? '<div class="sub">รวมจาก ' + esc(r.from) + '</div>' : '') + '</td><td class="r mono"><b>' + fmt(r.qty) + '</b></td>' +
        '<td class="r mono">' + (aOf(r) > 0 ? '<span class="chip bad">' + fmt(aOf(r)) + '</span>' : palFree(r.item, r.lpn) ? '<span class="sub">0</span>' : '<span class="sub">0</span><div class="sub" style="color:var(--bad)">พาเลทนี้มี Alloc ' + fmt(pa[gk]) + '</div>') + '</td>' +
        '<td>' + (first ? '<span class="chip ' + cl + '">' + fmt(t) + ' / ' + fmt(cap) + '</span>' + fillBar(t, cap) + (hm[gk] ? '<div class="mt-1"><span class="chip bad" title="ยอดด้านบนคือทั้งพาเลท">⚠ มีอีก ' + hm[gk].n + ' แถว · ' + fmt(hm[gk].q) + ' CS @ ' + esc([...hm[gk].l].join(', ')) + '</span></div>' : '') : '<span class="sub">″ พาเลทเดียวกัน</span>') + '</td>' +
        '<td>' + (first ? stHtml(r.item, r.lpn) : '') + '<div class="chips">' + fsChip(r) + lsChip(r) + '</div></td>' +
        '<td class="act"><button class="btn s" data-o="' + esc(r.item) + '">จัดชุด</button><button class="btn s" data-g="' + esc(r.item) + '|' + esc(r.wh) + '">รวมเลท</button><button class="btn s d" data-d="' + r.id + '">ลบ</button></td></tr>';
    }).join(''); })() : '<tr><td colspan="9" class="sub" style="text-align:center;padding:40px">' + (rows.length ? 'ไม่พบรายการตามตัวกรอง' : 'ยังไม่มีข้อมูล — กด “นำเข้า Excel / CSV”') + '</td></tr>';
    void 0;
  }
  if (tab === 'opt') renderOpt();
  if (tab === 'mrg') renderMrg();
  if (tab === 'fix') renderFix();
  if (tab === 'cap') renderCap();
  if (tab === 'log') renderLog();
  if (tab === 'sum') renderSum();
}

/* ===================== ลบแถวสต็อก (Confirm + Log) ===================== */
function delRow(id) {
  const r = rows.find(x => x.id === id); if (!r) return;
  modal('ยืนยันการลบรายการ', '<div>Item <b>' + esc(r.item) + '</b> · LPN <b>' + esc(r.lpn) + '</b><br>Lot ' + esc(r.lot) + ' · จำนวน <b>' + fmt(r.qty) + '</b> CS<br><span class="sub">การลบไม่สามารถย้อนกลับได้ (บันทึกไว้ในประวัติ)</span></div>',
    [['ยกเลิก'], ['ลบรายการ', 'd', () => { rows = rows.filter(x => x.id !== id); log('ลบ', r, 'ลบแถวสต็อก'); refresh(); toast('ลบรายการแล้ว'); }]]);
}

/* ===================== Batch Optimizer (Pallet Bucketing) ===================== */
/* ===== LOT ค้างตำแหน่งอื่น: พาเลท (LPN) เดียวอาจมีหลายแถว/หลาย Location · ตัวกรอง (เช่น ไม่เอา STAGE) ซ่อนบางแถว แต่ยอดจริงของพาเลทต้องนับทุกแถว ===== */
let hidMode = (() => { try { return localStorage.getItem('wms_hid_mode') === 'block' ? 'block' : 'warn'; } catch (e) { return 'warn'; } })();   // warn = เตือนแล้วให้ยืนยัน · block = ห้ามรวม/ตัด
const hidBlock = p => hidMode === 'block' && !!(p.hrows && p.hrows.length);
const hidLocs = p => [...new Set(p.hrows.map(r => r.loc || '—'))].join(', ');
const hidChip = p => p.hrows && p.hrows.length ? '<span class="chip bad" title="' + esc('มีอีก ' + p.hrows.length + ' แถว (' + fmt(p.hq) + ' CS) ที่ ' + hidLocs(p) + ' · ทั้งพาเลท ' + fmt(p.qty) + ' CS') + '">⚠ LOT ค้าง ' + esc(hidLocs(p)) + ' +' + fmt(p.hq) + '</span>' : '';
const hidHtml = pals => {                                                  // กล่องเตือนสำหรับใส่ในหน้าต่างยืนยัน / แท็บ
  const b = pals.filter(p => p.hrows && p.hrows.length); if (!b.length) return '';
  return '<div class="card p-2 mt-2" style="border-color:var(--bad)"><div style="color:var(--bad)"><b>⚠ ' + b.length + ' พาเลทมี LOT ค้างอยู่ตำแหน่งอื่นที่ตัวกรองซ่อนไว้</b></div><div class="sub">ยอดที่คิดคือยอดจริงทั้งพาเลท · ใบงานจะแสดงทุก LOT · ตรวจกับสต็อกจริงก่อนปล่อยสินค้า</div>' +
    b.slice(0, 8).map(p => '<div class="mono mt-1"><b>' + esc(p.lpn) + '</b> · เห็น ' + fmt(p.vq) + ' + ค้าง ' + fmt(p.hq) + ' (' + esc(hidLocs(p)) + ') = <b>' + fmt(p.qty) + '</b> CS</div>').join('') + (b.length > 8 ? '<div class="sub mt-1">…และอีก ' + (b.length - 8) + ' พาเลท</div>' : '') + '</div>';
};
function hidWarn(pals, go, title) {                                         // มี LOT ค้าง → ขึ้นหน้าต่างให้รับทราบก่อนทำต่อ · ไม่มี → ทำเลย
  if (!pals.some(p => p.hrows && p.hrows.length)) return go();
  modal('⚠ ' + (title || 'ตรวจสอบก่อนดำเนินการ'), '<div>' + hidHtml(pals) + '</div>', [['ยกเลิก'], ['รับทราบ · ดำเนินการต่อ', 'p', go]]);
}
function buildPals(item, wh, f) {                                           // รวมทุกแถวของ LPN เดียวกันเป็น 1 พาเลท (นับทุกตำแหน่ง) · แสดงเฉพาะพาเลทที่มีอย่างน้อย 1 แถวผ่านตัวกรอง
  const m = {};
  rows.forEach(r => {
    if (r.item !== item || r.wh !== wh) return;
    const o = m[r.lpn] || (m[r.lpn] = { lpn: r.lpn, qty: 0, vq: 0, hq: 0, alloc: 0, loc: new Set(), rows: [], hrows: [], vis: 0, wh: r.wh });
    o.qty = r2(o.qty + r.qty); o.alloc = r2(o.alloc + aOf(r)); if (!fOk(r)) (o.bad || (o.bad = new Set())).add(stFile(r)); if (r.loc) o.loc.add(r.loc); o.rows.push(r);
    if (passF(r, f)) { o.vis++; o.vq = r2(o.vq + r.qty); } else { o.hrows.push(r); o.hq = r2(o.hq + r.qty); }
  });
  return Object.values(m).filter(p => p.vis > 0 && p.qty > 0).map(p => (p.locs = p.loc, p));
}
function palletsOf(item, wh, f, all) { return buildPals(item, wh, f).filter(p => all || (p.alloc <= 0 && palFok(p) && !hidBlock(p))); }
function pack(ps, cap, mode) {                                               // ชุดละไม่เกิน Cap · ไม่แยก LPN
  const over = ps.filter(p => p.qty > cap).map(p => ({ ps: [p], t: p.qty, over: true }));
  const ok = ps.filter(p => p.qty <= cap).sort((a, b) => b.qty - a.qty);
  let bins = [];
  if (mode === 'bal') {                                                      // กระจายให้เท่า ๆ กัน ใช้จำนวนพาเลทน้อยสุด
    let n = ok.length ? Math.max(1, Math.ceil(ok.reduce((a, p) => a + p.qty, 0) / cap - 1e-9)) : 0;
    for (;; n++) {
      bins = Array.from({ length: n }, () => ({ ps: [], t: 0 })); let f = true;
      for (const p of ok) { bins.sort((a, b) => a.t - b.t); const b = bins.find(x => x.t + p.qty <= cap + 1e-9); if (!b) { f = false; break; } b.ps.push(p); b.t = r2(b.t + p.qty); }
      if (f) break;
    }
  } else {                                                                   // Best-Fit: เติมชุดให้เต็ม Cap ก่อน เหลือเศษท้ายสุด
    for (const p of ok) { let b = null; for (const x of bins) if (x.t + p.qty <= cap + 1e-9 && (!b || x.t > b.t)) b = x; if (!b) { b = { ps: [], t: 0 }; bins.push(b); } b.ps.push(p); b.t = r2(b.t + p.qty); }
  }
  return over.concat(bins.filter(b => b.ps.length)).map(b => (b.ps.sort((a, c) => CO.compare(a.lpn, c.lpn)), b));
}
function renderOpt() {
  const q = $('#oq').value.toLowerCase(), agg = {};
  rows.forEach(r => { if (!passF(r, FS.o)) return; const k = r.item + '|' + r.wh, a = agg[k] || (agg[k] = { item: r.item, wh: r.wh, hit: !q }); if (q && (r.item + ' ' + nameOf(r.item, r.desc) + ' ' + r.lpn).toLowerCase().includes(q)) a.hit = true; });
  const list = Object.values(agg).filter(a => a.hit).sort((a, b) => { const pr = getPrio(), ra = pr.rank[a.item + '|' + a.wh] || 1e6, rb = pr.rank[b.item + '|' + b.wh] || 1e6; return ra - rb || CO.compare(a.item, b.item) || CO.compare(a.wh, b.wh); }), mode = $('#om').value;
  $('#oList').innerHTML = pageSlice(list, '#oq', 30, q + '|' + mode).map(a => {
    const cap = capOf(a.item, a.wh), ps = palletsOf(a.item, a.wh, FS.o), held = palletsOf(a.item, a.wh, FS.o, true).length - ps.length, sets = pack(ps, cap, mode), tot = r2(ps.reduce((s, p) => s + p.qty, 0));
    return '<details class="card p-3"' + (q ? ' open' : '') + '><summary class="cursor-pointer">' + (getPrio().rank[a.item + '|' + a.wh] ? '<span class="chip wn">#' + getPrio().rank[a.item + '|' + a.wh] + '</span> ' : '<span class="chip ok">OK</span> ') + '<b class="mono">' + esc(a.item) + '</b> ' + esc(nameOf(a.item)) +
      ' <span class="chip">' + esc(a.wh) + '</span> <span class="chip">Cap ' + fmt(cap) + ' · ' + srcOf(a.item) + '</span> <span class="chip">' + ps.length + ' พาเลท → ' + sets.length + ' ชุด</span>' + (ps.some(p => p.hrows.length) ? ' <span class="chip bad">⚠ ' + ps.filter(p => p.hrows.length).length + ' พาเลทมี LOT ค้างตำแหน่งอื่น (นับยอดทั้งพาเลทแล้ว)</span>' : '') + (held ? ' <span class="chip bad">ข้าม ' + held + ' พาเลทที่มี Allocated / Status/Lot Status ไม่ผ่านเงื่อนไข' + (hidMode === 'block' ? ' / มี LOT ค้างตำแหน่งอื่น' : '') + '</span>' : '') + ' <span class="chip">รวม ' + fmt(tot) + '</span></summary><div class="grid gap-2 mt-2">' +
      sets.map((s, i) => { const keep = s.ps.reduce((m, p) => p.qty > m.qty ? p : m, s.ps[0]);
        return '<div class="card p-2"><b>ชุดที่ ' + (i + 1) + '</b> <span class="chip ' + (s.over ? 'bad' : s.t === cap ? 'ok' : 'wn') + '">' + fmt(s.t) + ' / ' + fmt(cap) + (s.over ? ' เกิน Cap' : '') + '</span> <span class="sub">เก็บที่ ' + esc(keep.lpn) + '</span><div class="mt-1 flex flex-wrap gap-1">' +
          s.ps.map(p => '<span class="chip mono' + (p === keep ? ' ok' : '') + '">' + esc(p.lpn) + ' · ' + fmt(p.qty) + (p.locs.size ? ' · ' + esc([...p.locs].join(', ')) : '') + '</span>' + hidChip(p)).join('') + '</div></div>'; }).join('') + '</div></details>';
  }).join('') || '<div class="sub p-6" style="text-align:center">ไม่มีข้อมูล</div>';
}

/* ===================== รวมเลท (เลือกเอง / ให้โปรแกรมหาชุดที่ตรง Cap) ===================== */
const mOk = p => !(p.alloc > 0) && palFok(p) && !hidBlock(p);                          // รวมเลท/ตัดยอดได้เฉพาะพาเลทที่ Allocated = 0
const mSel = new Set();                                   // LPN ที่ติ๊กเลือกไว้
let mDest = '', mLast = null, mPrev = '', mPick = '';
function mCur() { const k = $('#mi').value, i = k.lastIndexOf('|'); return { item: i < 0 ? '' : k.slice(0, i), wh: i < 0 ? '' : k.slice(i + 1) }; }   // คีย์ = Item|WH (ไม่รวมข้ามคลัง)
function mPallets(item, wh) { return buildPals(item, wh, FS.m).sort((a, b) => CO.compare(a.lpn, b.lpn)); }   // พาเลทของ Item (นับทุกแถว/ทุกตำแหน่งของ LPN)
function exactSubset(ps, target, mode) {                        // หาชุด LPN ที่รวมได้ตรง target (ไม่มีตรง = ใกล้สุดแต่ไม่เกิน) · ยอดเท่ากัน = เลือกจำนวน LPN มากที่สุด (ดึงเศษเล็ก ๆ หลายใบมารวมก่อน)
  const S = 100, T = Math.round(target * S);
  if (mode === 'desc') {                                  // วิธีเดิม: ใช้พาเลทใหญ่ก่อน
    const a = ps.map(p => ({ p, w: Math.round(p.qty * S) })).filter(x => x.w > 0 && x.w <= T).sort((x, y) => y.w - x.w);
    const reach = new Int32Array(T + 1).fill(-1); reach[0] = -2;
    a.forEach((x, i) => { for (let s = T; s >= x.w; s--) if (reach[s] < 0 && reach[s - x.w] !== -1) reach[s] = i; });
    let b = T; while (b > 0 && reach[b] < 0) b--;
    const out = []; let s = b; while (s > 0) { const i = reach[s]; out.push(a[i].p); s -= a[i].w; }
    return { picked: out, sum: b / S, exact: b === T };
  }
  const a = ps.map(p => ({ p, w: Math.round(p.qty * S) })).filter(x => x.w > 0 && x.w <= T).sort((x, y) => x.w - y.w), n = a.length, W = T + 1;
  const cnt = new Int32Array(W).fill(-1), tk = new Uint8Array(n * W); cnt[0] = 0;
  a.forEach((x, i) => { for (let s = T; s >= x.w; s--) if (cnt[s - x.w] >= 0 && cnt[s - x.w] + 1 > cnt[s]) { cnt[s] = cnt[s - x.w] + 1; tk[i * W + s] = 1; } });
  let b = T; while (b > 0 && cnt[b] < 0) b--;
  const out = []; let s = b; for (let i = n - 1; i >= 0 && s > 0; i--) if (tk[i * W + s]) { out.push(a[i].p); s -= a[i].w; }
  return { picked: out, sum: b / S, exact: b === T };
}
/* ===== ให้โปรแกรมหาชุดที่ตรง Cap: แบ่งพาเลทที่ Allocated = 0 เป็นชุด แล้วเลือกรวมเลท/ตัดยอด อัตโนมัติทั้งหมด หรือทีละชุด ===== */
function autoPlan(ps, cap, seed, mode) { return autoPlan1(ps, cap, seed, mode === 'desc' ? 'desc' : 'cnt'); }   // cnt = เศษเล็กหลายใบรวมก่อน · desc = พาเลทใหญ่ก่อน (แบบเดิม)
function autoPlan1(ps, cap, seed, mode) {
  let rem = ps.slice(); const sets = [], take = a => { const s = new Set(a); rem = rem.filter(p => !s.has(p)); };
  if (seed.length) {                                                // LPN ที่ติ๊กไว้ = ชุดแรก (โปรแกรมหามาเติมให้ครบ Cap)
    const base = r2(seed.reduce((a, p) => a + p.qty, 0));
    if (base <= cap + 1e-9) { take(seed); const add = base < cap - 1e-9 ? exactSubset(rem, r2(cap - base), mode).picked : []; take(add); sets.push(seed.concat(add)); }
  }
  for (let g = 0; rem.length && g < 500; g++) { const r = exactSubset(rem, cap, mode); if (!r.picked.length) break; take(r.picked); sets.push(r.picked); }   // เต็ม Cap ก่อน แล้วค่อยลดหลั่น
  return { left: rem, sets: sets.map(a => { const pals = a.slice().sort((x, y) => CO.compare(x.lpn, y.lpn)); return { pals, total: r2(pals.reduce((s, p) => s + p.qty, 0)), on: true, state: '', dest: '' }; }) };
}
const bigPal = pals => pals.reduce((m, p) => p.qty > m.qty ? p : m, pals[0]);
function mAuto(mode) {
  const { item, wh } = mCur(); if (!item) return;
  const allP = mPallets(item, wh), ps = allP.filter(mOk), cap = capOf(item, wh), heldA = allP.length - ps.length;
  if (!ps.length) return toast('ไม่มี LPN ที่ Allocated = 0 และ Status = OK ให้จัดชุด');
  const plan = autoPlan(ps, cap, ps.filter(p => mSel.has(p.lpn)), mode);
  if (!plan.sets.length) return toast('ไม่พบ LPN ที่จัดชุดได้โดยไม่เกิน Cap');
  const S = plan.sets, d = document.createElement('dialog'); d.style.width = 'min(800px,96vw)'; d.style.maxHeight = '90vh'; d.style.overflow = 'auto';
  const todo = () => S.filter(s => s.on && !s.state);
  const view = () => {
    const ex = S.filter(s => Math.abs(s.total - cap) < 1e-9).length, t = todo(), tm = t.filter(s => s.pals.length >= 2).length;
    d.innerHTML = '<div class="p-4"><h3 class="font-semibold mb-1">หาชุดที่ตรง Cap (' + (mode === 'desc' ? 'พาเลทใหญ่ก่อน' : 'เศษก่อน') + ') · <span class="mono">' + esc(item) + '</span> ' + esc(nameOf(item)) + ' <span class="chip">' + esc(wh) + '</span></h3>' +
      '<div class="sub mb-3">Cap ' + fmt(cap) + ' · พบ ' + S.length + ' ชุด (เต็ม Cap พอดี ' + ex + ' ชุด)' + (plan.left.length ? ' · ข้าม ' + plan.left.length + ' พาเลทที่เกิน Cap' : '') + (heldA ? ' · ข้าม ' + heldA + ' พาเลทที่ติด Allocated หรือ Status/Lot Status ไม่ผ่านเงื่อนไข' + (hidMode === 'block' ? ' หรือมี LOT ค้างตำแหน่งอื่น' : '') : '') + (ps.some(p => p.hrows.length) ? ' · ⚠ ' + ps.filter(p => p.hrows.length).length + ' พาเลทมี LOT ค้างตำแหน่งอื่น (นับยอดทั้งพาเลทแล้ว)' : '') + ' · เลือก “ทำทั้งหมดอัตโนมัติ” หรือกดรวมเลท/ตัดยอดทีละชุด (ยกเลิกได้จากประวัติ)</div>' +
      '<div class="flex flex-wrap gap-2 mb-3"><button class="btn p" data-a="mrgAll"' + (tm ? '' : ' disabled') + '>รวมเลททั้งหมดที่เลือก (' + tm + ' ชุด)</button><button class="btn p" data-a="cutAll"' + (t.length ? '' : ' disabled') + '>ตัดยอดทั้งหมดที่เลือก (' + t.length + ' ชุด)</button>' +
      '<button class="btn" data-a="all">เลือกทุกชุด</button><button class="btn" data-a="none">ไม่เลือกเลย</button><div class="flex-1"></div><button class="btn" data-a="close">ปิด</button></div>' +
      '<div class="grid gap-2">' + S.map((s, i) => {
        const full = Math.abs(s.total - cap) < 1e-9, done = !!s.state;
        return '<div class="card p-2"' + (done ? ' style="opacity:.75"' : '') + '><div class="flex flex-wrap items-center gap-2"><label class="flex items-center gap-2"><input type="checkbox" data-sel="' + i + '"' + (s.on && !done ? ' checked' : '') + (done ? ' disabled' : '') + '><b>ชุดที่ ' + (i + 1) + '</b></label>' +
          '<span class="chip ' + (full ? 'ok' : 'wn') + '">' + fmt(s.total) + ' / ' + fmt(cap) + (full ? ' ตรง Cap' : ' · ขาด ' + fmt(cap - s.total)) + '</span><span class="sub">' + s.pals.length + ' LPN</span><div class="flex-1"></div>' +
          (done ? (s.state === 'merge' ? '<span class="chip ok">รวมเลทแล้ว → ' + esc(s.dest) + '</span>' : '<span class="chip bad">ตัดยอดแล้ว</span>')
            : '<button class="btn s" data-v="' + i + '">เลือกในตาราง</button><button class="btn s p" data-m="' + i + '"' + (s.pals.length < 2 ? ' disabled title="มี LPN เดียว — ไม่มีอะไรให้รวม"' : '') + '>รวมเลท</button><button class="btn s p" data-c="' + i + '">ตัดยอด</button>') + '</div>' +
          '<div class="mt-1 flex flex-wrap gap-1">' + s.pals.map(p => '<span class="chip mono">' + esc(p.lpn) + ' · ' + fmt(p.qty) + (p.loc.size ? ' · ' + esc([...p.loc].join(', ')) : '') + '</span>' + hidChip(p)).join('') + '</div></div>';
      }).join('') + '</div></div>';
  };
  const mergeOne = s => { const dest = bigPal(s.pals).lpn; mergeSet(s.pals, dest, true); s.state = 'merge'; s.dest = dest; };
  const cutOne = s => { const r = doCut(item, wh, s.pals.flatMap(p => p.rows.map(x => x.id)), true); if (r) s.state = 'cut'; return !!r; };
  const bulk = kind => {
    const t = todo().filter(s => kind === 'cut' || s.pals.length >= 2); if (!t.length) return;
    const skip = todo().length - t.length, np = t.reduce((a, s) => a + s.pals.length, 0), tot = r2(t.reduce((a, s) => a + s.total, 0));
    modal(kind === 'cut' ? 'ยืนยันตัดยอดทั้งหมดที่เลือก' : 'ยืนยันรวมเลททั้งหมดที่เลือก',
      '<div>' + (kind === 'cut' ? 'ตัดยอด' : 'รวมเลท') + ' <b>' + t.length + '</b> ชุด (' + np + ' LPN · รวม ' + fmt(tot) + ' CS)' + (skip ? '<br><span class="sub">ข้าม ' + skip + ' ชุดที่มี LPN เดียว (ไม่มีอะไรให้รวม)</span>' : '') +
      '<br><span class="sub">แต่ละชุดไม่เกิน Cap · ยกเลิกทีละรายการได้จากประวัติ</span>' + hidHtml(t.flatMap(s => s.pals)) + '</div>',
      [['ยกเลิก'], ['ยืนยัน', 'p', () => {
        let n = 0; t.forEach(s => { if (kind === 'cut' ? cutOne(s) : (mergeOne(s), true)) n++; });
        mSel.clear(); mDest = ''; refresh(); toast((kind === 'cut' ? 'ตัดยอด ' : 'รวมเลท ') + n + ' ชุดเรียบร้อย'); view();
      }]]);
  };
  d.addEventListener('click', e => {
    const b = e.target.closest('button'), a = b && b.dataset.a;
    if (a === 'close') return d.close();
    if (a === 'all' || a === 'none') { S.forEach(s => { if (!s.state) s.on = a === 'all'; }); return view(); }
    if (a === 'mrgAll') return bulk('merge');
    if (a === 'cutAll') return bulk('cut');
    if (b && b.dataset.m !== undefined) { const s = S[+b.dataset.m]; return hidWarn(s.pals, () => { mergeOne(s); refresh(); toast('รวมเลทเข้า ' + s.dest + ' แล้ว'); view(); }, 'รวมเลท · พาเลทมี LOT ค้างตำแหน่งอื่น'); }
    if (b && b.dataset.c !== undefined) { const s = S[+b.dataset.c]; return hidWarn(s.pals, () => { if (cutOne(s)) { refresh(); toast('ตัดยอด ' + fmt(s.total) + ' CS เรียบร้อย'); } view(); }, 'ตัดยอด · พาเลทมี LOT ค้างตำแหน่งอื่น'); }
    if (b && b.dataset.v !== undefined) { const s = S[+b.dataset.v]; mSel.clear(); s.pals.forEach(p => mSel.add(p.lpn)); mDest = bigPal(s.pals).lpn; d.close(); renderMrg(); toast('เลือก ' + s.pals.length + ' LPN ในตารางแล้ว'); }
  });
  d.addEventListener('change', e => { const c = e.target.closest('[data-sel]'); if (c) { S[+c.dataset.sel].on = c.checked; view(); } });
  d.addEventListener('close', () => d.remove());
  view(); document.body.appendChild(d); d.showModal();
}
function recHtml(m) {                                     // แสดงว่ารวมมาจาก LPN ไหน / Case On Hand เท่าไร
  return '<div><b>รวมเข้า LPN ' + esc(m.dest) + '</b> @ ' + esc(m.destLoc || '—') + ' · Item <span class="mono">' + esc(m.item) + '</span> ' + esc(m.name) +
    ' · <span class="chip ' + (m.total === m.cap ? 'ok' : 'wn') + '">' + fmt(m.total) + ' / ' + fmt(m.cap) + '</span> <span class="sub">' + esc(m.at) + '</span></div>' +
    '<div class="overflow-x-auto mt-2"><table><thead><tr><th>LPN ต้นทาง</th><th>Location</th><th>Lot (ERP / DLD)</th><th class="r">Case On Hand</th><th>สถานะ</th></tr></thead><tbody>' +
    m.src.map(s => s.lots.map((l, i) => '<tr>' + (i ? '<td></td><td></td>' : '<td class="mono"><b>' + esc(s.lpn) + '</b></td><td>' + esc(s.loc || '—') + '</td>') +
      '<td class="mono">' + esc(l.lot) + (l.lot2 ? ' / ' + esc(l.lot2) : '') + (l.loc ? '<div class="sub">@ ' + esc(l.loc) + '</div>' : '') + '</td><td class="r mono">' + fmt(l.qty) + '</td><td>' +
      (i ? '' : s.lpn === m.dest ? '<span class="chip ok">เก็บ (ปลายทาง)</span>' : '<span class="chip">ย้ายเข้า ' + esc(m.dest) + '</span>') + '</td></tr>').join('')).join('') +
    '</tbody></table></div><div class="sub mt-1">สูตร: ' + esc(m.src.map(s => s.lpn + ' (' + fmt(s.qty) + ')').join(' + ')) + ' = ' + fmt(m.total) + '</div>';
}
function renderMrg() {
  const q = $('#mq').value.toLowerCase(), set = {};
  rows.forEach(r => { const k = r.item + '|' + r.wh; if (!set[k] && passF(r, FS.m) && (!q || (r.item + ' ' + nameOf(r.item, r.desc)).toLowerCase().includes(q))) set[k] = 1; });
  renderPrio(); const pr = getPrio(), rk = k => pr.rank[k] || 1e6, keys = Object.keys(set).sort((a, b) => rk(a) - rk(b) || CO.compare(a, b)).slice(0, 300), sel = $('#mi'), want = mPick || sel.value; mPick = '';
  sel.innerHTML = keys.map(k => { const i = k.lastIndexOf('|'); return '<option value="' + esc(k) + '">' + (pr.rank[k] ? '#' + pr.rank[k] + ' · ' : 'OK · ') + esc(k.slice(0, i)) + ' · ' + esc(k.slice(i + 1)) + ' · ' + esc(nameOf(k.slice(0, i))) + '</option>'; }).join('');
  sel.value = keys.includes(want) ? want : (keys[0] || '');
  if (sel.value !== mPrev) { mSel.clear(); mDest = ''; mPrev = sel.value; }
  const key = sel.value, ix = key.lastIndexOf('|'), item = ix < 0 ? '' : key.slice(0, ix), mwh = ix < 0 ? '' : key.slice(ix + 1), ps = item ? mPallets(item, mwh) : [], cap = item ? capOf(item, mwh) : 0;
  [...mSel].forEach(l => { if (!ps.some(p => p.lpn === l && mOk(p))) mSel.delete(l); });
  const ch = ps.filter(p => mSel.has(p.lpn)), tot = r2(ch.reduce((a, p) => a + p.qty, 0));
  if (!mSel.has(mDest)) mDest = ch.length ? ch.reduce((m, p) => p.qty > m.qty ? p : m).lpn : '';
  const st = tot === cap ? ['ok', 'ตรง Cap พอดี'] : tot > cap ? ['bad', 'เกิน Cap ' + fmt(tot - cap)] : ['wn', 'ขาดอีก ' + fmt(cap - tot)];
  const heldN = ps.filter(p => !mOk(p)).length, hidN = ps.filter(p => p.hrows.length).length;
  $('#mSum').innerHTML = item ? '<b>เลือก ' + ch.length + ' LPN</b> · รวม <b class="mono">' + fmt(tot) + '</b> / Cap ' + fmt(cap) + ' (' + srcOf(item) + ') <span class="chip ' + st[0] + '">' + st[1] + '</span>' + ((GRP[key] || {}).ok ? ' <span class="chip ok">Item OK</span>' : '') + (heldN ? ' <span class="chip bad">ข้าม ' + heldN + ' LPN ที่มี Allocated / Status/Lot Status ไม่ผ่านเงื่อนไข' + (hidMode === 'block' ? ' / มี LOT ค้างตำแหน่งอื่น' : '') + '</span>' : '') + (hidN ? ' <span class="chip bad" title="ยอด LPN คือยอดจริงทั้งพาเลทรวมทุกตำแหน่ง">⚠ ' + hidN + ' LPN มี LOT ค้างตำแหน่งอื่น</span>' : '') : '';
  const full = Math.abs(tot - cap) < 1e-9, pct = cap ? Math.min(100, tot / cap * 100) : 0, pc = tot > cap + 1e-9 ? 'var(--bad)' : full ? 'var(--ok)' : 'var(--wn)';
  $('#mPrev').innerHTML = ch.length ? '<div class="card p-3" style="border-color:' + pc + '"><div class="flex flex-wrap gap-4 items-center">' +
    '<div><div class="sub">ยอด Case On Hand หลังรวม (ตัวอย่าง ยังไม่รวมจริง)</div><div class="text-xl font-semibold mono">' + fmt(tot) + ' <span class="sub">/ Cap ' + fmt(cap) + '</span></div></div>' +
    '<div><span class="chip ' + st[0] + '">' + (full ? 'เต็ม Cap พอดี' : tot > cap ? 'เกิน Cap ' + fmt(tot - cap) + ' (รวมไม่ได้)' : 'น้อยกว่า Cap · ขาดอีก ' + fmt(cap - tot)) + '</span><div class="bar" style="width:180px"><i style="width:' + pct + '%;background:' + pc + '"></i></div></div>' +
    '<div class="sub">เก็บที่ LPN <b class="mono">' + esc(mDest || '—') + '</b> · ' + ch.length + ' LPN</div></div>' + hidHtml(ch) +
    '<div class="sub mt-2">สูตร: ' + esc(ch.map(p => p.lpn + ' (' + fmt(p.qty) + ')').join(' + ')) + ' = ' + fmt(tot) + '</div>' +
    (!full && tot < cap && !ps.some(p => mOk(p) && !mSel.has(p.lpn) && p.qty <= cap - tot + 1e-9) ? '<div class="mt-1"><span class="chip wn">รวมต่อไม่ได้แล้ว — ไม่มี LPN ที่เติมได้โดยไม่เกิน Cap</span> <span class="sub">กด “ตัดยอด…” ได้เลย</span></div>' : '') + '</div>' : '';
  $('#bMrg').disabled = !(ch.length >= 2 && tot <= cap + 1e-9 && ch.every(mOk));
  { const cur = !$('#mi').value ? 0 : mSel.size < 2 ? 1 : !mDest ? 2 : 3; $$('#mStp li').forEach((li, k) => { li.className = k < cur ? 'done' : k === cur ? 'cur' : ''; }); }
  $('#bMCut').disabled = !(ch.length >= 1 && tot > 0 && tot <= cap + 1e-9 && ch.every(mOk));          // ตัดยอดได้เมื่อยอดเท่ากับหรือน้อยกว่า Cap (ไม่เกิน)
  $('#mTb').innerHTML = ps.map(p => {
    const on = mSel.has(p.lpn), ok = mOk(p), lots = [...new Set(p.rows.map(r => r.lot))];
    return '<tr' + (ok ? '' : ' style="opacity:.6"') + '><td><input type="checkbox" data-m="' + esc(p.lpn) + '"' + (on ? ' checked' : '') + (ok ? '' : ' disabled title="' + (p.alloc > 0 ? 'มี Allocated' : hidBlock(p) ? 'มี LOT ค้างตำแหน่งอื่น (โหมดบล็อก)' : 'Status/Lot Status ไม่ผ่านเงื่อนไข') + ' — รวมเลทไม่ได้"') + '></td><td class="mono"><b>' + esc(p.lpn) + '</b>' + (p.hrows.length ? '<div>' + hidChip(p) + '</div>' : '') + '</td><td>' + esc([...p.loc].join(', ') || '—') + '</td>' +
      '<td class="mono">' + esc(lots.slice(0, 3).join(', ')) + (lots.length > 3 ? ' +' + (lots.length - 3) : '') + '</td><td class="r mono"><b>' + fmt(p.qty) + '</b>' + (p.hrows.length ? '<div class="sub">เห็น ' + fmt(p.vq) + ' + ค้าง ' + fmt(p.hq) + '</div>' : '') + fillBar(p.qty, cap) + '</td>' +
      '<td class="r mono">' + (p.alloc <= 0 ? '<span class="sub">0</span>' : '<span class="chip bad">' + fmt(p.alloc) + '</span>' + (p.qty - p.alloc > 1e-9 ? '<div class="sub" style="color:var(--bad)">จองบางล็อต · ต้องเคลียร์ทั้งพาเลท</div>' : '<div class="sub" style="color:var(--bad)">จองทั้งพาเลท</div>')) + '</td>' +
      '<td>' + palFs(p) + '</td><td><label class="flex items-center gap-1"><input type="radio" name="md" data-md="' + esc(p.lpn) + '"' + (mDest === p.lpn ? ' checked' : '') + (on ? '' : ' disabled') + '> เก็บที่ LPN นี้</label></td></tr>';
  }).join('') || '<tr><td colspan="8" class="sub" style="text-align:center;padding:30px">ไม่มีพาเลทของ Item นี้</td></tr>';
  $('#mRes').innerHTML = mLast ? '<div class="card p-3" style="border-color:var(--ok)"><div class="font-semibold mb-1">ผลการรวมเลทล่าสุด</div>' + recHtml(mLast) +
    (mLast.removed ? '<div class="flex gap-2 items-center mt-2"><span class="chip ' + (Math.abs(mLast.total - mLast.cap) < 1e-9 ? 'ok">เต็ม Cap พอดี' : 'wn">น้อยกว่า Cap') + '</span><span class="chip ok">นำยอด ' + fmt(mLast.total) + ' ออกจากสต็อกแล้ว</span></div>' : '') + '</div>' : '';
  $('#cHist').innerHTML = histF(cuts, cKey, '#chq', '#chInfo', '#chDelF', 30).map(c => '<details class="card p-3"><summary class="cursor-pointer flex flex-wrap items-center gap-2"><span class="tg sub">▸</span><span class="chip bad">ตัดยอด</span> <b class="mono">' + esc(c.item) + '</b> ' + esc(c.name) + ' · ' + byOrig(c.removed).length + ' LPN เดิม · ' + fmt(c.total) + ' / ' + fmt(c.cap) + ' <span class="chip">' + esc(c.wh) + '</span> <span class="sub">' + esc(c.at) + '</span><button class="btn s d" style="margin-left:auto" data-cu="' + c.id + '">ยกเลิกการตัดยอด</button></summary><div class="mt-2">' +
    '<div class="overflow-x-auto"><table><thead><tr><th>LPN เดิม (ก่อนรวม)</th><th>รวมเข้า LPN</th><th>Location</th><th>Lot (ERP / DLD)</th><th class="r">Case On Hand</th></tr></thead><tbody>' +
    c.removed.map(r => '<tr><td class="mono"><b>' + esc(origOf(r)) + '</b></td><td class="mono">' + (origOf(r) !== r.lpn ? esc(r.lpn) : '<span class="sub">—</span>') + '</td><td>' + esc(r.loc || '—') + '</td><td class="mono">' + esc(r.lot) + (r.lot2 ? ' / ' + esc(r.lot2) : '') + '</td><td class="r mono">' + fmt(r.qty) + '</td></tr>').join('') +
    '</tbody></table></div><div class="sub mt-1">สูตร: ' + esc(byOrig(c.removed).map(o => o.lpn + ' (' + fmt(o.qty) + ')').join(' + ')) + ' = ' + fmt(c.total) + '</div>' +
    '<div class="flex gap-2 mt-2"><button class="btn s" data-ce="' + c.id + '">Export Excel</button><button class="btn s d" data-cdel="' + c.id + '">ลบประวัติ (สต็อกคงเดิม)</button></div></div></details>').join('') || '<div class="sub">' + (cuts.length ? 'ไม่พบรายการที่ค้นหา' : 'ยังไม่มีประวัติการตัดยอด') + '</div>';
  $('#mHist').innerHTML = histF(merges, mKey, '#mhq', '#mhInfo', '#mhDelF', 20).map(m => '<details class="card p-3"><summary class="cursor-pointer"><b class="mono">' + esc(m.dest) + '</b> ← ' + m.src.length + ' LPN · ' + esc(m.item) + ' · ' + fmt(m.total) + ' / ' + fmt(m.cap) + ' <span class="sub">' + esc(m.at) + '</span></summary><div class="mt-2">' + recHtml(m) +
    '<div class="flex gap-2 mt-2"><button class="btn s" data-me="' + m.id + '">Export Excel</button><button class="btn s d" data-mu="' + m.id + '">ยกเลิกการรวม (คืนสต็อก + LPN เดิม)</button><button class="btn s d" data-mdel="' + m.id + '">ลบประวัติ (สต็อกคงเดิม)</button></div></div></details>').join('') || '<div class="sub">' + (merges.length ? 'ไม่พบรายการที่ค้นหา' : 'ยังไม่มีประวัติการรวมเลท') + '</div>';
}
function doMerge() {
  const { item, wh } = mCur(), ch = mPallets(item, wh).filter(p => mSel.has(p.lpn));
  if (ch.length < 2 || !mSel.has(mDest)) return;
  mergeSet(ch, mDest);
}
function mergeSet(ch, mDest, quiet) {                          // รวมพาเลท ch เข้า LPN ปลายทาง (quiet = ไม่รีเฟรช/ไม่แจ้งเตือน ใช้กับโหมดอัตโนมัติ)
  if (ch.some(p => !mOk(p))) return toast('มี LPN ที่ Allocated > 0 หรือ Status/Lot Status ไม่ผ่านเงื่อนไข — รวมเลทไม่ได้');
  if (r2(ch.reduce((a, p) => a + p.qty, 0)) > capOf(ch[0].rows[0].item, ch[0].wh) + 1e-9) return toast('ยอดรวมเกิน Cap — รวมเลทไม่ได้');
  const item = ch[0].rows[0].item, tot = r2(ch.reduce((a, p) => a + p.qty, 0)), dp = ch.find(p => p.lpn === mDest), destLoc = (dp.rows.find(r => !(dp.hrows || []).includes(r)) || dp.rows[0]).loc || '';
  const rec = { id: uid(), ts: Date.now(), at: new Date().toLocaleString('th-TH'), item, name: nameOf(item), wh: dp.wh, cap: capOf(item, dp.wh), dest: mDest, destLoc, total: tot, moved: [],
    src: ch.map(p => ({ lpn: p.lpn, loc: [...p.loc].join(', '), qty: p.qty, hid: (p.hrows || []).length, lots: p.rows.map(r => ({ lot: r.lot, lot2: r.lot2, qty: r.qty, ls: r.ls || '', loc: r.loc || '' })) })) };
  ch.forEach(p => {
    if (p.lpn === mDest) return;
    p.rows.forEach(r => { rec.moved.push({ id: r.id, lpn: r.lpn, loc: r.loc, from: r.from || '', orig: r.orig || '' }); r.orig = r.orig || r.lpn; r.from = r.lpn; r.lpn = mDest; r.loc = destLoc; });   // ย้ายสต็อกเข้า LPN ปลายทาง (Lot เดิมคงไว้)
    log('รวมเลท', { item, lpn: p.lpn, lot: p.rows.map(r => r.lot).join(', '), qty: p.qty, wh: p.wh }, '→ ' + mDest + ' (รวม ' + fmt(tot) + '/' + fmt(rec.cap) + ')');
  });
  const ids = new Set(ch.flatMap(p => p.rows.map(r => r.id)));            // รวมเสร็จ → นำยอดออกจากสต็อกทันที (ไม่ต้องตัดยอดซ้ำ) · เก็บสำเนาไว้ใน rec.removed เพื่อยกเลิกการรวมแล้วคืนสต็อก
  rec.removed = rows.filter(r => ids.has(r.id)).map(r => ({ ...r }));
  rows = rows.filter(r => !ids.has(r.id));
  merges.unshift(rec); mLast = rec;
  if (!quiet) { mSel.clear(); refresh(); toast('รวมเลทเข้า ' + rec.dest + ' แล้ว · นำยอด ' + fmt(tot) + ' ออกจากสต็อก'); autoNext(); }
  return rec;
}
function undoMerge(id, quiet) {
  const rec = merges.find(m => m.id === id); if (!rec) return;
  if (rec.removed) { const have = new Set(rows.map(r => r.id)); rec.removed.forEach(r => { if (!have.has(r.id)) rows.push({ ...r }); }); }   // คืนสต็อกที่นำออกตอนรวม
  const mp = {}; rows.forEach(r => mp[r.id] = r);
  rec.moved.forEach(x => { const r = mp[x.id]; if (r) { r.lpn = x.lpn; r.loc = x.loc; if (x.from) r.from = x.from; else delete r.from; if (x.orig) r.orig = x.orig; else delete r.orig; } });
  merges = merges.filter(m => m !== rec); if (mLast === rec) mLast = null;
  log('ยกเลิกรวมเลท', { item: rec.item, lpn: rec.dest, lot: '', qty: rec.total, wh: rec.wh }, 'คืน LPN ต้นทาง');
  if (!quiet) { refresh(); toast('ยกเลิกการรวมเลทแล้ว'); }
}
function undoAllMerges() {                                      // ย้อนจากรายการใหม่สุดไปเก่าสุด (กันกรณีรวมซ้อนกัน)
  const n = merges.length; merges.slice().forEach(m => undoMerge(m.id, true)); refresh(); toast('ยกเลิกการรวมเลททั้งหมด ' + n + ' รายการแล้ว');
}

/* ===================== ตัดยอด (ครบ Cap พอดี → ตัดออกจากสต็อก) ===================== */
const origOf = r => r.orig || r.from || r.lpn;                               // เลขพาเลทเดิมก่อนรวม
function byOrig(rs) {                                              // จัดกลุ่มตามพาเลทเดิม (ไม่ยึดตัวใดเป็นหลัก)
  const m = new Map(); rs.forEach(r => { const k = origOf(r); const o = m.get(k) || { lpn: k, qty: 0, rows: [] }; o.qty = r2(o.qty + r.qty); o.rows.push(r); m.set(k, o); });
  return [...m.values()].sort((a, b) => CO.compare(a.lpn, b.lpn));
}
function cutPrompt(item, wh, rs, hp) {                                  // rs = แถวสต็อกที่จะตัด (ของ LPN ที่เลือก)
  const tot = r2(rs.reduce((a, r) => a + r.qty, 0)), cap = capOf(item, wh), lpns = byOrig(rs).map(o => o.lpn + ' (' + fmt(o.qty) + ')');
  if (rs.some(r => !fOk(r))) return toast('ตัดยอดไม่ได้ — Status/Lot Status ไม่ผ่านเงื่อนไข');
  if (rs.some(r => aOf(r) > 0)) return toast('ตัดยอดไม่ได้ — มี Allocated > 0 (ต้องเป็น 0 ก่อน)');
  if (tot <= 0 || tot > cap + 1e-9) return toast('ตัดยอดได้เฉพาะเมื่อยอดรวมไม่เกิน Cap (' + fmt(tot) + ' / ' + fmt(cap) + ')');
  modal('ยืนยันการตัดยอด', '<div>Item <b class="mono">' + esc(item) + '</b> ' + esc(nameOf(item)) + ' · ' + esc(wh) + '<br>พาเลทเดิม: ' + lpns.map(l => '<span class="mono">' + esc(l) + '</span>').join(' + ') +
    '<br>ยอดตัด <b>' + fmt(tot) + '</b> / Cap ' + fmt(cap) + ' ' + (Math.abs(tot - cap) < 1e-9 ? '<span class="chip ok">เต็ม Cap พอดี</span>' : '<span class="chip wn">น้อยกว่า Cap · ขาดอีก ' + fmt(cap - tot) + '</span>') +
    '<br><span class="sub">สต็อก ' + rs.length + ' แถวจะถูกตัดออกจากระบบ · ยกเลิกได้จากประวัติการตัดยอด</span>' + hidHtml(hp || []) + '</div>',
    [['ยกเลิก'], ['ยืนยันตัดยอด', 'p', () => doCut(item, wh, rs.map(r => r.id))]]);
}
function doCut(item, wh, ids, quiet) {
  const set = new Set(ids), rs = rows.filter(r => set.has(r.id)); if (!rs.length) return;
  const tot = r2(rs.reduce((a, r) => a + r.qty, 0)), cap = capOf(item, wh);
  if (rs.some(r => aOf(r) > 0)) return toast('ตัดยอดไม่ได้ — มี Allocated > 0');
  if (tot <= 0 || tot > cap + 1e-9) return toast('ยอดเกิน Cap — ยกเลิกการตัดยอด');
  const rec = { id: uid(), ts: Date.now(), at: new Date().toLocaleString('th-TH'), item, name: nameOf(item), wh, cap, total: tot, lpns: byOrig(rs).map(o => o.lpn), removed: rs.map(r => ({ ...r })) };
  rows = rows.filter(r => !set.has(r.id));
  cuts.unshift(rec);
  byOrig(rs).forEach(o => { const l = o.lpn, x = o.rows; log('ตัดยอด', { item, lpn: l, lot: x.map(r => r.lot).join(', '), qty: r2(x.reduce((a, r) => a + r.qty, 0)), wh }, (Math.abs(tot - cap) < 1e-9 ? 'เต็ม Cap ' : 'น้อยกว่า Cap ') + fmt(tot) + '/' + fmt(cap)); });
  if (!quiet) { mSel.clear(); mDest = ''; refresh(); toast('ตัดยอด ' + fmt(tot) + ' CS เรียบร้อย'); autoNext(); }
  return rec;
}
function undoCut(id, quiet) {
  const rec = cuts.find(c => c.id === id); if (!rec) return;
  rows = rows.concat(rec.removed.map(r => ({ ...r })));
  cuts = cuts.filter(c => c !== rec);
  log('ยกเลิกตัดยอด', { item: rec.item, lpn: rec.lpns.join(', '), lot: '', qty: rec.total, wh: rec.wh }, 'คืนสต็อก');
  if (!quiet) { refresh(); toast('ยกเลิกการตัดยอดแล้ว คืนสต็อกแล้ว'); }
}
function undoAllCuts() {
  const n = cuts.length; cuts.slice().forEach(c => undoCut(c.id, true)); refresh(); toast('ยกเลิกการตัดยอดทั้งหมด ' + n + ' รายการ คืนสต็อกแล้ว');
}

/* ===================== Export ใบงาน รวมเลท / ตัดยอด (.xlsx · มีเส้นขอบ/สี ตามแบบที่กำหนด) ===================== */
/* เขียนไฟล์ .xlsx เองโดยไม่พึ่งไลบรารี (ไลบรารี SheetJS ฟรีเขียนสี/เส้นขอบไม่ได้) */
const XL = (() => {
  const enc = new TextEncoder();
  const crcT = (() => { const t = new Uint32Array(256); for (let n = 0; n < 256; n++) { let c = n; for (let k = 0; k < 8; k++) c = c & 1 ? 0xEDB88320 ^ (c >>> 1) : c >>> 1; t[n] = c >>> 0; } return t; })();
  const crc32 = b => { let c = 0xFFFFFFFF; for (let i = 0; i < b.length; i++) c = crcT[(c ^ b[i]) & 255] ^ (c >>> 8); return (c ^ 0xFFFFFFFF) >>> 0; };
  const u16 = v => [v & 255, (v >>> 8) & 255], u32 = v => [v & 255, (v >>> 8) & 255, (v >>> 16) & 255, (v >>> 24) & 255];
  function zip(files) {                                              // ZIP แบบไม่บีบอัด (store)
    const parts = [], cen = []; let off = 0;
    files.forEach(f => {
      const nm = enc.encode(f.name), data = enc.encode(f.text), crc = crc32(data), sz = data.length;
      const lh = Uint8Array.from([0x50, 0x4b, 3, 4, ...u16(20), ...u16(0x0800), ...u16(0), ...u16(0), ...u16(0x21), ...u32(crc), ...u32(sz), ...u32(sz), ...u16(nm.length), ...u16(0)]);
      parts.push(lh, nm, data);
      cen.push(Uint8Array.from([0x50, 0x4b, 1, 2, ...u16(20), ...u16(20), ...u16(0x0800), ...u16(0), ...u16(0), ...u16(0x21), ...u32(crc), ...u32(sz), ...u32(sz), ...u16(nm.length), ...u16(0), ...u16(0), ...u16(0), ...u16(0), ...u32(0), ...u32(off)]), nm);
      off += lh.length + nm.length + sz;
    });
    const cs = cen.reduce((a, x) => a + x.length, 0);
    const end = Uint8Array.from([0x50, 0x4b, 5, 6, 0, 0, 0, 0, ...u16(files.length), ...u16(files.length), ...u32(cs), ...u32(off), 0, 0]);
    return new Blob([...parts, ...cen, end], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
  }
  const x = v => String(v).replace(/[&<>"]/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c])).replace(/[\u0000-\u0008\u000b\u000c\u000e-\u001f]/g, '');
  const colL = c => String.fromCharCode(64 + c);                      // 1..26 -> A..Z
  /* สไตล์: f 0=Tahoma11 / 1=Arial10หนา · fill 0=ไม่มี / 1=เหลือง · b บิตเส้นขอบหนา L1 R2 T4 B8 · 16=เส้นบางรอบช่อง · 32=เส้นบางเฉพาะแนวตั้ง · h แนวนอน · v แนวตั้ง */
  function build(sheets) {
    const xfs = [], xmap = {}, bds = [0], bmap = { 0: 0 };
    const sid = s => { const k = (s.f || 0) + '|' + (s.fill || 0) + '|' + (s.b || 0) + '|' + (s.h || '') + '|' + (s.v || ''); if (!(k in xmap)) { xmap[k] = xfs.length; xfs.push(s); if (s.b && !(s.b in bmap)) { bmap[s.b] = bds.length; bds.push(s.b); } } return xmap[k]; };
    sid({});
    const sx = sheets.map(sh => {
      const rows = {};
      sh.cells.forEach(c => { (rows[c.r] || (rows[c.r] = [])).push(c); });
      const body = Object.keys(rows).map(Number).sort((a, b) => a - b).map(r => {
        const cs = rows[r].sort((a, b) => a.c - b.c).map(c => {
          const ref = colL(c.c) + r, st = sid(c.s || {});
          if (c.v === undefined || c.v === null || c.v === '') return '<c r="' + ref + '" s="' + st + '"/>';
          if (typeof c.v === 'number') return '<c r="' + ref + '" s="' + st + '"><v>' + c.v + '</v></c>';
          return '<c r="' + ref + '" s="' + st + '" t="inlineStr"><is><t xml:space="preserve">' + x(c.v) + '</t></is></c>';
        }).join('');
        return '<row r="' + r + '"' + (sh.rowH[r] ? ' ht="' + sh.rowH[r] + '" customHeight="1"' : '') + '>' + cs + '</row>';
      }).join('');
      const brk = sh.breaks.length ? '<rowBreaks count="' + sh.breaks.length + '" manualBreakCount="' + sh.breaks.length + '">' + sh.breaks.map(b => '<brk id="' + b + '" max="16383" man="1"/>').join('') + '</rowBreaks>' : '';
      const mg = sh.merges && sh.merges.length ? '<mergeCells count="' + sh.merges.length + '">' + sh.merges.map(m => '<mergeCell ref="' + m + '"/>').join('') + '</mergeCells>' : '';
      return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' + (sh.fit ? '<sheetPr><pageSetUpPr fitToPage="1"/></sheetPr>' : '') + '<dimension ref="A1:' + (sh.lastCol || 'F') + sh.last + '"/><sheetViews><sheetView workbookViewId="0"/></sheetViews><sheetFormatPr defaultRowHeight="' + (sh.defH || 13.8) + '"' + (sh.defH ? ' customHeight="1"' : '') + '/>' +
        '<cols>' + sh.cols.map((w, i) => '<col min="' + (i + 1) + '" max="' + (i + 1) + '" width="' + w + '" customWidth="1"/>').join('') + '</cols><sheetData>' + body + '</sheetData>' + mg +
        '<pageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.3" footer="0.3"/><pageSetup paperSize="9" orientation="portrait"' + (sh.fit ? ' fitToWidth="1" fitToHeight="0"' : '') + '/>' + brk + '</worksheet>';
    });
    const side = (on, n, thin) => on ? '<' + n + ' style="medium"><color indexed="64"/></' + n + '>' : thin ? '<' + n + ' style="thin"><color indexed="64"/></' + n + '>' : '<' + n + '/>';
    const styles = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' +
      '<fonts count="4"><font><sz val="11"/><name val="Tahoma"/><family val="2"/></font><font><b/><sz val="10"/><color rgb="FF000000"/><name val="Arial"/><family val="2"/></font><font><sz val="14"/><name val="Angsana New"/><family val="1"/></font><font><b/><sz val="14"/><name val="Angsana New"/><family val="1"/></font></fonts>' +
      '<fills count="4"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill><fill><patternFill patternType="solid"><fgColor rgb="FFFFFF00"/><bgColor indexed="64"/></patternFill></fill><fill><patternFill patternType="solid"><fgColor rgb="FFB4C6E7"/><bgColor indexed="64"/></patternFill></fill></fills>' +
      '<borders count="' + bds.length + '">' + bds.map(m => '<border>' + side(m & 1, 'left', m & 48) + side(m & 2, 'right', m & 48) + side(m & 4, 'top', m & 16) + side(m & 8, 'bottom', m & 16) + '<diagonal/></border>').join('') + '</borders>' +
      '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>' +
      '<cellXfs count="' + xfs.length + '">' + xfs.map(s => '<xf numFmtId="0" fontId="' + (s.f || 0) + '" fillId="' + (s.fill === 2 ? 3 : s.fill ? 2 : 0) + '" borderId="' + bmap[s.b || 0] + '" xfId="0" applyFont="1" applyFill="1" applyBorder="1"' + (s.h || s.v ? ' applyAlignment="1"><alignment' + (s.h ? ' horizontal="' + s.h + '"' : '') + (s.v ? ' vertical="' + s.v + '"' : '') + '/></xf>' : '/>')).join('') + '</cellXfs>' +
      '<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>';
    const files = [
      { name: '[Content_Types].xml', text: '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>' + sheets.map((s, i) => '<Override PartName="/xl/worksheets/sheet' + (i + 1) + '.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>').join('') + '</Types>' },
      { name: '_rels/.rels', text: '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>' },
      { name: 'xl/workbook.xml', text: '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets>' + sheets.map((s, i) => '<sheet name="' + x(s.name) + '" sheetId="' + (i + 1) + '" r:id="rId' + (i + 1) + '"/>').join('') + '</sheets></workbook>' },
      { name: 'xl/_rels/workbook.xml.rels', text: '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' + sheets.map((s, i) => '<Relationship Id="rId' + (i + 1) + '" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet' + (i + 1) + '.xml"/>').join('') + '<Relationship Id="rId' + (sheets.length + 1) + '" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>' },
      { name: 'xl/styles.xml', text: styles }
    ].concat(sx.map((t, i) => ({ name: 'xl/worksheets/sheet' + (i + 1) + '.xml', text: t })));
    return zip(files);
  }
  /* จัดหน้าใบงาน: หัวตารางซ้ำทุกหน้า (หน้าละ 50 แถว) · ไม่ตัดกลุ่มข้ามหน้า · กลุ่ม = LPN ที่รวมเข้าด้วยกัน */
  function sheet(name, title, itemLine, cap, groups) {
    const cells = [], rowH = {}, breaks = [], put = (r, c, v, s) => cells.push({ r, c, v, s });
    put(1, 1, title);
    ['A', 'B', 'C', 'D'].forEach((_, i) => put(2, i + 1, i ? '' : itemLine, { fill: 1, h: i ? '' : 'left' }));
    const head = r => { rowH[r] = 15; ['LPN', 'LotERP', 'LotDld', 'CTN'].forEach((t, i) => put(r, i + 1, t, { f: 1, h: 'center', v: 'center' })); put(r, 5, 'CAP ' + cap, { f: 1, fill: 1, h: 'center', v: 'center' }); };
    head(4);
    let r = 5, pageEnd = 51, top = 5;                                  // หน้าแรกถึงแถว 51 · หน้าถัดไปละ 50 แถว
    groups.forEach(g => {
      const n = g.pals.reduce((a, p) => a + Math.max(1, p.lots.length), 0);
      let gap = r > top ? 1 : 0;                                       // เว้น 1 แถวว่างระหว่างกลุ่ม (กลุ่ม = LPN ที่รวมเข้าด้วยกัน) กันหน้างานสับสน
      if (r + gap + n - 1 > pageEnd && r > top) { breaks.push(pageEnd); r = pageEnd + 1; head(r); top = ++r; pageEnd += 50; gap = 0; }
      while (r + gap + n - 1 > pageEnd) pageEnd += 50;                 // กลุ่มใหญ่กว่าหนึ่งหน้า: ปล่อยให้ Excel ตัดเอง
      r += gap;
      const g0 = r, g1 = r + n - 1;
      g.pals.forEach(p => {
        const lots = p.lots.length ? p.lots : [{ lot: '', lot2: '', qty: 0 }], p0 = r, p1 = r + lots.length - 1;
        lots.forEach((l, i) => {
          const f = r === p0, e = r === p1, T = f ? 4 : 0, B = e ? 8 : 0;
          put(r, 1, p.lpn, { b: 1 | T | B }); put(r, 2, l.lot, { b: T | B }); put(r, 3, l.lot2 || '', { b: T | B });
          put(r, 4, l.qty, { b: 2 | T | B, h: 'center' });
          put(r, 5, e ? p.total : '', { b: 3 | T | B, h: 'center' });
          put(r, 6, r === g1 ? g.total : '', { b: 3 | (r === g0 ? 4 : 0) | (r === g1 ? 8 : 0), h: 'center' });
          r++;
        });
      });
    });
    return { name, cells, rowH, breaks, cols: [12, 12.1, 13.2, 9, 7.2, 6.7], last: r - 1 };
  }
  /* ใบงานรวมเลท (รูปแบบใหม่): หัวเรื่อง + ใบงานที่ · ต่อกลุ่ม: Location/Lot DLD/Lot Number/Status/CTN + รวม + จัดเก็บ (ช่องเขียนพาเลทใหม่) · ท้ายใบ: ปล่อย/เก็บ/ได้คืน */
  function work(name, title, no, itemLine, groups, sum) {
    const cells = [], rowH = {}, breaks = [], merges = [], put = (r, c, v, s) => cells.push({ r, c, v, s });
    const PER = 40, FIRST = 36;                                                    // แถวต่อหน้า (ฟอนต์ใหญ่ขึ้น) · ไม่ตัดกลุ่มข้ามหน้า
    put(1, 1, title, { f: 3, fill: 2, h: 'center', v: 'center' }); put(1, 2, '', { f: 3, fill: 2 }); put(1, 3, '', { f: 3, fill: 2 }); merges.push('A1:C1');
    put(1, 8, 'ใบงานที่ ' + no, { f: 3, h: 'right', v: 'center' }); put(1, 9, '', { f: 3 }); merges.push('H1:I1');
    put(3, 1, itemLine, { f: 3, fill: 2, h: 'left', v: 'center' }); for (let c = 2; c <= 4; c++) put(3, c, '', { f: 3, fill: 2 }); merges.push('A3:D3');
    let r = 5, pageEnd = FIRST, top = 5;
    const itemHead = rr => { put(rr, 1, itemLine, { f: 3, fill: 2, h: 'left', v: 'center' }); for (let c = 2; c <= 4; c++) put(rr, c, '', { f: 3, fill: 2 }); merges.push('A' + rr + ':D' + rr); rowH[rr] = 21; };   // ชื่อ Item ที่หัวกระดาษทุกหน้า (ตามตัวอย่าง)
    rowH[1] = 21; rowH[3] = 21;
    groups.forEach(g => {
      const n = g.pals.reduce((a, p) => a + Math.max(1, p.lots.length), 0), h = n + 1;
      let gap = r > top ? 1 : 0;
      if (r + gap + h - 1 > pageEnd && r > top) { breaks.push(pageEnd); r = pageEnd + 1; itemHead(r); r += 2; top = r; pageEnd = breaks[breaks.length - 1] + PER; gap = 0; }
      while (r + gap + h - 1 > pageEnd) pageEnd += PER;
      r += gap;
      const h0 = r, g0 = r + 1, g1 = r + n; rowH[h0] = 20.4; for (let q = g0; q <= g1; q++) rowH[q] = 19.8;   // ความสูงแถวตามตัวอย่าง
                                 // h0 = แถวหัวตาราง · g0..g1 = แถวข้อมูล
      const bd = (c, row, T, B) => (row === h0 ? 16 : 32) | (c === 1 || c === 6 || c === 7 || c === 8 ? 1 : 0) | (c === 5 || c === 6 || c === 7 || c === 9 ? 2 : 0) | (T || row === h0 ? 4 : 0) | (B || row === g1 ? 8 : 0);   // T/B = เส้นหนาคั่นพาเลท
      ['Location', 'Lot DLD', 'Lot Number', 'Status', 'CTN'].forEach((t, i) => put(h0, i + 1, t, { f: 2, h: 'center', v: 'center', b: bd(i + 1, h0) }));
      put(h0, 6, 'รวม', { f: 3, fill: 2, h: 'center', v: 'center', b: bd(6, h0) });                 // รวมต่อพาเลท (เฉพาะพาเลทที่มีหลาย Lot)
      put(h0, 7, 'รวม', { f: 3, fill: 2, h: 'center', v: 'center', b: bd(7, h0) });                 // รวมทั้งชุด
      put(h0, 8, 'จัดเก็บ', { f: 3, fill: 2, h: 'center', v: 'center', b: bd(8, h0) }); put(h0, 9, '', { f: 3, fill: 2, b: bd(9, h0) }); merges.push('H' + h0 + ':I' + h0);
      r = g0;
      g.pals.forEach((p, pi) => {
        const lots = p.lots.length ? p.lots : [{ lot: '', lot2: '', qty: 0, ls: '' }], multi = lots.length > 1, p0 = r, p1 = r + lots.length - 1;
        const psum = r2(lots.reduce((a, l) => a + (+l.qty || 0), 0));
        lots.forEach(l => {
          const T = r === p0 && pi > 0, B = r === p1;                  // เส้นคั่นพาเลท: บนของพาเลทที่ 2 เป็นต้นไป + ล่างของทุกพาเลท
          put(r, 1, p.lpn, { f: 2, h: 'center', v: 'center', b: bd(1, r, T, B) }); put(r, 2, l.lot2 || '', { f: 2, h: 'center', v: 'center', b: bd(2, r, T, B) }); put(r, 3, l.lot, { f: 2, h: 'center', v: 'center', b: bd(3, r, T, B) });
          put(r, 4, l.ls || '', { f: 2, h: 'center', v: 'center', b: bd(4, r, T, B) }); put(r, 5, l.qty, { f: 2, h: 'center', v: 'center', b: bd(5, r, T, B) });
          put(r, 6, r === p0 ? psum : '', { f: 2, h: 'center', v: 'center', b: bd(6, r, T, B) });   // ยอดรวมต่อพาเลท ใส่ที่แถวสุดท้ายของพาเลท (Lot เดียวก็แสดงยอดเดียวกับ CTN)
          put(r, 7, r === g0 ? g.total : '', { f: 2, h: 'center', v: 'center', b: bd(7, r, T, B) });
          put(r, 8, '', { f: 2, h: 'center', v: 'center', b: bd(8, r, T, B) }); put(r, 9, '', { f: 2, b: bd(9, r, T, B) });
          r++;
        });
        if (lots.length > 1) merges.push('F' + p0 + ':F' + p1);   // ยอดรวมต่อพาเลท = ช่องเดียวกึ่งกลาง (ตามตัวอย่าง)
      });
      if (n > 1) merges.push('G' + g0 + ':G' + g1);
      merges.push('H' + g0 + ':I' + g1);                           // ช่องจัดเก็บ = ช่องเดียวต่อกลุ่ม (เขียนพาเลทใหม่ใบเดียว)
    });
    r += 1;                                                            // เว้น 1 แถว แล้วสรุปท้ายใบ
    [['ปล่อย ' + sum.rel], ['เก็บ ' + sum.keep], ['ได้คืน ' + sum.back]].forEach((t, i) => put(r, i + 1, t[0], { f: 3, fill: 2, h: 'center', v: 'center' }));
    return { name, cells, rowH, breaks, merges, cols: [13, 14, 14, 10, 7, 9, 9, 11, 11], last: r, lastCol: 'I', defH: 21, fit: true };
  }
  return { build, sheet, work };
})();
const recDM = rec => {                                              // วันที่ของรายการ (ใช้ ts ถ้ามี ไม่งั้นแกะจากข้อความเวลา)
  if (rec.ts) { const d = new Date(rec.ts); return { d: d.getDate(), m: d.getMonth() + 1, t: d.getFullYear() * 10000 + (d.getMonth() + 1) * 100 + d.getDate() }; }
  const k = String(rec.at || '').match(/(\d+)\/(\d+)\/(\d+)/);
  return k ? { d: +k[1], m: +k[2], t: ((+k[3] > 2400 ? +k[3] - 543 : +k[3]) * 10000) + (+k[2]) * 100 + (+k[1]) } : { d: '', m: '', t: 0 };
};
function exportSheets(kind, recs, fname) {                          // kind: 'merge' | 'cut'
  if (!recs.length) return toast(kind === 'merge' ? 'ยังไม่มีประวัติการรวมเลทให้ Export' : 'ยังไม่มีประวัติการตัดยอดให้ Export');
  const lab = kind === 'merge' ? 'รวมเลท' : 'ตัดยอด', list = recs.slice().sort((a, b) => recDM(a).t - recDM(b).t || (a.ts || 0) - (b.ts || 0));
  const now = new Date(), dtxt = now.getDate() + '/' + (now.getMonth() + 1), dtB = dtxt + '/' + String((now.getFullYear() + 543) % 100).padStart(2, '0');   // หัวเรื่อง = วันที่ Export (วันปัจจุบัน) · รวมเลทใช้ พ.ศ. 2 หลัก
  const by = {}; list.forEach(rec => (by[rec.item + '|' + rec.wh] || (by[rec.item + '|' + rec.wh] = [])).push(rec));
  const keys = Object.keys(by).sort(CO.compare), used = new Set(), multiWh = it => keys.filter(k => k.slice(0, k.lastIndexOf('|')) === it).length > 1;
  const lsNice = v => { v = String(v || '').trim(); return /^[A-Za-z]+$/.test(v) ? v.charAt(0).toUpperCase() + v.slice(1).toLowerCase() : v; };
  const lsOf = (s, l) => { if (l.ls) return lsNice(l.ls); const f = rows.find(r => r.item === rec0.item && origOf(r) === s.lpn && r.lot === l.lot && (r.lot2 || '') === (l.lot2 || '') && r.ls); return f ? lsNice(f.ls) : ''; };   // ประวัติเก่าไม่มีสถานะ → ดึงจากสต็อกปัจจุบัน
  let rec0 = null;
  const sheets = keys.map((k, ki) => {
    const rs = by[k], it = rs[0].item, wh = rs[0].wh; rec0 = rs[0];
    let nm = (multiWh(it) ? it + '_' + wh : it).replace(/[\[\]:*?\/\\]/g, '-').slice(0, 31) || 'Sheet', q = nm, n = 2; while (used.has(q.toLowerCase())) q = nm.slice(0, 28) + '_' + n++; used.add(q.toLowerCase());
    if (kind === 'merge') {
      const gs = rs.map(rec => { rec0 = rec; return { total: rec.total, pals: rec.src.map(s => ({ lpn: s.lpn, total: s.qty, lots: s.lots.map(l => ({ lot: l.lot, lot2: l.lot2, qty: l.qty, ls: lsOf(s, l) })) })) }; });
      const rel = rs.reduce((a, rec) => a + rec.src.length, 0), keep = rs.length;       // ปล่อย = พาเลทต้นทางที่ปล่อย · เก็บ = พาเลทใหม่ที่เก็บ (1 ชุด = 1 พาเลท) · ได้คืน = ปล่อย − เก็บ
      return XL.work(q, lab + ' ' + dtB + ' ' + wh, ki + 1, it + '    ' + (rs[0].name || ''), gs, { rel, keep, back: rel - keep });
    }
    const groups = rs.map(rec => kind === 'merge'
      ? { total: rec.total, pals: rec.src.map(s => ({ lpn: s.lpn, total: s.qty, lots: s.lots.map(l => ({ lot: l.lot, lot2: l.lot2, qty: l.qty })) })) }
      : { total: rec.total, pals: byOrig(rec.removed).map(o => ({ lpn: o.lpn, total: o.qty, lots: o.rows.map(r => ({ lot: r.lot, lot2: r.lot2, qty: r.qty })) })) });
    return XL.sheet(q, lab + ' ' + dtxt, it + ' ' + (rs[0].name || ''), r2(rs[rs.length - 1].cap), groups);
  });
  try {
    const blob = XL.build(sheets), a = document.createElement('a');
    a.href = URL.createObjectURL(blob); a.download = fname; document.body.appendChild(a); a.click(); a.remove(); setTimeout(() => URL.revokeObjectURL(a.href), 4000);
  } catch (e) { toast('ดาวน์โหลดไม่ได้ในหน้านี้ — เปิดไฟล์ในเครื่องแล้วลองใหม่'); }
}
const dstamp = () => new Date().toISOString().slice(0, 10);
function exportMerge(id) { const m = merges.find(x => x.id === id); if (m) exportSheets('merge', [m], 'รวมเลท_' + m.dest + '_' + dstamp() + '.xlsx'); }
function exportMergeAll() { exportSheets('merge', merges, 'รวมเลท_' + dstamp() + '.xlsx'); }
function exportCut(id) { const c = cuts.find(x => x.id === id); if (c) exportSheets('cut', [c], 'ตัดยอด_' + c.item + '_' + dstamp() + '.xlsx'); }
function exportCutAll() { exportSheets('cut', cuts, 'ตัดยอด_' + dstamp() + '.xlsx'); }

/* ===================== แก้ไขพาเลทที่เกิน Cap: ย้ายส่วนเกินไปเติมพาเลทอื่นก่อน แล้วเปิด LPN ใหม่ ===================== */
function pallets2(item, wh) {                                    // พาเลทของ Item+WH จากสต็อกปัจจุบัน
  const m = {}; rows.forEach(r => { if (r.item !== item || r.wh !== wh) return; const o = m[r.lpn] || (m[r.lpn] = { lpn: r.lpn, qty: 0, alloc: 0, loc: r.loc || '', bad: new Set() }); if (!fOk(r)) o.bad.add(stFile(r)); o.qty = r2(o.qty + r.qty); o.alloc = r2(o.alloc + aOf(r)); });
  return Object.values(m);
}
function planFix(item, wh, lpn, fill) {
  const ps = pallets2(item, wh), cap = capOf(item, wh), src = ps.find(p => p.lpn === lpn);
  if (!src || src.qty <= cap + 1e-9) return null;
  const excess = r2(src.qty - cap), moves = []; let rem = excess;
  if (fill) ps.filter(p => p.lpn !== lpn && p.alloc <= 0 && palFok(p) && p.qty < cap - 1e-9).map(p => ({ p, room: r2(cap - p.qty) })).sort((a, b) => a.room - b.room || CO.compare(a.p.lpn, b.p.lpn))
    .forEach(({ p, room }) => { if (rem <= 1e-9) return; const t = Math.min(room, rem); moves.push({ to: p.lpn, isNew: false, qty: r2(t), loc: p.loc }); rem = r2(rem - t); });   // เติมพาเลทที่เกือบเต็มก่อน
  while (rem > 1e-9) { const t = Math.min(cap, rem); moves.push({ to: '', isNew: true, qty: r2(t), loc: src.loc }); rem = r2(rem - t); }                                    // ที่เหลือเปิด LPN ใหม่ (ไม่เกิน Cap)
  return { src, cap, excess, moves, blocked: src.alloc > 0 || !palFok(src) };
}
function applyFix(item, wh, lpn, fill, quiet) {
  const pl = planFix(item, wh, lpn, fill); if (!pl || pl.blocked) return null;
  const srcRows = rows.filter(r => r.item === item && r.wh === wh && r.lpn === lpn).sort((a, b) => CO.compare(String(b.lot), String(a.lot)));   // ดึงล็อตใหม่สุดก่อน
  const used = new Set(rows.map(r => r.lpn)), parts = [], mvs = []; let ri = 0, k = 1;
  pl.moves.forEach(mv => {
    let dest = mv.to; if (mv.isNew) { while (used.has(lpn + '-N' + k)) k++; dest = lpn + '-N' + k; used.add(dest); }
    mvs.push({ to: dest, isNew: mv.isNew, qty: mv.qty });
    let need = mv.qty;
    while (need > 1e-9 && ri < srcRows.length) {
      const r = srcRows[ri], take = Math.min(r.qty, need), snap = { ...r };
      const c = { ...r, id: uid(), qty: r2(take), lpn: dest, loc: mv.loc || r.loc, from: lpn, orig: r.orig || lpn, alloc: 0 };
      rows.push(c); r.qty = r2(r.qty - take);
      parts.push({ srcId: r.id, newId: c.id, qty: r2(take), snap, to: dest, lot: r.lot, lot2: r.lot2 });
      need = r2(need - take);
      if (r.qty <= 1e-9) { rows = rows.filter(x => x !== r); ri++; }
    }
  });
  const rec = { id: uid(), ts: Date.now(), at: new Date().toLocaleString('th-TH'), item, name: nameOf(item), wh, cap: pl.cap, lpn, before: pl.src.qty, excess: pl.excess, moves: mvs, parts };
  fixes.unshift(rec);
  log('แก้เกิน Cap', { item, lpn, lot: '', qty: pl.excess, wh }, mvs.map(m => (m.isNew ? 'LPN ใหม่ ' : 'เติม ') + m.to + ' (+' + fmt(m.qty) + ')').join(', '));
  if (!quiet) { refresh(); toast('แก้เกิน Cap แล้ว — ย้ายส่วนเกิน ' + fmt(pl.excess) + ' CS'); }
  return rec;
}
function undoFix(id, quiet) {
  const rec = fixes.find(f => f.id === id); if (!rec) return;
  for (let i = rec.parts.length - 1; i >= 0; i--) {
    const p = rec.parts[i], nr = rows.find(r => r.id === p.newId); if (!nr) continue;     // แถวที่ย้ายไปถูกตัดยอด/ลบแล้ว → ไม่คืนซ้ำ
    rows = rows.filter(r => r !== nr);
    const sr = rows.find(r => r.id === p.srcId);
    if (sr) sr.qty = r2(sr.qty + nr.qty); else rows.push({ ...p.snap, qty: nr.qty });
  }
  fixes = fixes.filter(f => f !== rec);
  log('ยกเลิกแก้เกิน Cap', { item: rec.item, lpn: rec.lpn, lot: '', qty: rec.excess, wh: rec.wh }, 'คืนส่วนเกินกลับ LPN เดิม');
  if (!quiet) { refresh(); toast('ยกเลิกการแก้เกิน Cap แล้ว'); }
}
function undoAllFixes() { const n = fixes.length; fixes.slice().forEach(f => undoFix(f.id, true)); refresh(); toast('ยกเลิกการแก้เกิน Cap ทั้งหมด ' + n + ' รายการแล้ว'); }
let fixList = [];
const planTxt = pl => pl.moves.map(m => (m.isNew ? 'เปิด LPN ใหม่' : 'เติม <b class="mono">' + esc(m.to) + '</b>') + ' <span class="chip">+' + fmt(m.qty) + '</span>').join(' · ');
function renderFix() {
  const q = $('#fq').value.toLowerCase(), fill = $('#fFill').checked;
  const over = PAL.filter(p => p.qty > p.cap + 1e-9 && (!q || (p.item + ' ' + nameOf(p.item) + ' ' + p.lpn).toLowerCase().includes(q))).sort((a, b) => CO.compare(a.item, b.item) || CO.compare(a.lpn, b.lpn));
  fixList = over.map(p => ({ p, pl: planFix(p.item, p.wh, p.lpn, fill) }));
  $('#bFixAll').disabled = !fixList.some(x => x.pl && !x.pl.blocked);
  const fpg = pageSlice(fixList, '#fq', 100, ($('#fq').value || '').trim()), foff = (HP['#fq'].page - 1) * 100;
  $('#fTb').innerHTML = fpg.map((x, i0) => { const i = i0 + foff, p = x.p, pl = x.pl; if (!pl) return '';
    return '<tr><td class="mono">' + esc(p.item) + '</td><td>' + esc(nameOf(p.item)) + '</td><td class="mono"><b>' + esc(p.lpn) + '</b></td><td>' + esc(p.loc || '—') + '</td><td class="r mono"><b>' + fmt(p.qty) + '</b></td><td class="r mono">' + fmt(pl.cap) + '</td><td class="r mono"><span class="chip bad">+' + fmt(pl.excess) + '</span></td>' +
      '<td>' + (pl.blocked ? (pl.src.alloc > 0 ? '<span class="chip bad">ติด Allocated ' + fmt(p.alloc) + '</span> <span class="sub">ต้องเคลียร์ทั้งพาเลทก่อน</span>' : '<span class="chip bad">Status/Lot Status ไม่ผ่านเงื่อนไข</span> ' + palFs(pl.src)) : planTxt(pl)) + '</td>' +
      '<td><button class="btn s p" data-fx="' + i + '"' + (pl.blocked ? ' disabled' : '') + '>แก้ไข</button></td></tr>'; }).join('') || '<tr><td colspan="9" class="sub" style="text-align:center;padding:30px">ไม่มีพาเลทที่เกิน Cap</td></tr>';
  const fq2 = ($('#fhq').value || '').trim(), fl2 = fltOf(fixes, fKey, '#fhq');
  $('#fhInfo').textContent = fq2 ? 'พบ ' + fl2.length + ' จาก ' + fixes.length + ' รายการ' : (fixes.length ? fixes.length + ' รายการ' : '');
  $('#fHist').innerHTML = pageSlice(fl2, '#fhq', 30, fq2).map(f => {
    const newL = new Set(f.moves.filter(m => m.isNew).map(m => m.to));
    return '<details class="card p-3"><summary class="cursor-pointer flex flex-wrap items-center gap-2"><span class="tg sub">▸</span><span class="chip wn">แก้เกิน Cap</span><b class="mono">' + esc(f.item) + '</b> ' + esc(f.name) + ' · LPN <b class="mono">' + esc(f.lpn) + '</b> ' + fmt(f.before) + ' → ' + fmt(f.cap) + ' <span class="chip">' + esc(f.wh) + '</span><span class="sub">' + esc(f.at) + '</span>' +
      '<button class="btn s d" style="margin-left:auto" data-fu="' + f.id + '">ยกเลิกการแก้ไข</button></summary><div class="mt-2"><div class="overflow-x-auto"><table><thead><tr><th>Lot (ERP / DLD)</th><th class="r">จำนวนที่ย้าย</th><th>ไปยัง LPN</th></tr></thead><tbody>' +
      f.parts.map(p => '<tr><td class="mono">' + esc(p.lot) + (p.lot2 ? ' / ' + esc(p.lot2) : '') + '</td><td class="r mono">' + fmt(p.qty) + '</td><td class="mono"><b>' + esc(p.to) + '</b> ' + (newL.has(p.to) ? '<span class="chip wn">LPN ใหม่</span>' : '<span class="chip">เติมพาเลทเดิม</span>') + '</td></tr>').join('') +
      '</tbody></table></div><div class="sub mt-1">ส่วนเกิน ' + fmt(f.excess) + ' CS · ' + esc(f.moves.map(m => m.to + ' (+' + fmt(m.qty) + ')').join(' · ')) + '</div></div></details>';
  }).join('') || '<div class="sub">ยังไม่มีประวัติการแก้เกิน Cap</div>';
}
/* ===================== หน้า Master Cap ===================== */
function renderCap() {
  const q = $('#cq').value.toLowerCase(), agg = {}, pr = getPrio();
  rows.forEach(r => { const a = agg[r.item] || (agg[r.item] = { item: r.item, wh: r.wh, whs: new Set() }); a.whs.add(r.wh); });
  for (const it in master) if (!agg[it] && (master[it].cap > 0 || master[it].prio > 0)) agg[it] = { item: it, wh: '', whs: new Set() };      // Master ฐานที่ยังไม่มีในสต็อกก็แสดง
  const list = Object.values(agg).filter(a => !q || (a.item + ' ' + nameOf(a.item)).toLowerCase().includes(q)).sort((a, b) => CO.compare(a.item, b.item));
  const nb = Object.values(master).filter(m => m.capSrc === 'base' && m.cap > 0).length;
  $('#capInfo').textContent = 'Master ฐานที่นำเข้า ' + nb.toLocaleString() + ' Item · แสดง ' + Math.min(list.length, 600).toLocaleString() + '/' + list.length.toLocaleString();
  $('#cb').innerHTML = list.slice(0, 600).map(a => {
    const m = master[a.item] || {}, sc = srcOf(a.item), rk = pr.byItem[a.item], okIt = Object.values(GRP).some(g => g.item === a.item) && !rk;
    const ws = [...a.whs].sort(CO.compare), man = m.man ? Object.keys(m.man).sort(CO.compare).map(k => k + ' ' + fmt(m.man[k])).join(' · ') : '', csl = Object.keys(DEF);
    return '<tr><td class="mono">' + esc(a.item) + '</td><td>' + esc(nameOf(a.item)) + '</td><td>' + (ws.length ? ws.map(w => '<span class="chip">' + esc(w) + '</span>').join(' ') : '<span class="chip">ไม่มีในสต็อก</span>') + '</td><td class="r mono">' + (ws.length > 1 ? ws.map(w => '<div><span class="sub">' + esc(w) + '</span> <b>' + fmt(capOf(a.item, w)) + '</b></div>').join('') : '<b>' + fmt(capOf(a.item, a.wh)) + '</b>') + '</td>' +
      '<td><span class="chip ' + (m.cap > 0 && m.capSrc !== 'stock' ? 'ok' : '') + '">' + esc(sc) + '</span>' + (m.capSrc === 'manual' && m.base > 0 ? '<div class="sub">ฐาน ' + fmt(m.base) + '</div>' : '') + (m.caps ? '<div class="sub">' + ['CS1', 'CS2', 'CS3'].map(k => k + ' ' + (m.caps[k] || '–')).join(' · ') + '</div>' : '') + (man ? '<div class="sub" style="color:var(--wn)">แก้เอง ' + esc(man) + '</div>' : '') + '</td>' +
      '<td>' + (rk ? '<span class="chip wn">#' + rk + '</span>' : okIt ? '<span class="chip ok">OK</span>' : '<span class="sub">—</span>') + ' <input class="inp" style="width:64px" type="number" min="0" data-p="' + esc(a.item) + '" value="' + (m.prio || '') + '" placeholder="ตั้งเอง"></td>' +
      '<td><div class="flex gap-1"><select class="inp" style="width:104px" data-cw="' + esc(a.item) + '" title="เลือกว่าจะกำหนด Cap ของ CS ไหน"><option value="">ทุก CS</option>' + csl.map(c => '<option' + (ws.includes(c) ? '' : ' style="color:var(--mu)"') + '>' + esc(c) + '</option>').join('') + '</select><input class="inp" style="width:90px" type="number" min="0" data-c="' + esc(a.item) + '" value="' + (m.cap || '') + '" placeholder="Cap"><button class="btn s p" data-cs="' + esc(a.item) + '">บันทึก</button>' +
      ((m.capSrc === 'manual' && m.base > 0) || m.man ? '<button class="btn s" data-cr="' + esc(a.item) + '" title="คืนค่า Master ฐาน">คืนค่าฐาน</button>' : '') + '</div></td></tr>';
  }).join('') || '<tr><td colspan="7" class="sub" style="text-align:center;padding:30px">ไม่มีข้อมูล</td></tr>';
}
const ALM = { item: AL.item, cap: AL.cap.concat(['capจัดเก็บcs', 'capจัดเก็บ']), cs: ['capcs1', 'capcs2', 'capcs3'], desc: AL.desc.concat(['ชื่อสินค้า', 'ชื่อ', 'desciption']), prio: ['priority', 'prio', 'ลำดับ', 'ลำดับความสำคัญ', 'ความสำคัญ', 'ลำดับทำก่อน'] };
async function importCaps(f) {                                               // ไฟล์: Item, Master Cap (+ ชื่อ, Priority) หรือ Master Cap update (Item + CAP จัดเก็บ CS + CAP CS1/CS2/CS3) · นำเข้าซ้ำได้เรื่อย ๆ: เพิ่ม/อัปเดต ไม่ลบของเดิม
  const wb = XLSX.read(await f.arrayBuffer(), { type: 'array' });
  let aoa = null, h = -1;
  for (const n of wb.SheetNames) { const a = XLSX.utils.sheet_to_json(wb.Sheets[n], { header: 1, defval: '' }), i = a.findIndex(r => r.some(c => ALM.item.includes(N(c))) && r.some(c => ALM.cap.includes(N(c)) || ALM.cs.includes(N(c)))); if (i >= 0) { aoa = a; h = i; break; } }
  if (!aoa) return toast('ต้องมีหัวคอลัมน์ Item และ Master Cap (หรือ CAP CS1 / CS2 / CS3)');
  const hn = aoa[h].map(N), ix = k => hn.findIndex(x => ALM[k].includes(x)), ci = ix('item'), cc = ix('cap'), cd = ix('desc'), cp = ix('prio'), cx = [1, 2, 3].map(i => hn.indexOf('capcs' + i));
  const num = x => { const v = parseFloat(String(x == null ? '' : x).replace(/,/g, '')); return v > 0 ? v : 0; };
  const txt = (cap, caps) => caps && Object.keys(caps).length ? ['CS1', 'CS2', 'CS3'].map(k => caps[k] ? fmt(caps[k]) : '–').join('/') : fmt(cap);
  const add = [], chg = []; let same = 0, bad = 0, withCs = 0;
  aoa.slice(h + 1).forEach(r => {
    const it = String(r[ci] == null ? '' : r[ci]).trim(); if (!it) return;
    let v = cc >= 0 ? num(r[cc]) : 0; const cs = {};
    cx.forEach((x, i) => { if (x >= 0) { const q = num(r[x]); if (q) cs['CS' + (i + 1)] = q; } });
    if (!(v > 0) && Object.keys(cs).length) v = Math.min(...Object.values(cs));        // ไม่มีช่อง CAP จัดเก็บ → ใช้ค่าต่ำสุดของ CS1-3
    if (!(v > 0)) { bad++; return; }
    const m = master[it] || (master[it] = {}), old = m.cap > 0 ? m.cap : 0, hasC = Object.keys(cs).length > 0;
    const same0 = old === v && JSON.stringify(m.caps || {}) === JSON.stringify(cs);
    if (!old) add.push(it); else if (!same0) chg.push([it, txt(old, m.caps), txt(v, hasC ? cs : null)]); else same++;
    m.cap = v; m.base = v; m.capSrc = 'base'; delete m.man;                                  // ยึดไฟล์ที่นำเข้าเป็นฐาน
    if (hasC) { m.caps = cs; withCs++; } else delete m.caps;                   // Cap แยกคลัง (CS1/CS2/CS3) ใช้ตามคลังของพาเลท
    if (cd >= 0 && String(r[cd]).trim() && !m.name) m.name = String(r[cd]).trim();
    if (cp >= 0) { const pv = parseFloat(r[cp]); if (pv > 0) m.prio = pv; }
  });
  log('นำเข้า Master Cap', { item: '', lpn: '', lot: '', qty: 0, wh: '' }, 'ใหม่ ' + add.length + ' · เปลี่ยน ' + chg.length + ' · เท่าเดิม ' + same + (withCs ? ' · แยก CS ' + withCs : '') + (bad ? ' · ข้าม ' + bad : ''));
  refresh();
  modal('นำเข้า Master Cap แล้ว', '<div>เพิ่มใหม่ <b>' + add.length + '</b> Item · อัปเดตค่า <b>' + chg.length + '</b> Item · เท่าเดิม <b>' + same + '</b>' + (withCs ? ' · มี Cap แยก CS1/CS2/CS3 <b>' + withCs + '</b> Item' : '') + (bad ? ' · ข้ามแถวที่ Cap ไม่ถูกต้อง ' + bad : '') +
    (chg.length ? '<div class="sub mt-2">ที่เปลี่ยนค่า: ' + chg.slice(0, 12).map(c => esc(c[0]) + ' ' + c[1] + '→' + c[2]).join(' · ') + (chg.length > 12 ? ' …' : '') + '</div>' : '') +
    '<div class="sub mt-2">ไฟล์ที่นำเข้าเป็นค่าฐาน — ไฟล์สต็อกที่นำเข้าทีหลังจะไม่เขียนทับ · Item ที่ไม่อยู่ในไฟล์คงเดิม · นำเข้าไฟล์ใหม่ต่อได้เรื่อย ๆ' + (withCs ? '<br>Master Cap update: ระบบใช้ Cap ตามคลังของพาเลท (CS1/CS2/CS3) · ถ้าตั้งเองในหน้านี้ ค่าที่ตั้งเองจะมาก่อน' : '') + '</div></div>', [['ปิด', 'p']]);
}

/* ===================== Export Excel ===================== */
function dl(aoa, name, sheet) {
  try { const wb = XLSX.utils.book_new(); XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(aoa), sheet); XLSX.writeFile(wb, name); }
  catch (e) { toast('ดาวน์โหลดไม่ได้ในหน้านี้ — เปิดไฟล์ในเครื่องแล้วลองใหม่'); }
}
function exportStock() {
  const v = viewRows(); if (!v.length) return toast('ไม่มีข้อมูลให้ Export');
  dl([['Item', 'Description', 'Lot', 'Lot DLD', 'Location', 'LPN', 'Case On Hand', 'Allocated', 'รวม LPN', 'Master Cap', 'ที่มา Cap', 'สถานะ Cap', 'WH', 'Status', 'Lot Status']]
    .concat(v.map(r => [r.item, nameOf(r.item, r.desc), r.lot, r.lot2, r.loc, r.lpn, r.qty, aOf(r), pm[r.item + '|' + r.lpn], capOf(r.item, r.wh), srcOf(r.item), (ST[(PMAP[r.item + '|' + r.lpn] || {}).st] || ['', ''])[1], r.wh, r.st, r.ls])), 'Stock_' + new Date().toISOString().slice(0, 10) + '.xlsx', 'Stock');
}

/* ===================== แถบเงื่อนไข + ตั้งค่า Lot Status ที่อนุญาต ===================== */
function renderRule() {
  { const nf = Object.keys(flt).filter(k => flt[k]).length, fc = $('#fpCnt'); fc.style.display = nf ? '' : 'none'; fc.textContent = nf + ' ตัวกรองใช้งาน'; }
  const n = PAL.filter(p => p.st === 'hold').length;
  const h = '<div class="rb"><span class="rbt">เงื่อนไขรวมเลท / ตัดยอด</span><span class="chip ok">Status = OK</span><span class="chip ok">Lot Status: ' + (lsAllow.map(esc).join(', ') || '—') + '</span><span class="chip ok">Allocated = 0</span><span style="flex:1"></span>' +
    (n ? '<span class="chip bad">ถูกล็อก ' + n.toLocaleString() + ' พาเลท</span>' : '') + '<button class="btn s" data-manual="1">📖 คู่มือ</button><button class="btn s" data-hidmode="1" title="พาเลทที่มี LOT ค้างตำแหน่งอื่นที่ถูกกรองซ่อน: เตือนก่อนทำ หรือ บล็อกไม่ให้รวม/ตัด">LOT ค้างตำแหน่งอื่น: ' + (hidMode === 'block' ? '🚫 บล็อก' : '⚠ เตือน') + '</button><button class="btn s" data-lsdlg="1">ตั้งค่า Lot Status</button></div>';
  $$('.ruleBar').forEach(e => { e.innerHTML = h; });
}
function lsDlg() {
  const cnt = {}; rows.forEach(r => { if (r.ls) cnt[r.ls] = (cnt[r.ls] || 0) + 1; });
  const vals = [...new Set(Object.keys(cnt).concat(lsAllow))].sort(CO.compare), d = document.createElement('dialog');
  const draw = () => { d.innerHTML = '<div class="p-4"><h3 class="font-semibold mb-1">ตั้งค่า Lot Status ที่รวมเลทได้</h3><div class="sub mb-3">ติ๊กค่าที่ “อนุญาต” · ค่าที่ไม่ติ๊กและช่องว่างจะถูกล็อก (ไม่รวมเลท/ตัดยอด/จัดชุด)</div><div class="flex flex-wrap gap-2 mb-4">' +
    (vals.map(v => '<label class="chip ' + (lsAllow.includes(v) ? 'ok' : 'bad') + '" style="cursor:pointer;padding:4px 11px"><input type="checkbox" data-v="' + esc(v) + '"' + (lsAllow.includes(v) ? ' checked' : '') + '> ' + esc(v) + ' <span class="sub">(' + (cnt[v] || 0).toLocaleString() + ')</span></label>').join('') || '<span class="sub">ยังไม่มีข้อมูล Lot Status</span>') +
    '</div><div class="flex gap-2 justify-end"><button class="btn" data-x="rst">ค่าเริ่มต้น</button><button class="btn p" data-x="ok">ตกลง</button></div></div>'; };
  d.addEventListener('change', e => { const v = e.target.dataset.v; if (v === undefined) return; lsAllow = e.target.checked ? [...new Set(lsAllow.concat(v))] : lsAllow.filter(x => x !== v); draw(); });
  d.addEventListener('click', e => { const x = e.target.closest('[data-x]'); if (!x) return;
    if (x.dataset.x === 'rst') { lsAllow = ['ACTIVE', 'GO1', 'GO2']; return draw(); }
    try { localStorage.setItem('wms_ls_allow', JSON.stringify(lsAllow)); } catch (er) {}
    d.close(); refresh(); toast('บันทึกเงื่อนไข Lot Status แล้ว'); });
  d.addEventListener('close', () => d.remove()); draw(); document.body.appendChild(d); d.showModal();
}
document.addEventListener('click', e => { if (e.target.closest('[data-lsdlg]')) lsDlg(); });
document.addEventListener('click', e => { if (!e.target.closest('[data-hidmode]')) return; hidMode = hidMode === 'block' ? 'warn' : 'block'; try { localStorage.setItem('wms_hid_mode', hidMode); } catch (er) {} refresh(); toast(hidMode === 'block' ? 'โหมดบล็อก: พาเลทที่มี LOT ค้างตำแหน่งอื่นจะรวมเลท / ตัดยอดไม่ได้' : 'โหมดเตือน: พาเลทที่มี LOT ค้างตำแหน่งอื่นจะแสดงหน้าต่างเตือนก่อนรวม / ตัด'); });
/* ===== คู่มือการใช้งาน (PDF ฝังในไฟล์ · เปิดได้แบบ Offline) ===== */
function openManual() {
  try {
    const w = window.open('manual.pdf', '_blank');
    if (!w) {
      const a = document.createElement('a');
      a.href = 'manual.pdf';
      a.download = 'คู่มือการใช้งาน PMS.pdf';
      document.body.appendChild(a);
      a.click();
      a.remove();
      toast('เปิดแท็บใหม่ไม่ได้ — ดาวน์โหลดคู่มือแทน');
    }
  } catch (err) {
    toast('เปิดคู่มือไม่ได้');
  }
}
document.addEventListener('click', e => { if (e.target.closest('[data-manual]')) openManual(); });

/* ===================== ค้นหา / ลบประวัติ ===================== */
const logHit = (l, q) => [l.at, l.type, l.item, l.lpn, l.lot, l.wh, l.ref].join(' ').toLowerCase().includes(q);
const lqv = () => ($('#lq').value || '').trim().toLowerCase();
function renderLog() {
  const q = lqv(), all = logs.map((l, i) => [l, i]).filter(([l]) => !q || logHit(l, q));
  $('#lInfo').textContent = q ? 'พบ ' + all.length.toLocaleString() + ' จาก ' + logs.length.toLocaleString() + ' รายการ' : logs.length.toLocaleString() + ' รายการ';
  const b = $('#bLogDelF'); b.classList.toggle('hide', !(q && all.length)); b.textContent = 'ลบที่ค้นเจอ (' + all.length.toLocaleString() + ')';
  $('#lb').innerHTML = all.length ? pageSlice(all, '#lq', 50, q).map(([l, i]) => '<tr><td>' + esc(l.at) + '</td><td><span class="chip ' + (l.type === 'ลบ' || l.type === 'ตัดยอด' ? 'bad' : '') + '">' + esc(l.type) + '</span></td><td class="mono">' + esc(l.item) + '</td><td class="mono">' + esc(l.lpn) + '</td><td>' + esc(l.lot) + '</td><td class="r mono">' + fmt(l.qty) + '</td><td>' + esc(l.wh) + '</td><td>' + esc(l.ref) + '</td><td><button class="btn s d" data-ld="' + i + '">ลบ</button></td></tr>').join('')
    : '<tr><td colspan="9" class="sub" style="text-align:center;padding:30px">' + (logs.length ? 'ไม่พบรายการที่ค้นหา' : 'ยังไม่มีประวัติ') + '</td></tr>';
}
const mKey = m => [m.item, m.name, m.dest, m.wh, m.at].concat((m.src || []).map(s => typeof s === 'string' ? s : [s && s.lpn, s && s.orig, s && s.from].filter(Boolean).join(' '))).join(' ');
const cKey = c => [c.item, c.name, c.wh, c.at].concat(c.lpns || [], (c.removed || []).map(r => (r.lpn || '') + ' ' + (r.orig || ''))).join(' ');
const HP = {}, HBOX = { '#mhq': '#mHist', '#chq': '#cHist', '#fhq': '#fHist', '#lq': '#lbWrap', '#oq': '#oList', '#fq': '#fTbWrap' }, PGEL = { '#q': '#sbPg' }, HHD = { '#q': () => $('#tb').closest('table') };   // PGEL = ช่องวางแถบเลื่อนหน้าเอง · HHD = จุดที่เลื่อนกลับไปเมื่อเปลี่ยนหน้า   // หน้าปัจจุบันของประวัติแต่ละแบบ (รวมเลท / ตัดยอด / แก้เกิน Cap)
function pageSlice(list, qs, size, q) {                                  // ตัดรายการเป็นหน้า + วาดแถบเลื่อนหน้าใต้รายการ
  const st = HP[qs] || (HP[qs] = { page: 1, q: '' }); if (st.q !== q) { st.q = q; st.page = 1; }
  const pages = Math.max(1, Math.ceil(list.length / size)); st.page = Math.min(Math.max(1, st.page), pages);
  const box = HBOX[qs] && $(HBOX[qs]); let pg = PGEL[qs] ? $(PGEL[qs]) : box.nextElementSibling; if (!PGEL[qs] && (!pg || !pg.classList.contains('hpg'))) { pg = document.createElement('div'); pg.className = 'hpg'; pg.dataset.qs = qs; box.after(pg); }
  const a = (st.page - 1) * size, b = Math.min(list.length, a + size), btn = (k, t, dis, on) => '<button class="btn s' + (on ? ' p' : '') + '" data-p="' + k + '"' + (dis ? ' disabled' : '') + '>' + t + '</button>';
  let nums = ''; for (let i = Math.max(1, st.page - 2); i <= Math.min(pages, st.page + 2); i++) nums += btn(i, i, false, i === st.page);
  pg.innerHTML = pages > 1 ? btn('first', '« แรกสุด', st.page === 1) + btn('prev', '‹ ก่อนหน้า', st.page === 1) + nums + btn('next', 'ถัดไป ›', st.page === pages) + btn('last', 'ท้ายสุด »', st.page === pages) +
    '<span class="sub">รายการที่ ' + (a + 1) + '–' + b + ' จาก ' + list.length + ' · หน้า ' + st.page + '/' + pages + '</span>' : '';
  return list.slice(a, b);
}
document.addEventListener('click', e => {
  const b = e.target.closest('.hpg [data-p]'); if (!b) return;
  const qs = b.parentNode.dataset.qs, st = HP[qs], k = b.dataset.p; if (!st) return;
  st.page = k === 'first' ? 1 : k === 'prev' ? st.page - 1 : k === 'next' ? st.page + 1 : k === 'last' ? 1e9 : +k;
  render(); const hd = HHD[qs] ? HHD[qs]() : $(HBOX[qs]).previousElementSibling; if (hd) goTo(hd);                // เปลี่ยนหน้าแล้วเลื่อนกลับไปที่หัวข้อประวัติ
});
function histF(arr, key, qs, infoS, btnS, n) {                      // กรองตามคำค้น (พิมพ์รหัส Item / LPN) + ปุ่มลบที่ค้นเจอ
  const q = ($(qs).value || '').trim().toLowerCase(), out = q ? arr.filter(x => key(x).toLowerCase().includes(q)) : arr;
  $(infoS).textContent = q ? 'พบ ' + out.length + ' จาก ' + arr.length + ' รายการ' : (arr.length ? arr.length + ' รายการ' : '');
  const b = $(btnS); b.classList.toggle('hide', !(q && out.length)); b.textContent = 'ลบที่ค้นเจอ (' + out.length + ')'; b._recs = out;
  const e = $(btnS.replace('DelF', 'ExpF')); if (e) { e.classList.toggle('hide', !(q && out.length)); e.textContent = 'Export ที่ค้นเจอ (' + out.length + ')'; e._recs = out; }
  const u = $(btnS.replace('DelF', 'UndF')); if (u) { u.classList.toggle('hide', !(q && out.length)); u.textContent = 'ยกเลิกที่ค้นเจอ (' + out.length + ')'; u._recs = out; }
  return pageSlice(out, qs, n, q);
}
function delHist(kind, recs) {                                       // ลบเฉพาะตัวบันทึกประวัติ สต็อกไม่เปลี่ยน
  const lab = kind === 'merge' ? 'รวมเลท' : 'ตัดยอด', n = recs.length, items = [...new Set(recs.map(x => x.item))];
  modal('ลบประวัติการ' + lab, '<div>จะลบประวัติ <b>' + n + '</b> รายการ' + (items.length <= 5 ? ' · Item <span class="mono">' + items.map(esc).join(', ') + '</span>' : '') +
    '<br><span class="sub">ลบเฉพาะตัวบันทึก สต็อกคงเดิม · ' + (kind === 'merge' ? 'ยกเลิกการรวม (คืนสต็อก + LPN เดิม)' : 'ยกเลิกการตัดยอด (คืนสต็อก)') + 'ของรายการเหล่านี้จะทำไม่ได้อีก · ควร Export สำรองก่อน</span></div>',
    [['ยกเลิก'], ['ลบประวัติ', 'd', () => { const s = new Set(recs);
      if (kind === 'merge') { merges = merges.filter(x => !s.has(x)); if (mLast && s.has(mLast)) mLast = null; } else cuts = cuts.filter(x => !s.has(x));
      log('ล้างประวัติ', { item: items.length === 1 ? items[0] : '', lpn: '', lot: '', qty: 0, wh: '' }, 'ล้างประวัติ' + lab + ' ' + n + ' รายการ'); refresh(); toast('ลบประวัติ ' + n + ' รายการแล้ว'); }]]);
}
$('#lq').oninput = renderLog;
$('#lb').onclick = e => { const b = e.target.closest('[data-ld]'); if (!b) return; const l = logs[+b.dataset.ld]; if (!l) return; logs = logs.filter(x => x !== l); refresh(); toast('ลบประวัติ 1 รายการแล้ว'); };
$('#bLogDelF').onclick = () => { const q = lqv(), hit = logs.filter(l => logHit(l, q)); if (!q || !hit.length) return;
  modal('ลบประวัติที่ค้นเจอ', '<div>ค้นหา “<b>' + esc($('#lq').value.trim()) + '</b>” · จะลบ <b>' + hit.length.toLocaleString() + '</b> รายการ<br><span class="sub">ย้อนกลับไม่ได้</span></div>',
    [['ยกเลิก'], ['ลบ', 'd', () => { const s = new Set(hit); logs = logs.filter(x => !s.has(x)); refresh(); toast('ลบประวัติ ' + hit.length.toLocaleString() + ' รายการแล้ว'); }]]); };
$('#mhq').oninput = () => render(); $('#chq').oninput = () => render();
$('#mhDelF').onclick = () => delHist('merge', $('#mhDelF')._recs || []);
$('#chDelF').onclick = () => delHist('cut', $('#chDelF')._recs || []);
const undFound = (kind, btn) => { const r = $(btn)._recs || []; if (!r.length) return; const mg = kind === 'merge';
  modal('ยกเลิก' + (mg ? 'การรวมเลท' : 'การตัดยอด') + 'ที่ค้นเจอ', '<div>จะยกเลิก <b>' + r.length + '</b> รายการ<br><span class="sub">คืนสต็อก' + (mg ? ' + LPN / Location เดิม' : '') + 'ของทุกรายการที่ค้นเจอ · ย้อนกลับไม่ได้</span></div>',
    [['ไม่ใช่'], ['ยกเลิก ' + r.length + ' รายการ', 'd', () => { r.slice().forEach(x => (mg ? undoMerge : undoCut)(x.id, true)); refresh(); toast('ยกเลิก ' + r.length + ' รายการแล้ว'); }]]); };
$('#mhUndF').onclick = () => undFound('merge', '#mhUndF'); $('#chUndF').onclick = () => undFound('cut', '#chUndF');
$('#mhExpF').onclick = () => { const r = $('#mhExpF')._recs || []; if (r.length) exportSheets('merge', r, 'รวมเลท_ที่ค้นเจอ_' + dstamp() + '.xlsx'); };   // Export เฉพาะที่ค้นเจอ (ไม่เอาประวัติทั้งหมด)
$('#chExpF').onclick = () => { const r = $('#chExpF')._recs || []; if (r.length) exportSheets('cut', r, 'ตัดยอด_ที่ค้นเจอ_' + dstamp() + '.xlsx'); };

const fKey = f => [f.item, f.name, f.lpn, f.wh, f.at].concat((f.moves || []).map(m => m.to), (f.parts || []).map(p => p.lot)).join(' ');
const fltOf = (arr, key, qs) => { const q = ($(qs).value || '').trim().toLowerCase(); return q ? arr.filter(x => key(x).toLowerCase().includes(q)) : arr; };   // รายการที่ตรงช่องค้นหาของประวัตินั้น
const undoFound = (kind, id) => {                                // ปุ่ม “ยกเลิกที่ค้นเจอ (k)” ในกล่องยืนยัน (เมื่อมีคำค้นและค้นเจอน้อยกว่าทั้งหมด)
  const C = { merge: [merges, mKey, '#mhq', undoMerge, 'การรวมเลท'], cut: [cuts, cKey, '#chq', undoCut, 'การตัดยอด'], fix: [fixes, fKey, '#fhq', undoFix, 'การแก้เกิน Cap'] }[kind];
  const fl = fltOf(C[0], C[1], C[2]); if (fl.length === C[0].length || !fl.length) return [];
  return [['ยกเลิกที่ค้นเจอ (' + fl.length + ')', 'd', () => { fl.slice().forEach(r => C[3](r.id, true)); refresh(); toast('ยกเลิก' + C[4] + ' ' + fl.length + ' รายการแล้ว'); }]];
};

/* ===================== เลื่อนหน้าจอ: ปุ่มลัด + เลื่อนอัตโนมัติ ===================== */
const hdH = () => matchMedia('(min-width:960px)').matches ? 0 : (document.querySelector('.hd') || {}).offsetHeight || 0;   // เมนูข้างบนจอกว้างไม่บังเนื้อหา
function goTo(el) { if (!el) return; window.scrollTo({ top: Math.max(0, el.getBoundingClientRect().top + window.scrollY - hdH() - 10), behavior: 'smooth' }); }
(function () {
  const w = document.createElement('div'); w.id = 'jump';
  w.innerHTML = '<div id="jctx"></div><button class="jb jh" data-j="help" title="คีย์ลัด (กด ?)">⌨</button><button class="jb" data-j="top" title="เลื่อนขึ้นบนสุด" hidden>▲</button><button class="jb" data-j="bot" title="เลื่อนลงล่างสุด">▼</button>';
  document.body.appendChild(w);
  const card = s => () => { const e = $(s); return e && (e.closest('.card') || e); };
  const ctx = () => tab === 'mrg' ? [['ลำดับ Item', () => $('#mPrioBox')], ['พื้นที่ทำงาน', () => $('#mWork')], ['ตารางพาเลท', card('#mTb')], ['ประวัติรวมเลท', () => $('#mHistHd')], ['ประวัติตัดยอด', () => $('#cHistHd')]]
    : tab === 'stock' ? [['ตัวกรอง', () => $('#fp')], ['ตาราง', () => $('#tb')]] : [];
  let cur = '';
  const upd = () => {
    const c = ctx(), k = tab + c.length; if (k !== cur) { cur = k; $('#jctx').innerHTML = c.map((x, i) => '<button class="jc" data-c="' + i + '">' + x[0] + '</button>').join(''); }
    const y = window.scrollY, max = document.documentElement.scrollHeight - window.innerHeight;
    w.querySelector('[data-j="top"]').hidden = y < 200; w.querySelector('[data-j="bot"]').hidden = max - y < 200;
  };
  w.addEventListener('click', e => {
    const j = e.target.closest('[data-j]'), c = e.target.closest('[data-c]');
    if (j && j.dataset.j === 'help') keysHelp();
    else if (j) window.scrollTo({ top: j.dataset.j === 'top' ? 0 : document.documentElement.scrollHeight, behavior: 'smooth' });
    else if (c) { const x = ctx()[+c.dataset.c]; x && goTo(x[1]()); }
  });
  ['scroll', 'resize'].forEach(ev => window.addEventListener(ev, upd, { passive: true }));
  document.addEventListener('click', () => setTimeout(upd, 60)); upd();
})();

/* ===================== แถบความเต็มพาเลท · ถัดไปอัตโนมัติ · คีย์ลัด ===================== */
const fillCol = (q, cap) => q > cap + 1e-9 ? 'var(--bad)' : Math.abs(q - cap) < 1e-9 ? 'var(--ok)' : q / cap >= 0.7 ? 'var(--ac)' : 'var(--wn)';
const fillBar = (q, cap) => { if (!(cap > 0)) return ''; const pc = q / cap * 100;
  return '<div class="fb" title="' + fmt(q) + ' / ' + fmt(cap) + ' (' + Math.round(pc) + '%)"><div class="bar"><i style="width:' + Math.min(100, pc) + '%;background:' + fillCol(q, cap) + '"></i></div><span>' + (pc > 999 ? '>999' : Math.round(pc)) + '%</span></div>'; };
function gotoItem(key) { $('#mq').value = ''; mPick = key; renderMrg(); requestAnimationFrame(() => goTo($('#mWork'))); }
function autoNext() {                                                  // Item นี้เสร็จ (ไม่อยู่ในรายการต้องทำแล้ว) → ไป Item ถัดไปตามลำดับความสำคัญ
  if (tab !== 'mrg' || !$('#mAN').checked) return;
  const key = $('#mi').value, td = getPrio().todo;
  if (td.some(x => x.key === key)) return;                             // ยังมีงานค้างใน Item นี้ → อยู่ต่อ
  if (!td.length) return toast('ทุก Item เป็น OK แล้ว');
  gotoItem(td[0].key);
}
try { $('#mAN').checked = localStorage.getItem('wms_autonext') !== '0'; } catch (e) { $('#mAN').checked = true; }
$('#mAN').onchange = () => { try { localStorage.setItem('wms_autonext', $('#mAN').checked ? '1' : '0'); } catch (e) {} };

function undoLast() {                                                  // ยกเลิกรายการล่าสุด (รวมเลท / ตัดยอด / แก้เกิน Cap) — ต้องยืนยันก่อน
  const c = [['merge', merges[0]], ['cut', cuts[0]], ['fix', fixes[0]]].filter(x => x[1]).sort((a, b) => (b[1].ts || 0) - (a[1].ts || 0))[0];
  if (!c) return toast('ไม่มีรายการให้ยกเลิก');
  const [k, rec] = c, lab = { merge: 'การรวมเลท', cut: 'การตัดยอด', fix: 'การแก้เกิน Cap' }[k];
  modal('ยกเลิก' + lab + 'ล่าสุด?', '<div>Item <b class="mono">' + esc(rec.item || '—') + '</b> · ' + esc(rec.at || '') + '<br><span class="sub">คืนสต็อกกลับเป็นก่อนทำรายการนี้</span></div>',
    [['ไม่ยกเลิก'], ['ยกเลิกรายการ', 'd', () => (k === 'merge' ? undoMerge : k === 'cut' ? undoCut : undoFix)(rec.id)]]);
}
function keysHelp() {
  const R = [['/', 'โฟกัสช่องค้นหาของหน้านี้'], ['1 – 7', 'สลับแท็บ (สต็อก · จัดชุด · รวมเลท · แก้เกิน Cap · Master Cap · ประวัติ · สรุปประจำวัน)'], ['N / P', 'แท็บรวมเลท: Item ถัดไป / ก่อนหน้า'], ['A', 'แท็บรวมเลท: ให้โปรแกรมหาชุดที่ตรง Cap'], ['X', 'แท็บรวมเลท: ล้างที่เลือก'], ['Ctrl + Z', 'ยกเลิกรายการล่าสุด (มีให้ยืนยันก่อน)'], ['Alt + K', 'ค้นหาคำสั่งด่วน (สลับแท็บ · นำเข้า · Export · ปรับแต่ง) ใช้ได้แม้กำลังพิมพ์'], ['Esc', 'ออกจากช่องพิมพ์ / ปิดหน้าต่าง'], ['?', 'แสดงรายการนี้'], ['F1', 'เปิดคู่มือการใช้งาน']];
  modal('คีย์ลัด', '<table style="width:100%">' + R.map(([k, d]) => '<tr><td style="white-space:nowrap;padding:4px 14px 4px 0"><kbd class="kbd">' + k + '</kbd></td><td>' + d + '</td></tr>').join('') + '</table><div class="sub mt-2">ไม่ทำงานขณะพิมพ์ในช่อง หรือเมื่อมีหน้าต่างเปิดอยู่ · ไม่มีคีย์ลัดสั่งรวมเลท/ตัดยอดโดยตรง เพื่อกันกดพลาด</div>', [['ปิด', 'p']]);
}
document.addEventListener('keydown', e => {
  const el = e.target, typing = !!el && (/^(INPUT|TEXTAREA|SELECT)$/.test(el.tagName) || el.isContentEditable);
  if (e.key === 'F1') { e.preventDefault(); return openManual(); }
  if (e.key === 'Escape') { if (typing && el.blur) el.blur(); return; }
  if ((e.ctrlKey || e.metaKey) && !e.altKey && String(e.key).toLowerCase() === 'z') { if (typing || document.querySelector('dialog[open]')) return; e.preventDefault(); return undoLast(); }
  if (e.ctrlKey || e.metaKey || e.altKey || typing || document.querySelector('dialog[open]')) return;
  const k = e.key;
  if (k === '/') { e.preventDefault(); const s = { stock: '#q', mrg: '#mq', fix: '#fq', log: '#lq' }[tab], x = s && $(s); if (x) x.focus(); }
  else if (k === '?') keysHelp();
  else if (/^[1-7]$/.test(k)) setTab(['stock', 'opt', 'mrg', 'fix', 'cap', 'log', 'sum'][+k - 1]);
  else if (tab === 'mrg') {
    const q = k.toLowerCase();
    if (q === 'n' || q === 'p') { const td = getPrio().todo; if (!td.length) return toast('ทุก Item เป็น OK แล้ว');
      const i = td.findIndex(x => x.key === $('#mi').value); gotoItem(td[q === 'n' ? (i + 1) % td.length : (i < 0 ? td.length - 1 : (i - 1 + td.length) % td.length)].key); }
    else if (q === 'a') $('#bMAuto').click();
    else if (q === 'x') $('#bMClr').click();
  }
});

/* ===================== เหตุการณ์ (Event Wiring) ===================== */
$('#bImp').onclick = () => $('#fIn').click();
$('#fIn').onchange = async e => {
  const f = e.target.files[0]; e.target.value = ''; if (!f) return;
  try { const p = await readFile(f);
    if (rows.length) modal('มีสต็อกเดิมอยู่', 'ไฟล์นี้มี ' + p.out.length.toLocaleString() + ' แถว · ต้องการทำอย่างไร?', [['ยกเลิก'], ['เพิ่มต่อท้าย', '', () => applyImport(p, false)], ['แทนที่ทั้งหมด', 'p', () => applyImport(p, true)]]);
    else applyImport(p, true);
  } catch (err) { toast(err.message || 'อ่านไฟล์ไม่ได้'); }
};
$('#bExp').onclick = exportStock;

/* ===== ล้างข้อมูลเพื่อนำเข้าชุดใหม่ ===== */
function clearData(thenImport, o) {
  const n = rows.length;
  rows = []; merges = []; cuts = []; fixes = []; mLast = null; mSel.clear(); mDest = ''; pm = {}; limit = 200;       // ล้างสต็อก + ประวัติรวมเลท (ผูกกับแถวเดิม)
  if (o.logs) logs = [];
  if (o.caps) master = {};
  else { const k = {}; for (const i in master) { const m = master[i]; if (m.cap > 0 || m.prio > 0) k[i] = { cap: m.cap, caps: m.caps, man: m.man, capSrc: m.capSrc, base: m.base, prio: m.prio, name: m.name }; } master = k; }   // เก็บ Master Cap ฐาน / ที่กำหนดเอง / ลำดับความสำคัญ
  log('ล้างข้อมูล', { item: '', lpn: '', lot: '', qty: 0, wh: '' }, 'ล้างสต็อก ' + n.toLocaleString() + ' แถว');
  refresh(); toast('ล้างข้อมูลแล้ว');
  if (thenImport) $('#fIn').click();
}
$('#bClr').onclick = () => {
  if (!rows.length && !merges.length && !logs.length) return toast('ยังไม่มีข้อมูลให้ล้าง');
  const o = { logs: false, caps: false };
  modal('ล้างข้อมูล', '<div>จะลบสต็อกทั้งหมด <b>' + rows.length.toLocaleString() + '</b> แถว (' + Object.keys(pm).length.toLocaleString() + ' พาเลท) และประวัติการรวมเลท ' + merges.length + ' รายการ<br><span class="sub">ลบแล้วย้อนกลับไม่ได้ — ควร Export สำรองก่อน</span></div>' +
    '<label class="flex items-center gap-1 mt-2"><input type="checkbox" data-co="caps"> ล้าง Master Cap ที่กำหนดเองด้วย (ปกติเก็บไว้)</label>' +
    '<label class="flex items-center gap-1 mt-1"><input type="checkbox" data-co="logs"> ล้างประวัติการทำรายการด้วย</label>',
    [['ยกเลิก'], ['ล้างอย่างเดียว', 'd', () => clearData(false, o)], ['ล้างแล้วนำเข้าไฟล์ใหม่', 'p', () => clearData(true, o)]]);
  document.body.lastElementChild.querySelectorAll('[data-co]').forEach(c => c.onchange = () => { o[c.dataset.co] = c.checked; });
};
$('#bCapIn').onclick = () => $('#fCap').click();
$('#fCap').onchange = e => { const f = e.target.files[0]; e.target.value = ''; if (f) importCaps(f).catch(() => toast('อ่านไฟล์ไม่ได้')); };
$('#bCapOut').onclick = () => {
  const seen = {}; rows.forEach(r => seen[r.item] = r.wh); for (const i in master) if (!(i in seen) && (master[i].cap > 0 || master[i].prio > 0)) seen[i] = '';
  dl([['Item', 'ชื่อสินค้า', 'Master Cap', 'Cap ที่ใช้', 'ที่มา', 'ลำดับความสำคัญ', 'Master ฐาน', 'CAP CS1', 'CAP CS2', 'CAP CS3']].concat(Object.keys(seen).sort(CO.compare).map(i => { const m = master[i] || {}; return [i, nameOf(i), m.cap || '', capOf(i, seen[i]), srcOf(i), m.prio || '', m.base || '', (m.man || {}).CS1 || (m.caps || {}).CS1 || '', (m.man || {}).CS2 || (m.caps || {}).CS2 || '', (m.man || {}).CS3 || (m.caps || {}).CS3 || '']; })), 'MasterCap.xlsx', 'Master Cap');
};
$('#bLogClr').onclick = () => modal('ล้างประวัติ', 'ลบประวัติทั้งหมด?', [['ยกเลิก'], ['ล้าง', 'd', () => { logs = []; refresh(); }]]);
$('#bReset').onclick = () => { for (const k in flt) flt[k] = ''; $$('[data-f]').forEach(i => i.value = ''); $('#q').value = ''; $('#fWh').value = ''; limit = 200; render(); };
$('#q').oninput = e => { flt.q = e.target.value; limit = 200; render(); };
$('#fWh').onchange = e => { flt.wh = e.target.value; $('#cWh').value = flt.wh; limit = 200; render(); };
$$('[data-f]').forEach(i => i.addEventListener('input', () => { flt[i.dataset.f] = i.value; if (i.dataset.f === 'wh') $('#fWh').value = i.value; limit = 200; render(); }));
$('#hSort').onclick = e => { const k = e.target.closest('[data-s]'); if (!k || !k.dataset.s || k.dataset.s === 'pt') return; sortD = sortK === k.dataset.s ? -sortD : 1; sortK = k.dataset.s; render(); };
$('#tb').onclick = e => {
  const d = e.target.closest('[data-d]'), o = e.target.closest('[data-o]');
  if (d) delRow(d.dataset.d);
  if (o) { $('#oq').value = o.dataset.o; setTab('opt'); }
  const g = e.target.closest('[data-g]'); if (g) { const gg = g.dataset.g; $('#mq').value = gg.slice(0, gg.lastIndexOf('|')); mPick = gg; setTab('mrg'); }
};
$('#oq').oninput = renderOpt; $('#om').onchange = renderOpt;
/* รวมเลท: เหตุการณ์ */
$('#mpq').oninput = renderPrio; $('#mq').oninput = renderMrg; $('#mi').onchange = renderMrg;
$('#mTb').onchange = e => {
  const c = e.target.closest('[data-m]'), d = e.target.closest('[data-md]');
  if (c) { if (c.checked) mSel.add(c.dataset.m); else mSel.delete(c.dataset.m); }
  if (d) mDest = d.dataset.md;
  renderMrg();
};
/* ล้างประวัติ: เลือกล้างทีละรายการ หรือล้างทั้งหมด (ลบแค่ตัวบันทึก ไม่แตะสต็อก) */
function clearHistDlg(kind) {
  const C = {
    merge: { key: mKey, lab: 'รวมเลท', get: () => merges, set: v => { merges = v; }, line: r => '<b class="mono">' + esc(r.dest) + '</b> ← ' + r.src.length + ' LPN', sum: r => fmt(r.total) + ' / ' + fmt(r.cap), lpn: r => r.dest, qty: r => r.total, warn: 'ล้างแล้วจะยกเลิกการรวม (คืนสต็อก + LPN เดิม) ของรายการนั้นไม่ได้อีก' },
    cut: { key: cKey, lab: 'ตัดยอด', get: () => cuts, set: v => { cuts = v; }, line: r => '<span class="chip bad">ตัดยอด</span> ' + byOrig(r.removed).length + ' LPN เดิม', sum: r => fmt(r.total) + ' / ' + fmt(r.cap), lpn: r => r.lpns.join(', '), qty: r => r.total, warn: 'ล้างแล้วจะยกเลิกการตัดยอด (คืนสต็อก) ของรายการนั้นไม่ได้อีก' },
    fix: { key: fKey, lab: 'แก้เกิน Cap', get: () => fixes, set: v => { fixes = v; }, line: r => '<span class="chip wn">แก้เกิน Cap</span> LPN <b class="mono">' + esc(r.lpn) + '</b>', sum: r => fmt(r.before) + ' → ' + fmt(r.cap), lpn: r => r.lpn, qty: r => r.excess, warn: 'ล้างแล้วจะยกเลิกการแก้เกิน Cap ของรายการนั้นไม่ได้อีก' }
  }[kind], lab = C.lab;
  if (!C.get().length) return toast('ยังไม่มีประวัติการ' + lab + 'ให้ล้าง');
  const d = document.createElement('dialog'); d.style.width = 'min(720px,96vw)'; d.style.maxHeight = '90vh'; d.style.overflow = 'auto';
  let fq = '';
  const view = () => {
    const all = C.get(), L = fq ? all.filter(r => C.key(r).toLowerCase().includes(fq)) : all, had = d.querySelector('[data-fq]') === document.activeElement;
    d.innerHTML = '<div class="p-4"><h3 class="font-semibold mb-1">ล้างประวัติการ' + lab + '</h3>' +
      '<div class="sub mb-3">ลบเฉพาะตัวบันทึก <b>สต็อกไม่เปลี่ยน</b> · ' + C.warn + ' · ควร Export สำรองก่อน</div>' +
      '<div class="flex flex-wrap gap-2 mb-3"><input class="inp" style="max-width:260px" data-fq placeholder="ค้นหา Item / ชื่อ / LPN" value="' + esc(fq) + '"><span class="sub" style="align-self:center">' + (fq ? 'พบ ' + L.length + ' จาก ' + all.length : all.length + ' รายการ') + '</span><button class="btn d" data-a="all"' + (L.length ? '' : ' disabled') + '>' + (fq ? 'ล้างที่ค้นเจอ (' : 'ล้างทั้งหมด (') + L.length + ' รายการ)</button><div class="flex-1"></div><button class="btn" data-a="close">ปิด</button></div>' +
      '<div class="grid gap-2">' + (L.map((r, i) => '<div class="card p-2 flex flex-wrap items-center gap-2"><div class="flex-1" style="min-width:220px">' + C.line(r) +
        ' · <span class="mono">' + esc(r.item) + '</span> ' + esc(r.name) + ' · ' + C.sum(r) + ' <span class="chip">' + esc(r.wh) + '</span> <span class="sub">' + esc(r.at) + '</span></div>' +
        '<button class="btn s d" data-one="' + all.indexOf(r) + '">ล้างรายการนี้</button></div>').join('') || '<div class="sub" style="text-align:center;padding:20px">' + (fq ? 'ไม่พบรายการที่ค้นหา' : 'ไม่มีประวัติเหลือแล้ว') + '</div>') + '</div></div>';
    if (had) { const i2 = d.querySelector('[data-fq]'); i2.focus(); i2.setSelectionRange(i2.value.length, i2.value.length); }
  };
  d.addEventListener('input', e => { if (e.target.hasAttribute('data-fq')) { fq = e.target.value.trim().toLowerCase(); view(); } });
  d.addEventListener('click', e => {
    const b = e.target.closest('button'); if (!b) return;
    if (b.dataset.a === 'close') return d.close();
    if (b.dataset.one !== undefined) {                              // ล้างทีละรายการ
      const rec = C.get()[+b.dataset.one]; if (!rec) return;
      C.set(C.get().filter(m => m !== rec)); if (kind === 'merge' && mLast === rec) mLast = null;
      log('ล้างประวัติ', { item: rec.item, lpn: C.lpn(rec), lot: '', qty: C.qty(rec), wh: rec.wh }, 'ล้างประวัติ' + lab + ' 1 รายการ');
      refresh(); toast('ล้างประวัติ 1 รายการแล้ว'); return view();
    }
    if (b.dataset.a === 'all') {                                    // ล้างทั้งหมด (ยืนยันอีกครั้ง)
      const tgt = fq ? C.get().filter(r => C.key(r).toLowerCase().includes(fq)) : C.get().slice(), n = tgt.length;
      modal('ล้างประวัติการ' + lab + (fq ? 'ที่ค้นเจอ' : 'ทั้งหมด'), '<div>จะลบประวัติ <b>' + n + '</b> รายการ<br><span class="sub">สต็อกคงเดิม · ย้อนกลับไม่ได้ — ควร Export สำรองก่อน</span></div>',
        [['ยกเลิก'], [fq ? 'ล้างที่ค้นเจอ' : 'ล้างทั้งหมด', 'd', () => { C.set(C.get().filter(r => !tgt.includes(r))); if (kind === 'merge' && tgt.includes(mLast)) mLast = null; log('ล้างประวัติ', { item: '', lpn: '', lot: '', qty: 0, wh: '' }, 'ล้างประวัติ' + lab + ' ' + n + ' รายการ'); refresh(); toast('ล้างประวัติการ' + lab + 'แล้ว'); d.close(); }]]);
    }
  });
  d.addEventListener('close', () => d.remove());
  view(); document.body.appendChild(d); d.showModal();
}
$('#bMHClr').onclick = () => clearHistDlg('merge');
$('#bCHClr').onclick = () => clearHistDlg('cut');
$('#bFHClr').onclick = () => clearHistDlg('fix');
$('#bCHAll').onclick = exportCutAll; $('#bMHAll').onclick = exportMergeAll;
$('#bMClr').onclick = () => { mSel.clear(); mDest = ''; renderMrg(); };
$('#bMAuto').onclick = () => mAuto('cnt');
$('#bMAutoB').onclick = () => mAuto('desc');
$('#bMrg').onclick = () => {
  const { item, wh } = mCur(), ch = mPallets(item, wh).filter(p => mSel.has(p.lpn)); if (ch.length < 2 || ch.some(p => !mOk(p))) return;
  const tot = r2(ch.reduce((a, p) => a + p.qty, 0)), cap = capOf(item, ch[0].wh);
  modal('ยืนยันการรวมเลท', '<div>รวมเข้า LPN <b>' + esc(mDest) + '</b><br>' + ch.map(p => '<span class="mono">' + esc(p.lpn) + '</span> (' + fmt(p.qty) + ' CS)').join(' + ') + ' = <b>' + fmt(tot) + '</b> / Cap ' + fmt(cap) +
    '<br>ยอดหลังรวม: ' + (Math.abs(tot - cap) < 1e-9 ? '<span class="chip ok">เต็ม Cap พอดี</span>' : '<span class="chip wn">น้อยกว่า Cap · ขาดอีก ' + fmt(cap - tot) + '</span>') +
    '<br><span class="sub">รวมเสร็จแล้วยอดรวมจะถูกนำออกจากสต็อกทันที (ไม่ต้องตัดยอดซ้ำ) · ยกเลิกได้จากประวัติการรวมเลท (คืนสต็อก)</span>' + hidHtml(ch) + '</div>', [['ยกเลิก'], ['ยืนยันรวมเลท', 'p', doMerge]]);
};
$('#bMCut').onclick = () => {
  const { item, wh } = mCur(), ch = mPallets(item, wh).filter(p => mSel.has(p.lpn)); if (!ch.length) return;
  cutPrompt(item, wh, ch.flatMap(p => p.rows), ch);
};
$('#mRes').onclick = e => {
  const b = e.target.closest('[data-cl]'); if (!b || !mLast) return;
  cutPrompt(mLast.item, mLast.wh, rows.filter(r => r.item === mLast.item && r.wh === mLast.wh && r.lpn === mLast.dest));
};
$('#cHist').onclick = e => {
  const dl = e.target.closest('[data-cdel]'); if (dl) { e.preventDefault(); const c = cuts.find(x => String(x.id) === dl.dataset.cdel); if (c) delHist('cut', [c]); return; }
  const u = e.target.closest('[data-cu]'), x = e.target.closest('[data-ce]');
  if (u) {
    e.preventDefault();                                           // ปุ่มอยู่ในแถวสรุป: กดแล้วไม่ต้องขยาย/ยุบรายการ
    const id = u.dataset.cu, n = cuts.length;
    modal('ยกเลิกการตัดยอด', '<div>คืนสต็อกที่ตัดไว้กลับเข้าระบบ — เลือกว่าจะยกเลิก<b>เฉพาะรายการนี้</b> หรือ<b>ทั้งหมด ' + n + ' รายการ</b></div>',
      [['ไม่ใช่'], ['ยกเลิกเฉพาะรายการนี้', 'd', () => undoCut(id)]].concat(undoFound('cut'), n > 1 ? [['ยกเลิกทั้งหมด (' + n + ')', 'd', undoAllCuts]] : []));
  }
  if (x) exportCut(x.dataset.ce);
};
$('#mHist').onclick = e => {
  const dl = e.target.closest('[data-mdel]'); if (dl) { e.preventDefault(); const m = merges.find(x => String(x.id) === dl.dataset.mdel); if (m) delHist('merge', [m]); return; }
  const u = e.target.closest('[data-mu]'), x = e.target.closest('[data-me]');
  if (u) {
    const id = u.dataset.mu, n = merges.length;
    modal('ยกเลิกการรวมเลท', '<div>คืนสต็อกกลับไปยัง LPN และ Location เดิม — เลือกว่าจะยกเลิก<b>เฉพาะรายการนี้</b> หรือ<b>ทั้งหมด ' + n + ' รายการ</b></div>',
      [['ไม่ใช่'], ['ยกเลิกเฉพาะรายการนี้', 'd', () => undoMerge(id)]].concat(undoFound('merge'), n > 1 ? [['ยกเลิกทั้งหมด (' + n + ')', 'd', undoAllMerges]] : []));
  }
  if (x) exportMerge(x.dataset.me);
}; $('#cq').oninput = renderCap;
$('#cb').onchange = e => {                                                    // เปลี่ยน CS ที่จะกำหนด → ช่อง Cap แสดงค่าของ CS นั้น
  const sel = e.target.closest('[data-cw]'); if (!sel) return;
  const it = sel.dataset.cw, inp = $('#cb').querySelector('[data-c="' + CSS.escape(it) + '"]'), m = master[it] || {};
  inp.value = sel.value ? ((m.man || {})[sel.value] || '') : (m.cap || '');
  inp.placeholder = sel.value ? 'ใช้อยู่ ' + fmt(capOf(it, sel.value)) : 'Cap';
  inp.focus();
};
$('#cb').onclick = e => {
  const b = e.target.closest('[data-cs]'), rb = e.target.closest('[data-cr]');
  if (rb) { const m = master[rb.dataset.cr]; if (m) { delete m.man; if (m.capSrc === 'manual' && m.base > 0) { m.cap = m.base; m.capSrc = 'base'; } refresh(); toast('คืนค่า Master ฐานแล้ว'); } return; }
  if (!b) return;
  const it = b.dataset.cs, inp = $('#cb').querySelector('[data-c="' + CSS.escape(it) + '"]'), pin = $('#cb').querySelector('[data-p="' + CSS.escape(it) + '"]'), v = parseFloat(inp.value), pv = parseFloat(pin.value);
  const m = master[it] || (master[it] = {}), sel = $('#cb').querySelector('[data-cw="' + CSS.escape(it) + '"]'), cw = sel ? sel.value : '';
  if (cw) {                                                                   // กำหนด Cap เฉพาะ CS ที่เลือก (ไม่กระทบ CS อื่น)
    if (v > 0) { (m.man || (m.man = {}))[cw] = v; } else if (m.man) { delete m.man[cw]; if (!Object.keys(m.man).length) delete m.man; }
    if (pv > 0) m.prio = pv; else delete m.prio;
    refresh(); toast(v > 0 ? 'บันทึก Cap ของ ' + cw + ' = ' + fmt(v) + ' แล้ว' : 'ล้าง Cap ที่แก้เองของ ' + cw + ' แล้ว'); return;
  }
  if (v > 0) { if (m.cap !== v) { m.cap = v; m.capSrc = m.base === v ? 'base' : 'manual'; } }
  else if (m.base > 0) { m.cap = m.base; m.capSrc = 'base'; }                // เว้นว่าง = กลับไปใช้ค่าฐาน (ถ้ามี) ไม่งั้น Pack / ค่าเริ่มต้น
  else { delete m.cap; delete m.capSrc; }
  if (pv > 0) m.prio = pv; else delete m.prio;
  refresh(); toast('บันทึกแล้ว');
};
/* ลำดับ Item ที่ควรทำก่อน */
$('#mTopBox').addEventListener('click', e => {
  const t = e.target.closest('[data-tw]'); if (t) { topWh = t.dataset.tw; renderTop(); return; }
  const g = e.target.closest('[data-go]'); if (g) { $('#mq').value = ''; mPick = g.dataset.go; renderMrg(); requestAnimationFrame(() => goTo($('#mWork'))); }
});
$('#mPrioBox').addEventListener('click', e => { const g = e.target.closest('[data-go]'); if (g) { $('#mq').value = ''; mPick = g.dataset.go; renderMrg(); requestAnimationFrame(() => goTo($('#mWork'))); } });
$('#bNext').onclick = () => {
  const t = getPrio().todo; if (!t.length) return toast('ทุก Item เป็น OK แล้ว');
  const i = t.findIndex(x => x.key === $('#mi').value), nx = t[(i + 1) % t.length]; $('#mq').value = ''; mPick = nx.key; renderMrg(); requestAnimationFrame(() => goTo($('#mWork')));
};
/* แก้เกิน Cap */
$('#fq').oninput = renderFix; $('#fhq').oninput = renderFix; $('#fFill').onchange = renderFix;
$('#fTb').onclick = e => {
  const b = e.target.closest('[data-fx]'); if (!b) return; const x = fixList[+b.dataset.fx]; if (!x || !x.pl || x.pl.blocked) return;
  const { p, pl } = x, fill = $('#fFill').checked;
  modal('ยืนยันแก้เกิน Cap', '<div>Item <b class="mono">' + esc(p.item) + '</b> · LPN <b class="mono">' + esc(p.lpn) + '</b> ' + fmt(p.qty) + ' → <b>' + fmt(pl.cap) + '</b> (ส่วนเกิน ' + fmt(pl.excess) + ' CS)<br>' + planTxt(pl) + '<br><span class="sub">ดึงจากล็อตใหม่สุดก่อน · ยกเลิกได้จากประวัติ</span></div>',
    [['ยกเลิก'], ['ยืนยันแก้ไข', 'p', () => applyFix(p.item, p.wh, p.lpn, fill)]]);
};
$('#bFixAll').onclick = () => {
  const todo = fixList.filter(x => x.pl && !x.pl.blocked), fill = $('#fFill').checked; if (!todo.length) return;
  const ex = r2(todo.reduce((a, x) => a + x.pl.excess, 0)), skip = fixList.length - todo.length;
  modal('ยืนยันแก้เกิน Cap ทั้งหมด', '<div>แก้ <b>' + todo.length + '</b> พาเลท · ย้ายส่วนเกินรวม <b>' + fmt(ex) + '</b> CS' + (fill ? ' (เติมพาเลทอื่นก่อน แล้วเปิด LPN ใหม่)' : ' (เปิด LPN ใหม่ทั้งหมด)') + (skip ? '<br><span class="sub">ข้าม ' + skip + ' พาเลทที่ติด Allocated</span>' : '') + '<br><span class="sub">ยกเลิกทีละรายการได้จากประวัติ</span></div>',
    [['ยกเลิก'], ['ยืนยัน', 'p', () => { let n = 0; todo.forEach(x => { if (applyFix(x.p.item, x.p.wh, x.p.lpn, fill, true)) n++; }); refresh(); toast('แก้เกิน Cap ' + n + ' พาเลทเรียบร้อย'); }]]);
};
$('#fHist').onclick = e => {
  const u = e.target.closest('[data-fu]'); if (!u) return; e.preventDefault();
  const id = u.dataset.fu, n = fixes.length;
  modal('ยกเลิกการแก้เกิน Cap', '<div>คืนส่วนเกินกลับ LPN เดิม — เลือกว่าจะยกเลิก<b>เฉพาะรายการนี้</b> หรือ<b>ทั้งหมด ' + n + ' รายการ</b></div>',
    [['ไม่ใช่'], ['ยกเลิกเฉพาะรายการนี้', 'd', () => undoFix(id)]].concat(undoFound('fix'), n > 1 ? [['ยกเลิกทั้งหมด (' + n + ')', 'd', undoAllFixes]] : []));
};

/* ===================== สรุปประจำวัน ===================== */
const ymd = d => d.getFullYear() + '-' + String(d.getMonth() + 1).padStart(2, '0') + '-' + String(d.getDate()).padStart(2, '0');
function sumCalc() {
  if (!sDay) sDay = ymd(new Date());
  const [y, m, d] = sDay.split('-').map(Number), t = y * 10000 + m * 100 + d, wh = $('#sWh').value, inD = r => recDM(r).t === t && (!wh || r.wh === wh);
  const M = merges.filter(inD), C = cuts.filter(inD), F = fixes.filter(inD), blank = () => ({ sets: 0, rel: 0, mctn: 0, cuts: 0, cctn: 0, fix: 0 }), cs = {}, it = {}, tot = blank();
  const add = (rec, fn) => { const a = cs[rec.wh] || (cs[rec.wh] = blank()), k = rec.item + '|' + rec.wh, b = it[k] || (it[k] = Object.assign(blank(), { item: rec.item, name: rec.name || nameOf(rec.item), wh: rec.wh })); [a, b, tot].forEach(fn); };
  M.forEach(r => add(r, o => { o.sets++; o.rel += r.src.length; o.mctn = r2(o.mctn + (r.removed ? r.total : 0)); }));
  C.forEach(r => add(r, o => { o.cuts++; o.cctn = r2(o.cctn + r.total); }));
  F.forEach(r => add(r, o => { o.fix++; }));
  return { y, m, d, wh, cs, it, tot, n: M.length + C.length + F.length };
}
function renderSum() {
  const whs = [...new Set(rows.map(r => r.wh).concat(merges.map(r => r.wh), cuts.map(r => r.wh)))].sort(CO.compare), cur = $('#sWh').value;
  $('#sWh').innerHTML = '<option value="">ทุกคลัง</option>' + whs.map(w => '<option' + (w === cur ? ' selected' : '') + '>' + esc(w) + '</option>').join('');
  const S = sumCalc(), T = S.tot; $('#sDate').value = sDay;
  $('#sTit').textContent = 'สรุปประจำวันที่ ' + S.d + '/' + S.m + '/' + (S.y + 543) + (S.wh ? ' · ' + S.wh : '');
  const tile = (l, v, u, sub, cls) => '<div class="card p-3' + (cls || '') + '"><div class="sub">' + l + '</div><div class="text-xl font-semibold mono">' + v + (u ? '<span class="u">' + u + '</span>' : '') + '</div>' + (sub ? '<div class="sub">' + sub + '</div>' : '') + '</div>';
  $('#sKpi').innerHTML = tile('รวมเลท', T.sets, 'ชุด', 'ปล่อย ' + T.rel + ' · เก็บ ' + T.sets + ' พาเลท') + tile('ได้พื้นที่คืน', T.rel - T.sets, 'พาเลท', 'ปล่อย − เก็บ', T.rel - T.sets > 0 ? ' kpi-ok' : '') +
    tile('ยอดนำออกจากสต็อก', fmt(T.mctn + T.cctn), 'CTN', 'รวมเลท ' + fmt(T.mctn) + ' · ตัดยอด ' + fmt(T.cctn)) + tile('ตัดยอด', T.cuts, 'ครั้ง', fmt(T.cctn) + ' CTN') + tile('แก้เกิน Cap', T.fix, 'ครั้ง');
  const tb = (head, body, empty) => body.length ? '<table><thead><tr>' + head.map(h => '<th' + (h[1] ? ' class="r"' : '') + '>' + h[0] + '</th>').join('') + '</tr></thead><tbody>' + body.join('') + '</tbody></table>' : '<div class="sub">' + empty + '</div>',
    td = (v, r) => '<td' + (r ? ' class="r mono"' : '') + '>' + v + '</td>', z = v => v || '<span class="sub">—</span>', empty = 'ยังไม่มีการรวมเลท / ตัดยอด / แก้เกิน Cap ในวันที่เลือก';
  const H = [['ชุด', 1], ['ปล่อย', 1], ['เก็บ', 1], ['ได้คืน', 1], ['ยอดรวมเลท (CTN)', 1], ['ตัดยอด (ครั้ง)', 1], ['ตัดยอด (CTN)', 1], ['แก้เกิน Cap', 1]];
  const vals = o => td(z(o.sets), 1) + td(z(o.rel), 1) + td(z(o.sets), 1) + td(z(o.rel - o.sets), 1) + td(z(o.mctn ? fmt(o.mctn) : 0), 1) + td(z(o.cuts), 1) + td(z(o.cctn ? fmt(o.cctn) : 0), 1) + td(z(o.fix), 1);
  const wk = Object.keys(S.cs).sort(CO.compare);
  $('#sCs').innerHTML = tb([['CS']].concat(H), wk.map(w => '<tr><td><b>' + esc(w) + '</b></td>' + vals(S.cs[w]) + '</tr>').concat(wk.length > 1 ? ['<tr><td><b>รวม</b></td>' + vals(T).replace(/<td/g, '<td style="font-weight:600"') + '</tr>'] : []), empty);
  const ik = Object.keys(S.it).sort((a, b) => S.it[b].sets - S.it[a].sets || S.it[b].mctn - S.it[a].mctn || CO.compare(a, b));
  $('#sItem').innerHTML = tb([['Item'], ['CS']].concat(H), ik.map(k => { const o = S.it[k]; return '<tr><td><span class="mono"><b>' + esc(o.item) + '</b></span> ' + esc(o.name) + '</td><td>' + esc(o.wh) + '</td>' + vals(o) + '</tr>'; }), empty);
  const pr = getPrio(), cw = [...new Set(PAL.map(p => p.wh))].sort(CO.compare);
  $('#sTodo').innerHTML = tb([['CS'], ['พาเลทในสต็อก', 1], ['Item รอดำเนินการ', 1], ['รวมแล้วว่างได้อีก (พาเลท)', 1], ['ติด Allocated (พาเลท)', 1], ['เกิน Cap (พาเลท)', 1]],
    cw.map(w => { const l = pr.todo.filter(x => x.wh === w); return '<tr><td><b>' + esc(w) + '</b></td>' + td(PAL.filter(p => p.wh === w).length, 1) + td(z(l.length), 1) + td(z(l.reduce((a, x) => a + x.freed, 0)), 1) + td(z(l.reduce((a, x) => a + x.held, 0)), 1) + td(z(l.reduce((a, x) => a + x.over, 0)), 1) + '</tr>'; }), 'ยังไม่มีข้อมูลสต็อก');
}
function sumExport() {
  const S = sumCalc(), T = S.tot, th = S.d + '/' + S.m + '/' + (S.y + 543), line = o => [o.sets, o.rel, o.sets, o.rel - o.sets, o.mctn, o.cuts, o.cctn, o.fix], head = ['ชุด', 'ปล่อย', 'เก็บ', 'ได้คืน', 'ยอดรวมเลท (CTN)', 'ตัดยอด (ครั้ง)', 'ตัดยอด (CTN)', 'แก้เกิน Cap'];
  const aoa = [['สรุปประจำวันที่ ' + th + (S.wh ? ' · ' + S.wh : '')], [], ['รวมทั้งหมด'], head, line(T), [], ['แยกตาม CS'], ['CS'].concat(head)];
  Object.keys(S.cs).sort(CO.compare).forEach(w => aoa.push([w].concat(line(S.cs[w]))));
  aoa.push([], ['แยกตาม Item'], ['Item', 'ชื่อสินค้า', 'CS'].concat(head));
  Object.keys(S.it).sort(CO.compare).forEach(k => { const o = S.it[k]; aoa.push([o.item, o.name, o.wh].concat(line(o))); });
  if (S.n === 0) return toast('วันนี้ยังไม่มีรายการให้ Export');
  dl(aoa, 'สรุปประจำวัน_' + sDay + '.xlsx', 'สรุปประจำวัน');
}
$('#sDate').onchange = e => { if (e.target.value) { sDay = e.target.value; renderSum(); } };
$('#sPrev').onclick = () => { const [y, m, d] = sumCalc() && sDay.split('-').map(Number); sDay = ymd(new Date(y, m - 1, d - 1)); renderSum(); };
$('#sNext').onclick = () => { const [y, m, d] = sumCalc() && sDay.split('-').map(Number); sDay = ymd(new Date(y, m - 1, d + 1)); renderSum(); };
$('#sToday').onclick = () => { sDay = ymd(new Date()); renderSum(); };
$('#sWh').onchange = renderSum; $('#sPrint').onclick = () => window.print(); $('#sXls').onclick = sumExport;

/* ===================== แจ้งเตือนเวอร์ชันใหม่ (ใช้เมื่อเปิดผ่าน URL เช่น GitHub Pages) ===================== */
const APP_VER = ($('meta[name="app-version"]') || {}).content || '';
$('#verTx').textContent = APP_VER ? 'v' + APP_VER : '';
async function checkVer() {
  if (!/^https?:$/.test(location.protocol) || !APP_VER) return;               // เปิดจากไฟล์ในเครื่อง (file://) ไม่ตรวจ
  try {
    const r = await fetch(location.pathname + location.search, { cache: 'no-store' }), rd = r.body.getReader(), dec = new TextDecoder();
    let t = ''; while (t.length < 4096) { const { done, value } = await rd.read(); if (done) break; t += dec.decode(value, { stream: true }); }
    rd.cancel();                                                                // อ่านแค่ส่วนหัวไฟล์ ไม่ดึงทั้งไฟล์
    const m = t.match(/<meta name="app-version" content="([^"]*)"/);
    if (m && m[1] && m[1] !== APP_VER) showUpd(m[1]);
  } catch (e) { /* ออฟไลน์/เข้าไม่ได้ → ข้ามเงียบ ๆ */ }
}
function showUpd(v) {
  try { if (sessionStorage.getItem('updSkip') === v) return; } catch (e) {}
  if ($('#updBar')) return;
  const d = document.createElement('div'); d.id = 'updBar'; d.setAttribute('role', 'status');
  d.innerHTML = '<span>มีเวอร์ชันใหม่ <b>v' + esc(v) + '</b> (ตอนนี้ v' + esc(APP_VER) + ') · ข้อมูลในเครื่องของคุณไม่หาย</span><button class="btn s p" id="updGo">โหลดเวอร์ชันใหม่</button><button class="btn s" id="updLater">ไว้ทีหลัง</button>';
  document.body.appendChild(d);
  $('#updGo').onclick = () => location.reload();
  $('#updLater').onclick = () => { try { sessionStorage.setItem('updSkip', v); } catch (e) {} d.remove(); };
}
setTimeout(checkVer, 3000); setInterval(checkVer, 30 * 60 * 1000);
document.addEventListener('visibilitychange', () => { if (!document.hidden) checkVer(); });
function setTab(t) { tab = t; $$('.tab').forEach(b => b.classList.toggle('on', b.dataset.t === t)); ['stock', 'opt', 'mrg', 'fix', 'cap', 'log', 'sum'].forEach(x => $('#v-' + x).classList.toggle('hide', x !== t)); render(); }
$('#tabs').onclick = e => { const b = e.target.closest('.tab'); if (b) setTab(b.dataset.t); };
document.addEventListener('keydown', e => { if (e.key === '/' && !/INPUT|SELECT|TEXTAREA/.test(document.activeElement.tagName)) { e.preventDefault(); setTab('stock'); $('#q').focus(); } });

/* ธีม: ตามระบบ → สว่าง → มืด */
const TH = ['', 'light', 'dark'];
function setTheme(i) { const t = TH[i]; t ? document.documentElement.dataset.theme = t : delete document.documentElement.dataset.theme; $('#bTheme').textContent = ['ธีม: ตามระบบ', 'ธีม: สว่าง', 'ธีม: มืด'][i]; try { localStorage.setItem('wms_th', i); } catch (e) {} }
let ti = 0; try { ti = +localStorage.getItem('wms_th') || 0; } catch (e) {}
setTheme(ti); $('#bTheme').onclick = () => setTheme(ti = (ti + 1) % 3);

/* แถบตัวกรองของแท็บจัดชุด / รวมเลท */
$('#oBar').innerHTML = barHtml('o'); $('#mBar').innerHTML = barHtml('m');
function barEvt(e) {
  const t = e.target.closest('[data-fk]'); if (!t) return;
  const k = t.dataset.fk, f = FS[k];
  if (t.dataset.fr) { Object.keys(f).forEach(x => f[x] = ''); $$('[data-fk="' + k + '"][data-ff]').forEach(i => i.value = ''); }
  else f[t.dataset.ff] = t.value;
  if (k === 'o') renderOpt(); else renderMrg();
}
['#oBar', '#mBar'].forEach(s => { $(s).addEventListener('input', barEvt); $(s).addEventListener('click', e => { if (e.target.closest('[data-fr]')) barEvt(e); }); });

/* ===== โลโก้บริษัท (ใช้ไฟล์ข้าง HTML ใน GitHub / หรืออัปโหลดเอง) ===== */
const DEFAULT_LOGO = 'data:image/jpeg;base64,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';   // โลโก้ SUNGROUP ค่าเริ่มต้น (ฝังในไฟล์)
const LOGO_FILES = ['Logo sungroup.jpg', 'Logo sungroup.png', 'Logo sungroup.jpeg', 'logo.png', 'logo.jpg', 'logo.jpeg', 'logo.svg'];
function showLogo(src) {                               // แสดงโลโก้ในหัวเว็บ + ตั้งเป็น favicon
  const im = $('#logoImg'); im.src = src; im.classList.remove('hide'); $('#logoMk').classList.add('hide');
  const fav = $('#fav'); if (fav) { fav.removeAttribute('type'); fav.href = src; }
  const ap = document.querySelector('link[rel="apple-touch-icon"]'); if (ap) ap.href = src;
}
function findLogo(i) {                                 // ลองหาไฟล์โลโก้ตามลำดับ
  if (i >= LOGO_FILES.length) return showLogo(DEFAULT_LOGO);        // ไม่มีไฟล์โลโก้ข้าง HTML → ใช้โลโก้ที่ฝังไว้
  const t = new Image(); t.onload = () => showLogo(encodeURI(LOGO_FILES[i])); t.onerror = () => findLogo(i + 1); t.src = encodeURI(LOGO_FILES[i]);
}
(function initLogo() {
  let saved = null; try { saved = localStorage.getItem('wms_logo'); } catch (e) {}
  if (saved) showLogo(saved); else findLogo(0);       // รูปที่อัปโหลดเองมาก่อน ถ้าไม่มีใช้ไฟล์ในโฟลเดอร์เดียวกับ HTML
  $('#logoBox').onclick = e => {
    if (e.shiftKey) { try { localStorage.removeItem('wms_logo'); } catch (x) {} location.reload(); return; }
    $('#logoFile').click();
  };
  $('#logoFile').onchange = e => {
    const f = e.target.files[0]; e.target.value = ''; if (!f) return;
    const fr = new FileReader();
    fr.onload = () => { const im = new Image(); im.onload = () => {            // ย่อรูปไม่เกิน 256px เพื่อเก็บในเบราว์เซอร์
      const k = Math.min(1, 256 / Math.max(im.width, im.height)), c = document.createElement('canvas');
      c.width = Math.max(1, Math.round(im.width * k)); c.height = Math.max(1, Math.round(im.height * k));
      c.getContext('2d').drawImage(im, 0, 0, c.width, c.height);
      const d = c.toDataURL('image/png'); try { localStorage.setItem('wms_logo', d); } catch (x) {}
      showLogo(d); toast('ตั้งโลโก้แล้ว');
    }; im.src = fr.result; };
    fr.readAsDataURL(f);
  };
})();

load().then(refresh);
})();

// ==========================================

(function(){var F=[["IBM Plex Sans Thai","'IBM Plex Sans Thai'",15],["Sarabun","'Sarabun'",16],["Anuphan","'Anuphan'",15],["Niramit","'Niramit'",16],["Kanit","'Kanit'",14.5],["Noto Sans Thai","'Noto Sans Thai'",14.5]];
var r=document.documentElement,k="pmsFont",cur=0;try{cur=+localStorage.getItem(k)||0}catch(e){}
function ap(i){var f=F[i]||F[0];r.style.setProperty("--ff",f[1]+",'Prompt',system-ui,sans-serif");r.style.setProperty("--fs",f[2]+"px");try{localStorage.setItem(k,i)}catch(e){}}
ap(cur);var s=document.createElement("select");s.id="fontSel";s.title="เลือกฟอนต์";
F.forEach(function(f,i){var o=document.createElement("option");o.value=i;o.textContent="ฟอนต์: "+f[0];s.appendChild(o)});
s.value=cur;s.onchange=function(){ap(+s.value)};
var h=document.querySelector(".hd>div:nth-of-type(1)");if(h)h.appendChild(s);})();

// ==========================================

(function(){var dz=document.getElementById("dz"),n=0;
function hasF(e){var t=e.dataTransfer&&e.dataTransfer.types;return t&&Array.prototype.indexOf.call(t,"Files")>=0}
function say(m){try{toast(m)}catch(x){alert(m)}}
function show(){var on=document.querySelector(".tab.on"),cap=on&&on.dataset.t==="cap";
dz.querySelectorAll(".z").forEach(function(z){z.classList.remove("hot");z.classList.toggle("rec",cap?z.dataset.in==="fCap":z.dataset.in==="fIn")});dz.classList.add("on")}
function hide(){n=0;dz.classList.remove("on")}
window.addEventListener("dragenter",function(e){if(!hasF(e))return;e.preventDefault();if(n++===0)show()});
window.addEventListener("dragleave",function(e){if(!hasF(e))return;if(--n<=0)hide()});
window.addEventListener("dragover",function(e){if(!hasF(e))return;e.preventDefault();e.dataTransfer.dropEffect="copy";
dz.querySelectorAll(".z").forEach(function(z){z.classList.toggle("hot",z.contains(e.target))})});
window.addEventListener("drop",function(e){if(!hasF(e))return;e.preventDefault();var z=e.target.closest&&e.target.closest("#dz .z");hide();if(!z)return;
var fs=e.dataTransfer.files;if(!fs.length)return;var f=fs[0];
if(!/\.(xlsx|xls|csv)$/i.test(f.name))return say("รองรับเฉพาะไฟล์ .xlsx .xls .csv");
var inp=document.getElementById(z.dataset.in),dt=new DataTransfer();dt.items.add(f);inp.files=dt.files;inp.dispatchEvent(new Event("change",{bubbles:true}));
if(fs.length>1)say("นำเข้าไฟล์แรกเท่านั้น: "+f.name)});
window.addEventListener("dragend",hide);document.addEventListener("keydown",function(e){if(e.key==="Escape")hide()});
var a=document.getElementById("bImp"),b=document.getElementById("bCapIn");
if(a)a.title="คลิกเลือกไฟล์ หรือลากไฟล์มาวางที่หน้านี้ได้เลย";if(b)b.title="คลิกเลือกไฟล์ หรือลากไฟล์มาวางที่หน้านี้ได้เลย"})();

// ==========================================

(function(){var $=function(q){return document.querySelector(q)},B=document.body,L=function(k){try{return localStorage.getItem(k)}catch(e){return null}},S=function(k,v){try{localStorage.setItem(k,v)}catch(e){}};
var tabs=[].slice.call(document.querySelectorAll(".tab")),IC=["📦","🧩","🔗","🛠","🧮","🕘","📊"];tabs.forEach(function(t,i){t.dataset.ic=IC[i]||"•"});
/* สีหลัก */
var A=[["อินดิโก","#4338ca","#8b93ff"],["ทะเล","#0e7490","#4cc9e0"],["ชมพูกุหลาบ","#be185d","#ff8fbd"],["เขียวป่า","#15803d","#5fd68a"],["ส้มอิฐ","#c2410c","#ff9d66"],["กราไฟต์","#374151","#b4bcc9"]];
var st=document.createElement("style");document.head.appendChild(st);
function acc(i){var a=A[i]||A[0],l="--ac:"+a[1]+";--ac2:color-mix(in srgb,"+a[1]+" 10%,#fff);--onac:#fff",d="--ac:"+a[2]+";--ac2:color-mix(in srgb,"+a[2]+" 22%,#151922);--onac:#0a1224";
st.textContent=":root{"+l+"}@media(prefers-color-scheme:dark){:root:not([data-theme=light]){"+d+"}}:root[data-theme=dark]{"+d+"}";S("pmsAcc",i);[].forEach.call(document.querySelectorAll("#pnSw button"),function(b,j){b.classList.toggle("on",j==i)})}
var sw=$("#pnSw");A.forEach(function(a,i){var b=document.createElement("button");b.title=a[0];b.style.background=a[1];b.onclick=function(){acc(i)};sw.appendChild(b)});acc(+L("pmsAcc")||0);
/* กะทัดรัด / ย่อเมนู */
var dn=$("#pnD");function dens(v){B.classList.toggle("dense",v);dn.checked=v;S("wmsDens",v?1:0)}dn.onchange=function(){dens(dn.checked)};dens(L("wmsDens")==="1");
function sbm(v){B.classList.toggle("sbmin",v);S("wmsSb",v?1:0);t.textContent=v?"»":"«";0}
var h=$(".hd"),t=document.createElement("button");t.id="sbT";t.className="btn";t.title="ย่อ/ขยายเมนูข้าง";t.onclick=function(){sbm(!B.classList.contains("sbmin"))};h.insertBefore(t,h.firstChild);sbm(L("wmsSb")==="1");
/* ปุ่มปรับแต่ง + ย้ายตัวเลือกฟอนต์เข้าแผง */
var pb=document.createElement("button");pb.id="pnB";pb.className="btn";pb.textContent="🎨 ปรับแต่ง · Alt+K";h.appendChild(pb);
var fs=$("#fontSel");if(fs)$("#pnF").appendChild(fs);var pn=$("#pn");
pb.onclick=function(e){e.stopPropagation();pn.classList.toggle("on")};document.addEventListener("click",function(e){if(!pn.contains(e.target))pn.classList.remove("on")});
/* ค้นหาคำสั่งด่วน */
var cp=$("#cp"),ci=$("#cpI"),cl=$("#cpL"),items=[],sel=0;
function build(){items=[];tabs.forEach(function(x){items.push({n:(x.dataset.ic||"")+" ไปแท็บ "+x.textContent.trim(),k:"tab",f:function(){x.click()}})});
[["bImp","📥 นำเข้าสต็อก Excel / CSV"],["bCapIn","📥 นำเข้า Master Cap"],["bExp","📤 Export ที่กรองแล้ว"],["bCapOut","📤 Export Master Cap"],["bTheme","🌓 สลับธีม สว่าง/มืด"],["bManual","📖 คู่มือ"]].forEach(function(a){var e=document.getElementById(a[0]);if(e)items.push({n:a[1],k:"action",f:function(){e.click()}})});
items.push({n:"📢 มีอะไรใหม่ (ประกาศอัปเดต)",k:"news",f:function(){window.__news&&window.__news()}});items.push({n:"🎨 เปิดแผงปรับแต่ง (สี · ฟอนต์)",k:"setting",f:function(){pn.classList.add("on")}},{n:"↔ ย่อ/ขยายเมนูข้าง",k:"setting",f:function(){sbm(!B.classList.contains("sbmin"))}},{n:"☰ สลับตารางกะทัดรัด",k:"setting",f:function(){dens(!B.classList.contains("dense"))}});
A.forEach(function(a,i){items.push({n:"● สีหลัก: "+a[0],k:"setting",f:function(){acc(i)}})})}
function draw(){var q=ci.value.trim().toLowerCase(),v=items.filter(function(x){return!q||x.n.toLowerCase().indexOf(q)>=0});sel=Math.min(sel,Math.max(0,v.length-1));cp._v=v;
cl.innerHTML="";v.forEach(function(x,i){var li=document.createElement("li");li.className=i==sel?"on":"";li.innerHTML="<span></span><small>"+x.k+"</small>";li.firstChild.textContent=x.n;li.onmousedown=function(e){e.preventDefault();run(x)};cl.appendChild(li)});if(!v.length)cl.innerHTML="<li><span>ไม่พบคำสั่ง</span></li>"}
function run(x){close();x.f()}function open(){build();sel=0;ci.value="";cp.classList.add("on");draw();ci.focus()}function close(){cp.classList.remove("on")}
ci.oninput=function(){sel=0;draw()};cp.onmousedown=function(e){if(e.target===cp)close()};
ci.onkeydown=function(e){var v=cp._v||[];if(e.key==="ArrowDown"){e.preventDefault();sel=(sel+1)%Math.max(1,v.length);draw()}else if(e.key==="ArrowUp"){e.preventDefault();sel=(sel-1+v.length)%Math.max(1,v.length);draw()}else if(e.key==="Enter"&&v[sel]){e.preventDefault();run(v[sel])}else if(e.key==="Escape"){close()}};
document.addEventListener("keydown",function(e){if(e.altKey&&!e.ctrlKey&&!e.metaKey&&e.code==="KeyK"){e.preventDefault();e.stopPropagation();cp.classList.contains("on")?close():open()}else if(e.key==="Escape")pn.classList.remove("on")},true)})();

// ==========================================

(function(){
var $=function(q){return document.querySelector(q)},sec=$('#v-stock'),W=function(){return window.__WMS};
/* ---------- 3) ปุ่มกรองด่วน ---------- */
var P=[['all','ทั้งหมด',{},null,''],['over','⚠ เกิน Cap',{st:'over'},function(p){return p.st==='over'},'bad'],['merge','รอรวม',{st:'merge'},function(p){return p.st==='merge'},'wn'],['ok','OK',{st:'ok'},function(p){return p.st==='ok'},'ok'],
['alloc','ติด Allocated',{st:'alloc'},function(p){return p.st==='full'||p.st==='partial'},'bad'],['part','จองบางล็อต',{st:'partial'},function(p){return p.st==='partial'},'bad'],['free','Allocated = 0',{alloc:'free'},function(p){return p.alloc<=0},''],['hold','Status ไม่ผ่าน',{fs:'not'},function(p){return p.st==='hold'},'wn']];
var K=['st','alloc','fs'],qf=document.createElement('div');qf.id='qf';
var top=sec.querySelector('.p-3');top.parentNode.insertBefore(qf,top.nextSibling);
function el(k){return $('[data-f="'+k+'"]')}
function val(k){var e=el(k);return e?e.value:''}
function isOn(f){return K.every(function(k){return val(k)===(f[k]||'')})}
function apply(f){K.forEach(function(k){var e=el(k),v=f[k]||'';if(e&&e.value!==v){e.value=v;e.dispatchEvent(new Event('input',{bubbles:true}))}})}
qf.addEventListener('click',function(e){var b=e.target.closest('.qb');if(!b)return;apply(P[+b.dataset.i][2])});
function chips(){var pal=W().pal();qf.innerHTML=P.map(function(x,i){var n=x[3]?pal.filter(x[3]).length:pal.length;return'<button class="qb'+(isOn(x[2])?' on':'')+(n?'':' z')+'" data-i="'+i+'" data-t="'+x[4]+'" title="จำนวนพาเลท">'+x[1]+' <span class="n">'+n.toLocaleString()+'</span></button>'}).join('')}
/* ---------- 2) หน้าต้อนรับเมื่อยังไม่มีข้อมูล ---------- */
var wl=document.createElement('div');wl.id='wl';sec.appendChild(wl);
function welcome(){var cap=Object.keys(W().master()).some(function(k){var m=W().master()[k];return m&&(m.capSrc==='base'||m.caps)});
wl.innerHTML='<div class="w"><h2>👋 เริ่มต้นใช้งาน</h2><div class="sub">ยังไม่มีข้อมูลสต็อก ทำตามขั้นตอนด้านล่างได้เลย — ระบบจะให้ยืนยันก่อนนำเข้าเสมอ</div><div class="g">'+
'<div class="s'+(cap?' done':' cur')+'"><div class="no">'+(cap?'✓':'1')+'</div><b>Master Cap</b><div class="sub">'+(cap?'มี Master Cap ในระบบแล้ว นำเข้าเพิ่มหรืออัปเดตได้ทุกเมื่อ':'ไฟล์ Item + Master Cap (หรือ Master Cap update แยกคลัง) เพื่อให้ตรวจ Cap ได้ถูกต้อง')+'</div><button class="btn'+(cap?'':' p')+'" data-w="bCapIn">📂 เลือกไฟล์ Master Cap</button></div>'+
'<div class="s'+(cap?' cur':'')+'"><div class="no">2</div><b>สต็อกคงเหลือ</b><div class="sub">ไฟล์ Excel / CSV ที่มีคอลัมน์ Item และ LPN ระบบหาแถวหัวตารางให้เอง</div><button class="btn'+(cap?' p':'')+'" data-w="bImp">📥 เลือกไฟล์สต็อก</button></div>'+
'<div class="s"><div class="no">3</div><b>ดูผลและจัดการ</b><div class="sub">ดูพาเลท OK / รอรวม / เกิน Cap ด้วยปุ่มกรองด่วน แล้วไปแท็บจัดชุดหรือแก้เกิน Cap</div></div></div>'+
'<div class="dz">⬇ หรือ <b>ลากไฟล์ Excel มาวางที่หน้านี้</b> ได้เลย · กด <b>Alt + K</b> เพื่อค้นหาคำสั่งด่วน</div></div>'}
wl.addEventListener('click',function(e){var b=e.target.closest('[data-w]');if(b)document.getElementById(b.dataset.w).click()});
var q=0;function upd(){q=0;var empty=!W().rows().length;sec.classList.toggle('empty',empty);empty?welcome():chips()}
function sch(){if(!q)q=requestAnimationFrame(upd)}
['#tb','#cnt'].forEach(function(id){var n=$(id);if(n)new MutationObserver(sch).observe(n,{childList:true,characterData:true,subtree:true})});
document.addEventListener('input',function(e){if(e.target.matches&&e.target.matches('[data-f]'))sch()});
upd()})();

// ==========================================

(function(){
/* ============================================================
   ประกาศอัปเดต — เพิ่มรายการใหม่ไว้บนสุดของ CHANGELOG (ใหม่สุดอยู่บน)
   v = เลขเวอร์ชัน (ห้ามซ้ำ) · d = วันที่ YYYY-MM-DD · t = หัวข้อ
   items: [ประเภท, ข้อความ] ประเภท = new (ใหม่) | imp (ปรับปรุง) | fix (แก้ไข)
   พอเพิ่มรายการใหม่ ทุกคนจะเห็นจุดแดงที่ปุ่ม และมีหน้าต่างเด้งขึ้นครั้งเดียว
   ============================================================ */
var CHANGELOG=[
{v:'5.0',d:'2026-12-09',t:'หน้าตาใหม่ทั้งหมด',items:[
 ['imp','ออกแบบหน้าตาใหม่ทั้งระบบ: เมนูข้างโทนหมึก ไอคอนใหม่ หัวหน้าพร้อมปุ่มคำสั่งรวมไว้บนสุด การ์ดตัวเลข ตาราง ปุ่ม และหน้าต่างต่าง ๆ'],
 ['imp','ฟอนต์เริ่มต้น IBM Plex Sans Thai และชุดสีหลักใหม่ 6 สี (เปลี่ยนได้ที่ปุ่ม “ปรับแต่ง”)'],
 ['imp','ขั้นตอนรวมเลทเป็นแถบสถานะ 4 ขั้น เห็นว่าอยู่ขั้นไหน'],
 ['imp','เลิกย่อหน้าเว็บอัตโนมัติ แสดงขนาดจริงตามจอ'],
 ['imp','การคำนวณ Cap การรวมเลท ตัดยอด แก้เกิน Cap การนำเข้า/ส่งออก และข้อมูลเดิมทั้งหมดเหมือนเดิมทุกอย่าง']]},
{v:'4.6',d:'2026-12-07',t:'จัดชุดรวมเลท 2 วิธี + แถบเลื่อนหน้า',items:[
 ['new','แท็บรวมเลท: ปุ่ม “หาชุดที่ตรง Cap · เศษก่อน” ดึงเศษ (พาเลทยอดน้อยหลายใบ) มารวมให้เต็ม Cap ก่อน เพื่อปล่อยพาเลทได้มาก'],
 ['new','แท็บรวมเลท: ปุ่ม “หาชุดที่ตรง Cap · พาเลทใหญ่ก่อน” (วิธีเดิม) แยกเป็นอีกปุ่ม เลือกได้ว่าจะจัดชุดแบบไหน'],
 ['new','แถบเลื่อนหน้า « แรกสุด · ก่อนหน้า · 1 2 3 · ถัดไป · ท้ายสุด » ในหน้าสต็อก แก้เกิน Cap และประวัติ (แทนปุ่มแสดงเพิ่ม 200 แถว)'],
 ['imp','ปรับหน้าตาให้เหมือนภาพตัวอย่าง: ส่วนหัวเมนูข้างจัดบรรทัดใหม่ และย่อหน้าเว็บอัตโนมัติตามความกว้างจอ (ต่ำสุด 75%)'],
]},
{v:'4.5.1',d:'2026-11-30',t:'Export ประวัติเฉพาะที่ค้นเจอ',items:[
 ['new','ประวัติรวมเลท / ตัดยอด: ค้นหาแล้วกด “ยกเลิกที่ค้นเจอ (N)” เพื่อยกเลิกทั้งกลุ่มพร้อมกัน (ถามยืนยันก่อน)'],
 ['new','ประวัติรวมเลท / ตัดยอด: พิมพ์รหัส (Item / LPN / ชื่อ) ในช่องค้นหา แล้วกด “Export ที่ค้นเจอ (N)” จะได้ไฟล์ Excel เฉพาะรายการเหล่านั้น ไม่รวมประวัติทั้งหมด'],
]},
{v:'4.5',d:'2026-11-19',t:'เตือน LOT ที่ค้างตำแหน่งอื่น (เช่น STAGE)',items:[
 ['fix','จัดชุด / รวมเลท / ตัดยอด คิดยอดจริงของ “ทั้งพาเลท” ทุก LOT ทุกตำแหน่ง แม้จะกรอง STAGE ออก (เดิมนับเฉพาะแถวที่เห็น ทำให้พาเลทเต็มแต่ดูเหมือนรวมได้)'],
 ['new','ป้าย ⚠ “LOT ค้าง” ที่พาเลทที่มี LOT อยู่ตำแหน่งอื่นที่ถูกกรองซ่อน ในแท็บสต็อก จัดชุด และรวมเลท'],
 ['new','หน้าต่างเตือนก่อนรวมเลท / ตัดยอด (รวมถึงโหมดหาชุดอัตโนมัติ) พร้อมยอดเห็น + ยอดค้าง + ตำแหน่งที่ค้าง'],
 ['new','ตัวกรอง “LOT หลาย Location” และป้ายกระจาย Location ในคอลัมน์สถานะ'],
 ['new','ปุ่มตั้งค่าโหมด LOT ค้างตำแหน่งอื่น: เตือน (ค่าเริ่มต้น) หรือ บล็อก (ห้ามรวม/ตัดจนกว่าจะรับ LOT ที่ค้างเข้าตำแหน่ง)'],
 ['imp','ใบงานและประวัติรวมเลทแสดงทุก LOT ของพาเลท พร้อมตำแหน่งของแต่ละ LOT'],
 ['imp','อัปเดตคู่มือ (ปุ่ม คู่มือ หรือ F1): เพิ่มข้อ 16 อธิบายระบบเตือน LOT ค้างตำแหน่งอื่น พร้อมภาพตัวอย่างและวิธีแก้อาการที่พบบ่อย']]},
{v:'4.4',d:'2026-11-17',t:'เมนูข้างพอดีจอ และปุ่มเรียงเท่ากัน',items:[
 ['imp','แถบเมนูข้างปรับให้พอดีจอโน้ตบุ๊กที่ซูม 100% ไม่ต้องเลื่อน'],
 ['imp','ปุ่มนำเข้า / Export ขยายเต็มความกว้าง ปุ่มอื่นเรียงสองช่องเท่ากัน ระยะห่างสม่ำเสมอ'],
 ['imp','ย้ายเลขเวอร์ชันลงบรรทัดใหม่ใต้ชื่อระบบ'],
 ['fix','แก้ปุ่ม “ทำ” ในหน้ารวมเลทและปุ่มลัดต่าง ๆ ให้เลื่อนลงไปที่ตารางพาเลทได้ถูกต้อง'],
 ['imp','เปลี่ยนปุ่มเรียกค้นหาคำสั่งด่วนเป็น Alt + K เพื่อไม่ให้ชนกับทางลัดของเบราว์เซอร์'],
 ['imp','ไฟล์ Export ใบงานรวมเลท: เหลือเส้นคั่นเฉพาะระหว่างพาเลท และรวมช่อง “รวม” ต่อพาเลทไว้กึ่งกลาง ตามตัวอย่าง'],
 ['imp','อัปเดตคู่มือการใช้งาน (ปุ่ม คู่มือ หรือ F1) ให้ตรงกับเวอร์ชัน 4.4']]},
{v:'4.3',d:'2026-11-17',t:'ชื่อระบบใหม่: PMS',items:[
 ['imp','เปลี่ยนชื่อระบบเป็น PMS (Pallet Management System) · ระบบจัดรวมเลทและตัดยอด ที่ชื่อแท็บเบราว์เซอร์และหัวเมนู'],
 ['imp','ไฟล์ Export ไม่ใส่ชื่อระบบนำหน้าแล้ว (Stock_วันที่.xlsx, MasterCap.xlsx) ข้อมูลเดิมที่บันทึกไว้ในเครื่องยังอยู่ครบ']]},
{v:'4.2',d:'2026-11-17',t:'ทางลัดกรองและหน้าเริ่มต้น',items:[
 ['new','ปุ่มกรองด่วนเหนือตารางสต็อก: เกิน Cap · รอรวม · OK · ติด Allocated ฯลฯ พร้อมจำนวนพาเลท กดครั้งเดียวกรองทันที'],
 ['new','หน้าต้อนรับเมื่อยังไม่มีข้อมูล แนะนำ 3 ขั้นตอน: Master Cap → สต็อก → ดูผล'],
 ['new','ระบบประกาศ “มีอะไรใหม่” (หน้านี้) พร้อมจุดแจ้งเตือนเมื่อมีอัปเดต']]},
{v:'4.1',d:'2026-11-17',t:'นำเข้าง่ายขึ้น และปรับแต่งได้',items:[
 ['new','ลากไฟล์ Excel / CSV มาวางที่หน้าเว็บเพื่อนำเข้าสต็อกหรือ Master Cap ได้เลย'],
 ['new','ค้นหาคำสั่งด่วนด้วย Alt + K สลับแท็บ นำเข้า Export เปลี่ยนธีม'],
 ['new','เลือกสีหลักได้ 6 สี และเลือกฟอนต์ได้ 6 แบบ (ปุ่ม “ปรับแต่ง” ในเมนูข้าง)'],
 ['imp','ตารางแบบกะทัดรัด · ย่อเมนูข้าง · ไอคอนหน้าแท็บ · เปลี่ยนแท็บแบบนุ่มนวล']]},
{v:'4.0',d:'2026-11-17',t:'หน้าตาใหม่ทั้งระบบ',items:[
 ['imp','เปลี่ยนเป็นเมนูด้านข้าง โทนสว่างอ่านง่าย ฟอนต์ใหม่ การ์ดและตารางปรับใหม่ รองรับโหมดมืด'],
 ['imp','แถบ KPI ใหญ่ขึ้น อ่านตัวเลขได้ชัดขึ้น'],
 ['imp','ข้อมูล การคำนวณ Cap และขั้นตอนทำงานทั้งหมดเหมือนเดิมทุกอย่าง']]}
];
var $=function(q){return document.querySelector(q)},KEY='wmsNewsSeen',TG={new:['ok','ใหม่'],imp:['wn','ปรับปรุง'],fix:['bad','แก้ไข']};
var esc=function(v){return String(v==null?'':v).replace(/[&<>"']/g,function(c){return{'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]})};
function seen(){try{return localStorage.getItem(KEY)||''}catch(e){return''}}
function unseen(){var i=CHANGELOG.findIndex(function(e){return e.v===seen()});return i<0?CHANGELOG.length:i}
function fd(d){try{return new Date(d+'T00:00:00').toLocaleDateString('th-TH',{day:'numeric',month:'long',year:'numeric'})}catch(e){return d}}
var bt=document.createElement('button');bt.id='bNews';bt.className='btn';$('.hd').appendChild(bt);
function badge(){var n=unseen();bt.innerHTML='📢 มีอะไรใหม่'+(n?'<span class="dt">'+n+'</span>':'')}
function open(){var n=unseen();$('#nwl').innerHTML=CHANGELOG.map(function(e,i){return'<div class="r'+(i<n?' n':'')+'"><div class="t"><span class="chip ok" style="background:var(--ac2);color:var(--ac)">v'+esc(e.v)+'</span><b>'+esc(e.t)+'</b>'+(i<n?'<span class="chip bad">ใหม่</span>':'')+'<span class="sub">'+fd(e.d)+'</span></div><ul>'+e.items.map(function(x){var g=TG[x[0]]||TG.imp;return'<li><span class="chip '+g[0]+'">'+g[1]+'</span><span>'+esc(x[1])+'</span></li>'}).join('')+'</ul></div>'}).join('');$('#nw').classList.add('on');$('#nwl').scrollTop=0}
function close(){$('#nw').classList.remove('on');if(CHANGELOG[0]){try{localStorage.setItem(KEY,CHANGELOG[0].v)}catch(e){}}badge()}
bt.onclick=open;$('#nwx').onclick=close;$('#nwok').onclick=close;$('#nw').addEventListener('mousedown',function(e){if(e.target.id==='nw')close()});
document.addEventListener('keydown',function(e){if(e.key==='Escape'&&$('#nw').classList.contains('on')&&!$('#cp').classList.contains('on'))close()});
window.__news=open;badge();if(unseen())setTimeout(open,700)})();

// ==========================================

(function(){var m=document.querySelector('meta[name="app-version"]'),v=document.getElementById('verTx');if(m&&v)v.textContent=m.content})();

// ==========================================

(function(){
var T={stock:['สต็อก','พาเลททั้งหมดในคลัง · ค้นหา กรอง และตรวจสถานะ Cap'],opt:['จัดชุด Cap','จัด LPN ของแต่ละ Item เป็นชุด ไม่เกิน Master Cap'],mrg:['รวมเลท','เลือก LPN รวมเป็นพาเลทเดียว หรือตัดยอดออกจากสต็อก'],fix:['แก้เกิน Cap','พาเลทที่ยอดเกิน Cap · ย้ายส่วนเกินไปเติมพาเลทอื่น'],cap:['Master Cap','ตั้งค่า Cap ต่อ Item และลำดับที่ควรทำก่อน'],log:['ประวัติ','บันทึกทุกการเปลี่ยนแปลงของสต็อก'],sum:['สรุปประจำวัน','ผลงานรวมเลท ตัดยอด แก้เกิน Cap รายวัน']};
var tabs=document.getElementById('tabs'),h=document.getElementById('pgT'),s=document.getElementById('pgS');
function upd(){var on=tabs.querySelector('.tab.on');if(!on)return;var t=T[on.dataset.t]||[on.textContent,''];h.textContent=t[0];s.textContent=t[1];document.title=t[0]+' · PMS'}
new MutationObserver(upd).observe(tabs,{attributes:true,subtree:true,attributeFilter:['class']});upd();
})();

// ==========================================

(function(){
var $=function(i){return document.getElementById(i)},sec=$('v-stock');
/* 1) Export / ล้างข้อมูล: กดไม่ได้จนกว่าจะมีข้อมูลสต็อก */
function gate(){var e=sec.classList.contains('empty');['bExp','bClr'].forEach(function(id){var b=$(id);if(!b)return;b.disabled=e;b.title=e?'ใช้ได้เมื่อมีข้อมูลสต็อกแล้ว':''})}
new MutationObserver(gate).observe(sec,{attributes:true,attributeFilter:['class']});gate();
/* 2) ปุ่มนำเข้า: เลือกได้หลายไฟล์ในหน้าต่างเดียว แล้วแยก Master Cap / สต็อกให้เอง */
var inp=document.createElement('input');inp.type='file';inp.multiple=true;inp.accept='.xlsx,.xls,.csv';inp.className='hide';inp.id='fBoth';document.body.appendChild(inp);
var b=$('bImp');b.onclick=null;
b.title='เลือกไฟล์สต็อกและ Master Cap พร้อมกันได้ (กด Ctrl / Shift เพื่อเลือกหลายไฟล์) · หรือลากไฟล์มาวางที่หน้านี้';
b.addEventListener('click',function(){inp.value='';inp.click()});
var norm=function(v){return String(v==null?'':v).toLowerCase().replace(/[\s_.\-]/g,'')};
async function kind(f){try{var wb=XLSX.read(await f.arrayBuffer(),{type:'array'});
 for(var i=0;i<wb.SheetNames.length;i++){var a=XLSX.utils.sheet_to_json(wb.Sheets[wb.SheetNames[i]],{header:1,defval:'',blankrows:false});
  if(a.some(function(r){return r.some(function(c){return norm(c)==='lpn'})&&r.some(function(c){return ['item','itemcode','material','sku'].indexOf(norm(c))>=0})}))return 'stock'}
 return 'cap'}catch(e){return 'stock'}}
var wait=function(ms){return new Promise(function(r){setTimeout(r,ms)})};
async function idle(){await wait(900);while(document.querySelector('dialog[open]'))await wait(300);await wait(300)}
function feed(id,f){var t=$(id),dt=new DataTransfer();dt.items.add(f);t.files=dt.files;t.dispatchEvent(new Event('change',{bubbles:true}))}
inp.addEventListener('change',async function(){
 var fs=[].slice.call(inp.files);if(!fs.length)return;
 if(fs.length===1){feed(await kind(fs[0])==='cap'?'fCap':'fIn',fs[0]);return}
 var ks=await Promise.all(fs.map(kind)),caps=[],sts=[];
 fs.forEach(function(f,i){(ks[i]==='cap'?caps:sts).push(f)});
 try{toast('พบไฟล์ Master Cap '+caps.length+' · ไฟล์สต็อก '+sts.length+' — นำเข้า Master Cap ก่อน แล้วตามด้วยสต็อก')}catch(e){}
 for(var i=0;i<caps.length;i++){feed('fCap',caps[i]);await idle()}
 for(var j=0;j<sts.length;j++){feed('fIn',sts[j]);await idle()}
});
})();

// ==========================================

(function(){
var mq=matchMedia('(max-width:959px)'),hd=document.querySelector('.hd'),pgA=document.getElementById('pgA');
/* มือถือ: ย้าย "มีอะไรใหม่" / "ปรับแต่ง" ไปอยู่แถวปุ่มคำสั่ง · จอใหญ่: กลับไปท้ายเมนูข้าง */
function place(){['bNews','pnB'].forEach(function(id){var e=document.getElementById(id);if(!e)return;
 if(mq.matches){if(e.parentNode!==pgA)pgA.appendChild(e)}else if(e.parentNode!==hd)hd.appendChild(e)})}
place();mq.addEventListener&&mq.addEventListener('change',function(){place();run()});
/* แท็บ: เลื่อนให้แท็บที่เลือกอยู่กลางจอ + กลับขึ้นบนสุด */
document.getElementById('tabs').addEventListener('click',function(e){var t=e.target.closest('.tab');if(!t||!mq.matches)return;
 setTimeout(function(){t.scrollIntoView({inline:'center',block:'nearest',behavior:'smooth'});window.scrollTo({top:0})},30)});
/* ใส่ป้ายชื่อคอลัมน์ให้ทุกเซลล์ เพื่อแสดงเป็นการ์ดบนมือถือ */
var SEL='#v-stock table,#v-fix table,#v-log table,#v-cap table,#v-mrg .card.overflow-hidden table';
function label(t){
 var ths=[].slice.call(t.querySelectorAll('thead tr:last-child th'));if(!ths.length)return;
 var names=ths.map(function(h){return (h.textContent||'').replace(/[▲▼]/g,'').trim()});
 t.classList.add('mc');
 [].forEach.call(t.tBodies[0]?t.tBodies[0].rows:[],function(r){
  if(r.cells.length===1&&r.cells[0].colSpan>1)return;
  [].forEach.call(r.cells,function(c,i){if(c.dataset.label!==names[i])c.dataset.label=names[i]||''})})
}
var busy=false;
function run(){if(busy)return;busy=true;try{[].forEach.call(document.querySelectorAll(SEL),label)}finally{busy=false}}
new MutationObserver(function(){if(mq.matches)run()}).observe(document.querySelector('main'),{childList:true,subtree:true});
run();
/* ตัวเลือกเรียงลำดับ (หัวตารางซ่อนบนมือถือ) */
var sec=document.getElementById('v-stock');
if(sec){var s=document.createElement('div');s.id='mSort';
 s.innerHTML='<select class="inp" aria-label="เรียงตาม"><option value="item">เรียงตาม: ITEM</option><option value="lot">LOT</option><option value="loc">LOCATION</option><option value="lpn">LPN</option><option value="qty">CASE ON HAND</option><option value="alloc">ALLOCATED</option><option value="st">สถานะ</option></select><button type="button" class="btn" aria-label="สลับ น้อย-มาก">⇅</button>';
 var anchor=sec.querySelector('.ruleBar')||sec.querySelector('.p-3');anchor.parentNode.insertBefore(s,anchor.nextSibling);
 var sel=s.querySelector('select');
 function th(k){return document.querySelector('#hSort th[data-s="'+k+'"]')}
 function cur(){var a=[].slice.call(document.querySelectorAll('#hSort th')).filter(function(h){return /[▲▼]/.test(h.textContent)})[0];return a&&a.dataset.s}
 sel.onchange=function(){if(cur()!==sel.value){var h=th(sel.value);h&&h.click()}};
 s.querySelector('button').onclick=function(){var h=th(cur()||sel.value);h&&h.click()};
 new MutationObserver(function(){var c=cur();if(c&&sel.value!==c)sel.value=c}).observe(document.getElementById('hSort'),{childList:true});
 var c0=cur();if(c0)sel.value=c0;
}
})();
const r2 = x => Math.round(x * 100) / 100;
const fmt = x => r2(x).toLocaleString('th-TH', { maximumFractionDigits: 2 });
const N = s => String(s == null ? '' : s).toLowerCase().replace(/[\s_.\-]/g, '');
let _u = 0; const uid = () => 'r' + Date.now().toString(36) + (_u++);
const DEF = { CS1: 72, CS2: 64, CS3: 72 };
function toast(m) { const t = $('#toast'); t.textContent = m; t.classList.add('on'); clearTimeout(t._t); t._t = setTimeout(() => t.classList.remove('on'), 2600); }
function modal(title, body, btns) {                                         // Modal กลาง (ใช้ Confirm ทุกจุด)
  const d = document.createElement('dialog');
  d.innerHTML = '<div class="p-4"><h3 class="font-semibold mb-2">' + esc(title) + '</h3><div class="mb-4">' + body + '</div><div class="flex gap-2 justify-end flex-wrap"></div></div>';
  btns.forEach(([l, c, fn]) => { const b = document.createElement('button'); b.className = 'btn ' + (c || ''); b.textContent = l; b.onclick = () => { d.close(); d.remove(); fn && fn(); }; d.lastChild.lastChild.appendChild(b); });
  d.addEventListener('cancel', () => d.remove()); document.body.appendChild(d); d.showModal();
}

/* ===================== สถานะ + บันทึกถาวร (IndexedDB) ===================== */
let topWh = '', sDay = '', rows = [], master = {}, logs = [], merges = [], cuts = [], fixes = [], tab = 'stock', limit = 200, sortK = 'lpn', sortD = 1, pm = {}, pa = {};
const flt = { spl: '', q: '', item: '', desc: '', lot: '', loc: '', lpn: '', wh: '', locz: '', locx: '', lpnt: '', lpnx: '', alloc: '', st: '', fs: '', ls: '' };
const idb = () => new Promise((ok, no) => { const r = indexedDB.open('wms_single', 1); r.onupgradeneeded = () => r.result.createObjectStore('kv'); r.onsuccess = () => ok(r.result); r.onerror = () => no(r.error); });
let svT; const save = () => { clearTimeout(svT); svT = setTimeout(async () => { try { const d = await idb(); d.transaction('kv', 'readwrite').objectStore('kv').put({ rows, master, logs, merges, cuts, fixes }, 'wms'); } catch (e) {} }, 400); };
async function load() {
  try { const d = await idb(); const s = await new Promise(ok => { const q = d.transaction('kv').objectStore('kv').get('wms'); q.onsuccess = () => ok(q.result); q.onerror = () => ok(null); });
    if (s) { rows = s.rows || []; master = s.master || {}; logs = s.logs || []; merges = s.merges || []; cuts = s.cuts || []; fixes = s.fixes || []; } } catch (e) {}
}
function log(type, r, ref) { logs.unshift({ at: new Date().toLocaleString('th-TH'), type, item: r.item, lpn: r.lpn, lot: r.lot, qty: r.qty, wh: r.wh, ref: ref || '' }); logs = logs.slice(0, 2000); }

/* ===================== Master Cap (ลำดับความสำคัญ) ===================== */
// 1) Master Cap บริษัทราย Item  2) Cap จากคอลัมน์ Pack  3) ค่าเริ่มต้นตามคลัง
const capOf = (it, wh) => { const m = master[it]; if (m && m.man && m.man[wh] > 0) return m.man[wh]; if (m && m.cap > 0 && m.capSrc === 'manual') return m.cap; const c = m && m.caps && m.caps[wh]; return c > 0 ? c : m && m.cap > 0 ? m.cap : m && m.pack > 0 ? m.pack : (DEF[wh] || 72); };   // แก้เอง > Cap แยกคลัง (Master Cap update) > Master > Pack > ค่าเริ่มต้น
const srcOf = it => { const m = master[it]; return m && m.cap > 0 ? (m.capSrc === 'manual' ? 'Master (แก้เอง)' : m.capSrc === 'stock' ? 'ไฟล์สต็อก' : m.caps ? 'Master update' : 'Master') : m && m.pack > 0 ? 'Pack' : 'ค่าเริ่มต้น'; };
const nameOf = (it, fb) => (master[it] && master[it].name) || fb || '';
const packCap = p => { const v = parseFloat(String(p || '').split('_').pop()); return v > 0 ? v : 0; };   // CS3_C06_12_72 -> 72

/* ===================== นำเข้า Excel / CSV ===================== */
const AL = { item: ['item', 'itemcode', 'material', 'sku'], desc: ['description', 'desc'], loc: ['location', 'loc'], lpn: ['lpn'],
  qty: ['caseonhand', 'onhand', 'qty'], lot: ['loterp', 'lot', 'lotnumber', 'lotno'], lot2: ['lotdld', 'lotdid', 'lotid'],
  wh: ['wh', 'warehouse'], alloc: ['allocated', 'allocatedqty', 'caseallocated', 'allocatedcase', 'allocqty', 'alloc'], cap: ['mastercap', 'cap'], pack: ['pack'], st: ['status'], ls: ['lotstatus'] };
function parse(aoa) {
  const h = aoa.findIndex(r => r.some(c => N(c) === 'lpn') && r.some(c => AL.item.includes(N(c))));   // หาแถวหัวตารางเอง
  if (h < 0) throw new Error('ไม่พบหัวตาราง (ต้องมีคอลัมน์ Item และ LPN)');
  const hn = aoa[h].map(N), col = {};
  for (const k in AL) for (const a of AL[k]) { const x = hn.indexOf(a); if (x >= 0) { col[k] = x; break; } }   // เรียงตามลำดับความสำคัญของชื่อคอลัมน์
  const g = (r, k) => col[k] === undefined ? '' : String(r[col[k]] == null ? '' : r[col[k]]).trim();
  const out = [], names = {};
  aoa.forEach((r, i) => {
    const t = String(r[0]).trim().match(/^(\d{5,})\s+(.+)$/);            // แถวหัวข้อ "รหัส ชื่อสินค้าเต็ม"
    if (t) { names[t[1]] = t[2]; return; }
    if (i <= h) return;
    const item = g(r, 'item'), lpn = g(r, 'lpn'); if (!item || !lpn) return;   // ข้ามแถวว่าง / แถวผลรวม
    const q = parseFloat(g(r, 'qty').replace(/,/g, ''));
    out.push({ id: uid(), item, desc: g(r, 'desc'), lot: g(r, 'lot') || '-', lot2: g(r, 'lot2'), loc: g(r, 'loc'), lpn,
      qty: r2(isNaN(q) ? 0 : q), wh: (g(r, 'wh') || 'CS2').toUpperCase(), st: col.st === undefined ? '' : (g(r, 'st').toUpperCase() || 'N/A'), ls: col.ls === undefined ? '' : (g(r, 'ls').toUpperCase() || 'N/A'),
      alloc: Math.max(0, r2(parseFloat(g(r, 'alloc').replace(/,/g, '')) || 0)), pack: packCap(g(r, 'pack')), cap: parseFloat(g(r, 'cap')) || 0 });
  });
  return { out, names, hasAlloc: col.alloc !== undefined, hasSt: col.st !== undefined || col.ls !== undefined };
}
async function readFile(f) {
  const wb = XLSX.read(await f.arrayBuffer(), { type: 'array' });
  let best = null;
  wb.SheetNames.forEach(n => { try { const p = parse(XLSX.utils.sheet_to_json(wb.Sheets[n], { header: 1, defval: '', blankrows: false })); if (!best || p.out.length > best.out.length) best = p; } catch (e) {} });
  if (!best || !best.out.length) throw new Error('ไม่พบข้อมูลสต็อกในไฟล์ (ต้องมีหัวคอลัมน์ Item และ LPN)');
  return best;
}
function applyImport(p, replace) {
  if (replace) rows = [];
  rows = rows.concat(p.out);
  p.out.forEach(r => { const m = master[r.item] || (master[r.item] = {}); if (r.pack) m.pack = r.pack; if (r.cap > 0 && m.capSrc !== 'base' && m.capSrc !== 'manual') { m.cap = r.cap; m.capSrc = 'stock'; } if (r.desc && !m.name) m.name = r.desc; });
  for (const k in p.names) (master[k] || (master[k] = {})).name = p.names[k];
  log('นำเข้า', { item: '', lpn: '', lot: '', qty: r2(p.out.reduce((a, r) => a + r.qty, 0)), wh: '' }, p.out.length + ' แถว');
  refresh(); toast('นำเข้า ' + p.out.length.toLocaleString() + ' แถว' + (p.hasAlloc ? '' : ' · ไฟล์ไม่มีคอลัมน์ Allocated (ถือเป็น 0)') + (p.hasSt ? '' : ' · ไฟล์ไม่มีคอลัมน์ Status (ไม่ใช้เป็นเงื่อนไข)'));
}

/* ===================== ตารางสต็อก ===================== */
const COLS = [['item', 'ITEM / ชื่อสินค้า'], ['lot', 'LOT'], ['loc', 'LOCATION / WH'], ['lpn', 'LPN'], ['qty', 'CASE ON HAND'], ['alloc', 'ALLOCATED'], ['pt', 'รวม LPN / CAP'], ['st', 'สถานะ'], ['', '']];
/* Allocated: พาเลทที่มี Allocated > 0 ห้ามนำไปรวมเลท / ตัดยอด (ต้องเป็น 0 เท่านั้น) */
const aOf = r => r.alloc > 0 ? r.alloc : 0;
const palFree = (item, lpn) => !(pa[item + '|' + lpn] > 0);
/* Status จากไฟล์: รวมเลท / ตัดยอด / จัดชุด ได้เฉพาะพาเลทที่ "ทุกแถว" มี Status = OK (ไฟล์ไม่มีคอลัมน์ Status = ไม่บังคับ) */
let lsAllow = (() => { try { const v = JSON.parse(localStorage.getItem('wms_ls_allow')); if (Array.isArray(v)) return v; } catch (e) {} return ['ACTIVE', 'GO1', 'GO2']; })();   // Lot Status ที่อนุญาต (ตั้งค่าเองได้)
const badList = r => { const a = [], s = String(r.st == null ? '' : r.st).trim().toUpperCase(), l = String(r.ls == null ? '' : r.ls).trim().toUpperCase();
  if (s && s !== 'OK') a.push('Status ' + s); if (l && !lsAllow.includes(l)) a.push('Lot ' + l); return a; };   // '' = ไฟล์ไม่มีคอลัมน์ → ไม่บังคับ
const stFile = r => badList(r).join(' · ');
const fOk = r => !badList(r).length;
const palFok = p => !(p.bad && p.bad.size);
const fsPass = r => !flt.fs || (flt.fs === 'ok' ? fOk(r) : !fOk(r));
const fsChip = r => { const s = String(r.st || '').toUpperCase(); return !s ? '<span class="sub">—</span>' : '<span class="chip ' + (s === 'OK' ? 'ok' : 'bad') + '">' + esc(s) + '</span>'; };
const lsChip = r => { const l = String(r.ls || '').toUpperCase(); return !l ? '<span class="sub">—</span>' : '<span class="chip ' + (lsAllow.includes(l) ? 'ok' : 'bad') + '">' + esc(l) + '</span>'; };
const palFs = p => palFok(p) ? '<span class="chip ok">OK</span>' : [...p.bad].map(s => '<span class="chip bad">' + esc(s) + '</span>').join(' ');
function stOk(r) { const z = flt.st; if (!z) return true; const x = (PMAP[r.item + '|' + r.lpn] || {}).st; return z === 'alloc' ? (x === 'partial' || x === 'full') : x === z; }
function allocOk(r, f = flt) { const z = f.alloc, free = palFree(r.item, r.lpn); return z === 'free' ? free : z === 'held' ? !free : true; }
/* ตัวกรองแบบ "ไม่เอา" ของ Location และ LPN (ใช้ร่วมกับตาราง, Export และจัดชุด) */
const terms = s => String(s).split(/[,\s]+/).map(x => x.trim().toUpperCase()).filter(Boolean);
/* ===== แถบตัวกรองในแท็บจัดชุด (o) และรวมเลท (m): คลัง / โซน / ไม่เอา Location / ประเภท LPN ===== */
const FS = { o: { wh: '', locz: '', locx: '', lpnt: '', lpnx: '' }, m: { wh: '', locz: '', locx: '', lpnt: '', lpnx: '' } };
const passF = (r, f) => (!f.wh || r.wh === f.wh) && locOk(r, f) && lpnOk(r, f);
function barHtml(k) {
  const sel = (f, l, o) => '<div class="flex flex-col"><span class="sub">' + l + '</span><select class="inp" data-fk="' + k + '" data-ff="' + f + '">' + o.map(x => '<option value="' + x[0] + '">' + x[1] + '</option>').join('') + '</select></div>';
  const txt = (f, l, p) => '<div class="flex flex-col"><span class="sub">' + l + '</span><input class="inp" style="width:170px" data-fk="' + k + '" data-ff="' + f + '" placeholder="' + p + '"></div>';
  return sel('wh', 'คลัง (WH)', [['', 'ทุกคลัง']]) +
    sel('locz', 'โซน Location', [['', 'ทุก Location'], ['nopk', 'ไม่เอา PICKTO'], ['nosg', 'ไม่เอา STAGE'], ['nopksg', 'ไม่เอา PICKTO + STAGE'], ['rack', 'เฉพาะ Rack ปกติ'], ['pk', 'เฉพาะ PICKTO'], ['sg', 'เฉพาะ STAGE']]) +
    txt('locx', 'ไม่เอา Location', 'เช่น 02A, CS3') +
    sel('lpnt', 'ประเภท LPN', [['', 'ทุกประเภท'], ['nonum', 'ไม่เอา LPN ตัวเลขล้วน'], ['num', 'เฉพาะ LPN ตัวเลขล้วน']]) +
    txt('lpnx', 'ไม่เอา LPN ขึ้นต้นด้วย', 'เช่น 00001784') +
    '<button class="btn" data-fk="' + k + '" data-fr="1">ล้างตัวกรอง</button>';
}
function locOk(r, f = flt) {
  const u = String(r.loc || '').toUpperCase(), pk = u.includes('PICKTO'), sg = u.includes('STAGE'), z = f.locz;
  if ((z === 'nopk' && pk) || (z === 'nosg' && sg) || (z === 'nopksg' && (pk || sg)) || (z === 'pk' && !pk) || (z === 'sg' && !sg) || (z === 'rack' && (pk || sg))) return false;
  const x = terms(f.locx); return !x.length || !x.some(t => u.includes(t));       // ไม่เอา Location ที่มีคำเหล่านี้
}
function lpnOk(r, f = flt) {
  const u = String(r.lpn || '').toUpperCase(), isNum = /^\d+$/.test(u), z = f.lpnt;   // LPN ตัวเลขล้วน เช่น 0000178433
  if ((z === 'nonum' && isNum) || (z === 'num' && !isNum)) return false;
  const x = terms(f.lpnx); return !x.length || !x.some(t => u.startsWith(t));          // ไม่เอา LPN ที่ขึ้นต้นด้วยคำเหล่านี้
}
const splOk = r => !flt.spl || (((PMAP[r.item + '|' + r.lpn] || {}).locs || { size: 1 }).size > 1) === (flt.spl === 'split');   // พาเลทที่มี LOT กระจายหลาย Location
function viewRows() {
  const q = flt.q.toLowerCase(), has = (v, f) => !f || String(v || '').toLowerCase().includes(f.toLowerCase());
  const out = rows.filter(r => (!q || [r.item, r.desc, r.lot, r.lot2, r.loc, r.lpn].some(v => String(v || '').toLowerCase().includes(q))) &&
    has(r.item, flt.item) && has(nameOf(r.item, r.desc), flt.desc) && has(r.lot + ' ' + r.lot2, flt.lot) && has(r.loc, flt.loc) && has(r.lpn, flt.lpn) && (!flt.wh || r.wh === flt.wh) && locOk(r) && lpnOk(r) && allocOk(r) && stOk(r) && fsPass(r) && splOk(r) && has(r.ls, flt.ls));
  return out.sort((a, b) => (sortK === 'qty' || sortK === 'alloc' ? (sortK === 'alloc' ? aOf(a) - aOf(b) : a.qty - b.qty) : CO.compare(String(a[sortK] || ''), String(b[sortK] || ''))) * sortD || CO.compare(a.lpn, b.lpn));
}
/* ===================== Status OK + ลำดับ Item ที่ควรทำก่อน ===================== */
let PAL = [], PMAP = {}, GRP = {}, _prio = null;
window.__WMS = { pal: () => PAL, rows: () => rows, master: () => master };
const ST = { ok: ['ok', 'OK'], merge: ['wn', 'รอรวม'], over: ['bad', 'เกิน Cap'], partial: ['bad', 'จองบางล็อต'], full: ['bad', 'จองทั้งพาเลท'], hold: ['wn', 'Status ไม่ผ่าน'] };
function calcStatus() {                                           // สถานะรายพาเลท: OK = เต็ม Cap หรือรวมต่อไม่ได้แล้ว
  const P = {}; _prio = null;
  rows.forEach(r => { const k = r.item + '|' + r.lpn, o = P[k] || (P[k] = { item: r.item, wh: r.wh, lpn: r.lpn, loc: r.loc || '', qty: 0, alloc: 0, bad: new Set(), n: 0, locs: new Set() }); o.n++; if (r.loc) o.locs.add(r.loc); if (!fOk(r)) o.bad.add(stFile(r)); o.qty = r2(o.qty + r.qty); o.alloc = r2(o.alloc + aOf(r)); });
  PAL = Object.values(P); PMAP = P; GRP = {};
  PAL.forEach(p => { const g = p.item + '|' + p.wh; (GRP[g] || (GRP[g] = { item: p.item, wh: p.wh, cap: capOf(p.item, p.wh), pals: [] })).pals.push(p); p.cap = GRP[g].cap; });
  Object.values(GRP).forEach(g => {
    const el = g.pals.filter(p => palFok(p) && p.alloc <= 0 && p.qty > 0 && p.qty <= g.cap + 1e-9).map(p => p.qty).sort((a, b) => a - b), m1 = el[0], m2 = el[1];
    g.pals.forEach(p => {
      if (!palFok(p)) p.st = 'hold';
      else if (p.alloc > 0) p.st = p.qty - p.alloc > 1e-9 ? 'partial' : 'full';
      else if (p.qty > g.cap + 1e-9) p.st = 'over';
      else if (Math.abs(p.qty - g.cap) < 1e-9) p.st = 'ok';
      else { const o = p.qty === m1 ? m2 : m1; p.st = o !== undefined && o <= r2(g.cap - p.qty) + 1e-9 ? 'merge' : 'ok'; }
    });
    g.ok = g.pals.every(p => p.st === 'ok' || p.st === 'hold');
  });
}
function stHtml(item, lpn) {
  const p = PMAP[item + '|' + lpn]; if (!p) return '';
  const c = ST[p.st];
  let h = '<span class="chip ' + c[0] + '">' + c[1] + (p.st === 'ok' && p.qty < p.cap - 1e-9 ? ' · รวมต่อไม่ได้' : '') + '</span>';
  if (p.st === 'partial') h += '<div class="sub" style="color:var(--bad)">ต้องเคลียร์ทั้งพาเลท · ไม่ถูกจองอีก ' + fmt(p.qty - p.alloc) + '</div>';
  else if (p.st === 'full') h += '<div class="sub" style="color:var(--bad)">รอหยิบจนหมด</div>';
  else if (p.st === 'hold') h += '<div class="sub" style="color:var(--wn)" title="Status/Lot Status ไม่ผ่านเงื่อนไข — ไม่นำไปรวม/ตัดยอด">🔒 ล็อก</div>';
  else if (p.st === 'over') h += '<div class="sub" style="color:var(--bad)">เกิน ' + fmt(p.qty - p.cap) + ' · แก้ที่แท็บ “แก้เกิน Cap”</div>';
  if (p.locs && p.locs.size > 1) h += '<div class="sub" style="color:var(--wn)" title="LOT ของพาเลทนี้อยู่หลายตำแหน่ง">📍 กระจาย ' + p.locs.size + ' Location: ' + esc([...p.locs].join(', ')) + '</div>';
  return h;
}
function getPrio() {                                              // ลำดับทำก่อน: ที่ตั้งเอง > พาเลทที่ว่างได้มากสุด > ติดปัญหามากสุด · OK อยู่ท้าย
  if (_prio) return _prio;
  const list = Object.values(GRP).map(g => {
    const el = g.pals.filter(p => palFok(p) && p.alloc <= 0 && p.qty > 0 && p.qty <= g.cap + 1e-9), sets = el.length ? pack(el, g.cap, 'bal').length : 0;
    return { key: g.item + '|' + g.wh, item: g.item, wh: g.wh, name: nameOf(g.item), cap: g.cap, pals: g.pals.length, freed: Math.max(0, el.length - sets),
      over: g.pals.filter(p => p.st === 'over').length, held: g.pals.filter(p => p.st === 'partial' || p.st === 'full').length, ok: g.ok, manual: (master[g.item] || {}).prio || 0 };
  });
  list.sort((a, b) => (a.ok - b.ok) || ((a.manual || 1e9) - (b.manual || 1e9)) || (b.freed - a.freed) || ((b.over + b.held) - (a.over + a.held)) || CO.compare(a.item, b.item) || CO.compare(a.wh, b.wh));
  let n = 0; const rank = {}, byItem = {};
  list.forEach(x => { if (!x.ok) { x.rank = ++n; rank[x.key] = n; if (!byItem[x.item]) byItem[x.item] = n; } else x.rank = 0; });
  return (_prio = { list, rank, byItem, todo: list.filter(x => !x.ok) });
}
function renderPrio() {
  const pr = getPrio(), pq = (($('#mpq') || {}).value || '').trim().toLowerCase(), top = pq ? pr.list.filter(x => (x.item + ' ' + x.name + ' ' + x.wh).toLowerCase().includes(pq)).slice(0, 50) : pr.todo.slice(0, 10);
  $('#mPrioSub').textContent = '— รอดำเนินการ ' + pr.todo.length + ' Item · OK แล้ว ' + (pr.list.length - pr.todo.length) + ' Item';
  $('#mPrio').innerHTML = top.length ? '<table><thead><tr><th>#</th><th>Item</th><th>WH</th><th class="r">ว่างได้ (พาเลท)</th><th class="r">เกิน Cap</th><th class="r">ติด Allocated</th><th>ลำดับ</th><th></th></tr></thead><tbody>' +
    top.map(x => '<tr><td class="mono"><b>' + (x.rank || '—') + '</b></td><td><span class="mono">' + esc(x.item) + '</span> ' + esc(x.name) + '</td><td>' + esc(x.wh) + '</td><td class="r mono">' + (x.freed || '—') + '</td><td class="r mono">' + (x.over || '—') + '</td><td class="r mono">' + (x.held || '—') + '</td><td>' +
      (x.ok ? '<span class="chip ok">OK แล้ว</span> ' : '') + (x.manual ? '<span class="chip wn">ตั้งเอง ' + x.manual + '</span>' : '<span class="sub">อัตโนมัติ</span>') + '</td><td><button class="btn s p" data-go="' + esc(x.key) + '">ทำ</button></td></tr>').join('') + '</tbody></table>'
    : '<div class="sub">' + (pq ? 'ไม่พบ Item ที่ค้นหา' : 'ทุก Item เป็น OK แล้ว') + '</div>';
  renderTop();
}
function renderTop() {                                              // Top 10 Item ที่มีพาเลท (Allocated = 0) มากสุด ในแต่ละ CS
  const by = {};
  Object.values(GRP).forEach(g => {
    const el = g.pals.filter(p => mOk(p) && p.qty > 0); if (!el.length) return;
    (by[g.wh] || (by[g.wh] = [])).push({ key: g.item + '|' + g.wh, item: g.item, name: nameOf(g.item), cap: g.cap, n: el.length, all: g.pals.length, ctn: r2(el.reduce((a, p) => a + p.qty, 0)), ok: g.ok });
  });
  const whs = Object.keys(by).sort(CO.compare); if (!whs.includes(topWh)) topWh = whs[0] || '';
  $('#mTopTabs').innerHTML = whs.map(w => '<button class="btn s' + (w === topWh ? ' p' : '') + '" data-tw="' + esc(w) + '">' + esc(w) + ' (' + by[w].length + ' Item)</button>').join('');
  const fr = {}; getPrio().list.forEach(x => { fr[x.key] = x.freed; });
  const list = (by[topWh] || []).sort((a, b) => b.n - a.n || b.ctn - a.ctn || CO.compare(a.item, b.item)).slice(0, 10);
  $('#mTopSub').textContent = topWh ? '— ' + topWh + ' · Top ' + list.length : '';
  $('#mTop').innerHTML = list.length ? '<table><thead><tr><th>#</th><th>Item</th><th class="r">พาเลท (Alloc = 0)</th><th class="r">พาเลททั้งหมด</th><th class="r">CTN รวม</th><th class="r">Cap</th><th class="r">ว่างได้ (พาเลท)</th><th>สถานะ</th><th></th></tr></thead><tbody>' +
    list.map((x, i) => '<tr><td class="mono"><b>' + (i + 1) + '</b></td><td><span class="mono">' + esc(x.item) + '</span> ' + esc(x.name) + '</td><td class="r mono"><b>' + x.n + '</b></td><td class="r mono">' + x.all + '</td><td class="r mono">' + fmt(x.ctn) + '</td><td class="r mono">' + fmt(x.cap) + '</td><td class="r mono">' + (fr[x.key] || '—') + '</td><td>' +
      (x.ok ? '<span class="chip ok">OK</span>' : '<span class="chip wn">รอรวม</span>') + '</td><td><button class="btn s p" data-go="' + esc(x.key) + '">ทำ</button></td></tr>').join('') + '</tbody></table>'
    : '<div class="sub">ไม่มีพาเลทที่ Allocated = 0</div>';
}
function refresh() {
  pm = {}; pa = {}; rows.forEach(r => { const k = r.item + '|' + r.lpn; pm[k] = r2((pm[k] || 0) + r.qty); pa[k] = r2((pa[k] || 0) + aOf(r)); });   // ยอดรวมรายพาเลท (Item + LPN)
  calcStatus();
  const whs = [...new Set(rows.map(r => r.wh))].sort(CO.compare), opt = '<option value="">ทุกคลัง</option>' + whs.map(w => '<option>' + esc(w) + '</option>').join('');
  ['#fWh', '#cWh'].forEach(s => { const e = $(s), v = e.value; e.innerHTML = opt; e.value = whs.includes(v) ? v : ''; });
  $$('[data-ff="wh"]').forEach(e => { const v = e.value; e.innerHTML = opt; e.value = whs.includes(v) ? v : ''; FS[e.dataset.fk].wh = e.value; });
  $('#kpi').innerHTML = [['SKU', new Set(rows.map(r => r.item)).size], ['พาเลท (LPN)', Object.keys(pm).length], ['แถวสต็อก', rows.length], ['Case On Hand รวม', fmt(rows.reduce((a, r) => a + r.qty, 0))],
    ['พาเลท OK', PAL.filter(p => p.st === 'ok').length.toLocaleString() + ' / ' + PAL.length.toLocaleString()], ['ต้องจัดการ', PAL.filter(p => p.st !== 'ok' && p.st !== 'hold').length.toLocaleString() + ' พาเลท'], ['Status ไม่ผ่าน (ข้าม)', PAL.filter(p => p.st === 'hold').length.toLocaleString() + ' พาเลท']]
    .map(([l, v], i) => { const n = parseInt(String(v).replace(/,/g, '')) || 0, cls = i === 4 && PAL.length && n === PAL.length ? ' kpi-ok' : i === 5 && n > 0 ? ' kpi-bad' : i === 6 && n > 0 ? ' kpi-wn' : '', t = typeof v === 'number' ? v.toLocaleString() : String(v).replace(/ พาเลท$/, '<span class="u">พาเลท</span>');
      return '<div class="card p-3' + cls + '"><div class="sub">' + l + '</div><div class="text-xl font-semibold mono">' + t + '</div></div>'; }).join('');
  const ov = PAL.filter(p => p.qty > p.cap + 1e-9).length; $('[data-t="fix"]').textContent = 'แก้เกิน Cap' + (ov ? ' (' + ov + ')' : '');
  render(); save();
}
function render() {
  renderRule();
  document.documentElement.style.setProperty('--hh', (matchMedia('(min-width:960px)').matches ? 0 : (document.querySelector('.hd') || {}).offsetHeight || 0) + 'px');
  document.body.classList.toggle('on-stock', tab === 'stock');
  if (tab === 'stock') {
    $('#hSort').innerHTML = COLS.map(([k, l]) => '<th class="' + (k === 'qty' || k === 'alloc' ? 'r ' : '') + (k && k !== 'pt' ? 'so' : '') + '" data-s="' + k + '">' + l + (sortK === k ? (sortD > 0 ? ' ▲' : ' ▼') : '') + '</th>').join('');
    const v = viewRows(), shown = pageSlice(v, '#q', 200, JSON.stringify([flt, sortK, sortD]));
    const vis = new Set(v.map(x => x.id)), vk = new Set(v.map(x => x.item + '|' + x.lpn)), hm = {};      // แถวของพาเลทเดียวกันที่ถูกตัวกรองซ่อน (เช่น LOT ค้าง STAGE)
    rows.forEach(r => { const k = r.item + '|' + r.lpn; if (vk.has(k) && !vis.has(r.id)) { const o = hm[k] || (hm[k] = { n: 0, q: 0, l: new Set() }); o.n++; o.q = r2(o.q + r.qty); o.l.add(r.loc || '—'); } });
    $('#cnt').textContent = v.length.toLocaleString() + ' แถว';
    { const ks = new Set(v.map(x => x.item + '|' + x.lpn)); let lk = 0, ov = 0; PAL.forEach(q => { if (ks.has(q.item + '|' + q.lpn)) { if (q.st === 'hold') lk++; else if (q.st === 'over') ov++; } });
      $('#sbInfo').innerHTML = 'แสดง <b>' + shown.length.toLocaleString() + '</b> จาก <b>' + v.length.toLocaleString() + '</b> แถว · <b>' + ks.size.toLocaleString() + '</b> พาเลท';
      $('#sbChips').innerHTML = (lk ? '<span class="chip wn" title="Status/Lot Status ไม่ผ่านเงื่อนไข">🔒 ล็อก ' + lk.toLocaleString() + '</span>' : '') + (ov ? '<span class="chip bad">เกิน Cap ' + ov.toLocaleString() + '</span>' : '') + (Object.keys(hm).length ? '<span class="chip bad" title="พาเลทที่มีแถว/LOT อื่นถูกตัวกรองซ่อนอยู่ — ยอด LPN / CAP คิดจากทั้งพาเลท">⚠ มี LOT ถูกซ่อน ' + Object.keys(hm).length.toLocaleString() + ' พาเลท</span>' : ''); }
    $('#tb').innerHTML = shown.length ? (() => { let pg = ''; const lp = new Set(PAL.filter(q => q.st === 'hold').map(q => q.item + '|' + q.lpn)); return shown.map(r => {
      const cap = capOf(r.item, r.wh), gk = r.item + '|' + r.lpn, t = pm[gk] || 0, first = gk !== pg, cl = t > cap + 1e-9 ? 'bad' : Math.abs(t - cap) < 1e-9 ? 'ok' : 'wn'; pg = gk;
      return '<tr class="' + (fOk(r) && !lp.has(gk) ? '' : 'lk ') + (first ? 'g1' : '') + '"><td><div class="mono"><b>' + esc(r.item) + '</b></div><div class="sub clip" title="' + esc(nameOf(r.item, r.desc)) + '">' + esc(nameOf(r.item, r.desc)) + '</div></td>' +
        '<td class="mono">' + esc(r.lot) + (r.lot2 ? '<div class="sub">' + esc(r.lot2) + '</div>' : '') + '</td>' +
        '<td>' + esc(r.loc || '—') + '<div class="sub">' + esc(r.wh) + '</div></td>' +
        '<td class="mono"><b>' + esc(r.lpn) + '</b>' + (r.from ? '<div class="sub">รวมจาก ' + esc(r.from) + '</div>' : '') + '</td><td class="r mono"><b>' + fmt(r.qty) + '</b></td>' +
        '<td class="r mono">' + (aOf(r) > 0 ? '<span class="chip bad">' + fmt(aOf(r)) + '</span>' : palFree(r.item, r.lpn) ? '<span class="sub">0</span>' : '<span class="sub">0</span><div class="sub" style="color:var(--bad)">พาเลทนี้มี Alloc ' + fmt(pa[gk]) + '</div>') + '</td>' +
        '<td>' + (first ? '<span class="chip ' + cl + '">' + fmt(t) + ' / ' + fmt(cap) + '</span>' + fillBar(t, cap) + (hm[gk] ? '<div class="mt-1"><span class="chip bad" title="ยอดด้านบนคือทั้งพาเลท">⚠ มีอีก ' + hm[gk].n + ' แถว · ' + fmt(hm[gk].q) + ' CS @ ' + esc([...hm[gk].l].join(', ')) + '</span></div>' : '') : '<span class="sub">″ พาเลทเดียวกัน</span>') + '</td>' +
        '<td>' + (first ? stHtml(r.item, r.lpn) : '') + '<div class="chips">' + fsChip(r) + lsChip(r) + '</div></td>' +
        '<td class="act"><button class="btn s" data-o="' + esc(r.item) + '">จัดชุด</button><button class="btn s" data-g="' + esc(r.item) + '|' + esc(r.wh) + '">รวมเลท</button><button class="btn s d" data-d="' + r.id + '">ลบ</button></td></tr>';
    }).join(''); })() : '<tr><td colspan="9" class="sub" style="text-align:center;padding:40px">' + (rows.length ? 'ไม่พบรายการตามตัวกรอง' : 'ยังไม่มีข้อมูล — กด “นำเข้า Excel / CSV”') + '</td></tr>';
    void 0;
  }
  if (tab === 'opt') renderOpt();
  if (tab === 'mrg') renderMrg();
  if (tab === 'fix') renderFix();
  if (tab === 'cap') renderCap();
  if (tab === 'log') renderLog();
  if (tab === 'sum') renderSum();
}

/* ===================== ลบแถวสต็อก (Confirm + Log) ===================== */
function delRow(id) {
  const r = rows.find(x => x.id === id); if (!r) return;
  modal('ยืนยันการลบรายการ', '<div>Item <b>' + esc(r.item) + '</b> · LPN <b>' + esc(r.lpn) + '</b><br>Lot ' + esc(r.lot) + ' · จำนวน <b>' + fmt(r.qty) + '</b> CS<br><span class="sub">การลบไม่สามารถย้อนกลับได้ (บันทึกไว้ในประวัติ)</span></div>',
    [['ยกเลิก'], ['ลบรายการ', 'd', () => { rows = rows.filter(x => x.id !== id); log('ลบ', r, 'ลบแถวสต็อก'); refresh(); toast('ลบรายการแล้ว'); }]]);
}

/* ===================== Batch Optimizer (Pallet Bucketing) ===================== */
/* ===== LOT ค้างตำแหน่งอื่น: พาเลท (LPN) เดียวอาจมีหลายแถว/หลาย Location · ตัวกรอง (เช่น ไม่เอา STAGE) ซ่อนบางแถว แต่ยอดจริงของพาเลทต้องนับทุกแถว ===== */
let hidMode = (() => { try { return localStorage.getItem('wms_hid_mode') === 'block' ? 'block' : 'warn'; } catch (e) { return 'warn'; } })();   // warn = เตือนแล้วให้ยืนยัน · block = ห้ามรวม/ตัด
const hidBlock = p => hidMode === 'block' && !!(p.hrows && p.hrows.length);
const hidLocs = p => [...new Set(p.hrows.map(r => r.loc || '—'))].join(', ');
const hidChip = p => p.hrows && p.hrows.length ? '<span class="chip bad" title="' + esc('มีอีก ' + p.hrows.length + ' แถว (' + fmt(p.hq) + ' CS) ที่ ' + hidLocs(p) + ' · ทั้งพาเลท ' + fmt(p.qty) + ' CS') + '">⚠ LOT ค้าง ' + esc(hidLocs(p)) + ' +' + fmt(p.hq) + '</span>' : '';
const hidHtml = pals => {                                                  // กล่องเตือนสำหรับใส่ในหน้าต่างยืนยัน / แท็บ
  const b = pals.filter(p => p.hrows && p.hrows.length); if (!b.length) return '';
  return '<div class="card p-2 mt-2" style="border-color:var(--bad)"><div style="color:var(--bad)"><b>⚠ ' + b.length + ' พาเลทมี LOT ค้างอยู่ตำแหน่งอื่นที่ตัวกรองซ่อนไว้</b></div><div class="sub">ยอดที่คิดคือยอดจริงทั้งพาเลท · ใบงานจะแสดงทุก LOT · ตรวจกับสต็อกจริงก่อนปล่อยสินค้า</div>' +
    b.slice(0, 8).map(p => '<div class="mono mt-1"><b>' + esc(p.lpn) + '</b> · เห็น ' + fmt(p.vq) + ' + ค้าง ' + fmt(p.hq) + ' (' + esc(hidLocs(p)) + ') = <b>' + fmt(p.qty) + '</b> CS</div>').join('') + (b.length > 8 ? '<div class="sub mt-1">…และอีก ' + (b.length - 8) + ' พาเลท</div>' : '') + '</div>';
};
function hidWarn(pals, go, title) {                                         // มี LOT ค้าง → ขึ้นหน้าต่างให้รับทราบก่อนทำต่อ · ไม่มี → ทำเลย
  if (!pals.some(p => p.hrows && p.hrows.length)) return go();
  modal('⚠ ' + (title || 'ตรวจสอบก่อนดำเนินการ'), '<div>' + hidHtml(pals) + '</div>', [['ยกเลิก'], ['รับทราบ · ดำเนินการต่อ', 'p', go]]);
}
function buildPals(item, wh, f) {                                           // รวมทุกแถวของ LPN เดียวกันเป็น 1 พาเลท (นับทุกตำแหน่ง) · แสดงเฉพาะพาเลทที่มีอย่างน้อย 1 แถวผ่านตัวกรอง
  const m = {};
  rows.forEach(r => {
    if (r.item !== item || r.wh !== wh) return;
    const o = m[r.lpn] || (m[r.lpn] = { lpn: r.lpn, qty: 0, vq: 0, hq: 0, alloc: 0, loc: new Set(), rows: [], hrows: [], vis: 0, wh: r.wh });
    o.qty = r2(o.qty + r.qty); o.alloc = r2(o.alloc + aOf(r)); if (!fOk(r)) (o.bad || (o.bad = new Set())).add(stFile(r)); if (r.loc) o.loc.add(r.loc); o.rows.push(r);
    if (passF(r, f)) { o.vis++; o.vq = r2(o.vq + r.qty); } else { o.hrows.push(r); o.hq = r2(o.hq + r.qty); }
  });
  return Object.values(m).filter(p => p.vis > 0 && p.qty > 0).map(p => (p.locs = p.loc, p));
}
function palletsOf(item, wh, f, all) { return buildPals(item, wh, f).filter(p => all || (p.alloc <= 0 && palFok(p) && !hidBlock(p))); }
function pack(ps, cap, mode) {                                               // ชุดละไม่เกิน Cap · ไม่แยก LPN
  const over = ps.filter(p => p.qty > cap).map(p => ({ ps: [p], t: p.qty, over: true }));
  const ok = ps.filter(p => p.qty <= cap).sort((a, b) => b.qty - a.qty);
  let bins = [];
  if (mode === 'bal') {                                                      // กระจายให้เท่า ๆ กัน ใช้จำนวนพาเลทน้อยสุด
    let n = ok.length ? Math.max(1, Math.ceil(ok.reduce((a, p) => a + p.qty, 0) / cap - 1e-9)) : 0;
    for (;; n++) {
      bins = Array.from({ length: n }, () => ({ ps: [], t: 0 })); let f = true;
      for (const p of ok) { bins.sort((a, b) => a.t - b.t); const b = bins.find(x => x.t + p.qty <= cap + 1e-9); if (!b) { f = false; break; } b.ps.push(p); b.t = r2(b.t + p.qty); }
      if (f) break;
    }
  } else {                                                                   // Best-Fit: เติมชุดให้เต็ม Cap ก่อน เหลือเศษท้ายสุด
    for (const p of ok) { let b = null; for (const x of bins) if (x.t + p.qty <= cap + 1e-9 && (!b || x.t > b.t)) b = x; if (!b) { b = { ps: [], t: 0 }; bins.push(b); } b.ps.push(p); b.t = r2(b.t + p.qty); }
  }
  return over.concat(bins.filter(b => b.ps.length)).map(b => (b.ps.sort((a, c) => CO.compare(a.lpn, c.lpn)), b));
}
function renderOpt() {
  const q = $('#oq').value.toLowerCase(), agg = {};
  rows.forEach(r => { if (!passF(r, FS.o)) return; const k = r.item + '|' + r.wh, a = agg[k] || (agg[k] = { item: r.item, wh: r.wh, hit: !q }); if (q && (r.item + ' ' + nameOf(r.item, r.desc) + ' ' + r.lpn).toLowerCase().includes(q)) a.hit = true; });
  const list = Object.values(agg).filter(a => a.hit).sort((a, b) => { const pr = getPrio(), ra = pr.rank[a.item + '|' + a.wh] || 1e6, rb = pr.rank[b.item + '|' + b.wh] || 1e6; return ra - rb || CO.compare(a.item, b.item) || CO.compare(a.wh, b.wh); }), mode = $('#om').value;
  $('#oList').innerHTML = pageSlice(list, '#oq', 30, q + '|' + mode).map(a => {
    const cap = capOf(a.item, a.wh), ps = palletsOf(a.item, a.wh, FS.o), held = palletsOf(a.item, a.wh, FS.o, true).length - ps.length, sets = pack(ps, cap, mode), tot = r2(ps.reduce((s, p) => s + p.qty, 0));
    return '<details class="card p-3"' + (q ? ' open' : '') + '><summary class="cursor-pointer">' + (getPrio().rank[a.item + '|' + a.wh] ? '<span class="chip wn">#' + getPrio().rank[a.item + '|' + a.wh] + '</span> ' : '<span class="chip ok">OK</span> ') + '<b class="mono">' + esc(a.item) + '</b> ' + esc(nameOf(a.item)) +
      ' <span class="chip">' + esc(a.wh) + '</span> <span class="chip">Cap ' + fmt(cap) + ' · ' + srcOf(a.item) + '</span> <span class="chip">' + ps.length + ' พาเลท → ' + sets.length + ' ชุด</span>' + (ps.some(p => p.hrows.length) ? ' <span class="chip bad">⚠ ' + ps.filter(p => p.hrows.length).length + ' พาเลทมี LOT ค้างตำแหน่งอื่น (นับยอดทั้งพาเลทแล้ว)</span>' : '') + (held ? ' <span class="chip bad">ข้าม ' + held + ' พาเลทที่มี Allocated / Status/Lot Status ไม่ผ่านเงื่อนไข' + (hidMode === 'block' ? ' / มี LOT ค้างตำแหน่งอื่น' : '') + '</span>' : '') + ' <span class="chip">รวม ' + fmt(tot) + '</span></summary><div class="grid gap-2 mt-2">' +
      sets.map((s, i) => { const keep = s.ps.reduce((m, p) => p.qty > m.qty ? p : m, s.ps[0]);
        return '<div class="card p-2"><b>ชุดที่ ' + (i + 1) + '</b> <span class="chip ' + (s.over ? 'bad' : s.t === cap ? 'ok' : 'wn') + '">' + fmt(s.t) + ' / ' + fmt(cap) + (s.over ? ' เกิน Cap' : '') + '</span> <span class="sub">เก็บที่ ' + esc(keep.lpn) + '</span><div class="mt-1 flex flex-wrap gap-1">' +
          s.ps.map(p => '<span class="chip mono' + (p === keep ? ' ok' : '') + '">' + esc(p.lpn) + ' · ' + fmt(p.qty) + (p.locs.size ? ' · ' + esc([...p.locs].join(', ')) : '') + '</span>' + hidChip(p)).join('') + '</div></div>'; }).join('') + '</div></details>';
  }).join('') || '<div class="sub p-6" style="text-align:center">ไม่มีข้อมูล</div>';
}

/* ===================== รวมเลท (เลือกเอง / ให้โปรแกรมหาชุดที่ตรง Cap) ===================== */
const mOk = p => !(p.alloc > 0) && palFok(p) && !hidBlock(p);                          // รวมเลท/ตัดยอดได้เฉพาะพาเลทที่ Allocated = 0
const mSel = new Set();                                   // LPN ที่ติ๊กเลือกไว้
let mDest = '', mLast = null, mPrev = '', mPick = '';
function mCur() { const k = $('#mi').value, i = k.lastIndexOf('|'); return { item: i < 0 ? '' : k.slice(0, i), wh: i < 0 ? '' : k.slice(i + 1) }; }   // คีย์ = Item|WH (ไม่รวมข้ามคลัง)
function mPallets(item, wh) { return buildPals(item, wh, FS.m).sort((a, b) => CO.compare(a.lpn, b.lpn)); }   // พาเลทของ Item (นับทุกแถว/ทุกตำแหน่งของ LPN)
function exactSubset(ps, target, mode) {                        // หาชุด LPN ที่รวมได้ตรง target (ไม่มีตรง = ใกล้สุดแต่ไม่เกิน) · ยอดเท่ากัน = เลือกจำนวน LPN มากที่สุด (ดึงเศษเล็ก ๆ หลายใบมารวมก่อน)
  const S = 100, T = Math.round(target * S);
  if (mode === 'desc') {                                  // วิธีเดิม: ใช้พาเลทใหญ่ก่อน
    const a = ps.map(p => ({ p, w: Math.round(p.qty * S) })).filter(x => x.w > 0 && x.w <= T).sort((x, y) => y.w - x.w);
    const reach = new Int32Array(T + 1).fill(-1); reach[0] = -2;
    a.forEach((x, i) => { for (let s = T; s >= x.w; s--) if (reach[s] < 0 && reach[s - x.w] !== -1) reach[s] = i; });
    let b = T; while (b > 0 && reach[b] < 0) b--;
    const out = []; let s = b; while (s > 0) { const i = reach[s]; out.push(a[i].p); s -= a[i].w; }
    return { picked: out, sum: b / S, exact: b === T };
  }
  const a = ps.map(p => ({ p, w: Math.round(p.qty * S) })).filter(x => x.w > 0 && x.w <= T).sort((x, y) => x.w - y.w), n = a.length, W = T + 1;
  const cnt = new Int32Array(W).fill(-1), tk = new Uint8Array(n * W); cnt[0] = 0;
  a.forEach((x, i) => { for (let s = T; s >= x.w; s--) if (cnt[s - x.w] >= 0 && cnt[s - x.w] + 1 > cnt[s]) { cnt[s] = cnt[s - x.w] + 1; tk[i * W + s] = 1; } });
  let b = T; while (b > 0 && cnt[b] < 0) b--;
  const out = []; let s = b; for (let i = n - 1; i >= 0 && s > 0; i--) if (tk[i * W + s]) { out.push(a[i].p); s -= a[i].w; }
  return { picked: out, sum: b / S, exact: b === T };
}
/* ===== ให้โปรแกรมหาชุดที่ตรง Cap: แบ่งพาเลทที่ Allocated = 0 เป็นชุด แล้วเลือกรวมเลท/ตัดยอด อัตโนมัติทั้งหมด หรือทีละชุด ===== */
function autoPlan(ps, cap, seed, mode) { return autoPlan1(ps, cap, seed, mode === 'desc' ? 'desc' : 'cnt'); }   // cnt = เศษเล็กหลายใบรวมก่อน · desc = พาเลทใหญ่ก่อน (แบบเดิม)
function autoPlan1(ps, cap, seed, mode) {
  let rem = ps.slice(); const sets = [], take = a => { const s = new Set(a); rem = rem.filter(p => !s.has(p)); };
  if (seed.length) {                                                // LPN ที่ติ๊กไว้ = ชุดแรก (โปรแกรมหามาเติมให้ครบ Cap)
    const base = r2(seed.reduce((a, p) => a + p.qty, 0));
    if (base <= cap + 1e-9) { take(seed); const add = base < cap - 1e-9 ? exactSubset(rem, r2(cap - base), mode).picked : []; take(add); sets.push(seed.concat(add)); }
  }
  for (let g = 0; rem.length && g < 500; g++) { const r = exactSubset(rem, cap, mode); if (!r.picked.length) break; take(r.picked); sets.push(r.picked); }   // เต็ม Cap ก่อน แล้วค่อยลดหลั่น
  return { left: rem, sets: sets.map(a => { const pals = a.slice().sort((x, y) => CO.compare(x.lpn, y.lpn)); return { pals, total: r2(pals.reduce((s, p) => s + p.qty, 0)), on: true, state: '', dest: '' }; }) };
}
const bigPal = pals => pals.reduce((m, p) => p.qty > m.qty ? p : m, pals[0]);
function mAuto(mode) {
  const { item, wh } = mCur(); if (!item) return;
  const allP = mPallets(item, wh), ps = allP.filter(mOk), cap = capOf(item, wh), heldA = allP.length - ps.length;
  if (!ps.length) return toast('ไม่มี LPN ที่ Allocated = 0 และ Status = OK ให้จัดชุด');
  const plan = autoPlan(ps, cap, ps.filter(p => mSel.has(p.lpn)), mode);
  if (!plan.sets.length) return toast('ไม่พบ LPN ที่จัดชุดได้โดยไม่เกิน Cap');
  const S = plan.sets, d = document.createElement('dialog'); d.style.width = 'min(800px,96vw)'; d.style.maxHeight = '90vh'; d.style.overflow = 'auto';
  const todo = () => S.filter(s => s.on && !s.state);
  const view = () => {
    const ex = S.filter(s => Math.abs(s.total - cap) < 1e-9).length, t = todo(), tm = t.filter(s => s.pals.length >= 2).length;
    d.innerHTML = '<div class="p-4"><h3 class="font-semibold mb-1">หาชุดที่ตรง Cap (' + (mode === 'desc' ? 'พาเลทใหญ่ก่อน' : 'เศษก่อน') + ') · <span class="mono">' + esc(item) + '</span> ' + esc(nameOf(item)) + ' <span class="chip">' + esc(wh) + '</span></h3>' +
      '<div class="sub mb-3">Cap ' + fmt(cap) + ' · พบ ' + S.length + ' ชุด (เต็ม Cap พอดี ' + ex + ' ชุด)' + (plan.left.length ? ' · ข้าม ' + plan.left.length + ' พาเลทที่เกิน Cap' : '') + (heldA ? ' · ข้าม ' + heldA + ' พาเลทที่ติด Allocated หรือ Status/Lot Status ไม่ผ่านเงื่อนไข' + (hidMode === 'block' ? ' หรือมี LOT ค้างตำแหน่งอื่น' : '') : '') + (ps.some(p => p.hrows.length) ? ' · ⚠ ' + ps.filter(p => p.hrows.length).length + ' พาเลทมี LOT ค้างตำแหน่งอื่น (นับยอดทั้งพาเลทแล้ว)' : '') + ' · เลือก “ทำทั้งหมดอัตโนมัติ” หรือกดรวมเลท/ตัดยอดทีละชุด (ยกเลิกได้จากประวัติ)</div>' +
      '<div class="flex flex-wrap gap-2 mb-3"><button class="btn p" data-a="mrgAll"' + (tm ? '' : ' disabled') + '>รวมเลททั้งหมดที่เลือก (' + tm + ' ชุด)</button><button class="btn p" data-a="cutAll"' + (t.length ? '' : ' disabled') + '>ตัดยอดทั้งหมดที่เลือก (' + t.length + ' ชุด)</button>' +
      '<button class="btn" data-a="all">เลือกทุกชุด</button><button class="btn" data-a="none">ไม่เลือกเลย</button><div class="flex-1"></div><button class="btn" data-a="close">ปิด</button></div>' +
      '<div class="grid gap-2">' + S.map((s, i) => {
        const full = Math.abs(s.total - cap) < 1e-9, done = !!s.state;
        return '<div class="card p-2"' + (done ? ' style="opacity:.75"' : '') + '><div class="flex flex-wrap items-center gap-2"><label class="flex items-center gap-2"><input type="checkbox" data-sel="' + i + '"' + (s.on && !done ? ' checked' : '') + (done ? ' disabled' : '') + '><b>ชุดที่ ' + (i + 1) + '</b></label>' +
          '<span class="chip ' + (full ? 'ok' : 'wn') + '">' + fmt(s.total) + ' / ' + fmt(cap) + (full ? ' ตรง Cap' : ' · ขาด ' + fmt(cap - s.total)) + '</span><span class="sub">' + s.pals.length + ' LPN</span><div class="flex-1"></div>' +
          (done ? (s.state === 'merge' ? '<span class="chip ok">รวมเลทแล้ว → ' + esc(s.dest) + '</span>' : '<span class="chip bad">ตัดยอดแล้ว</span>')
            : '<button class="btn s" data-v="' + i + '">เลือกในตาราง</button><button class="btn s p" data-m="' + i + '"' + (s.pals.length < 2 ? ' disabled title="มี LPN เดียว — ไม่มีอะไรให้รวม"' : '') + '>รวมเลท</button><button class="btn s p" data-c="' + i + '">ตัดยอด</button>') + '</div>' +
          '<div class="mt-1 flex flex-wrap gap-1">' + s.pals.map(p => '<span class="chip mono">' + esc(p.lpn) + ' · ' + fmt(p.qty) + (p.loc.size ? ' · ' + esc([...p.loc].join(', ')) : '') + '</span>' + hidChip(p)).join('') + '</div></div>';
      }).join('') + '</div></div>';
  };
  const mergeOne = s => { const dest = bigPal(s.pals).lpn; mergeSet(s.pals, dest, true); s.state = 'merge'; s.dest = dest; };
  const cutOne = s => { const r = doCut(item, wh, s.pals.flatMap(p => p.rows.map(x => x.id)), true); if (r) s.state = 'cut'; return !!r; };
  const bulk = kind => {
    const t = todo().filter(s => kind === 'cut' || s.pals.length >= 2); if (!t.length) return;
    const skip = todo().length - t.length, np = t.reduce((a, s) => a + s.pals.length, 0), tot = r2(t.reduce((a, s) => a + s.total, 0));
    modal(kind === 'cut' ? 'ยืนยันตัดยอดทั้งหมดที่เลือก' : 'ยืนยันรวมเลททั้งหมดที่เลือก',
      '<div>' + (kind === 'cut' ? 'ตัดยอด' : 'รวมเลท') + ' <b>' + t.length + '</b> ชุด (' + np + ' LPN · รวม ' + fmt(tot) + ' CS)' + (skip ? '<br><span class="sub">ข้าม ' + skip + ' ชุดที่มี LPN เดียว (ไม่มีอะไรให้รวม)</span>' : '') +
      '<br><span class="sub">แต่ละชุดไม่เกิน Cap · ยกเลิกทีละรายการได้จากประวัติ</span>' + hidHtml(t.flatMap(s => s.pals)) + '</div>',
      [['ยกเลิก'], ['ยืนยัน', 'p', () => {
        let n = 0; t.forEach(s => { if (kind === 'cut' ? cutOne(s) : (mergeOne(s), true)) n++; });
        mSel.clear(); mDest = ''; refresh(); toast((kind === 'cut' ? 'ตัดยอด ' : 'รวมเลท ') + n + ' ชุดเรียบร้อย'); view();
      }]]);
  };
  d.addEventListener('click', e => {
    const b = e.target.closest('button'), a = b && b.dataset.a;
    if (a === 'close') return d.close();
    if (a === 'all' || a === 'none') { S.forEach(s => { if (!s.state) s.on = a === 'all'; }); return view(); }
    if (a === 'mrgAll') return bulk('merge');
    if (a === 'cutAll') return bulk('cut');
    if (b && b.dataset.m !== undefined) { const s = S[+b.dataset.m]; return hidWarn(s.pals, () => { mergeOne(s); refresh(); toast('รวมเลทเข้า ' + s.dest + ' แล้ว'); view(); }, 'รวมเลท · พาเลทมี LOT ค้างตำแหน่งอื่น'); }
    if (b && b.dataset.c !== undefined) { const s = S[+b.dataset.c]; return hidWarn(s.pals, () => { if (cutOne(s)) { refresh(); toast('ตัดยอด ' + fmt(s.total) + ' CS เรียบร้อย'); } view(); }, 'ตัดยอด · พาเลทมี LOT ค้างตำแหน่งอื่น'); }
    if (b && b.dataset.v !== undefined) { const s = S[+b.dataset.v]; mSel.clear(); s.pals.forEach(p => mSel.add(p.lpn)); mDest = bigPal(s.pals).lpn; d.close(); renderMrg(); toast('เลือก ' + s.pals.length + ' LPN ในตารางแล้ว'); }
  });
  d.addEventListener('change', e => { const c = e.target.closest('[data-sel]'); if (c) { S[+c.dataset.sel].on = c.checked; view(); } });
  d.addEventListener('close', () => d.remove());
  view(); document.body.appendChild(d); d.showModal();
}
function recHtml(m) {                                     // แสดงว่ารวมมาจาก LPN ไหน / Case On Hand เท่าไร
  return '<div><b>รวมเข้า LPN ' + esc(m.dest) + '</b> @ ' + esc(m.destLoc || '—') + ' · Item <span class="mono">' + esc(m.item) + '</span> ' + esc(m.name) +
    ' · <span class="chip ' + (m.total === m.cap ? 'ok' : 'wn') + '">' + fmt(m.total) + ' / ' + fmt(m.cap) + '</span> <span class="sub">' + esc(m.at) + '</span></div>' +
    '<div class="overflow-x-auto mt-2"><table><thead><tr><th>LPN ต้นทาง</th><th>Location</th><th>Lot (ERP / DLD)</th><th class="r">Case On Hand</th><th>สถานะ</th></tr></thead><tbody>' +
    m.src.map(s => s.lots.map((l, i) => '<tr>' + (i ? '<td></td><td></td>' : '<td class="mono"><b>' + esc(s.lpn) + '</b></td><td>' + esc(s.loc || '—') + '</td>') +
      '<td class="mono">' + esc(l.lot) + (l.lot2 ? ' / ' + esc(l.lot2) : '') + (l.loc ? '<div class="sub">@ ' + esc(l.loc) + '</div>' : '') + '</td><td class="r mono">' + fmt(l.qty) + '</td><td>' +
      (i ? '' : s.lpn === m.dest ? '<span class="chip ok">เก็บ (ปลายทาง)</span>' : '<span class="chip">ย้ายเข้า ' + esc(m.dest) + '</span>') + '</td></tr>').join('')).join('') +
    '</tbody></table></div><div class="sub mt-1">สูตร: ' + esc(m.src.map(s => s.lpn + ' (' + fmt(s.qty) + ')').join(' + ')) + ' = ' + fmt(m.total) + '</div>';
}
function renderMrg() {
  const q = $('#mq').value.toLowerCase(), set = {};
  rows.forEach(r => { const k = r.item + '|' + r.wh; if (!set[k] && passF(r, FS.m) && (!q || (r.item + ' ' + nameOf(r.item, r.desc)).toLowerCase().includes(q))) set[k] = 1; });
  renderPrio(); const pr = getPrio(), rk = k => pr.rank[k] || 1e6, keys = Object.keys(set).sort((a, b) => rk(a) - rk(b) || CO.compare(a, b)).slice(0, 300), sel = $('#mi'), want = mPick || sel.value; mPick = '';
  sel.innerHTML = keys.map(k => { const i = k.lastIndexOf('|'); return '<option value="' + esc(k) + '">' + (pr.rank[k] ? '#' + pr.rank[k] + ' · ' : 'OK · ') + esc(k.slice(0, i)) + ' · ' + esc(k.slice(i + 1)) + ' · ' + esc(nameOf(k.slice(0, i))) + '</option>'; }).join('');
  sel.value = keys.includes(want) ? want : (keys[0] || '');
  if (sel.value !== mPrev) { mSel.clear(); mDest = ''; mPrev = sel.value; }
  const key = sel.value, ix = key.lastIndexOf('|'), item = ix < 0 ? '' : key.slice(0, ix), mwh = ix < 0 ? '' : key.slice(ix + 1), ps = item ? mPallets(item, mwh) : [], cap = item ? capOf(item, mwh) : 0;
  [...mSel].forEach(l => { if (!ps.some(p => p.lpn === l && mOk(p))) mSel.delete(l); });
  const ch = ps.filter(p => mSel.has(p.lpn)), tot = r2(ch.reduce((a, p) => a + p.qty, 0));
  if (!mSel.has(mDest)) mDest = ch.length ? ch.reduce((m, p) => p.qty > m.qty ? p : m).lpn : '';
  const st = tot === cap ? ['ok', 'ตรง Cap พอดี'] : tot > cap ? ['bad', 'เกิน Cap ' + fmt(tot - cap)] : ['wn', 'ขาดอีก ' + fmt(cap - tot)];
  const heldN = ps.filter(p => !mOk(p)).length, hidN = ps.filter(p => p.hrows.length).length;
  $('#mSum').innerHTML = item ? '<b>เลือก ' + ch.length + ' LPN</b> · รวม <b class="mono">' + fmt(tot) + '</b> / Cap ' + fmt(cap) + ' (' + srcOf(item) + ') <span class="chip ' + st[0] + '">' + st[1] + '</span>' + ((GRP[key] || {}).ok ? ' <span class="chip ok">Item OK</span>' : '') + (heldN ? ' <span class="chip bad">ข้าม ' + heldN + ' LPN ที่มี Allocated / Status/Lot Status ไม่ผ่านเงื่อนไข' + (hidMode === 'block' ? ' / มี LOT ค้างตำแหน่งอื่น' : '') + '</span>' : '') + (hidN ? ' <span class="chip bad" title="ยอด LPN คือยอดจริงทั้งพาเลทรวมทุกตำแหน่ง">⚠ ' + hidN + ' LPN มี LOT ค้างตำแหน่งอื่น</span>' : '') : '';
  const full = Math.abs(tot - cap) < 1e-9, pct = cap ? Math.min(100, tot / cap * 100) : 0, pc = tot > cap + 1e-9 ? 'var(--bad)' : full ? 'var(--ok)' : 'var(--wn)';
  $('#mPrev').innerHTML = ch.length ? '<div class="card p-3" style="border-color:' + pc + '"><div class="flex flex-wrap gap-4 items-center">' +
    '<div><div class="sub">ยอด Case On Hand หลังรวม (ตัวอย่าง ยังไม่รวมจริง)</div><div class="text-xl font-semibold mono">' + fmt(tot) + ' <span class="sub">/ Cap ' + fmt(cap) + '</span></div></div>' +
    '<div><span class="chip ' + st[0] + '">' + (full ? 'เต็ม Cap พอดี' : tot > cap ? 'เกิน Cap ' + fmt(tot - cap) + ' (รวมไม่ได้)' : 'น้อยกว่า Cap · ขาดอีก ' + fmt(cap - tot)) + '</span><div class="bar" style="width:180px"><i style="width:' + pct + '%;background:' + pc + '"></i></div></div>' +
    '<div class="sub">เก็บที่ LPN <b class="mono">' + esc(mDest || '—') + '</b> · ' + ch.length + ' LPN</div></div>' + hidHtml(ch) +
    '<div class="sub mt-2">สูตร: ' + esc(ch.map(p => p.lpn + ' (' + fmt(p.qty) + ')').join(' + ')) + ' = ' + fmt(tot) + '</div>' +
    (!full && tot < cap && !ps.some(p => mOk(p) && !mSel.has(p.lpn) && p.qty <= cap - tot + 1e-9) ? '<div class="mt-1"><span class="chip wn">รวมต่อไม่ได้แล้ว — ไม่มี LPN ที่เติมได้โดยไม่เกิน Cap</span> <span class="sub">กด “ตัดยอด…” ได้เลย</span></div>' : '') + '</div>' : '';
  $('#bMrg').disabled = !(ch.length >= 2 && tot <= cap + 1e-9 && ch.every(mOk));
  { const cur = !$('#mi').value ? 0 : mSel.size < 2 ? 1 : !mDest ? 2 : 3; $$('#mStp li').forEach((li, k) => { li.className = k < cur ? 'done' : k === cur ? 'cur' : ''; }); }
  $('#bMCut').disabled = !(ch.length >= 1 && tot > 0 && tot <= cap + 1e-9 && ch.every(mOk));          // ตัดยอดได้เมื่อยอดเท่ากับหรือน้อยกว่า Cap (ไม่เกิน)
  $('#mTb').innerHTML = ps.map(p => {
    const on = mSel.has(p.lpn), ok = mOk(p), lots = [...new Set(p.rows.map(r => r.lot))];
    return '<tr' + (ok ? '' : ' style="opacity:.6"') + '><td><input type="checkbox" data-m="' + esc(p.lpn) + '"' + (on ? ' checked' : '') + (ok ? '' : ' disabled title="' + (p.alloc > 0 ? 'มี Allocated' : hidBlock(p) ? 'มี LOT ค้างตำแหน่งอื่น (โหมดบล็อก)' : 'Status/Lot Status ไม่ผ่านเงื่อนไข') + ' — รวมเลทไม่ได้"') + '></td><td class="mono"><b>' + esc(p.lpn) + '</b>' + (p.hrows.length ? '<div>' + hidChip(p) + '</div>' : '') + '</td><td>' + esc([...p.loc].join(', ') || '—') + '</td>' +
      '<td class="mono">' + esc(lots.slice(0, 3).join(', ')) + (lots.length > 3 ? ' +' + (lots.length - 3) : '') + '</td><td class="r mono"><b>' + fmt(p.qty) + '</b>' + (p.hrows.length ? '<div class="sub">เห็น ' + fmt(p.vq) + ' + ค้าง ' + fmt(p.hq) + '</div>' : '') + fillBar(p.qty, cap) + '</td>' +
      '<td class="r mono">' + (p.alloc <= 0 ? '<span class="sub">0</span>' : '<span class="chip bad">' + fmt(p.alloc) + '</span>' + (p.qty - p.alloc > 1e-9 ? '<div class="sub" style="color:var(--bad)">จองบางล็อต · ต้องเคลียร์ทั้งพาเลท</div>' : '<div class="sub" style="color:var(--bad)">จองทั้งพาเลท</div>')) + '</td>' +
      '<td>' + palFs(p) + '</td><td><label class="flex items-center gap-1"><input type="radio" name="md" data-md="' + esc(p.lpn) + '"' + (mDest === p.lpn ? ' checked' : '') + (on ? '' : ' disabled') + '> เก็บที่ LPN นี้</label></td></tr>';
  }).join('') || '<tr><td colspan="8" class="sub" style="text-align:center;padding:30px">ไม่มีพาเลทของ Item นี้</td></tr>';
  $('#mRes').innerHTML = mLast ? '<div class="card p-3" style="border-color:var(--ok)"><div class="font-semibold mb-1">ผลการรวมเลทล่าสุด</div>' + recHtml(mLast) +
    (mLast.removed ? '<div class="flex gap-2 items-center mt-2"><span class="chip ' + (Math.abs(mLast.total - mLast.cap) < 1e-9 ? 'ok">เต็ม Cap พอดี' : 'wn">น้อยกว่า Cap') + '</span><span class="chip ok">นำยอด ' + fmt(mLast.total) + ' ออกจากสต็อกแล้ว</span></div>' : '') + '</div>' : '';
  $('#cHist').innerHTML = histF(cuts, cKey, '#chq', '#chInfo', '#chDelF', 30).map(c => '<details class="card p-3"><summary class="cursor-pointer flex flex-wrap items-center gap-2"><span class="tg sub">▸</span><span class="chip bad">ตัดยอด</span> <b class="mono">' + esc(c.item) + '</b> ' + esc(c.name) + ' · ' + byOrig(c.removed).length + ' LPN เดิม · ' + fmt(c.total) + ' / ' + fmt(c.cap) + ' <span class="chip">' + esc(c.wh) + '</span> <span class="sub">' + esc(c.at) + '</span><button class="btn s d" style="margin-left:auto" data-cu="' + c.id + '">ยกเลิกการตัดยอด</button></summary><div class="mt-2">' +
    '<div class="overflow-x-auto"><table><thead><tr><th>LPN เดิม (ก่อนรวม)</th><th>รวมเข้า LPN</th><th>Location</th><th>Lot (ERP / DLD)</th><th class="r">Case On Hand</th></tr></thead><tbody>' +
    c.removed.map(r => '<tr><td class="mono"><b>' + esc(origOf(r)) + '</b></td><td class="mono">' + (origOf(r) !== r.lpn ? esc(r.lpn) : '<span class="sub">—</span>') + '</td><td>' + esc(r.loc || '—') + '</td><td class="mono">' + esc(r.lot) + (r.lot2 ? ' / ' + esc(r.lot2) : '') + '</td><td class="r mono">' + fmt(r.qty) + '</td></tr>').join('') +
    '</tbody></table></div><div class="sub mt-1">สูตร: ' + esc(byOrig(c.removed).map(o => o.lpn + ' (' + fmt(o.qty) + ')').join(' + ')) + ' = ' + fmt(c.total) + '</div>' +
    '<div class="flex gap-2 mt-2"><button class="btn s" data-ce="' + c.id + '">Export Excel</button><button class="btn s d" data-cdel="' + c.id + '">ลบประวัติ (สต็อกคงเดิม)</button></div></div></details>').join('') || '<div class="sub">' + (cuts.length ? 'ไม่พบรายการที่ค้นหา' : 'ยังไม่มีประวัติการตัดยอด') + '</div>';
  $('#mHist').innerHTML = histF(merges, mKey, '#mhq', '#mhInfo', '#mhDelF', 20).map(m => '<details class="card p-3"><summary class="cursor-pointer"><b class="mono">' + esc(m.dest) + '</b> ← ' + m.src.length + ' LPN · ' + esc(m.item) + ' · ' + fmt(m.total) + ' / ' + fmt(m.cap) + ' <span class="sub">' + esc(m.at) + '</span></summary><div class="mt-2">' + recHtml(m) +
    '<div class="flex gap-2 mt-2"><button class="btn s" data-me="' + m.id + '">Export Excel</button><button class="btn s d" data-mu="' + m.id + '">ยกเลิกการรวม (คืนสต็อก + LPN เดิม)</button><button class="btn s d" data-mdel="' + m.id + '">ลบประวัติ (สต็อกคงเดิม)</button></div></div></details>').join('') || '<div class="sub">' + (merges.length ? 'ไม่พบรายการที่ค้นหา' : 'ยังไม่มีประวัติการรวมเลท') + '</div>';
}
function doMerge() {
  const { item, wh } = mCur(), ch = mPallets(item, wh).filter(p => mSel.has(p.lpn));
  if (ch.length < 2 || !mSel.has(mDest)) return;
  mergeSet(ch, mDest);
}
function mergeSet(ch, mDest, quiet) {                          // รวมพาเลท ch เข้า LPN ปลายทาง (quiet = ไม่รีเฟรช/ไม่แจ้งเตือน ใช้กับโหมดอัตโนมัติ)
  if (ch.some(p => !mOk(p))) return toast('มี LPN ที่ Allocated > 0 หรือ Status/Lot Status ไม่ผ่านเงื่อนไข — รวมเลทไม่ได้');
  if (r2(ch.reduce((a, p) => a + p.qty, 0)) > capOf(ch[0].rows[0].item, ch[0].wh) + 1e-9) return toast('ยอดรวมเกิน Cap — รวมเลทไม่ได้');
  const item = ch[0].rows[0].item, tot = r2(ch.reduce((a, p) => a + p.qty, 0)), dp = ch.find(p => p.lpn === mDest), destLoc = (dp.rows.find(r => !(dp.hrows || []).includes(r)) || dp.rows[0]).loc || '';
  const rec = { id: uid(), ts: Date.now(), at: new Date().toLocaleString('th-TH'), item, name: nameOf(item), wh: dp.wh, cap: capOf(item, dp.wh), dest: mDest, destLoc, total: tot, moved: [],
    src: ch.map(p => ({ lpn: p.lpn, loc: [...p.loc].join(', '), qty: p.qty, hid: (p.hrows || []).length, lots: p.rows.map(r => ({ lot: r.lot, lot2: r.lot2, qty: r.qty, ls: r.ls || '', loc: r.loc || '' })) })) };
  ch.forEach(p => {
    if (p.lpn === mDest) return;
    p.rows.forEach(r => { rec.moved.push({ id: r.id, lpn: r.lpn, loc: r.loc, from: r.from || '', orig: r.orig || '' }); r.orig = r.orig || r.lpn; r.from = r.lpn; r.lpn = mDest; r.loc = destLoc; });   // ย้ายสต็อกเข้า LPN ปลายทาง (Lot เดิมคงไว้)
    log('รวมเลท', { item, lpn: p.lpn, lot: p.rows.map(r => r.lot).join(', '), qty: p.qty, wh: p.wh }, '→ ' + mDest + ' (รวม ' + fmt(tot) + '/' + fmt(rec.cap) + ')');
  });
  const ids = new Set(ch.flatMap(p => p.rows.map(r => r.id)));            // รวมเสร็จ → นำยอดออกจากสต็อกทันที (ไม่ต้องตัดยอดซ้ำ) · เก็บสำเนาไว้ใน rec.removed เพื่อยกเลิกการรวมแล้วคืนสต็อก
  rec.removed = rows.filter(r => ids.has(r.id)).map(r => ({ ...r }));
  rows = rows.filter(r => !ids.has(r.id));
  merges.unshift(rec); mLast = rec;
  if (!quiet) { mSel.clear(); refresh(); toast('รวมเลทเข้า ' + rec.dest + ' แล้ว · นำยอด ' + fmt(tot) + ' ออกจากสต็อก'); autoNext(); }
  return rec;
}
function undoMerge(id, quiet) {
  const rec = merges.find(m => m.id === id); if (!rec) return;
  if (rec.removed) { const have = new Set(rows.map(r => r.id)); rec.removed.forEach(r => { if (!have.has(r.id)) rows.push({ ...r }); }); }   // คืนสต็อกที่นำออกตอนรวม
  const mp = {}; rows.forEach(r => mp[r.id] = r);
  rec.moved.forEach(x => { const r = mp[x.id]; if (r) { r.lpn = x.lpn; r.loc = x.loc; if (x.from) r.from = x.from; else delete r.from; if (x.orig) r.orig = x.orig; else delete r.orig; } });
  merges = merges.filter(m => m !== rec); if (mLast === rec) mLast = null;
  log('ยกเลิกรวมเลท', { item: rec.item, lpn: rec.dest, lot: '', qty: rec.total, wh: rec.wh }, 'คืน LPN ต้นทาง');
  if (!quiet) { refresh(); toast('ยกเลิกการรวมเลทแล้ว'); }
}
function undoAllMerges() {                                      // ย้อนจากรายการใหม่สุดไปเก่าสุด (กันกรณีรวมซ้อนกัน)
  const n = merges.length; merges.slice().forEach(m => undoMerge(m.id, true)); refresh(); toast('ยกเลิกการรวมเลททั้งหมด ' + n + ' รายการแล้ว');
}

/* ===================== ตัดยอด (ครบ Cap พอดี → ตัดออกจากสต็อก) ===================== */
const origOf = r => r.orig || r.from || r.lpn;                               // เลขพาเลทเดิมก่อนรวม
function byOrig(rs) {                                              // จัดกลุ่มตามพาเลทเดิม (ไม่ยึดตัวใดเป็นหลัก)
  const m = new Map(); rs.forEach(r => { const k = origOf(r); const o = m.get(k) || { lpn: k, qty: 0, rows: [] }; o.qty = r2(o.qty + r.qty); o.rows.push(r); m.set(k, o); });
  return [...m.values()].sort((a, b) => CO.compare(a.lpn, b.lpn));
}
function cutPrompt(item, wh, rs, hp) {                                  // rs = แถวสต็อกที่จะตัด (ของ LPN ที่เลือก)
  const tot = r2(rs.reduce((a, r) => a + r.qty, 0)), cap = capOf(item, wh), lpns = byOrig(rs).map(o => o.lpn + ' (' + fmt(o.qty) + ')');
  if (rs.some(r => !fOk(r))) return toast('ตัดยอดไม่ได้ — Status/Lot Status ไม่ผ่านเงื่อนไข');
  if (rs.some(r => aOf(r) > 0)) return toast('ตัดยอดไม่ได้ — มี Allocated > 0 (ต้องเป็น 0 ก่อน)');
  if (tot <= 0 || tot > cap + 1e-9) return toast('ตัดยอดได้เฉพาะเมื่อยอดรวมไม่เกิน Cap (' + fmt(tot) + ' / ' + fmt(cap) + ')');
  modal('ยืนยันการตัดยอด', '<div>Item <b class="mono">' + esc(item) + '</b> ' + esc(nameOf(item)) + ' · ' + esc(wh) + '<br>พาเลทเดิม: ' + lpns.map(l => '<span class="mono">' + esc(l) + '</span>').join(' + ') +
    '<br>ยอดตัด <b>' + fmt(tot) + '</b> / Cap ' + fmt(cap) + ' ' + (Math.abs(tot - cap) < 1e-9 ? '<span class="chip ok">เต็ม Cap พอดี</span>' : '<span class="chip wn">น้อยกว่า Cap · ขาดอีก ' + fmt(cap - tot) + '</span>') +
    '<br><span class="sub">สต็อก ' + rs.length + ' แถวจะถูกตัดออกจากระบบ · ยกเลิกได้จากประวัติการตัดยอด</span>' + hidHtml(hp || []) + '</div>',
    [['ยกเลิก'], ['ยืนยันตัดยอด', 'p', () => doCut(item, wh, rs.map(r => r.id))]]);
}
function doCut(item, wh, ids, quiet) {
  const set = new Set(ids), rs = rows.filter(r => set.has(r.id)); if (!rs.length) return;
  const tot = r2(rs.reduce((a, r) => a + r.qty, 0)), cap = capOf(item, wh);
  if (rs.some(r => aOf(r) > 0)) return toast('ตัดยอดไม่ได้ — มี Allocated > 0');
  if (tot <= 0 || tot > cap + 1e-9) return toast('ยอดเกิน Cap — ยกเลิกการตัดยอด');
  const rec = { id: uid(), ts: Date.now(), at: new Date().toLocaleString('th-TH'), item, name: nameOf(item), wh, cap, total: tot, lpns: byOrig(rs).map(o => o.lpn), removed: rs.map(r => ({ ...r })) };
  rows = rows.filter(r => !set.has(r.id));
  cuts.unshift(rec);
  byOrig(rs).forEach(o => { const l = o.lpn, x = o.rows; log('ตัดยอด', { item, lpn: l, lot: x.map(r => r.lot).join(', '), qty: r2(x.reduce((a, r) => a + r.qty, 0)), wh }, (Math.abs(tot - cap) < 1e-9 ? 'เต็ม Cap ' : 'น้อยกว่า Cap ') + fmt(tot) + '/' + fmt(cap)); });
  if (!quiet) { mSel.clear(); mDest = ''; refresh(); toast('ตัดยอด ' + fmt(tot) + ' CS เรียบร้อย'); autoNext(); }
  return rec;
}
function undoCut(id, quiet) {
  const rec = cuts.find(c => c.id === id); if (!rec) return;
  rows = rows.concat(rec.removed.map(r => ({ ...r })));
  cuts = cuts.filter(c => c !== rec);
  log('ยกเลิกตัดยอด', { item: rec.item, lpn: rec.lpns.join(', '), lot: '', qty: rec.total, wh: rec.wh }, 'คืนสต็อก');
  if (!quiet) { refresh(); toast('ยกเลิกการตัดยอดแล้ว คืนสต็อกแล้ว'); }
}
function undoAllCuts() {
  const n = cuts.length; cuts.slice().forEach(c => undoCut(c.id, true)); refresh(); toast('ยกเลิกการตัดยอดทั้งหมด ' + n + ' รายการ คืนสต็อกแล้ว');
}

/* ===================== Export ใบงาน รวมเลท / ตัดยอด (.xlsx · มีเส้นขอบ/สี ตามแบบที่กำหนด) ===================== */
/* เขียนไฟล์ .xlsx เองโดยไม่พึ่งไลบรารี (ไลบรารี SheetJS ฟรีเขียนสี/เส้นขอบไม่ได้) */
const XL = (() => {
  const enc = new TextEncoder();
  const crcT = (() => { const t = new Uint32Array(256); for (let n = 0; n < 256; n++) { let c = n; for (let k = 0; k < 8; k++) c = c & 1 ? 0xEDB88320 ^ (c >>> 1) : c >>> 1; t[n] = c >>> 0; } return t; })();
  const crc32 = b => { let c = 0xFFFFFFFF; for (let i = 0; i < b.length; i++) c = crcT[(c ^ b[i]) & 255] ^ (c >>> 8); return (c ^ 0xFFFFFFFF) >>> 0; };
  const u16 = v => [v & 255, (v >>> 8) & 255], u32 = v => [v & 255, (v >>> 8) & 255, (v >>> 16) & 255, (v >>> 24) & 255];
  function zip(files) {                                              // ZIP แบบไม่บีบอัด (store)
    const parts = [], cen = []; let off = 0;
    files.forEach(f => {
      const nm = enc.encode(f.name), data = enc.encode(f.text), crc = crc32(data), sz = data.length;
      const lh = Uint8Array.from([0x50, 0x4b, 3, 4, ...u16(20), ...u16(0x0800), ...u16(0), ...u16(0), ...u16(0x21), ...u32(crc), ...u32(sz), ...u32(sz), ...u16(nm.length), ...u16(0)]);
      parts.push(lh, nm, data);
      cen.push(Uint8Array.from([0x50, 0x4b, 1, 2, ...u16(20), ...u16(20), ...u16(0x0800), ...u16(0), ...u16(0), ...u16(0x21), ...u32(crc), ...u32(sz), ...u32(sz), ...u16(nm.length), ...u16(0), ...u16(0), ...u16(0), ...u16(0), ...u32(0), ...u32(off)]), nm);
      off += lh.length + nm.length + sz;
    });
    const cs = cen.reduce((a, x) => a + x.length, 0);
    const end = Uint8Array.from([0x50, 0x4b, 5, 6, 0, 0, 0, 0, ...u16(files.length), ...u16(files.length), ...u32(cs), ...u32(off), 0, 0]);
    return new Blob([...parts, ...cen, end], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
  }
  const x = v => String(v).replace(/[&<>"]/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c])).replace(/[\u0000-\u0008\u000b\u000c\u000e-\u001f]/g, '');
  const colL = c => String.fromCharCode(64 + c);                      // 1..26 -> A..Z
  /* สไตล์: f 0=Tahoma11 / 1=Arial10หนา · fill 0=ไม่มี / 1=เหลือง · b บิตเส้นขอบหนา L1 R2 T4 B8 · 16=เส้นบางรอบช่อง · 32=เส้นบางเฉพาะแนวตั้ง · h แนวนอน · v แนวตั้ง */
  function build(sheets) {
    const xfs = [], xmap = {}, bds = [0], bmap = { 0: 0 };
    const sid = s => { const k = (s.f || 0) + '|' + (s.fill || 0) + '|' + (s.b || 0) + '|' + (s.h || '') + '|' + (s.v || ''); if (!(k in xmap)) { xmap[k] = xfs.length; xfs.push(s); if (s.b && !(s.b in bmap)) { bmap[s.b] = bds.length; bds.push(s.b); } } return xmap[k]; };
    sid({});
    const sx = sheets.map(sh => {
      const rows = {};
      sh.cells.forEach(c => { (rows[c.r] || (rows[c.r] = [])).push(c); });
      const body = Object.keys(rows).map(Number).sort((a, b) => a - b).map(r => {
        const cs = rows[r].sort((a, b) => a.c - b.c).map(c => {
          const ref = colL(c.c) + r, st = sid(c.s || {});
          if (c.v === undefined || c.v === null || c.v === '') return '<c r="' + ref + '" s="' + st + '"/>';
          if (typeof c.v === 'number') return '<c r="' + ref + '" s="' + st + '"><v>' + c.v + '</v></c>';
          return '<c r="' + ref + '" s="' + st + '" t="inlineStr"><is><t xml:space="preserve">' + x(c.v) + '</t></is></c>';
        }).join('');
        return '<row r="' + r + '"' + (sh.rowH[r] ? ' ht="' + sh.rowH[r] + '" customHeight="1"' : '') + '>' + cs + '</row>';
      }).join('');
      const brk = sh.breaks.length ? '<rowBreaks count="' + sh.breaks.length + '" manualBreakCount="' + sh.breaks.length + '">' + sh.breaks.map(b => '<brk id="' + b + '" max="16383" man="1"/>').join('') + '</rowBreaks>' : '';
      const mg = sh.merges && sh.merges.length ? '<mergeCells count="' + sh.merges.length + '">' + sh.merges.map(m => '<mergeCell ref="' + m + '"/>').join('') + '</mergeCells>' : '';
      return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' + (sh.fit ? '<sheetPr><pageSetUpPr fitToPage="1"/></sheetPr>' : '') + '<dimension ref="A1:' + (sh.lastCol || 'F') + sh.last + '"/><sheetViews><sheetView workbookViewId="0"/></sheetViews><sheetFormatPr defaultRowHeight="' + (sh.defH || 13.8) + '"' + (sh.defH ? ' customHeight="1"' : '') + '/>' +
        '<cols>' + sh.cols.map((w, i) => '<col min="' + (i + 1) + '" max="' + (i + 1) + '" width="' + w + '" customWidth="1"/>').join('') + '</cols><sheetData>' + body + '</sheetData>' + mg +
        '<pageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.3" footer="0.3"/><pageSetup paperSize="9" orientation="portrait"' + (sh.fit ? ' fitToWidth="1" fitToHeight="0"' : '') + '/>' + brk + '</worksheet>';
    });
    const side = (on, n, thin) => on ? '<' + n + ' style="medium"><color indexed="64"/></' + n + '>' : thin ? '<' + n + ' style="thin"><color indexed="64"/></' + n + '>' : '<' + n + '/>';
    const styles = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' +
      '<fonts count="4"><font><sz val="11"/><name val="Tahoma"/><family val="2"/></font><font><b/><sz val="10"/><color rgb="FF000000"/><name val="Arial"/><family val="2"/></font><font><sz val="14"/><name val="Angsana New"/><family val="1"/></font><font><b/><sz val="14"/><name val="Angsana New"/><family val="1"/></font></fonts>' +
      '<fills count="4"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill><fill><patternFill patternType="solid"><fgColor rgb="FFFFFF00"/><bgColor indexed="64"/></patternFill></fill><fill><patternFill patternType="solid"><fgColor rgb="FFB4C6E7"/><bgColor indexed="64"/></patternFill></fill></fills>' +
      '<borders count="' + bds.length + '">' + bds.map(m => '<border>' + side(m & 1, 'left', m & 48) + side(m & 2, 'right', m & 48) + side(m & 4, 'top', m & 16) + side(m & 8, 'bottom', m & 16) + '<diagonal/></border>').join('') + '</borders>' +
      '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>' +
      '<cellXfs count="' + xfs.length + '">' + xfs.map(s => '<xf numFmtId="0" fontId="' + (s.f || 0) + '" fillId="' + (s.fill === 2 ? 3 : s.fill ? 2 : 0) + '" borderId="' + bmap[s.b || 0] + '" xfId="0" applyFont="1" applyFill="1" applyBorder="1"' + (s.h || s.v ? ' applyAlignment="1"><alignment' + (s.h ? ' horizontal="' + s.h + '"' : '') + (s.v ? ' vertical="' + s.v + '"' : '') + '/></xf>' : '/>')).join('') + '</cellXfs>' +
      '<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>';
    const files = [
      { name: '[Content_Types].xml', text: '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>' + sheets.map((s, i) => '<Override PartName="/xl/worksheets/sheet' + (i + 1) + '.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>').join('') + '</Types>' },
      { name: '_rels/.rels', text: '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>' },
      { name: 'xl/workbook.xml', text: '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets>' + sheets.map((s, i) => '<sheet name="' + x(s.name) + '" sheetId="' + (i + 1) + '" r:id="rId' + (i + 1) + '"/>').join('') + '</sheets></workbook>' },
      { name: 'xl/_rels/workbook.xml.rels', text: '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' + sheets.map((s, i) => '<Relationship Id="rId' + (i + 1) + '" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet' + (i + 1) + '.xml"/>').join('') + '<Relationship Id="rId' + (sheets.length + 1) + '" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>' },
      { name: 'xl/styles.xml', text: styles }
    ].concat(sx.map((t, i) => ({ name: 'xl/worksheets/sheet' + (i + 1) + '.xml', text: t })));
    return zip(files);
  }
  /* จัดหน้าใบงาน: หัวตารางซ้ำทุกหน้า (หน้าละ 50 แถว) · ไม่ตัดกลุ่มข้ามหน้า · กลุ่ม = LPN ที่รวมเข้าด้วยกัน */
  function sheet(name, title, itemLine, cap, groups) {
    const cells = [], rowH = {}, breaks = [], put = (r, c, v, s) => cells.push({ r, c, v, s });
    put(1, 1, title);
    ['A', 'B', 'C', 'D'].forEach((_, i) => put(2, i + 1, i ? '' : itemLine, { fill: 1, h: i ? '' : 'left' }));
    const head = r => { rowH[r] = 15; ['LPN', 'LotERP', 'LotDld', 'CTN'].forEach((t, i) => put(r, i + 1, t, { f: 1, h: 'center', v: 'center' })); put(r, 5, 'CAP ' + cap, { f: 1, fill: 1, h: 'center', v: 'center' }); };
    head(4);
    let r = 5, pageEnd = 51, top = 5;                                  // หน้าแรกถึงแถว 51 · หน้าถัดไปละ 50 แถว
    groups.forEach(g => {
      const n = g.pals.reduce((a, p) => a + Math.max(1, p.lots.length), 0);
      let gap = r > top ? 1 : 0;                                       // เว้น 1 แถวว่างระหว่างกลุ่ม (กลุ่ม = LPN ที่รวมเข้าด้วยกัน) กันหน้างานสับสน
      if (r + gap + n - 1 > pageEnd && r > top) { breaks.push(pageEnd); r = pageEnd + 1; head(r); top = ++r; pageEnd += 50; gap = 0; }
      while (r + gap + n - 1 > pageEnd) pageEnd += 50;                 // กลุ่มใหญ่กว่าหนึ่งหน้า: ปล่อยให้ Excel ตัดเอง
      r += gap;
      const g0 = r, g1 = r + n - 1;
      g.pals.forEach(p => {
        const lots = p.lots.length ? p.lots : [{ lot: '', lot2: '', qty: 0 }], p0 = r, p1 = r + lots.length - 1;
        lots.forEach((l, i) => {
          const f = r === p0, e = r === p1, T = f ? 4 : 0, B = e ? 8 : 0;
          put(r, 1, p.lpn, { b: 1 | T | B }); put(r, 2, l.lot, { b: T | B }); put(r, 3, l.lot2 || '', { b: T | B });
          put(r, 4, l.qty, { b: 2 | T | B, h: 'center' });
          put(r, 5, e ? p.total : '', { b: 3 | T | B, h: 'center' });
          put(r, 6, r === g1 ? g.total : '', { b: 3 | (r === g0 ? 4 : 0) | (r === g1 ? 8 : 0), h: 'center' });
          r++;
        });
      });
    });
    return { name, cells, rowH, breaks, cols: [12, 12.1, 13.2, 9, 7.2, 6.7], last: r - 1 };
  }
  /* ใบงานรวมเลท (รูปแบบใหม่): หัวเรื่อง + ใบงานที่ · ต่อกลุ่ม: Location/Lot DLD/Lot Number/Status/CTN + รวม + จัดเก็บ (ช่องเขียนพาเลทใหม่) · ท้ายใบ: ปล่อย/เก็บ/ได้คืน */
  function work(name, title, no, itemLine, groups, sum) {
    const cells = [], rowH = {}, breaks = [], merges = [], put = (r, c, v, s) => cells.push({ r, c, v, s });
    const PER = 40, FIRST = 36;                                                    // แถวต่อหน้า (ฟอนต์ใหญ่ขึ้น) · ไม่ตัดกลุ่มข้ามหน้า
    put(1, 1, title, { f: 3, fill: 2, h: 'center', v: 'center' }); put(1, 2, '', { f: 3, fill: 2 }); put(1, 3, '', { f: 3, fill: 2 }); merges.push('A1:C1');
    put(1, 8, 'ใบงานที่ ' + no, { f: 3, h: 'right', v: 'center' }); put(1, 9, '', { f: 3 }); merges.push('H1:I1');
    put(3, 1, itemLine, { f: 3, fill: 2, h: 'left', v: 'center' }); for (let c = 2; c <= 4; c++) put(3, c, '', { f: 3, fill: 2 }); merges.push('A3:D3');
    let r = 5, pageEnd = FIRST, top = 5;
    const itemHead = rr => { put(rr, 1, itemLine, { f: 3, fill: 2, h: 'left', v: 'center' }); for (let c = 2; c <= 4; c++) put(rr, c, '', { f: 3, fill: 2 }); merges.push('A' + rr + ':D' + rr); rowH[rr] = 21; };   // ชื่อ Item ที่หัวกระดาษทุกหน้า (ตามตัวอย่าง)
    rowH[1] = 21; rowH[3] = 21;
    groups.forEach(g => {
      const n = g.pals.reduce((a, p) => a + Math.max(1, p.lots.length), 0), h = n + 1;
      let gap = r > top ? 1 : 0;
      if (r + gap + h - 1 > pageEnd && r > top) { breaks.push(pageEnd); r = pageEnd + 1; itemHead(r); r += 2; top = r; pageEnd = breaks[breaks.length - 1] + PER; gap = 0; }
      while (r + gap + h - 1 > pageEnd) pageEnd += PER;
      r += gap;
      const h0 = r, g0 = r + 1, g1 = r + n; rowH[h0] = 20.4; for (let q = g0; q <= g1; q++) rowH[q] = 19.8;   // ความสูงแถวตามตัวอย่าง
                                 // h0 = แถวหัวตาราง · g0..g1 = แถวข้อมูล
      const bd = (c, row, T, B) => (row === h0 ? 16 : 32) | (c === 1 || c === 6 || c === 7 || c === 8 ? 1 : 0) | (c === 5 || c === 6 || c === 7 || c === 9 ? 2 : 0) | (T || row === h0 ? 4 : 0) | (B || row === g1 ? 8 : 0);   // T/B = เส้นหนาคั่นพาเลท
      ['Location', 'Lot DLD', 'Lot Number', 'Status', 'CTN'].forEach((t, i) => put(h0, i + 1, t, { f: 2, h: 'center', v: 'center', b: bd(i + 1, h0) }));
      put(h0, 6, 'รวม', { f: 3, fill: 2, h: 'center', v: 'center', b: bd(6, h0) });                 // รวมต่อพาเลท (เฉพาะพาเลทที่มีหลาย Lot)
      put(h0, 7, 'รวม', { f: 3, fill: 2, h: 'center', v: 'center', b: bd(7, h0) });                 // รวมทั้งชุด
      put(h0, 8, 'จัดเก็บ', { f: 3, fill: 2, h: 'center', v: 'center', b: bd(8, h0) }); put(h0, 9, '', { f: 3, fill: 2, b: bd(9, h0) }); merges.push('H' + h0 + ':I' + h0);
      r = g0;
      g.pals.forEach((p, pi) => {
        const lots = p.lots.length ? p.lots : [{ lot: '', lot2: '', qty: 0, ls: '' }], multi = lots.length > 1, p0 = r, p1 = r + lots.length - 1;
        const psum = r2(lots.reduce((a, l) => a + (+l.qty || 0), 0));
        lots.forEach(l => {
          const T = r === p0 && pi > 0, B = r === p1;                  // เส้นคั่นพาเลท: บนของพาเลทที่ 2 เป็นต้นไป + ล่างของทุกพาเลท
          put(r, 1, p.lpn, { f: 2, h: 'center', v: 'center', b: bd(1, r, T, B) }); put(r, 2, l.lot2 || '', { f: 2, h: 'center', v: 'center', b: bd(2, r, T, B) }); put(r, 3, l.lot, { f: 2, h: 'center', v: 'center', b: bd(3, r, T, B) });
          put(r, 4, l.ls || '', { f: 2, h: 'center', v: 'center', b: bd(4, r, T, B) }); put(r, 5, l.qty, { f: 2, h: 'center', v: 'center', b: bd(5, r, T, B) });
          put(r, 6, r === p0 ? psum : '', { f: 2, h: 'center', v: 'center', b: bd(6, r, T, B) });   // ยอดรวมต่อพาเลท ใส่ที่แถวสุดท้ายของพาเลท (Lot เดียวก็แสดงยอดเดียวกับ CTN)
          put(r, 7, r === g0 ? g.total : '', { f: 2, h: 'center', v: 'center', b: bd(7, r, T, B) });
          put(r, 8, '', { f: 2, h: 'center', v: 'center', b: bd(8, r, T, B) }); put(r, 9, '', { f: 2, b: bd(9, r, T, B) });
          r++;
        });
        if (lots.length > 1) merges.push('F' + p0 + ':F' + p1);   // ยอดรวมต่อพาเลท = ช่องเดียวกึ่งกลาง (ตามตัวอย่าง)
      });
      if (n > 1) merges.push('G' + g0 + ':G' + g1);
      merges.push('H' + g0 + ':I' + g1);                           // ช่องจัดเก็บ = ช่องเดียวต่อกลุ่ม (เขียนพาเลทใหม่ใบเดียว)
    });
    r += 1;                                                            // เว้น 1 แถว แล้วสรุปท้ายใบ
    [['ปล่อย ' + sum.rel], ['เก็บ ' + sum.keep], ['ได้คืน ' + sum.back]].forEach((t, i) => put(r, i + 1, t[0], { f: 3, fill: 2, h: 'center', v: 'center' }));
    return { name, cells, rowH, breaks, merges, cols: [13, 14, 14, 10, 7, 9, 9, 11, 11], last: r, lastCol: 'I', defH: 21, fit: true };
  }
  return { build, sheet, work };
})();
const recDM = rec => {                                              // วันที่ของรายการ (ใช้ ts ถ้ามี ไม่งั้นแกะจากข้อความเวลา)
  if (rec.ts) { const d = new Date(rec.ts); return { d: d.getDate(), m: d.getMonth() + 1, t: d.getFullYear() * 10000 + (d.getMonth() + 1) * 100 + d.getDate() }; }
  const k = String(rec.at || '').match(/(\d+)\/(\d+)\/(\d+)/);
  return k ? { d: +k[1], m: +k[2], t: ((+k[3] > 2400 ? +k[3] - 543 : +k[3]) * 10000) + (+k[2]) * 100 + (+k[1]) } : { d: '', m: '', t: 0 };
};
function exportSheets(kind, recs, fname) {                          // kind: 'merge' | 'cut'
  if (!recs.length) return toast(kind === 'merge' ? 'ยังไม่มีประวัติการรวมเลทให้ Export' : 'ยังไม่มีประวัติการตัดยอดให้ Export');
  const lab = kind === 'merge' ? 'รวมเลท' : 'ตัดยอด', list = recs.slice().sort((a, b) => recDM(a).t - recDM(b).t || (a.ts || 0) - (b.ts || 0));
  const now = new Date(), dtxt = now.getDate() + '/' + (now.getMonth() + 1), dtB = dtxt + '/' + String((now.getFullYear() + 543) % 100).padStart(2, '0');   // หัวเรื่อง = วันที่ Export (วันปัจจุบัน) · รวมเลทใช้ พ.ศ. 2 หลัก
  const by = {}; list.forEach(rec => (by[rec.item + '|' + rec.wh] || (by[rec.item + '|' + rec.wh] = [])).push(rec));
  const keys = Object.keys(by).sort(CO.compare), used = new Set(), multiWh = it => keys.filter(k => k.slice(0, k.lastIndexOf('|')) === it).length > 1;
  const lsNice = v => { v = String(v || '').trim(); return /^[A-Za-z]+$/.test(v) ? v.charAt(0).toUpperCase() + v.slice(1).toLowerCase() : v; };
  const lsOf = (s, l) => { if (l.ls) return lsNice(l.ls); const f = rows.find(r => r.item === rec0.item && origOf(r) === s.lpn && r.lot === l.lot && (r.lot2 || '') === (l.lot2 || '') && r.ls); return f ? lsNice(f.ls) : ''; };   // ประวัติเก่าไม่มีสถานะ → ดึงจากสต็อกปัจจุบัน
  let rec0 = null;
  const sheets = keys.map((k, ki) => {
    const rs = by[k], it = rs[0].item, wh = rs[0].wh; rec0 = rs[0];
    let nm = (multiWh(it) ? it + '_' + wh : it).replace(/[\[\]:*?\/\\]/g, '-').slice(0, 31) || 'Sheet', q = nm, n = 2; while (used.has(q.toLowerCase())) q = nm.slice(0, 28) + '_' + n++; used.add(q.toLowerCase());
    if (kind === 'merge') {
      const gs = rs.map(rec => { rec0 = rec; return { total: rec.total, pals: rec.src.map(s => ({ lpn: s.lpn, total: s.qty, lots: s.lots.map(l => ({ lot: l.lot, lot2: l.lot2, qty: l.qty, ls: lsOf(s, l) })) })) }; });
      const rel = rs.reduce((a, rec) => a + rec.src.length, 0), keep = rs.length;       // ปล่อย = พาเลทต้นทางที่ปล่อย · เก็บ = พาเลทใหม่ที่เก็บ (1 ชุด = 1 พาเลท) · ได้คืน = ปล่อย − เก็บ
      return XL.work(q, lab + ' ' + dtB + ' ' + wh, ki + 1, it + '    ' + (rs[0].name || ''), gs, { rel, keep, back: rel - keep });
    }
    const groups = rs.map(rec => kind === 'merge'
      ? { total: rec.total, pals: rec.src.map(s => ({ lpn: s.lpn, total: s.qty, lots: s.lots.map(l => ({ lot: l.lot, lot2: l.lot2, qty: l.qty })) })) }
      : { total: rec.total, pals: byOrig(rec.removed).map(o => ({ lpn: o.lpn, total: o.qty, lots: o.rows.map(r => ({ lot: r.lot, lot2: r.lot2, qty: r.qty })) })) });
    return XL.sheet(q, lab + ' ' + dtxt, it + ' ' + (rs[0].name || ''), r2(rs[rs.length - 1].cap), groups);
  });
  try {
    const blob = XL.build(sheets), a = document.createElement('a');
    a.href = URL.createObjectURL(blob); a.download = fname; document.body.appendChild(a); a.click(); a.remove(); setTimeout(() => URL.revokeObjectURL(a.href), 4000);
  } catch (e) { toast('ดาวน์โหลดไม่ได้ในหน้านี้ — เปิดไฟล์ในเครื่องแล้วลองใหม่'); }
}
const dstamp = () => new Date().toISOString().slice(0, 10);
function exportMerge(id) { const m = merges.find(x => x.id === id); if (m) exportSheets('merge', [m], 'รวมเลท_' + m.dest + '_' + dstamp() + '.xlsx'); }
function exportMergeAll() { exportSheets('merge', merges, 'รวมเลท_' + dstamp() + '.xlsx'); }
function exportCut(id) { const c = cuts.find(x => x.id === id); if (c) exportSheets('cut', [c], 'ตัดยอด_' + c.item + '_' + dstamp() + '.xlsx'); }
function exportCutAll() { exportSheets('cut', cuts, 'ตัดยอด_' + dstamp() + '.xlsx'); }

/* ===================== แก้ไขพาเลทที่เกิน Cap: ย้ายส่วนเกินไปเติมพาเลทอื่นก่อน แล้วเปิด LPN ใหม่ ===================== */
function pallets2(item, wh) {                                    // พาเลทของ Item+WH จากสต็อกปัจจุบัน
  const m = {}; rows.forEach(r => { if (r.item !== item || r.wh !== wh) return; const o = m[r.lpn] || (m[r.lpn] = { lpn: r.lpn, qty: 0, alloc: 0, loc: r.loc || '', bad: new Set() }); if (!fOk(r)) o.bad.add(stFile(r)); o.qty = r2(o.qty + r.qty); o.alloc = r2(o.alloc + aOf(r)); });
  return Object.values(m);
}
function planFix(item, wh, lpn, fill) {
  const ps = pallets2(item, wh), cap = capOf(item, wh), src = ps.find(p => p.lpn === lpn);
  if (!src || src.qty <= cap + 1e-9) return null;
  const excess = r2(src.qty - cap), moves = []; let rem = excess;
  if (fill) ps.filter(p => p.lpn !== lpn && p.alloc <= 0 && palFok(p) && p.qty < cap - 1e-9).map(p => ({ p, room: r2(cap - p.qty) })).sort((a, b) => a.room - b.room || CO.compare(a.p.lpn, b.p.lpn))
    .forEach(({ p, room }) => { if (rem <= 1e-9) return; const t = Math.min(room, rem); moves.push({ to: p.lpn, isNew: false, qty: r2(t), loc: p.loc }); rem = r2(rem - t); });   // เติมพาเลทที่เกือบเต็มก่อน
  while (rem > 1e-9) { const t = Math.min(cap, rem); moves.push({ to: '', isNew: true, qty: r2(t), loc: src.loc }); rem = r2(rem - t); }                                    // ที่เหลือเปิด LPN ใหม่ (ไม่เกิน Cap)
  return { src, cap, excess, moves, blocked: src.alloc > 0 || !palFok(src) };
}
function applyFix(item, wh, lpn, fill, quiet) {
  const pl = planFix(item, wh, lpn, fill); if (!pl || pl.blocked) return null;
  const srcRows = rows.filter(r => r.item === item && r.wh === wh && r.lpn === lpn).sort((a, b) => CO.compare(String(b.lot), String(a.lot)));   // ดึงล็อตใหม่สุดก่อน
  const used = new Set(rows.map(r => r.lpn)), parts = [], mvs = []; let ri = 0, k = 1;
  pl.moves.forEach(mv => {
    let dest = mv.to; if (mv.isNew) { while (used.has(lpn + '-N' + k)) k++; dest = lpn + '-N' + k; used.add(dest); }
    mvs.push({ to: dest, isNew: mv.isNew, qty: mv.qty });
    let need = mv.qty;
    while (need > 1e-9 && ri < srcRows.length) {
      const r = srcRows[ri], take = Math.min(r.qty, need), snap = { ...r };
      const c = { ...r, id: uid(), qty: r2(take), lpn: dest, loc: mv.loc || r.loc, from: lpn, orig: r.orig || lpn, alloc: 0 };
      rows.push(c); r.qty = r2(r.qty - take);
      parts.push({ srcId: r.id, newId: c.id, qty: r2(take), snap, to: dest, lot: r.lot, lot2: r.lot2 });
      need = r2(need - take);
      if (r.qty <= 1e-9) { rows = rows.filter(x => x !== r); ri++; }
    }
  });
  const rec = { id: uid(), ts: Date.now(), at: new Date().toLocaleString('th-TH'), item, name: nameOf(item), wh, cap: pl.cap, lpn, before: pl.src.qty, excess: pl.excess, moves: mvs, parts };
  fixes.unshift(rec);
  log('แก้เกิน Cap', { item, lpn, lot: '', qty: pl.excess, wh }, mvs.map(m => (m.isNew ? 'LPN ใหม่ ' : 'เติม ') + m.to + ' (+' + fmt(m.qty) + ')').join(', '));
  if (!quiet) { refresh(); toast('แก้เกิน Cap แล้ว — ย้ายส่วนเกิน ' + fmt(pl.excess) + ' CS'); }
  return rec;
}
function undoFix(id, quiet) {
  const rec = fixes.find(f => f.id === id); if (!rec) return;
  for (let i = rec.parts.length - 1; i >= 0; i--) {
    const p = rec.parts[i], nr = rows.find(r => r.id === p.newId); if (!nr) continue;     // แถวที่ย้ายไปถูกตัดยอด/ลบแล้ว → ไม่คืนซ้ำ
    rows = rows.filter(r => r !== nr);
    const sr = rows.find(r => r.id === p.srcId);
    if (sr) sr.qty = r2(sr.qty + nr.qty); else rows.push({ ...p.snap, qty: nr.qty });
  }
  fixes = fixes.filter(f => f !== rec);
  log('ยกเลิกแก้เกิน Cap', { item: rec.item, lpn: rec.lpn, lot: '', qty: rec.excess, wh: rec.wh }, 'คืนส่วนเกินกลับ LPN เดิม');
  if (!quiet) { refresh(); toast('ยกเลิกการแก้เกิน Cap แล้ว'); }
}
function undoAllFixes() { const n = fixes.length; fixes.slice().forEach(f => undoFix(f.id, true)); refresh(); toast('ยกเลิกการแก้เกิน Cap ทั้งหมด ' + n + ' รายการแล้ว'); }
let fixList = [];
const planTxt = pl => pl.moves.map(m => (m.isNew ? 'เปิด LPN ใหม่' : 'เติม <b class="mono">' + esc(m.to) + '</b>') + ' <span class="chip">+' + fmt(m.qty) + '</span>').join(' · ');
function renderFix() {
  const q = $('#fq').value.toLowerCase(), fill = $('#fFill').checked;
  const over = PAL.filter(p => p.qty > p.cap + 1e-9 && (!q || (p.item + ' ' + nameOf(p.item) + ' ' + p.lpn).toLowerCase().includes(q))).sort((a, b) => CO.compare(a.item, b.item) || CO.compare(a.lpn, b.lpn));
  fixList = over.map(p => ({ p, pl: planFix(p.item, p.wh, p.lpn, fill) }));
  $('#bFixAll').disabled = !fixList.some(x => x.pl && !x.pl.blocked);
  const fpg = pageSlice(fixList, '#fq', 100, ($('#fq').value || '').trim()), foff = (HP['#fq'].page - 1) * 100;
  $('#fTb').innerHTML = fpg.map((x, i0) => { const i = i0 + foff, p = x.p, pl = x.pl; if (!pl) return '';
    return '<tr><td class="mono">' + esc(p.item) + '</td><td>' + esc(nameOf(p.item)) + '</td><td class="mono"><b>' + esc(p.lpn) + '</b></td><td>' + esc(p.loc || '—') + '</td><td class="r mono"><b>' + fmt(p.qty) + '</b></td><td class="r mono">' + fmt(pl.cap) + '</td><td class="r mono"><span class="chip bad">+' + fmt(pl.excess) + '</span></td>' +
      '<td>' + (pl.blocked ? (pl.src.alloc > 0 ? '<span class="chip bad">ติด Allocated ' + fmt(p.alloc) + '</span> <span class="sub">ต้องเคลียร์ทั้งพาเลทก่อน</span>' : '<span class="chip bad">Status/Lot Status ไม่ผ่านเงื่อนไข</span> ' + palFs(pl.src)) : planTxt(pl)) + '</td>' +
      '<td><button class="btn s p" data-fx="' + i + '"' + (pl.blocked ? ' disabled' : '') + '>แก้ไข</button></td></tr>'; }).join('') || '<tr><td colspan="9" class="sub" style="text-align:center;padding:30px">ไม่มีพาเลทที่เกิน Cap</td></tr>';
  const fq2 = ($('#fhq').value || '').trim(), fl2 = fltOf(fixes, fKey, '#fhq');
  $('#fhInfo').textContent = fq2 ? 'พบ ' + fl2.length + ' จาก ' + fixes.length + ' รายการ' : (fixes.length ? fixes.length + ' รายการ' : '');
  $('#fHist').innerHTML = pageSlice(fl2, '#fhq', 30, fq2).map(f => {
    const newL = new Set(f.moves.filter(m => m.isNew).map(m => m.to));
    return '<details class="card p-3"><summary class="cursor-pointer flex flex-wrap items-center gap-2"><span class="tg sub">▸</span><span class="chip wn">แก้เกิน Cap</span><b class="mono">' + esc(f.item) + '</b> ' + esc(f.name) + ' · LPN <b class="mono">' + esc(f.lpn) + '</b> ' + fmt(f.before) + ' → ' + fmt(f.cap) + ' <span class="chip">' + esc(f.wh) + '</span><span class="sub">' + esc(f.at) + '</span>' +
      '<button class="btn s d" style="margin-left:auto" data-fu="' + f.id + '">ยกเลิกการแก้ไข</button></summary><div class="mt-2"><div class="overflow-x-auto"><table><thead><tr><th>Lot (ERP / DLD)</th><th class="r">จำนวนที่ย้าย</th><th>ไปยัง LPN</th></tr></thead><tbody>' +
      f.parts.map(p => '<tr><td class="mono">' + esc(p.lot) + (p.lot2 ? ' / ' + esc(p.lot2) : '') + '</td><td class="r mono">' + fmt(p.qty) + '</td><td class="mono"><b>' + esc(p.to) + '</b> ' + (newL.has(p.to) ? '<span class="chip wn">LPN ใหม่</span>' : '<span class="chip">เติมพาเลทเดิม</span>') + '</td></tr>').join('') +
      '</tbody></table></div><div class="sub mt-1">ส่วนเกิน ' + fmt(f.excess) + ' CS · ' + esc(f.moves.map(m => m.to + ' (+' + fmt(m.qty) + ')').join(' · ')) + '</div></div></details>';
  }).join('') || '<div class="sub">ยังไม่มีประวัติการแก้เกิน Cap</div>';
}
/* ===================== หน้า Master Cap ===================== */
function renderCap() {
  const q = $('#cq').value.toLowerCase(), agg = {}, pr = getPrio();
  rows.forEach(r => { const a = agg[r.item] || (agg[r.item] = { item: r.item, wh: r.wh, whs: new Set() }); a.whs.add(r.wh); });
  for (const it in master) if (!agg[it] && (master[it].cap > 0 || master[it].prio > 0)) agg[it] = { item: it, wh: '', whs: new Set() };      // Master ฐานที่ยังไม่มีในสต็อกก็แสดง
  const list = Object.values(agg).filter(a => !q || (a.item + ' ' + nameOf(a.item)).toLowerCase().includes(q)).sort((a, b) => CO.compare(a.item, b.item));
  const nb = Object.values(master).filter(m => m.capSrc === 'base' && m.cap > 0).length;
  $('#capInfo').textContent = 'Master ฐานที่นำเข้า ' + nb.toLocaleString() + ' Item · แสดง ' + Math.min(list.length, 600).toLocaleString() + '/' + list.length.toLocaleString();
  $('#cb').innerHTML = list.slice(0, 600).map(a => {
    const m = master[a.item] || {}, sc = srcOf(a.item), rk = pr.byItem[a.item], okIt = Object.values(GRP).some(g => g.item === a.item) && !rk;
    const ws = [...a.whs].sort(CO.compare), man = m.man ? Object.keys(m.man).sort(CO.compare).map(k => k + ' ' + fmt(m.man[k])).join(' · ') : '', csl = Object.keys(DEF);
    return '<tr><td class="mono">' + esc(a.item) + '</td><td>' + esc(nameOf(a.item)) + '</td><td>' + (ws.length ? ws.map(w => '<span class="chip">' + esc(w) + '</span>').join(' ') : '<span class="chip">ไม่มีในสต็อก</span>') + '</td><td class="r mono">' + (ws.length > 1 ? ws.map(w => '<div><span class="sub">' + esc(w) + '</span> <b>' + fmt(capOf(a.item, w)) + '</b></div>').join('') : '<b>' + fmt(capOf(a.item, a.wh)) + '</b>') + '</td>' +
      '<td><span class="chip ' + (m.cap > 0 && m.capSrc !== 'stock' ? 'ok' : '') + '">' + esc(sc) + '</span>' + (m.capSrc === 'manual' && m.base > 0 ? '<div class="sub">ฐาน ' + fmt(m.base) + '</div>' : '') + (m.caps ? '<div class="sub">' + ['CS1', 'CS2', 'CS3'].map(k => k + ' ' + (m.caps[k] || '–')).join(' · ') + '</div>' : '') + (man ? '<div class="sub" style="color:var(--wn)">แก้เอง ' + esc(man) + '</div>' : '') + '</td>' +
      '<td>' + (rk ? '<span class="chip wn">#' + rk + '</span>' : okIt ? '<span class="chip ok">OK</span>' : '<span class="sub">—</span>') + ' <input class="inp" style="width:64px" type="number" min="0" data-p="' + esc(a.item) + '" value="' + (m.prio || '') + '" placeholder="ตั้งเอง"></td>' +
      '<td><div class="flex gap-1"><select class="inp" style="width:104px" data-cw="' + esc(a.item) + '" title="เลือกว่าจะกำหนด Cap ของ CS ไหน"><option value="">ทุก CS</option>' + csl.map(c => '<option' + (ws.includes(c) ? '' : ' style="color:var(--mu)"') + '>' + esc(c) + '</option>').join('') + '</select><input class="inp" style="width:90px" type="number" min="0" data-c="' + esc(a.item) + '" value="' + (m.cap || '') + '" placeholder="Cap"><button class="btn s p" data-cs="' + esc(a.item) + '">บันทึก</button>' +
      ((m.capSrc === 'manual' && m.base > 0) || m.man ? '<button class="btn s" data-cr="' + esc(a.item) + '" title="คืนค่า Master ฐาน">คืนค่าฐาน</button>' : '') + '</div></td></tr>';
  }).join('') || '<tr><td colspan="7" class="sub" style="text-align:center;padding:30px">ไม่มีข้อมูล</td></tr>';
}
const ALM = { item: AL.item, cap: AL.cap.concat(['capจัดเก็บcs', 'capจัดเก็บ']), cs: ['capcs1', 'capcs2', 'capcs3'], desc: AL.desc.concat(['ชื่อสินค้า', 'ชื่อ', 'desciption']), prio: ['priority', 'prio', 'ลำดับ', 'ลำดับความสำคัญ', 'ความสำคัญ', 'ลำดับทำก่อน'] };
async function importCaps(f) {                                               // ไฟล์: Item, Master Cap (+ ชื่อ, Priority) หรือ Master Cap update (Item + CAP จัดเก็บ CS + CAP CS1/CS2/CS3) · นำเข้าซ้ำได้เรื่อย ๆ: เพิ่ม/อัปเดต ไม่ลบของเดิม
  const wb = XLSX.read(await f.arrayBuffer(), { type: 'array' });
  let aoa = null, h = -1;
  for (const n of wb.SheetNames) { const a = XLSX.utils.sheet_to_json(wb.Sheets[n], { header: 1, defval: '' }), i = a.findIndex(r => r.some(c => ALM.item.includes(N(c))) && r.some(c => ALM.cap.includes(N(c)) || ALM.cs.includes(N(c)))); if (i >= 0) { aoa = a; h = i; break; } }
  if (!aoa) return toast('ต้องมีหัวคอลัมน์ Item และ Master Cap (หรือ CAP CS1 / CS2 / CS3)');
  const hn = aoa[h].map(N), ix = k => hn.findIndex(x => ALM[k].includes(x)), ci = ix('item'), cc = ix('cap'), cd = ix('desc'), cp = ix('prio'), cx = [1, 2, 3].map(i => hn.indexOf('capcs' + i));
  const num = x => { const v = parseFloat(String(x == null ? '' : x).replace(/,/g, '')); return v > 0 ? v : 0; };
  const txt = (cap, caps) => caps && Object.keys(caps).length ? ['CS1', 'CS2', 'CS3'].map(k => caps[k] ? fmt(caps[k]) : '–').join('/') : fmt(cap);
  const add = [], chg = []; let same = 0, bad = 0, withCs = 0;
  aoa.slice(h + 1).forEach(r => {
    const it = String(r[ci] == null ? '' : r[ci]).trim(); if (!it) return;
    let v = cc >= 0 ? num(r[cc]) : 0; const cs = {};
    cx.forEach((x, i) => { if (x >= 0) { const q = num(r[x]); if (q) cs['CS' + (i + 1)] = q; } });
    if (!(v > 0) && Object.keys(cs).length) v = Math.min(...Object.values(cs));        // ไม่มีช่อง CAP จัดเก็บ → ใช้ค่าต่ำสุดของ CS1-3
    if (!(v > 0)) { bad++; return; }
    const m = master[it] || (master[it] = {}), old = m.cap > 0 ? m.cap : 0, hasC = Object.keys(cs).length > 0;
    const same0 = old === v && JSON.stringify(m.caps || {}) === JSON.stringify(cs);
    if (!old) add.push(it); else if (!same0) chg.push([it, txt(old, m.caps), txt(v, hasC ? cs : null)]); else same++;
    m.cap = v; m.base = v; m.capSrc = 'base'; delete m.man;                                  // ยึดไฟล์ที่นำเข้าเป็นฐาน
    if (hasC) { m.caps = cs; withCs++; } else delete m.caps;                   // Cap แยกคลัง (CS1/CS2/CS3) ใช้ตามคลังของพาเลท
    if (cd >= 0 && String(r[cd]).trim() && !m.name) m.name = String(r[cd]).trim();
    if (cp >= 0) { const pv = parseFloat(r[cp]); if (pv > 0) m.prio = pv; }
  });
  log('นำเข้า Master Cap', { item: '', lpn: '', lot: '', qty: 0, wh: '' }, 'ใหม่ ' + add.length + ' · เปลี่ยน ' + chg.length + ' · เท่าเดิม ' + same + (withCs ? ' · แยก CS ' + withCs : '') + (bad ? ' · ข้าม ' + bad : ''));
  refresh();
  modal('นำเข้า Master Cap แล้ว', '<div>เพิ่มใหม่ <b>' + add.length + '</b> Item · อัปเดตค่า <b>' + chg.length + '</b> Item · เท่าเดิม <b>' + same + '</b>' + (withCs ? ' · มี Cap แยก CS1/CS2/CS3 <b>' + withCs + '</b> Item' : '') + (bad ? ' · ข้ามแถวที่ Cap ไม่ถูกต้อง ' + bad : '') +
    (chg.length ? '<div class="sub mt-2">ที่เปลี่ยนค่า: ' + chg.slice(0, 12).map(c => esc(c[0]) + ' ' + c[1] + '→' + c[2]).join(' · ') + (chg.length > 12 ? ' …' : '') + '</div>' : '') +
    '<div class="sub mt-2">ไฟล์ที่นำเข้าเป็นค่าฐาน — ไฟล์สต็อกที่นำเข้าทีหลังจะไม่เขียนทับ · Item ที่ไม่อยู่ในไฟล์คงเดิม · นำเข้าไฟล์ใหม่ต่อได้เรื่อย ๆ' + (withCs ? '<br>Master Cap update: ระบบใช้ Cap ตามคลังของพาเลท (CS1/CS2/CS3) · ถ้าตั้งเองในหน้านี้ ค่าที่ตั้งเองจะมาก่อน' : '') + '</div></div>', [['ปิด', 'p']]);
}

/* ===================== Export Excel ===================== */
function dl(aoa, name, sheet) {
  try { const wb = XLSX.utils.book_new(); XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(aoa), sheet); XLSX.writeFile(wb, name); }
  catch (e) { toast('ดาวน์โหลดไม่ได้ในหน้านี้ — เปิดไฟล์ในเครื่องแล้วลองใหม่'); }
}
function exportStock() {
  const v = viewRows(); if (!v.length) return toast('ไม่มีข้อมูลให้ Export');
  dl([['Item', 'Description', 'Lot', 'Lot DLD', 'Location', 'LPN', 'Case On Hand', 'Allocated', 'รวม LPN', 'Master Cap', 'ที่มา Cap', 'สถานะ Cap', 'WH', 'Status', 'Lot Status']]
    .concat(v.map(r => [r.item, nameOf(r.item, r.desc), r.lot, r.lot2, r.loc, r.lpn, r.qty, aOf(r), pm[r.item + '|' + r.lpn], capOf(r.item, r.wh), srcOf(r.item), (ST[(PMAP[r.item + '|' + r.lpn] || {}).st] || ['', ''])[1], r.wh, r.st, r.ls])), 'Stock_' + new Date().toISOString().slice(0, 10) + '.xlsx', 'Stock');
}

/* ===================== แถบเงื่อนไข + ตั้งค่า Lot Status ที่อนุญาต ===================== */
function renderRule() {
  { const nf = Object.keys(flt).filter(k => flt[k]).length, fc = $('#fpCnt'); fc.style.display = nf ? '' : 'none'; fc.textContent = nf + ' ตัวกรองใช้งาน'; }
  const n = PAL.filter(p => p.st === 'hold').length;
  const h = '<div class="rb"><span class="rbt">เงื่อนไขรวมเลท / ตัดยอด</span><span class="chip ok">Status = OK</span><span class="chip ok">Lot Status: ' + (lsAllow.map(esc).join(', ') || '—') + '</span><span class="chip ok">Allocated = 0</span><span style="flex:1"></span>' +
    (n ? '<span class="chip bad">ถูกล็อก ' + n.toLocaleString() + ' พาเลท</span>' : '') + '<button class="btn s" data-manual="1">📖 คู่มือ</button><button class="btn s" data-hidmode="1" title="พาเลทที่มี LOT ค้างตำแหน่งอื่นที่ถูกกรองซ่อน: เตือนก่อนทำ หรือ บล็อกไม่ให้รวม/ตัด">LOT ค้างตำแหน่งอื่น: ' + (hidMode === 'block' ? '🚫 บล็อก' : '⚠ เตือน') + '</button><button class="btn s" data-lsdlg="1">ตั้งค่า Lot Status</button></div>';
  $$('.ruleBar').forEach(e => { e.innerHTML = h; });
}
function lsDlg() {
  const cnt = {}; rows.forEach(r => { if (r.ls) cnt[r.ls] = (cnt[r.ls] || 0) + 1; });
  const vals = [...new Set(Object.keys(cnt).concat(lsAllow))].sort(CO.compare), d = document.createElement('dialog');
  const draw = () => { d.innerHTML = '<div class="p-4"><h3 class="font-semibold mb-1">ตั้งค่า Lot Status ที่รวมเลทได้</h3><div class="sub mb-3">ติ๊กค่าที่ “อนุญาต” · ค่าที่ไม่ติ๊กและช่องว่างจะถูกล็อก (ไม่รวมเลท/ตัดยอด/จัดชุด)</div><div class="flex flex-wrap gap-2 mb-4">' +
    (vals.map(v => '<label class="chip ' + (lsAllow.includes(v) ? 'ok' : 'bad') + '" style="cursor:pointer;padding:4px 11px"><input type="checkbox" data-v="' + esc(v) + '"' + (lsAllow.includes(v) ? ' checked' : '') + '> ' + esc(v) + ' <span class="sub">(' + (cnt[v] || 0).toLocaleString() + ')</span></label>').join('') || '<span class="sub">ยังไม่มีข้อมูล Lot Status</span>') +
    '</div><div class="flex gap-2 justify-end"><button class="btn" data-x="rst">ค่าเริ่มต้น</button><button class="btn p" data-x="ok">ตกลง</button></div></div>'; };
  d.addEventListener('change', e => { const v = e.target.dataset.v; if (v === undefined) return; lsAllow = e.target.checked ? [...new Set(lsAllow.concat(v))] : lsAllow.filter(x => x !== v); draw(); });
  d.addEventListener('click', e => { const x = e.target.closest('[data-x]'); if (!x) return;
    if (x.dataset.x === 'rst') { lsAllow = ['ACTIVE', 'GO1', 'GO2']; return draw(); }
    try { localStorage.setItem('wms_ls_allow', JSON.stringify(lsAllow)); } catch (er) {}
    d.close(); refresh(); toast('บันทึกเงื่อนไข Lot Status แล้ว'); });
  d.addEventListener('close', () => d.remove()); draw(); document.body.appendChild(d); d.showModal();
}
document.addEventListener('click', e => { if (e.target.closest('[data-lsdlg]')) lsDlg(); });
document.addEventListener('click', e => { if (!e.target.closest('[data-hidmode]')) return; hidMode = hidMode === 'block' ? 'warn' : 'block'; try { localStorage.setItem('wms_hid_mode', hidMode); } catch (er) {} refresh(); toast(hidMode === 'block' ? 'โหมดบล็อก: พาเลทที่มี LOT ค้างตำแหน่งอื่นจะรวมเลท / ตัดยอดไม่ได้' : 'โหมดเตือน: พาเลทที่มี LOT ค้างตำแหน่งอื่นจะแสดงหน้าต่างเตือนก่อนรวม / ตัด'); });
/* ===== คู่มือการใช้งาน (PDF ฝังในไฟล์ · เปิดได้แบบ Offline) ===== */
function openManual() {
  try {
    const w = window.open('manual.pdf?v=' + (APP_VER || ''), '_blank');
    if (!w) { const a = document.createElement('a'); a.href = 'manual.pdf'; a.download = 'คู่มือการใช้งาน PMS.pdf'; document.body.appendChild(a); a.click(); a.remove(); toast('เปิดแท็บใหม่ไม่ได้ — ดาวน์โหลดคู่มือแทน'); }
  } catch (err) { toast('เปิดคู่มือไม่ได้'); }
}
document.addEventListener('click', e => { if (e.target.closest('[data-manual]')) openManual(); });

/* ===================== ค้นหา / ลบประวัติ ===================== */
const logHit = (l, q) => [l.at, l.type, l.item, l.lpn, l.lot, l.wh, l.ref].join(' ').toLowerCase().includes(q);
const lqv = () => ($('#lq').value || '').trim().toLowerCase();
function renderLog() {
  const q = lqv(), all = logs.map((l, i) => [l, i]).filter(([l]) => !q || logHit(l, q));
  $('#lInfo').textContent = q ? 'พบ ' + all.length.toLocaleString() + ' จาก ' + logs.length.toLocaleString() + ' รายการ' : logs.length.toLocaleString() + ' รายการ';
  const b = $('#bLogDelF'); b.classList.toggle('hide', !(q && all.length)); b.textContent = 'ลบที่ค้นเจอ (' + all.length.toLocaleString() + ')';
  $('#lb').innerHTML = all.length ? pageSlice(all, '#lq', 50, q).map(([l, i]) => '<tr><td>' + esc(l.at) + '</td><td><span class="chip ' + (l.type === 'ลบ' || l.type === 'ตัดยอด' ? 'bad' : '') + '">' + esc(l.type) + '</span></td><td class="mono">' + esc(l.item) + '</td><td class="mono">' + esc(l.lpn) + '</td><td>' + esc(l.lot) + '</td><td class="r mono">' + fmt(l.qty) + '</td><td>' + esc(l.wh) + '</td><td>' + esc(l.ref) + '</td><td><button class="btn s d" data-ld="' + i + '">ลบ</button></td></tr>').join('')
    : '<tr><td colspan="9" class="sub" style="text-align:center;padding:30px">' + (logs.length ? 'ไม่พบรายการที่ค้นหา' : 'ยังไม่มีประวัติ') + '</td></tr>';
}
const mKey = m => [m.item, m.name, m.dest, m.wh, m.at].concat((m.src || []).map(s => typeof s === 'string' ? s : [s && s.lpn, s && s.orig, s && s.from].filter(Boolean).join(' '))).join(' ');
const cKey = c => [c.item, c.name, c.wh, c.at].concat(c.lpns || [], (c.removed || []).map(r => (r.lpn || '') + ' ' + (r.orig || ''))).join(' ');
const HP = {}, HBOX = { '#mhq': '#mHist', '#chq': '#cHist', '#fhq': '#fHist', '#lq': '#lbWrap', '#oq': '#oList', '#fq': '#fTbWrap' }, PGEL = { '#q': '#sbPg' }, HHD = { '#q': () => $('#tb').closest('table') };   // PGEL = ช่องวางแถบเลื่อนหน้าเอง · HHD = จุดที่เลื่อนกลับไปเมื่อเปลี่ยนหน้า   // หน้าปัจจุบันของประวัติแต่ละแบบ (รวมเลท / ตัดยอด / แก้เกิน Cap)
function pageSlice(list, qs, size, q) {                                  // ตัดรายการเป็นหน้า + วาดแถบเลื่อนหน้าใต้รายการ
  const st = HP[qs] || (HP[qs] = { page: 1, q: '' }); if (st.q !== q) { st.q = q; st.page = 1; }
  const pages = Math.max(1, Math.ceil(list.length / size)); st.page = Math.min(Math.max(1, st.page), pages);
  const box = HBOX[qs] && $(HBOX[qs]); let pg = PGEL[qs] ? $(PGEL[qs]) : box.nextElementSibling; if (!PGEL[qs] && (!pg || !pg.classList.contains('hpg'))) { pg = document.createElement('div'); pg.className = 'hpg'; pg.dataset.qs = qs; box.after(pg); }
  const a = (st.page - 1) * size, b = Math.min(list.length, a + size), btn = (k, t, dis, on) => '<button class="btn s' + (on ? ' p' : '') + '" data-p="' + k + '"' + (dis ? ' disabled' : '') + '>' + t + '</button>';
  let nums = ''; for (let i = Math.max(1, st.page - 2); i <= Math.min(pages, st.page + 2); i++) nums += btn(i, i, false, i === st.page);
  pg.innerHTML = pages > 1 ? btn('first', '« แรกสุด', st.page === 1) + btn('prev', '‹ ก่อนหน้า', st.page === 1) + nums + btn('next', 'ถัดไป ›', st.page === pages) + btn('last', 'ท้ายสุด »', st.page === pages) +
    '<span class="sub">รายการที่ ' + (a + 1) + '–' + b + ' จาก ' + list.length + ' · หน้า ' + st.page + '/' + pages + '</span>' : '';
  return list.slice(a, b);
}
document.addEventListener('click', e => {
  const b = e.target.closest('.hpg [data-p]'); if (!b) return;
  const qs = b.parentNode.dataset.qs, st = HP[qs], k = b.dataset.p; if (!st) return;
  st.page = k === 'first' ? 1 : k === 'prev' ? st.page - 1 : k === 'next' ? st.page + 1 : k === 'last' ? 1e9 : +k;
  render(); const hd = HHD[qs] ? HHD[qs]() : $(HBOX[qs]).previousElementSibling; if (hd) goTo(hd);                // เปลี่ยนหน้าแล้วเลื่อนกลับไปที่หัวข้อประวัติ
});
function histF(arr, key, qs, infoS, btnS, n) {                      // กรองตามคำค้น (พิมพ์รหัส Item / LPN) + ปุ่มลบที่ค้นเจอ
  const q = ($(qs).value || '').trim().toLowerCase(), out = q ? arr.filter(x => key(x).toLowerCase().includes(q)) : arr;
  $(infoS).textContent = q ? 'พบ ' + out.length + ' จาก ' + arr.length + ' รายการ' : (arr.length ? arr.length + ' รายการ' : '');
  const b = $(btnS); b.classList.toggle('hide', !(q && out.length)); b.textContent = 'ลบที่ค้นเจอ (' + out.length + ')'; b._recs = out;
  const e = $(btnS.replace('DelF', 'ExpF')); if (e) { e.classList.toggle('hide', !(q && out.length)); e.textContent = 'Export ที่ค้นเจอ (' + out.length + ')'; e._recs = out; }
  const u = $(btnS.replace('DelF', 'UndF')); if (u) { u.classList.toggle('hide', !(q && out.length)); u.textContent = 'ยกเลิกที่ค้นเจอ (' + out.length + ')'; u._recs = out; }
  return pageSlice(out, qs, n, q);
}
function delHist(kind, recs) {                                       // ลบเฉพาะตัวบันทึกประวัติ สต็อกไม่เปลี่ยน
  const lab = kind === 'merge' ? 'รวมเลท' : 'ตัดยอด', n = recs.length, items = [...new Set(recs.map(x => x.item))];
  modal('ลบประวัติการ' + lab, '<div>จะลบประวัติ <b>' + n + '</b> รายการ' + (items.length <= 5 ? ' · Item <span class="mono">' + items.map(esc).join(', ') + '</span>' : '') +
    '<br><span class="sub">ลบเฉพาะตัวบันทึก สต็อกคงเดิม · ' + (kind === 'merge' ? 'ยกเลิกการรวม (คืนสต็อก + LPN เดิม)' : 'ยกเลิกการตัดยอด (คืนสต็อก)') + 'ของรายการเหล่านี้จะทำไม่ได้อีก · ควร Export สำรองก่อน</span></div>',
    [['ยกเลิก'], ['ลบประวัติ', 'd', () => { const s = new Set(recs);
      if (kind === 'merge') { merges = merges.filter(x => !s.has(x)); if (mLast && s.has(mLast)) mLast = null; } else cuts = cuts.filter(x => !s.has(x));
      log('ล้างประวัติ', { item: items.length === 1 ? items[0] : '', lpn: '', lot: '', qty: 0, wh: '' }, 'ล้างประวัติ' + lab + ' ' + n + ' รายการ'); refresh(); toast('ลบประวัติ ' + n + ' รายการแล้ว'); }]]);
}
$('#lq').oninput = renderLog;
$('#lb').onclick = e => { const b = e.target.closest('[data-ld]'); if (!b) return; const l = logs[+b.dataset.ld]; if (!l) return; logs = logs.filter(x => x !== l); refresh(); toast('ลบประวัติ 1 รายการแล้ว'); };
$('#bLogDelF').onclick = () => { const q = lqv(), hit = logs.filter(l => logHit(l, q)); if (!q || !hit.length) return;
  modal('ลบประวัติที่ค้นเจอ', '<div>ค้นหา “<b>' + esc($('#lq').value.trim()) + '</b>” · จะลบ <b>' + hit.length.toLocaleString() + '</b> รายการ<br><span class="sub">ย้อนกลับไม่ได้</span></div>',
    [['ยกเลิก'], ['ลบ', 'd', () => { const s = new Set(hit); logs = logs.filter(x => !s.has(x)); refresh(); toast('ลบประวัติ ' + hit.length.toLocaleString() + ' รายการแล้ว'); }]]); };
$('#mhq').oninput = () => render(); $('#chq').oninput = () => render();
$('#mhDelF').onclick = () => delHist('merge', $('#mhDelF')._recs || []);
$('#chDelF').onclick = () => delHist('cut', $('#chDelF')._recs || []);
const undFound = (kind, btn) => { const r = $(btn)._recs || []; if (!r.length) return; const mg = kind === 'merge';
  modal('ยกเลิก' + (mg ? 'การรวมเลท' : 'การตัดยอด') + 'ที่ค้นเจอ', '<div>จะยกเลิก <b>' + r.length + '</b> รายการ<br><span class="sub">คืนสต็อก' + (mg ? ' + LPN / Location เดิม' : '') + 'ของทุกรายการที่ค้นเจอ · ย้อนกลับไม่ได้</span></div>',
    [['ไม่ใช่'], ['ยกเลิก ' + r.length + ' รายการ', 'd', () => { r.slice().forEach(x => (mg ? undoMerge : undoCut)(x.id, true)); refresh(); toast('ยกเลิก ' + r.length + ' รายการแล้ว'); }]]); };
$('#mhUndF').onclick = () => undFound('merge', '#mhUndF'); $('#chUndF').onclick = () => undFound('cut', '#chUndF');
$('#mhExpF').onclick = () => { const r = $('#mhExpF')._recs || []; if (r.length) exportSheets('merge', r, 'รวมเลท_ที่ค้นเจอ_' + dstamp() + '.xlsx'); };   // Export เฉพาะที่ค้นเจอ (ไม่เอาประวัติทั้งหมด)
$('#chExpF').onclick = () => { const r = $('#chExpF')._recs || []; if (r.length) exportSheets('cut', r, 'ตัดยอด_ที่ค้นเจอ_' + dstamp() + '.xlsx'); };

const fKey = f => [f.item, f.name, f.lpn, f.wh, f.at].concat((f.moves || []).map(m => m.to), (f.parts || []).map(p => p.lot)).join(' ');
const fltOf = (arr, key, qs) => { const q = ($(qs).value || '').trim().toLowerCase(); return q ? arr.filter(x => key(x).toLowerCase().includes(q)) : arr; };   // รายการที่ตรงช่องค้นหาของประวัตินั้น
const undoFound = (kind, id) => {                                // ปุ่ม “ยกเลิกที่ค้นเจอ (k)” ในกล่องยืนยัน (เมื่อมีคำค้นและค้นเจอน้อยกว่าทั้งหมด)
  const C = { merge: [merges, mKey, '#mhq', undoMerge, 'การรวมเลท'], cut: [cuts, cKey, '#chq', undoCut, 'การตัดยอด'], fix: [fixes, fKey, '#fhq', undoFix, 'การแก้เกิน Cap'] }[kind];
  const fl = fltOf(C[0], C[1], C[2]); if (fl.length === C[0].length || !fl.length) return [];
  return [['ยกเลิกที่ค้นเจอ (' + fl.length + ')', 'd', () => { fl.slice().forEach(r => C[3](r.id, true)); refresh(); toast('ยกเลิก' + C[4] + ' ' + fl.length + ' รายการแล้ว'); }]];
};

/* ===================== เลื่อนหน้าจอ: ปุ่มลัด + เลื่อนอัตโนมัติ ===================== */
const hdH = () => matchMedia('(min-width:960px)').matches ? 0 : (document.querySelector('.hd') || {}).offsetHeight || 0;   // เมนูข้างบนจอกว้างไม่บังเนื้อหา
function goTo(el) { if (!el) return; window.scrollTo({ top: Math.max(0, el.getBoundingClientRect().top + window.scrollY - hdH() - 10), behavior: 'smooth' }); }
(function () {
  const w = document.createElement('div'); w.id = 'jump';
  w.innerHTML = '<div id="jctx"></div><button class="jb jh" data-j="help" title="คีย์ลัด (กด ?)">⌨</button><button class="jb" data-j="top" title="เลื่อนขึ้นบนสุด" hidden>▲</button><button class="jb" data-j="bot" title="เลื่อนลงล่างสุด">▼</button>';
  document.body.appendChild(w);
  const card = s => () => { const e = $(s); return e && (e.closest('.card') || e); };
  const ctx = () => tab === 'mrg' ? [['ลำดับ Item', () => $('#mPrioBox')], ['พื้นที่ทำงาน', () => $('#mWork')], ['ตารางพาเลท', card('#mTb')], ['ประวัติรวมเลท', () => $('#mHistHd')], ['ประวัติตัดยอด', () => $('#cHistHd')]]
    : tab === 'stock' ? [['ตัวกรอง', () => $('#fp')], ['ตาราง', () => $('#tb')]] : [];
  let cur = '';
  const upd = () => {
    const c = ctx(), k = tab + c.length; if (k !== cur) { cur = k; $('#jctx').innerHTML = c.map((x, i) => '<button class="jc" data-c="' + i + '">' + x[0] + '</button>').join(''); }
    const y = window.scrollY, max = document.documentElement.scrollHeight - window.innerHeight;
    w.querySelector('[data-j="top"]').hidden = y < 200; w.querySelector('[data-j="bot"]').hidden = max - y < 200;
  };
  w.addEventListener('click', e => {
    const j = e.target.closest('[data-j]'), c = e.target.closest('[data-c]');
    if (j && j.dataset.j === 'help') keysHelp();
    else if (j) window.scrollTo({ top: j.dataset.j === 'top' ? 0 : document.documentElement.scrollHeight, behavior: 'smooth' });
    else if (c) { const x = ctx()[+c.dataset.c]; x && goTo(x[1]()); }
  });
  ['scroll', 'resize'].forEach(ev => window.addEventListener(ev, upd, { passive: true }));
  document.addEventListener('click', () => setTimeout(upd, 60)); upd();
})();

/* ===================== แถบความเต็มพาเลท · ถัดไปอัตโนมัติ · คีย์ลัด ===================== */
const fillCol = (q, cap) => q > cap + 1e-9 ? 'var(--bad)' : Math.abs(q - cap) < 1e-9 ? 'var(--ok)' : q / cap >= 0.7 ? 'var(--ac)' : 'var(--wn)';
const fillBar = (q, cap) => { if (!(cap > 0)) return ''; const pc = q / cap * 100;
  return '<div class="fb" title="' + fmt(q) + ' / ' + fmt(cap) + ' (' + Math.round(pc) + '%)"><div class="bar"><i style="width:' + Math.min(100, pc) + '%;background:' + fillCol(q, cap) + '"></i></div><span>' + (pc > 999 ? '>999' : Math.round(pc)) + '%</span></div>'; };
function gotoItem(key) { $('#mq').value = ''; mPick = key; renderMrg(); requestAnimationFrame(() => goTo($('#mWork'))); }
function autoNext() {                                                  // Item นี้เสร็จ (ไม่อยู่ในรายการต้องทำแล้ว) → ไป Item ถัดไปตามลำดับความสำคัญ
  if (tab !== 'mrg' || !$('#mAN').checked) return;
  const key = $('#mi').value, td = getPrio().todo;
  if (td.some(x => x.key === key)) return;                             // ยังมีงานค้างใน Item นี้ → อยู่ต่อ
  if (!td.length) return toast('ทุก Item เป็น OK แล้ว');
  gotoItem(td[0].key);
}
try { $('#mAN').checked = localStorage.getItem('wms_autonext') !== '0'; } catch (e) { $('#mAN').checked = true; }
$('#mAN').onchange = () => { try { localStorage.setItem('wms_autonext', $('#mAN').checked ? '1' : '0'); } catch (e) {} };

function undoLast() {                                                  // ยกเลิกรายการล่าสุด (รวมเลท / ตัดยอด / แก้เกิน Cap) — ต้องยืนยันก่อน
  const c = [['merge', merges[0]], ['cut', cuts[0]], ['fix', fixes[0]]].filter(x => x[1]).sort((a, b) => (b[1].ts || 0) - (a[1].ts || 0))[0];
  if (!c) return toast('ไม่มีรายการให้ยกเลิก');
  const [k, rec] = c, lab = { merge: 'การรวมเลท', cut: 'การตัดยอด', fix: 'การแก้เกิน Cap' }[k];
  modal('ยกเลิก' + lab + 'ล่าสุด?', '<div>Item <b class="mono">' + esc(rec.item || '—') + '</b> · ' + esc(rec.at || '') + '<br><span class="sub">คืนสต็อกกลับเป็นก่อนทำรายการนี้</span></div>',
    [['ไม่ยกเลิก'], ['ยกเลิกรายการ', 'd', () => (k === 'merge' ? undoMerge : k === 'cut' ? undoCut : undoFix)(rec.id)]]);
}
function keysHelp() {
  const R = [['/', 'โฟกัสช่องค้นหาของหน้านี้'], ['1 – 7', 'สลับแท็บ (สต็อก · จัดชุด · รวมเลท · แก้เกิน Cap · Master Cap · ประวัติ · สรุปประจำวัน)'], ['N / P', 'แท็บรวมเลท: Item ถัดไป / ก่อนหน้า'], ['A', 'แท็บรวมเลท: ให้โปรแกรมหาชุดที่ตรง Cap'], ['X', 'แท็บรวมเลท: ล้างที่เลือก'], ['Ctrl + Z', 'ยกเลิกรายการล่าสุด (มีให้ยืนยันก่อน)'], ['Alt + K', 'ค้นหาคำสั่งด่วน (สลับแท็บ · นำเข้า · Export · ปรับแต่ง) ใช้ได้แม้กำลังพิมพ์'], ['Esc', 'ออกจากช่องพิมพ์ / ปิดหน้าต่าง'], ['?', 'แสดงรายการนี้'], ['F1', 'เปิดคู่มือการใช้งาน']];
  modal('คีย์ลัด', '<table style="width:100%">' + R.map(([k, d]) => '<tr><td style="white-space:nowrap;padding:4px 14px 4px 0"><kbd class="kbd">' + k + '</kbd></td><td>' + d + '</td></tr>').join('') + '</table><div class="sub mt-2">ไม่ทำงานขณะพิมพ์ในช่อง หรือเมื่อมีหน้าต่างเปิดอยู่ · ไม่มีคีย์ลัดสั่งรวมเลท/ตัดยอดโดยตรง เพื่อกันกดพลาด</div>', [['ปิด', 'p']]);
}
document.addEventListener('keydown', e => {
  const el = e.target, typing = !!el && (/^(INPUT|TEXTAREA|SELECT)$/.test(el.tagName) || el.isContentEditable);
  if (e.key === 'F1') { e.preventDefault(); return openManual(); }
  if (e.key === 'Escape') { if (typing && el.blur) el.blur(); return; }
  if ((e.ctrlKey || e.metaKey) && !e.altKey && String(e.key).toLowerCase() === 'z') { if (typing || document.querySelector('dialog[open]')) return; e.preventDefault(); return undoLast(); }
  if (e.ctrlKey || e.metaKey || e.altKey || typing || document.querySelector('dialog[open]')) return;
  const k = e.key;
  if (k === '/') { e.preventDefault(); const s = { stock: '#q', mrg: '#mq', fix: '#fq', log: '#lq' }[tab], x = s && $(s); if (x) x.focus(); }
  else if (k === '?') keysHelp();
  else if (/^[1-7]$/.test(k)) setTab(['stock', 'opt', 'mrg', 'fix', 'cap', 'log', 'sum'][+k - 1]);
  else if (tab === 'mrg') {
    const q = k.toLowerCase();
    if (q === 'n' || q === 'p') { const td = getPrio().todo; if (!td.length) return toast('ทุก Item เป็น OK แล้ว');
      const i = td.findIndex(x => x.key === $('#mi').value); gotoItem(td[q === 'n' ? (i + 1) % td.length : (i < 0 ? td.length - 1 : (i - 1 + td.length) % td.length)].key); }
    else if (q === 'a') $('#bMAuto').click();
    else if (q === 'x') $('#bMClr').click();
  }
});

/* ===================== เหตุการณ์ (Event Wiring) ===================== */
$('#bImp').onclick = () => $('#fIn').click();
$('#fIn').onchange = async e => {
  const f = e.target.files[0]; e.target.value = ''; if (!f) return;
  try { const p = await readFile(f);
    if (rows.length) modal('มีสต็อกเดิมอยู่', 'ไฟล์นี้มี ' + p.out.length.toLocaleString() + ' แถว · ต้องการทำอย่างไร?', [['ยกเลิก'], ['เพิ่มต่อท้าย', '', () => applyImport(p, false)], ['แทนที่ทั้งหมด', 'p', () => applyImport(p, true)]]);
    else applyImport(p, true);
  } catch (err) { toast(err.message || 'อ่านไฟล์ไม่ได้'); }
};
$('#bExp').onclick = exportStock;

/* ===== ล้างข้อมูลเพื่อนำเข้าชุดใหม่ ===== */
function clearData(thenImport, o) {
  const n = rows.length;
  rows = []; merges = []; cuts = []; fixes = []; mLast = null; mSel.clear(); mDest = ''; pm = {}; limit = 200;       // ล้างสต็อก + ประวัติรวมเลท (ผูกกับแถวเดิม)
  if (o.logs) logs = [];
  if (o.caps) master = {};
  else { const k = {}; for (const i in master) { const m = master[i]; if (m.cap > 0 || m.prio > 0) k[i] = { cap: m.cap, caps: m.caps, man: m.man, capSrc: m.capSrc, base: m.base, prio: m.prio, name: m.name }; } master = k; }   // เก็บ Master Cap ฐาน / ที่กำหนดเอง / ลำดับความสำคัญ
  log('ล้างข้อมูล', { item: '', lpn: '', lot: '', qty: 0, wh: '' }, 'ล้างสต็อก ' + n.toLocaleString() + ' แถว');
  refresh(); toast('ล้างข้อมูลแล้ว');
  if (thenImport) $('#fIn').click();
}
$('#bClr').onclick = () => {
  if (!rows.length && !merges.length && !logs.length) return toast('ยังไม่มีข้อมูลให้ล้าง');
  const o = { logs: false, caps: false };
  modal('ล้างข้อมูล', '<div>จะลบสต็อกทั้งหมด <b>' + rows.length.toLocaleString() + '</b> แถว (' + Object.keys(pm).length.toLocaleString() + ' พาเลท) และประวัติการรวมเลท ' + merges.length + ' รายการ<br><span class="sub">ลบแล้วย้อนกลับไม่ได้ — ควร Export สำรองก่อน</span></div>' +
    '<label class="flex items-center gap-1 mt-2"><input type="checkbox" data-co="caps"> ล้าง Master Cap ที่กำหนดเองด้วย (ปกติเก็บไว้)</label>' +
    '<label class="flex items-center gap-1 mt-1"><input type="checkbox" data-co="logs"> ล้างประวัติการทำรายการด้วย</label>',
    [['ยกเลิก'], ['ล้างอย่างเดียว', 'd', () => clearData(false, o)], ['ล้างแล้วนำเข้าไฟล์ใหม่', 'p', () => clearData(true, o)]]);
  document.body.lastElementChild.querySelectorAll('[data-co]').forEach(c => c.onchange = () => { o[c.dataset.co] = c.checked; });
};
$('#bCapIn').onclick = () => $('#fCap').click();
$('#fCap').onchange = e => { const f = e.target.files[0]; e.target.value = ''; if (f) importCaps(f).catch(() => toast('อ่านไฟล์ไม่ได้')); };
$('#bCapOut').onclick = () => {
  const seen = {}; rows.forEach(r => seen[r.item] = r.wh); for (const i in master) if (!(i in seen) && (master[i].cap > 0 || master[i].prio > 0)) seen[i] = '';
  dl([['Item', 'ชื่อสินค้า', 'Master Cap', 'Cap ที่ใช้', 'ที่มา', 'ลำดับความสำคัญ', 'Master ฐาน', 'CAP CS1', 'CAP CS2', 'CAP CS3']].concat(Object.keys(seen).sort(CO.compare).map(i => { const m = master[i] || {}; return [i, nameOf(i), m.cap || '', capOf(i, seen[i]), srcOf(i), m.prio || '', m.base || '', (m.man || {}).CS1 || (m.caps || {}).CS1 || '', (m.man || {}).CS2 || (m.caps || {}).CS2 || '', (m.man || {}).CS3 || (m.caps || {}).CS3 || '']; })), 'MasterCap.xlsx', 'Master Cap');
};
$('#bLogClr').onclick = () => modal('ล้างประวัติ', 'ลบประวัติทั้งหมด?', [['ยกเลิก'], ['ล้าง', 'd', () => { logs = []; refresh(); }]]);
$('#bReset').onclick = () => { for (const k in flt) flt[k] = ''; $$('[data-f]').forEach(i => i.value = ''); $('#q').value = ''; $('#fWh').value = ''; limit = 200; render(); };
$('#q').oninput = e => { flt.q = e.target.value; limit = 200; render(); };
$('#fWh').onchange = e => { flt.wh = e.target.value; $('#cWh').value = flt.wh; limit = 200; render(); };
$$('[data-f]').forEach(i => i.addEventListener('input', () => { flt[i.dataset.f] = i.value; if (i.dataset.f === 'wh') $('#fWh').value = i.value; limit = 200; render(); }));
$('#hSort').onclick = e => { const k = e.target.closest('[data-s]'); if (!k || !k.dataset.s || k.dataset.s === 'pt') return; sortD = sortK === k.dataset.s ? -sortD : 1; sortK = k.dataset.s; render(); };
$('#tb').onclick = e => {
  const d = e.target.closest('[data-d]'), o = e.target.closest('[data-o]');
  if (d) delRow(d.dataset.d);
  if (o) { $('#oq').value = o.dataset.o; setTab('opt'); }
  const g = e.target.closest('[data-g]'); if (g) { const gg = g.dataset.g; $('#mq').value = gg.slice(0, gg.lastIndexOf('|')); mPick = gg; setTab('mrg'); }
};
$('#oq').oninput = renderOpt; $('#om').onchange = renderOpt;
/* รวมเลท: เหตุการณ์ */
$('#mpq').oninput = renderPrio; $('#mq').oninput = renderMrg; $('#mi').onchange = renderMrg;
$('#mTb').onchange = e => {
  const c = e.target.closest('[data-m]'), d = e.target.closest('[data-md]');
  if (c) { if (c.checked) mSel.add(c.dataset.m); else mSel.delete(c.dataset.m); }
  if (d) mDest = d.dataset.md;
  renderMrg();
};
/* ล้างประวัติ: เลือกล้างทีละรายการ หรือล้างทั้งหมด (ลบแค่ตัวบันทึก ไม่แตะสต็อก) */
function clearHistDlg(kind) {
  const C = {
    merge: { key: mKey, lab: 'รวมเลท', get: () => merges, set: v => { merges = v; }, line: r => '<b class="mono">' + esc(r.dest) + '</b> ← ' + r.src.length + ' LPN', sum: r => fmt(r.total) + ' / ' + fmt(r.cap), lpn: r => r.dest, qty: r => r.total, warn: 'ล้างแล้วจะยกเลิกการรวม (คืนสต็อก + LPN เดิม) ของรายการนั้นไม่ได้อีก' },
    cut: { key: cKey, lab: 'ตัดยอด', get: () => cuts, set: v => { cuts = v; }, line: r => '<span class="chip bad">ตัดยอด</span> ' + byOrig(r.removed).length + ' LPN เดิม', sum: r => fmt(r.total) + ' / ' + fmt(r.cap), lpn: r => r.lpns.join(', '), qty: r => r.total, warn: 'ล้างแล้วจะยกเลิกการตัดยอด (คืนสต็อก) ของรายการนั้นไม่ได้อีก' },
    fix: { key: fKey, lab: 'แก้เกิน Cap', get: () => fixes, set: v => { fixes = v; }, line: r => '<span class="chip wn">แก้เกิน Cap</span> LPN <b class="mono">' + esc(r.lpn) + '</b>', sum: r => fmt(r.before) + ' → ' + fmt(r.cap), lpn: r => r.lpn, qty: r => r.excess, warn: 'ล้างแล้วจะยกเลิกการแก้เกิน Cap ของรายการนั้นไม่ได้อีก' }
  }[kind], lab = C.lab;
  if (!C.get().length) return toast('ยังไม่มีประวัติการ' + lab + 'ให้ล้าง');
  const d = document.createElement('dialog'); d.style.width = 'min(720px,96vw)'; d.style.maxHeight = '90vh'; d.style.overflow = 'auto';
  let fq = '';
  const view = () => {
    const all = C.get(), L = fq ? all.filter(r => C.key(r).toLowerCase().includes(fq)) : all, had = d.querySelector('[data-fq]') === document.activeElement;
    d.innerHTML = '<div class="p-4"><h3 class="font-semibold mb-1">ล้างประวัติการ' + lab + '</h3>' +
      '<div class="sub mb-3">ลบเฉพาะตัวบันทึก <b>สต็อกไม่เปลี่ยน</b> · ' + C.warn + ' · ควร Export สำรองก่อน</div>' +
      '<div class="flex flex-wrap gap-2 mb-3"><input class="inp" style="max-width:260px" data-fq placeholder="ค้นหา Item / ชื่อ / LPN" value="' + esc(fq) + '"><span class="sub" style="align-self:center">' + (fq ? 'พบ ' + L.length + ' จาก ' + all.length : all.length + ' รายการ') + '</span><button class="btn d" data-a="all"' + (L.length ? '' : ' disabled') + '>' + (fq ? 'ล้างที่ค้นเจอ (' : 'ล้างทั้งหมด (') + L.length + ' รายการ)</button><div class="flex-1"></div><button class="btn" data-a="close">ปิด</button></div>' +
      '<div class="grid gap-2">' + (L.map((r, i) => '<div class="card p-2 flex flex-wrap items-center gap-2"><div class="flex-1" style="min-width:220px">' + C.line(r) +
        ' · <span class="mono">' + esc(r.item) + '</span> ' + esc(r.name) + ' · ' + C.sum(r) + ' <span class="chip">' + esc(r.wh) + '</span> <span class="sub">' + esc(r.at) + '</span></div>' +
        '<button class="btn s d" data-one="' + all.indexOf(r) + '">ล้างรายการนี้</button></div>').join('') || '<div class="sub" style="text-align:center;padding:20px">' + (fq ? 'ไม่พบรายการที่ค้นหา' : 'ไม่มีประวัติเหลือแล้ว') + '</div>') + '</div></div>';
    if (had) { const i2 = d.querySelector('[data-fq]'); i2.focus(); i2.setSelectionRange(i2.value.length, i2.value.length); }
  };
  d.addEventListener('input', e => { if (e.target.hasAttribute('data-fq')) { fq = e.target.value.trim().toLowerCase(); view(); } });
  d.addEventListener('click', e => {
    const b = e.target.closest('button'); if (!b) return;
    if (b.dataset.a === 'close') return d.close();
    if (b.dataset.one !== undefined) {                              // ล้างทีละรายการ
      const rec = C.get()[+b.dataset.one]; if (!rec) return;
      C.set(C.get().filter(m => m !== rec)); if (kind === 'merge' && mLast === rec) mLast = null;
      log('ล้างประวัติ', { item: rec.item, lpn: C.lpn(rec), lot: '', qty: C.qty(rec), wh: rec.wh }, 'ล้างประวัติ' + lab + ' 1 รายการ');
      refresh(); toast('ล้างประวัติ 1 รายการแล้ว'); return view();
    }
    if (b.dataset.a === 'all') {                                    // ล้างทั้งหมด (ยืนยันอีกครั้ง)
      const tgt = fq ? C.get().filter(r => C.key(r).toLowerCase().includes(fq)) : C.get().slice(), n = tgt.length;
      modal('ล้างประวัติการ' + lab + (fq ? 'ที่ค้นเจอ' : 'ทั้งหมด'), '<div>จะลบประวัติ <b>' + n + '</b> รายการ<br><span class="sub">สต็อกคงเดิม · ย้อนกลับไม่ได้ — ควร Export สำรองก่อน</span></div>',
        [['ยกเลิก'], [fq ? 'ล้างที่ค้นเจอ' : 'ล้างทั้งหมด', 'd', () => { C.set(C.get().filter(r => !tgt.includes(r))); if (kind === 'merge' && tgt.includes(mLast)) mLast = null; log('ล้างประวัติ', { item: '', lpn: '', lot: '', qty: 0, wh: '' }, 'ล้างประวัติ' + lab + ' ' + n + ' รายการ'); refresh(); toast('ล้างประวัติการ' + lab + 'แล้ว'); d.close(); }]]);
    }
  });
  d.addEventListener('close', () => d.remove());
  view(); document.body.appendChild(d); d.showModal();
}
$('#bMHClr').onclick = () => clearHistDlg('merge');
$('#bCHClr').onclick = () => clearHistDlg('cut');
$('#bFHClr').onclick = () => clearHistDlg('fix');
$('#bCHAll').onclick = exportCutAll; $('#bMHAll').onclick = exportMergeAll;
$('#bMClr').onclick = () => { mSel.clear(); mDest = ''; renderMrg(); };
$('#bMAuto').onclick = () => mAuto('cnt');
$('#bMAutoB').onclick = () => mAuto('desc');
$('#bMrg').onclick = () => {
  const { item, wh } = mCur(), ch = mPallets(item, wh).filter(p => mSel.has(p.lpn)); if (ch.length < 2 || ch.some(p => !mOk(p))) return;
  const tot = r2(ch.reduce((a, p) => a + p.qty, 0)), cap = capOf(item, ch[0].wh);
  modal('ยืนยันการรวมเลท', '<div>รวมเข้า LPN <b>' + esc(mDest) + '</b><br>' + ch.map(p => '<span class="mono">' + esc(p.lpn) + '</span> (' + fmt(p.qty) + ' CS)').join(' + ') + ' = <b>' + fmt(tot) + '</b> / Cap ' + fmt(cap) +
    '<br>ยอดหลังรวม: ' + (Math.abs(tot - cap) < 1e-9 ? '<span class="chip ok">เต็ม Cap พอดี</span>' : '<span class="chip wn">น้อยกว่า Cap · ขาดอีก ' + fmt(cap - tot) + '</span>') +
    '<br><span class="sub">รวมเสร็จแล้วยอดรวมจะถูกนำออกจากสต็อกทันที (ไม่ต้องตัดยอดซ้ำ) · ยกเลิกได้จากประวัติการรวมเลท (คืนสต็อก)</span>' + hidHtml(ch) + '</div>', [['ยกเลิก'], ['ยืนยันรวมเลท', 'p', doMerge]]);
};
$('#bMCut').onclick = () => {
  const { item, wh } = mCur(), ch = mPallets(item, wh).filter(p => mSel.has(p.lpn)); if (!ch.length) return;
  cutPrompt(item, wh, ch.flatMap(p => p.rows), ch);
};
$('#mRes').onclick = e => {
  const b = e.target.closest('[data-cl]'); if (!b || !mLast) return;
  cutPrompt(mLast.item, mLast.wh, rows.filter(r => r.item === mLast.item && r.wh === mLast.wh && r.lpn === mLast.dest));
};
$('#cHist').onclick = e => {
  const dl = e.target.closest('[data-cdel]'); if (dl) { e.preventDefault(); const c = cuts.find(x => String(x.id) === dl.dataset.cdel); if (c) delHist('cut', [c]); return; }
  const u = e.target.closest('[data-cu]'), x = e.target.closest('[data-ce]');
  if (u) {
    e.preventDefault();                                           // ปุ่มอยู่ในแถวสรุป: กดแล้วไม่ต้องขยาย/ยุบรายการ
    const id = u.dataset.cu, n = cuts.length;
    modal('ยกเลิกการตัดยอด', '<div>คืนสต็อกที่ตัดไว้กลับเข้าระบบ — เลือกว่าจะยกเลิก<b>เฉพาะรายการนี้</b> หรือ<b>ทั้งหมด ' + n + ' รายการ</b></div>',
      [['ไม่ใช่'], ['ยกเลิกเฉพาะรายการนี้', 'd', () => undoCut(id)]].concat(undoFound('cut'), n > 1 ? [['ยกเลิกทั้งหมด (' + n + ')', 'd', undoAllCuts]] : []));
  }
  if (x) exportCut(x.dataset.ce);
};
$('#mHist').onclick = e => {
  const dl = e.target.closest('[data-mdel]'); if (dl) { e.preventDefault(); const m = merges.find(x => String(x.id) === dl.dataset.mdel); if (m) delHist('merge', [m]); return; }
  const u = e.target.closest('[data-mu]'), x = e.target.closest('[data-me]');
  if (u) {
    const id = u.dataset.mu, n = merges.length;
    modal('ยกเลิกการรวมเลท', '<div>คืนสต็อกกลับไปยัง LPN และ Location เดิม — เลือกว่าจะยกเลิก<b>เฉพาะรายการนี้</b> หรือ<b>ทั้งหมด ' + n + ' รายการ</b></div>',
      [['ไม่ใช่'], ['ยกเลิกเฉพาะรายการนี้', 'd', () => undoMerge(id)]].concat(undoFound('merge'), n > 1 ? [['ยกเลิกทั้งหมด (' + n + ')', 'd', undoAllMerges]] : []));
  }
  if (x) exportMerge(x.dataset.me);
}; $('#cq').oninput = renderCap;
$('#cb').onchange = e => {                                                    // เปลี่ยน CS ที่จะกำหนด → ช่อง Cap แสดงค่าของ CS นั้น
  const sel = e.target.closest('[data-cw]'); if (!sel) return;
  const it = sel.dataset.cw, inp = $('#cb').querySelector('[data-c="' + CSS.escape(it) + '"]'), m = master[it] || {};
  inp.value = sel.value ? ((m.man || {})[sel.value] || '') : (m.cap || '');
  inp.placeholder = sel.value ? 'ใช้อยู่ ' + fmt(capOf(it, sel.value)) : 'Cap';
  inp.focus();
};
$('#cb').onclick = e => {
  const b = e.target.closest('[data-cs]'), rb = e.target.closest('[data-cr]');
  if (rb) { const m = master[rb.dataset.cr]; if (m) { delete m.man; if (m.capSrc === 'manual' && m.base > 0) { m.cap = m.base; m.capSrc = 'base'; } refresh(); toast('คืนค่า Master ฐานแล้ว'); } return; }
  if (!b) return;
  const it = b.dataset.cs, inp = $('#cb').querySelector('[data-c="' + CSS.escape(it) + '"]'), pin = $('#cb').querySelector('[data-p="' + CSS.escape(it) + '"]'), v = parseFloat(inp.value), pv = parseFloat(pin.value);
  const m = master[it] || (master[it] = {}), sel = $('#cb').querySelector('[data-cw="' + CSS.escape(it) + '"]'), cw = sel ? sel.value : '';
  if (cw) {                                                                   // กำหนด Cap เฉพาะ CS ที่เลือก (ไม่กระทบ CS อื่น)
    if (v > 0) { (m.man || (m.man = {}))[cw] = v; } else if (m.man) { delete m.man[cw]; if (!Object.keys(m.man).length) delete m.man; }
    if (pv > 0) m.prio = pv; else delete m.prio;
    refresh(); toast(v > 0 ? 'บันทึก Cap ของ ' + cw + ' = ' + fmt(v) + ' แล้ว' : 'ล้าง Cap ที่แก้เองของ ' + cw + ' แล้ว'); return;
  }
  if (v > 0) { if (m.cap !== v) { m.cap = v; m.capSrc = m.base === v ? 'base' : 'manual'; } }
  else if (m.base > 0) { m.cap = m.base; m.capSrc = 'base'; }                // เว้นว่าง = กลับไปใช้ค่าฐาน (ถ้ามี) ไม่งั้น Pack / ค่าเริ่มต้น
  else { delete m.cap; delete m.capSrc; }
  if (pv > 0) m.prio = pv; else delete m.prio;
  refresh(); toast('บันทึกแล้ว');
};
/* ลำดับ Item ที่ควรทำก่อน */
$('#mTopBox').addEventListener('click', e => {
  const t = e.target.closest('[data-tw]'); if (t) { topWh = t.dataset.tw; renderTop(); return; }
  const g = e.target.closest('[data-go]'); if (g) { $('#mq').value = ''; mPick = g.dataset.go; renderMrg(); requestAnimationFrame(() => goTo($('#mWork'))); }
});
$('#mPrioBox').addEventListener('click', e => { const g = e.target.closest('[data-go]'); if (g) { $('#mq').value = ''; mPick = g.dataset.go; renderMrg(); requestAnimationFrame(() => goTo($('#mWork'))); } });
$('#bNext').onclick = () => {
  const t = getPrio().todo; if (!t.length) return toast('ทุก Item เป็น OK แล้ว');
  const i = t.findIndex(x => x.key === $('#mi').value), nx = t[(i + 1) % t.length]; $('#mq').value = ''; mPick = nx.key; renderMrg(); requestAnimationFrame(() => goTo($('#mWork')));
};
/* แก้เกิน Cap */
$('#fq').oninput = renderFix; $('#fhq').oninput = renderFix; $('#fFill').onchange = renderFix;
$('#fTb').onclick = e => {
  const b = e.target.closest('[data-fx]'); if (!b) return; const x = fixList[+b.dataset.fx]; if (!x || !x.pl || x.pl.blocked) return;
  const { p, pl } = x, fill = $('#fFill').checked;
  modal('ยืนยันแก้เกิน Cap', '<div>Item <b class="mono">' + esc(p.item) + '</b> · LPN <b class="mono">' + esc(p.lpn) + '</b> ' + fmt(p.qty) + ' → <b>' + fmt(pl.cap) + '</b> (ส่วนเกิน ' + fmt(pl.excess) + ' CS)<br>' + planTxt(pl) + '<br><span class="sub">ดึงจากล็อตใหม่สุดก่อน · ยกเลิกได้จากประวัติ</span></div>',
    [['ยกเลิก'], ['ยืนยันแก้ไข', 'p', () => applyFix(p.item, p.wh, p.lpn, fill)]]);
};
$('#bFixAll').onclick = () => {
  const todo = fixList.filter(x => x.pl && !x.pl.blocked), fill = $('#fFill').checked; if (!todo.length) return;
  const ex = r2(todo.reduce((a, x) => a + x.pl.excess, 0)), skip = fixList.length - todo.length;
  modal('ยืนยันแก้เกิน Cap ทั้งหมด', '<div>แก้ <b>' + todo.length + '</b> พาเลท · ย้ายส่วนเกินรวม <b>' + fmt(ex) + '</b> CS' + (fill ? ' (เติมพาเลทอื่นก่อน แล้วเปิด LPN ใหม่)' : ' (เปิด LPN ใหม่ทั้งหมด)') + (skip ? '<br><span class="sub">ข้าม ' + skip + ' พาเลทที่ติด Allocated</span>' : '') + '<br><span class="sub">ยกเลิกทีละรายการได้จากประวัติ</span></div>',
    [['ยกเลิก'], ['ยืนยัน', 'p', () => { let n = 0; todo.forEach(x => { if (applyFix(x.p.item, x.p.wh, x.p.lpn, fill, true)) n++; }); refresh(); toast('แก้เกิน Cap ' + n + ' พาเลทเรียบร้อย'); }]]);
};
$('#fHist').onclick = e => {
  const u = e.target.closest('[data-fu]'); if (!u) return; e.preventDefault();
  const id = u.dataset.fu, n = fixes.length;
  modal('ยกเลิกการแก้เกิน Cap', '<div>คืนส่วนเกินกลับ LPN เดิม — เลือกว่าจะยกเลิก<b>เฉพาะรายการนี้</b> หรือ<b>ทั้งหมด ' + n + ' รายการ</b></div>',
    [['ไม่ใช่'], ['ยกเลิกเฉพาะรายการนี้', 'd', () => undoFix(id)]].concat(undoFound('fix'), n > 1 ? [['ยกเลิกทั้งหมด (' + n + ')', 'd', undoAllFixes]] : []));
};

/* ===================== สรุปประจำวัน ===================== */
const ymd = d => d.getFullYear() + '-' + String(d.getMonth() + 1).padStart(2, '0') + '-' + String(d.getDate()).padStart(2, '0');
function sumCalc() {
  if (!sDay) sDay = ymd(new Date());
  const [y, m, d] = sDay.split('-').map(Number), t = y * 10000 + m * 100 + d, wh = $('#sWh').value, inD = r => recDM(r).t === t && (!wh || r.wh === wh);
  const M = merges.filter(inD), C = cuts.filter(inD), F = fixes.filter(inD), blank = () => ({ sets: 0, rel: 0, mctn: 0, cuts: 0, cctn: 0, fix: 0 }), cs = {}, it = {}, tot = blank();
  const add = (rec, fn) => { const a = cs[rec.wh] || (cs[rec.wh] = blank()), k = rec.item + '|' + rec.wh, b = it[k] || (it[k] = Object.assign(blank(), { item: rec.item, name: rec.name || nameOf(rec.item), wh: rec.wh })); [a, b, tot].forEach(fn); };
  M.forEach(r => add(r, o => { o.sets++; o.rel += r.src.length; o.mctn = r2(o.mctn + (r.removed ? r.total : 0)); }));
  C.forEach(r => add(r, o => { o.cuts++; o.cctn = r2(o.cctn + r.total); }));
  F.forEach(r => add(r, o => { o.fix++; }));
  return { y, m, d, wh, cs, it, tot, n: M.length + C.length + F.length };
}
function renderSum() {
  const whs = [...new Set(rows.map(r => r.wh).concat(merges.map(r => r.wh), cuts.map(r => r.wh)))].sort(CO.compare), cur = $('#sWh').value;
  $('#sWh').innerHTML = '<option value="">ทุกคลัง</option>' + whs.map(w => '<option' + (w === cur ? ' selected' : '') + '>' + esc(w) + '</option>').join('');
  const S = sumCalc(), T = S.tot; $('#sDate').value = sDay;
  $('#sTit').textContent = 'สรุปประจำวันที่ ' + S.d + '/' + S.m + '/' + (S.y + 543) + (S.wh ? ' · ' + S.wh : '');
  const tile = (l, v, u, sub, cls) => '<div class="card p-3' + (cls || '') + '"><div class="sub">' + l + '</div><div class="text-xl font-semibold mono">' + v + (u ? '<span class="u">' + u + '</span>' : '') + '</div>' + (sub ? '<div class="sub">' + sub + '</div>' : '') + '</div>';
  $('#sKpi').innerHTML = tile('รวมเลท', T.sets, 'ชุด', 'ปล่อย ' + T.rel + ' · เก็บ ' + T.sets + ' พาเลท') + tile('ได้พื้นที่คืน', T.rel - T.sets, 'พาเลท', 'ปล่อย − เก็บ', T.rel - T.sets > 0 ? ' kpi-ok' : '') +
    tile('ยอดนำออกจากสต็อก', fmt(T.mctn + T.cctn), 'CTN', 'รวมเลท ' + fmt(T.mctn) + ' · ตัดยอด ' + fmt(T.cctn)) + tile('ตัดยอด', T.cuts, 'ครั้ง', fmt(T.cctn) + ' CTN') + tile('แก้เกิน Cap', T.fix, 'ครั้ง');
  const tb = (head, body, empty) => body.length ? '<table><thead><tr>' + head.map(h => '<th' + (h[1] ? ' class="r"' : '') + '>' + h[0] + '</th>').join('') + '</tr></thead><tbody>' + body.join('') + '</tbody></table>' : '<div class="sub">' + empty + '</div>',
    td = (v, r) => '<td' + (r ? ' class="r mono"' : '') + '>' + v + '</td>', z = v => v || '<span class="sub">—</span>', empty = 'ยังไม่มีการรวมเลท / ตัดยอด / แก้เกิน Cap ในวันที่เลือก';
  const H = [['ชุด', 1], ['ปล่อย', 1], ['เก็บ', 1], ['ได้คืน', 1], ['ยอดรวมเลท (CTN)', 1], ['ตัดยอด (ครั้ง)', 1], ['ตัดยอด (CTN)', 1], ['แก้เกิน Cap', 1]];
  const vals = o => td(z(o.sets), 1) + td(z(o.rel), 1) + td(z(o.sets), 1) + td(z(o.rel - o.sets), 1) + td(z(o.mctn ? fmt(o.mctn) : 0), 1) + td(z(o.cuts), 1) + td(z(o.cctn ? fmt(o.cctn) : 0), 1) + td(z(o.fix), 1);
  const wk = Object.keys(S.cs).sort(CO.compare);
  $('#sCs').innerHTML = tb([['CS']].concat(H), wk.map(w => '<tr><td><b>' + esc(w) + '</b></td>' + vals(S.cs[w]) + '</tr>').concat(wk.length > 1 ? ['<tr><td><b>รวม</b></td>' + vals(T).replace(/<td/g, '<td style="font-weight:600"') + '</tr>'] : []), empty);
  const ik = Object.keys(S.it).sort((a, b) => S.it[b].sets - S.it[a].sets || S.it[b].mctn - S.it[a].mctn || CO.compare(a, b));
  $('#sItem').innerHTML = tb([['Item'], ['CS']].concat(H), ik.map(k => { const o = S.it[k]; return '<tr><td><span class="mono"><b>' + esc(o.item) + '</b></span> ' + esc(o.name) + '</td><td>' + esc(o.wh) + '</td>' + vals(o) + '</tr>'; }), empty);
  const pr = getPrio(), cw = [...new Set(PAL.map(p => p.wh))].sort(CO.compare);
  $('#sTodo').innerHTML = tb([['CS'], ['พาเลทในสต็อก', 1], ['Item รอดำเนินการ', 1], ['รวมแล้วว่างได้อีก (พาเลท)', 1], ['ติด Allocated (พาเลท)', 1], ['เกิน Cap (พาเลท)', 1]],
    cw.map(w => { const l = pr.todo.filter(x => x.wh === w); return '<tr><td><b>' + esc(w) + '</b></td>' + td(PAL.filter(p => p.wh === w).length, 1) + td(z(l.length), 1) + td(z(l.reduce((a, x) => a + x.freed, 0)), 1) + td(z(l.reduce((a, x) => a + x.held, 0)), 1) + td(z(l.reduce((a, x) => a + x.over, 0)), 1) + '</tr>'; }), 'ยังไม่มีข้อมูลสต็อก');
}
function sumExport() {
  const S = sumCalc(), T = S.tot, th = S.d + '/' + S.m + '/' + (S.y + 543), line = o => [o.sets, o.rel, o.sets, o.rel - o.sets, o.mctn, o.cuts, o.cctn, o.fix], head = ['ชุด', 'ปล่อย', 'เก็บ', 'ได้คืน', 'ยอดรวมเลท (CTN)', 'ตัดยอด (ครั้ง)', 'ตัดยอด (CTN)', 'แก้เกิน Cap'];
  const aoa = [['สรุปประจำวันที่ ' + th + (S.wh ? ' · ' + S.wh : '')], [], ['รวมทั้งหมด'], head, line(T), [], ['แยกตาม CS'], ['CS'].concat(head)];
  Object.keys(S.cs).sort(CO.compare).forEach(w => aoa.push([w].concat(line(S.cs[w]))));
  aoa.push([], ['แยกตาม Item'], ['Item', 'ชื่อสินค้า', 'CS'].concat(head));
  Object.keys(S.it).sort(CO.compare).forEach(k => { const o = S.it[k]; aoa.push([o.item, o.name, o.wh].concat(line(o))); });
  if (S.n === 0) return toast('วันนี้ยังไม่มีรายการให้ Export');
  dl(aoa, 'สรุปประจำวัน_' + sDay + '.xlsx', 'สรุปประจำวัน');
}
$('#sDate').onchange = e => { if (e.target.value) { sDay = e.target.value; renderSum(); } };
$('#sPrev').onclick = () => { const [y, m, d] = sumCalc() && sDay.split('-').map(Number); sDay = ymd(new Date(y, m - 1, d - 1)); renderSum(); };
$('#sNext').onclick = () => { const [y, m, d] = sumCalc() && sDay.split('-').map(Number); sDay = ymd(new Date(y, m - 1, d + 1)); renderSum(); };
$('#sToday').onclick = () => { sDay = ymd(new Date()); renderSum(); };
$('#sWh').onchange = renderSum; $('#sPrint').onclick = () => window.print(); $('#sXls').onclick = sumExport;

/* ===================== แจ้งเตือนเวอร์ชันใหม่ (ใช้เมื่อเปิดผ่าน URL เช่น GitHub Pages) ===================== */
const APP_VER = ($('meta[name="app-version"]') || {}).content || '';
$('#verTx').textContent = APP_VER ? 'v' + APP_VER : '';
async function checkVer() {
  if (!/^https?:$/.test(location.protocol) || !APP_VER) return;               // เปิดจากไฟล์ในเครื่อง (file://) ไม่ตรวจ
  try {
    const r = await fetch(location.pathname + location.search, { cache: 'no-store' }), rd = r.body.getReader(), dec = new TextDecoder();
    let t = ''; while (t.length < 4096) { const { done, value } = await rd.read(); if (done) break; t += dec.decode(value, { stream: true }); }
    rd.cancel();                                                                // อ่านแค่ส่วนหัวไฟล์ ไม่ดึงทั้งไฟล์
    const m = t.match(/<meta name="app-version" content="([^"]*)"/);
    if (m && m[1] && m[1] !== APP_VER) showUpd(m[1]);
  } catch (e) { /* ออฟไลน์/เข้าไม่ได้ → ข้ามเงียบ ๆ */ }
}
function showUpd(v) {
  try { if (sessionStorage.getItem('updSkip') === v) return; } catch (e) {}
  if ($('#updBar')) return;
  const d = document.createElement('div'); d.id = 'updBar'; d.setAttribute('role', 'status');
  d.innerHTML = '<span>มีเวอร์ชันใหม่ <b>v' + esc(v) + '</b> (ตอนนี้ v' + esc(APP_VER) + ') · ข้อมูลในเครื่องของคุณไม่หาย</span><button class="btn s p" id="updGo">โหลดเวอร์ชันใหม่</button><button class="btn s" id="updLater">ไว้ทีหลัง</button>';
  document.body.appendChild(d);
  $('#updGo').onclick = () => location.reload();
  $('#updLater').onclick = () => { try { sessionStorage.setItem('updSkip', v); } catch (e) {} d.remove(); };
}
setTimeout(checkVer, 3000); setInterval(checkVer, 30 * 60 * 1000);
document.addEventListener('visibilitychange', () => { if (!document.hidden) checkVer(); });
function setTab(t) { tab = t; $$('.tab').forEach(b => b.classList.toggle('on', b.dataset.t === t)); ['stock', 'opt', 'mrg', 'fix', 'cap', 'log', 'sum'].forEach(x => $('#v-' + x).classList.toggle('hide', x !== t)); render(); }
$('#tabs').onclick = e => { const b = e.target.closest('.tab'); if (b) setTab(b.dataset.t); };
document.addEventListener('keydown', e => { if (e.key === '/' && !/INPUT|SELECT|TEXTAREA/.test(document.activeElement.tagName)) { e.preventDefault(); setTab('stock'); $('#q').focus(); } });

/* ธีม: ตามระบบ → สว่าง → มืด */
const TH = ['', 'light', 'dark'];
function setTheme(i) { const t = TH[i]; t ? document.documentElement.dataset.theme = t : delete document.documentElement.dataset.theme; $('#bTheme').textContent = ['ธีม: ตามระบบ', 'ธีม: สว่าง', 'ธีม: มืด'][i]; try { localStorage.setItem('wms_th', i); } catch (e) {} }
let ti = 0; try { ti = +localStorage.getItem('wms_th') || 0; } catch (e) {}
setTheme(ti); $('#bTheme').onclick = () => setTheme(ti = (ti + 1) % 3);

/* แถบตัวกรองของแท็บจัดชุด / รวมเลท */
$('#oBar').innerHTML = barHtml('o'); $('#mBar').innerHTML = barHtml('m');
function barEvt(e) {
  const t = e.target.closest('[data-fk]'); if (!t) return;
  const k = t.dataset.fk, f = FS[k];
  if (t.dataset.fr) { Object.keys(f).forEach(x => f[x] = ''); $$('[data-fk="' + k + '"][data-ff]').forEach(i => i.value = ''); }
  else f[t.dataset.ff] = t.value;
  if (k === 'o') renderOpt(); else renderMrg();
}
['#oBar', '#mBar'].forEach(s => { $(s).addEventListener('input', barEvt); $(s).addEventListener('click', e => { if (e.target.closest('[data-fr]')) barEvt(e); }); });

/* ===== โลโก้บริษัท (ใช้ไฟล์ข้าง HTML ใน GitHub / หรืออัปโหลดเอง) ===== */
const DEFAULT_LOGO = 'data:image/jpeg;base64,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';   // โลโก้ SUNGROUP ค่าเริ่มต้น (ฝังในไฟล์)
const LOGO_FILES = ['Logo sungroup.jpg', 'Logo sungroup.png', 'Logo sungroup.jpeg', 'logo.png', 'logo.jpg', 'logo.jpeg', 'logo.svg'];
function showLogo(src) {                               // แสดงโลโก้ในหัวเว็บ + ตั้งเป็น favicon
  const im = $('#logoImg'); im.src = src; im.classList.remove('hide'); $('#logoMk').classList.add('hide');
  const fav = $('#fav'); if (fav) { fav.removeAttribute('type'); fav.href = src; }
  const ap = document.querySelector('link[rel="apple-touch-icon"]'); if (ap) ap.href = src;
}
function findLogo(i) {                                 // ลองหาไฟล์โลโก้ตามลำดับ
  if (i >= LOGO_FILES.length) return showLogo(DEFAULT_LOGO);        // ไม่มีไฟล์โลโก้ข้าง HTML → ใช้โลโก้ที่ฝังไว้
  const t = new Image(); t.onload = () => showLogo(encodeURI(LOGO_FILES[i])); t.onerror = () => findLogo(i + 1); t.src = encodeURI(LOGO_FILES[i]);
}
(function initLogo() {
  let saved = null; try { saved = localStorage.getItem('wms_logo'); } catch (e) {}
  if (saved) showLogo(saved); else findLogo(0);       // รูปที่อัปโหลดเองมาก่อน ถ้าไม่มีใช้ไฟล์ในโฟลเดอร์เดียวกับ HTML
  $('#logoBox').onclick = e => {
    if (e.shiftKey) { try { localStorage.removeItem('wms_logo'); } catch (x) {} location.reload(); return; }
    $('#logoFile').click();
  };
  $('#logoFile').onchange = e => {
    const f = e.target.files[0]; e.target.value = ''; if (!f) return;
    const fr = new FileReader();
    fr.onload = () => { const im = new Image(); im.onload = () => {            // ย่อรูปไม่เกิน 256px เพื่อเก็บในเบราว์เซอร์
      const k = Math.min(1, 256 / Math.max(im.width, im.height)), c = document.createElement('canvas');
      c.width = Math.max(1, Math.round(im.width * k)); c.height = Math.max(1, Math.round(im.height * k));
      c.getContext('2d').drawImage(im, 0, 0, c.width, c.height);
      const d = c.toDataURL('image/png'); try { localStorage.setItem('wms_logo', d); } catch (x) {}
      showLogo(d); toast('ตั้งโลโก้แล้ว');
    }; im.src = fr.result; };
    fr.readAsDataURL(f);
  };
})();

load().then(refresh);
})();

/* ===== ส่วนที่ 2/10 ===== */
(function(){var F=[["IBM Plex Sans Thai","'IBM Plex Sans Thai'",15],["Sarabun","'Sarabun'",16],["Anuphan","'Anuphan'",15],["Niramit","'Niramit'",16],["Kanit","'Kanit'",14.5],["Noto Sans Thai","'Noto Sans Thai'",14.5]];
var r=document.documentElement,k="pmsFont",cur=0;try{cur=+localStorage.getItem(k)||0}catch(e){}
function ap(i){var f=F[i]||F[0];r.style.setProperty("--ff",f[1]+",'Prompt',system-ui,sans-serif");r.style.setProperty("--fs",f[2]+"px");try{localStorage.setItem(k,i)}catch(e){}}
ap(cur);var s=document.createElement("select");s.id="fontSel";s.title="เลือกฟอนต์";
F.forEach(function(f,i){var o=document.createElement("option");o.value=i;o.textContent="ฟอนต์: "+f[0];s.appendChild(o)});
s.value=cur;s.onchange=function(){ap(+s.value)};
var h=document.querySelector(".hd>div:nth-of-type(1)");if(h)h.appendChild(s);})();

/* ===== ส่วนที่ 3/10 ===== */
(function(){var dz=document.getElementById("dz"),n=0;
function hasF(e){var t=e.dataTransfer&&e.dataTransfer.types;return t&&Array.prototype.indexOf.call(t,"Files")>=0}
function say(m){try{toast(m)}catch(x){alert(m)}}
function show(){var on=document.querySelector(".tab.on"),cap=on&&on.dataset.t==="cap";
dz.querySelectorAll(".z").forEach(function(z){z.classList.remove("hot");z.classList.toggle("rec",cap?z.dataset.in==="fCap":z.dataset.in==="fIn")});dz.classList.add("on")}
function hide(){n=0;dz.classList.remove("on")}
window.addEventListener("dragenter",function(e){if(!hasF(e))return;e.preventDefault();if(n++===0)show()});
window.addEventListener("dragleave",function(e){if(!hasF(e))return;if(--n<=0)hide()});
window.addEventListener("dragover",function(e){if(!hasF(e))return;e.preventDefault();e.dataTransfer.dropEffect="copy";
dz.querySelectorAll(".z").forEach(function(z){z.classList.toggle("hot",z.contains(e.target))})});
window.addEventListener("drop",function(e){if(!hasF(e))return;e.preventDefault();var z=e.target.closest&&e.target.closest("#dz .z");hide();if(!z)return;
var fs=e.dataTransfer.files;if(!fs.length)return;var f=fs[0];
if(!/\.(xlsx|xls|csv)$/i.test(f.name))return say("รองรับเฉพาะไฟล์ .xlsx .xls .csv");
var inp=document.getElementById(z.dataset.in),dt=new DataTransfer();dt.items.add(f);inp.files=dt.files;inp.dispatchEvent(new Event("change",{bubbles:true}));
if(fs.length>1)say("นำเข้าไฟล์แรกเท่านั้น: "+f.name)});
window.addEventListener("dragend",hide);document.addEventListener("keydown",function(e){if(e.key==="Escape")hide()});
var a=document.getElementById("bImp"),b=document.getElementById("bCapIn");
if(a)a.title="คลิกเลือกไฟล์ หรือลากไฟล์มาวางที่หน้านี้ได้เลย";if(b)b.title="คลิกเลือกไฟล์ หรือลากไฟล์มาวางที่หน้านี้ได้เลย"})();

/* ===== ส่วนที่ 4/10 ===== */
(function(){var $=function(q){return document.querySelector(q)},B=document.body,L=function(k){try{return localStorage.getItem(k)}catch(e){return null}},S=function(k,v){try{localStorage.setItem(k,v)}catch(e){}};
var tabs=[].slice.call(document.querySelectorAll(".tab")),IC=["📦","🧩","🔗","🛠","🧮","🕘","📊"];tabs.forEach(function(t,i){t.dataset.ic=IC[i]||"•"});
/* สีหลัก */
var A=[["อินดิโก","#4338ca","#8b93ff"],["ทะเล","#0e7490","#4cc9e0"],["ชมพูกุหลาบ","#be185d","#ff8fbd"],["เขียวป่า","#15803d","#5fd68a"],["ส้มอิฐ","#c2410c","#ff9d66"],["กราไฟต์","#374151","#b4bcc9"]];
var st=document.createElement("style");document.head.appendChild(st);
function acc(i){var a=A[i]||A[0],l="--ac:"+a[1]+";--ac2:color-mix(in srgb,"+a[1]+" 10%,#fff);--onac:#fff",d="--ac:"+a[2]+";--ac2:color-mix(in srgb,"+a[2]+" 22%,#151922);--onac:#0a1224";
st.textContent=":root{"+l+"}@media(prefers-color-scheme:dark){:root:not([data-theme=light]){"+d+"}}:root[data-theme=dark]{"+d+"}";S("pmsAcc",i);[].forEach.call(document.querySelectorAll("#pnSw button"),function(b,j){b.classList.toggle("on",j==i)})}
var sw=$("#pnSw");A.forEach(function(a,i){var b=document.createElement("button");b.title=a[0];b.style.background=a[1];b.onclick=function(){acc(i)};sw.appendChild(b)});acc(+L("pmsAcc")||0);
/* กะทัดรัด / ย่อเมนู */
var dn=$("#pnD");function dens(v){B.classList.toggle("dense",v);dn.checked=v;S("wmsDens",v?1:0)}dn.onchange=function(){dens(dn.checked)};dens(L("wmsDens")==="1");
function sbm(v){B.classList.toggle("sbmin",v);S("wmsSb",v?1:0);t.textContent=v?"»":"«";0}
var h=$(".hd"),t=document.createElement("button");t.id="sbT";t.className="btn";t.title="ย่อ/ขยายเมนูข้าง";t.onclick=function(){sbm(!B.classList.contains("sbmin"))};h.insertBefore(t,h.firstChild);sbm(L("wmsSb")==="1");
/* ปุ่มปรับแต่ง + ย้ายตัวเลือกฟอนต์เข้าแผง */
var pb=document.createElement("button");pb.id="pnB";pb.className="btn";pb.textContent="🎨 ปรับแต่ง · Alt+K";h.appendChild(pb);
var fs=$("#fontSel");if(fs)$("#pnF").appendChild(fs);var pn=$("#pn");
pb.onclick=function(e){e.stopPropagation();pn.classList.toggle("on")};document.addEventListener("click",function(e){if(!pn.contains(e.target))pn.classList.remove("on")});
/* ค้นหาคำสั่งด่วน */
var cp=$("#cp"),ci=$("#cpI"),cl=$("#cpL"),items=[],sel=0;
function build(){items=[];tabs.forEach(function(x){items.push({n:(x.dataset.ic||"")+" ไปแท็บ "+x.textContent.trim(),k:"tab",f:function(){x.click()}})});
[["bImp","📥 นำเข้าสต็อก Excel / CSV"],["bCapIn","📥 นำเข้า Master Cap"],["bExp","📤 Export ที่กรองแล้ว"],["bCapOut","📤 Export Master Cap"],["bTheme","🌓 สลับธีม สว่าง/มืด"],["bManual","📖 คู่มือ"]].forEach(function(a){var e=document.getElementById(a[0]);if(e)items.push({n:a[1],k:"action",f:function(){e.click()}})});
items.push({n:"📢 มีอะไรใหม่ (ประกาศอัปเดต)",k:"news",f:function(){window.__news&&window.__news()}});items.push({n:"🎨 เปิดแผงปรับแต่ง (สี · ฟอนต์)",k:"setting",f:function(){pn.classList.add("on")}},{n:"↔ ย่อ/ขยายเมนูข้าง",k:"setting",f:function(){sbm(!B.classList.contains("sbmin"))}},{n:"☰ สลับตารางกะทัดรัด",k:"setting",f:function(){dens(!B.classList.contains("dense"))}});
A.forEach(function(a,i){items.push({n:"● สีหลัก: "+a[0],k:"setting",f:function(){acc(i)}})})}
function draw(){var q=ci.value.trim().toLowerCase(),v=items.filter(function(x){return!q||x.n.toLowerCase().indexOf(q)>=0});sel=Math.min(sel,Math.max(0,v.length-1));cp._v=v;
cl.innerHTML="";v.forEach(function(x,i){var li=document.createElement("li");li.className=i==sel?"on":"";li.innerHTML="<span></span><small>"+x.k+"</small>";li.firstChild.textContent=x.n;li.onmousedown=function(e){e.preventDefault();run(x)};cl.appendChild(li)});if(!v.length)cl.innerHTML="<li><span>ไม่พบคำสั่ง</span></li>"}
function run(x){close();x.f()}function open(){build();sel=0;ci.value="";cp.classList.add("on");draw();ci.focus()}function close(){cp.classList.remove("on")}
ci.oninput=function(){sel=0;draw()};cp.onmousedown=function(e){if(e.target===cp)close()};
ci.onkeydown=function(e){var v=cp._v||[];if(e.key==="ArrowDown"){e.preventDefault();sel=(sel+1)%Math.max(1,v.length);draw()}else if(e.key==="ArrowUp"){e.preventDefault();sel=(sel-1+v.length)%Math.max(1,v.length);draw()}else if(e.key==="Enter"&&v[sel]){e.preventDefault();run(v[sel])}else if(e.key==="Escape"){close()}};
document.addEventListener("keydown",function(e){if(e.altKey&&!e.ctrlKey&&!e.metaKey&&e.code==="KeyK"){e.preventDefault();e.stopPropagation();cp.classList.contains("on")?close():open()}else if(e.key==="Escape")pn.classList.remove("on")},true)})();

/* ===== ส่วนที่ 5/10 ===== */
(function(){
var $=function(q){return document.querySelector(q)},sec=$('#v-stock'),W=function(){return window.__WMS};
/* ---------- 3) ปุ่มกรองด่วน ---------- */
var P=[['all','ทั้งหมด',{},null,''],['over','⚠ เกิน Cap',{st:'over'},function(p){return p.st==='over'},'bad'],['merge','รอรวม',{st:'merge'},function(p){return p.st==='merge'},'wn'],['ok','OK',{st:'ok'},function(p){return p.st==='ok'},'ok'],
['alloc','ติด Allocated',{st:'alloc'},function(p){return p.st==='full'||p.st==='partial'},'bad'],['part','จองบางล็อต',{st:'partial'},function(p){return p.st==='partial'},'bad'],['free','Allocated = 0',{alloc:'free'},function(p){return p.alloc<=0},''],['hold','Status ไม่ผ่าน',{fs:'not'},function(p){return p.st==='hold'},'wn']];
var K=['st','alloc','fs'],qf=document.createElement('div');qf.id='qf';
var top=sec.querySelector('.p-3');top.parentNode.insertBefore(qf,top.nextSibling);
function el(k){return $('[data-f="'+k+'"]')}
function val(k){var e=el(k);return e?e.value:''}
function isOn(f){return K.every(function(k){return val(k)===(f[k]||'')})}
function apply(f){K.forEach(function(k){var e=el(k),v=f[k]||'';if(e&&e.value!==v){e.value=v;e.dispatchEvent(new Event('input',{bubbles:true}))}})}
qf.addEventListener('click',function(e){var b=e.target.closest('.qb');if(!b)return;apply(P[+b.dataset.i][2])});
function chips(){var pal=W().pal();qf.innerHTML=P.map(function(x,i){var n=x[3]?pal.filter(x[3]).length:pal.length;return'<button class="qb'+(isOn(x[2])?' on':'')+(n?'':' z')+'" data-i="'+i+'" data-t="'+x[4]+'" title="จำนวนพาเลท">'+x[1]+' <span class="n">'+n.toLocaleString()+'</span></button>'}).join('')}
/* ---------- 2) หน้าต้อนรับเมื่อยังไม่มีข้อมูล ---------- */
var wl=document.createElement('div');wl.id='wl';sec.appendChild(wl);
function welcome(){var cap=Object.keys(W().master()).some(function(k){var m=W().master()[k];return m&&(m.capSrc==='base'||m.caps)});
wl.innerHTML='<div class="w"><h2>👋 เริ่มต้นใช้งาน</h2><div class="sub">ยังไม่มีข้อมูลสต็อก ทำตามขั้นตอนด้านล่างได้เลย — ระบบจะให้ยืนยันก่อนนำเข้าเสมอ</div><div class="g">'+
'<div class="s'+(cap?' done':' cur')+'"><div class="no">'+(cap?'✓':'1')+'</div><b>Master Cap</b><div class="sub">'+(cap?'มี Master Cap ในระบบแล้ว นำเข้าเพิ่มหรืออัปเดตได้ทุกเมื่อ':'ไฟล์ Item + Master Cap (หรือ Master Cap update แยกคลัง) เพื่อให้ตรวจ Cap ได้ถูกต้อง')+'</div><button class="btn'+(cap?'':' p')+'" data-w="bCapIn">📂 เลือกไฟล์ Master Cap</button></div>'+
'<div class="s'+(cap?' cur':'')+'"><div class="no">2</div><b>สต็อกคงเหลือ</b><div class="sub">ไฟล์ Excel / CSV ที่มีคอลัมน์ Item และ LPN ระบบหาแถวหัวตารางให้เอง</div><button class="btn'+(cap?' p':'')+'" data-w="bImp">📥 เลือกไฟล์สต็อก</button></div>'+
'<div class="s"><div class="no">3</div><b>ดูผลและจัดการ</b><div class="sub">ดูพาเลท OK / รอรวม / เกิน Cap ด้วยปุ่มกรองด่วน แล้วไปแท็บจัดชุดหรือแก้เกิน Cap</div></div></div>'+
'<div class="dz">⬇ หรือ <b>ลากไฟล์ Excel มาวางที่หน้านี้</b> ได้เลย · กด <b>Alt + K</b> เพื่อค้นหาคำสั่งด่วน</div></div>'}
wl.addEventListener('click',function(e){var b=e.target.closest('[data-w]');if(b)document.getElementById(b.dataset.w).click()});
var q=0;function upd(){q=0;var empty=!W().rows().length;sec.classList.toggle('empty',empty);empty?welcome():chips()}
function sch(){if(!q)q=requestAnimationFrame(upd)}
['#tb','#cnt'].forEach(function(id){var n=$(id);if(n)new MutationObserver(sch).observe(n,{childList:true,characterData:true,subtree:true})});
document.addEventListener('input',function(e){if(e.target.matches&&e.target.matches('[data-f]'))sch()});
upd()})();

/* ===== ส่วนที่ 6/10 ===== */
(function(){
/* ============================================================
   ประกาศอัปเดต — เพิ่มรายการใหม่ไว้บนสุดของ CHANGELOG (ใหม่สุดอยู่บน)
   v = เลขเวอร์ชัน (ห้ามซ้ำ) · d = วันที่ YYYY-MM-DD · t = หัวข้อ
   items: [ประเภท, ข้อความ] ประเภท = new (ใหม่) | imp (ปรับปรุง) | fix (แก้ไข)
   พอเพิ่มรายการใหม่ ทุกคนจะเห็นจุดแดงที่ปุ่ม และมีหน้าต่างเด้งขึ้นครั้งเดียว
   ============================================================ */
var CHANGELOG=[
{v:'5.0',d:'2026-12-09',t:'หน้าตาใหม่ทั้งหมด',items:[
 ['imp','ออกแบบหน้าตาใหม่ทั้งระบบ: เมนูข้างโทนหมึก ไอคอนใหม่ หัวหน้าพร้อมปุ่มคำสั่งรวมไว้บนสุด การ์ดตัวเลข ตาราง ปุ่ม และหน้าต่างต่าง ๆ'],
 ['imp','ฟอนต์เริ่มต้น IBM Plex Sans Thai และชุดสีหลักใหม่ 6 สี (เปลี่ยนได้ที่ปุ่ม “ปรับแต่ง”)'],
 ['imp','ขั้นตอนรวมเลทเป็นแถบสถานะ 4 ขั้น เห็นว่าอยู่ขั้นไหน'],
 ['imp','เลิกย่อหน้าเว็บอัตโนมัติ แสดงขนาดจริงตามจอ'],
 ['imp','การคำนวณ Cap การรวมเลท ตัดยอด แก้เกิน Cap การนำเข้า/ส่งออก และข้อมูลเดิมทั้งหมดเหมือนเดิมทุกอย่าง']]},
{v:'4.6',d:'2026-12-07',t:'จัดชุดรวมเลท 2 วิธี + แถบเลื่อนหน้า',items:[
 ['new','แท็บรวมเลท: ปุ่ม “หาชุดที่ตรง Cap · เศษก่อน” ดึงเศษ (พาเลทยอดน้อยหลายใบ) มารวมให้เต็ม Cap ก่อน เพื่อปล่อยพาเลทได้มาก'],
 ['new','แท็บรวมเลท: ปุ่ม “หาชุดที่ตรง Cap · พาเลทใหญ่ก่อน” (วิธีเดิม) แยกเป็นอีกปุ่ม เลือกได้ว่าจะจัดชุดแบบไหน'],
 ['new','แถบเลื่อนหน้า « แรกสุด · ก่อนหน้า · 1 2 3 · ถัดไป · ท้ายสุด » ในหน้าสต็อก แก้เกิน Cap และประวัติ (แทนปุ่มแสดงเพิ่ม 200 แถว)'],
 ['imp','ปรับหน้าตาให้เหมือนภาพตัวอย่าง: ส่วนหัวเมนูข้างจัดบรรทัดใหม่ และย่อหน้าเว็บอัตโนมัติตามความกว้างจอ (ต่ำสุด 75%)'],
]},
{v:'4.5.1',d:'2026-11-30',t:'Export ประวัติเฉพาะที่ค้นเจอ',items:[
 ['new','ประวัติรวมเลท / ตัดยอด: ค้นหาแล้วกด “ยกเลิกที่ค้นเจอ (N)” เพื่อยกเลิกทั้งกลุ่มพร้อมกัน (ถามยืนยันก่อน)'],
 ['new','ประวัติรวมเลท / ตัดยอด: พิมพ์รหัส (Item / LPN / ชื่อ) ในช่องค้นหา แล้วกด “Export ที่ค้นเจอ (N)” จะได้ไฟล์ Excel เฉพาะรายการเหล่านั้น ไม่รวมประวัติทั้งหมด'],
]},
{v:'4.5',d:'2026-11-19',t:'เตือน LOT ที่ค้างตำแหน่งอื่น (เช่น STAGE)',items:[
 ['fix','จัดชุด / รวมเลท / ตัดยอด คิดยอดจริงของ “ทั้งพาเลท” ทุก LOT ทุกตำแหน่ง แม้จะกรอง STAGE ออก (เดิมนับเฉพาะแถวที่เห็น ทำให้พาเลทเต็มแต่ดูเหมือนรวมได้)'],
 ['new','ป้าย ⚠ “LOT ค้าง” ที่พาเลทที่มี LOT อยู่ตำแหน่งอื่นที่ถูกกรองซ่อน ในแท็บสต็อก จัดชุด และรวมเลท'],
 ['new','หน้าต่างเตือนก่อนรวมเลท / ตัดยอด (รวมถึงโหมดหาชุดอัตโนมัติ) พร้อมยอดเห็น + ยอดค้าง + ตำแหน่งที่ค้าง'],
 ['new','ตัวกรอง “LOT หลาย Location” และป้ายกระจาย Location ในคอลัมน์สถานะ'],
 ['new','ปุ่มตั้งค่าโหมด LOT ค้างตำแหน่งอื่น: เตือน (ค่าเริ่มต้น) หรือ บล็อก (ห้ามรวม/ตัดจนกว่าจะรับ LOT ที่ค้างเข้าตำแหน่ง)'],
 ['imp','ใบงานและประวัติรวมเลทแสดงทุก LOT ของพาเลท พร้อมตำแหน่งของแต่ละ LOT'],
 ['imp','อัปเดตคู่มือ (ปุ่ม คู่มือ หรือ F1): เพิ่มข้อ 16 อธิบายระบบเตือน LOT ค้างตำแหน่งอื่น พร้อมภาพตัวอย่างและวิธีแก้อาการที่พบบ่อย']]},
{v:'4.4',d:'2026-11-17',t:'เมนูข้างพอดีจอ และปุ่มเรียงเท่ากัน',items:[
 ['imp','แถบเมนูข้างปรับให้พอดีจอโน้ตบุ๊กที่ซูม 100% ไม่ต้องเลื่อน'],
 ['imp','ปุ่มนำเข้า / Export ขยายเต็มความกว้าง ปุ่มอื่นเรียงสองช่องเท่ากัน ระยะห่างสม่ำเสมอ'],
 ['imp','ย้ายเลขเวอร์ชันลงบรรทัดใหม่ใต้ชื่อระบบ'],
 ['fix','แก้ปุ่ม “ทำ” ในหน้ารวมเลทและปุ่มลัดต่าง ๆ ให้เลื่อนลงไปที่ตารางพาเลทได้ถูกต้อง'],
 ['imp','เปลี่ยนปุ่มเรียกค้นหาคำสั่งด่วนเป็น Alt + K เพื่อไม่ให้ชนกับทางลัดของเบราว์เซอร์'],
 ['imp','ไฟล์ Export ใบงานรวมเลท: เหลือเส้นคั่นเฉพาะระหว่างพาเลท และรวมช่อง “รวม” ต่อพาเลทไว้กึ่งกลาง ตามตัวอย่าง'],
 ['imp','อัปเดตคู่มือการใช้งาน (ปุ่ม คู่มือ หรือ F1) ให้ตรงกับเวอร์ชัน 4.4']]},
{v:'4.3',d:'2026-11-17',t:'ชื่อระบบใหม่: PMS',items:[
 ['imp','เปลี่ยนชื่อระบบเป็น PMS (Pallet Management System) · ระบบจัดรวมเลทและตัดยอด ที่ชื่อแท็บเบราว์เซอร์และหัวเมนู'],
 ['imp','ไฟล์ Export ไม่ใส่ชื่อระบบนำหน้าแล้ว (Stock_วันที่.xlsx, MasterCap.xlsx) ข้อมูลเดิมที่บันทึกไว้ในเครื่องยังอยู่ครบ']]},
{v:'4.2',d:'2026-11-17',t:'ทางลัดกรองและหน้าเริ่มต้น',items:[
 ['new','ปุ่มกรองด่วนเหนือตารางสต็อก: เกิน Cap · รอรวม · OK · ติด Allocated ฯลฯ พร้อมจำนวนพาเลท กดครั้งเดียวกรองทันที'],
 ['new','หน้าต้อนรับเมื่อยังไม่มีข้อมูล แนะนำ 3 ขั้นตอน: Master Cap → สต็อก → ดูผล'],
 ['new','ระบบประกาศ “มีอะไรใหม่” (หน้านี้) พร้อมจุดแจ้งเตือนเมื่อมีอัปเดต']]},
{v:'4.1',d:'2026-11-17',t:'นำเข้าง่ายขึ้น และปรับแต่งได้',items:[
 ['new','ลากไฟล์ Excel / CSV มาวางที่หน้าเว็บเพื่อนำเข้าสต็อกหรือ Master Cap ได้เลย'],
 ['new','ค้นหาคำสั่งด่วนด้วย Alt + K สลับแท็บ นำเข้า Export เปลี่ยนธีม'],
 ['new','เลือกสีหลักได้ 6 สี และเลือกฟอนต์ได้ 6 แบบ (ปุ่ม “ปรับแต่ง” ในเมนูข้าง)'],
 ['imp','ตารางแบบกะทัดรัด · ย่อเมนูข้าง · ไอคอนหน้าแท็บ · เปลี่ยนแท็บแบบนุ่มนวล']]},
{v:'4.0',d:'2026-11-17',t:'หน้าตาใหม่ทั้งระบบ',items:[
 ['imp','เปลี่ยนเป็นเมนูด้านข้าง โทนสว่างอ่านง่าย ฟอนต์ใหม่ การ์ดและตารางปรับใหม่ รองรับโหมดมืด'],
 ['imp','แถบ KPI ใหญ่ขึ้น อ่านตัวเลขได้ชัดขึ้น'],
 ['imp','ข้อมูล การคำนวณ Cap และขั้นตอนทำงานทั้งหมดเหมือนเดิมทุกอย่าง']]}
];
var $=function(q){return document.querySelector(q)},KEY='wmsNewsSeen',TG={new:['ok','ใหม่'],imp:['wn','ปรับปรุง'],fix:['bad','แก้ไข']};
var esc=function(v){return String(v==null?'':v).replace(/[&<>"']/g,function(c){return{'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]})};
function seen(){try{return localStorage.getItem(KEY)||''}catch(e){return''}}
function unseen(){var i=CHANGELOG.findIndex(function(e){return e.v===seen()});return i<0?CHANGELOG.length:i}
function fd(d){try{return new Date(d+'T00:00:00').toLocaleDateString('th-TH',{day:'numeric',month:'long',year:'numeric'})}catch(e){return d}}
var bt=document.createElement('button');bt.id='bNews';bt.className='btn';$('.hd').appendChild(bt);
function badge(){var n=unseen();bt.innerHTML='📢 มีอะไรใหม่'+(n?'<span class="dt">'+n+'</span>':'')}
function open(){var n=unseen();$('#nwl').innerHTML=CHANGELOG.map(function(e,i){return'<div class="r'+(i<n?' n':'')+'"><div class="t"><span class="chip ok" style="background:var(--ac2);color:var(--ac)">v'+esc(e.v)+'</span><b>'+esc(e.t)+'</b>'+(i<n?'<span class="chip bad">ใหม่</span>':'')+'<span class="sub">'+fd(e.d)+'</span></div><ul>'+e.items.map(function(x){var g=TG[x[0]]||TG.imp;return'<li><span class="chip '+g[0]+'">'+g[1]+'</span><span>'+esc(x[1])+'</span></li>'}).join('')+'</ul></div>'}).join('');$('#nw').classList.add('on');$('#nwl').scrollTop=0}
function close(){$('#nw').classList.remove('on');if(CHANGELOG[0]){try{localStorage.setItem(KEY,CHANGELOG[0].v)}catch(e){}}badge()}
bt.onclick=open;$('#nwx').onclick=close;$('#nwok').onclick=close;$('#nw').addEventListener('mousedown',function(e){if(e.target.id==='nw')close()});
document.addEventListener('keydown',function(e){if(e.key==='Escape'&&$('#nw').classList.contains('on')&&!$('#cp').classList.contains('on'))close()});
window.__news=open;badge();if(unseen())setTimeout(open,700)})();

/* ===== ส่วนที่ 7/10 ===== */
(function(){var m=document.querySelector('meta[name="app-version"]'),v=document.getElementById('verTx');if(m&&v)v.textContent=m.content})();

/* ===== ส่วนที่ 8/10 ===== */
(function(){
var T={stock:['สต็อก','พาเลททั้งหมดในคลัง · ค้นหา กรอง และตรวจสถานะ Cap'],opt:['จัดชุด Cap','จัด LPN ของแต่ละ Item เป็นชุด ไม่เกิน Master Cap'],mrg:['รวมเลท','เลือก LPN รวมเป็นพาเลทเดียว หรือตัดยอดออกจากสต็อก'],fix:['แก้เกิน Cap','พาเลทที่ยอดเกิน Cap · ย้ายส่วนเกินไปเติมพาเลทอื่น'],cap:['Master Cap','ตั้งค่า Cap ต่อ Item และลำดับที่ควรทำก่อน'],log:['ประวัติ','บันทึกทุกการเปลี่ยนแปลงของสต็อก'],sum:['สรุปประจำวัน','ผลงานรวมเลท ตัดยอด แก้เกิน Cap รายวัน']};
var tabs=document.getElementById('tabs'),h=document.getElementById('pgT'),s=document.getElementById('pgS');
function upd(){var on=tabs.querySelector('.tab.on');if(!on)return;var t=T[on.dataset.t]||[on.textContent,''];h.textContent=t[0];s.textContent=t[1];document.title=t[0]+' · PMS'}
new MutationObserver(upd).observe(tabs,{attributes:true,subtree:true,attributeFilter:['class']});upd();
})();

/* ===== ส่วนที่ 9/10 ===== */
(function(){
var $=function(i){return document.getElementById(i)},sec=$('v-stock');
/* 1) Export / ล้างข้อมูล: กดไม่ได้จนกว่าจะมีข้อมูลสต็อก */
function gate(){var e=sec.classList.contains('empty');['bExp','bClr'].forEach(function(id){var b=$(id);if(!b)return;b.disabled=e;b.title=e?'ใช้ได้เมื่อมีข้อมูลสต็อกแล้ว':''})}
new MutationObserver(gate).observe(sec,{attributes:true,attributeFilter:['class']});gate();
/* 2) ปุ่มนำเข้า: เลือกได้หลายไฟล์ในหน้าต่างเดียว แล้วแยก Master Cap / สต็อกให้เอง */
var inp=document.createElement('input');inp.type='file';inp.multiple=true;inp.accept='.xlsx,.xls,.csv';inp.className='hide';inp.id='fBoth';document.body.appendChild(inp);
var b=$('bImp');b.onclick=null;
b.title='เลือกไฟล์สต็อกและ Master Cap พร้อมกันได้ (กด Ctrl / Shift เพื่อเลือกหลายไฟล์) · หรือลากไฟล์มาวางที่หน้านี้';
b.addEventListener('click',function(){inp.value='';inp.click()});
var norm=function(v){return String(v==null?'':v).toLowerCase().replace(/[\s_.\-]/g,'')};
async function kind(f){try{var wb=XLSX.read(await f.arrayBuffer(),{type:'array'});
 for(var i=0;i<wb.SheetNames.length;i++){var a=XLSX.utils.sheet_to_json(wb.Sheets[wb.SheetNames[i]],{header:1,defval:'',blankrows:false});
  if(a.some(function(r){return r.some(function(c){return norm(c)==='lpn'})&&r.some(function(c){return ['item','itemcode','material','sku'].indexOf(norm(c))>=0})}))return 'stock'}
 return 'cap'}catch(e){return 'stock'}}
var wait=function(ms){return new Promise(function(r){setTimeout(r,ms)})};
async function idle(){await wait(900);while(document.querySelector('dialog[open]'))await wait(300);await wait(300)}
function feed(id,f){var t=$(id),dt=new DataTransfer();dt.items.add(f);t.files=dt.files;t.dispatchEvent(new Event('change',{bubbles:true}))}
inp.addEventListener('change',async function(){
 var fs=[].slice.call(inp.files);if(!fs.length)return;
 if(fs.length===1){feed(await kind(fs[0])==='cap'?'fCap':'fIn',fs[0]);return}
 var ks=await Promise.all(fs.map(kind)),caps=[],sts=[];
 fs.forEach(function(f,i){(ks[i]==='cap'?caps:sts).push(f)});
 try{toast('พบไฟล์ Master Cap '+caps.length+' · ไฟล์สต็อก '+sts.length+' — นำเข้า Master Cap ก่อน แล้วตามด้วยสต็อก')}catch(e){}
 for(var i=0;i<caps.length;i++){feed('fCap',caps[i]);await idle()}
 for(var j=0;j<sts.length;j++){feed('fIn',sts[j]);await idle()}
});
})();

/* ===== ส่วนที่ 10/10 ===== */
(function(){
var mq=matchMedia('(max-width:959px)'),hd=document.querySelector('.hd'),pgA=document.getElementById('pgA');
/* มือถือ: ย้าย "มีอะไรใหม่" / "ปรับแต่ง" ไปอยู่แถวปุ่มคำสั่ง · จอใหญ่: กลับไปท้ายเมนูข้าง */
function place(){['bNews','pnB'].forEach(function(id){var e=document.getElementById(id);if(!e)return;
 if(mq.matches){if(e.parentNode!==pgA)pgA.appendChild(e)}else if(e.parentNode!==hd)hd.appendChild(e)})}
place();mq.addEventListener&&mq.addEventListener('change',function(){place();run()});
/* แท็บ: เลื่อนให้แท็บที่เลือกอยู่กลางจอ + กลับขึ้นบนสุด */
document.getElementById('tabs').addEventListener('click',function(e){var t=e.target.closest('.tab');if(!t||!mq.matches)return;
 setTimeout(function(){t.scrollIntoView({inline:'center',block:'nearest',behavior:'smooth'});window.scrollTo({top:0})},30)});
/* ใส่ป้ายชื่อคอลัมน์ให้ทุกเซลล์ เพื่อแสดงเป็นการ์ดบนมือถือ */
var SEL='#v-stock table,#v-fix table,#v-log table,#v-cap table,#v-mrg .card.overflow-hidden table';
function label(t){
 var ths=[].slice.call(t.querySelectorAll('thead tr:last-child th'));if(!ths.length)return;
 var names=ths.map(function(h){return (h.textContent||'').replace(/[▲▼]/g,'').trim()});
 t.classList.add('mc');
 [].forEach.call(t.tBodies[0]?t.tBodies[0].rows:[],function(r){
  if(r.cells.length===1&&r.cells[0].colSpan>1)return;
  [].forEach.call(r.cells,function(c,i){if(c.dataset.label!==names[i])c.dataset.label=names[i]||''})})
}
var busy=false;
function run(){if(busy)return;busy=true;try{[].forEach.call(document.querySelectorAll(SEL),label)}finally{busy=false}}
new MutationObserver(function(){if(mq.matches)run()}).observe(document.querySelector('main'),{childList:true,subtree:true});
run();
/* ตัวเลือกเรียงลำดับ (หัวตารางซ่อนบนมือถือ) */
var sec=document.getElementById('v-stock');
if(sec){var s=document.createElement('div');s.id='mSort';
 s.innerHTML='<select class="inp" aria-label="เรียงตาม"><option value="item">เรียงตาม: ITEM</option><option value="lot">LOT</option><option value="loc">LOCATION</option><option value="lpn">LPN</option><option value="qty">CASE ON HAND</option><option value="alloc">ALLOCATED</option><option value="st">สถานะ</option></select><button type="button" class="btn" aria-label="สลับ น้อย-มาก">⇅</button>';
 var anchor=sec.querySelector('.ruleBar')||sec.querySelector('.p-3');anchor.parentNode.insertBefore(s,anchor.nextSibling);
 var sel=s.querySelector('select');
 function th(k){return document.querySelector('#hSort th[data-s="'+k+'"]')}
 function cur(){var a=[].slice.call(document.querySelectorAll('#hSort th')).filter(function(h){return /[▲▼]/.test(h.textContent)})[0];return a&&a.dataset.s}
 sel.onchange=function(){if(cur()!==sel.value){var h=th(sel.value);h&&h.click()}};
 s.querySelector('button').onclick=function(){var h=th(cur()||sel.value);h&&h.click()};
 new MutationObserver(function(){var c=cur();if(c&&sel.value!==c)sel.value=c}).observe(document.getElementById('hSort'),{childList:true});
 var c0=cur();if(c0)sel.value=c0;
}
})();
