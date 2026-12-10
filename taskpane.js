/* taskpane.js — อ่าน/เขียน Excel และควบคุมหน้าจอ (ตรรกะอยู่ใน core.js) */
/* global Office, Excel, FSCore */
'use strict';

const C = FSCore;
const SH = C.SH;
const $ = (id) => document.getElementById(id);
const NUMFMT = C.NUMFMT;
const PCTFMT = C.PCTFMT;
const PROFILE_KEYS = ['company', 'regno', 'regdate', 'addr1', 'addr2', 'business', 'director', 'director2', 'repdate', 'meetno', 'agmdate'];
let pendingInputs = new Map();
const WORK_FONT = 'Tahoma';
const DEFAULT_MODEL = { gemini: 'gemini-flash-latest', claude: 'claude-sonnet-5-5' };
const COLS = ['cCode', 'cName', 'cCurDr', 'cCurCr', 'cPrvDr', 'cPrvCr', 'cMovDr', 'cMovCr'];
let tbRows = [];

// ================================================================ UI helpers
function log(msg, cls) { const el = $('log'); el.className = cls || ''; el.textContent = msg; }
function done(id) { $(id).classList.add('done'); }
function busy(on) { document.querySelectorAll('button').forEach(b => (b.disabled = on)); }
async function guard(fn) {
  busy(true);
  try { await fn(); } catch (e) { console.error(e); log('เกิดข้อผิดพลาด: ' + (e && e.message ? e.message : e), 'bad'); } finally { busy(false); }
}
const store = {
  get(k) { try { return localStorage.getItem('fsaddin.' + k); } catch (e) { return null; } },
  set(k, v) { try { if (v === null) localStorage.removeItem('fsaddin.' + k); else localStorage.setItem('fsaddin.' + k, v); } catch (e) { /* ignore */ } },
};
// ================================================================ ความจำรายลูกค้า (จัด Group / ชื่อบรรทัด / ข้อมูลประกอบ ของปีก่อน)
const MEM_INPUT_KEYS = ['company', 'regno', 'regdate', 'addr1', 'addr2', 'business', 'director', 'director2', 'dirtitle', 'pend', 'pbegin', 'sme', 'par', 'paidsh', 'regsh', 'biztype'];
const MEM_INPUT_RE = /^(show_|dep_)/;
const normCo = s => String(s || '').replace(/บริษัท|จำกัด|\(มหาชน\)|มหาชน|ห้างหุ้นส่วน|หจก\.?|บจก\.?|co\.?|ltd\.?|limited|\s|\./gi, '').toLowerCase();
const normAcct = s => String(s || '').replace(/\s+/g, '').toLowerCase();
function memKeyFrom(company) { const k = normCo(company); return k ? 'mem.' + k : ''; }
function memLoad(company) { const k = memKeyFrom(company); if (!k) return null; try { return JSON.parse(store.get(k) || 'null'); } catch (e) { return null; } }
function memSave(company, patch) {
  const k = memKeyFrom(company); if (!k) return;
  const m = Object.assign({ g: {}, n: {}, byName: {}, inputs: {} }, memLoad(company) || {});
  if (patch.acc) patch.acc.forEach(a => { if (C.GROUP_BY_NAME[a.group]) { m.g[a.code] = a.group; m.byName[normAcct(a.tbName || a.name)] = a.group; if (a.name) m.n[a.code] = a.name; } });
  if (patch.inputs) Object.assign(m.inputs, patch.inputs);
  if (patch.next) m.next = patch.next;
  if (patch.year) m.year = patch.year;
  m.at = new Date().toISOString().slice(0, 10); m.company = company;
  store.set(k, JSON.stringify(m));
  showMem(company);
}
/** ปี พ.ศ. จากชื่อไฟล์ เช่น "งบทดลอง 09-12-69.xlsx" → 2569, "TB2568.xlsx" → 2568 */
function yearFromFileName() {
  let name = '';
  try { name = decodeURIComponent((Office.context && Office.context.document && Office.context.document.url) || ''); } catch (e) { name = ''; }
  name = name.split(/[\\/]/).pop().replace(/\?.*$/, '');
  let m = name.match(/(?:^|\D)\d{1,2}[-._]\d{1,2}[-._](\d{2}|\d{4})(?:\D|$)/);
  if (m) { let y = +m[1]; if (y < 100) y += 2500; if (y < 2400) y += 543; return y; }
  m = name.match(/(25[5-9]\d)/); if (m) return +m[1];
  return 0;
}
async function companyNow() {
  let co = (tbRows && C.detectMeta(tbRows).company) || '';
  if (!co) await Excel.run(async ctx => { const m = await readOldInputs(ctx); const c = m.get('company'); if (c && c.c) co = String(c.c); }).catch(() => {});
  if (!co && $('p_company')) co = $('p_company').value;
  return co;
}
function showMem(company) {
  const el = $('memInfo'); if (!el) return;
  const m = memLoad(company);
  el.innerHTML = m ? `🧠 จำการจัดของ <b>${esc(m.company || company)}</b> ไว้ ${Object.keys(m.g).length} บัญชี · ข้อมูลประกอบ ${Object.keys(m.inputs).length} ช่อง (อัปเดต ${esc(m.at || '')})` : (company ? `ยังไม่มีความจำของ ${esc(company)} — ครั้งแรกใช้กฎผังบัญชี แล้วระบบจะจำ Group ที่คุณแก้ไว้ใช้ปีหน้า` : '');
}
let XLSXlib = null;
function loadXLSX() {
  if (window.XLSX) return Promise.resolve(window.XLSX);
  return new Promise((res, rej) => { const s = document.createElement('script'); s.src = 'https://cdn.jsdelivr.net/npm/xlsx@0.18.5/dist/xlsx.full.min.js'; s.onload = () => res(window.XLSX); s.onerror = () => rej(new Error('โหลดตัวอ่าน .xlsx ไม่ได้ — เครือข่ายอาจบล็อก cdn.jsdelivr.net')); document.head.appendChild(s); });
}
/** นำเข้าจากไฟล์งบปีก่อนที่ออกจาก Add-in: Mapping (Group/ชื่อ) + ข้อมูลประกอบ + ตัวเลขปีก่อนในงบกำไรขาดทุน */
const PY_PL = [[/^รายได้จากการ(ขาย|ให้บริการ|บริการ|รับเหมา)|^รายได้จากการขายและการให้บริการ|^รายได้จากสัญญา/, 'py_sales'], [/^รายได้อื่น/, 'py_oi'], [/^ต้นทุน(ขาย|การให้บริการ|บริการ|งาน|การก่อสร้าง)/, 'py_cogs'],
  [/^ค่าใช้จ่ายในการขาย/, 'py_sell'], [/^ค่าใช้จ่ายในการบริหาร/, 'py_adm'], [/^ต้นทุนทางการเงิน|^ดอกเบี้ยจ่าย/, 'py_fin'], [/^(ค่าใช้จ่าย)?ภาษีเงินได้/, 'py_tax']];
/** อ่านตัวเลข "ปีนี้" (คอลัมน์แรกที่เป็นตัวเลข หลังป้ายชื่อ) จากงบของไฟล์ปีก่อน — ใช้ได้ทั้งไฟล์ของ Add-in และงบที่คนทำ */
function readPrevStatements(pl, bs) {
  const out = {}; let year = 0;
  const label = r => String(r.slice(0, 4).find(v => typeof v === 'string' && v.trim()) || '').trim();
  const firstNum = r => { for (let j = 4; j < Math.min(r.length, 9); j++) if (typeof r[j] === 'number') return r[j]; return undefined; };
  (pl || []).forEach(r => { const l = label(r), v = firstNum(r); const hit = PY_PL.find(([re]) => re.test(l)); if (hit && v !== undefined && !(hit[1] in out)) out[hit[1]] = Math.round(v * 100) / 100; });
  let prevLbl = '';
  (bs || []).forEach(r => {
    const l = label(r), v = firstNum(r);
    if (!year) { const y = r.slice(4, 9).find(x => typeof x === 'number' && x > 2400 && x < 2700); if (y) year = y; }
    if (v !== undefined) {
      if (/^รวมสินทรัพย์$/.test(l)) out.py_ta = v;
      if (/^รวมหนี้สิน$/.test(l)) out.py_tl = v;
      if (/^ยังไม่ได้จัดสรร|^กำไร.*สะสม|^ขาดทุนสะสม/.test(l)) out.py_re = v;
      const ctx = prevLbl + ' ' + l;
      if (/หนึ่งปี/.test(ctx) && /เช่า/.test(ctx)) out.hpprv = v;
      else if (/หนึ่งปี/.test(ctx) && /กู้/.test(ctx)) out.loanprv = v;
    }
    if (l) prevLbl = l;
  });
  Object.keys(out).forEach(k => { if (typeof out[k] === 'number') out[k] = Math.round(out[k] * 100) / 100; });
  return { inputs: out, year };
}
/** นำเข้าจากไฟล์งบปีก่อน: ของ Add-in (ได้ Group + ข้อมูลประกอบ + ตัวเลข) หรือที่คนทำ (ได้ตัวเลขปีก่อน + ยอดตรวจยอดยกมา) */
async function importPrevFile() {
  const f = $('prevFile').files[0]; if (!f) return;
  const X = await loadXLSX();
  const wb = X.read(await f.arrayBuffer(), { type: 'array' });
  const sheet = n => wb.Sheets[n] ? X.utils.sheet_to_json(wb.Sheets[n], { header: 1, raw: true, defval: '' }) : null;
  const find = re => { const n = wb.SheetNames.find(x => re.test(x)); return n ? sheet(n) : null; };
  const map = sheet(SH.MAP), inp = sheet(SH.INP);
  const pl = sheet(SH.PL) || find(/กำไรขาดทุน(?!.*เดือน)/), bs = sheet(SH.BS) || find(/ฐานะการเงิน|งบดุล/);
  if (!map && !pl && !bs) throw new Error(`ไฟล์ ${f.name} ไม่มีงบการเงิน (หาชีตงบกำไรขาดทุน / งบฐานะการเงินไม่เจอ)`);
  const acc = (map || []).slice(1).filter(r => String(r[0]).trim()).map(r => ({ code: String(r[0]).trim(), name: String(r[1] || ''), tbName: String(r[1] || ''), group: String(r[2] || '').trim() }));
  const inputs = {}; let company = '';
  (inp || []).forEach(r => { const k = String(r[0] || '').trim(); const v = r[2]; if (!k || v === '' || v === undefined) return; if (k === 'company') company = String(v);
    if (MEM_INPUT_KEYS.includes(k) || MEM_INPUT_RE.test(k)) inputs[k] = v; });
  const st = readPrevStatements(pl, bs);
  if (!company && bs && bs[0]) company = String(bs[0].find(v => typeof v === 'string' && /บริษัท|ห้าง/.test(v)) || '').trim();
  const co = company || await companyNow();
  if (!co) throw new Error('ไม่รู้ชื่อบริษัท — กรอกชื่อในขั้นที่ 2 ก่อน');
  memSave(co, { acc: acc.filter(a => C.GROUP_BY_NAME[a.group]), inputs, next: { year: st.year ? st.year + 1 : 0, inputs: st.inputs } });
  const nGroup = acc.filter(a => C.GROUP_BY_NAME[a.group]).length;
  log(`นำเข้าจาก ${f.name}${map ? '' : ' (งบที่คนทำ)'}: ` + (nGroup ? `จัด Group ${nGroup} บัญชี · ` : '') +
    `ตัวเลขปีก่อน ${Object.keys(st.inputs).length} รายการ${st.year ? ` (งบปี ${st.year} → ใช้เป็นปีก่อนของปี ${st.year + 1})` : ''} → กด "สร้างงบ" ได้เลย` +
    (st.inputs.py_ta ? `\nจะตรวจยอดยกมากับงบปีก่อน: รวมสินทรัพย์ ${fmtN(st.inputs.py_ta)}` : ''), 'ok');
}

function cfgFromUI() {
  const v = id => parseInt($(id).value, 10) || 0;
  return { code: v('cCode'), name: v('cName'), curDr: v('cCurDr'), curCr: v('cCurCr'), prvDr: v('cPrvDr'), prvCr: v('cPrvCr'), movDr: v('cMovDr'), movCr: v('cMovCr'), start: v('start') || 1 };
}
const fmtN = v => Number(v).toLocaleString('th-TH', { minimumFractionDigits: 2, maximumFractionDigits: 2 });
const esc = s => String(s ?? '').replace(/[&<>"]/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]));

// ================================================================ Excel helpers
async function usedValues(ctx, name, what) {
  const ws = ctx.workbook.worksheets.getItem(name);
  const used = ws.getUsedRangeOrNullObject(true);
  used.load('rowIndex,columnIndex,rowCount,columnCount');
  await ctx.sync();
  if (used.isNullObject) return [];
  const all = ws.getRangeByIndexes(0, 0, used.rowIndex + used.rowCount, used.columnIndex + used.columnCount);
  all.load(what || 'values');
  await ctx.sync();
  return all[what || 'values'];
}
async function sheetExists(ctx, name) {
  const ws = ctx.workbook.worksheets.getItemOrNullObject(name);
  await ctx.sync();
  return !ws.isNullObject;
}
const MARK_CELL = 'AZ1', MARK = 'fs-addin';
/**
 * ล้างชีตเดิม (ไม่ลบ เพื่อไม่ให้สูตรในชีตอื่นที่อ้างถึงกลายเป็น #REF!) หรือสร้างใหม่
 * ป้องกันการเขียนทับชีตที่ผู้ใช้ทำเอง: ล้างได้เฉพาะชีตที่ Add-in สร้าง (มีเครื่องหมายที่ AZ1) หรือชีตว่าง
 */
async function cleanSheet(ctx, name) {
  const ws = ctx.workbook.worksheets.getItemOrNullObject(name);
  await ctx.sync();
  if (ws.isNullObject) { const n = ctx.workbook.worksheets.add(name); n.getRange(MARK_CELL).values = [[MARK]]; n.getRange(MARK_CELL).format.font.color = '#FFFFFF'; return n; }
  const mark = ws.getRange(MARK_CELL); mark.load('values');
  const a1 = ws.getRange('A1'); a1.load('values');
  const used = ws.getUsedRangeOrNullObject(true); used.load('address');
  await ctx.sync();
  const owned = mark.values[0][0] === MARK || used.isNullObject || (name === SH.MAP && a1.values[0][0] === 'รหัสบัญชี');
  if (!owned) throw new Error(`ไฟล์นี้มีชีต "${name}" ที่ไม่ได้สร้างโดย Add-in อยู่แล้ว — เพื่อไม่ให้เขียนทับงานเดิม ให้เปลี่ยนชื่อชีตนั้นก่อน (เช่น "${name} (เดิม)") หรือวาง TB ในไฟล์ใหม่`);
  const all = ws.getRange();
  try { all.conditionalFormats.clearAll(); } catch (e) { /* older API */ }
  try { all.dataValidation.clear(); } catch (e) { /* older API */ }
  try { all.unmerge(); } catch (e) { /* ignore */ }
  all.clear('All');
  try { ws.freezePanes.unfreeze(); } catch (e) { /* ignore */ }
  try { ws.horizontalPageBreaks.removePageBreaks(); } catch (e) { /* ignore */ }
  ws.getRange(MARK_CELL).values = [[MARK]]; ws.getRange(MARK_CELL).format.font.color = '#FFFFFF';
  await ctx.sync();
  return ws;
}
/** ตรวจล่วงหน้าว่าจะไม่ทับชีตของผู้ใช้ (เรียกก่อนเริ่มเขียนอะไร) */
async function assertCanWrite(ctx, names) {
  for (const name of names) {
    const ws = ctx.workbook.worksheets.getItemOrNullObject(name);
    await ctx.sync();
    if (ws.isNullObject) continue;
    const mark = ws.getRange(MARK_CELL); mark.load('values');
    const a1 = ws.getRange('A1'); a1.load('values');
    const used = ws.getUsedRangeOrNullObject(true); used.load('address');
    await ctx.sync();
    const owned = mark.values[0][0] === MARK || used.isNullObject || (name === SH.MAP && a1.values[0][0] === 'รหัสบัญชี');
    if (!owned) throw new Error(`ไฟล์นี้มีชีต "${name}" ที่ไม่ได้สร้างโดย Add-in อยู่แล้ว — เพื่อไม่ให้เขียนทับงานเดิม ให้เปลี่ยนชื่อชีตนั้นก่อน (เช่น "${name} (เดิม)") หรือวาง TB ในไฟล์ใหม่`);
  }
}
// ความกว้าง Excel (หน่วยตัวอักษร) → พอยต์ ใช้สูตรเดียวกับ core.js เพื่อให้หน้ากระดาษคำนวณตรง
const widthPt = chars => Math.floor(chars * 7 + 5) * 0.75;
function setWidths(ws, widths) { Object.entries(widths || {}).forEach(([col, w]) => { ws.getRange(`${col}:${col}`).format.columnWidth = widthPt(w); }); }
function setWidthsPt(ws, pts) { Object.entries(pts || {}).forEach(([col, p]) => { ws.getRange(`${col}:${col}`).format.columnWidth = p; }); }
function chunk(arr, n) { const out = []; for (let i = 0; i < arr.length; i += n) out.push(arr.slice(i, i + n)); return out; }

/** ใช้รูปแบบกับหลายเซลล์พร้อมกัน (style tokens ตาม core: b u i c num pct int bt bb bd grey red in) */
function applyStyle(rangeAreasOrRange, tokens) {
  const t = new Set(tokens.split(/\s+/).filter(Boolean));
  const f = rangeAreasOrRange.format;
  if (t.has('b')) f.font.bold = true;
  if (t.has('i')) f.font.italic = true;
  if (t.has('u')) f.font.underline = 'Single';
  if (t.has('grey')) f.font.color = '#808080';
  if (t.has('red')) f.font.color = '#C00000';
  if (t.has('c')) f.horizontalAlignment = 'Center';
  if (t.has('num')) rangeAreasOrRange.numberFormat = [[NUMFMT]];
  if (t.has('pct')) rangeAreasOrRange.numberFormat = [[PCTFMT]];
  if (t.has('int')) rangeAreasOrRange.numberFormat = [['0']];
  if (t.has('bt')) f.borders.getItem('EdgeTop').style = 'Continuous';
  if (t.has('bd')) f.borders.getItem('EdgeBottom').style = 'Double';
  else if (t.has('bb')) f.borders.getItem('EdgeBottom').style = 'Continuous';
}

/** เขียนชีตแบบ layout (งบ/หมายเหตุ/รายละเอียด) */
async function writeLayout(ctx, sh) {
  const ws = await cleanSheet(ctx, sh.name);
  const last = sh.lastRow;
  const maxCol = Math.max(...sh.cells.map(c => C.colNum(c[1])), C.colNum(sh.printCols));
  const grid = Array.from({ length: last }, () => Array(maxCol).fill(''));
  sh.cells.forEach(([r, col, v]) => { if (v !== null && v !== undefined && v !== '') grid[r - 1][C.colNum(col) - 1] = v; });
  const all = ws.getRangeByIndexes(0, 0, last, maxCol);
  all.format.font.name = sh.font.name;
  all.format.font.size = sh.font.size;
  all.format.rowHeight = sh.rowHeight;
  ws.showGridlines = false;
  setWidthsPt(ws, sh.widthsPt);
  // แถวเส้นใต้หัวรายงานของทุกหน้าเตี้ย (ตามแทมเพลต)
  sh.heights.forEach((h, i) => { if (h !== sh.rowHeight) ws.getRange(`A${i + 1}`).format.rowHeight = h; });
  (sh.hiddenCols || []).forEach(c => { ws.getRange(`${c}:${c}`).columnHidden = true; });
  await ctx.sync();
  all.formulas = grid;
  await ctx.sync();
  // รูปแบบ: รวมเซลล์ที่ใช้ style เดียวกัน
  const byStyle = new Map();
  sh.cells.forEach(([r, col, , st]) => { if (st) { if (!byStyle.has(st)) byStyle.set(st, []); byStyle.get(st).push(col + r); } });
  for (const [st, addrs] of byStyle) {
    chunk(addrs, 60).forEach(part => {
      if (ws.getRanges) {
        const ra = ws.getRanges(part.join(','));
        // numberFormat ใช้กับ RangeAreas ไม่ได้ทุกเวอร์ชัน → แยกเป็นทีละเซลล์สำหรับรูปแบบตัวเลข
        if (/num|pct|int/.test(st)) part.forEach(a => applyStyle(ws.getRange(a), st));
        else applyStyle(ra, st);
      } else part.forEach(a => applyStyle(ws.getRange(a), st));
    });
  }
  await ctx.sync();
  sh.merges.forEach(m => { try { ws.getRange(m).merge(false); ws.getRange(m).format.horizontalAlignment = 'Center'; } catch (e) { /* ignore */ } });
  try {
    sh.breaks.forEach(b => ws.horizontalPageBreaks.add(`A${b + 1}`));
    ws.pageLayout.setPrintArea(`A1:${sh.printCols}${last}`);
    ws.pageLayout.orientation = Excel.PageOrientation.portrait;
    ws.pageLayout.paperSize = Excel.PaperType.a4;
    ws.pageLayout.zoom = { scale: sh.scale };
    const m = sh.margins;
    ws.pageLayout.leftMargin = m.left * 72; ws.pageLayout.rightMargin = m.right * 72; ws.pageLayout.topMargin = m.top * 72; ws.pageLayout.bottomMargin = m.bottom * 72;
    ws.pageLayout.headerMargin = m.header * 72; ws.pageLayout.footerMargin = m.footer * 72;
    ws.pageLayout.centerHorizontally = false;
  } catch (e) { console.warn('pageLayout', e); }
  await ctx.sync();
  return ws;
}

/** เขียนชีตแบบตาราง (ตรวจสอบ / ข้อมูลประกอบ) */
async function writeTable(ctx, sh, opts) {
  const ws = await cleanSheet(ctx, sh.name);
  const rows = sh.table; const n = rows.length; const w = Math.max(...rows.map(r => r.length));
  const grid = rows.map(r => { const x = r.slice(); while (x.length < w) x.push(''); return x.map(v => v ?? ''); });
  const rg = ws.getRangeByIndexes(0, 0, n, w);
  rg.format.font.name = WORK_FONT; rg.format.font.size = 10;
  if (opts && opts.textCols) opts.textCols.forEach(c => { ws.getRange(`${c}1:${c}${n}`).numberFormat = Array(n).fill(['@']); });
  if (opts && opts.textCells) opts.textCells.forEach(a => { ws.getRange(a).numberFormat = [['@']]; });   // เลขทะเบียน/ครั้งที่ประชุม ไม่ให้ Excel แปลงเป็นตัวเลข/วันที่
  rg.formulas = grid;
  setWidths(ws, sh.widths);
  await ctx.sync();
  return ws;
}

// ================================================================ Step 1
async function loadSheets() {
  await Excel.run(async ctx => {
    const wss = ctx.workbook.worksheets; wss.load('items/name');
    const act = ctx.workbook.worksheets.getActiveWorksheet(); act.load('name');
    await ctx.sync();
    const skip = new Set(Object.values(SH));
    const names = wss.items.map(w => w.name).filter(n => !skip.has(n) && n !== 'VAT_AI' && !/^ผลตรวจ VAT/.test(n));
    const sel = $('sheet'); sel.innerHTML = '';
    names.forEach(n => sel.add(new Option(n, n)));
    const saved = store.get('sheet');
    sel.value = names.includes(act.name) ? act.name : (names.includes(saved) ? saved : names[0] || '');
  });
  await readTB(true);
}

async function readTB(autodetect) {
  const name = $('sheet').value;
  if (!name) { log('ไม่พบชีตงบทดลอง', 'bad'); return; }
  await Excel.run(async ctx => { tbRows = await usedValues(ctx, name); });
  const ncol = Math.max(8, ...tbRows.slice(0, 10).map(r => r.length));
  const opts = [['0', '— ไม่มี —']];
  for (let j = 1; j <= ncol; j++) {
    const head = tbRows.slice(0, 2).map(r => String((r || [])[j - 1] || '').trim()).filter(Boolean).join(' / ');
    opts.push([String(j), C.colLetter(j) + (head ? ' · ' + head.slice(0, 26) : '')]);
  }
  COLS.forEach(id => { const s = $(id); const keep = s.value; s.innerHTML = ''; opts.forEach(([v, t]) => s.add(new Option(t, v))); s.value = keep || '0'; });
  if (autodetect) {
    const cfg = C.detectLayout(tbRows);
    $('cCode').value = cfg.code; $('cName').value = cfg.name;
    $('cCurDr').value = cfg.curDr; $('cCurCr').value = cfg.curCr;
    $('cPrvDr').value = cfg.prvDr; $('cPrvCr').value = cfg.prvCr;
    $('cMovDr').value = cfg.movDr; $('cMovCr').value = cfg.movCr;
    $('start').value = cfg.start;
  }
  const acc = C.readAccounts(tbRows, cfgFromUI());
  const cur = Math.round(acc.reduce((s, a) => s + a.cur, 0) * 100) / 100 + 0;
  const meta = C.detectMeta(tbRows);
  $('tbInfo').innerHTML = `${esc(meta.company || '')} · พบ <b>${acc.length}</b> บัญชีหลัก · เดบิต−เครดิตปีนี้ = ` +
    `<span class="${Math.abs(cur) < 0.01 ? 'ok' : 'bad'}">${fmtN(cur)}</span>` + (Math.abs(cur) < 0.01 ? ' ✔ สมดุล' : ' ✘ ไม่สมดุล — ตรวจคอลัมน์');
  store.set('sheet', name);
  if (acc.length) done('c1');
}

// ================================================================ Step 2: Mapping
async function readMapping(ctx) {
  if (!(await sheetExists(ctx, SH.MAP))) return null;
  const vals = await usedValues(ctx, SH.MAP);
  const out = new Map();
  vals.slice(1).forEach(r => {
    const code = String(r[0] ?? '').trim();
    if (code) out.set(code, { code, name: String(r[1] ?? ''), group: String(r[2] ?? '').trim(), src: String(r[3] ?? ''), ruleG: String(r[12] ?? '').trim(), cur: Number(r[4]) || 0, prv: Number(r[5]) || 0, dr: Number(r[6]) || 0, cr: Number(r[7]) || 0 });
  });
  return out;
}
async function readAje(ctx) {
  if (!(await sheetExists(ctx, SH.AJE))) return [];
  const vals = await usedValues(ctx, SH.AJE);
  return vals.slice(C.AJE_FIRST - 1).filter(r => String(r[1] ?? '').trim()).map(r => ({ code: String(r[1]).trim(), name: r[2], curDr: r[3], curCr: r[4], prvDr: r[5], prvCr: r[6] }));
}
async function ensureAje(ctx) {
  if (await sheetExists(ctx, SH.AJE)) return;
  const ws = ctx.workbook.worksheets.add(SH.AJE);
  ws.getRange(MARK_CELL).values = [[MARK]]; ws.getRange(MARK_CELL).format.font.color = '#FFFFFF';
  const t = C.ajeTemplate();
  const rg = ws.getRange(`A1:H${t.rows.length}`);
  rg.formulas = t.rows;
  ws.getRange(`A1:H${t.last}`).format.font.name = WORK_FONT;
  ws.getRange(`B1:B${t.last}`).numberFormat = Array(t.last).fill(['@']);
  ws.getRange(`D${t.first}:G${t.last}`).numberFormat = Array(t.last - t.first + 1).fill([NUMFMT, NUMFMT, NUMFMT, NUMFMT]);
  ws.getRange(`D2:G2`).numberFormat = [[NUMFMT, NUMFMT, NUMFMT, NUMFMT]];
  ws.getRange('A1').format.font.bold = true;
  ws.getRange('A2:H2').format.font.bold = true;
  const h = ws.getRange('A4:H4'); h.format.fill.color = '#1F4E78'; h.format.font.color = '#FFFFFF'; h.format.font.bold = true;
  ws.getRange(`B${t.first}:G${t.last}`).format.fill.color = '#FFF2CC';
  setWidths(ws, { A: 7, B: 14, C: 40, D: 15, E: 15, F: 15, G: 15, H: 50 });
  ws.freezePanes.freezeRows(4);
  await ctx.sync();
}

async function buildMapping() {
  const cfg = cfgFromUI();
  if (!cfg.code || !cfg.curDr || !cfg.curCr) throw new Error('กรุณาเลือกคอลัมน์รหัสบัญชีและยอดปีนี้');
  await readTB(false);
  let kept = 0, ruled = 0, blank = 0, fromMem = 0, acc;
  await Excel.run(async ctx => {
    await assertCanWrite(ctx, [SH.MAP]);
    await ensureAje(ctx);
    acc = C.mergeAje(C.readAccounts(tbRows, cfg), await readAje(ctx));
    if (!acc.length) throw new Error('ไม่พบบัญชีในชีตที่เลือก — ตรวจคอลัมน์รหัสและแถวแรกของข้อมูล');
    const old = await readMapping(ctx) || new Map();
    const co = await companyNow();
    const mem = memLoad(co) || { g: {}, n: {}, byName: {} };
    acc.forEach(a => {
      const o = old.get(a.code);
      a.tbName = a.name;
      // Group ที่มาจากกฎและผู้ใช้ไม่ได้แก้ → จัดใหม่ตามกฎล่าสุด · ที่ผู้ใช้แก้เอง/จำจากปีก่อน → คงไว้
      const userSet = o && C.GROUP_BY_NAME[o.group] && !(o.src === 'กฎผังบัญชี' && o.ruleG && o.ruleG === o.group);
      if (userSet) { a.group = o.group; a.src = (o.src === 'กฎผังบัญชี' ? 'ผู้ใช้' : o.src) || 'ผู้ใช้'; if (o.name) a.name = a.disp = o.name; kept++; return; }
      if (o && o.name && o.name !== a.name) a.name = a.disp = o.name;
      const mg = mem.g[a.code] || mem.byName[normAcct(a.name)];
      if (C.GROUP_BY_NAME[mg]) { a.group = mg; a.src = 'ปีก่อน'; if (mem.n[a.code]) a.name = a.disp = mem.n[a.code]; fromMem++; return; }
      a.group = C.ruleGroup(a.code, a.name);
      a.src = a.group ? 'กฎผังบัญชี' : '';
      a.group ? ruled++ : blank++;
    });
    await writeMapping(ctx, acc, cfg);
  });
  showMem(await companyNow());
  log(`จัด Group แล้ว ${acc.length} บัญชี · ใช้ของเดิม ${kept} · จำจากปีก่อน ${fromMem} · ตามกฎผังบัญชี ${ruled} · ยังว่าง ${blank}` +
    (blank ? '\n→ เลือก Group เองในชีต Mapping หรือให้ AI จัด' : ''), blank ? '' : 'ok');
  done('c3');
}

async function writeMapping(ctx, acc, cfg) {
  const ws = await cleanSheet(ctx, SH.MAP);
  const tb = { sheet: $('sheet').value, codeCol: cfg.code, curDr: cfg.curDr, curCr: cfg.curCr, prvDr: cfg.prvDr, prvCr: cfg.prvCr, movDr: cfg.movDr, movCr: cfg.movCr, start: cfg.start, end: tbRows.length + 300 };
  const rows = C.mappingTable(tb, acc);
  const n = rows.length;
  ws.getRange(`A1:H${n + 200}`).format.font.name = WORK_FONT;
  ws.getRange(`A1:A${n + 200}`).numberFormat = Array(n + 200).fill(['@']);
  ws.getRange(`A1:H${n}`).formulas = rows;
  ws.getRange(`E2:H${n + 200}`).numberFormat = Array(n + 199).fill([NUMFMT, NUMFMT, NUMFMT, NUMFMT]);
  const hdr = ws.getRange('A1:H1');
  hdr.format.fill.color = '#1F4E78'; hdr.format.font.color = '#FFFFFF'; hdr.format.font.bold = true; hdr.format.wrapText = true;
  ws.getRange(`C2:C${n + 200}`).format.fill.color = '#FFF2CC';
  const gl = [['รายการ Group', 'หมวด']].concat(C.GROUPS.map(g => [g.name, g.sec]));
  const gr = ws.getRange(`K1:L${gl.length}`); gr.values = gl; gr.format.font.name = WORK_FONT;
  ws.getRange('K1:L1').format.font.bold = true;
  try {
    const dv = ws.getRange(`C2:C${n + 200}`).dataValidation;
    dv.clear();
    dv.rule = { list: { inCellDropDown: true, source: `=$K$2:$K$${gl.length}` } };
  } catch (e) { console.warn('dataValidation', e); }
  setWidths(ws, { A: 13, B: 42, C: 46, D: 11, E: 17, F: 17, G: 15, H: 15, I: 2, J: 2, K: 46, L: 6 });
  // คอลัมน์ M (ซ่อน): Group ที่กฎให้ไว้ตอนเขียน — ถ้าผู้ใช้ไม่ได้แก้ รอบหน้าใช้กฎใหม่ได้ (กฎฉลาดขึ้น) ถ้าแก้แล้วจะคงค่าของผู้ใช้
  const ruleCol = [['กฎ']].concat(acc.map(a => [a.src === 'กฎผังบัญชี' ? a.group : '']));
  ws.getRange(`M1:M${ruleCol.length}`).values = ruleCol;
  ws.getRange('M:M').columnHidden = true;
  ws.freezePanes.freezeRows(1);
  ws.activate();
  await ctx.sync();
}

// ================================================================ AI
// รุ่น Gemini ที่ลองตามลำดับ (key ใหม่ใช้รุ่น 2.5 ไม่ได้แล้ว) — ถ้ารุ่นแรกใช้ไม่ได้จะลองรุ่นถัดไปเอง
const GEMINI_FALLBACK = ['gemini-flash-latest', 'gemini-3.8-flash', 'gemini-3.5-flash', 'gemini-3.5-flash-lite'];
const OLD_MODELS = ['gemini-2.5-flash', 'gemini-2.5-flash-lite', 'gemini-2.0-flash'];

/** แปล error จาก AI เป็นข้อความที่บอกวิธีแก้ */
function aiError(prov, status, msg) {
  const m = String(msg || '');
  if (status === 400 && /API key not valid|API_KEY_INVALID/i.test(m)) return 'API key ไม่ถูกต้อง — คัดลอก key ใหม่จาก aistudio.google.com/apikey แล้ววางอีกครั้ง';
  if (status === 401 || /invalid x-api-key|authentication/i.test(m)) return 'API key ไม่ถูกต้องหรือหมดอายุ — สร้าง key ใหม่แล้ววางอีกครั้ง';
  if (status === 403) return 'API key นี้ไม่มีสิทธิ์ใช้งาน — ตรวจว่าเปิดใช้ Gemini API ในโปรเจกต์ของ key แล้ว (' + m.slice(0, 120) + ')';
  if (status === 429 || /quota|rate limit|RESOURCE_EXHAUSTED/i.test(m)) return 'ใช้ AI เกินโควตาชั่วคราว — รอ 1–2 นาทีแล้วลองใหม่ (key ฟรีมีจำกัดจำนวนครั้งต่อนาที)';
  if (status === 413 || /too large|request payload size/i.test(m)) return 'ไฟล์ใหญ่เกินไป — ลองสแกนใหม่ให้เล็กลง หรือส่งเฉพาะหน้าที่ 1–2';
  if (/credit balance|billing/i.test(m)) return 'บัญชี AI ยังไม่มีเครดิต — เติมเครดิตในหน้า Billing ของผู้ให้บริการ หรือเปลี่ยนไปใช้ Gemini (มีแบบฟรี)';
  return (prov === 'gemini' ? 'Gemini' : 'Claude') + ` ตอบกลับผิดพลาด (${status}): ${m.slice(0, 200)}`;
}
async function postJSON(url, headers, body) {
  let res;
  try { res = await fetch(url, { method: 'POST', headers, body: JSON.stringify(body) }); }
  catch (e) { throw new Error('เชื่อมต่อ AI ไม่ได้ — อินเทอร์เน็ตหลุด หรือเครือข่ายบริษัทบล็อกเว็บ AI (ให้ IT อนุญาต generativelanguage.googleapis.com / api.anthropic.com)'); }
  let j = {}; try { j = await res.json(); } catch (e) { /* ignore */ }
  return { res, j };
}
/** opts: { model: บังคับรุ่น (ไม่เปลี่ยนช่อง Model หลัก), usage: {in,out,calls} สะสม token } */
async function callAI(prompt, file, opts) {
  opts = opts || {};
  const fail = (prov, status, msg) => { const e = new Error(aiError(prov, status, msg)); e.status = status; return e; };
  const prov = $('aiProv').value, key = $('aiKey').value.trim();
  if (!key) throw new Error('ยังไม่ได้ใส่ API key — เปิด "⚙️ ตั้งค่า AI" ท้ายแผง แล้ววาง key (Gemini ขอฟรีที่ aistudio.google.com/apikey)');
  rememberAI();
  if (prov === 'gemini') {
    const parts = file ? [{ inline_data: { mime_type: file.mime, data: file.b64 } }, { text: prompt }] : [{ text: prompt }];
    const typed = opts.model || $('aiModel').value.trim();
    const models = [...new Set([typed && !OLD_MODELS.includes(typed) ? typed : null, ...(opts.model ? [] : GEMINI_FALLBACK), ...(opts.model ? ['gemini-3.5-flash-lite', 'gemini-flash-lite-latest', 'gemini-flash-latest'] : [])].filter(Boolean))];
    let last = '';
    for (const model of models) {
      const { res, j } = await postJSON(`https://generativelanguage.googleapis.com/v1beta/models/${encodeURIComponent(model)}:generateContent`,
        { 'Content-Type': 'application/json', 'x-goog-api-key': key },
        { contents: [{ parts }], generationConfig: { temperature: 0, responseMimeType: 'application/json' } });
      const msg = j.error && j.error.message;
      // รุ่นนี้ใช้ไม่ได้ (ไม่มี/ถูกปิด/จำกัดสิทธิ์) → ลองรุ่นถัดไป
      if (res.status === 404 || (!res.ok && /not found|not supported|no longer available|deprecated|not available|limited/i.test(msg || ''))) { last = `${model}: ${msg || res.status}`; continue; }
      if (!res.ok) throw fail('gemini', res.status, msg);
      if (opts.usage && j.usageMetadata) { opts.usage.in += j.usageMetadata.promptTokenCount || 0; opts.usage.out += (j.usageMetadata.candidatesTokenCount || 0) + (j.usageMetadata.thoughtsTokenCount || 0); opts.usage.calls++; opts.usage.model = model; }
      const cand = j.candidates && j.candidates[0];
      if (!cand || !cand.content) throw new Error('Gemini ไม่ตอบกลับ' + (j.promptFeedback && j.promptFeedback.blockReason ? ` (ถูกบล็อก: ${j.promptFeedback.blockReason})` : '') + ' — ลองไฟล์ที่ชัดขึ้น หรือเปลี่ยนไปใช้ Claude');
      if (model !== typed && !opts.model) { $('aiModel').value = model; store.set('model.gemini', model); }
      if (opts.model && model !== opts.model) opts.usedModel = model;
      return cand.content.parts.map(p => p.text || '').join('');
    }
    throw new Error('ไม่มีรุ่น Gemini ที่ key นี้ใช้ได้ — พิมพ์ชื่อรุ่นล่าสุดจาก ai.google.dev/gemini-api/docs/models ในช่อง Model (' + last.slice(0, 120) + ')');
  }
  const model = opts.model || $('aiModel').value.trim() || DEFAULT_MODEL.claude;
  const { res, j } = await postJSON('https://api.anthropic.com/v1/messages',
    { 'content-type': 'application/json', 'x-api-key': key, 'anthropic-version': '2023-06-01', 'anthropic-dangerous-direct-browser-access': 'true' },
    { model, max_tokens: 8000, temperature: 0, messages: [{ role: 'user', content: file
      ? [{ type: file.mime === 'application/pdf' ? 'document' : 'image', source: { type: 'base64', media_type: file.mime, data: file.b64 } }, { type: 'text', text: prompt }]
      : prompt }] });
  if (!res.ok) throw fail('claude', res.status, j.error && j.error.message);
  if (opts.usage && j.usage) { opts.usage.in += j.usage.input_tokens || 0; opts.usage.out += j.usage.output_tokens || 0; opts.usage.calls++; opts.usage.model = model; }
  return (j.content || []).map(c => c.text || '').join('');
}

function rememberAI() {
  if ($('aiRemember').checked) { store.set('key.' + $('aiProv').value, $('aiKey').value.trim()); store.set('remember', '1'); }
  else { store.set('key.gemini', null); store.set('key.claude', null); store.set('remember', null); }
  store.set('prov', $('aiProv').value); store.set('model.' + $('aiProv').value, $('aiModel').value.trim());
}
async function aiGroup() {
  await Excel.run(async ctx => {
    const map = await readMapping(ctx);
    if (!map) throw new Error('ยังไม่มีชีต Mapping — กดปุ่มจัด Group อัตโนมัติก่อน');
    const onlyBlank = $('aiOnlyBlank').checked;
    const todo = [...map.values()].filter(a => !onlyBlank || !a.group);
    if (!todo.length) { log('ไม่มีบัญชีที่ต้องให้ AI จัด ✔', 'ok'); return; }
    const result = {};
    for (let i = 0; i < todo.length; i += 120) {
      const part = todo.slice(i, i + 120);
      log(`กำลังส่งให้ AI จัด ${i + 1}-${i + part.length} จาก ${todo.length} บัญชี…`);
      // ส่งเฉพาะรหัส ชื่อบัญชีหลัก และด้านของยอด — ไม่ส่งจำนวนเงิน
      const items = part.map(a => ({ code: a.code, name: a.name, side: a.cur >= 0 ? 'Dr' : 'Cr' }));
      Object.assign(result, C.parseAi(await callAI(C.aiPrompt(items)), new Set(part.map(a => a.code))));
    }
    const ws = ctx.workbook.worksheets.getItem(SH.MAP);
    let n = 0;
    [...map.keys()].forEach((code, i) => {
      if (!result[code]) return;
      ws.getRange(`C${i + 2}:D${i + 2}`).values = [[result[code], 'AI']];
      ws.getRange(`C${i + 2}`).format.fill.color = '#E2EFDA';
      n++;
    });
    ws.activate();
    await ctx.sync();
    const miss = todo.length - n;
    log(`AI จัด Group ให้ ${n} บัญชี (ไฮไลต์สีเขียว)` + (miss ? ` · ยังไม่ได้ ${miss} บัญชี เลือกเองใน Mapping` : '') + '\nโปรดตรวจผลที่ AI จัดก่อนออกงบ', miss ? '' : 'ok');
  });
}

// ================================================================ Step 3: statements
async function readOldInputs(ctx) {
  const out = new Map();
  if (!(await sheetExists(ctx, SH.INP))) return out;
  const f = await usedValues(ctx, SH.INP, 'formulas');
  f.slice(1).forEach(r => { const k = String(r[0] ?? '').trim(); if (k) out.set(k, { c: r[2], d: r[3] }); });
  return out;
}

async function generateFS() {
  await Excel.run(async ctx => {
    const map = await readMapping(ctx);
    if (!map) throw new Error('ยังไม่มีชีต Mapping — ทำขั้นที่ 2 ก่อน');
    const acc = [...map.values()];
    const blank = acc.filter(a => !C.GROUP_BY_NAME[a.group]);
    if (blank.length) log(`⚠ มี ${blank.length} บัญชีที่ยังไม่มี Group (เช่น ${blank.slice(0, 3).map(a => a.code).join(', ')}) — ยอดจะไม่อยู่ในงบ`, 'bad');
    await assertCanWrite(ctx, [SH.INP, SH.COGS, SH.SA, SH.PL, SH.SCE, SH.BS, SH.NT, SH.TAX, SH.CK]);
    const meta = C.detectMeta(tbRows);
    // ปีบัญชีแบบคนดู: หัวงบทดลอง → ชื่อไฟล์ (เช่น งบทดลอง 09-12-69) → ปีถัดจากงบที่ทำครั้งก่อน
    let yearSrc = meta.yearBE ? 'หัวงบทดลอง' : '';
    if (!meta.yearBE) { const y = yearFromFileName(); if (y) { meta.yearBE = y; yearSrc = 'ชื่อไฟล์'; } }
    if (meta.yearBE) meta.yearForce = true;
    const oldInputs = await readOldInputs(ctx);
    const coName = (oldInputs.get('company') && oldInputs.get('company').c) || await companyNow();
    const memAll = memLoad(coName) || {};
    const memI = memAll.inputs || {};
    const isBlank = (k, o) => !o || o.c === '' || o.c === undefined || o.c === null || (/^(py_|hpprv|loanprv)/.test(k) && Number(o.c) === 0);
    Object.entries(memI).forEach(([k, v]) => { const o = oldInputs.get(k); if (isBlank(k, o)) oldInputs.set(k, Object.assign({}, o || {}, { c: v })); });
    if (!meta.yearBE && memAll.next && memAll.next.year) { meta.yearBE = memAll.next.year; yearSrc = 'ต่อจากงบปีก่อน'; }
    const yNow = meta.yearBE || Number((oldInputs.get('year') || {}).c) || 0;
    if (memAll.next && memAll.next.inputs && (!memAll.next.year || !yNow || memAll.next.year === yNow))
      Object.entries(memAll.next.inputs).forEach(([k, v]) => { const o = oldInputs.get(k); if (isBlank(k, o)) oldInputs.set(k, Object.assign({}, o || {}, { c: v })); });
    if (yearSrc) log(`ปีบัญชี ${meta.yearBE} (จาก${yearSrc})`, 'mut');
    pendingInputs.forEach((v, k) => { if (v !== '' && v !== undefined) oldInputs.set(k, Object.assign({}, oldInputs.get(k) || {}, { c: v })); });
    pendingInputs = new Map();
    await ensureCustomNotes(ctx);
    const customNotes = C.parseCustomNotes(await usedValues(ctx, SH.CN));
    log('กำลังสร้างงบ…');
    const wb = C.buildWorkbook(acc, meta, oldInputs, customNotes);
    // จำการจัด Group และข้อมูลประกอบของลูกค้ารายนี้ไว้ใช้ปีหน้า
    try {
      const keep = {}; oldInputs.forEach((o, k) => { if ((MEM_INPUT_KEYS.includes(k) || MEM_INPUT_RE.test(k)) && o && o.c !== '' && o.c !== undefined && !(typeof o.c === 'string' && o.c.startsWith('='))) keep[k] = o.c; });
      memSave(coName || (oldInputs.get('company') || {}).c, { acc, inputs: keep });
    } catch (e) { /* ignore */ }
    await refreshCustomNoteChoices(ctx, wb.noteChoices || []);
    const S = wb.sheets;
    // สร้างชีตทั้งหมดก่อน เพื่อให้สูตรที่อ้างข้ามชีตไม่ error
    for (const name of [SH.AJE, SH.INP, SH.COGS, SH.SA, SH.PL, SH.SCE, SH.BS, SH.NT, SH.TAX, SH.CK]) {
      if (name === SH.AJE) { await ensureAje(ctx); continue; }
      if (!(await sheetExists(ctx, name))) { const n = ctx.workbook.worksheets.add(name); n.getRange(MARK_CELL).values = [[MARK]]; }
    }
    await ctx.sync();
    // ข้อมูลประกอบ
    const inp = await writeTable(ctx, S.INP, { textCols: ['A'], textCells: S.INP.table.map((r, i) => C.INPUT_TEXT_KEYS.includes(r[0]) ? `C${i + 1}` : null).filter(Boolean) });
    const n = S.INP.table.length;
    inp.getRange('A1:D1').format.font.bold = true;
    inp.getRange('A1:D1').format.fill.color = '#1F4E78'; inp.getRange('A1:D1').format.font.color = '#FFFFFF';
    inp.getRange(`A2:A${n}`).format.font.color = '#A6A6A6';
    S.INP.table.forEach((r, i) => {
      if (i === 0) return;
      if (!r[0]) { const h = inp.getRange(`B${i + 1}:D${i + 1}`); h.format.font.bold = true; h.format.fill.color = '#DDEBF7'; }
      else {
        inp.getRange(`C${i + 1}`).format.fill.color = '#FFF2CC';
        if (/^(taxadd|taxless)/.test(r[0])) inp.getRange(`D${i + 1}`).format.fill.color = '#FFF2CC';
        if (/^(show_|sme$)/.test(r[0])) { try { inp.getRange(`C${i + 1}`).dataValidation.rule = { list: { inCellDropDown: true, source: 'ใช่,ไม่ใช่' } }; } catch (e) { /* ignore */ } }
        if (r[0] === 'biztype') { try { inp.getRange(`C${i + 1}`).dataValidation.rule = { list: { inCellDropDown: true, source: 'ขายสินค้า,ให้บริการ,ขายสินค้าและให้บริการ,รับเหมาก่อสร้าง' } }; } catch (e) { /* ignore */ } }
      }
    });
    inp.freezePanes.freezeRows(1);
    await ctx.sync();
    const steps = [['ต้นทุน', S.COGS], ['ขายและบริหาร', S.SA], ['กำไรขาดทุน', S.PL], ['การเปลี่ยนแปลง', S.SCE], ['ฐานะการเงิน', S.BS], ['หมายเหตุ', S.NT], ['ภาษี', S.TAX]];
    for (const [label, sh] of steps) { log(`กำลังเขียน ${label}…`); await writeLayout(ctx, sh); }
    // ตรวจสอบ
    const ck = await writeTable(ctx, S.CK);
    const m = S.CK.table.length;
    ck.getRange('A1').format.font.bold = true; ck.getRange('A1').format.font.size = 13;
    const h = ck.getRange('A3:C3'); h.format.fill.color = '#1F4E78'; h.format.font.color = '#FFFFFF'; h.format.font.bold = true;
    ck.getRange(`B4:B${m}`).numberFormat = Array(m - 3).fill(['#,##0.00;(#,##0.00);0']);
    const status = ck.getRange(`C4:C${m}`);
    try {
      const bad = status.conditionalFormats.add(Excel.ConditionalFormatType.containsText);
      bad.textComparison.format.font.color = '#C50F1F'; bad.textComparison.format.fill.color = '#FCE4D6';
      bad.textComparison.rule = { operator: Excel.ConditionalTextOperator.contains, text: '✘' };
      const ok = status.conditionalFormats.add(Excel.ConditionalFormatType.containsText);
      ok.textComparison.format.font.color = '#107C41'; ok.textComparison.format.fill.color = '#E2EFDA';
      ok.textComparison.rule = { operator: Excel.ConditionalTextOperator.contains, text: '✔' };
    } catch (e) { console.warn('cf', e); }
    status.format.font.bold = true;
    // เรียงชีต: งบ → รายละเอียด → ชีตทำงาน
    C.OUTPUT_ORDER.forEach((name, i) => { try { ctx.workbook.worksheets.getItem(name).position = i; } catch (e) { /* ignore */ } });
    ctx.workbook.worksheets.getItem(SH.BS).activate();
    await ctx.sync();
    done('c4');
    await showChecks(ctx, wb);
    try { await rememberResults(ctx, S, coName); } catch (e) { console.warn('remember', e); }
  });
}
/** จำตัวเลขปีนี้ (กำไรขาดทุน / รวมสินทรัพย์ หนี้สิน กำไรสะสม / ส่วนที่ถึงกำหนดใน 1 ปี) ไว้เป็นตัวเลขปีก่อนของปีหน้า */
async function rememberResults(ctx, S, coName) {
  if (!coName) return;
  const get = (sheet, col, row) => { const r = ctx.workbook.worksheets.getItem(sheet).getRange(`${col}${row}`); r.load('values'); return r; };
  const pl = { py_sales: 'sales', py_oi: 'oi', py_cogs: 'cogs', py_sell: 'sell', py_adm: 'adm', py_fin: 'fin', py_tax: 'tax' };
  const bs = { py_ta: 'ta', py_tl: 'tl', py_re: 're' };
  const reads = [];
  Object.entries(pl).forEach(([k, id]) => { if (S.PL.ids[id]) reads.push([k, get(SH.PL, 'F', S.PL.ids[id])]); });
  Object.entries(bs).forEach(([k, id]) => { if (S.BS.ids[id]) reads.push([k, get(SH.BS, 'F', S.BS.ids[id])]); });
  const inp = new Map(S.INP.table.map((r, i) => [r[0], i + 1]));
  [['hpprv', 'hpcur'], ['loanprv', 'loancur'], ['__year', 'year']].forEach(([k, src]) => { if (inp.has(src)) reads.push([k, get(SH.INP, 'C', inp.get(src))]); });
  await ctx.sync();
  const out = {}; let year = 0;
  reads.forEach(([k, r]) => { const v = r.values[0][0]; if (k === '__year') year = Number(v) || 0; else if (typeof v === 'number') out[k] = Math.round(v * 100) / 100; });
  memSave(coName, { next: { year: year ? year + 1 : 0, inputs: out }, year });
}

// ================================================================ Step 4
async function showChecks(ctx, wb) {
  const vals = await usedValues(ctx, SH.CK);
  let pass = 0, fail = 0;
  const items = [], warns = [];
  vals.forEach(r => {
    const s = String(r[2] || '');
    if (s.includes('✔')) { pass++; items.push(`<li class="ok">✔ ${esc(r[0])}</li>`); }
    else if (s.includes('✘')) { fail++; items.push(`<li class="bad">✘ ${esc(r[0])} <span class="mut">(${fmtN(r[1] || 0)})</span></li>`); }
    else if (String(r[0] || '').startsWith('•')) warns.push(`<li>⚠ ${esc(String(r[0]).slice(2))}</li>`);
  });
  $('checks').className = '';
  $('checks').innerHTML =
    `<div class="${fail ? 'bad' : 'ok'}"><b>${fail ? `ไม่ผ่าน ${fail} ข้อ` : 'ผ่านทุกข้อ'}</b> (ผ่าน ${pass}/${pass + fail})</div>` +
    `<ul class="res">${items.filter(x => x.includes('bad')).join('')}</ul>` +
    (warns.length ? `<div style="margin-top:8px"><b>สิ่งที่ควรทำต่อ</b></div><ul class="res">${warns.join('')}</ul>` : '') +
    `<details><summary>ดูรายการตรวจทั้งหมด</summary><ul class="res">${items.join('')}</ul></details>`;
  if (!fail) done('c5');
  const info = wb ? ` · หมายเหตุ ${wb.notes.length} ข้อ · ผู้ลงนาม ${wb.twoSigners ? 2 : 1} คน · สินค้า${wb.periodic ? 'ระบบสิ้นงวด' : 'ระบบต่อเนื่อง'}` : '';
  log((fail ? 'สร้างงบแล้ว แต่มีรายการตรวจไม่ผ่าน — ดูขั้นที่ 4' : 'สร้างงบการเงินเรียบร้อย ✔') + info, fail ? 'bad' : 'ok');
}

// ================================================================ หมายเหตุเพิ่มเติม (ผู้ใช้เขียนเอง)
/** ชีตหมายเหตุเพิ่มเติม: หัวคอลัมน์ C + รายการให้เลือกว่าแทรกหลังหมายเหตุข้อไหน (เก็บรายชื่อไว้ที่คอลัมน์ Z ซ่อน) */
async function refreshCustomNoteChoices(ctx, choices) {
  const ws = ctx.workbook.worksheets.getItem(SH.CN);
  const h = ws.getRange('C4'); h.load('values'); await ctx.sync();
  if (!h.values[0][0]) {
    ws.getRange('A2').values = [['คอลัมน์ C = แทรกหลังหมายเหตุข้อไหน (เลือกชื่อจากรายการ หรือพิมพ์เลขข้อ) · เว้นว่าง = ก่อน "เหตุการณ์ภายหลังรอบระยะเวลารายงาน" · เลขข้อรันใหม่เอง (กดสร้างงบใหม่หลังแก้)']];
    h.values = [['แทรกหลังหมายเหตุ']];
    const hh = ws.getRange('C4'); hh.format.fill.color = '#1F4E78'; hh.format.font.color = '#FFFFFF'; hh.format.font.bold = true;
    ws.getRange(`C${C.CN_FIRST}:C200`).format.fill.color = '#FFF2CC';
    setWidths(ws, { C: 40 });
  }
  ws.getRange('Z1:Z200').clear('Contents');
  const list = choices.map((c, i) => [`${i + 1}. ${c}`]);
  if (list.length) ws.getRange(`Z1:Z${list.length}`).values = list;
  ws.getRange('Z:Z').columnHidden = true;
  try {
    const dv = ws.getRange(`C${C.CN_FIRST}:C200`).dataValidation; dv.clear();
    dv.rule = { list: { inCellDropDown: true, source: `=$Z$1:$Z$${Math.max(1, list.length)}` } };
    dv.errorAlert = { showAlert: false };
  } catch (e) { /* ignore */ }
  await ctx.sync();
}

async function ensureCustomNotes(ctx) {
  if (await sheetExists(ctx, SH.CN)) return;
  const ws = ctx.workbook.worksheets.add(SH.CN);
  ws.getRange(MARK_CELL).values = [[MARK]]; ws.getRange(MARK_CELL).format.font.color = '#FFFFFF';
  const t = C.customNotesTemplate();
  ws.getRange(`A1:C${t.length}`).values = t;
  ws.getRange('A1:B200').format.font.name = WORK_FONT;
  ws.getRange('A1:A2').format.font.color = '#595959';
  const h = ws.getRange('A4:C4'); h.format.fill.color = '#1F4E78'; h.format.font.color = '#FFFFFF'; h.format.font.bold = true;
  ws.getRange(`A${C.CN_FIRST}:C200`).format.fill.color = '#FFF2CC';
  setWidths(ws, { A: 45, B: 110, C: 40 });
  ws.freezePanes.freezeRows(4);
  await ctx.sync();
}

// ================================================================ ข้อมูลกิจการ / Company profile
async function readInputValues(ctx) {
  if (!(await sheetExists(ctx, SH.INP))) return new Map();
  const v = await usedValues(ctx, SH.INP);
  const out = new Map();
  v.slice(1).forEach((r, i) => { const k = String(r[0] ?? '').trim(); if (k) out.set(k, { row: i + 2, value: r[2] }); });
  return out;
}
async function loadProfileFields() {
  await Excel.run(async ctx => {
    const m = await readInputValues(ctx);
    PROFILE_KEYS.forEach(k => { const el = $('p_' + k); if (el && m.has(k) && m.get(k).value !== '') el.value = m.get(k).value; });
  });
  if (!$('p_company').value) { const meta = C.detectMeta(tbRows); if (meta.company) $('p_company').value = meta.company; }
}
async function saveProfile(extra) {
  const vals = new Map();
  PROFILE_KEYS.forEach(k => vals.set(k, $('p_' + k).value.trim()));
  if (extra) Object.entries(extra).forEach(([k, v]) => { if (v !== '' && v !== undefined) vals.set(k, v); });
  await Excel.run(async ctx => {
    const m = await readInputValues(ctx);
    if (!m.size) { vals.forEach((v, k) => pendingInputs.set(k, v)); return; }
    const ws = ctx.workbook.worksheets.getItem(SH.INP);
    vals.forEach((v, k) => {
      if (!m.has(k)) { pendingInputs.set(k, v); return; }
      if (v === '' && (k === 'company' || k === 'meetno')) return;
      const cell = ws.getRange(`C${m.get(k).row}`);
      if (C.INPUT_TEXT_KEYS.includes(k)) cell.numberFormat = [['@']];
      cell.values = [[v]];
    });
    await ctx.sync();
  });
  const nm = (vals.get('director2') ? 2 : 1);
  log(`บันทึกข้อมูลกิจการแล้ว · ผู้ลงนาม ${nm} คน` + (pendingInputs.size ? ' (จะใส่ในงบตอนกดขั้นที่ 4)' : ' — ถ้าเปลี่ยนจำนวนผู้ลงนาม ให้กดขั้นที่ 4 ใหม่'), 'ok');
  if (vals.get('company') && vals.get('director')) done('c2');
}
function fileToBase64(file) {
  return new Promise((res, rej) => {
    const r = new FileReader();
    r.onload = () => res(String(r.result).split(',')[1]);
    r.onerror = () => rej(new Error('อ่านไฟล์ไม่ได้'));
    r.readAsDataURL(file);
  });
}
function profStatus(msg, cls) { const el = $('profStatus'); el.className = 'hint ' + (cls || ''); el.textContent = msg; }
async function readProfile() {
  try { await readProfileInner(); }
  catch (e) { profStatus('✘ ' + (e && e.message ? e.message : e), 'bad'); throw e; }
}
async function readProfileInner() {
  const f = $('profileFile').files[0];
  if (!f) throw new Error('ยังไม่ได้เลือกไฟล์ — กดช่อง "Choose file" ด้านบนแล้วเลือกไฟล์หนังสือรับรองก่อน');
  const ext = (f.name.split('.').pop() || '').toLowerCase();
  const MIME = { pdf: 'application/pdf', png: 'image/png', jpg: 'image/jpeg', jpeg: 'image/jpeg', webp: 'image/webp' };
  const mime = MIME[ext] || (Object.values(MIME).includes(f.type) ? f.type : '');
  if (!mime) throw new Error(`ไฟล์ .${ext} อ่านไม่ได้ — ใช้ได้เฉพาะ PDF, JPG, PNG (ถ้าเป็นรูปจาก iPhone .HEIC ให้แปลงเป็น JPG ก่อน, ถ้าเป็น Word ให้ Save as PDF)`);
  if (f.size > 15 * 1024 * 1024) throw new Error(`ไฟล์ใหญ่ ${(f.size / 1048576).toFixed(1)} MB เกิน 15 MB — สแกนใหม่ให้ความละเอียดต่ำลง หรือส่งเฉพาะหน้าที่ 1–2`);
  profStatus(`⏳ กำลังส่ง ${f.name} ให้ AI อ่าน… (ประมาณ 10–30 วินาที)`);
  log('กำลังให้ AI อ่านหนังสือรับรอง…');
  const b64 = await fileToBase64(f);
  const text = await callAI(C.profilePrompt(), { mime, b64 });
  let p;
  try { p = C.parseProfile(text); } catch (e) { throw new Error('AI อ่านไฟล์แล้วแต่ตอบกลับไม่เป็นรูปแบบที่ใช้ได้ — ลองกดอีกครั้ง หรือเปลี่ยนรุ่น AI'); }
  const got = ['company', 'regno', 'regdate', 'addr1', 'addr2', 'business'].filter(k => p[k]);
  if (!got.length && !p.directors.length) throw new Error('AI อ่านไฟล์แล้วแต่ไม่พบข้อมูลหนังสือรับรอง — ตรวจว่าเป็นไฟล์ที่ถูกต้องและอ่านออก (ไม่เบลอ ไม่กลับหัว)');
  got.forEach(k => { $('p_' + k).value = p[k]; });
  const dl = $('dirList'); dl.innerHTML = '';
  p.directors.forEach(d => dl.appendChild(new Option(d, d)));
  if (p.directors[0] && !$('p_director').value) $('p_director').value = p.directors[0];
  $('signHint').textContent = (p.directors.length ? `กรรมการตามหนังสือรับรอง: ${p.directors.join(', ')}` : '') + (p.signing ? `\nอำนาจลงนาม: ${p.signing}` : '');
  const extra = {};
  if (p.par) extra.par = p.par;
  if (p.shares) extra.regsh = p.shares; else if (p.capital && p.par) extra.regsh = Math.round(p.capital / p.par);
  await saveProfile(extra);
  profStatus(`✔ อ่านแล้ว ${got.length}/6 ช่อง + กรรมการ ${p.directors.length} คน — ตรวจข้อมูล เลือกผู้ลงนาม แล้วกด "บันทึกข้อมูลลงงบ"`, 'ok');
  log('อ่านหนังสือรับรองแล้ว', 'ok');
}

// ================================================================ init
function initAIFields() {
  $('aiProv').value = store.get('prov') || 'gemini';
  const apply = () => { const p = $('aiProv').value; let m = store.get('model.' + p); if (!m || OLD_MODELS.includes(m)) m = DEFAULT_MODEL[p]; $('aiModel').value = m; $('aiKey').value = store.get('key.' + p) || ''; };
  apply();
  $('aiRemember').checked = store.get('remember') === '1';
  $('aiProv').onchange = apply;
}

Office.onReady(info => {
  if (info.host !== Office.HostType.Excel) { log('Add-in นี้ใช้ได้ใน Excel เท่านั้น', 'bad'); return; }
  initAIFields();
  $('sheet').onchange = () => guard(() => readTB(true));
  $('btnReload').onclick = () => guard(() => readTB(false));
  [...COLS, 'start'].forEach(id => { $(id).onchange = () => guard(() => readTB(false)); });
  $('btnMap').onclick = () => guard(buildMapping);
  $('prevFile').onchange = () => guard(importPrevFile);
  $('memClear').onclick = () => guard(async () => { const co = await companyNow(); const k = memKeyFrom(co); if (k) store.set(k, null); showMem(co); log('ล้างความจำของลูกค้ารายนี้แล้ว', 'mut'); });
  $('btnAI').onclick = () => guard(aiGroup);
  $('btnFS').onclick = () => guard(generateFS);
  $('btnProfile').onclick = () => guard(readProfile);
  $('btnSaveProfile').onclick = () => guard(() => saveProfile());
  guard(async () => { await loadSheets(); await loadProfileFields(); showMem(await companyNow()); });
  if (window.VatUI) window.VatUI.init();
});
