/* taskpane.js — อ่าน/เขียน Excel และควบคุมหน้าจอ (ตรรกะอยู่ใน core.js) */
/* global Office, Excel, FSCore */
'use strict';

const C = FSCore;
const SH = C.SH;
const $ = (id) => document.getElementById(id);
const NUMFMT = '_-* #,##0.00_-;\\-* #,##0.00_-;_-* "-"??_-;_-@_-';
const WORK_FONT = 'Tahoma';
const DEFAULT_MODEL = { gemini: 'gemini-2.5-flash', claude: 'claude-sonnet-5-5' };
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
const widthPt = chars => Math.round(chars * 5.7 + 4);
function setWidths(ws, widths) { Object.entries(widths || {}).forEach(([col, w]) => { ws.getRange(`${col}:${col}`).format.columnWidth = widthPt(w); }); }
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
  if (t.has('pct')) rangeAreasOrRange.numberFormat = [['0.00']];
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
  all.format.rowHeight = sh.font.rowHeight;
  ws.showGridlines = false;
  setWidths(ws, sh.widths);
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
    ws.pageLayout.zoom = { horizontalFitToPages: 1, verticalFitToPages: 0 };
    ws.pageLayout.leftMargin = 54; ws.pageLayout.rightMargin = 36; ws.pageLayout.topMargin = 43; ws.pageLayout.bottomMargin = 36;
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
    const names = wss.items.map(w => w.name).filter(n => !skip.has(n));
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
    if (code) out.set(code, { code, name: String(r[1] ?? ''), group: String(r[2] ?? '').trim(), src: String(r[3] ?? ''), cur: Number(r[4]) || 0, prv: Number(r[5]) || 0, dr: Number(r[6]) || 0, cr: Number(r[7]) || 0 });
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
  let kept = 0, ruled = 0, blank = 0, acc;
  await Excel.run(async ctx => {
    await assertCanWrite(ctx, [SH.MAP]);
    await ensureAje(ctx);
    acc = C.mergeAje(C.readAccounts(tbRows, cfg), await readAje(ctx));
    if (!acc.length) throw new Error('ไม่พบบัญชีในชีตที่เลือก — ตรวจคอลัมน์รหัสและแถวแรกของข้อมูล');
    const old = await readMapping(ctx) || new Map();
    acc.forEach(a => {
      const o = old.get(a.code);
      if (o && C.GROUP_BY_NAME[o.group]) { a.group = o.group; a.src = o.src || 'ผู้ใช้'; if (o.name) a.name = o.name; kept++; return; }
      a.group = C.ruleGroup(a.code, a.name);
      a.src = a.group ? 'กฎผังบัญชี' : '';
      a.group ? ruled++ : blank++;
    });
    await writeMapping(ctx, acc, cfg);
  });
  log(`จัด Group แล้ว ${acc.length} บัญชี · ใช้ของเดิม ${kept} · ตามกฎผังบัญชี ${ruled} · ยังว่าง ${blank}` +
    (blank ? '\n→ เลือก Group เองในชีต Mapping หรือให้ AI จัด' : ''), blank ? '' : 'ok');
  done('c2');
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
  ws.freezePanes.freezeRows(1);
  ws.activate();
  await ctx.sync();
}

// ================================================================ AI
async function callAI(prompt) {
  const prov = $('aiProv').value, key = $('aiKey').value.trim();
  const model = $('aiModel').value.trim() || DEFAULT_MODEL[prov];
  if (!key) throw new Error('กรุณาใส่ API key');
  if (prov === 'gemini') {
    const res = await fetch(`https://generativelanguage.googleapis.com/v1beta/models/${encodeURIComponent(model)}:generateContent`, {
      method: 'POST', headers: { 'Content-Type': 'application/json', 'x-goog-api-key': key },
      body: JSON.stringify({ contents: [{ parts: [{ text: prompt }] }], generationConfig: { temperature: 0, responseMimeType: 'application/json' } }),
    });
    const j = await res.json();
    if (!res.ok) throw new Error('Gemini: ' + (j.error && j.error.message || res.status));
    return j.candidates[0].content.parts.map(p => p.text || '').join('');
  }
  const res = await fetch('https://api.anthropic.com/v1/messages', {
    method: 'POST',
    headers: { 'content-type': 'application/json', 'x-api-key': key, 'anthropic-version': '2023-06-01', 'anthropic-dangerous-direct-browser-access': 'true' },
    body: JSON.stringify({ model, max_tokens: 8000, temperature: 0, messages: [{ role: 'user', content: prompt }] }),
  });
  const j = await res.json();
  if (!res.ok) throw new Error('Claude: ' + (j.error && j.error.message || res.status));
  return j.content.map(c => c.text || '').join('');
}

async function aiGroup() {
  if ($('aiRemember').checked) { store.set('key.' + $('aiProv').value, $('aiKey').value.trim()); store.set('remember', '1'); }
  else { store.set('key.gemini', null); store.set('key.claude', null); store.set('remember', null); }
  store.set('prov', $('aiProv').value); store.set('model.' + $('aiProv').value, $('aiModel').value.trim());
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
    const oldInputs = await readOldInputs(ctx);
    log('กำลังสร้างงบ…');
    const wb = C.buildWorkbook(acc, meta, oldInputs);
    const S = wb.sheets;
    // สร้างชีตทั้งหมดก่อน เพื่อให้สูตรที่อ้างข้ามชีตไม่ error
    for (const name of [SH.AJE, SH.INP, SH.COGS, SH.SA, SH.PL, SH.SCE, SH.BS, SH.NT, SH.TAX, SH.CK]) {
      if (name === SH.AJE) { await ensureAje(ctx); continue; }
      if (!(await sheetExists(ctx, name))) { const n = ctx.workbook.worksheets.add(name); n.getRange(MARK_CELL).values = [[MARK]]; }
    }
    await ctx.sync();
    // ข้อมูลประกอบ
    const inp = await writeTable(ctx, S.INP, { textCols: ['A'] });
    const n = S.INP.table.length;
    inp.getRange('A1:D1').format.font.bold = true;
    inp.getRange('A1:D1').format.fill.color = '#1F4E78'; inp.getRange('A1:D1').format.font.color = '#FFFFFF';
    inp.getRange(`A2:A${n}`).format.font.color = '#A6A6A6';
    S.INP.table.forEach((r, i) => {
      if (i === 0) return;
      if (!r[0]) { const h = inp.getRange(`B${i + 1}:D${i + 1}`); h.format.font.bold = true; h.format.fill.color = '#DDEBF7'; }
      else { inp.getRange(`C${i + 1}`).format.fill.color = '#FFF2CC'; if (/^(taxadd|taxless)/.test(r[0])) inp.getRange(`D${i + 1}`).format.fill.color = '#FFF2CC'; }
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
    done('c3');
    await showChecks(ctx, wb);
  });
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
  if (!fail) done('c4');
  const info = wb ? ` · หมายเหตุ ${Object.keys(wb.noteNo).length + 5} ข้อ · สินค้า${wb.periodic ? 'ระบบสิ้นงวด' : 'ระบบต่อเนื่อง'}` : '';
  log((fail ? 'สร้างงบแล้ว แต่มีรายการตรวจไม่ผ่าน — ดูขั้นที่ 4' : 'สร้างงบการเงินเรียบร้อย ✔') + info, fail ? 'bad' : 'ok');
}

// ================================================================ init
function initAIFields() {
  $('aiProv').value = store.get('prov') || 'gemini';
  const apply = () => { const p = $('aiProv').value; $('aiModel').value = store.get('model.' + p) || DEFAULT_MODEL[p]; $('aiKey').value = store.get('key.' + p) || ''; };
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
  $('btnAI').onclick = () => guard(aiGroup);
  $('btnFS').onclick = () => guard(generateFS);
  guard(loadSheets);
});
