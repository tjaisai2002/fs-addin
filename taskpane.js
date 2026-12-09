/* taskpane.js — ส่วนที่อ่าน/เขียน Excel และควบคุมหน้าจอ (ตรรกะอยู่ใน core.js) */
/* global Office, Excel, FSCore */
'use strict';

const C = FSCore;
const $ = (id) => document.getElementById(id);
const NUMFMT = '#,##0.00;(#,##0.00);"-"';
const FONT = 'Tahoma';
const DEFAULT_MODEL = { gemini: 'gemini-2.5-flash', claude: 'claude-sonnet-5-5' };
let tbRows = [];

// ---------------------------------------------------------------- UI helpers
function log(msg, cls) {
  const el = $('log');
  el.className = cls || '';
  el.textContent = msg;
}
function done(id) { $(id).classList.add('done'); }
function busy(on) { document.querySelectorAll('button').forEach(b => (b.disabled = on)); }
async function guard(fn) {
  busy(true);
  try { await fn(); }
  catch (e) { console.error(e); log('เกิดข้อผิดพลาด: ' + (e && e.message ? e.message : e), 'bad'); }
  finally { busy(false); }
}
const store = {
  get(k) { try { return localStorage.getItem('fsaddin.' + k); } catch (e) { return null; } },
  set(k, v) { try { if (v === null) localStorage.removeItem('fsaddin.' + k); else localStorage.setItem('fsaddin.' + k, v); } catch (e) { /* ignore */ } },
};

function cfgFromUI() {
  const v = id => parseInt($(id).value, 10) || 0;
  return { code: v('cCode'), name: v('cName'), curDr: v('cCurDr'), curCr: v('cCurCr'), prvDr: v('cPrvDr'), prvCr: v('cPrvCr'), start: v('start') || 1 };
}
function metaFromUI() {
  return { company: $('company').value.trim(), yearBE: parseInt($('year').value, 10) || 0 };
}

// ---------------------------------------------------------------- Excel helpers
async function readSheetValues(ctx, name) {
  const ws = ctx.workbook.worksheets.getItem(name);
  const used = ws.getUsedRangeOrNullObject(true);
  used.load('rowIndex,columnIndex,rowCount,columnCount');
  await ctx.sync();
  if (used.isNullObject) return [];
  const all = ws.getRangeByIndexes(0, 0, used.rowIndex + used.rowCount, used.columnIndex + used.columnCount);
  all.load('values');
  await ctx.sync();
  return all.values;
}
/** ล้างชีตเดิม (ไม่ลบ เพื่อไม่ให้สูตรในชีตอื่นที่อ้างถึงกลายเป็น #REF!) หรือสร้างใหม่ถ้ายังไม่มี */
async function recreateSheet(ctx, name) {
  const old = ctx.workbook.worksheets.getItemOrNullObject(name);
  await ctx.sync();
  if (old.isNullObject) return ctx.workbook.worksheets.add(name);
  const all = old.getRange();
  try { all.conditionalFormats.clearAll(); } catch (e) { /* older API */ }
  try { all.dataValidation.clear(); } catch (e) { /* older API */ }
  all.clear('All');
  try { old.freezePanes.unfreeze(); } catch (e) { /* ignore */ }
  await ctx.sync();
  return old;
}
function setWidths(ws, widths) { // points
  widths.forEach((w, i) => { ws.getRange(C.colLetter(i + 1) + ':' + C.colLetter(i + 1)).format.columnWidth = w; });
}

/** เขียนตารางที่ core.buildStatements สร้าง (rows = [{v:[A..D], st}]) */
function writeStatement(ws, rows, opts) {
  const n = rows.length;
  ws.getRange('A1:D' + n).format.font.name = FONT;
  ws.getRange('A1:D' + n).format.font.size = 10;
  if (opts.textB) ws.getRange('B1:B' + n).numberFormat = Array(n).fill(['@']);
  ws.getRange('A1:D' + n).formulas = rows.map(r => r.v.map(x => (x === null || x === undefined) ? '' : x));
  ws.getRange('C1:D' + n).numberFormat = Array(n).fill([NUMFMT, NUMFMT]);
  ws.getRange('B1:B' + n).format.horizontalAlignment = 'Center';
  rows.forEach((r, i) => {
    const row = i + 1;
    const A = ws.getRange('A' + row), CD = ws.getRange('C' + row + ':D' + row), AD = ws.getRange('A' + row + ':D' + row);
    switch (r.st) {
      case 'title': A.format.font.bold = true; A.format.font.size = 13; break;
      case 'title2': A.format.font.bold = true; A.format.font.size = 12; break;
      case 'sub': A.format.font.italic = true; A.format.font.color = '#595959'; break;
      case 'colhead':
        AD.format.font.bold = true; AD.format.horizontalAlignment = 'Center';
        AD.format.borders.getItem('EdgeBottom').style = 'Continuous'; break;
      case 'h': case 's': A.format.font.bold = true; break;
      case 'note': AD.format.font.bold = true; AD.format.fill.color = '#DDEBF7'; break;
      case 't':
        AD.format.font.bold = true; CD.format.borders.getItem('EdgeTop').style = 'Continuous'; break;
      case 'tt':
        AD.format.font.bold = true; CD.format.borders.getItem('EdgeTop').style = 'Continuous';
        CD.format.borders.getItem('EdgeBottom').style = 'Double'; break;
      case 'diff': AD.format.font.italic = true; AD.format.font.color = '#C00000'; break;
      default: break;
    }
  });
  setWidths(ws, opts.widths || [300, 60, 100, 100]);
  ws.freezePanes.freezeRows(opts.freeze || 5);
}

// ---------------------------------------------------------------- Step 1
async function loadSheets() {
  await Excel.run(async ctx => {
    const wss = ctx.workbook.worksheets; wss.load('items/name');
    const act = ctx.workbook.worksheets.getActiveWorksheet(); act.load('name');
    await ctx.sync();
    const skip = new Set([C.MAP_SHEET, C.BS_SHEET, C.PL_SHEET, C.NT_SHEET, C.CK_SHEET]);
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
  await Excel.run(async ctx => { tbRows = await readSheetValues(ctx, name); });
  const ncol = Math.max(8, ...tbRows.slice(0, 10).map(r => r.length));
  const opts = [['0', '— ไม่มี —']];
  for (let j = 1; j <= ncol; j++) {
    const head = tbRows.slice(0, 2).map(r => String((r || [])[j - 1] || '').trim()).filter(Boolean).join(' / ');
    opts.push([String(j), C.colLetter(j) + (head ? ' · ' + head.slice(0, 28) : '')]);
  }
  ['cCode', 'cName', 'cCurDr', 'cCurCr', 'cPrvDr', 'cPrvCr'].forEach(id => {
    const s = $(id); const keep = s.value; s.innerHTML = '';
    opts.forEach(([v, t]) => s.add(new Option(t, v)));
    s.value = keep || '0';
  });
  if (autodetect) {
    const cfg = C.detectLayout(tbRows), meta = C.detectMeta(tbRows);
    $('cCode').value = cfg.code; $('cName').value = cfg.name;
    $('cCurDr').value = cfg.curDr; $('cCurCr').value = cfg.curCr;
    $('cPrvDr').value = cfg.prvDr; $('cPrvCr').value = cfg.prvCr;
    $('start').value = cfg.start;
    if (meta.company) $('company').value = meta.company;
    if (meta.yearBE) $('year').value = meta.yearBE;
  }
  const acc = C.readAccounts(tbRows, cfgFromUI());
  const cur = Math.round(acc.reduce((s, a) => s + a.cur, 0) * 100) / 100 + 0;
  $('tbInfo').innerHTML = `พบ <b>${acc.length}</b> บัญชีหลัก จาก ${tbRows.length} แถว · ผลรวมเดบิต−เครดิตปีนี้ = ` +
    `<span class="${Math.abs(cur) < 0.01 ? 'ok' : 'bad'}">${cur.toLocaleString('th-TH', { minimumFractionDigits: 2, maximumFractionDigits: 2 })}</span>` +
    (Math.abs(cur) < 0.01 ? ' ✔ สมดุล' : ' ✘ ไม่สมดุล — ตรวจคอลัมน์');
  store.set('sheet', name);
  if (acc.length) done('c1');
}

// ---------------------------------------------------------------- Step 2
async function readMapping(ctx) {
  const ws = ctx.workbook.worksheets.getItemOrNullObject(C.MAP_SHEET);
  await ctx.sync();
  if (ws.isNullObject) return null;
  const vals = await readSheetValues(ctx, C.MAP_SHEET);
  const out = new Map();
  vals.slice(1).forEach(r => {
    const code = String(r[0] || '').trim();
    if (code) out.set(code, { code, name: r[1], group: String(r[2] || '').trim(), src: String(r[3] || ''), cur: Number(r[4]) || 0, prv: Number(r[5]) || 0 });
  });
  return out;
}

async function buildMapping() {
  const cfg = cfgFromUI();
  if (!cfg.code || !cfg.curDr || !cfg.curCr) throw new Error('กรุณาเลือกคอลัมน์รหัสบัญชีและยอดปีนี้');
  await readTB(false);
  const acc = C.readAccounts(tbRows, cfg);
  if (!acc.length) throw new Error('ไม่พบบัญชีในชีตที่เลือก — ตรวจคอลัมน์รหัสและแถวแรกของข้อมูล');
  let kept = 0, ruled = 0, blank = 0;
  await Excel.run(async ctx => {
    const old = await readMapping(ctx) || new Map();
    acc.forEach(a => {
      const o = old.get(a.code);
      if (o && C.GROUP_BY_NAME[o.group]) { a.group = o.group; a.src = o.src || 'ผู้ใช้'; kept++; return; }
      a.group = C.ruleGroup(a.code, a.name, a.cur);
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
  const ws = await recreateSheet(ctx, C.MAP_SHEET);
  const tb = { sheet: $('sheet').value, codeCol: cfg.code, curDr: cfg.curDr, curCr: cfg.curCr, prvDr: cfg.prvDr, prvCr: cfg.prvCr, start: cfg.start, end: tbRows.length + 300 };
  const rows = C.mappingTable(tb, acc);
  const n = rows.length;
  ws.getRange('A1:F' + n).format.font.name = FONT;
  ws.getRange('A1:A' + (n + 200)).numberFormat = Array(n + 200).fill(['@']);
  ws.getRange('A1:F' + n).formulas = rows;
  ws.getRange('E2:F' + Math.max(2, n)).numberFormat = Array(Math.max(1, n - 1)).fill([NUMFMT, NUMFMT]);
  const hdr = ws.getRange('A1:F1');
  hdr.format.fill.color = '#1F4E78'; hdr.format.font.color = '#FFFFFF'; hdr.format.font.bold = true;
  ws.getRange('C2:C' + (n + 200)).format.fill.color = '#FFF2CC';
  // รายการ Group สำหรับ dropdown
  const gl = [['รายการ Group', 'งบ']].concat(C.GROUPS.map(g => [g.name, g.st]));
  const gr = ws.getRange('H1:I' + gl.length);
  gr.values = gl; gr.format.font.name = FONT;
  ws.getRange('H1:I1').format.font.bold = true;
  try {
    const dv = ws.getRange('C2:C' + (n + 200)).dataValidation;
    dv.clear();
    dv.rule = { list: { inCellDropDown: true, source: `=$H$2:$H$${gl.length}` } };
  } catch (e) { console.warn('dataValidation', e); }
  setWidths(ws, [70, 230, 260, 80, 100, 100, 15, 260, 30]);
  ws.freezePanes.freezeRows(1);
  ws.activate();
  await ctx.sync();
}

// ---------------------------------------------------------------- AI
async function callAI(prompt) {
  const prov = $('aiProv').value, key = $('aiKey').value.trim();
  const model = $('aiModel').value.trim() || DEFAULT_MODEL[prov];
  if (!key) throw new Error('กรุณาใส่ API key');
  if (prov === 'gemini') {
    const res = await fetch(`https://generativelanguage.googleapis.com/v1beta/models/${encodeURIComponent(model)}:generateContent`, {
      method: 'POST',
      headers: { 'Content-Type': 'application/json', 'x-goog-api-key': key },
      body: JSON.stringify({ contents: [{ parts: [{ text: prompt }] }], generationConfig: { temperature: 0, responseMimeType: 'application/json' } }),
    });
    const j = await res.json();
    if (!res.ok) throw new Error('Gemini: ' + (j.error && j.error.message || res.status));
    return j.candidates[0].content.parts.map(p => p.text || '').join('');
  }
  const res = await fetch('https://api.anthropic.com/v1/messages', {
    method: 'POST',
    headers: {
      'content-type': 'application/json', 'x-api-key': key, 'anthropic-version': '2023-06-01',
      'anthropic-dangerous-direct-browser-access': 'true',
    },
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
      const items = part.map(a => ({ code: a.code, name: String(a.name || ''), side: a.cur >= 0 ? 'Dr' : 'Cr' }));
      const text = await callAI(C.aiPrompt(items));
      Object.assign(result, C.parseAi(text, new Set(part.map(a => a.code))));
    }
    const ws = ctx.workbook.worksheets.getItem(C.MAP_SHEET);
    const codes = [...map.keys()];
    let n = 0;
    codes.forEach((code, i) => {
      if (!result[code]) return;
      ws.getRange(`C${i + 2}:D${i + 2}`).values = [[result[code], 'AI']];
      ws.getRange(`C${i + 2}`).format.fill.color = '#E2EFDA';
      n++;
    });
    ws.activate();
    await ctx.sync();
    const miss = todo.length - n;
    log(`AI จัด Group ให้ ${n} บัญชี (ไฮไลต์สีเขียว)` + (miss ? ` · ยังไม่ได้ ${miss} บัญชี เลือกเองใน Mapping` : '') +
      '\nโปรดตรวจผลที่ AI จัดก่อนออกงบ', miss ? '' : 'ok');
  });
}

// ---------------------------------------------------------------- Step 3
async function generateFS() {
  await Excel.run(async ctx => {
    const map = await readMapping(ctx);
    if (!map) throw new Error('ยังไม่มีชีต Mapping — ทำขั้นที่ 2 ก่อน');
    const acc = [...map.values()];
    const blank = acc.filter(a => !C.GROUP_BY_NAME[a.group]);
    if (blank.length) log(`⚠ มี ${blank.length} บัญชีที่ยังไม่มี Group (เช่น ${blank.slice(0, 3).map(a => a.code).join(', ')}) — ยอดจะไม่อยู่ในงบ จนกว่าจะจัด Group`, 'bad');
    const st = C.buildStatements(acc, metaFromUI());

    const specs = [
      [C.BS_SHEET, st.bs, {}],
      [C.PL_SHEET, st.pl, {}],
      [C.NT_SHEET, st.nt, { textB: true, widths: [300, 70, 100, 100] }],
    ];
    for (const [name, rows, opts] of specs) {
      const ws = await recreateSheet(ctx, name);
      writeStatement(ws, rows, opts);
      await ctx.sync();
    }
    // ชีตตรวจสอบ
    const ws = await recreateSheet(ctx, C.CK_SHEET);
    writeStatement(ws, st.ck, { widths: [380, 100, 80, 10], freeze: 3 });
    const n = st.ck.length;
    ws.getRange('B1:B' + n).numberFormat = Array(n).fill(['#,##0.00;(#,##0.00);0']);
    const status = ws.getRange('C1:C' + n);
    try {
      const cfBad = status.conditionalFormats.add(Excel.ConditionalFormatType.containsText);
      cfBad.textComparison.format.font.color = '#C50F1F'; cfBad.textComparison.format.fill.color = '#FCE4D6';
      cfBad.textComparison.rule = { operator: Excel.ConditionalTextOperator.contains, text: '✘' };
      const cfOk = status.conditionalFormats.add(Excel.ConditionalFormatType.containsText);
      cfOk.textComparison.format.font.color = '#107C41'; cfOk.textComparison.format.fill.color = '#E2EFDA';
      cfOk.textComparison.rule = { operator: Excel.ConditionalTextOperator.contains, text: '✔' };
    } catch (e) { console.warn('cf', e); }
    status.format.font.bold = true;

    // เรียงชีต: งบไว้ต่อท้ายชีต TB
    ctx.workbook.worksheets.getItem(C.BS_SHEET).activate();
    await ctx.sync();
    done('c3');
    await showChecks(ctx);
  });
}

// ---------------------------------------------------------------- Step 4
async function showChecks(ctx) {
  const vals = await readSheetValues(ctx, C.CK_SHEET);
  let pass = 0, fail = 0;
  const items = [], warns = [];
  vals.forEach(r => {
    const s = String(r[2] || '');
    if (s.includes('✔')) { pass++; items.push(`<li class="ok">✔ ${esc(r[0])}</li>`); }
    else if (s.includes('✘')) { fail++; items.push(`<li class="bad">✘ ${esc(r[0])} <span class="mut">(${fmt(r[1])})</span></li>`); }
    else if (String(r[0] || '').startsWith('•')) warns.push(`<li>⚠ ${esc(String(r[0]).slice(2))} <span class="mut">${esc(r[2])} ${fmt(r[1])}</span></li>`);
  });
  $('checks').className = '';
  $('checks').innerHTML =
    `<div class="${fail ? 'bad' : 'ok'}"><b>${fail ? `ไม่ผ่าน ${fail} ข้อ` : 'ผ่านทุกข้อ'}</b> (ผ่าน ${pass}/${pass + fail})</div>` +
    `<ul class="res">${items.filter(x => x.includes('bad')).join('')}</ul>` +
    (warns.length ? `<div style="margin-top:8px"><b>บัญชีที่ยอดผิดด้าน ควรตรวจ</b></div><ul class="res">${warns.join('')}</ul>` +
      '<div class="hint">ถ้าควรจัดไปอีกฝั่ง (เช่น หนี้สินที่มียอดเดบิต → สินทรัพย์หมุนเวียนอื่น) ให้เปลี่ยน Group ใน Mapping แล้วกดขั้น 3 ใหม่</div>' : '') +
    `<details><summary>ดูรายการตรวจทั้งหมด</summary><ul class="res">${items.join('')}</ul></details>`;
  if (!fail) done('c4');
  log(fail ? 'สร้างงบแล้ว แต่มีรายการตรวจไม่ผ่าน — ดูขั้นที่ 4' : 'สร้างงบการเงินเรียบร้อย ✔', fail ? 'bad' : 'ok');
}
function esc(s) { return String(s ?? '').replace(/[&<>"]/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c])); }
function fmt(v) { const n = Number(v); return isFinite(n) && v !== '' ? n.toLocaleString('th-TH', { minimumFractionDigits: 2, maximumFractionDigits: 2 }) : ''; }

// ---------------------------------------------------------------- init
function initAIFields() {
  const prov = store.get('prov') || 'gemini';
  $('aiProv').value = prov;
  const apply = () => {
    const p = $('aiProv').value;
    $('aiModel').value = store.get('model.' + p) || DEFAULT_MODEL[p];
    $('aiKey').value = store.get('key.' + p) || '';
  };
  apply();
  $('aiRemember').checked = store.get('remember') === '1';
  $('aiProv').onchange = apply;
}

Office.onReady(info => {
  if (info.host !== Office.HostType.Excel) { log('Add-in นี้ใช้ได้ใน Excel เท่านั้น', 'bad'); return; }
  initAIFields();
  $('sheet').onchange = () => guard(() => readTB(true));
  $('btnReload').onclick = () => guard(() => readTB(false));
  ['cCode', 'cName', 'cCurDr', 'cCurCr', 'cPrvDr', 'cPrvCr', 'start'].forEach(id => { $(id).onchange = () => guard(() => readTB(false)); });
  $('btnMap').onclick = () => guard(buildMapping);
  $('btnAI').onclick = () => guard(aiGroup);
  $('btnFS').onclick = () => guard(generateFS);
  guard(loadSheets);
});
