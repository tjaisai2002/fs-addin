/* vat.js — แท็บ "ตรวจ VAT": อ่านรายงาน → แยก PDF ทีละหน้า → AI อ่าน → เก็บผลในชีต VAT_AI → ตรวจ → เขียนชีตผล
 * ใช้ฟังก์ชันจาก taskpane.js: $, log, guard, store, callAI, cleanSheet, usedValues, sheetExists, fileToBase64, esc, fmtN, NUMFMT, MARK_CELL, MARK
 */
(function () {
  'use strict';
  const V = window.VatCore;
  const CACHE = 'VAT_AI';
  const LIB = {
    pdf: 'https://cdn.jsdelivr.net/npm/pdf-lib@1.17.1/dist/pdf-lib.min.js',
    xlsx: 'https://cdn.jsdelivr.net/npm/xlsx@0.18.5/dist/xlsx.full.min.js',
  };
  const VAT_MODEL = { gemini: 'gemini-3.5-flash-lite', claude: 'claude-haiku-5-5' };
  const EST_TOKENS = { in: 1800, out: 450 };   // ต่อ 1 หน้า (ประมาณจากการทดลองกับใบกำกับจริง)
  const USD_THB = 35;
  let repRows = null, repName = '', stopFlag = false, inited = false;

  const kind = () => document.querySelector('input[name=vkind]:checked').value;
  const sleep = ms => new Promise(r => setTimeout(r, ms));
  function loadScript(src, globalName) {
    if (window[globalName]) return Promise.resolve(window[globalName]);
    return new Promise((res, rej) => {
      const s = document.createElement('script'); s.src = src;
      s.onload = () => (window[globalName] ? res(window[globalName]) : rej(new Error('โหลดไลบรารีไม่สำเร็จ: ' + src)));
      s.onerror = () => rej(new Error('โหลดไลบรารีไม่ได้ — เครือข่ายบริษัทอาจบล็อก cdn.jsdelivr.net (ให้ IT อนุญาต)'));
      document.head.appendChild(s);
    });
  }
  const prog = (msg, frac) => { $('vProg').textContent = msg; if (frac !== undefined) $('vBar').style.width = Math.round(frac * 100) + '%'; };
  const vmodel = () => $('vModel').value.trim() || VAT_MODEL[$('aiProv').value];

  // ============================================================ รายงาน
  async function listSheets(preferActive) {
    let act = '';
    await Excel.run(async ctx => {
      const wss = ctx.workbook.worksheets; wss.load('items/name');
      const a = ctx.workbook.worksheets.getActiveWorksheet(); a.load('name');
      await ctx.sync(); act = a.name;
      const sel = $('vRepSheet'); const keep = sel.value; sel.innerHTML = '';
      wss.items.map(w => w.name).filter(n => n !== CACHE && !/^ผลตรวจ VAT/.test(n)).forEach(n => sel.add(new Option(n, n)));
      const names = [...sel.options].map(o => o.value);
      sel.value = preferActive && names.includes(act) ? act : (names.includes(keep) ? keep : (names.includes(act) ? act : names[0] || ''));
    });
    await readRepSheet();
  }
  /** ตัดคอลัมน์ผลตรวจเดิม (ที่ Add-in เขียนต่อท้าย) ออกก่อนอ่านรายงาน */
  function cutInline(rows) {
    let cut = -1;
    rows.slice(0, 15).forEach(r => (r || []).forEach((v, j) => { if (String(v).startsWith(V.INLINE_TAG) && (cut < 0 || j < cut)) cut = j; }));
    return cut < 0 ? rows : rows.map(r => (r || []).slice(0, cut));
  }
  async function readRepSheet() {
    const n = $('vRepSheet').value; if (!n) { $('vRepInfo').textContent = 'ไม่พบชีต — เปิดไฟล์รายงานจาก PEAK ก่อน'; repRows = null; return; }
    await Excel.run(async ctx => { repRows = cutInline(await usedValues(ctx, n, 'values')); });
    repName = n;
    afterReport(V.detectReport(repRows));
  }
  function afterReport(det) {
    const need = ['inv', 'date', 'base', 'vat'].filter(k => !(k in det.cols));
    if (need.length) {
      $('vRepInfo').innerHTML = `<span class="bad">✘ ชีต "${esc(repName)}" ไม่ใช่รายงานภาษี</span> — ไม่พบคอลัมน์ ${need.join(', ')} · เปิดชีตรายงานภาษีซื้อ/ขายจาก PEAK แล้วกด "อ่านใหม่"`;
      $('v1').classList.remove('done');
      repRows = null; return;
    }
    const list = V.readReport(repRows, det);
    if (det.meta.kind) document.querySelector(`input[name=vkind][value=${det.meta.kind}]`).checked = true;
    if (det.meta.period) $('vPeriod').value = String(det.meta.period.m).padStart(2, '0') + '/' + det.meta.period.y;
    else if (list[0] && list[0].period) $('vPeriod').value = list[0].period;
    if (det.meta.company && !$('vName').value) $('vName').value = det.meta.company.replace(/\s+/g, ' ');
    const sv = list.reduce((a, r) => a + r.vat, 0);
    $('vRepInfo').innerHTML = `<span class="ok">✔ ${esc(repName)}</span> · ${det.meta.kind === 'sell' ? 'รายงานภาษีขาย' : det.meta.kind === 'buy' ? 'รายงานภาษีซื้อ' : 'รายงานภาษี'} ${list.length} รายการ · VAT รวม ${fmtN(sv)}`;
    $('v1').classList.add('done');
  }
  function report() {
    if (!repRows) throw new Error('ยังไม่ได้เลือกรายงานภาษี — เปิดไฟล์รายงานภาษีซื้อ/ขายจาก PEAK แล้วกด "อ่านใหม่" ในขั้นที่ 1');
    const det = V.detectReport(repRows);
    const list = V.readReport(repRows, det);
    if (!list.length) throw new Error('ไม่พบรายการในรายงาน');
    const pm = $('vPeriod').value.match(/(\d{1,2})\s*\/\s*(\d{4})/);
    let period = pm ? { m: +pm[1], y: +pm[2] > 2400 ? +pm[2] - 543 : +pm[2] } : det.meta.period;
    if (!period) throw new Error('ใส่งวดภาษี (เช่น 11/2026) ในขั้นที่ 2');
    return { det, list, period };
  }
  function company() {
    const tax = String($('vTax').value).replace(/\D/g, '');
    if (tax && !V.taxIdValid(tax)) throw new Error(`เลขประจำตัวผู้เสียภาษีของบริษัท ${tax} ไม่ถูกต้อง (ต้อง 13 หลัก และหลักสุดท้ายถูกต้อง)`);
    const branches = $('vBranches').value.split(/[,\s]+/).filter(Boolean).map(V.normBranch);
    store.set('vat.tax', tax); store.set('vat.name', $('vName').value.trim()); store.set('vat.branches', $('vBranches').value);
    return { tax, name: $('vName').value.trim(), branches: branches.length ? branches : ['00000'] };
  }

  // ============================================================ ไฟล์สแกน → หน้า
  const MIME = { pdf: 'application/pdf', png: 'image/png', jpg: 'image/jpeg', jpeg: 'image/jpeg', webp: 'image/webp' };
  /** คืน [{key, file, page, mime, get: async()=>b64}] */
  async function scanPages() {
    const files = [...$('vScans').files];
    if (!files.length) throw new Error('ยังไม่ได้เลือกไฟล์สแกนใบกำกับภาษี (ขั้นที่ 3)');
    const out = [];
    for (const f of files) {
      const ext = (f.name.split('.').pop() || '').toLowerCase();
      const mime = MIME[ext];
      if (!mime) throw new Error(`ไฟล์ ${f.name} ใช้ไม่ได้ — รองรับ PDF, JPG, PNG`);
      if (mime !== 'application/pdf') { out.push({ key: `${f.name}|${f.size}|1`, file: f.name, page: 1, mime, get: () => fileToBase64(f) }); continue; }
      const PDFLib = await loadScript(LIB.pdf, 'PDFLib');
      const src = await PDFLib.PDFDocument.load(await f.arrayBuffer(), { ignoreEncryption: true });
      const n = src.getPageCount();
      for (let i = 0; i < n; i++) {
        out.push({ key: `${f.name}|${f.size}|${i + 1}`, file: f.name, page: i + 1, mime, get: async () => {
          const one = await PDFLib.PDFDocument.create();
          const [p] = await one.copyPages(src, [i]); one.addPage(p);
          return await one.saveAsBase64();
        } });
      }
    }
    return out;
  }
  async function updateScanInfo() {
    const files = [...$('vScans').files]; if (!files.length) return;
    try {
      const pages = await scanPages();
      const cached = await readCache();
      const old = pages.filter(p => cached.has(p.key) && !String(cached.get(p.key).model).includes('v' + V.PROMPT_VER)).length;
      const todo = pages.filter(p => !cached.has(p.key)).length + ($('vReread').checked ? old : 0);
      const thb = V.costTHB(vmodel(), todo * EST_TOKENS.in, todo * EST_TOKENS.out, USD_THB);
      $('vScanInfo').innerHTML = `${files.length} ไฟล์ · ${pages.length} หน้า` + (pages.length - todo ? ` (อ่านไว้แล้ว ${pages.length - todo} หน้า)` : '') +
        (old ? ` · <span class="bad">อ่านด้วยวิธีเก่า ${old} หน้า</span>` : '') + ` · ต้องอ่านอีก ${todo} หน้า ≈ <b>${thb < 1 ? thb.toFixed(2) : thb.toFixed(1)} บาท</b> (${esc(vmodel())} โดยประมาณ)`;
    } catch (e) { $('vScanInfo').innerHTML = `<span class="bad">✘ ${esc(e.message)}</span>`; }
  }

  // ============================================================ cache (ชีต VAT_AI)
  async function readCache() {
    const m = new Map();
    await Excel.run(async ctx => {
      if (!(await sheetExists(ctx, CACHE))) return;
      const vals = await usedValues(ctx, CACHE, 'values');
      vals.slice(1).forEach(r => { if (r[0] && r[4]) m.set(String(r[0]), { file: r[1], page: r[2], model: r[3], json: String(r[4]) }); });
    });
    return m;
  }
  async function writeCache(map) {
    await Excel.run(async ctx => {
      let ws = ctx.workbook.worksheets.getItemOrNullObject(CACHE); await ctx.sync();
      if (ws.isNullObject) { ws = ctx.workbook.worksheets.add(CACHE); }
      else {
        const mk = ws.getRange(MARK_CELL); mk.load('values'); const a1 = ws.getRange('A1'); a1.load('values'); await ctx.sync();
        if (mk.values[0][0] !== MARK && a1.values[0][0] !== 'key') throw new Error(`มีชีต "${CACHE}" ที่ไม่ได้สร้างโดย Add-in — เปลี่ยนชื่อชีตนั้นก่อน`);
        ws.getRange('A:E').clear('Contents');
      }
      const rows = [['key', 'ไฟล์', 'หน้า', 'รุ่น AI', 'ผลที่ AI อ่าน (JSON)']];
      [...map.entries()].forEach(([k, v]) => rows.push([k, v.file, v.page, v.model || '', v.json]));
      const rg = ws.getRangeByIndexes(0, 0, rows.length, 5);
      rg.numberFormat = rows.map(() => ['@', '@', '0', '@', '@']);
      rg.values = rows;
      ws.getRange('A1:E1').format.font.bold = true;
      ws.getRange(MARK_CELL).values = [[MARK]]; ws.getRange(MARK_CELL).format.font.color = '#FFFFFF';
      ws.getRange('A:A').format.columnWidth = 120; ws.getRange('B:B').format.columnWidth = 120; ws.getRange('E:E').format.columnWidth = 400;
      await ctx.sync();
    });
  }

  // ============================================================ AI ทีละหน้า (ขนาน + retry)
  async function readPages(pages, cache) {
    const todo = pages.filter(p => !cache.has(p.key));
    const usage = { in: 0, out: 0, calls: 0, model: '' };
    const conc = Math.max(1, Math.min(8, parseInt($('vConc').value, 10) || 4));
    const prompt = V.pagePrompt();
    let doneN = 0, errN = 0, since = 0, idx = 0; const errors = [];
    const t0 = Date.now();
    const show = () => {
      const el = (Date.now() - t0) / 1000, rate = doneN ? el / doneN : 0;
      const left = rate ? Math.round(rate * (todo.length - doneN)) : 0;
      prog(`อ่านแล้ว ${doneN}/${todo.length} หน้า` + (errN ? ` · ผิดพลาด ${errN}` : '') + (left ? ` · เหลืออีกประมาณ ${left < 60 ? left + ' วินาที' : Math.round(left / 60) + ' นาที'}` : '') +
        ` · ใช้ไป ≈ ${V.costTHB(usage.model || vmodel(), usage.in, usage.out, USD_THB).toFixed(2)} บาท`, todo.length ? doneN / todo.length : 1);
    };
    show();
    const one = async p => {
      for (let attempt = 0; ; attempt++) {
        if (stopFlag) return;
        try {
          const b64 = await p.get();
          const text = await callAI(prompt, { mime: p.mime, b64 }, { model: vmodel(), usage });
          V.parsePage(text);                                  // ตรวจว่า JSON ใช้ได้ก่อนเก็บ
          cache.set(p.key, { file: p.file, page: p.page, model: (usage.model || vmodel()) + ' · v' + V.PROMPT_VER, json: (String(text).match(/\{[\s\S]*\}/) || [''])[0] });
          return;
        } catch (e) {
          const st = e.status || 0;
          const retry = st === 429 || st >= 500 || /JSON|ไม่ตอบกลับ|เชื่อมต่อ/.test(e.message);
          if (st === 400 || st === 401 || st === 403 || /API key/.test(e.message)) throw e;       // ผิดที่ key → หยุดทั้งหมด
          if (!retry || attempt >= 5) { errN++; errors.push(`${p.file} หน้า ${p.page}: ${e.message}`); return; }
          await sleep(Math.min(60000, 2000 * Math.pow(2, attempt)) + Math.random() * 1000);
        }
      }
    };
    const worker = async () => {
      while (!stopFlag && idx < todo.length) {
        const p = todo[idx++];
        await one(p); doneN++; since++; show();
        if (since >= 20) { since = 0; await writeCache(cache); }   // บันทึกเป็นระยะ กันเน็ตหลุด
      }
    };
    await Promise.all(Array.from({ length: Math.min(conc, todo.length) }, worker));
    await writeCache(cache);
    return { usage, errors, read: doneN - errN, todo: todo.length };
  }

  // ============================================================ ตรวจ + เขียนชีตผล
  function pagesFromCache(pages, cache) {
    return pages.map(p => {
      const c = cache.get(p.key);
      if (!c) return { file: p.file, page: p.page, data: [] };
      try { return { file: p.file, page: p.page, data: V.parsePage(c.json) }; } catch (e) { return { file: p.file, page: p.page, data: [] }; }
    });
  }
  async function writeResult(k, tbl, period) {
    const yy = String((period.y + 543) % 100).padStart(2, '0');
    const name = `ผลตรวจ VAT ${k === 'buy' ? 'ซื้อ' : 'ขาย'} ${String(period.m).padStart(2, '0')}-${yy}`;
    await Excel.run(async ctx => {
      const ws = await cleanSheet(ctx, name);
      const W = 22; const n = tbl.rows.length;
      const grid = tbl.rows.map(r => { const x = r.cells.slice(0, W).map(v => (v === null || v === undefined ? '' : v)); while (x.length < W) x.push(''); return x; });
      const rg = ws.getRangeByIndexes(0, 0, n, W);
      rg.format.font.name = 'Tahoma'; rg.format.font.size = 10; rg.format.verticalAlignment = 'Top';
      // คอลัมน์ข้อความ: เลขที่/วันที่/เลขผู้เสียภาษี/สาขา/ไฟล์ ต้องเป็น Text ไม่ให้ Excel แปลงเป็นตัวเลขหรือวันที่
      ['B', 'C', 'E', 'F', 'J'].forEach(c => { ws.getRange(`${c}${tbl.headerRow}:${c}${n}`).numberFormat = Array(n - tbl.headerRow + 1).fill(['@']); });
      rg.formulas = grid;
      ws.getRange(`G${tbl.firstData}:I${n}`).numberFormat = Array(n - tbl.firstData + 1).fill([NUMFMT, NUMFMT, NUMFMT]);
      ['B4', 'E4', 'H4'].forEach(a => { ws.getRange(a).numberFormat = [[NUMFMT]]; });
      ws.getRange('A1').format.font.size = 14; ws.getRange('A1').format.font.bold = true;
      ws.getRange('A2').format.font.color = '#616161';
      ws.getRange('A3:N4').format.font.bold = true;
      [['A3', '#e6f4ea', '#107c41'], ['D3', '#fff4ce', '#8a6100'], ['G3', '#fde7e9', '#c50f1f']].forEach(([a, bg, fg]) => { const r = ws.getRange(a); r.format.fill.color = bg; r.format.font.color = fg; });
      tbl.rows.forEach((r, i) => {
        const st = r.style || {};
        if (Object.values(st).includes('hdr')) {
          const h = ws.getRangeByIndexes(i, 0, 1, W);
          h.format.fill.color = '#0f6cbd'; h.format.font.color = '#ffffff'; h.format.font.bold = true; h.format.wrapText = true; h.format.verticalAlignment = 'Center'; h.format.horizontalAlignment = 'Center';
          h.format.rowHeight = 32;
        }
        if (Object.values(st).includes('b') && i > 4) ws.getRangeByIndexes(i, 0, 1, W).format.font.bold = true;
        const row = Object.values(st).find(v => /^row:/.test(v));
        if (row) {
          const s = row.slice(4);
          if (s !== V.OK) ws.getRangeByIndexes(i, 0, 1, W).format.fill.color = s === V.BAD ? '#fde7e9' : '#fff8db';
          ws.getRangeByIndexes(i, 10, 1, 10).format.horizontalAlignment = 'Center';
          ws.getRangeByIndexes(i, 20, 1, 2).format.wrapText = true;
        }
        if (Object.values(st).includes('num tot')) { const t = ws.getRangeByIndexes(i, 0, 1, W); t.format.font.bold = true; t.format.borders.getItem('EdgeTop').style = 'Continuous'; }
      });
      // สีสัญลักษณ์ในคอลัมน์ผลตรวจ
      try {
        const area = ws.getRange(`K${tbl.firstData}:T${tbl.lastData}`);
        [[V.OK, '#107c41'], [V.WARN, '#b57700'], [V.BAD, '#c50f1f']].forEach(([t, c]) => {
          const cf = area.conditionalFormats.add(Excel.ConditionalFormatType.containsText);
          cf.textComparison.format.font.color = c; cf.textComparison.format.font.bold = true;
          cf.textComparison.rule = { operator: Excel.ConditionalTextOperator.contains, text: t };
        });
      } catch (e) { /* Excel รุ่นเก่า */ }
      Object.entries(tbl.widths).forEach(([c, w]) => { ws.getRange(`${c}:${c}`).format.columnWidth = Math.floor(w * 7 + 5) * 0.75; });
      try { ws.freezePanes.freezeRows(tbl.headerRow); } catch (e) { /* ignore */ }
      try {
        ws.pageLayout.orientation = Excel.PageOrientation.landscape;
        ws.pageLayout.paperSize = Excel.PaperType.a4;
        ws.pageLayout.zoom = { horizontalFitToPages: 1, verticalFitToPages: 0 };
        ws.pageLayout.setPrintTitleRows(`$${tbl.headerRow}:$${tbl.headerRow}`);
      } catch (e) { /* ignore */ }
      ws.activate();
      await ctx.sync();
    });
    return name;
  }
  async function writeInline(k, chk, det) {
    const t = V.inlineTable(k, chk);
    const W = t.head.length;
    await Excel.run(async ctx => {
      const ws = ctx.workbook.worksheets.getItem(repName);
      const all = await usedValues(ctx, repName, 'values');
      const nRows = all.length;
      // คอลัมน์เริ่ม: ที่เคยเขียนไว้ (หาจากหัว) หรือถัดจากคอลัมน์สุดท้ายที่มีข้อมูล เว้น 1 คอลัมน์
      let start = -1, last = 0;
      all.forEach(r => r.forEach((v, j) => { if (String(v).startsWith(V.INLINE_TAG) && start < 0) start = j; if (v !== '' && v !== null) last = Math.max(last, j); }));
      if (start < 0) start = last + 2;
      else { const old = ws.getRangeByIndexes(0, start, Math.max(nRows, 1), Math.max(W, last - start + 1)); try { old.conditionalFormats.clearAll(); } catch (e) { /* ignore */ } old.clear('All'); }
      const hr = det.headerRow; // 0-based
      const firstRow = hr, lastRow = Math.max(...[...t.byRow.keys()]) - 1;
      const extraAt = Math.max(nRows, lastRow + 1) + 2;
      const total = (extraAt + 2 + t.extra.length) - firstRow;
      const grid = Array.from({ length: total }, () => Array(W).fill(''));
      grid[0] = t.head.slice();
      t.byRow.forEach((cells, rowNo) => { grid[rowNo - 1 - firstRow] = cells.map(v => v ?? ''); });
      grid[extraAt - firstRow] = [t.summary, ...Array(W - 1).fill('')];
      if (t.extra.length) {
        grid[extraAt + 1 - firstRow] = [`ใบในไฟล์สแกนที่ไม่ตรงกับรายการใดในรายงาน ${t.extra.length} ใบ (อาจลืมบันทึก บันทึกผิดเดือน หรือเป็นเอกสารประกอบ)`, ...Array(W - 1).fill('')];
        t.extra.forEach((cells, i) => { grid[extraAt + 2 - firstRow + i] = cells.map(v => v ?? ''); });
      }
      const rg = ws.getRangeByIndexes(firstRow, start, total, W);
      t.textCols.forEach(c => { ws.getRangeByIndexes(firstRow, start + c, total, 1).numberFormat = Array(total).fill(['@']); });
      rg.values = grid;
      t.numCols.forEach(c => { ws.getRangeByIndexes(firstRow + 1, start + c, total - 1, 1).numberFormat = Array(total - 1).fill([NUMFMT]); });
      const h = ws.getRangeByIndexes(firstRow, start, 1, W);
      h.format.fill.color = '#0f6cbd'; h.format.font.color = '#ffffff'; h.format.font.bold = true; h.format.wrapText = true; h.format.verticalAlignment = 'Center';
      t.statCols.forEach(c => { ws.getRangeByIndexes(firstRow + 1, start + c, total - 1, 1).format.horizontalAlignment = 'Center'; });
      t.status.forEach((st, rowNo) => {
        if (st === V.OK) return;
        ws.getRangeByIndexes(rowNo - 1, start, 1, 2).format.fill.color = st === V.BAD ? '#fde7e9' : '#fff4ce';
      });
      ws.getRangeByIndexes(extraAt, start, 2, 1).format.font.bold = true;
      try {
        const area = ws.getRangeByIndexes(firstRow + 1, start, lastRow - firstRow, W);
        [[V.OK, '#107c41'], [V.WARN, '#b57700'], [V.BAD, '#c50f1f']].forEach(([tx, c]) => {
          const cf = area.conditionalFormats.add(Excel.ConditionalFormatType.containsText);
          cf.textComparison.format.font.color = c; cf.textComparison.format.font.bold = true;
          cf.textComparison.rule = { operator: Excel.ConditionalTextOperator.contains, text: tx };
        });
      } catch (e) { /* Excel รุ่นเก่า */ }
      t.widths.forEach((w, i) => { ws.getRangeByIndexes(0, start + i, 1, 1).getEntireColumn().format.columnWidth = Math.floor(w * 7 + 5) * 0.75; });
      ws.getRangeByIndexes(firstRow + 1, start + 1, total - 1, 1).format.wrapText = false;
      ws.activate();
      ws.getRangeByIndexes(firstRow, start, 1, 1).select();
      await ctx.sync();
    });
    return repName;
  }
  function showSummary(chk, sheet, usage, errors) {
    const c = s => chk.results.filter(x => x.overall === s).length;
    $('vSum').className = '';
    $('vSum').innerHTML = `<div class="sum"><div class="s-ok"><b>${c(V.OK)}</b>ผ่าน</div><div class="s-warn"><b>${c(V.WARN)}</b>ควรตรวจ</div><div class="s-bad"><b>${c(V.BAD)}</b>ไม่ผ่าน</div></div>` +
      `<div class="hint">ผลอยู่ในชีต <b>${esc(sheet)}</b>${$('vOut').value === 'inline' ? ' (คอลัมน์ต่อท้ายทางขวาของรายงาน)' : ''}` + (chk.extra.length ? ` · ใบในไฟล์สแกนที่ไม่อยู่ในรายงาน ${chk.extra.length} ใบ (ใต้รายงาน)` : '') +
      (usage && usage.calls ? ` · AI อ่าน ${usage.calls} หน้า ใช้ ${usage.in.toLocaleString()} + ${usage.out.toLocaleString()} token ≈ ${V.costTHB(usage.model, usage.in, usage.out, USD_THB).toFixed(2)} บาท` : '') + '</div>' +
      (errors && errors.length ? `<div class="hint bad">อ่านไม่สำเร็จ ${errors.length} หน้า — กดปุ่มอ่านอีกครั้งเพื่อลองเฉพาะหน้าที่เหลือ<br>${errors.slice(0, 3).map(esc).join('<br>')}</div>` : '');
    const ul = $('vIssues'); ul.innerHTML = '';
    chk.results.filter(x => x.overall !== V.OK).slice(0, 30).forEach(x => {
      const li = document.createElement('li');
      li.innerHTML = `<span class="${x.overall === V.BAD ? 'bad' : ''}">${x.overall}</span> <b>${esc(x.r.no)}. ${esc(x.r.inv)}</b> ${esc(x.r.name).slice(0, 40)}<br><span class="mut">${esc(x.notes.join(' · ')).slice(0, 220)}</span>`;
      ul.appendChild(li);
    });
    $('v4').classList.add('done');
  }
  async function runCheck(withAI) {
    const k = kind(); const { list, period, det } = report(); const co = company();
    if (!co.tax) throw new Error('ใส่เลขประจำตัวผู้เสียภาษีของบริษัทในขั้นที่ 2 (ใช้ตรวจว่าใบกำกับออกให้/ออกโดยบริษัทเราจริง)');
    const pages = await scanPages();
    const cache = await readCache();
    if (withAI && $('vReread').checked) pages.forEach(p => { const c = cache.get(p.key); if (c && !String(c.model).includes('v' + V.PROMPT_VER)) cache.delete(p.key); });
    let res = null;
    if (withAI) {
      stopFlag = false;
      $('vRun').classList.add('hide'); $('vStop').classList.remove('hide'); $('vStop').disabled = false;
      try { res = await readPages(pages, cache); }
      finally { $('vRun').classList.remove('hide'); $('vStop').classList.add('hide'); }
      if (stopFlag) { log(`หยุดแล้ว — อ่านไว้ ${res.read} หน้า เก็บในชีต ${CACHE} กดอ่านใหม่จะทำต่อ`, 'mut'); }
    }
    const missing = pages.filter(p => !cache.has(p.key)).length;
    if (missing === pages.length) throw new Error('ยังไม่มีหน้าที่ AI อ่านแล้ว — กดปุ่ม "อ่านใบกำกับด้วย AI แล้วตรวจ" ก่อน');
    const docs = V.groupPages(pagesFromCache(pages, cache));
    const chk = V.check(k, list, docs, co, period);
    const now = new Date();
    const tbl = V.resultTable(k, chk, {
      company: co.name || det.meta.company, period, order: 'scan', when: now.toLocaleString('th-TH'),
      cost: res && res.usage.calls ? `ค่า AI รอบนี้ ≈ ${V.costTHB(res.usage.model, res.usage.in, res.usage.out, USD_THB).toFixed(2)} บาท` : '',
    });
    if (missing) tbl.rows[1].cells[0] += ` · ยังไม่ได้อ่าน ${missing} หน้า`;
    const sheet = $('vOut').value === 'sheet' ? await writeResult(k, tbl, period) : await writeInline(k, chk, det);
    showSummary(chk, sheet, res && res.usage, res && res.errors);
    log(`ตรวจ VAT ${k === 'buy' ? 'ซื้อ' : 'ขาย'} เสร็จ — ดูชีต ${sheet}`, 'ok');
  }

  // ============================================================ init
  function init() {
    if (inited) return; inited = true;
    const tab = which => {
      $('tabFS').classList.toggle('hide', which !== 'fs'); $('tabVAT').classList.toggle('hide', which !== 'vat');
      $('tabBtnFS').classList.toggle('on', which === 'fs'); $('tabBtnVAT').classList.toggle('on', which === 'vat');
      document.querySelector('header h1').textContent = which === 'vat' ? '🧾 ตรวจ VAT' : '📊 ออกงบการเงิน';
      document.querySelector('header p').textContent = which === 'vat' ? 'รายงานภาษีซื้อ/ขาย + สแกนใบกำกับ → AI อ่าน → ชนยอดทีละใบ' : 'งบทดลอง → ข้อมูลกิจการ → จัด Group → งบการเงิน + หมายเหตุ (รูปแบบงบแสงฟ้า)';
      store.set('tab', which);
      if (which === 'vat') guard(() => listSheets(true));
    };
    $('tabBtnFS').onclick = () => tab('fs'); $('tabBtnVAT').onclick = () => tab('vat');
    $('vTax').value = store.get('vat.tax') || ''; $('vName').value = store.get('vat.name') || '';
    $('vBranches').value = store.get('vat.branches') || '00000';
    $('vModel').value = store.get('vat.model.' + $('aiProv').value) || VAT_MODEL[$('aiProv').value];
    $('aiProv').addEventListener('change', () => { $('vModel').value = store.get('vat.model.' + $('aiProv').value) || VAT_MODEL[$('aiProv').value]; });
    $('vModel').onchange = () => { store.set('vat.model.' + $('aiProv').value, $('vModel').value.trim()); updateScanInfo(); };
    $('vRepSheet').onchange = () => guard(readRepSheet);
    $('vScans').onchange = () => updateScanInfo();
    $('vReread').onchange = () => updateScanInfo();
    $('vOut').value = store.get('vat.out') || 'inline';
    $('vOut').onchange = () => store.set('vat.out', $('vOut').value);
    $('vRepReload').onclick = () => guard(() => listSheets(true));
    // เปลี่ยนชีตใน Excel → อ่านรายงานจากชีตนั้นให้อัตโนมัติ
    Excel.run(async ctx => { ctx.workbook.worksheets.onActivated.add(() => { if (!$('tabVAT').classList.contains('hide')) listSheets(true).catch(() => {}); }); await ctx.sync(); }).catch(() => {});
    $('vRun').onclick = () => guard(() => runCheck(true));
    $('vRecheck').onclick = () => guard(() => runCheck(false));
    $('vStop').onclick = () => { stopFlag = true; $('vStop').disabled = true; prog('กำลังหยุด… รอหน้าที่กำลังอ่านอยู่ให้เสร็จ'); };
    // เติมเลขผู้เสียภาษีจากชีตข้อมูลประกอบ (ถ้าเคยออกงบในไฟล์นี้)
    if (!$('vTax').value) Excel.run(async ctx => {
      if (!(await sheetExists(ctx, FSCore.SH.INP))) return;
      const v = await usedValues(ctx, FSCore.SH.INP, 'values');
      const r = v.find(x => x[0] === 'regno'); const n = r && String(r[2] || r[1] || '').replace(/\D/g, '');
      if (n && V.taxIdValid(n) && !$('vTax').value) $('vTax').value = n;
      const c = v.find(x => x[0] === 'company'); if (c && !$('vName').value) $('vName').value = String(c[2] || c[1] || '');
    }).catch(() => {});
    if (store.get('tab') === 'vat') tab('vat');
  }
  // stop button must stay clickable while busy() disables all buttons
  const _busy = window.busy;
  window.busy = function (on) { _busy(on); const s = document.getElementById('vStop'); if (s && !s.classList.contains('hide') && !stopFlag) s.disabled = false; };
  window.VatUI = { init };
  Office.onReady(() => init());
})();
