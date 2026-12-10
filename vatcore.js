/* vatcore.js — ตรรกะตรวจ VAT ซื้อ/ขาย (ไม่แตะ Excel) ใช้ได้ทั้งในเบราว์เซอร์และ Node
 * รายงานภาษีจาก PEAK (หรือโปรแกรมอื่นที่มีหัวคอลัมน์คล้ายกัน) + ผลที่ AI อ่านจากสแกนใบกำกับทีละหน้า
 * → จับคู่ → ตรวจทีละช่อง → ตารางผล ✔ ⚠ ✘
 */
(function (root) {
  'use strict';
  const OK = '✔', WARN = '⚠', BAD = '✘', NA = '-';

  // ================================================================ helpers
  const thaiDigits = s => String(s ?? '').replace(/[๐-๙]/g, d => String('๐๑๒๓๔๕๖๗๘๙'.indexOf(d)));
  const digits = s => thaiDigits(s).replace(/\D/g, '');
  const normInv = s => thaiDigits(s).toUpperCase().replace(/[^A-Z0-9]/g, '');
  /** เลขที่แบบแยกส่วน ไม่สนเลข 0 นำหน้า: "เล่ม 01 เลขที่ 0234" = "01/234" = "1-234" */
  const invTokens = s => (thaiDigits(s).toUpperCase().replace(/เล่มที่|เล่ม|เลขที่|BOOK|NO\.?/g, ' ').match(/[A-Z]+|\d+/g) || []).map(t => /^\d+$/.test(t) ? String(+t) : t).join('-');
  function invMatch(a, b) {
    if (!a || !b) return 0;
    if (normInv(a) === normInv(b) || invTokens(a) === invTokens(b)) return 2;
    const x = invTokens(a), y = invTokens(b);
    // บนใบมีแค่เลขที่ (ไม่มีเล่ม) หรือกลับกัน: ส่วนท้ายตรงกัน
    if (x && y && (x.endsWith('-' + y) || y.endsWith('-' + x))) return 1;
    const p = normInv(a), q = normInv(b);
    if (p.length >= 5 && q.length >= 5 && (p.includes(q) || q.includes(p))) return 1;
    return 0;
  }
  const num = v => { if (v === null || v === undefined || v === '') return null; const n = typeof v === 'number' ? v : parseFloat(thaiDigits(v).replace(/[,\s฿]/g, '')); return isFinite(n) ? n : null; };
  const near = (a, b, tol) => a !== null && b !== null && Math.abs(a - b) <= (tol ?? 0.015);
  const r2 = v => Math.round(v * 100) / 100;

  /** เลขประจำตัวผู้เสียภาษี 13 หลัก: ตรวจหลักสุดท้าย (mod 11) */
  function taxIdValid(t) {
    t = digits(t);
    if (t.length !== 13) return false;
    let s = 0; for (let i = 0; i < 12; i++) s += +t[i] * (13 - i);
    return (11 - (s % 11)) % 10 === +t[12];
  }
  /** สาขา: "สำนักงานใหญ่"/"00000"/"Head office" → "00000", "สาขา 1" → "00001" */
  function normBranch(b) {
    const s = String(b ?? '').trim();
    if (!s) return '';
    if (/ใหญ่|head|^0+$|^h\.?o\.?$/i.test(s)) return '00000';
    const d = digits(s);
    return d ? d.padStart(5, '0').slice(-5) : '';
  }
  /** วันที่: 'dd/mm/yyyy' (ค.ศ./พ.ศ.), 'yyyy-mm-dd', Date, เลขซีเรียล Excel → {y,m,d} ค.ศ. */
  function parseDate(v) {
    if (v === null || v === undefined || v === '') return null;
    if (v instanceof Date) return { y: v.getFullYear(), m: v.getMonth() + 1, d: v.getDate() };
    if (typeof v === 'number' && v > 20000 && v < 80000) { const t = new Date(Math.round((v - 25569) * 86400000)); return { y: t.getUTCFullYear(), m: t.getUTCMonth() + 1, d: t.getUTCDate() }; }
    const s = thaiDigits(v).trim();
    let m = s.match(/^(\d{4})-(\d{1,2})-(\d{1,2})/);
    let y, mo, d;
    if (m) { y = +m[1]; mo = +m[2]; d = +m[3]; }
    else if ((m = s.match(/^(\d{1,2})[\/.\-](\d{1,2})[\/.\-](\d{2,4})/))) { d = +m[1]; mo = +m[2]; y = +m[3]; if (y < 100) y += y > 50 ? 2500 : 2000; }
    else return null;
    if (y > 2400) y -= 543;
    if (!(mo >= 1 && mo <= 12 && d >= 1 && d <= 31)) return null;
    return { y, m: mo, d };
  }
  const fmtDate = p => p ? `${String(p.d).padStart(2, '0')}/${String(p.m).padStart(2, '0')}/${p.y}` : '';
  const sameDate = (a, b) => a && b && a.y === b.y && a.m === b.m && a.d === b.d;
  const monthsBetween = (from, toY, toM) => (toY - from.y) * 12 + (toM - from.m);

  /** ชื่อกิจการ: ตัดคำนำหน้า/ท้าย แล้วเทียบความเหมือนแบบ bigram (0–1) */
  function coreName(s) {
    return String(s ?? '').toLowerCase()
      .replace(/บริษัท|บจก\.?|จำกัด|\(มหาชน\)|มหาชน|ห้างหุ้นส่วนจำกัด|ห้างหุ้นส่วนสามัญ|หจก\.?|หสน\.?|สำนักงานใหญ่|สาขา\s*\S*|co\.?,?|ltd\.?|limited|company|public|\(thailand\)|ประเทศไทย/g, '')
      .replace(/^(นาย|นางสาว|นาง|น\.ส\.)\s*/, '')
      .replace(/[^฀-๿a-z0-9]/g, '');
  }
  function nameSim(a, b) {
    const x = coreName(a), y = coreName(b);
    if (!x || !y) return 0;
    if (x === y || x.includes(y) || y.includes(x)) return 1;
    const bg = s => { const m = new Map(); for (let i = 0; i < s.length - 1; i++) { const k = s.slice(i, i + 2); m.set(k, (m.get(k) || 0) + 1); } return m; };
    const A = bg(x), B = bg(y); let inter = 0, tot = 0;
    A.forEach((v, k) => { inter += Math.min(v, B.get(k) || 0); tot += v; }); B.forEach(v => { tot += v; });
    return tot ? (2 * inter) / tot : 0;
  }

  // ================================================================ report
  const COLS = [
    ['no', /^ลำดับ/], ['inv', /เลขที่ใบกำกับ|เลขที่เอกสาร|invoice\s*no/i], ['date', /วันที่ใบกำกับ|วันที่เอกสาร|^วันที่$|date/i],
    ['period', /งวดภาษี/], ['ref', /เอกสารอ้างอิง/], ['type', /ประเภทใบกำกับ|ประเภทเอกสาร/], ['name', /^(?!รหัส).*(?:ผู้ติดต่อ)|ชื่อผู้ขาย|ชื่อผู้ซื้อ|ชื่อลูกค้า|ชื่อคู่ค้า|ผู้ขาย|ผู้ซื้อ/],
    ['tax', /เลขทะเบียนผู้เสียภาษี|เลขประจำตัวผู้เสียภาษี|tax\s*id/i], ['branch', /สาขา/], ['exempt', /ยกเว้น/], ['zero', /ภาษี\s*0\s*%/],
    ['base', /ภาษี\s*7\s*%|มูลค่าสินค้า|ฐานภาษี|มูลค่าก่อน/], ['vat', /^ภาษีมูลค่าเพิ่ม$|^vat$|จำนวนภาษี/i], ['total', /มูลค่ารวม|รวมภาษี|ยอดรวม|total/i], ['status', /^สถานะ/],
  ];
  /** หาแถวหัวตารางและคอลัมน์ จากชีตรายงาน (2D array) */
  function detectReport(rows) {
    let best = { row: -1, score: 0, cols: {} };
    rows.slice(0, 15).forEach((r, i) => {
      const cols = {}; let score = 0;
      (r || []).forEach((v, j) => {
        const s = String(v ?? '').trim(); if (!s) return;
        for (const [k, re] of COLS) if (!(k in cols) && re.test(s)) { cols[k] = j; score++; break; }
      });
      if (score > best.score) best = { row: i, score, cols };
    });
    // ข้อมูลหัวรายงาน PEAK (ชื่อกิจการ/งวดภาษี) ที่อยู่ด้านขวา
    const meta = { company: '', period: null, kind: '' };
    rows.slice(0, 15).forEach(r => (r || []).forEach((v, j) => {
      const s = String(v ?? '');
      if (/ชื่อกิจการ/.test(s)) meta.company = String((r[j + 1] ?? '')).replace(/\s+/g, ' ').trim();
      if (/งวดภาษี\s*:/.test(s)) { const p = parseDate(r[j + 1]); if (p) meta.period = { y: p.y, m: p.m }; }
      if (/ชื่อรายงาน/.test(s)) { const t = String(r[j + 1] ?? ''); meta.kind = /ซื้อ/.test(t) ? 'buy' : (/ขาย/.test(t) ? 'sell' : ''); }
    }));
    return { headerRow: best.row, cols: best.cols, meta };
  }
  function readReport(rows, det) {
    const c = det.cols; const out = [];
    for (let i = det.headerRow + 1; i < rows.length; i++) {
      const r = rows[i] || [];
      const inv = String(r[c.inv] ?? '').trim();
      const base = num(r[c.base]), vat = num(r[c.vat]), total = num(r[c.total]);
      if (!inv && base === null && vat === null) continue;
      if (/^รวม/.test(String(r[c.name] ?? r[c.tax] ?? '').trim()) && !inv) continue;
      if (!inv) continue;
      out.push({
        row: i + 1, no: c.no !== undefined ? r[c.no] : out.length + 1, inv, date: parseDate(r[c.date]), dateRaw: r[c.date],
        period: c.period !== undefined ? String(r[c.period] ?? '') : '', type: c.type !== undefined ? String(r[c.type] ?? '') : '',
        name: String(r[c.name] ?? '').trim(), tax: digits(r[c.tax]), branchRaw: String(r[c.branch] ?? '').trim(), branch: normBranch(r[c.branch]),
        exempt: num(r[c.exempt]) || 0, zero: num(r[c.zero]) || 0, base: base || 0, vat: vat || 0, total: total || 0,
        status: c.status !== undefined ? String(r[c.status] ?? '') : '',
      });
    }
    return out;
  }

  // ================================================================ AI per page
  function pagePrompt() {
    return [
      'ภาพนี้คือเอกสาร 1 หน้า (สแกน) ของไทย เช่น ใบกำกับภาษี ใบเสร็จรับเงิน ใบแจ้งหนี้ อ่านแล้วตอบเป็น JSON เท่านั้น ไม่มีข้อความอื่น:',
      '{"invoices":[{',
      ' "doc_type":"ใบกำกับภาษีเต็มรูป|ใบกำกับภาษีอย่างย่อ|ใบลดหนี้|ใบเพิ่มหนี้|ใบเสร็จรับเงิน (ไม่ใช่ใบกำกับ)|ใบแจ้งหนี้ (ไม่ใช่ใบกำกับ)|หน้าต่อเนื่อง|อื่นๆ",',
      ' "has_tax_invoice_word":true,  "page_of":"เช่น 1/2 ถ้ามีระบุ ไม่มีให้ใส่ \"\"",',
      ' "invoice_no":"เลขที่ใบกำกับ ถ้ามีทั้งเล่มที่และเลขที่ ให้ตอบ เล่ม/เลขที่ เช่น เล่มที่ 01 เลขที่ 234 → 01/234", "date":"YYYY-MM-DD เป็นปี ค.ศ. (แปลง พ.ศ. ลบ 543)",',
      ' "seller":{"name":"","tax_id":"ตัวเลข 13 หลักล้วน","branch":"00000 ถ้าสำนักงานใหญ่ หรือเลขสาขา 5 หลัก","address":""},',
      ' "buyer":{"name":"","tax_id":"","branch":"","address":""},',
      ' "items":"สรุปรายการสินค้า/บริการสั้นๆ ไม่เกิน 80 ตัวอักษร",',
      ' "base":ตัวเลขมูลค่าก่อน VAT, "vat":ตัวเลข VAT, "total":ตัวเลขรวม VAT, "vat_rate":7,',
      ' "handwritten":false, "unclear":"ช่องที่อ่านไม่ชัด ถ้ามี"}]}',
      'กติกา:',
      '- seller = ผู้ออกใบกำกับ: ชื่อ/โลโก้/ที่อยู่/เลขประจำตัวผู้เสียภาษี ที่หัวกระดาษด้านบน (มักอยู่ใกล้คำว่า ใบกำกับภาษี) · buyer = ข้อมูลในกรอบ ลูกค้า / ผู้ซื้อ / นามผู้ซื้อ / Customer / Sold to / Bill to — อย่าสลับกัน',
      '- เลขประจำตัวผู้เสียภาษี 13 หลัก ให้อ่านทีละหลักอย่างระวัง ตรวจว่าเป็นของผู้ขายหรือผู้ซื้อจากตำแหน่งบนเอกสาร ถ้าหลักใดไม่ชัดให้บอกใน unclear',
      '- has_tax_invoice_word = true ถ้ามีคำว่า "ใบกำกับภาษี" หรือ "TAX INVOICE" ที่ใดก็ได้บนเอกสาร รวมถึงชื่อเอกสารแบบรวม เช่น ใบส่งของ/ใบกำกับภาษี, ใบเสร็จรับเงิน/ใบกำกับภาษี, ใบแจ้งหนี้/ใบกำกับภาษี (ซึ่งถือเป็นใบกำกับภาษีเต็มรูป)',
      '- ตัวเลขเงินเป็น number ไม่มีจุลภาค ถ้าอ่านไม่ได้ใส่ null · total = ยอดรวมภาษี "ก่อน" หักภาษี ณ ที่จ่าย',
      '- ถ้าในหน้ามีต้นฉบับและสำเนาของใบเดียวกัน ให้ตอบเป็นใบเดียว · ถ้ามีหลายใบที่เลขที่ต่างกัน ให้ตอบทุกใบใน invoices',
      '- หน้าที่เป็นหน้าต่อจากหน้าก่อน (เช่น หน้า 2/2 ไม่มียอดรวม) ให้ doc_type = "หน้าต่อเนื่อง" และใส่ invoice_no ถ้ามองเห็น',
      '- ชื่อให้ใช้ภาษาไทยตามที่พิมพ์ ถ้ามีทั้งไทยและอังกฤษ · เลขประจำตัวผู้เสียภาษีตัดขีด/ช่องว่างออก',
    ].join('\n');
  }
  function parsePage(text) {
    const m = String(text).match(/\{[\s\S]*\}/);
    if (!m) throw new Error('AI ไม่ได้ตอบเป็น JSON');
    const o = JSON.parse(m[0]);
    const list = Array.isArray(o.invoices) ? o.invoices : [o];
    return list.map(x => ({
      doc_type: String(x.doc_type || ''), has_word: x.has_tax_invoice_word !== false, page_of: String(x.page_of || ''),
      inv: String(x.invoice_no || '').trim(), date: parseDate(x.date),
      seller: { name: String(x.seller?.name || ''), tax: digits(x.seller?.tax_id), branch: normBranch(x.seller?.branch), address: String(x.seller?.address || '') },
      buyer: { name: String(x.buyer?.name || ''), tax: digits(x.buyer?.tax_id), branch: normBranch(x.buyer?.branch), address: String(x.buyer?.address || '') },
      items: String(x.items || '').slice(0, 120), base: num(x.base), vat: num(x.vat), total: num(x.total),
      handwritten: !!x.handwritten, unclear: String(x.unclear || ''),
    }));
  }

  /** รวมหน้าที่เป็นใบเดียวกัน: pages = [{file, page, data:[...]}] ตามลำดับไฟล์/หน้า → docs */
  function groupPages(pages) {
    const docs = []; let cur = null;
    pages.forEach(p => {
      (p.data || []).forEach(d => {
        const cont = /ต่อเนื่อง/.test(d.doc_type) || /^[2-9]\d*\s*\/\s*\d+/.test(d.page_of);
        const sameInv = cur && d.inv && cur.inv && normInv(d.inv) === normInv(cur.inv);
        if (cur && cur.file === p.file && (sameInv || (cont && (!d.inv || sameInv)))) {
          cur.pages.push(p.page);
          ['base', 'vat', 'total'].forEach(k => { if (d[k] !== null) cur[k] = d[k]; });
          ['seller', 'buyer'].forEach(k => ['name', 'tax', 'branch', 'address'].forEach(f => { if (!cur[k][f] && d[k][f]) cur[k][f] = d[k][f]; }));
          if (!cur.date && d.date) cur.date = d.date;
          if (d.items && !cur.items.includes(d.items)) cur.items = (cur.items + ' · ' + d.items).slice(0, 160);
          cur.handwritten = cur.handwritten || d.handwritten;
          if (d.unclear) cur.unclear = [cur.unclear, d.unclear].filter(Boolean).join(' / ');
          return;
        }
        cur = Object.assign({ file: p.file, pages: [p.page] }, JSON.parse(JSON.stringify(d)));
        cur.date = d.date;
        docs.push(cur);
      });
    });
    return docs;
  }

  // ================================================================ match + checks
  /**
   * kind: 'buy' | 'sell' · company: {tax, name, branches:['00000','00001']} · period: {y,m}
   * report: readReport() · docs: groupPages()
   */
  function check(kind, report, docs, company, period) {
    docs = docs.map(d => {
      const us = company && company.tax;
      if (!us) return d;
      const sTax = d.seller.tax, bTax = d.buyer.tax;
      const ourSide = kind === 'buy' ? 'buyer' : 'seller', other = kind === 'buy' ? 'seller' : 'buyer';
      if (d[other].tax === us && d[ourSide].tax !== us) {
        const c = Object.assign({}, d, { seller: d.buyer, buyer: d.seller, swapped: true });
        return c;
      }
      return d;
    });
    const party = d => kind === 'buy' ? d.seller : d.buyer;   // คู่ค้าบนใบกำกับ
    const self = d => kind === 'buy' ? d.buyer : d.seller;    // ฝั่งเรา บนใบกำกับ
    // ---- คะแนนจับคู่
    const pairs = [];
    report.forEach((r, ri) => docs.forEach((d, di) => {
      let s = 0;
            const im = invMatch(r.inv, d.inv); if (im === 2) s += 6; else if (im === 1) s += 4;
      if (r.tax && party(d).tax === r.tax) s += 3;
      if (near(d.total, r.total, 0.011)) s += 3;
      if (near(d.base, r.base, 0.011)) s += 1;
      if (near(d.vat, r.vat, 0.011)) s += 1;
      if (sameDate(d.date, r.date)) s += 1;
      if (s >= 6) pairs.push([s, ri, di]);
    }));
    pairs.sort((x, y) => y[0] - x[0]);
    const r2d = new Map(), usedD = new Set();
    pairs.forEach(([, ri, di]) => { if (!r2d.has(ri) && !usedD.has(di)) { r2d.set(ri, di); usedD.add(di); } });

    // ---- เลขที่ซ้ำในรายงาน / เลขที่เรียงต่อเนื่อง (ขาย)
    const dupKey = new Map();
    report.forEach(r => { const k = (kind === 'buy' ? r.tax : '') + '|' + normInv(r.inv); dupKey.set(k, (dupKey.get(k) || 0) + 1); });
    const series = {};
    if (kind === 'sell') report.forEach(r => { const m = r.inv.match(/^(.*?)(\d+)$/); if (m) (series[m[1]] = series[m[1]] || []).push(+m[2]); });
    const gaps = {}; Object.entries(series).forEach(([k, v]) => { const s = new Set(v); const g = []; for (let i = Math.min(...v); i <= Math.max(...v); i++) if (!s.has(i)) g.push(k + i); if (g.length) gaps[k] = g; });

    const FORBID = /ค่ารับรอง|รับรองลูกค้า|อาหาร|เครื่องดื่ม|ภัตตาคาร|ร้านอาหาร|สุรา|ไวน์|เบียร์|ของขวัญ|กระเช้า|ของชำร่วย|รถยนต์นั่ง|รถเก๋ง|ค่าน้ำมันรถ|น้ำมันเชื้อเพลิง|แก๊สโซฮอล์|ดีเซล|เบนซิน|ทางด่วน|ซ่อมรถ|ประกันรถ|ที่พัก|โรงแรม|กอล์ฟ|ส่วนตัว/;
    const results = report.map((r, ri) => {
      const st = {}; const notes = [];
      const di = r2d.get(ri); const d = di !== undefined ? docs[di] : null;
      const repWeird = /[฀-๿]/.test(r.inv) && !/[฀-๿]/.test(d ? d.inv : '');
      st.found = d ? OK : BAD;
      if (!d) notes.push('ไม่พบใบกำกับในไฟล์สแกน');
      // เลขที่
      if (repWeird) { st.inv = BAD; notes.push(`เลขที่ในรายงานมีอักขระไทยปน ("${r.inv}") — แก้ในโปรแกรมบัญชี`); }
      else if (!d) st.inv = NA;
      else if (invMatch(d.inv, r.inv) === 2) st.inv = OK;
      else if (invMatch(d.inv, r.inv) === 1 && /\//.test(r.inv) && !/\//.test(d.inv)) { st.inv = WARN; notes.push(`บนใบอ่านได้เลขที่ "${d.inv}" — ตรวจเล่มที่ (รายงานเป็น ${r.inv})`); }
      else if (!d.inv) { st.inv = WARN; notes.push('AI อ่านเลขที่ใบกำกับไม่ได้ (จับคู่จากยอดเงิน/เลขผู้เสียภาษี)'); }
      else { st.inv = WARN; notes.push(`เลขที่บนใบ "${d.inv}" ไม่ตรงกับรายงาน`); }
      if ((dupKey.get((kind === 'buy' ? r.tax : '') + '|' + normInv(r.inv)) || 0) > 1) { st.inv = BAD; notes.push('เลขที่ใบกำกับซ้ำในรายงาน'); }
      // คู่ค้า
      const pt = d ? party(d) : null;
      if (kind === 'buy' || r.tax) {
        if (r.tax && !taxIdValid(r.tax)) { st.party = BAD; notes.push(`เลขผู้เสียภาษี ${r.tax} ในรายงานไม่ถูกต้อง (หลักตรวจสอบไม่ผ่าน)`); }
        else if (kind === 'buy' && !r.tax) { st.party = BAD; notes.push('รายงานไม่มีเลขผู้เสียภาษีผู้ขาย'); }
        else st.party = OK;
      } else st.party = OK;
      if (d && st.party === OK) {
        if (r.tax && pt.tax && pt.tax !== r.tax) {
          const diff = pt.tax.length === r.tax.length ? [...pt.tax].filter((c, i) => c !== r.tax[i]).length : 99;
          const sf0 = self(d);
          if (sf0.tax === r.tax) { st.party = WARN; notes.push(`เลข ${r.tax} อยู่บนใบแต่ AI จัดผิดช่อง — ดูภาพอีกครั้ง`); }
          else if (diff <= 2 || !taxIdValid(pt.tax)) { st.party = WARN; notes.push(`AI อ่านเลขผู้เสียภาษี${kind === 'buy' ? 'ผู้ขาย' : 'ลูกค้า'}ได้ ${pt.tax} ต่างจากรายงาน ${diff <= 2 ? diff + ' หลัก' : ''} — น่าจะอ่านพลาด ดูภาพยืนยัน`); }
          else { st.party = BAD; notes.push(`เลขผู้เสียภาษี${kind === 'buy' ? 'ผู้ขาย' : 'ลูกค้า'}บนใบ ${pt.tax} ≠ รายงาน ${r.tax}`); }
        }
        else if (r.tax && !pt.tax) { st.party = WARN; notes.push('AI อ่านเลขผู้เสียภาษีคู่ค้าบนใบไม่ได้'); }
        if (r.branch && pt.branch && pt.branch !== r.branch) { st.party = st.party === BAD ? BAD : WARN; notes.push(`สาขาคู่ค้าบนใบ ${pt.branch} ≠ รายงาน ${r.branch}`); }
        if (r.name && pt.name && nameSim(r.name, pt.name) < 0.55 && !(r.tax && pt.tax === r.tax)) { st.party = st.party === BAD ? BAD : WARN; notes.push(`ชื่อบนใบ "${pt.name}" ต่างจากรายงาน`); }
      }
      // ยอดเงิน
      if (!d) st.amt = NA;
      else {
        const diffs = [];
        if (!near(d.base, r.base)) diffs.push(`ฐานภาษี ${d.base ?? '?'}`);
        if (!near(d.vat, r.vat)) diffs.push(`VAT ${d.vat ?? '?'}`);
        if (!near(d.total, r.total) && d.total !== null) diffs.push(`รวม ${d.total}`);
        st.amt = diffs.length ? (d.base === null || d.vat === null ? WARN : BAD) : OK;
        if (diffs.length) notes.push('ยอดบนใบ: ' + diffs.join(', '));
      }
      st.vat7 = near(r.vat, r2(r.base * 0.07), 0.015) ? OK : BAD;
      if (st.vat7 === BAD) notes.push(`VAT ในรายงานไม่เท่ากับ 7% ของฐาน (ควรเป็น ${r2(r.base * 0.07).toFixed(2)})`);
      if (!near(r.total, r.base + r.vat + r.exempt + r.zero, 0.02)) notes.push('ฐาน + VAT ≠ ยอดรวม ในรายงาน');
      // วันที่
      if (!r.date) { st.date = WARN; notes.push('วันที่ในรายงานอ่านไม่ได้'); }
      else {
        const mb = period ? monthsBetween(r.date, period.y, period.m) : 0;
        if (kind === 'buy') {
          st.date = mb < 0 ? BAD : (mb > 6 ? BAD : OK);
          if (mb < 0) notes.push('วันที่ใบกำกับอยู่หลังงวดภาษี');
          if (mb > 6) notes.push(`ใบกำกับเกิน 6 เดือน (${mb} เดือน) ใช้สิทธิ์ไม่ได้`);
          else if (mb >= 1) notes.push(`ใช้สิทธิ์ข้ามเดือน (ใบกำกับเดือน ${r.date.m}/${r.date.y}) — ตรวจว่าไม่เคยใช้ในงวดก่อน`);
        } else {
          st.date = mb === 0 ? OK : BAD;
          if (mb !== 0) notes.push('วันที่ใบกำกับไม่อยู่ในงวดภาษีนี้');
        }
        if (d && d.date && !sameDate(d.date, r.date)) { st.date = st.date === BAD ? BAD : WARN; notes.push(`วันที่บนใบ ${fmtDate(d.date)} ≠ รายงาน`); }
      }
      // ฝั่งเรา บนใบ
      if (!d) st.self = NA;
      else {
        const sf = self(d); st.self = OK;
        if (company.tax) {
          if (!sf.tax) { st.self = WARN; notes.push('AI อ่านเลขผู้เสียภาษีของเราบนใบไม่ได้'); }
          else if (sf.tax !== company.tax) {
            const diff = sf.tax.length === 13 ? [...sf.tax].filter((c, i) => c !== company.tax[i]).length : 99;
            if (diff <= 2 || !taxIdValid(sf.tax)) { st.self = WARN; notes.push(`AI อ่านเลขผู้เสียภาษีของเราได้ ${sf.tax} (ต่าง ${diff} หลัก) — น่าจะอ่านพลาด ดูภาพยืนยัน`); }
            else { st.self = BAD; notes.push(`เลขผู้เสียภาษี${kind === 'buy' ? 'ผู้ซื้อ' : 'ผู้ขาย'}บนใบเป็น ${sf.tax} ไม่ใช่ของบริษัทเรา (${company.tax})`); }
          }
        }
        if (company.name && sf.name && nameSim(company.name, sf.name) < 0.5) { st.self = st.self === BAD ? BAD : WARN; notes.push(`ชื่อบริษัทเราบนใบ "${sf.name}" ไม่ตรง`); }
        if (kind === 'buy' && sf.branch && company.branches && company.branches.length && !company.branches.includes(sf.branch)) { st.self = st.self === BAD ? BAD : WARN; notes.push(`สาขาผู้ซื้อบนใบ ${sf.branch} ไม่อยู่ในสาขาของบริษัท`); }
      }
      // ข้อมูลผู้ซื้อ (ขาย): ใบเต็มรูปต้องมีชื่อ/ที่อยู่ผู้ซื้อ
      if (kind === 'sell') {
        const nm = (d ? d.buyer.name : '') || r.name;
        st.buyerInfo = /^(เงินสด|cash|-|ลูกค้าทั่วไป|ทั่วไป)?$/i.test(String(nm).trim()) || (d && !d.buyer.address) ? WARN : OK;
        if (st.buyerInfo === WARN) notes.push('ใบกำกับเต็มรูปไม่มีชื่อ/ที่อยู่ผู้ซื้อ — ถ้าขายปลีกไม่ทราบชื่อ ควรออกใบกำกับอย่างย่อ');
        const m = r.inv.match(/^(.*?)(\d+)$/);
        st.seq = m && gaps[m[1]] ? WARN : OK;
        if (st.seq === WARN) notes.push(`เลขที่ชุด ${m[1]} ขาดช่วง: ${gaps[m[1]].slice(0, 5).join(', ')}${gaps[m[1]].length > 5 ? '…' : ''}`);
      }
      // ประเภทเอกสาร / ภาษีซื้อต้องห้าม (ซื้อ)
      if (kind === 'buy') {
        if (!d) st.doc = NA;
        else if (/อย่างย่อ/.test(d.doc_type)) { st.doc = BAD; notes.push('ใบกำกับภาษีอย่างย่อ ใช้ขอคืนภาษีซื้อไม่ได้'); }
        else if (!d.has_word) { st.doc = BAD; notes.push(`ไม่พบคำว่า "ใบกำกับภาษี" บนเอกสาร (${d.doc_type || '-'}) — ดูภาพยืนยัน`); }
        else st.doc = OK;
        const txt = (d ? d.items : '') + ' ' + r.name;
        st.forbid = FORBID.test(txt) ? WARN : OK;
        if (st.forbid === WARN) notes.push(`อาจเป็นภาษีซื้อต้องห้าม: ${(txt.match(FORBID) || [''])[0]} — พิจารณาว่าเกี่ยวกับกิจการ/รถยนต์นั่ง/ค่ารับรองหรือไม่`);
      }
      if (d && d.swapped) notes.push('AI สลับช่องผู้ขาย/ผู้ซื้อ — ระบบสลับกลับให้แล้ว');
      if (d && d.handwritten) notes.push('ใบเขียนด้วยมือ — ควรดูภาพประกอบ');
      if (d && d.unclear) notes.push('AI อ่านไม่ชัด: ' + d.unclear);
      const vals = Object.values(st);
      const overall = vals.includes(BAD) ? BAD : (vals.includes(WARN) ? WARN : OK);
      return { r, d, di: di === undefined ? Infinity : di, st, overall, notes };
    });
    const extra = docs.filter((d, i) => !usedD.has(i));
    return { results, extra, gaps };
  }

  // ================================================================ result table
  /** สร้างตารางผล (2D + style) สำหรับเขียนลง Excel */
  function resultTable(kind, chk, meta) {
    const BUY = kind === 'buy';
    const head = BUY
      ? ['ลำดับในรายงาน', 'เลขที่ใบกำกับ', 'วันที่', 'ผู้ขาย', 'เลขผู้เสียภาษี', 'สาขา', 'ฐานภาษี', 'VAT', 'รวม', 'ไฟล์ / หน้า', 'พบใบกำกับ', 'เลขที่ตรง', 'ผู้ขาย ชื่อ/เลข/สาขา', 'ยอดเงินตรง', 'VAT = 7%', 'วันที่ / 6 เดือน', 'ผู้ซื้อ (เรา) บนใบ', 'ประเภทใบกำกับ', 'ภาษีซื้อต้องห้าม', 'ผลรวม', 'หมายเหตุ', 'รายการ (AI สรุป)']
      : ['ลำดับในรายงาน', 'เลขที่ใบกำกับ', 'วันที่', 'ลูกค้า', 'เลขผู้เสียภาษี', 'สาขา', 'ฐานภาษี', 'VAT', 'รวม', 'ไฟล์ / หน้า', 'พบใบกำกับ', 'เลขที่ตรง', 'ลูกค้า ชื่อ/เลข/สาขา', 'ยอดเงินตรง', 'VAT = 7%', 'วันที่ในงวด', 'ผู้ขาย (เรา) บนใบ', 'ข้อมูลผู้ซื้อครบ', 'เลขที่ต่อเนื่อง', 'ผลรวม', 'หมายเหตุ', 'รายการ (AI สรุป)'];
    const keys = BUY ? ['found', 'inv', 'party', 'amt', 'vat7', 'date', 'self', 'doc', 'forbid'] : ['found', 'inv', 'party', 'amt', 'vat7', 'date', 'self', 'buyerInfo', 'seq'];
    const cnt = s => chk.results.filter(x => x.overall === s).length;
    const sum = (f) => r2(chk.results.reduce((a, x) => a + (f(x) || 0), 0));
    const rows = [];
    const T = (cells, style) => rows.push({ cells, style: style || {} });
    T([`ผลตรวจ VAT ${BUY ? 'ซื้อ' : 'ขาย'} — ${meta.company || ''}`], { 0: 'title' });
    T([`งวดภาษี ${meta.period ? String(meta.period.m).padStart(2, '0') + '/' + meta.period.y : '-'} · รายงาน ${chk.results.length} รายการ · ใบกำกับที่อ่านได้ ${chk.results.filter(x => x.d).length + chk.extra.length} ใบ · ตรวจเมื่อ ${meta.when || ''} · ✔ ผ่าน  ⚠ ควรตรวจ  ✘ ไม่ผ่าน`], { 0: 'sub' });
    T(['✔ ผ่านทุกข้อ', cnt(OK), '', '⚠ ควรตรวจ', cnt(WARN), '', '✘ ไม่ผ่าน', cnt(BAD), '', 'ไม่พบใบกำกับ', chk.results.filter(x => !x.d).length, '', 'ใบที่ไม่อยู่ในรายงาน', chk.extra.length], { 0: 'okc', 1: 'b', 3: 'warnc', 4: 'b', 6: 'badc', 7: 'b' });
    T(['VAT ตามรายงาน', sum(x => x.r.vat), '', 'VAT ตามใบกำกับที่จับคู่ได้', sum(x => x.d && x.d.vat), '', 'ผลต่าง', r2(sum(x => x.r.vat) - sum(x => x.d && x.d.vat)), '', meta.cost || ''], { 1: 'num b', 4: 'num b', 7: 'num b' });
    T([]);
    const hdrIdx = rows.length;
    T(head, Object.fromEntries(head.map((_, i) => [i, 'hdr'])));
    const ordered = meta.order === 'report' ? chk.results : chk.results.slice().sort((a, b) => a.di - b.di || a.r.row - b.r.row);
    ordered.forEach(x => {
      const r = x.r, d = x.d;
      const loc = d ? `${d.file} : ${d.pages.join(',')}` : '';
      const cells = [r.no, r.inv, r.date ? fmtDate(r.date) : String(r.dateRaw ?? ''), r.name, r.tax, r.branchRaw, r.base, r.vat, r.total, loc,
        ...keys.map(k => x.st[k] ?? NA), x.overall, x.notes.join(' · '), d ? d.items : ''];
      const style = { 6: 'num', 7: 'num', 8: 'num' };
      keys.forEach((k, i) => { style[10 + i] = 'stat'; });
      style[10 + keys.length] = 'stat';
      style[1] = style[3] = 'row:' + x.overall;
      style[11 + keys.length] = 'wrap';
      T(cells, style);
    });
    const lastData = rows.length;
    T(['', '', '', 'รวมตามรายงาน', '', '', `=SUM(G${hdrIdx + 2}:G${lastData})`, `=SUM(H${hdrIdx + 2}:H${lastData})`, `=SUM(I${hdrIdx + 2}:I${lastData})`], { 3: 'b', 6: 'num tot', 7: 'num tot', 8: 'num tot' });
    if (chk.extra.length) {
      T([]);
      T([`ใบกำกับในไฟล์สแกนที่ไม่ตรงกับรายการใดในรายงาน (${chk.extra.length} ใบ) — อาจลืมบันทึก บันทึกผิดเดือน หรือเป็นเอกสารประกอบ`], { 0: 'b' });
      const h2 = ['', 'เลขที่บนใบ', 'วันที่', BUY ? 'ผู้ขาย' : 'ลูกค้า', 'เลขผู้เสียภาษี', 'สาขา', 'ฐานภาษี', 'VAT', 'รวม', 'ไฟล์ / หน้า', 'ประเภทเอกสาร', '', '', '', '', '', '', '', '', '', 'รายการ (AI สรุป)'];
      T(h2, Object.fromEntries(h2.map((v, i) => [i, v ? 'hdr' : ''])));
      chk.extra.forEach(d => {
        const p = BUY ? d.seller : d.buyer;
        T(['', d.inv, fmtDate(d.date), p.name, p.tax, p.branch, d.base, d.vat, d.total, `${d.file} : ${d.pages.join(',')}`, d.doc_type, '', '', '', '', '', '', '', '', '', d.items], { 6: 'num', 7: 'num', 8: 'num' });
      });
    }
    return { rows, headerRow: hdrIdx + 1, firstData: hdrIdx + 2, lastData, widths: { A: 6, B: 18, C: 11, D: 34, E: 15, F: 8, G: 14, H: 12, I: 14, J: 16, K: 8, L: 8, M: 11, N: 8, O: 8, P: 10, Q: 10, R: 10, S: 10, T: 8, U: 70, V: 40 } };
  }


  // ================================================================ ผลต่อท้ายรายงาน (ค่าเริ่มต้น)
  const INLINE_TAG = 'ผลตรวจ VAT ▸';
  /** คอลัมน์ผลที่ต่อท้ายแต่ละแถวของรายงาน: { head, byRow: Map(rowNumber → cells), status: Map(rowNumber → overall), extra: [cells], summary } */
  function inlineTable(kind, chk) {
    const BUY = kind === 'buy';
    const who = BUY ? 'ผู้ขาย' : 'ลูกค้า';
    const keys = BUY ? ['found', 'inv', 'party', 'amt', 'vat7', 'date', 'self', 'doc', 'forbid'] : ['found', 'inv', 'party', 'amt', 'vat7', 'date', 'self', 'buyerInfo', 'seq'];
    const stHead = BUY ? ['พบใบกำกับ', 'เลขที่ตรง', 'ผู้ขาย ชื่อ/เลข/สาขา', 'ยอดเงินตรง', 'VAT = 7%', 'วันที่ / 6 เดือน', 'ผู้ซื้อ (เรา) บนใบ', 'ประเภทใบกำกับ', 'ภาษีซื้อต้องห้าม']
      : ['พบใบกำกับ', 'เลขที่ตรง', 'ลูกค้า ชื่อ/เลข/สาขา', 'ยอดเงินตรง', 'VAT = 7%', 'วันที่ในงวด', 'ผู้ขาย (เรา) บนใบ', 'ข้อมูลผู้ซื้อครบ', 'เลขที่ต่อเนื่อง'];
    const head = [INLINE_TAG + ' ผลรวม', 'หมายเหตุ', 'ไฟล์ / หน้า', 'เลขที่บนใบ', 'วันที่บนใบ', who + 'บนใบ', 'เลข 13 หลักบนใบ', 'สาขาบนใบ', 'ฐานภาษีบนใบ', 'VAT บนใบ', 'รวมบนใบ', 'รายการ (AI สรุป)', ...stHead];
    const ai = d => { if (!d) return ['', '', '', '', '', '', '', '', '', '']; const p = BUY ? d.seller : d.buyer;
      return [`${d.file} : ${d.pages.join(',')}`, d.inv, fmtDate(d.date), p.name, p.tax, p.branch, d.base ?? '', d.vat ?? '', d.total ?? '', d.items]; };
    const byRow = new Map(), status = new Map();
    chk.results.forEach(x => { byRow.set(x.r.row, [x.overall, x.notes.join(' · '), ...ai(x.d), ...keys.map(k => x.st[k] ?? NA)]); status.set(x.r.row, x.overall); });
    const extra = chk.extra.map(d => ['ไม่อยู่ในรายงาน', d.doc_type, ...ai(d), ...keys.map(() => '')]);
    const c = s => chk.results.filter(x => x.overall === s).length;
    const vr = r2(chk.results.reduce((a, x) => a + x.r.vat, 0)), vd = r2(chk.results.reduce((a, x) => a + (x.d && x.d.vat || 0), 0));
    const summary = `สรุป: ✔ ผ่าน ${c(OK)} · ⚠ ควรตรวจ ${c(WARN)} · ✘ ไม่ผ่าน ${c(BAD)} · ไม่พบใบกำกับ ${chk.results.filter(x => !x.d).length} · VAT ตามรายงาน ${vr.toLocaleString('en-US', { minimumFractionDigits: 2 })} · VAT ตามใบที่จับคู่ได้ ${vd.toLocaleString('en-US', { minimumFractionDigits: 2 })} · ผลต่าง ${r2(vr - vd).toLocaleString('en-US', { minimumFractionDigits: 2 })}`;
    const widths = [11, 60, 16, 16, 11, 30, 15, 8, 13, 11, 13, 36, ...stHead.map(() => 9)];
    return { head, byRow, status, extra, summary, widths, numCols: [8, 9, 10], textCols: [2, 3, 4, 6, 7], statCols: [0, ...stHead.map((_, i) => 12 + i)] };
  }

  // ================================================================ cost
  /** ราคาโดยประมาณ (USD ต่อ 1 ล้าน token) — อ้างอิงราคาประกาศของผู้ให้บริการ ณ ธ.ค. 2026 */
  function costTHB(model, tin, tout, rate) {
    const m = String(model || '').toLowerCase();
    let pin = 0.30, pout = 2.50;                       // gemini flash-lite
    if (/claude.*haiku/.test(m)) { pin = 1; pout = 5; }
    else if (/claude/.test(m)) { pin = 3; pout = 15; }
    else if (/pro/.test(m)) { pin = 2; pout = 12; }
    else if (!/lite/.test(m)) { pin = 1.5; pout = 9; }  // gemini flash
    return ((tin * pin + tout * pout) / 1e6) * (rate || 35);
  }

  const PROMPT_VER = 2;
  const api = { INLINE_TAG, inlineTable, PROMPT_VER, invMatch, OK, WARN, BAD, NA, taxIdValid, normBranch, parseDate, fmtDate, normInv, nameSim, detectReport, readReport, pagePrompt, parsePage, groupPages, check, resultTable, costTHB };
  if (typeof module !== 'undefined' && module.exports) module.exports = api; else root.VatCore = api;
})(this);
