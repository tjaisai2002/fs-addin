/* core.js — ตรรกะล้วน (ไม่แตะ Excel) ใช้ได้ทั้งในเบราว์เซอร์และ Node
 * รูปแบบงบอ้างอิงงบการเงินแสงฟ้า 2568: งบฐานะ / กำไรขาดทุน / การเปลี่ยนแปลง / หมายเหตุ / ต้นทุน / ขายและบริหาร / ภาษี
 * ทุกตัวเลขเป็นสูตรที่ดึงจากชีต Mapping ตาม "รหัสบัญชี" หรือ "Group" (ไม่อ้างตำแหน่งแถวของ TB)
 */
(function (root) {
  'use strict';

  // ================================================================ Groups
  // sec: CA NCA CL NCL EQ | REV COGS SELL ADM FIN TAX
  // sign: +1 = แสดงยอดเดบิตเป็นบวก, -1 = แสดงยอดเครดิตเป็นบวก
  // kind: ชนิดพิเศษที่มีการคำนวณ/หมายเหตุเฉพาะ
  const GROUPS = [
    { name: 'เงินสดและรายการเทียบเท่าเงินสด', sec: 'CA', sign: 1, kind: 'cash' },
    { name: 'เงินลงทุนระยะสั้น', sec: 'CA', sign: 1 },
    { name: 'ลูกหนี้การค้าและลูกหนี้หมุนเวียนอื่น', sec: 'CA', sign: 1 },
    { name: 'เงินให้กู้ยืมระยะสั้นแก่บุคคลที่เกี่ยวข้องกัน', sec: 'CA', sign: 1 },
    { name: 'สินค้าคงเหลือ', sec: 'CA', sign: 1, kind: 'inv' },
    { name: 'สินทรัพย์หมุนเวียนอื่น', sec: 'CA', sign: 1 },
    { name: 'เงินให้กู้ยืมระยะยาวแก่บุคคลที่เกี่ยวข้องกัน', sec: 'NCA', sign: 1 },
    { name: 'ที่ดิน อาคาร และอุปกรณ์ - สุทธิ', sec: 'NCA', sign: 1, kind: 'ppe' },
    { name: 'สินทรัพย์ไม่มีตัวตน - สุทธิ', sec: 'NCA', sign: 1 },
    { name: 'สินทรัพย์ไม่หมุนเวียนอื่น', sec: 'NCA', sign: 1 },
    { name: 'เงินเบิกเกินบัญชีและเงินกู้ยืมระยะสั้นจากสถาบันการเงิน', sec: 'CL', sign: -1 },
    { name: 'เจ้าหนี้การค้าและเจ้าหนี้หมุนเวียนอื่น', sec: 'CL', sign: -1 },
    { name: 'เงินกู้ยืมระยะสั้นจากบุคคลที่เกี่ยวข้องกัน', sec: 'CL', sign: -1 },
    { name: 'ภาษีเงินได้นิติบุคคลค้างจ่าย', sec: 'CL', sign: -1, kind: 'cit' },
    { name: 'หนี้สินหมุนเวียนอื่น', sec: 'CL', sign: -1 },
    { name: 'หนี้สินตามสัญญาเช่าซื้อ', sec: 'NCL', sign: -1, kind: 'hp' },
    { name: 'เงินกู้ยืมระยะยาวจากสถาบันการเงิน', sec: 'NCL', sign: -1, kind: 'loan' },
    { name: 'เงินกู้ยืมระยะยาวจากบุคคลที่เกี่ยวข้องกัน', sec: 'NCL', sign: -1, kind: 'rel' },
    { name: 'เงินกู้ยืมระยะยาวจากบุคคลหรือกิจการอื่น', sec: 'NCL', sign: -1 },
    { name: 'ภาระผูกพันผลประโยชน์พนักงาน', sec: 'NCL', sign: -1 },
    { name: 'หนี้สินไม่หมุนเวียนอื่น', sec: 'NCL', sign: -1 },
    { name: 'ทุนที่ออกและเรียกชำระแล้ว', sec: 'EQ', sign: -1, kind: 'cap' },
    { name: 'ส่วนเกินมูลค่าหุ้น', sec: 'EQ', sign: -1, kind: 'prem' },
    { name: 'สำรองตามกฎหมาย', sec: 'EQ', sign: -1, kind: 'res' },
    { name: 'กำไร(ขาดทุน)สะสม', sec: 'EQ', sign: -1, kind: 're' },
    { name: 'รายได้จากการขาย', sec: 'REV', sign: -1, kind: 'sales' },
    { name: 'รายได้อื่น', sec: 'REV', sign: -1, kind: 'oi' },
    { name: 'ต้นทุนขาย', sec: 'COGS', sign: 1 },
    { name: 'ค่าใช้จ่ายในการขาย', sec: 'SELL', sign: 1 },
    { name: 'ค่าใช้จ่ายในการบริหาร', sec: 'ADM', sign: 1 },
    { name: 'ต้นทุนทางการเงิน', sec: 'FIN', sign: 1 },
    { name: 'ค่าใช้จ่ายภาษีเงินได้', sec: 'TAX', sign: 1 },
  ];
  const GROUP_BY_NAME = Object.fromEntries(GROUPS.map(g => [g.name, g]));
  const BY_KIND = Object.fromEntries(GROUPS.filter(g => g.kind).map(g => [g.kind, g]));
  const BS_SECS = ['CA', 'NCA', 'CL', 'NCL', 'EQ'];

  // ================================================================ sheet names
  const SH = {
    INP: 'ข้อมูลประกอบ', AJE: 'รายการปรับปรุง', MAP: 'Mapping',
    BS: 'งบฐานะการเงิน', PL: 'งบกำไรขาดทุน', SCE: 'งบการเปลี่ยนแปลง', NT: 'หมายเหตุ',
    COGS: 'ต้นทุน', SA: 'ขายและบริหาร', TAX: 'ภาษี', CK: 'ตรวจสอบ', CN: 'หมายเหตุเพิ่มเติม',
  };
  const OUTPUT_ORDER = [SH.BS, SH.PL, SH.SCE, SH.NT, SH.COGS, SH.SA, SH.TAX, SH.CK, SH.INP, SH.CN, SH.AJE, SH.MAP];
  // รูปแบบตัวเลข: ติดลบแสดงในวงเล็บเสมอ ศูนย์แสดง "-"
  const NUMFMT = '_(* #,##0.00_);_(* (#,##0.00);_(* "-"??_);_(@_)';
  const PCTFMT = '0.00_);(0.00);"-"_)';

  // ================================================================ helpers
  /** รหัสบัญชีตามงบทดลอง "ตามที่มี" (เช่น 111201 - BCA001 แยกเป็นคนละบัญชี) ตัดแค่ช่องว่างหัวท้าย */
  function mainCode(v) {
    if (v === null || v === undefined) return '';
    return String(v).replace(/\s+/g, ' ').trim();
  }
  /** รหัสหลัก (ส่วนหน้าเครื่องหมาย " - ") ใช้กับกฎจัด Group เท่านั้น */
  function baseCode(v) { const s = String(v ?? ''); const i = (s + ' -').indexOf(' -'); return s.slice(0, i).trim(); }
  function mainName(name) { const s = String(name || '').trim(); return s.split(' - ')[0].trim() || s; }
  function colLetter(n) { let s = ''; while (n > 0) { const m = (n - 1) % 26; s = String.fromCharCode(65 + m) + s; n = Math.floor((n - 1) / 26); } return s; }
  function colNum(s) { let n = 0; for (const ch of s) n = n * 26 + ch.charCodeAt(0) - 64; return n; }
  function q(sheet) { return "'" + String(sheet).replace(/'/g, "''") + "'"; }
  function num(v) { const n = typeof v === 'number' ? v : parseFloat(String(v ?? '').replace(/,/g, '')); return isFinite(n) ? n : 0; }
  const nz = v => Math.abs(v || 0) > 0.004;
  const dq = s => String(s).replace(/"/g, '""');

  // ================================================================ read TB
  /** cfg: code,name,curDr,curCr,prvDr,prvCr,movDr,movCr (1-based, 0 = ไม่มี), start */
  function readAccounts(rows, cfg) {
    const out = new Map();
    for (let i = cfg.start - 1; i < rows.length; i++) {
      const r = rows[i] || [];
      const raw = r[cfg.code - 1];
      const code = mainCode(raw);
      if (!code || !/^\d/.test(code)) continue;
      let a = out.get(code);
      if (!a) { a = { code, name: '', cur: 0, prv: 0, dr: 0, cr: 0 }; out.set(code, a); }
      const nm = String(r[cfg.name - 1] || '').trim();
      if (!a.name) a.name = nm;
      // ชื่อที่แสดงในหมายเหตุ: บัญชีย่อยของลูกหนี้/เจ้าหนี้รายตัว (รหัส "xxx - C0001") ใช้ชื่อบัญชีหลัก → รวมเป็นบรรทัดเดียว
      // ส่วนเงินสด/เงินฝาก ใช้ชื่อเต็มทุกบัญชี (แยกบัญชี และแยก OD ได้)
      if (!a.disp) a.disp = (code !== baseCode(code) && !/^111/.test(code)) ? mainName(nm) : nm;
      a.cur += num(r[cfg.curDr - 1]) - num(r[cfg.curCr - 1]);
      if (cfg.prvDr) a.prv += num(r[cfg.prvDr - 1]) - num(r[cfg.prvCr - 1]);
      if (cfg.movDr) { a.dr += num(r[cfg.movDr - 1]); a.cr += num(r[cfg.movCr - 1]); }
    }
    return [...out.values()];
  }

  /** รวมรหัสบัญชีที่มีเฉพาะในชีตรายการปรับปรุง (บัญชีใหม่/บัญชีแยกแสดง) */
  function mergeAje(accounts, ajeRows) {
    const have = new Map(accounts.map(a => [a.code, a]));
    (ajeRows || []).forEach(r => {
      const code = mainCode(r.code);
      if (!code) return;
      let a = have.get(code);
      if (!a) { a = { code, name: String(r.name || code), cur: 0, prv: 0, dr: 0, cr: 0, fromAje: true }; accounts.push(a); have.set(code, a); }
      a.cur += num(r.curDr) - num(r.curCr);
      a.prv += num(r.prvDr) - num(r.prvCr);
    });
    return accounts;
  }

  function detectLayout(rows) {
    const cfg = { code: 1, name: 2, curDr: 0, curCr: 0, prvDr: 0, prvCr: 0, movDr: 0, movCr: 0, start: 2 };
    rows.slice(0, 8).forEach(r => (r || []).forEach((v, j) => {
      const s = String(v || '');
      if (/เลขผังบัญชี|รหัสบัญชี|เลขที่บัญชี|^รหัส|account\s*(no|code)/i.test(s)) cfg.code = j + 1;
      else if (/ชื่อบัญชี|account\s*name/i.test(s)) cfg.name = j + 1;
      if (/คงเหลือ|ยอดยกไป|ยอดสะสม|ending|closing/i.test(s) && !cfg.curDr) { cfg.curDr = j + 1; cfg.curCr = j + 2; }
      if (/ยกมา|ต้นงวด|opening|beginning/i.test(s) && !cfg.prvDr) { cfg.prvDr = j + 1; cfg.prvCr = j + 2; }
      if (/เปลี่ยนแปลง|ระหว่างงวด|ประจำงวด|เคลื่อนไหว|movement|activity/i.test(s) && !cfg.movDr) { cfg.movDr = j + 1; cfg.movCr = j + 2; }
    }));
    if (!cfg.curDr) { cfg.curDr = 3; cfg.curCr = 4; }
    for (let i = 0; i < Math.min(rows.length, 30); i++) {
      if (/^\d/.test(mainCode((rows[i] || [])[cfg.code - 1]))) { cfg.start = i + 1; break; }
    }
    return cfg;
  }

  function detectMeta(rows) {
    let company = '', year = 0;
    rows.slice(0, 10).forEach(r => (r || []).forEach(v => {
      const s = String(v || '');
      if (!company && /(บริษัท|ห้างหุ้นส่วน|หจก\.)/.test(s)) company = s.replace(/^ชื่อกิจการ\s*:?\s*/, '').replace(/\s+/g, ' ').trim();
      const m = s.match(/(20\d\d)(\d\d)?\s*-\s*(20\d\d)(\d\d)?/);
      if (m) year = parseInt(m[3], 10);
      const d = s.match(/ถึง\s*\d{1,2}\/\d{1,2}\/(\d{4})/);
      if (d && !year) { const y = +d[1]; year = y > 2400 ? y - 543 : y; }
    }));
    return { company, yearBE: year ? year + 543 : 0 };
  }

  // ================================================================ rules
  /** จัด Group ตามผังบัญชีมาตรฐานไทย + คำในชื่อบัญชี. คืน '' ถ้าไม่แน่ใจ */
  function ruleGroup(code, name) {
    const n = String(name || ''), c = baseCode(code).replace(/\D/g, '');
    const has = re => re.test(n);
    // --- ตามชื่อ (ใช้ได้กับผังบัญชีหลายแบบ เช่น PEAK 6 หลัก / Express 5 หลัก-xx)
    if (/^1/.test(c)) {
      if (has(/ค่าเสื่อมราคาสะสม/)) return 'ที่ดิน อาคาร และอุปกรณ์ - สุทธิ';
      if (has(/^สินค้าคงเหลือ|^สินค้าสำเร็จรูป|^วัตถุดิบ|^งานระหว่างทำ|^สินค้าระหว่างทาง/)) return 'สินค้าคงเหลือ';
      if (has(/ค่าตัดจำหน่ายสะสม|ลิขสิทธิ์|โปรแกรม|ซอฟต์แวร์|software|เครื่องหมายการค้า/i)) return 'สินทรัพย์ไม่มีตัวตน - สุทธิ';
      if (/^11/.test(c) && has(/กู้ยืม/) && has(/กรรมการ|เกี่ยวข้อง/)) return 'เงินให้กู้ยืมระยะสั้นแก่บุคคลที่เกี่ยวข้องกัน';
      if (/^11/.test(c) && has(/ลูกหนี้|เช็ครับลงวันที่ล่วงหน้า|จ่ายล่วงหน้า|ค้างรับ|เงินมัดจำ|เงินทดรอง/) && !has(/ภาษีเงินได้นิติบุคคลจ่ายล่วงหน้า|ภาษีซื้อ/)) return 'ลูกหนี้การค้าและลูกหนี้หมุนเวียนอื่น';
    }
    if (/^2/.test(c) && !has(/เช่าซื้อ/) && has(/สถาบันการเงิน|ธนาคาร|ธ\.|bank|ทรัสต์|trust receipt|เบิกเกินบัญชี|ตั๋วสัญญาใช้เงิน/i) && has(/กู้|เบิกเกิน|ทรัสต์|trust|ตั๋ว/i)) {
      return has(/ระยะยาว/) || /^22/.test(c) ? 'เงินกู้ยืมระยะยาวจากสถาบันการเงิน' : 'เงินเบิกเกินบัญชีและเงินกู้ยืมระยะสั้นจากสถาบันการเงิน';
    }
    // เงินกู้ยืมระยะยาวที่ผู้ให้กู้ไม่ใช่สถาบันการเงิน: กรรมการ/บุคคลที่เกี่ยวข้อง หรือบุคคล/กิจการอื่น
    if (/^22/.test(c) && has(/กู้ยืม/) && !has(/เช่าซื้อ/)) {
      if (has(/กรรมการ|เกี่ยวข้อง|ผู้ถือหุ้น/)) return 'เงินกู้ยืมระยะยาวจากบุคคลที่เกี่ยวข้องกัน';
      if (has(/บริษัท|บจก|หจก|ห้างหุ้นส่วน|คุณ|นาย|นาง/)) return 'เงินกู้ยืมระยะยาวจากบุคคลหรือกิจการอื่น';
    }
    // --- ตามชื่อก่อน (ข้ามหมวด)
    if (/^[5-9]/.test(c)) {
      if (/^58/.test(c) || (has(/ดอกเบี้ย|interest expense|ต้นทุนทางการเงิน/i) && !has(/ดอกเบี้ยรับ|รอตัด/))) return 'ต้นทุนทางการเงิน';
      if (has(/ภาษีเงินได้นิติบุคคล|income tax/i)) return 'ค่าใช้จ่ายภาษีเงินได้';
    }
    if (/^[12]/.test(c) && has(/เช่าซื้อ/)) return 'หนี้สินตามสัญญาเช่าซื้อ';
    // ภาษีมูลค่าเพิ่มที่ยังไม่ถึงกำหนด แยกจากลูกหนี้/เจ้าหนี้ (ตามแบบงบที่ผู้ทำบัญชีใช้)
    if (/^1/.test(c) && has(/ภาษีซื้อ/)) return 'สินทรัพย์หมุนเวียนอื่น';
    if (/^2/.test(c) && has(/ภาษีขาย/)) return 'หนี้สินหมุนเวียนอื่น';
    // --- สินทรัพย์
    if (c.startsWith('111')) return 'เงินสดและรายการเทียบเท่าเงินสด';
    if (c.startsWith('112')) return 'เงินลงทุนระยะสั้น';
    if (c.startsWith('115') && c.length === 5) return 'สินค้าคงเหลือ';   // ผัง 5 หลัก: 115xx สินค้าคงเหลือ
    if (c.startsWith('113') || c.startsWith('115')) return 'ลูกหนี้การค้าและลูกหนี้หมุนเวียนอื่น';
    if (c.startsWith('114')) return 'สินค้าคงเหลือ';
    if (c.startsWith('116') && has(/เกี่ยวข้อง|กรรมการ/)) return 'เงินให้กู้ยืมระยะสั้นแก่บุคคลที่เกี่ยวข้องกัน';
    if (/^11[6-9]/.test(c)) return 'สินทรัพย์หมุนเวียนอื่น';
    if (c.startsWith('122') && has(/เกี่ยวข้อง|กรรมการ/)) return 'เงินให้กู้ยืมระยะยาวแก่บุคคลที่เกี่ยวข้องกัน';
    if (/^12[34]/.test(c)) return 'ที่ดิน อาคาร และอุปกรณ์ - สุทธิ';
    if (c.startsWith('125') && has(/ไม่มีตัวตน|โปรแกรม|ซอฟต์แวร์|software|ลิขสิทธิ์/i)) return 'สินทรัพย์ไม่มีตัวตน - สุทธิ';
    if (/^1/.test(c)) return 'สินทรัพย์ไม่หมุนเวียนอื่น';
    // --- หนี้สินหมุนเวียน
    if (c.startsWith('211')) return has(/ค้างจ่าย/) ? 'เจ้าหนี้การค้าและเจ้าหนี้หมุนเวียนอื่น' : 'เงินเบิกเกินบัญชีและเงินกู้ยืมระยะสั้นจากสถาบันการเงิน';
    if (c.startsWith('213') || (c.startsWith('21') && has(/กู้ยืม.*(กรรมการ|เกี่ยวข้อง)/))) return 'เงินกู้ยืมระยะสั้นจากบุคคลที่เกี่ยวข้องกัน';
    if (/^21/.test(c) && has(/ภาษีเงินได้นิติบุคคล/)) return 'ภาษีเงินได้นิติบุคคลค้างจ่าย';
    if (/^21/.test(c)) return 'เจ้าหนี้การค้าและเจ้าหนี้หมุนเวียนอื่น';
    // --- หนี้สินไม่หมุนเวียน
    if (/^2/.test(c)) {
      if (has(/กรรมการ|เกี่ยวข้อง/)) return 'เงินกู้ยืมระยะยาวจากบุคคลที่เกี่ยวข้องกัน';
      if (has(/ผลประโยชน์พนักงาน/)) return 'ภาระผูกพันผลประโยชน์พนักงาน';
      if (/^22/.test(c)) return 'เงินกู้ยืมระยะยาวจากสถาบันการเงิน';
      return 'หนี้สินไม่หมุนเวียนอื่น';
    }
    // --- ส่วนของผู้ถือหุ้น
    if (/^31/.test(c)) return has(/ส่วนเกิน/) ? 'ส่วนเกินมูลค่าหุ้น' : 'ทุนที่ออกและเรียกชำระแล้ว';
    if (/^3/.test(c)) {
      if (has(/ส่วนเกินมูลค่าหุ้น/)) return 'ส่วนเกินมูลค่าหุ้น';
      if (has(/สำรอง/)) return 'สำรองตามกฎหมาย';
      if (has(/กำไร|ขาดทุน|สะสม/)) return 'กำไร(ขาดทุน)สะสม';
      return '';
    }
    // --- รายได้ / ค่าใช้จ่าย
    if (/^41/.test(c)) return 'รายได้จากการขาย';
    if (/^4/.test(c)) return 'รายได้อื่น';
    if (c.length === 5 && /^52/.test(c)) return 'ค่าใช้จ่ายในการขาย';
    if (/^51/.test(c)) return has(/fee|commission|นายหน้า|โฆษณา|ส่งเสริมการขาย/i) ? 'ค่าใช้จ่ายในการขาย' : 'ต้นทุนขาย';
    if (/^52/.test(c)) return 'ค่าใช้จ่ายในการขาย';
    if (/^5[3-9]/.test(c) || /^6/.test(c)) return 'ค่าใช้จ่ายในการบริหาร';
    return '';
  }

  // ================================================================ AI
  function aiPrompt(items) {
    return [
      'คุณคือนักบัญชีไทย จัดกลุ่มบัญชีจากงบทดลองเข้าบรรทัดในงบการเงินตาม TFRS for NPAEs',
      'เลือก group ได้เฉพาะจากรายการนี้เท่านั้น (สะกดให้ตรงทุกตัวอักษร):',
      GROUPS.map(g => '- ' + g.name).join('\n'),
      '', 'side คือด้านของยอดคงเหลือ (Dr/Cr) ใช้ช่วยตัดสินใจ',
      'ตอบเป็น JSON array เท่านั้น รูปแบบ [{"code":"...","group":"..."}] ไม่มีข้อความอื่น', '',
      JSON.stringify(items),
    ].join('\n');
  }
  function parseAi(text, codes) {
    const m = String(text).match(/\[[\s\S]*\]/);
    if (!m) throw new Error('AI ไม่ได้ตอบเป็น JSON');
    const ok = {};
    JSON.parse(m[0]).forEach(x => { if (x && codes.has(String(x.code)) && GROUP_BY_NAME[x.group]) ok[String(x.code)] = x.group; });
    return ok;
  }

  // ================================================================ Mapping + AJE
  // Mapping: A รหัส | B ชื่อบัญชี | C Group | D ที่มา | E ปีนี้ | F ปีก่อน | G เคลื่อนไหวเดบิต | H เคลื่อนไหวเครดิต | (K:L รายการ Group)
  const M = q(SH.MAP), A_ = q(SH.AJE);
  function mappingTable(tb, accounts) {
    const S = q(tb.sheet);
    const rng = col => `${S}!$${colLetter(col)}$${tb.start}:$${colLetter(col)}$${tb.end}`;
    const codeRng = rng(tb.codeCol);
    const cond = r => `--(TRIM(${codeRng}&"")=$A${r})`;
    const tbBal = (r, dr, cr) => dr ? `SUMPRODUCT(${cond(r)},${rng(dr)})-SUMPRODUCT(${cond(r)},${rng(cr)})` : '0';
    const aje = (r, d, c) => `SUMIFS(${A_}!$${d}:$${d},${A_}!$B:$B,$A${r})-SUMIFS(${A_}!$${c}:$${c},${A_}!$B:$B,$A${r})`;
    const rows = [['รหัสบัญชี', 'ชื่อบัญชี (แก้ชื่อที่จะแสดงในหมายเหตุได้)', 'Group (บรรทัดในงบ)', 'ที่มา',
      'ปีนี้ (Dr+/Cr−) รวมปรับปรุง', 'ปีก่อน (Dr+/Cr−) รวมปรับปรุง', 'เคลื่อนไหว เดบิต', 'เคลื่อนไหว เครดิต']];
    accounts.forEach((a, i) => {
      const r = i + 2;
      rows.push([
        a.code, a.disp || a.name, a.group || '', a.src || '',
        `=${tbBal(r, tb.curDr, tb.curCr)}+${aje(r, 'D', 'E')}`,
        `=${tbBal(r, tb.prvDr, tb.prvCr)}+${aje(r, 'F', 'G')}`,
        tb.movDr ? `=SUMPRODUCT(${cond(r)},${rng(tb.movDr)})` : '=0',
        tb.movCr ? `=SUMPRODUCT(${cond(r)},${rng(tb.movCr)})` : '=0',
      ]);
    });
    return rows;
  }
  const AJE_FIRST = 5, AJE_LAST = 300;
  function ajeTemplate() {
    const rows = [
      ['รายการปรับปรุงและจัดประเภทใหม่ (AJE / Reclass) — ผลต่อยอดใน Mapping และงบทั้งหมด', '', '', '', '', '', '', ''],
      ['รวม', '', '', `=SUM(D${AJE_FIRST}:D${AJE_LAST})`, `=SUM(E${AJE_FIRST}:E${AJE_LAST})`, `=SUM(F${AJE_FIRST}:F${AJE_LAST})`, `=SUM(G${AJE_FIRST}:G${AJE_LAST})`, `=IF(AND(ROUND(D2-E2,2)=0,ROUND(F2-G2,2)=0),"✔ เดบิต = เครดิต","✘ เดบิตไม่เท่าเครดิต")`],
      ['', '', '', 'ปีนี้', '', 'ปีก่อน', '', ''],
      ['เลขที่', 'รหัสบัญชี', 'ชื่อบัญชี (ใส่เมื่อเป็นบัญชีใหม่ เช่น 111201-SCB)', 'เดบิต', 'เครดิต', 'เดบิต', 'เครดิต', 'คำอธิบาย'],
    ];
    return { rows, first: AJE_FIRST, last: AJE_LAST };
  }

  // ================================================================ value refs
  const CASH_G = 'เงินสดและรายการเทียบเท่าเงินสด', OD_G = 'เงินเบิกเกินบัญชีและเงินกู้ยืมระยะสั้นจากสถาบันการเงิน';
  const gSumRaw = (g, col, sign) => `${sign < 0 ? '-' : ''}SUMIFS(${M}!$${col}:$${col},${M}!$C:$C,"${dq(g)}")`;
  // เงินฝากที่ติดลบ (เครดิต) ไม่หักกลบกับบัญชีที่เป็นบวก → ย้ายไปแสดงเป็นเงินเบิกเกินบัญชี
  // เฉพาะบัญชีเงินฝากธนาคาร (ไม่รวมเงินสดในมือ) ที่ติดลบ → เงินเบิกเกินบัญชี · รายชื่อกำหนดตอนสร้างงบ
  let OD_CODES = [];
  // บัญชีฝั่งสินทรัพย์ที่ยอดติดลบ → แสดงเป็นหนี้สิน (ไม่หักกลบกับบัญชีที่เป็นบวก)
  const RECLASS = [
    { from: 'เงินสดและรายการเทียบเท่าเงินสด', to: 'เงินเบิกเกินบัญชีและเงินกู้ยืมระยะสั้นจากสถาบันการเงิน', label: 'เงินเบิกเกินบัญชี - ', only: a => isBankAcct(a) },
    { from: 'เงินให้กู้ยืมระยะยาวแก่บุคคลที่เกี่ยวข้องกัน', to: 'เงินกู้ยืมระยะยาวจากบุคคลที่เกี่ยวข้องกัน', label: '' },
    { from: 'เงินให้กู้ยืมระยะสั้นแก่บุคคลที่เกี่ยวข้องกัน', to: 'เงินกู้ยืมระยะสั้นจากบุคคลที่เกี่ยวข้องกัน', label: '' },
  ];
  let RC = {};   // from/to group → codes ที่ย้าย (กำหนดตอนสร้างงบ)
  const isBankAcct = a => /ธนาคาร|เงินฝาก|กระแสรายวัน|ออมทรัพย์|bank|\bธ\./i.test(a.name) && !/เงินสด(ย่อย)?$|^เงินสด\b|ประจำ/.test(a.name);
  const negOf = (codes, col) => codes.map(c => `MIN(0,${cSum(c, col, 1)})`).join('+');
  const gSum = (g, col, sign) => {
    if (!['E', 'F'].includes(col)) return gSumRaw(g, col, sign);
    const out = RC['from:' + g], inn = RC['to:' + g];
    if (out && out.length) return `${sign < 0 ? '-' : ''}(${gSumRaw(g, col, 1)}-(${negOf(out, col)}))`;
    if (inn && inn.length) return `${sign < 0 ? '-' : ''}(${gSumRaw(g, col, 1)}+${negOf(inn, col)})`;
    return gSumRaw(g, col, sign);
  };
  const cSum = (code, col, sign) => `${sign < 0 ? '-' : ''}SUMIFS(${M}!$${col}:$${col},${M}!$A:$A,"${dq(code)}")`;
  const cName = code => `=IFERROR(INDEX(${M}!$B:$B,MATCH("${dq(code)}",${M}!$A:$A,0)),"${dq(code)}")`;
  const NT_ = q(SH.NT);
  // เลขหมายเหตุ/นโยบายดึงจากคอลัมน์ช่วยในชีตหมายเหตุ (M = เลขข้อ, N = รหัสหมายเหตุ, B = เลขนโยบาย 3.x)
  const noteNoF = key => `IFERROR(INDEX(${NT_}!$M:$M,MATCH("${dq(key)}",${NT_}!$N:$N,0)),"")`;
  const polNoF = key => `IFERROR(INDEX(${NT_}!$B:$B,MATCH("${dq(key)}",${NT_}!$N:$N,0)),"")`;
  const DOTS = '............................................';

  // ================================================================ Inputs sheet
  /**
   * ชีตข้อมูลประกอบ — เก็บค่าที่ผู้ใช้เคยกรอก (old: Map key -> {c, d})
   * ctx.noteList: [{key, title}] หมายเหตุที่เลือกแสดง/ซ่อนได้, ctx.polList: [{key,title}]
   */
  function buildInputs(ctx, old) {
    const { meta, used, ppeCost, noteList, polList } = ctx;
    old = old || new Map();
    const rows = [['key', 'รายการ', 'ค่า (กรอก/แก้ในช่องสีเหลือง)', 'หมายเหตุ / คำอธิบาย']];
    const pos = {};
    const yr = meta.yearBE || 2568;
    const head = t => rows.push(['', t, '', '']);
    const val = key => { const o = old.get(key); return o && o.c !== undefined && o.c !== null && o.c !== '' ? o.c : undefined; };
    // ช่องข้อความที่ Excel ชอบแปลงเป็นตัวเลข/วันที่เอง → ซ่อมค่าที่เพี้ยนไปแล้วในไฟล์เดิม
    const TH_M = ['มกราคม', 'กุมภาพันธ์', 'มีนาคม', 'เมษายน', 'พฤษภาคม', 'มิถุนายน', 'กรกฎาคม', 'สิงหาคม', 'กันยายน', 'ตุลาคม', 'พฤศจิกายน', 'ธันวาคม'];
    const thaiDate = (d, m, y) => `${d} ${TH_M[m - 1]} ${y < 2400 ? y + 543 : y}`;
    const fixText = (key, v) => {
      // วันที่แบบ 06/03/2545 → 6 มีนาคม 2545 (แบบที่ใช้ในงบ)
      if (typeof v === 'string' && ['regdate', 'repdate', 'agmdate'].includes(key)) { const m = v.trim().match(/^(\d{1,2})[\/.-](\d{1,2})[\/.-](\d{4})$/); if (m && +m[2] >= 1 && +m[2] <= 12) return thaiDate(+m[1], +m[2], +m[3]); }
      if (v === undefined || typeof v !== 'number') return v;
      if (key === 'regno') return String(Math.round(v)).padStart(13, '0');
      if (['regdate', 'repdate', 'agmdate'].includes(key) && v > 20000) { const d = new Date(Math.round((v - 25569) * 86400000)); return thaiDate(d.getUTCDate(), d.getUTCMonth() + 1, d.getUTCFullYear()); }
      if (key === 'meetno' && v > 20000) { const d = new Date(Math.round((v - 25569) * 86400000)); return `${d.getUTCMonth() + 1}/${d.getUTCFullYear()}`; }
      return v;
    };
    const add = (key, label, def, note, forceD) => {
      const o = old.get(key); const v = fixText(key, val(key));
      rows.push([key, label, v !== undefined ? v : def, forceD !== undefined ? forceD : (o && o.d ? o.d : (note || ''))]);
      pos[key] = rows.length;
    };
    const capG = BY_KIND.cap.name, salesG = BY_KIND.sales.name, invG = BY_KIND.inv.name;
    head('ข้อมูลกิจการ (หัวงบ หมายเหตุข้อ 1 และช่องลงชื่อ) — กรอกเองหรือให้ Add-in อ่านจากหนังสือรับรอง');
    add('company', 'ชื่อกิจการ', meta.company || '');
    add('regno', 'ทะเบียนนิติบุคคลเลขที่', '');
    add('regdate', 'วันที่จดทะเบียน', '', 'เช่น 21 กุมภาพันธ์ 2535');
    add('addr1', 'ที่อยู่ (บรรทัด 1)', '');
    add('addr2', 'ที่อยู่ (บรรทัด 2)', '');
    add('business', 'ประกอบกิจการ', '', 'เช่น ขายส่งเครื่องจักรและอุปกรณ์เพื่อใช้ในงานอุตสาหกรรม');
    add('biztype', 'ประเภทธุรกิจ', ctx.biz, 'ขายสินค้า / ให้บริการ / ขายสินค้าและให้บริการ / รับเหมาก่อสร้าง — เปลี่ยนแล้วกดสร้างงบใหม่ (ชื่อรายได้/ต้นทุน และนโยบายบัญชีเปลี่ยนตาม)');
    if (ctx.biz) rows[pos.biztype - 1][2] = ctx.biz;
    head('ผู้ลงนามในงบการเงิน (1 หรือ 2 คน) — เปลี่ยนจำนวนคนแล้วกดสร้างงบใหม่');
    add('director', 'กรรมการคนที่ 1', '', 'ไม่ต้องใส่วงเล็บ');
    add('director2', 'กรรมการคนที่ 2 (ว่างไว้ = ลงนามคนเดียว)', '');
    add('dirtitle', 'ตำแหน่งผู้ลงนาม', 'กรรมการ');
    head('งวดบัญชีและวันที่ในรายงาน');
    add('year', 'ปีบัญชี (พ.ศ.)', yr);
    if (meta.yearForce && meta.yearBE) rows[pos.year - 1][2] = meta.yearBE;
    add('pend', 'วันสิ้นงวด', '31 ธันวาคม');
    add('pbegin', 'วันเริ่มงวด', '1 มกราคม');
    add('repdate', 'วันที่ในรายงาน (วันที่กรรมการอนุมัติให้ออกงบ)', '', 'เช่น 30 เมษายน 2569 — ว่างไว้ = แสดงเป็นจุดไข่ปลา');
    add('meetno', 'การประชุมสามัญผู้ถือหุ้นครั้งที่', `1/${yr + 1}`);
    add('relbl', 'รายการที่ปรับกำไรสะสมโดยตรง (ชื่อบรรทัดในงบการเปลี่ยนแปลงฯ)', ctx.relbl || 'ปรับปรุงข้อผิดพลาดปีก่อน', 'เช่น ปรับปรุงข้อผิดพลาดปีก่อน / เงินปันผลจ่าย / จัดสรรสำรองตามกฎหมาย');
    add('agmdate', 'วันที่ประชุมสามัญผู้ถือหุ้น', '', 'ว่างไว้ = แสดงเป็นจุดไข่ปลา');
    head('ทุนเรือนหุ้น');
    add('par', 'มูลค่าหุ้นละ (บาท)', 100);
    add('paidsh', 'จำนวนหุ้นที่ออกและชำระแล้ว', `=ROUND(${gSum(capG, 'E', -1)}/C${rows.length},0)`);
    add('regsh', 'จำนวนหุ้นจดทะเบียน', `=C${rows.length}`);
    add('sme', 'เข้าเงื่อนไข SME ทางภาษี (ใช่/ไม่ใช่)', `=IF(AND(${gSum(capG, 'E', -1)}<=5000000,${gSum(salesG, 'E', -1)}<=30000000),"ใช่","ไม่ใช่")`, 'ทุนชำระแล้วไม่เกิน 5 ล้าน และรายได้ไม่เกิน 30 ล้าน');
    if (used.has(invG) && ctx.construct) {
      head('สินค้าคงเหลือ (รับเหมาก่อสร้าง: วัสดุ + งานระหว่างทำ)');
      const sumE = list => list.length ? '=' + list.map(a => cSum(a.code, 'E', 1)).join('+') : 0;
      add('matend', 'วัสดุคงเหลือปลายปี (ตามตรวจนับ)', sumE(ctx.matInv), 'ค่าเริ่มต้น = ยอดตาม TB');
      add('wipend', 'งานระหว่างทำปลายปี (ต้นทุนงานที่ยังไม่รับรู้รายได้)', sumE(ctx.wipInv), 'ค่าเริ่มต้น = ยอดตาม TB (รวมรายการปรับปรุงเข้างานระหว่างทำ)');
      old.delete('invend');
      rows.push(['invend', 'สินค้าคงเหลือปลายปี (วัสดุ + งานระหว่างทำ)', `=C${rows.length}+C${rows.length - 1}`, 'คำนวณให้อัตโนมัติ']); pos.invend = rows.length;
    } else if (used.has(invG)) {
      head('สินค้าคงเหลือ');
      add('invend', 'สินค้าคงเหลือปลายปี (ตามตรวจนับ)', `=${gSum(invG, 'E', 1)}`, 'ค่าเริ่มต้น = ยอดตาม TB แก้เป็นยอดตรวจนับได้ ผลต่างจะไปที่ต้นทุนขาย');
    }
    if (used.has(BY_KIND.loan.name) || used.has(BY_KIND.hp.name)) {
      head('ส่วนที่ถึงกำหนดชำระภายในหนึ่งปี (จากตารางผ่อนชำระ)');
      if (used.has(BY_KIND.loan.name)) { add('loancur', `เงินกู้ยืมระยะยาวจากสถาบันการเงิน ${yr}`, 0); add('loanprv', `เงินกู้ยืมระยะยาวจากสถาบันการเงิน ${yr - 1}`, 0); }
      if (used.has(BY_KIND.hp.name)) { add('hpcur', `หนี้สินตามสัญญาเช่าซื้อ (สุทธิดอกเบี้ย) ${yr}`, 0); add('hpprv', `หนี้สินตามสัญญาเช่าซื้อ (สุทธิดอกเบี้ย) ${yr - 1}`, 0); }
    }
    head(`งบกำไรขาดทุนปี ${yr - 1} (กรอกจากงบการเงินปีก่อนที่ยื่นแล้ว)`);
    add('py_sales', 'รายได้จากการขาย', 0);
    add('py_oi', 'รายได้อื่น', 0);
    add('py_cogs', 'ต้นทุนขาย', 0);
    add('py_sell', 'ค่าใช้จ่ายในการขาย', 0);
    add('py_adm', 'ค่าใช้จ่ายในการบริหาร', 0);
    add('py_fin', 'ต้นทุนทางการเงิน', 0);
    add('py_tax', 'ค่าใช้จ่ายภาษีเงินได้', 0);
    head('ยอดปีก่อนตามงบการเงินที่ตรวจแล้ว (ใช้ตรวจยอดยกมา — นำเข้าจากไฟล์งบปีก่อนได้)');
    add('py_ta', 'รวมสินทรัพย์ ปีก่อน', '', 'ว่างไว้ = ไม่ตรวจ');
    add('py_tl', 'รวมหนี้สิน ปีก่อน', '', '');
    add('py_re', 'กำไร (ขาดทุน) สะสมยังไม่ได้จัดสรร ปีก่อน', '', '');
    if (ppeCost.length) {
      head('อายุการให้ประโยชน์ (ปี) — แสดงในนโยบายการบัญชีเรื่องที่ดิน อาคาร และอุปกรณ์');
      ppeCost.forEach(a => { if (!/^ที่ดิน|งานระหว่าง/.test(a.name)) add('dep_' + a.code, a.name, '', 'ว่างไว้ = ไม่แสดงในตาราง'); });
    }
    head('หมายเหตุประกอบงบการเงิน — เลือก ใช่/ไม่ใช่ แล้วกดสร้างงบใหม่ (เลขข้อและเลขในหน้างบจะรันใหม่เอง)');
    noteList.forEach(n => add('show_' + n.key, n.title, 'ใช่', '', ''));
    if (polList.length) {
      head('นโยบายการบัญชี (ข้อย่อยของหมายเหตุนโยบายการบัญชี)');
      polList.forEach(n => add('show_' + n.key, n.title, n.def || 'ใช่', '', ''));
    }
    head('การคำนวณภาษีเงินได้ — รายการปรับปรุงเพิ่มเติม (คอลัมน์ D = คำอธิบาย)');
    for (let i = 1; i <= 4; i++) add('taxadd' + i, `บวก รายการอื่น ${i}`, 0, '');
    for (let i = 1; i <= 2; i++) add('taxless' + i, `หัก รายการอื่น ${i}`, 0, '');
    add('taxloss', 'หัก ขาดทุนสุทธิยกมาไม่เกิน 5 ปี', 0);
    const ref = key => { if (!pos[key]) throw new Error('ไม่มี input ' + key); return `${q(SH.INP)}!$C$${pos[key]}`; };
    const refD = key => `${q(SH.INP)}!$D$${pos[key]}`;
    return { rows, ref, refD, has: k => !!pos[k], pos };
  }

  /** ชีตหมายเหตุเพิ่มเติม (ผู้ใช้เขียนเอง): A = หัวข้อ (ขึ้นข้อใหม่), B = ข้อความ 1 แถวต่อ 1 บรรทัด */
  const CN_FIRST = 5;
  const thai2arabic = s => String(s ?? '').replace(/[๐-๙]/g, d => String('๐๑๒๓๔๕๖๗๘๙'.indexOf(d))).replace(/^ข้อ\s*/, '').trim();
  function customNotesTemplate() {
    return [
      ['หมายเหตุเพิ่มเติม — พิมพ์หัวข้อในคอลัมน์ A เพื่อขึ้นหมายเหตุข้อใหม่ แล้วพิมพ์ข้อความในคอลัมน์ B ทีละบรรทัด', '', ''],
      ['คอลัมน์ C = แทรกหลังหมายเหตุข้อไหน (เลือกชื่อจากรายการ หรือพิมพ์เลขข้อ) · เว้นว่าง = ก่อน "เหตุการณ์ภายหลังรอบระยะเวลารายงาน" · เลขข้อรันใหม่เอง (กดสร้างงบใหม่หลังแก้)', '', ''],
      ['', '', ''],
      ['หัวข้อหมายเหตุ', 'ข้อความ (1 แถว = 1 บรรทัด)', 'แทรกหลังหมายเหตุ'],
    ];
  }
  function parseCustomNotes(rows) {
    const out = []; let cur = null;
    (rows || []).slice(CN_FIRST - 1).forEach(r => {
      const t = String((r || [])[0] ?? '').trim(), l = String((r || [])[1] ?? '');
      if (t) { cur = { title: t, lines: [], after: String((r || [])[2] ?? '').trim() }; out.push(cur); if (l.trim()) cur.lines.push(l); }
      else if (cur && l.trim()) cur.lines.push(l);
    });
    return out;
  }

  // ================================================================ page layout engine
  const STMT_FONT = { name: 'AngsanaUPC', size: 16, rowHeight: 24.75 };
  const MARGINS = { left: 0.75, right: 0.59, top: 0.59, bottom: 0.59, header: 0.51, footer: 0.51 }; // นิ้ว ตามแทมเพลต
  const colPx = w => Math.floor(w * 7 + 5);
  /**
   * cell value: string | number | function(R) -> string  (R(id) = เลขแถว, R.sum(col, ids) = สูตร SUM แบบช่วงต่อเนื่อง)
   * row: { id?, c: {A: v}, s: {A: 'b u c num bt bb bd'}, merge?: [c1,c2] }
   * block: { rows, title?, caption?, newPage?, keep?, gap?, contRows? }
   */
  function layout(spec) {
    const P = spec.pageRows || 34;
    const out = new Map(); const merges = []; const breaks = [];
    let page = -1, cursor = 0, pageTitle = '', pageCaption = '';
    const put = (absRow, row) => { const old = out.get(absRow); if (old) { Object.assign(old.c, row.c || {}); Object.assign(old.s, row.s || {}); } else out.set(absRow, { c: Object.assign({}, row.c || {}), s: Object.assign({}, row.s || {}), id: row.id }); };
    const startPage = (title, caption, cont) => {
      page++; const base = page * P;
      if (page > 0) breaks.push(base);
      pageTitle = title; pageCaption = caption || '';
      spec.header(base, { title: cont ? title + (spec.contSuffix ?? ' (ต่อ)') : title, caption: pageCaption, page, put, merges, cont });
      spec.footer && spec.footer(base, { page, put, merges });
      cursor = base + spec.contentStart;
    };
    const lastContent = () => page * P + spec.contentEnd;
    const ids = {};
    let lastKey = null;
    const putCont = b => (b.contRows || []).forEach(cr => { put(cursor, Object.assign({}, cr, { id: undefined })); if (cr.merge) merges.push(`${cr.merge[0]}${cursor}:${cr.merge[1]}${cursor}`); cursor++; });
    (spec.blocks || []).forEach(b => {
      const title = b.title || pageTitle || spec.title;
      if (page < 0 || b.newPage || (b.title && b.title !== pageTitle)) startPage(title, b.caption, false);
      else if (b.caption && b.caption !== pageCaption) startPage(title, b.caption, false);
      const rows = b.rows.filter(Boolean);
      const capacity = spec.contentEnd - spec.contentStart + 1;
      const contN = (b.contRows || []).length;
      const need = rows.length + (b.gap ? 1 : 0);
      let onNewPage = false;
      if (cursor + need - 1 > lastContent() && b.keep !== false && rows.length + contN <= capacity) {
        startPage(pageTitle, pageCaption, true);
        // หมายเหตุข้อเดิมต่อขึ้นหน้าใหม่ → ใส่หัวข้อ "(ต่อ)" ก่อนเสมอ
        if (b.noteKey && b.noteKey === lastKey) putCont(b);
        onNewPage = true;
      }
      if (b.gap && !onNewPage && cursor > page * P + spec.contentStart) cursor++;
      // ไม่ปล่อยหัวข้อ/หัวตารางค้างท้ายหน้า: ต้องมีรายการตามมาอย่างน้อย 2 บรรทัด ไม่งั้นขึ้นหน้าใหม่ทั้งก้อน
      const headN = (b.tableHead ? b.tableHead.length + 1 : 1) + 2;
      if (!onNewPage && rows.length > headN - 2 && cursor + headN - 1 > lastContent()) {
        startPage(pageTitle, pageCaption, true);
        if (b.noteKey && b.noteKey === lastKey) putCont(b);
      }
      rows.forEach(r => {
        if (cursor > lastContent()) { startPage(pageTitle, pageCaption, true); putCont(b); }
        put(cursor, r);
        if (r.id) ids[r.id] = cursor;
        if (r.merge) merges.push(`${r.merge[0]}${cursor}:${r.merge[1]}${cursor}`);
        cursor++;
      });
      lastKey = b.noteKey || null;
    });
    const R = id => { if (!(id in ids)) throw new Error(`${spec.name}: ไม่พบแถว ${id}`); return ids[id] + 1; };
    R.has = id => id in ids;
    R.sum = (col, list) => {
      const rs = list.filter(x => x in ids).map(R).sort((a, b) => a - b);
      if (!rs.length) return '0';
      const parts = []; let s = rs[0], p = rs[0];
      for (let i = 1; i <= rs.length; i++) {
        if (i < rs.length && rs[i] === p + 1) { p = rs[i]; continue; }
        parts.push(s === p ? `${col}${s}` : `${col}${s}:${col}${p}`);
        if (i < rs.length) { s = p = rs[i]; }
      }
      return `SUM(${parts.join(',')})`;
    };
    const cells = [];
    [...out.keys()].sort((a, b) => a - b).forEach(k => {
      const row = out.get(k);
      new Set([...Object.keys(row.c), ...Object.keys(row.s)]).forEach(col => {
        let v = row.c[col];
        if (typeof v === 'function') v = v(R);
        cells.push([k + 1, col, v === undefined ? null : v, row.s[col] || '']);
      });
    });
    const lastRow = (page + 1) * P;
    const small = spec.smallRows || [3, 4];
    // ย่อให้ 1 หน้าในไฟล์ = 1 แผ่น A4 พอดี (กว้างและสูง)
    // ความกว้างคอลัมน์เป็น "พอยต์" ชุดเดียวกับที่ Add-in ตั้งให้จริง → คำนวณขนาดย่อได้ตรง
    const widthsPt = {};
    Object.entries(spec.widths || {}).forEach(([c, w]) => { widthsPt[c] = colPx(w) * 0.75; });
    const lastC = colNum(spec.printCols);
    let wPt = 0; for (let c = 1; c <= lastC; c++) wPt += widthsPt[colLetter(c)] ?? colPx(8.43) * 0.75;
    const availW = 595.3 - (MARGINS.left + MARGINS.right) * 72, availH = 841.9 - (MARGINS.top + MARGINS.bottom) * 72;
    const nSmall = small.filter(o => o < P).length, nNormal = P - nSmall;
    // 1) ย่อตามความกว้าง (เผื่อ 4%)
    const baseH = nNormal * spec.font.rowHeight + nSmall * 7.5;
    const scale = Math.max(10, Math.min(100, Math.floor(Math.min(availW / wPt, availH / baseH) * 96)));
    // 2) ยืดความสูงแถวให้ 1 หน้าเต็มแผ่น A4 พอดี (ช่องลงชื่ออยู่ท้ายกระดาษ) — ปัดลงทีละ 0.75pt และเผื่อ 2%
    const fitRow = Math.floor((((availH * 0.98) / (scale / 100)) - nSmall * 7.5) / nNormal / 0.75) * 0.75;
    const rowHeight = Math.max(spec.font.rowHeight, Math.min(fitRow, 60));
    const heights = Array.from({ length: lastRow }, (_, i) => small.includes(i % P) ? 7.5 : rowHeight);
    return { name: spec.name, cells, merges: merges.map(m => m.replace(/(\d+)/g, x => String(+x + 1))), breaks, lastRow, heights, rowHeight, scale, margins: MARGINS,
      widths: spec.widths, widthsPt, printCols: spec.printCols, hiddenCols: spec.hiddenCols || [], font: spec.font, ids: Object.fromEntries(Object.entries(ids).map(([k, v]) => [k, v + 1])) };
  }

  // ---------------------------------------------------------------- common header / footer
  function titleRows(put, merges, base, lastCol, lines) {
    lines.forEach((t, i) => {
      if (t === null) return;
      put(base + i, { c: { A: t }, s: { A: 'c' } });
      merges.push(`A${base + i}:${lastCol}${base + i}`);
    });
    // เส้นใต้หัวรายงาน (แถว 4 ของทุกหน้า) ยาวเต็มความกว้างหน้า
    const s = {}; for (let c = 1; c <= colNum(lastCol); c++) s[colLetter(c)] = 'bb';
    put(base + 3, { c: {}, s });
  }

  // ================================================================ BUILD WORKBOOK
  /**
   * accounts: [{code,name,group,cur,prv,dr,cr}] ค่าจาก Mapping (ใช้ตัดสินใจว่าบรรทัด/บัญชีไหนต้องแสดง)
   * meta: {company, yearBE} · oldInputs: Map key -> {c, d} · customNotes: [{title, lines}]
   */
  function buildWorkbook(accounts, meta, oldInputs, customNotes) {
    oldInputs = oldInputs || new Map(); customNotes = customNotes || [];
    const inGroup = g => accounts.filter(a => a.group === g);
    /** บัญชีในกลุ่มเดียวกันที่ตั้งชื่อ (Mapping คอลัมน์ B) เหมือนกัน → รวมเป็นบรรทัดเดียวในหมายเหตุ/รายละเอียด */
    const mergeSameName = items => {
      const out = [], at = new Map();
      items.forEach(it => {
        const k = it.label || it.nomerge ? null : String(it.name || '').replace(/\s+/g, ' ').trim();
        if (k && at.has(k)) { const o = at.get(k); o.codes.push(...it.codes); if (it.accts) o.accts = (o.accts || []).concat(it.accts); o.label = k; return; }
        const o = Object.assign({}, it, { codes: it.codes.slice() });
        if (k) at.set(k, o);
        out.push(o);
      });
      return out;
    };
    const present = a => nz(a.cur) || nz(a.prv);
    const used = new Set(accounts.filter(a => GROUP_BY_NAME[a.group] && present(a)).map(a => a.group));
    RC = {}; const rcMoved = {};   // to-group → [{a, label}]
    RECLASS.forEach(p => {
      const mv = accounts.filter(a => a.group === p.from && (!p.only || p.only(a)) && (a.cur < -0.004 || a.prv < -0.004));
      if (!mv.length) return;
      RC['from:' + p.from] = mv.map(a => a.code); RC['to:' + p.to] = (RC['to:' + p.to] || []).concat(mv.map(a => a.code));
      rcMoved[p.to] = (rcMoved[p.to] || []).concat(mv.map(a => ({ a, label: p.label })));
      used.add(p.to);
      if (!accounts.some(a => a.group === p.from && present(a) && !(mv.includes(a) && a.cur <= 0.004 && a.prv <= 0.004))) used.delete(p.from);
    });
    const cashNeg = (rcMoved[OD_G] || []).map(x => x.a);
    OD_CODES = cashNeg.map(a => a.code);
    const ppeAll = inGroup(BY_KIND.ppe.name).filter(present);
    const isAccum = a => /ค่าเสื่อมราคาสะสม|ค่าตัดจำหน่ายสะสม|ค่าเผื่อการด้อยค่า/.test(a.name);
    const ppeCost = ppeAll.filter(a => !isAccum(a));
    const ppeAccum = ppeAll.filter(isAccum);
    const defShow = {};
    const shown = key => { const o = oldInputs.get('show_' + key); if (o && String(o.c).trim() !== '') return String(o.c).trim() !== 'ไม่ใช่'; return defShow[key] !== 'ไม่ใช่'; };
    const oldVal = key => { const o = oldInputs.get(key); return o ? String(o.c ?? '').trim() : ''; };

    // ---------- รายการนโยบาย & หมายเหตุทั้งหมดที่เป็นไปได้
    // ประเภทธุรกิจ: ขายสินค้า / ให้บริการ / ขายสินค้าและให้บริการ (ค่าเริ่มต้นเดาจากสินค้าคงเหลือ)
    const BIZ = ['ขายสินค้า', 'ให้บริการ', 'ขายสินค้าและให้บริการ', 'รับเหมาก่อสร้าง'];
    // เดาแบบคน: ดูคำอธิบายกิจการก่อน แล้วดูว่ารายได้ก้อนใหญ่เป็น "ขายสินค้า" หรือ "บริการ"
    const busTxt = String(oldVal('business') || '');
    const revA = inGroup('รายได้จากการขาย');
    const svc = revA.filter(a => /บริการ|รับเหมา|ค่าจ้าง|ค่าธรรมเนียม/.test(a.name)).reduce((t, a) => t - a.cur, 0);
    const goods = revA.filter(a => !/บริการ|รับเหมา|ค่าจ้าง|ค่าธรรมเนียม/.test(a.name)).reduce((t, a) => t - a.cur, 0);
    const defBiz = /รับเหมา|ก่อสร้าง/.test(busTxt) ? 'รับเหมาก่อสร้าง'
      : (svc > 0 && goods > 0.1 * svc) ? 'ขายสินค้าและให้บริการ' : (svc > goods ? 'ให้บริการ' : 'ขายสินค้า');
    let biz = BIZ.includes(oldVal('biztype')) ? oldVal('biztype') : defBiz;
    // ค่าที่ระบบเคยเดาไว้เป็น "ขายสินค้า" แต่กิจการชัดเจนว่าไม่ใช่ → ใช้ค่าที่เดาใหม่
    if (biz === 'ขายสินค้า' && defBiz !== 'ขายสินค้า' && (svc > goods || /รับเหมา|ก่อสร้าง/.test(busTxt))) biz = defBiz;
    const policiesAll = [];
    const pol = (key, title, lines, extra, def) => policiesAll.push({ key: 'pol_' + key, title, lines, extra, def });
    if (biz === 'ขายสินค้า') pol('rev', 'การบันทึกรายได้และค่าใช้จ่าย', [
      'รายได้จากการขาย รับรู้เมื่อมีการส่งมอบสินค้าให้กับลูกค้าและลูกค้ายอมรับสินค้าแล้ว รายได้จากการขาย',
      'เป็นจำนวนเงินสุทธิจากภาษีขายและส่วนลด',
      'รายได้อื่น ต้นทุนที่เกี่ยวข้องและค่าใช้จ่าย รับรู้ตามเกณฑ์คงค้างในงบกำไรหรือขาดทุนเมื่อเกิดขึ้น']);
    else if (biz === 'รับเหมาก่อสร้าง') pol('rev', 'การบันทึกรายได้และค่าใช้จ่าย', [
      'รายได้จากการให้บริการรับเหมาก่อสร้าง รับรู้ตามขั้นความสำเร็จของงาน ณ วันสิ้นรอบระยะเวลารายงาน',
      'ทั้งนี้ต้องวัดขั้นความสำเร็จของงานได้อย่างน่าเชื่อถือ หากคาดว่าต้นทุนทั้งสิ้นจะสูงกว่ารายได้ตามสัญญา',
      'จะรับรู้ผลขาดทุนที่คาดว่าจะเกิดขึ้นทั้งจำนวนเป็นค่าใช้จ่ายทันที',
      'รายได้อื่น ต้นทุนที่เกี่ยวข้องและค่าใช้จ่าย รับรู้ตามเกณฑ์คงค้าง']);
    else if (biz === 'ให้บริการ') pol('rev', 'การบันทึกรายได้และค่าใช้จ่าย', [
      'รายได้จากการให้บริการ รับรู้เมื่อได้ให้บริการแล้ว โดยแสดงเป็นจำนวนเงินสุทธิจากภาษีขายและส่วนลด',
      'รายได้อื่น ต้นทุนที่เกี่ยวข้องและค่าใช้จ่าย รับรู้ตามเกณฑ์คงค้างในงบกำไรหรือขาดทุนเมื่อเกิดขึ้น']);
    else pol('rev', 'การบันทึกรายได้และค่าใช้จ่าย', [
      'รายได้จากการขายสินค้ารับรู้ ณ วันที่มีการส่งมอบสินค้าให้กับลูกค้า และรายได้จากการให้บริการรับรู้เมื่อได้ให้บริการแล้ว',
      'รายได้อื่น ต้นทุนที่เกี่ยวข้องและค่าใช้จ่าย รับรู้ตามเกณฑ์คงค้างในงบกำไรหรือขาดทุนเมื่อเกิดขึ้น']);
    pol('est', 'การใช้ประมาณการ', [
      'ในการจัดทำงบการเงินตามมาตรฐานการรายงานทางการเงินสำหรับกิจการที่ไม่มีส่วนได้เสียสาธารณะ',
      'ฝ่ายบริหารมีความจำเป็นต้องใช้ประมาณการและข้อสมมติฐานที่กระทบต่อรายได้ รายจ่าย สินทรัพย์ และหนี้สิน ',
      'เพื่อประโยชน์ในการกำหนดมูลค่าของสินทรัพย์ หนี้สินตลอดจนหนี้สินที่อาจเกิดขึ้น ด้วยเหตุดังกล่าว ',
      'ผลของรายการเมื่อเกิดขึ้นจริง จึงอาจแตกต่างไปจากที่ได้ประมาณการไว้',
      'การประมาณการและข้อสมมติฐานที่เกี่ยวข้องในการจัดทำงบการเงินนี้ได้มีการสอบทานอย่างสม่ำเสมอ',
      'การเปลี่ยนแปลงการประมาณการทางบัญชีจะรับรู้ในงวดบัญชีที่มีการเปลี่ยนแปลงก็ต่อเมื่อผลกระทบของการ',
      'เปลี่ยนแปลงมีผลต่องวดบัญชีนั้น หรือจะรับรู้ในงวดบัญชีที่มีการเปลี่ยนแปลงหรือในงวดอนาคตถ้าผลของ',
      'การเปลี่ยนแปลงมีผลต่อทั้งงวดปัจจุบันและอนาคต']);
    if (biz === 'รับเหมาก่อสร้าง' && used.has(BY_KIND.inv.name)) pol('inv', 'สินค้าคงเหลือ', [
      'สินค้าคงเหลือประกอบด้วย งานระหว่างทำ และวัสดุอุปกรณ์ แสดงด้วยราคาทุนหรือมูลค่าสุทธิที่จะได้รับ',
      'แล้วแต่ราคาใดจะต่ำกว่า งานระหว่างทำคือต้นทุนงานก่อสร้างที่เกิดขึ้นแล้วแต่ยังไม่ได้รับรู้เป็นต้นทุน']);
    else if (used.has(BY_KIND.inv.name) || biz !== 'ให้บริการ') pol('inv', 'สินค้าคงเหลือ', [
      'สินค้าคงเหลือแสดงมูลค่าตามราคาทุนหรือมูลค่าสุทธิที่อาจขายได้ แล้วแต่อย่างใดจะต่ำกว่า ซึ่งราคาทุน',
      'คำนวณโดยวิธีเข้าก่อน-ออกก่อน']);
    if (ppeAll.length) pol('ppe', 'ที่ดิน อาคาร และอุปกรณ์', [
      'อาคาร และอุปกรณ์ แสดงไว้ในราคาทุนหลังหักค่าเสื่อมราคาสะสม',
      'ค่าเสื่อมราคาของอาคารและอุปกรณ์ คำนวณจากราคาทุนของสินทรัพย์หลังหักมูลค่าคงเหลือ (มูลค่าซาก) ',
      'โดยวิธีเส้นตรง ตามอายุการให้ประโยชน์โดยประมาณดังนี้'], 'deptable');
    if (used.has('สินทรัพย์ไม่มีตัวตน - สุทธิ')) pol('intang', 'สินทรัพย์ไม่มีตัวตน', [
      'สิทธิการใช้โปรแกรมคอมพิวเตอร์ที่ซื้อมามีลักษณะเฉพาะบันทึกเป็นสินทรัพย์โดยคำนวณจากต้นทุน',
      'ในการได้มาและการดำเนินการให้โปรแกรมคอมพิวเตอร์ดังกล่าวพร้อมใช้งานได้ตามวัตถุประสงค์ ',
      'โดยจะตัดจำหน่ายต้นทุนสิทธิดังกล่าวตลอดอายุการใช้ประโยชน์ที่ประมาณไว้']);
    pol('fx', 'การแปลงค่าเงินตราต่างประเทศ', [
      'รายการบัญชีที่เป็นเงินตราต่างประเทศ ได้บันทึกไว้ในบัญชีโดยใช้อัตราแลกเปลี่ยน ณ วันที่เกิดรายการ ',
      'สินทรัพย์และหนี้สินที่เป็นเงินตราต่างประเทศ ณ วันที่ในงบฐานะการเงิน ได้แปลงค่าเป็นเงินบาทตามอัตรา',
      'แลกเปลี่ยนในวันเดียวกัน กำไรหรือขาดทุนจากการแปลงค่าได้บันทึกเป็นรายได้ หรือค่าใช้จ่ายในการดำเนินงาน'],
      null, accounts.some(a => present(a) && /อัตราแลกเปลี่ยน|ต่างประเทศ|exchange/i.test(a.name)) ? 'ใช่' : 'ไม่ใช่');
    pol('emp', 'ผลประโยชน์ของพนักงาน', [
      'ผลประโยชน์ของพนักงานจะรับรู้ก็ต่อเมื่อบริษัทฯ มีภาระหนี้สินตามกฎหมายที่เกิดขึ้นในปัจจุบันอันเป็น',
      'ผลมาจากเหตุการณ์ในอดีต และมีความเป็นไปได้ค่อนข้างแน่นอนว่าประโยชน์เชิงเศรษฐกิจจะต้องถูกจ่ายไปเพื่อ',
      'ชำระภาระหนี้สินดังกล่าว'], null, accounts.some(a => present(a) && /เงินเดือน|ค่าแรง|ค่าจ้าง|ผลประโยชน์พนักงาน/.test(a.name)) ? 'ใช่' : 'ไม่ใช่');
    pol('tax', 'ภาษีเงินได้', [
      'บริษัทฯ คำนวณภาษีเงินได้ตามเกณฑ์ที่กำหนดไว้ในประมวลรัษฎากร และบันทึกภาษีเงินได้ตามเกณฑ์คงค้าง ',
      'บริษัทฯ มิได้บันทึกภาษีเงินได้ค้างจ่าย หรือค้างรับ สำหรับผลต่างทางบัญชีกับทางภาษี ที่เป็นผลต่าง',
      'ชั่วคราวในอนาคต']);
    pol('cash', 'เงินสดและรายการเทียบเท่าเงินสด', [
      'เงินสดและรายการเทียบเท่าเงินสด ได้แก่ เงินสดในมือ เงินฝากธนาคารที่ถอนได้เมื่อทวงถาม และเช็ครับ',
      'ที่ถึงกำหนดแต่ยังมิได้นำฝาก ทั้งนี้ ไม่รวมเงินเบิกเกินบัญชีธนาคารซึ่งแสดงเป็นหนี้สินหมุนเวียน']);
    if (used.has(BY_KIND.hp.name)) pol('hp', 'สัญญาเช่าซื้อ', [
      'สินทรัพย์ที่ได้มาตามสัญญาเช่าซื้อบันทึกเป็นสินทรัพย์และหนี้สินด้วยราคาทุน ดอกเบี้ยตามสัญญาเช่าซื้อ',
      'รอตัดบัญชีแสดงหักจากหนี้สินตามสัญญาเช่าซื้อ และทยอยรับรู้เป็นค่าใช้จ่ายตลอดอายุสัญญา']);
    if (used.has(BY_KIND.loan.name)) pol('loan', 'เงินกู้ยืม', [
      'เงินกู้ยืมแสดงด้วยเงินต้นคงค้าง และรับรู้ดอกเบี้ยเป็นค่าใช้จ่ายตามเกณฑ์คงค้าง']);
    // รายการที่ปรับกำไรสะสมโดยตรง (ไม่ผ่านกำไรขาดทุน): ไม่มีบัญชีเงินปันผล → ถือเป็นการแก้ไขข้อผิดพลาดงวดก่อน (ต้องเปิดเผย)
    const reDirect = inGroup(BY_KIND.re.name).some(a => nz(a.cur - a.prv));
    const hasDiv = accounts.some(a => present(a) && /เงินปันผล/.test(a.name) && !/รับ/.test(a.name));
    const relblDef = hasDiv ? 'เงินปันผลจ่าย' : 'ปรับปรุงข้อผิดพลาดปีก่อน';
    const groupNotesAll = GROUPS.filter(g => BS_SECS.includes(g.sec) && used.has(g.name) && !['cap', 'prem', 'res', 're', 'cit'].includes(g.kind)
      && (g.kind !== 'inv' || (biz === 'รับเหมาก่อสร้าง' && inGroup(g.name).some(a => present(a) && /ระหว่างทำ|ระหว่างก่อสร้าง/.test(a.name)))));
    const noteListAll = [
      { key: 'gen', title: 'ข้อมูลทั่วไป' }, { key: 'basis', title: 'หลักเกณฑ์ในการจัดทำงบการเงิน' }, { key: 'pol', title: 'สรุปนโยบายการบัญชีที่สำคัญ' },
      ...groupNotesAll.map(g => ({ key: 'g:' + g.name, title: g.name, g })),
      ...customNotes.map((c, i) => ({ key: 'cn' + (i + 1) + ':' + c.title, title: c.title + ' (หมายเหตุเพิ่มเติม)', custom: c })),
      ...(reDirect && !hasDiv ? [{ key: 'err', title: 'การแก้ไขข้อผิดพลาดงวดก่อน' }] : []),
      { key: 'after', title: 'เหตุการณ์ภายหลังรอบระยะเวลารายงาน' }, { key: 'appr', title: 'การอนุมัติงบการเงิน' },
    ];
    // หมายเหตุเพิ่มเติม: วางตามคอลัมน์ "แทรกหลังหมายเหตุ" (ชื่อ หรือเลขข้อ) · ว่าง = ก่อนเหตุการณ์ภายหลังฯ
    const notes = noteListAll.filter(n => !n.custom && shown(n.key));
    const baseShown = notes.slice();
    const normT = t => String(t || '').replace(/\(หมายเหตุเพิ่มเติม\)|\s+|-|สุทธิ|^\d+\.?/g, '');
    noteListAll.filter(n => n.custom && shown(n.key)).forEach(n => {
      const a = n.custom.after;
      let at = -1;
      const num = /^\d+$/.test(thai2arabic(a)) ? +thai2arabic(a) : 0;
      if (a) {
        // เลขข้อ = เลขตามงบที่ยังไม่มีหมายเหตุเพิ่มเติม (ที่เห็นก่อนแทรก) → แปลงเป็นชื่อหมายเหตุนั้น
        const t = num ? normT((baseShown[Math.min(num, baseShown.length) - 1] || {}).title) : normT(a);
        const i = notes.findIndex(x => normT(x.custom ? x.custom.title : x.title) === t) >= 0 ? notes.findIndex(x => normT(x.custom ? x.custom.title : x.title) === t)
          : notes.findIndex(x => t && (normT(x.custom ? x.custom.title : x.title).includes(t) || t.includes(normT(x.custom ? x.custom.title : x.title))));
        if (i >= 0) { at = i + 1; while (at < notes.length && notes[at].custom && notes[at].afterKey === notes[i].key) at++; }
        n.afterKey = i >= 0 ? notes[i].key : undefined;
      }
      if (at < 0) { at = notes.findIndex(x => x.key === 'after'); if (at < 0) at = notes.findIndex(x => x.key === 'appr'); if (at < 0) at = notes.length; }
      notes.splice(at, 0, n);
    });
    const policies = shown('pol') ? policiesAll.filter(p => shown(p.key)) : [];
    const noteShown = key => notes.some(n => n.key === key);
    const two = oldVal('director2') !== '';

    policiesAll.forEach(p => { if (p.def) defShow[p.key] = p.def; });
    const construct = biz === 'รับเหมาก่อสร้าง' && used.has(BY_KIND.inv.name);
    const invAll = inGroup(BY_KIND.inv.name).filter(present);
    const wipInv = invAll.filter(a => /ระหว่างทำ|ระหว่างก่อสร้าง|work in progress|wip/i.test(a.name));
    const matInv = invAll.filter(a => !wipInv.includes(a));
    const ctx = { accounts, meta, used, ppeCost, noteList: noteListAll, polList: policiesAll, biz, relbl: relblDef, construct, wipInv, matInv };
    const L_SALES = { 'ขายสินค้า': 'รายได้จากการขาย', 'ให้บริการ': 'รายได้จากการให้บริการ', 'ขายสินค้าและให้บริการ': 'รายได้จากการขายและการให้บริการ', 'รับเหมาก่อสร้าง': 'รายได้จากการให้บริการ' }[biz];
    const L_COST = { 'ขายสินค้า': 'ต้นทุนขาย', 'ให้บริการ': 'ต้นทุนการให้บริการ', 'ขายสินค้าและให้บริการ': 'ต้นทุนขายและการให้บริการ', 'รับเหมาก่อสร้าง': 'ต้นทุนการให้บริการ' }[biz];
    const INP = buildInputs(ctx, oldInputs);
    const I = INP.ref;
    const YR = I('year');
    const companyF = `=${I('company')}`;
    const dateOr = k => `IF(${I(k)}="","${DOTS}",${I(k)})`;

    // ---------- อ้างเลขหมายเหตุในหน้างบ (เป็นสูตร → รันใหม่เองเมื่อหมายเหตุเปลี่ยน)
    const noteRef = g => {
      const parts = [];
      if (g.kind === 'inv' && policies.some(p => p.key === 'pol_inv')) parts.push(polNoF('pol_inv'));
      if (g.kind === 'ppe' && policies.some(p => p.key === 'pol_ppe')) parts.push(polNoF('pol_ppe'));
      if (g.name === 'สินทรัพย์ไม่มีตัวตน - สุทธิ' && policies.some(p => p.key === 'pol_intang')) parts.push(polNoF('pol_intang'));
      if (noteShown('g:' + g.name)) parts.push(noteNoF('g:' + g.name));
      if (!parts.length) return '';
      if (parts.length === 1) return '=' + parts[0];
      return `=${parts[0]}&" , "&${parts[1]}`;
    };
    const polRef = key => policies.some(p => p.key === key) ? '=' + polNoF(key) : '';

    const sheets = {};
    // ---------- ช่องลงชื่อ: 1 คนกึ่งกลาง / 2 คนซ้าย-ขวา
    const sig = (put, merges, base, lastCol, r1) => {
      const line = `"ลงชื่อ......................................................"&${I('dirtitle')}`;
      if (!two) {
        put(base + r1, { c: { A: `="        ลงชื่อ................................................................"&${I('dirtitle')}` }, s: { A: 'c' } });
        put(base + r1 + 1, { c: { A: `="( "&${I('director')}&" )"` }, s: { A: 'c' } });
        merges.push(`A${base + r1}:${lastCol}${base + r1}`, `A${base + r1 + 1}:${lastCol}${base + r1 + 1}`);
        return;
      }
      const n = colNum(lastCol); const midL = colLetter(Math.ceil(n / 2)), midR = colLetter(Math.ceil(n / 2) + 1);
      put(base + r1, { c: { A: '=' + line, [midR]: '=' + line }, s: { A: 'c', [midR]: 'c' } });
      put(base + r1 + 1, { c: { A: `="( "&${I('director')}&" )"`, [midR]: `="( "&${I('director2')}&" )"` }, s: { A: 'c', [midR]: 'c' } });
      merges.push(`A${base + r1}:${midL}${base + r1}`, `${midR}${base + r1}:${lastCol}${base + r1}`, `A${base + r1 + 1}:${midL}${base + r1 + 1}`, `${midR}${base + r1 + 1}:${lastCol}${base + r1 + 1}`);
    };
    const FOOTNOTE = 'หมายเหตุประกอบงบการเงินเป็นส่วนหนึ่งของงบการเงินนี้';
    const dateAt = `="ณ  วันที่  "&${I('pend')}&"  "&${YR}`;
    const dateFor = `="สำหรับปีสิ้นสุดวันที่ "&${I('pend')}&" "&${YR}`;
    const approvalF = `="งบการเงินนี้ได้รับอนุมัติจากที่ประชุมสามัญผู้ถือหุ้นครั้งที่ "&${I('meetno')}&" เมื่อวันที่ "&${dateOr('agmdate')}`;

    // statement page spec (BS / PL)
    const stmtSpec = (name, title, dateLine, opts) => Object.assign({
      name, title, pageRows: 34, contentStart: 9, contentEnd: 24, font: STMT_FONT,
      widths: { A: 5.3, B: 6, C: 6.1, D: 41.6, E: 7.9, F: 16, G: 1.4, H: 16, I: 3, J: 12, K: 12, L: 12 }, printCols: 'H',
      yearRow: 8,
      header(base, h) {
        titleRows(h.put, h.merges, base, 'H', [companyF, h.title, dateLine]);
        if (h.caption) { h.put(base + 6, { c: { A: h.caption }, s: { A: 'c u' } }); h.merges.push(`A${base + 6}:H${base + 6}`); }
        const yr = this.yearRow;
        h.put(base + yr - 1, { c: { F: 'บาท' }, s: { F: 'c bb', G: 'bb', H: 'bb' } });
        h.merges.push(`F${base + yr - 1}:H${base + yr - 1}`);
        h.put(base + yr, { c: { E: 'หมายเหตุ', F: `=${YR}`, H: `=${YR}-1` }, s: { E: 'c u', F: 'c bb int', H: 'c bb int' } });
      },
      footer(base, f) {
        f.put(base + 26, { c: { B: approvalF } });
        sig(f.put, f.merges, base, 'H', 30);
        f.put(base + 33, { c: { B: FOOTNOTE } });
      },
    }, opts || {});

    const amtRow = (label, labelCol, cur, prv, opt) => {
      opt = opt || {};
      const c = { [labelCol]: label }; const s = {};
      if (opt.note) { c.E = opt.note; s.E = 'c'; }
      if (cur !== undefined) { c.F = cur; s.F = 'num ' + (opt.fs || ''); }
      if (prv !== undefined) { c.H = prv; s.H = 'num ' + (opt.fs || ''); }
      if (opt.gs) s.G = opt.gs;
      if (opt.ls) s[labelCol] = opt.ls;
      return { id: opt.id, c, s };
    };
    const addStyle = (row, cols, tok) => cols.forEach(c => { row.s[c] = ((row.s[c] || '') + ' ' + tok).trim(); });

    function schedSpec(name, title, blocks, amtCol) {
      return {
        name, title, blocks, pageRows: 34, contentStart: 8, contentEnd: 32, font: STMT_FONT,
        widths: { A: 3.4, B: 6, C: 9.1, D: 9.1, E: 9.1, F: 7.4, G: 9.1, H: 10.4, I: 16, J: 3, K: 16 }, printCols: 'K',
        header: (base, h) => {
          titleRows(h.put, h.merges, base, 'K', [companyF, h.title, dateFor]);
          h.put(base + 6, { c: { [amtCol]: 'บาท' }, s: { [amtCol]: 'c bb' } });
        },
      };
    }

    // ===================================================== ต้นทุน
    const cogsRank = a => /ซื้อสินค้า|ซื้อวัตถุดิบ|^ซื้อ/.test(a.name) ? 0 : (/ค่าเสื่อมราคา/.test(a.name) ? 2 : 1);
    const cogsAcc = inGroup('ต้นทุนขาย').filter(a => nz(a.cur)).map((a, i) => [a, i]).sort((x, y) => cogsRank(x[0]) - cogsRank(y[0]) || x[1] - y[1]).map(x => x[0]);
    const invG = BY_KIND.inv.name;
    const invAcc = inGroup(invG);
    const invCurTB = invAcc.reduce((s, a) => s + a.cur, 0), invPrvTB = invAcc.reduce((s, a) => s + a.prv, 0);
    const invMoved = invAcc.some(a => nz(a.dr) || nz(a.cr)) || nz(invCurTB - invPrvTB);
    const periodic = used.has(invG) && !invMoved;
    if (construct) {
      // ---- รายละเอียดต้นทุนแบบงานรับเหมาก่อสร้าง: วัสดุ → ค่าแรง/ค่าใช้จ่าย → งานระหว่างทำ (แบบที่ผู้ทำบัญชีใช้)
      const rows = [];
      const fSum = (list, col) => list.length ? list.map(a => cSum(a.code, col, 1)).join('+') : '0';
      const isMat = a => /วัตถุดิบ|วัสดุ|ซื้อ/.test(a.name) && !/ค่าเสื่อม|ค่าขนส่ง|ค่าเช่า/.test(a.name);
      const matCost = cogsAcc.filter(isMat), other = cogsAcc.filter(a => !isMat(a));
      rows.push({ id: 'mopen', c: { A: 'วัสดุคงเหลือต้นปี', K: `=${fSum(matInv, 'F')}` }, s: { K: 'num' } });
      const mIds = [];
      (matCost.length ? matCost : [null]).forEach((a, i) => { const id = 'm' + i; mIds.push(id); rows.push({ id, c: { B: i === 0 ? 'บวก' : '', C: a ? cName(a.code) : 'ซื้อวัสดุ', I: a ? `=${cSum(a.code, 'E', 1)}` : 0 }, s: { B: 'u', I: 'num' } }); });
      { const l = rows[rows.length - 1]; l.c.K = R => `=${R.sum('I', mIds)}`; l.s.I = 'num bb'; l.s.K = 'num bb'; }
      rows.push({ id: 'mavail', c: { A: 'วัสดุที่มีเพื่อใช้', K: R => `=K${R('mopen')}+K${R(mIds[mIds.length - 1])}` }, s: { K: 'num' } });
      rows.push({ id: 'mend', c: { B: 'หัก', C: 'วัสดุคงเหลือปลายปี', K: `=${I('matend')}` }, s: { B: 'u', K: 'num bb' } });
      rows.push({ id: 'mused', c: { A: 'ต้นทุนวัสดุที่ใช้ไป', K: R => `=K${R('mavail')}-K${R('mend')}` }, s: { K: 'num' } });
      const oIds = [];
      if (other.length) {
        rows.push({ c: { A: 'ค่าแรงและค่าใช้จ่ายในการให้บริการ :-' } });
        other.forEach((a, i) => { const id = 'o' + i; oIds.push(id); rows.push({ id, c: { C: cName(a.code), I: `=${cSum(a.code, 'E', 1)}` }, s: { I: 'num' } }); });
        const l = rows[rows.length - 1]; l.c.K = R => `=${R.sum('I', oIds)}`; l.s.I = 'num bb'; l.s.K = 'num bb';
      }
      rows.push({ id: 'job', c: { A: 'รวมต้นทุนงานระหว่างปี', K: R => `=K${R('mused')}` + (oIds.length ? `+K${R(oIds[oIds.length - 1])}` : '') }, s: { K: 'num bt' } });
      if (invMoved) rows.push({ id: 'iadj', c: { B: 'บวก (หัก)', C: 'รายการปรับปรุงเข้าวัสดุ/งานระหว่างทำระหว่างปี', K: `=${gSum(invG, 'E', 1)}-(${gSum(invG, 'F', 1)})` }, s: { B: 'u', K: 'num' } });
      rows.push({ id: 'wopen', c: { B: 'บวก', C: 'งานระหว่างทำต้นปี', K: `=${fSum(wipInv, 'F')}` }, s: { B: 'u', K: 'num' } });
      rows.push({ id: 'wend', c: { B: 'หัก', C: 'งานระหว่างทำปลายปี', K: `=${I('wipend')}` }, s: { B: 'u', K: 'num bb' } });
      rows.push({ id: 'cogs', c: { A: L_COST, K: R => `=K${R('job')}` + (invMoved ? `+K${R('iadj')}` : '') + `+K${R('wopen')}-K${R('wend')}` }, s: { K: 'num bt bd' } });
      sheets.COGS = layout(schedSpec(SH.COGS, 'รายละเอียด' + L_COST, [{ rows, title: 'รายละเอียด' + L_COST }], 'K'));
    } else {
      const rows = [];
      if (periodic) {
        rows.push({ id: 'open', c: { A: 'สินค้าคงเหลือต้นปี', K: `=${gSum(invG, 'F', 1)}` }, s: { K: 'num' } });
        rows.push({ c: { A: 'ซื้อสินค้าสุทธิ :-' } });
      } else rows.push({ c: { A: 'ต้นทุนขาย ประกอบด้วย :-' } });
      const ids = [];
      cogsAcc.forEach((a, i) => {
        const id = 'c' + i; ids.push(id);
        rows.push({ id, c: { B: i === 0 && periodic ? 'บวก' : '', C: cName(a.code), I: `=${cSum(a.code, 'E', 1)}` }, s: { B: periodic ? 'u' : '', I: 'num' } });
      });
      if (!ids.length) { rows.push({ id: 'c0', c: { C: '-', I: 0 }, s: { I: 'num' } }); ids.push('c0'); }
      const lastId = ids[ids.length - 1]; const lr = rows[rows.length - 1];
      lr.c.K = R => `=${R.sum('I', ids)}`; lr.s.K = 'num bb'; lr.s.I = 'num bb';
      if (periodic) {
        rows.push({ id: 'avail', c: { B: 'สินค้าที่มีเพื่อขาย', K: R => `=K${R('open')}+K${R(lastId)}` }, s: { K: 'num' } });
        rows.push({ id: 'end', c: { B: 'หัก ', C: 'สินค้าคงเหลือปลายปี', K: `=${I('invend')}` }, s: { B: 'u', K: 'num bb' } });
        rows.push({ id: 'cogs', c: { A: L_COST, K: R => `=K${R('avail')}-K${R('end')}` }, s: { K: 'num bt bd' } });
      } else {
        if (used.has(invG)) rows.push({ id: 'adj', c: { B: 'บวก (หัก)', C: 'ผลต่างสินค้าคงเหลือจากการตรวจนับ', K: `=${gSum(invG, 'E', 1)}-${I('invend')}` }, s: { B: 'u', K: 'num bb' } });
        rows.push({ id: 'cogs', c: { A: L_COST, K: R => `=K${R(lastId)}` + (used.has(invG) ? `+K${R('adj')}` : '') }, s: { K: 'num bt bd' } });
      }
      sheets.COGS = layout(schedSpec(SH.COGS, 'รายละเอียด' + L_COST, [{ rows, title: 'รายละเอียด' + L_COST }], 'K'));
    }
    const COGS_REF = `${q(SH.COGS)}!$K$${sheets.COGS.ids.cogs}`;

    // ===================================================== ขายและบริหาร
    const mergeDep = list => {
      const out = []; const dep = { label: 'ค่าเสื่อมราคา', codes: [] };
      list.forEach(a => {
        if (/^ค่าเสื่อมราคา|^ค่าตัดจำหน่าย/.test(a.name) && !/สะสม/.test(a.name)) { if (!dep.codes.length) out.push(dep); dep.codes.push(a.code); }
        else out.push({ label: null, codes: [a.code], name: a.disp || a.name });
      });
      return mergeSameName(out);
    };
    {
      const blocks = [];
      const mk = (g, title, head) => {
        const items = mergeDep(inGroup(g).filter(a => nz(a.cur)));
        const rows = [{ c: { A: head } }]; const ids = [];
        items.forEach((it, i) => { const id = g + i; ids.push(id); rows.push({ id, c: { B: it.label || cName(it.codes[0]), I: '=' + it.codes.map(c => cSum(c, 'E', 1)).join('+') }, s: { I: 'num' } }); });
        if (!ids.length) { rows.push({ id: g + '0', c: { B: '-', I: 0 }, s: { I: 'num' } }); ids.push(g + '0'); }
        rows[rows.length - 1].s.I = 'num bb';
        rows.push({ id: 'tot_' + g, c: { C: 'รวม', I: R => `=${R.sum('I', ids)}` }, s: { I: 'num bt bd' } });
        blocks.push({ rows, title, keep: false, contRows: [{ c: { A: head.replace(' ประกอบด้วย :-', ' (ต่อ) ประกอบด้วย :-') } }] });
      };
      mk('ค่าใช้จ่ายในการขาย', 'รายละเอียดค่าใช้จ่ายในการขาย', 'ค่าใช้จ่ายในการขาย ประกอบด้วย :-');
      mk('ค่าใช้จ่ายในการบริหาร', 'รายละเอียดค่าใช้จ่ายในการบริหาร', 'ค่าใช้จ่ายในการบริหาร ประกอบด้วย :-');
      const sp = schedSpec(SH.SA, 'รายละเอียดค่าใช้จ่ายในการขาย', blocks, 'I');
      sp.widths = { A: 5.7, B: 6.9, C: 6.7, D: 9.1, E: 25.3, F: 14.4, G: 2.1, H: 13.3, I: 16 }; sp.printCols = 'I';
      sp.header = (base, h) => { titleRows(h.put, h.merges, base, 'I', [companyF, h.title, dateFor]); h.put(base + 6, { c: { I: 'บาท' }, s: { I: 'c bb' } }); };
      sheets.SA = layout(sp);
    }
    const SELL_REF = `${q(SH.SA)}!$I$${sheets.SA.ids['tot_ค่าใช้จ่ายในการขาย']}`;
    const ADM_REF = `${q(SH.SA)}!$I$${sheets.SA.ids['tot_ค่าใช้จ่ายในการบริหาร']}`;

    // ===================================================== งบกำไรขาดทุน
    {
      const rows = [];
      const pct = id => ({ I: R => `=IFERROR(F${R(id)}*100/F$${R('trev')},0)`, J: R => `=IFERROR(H${R(id)}*100/H$${R('trev')},0)` });
      const line = (id, label, col, cur, prv, extra) => { const r = amtRow(label, col, cur, prv, extra); r.id = id; return r; };
      rows.push({ c: { A: 'รายได้', E: polRef('pol_rev') }, s: { E: 'c' } });
      rows.push(line('sales', L_SALES, 'B', `=${gSum('รายได้จากการขาย', 'E', -1)}`, `=${I('py_sales')}`));
      rows.push(line('oi', 'รายได้อื่น', 'B', `=${gSum('รายได้อื่น', 'E', -1)}`, `=${I('py_oi')}`, { fs: 'bb' }));
      rows.push(line('trev', 'รวมรายได้', 'C', R => `=F${R('sales')}+F${R('oi')}`, R => `=H${R('sales')}+H${R('oi')}`, { fs: 'bt bb' }));
      rows.push({ c: { A: 'ค่าใช้จ่าย', E: polRef('pol_rev'), I: '% ต่อรายได้' }, s: { E: 'c', I: 'c' } });
      const e1 = line('cogs', L_COST, 'B', `=${COGS_REF}`, `=${I('py_cogs')}`); Object.assign(e1.c, pct('cogs')); e1.s.I = e1.s.J = 'pct';
      const e2 = line('sell', 'ค่าใช้จ่ายในการขาย', 'B', `=${SELL_REF}`, `=${I('py_sell')}`); Object.assign(e2.c, pct('sell')); e2.s.I = e2.s.J = 'pct';
      const e3 = line('adm', 'ค่าใช้จ่ายในการบริหาร', 'B', `=${ADM_REF}`, `=${I('py_adm')}`); Object.assign(e3.c, pct('adm')); e3.s.I = e3.s.J = 'pct';
      rows.push(e1, e2, e3);
      rows.push(line('texp', 'รวมค่าใช้จ่าย', 'C', R => `=SUM(F${R('cogs')}:F${R('adm')})`, R => `=SUM(H${R('cogs')}:H${R('adm')})`, { fs: 'bt bb' }));
      rows.push(line('ebit', R => `=IF(AND(F${R('ebit')}<0,H${R('ebit')}<0),"ขาดทุน",IF(AND(F${R('ebit')}>=0,H${R('ebit')}>=0),"กำไร","กำไร (ขาดทุน) "))&"ก่อนต้นทุนทางการเงิน"`, 'A', R => `=F${R('trev')}-F${R('texp')}`, R => `=H${R('trev')}-H${R('texp')}`, { fs: 'bt' }));
      rows.push(line('fin', 'ต้นทุนทางการเงิน', 'A', `=${gSum('ต้นทุนทางการเงิน', 'E', 1)}`, `=${I('py_fin')}`, { fs: 'bb', gs: 'bb' }));
      rows.push(line('pbt', R => `=IF(AND(F${R('pbt')}<0,H${R('pbt')}<0),"ขาดทุน",IF(AND(F${R('pbt')}>=0,H${R('pbt')}>=0),"กำไร","กำไร (ขาดทุน) "))&"ก่อนภาษีเงินได้"`, 'A', R => `=F${R('ebit')}-F${R('fin')}`, R => `=H${R('ebit')}-H${R('fin')}`, { fs: 'bt' }));
      rows.push(line('tax', 'ค่าใช้จ่ายภาษีเงินได้', 'A', `=${gSum('ค่าใช้จ่ายภาษีเงินได้', 'E', 1)}`, `=${I('py_tax')}`, { fs: 'bb' }));
      rows.push(line('np', R => `=IF(AND(F${R('np')}<0,H${R('np')}<0),"ขาดทุน",IF(AND(F${R('np')}>=0,H${R('np')}>=0),"กำไร","กำไร (ขาดทุน) "))&"สุทธิ"`, 'A', R => `=F${R('pbt')}-F${R('tax')}`, R => `=H${R('pbt')}-H${R('tax')}`, { fs: 'bt bd' }));
      const spec = stmtSpec(SH.PL, 'งบกำไรขาดทุน', dateFor, { blocks: [{ rows }], contentStart: 8, yearRow: 7,
        widths: { A: 5.3, B: 6.3, C: 6.1, D: 31.1, E: 10.7, F: 17, G: 2.7, H: 17, I: 11, J: 11 } });
      sheets.PL = layout(spec);
    }
    const PLR = (col, id) => `${q(SH.PL)}!$${col}$${sheets.PL.ids[id]}`;
    const NP_CUR = PLR('F', 'np'), NP_PRV = PLR('H', 'np');

    // ===================================================== งบการเปลี่ยนแปลงส่วนของผู้ถือหุ้น
    const eqGroups = ['cap', 'prem', 'res', 're'].map(k => BY_KIND[k]).filter(g => g.kind === 'cap' || g.kind === 're' || used.has(g.name));
    const eqCols = ['F', 'H', 'J', 'L', 'N'].slice(0, eqGroups.length + 1);
    const totCol = eqCols[eqCols.length - 1];
    const eqLabels = { cap: ['ทุนเรือนหุ้นที่ออก', 'และเรียกชำระแล้ว'], prem: ['ส่วนเกิน', 'มูลค่าหุ้น'], res: ['สำรอง', 'ตามกฎหมาย'], re: ['กำไร (ขาดทุน)', 'สะสม'] };
    {
      const rows = [];
      const reG = BY_KIND.re.name;
      const capChg = inGroup(BY_KIND.cap.name).some(a => nz(a.cur - a.prv));
      const reChg = inGroup(reG).some(a => nz(a.cur - a.prv));
      const eqRow = (id, label, fn, style) => {
        const c = { A: label }, s = {};
        eqGroups.forEach((g, i) => { c[eqCols[i]] = fn(g); s[eqCols[i]] = 'num ' + (style || ''); });
        c[totCol] = R => `=${eqCols.slice(0, -1).map(cl => `${cl}${R(id)}`).join('+')}`; s[totCol] = 'num ' + (style || '');
        return { id, c, s };
      };
      const sumRow = (id, label, fromIds, style) => {
        const c = { A: label }, s = {};
        eqCols.forEach(cl => { c[cl] = R => `=${R.sum(cl, fromIds)}`; s[cl] = 'num ' + (style || ''); });
        return { id, c, s };
      };
      rows.push(eqRow('b0', `="ยอดคงเหลือ ณ วันที่ "&${I('pbegin')}&" "&(${YR}-1)`, g => g.kind === 're' ? `=${gSum(g.name, 'F', -1)}-${NP_PRV}` : `=${gSum(g.name, 'F', -1)}`));
      rows.push(eqRow('np0', `=IF(${NP_PRV}<0,"ขาดทุนสุทธิ","กำไรสุทธิ")&"สำหรับปี "&(${YR}-1)`, g => g.kind === 're' ? `=${NP_PRV}` : 0, 'bb'));
      rows.push(sumRow('e0', `="ยอดคงเหลือ ณ วันที่ "&${I('pend')}&" "&(${YR}-1)`, ['b0', 'np0']));
      const mv = [];
      if (capChg) { rows.push(eqRow('capchg', 'เพิ่ม (ลด) ทุนเรือนหุ้น', g => g.kind === 'cap' ? `=${gSum(g.name, 'E', -1)}-${gSum(g.name, 'F', -1)}` : 0)); mv.push('capchg'); }
      if (reChg) { rows.push(eqRow('rechg', `=${I('relbl')}`, g => g.kind === 're' ? `=${gSum(g.name, 'E', -1)}-${gSum(g.name, 'F', -1)}` : 0)); mv.push('rechg'); }
      rows.push(eqRow('np1', `=IF(${NP_CUR}<0,"ขาดทุนสุทธิ","กำไรสุทธิ")&"สำหรับปี "&${YR}`, g => g.kind === 're' ? `=${NP_CUR}` : 0, 'bb'));
      rows.push(sumRow('e1', `="ยอดคงเหลือ ณ วันที่ "&${I('pend')}&" "&${YR}`, ['e0', ...mv, 'np1'], 'bt bd'));
      const gap = cs => { const out = []; for (let c = colNum(cs[0]); c <= colNum(cs[cs.length - 1]); c++) out.push(colLetter(c)); return out; };
      const spec = stmtSpec(SH.SCE, 'งบการเปลี่ยนแปลงส่วนของผู้ถือหุ้น', dateFor, {
        blocks: [{ rows }], contentStart: 10, printCols: totCol,
        widths: { A: 6.1, B: 6.3, C: 6.7, D: 11.9, E: 16.1, F: 16, G: 1.9, H: 16, I: 1.9, J: 16, K: 1.9, L: 16, M: 1.9, N: 16 },
        header(base, h) {
          titleRows(h.put, h.merges, base, totCol, [companyF, h.title, dateFor]);
          h.put(base + 6, { c: { [eqCols[0]]: 'บาท' }, s: Object.fromEntries(gap(eqCols).map(c => [c, 'c bb'])) });
          h.merges.push(`${eqCols[0]}${base + 6}:${totCol}${base + 6}`);
          const r1 = {}, r2 = {}, s1 = {}, s2 = {};
          eqGroups.forEach((g, i) => { r1[eqCols[i]] = eqLabels[g.kind][0]; r2[eqCols[i]] = eqLabels[g.kind][1]; s1[eqCols[i]] = 'c'; s2[eqCols[i]] = 'c bb'; });
          r1[totCol] = 'รวม'; s1[totCol] = 'c'; s2[totCol] = 'c bb';
          h.put(base + 7, { c: r1, s: s1 }); h.put(base + 8, { c: r2, s: s2 });
        },
        footer(base, f) { sig(f.put, f.merges, base, totCol, 29); f.put(base + 32, { c: { B: FOOTNOTE } }); },
      });
      sheets.SCE = layout(spec);
    }
    const reCol = eqCols[eqGroups.findIndex(g => g.kind === 're')];
    const SCE_RE_CUR = `${q(SH.SCE)}!$${reCol}$${sheets.SCE.ids.e1}`;
    const SCE_RE_PRV = `${q(SH.SCE)}!$${reCol}$${sheets.SCE.ids.e0}`;

    // ===================================================== งบฐานะการเงิน
    const loanG = BY_KIND.loan.name, hpG = BY_KIND.hp.name;
    {
      const blocks = [];
      const secRows = sec => {
        const rows = []; const ids = [];
        GROUPS.filter(g => g.sec === sec && used.has(g.name)).forEach(g => {
          if (g.kind === 'loan' || g.kind === 'hp') return;
          const id = 'g_' + g.name; ids.push(id);
          rows.push(amtRow(g.name, 'B', g.kind === 'inv' ? `=${I('invend')}` : `=${gSum(g.name, 'E', g.sign)}`, `=${gSum(g.name, 'F', g.sign)}`, { id, note: noteRef(g) }));
        });
        return { rows, ids };
      };
      const total = (label, col, ids, id, fs) => amtRow(label, col, R => `=${R.sum('F', ids)}`, R => `=${R.sum('H', ids)}`, { id, fs });
      const lastBB = list => { const l = list[list.length - 1]; if (l) addStyle(l, ['F', 'H'], 'bb'); };
      // ---- สินทรัพย์
      const a1 = secRows('CA'), a2 = secRows('NCA');
      const aRows = [];
      if (a1.rows.length) { aRows.push({ c: { A: 'สินทรัพย์หมุนเวียน' } }, ...a1.rows); lastBB(a1.rows); aRows.push(total('รวมสินทรัพย์หมุนเวียน', 'C', a1.ids, 'tca', 'bt bb')); }
      if (a2.rows.length) { aRows.push({ c: { A: 'สินทรัพย์ไม่หมุนเวียน' } }, ...a2.rows); lastBB(a2.rows); aRows.push(total('รวมสินทรัพย์ไม่หมุนเวียน', 'C', a2.ids, 'tnca', 'bt bb')); }
      aRows.push(total('รวมสินทรัพย์', 'A', [a1.rows.length && 'tca', a2.rows.length && 'tnca'].filter(Boolean), 'ta', 'bt bd'));
      blocks.push({ rows: aRows, caption: 'สินทรัพย์', title: 'งบฐานะการเงิน' });
      // ---- หนี้สิน
      const l1 = secRows('CL');
      const lRows = []; const curPortion = [];
      if (used.has(loanG)) {
        curPortion.push({ c: { B: 'ส่วนของเงินกู้ยืมระยะยาวจากสถาบันการเงิน' } });
        curPortion.push(amtRow('ที่ถึงกำหนดชำระภายในหนึ่งปี', 'C', `=${I('loancur')}`, `=${I('loanprv')}`, { id: 'loancur', note: noteRef(GROUP_BY_NAME[loanG]) }));
        l1.ids.push('loancur');
      }
      if (used.has(hpG)) {
        curPortion.push(amtRow('ส่วนของหนี้สินตามสัญญาเช่าซื้อที่ถึงกำหนดชำระภายในหนึ่งปี', 'B', `=${I('hpcur')}`, `=${I('hpprv')}`, { id: 'hpcur', note: noteRef(GROUP_BY_NAME[hpG]) }));
        l1.ids.push('hpcur');
      }
      const apIdx = l1.rows.findIndex(r => r.id === 'g_เจ้าหนี้การค้าและเจ้าหนี้หมุนเวียนอื่น');
      const clRows = l1.rows.slice(); clRows.splice(apIdx >= 0 ? apIdx + 1 : clRows.length, 0, ...curPortion);
      if (clRows.length) { lRows.push({ c: { A: 'หนี้สินหมุนเวียน' } }, ...clRows); lastBB(clRows); lRows.push(total('รวมหนี้สินหมุนเวียน', 'C', l1.ids, 'tcl', 'bb')); }
      const l2 = secRows('NCL'); const nclRows = [];
      if (used.has(hpG)) { nclRows.push(amtRow('หนี้สินตามสัญญาเช่าซื้อ - สุทธิ', 'B', `=${gSum(hpG, 'E', -1)}-${I('hpcur')}`, `=${gSum(hpG, 'F', -1)}-${I('hpprv')}`, { id: 'hpnc', note: noteRef(GROUP_BY_NAME[hpG]) })); }
      if (used.has(loanG)) { nclRows.unshift(amtRow('เงินกู้ยืมระยะยาวจากสถาบันการเงิน - สุทธิ', 'B', `=${gSum(loanG, 'E', -1)}-${I('loancur')}`, `=${gSum(loanG, 'F', -1)}-${I('loanprv')}`, { id: 'loannc', note: noteRef(GROUP_BY_NAME[loanG]) })); }
      const ncl = [...nclRows, ...l2.rows]; const nclIds = [...nclRows.map(r => r.id), ...l2.ids];
      if (ncl.length) { lRows.push({ c: { A: 'หนี้สินไม่หมุนเวียน' } }, ...ncl); lastBB(ncl); lRows.push(total('รวมหนี้สินไม่หมุนเวียน', 'C', nclIds, 'tncl', 'bb')); }
      lRows.push(total('รวมหนี้สิน', 'A', [clRows.length && 'tcl', ncl.length && 'tncl'].filter(Boolean), 'tl', 'bt bd'));
      blocks.push({ rows: lRows, caption: 'หนี้สินและส่วนของผู้ถือหุ้น', newPage: true });
      // ---- ส่วนของผู้ถือหุ้น
      const eRows = [{ c: { A: 'ส่วนของผู้ถือหุ้น' } }, { c: { B: 'ทุนเรือนหุ้น' } }, { c: { B: '     ทุนจดทะเบียน' } }];
      const parTxt = `IF(${I('par')}=INT(${I('par')}),TEXT(${I('par')},"#,##0"),TEXT(${I('par')},"#,##0.00"))`;
      const shText = k => `="หุ้นสามัญ "&TEXT(${I(k)},"#,##0")&" หุ้น มูลค่าหุ้นละ "&${parTxt}&" บาท"`;
      eRows.push(amtRow(shText('regsh'), 'C', `=${I('regsh')}*${I('par')}`, `=${I('regsh')}*${I('par')}`, { fs: 'bd' }));
      eRows.push({ c: { B: '     ทุนที่ออกและเรียกชำระแล้ว' } });
      const eIds = ['cap'];
      eRows.push(amtRow(shText('paidsh'), 'C', `=${gSum(BY_KIND.cap.name, 'E', -1)}`, `=${gSum(BY_KIND.cap.name, 'F', -1)}`, { id: 'cap' }));
      { const g = BY_KIND.prem; if (used.has(g.name)) { eIds.push('e_prem'); eRows.push(amtRow(g.name, 'B', `=${gSum(g.name, 'E', -1)}`, `=${gSum(g.name, 'F', -1)}`, { id: 'e_prem' })); } }
      if (used.has(BY_KIND.res.name)) {
        // กำไรสะสม: จัดสรรแล้ว - สำรองตามกฎหมาย / ยังไม่ได้จัดสรร (รูปแบบตามประกาศกรมพัฒนาธุรกิจการค้า)
        const g = BY_KIND.res;
        eRows.push({ c: { B: R => `=IF(F${R('re')}<0,"กำไร (ขาดทุน) สะสม","กำไรสะสม")` } });
        eIds.push('e_res'); eRows.push(amtRow('จัดสรรแล้ว - สำรองตามกฎหมาย', 'C', `=${gSum(g.name, 'E', -1)}`, `=${gSum(g.name, 'F', -1)}`, { id: 'e_res' }));
        eIds.push('re');
        eRows.push(amtRow(R => `=IF(F${R('re')}<0,"ยังไม่ได้จัดสรร (ขาดทุนสะสม)","ยังไม่ได้จัดสรร")`, 'C', `=${SCE_RE_CUR}`, `=${SCE_RE_PRV}`, { id: 're', fs: 'bb' }));
      } else {
        eIds.push('re');
        eRows.push(amtRow(R => `=IF(F${R('re')}<0,"ขาดทุนสะสม","กำไรสะสม")`, 'B', `=${SCE_RE_CUR}`, `=${SCE_RE_PRV}`, { id: 're', fs: 'bb' }));
      }
      eRows.push(total('รวมส่วนของผู้ถือหุ้น', 'A', eIds, 'te', 'bt bb'));
      eRows.push(amtRow('รวมหนี้สินและส่วนของผู้ถือหุ้น', 'A', R => `=F${R('tl')}+F${R('te')}`, R => `=H${R('tl')}+H${R('te')}`, { id: 'tle', fs: 'bt bd' }));
      eRows.push({ id: 'diff', c: { J: 'ตรวจสอบ', K: R => `=ROUND(F${R('ta')}-F${R('tle')},2)`, L: R => `=ROUND(H${R('ta')}-H${R('tle')},2)` }, s: { J: 'red', K: 'num red', L: 'num red' } });
      blocks.push({ rows: eRows, caption: 'หนี้สินและส่วนของผู้ถือหุ้น (ต่อ)', newPage: true });
      const spec = stmtSpec(SH.BS, 'งบฐานะการเงิน', dateAt, { blocks });
      const hdr = spec.header;
      spec.header = function (base, h) { hdr.call(this, base, Object.assign({}, h, { title: h.page === 0 ? 'งบฐานะการเงิน' : 'งบฐานะการเงิน (ต่อ)' })); };
      sheets.BS = layout(spec);
    }

    // ===================================================== หมายเหตุ
    {
      const blocks = [];
      const T = (col, text, style) => ({ c: { [col]: text }, s: style ? { [col]: style } : {} });
      // หัวข้อหมายเหตุ: เลขข้อเป็นสูตร (คอลัมน์ M) = เลขก่อนหน้า + 1 → ลบ/เพิ่มหมายเหตุแล้วรันเลขใหม่เอง
      const H = (key, title, suffix) => ({ id: 'h_' + key, c: { A: R => `=M${R('h_' + key)}&".  ${dq(title)}${dq(suffix || '')}"`, M: R => `=1+MAX(M$1:M${R('h_' + key) - 1})`, N: key }, s: { M: 'int' } });
      const Hc = (key, title) => ({ c: { A: R => `=M${R('h_' + key)}&".  ${dq(title)} (ต่อ)"` } });
      const tableHead = () => [
        { c: { I: 'บาท' }, s: { I: 'c bb', J: 'bb', K: 'bb' }, merge: ['I', 'K'] },
        { c: { I: `=${YR}`, K: `=${YR}-1` }, s: { I: 'c bb int', K: 'c bb int' } },
      ];
      const noteList = g => {
        const l = inGroup(g.name).filter(present);
        if (g.kind !== 'hp' && g.kind !== 'loan') return l;
        const deb = a => (nz(a.cur) ? a.cur : a.prv) > 0;
        return [...l.filter(a => !deb(a)), ...l.filter(deb)];
      };
      const acctLines = (g, sign, idp) => {
        let items = noteList(g).map(a => ({ label: null, codes: [a.code], name: a.disp || a.name, accts: [a], val: (c, col) => cSum(c, col, sign) }));
        const outC = RC['from:' + g.name] || [];
        if (outC.length) items = items.filter(it => !outC.includes(it.codes[0]) || it.accts[0].cur > 0.004 || it.accts[0].prv > 0.004)
          .map(it => outC.includes(it.codes[0]) ? Object.assign(it, { val: (c, col) => `MAX(0,${cSum(c, col, 1)})`, nomerge: true }) : it);
        (rcMoved[g.name] || []).forEach(({ a, label }) => items.push({ label: null, codes: [a.code], name: a.disp || a.name, accts: [a], nomerge: true, pre: label, val: (c, col) => `MAX(0,-${cSum(c, col, 1)})` }));
        return mergeSameName(items).map((it, i) => ({ id: idp + i, accts: it.accts || [],
          c: { B: it.pre ? `="${it.pre}"&${cName(it.codes[0]).slice(1)}` : (it.label || cName(it.codes[0])),
            I: '=' + it.codes.map(c => it.val(c, 'E')).join('+'), K: '=' + it.codes.map(c => it.val(c, 'F')).join('+') }, s: { I: 'num', K: 'num' } }));
      };
      const totRow = (label, ids, id, st, col) => ({ id, c: { [col || 'C']: label, I: R => `=${R.sum('I', ids)}`, K: R => `=${R.sum('K', ids)}` }, s: { I: 'num ' + (st || 'bt bd'), K: 'num ' + (st || 'bt bd') } });
      const placeholder = text => T('B', text, 'i grey');

      notes.forEach(n => {
        const k = n.key;
        const start = blocks.length;
        buildNote(n, k);
        // ทุก block ของหมายเหตุข้อนี้: ถ้าต่อขึ้นหน้าใหม่ ให้มีหัวข้อ "N.  ชื่อ (ต่อ)" (+ หัวตารางถ้ามี)
        const title = n.custom ? n.custom.title : (k === 'pol' ? 'สรุปนโยบายการบัญชีที่สำคัญ' : (n.g ? (n.g.kind === 'loan' || n.g.kind === 'hp' ? n.g.name + ' - สุทธิ' : n.g.name) : n.title));
        blocks.slice(start).forEach(b => { b.noteKey = k; b.contRows = [Hc(k, title), ...(b.tableHead || [])]; });
      });
      function buildNote(n, k) {
        if (k === 'gen') {
          blocks.push({ gap: true, rows: [H(k, 'ข้อมูลทั่วไป'),
            T('B', `=${I('company')}&"  ทะเบียนเลขที่  "&${I('regno')}&"  เป็นนิติบุคคลประเภทบริษัทจำกัด"`),
            T('B', `="จดทะเบียนเมื่อวันที่ "&${I('regdate')}&"  สำนักงานตั้งอยู่เลขที่ "&${I('addr1')}`),
            T('B', `=${I('addr2')}`),
            T('B', `=${I('company')}&" ประกอบกิจการ"&${I('business')}`)] });
          return;
        }
        if (k === 'basis') {
          blocks.push({ gap: true, rows: [H(k, 'หลักเกณฑ์ในการจัดทำงบการเงิน'),
            T('B', 'งบการเงินนี้จัดทำขึ้นตามมาตรฐานการบัญชีที่กำหนดในพระราชบัญญัติวิชาชีพบัญชี  พ.ศ. 2547 และตาม'),
            T('B', 'ประกาศสภาวิชาชีพบัญชี  ฉบับที่ 48/2565  เรื่อง มาตรฐานรายงานทางการเงินสำหรับกิจการที่ไม่มีส่วน'),
            T('B', 'ได้เสียสาธารณะ (ปรับปรุง 2565 ) ลงวันที่ 14 พฤศจิกายน 2565 และ แสดงรายการในงบการเงินตามข้อกำหนดใน'),
            T('B', 'ประกาศกรมพัฒนาธุรกิจการค้า เรื่อง กำหนดรายการย่อที่ต้องมีในงบการเงิน พ.ศ. 2566 ลงวันที่ 27 ตุลาคม 2566'),
            T('B', 'ออกตามความในพระราชบัญญัติการบัญชี พ.ศ. 2543 ซึ่งกำหนดให้ถือปฏิบัติกับงบการเงินสำหรับรอบ '),
            T('B', 'ระยะเวลาบัญชีที่เริ่มในหรือหลังวันที่ 1 มกราคม 2567 เป็นต้นไป '),
            T('B', 'งบการเงินนี้ได้จัดทำขึ้นโดยใช้เกณฑ์ราคาทุนเดิมเว้นแต่จะได้เปิดเผยเป็นอย่างอื่นในนโยบายการบัญชี')] });
          return;
        }
        if (k === 'pol') {
          if (!policies.length) { blocks.push({ gap: true, rows: [H(k, 'สรุปนโยบายการบัญชีที่สำคัญ')] }); return; }
          policies.forEach((p, i) => {
            const rows = [];
            if (i === 0) rows.push(H(k, 'สรุปนโยบายการบัญชีที่สำคัญ '));
            // เลขข้อย่อย 3.x = เลขหมายเหตุนโยบาย + ลำดับ (นับจากคอลัมน์ O)
            rows.push({ id: 'p_' + p.key, c: { B: R => `=M${R('h_pol')}&"."&COUNTIF(O$1:O${R('p_' + p.key)},1)`, C: p.title, N: p.key, O: 1 }, s: { B: 'c', C: 'u' } });
            p.lines.forEach(l => rows.push(T('C', l)));
            if (p.extra === 'deptable') ppeCost.forEach(a => {
              if (!INP.has('dep_' + a.code)) return;
              const kk = INP.ref('dep_' + a.code);
              rows.push({ c: { C: cName(a.code), E: `=IF(${kk}="","",${kk})`, F: `=IF(${kk}="","","ปี")` }, s: { E: 'c' } });
            });
            blocks.push({ rows, gap: i === 0 });
          });
          return;
        }
        if (k === 'err') {
          const cell = sheets.SCE.ids.rechg ? `${q(SH.SCE)}!$${reCol}$${sheets.SCE.ids.rechg}` : '0';
          blocks.push({ gap: true, rows: [H(k, 'การแก้ไขข้อผิดพลาดงวดก่อน'),
            T('B', `="ในระหว่างปี "&${YR}&" บริษัทฯ ได้แก้ไขรายการที่บันทึกไม่ถูกต้องในงวดก่อน โดยปรับปรุงกับกำไรสะสม"`),
            T('B', `="สุทธิเป็น"&IF(${cell}<0,"ลดลง","เพิ่มขึ้น")&"จำนวน "&TEXT(ABS(${cell}),"#,##0.00")&" บาท แสดงไว้ในงบการเปลี่ยนแปลงส่วนของผู้ถือหุ้น"`),
            placeholder('[ระบุ: ลักษณะของข้อผิดพลาดแต่ละรายการ เช่น รายได้รับล่วงหน้า งานระหว่างทำ รายได้ค้างรับ และจำนวนเงิน]')] });
          return;
        }
        if (k === 'after') { blocks.push({ gap: true, rows: [H(k, 'เหตุการณ์ภายหลังรอบระยะเวลารายงาน'), placeholder('[ระบุเหตุการณ์ภายหลังวันสิ้นงวด ถ้าไม่มีให้เลือก "ไม่ใช่" ในชีตข้อมูลประกอบ]')] }); return; }
        if (k === 'appr') { blocks.push({ gap: true, rows: [H(k, 'การอนุมัติงบการเงิน'), T('B', `="งบการเงินนี้ได้รับการอนุมัติให้ออกโดยกรรมการของบริษัทฯ เมื่อวันที่ "&${dateOr('repdate')}`)] }); return; }
        if (n.custom) {
          blocks.push({ gap: true, keep: false, rows: [H(k, n.custom.title), ...n.custom.lines.map(l => T('B', l))] });
          return;
        }
        // ---- หมายเหตุรายบัญชี
        const g = n.g; const idp = 'n_' + g.name + '_';
        if (g.kind === 'inv') {
          const sumF = list => list.length ? '=' + list.map(a => cSum(a.code, 'F', 1)).join('+') : 0;
          const lines = [
            { id: idp + 'w', c: { B: 'งานระหว่างทำ', I: `=${I('wipend')}`, K: sumF(wipInv) }, s: { I: 'num', K: 'num' } },
            { id: idp + 'm', c: { B: 'วัสดุอุปกรณ์คงเหลือ', I: `=${I('matend')}`, K: sumF(matInv) }, s: { I: 'num bb', K: 'num bb' } },
          ];
          blocks.push({ gap: true, rows: [H(k, g.name, ' ประกอบด้วย'), ...tableHead(), ...lines, totRow('รวม', lines.map(l => l.id), 'nt_' + g.name)], tableHead: tableHead() });
          return;
        }
        if (g.kind === 'ppe') {
          const pairOf = acc => {
            const key = acc.name.replace(/ค่าเสื่อมราคาสะสม|ค่าตัดจำหน่ายสะสม/g, '').replace(/^[\s-]+/, '').trim();
            return ppeCost.find(c => key && (c.name.includes(key) || key.includes(c.name))) ||
              ppeCost.find(c => c.code.slice(0, 3) === acc.code.slice(0, 3) && c.code.slice(-2) === acc.code.slice(-2));
          };
          const pairs = new Map(); ppeAccum.forEach(a => { const c = pairOf(a); if (c && !pairs.has(c.code)) pairs.set(c.code, a); });
          const head = (label, c2) => ({ c: { B: label, E: 'ยอดต้นปี', G: c2, I: 'จำหน่าย', K: 'ยอดปลายปี' }, s: { B: 'u', E: 'c bt bb', G: 'c bt bb', I: 'c bt bb', K: 'c bt bb' } });
          const tot = (id, ids, cols, st) => ({ id, c: Object.assign({ C: 'รวม' }, Object.fromEntries(cols.map(cl => [cl, R => `=${R.sum(cl, ids)}`]))), s: Object.fromEntries(cols.map(cl => [cl, 'num ' + st])) });
          const rows1 = [H(k, g.name, '   ประกอบด้วย'), { c: { E: 'บาท' }, s: { E: 'c bb', F: 'bb', G: 'bb', H: 'bb', I: 'bb', J: 'bb', K: 'bb' }, merge: ['E', 'K'] }, head('ราคาทุน', 'ซื้อ')];
          const cIds = [];
          ppeCost.forEach((a, i) => {
            const id = 'pc' + i; cIds.push(id);
            rows1.push({ id, c: { B: cName(a.code), E: `=${cSum(a.code, 'F', 1)}`, I: `=${cSum(a.code, 'H', 1)}`, K: `=${cSum(a.code, 'E', 1)}`, G: R => `=K${R(id)}-E${R(id)}+I${R(id)}` }, s: { E: 'num', G: 'num', I: 'num', K: 'num' } });
          });
          rows1.push(tot('pct', cIds, ['E', 'G', 'I', 'K'], 'bt bb'));
          blocks.push({ gap: true, rows: rows1 });
          if (ppeAccum.length) {
            const rows2 = [head('ค่าเสื่อมราคาสะสม', 'ค่าเสื่อมราคา')];
            const dIds = [];
            const order = [...ppeCost.filter(c => pairs.has(c.code)).map(c => [pairs.get(c.code), c]), ...ppeAccum.filter(a => ![...pairs.values()].includes(a)).map(a => [a, null])];
            order.forEach(([a, c], i) => {
              const id = 'pd' + i; dIds.push(id);
              rows2.push({ id, c: { B: c ? cName(c.code) : cName(a.code), E: `=${cSum(a.code, 'F', -1)}`, I: `=${cSum(a.code, 'G', 1)}`, K: `=${cSum(a.code, 'E', -1)}`, G: R => `=K${R(id)}-E${R(id)}+I${R(id)}` }, s: { E: 'num', G: 'num', I: 'num', K: 'num' } });
            });
            rows2.push(tot('pdt', dIds, ['E', 'G', 'I', 'K'], 'bt bb'));
            rows2.push({ c: {} });
            rows2.push({ c: { B: 'ราคาตามบัญชี', E: 'ยอดต้นปี', K: 'ยอดปลายปี' }, s: { B: 'u', E: 'c bt bb', K: 'c bt bb' } });
            const nIds = [];
            ppeCost.forEach((c, i) => {
              const id = 'pn' + i; nIds.push(id); const a = pairs.get(c.code);
              const di = a ? order.findIndex(o => o[0] === a) : -1;
              rows2.push({ id, c: { B: cName(c.code), E: R => `=E${R('pc' + i)}` + (di >= 0 ? `-E${R('pd' + di)}` : ''), K: R => `=K${R('pc' + i)}` + (di >= 0 ? `-K${R('pd' + di)}` : '') }, s: { E: 'num', K: 'num' } });
            });
            order.forEach(([a, c], i) => {
              if (c) return; const id = 'pnx' + i; nIds.push(id);
              rows2.push({ id, c: { B: `="หัก  "&${cName(a.code).slice(1)}`, E: R => `=-E${R('pd' + i)}`, K: R => `=-K${R('pd' + i)}` }, s: { E: 'num', K: 'num' } });
            });
            rows2.push(tot('ppe_nbv', nIds, ['E', 'K'], 'bt bd'));
            blocks.push({ gap: true, rows: rows2 });
          } else rows1[rows1.length - 1].id = 'ppe_nbv';
          return;
        }
        if (g.kind === 'loan' || g.kind === 'hp') {
          const lines = acctLines(g, -1, idp);
          lines.forEach(l => { const a = l.accts[0]; if (l.accts.length === 1 && a && (a.cur > 0 || (!nz(a.cur) && a.prv > 0))) l.c.B = `="หัก  "&${String(l.c.B).replace(/^=/, '')}`; });
          if (lines.length) addStyle(lines[lines.length - 1], ['I', 'K'], 'bb');
          const isHp = g.kind === 'hp';
          blocks.push({ gap: true, rows: [H(k, g.name + ' - สุทธิ', ' ประกอบด้วย'), ...tableHead(), ...lines,
            totRow(isHp ? 'สุทธิ' : 'รวม', lines.map(l => l.id), 'nt_' + g.name, ' '),
            { id: 'ncur_' + g.name, c: { B: 'หัก  ส่วนที่ถึงกำหนดชำระภายในหนึ่งปี', I: `=${I(isHp ? 'hpcur' : 'loancur')}`, K: `=${I(isHp ? 'hpprv' : 'loanprv')}` }, s: { I: 'num bb', K: 'num bb' } },
            { c: { B: isHp ? 'หนี้สินตามสัญญาเช่าซื้อ - สุทธิจากส่วนที่ถึงกำหนดชำระภายในหนึ่งปี' : 'เงินกู้ยืมระยะยาวจากสถาบันการเงิน - สุทธิ', I: R => `=I${R('nt_' + g.name)}-I${R('ncur_' + g.name)}`, K: R => `=K${R('nt_' + g.name)}-K${R('ncur_' + g.name)}` }, s: { I: 'num bd', K: 'num bd' } },
            placeholder(isHp ? '[ระบุ: ผู้ให้เช่าซื้อ ทรัพย์สิน จำนวนงวด ค่างวด และงวดคงเหลือ]' : '[ระบุ: ผู้ให้กู้ วงเงิน อัตราดอกเบี้ย การผ่อนชำระ หลักประกัน/ผู้ค้ำประกัน]')], tableHead: tableHead() });
          return;
        }
        const lines = acctLines(g, g.sign, idp);
        if (lines.length) addStyle(lines[lines.length - 1], ['I', 'K'], 'bb');
        const rows = [H(k, g.name, ' ประกอบด้วย'), ...tableHead(), ...lines, totRow('รวม', lines.map(l => l.id), 'nt_' + g.name)];
        if (g.kind === 'rel') rows.push(placeholder('[ระบุ: ผู้ให้กู้ การทำสัญญา อัตราดอกเบี้ย และกำหนดชำระ]'));
        if (/เงินเบิกเกินบัญชี/.test(g.name)) rows.push(placeholder('[ระบุ: ธนาคาร วงเงิน อัตราดอกเบี้ย และหลักประกัน]'));
        blocks.push({ gap: true, rows, tableHead: tableHead() });
      }
      const spec = {
        name: SH.NT, title: 'หมายเหตุประกอบงบการเงิน', blocks, pageRows: 34, contentStart: 6, contentEnd: 30, font: STMT_FONT,
        widths: { A: 2.6, B: 4.4, C: 4.1, D: 25.1, E: 15.5, F: 4.4, G: 15, H: 1.7, I: 16, J: 1.7, K: 16, L: 2, M: 6, N: 20, O: 4 }, printCols: 'K', hiddenCols: ['M', 'N', 'O'],
        header: (base, h) => titleRows(h.put, h.merges, base, 'K', [companyF, h.page === 0 ? 'หมายเหตุประกอบงบการเงิน' : 'หมายเหตุประกอบงบการเงิน ( ต่อ )', `="วันที่  "&${I('pend')}&"  "&${YR}`]),
        footer: (base, f) => sig(f.put, f.merges, base, 'K', 32),
      };
      sheets.NT = layout(spec);
    }

    // ===================================================== ภาษี
    {
      const rows = [];
      rows.push({ id: 'pbt', c: { A: 'กำไร (ขาดทุน) สุทธิทางบัญชีก่อนภาษีเงินได้', K: `=${PLR('F', 'pbt')}` }, s: { K: 'num' } });
      const addIds = [];
      // ---- รายการบวกกลับ / หักเพิ่ม ที่หาได้จากชื่อบัญชี (ตามประมวลรัษฎากร ม.65 ตรี และกฎหมายที่เกี่ยวข้อง)
      const EXP_G = ['ค่าใช้จ่ายในการบริหาร', 'ค่าใช้จ่ายในการขาย', 'ต้นทุนขาย', 'ต้นทุนทางการเงิน'];
      const expA = accounts.filter(a => EXP_G.includes(a.group) && present(a));
      const pick = re => expA.filter(a => re.test(a.name));
      const sumOf = list => list.map(a => cSum(a.code, 'E', 1)).join('+');
      const taken = new Set();
      const take = re => { const l = pick(re).filter(a => !taken.has(a.code)); l.forEach(a => taken.add(a.code)); return l; };
      const TREV = PLR('F', 'trev');
      const PAID = `(${gSum(BY_KIND.cap.name, 'E', -1)})`;
      const adds = [];
      const ent = take(/ค่ารับรอง/);
      if (ent.length) adds.push(['ค่ารับรองส่วนที่เกิน 0.3% ของรายได้หรือทุนที่ชำระแล้ว (ไม่เกิน 10 ล้านบาท)', `=MAX(0,(${sumOf(ent)})-MIN(10000000,0.003*MAX(${TREV},${PAID})))`]);
      const don = take(/บริจาค/);
      if (don.length) adds.push(['เงินบริจาคส่วนที่เกิน 2% ของกำไรสุทธิ', R => `=(${sumOf(don)})-MIN(${sumOf(don)},MAX(0,0.02*(K${R('pbt')}+${sumOf(don)})))`]);
      [[/ภาษีซื้อไม่ขอคืน|ภาษีซื้อต้องห้าม/, null], [/เบี้ยปรับ|เงินเพิ่ม/, null], [/ค่าปรับ/, null], [/ต้องห้าม/, null], [/ภาษีเงินได้นิติบุคคล/, null],
        [/ภาษี.*ออกให้|ออกภาษีแทน/, null], [/ส่วนตัวกรรมการ|ส่วนตัวผู้ถือหุ้น/, null],
        [/ค่าใช้จ่ายผลประโยชน์พนักงาน|ประมาณการผลประโยชน์พนักงาน/, 'ค่าใช้จ่ายผลประโยชน์พนักงาน (ประมาณการที่ยังไม่ได้จ่ายจริง)'],
        [/หนี้สูญ|หนี้สงสัยจะสูญ/, 'หนี้สูญ / หนี้สงสัยจะสูญ (ที่ไม่เข้าเงื่อนไขกฎกระทรวง ฉ.186)']].forEach(([re, label]) => {
        take(re).forEach(a => adds.push([label && pick(re).length > 1 ? label : (label || cName(a.code)), `=${cSum(a.code, 'E', 1)}`]));
      });
      adds.forEach(([label, f], i) => { const id = 'ta' + i; addIds.push(id); rows.push({ id, c: { A: i === 0 ? 'บวก' : '', B: label, I: f }, s: { A: 'u', I: 'num' } }); });
      for (let i = 1; i <= 4; i++) { const id = 'tx' + i; addIds.push(id); rows.push({ id, c: { A: !adds.length && i === 1 ? 'บวก' : '', B: `=IF(${INP.refD('taxadd' + i)}="","รายการอื่น (ระบุในชีตข้อมูลประกอบ)",${INP.refD('taxadd' + i)})`, I: `=${I('taxadd' + i)}` }, s: { A: 'u', I: 'num' } }); }
      const la = rows[rows.length - 1]; la.s.I = 'num bb'; la.c.K = R => `=${R.sum('I', addIds)}`; la.s.K = 'num bb';
      const lessIds = [];
      const less = [];
      const dis = pick(/ผู้พิการ|คนพิการ/); if (dis.length) less.push(['ค่าจ้างคนพิการ (หักเพิ่มอีกร้อยละ 100)', `=${sumOf(dis)}`]);
      const old = pick(/ผู้สูงอายุ/); if (old.length) less.push(['ค่าจ้างผู้สูงอายุ (หักเพิ่มอีกร้อยละ 100 — ตรวจเงื่อนไข)', `=${sumOf(old)}`]);
      const trn = pick(/อบรม|สัมมนา|ฝึกอบรม/); if (trn.length) less.push(['ค่าอบรมสัมมนาพนักงาน (หักเพิ่มอีกร้อยละ 100 — ตรวจเงื่อนไข)', `=${sumOf(trn)}`]);
      less.forEach(([label, f], i) => { const id = 'td' + i; lessIds.push(id); rows.push({ id, c: { A: i === 0 ? 'หัก' : '', B: label, I: f }, s: { A: 'u', I: 'num' } }); });
      for (let i = 1; i <= 2; i++) { const id = 'tl' + i; lessIds.push(id); rows.push({ id, c: { A: !less.length && i === 1 ? 'หัก' : '', B: `=IF(${INP.refD('taxless' + i)}="","รายการอื่น (ระบุในชีตข้อมูลประกอบ)",${INP.refD('taxless' + i)})`, I: `=${I('taxless' + i)}` }, s: { A: 'u', I: 'num' } }); }
      const ll = rows[rows.length - 1]; ll.s.I = 'num bb'; ll.c.K = R => `=-${R.sum('I', lessIds)}`; ll.s.K = 'num bb';
      rows.push({ id: 'tp', c: { A: 'กำไร (ขาดทุน) สุทธิทางภาษี', K: R => `=K${R('pbt')}+K${R('tx4')}+K${R('tl2')}` }, s: { K: 'num' } });
      rows.push({ id: 'tlcf', c: { B: 'หัก  ขาดทุนสุทธิยกมาไม่เกิน 5 ปี', K: R => `=-MIN(${I('taxloss')},MAX(K${R('tp')},0))` }, s: { K: 'num bb' } });
      rows.push({ id: 'tb', c: { A: 'กำไรสุทธิที่ต้องเสียภาษี', K: R => `=MAX(K${R('tp')}+K${R('tlcf')},0)` }, s: { K: 'num bt bd' } });
      rows.push({ c: {} });
      rows.push({ id: 'tc', c: { A: `="ภาษีเงินได้นิติบุคคล ("&IF(${I('sme')}="ใช่","อัตรา SME: 300,000 แรกยกเว้น / ถึง 3 ล้าน 15% / ส่วนเกิน 20%","อัตรา 20%")&")"`, K: R => `=ROUND(IF(${I('sme')}="ใช่",MAX(0,MIN(K${R('tb')},3000000)-300000)*15%+MAX(0,K${R('tb')}-3000000)*20%,K${R('tb')}*20%),2)` }, s: { K: 'num bt bd' } });
      rows.push({ id: 'tbk', c: { A: 'ค่าใช้จ่ายภาษีเงินได้ที่บันทึกในงบกำไรขาดทุน', K: `=${PLR('F', 'tax')}` }, s: { K: 'num' } });
      rows.push({ id: 'tdf', c: { A: 'ผลต่าง (ภาษีที่ยังไม่ได้บันทึก) — ถ้าไม่เป็นศูนย์ให้ลงรายการปรับปรุง', K: R => `=K${R('tc')}-K${R('tbk')}` }, s: { A: 'red', K: 'num red bt' } });
      const sp = schedSpec(SH.TAX, 'รายละเอียดการคำนวณภาษีเงินได้', [{ rows }], 'K');
      sp.widths = { A: 7.4, B: 4.1, C: 9.1, D: 9.1, E: 9.1, F: 9.1, G: 9.1, H: 8.4, I: 16, J: 3, K: 16 };
      sheets.TAX = layout(sp);
    }

    // ===================================================== ตรวจสอบ
    const checks = [];
    const chk = (label, f) => checks.push([label, f]);
    const BSR = (col, id) => `${q(SH.BS)}!$${col}$${sheets.BS.ids[id]}`;
    chk('งบทดลอง + รายการปรับปรุง ปีนี้ เดบิต = เครดิต', `=ROUND(SUM(${M}!E:E),2)`);
    chk('งบทดลอง + รายการปรับปรุง ปีก่อน เดบิต = เครดิต', `=ROUND(SUM(${M}!F:F),2)`);
    chk('รายการปรับปรุง (AJE) เดบิต = เครดิต', `=ROUND(${A_}!D2-${A_}!E2,2)+ROUND(${A_}!F2-${A_}!G2,2)`);
    chk('จำนวนบัญชีที่ยังไม่มี Group (เฉพาะที่มียอด)', `=SUMPRODUCT((${M}!$A$2:$A$5000<>"")*(${M}!$C$2:$C$5000="")*((ABS(N(+${M}!$E$2:$E$5000))+ABS(N(+${M}!$F$2:$F$5000)))>0.004))`);
    chk('งบฐานะการเงินปีนี้: สินทรัพย์ = หนี้สิน + ส่วนของผู้ถือหุ้น', `=${BSR('K', 'diff')}`);
    chk('งบฐานะการเงินปีก่อน: สินทรัพย์ = หนี้สิน + ส่วนของผู้ถือหุ้น', `=${BSR('L', 'diff')}`);
    chk('ต้นทุนขายตามรายละเอียด = บัญชีหมวดต้นทุนขาย ± ผลต่างสินค้าคงเหลือ', `=ROUND(${COGS_REF}-(${gSum('ต้นทุนขาย', 'E', 1)}` + (used.has(invG) ? `+${gSum(invG, 'E', 1)}-${I('invend')}` : '') + `),2)`);
    chk('รายละเอียดค่าใช้จ่ายในการขาย = บัญชีในกลุ่ม', `=ROUND(${SELL_REF}-${gSum('ค่าใช้จ่ายในการขาย', 'E', 1)},2)`);
    chk('รายละเอียดค่าใช้จ่ายในการบริหาร = บัญชีในกลุ่ม', `=ROUND(${ADM_REF}-${gSum('ค่าใช้จ่ายในการบริหาร', 'E', 1)},2)`);
    chk('กำไรสะสมต้นปี (งบการเปลี่ยนแปลง) = ยอดยกมาตาม TB', `=ROUND(${SCE_RE_PRV}-${gSum(BY_KIND.re.name, 'F', -1)},2)`);
    // ตรวจยอดยกมากับงบปีก่อนที่ตรวจแล้ว (แบบที่ผู้ทำบัญชีทำทุกปี)
    chk('ยอดยกมา: รวมสินทรัพย์ปีก่อน = งบปีก่อนที่ตรวจแล้ว', `=IF(${I('py_ta')}="",0,ROUND(${BSR('H', 'ta')}-${I('py_ta')},2))`);
    chk('ยอดยกมา: รวมหนี้สินปีก่อน = งบปีก่อนที่ตรวจแล้ว', `=IF(${I('py_tl')}="",0,ROUND(${BSR('H', 'tl')}-${I('py_tl')},2))`);
    chk('ยอดยกมา: กำไรสะสมปีก่อน = งบปีก่อนที่ตรวจแล้ว', `=IF(${I('py_re')}="",0,ROUND(${SCE_RE_PRV}-${I('py_re')},2))`);
    notes.filter(n => n.g).forEach(n => {
      const g = n.g; const lbl = `="หมายเหตุ "&${noteNoF(n.key)}&" ${dq(g.name)} = งบฐานะการเงิน"`;
      if (g.kind === 'ppe') chk(lbl, `=ROUND(${NT_}!$K$${sheets.NT.ids.ppe_nbv}-${gSum(g.name, 'E', 1)},2)`);
      else if (g.kind === 'inv') chk(lbl, `=ROUND(${NT_}!$I$${sheets.NT.ids['nt_' + g.name]}-${I('invend')},2)`);
      else chk(lbl, `=ROUND(${NT_}!$I$${sheets.NT.ids['nt_' + g.name]}-${gSum(g.name, 'E', g.kind === 'loan' || g.kind === 'hp' ? -1 : g.sign)},2)`);
    });
    chk('ภาษีเงินได้ตามการคำนวณ = ที่บันทึกในงบ (ถ้าไม่ผ่าน ให้ลงรายการปรับปรุง)', `=${q(SH.TAX)}!$K$${sheets.TAX.ids.tdf}`);
    const ckRows = [['ตรวจสอบความถูกต้อง', '', ''], ['', '', ''], ['รายการตรวจ', 'ผลต่าง / จำนวน', 'สถานะ']];
    checks.forEach(([l, f]) => { const r = ckRows.length + 1; ckRows.push([l, f, `=IF(ROUND(B${r},2)=0,"✔ ผ่าน","✘ ตรวจ")`]); });
    ckRows.push(['', '', ''], ['ข้อสังเกตจากยอดคงเหลือ (ควรตรวจ / พิจารณาจัดประเภทใหม่)', '', '']);
    const warns = []; const seenBase = new Set();
    accounts.forEach(a => {
      const g = GROUP_BY_NAME[a.group];
      if (!g || !BS_SECS.includes(g.sec) || g.sec === 'EQ') return;
      if (/ค่าเสื่อมราคาสะสม|ค่าตัดจำหน่ายสะสม|ค่าเผื่อ|ดอกเบี้ย.*รอตัด/.test(a.name)) return;
      const rcTo = Object.keys(RC).find(k => k.startsWith('to:') && RC[k].includes(a.code));
      if (rcTo) { if (a.cur < -0.005) warns.push([`• ${a.code} ${a.name}: ยอดเครดิต — แสดงเป็น "${rcTo.slice(3)}" ให้อัตโนมัติ ไม่หักกลบกับบัญชีอื่น`, Math.round(a.cur * 100) / 100, '']); return; }
      // ดูยอดรวมของรหัสหลัก (รวมบัญชีย่อยรายตัว) ไม่เตือนทีละรายการ · กลุ่มที่ย้ายยอดติดลบให้แล้ว (เงินฝาก→OD) ไม่ต้องเตือนซ้ำ
      if (RC['from:' + a.group]) return;
      if (accounts.some(x => x !== a && baseCode(x.code) === baseCode(a.code) && x.group === a.group)) {
        const b = baseCode(a.code); if (seenBase.has(b)) return; seenBase.add(b);
        const tot = accounts.filter(x => baseCode(x.code) === b && x.group === a.group).reduce((t, x) => t + x.cur, 0);
        if ((g.sign > 0 && tot < -0.005) || (g.sign < 0 && tot > 0.005)) warns.push([`• ${b} ${mainName(a.name)} (รวมบัญชีย่อย) → ${a.group}: ยอด${tot > 0 ? 'เดบิต' : 'เครดิต'}ผิดด้าน`, Math.round(tot * 100) / 100, '']);
        return;
      }
      if ((g.sign > 0 && a.cur < -0.005) || (g.sign < 0 && a.cur > 0.005))
        warns.push([`• ${a.code} ${a.name} → ${a.group}: ยอด${a.cur > 0 ? 'เดบิต' : 'เครดิต'}ผิดด้าน — แยกแสดงด้วยรายการปรับปรุง หรือเปลี่ยน Group`, Math.round(a.cur * 100) / 100, '']);
    });
    if (periodic && used.has(invG)) warns.push(['• สินค้าคงเหลือไม่มีการเคลื่อนไหวระหว่างปี (ระบบสิ้นงวด) — กรอกยอดตรวจนับปลายปีในชีตข้อมูลประกอบ', '', '']);
    if (used.has(loanG) || used.has(hpG)) warns.push(['• กรอกส่วนที่ถึงกำหนดชำระภายในหนึ่งปีของเงินกู้/เช่าซื้อ ในชีตข้อมูลประกอบ', '', '']);
    // ---- เรื่องที่ต้องใช้ดุลยพินิจตาม TFRS for NPAEs (ระบบตัดสินแทนไม่ได้ ให้คนตอบ)
    const fd = accounts.filter(a => present(a) && /ฝากประจำ/.test(a.name) && GROUP_BY_NAME[a.group] && GROUP_BY_NAME[a.group].sec === 'CA');
    if (fd.length) warns.push(['• เงินฝากประจำ — ถ้าติดภาระค้ำประกัน (เช่น ค้ำหนังสือค้ำประกัน/วงเงิน OD) ให้เปลี่ยน Group เป็นสินทรัพย์ไม่หมุนเวียนอื่น และเปิดเผยในหมายเหตุ', Math.round(fd.reduce((t, a) => t + a.cur, 0) * 100) / 100, '']);
    const ar = accounts.filter(a => a.group === 'ลูกหนี้การค้าและลูกหนี้หมุนเวียนอื่น' && /ลูกหนี้การค้า/.test(a.name)).reduce((t, a) => t + a.cur, 0);
    if (ar > 0.004 && !accounts.some(a => present(a) && /ค่าเผื่อ.*สงสัย|ค่าเผื่อ.*สูญ|ค่าเผื่อผลขาดทุนด้านเครดิต/.test(a.name)))
      warns.push(['• ลูกหนี้การค้า — ทบทวนอายุลูกหนี้: ที่คาดว่าจะเก็บไม่ได้ตั้งค่าเผื่อหนี้สงสัยจะสูญ / ที่จะเก็บได้เกิน 1 ปี ย้ายไปลูกหนี้ไม่หมุนเวียน', Math.round(ar * 100) / 100, '']);
    const funcSal = accounts.filter(a => present(a) && /เงินเดือน|ค่าแรง|ค่าจ้าง/.test(a.name) && /ผลิต|ติดตั้ง|ประเมินราคา|หน้างาน|โครงการ|ก่อสร้าง|สนับสนุน/.test(a.name) && a.group !== 'ต้นทุนขาย');
    if (funcSal.length) warns.push([`• เงินเดือนตามหน้าที่งาน (${funcSal.slice(0, 3).map(a => a.name).join(', ')}${funcSal.length > 3 ? ' …' : ''}) — ถ้าเป็นงานที่ก่อให้เกิดรายได้ ควรอยู่ในต้นทุน (เปลี่ยน Group ใน Mapping)`, '', '']);
    {
      const pyRe = parseFloat(oldVal('py_re'));
      const reA = inGroup(BY_KIND.re.name); const reOpen = -reA.reduce((t, a) => t + a.prv, 0), reNow = -reA.reduce((t, a) => t + a.cur, 0);
      if (isFinite(pyRe) && Math.abs(reOpen - pyRe) > 1) {
        const d = Math.round((pyRe - reOpen) * 100) / 100;
        warns.push([Math.abs(reNow - pyRe) < 1
          ? `• กำไรสะสมใน TB มีรายการ ${d.toLocaleString('en-US', { minimumFractionDigits: 2 })} บาทที่บันทึกในปีนี้ แต่เป็นรายการปรับปรุงของปีก่อน (งบปีก่อนที่ตรวจแล้วรวมไว้แล้ว) — ลงในชีตรายการปรับปรุงช่อง "ปีก่อน" (กำไรสะสม คู่กับบัญชีที่เกี่ยวข้อง) เพื่อให้ยอดยกมาตรงงบปีก่อน และไม่แสดงเป็นรายการของปีนี้`
          : `• ยอดยกมากำไรสะสมตาม TB ต่างจากงบปีก่อนที่ตรวจแล้ว ${d.toLocaleString('en-US', { minimumFractionDigits: 2 })} บาท — ลูกค้าอาจยังไม่ได้ลงรายการปรับปรุงของผู้สอบบัญชีปีก่อน`, d, '']);
      }
    }
    const emp = inGroup('ภาระผูกพันผลประโยชน์พนักงาน').filter(present);
    if (emp.length && !emp.some(a => nz(a.cur - a.prv))) warns.push(['• ภาระผูกพันผลประโยชน์พนักงานยังเท่ากับปีก่อน — ยังไม่ได้บันทึกประมาณการของปีนี้ (Dr ค่าใช้จ่ายผลประโยชน์พนักงาน / Cr ภาระผูกพันฯ)', '', '']);
    if (!accounts.some(a => /สอบบัญชี/.test(a.name) && a.cur > 0.004 && ['ค่าใช้จ่ายในการบริหาร', 'ค่าใช้จ่ายในการขาย'].includes(a.group)))
      warns.push(['• ยังไม่มีค่าสอบบัญชีของปีนี้ — ตั้งค้างจ่าย (Dr ค่าสอบบัญชี / Cr ค่าสอบบัญชีค้างจ่าย)', '', '']);
    if (biz === 'รับเหมาก่อสร้าง') warns.push(['• รับเหมาก่อสร้าง — ตรวจรายได้ตามขั้นความสำเร็จของแต่ละโครงการ: งานที่ทำแล้วยังไม่วางบิล = รายได้ค้างรับ / วางบิลเกินงานที่ทำ = รายได้รับล่วงหน้า และกรอกยอดวัสดุ/งานระหว่างทำปลายปี', '', '']);
    if (accounts.some(a => a.group === 'ภาระผูกพันผลประโยชน์พนักงาน' && present(a))) warns.push(['• ภาระผูกพันผลประโยชน์พนักงาน — ส่วนที่คาดว่าจะจ่ายภายใน 1 ปี ให้แสดงเป็นหนี้สินหมุนเวียน', '', '']);
    if (!oldVal('director') || !oldVal('regno')) warns.push(['• กรอกข้อมูลกิจการและชื่อกรรมการ (หรืออัปโหลดหนังสือรับรองในแผง Add-in) แล้วแก้ข้อความ [ระบุ…] ในหมายเหตุ', '', '']);
    ckRows.push(...warns);
    sheets.CK = { name: SH.CK, table: ckRows, widths: { A: 90, B: 18, C: 12 } };
    sheets.INP = { name: SH.INP, table: INP.rows, widths: { A: 14, B: 58, C: 30, D: 60 }, inputCol: 'C' };
    return { sheets, noteChoices: notes.map(n => n.custom ? n.custom.title : (n.g && (n.g.kind === 'loan' || n.g.kind === 'hp') ? n.g.name + ' - สุทธิ' : n.title)), notes: notes.map(n => n.key), policies: policies.map(p => p.key), periodic, used: [...used], twoSigners: two };
  }

  // ================================================================ Company profile (AI)
  function profilePrompt() {
    return [
      'เอกสารนี้คือหนังสือรับรองบริษัท (Company profile / หนังสือรับรองการจดทะเบียนนิติบุคคล) ของประเทศไทย',
      'ดึงข้อมูลแล้วตอบเป็น JSON object เท่านั้น ไม่มีข้อความอื่น ใช้คีย์ต่อไปนี้ (ไม่พบให้ใส่ ""):',
      '{"company":"ชื่อนิติบุคคลภาษาไทยเต็ม เช่น บริษัท ตัวอย่าง จำกัด","regno":"เลขทะเบียน 13 หลัก","regdate":"วันที่จดทะเบียน รูปแบบ 21 กุมภาพันธ์ 2535",',
      '"addr1":"ที่อยู่สำนักงานใหญ่ส่วนแรก (เลขที่ ซอย ถนน)","addr2":"ที่อยู่ส่วนที่เหลือ (แขวง/ตำบล เขต/อำเภอ จังหวัด รหัสไปรษณีย์)",',
      '"business":"วัตถุประสงค์/ประเภทธุรกิจหลักแบบสั้น 1 ประโยค ไม่ต้องขึ้นต้นด้วยคำว่าประกอบกิจการ",',
      '"directors":["ชื่อกรรมการแต่ละคนพร้อมคำนำหน้า เช่น นายสุนทร ชุโนทัยสวัสดิ์"],"signing":"ข้อความกรรมการผู้มีอำนาจลงชื่อ",',
      '"capital":"ทุนจดทะเบียน (ตัวเลขบาท ไม่มีจุลภาค)","shares":"จำนวนหุ้น (ตัวเลข)","par":"มูลค่าหุ้นละ (ตัวเลข)"}',
    ].join('\n');
  }
  function parseProfile(text) {
    const m = String(text).match(/\{[\s\S]*\}/);
    if (!m) throw new Error('AI ไม่ได้ตอบเป็น JSON');
    const o = JSON.parse(m[0]);
    const n = v => { const x = parseFloat(String(v ?? '').replace(/[^\d.]/g, '')); return isFinite(x) ? x : ''; };
    return {
      company: String(o.company || '').trim(), regno: String(o.regno || '').replace(/\s/g, ''), regdate: String(o.regdate || '').trim(),
      addr1: String(o.addr1 || '').trim(), addr2: String(o.addr2 || '').trim(), business: String(o.business || '').trim(),
      directors: Array.isArray(o.directors) ? o.directors.map(s => String(s).trim()).filter(Boolean) : [], signing: String(o.signing || '').trim(),
      capital: n(o.capital), shares: n(o.shares), par: n(o.par),
    };
  }

  const INPUT_TEXT_KEYS = ['company', 'regno', 'regdate', 'addr1', 'addr2', 'business', 'director', 'director2', 'dirtitle', 'pend', 'pbegin', 'repdate', 'meetno', 'agmdate', 'biztype', 'relbl'];
  const api = {
    GROUPS, GROUP_BY_NAME, BY_KIND, SH, OUTPUT_ORDER, AJE_FIRST, AJE_LAST, CN_FIRST, NUMFMT, PCTFMT,
    mainCode, colLetter, colNum, readAccounts, mergeAje, detectLayout, detectMeta, ruleGroup, aiPrompt, parseAi,
    mappingTable, ajeTemplate, customNotesTemplate, parseCustomNotes, buildWorkbook, profilePrompt, parseProfile, INPUT_TEXT_KEYS,
  };
  if (typeof module !== 'undefined' && module.exports) module.exports = api; else root.FSCore = api;
})(this);
