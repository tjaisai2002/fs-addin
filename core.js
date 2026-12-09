/* core.js — ตรรกะล้วน (ไม่แตะ Excel) ใช้ได้ทั้งในเบราว์เซอร์และ Node สำหรับทดสอบ */
(function (root) {
  'use strict';

  // ---------------------------------------------------------------- Groups
  // st: BS/PL · sec: หมวดในงบ · sign: +1 = แสดงยอดเดบิตเป็นบวก, -1 = แสดงยอดเครดิตเป็นบวก
  const GROUPS = [
    { name: 'เงินสดและรายการเทียบเท่าเงินสด', st: 'BS', sec: 'CA', sign: 1 },
    { name: 'เงินลงทุนระยะสั้น', st: 'BS', sec: 'CA', sign: 1 },
    { name: 'ลูกหนี้การค้าและลูกหนี้อื่น', st: 'BS', sec: 'CA', sign: 1 },
    { name: 'สินค้าคงเหลือ', st: 'BS', sec: 'CA', sign: 1 },
    { name: 'สินทรัพย์หมุนเวียนอื่น', st: 'BS', sec: 'CA', sign: 1 },
    { name: 'เงินให้กู้ยืมระยะยาวแก่บุคคลที่เกี่ยวข้องกัน', st: 'BS', sec: 'NCA', sign: 1 },
    { name: 'ที่ดิน อาคารและอุปกรณ์ - สุทธิ', st: 'BS', sec: 'NCA', sign: 1 },
    { name: 'สินทรัพย์ไม่มีตัวตน - สุทธิ', st: 'BS', sec: 'NCA', sign: 1 },
    { name: 'สินทรัพย์ไม่หมุนเวียนอื่น', st: 'BS', sec: 'NCA', sign: 1 },
    { name: 'เงินเบิกเกินบัญชีและเงินกู้ยืมระยะสั้นจากสถาบันการเงิน', st: 'BS', sec: 'CL', sign: -1 },
    { name: 'เจ้าหนี้การค้าและเจ้าหนี้อื่น', st: 'BS', sec: 'CL', sign: -1 },
    { name: 'เงินกู้ยืมระยะสั้นจากกรรมการและบุคคลที่เกี่ยวข้องกัน', st: 'BS', sec: 'CL', sign: -1 },
    { name: 'ภาษีเงินได้ค้างจ่าย', st: 'BS', sec: 'CL', sign: -1 },
    { name: 'หนี้สินหมุนเวียนอื่น', st: 'BS', sec: 'CL', sign: -1 },
    { name: 'เงินกู้ยืมระยะยาว', st: 'BS', sec: 'NCL', sign: -1 },
    { name: 'เงินกู้ยืมระยะยาวจากกรรมการและบุคคลที่เกี่ยวข้องกัน', st: 'BS', sec: 'NCL', sign: -1 },
    { name: 'หนี้สินไม่หมุนเวียนอื่น', st: 'BS', sec: 'NCL', sign: -1 },
    { name: 'ทุนที่ออกและชำระแล้ว', st: 'BS', sec: 'EQ', sign: -1 },
    { name: 'ส่วนเกินมูลค่าหุ้น', st: 'BS', sec: 'EQ', sign: -1 },
    { name: 'สำรองตามกฎหมาย', st: 'BS', sec: 'EQ', sign: -1 },
    { name: 'กำไร(ขาดทุน)สะสม - ยกมา', st: 'BS', sec: 'EQ', sign: -1 },
    { name: 'รายได้จากการขายและบริการ', st: 'PL', sec: 'REV', sign: -1 },
    { name: 'รายได้อื่น', st: 'PL', sec: 'REV', sign: -1 },
    { name: 'ต้นทุนขายและต้นทุนการให้บริการ', st: 'PL', sec: 'EXP', sign: 1 },
    { name: 'ค่าใช้จ่ายในการขาย', st: 'PL', sec: 'EXP', sign: 1 },
    { name: 'ค่าใช้จ่ายในการบริหาร', st: 'PL', sec: 'EXP', sign: 1 },
    { name: 'ต้นทุนทางการเงิน', st: 'PL', sec: 'FIN', sign: 1 },
    { name: 'ภาษีเงินได้', st: 'PL', sec: 'TAX', sign: 1 },
  ];
  const GROUP_BY_NAME = Object.fromEntries(GROUPS.map(g => [g.name, g]));
  const SEC_LABEL = {
    CA: 'สินทรัพย์หมุนเวียน', NCA: 'สินทรัพย์ไม่หมุนเวียน',
    CL: 'หนี้สินหมุนเวียน', NCL: 'หนี้สินไม่หมุนเวียน', EQ: 'ส่วนของผู้ถือหุ้น',
  };
  const RE_GROUP = 'กำไร(ขาดทุน)สะสม - ยกมา';

  // ---------------------------------------------------------------- helpers
  /** "113101 - C00031" -> "113101" (เหมือนสูตรใน Excel: ข้อความก่อน " -") */
  function mainCode(v) {
    if (v === null || v === undefined) return '';
    const s = String(v);
    const i = (s + ' -').indexOf(' -');
    return s.slice(0, i).trim();
  }
  function mainName(code, name) {
    const s = String(name || '').trim();
    return s.split(' - ')[0].trim() || s;
  }
  function colLetter(n) { // 1 -> A
    let s = '';
    while (n > 0) { const m = (n - 1) % 26; s = String.fromCharCode(65 + m) + s; n = Math.floor((n - 1) / 26); }
    return s;
  }
  function q(sheet) { return "'" + String(sheet).replace(/'/g, "''") + "'"; }
  function num(v) { const n = typeof v === 'number' ? v : parseFloat(String(v || '').replace(/,/g, '')); return isFinite(n) ? n : 0; }

  // ---------------------------------------------------------------- read TB
  /**
   * rows: 2D array ของค่าทั้งชีต (แถวแรก = แถว 1)
   * cfg: { code, name, curDr, curCr, prvDr, prvCr (เลขคอลัมน์ 1-based, prv อาจเป็น 0), start (แถวแรกของข้อมูล) }
   * คืน accounts ตามลำดับที่พบ: [{code, name, cur, prv}]  (Dr+ / Cr-)
   */
  function readAccounts(rows, cfg) {
    const out = new Map();
    for (let i = cfg.start - 1; i < rows.length; i++) {
      const r = rows[i] || [];
      const raw = r[cfg.code - 1];
      const code = mainCode(raw);
      if (!code || !/^\d/.test(code)) continue;
      const nm = r[cfg.name - 1];
      let a = out.get(code);
      if (!a) {
        a = { code, name: '', cur: 0, prv: 0 };
        out.set(code, a);
      }
      const isMain = String(raw).trim() === code;
      if (!a.name || isMain) a.name = isMain ? String(nm || '').trim() : mainName(code, nm);
      a.cur += num(r[cfg.curDr - 1]) - num(r[cfg.curCr - 1]);
      if (cfg.prvDr) a.prv += num(r[cfg.prvDr - 1]) - num(r[cfg.prvCr - 1]);
    }
    return [...out.values()];
  }

  /** เดาตำแหน่งคอลัมน์จากหัวตาราง (รองรับรูปแบบ ยกมา/เปลี่ยนแปลง/คงเหลือ × เดบิต/เครดิต) */
  function detectLayout(rows) {
    const cfg = { code: 1, name: 2, curDr: 0, curCr: 0, prvDr: 0, prvCr: 0, start: 2 };
    const top = rows.slice(0, 8);
    top.forEach(r => (r || []).forEach((v, j) => {
      const s = String(v || '');
      if (/เลขผังบัญชี|รหัสบัญชี|เลขที่บัญชี|^รหัส|account\s*(no|code)/i.test(s)) cfg.code = j + 1;
      else if (/ชื่อบัญชี|account\s*name/i.test(s)) cfg.name = j + 1;
      if (/คงเหลือ|ยอดยกไป|ending|closing/i.test(s) && !cfg.curDr) { cfg.curDr = j + 1; cfg.curCr = j + 2; }
      if (/ยกมา|ต้นงวด|opening|beginning/i.test(s) && !cfg.prvDr) { cfg.prvDr = j + 1; cfg.prvCr = j + 2; }
    }));
    if (!cfg.curDr) { cfg.curDr = 3; cfg.curCr = 4; }
    for (let i = 0; i < Math.min(rows.length, 30); i++) {
      if (/^\d/.test(mainCode((rows[i] || [])[cfg.code - 1]))) { cfg.start = i + 1; break; }
    }
    return cfg;
  }

  /** หาชื่อกิจการและปีจากหัวรายงาน */
  function detectMeta(rows) {
    let company = '', year = 0;
    rows.slice(0, 10).forEach(r => (r || []).forEach(v => {
      const s = String(v || '');
      if (!company && /(บริษัท|ห้างหุ้นส่วน|หจก\.)/.test(s) && !/ชื่อกิจการ\s*:?\s*$/.test(s)) company = s.replace(/^ชื่อกิจการ\s*:?\s*/, '').replace(/\s+/g, ' ').trim();
      const m = s.match(/(20\d\d)(\d\d)?\s*-\s*(20\d\d)(\d\d)?/);
      if (m) year = parseInt(m[3], 10);
    }));
    return { company, yearBE: year ? year + 543 : 0 };
  }

  // ---------------------------------------------------------------- rules
  /** จัด Group ตามผังบัญชีมาตรฐานไทย (หลักแรก ๆ ของรหัส) + คำในชื่อบัญชี. คืน '' ถ้าไม่แน่ใจ */
  function ruleGroup(code, name, bal) {
    const n = String(name || '');
    const c = String(code);
    const has = re => re.test(n);
    if (c[0] === '5' || c[0] === '6') {
      if (has(/ดอกเบี้ยจ่าย|interest expense/i)) return 'ต้นทุนทางการเงิน';
      if (has(/ภาษีเงินได้นิติบุคคล|income tax/i)) return 'ภาษีเงินได้';
    }
    if (c.startsWith('111')) return 'เงินสดและรายการเทียบเท่าเงินสด';
    if (c.startsWith('112')) return 'เงินลงทุนระยะสั้น';
    if (c.startsWith('113') || c.startsWith('1153') || has(/ลูกหนี้|ค้างรับ/)) {
      if (c[0] === '1') return 'ลูกหนี้การค้าและลูกหนี้อื่น';
    }
    if (c.startsWith('114')) return 'สินค้าคงเหลือ';
    if (/^11[5-9]/.test(c)) return 'สินทรัพย์หมุนเวียนอื่น';
    if (c.startsWith('122') && has(/เกี่ยวข้อง|กรรมการ/)) return 'เงินให้กู้ยืมระยะยาวแก่บุคคลที่เกี่ยวข้องกัน';
    if (/^12[34]/.test(c)) return 'ที่ดิน อาคารและอุปกรณ์ - สุทธิ';
    if (c.startsWith('125') && has(/ไม่มีตัวตน|โปรแกรม|ซอฟต์แวร์|software/i)) return 'สินทรัพย์ไม่มีตัวตน - สุทธิ';
    if (/^12/.test(c)) return 'สินทรัพย์ไม่หมุนเวียนอื่น';
    if (c.startsWith('211')) return 'เงินเบิกเกินบัญชีและเงินกู้ยืมระยะสั้นจากสถาบันการเงิน';
    if (c.startsWith('212')) return has(/รับล่วงหน้า|มัดจำรับ/) ? 'หนี้สินหมุนเวียนอื่น' : 'เจ้าหนี้การค้าและเจ้าหนี้อื่น';
    if (c.startsWith('213')) return 'เงินกู้ยืมระยะสั้นจากกรรมการและบุคคลที่เกี่ยวข้องกัน';
    if (/^21/.test(c)) return has(/ภาษีเงินได้นิติบุคคล/) ? 'ภาษีเงินได้ค้างจ่าย' : 'หนี้สินหมุนเวียนอื่น';
    if (/^22/.test(c)) {
      if (has(/กรรมการ|เกี่ยวข้อง/)) return 'เงินกู้ยืมระยะยาวจากกรรมการและบุคคลที่เกี่ยวข้องกัน';
      if (has(/เงินกู้|เงินกู้ยืม|loan/i)) return 'เงินกู้ยืมระยะยาว';
      return 'หนี้สินไม่หมุนเวียนอื่น';
    }
    if (/^31/.test(c)) return 'ทุนที่ออกและชำระแล้ว';
    if (/^3/.test(c)) {
      if (has(/ส่วนเกินมูลค่าหุ้น/)) return 'ส่วนเกินมูลค่าหุ้น';
      if (has(/สำรอง/)) return 'สำรองตามกฎหมาย';
      if (has(/กำไร|ขาดทุน|สะสม/)) return RE_GROUP;
      return '';
    }
    if (/^41/.test(c)) return 'รายได้จากการขายและบริการ';
    if (/^4/.test(c)) return 'รายได้อื่น';
    if (/^51/.test(c)) {
      if (has(/fee|ค่าธรรมเนียม|ค่าขนส่ง|ค่าส่ง|shipping|โฆษณา|ส่งเสริมการขาย|commission|นายหน้า/i)) return 'ค่าใช้จ่ายในการขาย';
      return 'ต้นทุนขายและต้นทุนการให้บริการ';
    }
    if (/^52/.test(c)) return 'ค่าใช้จ่ายในการขาย';
    if (/^5[3-9]/.test(c) || /^6/.test(c)) return 'ค่าใช้จ่ายในการบริหาร';
    return '';
  }

  // ---------------------------------------------------------------- AI prompt
  function aiPrompt(items) {
    return [
      'คุณคือนักบัญชีไทย จัดกลุ่มบัญชีจากงบทดลองเข้าบรรทัดในงบการเงินตาม TFRS for NPAEs',
      'เลือก group ได้เฉพาะจากรายการนี้เท่านั้น (สะกดให้ตรงทุกตัวอักษร):',
      GROUPS.map(g => '- ' + g.name).join('\n'),
      '',
      'side คือด้านของยอดคงเหลือ (Dr/Cr) ใช้ช่วยตัดสินใจ',
      'ตอบเป็น JSON array เท่านั้น รูปแบบ [{"code":"...","group":"..."}] ไม่มีข้อความอื่น',
      '',
      JSON.stringify(items),
    ].join('\n');
  }
  function parseAi(text, codes) {
    const m = String(text).match(/\[[\s\S]*\]/);
    if (!m) throw new Error('AI ไม่ได้ตอบเป็น JSON');
    const arr = JSON.parse(m[0]);
    const ok = {};
    arr.forEach(x => { if (x && codes.has(String(x.code)) && GROUP_BY_NAME[x.group]) ok[String(x.code)] = x.group; });
    return ok;
  }

  // ---------------------------------------------------------------- Mapping sheet
  const MAP_SHEET = 'Mapping';
  /**
   * tb: {sheet, codeCol, curDr, curCr, prvDr, prvCr, start, end}
   * accounts: [{code,name,group,src}]
   * คืน {values: 2D (formulas), nRows}
   * คอลัมน์: A รหัส | B ชื่อ | C Group | D ที่มา | E ปีนี้ | F ปีก่อน | (H) รายการ Group
   */
  function mappingTable(tb, accounts) {
    const S = q(tb.sheet);
    const rng = (col) => `${S}!$${colLetter(col)}$${tb.start}:$${colLetter(col)}$${tb.end}`;
    const codeRng = rng(tb.codeCol);
    const cond = `--(TRIM(LEFT(${codeRng}&" -",FIND(" -",${codeRng}&" -")-1))=$A{r})`;
    const bal = (dr, cr) => dr ? `=SUMPRODUCT(${cond},${rng(dr)})-SUMPRODUCT(${cond},${rng(cr)})` : '=0';
    const rows = [['รหัสบัญชี', 'ชื่อบัญชี', 'Group (บรรทัดในงบ)', 'ที่มา', 'ปีนี้ (Dr+/Cr−)', 'ปีก่อน (Dr+/Cr−)']];
    accounts.forEach((a, i) => {
      const r = i + 2;
      rows.push([
        a.code, a.name, a.group || '', a.src || '',
        bal(tb.curDr, tb.curCr).split('{r}').join(r),
        bal(tb.prvDr, tb.prvCr).split('{r}').join(r),
      ]);
    });
    return rows;
  }

  // ---------------------------------------------------------------- statements
  const BS_SHEET = 'งบฐานะการเงิน', PL_SHEET = 'งบกำไรขาดทุน', NT_SHEET = 'หมายเหตุ', CK_SHEET = 'ตรวจสอบ';
  const M = q(MAP_SHEET);
  const sumG = (g, col, sign) => `${sign < 0 ? '-' : ''}SUMIFS(${M}!$${col}:$${col},${M}!$C:$C,"${g}")`;

  /** row = [A,B,C,D] + style: h(หัวเรื่อง) / t(รวม) / tt(รวมขีดคู่) / s(หมวดย่อย) / n(ตัวเลขปกติ) */
  function buildStatements(accounts, meta) {
    const used = new Set(accounts.map(a => a.group).filter(Boolean));
    const noteNo = {}; let n = 0;
    GROUPS.forEach(g => { if (used.has(g.name) && g.sec !== 'EQ' && g.name !== 'ภาษีเงินได้') noteNo[g.name] = ++n; });
    const cy = meta.yearBE ? String(meta.yearBE) : 'ปีนี้';
    const py = meta.yearBE ? String(meta.yearBE - 1) : 'ปีก่อน';
    const company = meta.company || 'ชื่อกิจการ';

    // ---------- P&L
    const pl = [];
    const P = (a, b, c, d, st) => { pl.push({ v: [a, b ?? '', c ?? '', d ?? ''], st: st || '' }); return pl.length; };
    P(company, '', '', '', 'title');
    P('งบกำไรขาดทุน', '', '', '', 'title2');
    P(`สำหรับปีสิ้นสุดวันที่ 31 ธันวาคม ${cy}   (หน่วย: บาท)`, '', '', '', 'sub');
    P('', '', '', '');
    P('', 'หมายเหตุ', cy, py, 'colhead');
    const plLine = (g) => used.has(g.name) ? P('   ' + g.name, noteNo[g.name] || '', '=' + sumG(g.name, 'E', g.sign), '=' + sumG(g.name, 'F', g.sign), 'n') : null;
    P('รายได้', '', '', '', 'h');
    const revRows = GROUPS.filter(g => g.sec === 'REV').map(plLine).filter(Boolean);
    const rRev = P('รวมรายได้', '', sumRows('C', revRows), sumRows('D', revRows), 't');
    P('', '', '', '');
    P('ค่าใช้จ่าย', '', '', '', 'h');
    const expRows = GROUPS.filter(g => g.sec === 'EXP').map(plLine).filter(Boolean);
    const rExp = P('รวมค่าใช้จ่าย', '', sumRows('C', expRows), sumRows('D', expRows), 't');
    P('', '', '', '');
    const rEbit = P('กำไร(ขาดทุน)ก่อนต้นทุนทางการเงินและภาษีเงินได้', '', `=C${rRev}-C${rExp}`, `=D${rRev}-D${rExp}`, 'n');
    const fin = GROUPS.find(g => g.sec === 'FIN');
    const rFin = P('ต้นทุนทางการเงิน', noteNo[fin.name] || '', '=' + sumG(fin.name, 'E', 1), '=' + sumG(fin.name, 'F', 1), 'n');
    const rPbt = P('กำไร(ขาดทุน)ก่อนภาษีเงินได้', '', `=C${rEbit}-C${rFin}`, `=D${rEbit}-D${rFin}`, 't');
    const tax = GROUPS.find(g => g.sec === 'TAX');
    const rTax = P('ภาษีเงินได้', '', '=' + sumG(tax.name, 'E', 1), '=' + sumG(tax.name, 'F', 1), 'n');
    const rNp = P('กำไร(ขาดทุน)สุทธิ', '', `=C${rPbt}-C${rTax}`, `=D${rPbt}-D${rTax}`, 'tt');
    const NP = (col) => `${q(PL_SHEET)}!$${col}$${rNp}`;

    // ---------- BS
    const bs = [];
    const B = (a, b, c, d, st) => { bs.push({ v: [a, b ?? '', c ?? '', d ?? ''], st: st || '' }); return bs.length; };
    B(company, '', '', '', 'title');
    B('งบแสดงฐานะการเงิน', '', '', '', 'title2');
    B(`ณ วันที่ 31 ธันวาคม ${cy} และ ${py}   (หน่วย: บาท)`, '', '', '', 'sub');
    B('', '', '', '');
    B('', 'หมายเหตุ', cy, py, 'colhead');
    const bsLine = (g) => B('   ' + g.name, noteNo[g.name] || '', '=' + sumG(g.name, 'E', g.sign), '=' + sumG(g.name, 'F', g.sign), 'n');
    const section = (sec, label) => {
      const gs = GROUPS.filter(g => g.sec === sec && used.has(g.name));
      if (!gs.length) return null;
      B(SEC_LABEL[sec], '', '', '', 's');
      const rs = gs.map(bsLine);
      return B(label, '', sumRows('C', rs), sumRows('D', rs), 't');
    };
    B('สินทรัพย์', '', '', '', 'h');
    const tCA = section('CA', 'รวมสินทรัพย์หมุนเวียน');
    const tNCA = section('NCA', 'รวมสินทรัพย์ไม่หมุนเวียน');
    const rTA = B('รวมสินทรัพย์', '', addRows('C', [tCA, tNCA]), addRows('D', [tCA, tNCA]), 'tt');
    B('', '', '', '');
    B('หนี้สินและส่วนของผู้ถือหุ้น', '', '', '', 'h');
    const tCL = section('CL', 'รวมหนี้สินหมุนเวียน');
    const tNCL = section('NCL', 'รวมหนี้สินไม่หมุนเวียน');
    const rTL = B('รวมหนี้สิน', '', addRows('C', [tCL, tNCL]), addRows('D', [tCL, tNCL]), 't');
    B('', '', '', '');
    B(SEC_LABEL.EQ, '', '', '', 's');
    const eq = GROUPS.filter(g => g.sec === 'EQ' && g.name !== RE_GROUP && used.has(g.name)).map(bsLine);
    // งบทดลองก่อนปิดบัญชี: กำไรสะสมปลายงวด = ยอดในบัญชีกำไรสะสม + กำไรสุทธิของงวด
    const rRE = B('   กำไร(ขาดทุน)สะสม', '', `=${sumG(RE_GROUP, 'E', -1)}+${NP('C')}`, `=${sumG(RE_GROUP, 'F', -1)}+${NP('D')}`, 'n');
    eq.push(rRE);
    const rTE = B('รวมส่วนของผู้ถือหุ้น', '', sumRows('C', eq), sumRows('D', eq), 't');
    const rTLE = B('รวมหนี้สินและส่วนของผู้ถือหุ้น', '', `=C${rTL}+C${rTE}`, `=D${rTL}+D${rTE}`, 'tt');
    B('', '', '', '');
    const rDiff = B('ผลต่าง (ต้องเป็นศูนย์)', '', `=ROUND(C${rTA}-C${rTLE},2)`, `=ROUND(D${rTA}-D${rTLE},2)`, 'diff');

    // ---------- Notes
    const nt = [];
    const N = (a, b, c, d, st) => { nt.push({ v: [a, b ?? '', c ?? '', d ?? ''], st: st || '' }); return nt.length; };
    N(company, '', '', '', 'title');
    N('หมายเหตุประกอบงบการเงิน — รายละเอียดบัญชี', '', '', '', 'title2');
    N(`ณ วันที่ / สำหรับปีสิ้นสุดวันที่ 31 ธันวาคม ${cy}   (หน่วย: บาท)`, '', '', '', 'sub');
    N('', '', '', '');
    N('', 'รหัสบัญชี', cy, py, 'colhead');
    const noteTotals = [];
    GROUPS.forEach(g => {
      if (!noteNo[g.name]) return;
      N('', '', '', '');
      N(`${noteNo[g.name]}. ${g.name}`, '', '', '', 'note');
      const first = nt.length + 1;
      accounts.filter(a => a.group === g.name).forEach(a => {
        const r = nt.length + 1;
        const f = (col) => `=${g.sign < 0 ? '-' : ''}SUMIFS(${M}!$${col}:$${col},${M}!$A:$A,$B${r})`;
        N('   ' + a.name, a.code, f('E'), f('F'), 'n');
      });
      const last = nt.length;
      const rt = N('   รวม', '', `=SUM(C${first}:C${last})`, `=SUM(D${first}:D${last})`, 'tt');
      noteTotals.push({ g, row: rt });
    });

    // ---------- Checks
    const ck = [];
    const K = (a, b, c, st) => { ck.push({ v: [a, b ?? '', c ?? '', ''], st: st || '' }); return ck.length; };
    K('ตรวจสอบความถูกต้อง', '', '', 'title');
    K('', '', '');
    K('รายการตรวจ', 'ผลต่าง / จำนวน', 'สถานะ', 'colhead');
    const chk = (label, f) => { const r = ck.length + 1; K(label, f, `=IF(ROUND(B${r},2)=0,"✔ ผ่าน","✘ ตรวจ")`, 'chk'); };
    chk('งบทดลองปีนี้ เดบิต = เครดิต', `=ROUND(SUM(${M}!E:E),2)`);
    chk('งบทดลองปีก่อน เดบิต = เครดิต', `=ROUND(SUM(${M}!F:F),2)`);
    chk('จำนวนบัญชีที่ยังไม่มี Group', `=COUNTIFS(${M}!A:A,"<>",${M}!C:C,"")`);
    chk(`งบฐานะการเงิน ${cy}: สินทรัพย์ = หนี้สิน + ส่วนของผู้ถือหุ้น`, `=${q(BS_SHEET)}!C${rDiff}`);
    chk(`งบฐานะการเงิน ${py}: สินทรัพย์ = หนี้สิน + ส่วนของผู้ถือหุ้น`, `=${q(BS_SHEET)}!D${rDiff}`);
    noteTotals.forEach(({ g, row }) => chk(`หมายเหตุ ${noteNo[g.name]} ตรงกับยอดในงบ (${g.name})`,
      `=${q(NT_SHEET)}!C${row}-(${sumG(g.name, 'E', g.sign)})`));
    K('', '', '');
    K('บัญชีที่มียอดผิดด้าน (เช่น สินทรัพย์มียอดเครดิต / หนี้สินมียอดเดบิต) — ควรตรวจ', '', '', 'h');
    accounts.forEach(a => {
      const g = GROUP_BY_NAME[a.group];
      if (!g || g.st !== 'BS' || a.group === RE_GROUP) return;
      if (/ค่าเสื่อมราคาสะสม|ค่าตัดจำหน่ายสะสม|ค่าเผื่อ|หุ้นทุนซื้อคืน/.test(a.name)) return; // บัญชีปรับมูลค่า
      if ((g.sign > 0 && a.cur < -0.005) || (g.sign < 0 && a.cur > 0.005)) {
        K(`• ${a.code} ${a.name}  →  ${a.group}`, Math.round(a.cur * 100) / 100, a.cur > 0 ? 'ยอดเดบิต' : 'ยอดเครดิต', 'warn');
      }
    });
    return { bs, pl, nt, ck, noteNo };
  }
  function sumRows(col, rows) { rows = rows.filter(Boolean); return rows.length ? '=' + rows.map(r => col + r).join('+') : '=0'; }
  function addRows(col, rows) { return sumRows(col, rows); }

  const api = {
    GROUPS, GROUP_BY_NAME, RE_GROUP, MAP_SHEET, BS_SHEET, PL_SHEET, NT_SHEET, CK_SHEET,
    mainCode, colLetter, readAccounts, detectLayout, detectMeta, ruleGroup, aiPrompt, parseAi,
    mappingTable, buildStatements,
  };
  if (typeof module !== 'undefined' && module.exports) module.exports = api; else root.FSCore = api;
})(this);
