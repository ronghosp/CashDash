/* สร้างอัตโนมัติจาก src/parse.js + src/rules.js (ตัวอ่านไฟล์ชุดเดียวกับหน้าเว็บ) — แก้ที่ src แล้ว build ใหม่ */
const CD = (function(){
/* ===== อ่านไฟล์ 401 / 407 (ใช้ทั้งใน browser และทดสอบใน node) ===== */
const TH_MON = ['ม.ค.','ก.พ.','มี.ค.','เม.ย.','พ.ค.','มิ.ย.','ก.ค.','ส.ค.','ก.ย.','ต.ค.','พ.ย.','ธ.ค.'];
const TH_MON_FULL = ['มกราคม','กุมภาพันธ์','มีนาคม','เมษายน','พฤษภาคม','มิถุนายน','กรกฎาคม','สิงหาคม','กันยายน','ตุลาคม','พฤศจิกายน','ธันวาคม'];
const monKey_ = s => String(s||'').replace(/[\s.]/g,'');
const MON_IDX = {};
TH_MON.forEach((m,i)=>{ MON_IDX[monKey_(m)] = i+1; });
TH_MON_FULL.forEach((m,i)=>{ MON_IDX[m] = i+1; });
const pad2 = n => String(n).padStart(2,'0');
const txt_ = v => v==null ? '' : String(v).replace(/\s+/g,' ').trim();
const num_ = v => { if (v==null || v==='') return null; const n = typeof v==='number' ? v : Number(String(v).replace(/,/g,'')); return isFinite(n) ? n : null; };
const r2 = v => Math.round(v*100)/100;

function sheetRows_(ws){ return ws.__rows || XLSX.utils.sheet_to_json(ws,{header:1,defval:null,raw:true,blankrows:true}); }   // __rows = ค่าที่ GAS อ่านจาก Google Sheet

/* ---------- 401 สมุดเงินสด ---------- */
function parse401(wb){
  const out = {tx:[], days:{}, warnings:[]};
  wb.SheetNames.filter(n => /^\d{1,2}$/.test(n.trim())).forEach(sn => {
    const rows = sheetRows_(wb.Sheets[sn]);
    let C = null, year = null, page = null, curR = null, curP = null;
    const finishPage = () => { page = null; curR = null; curP = null; };
    rows.forEach((row, ri) => {
      const cells = row.map(txt_);
      // หัวตาราง: หาตำแหน่งคอลัมน์จากคำว่า "รายการรับ" / "รายการจ่าย"
      const iR = cells.indexOf('รายการรับ'), iP = cells.indexOf('รายการจ่าย');
      if (iR >= 0 && iP >= 0) {
        C = {mon:iR-3, day:iR-2, rdoc:iR-1, ritem:iR, ramt:iR+1, pmon:iP-3, pday:iP-2, pdoc:iP-1, pitem:iP, pamt:iP+1};
        const y = cells.join(' ').match(/(25\d\d)/); if (y) year = +y[1];
        finishPage(); return;
      }
      if (!C) return;
      if (cells[C.ritem] === 'ยอดยกมา') {
        const m = MON_IDX[monKey_(cells[C.mon])], d = num_(row[C.day]);
        if (!m || !d || !year) { out.warnings.push('ชีต '+sn+': อ่านวันที่ไม่ได้'); return; }
        const date = (year-543)+'-'+pad2(m)+'-'+pad2(d);
        page = {date};
        const day = out.days[date] || (out.days[date] = {date, open:null, close:null, rec:0, pay:0, pages:0, sheet:sn});
        day.pages++;
        if (day.open == null) day.open = num_(row[C.ramt]);
      } else if (!page) return;
      // บรรทัดรวมท้ายหน้า (B = "รับ" / D = "รวม") — บรรทัด B = "รวม" อาจยังมีรายการรับอยู่
      if (cells[C.day] === 'รับ' || cells[C.ritem] === 'รวม') { finishPage(); return; }
      const date = page.date;
      // ฝั่งรับ (ข้ามบรรทัดยอดยกมา)
      if (cells[C.ritem] !== 'ยอดยกมา') {
        const a = num_(row[C.ramt]), doc = cells[C.rdoc], it = cells[C.ritem];
        if (a && it !== 'ยอดยกมา') { curR = {date, type:'รับ', doc, item:it, amount:a, extra:[]}; out.tx.push(curR); out.days[date].rec += a; }
        else if (curR) { if (it) curR.extra.push(it); else if (doc && !it) curR.doc = curR.doc ? curR.doc+','+doc : doc; }
      }
      // ฝั่งจ่าย
      if (cells[C.pitem] === 'ยอดยกไป') out.days[date].close = num_(row[C.pamt]);
      else { const a = num_(row[C.pamt]), doc = cells[C.pdoc], it = cells[C.pitem];
        if (a) { curP = {date, type:'จ่าย', doc, item:it, amount:a, extra:[]}; out.tx.push(curP); out.days[date].pay += a; }
        else if (curP) { if (it) curP.extra.push(it); else if (doc) curP.doc = curP.doc ? curP.doc+','+doc : doc; }
      }
    });
  });
  // รวมข้อความต่อบรรทัด + แยกผู้ขาย + id คงที่
  const seen = {};
  out.tx.forEach(t => {
    const extra = t.extra; delete t.extra;
    let vendor = '';
    const main = [t.item];
    extra.forEach(e => { if (/^[-–]\s*/.test(e)) vendor = vendor || e.replace(/^[-–]\s*/,'').trim(); else main.push(e); });
    let item = main.filter(Boolean).join(' ').replace(/\s+/g,' ').trim();
    const m = item.match(/\s[-–]\s+((?:บ\.|บจก|บมจ|บริษัท|หจก|ห\.จ\.ก|ร้าน|นาย|นาง|น\.ส\.|สนง|สำนักงาน|การไฟฟ้า|การประปา|รพ\.|โรงพยาบาล).*)$/);
    if (!vendor && m) vendor = m[1].trim();
    if (vendor && !item.includes(vendor)) item += ' - ' + vendor;
    t.item = item; t.vendor = vendor; t.amount = r2(t.amount); t.doc = t.doc || '';
    const base = t.date+'|'+t.type+'|'+t.doc+'|'+item+'|'+t.amount;
    seen[base] = (seen[base]||0)+1;
    t.id = hash_(base+'|'+seen[base]);
    t.period = periodOf(item, t.date);
  });
  Object.values(out.days).forEach(d => { d.rec = r2(d.rec); d.pay = r2(d.pay); });
  return out;
}

/* เดือนของบริการ/บิล จากชื่อรายการ เช่น "ต.ค 69", "มค.69", "1-20ก.ย69", "ก.ย. 2569" */
const PERIOD_RE = /(ม\.?\s?ค|ก\.?\s?พ|มี\.?\s?ค|เม\.?\s?ย|พ\.?\s?ค|มิ\.?\s?ย|ก\.?\s?ค|ส\.?\s?ค|ก\.?\s?ย|ต\.?\s?ค|พ\.?\s?ย|ธ\.?\s?ค)\.?\s?(25\d\d|\d\d)(?!\d)/g;
function periodOf(item, date){
  let best = '', m; PERIOD_RE.lastIndex = 0;
  const lim = date ? date.slice(0,7) : '9999-99';
  while ((m = PERIOD_RE.exec(item))) {
    const mi = MON_IDX[monKey_(m[1])+'.'] || MON_IDX[monKey_(m[1])] || MON_IDX[monKey_(m[1]).replace(/^(.)(.)$/,'$1.$2.')];
    let y = +m[2]; if (y < 100) y += 2500; const p = (y-543)+'-'+pad2(mi);
    if (mi && p <= lim && p > best) best = p;
  }
  return best;
}
// เติม key แบบไม่มีจุดให้หาเจอ
TH_MON.forEach((m,i)=>{ MON_IDX[m.replace(/\./g,'')] = i+1; });

function hash_(s){ let h1=0x811c9dc5, h2=0x1b873593; for (let i=0;i<s.length;i++){ const c=s.charCodeAt(i); h1=Math.imul(h1^c,16777619); h2=Math.imul(h2^c,2246822519); } return (h1>>>0).toString(36)+(h2>>>0).toString(36); }

/* ---------- 407 เงินคงเหลือประจำวัน ---------- */
const USABLE_RE = /เงินบำรุง|เงินUC/i, CASH_RE = /เงินสดในมือ|^เช็ค|สัญญา/;
function acctGroup(name){ return CASH_RE.test(name) ? 'เงินสด/เช็คในมือ' : (USABLE_RE.test(name) && !/สถานะ|ต่างด้าว/.test(name)) ? 'ใช้ได้จริง' : 'ผูกวัตถุประสงค์'; }
function acctName_(a){
  a = txt_(a);
  if (/^เช็ค/.test(a)) return 'เช็ค';
  if (/^สัญญา/.test(a)) return 'สัญญายืมเงิน';
  return a.replace(/\(.*?\)/g,'').replace(/\.{2,}|…+/g,'').replace(/\s+/g,' ').trim();
}
function parse407(wb){
  const out = {bal:[], totals:{}, warnings:[]};
  wb.SheetNames.forEach(sn => {
    const rows = sheetRows_(wb.Sheets[sn]); let date = null, started = false, sum = 0, done = false;
    rows.forEach(row => {
      if (done) return;
      const a = txt_(row[0]), b = num_(row[1]);
      if (!date) { const m = a.match(/ประจำวันที่\s*(\d{1,2})\s*(\S+)\s*พ\.?ศ\.?\s*(25\d\d)/); if (m && MON_IDX[m[2]]) date = (+m[3]-543)+'-'+pad2(MON_IDX[m[2]])+'-'+pad2(+m[1]); return; }
      if (!started) { if (/^เงินสดในมือ/.test(a)) started = true; else return; }
      if (!a && b != null) { out.totals[date] = r2(b); if (Math.abs(b-sum) > 0.01) out.warnings.push('407 วันที่ '+date+': ยอดรวมในไฟล์ไม่เท่ากับผลรวมรายบัญชี (ต่าง '+r2(b-sum)+')'); done = true; return; }
      if (!a || /^สมุดคู่ฝาก/.test(a) || /^จำนวนเงิน/.test(a)) { if (/^จำนวนเงิน/.test(a)) done = true; return; }
      const name = acctName_(a); if (!name) return;
      out.bal.push({date, account:name, group:acctGroup(name), balance:r2(b||0)}); sum += b||0;
    });
    if (!date) out.warnings.push('407 ชีต '+sn+': ไม่พบวันที่');
    else if (!(date in out.totals)) { out.totals[date] = r2(sum); }
  });
  return out;
}

/* ---------- ตรวจกระทบยอด 401 กับ 407 ---------- */
function reconcile(p401, p407, prevClose){
  const days = Object.values(p401.days).sort((a,b)=>a.date<b.date?-1:1), issues = [];
  let prev = prevClose;
  days.forEach(d => {
    if (d.open==null || d.close==null) issues.push({date:d.date, kind:'อ่านไม่ครบ', msg:'ไม่พบยอดยกมาหรือยอดยกไป'});
    else {
      const diff = r2(d.open + d.rec - d.pay - d.close);
      if (Math.abs(diff) > 0.01) issues.push({date:d.date, kind:'401 ไม่ลงตัว', msg:'ยกมา + รับ − จ่าย ≠ ยกไป (ต่าง '+diff.toLocaleString('th-TH')+' บาท)'});
      if (prev && prev.close!=null && Math.abs(prev.close - d.open) > 0.01)
        issues.push({date:d.date, kind:'ยอดยกมาไม่ต่อเนื่อง', msg:'ยอดยกมาต่างจากยอดยกไปวันก่อน ('+prev.date+') '+r2(d.open-prev.close).toLocaleString('th-TH')+' บาท'});
      const t = p407.totals[d.date];
      if (t==null) issues.push({date:d.date, kind:'ไม่มีใน 407', msg:'ไม่มีรายงาน 407 ของวันนี้'});
      else if (Math.abs(t - d.close) > 0.01) issues.push({date:d.date, kind:'401 ≠ 407', msg:'ยอดยกไป 401 ต่างจากยอดรวม 407 '+r2(d.close - t).toLocaleString('th-TH')+' บาท'});
    }
    prev = d;
  });
  Object.keys(p407.totals).forEach(dt => { if (!p401.days[dt]) issues.push({date:dt, kind:'ไม่มีใน 401', msg:'มีรายงาน 407 แต่ไม่มีสมุดเงินสด 401'}); });
  return {days, issues};
}


/* ===== หมวดรายการ + กฎจัดหมวดตั้งต้น ===== */
const CAT = {
  DEP:'เงินรับฝาก (ภาษี ประกันสังคม กยศ.)', REMIT:'นำส่งเงินรับฝาก', NET:'หักกลบหนี้ระหว่างโรงพยาบาล',
  UC:'สปสช. (UC และกองทุนย่อย)', SELF:'ผู้ป่วยชำระเอง (หน้าเคาน์เตอร์)', CAP:'ครุภัณฑ์และงบลงทุน', UTIL:'สาธารณูปโภค',
  DRUG:'ยาและเวชภัณฑ์', MAT:'วัสดุการแพทย์ วิทย์ ทันตกรรม', PEND:'รอจัดหมวด'
};
const NOT_OPS = [CAT.DEP, CAT.REMIT, CAT.NET];      // ไม่นับเป็นรายรับ-รายจ่ายจากการดำเนินงาน
const MED = [CAT.DRUG, CAT.MAT];
const CATS = {
  'รับ': [CAT.UC,'เบิกจ่ายตรง (กรมบัญชีกลาง กทม. รัฐวิสาหกิจ)','เบิกจ่ายตรง อปท.','ประกันสังคม','แรงงานต่างด้าว / สถานะและสิทธิ',
          'พ.ร.บ. ผู้ประสบภัยจากรถ','การแพทย์ฉุกเฉิน (สพฉ.)','เรียกเก็บจากโรงพยาบาลอื่น',CAT.SELF,'เงินบริจาค','รายรับอื่น',CAT.DEP,CAT.NET],
  'จ่าย': ['เงินเดือนและค่าจ้าง','ค่าตอบแทน (OT ฉ.11 ไม่ทำเวช)',CAT.DRUG,CAT.MAT,'ค่าบริการทางการแพทย์ (ฟอกไต แล็บ ส่งต่อ)',
           'จ้างเหมาและค่าเช่า',CAT.UTIL,'ซ่อมแซมและบำรุงรักษา','วัสดุสำนักงาน งานบ้าน เชื้อเพลิง',CAT.CAP,'เดินทาง อบรม และอื่น ๆ',CAT.REMIT,CAT.NET]
};
/* ลำดับมีผล: กฎแรกที่ตรงชนะ (กฎที่การเงินเพิ่มเองจะถูกตรวจก่อนกฎชุดนี้) */
const DEFAULT_RULES = [
  ['รับ','หักกลบ',CAT.NET],
  ['รับ','รับฝาก',CAT.DEP],
  ['รับ','บริจาค','เงินบริจาค'],
  ['รับ','อปท','เบิกจ่ายตรง อปท.'],
  ['รับ','ประกันสังคม|ปกส|ประโยชน์ทดแทน','ประกันสังคม'],
  ['รับ','ต่างด้าว|ต่าวด้าว|สถานะและสิทธิ','แรงงานต่างด้าว / สถานะและสิทธิ'],
  ['รับ','จ่ายตรง|กรมบัญชีกลาง|กทม|ขสมก|รฟท|กฟท|กฟผ|สำนักการคลัง','เบิกจ่ายตรง (กรมบัญชีกลาง กทม. รัฐวิสาหกิจ)'],
  ['รับ','พรบ|พ\\.ร\\.บ|บ\\.กลาง|ประกันภัย','พ.ร.บ. ผู้ประสบภัยจากรถ'],
  ['รับ','EMS|ฉุกเฉิน|สพฉ','การแพทย์ฉุกเฉิน (สพฉ.)'],
  ['รับ','(ค่าบริการ|ภาระเสี่ยง).*(รพ\\.(?!ร้องกวาง)|โรงพยาบาล)','เรียกเก็บจากโรงพยาบาลอื่น'],
  ['รับ','ค่าบริการฯ|ค่าบริการทางการแพทย์|สปสช|UC|กองทุน|CENT','สปสช. (UC และกองทุนย่อย)'],
  ['รับ','คนไข้นอก|คนไข้ใน|ร่วมจ่าย|ใบรับรอง|ประวัติการรักษา|ใบเคลม|มัดจำ|จัดส่งยา|ตรวจสุขภาพ|ค่ารักษา',CAT.SELF],
  ['รับ','ค่าไฟฟ้า|ประปา|ค่าเช่า|บำรุงสถานที่|ขยะ|นึ่ง|ซักผ้า|ดอกเบี้ย','รายรับอื่น'],
  ['จ่าย','หักกลบ',CAT.NET],
  ['จ่าย','นำส่ง|ภาษ.หัก ณ ที่จ่าย|หัก ณ ที่จ่าย|สมทบกองทุนประกันสังคม|กยศ|กสล',CAT.REMIT],
  ['จ่าย','ฉ\\.?\\s?11|เหมาจ่าย|เบี้ยเลี้ยง|นอกเวลา|ค่าตอบแทน|เงินเพิ่ม|ไม่ปฏิบัติเวช|เวชศาสตร์|ตคส|พตส','ค่าตอบแทน (OT ฉ.11 ไม่ทำเวช)'],
  ['จ่าย','เงินเดือน|้งินเดือน|ค่าจ้างรายวัน|ค่าจ้างลูกจ้าง|พกส|ตกเบิก|ผู้ช่วยแพทย์แผนไทย','เงินเดือนและค่าจ้าง'],
  ['จ่าย','ต่ำกว่าเกณฑ์','วัสดุสำนักงาน งานบ้าน เชื้อเพลิง'],
  ['จ่าย','ครุภัณฑ์|ก่อสร้างอาคาร|ปรับปรุงอาคาร|งบลงทุน',CAT.CAP],
  ['จ่าย','เวชภัณฑ์มิใช่ยา|วัสดุการแพทย์|วัสดุวิทย์|วัสดุทันตกรรม|ฟันปลอม|น้ำยา',CAT.MAT],
  ['จ่าย','ค่ายา|ยาสมุนไพร|เวชภัณฑ์',CAT.DRUG],
  ['จ่าย','ค่าเช่า|เช่าบริการ|เช่าเครื่อง','จ้างเหมาและค่าเช่า'],
  ['จ่าย','ฟอกไต|สลายนิ่ว|LAB|แล็บ|ธนาคารเลือด|ค่าบริการทางการแพทย์|อบวัสดุ|ตรวจวิเคราะห์|รพ\\.','ค่าบริการทางการแพทย์ (ฟอกไต แล็บ ส่งต่อ)'],
  ['จ่าย','ค่าไฟฟ้า|ค่าฟ้า|ประปา|โทรศัพท์|Internet|อินเทอร์เน็ต|ไปรษณีย์',CAT.UTIL],
  ['จ่าย','ซ่อม|เปลี่ยนยาง|ติดฟิล์ม|ตรวจเช็ค','ซ่อมแซมและบำรุงรักษา'],
  ['จ่าย','จ้างเหมา|บำรุงรักษา|ดูแลระบบ|ถ่ายเอกสาร|ขยะ|สอบเท|จีพีเอส|ค่าจ้าง','จ้างเหมาและค่าเช่า'],
  ['จ่าย','วัสดุ|น้ำมัน|เชื้อเพลิง|น้ำดื่ม|ตรายาง|ค่าอาหาร','วัสดุสำนักงาน งานบ้าน เชื้อเพลิง'],
  ['จ่าย','เดินทาง|อบรม|ลงทะเบียน|ประกันภัย|ค่าธรรมเนียม|บริหารจัดการ|คืนเงิน|เบี้ยประกัน','เดินทาง อบรม และอื่น ๆ']
].map(([type,pattern,category],i)=>({id:'D'+(i+1),type,pattern,category,builtin:true}));

function compileRules(custom){
  const all = (custom||[]).filter(r=>r.active!==false && r.pattern).concat(DEFAULT_RULES);
  return all.map(r=>{ let re=null; try{ re=new RegExp(r.pattern,'i'); }catch(e){} return Object.assign({},r,{re}); }).filter(r=>r.re);
}
/* จัดหมวด: กำหนดเอง (override รายรายการ) > กฎที่เพิ่ม > กฎตั้งต้น > รอจัดหมวด */
function categorize(tx, custom, overrides){
  const rules = compileRules(custom), ov = overrides||{};
  tx.forEach(t=>{
    if (ov[t.id]) { t.category = ov[t.id]; t.catBy = 'กำหนดเอง'; return; }
    const r = rules.find(r=>(r.type===t.type||r.type==='ทั้งหมด') && r.re.test(t.item));
    t.category = r ? r.category : CAT.PEND; t.catBy = r ? (r.builtin?'กฎตั้งต้น':'กฎที่เพิ่ม') : '';
  });
  return tx;
}

/* ===== คำนวณทุกส่วนของ dashboard (เลือกเดือนที่ดูได้) ===== */
const sumBy = (a,f) => a.reduce((s,x)=>s+(f?f(x):x),0);
const ymAdd = (ym,n) => { const d=new Date(ym+'-01T00:00:00Z'); d.setUTCMonth(d.getUTCMonth()+n); return d.toISOString().slice(0,7); };
function compute(D, curSel, S){
  S = Object.assign({BE:7500000, F11:742000}, S||{});
  const allDates = [...new Set(D.bal.map(b=>b.date))].sort();
  if (!allDates.length) return null;
  const months = [...new Set(allDates.map(d=>d.slice(0,7)))].sort();
  const cur = months.includes(curSel) ? curSel : months[months.length-1];
  const bal = D.bal.filter(b=>b.date.slice(0,7)<=cur), tx = D.tx.filter(t=>t.date.slice(0,7)<=cur);
  const dates = allDates.filter(d=>d.slice(0,7)<=cur), last = dates[dates.length-1];
  const mons = months.filter(m=>m<=cur), prev = mons[mons.indexOf(cur)-1] || null;
  const prevEnd = prev ? dates.filter(d=>d.slice(0,7)===prev).pop() : null;
  const balSum = (d,g) => d ? sumBy(bal.filter(b=>b.date===d&&(!g||b.group===g)), b=>+b.balance) : 0;
  const acc = a => +((bal.find(b=>b.date===last&&b.account===a)||{balance:0}).balance);
  const ops = tx.filter(t=>!NOT_OPS.includes(t.category));
  const tot = (m,f) => sumBy(ops.filter(t=>t.date.slice(0,7)===m&&f(t)), t=>+t.amount);
  const lastDay = +last.slice(8,10), monthDone = lastDay>=28 || dates.filter(d=>d.slice(0,7)===cur).length>=18 && lastDay>=26;
  const same = t => +t.date.slice(8,10) <= lastDay;
  const rec = tot(cur,t=>t.type==='รับ'), pay = tot(cur,t=>t.type==='จ่าย');
  const uc = tot(cur,t=>t.category===CAT.UC), selfpay = tot(cur,t=>t.category===CAT.SELF);
  const cutoff = ymAdd(cur,-4);
  const full = mons.filter(m=>m<cur).slice(-3);
  const avgPay = full.length ? sumBy(full.map(m=>tot(m,t=>t.type==='จ่าย'&&t.category!==CAT.CAP)))/full.length : (monthDone ? tot(cur,t=>t.type==='จ่าย'&&t.category!==CAT.CAP) : 0);
  const usable = balSum(last,'ใช้ได้จริง');
  const capByM = mons.map(m=>({m,v:tot(m,t=>t.category===CAT.CAP)})), capPeak = capByM.reduce((a,b)=>b.v>a.v?b:a,{m:'',v:0});
  const K = {cur, prev, last, monthDone, full,
    total_end:balSum(last), usable_end:usable, usable_change: prevEnd ? usable-balSum(prevEnd,'ใช้ได้จริง') : null,
    restricted_end:balSum(last,'ผูกวัตถุประสงค์'), cash_end:balSum(last,'เงินสด/เช็คในมือ'),
    rec, pay, prev_rec: prev ? tot(prev,t=>t.type==='รับ'&&same(t)) : null, prev_pay: prev ? tot(prev,t=>t.type==='จ่าย'&&same(t)) : null,
    uc, uc_share: rec ? uc/rec : 0, rec_ex_uc: rec-uc, net_ex_uc: rec-uc-pay, selfpay, selfpay_share: rec ? selfpay/rec : 0,
    old_receipts: tot(cur,t=>t.type==='รับ'&&t.period&&t.period<=cutoff), cutoff,
    old_bills: tot(cur,t=>t.type==='จ่าย'&&t.period&&t.period<cur), very_old_bills: tot(cur,t=>t.type==='จ่าย'&&t.period&&t.period<=cutoff),
    avgPay, runway: avgPay ? usable/avgPay : null, capPeak,
    drug: tot(cur,t=>MED.includes(t.category)), prev_drug: prev ? tot(prev,t=>MED.includes(t.category)&&same(t)) : null,
    drug_vendors: new Set(ops.filter(t=>t.date.slice(0,7)===cur&&MED.includes(t.category)&&t.vendor).map(t=>t.vendor)).size,
    uc_idle: acc('ธกส.เงินUC'), main_share: usable ? acc('ธกส-เงินบำรุง')/usable : 0,
    pending: tx.filter(t=>t.category===CAT.PEND).length
  };
  const monthly = mons.map(m=>{
    const e = dates.filter(d=>d.slice(0,7)===m).pop(), r = tot(m,t=>t.type==='รับ'), p = tot(m,t=>t.type==='จ่าย');
    const done = m<cur || K.monthDone;
    return {month:m, rec:r, uc:tot(m,t=>t.category===CAT.UC), pay:p, capex:tot(m,t=>t.category===CAT.CAP), net:r-p,
      usable_end:balSum(e,'ใช้ได้จริง'), total_end:balSum(e), gap:r-S.BE, done,
      status: !done ? 'ยังไม่ครบเดือน' : r>=S.BE ? 'ถึงจุดคุ้มทุน' : 'ต่ำกว่าจุดคุ้มทุน'};
  });
  const fullM = monthly.filter(r=>r.done).pop(), curM = monthly[monthly.length-1];
  const BEo = {full: fullM||null, cur_rec:curM.rec, cur_pct: curM.rec/S.BE};
  const daily = dates.map(d=>{
    const bs = bal.filter(b=>b.date===d), ts = ops.filter(t=>t.date===d);
    return {date:d, usable:sumBy(bs.filter(b=>b.group==='ใช้ได้จริง'),b=>+b.balance), restricted:sumBy(bs.filter(b=>b.group==='ผูกวัตถุประสงค์'),b=>+b.balance),
      total:sumBy(bs,b=>+b.balance), rec:sumBy(ts.filter(t=>t.type==='รับ'),t=>+t.amount), pay:sumBy(ts.filter(t=>t.type==='จ่าย'),t=>+t.amount)};
  });
  const catTable = type => {
    const m = {};
    ops.filter(t=>t.type===type).forEach(t=>{ const k=t.date.slice(0,7); const r=m[t.category]||(m[t.category]={category:t.category,amount:0,prev:0});
      if (k===cur) r.amount+=+t.amount; else if (k===prev && same(t)) r.prev+=+t.amount; });
    const all = sumBy(Object.values(m),r=>r.amount);
    return Object.values(m).filter(r=>r.amount||r.prev).map(r=>Object.assign(r,{share: all ? r.amount/all : 0})).sort((a,b)=>b.amount-a.amount||b.prev-a.prev);
  };
  const periods = {}; ops.filter(t=>t.period&&t.date.slice(0,7)===cur).forEach(t=>{ const r=periods[t.period]||(periods[t.period]={period:t.period,rec:0,pay:0}); r[t.type==='รับ'?'rec':'pay']+=+t.amount; });
  const vend = {}; ops.filter(t=>t.type==='จ่าย'&&t.vendor&&t.date.slice(0,7)===cur&&MED.includes(t.category)).forEach(t=>{ const r=vend[t.vendor]||(vend[t.vendor]={vendor:t.vendor,bills:0,amount:0}); r.bills++; r.amount+=+t.amount; });
  // ค่าใช้จ่ายคงที่ ตามเดือนของบิล 2 เดือนล่าสุดก่อนเดือนที่ดู
  const F11RE = /ฉ\.?\s?11/;
  const G = [['เงินเดือนและค่าจ้างลูกจ้าง','คงที่',t=>/เงินเดือน|้งินเดือน|ค่าจ้างลูกจ้าง|ค่าจ้างรายวัน|แพทย์แผนไทย|พกส/.test(t.item)],
    ['ค่าตอบแทนรายเดือน (ไม่ทำเวช เวชศาสตร์ฯ พตส.)','คงที่',t=>/ไม่ปฏิบัติเวช|ไม่ทำเวช|เวชศาสตร์|พตส|คตส|ตคส|เงินเพิ่ม/.test(t.item)],
    ['สาธารณูปโภค','คงที่',t=>t.category===CAT.UTIL],
    ['สัญญาเช่าและจ้างเหมารายเดือน','คงที่',t=>/เช่าเครื่อง|เช่าบริการ|เช่าระบบ|ปัญญาประดิษฐ์|ขยะติดเชื้อ|บำรุงรักษา|ดูแลระบบ|ถ่ายเอกสาร|จ้างเหมาบริการ/.test(t.item)&&!/ฟอก|สลายนิ่ว|รายปี/.test(t.item)],
    ['ค่าตอบแทนนอกเวลา (OT)','กึ่งคงที่',t=>/นอกเวลา/.test(t.item)]];
  const ps = [...new Set(tx.filter(t=>t.period&&t.period<cur).map(t=>t.period))].sort().slice(-2);
  const fpays = tx.filter(t=>t.type==='จ่าย'&&t.period&&ps.includes(t.period)&&!NOT_OPS.includes(t.category)&&!F11RE.test(t.item));
  const fixed = G.map(([group,kind,f])=>{ const by = ps.map(p=>sumBy(fpays.filter(t=>t.period===p&&f(t)),t=>+t.amount));
    const i = by.indexOf(Math.max(...by,0)), ot = kind==='กึ่งคงที่';
    return {group, kind, amount: ot ? sumBy(by)/(by.length||1) : (by[i]||0), basis: ot ? 'เฉลี่ยบิล '+ps.map(thMon).join(' และ ') : (ps[i]?'บิล '+thMon(ps[i]):'—')}; });
  fixed.splice(4,0,{group:'เบี้ยเลี้ยงเหมาจ่าย ฉ.11',kind:'คงที่',amount:S.F11,basis:'อัตราเต็มที่ตั้งไว้'});
  const fxTot = sumBy(fixed.filter(r=>r.kind==='คงที่'),r=>r.amount), fxAll = sumBy(fixed,r=>r.amount);
  const f11 = tx.filter(t=>t.type==='จ่าย'&&F11RE.test(t.item)).sort((a,b)=>a.date<b.date?1:-1);
  const paidP = f11.filter(t=>t.period).map(t=>t.period).sort().pop();
  const owed = []; if (paidP) for (let p=ymAdd(paidP,1); p<cur; p=ymAdd(p,1)) owed.push(p);
  const fixedSum = {fixed_total:fxTot, with_ot:fxAll, f11_owed:owed.length*S.F11, owed, cover: fxAll ? usable/fxAll : null, cover_after: fxAll ? (usable-owed.length*S.F11)/fxAll : null, f11_last:f11[0]||null};
  const order = ['ใช้ได้จริง','ผูกวัตถุประสงค์','เงินสด/เช็คในมือ'], tl = balSum(last);
  const accounts = bal.filter(b=>b.date===last).map(b=>{ const s = prevEnd ? +((bal.find(x=>x.date===prevEnd&&x.account===b.account)||{balance:0}).balance) : null;
    return {account:b.account, group:b.group, mid:s, end:+b.balance, change: s==null?null:+b.balance-s, share: tl ? +b.balance/tl : 0}; })
    .sort((a,b)=>order.indexOf(a.group)-order.indexOf(b.group)||b.end-a.end);
  const top = tx.filter(t=>t.type==='จ่าย'&&t.date.slice(0,7)===cur&&!NOT_OPS.includes(t.category)).sort((a,b)=>b.amount-a.amount).slice(0,10);
  return {K, monthly, BE:BEo, S, daily, rec_cat:catTable('รับ'), pay_cat:catTable('จ่าย'),
    periods:Object.values(periods).sort((a,b)=>a.period<b.period?-1:1), vendors:Object.values(vend).sort((a,b)=>b.amount-a.amount).slice(0,10),
    fixed, fixedSum, accounts, top, months};
}
function thMon(ym){ if(!ym) return '—'; return TH_MON[+ym.slice(5,7)-1]+' '+String(+ym.slice(0,4)+543).slice(2); }


return {parse401, parse407, reconcile, categorize, CAT, NOT_OPS};
})();
