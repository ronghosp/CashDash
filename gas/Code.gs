/**
 * Dashboard เงินคงเหลือประจำวัน (401 + 407) — รพ.ร้องกวาง
 * VERSION 1.1.0 — หน้าเว็บบน GitHub Pages + GAS เป็น JSON API (doPost) + Google Sheet เก็บข้อมูล
 * 1.1.0: รับไฟล์ผ่านโฟลเดอร์ Google Drive — ตรวจวันละครั้ง (07:00) + ปุ่มประมวลผลทันที + อีเมลสรุปถึง ผอ.
 *        ต้องเปิด Services › Drive API และใช้ไฟล์ Parse.gs คู่กัน
 * 1.2.0: แผน / สิ่งที่ต้องทำ (ชีต Plans — ผู้บริหารเท่านั้น) + แผนรับ-จ่ายเงินสำหรับคาดการณ์เงินคงเหลือ
 * 1.4.0: เก็บไฟล์ในโฟลเดอร์ “ประมวลผลแล้ว” 1 เดือน แล้วย้ายลงถังขยะเอง (trigger cleanupDone วันละครั้ง ตี 3 — ล้างไฟล์อย่างเดียว ไม่อ่านไฟล์)
 * 1.3.2: ปุ่มประมวลผลกดได้เสมอ + ปุ่มตรวจโฟลเดอร์ (หน้าเว็บ)
 * 1.3.1: เลิกตรวจโฟลเดอร์อัตโนมัติทุกวัน — ผอ. กด “ประมวลผลตอนนี้” เอง (ลบ trigger เดิมให้อัตโนมัติ)
 * 1.3.0: รายงานการเงินรายเดือน (เงินคงเหลือรายสัปดาห์ / รับ-จ่ายเงินบำรุงรายเดือน / หนี้ค้างชำระรายใบ) วางในโฟลเดอร์ Drive เดียวกัน
 *        ชีต MSnap, MTx, AP, MFiles — ผู้บริหารเท่านั้น (server ไม่ส่งข้อมูลนี้ให้บทบาทการเงิน)
 * การเงิน: อัปโหลดไฟล์ 401/407 (หน้าเว็บอ่านไฟล์ในเบราว์เซอร์ แล้วส่งข้อมูลที่จัดแล้วมาเก็บ)
 * ผอ. (admin): ดู dashboard ได้คนเดียว + จัดการผู้ใช้/ตั้งค่า
 * Login: Gmail + OTP ทางอีเมล → จำเครื่อง 30 วัน → PIN 6 หลัก ทุก 8 ชั่วโมง
 * วิธีติดตั้ง: ดู README.md
 */
const VERSION = '1.4.1';   // 1.4.1: ส่งเมลในชื่อ noreply@pscloudlab.com · 1.4.0: ลบไฟล์ที่ประมวลผลแล้วเกิน 1 เดือนอัตโนมัติ
const TZ = 'Asia/Bangkok';
const APP = 'Dashboard เงินคงเหลือ รพ.ร้องกวาง';

/* ======================= SCHEMA ======================= */
const S = {
  Tx:       {h:['id','วันที่','รับ/จ่าย','เลขที่เอกสาร','รายการ','ผู้ขาย/ผู้รับ','จำนวนเงิน','เดือนของบิล/บริการ','เดือนข้อมูล'],
             k:['id','date','type','doc','item','vendor','amount','period','month']},
  Bal:      {h:['วันที่','บัญชี','กลุ่ม','ยอดคงเหลือ','เดือนข้อมูล'], k:['date','account','group','balance','month']},
  Days:     {h:['วันที่','ยอดยกมา 401','รับ 401','จ่าย 401','ยอดยกไป 401','ยอดรวม 407','เดือนข้อมูล'], k:['date','open','rec','pay','close','total407','month']},
  Uploads:  {h:['เวลา','เดือนข้อมูล','ผู้อัปโหลด','ไฟล์ 401','ไฟล์ 407','จำนวนรายการ','จำนวนวัน','วันแรก','วันสุดท้าย','ข้อสังเกต (JSON)','ช่องทาง'],
             k:['ts','month','by','file401','file407','ntx','ndays','first','last','issues','source']},
  Rules:    {h:['id','รับ/จ่าย','คำค้น (regex)','หมวด','หมายเหตุ','ใช้งาน','เพิ่มโดย','เวลา'], k:['id','type','pattern','category','note','active','by','ts']},
  Overrides:{h:['id รายการ','หมวด','รายการ (อ้างอิง)','กำหนดโดย','เวลา'], k:['id','category','item','by','ts']},
  Plans:    {h:['id','ประเภท','เรื่อง','จำนวนเงิน','กำหนด','สถานะ','ผู้รับผิดชอบ','หมายเหตุ','บันทึกโดย','แก้ไขล่าสุด','เสร็จเมื่อ'],
             k:['id','kind','title','amount','due','status','owner','note','by','ts','doneAt']},
  MSnap:    {h:['ณ วันที่','ชีต','ส่วน','รายการ','กลุ่ม','จำนวนเงิน','ลำดับ'], k:['asof','sheet','sec','item','group','amount','ord']},
  MTx:      {h:['ปีงบ','เดือน','รับ/จ่าย','กลุ่มในไฟล์','รายการ','หมวด','จำนวนเงิน','เงินบัญชีอื่น'], k:['fy','month','type','group','item','cat','amount','other']},
  AP:       {h:['ณ วันที่','ลำดับ','วันที่','เลขที่เอกสาร','เจ้าหนี้','หมวด','จำนวนเงิน'], k:['asof','no','date','doc','vendor','cat','amount']},
  MFiles:   {h:['เวลา','ไฟล์','ผู้นำเข้า','ช่องทาง','สรุป','ข้อสังเกต (JSON)'], k:['ts','file','by','source','summary','issues']},
  Users:    {h:['อีเมล','ชื่อ','บทบาท','ใช้งาน','pinHash','pinSalt','pinFail','pinSetAt'], k:['email','name','role','active','pinHash','pinSalt','pinFail','pinSetAt']},
  Devices:  {h:['tokenHash','อีเมล','จำเครื่องถึง(ms)','PIN ถึง(ms)','OTP ยืนยันเมื่อ(ms)','สร้างเมื่อ','ใช้ล่าสุด'], k:['tokenHash','email','deviceUntil','sessionUntil','otpAt','created','lastUsed']},
  AuditLog: {h:['เวลา','ผู้ใช้','การกระทำ','รายละเอียด'], k:['ts','email','action','detail']}
};
const TEXT_COLS = {Tx:['id','date','type','doc','item','vendor','period','month'], Bal:['date','account','group','month'], Days:['date','month'],
  Uploads:['month','first','last','file401','file407'], Rules:['id','pattern'], Overrides:['id'], Plans:['id','due','doneAt'],
  MSnap:['asof','sheet','item'], MTx:['month','group','item'], AP:['asof','date','doc','vendor'], MFiles:['file']};
const DT_KEYS = ['ts','created','lastUsed','pinSetAt','doneAt'];
const ROLES = {admin:'ผู้บริหาร (ดู dashboard)', finance:'การเงิน (อัปโหลด)'};

function setup() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  Object.keys(S).forEach(n => {
    let sh = ss.getSheetByName(n);
    if (!sh) { sh = ss.insertSheet(n); sh.getRange(1,1,1,S[n].h.length).setValues([S[n].h]).setFontWeight('bold'); sh.setFrozenRows(1); }
    else if (sh.getLastColumn() < S[n].h.length) sh.getRange(1,1,1,S[n].h.length).setValues([S[n].h]).setFontWeight('bold');
    (TEXT_COLS[n]||[]).forEach(k => { const c = S[n].k.indexOf(k)+1; sh.getRange(1,c,sh.getMaxRows(),1).setNumberFormat('@'); });
  });
  const d = ss.getSheetByName('Sheet1') || ss.getSheetByName('แผ่น1'); if (d && ss.getSheets().length > 1 && d.getLastRow() === 0) ss.deleteSheet(d);
  const owner = (Session.getEffectiveUser().getEmail()||'').toLowerCase();
  if (owner && !rows_('Users').length) append_('Users', [{email:owner,name:'ผู้อำนวยการ',role:'admin',active:true,pinFail:0}]);
  ['Devices','AuditLog','Users'].forEach(n => ss.getSheetByName(n).hideSheet());
  const p = PropertiesService.getScriptProperties();
  const def = {DEVICE_DAYS:'30', PIN_HOURS:'8', PIN_MAX:'5', BE:'7500000', F11:'742000'};
  Object.keys(def).forEach(k => { if (!p.getProperty(k)) p.setProperty(k, def[k]); });
  const f = setupDrive_();
  rows_('Users').filter(u=>u.role==='finance' && isTrue_(u.active)).forEach(u=>shareFolder_(u.email,true));
  audit_(owner,'setup','ติดตั้ง v'+VERSION);
  return 'ติดตั้งเรียบร้อย — admin คนแรก: ' + owner + ' · โฟลเดอร์รับไฟล์: ' + f.getUrl() + ' · กด “ประมวลผลตอนนี้” ที่หน้าเว็บเมื่อต้องการอ่านไฟล์';
}

function doGet() {
  return ContentService.createTextOutput(JSON.stringify({ok:true, app:APP, version:VERSION, note:'API นี้ใช้คู่กับหน้าเว็บบน GitHub Pages'})).setMimeType(ContentService.MimeType.JSON);
}

/* ---------- JSON API ---------- */
function doPost(e) {
  const API = {requestOtp, verifyOtp, setPin, unlock, whoami, logout, forgetDevice, loadAll, getAudit,
    saveMonth, deleteMonth, processDriveNow, saveMonthly, deleteMonthlyFile, savePlanItem, deletePlanItem, setOverride, clearOverride, addRule, updateRule, deleteRule,
    addUser, updateUser, deleteUser, resetPin, saveSettings, forceLogoutAll};
  let out;
  try {
    const b = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    if (!Object.prototype.hasOwnProperty.call(API, b.fn)) err_('ไม่รู้จักคำสั่ง');
    out = {ok:true, result: API[b.fn].apply(null, Array.isArray(b.args) ? b.args : [])};
  } catch (x) { out = {ok:false, error: String(x && x.message || x).replace(/^Error:\s*/,'')}; }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

/* ======================= SHEET HELPERS ======================= */
function sh_(n){ return SpreadsheetApp.getActiveSpreadsheet().getSheetByName(n); }
function rows_(n){
  const sh = sh_(n), K = S[n].k; if (!sh || sh.getLastRow()<2) return [];
  return sh.getRange(2,1,sh.getLastRow()-1,K.length).getValues().map((v,i)=>{
    const o = {_r:i+2}; K.forEach((k,j)=>{ let x = v[j];
      if (x instanceof Date) x = Utilities.formatDate(x,TZ, DT_KEYS.indexOf(k)>=0?'yyyy-MM-dd HH:mm:ss':(k==='period'||k==='month'?'yyyy-MM':'yyyy-MM-dd'));
      else if (typeof x === 'string' && /^'[=+\-@]/.test(x)) x = x.slice(1);
      o[k] = x; }); return o;
  }).filter(o => o[K[0]] !== '' && o[K[0]] != null);
}
function safe_(v){ return (typeof v === 'string' && /^[=+\-@]/.test(v)) ? "'" + v : v; }   // กันข้อความถูกตีความเป็นสูตร
function toRow_(n,o){ const T=TEXT_COLS[n]||[]; return S[n].k.map(k => o[k]==null ? '' : (T.indexOf(k)>=0 ? o[k] : safe_(o[k]))); }
function textFmt_(n, sh, r0, cnt){   // คอลัมน์ข้อความ (วันที่/เดือน/เลขที่เอกสาร) ต้องเป็น Plain text ไม่ให้ Sheets แปลงเป็นวันที่
  if (sh.getMaxRows() < r0+cnt-1) sh.insertRowsAfter(sh.getMaxRows(), r0+cnt-1-sh.getMaxRows());
  (TEXT_COLS[n]||[]).forEach(k => sh.getRange(r0, S[n].k.indexOf(k)+1, cnt, 1).setNumberFormat('@'));
}
function append_(n, list){ if (!list.length) return; const sh=sh_(n), r0=sh.getLastRow()+1; textFmt_(n,sh,r0,list.length); sh.getRange(r0,1,list.length,S[n].k.length).setValues(list.map(o=>toRow_(n,o))); }
function write_(n,o){ sh_(n).getRange(o._r,1,1,S[n].k.length).setValues([toRow_(n,o)]); }
function delRow_(n,r){ sh_(n).deleteRow(r); }
function find_(n,k,v){ return rows_(n).find(o => String(o[k])===String(v)); }
function rewrite_(n, list){   // เขียนทั้งชีตใหม่ (ใช้ตอนแทนที่ข้อมูลรายเดือน)
  const sh = sh_(n), w = S[n].k.length;
  if (sh.getLastRow() > 1) sh.getRange(2,1,sh.getLastRow()-1,w).clearContent();
  if (list.length) { textFmt_(n,sh,2,list.length); sh.getRange(2,1,list.length,w).setValues(list.map(o=>toRow_(n,o))); }
}
function lock_(fn){ const l=LockService.getScriptLock(); l.waitLock(30000); try { return fn(); } finally { l.releaseLock(); } }
function nowTxt_(){ return Utilities.formatDate(new Date(),TZ,'yyyy-MM-dd HH:mm:ss'); }
function audit_(email,action,detail){ try { append_('AuditLog',[{ts:nowTxt_(),email:email||'',action:action,detail:String(detail||'').slice(0,4000)}]); } catch(e){} }
function sha_(s){ return Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, s, Utilities.Charset.UTF_8).map(b=>('0'+(b&255).toString(16)).slice(-2)).join(''); }
function cfg_(){ const p=PropertiesService.getScriptProperties();
  return {DEVICE_DAYS:+p.getProperty('DEVICE_DAYS')||30, PIN_HOURS:+p.getProperty('PIN_HOURS')||8, PIN_MAX:+p.getProperty('PIN_MAX')||5,
          BE:+p.getProperty('BE')||7500000, F11:+p.getProperty('F11')||742000}; }
function str_(v){ return String(v==null?'':v).trim(); }
function num_(v){ const n=Number(v); return isFinite(n)?n:0; }
function err_(m){ throw new Error(m); }
function isTrue_(v){ return v===true || String(v).toUpperCase()==='TRUE'; }

/* ======================= AUTH ======================= */
function user_(email){ const u = find_('Users','email',str_(email).toLowerCase()); return u && isTrue_(u.active) ? u : null; }
function device_(token){
  if (!token) return null;
  const d = find_('Devices','tokenHash',sha_(token));
  return d && Number(d.deviceUntil) > Date.now() ? d : null;
}
function auth_(token, roles){
  const d = device_(token); if (!d) err_('AUTH_OTP');
  const u = user_(d.email); if (!u) err_('AUTH_OTP');
  if (!u.pinHash || Number(d.sessionUntil) < Date.now()) err_('AUTH_PIN');
  if (roles && roles.indexOf(u.role)<0) err_('ไม่มีสิทธิ์ทำรายการนี้');
  return u;
}
function requestOtp(email){
  email = str_(email).toLowerCase();
  if (!/^[^@\s]+@gmail\.com$/.test(email)) err_('กรุณาใช้อีเมล @gmail.com');
  const u = user_(email); if (!u) err_('อีเมลนี้ยังไม่มีสิทธิ์ใช้งาน — ติดต่อผู้ดูแลระบบ');
  const c = CacheService.getScriptCache();
  if (c.get('otpwait_'+email)) err_('เพิ่งส่ง OTP ไปแล้ว — รอ 1 นาทีก่อนขอใหม่');
  const code = String(Math.floor(100000 + Math.random()*900000));
  c.put('otp_'+email, JSON.stringify({h:sha_(code+email), tries:0}), 600);
  c.put('otpwait_'+email, '1', 60);
  otpSendEmail_({to:email, subject:'รหัส OTP '+APP+': '+code,
    htmlBody:'<div style="font-family:Sarabun,Tahoma,sans-serif;font-size:16px">รหัส OTP สำหรับเข้าสู่ระบบ '+APP+'<br><br><b style="font-size:28px;letter-spacing:6px">'+code+'</b><br><br>รหัสมีอายุ 10 นาที — หากคุณไม่ได้ขอรหัสนี้ ไม่ต้องดำเนินการใด ๆ</div>'});
  return {ok:true};
}
function verifyOtp(email, code, remember){
  email = str_(email).toLowerCase();
  const c = CacheService.getScriptCache(), raw = c.get('otp_'+email);
  if (!raw) err_('OTP หมดอายุ — กรุณาขอรหัสใหม่');
  const o = JSON.parse(raw);
  if (o.h !== sha_(str_(code)+email)) {
    o.tries++; if (o.tries>=5) { c.remove('otp_'+email); err_('OTP ผิดเกิน 5 ครั้ง — กรุณาขอรหัสใหม่'); }
    c.put('otp_'+email, JSON.stringify(o), 600); err_('OTP ไม่ถูกต้อง');
  }
  c.remove('otp_'+email);
  const u = user_(email); if (!u) err_('อีเมลนี้ยังไม่มีสิทธิ์ใช้งาน');
  const C = cfg_(), now = Date.now();
  const token = Utilities.getUuid().replace(/-/g,'') + Utilities.getUuid().replace(/-/g,'');
  return lock_(() => {
    cleanDevices_();
    append_('Devices',[{tokenHash:sha_(token), email:email, deviceUntil: now + (remember ? C.DEVICE_DAYS*864e5 : C.PIN_HOURS*36e5),
      sessionUntil:0, otpAt:now, created:nowTxt_(), lastUsed:nowTxt_()}]);
    if (Number(u.pinFail)) { u.pinFail = 0; write_('Users',u); }
    audit_(email,'login-otp', remember?'จำเครื่อง '+C.DEVICE_DAYS+' วัน':'ไม่จำเครื่อง');
    return {token:token, needPin: !u.pinHash};
  });
}
function setPin(token, pin){
  const d = device_(token); if (!d) err_('AUTH_OTP');
  const u = user_(d.email); if (!u) err_('AUTH_OTP');
  if (Date.now() - Number(d.otpAt) > 15*60e3) err_('AUTH_OTP');
  pin = str_(pin);
  if (!/^\d{6}$/.test(pin)) err_('PIN ต้องเป็นตัวเลข 6 หลัก');
  if (/^(\d)\1{5}$/.test(pin) || '0123456789'.indexOf(pin)>=0 || '9876543210'.indexOf(pin)>=0) err_('PIN ง่ายเกินไป (เช่น 111111, 123456)');
  return lock_(() => {
    const salt = Utilities.getUuid();
    u.pinSalt = salt; u.pinHash = sha_(salt+pin); u.pinFail = 0; u.pinSetAt = nowTxt_(); write_('Users',u);
    startSession_(d); audit_(u.email,'set-pin','');
    return whoami(token);
  });
}
function unlock(token, pin){
  const d = device_(token); if (!d) err_('AUTH_OTP');
  const u = user_(d.email); if (!u) err_('AUTH_OTP');
  if (!u.pinHash) err_('AUTH_OTP');
  const C = cfg_();
  return lock_(() => {
    if (sha_(u.pinSalt + str_(pin)) !== u.pinHash) {
      u.pinFail = num_(u.pinFail)+1; write_('Users',u);
      if (u.pinFail >= C.PIN_MAX) { removeDevicesOf_(u.email); audit_(u.email,'pin-lock','PIN ผิดครบ '+C.PIN_MAX+' ครั้ง'); err_('AUTH_OTP:PIN ผิดครบ '+C.PIN_MAX+' ครั้ง — กรุณายืนยันด้วย OTP ใหม่'); }
      err_('PIN ไม่ถูกต้อง (เหลือ '+(C.PIN_MAX-u.pinFail)+' ครั้ง)');
    }
    if (num_(u.pinFail)) { u.pinFail = 0; write_('Users',u); }
    startSession_(d);
    return whoami(token);
  });
}
function startSession_(d){ d.sessionUntil = Math.min(Date.now() + cfg_().PIN_HOURS*36e5, Number(d.deviceUntil)); d.lastUsed = nowTxt_(); write_('Devices',d); }
function whoami(token){
  const d = device_(token); if (!d) return {state:'none'};
  const u = user_(d.email); if (!u) return {state:'none'};
  const base = {email:u.email, name:u.name, role:u.role, deviceUntil:Number(d.deviceUntil), sessionUntil:Number(d.sessionUntil)};
  if (!u.pinHash) return Object.assign(base,{state: Date.now()-Number(d.otpAt) < 15*60e3 ? 'setpin' : 'none'});
  if (Number(d.sessionUntil) < Date.now()) return Object.assign(base,{state:'pin'});
  return Object.assign(base,{state:'ok'});
}
function logout(token){ const d=device_(token); if (d) lock_(()=>{ d.sessionUntil=0; write_('Devices',d); }); return {ok:true}; }
function forgetDevice(token){ const d=device_(token); if (d) lock_(()=>delRow_('Devices',d._r)); return {ok:true}; }
function removeDevicesOf_(email){ rows_('Devices').filter(d=>d.email===email).reverse().forEach(d=>delRow_('Devices',d._r)); }
function cleanDevices_(){ const now=Date.now(); rows_('Devices').filter(d=>Number(d.deviceUntil)<now).reverse().forEach(d=>delRow_('Devices',d._r)); }

/* ======================= DATA OUT ======================= */
const strip_ = o => { const x = Object.assign({}, o); delete x._r; return x; };
function boot_(u){
  const C = cfg_(), admin = u.role === 'admin';
  const out = {me:{email:u.email,name:u.name,role:u.role}, version:VERSION,
    settings:{BE:C.BE, F11:C.F11, DEVICE_DAYS:C.DEVICE_DAYS, PIN_HOURS:C.PIN_HOURS, PIN_MAX:C.PIN_MAX},
    tx: rows_('Tx').map(r=>({id:str_(r.id),date:str_(r.date),type:r.type,doc:str_(r.doc),item:str_(r.item),vendor:str_(r.vendor),amount:num_(r.amount),period:str_(r.period)})),
    days: rows_('Days').map(r=>({date:str_(r.date),open:r.open===''?null:num_(r.open),rec:num_(r.rec),pay:num_(r.pay),close:r.close===''?null:num_(r.close),total407:r.total407===''?null:num_(r.total407)})),
    uploads: rows_('Uploads').map(r=>{ const x=strip_(r); x.ts=str_(r.ts); x.source=str_(r.source)||'หน้าเว็บ'; try{ x.issues=JSON.parse(r.issues||'[]'); }catch(e){ x.issues=[]; } return x; }).reverse(),
    rules: rows_('Rules').map(r=>({id:str_(r.id),type:r.type,pattern:str_(r.pattern),category:r.category,note:r.note,active:isTrue_(r.active),by:r.by,ts:str_(r.ts)})),
    overrides: rows_('Overrides').map(r=>({id:str_(r.id),category:r.category,item:r.item,by:r.by,ts:str_(r.ts)}))};
  out.drive = driveInfo_();
  if (admin) {
    out.bal = rows_('Bal').map(r=>({date:str_(r.date),account:r.account,group:r.group,balance:num_(r.balance)}));
    out.plans = rows_('Plans').map(r=>({id:str_(r.id),kind:str_(r.kind),title:str_(r.title),amount:r.amount===''?null:num_(r.amount),due:str_(r.due),
      status:str_(r.status)||'รอดำเนินการ',owner:str_(r.owner),note:str_(r.note),by:str_(r.by),ts:str_(r.ts),doneAt:str_(r.doneAt)}));
    Object.assign(out, monthlyOut_());
    out.users = rows_('Users').map(r=>({email:r.email,name:r.name,role:r.role,active:isTrue_(r.active),hasPin:!!r.pinHash}));
  }
  return out;
}
function loadAll(token, webUrl){
  const u = auth_(token,['admin','finance']);
  stopDaily_();
  try { ensureCleanup_(); } catch(e){}
  const p = PropertiesService.getScriptProperties();
  if (webUrl && /^https:\/\//.test(webUrl) && p.getProperty('WEB_URL') !== webUrl) p.setProperty('WEB_URL', String(webUrl).slice(0,300));
  return boot_(u);
}
function getAudit(token){ auth_(token,['admin']); return rows_('AuditLog').slice(-500).reverse().map(a=>({ts:str_(a.ts),email:a.email,action:a.action,detail:a.detail})); }

/* ======================= อัปโหลดข้อมูลรายเดือน ======================= */
function saveMonth(token, p){
  const u = auth_(token,['admin','finance']);
  const r = saveMonthCore_(u.email, p, 'หน้าเว็บ');
  return {ok:true, replaced:r.replaced, data:boot_(u)};
}
function saveMonthCore_(by, p, source){
  const month = str_(p && p.month);
  if (!/^\d{4}-\d{2}$/.test(month)) err_('เดือนข้อมูลไม่ถูกต้อง');
  const tx = (p.tx||[]), bal = (p.bal||[]), days = (p.days||[]);
  if (!tx.length || !bal.length) err_('ไม่มีข้อมูลในไฟล์ (ต้องมีทั้ง 401 และ 407)');
  const inM = d => str_(d).slice(0,7) === month;
  if (!tx.every(t=>inM(t.date)) || !bal.every(b=>inM(b.date)) || !days.every(d=>inM(d.date))) err_('ไฟล์มีข้อมูลหลายเดือนปนกัน — อัปโหลดทีละเดือน');
  return lock_(() => {
    const keep = n => rows_(n).filter(r => str_(r.month) !== month).map(strip_);
    const had = rows_('Tx').some(r => str_(r.month) === month);
    rewrite_('Tx', keep('Tx').concat(tx.map(t=>({id:str_(t.id),date:t.date,type:t.type==='รับ'?'รับ':'จ่าย',doc:str_(t.doc),item:str_(t.item),vendor:str_(t.vendor),amount:num_(t.amount),period:str_(t.period),month:month})))
      .sort((a,b)=>a.date<b.date?-1:a.date>b.date?1:0));
    rewrite_('Bal', keep('Bal').concat(bal.map(b=>({date:b.date,account:str_(b.account),group:str_(b.group),balance:num_(b.balance),month:month})))
      .sort((a,b)=>a.date<b.date?-1:a.date>b.date?1:0));
    rewrite_('Days', keep('Days').concat(days.map(d=>({date:d.date,open:d.open,rec:num_(d.rec),pay:num_(d.pay),close:d.close,total407:d.total407,month:month})))
      .sort((a,b)=>a.date<b.date?-1:1));
    const ds = days.map(d=>d.date).concat(bal.map(b=>b.date)).sort();
    append_('Uploads',[{ts:nowTxt_(),month:month,by:by,file401:str_(p.file401),file407:str_(p.file407),ntx:tx.length,ndays:new Set(bal.map(b=>b.date)).size,
      first:ds[0]||'',last:ds[ds.length-1]||'',issues:JSON.stringify(p.issues||[]).slice(0,45000),source:source||''}]);
    audit_(by, (had?'อัปโหลดแทนที่':'อัปโหลด')+' ('+source+')', month+' · '+tx.length+' รายการ');
    return {replaced:had};
  });
}
function deleteMonth(token, month){
  const u = auth_(token,['admin']); month = str_(month);
  return lock_(() => {
    ['Tx','Bal','Days'].forEach(n => rewrite_(n, rows_(n).filter(r => str_(r.month) !== month).map(strip_)));
    audit_(u.email,'ลบข้อมูลเดือน',month); return {ok:true, data:boot_(u)};
  });
}

/* ======================= จัดหมวด ======================= */
function setOverride(token, id, category, item){
  const u = auth_(token,['admin','finance']); id = str_(id); category = str_(category);
  if (!id || !category) err_('ข้อมูลไม่ครบ');
  return lock_(() => {
    const r = find_('Overrides','id',id);
    if (r) { r.category = category; r.by = u.email; r.ts = nowTxt_(); write_('Overrides',r); }
    else append_('Overrides',[{id:id,category:category,item:str_(item).slice(0,300),by:u.email,ts:nowTxt_()}]);
    audit_(u.email,'กำหนดหมวด',str_(item).slice(0,120)+' → '+category); return {ok:true, data:boot_(u)};
  });
}
function clearOverride(token, id){
  const u = auth_(token,['admin','finance']);
  return lock_(() => { const r = find_('Overrides','id',str_(id)); if (r) delRow_('Overrides', r._r); return {ok:true, data:boot_(u)}; });
}
function checkRule_(r){
  if (['รับ','จ่าย','ทั้งหมด'].indexOf(r.type)<0) err_('เลือกรับ/จ่าย');
  if (!str_(r.pattern)) err_('ใส่คำค้น');
  try { new RegExp(r.pattern,'i'); } catch(e) { err_('คำค้นไม่ถูกต้อง: '+e.message); }
  if (!str_(r.category)) err_('เลือกหมวด');
}
function addRule(token, r){
  const u = auth_(token,['admin','finance']); checkRule_(r);
  return lock_(() => {
    append_('Rules',[{id:'R'+Date.now().toString(36),type:r.type,pattern:str_(r.pattern),category:str_(r.category),note:str_(r.note),active:true,by:u.email,ts:nowTxt_()}]);
    audit_(u.email,'เพิ่มกฎ',r.type+' /'+r.pattern+'/ → '+r.category); return {ok:true, data:boot_(u)};
  });
}
function updateRule(token, id, r){
  const u = auth_(token,['admin','finance']);
  return lock_(() => {
    const x = find_('Rules','id',str_(id)); if (!x) err_('ไม่พบกฎ');
    const n = Object.assign({}, x, r||{}); checkRule_(n);
    x.type=n.type; x.pattern=str_(n.pattern); x.category=str_(n.category); x.note=str_(n.note); x.active=isTrue_(n.active); x.by=u.email; x.ts=nowTxt_();
    write_('Rules',x); audit_(u.email,'แก้กฎ',id+' /'+x.pattern+'/ → '+x.category+(x.active?'':' (ปิด)')); return {ok:true, data:boot_(u)};
  });
}
function deleteRule(token, id){
  const u = auth_(token,['admin','finance']);
  return lock_(() => { const x = find_('Rules','id',str_(id)); if (!x) err_('ไม่พบกฎ'); delRow_('Rules',x._r); audit_(u.email,'ลบกฎ',x.pattern); return {ok:true, data:boot_(u)}; });
}

/* ======================= ADMIN: ผู้ใช้ / ตั้งค่า ======================= */
function addUser(token, email, name, role){
  const u = auth_(token,['admin']); email = str_(email).toLowerCase();
  return lock_(()=>{
    if (!/^[^@\s]+@gmail\.com$/.test(email)) err_('ต้องเป็นอีเมล @gmail.com');
    if (find_('Users','email',email)) err_('มีอีเมลนี้แล้ว');
    append_('Users',[{email:email,name:str_(name)||email,role:role==='admin'?'admin':'finance',active:true,pinFail:0}]);
    if (role!=='admin') shareFolder_(email,true);
    audit_(u.email,'เพิ่มผู้ใช้',email+' '+role); return {ok:true,data:boot_(u)};
  });
}
function updateUser(token, email, field, value){
  const u = auth_(token,['admin']);
  return lock_(()=>{
    const r = find_('Users','email',email); if (!r) err_('ไม่พบผู้ใช้');
    const admins = () => rows_('Users').filter(x=>x.role==='admin' && isTrue_(x.active));
    if (field==='name') r.name = str_(value);
    else if (field==='role' || field==='active'){
      if (field==='role') r.role = value==='admin'?'admin':'finance'; else r.active = !!value;
      write_('Users',r);
      if (!admins().length){ if (field==='role') r.role='admin'; else r.active=true; write_('Users',r); err_('ต้องมีผู้บริหาร (admin) ที่ใช้งานอย่างน้อย 1 คน'); }
      if (field==='active' && !value) removeDevicesOf_(r.email);
      shareFolder_(r.email, r.role==='finance' && isTrue_(r.active));
    } else err_('field ไม่ถูกต้อง');
    write_('Users',r); audit_(u.email,'แก้ผู้ใช้',email+' '+field+' → '+value);
    return {ok:true,data:boot_(u)};
  });
}
function deleteUser(token, email){
  const u = auth_(token,['admin']);
  return lock_(()=>{
    if (email===u.email) err_('ลบบัญชีตัวเองไม่ได้');
    const r = find_('Users','email',email); if (!r) err_('ไม่พบผู้ใช้');
    removeDevicesOf_(email); shareFolder_(email,false); delRow_('Users', find_('Users','email',email)._r); audit_(u.email,'ลบผู้ใช้',email);
    return {ok:true,data:boot_(u)};
  });
}
function resetPin(token, email){
  const u = auth_(token,['admin']);
  return lock_(()=>{
    const r = find_('Users','email',email); if (!r) err_('ไม่พบผู้ใช้');
    r.pinHash=''; r.pinSalt=''; r.pinFail=0; write_('Users',r); removeDevicesOf_(email);
    audit_(u.email,'รีเซ็ต PIN',email); return {ok:true,data:boot_(u)};
  });
}
function saveSettings(token, s){
  const u = auth_(token,['admin']);
  const d=Number(s.DEVICE_DAYS), h=Number(s.PIN_HOURS), m=Number(s.PIN_MAX), be=Number(s.BE), f=Number(s.F11);
  if (!(d>=1&&d<=90) || !(h>=1&&h<=24) || !(m>=3&&m<=10)) err_('ค่าไม่ถูกต้อง (จำเครื่อง 1–90 วัน, PIN 1–24 ชม., ผิดได้ 3–10 ครั้ง)');
  if (!(be>0) || !(f>=0)) err_('จุดคุ้มทุน / ฉ.11 ไม่ถูกต้อง');
  PropertiesService.getScriptProperties().setProperties({DEVICE_DAYS:String(d),PIN_HOURS:String(h),PIN_MAX:String(m),BE:String(be),F11:String(f)});
  audit_(u.email,'ตั้งค่า',JSON.stringify({d,h,m,be,f}));
  return {ok:true,data:boot_(u)};
}
function forceLogoutAll(token){
  const u = auth_(token,['admin']);
  return lock_(()=>{ const sh=sh_('Devices'); if (sh.getLastRow()>1) sh.deleteRows(2, sh.getLastRow()-1); audit_(u.email,'บังคับออกจากระบบทุกเครื่อง',''); return {ok:true}; });
}

/* ======================= รับไฟล์ผ่าน Google Drive (v1.1.0) ======================= */
const XL_MIME = ['application/vnd.openxmlformats-officedocument.spreadsheetml.sheet','application/vnd.ms-excel'];
function folder_(key){ const id = PropertiesService.getScriptProperties().getProperty(key); if (!id) return null; try { return DriveApp.getFolderById(id); } catch(e){ return null; } }
function setupDrive_(){
  if (typeof Drive === 'undefined') err_('ยังไม่ได้เปิด Drive API — ใน Apps Script กด Services (+) › เลือก Drive API › Add แล้วรัน setup ใหม่');
  const p = PropertiesService.getScriptProperties();
  let inbox = folder_('FOLDER_ID'), done = folder_('DONE_ID');
  if (!inbox) { inbox = DriveApp.createFolder('CashDash รับไฟล์ 401-407 รพ.ร้องกวาง'); p.setProperty('FOLDER_ID', inbox.getId());
    inbox.setDescription(INBOX_DESC_); }
  if (!done) { done = inbox.createFolder('ประมวลผลแล้ว'); p.setProperty('DONE_ID', done.getId()); done.setDescription(DONE_DESC_); }
  stopDaily_(true);   // v1.3.1: ไม่ตั้งเวลาอ่านอัตโนมัติ
  ensureCleanup_();   // v1.4.0: ตั้งเวลาล้างไฟล์เก่า (ไม่อ่านไฟล์)
  return inbox;
}
function shareFolder_(email, on){
  const f = folder_('FOLDER_ID'); if (!f || !email) return;
  try { if (on) f.addEditor(email); else f.removeEditor(email); } catch(e) {}
}
function inboxFiles_(){
  const f = folder_('FOLDER_ID'); if (!f) return [];
  const out = [], it = f.getFiles();
  while (it.hasNext()) { const x = it.next(); if (XL_MIME.indexOf(x.getMimeType())>=0 && !x.isTrashed()) out.push(x); }
  return out;
}
function driveInfo_(){
  const f = folder_('FOLDER_ID'); if (!f) return {ready:false};
  let last = null; try { last = JSON.parse(PropertiesService.getScriptProperties().getProperty('DRIVE_LAST')||'null'); } catch(e){}
  let clean = null; try { clean = JSON.parse(PropertiesService.getScriptProperties().getProperty('CLEAN_LAST')||'null'); } catch(e){}
  return {ready:true, url:f.getUrl(), files: inboxFiles_().map(x=>({name:x.getName(), updated:Utilities.formatDate(x.getLastUpdated(),TZ,'yyyy-MM-dd HH:mm')})), last:last, keepDays:KEEP_DAYS, clean:clean};
}
/* แปลง Excel เป็น Google Sheet ชั่วคราว อ่านค่าทุกชีต แล้วทิ้งไฟล์ชั่วคราว */
function readXlsx_(file){
  const done = folder_('DONE_ID');
  const meta = {name:'_tmp_'+file.getName(), mimeType:MimeType.GOOGLE_SHEETS}; if (done) meta.parents = [done.getId()];
  const tmp = Drive.Files.copy(meta, file.getId());
  try {
    const ss = SpreadsheetApp.openById(tmp.id), wb = {SheetNames:[], Sheets:{}, __tz: ss.getSpreadsheetTimeZone()};
    ss.getSheets().forEach(sh => { const n = sh.getName(), r = sh.getLastRow(), c = sh.getLastColumn();
      wb.SheetNames.push(n); wb.Sheets[n] = {__rows: r && c ? sh.getRange(1,1,r,c).getValues() : []}; });
    return wb;
  } finally { try { DriveApp.getFileById(tmp.id).setTrashed(true); } catch(e){} }
}
function kindOf_(wb){
  const t = wb.SheetNames.slice(0,3).map(n => wb.Sheets[n].__rows.slice(0,40).map(r=>r.join(' ')).join(' ')).join(' ');
  return /สมุดเงินสด/.test(t) ? '401' : /เงินคงเหลือประจำวัน/.test(t) ? '407' : '';
}
function monthOf_(dates){ const ms = Array.from(new Set(dates.map(d=>String(d).slice(0,7)))); return ms.length===1 ? ms[0] : (ms.length ? 'หลายเดือน: '+ms.join(', ') : ''); }

// v1.3.1: เลิกอ่านอัตโนมัติ — ถ้า trigger เดิมยังทำงาน จะลบตัวเองโดยไม่อ่านไฟล์
function dailyDrive(){ stopDaily_(true); }
function stopDaily_(force){
  const p = PropertiesService.getScriptProperties();
  if (!force && p.getProperty('NO_DAILY')) return;
  try { ScriptApp.getProjectTriggers().filter(t=>t.getHandlerFunction()==='dailyDrive').forEach(t=>ScriptApp.deleteTrigger(t)); p.setProperty('NO_DAILY','1'); } catch(e){}
}
/* ======================= v1.4.0: ล้างไฟล์ในโฟลเดอร์ “ประมวลผลแล้ว” ======================= */
// ข้อมูลอยู่ในชีตแล้ว ไฟล์ในโฟลเดอร์นี้เป็นต้นฉบับที่ระบบไม่อ่านซ้ำ → เก็บไว้ KEEP_DAYS วัน แล้วย้ายลงถังขยะ (Drive เก็บในถังขยะอีก 30 วัน กู้คืนได้)
// อายุไฟล์นับจากเวลาประมวลผลที่ระบบเติมหน้าชื่อไฟล์ (yyyyMMdd-HHmm) · ไฟล์ชั่วคราว _tmp_ ที่ค้างนับจากเวลาแก้ไขล่าสุด (เกิน 1 วัน)
// ไฟล์อื่นที่ไม่มีเวลาประมวลผลในชื่อ ระบบไม่แตะ · แตะเฉพาะไฟล์ในโฟลเดอร์ DONE_ID ไม่แตะโฟลเดอร์ โฟลเดอร์รับไฟล์ หรือชีต
const KEEP_DAYS = 30;
const INBOX_DESC_ = 'การเงินวางไฟล์ Excel 401 (สมุดเงินสด) และ 407 (เงินคงเหลือประจำวัน) และรายงานการเงินรายเดือนไว้ที่นี่ — ผอ. กดประมวลผลที่หน้าเว็บ แล้วระบบย้ายไฟล์ไปโฟลเดอร์ ประมวลผลแล้ว · ไฟล์ที่ประมวลผลแล้วเก็บไว้ 1 เดือน แล้วระบบลบเอง (อยู่ในถังขยะ Drive ต่ออีก 30 วัน กู้คืนได้)';
const DONE_DESC_ = 'ไฟล์ที่ระบบ CashDash ประมวลผลแล้ว (ข้อมูลบันทึกในชีตแล้ว) — เก็บไว้ 1 เดือนนับจากวันประมวลผลที่หน้าชื่อไฟล์ แล้วระบบย้ายลงถังขยะเอง (กู้คืนได้อีก 30 วัน)';
function stampDate_(name){
  const m = /^(\d{4})(\d{2})(\d{2})-(\d{2})(\d{2}) /.exec(String(name||''));
  if (!m) return null;
  const d = new Date(+m[1], +m[2]-1, +m[3], +m[4], +m[5]);
  return isNaN(d.getTime()) || d.getMonth() !== +m[2]-1 ? null : d;
}
function cleanupDone_(by){
  const r = {ts:nowTxt_(), trashed:[], failed:[], kept:0, skipped:0};
  const done = folder_('DONE_ID');
  if (!done) return r;
  const now = Date.now(), cut = now - KEEP_DAYS*864e5, tmpCut = now - 864e5, it = done.getFiles();
  while (it.hasNext()) {
    const f = it.next(); if (f.isTrashed()) continue;
    const name = f.getName(), d = stampDate_(name);
    let old;
    if (d) old = d.getTime() < cut;
    else if (/^_tmp_/.test(name)) old = f.getLastUpdated().getTime() < tmpCut;
    else { r.skipped++; continue; }
    if (!old) { r.kept++; continue; }
    try { f.setTrashed(true); r.trashed.push(name); } catch(e) { r.failed.push(name+' — '+String(e.message||e)); }
  }
  const p = PropertiesService.getScriptProperties(), failKey = r.failed.length ? sha_(r.failed.join('|')) : '';
  if (r.trashed.length || (failKey && failKey !== p.getProperty('CLEAN_FAIL'))) audit_(by, 'ลบไฟล์ประมวลผลแล้วเกิน '+KEEP_DAYS+' วัน',
    'ย้ายลงถังขยะ '+r.trashed.length+' ไฟล์'+(r.trashed.length?': '+r.trashed.join(', '):'')+(r.failed.length?' · ลบไม่ได้ '+r.failed.length+' ไฟล์: '+r.failed.join(' | '):''));
  try { p.setProperty('CLEAN_FAIL', failKey); p.setProperty('CLEAN_LAST', JSON.stringify({ts:r.ts, trashed:r.trashed.length, failed:r.failed.length, kept:r.kept, skipped:r.skipped})); } catch(e){}
  return r;
}
// trigger วันละครั้ง — ล้างไฟล์เก่าอย่างเดียว ไม่อ่านไฟล์ ไม่ประมวลผล
function cleanupDone(){ cleanupDone_('ระบบ (ล้างไฟล์อัตโนมัติ)'); }
// ตั้ง trigger + ข้อความโฟลเดอร์ + ล้างครั้งแรก (ทำครั้งเดียว ถูกเรียกจาก loadAll / setup / ประมวลผล)
function ensureCleanup_(force){
  const p = PropertiesService.getScriptProperties();
  if (!force && p.getProperty('CLEAN_V') === '1') return;
  if (!folder_('DONE_ID')) return;
  try {
    if (!ScriptApp.getProjectTriggers().some(t=>t.getHandlerFunction()==='cleanupDone'))
      ScriptApp.newTrigger('cleanupDone').timeBased().everyDays(1).atHour(3).inTimezone(TZ).create();
    try { const inbox = folder_('FOLDER_ID'); if (inbox) inbox.setDescription(INBOX_DESC_); } catch(e){}
    try { folder_('DONE_ID').setDescription(DONE_DESC_); } catch(e){}
    p.setProperty('CLEAN_V','1');
  } catch(e) { return; }
  cleanupDone_('ระบบ (ล้างครั้งแรก v'+VERSION+')');
}
// รันเองใน Apps Script ได้ ถ้าต้องการตั้งใหม่/ล้างทันที
function setupCleanup(){ ensureCleanup_(true); return PropertiesService.getScriptProperties().getProperty('CLEAN_LAST'); }

function processDriveNow(token){
  const u = auth_(token,['admin','finance']);
  const rep = processDrive_('Google Drive (กดโดย '+u.email+')');
  return {ok:true, report:rep, data:boot_(u)};
}
function processDrive_(by){
  const files = inboxFiles_(), rep = {ts:nowTxt_(), by:by, processed:[], waiting:[], errors:[], monthly:[]};
  if (!files.length) { saveLast_(rep); return rep; }
  const groups = {};   // month → {401:{file,p}, 407:{file,p}}
  files.sort((a,b)=>a.getLastUpdated()-b.getLastUpdated()).forEach(f => {
    try {
      const wb = readXlsx_(f);
      if (CD.kindMonthly_(wb)) { rep.monthly.push(importMonthlyFile_(f, wb, by)); return; }
      const k = kindOf_(wb);
      if (!k) { rep.errors.push({file:f.getName(), msg:'ไม่ใช่รายงาน 401 หรือ 407'}); return; }
      const p = k==='401' ? CD.parse401(wb) : CD.parse407(wb);
      const m = monthOf_(k==='401' ? p.tx.map(t=>t.date).concat(Object.keys(p.days)) : p.bal.map(b=>b.date));
      if (!/^\d{4}-\d{2}$/.test(m)) { rep.errors.push({file:f.getName(), msg: m ? 'ไฟล์มีข้อมูล'+m : 'อ่านข้อมูลในไฟล์ไม่ได้'}); return; }
      (groups[m] = groups[m] || {})[k] = {file:f, p:p};   // ไฟล์ใหม่กว่าของเดือนเดียวกันทับไฟล์เก่า
    } catch(e) { rep.errors.push({file:f.getName(), msg:String(e.message||e)}); }
  });
  const custom = rows_('Rules').map(r=>({type:r.type,pattern:str_(r.pattern),category:r.category,active:isTrue_(r.active)}));
  const ov = {}; rows_('Overrides').forEach(o => ov[str_(o.id)] = o.category);
  Object.keys(groups).sort().forEach(m => {
    const g = groups[m];
    if (!g['401'] || !g['407']) { rep.waiting.push({month:m, have:g['401']?'401':'407', file:(g['401']||g['407']).file.getName()}); return; }
    try {
      const a = g['401'].p, b = g['407'].p, first = Object.keys(a.days).sort()[0];
      const prev = rows_('Days').filter(d => str_(d.date) < first).map(d => ({date:str_(d.date), close: d.close===''?null:num_(d.close)})).sort((x,y)=>x.date<y.date?-1:1).pop() || null;
      const rc = CD.reconcile(a, b, prev);
      const issues = rc.issues.concat(a.warnings.concat(b.warnings).map(w => ({date:'', kind:'คำเตือน', msg:w})));
      CD.categorize(a.tx, custom, ov);
      const ops = a.tx.filter(t => CD.NOT_OPS.indexOf(t.category)<0);
      const sum = (arr) => arr.reduce((s,t)=>s+t.amount,0);
      const dts = Object.keys(b.totals).sort(), last = dts[dts.length-1];
      const usable = b.bal.filter(x => x.date===last && x.group==='ใช้ได้จริง').reduce((s,x)=>s+x.balance,0);
      const r = saveMonthCore_(by, {month:m, file401:g['401'].file.getName(), file407:g['407'].file.getName(),
        tx: a.tx.map(t => ({id:t.id,date:t.date,type:t.type,doc:t.doc,item:t.item,vendor:t.vendor,amount:t.amount,period:t.period})),
        bal: b.bal, days: rc.days.map(d => ({date:d.date,open:d.open,rec:d.rec,pay:d.pay,close:d.close,total407:b.totals[d.date]==null?null:b.totals[d.date]})), issues: issues}, 'Google Drive');
      const done = folder_('DONE_ID'), stamp = Utilities.formatDate(new Date(), TZ, 'yyyyMMdd-HHmm');
      [g['401'].file, g['407'].file].forEach(f => { try { f.setName(stamp+' '+f.getName()); if (done) f.moveTo(done); } catch(e){} });
      rep.processed.push({month:m, replaced:r.replaced, ntx:a.tx.length, ndays:rc.days.length, first:first, last:last, rec:sum(ops.filter(t=>t.type==='รับ')), pay:sum(ops.filter(t=>t.type==='จ่าย')),
        total:b.totals[last], usable:usable, issues:issues, pending:a.tx.filter(t=>t.category===CD.CAT.PEND).map(t=>t.item+' ('+fmtB_(t.amount)+')')});
    } catch(e) { rep.errors.push({file:m, msg:String(e.message||e)}); }
  });
  saveLast_(rep);
  try { ensureCleanup_(); cleanupDone_(by); } catch(e){}
  if (rep.processed.length || rep.monthly.length || rep.errors.length || (rep.waiting.length && by.indexOf('อัตโนมัติ')>=0)) mailReport_(rep);
  return rep;
}
function saveLast_(rep){
  const s = {ts:rep.ts, by:rep.by, processed:rep.processed.map(x=>x.month).concat((rep.monthly||[]).filter(x=>x.ok).map(x=>'รายงานรายเดือน '+x.file)), waiting:rep.waiting.map(x=>thMon_(x.month)+' (มีแค่ '+x.have+')'), errors:rep.errors.map(x=>x.file+': '+x.msg).concat((rep.monthly||[]).filter(x=>!x.ok).map(x=>x.file+': '+x.msg))};
  PropertiesService.getScriptProperties().setProperty('DRIVE_LAST', JSON.stringify(s).slice(0,8000));
}
const TH_M_ = ['ม.ค.','ก.พ.','มี.ค.','เม.ย.','พ.ค.','มิ.ย.','ก.ค.','ส.ค.','ก.ย.','ต.ค.','พ.ย.','ธ.ค.'];
function thMon_(ym){ return TH_M_[+ym.slice(5,7)-1]+' '+String(+ym.slice(0,4)+543).slice(2); }
function thDate_(d){ return d ? (+d.slice(8,10))+' '+thMon_(d.slice(0,7)) : ''; }
function fmtB_(v){ return Number(v||0).toLocaleString('en-US',{minimumFractionDigits:2,maximumFractionDigits:2}); }
function mailReport_(rep){
  const to = rows_('Users').filter(u => u.role==='admin' && isTrue_(u.active)).map(u => u.email).join(',');
  if (!to) return;
  const web = PropertiesService.getScriptProperties().getProperty('WEB_URL') || '';
  const esc = s => String(s==null?'':s).replace(/[&<>"]/g, c => ({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;'}[c]));
  const mil = v => (Number(v||0)/1e6).toFixed(2);
  let h = '<div style="font-family:Sarabun,Tahoma,sans-serif;font-size:15px;line-height:1.7;color:#16213a">';
  rep.processed.forEach(x => {
    h += '<h3 style="margin:14px 0 4px;color:#1e40af">อัปเดตข้อมูล '+thMon_(x.month)+(x.replaced?' (แทนที่ข้อมูลเดิม)':'')+'</h3>'+
      'ข้อมูล '+thDate_(x.first)+' – '+thDate_(x.last)+' · '+x.ndays+' วันทำการ · '+x.ntx+' รายการ<br>'+
      'เงินรวมทุกบัญชี ณ '+thDate_(x.last)+' <b>'+mil(x.total)+'</b> ล้านบาท · เงินใช้ได้จริง <b>'+mil(x.usable)+'</b> ล้านบาท<br>'+
      'รายรับจากการดำเนินงาน '+mil(x.rec)+' ล้าน · รายจ่ายจากการดำเนินงาน '+mil(x.pay)+' ล้าน<br>'+
      (x.issues.length ? '<span style="color:#b45309"><b>กระทบยอดไม่ลงตัว '+x.issues.length+' จุด</b></span><ul style="margin:4px 0">'+x.issues.slice(0,15).map(i=>'<li>'+esc((i.date?thDate_(i.date)+' · ':'')+i.kind+' '+i.msg)+'</li>').join('')+'</ul>'
        : '<span style="color:#15803d">✔ 401 กับ 407 ลงตัวทุกวัน</span><br>')+
      (x.pending.length ? 'รอจัดหมวด '+x.pending.length+' รายการ: '+esc(x.pending.slice(0,5).join(' · '))+(x.pending.length>5?' …':'')+'<br>' : '');
  });
  (rep.monthly||[]).forEach(x => {
    h += '<h3 style="margin:14px 0 4px;color:#1e40af">รายงานการเงินรายเดือน: '+esc(x.file)+'</h3>';
    if (!x.ok) { h += '<span style="color:#c0262d">นำเข้าไม่สำเร็จ: '+esc(x.msg)+'</span><br>'; return; }
    h += esc(x.summary)+'<br>'+(x.kpi ? 'ณ '+thDate_(x.kpi.asof)+' เงินบำรุงใช้ได้ <b>'+mil(x.kpi.usable)+'</b> ล้าน · หนี้ทั้งหมด <b>'+mil(x.kpi.debt)+'</b> ล้าน · ส่วนต่าง <b>'+(x.kpi.usable-x.kpi.debt>=0?'+':'−')+mil(Math.abs(x.kpi.usable-x.kpi.debt))+'</b> ล้าน<br>' : '')+
      (x.ap ? 'หนี้รายใบ ณ '+thDate_(x.ap.asof)+' '+x.ap.n+' ใบ '+mil(x.ap.total)+' ล้าน · ค้างเกิน 90 วัน '+mil(x.ap.over90)+' ล้าน · เกิน 1 ปี '+mil(x.ap.over365)+' ล้าน<br>' : '')+
      (x.issues.length ? '<span style="color:#b45309">ข้อสังเกต '+x.issues.length+' จุด</span><ul style="margin:4px 0">'+x.issues.slice(0,10).map(i=>'<li>'+esc(i)+'</li>').join('')+'</ul>' : '');
  });
  if (rep.waiting.length) h += '<h3 style="margin:14px 0 4px;color:#b45309">ไฟล์ยังไม่ครบคู่</h3><ul style="margin:4px 0">'+rep.waiting.map(w=>'<li>'+thMon_(w.month)+' มีแค่ '+w.have+' ('+esc(w.file)+')</li>').join('')+'</ul>';
  if (rep.errors.length) h += '<h3 style="margin:14px 0 4px;color:#c0262d">อ่านไฟล์ไม่ได้</h3><ul style="margin:4px 0">'+rep.errors.map(e=>'<li>'+esc(e.file)+': '+esc(e.msg)+'</li>').join('')+'</ul>';
  if (web) h += '<p><a href="'+esc(web)+'" style="background:#2563eb;color:#fff;padding:8px 16px;border-radius:8px;text-decoration:none">เปิด Dashboard</a></p>';
  h += '<p style="color:#5b6476;font-size:13px">'+esc(rep.by)+' · '+rep.ts+'</p></div>';
  const okM = (rep.monthly||[]).filter(x=>x.ok);
  const subj = rep.processed.length ? 'อัปเดตเงินคงเหลือ '+rep.processed.map(x=>thMon_(x.month)).join(', ')+(rep.processed.some(x=>x.issues.length)?' — มีจุดไม่ลงตัว':' — ลงตัว')+(okM.length?' + รายงานรายเดือน':'')
    : okM.length ? 'CashDash: อัปเดตรายงานการเงินรายเดือนแล้ว' : 'CashDash: ไฟล์ในโฟลเดอร์ Drive ยังประมวลผลไม่ได้';
  sendMail_({to:to, subject:subj, htmlBody:h});
}

/* ======================= แผน / สิ่งที่ต้องทำ (v1.2.0 — ผู้บริหารเท่านั้น) ======================= */
const PLAN_KINDS = ['งานที่ต้องทำ','แผนรับเงิน','แผนจ่ายเงิน'], PLAN_STATUS = ['รอดำเนินการ','กำลังดำเนินการ','เสร็จแล้ว','ยกเลิก'];
function ensure_(n){
  const ss = SpreadsheetApp.getActiveSpreadsheet(); let sh = ss.getSheetByName(n);
  if (!sh) { sh = ss.insertSheet(n); sh.getRange(1,1,1,S[n].h.length).setValues([S[n].h]).setFontWeight('bold'); sh.setFrozenRows(1); }
  return sh;
}
function savePlanItem(token, p){
  const u = auth_(token,['admin']); p = p || {};
  const kind = str_(p.kind), title = str_(p.title), due = str_(p.due), status = str_(p.status) || 'รอดำเนินการ';
  if (PLAN_KINDS.indexOf(kind)<0) err_('เลือกประเภท');
  if (!title) err_('ใส่เรื่อง');
  if (due && !/^\d{4}-\d{2}-\d{2}$/.test(due)) err_('วันที่กำหนดไม่ถูกต้อง');
  if (PLAN_STATUS.indexOf(status)<0) err_('สถานะไม่ถูกต้อง');
  const amt = (p.amount===''||p.amount==null) ? '' : Number(p.amount);
  if (amt!=='' && !(isFinite(amt) && amt>=0)) err_('จำนวนเงินไม่ถูกต้อง');
  if (kind!=='งานที่ต้องทำ' && amt==='') err_('แผนรับ/จ่ายเงินต้องใส่จำนวนเงิน');
  if (kind!=='งานที่ต้องทำ' && !due) err_('แผนรับ/จ่ายเงินต้องใส่วันที่คาดว่าจะรับ/จ่าย');
  return lock_(() => {
    ensure_('Plans');
    const now = nowTxt_();
    const x = p.id ? find_('Plans','id',str_(p.id)) : null;
    const o = x || {id:'P'+Date.now().toString(36)};
    const wasDone = x && x.status==='เสร็จแล้ว';
    Object.assign(o, {kind:kind, title:title.slice(0,300), amount:amt, due:due, status:status, owner:str_(p.owner).slice(0,100), note:str_(p.note).slice(0,1000), by:u.email, ts:now,
      doneAt: status==='เสร็จแล้ว' ? (wasDone ? str_(x.doneAt) : now) : ''});
    if (x) write_('Plans', o); else append_('Plans', [o]);
    audit_(u.email, x?'แก้แผน':'เพิ่มแผน', kind+' · '+title.slice(0,80)+' · '+status);
    return {ok:true, data:boot_(u)};
  });
}
function deletePlanItem(token, id){
  const u = auth_(token,['admin']);
  return lock_(() => { const x = find_('Plans','id',str_(id)); if (!x) err_('ไม่พบรายการ'); delRow_('Plans', x._r); audit_(u.email,'ลบแผน',x.title); return {ok:true, data:boot_(u)}; });
}

/* ======================= รายงานการเงินรายเดือน (v1.3.0 — ผู้บริหารเท่านั้น) ======================= */
// ไฟล์ “รายงานเงินคงเหลือ, รายงานรับ-จ่ายเงินบำรุง และหนี้สิน” ของงานการเงิน — ใช้รูปแบบเดิมของการเงิน ไม่ต้องปรับไฟล์
// · ชีตสรุป (เช่น “พ.ย 69”) มีหลายชุดรายสัปดาห์ → MSnap แทนที่ตาม “ณ วันที่”
// · ชีต รายรับ / รายจ่าย (ทั้งปีงบ) → MTx แทนที่ตามเดือนที่มีตัวเลข
// · ชีต หนี้ค้างชำระ (รายใบ) → AP แทนที่ตาม “ณ วันที่”
const AP_KEEP = 8;   // ส่งหนี้รายใบให้หน้าเว็บเฉพาะ 8 รอบล่าสุด (ยอดรวมรอบเก่าดูจาก MSnap)
function monthlyOut_(){
  const apAll = rows_('AP'), asofs = Array.from(new Set(apAll.map(r=>str_(r.asof)))).sort().slice(-AP_KEEP);
  return {
    msnap: rows_('MSnap').map(r=>({asof:str_(r.asof),sheet:str_(r.sheet),sec:str_(r.sec),item:str_(r.item),group:str_(r.group),amount:num_(r.amount),ord:num_(r.ord)})),
    mtx: rows_('MTx').map(r=>({fy:num_(r.fy),month:str_(r.month),type:str_(r.type),group:str_(r.group),item:str_(r.item),cat:str_(r.cat),amount:num_(r.amount),other:isTrue_(r.other)})),
    ap: apAll.filter(r=>asofs.indexOf(str_(r.asof))>=0).map(r=>({asof:str_(r.asof),no:num_(r.no),date:str_(r.date),doc:str_(r.doc),vendor:str_(r.vendor),cat:str_(r.cat),amount:num_(r.amount)})),
    mfiles: rows_('MFiles').map(r=>{ const x=strip_(r); x.ts=str_(r.ts); try{ x.issues=JSON.parse(r.issues||'[]'); }catch(e){ x.issues=[]; } return x; }).reverse().slice(0,30)
  };
}
function fixDates_(wb){   // วันที่จาก Google Sheet → 'yyyy-MM-dd' ตามเขตเวลาของไฟล์ (กันวันที่เลื่อน)
  const tz = wb.__tz || TZ;
  wb.SheetNames.forEach(n => { wb.Sheets[n].__rows = wb.Sheets[n].__rows.map(r => r.map(v => v instanceof Date ? Utilities.formatDate(v, tz, 'yyyy-MM-dd') : v)); });
  return wb;
}
function cleanMonthly_(p){
  const snaps = (p.snaps||[]).filter(x=>/^\d{4}-\d{2}-\d{2}$/.test(str_(x.asof)));
  const mtx = (p.mtx||[]).filter(x=>/^\d{4}-\d{2}$/.test(str_(x.month)) && (x.type==='รับ'||x.type==='จ่าย'));
  const ap = (p.ap||[]).filter(x=>/^\d{4}-\d{2}-\d{2}$/.test(str_(x.asof)) && /^\d{4}-\d{2}-\d{2}$/.test(str_(x.date)));
  if (!snaps.length && !mtx.length && !ap.length) err_('ไม่พบข้อมูลในไฟล์ — ต้องเป็นไฟล์รายงานเงินคงเหลือ / รับ-จ่าย / หนี้ค้างชำระของการเงิน');
  return {snaps, mtx, ap};
}
function saveMonthlyCore_(by, p, source){
  const c = cleanMonthly_(p), file = str_(p.file).slice(0,200);
  return lock_(() => {
    ['MSnap','MTx','AP','MFiles'].forEach(ensure_);
    const sa = c.snaps.map(x=>x.asof);
    if (sa.length) rewrite_('MSnap', rows_('MSnap').filter(r=>sa.indexOf(str_(r.asof))<0).map(strip_)
      .concat([].concat.apply([], c.snaps.map(x=>(x.items||[]).map(i=>({asof:x.asof,sheet:str_(x.sheet),sec:str_(i.sec),item:str_(i.item),group:str_(i.group),amount:num_(i.amount),ord:num_(i.ord)})))))
      .sort((a,b)=>a.asof<b.asof?-1:a.asof>b.asof?1:a.ord-b.ord));
    const mk = {}; c.mtx.forEach(x=>mk[x.type+'|'+x.month]=1);
    if (c.mtx.length) rewrite_('MTx', rows_('MTx').filter(r=>!mk[str_(r.type)+'|'+str_(r.month)]).map(strip_)
      .concat(c.mtx.map(x=>({fy:num_(x.fy),month:x.month,type:x.type,group:str_(x.group),item:str_(x.item),cat:str_(x.cat),amount:num_(x.amount),other:!!x.other})))
      .sort((a,b)=>a.month<b.month?-1:a.month>b.month?1:0));
    const aa = Array.from(new Set(c.ap.map(x=>x.asof)));
    if (c.ap.length) rewrite_('AP', rows_('AP').filter(r=>aa.indexOf(str_(r.asof))<0).map(strip_)
      .concat(c.ap.map(x=>({asof:x.asof,no:num_(x.no),date:x.date,doc:str_(x.doc),vendor:str_(x.vendor),cat:str_(x.cat),amount:num_(x.amount)})))
      .sort((a,b)=>a.asof<b.asof?-1:a.asof>b.asof?1:a.no-b.no));
    const ms = Object.keys(mk).map(k=>k.split('|')[1]).filter((v,i,a)=>a.indexOf(v)===i).sort();
    const summary = [sa.length ? 'เงินคงเหลือ '+sa.length+' ชุด ('+thDate_(sa.slice().sort()[0])+' – '+thDate_(sa.slice().sort().pop())+')' : '',
      ms.length ? 'รับ-จ่ายรายเดือน '+thMon_(ms[0])+(ms.length>1?' – '+thMon_(ms[ms.length-1]):'') : '',
      aa.length ? 'หนี้รายใบ '+c.ap.length+' ใบ ('+aa.length+' รอบ)' : ''].filter(Boolean).join(' · ');
    append_('MFiles',[{ts:nowTxt_(),file:file,by:by,source:source,summary:summary,issues:JSON.stringify(p.warnings||[]).slice(0,45000)}]);
    audit_(by,'นำเข้ารายงานรายเดือน ('+source+')', file+' · '+summary);
    return {summary:summary, kpi:snapKpi_(c.snaps), ap:apKpi_(c.ap)};
  });
}
function snapKpi_(snaps){
  if (!snaps.length) return null;
  const L = snaps.slice().sort((a,b)=>a.asof<b.asof?-1:1).pop(), it = L.items||[];
  const dt = it.find(i=>i.sec==='debt_total');
  return {asof:L.asof, usable: it.filter(i=>i.sec==='fund' && /ใช้ได้/.test(i.group)).reduce((s,i)=>s+num_(i.amount),0), debt: dt ? num_(dt.amount) : 0};
}
function apKpi_(ap){
  if (!ap.length) return null;
  const asof = ap.map(x=>x.asof).sort().pop(), L = ap.filter(x=>x.asof===asof), t0 = new Date(asof+'T00:00:00Z');
  const age = x => (t0 - new Date(x.date+'T00:00:00Z'))/864e5, sum = a => a.reduce((s,x)=>s+num_(x.amount),0);
  return {asof:asof, n:L.length, total:sum(L), over90:sum(L.filter(x=>age(x)>90)), over365:sum(L.filter(x=>age(x)>365))};
}
function importMonthlyFile_(f, wb, by){
  try {
    const p = CD.parseMonthly(fixDates_(wb)); p.file = f.getName();
    const r = saveMonthlyCore_(by, p, 'Google Drive');
    const done = folder_('DONE_ID'), stamp = Utilities.formatDate(new Date(), TZ, 'yyyyMMdd-HHmm');
    try { f.setName(stamp+' '+f.getName()); if (done) f.moveTo(done); } catch(e){}
    return {ok:true, file:p.file, summary:r.summary, kpi:r.kpi, ap:r.ap, issues:p.warnings||[]};
  } catch(e) { return {ok:false, file:f.getName(), msg:String(e.message||e)}; }
}
function saveMonthly(token, p){
  const u = auth_(token,['admin']);
  const r = saveMonthlyCore_(u.email, p||{}, 'หน้าเว็บ');
  return {ok:true, summary:r.summary, data:boot_(u)};
}
function deleteMonthlyFile(token, kind, key){   // ลบข้อมูลรายงานรายเดือนบางรอบ: kind = snap (asof) | ap (asof) | mtx (yyyy-MM)
  const u = auth_(token,['admin']); key = str_(key);
  const map = {snap:['MSnap','asof'], ap:['AP','asof'], mtx:['MTx','month']};
  if (!map[kind]) err_('ประเภทไม่ถูกต้อง');
  return lock_(() => { const [n,k] = map[kind]; ensure_(n); const all = rows_(n), keep = all.filter(r=>str_(r[k])!==key).map(strip_);
    if (keep.length === all.length) err_('ไม่พบข้อมูล'); rewrite_(n, keep); audit_(u.email,'ลบข้อมูลรายงานรายเดือน',n+' '+key); return {ok:true, data:boot_(u)}; });
}

/* ===== OTP Monitor v1 — บันทึกการส่ง OTP ลงชีต "OTP Monitor" (ชีตเปิดได้เฉพาะเจ้าของ) =====
 * ใช้ otpSendEmail_(...) แทน MailApp.sendEmail(...) เฉพาะจุดที่ส่งรหัส OTP (อาร์กิวเมนต์เหมือนกันทุกอย่าง)
 * ถ้าบันทึก log ไม่สำเร็จ OTP ยังส่งตามปกติ · หลังวางโค้ดครั้งแรก ให้รัน otpMonitorTest 1 ครั้งเพื่อกดอนุญาตสิทธิ์ */
const OTP_MON = { sheetId: '1gNdu-DP1LwM6Kui4dQOPzCvQBOvHOSagKPGkVmsxLZw', app: 'CashDash (เงินคงเหลือ)' };
function otpSendEmail_(a, b, c, d) {
  const to = (a && typeof a === 'object') ? a.to : a;
  try {
    if (d !== undefined) sendMail_(a, b, c, d);
    else if (b !== undefined) sendMail_(a, b, c);
    else sendMail_(a);
  } catch (e) { otpLog_(to, false); throw e; }
  otpLog_(to, true);
}
function otpLog_(to, ok) {
  try {
    const s = String(to || ''), i = s.indexOf('@');
    const masked = i < 1 ? '***' : s.slice(0, 1) + '***' + s.slice(i);
    let remaining = '', sender = '';
    try { remaining = MailApp.getRemainingDailyQuota(); } catch (e) {}
    try { sender = Session.getEffectiveUser().getEmail(); } catch (e) {}
    SpreadsheetApp.openById(OTP_MON.sheetId).getSheetByName('Log')
      .appendRow([new Date(), OTP_MON.app, sender, masked, ok ? 'OK' : 'FAIL', remaining]);
  } catch (e) { console.warn('OTP Monitor: บันทึก log ไม่สำเร็จ ' + e); }
}
/** รันจาก editor 1 ครั้ง: ขอสิทธิ์และตรวจว่าเข้าชีต OTP Monitor ได้ (ไม่เขียนข้อมูล) */
function otpMonitorTest() {
  const name = SpreadsheetApp.openById(OTP_MON.sheetId).getName();
  Logger.log('เข้าชีต ' + name + ' ได้ · บัญชี ' + Session.getEffectiveUser().getEmail() + ' · โควตาเหลือ ' + MailApp.getRemainingDailyQuota());
}

/* ===== ส่งเมลในชื่อ noreply@pscloudlab.com (18 ธ.ค. 2569) =====
 * ใช้ sendMail_(...) แทน MailApp.sendEmail(...) (อาร์กิวเมนต์เหมือนกันทุกแบบ)
 * ส่งผ่าน GmailApp ในชื่อ noreply ถ้าบัญชีที่รันสคริปต์ตั้ง "Send mail as" ไว้แล้ว ไม่งั้นส่งจากบัญชีเดิมตามปกติ */
const MAIL_FROM = 'noreply@pscloudlab.com';
const MAIL_FROM_NAME = 'รพ.ร้องกวาง (ไม่ต้องตอบกลับ)';
function sendMail_(a, b, c, d) {
  let to, subject, body, opt = {};
  if (a && typeof a === 'object') {
    to = a.to; subject = a.subject || ''; body = a.body || '';
    ['cc', 'bcc', 'htmlBody', 'attachments', 'inlineImages', 'replyTo'].forEach(k => { if (a[k] !== undefined) opt[k] = a[k]; });
    if (!body && a.htmlBody) body = String(a.htmlBody).replace(/<br\s*\/?>|<\/(p|div|li|tr)>/gi, '\n').replace(/<[^>]+>/g, ' ').replace(/[ \t]+/g, ' ').trim();
  } else {
    to = a; subject = b || ''; body = c || '';
    Object.keys(d || {}).forEach(k => { opt[k] = d[k]; });
  }
  delete opt.noReply; delete opt.from;
  opt.name = MAIL_FROM_NAME;
  let aliases = [];
  try { aliases = GmailApp.getAliases(); } catch (e) { console.warn('อ่าน alias ไม่ได้ ' + e); }
  if (aliases.indexOf(MAIL_FROM) >= 0) opt.from = MAIL_FROM;
  else console.warn('บัญชีนี้ยังไม่มี Send mail as ' + MAIL_FROM + ' — ส่งจากบัญชีเดิม');
  GmailApp.sendEmail(to, subject, body, opt);
}
/** รันจาก editor 1 ครั้งหลังวางโค้ด: กดอนุญาตสิทธิ์ Gmail แล้วส่งเมลทดสอบถึงเจ้าของสคริปต์ */
function noreplyTest() {
  const me = Session.getEffectiveUser().getEmail();
  const ok = GmailApp.getAliases().indexOf(MAIL_FROM) >= 0;
  sendMail_(me, 'ทดสอบเมล noreply · CashDash', 'ถ้าเมลนี้แสดงผู้ส่งเป็น ' + MAIL_FROM + ' แปลว่า CashDash ส่งเมลในชื่อใหม่ได้แล้ว');
  Logger.log((ok ? 'ส่งในชื่อ ' + MAIL_FROM : 'ยังไม่มี Send mail as ' + MAIL_FROM + ' ส่งจากบัญชีเดิม') + ' ถึง ' + me);
}
