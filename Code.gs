/**
 * COMMUNITY HEALTH INTELLIGENCE
 * Google Apps Script backend for standalone HTML + Google Sheets.
 *
 * First deployment:
 * 1) Create a Google Sheet and set its ID as the SPREADSHEET_ID Script Property.
 * 2) Paste this file into Apps Script as Code.gs.
 * 3) Set INITIAL_ADMIN_PASSWORD in Script Properties and run initializeSystem()
 *    once from the editor. The temporary password property is removed on success.
 * 4) Deploy as Web App, Execute as: Me. Restrict access to your organization
 *    where possible. The first admin username is "admin".
 *
 * Security note: this is an operational starter implementation. For sensitive
 * health data, use an organization-managed Google Workspace account, restrict
 * Sheet sharing, conduct a PDPA/security review, and test access controls before
 * production. Apps Script web apps have platform quotas and are not a substitute
 * for a dedicated clinical-record platform.
 */

const SESSION_TTL_SECONDS = 21600;
const API_VERSION = '2.0';
const TABLES = {
  Users: ['id','username','displayName','role','passwordHash','active','createdAt','updatedAt'],
  Households: ['id','householdCode','collector','status','latitude','longitude','updatedBy','createdAt','updatedAt','payload'],
  Members: ['id','householdId','memberNo','name','payload','updatedAt'],
  BasicProfiles: ['id','recordNo','citizenId','fullName','birthDate','age','gender','maritalStatus','occupation','householdRole','education','familyPlanning','healthcareRights','conditions','parentCitizenId','moveType','moveDate','createdAt','updatedAt','updatedBy','fatherCitizenId','motherCitizenId','houseNo','moo'],
  AuditLogs: ['id','actor','role','action','recordType','recordId','timestamp','details']
};

function doGet(e) {
  const p = (e && e.parameter) || {};
  if (p.callback && /^[a-zA-Z_$][0-9a-zA-Z_$]*$/.test(p.callback)) {
    const result = route_(p);
    return ContentService.createTextOutput(p.callback + '(' + JSON.stringify(result) + ');')
      .setMimeType(ContentService.MimeType.JAVASCRIPT);
  }
  return ContentService.createTextOutput(JSON.stringify({ok:true, service:'KAO NGIO COMMUNITY HEALTH API', version:API_VERSION}))
    .setMimeType(ContentService.MimeType.JSON);
}

function doPost(e) {
  let data = {};
  try { data = JSON.parse((e.postData && e.postData.contents) || '{}'); }
  catch (err) { return json_({ok:false,error:'รูปแบบคำขอไม่ถูกต้อง'}); }
  return json_(route_(data));
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

function route_(p) {
  try {
    const action = String(p.action || '');
    if (action === 'setupStatus') return setupStatus_();
    if (action === 'setup') throw new Error('การตั้งค่าระบบต้องเรียก initializeSystem() จาก Apps Script editor');
    if (action === 'login') return login_(p.username, p.password);
    if (action === 'logout') return logout_(p.token);
    if (action === 'health') return {ok:true, timestamp:new Date().toISOString(), version:API_VERSION};
    const user = requireSession_(p.token);
    switch (action) {
      case 'stats': return stats_(user);
      case 'listHouseholds': return listHouseholds_(user, p.query || '');
      case 'getHousehold': return getHousehold_(user, p.id);
      case 'saveHousehold': return saveHousehold_(user, p.record || {});
      case 'deleteHousehold': return deleteHousehold_(user, p.id);
      case 'listBasicProfiles': return listBasicProfiles_(user, p.query || '');
      case 'getBasicProfile': return getBasicProfile_(user, p.id);
      case 'saveBasicProfile': return saveBasicProfile_(user, p.record || {});
      case 'deleteBasicProfile': return deleteBasicProfile_(user, p.id);
      case 'listUsers': return listUsers_(user);
      case 'createUser': return createUser_(user, p.user || {});
      case 'setUserActive': return setUserActive_(user, p.userId, p.active);
      case 'changePassword': return changePassword_(user, p.currentPassword, p.newPassword);
      case 'spreadsheetUrl': return spreadsheetUrl_(user);
      default: throw new Error('ไม่พบคำสั่งที่ร้องขอ');
    }
  } catch (err) {
    return {ok:false,error:err.message || 'เกิดข้อผิดพลาด'};
  }
}

function spreadsheetId_() {
  const id = PropertiesService.getScriptProperties().getProperty('SPREADSHEET_ID');
  if (!id || !/^[A-Za-z0-9_-]+$/.test(id)) throw new Error('กรุณากำหนด SPREADSHEET_ID ใน Script Properties');
  return id;
}
function ss_() { return SpreadsheetApp.openById(spreadsheetId_()); }
function spreadsheetUrl_(user) {
  if (user.role !== 'admin') throw new Error('คุณไม่มีสิทธิ์เปิด Google Sheets');
  return {ok:true,url:'https://docs.google.com/spreadsheets/d/' + encodeURIComponent(spreadsheetId_()) + '/edit'};
}
function sheet_(name) {
  const s = ss_().getSheetByName(name);
  if (!s) throw new Error('ไม่พบชีต ' + name + ' กรุณารัน setupApp ก่อน');
  return s;
}
function ensureBasicProfileSheets_(includeAudit) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const ss = ss_();
    ['BasicProfiles'].concat(includeAudit ? ['AuditLogs'] : []).forEach(name => {
      const headers = TABLES[name];
      let sh = ss.getSheetByName(name);
      if (!sh) {
        sh = ss.insertSheet(name);
        sh.appendRow(headers);
      } else if (sh.getLastRow() === 0) {
        sh.appendRow(headers);
      } else {
        const first = sh.getRange(1,1,1,Math.max(sh.getLastColumn(),1)).getValues()[0];
        const current = first.join('|');
        if (current !== headers.join('|')) {
          if (sh.getLastRow() === 1 && first.every(value => !value)) {
            sh.clear();
            sh.appendRow(headers);
          } else if (name === 'BasicProfiles' &&
                     current === TABLES.BasicProfiles.slice(0,-4).join('|')) {
            sh.getRange(1,first.length+1,1,4).setValues([TABLES.BasicProfiles.slice(-4)]);
          } else if (name === 'BasicProfiles' &&
                     current === TABLES.BasicProfiles.slice(0,-2).join('|')) {
            sh.getRange(1,first.length+1,1,2).setValues([TABLES.BasicProfiles.slice(-2)]);
          } else {
            throw new Error('โครงสร้างชีต ' + name + ' ไม่ตรงกับระบบ กรุณาให้ผู้ดูแลตรวจสอบก่อนแก้ไข');
          }
        }
      }
      sh.setFrozenRows(1);
      sh.getRange(1,1,1,headers.length).setFontWeight('bold').setBackground('#172B3A').setFontColor('#FFFFFF');
      if (name === 'BasicProfiles') {
        const dataRows = Math.max(1, sh.getMaxRows() - 1);
        ['citizenId','birthDate','parentCitizenId','moveDate','fatherCitizenId','motherCitizenId','houseNo','moo']
          .forEach(column => {
            const index = headers.indexOf(column);
            if (index !== -1) sh.getRange(2,index+1,dataRows,1).setNumberFormat('@');
          });
      }
    });
  } finally {
    lock.releaseLock();
  }
}
function isInitialized_() {
  const users = ss_().getSheetByName('Users');
  return !!users && users.getLastRow() > 1;
}
function setupStatus_() {
  const id = PropertiesService.getScriptProperties().getProperty('SPREADSHEET_ID');
  if (!id || !/^[A-Za-z0-9_-]+$/.test(id)) {
    return {ok:true,configured:false,initialized:false};
  }
  return {ok:true,configured:true,initialized:isInitialized_()};
}
function initializeBasicProfiles() {
  ensureBasicProfileSheets_(true);
  return {ok:true,message:'เตรียมชีตแบบสำรวจข้อมูลพื้นฐานเรียบร้อย'};
}
function initializeSystem() {
  const properties = PropertiesService.getScriptProperties();
  const adminPassword = properties.getProperty('INITIAL_ADMIN_PASSWORD');
  if (!adminPassword) throw new Error('กำหนด INITIAL_ADMIN_PASSWORD ใน Script Properties ก่อนเรียก initializeSystem()');
  const result = setupApp(adminPassword);
  properties.deleteProperty('INITIAL_ADMIN_PASSWORD');
  return result;
}
function setupApp(adminPassword) {
  if (adminPassword.length < 12) throw new Error('รหัสผ่านผู้ดูแลระบบต้องมีอย่างน้อย 12 ตัวอักษร');
  const ss = ss_();
  Object.keys(TABLES).forEach(name => {
    let sh = ss.getSheetByName(name);
    if (!sh) sh = ss.insertSheet(name);
    if (sh.getLastRow() === 0) sh.appendRow(TABLES[name]);
    else {
      const first = sh.getRange(1,1,1,Math.max(sh.getLastColumn(),1)).getValues()[0];
      if (first.join('|') !== TABLES[name].join('|')) {
        if (sh.getLastRow() === 1 && first.every(v => !v)) {
          sh.clear(); sh.appendRow(TABLES[name]);
        } else if (name === 'BasicProfiles' &&
                   first.join('|') === TABLES.BasicProfiles.slice(0,-4).join('|')) {
          sh.getRange(1,first.length+1,1,4).setValues([TABLES.BasicProfiles.slice(-4)]);
        } else if (name === 'BasicProfiles' &&
                   first.join('|') === TABLES.BasicProfiles.slice(0,-2).join('|')) {
          sh.getRange(1,first.length+1,1,2).setValues([TABLES.BasicProfiles.slice(-2)]);
        } else if (sh.getLastRow() === 0) sh.appendRow(TABLES[name]);
      }
    }
    sh.setFrozenRows(1);
    sh.getRange(1,1,1,TABLES[name].length).setFontWeight('bold').setBackground('#172B3A').setFontColor('#FFFFFF');
    if (name === 'BasicProfiles') {
      const dataRows = Math.max(1, sh.getMaxRows() - 1);
      ['citizenId','birthDate','parentCitizenId','moveDate','fatherCitizenId','motherCitizenId','houseNo','moo']
        .forEach(column => {
          const index = TABLES.BasicProfiles.indexOf(column);
          if (index !== -1) sh.getRange(2,index+1,dataRows,1).setNumberFormat('@');
        });
    }
  });
  const users = sheet_('Users');
  if (users.getLastRow() === 1) {
    const now = new Date().toISOString();
    users.appendRow([Utilities.getUuid(),'admin','System Administrator','admin',hash_(adminPassword),true,now,now]);
  }
  return {ok:true,message:'ตั้งค่าระบบเรียบร้อย บัญชีเริ่มต้นคือ admin'};
}
function hash_(value) {
  const bytes = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, String(value), Utilities.Charset.UTF_8);
  return bytes.map(b => ('0' + ((b + 256) % 256).toString(16)).slice(-2)).join('');
}
function rows_(name) {
  const sh = sheet_(name), values = sh.getDataRange().getValues();
  if (values.length < 2) return [];
  const headers = values[0];
  return values.slice(1).filter(r => r[0] !== '').map(r => {
    const o = {}; headers.forEach((h,i) => o[h] = r[i]); return o;
  });
}
function appendObject_(name, obj) {
  const headers = TABLES[name];
  sheet_(name).appendRow(headers.map(h => obj[h] === undefined ? '' : obj[h]));
}
function updateObject_(name, id, obj) {
  const sh = sheet_(name), values = sh.getDataRange().getValues(), headers = values[0];
  for (let r=1; r<values.length; r++) if (String(values[r][0]) === String(id)) {
    headers.forEach((h,c) => { if (obj[h] !== undefined) sh.getRange(r+1,c+1).setValue(obj[h]); });
    return true;
  }
  return false;
}
function audit_(user, action, type, id, details) {
  appendObject_('AuditLogs', {id:Utilities.getUuid(),actor:user.username,role:user.role,action:action,
    recordType:type,recordId:id,timestamp:new Date().toISOString(),details:String(details || '').slice(0,500)});
}
function login_(username, password) {
  const u = rows_('Users').find(x => String(x.username).toLowerCase() === String(username || '').toLowerCase());
  if (!u || String(u.active) !== 'true' && u.active !== true || u.passwordHash !== hash_(password || '')) {
    throw new Error('ชื่อผู้ใช้หรือรหัสผ่านไม่ถูกต้อง');
  }
  const token = Utilities.getUuid() + Utilities.getUuid();
  const safe = {id:u.id,username:u.username,displayName:u.displayName,role:u.role};
  CacheService.getScriptCache().put('session_' + token, JSON.stringify(safe), SESSION_TTL_SECONDS);
  audit_(safe,'LOGIN','SESSION',u.id,'เข้าสู่ระบบ');
  return {ok:true,token:token,user:safe,expiresIn:SESSION_TTL_SECONDS};
}
function requireSession_(token) {
  if (!token) throw new Error('กรุณาเข้าสู่ระบบใหม่');
  const raw = CacheService.getScriptCache().get('session_' + token);
  if (!raw) throw new Error('เซสชันหมดอายุ กรุณาเข้าสู่ระบบใหม่');
  return JSON.parse(raw);
}
function logout_(token) {
  if (token) CacheService.getScriptCache().remove('session_' + token);
  return {ok:true};
}
function adminOnly_(user) { if (user.role !== 'admin') throw new Error('คุณไม่มีสิทธิ์ดำเนินการนี้'); }

function listHouseholds_(user, query) {
  const q = String(query).toLowerCase();
  const items = rows_('Households').filter(x => !q || String(x.householdCode).toLowerCase().includes(q) || String(x.collector).toLowerCase().includes(q))
    .sort((a,b) => String(b.updatedAt).localeCompare(String(a.updatedAt)))
    .map(x => {
      const health = x.status === 'completed' ? householdDiseaseMarkers_(x.payload) : {diseases:[],error:false};
      return {id:x.id,householdCode:x.householdCode,collector:x.collector,status:x.status,latitude:x.latitude,longitude:x.longitude,updatedAt:x.updatedAt,diseases:health.diseases,diseaseDataError:health.error};
    });
  return {ok:true,items:items};
}
function householdDiseaseMarkers_(payload) {
  let record;
  try { record = JSON.parse(payload || '{}'); }
  catch(e) { return {diseases:[],error:true}; }
  if (!record || typeof record !== 'object' || Array.isArray(record) ||
      record.members !== undefined && !Array.isArray(record.members)) {
    return {diseases:[],error:true};
  }
  const allowed = ['เบาหวาน','ความดันโลหิตสูง','ไขมันในเลือดสูง','โรคหัวใจ','โรคไตเรื้อรัง',
    'หลอดเลือดสมอง','COPD/หืดหอบ','วัณโรค','มะเร็ง','ข้อเสื่อม/ปวดหลัง','โรคเก๊าท์','สมองเสื่อม','อื่น ๆ'];
  const found = {};
  (record.members || []).forEach(member => {
    if (!member || typeof member !== 'object' || Array.isArray(member)) return;
    const conditions = Array.isArray(member.chronic) ? member.chronic : member.chronic ? [member.chronic] : [];
    conditions.forEach(condition => {
      const disease = String(condition || '').trim();
      if (allowed.indexOf(disease) !== -1) found[disease] = true;
    });
  });
  return {diseases:Object.keys(found),error:false};
}
function getHousehold_(user, id) {
  const x = rows_('Households').find(r => String(r.id) === String(id));
  if (!x) throw new Error('ไม่พบข้อมูลครัวเรือน');
  return {ok:true,record:JSON.parse(x.payload || '{}')};
}
function saveHousehold_(user, record) {
  if (!record || !record.householdCode || !/^[A-Za-z0-9ก-๙_-]{1,40}$/.test(String(record.householdCode))) throw new Error('กรุณาระบุรหัสครัวเรือนให้ถูกต้อง');
  const lock = LockService.getScriptLock(); lock.waitLock(15000);
  try {
    const now = new Date().toISOString();
    const id = record.id || Utilities.getUuid();
    const all = rows_('Households');
    const duplicate = all.find(x => String(x.householdCode).toLowerCase() === String(record.householdCode).toLowerCase() && String(x.id) !== String(id));
    if (duplicate) throw new Error('รหัสครัวเรือนนี้มีอยู่แล้ว');
    const old = all.find(x => String(x.id) === String(id));
    const payload = JSON.stringify(record);
    const obj = {id:id,householdCode:String(record.householdCode),collector:String(record.collector || user.displayName),
      status:String(record.status || 'draft'),latitude:record.latitude || '',longitude:record.longitude || '',
      updatedBy:user.username,createdAt:old ? old.createdAt : now,updatedAt:now,payload:payload};
    if (old) updateObject_('Households',id,obj); else appendObject_('Households',obj);
    // Maintain a normalized member index for reporting/search.
    const memberSheet = sheet_('Members');
    const memberRows = rows_('Members').filter(m => String(m.householdId) === String(id));
    memberRows.forEach(m => {
      const vals = memberSheet.getDataRange().getValues();
      for (let r=1;r<vals.length;r++) if (String(vals[r][0])===String(m.id)) memberSheet.deleteRow(r+1);
    });
    (record.members || []).forEach((m,i) => appendObject_('Members',{id:Utilities.getUuid(),householdId:id,memberNo:i+1,name:String(m.name || ''),payload:JSON.stringify(m),updatedAt:now}));
    audit_(user,old?'UPDATE':'CREATE','HOUSEHOLD',id,'รหัส ' + record.householdCode);
    return {ok:true,id:id,message:'บันทึกข้อมูลเรียบร้อย'};
  } finally { lock.releaseLock(); }
}
function deleteHousehold_(user, id) {
  adminOnly_(user);
  const sh = sheet_('Households'), vals = sh.getDataRange().getValues();
  for (let r=1;r<vals.length;r++) if (String(vals[r][0])===String(id)) { sh.deleteRow(r+1); break; }
  const ms=sheet_('Members'), mv=ms.getDataRange().getValues();
  for (let r=mv.length-1;r>=1;r--) if (String(mv[r][1])===String(id)) ms.deleteRow(r+1);
  audit_(user,'DELETE','HOUSEHOLD',id,'ลบข้อมูลครัวเรือน');
  return {ok:true};
}
function listBasicProfiles_(user, query) {
  ensureBasicProfileSheets_(false);
  const q = String(query || '').trim().toLowerCase();
  const items = rows_('BasicProfiles').filter(x =>
    !q || String(x.recordNo).toLowerCase().includes(q) ||
    String(x.citizenId).toLowerCase().includes(q) ||
    String(x.fullName).toLowerCase().includes(q) ||
    String(x.houseNo || '').toLowerCase().includes(q) ||
    String(x.moo || '').toLowerCase().includes(q)
  ).sort((a,b) => Number(a.recordNo) - Number(b.recordNo))
    .map(x => ({
    id:x.id,recordNo:x.recordNo,citizenId:x.citizenId ? '•••••••••' + String(x.citizenId).slice(-4) : '',fullName:x.fullName,
    age:x.age,gender:x.gender,householdRole:x.householdRole,houseNo:x.houseNo,moo:x.moo
    }));
  return {ok:true,items:items};
}
function getBasicProfile_(user, id) {
  ensureBasicProfileSheets_(false);
  const record = rows_('BasicProfiles').find(x => String(x.id) === String(id));
  if (!record) throw new Error('ไม่พบข้อมูลแบบสำรวจพื้นฐาน');
  return {ok:true,record:record};
}
function validDate_(value) {
  if (!value) return true;
  const date = new Date(String(value) + 'T00:00:00Z');
  return !isNaN(date.getTime()) && date.toISOString().slice(0,10) === String(value);
}
function ageFromDate_(birthDate) {
  const birth = new Date(String(birthDate) + 'T00:00:00Z');
  const today = new Date();
  let age = today.getUTCFullYear() - birth.getUTCFullYear();
  if (today.getUTCMonth() < birth.getUTCMonth() ||
      today.getUTCMonth() === birth.getUTCMonth() && today.getUTCDate() < birth.getUTCDate()) age--;
  return age;
}
function saveBasicProfile_(user, record) {
  if (!record) throw new Error('ไม่พบข้อมูลแบบสำรวจที่ต้องการบันทึก');
  const citizenId = String(record.citizenId || '').replace(/\s/g,'');
  const houseNo = String(record.houseNo || '').trim();
  const moo = String(record.moo || '').trim();
  const fatherCitizenId = String(record.fatherCitizenId || '').replace(/\s/g,'');
  const motherCitizenId = String(record.motherCitizenId || '').replace(/\s/g,'');
  const fullName = String(record.fullName || '').trim();
  if (citizenId && !/^\d{13}$/.test(citizenId)) throw new Error('เลขประจำตัวประชาชนต้องเป็นตัวเลข 13 หลัก');
  if (fatherCitizenId && !/^\d{13}$/.test(fatherCitizenId)) throw new Error('เลขประจำตัวบิดาต้องเป็นตัวเลข 13 หลัก');
  if (motherCitizenId && !/^\d{13}$/.test(motherCitizenId)) throw new Error('เลขประจำตัวมารดาต้องเป็นตัวเลข 13 หลัก');
  if (fullName.length > 150) throw new Error('ชื่อ-สกุลยาวเกินกำหนด');
  const birthDate = String(record.birthDate || '');
  const moveDate = String(record.moveDate || '');
  if (!validDate_(birthDate) || birthDate && birthDate > new Date().toISOString().slice(0,10)) throw new Error('วันเดือนปีเกิดไม่ถูกต้อง');
  if (!validDate_(moveDate)) throw new Error('วันเดือนปีย้ายเข้า/ย้ายออกไม่ถูกต้อง');
  const ageValue = record.age === undefined || record.age === null ? '' : String(record.age).trim();
  const manualAge = ageValue === '' ? '' : Number(ageValue);
  if (manualAge !== '' && (!Number.isInteger(manualAge) || manualAge < 0 || manualAge > 130)) throw new Error('อายุต้องอยู่ระหว่าง 0–130 ปี');
  const moveType = String(record.moveType || '');
  if (moveType && ['ย้ายเข้า','ย้ายออก','ไม่เกี่ยวข้อง'].indexOf(moveType) === -1) throw new Error('ประเภทการย้ายไม่ถูกต้อง');
  if (String(record.occupation || '').length > 150 || String(record.familyPlanning || '').length > 250 ||
      String(record.healthcareRights || '').length > 250 || String(record.conditions || '').length > 1000 ||
      houseNo.length > 100 || moo.length > 50) {
    throw new Error('ข้อมูลบางช่องยาวเกินกำหนด');
  }
  const hasAnyValue = [citizenId,fullName,birthDate,ageValue,record.gender,record.maritalStatus,
    record.occupation,record.householdRole,record.education,record.familyPlanning,
    record.healthcareRights,record.conditions,fatherCitizenId,motherCitizenId,moveType,moveDate]
    .some(value => value !== undefined && value !== null && String(value).trim() !== '');
  if (!hasAnyValue) throw new Error('กรุณากรอกข้อมูลอย่างน้อย 1 ช่องก่อนบันทึก');
  ensureBasicProfileSheets_(true);
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const all = rows_('BasicProfiles');
    const id = String(record.id || Utilities.getUuid());
    const old = all.find(x => String(x.id) === id);
    if (record.id && !old) throw new Error('ไม่พบข้อมูลที่ต้องการแก้ไข');
    if (!old && all.some(x => citizenId && String(x.citizenId) === citizenId)) throw new Error('เลขประจำตัวประชาชนนี้มีในระบบแล้ว');
    if (old && all.some(x => citizenId && String(x.citizenId) === citizenId && String(x.id) !== id)) throw new Error('เลขประจำตัวประชาชนนี้มีในระบบแล้ว');
    const age = birthDate ? ageFromDate_(birthDate) : manualAge;
    const now = new Date().toISOString();
    const data = {
      id:id,recordNo:old ? old.recordNo : all.reduce((max,x) => Math.max(max,Number(x.recordNo) || 0),0) + 1,
      citizenId:citizenId,fullName:fullName,birthDate:birthDate,age:age,
      gender:String(record.gender || '').trim(),maritalStatus:String(record.maritalStatus || '').trim(),
      occupation:String(record.occupation || '').trim(),householdRole:String(record.householdRole || '').trim(),
      education:String(record.education || '').trim(),familyPlanning:String(record.familyPlanning || '').trim(),
      healthcareRights:String(record.healthcareRights || '').trim(),conditions:String(record.conditions || '').trim(),
      fatherCitizenId:fatherCitizenId,motherCitizenId:motherCitizenId,moveType:moveType,moveDate:moveDate,
      houseNo:record.houseNo === undefined && old ? String(old.houseNo || '') : houseNo,
      moo:record.moo === undefined && old ? String(old.moo || '') : moo,
      createdAt:old ? old.createdAt : now,updatedAt:now,updatedBy:user.username
    };
    if (old) updateObject_('BasicProfiles',id,data); else appendObject_('BasicProfiles',data);
    audit_(user,old ? 'UPDATE' : 'CREATE','BASIC_PROFILE',id,'บันทึกแบบสำรวจข้อมูลพื้นฐาน');
    return {ok:true,id:id,recordNo:data.recordNo,message:'บันทึกข้อมูลเรียบร้อย'};
  } finally { lock.releaseLock(); }
}
function deleteBasicProfile_(user, id) {
  adminOnly_(user);
  ensureBasicProfileSheets_(true);
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const sh = sheet_('BasicProfiles'), values = sh.getDataRange().getValues();
    let found = false;
    for (let r=1;r<values.length;r++) if (String(values[r][0]) === String(id)) { sh.deleteRow(r+1); found = true; break; }
    if (!found) throw new Error('ไม่พบข้อมูลที่ต้องการลบ');
    audit_(user,'DELETE','BASIC_PROFILE',id,'ลบแบบสำรวจข้อมูลพื้นฐาน');
    return {ok:true};
  } finally {
    lock.releaseLock();
  }
}
function stats_(user) {
  const hh = rows_('Households');
  let memberCount=0, completed=0, draft=0, skippedSurveyRecords=0;
  const analytics = {
    adultMembers:0,
    cancerReported:0,
    diabetes:{yes:0,no:0,other:0,unreported:0},
    bloodPressure:{yes:0,no:0,other:0,unreported:0},
    behavior:[
      {label:'สูบบุหรี่/ยาสูบ',field:'tobacco',yes:0,no:0,other:0,unreported:0},
      {label:'ดื่มแอลกอฮอล์',field:'alcohol',yes:0,no:0,other:0,unreported:0},
      {label:'ออกกำลังกาย',field:'exercise',yes:0,no:0,other:0,unreported:0},
      {label:'กินผักและผลไม้ทุกวัน',field:'fruitVeg',yes:0,no:0,other:0,unreported:0},
      {label:'ตรวจสุขภาพประจำปี',field:'annualCheck',yes:0,no:0,other:0,unreported:0}
    ]
  };
  hh.forEach(x => {
    if (x.status === 'completed') completed++; else draft++;
    try {
      const payload = JSON.parse(x.payload || '{}');
      if (payload.members !== undefined && !Array.isArray(payload.members)) { skippedSurveyRecords++; return; }
      const members = payload.members || [];
      memberCount += members.length;
      members.forEach(member => addHealthAnalytics_(analytics, member));
    } catch(e) { skippedSurveyRecords++; }
  });
  const logs=rows_('AuditLogs').slice(-8).reverse().map(x=>({actor:x.actor,action:x.action,recordType:x.recordType,timestamp:x.timestamp}));
  const basicProfileSummary=basicProfileSummary_();
  return {ok:true,version:API_VERSION,stats:{households:hh.length,members:memberCount,completed:completed,draft:draft},analytics:analytics,basicProfileSummary:basicProfileSummary,skippedSurveyRecords:skippedSurveyRecords,recent:logs};
}
function basicProfileSummary_() {
  const summary={available:true,total:0,gender:{male:0,female:0,other:0,unreported:0},age:{under18:0,from18To59:0,from60:0,unreported:0}};
  const sh=ss_().getSheetByName('BasicProfiles');
  if (!sh || sh.getLastRow()<2) return summary;
  const headers=sh.getRange(1,1,1,sh.getLastColumn()).getValues()[0].map(String);
  const idColumn=headers.indexOf('id')+1,ageColumn=headers.indexOf('age')+1,genderColumn=headers.indexOf('gender')+1;
  if (!idColumn || !ageColumn || !genderColumn) {
    summary.available=false;
    return summary;
  }
  const rowCount=sh.getLastRow()-1;
  const ids=sh.getRange(2,idColumn,rowCount,1).getValues();
  const ages=sh.getRange(2,ageColumn,rowCount,1).getValues();
  const genders=sh.getRange(2,genderColumn,rowCount,1).getValues();
  for (let i=0;i<rowCount;i++) {
    if (!String(ids[i][0] || '').trim()) continue;
    summary.total++;
    const gender=String(genders[i][0] || '').trim();
    if (gender==='ชาย') summary.gender.male++;
    else if (gender==='หญิง') summary.gender.female++;
    else if (gender==='อื่น ๆ') summary.gender.other++;
    else summary.gender.unreported++;
    const rawAge=ages[i][0],ageText=String(rawAge === null || rawAge === undefined ? '' : rawAge).trim(),age=Number(ageText);
    if (!ageText || !Number.isFinite(age) || age<0 || age>130) summary.age.unreported++;
    else if (age<18) summary.age.under18++;
    else if (age<60) summary.age.from18To59++;
    else summary.age.from60++;
  }
  return summary;
}
function addHealthAnalytics_(analytics, member) {
  if (!member || typeof member !== 'object' || !(Number(member.age) >= 15)) return;
  analytics.adultMembers++;
  countHealthAnswer_(analytics.diabetes, member.diabetesScreen);
  countHealthAnswer_(analytics.bloodPressure, member.bpScreen);
  if (String(member.cancerScreen || '').trim()) analytics.cancerReported++;
  analytics.behavior.forEach(metric => countHealthAnswer_(metric, member[metric.field]));
}
function countHealthAnswer_(metric, answer) {
  const value = String(answer || '').trim();
  if (!value) metric.unreported++;
  else if (value === 'ใช่') metric.yes++;
  else if (value === 'ไม่ใช่') metric.no++;
  else metric.other++;
}
function listUsers_(user) {
  adminOnly_(user);
  return {ok:true,items:rows_('Users').map(u=>({id:u.id,username:u.username,displayName:u.displayName,role:u.role,active:u.active,createdAt:u.createdAt}))};
}
function createUser_(user, data) {
  adminOnly_(user);
  const username=String(data.username || '').trim();
  const password=String(data.password || '');
  if (!/^[A-Za-z0-9._-]{4,30}$/.test(username)) throw new Error('ชื่อผู้ใช้ต้องยาว 4–30 ตัว และใช้ภาษาอังกฤษ ตัวเลข . _ -');
  if (password.length < 12) throw new Error('รหัสผ่านต้องมีอย่างน้อย 12 ตัวอักษร');
  if (rows_('Users').some(u=>String(u.username).toLowerCase()===username.toLowerCase())) throw new Error('ชื่อผู้ใช้นี้ถูกใช้แล้ว');
  const now=new Date().toISOString();
  appendObject_('Users',{id:Utilities.getUuid(),username:username,displayName:String(data.displayName || username),role:data.role==='admin'?'admin':'staff',passwordHash:hash_(password),active:true,createdAt:now,updatedAt:now});
  audit_(user,'CREATE','USER',username,'สร้างบัญชีผู้ใช้');
  return {ok:true};
}
function setUserActive_(user, userId, active) {
  adminOnly_(user);
  const target=rows_('Users').find(u=>String(u.id)===String(userId));
  if (!target) throw new Error('ไม่พบบัญชีผู้ใช้');
  if (target.username==='admin' && !active) throw new Error('ไม่สามารถปิดบัญชี admin เริ่มต้นได้');
  updateObject_('Users',userId,{active:!!active,updatedAt:new Date().toISOString()});
  audit_(user,'UPDATE','USER',userId,'เปลี่ยนสถานะบัญชี');
  return {ok:true};
}
function changePassword_(user,currentPassword,newPassword) {
  if (String(newPassword || '').length < 12) throw new Error('รหัสผ่านใหม่ต้องมีอย่างน้อย 12 ตัวอักษร');
  const target=rows_('Users').find(u=>String(u.id)===String(user.id));
  if (!target || target.passwordHash!==hash_(currentPassword || '')) throw new Error('รหัสผ่านปัจจุบันไม่ถูกต้อง');
  updateObject_('Users',user.id,{passwordHash:hash_(newPassword),updatedAt:new Date().toISOString()});
  audit_(user,'CHANGE_PASSWORD','USER',user.id,'เปลี่ยนรหัสผ่าน');
  return {ok:true};
}
