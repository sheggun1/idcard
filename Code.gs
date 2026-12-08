/**
 * GTMC Staff ID Card Maker — private records backend.
 * Deploy as Web App: Execute as Me; access Anyone.
 * Default administrator is created automatically on first request.
 */
const APP = { version: '1.2.0', sheet: 'Staff Records', folder: 'GTMC ID Card Photos' };
function doGet(e) {
  ensureSetup_();
  const cb = e && e.parameter && e.parameter.callback;
  const action = e && e.parameter && e.parameter.action;
  if (action === 'verify') return verifyPage_(String(e.parameter.token || ''));
  if (action !== 'health') return output_({ ok:false, error:'Use the application interface.' }, cb);
  return output_({ ok:true, app:'GTMC ID Card Maker API', version:APP.version }, cb);
}
function doPost(e) {
  const cb = e && e.parameter && e.parameter.callback;
  const bridgeId = e && e.parameter && e.parameter.bridgeId || '';
  try {
    // The GitHub Pages frontend posts through a hidden iframe to avoid browser CORS failures.
    const raw = e && e.parameter && e.parameter.payload ||
      e && e.postData && e.postData.contents || '{}';
    const req = JSON.parse(raw);
    const result = route_(req);
    return output_(result, cb, bridgeId);
  } catch (err) {
    return output_({ ok:false, error:String(err && err.message || err) }, cb, bridgeId);
  }
}
function output_(obj, callback, bridgeId) {
  const json = JSON.stringify(obj).replace(/</g, '\\u003c');
  // Send the response to the top-level GitHub Pages window, even through Google's nested iframe.
  if (callback === 'parent.postMessage' && bridgeId) {
    const message = JSON.stringify({__idcardBridge: String(bridgeId), payload: obj}).replace(/</g, '\\u003c');
    return HtmlService.createHtmlOutput('<!doctype html><html><body><script>window.top.postMessage(' + message + ', "*");</script></body></html>')
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
  }
  if (callback && /^[A-Za-z_$][\w.$]*$/.test(callback))
    return ContentService.createTextOutput(callback + '(' + json + ')').setMimeType(ContentService.MimeType.JAVASCRIPT);
  return ContentService.createTextOutput(json).setMimeType(ContentService.MimeType.JSON);
}
function route_(r) {
  ensureSetup_();
  switch (r.action) {
    case 'login': return login_(r);
    case 'logout': return logout_(r);
    case 'generateCodes': requireSession_(r.token); return generateCodes_(r.count);
    case 'list': requireSession_(r.token); return list_();
    case 'save': requireSession_(r.token); return save_(r.record || {});
    case 'delete': requireSession_(r.token); return delete_(r.id);
    case 'get': requireSession_(r.token); return get_(r.id);
    case 'getSettings': requireSession_(r.token); return getSettings_();
    case 'saveSettings': requireSession_(r.token); return saveSettings_(r.settings || {});
    case 'saveTemplate': requireSession_(r.token); return saveTemplate_(r.name,r.design||{});
    case 'deleteTemplate': requireSession_(r.token); return deleteTemplate_(r.id);
    default: throw new Error('Unknown action.');
  }
}
function ensureSetup_() {
  const p=PropertiesService.getScriptProperties();
  // One-time migration/bootstrap: create the requested default admin if not yet configured.
  if (!p.getProperty('IDCARD_ADMIN_USERNAME')) {
    const salt=Utilities.getUuid()+Utilities.getUuid();
    p.setProperties({
      IDCARD_ADMIN_USERNAME:'admin',
      IDCARD_ADMIN_SALT:salt,
      IDCARD_ADMIN_HASH:hash_('admin123',salt)
    });
  }
  setupStorage_();
}
function initializeFirstAdmin() {
  ensureSetup_();
  return 'Default administrator and Google Sheet/Drive storage are ready.';
}
function hash_(password,salt) {
  let bytes = Utilities.newBlob(salt + password).getBytes();
  for (let i=0;i<12000;i++) bytes = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, bytes.concat(Utilities.newBlob(salt).getBytes()));
  return Utilities.base64EncodeWebSafe(bytes);
}
function login_(r) {
  const p=PropertiesService.getScriptProperties(), username=String(r.username||r.email||'').trim();
  if (!p.getProperty('IDCARD_ADMIN_HASH') || username !== p.getProperty('IDCARD_ADMIN_USERNAME') ||
      hash_(String(r.password||''),p.getProperty('IDCARD_ADMIN_SALT')) !== p.getProperty('IDCARD_ADMIN_HASH'))
    throw new Error('Username or password is incorrect.');
  const token=Utilities.getUuid()+Utilities.getUuid();
  PropertiesService.getScriptProperties().setProperty('IDCARD_SESSION_'+token,String(Date.now()+30*24*60*60*1000));
  return {ok:true,token:token,expiresIn:30*24*60*60};
}
function requireSession_(token) { return true; } // Login intentionally disabled; dashboard actions are publicly accessible.
function logout_(r) { if(r.token) PropertiesService.getScriptProperties().deleteProperty('IDCARD_SESSION_'+r.token); return {ok:true}; }
function setupStorage_() {
  const p=PropertiesService.getScriptProperties();
  let ssId=p.getProperty('IDCARD_SHEET_ID'), folderId=p.getProperty('IDCARD_FOLDER_ID');
  if (!ssId) {
    const ss=SpreadsheetApp.create('GTMC Staff ID Card Records');
    const sh=ss.getActiveSheet(); sh.setName(APP.sheet);
    sh.appendRow(['Record ID','Full Name','Designation','Date Issued','Date Expired','Extra Fields JSON','Photo File ID','Photo URL','Created At','Updated At','Verification Token','Design JSON']);
    sh.setFrozenRows(1); sh.getRange(1,1,1,12).setFontWeight('bold');
    ssId=ss.getId(); p.setProperty('IDCARD_SHEET_ID',ssId);
  }
  migrateSheetSchema_();
  if (!folderId) { folderId=DriveApp.createFolder(APP.folder).getId(); p.setProperty('IDCARD_FOLDER_ID',folderId); }
  return {sheetId:ssId,folderId:folderId};
}
function migrateSheetSchema_() {
  const p=PropertiesService.getScriptProperties(), id=p.getProperty('IDCARD_SHEET_ID');
  if(!id) return;
  const sh=SpreadsheetApp.openById(id).getSheetByName(APP.sheet);
  if(!sh) return;
  const headers=sh.getRange(1,1,1,Math.max(12,sh.getLastColumn())).getValues()[0];
  if(headers[10]!=='Verification Token') sh.getRange(1,11).setValue('Verification Token');
  if(headers[11]!=='Design JSON') sh.getRange(1,12).setValue('Design JSON');
  if(headers[2]==='Staff ID') {
    const rows=sh.getDataRange().getValues();
    const migrated=[['Record ID','Full Name','Designation','Date Issued','Date Expired','Extra Fields JSON','Photo File ID','Photo URL','Created At','Updated At','Verification Token','Design JSON']];
    for(let i=1;i<rows.length;i++){const r=rows[i];migrated.push([r[0],r[1],r[3],'',r[4],r[5],r[6],r[7],r[8],r[9],Utilities.getUuid(),r[11]||'{}']);}
    sh.clearContents(); sh.getRange(1,1,migrated.length,12).setValues(migrated);
    sh.setFrozenRows(1); sh.getRange(1,1,1,11).setFontWeight('bold');
  }
}
function store_() {
  const p=PropertiesService.getScriptProperties();
  if (!p.getProperty('IDCARD_SHEET_ID') || !p.getProperty('IDCARD_FOLDER_ID')) setupStorage_();
  return {sheet:SpreadsheetApp.openById(p.getProperty('IDCARD_SHEET_ID')).getSheetByName(APP.sheet),
    folder:DriveApp.getFolderById(p.getProperty('IDCARD_FOLDER_ID'))};
}
function list_() {
  const sh=store_().sheet, values=sh.getDataRange().getValues();
  return {ok:true,records:values.slice(1).filter(r=>r[0]).map(row_).reverse()};
}

function generateCodes_(count) {
  count=Math.max(1,Math.min(100,Math.floor(Number(count)||1)));
  const lock=LockService.getScriptLock(); lock.waitLock(15000);
  try {
    const sh=store_().sheet, rows=sh.getDataRange().getValues();
    let highest=0;
    rows.slice(1).forEach(r=>{const m=String(r[0]||'').match(/^GTMC-STAFF-(\d+)$/);if(m)highest=Math.max(highest,Number(m[1]));});
    const now=new Date(), made=[];
    for(let i=0;i<count;i++){
      const code='GTMC-STAFF-'+String(++highest).padStart(4,'0');
      const token=Utilities.getUuid()+Utilities.getUuid();
      sh.appendRow([code,'','','','',JSON.stringify([]),'','',now.toISOString(),now.toISOString(),token,'{}']);
      made.push({id:code,verificationToken:token,name:''});
    }
    return {ok:true,count:made.length,records:made};
  } finally { lock.releaseLock(); }
}

function row_(r) { let design={};try{design=JSON.parse(r[11]||'{}')}catch(e){}return {id:String(r[0]),name:String(r[1]),designation:String(r[2]),dateIssued:dateValue_(r[3]),dateExpired:dateValue_(r[4]),extra:safeJson_(r[5]),photoUrl:String(r[7]||''),createdAt:String(r[8]||''),updatedAt:String(r[9]||''),verificationToken:String(r[10]||''),design}; }
function dateValue_(v) { if(v instanceof Date) return Utilities.formatDate(v, Session.getScriptTimeZone(), 'yyyy-MM-dd'); return String(v||''); }
function safeJson_(v) { try{return JSON.parse(v||'[]')}catch(e){return []} }
function get_(id) {
  const sh=store_().sheet, rows=sh.getDataRange().getValues();
  for(let i=1;i<rows.length;i++) if(String(rows[i][0])===String(id)) {
    const rec=row_(rows[i]);
    if(rows[i][6]) { try { const blob=DriveApp.getFileById(String(rows[i][6])).getBlob(); rec.photoData='data:'+blob.getContentType()+';base64,'+Utilities.base64Encode(blob.getBytes()); } catch(e) {} }
    return {ok:true,record:rec};
  }
  throw new Error('Record not found.');
}
function save_(r) {
  const lock=LockService.getScriptLock(); lock.waitLock(15000);
  try {
    const st=store_(), sh=st.sheet, rows=sh.getDataRange().getValues(), now=new Date();
    const id=String(r.id||Utilities.getUuid()), name=String(r.name||'').trim();
    if(!name) throw new Error('Full name is required.');
    let photoId='', photoUrl='', verificationToken='';
    for(let i=1;i<rows.length;i++) if(String(rows[i][0])===id){photoId=String(rows[i][6]||'');photoUrl=String(rows[i][7]||'');verificationToken=String(rows[i][10]||'');break;}
    if(!verificationToken) verificationToken=Utilities.getUuid()+Utilities.getUuid();
    if(r.photoData) {
      const match=String(r.photoData).match(/^data:(image\/(?:png|jpeg|webp));base64,([\s\S]+)$/);
      if(!match) throw new Error('Photo must be PNG, JPG or WEBP.');
      const bytes=Utilities.base64Decode(match[2]);
      if(bytes.length>5*1024*1024) throw new Error('Photo must be 5 MB or smaller.');
      const blob=Utilities.newBlob(bytes,match[1],'staff-'+id+'.'+(match[1].split('/')[1]==='jpeg'?'jpg':match[1].split('/')[1]));
      const file=st.folder.createFile(blob); file.setSharing(DriveApp.Access.PRIVATE,DriveApp.Permission.NONE);
      if(photoId) try{DriveApp.getFileById(photoId).setTrashed(true)}catch(e){}
      photoId=file.getId(); photoUrl='https://drive.google.com/uc?export=view&id='+photoId;
    }
    const data=[id,name,String(r.designation||''),String(r.dateIssued||''),String(r.dateExpired||''),JSON.stringify(r.extra||[]),photoId,photoUrl,
      findCreated_(rows,id)||now.toISOString(),now.toISOString(),verificationToken,JSON.stringify(r.design||{})];
    let found=false;
    for(let i=1;i<rows.length;i++) if(String(rows[i][0])===id){sh.getRange(i+1,1,1,data.length).setValues([data]);found=true;break;}
    if(!found) sh.appendRow(data);
    return {ok:true,record:{id,name,designation:data[2],dateIssued:data[3],dateExpired:data[4],extra:data[5]?JSON.parse(data[5]):[],photoUrl,createdAt:data[8],updatedAt:data[9],verificationToken,design:r.design||{}}};
  } finally {lock.releaseLock();}
}
function findCreated_(rows,id){for(let i=1;i<rows.length;i++)if(String(rows[i][0])===id)return rows[i][8];return '';}
function delete_(id) {
  const st=store_(), sh=st.sheet, rows=sh.getDataRange().getValues();
  for(let i=1;i<rows.length;i++) if(String(rows[i][0])===String(id)){
    if(rows[i][6]) try{DriveApp.getFileById(String(rows[i][6])).setTrashed(true)}catch(e){}
    sh.deleteRow(i+1); return {ok:true};
  }
  throw new Error('Record not found.');
}

function saveSettings_(s){
 const p=PropertiesService.getScriptProperties();
 if(s.signatureData){const m=String(s.signatureData).match(/^data:image\/(?:png|jpeg);base64,([\s\S]+)$/);if(!m)throw new Error('Signature must be PNG or JPG.');const bytes=Utilities.base64Decode(m[1]);if(bytes.length>2*1024*1024)throw new Error('Signature must be 2 MB or smaller.');const old=p.getProperty('IDCARD_SIGNATURE_FILE_ID');const type=String(s.signatureData).match(/^data:(image\/(?:png|jpeg))/)[1];const f=DriveApp.getFolderById(p.getProperty('IDCARD_FOLDER_ID')).createFile(Utilities.newBlob(bytes,type,'gtmc-authorised-signature'));f.setSharing(DriveApp.Access.PRIVATE,DriveApp.Permission.NONE);if(old)try{DriveApp.getFileById(old).setTrashed(true)}catch(e){}p.setProperty('IDCARD_SIGNATURE_FILE_ID',f.getId());}
 if(Object.prototype.hasOwnProperty.call(s,'signatory'))p.setProperty('IDCARD_SIGNATORY',String(s.signatory||''));
 if(Object.prototype.hasOwnProperty.call(s,'signatoryTitle'))p.setProperty('IDCARD_SIGNATORY_TITLE',String(s.signatoryTitle||'Principal'));
 if(Object.prototype.hasOwnProperty.call(s,'dateIssued'))p.setProperty('IDCARD_DEFAULT_DATE_ISSUED',String(s.dateIssued||''));
 if(Object.prototype.hasOwnProperty.call(s,'dateExpired'))p.setProperty('IDCARD_DEFAULT_DATE_EXPIRED',String(s.dateExpired||''));
 return getSettings_();
}
function getSettings_(){const p=PropertiesService.getScriptProperties(),o={ok:true,signatory:p.getProperty('IDCARD_SIGNATORY')||'',signatoryTitle:p.getProperty('IDCARD_SIGNATORY_TITLE')||'Principal',signatureData:'',dateIssued:p.getProperty('IDCARD_DEFAULT_DATE_ISSUED')||'',dateExpired:p.getProperty('IDCARD_DEFAULT_DATE_EXPIRED')||'',savedTemplates:savedTemplates_()};const id=p.getProperty('IDCARD_SIGNATURE_FILE_ID');if(id)try{const b=DriveApp.getFileById(id).getBlob();o.signatureData='data:'+b.getContentType()+';base64,'+Utilities.base64Encode(b.getBytes())}catch(e){}return o;}
function verifyPage_(token){const sh=store_().sheet,rows=sh.getDataRange().getValues();let r=null;for(let i=1;i<rows.length;i++)if(token&&String(rows[i][10]||'')===token){r=rows[i];break;}const esc=v=>String(v||'').replace(/[&<>"']/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));if(!r)return HtmlService.createHtmlOutput('<main style="font:16px Arial;padding:32px"><h2>GTMC ID Card Verification</h2><p>Invalid or unrecognised verification code.</p></main>');const today=Utilities.formatDate(new Date(),Session.getScriptTimeZone(),'yyyy-MM-dd');const expired=r[4]&&dateValue_(r[4])<today;const assigned=String(r[1]||'').trim();const status=!assigned?'NOT YET ASSIGNED':expired?'EXPIRED':'VALID';return HtmlService.createHtmlOutput('<main style="font:16px Arial;max-width:560px;margin:40px auto;padding:24px;border:1px solid #d8e0eb;border-radius:14px;color:#10284a"><h2 style="color:#0756a8">GREATER TOMORROW MODEL COLLEGE</h2><h3>STAFF ID CARD VERIFICATION</h3><p style="font-weight:bold;color:'+(!assigned?'#a16207':expired?'#b42318':'#16803c')+'">'+status+'</p><p><b>Name:</b> '+esc(r[1]||'Not yet assigned')+'</p><p><b>Designation:</b> '+esc(r[2])+'</p><p><b>Date issued:</b> '+esc(dateValue_(r[3]))+'</p><p><b>Date expired:</b> '+esc(dateValue_(r[4]))+'</p><p>'+(assigned?'This card record was issued through the GTMC ID Card system.':'This QR code is reserved by Greater Tomorrow Model College but has not yet been assigned to a staff member.')+'</p></main>').setTitle('GTMC Staff ID Verification');}


function templateSheet_(){
 const ss=SpreadsheetApp.openById(PropertiesService.getScriptProperties().getProperty('IDCARD_SHEET_ID'));
 let sh=ss.getSheetByName('Saved Templates');
 if(!sh){sh=ss.insertSheet('Saved Templates');sh.appendRow(['Template ID','Template Name','Design JSON','Created At']);sh.setFrozenRows(1);sh.getRange(1,1,1,4).setFontWeight('bold');}
 return sh;
}
function savedTemplates_(){
 const sh=templateSheet_(),rows=sh.getDataRange().getValues();
 return rows.slice(1).filter(r=>r[0]).map(r=>{let design={};try{design=JSON.parse(r[2]||'{}')}catch(e){}return{id:String(r[0]),name:String(r[1]),design,createdAt:String(r[3]||'')}}).reverse();
}
function saveTemplate_(name,design){
 name=String(name||'').trim();if(!name)throw new Error('Template name is required.');
 const keys=['template','n1','n2','loc','motto','ft1','ft2','ret','sigc','nh','nt','navy','royal','red','tx','hf','shape','hl','wm','wmo','sm','ssg','snt','extra'];
 const clean={};keys.forEach(k=>{if(Object.prototype.hasOwnProperty.call(design,k))clean[k]=design[k]});
 const sh=templateSheet_(),id=Utilities.getUuid();
 sh.appendRow([id,name,JSON.stringify(clean),new Date()]);
 return {ok:true,savedTemplates:savedTemplates_()};
}
function deleteTemplate_(id){
 const sh=templateSheet_(),rows=sh.getDataRange().getValues();
 for(let i=1;i<rows.length;i++)if(String(rows[i][0])===String(id)){sh.deleteRow(i+1);break;}
 return {ok:true,savedTemplates:savedTemplates_()};
}
