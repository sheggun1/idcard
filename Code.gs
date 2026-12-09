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
    case 'listDirectory': requireSession_(r.token); return listDirectory_();
    case 'save': requireSession_(r.token); return save_(r.record || {});
    case 'delete': requireSession_(r.token); return delete_(r.id);
    case 'get': requireSession_(r.token); return get_(r.id);
    case 'backupPassport': requireSession_(r.token); return backupPassport_(r.id);
    case 'restorePassport': requireSession_(r.token); return restorePassport_(r.id);
    case 'applyDesign': requireSession_(r.token); return applyDesign_(r.design||{});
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
  ensureStaffDirectory_();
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


/**
 * Staff directory imported from the school's supplied staff list.
 * Kept separately from issued ID-card records so choosing a name does not
 * create or overwrite a card until the operator uploads a passport and saves.
 */
const STAFF_DIRECTORY_SEED_ = [[1,"Mr Olowookere Benson Adebayo","Principal","NCE (1983); BSC (1994); M.Ed (2002)","8032158494"],[2,"Mr. Olowa Adeniyi","V.P. Admin","B.A (2004)","7035365643"],[3,"Mr. Fayinka Mathew Olubunmi","V.P Acad","B.Sc (2000)","8066259276"],[4,"Mr. Adebayo Akinlabi Festus","H.O.D (S)","B.Eng (2003)","8035998013"],[5,"Mrs. Olugbenga Omolade Mercy","HOD(C)","HND (2012)","7030671953"],[6,"Mr Ayanwale Victor Segun","Registrar","B.Sc (2017)","8131504306"],[7,"Mr. Ojo Oluwatosin Dayo","TEACHING","B.SC (2014)","7033172464"],[8,"Mr Osuntoyinbo Gabriel Ola","TEACHING","B.A Ed (1998)","8032320643"],[9,"Mrs Daramola Olu Janet","TEACHING","B.ED (2001)","8066255010"],[10,"Mr Fasusi A.J","TEACHING","B.A.Ed (2004)","8060293182"],[11,"Mr Adepoju Kayode Augustine","TEACHING","B.Ed (1995)","8030703415"],[12,"Mr Bolarin C.O","TEACHING","B.A. Ed (1998)","7062961092"],[13,"Mrs. Olatunde Kehinde","TEACHING","B.A","7033812947"],[14,"Mr. Aluko Taiwo","TEACHING","","8066613683"],[15,"Mr Aluko Samuel Oluwafemi","TEACHING","B.Sc (2016)","8037303283"],[16,"Miss Wahab Fatima Mobayomi","TEACHING","HND (2016)","7037570334"],[17,"Mrs. Ajayi Tinuade Deborah","TEACHING","HND (2001)","8136413872"],[18,"Mr. Jimoh Sikiru Abiodun","TEACHING","B.sc (2017)","7069358813"],[19,"Miss Ogunbayo Funmilayo Aminat","TEACHING","HND (2015)","8067750872"],[20,"Miss Ayeni Oluwanifise Ifeoluwa","TEACHING","Bsc. (2017)","8065042625"],[21,"Dania Babawale Ayodeji","TEACHING","B.ED (2020)","8142375898"],[23,"Mrs. Ajayi Opeyemi Sabena","TEACHING","B.SC","7032411529"],[24,"Mrs. Esan Oluyinka Adeola","TEACHING","B.SC (2019)","8134569813"],[25,"Mr Ogunsakin David Omolayo","TEACHING","B.SC 2011","7038102777"],[26,"Mr. Akinyemi Emmanuel Oluwatosin","TEACHING","B.A 2016","8132430773"],[27,"Mr. Falade Joseph","TEACHING","B.SC 2015","8062634266"],[38,"Miss Owolabi Temidayo Funmilayo","TEACHING","B.A 2025","9036674354"],[29,"Miss. Abegunde Precious Oreofe","TEACHING","B.A. 2024","8145020838"],[30,"Mr. Babalola Ayomide Micheal","TEACHING","B.SC 2023","9133083594"],[31,"Mr. Folagbade Omotayo","TEACHING","HND (2015)","7062908754"],[32,"Miss Olaleye Modupe Ayoola","TEACHING","NCE (2008)","8060028353"],[33,"Miss Abiola Bukola Glory","TEACHING","NCE (2020)","8082834924"],[34,"Mr Gabriel Stephen","TEACHING","NCE","8107921611"],[35,"Mr Abolarin Joseph","Bursar","","8062297435"],[36,"Miss Akintola Bukunmi Deborah","Laboratory Attendant","ND (2019)","8140455609"],[37,"Mrs Agbomola Mayowa Glory","Secretary","Diploma","8068723213"],[38,"Mr Ayilala J.O.","Night Guard","","8134507539"],[39,"Miss Gbadebo Wemimo","Nurse","WASSCE 2008","8066242952"],[40,"Mr Amao Jacob Peter","Gardener","","8065163691"],[41,"Mrs Akinwumi Oluwaseun Tosin","Bus Helper","","8066242952"],[42,"Mr Daramola Michael Ajewole","Driver","Trade Test 1","8065819668"],[43,"Mr. Ogidi James Idowu","Technical","ND 2005","8137458814"],[44,"Mr. Falade Temidayo","Day Security","","9076523474"],[45,"Mr. Abolaji Abayomi","Day Security","","8102786023"],[46,"Mrs Oluyemi Bosede","Cleaner","","9157870461"],[47,"Mrs Agboola Mary Titilayo","Cleaner","","8145101796"],[48,"Laisi Bose","Cleaner","","7042404011"],[49,"Mrs. Olaniyan Bola","Cook","","9134232375"],[50,"Mrs Afuye Elizabeth Titilayo","Cook","","8065721350"]];
function staffDirectorySheet_() {
  const ss=SpreadsheetApp.openById(PropertiesService.getScriptProperties().getProperty('IDCARD_SHEET_ID'));
  let sh=ss.getSheetByName('Staff Directory');
  if(!sh){
    sh=ss.insertSheet('Staff Directory');
    sh.appendRow(['Source S/N','Full Name','Designation','Qualification with Date','Telephone Number']);
    sh.setFrozenRows(1); sh.getRange(1,1,1,5).setFontWeight('bold');
  }
  return sh;
}
function ensureStaffDirectory_() {
  const p=PropertiesService.getScriptProperties();
  if(p.getProperty('IDCARD_STAFF_DIRECTORY_IMPORTED')==='1') return;
  const sh=staffDirectorySheet_();
  if(sh.getLastRow()<=1){
    const rows=STAFF_DIRECTORY_SEED_.map(r=>[r[0],r[1],r[2],r[3],r[4]]);
    if(rows.length) sh.getRange(2,1,rows.length,5).setValues(rows);
    sh.autoResizeColumns(1,5);
  }
  p.setProperty('IDCARD_STAFF_DIRECTORY_IMPORTED','1');
}
function listDirectory_() {
  const sh=staffDirectorySheet_(), values=sh.getDataRange().getDisplayValues();
  return {ok:true,staff:values.slice(1).filter(r=>r[1]).map((r,i)=>({
    id:String(i+1),sourceNumber:String(r[0]||''),name:String(r[1]||''),
    designation:String(r[2]||''),qualification:String(r[3]||''),phone:String(r[4]||'')
  }))};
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
function verifyPage_(token){
  const sh=store_().sheet,rows=sh.getDataRange().getValues();
  let r=null;
  for(let i=1;i<rows.length;i++){
    if(token&&String(rows[i][10]||'')===token){r=rows[i];break;}
  }
  const esc=v=>String(v==null?'':v).replace(/[&<>"']/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));
  const page=(title,body)=>HtmlService.createHtmlOutput(
    '<!doctype html><html><head><meta name="viewport" content="width=device-width,initial-scale=1"><meta charset="utf-8"><title>'+esc(title)+'</title></head><body style="margin:0;background:#f3f6fb;font-family:Arial,Helvetica,sans-serif;color:#172b4d">'+body+'</body></html>'
  ).setTitle(title);
  const shellStart='<main style="box-sizing:border-box;width:calc(100% - 28px);max-width:560px;margin:28px auto;padding:26px 22px;background:#fff;border:1px solid #dce4ef;border-radius:18px;box-shadow:0 8px 28px rgba(16,40,74,.08)">';
  const header='<div style="text-align:center;border-bottom:3px solid #0756a8;padding-bottom:17px;margin-bottom:20px"><div style="font-size:12px;font-weight:800;letter-spacing:1.4px;color:#0756a8">GREATER TOMORROW MODEL COLLEGE</div><h1 style="font-size:21px;line-height:1.25;margin:9px 0 0;color:#10284a">STAFF ID VERIFICATION</h1></div>';
  if(!r)return page('GTMC Staff ID Verification',shellStart+header+'<div style="padding:16px;border-radius:10px;background:#fff1f0;color:#b42318;font-weight:800;text-align:center">INVALID QR CODE</div><p style="text-align:center;line-height:1.6">This verification code is not recognised. Please contact the school administration.</p></main>');
  let design={};try{design=JSON.parse(r[11]||'{}')}catch(e){}
  const today=Utilities.formatDate(new Date(),Session.getScriptTimeZone(),'yyyy-MM-dd');
  const expiry=dateValue_(r[4]);
  const assigned=String(r[1]||'').trim()!=='';
  const expired=!!expiry&&expiry<today;
  const status=!assigned?'NOT YET ASSIGNED':expired?'EXPIRED':'VALID';
  const statusColor=!assigned?'#9a6700':expired?'#b42318':'#16803c';
  const statusBg=!assigned?'#fff7df':expired?'#fff0ef':'#eaf7ef';
  const dateText=v=>{
    const value=dateValue_(v);
    if(!value)return 'NOT PROVIDED';
    const m=value.match(/^(\\d{4})-(\\d{2})-(\\d{2})$/);
    return m?m[3]+'/'+m[2]+'/'+m[1]:value;
  };
  const row=(label,value)=>'<div style="display:flex;gap:12px;justify-content:space-between;padding:13px 0;border-bottom:1px solid #edf1f6"><span style="font-size:12px;color:#64748b;font-weight:700;letter-spacing:.35px">'+label+'</span><strong style="font-size:14px;text-align:right;color:#10284a;overflow-wrap:anywhere">'+esc(value||'NOT PROVIDED')+'</strong></div>';
  const staffId=String(r[0]||'');
  const name=assigned?String(r[1]):'NOT YET ASSIGNED';
  const designation=assigned?String(r[2]||'NOT PROVIDED'):'NOT YET ASSIGNED';
  const phone=String(design.phone||'');
  const details=row('STAFF ID',staffId)+row('FULL NAME',name)+row('DESIGNATION',designation)+(phone?row('PHONE NUMBER',phone):'')+row('DATE ISSUED',dateText(r[3]))+row('DATE EXPIRED',dateText(r[4]));
  const note=!assigned?'This QR code has been reserved by Greater Tomorrow Model College but has not yet been assigned to a staff member.':expired?'This staff ID has passed its expiry date. It is no longer valid for identification.':'This staff record was issued through the Greater Tomorrow Model College ID Card system.';
  const body=shellStart+header+
    '<div style="text-align:center;margin:0 auto 18px;padding:12px 14px;border-radius:10px;background:'+statusBg+';color:'+statusColor+';font-size:17px;font-weight:900;letter-spacing:1px">'+status+'</div>'+
    '<section>'+details+'</section>'+
    '<p style="margin:20px 0 0;padding:14px;border-radius:10px;background:#f4f7fb;color:#475569;font-size:13px;line-height:1.6">'+esc(note)+'</p>'+
    '<footer style="margin-top:22px;text-align:center;color:#94a3b8;font-size:11px">OFFICIAL STAFF ID VERIFICATION · GTMC</footer></main>';
  return page('GTMC Staff ID Verification — '+status,body);
}

function applyDesign_(design){const sh=store_().sheet,rows=sh.getDataRange().getValues();for(let i=1;i<rows.length;i++){if(!rows[i][0])continue;let old={};try{old=JSON.parse(rows[i][11]||'{}')}catch(e){}const next=Object.assign({},old,design||{});sh.getRange(i+1,12).setValue(JSON.stringify(next));}return {ok:true,count:Math.max(0,rows.length-1)};}

function passportBackupSheet_(){const ss=SpreadsheetApp.openById(PropertiesService.getScriptProperties().getProperty('IDCARD_SHEET_ID'));let sh=ss.getSheetByName('Passport Backups');if(!sh){sh=ss.insertSheet('Passport Backups');sh.appendRow(['Record ID','Original Photo File ID','Backup Created At']);sh.setFrozenRows(1);}return sh;}
function backupPassport_(id){const st=store_(),rows=st.sheet.getDataRange().getValues(),sh=passportBackupSheet_(),br=sh.getDataRange().getValues();for(let i=1;i<br.length;i++)if(String(br[i][0])===String(id))return {ok:true,alreadyBackedUp:true};for(let i=1;i<rows.length;i++)if(String(rows[i][0])===String(id)){if(!rows[i][6])throw new Error('No passport photograph is saved.');const copy=DriveApp.getFileById(String(rows[i][6])).makeCopy('Original passport backup '+id,st.folder);copy.setSharing(DriveApp.Access.PRIVATE,DriveApp.Permission.NONE);sh.appendRow([String(id),copy.getId(),new Date().toISOString()]);return {ok:true};}throw new Error('Staff record not found.');}
function restorePassport_(id){const st=store_(),rows=st.sheet.getDataRange().getValues(),br=passportBackupSheet_().getDataRange().getValues();let fid='';for(let i=1;i<br.length;i++)if(String(br[i][0])===String(id)){fid=String(br[i][1]);break;}if(!fid)throw new Error('No original passport backup exists.');const file=st.folder.createFile(DriveApp.getFileById(fid).getBlob()).setName('restored-passport-'+id);file.setSharing(DriveApp.Access.PRIVATE,DriveApp.Permission.NONE);for(let i=1;i<rows.length;i++)if(String(rows[i][0])===String(id)){st.sheet.getRange(i+1,7,1,2).setValues([[file.getId(),'https://drive.google.com/uc?export=view&id='+file.getId()]]);return {ok:true};}throw new Error('Staff record not found.');}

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
 const keys=['template','layout','classicStyle','headerHeight','headerAlign','headerNameSize','headerSubSize','n1','n2','loc','motto','ft1','ft2','ret','sigc','nh','nt','navy','royal','red','tx','hf','shape','hl','wm','wmo','sm','ssg','snt','extra','qrFrontX','qrFrontY','qrBackY','qrSizeMm'];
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
