/**
 * GTMC Staff ID Card Maker — private records backend.
 * Deploy as Web App: Execute as Me; access Anyone.
 * Default administrator is created automatically on first request.
 */
const APP = { version: '1.0.0', sheet: 'Staff Records', folder: 'GTMC ID Card Photos' };
function doGet(e) {
  ensureSetup_();
  const cb = e && e.parameter && e.parameter.callback;
  const action = e && e.parameter && e.parameter.action;
  if (action !== 'health') return output_({ ok:false, error:'Use the application interface.' }, cb);
  return output_({ ok:true, app:'GTMC ID Card Maker API', version:APP.version }, cb);
}
function doPost(e) {
  const cb = e && e.parameter && e.parameter.callback;
  try {
    // The GitHub Pages frontend posts through a hidden iframe to avoid browser CORS failures.
    const raw = e && e.parameter && e.parameter.payload ||
      e && e.postData && e.postData.contents || '{}';
    const req = JSON.parse(raw);
    const result = route_(req);
    return output_(result, cb);
  } catch (err) {
    return output_({ ok:false, error:String(err && err.message || err) }, cb);
  }
}
function output_(obj, callback) {
  const json = JSON.stringify(obj);
  if (callback === 'parent.postMessage')
    return ContentService.createTextOutput('parent.postMessage(' + json + ', "*")').setMimeType(ContentService.MimeType.JAVASCRIPT);
  if (callback && /^[A-Za-z_$][\w.$]*$/.test(callback))
    return ContentService.createTextOutput(callback + '(' + json + ')').setMimeType(ContentService.MimeType.JAVASCRIPT);
  return ContentService.createTextOutput(json).setMimeType(ContentService.MimeType.JSON);
}
function route_(r) {
  ensureSetup_();
  switch (r.action) {
    case 'login': return login_(r);
    case 'logout': return logout_(r);
    case 'list': requireSession_(r.token); return list_();
    case 'save': requireSession_(r.token); return save_(r.record || {});
    case 'delete': requireSession_(r.token); return delete_(r.id);
    case 'get': requireSession_(r.token); return get_(r.id);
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
  CacheService.getScriptCache().put('idcard_session_'+token,'admin',21600);
  return {ok:true,token:token,expiresIn:21600};
}
function requireSession_(token) {
  if (!token || CacheService.getScriptCache().get('idcard_session_'+token)!=='admin')
    throw new Error('Your session has expired. Please sign in again.');
}
function logout_(r) { if(r.token) CacheService.getScriptCache().remove('idcard_session_'+r.token); return {ok:true}; }
function setupStorage_() {
  const p=PropertiesService.getScriptProperties();
  let ssId=p.getProperty('IDCARD_SHEET_ID'), folderId=p.getProperty('IDCARD_FOLDER_ID');
  if (!ssId) {
    const ss=SpreadsheetApp.create('GTMC Staff ID Card Records');
    const sh=ss.getActiveSheet(); sh.setName(APP.sheet);
    sh.appendRow(['Record ID','Full Name','Designation','Date Issued','Date Expired','Extra Fields JSON','Photo File ID','Photo URL','Created At','Updated At']);
    sh.setFrozenRows(1); sh.getRange(1,1,1,10).setFontWeight('bold');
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
  const headers=sh.getRange(1,1,1,Math.max(10,sh.getLastColumn())).getValues()[0];
  if(headers[2]==='Staff ID') {
    const rows=sh.getDataRange().getValues();
    const migrated=[['Record ID','Full Name','Designation','Date Issued','Date Expired','Extra Fields JSON','Photo File ID','Photo URL','Created At','Updated At']];
    for(let i=1;i<rows.length;i++){const r=rows[i];migrated.push([r[0],r[1],r[3],'',r[4],r[5],r[6],r[7],r[8],r[9]]);}
    sh.clearContents(); sh.getRange(1,1,migrated.length,10).setValues(migrated);
    sh.setFrozenRows(1); sh.getRange(1,1,1,10).setFontWeight('bold');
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
function row_(r) { return {id:String(r[0]),name:String(r[1]),designation:String(r[2]),dateIssued:dateValue_(r[3]),dateExpired:dateValue_(r[4]),extra:safeJson_(r[5]),photoUrl:String(r[7]||''),createdAt:String(r[8]||''),updatedAt:String(r[9]||'')}; }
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
    let photoId='', photoUrl='';
    for(let i=1;i<rows.length;i++) if(String(rows[i][0])===id){photoId=String(rows[i][6]||'');photoUrl=String(rows[i][7]||'');break;}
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
      findCreated_(rows,id)||now.toISOString(),now.toISOString()];
    let found=false;
    for(let i=1;i<rows.length;i++) if(String(rows[i][0])===id){sh.getRange(i+1,1,1,data.length).setValues([data]);found=true;break;}
    if(!found) sh.appendRow(data);
    return {ok:true,record:{id,name,designation:data[2],dateIssued:data[3],dateExpired:data[4],extra:data[5]?JSON.parse(data[5]):[],photoUrl,createdAt:data[8],updatedAt:data[9]}};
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
