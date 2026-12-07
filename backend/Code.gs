const APP = { title: 'טסים לרבי!', sessionSeconds: 21600, maxAttempts: 5, lockSeconds: 900 };

function doGet(e) {
  if (e && e.parameter && (e.parameter.api === 'verifyParticipant' || e.parameter.api === 'logoutParticipant')) {
    const p = e.parameter;
    const callback = String(p.callback || '');
    if (!callback || !/^[A-Za-z_$][0-9A-Za-z_$.]*$/.test(callback)) {
      return ContentService.createTextOutput('/* invalid callback */').setMimeType(ContentService.MimeType.JAVASCRIPT);
    }
    let result;
    if (p.api === 'logoutParticipant') {
      logoutParticipant(String(p.token || ''));
      result = {ok:true};
    } else {
      try {
        const id = requireParticipant_(String(p.token || ''));
        const rows = ensureSheet_('Participants',['participantId','firstName','lastName','codeSalt','codeHash','active','createdAt']).getDataRange().getValues();
        const participant = rows.slice(1).find(r => String(r[0]) === id);
        if (!participant) throw new Error('החשבון לא נמצא.');
        result = {ok:true,participant:{participantId:id,firstName:String(participant[1]),lastName:String(participant[2])}};
      } catch (err) {
        result = {ok:false,message:String(err && err.message || 'נדרשת התחברות מחדש.')};
      }
    }
    const json = JSON.stringify(result).replace(/</g, '\\u003c');
    return ContentService.createTextOutput(callback + '(' + json + ');').setMimeType(ContentService.MimeType.JAVASCRIPT);
  }
  if (e && e.parameter && e.parameter.api === 'public') {
    const callback = String(e.parameter.callback || '');
    const payload = JSON.stringify(getPublicData()).replace(/</g, '\\u003c');
    if (callback && /^[A-Za-z_$][0-9A-Za-z_$.]*$/.test(callback)) {
      return ContentService.createTextOutput(callback + '(' + payload + ');')
        .setMimeType(ContentService.MimeType.JAVASCRIPT);
    }
    return ContentService.createTextOutput(payload).setMimeType(ContentService.MimeType.JSON);
  }
  if (e && e.parameter && e.parameter.page === 'participant') {
    return HtmlService.createHtmlOutputFromFile('Participant')
      .setTitle(APP.title + ' — אזור אישי')
      .addMetaTag('viewport', 'width=device-width, initial-scale=1');
  }
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle(APP.title + ' — ניהול')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

/** Run once from the Apps Script editor. Enter 7707 in the prompt. */
function setupTripSystem() {
  const props = PropertiesService.getScriptProperties();
  let id = props.getProperty('TRIP_SPREADSHEET_ID');
  let ss;
  if (id) {
    ss = SpreadsheetApp.openById(id);
  } else {
    // Prefer the spreadsheet this Apps Script project is bound to.
    // Create a separate database only if the script is standalone.
    ss = SpreadsheetApp.getActiveSpreadsheet();
    if (!ss) ss = SpreadsheetApp.create('טסים לרבי — מסד נתונים');
    id = ss.getId();
    props.setProperty('TRIP_SPREADSHEET_ID', id);
  }
  const schemas = {
    Settings:['key','value','updatedAt'],
    Packing:['id','bag','name','quantity','unlockDays','sortOrder','active'],
    Calendar:['id','date','title','description','active'],
    Challenges:['id','title','description','active'],
    Surprises:['id','date','content','active'],
    Route:['id','name','address','notes','sortOrder','active'],
    Assets:['id','name','driveFileId','type','active'],
    Budget:['id','title','amount','category','active'],
    Progress:['participantId','itemKey','completed','updatedAt'],
    Participants:['participantId','firstName','lastName','codeSalt','codeHash','active','createdAt'],
    Journal:['participantId','content','updatedAt'],
    Audit:['timestamp','adminAction','details']
  };
  Object.keys(schemas).forEach(name => {
    let sh = ss.getSheetByName(name);
    if (!sh) sh = ss.insertSheet(name);
    if (sh.getLastRow() === 0) sh.appendRow(schemas[name]);
  });
  const sh = ss.getSheetByName('Settings');
  if (sh.getLastRow() === 1) [
    ['flightDate','2027-02-03T00:00:00+02:00'],
    ['siteTitle','טסים לרבי!'],
    ['heroTitle','עוד מעט טסים לרבי!'],
    ['packingUnlockDays',JSON.stringify({suitcase:6,trolley:4,backpack:1,departure:0})]
  ].forEach(r => sh.appendRow([r[0],r[1],new Date()]));

  if (!props.getProperty('ADMIN_PASSWORD_HASH')) {
    const ui = SpreadsheetApp.getUi();
    const answer = ui.prompt('הגדרת סיסמת מנהל','הזן את הסיסמה הראשונית שבחרת. בפרויקט הזה יש להזין: 7707',ui.ButtonSet.OK_CANCEL);
    if (answer.getSelectedButton() !== ui.Button.OK) return;
    const initialPassword = answer.getResponseText();
    if (!initialPassword) throw new Error('לא הוזנה סיסמה.');
    const salt = Utilities.getUuid();
    props.setProperties({ADMIN_PASSWORD_SALT:salt,ADMIN_PASSWORD_HASH:hash_(salt,initialPassword)});
  }
  Logger.log('ההקמה הושלמה. גיליון הנתונים: ' + ss.getUrl());
}

function getPublicData() {
  const ss = db_();
  return {
    settings: Object.assign({features:{home:true,days:true,packing:true,exit:true,route:true,surprise:true,challenges:true,flight:true,budget:true,weight:true,achievements:true,journal:true}},settings_(ss)),
    packing: objects_(ss.getSheetByName('Packing')),
    calendar: objects_(ss.getSheetByName('Calendar')),
    challenges: objects_(ss.getSheetByName('Challenges')),
    surprises: objects_(ss.getSheetByName('Surprises')),
    route: objects_(ss.getSheetByName('Route')),
    assets: objects_(ss.getSheetByName('Assets')),
    budget: objects_(ss.getSheetByName('Budget'))
  };
}

function loginAdmin(password) {
  const cache = CacheService.getScriptCache();
  if (cache.get('admin-lock')) return {ok:false,message:'יותר מדי ניסיונות. נסה שוב בעוד 15 דקות.'};
  const p = PropertiesService.getScriptProperties();
  const salt = p.getProperty('ADMIN_PASSWORD_SALT');
  const expected = p.getProperty('ADMIN_PASSWORD_HASH');
  if (!salt || !expected) return {ok:false,message:'יש להריץ setupTripSystem בעורך Apps Script.'};
  if (!equal_(expected,hash_(salt,String(password || '')))) {
    const n = Number(cache.get('admin-attempts') || 0) + 1;
    cache.put('admin-attempts',String(n),APP.lockSeconds);
    if (n >= APP.maxAttempts) { cache.put('admin-lock','1',APP.lockSeconds); cache.remove('admin-attempts'); }
    return {ok:false,message:'סיסמה שגויה.'};
  }
  cache.remove('admin-attempts'); cache.remove('admin-lock');
  const token = Utilities.getUuid() + Utilities.getUuid();
  cache.put('admin-session-' + hashToken_(token),'admin',APP.sessionSeconds);
  return {ok:true,token:token,expiresIn:APP.sessionSeconds};
}

function logoutAdmin(token) {
  if (token) CacheService.getScriptCache().remove('admin-session-' + hashToken_(token));
  return {ok:true};
}

function saveAdminSettings(token,updates) {
  requireAdmin_(token);
  const allowed = ['flightDate','siteTitle','heroTitle','packingUnlockDays','features','dailyTask'];
  if (!updates || typeof updates !== 'object') throw new Error('הגדרות לא תקינות.');
  const sh = db_().getSheetByName('Settings'), rows = sh.getDataRange().getValues(), now = new Date();
  Object.keys(updates).forEach(key => {
    if (!allowed.includes(key)) throw new Error('שדה אסור: ' + key);
    const value = typeof updates[key] === 'string' ? updates[key].slice(0,5000) : JSON.stringify(updates[key]);
    const i = rows.findIndex((r,n) => n > 0 && r[0] === key);
    if (i < 0) sh.appendRow([key,value,now]); else sh.getRange(i+1,2,1,2).setValues([[value,now]]);
  });
  audit_('עדכון הגדרות',Object.keys(updates).join(', '));
  return {ok:true};
}

function saveAdminRows(token,table,rows) {
  requireAdmin_(token);
  const schemas = {
    Packing:['id','bag','name','quantity','unlockDays','sortOrder','active'],
    Calendar:['id','date','title','description','active'],
    Challenges:['id','title','description','active'],
    Surprises:['id','date','content','active'],
    Route:['id','name','address','notes','sortOrder','active'],
    Assets:['id','name','driveFileId','type','active'],
    Budget:['id','title','amount','category','active']
  };
  if (!schemas[table] || !Array.isArray(rows) || rows.length > 500) throw new Error('טבלה או נתונים לא תקינים.');
  const sh = db_().getSheetByName(table);
  sh.clearContents(); sh.appendRow(schemas[table]);
  rows.forEach(r => sh.appendRow(schemas[table].map(k => r[k] == null ? '' : r[k])));
  audit_('עדכון תוכן',table + ': ' + rows.length);
  return {ok:true,count:rows.length};
}


function listParticipants(token) {
  requireAdmin_(token);
  const sh = ensureSheet_('Participants',['participantId','firstName','lastName','codeSalt','codeHash','active','createdAt']);
  return sh.getDataRange().getValues().slice(1).filter(r=>r[0]).map(r=>({participantId:String(r[0]),firstName:String(r[1]),lastName:String(r[2]),active:r[5]===true||String(r[5]).toLowerCase()==='true'}));
}
function createParticipant(token,firstName,lastName,accessCode) {
  requireAdmin_(token);
  firstName=cleanName_(firstName); lastName=cleanName_(lastName); accessCode=String(accessCode||'').trim();
  if(!firstName||!lastName) throw new Error('יש להזין שם פרטי ושם משפחה.');
  if(!/^\d{8,12}$/.test(accessCode)) throw new Error('הקוד האישי חייב להכיל 8 עד 12 ספרות.');
  const sh=ensureSheet_('Participants',['participantId','firstName','lastName','codeSalt','codeHash','active','createdAt']);
  const rows=sh.getDataRange().getValues();
  if(rows.slice(1).some(r=>cleanName_(r[1]).toLowerCase()===firstName.toLowerCase()&&cleanName_(r[2]).toLowerCase()===lastName.toLowerCase())) throw new Error('כבר קיים משתתף עם השם הזה.');
  const id=Utilities.getUuid(),salt=Utilities.getUuid();
  sh.appendRow([id,firstName,lastName,salt,participantCodeHash_(salt,accessCode),true,new Date()]);
  audit_('יצירת משתתף',firstName+' '+lastName);
  return {ok:true,participantId:id};
}
function registerParticipant(firstName,lastName,accessCode,confirmCode) {
  firstName=cleanName_(firstName); lastName=cleanName_(lastName);
  accessCode=String(accessCode||'').trim(); confirmCode=String(confirmCode||'').trim();
  if(!firstName||!lastName) throw new Error('יש להזין שם פרטי ושם משפחה.');
  if(!/^\d{8,12}$/.test(accessCode)) throw new Error('הקוד האישי חייב להכיל 8 עד 12 ספרות.');
  if(accessCode!==confirmCode) throw new Error('שני הקודים אינם זהים. בדקו והקלידו שוב.');
  const cache=CacheService.getScriptCache();
  const signupKey='signup-'+hashToken_((firstName+'|'+lastName).toLowerCase());
  if(cache.get(signupKey+'-lock')) throw new Error('בוצעו יותר מדי ניסיונות הרשמה בשם הזה. נסו שוב בעוד 15 דקות.');
  const lock=LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const sh=ensureSheet_('Participants',['participantId','firstName','lastName','codeSalt','codeHash','active','createdAt']);
    const rows=sh.getDataRange().getValues();
    if(rows.slice(1).some(r=>cleanName_(r[1]).toLowerCase()===firstName.toLowerCase()&&cleanName_(r[2]).toLowerCase()===lastName.toLowerCase())) {
      const n=Number(cache.get(signupKey+'-n')||0)+1;
      cache.put(signupKey+'-n',String(n),APP.lockSeconds);
      if(n>=APP.maxAttempts){cache.put(signupKey+'-lock','1',APP.lockSeconds);cache.remove(signupKey+'-n');}
      throw new Error('כבר קיים חשבון בשם המלא הזה. נסו להתחבר, או פנו למנהל אם זה החשבון שלכם.');
    }
    const id=Utilities.getUuid(),salt=Utilities.getUuid(),codeHash=participantCodeHash_(salt,accessCode);
    sh.appendRow([id,firstName,lastName,salt,codeHash,true,new Date()]);
    audit_('הרשמה עצמית',firstName+' '+lastName);
    cache.remove(signupKey+'-n');cache.remove(signupKey+'-lock');
    const token=Utilities.getUuid()+Utilities.getUuid();
    cache.put('part-session-'+hashToken_(token),id+'|'+codeHash,APP.sessionSeconds);
    return {ok:true,token:token,expiresIn:APP.sessionSeconds,participant:{firstName:firstName,lastName:lastName}};
  } finally {
    lock.releaseLock();
  }
}
function resetParticipantCode(token,participantId,newCode) {
  requireAdmin_(token); newCode=String(newCode||'').trim();
  if(!/^\d{8,12}$/.test(newCode)) throw new Error('הקוד האישי חייב להכיל 8 עד 12 ספרות.');
  const sh=ensureSheet_('Participants',['participantId','firstName','lastName','codeSalt','codeHash','active','createdAt']), rows=sh.getDataRange().getValues();
  const i=rows.findIndex((r,n)=>n>0&&String(r[0])===String(participantId));
  if(i<1) throw new Error('המשתתף לא נמצא.');
  const salt=Utilities.getUuid(); sh.getRange(i+1,4,1,2).setValues([[salt,hash_(salt,newCode)]]);
  audit_('איפוס קוד משתתף',String(rows[i][1])+' '+String(rows[i][2])); return {ok:true};
}
function setParticipantActive(token,participantId,active) {
  requireAdmin_(token); if(typeof active!=='boolean') throw new Error('מצב חשבון לא תקין.');
  const sh=ensureSheet_('Participants',['participantId','firstName','lastName','codeSalt','codeHash','active','createdAt']),rows=sh.getDataRange().getValues();
  const i=rows.findIndex((r,n)=>n>0&&String(r[0])===String(participantId)); if(i<1) throw new Error('המשתתף לא נמצא.');
  sh.getRange(i+1,6).setValue(active); audit_(active?'הפעלת משתתף':'השבתת משתתף',String(rows[i][1])+' '+String(rows[i][2])); return {ok:true};
}
function loginParticipant(firstName,lastName,accessCode) {
  firstName=cleanName_(firstName); lastName=cleanName_(lastName); accessCode=String(accessCode||'').trim();
  if(!firstName||!lastName||!accessCode) return {ok:false,message:'יש למלא שם פרטי, שם משפחה וקוד אישי.'};
  const cache=CacheService.getScriptCache(),lock='part-lock-'+hashToken_((firstName+'|'+lastName).toLowerCase());
  if(cache.get(lock)) return {ok:false,message:'יותר מדי ניסיונות. נסו שוב בעוד 15 דקות.'};
  const rows=ensureSheet_('Participants',['participantId','firstName','lastName','codeSalt','codeHash','active','createdAt']).getDataRange().getValues();
  const r=rows.slice(1).find(x=>cleanName_(x[1]).toLowerCase()===firstName.toLowerCase()&&cleanName_(x[2]).toLowerCase()===lastName.toLowerCase());
  const currentHash=r?String(r[4]):'';
  const newHash=r?participantCodeHash_(String(r[3]),accessCode):'';
  const legacyHash=r?hash_(String(r[3]),accessCode):'';
  const valid=r&&(equal_(currentHash,newHash)||equal_(currentHash,legacyHash));
  if(!valid||!(r[5]===true||String(r[5]).toLowerCase()==='true')){
    const k=lock+'-n',n=Number(cache.get(k)||0)+1;cache.put(k,String(n),APP.lockSeconds);if(n>=APP.maxAttempts){cache.put(lock,'1',APP.lockSeconds);cache.remove(k);}
    return {ok:false,message:'פרטי ההתחברות אינם נכונים או שהחשבון אינו פעיל.'};
  }
  // Migrate older salted SHA-256 records to a server-secret HMAC on successful login.
  if(!equal_(currentHash,newHash)){
    const rowIndex=rows.findIndex(x=>String(x[0])===String(r[0]))+1;
    ensureSheet_('Participants',['participantId','firstName','lastName','codeSalt','codeHash','active','createdAt']).getRange(rowIndex,5).setValue(newHash);
  }
  cache.remove(lock+'-n');const t=Utilities.getUuid()+Utilities.getUuid();cache.put('part-session-'+hashToken_(t),String(r[0])+'|'+newHash,APP.sessionSeconds);
  return {ok:true,token:t,expiresIn:APP.sessionSeconds,participant:{firstName:String(r[1]),lastName:String(r[2])}};
}
function logoutParticipant(t){if(t)CacheService.getScriptCache().remove('part-session-'+hashToken_(String(t)));return {ok:true};}
function requireParticipant_(t){
  const session=t&&CacheService.getScriptCache().get('part-session-'+hashToken_(String(t)));
  if(!session)throw new Error('ההתחברות פגה. יש להתחבר מחדש.');
  const parts=String(session).split('|'),id=parts[0],sessionHash=parts[1]||'';
  const rows=ensureSheet_('Participants',['participantId','firstName','lastName','codeSalt','codeHash','active','createdAt']).getDataRange().getValues();
  const r=rows.slice(1).find(x=>String(x[0])===id);
  if(!r||!(r[5]===true||String(r[5]).toLowerCase()==='true')||!equal_(String(r[4]),sessionHash)){
    CacheService.getScriptCache().remove('part-session-'+hashToken_(String(t)));
    throw new Error('החשבון אינו פעיל או שהקוד האישי הוחלף. יש להתחבר מחדש.');
  }
  return id;
}
function getParticipantData(t){
  const id=requireParticipant_(t),pr=ensureSheet_('Progress',['participantId','itemKey','completed','updatedAt']).getDataRange().getValues(),jr=ensureSheet_('Journal',['participantId','content','updatedAt']).getDataRange().getValues(),progress={};
  pr.slice(1).forEach(r=>{if(String(r[0])===id)progress[String(r[1])]=r[2]===true||String(r[2]).toLowerCase()==='true';});
  const j=jr.slice(1).find(r=>String(r[0])===id);return {ok:true,progress:progress,journal:j?String(j[1]||''):''};
}
function saveParticipantProgress(t,itemKey,completed){
  const id=requireParticipant_(t),key=String(itemKey||'').slice(0,200);if(!key||typeof completed!=='boolean')throw new Error('נתוני התקדמות לא תקינים.');
  const sh=ensureSheet_('Progress',['participantId','itemKey','completed','updatedAt']),rows=sh.getDataRange().getValues(),i=rows.findIndex((r,n)=>n>0&&String(r[0])===id&&String(r[1])===key),record=[id,key,completed,new Date()];
  if(i<0)sh.appendRow(record);else sh.getRange(i+1,1,1,4).setValues([record]);return {ok:true};
}
function saveParticipantJournal(t,content){
  const id=requireParticipant_(t),sh=ensureSheet_('Journal',['participantId','content','updatedAt']),rows=sh.getDataRange().getValues(),i=rows.findIndex((r,n)=>n>0&&String(r[0])===id),record=[id,String(content||'').slice(0,20000),new Date()];
  if(i<0)sh.appendRow(record);else sh.getRange(i+1,1,1,3).setValues([record]);return {ok:true};
}
function participantCodeHash_(salt,code){
  const props=PropertiesService.getScriptProperties();
  let pepper=props.getProperty('PARTICIPANT_CODE_PEPPER');
  if(!pepper){pepper=Utilities.getUuid()+Utilities.getUuid();props.setProperty('PARTICIPANT_CODE_PEPPER',pepper);}
  return hex_(Utilities.computeHmacSha256Signature(String(salt)+':'+String(code),pepper,Utilities.Charset.UTF_8));
}
function ensureSheet_(name,headers){const ss=db_();let sh=ss.getSheetByName(name);if(!sh)sh=ss.insertSheet(name);if(sh.getLastRow()===0)sh.appendRow(headers);return sh;}
function cleanName_(v){return String(v||'').trim().replace(/\s+/g,' ').slice(0,60);}

function changeAdminPassword(token,newPassword) {
  requireAdmin_(token);
  const password = String(newPassword || '');
  if (password.length < 12 || !/[A-Za-z]/.test(password) || !/[0-9]/.test(password)) throw new Error('בחר סיסמה באורך 12 תווים לפחות, עם אותיות ומספרים.');
  const salt = Utilities.getUuid();
  PropertiesService.getScriptProperties().setProperties({ADMIN_PASSWORD_SALT:salt,ADMIN_PASSWORD_HASH:hash_(salt,password)});
  audit_('שינוי סיסמה','הסיסמה עודכנה');
  return {ok:true};
}

function requireAdmin_(token) {
  if (!token || CacheService.getScriptCache().get('admin-session-' + hashToken_(token)) !== 'admin')
    throw new Error('אין הרשאת מנהל או שההתחברות פגה.');
}
function db_() {
  const id = PropertiesService.getScriptProperties().getProperty('TRIP_SPREADSHEET_ID');
  if (!id) throw new Error('יש להריץ setupTripSystem.');
  return SpreadsheetApp.openById(id);
}
function settings_(ss) {
  const rows = ss.getSheetByName('Settings').getDataRange().getValues(), out = {};
  rows.slice(1).forEach(r => { if (r[0]) { try { out[r[0]] = JSON.parse(r[1]); } catch(e) { out[r[0]] = r[1]; } } });
  return out;
}
function objects_(sh) {
  const v = sh.getDataRange().getValues();
  return v.length < 2 ? [] : v.slice(1).filter(r => r.some(x => x !== '')).map(r => {
    const o = {}; v[0].forEach((k,i) => o[k] = r[i] instanceof Date ? r[i].toISOString() : r[i]); return o;
  });
}
function hash_(salt,value) {
  return hex_(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256,salt + ':' + value,Utilities.Charset.UTF_8));
}
function hashToken_(value) {
  return hex_(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256,value,Utilities.Charset.UTF_8));
}
function hex_(bytes) { return bytes.map(b => ('0' + ((b + 256) % 256).toString(16)).slice(-2)).join(''); }
function equal_(a,b) {
  if (a.length !== b.length) return false;
  let diff = 0; for (let i=0;i<a.length;i++) diff |= a.charCodeAt(i) ^ b.charCodeAt(i);
  return diff === 0;
}
function audit_(action,details) { db_().getSheetByName('Audit').appendRow([new Date(),action,String(details).slice(0,1000)]); }
