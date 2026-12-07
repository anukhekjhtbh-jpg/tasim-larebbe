const APP = { title: 'טסים לרבי!', sessionSeconds: 21600, maxAttempts: 5, lockSeconds: 900 };

function doGet(e) {
  if (e && e.parameter && e.parameter.api === 'public') {
    const callback = String(e.parameter.callback || '');
    const payload = JSON.stringify(getPublicData()).replace(/</g, '\\u003c');
    if (callback && /^[A-Za-z_$][0-9A-Za-z_$\\.]*$/.test(callback)) {
      return ContentService.createTextOutput(callback + '(' + payload + ');')
        .setMimeType(ContentService.MimeType.JAVASCRIPT);
    }
    return ContentService.createTextOutput(payload).setMimeType(ContentService.MimeType.JSON);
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
    Audit:['timestamp','adminAction','details']
  };
  Object.keys(schemas).forEach(name => {
    let sh = ss.getSheetByName(name);
    if (!sh) sh = ss.insertSheet(name);
    if (sh.getLastRow() === 0) sh.appendRow(schemas[name]);
  });
  const sh = ss.getSheetByName('Settings');
  if (sh.getLastRow() === 1) [
    ['flightDate','2027-02-05T00:00:00+02:00'],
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

function saveParticipantProgress(participantId,itemKey,completed) {
  const id = String(participantId || '').slice(0,100), key = String(itemKey || '').slice(0,200);
  if (!id || !key || typeof completed !== 'boolean') throw new Error('נתוני התקדמות לא תקינים.');
  const sh = db_().getSheetByName('Progress'), rows = sh.getDataRange().getValues();
  const i = rows.findIndex((r,n) => n > 0 && r[0] === id && r[1] === key);
  const record = [id,key,completed,new Date()];
  if (i < 0) sh.appendRow(record); else sh.getRange(i+1,1,1,4).setValues([record]);
  return {ok:true};
}

function changeAdminPassword(token,newPassword) {
  requireAdmin_(token);
  const password = String(newPassword || '');
  if (!/^\d{4,}$/.test(password)) throw new Error('הסיסמה חייבת להכיל לפחות 4 ספרות.');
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
