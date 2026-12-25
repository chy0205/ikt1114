const CONFIG = {
  SPREADSHEET_ID: '1ZglfWKES6sHWcn2vi9JVHXHVJImPqzcWGb_rYHaj0Uk',
  DRIVE_FOLDER_ID: '1KlTFhCQhSX40oqEps8cP-BVXRNxhglUM',
  MAX_FILES: 5,
  MAX_FILE_BYTES: 5 * 1024 * 1024,
};
const TYPES = {
  personal: { sheet: '個人渡眾', fields: ['country','unit','district','guide','eventDate','count'], photo: true },
  family: { sheet: '家堂渡眾', fields: ['country','unit','district','temple','host','eventDate','count'], photo: true, photoRequired: false },
  public: { sheet: '公堂渡眾', fields: ['country','unit','district','reporterName','temple','eventDate','count'], photo: true, photoRequired: false },
  personalClass: { sheet: '個人成全進階班', fields: ['country','unit','district','classType','mentor','student','eventDate','session'], photo: true },
  publicClass: { sheet: '公堂進階班', fields: ['country','unit','district','reporterName','temple','classType','count','session'], photo: true },
  temple: { sheet: '成全安堂完成', fields: ['country','unit','district','mentor','host','eventDate'], photo: true },
  cleanTemple: { sheet: '莊嚴淨土', fields: ['country','unit','district','reporterName','temple','lunarMonth','lunarDay','eventDate'], photo: true },
};
// 六種成績各自使用專屬欄位；沒有出現在該類表單的欄位不建立於該工作表。
const BASE_HEADERS = ['回報編號','送出時間','回報類別'];
const FIELD_HEADERS = {
  country: '國別', unit: '單位', district: '區域',
  guide: '引師姓名', reporterName: '回報人姓名',
  temple: '佛堂／公堂堂號', host: '壇主姓名',
  mentor: '成全者姓名', student: '班員姓名',
  classType: '進階班類別', eventDate: '辦道／上課／正式安堂日期',
  count: '渡眾／達標人數', session: '上課次數',
  lunarMonth: '農曆年月', lunarDay: '農曆回報日（初一／十五）'
};
const TYPE_LABELS = {
  personal: { eventDate: '辦道日期', count: '渡眾人數' },
  family: { temple: '佛堂堂號', eventDate: '辦道日期', count: '渡眾人數' },
  public: { temple: '公堂堂號', eventDate: '辦道日期', count: '渡眾人數' },
  personalClass: { eventDate: '上課日期' },
  publicClass: { temple: '公堂堂號', count: '累計已達標班員人數', session: '已完成堂次' },
  temple: { eventDate: '正式安堂日期' },
  cleanTemple: { temple: '佛堂堂號', eventDate: '實際整理日期' }
};
function headersFor_(type) {
  const spec = TYPES[type], names = TYPE_LABELS[type] || {};
  if (!spec) throw new Error('未知回報類別');
  return BASE_HEADERS.concat(spec.fields.map(key => names[key] || FIELD_HEADERS[key]), spec.photo ? ['照片連結'] : []);
}
function rowFor_(type,p,id,urls,submittedAt) {
  const spec=TYPES[type];
  const row=[id,submittedAt||new Date(),spec.sheet];
  spec.fields.forEach(key => {
    if (key==='count' || key==='session') row.push(Number(p[key]));
    else row.push(safeText_(p[key]));
  });
  if (spec.photo) row.push(urls.join('\n'));
  return row;
}
function ensureSchema_(sh,type) {
  const expected = headersFor_(type);
  if (sh.getLastRow()===0) {
    sh.getRange(1,1,1,expected.length).setValues([expected]);
    return;
  }
  const existing = sh.getRange(1,1,1,Math.max(sh.getLastColumn(),expected.length)).getDisplayValues()[0];
  // 家堂／公堂渡眾原本沒有照片欄。若其餘欄名完全一致，只在末尾安全補上照片連結。
  if (['family','public'].includes(type) &&
      expected.length >= 1 && expected[expected.length-1] === '照片連結' &&
      expected.slice(0,-1).every((label,i)=>label===existing[i]) &&
      existing.slice(expected.length-1).every(v=>v==='')) {
    sh.getRange(1,expected.length).setValue('照片連結');
    return;
  }
  const matches = expected.every((label,i)=>label===existing[i]) &&
    existing.slice(expected.length).every(v=>v==='');
  if (!matches) throw new Error('「'+sh.getName()+'」仍是舊版欄位格式；為保護原有成績，請先備份並執行 migrateReportSheets()，不可直接混用新舊版。');
}
// 先備份後轉換舊資料。此函式需由管理員於 Apps Script 手動執行，切勿在回報時自動搬移。
// 以舊版共同欄位標題與回報類別識別各欄；不刪除原始內容，會建立隱藏的備份分頁。

/**
 * 管理員於正式 Apps Script 執行一次：先備份公堂進階班來源表，再將舊人數欄
 * 改名為累計人數，並在原照片欄之前插入「已完成堂次」。
 * 舊資料堂次留空，不自動判定已達標，也不更動原照片與回報編號。
 */
function adminMigratePublicClassSessionsPrompt(){
  requireAdmin_();
  const ui=SpreadsheetApp.getUi();
  const choice=ui.alert('公堂進階班欄位升級（先備份）',
    '將替舊公堂進階班分頁備份，再新增「已完成堂次」欄。既有回報的堂次一律保留空白，不會自動認定達標。請在維護時段、停止回報並先自行備份整份試算表。確定繼續？',
    ui.ButtonSet.YES_NO);
  if(choice!==ui.Button.YES)return {ok:false,cancelled:true};
  const result=migratePublicClassSessions();
  ui.alert('欄位升級完成','已升級：'+(result.migrated.join('、')||'目前已是新版')+
    '\n舊回報的堂次仍需人工核對，領獎累計請先備份並重建。',ui.ButtonSet.OK);
  return result;
}
function migratePublicClassSessions(){
  requireAdmin_();
  const lock=LockService.getScriptLock();lock.waitLock(30000);
  try{
    const ss=sheet_(),expected=headersFor_('publicClass');
    const legacy=expected.filter(x=>x!=='已完成堂次').map(x=>x==='累計已達標班員人數'?'堂數達標之班員人數':x);
    const todo=[];
    reportSheets_('publicClass').forEach(sh=>{
      const observed=sh.getRange(1,1,1,Math.max(sh.getLastColumn(),expected.length)).getDisplayValues()[0];
      if(expected.every((x,i)=>observed[i]===x)&&observed.slice(expected.length).every(x=>!x))return;
      if(!legacy.every((x,i)=>observed[i]===x)||observed.slice(legacy.length).some(Boolean))
        throw new Error('公堂進階班分頁格式不符，停止遷移：'+sh.getName());
      todo.push(sh);
    });
    todo.forEach(sh=>{
      const backup=('備份_'+sh.getName()+'_堂次_'+Utilities.formatDate(new Date(),'Asia/Taipei','MMdd_HHmmss')).slice(0,99);
      sh.copyTo(ss).setName(backup).hideSheet();
      sh.getRange(1,legacy.indexOf('堂數達標之班員人數')+1).setValue('累計已達標班員人數');
      sh.insertColumnBefore(legacy.length);
      sh.getRange(1,legacy.length).setValue('已完成堂次');
    });
    return {ok:true,migrated:todo.map(sh=>sh.getName()),message:'舊回報的堂次仍為空，需人工核對'};
  }finally{lock.releaseLock();}
}

function migrateReportSheets() {
  const ss=sheet_();
  const legacy = {
    '回報編號':'id','送出時間':'submitted','回報類別':'type',
    '國別':'country','單位':'unit','區別':'district','區域':'district',
    '引師姓名':'guide','佛堂或公堂堂號':'temple','佛堂／公堂堂號':'temple',
    '公堂堂號':'temple','佛堂堂號':'temple','壇主姓名':'host',
    '回報人姓名':'reporterName','成全者姓名':'mentor','班員姓名':'student',
    '進階班類別':'classType','辦道／上課／安堂日期':'eventDate',
    '辦道／上課／正式安堂日期':'eventDate','辦道日期':'eventDate',
    '上課日期':'eventDate','正式安堂日期':'eventDate',
    '渡眾／達標人數':'count','渡眾人數':'count',
    '堂數達標之班員人數':'count','上課次數':'session','照片連結':'files'
  };
  Object.keys(TYPES).forEach(type => {
    const sh=ss.getSheetByName(TYPES[type].sheet);
    if (!sh || sh.getLastRow()===0) return;
    const expected=headersFor_(type), width=sh.getLastColumn();
    const rows=sh.getDataRange().getValues();
    const heads=rows[0].map(h=>String(h).trim());
    if (heads.length===expected.length && heads.every((v,i)=>v===expected[i])) return;
    const mapped=heads.map(h=>legacy[h]||null);
    const keys=['id','submitted','type'].concat(TYPES[type].fields,TYPES[type].photo?['files']:[]);
    if (!keys.every(k=>mapped.includes(k) || (k==='files'&&['family','public'].includes(type)))) {
      throw new Error('無法辨認「'+sh.getName()+'」舊版欄位，停止轉換；請手動核對。');
    }
    const converted=rows.slice(1).filter(row=>row.some(x=>x!==''&&x!==null))
      .map(row=>keys.map(key=>mapped.includes(key)?row[mapped.indexOf(key)]:(key==='files'?'':null)));
    // 先建立完整備份，原始分頁內容保留在備份中。
    const backupName=('備份_'+sh.getName()+'_'+Utilities.formatDate(new Date(),'Asia/Taipei','MMdd_HHmmss')).slice(0,99);
    const backup=sh.copyTo(ss).setName(backupName);
    backup.hideSheet();
    sh.getRange(1,1,Math.max(sh.getLastRow(),converted.length+1),Math.max(width,expected.length)).clearContent();
    sh.getRange(1,1,1,expected.length).setValues([expected]);
    if(converted.length)sh.getRange(2,1,converted.length,expected.length).setValues(converted);
  });
}
// 只輸出不含權限資訊的部署識別，用於核對「網站實際連到哪一版」。
const API_BUILD='personal-class-four-day-cap-20261225-v28';
function doGet(e) {
  const action = (e && e.parameter && e.parameter.action) || '';
  if (action === 'options') return json_(getOptions_());
  if (action === 'health') return json_({ok:true,build:API_BUILD,
    actions:['submit','lookup','changeRequest','regionalLookup','regionalReport','regionalChangeRequest','regionalRequests']});
  return json_({ok:true,message:'白陽慈航2027 API 已啟用',build:API_BUILD});
}
function doPost(e) {
  try {
    if (!e || !e.postData || !e.postData.contents) throw new Error('沒有收到資料');
    const payload = JSON.parse(e.postData.contents);
    const action=payload.action || 'submit';
    let result;
    if(action==='submit') result=submit_(payload);
    else if(action==='submitPersonalClassBatch'||action==='submitPersonalClassSix') result=submitPersonalClassBatch_(payload);
    else if(action==='lookup') result=lookupReport_(payload);
    else if(action==='changeRequest') result=requestChange_(payload);
    else if(action==='regionalLookup') result=regionalLookup_(payload);
    else if(action==='regionalReport') result=regionalReport_(payload);
    else if(action==='regionalChangeRequest') result=regionalChangeRequest_(payload);
    else if(action==='regionalRequests') result=regionalRequests_(payload);
    else throw new Error('不支援的操作：'+String(action).slice(0,40)+'；請確認部署版本與網站 API_URL 一致');
    return json_(result);
  } catch (err) {
    return json_({ok:false,error:String(err.message||err)});
  }
}

function json_(value) { return ContentService.createTextOutput(JSON.stringify(value)).setMimeType(ContentService.MimeType.JSON); }
function sheet_() { return SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID); }

/**
 * 七類回報開關：只有 A/B 欄，A=固定回報類別名稱，B=「開放」或「暫停」。
 * 舊系統尚未建立此表時維持全部開放；正式啟用時由管理員初始化。
 * 不公開任何管理員修改操作；公開 API 只讀狀態，送出時後端重新檢查。
 */
const REPORT_GATE_TAB_='回報項目設定';
const REPORT_GATE_HEADERS_=['回報項目','回報狀態','暫停原因'];
const REPORT_GATE_DEFAULT_REASON_='此項目目前暫停回報，詳情請洽管理員';
function reportGateDetails_(){
  const result={};
  Object.keys(TYPES).forEach(type=>result[type]={enabled:true,reason:''});
  const sh=sheet_().getSheetByName(REPORT_GATE_TAB_);
  if(!sh)return result; // 新版尚未初始化時不影響原有回報
  const head=sh.getRange(1,1,1,3).getDisplayValues()[0];
  // 舊版兩欄設定表可繼續讀取，管理員執行初始化選單會自動補第三欄。
  if(head[0]!==REPORT_GATE_HEADERS_[0]||head[1]!==REPORT_GATE_HEADERS_[1]||
     (head[2]&&head[2]!==REPORT_GATE_HEADERS_[2]))
    throw new Error('「回報項目設定」表頭不符，請由管理員檢查');
  if(sh.getLastColumn()>3&&sh.getRange(1,4,1,sh.getLastColumn()-3)
      .getDisplayValues()[0].some(Boolean))
    throw new Error('「回報項目設定」有未知欄位，請核對');
  const byLabel={};
  Object.keys(TYPES).forEach(type=>byLabel[TYPES[type].sheet]=type);
  const seen={};
  const rows=sh.getLastRow()>1?sh.getRange(2,1,sh.getLastRow()-1,3).getDisplayValues():[];
  rows.forEach((row,i)=>{
    const name=String(row[0]||'').trim(),state=String(row[1]||'').trim(),
      reason=String(row[2]||'').trim();
    if(!name&&!state&&!reason)return;
    const type=byLabel[name];
    if(!type||seen[type]||!['開放','暫停'].includes(state))
      throw new Error('「回報項目設定」第'+(i+2)+'列有無效類別或回報狀態');
    if(reason.length>300)throw new Error('「回報項目設定」第'+(i+2)+'列暫停原因不可超過300字');
    seen[type]=true;
    result[type]={enabled:state==='開放',reason:state==='暫停'?
      (reason||REPORT_GATE_DEFAULT_REASON_):''};
  });
  if(Object.keys(seen).length!==Object.keys(TYPES).length)
    throw new Error('「回報項目設定」必須完整列出七個回報項目');
  return result;
}
function reportGateStatus_(){
  const details=reportGateDetails_(),result={};
  Object.keys(details).forEach(type=>result[type]=details[type].enabled);
  return result;
}
function initReportGateSettings_(){
  requireAdmin_();
  const ss=sheet_();let sh=ss.getSheetByName(REPORT_GATE_TAB_);
  if(sh){
    reportGateDetails_(); // 先驗證，避免覆蓋不符合的舊表
    const wasLegacy=String(sh.getRange('C1').getDisplayValue()||'').trim()==='';
    if(wasLegacy){
      // 只補 C 欄，不搬動、重建、覆寫 A/B 或其他原資料。
      sh.getRange('C1').setValue(REPORT_GATE_HEADERS_[2]);
      sh.getRange('C2:C8').setWrap(true);
      sh.autoResizeColumn(3);
    }
    return {ok:true,created:false,upgraded:wasLegacy,url:ss.getUrl()};
  }
  sh=ss.insertSheet(REPORT_GATE_TAB_);
  const rows=Object.keys(TYPES).map(t=>[TYPES[t].sheet,'開放','']);
  sh.getRange(1,1,1,3).setValues([REPORT_GATE_HEADERS_]);
  sh.getRange(2,1,rows.length,3).setValues(rows);
  const rule=SpreadsheetApp.newDataValidation()
    .requireValueInList(['開放','暫停'],true).setAllowInvalid(false).build();
  sh.getRange(2,2,rows.length,1).setDataValidation(rule);
  sh.setFrozenRows(1);
  sh.getRange('A1:C1').setFontWeight('bold').setBackground('#e6f1e8');
  sh.getRange('C2:C8').setWrap(true);
  sh.autoResizeColumns(1,3);
  return {ok:true,created:true,upgraded:false,url:ss.getUrl()};
}
function adminInitializeReportGatePrompt(){
  requireAdmin_();
  const result=initReportGateSettings_();
  const message=result.created?'已建立七項回報設定，預設全部開放。':
    result.upgraded?'已保留既有開關狀態並新增 C 欄「暫停原因」。':
      '既有回報項目設定已檢查完成，原本開關與原因均保留。';
  SpreadsheetApp.getUi().alert('回報項目設定',
    message+'\nB 欄選「開放／暫停」，C 欄可自行填寫暫停原因（最多300字）。',
    SpreadsheetApp.getUi().ButtonSet.OK);
  return result;
}

function getOptions_() {
  const ss = sheet_();
  const sh = ss.getSheetByName('選項設定');
  if (!sh) throw new Error('找不到「選項設定」工作表');
  const rows = sh.getDataRange().getDisplayValues().slice(1);
  // Country is entered by the reporter; blank column A must not hide units.
  const options = rows.filter(r => String(r[1]||'').trim() && String(r[2]||'').trim())
    .map(r => ({country:String(r[0]||'').trim(),unit:String(r[1]).trim(),district:String(r[2]).trim()}));
  return {ok:true,options,reportEnabled:reportGateStatus_(),reportGateDetails:reportGateDetails_()};
}
function validateCleanPeriod_(p){
  const month=String(p.lunarMonth||'').trim(),day=String(p.lunarDay||'').trim();
  // Lunar months may be leap months. The reporter must confirm the actual lunar day.
  if(!/^20\d{2}-(?:閏)?(?:0[1-9]|1[0-2])$/.test(month))
    throw new Error('農曆年月請填「2027-01」或「2027-閏06」格式');
  // Legacy 初一／十五 records remain valid; new reports use a neutral marker.
  if(!['初一','十五','不限日期'].includes(day))throw new Error('整潔回報日期註記無效');
}
function validate_(p,knownOptions) {
  const spec = TYPES[p.type];
  if (!spec) throw new Error('無效的回報類別');
  for (const key of spec.fields) if (p[key] === undefined || p[key] === null || String(p[key]).trim() === '') throw new Error('缺少必填欄位：' + key);
  if (p.classType && !['禮行','義理','仁德'].includes(p.classType)) throw new Error('進階班類別錯誤');
  if(p.type==='cleanTemple')validateCleanPeriod_(p);
  if (spec.fields.includes('session') && (!Number.isInteger(Number(p.session)) || +p.session < 1 || +p.session > 24)) throw new Error('已完成堂次必須為1至24');
  if (spec.fields.includes('count') && (!Number.isInteger(Number(p.count)) || Number(p.count) < 0)) throw new Error('人數必須是非負整數');
  if (p.eventDate && (!/^\d{4}-\d{2}-\d{2}$/.test(p.eventDate) || isNaN(Date.parse(p.eventDate)))) throw new Error('日期格式錯誤');
  const files = p.files || [];
  if (!Array.isArray(files) || files.length > CONFIG.MAX_FILES) throw new Error('最多可上傳5張照片');
  if (spec.photo && spec.photoRequired !== false && !files.length) throw new Error('此回報類別必須上傳照片');
  files.forEach(f => {
    if (!/^image\/(jpeg|png|webp|heic|heif)$/.test(f.mimeType)) throw new Error('僅接受照片檔案');
    if (!f.data || f.data.length > Math.ceil(CONFIG.MAX_FILE_BYTES * 4 / 3) + 100) throw new Error('照片過大或內容無效');
  });
  const opts = knownOptions || getOptions_().options;
  // Country is free text: only the authorized unit/district pair comes from options.
  if (!opts.some(o => o.unit === p.unit && (!spec.fields.includes('district') || o.district === p.district)))
    throw new Error('單位或區域不在選項設定內');
  return spec;
}
function safeText_(x) {
  const s = String(x === undefined || x === null ? '' : x).trim();
  return /^[=+\-@\t\r]/.test(s) ? "'" + s : s;
}
/**
 * 2026/11/12 hotfix: 儲存報表照片。
 * 先完成所有照片建立，再將網址寫入回報列；上傳中途失敗時，
 * 僅回收「這次」剛建立的照片，絕不碰觸既有回報檔案。
 */
/**
 * 管理員在 Apps Script 編輯器手動執行此函式，讓 Google 顯示
 * 試算表／Drive OAuth 授權畫面；這個檢查不會建立檔案或修改成績。
 * 網頁使用者不需要，也不應取得整個 Drive 的編輯權限。
 */
/**
 * 在 Apps Script 編輯器由管理員手動執行，讓 Google 授權所有結算相關權限。
 * 不產生成績、不移動游標、不寫入領獎名單或領獎紀錄。
 */
function authorizeAwardSettlement(){
  ScriptApp.requireAllScopes(ScriptApp.AuthMode.FULL);
  const admin=requireAdmin_();
  const ss=SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID);
  const lock=LockService.getScriptLock();
  if(!ss||!lock)throw new Error('尚無法存取結算服務');
  Logger.log('領獎結算授權檢查完成：'+ss.getName()+' / '+admin);
  return {ok:true,message:'授權檢查完成；請從試算表管理員選單執行直接領獎結算'};
}
function authorizeServices(){
  const spreadsheet=SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID);
  const folder=DriveApp.getFolderById(CONFIG.DRIVE_FOLDER_ID);
  const result={
    spreadsheet:spreadsheet.getName(),
    folder:folder.getName(),
    message:'已取得試算表與 Google Drive 資料夾的存取權。'
  };
  Logger.log(JSON.stringify(result));
  return result;
}
function photosFolder_(){
  try{return DriveApp.getFolderById(CONFIG.DRIVE_FOLDER_ID);}
  catch(err){
    const message=String(err&&err.message||err);
    if(/permission|authorization|權限|授權|scope/i.test(message))
      throw new Error('照片上傳尚未取得 Google Drive 權限；請管理員在 Apps Script 編輯器執行 authorizeServices() 並完成授權，再重新部署。');
    throw err;
  }
}
function storePhotos_(files,reportId,created,existingFolder){
  const list=files||[];
  if(!list.length)return [];
  if(!Array.isArray(list)||list.length>CONFIG.MAX_FILES)throw new Error('照片張數不符合限制');
  const extension={
    'image/jpeg':'jpg','image/png':'png','image/webp':'webp',
    'image/heic':'heic','image/heif':'heif'
  };
  const folder=existingFolder||photosFolder_();
  const urls=[];
  try{
    list.forEach(function(file,index){
      const ext=extension[file.mimeType];
      if(!ext||!file.data||typeof file.data!=='string')throw new Error('照片格式或內容不正確');
      const bytes=Utilities.base64Decode(file.data);
      if(!bytes.length||bytes.length>CONFIG.MAX_FILE_BYTES)throw new Error('單張照片不可超過5MB');
      const name=reportId+'_'+(index+1)+'.'+ext;
      const blob=Utilities.newBlob(bytes,file.mimeType,name);
      const saved=folder.createFile(blob);
      created.push(saved);
      urls.push(saved.getUrl());
    });
    return urls;
  }catch(err){
    // 只回收本次未完成的照片，避免留下孤兒檔案。
    created.forEach(function(file){try{file.setTrashed(true);}catch(ignore){}});
    created.length=0;
    throw err;
  }
}
function submit_(p) {
  if(p&&p.type==='personalClass')
    throw new Error('個人成全進階班請使用新版依班別填寫日期與照片的合併回報表單');
  validate_(p);
  requireSecuritySetup_();
  const lock=LockService.getScriptLock();lock.waitLock(30000);
  const created=[];
  try {
    // Must check inside the write lock to prevent accepting a stale already-open form.
    const gate=reportGateDetails_()[p.type];
    if(!gate||!gate.enabled)
      throw new Error('「'+TYPES[p.type].sheet+'」目前暫停回報。原因：'+(gate&&gate.reason||REPORT_GATE_DEFAULT_REASON_));
    const submittedAt=new Date(),spec=TYPES[p.type],
      sh=reportSheet_(p.type,reportYear_(submittedAt)),id=Utilities.getUuid();
    const files=storePhotos_(p.files||[],id,created);
    const pass=issueSecret_();
    // 工作表仍保持現有每類專屬欄位；憑證及狀態分開存放在「回報索引」。
    sh.appendRow(rowFor_(p.type,p,id,files,submittedAt));
    try {
      indexSheet_().appendRow([id,p.type,pass.salt,pass.hash,'已回報',1,new Date(),new Date()]);
    }catch(err){
      // 主表已寫入時不刪除原始資料，必須由管理員執行修復索引。
      throw new Error('成績可能已儲存，但無法建立查詢索引。請勿重複送出，聯絡管理員並提供回報時間。');
    }
    return {ok:true,id,lookupPassword:pass.password,reviewStatus:'已回報'};
  } finally {lock.releaseLock();}
}


/**
 * 個人進階班六堂合併送出：一次上傳六個日期和六張出席照片。
 * 為保持原始回報、進階班統計及領獎索引的既有欄位格式，
 * 每堂仍建立一筆獨立回報／UUID／查詢密碼，並於單次 HTTP 回應列出六筆憑證。
 * 寫入前先驗證全部六堂及照片；任何照片上傳中斷，只清理這次新檔案。
 */
/**
 * 只在管理用原始分頁提示同日第五堂以上的回報。
 * 同日超過4堂的全部日期儲存格塗橘色，A欄加註；不動原本堂次、照片或審核狀態。
 */
function markPersonalClassDateReview_(sh,firstRow,dates,counts){
  const dateColumn=4+TYPES.personalClass.fields.indexOf('eventDate');
  dates.forEach((date,i)=>{
    const day=String(date||'').trim();
    if(!day||Number(counts[day]||0)<=4)return;
    const row=firstRow+i,cell=sh.getRange(row,dateColumn);
    cell.setBackground('#f9cb9c').setFontColor('#783f04');
    const first=sh.getRange(row,1);
    const marker='【同日堂次待人工核對】';
    const oldNote=String(first.getNote()||'');
    if(!oldNote.includes(marker))
      first.setNote((oldNote?oldNote+'\n':'')+marker+'\n'+day+' 合計 '+counts[day]+' 堂，超過每日4堂參考值；請核對出席照片與日期。');
  });
}

/** Orange review mark for dates already attributed to an earlier mentor. */
function markPersonalClassPreclaimedDays_(sh,firstRow,prepared,claimedDates){
  const dateColumn=4+TYPES.personalClass.fields.indexOf('eventDate');
  prepared.forEach((entry,i)=>{
    const owner=claimedDates[entry.date];
    if(!owner)return;
    const row=firstRow+i;
    sh.getRange(row,dateColumn).setBackground('#f9cb9c').setFontColor('#783f04');
    const cell=sh.getRange(row,1),old=String(cell.getNote()||'');
    const message='【成全者先回報認列】\n'+entry.date+' 已由較早回報的成全者「'+owner+
      '」優先認列；本筆保留供管理員核對，不再增加這位成全者的有效堂數。';
    if(!old.includes('【成全者先回報認列】'))cell.setNote((old?old+'\n':'')+message);
  });
}
/**
 * 管理員可重複執行：回填所有年度「個人成全進階班」已被其他
 * 成全者先認列之同班員、同班別、同日的重複回報。
 * 只標示日期儲存格橘色和 A 欄註解，保留取消／待審核的整列色彩。
 * 原始資料、獎勵紀錄及 UUID 絕不修改。
 */
function syncPersonalClassPriorityMarks(){
  requireAdmin_();
  const lock=LockService.getScriptLock();lock.waitLock(30000);
  try{
    const idx=indexSheet_(),status={},pending={};
    if(idx.getLastRow()>1)idx.getRange(2,1,idx.getLastRow()-1,5).getValues()
      .forEach(r=>{if(r[0])status[String(r[0])]=String(r[4]||'已回報');});
    const changes=changeSheet_();
    if(changes.getLastRow()>1)changes.getRange(2,1,changes.getLastRow()-1,9).getValues()
      .forEach(r=>{if(r[1]&&String(r[8])==='待審核')pending[String(r[1])]=true;});
    const all=[],seen={};
    for(const sh of reportSheets_('personalClass')){
      if(sh.getLastRow()<2)continue;
      ensureSchema_(sh,'personalClass');
      const rows=sh.getRange(2,1,sh.getLastRow()-1,headersFor_('personalClass').length).getValues();
      const notes=sh.getRange(2,1,rows.length,1).getNotes();
      rows.forEach((row,i)=>{
        const id=String(row[0]||'').trim();if(!id)return;
        if(seen[id])throw new Error('同一回報編號出現兩次：'+id);
        seen[id]=true;
        const obj={};TYPES.personalClass.fields.forEach((key,j)=>obj[key]=row[j+3]);
        all.push({id,obj,submittedAt:row[1],sheet:sh,row:i+2,oldNote:String(notes[i][0]||''),
          canceled:status[id]==='已取消'});
      });
    }
    const ordered=all.filter(x=>!x.canceled).map(x=>({
      ...x,day:personalClassDateKey_(x.obj.eventDate),
      time:x.submittedAt instanceof Date?x.submittedAt.getTime():new Date(x.submittedAt).getTime()
    }));
    ordered.forEach(x=>{if(!Number.isFinite(x.time))throw new Error('進階班送出時間無效：'+x.id);});
    ordered.sort((a,b)=>a.time-b.time||String(a.id).localeCompare(String(b.id)));
    const owner={},duplicates={};
    ordered.forEach(x=>{
      const key=JSON.stringify([String(x.obj.unit).trim(),String(x.obj.district).trim(),
        String(x.obj.student).trim(),String(x.obj.classType).trim(),x.day]);
      if(!owner[key])owner[key]=String(x.obj.mentor).trim();
      if(owner[key]!==String(x.obj.mentor).trim())
        duplicates[x.id]={owner:owner[key],day:x.day};
    });
    const dateCol=4+TYPES.personalClass.fields.indexOf('eventDate');
    const col=columnLetter_(dateCol),sheets=new Map();
    const noteMark='【成全者先回報認列】';
    let marked=0,restored=0;
    for(const x of all){
      const warning=duplicates[x.id],old=x.oldNote;
      if(!warning&&!old.includes(noteMark))continue; // no per-row API for ordinary records
      const cleaned=old.split('\n').filter(line=>
        !line.includes(noteMark)&&!line.includes('已由較早回報的成全者「')).join('\n').trim();
      const job=sheets.get(x.sheet)||{orange:[],normal:[],cancel:[],pending:[]};
      if(warning&&!x.canceled){
        const note=noteMark+' '+warning.day+' 已由較早回報成全者「'+warning.owner+
          '」認列，本筆不重複計入；請管理員核對。';
        const next=cleaned?cleaned+'\n'+note:note;
        if(old!==next)x.sheet.getRange(x.row,1).setNote(next);
        job.orange.push(col+x.row);
        marked++;
      }else{
        if(old!==cleaned)x.sheet.getRange(x.row,1).setNote(cleaned||null);
        const state=x.canceled?'cancel':pending[x.id]?'pending':'normal';
        job[state].push(col+x.row);
        restored++;
      }
      sheets.set(x.sheet,job);
    }
    for(const [sh,job] of sheets){
      for(const [type,bg,fg] of [
        ['orange','#f9cb9c','#783f04'],
        ['cancel','#f4d9dd','#8d333e'],
        ['pending','#fff1b8','#6d5200'],
        ['normal','#ffffff','#203c31']]){
        const cells=job[type];
        for(let i=0;i<cells.length;i+=300)
          sh.getRangeList(cells.slice(i,i+300)).setBackground(bg).setFontColor(fg);
      }
    }
    return {ok:true,checked:all.length,marked,restored};
  }finally{lock.releaseLock();}
}
/**
 * 管理員專用：跨年度產生「同一位班員、同班別、同日期」至少兩筆回報的核對清冊。
 * 這是唯讀來源的衍生報表，不以同日兩堂直接判定灌水。
 * 可見照片連結、原始列、提交先後、取消／待審核等，供核實是否同堂重填。
 */
const PERSONAL_CLASS_SAME_DAY_SHEET_='個人進階班同日回報核對';
const PERSONAL_CLASS_SAME_DAY_HEADERS_=[
  '同日核對組別','國家／地區','單位','區域','班員','班別','上課日期','當日回報筆數',
  '提交順位','成全者','堂次','提交時間','回報狀態','核對提示',
  '原始工作表','原始列號','回報編號','照片連結'
];
// A reviewed GROUP is hidden only while its exact list of report IDs remains unchanged.
// If a new report is added to the same date, the group automatically reappears.
const PERSONAL_CLASS_REVIEW_ARCHIVE_SHEET_='個人班核對已處理';
const PERSONAL_CLASS_REVIEW_ARCHIVE_HEADERS_=['核對鍵值','回報編號集合','處理時間','管理員','處理備註','顯示狀態'];
function personalClassReviewArchive_(){
  const ss=sheet_();let sh=ss.getSheetByName(PERSONAL_CLASS_REVIEW_ARCHIVE_SHEET_);
  if(!sh)sh=ss.insertSheet(PERSONAL_CLASS_REVIEW_ARCHIVE_SHEET_);
  if(sh.getMaxColumns()<PERSONAL_CLASS_REVIEW_ARCHIVE_HEADERS_.length)
    sh.insertColumnsAfter(sh.getMaxColumns(),PERSONAL_CLASS_REVIEW_ARCHIVE_HEADERS_.length-sh.getMaxColumns());
  const actual=sh.getRange(1,1,1,PERSONAL_CLASS_REVIEW_ARCHIVE_HEADERS_.length).getDisplayValues()[0];
  if(actual.every(x=>!x))sh.getRange(1,1,1,PERSONAL_CLASS_REVIEW_ARCHIVE_HEADERS_.length)
    .setValues([PERSONAL_CLASS_REVIEW_ARCHIVE_HEADERS_]);
  else if(actual.some((v,i)=>v!==PERSONAL_CLASS_REVIEW_ARCHIVE_HEADERS_[i]))
    throw new Error('個人班核對已處理的表頭不一致，已停止操作');
  return sh;
}
function personalClassReviewKey_(obj,day){
  return JSON.stringify([String(obj.unit||'').trim(),String(obj.district||'').trim(),
    String(obj.student||'').trim(),String(obj.classType||'').trim(),day]);
}
function personalClassReviewArchiveMap_(sh){
  const map={};
  if(sh.getLastRow()>1)sh.getRange(2,1,sh.getLastRow()-1,6).getValues().forEach((r,i)=>{
    if(r[0])map[String(r[0])]={row:i+2,signature:String(r[1]||''),state:String(r[5]||'')};
  });
  return map;
}
function personalClassReviewFingerprint_(group){
  return group.map(x=>String(x.id)).sort().join('|');
}
function adminHideSelectedPersonalClassReviewGroup(){
  const admin=requireAdmin_(),ui=SpreadsheetApp.getUi();
  // UI 選取狀態必須從使用者目前操作的試算表取得，不能由 openById() 取得。
  const activeSS=SpreadsheetApp.getActiveSpreadsheet();
  if(!activeSS||activeSS.getId()!==CONFIG.SPREADSHEET_ID)
    throw new Error('請從指定回報試算表的「管理員工具」選單執行此功能');
  const activeRange=activeSS.getActiveRange();
  const sh=activeRange?activeRange.getSheet():null;
  if(!sh||sh.getName()!==PERSONAL_CLASS_SAME_DAY_SHEET_)
    throw new Error('請先切換到「個人進階班同日回報核對」，選取要標記已處理的任一資料列');
  const targetRow=activeRange.getRow();
  if(targetRow<2)throw new Error('請選取資料列，不能選表頭');
  if(targetRow>sh.getLastRow()||!String(sh.getRange(targetRow,17).getValue()||'').trim())
    throw new Error('請選取有回報資料的資料列，不要選取空白列');
  const selected=sh.getRange(targetRow,1,1,18).getValues()[0];
  const [,,unit,district,student,level,rawDate]=selected;
  const day=personalClassDateKey_(rawDate);
  const key=JSON.stringify([String(unit).trim(),String(district).trim(),
    String(student).trim(),String(level).trim(),day]);
  // Use the current display only for selecting a group; the stored signature is
  // based on all actual UUIDs, including canceled records.
  const rows=sh.getLastRow()>1?sh.getRange(2,1,sh.getLastRow()-1,18).getValues():[];
  const ids=rows.filter(row=>personalClassReviewKey_({
    unit:row[2],district:row[3],student:row[4],classType:row[5]
  },personalClassDateKey_(row[6]))===key).map(row=>String(row[16]||''));
  if(!ids.length||ids.some(id=>!id))throw new Error('找不到這一組的回報編號，請先重新產生清冊');
  const warning='即將將「'+unit+'／'+district+'／'+student+'／'+level+'／'+day+
    '」這組共 '+ids.length+' 筆標記「核對完成、不在清冊顯示」。'+
    '\n這不會取消任何回報、不改成績或領獎；未來若有新回報，同組會自動重新顯示。';
  if(ui.alert('確認隱藏整組已核對紀錄',warning,ui.ButtonSet.YES_NO)!==ui.Button.YES)return;
  const reason=ui.prompt('核對結果說明','請輸入核對結論（例如：已確認兩堂不同課；或重複紀錄已提出取消申請）：',ui.ButtonSet.OK_CANCEL);
  if(reason.getSelectedButton()!==ui.Button.OK)return;
  const note=reason.getResponseText().trim();
  if(!note||note.length>300)throw new Error('請填寫1至300字的核對結論');
  const archive=personalClassReviewArchive_(),map=personalClassReviewArchiveMap_(archive);
  const signature=ids.sort().join('|'),row=[key,signature,new Date(),admin,note,'已處理不顯示'];
  if(map[key])archive.getRange(map[key].row,1,1,6).setValues([row]);
  else archive.appendRow(row);
  const result=buildPersonalClassSameDayReview_();
  ui.alert('已標記核對完成','已從待核對清冊隱藏這一組，共'+ids.length+'筆。\n'+
    '仍可在「個人班核對已處理」查閱處理紀錄。剩餘待核對：'+result.records+'筆。',ui.ButtonSet.OK);
}
function adminRestorePersonalClassReviewGroup(){
  requireAdmin_();
  const archive=personalClassReviewArchive_(),map=personalClassReviewArchiveMap_(archive);
  const entries=Object.entries(map).filter(([k,v])=>v.state==='已處理不顯示');
  const ui=SpreadsheetApp.getUi();
  if(!entries.length){ui.alert('沒有已隱藏的核對組別');return;}
  const display=entries.slice(0,20).map(([key],i)=>{
    const [unit,district,student,level,day]=JSON.parse(key);
    return (i+1)+'. '+unit+'／'+district+'／'+student+'／'+level+'／'+day;
  });
  const selected=ui.prompt('恢復顯示已處理組別',display.join('\n')+
    '\n請輸入要恢復的序號（顯示前20組）：',ui.ButtonSet.OK_CANCEL);
  if(selected.getSelectedButton()!==ui.Button.OK)return;
  const number=Number(selected.getResponseText().trim());
  if(!Number.isInteger(number)||number<1||number>display.length)
    throw new Error('序號不正確，沒有更動');
  const [key,entry]=entries[number-1];
  archive.getRange(entry.row,6).setValue('恢復顯示');
  buildPersonalClassSameDayReview_();
  ui.alert('已恢復顯示','該組若仍符合同日2筆以上，便會重新出現在清冊中。',ui.ButtonSet.OK);
}
function buildPersonalClassSameDayReview_(){
  requireAdmin_();
  const lock=LockService.getScriptLock();lock.waitLock(30000);
  try{
    const idx=indexSheet_(),status={},pending={};
    if(idx.getLastRow()>1)idx.getRange(2,1,idx.getLastRow()-1,5).getValues()
      .forEach(r=>{if(r[0])status[String(r[0])]=String(r[4]||'已回報');});
    const changes=changeSheet_();
    if(changes.getLastRow()>1)changes.getRange(2,1,changes.getLastRow()-1,9).getValues()
      .forEach(r=>{if(r[1]&&String(r[8])==='待審核')pending[String(r[1])]=true;});
    const groups={},seen={};
    for(const sh of reportSheets_('personalClass')){
      if(sh.getLastRow()<2)continue;
      ensureSchema_(sh,'personalClass');
      const records=sh.getRange(2,1,sh.getLastRow()-1,headersFor_('personalClass').length).getValues();
      records.forEach((record,i)=>{
        const id=String(record[0]||'').trim();if(!id)return;
        if(seen[id])throw new Error('回報編號重複，停止產生核對清冊：'+id);
        seen[id]=true;
        const obj={};TYPES.personalClass.fields.forEach((k,j)=>obj[k]=record[j+3]);
        const day=personalClassDateKey_(obj.eventDate),submitted=record[1];
        const time=submitted instanceof Date?submitted.getTime():new Date(submitted).getTime();
        if(!Number.isFinite(time))throw new Error('回報時間無效：'+id);
        const key=JSON.stringify([String(obj.unit||'').trim(),String(obj.district||'').trim(),
          String(obj.student||'').trim(),String(obj.classType||'').trim(),day]);
        if(!groups[key])groups[key]=[];
        groups[key].push({
          id,day,obj,time,submitted,sheet:sh.getName(),sourceRow:i+2,
          state:status[id]||'舊版無索引',hasPending:!!pending[id],
          photo:String(record[record.length-1]||'')
        });
      });
    }
    const archived=personalClassReviewArchiveMap_(personalClassReviewArchive_());
    const rows=[],hints={preclaimed:[],sameMentor:[],canceled:[],pending:[]};
    let hiddenGroups=0;
    let groupCount=0,activeGroups=0;
    Object.entries(groups).sort((a,b)=>a[0].localeCompare(b[0],'zh-Hant')).forEach(([key,group])=>{
      if(group.length<2)return;
      const archivedGroup=archived[key];
      if(archivedGroup&&archivedGroup.state==='已處理不顯示'&&
         archivedGroup.signature===personalClassReviewFingerprint_(group)){
        hiddenGroups++;return;
      }
      groupCount++;
      group.sort((a,b)=>a.time-b.time||a.id.localeCompare(b.id));
      const active=group.filter(x=>x.state!=='已取消');
      if(active.length>=2)activeGroups++;
      const first=active[0]||null,firstMentor=first?String(first.obj.mentor||'').trim():'';
      const mentorCount={},sessionsByMentor={};
      group.forEach(x=>{
        const mentor=String(x.obj.mentor||'').trim();
        if(x.state==='已取消')return;
        mentorCount[mentor]=(mentorCount[mentor]||0)+1;
        const session=String(x.obj.session||'');
        const bySession=sessionsByMentor[mentor]||(sessionsByMentor[mentor]={});
        bySession[session]=(bySession[session]||0)+1;
      });
      group.forEach((x,i)=>{
        const mentor=String(x.obj.mentor||'').trim();
        let tip='';
        let category='sameMentor';
        if(x.state==='已取消'){tip='已取消；保留紀錄供核對，不參與先回報認列';category='canceled';}
        else if(firstMentor&&mentor!==firstMentor){
          tip='較晚成全者：同日期已由「'+firstMentor+'」較早回報，這筆不重複認列';
          category='preclaimed';
        }else if(sessionsByMentor[mentor]&&sessionsByMentor[mentor][String(x.obj.session)]>1){
          tip='同成全者、同日期、同堂次出現多筆：優先核對是否重填';
        }else if(mentorCount[mentor]>4){
          tip='同成全者同日超過4筆：核對是否真的上了不同堂課';
        }else if(mentorCount[mentor]>1){
          tip='同成全者同日期多筆：核對照片是否為不同堂課，不直接判定重複';
        }else tip='此日期有多位成全者回報，依先報者優先認列';
        if(x.hasPending){tip+='；該筆另有待審核申請';category='pending';}
        const outputRow=rows.length+2;
        hints[category].push('N'+outputRow);
        rows.push([
          '第'+groupCount+'組',String(x.obj.country||''),String(x.obj.unit||''),
          String(x.obj.district||''),String(x.obj.student||''),String(x.obj.classType||''),x.day,
          group.length,i+1,mentor,Number(x.obj.session)||'',x.submitted,
          x.state+(x.hasPending?'／待審核':''),tip,x.sheet,x.sourceRow,x.id,x.photo
        ]);
      });
    });
    const ss=sheet_();let output=ss.getSheetByName(PERSONAL_CLASS_SAME_DAY_SHEET_);
    if(!output)output=ss.insertSheet(PERSONAL_CLASS_SAME_DAY_SHEET_);
    // Only overwrite the dedicated derived review sheet, never an original report or award tab.
    const oldHeader=output.getRange(1,1,1,PERSONAL_CLASS_SAME_DAY_HEADERS_.length).getDisplayValues()[0];
    if(oldHeader.some(Boolean)&&oldHeader.some((v,i)=>v!==PERSONAL_CLASS_SAME_DAY_HEADERS_[i]))
      throw new Error('「'+PERSONAL_CLASS_SAME_DAY_SHEET_+'」表頭已被更改，停止覆寫。請先核對');
    if(output.getMaxRows()<rows.length+1)
      output.insertRowsAfter(output.getMaxRows(),rows.length+1-output.getMaxRows());
    if(output.getMaxColumns()<PERSONAL_CLASS_SAME_DAY_HEADERS_.length)
      output.insertColumnsAfter(output.getMaxColumns(),PERSONAL_CLASS_SAME_DAY_HEADERS_.length-output.getMaxColumns());
    if(output.getLastRow()>1)
      output.getRange(2,1,output.getLastRow()-1,PERSONAL_CLASS_SAME_DAY_HEADERS_.length).clearContent().clearFormat();
    output.getRange(1,1,1,PERSONAL_CLASS_SAME_DAY_HEADERS_.length).setValues([PERSONAL_CLASS_SAME_DAY_HEADERS_]);
    if(rows.length){
      output.getRange(2,1,rows.length,PERSONAL_CLASS_SAME_DAY_HEADERS_.length).setValues(rows);
      output.getRange(2,12,rows.length,1).setNumberFormat('yyyy/MM/dd HH:mm:ss');
      for(const [category,bg,fg] of [
        ['preclaimed','#f9cb9c','#783f04'],
        ['sameMentor','#fff2cc','#7f6000'],
        ['pending','#fff1b8','#6d5200'],
        ['canceled','#f4d9dd','#8d333e']
      ])for(let i=0;i<hints[category].length;i+=300)
        output.getRangeList(hints[category].slice(i,i+300)).setBackground(bg).setFontColor(fg);
    }
    output.setFrozenRows(1);
    output.getRange(1,1,1,PERSONAL_CLASS_SAME_DAY_HEADERS_.length)
      .setBackground('#dcece5').setFontWeight('bold');
    output.getRange(1,1,Math.max(1,rows.length+1),PERSONAL_CLASS_SAME_DAY_HEADERS_.length).setWrap(false);
    output.autoResizeColumns(1,14);
    return {ok:true,groups:groupCount,activeGroups,hiddenGroups,records:rows.length,url:ss.getUrl()+'#gid='+output.getSheetId()};
  }finally{lock.releaseLock();}
}
function adminBuildPersonalClassSameDayReviewPrompt(){
  requireAdmin_();
  const result=buildPersonalClassSameDayReview_();
  SpreadsheetApp.getUi().alert('個人進階班同日回報清冊',
    '已建立／更新「'+PERSONAL_CLASS_SAME_DAY_SHEET_+'」：'+result.groups+'組同日期、共'+
    result.records+'筆紀錄（其中'+result.activeGroups+'組有至少2筆未取消回報）。請核對照片及堂次。',
    SpreadsheetApp.getUi().ButtonSet.OK);
  return result;
}

function adminSyncPersonalClassPriorityMarksPrompt(){
  requireAdmin_();
  const ui=SpreadsheetApp.getUi();
  if(ui.alert('核對成全者優先認列',
    '依提交時間核對所有年度個人進階班，相同班員、班別及日期由先回報的成全者認列；後回報日期標橘色。只變更顏色與註解，不修改原始資料。是否執行？',
    ui.ButtonSet.YES_NO)!==ui.Button.YES)return;
  const result=syncPersonalClassPriorityMarks();
  ui.alert('優先認列標記完成','檢查 '+result.checked+' 筆，後回報標橘色 '+result.marked+
    ' 筆，恢復 '+result.restored+' 筆。',ui.ButtonSet.OK);
  return result;
}


const PERSONAL_CLASS_NEW_REVIEW_TAB_='個人進階班新增待審核';
const PERSONAL_CLASS_NEW_REVIEW_HEADERS_=['回報編號','批次編號','回報時間','國別','單位','區域','班別','成全者','班員','上課日期','填寫順序','照片連結','待審核原因','狀態','處理時間','管理員','處理說明','核准堂次','查詢鹽值','查詢密碼雜湊'];
function personalClassNewReviewSheet_(create){
  const ss=sheet_(),old=ss.getSheetByName(PERSONAL_CLASS_NEW_REVIEW_TAB_);
  if(!old&&!create)return null;
  const sh=managementSheet_(PERSONAL_CLASS_NEW_REVIEW_TAB_,PERSONAL_CLASS_NEW_REVIEW_HEADERS_);
  if(!old){
    sh.setFrozenRows(1);
    sh.getRange(1,1,1,20).setBackground('#dcece5').setFontWeight('bold');
    sh.getRange(2,3,sh.getMaxRows()-1,1).setNumberFormat('yyyy/MM/dd HH:mm:ss');
    sh.getRange(2,15,sh.getMaxRows()-1,1).setNumberFormat('yyyy/MM/dd HH:mm:ss');
    sh.hideColumns(19,2);sh.setColumnWidth(13,350);sh.setColumnWidth(17,350);
  }
  return sh;
}
function personalClassQueueRows_(sh){
  return sh&&sh.getLastRow()>1?sh.getRange(2,1,sh.getLastRow()-1,20).getValues():[];
}
function personalClassQueueFields_(r){
  return {country:String(r[3]),unit:String(r[4]),district:String(r[5]),classType:String(r[6]),
    mentor:String(r[7]),student:String(r[8]),eventDate:personalClassDateKey_(r[9]),session:r[17]||''};
}
function personalClassSameStudent_(a,b){
  return ['unit','district','student','classType'].every(k=>String(a[k]||'').trim()===String(b[k]||'').trim());
}
function personalClassActiveEntries_(p){
  const ix=indexSheet_(),states=new Map(),entries=[],seen=new Set();
  if(ix.getLastRow()>1)ix.getRange(2,1,ix.getLastRow()-1,5).getValues().forEach(r=>{
    if(r[0])states.set(String(r[0]),String(r[4]));
  });
  reportSheets_('personalClass').forEach(sh=>{
    if(sh.getLastRow()<2)return;ensureSchema_(sh,'personalClass');
    sh.getRange(2,1,sh.getLastRow()-1,headersFor_('personalClass').length).getValues().forEach(r=>{
      const id=String(r[0]||'');if(!id||states.get(id)==='已取消')return;
      const obj={};TYPES.personalClass.fields.forEach((k,j)=>obj[k]=r[j+3]);
      if(!personalClassSameStudent_(obj,p))return;
      if(seen.has(id))throw new Error('個人進階班回報編號重複，請管理員核對');
      seen.add(id);entries.push({id,obj,submittedAt:r[1],photo:String(r[r.length-1]||'')});
    });
  });
  return entries;
}
function personalClassNextSession_(entries,mentor){
  const used=new Set();
  entries.filter(e=>String(e.obj.mentor).trim()===String(mentor).trim()).forEach(e=>{
    const n=Number(e.obj.session);
    if(!Number.isInteger(n)||n<1||n>24||used.has(n))throw new Error('既有堂次異常，請先核對');
    used.add(n);
  });
  for(let n=1;n<=24;n++)if(!used.has(n))return n;
  throw new Error('已累計24堂，請管理員核對');
}
function personalClassAppendRows_(sh,rows,width){
  if(!rows.length)return;
  const last=sh.getLastRow(),need=last+rows.length;
  if(sh.getMaxRows()<need)sh.insertRowsAfter(sh.getMaxRows(),need-sh.getMaxRows());
  sh.getRange(last+1,1,rows.length,width).setValues(rows);
  return last+1;
}
// Exact bytes only. Do not infer attendance from image similarity.
function personalClassPhotoHash_(bytes){
  return Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256,bytes).map(n=>('0'+(n&255).toString(16)).slice(-2)).join('');
}
function personalClassHistoricalPhotoHashes_(candidates){
  if(!candidates.length)return [];
  const hashes=new Map(),wanted=new Set(candidates.map(e=>e.id)),sh=sheet_().getSheetByName('個人進階班回報判讀紀錄');
  if(sh&&sh.getLastRow()>1&&sh.getLastColumn()>=17&&sh.getRange(1,17).getDisplayValue()==='原始照片SHA256'){
    sh.getRange(2,13,sh.getLastRow()-1,5).getValues().forEach(r=>{
      const id=String(r[0]||'');
      if(wanted.has(id)&&/^[a-f0-9]{64}$/.test(String(r[4]||'')))hashes.set(JSON.stringify([id,String(r[3]||'')]),String(r[4]));
    });
  }
  const byUrl=new Map();
  return candidates.flatMap(e=>{
    // One photo is required per lesson; older multiple-photo records cannot be matched safely.
    const url=String(e.photo||'').trim(),key=JSON.stringify([e.id,url]);
    if(!url||url.includes('\n'))return [];
    let hash=hashes.get(key)||byUrl.get(url);
    if(!hash&&!byUrl.has(url)){
      const id=/^https:\/\/drive\.google\.com\/(?:file\/d\/|open\?id=)([-\w]+)/.exec(url);
      if(id){try{hash=personalClassPhotoHash_(DriveApp.getFileById(id[1]).getBlob().getBytes());}
        catch(err){Logger.log('舊照片無法比對 '+e.id+'：'+String(err.message||err));}}
      byUrl.set(url,hash||'');
    }
    return hash?[{...e,hash}]:[];
  });
}
function personalClassSubmissionPlan_(dates,active,pending,p,duplicates){
  const existing=new Map(),open=new Map(),inBatch=new Map(),mentor=String(p.mentor).trim();
  active.forEach(e=>{
    const day=personalClassDateKey_(e.obj.eventDate);
    if(!existing.has(day))existing.set(day,[]);
    existing.get(day).push(e);
  });
  pending.forEach(r=>{
    if(r[13]!=='待審核'||!personalClassSameStudent_(personalClassQueueFields_(r),p))return;
    const day=personalClassDateKey_(r[9]);
    if(!open.has(day))open.set(day,[]);
    open.get(day).push(r);
  });
  return dates.map((raw,i)=>{
    const day=personalClassDateKey_(raw),related=existing.get(day)||[],prior=inBatch.get(day)||0;
    const relations=related.map(e=>({id:e.id,mentor:String(e.obj.mentor),submittedAt:personalClassAuditTime_(e.submittedAt)}));
    const dup=duplicates&&duplicates[i];
    if(dup)return {position:i+1,eventDate:day,added:false,pending:false,skipped:true,
      reason:'相同成全者、班員、班別、日期及照片已有回報，本次略過',photo:dup.photo,
      related:relations.concat(relations.some(e=>e.id===dup.id)?[]:[{id:dup.id,mentor:String(dup.obj.mentor),submittedAt:personalClassAuditTime_(dup.submittedAt)}])};
    const first=related.slice().sort((a,b)=>new Date(a.submittedAt)-new Date(b.submittedAt)||String(a.id).localeCompare(String(b.id)))[0];
    const firstPending=(open.get(day)||[]).slice().sort((a,b)=>new Date(a[2])-new Date(b[2])||String(a[0]).localeCompare(String(b[0])))[0];
    const other=first?String(first.obj.mentor).trim()!==mentor:!!firstPending&&String(firstPending[7]).trim()!==mentor;
    const ownCount=related.filter(e=>String(e.obj.mentor).trim()===mentor).length;
    const reason=other?'其他成全者已有優先回報，待審核':ownCount+prior>=4?'同日累計超過四堂，待審核':'';
    if(!reason)inBatch.set(day,prior+1);
    return {position:i+1,eventDate:day,added:!reason,pending:!!reason,reason:reason||'已新增',related:relations};
  });
}
function submitPersonalClassBatch_(p){
  if(!p||p.type!=='personalClass')throw new Error('回報類別必須是個人成全進階班');
  const count=PERSONAL_CLASS_THRESHOLDS_[String(p.classType||'').trim()],dates=p.dates,files=p.files;
  if(!count||!Array.isArray(dates)||dates.length<1||dates.length>count||!Array.isArray(files)||files.length!==dates.length)
    throw new Error('每次可回報1至該班別所需堂數，且每個日期需對應1張照片');
  const opts=getOptions_().options;
  const rows=dates.map((date,i)=>({type:'personalClass',country:p.country,unit:p.unit,district:p.district,
    classType:p.classType,mentor:p.mentor,student:p.student,eventDate:personalClassDateKey_(date),session:i+1,files:[files[i]]}));
  rows.forEach(row=>validate_(row,opts));requireSecuritySetup_();
  const lock=LockService.getScriptLock();lock.waitLock(30000);
  const created=[];let committed=false;
  try{
    const gate=reportGateDetails_().personalClass;
    if(!gate||!gate.enabled)throw new Error('個人成全進階班目前暫停回報：'+(gate&&gate.reason||REPORT_GATE_DEFAULT_REASON_));
    const active=personalClassActiveEntries_(p),queue=personalClassNewReviewSheet_(false);
    const changes=changeSheet_(),inReview=new Set();
    if(changes.getLastRow()>1)changes.getRange(2,1,changes.getLastRow()-1,9).getValues().forEach(r=>{if(r[1]&&String(r[8])==='待審核')inReview.add(String(r[1]));});
    if(active.some(e=>String(e.obj.mentor).trim()===String(p.mentor).trim()&&inReview.has(e.id)))throw new Error('這位班員的原回報正在等待修改／取消審核，請管理員先處理');
    const queueRows=personalClassQueueRows_(queue),mentor=String(p.mentor).trim(),days=new Set(dates.map(personalClassDateKey_));
    const candidates=active.filter(e=>String(e.obj.mentor).trim()===mentor&&days.has(personalClassDateKey_(e.obj.eventDate)));
    queueRows.forEach(r=>{
      if(r[13]!=='待審核')return;
      const obj=personalClassQueueFields_(r);
      if(personalClassSameStudent_(obj,p)&&String(obj.mentor).trim()===mentor&&days.has(obj.eventDate))
        candidates.push({id:String(r[0]),obj,submittedAt:r[2],photo:String(r[11]||'')});
    });
    const inputHashes=files.map(f=>personalClassPhotoHash_(Utilities.base64Decode(f.data)));
    const oldHashes=personalClassHistoricalPhotoHashes_(candidates);
    const duplicates=dates.map((raw,i)=>oldHashes.find(e=>personalClassDateKey_(e.obj.eventDate)===personalClassDateKey_(raw)&&e.hash===inputHashes[i]));
    const details=personalClassSubmissionPlan_(dates,active,queueRows,p,duplicates);
    details.forEach((d,i)=>{d.hash=inputHashes[i];});
    const existingSessions=active.filter(e=>String(e.obj.mentor).trim()===String(p.mentor).trim()).map(e=>Number(e.obj.session)).sort((a,b)=>a-b);
    const when=new Date(),batchId=Utilities.getUuid(),upcoming=[],prepared=[],held=[],photoFolder=details.some(d=>!d.skipped)?photosFolder_():null;
    // Plan and validate all permanent numbers before uploading any photo.
    details.forEach((d,i)=>{
      if(!d.added)return;
      const session=personalClassNextSession_(active.concat(upcoming),p.mentor);
      const id=Utilities.getUuid();d.id=id;d.session=session;
      upcoming.push({id,obj:Object.assign({},rows[i],{session}),submittedAt:when});
    });
    const credit=personalClassCreditGroups_(active.concat(upcoming)).find(g=>personalClassSameStudent_({unit:g.unit,district:g.district,student:g.student,classType:g.level},p)&&g.mentor===String(p.mentor).trim());
    const effectiveSessions=credit?credit.creditedSessions:0;
    details.forEach((d,i)=>{
      if(d.skipped)return;
      const id=d.id||Utilities.getUuid(),pass=issueSecret_(),urls=storePhotos_([files[i]],id,created,photoFolder);
      d.id=id;d.photo=urls.join('\n');
      if(d.added)prepared.push({id,pass,session:d.session,date:d.eventDate,
        row:rowFor_('personalClass',Object.assign({},rows[i],{session:d.session}),id,urls,when)});
      else held.push({id,pass,date:d.eventDate,row:[id,batchId,when,safeText_(p.country),safeText_(p.unit),safeText_(p.district),safeText_(p.classType),safeText_(p.mentor),safeText_(p.student),d.eventDate,d.position,urls.join('\n'),d.reason,'待審核','','','','',pass.salt,pass.hash]});
    });
    // Pending reports never enter score-source sheets or award indexes before approval.
    if(held.length){
      const sh=queue||personalClassNewReviewSheet_(true);
      const first=personalClassAppendRows_(sh,held.map(x=>x.row),20);committed=true;
      try{sh.getRange(first,14,held.length,1).setBackground('#fff1b8');}catch(e){Logger.log(String(e));}
    }
    if(prepared.length){
      const dest=reportSheet_('personalClass',reportYear_(when)),idx=indexSheet_();
      personalClassAppendRows_(dest,prepared.map(o=>o.row),headersFor_('personalClass').length);committed=true;
      personalClassAppendRows_(idx,prepared.map(o=>[o.id,'personalClass',o.pass.salt,o.pass.hash,'已回報',1,when,when]),INDEX_HEADERS.length);
    }
    const auditSaved=savePersonalClassBatchAudit_(batchId,when,p,details,prepared,effectiveSessions);
    return {ok:true,group:true,batchId,auditSaved,details:details.map(d=>({position:d.position,eventDate:d.eventDate,added:d.added,pending:d.pending,skipped:!!d.skipped,reason:d.reason})),
      qualifiedPeople:effectiveSessions>=count?1:0,qualifiedLevel:String(p.classType),existingSessions,
      addedSessions:prepared.map(o=>o.session),effectiveSessions,requiredSessions:count,
      receipts:prepared.map(o=>({id:o.id,lookupPassword:o.pass.password,session:o.session,eventDate:o.date})),
      pendingReceipts:held.map(o=>({id:o.id,lookupPassword:o.pass.password,eventDate:o.date}))};
  }finally{if(!committed)created.forEach(f=>{try{f.setTrashed(true);}catch(e){}});lock.releaseLock();}
}
function adminOpenPersonalClassNewReview(){
  requireAdmin_();const sh=personalClassNewReviewSheet_(true);sheet_().setActiveSheet(sh);
}
function adminApprovePersonalClassNewReview(){return adminProcessPersonalClassNewReview_(true);}
function adminRejectPersonalClassNewReview(){return adminProcessPersonalClassNewReview_(false);}
function adminProcessPersonalClassNewReview_(approve){
  const actor=requireAdmin_(),ui=SpreadsheetApp.getUi(),ss=SpreadsheetApp.getActiveSpreadsheet();
  if(!ss||ss.getId()!==CONFIG.SPREADSHEET_ID)throw new Error('請從指定試算表選單執行');
  const range=ss.getActiveRange(),sh=range&&range.getSheet();
  if(!sh||sh.getName()!==PERSONAL_CLASS_NEW_REVIEW_TAB_)throw new Error('請先開啟個人進階班新增待審核分頁，並選取資料列');
  personalClassNewReviewSheet_(false);
  const ids=sh.getRange(Math.max(2,range.getRow()),1,Math.max(0,range.getLastRow()-Math.max(2,range.getRow())+1)||1,1).getValues().flat().map(String).filter(Boolean);
  if(!ids.length||range.getLastRow()<2||ids.length>50)throw new Error('請選擇1至50筆待審核資料列');
  const answer=ui.prompt(approve?'核准新增':'拒絕新增','選取 '+ids.length+' 筆。請先核對照片，輸入審核依據（至少4字）。',ui.ButtonSet.OK_CANCEL);
  if(answer.getSelectedButton()!==ui.Button.OK)return;
  const note=adminBatchNote_(answer.getResponseText());
  if(ui.alert('確認審核', (approve?'核准':'拒絕')+' '+ids.length+' 筆。核准後才可認列；同日超過四堂或其他成全者仍優先認列者，不得核准。',ui.ButtonSet.YES_NO)!==ui.Button.YES)return;
  const lock=LockService.getScriptLock();lock.waitLock(30000);
  let ok=0;const errors=[];
  try{
    for(const id of ids){
      try{
        const hit=sh.getRange(2,1,sh.getLastRow()-1,1).createTextFinder(id).matchEntireCell(true).findNext();
        if(!hit)throw new Error('找不到待審核紀錄');
        const row=hit.getRow(),r=sh.getRange(row,1,1,20).getValues()[0];
        if(r[13]!=='待審核')throw new Error('已處理');
        const p=personalClassQueueFields_(r),stamp=new Date(),existing=findReport_('personalClass',id);
        const oldIndex=findIndex_(id);
        if(!approve&&(existing||oldIndex))throw new Error('已開始核准寫入，請先修復或完成核准，不能直接拒絕');
        let session='';
        if(approve){
          if(existing){
            if(!oldIndex||String(oldIndex.values[1])!=='personalClass'||String(oldIndex.values[4])!=='已回報'||
              String(oldIndex.values[2])!==String(r[18])||String(oldIndex.values[3])!==String(r[19])||
              [...TYPES.personalClass.fields.filter(k=>k!=='session')].some(k=>String(existing.values[k])!==String(p[k]))||
              existing.photos.join('\n')!==String(r[11]))throw new Error('既有寫入內容異常，請人工核對');
            session=Number(existing.values.session);
          }else{
            const active=personalClassActiveEntries_(p),same=active.filter(e=>personalClassDateKey_(e.obj.eventDate)===p.eventDate);
            const earliest=same.slice().sort((a,b)=>new Date(a.submittedAt)-new Date(b.submittedAt)||a.id.localeCompare(b.id))[0];
            if(earliest&&String(earliest.obj.mentor).trim()!==p.mentor.trim())throw new Error('其他成全者仍優先認列，不能核准');
            if(same.filter(e=>String(e.obj.mentor).trim()===p.mentor.trim()).length>=4)throw new Error('同日已滿四堂，請拒絕或先取消確定錯誤的舊紀錄');
            session=personalClassNextSession_(active,p.mentor);
            if(oldIndex&& (String(oldIndex.values[1])!=='personalClass'||String(oldIndex.values[4])!=='已回報'||String(oldIndex.values[2])!==String(r[18])||String(oldIndex.values[3])!==String(r[19])))throw new Error('回報索引不一致');
            const dest=reportSheet_('personalClass',reportYear_(stamp));
            if(!oldIndex)personalClassAppendRows_(indexSheet_(),[[id,'personalClass',r[18],r[19],'已回報',1,r[2],stamp]],INDEX_HEADERS.length);
            personalClassAppendRows_(dest,[rowFor_('personalClass',Object.assign({},p,{session}),id,[String(r[11])],r[2])],headersFor_('personalClass').length);
          }
        }
        sh.getRange(row,14,1,5).setValues([[approve?'已核准':'已拒絕',stamp,actor,safeText_(note),session]]);
        sh.getRange(row,14).setBackground(approve?'#d9ead3':'#f4cccc');ok++;
      }catch(e){errors.push(id+'：'+String(e.message||e));}
    }
  }finally{lock.releaseLock();}
  ui.alert('新增審核結果','成功 '+ok+' 筆，未完成 '+errors.length+' 筆。'+(errors.length?'\n'+errors.join('\n'):'')+'\n核准資料於下次成績／領獎結算時計入。',ui.ButtonSet.OK);
}
function personalClassPendingLookup_(id){
  const sh=personalClassNewReviewSheet_(false);if(!sh||sh.getLastRow()<2)return null;
  const hit=sh.getRange(2,1,sh.getLastRow()-1,1).createTextFinder(id).matchEntireCell(true).findNext();
  if(!hit)return null;
  const r=sh.getRange(hit.getRow(),1,1,20).getValues()[0];
  return {pendingRow:r,values:[r[0],'personalClass',r[18],r[19],r[13],0]};
}

function setupSheets() {
  initSecurity_();
  indexSheet_();
  changeSheet_();
  auditSheet_();
  const ss = sheet_();
  initReportGateSettings_();
  let options = ss.getSheetByName('選項設定');
  if (!options) options = ss.insertSheet('選項設定');
  if (options.getLastRow() === 0) options.appendRow(['國別','單位','區別']);
  // 新增 D 欄作為區域負責人手動輸入密碼；不覆蓋已存在的 D1 標題。
  if (!String(options.getRange('D1').getDisplayValue()||'').trim())
    options.getRange('D1').setValue('區域查詢密碼');
  // 為本年度建立六張表，既有舊表保留，且可跨年查詢與結算。
  Object.keys(TYPES).forEach(type=>reportSheet_(type));
}

/**
 * 查詢與更正模組（V2）
 * 公開路由僅 submit / lookup / changeRequest。
 * 管理員核准或拒絕只可從受權 Apps Script 編輯器執行 reviewChangeRequest()。
 */
const INDEX_HEADERS=['回報編號','回報類別','查詢鹽值','查詢密碼雜湊','審核狀態','版本','建立時間','更新時間'];
const CHANGE_HEADERS=['申請編號','回報編號','申請類型','原始版本','原內容JSON','申請內容JSON','申請理由','新照片連結JSON','狀態','申請時間','處理時間','管理員','處理說明'];
const AUDIT_HEADERS=['時間','動作','回報編號','申請編號','管理員','修改前JSON','修改後JSON','備註'];
function initSecurity_(){
  const props=PropertiesService.getScriptProperties();
  if(!props.getProperty('LOOKUP_PEPPER')){
    const bytes=Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256,Utilities.getUuid()+Utilities.getUuid());
    props.setProperty('LOOKUP_PEPPER',Utilities.base64EncodeWebSafe(bytes));
  }
}
function requireSecuritySetup_(){
  if(!PropertiesService.getScriptProperties().getProperty('LOOKUP_PEPPER'))throw new Error('尚未完成查詢安全初始化，請管理員執行 setupSheets()');
}
function managementSheet_(name,headers){
  const ss=sheet_();let sh=ss.getSheetByName(name);
  if(!sh)sh=ss.insertSheet(name);
  const isNew=sh.getLastRow()===0;
  if(isNew)sh.getRange(1,1,1,headers.length).setValues([headers]);
  else {
    const got=sh.getRange(1,1,1,headers.length).getDisplayValues()[0];
    if(headers.some((h,i)=>h!==got[i]))throw new Error(name+' 欄位結構不符，停止操作');
  }
  const timeColumns={'回報索引':[7,8],'修改申請':[10,11],'操作紀錄':[1],'個人進階班回報判讀紀錄':[1]};
  if(isNew)(timeColumns[name]||[]).forEach(c=>sh.getRange(2,c,sh.getMaxRows()-1,1).setNumberFormat('yyyy/MM/dd HH:mm:ss'));
  return sh;
}
function indexSheet_(){return managementSheet_('回報索引',INDEX_HEADERS);}
function changeSheet_(){return managementSheet_('修改申請',CHANGE_HEADERS);}
function auditSheet_(){return managementSheet_('操作紀錄',AUDIT_HEADERS);}
function digest_(password,salt){
  const pepper=PropertiesService.getScriptProperties().getProperty('LOOKUP_PEPPER');
  const bytes=Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256,salt+':'+password+':'+pepper,Utilities.Charset.UTF_8);
  return bytes.map(b=>('0'+(b&255).toString(16)).slice(-2)).join('');
}
function issueSecret_(){
  const salt=Utilities.getUuid()+Utilities.getUuid();
  const password=Utilities.getUuid().replace(/-/g,'')+Utilities.getUuid().replace(/-/g,'');
  return {password,salt,hash:digest_(password,salt)};
}
function safeEquals_(a,b){
  const x=String(a),y=String(b);let diff=x.length^y.length;
  for(let i=0;i<Math.max(x.length,y.length);i++)diff|=(x.charCodeAt(i)||0)^(y.charCodeAt(i)||0);
  return diff===0;
}
function findIndex_(id){
  const sh=indexSheet_(),last=sh.getLastRow();
  if(last<2)return null;
  const finder=sh.getRange(2,1,last-1,1).createTextFinder(String(id)).matchEntireCell(true).findNext();
  if(!finder)return null;
  const row=finder.getRow();
  return {sheet:sh,row,values:sh.getRange(row,1,1,INDEX_HEADERS.length).getValues()[0]};
}
// 六種原始回報以送出當下的台灣年度分頁；舊式無年度原表仍可供查詢與結算。
function reportYear_(date){return Utilities.formatDate(date||new Date(),'Asia/Taipei','yyyy');}
function yearlyReportName_(type,year){
  if(!TYPES[type]||!/^20\d{2}$/.test(String(year)))throw new Error('回報年度不正確');
  return TYPES[type].sheet+'_'+year;
}
function reportSheets_(type){
  if(!TYPES[type])throw new Error('不支援的回報類別');
  const base=TYPES[type].sheet,expr=new RegExp('^'+base+'_20[0-9]{2}$');
  return sheet_().getSheets().filter(sh=>sh.getName()===base||expr.test(sh.getName()));
}
function reportSheet_(type,year){
  const ss=sheet_(),name=yearlyReportName_(type,year||reportYear_());
  let sh=ss.getSheetByName(name);
  const isNew=!sh;
  if(!sh)sh=ss.insertSheet(name);
  ensureSchema_(sh,type);
  if(isNew)sh.getRange(2,2,sh.getMaxRows()-1,1).setNumberFormat('yyyy/MM/dd HH:mm:ss');return sh;
}
function findReport_(type,id){
  let answer=null;
  reportSheets_(type).forEach(sh=>{
    if(sh.getLastRow()<2)return;
    ensureSchema_(sh,type);
    const found=sh.getRange(2,1,sh.getLastRow()-1,1)
      .createTextFinder(String(id)).matchEntireCell(true).findNext();
    if(!found)return;
    if(answer)throw new Error('回報編號出現在多個年度工作表，請管理員核對：'+id);
    const row=found.getRow(),names=headersFor_(type);
    const vals=sh.getRange(row,1,1,names.length).getValues()[0],values={};
    TYPES[type].fields.forEach((key,i)=>{
      const raw=vals[i+3];
      values[key]=raw instanceof Date?Utilities.formatDate(raw,'Asia/Taipei','yyyy-MM-dd'):
        String(raw===null||raw===undefined?'':raw);
    });
    answer={sheet:sh,row,values,
      photos:TYPES[type].photo?String(vals[vals.length-1]||'').split('\n').filter(Boolean):[]};
  });
  return answer;
}
/**
 * One-off, admin-confirmed migration from six unsuffixed legacy sheets into
 * per-year sheets. Retain a hidden backup and archive source tabs. Safe to
 * restart after partial failure: matching UUID rows are not appended twice.
 * Run BEFORE the first manual award settlement, since it changes source cursors.
 */
function migrateRawReportSheetsByYear(){
  const admin=requireAdmin_();
  const lock=LockService.getScriptLock();lock.waitLock(30000);
  try{
    const ss=sheet_(),cursor=ss.getSheetByName('領獎結算游標');
    if(cursor&&cursor.getLastRow()>1)
      throw new Error('已有領獎增量基準，搬移原表會改變游標。請先由管理員規劃安全重建，不可直接搬移');
    const jobs=[],seen={},oldIds={};
    // Precheck all six source tabs and all existing destination tabs before writes.
    Object.keys(TYPES).forEach(type=>{
      reportSheets_(type).forEach(sh=>{
        if(!sh.getLastRow())return;
        ensureSchema_(sh,type);
        if(sh.getName()!==TYPES[type].sheet&&sh.getLastRow()>1)
          sh.getRange(2,1,sh.getLastRow()-1,1).getValues().forEach(row=>{
            const id=String(row[0]||'');
            if(!id)return;
            if(seen[id])throw new Error('現有年度分頁重複回報 UUID：'+id);
            seen[id]=sh.getName();
          });
      });
      const src=ss.getSheetByName(TYPES[type].sheet);
      if(!src||src.getLastRow()<2)return;
      ensureSchema_(src,type);
      const rows=src.getRange(2,1,src.getLastRow()-1,headersFor_(type).length).getValues();
      rows.forEach(row=>{
        const id=String(row[0]||'').trim();
        if(!id)return;
        if(oldIds[id])throw new Error('舊原表出現重複回報 UUID：'+id);
        oldIds[id]=true;
        const submitted=row[1];
        if(!(submitted instanceof Date)||!Number.isFinite(submitted.getTime()))
          throw new Error('舊表「'+TYPES[type].sheet+'」送出時間不是有效日期：'+id);
        const year=reportYear_(submitted),dest=yearlyReportName_(type,year);
        if(seen[id]&&seen[id]!==dest)
          throw new Error('舊原表的回報編號已出現在不同年度分頁：'+id);
        seen[id]=dest;
        jobs.push({type,id,year,dest,source:src,row});
      });
    });
    const total=jobs.length;
    if(!total)return {ok:true,moved:0,archived:0,years:[]};
    const grouped={},years=new Set();
    jobs.forEach(job=>{
      (grouped[job.dest]||(grouped[job.dest]=[])).push(job);
      years.add(job.year);
    });
    // Verify existing same-UUID destination rows agree; otherwise stop safely.
    Object.keys(grouped).forEach(name=>{
      const sh=ss.getSheetByName(name),jobsHere=grouped[name];
      if(sh&&sh.getLastRow()>1){
        const type=jobsHere[0].type,headers=headersFor_(type);
        ensureSchema_(sh,type);
        const existing={};
        sh.getRange(2,1,sh.getLastRow()-1,headers.length).getValues()
          .forEach(row=>{if(row[0])existing[String(row[0])]=row;});
        jobsHere.forEach(job=>{
          if(!existing[job.id])return;
          const left=existing[job.id],right=job.row;
          if(left.length!==right.length||left.some((v,i)=>
            (v instanceof Date?v.getTime():String(v))!==
            (right[i] instanceof Date?right[i].getTime():String(right[i]))))
            throw new Error('年度表已有同 UUID 但內容不同，請人工核對：'+job.id);
        });
      }
    });
    // Source sheet copies remain hidden and are excluded from score scans.
    const stamp=Utilities.formatDate(new Date(),'Asia/Taipei','MMdd_HHmmss');
    const sources=[...new Set(jobs.map(job=>job.source))];
    sources.forEach(src=>{
      const backup='備份_年度拆分_'+src.getName()+'_'+stamp;
      if(ss.getSheetByName(backup))throw new Error('年度拆分備份已存在：'+backup);
      src.copyTo(ss).setName(backup).hideSheet();
    });
    let moved=0;
    Object.keys(grouped).forEach(name=>{
      const batch=grouped[name],sh=reportSheet_(batch[0].type,batch[0].year);
      const ids=new Set();
      if(sh.getLastRow()>1)sh.getRange(2,1,sh.getLastRow()-1,1).getValues()
        .forEach(row=>{if(row[0])ids.add(String(row[0]));});
      const addRows=batch.filter(job=>!ids.has(job.id)).map(job=>job.row);
      if(addRows.length){
        sh.getRange(sh.getLastRow()+1,1,addRows.length,headersFor_(batch[0].type).length)
          .setValues(addRows);
        moved+=addRows.length;
      }
    });
    sources.forEach(src=>{
      const archived='封存_原始_'+src.getName()+'_'+stamp;
      if(ss.getSheetByName(archived))throw new Error('封存名稱重複：'+archived);
      src.setName(archived).hideSheet();
    });
    auditSheet_().appendRow([new Date(),'raw_year_migration','','',admin,'',
      JSON.stringify({moved,sourceCount:sources.length,years:[...years]}),
      '按送出日期拆分原始回報至年度分頁，已保留隱藏備份']);
    return {ok:true,moved,archived:sources.length,years:[...years].sort()};
  }finally{lock.releaseLock();}
}
function adminMigrateRawByYearPrompt(){
  requireAdmin_();
  const ui=SpreadsheetApp.getUi();
  if(ui.alert('舊六張回報按年度拆分',
    '將依「送出時間」的台灣年度，把舊六張原始回報搬至例如「個人渡眾_2026」。原表會先備份，再封存隱藏；回報編號及照片連結保留。請先備份整份試算表。確定執行？',
    ui.ButtonSet.YES_NO)!==ui.Button.YES)return;
  const res=migrateRawReportSheetsByYear();
  ui.alert('年度歸檔完成','實際搬入 '+res.moved+' 筆；封存原表 '+res.archived+' 張。',ui.ButtonSet.OK);
  return res;
}
function checkAccess_(p,allowPending){
  requireSecuritySetup_();
  const id=String(p.id||'').trim(),password=String(p.lookupPassword||'');
  if(!/^[a-f0-9-]{36}$/i.test(id)||password.length<20||password.length>200)throw new Error('查詢資料不正確');
  const cache=CacheService.getScriptCache(),key='attempt:'+id;
  const attempts=Number(cache.get(key)||0);
  if(attempts>=8)throw new Error('驗證失敗次數過多，請15分鐘後再試');
  const rec=findIndex_(id)||(allowPending?personalClassPendingLookup_(id):null),ok=rec&&safeEquals_(digest_(password,String(rec.values[2])),String(rec.values[3]));
  if(!ok){cache.put(key,String(attempts+1),900);throw new Error('回報編號或查詢密碼錯誤');}
  cache.remove(key);
  return rec;
}
function pendingChange_(id){
  const sh=changeSheet_(),last=sh.getLastRow();
  if(last<2)return false;
  return sh.getRange(2,1,last-1,CHANGE_HEADERS.length).getValues().some(row=>String(row[1])===id&&String(row[8])==='待審核');
}
function lookupReport_(p){
  const rec=checkAccess_(p,true),type=String(rec.values[1]),report=findReport_(type,p.id);
  if(!report&&type==='personalClass'){
    const held=rec.pendingRow?rec:personalClassPendingLookup_(p.id);
    if(held)return {ok:true,id:p.id,type,version:0,status:held.pendingRow[13]==='已拒絕'?'新增已拒絕':'新增待審核',fields:personalClassQueueFields_(held.pendingRow),photoCount:1,hasPendingRequest:true,newReview:true};
  }
  if(!report)throw new Error('回報資料不存在，請聯絡管理員');
  return {ok:true,id:p.id,type,version:Number(rec.values[5]),status:String(rec.values[4]),
    fields:report.values,photoCount:report.photos.length,hasPendingRequest:pendingChange_(p.id)};
}
function validateChange_(type,oldValues,patch){
  if(!patch||typeof patch!=='object'||Array.isArray(patch))throw new Error('修改欄位無效');
  const fields=TYPES[type].fields;
  const keys=Object.keys(patch);
  if(!keys.length)throw new Error('請至少修改一個欄位');
  if(keys.some(k=>!fields.includes(k)||typeof patch[k]!=='string'))throw new Error('包含不允許修改的欄位');
  const merged=Object.assign({},oldValues,patch,{type,files:[]});
  // 原本必須附照片的回報，在修改既有文字內容時不要求重新上傳舊照片。
  validateChangeFields_(type,merged);
  return {merged,keys};
}
function validateChangeFields_(type,p){
  const spec=TYPES[type];
  spec.fields.forEach(k=>{if(!String(p[k]===undefined?'':p[k]).trim())throw new Error(k+' 為必填');});
  if(p.classType&&!['禮行','義理','仁德'].includes(p.classType))throw new Error('進階班類別錯誤');
  if(type==='cleanTemple')validateCleanPeriod_(p);
  if(spec.fields.includes('session')&&(!Number.isInteger(Number(p.session))||Number(p.session)<1||Number(p.session)>24))throw new Error('已完成堂次必須為1至24');
  if(p.count!==undefined&&(!/^\d+$/.test(String(p.count))||!Number.isSafeInteger(Number(p.count))))throw new Error('人數必須為非負整數');
  if(p.eventDate){
    const m=/^(\d{4})-(\d{2})-(\d{2})$/.exec(String(p.eventDate));
    if(!m||Number(m[1])<1000||Number(m[1])>9999)throw new Error('日期必須為有效的四位數年份');
    const d=new Date(0);d.setFullYear(+m[1],+m[2]-1,+m[3]);
    if(d.getFullYear()!==+m[1]||d.getMonth()!==+m[2]-1||d.getDate()!==+m[3])throw new Error('日期不正確');
  }
  const list=getOptions_().options;
  if(!list.some(x=>x.unit===p.unit&&x.district===p.district))throw new Error('單位或區域不在設定名單內');
}
/**
 * 原始回報依 UUID 標註狀態，不更動任何回報欄位／照片或結算資料。
 * 回報編號 A 欄顯示狀態註解，整列上色，且與「回報索引／修改申請」同步。
 * 註解使用專屬標記，保留原有使用者註解（若存在）。
 */
const REPORT_STATUS_NOTE_START_='【系統回報狀態】';
const REPORT_STATUS_NOTE_END_='【系統狀態結束】';
function reportStatusState_(id,indexStatus,pendingMap){
  if(indexStatus==='已取消')return '已取消';
  if(pendingMap&&pendingMap[id])return '待審核';
  return '已回報';
}
function reportStatusNote_(state,reason){
  return state==='已取消'?'已取消回報，不列入有效成績':state==='待審核'?
    ('修改／取消申請待審核，原回報目前仍有效'+(reason?'；申請類別：'+reason:'')):'';
}
function paintReportStatus_(report,state,reason){
  if(!report)return;
  const cell=report.sheet.getRange(report.row,1);
  const oldNote=String(cell.getNote()||'');
  const expression=new RegExp('\\n?'+REPORT_STATUS_NOTE_START_+'[\\s\\S]*?'+REPORT_STATUS_NOTE_END_+'\\n?','g');
  const extra=oldNote.replace(expression,'').trim();
  const message=reportStatusNote_(state,reason);
  if(state==='已回報'){
    // 只復原先前由本功能著色的回報；不覆蓋一般回報原本的格式。
    if(oldNote.includes(REPORT_STATUS_NOTE_START_))
      report.sheet.getRange(report.row,1,1,headersFor_(report.type).length)
        .setBackground('#ffffff').setFontColor('#203c31');
    cell.setNote(extra||null);
    return;
  }
  const note=REPORT_STATUS_NOTE_START_+'\n'+message+'\n'+REPORT_STATUS_NOTE_END_;
  cell.setNote(extra?extra+'\n'+note:note);
  const range=report.sheet.getRange(report.row,1,1,headersFor_(report.type).length);
  range.setBackground(state==='已取消'?'#f4d9dd':'#fff1b8')
    .setFontColor(state==='已取消'?'#8d333e':'#6d5200');
  cell.setFontWeight('bold');
}
function markReportStatus_(type,id,state,reason){
  const report=findReport_(type,id);
  if(!report)throw new Error('狀態標註找不到原始回報：'+id);
  report.type=type;
  paintReportStatus_(report,state,reason);
}
/** 回報已成功寫入後，標註失敗只記錄錯誤，不要求使用者再次提交以免重複。 */
function markReportStatusSafely_(type,id,state,reason){
  try{markReportStatus_(type,id,state,reason);}
  catch(err){Logger.log('回報狀態標註待補同步 '+id+'：'+String(err.message||err));}
}
/**
 * 管理員修復、回填已存在資料的顏色與註解。
 * 先核對所有相關表，再逐筆更新，來源資料不變。
 */
/**
 * 批次同步：每個來源工作表至多一次抓取 UUID 與 A 欄註解，
 * 只操作需標示／先前曾標色的資料列；按顏色使用 RangeList 批次上色。
 * 其他正常回報不會逐筆呼叫 Spreadsheet API。
 */
function syncAllReportStatusColors(){
  requireAdmin_();
  const lock=LockService.getScriptLock();lock.waitLock(30000);
  try{
    const index=indexSheet_(),changes=changeSheet_(),statusById={},pending={};
    if(index.getLastRow()>1)index.getRange(2,1,index.getLastRow()-1,5).getValues()
      .forEach(r=>{if(r[0])statusById[String(r[0])]={type:String(r[1]),status:String(r[4])};});
    if(changes.getLastRow()>1)changes.getRange(2,1,changes.getLastRow()-1,9).getValues()
      .forEach(r=>{
        if(r[1]&&String(r[8])==='待審核')pending[String(r[1])]=
          String(r[2])==='cancel'?'取消':'修改';
      });
    const jobs=[],seen={};
    Object.keys(TYPES).forEach(type=>reportSheets_(type).forEach(sh=>{
      const last=sh.getLastRow();if(last<2)return;
      ensureSchema_(sh,type);
      const ids=sh.getRange(2,1,last-1,1).getValues();
      const selections={pending:[],canceled:[],restore:[]};
      const notes=sh.getRange(2,1,last-1,1).getNotes();
      const noteUpdates=[];
      const suffix=headersFor_(type).length;
      const e=new RegExp('\\n?'+REPORT_STATUS_NOTE_START_+'[\\s\\S]*?'+REPORT_STATUS_NOTE_END_+'\\n?','g');
      ids.forEach((r,i)=>{
        const id=String(r[0]||'').trim();if(!id)return;
        if(seen[id])throw new Error('回報編號重複，停止補同步：'+id);
        seen[id]=true;
        const known=statusById[id];
        if(known&&known.type!==type)throw new Error('回報索引類別不符：'+id);
        const state=reportStatusState_(id,known?known.status:'',pending);
        const oldNote=String(notes[i][0]||'');
        const hadSystemNote=oldNote.includes(REPORT_STATUS_NOTE_START_);
        const extra=oldNote.replace(e,'').trim();
        const message=reportStatusNote_(state,pending[id]||'');
        if(state==='已回報'&&!hadSystemNote)return;
        const note=message?(extra?extra+'\n':'')+REPORT_STATUS_NOTE_START_+'\n'+message+'\n'+REPORT_STATUS_NOTE_END_:extra;
        if(note!==oldNote)noteUpdates.push({row:i+2,text:note});
        const color=state==='已取消'?'canceled':state==='待審核'?'pending':'restore';
        selections[color].push('A'+(i+2)+':'+columnLetter_(suffix)+(i+2));
      });
      jobs.push({sh,selections,noteUpdates});
    }));
    let colored=0;
    jobs.forEach(job=>{
      const sh=job.sh;
      for(const [name,bg,fg] of [
        ['pending','#fff1b8','#6d5200'],
        ['canceled','#f4d9dd','#8d333e'],
        ['restore','#ffffff','#203c31']]){
        // RangeList can color multiple noncontiguous rows in a single service call.
        const ranges=job.selections[name];
        for(let i=0;i<ranges.length;i+=300){
          sh.getRangeList(ranges.slice(i,i+300)).setBackground(bg).setFontColor(fg);
        }
        colored+=ranges.length;
      }
      // Only changed A-column notes are written, not all existing notes.
      job.noteUpdates.forEach(change=>{
        sh.getRange(change.row,1).setNote(change.text||null);
      });
    });
    return {ok:true,checked:Object.keys(seen).length,colored,
      canceled:jobs.reduce((n,j)=>n+j.selections.canceled.length,0),
      pending:jobs.reduce((n,j)=>n+j.selections.pending.length,0)};
  }finally{lock.releaseLock();}
}
function columnLetter_(column){
  let result='';
  while(column>0){column--;result=String.fromCharCode(65+column%26)+result;column=Math.floor(column/26);}
  return result;
}
function adminSyncReportStatusColorsPrompt(){
  requireAdmin_();
  const ui=SpreadsheetApp.getUi();
  if(ui.alert('同步原始回報狀態顏色',
    '將以回報編號核對「回報索引」及「修改申請」，把已取消回報標為灰紅色、待審核標為黃色；不修改成績、照片及領獎資料。確定同步？',
    ui.ButtonSet.YES_NO)!==ui.Button.YES)return;
  const result=syncAllReportStatusColors();
  ui.alert('狀態標註完成','檢查 '+result.checked+' 筆，已取消 '+result.canceled+
    ' 筆、待審核 '+result.pending+' 筆。',ui.ButtonSet.OK);
  return result;
}

function requestChange_(p){
  const rec=checkAccess_(p),type=String(rec.values[1]),id=String(rec.values[0]);
  if(String(rec.values[4])==='已取消')throw new Error('已取消的回報不可申請修改');
  const action=String(p.changeType||'');
  if(!['modify','cancel'].includes(action))throw new Error('申請類型無效');
  const reason=String(p.reason||'').trim().slice(0,500);
  if(reason.length<4)throw new Error('請填寫修改或取消原因（至少4字）');
  const replacement=p.files||[];
  if(!Array.isArray(replacement)||replacement.length>1)
    throw new Error('每堂歷史進階班回報最多只能更換1張照片');
  if(replacement.length&&(action!=='modify'||type!=='personalClass'))
    throw new Error('歷史照片更換功能僅開放個人成全進階班的修改申請');
  if(replacement.length){
    const f=replacement[0];
    if(!f||!/^image\/(jpeg|png|webp|heic|heif)$/.test(String(f.mimeType))||
      typeof f.data!=='string'||f.data.length>Math.ceil(CONFIG.MAX_FILE_BYTES*4/3)+100)
      throw new Error('照片格式或大小不正確（單張最多5MB）');
  }
  const lock=LockService.getScriptLock();lock.waitLock(30000);
  let committed=false;
  const created=[];
  try{
    const latest=findIndex_(id);
    if(!latest||String(latest.values[4])==='已取消'||pendingChange_(id))
      throw new Error('已有待審核申請或回報已取消');
    const report=findReport_(type,id);
    if(!report)throw new Error('找不到原始資料');
    const patch=action==='modify'?(p.changes||{}):{};
    if(action==='modify'){
      if(Object.keys(patch).length)validateChange_(type,report.values,patch);
      else if(!replacement.length)throw new Error('請修改至少一個欄位或上傳替換照片');
    }
    if(Number(p.version)!==Number(latest.values[5]))
      throw new Error('回報資料已更新，請重新查詢後修改');
    const requestId=Utilities.getUuid();
    // Store replacement photos as pending evidence; original photos remain untouched.
    // Do not trash evidence after the review request has been committed.
    const urls=replacement.length?storePhotos_(replacement,'change_'+requestId,created):[];
    changeSheet_().appendRow([requestId,id,action,Number(latest.values[5]),
      JSON.stringify(report.values),JSON.stringify(patch),safeText_(reason),
      JSON.stringify(urls),'待審核',new Date(),'','','']);
    committed=true;
    markReportStatusSafely_(type,id,'待審核',action==='cancel'?'取消':'修改');
    return {ok:true,requestId,status:'待審核',replacementPhotoCount:urls.length};
  }finally{
    if(!committed)created.forEach(file=>{try{file.setTrashed(true);}catch(ignore){}});
    lock.releaseLock();
  }
}

/**
 * 只可由管理員登入 Apps Script 編輯器，從函式手動呼叫。
 * 不存在任何公開 API action 可執行核准。
 * 例如：在編輯器執行 reviewFirstPending() 會拒絕（僅為防誤操作的占位函式）。
 * 真正執行：在 Apps Script 編輯器建立暫時性執行函式，
 *   function approveSelected(){reviewChangeRequest('申請UUID','approve','已核對');}
 * 結束後刪除暫時函式，避免共用編輯者誤操作。
 */
function requireAdmin_(){
  const raw=PropertiesService.getScriptProperties().getProperty('ADMIN_EMAILS')||'';
  const allowed=raw.split(',').map(x=>x.trim().toLowerCase()).filter(Boolean);
  const current=(Session.getEffectiveUser().getEmail()||'').trim().toLowerCase();
  if(!current||!allowed.length||!allowed.includes(current))
    throw new Error('管理員權限未設定或目前帳號不在 ADMIN_EMAILS 允許清單');
  return current;
}
function reviewChangeRequest(requestId,decision,note){
  const adminEmail=requireAdmin_();
  requireSecuritySetup_();
  if(!['approve','reject'].includes(decision))throw new Error('只能核准或拒絕');
  if(!/^[a-f0-9-]{36}$/i.test(String(requestId)))throw new Error('申請編號格式錯誤');
  const lock=LockService.getScriptLock();lock.waitLock(30000);
  try{return reviewChangeRequestLocked_(requestId,decision,note,adminEmail);}
  finally{lock.releaseLock();}
}
function reviewChangeRequestLocked_(requestId,decision,note,adminEmail){
    const cs=changeSheet_(),last=cs.getLastRow();
    if(last<2)throw new Error('找不到申請');
    const cell=cs.getRange(2,1,last-1,1).createTextFinder(requestId).matchEntireCell(true).findNext();
    if(!cell)throw new Error('找不到申請');
    const row=cell.getRow(),r=cs.getRange(row,1,1,CHANGE_HEADERS.length).getValues()[0];
    if(String(r[8])!=='待審核')throw new Error('此申請已經處理');
    const idx=findIndex_(r[1]);
    if(!idx)throw new Error('回報索引遺失');
    if(Number(idx.values[5])!==Number(r[3]))throw new Error('原始資料已變更，請重新核對申請');
    const report=findReport_(String(idx.values[1]),String(r[1]));
    if(!report)throw new Error('原始回報不見了');
    const previousSnapshot=JSON.parse(String(r[4]));
    const photoUrls=JSON.parse(String(r[7]||'[]'));
    if(!Array.isArray(photoUrls)||photoUrls.length>CONFIG.MAX_FILES||
      photoUrls.some(url=>typeof url!=='string'||!/^https:\/\/drive\.google\.com\//.test(url)))
      throw new Error('修改申請的新照片資料不符合格式');
    if(TYPES[String(idx.values[1])].fields.some(key=>
      String(report.values[key]||'')!==String(previousSnapshot[key]||'')))
      throw new Error('原始資料已被其他人修改，請先核對，不能直接審核');
    const admin=adminEmail;
    const after=JSON.parse(JSON.stringify(report.values));
    const patches=JSON.parse(String(r[5]));
    if(decision==='approve'&&String(r[2])==='modify'){
      if(!Object.keys(patches).length&&!photoUrls.length)throw new Error('修改申請未包含欄位或照片');
      if(Object.keys(patches).length)validateChange_(String(idx.values[1]),report.values,patches);
      Object.assign(after,patches);
    }
    const stamp=new Date();
    // 先留下不可省略的審核軌跡，再修改原始工作表。
    auditSheet_().appendRow([stamp,decision,String(r[1]),requestId,admin,JSON.stringify(report.values),JSON.stringify(after),
      safeText_(note||'')+(photoUrls.length?'\n原照片：'+report.photos.join('\n')+'\n新照片：'+photoUrls.join('\n'):'')]);
    if(decision==='approve'&&String(r[2])==='modify'){
      const type=String(idx.values[1]),fields=TYPES[type].fields;
      if(Object.keys(patches).length){
        const write=fields.map(k=>(k==='count'||k==='session')?Number(after[k]):safeText_(after[k]));
        report.sheet.getRange(report.row,4,1,fields.length).setValues([write]);
      }
      if(photoUrls.length){
        // Atomic cell replacement; original Drive files are preserved for audit.
        report.sheet.getRange(report.row,headersFor_(type).length).setValue(photoUrls.join('\n'));
      }
    }
    const status=decision==='approve'&&String(r[2])==='cancel'?'已取消':String(idx.values[4]);
    idx.sheet.getRange(idx.row,5).setValue(status);
    idx.sheet.getRange(idx.row,6).setValue(Number(idx.values[5])+1);
    idx.sheet.getRange(idx.row,8).setValue(stamp);
    cs.getRange(row,9).setValue(decision==='approve'?'已核准':'已拒絕');
    cs.getRange(row,11,1,3).setValues([[stamp,admin,safeText_(note||'')]]);
    // Photo-only updates do not affect award totals; avoid unnecessary +/- events.
    if(decision==='approve'&&(String(r[2])==='cancel'||Object.keys(patches).length))
      awardApprovedChange_(String(r[1]),String(idx.values[1]),
        String(r[2]),report.values,after);
    markReportStatusSafely_(String(idx.values[1]),String(r[1]),status);
    return {ok:true,requestId,status:decision==='approve'?'已核准':'已拒絕'};
}

/**
 * 舊版回報沒有查詢密碼。此函式只能由 Apps Script 編輯者手動簽發，
 * 必須先由管理員確認申請人就是原回報人，再以安全管道交付一次性查詢憑證。
 * 不寫入原始成績工作表，不對外開放 API。
 */
function enrollLegacyReport(reportId){
  requireAdmin_();
  requireSecuritySetup_();
  if(!/^[a-f0-9-]{36}$/i.test(String(reportId)))throw new Error('回報編號格式錯誤');
  const lock=LockService.getScriptLock();lock.waitLock(30000);
  try{
    if(findIndex_(reportId))throw new Error('此回報已有查詢憑證，不可再次簽發');
    const matches=Object.keys(TYPES).filter(type=>findReport_(type,reportId));
    if(matches.length!==1)throw new Error('查無唯一對應的歷史回報');
    const secret=issueSecret_(),now=new Date();
    indexSheet_().appendRow([reportId,matches[0],secret.salt,secret.hash,'已回報',1,now,now]);
    return {id:reportId,lookupPassword:secret.password};
  }finally{lock.releaseLock();}
}

/**
 * ADMINISTRATOR ONLY. Never add these functions to doGet/doPost.
 * Uses Session.getEffectiveUser() plus ADMIN_EMAILS Script Property.
 * The admin editor must verify the requester independently before resetting credentials.
 * Query by UUID, not by name. Do not expose photo links to the public API.
 */
function adminLookupReport(reportId){
  const admin=requireAdmin_();
  requireSecuritySetup_();
  const id=String(reportId||'').trim();
  if(!/^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/i.test(id))
    throw new Error('請提供完整的回報 UUID');
  const index=findIndex_(id);
  // Older reports may not be enrolled yet. The admin can see them but cannot reset
  // until verification/enrollment, avoiding creating a secret for unknown people.
  const types=index?[String(index.values[1])]:Object.keys(TYPES);
  const matches=types.map(type=>({type,report:findReport_(type,id)})).filter(x=>x.report);
  if(matches.length!==1)throw new Error('找不到唯一的原始回報；請先核對各類工作表');
  const item=matches[0],info={
    id:id,type:item.type,sheet:item.report.sheet.getName(),
    status:index?String(index.values[4]):'舊版尚未建立查詢憑證',
    hasLookupCredentials:!!index,
    version:index?Number(index.values[5]):null,
    fields:item.report.values,photoCount:item.report.photos.length,
    pendingChange:index?pendingChange_(id):false
  };
  // Administrative access is logged. No password, salt or hash in log entries.
  auditSheet_().appendRow([new Date(),'admin_lookup',id,'',admin,'',JSON.stringify({
    type:info.type,status:info.status,photoCount:info.photoCount
  }),'管理員查詢回報']);
  return info;
}
/**
 * Identity verification is an out-of-band responsibility, not self-assertion.
 * Caller must supply a specific note recording how the requester was verified.
 * Password plaintext is returned ONCE, never written to Sheets or logs.
 * Existing reports and photos are preserved, previous password is invalidated.
 * Pending change requests remain pending but their version is unaffected.
 */
function resetLookupPassword(reportId,verificationNote){
  const admin=requireAdmin_();
  requireSecuritySetup_();
  const id=String(reportId||'').trim();
  const reason=String(verificationNote||'').trim();
  if(!/^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/i.test(id))
    throw new Error('請提供完整的回報 UUID');
  if(reason.length<12||reason.length>500)
    throw new Error('請填寫至少12字的身分核實記錄（確認方式、對象與原因），最多500字');
  const lock=LockService.getScriptLock();lock.waitLock(30000);
  try{
    let idx=findIndex_(id);
    const reportTypes=idx?[String(idx.values[1])]:Object.keys(TYPES);
    const matches=reportTypes.filter(type=>findReport_(type,id));
    if(matches.length!==1)throw new Error('找不到唯一的原始回報，停止重設');
    if(idx&&String(idx.values[4])==='已取消')throw new Error('已取消回報不可重設查詢密碼');
    const secret=issueSecret_();
    const now=new Date();
    const indexSh=indexSheet_();
    // Audit before modifying the credential to avoid unlogged rotations.
    // The audit record contains neither the new secret nor the old hash/salt.
    auditSheet_().appendRow([now,idx?'credential_reset':'legacy_credential_issue',
      id,'',admin,'',JSON.stringify({type:matches[0],version:idx?Number(idx.values[5]):1}),
      safeText_(reason)]);
    if(idx){
      // Update only salt and hash. Preserve status, creation timestamp and
      // report version so pending correction requests are not invalidated.
      indexSh.getRange(idx.row,3,1,2).setValues([[secret.salt,secret.hash]]);
      indexSh.getRange(idx.row,8).setValue(now);
    }else{
      indexSh.appendRow([id,matches[0],secret.salt,secret.hash,'已回報',1,now,now]);
    }
    return {id,lookupPassword:secret.password,
      message:'新密碼僅於本次執行結果顯示，原密碼已失效。請以安全方式交付經核實的回報者。'};
  }finally{lock.releaseLock();}
}
/**
 * 管理者視窗功能：只能從「與試算表綁定」的 Apps Script，
 * 在 Google 試算表上方「管理員工具」選單開啟。
 * 注意：直接在 Apps Script 編輯器按「執行」，不會有試算表 UI 可顯示。
 * 獨立型 Apps Script 專案無法使用 SpreadsheetApp.getUi()。
 */
/**
 * Admin-only, read-only snapshot of historical personal-class sessions.
 * Search by either mentor or student; optional class selection in Sheets filters.
 * Original sheets, photos, audit and award records are never modified.
 */
function adminSearchPersonalClassHistory(){
  requireAdmin_();
  const ui=SpreadsheetApp.getUi();
  const prompt=ui.prompt('查詢個人進階班歷史回報',
    '輸入成全者或班員姓名關鍵字（至少1字）。會查詢所有年度的個人進階班回報。',
    ui.ButtonSet.OK_CANCEL);
  if(prompt.getSelectedButton()!==ui.Button.OK)return;
  const search=prompt.getResponseText().trim();
  if(!search||search.length>120)throw new Error('請輸入1至120字的姓名關鍵字');
  const shIndex=indexSheet_(),statuses={};
  if(shIndex.getLastRow()>1)
    shIndex.getRange(2,1,shIndex.getLastRow()-1,5).getValues()
      .forEach(row=>{if(row[0])statuses[String(row[0])]=String(row[4]||'已回報');});
  const rows=[];
  for(const sh of reportSheets_('personalClass')){
    if(sh.getLastRow()<2)continue;
    ensureSchema_(sh,'personalClass');
    const values=sh.getRange(2,1,sh.getLastRow()-1,headersFor_('personalClass').length).getValues();
    values.forEach((r,i)=>{
      const id=String(r[0]||'').trim();if(!id)return;
      const p={};TYPES.personalClass.fields.forEach((key,j)=>p[key]=r[j+3]);
      if(!String(p.mentor||'').includes(search)&&!String(p.student||'').includes(search))return;
      rows.push([sh.getName(),i+2,p.country,p.unit,p.district,p.mentor,p.student,
        p.classType,personalClassDateKey_(p.eventDate),Number(p.session)||'',
        r[1],statuses[id]||'舊版無索引',id,String(r[r.length-1]||'')]);
    });
  }
  rows.sort((a,b)=>String(a[5]).localeCompare(String(b[5]),'zh-Hant')||
    String(a[6]).localeCompare(String(b[6]),'zh-Hant')||
    String(a[8]).localeCompare(String(b[8]))||Number(a[9])-Number(b[9]));
  const headers=['來源工作表','原始列號','國家','單位','區域','成全者','班員','班別',
    '上課日期','堂次','提交時間','狀態','回報編號','照片連結'];
  const ss=sheet_(),name='個人進階班歷史查詢';
  let output=ss.getSheetByName(name);
  if(!output)output=ss.insertSheet(name);
  if(output.getMaxColumns()<headers.length)
    output.insertColumnsAfter(output.getMaxColumns(),headers.length-output.getMaxColumns());
  const current=output.getRange(1,1,1,headers.length).getDisplayValues()[0];
  if(current.some(Boolean)&&current.some((x,i)=>x!==headers[i]))
    throw new Error('歷史查詢工作表表頭已更動，為避免覆寫已停止');
  if(output.getMaxRows()<rows.length+1)
    output.insertRowsAfter(output.getMaxRows(),rows.length+1-output.getMaxRows());
  if(output.getLastRow()>1)
    output.getRange(2,1,output.getLastRow()-1,headers.length).clearContent();
  output.getRange(1,1,1,headers.length).setValues([headers]).setFontWeight('bold')
    .setBackground('#dcece5');
  if(rows.length){
    output.getRange(2,1,rows.length,headers.length).setValues(rows);
    output.getRange(2,11,rows.length,1).setNumberFormat('yyyy/MM/dd HH:mm:ss');
  }
  output.setFrozenRows(1);
  ui.alert('歷史回報查詢完成','查詢「'+search+'」找到'+rows.length+
    '筆，上課日期、回報編號與照片已整理至「'+name+'」。要修正請使用該筆UUID的修改申請；照片更換須管理員審核。',
    ui.ButtonSet.OK);
  return {ok:true,count:rows.length};
}
function onOpen(e){
  SpreadsheetApp.getUi().createMenu('管理員工具')
    .addItem('查詢回報編號…','adminLookupSelected')
    .addItem('修正回報與審核時間顯示…','adminFormatReportTimes')
    .addItem('依姓名查個人進階班歷史堂次…','adminSearchPersonalClassHistory')
    .addItem('個人進階班歷史回報診斷…','adminDiagnosePersonalClassHistory')
    .addItem('個人進階班原始回報查詢…','adminSearchPersonalClassOriginalHistory')
    .addSubMenu(SpreadsheetApp.getUi().createMenu('個人進階班新增審核')
      .addItem('開啟新增待審核清單','adminOpenPersonalClassNewReview')
      .addItem('核准選取的回報…','adminApprovePersonalClassNewReview')
      .addItem('拒絕選取的回報…','adminRejectPersonalClassNewReview'))
    .addItem('重設回報查詢密碼…','resetLookupPasswordSelected')
    .addSeparator()
    .addItem('審核修改／取消申請…','adminReviewPending')
    .addItem('批次審核修改／取消申請…','adminOpenBatchReview')
    .addItem('管理員批次更正／取消回報…','adminOpenBatchDirect')
    .addSubMenu(SpreadsheetApp.getUi().createMenu('備用：試算表批次清單')
      .addItem('產生批次審核清單…','adminNativeBatchReview')
      .addItem('產生批次更正清單…','adminNativeBatchDirect')
      .addItem('全選目前批次清單可處理列','adminNativeBatchSelectAll')
      .addItem('取消全選目前批次清單','adminNativeBatchUnselectAll')
      .addItem('執行目前批次清單…','adminNativeBatchRun'))
    .addItem('同步原始回報狀態顏色…','adminSyncReportStatusColorsPrompt')
    .addItem('標記個人進階班重複日期…','adminSyncPersonalClassPriorityMarksPrompt')
    .addItem('產生個人進階班同日回報清冊…','adminBuildPersonalClassSameDayReviewPrompt')
    .addItem('將選取的同日核對組別標記已處理…','adminHideSelectedPersonalClassReviewGroup')
    .addItem('恢復已處理的同日核對組別…','adminRestorePersonalClassReviewGroup')
    .addItem('成績、索引與照片健檢…','adminIntegrityCheckPrompt')
    .addItem('建立／檢查回報項目開關…','adminInitializeReportGatePrompt')
    .addItem('清空測試成績（正式啟用前）…','adminResetTestDataPrompt')
    .addItem('公堂進階班新增堂次欄（先備份）…','adminMigratePublicClassSessionsPrompt')
    .addItem('將舊六張原始回報按年度歸檔…','adminMigrateRawByYearPrompt')
    .addItem('重新結算個人與區域成績…','adminRecalculateScoresPrompt')
    .addItem('領獎結算面板（按鈕）…','adminOpenAwardSettlementPanel')
    .addItem('直接結算領獎（授權異常時使用）…','adminSettleAwardsPrompt')
    .addItem('同步 PDF 正式獎項規則…','adminSyncOfficialAwardRulesPrompt')
    .addItem('登記已領獎（不可重領）…','adminRegisterAwardClaimPrompt')
    .addItem('重建領獎累計（修復用）…','adminRebuildAwardTotalsPrompt')
    .addItem('啟用每5分鐘自動結算…','adminInstallAutoSettlementPrompt')
    .addSeparator()
    .addItem('核發舊式區域密碼（選用）…','adminIssueRegionalAccessPrompt')
    .addItem('停用區域查詢密碼…','adminRevokeRegionalAccessPrompt')
    .addToUi();
}
/**
 * 管理員對話框：查看待審核的修改／取消申請，再決定核准或拒絕。
 * 僅能從已綁定試算表的「管理員工具」選單使用；公開 API 不提供審核操作。
 * onOpen 建立選單並不代表授權，查詢與核准時都會再次要求 ADMIN_EMAILS。
 */
function adminPendingRequests_(){
  requireAdmin_();
  const sh=changeSheet_(),last=sh.getLastRow();
  if(last<2)return [];
  return sh.getRange(2,1,last-1,CHANGE_HEADERS.length).getValues()
    .filter(row=>String(row[8])==='待審核')
    .map(row=>({
      requestId:String(row[0]),reportId:String(row[1]),
      type:String(row[2]),version:Number(row[3]),
      reason:String(row[6]),submittedAt:row[9] instanceof Date
        ?Utilities.formatDate(row[9],'Asia/Taipei','yyyy/MM/dd HH:mm:ss')
        :String(row[9])
    }));
}
function adminReviewDetails_(requestId){
  requireAdmin_();
  const id=String(requestId||'').trim();
  if(!/^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/i.test(id))
    throw new Error('申請編號格式錯誤');
  const sh=changeSheet_(),last=sh.getLastRow();
  if(last<2)throw new Error('沒有修改申請');
  const hit=sh.getRange(2,1,last-1,1).createTextFinder(id).matchEntireCell(true).findNext();
  if(!hit)throw new Error('查無此申請編號');
  const vals=sh.getRange(hit.getRow(),1,1,CHANGE_HEADERS.length).getValues()[0];
  if(String(vals[8])!=='待審核')throw new Error('這筆申請已經處理，請重新整理待審核清單');
  const idx=findIndex_(String(vals[1]));
  if(!idx)throw new Error('找不到原始回報索引');
  const type=String(idx.values[1]);
  const original=JSON.parse(String(vals[4])),patch=JSON.parse(String(vals[5]));
  const replacementUrls=JSON.parse(String(vals[7]||'[]'));
  if(!Array.isArray(replacementUrls)||replacementUrls.length>CONFIG.MAX_FILES)
    throw new Error('申請照片數量不合法');
  if(!original||typeof original!=='object'||!patch||typeof patch!=='object')
    throw new Error('申請資料格式錯誤');
  const current=findReport_(type,String(vals[1]));
  if(!current)throw new Error('找不到原始回報');
  const stale=Number(idx.values[5])!==Number(vals[3]) ||
    TYPES[type].fields.some(key=>String(current.values[key]||'')!==String(original[key]||''));
  const labelMap=Object.assign({},FIELD_HEADERS,TYPE_LABELS[type]||{});
  const changes=[];
  if(String(vals[2])==='modify'){
    Object.keys(patch).forEach(key=>{
      if(!TYPES[type].fields.includes(key))throw new Error('申請包含不合法的欄位，不能審核');
      changes.push((labelMap[key]||key)+'：'+String(original[key]||'')+'  →  '+String(patch[key]||''));
    });
    if(replacementUrls.length){
      changes.push('更換驗證照片：原有 '+current.photos.length+' 張 → 新上傳 '+replacementUrls.length+' 張');
      replacementUrls.forEach((url,i)=>changes.push('新照片'+(i+1)+'（供管理員核對）：'+url));
    }
  }else if(String(vals[2])==='cancel'){
    changes.push('申請取消整筆回報（原始紀錄保留，停止認列）');
  }else throw new Error('未知申請類型');
  return {
    requestId:id,reportId:String(vals[1]),
    type:String(vals[2]),sheet:current.sheet.getName(),
    reason:String(vals[6]),version:Number(vals[3]),
    changes:changes,stale:stale,
    currentSummary:TYPES[type].fields
      .map(key=>(labelMap[key]||key)+'：'+String(current.values[key]||''))
  };
}
function adminReviewPending(){
  requireAdmin_();
  const ui=SpreadsheetApp.getUi();
  try{
    const pending=adminPendingRequests_();
    if(!pending.length){
      ui.alert('目前沒有待審核申請','「修改申請」分頁目前沒有狀態為待審核的紀錄。',ui.ButtonSet.OK);
      return {ok:true,pending:0};
    }
    const ordered=pending.slice().sort((a,b)=>String(b.submittedAt).localeCompare(String(a.submittedAt)));
    const display=ordered.slice(0,15);
    const modifications=pending.filter(item=>item.type==='modify').length;
    const cancellations=pending.filter(item=>item.type==='cancel').length;
    const intro='待審核共 '+pending.length+' 筆（修改 '+modifications+'、取消 '+cancellations+'）。'+
      '\n以下列出最新 '+display.length+' 筆：\n\n'+
      display.map((item,i)=>(i+1)+'. '+(item.type==='cancel'?'取消':'修改')+
        '｜'+item.submittedAt+'\n申請編號：'+item.requestId+
        '\n回報編號：'+item.reportId).join('\n\n')+
      '\n\n輸入 1～'+display.length+' 可選擇以上申請；也可直接輸入任一待審核申請 UUID。';
    ui.alert('待審核申請清單',intro,ui.ButtonSet.OK);
    const response=ui.prompt('選擇要審核的申請','輸入清單序號（例如 1），或貼上完整申請 UUID：',ui.ButtonSet.OK_CANCEL);
    if(response.getSelectedButton()!==ui.Button.OK)return {ok:false,cancelled:true};
    const selected=response.getResponseText().trim();
    const choice=/^\d{1,2}$/.test(selected)?display[Number(selected)-1]:null;
    const id=choice?choice.requestId:selected;
    if(!pending.some(item=>item.requestId===id)){
      ui.alert('找不到待審核申請','請確認輸入的是清單中的申請編號，並重新操作。',ui.ButtonSet.OK);
      return {ok:false,error:'not_pending'};
    }
    const detail=adminReviewDetails_(id);
    const message=[
      '回報類別：'+detail.sheet,
      '回報編號：'+detail.reportId,
      '申請編號：'+detail.requestId,
      '申請類型：'+(detail.type==='cancel'?'取消回報':'修改資料'),
      '申請原因：'+detail.reason,
      '',
      '申請內容：',
      detail.changes.join('\n'),
      '',
      '目前資料（供核對）：',
      detail.currentSummary.join('\n'),
      '',
      detail.stale?'⚠ 原始資料／版本已變更，不能直接核准。':
        '請核對辦道簿、求道卡或出席表等證明後再決定。',
      '',
      '按「是」＝核准；按「否」＝拒絕；按「取消」＝不處理。'
    ].join('\n');
    const decision=ui.alert('審核申請：請仔細核對',message,ui.ButtonSet.YES_NO_CANCEL);
    if(decision!==ui.Button.YES&&decision!==ui.Button.NO)return {ok:false,cancelled:true};
    if(detail.stale){
      ui.alert('資料已變更','原始回報內容或版本已與申請當時不同。請先人工核對，這次不會更動成績。',ui.ButtonSet.OK);
      return {ok:false,stale:true};
    }
    const action=decision===ui.Button.YES?'approve':'reject';
    const noteResponse=ui.prompt(action==='approve'?'核准說明':'拒絕原因',
      '請輸入審核依據與處理說明（至少 4 字），確認後才會儲存：',
      ui.ButtonSet.OK_CANCEL);
    if(noteResponse.getSelectedButton()!==ui.Button.OK)return {ok:false,cancelled:true};
    const note=noteResponse.getResponseText().trim();
    if(note.length<4||note.length>500){
      ui.alert('審核說明不完整','請填寫 4～500 字的審核依據，這次未做任何修改。',ui.ButtonSet.OK);
      return {ok:false,error:'note'};
    }
    const confirm=ui.alert('最後確認',
      '申請：'+detail.requestId+'\n決定：'+(action==='approve'?'核准':'拒絕')+
      '\n說明：'+note+'\n\n執行後會留下稽核紀錄。確定繼續嗎？',
      ui.ButtonSet.YES_NO);
    if(confirm!==ui.Button.YES)return {ok:false,cancelled:true};
    const result=reviewChangeRequest(id,action,note);
    ui.alert('審核已完成','申請編號：'+id+'\n處理結果：'+
      (action==='approve'?'已核准':'已拒絕')+
      '\n請確認「修改申請」與「操作紀錄」分頁。',ui.ButtonSet.OK);
    return result;
  }catch(err){
    ui.alert('審核未完成','未確認成功，請檢查資料與操作紀錄後再處理。\n'+String(err.message||err),ui.ButtonSet.OK);
    throw err;
  }
}
function adminPromptId_(ui,title){
  const response=ui.prompt(title,'請輸入完整回報編號（UUID）：',ui.ButtonSet.OK_CANCEL);
  if(response.getSelectedButton()!==ui.Button.OK)return null;
  const id=response.getResponseText().trim();
  if(!/^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/i.test(id)){
    ui.alert('格式不正確','請輸入完整的回報編號，格式為 8-4-4-4-12。',ui.ButtonSet.OK);
    return null;
  }
  return id;
}
function adminLookupSelected(){
  requireAdmin_(); // 任何查詢前均須後端驗證管理員
  const ui=SpreadsheetApp.getUi();
  const id=adminPromptId_(ui,'管理員查詢回報');
  if(!id)return;
  try{
    const info=adminLookupReport(id);
    const labels={country:'國別',unit:'單位',district:'區域',guide:'引師姓名',
      reporterName:'回報人姓名',temple:'佛堂／公堂堂號',host:'壇主姓名',
      mentor:'成全者姓名',student:'班員姓名',classType:'進階班類別',
      eventDate:'日期',count:'人數',session:'上課次數'};
    const lines=['回報編號：'+info.id,'回報類別：'+info.sheet,
      '回報狀態：'+info.status,'照片張數：'+info.photoCount];
    Object.keys(info.fields).forEach(key=>{
      lines.push((labels[key]||key)+'：'+info.fields[key]);
    });
    ui.alert('查詢結果',lines.join('\n'),ui.ButtonSet.OK);
    return info;
  }catch(err){
    ui.alert('查詢失敗',String(err.message||err),ui.ButtonSet.OK);
    throw err;
  }
}
function resetLookupPasswordSelected(){
  requireAdmin_(); // 不經公開 doPost，且先檢查白名單
  const ui=SpreadsheetApp.getUi();
  const id=adminPromptId_(ui,'重設回報查詢密碼');
  if(!id)return;
  const reasonPrompt=ui.prompt('核實回報者身分',
    '請先以其他方式核實本人，再輸入至少 12 字的核實方式與重設原因（勿填敏感證件號碼）：',
    ui.ButtonSet.OK_CANCEL);
  if(reasonPrompt.getSelectedButton()!==ui.Button.OK)return;
  const reason=reasonPrompt.getResponseText().trim();
  if(reason.length<12||reason.length>500){
    ui.alert('核實紀錄不足','原因請填 12 至 500 字，未進行重設。',ui.ButtonSet.OK);
    return;
  }
  const confirmation=ui.alert('確認重設',
    '即將重設回報 '+id+' 的查詢密碼。原密碼會立即失效，原始成績及照片不會刪除。確認已核實本人？',
    ui.ButtonSet.YES_NO);
  if(confirmation!==ui.Button.YES)return;
  try{
    const result=resetLookupPassword(id,reason);
    // 只在受限的試算表管理介面顯示新密碼，不寫入執行記錄。
    // 請管理員立即安全交付；視窗關閉後無法取回原始密碼。
    ui.alert('密碼已重設（請立即保存）',
      '回報編號：'+result.id+'\n新查詢密碼：'+result.lookupPassword+
      '\n\n原密碼已失效。請透過安全管道交給經核實的回報者。關閉視窗後不能再次查看這組密碼。',
      ui.ButtonSet.OK);
    return {ok:true,id:result.id};
  }catch(err){
    ui.alert('重設失敗',String(err.message||err),ui.ButtonSet.OK);
    throw err;
  }
}




/**
 * 區域負責人專用檢視：每個檔案只包含指定「國別＋單位＋區域」。
 * 只讓 ADMIN_EMAILS 中的管理員產生／更新，並由管理員手動分享給該區域負責人（檢視者）。
 * 原始回報、照片網址、密碼雜湊、管理員操作紀錄絕不複製到檢視檔。
 */
const REGIONAL_VIEW_MARKER='BY2027_SINGLE_DISTRICT_V1';
const REGIONAL_SUMMARY_HEADERS=['國別','單位','區域','個人渡眾人數','家堂渡眾人數','公堂渡眾人數',
  '個人成全進階班－禮行達標班員（人）','個人成全進階班－義理達標班員（人）','個人成全進階班－仁德達標班員（人）',
  '公堂進階班－禮行（人）','公堂進階班－義理（人）','公堂進階班－仁德（人）',
  '成全安堂完成筆數','有效回報總筆數'];
const REGIONAL_DETAIL_HEADERS=['回報編號','送出時間','回報類別','國別','單位','區域','目前狀態','人數／達標數','進階班類別','上課次數','日期','引師姓名','回報人姓名','佛堂／公堂堂號','壇主姓名','成全者姓名','班員姓名','照片張數'];
function safeRegionCell_(x){
  const v=x instanceof Date?Utilities.formatDate(x,'Asia/Taipei','yyyy/MM/dd HH:mm:ss'):
    String(x===undefined||x===null?'':x);
  return /^[=+\-@\t\r]/.test(v)?"'"+v:v;
}
function regionKey_(country,unit,district){return JSON.stringify([country,unit,district]);}
// Authorized region identity is unit + district, independent of the reported country.
function sameAuthorizedDistrict_(allowed,unit,district){
  return allowed.some(x=>x.unit===unit&&x.district===district);
}
function uniqueAuthorizedDistricts_(allowed){
  const seen=new Set();
  return allowed.filter(x=>{
    const key=JSON.stringify([x.unit,x.district]);
    if(seen.has(key))return false;
    seen.add(key);return true;
  });
}
function validRegion_(country,unit,district){
  const c=String(country||'').trim(),u=String(unit||'').trim(),d=String(district||'').trim();
  if(!c||!u||!d||!getOptions_().options.some(o=>o.unit===u&&o.district===d))
    throw new Error('指定單位／區域不在選項設定中，停止建立報表');
  return {country:c,unit:u,district:d};
}
function regionViewRows_(country,unit,district){
  const target=validRegion_(country,unit,district);
  const ss=sheet_(),index=ss.getSheetByName('回報索引');
  const statusById={};
  if(index&&index.getLastRow()>1)
    index.getRange(2,1,index.getLastRow()-1,5).getValues().forEach(row=>{
      if(row[0])statusById[String(row[0])]=String(row[4]||'已回報');
    });
  const total=['各國',target.unit,target.district,0,0,0,0,0,0,0,0,0,0,0],details=[],personalClassEntries=[],publicClassEntries=[];
  Object.keys(TYPES).forEach(type=>{
    const spec=TYPES[type];
    reportSheets_(type).forEach(sh=>{
    if(sh.getLastRow()<2)return;
    const header=headersFor_(type),actual=sh.getRange(1,1,1,header.length).getDisplayValues()[0];
    const mismatches=header.map((expected,i)=>({expected,actual:String(actual[i]||''),column:i+1}))
      .filter(item=>item.expected!==item.actual);
    if(mismatches.length){
      const first=mismatches[0];
      throw new Error('工作表「'+sh.getName()+'」欄位格式不符；第'+first.column+
        '欄應為「'+first.expected+'」，目前為「'+first.actual+'」。後端版本：'+API_BUILD+
        '。為避免誤送資料已停止');
    }
    sh.getRange(2,1,sh.getLastRow()-1,header.length).getValues().forEach(row=>{
      if(!row[0])return;
      const p={};spec.fields.forEach((k,i)=>p[k]=row[i+3]);
      // Country is free text; access is confined to the configured unit + district.
      if(p.unit!==target.unit||p.district!==target.district)return;
      const id=String(row[0]),state=statusById[id]||'舊版未建立查詢憑證';
      const count=Number(p.count||0);
      const photoCount=spec.photo?String(row[row.length-1]||'').split('\n').filter(Boolean).length:0;
      details.push([
        id,row[1],sh.getName(),p.country,target.unit,target.district,state,
        spec.fields.includes('count')?count:'',
        p.classType||'',p.session||'',p.eventDate||'',p.guide||'',
        p.reporterName||'',p.temple||'',p.host||'',p.mentor||'',p.student||'',photoCount
      ].map(safeRegionCell_));
      if(state==='已取消')return;
      const metric={personal:3,family:4,public:5,temple:12}[type];
      if(type==='cleanTemple'){
        // Monthly cleaning evidence appears in details but is not a score metric.
      }else if(metric)total[metric]+=type==='temple'?1:count;
      else if(type==='personalClass')personalClassEntries.push({id,obj:p,submittedAt:row[1]});
      else if(type==='publicClass')publicClassEntries.push(p);
      else{
        const classIndex=CLASS_LEVELS.indexOf(String(p.classType||'').trim());
        if(classIndex<0)throw new Error('進階班類別不是禮行、義理或仁德，停止統計：'+id);
        total[9+classIndex]+=count;
      }
      total[13]++;
    });
    });
  });
  // 區域負責人查看的是同區公堂的有效累計人數，不能把重複回報相加。
  const maxByHall=maxQualifiedPublicClass_(publicClassEntries);
  Object.entries(maxByHall).forEach(([key,n])=>{
    const [,level]=JSON.parse(key);
    total[9+CLASS_LEVELS.indexOf(level)]+=n;
  });
  qualifiedPersonalClassCounts_(personalClassEntries).forEach(group=>{
    total[6+CLASS_LEVELS.indexOf(group.level)]++;
  });
  details.sort((a,b)=>String(a[1]).localeCompare(String(b[1])));
  return {target,summary:[total],details};
}
function districtViewIdKey_(country,unit,district){
  const data=Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256,regionKey_(country,unit,district));
  return 'DISTRICT_VIEW_'+data.map(v=>('0'+(v&255).toString(16)).slice(-2)).join('').slice(0,36);
}
function writeDistrictView_(view,tabName,header,rows){
  let sh=view.getSheetByName(tabName);if(!sh)sh=view.insertSheet(tabName);
  if(sh.getMaxColumns()<header.length)sh.insertColumnsAfter(sh.getMaxColumns(),header.length-sh.getMaxColumns());
  if(sh.getMaxRows()<rows.length+1)sh.insertRowsAfter(sh.getMaxRows(),rows.length+1-sh.getMaxRows());
  sh.getRange(1,1,sh.getMaxRows(),header.length).clearContent();
  sh.getRange(1,1,1,header.length).setValues([header]);
  if(rows.length)sh.getRange(2,1,rows.length,header.length).setValues(rows);
  sh.setFrozenRows(1);sh.getRange(1,1,1,header.length).setFontWeight('bold').setBackground('#e4f0e7');
  if(!sh.getFilter())sh.getRange(1,1,sh.getMaxRows(),header.length).createFilter();
}
function makeDistrictView_(country,unit,district){
  const admin=requireAdmin_(),data=regionViewRows_(country,unit,district);
  const key=districtViewIdKey_(country,unit,district);
  const props=PropertiesService.getScriptProperties();
  const lock=LockService.getScriptLock();lock.waitLock(30000);
  try{
    const existing=props.getProperty(key);
    let view;
    if(existing){
      view=SpreadsheetApp.openById(existing);
      const meta=view.getSheetByName('檢視說明');
      if(!meta||meta.getRange('A1').getDisplayValue()!==REGIONAL_VIEW_MARKER||
         meta.getRange('B1').getDisplayValue()!==regionKey_(country,unit,district))
        throw new Error('檢視表身分或區域不符，停止更新以免洩漏其他區域資料');
      // 每次更新前檢查檢視表只有已知分頁，防止留下先前非本區域資料。
      if(view.getSheets().some(sh=>!['檢視說明','區域彙整','回報明細'].includes(sh.getName())))
        throw new Error('檢視表存在非預期分頁，為保護資料已停止更新');
    }else{
      view=SpreadsheetApp.create('白陽慈航2027｜'+data.target.country+'｜'+data.target.unit+'｜'+data.target.district+'｜區域成績（唯讀分享）');
      const meta=view.getSheets()[0];meta.setName('檢視說明');
      meta.getRange('A1').setValue(REGIONAL_VIEW_MARKER);
      meta.getRange('B1').setValue(regionKey_(country,unit,district));
      meta.getRange('A2').setValue('此檔案僅供所列區域負責人檢視，請勿公開分享或授予編輯權限。');
      meta.getRange('A3').setValue('已取消回報保留在明細，但不計入區域彙整；照片檔案與密碼資料不會提供。');
      meta.getRange('A4').setValue('如需更新成績，請由管理員重新執行同步；本檔案不會自動更新。');
    }
    writeDistrictView_(view,'區域彙整',REGIONAL_SUMMARY_HEADERS,data.summary);
    writeDistrictView_(view,'回報明細',REGIONAL_DETAIL_HEADERS,data.details);
    view.getSheetByName('檢視說明').getRange('A5').setValue('資料更新時間：'+Utilities.formatDate(new Date(),'Asia/Taipei','yyyy/MM/dd HH:mm:ss'));
    if(!existing)props.setProperty(key,view.getId());
    auditSheet_().appendRow([new Date(),existing?'district_view_refresh':'district_view_create','','',admin,'',JSON.stringify({
      country,unit,district,rows:data.details.length
    }),'指定區域專用檢視表，權限需由管理員另行設定']);
    return {url:view.getUrl(),target:data.target,rows:data.details.length,isNew:!existing};
  }finally{lock.releaseLock();}
}
/** 由綁定的試算表「管理員工具」執行，逐項輸入國別、單位、區域。 */
function adminDistrictViewPrompt(){
  requireAdmin_();
  const ui=SpreadsheetApp.getUi();
  const inputs=[];
  for(const [label,desc] of [
    ['國別','請輸入選項設定中的完整國別（例如：台灣）'],
    ['單位','請輸入選項設定中的完整單位'],
    ['區域','請輸入選項設定中的完整區域（例如：中和001）']
  ]){
    const response=ui.prompt('建立／更新單一區域報表｜'+label,desc,ui.ButtonSet.OK_CANCEL);
    if(response.getSelectedButton()!==ui.Button.OK)return;
    inputs.push(response.getResponseText().trim());
  }
  let result;
  try{result=makeDistrictView_(inputs[0],inputs[1],inputs[2]);}
  catch(err){ui.alert('建立失敗',String(err.message||err),ui.ButtonSet.OK);throw err;}
  ui.alert('單一區域報表已準備完成',
    '範圍：'+inputs.join('／')+'\n回報筆數：'+result.rows+
    '\n\n請至執行記錄取得此檔案網址，並由管理員手動分享給該區域負責人（設為檢視者）。不要分享原始成績試算表。',
    ui.ButtonSet.OK);
  Logger.log('區域報表（請限該區域負責人檢視）：'+result.url);
  return result;
}


/**
 * 區域負責人前端查詢（V3）：同一組獨立查詢密碼可綁定多個指定區域。
 * 不能以公開 API 發密碼／更改權限；只有 ADMIN_EMAILS 的 Apps Script 管理員可核發。
 * 不使用原回報查詢密碼，不返回照片連結或其他區域資料。
 */
const REGIONAL_ACCESS_HEADERS=['憑證編號','查詢鹽值','查詢雜湊','允許區域JSON','狀態','建立時間','更新時間','核發管理員'];
function regionalAccessSheet_(){return managementSheet_('區域查詢授權',REGIONAL_ACCESS_HEADERS);}
function parseRegionalScope_(raw){
  if(!Array.isArray(raw)||!raw.length||raw.length>100)throw new Error('請指定1～100個區域');
  const seen=new Set(),regions=[];
  raw.forEach(item=>{
    if(!item||typeof item!=='object')throw new Error('區域格式不符');
    const country=String(item.country||'').trim(),unit=String(item.unit||'').trim(),
      district=String(item.district||'').trim();
    const key=regionKey_(country,unit,district);
    if(!seen.has(key)){
      regions.push(validRegion_(country,unit,district));
      seen.add(key);
    }
  });
  return regions;
}
function regionalSecret_(){
  const password=Utilities.getUuid().replace(/-/g,'')+Utilities.getUuid().replace(/-/g,'');
  const salt=Utilities.getUuid()+Utilities.getUuid();
  return {password,salt,hash:digest_(password,salt)};
}
function adminIssueRegionalAccess_(areas){
  const actor=requireAdmin_();requireSecuritySetup_();
  const regions=parseRegionalScope_(areas);
  const lock=LockService.getScriptLock();lock.waitLock(30000);
  try{
    const sh=regionalAccessSheet_(),secret=regionalSecret_(),id=Utilities.getUuid(),now=new Date();
    sh.appendRow([id,secret.salt,secret.hash,JSON.stringify(regions),'有效',now,now,actor]);
    auditSheet_().appendRow([now,'regional_access_issue','',id,actor,'',
      JSON.stringify({regions:regions.length}), '核發指定區域負責人唯讀密碼']);
    return {id,password:secret.password,regions};
  }finally{lock.releaseLock();}
}
function adminRevokeRegionalAccess_(credentialId){
  const actor=requireAdmin_();const id=String(credentialId||'').trim();
  if(!/^[0-9a-f-]{36}$/i.test(id))throw new Error('憑證編號格式不正確');
  const lock=LockService.getScriptLock();lock.waitLock(30000);
  try{
    const sh=regionalAccessSheet_(),end=sh.getLastRow();
    if(end<2)throw new Error('沒有授權紀錄');
    const hit=sh.getRange(2,1,end-1,1).createTextFinder(id).matchEntireCell(true).findNext();
    if(!hit)throw new Error('查無授權憑證');
    sh.getRange(hit.getRow(),5).setValue('停用');
    sh.getRange(hit.getRow(),7).setValue(new Date());
    auditSheet_().appendRow([new Date(),'regional_access_revoke','',id,actor,'','','停用區域查詢密碼']);
    return {ok:true,id};
  }finally{lock.releaseLock();}
}
function adminIssueRegionalAccessPrompt(){
  requireAdmin_();
  const ui=SpreadsheetApp.getUi();
  const p=ui.prompt('核發區域負責人查詢密碼',
    '請輸入要授權的區域，每行一個，格式為：國別/單位/區域\n例如：台灣/中和/中和001\n可輸入多行以授權同一位負責人查看多個區域。',
    ui.ButtonSet.OK_CANCEL);
  if(p.getSelectedButton()!==ui.Button.OK)return;
  const lines=p.getResponseText().split(/\r?\n/).map(x=>x.trim()).filter(Boolean);
  let regions;
  try{
    regions=parseRegionalScope_(lines.map(line=>{
      const parts=line.split('/').map(x=>x.trim());
      if(parts.length!==3)throw new Error('每行必須是 國別/單位/區域');
      return {country:parts[0],unit:parts[1],district:parts[2]};
    }));
  }catch(err){ui.alert('授權區域錯誤',String(err.message||err),ui.ButtonSet.OK);return;}
  const confirm=ui.alert('確認核發',
    '確定允許此查詢密碼查看以下 '+regions.length+' 個區域？\n'+
    regions.map(x=>[x.country,x.unit,x.district].join('／')).join('\n')+
    '\n\n密碼請私下交付負責人，勿張貼於群組。',ui.ButtonSet.YES_NO);
  if(confirm!==ui.Button.YES)return;
  const result=adminIssueRegionalAccess_(regions);
  ui.alert('區域查詢密碼（請立即保存）',
    '授權編號：'+result.id+'\n查詢密碼：'+result.password+
    '\n\n請立即複製並私下交付區域負責人。關閉後無法找回原密碼；如需停用請記下授權編號。',
    ui.ButtonSet.OK);
  return {ok:true,id:result.id};
}
function adminRevokeRegionalAccessPrompt(){
  requireAdmin_();const ui=SpreadsheetApp.getUi();
  const p=ui.prompt('停用區域查詢密碼','請輸入當初核發的授權編號（不是回報編號）：',ui.ButtonSet.OK_CANCEL);
  if(p.getSelectedButton()!==ui.Button.OK)return;
  const yes=ui.alert('確認停用','停用後該查詢密碼將無法再查看區域資料，確定？',ui.ButtonSet.YES_NO);
  if(yes!==ui.Button.YES)return;
  const result=adminRevokeRegionalAccess_(p.getResponseText().trim());
  ui.alert('已停用','授權編號：'+result.id,ui.ButtonSet.OK);
}
/**
 * 「選項設定」D 欄：區域查詢密碼（手動 KEY）。
 * A~C 欄原樣保留。D 欄只在伺服器讀取，永遠不回傳到公開選項 API。
 * 同一密碼出現在多列，即代表可以查看那幾列對應的所有區域。
 * 明文 D 欄有讀取風險：原始試算表務必只供授權管理員存取。
 */
function optionPasswordRegions_(password){
  const sh=sheet_().getSheetByName('選項設定');
  if(!sh||sh.getLastRow()<2||sh.getLastColumn()<4)return [];
  // 相容現有工作表的「密碼」標題，也支援完整的「區域查詢密碼」。
  const passwordHeader=String(sh.getRange('D1').getDisplayValue()||'').trim();
  if(!['區域查詢密碼','密碼'].includes(passwordHeader))return [];
  // A~D 範圍，只由伺服器讀取。
  const records=sh.getRange(2,1,sh.getLastRow()-1,4).getDisplayValues();
  const regions=[],seen={};
  const requested=digest_(password,'regional-manual-option');
  records.forEach(row=>{
    // 同一區域可在 D 欄填寫多組密碼，以換行、半形／全形逗號或分號分隔。
    // 維持舊版單一密碼格式相容；精確比對完整密碼，不能只比對部分字串。
    const passwords=String(row[3]||'').split(/[\r\n,，;；]+/)
      .map(value=>value.trim()).filter(Boolean);
    if(passwords.length>20)throw new Error('同一區域最多可設定20組查詢密碼');
    const matched=passwords.some(stored=>{
      if(stored.length<6||stored.length>128||stored[0]==='=')return false;
      return safeEquals_(requested,digest_(stored,'regional-manual-option'));
    });
    if(!matched)return;
    const country=String(row[0]||'').trim()||'各國',unit=String(row[1]||'').trim(),
      district=String(row[2]||'').trim();
    // Country is optional in settings. Never reject a valid B+C area because A is blank.
    if(!unit||!district)return;
    const key=JSON.stringify([unit,district]);
    if(!seen[key]){seen[key]=true;regions.push({country,unit,district});}
  });
  if(regions.length>100)throw new Error('此密碼對應超過100個區域，請聯絡管理員');
  return regions;
}
/**
 * Best-effort shared failed-authentication guard in addition to per-password throttling.
 * GAS web apps do not reliably expose a trusted caller IP; this global limiter may
 * temporarily block legitimate users during an attack. Never log entered passwords.
 * Cache increment is not atomic, so deploy-time quotas/network throttling are still needed.
 */
function regionalFailedThrottle_(){
  const cache=CacheService.getScriptCache();
  const key='region_invalid_global_15min';
  if(Number(cache.get(key)||0)>=80)throw new Error('區域查詢暫時繁忙，請15分鐘後再試或聯絡管理員');
}
function recordRegionalFailure_(){
  const cache=CacheService.getScriptCache(),key='region_invalid_global_15min';
  cache.put(key,String(Math.min(1000,Number(cache.get(key)||0)+1)),900);
}
function regionalAllowed_(passwordInput){
  requireSecuritySetup_();
  const password=String(passwordInput||'').trim();
  // 相容舊版核發的64位密碼，以及選項設定D欄可手動輸入的6～128字密碼。
  if(password.length<6||password.length>128)throw new Error('查詢密碼錯誤');
  regionalFailedThrottle_();
  const cache=CacheService.getScriptCache();
  // 限制同一錯誤密碼的重複嘗試；不把原始密碼放進快取鍵。
  const cacheKey='regional_fail_'+digest_(password,'region-attempt').slice(0,40);
  if(Number(cache.get(cacheKey)||0)>=8)throw new Error('嘗試次數過多，請稍後再試');
  // 優先使用「選項設定」D欄的手動密碼；不從前端讀取任何授權範圍。
  const optionRegions=optionPasswordRegions_(password);
  let allowed=optionRegions;
  // 保留舊版管理員核發的密碼，避免既有憑證升級後失效。
  if(!allowed.length){
    const sh=sheet_().getSheetByName('區域查詢授權');
    if(sh&&sh.getLastRow()>1&&/^[a-f0-9]{64}$/i.test(password)){
      const rows=sh.getRange(2,1,sh.getLastRow()-1,REGIONAL_ACCESS_HEADERS.length).getValues();
      for(const row of rows){
        if(String(row[4])!=='有效')continue;
        if(safeEquals_(digest_(password,String(row[1])),String(row[2]))){
          allowed=parseRegionalScope_(JSON.parse(String(row[3])));break;
        }
      }
    }
  }
  if(!allowed.length){
    recordRegionalFailure_();
    cache.put(cacheKey,String(Number(cache.get(cacheKey)||0)+1),900);
    throw new Error('查詢密碼錯誤或已停用');
  }
  cache.remove(cacheKey);
  return allowed;
}
function regionalLookup_(payload){
  const allowed=regionalAllowed_(payload.regionalPassword);
  const results=uniqueAuthorizedDistricts_(allowed).map(x=>regionViewRows_(x.country,x.unit,x.district));
  const details=[],summary=[];
  results.forEach(x=>{
    summary.push(x.summary[0]);x.details.forEach(row=>details.push(row));
  });
  return {ok:true,regions:allowed,summaryHeaders:REGIONAL_SUMMARY_HEADERS,
    detailHeaders:REGIONAL_DETAIL_HEADERS,summary,details,updatedAt:new Date().toISOString()};
}


/**
 * 區域負責人先經密碼授權，再取回單筆目前欄位供編輯。
 * 不可由前端傳來的區域或類別自行提升權限。
 */
/**
 * 取得唯一原始回報。舊版回報可能尚未有「回報索引」，
 * 仍必須先找到唯一存在的紀錄，才能讓區域負責人申請更正。
 * 使用前須先以區域密碼驗證，並於返回前比對原始區域。
 */
function regionalReportSource_(id,idx){
  const types=idx?[String(idx.values[1])]:Object.keys(TYPES);
  if(types.some(type=>!TYPES[type]))throw new Error('回報索引類別有誤，請管理員核對');
  const matches=[];
  types.forEach(type=>{
    // 不建立不存在的原始分頁；只讀取有紀錄的工作表。
    if(!reportSheets_(type).length)return;
    const report=findReport_(type,id);
    if(report)matches.push({type,report});
  });
  if(matches.length!==1)throw new Error('找不到唯一對應的原始回報，請管理員核對');
  return matches[0];
}
function regionalReport_(p){
  const allowed=regionalAllowed_(p.regionalPassword);
  const id=String(p.id||'').trim();
  if(!/^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/i.test(id))
    throw new Error('回報編號格式不正確');
  const idx=findIndex_(id);
  const source=regionalReportSource_(id,idx);
  const f=source.report.values;
  if(!sameAuthorizedDistrict_(allowed,f.unit,f.district))
    throw new Error('此回報不在授權區域內');
  return {ok:true,id,type:source.type,version:idx?Number(idx.values[5]):0,
    status:idx?String(idx.values[4]):'已回報',
    fields:f,photoCount:source.report.photos.length,hasPendingRequest:pendingChange_(id),
    legacyWithoutIndex:!idx};
}
/**
 * 區域負責人只可申請修改自己目前授權區域內的既有回報文字資料。
 * 不可修改 country/unit/district：跨區調整必須聯絡管理員處理。
 * 與個別回報修改走相同的「修改申請」審核工作表。
 */
function regionalChangeRequest_(p){
  const allowed=regionalAllowed_(p.regionalPassword);
  const id=String(p.id||'').trim();
  if(!/^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/i.test(id))
    throw new Error('回報編號格式不正確');
  const changeType=String(p.changeType||'modify');
  if(!['modify','cancel'].includes(changeType))throw new Error('申請類型無效');
  const patch=changeType==='cancel'?{}:p.changes;
  const files=p.files===undefined?[]:p.files;
  if(!Array.isArray(files)||files.length>CONFIG.MAX_FILES)
    throw new Error('新照片最多5張，請重新選擇');
  if(files.length&&changeType!=='modify')throw new Error('取消回報不可同時更換照片');
  if(changeType==='modify'){
    if(!patch||typeof patch!=='object'||Array.isArray(patch)||
       (!Object.keys(patch).length&&!files.length))
      throw new Error('請至少修改一個欄位或重新上傳照片');
    if(Object.keys(patch).some(k=>['country','unit','district'].includes(k)))
      throw new Error('區域負責人無法跨區修改國別、單位或區域，請聯絡管理員');
    files.forEach(file=>{
      if(!file||!['image/jpeg','image/png','image/webp','image/heic','image/heif'].includes(file.mimeType)||
        typeof file.data!=='string'||!file.data.length||
        file.data.length>Math.ceil(CONFIG.MAX_FILE_BYTES*4/3)+100)
        throw new Error('新照片格式不符或超過單張5MB');
    });
  }
  const reason=String(p.reason||'').trim();
  if(reason.length<4||reason.length>500)throw new Error('請填寫4至500字的修改或取消原因');
  const lock=LockService.getScriptLock();lock.waitLock(30000);
  try{
    // 在持鎖的寫入階段重新讀取 D 欄密碼與授權範圍，避免管理員剛撤銷權限。
    const latestAllowed=regionalAllowed_(p.regionalPassword);
    let idx=findIndex_(id);
    if(idx&&String(idx.values[4])==='已取消')throw new Error('已取消的回報不可提出修改申請');
    if(Number(p.version)!==(idx?Number(idx.values[5]):0))
      throw new Error('回報資料已更新，請重新查詢');
    if(pendingChange_(id))throw new Error('已有待審核申請，請等管理員處理');
    const source=regionalReportSource_(id,idx);
    const type=source.type,report=source.report,f=report.values;
    if(!sameAuthorizedDistrict_(latestAllowed,f.unit,f.district))
      throw new Error('此回報已不在密碼授權範圍');
    if(changeType==='modify'){
      if(Object.keys(patch).length)validateChange_(type,f,patch);
      if(!files.length&&Object.keys(patch).every(k=>String(patch[k])===String(f[k])))
        throw new Error('修改內容與原始資料相同');
      if(files.length&&!TYPES[type].photo)throw new Error('此回報類別不支援照片');
    }
    // 只有真正提交有效申請，才補建缺少的回報索引。
    // 隨機密碼不向區域負責人顯示，也不寫入日誌；以後如需個別查詢，
    // 應由管理員核實原回報者後再安全重設其專屬查詢密碼。
    if(!idx){
      const secret=issueSecret_(),now=new Date();
      auditSheet_().appendRow([now,'regional_legacy_index',id,'','系統','',
        JSON.stringify({type,location:[f.country,f.unit,f.district]}),
        '區域負責人提出修改或取消申請，為既有回報補建索引，不更動原始成績']);
      indexSheet_().appendRow([id,type,secret.salt,secret.hash,'已回報',1,now,now]);
      idx=findIndex_(id);
      if(!idx)throw new Error('建立回報索引失敗，請管理員核對，勿重複送出');
    }
    const requestId=Utilities.getUuid(),created=[];
    try{
      // Upload replacement files into Drive only after permission/version checks.
      // New links remain pending until an admin approves the request.
      const replacementUrls=files.length?storePhotos_(files,id+'_'+requestId,created):[];
      changeSheet_().appendRow([requestId,id,changeType,Number(idx.values[5]),JSON.stringify(f),
        JSON.stringify(patch),safeText_('[區域負責人'+(changeType==='cancel'?'取消':'修改')+'申請] '+reason),
        JSON.stringify(replacementUrls),'待審核',new Date(),'','','']);
      markReportStatusSafely_(type,id,'待審核',changeType==='cancel'?'取消':'修改');
      return {ok:true,requestId,status:'待審核',pendingPhotos:replacementUrls.length};
    }catch(err){
      created.forEach(file=>{try{file.setTrashed(true);}catch(ignore){}});
      throw err;
    }
  }finally{lock.releaseLock();}
}


/**
 * Show change-request statuses only for records that STILL belong to password-
 * authorized districts. No original/modified JSON, photos, password hashes or
 * admin-only audit data is returned.
 */
function regionalRequests_(payload){
  const allowed=regionalAllowed_(payload.regionalPassword);
  const allowedIds={};
  uniqueAuthorizedDistricts_(allowed).forEach(area=>regionViewRows_(area.country,area.unit,area.district)
    .details.forEach(row=>{allowedIds[String(row[0])]=true;}));
  const sh=sheet_().getSheetByName('修改申請');
  if(!sh||sh.getLastRow()<2)return {ok:true,requests:[],total:0};
  const rows=sh.getRange(2,1,sh.getLastRow()-1,CHANGE_HEADERS.length).getValues();
  const matched=rows.filter(row=>allowedIds[String(row[1])])
    .map(row=>({
      requestId:String(row[0]),reportId:String(row[1]),
      changeType:String(row[2]),reason:String(row[6]),
      status:String(row[8]),
      submittedAt:row[9] instanceof Date
        ?Utilities.formatDate(row[9],'Asia/Taipei','yyyy/MM/dd HH:mm:ss'):String(row[9]),
      handledAt:row[10] instanceof Date
        ?Utilities.formatDate(row[10],'Asia/Taipei','yyyy/MM/dd HH:mm:ss'):String(row[10]||''),
      reviewNote:String(row[12]||'')
    })).reverse();
  return {ok:true,requests:matched.slice(0,200),total:matched.length,truncated:matched.length>200};
}
/**
 * Read-only administrator health scan. Does not create indices, touch photos,
 * change permissions, or overwrite existing data. Photo URL existence check
 * is deliberately opt-in and limited to avoid expensive Drive calls.
 */
function auditReportIntegrity(includeDriveChecks){
  requireAdmin_();
  const ss=sheet_(),issues=[],ids={},summary={reports:0,indexed:0,photos:0,
    missingIndex:0,orphanIndex:0,duplicateId:0,missingPhotos:0,
    malformedPhotoLinks:0,missingDriveFiles:0,driveFilesChecked:0};
  const add=(kind,id,detail)=>{if(issues.length<150)issues.push({kind,id,detail});};
  const index=ss.getSheetByName('回報索引'),indexRows=index&&index.getLastRow()>1
    ?index.getRange(2,1,index.getLastRow()-1,INDEX_HEADERS.length).getValues():[];
  const indexIds={};
  indexRows.forEach(row=>{if(!row[0])return;summary.indexed++;const id=String(row[0]);
    if(indexIds[id]){summary.duplicateId++;add('重複索引',id,'回報索引有重複編號');}
    indexIds[id]={type:String(row[1]),status:String(row[4])};
  });
  Object.keys(TYPES).forEach(type=>{
    const spec=TYPES[type];
    reportSheets_(type).forEach(sh=>{
    if(sh.getLastRow()<2)return;
    const expected=headersFor_(type);
    const cols=sh.getRange(1,1,1,expected.length).getDisplayValues()[0];
    if(expected.some((x,i)=>x!==cols[i])){
      add('欄位格式',type,'該工作表的欄名與目前程式不一致，跳過內容檢查');return;
    }
    sh.getRange(2,1,sh.getLastRow()-1,expected.length).getValues().forEach(row=>{
      if(!row[0])return;
      summary.reports++;
      const id=String(row[0]);
      if(ids[id]){summary.duplicateId++;add('重複回報編號',id,'不同回報紀錄使用相同編號');}
      ids[id]=type;
      if(!indexIds[id]){summary.missingIndex++;add('缺少索引',id,spec.sheet);}
      else if(indexIds[id].type!==type)add('索引類別不一致',id,'索引與原始分頁類別不同');
      if(!spec.photo)return;
      const links=String(row[row.length-1]||'').split('\n').filter(Boolean);
      summary.photos+=links.length;
      if(spec.photoRequired!==false&&!links.length){
        summary.missingPhotos++;add('缺少照片連結',id,spec.sheet);
      }
      links.forEach(link=>{
        const match=/^https:\/\/drive\.google\.com\/(?:file\/d\/|open\?id=)([-\w]+)/.exec(link);
        if(!match){summary.malformedPhotoLinks++;add('照片連結格式',id,'照片連結格式不符');return;}
        if(includeDriveChecks&&summary.driveFilesChecked<50){
          summary.driveFilesChecked++;
          try{if(DriveApp.getFileById(match[1]).isTrashed()){
            summary.missingDriveFiles++;add('照片已移至垃圾桶',id,'請由管理員人工核對');
          }}catch(e){
            summary.missingDriveFiles++;add('照片存取異常',id,'檔案不存在或目前執行帳號無存取權');
          }
        }
      });
    });
    });
  });
  Object.keys(indexIds).forEach(id=>{
    if(!ids[id]){summary.orphanIndex++;add('孤立索引',id,'索引存在，但六類原始回報均找不到');}
  });
  const result={ok:true,checkedAt:Utilities.formatDate(new Date(),'Asia/Taipei','yyyy/MM/dd HH:mm:ss'),
    summary,issues,truncated:issues.length>=150};
  Logger.log(JSON.stringify(result));
  return result;
}
function adminIntegrityCheckPrompt(){
  requireAdmin_();
  const ui=SpreadsheetApp.getUi();
  const confirm=ui.alert('成績資料健檢（唯讀）',
    '檢查六類回報、回報索引及照片連結格式。不會修改任何成績或照片。\n按「是」額外抽查前50個照片檔案是否存在（須Drive讀取權限）；按「否」只檢查資料表。',
    ui.ButtonSet.YES_NO_CANCEL);
  if(confirm!==ui.Button.YES&&confirm!==ui.Button.NO)return;
  const result=auditReportIntegrity(confirm===ui.Button.YES);
  const x=result.summary;
  ui.alert('健檢結果',
    '回報筆數：'+x.reports+'\n索引筆數：'+x.indexed+'\n缺少索引：'+x.missingIndex+
    '\n孤立索引：'+x.orphanIndex+'\n重複編號：'+x.duplicateId+
    '\n缺少照片連結：'+x.missingPhotos+'\n異常照片網址：'+x.malformedPhotoLinks+
    '\n抽查照片：'+x.driveFilesChecked+'\n照片存取異常：'+x.missingDriveFiles+
    '\n\n詳細問題已輸出至 Apps Script 執行記錄（最多150筆），未修改原始資料。',
    ui.ButtonSet.OK);
  return result;
}


/**
 * Pre-launch destructive reset, NOT a test-record detector.
 * Only use when ALL current report/score rows are acknowledged as test data.
 * Never resets option settings, passwords, access grants, award rules,
 * administrator audit logs, or permanent awarded/claimed history.
 * A full spreadsheet snapshot is copied BEFORE clearing anything.
 */
const TEST_RESET_DERIVED_SHEETS_=[
  '個人成績結算','公堂成績結算','公堂總成績結算','區域成績結算',
  '領獎累計','領獎結算游標','領獎異動紀錄',
  '領獎個人班出席索引','領獎整潔回報索引','莊嚴淨土回報核對','領獎區',
  '領獎上議題','領獎頒獎',
  '領獎紀錄'
];
function testResetTargets_(ss){
  const wanted={};
  Object.keys(TYPES).forEach(type=>reportSheets_(type).forEach(sh=>{wanted[sh.getSheetId()]=sh;}));
  ['回報索引','修改申請'].concat(TEST_RESET_DERIVED_SHEETS_).forEach(name=>{
    const sh=ss.getSheetByName(name);
    if(sh)wanted[sh.getSheetId()]=sh;
  });
  return Object.keys(wanted).map(key=>wanted[key]);
}
function previewTestDataReset(){
  requireAdmin_();
  const ss=sheet_(),claim=ss.getSheetByName('領獎紀錄');
  const claimRows=claim?Math.max(0,claim.getLastRow()-1):0;
  const targets=testResetTargets_(ss);
  const sheets=targets.map(sh=>({name:sh.getName(),rows:Math.max(0,sh.getLastRow()-1)}));
  return {ok:true,existingClaims:claimRows,sheets,
    // Guard against rows being added between the warning dialog and final confirmation.
    snapshot:JSON.stringify(sheets),
    totalRows:sheets.reduce((n,row)=>n+row.rows,0)};
}
function resetTestDataBeforeLaunch(confirmation,expectedSnapshot){
  const admin=requireAdmin_();
  if(String(confirmation||'')!=='確認清空全部測試成績')
    throw new Error('確認文字不正確，未清空任何資料');
  const lock=LockService.getScriptLock();lock.waitLock(30000);
  try{
    const ss=sheet_();
    // Verify every target before starting the backup or any deletion.
    const targets=testResetTargets_(ss);
    const currentSnapshot=JSON.stringify(targets.map(sh=>({
      name:sh.getName(),rows:Math.max(0,sh.getLastRow()-1)
    })));
    if(!expectedSnapshot||currentSnapshot!==String(expectedSnapshot))
      throw new Error('確認期間回報資料或工作表數量發生變更，已取消清空。請重新開啟選單預覽');
    const expected={};
    Object.keys(TYPES).forEach(type=>reportSheets_(type).forEach(sh=>{
      expected[sh.getSheetId()]=headersFor_(type);
    }));
    expected[ss.getSheetByName('回報索引')?.getSheetId()||'-index-']=INDEX_HEADERS;
    expected[ss.getSheetByName('修改申請')?.getSheetId()||'-change-']=CHANGE_HEADERS;
    expected[ss.getSheetByName('領獎累計')?.getSheetId()||'-totals-']=AWARD_TOTAL_HEADERS;
    expected[ss.getSheetByName('領獎結算游標')?.getSheetId()||'-cursor-']=AWARD_CURSOR_HEADERS;
    expected[ss.getSheetByName('領獎異動紀錄')?.getSheetId()||'-event-']=AWARD_EVENT_HEADERS;
    expected[ss.getSheetByName('領獎個人班出席索引')?.getSheetId()||'-class-']=AWARD_CLASS_HEADERS;
    expected[ss.getSheetByName('領獎整潔回報索引')?.getSheetId()||'-clean-']=AWARD_CLEAN_HEADERS;
    expected[ss.getSheetByName('莊嚴淨土回報核對')?.getSheetId()||'-clean-check-']=AWARD_CLEAN_CHECK_HEADERS;
    expected[ss.getSheetByName('領獎區')?.getSheetId()||'-award-view-']=AWARD_VIEW_HEADERS;
    expected[ss.getSheetByName('領獎上議題')?.getSheetId()||'-award-agenda-']=AWARD_AGENDA_HEADERS;
    expected[ss.getSheetByName('領獎頒獎')?.getSheetId()||'-award-ceremony-']=AWARD_CEREMONY_HEADERS;
    expected[ss.getSheetByName('領獎紀錄')?.getSheetId()||'-claims-']=AWARD_CLAIM_HEADERS;
    expected[ss.getSheetByName('個人成績結算')?.getSheetId()||'-personal-']=SETTLEMENT_PERSON_HEADERS;
    expected[ss.getSheetByName('公堂成績結算')?.getSheetId()||'-public-']=SETTLEMENT_PUBLIC_HEADERS;
    expected[ss.getSheetByName('公堂總成績結算')?.getSheetId()||'-hall-']=SETTLEMENT_HALL_HEADERS;
    expected[ss.getSheetByName('區域成績結算')?.getSheetId()||'-region-']=SETTLEMENT_REGION_HEADERS;
    targets.forEach(sh=>{
      const names=expected[sh.getSheetId()];
      if(!names)throw new Error('重置清單內存在未辨識工作表：'+sh.getName());
      if(sh.getLastRow()<1)return;
      const observed=sh.getRange(1,1,1,names.length).getDisplayValues()[0];
      if(names.some((name,i)=>name!==observed[i]))
        throw new Error('「'+sh.getName()+'」表頭與程式不符，已取消清空以保護資料');
    });
    const stamp=Utilities.formatDate(new Date(),'Asia/Taipei','yyyyMMdd_HHmmss');
    // A separate full-file backup safeguards even hidden legacy tabs and photos URLs.
    const backup=DriveApp.getFileById(ss.getId()).makeCopy('備份_清空測試成績前_'+stamp+'_'+ss.getName());
    const backupUrl='https://docs.google.com/spreadsheets/d/'+backup.getId()+'/edit';
    const cleared=[];
    try{
      targets.forEach(sh=>{
        const last=sh.getLastRow();
        if(last>1){
          // Preserve headers/column formatting, remove ALL test rows, including
          // orphaned hash-only cells and leftover incremental cursor data.
          sh.getRange(2,1,last-1,sh.getMaxColumns()).clearContent();
        }
        cleared.push({name:sh.getName(),rows:Math.max(0,last-1)});
      });
      // An audit record is intentionally kept, never erased.
      auditSheet_().appendRow([new Date(),'test_data_reset','','',admin,'',
        JSON.stringify({backupId:backup.getId(),cleared}), '正式啟用前整批重置測試回報及測試領獎；完整備份先建立，操作紀錄保留']);
      SpreadsheetApp.flush();
    }catch(err){
      throw new Error('清空中途失敗。已建立完整備份：'+backupUrl+
        '。請先由管理員檢查及復原，不要立即重新結算。原始錯誤：'+String(err.message||err));
    }
    return {ok:true,backupUrl,cleared,removed:cleared.reduce((n,x)=>n+x.rows,0)};
  }finally{lock.releaseLock();}
}
function adminResetTestDataPrompt(){
  requireAdmin_();
  const ui=SpreadsheetApp.getUi(),preview=previewTestDataReset();
  // This prelaunch-only reset may clear test claims, but must be unmistakably destructive.
  const lines=preview.sheets.filter(x=>x.rows>0)
    .map(x=>x.name+'：'+x.rows+' 列').join('\n');
  if(ui.alert('清空全部測試成績（不可逐筆辨識）',
    '這不是自動辨識測試資料！會清除所有原始回報、索引、修改申請、統計、領獎區及領獎紀錄中的資料。\n'
    +'目前領獎紀錄 '+preview.existingClaims+' 筆；將一併清空並重置防重領紀錄。若有任何正式回報／正式已領獎資料，請取消！\n'
    +'將保留單位／密碼設定、管理員授權、獎項規則及操作紀錄。\n'
    +'清空前先複製完整試算表備份；照片檔案仍留在 Drive。\n\n'
    +'目標工作表：'+preview.sheets.length+' 張\n'
    +(lines||'目前沒有待清除的資料')+'\n\n確定繼續？',
    ui.ButtonSet.YES_NO)!==ui.Button.YES)return;
  const answer=ui.prompt('最後確認',
    '這會同時清除測試領獎紀錄。只有確定全部是測試資料才可執行。請完整輸入：確認清空全部測試成績',
    ui.ButtonSet.OK_CANCEL);
  if(answer.getSelectedButton()!==ui.Button.OK)return;
  const result=resetTestDataBeforeLaunch(answer.getResponseText(),preview.snapshot);
  ui.alert('已清空測試成績',
    '已清空 '+result.removed+' 個工作表資料列（含衍生資料，非回報筆數）。\n'
    +'完整備份：'+result.backupUrl+'\n'
    +'不會刪除 Drive 照片、獎項規則及歷史操作紀錄。\n'
    +'可從零開始累計；需要時再人工結算領獎。',
    ui.ButtonSet.OK);
  return result;
}

/**
 * 管理員專用成績結算。只在管理員主動執行時，建立／更新兩張衍生表：
 * - 區域成績結算：六類成績獨立統計，不混合人數與筆數
 * - 個人成績結算：按真實欄位角色分組，不能把引師、成全者、班員、壇主混為一人得分
 * 取消已核准不計入；待審核照原始值計入，另標待審核筆數。
 * 不刪除或改寫六類原始回報、照片、索引與修改申請。
 */
const CLASS_LEVELS=['禮行','義理','仁德'];
// 前一版個人班以回報「筆」數計分；首次套用新人數統計時先備份舊結算表。
const PREVIOUS_V6_REGION_HEADERS=['區域','個人渡眾人數','家堂渡眾人數','公堂渡眾人數',
  '個人成全進階班－禮行（筆）','個人成全進階班－義理（筆）','個人成全進階班－仁德（筆）',
  '公堂進階班－禮行（人）','公堂進階班－義理（人）','公堂進階班－仁德（人）',
  '成全安堂完成筆數','有效回報筆數','待審核申請筆數','結算時間'];
const SETTLEMENT_REGION_HEADERS=['區域','個人渡眾人數','家堂渡眾人數','公堂渡眾人數',
  '個人成全進階班－禮行達標班員（人）','個人成全進階班－義理達標班員（人）','個人成全進階班－仁德達標班員（人）',
  '公堂進階班－禮行（人）','公堂進階班－義理（人）','公堂進階班－仁德（人）',
  '成全安堂完成筆數','有效回報筆數','待審核申請筆數','結算時間'];
const SETTLEMENT_PERSON_HEADERS=['區域','姓名','個人渡眾','家壇渡眾',
  '個人成全進階班－禮行','個人成全進階班－義理','個人成全進階班－仁德','成全安堂回報'];
const SETTLEMENT_PUBLIC_HEADERS=['堂號','區域','姓名','公堂渡眾',
  '公堂進階班－禮行','公堂進階班－義理','公堂進階班－仁德'];
const SETTLEMENT_HALL_HEADERS=['堂號','公堂渡眾',
  '公堂進階班－禮行','公堂進階班－義理','公堂進階班－仁德'];
// 個人班成績歸屬成全者，但須同一班員達到各班別指定的不同堂次後才記 1 人。
// 公堂進階班依既有的達標班員人數回報值彙總。
// 個人進階班：同一單位、區域、成全者、班員、班別，按不同堂次計算達標班員。

// 公堂進階班按每個班別完成的堂次與「累計已達標班員人數」兩項認定。
// 同公堂、同班別回報以符合堂次條件的最高累計值為準，不逐筆加總。
const PUBLIC_CLASS_MIN_SESSIONS_={'禮行':6,'義理':8,'仁德':10};
function publicClassQualified_(obj){
  const level=String(obj.classType||'').trim(),session=Number(obj.session);
  return Object.prototype.hasOwnProperty.call(PUBLIC_CLASS_MIN_SESSIONS_,level)
    &&String(obj.session===null||obj.session===undefined?'':obj.session).trim()!==''
    &&Number.isInteger(session)&&session>=PUBLIC_CLASS_MIN_SESSIONS_[level]&&session<=24;
}
function maxQualifiedPublicClass_(records){
  const totals={};
  (records||[]).forEach(obj=>{
    if(!publicClassQualified_(obj))return;
    const n=Number(obj.count);
    if(!Number.isInteger(n)||n<0)throw new Error('公堂進階班達標人數不正確');
    const key=JSON.stringify([String(obj.temple||'').trim(),String(obj.classType||'').trim()]);
    totals[key]=Math.max(totals[key]||0,n);
  });
  return totals;
}

const PERSONAL_CLASS_THRESHOLDS_={'禮行':6,'義理':8,'仁德':10};
function personalClassDateKey_(date){
  if(date instanceof Date){
    if(!Number.isFinite(date.getTime()))throw new Error('個人進階班上課日期無效');
    return Utilities.formatDate(date,'Asia/Taipei','yyyy-MM-dd');
  }
  const text=String(date===undefined||date===null?'':date).trim();
  const m=/^(\d{4})[-\/](\d{1,2})[-\/](\d{1,2})$/.exec(text);
  if(!m)throw new Error('個人進階班上課日期不正確：'+text.slice(0,30));
  const normalized=m[1]+'-'+m[2].padStart(2,'0')+'-'+m[3].padStart(2,'0');
  const n=new Date(normalized+'T12:00:00Z');
  if(!Number.isFinite(n.getTime())||n.toISOString().slice(0,10)!==normalized)
    throw new Error('個人進階班上課日期無效：'+text);
  return normalized;
}
/**
 * Attribution rule: the first effective report for the same unit/district,
 * student, class and calendar day owns that day's attendance for its mentor.
 * Other mentors' same-day reports remain in the source but earn no credit.
 * Each owned day counts up to four DISTINCT sessions for that mentor.
 * Submitted-at time, followed by UUID, decides precedence (never sheet order).
 */
function personalClassCreditGroups_(entries){
  const normalized=(entries||[]).map((entry,i)=>{
    const obj=entry.obj||entry;
    const unit=String(obj.unit||'').trim(),district=String(obj.district||'').trim(),
      mentor=String(obj.mentor||'').trim(),student=String(obj.student||'').trim(),
      level=String(obj.classType||'').trim(),session=Number(obj.session),
      day=personalClassDateKey_(obj.eventDate),id=String(entry.id||i);
    if(!unit||!district||!mentor||!student||!Object.prototype.hasOwnProperty.call(PERSONAL_CLASS_THRESHOLDS_,level)||
       !Number.isInteger(session)||session<1||session>24)
      throw new Error('個人進階班的成全者、班員、班別、區域或堂次不完整：'+id);
    const raw=entry.submittedAt||entry.submitted||entry.createdAt;
    const timestamp=raw instanceof Date?raw.getTime():new Date(raw||0).getTime();
    if(!Number.isFinite(timestamp))throw new Error('個人進階班提交時間無效：'+id);
    return {id,unit,district,mentor,student,level,session,day,timestamp};
  });
  normalized.sort((a,b)=>a.timestamp-b.timestamp||String(a.id).localeCompare(String(b.id)));
  const ownerByDay={},groups={};
  normalized.forEach(item=>{
    const ownerKey=JSON.stringify([item.unit,item.district,item.student,item.level,item.day]);
    if(!Object.prototype.hasOwnProperty.call(ownerByDay,ownerKey))
      ownerByDay[ownerKey]=item.mentor;
    if(ownerByDay[ownerKey]!==item.mentor)return;
    const groupKey=JSON.stringify([item.unit,item.district,item.mentor,item.student,item.level]);
    if(!groups[groupKey])groups[groupKey]={
      unit:item.unit,district:item.district,mentor:item.mentor,student:item.student,level:item.level,
      sessions:{},days:{}
    };
    const group=groups[groupKey];
    if(group.sessions[item.session])return;
    group.sessions[item.session]=true;
    if(!group.days[item.day])group.days[item.day]=0;
    group.days[item.day]++;
  });
  return Object.values(groups).map(group=>({
    ...group,creditedSessions:Object.values(group.days).reduce((sum,n)=>sum+Math.min(4,n),0)
  }));
}
function qualifiedPersonalClassCounts_(entries){
  return personalClassCreditGroups_(entries).filter(group=>
    group.creditedSessions>=PERSONAL_CLASS_THRESHOLDS_[group.level]);
}

function settlementRows_(){
  const ss=sheet_(),regions={},people={},publicPeople={},halls={},seenIds={},districtOwners={},personalClassEntries=[],publicClassEntries=[];
  const idxSh=ss.getSheetByName('回報索引'),states={};
  if(idxSh&&idxSh.getLastRow()>1){
    idxSh.getRange(2,1,idxSh.getLastRow()-1,6).getValues().forEach(row=>{
      if(!row[0])return;
      const id=String(row[0]);
      if(states[id])throw new Error('回報索引有重複 UUID，請先執行資料健檢：'+id);
      states[id]={type:String(row[1]),status:String(row[4])};
    });
  }
  const change=ss.getSheetByName('修改申請'),pending={};
  if(change&&change.getLastRow()>1)
    change.getRange(2,1,change.getLastRow()-1,9).getValues().forEach(row=>{
      if(String(row[8])==='待審核'&&row[1])pending[String(row[1])]=(pending[String(row[1])]||0)+1;
    });
  const stamp=Utilities.formatDate(new Date(),'Asia/Taipei','yyyy/MM/dd HH:mm:ss');
  Object.keys(TYPES).forEach(type=>{
    const spec=TYPES[type];
    reportSheets_(type).forEach(sh=>{
    if(sh.getLastRow()<2)return;
    const header=headersFor_(type),observed=sh.getRange(1,1,1,header.length).getDisplayValues()[0];
    if(header.some((h,i)=>h!==observed[i]))
      throw new Error('「'+spec.sheet+'」欄位格式不符，停止結算以免計錯');
    sh.getRange(2,1,sh.getLastRow()-1,header.length).getValues().forEach(row=>{
      if(!row[0])return;
      const id=String(row[0]);
      if(seenIds[id])throw new Error('原始回報 UUID 重複，停止結算：'+id);
      seenIds[id]=true;
      if(states[id]&&states[id].type!==type)throw new Error('回報索引類別與原始成績不一致：'+id);
      const obj={};spec.fields.forEach((field,i)=>obj[field]=row[i+3]);
      const c=String(obj.country||'').trim(),u=String(obj.unit||'').trim(),
        d=String(obj.district||'').trim();
      if(!c||!u||!d)throw new Error('回報缺少國別、單位或區域，停止結算：'+id);
      // Region settlement and award identity must not split by a freely typed country.
      const areaKey=JSON.stringify([u,d]);
      // Protect the district-only settlement tabs against distinct units sharing a name.
      if(districtOwners[d]&&districtOwners[d]!==areaKey)
        throw new Error('「'+d+'」在不同單位重複，無法安全產生只有區域欄的結算表；請管理員統一區域名稱');
      districtOwners[d]=areaKey;
      if(!regions[areaKey])regions[areaKey]=[d,0,0,0,0,0,0,0,0,0,0,0,0,stamp];
      const area=regions[areaKey];
      if(pending[id])area[12]+=pending[id];
      if(states[id]&&states[id].status==='已取消')return;
      // 未有回報索引的歷史資料暫按有效統計，須在正式封存前人工健檢。
      const count=Number(obj.count||0);
      if(spec.fields.includes('count')&&(!Number.isInteger(count)||count<0))
        throw new Error('回報人數不是有效整數，停止結算：'+id);
      const score=['personalClass','temple'].includes(type)?1:count;
      const level=String(obj.classType||'').trim();
      const levelIndex=CLASS_LEVELS.indexOf(level);
      if((type==='personalClass'||type==='publicClass')&&levelIndex<0)
        throw new Error('進階班類別不是禮行、義理或仁德，停止結算：'+id);
      const regionCol={personal:1,family:2,public:3,temple:10}[type];
      if(regionCol)area[regionCol]+=score;
      else if(type==='personalClass'){
        personalClassEntries.push({id,obj,submittedAt:row[1]});
        // 未達標的成全者仍應列在「個人成績結算」，三班別先顯示 0。
        // 只有班員完成不同堂次後，才在下方達標統計增加人數。
        const mentor=String(obj.mentor||'').trim();
        if(mentor){
          const personKey=JSON.stringify([u,d,mentor]);
          if(!people[personKey])people[personKey]=[d,mentor,0,0,0,0,0,0];
        }
      }
      else if(type==='publicClass')publicClassEntries.push(obj);
      // Cleaning records count as effective reports, not a separate score column.
      area[11]++;
      if(['personal','family','temple'].includes(type)){
        const name=String(obj[type==='personal'?'guide':'host']||'').trim();
        if(name){
          const key=JSON.stringify([u,d,name]);
          if(!people[key])people[key]=[d,name,0,0,0,0,0,0];
          const metric=type==='personal'?2:type==='family'?3:7;
          people[key][metric]+=score;
        }
      }
      if(type==='public'||type==='publicClass'){
        const name=String(obj.reporterName||'').trim();
        const temple=String(obj.temple||'').trim();
        if(!temple)throw new Error('公堂回報缺少堂號，停止結算：'+id);
        // 全場公堂總表只以堂號彙總，不依區域或回報人拆列。
        // 同名堂號跨區將合併，管理員應確保堂號可唯一識別公堂。
        const hallKey=temple;
        if(!halls[hallKey])halls[hallKey]=[temple,0,0,0,0];
        if(type==='public')halls[hallKey][1]+=score;
        if(name){
          const key=JSON.stringify([u,d,name,temple]);
          if(!publicPeople[key])publicPeople[key]=[temple,d,name,0,0,0,0];
          if(type==='public')publicPeople[key][3]+=score;
        }
      }
    });
    });
  });
  // 公堂班只統計已達堂次的最高累計人數，未達者仍保留 0 分列。
  const perAreaHall={},perReporterHall={};
  publicClassEntries.forEach(obj=>{
    if(!publicClassQualified_(obj))return;
    const count=Number(obj.count),level=CLASS_LEVELS.indexOf(String(obj.classType).trim());
    if(!Number.isInteger(count)||count<0)throw new Error('公堂進階班人數不正確');
    const hall=String(obj.temple||'').trim();
    const areaKey=JSON.stringify([obj.unit,obj.district]);
    const aKey=JSON.stringify([areaKey,hall,level]);
    perAreaHall[aKey]=Math.max(perAreaHall[aKey]||0,count);
    if(!halls[hall])halls[hall]=[hall,0,0,0,0];
    halls[hall][2+level]=Math.max(halls[hall][2+level],count);
    const rep=String(obj.reporterName||'').trim();
    if(rep){
      const pKey=JSON.stringify([obj.unit,obj.district,rep,hall]);
      const prKey=JSON.stringify([pKey,level]);
      perReporterHall[prKey]=Math.max(perReporterHall[prKey]||0,count);
    }
  });
  Object.entries(perAreaHall).forEach(([key,count])=>{
    const [areaKey,,level]=JSON.parse(key);
    regions[areaKey][7+level]+=count;
  });
  Object.entries(perReporterHall).forEach(([key,count])=>{
    const [pKey,level]=JSON.parse(key),[unit,district,reporter,hall]=JSON.parse(pKey);
    if(!publicPeople[pKey])publicPeople[pKey]=[hall,district,reporter,0,0,0,0];
    publicPeople[pKey][4+level]=count;
  });
  qualifiedPersonalClassCounts_(personalClassEntries).forEach(group=>{
    const levelIndex=CLASS_LEVELS.indexOf(group.level),areaKey=JSON.stringify([group.unit,group.district]);
    const area=regions[areaKey];
    if(!area)throw new Error('找不到進階班所屬區域：'+group.district);
    area[4+levelIndex]++;
    const key=JSON.stringify([group.unit,group.district,group.mentor]);
    if(!people[key])people[key]=[group.district,group.mentor,0,0,0,0,0,0];
    people[key][4+levelIndex]++;
  });
  const sort=(a,b)=>{
    for(let i=0;i<Math.min(a.length,b.length,5);i++){
      const n=String(a[i]).localeCompare(String(b[i]),'zh-Hant');
      if(n)return n;
    }
    return 0;
  };
  return {regional:Object.keys(regions).map(k=>regions[k]).sort(sort),
    personal:Object.keys(people).map(k=>people[k]).sort(sort),
    publicPeople:Object.keys(publicPeople).map(k=>publicPeople[k]).sort(sort),
    halls:Object.keys(halls).map(k=>halls[k]).sort(sort),
    pendingCount:Object.values(pending).reduce((n,v)=>n+v,0),
    missingIndex:Object.keys(seenIds).filter(id=>!states[id]).length,stamp};
}
// 舊版兩張結算表是系統衍生資料；只允許這兩種已知表頭升級。
// 更換欄位前備份既有結算分頁，原始六類回報分頁永不動。
const PREVIOUS_REGION_HEADERS=['國別','單位','區域','個人渡眾人數','家堂渡眾人數','公堂渡眾人數',
  '個人成全進階班回報筆數','公堂進階班達標班員人數','成全安堂完成筆數',
  '有效回報筆數','待審核申請筆數','結算時間'];
const PREVIOUS_PERSON_HEADERS=['國別','單位','區域','姓名','角色',
  '個人渡眾人數','個人成全進階班回報筆數','成全安堂完成筆數',
  '家堂渡眾人數（壇主記錄）','公堂渡眾人數（回報人記錄）',
  '公堂進階班達標人數（回報人記錄）','個人成全進階班回報筆數（班員記錄）',
  '有效相關回報筆數','結算時間'];
const PREVIOUS_V2_REGION_HEADERS=['區域','國別','單位','個人渡眾人數','家堂渡眾人數','公堂渡眾人數',
  '個人成全進階班回報筆數','公堂進階班達標班員人數','成全安堂完成筆數',
  '有效回報筆數','待審核申請筆數','結算時間'];
const PREVIOUS_V2_PERSON_HEADERS=['國別','單位','區域','姓名','角色',
  '個人渡眾人數','個人成全進階班回報筆數','成全安堂完成筆數',
  '家堂渡眾人數（壇主記錄）','公堂渡眾人數（回報人記錄）',
  '公堂進階班達標人數（回報人記錄）','有效相關回報筆數','結算時間'];
// Current and two earlier generated versions of 個人成績結算 may be safely
// upgraded, but only if their headers are exactly known.
const PREVIOUS_V3_PERSON_HEADERS=['區域','姓名','角色',
  '個人渡眾人數','個人成全進階班回報筆數','成全安堂完成筆數',
  '家堂渡眾人數（壇主記錄）','公堂渡眾人數（回報人記錄）',
  '公堂進階班達標人數（回報人記錄）','有效相關回報筆數','結算時間'];
// 上一版三張結算分頁的精確表頭；升級時只備份衍生表。
const PREVIOUS_V4_REGION_HEADERS=['區域','個人渡眾人數','家堂渡眾人數','公堂渡眾人數',
  '個人成全進階班回報筆數','公堂進階班達標班員人數','成全安堂完成筆數',
  '有效回報筆數','待審核申請筆數','結算時間'];
const PREVIOUS_V4_PERSON_HEADERS=['區域','姓名','個人渡眾','家壇渡眾','個人成全進階班','成全安堂回報'];
const PREVIOUS_V4_PUBLIC_HEADERS=['區域','姓名','堂號','公堂渡眾','公堂進階班回報'];
const PREVIOUS_V5_PUBLIC_HEADERS=['區域','姓名','堂號','公堂渡眾',
  '公堂進階班－禮行','公堂進階班－義理','公堂進階班－仁德'];
// 上一版公堂總成績依區域及堂號呈現六欄，新版只有堂號及五欄。
const PREVIOUS_V5_HALL_HEADERS=['區域','堂號','公堂渡眾',
  '公堂進階班－禮行','公堂進階班－義理','公堂進階班－仁德'];
function settlementSchema_(ss,title,expected){
  const sh=ss.getSheetByName(title);
  if(!sh)return {sheet:null,upgrade:false};
  const width=Math.max(sh.getLastColumn(),expected.length);
  const got=sh.getRange(1,1,1,width).getDisplayValues()[0];
  const matches=(headers)=>headers.every((x,i)=>String(got[i]||'')===x)&&
    got.slice(headers.length).every(x=>String(x||'')==='');
  if(matches(expected))return {sheet:sh,upgrade:false};
  const legacy=title==='區域成績結算'?
    [PREVIOUS_V6_REGION_HEADERS,PREVIOUS_V4_REGION_HEADERS,PREVIOUS_V2_REGION_HEADERS,PREVIOUS_REGION_HEADERS]:
    title==='個人成績結算'?
    [PREVIOUS_V4_PERSON_HEADERS,PREVIOUS_V3_PERSON_HEADERS,PREVIOUS_V2_PERSON_HEADERS,PREVIOUS_PERSON_HEADERS]:
    title==='公堂成績結算'?[PREVIOUS_V5_PUBLIC_HEADERS,PREVIOUS_V4_PUBLIC_HEADERS]:
    title==='公堂總成績結算'?[PREVIOUS_V5_HALL_HEADERS]:
    title==='莊嚴淨土回報核對'?[PREVIOUS_AWARD_CLEAN_CHECK_HEADERS]:
    title==='領獎上議題'?[PREVIOUS_AWARD_AGENDA_HEADERS]:[];
  if(legacy.some(headers=>matches(headers)))return {sheet:sh,upgrade:true};
  throw new Error('「'+title+'」表頭不符合目前或前一版結算格式，為保護資料停止更新');
}
function backupSettlementBeforeUpgrade_(sh){
  const ss=sh.getParent();
  const stamp=Utilities.formatDate(new Date(),'Asia/Taipei','MMdd_HHmmss');
  const name=('備份_'+sh.getName()+'_'+stamp).slice(0,99);
  if(ss.getSheetByName(name))throw new Error('已存在同名結算備份，請稍後重試');
  const backup=sh.copyTo(ss).setName(name);
  backup.hideSheet();
}
function settlementSheet_(ss,title,headers,rows,checked){
  let sh=checked.sheet;
  if(!sh)sh=ss.insertSheet(title);
  // 僅清除系統衍生結算表；前版的「班員」舊欄也須清空避免殘留。
  const previousWidth=Math.max(sh.getLastColumn(),headers.length);
  const needed=rows.length+1,width=headers.length;
  if(sh.getMaxColumns()<width)sh.insertColumnsAfter(sh.getMaxColumns(),width-sh.getMaxColumns());
  if(sh.getMaxRows()<needed)sh.insertRowsAfter(sh.getMaxRows(),needed-sh.getMaxRows());
  sh.getRange(1,1,sh.getMaxRows(),previousWidth).clearContent();
  sh.getRange(1,1,1,width).setValues([headers]);
  if(rows.length)sh.getRange(2,1,rows.length,width).setValues(rows.map(row=>row.map(value=>
    typeof value==='string'?safeRegionCell_(value):value)));
  // Metric columns must be numbers, even if a previous spreadsheet version
  // accidentally left a date-time number format (which displays zero as 1899).
  if(title==='區域成績結算'&&sh.getMaxRows()>1)
    sh.getRange(2,2,sh.getMaxRows()-1,12).setNumberFormat('0');
  sh.setFrozenRows(1);
  sh.getRange(1,1,1,width).setFontWeight('bold').setBackground('#e6f1e8');
  if(sh.getFilter())sh.getFilter().remove();
  sh.getRange(1,1,sh.getMaxRows(),width).createFilter();
}

/**
 * 領獎區只是一張可重建的候選清單；「領獎紀錄」是不可由結算覆寫的領取憑證。
 * 領獎鍵不含年份。個人以區域加姓名辨識，同區同名不同人仍可能碰撞；
 * 正式發獎前應由管理員核實身分，領獎紀錄不可因結算而清除。
 */
const AWARD_RULE_HEADERS=['獎項代碼','獎項名稱','對象','成績項目','達標門檻','啟用'];
const AWARD_CLAIM_HEADERS=['領獎識別碼','對象','區域','姓名／堂號','獎項代碼','獎項名稱','領獎時間','登記管理員','備註'];
const AWARD_VIEW_HEADERS=['領獎識別碼','對象','姓名／堂號','來源區域','獎項代碼','獎項名稱','累計成績','達標門檻','領獎狀態','領獎時間','結算時間'];
// 「白陽慈航 上議題.xlsx」與「頒獎.xlsx」範本的兩種呈現；不建立第二套領獎資格。
const PREVIOUS_AWARD_AGENDA_HEADERS=['區域','姓名／堂號','獎項名稱'];
const AWARD_AGENDA_HEADERS=['區域','姓名／堂號','獎項名稱','領獎狀態'];
const AWARD_CEREMONY_HEADERS=['姓名／堂號','來源區域','獎項代碼','獎項名稱','累計成績','達標門檻','領獎狀態','領獎時間','結算時間'];
const AWARD_AGENDA_NAMES_={
  PERSONAL_3:'白陽慈航獎－達渡眾3人',
  PERSONAL_6:'白陽慈航獎－達渡眾6人',
  PERSONAL_10:'白陽慈航獎－達10人',
  FAMILY_12:'白陽慈航獎－家堂渡眾',
  PUBLIC_30:'白陽慈航獎－公堂渡眾',
  PERSONAL_LI_6:'白陽慈航獎－個人禮行',
  PERSONAL_YI_8:'白陽慈航獎－個人義理',
  PERSONAL_REN_10:'白陽慈航獎－個人仁德',
  PUBLIC_LI_10:'白陽慈航獎－公堂禮行',
  PUBLIC_YI_10:'白陽慈航獎－公堂義理',
  PUBLIC_REN_10:'白陽慈航獎－公堂仁德',
  TEMPLE_1:'白陽慈航獎－成全安堂'
};
const AWARD_PERSON_METRICS={
  '個人渡眾':2,'家壇渡眾':3,'禮行':4,'義理':5,'仁德':6,'成全安堂回報':7
};
const AWARD_HALL_METRICS={'公堂渡眾':1,'禮行':2,'義理':3,'仁德':4};
const AWARD_QUALIFIED_METRICS=['禮行達標班員','義理達標班員','仁德達標班員'];
// 個人渡眾三階獎採累積門檻：達 10 人同時符合 3、6、10 人三種獎章。
// 各獎章以不同代碼獨立防重領，已領獎只影響同一個獎項代碼。
// Official 2027 白陽慈航 award rules: one recipient / hall may earn each distinct badge once.
// "莊嚴淨土" currently has no evidence source in the six report types and is NOT auto-awarded.
const AWARD_OFFICIAL_RULES=[
  ['PERSONAL_3','白陽慈航獎－樣式1小獎章8x8','個人','個人渡眾',3,'是'],
  ['PERSONAL_6','白陽慈航獎－樣式2小獎章8x8','個人','個人渡眾',6,'是'],
  ['PERSONAL_10','白陽慈航獎－樣式3小獎章8x8','個人','個人渡眾',10,'是'],
  ['FAMILY_12','白陽慈航獎－樣式1大獎章12x12（家堂渡眾）','個人','家壇渡眾',12,'是'],
  ['PUBLIC_30','白陽慈航獎－樣式1大獎章12x12（公堂渡眾）','公堂','公堂渡眾',30,'是'],
  ['PERSONAL_LI_6','白陽慈航獎－樣式4小獎章8x8（個人禮行）','個人','禮行達標班員',1,'是'],
  ['PERSONAL_YI_8','白陽慈航獎－樣式5小獎章8x8（個人義理）','個人','義理達標班員',1,'是'],
  ['PERSONAL_REN_10','白陽慈航獎－樣式6小獎章8x8（個人仁德）','個人','仁德達標班員',1,'是'],
  ['PUBLIC_LI_10','白陽慈航獎－樣式2大獎章12x12（公堂禮行）','公堂','禮行',10,'是'],
  ['PUBLIC_YI_10','白陽慈航獎－樣式3大獎章12x12（公堂義理）','公堂','義理',10,'是'],
  ['PUBLIC_REN_10','白陽慈航獎－樣式4大獎章12x12（公堂仁德）','公堂','仁德',10,'是'],
  ['TEMPLE_1','白陽慈航獎－樣式5大獎章12x12（成全安堂）','個人','成全安堂回報',1,'是']
];
function awardKey_(kind,name,code,area){
  const norm=x=>String(x||'').trim().replace(/\s+/g,' ');
  // Individuals are uniquely identified by both district and name (no year).
  // Hall names keep the existing unique-hall convention.
  return JSON.stringify([kind,kind==='個人'?norm(area):'',norm(name),norm(code)]);
}
function awardProtectedSheet_(ss,title,headers){
  const sheet=ss.getSheetByName(title);
  if(!sheet)return null;
  if(sheet.getLastRow()===0)return sheet;
  const width=Math.max(sheet.getLastColumn(),headers.length);
  const actual=sheet.getRange(1,1,1,width).getDisplayValues()[0];
  if(headers.some((h,i)=>actual[i]!==h)||actual.slice(headers.length).some(x=>String(x||'')!==''))
    throw new Error('「'+title+'」分頁已有其他格式，為保護資料已停止；請先備份並檢查名稱。');
  return sheet;
}
function awardRules_(ss){
  const sh=awardProtectedSheet_(ss,'獎項設定',AWARD_RULE_HEADERS);
  // Only a new sheet is initialized from the uploaded official PDF; an existing sheet
  // (including intentionally empty or custom rules) is never overwritten.
  const rows=!sh||sh.getLastRow()<2?AWARD_OFFICIAL_RULES:
    sh.getRange(2,1,sh.getLastRow()-1,AWARD_RULE_HEADERS.length).getValues();
  const used={};
  return rows.filter(row=>String(row[0]||'').trim()).map(row=>{
    const [rawCode,rawName,rawKind,rawMetric,rawMin,rawActive]=row;
    const code=String(rawCode).trim(),name=String(rawName||'').trim(),
      kind=String(rawKind||'').trim(),metric=String(rawMetric||'').trim();
    const enabled=['是','TRUE','true','1','啟用'].includes(String(rawActive).trim());
    if(!/^[a-zA-Z0-9_-]{1,60}$/.test(code)||used[code])
      throw new Error('獎項設定的代碼無效或重複：'+code);
    used[code]=true;
    if(!name||!['個人','公堂'].includes(kind)||
       !(kind==='個人'?(Object.prototype.hasOwnProperty.call(AWARD_PERSON_METRICS,metric)||AWARD_QUALIFIED_METRICS.includes(metric)):Object.prototype.hasOwnProperty.call(AWARD_HALL_METRICS,metric)))
      throw new Error('獎項設定內容不正確：'+code);
    const threshold=Number(rawMin);
    if(!Number.isInteger(threshold)||threshold<1)
      throw new Error('獎項設定門檻須為大於0的整數：'+code);
    return {code,name,kind,metric,threshold,enabled};
  });
}
/** Idempotent, admin-approved import of any missing official PDF rules.
 * Existing award codes are left unchanged and reported for manual review.
 */
function adminSyncOfficialAwardRulesPrompt(){
  const admin=requireAdmin_(),ui=SpreadsheetApp.getUi();
  const ss=sheet_(),sh=awardProtectedSheet_(ss,'獎項設定',AWARD_RULE_HEADERS);
  const present=sh&&sh.getLastRow()>1?
    sh.getRange(2,1,sh.getLastRow()-1,AWARD_RULE_HEADERS.length).getValues():[];
  const names={};
  present.forEach(row=>{if(row[0])names[String(row[0]).trim()]=row;});
  const missing=AWARD_OFFICIAL_RULES.filter(r=>!Object.prototype.hasOwnProperty.call(names,r[0]));
  const different=AWARD_OFFICIAL_RULES.filter(row=>names[row[0]]&&
    row.some((v,i)=>String(names[row[0]][i])!==String(v))).map(row=>row[0]);
  if(ui.alert('同步白陽慈航正式獎項',
    '將補上缺少的 '+missing.length+' 個 PDF 正式獎項，不修改既有的獎項代碼、名稱與門檻。'+
    (different.length?'\\n已有 '+different.length+' 個同代碼但設定不同的獎項，會原樣保留，請另外核對：'+different.join('、'):'')+
    '\\n莊嚴淨土獎缺少回報來源，暫不自動啟用。確認繼續？',
    ui.ButtonSet.YES_NO)!==ui.Button.YES)return {ok:false,cancelled:true};
  const lock=LockService.getScriptLock();lock.waitLock(30000);
  try{
    // Re-read under lock to avoid duplicate codes.
    const current=awardProtectedSheet_(ss,'獎項設定',AWARD_RULE_HEADERS);
    const currentCodes={};
    if(current&&current.getLastRow()>1)
      current.getRange(2,1,current.getLastRow()-1,1).getValues().forEach(row=>{
        if(row[0])currentCodes[String(row[0]).trim()]=true;
      });
    const add=AWARD_OFFICIAL_RULES.filter(row=>!currentCodes[row[0]]);
    const target=awardEnsureProtected_(ss,'獎項設定',AWARD_RULE_HEADERS,current);
    if(add.length)target.getRange(target.getLastRow()+1,1,add.length,AWARD_RULE_HEADERS.length)
      .setValues(add);
    auditSheet_().appendRow([new Date(),'official_awards_sync','','',admin,'',
      JSON.stringify({added:add.map(row=>row[0]),differences:different}),
      '同步2027白陽慈航 PDF 獎項，未覆寫已有設定']);
    ui.alert('同步完成','新增 '+add.length+' 個獎項；原設定保留。',ui.ButtonSet.OK);
    return {ok:true,added:add.length,different};
  }finally{lock.releaseLock();}
}
function awardClaims_(ss){
  const sh=awardProtectedSheet_(ss,'領獎紀錄',AWARD_CLAIM_HEADERS);
  const claims={};
  if(sh&&sh.getLastRow()>1)
    sh.getRange(2,1,sh.getLastRow()-1,AWARD_CLAIM_HEADERS.length).getValues().forEach(row=>{
      const key=String(row[0]||'').trim();
      if(!key)return;
      if(claims[key])throw new Error('領獎紀錄有重複識別碼，停止結算：'+key);
      if(key!==awardKey_(row[1],row[3],row[4],row[2]))
        throw new Error('領獎紀錄識別碼與姓名或獎項不一致，請核對');
      claims[key]={kind:String(row[1]),area:String(row[2]),recipient:String(row[3]),code:String(row[4]),
        award:String(row[5]),time:row[6],administrator:row[7]};
    });
  return claims;
}
function awardCandidates_(data,rules,claims){
  const groups={};
  data.personal.forEach(row=>{
    const area=String(row[0]||'').trim(),name=String(row[1]||'').trim();
    if(!area||!name)return;
    const key=awardKey_('個人',name,'',area);
    if(!groups[key])groups[key]={kind:'個人',name,area,scores:{}};
    Object.keys(AWARD_PERSON_METRICS).forEach(metric=>{
      groups[key].scores[metric]=(groups[key].scores[metric]||0)+Number(row[AWARD_PERSON_METRICS[metric]]||0);
    });
  });
  (data.personalClassQualified||[]).forEach(row=>{
    const key=awardKey_('個人',row.mentor,'',row.area);
    if(!groups[key])groups[key]={kind:'個人',name:row.mentor,area:row.area,scores:{}};
    AWARD_QUALIFIED_METRICS.forEach(metric=>
      groups[key].scores[metric]=(groups[key].scores[metric]||0)+Number(row[metric]||0));
  });
  data.halls.forEach(row=>{
    const name=String(row[0]||'').trim();if(!name)return;
    const key=awardKey_('公堂',name,'','');
    if(!groups[key])groups[key]={kind:'公堂',name,area:'',scores:{}};
    Object.keys(AWARD_HALL_METRICS).forEach(metric=>{
      groups[key].scores[metric]=(groups[key].scores[metric]||0)+Number(row[AWARD_HALL_METRICS[metric]]||0);
    });
  });
  const rows=[];
  Object.values(groups).forEach(g=>rules.filter(rule=>rule.enabled&&rule.kind===g.kind).forEach(rule=>{
    const score=g.scores[rule.metric]||0;
    if(score<rule.threshold)return;
    const key=awardKey_(g.kind,g.name,rule.code,g.area),claim=claims[key];
    rows.push([key,g.kind,g.name,g.area,rule.code,rule.name,score,rule.threshold,
      claim?'已領獎':'待領獎',
      claim?(claim.time instanceof Date?Utilities.formatDate(claim.time,'Asia/Taipei','yyyy/MM/dd HH:mm:ss'):String(claim.time)):'',
      data.stamp]);
  }));
  const visible=new Set(rows.map(r=>r[0]));
  Object.entries(claims).forEach(([key,claim])=>{
    if(visible.has(key))return;
    const member=groups[awardKey_(claim.kind,claim.recipient,'',claim.area)];
    const rule=rules.find(r=>r.code===claim.code&&r.kind===claim.kind);
    const score=member&&rule?member.scores[rule.metric]||0:'';
    const threshold=rule?rule.threshold:'';
    const when=claim.time instanceof Date?
      Utilities.formatDate(claim.time,'Asia/Taipei','yyyy/MM/dd HH:mm:ss'):String(claim.time);
    rows.push([key,claim.kind,claim.recipient,claim.area,claim.code,claim.award,
      score,threshold,'已領獎（歷史）',when,data.stamp]);
  });
  rows.sort((a,b)=>String(a[1]).localeCompare(String(b[1]),'zh-Hant')||
    String(a[3]).localeCompare(String(b[3]),'zh-Hant')||
    String(a[2]).localeCompare(String(b[2]),'zh-Hant')||
    String(a[4]).localeCompare(String(b[4]),'zh-Hant'));
  return rows;
}
// 從有效公堂來源找「上議題／頒獎」需要的區域；獎項資格仍由原本領獎區決定。
function awardHallAreas_(ss){
  const result={},states={};
  const idx=ss.getSheetByName('回報索引');
  if(idx&&idx.getLastRow()>1)
    idx.getRange(2,1,idx.getLastRow()-1,5).getValues().forEach(row=>{
      if(row[0])states[String(row[0])]=String(row[4]||'已回報');
    });
  ['public','publicClass'].forEach(type=>{
    reportSheets_(type).forEach(sh=>{
      if(sh.getLastRow()<2)return;
      ensureSchema_(sh,type);
      sh.getRange(2,1,sh.getLastRow()-1,headersFor_(type).length).getValues().forEach(row=>{
        const id=String(row[0]||'').trim();
        if(!id||states[id]==='已取消')return;
        const fields={};
        TYPES[type].fields.forEach((field,i)=>fields[field]=row[i+3]);
        const hall=String(fields.temple||'').trim(),area=String(fields.district||'').trim();
        if(!hall||!area)return;
        if(!result[hall])result[hall]={};
        result[hall][area]=true;
      });
    });
  });
  return Object.fromEntries(Object.entries(result).map(([hall,areas])=>[
    hall,Object.keys(areas).sort((a,b)=>a.localeCompare(b,'zh-Hant')).join('、')
  ]));
}
function awardDualExportRows_(awardRows,hallAreas){
  // 全部符合資格及歷史已領獎項都顯示；是否真的領過以「領獎紀錄」為準。
  // 上議題為同一資格清單的簡易呈現，不會創造新的領獎權利。
  const all=awardRows||[];
  const getArea=r=>String(r[3]||'').trim()||
    (String(r[1])==='公堂'?String((hallAreas||{})[String(r[2])]||''):'');
  const pending=all.filter(r=>String(r[8])==='待領獎');
  return {
    // 上議題：已領獎、待領獎及已領獎歷史均顯示，方便核對。
    agenda:all.map(r=>[getArea(r),r[2],
      AWARD_AGENDA_NAMES_[String(r[4])]||String(r[5]||''),r[8]]),
    // 頒獎：只提供尚未實際領取的獎項，不重覆安排已領獎者。
    ceremony:pending.map(r=>[r[2],getArea(r),r[4],r[5],r[6],r[7],r[8],r[9],r[10]])
  };
}

function awardPrepare_(ss,data){
  // 預先核對保護工作表，不能清空既有的領獎歷史。
  const ruleSheet=awardProtectedSheet_(ss,'獎項設定',AWARD_RULE_HEADERS);
  const claimSheet=awardProtectedSheet_(ss,'領獎紀錄',AWARD_CLAIM_HEADERS);
  const viewSchema=settlementSchema_(ss,'領獎區',AWARD_VIEW_HEADERS);
  const agendaSchema=settlementSchema_(ss,'領獎上議題',AWARD_AGENDA_HEADERS);
  const ceremonySchema=settlementSchema_(ss,'領獎頒獎',AWARD_CEREMONY_HEADERS);
  const rules=awardRules_(ss),claims=awardClaims_(ss);
  return {ruleSheet,claimSheet,viewSchema,agendaSchema,ceremonySchema,
    rules,claims,rows:awardCandidates_(data,rules,claims)};
}
function awardEnsureProtected_(ss,title,headers,existing){
  let sh=existing;
  if(!sh)sh=ss.insertSheet(title);
  if(sh.getLastRow()===0)sh.getRange(1,1,1,headers.length).setValues([headers]);
  sh.setFrozenRows(1);
  return sh;
}
function awardWrite_(ss,prepared){
  // Validate and assemble both outputs before any sheet is rewritten.
  const dual=awardDualExportRows_(prepared.rows,awardHallAreas_(ss));
  // Existing 3-column agenda sheets are backed up before the status column is added.
  if(prepared.agendaSchema.upgrade)backupSettlementBeforeUpgrade_(prepared.agendaSchema.sheet);
  // Preserve user-maintained rules; populate official PDF defaults only upon first creation.
  const shouldSeed=!prepared.ruleSheet||prepared.ruleSheet.getLastRow()<2;
  const rules=awardEnsureProtected_(ss,'獎項設定',AWARD_RULE_HEADERS,prepared.ruleSheet);
  if(shouldSeed)
    rules.getRange(2,1,AWARD_OFFICIAL_RULES.length,AWARD_RULE_HEADERS.length)
      .setValues(AWARD_OFFICIAL_RULES);
  awardEnsureProtected_(ss,'領獎紀錄',AWARD_CLAIM_HEADERS,prepared.claimSheet);
  settlementSheet_(ss,'領獎區',AWARD_VIEW_HEADERS,prepared.rows,prepared.viewSchema);
  settlementSheet_(ss,'領獎上議題',AWARD_AGENDA_HEADERS,dual.agenda,prepared.agendaSchema);
  // 只輸出待領獎項；已領獎的正式歷史留在「領獎區」和「領獎紀錄」。
  const ceremony=prepared.ceremonySchema.sheet;
  settlementSheet_(ss,'領獎頒獎',AWARD_CEREMONY_HEADERS,dual.ceremony,prepared.ceremonySchema);
  if(ceremony&&ceremony.isSheetHidden())ceremony.showSheet();
}
/** 管理員核發完成後才登記，永不因年度或下一次結算自動清除。 */
function registerAwardClaim(awardId,note){
  const admin=requireAdmin_(),key=String(awardId||'').trim();
  const lock=LockService.getScriptLock();lock.waitLock(30000);
  try{
    const ss=sheet_(),data=awardDataFromTotals_(ss),prepared=awardPrepare_(ss,data);
    const eligible=prepared.rows.find(r=>r[0]===key);
    if(!eligible)throw new Error('找不到目前符合資格的領獎對象，請先重新結算');
    if(prepared.claims[key])throw new Error('此人／堂號已領過此獎，不可重複領獎');
    const claims=awardEnsureProtected_(ss,'領獎紀錄',AWARD_CLAIM_HEADERS,prepared.claimSheet);
    claims.appendRow([key,eligible[1],safeRegionCell_(eligible[3]),safeRegionCell_(eligible[2]),eligible[4],
      safeRegionCell_(eligible[5]),new Date(),admin,safeText_(String(note||'').slice(0,500))]);
    // 保留領獎歷史，即使下次重新結算成績減少也不消失。
    auditSheet_().appendRow([new Date(),'award_claim','','',admin,'',
      JSON.stringify({key,recipient:eligible[2],award:eligible[5]}),'已登記領獎（永久紀錄）']);
    awardWrite_(ss,awardPrepare_(ss,awardDataFromTotals_(ss)));
    return {ok:true,awardId:key,recipient:eligible[2],award:eligible[5],status:'已領獎'};
  }finally{lock.releaseLock();}
}
function adminRegisterAwardClaimPrompt(){
  requireAdmin_();
  const ui=SpreadsheetApp.getUi(),entry=ui.prompt('登記領獎',
    '請從「領獎區」複製 A 欄領獎識別碼，貼在此處。此動作表示獎品已實際發給對方，且不得重複領同一獎。',
    ui.ButtonSet.OK_CANCEL);
  if(entry.getSelectedButton()!==ui.Button.OK)return;
  const key=entry.getResponseText().trim();
  // Before confirmation, validate eligibility and claimed status without mutations.
  const ss=sheet_(),prep=awardPrepare_(ss,awardDataFromTotals_(ss));
  const target=prep.rows.find(r=>r[0]===key);
  if(!target)throw new Error('此識別碼不在符合資格的領獎清單');
  if(prep.claims[key])throw new Error('此人／堂號已領取此獎');
  if(ui.alert('確認獎品已交付',
    '對象：'+target[3]+'／'+target[2]+'\n獎項：'+target[5]+'\n累計：'+target[6]+
    '\n\n確認已實際交付並永久記錄？',ui.ButtonSet.YES_NO)!==ui.Button.YES)return;
  const result=registerAwardClaim(key,'由管理員登記實際交付');
  ui.alert('領獎登記成功',result.recipient+'：'+result.award+'\n不會再次列為待領獎。',ui.ButtonSet.OK);
  return result;
}

/**
 * Manual, incremental award settlement.  Initial click creates a baseline;
 * later clicks read only newly appended source rows and approved change events.
 * No year filter is used.  Normal five-minute score settlement is independent.
 */
const AWARD_TOTAL_HEADERS=['對象','區域','姓名／堂號','個人渡眾','家壇渡眾',
  '禮行','義理','仁德','成全安堂回報','公堂渡眾',
  '公堂禮行','公堂義理','公堂仁德'];
const AWARD_CURSOR_HEADERS=['來源類別','已結算至來源列','結算時間'];
const AWARD_CLASS_HEADERS=['回報編號','區域','成全者','班員','班別','堂次'];

const AWARD_CLEAN_HEADERS=['回報編號','國別','單位','區域','佛堂堂號','農曆年月','農曆日','實際整理日期','回報人'];
const PREVIOUS_AWARD_CLEAN_CHECK_HEADERS=['區域','佛堂堂號','農曆年月','初一有效回報','十五有效回報','完整回報月份','核對狀態'];
const AWARD_CLEAN_CHECK_HEADERS=['區域','佛堂堂號','農曆年月','有效回報筆數','不同整理日期數','當月完成','核對狀態'];
// 舊回報容錯僅在「建立領獎整潔索引」時使用；不修改原始分頁，也不推算真正農曆日期。
// 例如 2027-1、2027/1 → 2027-01；2027-閏6 → 2027-閏06。
// 新回報表單仍依 validateCleanPeriod_ 要求正式標準格式。
function normalizeLegacyLunarMonth_(value){
  // Google Sheets might auto-convert a typed YYYY-M lunar label into a
  // Gregorian Date cell. Interpret only its displayed year/month; do not
  // derive an actual lunar calendar date from the Gregorian value.
  const raw=value instanceof Date
    ?(Number.isFinite(value.getTime())
      ?Utilities.formatDate(value,'Asia/Taipei','yyyy-MM')
      :'')
    :String(value===null||value===undefined?'':value).trim();
  const match=/^(20\d{2})[-\/](閏)?(\d{1,2})$/.exec(raw);
  if(!match)throw new Error('農曆年月格式不正確（原始資料：'+raw.slice(0,30)+'）；請管理員核對');
  const month=Number(match[3]);
  if(month<1||month>12)throw new Error('農曆月份必須為1至12（原始資料：'+raw.slice(0,30)+'）');
  return match[1]+'-'+(match[2]?'閏':'')+String(month).padStart(2,'0');
}
function awardCleanSet_(id,obj,records){
  const cleaned=Object.assign({},obj,{lunarMonth:normalizeLegacyLunarMonth_(obj.lunarMonth)});
  validateCleanPeriod_(cleaned);
  const row=[id,...['country','unit','district','temple','lunarMonth','lunarDay','eventDate','reporterName'].map(k=>String(cleaned[k]||'').trim())];
  if(row.slice(1).some(x=>!x))throw new Error('莊嚴淨土回報缺少必要欄位：'+id);
  records[id]=row;
}
function awardCleanRead_(ss){
  const sh=awardProtectedSheet_(ss,'領獎整潔回報索引',AWARD_CLEAN_HEADERS),records={};
  if(sh&&sh.getLastRow()>1)
    sh.getRange(2,1,sh.getLastRow()-1,AWARD_CLEAN_HEADERS.length).getValues().forEach(row=>{
      const id=String(row[0]||'').trim();if(!id)return;
      if(records[id])throw new Error('整潔回報索引重複回報編號：'+id);
      records[id]=row.map(String);
    });
  return {sheet:sh,records};
}
function awardCleanProgress_(records){
  // Two valid reports on two different actual cleaning dates in one reported lunar month.
  // Ignore any legacy first/fifteenth label when evaluating eligibility.
  const months={};
  Object.values(records).forEach(row=>{
    const [id,country,unit,area,temple,month,,date]=row;
    const key=JSON.stringify([country,unit,area,temple,month]);
    if(!months[key])months[key]={area,temple,month,ids:new Set(),dates:new Set()};
    const group=months[key];
    group.ids.add(id);
    // Distinct actual date guards against resubmitting the same cleaning twice.
    if(date)group.dates.add(String(date).trim());
  });
  const result=Object.values(months).map(group=>{
    const completed=group.dates.size>=2;
    return [group.area,group.temple,group.month,group.ids.size,group.dates.size,
      completed?1:0,completed?'當月已回報兩個不同整理日期（待核實）':'當月尚未完成兩次不同日期回報'];
  });
  result.sort((a,b)=>String(a[0]).localeCompare(String(b[0]),'zh-Hant')||
    String(a[1]).localeCompare(String(b[1]),'zh-Hant')||
    String(a[2]).localeCompare(String(b[2]),'zh-Hant'));
  return result;
}

// One index row per currently valid personal-class report. This lets later manual
// settlements process only new / approved-changed UUIDs without re-reading old raw tabs.
function awardClassRead_(ss){
  const sh=awardProtectedSheet_(ss,'領獎個人班出席索引',AWARD_CLASS_HEADERS),rows={};
  if(sh&&sh.getLastRow()>1)
    sh.getRange(2,1,sh.getLastRow()-1,AWARD_CLASS_HEADERS.length).getValues().forEach(row=>{
      const id=String(row[0]||'').trim();if(!id)return;
      if(rows[id])throw new Error('進階班出席索引重複回報編號：'+id);
      rows[id]=row.slice();
    });
  return {sheet:sh,rows};
}
function awardClassSet_(id,obj,classes){
  const level=String(obj.classType||'').trim(),session=Number(obj.session);
  if(!['禮行','義理','仁德'].includes(level)||!Number.isInteger(session)||session<1||session>24)
    throw new Error('個人進階班的班別或堂次不正確：'+id);
  const area=String(obj.district||'').trim(),mentor=String(obj.mentor||'').trim(),
    student=String(obj.student||'').trim();
  if(!area||!mentor||!student)throw new Error('個人進階班缺少區域／成全者／班員：'+id);
  classes[id]=[id,area,mentor,student,level,session];
}
function awardClassQualified_(classes){
  // Keep six-column historical award index untouched; resolve date, timestamp
  // and unit from original UUID records, then use the same precedence algorithm.
  const wanted=new Set(Object.keys(classes)),dataById={};
  if(!wanted.size)return [];
  reportSheets_('personalClass').forEach(sh=>{
    if(sh.getLastRow()<2)return;
    ensureSchema_(sh,'personalClass');
    const records=sh.getRange(2,1,sh.getLastRow()-1,headersFor_('personalClass').length).getValues();
    records.forEach(row=>{
      const id=String(row[0]||'').trim();
      if(!wanted.has(id))return;
      if(dataById[id])throw new Error('個人進階班原始回報 UUID 重複：'+id);
      const obj={};TYPES.personalClass.fields.forEach((key,i)=>obj[key]=row[i+3]);
      dataById[id]={obj,submittedAt:row[1]};
    });
  });
  const entries=Object.keys(classes).map(id=>{
    const source=dataById[id];
    if(!source)throw new Error('領獎進階班索引缺少原始回報：'+id);
    return {id,obj:source.obj,submittedAt:source.submittedAt};
  });
  const result={};
  qualifiedPersonalClassCounts_(entries).forEach(group=>{
    const key=awardKey_('個人',group.mentor,'',group.district);
    if(!result[key])result[key]={area:group.district,mentor:group.mentor,
      '禮行達標班員':0,'義理達標班員':0,'仁德達標班員':0};
    result[key][group.level+'達標班員']++;
  });
  return Object.values(result);
}

function awardDataFor_(rows,stamp,classes,cleanRecords){
  return {personal:rows.filter(r=>r[0]==='個人')
      .map(r=>[r[1],r[2],r[3],r[4],r[5],r[6],r[7],r[8]]),
    halls:rows.filter(r=>r[0]==='公堂')
      .map(r=>[r[2],r[9],r[10],r[11],r[12]]),
    personalClassQualified:awardClassQualified_(classes||{}),
    cleanProgress:awardCleanProgress_(cleanRecords||{}),stamp};
}

const AWARD_EVENT_HEADERS=['異動時間','回報編號','回報類別','異動類型','異動前JSON','異動後JSON'];
function awardSourceObject_(type,row){
  const obj={};
  TYPES[type].fields.forEach((k,i)=>obj[k]=row[i+3]);
  return obj;
}
function awardEffect_(type,obj,sign,totals){
  if(!obj||!TYPES[type])throw new Error('領獎增量資料類別不正確');
  const area=String(obj.district||'').trim();
  const name=String(obj[type==='personal'?'guide':type==='family'||type==='temple'?'host':
    type==='personalClass'?'mentor':'temple']||'').trim();
  if(!area||!String(obj.country||'').trim()||!String(obj.unit||'').trim())
    throw new Error('領獎增量資料缺少國別、單位或區域');
  if(!name)return; // Same convention as the four score settlement sheets.
  const kind=type==='public'||type==='publicClass'?'公堂':'個人';
  const key=awardKey_(kind,name,'',kind==='個人'?area:'');
  if(type==='cleanTemple'||type==='personalClass'||type==='publicClass')return; // 個人班由班員不同堂次達標索引統一計 1，不能逐筆加分。
  const score=['personalClass','temple'].includes(type)?1:Number(obj.count);
  if(!Number.isInteger(score)||score<0)throw new Error('領獎回報分數必須是非負整數');
  const classType=String(obj.classType||'').trim();
  const level=['禮行','義理','仁德'].indexOf(classType);
  if(['personalClass','publicClass'].includes(type)&&level<0)
    throw new Error('領獎進階班類別必須是禮行、義理、仁德');
  const at={personal:3,family:4,temple:8,public:9}[type]||
    (type==='personalClass'?5+level:10+level);
  if(!totals[key])totals[key]=[kind,kind==='個人'?area:'',name,0,0,0,0,0,0,0,0,0,0];
  totals[key][at]+=sign*score;
}
function awardTotalsRead_(ss){
  const sh=awardProtectedSheet_(ss,'領獎累計',AWARD_TOTAL_HEADERS),totals={};
  if(sh&&sh.getLastRow()>1)
    sh.getRange(2,1,sh.getLastRow()-1,AWARD_TOTAL_HEADERS.length).getValues().forEach(row=>{
      if(!String(row[0]||'').trim())return;
      const key=awardKey_(row[0],row[2],'',row[1]);
      if(totals[key])throw new Error('領獎累計有重複身分，請管理員核對：'+key);
      const numbers=row.slice(3).map(Number);
      if(numbers.some(n=>!Number.isInteger(n)||n<0))
        throw new Error('領獎累計含有不合法數字，請先核對：'+key);
      totals[key]=[String(row[0]),String(row[1]),String(row[2]),...numbers];
    });
  return {sheet:sh,totals};
}
function awardDataFromTotals_(ss){
  const cursor=awardProtectedSheet_(ss,'領獎結算游標',AWARD_CURSOR_HEADERS);
  if(!cursor||cursor.getLastRow()<2)
    throw new Error('尚未按「立即結算到現在」建立領獎累計基準');
  const rows=Object.values(awardTotalsRead_(ss).totals);
  const classes=awardClassRead_(ss).rows,clean=awardCleanRead_(ss).records;
  return awardDataFor_(rows,
    String(cursor.getRange(2,3,1,1).getDisplayValues()[0][0]||''),classes,clean);
}
function awardEventSheet_(ss){
  return awardProtectedSheet_(ss,'領獎異動紀錄',AWARD_EVENT_HEADERS);
}
function awardApprovedChange_(id,type,action,before,after){
  const ss=sheet_(),sh=awardEventSheet_(ss)||ss.insertSheet('領獎異動紀錄');
  if(sh.getLastRow()===0)sh.getRange(1,1,1,AWARD_EVENT_HEADERS.length).setValues([AWARD_EVENT_HEADERS]);
  sh.appendRow([new Date(),id,type,action,JSON.stringify(before),JSON.stringify(after)]);
}
function awardIncrementRows_(ss,cursors,initial,totals,classes,clean){
  const sources=Object.keys(TYPES),newIds=new Set(),next={};
  let processed=0;
  // Only the first click scans the historical index for canceled reports.
  const states={};
  if(initial){
    const idx=ss.getSheetByName('回報索引');
    if(idx&&idx.getLastRow()>1)
      idx.getRange(2,1,idx.getLastRow()-1,5).getValues()
        .forEach(r=>{if(r[0])states[String(r[0])]=String(r[4]);});
  }
  for(const type of sources){
    for(const sh of reportSheets_(type)){
      const sourceKey=type+'|'+sh.getName();
      const old=initial?1:Number(cursors[sourceKey]||
        (sh.getName()===TYPES[type].sheet?cursors[type]:0)||1);
      const last=sh.getLastRow();
      if(last<old)throw new Error('「'+sh.getName()+'」資料列數減少，請檢查是否有人刪除舊回報');
      next[sourceKey]=last;
      if(last<2)continue;
      const headers=headersFor_(type),got=sh.getRange(1,1,1,headers.length).getDisplayValues()[0];
      if(headers.some((h,i)=>h!==got[i]))
        throw new Error('「'+sh.getName()+'」表頭不符，停止領獎結算');
      if(last<=old)continue;
      const rows=sh.getRange(old+1,1,last-old,headers.length).getValues();
      rows.forEach(row=>{
        const id=String(row[0]||'').trim();if(!id)return;
        if(newIds.has(id))throw new Error('新回報 UUID 重複：'+id);
        newIds.add(id);
        const status=initial?states[id]:(()=>{
          const indexed=findIndex_(id);
          return indexed?String(indexed.values[4]):'已回報';
        })();
        if(status!=='已取消'){
          const obj=awardSourceObject_(type,row);
          awardEffect_(type,obj,1,totals);
          if(type==='personalClass')awardClassSet_(id,obj,classes);
          if(type==='cleanTemple')awardCleanSet_(id,obj,clean);
        }
        processed++;
      });
    }
  }
  // If a source tab disappears, never silently drop it from the incremental baseline.
  if(!initial)Object.keys(cursors).forEach(k=>{
    if(k.includes('|')&&!Object.prototype.hasOwnProperty.call(next,k))
      throw new Error('領獎游標記錄的年度原始分頁已不存在：'+k+'，請先檢查或重建');
  });
  // Each administrator-approved edit/cancel is recorded after its source write.
  const event=awardEventSheet_(ss),eventLast=event?event.getLastRow():1;
  const oldEvent=initial?eventLast:Number(cursors.EVENTS||1);
  if(eventLast<oldEvent)throw new Error('領獎異動紀錄被縮短，必須人工核對');
  next.EVENTS=eventLast;
  next.SCORE_RULES_VERSION=3;
  let corrected=0;
  if(!initial&&event&&eventLast>oldEvent){
    event.getRange(oldEvent+1,1,eventLast-oldEvent,AWARD_EVENT_HEADERS.length)
      .getValues().forEach(row=>{
        const id=String(row[1]||'').trim(),type=String(row[2]),action=String(row[3]);
        if(!id||newIds.has(id))return; // new rows already reflect their latest state
        if(!TYPES[type]||!['modify','cancel'].includes(action))
          throw new Error('領獎異動紀錄的類型或操作不正確');
        const before=JSON.parse(String(row[4]||'{}'));
        const after=JSON.parse(String(row[5]||'{}'));
        awardEffect_(type,before,-1,totals);
        if(action==='modify')awardEffect_(type,after,1,totals);
        if(type==='personalClass'){
          delete classes[id];
          if(action==='modify')awardClassSet_(id,after,classes);
        }
        if(type==='cleanTemple'){
          delete clean[id];
          if(action==='modify')awardCleanSet_(id,after,clean);
        }
        corrected++;
      });
  }
  // 每次從公堂進階班來源計算達標累計最大值；舊缺堂次回報不計入。
  Object.values(totals).forEach(row=>{
    if(row[0]==='公堂'){row[10]=0;row[11]=0;row[12]=0;}
  });
  const verifiedPublicClass=[];
  reportSheets_('publicClass').forEach(sh=>{
    if(sh.getLastRow()<2)return;
    ensureSchema_(sh,'publicClass');
    sh.getRange(2,1,sh.getLastRow()-1,headersFor_('publicClass').length).getValues().forEach(row=>{
      const id=String(row[0]||'').trim();
      if(!id)return;
      const idx=findIndex_(id);
      if(idx&&String(idx.values[4])==='已取消')return;
      verifiedPublicClass.push(awardSourceObject_('publicClass',row));
    });
  });
  Object.entries(maxQualifiedPublicClass_(verifiedPublicClass)).forEach(([key,count])=>{
    const [hall,level]=JSON.parse(key),tKey=awardKey_('公堂',hall,'','');
    if(!totals[tKey])totals[tKey]=['公堂','',hall,0,0,0,0,0,0,0,0,0,0];
    totals[tKey][10+CLASS_LEVELS.indexOf(level)]=count;
  });
  // 從完整有效的班員堂次索引重算個人班達標人數，取代舊版逐筆計分。
  Object.values(totals).forEach(r=>{if(r[0]==='個人'){r[5]=0;r[6]=0;r[7]=0;}});
  awardClassQualified_(classes).forEach(group=>{
    const key=awardKey_('個人',group.mentor,'',group.area);
    if(!totals[key])totals[key]=['個人',group.area,group.mentor,0,0,0,0,0,0,0,0,0,0];
    totals[key][5]=group['禮行達標班員'];
    totals[key][6]=group['義理達標班員'];
    totals[key][7]=group['仁德達標班員'];
  });
  const rows=Object.values(totals).filter(r=>r.slice(3).some(n=>n!==0));
  if(rows.some(r=>r.slice(3).some(n=>n<0||!Number.isInteger(n))))
    throw new Error('領獎增量計算結果出現負數，停止更新；可能有未記錄的舊異動');
  rows.sort((a,b)=>String(a[0]).localeCompare(String(b[0]),'zh-Hant')||
    String(a[1]).localeCompare(String(b[1]),'zh-Hant')||
    String(a[2]).localeCompare(String(b[2]),'zh-Hant'));
  return {rows,next,processed,corrected};
}
function settleAwardsNow(){
  const admin=requireAdmin_();
  const lock=LockService.getScriptLock();lock.waitLock(30000);
  try{
    const ss=sheet_();
    const cursor=awardProtectedSheet_(ss,'領獎結算游標',AWARD_CURSOR_HEADERS);
    const initial=!cursor||cursor.getLastRow()<2;
    const cursors={};
    if(!initial)cursor.getRange(2,1,cursor.getLastRow()-1,AWARD_CURSOR_HEADERS.length)
      .getValues().forEach(r=>{if(r[0])cursors[String(r[0])]=Number(r[1]);});
    if(!initial&&Number(cursors.SCORE_RULES_VERSION)!==3)
      throw new Error('公堂進階班堂次與累計人數規則已更新，請先備份並由管理員執行「重建領獎累計（修復用）」，以免沿用舊式累計');
    if(!initial&&(!Number.isInteger(cursors.EVENTS)||cursors.EVENTS<1||
      Object.values(cursors).some(n=>!Number.isInteger(n)||n<1)))
      throw new Error('領獎結算游標不完整，已停止以免重複計算');
    const current=awardTotalsRead_(ss);
    if(initial&&current.sheet&&current.sheet.getLastRow()>1)
      throw new Error('存在舊領獎累計但沒有游標，請使用修復功能重建');
    const totals=initial?{}:current.totals;
    const classState=awardClassRead_(ss);
    if(!initial&&!classState.sheet)throw new Error('進階班出席索引遺失，請執行重建領獎累計');
    const classes=initial?{}:classState.rows;
    const cleanState=awardCleanRead_(ss);
    if(!initial&&!cleanState.sheet)
      throw new Error('莊嚴淨土回報索引尚未建立，請使用重建領獎累計（保留已領獎紀錄）');
    const clean=initial?{}:cleanState.records;
    const delta=awardIncrementRows_(ss,cursors,initial,totals,classes,clean);
    const stamp=Utilities.formatDate(new Date(),'Asia/Taipei','yyyy/MM/dd HH:mm:ss');
    const awardData=awardDataFor_(delta.rows,stamp,classes,clean);
    const prepared=awardPrepare_(ss,awardData);
    const totalSchema=settlementSchema_(ss,'領獎累計',AWARD_TOTAL_HEADERS);
    const classSchema=settlementSchema_(ss,'領獎個人班出席索引',AWARD_CLASS_HEADERS);
    settlementSheet_(ss,'領獎累計',AWARD_TOTAL_HEADERS,delta.rows,totalSchema);
    settlementSheet_(ss,'領獎個人班出席索引',AWARD_CLASS_HEADERS,Object.values(classes),classSchema);
    settlementSheet_(ss,'領獎整潔回報索引',AWARD_CLEAN_HEADERS,Object.values(clean),
      settlementSchema_(ss,'領獎整潔回報索引',AWARD_CLEAN_HEADERS));
    settlementSheet_(ss,'莊嚴淨土回報核對',AWARD_CLEAN_CHECK_HEADERS,awardData.cleanProgress,
      settlementSchema_(ss,'莊嚴淨土回報核對',AWARD_CLEAN_CHECK_HEADERS));
    awardWrite_(ss,prepared);
    const cursorRows=Object.keys(delta.next).map(k=>[k,delta.next[k],stamp]);
    settlementSheet_(ss,'領獎結算游標',AWARD_CURSOR_HEADERS,cursorRows,
      {sheet:cursor,upgrade:false});
    auditSheet_().appendRow([new Date(),'award_increment','','',admin,'',
      JSON.stringify({initial,newReports:delta.processed,approvedChanges:delta.corrected,awards:prepared.rows.length}),
      '手動增量結算領獎，未改動原始成績及領獎紀錄']);
    return {ok:true,initial,newReports:delta.processed,
      approvedChanges:delta.corrected,recipients:delta.rows.length,awards:prepared.rows.length,stamp};
  }finally{lock.releaseLock();}
}
// The actual one-click button is shown only to authorized spreadsheet admins.
function adminOpenAwardSettlementPanel(){
  requireAdmin_();
  const html=[
    '<!doctype html><html lang="zh-Hant"><head><meta charset="utf-8">',
    '<style>body{font:15px system-ui,"Noto Sans TC",sans-serif;color:#203c31;padding:17px;line-height:1.7}',
    'button{padding:13px 22px;background:#225640;color:white;border:0;border-radius:9px;font-weight:bold;cursor:pointer;width:100%}',
    'button:disabled{opacity:.55;cursor:wait}p{font-size:14px}#result{white-space:pre-wrap;margin-top:16px;font-size:14px}</style>',
    '</head><body><h3>手動領獎結算</h3>',
    '<p>第一次建立所有歷史回報的累計基準。之後只加入新回報、扣除或補上已核准修改與取消的差額。個人以「區域＋姓名」辨識，不分年度。</p>',
    '<p><b>這個按鈕只計算領獎名單，不表示已發獎。</b> 領取後仍須由管理員另行登記。</p>',
    '<button id="run" type="button">立即結算到現在</button><div id="result" role="status" aria-live="polite"></div>',
    '<script>',
    'document.getElementById("run").onclick=function(){',
    'var button=this,out=document.getElementById("result");button.disabled=true;out.textContent="正在結算，請勿重複點擊…";',
    'google.script.run.withSuccessHandler(function(r){',
    'out.textContent=(r.initial?"首次建立累計基準":"已完成增量結算")+"\\n新增回報："+r.newReports+" 筆\\n核准異動："+r.approvedChanges+" 筆\\n領獎列數："+r.awards+" 筆\\n結算時間："+r.stamp;',
    'button.disabled=false;',
    '}).withFailureHandler(function(e){out.textContent="結算失敗："+(e.message||e)+"\\n請確認錯誤後必要時重建領獎累計。";button.disabled=false;}).settleAwardsNow();',
    '};',
    '</script></body></html>'
  ].join('');
  SpreadsheetApp.getUi().showModalDialog(HtmlService.createHtmlOutput(html).setWidth(460).setHeight(340),'領獎結算');
}
function adminSettleAwardsPrompt(){
  requireAdmin_();
  const ui=SpreadsheetApp.getUi();
  if(ui.alert('立即結算領獎名單',
    '第一次建立累計基準；下一次只處理新回報及核准異動。所有成績不分年度，按「區域＋姓名」辨識個人。確定更新領獎區？',
    ui.ButtonSet.YES_NO)!==ui.Button.YES)return;
  const result=settleAwardsNow();
  ui.alert('領獎結算完成',
    (result.initial?'首次建立累計基準':'增量結算')+'\\n新增回報：'+result.newReports+
    ' 筆\\n核准異動：'+result.approvedChanges+' 筆\\n領獎名單：'+result.awards+' 筆',
    ui.ButtonSet.OK);
  return result;
}
function adminRebuildAwardTotalsPrompt(){
  requireAdmin_();
  const ui=SpreadsheetApp.getUi();
  if(ui.alert('修復／重建領獎累計',
    '僅當資料游標損壞或手動更改原始成績時使用。會從頭讀取全部六種回報，重建累計與游標，但不會刪除領獎紀錄。確定嗎？',
    ui.ButtonSet.YES_NO)!==ui.Button.YES)return;
  const lock=LockService.getScriptLock();lock.waitLock(30000);
  try{
    const ss=sheet_(),cursor=awardProtectedSheet_(ss,'領獎結算游標',AWARD_CURSOR_HEADERS);
    const totals={},classes={},clean={},delta=awardIncrementRows_(ss,{},true,totals,classes,clean),
      stamp=Utilities.formatDate(new Date(),'Asia/Taipei','yyyy/MM/dd HH:mm:ss');
    const data=awardDataFor_(delta.rows,stamp,classes,clean);
    const prepared=awardPrepare_(ss,data);
    const total=settlementSchema_(ss,'領獎累計',AWARD_TOTAL_HEADERS);
    settlementSheet_(ss,'領獎累計',AWARD_TOTAL_HEADERS,delta.rows,total);
    settlementSheet_(ss,'領獎個人班出席索引',AWARD_CLASS_HEADERS,Object.values(classes),
      settlementSchema_(ss,'領獎個人班出席索引',AWARD_CLASS_HEADERS));
    settlementSheet_(ss,'領獎整潔回報索引',AWARD_CLEAN_HEADERS,Object.values(clean),
      settlementSchema_(ss,'領獎整潔回報索引',AWARD_CLEAN_HEADERS));
    settlementSheet_(ss,'莊嚴淨土回報核對',AWARD_CLEAN_CHECK_HEADERS,data.cleanProgress,
      settlementSchema_(ss,'莊嚴淨土回報核對',AWARD_CLEAN_CHECK_HEADERS));
    awardWrite_(ss,prepared);
    settlementSheet_(ss,'領獎結算游標',AWARD_CURSOR_HEADERS,
      Object.keys(delta.next).map(k=>[k,delta.next[k],stamp]),{sheet:cursor,upgrade:false});
    ui.alert('領獎基準重建完成','共計算 '+delta.processed+' 筆原始回報，歷史領獎紀錄未刪除。',ui.ButtonSet.OK);
    return {ok:true,reports:delta.processed};
  }finally{lock.releaseLock();}
}
function recalculateScores(options){
  const admin=requireAdmin_();
  const lock=LockService.getScriptLock();lock.waitLock(30000);
  try{
    const ss=sheet_(),data=settlementRows_();
    // 領獎名單只由管理員手動結算，不受五分鐘自動成績結算影響。
    // 四個目標都先檢查表頭，再修改任何結算資料。
    const specs=[
      ['個人成績結算',SETTLEMENT_PERSON_HEADERS,data.personal],
      ['公堂成績結算',SETTLEMENT_PUBLIC_HEADERS,data.publicPeople],
      ['公堂總成績結算',SETTLEMENT_HALL_HEADERS,data.halls],
      ['區域成績結算',SETTLEMENT_REGION_HEADERS,data.regional]
    ].map(entry=>({name:entry[0],headers:entry[1],rows:entry[2],
      schema:settlementSchema_(ss,entry[0],entry[1])}));
    // 先備份所有需要升級的舊結算表，保留上一版的結果。
    specs.filter(x=>x.schema.upgrade).forEach(x=>backupSettlementBeforeUpgrade_(x.schema.sheet));
    specs.forEach(x=>settlementSheet_(ss,x.name,x.headers,x.rows,x.schema));
    if(!options||!options.silent)
      auditSheet_().appendRow([new Date(),'settlement_refresh','','',admin,'',JSON.stringify({
        people:data.personal.length,publicPeople:data.publicPeople.length,halls:data.halls.length,regions:data.regional.length,pending:data.pendingCount,
        legacyWithoutIndex:data.missingIndex
      }),'重新結算個人與區域成績；原始紀錄未更動']);
    return {ok:true,personalRows:data.personal.length,publicRows:data.publicPeople.length,hallRows:data.halls.length,regionalRows:data.regional.length,
      pendingCount:data.pendingCount,missingIndex:data.missingIndex,updatedAt:data.stamp};
  }finally{lock.releaseLock();}
}
function adminRecalculateScoresPrompt(){
  requireAdmin_();
  const ui=SpreadsheetApp.getUi();
  const yes=ui.alert('重新結算成績',
    '將建立／更新「個人成績結算」、「公堂成績結算」、「公堂總成績結算」及「區域成績結算」四個衍生分頁。已核准取消的回報不計入；未完成審核的申請仍以目前原始成績統計。原始成績、照片、索引不會刪除。確定嗎？',
    ui.ButtonSet.YES_NO);
  if(yes!==ui.Button.YES)return {ok:false,cancelled:true};
  try{
    const result=recalculateScores();
    ui.alert('結算完成',
      '個人成績：'+result.personalRows+' 列\n公堂成績：'+result.publicRows+' 列\n公堂總成績：'+result.hallRows+' 列\n區域：'+result.regionalRows+
      ' 區\n待審核申請：'+result.pendingCount+
      ' 筆\n無索引舊回報：'+result.missingIndex+
      ' 筆\n更新：'+result.updatedAt+
      '\n\n請至「個人成績結算」、「公堂成績結算」及「區域成績結算」查看。',
      ui.ButtonSet.OK);
    return result;
  }catch(err){
    ui.alert('結算未完成',String(err.message||err)+'\n請檢查成績分頁，不要手動刪除舊資料。',ui.ButtonSet.OK);
    throw err;
  }
}


/**
 * Run once as a spreadsheet administrator to authorize an installable time
 * trigger. A scheduled trigger runs as its installer (never as an anonymous
 * reporter); no publicly callable web action is provided.
 */
function installAutoSettlement(){
  requireAdmin_();
  const props=PropertiesService.getScriptProperties();
  // recalculateScores() already acquires ScriptLock; avoid nesting the same lock.
  const active=ScriptApp.getProjectTriggers().filter(t=>t.getHandlerFunction()==='autoRecalculateScores_');
  {
    if(active.length)return {ok:true,created:false,count:active.length,message:'已存在自動結算排程，無須重複建立'};
    // First calculate and validate both tables, then create a trigger.
    recalculateScores({silent:true});
    ScriptApp.newTrigger('autoRecalculateScores_').timeBased().everyMinutes(5).create();
    props.setProperty('AUTO_SETTLEMENT_INTERVAL_MIN','5');
    return {ok:true,created:true,count:1,message:'已啟用每5分鐘自動更新個人／區域成績'};
  }
}
function autoRecalculateScores_(){
  // Scheduled handler, not a public web action. Any failure surfaces in Apps
  // Script's trigger execution logs / failure emails; never discard the data.
  return recalculateScores({silent:true});
}
function adminInstallAutoSettlementPrompt(){
  requireAdmin_();
  const ui=SpreadsheetApp.getUi();
  const choice=ui.alert('啟用自動成績結算',
    '將授權 Apps Script 每5分鐘重新計算「個人成績結算」、「公堂成績結算」、「公堂總成績結算」和「區域成績結算」，無須手動按重新結算。首次啟用會先執行結算。\n不會更動原始成績或照片。\n確定啟用嗎？',
    ui.ButtonSet.YES_NO);
  if(choice!==ui.Button.YES)return {ok:false,cancelled:true};
  try{
    const result=installAutoSettlement();
    ui.alert('自動結算設定',result.message+
      '\n未來的新回報、核准修改、核准取消會在下一次排程更新（約5分鐘內，實際以Google排程為準）。',
      ui.ButtonSet.OK);
    return result;
  }catch(err){
    ui.alert('啟用失敗',String(err.message||err)+
      '\n請確認執行帳號有 Apps Script 觸發器及原始試算表權限。',ui.ButtonSet.OK);
    throw err;
  }
}


/** 管理員批次工具；僅供容器內的對話框呼叫，不加入公開 API。 */
function adminBatchNote_(note){
  const s=String(note||'').trim();
  if(s.length<4||s.length>500)throw new Error('請填寫4至500字的處理說明');
  return s;
}
function adminBatchUuid_(id){
  const s=String(id||'').trim();
  if(!/^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/i.test(s))
    throw new Error('回報／申請編號格式不正確');
  return s;
}
function adminBatchLabels_(type){
  return Object.assign({},FIELD_HEADERS,TYPE_LABELS[type]||{});
}
function adminBatchFingerprint_(type,values,photos,version){
  return JSON.stringify([type,version,TYPES[type].fields.map(k=>String(values[k]===undefined?'':values[k])),photos]);
}
function adminBatchRequestFingerprint_(r){
  return JSON.stringify(r.slice(0,8).map(x=>String(x)));
}
function adminBatchIndexMap_(){
  const sh=indexSheet_(),map={};
  if(sh.getLastRow()>1)sh.getRange(2,1,sh.getLastRow()-1,6).getValues().forEach(r=>{
    if(r[0]){
      const id=String(r[0]);
      if(map[id])throw new Error('回報索引內有重複編號，請先健檢');
      map[id]={type:String(r[1]),state:String(r[4]),version:Number(r[5])};
    }
  });
  return map;
}
function adminBatchReviewList(){
  requireAdmin_();requireSecuritySetup_();
  const idx=adminBatchIndexMap_(),sh=changeSheet_();
  const rows=sh.getLastRow()>1?sh.getRange(2,1,sh.getLastRow()-1,CHANGE_HEADERS.length).getValues():[];
  const items=rows.filter(r=>String(r[8])==='待審核').map(r=>{
    const base={id:String(r[0]),reportId:String(r[1]),action:String(r[2]),reason:String(r[6]||''),submitted:r[9] instanceof Date?Utilities.formatDate(r[9],'Asia/Taipei','yyyy/MM/dd HH:mm:ss'):String(r[9]),fingerprint:adminBatchRequestFingerprint_(r)};
    try{
      const i=idx[base.reportId],type=i&&i.type;
      if(!i||!TYPES[type])throw new Error('找不到有效的原始索引');
      const fields=JSON.parse(String(r[4])),patch=JSON.parse(String(r[5])),photos=JSON.parse(String(r[7]||'[]'));
      if(!fields||typeof fields!=='object'||Array.isArray(fields)||!patch||typeof patch!=='object'||Array.isArray(patch)||!Array.isArray(photos))throw new Error('申請內容格式錯誤');
      if(!['modify','cancel'].includes(base.action)||Object.keys(patch).some(k=>!TYPES[type].fields.includes(k)))throw new Error('申請類型或欄位無效');
      const labels=adminBatchLabels_(type);
      const changes=base.action==='cancel'?['取消整筆回報，保留原始資料']:Object.keys(patch).map(k=>(labels[k]||k)+'：'+String(fields[k]??'')+' → '+String(patch[k]??''));
      if(photos.length)changes.push('替換照片 '+photos.length+' 張');
      return Object.assign(base,{type,label:TYPES[type].sheet,fields,labels,changes,photos,
        blocked:i.state==='已取消'?'原回報已取消':Number(r[3])!==i.version?'原始版本已變更，請重新核對':''});
    }catch(err){return Object.assign(base,{label:'資料異常',fields:{},labels:{},changes:[],photos:[],blocked:String(err.message||err)});}
  });
  return {items,types:Object.keys(TYPES).map(k=>({key:k,label:TYPES[k].sheet}))};
}
function adminBatchSearchReports(query,typeFilter){
  requireAdmin_();requireSecuritySetup_();
  const q=String(query||'').trim().toLowerCase(),filter=String(typeFilter||'');
  if(!q||q.length>120)throw new Error('請輸入1至120字的姓名、單位、區域或回報編號');
  if(filter&&!TYPES[filter])throw new Error('回報類別不正確');
  const idx=adminBatchIndexMap_(),cs=changeSheet_(),pending=new Set();
  if(cs.getLastRow()>1)cs.getRange(2,1,cs.getLastRow()-1,9).getValues().forEach(r=>{
    if(String(r[8])==='待審核')pending.add(String(r[1]));
  });
  const items=[],seen=new Set();let total=0;
  const types=filter?[filter]:Object.keys(TYPES),tokens=q.split(/\s+/);
  types.forEach(type=>reportSheets_(type).forEach(sh=>{
    if(sh.getLastRow()<2)return;
    ensureSchema_(sh,type);
    const rows=sh.getRange(2,1,sh.getLastRow()-1,headersFor_(type).length).getValues();
    rows.forEach(r=>{
      const id=String(r[0]||'').trim();if(!id)return;
      const fields={};
      TYPES[type].fields.forEach((k,i)=>{
        const v=r[i+3];fields[k]=v instanceof Date?Utilities.formatDate(v,'Asia/Taipei','yyyy-MM-dd'):String(v===null||v===undefined?'':v);
      });
      const hay=[id,...Object.values(fields),TYPES[type].sheet].join(' ').toLowerCase();
      if(!tokens.every(t=>hay.includes(t)))return;
      if(seen.has(id))throw new Error('查詢結果有重複回報編號，請先健檢：'+id);
      seen.add(id);total++;
      if(items.length>=150)return;
      const i=idx[id],version=i?i.version:0,photos=String(r[r.length-1]||'').split('\n').filter(Boolean);
      const blocked=i&&i.type!==type?'索引類別與原始資料不一致':i&&i.state==='已取消'?'已取消':pending.has(id)?'已有待審核申請，請從批次審核處理':'';
      items.push({id,type,label:TYPES[type].sheet,sheet:sh.getName(),fields,labels:adminBatchLabels_(type),photos,version,
        status:i?i.state:'舊版未建索引',blocked,fingerprint:adminBatchFingerprint_(type,fields,photos,version)});
    });
  }));
  return {items,total,types:Object.keys(TYPES).map(k=>({key:k,label:TYPES[k].sheet}))};
}
function adminBatchTypes(){
  requireAdmin_();return Object.keys(TYPES).map(k=>({key:k,label:TYPES[k].sheet}));
}
function adminBatchApply(mode,entries,note){
  const admin=requireAdmin_();requireSecuritySetup_();note=adminBatchNote_(note);
  if(!['review','direct'].includes(mode)||!Array.isArray(entries)||!entries.length||entries.length>10)throw new Error('單次後端處理限1至10筆');
  const ids=entries.map(e=>adminBatchUuid_(e&&e.id));
  if(new Set(ids).size!==ids.length)throw new Error('同一筆不可重複選取');
  const results=[];
  entries.forEach((entry,i)=>{
    const id=ids[i];let locked=false,requestId='',writeStarted=false;
    const lock=LockService.getScriptLock();
    try{
      lock.waitLock(30000);locked=true;
      if(mode==='review'){
        if(!['approve','reject'].includes(entry.action))throw new Error('審核選項不正確');
        const cs=changeSheet_(),last=cs.getLastRow();
        const hit=last>1?cs.getRange(2,1,last-1,1).createTextFinder(id).matchEntireCell(true).findNext():null;
        if(!hit)throw new Error('找不到申請');
        const r=cs.getRange(hit.getRow(),1,1,CHANGE_HEADERS.length).getValues()[0];
        if(String(r[8])!=='待審核')throw new Error('此申請已處理');
        if(adminBatchRequestFingerprint_(r)!==entry.fingerprint)throw new Error('申請內容已變更，請重新整理');
        requestId=id;
        const detail=adminReviewDetails_(id);
        if(detail.stale)throw new Error('原始資料／版本已變更，請重新核對');
        const currentIndex=findIndex_(String(r[1]));
        if(!currentIndex||String(currentIndex.values[4])==='已取消')throw new Error('原回報已取消或索引不存在');
        writeStarted=true;
        reviewChangeRequestLocked_(id,entry.action,note,admin);
      }else{
        const action=String(entry.action||'');
        if(!['modify','cancel'].includes(action))throw new Error('更正選項不正確');
        let idx=findIndex_(id);
        if(idx&&String(idx.values[4])==='已取消')throw new Error('已取消的回報不可再修改或取消');
        if(pendingChange_(id))throw new Error('已有待審核申請，請使用批次審核');
        const source=regionalReportSource_(id,idx),type=source.type,report=source.report;
        const version=idx?Number(idx.values[5]):0;
        if(adminBatchFingerprint_(type,report.values,report.photos,version)!==entry.fingerprint)throw new Error('原始資料已更新，請重新查詢');
        const patch=action==='modify'?entry.patch:{};
        if(action==='modify'){
          validateChange_(type,report.values,patch);
          if(Object.keys(patch).every(k=>String(patch[k])===String(report.values[k])))throw new Error('沒有實際更正的欄位');
        }
        // 直接更正歷史回報時，沿用既有區域申請的安全補索引方式。
        if(!idx){
          writeStarted=true;
          const secret=issueSecret_(),now=new Date();
          auditSheet_().appendRow([now,'admin_batch_legacy_index',id,'',admin,'','','批次更正前補建舊回報索引；不更動原成績']);
          indexSheet_().appendRow([id,type,secret.salt,secret.hash,'已回報',1,now,now]);
          idx=findIndex_(id);
          if(!idx)throw new Error('補建回報索引失敗，請先健檢');
        }
        requestId=Utilities.getUuid();
        writeStarted=true;
        changeSheet_().appendRow([requestId,id,action,Number(idx.values[5]),JSON.stringify(report.values),JSON.stringify(patch),
          safeText_('[管理員直接批次處理] '+note),JSON.stringify([]),'待審核',new Date(),'','','']);
        markReportStatusSafely_(type,id,'待審核',action==='cancel'?'取消':'修改');
        reviewChangeRequestLocked_(requestId,'approve',note,admin);
      }
      results.push({id,requestId,ok:true,message:mode==='review'?(entry.action==='approve'?'已核准':'已拒絕'):(entry.action==='cancel'?'已取消':'已更正')});
    }catch(err){
      results.push({id,requestId,ok:false,needsCheck:writeStarted,message:String(err.message||err)+(writeStarted?'；請先檢查修改申請與操作紀錄，勿直接重送':'')});
    }finally{if(locked)lock.releaseLock();}
  });
  return results;
}
function adminOpenBatchReview(){adminOpenBatchPanel_('review');}
function adminOpenBatchDirect(){adminOpenBatchPanel_('direct');}
function adminOpenBatchPanel_(mode){
  // 從試算表選單執行完整授權檢查，避免將授權提示延遲至 HTML RPC。
  ScriptApp.requireAllScopes(ScriptApp.AuthMode.FULL);
  requireAdmin_();requireSecuritySetup_();
  const html=HtmlService.createHtmlOutput(adminBatchPanelHtml_().replace('__BATCH_MODE__',mode)).setWidth(1120).setHeight(740);
  SpreadsheetApp.getUi().showModalDialog(html,mode==='review'?'批次審核修改／取消申請':'管理員批次更正／取消回報');
}

function adminBatchPanelHtml_(){return "<!doctype html><html lang=\"zh-Hant\"><head><meta charset=\"utf-8\"><base target=\"_blank\"><style>\n*{box-sizing:border-box}body{margin:0;padding:16px 20px;font:14px system-ui,\"Noto Sans TC\",sans-serif;color:#24332c;background:#f7f9f7}h2{font-size:19px;margin:0 0 8px}p{margin:6px 0 12px;line-height:1.55;color:#54665d}button,input,select,textarea{font:inherit}button{background:#22664c;color:white;border:1px solid #22664c;border-radius:7px;padding:9px 13px;cursor:pointer}button.secondary{background:white;color:#253e32;border-color:#ccd9d0}button.danger{background:#a14141;border-color:#a14141}button:disabled{opacity:.5;cursor:not-allowed}input,select,textarea{padding:8px;border:1px solid #c7d3ca;border-radius:6px;background:white;min-width:0;color:#24332c}input[type=checkbox]{width:17px;height:17px;accent-color:#22664c}textarea{width:100%;resize:vertical;min-height:52px}.top,.tools,.actions{display:flex;align-items:center;gap:10px;flex-wrap:wrap}.top input{flex:1;min-width:160px}.actions{justify-content:flex-end}.summary{font-weight:600;color:#22664c;flex:1}.list{max-height:408px;overflow:auto;margin:10px 0;border:1px solid #d8e1da;border-radius:9px;background:white}.item{padding:12px;border-bottom:1px solid #e4ebe6}.item:last-child{border-bottom:0}.head{display:flex;gap:8px;align-items:center}.head strong{flex:1;font-size:15px}.label{font-size:12px;border-radius:5px;background:#edf4ef;padding:4px 7px;color:#315942}.warning{color:#984134;font-size:13px}.muted{font-size:12px;color:#607368;word-break:break-all}.change{margin:6px 0 3px 26px;white-space:pre-wrap;overflow-wrap:anywhere}.details{margin:5px 0 0 26px}.details summary{cursor:pointer;color:#22664c}.fields{display:grid;grid-template-columns:repeat(3,minmax(0,1fr));gap:8px;margin-top:8px}.fields label{display:grid;gap:3px;font-size:12px}.fields input,.fields select{width:100%}.fieldText{font-size:13px;overflow-wrap:anywhere}.photos{padding:5px 0;display:flex;gap:10px;flex-wrap:wrap}a{color:#196d50}.results{max-height:150px;overflow:auto;background:white;border-radius:6px;padding:7px 10px;white-space:pre-wrap;overflow-wrap:anywhere;font:13px system-ui;color:#34483c}.ok{color:#246b46}.err{color:#a14141}.notice{padding:15px;color:#607368}#common{display:flex;gap:8px;align-items:center;flex-wrap:wrap;margin:6px 0}#common input{flex:1;min-width:100px}.hidden{display:none!important}@media(max-width:680px){.fields{grid-template-columns:repeat(2,minmax(0,1fr))}}\n</style></head><body>\n<h2 id=\"heading\"></h2><p id=\"description\"></p>\n<div class=\"top\"><input id=\"query\" placeholder=\"姓名、單位、區域、日期或回報編號\"><select id=\"type\"><option value=\"\">所有回報類別</option></select><select id=\"actionFilter\"><option value=\"\">全部申請</option><option value=\"modify\">修改申請</option><option value=\"cancel\">取消申請</option></select><button id=\"search\" class=\"secondary\">搜尋</button><button id=\"refresh\" class=\"secondary\">重新整理</button></div>\n<div class=\"tools\" style=\"margin-top:10px\"><label><input type=\"checkbox\" id=\"all\"> 全選目前顯示</label><button id=\"clear\" class=\"secondary\">取消全選</button><span class=\"summary\" id=\"count\"></span><button id=\"setCancel\" class=\"danger hidden\">所選皆取消回報</button><button id=\"setModify\" class=\"secondary hidden\">所選皆更正</button></div>\n<div id=\"common\" class=\"hidden\"><select id=\"commonField\"><option value=\"\">選取共同更正欄位</option></select><input id=\"commonValue\" placeholder=\"輸入共同新值\"><button id=\"setCommon\" class=\"secondary\">套用至所選回報</button></div>\n<div class=\"list\" id=\"list\"><div class=\"notice\">載入中…</div></div>\n<label for=\"note\"><b>統一處理說明（至少4字）</b></label><textarea id=\"note\" maxlength=\"500\" placeholder=\"例如：已核對出席紀錄及照片，確認更正／取消。\"></textarea>\n<div class=\"actions\"><span class=\"summary\" id=\"status\" role=\"status\"></span><button id=\"reject\" class=\"danger\">批次拒絕</button><button id=\"apply\">批次核准</button></div>\n<div id=\"results\" class=\"results hidden\" aria-live=\"polite\"></div>\n<script>\n'use strict';\nconst MODE='__BATCH_MODE__', direct=MODE==='direct', $=id=>document.getElementById(id);\nlet items=[],selected=new Set(),edits=new Map(),types=[],busy=false,total=0;\nconst el=(tag,txt,cls)=>{const e=document.createElement(tag);if(txt!==undefined)e.textContent=txt;if(cls)e.className=cls;return e};\nfunction rpc(name,args){return new Promise((resolve,reject)=>{const runner=google.script.run.withSuccessHandler(resolve).withFailureHandler(e=>reject(new Error(e.message||String(e))));\n  switch(name){\n    case 'adminBatchConnectionCheck':runner.adminBatchConnectionCheck();break;\n    case 'adminBatchReviewList':runner.adminBatchReviewList();break;\n    case 'adminBatchSearchReports':runner.adminBatchSearchReports(args[0],args[1]);break;\n    case 'adminBatchApply':runner.adminBatchApply(args[0],args[1],args[2]);break;\n    default:reject(new Error('不支援的操作'));\n  }})}\nfunction showConnectionError(e){const msg=String(e.message||e);$('status').textContent='連線失敗：'+msg;\n  if(/授權|authorization|authorize|permission|access denied/i.test(msg)){\n    $('list').replaceChildren(el('div','此錯誤可能與 Google 登入帳號或瀏覽器授權有關。請關閉視窗，使用只登入管理員帳號的獨立 Chrome 視窗重新開啟試算表，再點管理員工具。尚未執行資料異動。','notice'));\n  }else $('list').replaceChildren(el('div',msg,'notice'));\n}\nasync function connectPanel(){setBusy(true);try{\n  const data=await rpc('adminBatchConnectionCheck',[]);fillTypes(data.types);\n  $('status').textContent='後端連線及管理員權限已確認';\n  if(direct){if(!items.length)$('list').replaceChildren(el('div','請輸入姓名、單位、區域、日期或回報編號搜尋。','notice'));return true;}\n  await loadReview();return true;\n }catch(e){showConnectionError(e);return false}finally{setBusy(false)}}\nfunction setBusy(value){busy=value;document.querySelectorAll('button,input,select,textarea').forEach(e=>{e.disabled=value||e.dataset.blocked==='1'});updateCount()}\nfunction fillTypes(data){types=data||[];const current=$('type').value;$('type').replaceChildren(new Option('所有回報類別',''));types.forEach(t=>$('type').add(new Option(t.label,t.key)));$('type').value=current}\nfunction nameOf(x){const f=x.fields||{};return [f.mentor,f.student,f.guide,f.host,f.reporterName,f.temple].filter(Boolean).join('／')||x.reportId||x.id}\nfunction visible(){const filter=$('type').value,action=$('actionFilter').value,words=$('query').value.trim().toLowerCase().split(/\\s+/).filter(Boolean);\n  return items.filter(x=>(direct||!filter||x.type===filter)&& (direct||!action||x.action===action)&& (direct||words.every(w=>[nameOf(x),x.id,x.reportId,x.label,x.reason,...Object.values(x.fields||{}),...(x.changes||[])].join(' ').toLowerCase().includes(w))))}\nfunction getEdit(x){if(!edits.has(x.id))edits.set(x.id,{action:'modify',patch:{}});return edits.get(x.id)}\nfunction updateCount(){const vis=visible().filter(x=>!x.blocked&&!x.done);$('count').textContent='已選 '+selected.size+' 筆｜顯示 '+visible().length+' 筆'+(direct&&total>items.length?'（共 '+total+' 筆，請縮小搜尋）':'');$('all').checked=vis.length>0&&vis.every(x=>selected.has(x.id));$('all').indeterminate=vis.some(x=>selected.has(x.id))&&!$('all').checked;$('apply').disabled=busy||!selected.size;$('reject').disabled=busy||!selected.size;\n if(direct){const chosen=items.filter(x=>selected.has(x.id));const fields=chosen.length?Object.keys(chosen[0].fields).filter(k=>chosen.every(x=>Object.prototype.hasOwnProperty.call(x.fields,k))):[];const old=$('commonField').value;$('commonField').replaceChildren(new Option('選取共同更正欄位',''));fields.forEach(k=>$('commonField').add(new Option(chosen[0].labels[k]||k,k)));if(fields.includes(old))$('commonField').value=old;}\n}\nfunction photoLinks(parent,urls){const box=el('div',undefined,'photos');(urls||[]).forEach((url,i)=>{if(/^https:\\/\\/drive\\.google\\.com\\//.test(url)){const a=el('a','照片 '+(i+1));a.href=url;a.target='_blank';a.rel='noopener noreferrer';box.append(a)}});if(box.children.length)parent.append(box)}\nfunction render(){const list=$('list');list.replaceChildren();const vis=visible();if(!vis.length)list.append(el('div',direct?'沒有符合條件的回報，請輸入關鍵字搜尋。':'沒有符合條件的待審核申請。','notice'));\n  vis.forEach(x=>{const card=el('div',undefined,'item'),head=el('div',undefined,'head'),ck=el('input');ck.type='checkbox';ck.checked=selected.has(x.id);ck.disabled=busy||!!x.blocked||!!x.done;if(x.blocked||x.done)ck.dataset.blocked='1';ck.onchange=()=>{if(ck.checked)selected.add(x.id);else selected.delete(x.id);updateCount()};head.append(ck,el('strong',nameOf(x)),el('span',x.label||x.type,'label'));\n    if(!direct)head.append(el('span',x.action==='cancel'?'取消':'修改','label'));\n    if(direct){const state=getEdit(x);const action=el('select');action.add(new Option('更正資料','modify'));action.add(new Option('取消回報','cancel'));action.value=state.action;action.disabled=busy||!!x.blocked||!!x.done;if(x.blocked||x.done)action.dataset.blocked='1';action.onchange=()=>{state.action=action.value;selected.add(x.id);render()};head.append(action)}\n    card.append(head);const f=x.fields||{};card.append(el('div',[f.country,f.unit,f.district,f.classType,f.eventDate,f.session?'第'+f.session+'堂':'',x.submitted||''].filter(Boolean).join(' ｜ '),'muted'));\n    if(x.blocked||x.done)card.append(el('div',x.done||x.blocked,x.done?'ok':'warning'));\n    if(!direct){card.append(el('div','申請理由：'+(x.reason||'未填')+'\\n'+(x.changes||[]).join('\\n'),'change'));photoLinks(card,x.photos)}\n    const detail=el('details',undefined,'details'),summary=el('summary',direct?'展開欄位／照片／回報編號':'查看申請時原始資料／回報編號');detail.append(summary);\n    const grid=el('div',undefined,'fields');Object.keys(f).forEach(k=>{const field=el('label',x.labels[k]||k);\n      if(direct&&getEdit(x).action==='modify'&&!x.blocked&&!x.done){const state=getEdit(x),input=el('input');input.value=Object.prototype.hasOwnProperty.call(state.patch,k)?state.patch[k]:f[k];input.oninput=()=>{if(input.value===f[k])delete state.patch[k];else state.patch[k]=input.value;selected.add(x.id);ck.checked=true;updateCount()};field.append(input);if(Object.prototype.hasOwnProperty.call(state.patch,k))field.append(el('span','原值：'+f[k],'muted'))}\n      else field.append(el('span',f[k],'fieldText'));grid.append(field)});\n    detail.append(grid,el('div','回報編號：'+(x.reportId||x.id),'muted'));if(x.sheet)detail.append(el('div','原始分頁：'+x.sheet,'muted'));if(direct)photoLinks(detail,x.photos);card.append(detail);list.append(card)\n  });updateCount()}\nfunction resetData(){selected.clear();edits.clear();items=[];total=0}\nasync function loadReview(){setBusy(true);try{const data=await rpc('adminBatchReviewList',[]);resetData();items=data.items;total=items.length;fillTypes(data.types);$('status').textContent='已載入 '+items.length+' 筆待審核申請';render()}catch(e){showConnectionError(e)}finally{setBusy(false)}}\nasync function searchDirect(){if(!$('query').value.trim()){ $('status').textContent='請先輸入姓名、單位、區域或回報編號';return}\n if(selected.size&&!confirm('重新搜尋會清除本次尚未儲存的勾選及編輯，確定繼續？'))return;\n setBusy(true);try{const data=await rpc('adminBatchSearchReports',[$('query').value,$('type').value]);resetData();items=data.items;total=data.total;fillTypes(data.types);$('status').textContent='找到 '+total+' 筆'+(total>items.length?'，目前只顯示前150筆，請縮小範圍':'');render()}catch(e){$('status').textContent='查詢失敗：'+e.message;if(/授權|authorization|authorize|permission/i.test(e.message))showConnectionError(e)}finally{setBusy(false)}}\n$('all').onchange=()=>{visible().filter(x=>!x.blocked&&!x.done).forEach(x=>$('all').checked?selected.add(x.id):selected.delete(x.id));render()};\n$('clear').onclick=()=>{selected.clear();render()};\n$('setCancel').onclick=()=>{if(selected.size&&confirm('將所選 '+selected.size+' 筆設定為取消回報？尚未寫入資料。')){items.filter(x=>selected.has(x.id)).forEach(x=>getEdit(x).action='cancel');render()}};\n$('setModify').onclick=()=>{items.filter(x=>selected.has(x.id)).forEach(x=>getEdit(x).action='modify');render()};\n$('setCommon').onclick=()=>{const k=$('commonField').value,v=$('commonValue').value;if(!k||!v.trim()||!selected.size){$('status').textContent='請選取回報、共同欄位及新值';return}if(!confirm('將所選回報的「'+$('commonField').selectedOptions[0].textContent+'」改為「'+v+'」？尚未儲存。'))return;const chosen=items.filter(x=>selected.has(x.id));if(chosen.some(x=>!Object.prototype.hasOwnProperty.call(x.fields,k)))return;chosen.forEach(x=>{const e=getEdit(x);e.action='modify';if(v===x.fields[k])delete e.patch[k];else e.patch[k]=v});$('status').textContent='共同更正已套用，尚未儲存';render()};\nfunction appendResult(result){const box=$('results');box.classList.remove('hidden');const item=items.find(x=>x.id===result.id);box.append(el('div',(item?nameOf(item)+' ｜ ':'')+result.id+'：'+result.message,result.ok?'ok':'err'));if(item){selected.delete(item.id);if(result.ok)item.done=result.message;else item.blocked=(result.needsCheck?'需人工核對：':'未完成：')+result.message}}\nasync function apply(decision){if(busy)return;const note=$('note').value.trim();if(note.length<4||note.length>500){$('status').textContent='請填寫4至500字的處理說明';return}const chosen=items.filter(x=>selected.has(x.id)&&!x.blocked&&!x.done);if(!chosen.length)return;\n const data=chosen.map(x=>{const e=direct?getEdit(x):null;return {id:x.id,fingerprint:x.fingerprint,action:direct?e.action:decision,patch:direct&&e.action==='modify'?e.patch:{}}});\n if(direct){const missing=data.filter(x=>x.action==='modify'&&!Object.keys(x.patch).length);if(missing.length){$('status').textContent='有 '+missing.length+' 筆選擇更正但未修改任何欄位，請先更正或取消勾選';return}}\n const hidden=chosen.filter(x=>!visible().includes(x)).length,cancel=direct?data.filter(x=>x.action==='cancel').length:chosen.filter(x=>x.action==='cancel').length;\n const actionText=direct?'更正 '+(chosen.length-cancel)+' 筆、取消 '+cancel+' 筆':(decision==='approve'?'核准':'拒絕')+' '+chosen.length+' 筆（含取消申請 '+cancel+' 筆）';\n if(!confirm('最後確認：'+actionText+'。'+(hidden?'\\n其中 '+hidden+' 筆因搜尋篩選未顯示。':'')+'\\n每筆獨立驗證及保留紀錄；失敗不會強制覆蓋。確定執行？'))return;\n $('results').replaceChildren();setBusy(true);let success=0,failed=0,completed=0;try{\n  for(let i=0;i<data.length;i+=5){$('status').textContent='處理中 '+completed+'／'+data.length+'，請勿關閉視窗';const result=await rpc('adminBatchApply',[MODE,data.slice(i,i+5),note]);result.forEach(r=>{appendResult(r);if(r.ok)success++;else failed++;completed++})}\n  $('status').textContent='完成：成功 '+success+' 筆、未完成 '+failed+' 筆。';\n }catch(e){$('status').textContent='批次中斷，已確認成功 '+success+' 筆、未完成 '+failed+' 筆。其餘結果不明，請先重新查詢／核對操作紀錄，勿直接重送。';$('results').classList.remove('hidden');$('results').append(el('div',e.message,'err'));data.slice(completed).forEach(r=>{const x=items.find(a=>a.id===r.id);if(x)x.blocked='執行結果未確認，請重新查詢';selected.delete(r.id)})}\n finally{setBusy(false);render()}\n}\n$('apply').onclick=()=>apply('approve');$('reject').onclick=()=>apply('reject');\n$('search').onclick=()=>direct?searchDirect():render();$('refresh').onclick=()=>direct?($('query').value.trim()?searchDirect():connectPanel()):(selected.size&&!confirm('重新整理會清除選取，確定繼續？')?null:connectPanel());$('query').oninput=()=>{if(!direct)render()};$('query').onkeydown=e=>{if(e.key==='Enter'){e.preventDefault();direct?searchDirect():render()}};$('type').onchange=()=>{if(!direct)render()};$('actionFilter').onchange=render;\n$('heading').textContent=direct?'管理員批次更正／取消回報':'批次審核修改／取消申請';$('description').textContent=direct?'搜尋歷史回報，展開每筆資料修改欄位，或勾選批次取消。原始回報不會被刪除。':'勾選需要審核的申請，檢查原因、修改內容及照片，再統一核准或拒絕。';\nif(direct){$('reject').classList.add('hidden');$('actionFilter').classList.add('hidden');['setCancel','setModify','common'].forEach(id=>$(id).classList.remove('hidden'));$('apply').textContent='確認批次更正／取消';$('list').replaceChildren(el('div','請先輸入姓名、單位、區域、日期或回報編號搜尋。','notice'));updateCount()}connectPanel();\n</script></body></html>";}


/** 原生試算表批次操作：不使用 HTML Service 或 google.script.run。 */
const ADMIN_NATIVE_REVIEW_TAB_='管理員批次審核清單';
const ADMIN_NATIVE_DIRECT_TAB_='管理員批次更正清單';
const ADMIN_NATIVE_FIELDS_=Array.from(new Set(Object.keys(TYPES).flatMap(t=>TYPES[t].fields)));
const ADMIN_NATIVE_REVIEW_HEADERS_=['選取','審核決定','處理結果','回報類別','申請類型','姓名／堂號','申請原因','申請內容','申請時原始資料','新照片','申請時間','回報編號','申請編號','資料核對碼'];
const ADMIN_NATIVE_DIRECT_HEADERS_=['選取','處理方式','處理結果','回報類別','目前狀態','原始工作表','回報編號','照片連結'].concat(ADMIN_NATIVE_FIELDS_.map(k=>FIELD_HEADERS[k]||k),['資料核對碼']);
function adminNativeBatchActive_(){
  const ss=SpreadsheetApp.getActiveSpreadsheet();
  if(!ss||ss.getId()!==CONFIG.SPREADSHEET_ID)throw new Error('請從指定試算表的「管理員工具」選單操作');
  return ss;
}
function adminNativeBatchName_(mode){return mode==='review'?ADMIN_NATIVE_REVIEW_TAB_:ADMIN_NATIVE_DIRECT_TAB_;}
function adminNativeBatchHeaders_(mode){return mode==='review'?ADMIN_NATIVE_REVIEW_HEADERS_:ADMIN_NATIVE_DIRECT_HEADERS_;}
function adminNativeBatchNameOf_(fields){
  return [fields.mentor,fields.student,fields.guide,fields.host,fields.reporterName,fields.temple].filter(Boolean).join('／');
}
function adminNativeBatchStage_(mode,rows){
  requireAdmin_();const ss=adminNativeBatchActive_(),ui=SpreadsheetApp.getUi();
  const name=adminNativeBatchName_(mode),headers=adminNativeBatchHeaders_(mode);
  let sh=ss.getSheetByName(name);
  if(sh){
    if(sh.getMaxColumns()<headers.length)throw new Error('批次工作表欄位不足，請先核對');
    const got=sh.getRange(1,1,1,headers.length).getDisplayValues()[0];
    if(got.some(Boolean)&&headers.some((h,i)=>got[i]!==h))
      throw new Error('「'+name+'」欄位曾被變更，為避免覆寫，請先備份並重新命名該工作表');
    if(sh.getLastRow()>1&&ui.alert('重新產生批次清單',
      '將更新「'+name+'」，尚未送出的勾選或更正內容會清除；原始回報不會改變。確定繼續？',ui.ButtonSet.YES_NO)!==ui.Button.YES)return null;
  }else sh=ss.insertSheet(name);
  if(sh.getMaxColumns()<headers.length)sh.insertColumnsAfter(sh.getMaxColumns(),headers.length-sh.getMaxColumns());
  if(sh.getMaxRows()<rows.length+1)sh.insertRowsAfter(sh.getMaxRows(),rows.length+1-sh.getMaxRows());
  if(sh.getFilter())sh.getFilter().remove();
  sh.clear();
  sh.getRange(1,1,1,headers.length).setValues([headers]).setFontWeight('bold').setBackground('#dcece5').setWrap(true);
  if(rows.length){
    // 先設純文字，避免日期自動轉型；勾選欄保留布林值。
    sh.getRange(2,2,rows.length,headers.length-1).setNumberFormat('@');
    const safeRows=rows.map(r=>r.map((v,i)=>i===0?!!v:safeText_(v)));
    sh.getRange(2,1,rows.length,headers.length).setValues(safeRows).setVerticalAlignment('top');
    sh.getRange(2,1,rows.length,1).insertCheckboxes();
    const options=mode==='review'?['核准','拒絕']:['更正','取消'];
    sh.getRange(2,2,rows.length,1).setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(options,true).setAllowInvalid(false).build());
    sh.getRange(2,1,rows.length,2).setBackground('#e9f4ec');
    if(mode==='direct'){
      sh.getRange(2,9,rows.length,ADMIN_NATIVE_FIELDS_.length).setBackground('#f0f8f2');
    }else sh.getRange(2,7,rows.length,4).setWrap(true);
    sh.getRange(1,1,rows.length+1,headers.length).createFilter();
  }
  sh.setFrozenRows(1);sh.setFrozenColumns(3);
  sh.setColumnWidth(1,60);sh.setColumnWidth(2,100);sh.setColumnWidth(3,280);sh.setColumnWidth(4,135);
  if(mode==='review'){
    [110,170,240,350,340,210,150,260,260].forEach((w,i)=>sh.setColumnWidth(5+i,w));
  }else{
    [130,180,260,210].forEach((w,i)=>sh.setColumnWidth(5+i,w));
    ADMIN_NATIVE_FIELDS_.forEach((k,i)=>sh.setColumnWidth(9+i,['eventDate','lunarMonth','lunarDay'].includes(k)?165:145));
  }
  sh.hideColumns(headers.length);ss.setActiveSheet(sh);SpreadsheetApp.flush();
  return sh;
}
function adminNativeBatchReview(){
  requireAdmin_();requireSecuritySetup_();adminNativeBatchActive_();
  const ui=SpreadsheetApp.getUi(),data=adminBatchReviewList();
  const rows=data.items.map(x=>[false,'核准',x.blocked?'不可處理：'+x.blocked:'',
    x.label,x.action==='cancel'?'取消':'修改',adminNativeBatchNameOf_(x.fields||{}),x.reason,
    (x.changes||[]).join('\n'),Object.keys(x.fields||{}).map(k=>((x.labels||{})[k]||k)+'：'+x.fields[k]).join('\n'),
    (x.photos||[]).join('\n'),x.submitted,x.reportId,x.id,x.fingerprint]);
  if(!adminNativeBatchStage_('review',rows))return;
  ui.alert('批次審核清單已產生','共 '+rows.length+' 筆待審核。勾選 A 欄、B 欄選核准或拒絕，再從「管理員工具」選「執行目前批次清單…」。',ui.ButtonSet.OK);
}
function adminNativeBatchDirect(){
  requireAdmin_();requireSecuritySetup_();adminNativeBatchActive_();
  const ui=SpreadsheetApp.getUi();
  const prompt=ui.prompt('查詢要批次更正的回報','輸入姓名、單位、區域、日期或回報編號（可用空格組合關鍵字，例如：王小明 禮行 2026-12-04）。',ui.ButtonSet.OK_CANCEL);
  if(prompt.getSelectedButton()!==ui.Button.OK)return;
  const q=prompt.getResponseText().trim();
  if(!q)return;
  const types=Object.keys(TYPES),p=ui.prompt('選擇回報類別','0＝全部；\n'+types.map((t,i)=>(i+1)+'＝'+TYPES[t].sheet).join('\n')+'\n請輸入 0～'+types.length,ui.ButtonSet.OK_CANCEL);
  if(p.getSelectedButton()!==ui.Button.OK)return;
  const raw=p.getResponseText().trim();
  if(!/^\d+$/.test(raw)||Number(raw)>types.length)throw new Error('回報類別選擇不正確');
  const data=adminBatchSearchReports(q,Number(raw)===0?'':types[Number(raw)-1]);
  const rows=data.items.map(x=>[false,'更正',x.blocked?'不可處理：'+x.blocked:'',
    x.label,x.status,x.sheet,x.id,(x.photos||[]).join('\n'),...ADMIN_NATIVE_FIELDS_.map(k=>x.fields[k]??''),x.fingerprint]);
  if(!adminNativeBatchStage_('direct',rows))return;
  ui.alert('批次更正清單已產生','共找到 '+data.total+' 筆，本次列出 '+rows.length+' 筆。'+(data.total>rows.length?'\n僅列前150筆，請縮小搜尋範圍。':'')+
    '\n勾選 A 欄，B 欄選更正或取消；更正時直接填寫綠色欄位。可複製貼上或向下填滿相同新值。最後執行「執行目前批次清單…」。',ui.ButtonSet.OK);
}
function adminNativeBatchContext_(){
  requireAdmin_();const ss=adminNativeBatchActive_(),sh=ss.getActiveSheet();
  const mode=sh.getName()===ADMIN_NATIVE_REVIEW_TAB_?'review':sh.getName()===ADMIN_NATIVE_DIRECT_TAB_?'direct':'';
  if(!mode)throw new Error('請先切換到「'+ADMIN_NATIVE_REVIEW_TAB_+'」或「'+ADMIN_NATIVE_DIRECT_TAB_+'」');
  const headers=adminNativeBatchHeaders_(mode);
  const got=sh.getRange(1,1,1,headers.length).getDisplayValues()[0];
  if(headers.some((h,i)=>got[i]!==h))
    throw new Error('批次清單表頭不正確，請重新產生清單');
  return {sh,mode,headers};
}
function adminNativeBatchEligible_(status){
  // 只有尚未執行，或已明確拒絕寫入的列可再次勾選。
  const s=String(status||'');
  return !s||s.startsWith('未執行：');
}
function adminNativeBatchSelectAll(){
  const {sh}=adminNativeBatchContext_(),n=sh.getLastRow()-1;
  if(n<1)return;
  const rows=sh.getRange(2,1,n,3).getValues();
  sh.getRange(2,1,n,1).setValues(rows.map((r,i)=>[adminNativeBatchEligible_(r[2])&&!sh.isRowHiddenByFilter(i+2)&&!sh.isRowHiddenByUser(i+2)]));
}
function adminNativeBatchUnselectAll(){
  const {sh}=adminNativeBatchContext_(),n=sh.getLastRow()-1;
  if(n>0)sh.getRange(2,1,n,1).setValue(false);
}
function adminNativeBatchCollect_(ctx){
  const {sh,mode,headers}=ctx,n=sh.getLastRow()-1;
  if(n<=0)return [];
  const range=sh.getRange(2,1,n,headers.length),rows=range.getValues(),formulas=range.getFormulas();
  const entries=[];
  rows.forEach((r,i)=>{
    if(r[0]!==true)return;
    const row=i+2;
    if(!adminNativeBatchEligible_(r[2]))throw new Error('第 '+row+' 列不可再次處理，請先重新產生清單或核對紀錄');
    if(formulas[i].some(Boolean))throw new Error('第 '+row+' 列含公式，請貼上純文字或數值後再執行');
    const fingerprint=String(r[headers.length-1]||'');
    if(!fingerprint)throw new Error('第 '+row+' 列缺少資料核對碼，請重新產生清單');
    const id=adminBatchUuid_(mode==='review'?r[12]:r[6]);
    const decision=String(r[1]||'');
    let action,patch={};
    if(mode==='review'){
      if(!['核准','拒絕'].includes(decision))throw new Error('第 '+row+' 列請選擇核准或拒絕');
      action=decision==='核准'?'approve':'reject';
    }else{
      if(!['更正','取消'].includes(decision))throw new Error('第 '+row+' 列請選擇更正或取消');
      action=decision==='更正'?'modify':'cancel';
      if(action==='modify'){
        const fp=JSON.parse(fingerprint),type=fp[0],old=fp[2];
        if(!TYPES[type]||!Array.isArray(old)||old.length!==TYPES[type].fields.length)throw new Error('第 '+row+' 列資料核對碼異常');
        TYPES[type].fields.forEach((k,j)=>{
          const v=r[8+ADMIN_NATIVE_FIELDS_.indexOf(k)],text=v instanceof Date?Utilities.formatDate(v,'Asia/Taipei','yyyy-MM-dd'):String(v??'');
          if(text!==String(old[j]))patch[k]=text;
        });
        if(!Object.keys(patch).length)throw new Error('第 '+row+' 列選了更正但未修改欄位；請修改資料、改為取消或取消勾選');
      }
    }
    entries.push({row,id,action,patch,fingerprint});
  });
  if(new Set(entries.map(e=>e.id)).size!==entries.length)throw new Error('同一回報／申請不可重複選取');
  return entries;
}
function adminNativeBatchRun(){
  const ctx=adminNativeBatchContext_(),ui=SpreadsheetApp.getUi();requireSecuritySetup_();
  const selected=adminNativeBatchCollect_(ctx);
  if(!selected.length){ui.alert('請先勾選 A 欄要處理的回報');return;}
  const reason=ui.prompt('統一處理說明','請輸入4至500字的審核／更正／取消依據。',ui.ButtonSet.OK_CANCEL);
  if(reason.getSelectedButton()!==ui.Button.OK)return;
  const note=adminBatchNote_(reason.getResponseText());
  const counts=selected.reduce((a,x)=>(a[x.action]=(a[x.action]||0)+1,a),{});
  const hidden=selected.filter(e=>ctx.sh.isRowHiddenByFilter(e.row)||ctx.sh.isRowHiddenByUser(e.row)).length;
  const summary=Object.entries(counts).map(([k,n])=>({approve:'核准',reject:'拒絕',modify:'更正',cancel:'取消'}[k]+n+'筆')).join('、');
  if(ui.alert('最後確認批次處理','共 '+selected.length+' 筆：'+summary+'。'+(hidden?'\n其中 '+hidden+' 筆目前被篩選或隱藏，仍會處理。':'')+'\n取消只標記狀態、不刪除資料。每筆獨立保留異動及審核紀錄。確定執行？',ui.ButtonSet.YES_NO)!==ui.Button.YES)return;
  // UI 對話期間可能有人修改清單，開始寫入前重新比對，避免處理舊選取。
  if(JSON.stringify(adminNativeBatchCollect_(ctx))!==JSON.stringify(selected))throw new Error('批次清單已變更，請重新確認後執行');
  let ok=0,failed=0,processed=0;const start=Date.now();let interrupted='';
  for(let i=0;i<selected.length;i+=5){
    if(Date.now()-start>210000){interrupted='為避免 Apps Script 執行逾時，已暫停；剩餘未處理仍保留勾選。';break;}
    const chunk=selected.slice(i,i+5);
    try{
      // 每批次內由原有審核機制逐筆持鎖，避免修改與送件競爭。
      const result=adminBatchApply(ctx.mode,chunk,note);
      result.forEach((r,j)=>{
        const e=chunk[j];
        if(r.ok)ok++;else failed++;
        processed++;
        // 僅當對應資料列仍是原本同一筆時，才寫回清單結果。
        const current=ctx.sh.getRange(e.row,1,1,ctx.headers.length).getValues()[0];
        const currentId=String(current[ctx.mode==='review'?12:6]||'');
        if(currentId!==e.id||String(current[ctx.headers.length-1]||'')!==e.fingerprint)return;
        const msg=r.ok?r.message:(r.needsCheck?'需人工核對：':'未執行：')+r.message;
        ctx.sh.getRange(e.row,3).setValue(safeText_(msg)).setBackground(r.ok?'#d9ead3':'#f4cccc');
        ctx.sh.getRange(e.row,1).setValue(false);
      });
      SpreadsheetApp.flush();
    }catch(err){
      interrupted='這一批結果未能完全確認，請先檢查「修改申請」及「操作紀錄」，不要直接重送：'+String(err.message||err);
      // 若執行結果不明，保留其他未執行列，但阻擋本批次直接重送。
      chunk.forEach(e=>{try{
        const r=ctx.sh.getRange(e.row,1,1,ctx.headers.length).getValues()[0];
        if(String(r[ctx.mode==='review'?12:6]||'')===e.id&&String(r[ctx.headers.length-1]||'')===e.fingerprint&&r[0]===true){
          ctx.sh.getRange(e.row,3).setValue('需人工核對：批次結果未確認').setBackground('#f4cccc');
          ctx.sh.getRange(e.row,1).setValue(false);
        }
      }catch(ignore){}});
      break;
    }
  }
  ui.alert('批次處理結果','已確認處理 '+processed+'／'+selected.length+' 筆；成功 '+ok+' 筆、未完成 '+failed+' 筆。\n請查看 C 欄個別結果。'+(interrupted?'\n'+interrupted:''),ui.ButtonSet.OK);
}

/** 僅測試 HTML 對話框的登入與權限，不修改任何成績。 */
function adminBatchConnectionCheck(){
  requireAdmin_();
  requireSecuritySetup_();
  const ss=sheet_();
  if(!ss||ss.getId()!==CONFIG.SPREADSHEET_ID)throw new Error('回報試算表無法存取');
  return {ok:true,types:Object.keys(TYPES).map(k=>({key:k,label:TYPES[k].sheet}))};
}

 
// 僅供管理員查核，公開 API 不回傳其他成全者姓名、編號或時間。
function personalClassAuditTime_(v){
  return v instanceof Date?Utilities.formatDate(v,'Asia/Taipei','yyyy/MM/dd HH:mm:ss'):String(v||'');
}
function savePersonalClassBatchAudit_(batchId,when,p,details,prepared,effective){
  try{
    const sh=managementSheet_('個人進階班回報判讀紀錄',['回報時間','批次編號','國別','單位','區域','班別','成全者','班員','填寫順序','上課日期','新增狀態','判讀原因','新回報編號','相關原回報紀錄','累積有效堂數']);
    const photoHeader='原始照片連結',oldHeader=sh.getRange(1,16).getDisplayValue();
    if(oldHeader&&oldHeader!==photoHeader)throw new Error('原始照片欄位不符');
    if(!oldHeader)sh.getRange(1,16).setValue(photoHeader);
    const hashHeader='原始照片SHA256',oldHashHeader=sh.getRange(1,17).getDisplayValue();
    if(oldHashHeader&&oldHashHeader!==hashHeader)throw new Error('照片比對欄位不符');
    if(!oldHashHeader)sh.getRange(1,17).setValue(hashHeader);
    let j=0;
    const rows=details.map(d=>[when,batchId,safeText_(p.country),safeText_(p.unit),safeText_(p.district),safeText_(p.classType),safeText_(p.mentor),safeText_(p.student),d.position,d.eventDate,d.skipped?'重複略過':d.pending?'待審核':d.added?'已新增':'未新增',d.reason,d.id||(d.added?prepared[j++].id:''),JSON.stringify(d.related),effective,d.photo||'',d.hash||'']);
    const start=sh.getLastRow()+1;
    if(sh.getMaxRows()<start+rows.length-1)sh.insertRowsAfter(sh.getMaxRows(),start+rows.length-1-sh.getMaxRows());
    sh.getRange(start,1,rows.length,rows[0].length).setValues(rows);
    return true;
  }catch(err){Logger.log('判讀紀錄寫入失敗 '+batchId+'：'+String(err.message||err));return false;}
}
function adminFormatReportTimes(){
  requireAdmin_();
  const ss=sheet_(),lock=LockService.getScriptLock();lock.waitLock(30000);
  let n=0;
  try{
    Object.keys(TYPES).forEach(type=>reportSheets_(type).forEach(sh=>{
      ensureSchema_(sh,type);
      sh.getRange(2,2,sh.getMaxRows()-1,1).setNumberFormat('yyyy/MM/dd HH:mm:ss');n++;
    }));
    const cols={'回報索引':[7,8],'修改申請':[10,11],'操作紀錄':[1],'個人進階班回報判讀紀錄':[1]};
    Object.keys(cols).forEach(name=>{const sh=ss.getSheetByName(name);if(!sh)return;
      cols[name].forEach(c=>sh.getRange(2,c,sh.getMaxRows()-1,1).setNumberFormat('yyyy/MM/dd HH:mm:ss'));n++;
    });
  }finally{lock.releaseLock();}
  SpreadsheetApp.getUi().alert('已調整 '+n+' 張工作表的時間顯示格式。未修改原始值。試算表時區：'+ss.getSpreadsheetTimeZone());
}


/** 管理員唯讀診斷：依現行認列規則逐筆解釋，不更動原始資料、索引或領獎。 */
function personalClassHistoryDecisions_(entries){
  const owners=new Map(),groups=new Map(),result=new Map();
  const sorted=entries.slice().sort((a,b)=>a.timestamp-b.timestamp||String(a.id).localeCompare(String(b.id)));
  sorted.forEach(e=>{
    if(e.invalid||e.cancelled)return;
    const dayKey=JSON.stringify([e.unit,e.district,e.student,e.level,e.day]);
    if(!owners.has(dayKey))owners.set(dayKey,e);
    const owner=owners.get(dayKey);
    if(owner.mentor!==e.mentor){
      result.set(e,{credit:0,reason:'其他成全者同日優先認列',ref:owner});return;
    }
    const key=JSON.stringify([e.unit,e.district,e.mentor,e.student,e.level]);
    if(!groups.has(key))groups.set(key,{sessions:new Map(),days:new Map(),total:0});
    const g=groups.get(key);
    if(g.sessions.has(e.session)){
      result.set(e,{credit:0,reason:'相同堂次已存在',ref:g.sessions.get(e.session)});return;
    }
    g.sessions.set(e.session,e);
    const dayRows=g.days.get(e.day)||[];
    dayRows.push(e);g.days.set(e.day,dayRows);
    if(dayRows.length>4){result.set(e,{credit:0,reason:'同日超過四堂',ref:dayRows[0]});return;}
    g.total++;
    result.set(e,{credit:1,reason:'有效認列',ref:null});
  });
  return {result,groups};
}
function adminDiagnosePersonalClassHistory(){
  requireAdmin_();
  const ui=SpreadsheetApp.getUi(),p=ui.prompt('個人進階班歷史回報診斷',
    '輸入成全者或班員姓名（可輸入部分姓名）。將一併查詢相關班員的其他成全者及所有年度資料。',ui.ButtonSet.OK_CANCEL);
  if(p.getSelectedButton()!==ui.Button.OK)return;
  const q=p.getResponseText().trim();
  if(!q||q.length>120)throw new Error('請輸入有效姓名');
  const lock=LockService.getScriptLock();lock.waitLock(30000);
  let count=0,groupCount=0;
  try{
    const ss=sheet_(),states=new Map(),pending=new Set(),entries=[],idCounts=new Map();
    const idx=ss.getSheetByName('回報索引'),changes=ss.getSheetByName('修改申請');
    if(idx&&idx.getLastRow()>1)idx.getRange(2,1,idx.getLastRow()-1,5).getValues().forEach(r=>{
      if(!r[0])return;const id=String(r[0]);
      if(states.has(id))throw new Error('回報索引 UUID 重複，請先執行資料健檢：'+id);
      states.set(id,{type:String(r[1]),status:String(r[4])});
    });
    if(changes&&changes.getLastRow()>1)changes.getRange(2,1,changes.getLastRow()-1,9).getValues().forEach(r=>{
      if(r[1]&&String(r[8])==='待審核')pending.add(String(r[1]));
    });
    const headers=headersFor_('personalClass');
    reportSheets_('personalClass').forEach(sh=>{
      if(sh.getLastRow()<2)return;
      const observed=sh.getRange(1,1,1,headers.length).getDisplayValues()[0];
      if(headers.some((h,i)=>h!==observed[i]))throw new Error(sh.getName()+' 表頭不符，停止診斷');
      sh.getRange(2,1,sh.getLastRow()-1,headers.length).getValues().forEach((r,i)=>{
        if(!r[0])return;
        const id=String(r[0]),obj={};TYPES.personalClass.fields.forEach((k,j)=>obj[k]=r[j+3]);
        const str=k=>String(obj[k]||'').trim(),state=states.get(id);
        const e={id,obj,source:sh.getName(),row:i+2,country:str('country'),unit:str('unit'),district:str('district'),
          mentor:str('mentor'),student:str('student'),level:str('classType'),session:Number(obj.session),
          submittedAt:r[1],timestamp:new Date(r[1]||0).getTime(),day:'',photo:String(r[r.length-1]||''),
          status:state?state.status:'舊版無索引',pending:pending.has(id),cancelled:!!state&&state.status==='已取消',invalid:''};
        try{e.day=personalClassDateKey_(obj.eventDate);}catch(err){e.day=String(obj.eventDate||'');e.invalid='上課日期無效';}
        if(!e.country||!e.unit||!e.district||!e.mentor||!e.student||!Object.prototype.hasOwnProperty.call(PERSONAL_CLASS_THRESHOLDS_,e.level)||
           !Number.isInteger(e.session)||e.session<1||e.session>24||!Number.isFinite(e.timestamp)||!r[1])
          e.invalid='必要欄位、堂次或回報時間異常';
        if(state&&state.type!=='personalClass')e.invalid='索引類別不符';
        idCounts.set(id,(idCounts.get(id)||0)+1);entries.push(e);
      });
    });
    entries.forEach(e=>{if(idCounts.get(e.id)>1)e.invalid='原始回報 UUID 重複';});
    const studentKey=e=>JSON.stringify([e.unit,e.district,e.student,e.level]);
    const groupKey=e=>JSON.stringify([e.unit,e.district,e.mentor,e.student,e.level]);
    const targets=new Set(entries.filter(e=>e.mentor.includes(q)||e.student.includes(q)).map(studentKey));
    const selected=entries.filter(e=>targets.has(studentKey(e)));
    const {result,groups}=personalClassHistoryDecisions_(selected);
    const uncertain=new Set(selected.filter(e=>e.invalid&&!e.cancelled).map(studentKey));
    const dayCounts=new Map();
    selected.filter(e=>!e.cancelled&&!e.invalid).forEach(e=>{
      const k=JSON.stringify([groupKey(e),e.day]);dayCounts.set(k,(dayCounts.get(k)||0)+1);
    });
    const outHeaders=['來源工作表','原始列號','國別','單位','區域','成全者','班員','班別','上課日期','堂次','回報時間','審核狀態','判讀結果','認列堂數','判讀原因','相關成全者','相關回報時間','相關回報編號','同日筆數','累積有效堂數','達標所需堂數','尚缺堂數','回報編號','照片連結'];
    selected.sort((a,b)=>groupKey(a).localeCompare(groupKey(b),'zh-Hant')||a.day.localeCompare(b.day)||a.timestamp-b.timestamp||a.id.localeCompare(b.id));
    const rows=selected.map(e=>{
      const d=result.get(e),ref=d&&d.ref,g=groups.get(groupKey(e)),total=g?g.total:0,limit=PERSONAL_CLASS_THRESHOLDS_[e.level]||0;
      const issue=uncertain.has(studentKey(e));
      const reason=e.cancelled?'已取消，不計入成績':e.invalid|| (d?d.reason:'無法判讀');
      const notes=[reason];
      if(e.pending)notes.push('有待審核申請；目前仍按原始資料認列');
      if(e.status==='舊版無索引')notes.push('舊版無索引，需人工核對');
      const same=dayCounts.get(JSON.stringify([groupKey(e),e.day]))||0;
      if(same>1)notes.push('同日多筆，請核對實際堂數');
      if(issue)notes.push('相關資料有異常，累計僅供參考，正式結算可能停止');
      return [e.source,e.row,e.country,e.unit,e.district,e.mentor,e.student,e.level,e.day,e.session||'',personalClassAuditTime_(e.submittedAt),
        e.status+(e.pending?'／待審核':''),e.cancelled?'已取消':e.invalid?'資料異常':d&&d.credit?'有效':'未認列',
        e.invalid&&!e.cancelled?'':d?d.credit:0,notes.join('；'),ref?ref.mentor:'',ref?personalClassAuditTime_(ref.submittedAt):'',ref?ref.id:'',
        same,total,limit||'',limit?Math.max(0,limit-total):'',e.id,e.photo].map(v=>typeof v==='string'?safeText_(v):v);
    });
    const name='個人進階班歷史診斷',sh=ss.getSheetByName(name)||ss.insertSheet(name);
    if(sh.getMaxColumns()<outHeaders.length)sh.insertColumnsAfter(sh.getMaxColumns(),outHeaders.length-sh.getMaxColumns());
    const old=sh.getRange(1,1,1,outHeaders.length).getDisplayValues()[0];
    if(old.some(Boolean)&&old.some((v,i)=>v!==outHeaders[i]))throw new Error('歷史診斷工作表表頭不同，停止覆寫');
    if(sh.getMaxRows()<rows.length+1)sh.insertRowsAfter(sh.getMaxRows(),rows.length+1-sh.getMaxRows());
    if(sh.getLastRow()>1)sh.getRange(2,1,sh.getLastRow()-1,outHeaders.length).clearContent().setBackground(null);
    sh.getRange(1,1,1,outHeaders.length).setValues([outHeaders]).setFontWeight('bold').setBackground('#dcece5');
    if(rows.length){
      sh.getRange(2,1,rows.length,outHeaders.length).setValues(rows);
      sh.getRange(2,13,rows.length,3).setBackgrounds(rows.map(r=>Array(3).fill(r[12]==='有效'?'#e3f3e8':r[12]==='已取消'?'#eeeeee':'#fce5cd')));
    }
    sh.setFrozenRows(1);sh.setColumnWidth(15,380);ss.setActiveSheet(sh);
    count=rows.length;groupCount=new Set(selected.map(groupKey)).size;
  }finally{lock.releaseLock();}
  ui.alert('歷史診斷完成','共 '+count+' 筆、'+groupCount+' 組成全紀錄。已整理至「個人進階班歷史診斷」。本功能依現存資料及現行規則判讀，無法還原舊版未寫入的日期。',ui.ButtonSet.OK);
}

/** Read-only source history. Earlier attempts not logged cannot be reconstructed. */
function adminSearchPersonalClassOriginalHistory(){
  requireAdmin_();const ui=SpreadsheetApp.getUi(),p=ui.prompt('個人進階班原始回報查詢','輸入成全者或班員姓名（可輸入部分姓名）；查詢所有年度、原始判讀及待審核紀錄。',ui.ButtonSet.OK_CANCEL);
  if(p.getSelectedButton()!==ui.Button.OK)return;
  const q=p.getResponseText().trim();if(!q||q.length>120)throw new Error('請輸入有效姓名');
  const lock=LockService.getScriptLock();lock.waitLock(30000);
  let n=0;
  try{
    const ss=sheet_(),raw=new Map(),queue=new Map(),states=new Map(),seen=new Set(),rows=[];
    const idx=ss.getSheetByName('回報索引');
    if(idx&&idx.getLastRow()>1)idx.getRange(2,1,idx.getLastRow()-1,5).getValues().forEach(r=>states.set(String(r[0]),String(r[4])));
    reportSheets_('personalClass').forEach(sh=>{
      if(sh.getLastRow()<2)return;ensureSchema_(sh,'personalClass');
      sh.getRange(2,1,sh.getLastRow()-1,headersFor_('personalClass').length).getValues().forEach((r,i)=>{
        if(!r[0])return;const id=String(r[0]),obj={};
        TYPES.personalClass.fields.forEach((k,j)=>obj[k]=r[j+3]);
        if(raw.has(id))throw new Error('原始回報編號重複：'+id);
        raw.set(id,{obj,time:r[1],photo:String(r[r.length-1]||''),source:sh.getName()+' 第'+(i+2)+'列'});
      });
    });
    personalClassQueueRows_(personalClassNewReviewSheet_(false)).forEach(r=>{if(r[0])queue.set(String(r[0]),r);});
    const matches=(mentor,student)=>String(mentor||'').includes(q)||String(student||'').includes(q);
    const audit=ss.getSheetByName('個人進階班回報判讀紀錄');
    if(audit&&audit.getLastRow()>1){
      const width=Math.min(16,audit.getLastColumn());
      audit.getRange(2,1,audit.getLastRow()-1,width).getValues().forEach(r=>{
        const id=String(r[12]||''),actual=raw.get(id),held=queue.get(id);
        if(id)seen.add(id);
        if(!matches(r[6],r[7])&&!(actual&&matches(actual.obj.mentor,actual.obj.student)))return;
        const original=String(r[15]||'')||(held?String(held[11]||''):'');
        const note=original?'原始照片連結已保存':actual?'舊版僅有目前照片連結，不保證與送出當時相同':'舊版未保存照片連結';
        rows.push(['原始判讀紀錄',r[0],r[1],r[2],r[3],r[4],r[5],r[6],r[7],r[8],r[9],r[10],r[11],id,
          held?held[13]:states.get(id)||(actual?'舊版無索引':'未寫入正式回報'),original,actual?actual.photo:'',note,actual?actual.source:'',held?held[16]:'']);
      });
    }
    queue.forEach((r,id)=>{
      if(seen.has(id)||!matches(r[7],r[8]))return;seen.add(id);const actual=raw.get(id);
      rows.push(['原始待審核紀錄',r[2],r[1],r[3],r[4],r[5],r[6],r[7],r[8],r[10],r[9],'待審核',r[12],id,r[13],r[11],actual?actual.photo:'','判讀紀錄缺漏；依待審核原始資料',actual?actual.source:'',r[16]]);
    });
    raw.forEach((r,id)=>{
      const f=r.obj;if(seen.has(id)||!matches(f.mentor,f.student))return;
      rows.push(['歷史回溯（現存資料）',r.time,'',f.country,f.unit,f.district,f.classType,f.mentor,f.student,'',f.eventDate,'已寫入','無原始批次／未存入的日期無法還原',id,states.get(id)||'舊版無索引','',r.photo,'現存資料可能已修改，不代表當時完整填報',r.source,'']);
    });
    rows.sort((a,b)=>new Date(b[1])-new Date(a[1])||String(a[2]).localeCompare(String(b[2]))||Number(a[9])-Number(b[9]));
    const headers=['資料來源','回報時間','批次編號','國別','單位','區域','班別','成全者','班員','原填順序','上課日期','送出判讀','原因','回報編號','目前狀態','原始照片連結','目前照片連結','資料完整性','正式回報位置','審核說明'];
    const name='個人進階班原始回報查詢',sh=ss.getSheetByName(name)||ss.insertSheet(name);
    if(sh.getMaxColumns()<headers.length)sh.insertColumnsAfter(sh.getMaxColumns(),headers.length-sh.getMaxColumns());
    const old=sh.getRange(1,1,1,headers.length).getDisplayValues()[0];
    if(old.some(Boolean)&&old.some((v,i)=>v!==headers[i]))throw new Error('查詢分頁表頭不符，已停止');
    if(sh.getMaxRows()<rows.length+1)sh.insertRowsAfter(sh.getMaxRows(),rows.length+1-sh.getMaxRows());
    if(sh.getLastRow()>1)sh.getRange(2,1,sh.getLastRow()-1,headers.length).clearContent();
    sh.getRange(1,1,1,headers.length).setValues([headers]).setFontWeight('bold').setBackground('#dcece5');
    if(rows.length){sh.getRange(2,1,rows.length,headers.length).setValues(rows.map(r=>r.map(v=>typeof v==='string'?safeText_(v):v)));sh.getRange(2,2,rows.length,1).setNumberFormat('yyyy/MM/dd HH:mm:ss');}
    sh.setFrozenRows(1);sh.setColumnWidth(13,350);sh.setColumnWidth(18,350);ss.setActiveSheet(sh);n=rows.length;
  }finally{lock.releaseLock();}
  ui.alert('查詢完成','找到 '+n+' 筆。舊版未儲存的填寫日期及照片無法保證找回；已依資料來源標記。',ui.ButtonSet.OK);
}
