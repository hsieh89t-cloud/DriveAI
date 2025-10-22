//** —— ToolboxServer.gs設定：讀寫 Script Properties，並同步 Config 分頁 —— */
function getConfigForUI_() {
  const sp = PropertiesService.getScriptProperties().getProperties();
  const sheetVals = readConfigSheet_(); // 回退用
  // 以 Script Properties 優先，沒有才用表格值
  const v = (k, def) => (sp[k] !== undefined ? sp[k] : (sheetVals[k] !== undefined ? sheetVals[k] : def));
  return {
    GEMINI_API_KEY: v('GEMINI_API_KEY',''),
    OPENAI_API_KEY: v('OPENAI_API_KEY',''),
    ROOT_FOLDER_ID: v('ROOT_FOLDER_ID',''),
    TARGET_FOLDERS_JSON: v('TARGET_FOLDERS_JSON',''),
    DRY_RUN: v('DRY_RUN','true'),
    BATCH_LIMIT: v('BATCH_LIMIT','10'),
    INCLUDE_SUBFOLDERS: v('INCLUDE_SUBFOLDERS','false'),
    USE_ADVANCED_MOVE: v('USE_ADVANCED_MOVE','true')
  };
}
function saveConfigFromUI_(obj) {
  // 基本驗證：TARGET_FOLDERS_JSON 必須是標準 JSON 或空
  if (obj.TARGET_FOLDERS_JSON) {
    try { JSON.parse(obj.TARGET_FOLDERS_JSON); } catch (e) {
      throw new Error('TARGET_FOLDERS_JSON 非有效 JSON：' + e.message);
    }
  }
  // 寫入 Script Properties
  const toSave = {
    GEMINI_API_KEY: String(obj.GEMINI_API_KEY || ''),
    OPENAI_API_KEY: String(obj.OPENAI_API_KEY || ''),
    ROOT_FOLDER_ID: String(obj.ROOT_FOLDER_ID || ''),
    TARGET_FOLDERS_JSON: String(obj.TARGET_FOLDERS_JSON || ''),
    DRY_RUN: String(obj.DRY_RUN || 'true'),
    BATCH_LIMIT: String(obj.BATCH_LIMIT || '10'),
    INCLUDE_SUBFOLDERS: String(obj.INCLUDE_SUBFOLDERS || 'false'),
    USE_ADVANCED_MOVE: String(obj.USE_ADVANCED_MOVE || 'true')
  };
  PropertiesService.getScriptProperties().setProperties(toSave, true);
  // 同步 Config 分頁（讓既有 getConfig_ 也讀得到）
  writeConfigSheet_(toSave);
  return '設定已儲存（Script Properties＋Config 分頁已同步）';
}
function readConfigSheet_() {
  const ss = SpreadsheetApp.getActive();
  const sh = ss.getSheetByName('Config');
  const out = {};
  if (!sh) return out;
  const last = sh.getLastRow();
  if (last < 2) return out;
  const vals = sh.getRange(2,1,last-1,2).getValues();
  for (const row of vals) if (row[0]) out[String(row[0]).trim()] = String(row[1] || '').trim();
  return out;
}
function writeConfigSheet_(kv) {
  const ss = SpreadsheetApp.getActive();
  let sh = ss.getSheetByName('Config');
  if (!sh) sh = ss.insertSheet('Config');
  if (sh.getLastRow() === 0) sh.appendRow(['Key','Value']);
  const last = sh.getLastRow();
  const map = {};
  const vals = sh.getRange(2,1,Math.max(0,last-1),2).getValues();
  for (let i=0;i<vals.length;i++) if (vals[i][0]) map[String(vals[i][0]).trim()] = i + 2;
  Object.keys(kv).forEach(k=>{
    if (map[k]) sh.getRange(map[k], 2).setValue(kv[k]);
    else sh.appendRow([k, kv[k]]);
  });
}

/** —— 快操作 —— */
// 將輸入文字解析成 ID 陣列，設定『📓檔案索引』G 欄為 OK
function approveIDsFromUI_(raw) {
  const ids = String(raw || '').split(/[\s,]+/).map(s=>s.trim()).filter(Boolean);
  if (!ids.length) return 0;
  const sh = SpreadsheetApp.getActive().getSheetByName('📓檔案索引');
  if (!sh) throw new Error("找不到『📓檔案索引』");
  const last = sh.getLastRow();
  if (last < 2) return 0;
  const data = sh.getRange(2,1,last-1,9).getValues();
  let n = 0;
  for (let i=0;i<data.length;i++) {
    const fileId = String(data[i][0] || '');
    if (ids.indexOf(fileId) >= 0) { sh.getRange(i+2, 7).setValue('OK'); n++; }
  }
  return n;
}
function callScanAndSuggest_() {
  if (typeof scanAndSuggest_ !== 'function') throw new Error('找不到 scanAndSuggest_()，請先貼入 AI_Processor.gs');
  scanAndSuggest_();
  return true;
}
function callExecuteApproved_() {
  if (typeof executeApproved_ !== 'function') throw new Error('找不到 executeApproved_()，請在函式工具箱複製新版或使用你既有版本');
  executeApproved_();
  return true;
}

function triggerAuth_TEMP() {
  // 這會呼叫 ToolboxServer.gs 中的私有函數
  // 它的唯一目的，是為了觸發 Google 彈出「授權」視窗
  
  Logger.log('正在觸發授權...');
  getConfigForUI_(); 
  Logger.log('授權觸發完畢。');
}