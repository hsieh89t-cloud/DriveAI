// Config.gs
function getConfig_(){
  const sh=SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Config');
  if(!sh)throw new Error("找不到 'Config' 工作表");
  const range=sh.getRange(2,1,Math.max(sh.getLastRow()-1,0),2);
  const values=range.getValues();const cfg={};
  for(const row of values){if(row[0])cfg[String(row[0]).trim()]=String(row[1]).trim();}
  if(!cfg.OPENAI_API_KEY)throw new Error("請在 Config 填入 OPENAI_API_KEY");
  if(!cfg.ROOT_FOLDER_ID)throw new Error("請在 Config 填入 ROOT_FOLDER_ID");
  if(!cfg.TARGET_FOLDERS_JSON)throw new Error("請在 Config 填入 TARGET_FOLDERS_JSON（分類→資料夾ID 的 JSON）");
  if(!cfg.DRY_RUN)cfg.DRY_RUN='true';
  if(!cfg.BATCH_LIMIT)cfg.BATCH_LIMIT='10';
  if(!cfg.INCLUDE_SUBFOLDERS)cfg.INCLUDE_SUBFOLDERS='false';
  if(!cfg.USE_ADVANCED_MOVE)cfg.USE_ADVANCED_MOVE='true';
  return cfg;
}
function initSheets_(){
  const ss=SpreadsheetApp.getActiveSpreadsheet();
  let sh=ss.getSheetByName('Config');if(!sh)sh=ss.insertSheet('Config');
  if(sh.getLastRow()===0)sh.appendRow(['Key','Value']);
  const keys=['OPENAI_API_KEY','ROOT_FOLDER_ID','TARGET_FOLDERS_JSON','DRY_RUN','BATCH_LIMIT','INCLUDE_SUBFOLDERS','USE_ADVANCED_MOVE'];
  const have=sh.getRange(1,1,sh.getLastRow(),1).getValues().flat();
  for(const k of keys){if(have.indexOf(k)===-1)sh.appendRow([k,'']);}
  let si=ss.getSheetByName('📓檔案索引');if(!si)si=ss.insertSheet('📓檔案索引');
  if(si.getLastRow()===0){si.appendRow(['檔案ID','原檔案名稱','原路徑','AI建議名稱','AI建議分類','AI建議分類ID','使用者批准 (輸入OK)','系統執行狀態','錯誤訊息']);}
  let sc=ss.getSheetByName('📱iOS捷徑');if(!sc)sc=ss.insertSheet('📱iOS捷徑');
  if(sc.getLastRow()===0){sc.appendRow(['ID','名稱','WebhookURL','Token','備註','建立時間']);}
  let ipt=ss.getSheetByName('🧾輸入模板');if(!ipt)ipt=ss.insertSheet('🧾輸入模板');
  if(ipt.getLastRow()===0){ipt.appendRow(['ID','名稱','Schema/描述','建立時間']);}
  let fn=ss.getSheetByName('🔧函式清單');if(!fn)fn=ss.insertSheet('🔧函式清單');
  if(fn.getLastRow()===0){fn.appendRow(['ID','名稱','說明','啟用（true/false）','建立時間']);}
  let log=ss.getSheetByName('📝捷徑事件日誌');if(!log)log=ss.insertSheet('📝捷徑事件日誌');
  if(log.getLastRow()===0){log.appendRow(['時間','事件JSON']);}
}
