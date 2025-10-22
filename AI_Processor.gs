/**
 * AI_Processor.gs
 */
function scanAndSuggest_(){
  const cfg=getConfig_();
  const rootId=cfg.ROOT_FOLDER_ID;
  const includeSub=cfg.INCLUDE_SUBFOLDERS==='true';
  const limit=parseInt(cfg.BATCH_LIMIT,10)||10;
  const targets=JSON.parse(cfg.TARGET_FOLDERS_JSON);
  const categories=Object.keys(targets);

  const sheet=mustGetSheet_('📓檔案索引');
  const processed=getProcessedIdsSet_(sheet);
  const files=listFiles_(rootId,includeSub,limit,processed);
  if(files.length===0){SpreadsheetApp.getUi().alert('沒有新檔案需要產生建議。');return;}

  const rows=[];
  for(const f of files){
    try{
      const text=getContentSnippet_(f);
      const ai=callAIToClassifyAI_(text,f.getName(),categories,cfg);
      if(ai.error)throw new Error(ai.error);
      const sug=mapAIToSuggestion_(ai,targets);
      rows.push([f.getId(),f.getName(),getParentName_(f),normalizeFileName_(sug.name||''),sug.category||'',sug.categoryId||'','','待批准','']);
    }catch(e){
      rows.push([f.getId(),f.getName(),getParentName_(f),'','','','','失敗',String(e.message)]);
    }
  }
  if(rows.length)sheet.getRange(sheet.getLastRow()+1,1,rows.length,9).setValues(rows);
  SpreadsheetApp.getUi().alert('完成：新增 '+rows.filter(function(r){return r[7]==='待批准';}).length+' 筆建議。');
}
function mustGetSheet_(name){const sh=SpreadsheetApp.getActiveSpreadsheet().getSheetByName(name);if(!sh)throw new Error('找不到工作表：'+name);return sh;}
function getProcessedIdsSet_(sheet){const last=sheet.getLastRow();const set=new Set();if(last<2)return set;const ids=sheet.getRange(2,1,last-1,1).getValues();for(var i=0;i<ids.length;i++)if(ids[i][0])set.add(String(ids[i][0]));return set;}
function listFiles_(folderId,includeSubfolders,maxCount,processedSet){
  const out=[];const folder=DriveApp.getFolderById(folderId);
  function walk_(fol){
    const it=fol.getFiles();while(it.hasNext()){const f=it.next();const id=f.getId();if(processedSet.has(id))continue;out.push(f);if(out.length>=maxCount)return true;}
    if(includeSubfolders){const sub=fol.getFolders();while(sub.hasNext()){const sf=sub.next();if(walk_(sf))return true;}}return false;
  }walk_(folder);return out;
}
function getContentSnippet_(file){
  var content='';var mt=file.getMimeType();
  try{
    if(mt===MimeType.GOOGLE_DOCS){content=DocumentApp.openById(file.getId()).getBody().getText();}
    else if(String(mt).startsWith('text/')){content=file.getBlob().getDataAsString('UTF-8');}
    else {content=file.getName();}
  }catch(e){content=file.getName();}
  if(content.length>2000)content=content.slice(0,2000);
  return content;
}
// OpenAI Chat Completions：回傳純 JSON
function callAIToClassifyAI_(content,fileName,categories,cfg){
  var key=cfg.OPENAI_API_KEY;if(!key)return{error:'OPENAI_API_KEY 未設定'};
  var url='https://api.openai.com/v1/chat/completions';
  var sys=['你是嚴格的檔案管理專家，輸出只允許 JSON，不能有任何多餘文字。','若無法判斷，請仍回傳合法 JSON，欄位留空字串。','JSON 結構：{\"suggested_name\":\"…\",\"suggested_category\":\"…\"}','suggested_category 必須從清單中擇一（或留空字串）。'].join('\\n');
  var user=['可用分類：['+categories.join(', ')+']','原始檔名:\"'+fileName.replace(/\"/g,'\\\\\"')+'\"','內容摘要:\"'+String(content).replace(/\"/g,'\\\\\"')+'\"','請只回傳 JSON，不能加註解、不能加說明、不能加反引號。'].join('\\n');
  var payload={model:'gpt-4o-mini',temperature:0,messages:[{role:'system',content:sys},{role:'user',content:user}]};
  var opt={method:'post',contentType:'application/json',headers:{Authorization:'Bearer '+key},payload:JSON.stringify(payload),muteHttpExceptions:true};
  try{
    var resp=UrlFetchApp.fetch(url,opt);var text=resp.getContentText();var json=JSON.parse(text);
    var out=(((json||{}).choices||[])[0]||{}).message;var raw=out&&out.content?out.content:'';var obj=parseJsonSafe_(raw);
    return {suggested_name:obj.suggested_name||'',suggested_category:obj.suggested_category||''};
  }catch(e){return {error:'AI_CALL_FAIL: '+e.message};}
}
function mapAIToSuggestion_(ai,targets){var cat=ai.suggested_category||'';var dstId=targets[cat]||'';return {name:ai.suggested_name||'',category:cat,categoryId:dstId};}
function getParentName_(file){try{var it=file.getParents();return it.hasNext()?it.next().getName():'';}catch(e){return '';}}
function executeApproved_(){
  const cfg=getConfig_();
  const DRY_RUN = cfg.DRY_RUN === 'true';
  const USE_ADV = cfg.USE_ADVANCED_MOVE === 'true';
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('📓檔案索引');
  if (!sh) {
    SpreadsheetApp.getUi().alert("找不到 '📓檔案索引' 工作表。");
    return;
  }
  const last = sh.getLastRow();
  if (last < 2) {
    SpreadsheetApp.getUi().alert('沒有任何待處理項目。');
    return;
  }
  const data = sh.getRange(2,1,last-1,9).getValues();
  // 計算需要處理的總數（僅統計核可且待批准者）
  const total = data.reduce(function(acc,row){ return (row[6]==='OK' && row[7]==='待批准') ? acc+1 : acc; }, 0);
  // 取得工作表右下角儲存格作為進度條
  const progressCell = sh.getRange(sh.getMaxRows(), sh.getMaxColumns());
  progressCell.setValue('進度: 0 / ' + total);
  SpreadsheetApp.flush();
  let processed = 0;
  let ok = 0;
  for (let i = 0; i < data.length; i++) {
    const row = data[i];
    const fileId = row[0];
    const newName = row[3];
    const dstFolderId = row[5];
    const approval = row[6];
    const status = row[7];
    const r = i + 2;
    if (approval === 'OK' && status === '待批准') {
      processed++;
      try {
        sh.getRange(r, 8).setValue('處理中');
        SpreadsheetApp.flush();
        if (!DRY_RUN) {
          if (newName) {
            try {
              DriveApp.getFileById(fileId).setName(normalizeFileName_(newName));
            } catch (e) {
              throw new Error('RENAME_FAIL: ' + e.message);
            }
          }
          if (dstFolderId) moveFile_(fileId, dstFolderId, USE_ADV);
        }
        sh.getRange(r, 8).setValue(DRY_RUN ? '預演成功' : '已完成');
        sh.getRange(r, 9).setValue('');
        ok++;
      } catch (e) {
        sh.getRange(r, 8).setValue('失敗');
        sh.getRange(r, 9).setValue(String(e.message));
      }
      // 更新進度條
      progressCell.setValue('進度: ' + processed + ' / ' + total);
      SpreadsheetApp.flush();
    }
  }
  // 完成後顯示完成進度
  progressCell.setValue('進度: ' + processed + ' / ' + total + '（完成）');
  SpreadsheetApp.getUi().alert('執行完成：' + ok + ' 筆。');
}

/*
 * 只補「待批准」且分類資訊為空的列。
 * 對於未填入 AI 建議分類或分類 ID 的列，重新呼叫 AI 分類，並填入建議名稱、分類與分類 ID。
 */
function reSuggestMissing_() {
  const cfg = getConfig_();
  const targets = JSON.parse(cfg.TARGET_FOLDERS_JSON || '{}');
  const categories = Object.keys(targets);
  if (!categories.length) {
    SpreadsheetApp.getUi().alert('TARGET_FOLDERS_JSON 空白，請先設定分類對應資料夾');
    return;
  }
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('📓檔案索引');
  if (!sh) {
    SpreadsheetApp.getUi().alert("找不到 '📓檔案索引' 工作表。");
    return;
  }
  const last = sh.getLastRow();
  if (last < 2) {
    SpreadsheetApp.getUi().alert('沒有資料列可處理');
    return;
  }
  const data = sh.getRange(2,1,last-1,9).getValues();
  let filled = 0;
  for (let i = 0; i < data.length; i++) {
    const row = data[i];
    const fileId = row[0];
    const origName = row[1];
    const aiName = row[3];
    const aiCat = row[4];
    const aiCatId = row[5];
    const status = row[7];
    if (status === '待批准' && (!aiCat || !aiCatId)) {
      try {
        // 讀取內容摘要
        const file = DriveApp.getFileById(fileId);
        const content = getContentSnippet_(file);
        // 呼叫 AI 分類（OpenAI 版本）
        const ai = callAIToClassifyAI_(content, origName || file.getName(), categories, cfg);
        if (ai && ai.error) throw new Error(ai.error);
        const sug = mapAIToSuggestion_(ai, targets);
        const newName = normalizeFileName_(sug.name || origName || '');
        sh.getRange(i+2,4,1,3).setValues([[newName, sug.category || '', sug.categoryId || '']]);
        sh.getRange(i+2,9).setValue('');
        filled++;
      } catch (e) {
        sh.getRange(i+2,9).setValue('補建議失敗：' + e.message);
      }
    }
  }
  SpreadsheetApp.getUi().alert('補齊完成：' + filled + ' 筆');
}
function moveFile_(fileId,destFolderId,useAdvanced){
  const file=DriveApp.getFileById(fileId);const dest=DriveApp.getFolderById(destFolderId);
  try{file.moveTo(dest);return;}catch(e){
    if(!useAdvanced)throw e;
    const meta=Drive.Files.get(fileId,{supportsAllDrives:true});const parentsInfo=(meta&&meta.parents)?meta.parents:[];
    const removeParents=parentsInfo.map(function(p){return p.id;}).join(',');
    const opt={supportsAllDrives:true,addParents:destFolderId};if(removeParents)opt.removeParents=removeParents;
    try{Drive.Files.update({},fileId,null,opt);}catch(e2){throw new Error('MOVE_FAIL: '+e2.message);}
  }
}
