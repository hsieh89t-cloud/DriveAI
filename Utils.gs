// Utils.gs
function parseJsonSafe_(text){
  if(!text)return{};
  try{return JSON.parse(text);}catch(e){
    const m=String(text).replace(/```json/g,'').replace(/```/g,'').match(/\{[\s\S]*\}/);
    if(m){try{return JSON.parse(m[0]);}catch(e2){}}
    return {};
  }
}
function withRetry_(fn,times,baseMs){times=times||3;baseMs=baseMs||400;let last;for(let i=0;i<times;i++){try{return fn();}catch(e){last=e;Utilities.sleep(baseMs*Math.pow(2,i));}}throw last;}
function logShortcutEvent_(obj){const sh=SpreadsheetApp.getActiveSpreadsheet().getSheetByName('📝捷徑事件日誌');if(!sh)return;sh.appendRow([new Date(),JSON.stringify(obj)]);}
