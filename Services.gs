// Services.gs
function ensureSheet_(name){const ss=SpreadsheetApp.getActiveSpreadsheet();let sh=ss.getSheetByName(name);if(!sh)sh=ss.insertSheet(name);return sh;}
function sheetAddRow_(sheetName,arr){const sh=ensureSheet_(sheetName);sh.appendRow(arr);return sh.getLastRow();}
function sheetFindRowById_(sheetName,id){const sh=ensureSheet_(sheetName);const last=sh.getLastRow();if(last<2)return-1;const vals=sh.getRange(2,1,last-1,1).getValues();for(let i=0;i<vals.length;i++){if(String(vals[i][0])===String(id))return i+2;}return-1;}
function sheetDeleteRowById_(sheetName,id){const r=sheetFindRowById_(sheetName,id);if(r>0)ensureSheet_(sheetName).deleteRow(r);return r>0;}
function shortcutAdd_(name,url,token){const id=Utilities.getUuid();sheetAddRow_('📱iOS捷徑',[id,name||'',url||'',token||'','',new Date()]);return id;}
function shortcutDelete_(id){return sheetDeleteRowById_('📱iOS捷徑',id);}
function iptAdd_(name,schemaOrDesc){const id=Utilities.getUuid();sheetAddRow_('🧾輸入模板',[id,name||'',schemaOrDesc||'',new Date()]);return id;}
function iptDelete_(id){return sheetDeleteRowById_('🧾輸入模板',id);}
function fnAdd_(name,desc,enabled){const id=Utilities.getUuid();sheetAddRow_('🔧函式清單',[id,name||'',desc||'',enabled?'true':'false',new Date()]);return id;}
function fnDelete_(id){return sheetDeleteRowById_('🔧函式清單',id);}

