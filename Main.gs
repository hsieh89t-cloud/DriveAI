// Main.gs
function onOpen() {
  const ui = SpreadsheetApp.getUi();
  
  // --- 1. 控制台選單 (來自 Main.gs) ---
  ui.createMenu('🧭 控制台')
    .addItem('健康檢查', 'healthcheck_')
    .addItem('初始化（建立必要分頁/欄位）', 'initAll_')
    .addToUi();

  // --- 2. AI 檔案管理選單 (來自 Main.gs) ---
  ui.createMenu('🤖 AI 檔案管理')
    .addItem('1. 掃描檔案並取得 AI 建議', 'scanAndSuggest_')
    .addItem('2. 執行已批准的動作（搬移/更名）', 'executeApproved_')
    .addToUi();
  
  // --- 3. 維運工具選單 (來自 Main.gs，已修正語法) ---
  ui.createMenu('🧩 維運工具（CRUD）')
    // --- ↓↓↓ 已修正語法，加入側邊欄按鈕 ↓↓↓ ---
    .addItem('🛠️ 開啟維護工具箱 (側邊欄)', 'openToolboxSidebar_') 
    .addSeparator()
    // --- ↑↑↑ 修正完畢 ↑↑↑ ---
    .addSubMenu(
      ui.createMenu('📱 iOS 捷徑')
        .addItem('新增捷徑', 'shortcutAdd__prompt_')
        .addItem('刪除捷徑（依ID）', 'shortcutDelete__prompt_')
    ) // addSubMenu 1 結束
    .addSubMenu(
      ui.createMenu('🧾 輸入模板（IPT）')
        .addItem('新增模板', 'iptAdd__prompt_')
        .addItem('刪除模板（依ID）', 'iptDelete__prompt_')
    ) // addSubMenu 2 結束
    .addSubMenu(
      ui.createMenu('🔧 函式（Function）')
        .addItem('新增函式', 'fnAdd__prompt_')
        .addItem('刪除函式（依ID）', 'fnDelete__prompt_')
    ) // addSubMenu 3 結束
    .addToUi();
}

// --- 以下是您 Main.gs 中原有的其他函數，全部保留 ---

function doPost(e) { 
  try { 
    const body = e && e.postData && e.postData.contents ? e.postData.contents : ''; 
    const obj = parseJsonSafe_(body); 
    logShortcutEvent_(obj); 
    return ContentService.createTextOutput(JSON.stringify({ status: 'ok', message: 'received' })).setMimeType(ContentService.MimeType.JSON); 
  } catch (err) { 
    return ContentService.createTextOutput(JSON.stringify({ status: 'fail', message: String(err) })).setMimeType(ContentService.MimeType.JSON); 
  } 
}

function doGet(e) { 
  return ContentService.createTextOutput(JSON.stringify({ status: 'ok', ts: new Date().toISOString() })).setMimeType(ContentService.MimeType.JSON); 
}

function healthcheck_() { 
  const cfg = getConfig_(); 
  SpreadsheetApp.getUi().alert('健康檢查 OK\nROOT_FOLDER_ID: ' + cfg.ROOT_FOLDER_ID); 
}

function initAll_() { 
  initSheets_(); 
  SpreadsheetApp.getUi().alert('初始化完成：必要分頁與欄位已建立/修正。'); 
}

function shortcutAdd__prompt_() { 
  const ui = SpreadsheetApp.getUi(); 
  const name = ui.prompt('捷徑名稱').getResponseText(); 
  const url = ui.prompt('Webhook URL（Shortcuts 端要呼叫本 WebApp 時可留空）').getResponseText(); 
  const token = ui.prompt('Token（可留空）').getResponseText(); 
  const id = shortcutAdd_(name, url, token); 
  ui.alert('已新增，ID=' + id); 
}

function shortcutDelete__prompt_() { 
  const ui = SpreadsheetApp.getUi(); 
  const id = ui.prompt('輸入捷徑ID').getResponseText(); 
  shortcutDelete_(id); 
  ui.alert('已刪除：' + id); 
}

function iptAdd__prompt_() { 
  const ui = SpreadsheetApp.getUi(); 
  const name = ui.prompt('輸入模板名稱').getResponseText(); 
  const schema = ui.prompt('JSON Schema（或描述文字）').getResponseText(); 
  const id = iptAdd_(name, schema); 
  ui.alert('已新增模板，ID=' + id); 
}

function iptDelete__prompt_() { 
  const ui = SpreadsheetApp.getUi(); 
  const id = ui.prompt('輸入模板ID').getResponseText(); 
  iptDelete_(id); 
  ui.alert('已刪除模板：' + id); 
}

function fnAdd__prompt_() { 
  const ui = SpreadsheetApp.getUi(); 
  const name = ui.prompt('函式名稱').getResponseText(); 
  const desc = ui.prompt('說明').getResponseText(); 
  const enabled = ui.prompt('是否啟用（true/false）').getResponseText(); 
  const id = fnAdd_(name, desc, enabled === 'true'); 
  ui.alert('已新增函式，ID=' + id); 
}

function fnDelete__prompt_() { 
  const ui = SpreadsheetApp.getUi(); 
  const id = ui.prompt('輸入函式ID').getResponseText(); 
  fnDelete_(id); 
  ui.alert('已刪除函式：' + id); 
}

/**
 * [此函數用來打開 HTML 側邊欄]
 */
function openToolboxSidebar_() {
  // 讀取 FunctionToolbox.html 檔案
  const html = HtmlService.createHtmlOutputFromFile('FunctionToolbox')
    .setTitle('維護工具箱');
  SpreadsheetApp.getUi().showSidebar(html);
}