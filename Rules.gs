// Rules.gs
const ERROR_CODES={AI_CALL_FAIL:'AI 呼叫失敗',AI_PARSE_FAIL:'AI 回覆解析失敗',RENAME_FAIL:'重新命名失敗',MOVE_FAIL:'搬移失敗',NO_PERMISSION:'權限不足或目標不存在'};
function normalizeFileName_(name){return String(name||'').replace(/[\\/:*?"<>|]/g,' ').trim();}