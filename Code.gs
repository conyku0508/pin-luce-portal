/**
 * 屏仕建設 × 冉光 PIN LUCE｜前後台核對管理平台 Google Apps Script (GAS) 雲端資料庫
 *
 * 【部署步驟】
 * 1. 建立一個空白的 Google 試算表 (Google Sheets)，點選上方選單「擴充功能」->「Apps Script」。
 * 2. 將本檔案所有程式碼完整貼入 Code.gs（覆蓋原有內容），按 Ctrl+S 儲存。
 * 3. 點選右上角「部署」->「新增部署作業」：
 *    - 選取類型：「網頁應用程式 (Web App)」
 *    - 執行身分：「我 (Me)」
 *    - 誰可以存取：「任何人 (Anyone)」 ★務必選任何人，GitHub Pages 前台才能跨網域讀寫
 * 4. 複製產生的「網頁應用程式網址 (https://script.google.com/macros/s/.../exec)」。
 * 5. 回到網頁後台（預設管理密碼 admin888）貼上該網址並點選「儲存網址並推送目前資料至 Google Sheet」即完成串接！
 */

const DB_SHEET_NAME = 'APP_STATE_DB';

function doGet(e) {
  const action = (e && e.parameter && e.parameter.action) ? e.parameter.action : 'getState';
  if (action === 'getState') {
    const state = readStateFromSheet_();
    return jsonOutput_({ ok: true, state: state });
  }
  return jsonOutput_({ ok: true, message: 'PIN LUCE GAS Backend is running.' });
}

function doPost(e) {
  try {
    const raw = (e && e.postData && e.postData.contents) ? e.postData.contents : '{}';
    const payload = JSON.parse(raw);

    if (payload.action === 'saveState' && payload.state) {
      saveStateToSheet_(payload.state, payload.updatedBy || 'WebUser');
      syncReadableTabs_(payload.state);
      return jsonOutput_({ ok: true, updatedAt: new Date().toISOString() });
    }
    return jsonOutput_({ ok: false, error: 'Unknown action' });
  } catch (err) {
    return jsonOutput_({ ok: false, error: String(err) });
  }
}

function readStateFromSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(DB_SHEET_NAME);
  if (!sheet) return null;
  const val = sheet.getRange('A2').getValue();
  if (!val) return null;
  try {
    return JSON.parse(val);
  } catch (e) {
    return null;
  }
}

function saveStateToSheet_(state, updatedBy) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(DB_SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(DB_SHEET_NAME);
    sheet.getRange('A1:C1').setValues([['JSON_STATE', 'LAST_UPDATED_AT', 'UPDATED_BY']]);
    sheet.setFrozenRows(1);
  }
  sheet.getRange('A2:C2').setValues([[JSON.stringify(state), new Date(), updatedBy]]);
}

/**
 * 自動同步產出人類易讀的四大核對結果分頁，方便團隊直接在 Google Sheet 檢視與匯出報表
 */
function syncReadableTabs_(state) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  // 1. 待確認事項總表
  if (Array.isArray(state.confirmations)) {
    const sh1 = getOrCreateSheet_(ss, '1_待確認事項核對');
    sh1.clearContents();
    const rows1 = [['序號', '確認項目', '請協助確認／提供', '目前建議安排', '客戶回覆', '窗口／日期', '核對狀態']];
    state.confirmations.forEach(c => {
      rows1.push([c.id, c.title, c.ask, c.recommend, c.reply || '', c.contactDate || '', statusLabel_(c.status)]);
    });
    sh1.getRange(1, 1, rows1.length, rows1[0].length).setValues(rows1);
    sh1.setFrozenRows(1);
  }

  // 2. 創意素材選稿結果
  if (Array.isArray(state.creatives)) {
    const sh2 = getOrCreateSheet_(ss, '2_創意素材選稿結果');
    sh2.clearContents();
    const rows2 = [['編號', '波段', '主題名稱', '選定版本', '修改意見／備註', '狀態']];
    state.creatives.forEach(cr => {
      rows2.push([cr.code, cr.wave, cr.title, cr.selectedVersion || '尚未選稿', cr.feedback || '', statusLabel_(cr.status)]);
    });
    sh2.getRange(1, 1, rows2.length, rows2[0].length).setValues(rows2);
    sh2.setFrozenRows(1);
  }

  // 3. Google 關鍵字核對
  if (Array.isArray(state.semKeywords)) {
    const sh3 = getOrCreateSheet_(ss, '3_SEM關鍵字核對');
    sh3.clearContents();
    const rows3 = [['廣告群組', '關鍵字', '比對方式', '標題1', '標題2', '說明', '到達網址', '核對狀態', '客戶備註']];
    state.semKeywords.forEach(k => {
      rows3.push([k.group, k.keyword, k.match, k.h1, k.h2, k.desc, k.url, statusLabel_(k.status), k.note || '']);
    });
    sh3.getRange(1, 1, rows3.length, rows3[0].length).setValues(rows3);
    sh3.setFrozenRows(1);
  }

  // 4. GQ 拍攝選擇與節點
  if (Array.isArray(state.gqTimeline)) {
    const sh4 = getOrCreateSheet_(ss, '4_GQ採訪時程核對');
    sh4.clearContents();
    const selectedShoot = (state.settings && state.settings.gqSelectedDate) ? state.settings.gqSelectedDate : '待確認';
    const rows4 = [
      ['客戶選定拍攝日：', selectedShoot, '', '', '', ''],
      ['日期', '工作事項', '主要負責', '交付／回覆重點', '狀態', '備註']
    ];
    state.gqTimeline.forEach(g => {
      rows4.push([g.date, g.task, g.owner, g.focus, statusLabel_(g.status), g.note || '']);
    });
    sh4.getRange(1, 1, rows4.length, rows4[0].length).setValues(rows4);
    sh4.setFrozenRows(2);
  }

  // 5. 雲端檔案連結清單
  if (Array.isArray(state.resources)) {
    const sh5 = getOrCreateSheet_(ss, '5_雲端檔案連結清單');
    sh5.clearContents();
    const rows5 = [['分類', '檔案主標題', '版本／副標題', '雲端共用連結']];
    state.resources.forEach(r => {
      rows5.push([r.category || '', r.title || '', r.subtitle || '', r.url || '']);
    });
    sh5.getRange(1, 1, rows5.length, rows5[0].length).setValues(rows5);
    sh5.setFrozenRows(1);
  }
}

function getOrCreateSheet_(ss, name) {
  let sh = ss.getSheetByName(name);
  if (!sh) sh = ss.insertSheet(name);
  return sh;
}

function statusLabel_(st) {
  if (st === 'approved') return '已確認核定';
  if (st === 'discussing') return '討論修改中';
  return '待客戶回覆';
}

function jsonOutput_(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}
