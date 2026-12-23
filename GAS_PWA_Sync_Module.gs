/**
 * ============================================================================
 * WarmPulse iPhone 15 Pro PWA - Google Apps Script 雙向同步擴充模組 (V1.0)
 * 使用方式：
 * 1. 在您現有的 Google Apps Script 專案左側點擊「+」->「指令碼」，命名為 PWA_Sync
 * 2. 將本檔案完整貼上並儲存 (Ctrl+S)
 * 3. 執行一次 initPwaDatabaseSheet() 自動在您的 Google Drive 建立同步資料庫試算表
 * 4. 在原本的 doGet(e) 與 doPost(e) 最上方補上呼叫路由（見本檔最下方說明）
 * 5. 重新部署新版本即可讓 iPhone 15 Pro 與電腦端即時同步！
 * ============================================================================
 */

// 1. 初次使用執行一次：自動建立 WarmPulse Google Sheets 資料庫
function initPwaDatabaseSheet() {
  const props = PropertiesService.getScriptProperties();
  let sheetId = props.getProperty('PWA_DB_SHEET_ID');
  if (sheetId) {
    try {
      const existing = SpreadsheetApp.openById(sheetId);
      Logger.log('✅ 資料庫已存在：' + existing.getUrl());
      return existing.getUrl();
    } catch (e) {}
  }

  const ss = SpreadsheetApp.create('WarmPulse_Personal_DB');
  sheetId = ss.getId();
  props.setProperty('PWA_DB_SHEET_ID', sheetId);

  const defaultSheet = ss.getSheets()[0];
  defaultSheet.setName('StateBackup');
  defaultSheet.getRange('A1:B1').setValues([['UpdatedAt', 'StateJSON']]);

  const stockSheet = ss.insertSheet('StockNotes');
  stockSheet.getRange('A1:G1').setValues([
    ['Code', 'Name', 'Cost', 'Shares', 'TargetPrice', 'StopLoss', 'Note']
  ]);

  Logger.log('🎉 已成功建立 WarmPulse 同步資料庫：' + ss.getUrl());
  return ss.getUrl();
}

// 2. 取得目前動態自選股清單（與 Telegram/LINE 機器人共用）
function getPwaStockList_() {
  const props = PropertiesService.getScriptProperties();
  const saved = props.getProperty('DYNAMIC_TW_STOCKS');
  if (saved) {
    try {
      const arr = JSON.parse(saved);
      if (Array.isArray(arr) && arr.length > 0) return arr;
    } catch (e) {}
  }
  return (typeof CONFIG !== 'undefined' && CONFIG.TW_STOCKS)
    ? CONFIG.TW_STOCKS
    : ['00882', '1727', '2002', '2312', '2324', '3176', '3481', '5452'];
}

// 3. 雙引擎台股即時報價 JSON（證交所主線 + Yahoo Finance 備援，含五檔與漲跌幅）
function fetchPwaStocksJson_(stockList) {
  const otcKnown = ['3176', '5452'];
  const results = [];

  // 先嘗試證交所 MIS 批次查詢
  let twseMap = {};
  try {
    const queryStr = stockList.map(c => (otcKnown.includes(c) ? `otc_${c}.tw` : `tse_${c}.tw`)).join('|');
    const url = `https://mis.twse.com.tw/stock/api/getStockInfo.jsp?ex_ch=${encodeURIComponent(queryStr)}&json=1&delay=0&_=${Date.now()}`;
    const res = UrlFetchApp.fetch(url, {
      muteHttpExceptions: true,
      headers: { 'User-Agent': 'Mozilla/5.0', 'Referer': 'https://mis.twse.com.tw/stock/fibest.jsp' }
    });
    if (res.getResponseCode() === 200) {
      const json = JSON.parse(res.getContentText());
      (json.msgArray || []).forEach(item => {
        if (item.c && item.n) twseMap[item.c] = item;
      });
    }
  } catch (e) {}

  stockList.forEach(code => {
    const item = twseMap[code];
    if (item) {
      const bids = (item.b || '').split('_').filter(Boolean).slice(0, 5).map(Number);
      const bidVols = (item.g || '').split('_').filter(Boolean).slice(0, 5).map(Number);
      const asks = (item.a || '').split('_').filter(Boolean).slice(0, 5).map(Number);
      const askVols = (item.f || '').split('_').filter(Boolean).slice(0, 5).map(Number);
      const prev = parseFloat(item.y) || 0;
      const price = (item.z && item.z !== '-') ? parseFloat(item.z) : (bids[0] || prev);
      const change = price - prev;
      const changePct = prev ? (change / prev) * 100 : 0;

      results.push({
        code: code,
        name: item.n,
        price: Number(price.toFixed(2)),
        prevClose: Number(prev.toFixed(2)),
        change: Number(change.toFixed(2)),
        changePct: Number(changePct.toFixed(2)),
        high: parseFloat(item.h) || price,
        low: parseFloat(item.l) || price,
        volume: parseInt(item.v || '0', 10),
        time: item.t || '',
        bids: bids.map((p, i) => ({ price: p, vol: bidVols[i] || 0 })),
        asks: asks.map((p, i) => ({ price: p, vol: askVols[i] || 0 }))
      });
    } else {
      // Yahoo Finance 備援
      const yf = fetchYahooSingleStock_(code, otcKnown.includes(code));
      if (yf) results.push(yf);
    }
  });
  return results;
}

function fetchYahooSingleStock_(code, isOtc) {
  const suffixes = isOtc ? ['.TWO', '.TW'] : ['.TW', '.TWO'];
  for (let i = 0; i < suffixes.length; i++) {
    try {
      const url = `https://query1.finance.yahoo.com/v8/finance/chart/${code}${suffixes[i]}?interval=1d&range=5d`;
      const res = UrlFetchApp.fetch(url, { muteHttpExceptions: true, headers: { 'User-Agent': 'Mozilla/5.0' } });
      if (res.getResponseCode() !== 200) continue;
      const json = JSON.parse(res.getContentText());
      const meta = json.chart && json.chart.result && json.chart.result[0] && json.chart.result[0].meta;
      if (!meta || !meta.regularMarketPrice) continue;
      const price = meta.regularMarketPrice;
      const prev = meta.chartPreviousClose || meta.previousClose || price;
      const change = price - prev;
      const changePct = prev ? (change / prev) * 100 : 0;
      return {
        code: code,
        name: meta.shortName || code,
        price: Number(price.toFixed(2)),
        prevClose: Number(prev.toFixed(2)),
        change: Number(change.toFixed(2)),
        changePct: Number(changePct.toFixed(2)),
        high: Number((meta.regularMarketDayHigh || price).toFixed(2)),
        low: Number((meta.regularMarketDayLow || price).toFixed(2)),
        volume: Math.round((meta.regularMarketVolume || 0) / 1000),
        time: 'Yahoo',
        bids: [],
        asks: []
      };
    } catch (e) {}
  }
  return null;
}

// 4. 除權息預告
function fetchPwaDividends_(stockList) {
  try {
    const res = UrlFetchApp.fetch('https://openapi.twse.com.tw/v1/exchangeReport/TWT48U', { muteHttpExceptions: true });
    if (res.getResponseCode() !== 200) return [];
    const list = JSON.parse(res.getContentText());
    return list
      .filter(r => stockList.includes(r.Code))
      .map(r => `${r.Code} ${r.Name} ${r.ExdividendDate} 除息 $${r.CashDividend}`);
  } catch (e) {
    return [];
  }
}

// 5. 讀取今日 Compal WorkCalendar 會議
function fetchPwaTodayMeetings_() {
  try {
    const calName = (typeof CONFIG !== 'undefined' && CONFIG.WORK_CALENDAR_NAME) ? CONFIG.WORK_CALENDAR_NAME : 'WorkCalendar';
    const cals = CalendarApp.getCalendarsByName(calName);
    if (!cals || cals.length === 0) return [];
    const now = new Date();
    const start = new Date(now.getFullYear(), now.getMonth(), now.getDate(), 0, 0, 0);
    const end = new Date(now.getFullYear(), now.getMonth(), now.getDate(), 23, 59, 59);
    return cals[0].getEvents(start, end).map(ev => ({
      time: ev.isAllDayEvent() ? '全天' : `${Utilities.formatDate(ev.getStartTime(), 'Asia/Taipei', 'HH:mm')} - ${Utilities.formatDate(ev.getEndTime(), 'Asia/Taipei', 'HH:mm')}`,
      title: ev.getTitle(),
      location: ev.getLocation() || '線上會議'
    }));
  } catch (e) {
    return [];
  }
}

// 6. 讀取雲端儲存的個人狀態 JSON (任務/專案/習慣/帳單/持股筆記)
function readPwaState_() {
  const sheetId = PropertiesService.getScriptProperties().getProperty('PWA_DB_SHEET_ID');
  if (!sheetId) return null;
  try {
    const sheet = SpreadsheetApp.openById(sheetId).getSheetByName('StateBackup');
    const raw = sheet.getRange('B2').getValue();
    return raw ? JSON.parse(raw) : null;
  } catch (e) {
    return null;
  }
}

function savePwaState_(stateObj) {
  const props = PropertiesService.getScriptProperties();
  let sheetId = props.getProperty('PWA_DB_SHEET_ID');
  if (!sheetId) {
    initPwaDatabaseSheet();
    sheetId = props.getProperty('PWA_DB_SHEET_ID');
  }
  const ss = SpreadsheetApp.openById(sheetId);
  const sheet = ss.getSheetByName('StateBackup');
  sheet.getRange('A2:B2').setValues([[new Date().toISOString(), JSON.stringify(stateObj)]]);

  // 同步更新動態自選股清單，讓 LINE/Telegram 機器人一起生效
  if (stateObj && Array.isArray(stateObj.stockCodes) && stateObj.stockCodes.length > 0) {
    props.setProperty('DYNAMIC_TW_STOCKS', JSON.stringify(stateObj.stockCodes));
  }
}

// 7. 供 doGet(e) 呼叫：回傳完整 PWA 同步封包
function handlePwaGetSync() {
  const stockCodes = getPwaStockList_();
  let weatherText = '三峽 / 內湖 氣象同步中';
  try {
    if (typeof fetchCWAWeather3Days === 'function') weatherText = fetchCWAWeather3Days();
  } catch (e) {}

  const payload = {
    ok: true,
    syncedAt: Utilities.formatDate(new Date(), 'Asia/Taipei', 'HH:mm:ss'),
    weather: weatherText,
    meetings: fetchPwaTodayMeetings_(),
    stocks: fetchPwaStocksJson_(stockCodes),
    dividends: fetchPwaDividends_(stockCodes),
    savedState: readPwaState_()
  };
  return ContentService.createTextOutput(JSON.stringify(payload))
    .setMimeType(ContentService.MimeType.JSON);
}

// 8. 供 doPost(e) 呼叫：儲存 iPhone PWA 變更
function handlePwaPostSave(bodyObj) {
  if (bodyObj && bodyObj.state) {
    savePwaState_(bodyObj.state);
  }
  return ContentService.createTextOutput(JSON.stringify({ ok: true, savedAt: new Date().toISOString() }))
    .setMimeType(ContentService.MimeType.JSON);
}

/**
 * ============================================================================
 * 【必看】請在您原本 程式碼.gs 的 doGet(e) 與 doPost(e) 最上方各補上 3 行：
 *
 * function doGet(e) {
 *   if (e && e.parameter && e.parameter.action === 'pwa_sync') {
 *     return handlePwaGetSync();
 *   }
 *   // ...原本的 doGet 程式碼...
 * }
 *
 * function doPost(e) {
 *   if (e && e.postData && e.postData.contents) {
 *     const parsed = JSON.parse(e.postData.contents);
 *     if (parsed && parsed.source === 'warmpulse_pwa') {
 *       return handlePwaPostSave(parsed);
 *     }
 *   }
 *   // ...原本的 Telegram / LINE doPost 程式碼...
 * }
 * ============================================================================
 */
