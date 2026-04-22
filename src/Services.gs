/**
 * 主程序：同步下載資料庫 (支援手動與自動觸發)
 */
function fetchDailyStockData() {
  try {
    const now = new Date();
    const tradeDate = getWriteTradeDate(now);
    
    // 1. 從證交所抓取資料
    const url = "https://openapi.twse.com.tw/v1/exchangeReport/STOCK_DAY_ALL";
    const response = UrlFetchApp.fetch(url);
    const apiData = JSON.parse(response.getContentText());
    
    if (!apiData || apiData.length === 0) {
      return "同步失敗：證交所目前未提供資料。";
    }
    
    // 2. 執行安全寫入 (不重複、不覆寫)
    const result = safeInsertStockData(tradeDate, apiData);
    
    // 3. 清理過舊資料 (保持效能)
    cleanupOldTradingDays();
    
    return `同步完成！\n執行時間：${Utilities.formatDate(now, "GMT+8", "HH:mm")}\n判定交易日：${tradeDate}\n${result}`;
    
  } catch (e) {
    return "同步發生錯誤：" + e.message;
  }
}

/**
 * 規則一：判定寫入日期
 */
function getWriteTradeDate(now) {
  const todayStr = Utilities.formatDate(now, "GMT+8", "yyyy-MM-dd");
  const hour = now.getHours();
  const min = now.getMinutes();
  
  const isTodayTrading = isTradingDay(todayStr);
  
  // 規則：當天為交易日且在 15:01 之後
  if (isTodayTrading && (hour > 15 || (hour === 15 && min > 0))) {
    return todayStr;
  } else {
    // 規則：當天非交易日，或在交易日 15:00 之前 -> 抓前一個交易日
    return getPreviousTradingDay(todayStr);
  }
}

/**
 * 規則二：避免重複寫入
 * 以「交易日期 + 股票代碼」為 Key 進行比對
 */
function safeInsertStockData(tradeDate, apiData) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName('stock_history');
  const data = sheet.getDataRange().getValues();
  
  // 建立已存在資料的索引 (只看該交易日的資料以提升速度)
  const existingKeys = new Set();
  for (let i = 1; i < data.length; i++) {
    const d = Utilities.formatDate(new Date(data[i][0]), "GMT+8", "yyyy-MM-dd");
    if (d === tradeDate) {
      existingKeys.add(tradeDate + "_" + data[i][1]); // Key: Date_Code
    }
  }
  
  // 過濾掉已存在的資料
  const newRows = [];
  apiData.forEach(item => {
    const key = tradeDate + "_" + item.Code;
    if (!existingKeys.has(key)) {
      newRows.push([
        tradeDate,
        item.Code,
        item.Name,
        parseFloat(item.OpeningPrice) || 0,
        parseFloat(item.HighestPrice) || 0,
        parseFloat(item.LowestPrice) || 0,
        parseFloat(item.ClosingPrice) || 0,
        parseInt(item.TradeVolume) || 0,
        parseInt(item.TradeValue) || 0,
        parseInt(item.Transaction) || 0
      ]);
    }
  });
  
  if (newRows.length > 0) {
    sheet.getRange(sheet.getLastRow() + 1, 1, newRows.length, 10).setValues(newRows);
    return `成功新增 ${newRows.length} 筆新資料。`;
  } else {
    return "此交易日資料已存在，略過寫入。";
  }
}

/**
 * 輔助：判斷是否為交易日
 */
function isTradingDay(dateStr) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('trading_calendar');
  const data = sheet.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    const d = Utilities.formatDate(new Date(data[i][0]), "GMT+8", "yyyy-MM-dd");
    if (d === dateStr) {
      return data[i][1] === true || data[i][1] === "TRUE";
    }
  }
  return false;
}

/**
 * 輔助：取得前一個交易日
 */
function getPreviousTradingDay(dateStr) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('trading_calendar');
  const data = sheet.getDataRange().getValues();
  // 從最後一行往回找比指定日期小且為 TRUE 的
  for (let i = data.length - 1; i >= 1; i--) {
    const d = Utilities.formatDate(new Date(data[i][0]), "GMT+8", "yyyy-MM-dd");
    const isTrading = data[i][1] === true || data[i][1] === "TRUE";
    if (d < dateStr && isTrading) {
      return d;
    }
  }
  return "2026-01-01"; // 保底
}

function cleanupOldTradingDays() {
  const maxDays = 80; // 設定保留天數
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('stock_history');
  const data = sheet.getDataRange().getValues();
  if (data.length <= 1) return;
  
  const allDates = [...new Set(data.slice(1).map(row => 
    Utilities.formatDate(new Date(row[0]), "GMT+8", "yyyy-MM-dd")
  ))].sort();
  
  if (allDates.length > maxDays) {
    const thresholdDate = allDates[allDates.length - maxDays];
    for (let i = sheet.getLastRow(); i >= 2; i--) {
      const d = Utilities.formatDate(new Date(sheet.getRange(i, 1).getValue()), "GMT+8", "yyyy-MM-dd");
      if (d < thresholdDate) {
        sheet.deleteRow(i);
      }
    }
  }
}
