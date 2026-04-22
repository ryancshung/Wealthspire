function doGet(e) {
  if (e.parameter.api === 'true') {
    const action = e.parameter.action;
    let result;
    try {
      if (action === 'getStockHistory') {
        const query = JSON.parse(e.parameter.query);
        result = getStockHistory(query);
      }
      else if (action === 'getDates') result = getAvailableDates();
      else if (action === 'getCalendarData') result = getCalendarData(JSON.parse(e.parameter.query));
      else if (action === 'updateCalendar') result = updateCalendarDay(e.parameter.date, e.parameter.isTrading);
      else if (action === 'fetchDailyStockData') result = fetchDailyStockData();
    } catch (err) { result = { error: err.message }; }
    
    const jsonString = JSON.stringify(result);
    if (e.parameter.callback) {
      return ContentService.createTextOutput(e.parameter.callback + "(" + jsonString + ")")
        .setMimeType(ContentService.MimeType.JAVASCRIPT);
    }
    return ContentService.createTextOutput(jsonString).setMimeType(ContentService.MimeType.JSON);
  }

  const template = HtmlService.createTemplateFromFile('Index');
  return template.evaluate()
    .setTitle('Wealthspire 2050')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/**
 * 高效能查詢引擎
 */
function getStockHistory(query) {
  const { startDate, endDate, keyword } = query;
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('stock_history');
  const data = sheet.getDataRange().getValues();
  const headers = data.shift();
  
  const kw = keyword ? keyword.toString().toLowerCase() : "";
  
  // 核心優化：使用 filter 快速篩選
  const filtered = data.filter(row => {
    const tradeDate = Utilities.formatDate(new Date(row[0]), "GMT+8", "yyyy-MM-dd");
    
    // 1. 日期檢查
    if (startDate && tradeDate < startDate) return false;
    if (endDate && tradeDate > endDate) return false;
    
    // 2. 關鍵字檢查 (代號或名稱)
    if (kw) {
      const code = row[1].toString().toLowerCase();
      const name = row[2].toString().toLowerCase();
      if (!code.includes(kw) && !name.includes(kw)) return false;
    }
    
    return true;
  });
  
  // 3. 轉換為物件格式並限制回傳筆數 (防止超時)
  const limit = 2000; 
  return filtered.slice(0, limit).map(row => ({
    trade_date: Utilities.formatDate(new Date(row[0]), "GMT+8", "yyyy-MM-dd"),
    stock_code: row[1],
    stock_name: row[2],
    open_price: row[3],
    high_price: row[4],
    low_price: row[5],
    close_price: row[6],
    trade_volume: row[7]
  }));
}

function getAvailableDates() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('stock_history');
  const data = sheet.getDataRange().getValues();
  if (data.length <= 1) return [];
  
  const dates = [...new Set(data.slice(1).map(row => 
    Utilities.formatDate(new Date(row[0]), "GMT+8", "yyyy-MM-dd")
  ))].sort().reverse();
  
  return dates;
}
