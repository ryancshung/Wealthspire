/**
 * 初始化系統：建立 2026 - 2050 超長線交易日曆
 */
function setupSystem() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let historySheet = ss.getSheetByName('stock_history') || ss.insertSheet('stock_history');
  let calendarSheet = ss.getSheetByName('trading_calendar');
  if (calendarSheet) calendarSheet.clearContents();
  else calendarSheet = ss.insertSheet('trading_calendar');
  
  const cHeaders = ['日期', '是否為交易日', '備註'];
  calendarSheet.getRange(1, 1, 1, 3).setValues([cHeaders]).setBackground('#f3f3f3').setFontWeight('bold');
  calendarSheet.setFrozenRows(1);
  
  const start = new Date('2026-01-01');
  const end = new Date('2050-12-31');
  let current = new Date(start);
  const rows = [];
  while (current <= end) {
    const day = current.getDay();
    const isTrading = (day !== 0 && day !== 6);
    rows.push([
      Utilities.formatDate(current, "GMT+8", "yyyy-MM-dd"),
      isTrading ? "TRUE" : "FALSE",
      isTrading ? "" : "週末"
    ]);
    current.setDate(current.getDate() + 1);
  }
  const chunkSize = 2000;
  for (let i = 0; i < rows.length; i += chunkSize) {
    const chunk = rows.slice(i, i + chunkSize);
    calendarSheet.getRange(i + 2, 1, chunk.length, 3).setValues(chunk);
  }
  Logger.log('2026-2050 超長線日曆已就緒！');
}

/**
 * 極速優化版：根據年份月份直接計算並讀取對應行數
 */
function getCalendarData(query) {
  const { year, month } = query;
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('trading_calendar');
  
  // 基準日 2026-01-01 在第 2 行
  const baseDate = new Date('2026-01-01');
  const targetDate = new Date(year, month, 1);
  
  // 計算天數差
  const diffDays = Math.floor((targetDate - baseDate) / (1000 * 60 * 60 * 24));
  const startRow = 2 + diffDays;
  const numRows = 31; // 最多抓 31 天
  
  // 只抓取該月份需要的範圍，不讀取整張表
  const data = sheet.getRange(startRow, 1, numRows, 2).getValues();
  
  const prefix = `${year}-${String(month + 1).padStart(2, '0')}`;
  return data
    .filter(row => {
      if (!row[0]) return false;
      const d = Utilities.formatDate(new Date(row[0]), "GMT+8", "yyyy-MM-dd");
      return d.startsWith(prefix);
    })
    .map(row => ({
      date: Utilities.formatDate(new Date(row[0]), "GMT+8", "yyyy-MM-dd"),
      isTrading: row[1] === true || row[1] === "TRUE"
    }));
}
