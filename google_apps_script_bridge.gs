// Google Apps Script 桥接脚本（方案 A · 追加式归档）
function doGet() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("DailyBriefing");
  const rows = sheet.getDataRange().getValues();
  // 约定：A列=期数ID, B列=日期, C列=展示日期, D列=今日重点, E列=文章JSON数组
  const issues = [];
  for (let i = 1; i < rows.length; i++) {
    if (!rows[i][0]) continue;
    try {
      issues.push({
        id: String(rows[i][0]),
        date: String(rows[i][1]),
        displayDate: String(rows[i][2]),
        highlights: String(rows[i][3]),
        articles: JSON.parse(rows[i][4] || "[]")
      });
    } catch (err) {}
  }
  return ContentService
    .createTextOutput(JSON.stringify({ issues: issues.reverse() }))
    .setMimeType(ContentService.MimeType.JSON);
}
