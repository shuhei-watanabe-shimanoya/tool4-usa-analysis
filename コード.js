function mergeSheetsWithShortMonth() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheets = ss.getSheets();
  const targetSheet = ss.getSheetByName('結合データ');

  let allData = [];
  let headerWritten = false;

  sheets.forEach(sheet => {
    const name = sheet.getName();
    // シート名が "asin_2025-06-01_2025-06-30" の場合
    const match = name.match(/^asin_(\d{4})-(\d{2})-\d{2}_\d{4}-\d{2}-\d{2}$/);
    if (match) {
      // 25-06 の形式に変換
      const shortMonth = match[1].slice(2) + '-' + match[2];
      const values = sheet.getDataRange().getValues();
      if (!headerWritten) {
        allData.push(['年月', ...values[0]]);
        headerWritten = true;
      }
      // 2行目以降を shortMonth 付きで追加
      for (let i = 1; i < values.length; i++) {
        allData.push([shortMonth, ...values[i]]);
      }
    }
  });

  // 「結合データ」シートを全削除して新データを書き込み
  targetSheet.clear();
  targetSheet.getRange(1, 1, allData.length, allData[0].length).setValues(allData);

  // A列で降順ソート（1行目はヘッダーなので除外）
  if (allData.length > 1) {
    targetSheet.getRange(2, 1, allData.length - 1, allData[0].length)
      .sort({column: 1, ascending: false});
  }
}
