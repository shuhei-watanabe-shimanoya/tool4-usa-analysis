function onOpen() {
  const ui = SpreadsheetApp.getUi();
  ui.createMenu("カスタムメニュー")
    .addItem("結合データを作成", "mergeSheetsWithShortMonth")
    .addToUi();
}
