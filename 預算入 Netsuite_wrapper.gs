function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('營收費用匯總')
    .addItem('營收+費用匯總', 'runRevenueAndExpenseSummary')
    .addToUi();
}

function runRevenueAndExpenseSummary() {
  NetsuiteBudgetLibrary.runRevenueAndExpenseSummary();
}
