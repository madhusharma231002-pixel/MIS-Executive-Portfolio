// Optional Google Sheets starter: adds a menu and refresh timestamp.
function onOpen() {
  SpreadsheetApp.getUi().createMenu('MIS Tools')
    .addItem('Update report timestamp', 'updateReportTimestamp').addToUi();
}
function updateReportTimestamp() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName('MIS_Summary') || ss.getSheetByName('MIS_Dashboard');
  if (!sheet) { SpreadsheetApp.getUi().alert('Summary sheet not found.'); return; }
  sheet.getRange('D1').setValue('Last refreshed');
  sheet.getRange('E1').setValue(new Date()).setNumberFormat('dd-mmm-yyyy hh:mm');
  SpreadsheetApp.getUi().alert('Report timestamp updated.');
}
