/**
 * Multi-Unit Periodic Report Aggregator
 * Consolidates standardized rows from multiple unit tabs into a single Master_Summary tab.
 */

const AGGREGATOR_CONFIG = {
  MASTER_SHEET: 'Master_Summary',
  EXCLUDED_SHEETS: ['Master_Summary', 'Config', 'Template'],
  HEADER_ROW: 1
};

function aggregateUnitReports() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let masterSheet = ss.getSheetByName(AGGREGATOR_CONFIG.MASTER_SHEET);

  if (!masterSheet) {
    masterSheet = ss.insertSheet(AGGREGATOR_CONFIG.MASTER_SHEET);
  }

  const sheets = ss.getSheets();
  const consolidatedRows = [];
  let headerCaptured = false;

  sheets.forEach(sheet => {
    const name = sheet.getName();
    if (AGGREGATOR_CONFIG.EXCLUDED_SHEETS.includes(name)) {
      return;
    }

    const values = sheet.getDataRange().getValues();
    if (values.length <= AGGREGATOR_CONFIG.HEADER_ROW) {
      return;
    }

    if (!headerCaptured) {
      consolidatedRows.push(['Source_Unit', ...values[0]]);
      headerCaptured = true;
    }

    for (let i = AGGREGATOR_CONFIG.HEADER_ROW; i < values.length; i++) {
      const row = values[i];
      const isRowEmpty = row.every(cell => cell === '' || cell === null);
      if (!isRowEmpty) {
        consolidatedRows.push([name, ...row]);
      }
    }
  });

  if (consolidatedRows.length > 0) {
    masterSheet.clearContents();
    masterSheet
      .getRange(1, 1, consolidatedRows.length, consolidatedRows[0].length)
      .setValues(consolidatedRows);
  }
}
