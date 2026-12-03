/**
 * 05_WebApp_Controller.gs
 * Endpoint Web App (doGet + HTML partial include) & API data untuk client.
 */
function doGet() {
  return HtmlService.createTemplateFromFile('Index')
    .evaluate()
    .setTitle('Fleet Ops & Telematics BI — Google Apps Script')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}

function getDashboardData() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const readRows = (name) => {
    const sh = ss.getSheetByName(name);
    if (!sh || sh.getLastRow() < 2) return [];
    const vals = sh.getDataRange().getValues();
    const headers = vals[0];
    return vals.slice(1).map(r => {
      const obj = {};
      headers.forEach((h, i) => { obj[h] = r[i]; });
      return obj;
    });
  };

  return {
    spreadsheetUrl: ss.getUrl(),
    folderId: CONFIG.RAW_FOLDER_ID,
    monthlyKpi: readRows(CONFIG.SHEET_KPI).sort((a, b) => String(a.Periode).localeCompare(String(b.Periode))),
    units: readRows(CONFIG.SHEET_UNITS),
    dwell: readRows(CONFIG.SHEET_DWELL),
    audits: readRows(CONFIG.SHEET_AUDIT),
    generatedAt: new Date().toISOString()
  };
}
