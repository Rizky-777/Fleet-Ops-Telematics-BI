/**
 * 05_WebApp_Controller.gs
 * Endpoint Web App (doGet + include) & API data lengkap untuk 7-menu BI.
 */
function doGet() {
  return HtmlService.createTemplateFromFile('Index')
    .evaluate()
    .setTitle('Fleet Ops & Telematics BI — 7-Menu Enterprise Apps Script')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}

function sanitizeCellValue_(val, header) {
  if (val instanceof Date) {
    if (String(header).toLowerCase() === 'periode') {
      return Utilities.formatDate(val, 'Asia/Jakarta', 'yyyy-MM');
    }
    return Utilities.formatDate(val, 'Asia/Jakarta', 'yyyy-MM-dd HH:mm:ss');
  }
  return val;
}

function getDashboardData() {
  const ss = SpreadsheetApp.getActiveSpreadsheet() || SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID);
  const readRows = (name) => {
    const sh = ss.getSheetByName(name);
    if (!sh || sh.getLastRow() < 2) return [];
    const vals = sh.getDataRange().getValues();
    const headers = vals[0];
    return vals.slice(1).map(r => {
      const obj = {};
      headers.forEach((h, i) => { obj[h] = sanitizeCellValue_(r[i], h); });
      return obj;
    });
  };

  const mapRows = readRows(CONFIG.SHEET_MAP);
  const unitMaskedCount = mapRows.filter(r => r.Entity_Type === 'UNIT').length;
  const drvMaskedCount = mapRows.filter(r => r.Entity_Type === 'DRV').length;

  return {
    spreadsheetUrl: ss.getUrl(),
    folderId: CONFIG.RAW_FOLDER_ID,
    monthlyKpi: readRows(CONFIG.SHEET_KPI).sort((a, b) => String(a.Periode).localeCompare(String(b.Periode))),
    units: readRows(CONFIG.SHEET_UNITS),
    dwell: readRows(CONFIG.SHEET_DWELL),
    audits: readRows(CONFIG.SHEET_AUDIT),
    driveFiles: getDriveFilesStatus_(ss),
    triggerEnabled: isAutoEtlTriggerEnabled_(),
    privacyStats: { unitMaskedCount: unitMaskedCount, drvMaskedCount: drvMaskedCount },
    generatedAt: new Date().toISOString()
  };
}
