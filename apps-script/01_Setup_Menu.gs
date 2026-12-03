/**
 * 01_Setup_Menu.gs
 * Menu Google Sheets & inisialisasi 6 tab master siap Looker Studio.
 */
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('Fleet Ops BI')
    .addItem('1. Setup Tab & Header Awal', 'initializeMasterSheets')
    .addItem('2. Jalankan ETL Semua File Baru (Drive)', 'runMonthlyTelematicsETL')
    .toUi();
}

function initializeMasterSheets() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const schemas = {
    [CONFIG.SHEET_KPI]: ['Periode', 'Total_Units', 'Moving_Units', 'Total_Mileage_Km', 'Total_Sub_Trips', 'Active_Drive_Hours', 'Dwell_Events', 'Total_Dwell_Hours', 'Missing_Driver', 'Zero_Odometer', 'Stale_GPS'],
    [CONFIG.SHEET_UNITS]: ['Periode', 'Unit_ID', 'Driver_ID', 'Region', 'Status', 'Speed_Kmh', 'Monthly_Mileage_Km', 'Odometer_Km', 'Has_Anomaly', 'Anomaly_Detail'],
    [CONFIG.SHEET_DWELL]: ['Periode', 'Dwell_Bucket', 'Event_Count', 'Total_Idle_Hours'],
    [CONFIG.SHEET_AUDIT]: ['Periode', 'Unit_ID', 'Anomaly_Type', 'Detail'],
    [CONFIG.SHEET_LOG]: ['File_Name', 'Periode', 'Processed_At'],
    [CONFIG.SHEET_MAP]: ['Entity_Type', 'Original_Hash_Key', 'Anon_ID']
  };

  Object.keys(schemas).forEach(name => {
    let sh = ss.getSheetByName(name);
    if (!sh) {
      sh = ss.insertSheet(name);
      sh.appendRow(schemas[name]);
      sh.setFrozenRows(1);
      sh.getRange(1, 1, 1, schemas[name].length)
        .setFontWeight('bold')
        .setBackground('#0f172a')
        .setFontColor('#ffffff');
    }
  });
}
