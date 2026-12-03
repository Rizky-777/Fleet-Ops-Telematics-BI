/**
 * 00_Config.gs
 * Konfigurasi terpusat untuk Pipeline ETL Telematika & BI (12 Bulan).
 */
const CONFIG = {
  SPREADSHEET_ID: '1P3OrSlKk2UbElShHSjkvfMV2BXpopkErQ7lKT3wemOA',
  RAW_FOLDER_ID: '1jDwAfpZ78DD1VPLp3AY2QRYFhdC2sp9O',
  SHEET_KPI: 'Master_Monthly_KPI',
  SHEET_UNITS: 'Master_Units',
  SHEET_DWELL: 'Master_Dwell_Time',
  SHEET_AUDIT: 'Data_Quality_Audit_Log',
  SHEET_LOG: 'Processed_Files_Log',
  SHEET_MAP: 'Mapping_Anonim_Private'
};

const DWELL_BUCKETS = [
  ['Parkir 1 Jam', '1-2 Hours'],
  ['Parkir 2 Jam', '2-3 Hours'],
  ['Parkir 3 Jam', '3-4 Hours'],
  ['Parkir 4 Jam', '4-5 Hours'],
  ['Parkir diatas 5 Jam', '>5 Hours']
];
