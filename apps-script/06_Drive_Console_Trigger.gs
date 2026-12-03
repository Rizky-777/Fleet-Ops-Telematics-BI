/**
 * 06_Drive_Console_Trigger.gs
 * Membaca daftar file .xlsx di Drive folder Req_Data_12M & mengelola Trigger otomatis ScriptApp.
 */
function getDriveFilesStatus_(ss) {
  const logSh = ss.getSheetByName(CONFIG.SHEET_LOG);
  const processedMap = {};
  if (logSh && logSh.getLastRow() > 1) {
    logSh.getRange(2, 1, logSh.getLastRow() - 1, 3).getValues().forEach(r => {
      processedMap[String(r[0])] = {
        periode: sanitizeCellValue_(r[1], 'Periode'),
        processedAt: sanitizeCellValue_(r[2], 'Processed_At')
      };
    });
  }

  const folder = DriveApp.getFolderById(CONFIG.RAW_FOLDER_ID);
  const files = folder.getFiles();
  const list = [];
  while (files.hasNext()) {
    const f = files.next();
    const name = f.getName();
    if (!name.toLowerCase().endsWith('.xlsx')) continue;
    const info = processedMap[name] || null;
    list.push({
      name: name,
      periode: normalizePeriode_(name),
      sizeKb: Math.round((f.getSize() / 1024) * 10) / 10,
      updatedAt: Utilities.formatDate(f.getLastUpdated(), 'Asia/Jakarta', 'yyyy-MM-dd HH:mm'),
      processed: Boolean(info),
      processedAt: info ? info.processedAt : '-'
    });
  }
  return list.sort((a, b) => a.periode.localeCompare(b.periode));
}

function isAutoEtlTriggerEnabled_() {
  return ScriptApp.getProjectTriggers().some(t => t.getHandlerFunction() === 'runMonthlyTelematicsETL');
}

function toggleAutoEtlTrigger(enable) {
  const existing = ScriptApp.getProjectTriggers().filter(t => t.getHandlerFunction() === 'runMonthlyTelematicsETL');
  existing.forEach(t => ScriptApp.deleteTrigger(t));

  if (enable) {
    ScriptApp.newTrigger('runMonthlyTelematicsETL')
      .timeBased()
      .onWeekDay(ScriptApp.WeekDay.MONDAY)
      .atHour(7)
      .create();
  }
  return { triggerEnabled: isAutoEtlTriggerEnabled_() };
}
