/**
 * 04_Telematics_ETL.gs
 * Orkestrasi ETL multi-bulan: posisi, mileage, trip monitoring & 5 bucket dwell-time.
 */
function runMonthlyTelematicsETL(silent) {
  initializeMasterSheets();
  const ss = SpreadsheetApp.getActiveSpreadsheet() || SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID);
  const logSheet = ss.getSheetByName(CONFIG.SHEET_LOG);
  const processedFiles = new Set(
    logSheet.getLastRow() > 1
      ? logSheet.getRange(2, 1, logSheet.getLastRow() - 1, 1).getValues().flat()
      : []
  );

  const folder = DriveApp.getFolderById(CONFIG.RAW_FOLDER_ID);
  const files = folder.getFiles();
  const maps = loadAnonymizationMaps_(ss);
  let processedCount = 0;

  while (files.hasNext()) {
    const file = files.next();
    const fileName = file.getName();
    if (!fileName.toLowerCase().endsWith('.xlsx') || processedFiles.has(fileName)) continue;

    const periode = normalizePeriode_(fileName);
    const tempSheetId = convertXlsxToSheet_(file);

    try {
      const srcSs = SpreadsheetApp.openById(tempSheetId);
      processSingleMonthWorkbook_(ss, srcSs, periode, maps);
      saveAnonymizationMaps_(ss, maps);
      maps.newEntries = [];
      logSheet.appendRow([fileName, periode, new Date()]);
      processedCount++;
    } finally {
      DriveApp.getFileById(tempSheetId).setTrashed(true);
    }
  }

  if (!silent) {
    try {
      SpreadsheetApp.getUi().alert('ETL Multi-Bulan Selesai! File baru diproses: ' + processedCount);
    } catch (e) {}
  }
  return { processedCount: processedCount };
}

function processSingleMonthWorkbook_(masterSs, srcSs, periode, maps) {
  const posSh = srcSs.getSheetByName('Posisi Aktual');
  const milSh = srcSs.getSheetByName('jarak tempuh');
  const tripSh = srcSs.getSheetByName('Trip Monitoring');
  const latSh = srcSs.getSheetByName('Unit latest data');
  if (!posSh) throw new Error('Sheet "Posisi Aktual" tidak ditemukan pada ' + periode);

  const mileageMap = {};
  let totalMileage = 0;
  if (milSh && milSh.getLastRow() > 1) {
    milSh.getRange(2, 1, milSh.getLastRow() - 1, 5).getValues().forEach(r => {
      if (!r[0]) return;
      const uId = getAnonId_(maps, 'UNIT', String(r[0]).trim());
      const km = Number(r[4]) || 0;
      mileageMap[uId] = Math.round(km * 10) / 10;
      totalMileage += km;
    });
  }

  const staleUnits = new Set();
  const yearPrefix = periode.slice(0, 4);
  if (latSh && latSh.getLastRow() > 1) {
    latSh.getRange(2, 1, latSh.getLastRow() - 1, 3).getValues().forEach(r => {
      const plate = String(r[0] || '').trim();
      const coordTime = String(r[2] || '').trim();
      if (plate && yearPrefix && coordTime && !coordTime.startsWith(yearPrefix)) {
        staleUnits.add(getAnonId_(maps, 'UNIT', plate));
      }
    });
  }

  const posRows = posSh.getLastRow() > 1 ? posSh.getRange(2, 1, posSh.getLastRow() - 1, 8).getValues() : [];
  const unitOut = [];
  const auditOut = [];
  let movingCount = 0;
  let missingDriver = 0;
  let zeroOdo = 0;

  posRows.forEach(r => {
    const plate = String(r[1] || '').trim();
    if (!plate) return;
    const uId = getAnonId_(maps, 'UNIT', plate);
    const drvRaw = String(r[2] || '').trim();
    const dId = (!drvRaw || drvRaw === '-----') ? 'UNASSIGNED' : getAnonId_(maps, 'DRV', drvRaw);
    const speed = Number(r[4]) || 0;
    const odo = Number(r[5]) || 0;
    const loc = String(r[6] || '').replace(/\s+/g, ' ').trim();
    const region = classifyRegion_(loc);
    const status = speed > 0 ? 'Moving' : 'Parked / Idle';
    if (speed > 0) movingCount++;

    const anomalies = [];
    if (dId === 'UNASSIGNED') {
      missingDriver++;
      anomalies.push('MISSING_DRIVER');
      auditOut.push([periode, uId, 'MISSING_DRIVER', 'Kolom Driver bernilai -----']);
    }
    if (odo === 0) {
      zeroOdo++;
      anomalies.push('ZERO_ODOMETER');
      auditOut.push([periode, uId, 'ZERO_ODOMETER', 'Pembacaan Odometer 0.0 km']);
    }
    if (staleUnits.has(uId)) {
      anomalies.push('STALE_GPS');
      auditOut.push([periode, uId, 'STALE_GPS', 'Koordinat GPS tertinggal dari tahun sebelumnya']);
    }

    unitOut.push([
      periode, uId, dId, region, status,
      Math.round(speed * 10) / 10,
      mileageMap[uId] || 0,
      Math.round(odo * 10) / 10,
      anomalies.length > 0,
      anomalies.join(', ') || 'CLEAN'
    ]);
  });

  let subTrips = 0;
  let activeDriveHrs = 0;
  if (tripSh && tripSh.getLastRow() > 1) {
    tripSh.getRange(2, 1, tripSh.getLastRow() - 1, 12).getValues().forEach(r => {
      const noVal = String(r[0] || '').trim();
      if (!noVal) return;
      if (noVal.includes('.')) subTrips++;
      else activeDriveHrs += parseDurationHours_(r[10]);
    });
  }

  const dwellOut = [];
  let totalDwellEvents = 0;
  let totalDwellHours = 0;
  DWELL_BUCKETS.forEach(([shName, label]) => {
    const sh = srcSs.getSheetByName(shName);
    let ev = 0;
    let hrs = 0;
    if (sh && sh.getLastRow() > 1) {
      sh.getRange(2, 1, sh.getLastRow() - 1, 6).getValues().forEach(r => {
        if (String(r[0] || '').includes('.')) {
          ev++;
          hrs += parseDurationHours_(r[5]);
        }
      });
    }
    totalDwellEvents += ev;
    totalDwellHours += hrs;
    dwellOut.push([periode, label, ev, Math.round(hrs * 10) / 10]);
  });

  appendRowsBatch_(masterSs.getSheetByName(CONFIG.SHEET_UNITS), unitOut);
  appendRowsBatch_(masterSs.getSheetByName(CONFIG.SHEET_DWELL), dwellOut);
  appendRowsBatch_(masterSs.getSheetByName(CONFIG.SHEET_AUDIT), auditOut);
  masterSs.getSheetByName(CONFIG.SHEET_KPI).appendRow([
    periode, unitOut.length, movingCount, Math.round(totalMileage * 10) / 10,
    subTrips, Math.round(activeDriveHrs * 10) / 10,
    totalDwellEvents, Math.round(totalDwellHours * 10) / 10,
    missingDriver, zeroOdo, staleUnits.size
  ]);
}

function parseDurationHours_(val) {
  if (!val) return 0;
  if (val instanceof Date) return val.getHours() + val.getMinutes() / 60 + val.getSeconds() / 3600;
  let s = String(val).trim();
  if (!s || s === '-----') return 0;
  let days = 0;
  const m = s.match(/^(\d+)\s+days?,\s*(.+)$/i);
  if (m) { days = Number(m[1]) || 0; s = m[2].trim(); }
  const p = s.split(':').map(Number);
  if (p.length === 3 && !p.some(isNaN)) return days * 24 + p[0] + p[1] / 60 + p[2] / 3600;
  if (p.length === 2 && !p.some(isNaN)) return days * 24 + p[0] / 60 + p[1] / 3600;
  return 0;
}

function classifyRegion_(loc) {
  const u = loc.toUpperCase();
  if (/POOL HUMALA|WAREHOUSE HGM|BEKASI|JAWA BARAT|JAKARTA|BANTEN/.test(u)) return 'Jabodetabek & West Java';
  if (/LAMPUNG/.test(u)) return 'Lampung Corridor';
  if (/PALEMBANG|SUMATERA SELATAN|BANYUASIN/.test(u)) return 'South Sumatra Corridor';
  if (/JAMBI|RIAU|PEKANBARU/.test(u)) return 'Central Sumatra (Jambi/Riau)';
  if (/MEDAN|SUMATERA UTARA|ASAHAN|ACEH|SIMALUNGUN|LABUHAN|SIANTAR/.test(u)) return 'North Sumatra & Aceh';
  return 'Other / Transit';
}
