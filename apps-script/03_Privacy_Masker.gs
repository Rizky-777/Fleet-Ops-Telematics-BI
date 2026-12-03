/**
 * 03_Privacy_Masker.gs
 * Anonimisasi deterministik plat nomor & nama pramudi menjadi UNIT-XX / DRV-XX.
 */
function loadAnonymizationMaps_(ss) {
  const sh = ss.getSheetByName(CONFIG.SHEET_MAP);
  const maps = { UNIT: {}, DRV: {}, newEntries: [] };
  if (sh && sh.getLastRow() > 1) {
    sh.getRange(2, 1, sh.getLastRow() - 1, 3).getValues().forEach(r => {
      if (maps[r[0]]) maps[r[0]][r[1]] = r[2];
    });
  }
  return maps;
}

function getAnonId_(maps, type, rawVal) {
  if (!maps[type][rawVal]) {
    const nextNum = Object.keys(maps[type]).length + 1;
    const id = type + '-' + String(nextNum).padStart(2, '0');
    maps[type][rawVal] = id;
    maps.newEntries.push([type, rawVal, id]);
  }
  return maps[type][rawVal];
}

function saveAnonymizationMaps_(ss, maps) {
  if (maps.newEntries.length > 0) {
    appendRowsBatch_(ss.getSheetByName(CONFIG.SHEET_MAP), maps.newEntries);
  }
}
