/**
 * 03_Gov_Privacy.gs
 * Penyamaran identitas unit & pramudi untuk kepatuhan tata kelola data.
 */
function loadAnonMaps_(ss) {
  const sh = ss.getSheetByName(GOV_CONFIG.SHEET_MAP);
  const maps = { UNIT: {}, DRV: {}, newEntries: [] };
  if (sh && sh.getLastRow() > 1) {
    sh.getRange(2, 1, sh.getLastRow() - 1, 3).getValues().forEach(r => {
      if (maps[r[0]]) maps[r[0]][r[1]] = r[2];
    });
  }
  return maps;
}

function getAnonIdGov_(maps, type, rawVal) {
  if (!maps[type][rawVal]) {
    const nextNum = Object.keys(maps[type]).length + 1;
    const id = type + '-' + String(nextNum).padStart(2, '0');
    maps[type][rawVal] = id;
    maps.newEntries.push([type, rawVal, id]);
  }
  return maps[type][rawVal];
}

function saveAnonMaps_(ss, maps) {
  if (maps.newEntries.length > 0) appendRowsBatch_(ss.getSheetByName(GOV_CONFIG.SHEET_MAP), maps.newEntries);
}
