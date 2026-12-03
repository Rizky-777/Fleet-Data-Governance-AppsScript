/**
 * 04_DQ_Audit_Engine.gs
 * Mesin audit kualitas data, scoring per unit, dan klasifikasi kesiapan sensor.
 */
function runGovernanceAudit(silent) {
  initializeGovernanceSheets();
  const ss = SpreadsheetApp.getActiveSpreadsheet() || SpreadsheetApp.openById(GOV_CONFIG.SPREADSHEET_ID);
  const logSheet = ss.getSheetByName(GOV_CONFIG.SHEET_LOG);
  const processedFiles = new Set(
    logSheet.getLastRow() > 1 ? logSheet.getRange(2, 1, logSheet.getLastRow() - 1, 1).getValues().flat() : []
  );

  const folder = DriveApp.getFolderById(GOV_CONFIG.RAW_FOLDER_ID);
  const files = folder.getFiles();
  const maps = loadAnonMaps_(ss);
  let newlyAudited = 0;

  while (files.hasNext()) {
    const file = files.next();
    const fileName = file.getName();
    if (!fileName.toLowerCase().endsWith('.xlsx') || processedFiles.has(fileName)) continue;

    const periode = normalizePeriodeGov_(fileName);
    const tempId = convertXlsxToSheetGov_(file);
    try {
      const srcSs = SpreadsheetApp.openById(tempId);
      auditMonthWorkbook_(ss, srcSs, periode, maps);
      saveAnonMaps_(ss, maps);
      maps.newEntries = [];
      logSheet.appendRow([fileName, periode, new Date()]);
      newlyAudited++;
    } finally {
      DriveApp.getFileById(tempId).setTrashed(true);
    }
  }

  rebuildUnitScorecard_(ss);
  if (!silent) {
    try { SpreadsheetApp.getUi().alert('Audit Tata Kelola Selesai! File baru diaudit: ' + newlyAudited); } catch (e) {}
  }
  return { newlyAudited: newlyAudited };
}

function auditMonthWorkbook_(masterSs, srcSs, periode, maps) {
  const posSh = srcSs.getSheetByName('Posisi Aktual');
  const latSh = srcSs.getSheetByName('Unit latest data');
  if (!posSh || posSh.getLastRow() < 2) return;

  const staleUnits = new Set();
  const yearPrefix = periode.slice(0, 4);
  if (latSh && latSh.getLastRow() > 1) {
    latSh.getRange(2, 1, latSh.getLastRow() - 1, 3).getValues().forEach(r => {
      const plate = String(r[0] || '').trim();
      const ts = String(r[2] || '').trim();
      if (plate && yearPrefix && ts && !ts.startsWith(yearPrefix)) {
        staleUnits.add(getAnonIdGov_(maps, 'UNIT', plate));
      }
    });
  }

  const posRows = posSh.getRange(2, 1, posSh.getLastRow() - 1, 8).getValues();
  const anomalyRows = [];
  let unitCount = 0, totalScore = 0, missDrv = 0, zeroOdo = 0, staleCnt = 0;

  posRows.forEach(r => {
    const plate = String(r[1] || '').trim();
    if (!plate) return;
    unitCount++;
    const uId = getAnonIdGov_(maps, 'UNIT', plate);
    const drv = String(r[2] || '').trim();
    const odo = Number(r[5]) || 0;
    let dq = 100;

    if (!drv || drv === '-----') {
      dq -= DQ_PENALTIES.MISSING_DRIVER;
      missDrv++;
      anomalyRows.push([periode, uId, 'MEDIUM', 'DQ-DRV-01', 'Pramudi tidak terikat (-----)', 'Validasi shift dispatch sebelum trip']);
    }
    if (odo === 0) {
      dq -= DQ_PENALTIES.ZERO_ODOMETER;
      zeroOdo++;
      anomalyRows.push([periode, uId, 'HIGH', 'DQ-ODO-02', 'Sensor odometer terbaca 0.0 km', 'Jadwalkan inspeksi sensor CANBUS/odometer']);
    }
    if (staleUnits.has(uId)) {
      dq -= DQ_PENALTIES.STALE_GPS;
      staleCnt++;
      anomalyRows.push([periode, uId, 'HIGH', 'DQ-GPS-03', 'Timestamp GPS tertinggal tahun sebelumnya', 'Reset modul GPS & cek kartu SIM telematika']);
    }
    totalScore += Math.max(0, dq);
  });

  appendRowsBatch_(masterSs.getSheetByName(GOV_CONFIG.SHEET_ANOMALIES), anomalyRows);
  masterSs.getSheetByName(GOV_CONFIG.SHEET_TREND).appendRow([
    periode, unitCount, unitCount ? Math.round((totalScore / unitCount) * 10) / 10 : 0,
    missDrv, zeroOdo, staleCnt, missDrv + zeroOdo + staleCnt
  ]);
}

function rebuildUnitScorecard_(ss) {
  const anomSh = ss.getSheetByName(GOV_CONFIG.SHEET_ANOMALIES);
  const trendSh = ss.getSheetByName(GOV_CONFIG.SHEET_TREND);
  const mapSh = ss.getSheetByName(GOV_CONFIG.SHEET_MAP);
  const scSh = ss.getSheetByName(GOV_CONFIG.SHEET_SCORECARD);

  const totalMonths = Math.max(1, trendSh.getLastRow() - 1);
  const unitStats = {};

  if (mapSh.getLastRow() > 1) {
    mapSh.getRange(2, 1, mapSh.getLastRow() - 1, 3).getValues().forEach(r => {
      if (r[0] === 'UNIT') unitStats[r[2]] = { miss: 0, odo: 0, stale: 0 };
    });
  }

  if (anomSh.getLastRow() > 1) {
    anomSh.getRange(2, 1, anomSh.getLastRow() - 1, 6).getValues().forEach(r => {
      const uId = r[1], code = r[3];
      if (!unitStats[uId]) unitStats[uId] = { miss: 0, odo: 0, stale: 0 };
      if (code === 'DQ-DRV-01') unitStats[uId].miss++;
      if (code === 'DQ-ODO-02') unitStats[uId].odo++;
      if (code === 'DQ-GPS-03') unitStats[uId].stale++;
    });
  }

  const out = Object.keys(unitStats).sort().map(uId => {
    const s = unitStats[uId];
    const penalty = (s.miss * DQ_PENALTIES.MISSING_DRIVER + s.odo * DQ_PENALTIES.ZERO_ODOMETER + s.stale * DQ_PENALTIES.STALE_GPS) / totalMonths;
    const avgDq = Math.max(0, Math.round((100 - penalty) * 10) / 10);
    const readiness = s.odo > 0 || s.stale > 0 ? 'Needs Calibration' : 'Sensor Healthy';
    const tier = avgDq >= 95 ? 'Gold (>=95%)' : avgDq >= 80 ? 'Silver (80-94%)' : 'Action Required (<80%)';
    return [uId, totalMonths, avgDq, s.miss, s.odo, s.stale, readiness, tier];
  });

  if (scSh.getLastRow() > 1) scSh.getRange(2, 1, scSh.getLastRow() - 1, 8).clearContent();
  appendRowsBatch_(scSh, out);
}
