/**
 * ============================================================================
 * FLEET DATA GOVERNANCE, QUALITY SCORECARD & AUTOMATED REPORTING SUITE
 * Google Apps Script (V8 Runtime) — Project 2 (Tata Kelola Data & Pelaporan)
 * Prasyarat: Aktifkan Services (+) -> Drive API di Apps Script Editor
 * ============================================================================
 */

const GOV_CONFIG = {
  RAW_FOLDER_ID: '1jDwAfpZ78DD1VPLp3AY2QRYFhdC2sp9O',
  SHEET_SCORECARD: 'Gov_Unit_DQ_Scorecard',
  SHEET_TREND: 'Gov_Monthly_Audit_Trend',
  SHEET_ANOMALIES: 'Gov_Anomaly_Registry',
  SHEET_RBAC: 'Gov_RBAC_Matrix',
  SHEET_BRD: 'Gov_Accounting_Maint_BRD',
  SHEET_LOG: 'Gov_Processed_Log',
  SHEET_MAP: 'Gov_Mapping_Anonim_Private'
};

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('Fleet Governance')
    .addItem('1. Setup Tab Tata Kelola & RBAC', 'initializeGovernanceSheets')
    .addItem('2. Jalankan Audit Kualitas Data (Drive)', 'runGovernanceAudit')
    .addItem('3. Kirim Ringkasan Audit ke Email Saya', 'sendGovernanceDigestEmail')
    .toUi();
}

function doGet() {
  return HtmlService.createTemplateFromFile('GovernanceApp')
    .evaluate()
    .setTitle('Fleet Data Governance & DQ Scorecard — Apps Script')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function getGovernanceData() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const readRows = (name) => {
    const sh = ss.getSheetByName(name);
    if (!sh || sh.getLastRow() < 2) return [];
    const vals = sh.getDataRange().getValues();
    const headers = vals[0];
    return vals.slice(1).map(r => {
      const o = {};
      headers.forEach((h, i) => { o[h] = r[i]; });
      return o;
    });
  };

  return {
    spreadsheetUrl: ss.getUrl(),
    folderId: GOV_CONFIG.RAW_FOLDER_ID,
    scorecard: readRows(GOV_CONFIG.SHEET_SCORECARD),
    trend: readRows(GOV_CONFIG.SHEET_TREND).sort((a, b) => String(a.Periode).localeCompare(String(b.Periode))),
    anomalies: readRows(GOV_CONFIG.SHEET_ANOMALIES),
    rbac: readRows(GOV_CONFIG.SHEET_RBAC),
    brd: readRows(GOV_CONFIG.SHEET_BRD),
    generatedAt: new Date().toISOString()
  };
}

function initializeGovernanceSheets() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const schemas = {
    [GOV_CONFIG.SHEET_SCORECARD]: ['Unit_ID', 'Months_Observed', 'Avg_DQ_Score_Pct', 'Missing_Driver_Count', 'Zero_Odometer_Count', 'Stale_GPS_Count', 'Sensor_Readiness', 'Governance_Tier'],
    [GOV_CONFIG.SHEET_TREND]: ['Periode', 'Units_Audited', 'Avg_DQ_Score_Pct', 'Missing_Driver', 'Zero_Odometer', 'Stale_GPS', 'Total_Flags'],
    [GOV_CONFIG.SHEET_ANOMALIES]: ['Periode', 'Unit_ID', 'Severity', 'Rule_Code', 'Finding_Detail', 'Recommended_Action'],
    [GOV_CONFIG.SHEET_RBAC]: ['Role_Name', 'Raw_PII_Access', 'Master_KPI_View', 'DQ_Audit_Write', 'Maintenance_Accounting_Export', 'Security_Control'],
    [GOV_CONFIG.SHEET_BRD]: ['Module', 'Data_Source', 'Integration_Rule', 'Owner_Role', 'UAT_Status'],
    [GOV_CONFIG.SHEET_LOG]: ['File_Name', 'Periode', 'Processed_At'],
    [GOV_CONFIG.SHEET_MAP]: ['Entity_Type', 'Original_Key', 'Anon_ID']
  };

  Object.keys(schemas).forEach(name => {
    let sh = ss.getSheetByName(name);
    if (!sh) {
      sh = ss.insertSheet(name);
      sh.appendRow(schemas[name]);
      sh.setFrozenRows(1);
      sh.getRange(1, 1, 1, schemas[name].length).setFontWeight('bold').setBackground('#0f172a').setFontColor('#ffffff');
    }
  });

  // Isi Matriks RBAC 4 Peran & BRD Akuntansi/Pemeliharaan jika masih kosong
  const rbacSh = ss.getSheetByName(GOV_CONFIG.SHEET_RBAC);
  if (rbacSh.getLastRow() < 2) {
    appendRowsBatch_(rbacSh, [
      ['Admin Sistem & Tata Kelola', 'Full (Restricted Vault)', 'Full', 'Full', 'Full', 'MFA + Audit Log'],
      ['Analis Data Operasional', 'Masked (UNIT-XX / DRV-XX)', 'Full', 'Read/Flag', 'Read Only', 'Pseudonymized View'],
      ['Staf Pemeliharaan & Akuntansi', 'Masked (UNIT-XX)', 'KPI & Odometer', 'Read Sensor Alerts', 'Cost & Service Export', 'Least Privilege'],
      ['Manajemen Eksekutif', 'None (Aggregated)', 'Executive Summary', 'Summary Only', 'Monthly PDF/Sheets', 'Read-Only Viewer']
    ]);
  }

  const brdSh = ss.getSheetByName(GOV_CONFIG.SHEET_BRD);
  if (brdSh.getLastRow() < 2) {
    appendRowsBatch_(brdSh, [
      ['Pemeliharaan Armada (Preventive)', 'Odometer & Dwell-Time', 'Trigger servis berkala tiap 10.000 km; eskalasi jika Zero_Odometer >= 2 bulan', 'Staf Pemeliharaan', 'Passed UAT'],
      ['Akuntansi Biaya BBM & Operasional', 'Jarak Tempuh & Trip Monitoring', 'Rekonsiliasi km bulanan per koridor terhadap klaim BBM & tol', 'Staf Akuntansi', 'Passed UAT'],
      ['Kepatuhan Penugasan Pramudi', 'Posisi Aktual (Driver)', 'Wajib isi ID pramudi sebelum keberangkatan (tolak flag -----)', 'Analis Operasional', 'Passed UAT'],
      ['Kalibrasi Perangkat GPS', 'Unit latest data', 'Alert otomatis jika timestamp GPS tertinggal > 30 hari', 'Admin Sistem', 'Passed UAT']
    ]);
  }
}

function runGovernanceAudit(silent) {
  initializeGovernanceSheets();
  const ss = SpreadsheetApp.getActiveSpreadsheet();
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

  saveAnonMaps_(ss, maps);
  rebuildUnitScorecard_(ss);

  if (!silent) {
    try {
      SpreadsheetApp.getUi().alert('Audit Tata Kelola Selesai! File baru diaudit: ' + newlyAudited);
    } catch (e) {}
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
  let unitCount = 0;
  let totalScore = 0;
  let missDrv = 0;
  let zeroOdo = 0;
  let staleCnt = 0;

  posRows.forEach(r => {
    const plate = String(r[1] || '').trim();
    if (!plate) return;
    unitCount++;
    const uId = getAnonIdGov_(maps, 'UNIT', plate);
    const drv = String(r[2] || '').trim();
    const odo = Number(r[5]) || 0;
    let dq = 100;

    if (!drv || drv === '-----') {
      dq -= 35;
      missDrv++;
      anomalyRows.push([periode, uId, 'MEDIUM', 'DQ-DRV-01', 'Pramudi tidak terikat (-----)', 'Validasi shift dispatch sebelum trip']);
    }
    if (odo === 0) {
      dq -= 40;
      zeroOdo++;
      anomalyRows.push([periode, uId, 'HIGH', 'DQ-ODO-02', 'Sensor odometer terbaca 0.0 km', 'Jadwalkan inspeksi sensor CANBUS/odometer']);
    }
    if (staleUnits.has(uId)) {
      dq -= 25;
      staleCnt++;
      anomalyRows.push([periode, uId, 'HIGH', 'DQ-GPS-03', 'Timestamp GPS tertinggal tahun sebelumnya', 'Reset modul GPS & cek kartu SIM telematika']);
    }
    totalScore += Math.max(0, dq);
  });

  appendRowsBatch_(masterSs.getSheetByName(GOV_CONFIG.SHEET_ANOMALIES), anomalyRows);
  masterSs.getSheetByName(GOV_CONFIG.SHEET_TREND).appendRow([
    periode,
    unitCount,
    unitCount ? Math.round((totalScore / unitCount) * 10) / 10 : 0,
    missDrv,
    zeroOdo,
    staleCnt,
    missDrv + zeroOdo + staleCnt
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
      if (r[0] === 'UNIT') {
        unitStats[r[2]] = { miss: 0, odo: 0, stale: 0 };
      }
    });
  }

  if (anomSh.getLastRow() > 1) {
    anomSh.getRange(2, 1, anomSh.getLastRow() - 1, 6).getValues().forEach(r => {
      const uId = r[1];
      const code = r[3];
      if (!unitStats[uId]) unitStats[uId] = { miss: 0, odo: 0, stale: 0 };
      if (code === 'DQ-DRV-01') unitStats[uId].miss++;
      if (code === 'DQ-ODO-02') unitStats[uId].odo++;
      if (code === 'DQ-GPS-03') unitStats[uId].stale++;
    });
  }

  const out = Object.keys(unitStats).sort().map(uId => {
    const s = unitStats[uId];
    const penalty = (s.miss * 35 + s.odo * 40 + s.stale * 25) / totalMonths;
    const avgDq = Math.max(0, Math.round((100 - penalty) * 10) / 10);
    const readiness = s.odo > 0 || s.stale > 0 ? 'Needs Calibration' : 'Sensor Healthy';
    const tier = avgDq >= 95 ? 'Gold (>=95%)' : avgDq >= 80 ? 'Silver (80-94%)' : 'Action Required (<80%)';
    return [uId, totalMonths, avgDq, s.miss, s.odo, s.stale, readiness, tier];
  });

  if (scSh.getLastRow() > 1) {
    scSh.getRange(2, 1, scSh.getLastRow() - 1, 8).clearContent();
  }
  appendRowsBatch_(scSh, out);
}

function sendGovernanceDigestEmail() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const data = getGovernanceData();
  const email = Session.getActiveUser().getEmail();
  if (!email) throw new Error('Email pengguna aktif tidak tersedia.');

  const totalFlags = data.anomalies.length;
  const avgDq = data.scorecard.length
    ? (data.scorecard.reduce((a, b) => a + Number(b.Avg_DQ_Score_Pct || 0), 0) / data.scorecard.length).toFixed(1)
    : '0.0';

  const body = [
    'Ringkasan Tata Kelola Data Armada (Google Apps Script)',
    '====================================================',
    'Periode Diaudit : ' + data.trend.length + ' bulan',
    'Total Unit      : ' + data.scorecard.length + ' unit (teranonimisasi)',
    'Rata-rata DQ    : ' + avgDq + '%',
    'Total Temuan    : ' + totalFlags + ' anomali',
    'Link Spreadsheet: ' + ss.getUrl()
  ].join('\n');

  MailApp.sendEmail(email, '[Fleet Governance] Ringkasan Audit Kualitas Data (' + avgDq + '% DQ)', body);
  SpreadsheetApp.getUi().alert('Ringkasan audit berhasil dikirim ke ' + email);
}

function normalizePeriodeGov_(fileName) {
  const base = fileName.replace(/\.xlsx$/i, '').trim();
  const monthMap = {
    jan: '01', januari: '01', feb: '02', februari: '02', mar: '03', maret: '03',
    apr: '04', april: '04', mei: '05', may: '05', jun: '06', juni: '06',
    jul: '07', juli: '07', agu: '08', agustus: '08', aug: '08',
    sep: '09', sept: '09', september: '09', okt: '10', oktober: '10', oct: '10',
    nov: '11', november: '11', des: '12', desember: '12', dec: '12'
  };
  const m = base.match(/^(\d{4})[-_ ]([A-Za-z]+)$/);
  if (m && monthMap[m[2].toLowerCase()]) return m[1] + '-' + monthMap[m[2].toLowerCase()];
  return base;
}

function convertXlsxToSheetGov_(file) {
  const blob = file.getBlob();
  if (typeof Drive !== 'undefined' && Drive.Files && typeof Drive.Files.create === 'function') {
    return Drive.Files.create({ name: '[TEMP_GOV] ' + file.getName(), mimeType: MimeType.GOOGLE_SHEETS }, blob).id;
  }
  return Drive.Files.insert({ title: '[TEMP_GOV] ' + file.getName(), mimeType: MimeType.GOOGLE_SHEETS }, blob).id;
}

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
    const id = `${type}-${String(nextNum).padStart(2, '0')}`;
    maps[type][rawVal] = id;
    maps.newEntries.push([type, rawVal, id]);
  }
  return maps[type][rawVal];
}

function saveAnonMaps_(ss, maps) {
  if (maps.newEntries.length > 0) appendRowsBatch_(ss.getSheetByName(GOV_CONFIG.SHEET_MAP), maps.newEntries);
}

function appendRowsBatch_(sheet, rows) {
  if (!rows || rows.length === 0) return;
  sheet.getRange(sheet.getLastRow() + 1, 1, rows.length, rows[0].length).setValues(rows);
}
