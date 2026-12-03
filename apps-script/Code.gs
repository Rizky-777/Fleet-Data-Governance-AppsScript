/**
 * ============================================================================
 * FLEET OPERATIONS, DWELL-TIME & TELEMATICS ETL (MULTI-MONTH)
 * Google Apps Script (V8 Runtime) - Portofolio Manajemen Data Operasional
 * Prasyarat: Aktifkan Services (+) -> Drive API di Apps Script Editor
 * ============================================================================
 */

const CONFIG = {
  RAW_FOLDER_ID: 'GANTI_DENGAN_FOLDER_ID_GOOGLE_DRIVE_ANDA',
  SHEET_KPI: 'Master_Monthly_KPI',
  SHEET_UNITS: 'Master_Units',
  SHEET_DWELL: 'Master_Dwell_Time',
  SHEET_AUDIT: 'Data_Quality_Audit_Log',
  SHEET_LOG: 'Processed_Files_Log',
  SHEET_MAP: 'Mapping_Anonim_Private'
};

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('Fleet Ops BI')
    .addItem('1. Jalankan ETL Semua File Baru', 'runMonthlyTelematicsETL')
    .addItem('2. Setup Tab & Header Awal', 'initializeMasterSheets')
    .addToUi();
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
      sh.getRange(1, 1, 1, schemas[name].length).setFontWeight('bold').setBackground('#0f172a').setFontColor('#ffffff');
    }
  });
}

function runMonthlyTelematicsETL() {
  initializeMasterSheets();
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const logSheet = ss.getSheetByName(CONFIG.SHEET_LOG);
  const processedFiles = new Set(
    logSheet.getLastRow() > 1
      ? logSheet.getRange(2, 1, logSheet.getLastRow() - 1, 1).getValues().flat()
      : []
  );

  const folder = DriveApp.getFolderById(CONFIG.RAW_FOLDER_ID);
  const files = folder.getFiles();
  const maps = loadAnonymizationMaps_(ss);

  while (files.hasNext()) {
    const file = files.next();
    const fileName = file.getName();
    if (!fileName.toLowerCase().endsWith('.xlsx') || processedFiles.has(fileName)) continue;

    const periode = fileName.replace(/\.xlsx$/i, '');
    const tempSheetId = convertXlsxToSheet_(file);

    try {
      const srcSs = SpreadsheetApp.openById(tempSheetId);
      processSingleMonthWorkbook_(ss, srcSs, periode, maps);
      logSheet.appendRow([fileName, periode, new Date()]);
    } finally {
      // Hapus file Google Sheet sementara agar Drive tetap bersih
      DriveApp.getFileById(tempSheetId).setTrashed(true);
    }
  }

  saveAnonymizationMaps_(ss, maps);
  SpreadsheetApp.getUi().alert('ETL Multi-Bulan Selesai! Semua file baru telah dibersihkan & dianonimisasi.');
}

function convertXlsxToSheet_(file) {
  const blob = file.getBlob();
  const resource = {
    title: '[TEMP_ETL] ' + file.getName(),
    mimeType: MimeType.GOOGLE_SHEETS
  };
  // Mendukung Drive API v2 (default Apps Script Advanced Service)
  const converted = Drive.Files.insert(resource, blob);
  return converted.id;
}

function processSingleMonthWorkbook_(masterSs, srcSs, periode, maps) {
  const posSh = srcSs.getSheetByName('Posisi Aktual');
  const milSh = srcSs.getSheetByName('jarak tempuh');
  const tripSh = srcSs.getSheetByName('Trip Monitoring');
  const latSh = srcSs.getSheetByName('Unit latest data');

  if (!posSh) throw new Error('Sheet "Posisi Aktual" tidak ditemukan pada ' + periode);

  // 1. Peta Mileage per Unit
  const mileageMap = {};
  let totalMileage = 0;
  if (milSh && milSh.getLastRow() > 1) {
    const milRows = milSh.getRange(2, 1, milSh.getLastRow() - 1, 5).getValues();
    milRows.forEach(r => {
      if (!r[0]) return;
      const uId = getAnonId_(maps, 'UNIT', String(r[0]).trim());
      const km = Number(r[4]) || 0;
      mileageMap[uId] = Math.round(km * 10) / 10;
      totalMileage += km;
    });
  }

  // 2. Cek Stale GPS dari Unit latest data
  const staleUnits = new Set();
  const yearPrefix = periode.slice(0, 4);
  if (latSh && latSh.getLastRow() > 1) {
    const latRows = latSh.getRange(2, 1, latSh.getLastRow() - 1, 3).getValues();
    latRows.forEach(r => {
      const plate = String(r[0] || '').trim();
      const coordTime = String(r[2] || '').trim();
      if (plate && yearPrefix && coordTime && !coordTime.startsWith(yearPrefix)) {
        staleUnits.add(getAnonId_(maps, 'UNIT', plate));
      }
    });
  }

  // 3. Proses Posisi Aktual & Audit Anomali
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

  // 4. Proses Trip Monitoring
  let subTrips = 0;
  let activeDriveHrs = 0;
  if (tripSh && tripSh.getLastRow() > 1) {
    const tripRows = tripSh.getRange(2, 1, tripSh.getLastRow() - 1, 12).getValues();
    tripRows.forEach(r => {
      const noVal = String(r[0] || '').trim();
      if (!noVal) return;
      if (noVal.includes('.')) {
        subTrips++;
      } else {
        activeDriveHrs += parseDurationHours_(r[10]);
      }
    });
  }

  // 5. Proses 5 Sheet Dwell-Time
  const dwellBuckets = [
    ['Parkir 1 Jam', '1-2 Hours'],
    ['Parkir 2 Jam', '2-3 Hours'],
    ['Parkir 3 Jam', '3-4 Hours'],
    ['Parkir 4 Jam', '4-5 Hours'],
    ['Parkir diatas 5 Jam', '>5 Hours']
  ];
  const dwellOut = [];
  let totalDwellEvents = 0;
  let totalDwellHours = 0;

  dwellBuckets.forEach(([shName, label]) => {
    const sh = srcSs.getSheetByName(shName);
    let ev = 0;
    let hrs = 0;
    if (sh && sh.getLastRow() > 1) {
      const rows = sh.getRange(2, 1, sh.getLastRow() - 1, 6).getValues();
      rows.forEach(r => {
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

  // 6. Tulis ke Master Sheets secara batch (cepat & hemat kuota)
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
  if (val instanceof Date) {
    return val.getHours() + val.getMinutes() / 60 + val.getSeconds() / 3600;
  }
  let s = String(val).trim();
  if (!s || s === '-----') return 0;
  let days = 0;
  const m = s.match(/^(\d+)\s+days?,\s*(.+)$/i);
  if (m) {
    days = Number(m[1]) || 0;
    s = m[2].trim();
  }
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
    const id = `${type}-${String(nextNum).padStart(2, '0')}`;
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

function appendRowsBatch_(sheet, rows) {
  if (!rows || rows.length === 0) return;
  sheet.getRange(sheet.getLastRow() + 1, 1, rows.length, rows[0].length).setValues(rows);
}
