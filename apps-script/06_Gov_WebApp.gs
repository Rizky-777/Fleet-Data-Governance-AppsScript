/**
 * 06_Gov_WebApp.gs
 * Web App Controller dengan RBAC Server-Side, Audit Trail, & Integrasi Lintas-Sheet.
 */
const RBAC_USERS = {
  'admin': { passHash: 'admin123', role: 'Admin Sistem & Tata Kelola', canAudit: true, canExport: true, canMaint: true, scope: 'ALL' },
  'analis': { passHash: 'analis123', role: 'Analis Data Operasional', canAudit: false, canExport: true, canMaint: false, scope: 'ALL' },
  'maint': { passHash: 'maint123', role: 'Staf Pemeliharaan & Akuntansi', canAudit: false, canExport: true, canMaint: true, scope: 'SENSOR_ONLY' },
  'exec': { passHash: 'exec123', role: 'Manajemen Eksekutif', canAudit: false, canExport: false, canMaint: false, scope: 'SUMMARY_ONLY' }
};

function doGet() {
  return HtmlService.createTemplateFromFile('Index')
    .evaluate()
    .setTitle('Fleet Data Governance & RBAC — 7-Menu Enterprise')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}

function sanitizeGovCell_(val, header) {
  if (val instanceof Date) {
    if (String(header).toLowerCase() === 'periode') {
      return Utilities.formatDate(val, 'Asia/Jakarta', 'yyyy-MM');
    }
    return Utilities.formatDate(val, 'Asia/Jakarta', 'yyyy-MM-dd HH:mm:ss');
  }
  return val;
}

function logRbacActivity_(username, role, action, detail) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet() || SpreadsheetApp.openById(GOV_CONFIG.SPREADSHEET_ID);
    const sh = ss.getSheetByName(GOV_CONFIG.SHEET_ACCESS_LOG);
    if (sh) {
      sh.appendRow([Utilities.formatDate(new Date(), 'Asia/Jakarta', 'yyyy-MM-dd HH:mm:ss'), username, role, action, detail]);
    }
  } catch (e) {}
}

function loginRbac(username, password) {
  initializeGovernanceSheets();
  const uKey = String(username || '').trim().toLowerCase();
  const user = RBAC_USERS[uKey];
  if (!user || user.passHash !== String(password || '')) {
    logRbacActivity_(uKey || 'unknown', 'NONE', 'LOGIN_FAILED', 'Kredensial tidak valid');
    throw new Error('401 Unauthorized: Username atau password salah.');
  }
  const token = Utilities.base64EncodeWebSafe(uKey + ':' + Date.now());
  CacheService.getScriptCache().put('rbac_' + token, uKey, 3600);
  logRbacActivity_(uKey, user.role, 'LOGIN_SUCCESS', 'Sesi RBAC dibuat (TTL 1 jam)');
  return {
    token: token,
    username: uKey,
    role: user.role,
    canAudit: user.canAudit,
    canExport: user.canExport,
    canMaint: user.canMaint,
    scope: user.scope
  };
}

function verifyRbacSession_(token, permission) {
  const uKey = CacheService.getScriptCache().get('rbac_' + String(token || ''));
  if (!uKey || !RBAC_USERS[uKey]) {
    throw new Error('401 Unauthorized: Sesi login tidak valid atau kedaluwarsa. Silakan login ulang.');
  }
  const user = RBAC_USERS[uKey];
  if (permission === 'ADMIN' && !user.canAudit) {
    logRbacActivity_(uKey, user.role, '403_FORBIDDEN', 'Ditolak mengakses aksi ADMIN');
    throw new Error('403 Forbidden: Peran "' + user.role + '" tidak memiliki izin ADMIN.');
  }
  if (permission === 'EXPORT' && !user.canExport) {
    logRbacActivity_(uKey, user.role, '403_FORBIDDEN', 'Ditolak mengakses aksi EXPORT/WRITE');
    throw new Error('403 Forbidden: Peran "' + user.role + '" hanya bersifat Read-Only.');
  }
  if (permission === 'MAINT' && !user.canMaint) {
    logRbacActivity_(uKey, user.role, '403_FORBIDDEN', 'Ditolak mengakses aksi MAINT');
    throw new Error('403 Forbidden: Peran "' + user.role + '" tidak memiliki izin Pemeliharaan.');
  }
  return { username: uKey, user: user };
}

function runGovernanceAuditWithRbac(token) {
  const { username, user } = verifyRbacSession_(token, 'ADMIN');
  const res = runGovernanceAudit(true);
  logRbacActivity_(username, user.role, 'RUN_DRIVE_AUDIT', 'File baru diaudit: ' + res.newlyAudited);
  return res;
}

function getCorridorMileageSummary_() {
  try {
    const biSs = SpreadsheetApp.openById(GOV_CONFIG.BI_SPREADSHEET_ID);
    const uSh = biSs.getSheetByName('Master_Units');
    if (!uSh || uSh.getLastRow() < 2) return [];
    const vals = uSh.getRange(2, 1, uSh.getLastRow() - 1, 7).getValues();
    const map = {};
    vals.forEach(r => {
      const reg = String(r[3] || 'Other');
      const km = Number(r[6]) || 0;
      if (!map[reg]) map[reg] = { region: reg, obs: 0, totalKm: 0 };
      map[reg].obs++;
      map[reg].totalKm += km;
    });
    return Object.values(map).map(x => ({
      region: x.region,
      obs: x.obs,
      totalKm: Math.round(x.totalKm * 10) / 10
    }));
  } catch (e) {
    return [];
  }
}

function getGovernanceData(token) {
  const { user } = verifyRbacSession_(token, 'READ');
  const ss = SpreadsheetApp.getActiveSpreadsheet() || SpreadsheetApp.openById(GOV_CONFIG.SPREADSHEET_ID);
  const readRows = (name) => {
    const sh = ss.getSheetByName(name);
    if (!sh || sh.getLastRow() < 2) return [];
    const vals = sh.getDataRange().getValues();
    const headers = vals[0];
    return vals.slice(1).map(r => {
      const o = {};
      headers.forEach((h, i) => { o[h] = sanitizeGovCell_(r[i], h); });
      return o;
    });
  };

  let scorecard = readRows(GOV_CONFIG.SHEET_SCORECARD);
  if (user.scope === 'SENSOR_ONLY') {
    scorecard = scorecard.filter(u => String(u.Sensor_Readiness) !== 'Sensor Healthy');
  } else if (user.scope === 'SUMMARY_ONLY') {
    scorecard = [];
  }

  return {
    role: user.role,
    canAudit: user.canAudit,
    canExport: user.canExport,
    canMaint: user.canMaint,
    scope: user.scope,
    spreadsheetUrl: ss.getUrl(),
    folderId: GOV_CONFIG.RAW_FOLDER_ID,
    defaultEmail: Session.getActiveUser().getEmail() || '',
    scorecard: scorecard,
    trend: readRows(GOV_CONFIG.SHEET_TREND).sort((a, b) => String(a.Periode).localeCompare(String(b.Periode))),
    anomaliesCount: readRows(GOV_CONFIG.SHEET_ANOMALIES).length,
    rbac: readRows(GOV_CONFIG.SHEET_RBAC),
    brd: readRows(GOV_CONFIG.SHEET_BRD),
    uat: readRows(GOV_CONFIG.SHEET_UAT),
    accessLog: readRows(GOV_CONFIG.SHEET_ACCESS_LOG).slice(-50).reverse(),
    processedLog: readRows(GOV_CONFIG.SHEET_LOG),
    corridorMileage: getCorridorMileageSummary_(),
    weeklyTriggerEnabled: isGovWeeklyTriggerEnabled_(),
    generatedAt: new Date().toISOString()
  };
}
