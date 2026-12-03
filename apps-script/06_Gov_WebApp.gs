/**
 * 06_Gov_WebApp.gs
 * Web App Controller dengan RBAC Server-Side (verifikasi kredensial & izin per peran).
 */
const RBAC_USERS = {
  'admin': { passHash: 'admin123', role: 'Admin Sistem & Tata Kelola', canAudit: true, canExport: true, scope: 'ALL' },
  'analis': { passHash: 'analis123', role: 'Analis Data Operasional', canAudit: false, canExport: true, scope: 'ALL' },
  'maint': { passHash: 'maint123', role: 'Staf Pemeliharaan & Akuntansi', canAudit: false, canExport: true, scope: 'SENSOR_ONLY' },
  'exec': { passHash: 'exec123', role: 'Manajemen Eksekutif', canAudit: false, canExport: false, scope: 'SUMMARY_ONLY' }
};

function doGet() {
  return HtmlService.createTemplateFromFile('Index')
    .evaluate()
    .setTitle('Fleet Data Governance & DQ Scorecard — RBAC Portal')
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

function loginRbac(username, password) {
  const uKey = String(username || '').trim().toLowerCase();
  const user = RBAC_USERS[uKey];
  if (!user || user.passHash !== String(password || '')) {
    throw new Error('401 Unauthorized: Username atau password salah.');
  }
  const token = Utilities.base64EncodeWebSafe(uKey + ':' + Date.now());
  CacheService.getScriptCache().put('rbac_' + token, uKey, 3600);
  return {
    token: token,
    username: uKey,
    role: user.role,
    canAudit: user.canAudit,
    canExport: user.canExport,
    scope: user.scope
  };
}

function verifyRbacSession_(token, requireAudit) {
  const uKey = CacheService.getScriptCache().get('rbac_' + String(token || ''));
  if (!uKey || !RBAC_USERS[uKey]) {
    throw new Error('401 Unauthorized: Sesi login tidak valid atau kedaluwarsa. Silakan login ulang.');
  }
  const user = RBAC_USERS[uKey];
  if (requireAudit && !user.canAudit) {
    throw new Error('403 Forbidden: Peran "' + user.role + '" tidak memiliki hak akses DQ_Audit_Write.');
  }
  return { username: uKey, user: user };
}

function runGovernanceAuditWithRbac(token) {
  verifyRbacSession_(token, true);
  return runGovernanceAudit(true);
}

function getGovernanceData(token) {
  const { user } = verifyRbacSession_(token, false);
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
    scorecard = []; // Eksekutif hanya melihat ringkasan KPI & grafik, bukan detail unit
  }

  return {
    role: user.role,
    canAudit: user.canAudit,
    canExport: user.canExport,
    scope: user.scope,
    spreadsheetUrl: ss.getUrl(),
    folderId: GOV_CONFIG.RAW_FOLDER_ID,
    scorecard: scorecard,
    trend: readRows(GOV_CONFIG.SHEET_TREND).sort((a, b) => String(a.Periode).localeCompare(String(b.Periode))),
    anomaliesCount: readRows(GOV_CONFIG.SHEET_ANOMALIES).length,
    rbac: readRows(GOV_CONFIG.SHEET_RBAC),
    brd: readRows(GOV_CONFIG.SHEET_BRD),
    generatedAt: new Date().toISOString()
  };
}
