/**
 * 01_Gov_Setup_RBAC.gs
 * Menu Google Sheets, setup 7 tab tata kelola, matriks RBAC 4 peran, dan BRD.
 */
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('Fleet Governance')
    .addItem('1. Setup Tab Tata Kelola & RBAC', 'initializeGovernanceSheets')
    .addItem('2. Jalankan Audit Kualitas Data (Drive)', 'runGovernanceAudit')
    .addItem('3. Kirim Ringkasan Audit ke Email Saya', 'sendGovernanceDigestEmail')
    .toUi();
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
