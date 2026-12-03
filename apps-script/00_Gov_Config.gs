/**
 * 00_Gov_Config.gs
 * Konfigurasi terpusat & aturan penalti Data Quality (DQ).
 */
const GOV_CONFIG = {
  SPREADSHEET_ID: '1PPD1M3r6cO4MEQyBw55_53poHHDElLY9obqZuFHnUj0',
  BI_SPREADSHEET_ID: '1P3OrSlKk2UbElShHSjkvfMV2BXpopkErQ7lKT3wemOA',
  RAW_FOLDER_ID: '1jDwAfpZ78DD1VPLp3AY2QRYFhdC2sp9O',
  SHEET_SCORECARD: 'Gov_Unit_DQ_Scorecard',
  SHEET_TREND: 'Gov_Monthly_Audit_Trend',
  SHEET_ANOMALIES: 'Gov_Anomaly_Registry',
  SHEET_RBAC: 'Gov_RBAC_Matrix',
  SHEET_BRD: 'Gov_Accounting_Maint_BRD',
  SHEET_UAT: 'Gov_UAT_Checklist',
  SHEET_ACCESS_LOG: 'Gov_Access_Log',
  SHEET_LOG: 'Gov_Processed_Log',
  SHEET_MAP: 'Gov_Mapping_Anonim_Private'
};

const DQ_PENALTIES = {
  MISSING_DRIVER: 35,
  ZERO_ODOMETER: 40,
  STALE_GPS: 25
};
