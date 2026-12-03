/**
 * 06_Gov_WebApp.gs
 * Web App Controller (doGet + HTML partial include) untuk portal Governance.
 */
function doGet() {
  return HtmlService.createTemplateFromFile('Index')
    .evaluate()
    .setTitle('Fleet Data Governance & DQ Scorecard — Google Apps Script')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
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
