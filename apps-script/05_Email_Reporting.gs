/**
 * 05_Email_Reporting.gs
 * Pelaporan berkala otomatis via MailApp & Trigger Mingguan ScriptApp.
 */
function sendGovernanceDigestEmail() {
  const email = Session.getActiveUser().getEmail();
  if (!email) throw new Error('Email pengguna aktif tidak tersedia.');
  return sendGovernanceDigestTo_(email);
}

function sendGovernanceDigestTo_(recipientEmail) {
  const ss = SpreadsheetApp.getActiveSpreadsheet() || SpreadsheetApp.openById(GOV_CONFIG.SPREADSHEET_ID);
  const scSh = ss.getSheetByName(GOV_CONFIG.SHEET_SCORECARD);
  const trSh = ss.getSheetByName(GOV_CONFIG.SHEET_TREND);
  const anSh = ss.getSheetByName(GOV_CONFIG.SHEET_ANOMALIES);

  const unitsCount = scSh && scSh.getLastRow() > 1 ? scSh.getLastRow() - 1 : 0;
  const monthsCount = trSh && trSh.getLastRow() > 1 ? trSh.getLastRow() - 1 : 0;
  const anomCount = anSh && anSh.getLastRow() > 1 ? anSh.getLastRow() - 1 : 0;

  let avgDq = '0.0';
  if (unitsCount > 0) {
    const scores = scSh.getRange(2, 3, unitsCount, 1).getValues().flat().map(Number);
    avgDq = (scores.reduce((a, b) => a + b, 0) / scores.length).toFixed(1);
  }

  const htmlBody = `
    <div style="font-family:Arial,sans-serif;max-width:600px;padding:20px;background:#0f172a;color:#e2e8f0;border-radius:12px;">
      <h2 style="color:#34d399;margin-top:0;">Fleet Data Governance — Audit Digest</h2>
      <p>Ringkasan otomatis kualitas data operasional armada (Google Apps Script):</p>
      <table style="width:100%;border-collapse:collapse;margin:12px 0;">
        <tr><td style="padding:6px 0;color:#94a3b8;">Periode Ter-audit</td><td><strong>${monthsCount} bulan</strong></td></tr>
        <tr><td style="padding:6px 0;color:#94a3b8;">Total Unit (Anonim)</td><td><strong>${unitsCount} unit</strong></td></tr>
        <tr><td style="padding:6px 0;color:#94a3b8;">Rata-rata Skor DQ</td><td><strong style="color:#34d399;">${avgDq}%</strong></td></tr>
        <tr><td style="padding:6px 0;color:#94a3b8;">Total Temuan Anomali</td><td><strong style="color:#fb7185;">${anomCount} flags</strong></td></tr>
      </table>
      <p><a href="${ss.getUrl()}" style="color:#38bdf8;">Buka Google Sheets Tata Kelola</a></p>
    </div>
  `;

  MailApp.sendEmail({
    to: recipientEmail,
    subject: '[Fleet Governance] Audit Kualitas Data Armada (' + avgDq + '% DQ)',
    htmlBody: htmlBody
  });
  return { sentTo: recipientEmail, avgDq: avgDq, sentAt: new Date().toISOString() };
}

function isGovWeeklyTriggerEnabled_() {
  try {
    return PropertiesService.getScriptProperties().getProperty('GOV_WEEKLY_TRIGGER') === 'true';
  } catch (e) {
    return false;
  }
}
