/**
 * 05_Email_Reporting.gs
 * Pelaporan berkala otomatis via email untuk manajemen & tim operasional.
 */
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
