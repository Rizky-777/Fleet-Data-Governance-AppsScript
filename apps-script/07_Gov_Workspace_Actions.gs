/**
 * 07_Gov_Workspace_Actions.gs
 * Aksi nyata Google Workspace: CalendarApp, DocumentApp, MailApp, ScriptApp, & UAT/Scorecard Write.
 */
function recalculateScorecardWithWeights(token, missW, odoW, staleW) {
  const { username, user } = verifyRbacSession_(token, 'ADMIN');
  const ss = SpreadsheetApp.getActiveSpreadsheet() || SpreadsheetApp.openById(GOV_CONFIG.SPREADSHEET_ID);
  const anomSh = ss.getSheetByName(GOV_CONFIG.SHEET_ANOMALIES);
  const trendSh = ss.getSheetByName(GOV_CONFIG.SHEET_TREND);
  const mapSh = ss.getSheetByName(GOV_CONFIG.SHEET_MAP);
  const scSh = ss.getSheetByName(GOV_CONFIG.SHEET_SCORECARD);

  const wM = Number(missW) || 35;
  const wO = Number(odoW) || 40;
  const wS = Number(staleW) || 25;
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
    const penalty = (s.miss * wM + s.odo * wO + s.stale * wS) / totalMonths;
    const avgDq = Math.max(0, Math.round((100 - penalty) * 10) / 10);
    const readiness = s.odo > 0 || s.stale > 0 ? 'Needs Calibration' : 'Sensor Healthy';
    const tier = avgDq >= 95 ? 'Gold (>=95%)' : avgDq >= 80 ? 'Silver (80-94%)' : 'Action Required (<80%)';
    return [uId, totalMonths, avgDq, s.miss, s.odo, s.stale, readiness, tier];
  });

  if (scSh.getLastRow() > 1) scSh.getRange(2, 1, scSh.getLastRow() - 1, 8).clearContent();
  appendRowsBatch_(scSh, out);
  logRbacActivity_(username, user.role, 'RECALC_DQ_WEIGHTS', `Weights: DRV=${wM}, ODO=${wO}, GPS=${wS}`);
  return { updatedUnits: out.length };
}

function scheduleCalibrationEvent(token, unitId, dateStr, note) {
  const { username, user } = verifyRbacSession_(token, 'MAINT');
  const start = new Date(dateStr + 'T09:00:00+07:00');
  const end = new Date(start.getTime() + 60 * 60 * 1000);
  const title = '[Kalibrasi Sensor Armada] ' + unitId;
  const desc = 'Jadwal inspeksi sensor odometer/GPS dari Fleet Data Governance Apps Script.\nCatatan: ' + (note || '-') + '\nDijadwalkan oleh: ' + user.role;
  const ev = CalendarApp.getDefaultCalendar().createEvent(title, start, end, { description: desc });
  logRbacActivity_(username, user.role, 'CREATE_CALENDAR_EVENT', title + ' @ ' + dateStr);
  return { eventId: ev.getId(), title: title, date: dateStr };
}

function generateGovernanceDocReport(token, reportTitle) {
  const { username, user } = verifyRbacSession_(token, 'EXPORT');
  const ss = SpreadsheetApp.getActiveSpreadsheet() || SpreadsheetApp.openById(GOV_CONFIG.SPREADSHEET_ID);
  const scSh = ss.getSheetByName(GOV_CONFIG.SHEET_SCORECARD);
  const trSh = ss.getSheetByName(GOV_CONFIG.SHEET_TREND);
  const scRows = scSh.getLastRow() > 1 ? scSh.getRange(2, 1, scSh.getLastRow() - 1, 8).getValues() : [];
  const months = trSh.getLastRow() > 1 ? trSh.getLastRow() - 1 : 0;
  const avgDq = scRows.length ? (scRows.reduce((a, r) => a + Number(r[2] || 0), 0) / scRows.length).toFixed(1) : '0.0';
  const priority = scRows.filter(r => String(r[6]) === 'Needs Calibration').slice(0, 15);

  const doc = DocumentApp.create(reportTitle || 'Berita Acara Evaluasi Kualitas Data Armada');
  const body = doc.getBody();
  body.appendParagraph(reportTitle || 'Berita Acara Evaluasi Kualitas Data Armada').setHeading(DocumentApp.ParagraphHeading.HEADING1);
  body.appendParagraph('Dibuat otomatis oleh Google Apps Script RBAC Portal pada ' + Utilities.formatDate(new Date(), 'Asia/Jakarta', 'yyyy-MM-dd HH:mm') + ' WIB');
  body.appendParagraph('Peran Pembuat: ' + user.role + ' (' + username + ')');
  body.appendParagraph('');
  body.appendParagraph('1. Ringkasan Eksekutif').setHeading(DocumentApp.ParagraphHeading.HEADING2);
  body.appendParagraph('• Periode Ter-audit: ' + months + ' bulan\n• Total Unit Teranonimisasi: ' + scRows.length + ' unit\n• Rata-rata Skor Kualitas Data (DQ): ' + avgDq + '%\n• Unit Membutuhkan Kalibrasi Sensor: ' + priority.length + ' unit (top 15 terlampir)');

  if (priority.length > 0) {
    body.appendParagraph('2. Daftar Prioritas Kalibrasi Sensor').setHeading(DocumentApp.ParagraphHeading.HEADING2);
    const tblData = [['Unit ID', 'Avg DQ %', 'Zero Odo', 'Stale GPS', 'Status Sensor']];
    priority.forEach(r => tblData.push([String(r[0]), String(r[2]) + '%', String(r[4]), String(r[5]), String(r[6])]));
    body.appendTable(tblData);
  }
  doc.saveAndClose();
  logRbacActivity_(username, user.role, 'GENERATE_GOOGLE_DOC', doc.getUrl());
  return { docUrl: doc.getUrl(), docTitle: doc.getName() };
}

function sendGovernanceEmailFromWeb(token, recipientEmail) {
  const { username, user } = verifyRbacSession_(token, 'EXPORT');
  const res = sendGovernanceDigestTo_(recipientEmail);
  logRbacActivity_(username, user.role, 'SEND_EMAIL_DIGEST', 'Terkirim ke ' + recipientEmail);
  return res;
}

function toggleWeeklyEmailTrigger(token, enable) {
  const { username, user } = verifyRbacSession_(token, 'ADMIN');
  ScriptApp.getProjectTriggers()
    .filter(t => t.getHandlerFunction() === 'sendGovernanceDigestEmail')
    .forEach(t => ScriptApp.deleteTrigger(t));
  if (enable) {
    ScriptApp.newTrigger('sendGovernanceDigestEmail').timeBased().onWeekDay(ScriptApp.WeekDay.FRIDAY).atHour(16).create();
  }
  const enabled = isGovWeeklyTriggerEnabled_();
  logRbacActivity_(username, user.role, 'TOGGLE_WEEKLY_EMAIL', enabled ? 'AKTIF' : 'NONAKTIF');
  return { weeklyTriggerEnabled: enabled };
}

function updateUatItemStatus(token, uatId, newStatus) {
  const { username, user } = verifyRbacSession_(token, 'EXPORT');
  const ss = SpreadsheetApp.getActiveSpreadsheet() || SpreadsheetApp.openById(GOV_CONFIG.SPREADSHEET_ID);
  const sh = ss.getSheetByName(GOV_CONFIG.SHEET_UAT);
  const vals = sh.getDataRange().getValues();
  for (let i = 1; i < vals.length; i++) {
    if (String(vals[i][0]) === String(uatId)) {
      sh.getRange(i + 1, 5).setValue(newStatus);
      logRbacActivity_(username, user.role, 'UPDATE_UAT', uatId + ' -> ' + newStatus);
      return { updated: true, uatId: uatId, status: newStatus };
    }
  }
  throw new Error('UAT ID tidak ditemukan: ' + uatId);
}
