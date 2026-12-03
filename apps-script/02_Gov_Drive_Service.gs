/**
 * 02_Gov_Drive_Service.gs
 * Konversi .xlsx dari Drive, normalisasi periode, dan batch writer.
 */
function convertXlsxToSheetGov_(file) {
  const blob = file.getBlob();
  if (typeof Drive !== 'undefined' && Drive.Files && typeof Drive.Files.create === 'function') {
    return Drive.Files.create({ name: '[TEMP_GOV] ' + file.getName(), mimeType: MimeType.GOOGLE_SHEETS }, blob).id;
  }
  return Drive.Files.insert({ title: '[TEMP_GOV] ' + file.getName(), mimeType: MimeType.GOOGLE_SHEETS }, blob).id;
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

function appendRowsBatch_(sheet, rows) {
  if (!rows || rows.length === 0) return;
  sheet.getRange(sheet.getLastRow() + 1, 1, rows.length, rows[0].length).setValues(rows);
}
