const SHEET_NAME = 'Survey Records';

const HEADERS = [
  '#', 'District', 'Barangay', 'Zone', 'Latitude X', 'Latitude Y', 'Interviewee',
  'Date/Time', 'Owned by Family', 'Used by Family and Residents', 'Population',
  'Well Depth', 'Normal Level', 'Current Level', 'Recharge Needed (Tabay)',
  'Recharge Needed (Liters)', 'Other Water Source', 'Water Use', 'Volume Per Well',
  'Daily Need', 'Current Supply', 'Available Supply', 'Status', 'Affected',
  'Remarks', 'Photo File Name', 'Synced At'
];

function doGet() {
  return jsonOutput({ ok: true, message: 'Shallow Well Survey Google Sheets sync is online.' });
}

function doPost(e) {
  try {
    const payload = parsePayload(e);
    const records = Array.isArray(payload.records) ? payload.records : [];
    const syncedAt = payload.syncedAt || new Date().toISOString();

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName(SHEET_NAME) || ss.insertSheet(SHEET_NAME);

    sheet.clearContents();
    sheet.getRange(1, 1, 1, HEADERS.length).setValues([HEADERS]).setFontWeight('bold');

    if (records.length) {
      const rows = records.map(function(r, index) {
        return [
          index + 1,
          value(r.district),
          value(r.barangay),
          value(r.zone),
          value(r.latX),
          value(r.latY),
          value(r.interviewee),
          value(r.interviewDateTime),
          value(r.usedByFamily),
          value(r.usedByFamilyResidents),
          numberValue(r.population),
          numberValue(r.wellDepth),
          numberValue(r.normalLevel),
          numberValue(r.currentLevel),
          numberValue(r.wellRechargeTabay),
          numberValue(r.wellRechargeLiters),
          value(r.otherWaterSource),
          value(r.waterUse),
          numberValue(r.volumePerWell),
          numberValue(r.dailyNeed),
          numberValue(r.currentSupply),
          numberValue(r.availableSupply),
          value(r.status),
          numberValue(r.affected),
          value(r.remarks),
          value(r.photoName),
          syncedAt
        ];
      });
      sheet.getRange(2, 1, rows.length, HEADERS.length).setValues(rows);
    }

    sheet.setFrozenRows(1);
    sheet.autoResizeColumns(1, HEADERS.length);
    return jsonOutput({ ok: true, rows: records.length, syncedAt: syncedAt });
  } catch (err) {
    return jsonOutput({ ok: false, error: String(err) });
  }
}

function parsePayload(e) {
  if (e && e.postData && e.postData.contents) {
    return JSON.parse(e.postData.contents);
  }
  if (e && e.parameter && e.parameter.payload) {
    return JSON.parse(e.parameter.payload);
  }
  return {};
}

function value(v) {
  if (v === null || v === undefined) return '';
  return String(v);
}

function numberValue(v) {
  const n = Number(v);
  return isFinite(n) ? n : 0;
}

function jsonOutput(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}
