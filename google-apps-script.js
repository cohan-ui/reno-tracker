// Paste this into Extensions > Apps Script in your Google Sheet
// Then: Deploy > New Deployment > Web App
//   Execute as: Me
//   Who has access: Anyone
// Copy the Web App URL and paste it into index.html as SCRIPT_URL

function doGet() {
  try {
    return respond(getData());
  } catch(e) {
    return respond({ error: e.toString() });
  }
}

function doPost(e) {
  try {
    const payload = JSON.parse(e.parameter.data || '{}');
    const ss = SpreadsheetApp.getActiveSpreadsheet();

    setSetting(ss, 'originalBudget', payload.originalBudget ?? 200000);
    saveSheet(ss, 'Expenses',
      ['id','date','cat','desc','supplier','payment','est','act','notes'],
      payload.expenses || []);
    saveSheet(ss, 'Funds',
      ['id','date','source','amount','notes'],
      payload.funds || []);

    return respond({ status: 'ok' });
  } catch(e) {
    return respond({ error: e.toString() });
  }
}

// ── Helpers ──────────────────────────────────────────────────────────────────

function getData() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  return {
    originalBudget: getSetting(ss, 'originalBudget', 200000),
    expenses: readSheet(ss, 'Expenses'),
    funds: readSheet(ss, 'Funds')
  };
}

function respond(data) {
  return ContentService
    .createTextOutput(JSON.stringify(data))
    .setMimeType(ContentService.MimeType.JSON);
}

function getSetting(ss, key, defaultVal) {
  const sheet = getSheet(ss, 'Settings');
  const vals = sheet.getDataRange().getValues();
  for (const row of vals) {
    if (String(row[0]) === key) return row[1] !== '' ? row[1] : defaultVal;
  }
  return defaultVal;
}

function setSetting(ss, key, value) {
  const sheet = getSheet(ss, 'Settings');
  const vals = sheet.getDataRange().getValues();
  for (let i = 0; i < vals.length; i++) {
    if (String(vals[i][0]) === key) {
      sheet.getRange(i + 1, 2).setValue(value);
      return;
    }
  }
  sheet.appendRow([key, value]);
}

function readSheet(ss, name) {
  const sheet = ss.getSheetByName(name);
  if (!sheet) return [];
  const vals = sheet.getDataRange().getValues();
  if (vals.length <= 1) return [];
  const headers = vals[0];
  return vals.slice(1)
    .filter(r => r[0] !== '')
    .map(row => {
      const obj = {};
      headers.forEach((h, i) => { obj[h] = row[i] === '' ? null : row[i]; });
      return obj;
    });
}

function saveSheet(ss, name, headers, rows) {
  const sheet = getSheet(ss, name);
  sheet.clearContents();
  sheet.appendRow(headers);
  rows.forEach(row => {
    sheet.appendRow(headers.map(h => (row[h] != null ? row[h] : '')));
  });
}

function getSheet(ss, name) {
  return ss.getSheetByName(name) || ss.insertSheet(name);
}
