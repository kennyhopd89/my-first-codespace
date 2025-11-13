const CASES_SHEET_NAME = 'Cases';
const LOGS_SHEET_NAME = 'Logs';
const ALLOWED_DOMAIN = 'example.com'; // Update with your Google Workspace domain

function doGet(e) {
  ensureSheets();
  const user = Session.getActiveUser().getEmail();
  if (!user) {
    return HtmlService.createHtmlOutput('<h3>Access denied. Please make sure you are logged into your Google account.</h3>');
  }
  if (ALLOWED_DOMAIN && user.split('@')[1] !== ALLOWED_DOMAIN) {
    return HtmlService.createHtmlOutput('<h3>Access restricted to authorized domain users.</h3>');
  }

  const page = (e && e.parameter && e.parameter.page) ? e.parameter.page : 'input';
  const validPages = {
    'input': 'Index',
    'dashboard': 'Dashboard',
    'caseDetail': 'CaseDetail'
  };

  const templateName = validPages[page] || 'Index';
  const template = HtmlService.createTemplateFromFile(templateName);
  template.userEmail = user;
  template.query = e && e.parameter ? e.parameter : {};

  return template.evaluate()
    .setTitle('Social Monitoring')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function doPost(e) {
  ensureSheets();
  const user = Session.getActiveUser().getEmail();
  if (!user) {
    return ContentService.createTextOutput(JSON.stringify({ success: false, error: 'Unauthorized' }))
      .setMimeType(ContentService.MimeType.JSON);
  }
  if (ALLOWED_DOMAIN && user.split('@')[1] !== ALLOWED_DOMAIN) {
    return ContentService.createTextOutput(JSON.stringify({ success: false, error: 'Forbidden' }))
      .setMimeType(ContentService.MimeType.JSON);
  }

  let payload;
  try {
    payload = JSON.parse(e.postData.contents);
  } catch (error) {
    return ContentService.createTextOutput(JSON.stringify({ success: false, error: 'Invalid JSON payload' }))
      .setMimeType(ContentService.MimeType.JSON);
  }

  const action = payload.action;
  let result;

  try {
    switch (action) {
      case 'addCase':
        result = addCase(payload.data);
        break;
      case 'getCases':
        result = getCases();
        break;
      case 'getCaseById':
        result = getCaseById(payload.data.id);
        break;
      case 'updateCase':
        result = updateCase(payload.data);
        break;
      default:
        result = { success: false, error: 'Unknown action' };
    }
  } catch (error) {
    result = { success: false, error: error.message };
  }

  return ContentService.createTextOutput(JSON.stringify(result))
    .setMimeType(ContentService.MimeType.JSON);
}

function ensureSheets() {
  const ss = SpreadsheetApp.getActive();
  let casesSheet = ss.getSheetByName(CASES_SHEET_NAME);
  if (!casesSheet) {
    casesSheet = ss.insertSheet(CASES_SHEET_NAME);
    casesSheet.appendRow(['ID', 'Link', 'Source', 'Severity', 'Category', 'Reporter', 'Assignee', 'Status', 'Note', 'CreatedAt', 'UpdatedAt']);
  }

  let logsSheet = ss.getSheetByName(LOGS_SHEET_NAME);
  if (!logsSheet) {
    logsSheet = ss.insertSheet(LOGS_SHEET_NAME);
    logsSheet.appendRow(['LogID', 'CaseID', 'Action', 'User', 'Time']);
  }
}

function addCase(data) {
  ensureSheets();
  const ss = SpreadsheetApp.getActive();
  const sheet = ss.getSheetByName(CASES_SHEET_NAME);
  const id = generateId('CASE');
  const now = new Date();

  const row = [
    id,
    data.link || '',
    data.source || '',
    data.severity || 'Low',
    data.category || '',
    data.reporter || '',
    data.assignee || '',
    data.status || 'Open',
    data.note || '',
    now,
    now
  ];

  sheet.appendRow(row);
  writeLog(id, 'Created case');

  return {
    success: true,
    id: id
  };
}

function getCases() {
  ensureSheets();
  const ss = SpreadsheetApp.getActive();
  const sheet = ss.getSheetByName(CASES_SHEET_NAME);
  const data = sheet.getDataRange().getValues();
  if (data.length <= 1) {
    return [];
  }

  const headers = data.shift();
  const cases = data.map(function (row) {
    const parsed = parseSheetRow(headers, row);
    return {
      id: parsed.ID,
      link: parsed.Link,
      source: parsed.Source,
      severity: parsed.Severity,
      category: parsed.Category,
      reporter: parsed.Reporter,
      assignee: parsed.Assignee,
      status: parsed.Status,
      note: parsed.Note,
      createdAt: parsed.CreatedAt,
      updatedAt: parsed.UpdatedAt,
      createdAtRaw: parsed.CreatedAtRaw,
      updatedAtRaw: parsed.UpdatedAtRaw
    };
  });

  cases.sort(function (a, b) {
    const dateA = a.createdAtRaw instanceof Date ? a.createdAtRaw : new Date(a.createdAtRaw || 0);
    const dateB = b.createdAtRaw instanceof Date ? b.createdAtRaw : new Date(b.createdAtRaw || 0);
    return dateB - dateA;
  });

  return cases;
}

function getCaseById(id) {
  if (!id) {
    throw new Error('Case ID is required');
  }
  ensureSheets();
  const ss = SpreadsheetApp.getActive();
  const sheet = ss.getSheetByName(CASES_SHEET_NAME);
  const data = sheet.getDataRange().getValues();
  if (data.length <= 1) {
    throw new Error('Case not found');
  }

  const headers = data.shift();
  for (var i = 0; i < data.length; i++) {
    const row = data[i];
    if (row[0] === id) {
      const parsed = parseSheetRow(headers, row);
      return {
        id: parsed.ID,
        link: parsed.Link,
        source: parsed.Source,
        severity: parsed.Severity,
        category: parsed.Category,
        reporter: parsed.Reporter,
        assignee: parsed.Assignee,
        status: parsed.Status,
        note: parsed.Note,
        createdAt: parsed.CreatedAt,
        updatedAt: parsed.UpdatedAt,
        createdAtRaw: parsed.CreatedAtRaw,
        updatedAtRaw: parsed.UpdatedAtRaw
      };
    }
  }

  throw new Error('Case not found');
}

function updateCase(data) {
  if (!data || !data.id) {
    throw new Error('Case ID is required');
  }

  ensureSheets();
  const ss = SpreadsheetApp.getActive();
  const sheet = ss.getSheetByName(CASES_SHEET_NAME);
  const lastRow = sheet.getLastRow();

  if (lastRow < 2) {
    throw new Error('Case not found');
  }

  const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
  const values = sheet.getRange(2, 1, lastRow - 1, sheet.getLastColumn()).getValues();

  for (var i = 0; i < values.length; i++) {
    const row = values[i];
    if (row[0] === data.id) {
      const rowIndex = i + 2;
      const currentValues = sheet.getRange(rowIndex, 1, 1, sheet.getLastColumn()).getValues()[0];
      const updates = {
        severity: data.severity !== undefined ? data.severity : currentValues[3],
        category: data.category !== undefined ? data.category : currentValues[4],
        assignee: data.assignee !== undefined ? data.assignee : currentValues[6],
        status: data.status !== undefined ? data.status : currentValues[7],
        note: data.note !== undefined ? data.note : currentValues[8]
      };

      sheet.getRange(rowIndex, 4).setValue(updates.severity);
      sheet.getRange(rowIndex, 5).setValue(updates.category);
      sheet.getRange(rowIndex, 7).setValue(updates.assignee);
      sheet.getRange(rowIndex, 8).setValue(updates.status);
      sheet.getRange(rowIndex, 9).setValue(updates.note);
      const now = new Date();
      sheet.getRange(rowIndex, 11).setValue(now);

      const changes = [];
      if (currentValues[3] !== updates.severity) {
        changes.push('Severity: ' + currentValues[3] + ' → ' + updates.severity);
      }
      if (currentValues[4] !== updates.category) {
        changes.push('Category: ' + currentValues[4] + ' → ' + updates.category);
      }
      if (currentValues[6] !== updates.assignee) {
        changes.push('Assignee: ' + (currentValues[6] || 'Unassigned') + ' → ' + (updates.assignee || 'Unassigned'));
      }
      if (currentValues[7] !== updates.status) {
        changes.push('Status: ' + currentValues[7] + ' → ' + updates.status);
      }
      if (currentValues[8] !== updates.note) {
        changes.push('Note updated');
      }

      const action = changes.length ? 'Updated case: ' + changes.join('; ') : 'Updated case without changes';
      writeLog(data.id, action);

      const parsed = parseSheetRow(headers, sheet.getRange(rowIndex, 1, 1, sheet.getLastColumn()).getValues()[0]);
      return {
        success: true,
        case: {
          id: parsed.ID,
          link: parsed.Link,
          source: parsed.Source,
          severity: parsed.Severity,
          category: parsed.Category,
          reporter: parsed.Reporter,
          assignee: parsed.Assignee,
          status: parsed.Status,
          note: parsed.Note,
          createdAt: parsed.CreatedAt,
          updatedAt: parsed.UpdatedAt,
          createdAtRaw: parsed.CreatedAtRaw,
          updatedAtRaw: parsed.UpdatedAtRaw
        }
      };
    }
  }

  throw new Error('Case not found');
}

function writeLog(caseId, action) {
  ensureSheets();
  const ss = SpreadsheetApp.getActive();
  const sheet = ss.getSheetByName(LOGS_SHEET_NAME);
  const logId = generateId('LOG');
  const user = Session.getActiveUser().getEmail() || 'Unknown';
  const now = new Date();
  sheet.appendRow([logId, caseId, action, user, now]);
}

function generateId(prefix) {
  const now = new Date();
  const pad = function (n) { return n < 10 ? '0' + n : n; };
  const datePart = now.getFullYear().toString() + pad(now.getMonth() + 1) + pad(now.getDate()) + pad(now.getHours()) + pad(now.getMinutes()) + pad(now.getSeconds());
  const randomPart = Math.floor(Math.random() * 1000).toString().padStart(3, '0');
  return prefix + '-' + datePart + '-' + randomPart;
}

function formatDateTime(date) {
  if (!date) {
    return '';
  }
  if (!(date instanceof Date)) {
    date = new Date(date);
  }
  return Utilities.formatDate(date, 'Asia/Ho_Chi_Minh', 'yyyy-MM-dd HH:mm:ss');
}

function parseSheetRow(headers, row) {
  const obj = {};
  headers.forEach(function (header, index) {
    const value = row[index];
    if (header === 'CreatedAt' || header === 'UpdatedAt' || header === 'Time') {
      if (value instanceof Date) {
        obj[header] = formatDateTime(value);
        obj[header + 'Raw'] = value;
      } else {
        obj[header] = value;
        obj[header + 'Raw'] = value ? new Date(value) : null;
      }
    } else {
      obj[header] = value;
    }
  });
  return obj;
}

function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}
