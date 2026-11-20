const SHEET_SCHEMAS = {
  Students: ['ID', 'Name', 'Class', 'BillingType', 'HourlyRate', 'RateAmount', 'RatePer', 'Status', 'Username', 'Password'],
  Schedules: ['ScheduleID', 'StudentID', 'Day', 'Time', 'Date', 'ApprovalStatus'],
  Sessions: ['SessionID', 'StudentID', 'Date', 'Hours', 'Attendance'],
  Payments: ['PaymentID', 'StudentID', 'BillingPeriod', 'TotalHours', 'HourlyRate', 'TotalAmount', 'DatePaid', 'Status']
};

const API_KEY = 'M4THISME_SECRET_2026';

function jsonResponse(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function normalizeHeader(h) {
  return String(h || '').trim().toLowerCase().replace(/\s+/g, '');
}

function getNormalizedHeaders(sheet) {
  const lastCol = Math.max(sheet.getLastColumn(), 1);
  return sheet.getRange(1, 1, 1, lastCol).getDisplayValues()[0].map(normalizeHeader);
}

function doGet(e) {
  const key = (e && e.parameter && e.parameter.key) || '';
  if (API_KEY && key !== API_KEY) {
    return jsonResponse({ status: 'error', message: 'Unauthorized API key' });
  }

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  ensureSheets(ss);

  return jsonResponse({
    status: 'success',
    students: getSheetData(ss, 'Students'),
    schedules: getSheetData(ss, 'Schedules'),
    sessions: getSheetData(ss, 'Sessions'),
    payments: getSheetData(ss, 'Payments')
  });
}

function doPost(e) {
  try {
    const body = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    if (API_KEY && body.key !== API_KEY) {
      return jsonResponse({ status: 'error', message: 'Unauthorized API key' });
    }
    const result = handleAction(body.action, body.payload);
    return jsonResponse(result);
  } catch (err) {
    return jsonResponse({ status: 'error', message: err.message });
  }
}

function ensureSheets(ss) {
  Object.keys(SHEET_SCHEMAS).forEach(name => {
    let sheet = ss.getSheetByName(name);
    if (!sheet) sheet = ss.insertSheet(name);
    if (sheet.getLastRow() === 0) sheet.appendRow(SHEET_SCHEMAS[name]);
  });
}

function ensureAdminColumns(sheet) {
  const headers = getNormalizedHeaders(sheet);
  let userCol = headers.indexOf('username') + 1;
  let passCol = headers.indexOf('password') + 1;

  if (userCol === 0) {
    userCol = sheet.getLastColumn() + 1;
    sheet.getRange(1, userCol).setValue('Username');
  }
  if (passCol === 0) {
    passCol = sheet.getLastColumn() + 1;
    sheet.getRange(1, passCol).setValue('Password');
  }
  return { userCol, passCol };
}

function getSheetData(ss, sheetName) {
  const sheet = ss.getSheetByName(sheetName);
  if (!sheet) return [];
  const rows = sheet.getDataRange().getDisplayValues();
  if (rows.length < 2) return [];

  const canonicalMap = {
    id: 'ID', name: 'Name', class: 'Class', billingtype: 'BillingType',
    hourlyrate: 'HourlyRate', rateamount: 'RateAmount', rateper: 'RatePer',
    status: 'Status', username: 'Username', password: 'Password', email: 'Email',
    scheduleid: 'ScheduleID', studentid: 'StudentID', day: 'Day', time: 'Time',
    date: 'Date', approvalstatus: 'ApprovalStatus',
    sessionid: 'SessionID', hours: 'Hours', attendance: 'Attendance',
    paymentid: 'PaymentID', billingperiod: 'BillingPeriod', totalhours: 'TotalHours',
    totalamount: 'TotalAmount', datepaid: 'DatePaid'
  };

  const headers = rows[0].map(h => {
    const norm = normalizeHeader(h);
    return canonicalMap[norm] || String(h).trim();
  });

  return rows.slice(1).map(row => {
    const obj = {};
    headers.forEach((h, i) => {
      if (h) obj[h] = row[i] !== undefined ? String(row[i]).trim() : '';
    });
    return obj;
  });
}

function findRowById(sheet, idColIndex, targetId) {
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return -1;
  const ids = sheet.getRange(2, idColIndex, lastRow - 1, 1).getDisplayValues();
  const cleanTarget = String(targetId || '').trim().toLowerCase();
  for (let i = 0; i < ids.length; i++) {
    if (String(ids[i][0]).trim().toLowerCase() === cleanTarget) return i + 2;
  }
  return -1;
}

function handleAction(action, p) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  ensureSheets(ss);
  p = p || {};

  if (action === 'addStudent') {
    const sheet = ss.getSheetByName('Students');
    const headers = getNormalizedHeaders(sheet);
    const rowData = new Array(Math.max(headers.length, 8)).fill('');
    const fieldMap = {
      id: p.id,
      name: p.name,
      class: p.class,
      billingtype: p.billingType,
      hourlyrate: p.hourlyRate,
      rateamount: p.rateAmount,
      rateper: p.ratePer,
      status: p.status || 'Active'
    };
    Object.keys(fieldMap).forEach(k => {
      const idx = headers.indexOf(k);
      if (idx !== -1) rowData[idx] = fieldMap[k];
    });
    sheet.appendRow(rowData);

  } else if (action === 'editStudent') {
    const sheet = ss.getSheetByName('Students');
    const headers = getNormalizedHeaders(sheet);
    const idCol = headers.indexOf('id') + 1 || 1;
    const rowNum = findRowById(sheet, idCol, p.id);

    if (rowNum <= 0) {
      return { status: 'error', message: 'Student ID not found: ' + p.id };
    }

    const fieldMap = {
      name: p.name,
      class: p.class,
      billingtype: p.billingType,
      hourlyrate: p.hourlyRate,
      rateamount: p.rateAmount,
      rateper: p.ratePer,
      status: p.status || 'Active'
    };

    Object.keys(fieldMap).forEach(key => {
      const colIdx = headers.indexOf(key) + 1;
      if (colIdx > 0 && fieldMap[key] !== undefined) {
        sheet.getRange(rowNum, colIdx).setValue(fieldMap[key]);
      }
    });

  } else if (action === 'updateStudentStatus') {
    const sheet = ss.getSheetByName('Students');
    const headers = getNormalizedHeaders(sheet);
    const idCol = headers.indexOf('id') + 1 || 1;
    let statusCol = headers.indexOf('status') + 1;

    if (statusCol === 0) {
      statusCol = sheet.getLastColumn() + 1;
      sheet.getRange(1, statusCol).setValue('Status');
    }

    const rowNum = findRowById(sheet, idCol, p.id);
    if (rowNum <= 0) {
      return { status: 'error', message: 'Student ID not found: ' + p.id };
    }
    sheet.getRange(rowNum, statusCol).setValue(p.status);

  } else if (action === 'deleteStudent') {
    const stuSheet = ss.getSheetByName('Students');
    const headers = getNormalizedHeaders(stuSheet);
    const idCol = headers.indexOf('id') + 1 || 1;

    const rowNum = findRowById(stuSheet, idCol, p.id);
    if (rowNum <= 0) {
      return { status: 'error', message: 'Student ID not found: ' + p.id };
    }
    stuSheet.deleteRow(rowNum);

    if (p.deleteSchedules) {
      const schSheet = ss.getSheetByName('Schedules');
      const lastRow = schSheet.getLastRow();
      if (lastRow >= 2) {
        const schHeaders = getNormalizedHeaders(schSheet);
        const stuIdCol = schHeaders.indexOf('studentid') + 1 || 2;
        const stuIds = schSheet.getRange(2, stuIdCol, lastRow - 1, 1).getDisplayValues();
        const cleanTarget = String(p.id).trim().toLowerCase();
        for (let i = stuIds.length - 1; i >= 0; i--) {
          if (String(stuIds[i][0]).trim().toLowerCase() === cleanTarget) {
            schSheet.deleteRow(i + 2);
          }
        }
      }
    }

  } else if (action === 'updateAdminCredentials') {
    const sheet = ss.getSheetByName('Students');
    const { userCol, passCol } = ensureAdminColumns(sheet);
    const headers = getNormalizedHeaders(sheet);
    const idCol = headers.indexOf('id') + 1 || 1;
    const statusCol = headers.indexOf('status') + 1 || 8;
    const nameCol = headers.indexOf('name') + 1 || 2;
    let rowNum = findRowById(sheet, idCol, 'ADMIN');

    if (rowNum > 0) {
      sheet.getRange(rowNum, userCol).setValue(p.username);
      sheet.getRange(rowNum, passCol).setValue(p.password);
    } else {
      const newRow = sheet.getLastRow() + 1;
      sheet.getRange(newRow, idCol).setValue('ADMIN');
      sheet.getRange(newRow, nameCol).setValue('Administrator');
      sheet.getRange(newRow, statusCol).setValue('Admin');
      sheet.getRange(newRow, userCol).setValue(p.username);
      sheet.getRange(newRow, passCol).setValue(p.password);
    }

  } else if (action === 'addSchedule') {
    ss.getSheetByName('Schedules').appendRow([
      p.scheduleId, p.studentId, p.day || '', p.time, p.date || '', p.approvalStatus || 'Approved'
    ]);
  } else if (action === 'updateScheduleStatus') {
    const sheet = ss.getSheetByName('Schedules');
    const rowNum = findRowById(sheet, 1, p.id);
    if (rowNum > 0) {
      if (p.status === 'Rejected') sheet.deleteRow(rowNum);
      else sheet.getRange(rowNum, 6).setValue(p.status);
    }
  } else if (action === 'deleteSchedule') {
    const sheet = ss.getSheetByName('Schedules');
    const rowNum = findRowById(sheet, 1, p.id);
    if (rowNum > 0) sheet.deleteRow(rowNum);
  } else if (action === 'addBulkSessions') {
    const sheet = ss.getSheetByName('Sessions');
    if (Array.isArray(p) && p.length > 0) {
      const rows = p.map(item => [item.sessionId, item.studentId, item.date, item.hours, item.attendance]);
      sheet.getRange(sheet.getLastRow() + 1, 1, rows.length, 5).setValues(rows);
    }
  } else if (action === 'addPayment') {
    ss.getSheetByName('Payments').appendRow([
      p.paymentId, p.studentId, p.billingPeriod, p.totalHours, p.hourlyRate,
      p.totalAmount, p.datePaid, p.status || 'Approved'
    ]);
  } else if (action === 'updatePaymentStatus') {
    const sheet = ss.getSheetByName('Payments');
    const rowNum = findRowById(sheet, 1, p.id);
    if (rowNum > 0) {
      if (p.status === 'Rejected') sheet.deleteRow(rowNum);
      else sheet.getRange(rowNum, 8).setValue(p.status);
    }
  }

  return { status: 'success' };
}
