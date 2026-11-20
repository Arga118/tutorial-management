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
  const lastCol = Math.max(sheet.getLastColumn(), 1);
  const headers = sheet.getRange(1, 1, 1, lastCol).getValues()[0].map(h => String(h).trim().toLowerCase());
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
    const clean = String(h).trim();
    return canonicalMap[clean.toLowerCase()] || clean;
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
  const cleanTarget = String(targetId).trim().toLowerCase();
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
    ss.getSheetByName('Students').appendRow([
      p.id, p.name, p.class, p.billingType, p.hourlyRate, p.rateAmount, p.ratePer,
      p.status || 'Active'
    ]);
  } else if (action === 'editStudent') {
    const sheet = ss.getSheetByName('Students');
    const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getDisplayValues()[0]
      .map(h => String(h).trim().toLowerCase());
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
    const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getDisplayValues()[0]
      .map(h => String(h).trim().toLowerCase());
    const idCol = headers.indexOf('id') + 1 || 1;
    const statusCol = headers.indexOf('status') + 1 || 8;
    const rowNum = findRowById(sheet, idCol, p.id);

    if (rowNum <= 0) {
      return { status: 'error', message: 'Student ID not found: ' + p.id };
    }
    sheet.getRange(rowNum, statusCol).setValue(p.status);
    
    if (p.deleteSchedules) {
      const schSheet = ss.getSheetByName('Schedules');
      const lastRow = schSheet.getLastRow();
      if (lastRow >= 2) {
        const schHeaders = schSheet.getRange(1, 1, 1, schSheet.getLastColumn()).getDisplayValues()[0];
        const stuIdCol = schHeaders.findIndex(h => String(h).trim().toLowerCase() === 'studentid') + 1 || 2;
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
    let rowNum = findRowById(sheet, 1, 'ADMIN');

    if (rowNum > 0) {
      sheet.getRange(rowNum, userCol).setValue(p.username);
      sheet.getRange(rowNum, passCol).setValue(p.password);
    } else {
      const newRow = sheet.getLastRow() + 1;
      sheet.getRange(newRow, 1).setValue('ADMIN');
      sheet.getRange(newRow, 2).setValue('Administrator');
      sheet.getRange(newRow, 8).setValue('Admin');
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
