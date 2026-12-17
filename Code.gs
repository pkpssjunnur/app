const SECRETARY_ID = 'pkpss_junnur';
const SECRETARY_PASSWORD = 'pkpss@2026';

// Staff login accounts (Admin + Secretary + Clerks)
const STAFF_ACCOUNTS = [
  { loginId: 'pkpss_junnur', password: 'pkpss@2026', name: 'PKPSS Admin', role: 'Admin' },
  { loginId: 'navita_b', password: 'navita@2026', name: 'Navita Baragi', role: 'Secretary' },
  { loginId: 'hanamanth_k', password: 'hanamant@2026', name: 'Hanamanth Karennavar', role: 'Clerk' },
  { loginId: 'santosh_p', password: 'santosh@2026', name: 'Santosh Pujar', role: 'Clerk' }
];

const MEMBERS_SPREADSHEET_ID = '1oMk4F3ESik5fIEjOKbYGOQk52B9OGD4XRQqUFyuxQI8';
const MANAGEMENT_SPREADSHEET_ID = '1F5Mzlu3ZRtiQMsB7qhk92Ab_azffEYPiIx9f0L5pZEw';
const MEMBERS_SHEET_NAME = 'Members';
const MANAGEMENT_SHEET_NAME = 'Management';
const STAFF_SHEET_NAME = 'Staff';
const SESSION_LOGS_SHEET_NAME = 'SessionLogs';
const BACKUP_FOLDER_ID = '1imVc9feTrgK90JHV1K2VVhbNdQ1Y8ZE7';
const LOGGING_FOLDER_ID = '1zv26AMwgfLpkbvBxYya3CiFv7JDLePZC';
const LOG_FILE_NAME = 'PKPSS_Junnur_Activity_Log.txt';

const MEMBER_HEADERS = [
  'Customer Type', 'Share Number', 'Member Name', 'Father / Spouse Name',
  'Village', 'DCC Old Account', 'DCC New Account', 'Renewal Date',
  'Mobile No.', 'Age', 'Gender', 'Marital Status', 'Caste Category',
  'Aadhaar Card No.', 'PAN Card No.'
];

const CREDENTIALS_FILE_NAME = 'PKPSS_Junnur_Staff_Credentials.json';

function loadStaffAccountsFromDrive() {
  const defaultAccounts = [
    { loginId: 'pkpss_junnur', password: 'pkpss@2026', name: 'PKPSS Admin', role: 'Admin' },
    { loginId: 'navita_b', password: 'navita@2026', name: 'Navita Baragi', role: 'Secretary' },
    { loginId: 'hanamanth_k', password: 'hanamant@2026', name: 'Hanamanth Karennavar', role: 'Clerk' },
    { loginId: 'santosh_p', password: 'santosh@2026', name: 'Santosh Pujar', role: 'Clerk' }
  ];
  try {
    const folder = DriveApp.getFolderById(LOGGING_FOLDER_ID);
    const files = folder.getFilesByName(CREDENTIALS_FILE_NAME);
    if (files.hasNext()) {
      const file = files.next();
      const parsed = JSON.parse(file.getBlob().getDataAsString() || '[]');
      if (Array.isArray(parsed) && parsed.length > 0) return parsed;
    } else {
      folder.createFile(CREDENTIALS_FILE_NAME, JSON.stringify(defaultAccounts, null, 2), MimeType.PLAIN_TEXT);
      return defaultAccounts;
    }
  } catch (e) {
    // Fallback only if Drive is temporarily unavailable
  }
  return defaultAccounts;
}

function saveStaffAccountsToDrive(accounts) {
  const folder = DriveApp.getFolderById(LOGGING_FOLDER_ID);
  const files = folder.getFilesByName(CREDENTIALS_FILE_NAME);
  const jsonText = JSON.stringify(accounts, null, 2);
  if (files.hasNext()) {
    files.next().setContent(jsonText);
  } else {
    folder.createFile(CREDENTIALS_FILE_NAME, jsonText, MimeType.PLAIN_TEXT);
  }
}

function verifyStaffCredentials(loginId, password) {
  const idClean = String(loginId || '').trim().toLowerCase();
  const passClean = String(password || '');
  if (!idClean || !passClean) return null;
  const accounts = loadStaffAccountsFromDrive();
  for (let i = 0; i < accounts.length; i++) {
    const acc = accounts[i];
    if (String(acc.loginId || '').trim().toLowerCase() === idClean && String(acc.password || '') === passClean) {
      return { loginId: acc.loginId, name: acc.name || acc.loginId, role: acc.role || 'Staff' };
    }
  }
  return null;
}

function openSheetById(id, fallbackToActive) {
  try {
    return SpreadsheetApp.openById(id);
  } catch (e) {
    return fallbackToActive ? SpreadsheetApp.getActiveSpreadsheet() : null;
  }
}

function getMembersSheet() {
  const ss = SpreadsheetApp.openById(MEMBERS_SPREADSHEET_ID);
  let sheet = ss.getSheetByName(MEMBERS_SHEET_NAME) || ss.getSheetByName('members') || ss.getSheets()[0];
  if (!sheet) sheet = ss.insertSheet(MEMBERS_SHEET_NAME);
  if (sheet.getLastRow() === 0) sheet.appendRow(MEMBER_HEADERS);
  return sheet;
}

function getManagementSheet() {
  const ss = openSheetById(MANAGEMENT_SPREADSHEET_ID, true);
  let sheet = ss.getSheetByName(MANAGEMENT_SHEET_NAME) || ss.getSheetByName('management');
  if (!sheet) {
    const existing = ss.getSheets();
    if (existing.length > 0 && existing[0].getLastRow() > 0) {
      sheet = existing[0];
    } else {
      sheet = ss.insertSheet(MANAGEMENT_SHEET_NAME);
      sheet.appendRow(['Name', 'Position', 'Village', 'Phone', 'Photo']);
    }
  }
  return sheet;
}

function getStaffSheet() {
  const ss = openSheetById(MANAGEMENT_SPREADSHEET_ID, true);
  let sheet = ss.getSheetByName(STAFF_SHEET_NAME) || ss.getSheetByName('staff');
  if (!sheet) {
    sheet = ss.insertSheet(STAFF_SHEET_NAME);
    sheet.appendRow(['Name', 'Position', 'Phone', 'Photo']);
  }
  return sheet;
}

function appendLogToDriveTxt(eventType, actorId, sessionId, timestamp, details) {
  try {
    const folder = DriveApp.getFolderById(LOGGING_FOLDER_ID);
    const files = folder.getFilesByName(LOG_FILE_NAME);
    let logFile = null;
    if (files.hasNext()) {
      logFile = files.next();
    } else {
      const header = '=== PKPSS Junnur Activity Log ===\nTimestamp | Event | Actor ID | Session ID | Details\n' +
                     '--------------------------------------------------------------------------------\n';
      logFile = folder.createFile(LOG_FILE_NAME, header, MimeType.PLAIN_TEXT);
    }
    const ts = timestamp || new Date().toLocaleString('en-IN', { timeZone: 'Asia/Kolkata' });
    const line = ts + ' | ' + (eventType || 'EVENT') + ' | ' + (actorId || SECRETARY_ID) +
                 ' | ' + (sessionId || '-') + ' | ' + (details || '-') + '\n';
    const existing = logFile.getBlob().getDataAsString();
    logFile.setContent(existing + line);
    return {
      ok: true,
      fileName: logFile.getName(),
      fileUrl: logFile.getUrl(),
      message: 'Logged to ' + logFile.getName()
    };
  } catch (err) {
    return {
      ok: false,
      message: 'Logging error: ' + err.toString()
    };
  }
}

function readStaffData() {
  const sheet = getStaffSheet();
  const data = sheet.getDataRange().getValues();
  if (data.length <= 1) return [];
  const staff = [];
  for (let i = 1; i < data.length; i++) {
    const name = String(data[i][0] || '').trim();
    const position = String(data[i][1] || '').trim();
    const phone = String(data[i][2] || '').trim();
    const photo = String(data[i][3] || '').trim();
    if (!name) continue;
    staff.push({ name, position, phone, photo });
  }
  return staff;
}

function formatCellValue(val) {
  if (val instanceof Date) return Utilities.formatDate(val, Session.getScriptTimeZone(), 'dd/MM/yyyy');
  return val === null || val === undefined ? '' : val;
}

function readManagementData() {
  const sheet = getManagementSheet();
  const data = sheet.getDataRange().getValues();
  if (data.length <= 1) return null;
  let president = { name: '', village: 'Junnur', phone: '', photo: '' };
  let vicePresident = { name: '', village: 'Junnur', phone: '', photo: '' };
  const members = [];
  for (let i = 1; i < data.length; i++) {
    const name = String(data[i][0] || '').trim();
    const pos = String(data[i][1] || '').trim().toLowerCase();
    const village = String(data[i][2] || 'Junnur').trim();
    const phone = String(data[i][3] || '').trim();
    const photo = String(data[i][4] || '').trim();
    if (!name) continue;
    const item = { name, village, phone, photo };
    if (pos === 'ಅಧ್ಯಕ್ಷರು' || pos === 'president') president = item;
    else if (pos === 'ಉಪಾಧ್ಯಕ್ಷರು' || pos === 'vice president' || pos === 'vicepresident') vicePresident = item;
    else members.push(item);
  }
  return { president, vicePresident, members };
}

function readNoticeBoardData() {
  const ss = SpreadsheetApp.openById(MEMBERS_SPREADSHEET_ID);
  let sheet = ss.getSheetByName('notice_board') || ss.getSheetByName('Notice_Board');
  if (!sheet) {
    const allSheets = ss.getSheets();
    for (let s = 0; s < allSheets.length; s++) {
      const norm = allSheets[s].getName().toLowerCase().replace(/[^a-z0-9]/g, '');
      if (norm === 'noticeboard' || norm === 'notices' || norm === 'notice') {
        sheet = allSheets[s];
        break;
      }
    }
  }
  if (!sheet) return [];
  const rows = sheet.getDataRange().getValues();
  if (rows.length === 0) return [];

  const r0c0 = String(formatCellValue(rows[0][0]) || '').trim().toLowerCase();
  const r0c1 = String(formatCellValue(rows[0][1]) || '').trim().toLowerCase();
  const hasHeader =
    r0c0 === 'title' || r0c0 === 'notice' || r0c0 === 'notices' || r0c0 === 'heading' || r0c0 === 'ಸೂಚನೆ' || r0c0 === 'ಶೀರ್ಷಿಕೆ' ||
    r0c1 === 'message' || r0c1 === 'notice' || r0c1 === 'description' || r0c1 === 'details' || r0c1 === 'ವಿವರ';

  const startIdx = hasHeader ? 1 : 0;
  const out = [];
  for (let i = startIdx; i < rows.length; i++) {
    const col0 = String(formatCellValue(rows[i][0]) || '').trim();
    const col1 = String(formatCellValue(rows[i][1]) || '').trim();
    const col2 = String(formatCellValue(rows[i][2]) || '').trim();
    if (!col0 && !col1) continue;
    if (!col1 && col0) {
      out.push({ title: '', message: col0, date: col2 });
    } else {
      out.push({ title: col0, message: col1, date: col2 });
    }
  }
  return out;
}

function getAllPayload() {
  const sheet = getMembersSheet();
  const data = sheet.getDataRange().getValues();
  const members = [];
  if (data.length > 1) {
    for (let i = 1; i < data.length; i++) {
      const row = data[i];
      if (!row[1] && !row[2]) continue;
      const col1Lower = String(formatCellValue(row[1]) || '').trim().toLowerCase();
      if (col1Lower === 'ಅಧ್ಯಕ್ಷರು' || col1Lower === 'ಉಪಾಧ್ಯಕ್ಷರು' || col1Lower === 'ಸದಸ್ಯರು' || col1Lower === 'president' || col1Lower === 'vice president') continue;
      const ageRaw = String(formatCellValue(row[9])).trim();
      const shareNo = String(formatCellValue(row[1]) || '').trim();
      members.push({
        rowNumber: i + 1,
        customerType: String(formatCellValue(row[0]) || 'Member').trim(),
        shareNumber: shareNo,
        societyMembershipNo: shareNo,
        name: String(formatCellValue(row[2]) || '').trim(),
        fatherSpouseName: String(formatCellValue(row[3]) || '').trim(),
        village: String(formatCellValue(row[4]) || '').trim(),
        dccOldAccount: String(formatCellValue(row[5]) || '').trim(),
        dccNewAccount: String(formatCellValue(row[6]) || '').trim(),
        renewalDate: String(formatCellValue(row[7]) || '').trim(),
        phone: String(formatCellValue(row[8]) || '').trim(),
        age: ageRaw !== '' && !isNaN(Number(ageRaw)) ? Number(ageRaw) : '',
        gender: String(formatCellValue(row[10]) || '').trim(),
        maritalStatus: String(formatCellValue(row[11]) || '').trim(),
        casteCategory: String(formatCellValue(row[12]) || '').trim(),
        aadhaar: String(formatCellValue(row[13]) || '').trim(),
        pan: String(formatCellValue(row[14]) || '').trim()
      });
    }
  }
  return {
    status: 'success',
    data: members,
    management: readManagementData(),
    staff: readStaffData(),
    notices: readNoticeBoardData()
  };
}

function backupMembersSheet(actorId, sessionId) {
  const file = DriveApp.getFileById(MEMBERS_SPREADSHEET_ID);
  const folder = DriveApp.getFolderById(BACKUP_FOLDER_ID);
  const tz = Session.getScriptTimeZone() || 'Asia/Kolkata';
  const stamp = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd_HH-mm-ss');
  const backupName = 'PKPSS_Junnur_Main_Backup_' + stamp;
  const copied = file.makeCopy(backupName, folder);
  const logRes = appendLogToDriveTxt(
    'BACKUP',
    actorId || SECRETARY_ID,
    sessionId || ('BACKUP_' + Date.now()),
    new Date().toLocaleString('en-IN', { timeZone: 'Asia/Kolkata' }),
    'Backup created: ' + backupName + ' (ID: ' + copied.getId() + ')'
  );
  return {
    status: 'success',
    backupName: backupName,
    backupId: copied.getId(),
    backupUrl: copied.getUrl(),
    timestamp: stamp,
    logOk: logRes.ok,
    logMessage: logRes.message
  };
}

function setupAutoBackupTrigger() {
  const triggers = ScriptApp.getProjectTriggers();
  triggers.forEach(function (t) {
    if (t.getHandlerFunction() === 'backupMembersSheet') {
      ScriptApp.deleteTrigger(t);
    }
  });
  ScriptApp.newTrigger('backupMembersSheet')
    .timeBased()
    .everyDays(2)
    .atHour(2)
    .create();
  return { status: 'success', message: 'Auto-backup trigger set for every 2 days at ~2 AM.' };
}

const STAFF_CREDENTIALS = {
  pkpss_junnur: 'pkpss@2026',
  navita_b: 'navita@2026',
  hanamanth_k: 'hanamant@2026',
  santosh_p: 'santosh@2026'
};

function isValidStaffCredential(loginId, password) {
  const uid = String(loginId || '').trim().toLowerCase();
  const pwd = String(password || '');
  if (!uid || !pwd) return false;
  if (STAFF_CREDENTIALS[uid] && STAFF_CREDENTIALS[uid] === pwd) return true;
  return (uid === String(SECRETARY_ID || '').trim().toLowerCase() && pwd === String(SECRETARY_PASSWORD || ''));
}

function handleWebAppRequest(rawJson) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const payload = typeof rawJson === 'string' ? JSON.parse(rawJson) : (rawJson || {});
    if (payload.action === 'getData') {
      return JSON.stringify(getAllPayload());
    }
    let authUser = verifyStaffCredentials(payload.loginId, payload.password);
    if (!authUser && Array.isArray(payload.activeUsers) && payload.activeUsers.length > 0) {
      for (let k = 0; k < payload.activeUsers.length; k++) {
        const u = payload.activeUsers[k];
        const checked = verifyStaffCredentials(u.loginId, u.password);
        if (checked) {
          authUser = checked;
          break;
        }
      }
    }
    if (!authUser) {
      return JSON.stringify({ status: 'error', message: 'Invalid credentials' });
    }
    if (payload.action === 'login') {
      return JSON.stringify({
        status: 'success',
        message: 'Authenticated',
        user: authUser
      });
    }
    if (payload.action === 'changeOwnPassword') {
      const nextPwd = String(payload.newPassword || '').trim();
      if (nextPwd.length < 6) {
        return JSON.stringify({ status: 'error', message: 'New password must be at least 6 characters' });
      }
      const accounts = loadStaffAccountsFromDrive();
      let updatedDrive = false;
      for (let i = 0; i < accounts.length; i++) {
        if (String(accounts[i].loginId || '').trim().toLowerCase() === String(authUser.loginId || '').trim().toLowerCase()) {
          accounts[i].password = nextPwd;
          updatedDrive = true;
          break;
        }
      }
      if (updatedDrive) {
        saveStaffAccountsToDrive(accounts);
      }
      appendLogToDriveTxt(
        'PASSWORD_CHANGE',
        authUser.loginId,
        payload.sessionId || '',
        new Date().toLocaleString('en-IN', { timeZone: 'Asia/Kolkata' }),
        'Self-service password updated for ' + authUser.loginId
      );
      return JSON.stringify({ status: 'success', message: 'Password updated' });
    }
    if (payload.action === 'backupMembersSheet') {
      return JSON.stringify(backupMembersSheet(payload.actorId || authUser.loginId, payload.sessionId));
    }
    if (payload.action === 'setupAutoBackup') {
      return JSON.stringify(setupAutoBackupTrigger());
    }
    if (payload.action === 'recordLogin') {
      const activeIdsStr = Array.isArray(payload.activeLoginIds) && payload.activeLoginIds.length > 0
        ? ' | Active IDs: ' + payload.activeLoginIds.join(', ')
        : '';
      const logRes = appendLogToDriveTxt(
        'LOGIN',
        payload.actorId || authUser.loginId,
        payload.sessionId || '',
        payload.loginTimestamp || new Date().toLocaleString('en-IN', { timeZone: 'Asia/Kolkata' }),
        'Logged in (' + authUser.role + ' — ' + authUser.name + ')' + activeIdsStr
      );
      return JSON.stringify({
        status: logRes.ok ? 'success' : 'error',
        message: logRes.message,
        logFile: logRes.fileName || LOG_FILE_NAME
      });
    }
    if (payload.action === 'logSession') {
      const changesList = Array.isArray(payload.changes) && payload.changes.length > 0
        ? payload.changes.map(function (c, idx) { return '    ' + (idx + 1) + '. ' + c; }).join('\n')
        : '    No changes made during session';
      const details = (payload.logoutReason || 'Logout') + ' [' + authUser.role + ']\n  Changes (' + (Array.isArray(payload.changes) ? payload.changes.length : 0) + '):\n' + changesList;
      const logRes = appendLogToDriveTxt(
        'LOGOUT',
        payload.actorId || authUser.loginId,
        payload.sessionId || '',
        payload.logoutTimestamp || new Date().toLocaleString('en-IN', { timeZone: 'Asia/Kolkata' }),
        details
      );
      return JSON.stringify({
        status: logRes.ok ? 'success' : 'error',
        message: logRes.message,
        logFile: logRes.fileName || LOG_FILE_NAME
      });
    }
    if (payload.action === 'saveStaff' && Array.isArray(payload.staff)) {
      const staffSheet = getStaffSheet();
      staffSheet.clearContents();
      staffSheet.appendRow(['Name', 'Position', 'Phone', 'Photo']);
      payload.staff.forEach(s => {
        if (s && s.name) {
          staffSheet.appendRow([s.name, s.position || '', s.phone || '', s.photo || '']);
        }
      });
      return JSON.stringify({ status: 'success' });
    }
    if (payload.action === 'saveManagement' && payload.management) {
      const mgmtSheet = getManagementSheet();
      mgmtSheet.clearContents();
      mgmtSheet.appendRow(['Name', 'Position', 'Village', 'Phone', 'Photo']);
      const mgmt = payload.management;
      if (mgmt.president && mgmt.president.name) {
        mgmtSheet.appendRow([mgmt.president.name, 'ಅಧ್ಯಕ್ಷರು', mgmt.president.village || 'Junnur', mgmt.president.phone || '', mgmt.president.photo || '']);
      }
      if (mgmt.vicePresident && mgmt.vicePresident.name) {
        mgmtSheet.appendRow([mgmt.vicePresident.name, 'ಉಪಾಧ್ಯಕ್ಷರು', mgmt.vicePresident.village || 'Junnur', mgmt.vicePresident.phone || '', mgmt.vicePresident.photo || '']);
      }
      if (Array.isArray(mgmt.members)) {
        mgmt.members.forEach(m => {
          if (m.name) mgmtSheet.appendRow([m.name, 'ಸದಸ್ಯರು', m.village || 'Junnur', m.phone || '', m.photo || '']);
        });
      }
      return JSON.stringify({ status: 'success' });
    }
    const sheet = getMembersSheet();
    const m = payload.member || {};
    const shareNoVal = m.shareNumber !== undefined && m.shareNumber !== null && String(m.shareNumber).trim() !== ''
      ? String(m.shareNumber).trim()
      : String(m.societyMembershipNo || '').trim();
    const ageClean = m.age !== '' && m.age !== null && m.age !== undefined ? Number(m.age) : '';
    const rowValues = [
      m.customerType || 'Member',
      shareNoVal,
      m.name || '',
      m.fatherSpouseName || '',
      m.village || '',
      m.dccOldAccount || '',
      m.dccNewAccount || '',
      m.renewalDate || '',
      m.phone || '',
      ageClean,
      m.gender || '',
      m.maritalStatus || '',
      m.casteCategory || '',
      m.aadhaar || '',
      m.pan || ''
    ];
    if (payload.action === 'add') sheet.appendRow(rowValues);
    else if (payload.action === 'edit' && payload.rowNumber) sheet.getRange(payload.rowNumber, 1, 1, 15).setValues([rowValues]);
    else if (payload.action === 'delete' && payload.rowNumber) sheet.deleteRow(payload.rowNumber);
    return JSON.stringify({ status: 'success' });
  } catch (err) {
    return JSON.stringify({ status: 'error', message: err.toString() });
  } finally {
    try { lock.releaseLock(); } catch (e) {}
  }
}

function doGet(e) {
  if (!e || !e.parameter || String(e.parameter.api) !== '1') {
    return HtmlService.createHtmlOutputFromFile('Index_AppsScript')
      .setTitle('ಪ್ರಾಥಮಿಕ ಕೃಷಿ ಪತ್ತಿನ ಸಹಕಾರಿ ಸಂಘ ನಿ., ಜುನ್ನೂರ | PKPSS Junnur')
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
  }
  return ContentService.createTextOutput(JSON.stringify(getAllPayload()))
    .setMimeType(ContentService.MimeType.JSON);
}

function doPost(e) {
  const raw = (e && e.postData && e.postData.contents) ? e.postData.contents : '{}';
  return ContentService.createTextOutput(handleWebAppRequest(raw))
    .setMimeType(ContentService.MimeType.JSON);
}
