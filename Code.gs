const CREDENTIALS_SHEET_ID = PropertiesService.getScriptProperties().getProperty('CREDENTIALS_SHEET_ID') || PropertiesService.getScriptProperties().getProperty('PRIVATE_CREDENTIALS_SHEET_ID') || '';

const MEMBERS_SPREADSHEET_ID = '1oMk4F3ESik5fIEjOKbYGOQk52B9OGD4XRQqUFyuxQI8';
const MANAGEMENT_SPREADSHEET_ID = '1F5Mzlu3ZRtiQMsB7qhk92Ab_azffEYPiIx9f0L5pZEw';
const MEMBERS_SHEET_NAME = 'Members';
const MANAGEMENT_SHEET_NAME = 'Management';
const STAFF_SHEET_NAME = 'Staff';
const BACKUP_FOLDER_ID = '1imVc9feTrgK90JHV1K2VVhbNdQ1Y8ZE7';
const LOGGING_FOLDER_ID = '1zv26AMwgfLpkbvBxYya3CiFv7JDLePZC';
const LOG_FILE_NAME = 'PKPSS_Junnur_Activity_Log.txt';

const MEMBER_HEADERS = [
  'Customer Type', 'Share Number', 'Member Name', 'Father / Spouse Name',
  'Village', 'DCC Old Account', 'DCC New Account', 'Renewal Date',
  'Mobile No.', 'Age', 'Gender', 'Marital Status', 'Caste Category',
  'Aadhaar Card No.', 'PAN Card No.'
];

function getCredentialsSheet() {
  const ss = SpreadsheetApp.openById(CREDENTIALS_SHEET_ID);
  return ss.getSheets()[0];
}

function loadStaffAccountsFromSheet() {
  const sheet = getCredentialsSheet();
  const data = sheet.getDataRange().getValues();
  const accounts = [];
  if (data.length <= 1) return accounts;
  for (let i = 1; i < data.length; i++) {
    const loginId = String(data[i][0] || '').trim();
    const password = String(data[i][1] || '');
    const name = String(data[i][2] || loginId).trim();
    const role = String(data[i][3] || 'Staff').trim();
    if (loginId && password) {
      accounts.push({ rowNumber: i + 1, loginId, password, name, role });
    }
  }
  return accounts;
}

function checkLoginRateLimit(loginId) {
  const idClean = String(loginId || '').trim().toLowerCase();
  if (!idClean) return { blocked: false, remainingSec: 0 };
  const cache = CacheService.getScriptCache();
  const lockKey = 'PKPSS_LOCK_' + idClean;
  const lockedUntil = Number(cache.get(lockKey) || 0);
  const now = Date.now();
  if (lockedUntil > now) {
    return { blocked: true, remainingSec: Math.ceil((lockedUntil - now) / 1000) };
  }
  return { blocked: false, remainingSec: 0 };
}

function recordFailedLogin(loginId) {
  const idClean = String(loginId || '').trim().toLowerCase();
  if (!idClean) return;
  const cache = CacheService.getScriptCache();
  const failKey = 'PKPSS_FAIL_' + idClean;
  const lockKey = 'PKPSS_LOCK_' + idClean;
  const count = Number(cache.get(failKey) || 0) + 1;
  cache.put(failKey, String(count), 900);
  if (count >= 5) {
    cache.put(lockKey, String(Date.now() + 10 * 60 * 1000), 660);
    if (typeof appendLogToDriveTxt === 'function') {
      appendLogToDriveTxt(
        'RATE_LIMIT_LOCK',
        idClean,
        'SEC_' + Date.now(),
        new Date().toLocaleString('en-IN', { timeZone: 'Asia/Kolkata' }),
        'Temporary lockout after ' + count + ' failed attempts for user: ' + idClean
      );
    }
  }
}

function clearFailedLogin(loginId) {
  const idClean = String(loginId || '').trim().toLowerCase();
  if (!idClean) return;
  const cache = CacheService.getScriptCache();
  cache.remove('PKPSS_FAIL_' + idClean);
  cache.remove('PKPSS_LOCK_' + idClean);
}

function verifyStaffCredentials(loginId, password) {
  const idClean = String(loginId || '').trim().toLowerCase();
  const passClean = String(password || '');
  if (!idClean || !passClean) return null;
  const props = PropertiesService.getScriptProperties();
  let accounts = [];
  try {
    accounts = loadStaffAccountsFromSheet();
  } catch (e) {
    accounts = [];
  }
  for (let i = 0; i < accounts.length; i++) {
    const acc = accounts[i];
    if (acc.loginId.toLowerCase() === idClean) {
      const propPwd = props.getProperty('STAFF_PWD_' + acc.loginId);
      const effectivePwd = (propPwd !== null && propPwd !== undefined && propPwd !== '') ? propPwd : acc.password;
      if (effectivePwd === passClean) {
        return { loginId: acc.loginId, name: acc.name, role: acc.role };
      }
      return null;
    }
  }
  // Fallback if account is only registered in ScriptProperties
  const allProps = props.getProperties();
  const keys = Object.keys(allProps);
  for (let k = 0; k < keys.length; k++) {
    if (keys[k].indexOf('STAFF_PWD_') === 0) {
      const propUserId = keys[k].substring('STAFF_PWD_'.length);
      if (propUserId.toLowerCase() === idClean && allProps[keys[k]] === passClean) {
        return { loginId: propUserId, name: propUserId, role: 'Staff' };
      }
    }
  }
  return null;
}

function updatePasswordInSheetAndProps(loginId, newPassword) {
  const idClean = String(loginId || '').trim();
  const nextPwd = String(newPassword || '');
  if (!idClean || nextPwd.length < 6) {
    throw new Error('New password must be at least 6 characters');
  }
  const props = PropertiesService.getScriptProperties();
  let updatedSheet = false;
  try {
    const sheetCred = getCredentialsSheet();
    const accounts = loadStaffAccountsFromSheet();
    for (let i = 0; i < accounts.length; i++) {
      if (accounts[i].loginId.toLowerCase() === idClean.toLowerCase()) {
        sheetCred.getRange(accounts[i].rowNumber, 2).setValue(nextPwd);
        props.setProperty('STAFF_PWD_' + accounts[i].loginId, nextPwd);
        updatedSheet = true;
        break;
      }
    }
  } catch (e) {
    updatedSheet = false;
  }
  if (!updatedSheet) {
    props.setProperty('STAFF_PWD_' + idClean, nextPwd);
  }
}

function readStaffData(includePrivatePhone) {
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

function readManagementData(includePrivatePhone) {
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
    const phone = includePrivatePhone ? String(data[i][3] || '').trim() : '';
    const photo = String(data[i][4] || '').trim();
    if (!name) continue;
    const item = { name, village, phone, photo };
    if (pos === 'ಅಧ್ಯಕ್ಷರು' || pos === 'president') president = item;
    else if (pos === 'ಉಪಾಧ್ಯಕ್ಷರು' || pos === 'vice president' || pos === 'vicepresident') vicePresident = item;
    else members.push(item);
  }
  return { president, vicePresident, members };
}

function getAllPayload(includePrivatePII) {
  const allowPII = Boolean(includePrivatePII);
  const cache = CacheService.getScriptCache();
  const publicCacheKey = 'PKPSS_PUBLIC_PAYLOAD_V1';
  if (!allowPII) {
    try {
      const cachedPublic = cache.get(publicCacheKey);
      if (cachedPublic) {
        return JSON.parse(cachedPublic);
      }
    } catch (e) {}
  }
  const sheet = getMembersSheet();
  const data = sheet.getDataRange().getValues();
  const members = [];
  const villageCounts = {};
  let femaleCount = 0;
  let maleCount = 0;

  if (data.length > 1) {
    for (let i = 1; i < data.length; i++) {
      const row = data[i];
      if (!row[1] && !row[2]) continue;
      const col1Lower = String(formatCellValue(row[1]) || '').trim().toLowerCase();
      if (col1Lower === 'ಅಧ್ಯಕ್ಷರು' || col1Lower === 'ಉಪಾಧ್ಯಕ್ಷರು' || col1Lower === 'ಸದಸ್ಯರು' || col1Lower === 'president' || col1Lower === 'vice president') continue;
      const vil = String(formatCellValue(row[4]) || '').trim() || 'Unspecified';
      villageCounts[vil] = (villageCounts[vil] || 0) + 1;
      const gen = String(formatCellValue(row[10]) || '').trim().toLowerCase();
      if (gen === 'female' || gen === 'f') femaleCount++;
      else if (gen === 'male' || gen === 'm') maleCount++;

      if (allowPII) {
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
  }
  return {
    status: 'success',
    authenticated: allowPII,
    data: allowPII ? members : [],
    memberStats: {
      totalMembers: allowPII ? members.length : Object.keys(villageCounts).reduce(function (acc, k) { return acc + villageCounts[k]; }, 0),
      femaleCount: femaleCount,
      maleCount: maleCount,
      villageCounts: villageCounts
    },
    management: readManagementData(allowPII),
    staff: readStaffData(allowPII),
    notices: readNoticeBoardData()
  };
  const payloadObj = {
    status: 'success',
    authenticated: allowPII,
    data: allowPII ? members : [],
    memberStats: {
      totalMembers: allowPII ? members.length : Object.keys(villageCounts).reduce(function (acc, k) { return acc + villageCounts[k]; }, 0),
      femaleCount: femaleCount,
      maleCount: maleCount,
      villageCounts: villageCounts
    },
    management: readManagementData(allowPII),
    staff: readStaffData(allowPII),
    notices: readNoticeBoardData()
  };
  if (!allowPII) {
    try {
      const serialized = JSON.stringify(payloadObj);
      if (serialized.length < 95000) {
        cache.put(publicCacheKey, serialized, 120);
      }
    } catch (e) {}
  }
  return payloadObj;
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
    const line = ts + ' | ' + (eventType || 'EVENT') + ' | ' + (actorId || 'System') +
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

function formatCellValue(val) {
  if (val instanceof Date) return Utilities.formatDate(val, Session.getScriptTimeZone(), 'dd/MM/yyyy');
  return val === null || val === undefined ? '' : val;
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

function backupMembersSheet(actorId, sessionId) {
  const file = DriveApp.getFileById(MEMBERS_SPREADSHEET_ID);
  const folder = DriveApp.getFolderById(BACKUP_FOLDER_ID);
  const tz = Session.getScriptTimeZone() || 'Asia/Kolkata';
  const stamp = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd_HH-mm-ss');
  const backupName = 'PKPSS_Junnur_Main_Backup_' + stamp;
  const copied = file.makeCopy(backupName, folder);
  const logRes = appendLogToDriveTxt(
    'BACKUP',
    actorId || 'System',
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

function handleWebAppRequest(rawJson) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const payload = typeof rawJson === 'string' ? JSON.parse(rawJson) : (rawJson || {});
    if (payload.action === 'getData') {
      const authed = verifyStaffCredentials(
        String(payload.loginId || '').trim(),
        String(payload.password || '')
      );
      return JSON.stringify(getAllPayload(Boolean(authed)));
    }
    if (payload.action === 'changePassword') {
      const targetId = String(payload.loginId || '').trim();
      const currPwd = String(payload.currentPassword || '');
      const nextPwd = String(payload.newPassword || '');
      if (!targetId || !currPwd || !nextPwd) {
        return JSON.stringify({ status: 'error', message: 'Missing required password fields' });
      }
      if (nextPwd.length < 6) {
        return JSON.stringify({ status: 'error', message: 'New password must be at least 6 characters' });
      }
      const rl = checkLoginRateLimit(targetId);
      if (rl.blocked) {
        return JSON.stringify({ status: 'error', message: 'Too many failed attempts. Try again in ' + rl.remainingSec + 's.' });
      }
      const verified = verifyStaffCredentials(targetId, currPwd);
      if (!verified) {
        recordFailedLogin(targetId);
        return JSON.stringify({ status: 'error', message: 'Current credentials are invalid' });
      }
      clearFailedLogin(targetId);
      updatePasswordInSheetAndProps(verified.loginId, nextPwd);
      if (typeof appendLogToDriveTxt === 'function') {
        appendLogToDriveTxt(
          'CHANGE_PASSWORD',
          verified.loginId,
          payload.sessionId || ('PWD_' + Date.now()),
          payload.timestamp || new Date().toLocaleString('en-IN', { timeZone: 'Asia/Kolkata' }),
          'Password updated for user: ' + verified.loginId
        );
      }
      return JSON.stringify({ status: 'success', message: 'Password updated and logged' });
    }
    const rlCheck = checkLoginRateLimit(payload.loginId);
    if (rlCheck.blocked) {
      return JSON.stringify({ status: 'error', message: 'Too many failed attempts. Try again in ' + rlCheck.remainingSec + 's.' });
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
      recordFailedLogin(payload.loginId);
      return JSON.stringify({ status: 'error', message: 'Invalid credentials' });
    }
    clearFailedLogin(authUser.loginId);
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
      updatePasswordInSheetAndProps(authUser.loginId, nextPwd);
      appendLogToDriveTxt(
        'PASSWORD_CHANGE',
        authUser.loginId,
        payload.sessionId || '',
        new Date().toLocaleString('en-IN', { timeZone: 'Asia/Kolkata' }),
        'Self-service password updated for ' + authUser.loginId
      );
      return JSON.stringify({ status: 'success', message: 'Password updated' });
    }
    if (payload.action === 'add') {
      const mSheet = getMembersSheet();
      const rec = payload.data || payload.member || {};
      const rowVals = [
        rec.customerType || 'Member',
        rec.shareNumber || rec.societyMembershipNo || '',
        rec.name || '',
        rec.fatherSpouseName || '',
        rec.village || '',
        rec.dccOldAccount || '',
        rec.dccNewAccount || '',
        rec.renewalDate || '',
        rec.phone || '',
        rec.age !== undefined ? rec.age : '',
        rec.gender || '',
        rec.maritalStatus || '',
        rec.casteCategory || '',
        rec.aadhaar || '',
        rec.pan || ''
      ];
      mSheet.appendRow(rowVals);
      const newRowNum = mSheet.getLastRow();
      appendLogToDriveTxt(
        'ADD_MEMBER',
        payload.actorId || authUser.loginId,
        payload.sessionId || '',
        new Date().toLocaleString('en-IN', { timeZone: 'Asia/Kolkata' }),
        'Added member: ' + (rec.name || '-') + ' (Row ' + newRowNum + ')'
      );
      return JSON.stringify({ status: 'success', rowNumber: newRowNum });
    }
    if (payload.action === 'update') {
      const mSheet = getMembersSheet();
      const rec = payload.data || payload.member || {};
      const rNum = Number(rec.rowNumber || payload.rowNumber || 0);
      const rowVals = [
        rec.customerType || 'Member',
        rec.shareNumber || rec.societyMembershipNo || '',
        rec.name || '',
        rec.fatherSpouseName || '',
        rec.village || '',
        rec.dccOldAccount || '',
        rec.dccNewAccount || '',
        rec.renewalDate || '',
        rec.phone || '',
        rec.age !== undefined ? rec.age : '',
        rec.gender || '',
        rec.maritalStatus || '',
        rec.casteCategory || '',
        rec.aadhaar || '',
        rec.pan || ''
      ];
      if (rNum >= 2 && rNum <= mSheet.getLastRow()) {
        mSheet.getRange(rNum, 1, 1, rowVals.length).setValues([rowVals]);
      } else {
        mSheet.appendRow(rowVals);
      }
      appendLogToDriveTxt(
        'UPDATE_MEMBER',
        payload.actorId || authUser.loginId,
        payload.sessionId || '',
        new Date().toLocaleString('en-IN', { timeZone: 'Asia/Kolkata' }),
        'Updated member: ' + (rec.name || '-') + ' (Row ' + (rNum || mSheet.getLastRow()) + ')'
      );
      return JSON.stringify({ status: 'success', rowNumber: rNum || mSheet.getLastRow() });
    }
    if (payload.action === 'delete') {
      const mSheet = getMembersSheet();
      const rNum = Number(payload.rowNumber || 0);
      if (rNum >= 2 && rNum <= mSheet.getLastRow()) {
        mSheet.deleteRow(rNum);
      }
      appendLogToDriveTxt(
        'DELETE_MEMBER',
        payload.actorId || authUser.loginId,
        payload.sessionId || '',
        new Date().toLocaleString('en-IN', { timeZone: 'Asia/Kolkata' }),
        'Deleted member row ' + rNum
      );
      return JSON.stringify({ status: 'success' });
    }
    if (payload.action === 'saveStaff') {
      const sSheet = getStaffSheet();
      const list = Array.isArray(payload.staff) ? payload.staff : [];
      const lastRow = sSheet.getLastRow();
      if (lastRow > 1) {
        sSheet.getRange(2, 1, lastRow - 1, Math.max(4, sSheet.getLastColumn())).clearContent();
      }
      if (list.length > 0) {
        const rows = list.map(function (s) {
          return [s.name || '', s.position || '', s.phone || '', s.photo || ''];
        });
        sSheet.getRange(2, 1, rows.length, 4).setValues(rows);
      }
      appendLogToDriveTxt(
        'SAVE_STAFF',
        payload.actorId || authUser.loginId,
        payload.sessionId || '',
        new Date().toLocaleString('en-IN', { timeZone: 'Asia/Kolkata' }),
        'Saved ' + list.length + ' staff members'
      );
      return JSON.stringify({ status: 'success', count: list.length });
    }
    if (payload.action === 'saveManagement') {
      const mgmtSheet = getManagementSheet();
      const mgmt = payload.management || {};
      const rows = [];
      if (mgmt.president && mgmt.president.name) {
        rows.push([mgmt.president.name, 'President', mgmt.president.village || 'Junnur', mgmt.president.phone || '', mgmt.president.photo || '']);
      }
      if (mgmt.vicePresident && mgmt.vicePresident.name) {
        rows.push([mgmt.vicePresident.name, 'Vice President', mgmt.vicePresident.village || 'Junnur', mgmt.vicePresident.phone || '', mgmt.vicePresident.photo || '']);
      }
      if (Array.isArray(mgmt.members)) {
        mgmt.members.forEach(function (m) {
          if (m && m.name) {
            rows.push([m.name, 'Board Member', m.village || 'Junnur', m.phone || '', m.photo || '']);
          }
        });
      }
      const lastRow = mgmtSheet.getLastRow();
      if (lastRow > 1) {
        mgmtSheet.getRange(2, 1, lastRow - 1, Math.max(5, mgmtSheet.getLastColumn())).clearContent();
      }
      if (rows.length > 0) {
        mgmtSheet.getRange(2, 1, rows.length, 5).setValues(rows);
      }
      appendLogToDriveTxt(
        'SAVE_MANAGEMENT',
        payload.actorId || authUser.loginId,
        payload.sessionId || '',
        new Date().toLocaleString('en-IN', { timeZone: 'Asia/Kolkata' }),
        'Saved management committee (' + rows.length + ' entries)'
      );
      return JSON.stringify({ status: 'success', count: rows.length });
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
    const ss = getMembersSheet().getParent();
    const logSheet = ss.getSheetByName('ActivityLog');
    if (logSheet && payload.logEntry) {
      logSheet.appendRow([
        new Date(),
        authUser.loginId,
        payload.action || 'UNKNOWN',
        payload.logEntry
      ]);
    }
    return JSON.stringify({ status: 'success', message: 'Recorded' });
  } catch (err) {
    return JSON.stringify({ status: 'error', message: err.message || String(err) });
  } finally {
    try {
      if (typeof rawJson === 'string' && rawJson.indexOf('"getData"') === -1 && rawJson.indexOf('"login"') === -1 && rawJson.indexOf('"recordLogin"') === -1) {
        CacheService.getScriptCache().remove('PKPSS_PUBLIC_PAYLOAD_V1');
      }
    } catch (e) {}
    try { lock.releaseLock(); } catch (e) {}
  }
}
function doGet(e) {
  const params = (e && e.parameter) ? e.parameter : {};
  const callbackName = String(params.callback || '').replace(/[^a-zA-Z0-9_$.]/g, '');
  if (!params || String(params.api) !== '1') {
    const statusObj = {
      status: 'ok',
      message: 'PKPSS Junnur Web App API is active. Append ?api=1 to fetch public payload.'
    };
    if (callbackName) {
      return ContentService.createTextOutput(callbackName + '(' + JSON.stringify(statusObj) + ');')
        .setMimeType(ContentService.MimeType.JAVASCRIPT);
    }
    return ContentService.createTextOutput(JSON.stringify(statusObj))
      .setMimeType(ContentService.MimeType.JSON);
  }
  const jsonStr = JSON.stringify(getAllPayload(false));
  if (callbackName) {
    return ContentService.createTextOutput(callbackName + '(' + jsonStr + ');')
      .setMimeType(ContentService.MimeType.JAVASCRIPT);
  }
  return ContentService.createTextOutput(jsonStr)
    .setMimeType(ContentService.MimeType.JSON);
}

function doPost(e) {
  const raw = (e && e.postData && e.postData.contents) ? e.postData.contents : '{}';
  return ContentService.createTextOutput(handleWebAppRequest(raw))
    .setMimeType(ContentService.MimeType.JSON);
}
