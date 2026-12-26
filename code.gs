const SPREADSHEET_ID = SpreadsheetApp.getActiveSpreadsheet().getId();

const SHEET_USERS = 'Users';
const SHEET_LOGS = 'TemperatureLog';
const SHEET_SETTINGS = 'Settings';

function doGet(e) {
  ensureSheetsInitialized();
  return HtmlService.createTemplateFromFile('Index')
    .evaluate()
    .setTitle('아두이노 실시간 온도 모니터링 웹앱')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1.0, maximum-scale=1.0, user-scalable=no');
}

function ensureSheetsInitialized() {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);

  let usersSheet = ss.getSheetByName(SHEET_USERS);
  if (!usersSheet) {
    usersSheet = ss.insertSheet(SHEET_USERS);
    usersSheet.appendRow(['username', 'password', 'createdAt', 'lastLoginAt']);
    usersSheet.appendRow(['admin', '', new Date(), '']);
  }

  let logsSheet = ss.getSheetByName(SHEET_LOGS);
  if (!logsSheet) {
    logsSheet = ss.insertSheet(SHEET_LOGS);
    logsSheet.appendRow(['timestamp', 'temperature', 'targetTemp', 'status', 'user']);
  }

  let settingsSheet = ss.getSheetByName(SHEET_SETTINGS);
  if (!settingsSheet) {
    settingsSheet = ss.insertSheet(SHEET_SETTINGS);
    settingsSheet.appendRow(['key', 'value', 'updatedAt']);
    settingsSheet.appendRow(['targetTemp', 28.0, new Date()]);
    settingsSheet.appendRow(['lastSavedEpoch', 0, new Date()]);
    settingsSheet.appendRow(['lastArduinoDevice', '', new Date()]);
  }
}

function hashPassword(password) {
  const raw = Utilities.computeDigest(
    Utilities.DigestAlgorithm.SHA_256,
    String(password),
    Utilities.Charset.UTF_8
  );
  return raw.map(b => ('0' + ((b + 256) % 256).toString(16)).slice(-2)).join('');
}

function loginOrRegisterPassword(username, password) {
  ensureSheetsInitialized();
  const cleanUser = String(username || '').trim();
  const rawPass = String(password || '');

  if (!cleanUser) {
    return { ok: false, message: '아이디를 입력해주세요.' };
  }
  if (!rawPass) {
    return { ok: false, message: '비밀번호를 입력해주세요.' };
  }

  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    const sheet = ss.getSheetByName(SHEET_USERS);
    const data = sheet.getDataRange().getValues();
    const hashedInput = hashPassword(rawPass);
    const now = new Date();

    for (let i = 1; i < data.length; i++) {
      const rowUser = String(data[i][0] || '').trim();
      const rowPass = String(data[i][1] || '').trim();

      if (rowUser === cleanUser) {
        if (!rowPass) {
          sheet.getRange(i + 1, 2).setValue(hashedInput);
          sheet.getRange(i + 1, 4).setValue(now);
          return {
            ok: true,
            username: cleanUser,
            isFirstPasswordSet: true,
            message: '처음 입력한 비밀번호가 설정되었습니다.'
          };
        } else {
          if (rowPass === hashedInput) {
            sheet.getRange(i + 1, 4).setValue(now);
            return {
              ok: true,
              username: cleanUser,
              isFirstPasswordSet: false,
              message: '로그인되었습니다.'
            };
          } else {
            return { ok: false, message: '비밀번호가 일치하지 않습니다.' };
          }
        }
      }
    }

    sheet.appendRow([cleanUser, hashedInput, now, now]);
    return {
      ok: true,
      username: cleanUser,
      isFirstPasswordSet: true,
      message: '새 계정과 최초 비밀번호가 등록되었습니다.'
    };
  } finally {
    lock.releaseLock();
  }
}

function getAppState() {
  ensureSheetsInitialized();
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const settingsSheet = ss.getSheetByName(SHEET_SETTINGS);
  const settingsData = settingsSheet.getDataRange().getValues();

  let targetTemp = 28.0;
  let lastSavedEpoch = 0;
  let lastArduinoDevice = '';

  for (let i = 1; i < settingsData.length; i++) {
    const key = String(settingsData[i][0] || '');
    const val = settingsData[i][1];
    if (key === 'targetTemp' && val !== '' && !isNaN(Number(val))) {
      targetTemp = Number(val);
    } else if (key === 'lastSavedEpoch' && val !== '' && !isNaN(Number(val))) {
      lastSavedEpoch = Number(val);
    } else if (key === 'lastArduinoDevice') {
      lastArduinoDevice = String(val || '');
    }
  }

  const logsSheet = ss.getSheetByName(SHEET_LOGS);
  const logsData = logsSheet.getDataRange().getValues();
  const recentLogs = [];

  for (let i = Math.max(1, logsData.length - 20); i < logsData.length; i++) {
    const ts = logsData[i][0];
    recentLogs.push({
      timestamp: ts instanceof Date ? Utilities.formatDate(ts, Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm:ss') : String(ts),
      temperature: Number(logsData[i][1]),
      targetTemp: Number(logsData[i][2]),
      status: String(logsData[i][3] || ''),
      user: String(logsData[i][4] || '')
    });
  }

  const oneHourMs = 60 * 60 * 1000;
  const nowEpoch = Date.now();
  const nextSaveInMs = lastSavedEpoch > 0 ? Math.max(0, oneHourMs - (nowEpoch - lastSavedEpoch)) : 0;

  return {
    targetTemp: targetTemp,
    lastSavedEpoch: lastSavedEpoch,
    nextSaveInMs: nextSaveInMs,
    lastArduinoDevice: lastArduinoDevice,
    recentLogs: recentLogs.reverse()
  };
}

function updateTargetTemp(newTargetTemp, username) {
  ensureSheetsInitialized();
  const tempVal = Number(newTargetTemp);
  if (isNaN(tempVal) || tempVal < -50 || tempVal > 150) {
    return { ok: false, message: '적정 온도는 -50°C ~ 150°C 사이 숫자로 입력해주세요.' };
  }

  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    const settingsSheet = ss.getSheetByName(SHEET_SETTINGS);
    const data = settingsSheet.getDataRange().getValues();
    const now = new Date();
    let updated = false;

    for (let i = 1; i < data.length; i++) {
      if (String(data[i][0]) === 'targetTemp') {
        settingsSheet.getRange(i + 1, 2).setValue(tempVal);
        settingsSheet.getRange(i + 1, 3).setValue(now);
        updated = true;
        break;
      }
    }
    if (!updated) {
      settingsSheet.appendRow(['targetTemp', tempVal, now]);
    }

    return {
      ok: true,
      targetTemp: tempVal,
      message: '적정 온도가 ' + tempVal.toFixed(1) + '°C로 저장되었습니다.'
    };
  } finally {
    lock.releaseLock();
  }
}

function saveArduinoDeviceInfo(deviceLabel) {
  ensureSheetsInitialized();
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    const settingsSheet = ss.getSheetByName(SHEET_SETTINGS);
    const data = settingsSheet.getDataRange().getValues();
    const now = new Date();
    let found = false;

    for (let i = 1; i < data.length; i++) {
      if (String(data[i][0]) === 'lastArduinoDevice') {
        settingsSheet.getRange(i + 1, 2).setValue(String(deviceLabel || ''));
        settingsSheet.getRange(i + 1, 3).setValue(now);
        found = true;
        break;
      }
    }
    if (!found) {
      settingsSheet.appendRow(['lastArduinoDevice', String(deviceLabel || ''), now]);
    }
    return { ok: true };
  } finally {
    lock.releaseLock();
  }
}

function recordHourlyTemperature(temperature, username) {
  ensureSheetsInitialized();
  const tempNum = Number(temperature);
  if (isNaN(tempNum)) {
    return { ok: false, saved: false, message: '유효하지 않은 온도 값입니다.' };
  }

  const oneHourMs = 60 * 60 * 1000;
  const nowEpoch = Date.now();

  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    const settingsSheet = ss.getSheetByName(SHEET_SETTINGS);
    const logsSheet = ss.getSheetByName(SHEET_LOGS);
    const settingsData = settingsSheet.getDataRange().getValues();

    let targetTemp = 28.0;
    let lastSavedEpoch = 0;
    let lastEpochRow = -1;

    for (let i = 1; i < settingsData.length; i++) {
      const key = String(settingsData[i][0] || '');
      if (key === 'targetTemp' && settingsData[i][1] !== '' && !isNaN(Number(settingsData[i][1]))) {
        targetTemp = Number(settingsData[i][1]);
      } else if (key === 'lastSavedEpoch') {
        lastEpochRow = i + 1;
        if (settingsData[i][1] !== '' && !isNaN(Number(settingsData[i][1]))) {
          lastSavedEpoch = Number(settingsData[i][1]);
        }
      }
    }

    const elapsed = nowEpoch - lastSavedEpoch;
    if (lastSavedEpoch > 0 && elapsed < oneHourMs) {
      return {
        ok: true,
        saved: false,
        nextSaveInMs: oneHourMs - elapsed,
        message: '1시간 저장 주기 대기 중입니다.'
      };
    }

    const nowDate = new Date(nowEpoch);
    const status = tempNum > targetTemp ? '적정 온도 초과(경고)' : '정상';

    logsSheet.appendRow([
      nowDate,
      Number(tempNum.toFixed(2)),
      targetTemp,
      status,
      String(username || 'guest')
    ]);

    if (lastEpochRow > 0) {
      settingsSheet.getRange(lastEpochRow, 2).setValue(nowEpoch);
      settingsSheet.getRange(lastEpochRow, 3).setValue(nowDate);
    } else {
      settingsSheet.appendRow(['lastSavedEpoch', nowEpoch, nowDate]);
    }

    return {
      ok: true,
      saved: true,
      nextSaveInMs: oneHourMs,
      savedAt: Utilities.formatDate(nowDate, Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm:ss'),
      message: '온도가 스프레드시트에 저장되었습니다.'
    };
  } finally {
    lock.releaseLock();
  }
}
