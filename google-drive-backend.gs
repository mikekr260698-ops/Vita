/**
 * ВИТА — БЭКЕНД ДЛЯ GOOGLE DRIVE, GOOGLE SHEETS И НАПОМИНАНИЙ (100% БЕСПЛАТНО)
 *
 * Папка на Google Диске: "Apps Data / Vita"
 * Таблица: "Вита — Дневник и Статистика" (4 листа: Дневник записей, Сводка по дням, Статистика по месяцам, Инсулин)
 * Резервная копия JSON: "vita-data.json" + ежемесячный "backup-YYYY-MM.json"
 * Участники семьи хранятся динамически в state.members (по Google Sub ID).
 */

const DRIVE_ROOT_CONTAINER = 'Apps Data';
const DRIVE_APP_FOLDER = 'Vita';
const DRIVE_FOLDER_NAME = 'Apps Data / Vita';
const SPREADSHEET_NAME = 'Вита — Дневник и Статистика';
const BACKUP_JSON_NAME = 'vita-data.json';
const PROP_KEY = 'VITA_CARE_STATE_JSON';

const FAMILY_PASSWORD = 'vita2026';

const REMINDER_HOURS = 12;
const REMINDER_COOLDOWN_HOURS = 6;

const WEBPUSHR_KEY = '813be8e56ea9b59a7c3c2c3b8f74c0fc';
const WEBPUSHR_AUTH_TOKEN = '125610';
const APP_TARGET_URL = 'https://mikekr260698-ops.github.io/Vita/';
const APP_ICON_URL = 'https://mikekr260698-ops.github.io/Vita/apple-touch-icon.png';

const CONTEXT_LABELS_RU = {
  fasting: 'Натощак',
  before_meal: 'До еды',
  after_meal: 'После еды',
  bedtime: 'Перед сном'
};

function jsonResponse(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function isAuthorized(pass) {
  const expected = String(FAMILY_PASSWORD || '').trim();
  if (!expected) return true;
  return String(pass || '').trim() === expected;
}

function getOrCreateChildFolder(parent, name) {
  const folders = parent.getFoldersByName(name);
  if (folders.hasNext()) {
    return folders.next();
  }
  return parent.createFolder(name);
}

function getOrCreateBackupFolder() {
  const root = DriveApp.getRootFolder();
  const appsData = getOrCreateChildFolder(root, DRIVE_ROOT_CONTAINER);
  return getOrCreateChildFolder(appsData, DRIVE_APP_FOLDER);
}

function getOrCreateBackupSpreadsheet(folder) {
  let ss = null;
  try {
    ss = SpreadsheetApp.getActiveSpreadsheet();
  } catch (ignore) {}

  if (ss) {
    try {
      DriveApp.getFileById(ss.getId()).moveTo(folder);
    } catch (ignore) {}
    return ss;
  }

  const files = folder.getFilesByName(SPREADSHEET_NAME);
  if (files.hasNext()) {
    return SpreadsheetApp.openById(files.next().getId());
  }

  ss = SpreadsheetApp.create(SPREADSHEET_NAME);
  try {
    DriveApp.getFileById(ss.getId()).moveTo(folder);
  } catch (ignore) {}
  return ss;
}

function upsertDriveTextFile(folder, fileName, content) {
  const files = folder.getFilesByName(fileName);
  if (files.hasNext()) {
    const file = files.next();
    file.setContent(content);
    return file;
  }
  return folder.createFile(fileName, content, MimeType.PLAIN_TEXT);
}

function defaultState() {
  return {
    members: {},
    entries: {},
    settings: {
      reminderHours: REMINDER_HOURS,
      targetLow: 3.9,
      targetHighFasting: 6.1,
      targetHighAfterMeal: 7.8,
      insulinTypes: ['Лантус', 'НовоРапид'],
      insulinColors: {
        'Лантус': '#8b5cf6',
        'НовоРапид': '#06b6d4'
      },
      eveningInsulinReminder: {
        enabled: true,
        time: '21:00',
        insulinName: 'Лантус',
        lastSentDate: ''
      },
      lastReminderSentAt: 0,
      updatedAt: 0
    },
    updatedAt: Date.now()
  };
}

function loadStateFromDrive(folder) {
  try {
    const files = folder.getFilesByName(BACKUP_JSON_NAME);
    if (files.hasNext()) {
      const content = files.next().getBlob().getDataAsString();
      if (content && content.trim()) {
        return JSON.parse(content);
      }
    }
  } catch (ignore) {}

  try {
    const props = PropertiesService.getScriptProperties();
    const raw = props.getProperty(PROP_KEY);
    if (raw) {
      return JSON.parse(raw);
    }
  } catch (ignore) {}

  return null;
}

function saveStateToDrive(folder, state) {
  try {
    PropertiesService.getScriptProperties().setProperty(PROP_KEY, JSON.stringify(state));
  } catch (ignore) {}

  const prettyJson = JSON.stringify(state, null, 2);
  upsertDriveTextFile(folder, BACKUP_JSON_NAME, prettyJson);

  const monthStamp = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM');
  const monthlyFileName = 'backup-' + monthStamp + '.json';
  upsertDriveTextFile(folder, monthlyFileName, prettyJson);
}

function mergeStates(existing, incoming, actorId) {
  const base = defaultState();
  const ex = existing || base;
  const inc = incoming || {};

  const exMembers = ex.members || {};
  const incMembers = inc.members || {};
  const exActor = actorId ? exMembers[actorId] : null;
  const incActor = actorId ? incMembers[actorId] : null;
  const actorCanWriteData = exActor
    ? (exActor.role === 'writer' && !exActor.removed)
    : !!(incActor && incActor.role === 'writer');

  const mergedMembers = {};
  const memberIds = {};
  Object.keys(exMembers).forEach(function(id) { memberIds[id] = true; });
  Object.keys(incMembers).forEach(function(id) { memberIds[id] = true; });

  Object.keys(memberIds).forEach(function(id) {
    const exM = exMembers[id];
    const incM = incMembers[id];
    if (!exM && incM) {
      // Новый пользователь может зарегистрировать только свой профиль
      if (!actorId || id === actorId || actorCanWriteData) {
        mergedMembers[id] = Object.assign({}, incM, {
          id: id,
          role: incM.role === 'writer' ? 'writer' : 'viewer',
          isAdmin: !!incM.isAdmin && (Object.keys(exMembers).length === 0 || actorCanWriteData)
        });
      }
      return;
    }
    if (exM && !incM) {
      mergedMembers[id] = exM;
      return;
    }
    const takeInc = Number(incM.updatedAt || 0) >= Number(exM.updatedAt || 0);
    if (takeInc && (!exActor || actorCanWriteData || id === actorId)) {
      mergedMembers[id] = Object.assign({}, exM, incM, {
        id: id,
        role: actorCanWriteData ? (incM.role === 'writer' ? 'writer' : 'viewer') : (exM.role || 'viewer'),
        isAdmin: actorCanWriteData ? !!incM.isAdmin : !!exM.isAdmin
      });
    } else {
      mergedMembers[id] = exM;
    }
  });

  const exEntries = ex.entries || {};
  const incEntries = actorCanWriteData ? (inc.entries || {}) : {};
  const mergedEntries = {};
  const entryIds = {};

  Object.keys(exEntries).forEach(function(id) { entryIds[id] = true; });
  Object.keys(incEntries).forEach(function(id) { entryIds[id] = true; });

  Object.keys(entryIds).forEach(function(id) {
    const exE = exEntries[id];
    const incE = incEntries[id];
    if (!exE) {
      mergedEntries[id] = incE;
    } else if (!incE) {
      mergedEntries[id] = exE;
    } else {
      mergedEntries[id] = (Number(incE.updatedAt || 0) >= Number(exE.updatedAt || 0)) ? incE : exE;
    }
  });

  const exSettings = ex.settings || base.settings;
  const incSettings = actorCanWriteData ? (inc.settings || null) : null;
  let mergedSettings = exSettings;
  if (incSettings && Number(incSettings.updatedAt || 0) > Number(exSettings.updatedAt || 0)) {
    mergedSettings = Object.assign({}, exSettings, incSettings);
  }
  if (!Array.isArray(mergedSettings.insulinTypes) || !mergedSettings.insulinTypes.length) {
    mergedSettings.insulinTypes = base.settings.insulinTypes.slice();
  }
  mergedSettings.insulinColors = Object.assign(
    {},
    base.settings.insulinColors,
    exSettings.insulinColors || {},
    mergedSettings.insulinColors || {}
  );
  const exRem = exSettings.eveningInsulinReminder || base.settings.eveningInsulinReminder;
  const mRem = Object.assign({}, base.settings.eveningInsulinReminder, exRem, mergedSettings.eveningInsulinReminder || {});
  if (exRem && exRem.lastSentDate && String(exRem.lastSentDate) > String(mRem.lastSentDate || '')) {
    mRem.lastSentDate = exRem.lastSentDate;
  }
  mergedSettings.eveningInsulinReminder = mRem;
  if (Number(exSettings.lastReminderSentAt || 0) > Number(mergedSettings.lastReminderSentAt || 0)) {
    mergedSettings.lastReminderSentAt = exSettings.lastReminderSentAt;
  }

  return {
    members: mergedMembers,
    entries: mergedEntries,
    settings: mergedSettings,
    updatedAt: Date.now()
  };
}

function setupDriveAndReminderTrigger() {
  const folder = getOrCreateBackupFolder();
  let state = loadStateFromDrive(folder);
  if (!state || !state.members) {
    state = defaultState();
  } else {
    state = mergeStates(state, defaultState(), '');
  }
  saveStateToDrive(folder, state);
  updateReadableSheet(folder, state);

  const triggers = ScriptApp.getProjectTriggers();
  triggers.forEach(function(tr) {
    if (tr.getHandlerFunction() === 'checkInactivityAndNotifyWriters') {
      ScriptApp.deleteTrigger(tr);
    }
  });

  ScriptApp.newTrigger('checkInactivityAndNotifyWriters')
    .timeBased()
    .everyMinutes(30)
    .create();

  Logger.log('Папка и триггер настроены: ' + folder.getUrl());
  return folder.getUrl();
}

function doGet(e) {
  const pass = e && e.parameter ? e.parameter.pass : '';
  if (!isAuthorized(pass)) {
    return jsonResponse({ ok: false, error: 'UNAUTHORIZED', message: 'Неверный код доступа!' });
  }

  const folder = getOrCreateBackupFolder();
  let data = loadStateFromDrive(folder);
  if (!data) {
    data = defaultState();
  }

  return jsonResponse({
    ok: true,
    state: data,
    folderName: DRIVE_FOLDER_NAME,
    folderUrl: folder.getUrl(),
    serverTime: new Date().toISOString()
  });
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.tryLock(10000);

  try {
    const body = JSON.parse(e.postData.contents);
    if (!isAuthorized(body.pass)) {
      return jsonResponse({ ok: false, error: 'UNAUTHORIZED', message: 'Неверный код доступа!' });
    }

    const actorId = String(body.actorId || '');
    const folder = getOrCreateBackupFolder();
    const existing = loadStateFromDrive(folder) || defaultState();
    const merged = mergeStates(existing, body.state || {}, actorId);

    saveStateToDrive(folder, merged);
    updateReadableSheet(folder, merged);

    return jsonResponse({
      ok: true,
      state: merged,
      folderName: DRIVE_FOLDER_NAME,
      folderUrl: folder.getUrl(),
      serverTime: new Date().toISOString()
    });
  } catch (err) {
    return jsonResponse({ ok: false, error: String(err) });
  } finally {
    lock.releaseLock();
  }
}

function getZoneLabelRu(val, context) {
  const v = Number(val);
  if (v < 3.9) return 'Ниже нормы';
  const highLimit = (context === 'after_meal') ? 7.8 : 6.1;
  if (v <= highLimit) return 'В норме';
  if (v <= 9.5) return 'Чуть выше';
  return 'Высокий';
}

function isInTargetRange(val, context) {
  const v = Number(val);
  const highLimit = (context === 'after_meal') ? 7.8 : 6.1;
  return v >= 3.9 && v <= highLimit;
}

function updateReadableSheet(folder, state) {
  try {
    const ss = getOrCreateBackupSpreadsheet(folder);
    if (!ss) return;

    const entriesObj = state.entries || {};
    const glucoseEntries = [];
    const insulinEntries = [];
    Object.keys(entriesObj).forEach(function(id) {
      const ent = entriesObj[id];
      if (!ent || ent.deleted) return;
      if (ent.kind === 'insulin') {
        const u = Number(ent.units !== undefined ? ent.units : ent.value);
        if (!u || isNaN(u)) return;
        insulinEntries.push(ent);
      } else {
        if (typeof ent.value !== 'number' && !ent.value) return;
        glucoseEntries.push(ent);
      }
    });

    glucoseEntries.sort(function(a, b) {
      return Number(b.timestamp || 0) - Number(a.timestamp || 0);
    });
    insulinEntries.sort(function(a, b) {
      return Number(b.timestamp || 0) - Number(a.timestamp || 0);
    });

    // Лист 1: Дневник записей
    let sheet = ss.getSheetByName('Дневник записей');
    if (!sheet) {
      sheet = ss.getSheets()[0];
      sheet.setName('Дневник записей');
    }
    sheet.clearContents();

    const headers = ['Дата', 'Время', 'Значение (ммоль/л)', 'Контекст', 'Оценка', 'Заметка', 'ID'];
    const rows = [headers];

    const dailyMap = {};
    const monthlyMap = {};

    glucoseEntries.forEach(function(ent) {
      const val = Number(ent.value);
      const ctx = ent.context || 'before_meal';
      const ctxLabel = CONTEXT_LABELS_RU[ctx] || ctx;
      const zoneLabel = getZoneLabelRu(val, ctx);
      const dateKey = ent.dateKey || '';
      const timeStr = ent.timeStr || '';
      const note = ent.note ? String(ent.note).trim() : '';

      rows.push([dateKey, timeStr, val, ctxLabel, zoneLabel, note, ent.id || '']);

      if (dateKey) {
        if (!dailyMap[dateKey]) {
          dailyMap[dateKey] = { count: 0, sum: 0, min: val, max: val, inRange: 0 };
        }
        const dm = dailyMap[dateKey];
        dm.count += 1;
        dm.sum += val;
        if (val < dm.min) dm.min = val;
        if (val > dm.max) dm.max = val;
        if (isInTargetRange(val, ctx)) dm.inRange += 1;

        const monthKey = dateKey.substring(0, 7);
        if (!monthlyMap[monthKey]) {
          monthlyMap[monthKey] = {
            count: 0, sum: 0, inRange: 0,
            fastSum: 0, fastCnt: 0,
            beforeSum: 0, beforeCnt: 0,
            afterSum: 0, afterCnt: 0
          };
        }
        const mm = monthlyMap[monthKey];
        mm.count += 1;
        mm.sum += val;
        if (isInTargetRange(val, ctx)) mm.inRange += 1;
        if (ctx === 'fasting') { mm.fastSum += val; mm.fastCnt += 1; }
        if (ctx === 'before_meal') { mm.beforeSum += val; mm.beforeCnt += 1; }
        if (ctx === 'after_meal') { mm.afterSum += val; mm.afterCnt += 1; }
      }
    });

    sheet.getRange(1, 1, rows.length, headers.length).setValues(rows);
    sheet.getRange(1, 1, 1, headers.length).setFontWeight('bold');

    // Лист 2: Сводка по дням
    let dailySheet = ss.getSheetByName('Сводка по дням');
    if (!dailySheet) {
      dailySheet = ss.insertSheet('Сводка по дням');
    }
    dailySheet.clearContents();

    const dailyHeaders = ['Дата', 'Измерений', 'Среднее', 'Мин', 'Макс', 'В норме (%)'];
    const dailyRows = [dailyHeaders];

    Object.keys(dailyMap).sort().reverse().forEach(function(dateKey) {
      const dm = dailyMap[dateKey];
      const avg = Math.round((dm.sum / dm.count) * 10) / 10;
      const pct = Math.round((dm.inRange / dm.count) * 100);
      dailyRows.push([dateKey, dm.count, avg, dm.min, dm.max, pct + '%']);
    });

    dailySheet.getRange(1, 1, dailyRows.length, dailyHeaders.length).setValues(dailyRows);
    dailySheet.getRange(1, 1, 1, dailyHeaders.length).setFontWeight('bold');

    // Лист 3: Статистика по месяцам
    let monthSheet = ss.getSheetByName('Статистика по месяцам');
    if (!monthSheet) {
      monthSheet = ss.insertSheet('Статистика по месяцам');
    }
    monthSheet.clearContents();

    const monthHeaders = ['Месяц', 'Измерений', 'Среднее', 'Натощак (ср.)', 'До еды (ср.)', 'После еды (ср.)', 'В норме (%)'];
    const monthRows = [monthHeaders];

    Object.keys(monthlyMap).sort().reverse().forEach(function(mKey) {
      const mm = monthlyMap[mKey];
      const avg = Math.round((mm.sum / mm.count) * 10) / 10;
      const fAvg = mm.fastCnt ? Math.round((mm.fastSum / mm.fastCnt) * 10) / 10 : '-';
      const bAvg = mm.beforeCnt ? Math.round((mm.beforeSum / mm.beforeCnt) * 10) / 10 : '-';
      const aAvg = mm.afterCnt ? Math.round((mm.afterSum / mm.afterCnt) * 10) / 10 : '-';
      const pct = Math.round((mm.inRange / mm.count) * 100);
      monthRows.push([mKey, mm.count, avg, fAvg, bAvg, aAvg, pct + '%']);
    });

    monthSheet.getRange(1, 1, monthRows.length, monthHeaders.length).setValues(monthRows);
    monthSheet.getRange(1, 1, 1, monthHeaders.length).setFontWeight('bold');

    // Лист 4: Инсулин
    let insulinSheet = ss.getSheetByName('Инсулин');
    if (!insulinSheet) {
      insulinSheet = ss.insertSheet('Инсулин');
    }
    insulinSheet.clearContents();

    const insHeaders = ['Дата', 'Время', 'Препарат', 'Доза (ед.)', 'Заметка', 'ID'];
    const insRows = [insHeaders];

    insulinEntries.forEach(function(ent) {
      const units = Number(ent.units !== undefined ? ent.units : ent.value);
      const insName = ent.insulinName || 'Инсулин';
      const note = ent.note ? String(ent.note).trim() : '';
      insRows.push([ent.dateKey || '', ent.timeStr || '', insName, units, note, ent.id || '']);
    });

    insulinSheet.getRange(1, 1, insRows.length, insHeaders.length).setValues(insRows);
    insulinSheet.getRange(1, 1, 1, insHeaders.length).setFontWeight('bold');
  } catch (ignore) {}
}

/**
 * Отправка Push-напоминания ТОЛЬКО главным участникам (role === 'writer') через Webpushr REST API.
 */
function sendPushToWritersOnly(state, title, message) {
  const members = state && state.members ? state.members : {};
  const writers = [];
  Object.keys(members).forEach(function(id) {
    const m = members[id];
    if (m && !m.removed && m.role === 'writer') {
      writers.push(m);
    }
  });
  if (!writers.length) return false;

  let anySent = false;
  writers.forEach(function(w) {
    const payload = {
      title: title,
      message: message,
      target_url: APP_TARGET_URL,
      icon: APP_ICON_URL
    };

    let endpoint = 'https://api.webpushr.com/v1/notification/send/attribute';
    if (w.pushSid && /^\d+$/.test(String(w.pushSid).trim())) {
      endpoint = 'https://api.webpushr.com/v1/notification/send/sid';
      payload.sid = Number(w.pushSid);
    } else {
      payload.attribute = { workerId: w.id };
    }

    const options = {
      method: 'post',
      contentType: 'application/json',
      headers: {
        webpushrKey: WEBPUSHR_KEY,
        webpushrAuthToken: WEBPUSHR_AUTH_TOKEN
      },
      payload: JSON.stringify(payload),
      muteHttpExceptions: true
    };

    try {
      const res = UrlFetchApp.fetch(endpoint, options);
      Logger.log('Webpushr Writer Push (' + res.getResponseCode() + '): ' + res.getContentText());
      if (res.getResponseCode() >= 200 && res.getResponseCode() < 300) {
        anySent = true;
      }
    } catch (ignore) {}
  });
  return anySent;
}

function checkInactivityAndNotifyWriters() {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(10000)) return;

  try {
    const folder = getOrCreateBackupFolder();
    const state = loadStateFromDrive(folder);
    if (!state || !state.entries) return;

    checkGlucoseInactivityReminder_(folder, state);
    checkEveningInsulinReminder(folder, state);
  } finally {
    lock.releaseLock();
  }
}

function checkGlucoseInactivityReminder_(folder, state) {
  let latestEntryTs = 0;
  Object.keys(state.entries).forEach(function(id) {
    const ent = state.entries[id];
    if (!ent || ent.deleted || ent.kind === 'insulin') return;
    const ts = Number(ent.timestamp || 0);
    if (ts > latestEntryTs) latestEntryTs = ts;
  });

  if (!latestEntryTs) return;

  const nowMs = Date.now();
  const reminderHours = (state.settings && Number(state.settings.reminderHours)) || REMINDER_HOURS;
  const elapsedMs = nowMs - latestEntryTs;

  if (elapsedMs < reminderHours * 3600000) {
    return;
  }

  const lastSent = (state.settings && Number(state.settings.lastReminderSentAt)) || 0;
  if (lastSent > latestEntryTs && (nowMs - lastSent) < REMINDER_COOLDOWN_HOURS * 3600000) {
    return;
  }

  const sent = sendPushToWritersOnly(
    state,
    '💜 Вита • Время для заботы',
    'Прошло уже 12 часов с последней отметки. Загляните на минутку и запишите показатель'
  );

  if (sent) {
    if (!state.settings) state.settings = {};
    state.settings.lastReminderSentAt = nowMs;
    state.updatedAt = nowMs;
    saveStateToDrive(folder, state);
  }
}

function checkEveningInsulinReminder(folder, state) {
  const settings = state.settings || {};
  const rem = settings.eveningInsulinReminder;
  if (!rem || rem.enabled === false) return;

  const tz = Session.getScriptTimeZone();
  const now = new Date();
  const todayStr = Utilities.formatDate(now, tz, 'yyyy-MM-dd');
  const nowHHMM = Utilities.formatDate(now, tz, 'HH:mm');
  const targetTime = String(rem.time || '21:00');
  const insulinName = String(rem.insulinName || 'Лантус');

  if (nowHHMM < targetTime) return;
  if (rem.lastSentDate === todayStr) return;

  let hasEveningInsulinToday = false;
  Object.keys(state.entries || {}).forEach(function(id) {
    const ent = state.entries[id];
    if (!ent || ent.deleted || ent.kind !== 'insulin') return;
    if (ent.dateKey !== todayStr) return;
    if ((ent.timeStr && String(ent.timeStr) >= '17:00') || ent.insulinName === insulinName) {
      hasEveningInsulinToday = true;
    }
  });

  if (hasEveningInsulinToday) return;

  const sent = sendPushToWritersOnly(
    state,
    '💉 Вита • Вечерний инсулин',
    'Пора поставить вечерний инсулин (' + insulinName + ') и отметить дозу в дневнике'
  );

  if (sent) {
    if (!state.settings) state.settings = {};
    if (!state.settings.eveningInsulinReminder) {
      state.settings.eveningInsulinReminder = { enabled: true, time: targetTime, insulinName: insulinName, lastSentDate: '' };
    }
    state.settings.eveningInsulinReminder.lastSentDate = todayStr;
    state.updatedAt = Date.now();
    saveStateToDrive(folder, state);
  }
}
