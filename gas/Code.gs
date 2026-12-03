/**
 * AIL Novara Trasporto - Google Apps Script Backend
 *
 * Funzionalità:
 * 1. doGet(e)  -> Restituisce elenco pazienti e viaggi del mese richiesto per l'app PWA.
 * 2. doPost(e) -> Inserisce/modifica/rimuove viaggi o campi "NO Dima" / "Note" con LockService + notifica email.
 * 3. onEditTrigger(e) -> Invia email quando qualcuno modifica manualmente il foglio Google.
 * (Le funzioni Telegram restano nel file separato Telegram.gs)
 */

const RECIPIENT_EMAIL = 'dimaorlov60@gmail.com';
const TIMEZONE = 'Europe/Rome';

const ITALIAN_MONTHS = [
  'Gennaio', 'Febbraio', 'Marzo', 'Aprile', 'Maggio', 'Giugno',
  'Luglio', 'Agosto', 'Settembre', 'Ottobre', 'Novembre', 'Dicembre'
];

function jsonResponse(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function normalizeHeaderKey(str) {
  return String(str || '')
    .replace(/[–—]/g, '-')
    .replace(/\s+/g, ' ')
    .trim()
    .toLowerCase();
}

function getSheetNameFromYearMonth(year, month1To12) {
  const monthIdx = Number(month1To12) - 1;
  const yearShort = String(year).slice(-2);
  if (monthIdx < 0 || monthIdx > 11) return null;
  return `${ITALIAN_MONTHS[monthIdx]} ${yearShort}`;
}

function parseIsoDate(dateStr) {
  const parts = String(dateStr || '').trim().split('-');
  if (parts.length !== 3) return null;
  const year = parseInt(parts[0], 10);
  const month = parseInt(parts[1], 10);
  const day = parseInt(parts[2], 10);
  if (isNaN(year) || isNaN(month) || isNaN(day)) return null;
  return { year, month, day };
}

function analyzeSheetColumns(headers) {
  const patients = [];
  let noDimaCol = -1;
  let noteCol = -1;
  let lastHeaderCol = 2;

  for (let i = 2; i < headers.length; i++) {
    const raw = String(headers[i] || '').trim();
    if (!raw) continue;
    const colNum = i + 1; // 1-based
    lastHeaderCol = colNum;
    const low = raw.toLowerCase();

    if (low === 'no dima') {
      noDimaCol = colNum;
    } else if (low === 'note') {
      noteCol = colNum;
    } else {
      patients.push({
        col: colNum,
        header: raw
      });
    }
  }

  return { patients, noDimaCol, noteCol, lastHeaderCol };
}

function findDayRow(sheet, dayNum) {
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return -1;
  const colB = sheet.getRange(2, 2, lastRow - 1, 1).getDisplayValues();
  for (let i = 0; i < colB.length; i++) {
    if (String(colB[i][0]).trim() === String(dayNum)) {
      return i + 2; // 1-based row
    }
  }
  return -1;
}

function findOrCreatePatientColumn(sheet, targetHeader) {
  const lastCol = Math.max(sheet.getLastColumn(), 2);
  const headers = sheet.getRange(1, 1, 1, lastCol).getDisplayValues()[0];
  const info = analyzeSheetColumns(headers);
  const targetNorm = normalizeHeaderKey(targetHeader);

  for (let i = 0; i < info.patients.length; i++) {
    if (normalizeHeaderKey(info.patients[i].header) === targetNorm) {
      return info.patients[i].col;
    }
  }

  // Insert new patient column before NO Dima / Note so service columns stay on the right
  let insertBeforeCol = -1;
  if (info.noDimaCol > 0 && info.noteCol > 0) {
    insertBeforeCol = Math.min(info.noDimaCol, info.noteCol);
  } else if (info.noDimaCol > 0) {
    insertBeforeCol = info.noDimaCol;
  } else if (info.noteCol > 0) {
    insertBeforeCol = info.noteCol;
  }

  let newCol;
  if (insertBeforeCol > 0) {
    sheet.insertColumnBefore(insertBeforeCol);
    newCol = insertBeforeCol;
  } else {
    newCol = info.lastHeaderCol + 1;
  }

  const headerCell = sheet.getRange(1, newCol);
  headerCell.setValue(targetHeader.trim());

  // Copy visual style from adjacent patient header if available
  if (newCol > 3) {
    sheet.getRange(1, newCol - 1).copyFormatToRange(sheet, newCol, newCol, 1, 1);
  }
  return newCol;
}

/**
 * GET endpoint: returns patients and trips for a given month (year & month params)
 */
function doGet(e) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const params = (e && e.parameter) ? e.parameter : {};

    const nowRome = new Date();
    const year = parseInt(params.year || Utilities.formatDate(nowRome, TIMEZONE, 'yyyy'), 10);
    const month = parseInt(params.month || Utilities.formatDate(nowRome, TIMEZONE, 'M'), 10);

    const sheetName = getSheetNameFromYearMonth(year, month);
    const sheet = sheetName ? ss.getSheetByName(sheetName) : null;

    if (!sheet) {
      return jsonResponse({
        ok: false,
        error: `Foglio "${sheetName}" non trovato`,
        sheetName: sheetName,
        sheetUrl: ss.getUrl(),
        patients: [],
        days: []
      });
    }

    const lastRow = sheet.getLastRow();
    const lastCol = Math.max(sheet.getLastColumn(), 2);
    if (lastRow < 2) {
      return jsonResponse({
        ok: true,
        sheetName: sheetName,
        sheetUrl: `${ss.getUrl()}#gid=${sheet.getSheetId()}`,
        patients: [],
        days: []
      });
    }

    const values = sheet.getRange(1, 1, lastRow, lastCol).getDisplayValues();
    const headers = values[0];
    const colInfo = analyzeSheetColumns(headers);
    const days = [];

    for (let r = 1; r < values.length; r++) {
      const rowArr = values[r];
      const dayStr = String(rowArr[1] || '').trim();
      const dayNum = parseInt(dayStr, 10);
      if (isNaN(dayNum)) continue;

      const trips = [];
      for (let p = 0; p < colInfo.patients.length; p++) {
        const patient = colInfo.patients[p];
        const cellVal = String(rowArr[patient.col - 1] || '').trim();
        if (cellVal) {
          trips.push({
            col: patient.col,
            patient: patient.header,
            value: cellVal
          });
        }
      }

      days.push({
        day: dayNum,
        weekday: String(rowArr[0] || '').trim(),
        row: r + 1,
        noDima: colInfo.noDimaCol > 0 ? String(rowArr[colInfo.noDimaCol - 1] || '').trim() : '',
        note: colInfo.noteCol > 0 ? String(rowArr[colInfo.noteCol - 1] || '').trim() : '',
        trips: trips
      });
    }

    return jsonResponse({
      ok: true,
      year: year,
      month: month,
      sheetName: sheetName,
      sheetUrl: `${ss.getUrl()}#gid=${sheet.getSheetId()}`,
      hasNoDima: colInfo.noDimaCol > 0,
      hasNote: colInfo.noteCol > 0,
      patients: colInfo.patients,
      days: days
    });
  } catch (err) {
    return jsonResponse({ ok: false, error: err.message });
  }
}

/**
 * POST endpoint: inserts/updates/clears trips or day metadata (NO Dima / Note)
 */
function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(15000);
    const rawBody = (e && e.postData && e.postData.contents) ? e.postData.contents : '{}';
    const data = JSON.parse(rawBody);
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const action = data.action || 'upsertTrips';

    if (action === 'updateDayMeta') {
      const parsed = parseIsoDate(data.date);
      if (!parsed) return jsonResponse({ ok: false, error: 'Data non valida' });

      const sheetName = getSheetNameFromYearMonth(parsed.year, parsed.month);
      const sheet = ss.getSheetByName(sheetName);
      if (!sheet) return jsonResponse({ ok: false, error: `Foglio "${sheetName}" non trovato` });

      const row = findDayRow(sheet, parsed.day);
      if (row < 2) return jsonResponse({ ok: false, error: `Giorno ${parsed.day} non trovato` });

      const lastCol = Math.max(sheet.getLastColumn(), 2);
      const headers = sheet.getRange(1, 1, 1, lastCol).getDisplayValues()[0];
      const info = analyzeSheetColumns(headers);

      if (data.noDima !== undefined && info.noDimaCol > 0) {
        const rangeNoDima = sheet.getRange(row, info.noDimaCol);
        const oldVal = rangeNoDima.getDisplayValue();
        const newVal = String(data.noDima || '').trim();
        if (oldVal !== newVal) {
          rangeNoDima.setValue(newVal);
          notifyEmailChange(ss, sheet, row, info.noDimaCol, oldVal, newVal, 'App AIL Trasporto');
        }
      }

      if (data.note !== undefined && info.noteCol > 0) {
        const rangeNote = sheet.getRange(row, info.noteCol);
        const oldVal = rangeNote.getDisplayValue();
        const newVal = String(data.note || '').trim();
        if (oldVal !== newVal) {
          rangeNote.setValue(newVal);
          notifyEmailChange(ss, sheet, row, info.noteCol, oldVal, newVal, 'App AIL Trasporto');
        }
      }

      return jsonResponse({ ok: true });
    }

    // Build patient header either from existing patient selection or new patient inputs
    let patientHeader = String(data.patientHeader || '').trim();
    if (!patientHeader) {
      const cognome = String(data.cognome || '').trim();
      const citta = String(data.citta || '').trim();
      const fixedNote = String(data.fixedNote || '').trim();
      if (!cognome) return jsonResponse({ ok: false, error: 'Paziente mancante' });
      patientHeader = citta ? `${cognome} - ${citta}` : cognome;
      if (fixedNote) patientHeader += ` (${fixedNote})`;
    }

    const trips = Array.isArray(data.trips) && data.trips.length > 0
      ? data.trips
      : [{ date: data.date, value: data.value || data.time || '', mode: data.mode || 'append' }];

    const results = [];

    for (let i = 0; i < trips.length; i++) {
      const trip = trips[i];
      const parsed = parseIsoDate(trip.date);
      if (!parsed) continue;

      const sheetName = getSheetNameFromYearMonth(parsed.year, parsed.month);
      const sheet = ss.getSheetByName(sheetName);
      if (!sheet) {
        return jsonResponse({ ok: false, error: `Foglio "${sheetName}" non trovato` });
      }

      const row = findDayRow(sheet, parsed.day);
      if (row < 2) {
        return jsonResponse({ ok: false, error: `Giorno ${parsed.day} non trovato in "${sheetName}"` });
      }

      const col = findOrCreatePatientColumn(sheet, patientHeader);
      const cellRange = sheet.getRange(row, col);
      const oldRaw = cellRange.getDisplayValue().trim();
      const incoming = String(trip.value || '').trim();
      const mode = trip.mode || 'append';

      let finalValue = incoming;
      if (mode === 'append' && oldRaw && incoming) {
        finalValue = oldRaw === incoming ? oldRaw : `${oldRaw} / ${incoming}`;
      }

      if (oldRaw !== finalValue) {
        cellRange.setValue(finalValue);
        notifyEmailChange(ss, sheet, row, col, oldRaw, finalValue, 'App AIL Trasporto');
      }

      results.push({ sheetName, row, col, value: finalValue });
    }

    return jsonResponse({ ok: true, patientHeader, results });
  } catch (err) {
    return jsonResponse({ ok: false, error: err.message });
  } finally {
    lock.releaseLock();
  }
}

/* ======================== EMAIL NOTIFICATIONS ======================== */

function formatSheetValue(val) {
  if (val === undefined || val === null || val === '') {
    return '(vuoto / nessuna nota)';
  }
  const strVal = String(val).replace(',', '.');
  const num = Number(strVal);
  if (!isNaN(num) && num > 0 && num < 1 && strVal.indexOf('.') !== -1) {
    const totalMinutes = Math.round(num * 24 * 60);
    const hours = Math.floor(totalMinutes / 60);
    const minutes = totalMinutes % 60;
    return (hours < 10 ? '0' + hours : hours) + ':' + (minutes < 10 ? '0' + minutes : minutes);
  }
  return String(val);
}

function getUkrainianTripDate(sheetName, dayLetter, dayNumberStr, sheet, row) {
  const daysUa = ['Неділя', 'Понеділок', 'Вівторок', 'Середа', 'Четвер', "П'ятниця", 'Субота'];
  const monthsIt = {
    gennaio: 0, febbraio: 1, marzo: 2, aprile: 3,
    maggio: 4, giugno: 5, luglio: 6, agosto: 7,
    settembre: 8, ottobre: 9, novembre: 10, dicembre: 11
  };

  const dayNum = parseInt(dayNumberStr, 10);
  const parts = sheetName.toLowerCase().trim().split(/\s+/);

  if (parts.length >= 2 && Object.prototype.hasOwnProperty.call(monthsIt, parts[0]) && !isNaN(dayNum)) {
    let year = parseInt(parts[1], 10);
    if (year < 100) year += 2000;
    const dateObj = new Date(year, monthsIt[parts[0]], dayNum);
    return `${daysUa[dateObj.getDay()]}, ${dayNum} число`;
  }

  const letter = String(dayLetter || '').toUpperCase();
  let dayName = '';
  if (letter === 'L') dayName = 'Понеділок';
  else if (letter === 'G') dayName = 'Четвер';
  else if (letter === 'V') dayName = "П'ятниця";
  else if (letter === 'S') dayName = 'Субота';
  else if (letter === 'D') dayName = 'Неділя';
  else if (letter === 'M') {
    const prevLetter = row > 2 ? sheet.getRange(row - 1, 1).getDisplayValue().trim().toUpperCase() : '';
    dayName = prevLetter === 'M' ? 'Середа' : 'Вівторок';
  }

  if (dayName && dayNumberStr) return `${dayName}, ${dayNumberStr} число`;
  if (dayName) return dayName;
  if (dayNumberStr) return `${dayNumberStr} число`;
  return 'Не вказано';
}

function notifyEmailChange(ss, sheet, row, col, oldValueRaw, newValueRaw, who) {
  const sheetName = sheet.getName();
  const cellRange = sheet.getRange(row, col);
  const cell = cellRange.getA1Notation();

  const dayOfWeek = row > 1 ? sheet.getRange(row, 1).getDisplayValue().trim() : '';
  const dayNumber = row > 1 ? sheet.getRange(row, 2).getDisplayValue().trim() : '';
  const tripDay = row > 1 ? getUkrainianTripDate(sheetName, dayOfWeek, dayNumber, sheet, row) : 'Не вказано';

  const headerTitle = sheet.getRange(1, col).getDisplayValue().trim();
  const fieldLabel = (row > 1 && headerTitle !== '')
    ? `${headerTitle} (комірка ${cell})`
    : `Комірка ${cell}`;

  const oldValue = formatSheetValue(oldValueRaw);
  const newValue = formatSheetValue(newValueRaw);
  if (oldValue === newValue) return;

  const timestamp = Utilities.formatDate(new Date(), TIMEZONE, 'dd.MM.yyyy HH:mm:ss');
  const docUrl = `${ss.getUrl()}#gid=${sheet.getSheetId()}&range=${cell}`;

  const subjectTitle = (row > 1 && headerTitle !== '') ? headerTitle : cell;
  const subjectDay = tripDay !== 'Не вказано' ? ` | ${tripDay}` : '';
  const subject = `Зміна в розкладі AIL (${sheetName}${subjectDay} | ${subjectTitle})`;

  const body =
    `Зафіксовано зміну у файлі «${ss.getName()}»:\n\n` +
    `📅 Коли змінили (Італія): ${timestamp}\n` +
    `👤 Хто змінив: ${who}\n` +
    `📄 Місяць (вкладка): ${sheetName}\n` +
    `🗓️ День поїздки: ${tripDay}\n` +
    `📌 Пацієнт / Поле: ${fieldLabel}\n` +
    `➖ Було: ${oldValue}\n` +
    `➕ Стало: ${newValue}\n\n` +
    `🔗 Перейти одразу до цієї комірки:\n${docUrl}`;

  MailApp.sendEmail(RECIPIENT_EMAIL, subject, body);
}

function onEditTrigger(e) {
  if (!e || !e.range || !e.source) return;
  const sheet = e.source.getActiveSheet();
  const range = e.range;
  const oldVal = e.oldValue;
  const newVal = e.value !== undefined ? e.value : range.getDisplayValue();
  const userEmail = e.user ? e.user.getEmail() : '';
  const who = userEmail || 'Невідомий користувач (доступ за посиланням або без авторизації)';
  notifyEmailChange(e.source, sheet, range.getRow(), range.getColumn(), oldVal, newVal, who);
}
