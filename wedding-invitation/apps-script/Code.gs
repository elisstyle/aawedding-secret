const SPREADSHEET_ID = '1airICBgAlAQjxlxSpO5A4E4uJm3gDgQdVzl6bxCdPIY';
const SHEET_NAME = 'Ответы';
const HEADERS = [
  'Дата отправки', 'Имя', 'Фамилия', 'Основное торжество',
  'AFTERPARTY с ночёвкой', 'Автомобиль', 'Имена пассажиров',
  'Напитки', 'Комментарий', 'Токен редактирования'
];

// Запусти один раз вручную из редактора Apps Script.
function setupSheet() {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  let sheet = ss.getSheetByName(SHEET_NAME);
  if (!sheet) sheet = ss.insertSheet(SHEET_NAME);
  sheet.getRange(1, 1, 1, HEADERS.length).setValues([HEADERS]);
  sheet.setFrozenRows(1);
  sheet.getRange(1, 1, 1, HEADERS.length).setFontWeight('bold');
  if (!sheet.isColumnHiddenByUser(10)) sheet.hideColumns(10);
  return ss.getUrl();
}

function doGet() {
  return jsonResponse({ success: true, message: 'Анкета Александра и Алисы работает' });
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(15000);
    if (!e || !e.postData || !e.postData.contents) throw new Error('Пустой запрос');
    const data = JSON.parse(e.postData.contents);
    if (clean(data.action) !== 'save') throw new Error('Неизвестное действие');

    const firstName = clean(data.firstName);
    const lastName = clean(data.lastName);
    const attendance = clean(data.attendance);
    const attending = attendance.startsWith('Да');
    const afterparty = attending ? clean(data.afterparty) : '';
    const car = attending && isYes(data.car) ? 'Да' : 'Нет';
    const passengers = attending && car === 'Да' ? clean(data.passengers) : '';
    const drinks = attending
      ? (Array.isArray(data.drinks) ? data.drinks.map(clean).filter(Boolean).join(', ') : clean(data.drinks))
      : '';
    const comment = clean(data.comment);
    const token = clean(data.editToken);

    if (!firstName || !lastName || !attendance || !token) throw new Error('Не заполнены обязательные поля');
    if (attending && !afterparty) throw new Error('Не указан ответ по AFTERPARTY');
    if (attending && car === 'Да' && !passengers) throw new Error('Укажите имена пассажиров');

    const sheet = SpreadsheetApp.openById(SPREADSHEET_ID).getSheetByName(SHEET_NAME);
    if (!sheet) throw new Error('Лист «Ответы» не найден. Сначала запустите setupSheet().');
    const lastRow = sheet.getLastRow();
    let targetRow = 0;
    if (lastRow > 1) {
      const tokens = sheet.getRange(2, 10, lastRow - 1, 1).getValues().flat();
      const index = tokens.findIndex(value => String(value) === token);
      if (index >= 0) targetRow = index + 2;
    }
    const values = [new Date(), firstName, lastName, attendance, afterparty, car, passengers, drinks, comment, token];
    if (targetRow) sheet.getRange(targetRow, 1, 1, HEADERS.length).setValues([values]);
    else sheet.appendRow(values);
    return jsonResponse({ success: true, message: 'Ответ сохранён' });
  } catch (error) {
    return jsonResponse({ success: false, error: String(error && error.message || error) });
  } finally {
    if (lock.hasLock()) lock.releaseLock();
  }
}

function clean(value) {
  return value === null || value === undefined ? '' : String(value).trim().slice(0, 3000);
}
function isYes(value) { return /^(да|yes)/i.test(clean(value)); }
function jsonResponse(data) {
  return ContentService.createTextOutput(JSON.stringify(data)).setMimeType(ContentService.MimeType.JSON);
}
