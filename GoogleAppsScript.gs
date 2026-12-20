const SHEET_NAME = 'Ответы';

function doGet() {
  return ContentService
    .createTextOutput('Wedding RSVP endpoint is running')
    .setMimeType(ContentService.MimeType.TEXT);
}

function doPost(e) {
  try {
    if (!e || !e.postData || !e.postData.contents) {
      throw new Error('Пустой запрос: не получены данные анкеты.');
    }

    const data = JSON.parse(e.postData.contents);
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    if (!ss) {
      throw new Error('Скрипт не привязан к Google Таблице. Откройте Apps Script через меню «Расширения» нужной таблицы.');
    }

    let sheet = ss.getSheetByName(SHEET_NAME);
    if (!sheet) sheet = ss.insertSheet(SHEET_NAME);

    if (sheet.getLastRow() === 0) {
      sheet.appendRow([
        'Дата ответа', 'Имя и фамилия', 'Ответ', 'Количество сопровождающих',
        '«Коньяк» (шт.)', '«Водка» (шт.)', '«Белое вино» (шт.)',
        '«Красное вино» (шт.)', '«Шампанское» (шт.)', '«Пиво» (шт.)',
        'Вода (шт.)', 'Другие пожелания', 'Подтверждение правил мероприятия'
      ]);
    }

    const drinks = data.drinks || {};
    sheet.appendRow([
      new Date(), data.name || '', data.attendance || '', data.companions || '',
      drinks.cognac || 0, drinks.vodka || 0, drinks.whiteWine || 0,
      drinks.redWine || 0, drinks.champagne || 0, drinks.beer || 0,
      drinks.water || 0, data.otherDrink || '', data.rulesAccepted ? 'Да' : 'Нет'
    ]);

    return ContentService
      .createTextOutput(JSON.stringify({ ok: true }))
      .setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    console.error(err && err.stack ? err.stack : err);
    return ContentService
      .createTextOutput(JSON.stringify({ ok: false, error: String(err) }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}
