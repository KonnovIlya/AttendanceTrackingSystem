function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('Добавить')
    .addItem('Новая репетиция', 'addLesson')
    .addToUi();
}

function setup() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  let journal = ss.getSheetByName('Журнал');
  let rating = ss.getSheetByName('Рейтинг');
  let settings = ss.getSheetByName('Настройки');

  if (!journal) {
    journal = ss.insertSheet('Журнал');
  }

  if (!rating) {
    rating = ss.insertSheet('Рейтинг');
  }

  if (!settings) {
    settings = ss.insertSheet('Настройки');
  }

  journal.clear();
  rating.clear();
  settings.clear();

  journal.getRange('A1').setValue('Имя');

  rating.getRange('A1').setValue('Место');
  rating.getRange('B1').setValue('Имя');
  rating.getRange('C1').setValue('Баллы');
  rating.getRange('D1').setValue('Уровень');

  initializeSettings();

  formatJournal();

  SpreadsheetApp.getUi().alert(
    'Листы Журнал, Рейтинг и Настройки созданы.'
  );
}

function addChild() {
  const sheet =
    SpreadsheetApp.getActiveSpreadsheet()
      .getSheetByName('Журнал');

  const ui = SpreadsheetApp.getUi();

  const result = ui.prompt(
    'Добавить ребёнка',
    'Введите имя:',
    ui.ButtonSet.OK_CANCEL
  );

  if (result.getSelectedButton() !== ui.Button.OK) {
    return;
  }

  const name = result.getResponseText().trim();

  if (!name) {
    return;
  }

  const row = sheet.getLastRow() + 1;

  sheet.getRange(row, 1).setValue(name);

  applyDropdownsForRow(row);
}

function getLastAttendanceColumn(sheet) {
  const maxColumns = sheet.getMaxColumns();
  const headers = sheet
    .getRange(1, 1, 1, maxColumns)
    .getValues()[0];

  let lastAttendanceCol = 0;

  for (let col = 2; col <= maxColumns; col += 2) {
    if (headers[col - 1] !== '') {
      lastAttendanceCol = col;
    }
  }

  return lastAttendanceCol;
}

function addLesson() {
  const sheet = SpreadsheetApp
    .getActiveSpreadsheet()
    .getSheetByName('Журнал');

  const ui = SpreadsheetApp.getUi();

  const result = ui.prompt(
    'Добавить репетицию',
    'Введите дату (например 15.09):',
    ui.ButtonSet.OK_CANCEL
  );

  if (result.getSelectedButton() !== ui.Button.OK) {
    return;
  }

  const date = result.getResponseText().trim();

  if (!date) {
    return;
  }

  const lastAttendanceCol = getLastAttendanceColumn(sheet);
  const attendanceCol = lastAttendanceCol ? lastAttendanceCol + 2 : 2;
  const eventCol = attendanceCol + 1;

  sheet.getRange(1, attendanceCol).setValue(date);
  sheet.getRange(1, eventCol).clearContent();

  applyDropdownsForColumns(attendanceCol, eventCol);
  formatJournal();
}

function applyDropdownsForColumns(
  attendanceCol,
  eventCol
) {
  const sheet =
    SpreadsheetApp.getActiveSpreadsheet()
      .getSheetByName('Журнал');

  const attendanceRule =
    SpreadsheetApp.newDataValidation()
      .requireValueInList(
        [
          'Не пришёл',
          'Опоздал',
          'Не пришёл, предупредил',
          'Опоздал, предупредил',
          'Пришёл'
        ],
        true
      )
      .build();

  const eventRule =
    SpreadsheetApp.newDataValidation()
      .requireValueInList(
        [
          '',
          'Ушёл раньше',
          'Ушёл раньше, предупредил',
          'Не выполнил ДЗ',
          'Выполнил ДЗ плохо',
          'Выполнил ДЗ',
          'Выполнил ДЗ отлично',
          'Бонус'
        ],
        true
      )
      .build();

  const lastRow = sheet.getMaxRows();

  sheet
    .getRange(
      2,
      attendanceCol,
      lastRow - 1
    )
    .setDataValidation(attendanceRule);

  sheet
    .getRange(
      2,
      eventCol,
      lastRow - 1
    )
    .setDataValidation(eventRule);
}

function applyDropdownsForRow(row) {
  const sheet =
    SpreadsheetApp.getActiveSpreadsheet()
      .getSheetByName('Журнал');

  const attendanceRule =
    SpreadsheetApp.newDataValidation()
      .requireValueInList(
        [
          'Не пришёл',
          'Опоздал',
          'Не пришёл, предупредил',
          'Опоздал, предупредил',
          'Пришёл'
        ],
        true
      )
      .build();

  const eventRule =
    SpreadsheetApp.newDataValidation()
      .requireValueInList(
        [
          '',
          'Ушёл раньше',
          'Ушёл раньше, предупредил',
          'Не выполнил ДЗ',
          'Выполнил ДЗ плохо',
          'Выполнил ДЗ',
          'Выполнил ДЗ отлично',
          'Бонус'
        ],
        true
      )
      .build();

  const lastAttendanceCol = getLastAttendanceColumn(sheet);

  for (let col = 2; col <= lastAttendanceCol; col += 2) {
    sheet
      .getRange(row, col)
      .setDataValidation(attendanceRule);

    if (col + 1 <= lastAttendanceCol + 1) {
      sheet
        .getRange(row, col + 1)
        .setDataValidation(eventRule);
    }
  }
}

function formatJournal() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet()
    .getSheetByName('Журнал');

  const lastAttendanceCol = getLastAttendanceColumn(sheet);
  const lastCol = Math.max(lastAttendanceCol + 1, 1);

  sheet.setFrozenRows(1);
  sheet.setFrozenColumns(1);

  sheet.getRange(1, 1, 1, lastCol)
    .setBackground('#1f2937')
    .setFontColor('#ffffff')
    .setFontWeight('bold')
    .setHorizontalAlignment('center');

  sheet.setColumnWidth(1, 220);

  for (let col = 2; col <= lastCol; col += 2) {
    sheet.setColumnWidth(col, 120);

    if (col + 1 <= lastCol) {
      sheet.setColumnWidth(col + 1, 150);
    }
  }

  if (sheet.getMaxRows() > 1) {
    sheet.getRange(
      2,
      1,
      sheet.getMaxRows() - 1,
      1
    )
    .setBackground('#f3f4f6')
    .setFontWeight('bold');
  }
}

function onEdit(e) {
  
  rebuildRating();

  const sheet = e.range.getSheet();

  if (sheet.getName() !== 'Журнал') {
    return;
  }

  const value = e.range.getValue();

  const colors = {

    'Не пришёл': '#ef4444',

    'Не пришёл, предупредил': '#fb923c',

    'Опоздал': '#facc15',

    'Опоздал, предупредил': '#fde68a',

    'Пришёл': '#22c55e',

    'Ушёл раньше': '#fb923c',

    'Ушёл раньше, предупредил': '#fdba74',

    'Не выполнил ДЗ': '#ef4444',

    'Выполнил ДЗ плохо': '#facc15',

    'Выполнил ДЗ': '#4ade80',

    'Выполнил ДЗ отлично': '#16a34a',

    'Бонус': '#a855f7'
  };

  if (colors[value]) {
    e.range
      .setBackground(colors[value])
      .setFontColor('#000000');
  } else {
    e.range
      .setBackground('#ffffff')
      .setFontColor('#000000');
  }
}