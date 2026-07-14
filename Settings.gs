function initializeSettings() {

  const sheet = SpreadsheetApp.getActiveSpreadsheet()
    .getSheetByName('Настройки');

  sheet.clear();

  sheet.setColumnWidth(1, 260);
  sheet.setColumnWidth(2, 90);

  sheet.setColumnWidth(4, 260);
  sheet.setColumnWidth(5, 90);

  sheet.setColumnWidth(7, 320);
  sheet.setColumnWidth(8, 120);

  sheet.getRange('A1:B1').setValues([
    ['Статус посещения', 'Баллы']
  ]);

  sheet.getRange('A2:B6').setValues([
    ['Не пришёл', -5],
    ['Опоздал', 2],
    ['Не пришёл, предупредил', 0],
    ['Опоздал, предупредил', 1],
    ['Пришёл', 5]
  ]);

  sheet.getRange('D1:E1').setValues([
    ['Дополнительное событие', 'Баллы']
  ]);

  sheet.getRange('D2:E8').setValues([
    ['Ушёл раньше', -1],
    ['Ушёл раньше, предупредил', 0],
    ['Не выполнил ДЗ', -2],
    ['Выполнил ДЗ плохо', 1],
    ['Выполнил ДЗ', 2],
    ['Выполнил ДЗ отлично', 4],
    ['Бонус', 5]
  ]);

  sheet.getRange('G1:H1').setValues([
    ['Параметр', 'Значение']
  ]);

  sheet.getRange('G2:H5').setValues([
    ['Коэффициент первой репетиции', 1.3],
    ['Коэффициент последней репетиции', 2],
    ['Коэффициент предпоследней репетиции', 1.7],
    ['Коэффициент третьей с конца репетиции', 1.5]
  ]);

  formatSettingsSheet();
}

function formatSettingsSheet() {

  const sheet = SpreadsheetApp.getActiveSpreadsheet()
    .getSheetByName('Настройки');

  sheet.setFrozenRows(1);

  sheet.getRange('A1:H1')
    .setBackground('#1f2937')
    .setFontColor('#ffffff')
    .setFontWeight('bold')
    .setHorizontalAlignment('center');

  sheet.getRange('A2:A6')
    .setBackground('#f3f4f6');

  sheet.getRange('D2:D8')
    .setBackground('#f3f4f6');

  sheet.getRange('G2:G5')
    .setBackground('#f3f4f6');

  sheet.getRange('B2:B6')
    .setHorizontalAlignment('center');

  sheet.getRange('E2:E8')
    .setHorizontalAlignment('center');

  sheet.getRange('H2:H5')
    .setHorizontalAlignment('center');

  sheet.getRange('A1:H20').setBorder(
    true,
    true,
    true,
    true,
    true,
    true,
    '#d1d5db',
    SpreadsheetApp.BorderStyle.SOLID
  );
}