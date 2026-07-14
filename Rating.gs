function rebuildRating() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  const journalSheet = ss.getSheetByName('Журнал');
  const ratingSheet = ss.getSheetByName('Рейтинг');

  const scores = getScoresMap();
  const lastRow = journalSheet.getLastRow();
  const lastAttendanceCol = getLastAttendanceColumn(journalSheet);

  const result = [];

  if (lastRow > 1) {
    const data = journalSheet
      .getRange(
        2,
        1,
        lastRow - 1,
        Math.max(lastAttendanceCol + 1, 1)
      )
      .getValues();

    const lessonCount = lastAttendanceCol / 2;

    for (const row of data) {
      const name = row[0];

      if (!name) {
        continue;
      }

      let total = 0;

      for (let col = 1; col < row.length; col++) {
        const value = row[col];

        if (scores[value] === undefined) {
          continue;
        }

        const points = Number(scores[value]);
        const lessonIndex = Math.floor((col - 1) / 2);

        let coefficient = 1;

        if (lessonIndex === lessonCount - 1) {
          coefficient = getParameter(
            'Коэффициент последней репетиции'
          );
        } else if (lessonIndex === lessonCount - 2) {
          coefficient = getParameter(
            'Коэффициент предпоследней репетиции'
          );
        } else if (lessonIndex === lessonCount - 3) {
          coefficient = getParameter(
            'Коэффициент третьей с конца репетиции'
          );
        } else if (lessonIndex === 0) {
          coefficient = getParameter(
            'Коэффициент первой репетиции'
          );
        }

        total += points * coefficient;
      }

      result.push([name, total]);
    }
  }

  result.sort((a, b) => b[1] - a[1]);

  const output = [
    ['Место', 'Имя', 'Баллы', 'Уровень']
  ];

  let previousScore = null;
  let place = 0;

  for (let i = 0; i < result.length; i++) {
    const [name, score] = result[i];

    if (i === 0 || score !== previousScore) {
      place = i + 1;
    }

    output.push([
      place,
      name,
      score,
      getLevel(place, result.length)
    ]);

    previousScore = score;
  }

  ratingSheet.clear();

  ratingSheet
    .getRange(1, 1, output.length, 4)
    .setValues(output);

  formatRatingSheet();
}

function getScoresMap() {

  const sheet = SpreadsheetApp
    .getActiveSpreadsheet()
    .getSheetByName('Настройки');

  const map = {};

  const attendance =
    sheet.getRange('A2:B100')
      .getValues();

  const events =
    sheet.getRange('D2:E100')
      .getValues();

  attendance.forEach(row => {
    if (row[0] !== '') {
      map[row[0]] = Number(row[1]);
    }
  });

  events.forEach(row => {
    if (row[0] !== '') {
      map[row[0]] = Number(row[1]);
    }
  });

  return map;
}

function formatRatingSheet() {

  const sheet = SpreadsheetApp
    .getActiveSpreadsheet()
    .getSheetByName('Рейтинг');

  const lastRow = sheet.getLastRow();

  sheet.setFrozenRows(1);

  sheet.getRange(1, 1, 1, 4)
    .setBackground('#1f2937')
    .setFontColor('#ffffff')
    .setFontWeight('bold');

  sheet.setColumnWidth(1, 80);
  sheet.setColumnWidth(2, 220);
  sheet.setColumnWidth(3, 100);
  sheet.setColumnWidth(4, 140);

  if (lastRow > 1) {
    sheet.getRange(2, 1, lastRow - 1, 4)
      .setBorder(
        true,
        true,
        true,
        true,
        true,
        true
      );
  }
}

function getParameter(parameterName) {

  const sheet = SpreadsheetApp
    .getActiveSpreadsheet()
    .getSheetByName('Настройки');

  const data = sheet
    .getRange('G2:H100')
    .getValues();

  for (const row of data) {

    if (row[0] === parameterName) {
      return Number(row[1]);
    }
  }

  return 1;
}

function getLevel(position, totalPeople) {

  const percent =
    position / totalPeople;

  if (percent <= 0.10) {
    return 'Легенда';
  }

  if (percent <= 0.25) {
    return 'Мастер';
  }

  if (percent <= 0.50) {
    return 'Активист';
  }

  if (percent <= 0.75) {
    return 'Участник';
  }

  return 'Новичок';
}