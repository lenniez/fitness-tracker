const SHEET_NAME = 'Tracker';

function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('Fitness & Vitamin Tracker')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function getData() {
  const sheet = getSheet();
  const lastRow = sheet.getLastRow();
  if (lastRow === 0) return {};

  const data = sheet.getRange(1, 1, lastRow, 6).getValues();
  const result = {};

  for (const row of data) {
    const date = row[0];
    if (date) {
      result[String(date)] = {
        workout: row[1] || 'none',
        vitaminD: row[2] === true,
        biotin:   row[3] === true,
        calcium:  row[4] === true,
        zyrtec:   row[5] === true,
      };
    }
  }

  return result;
}

function saveDay(dateStr, dayData) {
  const sheet = getSheet();
  const lastRow = sheet.getLastRow();
  let rowIndex = -1;

  if (lastRow > 0) {
    const dates = sheet.getRange(1, 1, lastRow, 1).getValues();
    for (let i = 0; i < dates.length; i++) {
      if (String(dates[i][0]) === dateStr) {
        rowIndex = i + 1;
        break;
      }
    }
  }

  const rowData = [
    dateStr,
    dayData.workout,
    dayData.vitaminD,
    dayData.biotin,
    dayData.calcium,
    dayData.zyrtec,
  ];

  if (rowIndex === -1) {
    sheet.appendRow(rowData);
  } else {
    sheet.getRange(rowIndex, 1, 1, 6).setValues([rowData]);
  }

  return true;
}

function getSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  return ss.getSheetByName(SHEET_NAME) || ss.insertSheet(SHEET_NAME);
}
