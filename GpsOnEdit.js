// Legacy file.
// Turinio nebeliko, nes helper funkcijos perkeltos į Helpers.gs.

// function getScriptProperty(key) {
//   const value = PropertiesService.getScriptProperties().getProperty(key);

//   if (!value) {
//     throw new Error(`Missing Script Property: ${key}`);
//   }

//   return value;
// }

// function getScriptPropertyValue(key) {
//   return PropertiesService.getScriptProperties().getProperty(key) || '';
// }

// function setScriptProperty(key, value) {
//   PropertiesService.getScriptProperties().setProperty(key, String(value));
// }

// function deleteScriptProperty(key) {
//   PropertiesService.getScriptProperties().deleteProperty(key);
// }

// function getSheetByNameSafe(sheetName) {
//   const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
//   const sheet = spreadsheet.getSheetByName(sheetName);

//   if (!sheet) {
//     throw new Error(`Sheet not found: ${sheetName}`);
//   }

//   return sheet;
// }

// function clearSheetContentBySize(sheet, startRow, totalColumns) {
//   const lastRow = sheet.getLastRow();

//   if (lastRow >= startRow) {
//     sheet
//       .getRange(startRow, 1, lastRow - startRow + 1, totalColumns)
//       .clearContent();
//   }
// }

// function normalizeDateFieldsInRow(row, dateFields) {
//   dateFields.forEach(function(field) {
//     if (
//       Object.prototype.hasOwnProperty.call(row, field) &&
//       typeof row[field] === 'string' &&
//       row[field].includes('T')
//     ) {
//       row[field] = row[field].replace('T', ' ');
//     }
//   });

//   return row;
// }

// function getNestedValueSafe(obj, path) {
//   return path.reduce(function(value, key) {
//     return value && value[key] !== undefined ? value[key] : '';
//   }, obj);
// }

// function setProcessStatus(key, value) {
//   setScriptProperty(key, value);
// }

// function getProcessStatus(key) {
//   return getScriptPropertyValue(key);
// }

// function setProcessTimestamp(key) {
//   setScriptProperty(key, new Date().toISOString());
// }

// function getProcessTimestamp(key) {
//   return getScriptPropertyValue(key);
// }

// function generateRunId(prefix) {
//   return `${prefix}_${new Date().toISOString()}`;
// }