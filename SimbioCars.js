function buildSimbiotechaCarsLastDataUrl() {
  const config = getSimbiotechaConfig();
  const cleanBaseUrl = config.baseUrl.replace(/\/+$/, '');
  const carsBaseUrl = cleanBaseUrl.replace(/\/auth$/, '/cars');
  return `${carsBaseUrl}/${config.userCode}/lastData/all`;
}

function fetchSimbiotechaCarsLastData() {
  const authToken = fetchSimbiotechaAuthToken();
  const url = buildSimbiotechaCarsLastDataUrl();

  const options = {
    method: 'post',
    muteHttpExceptions: true,
    headers: {
      Authorization: authToken
    }
  };

  const response = UrlFetchApp.fetch(url, options);
  const responseCode = response.getResponseCode();
  const contentText = response.getContentText();

  Logger.log(`Simbiotecha cars response code: ${responseCode}`);

  if (responseCode < 200 || responseCode >= 300) {
    throw new Error(`Simbiotecha cars request failed. HTTP ${responseCode}. Body: ${contentText}`);
  }

  let jsonData;
  try {
    jsonData = JSON.parse(contentText);
  } catch (error) {
    throw new Error(`Failed to parse Simbiotecha cars response as JSON. ${error.message}`);
  }

  if (!Array.isArray(jsonData)) {
    throw new Error('Simbiotecha cars response is not an array.');
  }

  return jsonData;
}

function getCurrentSimbioDataCarsActiveSource() {
  const settingsSheet = getSheetByNameSafe(CONFIG.SHEETS.SYSTEM_SETTINGS);

  const keyValue = settingsSheet
    .getRange(CONFIG.SETTINGS.SIMBIO_DATA_CARS_LIST_SOURCE_KEY_CELL)
    .getValue();

  const activeSource = settingsSheet
    .getRange(CONFIG.SETTINGS.SIMBIO_DATA_CARS_LIST_SOURCE_CELL)
    .getValue();

  if (keyValue !== CONFIG.SETTINGS.SIMBIO_DATA_CARS_LIST_SOURCE_KEY) {
    throw new Error(
      `System_Settings!${CONFIG.SETTINGS.SIMBIO_DATA_CARS_LIST_SOURCE_KEY_CELL} must be "${CONFIG.SETTINGS.SIMBIO_DATA_CARS_LIST_SOURCE_KEY}"`
    );
  }

  if (
    activeSource !== CONFIG.SIMBIO_DATA_CARS.SOURCE_A &&
    activeSource !== CONFIG.SIMBIO_DATA_CARS.SOURCE_B
  ) {
    throw new Error('System_Settings Simbio data cars source must be "A" or "B".');
  }

  return activeSource;
}

function getInactiveSimbioDataCarsSource(activeSource) {
  return activeSource === CONFIG.SIMBIO_DATA_CARS.SOURCE_A
    ? CONFIG.SIMBIO_DATA_CARS.SOURCE_B
    : CONFIG.SIMBIO_DATA_CARS.SOURCE_A;
}

function getSimbioDataCarsStagingSheetNameBySource(source) {
  if (source === CONFIG.SIMBIO_DATA_CARS.SOURCE_A) {
    return CONFIG.SHEETS.SIMBIO_DATA_CARS_STAGING_A;
  }

  if (source === CONFIG.SIMBIO_DATA_CARS.SOURCE_B) {
    return CONFIG.SHEETS.SIMBIO_DATA_CARS_STAGING_B;
  }

  throw new Error(`Unknown Simbio data cars source: ${source}`);
}

function prepareSimbioDataCarsForSheet(data) {
  if (!data || !data.length) {
    throw new Error('Simbiotecha cars returned empty data array.');
  }

  const headers = CONFIG.SIMBIO_DATA_CARS.STAGING_HEADERS.slice();

  const rows = data.map(function(item) {
    return [
      item.hwid || '',
      item.time || '',
      item.licence || ''
    ];
  });

  return {
    headers: headers,
    rows: rows
  };
}

function validatePreparedSimbioDataCars(prepared) {
  if (!prepared || !prepared.headers || !prepared.rows) {
    throw new Error('Prepared Simbio data cars is invalid.');
  }

  if (prepared.headers.length !== CONFIG.SIMBIO_DATA_CARS.TOTAL_COLUMNS) {
    throw new Error('Simbio data cars headers columns count is invalid.');
  }

  if (!prepared.rows.length) {
    throw new Error('Simbio data cars rows array is empty.');
  }

  const hasAtLeastOneValidRow = prepared.rows.some(function(row) {
    return row[0] || row[1] || row[2];
  });

  if (!hasAtLeastOneValidRow) {
    throw new Error('Prepared Simbio data cars has no valid rows.');
  }

  return true;
}

function writeSimbioDataCarsToSpecificStaging(sheetName, headers, rows) {
  const sheet = getSheetByNameSafe(sheetName);
  const startRow = CONFIG.SIMBIO_DATA_CARS.START_ROW;
  const totalColumns = CONFIG.SIMBIO_DATA_CARS.TOTAL_COLUMNS;

  const newDataRowCount = rows.length;
  const requiredTotalRows = startRow + newDataRowCount;
  const currentLastRow = Math.max(sheet.getLastRow(), 1);

  Logger.log(`Writing Simbio data cars header to ${sheetName}`);
  sheet.getRange(startRow, 1, 1, totalColumns).setValues([headers]);

  if (newDataRowCount > 0) {
    Logger.log(`Writing ${newDataRowCount} Simbio data cars rows to ${sheetName}`);
    sheet.getRange(startRow + 1, 1, newDataRowCount, totalColumns).setValues(rows);
  }

  if (currentLastRow > requiredTotalRows) {
    const extraRowsCount = currentLastRow - requiredTotalRows;

    Logger.log(`Clearing ${extraRowsCount} extra Simbio data cars rows in ${sheetName}`);
    sheet.getRange(requiredTotalRows + 1, 1, extraRowsCount, totalColumns).clearContent();
  }

  Logger.log(`Finished writing Simbio data cars to ${sheetName}`);
}

function switchSimbioDataCarsActiveSource(newSource) {
  const settingsSheet = getSheetByNameSafe(CONFIG.SHEETS.SYSTEM_SETTINGS);

  settingsSheet
    .getRange(CONFIG.SETTINGS.SIMBIO_DATA_CARS_LIST_SOURCE_CELL)
    .setValue(newSource);
}

function importSimbioDataCarsToInactiveStagingAndSwitch() {
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);

  const start = new Date();

  try {
    const activeSource = getCurrentSimbioDataCarsActiveSource();
    const inactiveSource = getInactiveSimbioDataCarsSource(activeSource);
    const inactiveSheetName = getSimbioDataCarsStagingSheetNameBySource(inactiveSource);

    Logger.log(`Current active Simbio data cars source: ${activeSource}`);
    Logger.log(`Importing Simbio data cars to inactive source: ${inactiveSource}`);

    const data = fetchSimbiotechaCarsLastData();
    const prepared = prepareSimbioDataCarsForSheet(data);

    validatePreparedSimbioDataCars(prepared);
    writeSimbioDataCarsToSpecificStaging(inactiveSheetName, prepared.headers, prepared.rows);

    switchSimbioDataCarsActiveSource(inactiveSource);

    const durationSec = ((new Date()) - start) / 1000;
    Logger.log(
      `Simbio data cars import and switch successful. Active source changed from ${activeSource} to ${inactiveSource}. Rows: ${prepared.rows.length}. Duration: ${durationSec}s`
    );

    return true;
  } catch (error) {
    Logger.log(`Simbio data cars import and switch failed: ${error.message}`);
    throw error;
  } finally {
    lock.releaseLock();
  }
}