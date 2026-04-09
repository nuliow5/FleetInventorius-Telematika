function getSimbiotechaConfig() {
  return {
    baseUrl: getScriptProperty(CONFIG.PROPERTIES.SIMBIOTECHA_BASE_URL),
    userCode: getScriptProperty(CONFIG.PROPERTIES.SIMBIOTECHA_USER_CODE),
    authBodyRaw: getScriptProperty(CONFIG.PROPERTIES.SIMBIOTECHA_AUTH)
  };
}

function buildSimbiotechaAuthUrl() {
  const config = getSimbiotechaConfig();
  const cleanBaseUrl = config.baseUrl.replace(/\/+$/, '');
  return `${cleanBaseUrl}/${config.userCode}/authenticate/`;
}

function buildSimbiotechaCarListUrl() {
  const config = getSimbiotechaConfig();
  const cleanBaseUrl = config.baseUrl.replace(/\/+$/, '');
  const carsBaseUrl = cleanBaseUrl.replace(/\/auth$/, '/cars');
  return `${carsBaseUrl}/${config.userCode}/carlist/`;
}

function fetchSimbiotechaAuthToken() {
  const config = getSimbiotechaConfig();
  const url = buildSimbiotechaAuthUrl();

  const payload = {
    Authentication: config.authBodyRaw
  };

  const options = {
    method: 'post',
    contentType: 'application/json',
    payload: JSON.stringify(payload),
    muteHttpExceptions: true
  };

  const response = UrlFetchApp.fetch(url, options);
  const responseCode = response.getResponseCode();
  const contentText = response.getContentText();

  Logger.log(`Simbiotecha auth response code: ${responseCode}`);

  if (responseCode < 200 || responseCode >= 300) {
    throw new Error(`Simbiotecha auth failed. HTTP ${responseCode}. Body: ${contentText}`);
  }

  let jsonData;
  try {
    jsonData = JSON.parse(contentText);
  } catch (error) {
    throw new Error(`Failed to parse Simbiotecha auth response as JSON. ${error.message}`);
  }

  if (!jsonData || !jsonData.Authentication) {
    throw new Error('Simbiotecha auth response does not contain Authentication token.');
  }

  return jsonData.Authentication;
}

function fetchSimbiotechaCarList() {
  const authToken = fetchSimbiotechaAuthToken();
  const url = buildSimbiotechaCarListUrl();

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

  Logger.log(`Simbiotecha carlist response code: ${responseCode}`);

  if (responseCode < 200 || responseCode >= 300) {
    throw new Error(`Simbiotecha carlist request failed. HTTP ${responseCode}. Body: ${contentText}`);
  }

  let jsonData;
  try {
    jsonData = JSON.parse(contentText);
  } catch (error) {
    throw new Error(`Failed to parse Simbiotecha carlist response as JSON. ${error.message}`);
  }

  if (!Array.isArray(jsonData)) {
    throw new Error('Simbiotecha carlist response is not an array.');
  }

  return jsonData;
}

function getCurrentSimbioCarListActiveSource() {
  const settingsSheet = getSheetByNameSafe(CONFIG.SHEETS.SYSTEM_SETTINGS);

  const keyValue = settingsSheet
    .getRange(CONFIG.SETTINGS.SIMBIO_CAR_LIST_SOURCE_KEY_CELL)
    .getValue();

  const activeSource = settingsSheet
    .getRange(CONFIG.SETTINGS.SIMBIO_CAR_LIST_SOURCE_CELL)
    .getValue();

  if (keyValue !== CONFIG.SETTINGS.SIMBIO_CAR_LIST_SOURCE_KEY) {
    throw new Error(
      `System_Settings!${CONFIG.SETTINGS.SIMBIO_CAR_LIST_SOURCE_KEY_CELL} must be "${CONFIG.SETTINGS.SIMBIO_CAR_LIST_SOURCE_KEY}"`
    );
  }

  if (
    activeSource !== CONFIG.SIMBIO_CAR_LIST.SOURCE_A &&
    activeSource !== CONFIG.SIMBIO_CAR_LIST.SOURCE_B
  ) {
    throw new Error('System_Settings Simbio car list source must be "A" or "B".');
  }

  return activeSource;
}

function getInactiveSimbioCarListSource(activeSource) {
  return activeSource === CONFIG.SIMBIO_CAR_LIST.SOURCE_A
    ? CONFIG.SIMBIO_CAR_LIST.SOURCE_B
    : CONFIG.SIMBIO_CAR_LIST.SOURCE_A;
}

function getSimbioCarListStagingSheetNameBySource(source) {
  if (source === CONFIG.SIMBIO_CAR_LIST.SOURCE_A) {
    return CONFIG.SHEETS.SIMBIO_CAR_LIST_STAGING_A;
  }

  if (source === CONFIG.SIMBIO_CAR_LIST.SOURCE_B) {
    return CONFIG.SHEETS.SIMBIO_CAR_LIST_STAGING_B;
  }

  throw new Error(`Unknown Simbio car list source: ${source}`);
}

function prepareSimbioCarListDataForSheet(data) {
  if (!data || !data.length) {
    throw new Error('Simbiotecha carlist returned empty data array.');
  }

  const headers = CONFIG.SIMBIO_CAR_LIST.STAGING_HEADERS.slice();

  const rows = data.map(function(item) {
    return [
      item.hwid || '',
      item.licence || ''
    ];
  });

  return {
    headers: headers,
    rows: rows
  };
}

function validatePreparedSimbioCarListData(prepared) {
  if (!prepared || !prepared.headers || !prepared.rows) {
    throw new Error('Prepared Simbio car list data is invalid.');
  }

  if (prepared.headers.length !== CONFIG.SIMBIO_CAR_LIST.TOTAL_COLUMNS) {
    throw new Error('Simbio car list headers columns count is invalid.');
  }

  if (!prepared.rows.length) {
    throw new Error('Simbio car list rows array is empty.');
  }

  const hasAtLeastOneValidRow = prepared.rows.some(function(row) {
    return row[0] || row[1];
  });

  if (!hasAtLeastOneValidRow) {
    throw new Error('Prepared Simbio car list data has no valid rows.');
  }

  return true;
}

function writeSimbioCarListDataToSpecificStaging(sheetName, headers, rows) {
  const sheet = getSheetByNameSafe(sheetName);
  const startRow = CONFIG.SIMBIO_CAR_LIST.START_ROW;
  const totalColumns = CONFIG.SIMBIO_CAR_LIST.TOTAL_COLUMNS;

  const newDataRowCount = rows.length;
  const requiredTotalRows = startRow + newDataRowCount;
  const currentLastRow = Math.max(sheet.getLastRow(), 1);

  Logger.log(`Writing Simbio car list header to ${sheetName}`);
  sheet.getRange(startRow, 1, 1, totalColumns).setValues([headers]);

  if (newDataRowCount > 0) {
    Logger.log(`Writing ${newDataRowCount} Simbio car list rows to ${sheetName}`);
    sheet.getRange(startRow + 1, 1, newDataRowCount, totalColumns).setValues(rows);
  }

  if (currentLastRow > requiredTotalRows) {
    const extraRowsCount = currentLastRow - requiredTotalRows;

    Logger.log(`Clearing ${extraRowsCount} extra Simbio car list rows in ${sheetName}`);
    sheet.getRange(requiredTotalRows + 1, 1, extraRowsCount, totalColumns).clearContent();
  }

  Logger.log(`Finished writing Simbio car list to ${sheetName}`);
}

function switchSimbioCarListActiveSource(newSource) {
  const settingsSheet = getSheetByNameSafe(CONFIG.SHEETS.SYSTEM_SETTINGS);

  settingsSheet
    .getRange(CONFIG.SETTINGS.SIMBIO_CAR_LIST_SOURCE_CELL)
    .setValue(newSource);
}

function importSimbioCarListToInactiveStagingAndSwitch() {
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);

  const start = new Date();

  try {
    const activeSource = getCurrentSimbioCarListActiveSource();
    const inactiveSource = getInactiveSimbioCarListSource(activeSource);
    const inactiveSheetName = getSimbioCarListStagingSheetNameBySource(inactiveSource);

    Logger.log(`Current active Simbio car list source: ${activeSource}`);
    Logger.log(`Importing Simbio car list to inactive source: ${inactiveSource}`);

    const data = fetchSimbiotechaCarList();
    const prepared = prepareSimbioCarListDataForSheet(data);

    validatePreparedSimbioCarListData(prepared);
    writeSimbioCarListDataToSpecificStaging(inactiveSheetName, prepared.headers, prepared.rows);

    switchSimbioCarListActiveSource(inactiveSource);

    const durationSec = ((new Date()) - start) / 1000;
    Logger.log(
      `Simbio car list import and switch successful. Active source changed from ${activeSource} to ${inactiveSource}. Rows: ${prepared.rows.length}. Duration: ${durationSec}s`
    );

    return true;
  } catch (error) {
    Logger.log(`Simbio car list import and switch failed: ${error.message}`);
    throw error;
  } finally {
    lock.releaseLock();
  }
}