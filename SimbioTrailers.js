function buildSimbiotechaTrailersLastDataUrl() {
  const config = getSimbiotechaConfig();
  const cleanBaseUrl = config.baseUrl.replace(/\/+$/, '');
  const trailersBaseUrl = cleanBaseUrl.replace(/\/auth$/, '/trailers');
  return `${trailersBaseUrl}/${config.userCode}/lastData/all`;
}

function fetchSimbiotechaTrailersLastData() {
  const authToken = fetchSimbiotechaAuthToken();
  const url = buildSimbiotechaTrailersLastDataUrl();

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

  Logger.log(`Simbiotecha trailers response code: ${responseCode}`);

  if (responseCode < 200 || responseCode >= 300) {
    throw new Error(`Simbiotecha trailers request failed. HTTP ${responseCode}. Body: ${contentText}`);
  }

  let jsonData;
  try {
    jsonData = JSON.parse(contentText);
  } catch (error) {
    throw new Error(`Failed to parse Simbiotecha trailers response as JSON. ${error.message}`);
  }

  if (!Array.isArray(jsonData)) {
    throw new Error('Simbiotecha trailers response is not an array.');
  }

  return jsonData;
}

function getNestedValueSafe(obj, path) {
  return path.reduce(function(value, key) {
    return value && value[key] !== undefined ? value[key] : '';
  }, obj);
}

function getCurrentSimbioTrailersActiveSource() {
  const settingsSheet = getSheetByNameSafe(CONFIG.SHEETS.SYSTEM_SETTINGS);

  const keyValue = settingsSheet
    .getRange(CONFIG.SETTINGS.SIMBIO_TRAILER_LIST_SOURCE_KEY_CELL)
    .getValue();

  const activeSource = settingsSheet
    .getRange(CONFIG.SETTINGS.SIMBIO_TRAILER_LIST_SOURCE_CELL)
    .getValue();

  if (keyValue !== CONFIG.SETTINGS.SIMBIO_TRAILER_LIST_SOURCE_KEY) {
    throw new Error(
      `System_Settings!${CONFIG.SETTINGS.SIMBIO_TRAILER_LIST_SOURCE_KEY_CELL} must be "${CONFIG.SETTINGS.SIMBIO_TRAILER_LIST_SOURCE_KEY}"`
    );
  }

  if (
    activeSource !== CONFIG.SIMBIO_TRAILERS.SOURCE_A &&
    activeSource !== CONFIG.SIMBIO_TRAILERS.SOURCE_B
  ) {
    throw new Error('System_Settings Simbio trailers source must be "A" or "B".');
  }

  return activeSource;
}

function getInactiveSimbioTrailersSource(activeSource) {
  return activeSource === CONFIG.SIMBIO_TRAILERS.SOURCE_A
    ? CONFIG.SIMBIO_TRAILERS.SOURCE_B
    : CONFIG.SIMBIO_TRAILERS.SOURCE_A;
}

function getSimbioTrailersStagingSheetNameBySource(source) {
  if (source === CONFIG.SIMBIO_TRAILERS.SOURCE_A) {
    return CONFIG.SHEETS.SIMBIO_TRAILERS_STAGING_A;
  }

  if (source === CONFIG.SIMBIO_TRAILERS.SOURCE_B) {
    return CONFIG.SHEETS.SIMBIO_TRAILERS_STAGING_B;
  }

  throw new Error(`Unknown Simbio trailers source: ${source}`);
}

function prepareSimbioTrailersDataForSheet(data) {
  if (!data || !data.length) {
    throw new Error('Simbiotecha trailers returned empty data array.');
  }

  const headers = CONFIG.SIMBIO_TRAILERS.STAGING_HEADERS.slice();

  const rows = data.map(function(item) {
    return [
      item.trailer || '',
      item.truck || '',
      getNestedValueSafe(item, ['warning', 0, 'code']),
      getNestedValueSafe(item, ['location', 'time'])
    ];
  });

  return {
    headers: headers,
    rows: rows
  };
}

function validatePreparedSimbioTrailersData(prepared) {
  if (!prepared || !prepared.headers || !prepared.rows) {
    throw new Error('Prepared Simbio trailers data is invalid.');
  }

  if (prepared.headers.length !== CONFIG.SIMBIO_TRAILERS.TOTAL_COLUMNS) {
    throw new Error('Simbio trailers headers columns count is invalid.');
  }

  if (!prepared.rows.length) {
    throw new Error('Simbio trailers rows array is empty.');
  }

  const hasAtLeastOneValidRow = prepared.rows.some(function(row) {
    return row[0] || row[1] || row[2] || row[3];
  });

  if (!hasAtLeastOneValidRow) {
    throw new Error('Prepared Simbio trailers data has no valid rows.');
  }

  return true;
}

function writeSimbioTrailersDataToSpecificStaging(sheetName, headers, rows) {
  const sheet = getSheetByNameSafe(sheetName);
  const startRow = CONFIG.SIMBIO_TRAILERS.START_ROW;
  const totalColumns = CONFIG.SIMBIO_TRAILERS.TOTAL_COLUMNS;

  const newDataRowCount = rows.length;
  const requiredTotalRows = startRow + newDataRowCount;
  const currentLastRow = Math.max(sheet.getLastRow(), 1);

  Logger.log(`Writing Simbio trailers header to ${sheetName}`);
  sheet.getRange(startRow, 1, 1, totalColumns).setValues([headers]);

  if (newDataRowCount > 0) {
    Logger.log(`Writing ${newDataRowCount} Simbio trailers rows to ${sheetName}`);
    sheet.getRange(startRow + 1, 1, newDataRowCount, totalColumns).setValues(rows);
  }

  if (currentLastRow > requiredTotalRows) {
    const extraRowsCount = currentLastRow - requiredTotalRows;

    Logger.log(`Clearing ${extraRowsCount} extra Simbio trailers rows in ${sheetName}`);
    sheet.getRange(requiredTotalRows + 1, 1, extraRowsCount, totalColumns).clearContent();
  }

  Logger.log(`Finished writing Simbio trailers to ${sheetName}`);
}

function switchSimbioTrailersActiveSource(newSource) {
  const settingsSheet = getSheetByNameSafe(CONFIG.SHEETS.SYSTEM_SETTINGS);

  settingsSheet
    .getRange(CONFIG.SETTINGS.SIMBIO_TRAILER_LIST_SOURCE_CELL)
    .setValue(newSource);
}

function importSimbioTrailersToInactiveStagingAndSwitch() {
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);

  const start = new Date();

  try {
    const activeSource = getCurrentSimbioTrailersActiveSource();
    const inactiveSource = getInactiveSimbioTrailersSource(activeSource);
    const inactiveSheetName = getSimbioTrailersStagingSheetNameBySource(inactiveSource);

    Logger.log(`Current active Simbio trailers source: ${activeSource}`);
    Logger.log(`Importing Simbio trailers to inactive source: ${inactiveSource}`);

    const data = fetchSimbiotechaTrailersLastData();
    const prepared = prepareSimbioTrailersDataForSheet(data);

    validatePreparedSimbioTrailersData(prepared);
    writeSimbioTrailersDataToSpecificStaging(inactiveSheetName, prepared.headers, prepared.rows);

    switchSimbioTrailersActiveSource(inactiveSource);

    const durationSec = ((new Date()) - start) / 1000;
    Logger.log(
      `Simbio trailers import and switch successful. Active source changed from ${activeSource} to ${inactiveSource}. Rows: ${prepared.rows.length}. Duration: ${durationSec}s`
    );

    return true;
  } catch (error) {
    Logger.log(`Simbio trailers import and switch failed: ${error.message}`);
    throw error;
  } finally {
    lock.releaseLock();
  }
}