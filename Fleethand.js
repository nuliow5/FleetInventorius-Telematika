function getFleethandConfig() {
  return {
    baseUrl: getScriptProperty(CONFIG.PROPERTIES.FLEETHAND_BASE_URL),
    apiKey: getScriptProperty(CONFIG.PROPERTIES.FLEETHAND_APIKEY),
    externalId: getScriptProperty(CONFIG.PROPERTIES.FLEETHAND_EXTERNALID),
    latestInfoEndpoint: CONFIG.ENDPOINTS.FLEETHAND_LATEST_INFO
  };
}

function buildFleethandLatestInfoUrl() {
  const config = getFleethandConfig();
  const cleanBaseUrl = config.baseUrl.replace(/\/+$/, '');
  return cleanBaseUrl + config.latestInfoEndpoint;
}

function fetchFleethandLatestInfo() {
  const config = getFleethandConfig();
  const url = buildFleethandLatestInfoUrl();

  const options = {
    method: 'get',
    muteHttpExceptions: true,
    headers: {
      apiKey: config.apiKey,
      externalId: config.externalId
    }
  };

  const response = UrlFetchApp.fetch(url, options);
  const responseCode = response.getResponseCode();
  const contentText = response.getContentText();

  Logger.log(`Fleethand response code: ${responseCode}`);

  if (responseCode < 200 || responseCode >= 300) {
    throw new Error(`Fleethand API request failed. HTTP ${responseCode}. Body: ${contentText}`);
  }

  let jsonData;
  try {
    jsonData = JSON.parse(contentText);
  } catch (error) {
    throw new Error(`Failed to parse Fleethand API response as JSON. ${error.message}`);
  }

  if (!jsonData || !Array.isArray(jsonData.payload)) {
    throw new Error('Fleethand API response does not contain valid payload array.');
  }

  return jsonData.payload;
}

function prepareFleethandDataForSheet(data) {
  if (!data || !data.length) {
    throw new Error('Fleethand API returned empty data array.');
  }

  const normalizedData = data.map(function(item) {
    const rowCopy = Object.assign({}, item);
    return normalizeDateFieldsInRow(rowCopy, CONFIG.FLEETHAND.DATE_FIELDS);
  });

  const headers = CONFIG.FLEETHAND.STAGING_HEADERS.slice();

  const rows = normalizedData.map(function(row) {
    const resultRow = new Array(CONFIG.FLEETHAND.TOTAL_COLUMNS).fill('');

    // A
    resultRow[0] = row.time || '';

    // B
    resultRow[1] = row.deviceKey || '';

    // Y
    resultRow[24] = row.licensePlateNumber || '';

    return resultRow;
  });

  return {
    headers: headers,
    rows: rows
  };
}

function getCurrentFleethandActiveSource() {
  const settingsSheet = getSheetByNameSafe(CONFIG.SHEETS.SYSTEM_SETTINGS);

  const keyValue = settingsSheet
    .getRange(CONFIG.SETTINGS.FLEETHAND_ACTIVE_SOURCE_KEY_CELL)
    .getValue();

  const activeSource = settingsSheet
    .getRange(CONFIG.SETTINGS.FLEETHAND_ACTIVE_SOURCE_CELL)
    .getValue();

  if (keyValue !== CONFIG.SETTINGS.FLEETHAND_ACTIVE_SOURCE_KEY) {
    throw new Error(
      `System_Settings!${CONFIG.SETTINGS.FLEETHAND_ACTIVE_SOURCE_KEY_CELL} must be "${CONFIG.SETTINGS.FLEETHAND_ACTIVE_SOURCE_KEY}"`
    );
  }

  if (
    activeSource !== CONFIG.FLEETHAND.SOURCE_A &&
    activeSource !== CONFIG.FLEETHAND.SOURCE_B
  ) {
    throw new Error('System_Settings active Fleethand source must be "A" or "B".');
  }

  return activeSource;
}

function getInactiveFleethandSource(activeSource) {
  return activeSource === CONFIG.FLEETHAND.SOURCE_A
    ? CONFIG.FLEETHAND.SOURCE_B
    : CONFIG.FLEETHAND.SOURCE_A;
}

function getFleethandStagingSheetNameBySource(source) {
  if (source === CONFIG.FLEETHAND.SOURCE_A) {
    return CONFIG.SHEETS.FLEETHAND_STAGING_A;
  }

  if (source === CONFIG.FLEETHAND.SOURCE_B) {
    return CONFIG.SHEETS.FLEETHAND_STAGING_B;
  }

  throw new Error(`Unknown Fleethand source: ${source}`);
}

function validatePreparedFleethandData(prepared) {
  if (!prepared || !prepared.headers || !prepared.rows) {
    throw new Error('Prepared Fleethand data is invalid.');
  }

  if (prepared.headers.length !== CONFIG.FLEETHAND.TOTAL_COLUMNS) {
    throw new Error('Fleethand headers columns count is invalid.');
  }

  if (!prepared.rows.length) {
    throw new Error('Fleethand rows array is empty.');
  }

  const hasAtLeastOneValidRow = prepared.rows.some(function(row) {
    return row[0] || row[1] || row[24];
  });

  if (!hasAtLeastOneValidRow) {
    throw new Error('Prepared Fleethand data has no valid rows.');
  }

  return true;
}

function writeFleethandDataToSpecificStaging(sheetName, headers, rows) {
  const sheet = getSheetByNameSafe(sheetName);
  const startRow = CONFIG.FLEETHAND.START_ROW;
  const totalColumns = CONFIG.FLEETHAND.TOTAL_COLUMNS;

  const newDataRowCount = rows.length;
  const requiredTotalRows = startRow + newDataRowCount; // 1 header + data
  const currentLastRow = Math.max(sheet.getLastRow(), 1);

  Logger.log(`Writing header to ${sheetName}`);
  sheet.getRange(startRow, 1, 1, totalColumns).setValues([headers]);

  if (newDataRowCount > 0) {
    Logger.log(`Writing ${newDataRowCount} rows to ${sheetName}`);
    sheet
      .getRange(startRow + 1, 1, newDataRowCount, totalColumns)
      .setValues(rows);
  }

  if (currentLastRow > requiredTotalRows) {
    const extraRowsCount = currentLastRow - requiredTotalRows;

    Logger.log(`Clearing ${extraRowsCount} extra rows in ${sheetName}`);
    sheet
      .getRange(requiredTotalRows + 1, 1, extraRowsCount, totalColumns)
      .clearContent();
  }

  Logger.log(`Finished writing to ${sheetName}`);
}

function switchFleethandActiveSource(newSource) {
  const settingsSheet = getSheetByNameSafe(CONFIG.SHEETS.SYSTEM_SETTINGS);

  settingsSheet
    .getRange(CONFIG.SETTINGS.FLEETHAND_ACTIVE_SOURCE_CELL)
    .setValue(newSource);
}

function importFleethandToInactiveStagingAndSwitch() {
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);

  const start = new Date();

  try {
    const activeSource = getCurrentFleethandActiveSource();
    const inactiveSource = getInactiveFleethandSource(activeSource);
    const inactiveSheetName = getFleethandStagingSheetNameBySource(inactiveSource);

    Logger.log(`Current active Fleethand source: ${activeSource}`);
    Logger.log(`Importing Fleethand data to inactive source: ${inactiveSource}`);

    const data = fetchFleethandLatestInfo();
    const prepared = prepareFleethandDataForSheet(data);

    validatePreparedFleethandData(prepared);
    writeFleethandDataToSpecificStaging(inactiveSheetName, prepared.headers, prepared.rows);

    switchFleethandActiveSource(inactiveSource);

    const durationSec = ((new Date()) - start) / 1000;

    Logger.log(
      `Fleethand import and switch successful. Active source changed from ${activeSource} to ${inactiveSource}. Rows: ${prepared.rows.length}. Duration: ${durationSec}s`
    );

    return true;
  } catch (error) {
    Logger.log(`Fleethand import and switch failed: ${error.message}`);
    throw error;
  } finally {
    lock.releaseLock();
  }
}