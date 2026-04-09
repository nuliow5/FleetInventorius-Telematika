function buildFleethandVehicleUrl() {
  const config = getFleethandConfig();
  const cleanBaseUrl = config.baseUrl.replace(/\/+$/, '');
  return cleanBaseUrl + CONFIG.ENDPOINTS.FLEETHAND_VEHICLE;
}

function fetchFleethandVehicleData() {
  const config = getFleethandConfig();
  const url = buildFleethandVehicleUrl();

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

  Logger.log(`Fleethand vehicle response code: ${responseCode}`);

  if (responseCode < 200 || responseCode >= 300) {
    throw new Error(`Fleethand vehicle API request failed. HTTP ${responseCode}. Body: ${contentText}`);
  }

  let jsonData;
  try {
    jsonData = JSON.parse(contentText);
  } catch (error) {
    throw new Error(`Failed to parse Fleethand vehicle API response as JSON. ${error.message}`);
  }

  if (!jsonData || !Array.isArray(jsonData.payload)) {
    throw new Error('Fleethand vehicle API response does not contain valid payload array.');
  }

  return jsonData.payload;
}

function getCurrentFleethandVehicleActiveSource() {
  const settingsSheet = getSheetByNameSafe(CONFIG.SHEETS.SYSTEM_SETTINGS);

  const keyValue = settingsSheet
    .getRange(CONFIG.SETTINGS.FLEETHAND_VEHICLE_ACTIVE_SOURCE_KEY_CELL)
    .getValue();

  const activeSource = settingsSheet
    .getRange(CONFIG.SETTINGS.FLEETHAND_VEHICLE_ACTIVE_SOURCE_CELL)
    .getValue();

  if (keyValue !== CONFIG.SETTINGS.FLEETHAND_VEHICLE_ACTIVE_SOURCE_KEY) {
    throw new Error(
      `System_Settings!${CONFIG.SETTINGS.FLEETHAND_VEHICLE_ACTIVE_SOURCE_KEY_CELL} must be "${CONFIG.SETTINGS.FLEETHAND_VEHICLE_ACTIVE_SOURCE_KEY}"`
    );
  }

  if (
    activeSource !== CONFIG.FLEETHAND_VEHICLE.SOURCE_A &&
    activeSource !== CONFIG.FLEETHAND_VEHICLE.SOURCE_B
  ) {
    throw new Error('System_Settings vehicle active source must be "A" or "B".');
  }

  return activeSource;
}

function getInactiveFleethandVehicleSource(activeSource) {
  return activeSource === CONFIG.FLEETHAND_VEHICLE.SOURCE_A
    ? CONFIG.FLEETHAND_VEHICLE.SOURCE_B
    : CONFIG.FLEETHAND_VEHICLE.SOURCE_A;
}

function getFleethandVehicleStagingSheetNameBySource(source) {
  if (source === CONFIG.FLEETHAND_VEHICLE.SOURCE_A) {
    return CONFIG.SHEETS.FLEETHAND_VEHICLE_STAGING_A;
  }

  if (source === CONFIG.FLEETHAND_VEHICLE.SOURCE_B) {
    return CONFIG.SHEETS.FLEETHAND_VEHICLE_STAGING_B;
  }

  throw new Error(`Unknown Fleethand vehicle source: ${source}`);
}

function prepareFleethandVehicleDataForSheet(data) {
  if (!data || !data.length) {
    throw new Error('Fleethand vehicle API returned empty data array.');
  }

  const headers = CONFIG.FLEETHAND_VEHICLE.STAGING_HEADERS.slice();

  const rows = data.map(function(row) {
    return [
      row.licensePlateNumber || '',
      row.plateNumber || '',
      row.ownerName || '',
      row.payerName || ''
    ];
  });

  return {
    headers: headers,
    rows: rows
  };
}

function validatePreparedFleethandVehicleData(prepared) {
  if (!prepared || !prepared.headers || !prepared.rows) {
    throw new Error('Prepared Fleethand vehicle data is invalid.');
  }

  if (prepared.headers.length !== CONFIG.FLEETHAND_VEHICLE.TOTAL_COLUMNS) {
    throw new Error('Fleethand vehicle headers columns count is invalid.');
  }

  if (!prepared.rows.length) {
    throw new Error('Fleethand vehicle rows array is empty.');
  }

  const hasAtLeastOneValidRow = prepared.rows.some(function(row) {
    return row[0] || row[1] || row[2] || row[3];
  });

  if (!hasAtLeastOneValidRow) {
    throw new Error('Prepared Fleethand vehicle data has no valid rows.');
  }

  return true;
}

function writeFleethandVehicleDataToSpecificStaging(sheetName, headers, rows) {
  const sheet = getSheetByNameSafe(sheetName);
  const startRow = CONFIG.FLEETHAND_VEHICLE.START_ROW;
  const totalColumns = CONFIG.FLEETHAND_VEHICLE.TOTAL_COLUMNS;

  const newDataRowCount = rows.length;
  const requiredTotalRows = startRow + newDataRowCount;
  const currentLastRow = Math.max(sheet.getLastRow(), 1);

  Logger.log(`Writing vehicle header to ${sheetName}`);
  sheet.getRange(startRow, 1, 1, totalColumns).setValues([headers]);

  if (newDataRowCount > 0) {
    Logger.log(`Writing ${newDataRowCount} vehicle rows to ${sheetName}`);
    sheet.getRange(startRow + 1, 1, newDataRowCount, totalColumns).setValues(rows);
  }

  if (currentLastRow > requiredTotalRows) {
    const extraRowsCount = currentLastRow - requiredTotalRows;

    Logger.log(`Clearing ${extraRowsCount} extra vehicle rows in ${sheetName}`);
    sheet.getRange(requiredTotalRows + 1, 1, extraRowsCount, totalColumns).clearContent();
  }

  Logger.log(`Finished vehicle writing to ${sheetName}`);
}

function switchFleethandVehicleActiveSource(newSource) {
  const settingsSheet = getSheetByNameSafe(CONFIG.SHEETS.SYSTEM_SETTINGS);

  settingsSheet
    .getRange(CONFIG.SETTINGS.FLEETHAND_VEHICLE_ACTIVE_SOURCE_CELL)
    .setValue(newSource);
}

function importFleethandVehicleToInactiveStagingAndSwitch() {
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);

  const start = new Date();

  try {
    const activeSource = getCurrentFleethandVehicleActiveSource();
    const inactiveSource = getInactiveFleethandVehicleSource(activeSource);
    const inactiveSheetName = getFleethandVehicleStagingSheetNameBySource(inactiveSource);

    Logger.log(`Current active Fleethand vehicle source: ${activeSource}`);
    Logger.log(`Importing Fleethand vehicle data to inactive source: ${inactiveSource}`);

    const data = fetchFleethandVehicleData();
    const prepared = prepareFleethandVehicleDataForSheet(data);

    validatePreparedFleethandVehicleData(prepared);
    writeFleethandVehicleDataToSpecificStaging(inactiveSheetName, prepared.headers, prepared.rows);

    switchFleethandVehicleActiveSource(inactiveSource);

    const durationSec = ((new Date()) - start) / 1000;

    Logger.log(
      `Fleethand vehicle import and switch successful. Active source changed from ${activeSource} to ${inactiveSource}. Rows: ${prepared.rows.length}. Duration: ${durationSec}s`
    );

    return true;
  } catch (error) {
    Logger.log(`Fleethand vehicle import and switch failed: ${error.message}`);
    throw error;
  } finally {
    lock.releaseLock();
  }
}