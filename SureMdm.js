function getSureMdmConfig() {
  return {
    apiKey: getScriptProperty(CONFIG.PROPERTIES.SURE_MDM_APIKEY),
    username: getScriptProperty(CONFIG.PROPERTIES.SURE_MDM_USERNAME),
    password: getScriptProperty(CONFIG.PROPERTIES.SURE_MDM_PASSWORD),
    apiUrl: CONFIG.SURE_MDM.API_URL
  };
}

function buildSureMdmHeaders() {
  const config = getSureMdmConfig();

  return {
    ApiKey: config.apiKey,
    Accept: 'application/json',
    'Content-Type': 'application/json',
    Authorization: 'Basic ' + Utilities.base64Encode(config.username + ':' + config.password)
  };
}

function buildSureMdmPayload(offset) {
  return {
    ID: 'AllDevices',
    IsTag: false,
    SortColumn: 'LastTimeStamp',
    SortOrder: 'desc',
    Offset: offset,
    IsSearch: true,
    IsIncludedBlackListed: true,
    AdvanceSearch: false,
    EnableDeviceGlobalSearch: true,
    SearchValue: '%',
    Limit: CONFIG.SURE_MDM.BATCH_SIZE
  };
}

function formatSureMdmDateField(value) {
  if (!value || typeof value !== 'string') {
    return value || '';
  }

  return value
    .replace('T', ' ')
    .replace('Z', '')
    .split('.')[0];
}

function fetchSureMdmData() {
  const config = getSureMdmConfig();
  const headersToKeep = CONFIG.SURE_MDM.HEADERS;
  const batchSize = CONFIG.SURE_MDM.BATCH_SIZE;

  let offset = 0;
  let allRows = [];

  while (true) {
    const payload = buildSureMdmPayload(offset);

    const options = {
      method: 'post',
      headers: buildSureMdmHeaders(),
      payload: JSON.stringify(payload),
      muteHttpExceptions: true
    };

    const response = UrlFetchApp.fetch(config.apiUrl, options);
    const responseCode = response.getResponseCode();
    const contentText = response.getContentText();

    Logger.log(`SureMDM response code: ${responseCode}, offset: ${offset}`);

    if (responseCode < 200 || responseCode >= 300) {
      throw new Error(`SureMDM request failed. HTTP ${responseCode}. Body: ${contentText}`);
    }

    let result;
    try {
      result = JSON.parse(contentText);
    } catch (error) {
      throw new Error(`Failed to parse SureMDM response as JSON. ${error.message}`);
    }

    if (!result.data || !Array.isArray(result.data.rows)) {
      break;
    }

    const rows = result.data.rows.map(function(device) {
      return headersToKeep.map(function(header) {
        let value = device[header] ?? '';

        if ((header === 'LastTimeStamp' || header === 'DeviceRegistered') && value) {
          value = formatSureMdmDateField(value);
        }

        return value;
      });
    });

    allRows = allRows.concat(rows);

    if (rows.length < batchSize) {
      break;
    }

    offset += batchSize;
  }

  return {
    headers: headersToKeep.slice(),
    rows: allRows
  };
}

function getCurrentSureMdmActiveSource() {
  const settingsSheet = getSheetByNameSafe(CONFIG.SHEETS.SYSTEM_SETTINGS);

  const keyValue = settingsSheet
    .getRange(CONFIG.SETTINGS.SURE_MDM_LIST_SOURCE_KEY_CELL)
    .getValue();

  const activeSource = settingsSheet
    .getRange(CONFIG.SETTINGS.SURE_MDM_LIST_SOURCE_CELL)
    .getValue();

  if (keyValue !== CONFIG.SETTINGS.SURE_MDM_LIST_SOURCE_KEY) {
    throw new Error(
      `System_Settings!${CONFIG.SETTINGS.SURE_MDM_LIST_SOURCE_KEY_CELL} must be "${CONFIG.SETTINGS.SURE_MDM_LIST_SOURCE_KEY}"`
    );
  }

  if (
    activeSource !== CONFIG.SURE_MDM.SOURCE_A &&
    activeSource !== CONFIG.SURE_MDM.SOURCE_B
  ) {
    throw new Error('System_Settings SureMDM source must be "A" or "B".');
  }

  return activeSource;
}

function getInactiveSureMdmSource(activeSource) {
  return activeSource === CONFIG.SURE_MDM.SOURCE_A
    ? CONFIG.SURE_MDM.SOURCE_B
    : CONFIG.SURE_MDM.SOURCE_A;
}

function getSureMdmStagingSheetNameBySource(source) {
  if (source === CONFIG.SURE_MDM.SOURCE_A) {
    return CONFIG.SHEETS.SURE_MDM_STAGING_A;
  }

  if (source === CONFIG.SURE_MDM.SOURCE_B) {
    return CONFIG.SHEETS.SURE_MDM_STAGING_B;
  }

  throw new Error(`Unknown SureMDM source: ${source}`);
}

function validatePreparedSureMdmData(prepared) {
  if (!prepared || !prepared.headers || !prepared.rows) {
    throw new Error('Prepared SureMDM data is invalid.');
  }

  if (prepared.headers.length !== CONFIG.SURE_MDM.TOTAL_COLUMNS) {
    throw new Error('SureMDM headers columns count is invalid.');
  }

  if (!prepared.rows.length) {
    throw new Error('SureMDM rows array is empty.');
  }

  const hasAtLeastOneValidRow = prepared.rows.some(function(row) {
    return row.some(function(cell) {
      return cell !== '';
    });
  });

  if (!hasAtLeastOneValidRow) {
    throw new Error('Prepared SureMDM data has no valid rows.');
  }

  return true;
}

function writeSureMdmDataToSpecificStaging(sheetName, headers, rows) {
  const sheet = getSheetByNameSafe(sheetName);
  const startRow = CONFIG.SURE_MDM.START_ROW;
  const totalColumns = CONFIG.SURE_MDM.TOTAL_COLUMNS;

  const newDataRowCount = rows.length;
  const requiredTotalRows = startRow + newDataRowCount;
  const currentLastRow = Math.max(sheet.getLastRow(), 1);

  Logger.log(`Writing SureMDM header to ${sheetName}`);
  sheet.getRange(startRow, 1, 1, totalColumns).setValues([headers]);

  if (newDataRowCount > 0) {
    Logger.log(`Writing ${newDataRowCount} SureMDM rows to ${sheetName}`);
    sheet.getRange(startRow + 1, 1, newDataRowCount, totalColumns).setValues(rows);
  }

  if (currentLastRow > requiredTotalRows) {
    const extraRowsCount = currentLastRow - requiredTotalRows;

    Logger.log(`Clearing ${extraRowsCount} extra SureMDM rows in ${sheetName}`);
    sheet.getRange(requiredTotalRows + 1, 1, extraRowsCount, totalColumns).clearContent();
  }

  Logger.log(`Finished writing SureMDM to ${sheetName}`);
}

function switchSureMdmActiveSource(newSource) {
  const settingsSheet = getSheetByNameSafe(CONFIG.SHEETS.SYSTEM_SETTINGS);

  settingsSheet
    .getRange(CONFIG.SETTINGS.SURE_MDM_LIST_SOURCE_CELL)
    .setValue(newSource);
}

function importSureMdmToInactiveStagingAndSwitch() {
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);

  const start = new Date();

  try {
    const activeSource = getCurrentSureMdmActiveSource();
    const inactiveSource = getInactiveSureMdmSource(activeSource);
    const inactiveSheetName = getSureMdmStagingSheetNameBySource(inactiveSource);

    Logger.log(`Current active SureMDM source: ${activeSource}`);
    Logger.log(`Importing SureMDM to inactive source: ${inactiveSource}`);

    const prepared = fetchSureMdmData();

    validatePreparedSureMdmData(prepared);
    writeSureMdmDataToSpecificStaging(inactiveSheetName, prepared.headers, prepared.rows);

    switchSureMdmActiveSource(inactiveSource);

    const durationSec = ((new Date()) - start) / 1000;
    Logger.log(
      `SureMDM import and switch successful. Active source changed from ${activeSource} to ${inactiveSource}. Rows: ${prepared.rows.length}. Duration: ${durationSec}s`
    );

    return true;
  } catch (error) {
    Logger.log(`SureMDM import and switch failed: ${error.message}`);
    throw error;
  } finally {
    lock.releaseLock();
  }
}