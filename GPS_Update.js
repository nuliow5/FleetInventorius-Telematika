function transferMatchingData() {
  var spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  var sourceSheet = spreadsheet.getSheetByName("GPS_Perkelimas");
  var targetSheet = spreadsheet.getSheetByName("GPS");
  var NurasytatargetSheet = spreadsheet.getSheetByName("Nurašyta GPS įranga");

  // Early exit if any sheet is missing
  if (!sourceSheet || !targetSheet || !NurasytatargetSheet) {
    Logger.log("One or more sheets not found.");
    return;
  }

  // Fetch all necessary data at once
  var sourceData = sourceSheet.getRange("V3:AF17").getValues();
  var targetData = targetSheet.getRange("A:O").getValues(); // Adjusted range to cover all columns used
  var NurasytatargetData = NurasytatargetSheet.getRange("A:A").getValues();

  // Create maps for quick lookup
  var targetMap = {};
  for (var k = 0; k < targetData.length; k++) {
    var targetIMEI = targetData[k][0];
    if (targetIMEI) targetMap[targetIMEI] = k;
  }

  var NurasytatargetMap = {};
  for (var k = 0; k < NurasytatargetData.length; k++) {
    var NurasytatargetIMEI = NurasytatargetData[k][0];
    if (NurasytatargetIMEI) NurasytatargetMap[NurasytatargetIMEI] = k;
  }

  // Process source data
  var targetUpdates = [];
  var NurasytatargetClears = [];
  var rowsToClear = [];
  var errorColumn = 36; // The column for error messages (AI)

  for (var i = 0; i < sourceData.length; i++) {
    var sourceIMEI = sourceData[i][0];
    var sourceAbonent = sourceData[i][5];
    var sourceDecommissioned = sourceSheet.getRange(i + 3, 34).getValue();
    var errorMessage = "";

    if (!isValidIMEI(sourceIMEI)) {
      errorMessage = "BAD IMEI INFO";
    } else if (!isValidAbonent(sourceAbonent)) {
      errorMessage = "BAD ABONENT INFO";
    } else if (!targetMap.hasOwnProperty(sourceIMEI) && !NurasytatargetMap.hasOwnProperty(sourceIMEI)) {
      errorMessage = "NO MATCHING IMEI";
    }

    if (errorMessage) {
      sourceSheet.getRange(i + 3, errorColumn).setValue(errorMessage);
      continue; // Skip to the next row if there's an error
    } else {
      sourceSheet.getRange(i + 3, errorColumn).setValue(""); // Clear any previous error
    }

    if (targetMap.hasOwnProperty(sourceIMEI)) {
      var targetRow = targetMap[sourceIMEI];
      var dataToWrite = targetData[targetRow].slice();

      // Copy relevant data from source to target
      for (var j = 0; j < Math.min(10, sourceData[i].length); j++) {
        dataToWrite[j] = sourceData[i][j];
      }
      dataToWrite[12] = sourceData[i][10]; // Assuming "Naujas vilkikas" goes to column M (index 12)

      targetUpdates.push({ row: targetRow + 1, values: dataToWrite });

      if (sourceDecommissioned === "Nurasyta" && NurasytatargetMap.hasOwnProperty(sourceIMEI)) {
        NurasytatargetClears.push(NurasytatargetMap[sourceIMEI] + 1);
      }

      // Track the row for clearing if everything was successful
      rowsToClear.push(i + 3);
    }
  }

  // Batch update the target sheet
  targetUpdates.forEach(function(update) {
    targetSheet.getRange(update.row, 1, 1, targetData[0].length).setValues([update.values]);
  });

  // Batch clear NurasytatargetSheet rows
 NurasytatargetClears.forEach(function(row) {
    NurasytatargetSheet.getRange(row, 1).clearContent(); // Clear column A
    NurasytatargetSheet.getRange(row, 11).clearContent(); // Clear column K
    NurasytatargetSheet.getRange(row, 12).clearContent(); // Clear column L
  });

  // Clear the source rows that were successfully processed
  rowsToClear.forEach(function(row) {
    sourceSheet.getRange(row, 1, 1, 7).clearContent(); // Clear columns A to G for the given row
  });

  Logger.log("Data transfer complete.");
}

function isValidIMEI(imei) {
  return imei && imei.length === 15 && imei !== "Sekimas neatgaivintas";
}

function isValidAbonent(abonent) {
  return abonent && abonent !== "Sim Neatgaivinta";
}
