function archiveLiveCompanyRows() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sourceSheet = ss.getSheetByName("Visos įmonės, visa įranga LIVE");
  const targetSheet = ss.getSheetByName("Visos įmonės, visa įranga HYSTORY");
  
  const lastRow = sourceSheet.getLastRow();
  if (lastRow < 2) return; // Nėra duomenų

  const dataRange = sourceSheet.getRange(2, 1, lastRow - 1, 10); // Nuo 2 eilutės, stulpeliai A–J
  const data = dataRange.getValues();

  // Gauti vakarykštę datą
  const yesterday = new Date();
  yesterday.setDate(yesterday.getDate() - 1);
  const formattedDate = Utilities.formatDate(yesterday, Session.getScriptTimeZone(), "yyyy-MM-dd");

  const rowsToArchive = data
    .filter(row => row[0] === "LIVE") // Tik tos, kur A stulpelyje yra "LIVE"
    .map(row => {
      const newRow = [...row];
      newRow[0] = formattedDate; // Pakeičiam "LIVE" į datą
      return newRow;
    });

  // Tik jei yra ką perkelti
  if (rowsToArchive.length > 0) {
    targetSheet.getRange(targetSheet.getLastRow() + 1, 1, rowsToArchive.length, 10).setValues(rowsToArchive);
  }
}
