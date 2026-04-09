function archiveLiveEvelinaRow() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("LIFE - E"); // <-- Pakeisk jei lapas turi kitą pavadinimą
  const lastRow = sheet.getLastRow();
  const liveRow = sheet.getRange(2, 1, 1, sheet.getLastColumn()).getValues()[0]; // Paimam 2 eilutę (LIVE)
  
  // Sukuriam kopiją su vakar dienos data
  const yesterday = new Date();
  yesterday.setDate(yesterday.getDate() - 1);
  const formattedDate = Utilities.formatDate(yesterday, Session.getScriptTimeZone(), "yyyy-MM-dd");
  
  const archivedRow = [...liveRow];
  archivedRow[0] = formattedDate; // vietoj "LIVE" įrašom datą

  // Įrašom į pirmą laisvą eilutę (po visų egzistuojančių duomenų)
  sheet.appendRow(archivedRow);
}

