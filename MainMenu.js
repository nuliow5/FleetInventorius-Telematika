function onOpen() {
  createCustomMenus();
}

function createCustomMenus() {
  var ui = SpreadsheetApp.getUi();

  // Sukurti "Asset" meniu
  var assetMenu = ui.createMenu("| 📱 Asset |");
  assetMenu.addItem("SIM", "openSheet_SIM");
  assetMenu.addItem("Išmanūs įrenginiai", "openSheet_Ismanus_irenginiai");
  assetMenu.addItem("Telefonai", "openSheet_Telefonai");
  assetMenu.addItem("GPS", "openSheet_GPS");
  assetMenu.addItem("Priedai", "openSheet_Priedai");
  assetMenu.addToUi();

  // Sukurti "Vehicle" meniu
  var vehicleMenu = ui.createMenu("| 🚚 Vehicle |");
  vehicleMenu.addItem("Parko statistika", "openSheet_ParkoStatistika");
  vehicleMenu.addItem("Priekabos", "openSheet_Priekabos");
  vehicleMenu.addItem("Priekabos_data", "openSheet_Priekabos_data");
  vehicleMenu.addItem("Mašinos", "openSheet_Masinos");
  vehicleMenu.addToUi();

  // Sukurti "Remontas" meniu
  var remontaiMenu = ui.createMenu("| 🛠 Įrangos administravimas |");
  remontaiMenu.addItem("Perdavimo registras", "openTransferRegister");
  remontaiMenu.addItem("Remontai", "openRemontai");
  remontaiMenu.addItem("Grįžusi įranga", "openReturnedEquipment");
  remontaiMenu.addItem("Penktadienio rotacija", "openFridayRotation");
  remontaiMenu.addItem("Įrangos pre-paruošimas", "openEquipmentPrePreparation");
  remontaiMenu.addItem("Įrangos nurašymas", "openEquipmentWriteOff");
  remontaiMenu.addToUi();

  var ataskaitosMenu = ui.createMenu("| 📈 Ataskaitos |");
  ataskaitosMenu.addItem("[S] Assets combined", "openSheet_AssetsCombined");
  ataskaitosMenu.addItem("[S] KDV ataskaita", "openSheet_KdvReport");

  ataskaitosMenu.addItem("Įrangos kiekiai per įmonęs", "openSheet_EquipmentCounts");
  ataskaitosMenu.addItem("GPS kiekiu suvestine", "openSheet_GPSSummary");
  ataskaitosMenu.addItem("Visos įmonės, visa įranga LIVE", "openSheet_AllCompaniesLive");
  ataskaitosMenu.addItem("Visos įmonės, visa įranga HYSTORY", "openSheet_AllCompaniesHistory");
  ataskaitosMenu.addItem("Visos įmonės, visa įranga po menesiui MAX(DATA)", "openSheet_AllCompaniesMaxMonth");
  ataskaitosMenu.addItem("Imoniu grupiu Direktoriai", "openSheet_GroupDirectors");
  ataskaitosMenu.addItem("owner=payer=nauduotojasERP", "openSheet_OwnerPayerUserERP");
  ataskaitosMenu.addItem("Sąskaitos", "openSheet_Saskaitos");
  ataskaitosMenu.addItem("Kastai buhalteriai 2026", "openSheet_Kastai2026");
  ataskaitosMenu.addItem("Įrangos filtravimas", "openSheet_Filtering");
  ataskaitosMenu.addToUi();
}




// Lapų atidarymo funkcijos
function openSheet_SIM() {
  SpreadsheetApp.getActiveSpreadsheet().getSheetByName("SIM").activate();
}

function openSheet_Ismanus_irenginiai() {
  SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Išmanūs įrenginiai").activate();
}

function openSheet_Telefonai() {
  SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Miktukiniai telefonai").activate();
}

function openSheet_GPS() {
  SpreadsheetApp.getActiveSpreadsheet().getSheetByName("GPS").activate();
}

function openSheet_Priedai() {
  SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Priedai").activate();
}

function openSheet_ParkoStatistika() {
  SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Parko_statistika").activate();
}

function openSheet_Priekabos() {
  SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Priekabos").activate();
}

function openSheet_Priekabos_data() {
  SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Priekabos_data").activate();
}

function openSheet_Masinos() {
  SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Mašinos").activate();
}

function openRemontai() {
  SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Remontas").activate();
}

function openTransferRegister() {
  SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Perdavimo registras").activate();
}

function openReturnedEquipment() {
  SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Grįžusi įranga").activate();
}

function openFridayRotation() {
  SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Penktadienio rotacija").activate();
}

function openEquipmentPrePreparation() {
  SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Irangos pre-paruošimas").activate();
}

function openEquipmentWriteOff() {
  SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Įrangos nurašymas").activate();
}

function openSheet_AssetsCombined() {
  SpreadsheetApp.getActiveSpreadsheet().getSheetByName("[S] Assets combined").activate();
}

function openSheet_EquipmentCounts() {
  SpreadsheetApp.getActiveSpreadsheet().getSheetByName("[S] įrangos kiekiai per įmonęs").activate();
}

function openSheet_GPSSummary() {
  SpreadsheetApp.getActiveSpreadsheet().getSheetByName("[S] GPS kiekiu suvestine").activate();
}

function openSheet_AllCompaniesLive() {
  SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Visos įmonės, visa įranga LIVE").activate();
}

function openSheet_AllCompaniesHistory() {
  SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Visos įmonės, visa įranga HYSTORY").activate();
}

function openSheet_AllCompaniesMaxMonth() {
  SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Visos įmonės, visa įranga po menesiui MAX(DATA)").activate();
}

function openSheet_GroupDirectors() {
  SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Imoniu grupiu Direktoriai").activate();
}

function openSheet_OwnerPayerUserERP() {
  SpreadsheetApp.getActiveSpreadsheet().getSheetByName("owner=payer=nauduotojasERP").activate();
}

function openSheet_Saskaitos() {
  SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Sąskaitos").activate();
}

function openSheet_Kastai2026() {
  SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Kastai buhalteriai 2026").activate();
}

function openSheet_Filtering() {
  SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Įrangos filtravimas").activate();
}

function openSheet_KdvReport() {
  SpreadsheetApp.getActiveSpreadsheet().getSheetByName("[S] KDV ataskaita").activate();
}

