const FLEETHAND_SHEET = "Fleethand_Date"
const SIMBIO_TRAILER_SHEET = "Simbio_Data_Trailers"

const SIMBIO_CAR_SHEET = "Simbio_Data_Cars"



const SIMBIO_SHEET_CAR_LIST = "Simbio_Data_CarList"

// function startTriger(){
//   // Pašalina senus trigerius, jei reikia
//   ScriptApp.getProjectTriggers().forEach(function(trigger) {
//     if (trigger.getHandlerFunction() === 'updateGpsDateInAllSheets') {
//       ScriptApp.deleteTrigger(trigger);
//     }
//   });

//   // Sukuria naują trigerį, kuris paleidžia funkciją kasdien 8 valandą ryto
//   ScriptApp.newTrigger('updateGpsDateInAllSheets')
//     .timeBased()
//     .atHour(12) // nustatoma valanda (8:00)
//     .everyDays(1) // kartoti kiekvieną dieną
//     .create();
// }

function updateGpsDateInAllSheets() {
  fleethandData(1, FLEETHAND_SHEET);
  // fleethandOwnersPayers();
  // updateSimbioTrailers(1, SIMBIO_TRAILER_SHEET);
  // updateSimbioCarList(1, SIMBIO_SHEET_CAR_LIST);
  // updateSimbioCars(1, SIMBIO_CAR_SHEET);
  // updateSureMDMData();

}

