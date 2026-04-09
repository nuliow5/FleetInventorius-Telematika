//--------------------TRIGGER ON-----------------------------
function importFleethandAB() {
  importFleethandToInactiveStagingAndSwitch();
}


function importFleethandVehicleAB() {
  importFleethandVehicleToInactiveStagingAndSwitch();
}

function updateSimbioDate() {
  importSimbioCarListToInactiveStagingAndSwitch();
  importSimbioTrailersToInactiveStagingAndSwitch();
  importSimbioDataCarsToInactiveStagingAndSwitch();
}

function updateSureMDMD() {
  importSureMdmToInactiveStagingAndSwitch();
}


//--------------------TRIGGER OFF-----------------------------


