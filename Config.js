const CONFIG = {
  SHEETS: {
    FLEETHAND_ACTIVE: 'Fleethand_Date',
    FLEETHAND_STAGING_A: 'Fleethand_Staging_A',
    FLEETHAND_STAGING_B: 'Fleethand_Staging_B',

    FLEETHAND_VEHICLE_ACTIVE: 'Fleethand_data_vehicle',
    FLEETHAND_VEHICLE_STAGING_A: 'FleethandDataVehicle_Staging_A',
    FLEETHAND_VEHICLE_STAGING_B: 'FleethandDataVehicle_Staging_B',

    SIMBIO_CAR_LIST_ACTIVE: 'Simbio_Transportas(Tarpinis)',
    SIMBIO_CAR_LIST_STAGING_A: 'SimbioDataCarList_STAGING_A',
    SIMBIO_CAR_LIST_STAGING_B: 'SimbioDataCarList_STAGING_B',

    SIMBIO_TRAILERS_ACTIVE: 'Simbio_Data_Trailers',
    SIMBIO_TRAILERS_STAGING_A: 'SimbioTrailersData_STAGING_A',
    SIMBIO_TRAILERS_STAGING_B: 'SimbioTrailersData_STAGING_B',

    SIMBIO_DATA_CARS_ACTIVE: 'Simbio_Data_Cars',
    SIMBIO_DATA_CARS_STAGING_A: 'SimbioDataCars_STAGING_A',
    SIMBIO_DATA_CARS_STAGING_B: 'SimbioDataCars_STAGING_B',

    SURE_MDM_ACTIVE: 'SureMDM',
    SURE_MDM_STAGING_A: 'SureMDM_STAGING_A',
    SURE_MDM_STAGING_B: 'SureMDM_STAGING_B',


    SYSTEM_SETTINGS: 'System_Settings'
  },

  PROPERTIES: {
    FLEETHAND_BASE_URL: 'FLEETHAND_BASE_URL',
    FLEETHAND_APIKEY: 'FLEETHAND_APIKEY',
    FLEETHAND_EXTERNALID: 'FLEETHAND_EXTERNALID',

    SIMBIOTECHA_BASE_URL: 'SIMBIOTECHA_BASE_URL',
    SIMBIOTECHA_USER_CODE: 'SIMBIOTECHA_USER_CODE',
    SIMBIOTECHA_AUTH: 'SIMBIOTECHA_AUTH',

    SURE_MDM_APIKEY: 'SUREMDM_APIKEY',
    SURE_MDM_USERNAME: 'SUREMDM_USERNAME',
    SURE_MDM_PASSWORD: 'SUREMDM_PASSWORD'
  },

  ENDPOINTS: {
    FLEETHAND_LATEST_INFO: '/api/latest-info',
    FLEETHAND_VEHICLE: '/api/vehicle'
  },

  SETTINGS: {
    FLEETHAND_ACTIVE_SOURCE_KEY_CELL: 'A1',
    FLEETHAND_ACTIVE_SOURCE_CELL: 'B1',
    FLEETHAND_ACTIVE_SOURCE_KEY: 'FLEETHAND_ACTIVE_SOURCE',

    FLEETHAND_VEHICLE_ACTIVE_SOURCE_KEY_CELL: 'A2',
    FLEETHAND_VEHICLE_ACTIVE_SOURCE_CELL: 'B2',
    FLEETHAND_VEHICLE_ACTIVE_SOURCE_KEY: 'FLEETHAND_VEHICLE_ACTIVE_SOURCE',

    SIMBIO_CAR_LIST_SOURCE_KEY_CELL: 'A3',
    SIMBIO_CAR_LIST_SOURCE_CELL: 'B3',
    SIMBIO_CAR_LIST_SOURCE_KEY: 'SIMBIO_CAR_LIST_SOURCE',

    SIMBIO_TRAILER_LIST_SOURCE_KEY_CELL: 'A4',
    SIMBIO_TRAILER_LIST_SOURCE_CELL: 'B4',
    SIMBIO_TRAILER_LIST_SOURCE_KEY: 'SIMBIO_TRAILER_LIST_SOURCE',

    SIMBIO_DATA_CARS_LIST_SOURCE_KEY_CELL: 'A5',
    SIMBIO_DATA_CARS_LIST_SOURCE_CELL: 'B5',
    SIMBIO_DATA_CARS_LIST_SOURCE_KEY: 'SIMBIO_DATA_CARS_LIST_SOURCE',

    SURE_MDM_LIST_SOURCE_KEY_CELL: 'A6',
    SURE_MDM_LIST_SOURCE_CELL: 'B6',
    SURE_MDM_LIST_SOURCE_KEY: 'SURE_MDM_LIST_SOURCE',

    SURE_MDM_LIST_SOURCE_KEY_CELL: 'A6',
    SURE_MDM_LIST_SOURCE_CELL: 'B6',
    SURE_MDM_LIST_SOURCE_KEY: 'SURE_MDM_LIST_SOURCE'

  },

  FLEETHAND: {
    START_ROW: 1,
    TOTAL_COLUMNS: 25,
    SOURCE_A: 'A',
    SOURCE_B: 'B',
    DATE_FIELDS: ['time', 'nextDayRest', 'nextWeekRest', 'workDayStarted'],
    STAGING_HEADERS: [
      'time',
      'deviceKey',
      '', '', '', '', '', '', '', '', '',
      '', '', '', '', '', '', '', '', '',
      '', '', '', '',
      'licensePlateNumber'
    ]
  },

  FLEETHAND_VEHICLE: {
    START_ROW: 1,
    TOTAL_COLUMNS: 4,
    SOURCE_A: 'A',
    SOURCE_B: 'B',
    STAGING_HEADERS: [
      'licensePlateNumber',
      'plateNumber',
      'ownerName',
      'payerName'
    ]
  },

  SIMBIO_CAR_LIST: {
    START_ROW: 1,
    TOTAL_COLUMNS: 2,
    SOURCE_A: 'A',
    SOURCE_B: 'B',
    STAGING_HEADERS: [
      'hwid',
      'licence'
    ]
  },

  SIMBIO_TRAILERS: {
    START_ROW: 1,
    TOTAL_COLUMNS: 4,
    SOURCE_A: 'A',
    SOURCE_B: 'B',
    STAGING_HEADERS: [
      'trailer',
      'truck',
      'warning Code',
      'location Time'
    ]
  },

  SIMBIO_DATA_CARS: {
    START_ROW: 1,
    TOTAL_COLUMNS: 3,
    SOURCE_A: 'A',
    SOURCE_B: 'B',
    STAGING_HEADERS: [
      'hwid',
      'time',
      'licence'
    ]
  },

  SURE_MDM: {
    START_ROW: 1,
    TOTAL_COLUMNS: 26,
    SOURCE_A: 'A',
    SOURCE_B: 'B',
    BATCH_SIZE: 200,
    API_URL: 'https://btl.eu.suremdm.io/api/v2/devicegrid',
    HEADERS: [
      'DeviceName',
      'IMEI',
      'SimSerialNumber',
      'SimSerialNumberSim2',
      'OSVersion',
      'ConnectionStatus',
      'LastTimeStamp',
      'Battery',
      'PhoneSignal',
      'AgentVersion',
      'SureLockVersion',
      'DeviceLocalIPAddress',
      'TotalPhysicalMemory',
      'AvailablePhysicalMemory',
      'MemoryStorageAvailable',
      'StorageMemoryTotal',
      'BatteryHealth',
      'Temperature',
      'DataUsage',
      'SecurityPatchDate',
      'DeviceGroupPath',
      'Longitute',
      'Latitude',
      'PhysicalMemoryUsage',
      'StorageMemoryUsage',
      'DeviceRegistered'
    ]
  }


};