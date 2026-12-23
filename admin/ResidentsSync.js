
const RESIDENT_SYNC_CONFIG = {
  RESIDENTS: {
    SPREADSHEET_ID: '1Cao4V9Un_LaXgESLSRtuxUgHuXmVqZ96TyLjr3e4wu4',
    SHEET_NAME: 'Residents'
  },
  VEHICLES: {
    SPREADSHEET_ID: '1iV5I3VKkr4qujSmYbVjPzxNjj3BSwaJlRF_94AZy6A8',
    SHEET_NAME: 'Kenderaan Berdaftar'
  },
  TARGET_SHEET: 'Residents',
  HEADERS: [
    'Email Address',
    'Nama Penuh',
    'No. Telefon',
    'Unit Rumah',
    'Bilangan Kenderaan',
    'Sewa Parking',
    'Penambahan Bayaran (RM)'
  ]
};


/**
 * MAIN SYNC
 * Sync resident information and active vehicle counts.
 */
function syncResidents() {
  const lock = LockService.getScriptLock();

  if (!lock.tryLock(30000)) {
    throw new Error('Sync sedang dijalankan. Sila cuba lagi.');
  }

  try {
    const residentsSS = SpreadsheetApp.openById(
      RESIDENT_SYNC_CONFIG.RESIDENTS.SPREADSHEET_ID
    );

    const vehiclesSS = SpreadsheetApp.openById(
      RESIDENT_SYNC_CONFIG.VEHICLES.SPREADSHEET_ID
    );

    const residentsSheet = residentsSS.getSheetByName(
      RESIDENT_SYNC_CONFIG.RESIDENTS.SHEET_NAME
    );

    const vehiclesSheet = vehiclesSS.getSheetByName(
      RESIDENT_SYNC_CONFIG.VEHICLES.SHEET_NAME
    );

    if (!residentsSheet) {
      throw new Error('Tab Residents tidak dijumpai.');
    }

    if (!vehiclesSheet) {
      throw new Error('Tab Kenderaan Berdaftar tidak dijumpai.');
    }

    // Read residents
    const residentData = residentsSheet.getDataRange().getValues();
    const residentDisplay = residentsSheet.getDataRange().getDisplayValues();

    if (residentData.length < 1) {
      throw new Error('Data Residents kosong.');
    }

    const residentHeaders = residentData[0].map(
      header => String(header).trim().toLowerCase()
    );

    const requiredHeaders = [
      'email address',
      'nama penuh',
      'no. telefon',
      'unit rumah',
      'sewa parking',
      'penambahan bayaran (rm)'
    ];

    const residentIndexes = {};

    requiredHeaders.forEach(header => {
      const index = residentHeaders.indexOf(header);

      if (index === -1) {
        throw new Error('Kolum Residents tidak dijumpai: ' + header);
      }

      residentIndexes[header] = index;
    });

    // Read registered vehicles
    const vehicleData = vehiclesSheet.getDataRange().getDisplayValues();

    if (vehicleData.length < 1) {
      throw new Error('Data Kenderaan Berdaftar kosong.');
    }

    const vehicleHeaders = vehicleData[0].map(
      header => String(header).trim().toLowerCase()
    );

    const vehicleUnitIndex = vehicleHeaders.indexOf('unit rumah');
    const vehiclePlateIndex = vehicleHeaders.indexOf('no plate');
    const vehicleStatusIndex = vehicleHeaders.indexOf('status block');

    if (
      vehicleUnitIndex === -1 ||
      vehiclePlateIndex === -1 ||
      vehicleStatusIndex === -1
    ) {
      throw new Error(
        'Kolum Unit Rumah, No Plate atau Status Block tidak dijumpai.'
      );
    }

    // Count active vehicles by house unit
    const vehicleCounts = {};

    vehicleData.slice(1).forEach(row => {
      const unit = String(row[vehicleUnitIndex]).trim().toUpperCase();
      const plate = String(row[vehiclePlateIndex]).trim();
      const status = String(row[vehicleStatusIndex]).trim().toUpperCase();

      if (!unit || !plate || status !== 'ACTIVE') {
        return;
      }

      vehicleCounts[unit] = (vehicleCounts[unit] || 0) + 1;
    });

    // Prepare output
    const output = residentData.slice(1)
      .map((row, index) => {
        const displayRow = residentDisplay[index + 1];

        const unit = String(
          displayRow[residentIndexes['unit rumah']]
        ).trim();

        if (!unit) {
          return null;
        }

        return [
          row[residentIndexes['email address']],
          row[residentIndexes['nama penuh']],
          displayRow[residentIndexes['no. telefon']],
          unit,
          vehicleCounts[unit.toUpperCase()] || 0,
          row[residentIndexes['sewa parking']],
          row[residentIndexes['penambahan bayaran (rm)']]
        ];
      })
      .filter(row => row !== null);

    // Write to current spreadsheet
    const targetSS = SpreadsheetApp.getActiveSpreadsheet();

    let targetSheet = targetSS.getSheetByName(
      RESIDENT_SYNC_CONFIG.TARGET_SHEET
    );

    if (!targetSheet) {
      targetSheet = targetSS.insertSheet(
        RESIDENT_SYNC_CONFIG.TARGET_SHEET
      );
    }

    // Clear previous synced data only
    if (targetSheet.getLastRow() > 0) {
      targetSheet.getRange(
        1,
        1,
        targetSheet.getLastRow(),
        Math.max(targetSheet.getLastColumn(), RESIDENT_SYNC_CONFIG.HEADERS.length)
      ).clearContent();
    }

    // Write headers
    targetSheet.getRange(
      1,
      1,
      1,
      RESIDENT_SYNC_CONFIG.HEADERS.length
    ).setValues([RESIDENT_SYNC_CONFIG.HEADERS]);

    // Write resident records
    if (output.length > 0) {
      targetSheet.getRange(
        2,
        1,
        output.length,
        RESIDENT_SYNC_CONFIG.HEADERS.length
      ).setValues(output);
    }

    SpreadsheetApp.flush();

    console.log(
      'Residents sync completed. Total residents: ' + output.length
    );

  } finally {
    lock.releaseLock();
  }
}


/**
 * INSTALL 5-MINUTE TRIGGER
 * Run this function once manually.
 */
function installResidentsTrigger() {
  // Remove existing triggers for this function
  ScriptApp.getProjectTriggers()
    .filter(trigger =>
      trigger.getHandlerFunction() === 'syncResidents'
    )
    .forEach(trigger => ScriptApp.deleteTrigger(trigger));

  // Create new 5-minute trigger
  ScriptApp.newTrigger('syncResidents')
    .timeBased()
    .everyMinutes(5)
    .create();

  // Initial sync
  syncResidents();

  console.log('Residents trigger installed successfully.');
}


/**
 * REMOVE TRIGGER
 * Run only if you want to stop automatic syncing.
 */
function removeResidentsTrigger() {
  ScriptApp.getProjectTriggers()
    .filter(trigger =>
      trigger.getHandlerFunction() === 'syncResidents'
    )
    .forEach(trigger => ScriptApp.deleteTrigger(trigger));

  console.log('Residents trigger removed.');
}
