
/**
 * PPAI Monthly Payment System
 * MonthlyBillingService.gs
 *
 * Menjana rekod pembayaran bulanan dalam status DRAFT.
 *
 * Struktur Pembayaran:
 * 1. Billing Month
 * 2. Block
 * 3. Unit
 * 4. Nama Penduduk
 * 5. Bulanan Amount
 * 6. Extra Amount
 * 7. Parking Amount
 * 8. Penambahan Amount
 * 9. Bulanan Paid
 * 10. Extra Paid
 * 11. Parking Paid
 * 12. Penambahan Paid
 * 13. Status
 * 14. Remark
 */

const MONTHLY_BILLING_CONFIG = {
  SHEETS: {
    BLOCKS: 'Blocks',
    RESIDENTS: 'Residents',
    SETTINGS: 'Bill Setting',
    PAYMENTS: 'Pembayaran'
  },

  FREE_VEHICLES: 5,

  PAYMENT_HEADERS: [
    'Billing Month',
    'Block',
    'Unit',
    'Nama Penduduk',
    'Bulanan Amount',
    'Extra Amount',
    'Parking Amount',
    'Penambahan Amount',
    'Bulanan Paid',
    'Extra Paid',
    'Parking Paid',
    'Penambahan Paid',
    'Status',
    'Remark'
  ]
};


/**
 * GENERATE MONTHLY BILLING
 *
 * Contoh:
 * generateMonthlyBilling(2026, 12);
 */
function generateMonthlyBilling(year, month) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  year = Number(year);
  month = Number(month);

  if (!Number.isInteger(year) || year < 2000) {
    throw new Error('Tahun tidak sah.');
  }

  if (!Number.isInteger(month) || month < 1 || month > 12) {
    throw new Error('Bulan tidak sah.');
  }

  const billingMonth =
    `${year}-${String(month).padStart(2, '0')}`;

  const lock = LockService.getScriptLock();

  lock.waitLock(30000);

  try {
    const blocksSheet = monthlyGetSheet_(
      ss,
      MONTHLY_BILLING_CONFIG.SHEETS.BLOCKS
    );

    const residentsSheet = monthlyGetSheet_(
      ss,
      MONTHLY_BILLING_CONFIG.SHEETS.RESIDENTS
    );

    const settingsSheet = monthlyGetSheet_(
      ss,
      MONTHLY_BILLING_CONFIG.SHEETS.SETTINGS
    );

    const paymentsSheet =
      monthlyGetOrCreatePaymentSheet_(ss);

    const activeBlocks =
      monthlyGetActiveBlocks_(blocksSheet);

    const rates =
      monthlyGetRates_(settingsSheet);

    const residents =
      monthlyReadObjects_(residentsSheet);

    const existingPayments =
      monthlyReadObjects_(paymentsSheet);

    // Elakkan jana semula bulan yang sudah mempunyai rekod bil.
    // Semakan dibuat pada peringkat bulan, bukan sekadar unit individu.
    const monthAlreadyGenerated = existingPayments.some(row =>
      monthlyNormalizeMonth_(row['Billing Month']) === billingMonth
    );
    if (monthAlreadyGenerated) {
      return {
        success: true,
        alreadyGenerated: true,
        billingMonth: billingMonth,
        generated: 0,
        message: `Bil bagi ${billingMonth} telah dijana sebelum ini. Tiada rekod diubah.`
      };
    }

    // Semak unit yang sudah mempunyai rekod bulan ini.
    const existingUnits = new Set(
      existingPayments
        .filter(row =>
          monthlyNormalizeMonth_(row['Billing Month']) === billingMonth
        )
        .map(row =>
          String(row['Unit']).trim().toUpperCase()
        )
    );

    const now = new Date();
    const newRecords = [];

    let skippedExisting = 0;
    let skippedInactiveBlock = 0;
    let skippedInvalidUnit = 0;

    residents.forEach(resident => {
      const unit = String(
        monthlyGetValue_(resident, [
          'Unit Rumah',
          'Unit'
        ])
      ).trim();

      const name = String(
        monthlyGetValue_(resident, [
          'Nama Penuh',
          'Nama Penduduk',
          'Nama'
        ])
      ).trim();

      if (!unit) {
        skippedInvalidUnit++;
        return;
      }

      const normalizedUnit = unit.toUpperCase();
      const block = monthlyGetBlockFromUnit_(unit);

      if (
        !block ||
        !activeBlocks.has(monthlyNormalizeBlock_(block))
      ) {
        skippedInactiveBlock++;
        return;
      }

      if (existingUnits.has(normalizedUnit)) {
        skippedExisting++;
        return;
      }

      // Bilangan kenderaan.
      const vehicleCount = Math.max(
        0,
        monthlyToNumber_(
          monthlyGetValue_(resident, [
            'Bilangan Kenderaan'
          ])
        )
      );

      // Bilangan parking berbayar.
      const parkingCount = Math.max(
        0,
        monthlyToNumber_(
          monthlyGetValue_(resident, [
            'Sewa Parking'
          ])
        )
      );

      // Caj penambahan secara terus daripada Residents.
      const additionalCharge = Math.max(
        0,
        monthlyToNumber_(
          monthlyGetValue_(resident, [
            'Penambahan Bayaran (RM)',
            'Penambahan Bayaran'
          ])
        )
      );

      // Pengiraan caj.
      const bulanan = rates.bulanan;

      const extra = Math.max(
        0,
        vehicleCount - MONTHLY_BILLING_CONFIG.FREE_VEHICLES
      ) * rates.kenderaan;

      const parking =
        parkingCount * rates.parking;

      const penambahan =
        additionalCharge;

      // Rekod baharu bermula dengan bayaran RM0.
      newRecords.push([
        billingMonth,
        block,
        unit,
        name,
        bulanan,
        extra,
        parking,
        penambahan,
        false,
        false,
        false,
        false,
        'DRAFT',
        ''
      ]);

      existingUnits.add(normalizedUnit);
    });

    // Simpan semua rekod baharu.
    if (newRecords.length > 0) {
      const startRow = paymentsSheet.getLastRow() + 1;

      paymentsSheet
        .getRange(
          startRow,
          1,
          newRecords.length,
          MONTHLY_BILLING_CONFIG.PAYMENT_HEADERS.length
        )
        .setValues(newRecords);

      monthlyFormatPaymentSheet_(paymentsSheet);

      // Gunakan Resident Credit selepas bil bulan baharu berjaya diwujudkan.
      // Fungsi ini tidak mengubah amaun asal dalam kolum E:H.
      if (typeof applyResidentCreditToNewBills_ === 'function') {
        applyResidentCreditToNewBills_(billingMonth);
      }
    }

    SpreadsheetApp.flush();

    return {
      success: true,
      billingMonth: billingMonth,
      generated: newRecords.length,
      skippedExisting: skippedExisting,
      skippedInactiveBlock: skippedInactiveBlock,
      skippedInvalidUnit: skippedInvalidUnit,
      message: newRecords.length > 0
        ? `${newRecords.length} rekod pembayaran berjaya dijana.`
        : 'Tiada rekod baharu dijana. Rekod bulan ini mungkin sudah wujud.'
    };

  } finally {
    lock.releaseLock();
  }
}


/**
 * GET SHEET
 */
function monthlyGetSheet_(ss, name) {
  const sheet = ss.getSheetByName(name);

  if (!sheet) {
    throw new Error(
      `Tab "${name}" tidak dijumpai.`
    );
  }

  return sheet;
}


/**
 * GET OR CREATE PAYMENT SHEET
 *
 * Tidak memadam atau menambah kolum.
 */
function monthlyGetOrCreatePaymentSheet_(ss) {
  const name =
    MONTHLY_BILLING_CONFIG.SHEETS.PAYMENTS;

  let sheet = ss.getSheetByName(name);

  if (!sheet) {
    sheet = ss.insertSheet(name);
  }

  const headers =
    MONTHLY_BILLING_CONFIG.PAYMENT_HEADERS;

  if (sheet.getLastRow() === 0) {
    sheet
      .getRange(1, 1, 1, headers.length)
      .setValues([headers]);

  } else {
    const lastColumn = sheet.getLastColumn();

    const currentHeaders = sheet
      .getRange(1, 1, 1, lastColumn)
      .getValues()[0]
      .map(value => String(value).trim());

    const missing = headers.filter(
      header => !currentHeaders.includes(header)
    );

    // Migrasi selamat: tambah Remark di hujung jika belum wujud.
    // Kolum dan rekod sedia ada tidak dipadam atau disusun semula.
    const otherMissing = missing.filter(header => header !== 'Remark');

    if (otherMissing.length > 0) {
      throw new Error(
        `Header tab Pembayaran tidak lengkap: ${otherMissing.join(', ')}.`
      );
    }

    if (missing.includes('Remark')) {
      const remarkColumn = headers.indexOf('Status') + 2;
      sheet.getRange(1, remarkColumn).setValue('Remark');
    }
  }

  return sheet;
}


/**
 * READ SHEET AS OBJECTS
 */
function monthlyReadObjects_(sheet) {
  const values =
    sheet.getDataRange().getValues();

  if (values.length < 2) {
    return [];
  }

  const headers = values[0].map(
    value => String(value).trim()
  );

  return values.slice(1)
    .filter(row =>
      row.some(value => value !== '')
    )
    .map(row => {
      const object = {};

      headers.forEach((header, index) => {
        object[header] = row[index];
      });

      return object;
    });
}


/**
 * GET VALUE USING ALTERNATIVE HEADERS
 */
function monthlyGetValue_(row, names) {
  for (const name of names) {
    if (
      Object.prototype.hasOwnProperty.call(row, name)
    ) {
      return row[name];
    }
  }

  return '';
}


/**
 * NORMALIZE NUMBER
 */
function monthlyToNumber_(value) {
  if (typeof value === 'number') {
    return Number.isFinite(value) ? value : 0;
  }

  const cleaned = String(value || '')
    .replace(/RM/gi, '')
    .replace(/,/g, '')
    .trim();

  const number = Number(cleaned);

  return Number.isFinite(number) ? number : 0;
}


/**
 * GET ACTIVE BLOCKS
 */

function monthlyGetActiveBlocks_(sheet) {
  const rows = monthlyReadObjects_(sheet);
  const result = new Set();

  rows.forEach(row => {
    const blockCode = monthlyGetValue_(row, [
      'Block Code'
    ]);

    const status = String(
      monthlyGetValue_(row, ['Status'])
    ).trim().toUpperCase();

    if (!blockCode) return;

    if (status !== 'ACTIVE') return;

    result.add(
      monthlyNormalizeBlock_(blockCode)
    );
  });

  if (result.size === 0) {
    throw new Error('Tiada blok ACTIVE dijumpai dalam Blocks.');
  }

  return result;
}


/**
 * NORMALIZE BLOCK
 */
function monthlyNormalizeBlock_(value) {
  const block = String(value).trim().toUpperCase();

  if (/^\d+$/.test(block)) {
    return block.padStart(2, '0');
  }

  return block;
}


/**
 * GET BLOCK FROM UNIT
 *
 * Contoh:
 * B-01-01 = 01
 */
function monthlyGetBlockFromUnit_(unit) {
  const parts = String(unit).trim().split('-');

  if (parts.length < 3) {
    return '';
  }

  return parts[1].trim();
}

/**
 * GET BILLING RATES
 *
 * Bill Setting:
 * Kandungan | Bil | Yuran
 * Bulanan   | 1   | 80
 * Parking   | 1   | 20
 * Kenderaan | 1   | 10
 */
function monthlyGetRates_(sheet) {
  const rows =
    monthlyReadObjects_(sheet);

  const rates = {
    bulanan: 0,
    parking: 0,
    kenderaan: 0
  };

  rows.forEach(row => {
    const category = String(
      monthlyGetValue_(row, [
        'Kandungan'
      ])
    ).trim().toLowerCase();

    const quantity = monthlyToNumber_(
      monthlyGetValue_(row, ['Bil'])
    ) || 1;

    const fee = monthlyToNumber_(
      monthlyGetValue_(row, ['Yuran'])
    );

    const amount = quantity * fee;

    if (category === 'bulanan') {
      rates.bulanan = amount;

    } else if (category === 'parking') {
      rates.parking = amount;

    } else if (
      category === 'kenderaan' ||
      category === 'extra'
    ) {
      rates.kenderaan = amount;
    }
  });

  if (rates.bulanan <= 0) {
    throw new Error(
      'Kadar Bulanan tidak dijumpai dalam Bill Setting.'
    );
  }

  return rates;
}


/**
 * NORMALIZE BILLING MONTH
 */
function monthlyNormalizeMonth_(value) {
  if (value instanceof Date) {
    return Utilities.formatDate(
      value,
      Session.getScriptTimeZone(),
      'yyyy-MM'
    );
  }

  return String(value || '').trim();
}


/**
 * FORMAT PAYMENT SHEET
 */
function monthlyFormatPaymentSheet_(sheet) {
  const headers = MONTHLY_BILLING_CONFIG.PAYMENT_HEADERS;
  const lastRow = sheet.getLastRow();

  sheet.getRange(1, 1, 1, headers.length)
    .setFontWeight('bold')
    .setBackground('#1f4e78')
    .setFontColor('#ffffff')
    .setHorizontalAlignment('center');

  sheet.setFrozenRows(1);

  if (lastRow < 2) return;

  // Amount sahaja menggunakan format RM.
  sheet.getRange(2, 5, lastRow - 1, 4)
    .setNumberFormat('"RM" #,##0.00');

  // Paid menggunakan checkbox TRUE/FALSE.
  sheet.getRange(2, 9, lastRow - 1, 4)
    .insertCheckboxes();
}


/**
 * GET CURRENT USER
 */
function monthlyGetCurrentUser_() {
  return (
    Session.getActiveUser().getEmail() ||
    'System'
  );
}


function runGenerateMonthlyBilling() {
  const year = 2026;
  const month = 12;

  const result = generateMonthlyBilling(year, month);

  Logger.log(JSON.stringify(result, null, 2));
}
