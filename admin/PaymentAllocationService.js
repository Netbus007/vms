/**
 * PPAI MONTHLY BILLING - PAYMENT ALLOCATION SERVICE
 *
 * Prinsip:
 * - Amaun asal dalam Pembayaran (E:H) tidak disentuh oleh fungsi ini.
 * - Bayaran diagih FIFO mengikut bulan, dalam kategori yang sama.
 * - Lebihan disimpan sebagai Resident Credit mengikut Unit + Kategori.
 * - Payment Records menyimpan transaksi asal; Payment Allocations menyimpan pecahan agihan.
 *
 * Pasang sebagai fail baharu: PaymentAllocationService.gs
 */

const PAYMENT_ALLOCATION_CONFIG = {
  SHEETS: {
    BILLS: 'Pembayaran',
    RECORDS: 'Payment Records',
    ALLOCATIONS: 'Payment Allocations',
    CREDIT: 'Resident Credit'
  },
  BILL_HEADERS: {
    month: 'Billing Month', unit: 'Unit',
    bulanan: 'Bulanan Amount', extra: 'Extra Amount',
    parking: 'Parking Amount', penambahan: 'Penambahan Amount',
    bulananPaid: 'Bulanan Paid', extraPaid: 'Extra Paid',
    parkingPaid: 'Parking Paid', penambahanPaid: 'Penambahan Paid'
  },
  CATEGORIES: {
    bulanan: { amount: 'Bulanan Amount', paid: 'Bulanan Paid' },
    extra: { amount: 'Extra Amount', paid: 'Extra Paid' },
    parking: { amount: 'Parking Amount', paid: 'Parking Paid' },
    penambahan: { amount: 'Penambahan Amount', paid: 'Penambahan Paid' }
  },
  RECORD_HEADERS: [
    'Payment ID', 'Payment Date', 'Billing Month', 'Block', 'Unit',
    'Nama Penduduk', 'Category', 'Amount Received', 'Remark', 'Received By'
  ],
  ALLOCATION_HEADERS: [
    'Allocation ID', 'Payment ID', 'Allocation Date', 'Unit',
    'Category', 'Billing Month', 'Allocated Amount', 'Allocation Type'
  ],
  CREDIT_HEADERS: [
    'Unit', 'Category', 'Credit Balance', 'Updated At', 'Updated By'
  ]
};

/** API utama: rekod satu bayaran untuk satu kategori. */
function recordResidentPayment(payload) {
  payload = payload || {};
  const unit = String(payload.unit || '').trim().toUpperCase();
  const category = String(payload.category || '').trim().toLowerCase();
  const targetMonth = paymentAllocNormalizeMonth_(payload.billingMonth);
  const amount = paymentAllocMoney_(payload.amount);

  if (!unit) throw new Error('Unit perlu dipilih.');
  if (!PAYMENT_ALLOCATION_CONFIG.CATEGORIES[category]) throw new Error('Kategori bayaran tidak sah.');
  if (!/^\d{4}-\d{2}$/.test(targetMonth)) throw new Error('Bulan bil tidak sah.');
  if (amount <= 0) throw new Error('Amaun bayaran mesti lebih daripada RM0.00.');

  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheets = paymentAllocEnsureSheets_(ss);
    const paymentId = 'PAY-' + Utilities.getUuid();
    const now = new Date();
    const receivedBy = Session.getActiveUser().getEmail() || 'System';

    // Agihkan FIFO dahulu supaya Remark transaksi boleh menerangkan agihan sebenar.
    const allocation = paymentAllocDistribute_(ss, sheets, {
      paymentId: paymentId,
      unit: unit,
      category: category,
      monthLimit: targetMonth,
      amount: amount,
      allocationType: 'PAYMENT'
    });

    const resident = paymentAllocGetResidentDetails_(sheets.bills, unit, targetMonth);
    const allocationRemark = paymentAllocBuildTransactionRemark_(allocation, targetMonth, category);
    const paymentRecord = {
      'Payment ID': paymentId,
      'Payment Date': now,
      'Billing Month': targetMonth,
      'Block': paymentAllocGetBlockFromUnit_(unit),
      'Unit': unit,
      'Nama Penduduk': resident.name,
      'Category': category,
      'Amount Received': amount,
      'Remark': allocationRemark,
      'Received By': receivedBy
    };
    const recordHeaders = sheets.records.getRange(1, 1, 1, sheets.records.getLastColumn())
      .getValues()[0].map(value => String(value).trim());
    sheets.records.appendRow(recordHeaders.map(header =>
      Object.prototype.hasOwnProperty.call(paymentRecord, header) ? paymentRecord[header] : ''
    ));

    SpreadsheetApp.flush();
    return {
      success: true,
      paymentId: paymentId,
      received: amount,
      allocated: allocation.allocated,
      creditAdded: allocation.creditAdded,
      allocations: allocation.items
    };
  } finally {
    lock.releaseLock();
  }
}

/**
 * Gunakan kredit apabila bil bulan baharu telah diwujudkan.
 * Panggil selepas rekod baharu ditulis ke Pembayaran.
 * Kredit diagih kepada bil tertunggak terawal sehingga bulan yang dijana.
 */
function applyResidentCreditToNewBills_(billingMonth) {
  // Fungsi dalaman ini tidak mengambil ScriptLock kerana generateMonthlyBilling()
  // sudah memegang lock. Elakkan lock bertindih/deadlock.
  const month = paymentAllocNormalizeMonth_(billingMonth);
  if (!/^\d{4}-\d{2}$/.test(month)) throw new Error('Bulan bil tidak sah untuk penggunaan kredit.');
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheets = paymentAllocEnsureSheets_(ss);
  const creditRows = paymentAllocReadObjects_(sheets.credit);
  const result = { unitsProcessed: 0, creditUsed: 0 };
  const keys = new Set(creditRows.map(r => String(r.Unit || '').trim().toUpperCase()));

  keys.forEach(unit => {
    if (!unit) return;
    Object.keys(PAYMENT_ALLOCATION_CONFIG.CATEGORIES).forEach(category => {
      const balance = paymentAllocGetCredit_(sheets.credit, unit, category);
      if (balance <= 0) return;
      const used = paymentAllocDistribute_(ss, sheets, {
        paymentId: 'CREDIT-' + Utilities.getUuid(),
        unit: unit,
        category: category,
        monthLimit: month,
        amount: balance,
        allocationType: 'RESIDENT_CREDIT'
      });
      if (used.allocated > 0) {
        paymentAllocSetCredit_(sheets.credit, unit, category, used.creditAdded);
        result.unitsProcessed++;
        result.creditUsed += used.allocated;
      }
    });
  });
  SpreadsheetApp.flush();
  return result;
}

/** Paparkan baki kategori bagi unit dan bulan. */
function getResidentBillingBalances(unit, billingMonth) {
  unit = String(unit || '').trim().toUpperCase();
  const month = paymentAllocNormalizeMonth_(billingMonth);
  if (!unit || !/^\d{4}-\d{2}$/.test(month)) throw new Error('Unit atau bulan tidak sah.');

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheets = paymentAllocEnsureSheets_(ss);
  const bills = paymentAllocGetBills_(sheets.bills, unit, month);
  const result = { unit: unit, billingMonth: month, categories: {}, totalOriginal: 0, totalPaid: 0, totalBalance: 0, credit: {} };

  Object.keys(PAYMENT_ALLOCATION_CONFIG.CATEGORIES).forEach(category => {
    const bill = bills.find(x => x.month === month);
    const original = bill ? bill.amounts[category] : 0;
    const paid = bill ? paymentAllocGetAllocated_(sheets.allocations, unit, category, month) : 0;
    const balance = Math.max(0, paymentAllocRound_(original - paid));
    result.categories[category] = { original: original, paid: paid, balance: balance, fullyPaid: original > 0 && balance <= 0 };
    result.totalOriginal += original;
    result.totalPaid += Math.min(original, paid);
    result.totalBalance += balance;
    result.credit[category] = paymentAllocGetCredit_(sheets.credit, unit, category);
  });
  return result;
}

/** Agihan FIFO kepada bil tertunggak, kategori sama, dari bulan terawal. */
function paymentAllocDistribute_(ss, sheets, input) {
  let remaining = paymentAllocRound_(input.amount);
  let allocated = 0;
  const items = [];
  const bills = paymentAllocGetBills_(sheets.bills, input.unit, input.monthLimit);

  bills.forEach(bill => {
    if (remaining <= 0) return;
    const original = paymentAllocRound_(bill.amounts[input.category] || 0);
    if (original <= 0) return;
    const alreadyPaid = paymentAllocGetAllocated_(sheets.allocations, input.unit, input.category, bill.month);
    const outstanding = Math.max(0, paymentAllocRound_(original - alreadyPaid));
    if (outstanding <= 0) return;

    const portion = Math.min(remaining, outstanding);
    sheets.allocations.appendRow([
      'ALC-' + Utilities.getUuid(), input.paymentId, new Date(), input.unit,
      input.category, bill.month, portion, input.allocationType
    ]);
    remaining = paymentAllocRound_(remaining - portion);
    allocated = paymentAllocRound_(allocated + portion);
    items.push({ billingMonth: bill.month, amount: portion });
    paymentAllocRefreshPaidFlags_(sheets.bills, sheets.allocations, bill, input.category);
  });

  const creditAdded = paymentAllocRound_(remaining);
  if (input.allocationType === 'PAYMENT' && creditAdded > 0) {
    paymentAllocSetCredit_(sheets.credit, input.unit, input.category,
      paymentAllocGetCredit_(sheets.credit, input.unit, input.category) + creditAdded);
  } else if (input.allocationType === 'RESIDENT_CREDIT') {
    // Caller menetapkan baki kredit selepas jumlah yang digunakan.
    paymentAllocSetCredit_(sheets.credit, input.unit, input.category, creditAdded);
  }

  return { allocated: allocated, creditAdded: creditAdded, items: items };
}

function paymentAllocGetBills_(sheet, unit, monthLimit) {
  const values = sheet.getDataRange().getValues();
  if (values.length < 2) return [];
  const headers = values[0].map(x => String(x).trim());
  const ix = {}; headers.forEach((h, i) => ix[h] = i);
  const cfg = PAYMENT_ALLOCATION_CONFIG.BILL_HEADERS;
  return values.slice(1).map((row, i) => ({
    rowNumber: i + 2,
    month: paymentAllocNormalizeMonth_(row[ix[cfg.month]]),
    unit: String(row[ix[cfg.unit]] || '').trim().toUpperCase(),
    amounts: {
      bulanan: paymentAllocMoney_(row[ix[cfg.bulanan]]),
      extra: paymentAllocMoney_(row[ix[cfg.extra]]),
      parking: paymentAllocMoney_(row[ix[cfg.parking]]),
      penambahan: paymentAllocMoney_(row[ix[cfg.penambahan]])
    }
  })).filter(x => x.unit === unit && /^\d{4}-\d{2}$/.test(x.month) && x.month <= monthLimit)
    .sort((a, b) => a.month.localeCompare(b.month) || a.rowNumber - b.rowNumber);
}

function paymentAllocGetAllocated_(sheet, unit, category, month) {
  const rows = paymentAllocReadObjects_(sheet);
  return paymentAllocRound_(rows.filter(r =>
    String(r.Unit || '').trim().toUpperCase() === unit &&
    String(r.Category || '').trim().toLowerCase() === category &&
    paymentAllocNormalizeMonth_(r['Billing Month']) === month
  ).reduce((sum, r) => sum + paymentAllocMoney_(r['Allocated Amount']), 0));
}

function paymentAllocRefreshPaidFlags_(billSheet, allocationSheet, bill, category) {
  const cfg = PAYMENT_ALLOCATION_CONFIG.CATEGORIES[category];
  const headers = billSheet.getRange(1, 1, 1, billSheet.getLastColumn()).getValues()[0].map(x => String(x).trim());
  const amountCol = headers.indexOf(cfg.amount) + 1;
  const paidCol = headers.indexOf(cfg.paid) + 1;
  const original = paymentAllocMoney_(billSheet.getRange(bill.rowNumber, amountCol).getValue());
  const paid = paymentAllocGetAllocated_(allocationSheet, bill.unit, category, bill.month);
  const fullyPaid = original > 0 && paid >= original - 0.005;
  if (paidCol > 0) billSheet.getRange(bill.rowNumber, paidCol).setValue(fullyPaid);
}

function paymentAllocEnsureSheets_(ss) {
  const c = PAYMENT_ALLOCATION_CONFIG;
  const sheets = {
    bills: paymentAllocRequireSheet_(ss, c.SHEETS.BILLS),
    records: paymentAllocEnsureSheet_(ss, c.SHEETS.RECORDS, c.RECORD_HEADERS),
    allocations: paymentAllocEnsureSheet_(ss, c.SHEETS.ALLOCATIONS, c.ALLOCATION_HEADERS),
    credit: paymentAllocEnsureSheet_(ss, c.SHEETS.CREDIT, c.CREDIT_HEADERS)
  };
  paymentAllocNormalizeRecordsSheet_(ss, sheets.records, sheets.bills, sheets.allocations, c.RECORD_HEADERS);
  return sheets;
}

function paymentAllocRequireSheet_(ss, name) {
  const sheet = ss.getSheetByName(name);
  if (!sheet) throw new Error('Tab "' + name + '" tidak dijumpai.');
  return sheet;
}

/**
 * Susun Payment Records kepada struktur transaksi yang ringkas.
 * Data lama disalin dahulu ke tab sandaran sebelum susunan asal diganti.
 */
function paymentAllocNormalizeRecordsSheet_(ss, sheet, billsSheet, allocationsSheet, headers) {
  const lastColumn = Math.max(sheet.getLastColumn(), 1);
  const currentHeaders = sheet.getRange(1, 1, 1, lastColumn).getValues()[0].map(x => String(x).trim());
  if (headers.every((header, i) => currentHeaders[i] === header) && currentHeaders.length === headers.length) return;

  const values = sheet.getDataRange().getValues();
  if (values.length > 1) {
    const backupName = 'Payment Records Backup';
    if (!ss.getSheetByName(backupName)) {
      const backup = sheet.copyTo(ss).setName(backupName);
      backup.setTabColor('#b45309');
    }
  }

  const oldIndex = {};
  currentHeaders.forEach((header, i) => { if (header) oldIndex[header] = i; });
  const billDetails = paymentAllocBuildBillDetails_(billsSheet);
  const allocationRows = paymentAllocReadObjects_(allocationsSheet);
  const output = [headers];

  values.slice(1).filter(row => row.some(value => value !== '')).forEach(row => {
    const get = name => oldIndex[name] === undefined ? '' : row[oldIndex[name]];
    const unit = String(get('Unit') || '').trim().toUpperCase();
    const month = paymentAllocNormalizeMonth_(get('Billing Month') || get('Billing Month Reference'));
    const paymentId = String(get('Payment ID') || '').trim();
    const details = billDetails[unit + '|' + month] || {};
    const allocations = allocationRows.filter(item => String(item['Payment ID'] || '') === paymentId);
    const remark = allocations.length
      ? paymentAllocBuildExistingTransactionRemark_(allocations)
      : String(get('Remark') || 'Rekod bayaran sedia ada');
    const record = {
      'Payment ID': paymentId,
      'Payment Date': get('Payment Date'),
      'Billing Month': month,
      'Block': get('Block') || paymentAllocGetBlockFromUnit_(unit),
      'Unit': unit,
      'Nama Penduduk': get('Nama Penduduk') || details.name || '',
      'Category': String(get('Category') || '').trim().toLowerCase(),
      'Amount Received': get('Amount Received'),
      'Remark': remark,
      'Received By': get('Received By') || 'System'
    };
    output.push(headers.map(header => record[header] === undefined ? '' : record[header]));
  });

  sheet.clearContents();
  sheet.getRange(1, 1, output.length, headers.length).setValues(output);
  sheet.setFrozenRows(1);
  sheet.getRange(1, 1, 1, headers.length)
    .setFontWeight('bold').setBackground('#1f4e78').setFontColor('#ffffff')
    .setHorizontalAlignment('center');
  if (output.length > 1) {
    sheet.getRange(2, 2, output.length - 1, 1).setNumberFormat('dd/mm/yyyy hh:mm:ss');
    sheet.getRange(2, 8, output.length - 1, 1).setNumberFormat('"RM" #,##0.00');
  }
}

function paymentAllocBuildBillDetails_(sheet) {
  const values = sheet.getDataRange().getValues();
  if (values.length < 2) return {};
  const headers = values[0].map(x => String(x).trim());
  const ix = {}; headers.forEach((h, i) => ix[h] = i);
  const result = {};
  values.slice(1).forEach(row => {
    const unit = String(row[ix.Unit] || '').trim().toUpperCase();
    const month = paymentAllocNormalizeMonth_(row[ix['Billing Month']]);
    if (unit && month) result[unit + '|' + month] = { name: String(row[ix['Nama Penduduk']] || '') };
  });
  return result;
}

function paymentAllocGetResidentDetails_(billsSheet, unit, month) {
  const details = paymentAllocBuildBillDetails_(billsSheet);
  return details[unit + '|' + month] || { name: '' };
}

function paymentAllocGetBlockFromUnit_(unit) {
  const parts = String(unit || '').trim().split('-');
  return parts.length >= 3 ? parts[1].trim() : '';
}

function paymentAllocBuildTransactionRemark_(allocation, targetMonth, category) {
  const parts = (allocation.items || []).map(item =>
    item.billingMonth + ' ' + paymentAllocFormatRM_(item.amount)
  );
  let remark = parts.length
    ? 'FIFO: ' + parts.join(', ')
    : 'Tiada tunggakan untuk agihan';
  if (allocation.creditAdded > 0) remark += ' · Kredit +' + paymentAllocFormatRM_(allocation.creditAdded);
  return remark;
}

function paymentAllocBuildExistingTransactionRemark_(allocations) {
  const parts = allocations.map(item =>
    paymentAllocNormalizeMonth_(item['Billing Month']) + ' ' + paymentAllocFormatRM_(item['Allocated Amount'])
  );
  return 'FIFO: ' + parts.join(', ');
}

function paymentAllocFormatRM_(value) {
  return 'RM' + paymentAllocRound_(value).toFixed(2);
}

function paymentAllocEnsureSheet_(ss, name, headers) {
  let sheet = ss.getSheetByName(name);
  if (!sheet) sheet = ss.insertSheet(name);
  if (sheet.getLastRow() === 0) {
    sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
    sheet.setFrozenRows(1);
    sheet.getRange(1, 1, 1, headers.length).setFontWeight('bold');
  } else {
    const current = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0].map(x => String(x).trim());
    const missing = headers.filter(h => !current.includes(h));
    if (missing.length) {
      const startColumn = current.length + 1;
      sheet.getRange(1, startColumn, 1, missing.length).setValues([missing]);
      sheet.getRange(1, startColumn, 1, missing.length)
        .setFontWeight('bold')
        .setBackground('#1f4e78')
        .setFontColor('#ffffff')
        .setHorizontalAlignment('center');
      sheet.setFrozenRows(1);
    }
  }
  return sheet;
}

function paymentAllocReadObjects_(sheet) {
  const values = sheet.getDataRange().getValues();
  if (values.length < 2) return [];
  const headers = values[0].map(x => String(x).trim());
  return values.slice(1).filter(row => row.some(v => v !== '')).map(row => {
    const o = {}; headers.forEach((h, i) => o[h] = row[i]); return o;
  });
}

function paymentAllocGetCredit_(sheet, unit, category) {
  const rows = paymentAllocReadObjects_(sheet);
  const found = rows.find(r => String(r.Unit || '').trim().toUpperCase() === unit && String(r.Category || '').trim().toLowerCase() === category);
  return found ? paymentAllocMoney_(found['Credit Balance']) : 0;
}

function paymentAllocSetCredit_(sheet, unit, category, balance) {
  const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0].map(x => String(x).trim());
  const ix = {}; headers.forEach((h, i) => ix[h] = i + 1);
  ['Unit', 'Category', 'Credit Balance', 'Updated At', 'Updated By'].forEach(header => {
    if (!ix[header]) throw new Error('Header Resident Credit tiada: ' + header);
  });

  const values = sheet.getDataRange().getValues();
  let rowNumber = 0;
  for (let i = 1; i < values.length; i++) {
    if (String(values[i][ix.Unit - 1] || '').trim().toUpperCase() === unit && String(values[i][ix.Category - 1] || '').trim().toLowerCase() === category) {
      rowNumber = i + 1;
      break;
    }
  }

  const record = {
    'Unit': unit,
    'Category': category,
    'Credit Balance': paymentAllocRound_(Math.max(0, balance)),
    'Updated At': new Date(),
    'Updated By': Session.getActiveUser().getEmail() || 'System'
  };
  const output = headers.map(header => Object.prototype.hasOwnProperty.call(record, header) ? record[header] : '');
  if (rowNumber) sheet.getRange(rowNumber, 1, 1, headers.length).setValues([output]);
  else sheet.appendRow(output);
}

function paymentAllocNormalizeMonth_(value) {
  if (value instanceof Date && !isNaN(value.getTime())) return Utilities.formatDate(value, Session.getScriptTimeZone(), 'yyyy-MM');
  const text = String(value || '').trim();
  if (/^\d{4}-\d{2}$/.test(text)) return text;
  return text;
}
function paymentAllocMoney_(value) {
  if (typeof value === 'number') return Number.isFinite(value) ? paymentAllocRound_(value) : 0;
  const n = Number(String(value || '').replace(/RM/gi, '').replace(/,/g, '').trim());
  return Number.isFinite(n) ? paymentAllocRound_(n) : 0;
}
function paymentAllocRound_(value) { return Math.round((Number(value) + Number.EPSILON) * 100) / 100; }
