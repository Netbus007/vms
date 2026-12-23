/**
 * PPAI MONTHLY BILLING
 * GitHub Pages API
 */

function doGet(e) {
  try {
    const params = (e && e.parameter) ? e.parameter : {};
    const action = String(params.action || '').trim().toLowerCase();

    let result;

    switch (action) {
      case 'dashboard':
        result = getMonthlyBillingPageData(
          String(params.month || ''),
          String(params.block || 'ALL')
        );
        break;

      case 'paymentsummary':
        result = getPaymentSummaryData_(String(params.month || ''));
        break;

      case 'generate':
        result = generateMonthlyBillingFromWebApp(params.year, params.month);
        break;

      case 'updatepaid':
        result = updateMonthlyBillingPaid_(
          params.rowNumber,
          params.category,
          params.paid
        );
        break;

      case 'recordpayment':
        result = recordResidentPayment({
          unit: params.unit,
          billingMonth: params.billingMonth,
          category: params.category,
          amount: params.amount,
          paymentMethod: params.paymentMethod,
          reference: params.reference
        });
        break;

      case 'getbalance':
        result = getResidentBillingBalances(
          params.unit,
          params.billingMonth || params.month
        );
        break;

      case 'updatebill':
        result = updateMonthlyBillingRow_(params);
        break;

      case 'lockbills':
        result = setMonthlyBillingLock_(params, 'LOCKED');
        break;

      case 'unlockbills':
        result = setMonthlyBillingLock_(params, 'DRAFT');
        break;

      default:
        result = { success: false, message: 'Action tidak dikenali.' };
    }

    return webAppOutput_(result, params.callback);

  } catch (error) {
    return webAppOutput_({
      success: false,
      message: error.message || String(error)
    }, e && e.parameter ? e.parameter.callback : '');
  }
}

/**
 * Output JSON atau JSONP.
 */
function webAppOutput_(data, callback) {
  const json = JSON.stringify(data).replace(/</g, '\\u003c');

  if (callback) {
    callback = String(callback);

    if (!/^[a-zA-Z_$][a-zA-Z0-9_$]*(\.[a-zA-Z_$][a-zA-Z0-9_$]*)*$/.test(callback)) {
      throw new Error('Callback tidak sah.');
    }

    return ContentService
      .createTextOutput(callback + '(' + json + ');')
      .setMimeType(ContentService.MimeType.JAVASCRIPT);
  }

  return ContentService
    .createTextOutput(json)
    .setMimeType(ContentService.MimeType.JSON);
}


/**
 * Ringkasan kutipan dan transaksi untuk halaman utama.
 * Jumlah kutipan diambil daripada Payment Records (bayaran sebenar diterima),
 * manakala baki bil dikira berasingan daripada Pembayaran + Payment Allocations.
 */
function getPaymentSummaryData_(billingMonth) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const recordsSheet = ss.getSheetByName('Payment Records');
  const billsSheet = ss.getSheetByName('Pembayaran');
  const allocationsSheet = ss.getSheetByName('Payment Allocations');
  const creditSheet = ss.getSheetByName('Resident Credit');

  if (!recordsSheet) throw new Error('Sheet Payment Records tidak dijumpai.');
  if (!billsSheet) throw new Error('Sheet Pembayaran tidak dijumpai.');

  const month = billingMonth || Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM');
  const records = recordsSheet.getDataRange().getValues();
  const recordHeaders = (records[0] || []).map(v => String(v).trim());
  const ri = {}; recordHeaders.forEach((h, i) => ri[h] = i);
  ['Payment Date', 'Billing Month', 'Unit', 'Category', 'Amount Received'].forEach(h => {
    if (ri[h] === undefined) throw new Error('Header Payment Records tidak lengkap: ' + h);
  });

  const categoryLabels = { bulanan: 'Bulanan', extra: 'Extra', parking: 'Parking', penambahan: 'Penambahan' };
  const categoryTotals = { bulanan: 0, extra: 0, parking: 0, penambahan: 0 };
  const recent = [];
  let totalReceived = 0;
  let transactionCount = 0;

  records.slice(1).forEach(row => {
    const rowMonth = paymentAllocNormalizeMonth_(row[ri['Billing Month']]);
    if (rowMonth !== month) return;
    const amount = Number(row[ri['Amount Received']] || 0);
    const category = String(row[ri['Category']] || '').trim().toLowerCase();
    totalReceived += amount;
    transactionCount++;
    if (Object.prototype.hasOwnProperty.call(categoryTotals, category)) categoryTotals[category] += amount;
    const dateValue = row[ri['Payment Date']];
    const dateText = dateValue instanceof Date
      ? Utilities.formatDate(dateValue, Session.getScriptTimeZone(), 'dd/MM/yyyy HH:mm')
      : String(dateValue || '');
    const sortTime = dateValue instanceof Date ? dateValue.getTime() : new Date(dateValue).getTime();
    recent.push({
      _sortTime: isNaN(sortTime) ? 0 : sortTime,
      date: dateText,
      unit: String(row[ri['Unit']] || ''),
      category: categoryLabels[category] || category,
      amount: amount,
      name: ri['Nama Penduduk'] === undefined ? '' : String(row[ri['Nama Penduduk']] || ''),
      reference: ri['Payment ID'] === undefined ? '' : String(row[ri['Payment ID']] || '')
    });
  });

  const billValues = billsSheet.getDataRange().getValues();
  const bh = (billValues[0] || []).map(v => String(v).trim());
  const bi = {}; bh.forEach((h, i) => bi[h] = i);
  const allocationRows = allocationsSheet && allocationsSheet.getLastRow() > 1
    ? paymentAllocReadObjects_(allocationsSheet) : [];
  let billedAmount = 0;
  let outstandingAmount = 0;
  let billCount = 0;
  let paidBillCount = 0;

  billValues.slice(1).forEach(row => {
    if (paymentAllocNormalizeMonth_(row[bi['Billing Month']]) !== month || !row[bi['Unit']]) return;
    billCount++;
    const unit = String(row[bi['Unit']] || '').trim().toUpperCase();
    const amounts = {
      bulanan: Number(row[bi['Bulanan Amount']] || 0),
      extra: Number(row[bi['Extra Amount']] || 0),
      parking: Number(row[bi['Parking Amount']] || 0),
      penambahan: Number(row[bi['Penambahan Amount']] || 0)
    };
    const paidHeaders = { bulanan: 'Bulanan Paid', extra: 'Extra Paid', parking: 'Parking Paid', penambahan: 'Penambahan Paid' };
    let rowOutstanding = 0;
    Object.keys(amounts).forEach(category => {
      const isPaid = bi[paidHeaders[category]] !== undefined && webAppBoolean_(row[bi[paidHeaders[category]]]);
      const allocated = allocationRows.reduce((sum, item) => {
        return sum + (String(item.Unit || '').trim().toUpperCase() === unit &&
          String(item.Category || '').trim().toLowerCase() === category &&
          paymentAllocNormalizeMonth_(item['Billing Month']) === month
          ? Number(item['Allocated Amount'] || 0) : 0);
      }, 0);
      const original = amounts[category];
      billedAmount += original;
      if (!isPaid) rowOutstanding += Math.max(0, original - allocated);
    });
    outstandingAmount += rowOutstanding;
    if (rowOutstanding <= 0.009) paidBillCount++;
  });

  let residentCredit = 0;
  if (creditSheet && creditSheet.getLastRow() > 1) {
    const creditValues = creditSheet.getDataRange().getValues();
    const ch = creditValues[0].map(v => String(v).trim());
    const ci = ch.indexOf('Credit Balance');
    if (ci >= 0) creditValues.slice(1).forEach(row => residentCredit += Number(row[ci] || 0));
  }

  recent.sort((a, b) => b._sortTime - a._sortTime);
  const recentPayments = recent.slice(0, 10).map(item => { delete item._sortTime; return item; });
  return {
    success: true,
    month: month,
    summary: {
      totalReceived: Math.round(totalReceived * 100) / 100,
      transactionCount: transactionCount,
      billedAmount: Math.round(billedAmount * 100) / 100,
      outstandingAmount: Math.round(outstandingAmount * 100) / 100,
      residentCredit: Math.round(residentCredit * 100) / 100,
      billCount: billCount,
      paidBillCount: paidBillCount,
      unpaidBillCount: Math.max(0, billCount - paidBillCount)
    },
    categories: categoryTotals,
    recentPayments: recentPayments
  };
}

/**
 * Pastikan kolum Remark tersedia di hujung selepas Status.
 * Tidak mengubah atau memadam data sedia ada.
 */
function webAppEnsureRemarkColumn_(sheet) {
  const lastColumn = sheet.getLastColumn();
  if (lastColumn < 1) throw new Error('Sheet Pembayaran belum mempunyai header.');

  const headers = sheet.getRange(1, 1, 1, lastColumn)
    .getValues()[0]
    .map(value => String(value).trim());

  const required = [
    'Billing Month', 'Block', 'Unit', 'Nama Penduduk',
    'Bulanan Amount', 'Extra Amount', 'Parking Amount', 'Penambahan Amount',
    'Bulanan Paid', 'Extra Paid', 'Parking Paid', 'Penambahan Paid', 'Status'
  ];

  const missing = required.filter(header => !headers.includes(header));
  if (missing.length) {
    throw new Error('Header Pembayaran tidak lengkap: ' + missing.join(', '));
  }

  if (!headers.includes('Remark')) {
    const statusColumn = headers.indexOf('Status') + 1;
    sheet.insertColumnAfter(statusColumn);
    sheet.getRange(1, statusColumn + 1).setValue('Remark');
  }

  const updatedLastColumn = sheet.getLastColumn();
  return sheet.getRange(1, 1, 1, updatedLastColumn)
    .getValues()[0]
    .map(value => String(value).trim());
}

/**
 * Ambil data dashboard dan senarai bil.
 */
function getMonthlyBillingPageData(billingMonth, selectedBlock) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const paymentSheet = ss.getSheetByName('Pembayaran');
  const blocksSheet = ss.getSheetByName('Blocks');

  if (!paymentSheet) throw new Error('Sheet Pembayaran tidak dijumpai.');
  if (!blocksSheet) throw new Error('Sheet Blocks tidak dijumpai.');

  const headers = webAppEnsureRemarkColumn_(paymentSheet);
  const values = paymentSheet.getDataRange().getValues();
  const index = {};
  headers.forEach((header, i) => index[header] = i);

  // Ambil rekod agihan sekali sahaja untuk mengira baki dan Remark secara automatik.
  const allocationSheets = paymentAllocEnsureSheets_(ss);
  const allocationRows = paymentAllocReadObjects_(allocationSheets.allocations);

  const blocks = webAppGetActiveBlocks_(blocksSheet);
  const rows = [];

  let totalBills = 0;
  let totalAmount = 0;
  let totalPaidCategories = 0;
  let totalCategories = 0;
  let draftCount = 0;
  let lockedCount = 0;

  for (let i = 1; i < values.length; i++) {
    const row = values[i];

    const month = webAppFormatMonth_(row[index['Billing Month']]);
    const block = String(row[index['Block']] || '').trim();
    const status = String(row[index['Status']] || '').trim().toUpperCase();

    if (billingMonth && month !== billingMonth) continue;
    if (selectedBlock && selectedBlock !== 'ALL' && webAppNormalizeBlock_(block) !== webAppNormalizeBlock_(selectedBlock)) continue;
    if (!row[index['Unit']]) continue;

    const amounts = {
      bulanan: webAppNumber_(row[index['Bulanan Amount']]),
      extra: webAppNumber_(row[index['Extra Amount']]),
      parking: webAppNumber_(row[index['Parking Amount']]),
      penambahan: webAppNumber_(row[index['Penambahan Amount']])
    };

    const paid = {
      bulanan: webAppBoolean_(row[index['Bulanan Paid']]),
      extra: webAppBoolean_(row[index['Extra Paid']]),
      parking: webAppBoolean_(row[index['Parking Paid']]),
      penambahan: webAppBoolean_(row[index['Penambahan Paid']])
    };

    const amount = amounts.bulanan + amounts.extra + amounts.parking + amounts.penambahan;
    const paidCount = Object.values(paid).filter(Boolean).length;
    const autoRemark = webAppBuildAutoRemark_(
      String(row[index['Unit']] || '').trim().toUpperCase(),
      month,
      amounts,
      paid,
      allocationRows
    );

    // Remark ialah maklumat terbitan daripada baki FIFO; amaun asal E:H tidak disentuh.
    if (index['Remark'] !== undefined && String(row[index['Remark']] || '') !== autoRemark) {
      paymentSheet.getRange(i + 1, index['Remark'] + 1).setValue(autoRemark);
    }

    totalBills++;
    totalAmount += amount;
    totalPaidCategories += paidCount;
    totalCategories += 4;

    if (status === 'LOCKED') lockedCount++;
    else draftCount++;

    rows.push({
      rowNumber: i + 1,
      billingMonth: month,
      block: block,
      unit: String(row[index['Unit']] || ''),
      name: String(row[index['Nama Penduduk']] || ''),
      bulanan: amounts.bulanan,
      extra: amounts.extra,
      parking: amounts.parking,
      penambahan: amounts.penambahan,
      total: amount,
      paid: paid,
      status: status || 'DRAFT',
      remark: autoRemark
    });
  }

  return {
    success: true,
    billingMonth: billingMonth || '',
    blocks: blocks,
    rows: rows,
    summary: {
      totalBills: totalBills,
      totalAmount: totalAmount,
      draftCount: draftCount,
      lockedCount: lockedCount,
      paidCategories: totalPaidCategories,
      totalCategories: totalCategories
    }
  };
}

/**
 * Bina Remark berdasarkan baki sebenar setiap kategori bagi bulan tersebut.
 * Bayaran yang diagih FIFO dikira melalui Payment Allocations, bukan checkbox semata-mata.
 */
function webAppBuildAutoRemark_(unit, billingMonth, amounts, paid, allocationRows) {
  const labels = {
    bulanan: 'Bulanan',
    extra: 'Extra',
    parking: 'Parking',
    penambahan: 'Penambahan'
  };
  const outstanding = [];

  Object.keys(labels).forEach(category => {
    const original = Number(amounts[category] || 0);
    if (original <= 0) return;

    // Checkbox Paid menandakan kategori ini telah dijelaskan secara manual.
    // Jangan paparkan sebagai tunggakan walaupun tiada rekod Payment Allocations.
    if (paid && paid[category] === true) return;

    const allocated = allocationRows.reduce((sum, item) => {
      const sameUnit = String(item.Unit || '').trim().toUpperCase() === unit;
      const sameCategory = String(item.Category || '').trim().toLowerCase() === category;
      const sameMonth = paymentAllocNormalizeMonth_(item['Billing Month']) === billingMonth;
      return sum + (sameUnit && sameCategory && sameMonth
        ? Number(item['Allocated Amount'] || 0)
        : 0);
    }, 0);

    const balance = Math.max(0, Math.round((original - allocated + Number.EPSILON) * 100) / 100);
    if (balance > 0.009) outstanding.push(labels[category] + ' RM' + balance.toFixed(2));
  });

  return outstanding.length ? outstanding.join(' · ') : 'Selesai';
}

/**
 * Simpan status checkbox kategori pembayaran.
 */
function updateMonthlyBillingPaid_(rowNumber, category, paidValue) {
  const row = Number(rowNumber);
  if (!Number.isInteger(row) || row < 2) throw new Error('Nombor rekod tidak sah.');

  const columns = {
    bulanan: { paid: 9, amount: 5 },
    extra: { paid: 10, amount: 6 },
    parking: { paid: 11, amount: 7 },
    penambahan: { paid: 12, amount: 8 }
  };

  const selected = columns[String(category || '').toLowerCase()];
  if (!selected) throw new Error('Kategori pembayaran tidak sah.');

  const paid = String(paidValue).toLowerCase() === 'true';
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Pembayaran');
  if (!sheet) throw new Error('Sheet Pembayaran tidak dijumpai.');

  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    if (row > sheet.getLastRow()) throw new Error('Rekod pembayaran tidak dijumpai.');

    const amount = Number(sheet.getRange(row, selected.amount).getValue()) || 0;
    if (paid && amount <= 0) {
      throw new Error('Kategori ini bernilai RM0.00 dan tidak boleh ditandakan sebagai dibayar.');
    }

    sheet.getRange(row, selected.paid).setValue(paid);
  } finally {
    lock.releaseLock();
  }

  return { success: true, rowNumber: row, category: category, paid: paid };
}

/**
 * Simpan amaun dan remark melalui butang Edit.
 * Amaun hanya boleh diubah ketika status DRAFT.
 */
function updateMonthlyBillingRow_(params) {
  const row = Number(params.rowNumber);
  if (!Number.isInteger(row) || row < 2) throw new Error('Nombor rekod tidak sah.');

  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Pembayaran');
  if (!sheet) throw new Error('Sheet Pembayaran tidak dijumpai.');

  const headers = webAppEnsureRemarkColumn_(sheet);
  const index = {};
  headers.forEach((header, i) => index[header] = i + 1);

  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    if (row > sheet.getLastRow()) throw new Error('Rekod pembayaran tidak dijumpai.');

    const status = String(sheet.getRange(row, index['Status']).getValue() || '')
      .trim().toUpperCase();
    if (status === 'LOCKED') {
      throw new Error('Bil LOCKED tidak boleh diubah. Tukar status kepada DRAFT terlebih dahulu.');
    }

    const fields = [
      ['bulanan', 'Bulanan Amount'],
      ['extra', 'Extra Amount'],
      ['parking', 'Parking Amount'],
      ['penambahan', 'Penambahan Amount']
    ];

    fields.forEach(([param, header]) => {
      const value = Number(params[param]);
      if (!Number.isFinite(value) || value < 0) {
        throw new Error('Amaun ' + param + ' tidak sah.');
      }
      sheet.getRange(row, index[header]).setValue(value);
    });

    sheet.getRange(row, index['Remark']).setValue(String(params.remark || '').trim());
    SpreadsheetApp.flush();

  } finally {
    lock.releaseLock();
  }

  return { success: true, message: 'Bil berjaya dikemaskini.' };
}


/**
 * Tukar status LOCKED / DRAFT untuk bulan dan block yang dipilih.
 * Jika block = ALL, tindakan dikenakan kepada semua block bulan tersebut.
 */
function setMonthlyBillingLock_(params, targetStatus) {
  const billingMonth = String(params.month || '').trim();
  const selectedBlock = String(params.block || 'ALL').trim();
  if (!/^\d{4}-\d{2}$/.test(billingMonth)) throw new Error('Bulan bil tidak sah.');

  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Pembayaran');
  if (!sheet) throw new Error('Sheet Pembayaran tidak dijumpai.');

  const headers = webAppEnsureRemarkColumn_(sheet);
  const index = {};
  headers.forEach((header, i) => index[header] = i + 1);
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return { success: true, updatedRecords: 0, message: 'Tiada rekod bil untuk dikemaskini.' };

  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  let updated = 0;
  try {
    const values = sheet.getRange(2, 1, lastRow - 1, sheet.getLastColumn()).getValues();
    const monthCol = index['Billing Month'] - 1;
    const blockCol = index['Block'] - 1;
    const statusCol = index['Status'] - 1;

    const statusValues = values.map(row => [row[statusCol]]);
    values.forEach((row, i) => {
      if (webAppFormatMonth_(row[monthCol]) !== billingMonth) return;
      if (selectedBlock !== 'ALL' && webAppNormalizeBlock_(row[blockCol]) !== webAppNormalizeBlock_(selectedBlock)) return;
      const current = String(row[statusCol] || 'DRAFT').trim().toUpperCase();
      if (current === targetStatus) return;
      statusValues[i][0] = targetStatus;
      updated++;
    });
    if (updated > 0) {
      sheet.getRange(2, index['Status'], statusValues.length, 1).setValues(statusValues);
      SpreadsheetApp.flush();
    }
  } finally {
    lock.releaseLock();
  }

  return {
    success: true,
    updatedRecords: updated,
    message: updated + ' rekod bil berjaya di-' + (targetStatus === 'LOCKED' ? 'LOCK.' : 'UNLOCK.')
  };
}

function webAppNormalizeBlock_(value) {
  const block = String(value || '').trim().toUpperCase();
  return /^\d+$/.test(block) ? block.padStart(2, '0') : block;
}

/**
 * Jana bil daripada GitHub Pages.
 */
function generateMonthlyBillingFromWebApp(year, month) {
  year = Number(year);
  month = Number(month);

  if (!Number.isInteger(year) || year < 2000 || year > 2100) {
    throw new Error('Tahun tidak sah.');
  }

  if (!Number.isInteger(month) || month < 1 || month > 12) {
    throw new Error('Bulan tidak sah.');
  }

  if (typeof generateMonthlyBilling !== 'function') {
    throw new Error('Fungsi generateMonthlyBilling() tidak dijumpai. Semak MonthlyBillingService.gs.');
  }

  return generateMonthlyBilling(year, month);
}

/**
 * Baca blok aktif.
 */
function webAppGetActiveBlocks_(sheet) {
  const values = sheet.getDataRange().getValues();
  if (values.length < 2) return [];

  const headers = values[0].map(h => String(h).trim());
  const codeIndex = headers.indexOf('Block Code');
  const nameIndex = headers.indexOf('Block Name');
  const statusIndex = headers.indexOf('Status');
  const sortIndex = headers.indexOf('Sort Order');

  if (codeIndex < 0 || statusIndex < 0) {
    throw new Error('Kolum Block Code atau Status tiada dalam sheet Blocks.');
  }

  return values.slice(1)
    .filter(row => String(row[statusIndex] || '').trim().toUpperCase() === 'ACTIVE')
    .map(row => ({
      code: String(row[codeIndex] || '').trim(),
      name: nameIndex >= 0 ? String(row[nameIndex] || row[codeIndex] || '').trim() : String(row[codeIndex] || '').trim(),
      sort: sortIndex >= 0 ? Number(row[sortIndex]) || 999 : 999
    }))
    .filter(block => block.code)
    .sort((a, b) => a.sort - b.sort);
}

function webAppFormatMonth_(value) {
  if (value instanceof Date && !isNaN(value.getTime())) {
    return Utilities.formatDate(value, Session.getScriptTimeZone(), 'yyyy-MM');
  }

  const text = String(value || '').trim();
  if (/^\d{4}-\d{2}$/.test(text)) return text;

  if (text) {
    const date = new Date(text);
    if (!isNaN(date.getTime())) {
      return Utilities.formatDate(date, Session.getScriptTimeZone(), 'yyyy-MM');
    }
  }

  return text;
}

function webAppNumber_(value) {
  const number = Number(value);
  return Number.isFinite(number) ? number : 0;
}

function webAppBoolean_(value) {
  return value === true || String(value).trim().toUpperCase() === 'TRUE';
}
