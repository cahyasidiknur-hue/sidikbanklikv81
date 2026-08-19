/**
 * SIDIKBank Google Sheets Logger v9.0.16
 *
 * IMPORTANT:
 * - URL Web App /exec tetap sama setelah deployment versi baru.
 * - SPREADSHEET_ID boleh disimpan di Script Properties; fallback ke ID di bawah
 *   dipakai agar deployment lama tetap bekerja.
 * - TRANSFER sukses otomatis membuat MUTASI + SALDO.
 * - Sesama bank (internal): membuat mutasi OUT pengirim + IN penerima.
 * - Antar bank (interbank): membuat mutasi OUT pengirim saja.
 * - Fee dan saldo diambil dari payload transaksi server, bukan dihitung ulang
 *   di Google Sheets.
 * - BI-FAST didukung sebagai jenis/method transaksi dan dicatat real-time.
 * - Google Sheets tidak menjadi koneksi langsung ke jaringan BI-FAST; eksekusi
 *   dana tetap membutuhkan API bank/PSP BI-FAST yang sah.
 */

const SPREADSHEET_ID = '1xRlDys0osC60EHhXu4p0DT7EL8KfHY73Eo32ZmquE_s';
const LOGGER_VERSION = '9.1.2';
const DEFAULT_TIMEZONE = 'Asia/Jakarta';

const SHEETS = {
  LOGIN: 'Login History',
  DEVICE: 'Device Logs',
  IP: 'IP Logs',
  REGISTRASI: 'Registrasi',
  TRANSFER: 'Transfer',
  QRIS: 'QRIS',
  MUTASI: 'Mutasi Bank',
  SALDO: 'Saldo Rekening',
  PASSWORD: 'Password History',
  PIN: 'PIN History',
  PROFILE: 'Profile History',
  BI_FAST: 'BI-FAST',
  REALTIME: 'Online Status'
};

const HEADERS = {
  LOGIN: ['Waktu','Reference','Status','User ID','Email','Username','Nomor Rekening','Device ID','Device Name','User Agent','IP Address','Message','Event'],
  DEVICE: ['Waktu','User ID','Email','Device ID','Device Name','User Agent','IP Address','Event'],
  IP: ['Waktu','User ID','Email','IP Address','Status','Device ID','User Agent','Event'],
  REGISTRASI: ['Waktu','Reference','Status','User ID','Email','Username','No. Telepon','Nama Lengkap','Nomor Rekening','Bahasa','Nomor Kartu (Masked)','IP Address','Device ID','Message','Event'],
  TRANSFER: ['Waktu','Reference','Dari Rekening','Ke Rekening','Jumlah','Saldo Pengirim','Saldo Penerima','Status','Fee','Jenis Transfer','Bank Code','Method','Description','Event'],
  QRIS: ['Waktu','Reference','From Account','To Account','Merchant','Amount','Balance','Status','Fee','Method','Description','Event'],
  MUTASI: ['Waktu','Event','Reference','Type','Direction','Dari Rekening','Ke Rekening','Rekening Mutasi','Jumlah','Saldo','Status','Fee','Merchant','Description','Jenis Transfer','Bank Code','Method'],
  SALDO: ['Waktu','Nomor Rekening','Saldo','Reference','Status','Sumber','Event'],
  PASSWORD: ['Waktu','Reference','Action','Status','User ID','Email','IP Address','Message','Event'],
  PIN: ['Waktu','Reference','Action','Status','User ID','Email','Nomor Rekening','Display Mode','Bahasa','IP Address','Message','Event'],
  PROFILE: ['Waktu','Reference','Status','User ID','Email','Username','Nama Lengkap','No. Telepon','Nomor Rekening','Bahasa','Display Mode','Nomor Kartu (Masked)','IP Address','Message','Event'],
  BI_FAST: ['Waktu','Reference','Dari Rekening','Ke Rekening','Jumlah','Saldo Pengirim','Status','Fee','Bank Code','Method','Description','Event'],
  REALTIME: ['Waktu','Status','Last Event','Last Reference','Last Transaction','Latency (ms)','Message','Event']
};


/**
 * Otomatis dijalankan saat spreadsheet dibuka.
 * Semua sheet logger diperiksa, dibuat jika belum ada, lalu dirapikan.
 * Tidak perlu menjalankan repairLoggerSheets() secara manual.
 */
function onOpen(e) {
  try {
    autoMaintainAllSheets_();
    SpreadsheetApp.getUi().createMenu('SIDIKBank')
      .addItem('Rapikan Semua Sheet', 'repairLoggerSheets')
      .addItem('Pasang Dropdown Semua Sheet', 'applyAllDropdowns')
      .addToUi();
  } catch (error) {
    console.error('onOpen: ' + (error && error.stack ? error.stack : error));
  }
}

/**
 * Otomatis merapikan sheet yang sedang diedit.
 * Dipakai sebagai simple trigger sehingga tidak membutuhkan tombol/perintah.
 */
function onEdit(e) {
  try {
    if (!e || !e.range) return;
    const sheet = e.range.getSheet();
    const managedNames = Object.keys(SHEETS).map(function(k) { return SHEETS[k]; });
    if (managedNames.indexOf(sheet.getName()) === -1) return;

    const key = Object.keys(SHEETS).filter(function(k) { return SHEETS[k] === sheet.getName(); })[0];
    if (!key || !HEADERS[key]) return;

    // Pastikan schema, dropdown, format nominal, filter, freeze, dan warna
    // tetap benar setelah pengguna mengedit data secara manual.
    ensureHeaders(sheet, HEADERS[key]);
    SpreadsheetApp.flush();
  } catch (error) {
    console.error('onEdit: ' + (error && error.stack ? error.stack : error));
  }
}

/**
 * Pemeriksaan otomatis seluruh sheet. Aman dijalankan berulang kali.
 */
function autoMaintainAllSheets_() {
  const ss = getSpreadsheet();
  try { ss.setSpreadsheetLocale('en_US'); } catch (_) {}

  Object.keys(SHEETS).forEach(function(key) {
    getSheet(ss, key);
  });

  SpreadsheetApp.flush();
}

/**
 * Memasang data-validation dropdown pada seluruh sheet logger.
 * Google Apps Script tidak menyediakan API untuk menekan tombol UI
 * "Convert to dropdowns" milik Google Sheets. requireValueInList() adalah
 * implementasi resmi yang menghasilkan dropdown yang sama dan otomatis.
 */
function applyAllDropdowns() {
  const ss = getSpreadsheet();
  Object.keys(SHEETS).forEach(function(key) {
    const sheet = getSheet(ss, key);
    applySheetDropdowns(sheet);
    applyDropdownColors(sheet);
    applySheetFilter(sheet, HEADERS[key].length);
  });
  SpreadsheetApp.flush();
  return {
    success: true,
    version: LOGGER_VERSION,
    message: 'Dropdown otomatis aktif pada semua sheet yang memiliki kolom pilihan.',
    timestamp: new Date().toISOString()
  };
}

function doGet(e) {
  try {
    const ss = getSpreadsheet();
    const action = e && e.parameter ? String(e.parameter.action || '').toLowerCase() : '';
    const started = Date.now();
    if (action === 'realtime' || action === 'heartbeat' || action === 'health') {
      const rt = getSheet(ss, 'REALTIME');
      const last = getRealtimeLastRow(rt);
      const latency = Date.now() - started;
      rt.getRange(2, 1, 1, HEADERS.REALTIME.length).setValues([[
        new Date(), 'ONLINE',
        last.event || 'HEARTBEAT',
        last.reference || '',
        last.transaction || '',
        latency,
        'Google Sheets Logger online',
        'HEARTBEAT'
      ]]);
      SpreadsheetApp.flush();
      return jsonResponse({
        success: true,
        service: 'SIDIKBank Google Sheets Logger',
        version: LOGGER_VERSION,
        status: 'online',
        realtime: true,
        heartbeat: true,
        latencyMs: latency,
        spreadsheet: ss.getName(),
        spreadsheetId: ss.getId(),
        sheets: Object.keys(SHEETS).map(function(key) { return SHEETS[key]; }),
        timestamp: new Date().toISOString()
      });
    }
    return jsonResponse({
      success: true,
      service: 'SIDIKBank Google Sheets Logger',
      version: LOGGER_VERSION,
      status: 'online',
      spreadsheet: ss.getName(),
      spreadsheetId: ss.getId(),
      timestamp: new Date().toISOString()
    });
  } catch (error) {
    return jsonResponse({
      success: false,
      service: 'SIDIKBank Google Sheets Logger',
      version: LOGGER_VERSION,
      error: String(error.message || error)
    });
  }
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    const data = parseRequest(e);
    if (!data || Object.keys(data).length === 0) {
      throw new Error('POST data tidak ditemukan');
    }

    const event = resolveEvent(data);
    // PASSWORD is a first-class audit event. It must be accepted before any
    // sheet lookup so reset/change-password requests are never rejected.
    const allowedEvents = ['LOGIN','TRANSFER','BI_FAST','QRIS','MUTASI','SALDO','REGISTRASI','PASSWORD','PIN','PROFILE','DEVICE_LOGS','IP_LOGS','MUTASI_BATCH'];
    if (allowedEvents.indexOf(event) === -1) {
      throw new Error('Event tidak valid: ' + event);
    }
    const ss = getSpreadsheet();

    lock.waitLock(15000);

    // Tulis event utama hanya sekali per reference.
    const reference = String(data.reference || '').trim();
    // MUTASI_BATCH is a transport wrapper, not a row to store itself.
    const mainSheet = event === 'MUTASI_BATCH' ? getSheet(ss, 'MUTASI') : (event === 'DEVICE_LOGS' ? getSheet(ss, 'DEVICE') : (event === 'IP_LOGS' ? getSheet(ss, 'IP') : getSheet(ss, event)));
    if (event === 'REGISTRASI') {
      // Registration is upserted by user/email so PENDING can become SUCCESS
      // and receive the bank account number once the banking account exists.
      upsertRegistration(ss, data);
    } else if (event === 'PASSWORD') {
      // Password events are written by writePasswordEvent() below.
      // Do not append a generic MUTASI row to Password History.
    } else if (event !== 'MUTASI_BATCH' && event !== 'DEVICE_LOGS' && event !== 'IP_LOGS' && event !== 'PROFILE' && (!reference || !hasReference(mainSheet, reference))) {
      mainSheet.appendRow(buildMainRow(event, data));
    }

    let mutationCreated = false;
    let mutationCount = 0;

    if (event === 'LOGIN') {
      writeLoginCompanionLogs(ss, data);
    } else if (event === 'PASSWORD') {
      writePasswordEvent(ss, data);
    } else if (event === 'PIN') {
      writePinEvent(ss, data);
    } else if (event === 'PROFILE') {
      writeProfileEvent(ss, data);
    } else if (event === 'DEVICE_LOGS') {
      writeDeviceEvent(ss, data);
    } else if (event === 'IP_LOGS') {
      writeIpEvent(ss, data);
    } else if (event === 'SALDO') {
      const result = writeBalanceSnapshot(ss, data);
      mutationCreated = result.created;
      mutationCount = result.count;
    } else if (event === 'BI_FAST' && isSuccess(data.status)) {
      const result = writeBiFastMutation(ss, data);
      mutationCreated = result.created;
      mutationCount = result.count;
      updateRealtimeStatus(ss, event, reference, data);
    } else if (event === 'TRANSFER' && isSuccess(data.status)) {
      const result = writeTransferMutations(ss, data);
      mutationCreated = result.created;
      mutationCount = result.count;
    } else if (event === 'QRIS' && isSuccess(data.status)) {
      const result = writeQrisMutation(ss, data);
      mutationCreated = result.created;
      mutationCount = result.count;
    } else if (event === 'MUTASI' && isSuccess(data.status)) {
      const result = writeGenericMutation(ss, data);
      mutationCreated = result.created;
      mutationCount = result.count;
    } else if (event === 'MUTASI_BATCH') {
      const result = writeMutationBatch(ss, Array.isArray(data.items) ? data.items : []);
      mutationCreated = result.created;
      mutationCount = result.count;
    }

    updateRealtimeStatus(ss, event, reference, data);
    SpreadsheetApp.flush();

    return jsonResponse({
      success: true,
      service: 'SIDIKBank Google Sheets Logger',
      version: LOGGER_VERSION,
      event: event,
      sheet: mainSheet.getName(),
      reference: reference,
      mutationCreated: mutationCreated,
      mutationCount: mutationCount,
      timestamp: new Date().toISOString()
    });
  } catch (error) {
    console.error(error && error.stack ? error.stack : error);
    return jsonResponse({
      success: false,
      service: 'SIDIKBank Google Sheets Logger',
      version: LOGGER_VERSION,
      error: String(error && error.message ? error.message : error),
      timestamp: new Date().toISOString()
    });
  } finally {
    try { lock.releaseLock(); } catch (_) {}
  }
}

function getSpreadsheet() {
  const propertyId = String(PropertiesService.getScriptProperties().getProperty('SPREADSHEET_ID') || '').trim();
  const id = propertyId || SPREADSHEET_ID;
  if (!id) throw new Error('SPREADSHEET_ID belum dikonfigurasi.');

  try {
    return SpreadsheetApp.openById(id);
  } catch (error) {
    throw new Error('Gagal membuka Spreadsheet ' + id + ': ' + error.message);
  }
}

function createAllSheets() {
  const ss = getSpreadsheet();
  if (!ss) throw new Error('Spreadsheet tidak tersedia. Periksa SPREADSHEET_ID.');

  const created = [];
  Object.keys(SHEETS).forEach(function(key) {
    const existed = !!ss.getSheetByName(SHEETS[key]);
    getSheet(ss, key);
    if (!existed) created.push(SHEETS[key]);
  });

  SpreadsheetApp.flush();
  return {
    success: true,
    version: LOGGER_VERSION,
    spreadsheetId: ss.getId(),
    created: created,
    sheets: Object.keys(SHEETS).map(function(key) { return SHEETS[key]; }),
    timestamp: new Date().toISOString()
  };
}

/**
 * Repair/migrate all logger sheets to the current canonical schema.
 * Safe to run repeatedly; it does not intentionally delete rows.
 */
function repairLoggerSheets() {
  // Nominal selalu ditampilkan dengan pemisah ribuan koma: 50,000.
  try { SpreadsheetApp.getActive().setSpreadsheetLocale('en_US'); } catch (e) {}
  const ss = getSpreadsheet();
  const result = [];
  Object.keys(SHEETS).forEach(function(key) {
    const sheet = getSheet(ss, key);
    result.push({ key: key, name: sheet.getName(), rows: sheet.getLastRow(), columns: sheet.getLastColumn() });
  });
  SpreadsheetApp.flush();
  return { success: true, version: LOGGER_VERSION, spreadsheetId: ss.getId(), sheets: result };
}

function getSheet(ss, event) {
  const name = SHEETS[event] || SHEETS.MUTASI;
  const key = event === 'SALDO' ? 'SALDO' : (HEADERS[event] ? event : 'MUTASI');
  let sheet = ss.getSheetByName(name);

  if (!sheet) {
    sheet = ss.insertSheet(name);
    sheet.getRange(1, 1, 1, HEADERS[key].length).setValues([HEADERS[key]]);
    sheet.setFrozenRows(1);
  } else {
    ensureHeaders(sheet, HEADERS[key]);
  }
  return sheet;
}

function ensureHeaders(sheet, headers) {
  if (!sheet) throw new Error('Sheet kosong/tidak valid pada ensureHeaders().');
  if (!Array.isArray(headers) || !headers.length) throw new Error('Header kosong/tidak valid untuk sheet "' + sheet.getName() + '".');

  const expectedWidth = headers.length;
  const lastColumn = Math.max(sheet.getLastColumn(), 1);
  const lastRow = sheet.getLastRow();
  const current = sheet.getRange(1, 1, 1, lastColumn).getDisplayValues()[0].map(function(v) { return String(v || '').trim(); });
  const exact = expectedWidth === current.length && headers.every(function(h, i) { return current[i] === String(h).trim(); });

  // Header/data cells are logger output, never user-input validation cells.
  sheet.getRange(1, 1, Math.max(lastRow, 1), lastColumn).clearDataValidations();

  if (!exact) {
    const alias = {
      'Nomor Telepon': 'No. Telepon',
      'No Telepon': 'No. Telepon',
      'Phone': 'No. Telepon',
      'Card Number': 'Nomor Kartu (Masked)',
      'Nomor Kartu': 'Nomor Kartu (Masked)',
      'Masked Card': 'Nomor Kartu (Masked)',
      'User Email': 'Email',
      'Account Number': 'Nomor Rekening',
      'Rekening': 'Nomor Rekening'
    };
    const oldIndex = {};
    current.forEach(function(h, i) {
      if (h && oldIndex[h] === undefined) oldIndex[h] = i;
    });
    // Add alias positions without overwriting exact header matches.
    current.forEach(function(h, i) {
      const canonical = alias[h];
      if (canonical && oldIndex[canonical] === undefined) oldIndex[canonical] = i;
    });

    if (lastRow > 1) {
      const rows = sheet.getRange(2, 1, lastRow - 1, lastColumn).getValues();
      const migrated = rows.map(function(row) {
        return headers.map(function(h) {
          const idx = oldIndex[String(h).trim()];
          return idx === undefined ? '' : row[idx];
        });
      });

      // Rewrite only the canonical schema; this removes legacy H:L spill data
      // from sheets such as Saldo Rekening while preserving recognized fields.
      sheet.clearContents();
      sheet.getRange(1, 1, 1, expectedWidth).setValues([headers]);
      if (migrated.length) sheet.getRange(2, 1, migrated.length, expectedWidth).setValues(migrated);
    } else {
      sheet.getRange(1, 1, 1, expectedWidth).setValues([headers]);
    }
  }

  const nowLastColumn = Math.max(sheet.getLastColumn(), expectedWidth);
  if (nowLastColumn > expectedWidth) {
    sheet.getRange(1, expectedWidth + 1, Math.max(sheet.getLastRow(), 1), nowLastColumn - expectedWidth)
      .clearContent().clearFormat().clearDataValidations();
    // Delete truly empty trailing columns so the sheet's effective schema is
    // also clean when opened manually in Google Sheets.
    const maxCols = sheet.getMaxColumns();
    if (maxCols > expectedWidth) {
      try { sheet.deleteColumns(expectedWidth + 1, maxCols - expectedWidth); } catch (_) {}
    }
  }

  if (sheet.getLastRow() > 0) {
    sheet.getRange(1, 1, sheet.getLastRow(), expectedWidth).clearDataValidations();
  }
  formatLoggerSheet(sheet, headers);
  sheet.setFrozenRows(1);
}

function formatLoggerSheet(sheet, headers) {
  const width = headers.length;
  const lastRow = Math.max(sheet.getLastRow(), 1);
  const dataRows = Math.max(lastRow - 1, 0);
  const headerRange = sheet.getRange(1, 1, 1, width);
  const name = sheet.getName();

  // ============================================================
  // TABLE STYLE
  // ============================================================
  try { sheet.setHiddenGridlines(true); } catch (_) {}
  try { sheet.setFrozenRows(1); } catch (_) {}
  try { sheet.setFrozenColumns(0); } catch (_) {}
  try { sheet.setRowHeight(1, 34); } catch (_) {}
  try { sheet.getBandings().forEach(function(b) { b.remove(); }); } catch (_) {}
  try { sheet.setConditionalFormatRules([]); } catch (_) {}

  try { sheet.getParent().setSpreadsheetLocale('en_US'); } catch (_) {}

  headerRange
    .setFontFamily('Arial')
    .setFontSize(10)
    .setFontWeight('bold')
    .setFontColor('#FFFFFF')
    .setBackground('#17365D')
    .setHorizontalAlignment('center')
    .setVerticalAlignment('middle')
    .setWrapStrategy(SpreadsheetApp.WrapStrategy.WRAP)
    .setBorder(true, true, true, true, true, true, '#17365D', SpreadsheetApp.BorderStyle.SOLID);

  if (dataRows > 0) {
    const body = sheet.getRange(2, 1, dataRows, width);
    body
      .setFontFamily('Arial')
      .setFontSize(10)
      .setFontColor('#202124')
      .setVerticalAlignment('middle')
      .setHorizontalAlignment('left')
      .setBackground('#FFFFFF')
      .setBorder(false, false, true, false, false, false, '#D9E2F3', SpreadsheetApp.BorderStyle.SOLID);

    try { body.applyRowBanding(SpreadsheetApp.BandingTheme.LIGHT_GREY, false, false); } catch (_) {}
    try { sheet.setRowHeights(2, dataRows, 26); } catch (_) {}
  }

  // Default width, lalu spesifik per sheet.
  sheet.setColumnWidths(1, width, 120);
  sheet.setColumnWidth(1, 155);

  // ============================================================
  // NUMBER / TEXT FORMATS
  // Semua rekening/reference/IP dibuat teks agar tidak scientific notation.
  // Semua nominal menggunakan format 50,000.
  // ============================================================
  const maxDataRows = Math.max(sheet.getMaxRows() - 1, 1);
  function fmt(col, pattern) {
    try { sheet.getRange(2, col, maxDataRows, 1).setNumberFormat(pattern); } catch (_) {}
  }
  function textCols(cols) { cols.forEach(function(c) { fmt(c, '@'); }); }
  function moneyCols(cols) { cols.forEach(function(c) { fmt(c, '#,##0'); }); }

  fmt(1, 'dd/MM/yyyy HH:mm:ss');

  // ============================================================
  // PER-SHEET LAYOUT
  // ============================================================
  if (name === SHEETS.LOGIN) {
    textCols([2,4,5,6,7,8,9,10,11,12,13]);
    sheet.setColumnWidths(1, 13, 120);
    [155,190,210,190,155,135,155,150,260,155,220,105,105]
      .forEach(function(w, i) { sheet.setColumnWidth(i + 1, w); });
    if (dataRows) {
      sheet.getRange(2,1,dataRows,1).setHorizontalAlignment('center');
      sheet.getRange(2,3,dataRows,1).setHorizontalAlignment('center');
    }

  } else if (name === SHEETS.DEVICE) {
    textCols([2,3,4,5,6,7,8]);
    [155,190,210,180,180,300,170,120]
      .forEach(function(w, i) { sheet.setColumnWidth(i + 1, w); });
    if (dataRows) sheet.getRange(2,1,dataRows,1).setHorizontalAlignment('center');

  } else if (name === SHEETS.IP) {
    textCols([2,3,4,5,6,7,8]);
    [155,190,210,170,110,180,300,120]
      .forEach(function(w, i) { sheet.setColumnWidth(i + 1, w); });
    if (dataRows) sheet.getRange(2,1,dataRows,1).setHorizontalAlignment('center');

  } else if (name === SHEETS.REGISTRASI) {
    textCols([2,4,5,6,7,8,9,10,11,12,13,14,15]);
    [155,190,110,155,210,160,140,190,155,160,170,170,180,220,110]
      .forEach(function(w, i) { sheet.setColumnWidth(i + 1, w); });
    if (dataRows) {
      sheet.getRange(2,1,dataRows,1).setHorizontalAlignment('center');
      sheet.getRange(2,3,dataRows,1).setHorizontalAlignment('center');
    }

  } else if (name === SHEETS.TRANSFER) {
    textCols([2,3,4,11,12,13,14]);
    moneyCols([5,6,7,9]);
    [155,190,155,155,125,140,140,120,105,155,105,135,240,105]
      .forEach(function(w, i) { sheet.setColumnWidth(i + 1, w); });
    if (dataRows) {
      sheet.getRange(2,1,dataRows,1).setHorizontalAlignment('center');
      [5,6,7,9].forEach(function(c) { sheet.getRange(2,c,dataRows,1).setHorizontalAlignment('right'); });
      [8,10,12,14].forEach(function(c) { sheet.getRange(2,c,dataRows,1).setHorizontalAlignment('center'); });
    }

  } else if (name === SHEETS.QRIS) {
    textCols([2,3,4,5,10,11,12]);
    moneyCols([6,7,9]);
    [155,190,155,155,190,125,140,120,105,135,240,105]
      .forEach(function(w, i) { sheet.setColumnWidth(i + 1, w); });
    if (dataRows) {
      sheet.getRange(2,1,dataRows,1).setHorizontalAlignment('center');
      [6,7,9].forEach(function(c) { sheet.getRange(2,c,dataRows,1).setHorizontalAlignment('right'); });
      [8,10,12].forEach(function(c) { sheet.getRange(2,c,dataRows,1).setHorizontalAlignment('center'); });
    }

  } else if (name === SHEETS.BI_FAST) {
    textCols([2,3,4,9,10,11,12]);
    moneyCols([5,6,8]);
    [155,190,155,155,125,140,120,105,105,135,240,105]
      .forEach(function(w, i) { sheet.setColumnWidth(i + 1, w); });
    if (dataRows) {
      sheet.getRange(2,1,dataRows,1).setHorizontalAlignment('center');
      [5,6,8].forEach(function(c) { sheet.getRange(2,c,dataRows,1).setHorizontalAlignment('right'); });
      [7,10,12].forEach(function(c) { sheet.getRange(2,c,dataRows,1).setHorizontalAlignment('center'); });
    }

  } else if (name === SHEETS.MUTASI) {
    textCols([2,3,4,5,6,7,8,11,13,14,15,16,17]);
    moneyCols([9,10,12]);
    [155,105,190,125,105,155,155,155,125,135,120,105,180,240,155,105,135]
      .forEach(function(w, i) { sheet.setColumnWidth(i + 1, w); });
    if (dataRows) {
      sheet.getRange(2,1,dataRows,1).setHorizontalAlignment('center');
      [9,10,12].forEach(function(c) { sheet.getRange(2,c,dataRows,1).setHorizontalAlignment('right'); });
      [4,5,11,15,17].forEach(function(c) { sheet.getRange(2,c,dataRows,1).setHorizontalAlignment('center'); });
    }

  } else if (name === SHEETS.SALDO) {
    textCols([2,4,5,6,7]);
    moneyCols([3]);
    [155,155,145,190,120,180,105]
      .forEach(function(w, i) { sheet.setColumnWidth(i + 1, w); });
    if (dataRows) {
      sheet.getRange(2,1,dataRows,1).setHorizontalAlignment('center');
      sheet.getRange(2,3,dataRows,1).setHorizontalAlignment('right');
      sheet.getRange(2,5,dataRows,1).setHorizontalAlignment('center');
      sheet.getRange(2,6,dataRows,1).setHorizontalAlignment('center');
    }

  } else if (name === SHEETS.PASSWORD) {
    textCols([2,3,4,5,6,7,8,9]);
    [155,190,220,110,155,210,170,240,110]
      .forEach(function(w, i) { sheet.setColumnWidth(i + 1, w); });
    if (dataRows) {
      sheet.getRange(2,1,dataRows,1).setHorizontalAlignment('center');
      sheet.getRange(2,3,dataRows,2).setHorizontalAlignment('center');
      sheet.getRange(2,9,dataRows,1).setHorizontalAlignment('center');
    }

  } else if (name === SHEETS.PIN) {
    // PIN History: 12 kolom harus tetap persis sesuai schema:
    // Waktu | Reference | Action | Status | User ID | Email |
    // Nomor Rekening | Display Mode | Bahasa | IP Address | Message | Event
    textCols([2,3,4,5,6,7,8,9,10,11,12]);
    [155,190,150,110,170,220,165,180,155,170,260,105]
      .forEach(function(w, i) { sheet.setColumnWidth(i + 1, w); });
    if (dataRows) {
      sheet.getRange(2,1,dataRows,1).setHorizontalAlignment('center');
      [3,4,8,9,12].forEach(function(c) { sheet.getRange(2,c,dataRows,1).setHorizontalAlignment('center'); });
      sheet.getRange(2,11,dataRows,1).setWrapStrategy(SpreadsheetApp.WrapStrategy.CLIP);
    }

  } else if (name === SHEETS.PROFILE) {
    textCols([2,3,4,5,6,7,8,9,10,11,12,13,14,15]);
    [155,190,110,155,210,150,190,145,155,160,190,170,155,240,110]
      .forEach(function(w, i) { sheet.setColumnWidth(i + 1, w); });
    if (dataRows) {
      sheet.getRange(2,1,dataRows,1).setHorizontalAlignment('center');
      [3,10,11,15].forEach(function(c) { sheet.getRange(2,c,dataRows,1).setHorizontalAlignment('center'); });
    }

  } else if (name === SHEETS.REALTIME) {
    textCols([2,3,4,5,7,8]);
    fmt(6, '0');
    [155,110,150,190,160,110,260,110]
      .forEach(function(w, i) { sheet.setColumnWidth(i + 1, w); });
    if (dataRows) {
      sheet.getRange(2,1,dataRows,1).setHorizontalAlignment('center');
      sheet.getRange(2,2,dataRows,1).setHorizontalAlignment('center');
      sheet.getRange(2,6,dataRows,1).setHorizontalAlignment('right');
    }
  }

  // ============================================================
  // DROPDOWN + FILTER + CHIP COLORS
  // ============================================================
  normalizeDropdownLegacyValues(sheet);
  applySheetDropdowns(sheet);
  applyDropdownColors(sheet);
  applySheetFilter(sheet, width);

  // Center dropdown columns only where they actually exist.
  getDropdownColumnsForSheet(name).forEach(function(col) {
    if (dataRows > 0) sheet.getRange(2, col, dataRows, 1).setHorizontalAlignment('center');
  });

  // ============================================================
  // TRANSFER STATUS / TYPE / METHOD COLORS
  // ============================================================
  if (name === SHEETS.TRANSFER) {
    const rules = sheet.getConditionalFormatRules();
    const transferRows = Math.max(sheet.getMaxRows() - 1, 1);

    function addRule(column, value, background, fontColor) {
      rules.push(
        SpreadsheetApp.newConditionalFormatRule()
          .whenTextEqualTo(value)
          .setBackground(background)
          .setFontColor(fontColor)
          .setBold(true)
          .setRanges([sheet.getRange(2, column, transferRows, 1)])
          .build()
      );
    }

    addRule(8, 'SUCCESS', '#D9EAD3', '#137333');
    addRule(8, 'FAILED', '#F4CCCC', '#A61C00');
    addRule(8, 'PENDING', '#FFF2CC', '#8A6D00');

    addRule(10, 'Sesama Bank', '#D9EAD3', '#137333');
    addRule(10, 'Antar Bank', '#DDEBF7', '#1A73E8');
    addRule(10, 'BI-FAST', '#D9EAF7', '#1565C0');
    addRule(10, 'RTGS', '#FCE5CD', '#B45F06');
    addRule(10, 'Virtual Account', '#EADCF8', '#674EA7');
    addRule(10, 'E-Wallet', '#FCE5CD', '#B45F06');

    addRule(12, 'internal', '#D9EAD3', '#137333');
    addRule(12, 'interbank', '#DDEBF7', '#1A73E8');
    addRule(12, 'bi_fast', '#D9EAF7', '#1565C0');
    addRule(12, 'rtgs', '#FCE5CD', '#B45F06');
    addRule(12, 'qris', '#EADCF8', '#674EA7');
    addRule(12, 'bank_transfer', '#DDEBF7', '#1A73E8');
    addRule(12, 'virtual_account', '#EADCF8', '#674EA7');
    addRule(12, 'ewallet', '#FCE5CD', '#B45F06');

    try { sheet.setConditionalFormatRules(rules); } catch (_) {}
  }

  // Tab colors per module.
  const tabColors = {};
  tabColors[SHEETS.LOGIN] = '#4285F4';
  tabColors[SHEETS.DEVICE] = '#607D8B';
  tabColors[SHEETS.IP] = '#607D8B';
  tabColors[SHEETS.REGISTRASI] = '#00A884';
  tabColors[SHEETS.TRANSFER] = '#1A73E8';
  tabColors[SHEETS.QRIS] = '#7E57C2';
  tabColors[SHEETS.BI_FAST] = '#1565C0';
  tabColors[SHEETS.REALTIME] = '#00A884';
  tabColors[SHEETS.MUTASI] = '#F29900';
  tabColors[SHEETS.SALDO] = '#34A853';
  tabColors[SHEETS.PASSWORD] = '#EA4335';
  tabColors[SHEETS.PIN] = '#D93025';
  tabColors[SHEETS.PROFILE] = '#00ACC1';
  try { if (tabColors[name]) sheet.setTabColor(tabColors[name]); } catch (_) {}
}

function getDropdownColumnsForSheet(name) {
  if (name === SHEETS.LOGIN) return [3];
  if (name === SHEETS.REGISTRASI) return [3, 10];
  if (name === SHEETS.TRANSFER) return [8, 10, 12];
  if (name === SHEETS.BI_FAST) return [7, 10];
  if (name === SHEETS.QRIS) return [8, 10];
  if (name === SHEETS.MUTASI) return [4, 5, 11, 15, 17];
  if (name === SHEETS.SALDO) return [5, 6];
  if (name === SHEETS.PASSWORD) return [3, 4];
  if (name === SHEETS.PIN) return [3, 4, 8, 9];
  if (name === SHEETS.PROFILE) return [3, 10, 11];
  if (name === SHEETS.IP) return [5];
  return [];
}

/**
 * Google Sheets Apps Script tidak memberi API untuk mengatur warna setiap
 * pilihan pada dropdown chip secara langsung. Sebagai gantinya, setiap nilai
 * yang dipilih diberi warna otomatis melalui conditional formatting. Hasilnya
 * terlihat seperti chip berwarna: SUCCESS hijau, FAILED merah, PENDING kuning,
 * IN hijau, OUT merah, dst.
 */
function applyDropdownColors(sheet) {
  const width = sheet.getLastColumn();
  const rows = Math.max(sheet.getMaxRows() - 1, 1);
  if (width < 1) return;

  const range = sheet.getRange(2, 1, rows, width);
  const rules = [];

  function addTextColor(column, value, background, fontColor) {
    const colLetter = columnToLetter(column);
    rules.push(
      SpreadsheetApp.newConditionalFormatRule()
        .whenFormulaSatisfied('=UPPER($' + colLetter + '2)=UPPER("' + String(value).replace(/"/g, '""') + '")')
        .setBackground(background)
        .setFontColor(fontColor)
        .setBold(true)
        .setRanges([sheet.getRange(2, column, rows, 1)])
        .build()
    );
  }

  function addExact(column, value, background, fontColor) {
    rules.push(
      SpreadsheetApp.newConditionalFormatRule()
        .whenTextEqualTo(value)
        .setBackground(background)
        .setFontColor(fontColor)
        .setBold(true)
        .setRanges([sheet.getRange(2, column, rows, 1)])
        .build()
    );
  }

  const statusCols = [];
  if (sheet.getName() === SHEETS.LOGIN) statusCols.push(3);
  if (sheet.getName() === SHEETS.REGISTRASI) statusCols.push(3);
  if (sheet.getName() === SHEETS.TRANSFER) statusCols.push(8);
  if (sheet.getName() === SHEETS.QRIS) statusCols.push(8);
  if (sheet.getName() === SHEETS.MUTASI) statusCols.push(11);
  if (sheet.getName() === SHEETS.SALDO) statusCols.push(5);
  if (sheet.getName() === SHEETS.PASSWORD) statusCols.push(4);
  if (sheet.getName() === SHEETS.PIN) statusCols.push(4);
  if (sheet.getName() === SHEETS.PROFILE) statusCols.push(3);
  if (sheet.getName() === SHEETS.IP) statusCols.push(5);

  statusCols.forEach(function(col) {
    addExact(col, 'SUCCESS', '#D9EAD3', '#137333');
    addExact(col, 'FAILED', '#F4CCCC', '#A61C00');
    addExact(col, 'PENDING', '#FFF2CC', '#8A6D00');
  });

  if (sheet.getName() === SHEETS.MUTASI) {
    addExact(5, 'in', '#D9EAD3', '#137333');
    addExact(5, 'out', '#F4CCCC', '#A61C00');
    addExact(4, 'TRANSFER', '#DDEBF7', '#1A73E8');
    addExact(4, 'BI-FAST', '#D9EAF7', '#1565C0');
    addExact(4, 'QRIS', '#EADCF8', '#674EA7');
    addExact(4, 'MUTASI', '#FCE5CD', '#B45F06');
    addExact(4, 'SALDO', '#D9EAD3', '#38761D');
    addExact(15, 'Sesama Bank', '#D9EAD3', '#137333');
    addExact(15, 'Antar Bank', '#DDEBF7', '#1A73E8');
    addExact(15, 'BI-FAST', '#D9EAF7', '#1565C0');
    addExact(15, 'RTGS', '#FCE5CD', '#B45F06');
    addExact(15, 'Virtual Account', '#EADCF8', '#674EA7');
    addExact(15, 'E-Wallet', '#FCE5CD', '#B45F06');
    addExact(17, 'internal', '#D9EAD3', '#137333');
    addExact(17, 'interbank', '#DDEBF7', '#1A73E8');
    addExact(17, 'bi_fast', '#D9EAF7', '#1565C0');
    addExact(17, 'rtgs', '#FCE5CD', '#B45F06');
    addExact(17, 'bifast', '#D9EAF7', '#1565C0');
    addExact(17, 'bi-fast', '#D9EAF7', '#1565C0');
    addExact(17, 'qris', '#EADCF8', '#674EA7');
  }

  // Method/jenis transfer pada sheet lain juga dibuat berwarna.
  [
    {name:SHEETS.TRANSFER, status:8, transfer:10, method:12},
    {name:SHEETS.BI_FAST, status:7, method:10},
    {name:SHEETS.QRIS, status:8, method:10}
  ].forEach(function(cfg) {
    if (sheet.getName() !== cfg.name) return;
    if (cfg.transfer) {
      addExact(cfg.transfer, 'Sesama Bank', '#D9EAD3', '#137333');
      addExact(cfg.transfer, 'Antar Bank', '#DDEBF7', '#1A73E8');
      addExact(cfg.transfer, 'BI-FAST', '#D9EAF7', '#1565C0');
      addExact(cfg.transfer, 'RTGS', '#FCE5CD', '#B45F06');
      addExact(cfg.transfer, 'Virtual Account', '#EADCF8', '#674EA7');
      addExact(cfg.transfer, 'E-Wallet', '#FCE5CD', '#B45F06');
    }
    if (cfg.method) {
      addExact(cfg.method, 'internal', '#D9EAD3', '#137333');
      addExact(cfg.method, 'interbank', '#DDEBF7', '#1A73E8');
      addExact(cfg.method, 'bi_fast', '#D9EAF7', '#1565C0');
      addExact(cfg.method, 'rtgs', '#FCE5CD', '#B45F06');
      addExact(cfg.method, 'bifast', '#D9EAF7', '#1565C0');
      addExact(cfg.method, 'bi-fast', '#D9EAF7', '#1565C0');
      addExact(cfg.method, 'qris', '#EADCF8', '#674EA7');
      addExact(cfg.method, 'bank_transfer', '#DDEBF7', '#1A73E8');
      addExact(cfg.method, 'virtual_account', '#EADCF8', '#674EA7');
      addExact(cfg.method, 'ewallet', '#FCE5CD', '#B45F06');
    }
  });

  // Bahasa dan tampilan dibuat netral tetapi tetap mudah dibedakan.
  if (sheet.getName() === SHEETS.REGISTRASI || sheet.getName() === SHEETS.PIN || sheet.getName() === SHEETS.PROFILE) {
    const langCol = sheet.getName() === SHEETS.REGISTRASI ? 10 : 9;
    if (sheet.getName() === SHEETS.PROFILE) {
      addExact(10, 'Bahasa Indonesia', '#D9EAF7', '#1A73E8');
      addExact(10, 'English', '#E8EAF6', '#3949AB');
      addExact(11, 'Otomatis — mengikuti ukuran layar', '#E8F0FE', '#1967D2');
      addExact(11, 'Desktop', '#D9EAD3', '#137333');
      addExact(11, 'Tablet', '#FFF2CC', '#8A6D00');
      addExact(11, 'Mobile', '#EADCF8', '#674EA7');
    } else {
      addExact(langCol, 'Bahasa Indonesia', '#D9EAF7', '#1A73E8');
      addExact(langCol, 'English', '#E8EAF6', '#3949AB');
    }
  }

  try { sheet.setConditionalFormatRules(rules); } catch (_) {}
}

function columnToLetter(column) {
  let temp = column;
  let letter = '';
  while (temp > 0) {
    const mod = (temp - 1) % 26;
    letter = String.fromCharCode(65 + mod) + letter;
    temp = Math.floor((temp - mod) / 26);
  }
  return letter;
}

function buildMainRow(event, d) {
  const now = new Date();
  switch (event) {
    case 'LOGIN':
      return [now,d.reference||'',d.status||'',d.userId||'',d.email||d.username||'',d.username||'',d.accountNumber||'',d.deviceId||'',d.deviceName||'',d.userAgent||'',d.ipAddress||'',d.message||'','LOGIN'];
    case 'DEVICE':
      return [now,d.userId||'',d.email||d.username||'',d.deviceId||'',d.deviceName||'',d.userAgent||'',d.ipAddress||'','DEVICE_LOGS'];
    case 'IP':
      return [now,d.userId||'',d.email||d.username||'',d.ipAddress||'',d.status||'',d.deviceId||'',d.userAgent||'','IP_LOGS'];
    case 'REGISTRASI':
      return [now,d.reference||'',d.status||'',d.userId||'',d.email||'',d.username||'',d.phone||'',d.fullName||'',d.accountNumber||'',d.language||'',maskCard(d.cardNumber),d.ipAddress||'',d.deviceId||'',d.message||'','REGISTRASI'];
    case 'TRANSFER':
      return [now,d.reference||'',d.fromAccount||'',d.toAccount||'',num(d.amount),num(d.balance),blankNumber(d.toBalance),d.status||'',num(d.fee),transferLabel(d.transferType),d.bankCode||'',methodLabel(d),d.description||'','TRANSFER'];
    case 'BI_FAST':
      return [now,d.reference||'',d.fromAccount||'',d.toAccount||'',num(d.amount),num(d.balance),d.status||'',num(d.fee),d.bankCode||'', 'bi_fast', d.description||'', 'BI_FAST'];
    case 'QRIS':
      return [now,d.reference||'',d.fromAccount||'',d.toAccount||'',d.merchantName||'',num(d.amount),blankNumber(d.balance),d.status||'',num(d.fee),d.method||'qris',d.description||'','QRIS'];
    case 'PROFILE':
      return [
        now,
        d.reference || '',
        d.status || '',
        d.userId || '',
        d.email || '',
        d.username || '',
        d.fullName || '',
        d.phone || '',
        d.accountNumber || '',
        d.language || '',
        d.displayMode || '',
        maskCard(d.cardNumber),
        d.ipAddress || '',
        d.message || '',
        'PROFILE'
      ];
    case 'SALDO':
      return [now,d.accountNumber||d.fromAccount||'',num(d.balance),d.reference||'',d.status||'SUCCESS',d.source||'ACCOUNT-SNAPSHOT','SALDO'];
    default:
      return [now,d.reference||'',d.type||'MUTASI',d.direction||'',d.status||'',d.fromAccount||'',d.toAccount||'',d.accountNumber||d.fromAccount||'',num(d.amount),blankNumber(d.balance),d.status||'',num(d.fee),d.merchantName||'',d.description||'',transferLabel(d.transferType),d.bankCode||'',methodLabel(d)];
  }
}


function upsertRegistration(ss, d) {
  const sheet = getSheet(ss, 'REGISTRASI');
  const userId = String(d.userId || '').trim();
  const email = String(d.email || '').trim().toLowerCase();
  const status = normalizeRegistrationStatus(d.status);
  const lastRow = sheet.getLastRow();
  const headers = HEADERS.REGISTRASI;
  const rowData = [
    new Date(),
    d.reference || '',
    status,
    userId,
    email,
    d.username || '',
    d.phone || '',
    d.fullName || d.username || '',
    d.accountNumber || '',
    d.language || '',
    maskCard(d.cardNumber),
    d.ipAddress || '',
    d.deviceId || '',
    d.message || '',
    'REGISTRASI'
  ];

  if (lastRow > 1 && (userId || email)) {
    const rows = sheet.getRange(2, 1, lastRow - 1, headers.length).getValues();
    const idx = {};
    headers.forEach(function(h, i) { idx[h] = i; });

    for (let i = rows.length - 1; i >= 0; i--) {
      const row = rows[i];
      const rowUserId = String(row[idx['User ID']] || '').trim();
      const rowEmail = String(row[idx['Email']] || '').trim().toLowerCase();
      const rowStatus = normalizeRegistrationStatus(row[idx['Status']]);

      if ((userId && rowUserId === userId) || (email && rowEmail === email)) {
        if (status === 'SUCCESS' || rowStatus === 'PENDING') {
          rowData[0] = row[idx['Waktu']] || new Date();
          const targetRow = i + 2;
          sheet.getRange(targetRow, 1, 1, rowData.length).setValues([rowData]);
          return { updated: true, row: targetRow };
        }
      }
    }
  }

  sheet.appendRow(rowData);
  return { updated: false, row: sheet.getLastRow() };
}

function writeProfileEvent(ss, d) {
  const sheet = getSheet(ss, 'PROFILE');
  const reference = String(d.reference || '').trim();
  if (reference && hasReference(sheet, reference)) return;

  // Normalize values so PROFILE rows remain readable when sent from the SPA.
  const normalized = {
    ...d,
    username: String(d.username || '').trim().toLowerCase(),
    fullName: String(d.fullName || '').trim(),
    phone: String(d.phone || '').replace(/\D/g, ''),
    accountNumber: String(d.accountNumber || '').trim(),
    language: String(d.language || '').trim(),
    displayMode: String(d.displayMode || '').trim(),
    cardNumber: String(d.cardNumber || '').trim(),
  };

  sheet.appendRow(buildMainRow('PROFILE', normalized));
  SpreadsheetApp.flush();
}

function maskCard(value) {
  const digits = String(value || '').replace(/\D/g, '');
  if (!digits) return '';
  if (digits.length <= 4) return '****';
  return '**** **** **** ' + digits.slice(-4);
}

function normalizeRegistrationStatus(value) {
  const s = String(value || '').trim().toUpperCase();
  if (s === 'SUCCESS' || s === 'BERHASIL' || s === 'CONFIRMED') return 'SUCCESS';
  if (s === 'PENDING' || s === 'PENDING_CONFIRMATION' || s === 'MENUNGGU') return 'PENDING';
  return s || 'PENDING';
}

function writeDeviceEvent(ss, d) {
  const sheet = getSheet(ss, 'DEVICE');
  const ref = String(d.reference || ('DEVICE-' + Date.now())).trim();
  if (hasReference(sheet, ref)) return { created: false, count: 0 };
  sheet.appendRow([new Date(), d.userId || '', d.email || d.username || '', d.deviceId || '', d.deviceName || '', d.userAgent || '', d.ipAddress || '', 'DEVICE_LOGS']);
  return { created: true, count: 1 };
}

function writeIpEvent(ss, d) {
  const sheet = getSheet(ss, 'IP');
  const ref = String(d.reference || ('IP-' + Date.now())).trim();
  // IP sheet has no Reference column, so use the event/time combination; direct
  // IP events are intentionally append-only audit records.
  sheet.appendRow([new Date(), d.userId || '', d.email || d.username || '', d.ipAddress || '', d.status || '', d.deviceId || '', d.userAgent || '', 'IP_LOGS']);
  return { created: true, count: 1, reference: ref };
}

function writeLoginCompanionLogs(ss, d) {
  const device = getSheet(ss, 'DEVICE');
  const ip = getSheet(ss, 'IP');
  const deviceId = d.deviceId || '';
  const userId = d.userId || '';
  const email = d.email || d.username || '';
  const ipAddress = d.ipAddress || '';
  const ua = d.userAgent || '';

  if (deviceId || userId) {
    device.appendRow([new Date(), userId, email, deviceId, d.deviceName || '', ua, ipAddress, 'DEVICE_LOGS']);
  }
  if (ipAddress || userId) {
    ip.appendRow([new Date(), userId, email, ipAddress, d.status || '', deviceId, ua, 'IP_LOGS']);
  }
}

function writePasswordEvent(ss, d) {
  const sheet = getSheet(ss, 'PASSWORD');
  const ref = String(d.reference || ('PWD-' + Date.now())).trim();

  // Idempotent: one row per reference. Never store passwords or tokens.
  if (hasReference(sheet, ref)) return { created: false, count: 0 };

  sheet.appendRow([
    new Date(),
    ref,
    String(d.action || 'PASSWORD').trim(),
    String(d.status || '').trim().toUpperCase(),
    d.userId || '',
    d.email || '',
    d.ipAddress || '',
    d.message || '',
    'PASSWORD'
  ]);
  return { created: true, count: 1 };
}


function writePinEvent(ss, d) {
  const sheet = getSheet(ss, 'PIN');
  const ref = String(d.reference || ('PIN-' + Date.now())).trim();
  if (hasReference(sheet, ref)) return { created: false, count: 0 };

  // Normalisasi defensif untuk payload lama yang kadang mengirim:
  // status -> userId, message -> status, atau angka 0 sebagai placeholder.
  // Tujuannya agar kolom PIN History selalu sesuai schema dan tidak bergeser.
  const statusTokens = ['SUCCESS', 'FAILED', 'PENDING'];
  let status = String(d.status == null ? '' : d.status).trim().toUpperCase();
  let userId = String(d.userId == null ? '' : d.userId).trim();
  let email = String(d.email == null ? '' : d.email).trim();
  let accountNumber = String(d.accountNumber == null ? '' : d.accountNumber).trim();
  let displayMode = String(d.displayMode == null ? '' : d.displayMode).trim();
  let language = String(d.language == null ? '' : d.language).trim();
  let ipAddress = String(d.ipAddress == null ? '' : d.ipAddress).trim();
  let message = String(d.message == null ? '' : d.message).trim();

  // Payload legacy yang salah posisi: { userId: 'SUCCESS' }.
  if (!status && statusTokens.indexOf(userId.toUpperCase()) !== -1) {
    status = userId.toUpperCase();
    userId = '';
  }

  // Placeholder numeric 0 tidak ditampilkan sebagai data identitas.
  if (displayMode === '0') displayMode = '';
  if (language === '0') language = '';
  if (email === '0') email = '';
  if (ipAddress === '0') ipAddress = '';

  // Status valid selalu dipaksa ke kolom Status.
  if (statusTokens.indexOf(status) === -1) {
    status = status ? status : 'PENDING';
  }

  sheet.appendRow([
    new Date(),
    ref,
    String(d.action || 'PIN').trim() || 'PIN',
    status,
    userId,
    email,
    accountNumber,
    displayMode,
    language,
    ipAddress,
    message || 'PIN transaksi diperbarui melalui Netlify',
    'PIN'
  ]);
  return { created: true, count: 1 };
}

function writeBalanceSnapshot(ss, d) {
  const saldo = getSheet(ss, 'SALDO');
  const account = String(d.accountNumber || d.fromAccount || '').trim();
  if (!account) throw new Error('accountNumber tidak ditemukan untuk SALDO');
  const balance = num(d.balance);
  const ref = String(d.reference || ('BAL-' + Date.now())).trim();
  const latest = findLatestSaldo(saldo, account);
  if (latest && String(latest.reference) === ref) return {created:false,count:0};
  saldo.appendRow([new Date(), account, balance, ref, d.status || 'SUCCESS', d.source || 'ACCOUNT-SNAPSHOT', 'SALDO']);
  return {created:true,count:1};
}


function isBiFast(d) {
  return String(d.transferType || d.method || '').trim().toLowerCase().replace('-', '_') === 'bi_fast';
}

/**
 * BI-FAST logger/ledger adapter.
 * IMPORTANT: this does NOT connect to the national BI-FAST network.
 * It records a BI-FAST transaction that was already authorized by the
 * application's payment/banking provider. A real transfer requires an
 * approved bank/PSP API and credentials.
 */
function writeBiFastMutation(ss, d) {
  const mutasi = getSheet(ss, 'MUTASI');
  const saldo = getSheet(ss, 'SALDO');
  const bi = getSheet(ss, 'BI_FAST');
  const ref = String(d.reference || '').trim();
  const from = String(d.fromAccount || d.sender || '').trim();
  const to = String(d.toAccount || d.receiver || '').trim();
  const amount = num(d.amount);
  const fee = num(d.fee);
  const senderBalance = num(d.balance);
  const bankCode = String(d.bankCode || '').trim();

  if (!from) throw new Error('fromAccount/rekening pengirim BI-FAST tidak ditemukan');
  if (!to) throw new Error('toAccount/rekening penerima BI-FAST tidak ditemukan');
  if (!amount || amount <= 0) throw new Error('amount BI-FAST tidak valid');
  if (!bankCode) throw new Error('bankCode BI-FAST tidak ditemukan');

  if (ref && !hasReference(bi, ref)) {
    bi.appendRow([new Date(), ref, from, to, amount, senderBalance, d.status || 'SUCCESS', fee, bankCode, 'bi_fast', d.description || '', 'BI_FAST']);
  }

  let count = 0;
  if (!hasMutation(mutasi, ref, 'out', from)) {
    mutasi.appendRow([
      new Date(), 'BI-FAST', ref, 'BI-FAST', 'out',
      from, to, from, amount, senderBalance,
      d.status || 'SUCCESS', fee, '', d.description || '',
      'BI-FAST', bankCode, 'bi_fast'
    ]);
    count++;
  }
  appendSaldoIfChanged(saldo, from, senderBalance, ref, d.status || 'SUCCESS', 'BI-FAST-OUT');

  return {created: count > 0, count: count};
}

function writeTransferMutations(ss, d) {
  const mutasi = getSheet(ss, 'MUTASI');
  const saldo = getSheet(ss, 'SALDO');
  const ref = String(d.reference || '').trim();
  const from = String(d.fromAccount || d.sender || '').trim();
  const to = String(d.toAccount || d.receiver || '').trim();
  const amount = num(d.amount);
  const fee = num(d.fee);
  const senderBalance = num(d.balance);
  const receiverBalance = blankNumber(d.toBalance);
  const type = transferLabel(d.transferType);
  const method = methodLabel(d);

  if (!from) throw new Error('fromAccount/rekening pengirim tidak ditemukan');
  if (!amount || amount < 0) throw new Error('amount transfer tidak valid');

  let count = 0;

  // OUT pengirim. Saldo di sini adalah saldo setelah transaksi dari server.
  if (!hasMutation(mutasi, ref, 'out', from)) {
    mutasi.appendRow([
      new Date(),'TRANSFER',ref,'TRANSFER','out',from,to,from,amount,senderBalance,d.status||'',fee,'',d.description||'',type,d.bankCode||'',method
    ]);
    count++;
  }
  appendSaldoIfChanged(saldo, from, senderBalance, ref, d.status, 'TRANSFER-OUT');

  // IN penerima hanya untuk sesama SIDIKBank. Saldo penerima boleh kosong untuk backfill histori lama.
  if (isInternal(d.transferType) && to) {
    if (!hasMutation(mutasi, ref, 'in', to)) {
      mutasi.appendRow([
        new Date(),'TRANSFER',ref,'TRANSFER','in',from,to,to,amount,receiverBalance,d.status||'',0,'',d.description||'',type,'',method
      ]);
      count++;
    }
    appendSaldoIfChanged(saldo, to, receiverBalance, ref, d.status, 'TRANSFER-IN');
  }

  return {created: count > 0, count: count};
}

function writeQrisMutation(ss, d) {
  const mutasi = getSheet(ss, 'MUTASI');
  const saldo = getSheet(ss, 'SALDO');
  const ref = String(d.reference || '').trim();
  const account = String(d.fromAccount || d.sender || '').trim();
  if (!account) throw new Error('fromAccount QRIS tidak ditemukan');
  if (hasMutation(mutasi, ref, 'out', account)) return {created:false,count:0};

  mutasi.appendRow([
    new Date(),'QRIS',ref,'QRIS','out',account,d.toAccount||d.merchantName||'',account,num(d.amount),blankNumber(d.balance),d.status||'',num(d.fee),d.merchantName||'',d.description||'','', '',d.method||'qris'
  ]);
  appendSaldoIfChanged(saldo, account, num(d.balance), ref, d.status, 'QRIS');
  return {created:true,count:1};
}

function writeMutationBatch(ss, items) {
  let count = 0;
  for (let i = 0; i < items.length; i++) {
    const item = items[i] || {};
    if (!isSuccess(item.status)) continue;
    const result = writeGenericMutation(ss, item);
    if (result.created) count += result.count;
  }
  return {created: count > 0, count: count};
}

function writeGenericMutation(ss, d) {
  // Defense-in-depth: profile updates are audit events, never financial mutations.
  // This prevents accidental PROFILE rows from being created in Mutasi Bank even
  // if a future caller invokes this function directly.
  const requestedType = String(d && (d.event || d.type || d.action) || '').trim().toUpperCase();
  if (requestedType.indexOf('PROFILE') === 0 || d.profileUpdate === true || d.profileUpdated === true || d.profileChange === true || d.profileChanged === true) {
    return {created:false,count:0};
  }

  const mutasi = getSheet(ss, 'MUTASI');
  const saldo = getSheet(ss, 'SALDO');
  const ref = String(d.reference || '').trim();
  const direction = String(d.direction || 'out').toLowerCase() === 'in' ? 'in' : 'out';
  const account = String(d.accountNumber || d.fromAccount || d.sender || '').trim();
  if (!account) return {created:false,count:0};
  if (hasMutation(mutasi, ref, direction, account)) return {created:false,count:0};

  mutasi.appendRow([
    new Date(),'MUTASI',ref,d.type||'MUTASI',direction,d.fromAccount||'',d.toAccount||'',account,num(d.amount),blankNumber(d.balance),d.status||'',num(d.fee),d.merchantName||'',d.description||'',transferLabel(d.transferType),d.bankCode||'',methodLabel(d)
  ]);
  appendSaldoIfChanged(saldo, account, num(d.balance), ref, d.status, 'MUTASI');
  return {created:true,count:1};
}

function appendSaldoIfChanged(sheet, account, balance, reference, status, source) {
  if (!account) return;
  const latest = findLatestSaldo(sheet, account);
  const n = num(balance);
  // Selalu simpan snapshot per transaksi/reference agar histori saldo tersedia.
  if (latest && String(latest.reference) === String(reference)) return;
  sheet.appendRow([new Date(),account,n,reference||'',status||'',source||'','SALDO']);
}

function findLatestSaldo(sheet, account) {
  const last = sheet.getLastRow();
  if (last < 2) return null;
  const values = sheet.getRange(2,1,last-1,7).getValues();
  for (let i = values.length - 1; i >= 0; i--) {
    if (String(values[i][1]) === String(account)) {
      return {reference: values[i][3], balance: values[i][2]};
    }
  }
  return null;
}

function hasReference(sheet, reference) {
  if (!reference || sheet.getLastRow() < 2) return false;
  const col = 2;
  const values = sheet.getRange(2,col,sheet.getLastRow()-1,1).getDisplayValues().flat();
  return values.indexOf(String(reference)) !== -1;
}

function hasMutation(sheet, reference, direction, account) {
  if (!reference || sheet.getLastRow() < 2) return false;
  const values = sheet.getRange(2,1,sheet.getLastRow()-1,8).getDisplayValues();
  for (let i=0;i<values.length;i++) {
    // Kolom: Waktu, Event, Reference, Type, Direction, Dari, Ke, Rekening Mutasi
    if (String(values[i][2]) === String(reference) && String(values[i][4]).toLowerCase() === String(direction).toLowerCase() && String(values[i][7]) === String(account)) return true;
  }
  return false;
}

function parseRequest(e) {
  if (!e || !e.postData || !e.postData.contents) throw new Error('POST data tidak ditemukan');
  const text = String(e.postData.contents).trim();
  if (!text) throw new Error('POST body kosong');
  try { return JSON.parse(text); } catch (error) { throw new Error('JSON tidak valid: ' + error.message); }
}

/**
 * Menentukan event secara defensif dari payload frontend.
 *
 * BUG lama:
 *   { event: 'MUTASI', type: 'PROFILE', ... }
 * akan dirutekan ke Mutasi Bank karena doPost hanya membaca event.
 * Akibatnya edit profile terlihat sebagai mutasi dengan Type PROFILE.
 *
 * Aturan baru:
 * - PROFILE/PROFILE_UPDATE/EDIT_PROFILE dan variasinya selalu -> PROFILE.
 * - Jika event eksplisit adalah MUTASI tetapi type/action menunjukkan PROFILE,
 *   event dikoreksi menjadi PROFILE.
 * - Event transaksi yang sudah eksplisit (TRANSFER, BI_FAST, QRIS, dll.)
 *   tidak diambil alih oleh field type yang lain.
 * - Jika event/type kosong, fallback tetap MUTASI untuk kompatibilitas lama.
 */
function resolveEvent(data) {
  data = data || {};

  const eventRaw = String(data.event || data.eventType || data.operation || '').trim();
  const typeRaw = String(data.type || '').trim();
  const actionRaw = String(data.action || '').trim();

  const explicitEvent = normalizeEvent(eventRaw);
  const normalizedType = normalizeEvent(typeRaw);
  const normalizedAction = normalizeEvent(actionRaw);

  // Profile flags yang mungkin dikirim frontend versi lama/baru.
  const profileFlag = [
    data.profileUpdate,
    data.profileUpdated,
    data.profileChange,
    data.profileChanged,
    data.userProfile,
    data.isProfileUpdate
  ].some(function(v) {
    return v === true || String(v || '').trim().toLowerCase() === 'true';
  });

  // PROFILE adalah audit profile, bukan transaksi. Prioritaskan jika ada
  // indikasi profile eksplisit pada event/type/action/flag, tetapi hanya
  // mengambil alih type/action jika event utama kosong atau memang MUTASI.
  const canOverrideWithProfile = !explicitEvent || explicitEvent === 'MUTASI';
  if (explicitEvent === 'PROFILE' ||
      (canOverrideWithProfile && (normalizedType === 'PROFILE' ||
       normalizedAction === 'PROFILE' || profileFlag))) {
    return 'PROFILE';
  }

  // Jika frontend lama mengirim event=MUTASI dengan type=PROFILE_* yang
  // belum dinormalisasi, tetap tangkap sebagai PROFILE.
  if (canOverrideWithProfile) {
    const profileTokens = [eventRaw, typeRaw, actionRaw]
      .map(function(v) { return String(v || '').trim().toUpperCase(); });
    if (profileTokens.some(function(v) {
      return /^(PROFILE|PROFILE_|EDIT_PROFILE|UPDATE_PROFILE|USER_PROFILE|PROFILE_UPDATE|PROFILE_UPDATED|PROFILE_CHANGE|PROFILE_CHANGED)/.test(v);
    })) {
      return 'PROFILE';
    }
  }

  // Event eksplisit yang valid selalu lebih kuat daripada type/action.
  if (explicitEvent) return explicitEvent;
  if (normalizedType) return normalizedType;
  if (normalizedAction) return normalizedAction;

  return 'MUTASI';
}

function normalizeEvent(value) {
  const raw = String(value || '').trim().toUpperCase();
  if (!raw) return '';

  // Semua event reset/perubahan password diproses sebagai PASSWORD.
  if (raw === 'PASSWORD' ||
      raw === 'PASSWORD_RESET_REQUEST' ||
      raw === 'PASSWORD_RESET' ||
      raw === 'PASSWORD_CHANGE' ||
      raw === 'RESET_PASSWORD' ||
      raw === 'CHANGE_PASSWORD') {
    return 'PASSWORD';
  }

  if (raw === 'PIN' || raw === 'TRANSACTION_PIN' || raw === 'PIN_RESET' || raw === 'PIN_SET') return 'PIN';
  if (raw === 'REGISTRATION' || raw === 'REGISTER') return 'REGISTRASI';
  if (raw === 'DEVICE' || raw === 'DEVICE_LOG' || raw === 'DEVICE_LOGS') return 'DEVICE_LOGS';
  if (raw === 'IP' || raw === 'IP_LOG' || raw === 'IP_LOGS') return 'IP_LOGS';
  if (raw === 'MUTATION' || raw === 'MUTATIONS') return 'MUTASI';
  if (raw === 'BALANCE') return 'SALDO';
  if (raw === 'QRIS_PAYMENT') return 'QRIS';
  if (raw === 'BI-FAST' || raw === 'BIFAST' || raw === 'BI_FAST') return 'BI_FAST';
  if (raw === 'PROFILE' ||
      raw === 'PROFILE_UPDATE' || raw === 'PROFILE_UPDATED' ||
      raw === 'PROFILE_CHANGE' || raw === 'PROFILE_CHANGED' ||
      raw === 'EDIT_PROFILE' || raw === 'UPDATE_PROFILE' ||
      raw === 'USER_PROFILE') return 'PROFILE';
  if (raw === 'RTGS') return 'RTGS';

  return raw;
}

/**
 * Non-writing routing test for Apps Script editor.
 * Run manually to verify all common edit-profile payload shapes resolve to PROFILE.
 */
function testProfileEventRouting() {
  const tests = [
    {event:'PROFILE', type:'PROFILE'},
    {event:'PROFILE_UPDATE', type:'PROFILE'},
    {event:'EDIT_PROFILE', type:'PROFILE'},
    {event:'MUTASI', type:'PROFILE', status:'SUCCESS'},
    {event:'MUTASI', type:'PROFILE_UPDATE', status:'SUCCESS'},
    {event:'MUTASI', action:'EDIT_PROFILE', status:'SUCCESS'},
    {event:'MUTASI', profileUpdate:true, status:'SUCCESS'}
  ];

  const results = tests.map(function(payload) {
    return {payload: payload, resolved: resolveEvent(payload)};
  });

  const failed = results.filter(function(item) { return item.resolved !== 'PROFILE'; });
  if (failed.length) {
    throw new Error('PROFILE routing test gagal: ' + JSON.stringify(failed));
  }

  return {success:true, version:LOGGER_VERSION, results:results};
}

function isSuccess(status) { return String(status || '').trim().toUpperCase() === 'SUCCESS'; }
function isInternal(type) { return String(type || '').trim().toLowerCase() === 'internal'; }
function transferLabel(type) {
  const t = String(type || '').toLowerCase();
  if (t === 'internal') return 'Sesama Bank';
  if (t === 'interbank') return 'Antar Bank';
  if (t === 'bi_fast' || t === 'bifast') return 'BI-FAST';
  if (t === 'rtgs' || t === 'rtol') return 'RTGS';
  if (t === 'virtual_account') return 'Virtual Account';
  if (t === 'ewallet') return 'E-Wallet';
  return value(type);
}
function methodLabel(d) {
  if (isInternal(d.transferType)) return 'internal';
  const m = String(d.method || '').trim().toLowerCase();
  if (m === 'bifast' || m === 'bi-fast') return 'bi_fast';
  if (m === 'rtol' || m === 'rtgs') return 'rtgs';
  if (String(d.transferType || '').toLowerCase() === 'bi_fast') return 'bi_fast';
  if (String(d.transferType || '').toLowerCase() === 'rtgs') return 'rtgs';
  return m;
}
function value(v) { return v === null || v === undefined ? '' : v; }
function num(v) { if (v === null || v === undefined || v === '') return 0; const n = Number(v); return isNaN(n) ? 0 : n; }
function blankNumber(v) { return v === null || v === undefined || v === '' ? '' : num(v); }


function getRealtimeLastRow(sheet) {
  if (!sheet || sheet.getLastRow() < 2) return {};
  const row = sheet.getRange(2, 1, 1, HEADERS.REALTIME.length).getDisplayValues()[0];
  return {
    event: row[2] || '',
    reference: row[3] || '',
    transaction: row[4] || ''
  };
}

function updateRealtimeStatus(ss, event, reference, d) {
  try {
    const sheet = getSheet(ss, 'REALTIME');
    const started = Date.now();
    const transaction = String(d.transferType || d.method || event || '').trim();
    const message = event === 'BI_FAST'
      ? 'BI-FAST event diterima oleh logger'
      : 'Event diterima oleh logger';
    sheet.getRange(2, 1, 1, HEADERS.REALTIME.length).setValues([[
      new Date(),
      'ONLINE',
      event || '',
      reference || '',
      transaction,
      Date.now() - started,
      message,
      'REALTIME'
    ]]);
  } catch (err) {
    console.error('updateRealtimeStatus: ' + err);
  }
}

function getRealtimeStatus() {
  const ss = getSpreadsheet();
  const sheet = getSheet(ss, 'REALTIME');
  const row = getRealtimeLastRow(sheet);
  return {
    success: true,
    version: LOGGER_VERSION,
    status: 'online',
    realtime: true,
    lastEvent: row.event || '',
    lastReference: row.reference || '',
    lastTransaction: row.transaction || '',
    timestamp: new Date().toISOString()
  };
}

function jsonResponse(data) {
  return ContentService.createTextOutput(JSON.stringify(data)).setMimeType(ContentService.MimeType.JSON);
}

function testSpreadsheet() {
  const ss = getSpreadsheet();
  Logger.log('Spreadsheet: ' + ss.getName());
  Logger.log('ID: ' + ss.getId());
  Object.keys(SHEETS).forEach(function(k) { Logger.log(k + ': ' + getSheet(ss,k).getName()); });
}


/**
 * Safe schema test. Does not write a transaction; validates the SALDO row shape.
 */
function testSaldoSchema() {
  const ss = getSpreadsheet();
  const sheet = getSheet(ss, 'SALDO');
  const row = buildMainRow('SALDO', { accountNumber: 'TEST-ACCOUNT', balance: 123456, reference: 'BAL-SCHEMA-TEST', status: 'SUCCESS', source: 'TEST' });
  if (row.length !== HEADERS.SALDO.length) {
    throw new Error('SALDO schema mismatch: row=' + row.length + ', headers=' + HEADERS.SALDO.length);
  }
  return { success: true, version: LOGGER_VERSION, sheet: sheet.getName(), columns: row.length, headers: HEADERS.SALDO };
}

/**
 * Manual test from Apps Script editor.
 * Run this after deploying the Web App version and granting permissions.
 * It writes one safe audit row to "Password History" without any password/token.
 */
function testPasswordEvent() {
  const payload = {
    event: 'PASSWORD',
    type: 'PASSWORD',
    reference: 'PWD-TEST-' + Date.now(),
    action: 'PASSWORD_RESET_REQUEST',
    status: 'REQUESTED',
    email: 'test@example.com',
    ipAddress: '127.0.0.1',
    userAgent: 'AppsScript-Test'
  };

  const result = doPost({
    postData: {
      contents: JSON.stringify(payload),
      type: 'application/json'
    }
  });

  Logger.log(result.getContent());
}


/**
 * v9.0.15 CLEAN FINAL UI/FORMAT OVERRIDES
 * - Nominal tetap numeric, tetapi ditampilkan sebagai Rupiah.
 * - Timestamp konsisten Asia/Jakarta.
 * - Rekening/Reference/ID/phone diperlakukan sebagai text agar nol di depan aman.
 * - Dropdown tetap bisa dipilih, tetapi data lama/eksternal tidak lagi memunculkan
 *   popup merah "Input must be an item on the specified list".
 * - Tabel hanya difilter pada area data aktif.
 * - Header, alignment, wrapping, row height, widths, and conditional colors are rebuilt.
 */

function getTextColumnsForSheet(name, width) {
  const map = {};
  map[SHEETS.LOGIN]=[2,4,5,6,7,8,9,10,11];
  map[SHEETS.DEVICE]=[2,3,4,5,6,7];
  map[SHEETS.IP]=[2,3,4,6,7];
  map[SHEETS.REGISTRASI]=[2,4,5,6,7,8,9,11,12,13];
  map[SHEETS.TRANSFER]=[2,3,4,10,11,12];
  map[SHEETS.QRIS]=[2,3,4,5,10];
  map[SHEETS.MUTASI]=[2,3,4,5,6,7,8,15,16,17];
  map[SHEETS.SALDO]=[2,4,6];
  map[SHEETS.PASSWORD]=[2,5,6,7];
  map[SHEETS.PIN]=[2,5,6,7,8,9,10];
  map[SHEETS.PROFILE]=[2,4,5,6,7,8,9,12,13];
  map[SHEETS.BI_FAST]=[2,3,4,9,10];
  map[SHEETS.REALTIME]=[3,4,5];
  return (map[name] || []).filter(function(c){return c<=width;});
}

function getWrapColumnsForSheet(name) {
  const map={};
  map[SHEETS.LOGIN]=[10,12]; map[SHEETS.REGISTRASI]=[14]; map[SHEETS.TRANSFER]=[13];
  map[SHEETS.QRIS]=[11]; map[SHEETS.MUTASI]=[14]; map[SHEETS.PASSWORD]=[8]; map[SHEETS.PIN]=[11];
  map[SHEETS.PROFILE]=[14]; map[SHEETS.BI_FAST]=[11]; map[SHEETS.REALTIME]=[7]; map[SHEETS.DEVICE]=[6]; map[SHEETS.IP]=[7];
  return map[name] || [];
}

function setCleanWidths(sheet, name, width) {
  const defaults = Array(width).fill(120);
  defaults[0]=145;
  defaults.forEach(function(w,i){ try{sheet.setColumnWidth(i+1,w);}catch(_){} });
  const W=function(obj){ Object.keys(obj).forEach(function(k){ const c=Number(k); if(c<=width) sheet.setColumnWidth(c,obj[k]); }); };
  if(name===SHEETS.MUTASI) W({1:145,2:105,3:190,4:115,5:90,6:145,7:145,8:150,9:145,10:150,11:105,12:120,13:180,14:230,15:145,16:105,17:130});
  else if(name===SHEETS.TRANSFER) W({1:145,2:190,3:145,4:145,5:145,6:150,7:150,8:105,9:120,10:145,11:105,12:130,13:230,14:100});
  else if(name===SHEETS.QRIS) W({1:145,2:190,3:145,4:145,5:190,6:145,7:145,8:105,9:120,10:130,11:230,12:100});
  else if(name===SHEETS.BI_FAST) W({1:145,2:190,3:145,4:145,5:145,6:150,7:105,8:120,9:105,10:130,11:230,12:100});
  else if(name===SHEETS.SALDO) W({1:145,2:160,3:150,4:190,5:105,6:170,7:105});
  else if(name===SHEETS.REALTIME) W({1:145,2:105,3:125,4:190,5:170,6:105,7:230,8:110});
  else if(name===SHEETS.PROFILE) W({1:145,2:190,3:105,4:170,5:210,6:150,7:190,8:145,9:155,10:145,11:220,12:170,13:155,14:230,15:105});
  else if(name===SHEETS.REGISTRASI) W({1:145,2:190,3:105,4:170,5:210,6:150,7:145,8:190,9:160,10:145,11:170,12:155,13:160,14:230,15:105});
}

function applySheetDropdowns(sheet) {
  const name=sheet.getName();
  const rows=Math.max(sheet.getMaxRows()-1,1);
  const lists={
    status:['SUCCESS','FAILED','PENDING'], direction:['in','out'],
    type:['TRANSFER','BI-FAST','QRIS','MUTASI','SALDO','LOGIN','REGISTRASI','PASSWORD','PIN','RTGS'],
    transfer:['Sesama Bank','Antar Bank','BI-FAST','RTGS','Virtual Account','E-Wallet'],
    method:['internal','interbank','bi_fast','rtgs','qris','bank_transfer','virtual_account','ewallet'],
    language:['Bahasa Indonesia','English'],
    display:['Otomatis — mengikuti ukuran layar','Desktop','Tablet','Mobile'],
    source:['ACCOUNT-SNAPSHOT','TRANSFER-OUT','TRANSFER-IN','QRIS','MUTASI','BI-FAST-OUT'],
    passwordAction:['PASSWORD_RESET_REQUEST','PASSWORD_RESET','PASSWORD_CHANGE'],
    pinAction:['PIN_SET','PIN_CHANGE','PIN_RESET','TRANSACTION_PIN']
  };
  function rule(values){
    // Allow invalid is intentional: API/backfill rows may contain a future method.
    // The dropdown remains available, but Google Sheets will not show a red error popup.
    return SpreadsheetApp.newDataValidation().requireValueInList(values,true).setAllowInvalid(true)
      .setHelpText('Klik ▼ untuk memilih. Nilai dari sistem/API tetap diperbolehkan.').build();
  }
  function setRule(c,v){ if(c<=sheet.getMaxColumns()) sheet.getRange(2,c,rows,1).setDataValidation(rule(v)); }
  if(name===SHEETS.LOGIN) setRule(3,lists.status);
  if(name===SHEETS.REGISTRASI){setRule(3,lists.status);setRule(10,lists.language);}
  if(name===SHEETS.TRANSFER){setRule(8,lists.status);setRule(10,lists.transfer);setRule(12,lists.method);}
  if(name===SHEETS.BI_FAST){setRule(7,lists.status);setRule(10,lists.method);}
  if(name===SHEETS.QRIS){setRule(8,lists.status);setRule(10,lists.method);}
  if(name===SHEETS.MUTASI){setRule(4,lists.type);setRule(5,lists.direction);setRule(11,lists.status);setRule(15,lists.transfer);setRule(17,lists.method);}
  if(name===SHEETS.SALDO){setRule(5,lists.status);setRule(6,lists.source);}
  if(name===SHEETS.PASSWORD){setRule(3,lists.passwordAction);setRule(4,lists.status);}
  if(name===SHEETS.PIN){setRule(3,lists.pinAction);setRule(4,lists.status);setRule(8,lists.display);setRule(9,lists.language);}
  if(name===SHEETS.PROFILE){setRule(3,lists.status);setRule(10,lists.language);setRule(11,lists.display);}
  if(name===SHEETS.IP) setRule(5,lists.status);
}

function applySheetFilter(sheet,width){
  try{if(sheet.getFilter()) sheet.getFilter().remove();}catch(_){}
  const rows=Math.max(sheet.getLastRow(),2);
  try{sheet.getRange(1,1,rows,width).createFilter();}catch(_){}
}

// Stronger normalization for every known legacy spelling.
function normalizeDropdownLegacyValues(sheet){
  const name=sheet.getName(); const last=sheet.getLastRow(); if(last<2)return;
  const rules=[];
  function add(col,map){rules.push({col:col,map:map});}
  const methodMap={'BIFAST':'bi_fast','bifast':'bi_fast','BI-FAST':'bi_fast','bi-fast':'bi_fast','BI_FAST':'bi_fast','rtol':'rtgs','RTOL':'rtgs','RTGS':'rtgs','RTGS_TRANSFER':'rtgs'};
  const transferMap={'BIFAST':'BI-FAST','bifast':'BI-FAST','BI-FAST':'BI-FAST','bi-fast':'BI-FAST','BI_FAST':'BI-FAST','RTOL':'RTGS','rtol':'RTGS','rtgs':'RTGS','RTGS':'RTGS'};
  if(name===SHEETS.TRANSFER){add(10,transferMap);add(12,methodMap);}
  if(name===SHEETS.BI_FAST)add(10,methodMap);
  if(name===SHEETS.QRIS)add(10,methodMap);
  if(name===SHEETS.MUTASI){add(4,{'rtol':'RTGS','RTGS_TRANSFER':'RTGS'});add(15,transferMap);add(17,methodMap);}
  rules.forEach(function(spec){
    const r=sheet.getRange(2,spec.col,last-1,1), vals=r.getValues(); let changed=false;
    vals.forEach(function(row){const v=String(row[0]??'').trim(); if(spec.map[v]!==undefined){row[0]=spec.map[v];changed=true;}});
    if(changed)r.setValues(vals);
  });
}
