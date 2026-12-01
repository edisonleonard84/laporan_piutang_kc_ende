var ALLOWED_SERVICE_NIP_NIK = {
  '724002378': true,
  '550008114': true,
  '585000300': true,
  '585001881': true,
  '585001311': true,
  '590021659': true,
  '590049184': true,
  '984413376-korporat': true
};

function isAllowedServiceNipNik_(value) {
  return ALLOWED_SERVICE_NIP_NIK[String(value || '').replace(/^'/, '').trim()] === true;
}

function onOpen() {
  var ui = SpreadsheetApp.getUi();
  ui.createMenu('⚙️ Update Data')
    .addItem('📥 Impor & Update Data CSV', 'importAllCSVFromFolder')
    .addItem('↕️ Urutkan Berdasarkan Tgl Kirim', 'sortByTglKirim')
    .addItem('↔️ Rapikan Lebar Kolom', 'autoFitColumns')
    .addToUi();
}

/**
 * =========================================================================
 * WEB APP ENDPOINT (doGet & doPost)
 * =========================================================================
 */
function doGet(e) {
  var params = e && e.parameter ? e.parameter : {};
  
  // 1. Integrasi Web Piutang (menggunakan parameter 'token')
  if (params.token !== undefined || params.action === undefined) {
    try {
      var piutangData = getPiutangDataPayload_();
      return ContentService.createTextOutput(JSON.stringify(piutangData))
        .setMimeType(ContentService.MimeType.JSON);
    } catch (err) {
      return ContentService.createTextOutput(JSON.stringify({
        success: false,
        message: err.message
      })).setMimeType(ContentService.MimeType.JSON);
    }
  }

  // 2. Integrasi Web Oranger (menggunakan parameter 'action')
  if (params.action) {
    try {
      if (params.action === 'login_status') {
        return createApiOutput_(getLoginStatus_(params), params.callback);
      }
      if (params.action === 'upload_status') {
        return createApiOutput_(getUploadStatus_(params), params.callback);
      }
      var resultData = getDashboardData(params.action, params);
      return createApiOutput_(resultData, params.callback);
    } catch (error) {
      return createApiOutput_({
        status: 'error',
        message: error.message
      }, params.callback);
    }
  }

  return HtmlService.createTemplateFromFile('index')
    .evaluate()
    .setTitle('Dashboard Transaksi Oranger & Piutang');
}

function doPost(e) {
  var data = {};
  try {
    if (e && e.postData && e.postData.contents) {
      try {
        data = JSON.parse(e.postData.contents);
      } catch (parseErr) {
        data = e.parameter || {};
      }
    } else {
      data = e.parameter || {};
    }
  } catch (ex) {
    data = e.parameter || {};
  }

  var action = data.action || data.parameter && data.parameter.action;

  // Oranger mengirim login melalui form tersembunyi dan membaca hasilnya
  // menggunakan polling action=login_status. Piutang mengirim JSON dan
  // mengharapkan respons login langsung.
  if (action === 'login') {
    if (data.requestId) {
      return handleOrangerLoginRequest_(data);
    }
    return handlePiutangLogin_(data);
  }
  if (action === 'uploadCSV') {
    return handlePiutangUploadCSV_(data);
  }
  if (action === 'importCSVFromFolder') {
    return handlePiutangImportCSVFromFolder_(data);
  }
  if (action === 'sendInvoiceTelegram') {
    return handlePiutangSendInvoiceTelegram_(data);
  }

  if (action === 'upload_csv') {
    return handleOrangerUploadCsv_(data);
  }

  return ContentService.createTextOutput(JSON.stringify({
    success: false,
    message: 'Aksi POST tidak dikenali.'
  })).setMimeType(ContentService.MimeType.JSON);
}

/**
 * =========================================================================
 * MODUL WEB PIUTANG
 * =========================================================================
 */
function getPiutangDataPayload_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  
  // Ambil data dari tab 'Data_Transaksi' untuk laporan utama & detail
  var sheetTrx = ss.getSheetByName("Data_Transaksi");
  var laporanUtama = [];
  var detailTransaksi = [];
  var customerIdsSet = {};

  if (sheetTrx && sheetTrx.getLastRow() > 1) {
    var rawTrx = sheetTrx.getRange(2, 1, sheetTrx.getLastRow() - 1, sheetTrx.getLastColumn()).getValues();
    rawTrx.forEach(function(row) {
      var noResi = String(row[0] || '').replace(/^'/, '').trim();
      var layanan = String(row[1] || '').trim();
      var idPel = String(row[4] || '').trim().toUpperCase();
      var pengirim = String(row[5] || '').trim();
      var penerima = String(row[6] || '').trim();
      var alamat = String(row[7] || '').trim();
      var kota = String(row[8] || '').trim();
      var berat = parseFloat(row[10]) || 0;
      var ongkir = apiNumber_(row[11]);
      var ppn = apiNumber_(row[12]);
      var htnb = apiNumber_(row[13]);
      var totalBea = apiNumber_(row[14]);
      var tglKirim = row[15];
      var namaKorporat = String(row[5] || 'KORPORAT').trim();

      if (idPel) {
        customerIdsSet[idPel] = true;
        laporanUtama.push({
          idPelanggan: idPel,
          namaKorporat: namaKorporat,
          tglTrx: tglKirim,
          trx: 1,
          ongkir: ongkir,
          ppn: ppn,
          htnb: htnb,
          total: totalBea
        });

        detailTransaksi.push({
          noResi: noResi,
          idPelanggan: idPel,
          namaPengirim: pengirim,
          namaPenerima: penerima,
          alamat: alamat,
          kota: kota,
          layanan: layanan,
          berat: berat,
          ongkir: ongkir,
          ppn: ppn,
          htnb: htnb,
          total: totalBea,
          tglTrx: tglKirim
        });
      }
    });
  }

  return {
    success: true,
    customerIds: Object.keys(customerIdsSet),
    laporanUtama: laporanUtama,
    detailTransaksi: detailTransaksi,
    saldoLalu: getSheetDataAsObjects_("Saldo_Lalu"),
    pelunasan: getSheetDataAsObjects_("Pelunasan"),
    packing: getSheetDataAsObjects_("Packing"),
    noSurat: getSheetDataAsObjects_("No_Surat")
  };
}

function getSheetDataAsObjects_(sheetName) {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(sheetName);
  if (!sheet || sheet.getLastRow() < 2) return [];
  var data = sheet.getDataRange().getValues();
  var headers = data[0].map(function(h) { return String(h).trim(); });
  var result = [];
  for (var i = 1; i < data.length; i++) {
    var obj = {};
    for (var j = 0; j < headers.length; j++) {
      obj[headers[j]] = data[i][j];
    }
    result.push(obj);
  }
  return result;
}

function getPiutangUserDirectory_() {
  var sheets = SpreadsheetApp.getActiveSpreadsheet().getSheets();
  for (var i = 0; i < sheets.length; i++) {
    var sheet = sheets[i];
    if (sheet.getLastRow() < 1 || sheet.getLastColumn() < 4) continue;

    var headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0]
      .map(function(header) {
        return String(header || '').trim().toLowerCase();
      });
    var requiredHeaders = ['username', 'password', 'displayname', 'role_user'];
    var hasAllHeaders = requiredHeaders.every(function(header) {
      return headers.indexOf(header) !== -1;
    });
    if (!hasAllHeaders) continue;

    return {
      sheet: sheet,
      usernameColumn: headers.indexOf('username'),
      passwordColumn: headers.indexOf('password'),
      displayNameColumn: headers.indexOf('displayname'),
      roleColumn: headers.indexOf('role_user')
    };
  }
  return null;
}

function findPiutangUser_(username, password) {
  var directory = getPiutangUserDirectory_();
  if (!directory || directory.sheet.getLastRow() < 2) return null;

  var values = directory.sheet.getRange(
    2,
    1,
    directory.sheet.getLastRow() - 1,
    directory.sheet.getLastColumn()
  ).getValues();

  for (var i = 0; i < values.length; i++) {
    var row = values[i];
    var rowUsername = String(row[directory.usernameColumn] || '').trim();
    var rowPassword = String(row[directory.passwordColumn] || '').trim();
    if (rowUsername !== username || rowPassword !== password) continue;

    var role = String(row[directory.roleColumn] || '').trim().toLowerCase();
    if (role !== 'superuser' && role !== 'admin' && role !== 'user') return null;

    return {
      username: rowUsername,
      displayName: String(row[directory.displayNameColumn] || rowUsername).trim(),
      role: role
    };
  }
  return null;
}

function handlePiutangLogin_(data) {
  var username = String(data.username || '').trim();
  var password = String(data.password || '').trim();
  var user = username && password ? findPiutangUser_(username, password) : null;

  if (user) {
    var token = 'token_piutang_' + Date.now();
    CacheService.getScriptCache().put(
      'piutang_session_' + token,
      JSON.stringify({ username: user.username, role: user.role }),
      21600
    );
    return ContentService.createTextOutput(JSON.stringify({
      success: true,
      token: token,
      user: user
    })).setMimeType(ContentService.MimeType.JSON);
  }

  return ContentService.createTextOutput(JSON.stringify({
    success: false,
    message: 'Username, password, atau role tidak sesuai database.'
  })).setMimeType(ContentService.MimeType.JSON);
}

function handleOrangerLoginRequest_(data) {
  var requestId = String(data.requestId || '').trim();
  var result;
  if (!requestId) {
    result = { status: 'error', message: 'Request login tidak valid.' };
  } else {
    result = handleOrangerLogin_(data);
    CacheService.getScriptCache().put(
      'oranger_login_' + requestId,
      JSON.stringify(result),
      300
    );
  }

  // Form POST tidak dapat membaca responsnya di browser karena target iframe.
  return ContentService.createTextOutput(JSON.stringify({
    status: 'accepted',
    requestId: requestId
  })).setMimeType(ContentService.MimeType.JSON);
}

function getLoginStatus_(params) {
  var requestId = String(params.requestId || '').trim();
  if (!requestId) {
    return { status: 'error', message: 'Request login tidak valid.' };
  }

  var cached = CacheService.getScriptCache().get('oranger_login_' + requestId);
  if (!cached) {
    return { status: 'success', loginStatus: 'pending' };
  }

  var result = JSON.parse(cached);
  return {
    status: 'success',
    loginStatus: result.status === 'success' ? 'complete' : 'error',
    result: result
  };
}

function getUploadStatus_(params) {
  var requestId = String(params.requestId || '').trim();
  if (!requestId) {
    return { status: 'error', message: 'Request upload tidak valid.' };
  }

  var cached = CacheService.getScriptCache().get('oranger_upload_' + requestId);
  if (!cached) {
    return { status: 'success', uploadStatus: 'pending' };
  }

  var result = JSON.parse(cached);
  return {
    status: 'success',
    uploadStatus: result.status === 'success' ? 'complete' : 'error',
    result: result
  };
}

function handlePiutangUploadCSV_(data) {
  var token = String(data.token || '').trim();
  var session = token
    ? CacheService.getScriptCache().get('piutang_session_' + token)
    : null;
  var user = session ? JSON.parse(session) : null;
  if (!user || (user.role !== 'superuser' && user.role !== 'admin')) {
    return ContentService.createTextOutput(JSON.stringify({
      success: false,
      message: 'Upload file hanya tersedia untuk superuser dan admin.'
    })).setMimeType(ContentService.MimeType.JSON);
  }

  try {
    var records = Array.isArray(data.data) ? data.data : [];
    var result = processPiutangRecords_(records);
    return ContentService.createTextOutput(JSON.stringify({
      success: true,
      inserted: result.inserted,
      duplicate: result.duplicate,
      invalid: result.invalid,
      message: 'Upload CSV piutang berhasil diproses.'
    })).setMimeType(ContentService.MimeType.JSON);
  } catch (error) {
    return ContentService.createTextOutput(JSON.stringify({
      success: false,
      message: error.message
    })).setMimeType(ContentService.MimeType.JSON);
  }
}

function handlePiutangImportCSVFromFolder_(data) {
  var token = String(data.token || '').trim();
  var session = token
    ? CacheService.getScriptCache().get('piutang_session_' + token)
    : null;
  var user = session ? JSON.parse(session) : null;
  if (!user || (user.role !== 'superuser' && user.role !== 'admin')) {
    return createPiutangJsonOutput_({
      success: false,
      message: 'Impor CSV hanya tersedia untuk superuser dan admin.'
    });
  }

  try {
    var result = importAllCSVFromFolder();
    return createPiutangJsonOutput_({
      success: true,
      filesProcessed: result.filesProcessed,
      inserted: result.inserted,
      duplicate: result.duplicate,
      invalid: result.invalid,
      message: 'Impor CSV dari Google Drive berhasil diproses.'
    });
  } catch (error) {
    return createPiutangJsonOutput_({
      success: false,
      message: error.message
    });
  }
}

function handlePiutangSendInvoiceTelegram_(data) {
  var token = String(data.token || '').trim();
  var session = token
    ? CacheService.getScriptCache().get('piutang_session_' + token)
    : null;
  var user = session ? JSON.parse(session) : null;
  if (!user || (user.role !== 'superuser' && user.role !== 'admin')) {
    return createPiutangJsonOutput_({
      success: false,
      message: 'Pengiriman invoice Telegram hanya tersedia untuk superuser dan admin.'
    });
  }

  try {
    var customerId = String(data.customerId || '').trim().toUpperCase();
    if (!customerId || customerId.length > 80) {
      throw new Error('ID pelanggan tidak valid.');
    }

    var recipient = getPiutangTelegramChatId_(customerId);
    if (!recipient) {
      throw new Error('Telegram chat ID pelanggan belum diisi pada sheet No_Surat.');
    }

    var fileName = String(data.fileName || '').replace(/[^A-Za-z0-9._-]/g, '_');
    if (!fileName || !/\.pdf$/i.test(fileName)) {
      throw new Error('Nama lampiran PDF tidak valid.');
    }

    var pdfBase64 = String(data.pdfBase64 || '');
    var maxBase64Length = 12 * 1024 * 1024 * 4 / 3 + 8;
    if (!pdfBase64 || pdfBase64.length > maxBase64Length ||
        !/^[A-Za-z0-9+/]+={0,2}$/.test(pdfBase64) || pdfBase64.length % 4 !== 0) {
      throw new Error('Lampiran PDF kosong, terlalu besar (maksimal 12 MB), atau tidak valid.');
    }

    var pdfBytes = Utilities.base64Decode(pdfBase64);
    if (pdfBytes.length > 12 * 1024 * 1024) {
      throw new Error('Ukuran PDF maksimal 12 MB.');
    }
    if (pdfBytes.length < 5 || pdfBytes[0] !== 37 || pdfBytes[1] !== 80 ||
        pdfBytes[2] !== 68 || pdfBytes[3] !== 70 || pdfBytes[4] !== 45) {
      throw new Error('Lampiran yang dikirim bukan file PDF yang valid.');
    }

    var details = data.invoiceDetails || {};
    var caption = [
      'Invoice tagihan PT Pos Indonesia (Persero) - Kantor Pos Ende 86300',
      'Nama pelanggan: ' + getPiutangTelegramCaptionValue_(details.customerName),
      'ID pelanggan: ' + customerId,
      'Periode: ' + getPiutangTelegramCaptionValue_(details.period),
      'Total kiriman: ' + getPiutangTelegramCaptionValue_(details.itemCount),
      'Biaya kirim: ' + getPiutangTelegramCaptionValue_(details.shippingFee),
      'Biaya packing: ' + getPiutangTelegramCaptionValue_(details.packingFee),
      'Denda keterlambatan: ' + getPiutangTelegramCaptionValue_(details.lateFee),
      'Total tagihan: ' + getPiutangTelegramCaptionValue_(details.totalAmount),
      'Rincian pembayaran dan transaksi terdapat pada PDF terlampir.'
    ].join('\n');
    if (caption.length > 1024) {
      throw new Error('Keterangan invoice melebihi batas Telegram.');
    }

    var properties = PropertiesService.getScriptProperties();
    var botToken = String(properties.getProperty('TELEGRAM_BOT_TOKEN') || '').trim();
    if (!botToken) {
      throw new Error('TELEGRAM_BOT_TOKEN belum diatur pada Script Properties.');
    }

    var telegramResponse;
    try {
      telegramResponse = UrlFetchApp.fetch(
        'https://api.telegram.org/bot' + botToken + '/sendDocument',
        {
          method: 'post',
          payload: {
            chat_id: recipient,
            document: Utilities.newBlob(pdfBytes, 'application/pdf', fileName),
            caption: caption
          },
          muteHttpExceptions: true
        }
      );
    } catch (requestError) {
      throw new Error('Tidak dapat menghubungi Telegram API.');
    }
    var telegramResult = parseTelegramApiResponse_(telegramResponse, 'mengirim invoice PDF');
    var messageId = telegramResult.result && telegramResult.result.message_id;
    if (!messageId) throw new Error('Telegram tidak mengembalikan ID pesan.');

    return createPiutangJsonOutput_({
      success: true,
      message: 'Invoice PDF berhasil dikirim melalui Telegram.',
      messageId: messageId
    });
  } catch (error) {
    return createPiutangJsonOutput_({
      success: false,
      message: error.message || 'Pengiriman invoice Telegram gagal.'
    });
  }
}

function getPiutangTelegramChatId_(customerId) {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('No_Surat');
  if (!sheet || sheet.getLastRow() < 2) {
    throw new Error('Sheet No_Surat tidak ditemukan atau belum berisi data.');
  }

  var values = sheet.getDataRange().getValues();
  var headers = values[0].map(function(value) {
    return String(value || '').trim().toLowerCase().replace(/[^a-z0-9]/g, '');
  });
  var customerColumn = headers.indexOf('idpelanggan');
  if (customerColumn === -1) customerColumn = headers.indexOf('idpel');
  var chatIdColumn = headers.indexOf('telegramchatid');
  if (chatIdColumn === -1) chatIdColumn = headers.indexOf('telegramid');
  if (chatIdColumn === -1) chatIdColumn = headers.indexOf('chatid');
  if (customerColumn === -1) {
    throw new Error('Kolom ID Pelanggan tidak ditemukan pada sheet No_Surat.');
  }
  if (chatIdColumn === -1) {
    throw new Error('Tambahkan kolom telegram_chat_id pada sheet No_Surat.');
  }

  var row = null;
  for (var i = 1; i < values.length; i++) {
    if (String(values[i][customerColumn] || '').trim().toUpperCase() === customerId) {
      row = values[i];
      break;
    }
  }
  if (!row) throw new Error('ID pelanggan tidak ditemukan pada sheet No_Surat.');

  var chatId = String(row[chatIdColumn] || '').trim();
  if (!/^-?\d{5,20}$/.test(chatId)) {
    throw new Error('Telegram chat ID pelanggan belum valid pada sheet No_Surat.');
  }
  return chatId;
}

function getPiutangTelegramCaptionValue_(value) {
  var text = String(value == null ? '' : value)
    .replace(/[\u0000-\u001F\u007F]/g, ' ')
    .trim();
  if (text.length > 160) throw new Error('Data keterangan invoice terlalu panjang.');
  return text || '-';
}

function parseTelegramApiResponse_(response, operation) {
  var status = response.getResponseCode();
  var body = response.getContentText();
  var result;
  try {
    result = JSON.parse(body);
  } catch (error) {
    throw new Error('Respons Telegram tidak valid saat ' + operation + '.');
  }
  if (status < 200 || status >= 300 || result.ok !== true) {
    var message = result.description
      ? result.description
      : 'HTTP ' + status;
    throw new Error('Gagal ' + operation + ' (' + status + '): ' + message);
  }
  return result;
}

function createPiutangJsonOutput_(data) {
  return ContentService.createTextOutput(JSON.stringify(data))
    .setMimeType(ContentService.MimeType.JSON);
}

function processPiutangRecords_(records) {
  if (!records.length) throw new Error('Tidak ada baris transaksi untuk diunggah.');

  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Data_Transaksi');
  if (!sheet) throw new Error('Tab "Data_Transaksi" tidak ditemukan.');

  var lastColumn = Math.max(sheet.getLastColumn(), 19);
  var headers = sheet.getRange(1, 1, 1, lastColumn).getValues()[0];
  var sourceKeys = Object.keys(records[0]);
  var sourceKeyByNormalized = {};
  sourceKeys.forEach(function(key) {
    var normalized = normalizeCsvHeader_(key);
    if (normalized && sourceKeyByNormalized[normalized] === undefined) {
      sourceKeyByNormalized[normalized] = key;
    }
  });

  var destinationSourceKeys = [];
  var dateColumns = [];
  headers.forEach(function(header, index) {
    var normalized = normalizeCsvHeader_(header);
    destinationSourceKeys[index] = sourceKeyByNormalized[normalized];
    if (normalized === 'tglkirim' || normalized === 'tanggalkirim') dateColumns.push(index);
  });
  if (destinationSourceKeys[0] === undefined) {
    throw new Error('Kolom "No Resi" tidak ditemukan pada data CSV.');
  }

  var existingResi = {};
  if (sheet.getLastRow() > 1) {
    sheet.getRange(2, 1, sheet.getLastRow() - 1, 1).getValues().forEach(function(row) {
      var resi = String(row[0] || '').replace(/^'/, '').trim();
      if (resi) existingResi[resi] = true;
    });
  }

  var rowsToAdd = [];
  var duplicate = 0;
  var invalid = 0;
  records.forEach(function(record) {
    var resiKey = destinationSourceKeys[0];
    var noResi = String(record[resiKey] || '').replace(/^'/, '').trim();
    if (!noResi) {
      invalid++;
      return;
    }
    if (existingResi[noResi]) {
      duplicate++;
      return;
    }

    var row = [];
    for (var column = 0; column < lastColumn; column++) {
      var sourceKey = destinationSourceKeys[column];
      var value = sourceKey === undefined ? '' : record[sourceKey] || '';
      if (dateColumns.indexOf(column) !== -1) value = convertCsvDate_(value);
      row.push(value);
    }
    rowsToAdd.push(row);
    existingResi[noResi] = true;
  });

  if (rowsToAdd.length) {
    var firstRow = sheet.getLastRow() + 1;
    sheet.getRange(firstRow, 1, rowsToAdd.length, lastColumn).setValues(rowsToAdd);
    dateColumns.forEach(function(column) {
      sheet.getRange(firstRow, column + 1, rowsToAdd.length, 1).setNumberFormat('dd-mmm-yyyy');
    });
  }

  return { inserted: rowsToAdd.length, duplicate: duplicate, invalid: invalid };
}

/**
 * =========================================================================
 * MODUL WEB ORANGER (Dashboard & Fitur Pendukung)
 * =========================================================================
 */
function createApiOutput_(data, callback) {
  var serialized = JSON.stringify(data)
    .replace(/\u2028/g, '\\u2028')
    .replace(/\u2029/g, '\\u2029');
  var callbackName = String(callback || '');
  if (!callbackName) {
    return ContentService.createTextOutput(serialized)
      .setMimeType(ContentService.MimeType.JSON);
  }
  if (!/^[A-Za-z_$][0-9A-Za-z_$]*$/.test(callbackName)) {
    return ContentService.createTextOutput(JSON.stringify({
      status: 'error',
      message: 'Nama callback tidak valid.'
    })).setMimeType(ContentService.MimeType.JSON);
  }
  return ContentService.createTextOutput(callbackName + '(' + serialized + ');')
    .setMimeType(ContentService.MimeType.JAVASCRIPT);
}

function getDashboardData(action, params) {
  params = params || {};
  var sessionUser = getOrangerSessionUser_(params);
  if (!sessionUser) {
    return { status: 'error', message: 'Sesi login tidak valid atau sudah kedaluwarsa.' };
  }
  var canViewAllData = sessionUser.role === 'superuser' || sessionUser.role === 'admin';

  if (action === 'rekap') {
    var rekapCacheKey = 'oranger_rekap_' + [
      params.bulan || '',
      params.tahun || '',
      params.tanggalDari || '',
      params.tanggalSampai || '',
      canViewAllData ? 'all' : sessionUser.username
    ].join('_').replace(/[^A-Za-z0-9_]/g, '').slice(0, 180);
    if (!params.refresh) {
      var cachedRekap = CacheService.getScriptCache().get(rekapCacheKey);
      if (cachedRekap) return JSON.parse(cachedRekap);
    }
    var rekap = getStatistikKaryawan_(
      params.bulan || null,
      params.tahun || null,
      params.tanggalDari || null,
      params.tanggalSampai || null
    );
    if (!canViewAllData) {
      rekap = rekap.filter(function(item) {
        return isOrangerRecordOwnedByUser_(item, sessionUser);
      });
    }
    var rekapResult = {
      status: 'success',
      total_karyawan: rekap.length,
      tanggalDari: params.tanggalDari || '',
      tanggalSampai: params.tanggalSampai || '',
      data: rekap
    };
    if (!params.refresh) {
      CacheService.getScriptCache().put(rekapCacheKey, JSON.stringify(rekapResult), 120);
    }
    return rekapResult;
  }

  if (action === 'rekap_bulanan') {
    if (!canViewAllData && !isOrangerNipAllowed_(params.nip, sessionUser)) {
      return { status: 'error', message: 'Anda tidak memiliki akses ke data petugas lain.' };
    }
    var report = getRekapBulananByNip_(String(params.nip || '').trim(), params.bulan, params.tahun);
    return {
      status: 'success',
      nipNik: report.nipNik,
      namaPetugas: report.namaPetugas,
      periodLabel: report.periodLabel,
      data: report.data
    };
  }

  if (action === 'detail_karyawan') {
    var nip = String(params.nip || '').trim();
    if (!canViewAllData && !isOrangerNipAllowed_(nip, sessionUser)) {
      return { status: 'error', message: 'Anda tidak memiliki akses ke detail petugas lain.' };
    }
    var detail = getTransaksiByNip_(nip, params.bulan, params.tahun);
    return { status: 'success', nip: nip, total_transaksi: detail.length, data: detail };
  }

  if (action === 'visitor_stats') {
    return { status: 'success', totalVisits: 1, activeCount: 1, activeVisitors: [] };
  }

  return { status: 'error', message: 'Aksi tidak dikenali.' };
}

function getOrangerSessionUser_(params) {
  var token = String(params && params.sessionToken || '').trim();
  if (!token) return null;
  var cached = CacheService.getScriptCache().get('oranger_session_' + token);
  if (!cached) return null;
  try {
    var user = JSON.parse(cached);
    return user && user.username && user.role ? user : null;
  } catch (error) {
    return null;
  }
}

function normalizeOrangerIdentity_(value) {
  return String(value || '').replace(/^'/, '').trim().toLowerCase().replace(/\s+/g, ' ');
}

function isOrangerRecordOwnedByUser_(record, user) {
  var username = normalizeOrangerIdentity_(user && user.username);
  var displayName = normalizeOrangerIdentity_(user && user.displayName);
  var nipNik = normalizeOrangerIdentity_(record && record.nipNik);
  var namaPetugas = normalizeOrangerIdentity_(record && record.namaPetugas);
  return (username && nipNik === username) || (displayName && namaPetugas === displayName);
}

function isOrangerNipAllowed_(nip, user) {
  return normalizeOrangerIdentity_(nip) === normalizeOrangerIdentity_(user && user.username);
}

function handleOrangerLogin_(data) {
  var username = String(data.username || '').trim();
  var password = String(data.password || '').trim();
  var user = username && password ? findPiutangUser_(username, password) : null;
  if (!user) {
    return {
      status: 'error',
      message: 'Username, password, atau role tidak sesuai database.'
    };
  }

  var sessionToken = 'token_oranger_' + Date.now();
  CacheService.getScriptCache().put(
    'oranger_session_' + sessionToken,
    JSON.stringify({ username: user.username, displayName: user.displayName, role: user.role }),
    21600
  );
  return {
    status: 'success',
    sessionToken: sessionToken,
    user: user
  };
}

function handleOrangerUploadCsv_(data) {
  var requestId = String(data.requestId || '').trim();
  var token = String(data.sessionToken || '').trim();
  var session = token
    ? CacheService.getScriptCache().get('oranger_session_' + token)
    : null;
  var user = session ? JSON.parse(session) : null;
  var result;

  if (!requestId) {
    result = {
      status: 'error',
      message: 'Request upload tidak valid.'
    };
  } else if (!user || (user.role !== 'superuser' && user.role !== 'admin')) {
    result = {
      status: 'error',
      message: 'Upload file hanya tersedia untuk superuser dan admin.'
    };
  } else {
    try {
      result = processOrangerCsv_(data);
    } catch (error) {
      result = { status: 'error', message: error.message };
    }
  }

  CacheService.getScriptCache().put(
    'oranger_upload_' + requestId,
    JSON.stringify(result),
    600
  );
  return ContentService.createTextOutput(JSON.stringify({
    status: 'accepted',
    requestId: requestId
  })).setMimeType(ContentService.MimeType.JSON);
}

function processOrangerCsv_(data, validatePiutangHeaders) {
  var csvContent = String(data.csvContent || '').replace(/^\uFEFF/, '');
  if (!csvContent.trim()) throw new Error('File CSV kosong.');
  if (csvContent.length > 5 * 1024 * 1024) throw new Error('Ukuran file maksimal 5 MB.');

  var rows = parseCsvRows_(csvContent);
  if (rows.length < 2) throw new Error('CSV tidak memiliki data transaksi.');

  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Data_Transaksi');
  if (!sheet) throw new Error('Tab "Data_Transaksi" tidak ditemukan.');

  var lastColumn = Math.max(sheet.getLastColumn(), 19);
  var destinationHeaders = sheet.getRange(1, 1, 1, lastColumn).getValues()[0];
  var sourceHeaders = rows[0];
  var sourceIndexByHeader = {};
  sourceHeaders.forEach(function(header, index) {
    var key = normalizeCsvHeader_(header);
    if (key && sourceIndexByHeader[key] === undefined) sourceIndexByHeader[key] = index;
  });
  var destinationIndexes = [];
  var dateColumnIndexes = [];
  destinationHeaders.forEach(function(header, index) {
    var normalizedHeader = normalizeCsvHeader_(header);
    var sourceIndex = sourceIndexByHeader[normalizedHeader];
    if (sourceIndex === undefined && normalizedHeader === 'noresi') {
      sourceIndex = sourceIndexByHeader.resi;
    }
    if (sourceIndex === undefined && normalizedHeader === 'tglkirim') {
      ['tanggalkirim', 'tgltransaksi', 'tanggaltransaksi'].some(function(alias) {
        sourceIndex = sourceIndexByHeader[alias];
        return sourceIndex !== undefined;
      });
    }
    destinationIndexes[index] = sourceIndex;
    if (normalizedHeader === 'tglkirim' || normalizedHeader === 'tanggalkirim') {
      dateColumnIndexes.push(index);
    }
  });
  if (validatePiutangHeaders) {
    validatePiutangCsvHeaders_(sourceHeaders);
  }
  if (destinationIndexes[0] === undefined) {
    throw new Error('Kolom "No Resi" tidak ditemukan pada baris header CSV.');
  }
  var existingResi = {};
  if (sheet.getLastRow() > 1) {
    sheet.getRange(2, 1, sheet.getLastRow() - 1, 1).getValues().forEach(function(row) {
      var value = String(row[0] || '').replace(/^'/, '').trim();
      if (value) existingResi[value] = true;
    });
  }

  var rowsToAdd = [];
  var duplicatesSkipped = 0;
  var invalidRowsSkipped = 0;
  for (var i = 1; i < rows.length; i++) {
    var source = rows[i];
    if (!source.some(function(value) { return String(value || '').trim(); })) continue;
    var noResi = String(source[destinationIndexes[0]] || '').replace(/^'/, '').trim();
    if (!noResi) {
      invalidRowsSkipped++;
      continue;
    }
    if (existingResi[noResi]) {
      duplicatesSkipped++;
      continue;
    }
    var target = [];
    for (var column = 0; column < lastColumn; column++) {
      var sourceIndex = destinationIndexes[column];
      var cellValue = sourceIndex === undefined ? '' : source[sourceIndex] || '';
      if (dateColumnIndexes.indexOf(column) !== -1) {
        cellValue = convertCsvDate_(cellValue);
      }
      target.push(cellValue);
    }
    rowsToAdd.push(target);
    existingResi[noResi] = true;
  }

  if (rowsToAdd.length) {
    sheet.getRange(sheet.getLastRow() + 1, 1, rowsToAdd.length, lastColumn).setValues(rowsToAdd);
    dateColumnIndexes.forEach(function(column) {
      sheet.getRange(sheet.getLastRow() - rowsToAdd.length + 1, column + 1, rowsToAdd.length, 1)
        .setNumberFormat('dd-mmm-yyyy');
    });
  }
  return {
    status: 'success',
    rowsAdded: rowsToAdd.length,
    duplicatesSkipped: duplicatesSkipped,
    disallowedNipSkipped: 0,
    invalidRowsSkipped: invalidRowsSkipped
  };
}

function parseCsvRows_(text) {
  text = String(text || '').replace(/^\uFEFF/, '');
  var firstLine = text.split(/\r?\n/, 1)[0];
  var commaCount = 0, semicolonCount = 0, quotedHeader = false;
  for (var headerIndex = 0; headerIndex < firstLine.length; headerIndex++) {
    var headerChar = firstLine.charAt(headerIndex);
    if (headerChar === '"') {
      if (quotedHeader && firstLine.charAt(headerIndex + 1) === '"') {
        headerIndex++;
      } else {
        quotedHeader = !quotedHeader;
      }
    } else if (!quotedHeader && headerChar === ',') {
      commaCount++;
    } else if (!quotedHeader && headerChar === ';') {
      semicolonCount++;
    }
  }
  var delimiter = semicolonCount > commaCount ? ';' : ',';
  var rows = [], row = [], value = '', quoted = false;
  for (var i = 0; i < text.length; i++) {
    var ch = text.charAt(i);
    if (ch === '"') {
      if (quoted && text.charAt(i + 1) === '"') {
        value += '"';
        i++;
      } else {
        quoted = !quoted;
      }
    } else if (ch === delimiter && !quoted) {
      row.push(value);
      value = '';
    } else if ((ch === '\n' || ch === '\r') && !quoted) {
      if (ch === '\r' && text.charAt(i + 1) === '\n') i++;
      row.push(value);
      rows.push(row);
      row = [];
      value = '';
    } else {
      value += ch;
    }
  }
  if (value || row.length) {
    row.push(value);
    rows.push(row);
  }
  if (quoted) throw new Error('CSV memiliki tanda kutip yang tidak berpasangan.');
  return rows;
}

function validatePiutangCsvHeaders_(headers) {
  var normalizedHeaders = headers.map(normalizeCsvHeader_);
  var requiredGroups = [
    { label: 'No Resi', keys: ['noresi', 'resi'] },
    { label: 'ID Pelanggan', keys: ['idpelanggan'] },
    { label: 'Tgl Kirim', keys: ['tglkirim', 'tanggalkirim', 'tgltransaksi', 'tanggaltransaksi'] }
  ];
  requiredGroups.forEach(function(group) {
    var found = group.keys.some(function(key) {
      return normalizedHeaders.indexOf(key) !== -1;
    });
    if (!found) {
      throw new Error('Kolom wajib "' + group.label + '" tidak ditemukan. Gunakan CSV detail Data_Transaksi.');
    }
  });
}

function normalizeCsvHeader_(value) {
  return String(value || '')
    .replace(/^\uFEFF/, '')
    .trim()
    .toLowerCase()
    .replace(/[^a-z0-9]/g, '');
}

function convertCsvDate_(value) {
  if (value instanceof Date) return value;
  var text = String(value || '').trim();
  if (!text) return '';

  if (/^\d{10}$/.test(text)) return new Date(Number(text) * 1000);
  if (/^\d{13}$/.test(text)) return new Date(Number(text));

  var parts = text.match(/^(\d{1,2})[\\/-](\d{1,2})[\\/-](\d{4})$/);
  if (parts) return new Date(Number(parts[3]), Number(parts[2]) - 1, Number(parts[1]));

  var parsed = new Date(text);
  return isNaN(parsed.getTime()) ? value : parsed;
}

/**
 * =========================================================================
 * FUNGSI UTILITY & IMPORT CSV ORANGER
 * =========================================================================
 */
function importAllCSVFromFolder() {
  var folderId = "1Y-N8ZUMkgU3zK2UHZUTOzXseDtiJyqdU";
  var folder = DriveApp.getFolderById(folderId);
  var files = getAllCsvFilesFromFolderAndSubfolders(folder);
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Data_Transaksi");
  if (!sheet) {
    throw new Error('Tab "Data_Transaksi" tidak ditemukan.');
  }
  if (!files.length) {
    throw new Error('Tidak ada file CSV di folder sumber Google Drive.');
  }

  var csvDocuments = files.map(function(file) {
    var content = file.getBlob().getDataAsString('UTF-8').replace(/^\uFEFF/, '');
    if (!content.trim()) {
      throw new Error(file.getName() + ': CSV kosong.');
    }
    var rows = parseCsvRows_(content);
    if (rows.length < 2) {
      throw new Error(file.getName() + ': CSV tidak memiliki data transaksi.');
    }
    try {
      validatePiutangCsvHeaders_(rows[0]);
    } catch (error) {
      throw new Error(file.getName() + ': ' + error.message);
    }
    return { name: file.getName(), content: content };
  });

  var totals = { filesProcessed: 0, inserted: 0, duplicate: 0, invalid: 0 };
  csvDocuments.forEach(function(document) {
    var result = processOrangerCsv_({ csvContent: document.content }, true);
    totals.filesProcessed++;
    totals.inserted += result.rowsAdded;
    totals.duplicate += result.duplicatesSkipped;
    totals.invalid += result.invalidRowsSkipped;
  });
  return totals;
}

function getAllCsvFilesFromFolderAndSubfolders(parentFolder) {
  var fileList = [];
  var files = parentFolder.getFilesByType(MimeType.CSV);
  while (files.hasNext()) {
    fileList.push(files.next());
  }
  var subfolders = parentFolder.getFolders();
  while (subfolders.hasNext()) {
    var subfolder = subfolders.next();
    fileList = fileList.concat(getAllCsvFilesFromFolderAndSubfolders(subfolder));
  }
  return fileList;
}

function sortByTglKirim() {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Data_Transaksi");
  if (!sheet) return;
  var lastRow = sheet.getLastRow();
  var lastCol = sheet.getLastColumn();
  if (lastRow > 1) {
    sheet.getRange(2, 1, lastRow - 1, lastCol).sort({ column: 16, ascending: true });
  }
}

function autoFitColumns() {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Data_Transaksi");
  if (!sheet) return;
  var lastColumn = sheet.getLastColumn();
  if (lastColumn === 0) return;
  sheet.autoResizeColumns(1, lastColumn);
}

function getStatistikKaryawan_(filterBulan, filterTahun, filterTanggalDari, filterTanggalSampai) {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Data_Transaksi");
  if (!sheet || sheet.getLastRow() < 2) return [];
  var data = sheet.getRange(2, 1, sheet.getLastRow() - 1, 19).getValues();
  var rekapMap = {};

  data.forEach(function(row) {
    var noResi = String(row[0] || '').trim();
    if (!noResi) return;
    var nipNik = String(row[18] || '').replace(/^'/, '').trim();
    if (!isAllowedServiceNipNik_(nipNik)) return;
    if (!isTransactionDateInRange_(row[15], filterBulan, filterTahun, filterTanggalDari, filterTanggalSampai)) return;
    var layanan = String(row[1] || 'LAINNYA').trim();
    var berat = parseFloat(row[10]) || 0;
    var ongkir = apiNumber_(row[11]);
    var ppn = apiNumber_(row[12]);
    var htnb = apiNumber_(row[13]);
    var totalBea = apiNumber_(row[14]);
    var namaPetugas = String(row[17] || 'Tanpa Nama').trim();

    var key = nipNik + "_" + namaPetugas;
    if (!rekapMap[key]) {
      rekapMap[key] = {
        nipNik: nipNik,
        namaPetugas: namaPetugas,
        totalTransaksi: 0,
        totalDokumen: 0,
        totalPaket: 0,
        totalBerat: 0,
        totalOngkir: 0,
        totalPpn: 0,
        totalHtnb: 0,
        totalPendapatan: 0,
        rincianLayanan: {}
      };
    }

    var item = rekapMap[key];
    item.totalTransaksi += 1;
    item.totalBerat += berat;
    item.totalOngkir += ongkir;
    item.totalPpn += ppn;
    item.totalHtnb += htnb;
    item.totalPendapatan += totalBea;
    item.rincianLayanan[layanan] = (item.rincianLayanan[layanan] || 0) + 1;
  });

  return Object.values(rekapMap);
}

function getTransaksiByNip_(targetNip, filterBulan, filterTahun) {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Data_Transaksi");
  if (!sheet || sheet.getLastRow() < 2) return [];
  var data = sheet.getRange(2, 1, sheet.getLastRow() - 1, 19).getValues();
  var result = [];

  data.forEach(function(row) {
    var nipNik = String(row[18] || '').replace(/^'/, '').trim();
    if (nipNik !== targetNip) return;
    if (!isTransactionDateInRange_(row[15], filterBulan, filterTahun, null, null)) return;
    result.push({
      noResi: String(row[0] || '').replace(/^'/, ''),
      layanan: row[1],
      pengirim: row[5],
      penerima: row[6],
      kotaTujuan: row[8],
      berat: row[10],
      totalBea: apiNumber_(row[14]),
      tglKirim: row[15],
      jenis: row[16],
      petugas: row[17]
    });
  });
  return result;
}

function getRekapBulananByNip_(targetNip, month, year) {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Data_Transaksi');
  if (!sheet || sheet.getLastRow() < 2) {
    return { nipNik: targetNip, namaPetugas: '-', periodLabel: '-', data: [] };
  }

  var rows = sheet.getRange(2, 1, sheet.getLastRow() - 1, 19).getValues();
  var daily = {};
  var namaPetugas = '-';
  rows.forEach(function(row) {
    var nipNik = String(row[18] || '').replace(/^'/, '').trim();
    if (nipNik !== targetNip || !isAllowedServiceNipNik_(nipNik)) return;
    if (!isTransactionDateInRange_(row[15], month, year, null, null)) return;

    var date = parseTanggal_(row[15]);
    if (!date) return;
    var dateKey = Utilities.formatDate(date, Session.getScriptTimeZone(), 'yyyy-MM-dd');
    if (!daily[dateKey]) {
      daily[dateKey] = {
        tglTransaksi: dateKey,
        jumlahTransaksi: 0,
        biayaPengiriman: 0,
        ppn: 0,
        htnb: 0,
        totalBiayaPengiriman: 0
      };
    }
    var item = daily[dateKey];
    item.jumlahTransaksi += 1;
    item.biayaPengiriman += apiNumber_(row[11]);
    item.ppn += apiNumber_(row[12]);
    item.htnb += apiNumber_(row[13]);
    item.totalBiayaPengiriman += apiNumber_(row[14]);
    namaPetugas = String(row[17] || namaPetugas).trim();
  });

  var result = Object.keys(daily).sort().map(function(key) { return daily[key]; });
  return {
    nipNik: targetNip,
    namaPetugas: namaPetugas,
    periodLabel: String(month || '').padStart(2, '0') + '/' + year,
    data: result
  };
}

function parseTanggal_(val) {
  if (val instanceof Date) return val;
  if (!val) return null;
  if (/^\d{10}$/.test(String(val))) return new Date(Number(val) * 1000);
  if (/^\d{13}$/.test(String(val))) return new Date(Number(val));
  var parsed = new Date(val);
  return isNaN(parsed.getTime()) ? null : parsed;
}

function isTransactionDateInRange_(value, month, year, dateFrom, dateTo) {
  var date = parseTanggal_(value);
  if (!date) return false;
  if (month && year && (date.getMonth() + 1 !== Number(month) || date.getFullYear() !== Number(year))) {
    return false;
  }
  if (dateFrom || dateTo) {
    var dateKey = Utilities.formatDate(date, Session.getScriptTimeZone(), 'yyyy-MM-dd');
    if (dateFrom && dateKey < String(dateFrom)) return false;
    if (dateTo && dateKey > String(dateTo)) return false;
  }
  return true;
}

function apiNumber_(value) {
  if (typeof value === "number") return isFinite(value) ? value : 0;
  var raw = String(value || "").trim().replace(/[^\d,.-]/g, "");
  if (!raw) return 0;
  if (raw.indexOf(",") !== -1 && raw.indexOf(".") !== -1) {
    raw = raw.lastIndexOf(",") > raw.lastIndexOf(".")
      ? raw.replace(/\./g, "").replace(",", ".")
      : raw.replace(/,/g, "");
  } else if (raw.indexOf(",") !== -1) {
    raw = raw.replace(",", ".");
  }
  var number = Number(raw);
  return isFinite(number) ? number : 0;
}
