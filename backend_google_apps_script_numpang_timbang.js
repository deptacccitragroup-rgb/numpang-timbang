const PROP_KEY_ACTIVE_SHEET_ID = 'ACTIVE_MONTHLY_SPREADSHEET_ID';
const PROP_KEY_ACTIVE_YEAR_MONTH = 'ACTIVE_MONTHLY_PERIOD';
const PROP_KEY_ARCHIVE_FOLDER_ID = 'ARCHIVE_MONTHLY_FOLDER_ID';
const ARCHIVE_FOLDER_NAME = 'Arsip_Numpang_Timbang';

/**
 * Mengambil zona waktu skrip Google Apps Script (default: Asia/Jakarta).
 */
function getScriptTimeZoneWIB() {
  return Session.getScriptTimeZone() || 'Asia/Jakarta';
}

/**
 * Mengambil periode tahun_bulan berjalan dengan format yyyy_MM (contoh: 2026_12).
 */
function getCurrentYearMonthWIB() {
  return Utilities.formatDate(new Date(), getScriptTimeZoneWIB(), 'yyyy_MM');
}

/**
 * Mengambil atau membuat folder arsip bulanan di Google Drive.
 */
function getOrCreateArchiveFolder() {
  const props = PropertiesService.getScriptProperties();
  const savedFolderId = props.getProperty(PROP_KEY_ARCHIVE_FOLDER_ID);

  if (savedFolderId) {
    try {
      const folder = DriveApp.getFolderById(savedFolderId);
      if (folder && !folder.isTrashed()) {
        return folder;
      }
    } catch (err) {
      console.warn('Folder arsip tersimpan tidak ditemukan, membuat baru:', err);
    }
  }

  const rootFolder = DriveApp.getRootFolder();
  const rootFolders = rootFolder.getFoldersByName(ARCHIVE_FOLDER_NAME);
  while (rootFolders.hasNext()) {
    const existingInRoot = rootFolders.next();
    if (!existingInRoot.isTrashed()) {
      props.setProperty(PROP_KEY_ARCHIVE_FOLDER_ID, existingInRoot.getId());
      return existingInRoot;
    }
  }

  const folders = DriveApp.getFoldersByName(ARCHIVE_FOLDER_NAME);
  while (folders.hasNext()) {
    const existing = folders.next();
    if (!existing.isTrashed()) {
      props.setProperty(PROP_KEY_ARCHIVE_FOLDER_ID, existing.getId());
      return existing;
    }
  }

  const createdFolder = rootFolder.createFolder(ARCHIVE_FOLDER_NAME);
  props.setProperty(PROP_KEY_ARCHIVE_FOLDER_ID, createdFolder.getId());
  return createdFolder;
}

/**
 * Memindahkan seluruh file spreadsheet bulanan DB_Numpang_Timbang_ ke folder arsip.
 */
function syncExistingMonthlyFilesToArchive() {
  const archiveFolder = getOrCreateArchiveFolder();
  const files = DriveApp.getFiles();
  let movedCount = 0;

  while (files.hasNext()) {
    const file = files.next();
    if (file.isTrashed()) continue;
    const name = file.getName();
    if (name.indexOf('DB_Numpang_Timbang_') === 0) {
      const parents = file.getParents();
      let alreadyInArchive = false;
      while (parents.hasNext()) {
        if (parents.next().getId() === archiveFolder.getId()) {
          alreadyInArchive = true;
          break;
        }
      }
      if (!alreadyInArchive) {
        file.moveTo(archiveFolder);
        movedCount++;
      }
    }
  }

  const syncResult = {
    status: 'ok',
    archiveFolderName: archiveFolder.getName(),
    archiveFolderId: archiveFolder.getId(),
    archiveFolderUrl: archiveFolder.getUrl(),
    movedFilesCount: movedCount
  };
  Logger.log(JSON.stringify(syncResult, null, 2));
  return syncResult;
}

/**
 * Memindahkan satu file berdasarkan ID ke folder arsip.
 */
function moveFileToArchiveFolder(fileId) {
  if (!fileId) return;
  try {
    const archiveFolder = getOrCreateArchiveFolder();
    const file = DriveApp.getFileById(fileId);
    file.moveTo(archiveFolder);
  } catch (err) {
    console.warn('Gagal memindahkan file ke folder arsip:', err);
  }
}

/**
 * Menentukan dan mengembalikan Spreadsheet aktif untuk periode bulan berjalan.
 */
function getTargetSpreadsheet() {
  const props = PropertiesService.getScriptProperties();
  const currentPeriod = getCurrentYearMonthWIB();
  const savedPeriod = props.getProperty(PROP_KEY_ACTIVE_YEAR_MONTH);
  const savedId = props.getProperty(PROP_KEY_ACTIVE_SHEET_ID);
  const expectedName = 'DB_Numpang_Timbang_' + currentPeriod;

  if (savedId && savedPeriod === currentPeriod) {
    try {
      const ss = SpreadsheetApp.openById(savedId);
      const file = DriveApp.getFileById(savedId);
      if (ss && file && !file.isTrashed()) {
        if (ss.getName() !== expectedName) {
          ss.rename(expectedName);
        }
        moveFileToArchiveFolder(savedId);
        return ss;
      }
    } catch (err) {
      console.warn('Spreadsheet bulan aktif tidak dapat dibuka, menjalankan konsolidasi:', err);
    }
  }

  try {
    const boundSs = SpreadsheetApp.getActiveSpreadsheet();
    if (boundSs) {
      const boundName = boundSs.getName();
      if (boundName === expectedName || boundName.indexOf('DB_Numpang_Timbang_') === 0 || boundName.toLowerCase().indexOf('rekap') !== -1) {
        initializeSpreadsheetStructure(boundSs, null);
        props.setProperty(PROP_KEY_ACTIVE_SHEET_ID, boundSs.getId());
        props.setProperty(PROP_KEY_ACTIVE_YEAR_MONTH, currentPeriod);
        return boundSs;
      }
    }
  } catch (boundErr) {
    console.warn('Tidak ada container-bound spreadsheet:', boundErr);
  }

  return consolidateCurrentMonthSpreadsheets(currentPeriod);
}

/**
 * Mengonsolidasikan file spreadsheet pada periode bulan yang sama jika ada duplikat.
 */
function consolidateCurrentMonthSpreadsheets(periodStr) {
  const props = PropertiesService.getScriptProperties();
  const targetPeriod = String(periodStr || getCurrentYearMonthWIB()).trim();
  const legacyDashPeriod = targetPeriod.replace('_', '-');
  const expectedName = 'DB_Numpang_Timbang_' + targetPeriod;
  const legacyName = 'DB_Numpang_Timbang_' + legacyDashPeriod;

  const candidateFiles = [];
  const seenFileIds = new Set();

  [expectedName, legacyName].forEach(function(searchName) {
    const it = DriveApp.getFilesByName(searchName);
    while (it.hasNext()) {
      const f = it.next();
      if (!f.isTrashed() && !seenFileIds.has(f.getId())) {
        seenFileIds.add(f.getId());
        candidateFiles.push(f);
      }
    }
  });

  if (candidateFiles.length > 0) {
    let bestFile = candidateFiles[0];
    let bestRowCount = -1;

    for (let i = 0; i < candidateFiles.length; i++) {
      try {
        const tempSs = SpreadsheetApp.openById(candidateFiles[i].getId());
        const tempSheet = ensureDataSheetOnSpreadsheet(tempSs);
        const rCount = tempSheet ? tempSheet.getLastRow() : 0;
        if (rCount > bestRowCount) {
          bestRowCount = rCount;
          bestFile = candidateFiles[i];
        }
      } catch (e) {
        console.warn('Gagal memeriksa jumlah baris kandidat spreadsheet:', e);
      }
    }

    const primarySs = SpreadsheetApp.openById(bestFile.getId());
    if (primarySs.getName() !== expectedName) {
      primarySs.rename(expectedName);
    }
    moveFileToArchiveFolder(primarySs.getId());
    initializeSpreadsheetStructure(primarySs, null);

    for (let j = 0; j < candidateFiles.length; j++) {
      const otherFile = candidateFiles[j];
      if (otherFile.getId() === primarySs.getId()) continue;
      try {
        const otherSs = SpreadsheetApp.openById(otherFile.getId());
        mergeMissingRowsBetweenSpreadsheets(otherSs, primarySs);
        const otherMaster = readMasterSettingsFromSpreadsheet(otherSs);
        const curMaster = readMasterSettingsFromSpreadsheet(primarySs);
        if ((!curMaster || !curMaster.branches || curMaster.branches.length === 0) && otherMaster && otherMaster.branches && otherMaster.branches.length > 0) {
          writeMasterSettingsToSheet(otherMaster, ensureMasterSheetOnSpreadsheet(primarySs));
        }
        otherFile.setTrashed(true);
      } catch (mergeErr) {
        console.warn('Gagal menggabungkan duplikat:', mergeErr);
      }
    }

    props.setProperty(PROP_KEY_ACTIVE_SHEET_ID, primarySs.getId());
    props.setProperty(PROP_KEY_ACTIVE_YEAR_MONTH, targetPeriod);
    return primarySs;
  }

  return rotateToNewMonthlySpreadsheet(targetPeriod);
}

/**
 * Menggabungkan baris transaksi yang belum ada dari spreadsheet sumber ke tujuan.
 */
function mergeMissingRowsBetweenSpreadsheets(sourceSs, targetSs) {
  try {
    if (!sourceSs || !targetSs || sourceSs.getId() === targetSs.getId()) return;
    const srcSheet = ensureDataSheetOnSpreadsheet(sourceSs);
    const dstSheet = ensureDataSheetOnSpreadsheet(targetSs);
    if (!srcSheet || srcSheet.getLastRow() <= 1) return;

    const existingIds = new Set();
    if (dstSheet.getLastRow() > 1) {
      const dstVals = dstSheet.getDataRange().getValues();
      for (let i = 1; i < dstVals.length; i++) {
        if (dstVals[i] && dstVals[i][0]) existingIds.add(String(dstVals[i][0]).trim());
      }
    }

    const srcVals = srcSheet.getDataRange().getValues();
    for (let i = 1; i < srcVals.length; i++) {
      const row = srcVals[i];
      if (!row || !row[0]) continue;
      const rowId = String(row[0]).trim();
      if (!existingIds.has(rowId)) {
        dstSheet.appendRow(row.slice(0, 16));
        existingIds.add(rowId);
      }
    }
  } catch (err) {
    console.warn('Gagal menggabungkan baris lama:', err);
  }
}

/**
 * Membuat file spreadsheet baru untuk periode bulanan tertentu beserta master data sebelumnya.
 */
function rotateToNewMonthlySpreadsheet(periodStr) {
  const props = PropertiesService.getScriptProperties();
  const targetPeriod = String(periodStr || getCurrentYearMonthWIB()).trim();
  const prevId = props.getProperty(PROP_KEY_ACTIVE_SHEET_ID);

  let sourceMaster = null;
  try {
    let prevSs = null;
    if (prevId) {
      prevSs = SpreadsheetApp.openById(prevId);
    } else {
      prevSs = SpreadsheetApp.getActiveSpreadsheet();
    }
    if (prevSs) {
      sourceMaster = readMasterSettingsFromSpreadsheet(prevSs);
    }
  } catch (err) {
    console.warn('Gagal membaca master dari spreadsheet sebelumnya:', err);
    sourceMaster = null;
  }

  const fileName = 'DB_Numpang_Timbang_' + targetPeriod;
  const newSs = SpreadsheetApp.create(fileName);
  moveFileToArchiveFolder(newSs.getId());

  const sheets = newSs.getSheets();
  const dataSheet = sheets[0] || newSs.insertSheet('DataTimbang');
  dataSheet.setName('DataTimbang');

  initializeSpreadsheetStructure(newSs, sourceMaster);

  props.setProperty(PROP_KEY_ACTIVE_SHEET_ID, newSs.getId());
  props.setProperty(PROP_KEY_ACTIVE_YEAR_MONTH, targetPeriod);

  try {
    logAuditEvent(
      'ROTASI_SPREADSHEET_BULANAN',
      'Spreadsheet aktif periode ' + targetPeriod + ' dibuat: ' + fileName + ' (' + newSs.getId() + ')',
      'Sistem Otomatis'
    );
  } catch (auditErr) {
    console.warn('Gagal mencatat log rotasi:', auditErr);
  }

  return newSs;
}

/**
 * Menginisialisasi seluruh sheet utama pada spreadsheet (DataTimbang, DataTerhapus, SetupMaster, LogAudit).
 */
function initializeSpreadsheetStructure(ss, masterData) {
  if (!ss) throw new Error('Spreadsheet tidak valid');

  const dataSheet = ensureDataSheetOnSpreadsheet(ss);
  const deletedSheet = ensureDeletedSheetOnSpreadsheet(ss);
  const masterSheet = ensureMasterSheetOnSpreadsheet(ss);
  const auditSheet = ensureAuditSheetOnSpreadsheet(ss);

  if (masterData && typeof masterData === 'object') {
    writeMasterSettingsToSheet(masterData, masterSheet);
  }

  ensureSheetProtected(dataSheet, 'Kunci Otomatis DataTimbang');
  ensureSheetProtected(deletedSheet, 'Kunci Otomatis DataTerhapus');
  ensureSheetProtected(masterSheet, 'Kunci Otomatis SetupMaster');
  ensureSheetProtected(auditSheet, 'Kunci Otomatis LogAudit');
}

/**
 * Menjadwalkan trigger rotasi bulanan otomatis setiap tanggal 1 pukul 00:05 WIB.
 */
function setupMonthlyRotationTrigger() {
  const triggers = ScriptApp.getProjectTriggers();
  for (let i = 0; i < triggers.length; i++) {
    if (triggers[i].getHandlerFunction() === 'scheduledMonthlyRotation') {
      ScriptApp.deleteTrigger(triggers[i]);
    }
  }

  ScriptApp.newTrigger('scheduledMonthlyRotation')
    .timeBased()
    .onMonthDay(1)
    .atHour(0)
    .nearMinute(5)
    .create();

  return 'Trigger rotasi bulanan aktif setiap tanggal 1 pukul 00:05 WIB.';
}

/**
 * Handler pemicu terjadwal untuk rotasi bulanan.
 */
function scheduledMonthlyRotation() {
  getTargetSpreadsheet();
}

/**
 * Fungsi uji manual untuk memastikan spreadsheet & folder arsip bulan berjalan siap.
 */
function testMonthlyRotationNow() {
  const ss = getTargetSpreadsheet();
  const archiveFolder = getOrCreateArchiveFolder();
  const res = {
    status: 'ok',
    period: getCurrentYearMonthWIB(),
    spreadsheetId: ss.getId(),
    spreadsheetName: ss.getName(),
    spreadsheetUrl: ss.getUrl(),
    archiveFolderName: archiveFolder.getName(),
    archiveFolderId: archiveFolder.getId(),
    archiveFolderUrl: archiveFolder.getUrl()
  };
  Logger.log(JSON.stringify(res, null, 2));
  return res;
}

/**
 * Mereset properti periode aktif dan mengonsolidasikan ulang file bulan berjalan.
 */
function forceResetAndMigrateToUnderscoreFormat() {
  const props = PropertiesService.getScriptProperties();
  props.deleteProperty(PROP_KEY_ACTIVE_SHEET_ID);
  props.deleteProperty(PROP_KEY_ACTIVE_YEAR_MONTH);
  const ss = consolidateCurrentMonthSpreadsheets(getCurrentYearMonthWIB());
  const archiveFolder = getOrCreateArchiveFolder();
  const res = {
    status: 'ok',
    period: getCurrentYearMonthWIB(),
    spreadsheetId: ss.getId(),
    spreadsheetName: ss.getName(),
    spreadsheetUrl: ss.getUrl(),
    archiveFolderName: archiveFolder.getName(),
    archiveFolderUrl: archiveFolder.getUrl(),
    totalRows: ensureDataSheetOnSpreadsheet(ss).getLastRow() - 1
  };
  Logger.log(JSON.stringify(res, null, 2));
  return res;
}

/**
 * Mengubah baris sheet DataTimbang menjadi array objek transaksi.
 */
function parseRowsFromDataSheet(sheet, periodTag) {
  const rows = [];
  if (!sheet || sheet.getLastRow() <= 1) return rows;
  const values = sheet.getDataRange().getValues();

  for (let i = 1; i < values.length; i++) {
    if (!values[i] || !values[i][0]) continue;
    rows.push({
      id: String(values[i][0]),
      noTransaksi: String(values[i][1] || ''),
      kodeCabang: String(values[i][2] || ''),
      cabang: String(values[i][3] || ''),
      namaPerusahaan: String(values[i][4] || ''),
      tanggal: formatDateCell(values[i][5]),
      waktu: String(values[i][6] || ''),
      noMobil: String(values[i][7] || ''),
      jenisMobil: String(values[i][8] || ''),
      tarifKendaraan: Number(values[i][9]) || 0,
      namaSupir: String(values[i][10] || ''),
      jenisBarang: String(values[i][11] || ''),
      beratTimbang: Number(values[i][12]) || 0,
      namaUser: String(values[i][13] || ''),
      createdBy: String(values[i][14] || ''),
      createdAt: Number(values[i][15]) || Date.now(),
      sheetPeriod: periodTag || getCurrentYearMonthWIB()
    });
  }
  return rows;
}

/**
 * Menghitung string periode bulan sebelumnya (yyyy_MM).
 */
function getPreviousMonthPeriodStr(periodStr) {
  const match = String(periodStr || '').match(/^(\d{4})[_-](\d{2})$/);
  if (!match) return '';
  let year = parseInt(match[1], 10);
  let month = parseInt(match[2], 10) - 1;
  if (month < 1) {
    month = 12;
    year -= 1;
  }
  return year + '_' + String(month).padStart(2, '0');
}

/**
 * Memuat baris transaksi arsip dari bulan sebelumnya jika diminta.
 */
function loadPreviousMonthArchiveRows(currentPeriod) {
  const prevPeriod = getPreviousMonthPeriodStr(currentPeriod);
  if (!prevPeriod) return [];
  try {
    const prevName = 'DB_Numpang_Timbang_' + prevPeriod;
    const files = DriveApp.getFilesByName(prevName);
    while (files.hasNext()) {
      const f = files.next();
      if (!f.isTrashed()) {
        const prevSs = SpreadsheetApp.openById(f.getId());
        const prevSheet = prevSs.getSheetByName('DataTimbang');
        return parseRowsFromDataSheet(prevSheet, prevPeriod);
      }
    }
  } catch (err) {
    console.warn('Gagal membaca arsip bulan sebelumnya:', err);
  }
  return [];
}

/**
 * Endpoint HTTP GET / JSONP untuk membaca data, master, data terhapus, dan memproses aksi ringan.
 */
function doGet(e) {
  try {
    if (e && e.parameter && String(e.parameter.reset) === '1') {
      forceResetAndMigrateToUnderscoreFormat();
    }
    const ss = getTargetSpreadsheet();
    const sheet = ensureDataSheetOnSpreadsheet(ss);
    const deletedSheet = ensureDeletedSheetOnSpreadsheet(ss);
    const currentPeriod = getCurrentYearMonthWIB();

    cleanupEmptyGhostRows(sheet);

    if (e && e.parameter && e.parameter.payload && (String(e.parameter.action) === 'create' || String(e.parameter.action) === 'update')) {
      try {
        const parsedGetPayload = JSON.parse(String(e.parameter.payload));
        if (parsedGetPayload && parsedGetPayload.record) {
          applyRecordMutationOnSheet(ss, sheet, parsedGetPayload.action, parsedGetPayload.record);
        }
      } catch (getPayloadErr) {
        console.warn('Gagal memproses GET payload:', getPayloadErr);
      }
    }

    if (e && e.parameter && String(e.parameter.action) === 'delete' && e.parameter.id) {
      const targetDelId = String(e.parameter.id).trim();
      const delActor = String(e.parameter.deletedBy || 'Super Admin');
      if (targetDelId) {
        purgeDeletedIdsFromActiveSheet(sheet, deletedSheet, [targetDelId], delActor);
      }
    }

    const deletedRecords = readDeletedRecordsFromSheet(ss);
    const deletedIds = readDeletedIdsFromAuditSheet(ss);
    for (let dIdx = 0; dIdx < deletedRecords.length; dIdx++) {
      if (deletedRecords[dIdx] && deletedRecords[dIdx].id && deletedIds.indexOf(String(deletedRecords[dIdx].id)) === -1) {
        deletedIds.push(String(deletedRecords[dIdx].id));
      }
    }
    if (deletedIds.length > 0) {
      purgeDeletedIdsFromActiveSheet(sheet, deletedSheet, deletedIds, 'Sinkronisasi Otomatis');
    }

    const data = parseRowsFromDataSheet(sheet, currentPeriod);

    const includeHistory = Boolean(
      e && e.parameter && (String(e.parameter.includeHistory) === '1' || String(e.parameter.includeHistory).toLowerCase() === 'true')
    );

    if (includeHistory) {
      const seenIds = new Set(data.map(function(item) { return String(item.id); }));
      const prevRows = loadPreviousMonthArchiveRows(currentPeriod);
      for (let i = 0; i < prevRows.length; i++) {
        const pRow = prevRows[i];
        if (pRow && pRow.id && !seenIds.has(String(pRow.id))) {
          seenIds.add(String(pRow.id));
          data.push(pRow);
        }
      }
    }

    const masterSettings = readMasterSettingsFromSpreadsheet(ss);
    const jsonOutput = JSON.stringify({
      status: 'ok',
      activePeriod: currentPeriod,
      spreadsheetName: ss ? ss.getName() : '',
      archiveFolderName: ARCHIVE_FOLDER_NAME,
      data: data,
      deletedRecords: deletedRecords,
      deletedIds: deletedIds,
      masterSettings: masterSettings
    });

    const callback = (e && e.parameter && e.parameter.callback)
      ? String(e.parameter.callback).replace(/[^a-zA-Z0-9_$.]/g, '')
      : '';

    if (callback) {
      return ContentService.createTextOutput(callback + '(' + jsonOutput + ');')
        .setMimeType(ContentService.MimeType.JAVASCRIPT);
    }

    return ContentService.createTextOutput(jsonOutput)
      .setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    console.error('doGet error:', err);
    const errJson = JSON.stringify({
      status: 'error',
      message: err && err.message ? err.message : String(err)
    });

    const callback = (e && e.parameter && e.parameter.callback)
      ? String(e.parameter.callback).replace(/[^a-zA-Z0-9_$.]/g, '')
      : '';

    if (callback) {
      return ContentService.createTextOutput(callback + '(' + errJson + ');')
        .setMimeType(ContentService.MimeType.JAVASCRIPT);
    }

    return ContentService.createTextOutput(errJson)
      .setMimeType(ContentService.MimeType.JSON);
  }
}

/**
 * Handler OPTIONS preflight.
 */
function doOptions(e) {
  return ContentService.createTextOutput('')
    .setMimeType(ContentService.MimeType.TEXT);
}

/**
 * Menerapkan mutasi create atau update transaksi pada sheet DataTimbang dengan deduplikasi ID.
 */
function applyRecordMutationOnSheet(ss, sheet, action, r) {
  const rec = (r && typeof r === 'object') ? r : {};
  const recId = String(rec.id || '').trim();
  const noTrx = String(rec.noTransaksi || '').trim();
  const noMob = String(rec.noMobil || '').trim();

  if (action === 'create') {
    if (!recId || (!noTrx && !noMob)) {
      return { status: 'ignored', message: 'Payload create kosong diabaikan' };
    }
    let alreadyExists = false;
    if (sheet.getLastRow() > 1) {
      const existingIds = sheet.getRange(2, 1, sheet.getLastRow() - 1, 1).getValues();
      for (let i = 0; i < existingIds.length; i++) {
        if (existingIds[i] && String(existingIds[i][0]).trim() === recId) {
          alreadyExists = true;
          break;
        }
      }
    }
    if (!alreadyExists) {
      sheet.appendRow([
        recId,
        rec.noTransaksi || '',
        rec.kodeCabang || '',
        rec.cabang || '',
        rec.namaPerusahaan || '',
        rec.tanggal || '',
        rec.waktu || '',
        rec.noMobil || '',
        rec.jenisMobil || '',
        Number(rec.tarifKendaraan) || 0,
        rec.namaSupir || '',
        rec.jenisBarang || '',
        Number(rec.beratTimbang) || 0,
        rec.namaUser || '',
        rec.createdBy || '',
        rec.createdAt || Date.now()
      ]);
      SpreadsheetApp.flush();
    }
    return { status: 'ok' };
  }

  if (action === 'update') {
    if (!recId) return { status: 'ignored' };
    if (sheet.getLastRow() > 1) {
      const rows = sheet.getDataRange().getValues();
      for (let i = 1; i < rows.length; i++) {
        if (rows[i] && String(rows[i][0]).trim() === recId) {
          sheet.getRange(i + 1, 2, 1, 14).setValues([[
            rec.noTransaksi || '',
            rec.kodeCabang || '',
            rec.cabang || '',
            rec.namaPerusahaan || '',
            rec.tanggal || '',
            rec.waktu || '',
            rec.noMobil || '',
            rec.jenisMobil || '',
            Number(rec.tarifKendaraan) || 0,
            rec.namaSupir || '',
            rec.jenisBarang || '',
            Number(rec.beratTimbang) || 0,
            rec.namaUser || '',
            rec.createdBy || ''
          ]]);
          SpreadsheetApp.flush();
          break;
        }
      }
    }
    return { status: 'ok' };
  }

  return { status: 'ok' };
}

/**
 * Endpoint HTTP POST untuk create, update, delete, restore, purgeDeleted, saveMaster, dan lockSheets.
 */
function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(15000);
  } catch (lockErr) {
    console.warn('Lock timeout, melanjutkan eksekusi:', lockErr);
  }

  try {
    const ss = getTargetSpreadsheet();
    const sheet = ensureDataSheetOnSpreadsheet(ss);
    if (!sheet) throw new Error('Sheet DataTimbang tidak tersedia');

    const raw = (e && e.postData && typeof e.postData.contents === 'string')
      ? e.postData.contents
      : ((e && e.parameter && e.parameter.payload) ? String(e.parameter.payload) : '{}');

    let body = {};
    try {
      body = JSON.parse(raw || '{}');
    } catch (parseErr) {
      body = {};
    }

    if (!body || typeof body !== 'object') {
      body = {};
    }

    const action = body.action || 'create';

    if (action === 'create' || action === 'update') {
      const mutRes = applyRecordMutationOnSheet(ss, sheet, action, body.record);
      if (mutRes && mutRes.status === 'ignored') {
        return ContentService.createTextOutput(JSON.stringify(mutRes))
          .setMimeType(ContentService.MimeType.JSON);
      }
    } else if (action === 'delete') {
      const deletedSheet = ensureDeletedSheetOnSpreadsheet(ss);
      const deletedBy = String(body.deletedBy || 'Super Admin');
      const targetId = String(body.id || (body.record && body.record.id) || '').trim();
      const nowDeletedLabel = Utilities.formatDate(new Date(), getScriptTimeZoneWIB(), 'dd MMM yyyy HH:mm:ss') + ' WIB';
      let deletedRowData = null;

      if (targetId && sheet.getLastRow() > 1) {
        const rows = sheet.getDataRange().getValues();
        for (let i = rows.length - 1; i >= 1; i--) {
          if (rows[i] && String(rows[i][0]).trim() === targetId) {
            if (!deletedRowData) deletedRowData = rows[i].slice(0, 16);
            sheet.deleteRow(i + 1);
          }
        }
      }

      if (!deletedRowData && body.record && typeof body.record === 'object') {
        const r = body.record;
        deletedRowData = [
          targetId,
          r.noTransaksi || '',
          r.kodeCabang || '',
          r.cabang || '',
          r.namaPerusahaan || '',
          r.tanggal || '',
          r.waktu || '',
          r.noMobil || '',
          r.jenisMobil || '',
          Number(r.tarifKendaraan) || 0,
          r.namaSupir || '',
          r.jenisBarang || '',
          Number(r.beratTimbang) || 0,
          r.namaUser || '',
          r.createdBy || '',
          r.createdAt || Date.now()
        ];
      }

      if (deletedRowData && deletedSheet) {
        upsertRowToDeletedSheet(deletedSheet, deletedRowData, nowDeletedLabel, deletedBy);
        const deletedTicket = String(deletedRowData[1] || targetId);
        const deletedPlate = String(deletedRowData[7] || '');
        logAuditEvent('HAPUS_TRANSAKSI', 'ID:' + targetId + ' | Tiket: ' + deletedTicket + ' (' + deletedPlate + ') -> Dipindah ke DataTerhapus', deletedBy);
      }
      SpreadsheetApp.flush();
    } else if (action === 'restore') {
      const deletedSheet = ensureDeletedSheetOnSpreadsheet(ss);
      const restoredBy = String(body.restoredBy || 'Super Admin');
      let restoredRowValues = null;

      if (body.id && deletedSheet && deletedSheet.getLastRow() > 1) {
        const delRows = deletedSheet.getDataRange().getValues();
        for (let i = 1; i < delRows.length; i++) {
          if (delRows[i] && String(delRows[i][0]) === String(body.id)) {
            restoredRowValues = delRows[i].slice(0, 16);
            deletedSheet.deleteRow(i + 1);
            break;
          }
        }
      }

      if (!restoredRowValues && body.record && typeof body.record === 'object') {
        const r = body.record;
        restoredRowValues = [
          r.id || body.id || '',
          r.noTransaksi || '',
          r.kodeCabang || '',
          r.cabang || '',
          r.namaPerusahaan || '',
          r.tanggal || '',
          r.waktu || '',
          r.noMobil || '',
          r.jenisMobil || '',
          Number(r.tarifKendaraan) || 0,
          r.namaSupir || '',
          r.jenisBarang || '',
          Number(r.beratTimbang) || 0,
          r.namaUser || '',
          r.createdBy || '',
          r.createdAt || Date.now()
        ];
      }

      if (restoredRowValues && restoredRowValues[0]) {
        let alreadyExists = false;
        if (sheet.getLastRow() > 1) {
          const activeRows = sheet.getDataRange().getValues();
          for (let j = 1; j < activeRows.length; j++) {
            if (activeRows[j] && String(activeRows[j][0]) === String(restoredRowValues[0])) {
              alreadyExists = true;
              break;
            }
          }
        }
        if (!alreadyExists) {
          sheet.appendRow(restoredRowValues);
        }
        logAuditEvent('PULIHKAN_TRANSAKSI', 'ID:' + String(restoredRowValues[0]) + ' | Tiket: ' + String(restoredRowValues[1] || ''), restoredBy);
      }
      SpreadsheetApp.flush();
    } else if (action === 'purgeDeleted') {
      const deletedSheet = ensureDeletedSheetOnSpreadsheet(ss);
      const purgedBy = String(body.purgedBy || 'Super Admin');
      if (body.id && deletedSheet && deletedSheet.getLastRow() > 1) {
        const delRows = deletedSheet.getDataRange().getValues();
        for (let i = 1; i < delRows.length; i++) {
          if (delRows[i] && String(delRows[i][0]) === String(body.id)) {
            const ticketNo = String(delRows[i][1] || body.id);
            deletedSheet.deleteRow(i + 1);
            logAuditEvent('HAPUS_PERMANEN', 'ID:' + String(body.id) + ' | Tiket: ' + ticketNo, purgedBy);
            break;
          }
        }
      }
      SpreadsheetApp.flush();
    } else if (action === 'saveMaster') {
      writeMasterSettingsToSheet(body.masterSettings || {});
      SpreadsheetApp.flush();
    } else if (action === 'lockSheets') {
      const lockRes = applySheetProtection();
      return ContentService.createTextOutput(JSON.stringify({ status: 'ok', message: lockRes }))
        .setMimeType(ContentService.MimeType.JSON);
    }

    return ContentService.createTextOutput(JSON.stringify({
      status: 'ok',
      spreadsheetName: ss ? ss.getName() : '',
      spreadsheetId: ss ? ss.getId() : ''
    })).setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    console.error('doPost error:', err);
    return ContentService.createTextOutput(JSON.stringify({
      status: 'error',
      message: err && err.message ? err.message : String(err)
    })).setMimeType(ContentService.MimeType.JSON);
  } finally {
    try { lock.releaseLock(); } catch (e) {}
  }
}

/**
 * Mengambil atau membuat sheet DataTimbang pada spreadsheet target.
 */
function getOrCreateSheet() {
  const ss = getTargetSpreadsheet();
  return ensureDataSheetOnSpreadsheet(ss);
}

/**
 * Memastikan struktur header dan proteksi sheet DataTimbang tersedia.
 */
function ensureDataSheetOnSpreadsheet(ss) {
  if (!ss) throw new Error('Spreadsheet tidak ditemukan');
  let sheet = ss.getSheetByName('DataTimbang');
  if (!sheet) {
    const firstSheet = ss.getSheets()[0];
    if (firstSheet && firstSheet.getName() !== 'DataTerhapus' && firstSheet.getName() !== 'SetupMaster' && firstSheet.getName() !== 'LogAudit') {
      firstSheet.setName('DataTimbang');
      sheet = firstSheet;
    }
  }
  const headers = [
    'ID',
    'Nomor Transaksi',
    'Kode Cabang',
    'Cabang',
    'Nama Perusahaan',
    'Tanggal',
    'Waktu',
    'No. Kendaraan',
    'Jenis Kendaraan',
    'Tarif Kendaraan (Rp)',
    'Nama Supir',
    'Jenis Barang',
    'Berat Timbang (Kg)',
    'Nama User Input',
    'Username Input',
    'Timestamp'
  ];

  if (!sheet) {
    sheet = ss.insertSheet('DataTimbang');
    sheet.appendRow(headers);
  } else if (sheet.getLastRow() === 0) {
    sheet.appendRow(headers);
  } else {
    sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
  }

  sheet.getRange(1, 1, 1, headers.length)
    .setFontWeight('bold')
    .setBackground('#1f4e70')
    .setFontColor('#ffffff');
  sheet.setFrozenRows(1);
  ensureSheetProtected(sheet, 'Kunci Otomatis DataTimbang');
  return sheet;
}

/**
 * Memastikan struktur header dan proteksi sheet DataTerhapus tersedia.
 */
function ensureDeletedSheetOnSpreadsheet(ss) {
  if (!ss) throw new Error('Spreadsheet tidak ditemukan');
  let sheet = ss.getSheetByName('DataTerhapus');
  const headers = [
    'ID',
    'Nomor Transaksi',
    'Kode Cabang',
    'Cabang',
    'Nama Perusahaan',
    'Tanggal',
    'Waktu',
    'No. Kendaraan',
    'Jenis Kendaraan',
    'Tarif Kendaraan (Rp)',
    'Nama Supir',
    'Jenis Barang',
    'Berat Timbang (Kg)',
    'Nama User Input',
    'Username Input',
    'Timestamp',
    'Waktu Dihapus',
    'Dihapus Oleh'
  ];

  if (!sheet) {
    sheet = ss.insertSheet('DataTerhapus');
    sheet.appendRow(headers);
  } else if (sheet.getLastRow() === 0) {
    sheet.appendRow(headers);
  } else {
    sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
  }

  sheet.getRange(1, 1, 1, headers.length)
    .setFontWeight('bold')
    .setBackground('#7f1d1d')
    .setFontColor('#ffffff');
  sheet.setFrozenRows(1);
  ensureSheetProtected(sheet, 'Kunci Otomatis DataTerhapus');
  return sheet;
}

/**
 * Menyimpan atau memperbarui baris data terhapus pada sheet DataTerhapus.
 */
function upsertRowToDeletedSheet(deletedSheet, row16, deletedAtLabel, deletedBy) {
  if (!deletedSheet || !row16 || !row16[0]) return;
  const targetId = String(row16[0]).trim();
  const fullRow = row16.slice(0, 16);
  while (fullRow.length < 16) fullRow.push('');
  fullRow.push(deletedAtLabel || '');
  fullRow.push(deletedBy || 'Super Admin');

  if (deletedSheet.getLastRow() > 1) {
    const existing = deletedSheet.getDataRange().getValues();
    for (let i = 1; i < existing.length; i++) {
      if (existing[i] && String(existing[i][0]).trim() === targetId) {
        deletedSheet.getRange(i + 1, 1, 1, fullRow.length).setValues([fullRow]);
        return;
      }
    }
  }
  deletedSheet.appendRow(fullRow);
}

/**
 * Menghapus baris kosong tanpa ID, nomor transaksi, dan nomor kendaraan.
 */
function cleanupEmptyGhostRows(activeSheet) {
  try {
    if (!activeSheet || activeSheet.getLastRow() <= 1) return;
    const rows = activeSheet.getDataRange().getValues();
    let changed = false;
    for (let i = rows.length - 1; i >= 1; i--) {
      const row = rows[i];
      const idVal = row && row[0] ? String(row[0]).trim() : '';
      const trxVal = row && row[1] ? String(row[1]).trim() : '';
      const plateVal = row && row[7] ? String(row[7]).trim() : '';
      if (!idVal && !trxVal && !plateVal) {
        activeSheet.deleteRow(i + 1);
        changed = true;
      }
    }
    if (changed) SpreadsheetApp.flush();
  } catch (err) {
    console.warn('cleanupEmptyGhostRows error:', err);
  }
}

/**
 * Memindahkan dan menghapus ID yang tercatat terhapus dari sheet aktif DataTimbang.
 */
function purgeDeletedIdsFromActiveSheet(activeSheet, deletedSheet, deletedIdsList, actorName) {
  try {
    if (!activeSheet || activeSheet.getLastRow() <= 1 || !Array.isArray(deletedIdsList) || deletedIdsList.length === 0) return;
    const idSet = new Set(deletedIdsList.map(function(x) { return String(x || '').trim(); }).filter(Boolean));
    const rows = activeSheet.getDataRange().getValues();
    const nowLabel = Utilities.formatDate(new Date(), getScriptTimeZoneWIB(), 'dd MMM yyyy HH:mm:ss') + ' WIB';
    const actor = actorName || 'Sinkronisasi Otomatis';
    let changed = false;

    for (let i = rows.length - 1; i >= 1; i--) {
      const rowId = rows[i] && rows[i][0] ? String(rows[i][0]).trim() : '';
      if (rowId && idSet.has(rowId)) {
        if (deletedSheet) {
          upsertRowToDeletedSheet(deletedSheet, rows[i].slice(0, 16), nowLabel, actor);
        }
        activeSheet.deleteRow(i + 1);
        changed = true;
      }
    }
    if (changed) SpreadsheetApp.flush();
  } catch (err) {
    console.warn('purgeDeletedIdsFromActiveSheet error:', err);
  }
}

/**
 * Membaca daftar catatan terhapus dari sheet DataTerhapus.
 */
function readDeletedRecordsFromSheet(ss) {
  const rows = [];
  try {
    if (!ss) return rows;
    const sheet = ss.getSheetByName('DataTerhapus');
    if (!sheet || sheet.getLastRow() <= 1) return rows;
    const values = sheet.getDataRange().getValues();
    for (let i = 1; i < values.length; i++) {
      if (!values[i] || !values[i][0]) continue;
      rows.push({
        id: String(values[i][0]),
        noTransaksi: String(values[i][1] || ''),
        kodeCabang: String(values[i][2] || ''),
        cabang: String(values[i][3] || ''),
        namaPerusahaan: String(values[i][4] || ''),
        tanggal: formatDateCell(values[i][5]),
        waktu: String(values[i][6] || ''),
        noMobil: String(values[i][7] || ''),
        jenisMobil: String(values[i][8] || ''),
        tarifKendaraan: Number(values[i][9]) || 0,
        namaSupir: String(values[i][10] || ''),
        jenisBarang: String(values[i][11] || ''),
        beratTimbang: Number(values[i][12]) || 0,
        namaUser: String(values[i][13] || ''),
        createdBy: String(values[i][14] || ''),
        createdAt: Number(values[i][15]) || Date.now(),
        deletedAtLabel: String(values[i][16] || ''),
        deletedBy: String(values[i][17] || ''),
        deletedAt: Date.now()
      });
    }
  } catch (err) {
    console.warn('readDeletedRecordsFromSheet error:', err);
  }
  return rows;
}

/**
 * Memastikan header dan proteksi sheet SetupMaster tersedia.
 */
function ensureMasterSheetOnSpreadsheet(ss) {
  if (!ss) throw new Error('Spreadsheet tidak ditemukan');
  let sheet = ss.getSheetByName('SetupMaster');
  const headers = [
    'Kategori',
    'Kode / Username',
    'Nama Cabang / Kendaraan / User',
    'Perusahaan / Role',
    'Tarif (Rp) / Password',
    'Cabang Terikat / Keterangan',
    'Diinput / Diubah Oleh'
  ];

  if (!sheet) {
    sheet = ss.insertSheet('SetupMaster');
    sheet.appendRow(headers);
  } else if (sheet.getLastRow() === 0) {
    sheet.appendRow(headers);
  }

  sheet.getRange(1, 1, 1, headers.length)
    .setFontWeight('bold')
    .setBackground('#1f4e70')
    .setFontColor('#ffffff');
  sheet.setFrozenRows(1);
  ensureSheetProtected(sheet, 'Kunci Otomatis SetupMaster');
  return sheet;
}

/**
 * Menerapkan proteksi sheet jika belum ada.
 */
function ensureSheetProtected(sheet, desc) {
  try {
    if (!sheet) return;
    const protections = sheet.getProtections(SpreadsheetApp.ProtectionType.SHEET);
    if (protections && protections.length > 0) return;

    const protection = sheet.protect().setDescription(desc || 'Dikunci oleh Sistem Numpang Timbang');
    const me = Session.getEffectiveUser();
    if (me && me.getEmail()) {
      protection.addEditor(me);
      const editors = protection.getEditors();
      for (let i = 0; i < editors.length; i++) {
        if (editors[i].getEmail() !== me.getEmail()) {
          protection.removeEditor(editors[i]);
        }
      }
    }
    if (protection.canDomainEdit()) {
      protection.setDomainEdit(false);
    }
  } catch (err) {
    console.warn('Gagal menerapkan proteksi awal sheet:', err);
  }
}

/**
 * Menerapkan ulang proteksi penuh pada semua sheet utama.
 */
function applySheetProtection() {
  const ss = getTargetSpreadsheet();
  if (!ss) throw new Error('Spreadsheet tidak ditemukan');
  const s1 = ensureDataSheetOnSpreadsheet(ss);
  const s2 = ensureMasterSheetOnSpreadsheet(ss);
  const s3 = ensureAuditSheetOnSpreadsheet(ss);
  const s4 = ensureDeletedSheetOnSpreadsheet(ss);

  [s1, s2, s3, s4].forEach(function(sh) {
    if (!sh) return;
    const existing = sh.getProtections(SpreadsheetApp.ProtectionType.SHEET);
    for (let i = 0; i < existing.length; i++) {
      existing[i].remove();
    }
    ensureSheetProtected(sh, 'Proteksi Penuh Sistem Timbang - Hanya Pemilik & Aplikasi');
  });

  logAuditEvent('KUNCI_SPREADSHEET', 'Proteksi sheet DataTimbang, DataTerhapus, SetupMaster & LogAudit diaktifkan', 'Owner / Super Admin');
  return 'Sheet DataTimbang, DataTerhapus, SetupMaster, dan LogAudit berhasil dikunci dari edit/hapus manual!';
}

/**
 * Mengambil atau membuat sheet LogAudit.
 */
function getOrCreateAuditSheet() {
  const ss = getTargetSpreadsheet();
  return ensureAuditSheetOnSpreadsheet(ss);
}

/**
 * Memastikan header dan proteksi sheet LogAudit tersedia.
 */
function ensureAuditSheetOnSpreadsheet(ss) {
  if (!ss) return null;
  let sheet = ss.getSheetByName('LogAudit');
  const headers = ['Waktu (WIB)', 'Aktivitas', 'Detail Data', 'Dilakukan Oleh'];
  if (!sheet) {
    sheet = ss.insertSheet('LogAudit');
    sheet.appendRow(headers);
  } else if (sheet.getLastRow() === 0) {
    sheet.appendRow(headers);
  }
  sheet.getRange(1, 1, 1, headers.length)
    .setFontWeight('bold')
    .setBackground('#7f1d1d')
    .setFontColor('#ffffff');
  sheet.setFrozenRows(1);
  ensureSheetProtected(sheet, 'Kunci Otomatis LogAudit');
  return sheet;
}

/**
 * Mencatat aktivitas audit ke sheet LogAudit.
 */
function logAuditEvent(activity, detail, actor) {
  try {
    const auditSheet = getOrCreateAuditSheet();
    if (!auditSheet) return;
    const nowStr = Utilities.formatDate(new Date(), getScriptTimeZoneWIB(), 'yyyy-MM-dd HH:mm:ss');
    auditSheet.appendRow([nowStr, activity || '', detail || '', actor || 'Sistem']);
  } catch (e) {
    console.warn('Gagal menulis log audit:', e);
  }
}

/**
 * Membaca daftar ID transaksi terhapus dari LogAudit yang belum dipulihkan kembali.
 */
function readDeletedIdsFromAuditSheet(ss) {
  const deletedIds = [];
  try {
    if (!ss) return deletedIds;
    const auditSheet = ss.getSheetByName('LogAudit');
    if (!auditSheet || auditSheet.getLastRow() <= 1) return deletedIds;
    const rows = auditSheet.getDataRange().getValues();
    for (let i = 1; i < rows.length; i++) {
      if (!rows[i]) continue;
      const activity = String(rows[i][1] || '').trim().toUpperCase();
      if (activity === 'HAPUS_TRANSAKSI') {
        const detail = String(rows[i][2] || '');
        const idMatch = detail.match(/ID:([^\s|]+)/);
        if (idMatch && idMatch[1]) {
          const candId = idMatch[1].trim();
          let isRestoredLater = false;
          for (let j = i + 1; j < rows.length; j++) {
            const nextAct = String(rows[j][1] || '').trim().toUpperCase();
            const nextDetail = String(rows[j][2] || '');
            if (nextAct === 'PULIHKAN_TRANSAKSI' && nextDetail.indexOf('ID:' + candId) !== -1) {
              isRestoredLater = true;
              break;
            }
          }
          if (!isRestoredLater) {
            deletedIds.push(candId);
          }
        }
      }
    }
  } catch (err) {
    console.warn('readDeletedIdsFromAuditSheet error:', err);
  }
  return deletedIds;
}

/**
 * Mendeteksi karakter rusak/korup pada teks master data.
 */
function isCorruptedMasterText(val) {
  const s = String(val || '');
  if (!s) return false;
  if (/[\uFFFD\u25A1\u25A0\u25CA\x00-\x08\x0B\x0C\x0E-\x1F]/.test(s)) {
    return true;
  }
  const matches = s.match(/[^A-Za-z0-9\s.,\-\/()&:'"@#]/g) || [];
  return matches.length >= 4;
}

/**
 * Menulis pengaturan master data ke sheet SetupMaster.
 */
function writeMasterSettingsToSheet(settingsObj, targetSheet) {
  try {
    const safeObj = (settingsObj && typeof settingsObj === 'object') ? settingsObj : {};
    const sheet = targetSheet || getOrCreateMasterSheet();
    const nowStr = Utilities.formatDate(new Date(), getScriptTimeZoneWIB(), 'yyyy-MM-dd HH:mm:ss');
    const updatedBy = safeObj.updatedBy || 'Super Admin';
    const auditLabel = updatedBy + ' (' + nowStr + ')';

    sheet.clearContents();
    const headers = [
      'Kategori',
      'Kode / Username',
      'Nama Cabang / Kendaraan / User',
      'Perusahaan / Role',
      'Tarif (Rp) / Password',
      'Cabang Terikat / Keterangan',
      'Diinput / Diubah Oleh'
    ];
    sheet.getRange(1, 1, 1, headers.length)
      .setValues([headers])
      .setFontWeight('bold')
      .setBackground('#1f4e70')
      .setFontColor('#ffffff');
    sheet.setFrozenRows(1);

    const rowsToInsert = [];

    const paper = safeObj.paperSize || { widthMm: 139.7, heightMm: 210 };
    rowsToInsert.push([
      'INFO_SISTEM',
      safeObj.numberPrefix || 'NTB',
      safeObj.companyName || 'PT. MAJU BERSAMA LOGISTIK',
      'Kertas: ' + (paper.widthMm || 139.7) + 'x' + (paper.heightMm || 210) + ' mm',
      '',
      'Update: ' + nowStr,
      auditLabel
    ]);

    const branches = Array.isArray(safeObj.branches) ? safeObj.branches : [];
    branches.forEach(function(b) {
      if (!b) return;
      const bCode = String(b.code || '').trim();
      const bName = String(b.name || '').trim();
      const bPt = String(b.companyName || safeObj.companyName || '').trim();
      if (!bName || isCorruptedMasterText(bCode) || isCorruptedMasterText(bName) || isCorruptedMasterText(bPt)) return;
      rowsToInsert.push([
        'CABANG',
        bCode,
        bName,
        bPt,
        '',
        'Aktif',
        b.updatedBy || auditLabel
      ]);
    });

    const tariffsByBranch = (safeObj.tariffsByBranch && typeof safeObj.tariffsByBranch === 'object') ? safeObj.tariffsByBranch : {};
    const tariffMetaByBranch = (safeObj.tariffMetaByBranch && typeof safeObj.tariffMetaByBranch === 'object') ? safeObj.tariffMetaByBranch : {};
    Object.keys(tariffsByBranch).forEach(function(branchName) {
      if (!branchName || isCorruptedMasterText(branchName) || String(branchName).length > 60) return;
      const vehicleMap = tariffsByBranch[branchName] || {};
      Object.keys(vehicleMap).forEach(function(vehicleType) {
        if (!vehicleType || isCorruptedMasterText(vehicleType) || String(vehicleType).length > 60) return;
        const tariffNum = Number(vehicleMap[vehicleType]);
        if (isNaN(tariffNum) || tariffNum < 0) return;
        const itemAudit = (tariffMetaByBranch[branchName] && tariffMetaByBranch[branchName][vehicleType]) || auditLabel;
        rowsToInsert.push([
          'TARIF_KENDARAAN',
          branchName,
          vehicleType,
          'Tarif Timbang',
          tariffNum,
          branchName,
          itemAudit
        ]);
      });
    });

    const users = Array.isArray(safeObj.users) ? safeObj.users : [];
    users.forEach(function(u) {
      if (!u) return;
      const uname = String(u.username || '').trim();
      const fname = String(u.fullName || u.name || uname).trim();
      if (!uname || isCorruptedMasterText(uname) || isCorruptedMasterText(fname)) return;
      rowsToInsert.push([
        'USER',
        uname,
        fname,
        u.role || 'admin',
        String(u.password || '123'),
        u.role === 'superadmin' ? 'Semua Cabang' : (u.branch || ''),
        u.updatedBy || auditLabel
      ]);
    });

    if (rowsToInsert.length > 0) {
      sheet.getRange(2, 1, rowsToInsert.length, 7).setValues(rowsToInsert);
    }
  } catch (err) {
    console.error('writeMasterSettingsToSheet error:', err);
    throw err;
  }
}

/**
 * Membaca pengaturan master data dari spreadsheet aktif.
 */
function readMasterSettingsFromSheet() {
  const ss = getTargetSpreadsheet();
  return readMasterSettingsFromSpreadsheet(ss);
}

/**
 * Mengambil atau membuat sheet SetupMaster.
 */
function getOrCreateMasterSheet() {
  const ss = getTargetSpreadsheet();
  return ensureMasterSheetOnSpreadsheet(ss);
}

/**
 * Membaca dan menyusun objek master data dari sheet SetupMaster pada spreadsheet tertentu.
 */
function readMasterSettingsFromSpreadsheet(ss) {
  try {
    if (!ss) return null;
    const sheet = ensureMasterSheetOnSpreadsheet(ss);
    const rows = sheet.getDataRange().getValues();
    if (!rows || rows.length <= 1) return null;

    if (rows[1] && String(rows[1][0]) === 'APP_MASTER_SETTINGS' && rows[1][1]) {
      try {
        return JSON.parse(String(rows[1][1]));
      } catch (err) {
        return null;
      }
    }

    const result = {
      companyName: 'PT. MAJU BERSAMA LOGISTIK',
      numberPrefix: 'NTB',
      branches: [],
      tariffsByBranch: {},
      tariffMetaByBranch: {},
      users: [],
      paperSize: { widthMm: 139.7, heightMm: 210 }
    };

    for (let i = 1; i < rows.length; i++) {
      if (!rows[i]) continue;
      const kategori = String(rows[i][0] || '').trim().toUpperCase();
      if (!kategori) continue;
      const itemAudit = String(rows[i][6] || '').trim();

      if (kategori === 'INFO_SISTEM') {
        if (rows[i][1]) result.numberPrefix = String(rows[i][1]);
        if (rows[i][2]) result.companyName = String(rows[i][2]);
        if (itemAudit) result.updatedBy = itemAudit;
        const paperMatch = String(rows[i][3] || '').match(/([\d.]+)\s*x\s*([\d.]+)/i);
        if (paperMatch) {
          result.paperSize = {
            widthMm: parseFloat(paperMatch[1]) || 139.7,
            heightMm: parseFloat(paperMatch[2]) || 210
          };
        }
      } else if (kategori === 'CABANG') {
        const code = String(rows[i][1] || '').trim();
        const name = String(rows[i][2] || '').trim();
        const companyName = String(rows[i][3] || result.companyName).trim();
        if (name) {
          result.branches.push({ code: code, name: name, companyName: companyName, updatedBy: itemAudit });
        }
      } else if (kategori === 'TARIF_KENDARAAN') {
        const branchName = String(rows[i][1] || '').trim();
        const vehicleType = String(rows[i][2] || '').trim();
        const tariff = Number(rows[i][4]) || 0;
        if (
          branchName &&
          vehicleType &&
          !isCorruptedMasterText(branchName) &&
          !isCorruptedMasterText(vehicleType) &&
          String(branchName).length <= 60 &&
          String(vehicleType).length <= 60
        ) {
          if (!result.tariffsByBranch[branchName]) {
            result.tariffsByBranch[branchName] = {};
          }
          result.tariffsByBranch[branchName][vehicleType] = tariff;
          if (itemAudit) {
            if (!result.tariffMetaByBranch[branchName]) result.tariffMetaByBranch[branchName] = {};
            result.tariffMetaByBranch[branchName][vehicleType] = itemAudit;
          }
        }
      } else if (kategori === 'USER') {
        const username = String(rows[i][1] || '').trim();
        const fullName = String(rows[i][2] || '').trim();
        const role = String(rows[i][3] || 'admin').trim();
        const password = String(rows[i][4] || '123').trim();
        const branchVal = String(rows[i][5] || '').trim();
        if (username) {
          result.users.push({
            username: username,
            fullName: fullName || username,
            role: role === 'superadmin' ? 'superadmin' : 'admin',
            password: password,
            branch: role === 'superadmin' || branchVal === 'Semua Cabang' ? '' : branchVal,
            updatedBy: itemAudit
          });
        }
      }
    }

    return result;
  } catch (err) {
    console.error('readMasterSettingsFromSpreadsheet error:', err);
    return null;
  }
}

/**
 * Memformat nilai sel tanggal (Date atau string) menjadi yyyy-MM-dd.
 */
function formatDateCell(val) {
  if (val instanceof Date) {
    return Utilities.formatDate(val, getScriptTimeZoneWIB(), 'yyyy-MM-dd');
  }
  return String(val || '');
}