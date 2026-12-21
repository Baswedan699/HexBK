/**
 * ============================================================================
 * SIP-BK (Sistem Informasi Guru Bimbingan Konseling) - Backend API
 * Platform : Google Apps Script + Google Sheets
 * ============================================================================
 */

const SHEET_SCHEMAS = {
  Data_Siswa: [
    'id', 'nisn', 'nama', 'kelas', 'jk', 'no_hp', 'nama_ortu', 'hp_ortu', 'alamat', 'status'
  ],
  Data_Pelanggaran: [
    'id', 'tanggal', 'siswa_id', 'nama_siswa', 'kelas', 'kategori', 'deskripsi', 'poin', 'tindak_lanjut', 'status'
  ],
  Data_Konseling: [
    'id', 'tanggal', 'siswa_id', 'nama_siswa', 'kelas', 'jenis_layanan', 'bidang', 'permasalahan', 'hasil', 'tindak_lanjut'
  ],
  Data_Prestasi: [
    'id', 'tanggal', 'siswa_id', 'nama_siswa', 'kelas', 'nama_prestasi', 'tingkat', 'peringkat', 'poin_positif', 'keterangan'
  ],
  Data_HomeVisit: [
    'id', 'tanggal', 'siswa_id', 'nama_siswa', 'kelas', 'alamat_kunjungan', 'pihak_ditemui', 'temuan', 'rekomendasi', 'petugas'
  ],
  Data_Absensi: [
    'id', 'tanggal', 'siswa_id', 'nama_siswa', 'kelas', 'status', 'keterangan'
  ],
  Data_Panggilan: [
    'id', 'nomor_surat', 'tanggal_surat', 'siswa_id', 'nama_siswa', 'kelas', 'nama_ortu', 'hari_tanggal_hadir', 'waktu_hadir', 'tempat', 'keperluan', 'status'
  ],
  Data_Config: [
    'id', 'key', 'value'
  ]
};

const DEFAULT_CONFIG = [
  { key: 'nama_sekolah', value: 'SMA NEGERI 1 NUSANTARA' },
  { key: 'alamat_sekolah', value: 'Jl. Pendidikan No. 10, Kec. Merdeka, Kota Nusantara' },
  { key: 'kontak_sekolah', value: 'Telp. (0511) 123456 | Email: bk@sman1nusantara.sch.id' },
  { key: 'kota', value: 'Banjarmasin' },
  { key: 'nama_kepsek', value: 'Drs. H. Ahmad Fauzi, M.Pd.' },
  { key: 'nip_kepsek', value: '19700512 199512 1 002' },
  { key: 'nama_guru_bk', value: 'Siti Rahmawati, S.Pd., Kons.' },
  { key: 'nip_guru_bk', value: '19880817 201402 2 004' },
  { key: 'tahun_ajaran', value: '2026/2027' }
];

/**
 * Helper: Buat respons JSON terstandar untuk menghindari error HTML/CORS
 */
function createJsonResponse(payload) {
  return ContentService
    .createTextOutput(JSON.stringify(payload))
    .setMimeType(ContentService.MimeType.JSON);
}

/**
 * Helper: Generate ID unik sesuai spesifikasi
 */
function generateUniqueId(offset) {
  return String(Date.now() + Math.floor(Math.random() * 1000) + (offset || 0));
}

/**
 * Inisialisasi seluruh Sheet & header otomatis jika belum tersedia
 */
function ensureAllSheetsInitialized(ss) {
  const sheetNames = Object.keys(SHEET_SCHEMAS);
  sheetNames.forEach(function(name) {
    ensureSheetExists(ss, name);
  });
}

function ensureSheetExists(ss, sheetName) {
  if (!SHEET_SCHEMAS[sheetName]) {
    throw new Error('Sheet tidak dikenali: ' + sheetName);
  }
  const headers = SHEET_SCHEMAS[sheetName];
  let sheet = ss.getSheetByName(sheetName);

  if (!sheet) {
    sheet = ss.insertSheet(sheetName);
    sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
    sheet.getRange(1, 1, 1, headers.length)
      .setFontWeight('bold')
      .setBackground('#0f172a')
      .setFontColor('#ffffff');
    sheet.setFrozenRows(1);

    // Isi default konfigurasi saat Data_Config pertama kali dibuat
    if (sheetName === 'Data_Config') {
      const configRows = DEFAULT_CONFIG.map(function(item, idx) {
        return [generateUniqueId(idx), item.key, item.value];
      });
      sheet.getRange(2, 1, configRows.length, 3).setValues(configRows);
    }
  } else if (sheet.getLastRow() === 0) {
    sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
    sheet.setFrozenRows(1);
  }

  return sheet;
}

/**
 * Membaca seluruh data dari satu sheet menggunakan getDisplayValues() untuk performa tinggi
 */
function readSheetData(sheet) {
  const lastRow = sheet.getLastRow();
  const lastCol = sheet.getLastColumn();
  if (lastRow <= 1 || lastCol === 0) {
    return [];
  }

  const values = sheet.getRange(1, 1, lastRow, lastCol).getDisplayValues();
  const headers = values[0];
  const result = [];

  for (let i = 1; i < values.length; i++) {
    const row = values[i];
    let isEmpty = true;
    for (let c = 0; c < row.length; c++) {
      if (row[c] !== '') {
        isEmpty = false;
        break;
      }
    }
    if (isEmpty) continue;

    const record = {};
    for (let j = 0; j < headers.length; j++) {
      record[headers[j]] = row[j];
    }
    result.push(record);
  }

  return result;
}

/**
 * Membaca seluruh sheet database sekaligus
 */
function readAllDatabase(ss) {
  ensureAllSheetsInitialized(ss);
  const data = {};
  Object.keys(SHEET_SCHEMAS).forEach(function(sheetName) {
    const sheet = ss.getSheetByName(sheetName);
    data[sheetName] = readSheetData(sheet);
  });
  return data;
}

/**
 * Konversi objek JS menjadi array baris sesuai urutan header sheet
 */
function objectToRow(headers, obj, forcedId) {
  return headers.map(function(header) {
    if (header === 'id') {
      return forcedId || (obj.id ? String(obj.id) : generateUniqueId(0));
    }
    const val = obj[header];
    return val === undefined || val === null ? '' : String(val);
  });
}

/**
 * Handler GET: Mendukung ping koneksi, tarik semua data, atau tarik 1 sheet
 */
function doGet(e) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const params = (e && e.parameter) ? e.parameter : {};
    const action = params.action || 'getAll';

    if (action === 'ping') {
      ensureAllSheetsInitialized(ss);
      return createJsonResponse({
        status: 'success',
        message: 'SIP-BK API aktif dan terhubung ke Google Sheets.',
        spreadsheetName: ss.getName(),
        sheets: Object.keys(SHEET_SCHEMAS),
        timestamp: new Date().toISOString()
      });
    }

    if (action === 'getSheet' && params.sheet) {
      const sheet = ensureSheetExists(ss, params.sheet);
      return createJsonResponse({
        status: 'success',
        sheet: params.sheet,
        data: readSheetData(sheet)
      });
    }

    // Default: getAll
    const allData = readAllDatabase(ss);
    return createJsonResponse({
      status: 'success',
      data: allData,
      timestamp: new Date().toISOString()
    });
  } catch (err) {
    return createJsonResponse({
      status: 'error',
      message: err.message || 'Terjadi kesalahan pada server (doGet).'
    });
  }
}

/**
 * Handler POST: Mendukung getAll, getSheet, create, update, bulkInsert, delete, saveConfig
 */
function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    if (!e || !e.postData || !e.postData.contents) {
      return createJsonResponse({
        status: 'error',
        message: 'Payload request POST kosong.'
      });
    }

    const body = JSON.parse(e.postData.contents);
    const action = body.action;
    const sheetName = body.sheet;
    const ss = SpreadsheetApp.getActiveSpreadsheet();

    // Operasi baca tidak memerlukan LockService
    if (action === 'ping') {
      ensureAllSheetsInitialized(ss);
      return createJsonResponse({
        status: 'success',
        message: 'Koneksi API SIP-BK berhasil.',
        spreadsheetName: ss.getName()
      });
    }

    if (action === 'getAll') {
      return createJsonResponse({
        status: 'success',
        data: readAllDatabase(ss),
        timestamp: new Date().toISOString()
      });
    }

    if (action === 'getSheet') {
      const sheet = ensureSheetExists(ss, sheetName);
      return createJsonResponse({
        status: 'success',
        sheet: sheetName,
        data: readSheetData(sheet)
      });
    }

    // Operasi tulis menggunakan LockService untuk mencegah race condition
    lock.waitLock(25000);

    // 1. SIMPAN DATA TUNGGAL (CREATE)
    if (action === 'create') {
      const sheet = ensureSheetExists(ss, sheetName);
      const headers = SHEET_SCHEMAS[sheetName];
      const payload = body.data || {};
      const newId = generateUniqueId(0);
      const rowValues = objectToRow(headers, payload, newId);

      sheet.appendRow(rowValues);

      const savedRecord = {};
      headers.forEach(function(h, idx) {
        savedRecord[h] = rowValues[idx];
      });

      return createJsonResponse({
        status: 'success',
        message: 'Data berhasil ditambahkan.',
        data: savedRecord
      });
    }

    // 2. BULK IMPORT / SIMPAN MASSAL
    if (action === 'bulkInsert') {
      const sheet = ensureSheetExists(ss, sheetName);
      const headers = SHEET_SCHEMAS[sheetName];
      const items = Array.isArray(body.data) ? body.data : [];

      if (items.length === 0) {
        return createJsonResponse({
          status: 'error',
          message: 'Tidak ada data untuk diimpor.'
        });
      }

      const rowsToInsert = [];
      const savedRecords = [];

      items.forEach(function(item, idx) {
        const newId = generateUniqueId(idx);
        const rowValues = objectToRow(headers, item, newId);
        rowsToInsert.push(rowValues);

        const rec = {};
        headers.forEach(function(h, colIdx) {
          rec[h] = rowValues[colIdx];
        });
        savedRecords.push(rec);
      });

      const startRow = sheet.getLastRow() + 1;
      sheet.getRange(startRow, 1, rowsToInsert.length, headers.length).setValues(rowsToInsert);

      return createJsonResponse({
        status: 'success',
        message: rowsToInsert.length + ' data berhasil disimpan secara massal.',
        count: rowsToInsert.length,
        data: savedRecords
      });
    }

    // 3. UPDATE DATA BERDASARKAN ID
    if (action === 'update') {
      const sheet = ensureSheetExists(ss, sheetName);
      const headers = SHEET_SCHEMAS[sheetName];
      const payload = body.data || {};
      const targetId = String(body.id || payload.id || '');

      if (!targetId) {
        return createJsonResponse({
          status: 'error',
          message: 'ID data wajib disertakan untuk update.'
        });
      }

      const lastRow = sheet.getLastRow();
      if (lastRow <= 1) {
        return createJsonResponse({
          status: 'error',
          message: 'Data tidak ditemukan.'
        });
      }

      const ids = sheet.getRange(2, 1, lastRow - 1, 1).getDisplayValues();
      let foundRowIndex = -1;
      for (let i = 0; i < ids.length; i++) {
        if (String(ids[i][0]) === targetId) {
          foundRowIndex = i + 2;
          break;
        }
      }

      if (foundRowIndex === -1) {
        return createJsonResponse({
          status: 'error',
          message: 'Data dengan ID ' + targetId + ' tidak ditemukan.'
        });
      }

      const updatedRow = objectToRow(headers, payload, targetId);
      sheet.getRange(foundRowIndex, 1, 1, headers.length).setValues([updatedRow]);

      const updatedRecord = {};
      headers.forEach(function(h, idx) {
        updatedRecord[h] = updatedRow[idx];
      });

      return createJsonResponse({
        status: 'success',
        message: 'Data berhasil diperbarui.',
        data: updatedRecord
      });
    }

    // 4. HAPUS DATA BERDASARKAN ID
    if (action === 'delete') {
      const sheet = ensureSheetExists(ss, sheetName);
      const targetId = String(body.id || '');

      if (!targetId) {
        return createJsonResponse({
          status: 'error',
          message: 'ID data wajib disertakan untuk penghapusan.'
        });
      }

      const lastRow = sheet.getLastRow();
      if (lastRow <= 1) {
        return createJsonResponse({
          status: 'error',
          message: 'Data tidak ditemukan.'
        });
      }

      const ids = sheet.getRange(2, 1, lastRow - 1, 1).getDisplayValues();
      let foundRowIndex = -1;
      for (let i = 0; i < ids.length; i++) {
        if (String(ids[i][0]) === targetId) {
          foundRowIndex = i + 2;
          break;
        }
      }

      if (foundRowIndex === -1) {
        return createJsonResponse({
          status: 'error',
          message: 'Data dengan ID ' + targetId + ' tidak ditemukan.'
        });
      }

      sheet.deleteRow(foundRowIndex);

      return createJsonResponse({
        status: 'success',
        message: 'Data berhasil dihapus.',
        deletedId: targetId
      });
    }

    // 5. SIMPAN KONFIGURASI SEKOLAH (UPSERT KEY-VALUE)
    if (action === 'saveConfig') {
      const sheet = ensureSheetExists(ss, 'Data_Config');
      const configObj = body.data || {};
      const keys = Object.keys(configObj);
      const lastRow = sheet.getLastRow();
      const existingData = lastRow > 1 ? sheet.getRange(2, 1, lastRow - 1, 3).getDisplayValues() : [];

      const keyRowMap = {};
      existingData.forEach(function(r, idx) {
        keyRowMap[r[1]] = { rowNumber: idx + 2, id: r[0] };
      });

      const newRows = [];
      keys.forEach(function(k, idx) {
        const val = configObj[k] === undefined || configObj[k] === null ? '' : String(configObj[k]);
        if (keyRowMap[k]) {
          sheet.getRange(keyRowMap[k].rowNumber, 3).setValue(val);
        } else {
          newRows.push([generateUniqueId(idx), k, val]);
        }
      });

      if (newRows.length > 0) {
        sheet.getRange(sheet.getLastRow() + 1, 1, newRows.length, 3).setValues(newRows);
      }

      return createJsonResponse({
        status: 'success',
        message: 'Konfigurasi sekolah berhasil disimpan.',
        data: readSheetData(sheet)
      });
    }

    return createJsonResponse({
      status: 'error',
      message: 'Aksi tidak valid: ' + action
    });

  } catch (err) {
    return createJsonResponse({
      status: 'error',
      message: err.message || 'Terjadi kesalahan internal server (doPost).'
    });
  } finally {
    if (lock.hasLock()) {
      lock.releaseLock();
    }
  }
}