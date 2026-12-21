/** Sipaling BK - REST-like API di atas Google Sheets */
const SCHEMA = {
  Data_Siswa: ['id','nis','nama','kelas','jk','wali','telepon','hp_ortu','alamat','status'],
  Data_Pelanggaran: ['id','tanggal','nis','nama','kelas','jenis','poin','tindakan'],
  Data_Konseling: ['id','tanggal','nis','nama','kelas','layanan','masalah','solusi','tindak_lanjut'],
  Data_Prestasi: ['id','tanggal','nis','nama','kelas','prestasi','tingkat'],
  Data_HomeVisit: ['id','tanggal','nis','nama','kelas','tujuan','hasil'],
  Data_Absensi: ['id','tanggal','nis','nama','kelas','status'],
  Data_Panggilan: ['id','tanggal','nis','nama','kelas','nomor','jadwal','jam','keperluan'],
  Data_Config: ['id','nama_sekolah','alamat','guru_bk','nip_bk','kepala','nip_kepala']
};

/** Jalankan sekali dari editor untuk membuat semua sheet */
function setup() { Object.keys(SCHEMA).forEach(getSheet_); }

function getSheet_(name) {
  if (!SCHEMA[name]) throw new Error('Sheet tidak dikenal');
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    sh.getRange(1, 1, 1, SCHEMA[name].length).setValues([SCHEMA[name]]).setFontWeight('bold');
    sh.setFrozenRows(1);
  }
  // lengkapi judul kolom bila ada kolom baru
  if (sh.getLastColumn() < SCHEMA[name].length) sh.getRange(1, 1, 1, SCHEMA[name].length).setValues([SCHEMA[name]]).setFontWeight('bold');
  return sh;
}

function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

/** Kunci akses disimpan di Script Properties, bukan di GitHub */
function auth_(key) {
  const real = PropertiesService.getScriptProperties().getProperty('API_KEY');
  if (!real) throw new Error('API_KEY belum diatur di Script Properties');
  if (key !== real) throw new Error('Kunci akses salah');
}

function readAll_() {
  const out = {};
  Object.keys(SCHEMA).forEach(function (name) {
    const v = getSheet_(name).getDataRange().getDisplayValues();
    const head = v.shift();
    out[name] = v.filter(r => r[0]).map(r => Object.fromEntries(head.map((h, i) => [h, r[i]])));
  });
  return out;
}

function doGet(e) {
  try {
    auth_(e.parameter.key);
    return json_({ ok: true, data: readAll_() });
  } catch (err) { return json_({ ok: false, error: err.message }); }
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    const b = JSON.parse(e.postData.contents);
    auth_(b.key);
    if (b.action === 'list') return json_({ ok: true, data: readAll_() });
    lock.waitLock(20000);
    const sh = getSheet_(b.sheet), head = SCHEMA[b.sheet];
    const rows = sh.getDataRange().getDisplayValues().slice(1);
    const ids = new Set(rows.map(r => r[0]));
    const newId = () => {
      let id;
      do { id = String(Date.now() + Math.floor(Math.random() * 1000)); } while (ids.has(id));
      ids.add(id);
      return id;
    };
    // cegah teks dibaca sebagai rumus
    const safe = v => { const s = String(v == null ? '' : v); return /^[=+]/.test(s) ? "'" + s : s; };
    const toRow = (o, id) => head.map(h => h === 'id' ? id : safe(o[h]));
    const write = (start, data) => sh.getRange(start, 1, data.length, head.length).setNumberFormat('@').setValues(data);
    const find = () => {
      const i = rows.findIndex(r => r[0] === String(b.data.id));
      if (i < 0) throw new Error('Data tidak ditemukan');
      return i + 2;
    };

    if (b.action === 'create') write(sh.getLastRow() + 1, [toRow(b.data, newId())]);
    else if (b.action === 'update') write(find(), [toRow(b.data, String(b.data.id))]);
    else if (b.action === 'delete') sh.deleteRow(find());
    else if (b.action === 'bulk') {
      // b.keys: kolom penentu duplikat, data yang sama akan diperbarui
      const keyOf = r => (b.keys || ['id']).map(k => r[head.indexOf(k)]).join('|');
      const index = new Map(rows.map((r, i) => [keyOf(r), i]));
      b.data.forEach(function (o) {
        const row = toRow(o, '');
        const k = keyOf(row);
        if (index.has(k)) { const i = index.get(k); row[0] = rows[i][0]; rows[i] = row; }
        else { row[0] = newId(); index.set(k, rows.length); rows.push(row); }
      });
      if (rows.length) write(2, rows);
    } else throw new Error('Aksi tidak dikenal');

    return json_({ ok: true, data: readAll_() });
  } catch (err) {
    return json_({ ok: false, error: err.message });
  } finally { lock.releaseLock(); }
}
