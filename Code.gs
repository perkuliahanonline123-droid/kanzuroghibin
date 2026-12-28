/**
 * API Backend Website Pesantren Kanzurroghibin
 * Mendukung GET (ambil data JSON) dan POST (simpan formulir PPDB)
 * Otomatis membuat tab/sheet yang belum ada beserta header-nya.
 *
 * Deploy: Deploy > New deployment > Web app
 *   Execute as     : Me
 *   Who has access : Anyone
 * Setiap kali kode diubah, buat versi baru (Manage deployments > Edit > New version)
 */

// Struktur sheet yang dibuat otomatis
const SHEET_SCHEMA = {
  Pengaturan: ['key', 'value'],
  Program: ['jenjang', 'nama_program', 'deskripsi'],
  Berita: ['judul', 'tanggal', 'kategori', 'ringkasan', 'isi', 'gambar_url', 'status'],
  Galeri: ['judul', 'gambar_url'],
  PPDB: [
    'timestamp', 'nama_lengkap', 'nisn', 'jenis_kelamin', 'tempat_tgl_lahir',
    'asal_sekolah', 'jenjang_pilihan', 'nama_wali', 'no_wa_wali', 'alamat'
  ]
};

// Normalisasi nama header/key: trim, lowercase, spasi -> underscore
function normKey(v) {
  return String(v == null ? '' : v).trim().toLowerCase().replace(/\s+/g, '_');
}

// Buat sheet + header otomatis jika belum ada
function ensureSheets() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  Object.keys(SHEET_SCHEMA).forEach(name => {
    const headers = SHEET_SCHEMA[name];
    let sheet = ss.getSheetByName(name);
    if (!sheet) sheet = ss.insertSheet(name);

    // Jika belum ada isi sama sekali, tulis baris header
    if (sheet.getLastRow() === 0) {
      sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
      const head = sheet.getRange(1, 1, 1, headers.length);
      head.setFontWeight('bold');
      head.setBackground('#3F6104');
      head.setFontColor('#ffffff');
      head.setVerticalAlignment('middle');
      sheet.setFrozenRows(1);
      headers.forEach((h, i) => sheet.setColumnWidth(i + 1, Math.max(130, h.length * 13)));
    }
  });

  // Isi nilai default Pengaturan jika masih kosong (baru ada header)
  const pengaturan = ss.getSheetByName('Pengaturan');
  if (pengaturan.getLastRow() <= 1) {
    pengaturan.getRange(2, 1, 3, 2).setValues([
      ['nama_lembaga', 'Kanzurroghibin'],
      ['alamat', ''],
      ['no_wa', '']
    ]);
  }

  return ss;
}

// Fungsi ini bisa dijalankan manual dari editor Apps Script untuk membuat semua sheet
function setupSheets() {
  ensureSheets();
  return 'Sheet siap: ' + Object.keys(SHEET_SCHEMA).join(', ');
}

// Mengubah isi sheet menjadi array of objects
function sheetToJson(sheetName) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(sheetName);
  if (!sheet) return [];

  const values = sheet.getDataRange().getValues();
  if (values.length <= 1) return [];

  const headers = values[0].map(normKey);
  const rows = values.slice(1);

  return rows
    .filter(row => row.some(cell => cell !== '' && cell !== null))
    .map(row => {
      const obj = {};
      headers.forEach((header, index) => {
        if (!header) return;
        let val = row[index];
        if (val instanceof Date) {
          val = Utilities.formatDate(val, Session.getScriptTimeZone(), 'yyyy-MM-dd');
        }
        obj[header] = val;
      });
      return obj;
    });
}

// Mengubah sheet Pengaturan (key-value) menjadi object
function getSettingsObject() {
  const data = sheetToJson('Pengaturan');
  const settings = {};
  data.forEach(item => {
    if (item.key) {
      settings[normKey(item.key)] = item.value;
    }
  });
  return settings;
}

// Endpoint GET
function doGet(e) {
  try {
    ensureSheets();
    const action = (e && e.parameter && e.parameter.action)
      ? String(e.parameter.action).toLowerCase()
      : 'all';
    let responseData = {};

    if (action === 'berita') {
      responseData = sheetToJson('Berita')
        .filter(b => String(b.status || '').trim().toLowerCase().startsWith('publish'))
        .reverse(); // terbaru di atas
    } else if (action === 'program') {
      responseData = sheetToJson('Program');
    } else if (action === 'galeri') {
      responseData = sheetToJson('Galeri').reverse();
    } else if (action === 'pengaturan') {
      responseData = getSettingsObject();
    } else {
      // action === 'all'
      const allBerita = sheetToJson('Berita')
        .filter(b => String(b.status || '').trim().toLowerCase().startsWith('publish'))
        .reverse();

      responseData = {
        pengaturan: getSettingsObject(),
        program: sheetToJson('Program'),
        berita: allBerita,
        galeri: sheetToJson('Galeri').reverse()
      };
    }

    return ContentService
      .createTextOutput(JSON.stringify({ status: 'success', data: responseData }))
      .setMimeType(ContentService.MimeType.JSON);

  } catch (err) {
    console.error(err);
    return ContentService
      .createTextOutput(JSON.stringify({ status: 'error', message: 'Gagal memuat data.' }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}

// Cegah nilai teks dianggap formula oleh Google Sheets (mis. diawali = + - @)
function safeCell(v) {
  const s = String(v == null ? '' : v).trim();
  if (/^[=+\-@]/.test(s)) return "'" + s;
  return s;
}

// Endpoint POST: menerima kiriman formulir PPDB
function doPost(e) {
  try {
    const ss = ensureSheets();
    const sheet = ss.getSheetByName('PPDB');
    if (!sheet) {
      throw new Error('Tab PPDB tidak ditemukan di Google Sheets.');
    }

    // Baca body JSON walau Content-Type text/plain
    let params = {};
    const body = (e && e.postData && e.postData.contents) ? String(e.postData.contents) : '';
    const type = (e && e.postData && e.postData.type) ? String(e.postData.type) : '';

    if (body && (type.includes('json') || type.includes('text/plain') || body.trim().charAt(0) === '{')) {
      try {
        params = JSON.parse(body);
      } catch (_) {
        params = {};
      }
    }
    if (!params || typeof params !== 'object' || Array.isArray(params) || Object.keys(params).length === 0) {
      params = (e && e.parameter) || {};
    }

    // Validasi field wajib
    const required = ['nama_lengkap', 'jenis_kelamin', 'jenjang_pilihan', 'nama_wali', 'no_wa_wali'];
    const missing = required.filter(f => !String(params[f] == null ? '' : params[f]).trim());
    if (missing.length > 0) {
      return ContentService
        .createTextOutput(JSON.stringify({
          status: 'error',
          message: 'Data wajib belum lengkap: ' + missing.join(', ')
        }))
        .setMimeType(ContentService.MimeType.JSON);
    }

    const timestamp = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm:ss');
    const noWa = String(params.no_wa_wali || '').replace(/\D/g, ''); // hanya angka, 0 depan aman

    // Mapping berdasarkan header sheet agar tahan perubahan urutan kolom
    const lastCol = sheet.getLastColumn();
    const headers = sheet.getRange(1, 1, 1, lastCol).getValues()[0].map(normKey);

    const values = headers.map(header => {
      if (header === 'timestamp' || header === 'waktu' || header === 'tanggal_daftar') {
        return timestamp;
      }
      if (header === 'no_wa_wali' || header === 'no_wa' || header === 'whatsapp') {
        return safeCell(noWa);
      }
      const val = params[header];
      if (val === undefined || val === null) return '';
      return safeCell(val);
    });

    // Fallback jika semua header tidak dikenali
    if (!values.some(v => v !== '')) {
      values.splice(0, values.length,
        timestamp, safeCell(params.nama_lengkap), safeCell(params.nisn),
        safeCell(params.jenis_kelamin), safeCell(params.tempat_tgl_lahir),
        safeCell(params.asal_sekolah), safeCell(params.jenjang_pilihan),
        safeCell(params.nama_wali), safeCell(noWa), safeCell(params.alamat)
      );
    }

    sheet.appendRow(values);

    return ContentService
      .createTextOutput(JSON.stringify({
        status: 'success',
        message: 'Pendaftaran berhasil disimpan.'
      }))
      .setMimeType(ContentService.MimeType.JSON);

  } catch (err) {
    console.error(err);
    const msg = err && err.message ? err.message : 'Terjadi kesalahan saat menyimpan data.';
    return ContentService
      .createTextOutput(JSON.stringify({ status: 'error', message: msg }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}
