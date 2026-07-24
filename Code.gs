/**
 * =====================================================================
 * APLIKASI ABSEN SHALAT DZUHUR - BARCODE SCANNER
 * Backend (Code.gs) - Deploy sebagai Web App terpisah dari HTML
 * =====================================================================
 *
 * KENAPA HTML DIPISAH DARI Code.gs?
 * Kalau HTML dijalankan lewat HtmlService (dibuka langsung dari Apps Script),
 * halaman akan dibuka di dalam <iframe> sandbox milik Google. iframe ini
 * sering MEMBLOKIR izin kamera di banyak browser/HP. Solusinya:
 *   1. Code.gs di-deploy sebagai Web App -> menghasilkan URL API (JSON).
 *   2. File HTML (absen-dzuhur.html & generate-barcode.html) dibuka
 *      LANGSUNG sebagai file HTML biasa (double click, atau upload ke
 *      Google Sites/Netlify/GitHub Pages/hosting apapun) supaya kamera
 *      dapat izin penuh dari browser, lalu HTML tsb memanggil URL Web App
 *      di atas via fetch() untuk ambil/simpan data ke Spreadsheet.
 *
 * CARA DEPLOY:
 * 1. Buat Google Spreadsheet baru khusus untuk database ini.
 * 2. Buka Extensions > Apps Script, hapus isi default, paste seluruh
 *    kode ini.
 * 3. Ganti SPREADSHEET_ID di bawah dengan ID spreadsheet Anda (ambil dari
 *    URL spreadsheet: docs.google.com/spreadsheets/d/ID_NYA_DI_SINI/edit).
 * 4. Di dropdown fungsi (atas), pilih "setupSheet", klik Run sekali saja
 *    (untuk membuat sheet Siswa & AbsenDzuhur otomatis).
 * 5. Isi sheet "Siswa" dengan data siswa (NISN, Nama, Kelas, JenisKelamin).
 *    Barcode OTOMATIS dibuat dari NISN, tidak perlu isi kolom barcode manual.
 * 6. Klik Deploy > New deployment > pilih tipe "Web app".
 *      - Execute as: Me
 *      - Who has access: Anyone
 * 7. Copy URL yang muncul (formatnya: https://script.google.com/macros/s/XXXX/exec)
 * 8. Buka file absen-dzuhur.html dan generate-barcode.html di browser,
 *    paste URL tersebut ke kolom "URL Web App", klik Simpan.
 * =====================================================================
 */

const SPREADSHEET_ID = 'GANTI_DENGAN_ID_SPREADSHEET_ANDA';
const SHEET_SISWA = 'Siswa';
const SHEET_ABSEN = 'AbsenDzuhur';

// Jam batas absen (format 24 jam, zona waktu WIB)
const JAM_MULAI   = '11:30'; // absen mulai dibuka
const JAM_TELAT   = '12:15'; // lewat jam ini dicatat "Terlambat"
const JAM_SELESAI = '13:30'; // absen ditutup

// ================== ROUTER ==================

function doGet(e) {
  return route(e);
}

function doPost(e) {
  return route(e);
}

function route(e) {
  try {
    const p = e.parameter || {};
    const action = p.action;
    switch (action) {
      case 'siswa':
        return jsonOutput(getSiswaList());
      case 'absen':
        return jsonOutput(catatAbsen(p.kode));
      case 'rekap':
        return jsonOutput(getRekap(p.tanggal));
      case 'rekapRange':
        return jsonOutput(getRekapRange(p.dari, p.sampai));
      case 'cekStatus':
        return jsonOutput(cekStatusServer());
      default:
        return jsonOutput({ status: 'error', pesan: 'Action tidak dikenal' });
    }
  } catch (err) {
    return jsonOutput({ status: 'error', pesan: 'Error server: ' + err.message });
  }
}

function jsonOutput(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function getSS() {
  return SpreadsheetApp.openById(SPREADSHEET_ID);
}

// ================== SETUP ==================

/** Jalankan SEKALI dari editor Apps Script untuk membuat struktur sheet */
function setupSheet() {
  const ss = getSS();

  let shSiswa = ss.getSheetByName(SHEET_SISWA);
  if (!shSiswa) {
    shSiswa = ss.insertSheet(SHEET_SISWA);
    shSiswa.appendRow(['NISN', 'Nama', 'Kelas', 'JenisKelamin']);
    shSiswa.getRange(1, 1, 1, 4).setFontWeight('bold').setBackground('#0f766e').setFontColor('#ffffff');
    shSiswa.setFrozenRows(1);
  }

  let shAbsen = ss.getSheetByName(SHEET_ABSEN);
  if (!shAbsen) {
    shAbsen = ss.insertSheet(SHEET_ABSEN);
    shAbsen.appendRow(['Timestamp', 'Tanggal', 'Jam', 'NISN', 'Nama', 'Kelas', 'Status']);
    shAbsen.getRange(1, 1, 1, 7).setFontWeight('bold').setBackground('#0f766e').setFontColor('#ffffff');
    shAbsen.setFrozenRows(1);
  }

  SpreadsheetApp.flush();
  Logger.log('Setup selesai. Silakan isi data siswa di sheet "Siswa".');
}

function cekStatusServer() {
  return {
    status: 'ok',
    pesan: 'Server aktif',
    waktu: Utilities.formatDate(new Date(), 'GMT+7', 'yyyy-MM-dd HH:mm:ss')
  };
}

// ================== DATA SISWA & BARCODE ==================

/** Ambil daftar siswa. Barcode = NISN (otomatis, tidak perlu input manual) */
function getSiswaList() {
  const sh = getSS().getSheetByName(SHEET_SISWA);
  const data = sh.getDataRange().getValues();
  const list = [];
  for (let i = 1; i < data.length; i++) {
    if (!data[i][0]) continue;
    const nisn = String(data[i][0]).trim();
    list.push({
      nisn: nisn,
      nama: data[i][1],
      kelas: data[i][2],
      jk: data[i][3],
      kodeBarcode: nisn // barcode otomatis = NISN
    });
  }
  return { status: 'ok', data: list };
}

// ================== ABSEN ==================

/** Catat absen berdasarkan kode barcode (NISN) hasil scan kamera */
function catatAbsen(kode) {
  if (!kode) return { status: 'error', pesan: 'Kode barcode kosong' };
  kode = String(kode).trim();

  const lock = LockService.getScriptLock();
  lock.waitLock(10000);

  try {
    const ss = getSS();
    const shSiswa = ss.getSheetByName(SHEET_SISWA);
    const shAbsen = ss.getSheetByName(SHEET_ABSEN);

    // Cari data siswa berdasarkan NISN
    const dataSiswa = shSiswa.getDataRange().getValues();
    let siswa = null;
    for (let i = 1; i < dataSiswa.length; i++) {
      if (String(dataSiswa[i][0]).trim() === kode) {
        siswa = { nisn: kode, nama: dataSiswa[i][1], kelas: dataSiswa[i][2] };
        break;
      }
    }
    if (!siswa) {
      return { status: 'error', pesan: 'Barcode tidak terdaftar di data siswa' };
    }

    const now = new Date();
    const tanggal = Utilities.formatDate(now, 'GMT+7', 'yyyy-MM-dd');
    const jamSekarang = Utilities.formatDate(now, 'GMT+7', 'HH:mm');
    const jamLengkap = Utilities.formatDate(now, 'GMT+7', 'HH:mm:ss');

    if (jamSekarang < JAM_MULAI) {
      return { status: 'gagal', pesan: 'Absen belum dibuka. Mulai jam ' + JAM_MULAI, nama: siswa.nama, kelas: siswa.kelas };
    }
    if (jamSekarang > JAM_SELESAI) {
      return { status: 'gagal', pesan: 'Absen sudah ditutup (jam ' + JAM_SELESAI + ')', nama: siswa.nama, kelas: siswa.kelas };
    }

    // Cek duplikat absen hari ini
    const dataAbsen = shAbsen.getDataRange().getValues();
    for (let i = 1; i < dataAbsen.length; i++) {
      const tglBaris = normTgl(dataAbsen[i][1]);
      if (tglBaris === tanggal && String(dataAbsen[i][3]).trim() === kode) {
        return {
          status: 'duplikat',
          pesan: siswa.nama + ' sudah absen hari ini jam ' + normJam(dataAbsen[i][2]),
          nama: siswa.nama,
          kelas: siswa.kelas
        };
      }
    }

    const statusAbsen = jamSekarang > JAM_TELAT ? 'Terlambat' : 'Hadir';
    shAbsen.appendRow([now, tanggal, jamLengkap, siswa.nisn, siswa.nama, siswa.kelas, statusAbsen]);

    return {
      status: 'ok',
      pesan: 'Absen berhasil dicatat',
      nama: siswa.nama,
      kelas: siswa.kelas,
      jam: jamLengkap,
      statusAbsen: statusAbsen
    };

  } finally {
    lock.releaseLock();
  }
}

// ================== NORMALISASI TANGGAL/JAM ==================
// Google Sheets otomatis mengubah string tanggal/jam menjadi objek Date.
// Fungsi ini menyamakan formatnya kembali supaya perbandingan string aman.

function normTgl(val) {
  if (val instanceof Date) {
    return Utilities.formatDate(val, 'GMT+7', 'yyyy-MM-dd');
  }
  return String(val).trim();
}

function normJam(val) {
  if (val instanceof Date) {
    return Utilities.formatDate(val, 'GMT+7', 'HH:mm:ss');
  }
  return String(val).trim();
}

// ================== REKAP ==================

/** Rekap absen pada tanggal tertentu (default: hari ini) */
function getRekap(tanggal) {
  if (!tanggal) {
    tanggal = Utilities.formatDate(new Date(), 'GMT+7', 'yyyy-MM-dd');
  }
  const sh = getSS().getSheetByName(SHEET_ABSEN);
  const data = sh.getDataRange().getValues();
  const hasil = [];
  for (let i = 1; i < data.length; i++) {
    if (normTgl(data[i][1]) === tanggal) {
      hasil.push({
        jam: normJam(data[i][2]),
        nisn: data[i][3],
        nama: data[i][4],
        kelas: data[i][5],
        status: data[i][6]
      });
    }
  }
  // urutkan berdasarkan jam terbaru dulu
  hasil.sort((a, b) => (a.jam < b.jam ? 1 : -1));
  return { status: 'ok', tanggal: tanggal, total: hasil.length, data: hasil };
}

/** Rekap absen antara dua tanggal (dari - sampai), dipakai untuk fitur download admin */
function getRekapRange(dari, sampai) {
  const hariIni = Utilities.formatDate(new Date(), 'GMT+7', 'yyyy-MM-dd');
  if (!dari) dari = hariIni;
  if (!sampai) sampai = dari;

  const sh = getSS().getSheetByName(SHEET_ABSEN);
  const data = sh.getDataRange().getValues();
  const hasil = [];
  for (let i = 1; i < data.length; i++) {
    const tgl = normTgl(data[i][1]);
    if (tgl >= dari && tgl <= sampai) {
      hasil.push({
        tanggal: tgl,
        jam: normJam(data[i][2]),
        nisn: data[i][3],
        nama: data[i][4],
        kelas: data[i][5],
        status: data[i][6]
      });
    }
  }
  // urutkan tanggal terlama -> terbaru, lalu jam
  hasil.sort((a, b) => {
    if (a.tanggal !== b.tanggal) return a.tanggal < b.tanggal ? -1 : 1;
    return a.jam < b.jam ? -1 : 1;
  });

  return { status: 'ok', dari: dari, sampai: sampai, total: hasil.length, data: hasil };
}
