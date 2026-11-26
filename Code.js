/**
 * Config.gs — Konfigurasi Global & Utilitas Dasar SIMF 2.1
 */

const SIMF = Object.freeze({
  SPREADSHEET_ID: '1y_zVjdFrUrmK4cFGk9eXrT4trlHX6dT1IIVDtZcTN5U',
  SESSION_TTL_SECONDS: 21600,
  SHEETS: {
    USERS: ['ID Amil','Nama','Alamat','No WA','Wilayah','Username','Password Hash','Role','Status','Tanggal Dibuat'],
    DONATUR: ['ID Donatur','Tanggal Registrasi','ID Amil','Panggilan','Nama Donatur','Jenis Kelamin','Alamat','No WA','Jenis Donatur','Program','Sub Program','Tagline','Keterangan','Status'],
    TRANSAKSI: ['ID Transaksi','Timestamp','Tanggal Donasi','ID Amil','ID Donatur','Donasi Atas Nama','Program','Sub Program','Tagline','Metode Donasi','Pilihan Rekening','Nominal','Terbilang','Bukti Transfer','Status Transaksi'],
    SETORAN: ['ID Setoran','Timestamp','ID Amil','Bulan Setoran','Nominal','Bank Tujuan','Bukti Setoran','Keterangan','Status','Diproses Oleh','Waktu Proses','Alasan Reject'],
    PROGRAM: ['ID Program','Program','Sub Program','Tagline','Status'],
    REKENING: ['ID Rekening','Nama Bank','Nomor Rekening','Atas Nama','Status'],
    WILAYAH: ['ID Wilayah','Nama Wilayah','Status'],
    PENGATURAN: ['ID Pengaturan','Nama Pengaturan','Nilai','Keterangan'],
    LOG_AKTIVITAS: ['ID Log','Timestamp','ID Pengguna','Aktivitas','Tabel','ID Data','Keterangan']
  }
});

function sheet_(name) {
  const ss = SpreadsheetApp.openById(SIMF.SPREADSHEET_ID);
  const sh = ss.getSheetByName(name);
  if (!sh) throw new Error('Sheet ' + name + ' tidak ditemukan. Jalankan setupSimf() dan periksa header.');
  return sh;
}

function readObjects_(name) {
  const sh = sheet_(name), values = sh.getDataRange().getValues();
  if (values.length < 2) return [];
  const headers = values[0].map(h => String(h).trim());
  return values.slice(1).filter(row => row.some(v => v !== '')).map(row => {
    const obj = {};
    headers.forEach((h, i) => obj[h] = row[i]);
    return obj;
  });
}

function appendObject_(name, obj) {
  const sh = sheet_(name), headers = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0].map(h => String(h).trim());
  const missing = Object.keys(obj).filter(k => headers.indexOf(k) < 0);
  if (missing.length) throw new Error('Header sheet ' + name + ' belum sesuai. Kolom tidak ditemukan: ' + missing.join(', '));
  sh.appendRow(headers.map(h => Object.prototype.hasOwnProperty.call(obj, h) ? obj[h] : ''));
}

function headerMap_(name) {
  const headers = sheet_(name).getRange(1, 1, 1, sheet_(name).getLastColumn()).getValues()[0].map(h => String(h).trim());
  const map = {};
  headers.forEach((h, i) => map[h] = i + 1);
  return map;
}

function findRow_(name, header, value) {
  const sh = sheet_(name), map = headerMap_(name), col = map[header];
  const found = sh.getRange(2, col, Math.max(sh.getLastRow() - 1, 1), 1).createTextFinder(String(value)).matchEntireCell(true).findNext();
  if (!found) throw new Error('Data ' + value + ' tidak ditemukan.');
  return found.getRow();
}

function nextId_(prefix, sheetName, idHeader) {
  const year = Utilities.formatDate(new Date(), 'Asia/Jakarta', 'yyyyMMdd');
  const count = readObjects_(sheetName).length + 1;
  return prefix + year + '-' + ('0000' + count).slice(-4);
}

function log_(userId, action, table, dataId, note) {
  const id = nextId_('LOG', 'LOG_AKTIVITAS', 'ID Log');
  appendObject_('LOG_AKTIVITAS', {
    'ID Log': id,
    'Timestamp': new Date(),
    'ID Pengguna': userId,
    'Aktivitas': action,
    'Tabel': table,
    'ID Data': dataId,
    'Keterangan': note
  });
}

function required_(value, label) {
  const s = String(value == null ? '' : value).trim();
  if (!s) throw new Error(label + ' wajib diisi.');
  return s;
}

function safe_(value) {
  return String(value == null ? '' : value).trim().slice(0, 1000);
}

function cleanRecord_(obj) {
  const out = {};
  Object.keys(obj).forEach(k => {
    const v = obj[k];
    out[k] = v instanceof Date ? Utilities.formatDate(v, 'Asia/Jakarta', 'yyyy-MM-dd HH:mm:ss') : v;
  });
  return out;
}

function dateKey_(value) {
  if (value instanceof Date) return Utilities.formatDate(value, 'Asia/Jakarta', 'yyyy-MM-dd');
  if (!value) return '';
  const s = String(value);
  if (/^\d{4}-\d{2}-\d{2}/.test(s)) return s.slice(0, 10);
  const d = new Date(value);
  return isNaN(d.getTime()) ? s : Utilities.formatDate(d, 'Asia/Jakarta', 'yyyy-MM-dd');
}

function parseDate_(value) {
  const p = String(value).split('-');
  if (p.length !== 3) throw new Error('Format tanggal harus YYYY-MM-DD.');
  return new Date(Number(p[0]), Number(p[1]) - 1, Number(p[2]), 12, 0, 0);
}

function terbilang_(n) {
  n = Math.floor(Math.abs(Number(n)));
  const satu = ['','satu','dua','tiga','empat','lima','enam','tujuh','delapan','sembilan','sepuluh','sebelas'];
  if (n < 12) return satu[n];
  if (n < 20) return terbilang_(n - 10) + ' belas';
  if (n < 100) return terbilang_(Math.floor(n / 10)) + ' puluh ' + terbilang_(n % 10);
  if (n < 200) return 'seratus ' + terbilang_(n - 100);
  if (n < 1000) return terbilang_(Math.floor(n / 100)) + ' ratus ' + terbilang_(n % 100);
  if (n < 2000) return 'seribu ' + terbilang_(n - 1000);
  if (n < 1000000) return terbilang_(Math.floor(n / 1000)) + ' ribu ' + terbilang_(n % 1000);
  if (n < 1000000000) return terbilang_(Math.floor(n / 1000000)) + ' juta ' + terbilang_(n % 1000000);
  if (n < 1000000000000) return terbilang_(Math.floor(n / 1000000000)) + ' miliar ' + terbilang_(n % 1000000000);
  return terbilang_(Math.floor(n / 1000000000000)) + ' triliun ' + terbilang_(n % 1000000000000);
}