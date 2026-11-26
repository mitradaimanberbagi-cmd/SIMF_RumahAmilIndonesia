/**
 * Setup.gs — Inisialisasi Database & Admin Pertama
 */

function setupSimf() {
  const ss = SpreadsheetApp.openById(SIMF.SPREADSHEET_ID);
  const report = [];
  Object.keys(SIMF.SHEETS).forEach(name => {
    let sh = ss.getSheetByName(name);
    if (!sh) {
      sh = ss.insertSheet(name);
      sh.getRange(1, 1, 1, SIMF.SHEETS[name].length).setValues([SIMF.SHEETS[name]]);
      report.push(name + ': dibuat beserta header');
      return;
    }
    const lastCol = Math.max(sh.getLastColumn(), SIMF.SHEETS[name].length);
    const current = sh.getLastRow() ? sh.getRange(1, 1, 1, lastCol).getValues()[0].filter(v => v !== '') : [];
    if (current.length === 0) {
      sh.getRange(1, 1, 1, SIMF.SHEETS[name].length).setValues([SIMF.SHEETS[name]]);
      report.push(name + ': header ditambahkan');
    } else if (JSON.stringify(current) === JSON.stringify(SIMF.SHEETS[name])) {
      report.push(name + ': OK');
    } else {
      report.push(name + ': HEADER TIDAK COCOK — aktual [' + current.join(' | ') + ']');
    }
  });
  PropertiesService.getScriptProperties().setProperty('SIMF_SPREADSHEET_ID', SIMF.SPREADSHEET_ID);
  return report.join('\n');
}

function buatAdminPertama() {
  const props = PropertiesService.getScriptProperties();
  const username = props.getProperty('INIT_ADMIN_USERNAME');
  const password = props.getProperty('INIT_ADMIN_PASSWORD');
  const nama = props.getProperty('INIT_ADMIN_NAMA') || 'Administrator';
  if (!username || !password) throw new Error('Isi INIT_ADMIN_USERNAME dan INIT_ADMIN_PASSWORD pada Script Properties terlebih dahulu.');
  
  const rows = readObjects_('USERS');
  if (rows.some(r => String(r['Role']).toLowerCase() === 'admin')) {
    throw new Error('Akun Admin sudah tersedia. Fungsi pembuatan admin pertama dihentikan.');
  }
  const salt = Utilities.getUuid().replace(/-/g, '');
  const hash = hashPassword_(password, salt);
  const id = nextId_('AMI', 'USERS', 'ID Amil');
  appendObject_('USERS', {
    'ID Amil': id,
    'Nama': nama,
    'Alamat': '',
    'No WA': '',
    'Wilayah': '',
    'Username': username,
    'Password Hash': salt + ':' + hash,
    'Role': 'Admin',
    'Status': 'Aktif',
    'Tanggal Dibuat': new Date()
  });
  props.deleteProperty('INIT_ADMIN_USERNAME');
  props.deleteProperty('INIT_ADMIN_PASSWORD');
  props.deleteProperty('INIT_ADMIN_NAMA');
  return 'Admin pertama berhasil dibuat dengan ID ' + id + '. Properti kredensial awal sudah dihapus.';
}

function testKoneksi() {
  const ss = SpreadsheetApp.openById(SIMF.SPREADSHEET_ID);
  return { name: ss.getName(), sheets: ss.getSheets().map(s => s.getName()) };
}
