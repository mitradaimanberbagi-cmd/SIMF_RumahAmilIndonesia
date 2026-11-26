/**
 * Amil.gs — Manajemen Form & Akun Amil (Users)
 */

function listAmils(token) {
  const user = auth_(token);
  if (user.role !== 'Admin') throw new Error('Hanya Admin yang dapat melihat daftar amil.');
  return readObjects_('USERS')
    .filter(r => String(r['Role']).toLowerCase() === 'amil')
    .map(r => ({
      id: String(r['ID Amil']),
      name: String(r['Nama']),
      username: String(r['Username']),
      alamat: String(r['Alamat'] || ''),
      noWa: String(r['No WA'] || ''),
      wilayah: String(r['Wilayah'] || ''),
      status: String(r['Status'] || '')
    }));
}

function createAmil(token, data) {
  const user = auth_(token);
  if (user.role !== 'Admin') throw new Error('Hanya Admin yang dapat membuat akun amil.');
  data = data || {};
  const username = required_(data.username, 'Username');
  const password = required_(data.password, 'Password');
  const name = required_(data.nama, 'Nama amil');
  if (password.length < 4) throw new Error('Password minimal 4 karakter.');
  if (readObjects_('USERS').some(r => String(r['Username']).toLowerCase() === username.toLowerCase())) {
    throw new Error('Username sudah digunakan.');
  }
  
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const salt = Utilities.getUuid().replace(/-/g, '');
    const id = nextId_('AMI', 'USERS', 'ID Amil');
    appendObject_('USERS', {
      'ID Amil': id,
      'Nama': name,
      'Alamat': safe_(data.alamat),
      'No WA': safe_(data.noWa),
      'Wilayah': safe_(data.wilayah),
      'Username': username,
      'Password Hash': salt + ':' + hashPassword_(password, salt),
      'Role': 'Amil',
      'Status': 'Aktif',
      'Tanggal Dibuat': new Date()
    });
    log_(user.id, 'Tambah', 'USERS', id, 'Membuat akun amil ' + name);
    return { id: id, name: name, username: username };
  } finally {
    lock.releaseLock();
  }
}

function updateAmil(token, amilId, data) {
  const user = auth_(token);
  if (user.role !== 'Admin') throw new Error('Hanya Admin yang dapat mengedit akun amil.');
  data = data || {};
  const id = required_(amilId, 'ID Amil');
  const name = required_(data.nama, 'Nama amil');
  const username = required_(data.username, 'Username');
  const password = String(data.password || '');
  if (password && password.length < 4) throw new Error('Password baru minimal 4 karakter.');

  const users = readObjects_('USERS');
  const target = users.find(r =>
    String(r['ID Amil']) === id &&
    String(r['Role']).toLowerCase() === 'amil'
  );
  if (!target) throw new Error('Akun amil tidak ditemukan.');

  if (users.some(r =>
    String(r['ID Amil']) !== id &&
    String(r['Username']).toLowerCase() === username.toLowerCase()
  )) throw new Error('Username sudah digunakan akun lain.');

  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const sh = sheet_('USERS');
    const rowNum = findRow_('USERS', 'ID Amil', id);
    const map = headerMap_('USERS');
    sh.getRange(rowNum, map['Nama']).setValue(name);
    sh.getRange(rowNum, map['Username']).setValue(username);
    sh.getRange(rowNum, map['Alamat']).setValue(safe_(data.alamat));
    sh.getRange(rowNum, map['No WA']).setValue(safe_(data.noWa));
    sh.getRange(rowNum, map['Wilayah']).setValue(safe_(data.wilayah));

    if (password) {
      const salt = Utilities.getUuid().replace(/-/g, '');
      sh.getRange(rowNum, map['Password Hash']).setValue(salt + ':' + hashPassword_(password, salt));
    }
    log_(user.id, 'Ubah', 'USERS', id, 'Memperbarui data akun amil ' + name);
    return { id: id, name: name, username: username };
  } finally {
    lock.releaseLock();
  }
}

function setUserStatus(token, amilId, status) {
  const user = auth_(token);
  if (user.role !== 'Admin') throw new Error('Hanya Admin yang dapat mengubah status akun.');
  if (!['Aktif', 'Nonaktif'].includes(String(status))) throw new Error('Status tidak valid.');
  const row = readObjects_('USERS').find(r => String(r['ID Amil']) === String(amilId) && String(r['Role']).toLowerCase() === 'amil');
  if (!row) throw new Error('Akun amil tidak ditemukan.');
  
  const rowNum = findRow_('USERS', 'ID Amil', amilId);
  sheet_('USERS').getRange(rowNum, headerMap_('USERS')['Status']).setValue(status);
  log_(user.id, 'Ubah', 'USERS', amilId, 'Status akun menjadi ' + status);
  return true;
}