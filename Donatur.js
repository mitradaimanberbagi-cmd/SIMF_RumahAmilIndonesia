/**
 * Donatur.gs — Manajemen Data & Form Donatur
 */

function listDonors(token, query) {
  const user = auth_(token);
  query = String(query || '').toLowerCase().trim();
  return readObjects_('DONATUR')
    .filter(r => user.role === 'Admin' || String(r['ID Amil']) === user.id)
    .filter(r => !query || [r['Nama Donatur'], r['No WA'], r['ID Donatur'], r['Tagline']].join(' ').toLowerCase().includes(query))
    .slice(-500).reverse().map(r => {
      const clean = cleanRecord_(r);
      if (!clean['Status']) clean['Status'] = 'Aktif';
      return clean;
    });
}

function saveDonor(token, data) {
  const user = auth_(token);
  if (user.role !== 'Amil') throw new Error('Hanya akun Amil yang dapat mendaftarkan donatur.');
  data = data || {};
  const name = required_(data.nama, 'Nama donatur');
  
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const id = nextId_('DNR', 'DONATUR', 'ID Donatur');
    const row = {
      'ID Donatur': id,
      'Tanggal Registrasi': new Date(),
      'ID Amil': user.id,
      'Panggilan': safe_(data.panggilan),
      'Nama Donatur': name,
      'Jenis Kelamin': safe_(data.jenisKelamin),
      'Alamat': safe_(data.alamat),
      'No WA': safe_(data.noWa),
      'Jenis Donatur': safe_(data.jenisDonatur || 'Individu'),
      'Program': safe_(data.program),
      'Sub Program': safe_(data.subProgram),
      'Tagline': safe_(data.tagline),
      'Keterangan': safe_(data.keterangan),
      'Status': 'Aktif'
    };
    appendObject_('DONATUR', row);
    log_(user.id, 'Tambah', 'DONATUR', id, 'Menambahkan donatur ' + name);
    return cleanRecord_(row);
  } finally {
    lock.releaseLock();
  }
}

function setDonorStatus(token, donorId, status) {
  const user = auth_(token);
  if (user.role !== 'Amil') throw new Error('Hanya akun Amil yang dapat mengubah status donatur.');
  if (!['Aktif', 'Nonaktif'].includes(String(status))) throw new Error('Status tidak valid.');
  const id = required_(donorId, 'ID Donatur');

  const donor = readObjects_('DONATUR').find(r =>
    String(r['ID Donatur']) === id &&
    String(r['ID Amil']) === user.id
  );
  if (!donor) throw new Error('Data donatur tidak ditemukan atau bukan milik akun Anda.');

  const rowNum = findRow_('DONATUR', 'ID Donatur', id);
  const col = headerMap_('DONATUR')['Status'];
  if (!col) throw new Error('Kolom Status belum ada pada sheet DONATUR.');

  sheet_('DONATUR').getRange(rowNum, col).setValue(status);
  log_(user.id, 'Ubah', 'DONATUR', id, 'Status donatur ' + donor['Nama Donatur'] + ' menjadi ' + status);
  return true;
}