/**
 * MasterData.gs — Manajemen Form Program, Rekening & Wilayah
 */

// ==================== PROGRAM ====================

function createProgram(token, data) {
  const user = auth_(token);
  if (user.role !== 'Admin') throw new Error('Hanya Admin yang dapat membuat program.');
  data = data || {};
  const allowed = ['Pendidikan', 'Kesehatan', 'Dakwah', 'Sosial', 'Kemanusiaan'];
  const program = required_(data.program, 'Program utama');
  const subProgram = required_(data.subProgram, 'Sub program');
  const tagline = safe_(data.tagline);
  if (!allowed.includes(program)) throw new Error('Pilihan program utama tidak valid.');

  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const existing = readObjects_('PROGRAM');
    const duplicate = existing.some(r =>
      String(r['Program']).trim().toLowerCase() === program.toLowerCase() &&
      String(r['Sub Program']).trim().toLowerCase() === subProgram.toLowerCase() &&
      String(r['Tagline'] || '').trim().toLowerCase() === tagline.toLowerCase()
    );
    if (duplicate) throw new Error('Kombinasi program, sub program, dan tagline tersebut sudah terdaftar.');

    const id = nextId_('PRG', 'PROGRAM', 'ID Program');
    const row = {
      'ID Program': id,
      'Program': program,
      'Sub Program': subProgram,
      'Tagline': tagline,
      'Status': 'Aktif'
    };
    appendObject_('PROGRAM', row);
    log_(user.id, 'Tambah', 'PROGRAM', id, 'Menambahkan ' + program + ' - ' + subProgram + ' - ' + tagline);
    return { id: id, program: program, subProgram: subProgram, tagline: tagline, status: 'Aktif' };
  } finally {
    lock.releaseLock();
  }
}

function listPrograms(token) {
  const user = auth_(token);
  if (user.role !== 'Admin') throw new Error('Hanya Admin yang dapat melihat daftar program.');
  return readObjects_('PROGRAM').map(r => ({
    id: String(r['ID Program']),
    program: String(r['Program']),
    subProgram: String(r['Sub Program']),
    tagline: String(r['Tagline'] || ''),
    status: String(r['Status'] || 'Aktif')
  }));
}

function updateProgram(token, programId, data) {
  const user = auth_(token);
  if (user.role !== 'Admin') throw new Error('Hanya Admin yang dapat mengedit program.');
  data = data || {};
  const id = required_(programId, 'ID Program');
  const allowed = ['Pendidikan', 'Kesehatan', 'Dakwah', 'Sosial', 'Kemanusiaan'];
  const program = required_(data.program, 'Program utama');
  const sub = required_(data.subProgram, 'Sub program');
  const tagline = safe_(data.tagline);
  if (!allowed.includes(program)) throw new Error('Pilihan program utama tidak valid.');
  
  const rows = readObjects_('PROGRAM');
  if (!rows.some(r => String(r['ID Program']) === id)) throw new Error('Program tidak ditemukan.');
  if (rows.some(r => String(r['ID Program']) !== id &&
    String(r['Program']).toLowerCase() === program.toLowerCase() &&
    String(r['Sub Program']).toLowerCase() === sub.toLowerCase() &&
    String(r['Tagline'] || '').toLowerCase() === tagline.toLowerCase())) {
    throw new Error('Kombinasi program tersebut sudah terdaftar.');
  }
  
  const sh = sheet_('PROGRAM'), row = findRow_('PROGRAM', 'ID Program', id), map = headerMap_('PROGRAM');
  sh.getRange(row, map['Program']).setValue(program);
  sh.getRange(row, map['Sub Program']).setValue(sub);
  sh.getRange(row, map['Tagline']).setValue(tagline);
  log_(user.id, 'Ubah', 'PROGRAM', id, 'Mengedit program ' + program + ' - ' + sub + ' - ' + tagline);
  return true;
}

function setProgramStatus(token, programId, status) {
  const user = auth_(token);
  if (user.role !== 'Admin') throw new Error('Hanya Admin yang dapat mengubah status program.');
  if (!['Aktif', 'Nonaktif'].includes(String(status))) throw new Error('Status tidak valid.');
  const id = required_(programId, 'ID Program');
  const row = findRow_('PROGRAM', 'ID Program', id);
  sheet_('PROGRAM').getRange(row, headerMap_('PROGRAM')['Status']).setValue(status);
  log_(user.id, 'Ubah', 'PROGRAM', id, 'Status program menjadi ' + status);
  return true;
}

function activePrograms_() {
  return readObjects_('PROGRAM')
    .filter(r => !r['Status'] || String(r['Status']).toLowerCase() === 'aktif')
    .map(r => ({
      id: String(r['ID Program']),
      program: String(r['Program']),
      subProgram: String(r['Sub Program']),
      tagline: String(r['Tagline'] || '')
    }));
}

// ==================== REKENING ====================

function listRekenings(token) {
  const user = auth_(token);
  if (user.role !== 'Admin') throw new Error('Hanya Admin yang dapat mengelola rekening.');
  return readObjects_('REKENING').map(r => ({
    id: String(r['ID Rekening']),
    bank: String(r['Nama Bank']),
    nomor: String(r['Nomor Rekening']),
    atasNama: String(r['Atas Nama']),
    status: String(r['Status'] || 'Aktif')
  }));
}

function listActiveRekenings(token) {
  auth_(token);
  return readObjects_('REKENING')
    .filter(r => !r['Status'] || String(r['Status']).toLowerCase() === 'aktif')
    .map(r => ({ label: [r['Nama Bank'], r['Nomor Rekening'], r['Atas Nama']].join(' - ') }));
}

function saveRekening(token, data) {
  const user = auth_(token);
  if (user.role !== 'Admin') throw new Error('Hanya Admin yang dapat mengelola rekening.');
  data = data || {};
  const bank = required_(data.bank, 'Nama bank');
  const nomor = required_(data.nomor, 'Nomor rekening');
  const atasNama = required_(data.atasNama, 'Atas nama');
  
  const id = nextId_('REK', 'REKENING', 'ID Rekening');
  appendObject_('REKENING', {
    'ID Rekening': id,
    'Nama Bank': bank,
    'Nomor Rekening': nomor,
    'Atas Nama': atasNama,
    'Status': 'Aktif'
  });
  log_(user.id, 'Tambah', 'REKENING', id, 'Menambahkan rekening ' + bank);
  return { id: id };
}

function updateRekening(token, id, data) {
  const user = auth_(token);
  if (user.role !== 'Admin') throw new Error('Hanya Admin yang dapat mengelola rekening.');
  data = data || {};
  const row = findRow_('REKENING', 'ID Rekening', required_(id, 'ID Rekening'));
  const map = headerMap_('REKENING'), sh = sheet_('REKENING');
  sh.getRange(row, map['Nama Bank']).setValue(required_(data.bank, 'Nama bank'));
  sh.getRange(row, map['Nomor Rekening']).setValue(required_(data.nomor, 'Nomor rekening'));
  sh.getRange(row, map['Atas Nama']).setValue(required_(data.atasNama, 'Atas nama'));
  log_(user.id, 'Ubah', 'REKENING', id, 'Mengedit rekening');
  return true;
}

function setRekeningStatus(token, id, status) {
  const user = auth_(token);
  if (user.role !== 'Admin') throw new Error('Hanya Admin yang dapat mengelola rekening.');
  if (!['Aktif', 'Nonaktif'].includes(String(status))) throw new Error('Status tidak valid.');
  const row = findRow_('REKENING', 'ID Rekening', id);
  sheet_('REKENING').getRange(row, headerMap_('REKENING')['Status']).setValue(status);
  log_(user.id, 'Ubah', 'REKENING', id, 'Status rekening menjadi ' + status);
  return true;
}

// ==================== WILAYAH ====================

function activeWilayah_() {
  return readObjects_('WILAYAH')
    .filter(r => !r['Status'] || String(r['Status']).toLowerCase() === 'aktif')
    .map(r => String(r['Nama Wilayah']));
}