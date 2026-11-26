/**
 * Setoran.gs — Manajemen Setoran Donasi (Entry Amil, Otomatisasi Transfer & Approval Admin)
 */

const SETORAN_FOLDER_ID = '1JC479iT8FobhZoJxhf-_lUea3vr3groq';

function monthKey_(value) {
  if (value instanceof Date) {
    return Utilities.formatDate(value, 'Asia/Jakarta', 'yyyy-MM');
  }
  const s = String(value || '').trim().replace(/^'/, '');
  if (/^\d{4}-\d{2}/.test(s)) return s.slice(0, 7);
  const d = new Date(s);
  return isNaN(d.getTime()) ? s : Utilities.formatDate(d, 'Asia/Jakarta', 'yyyy-MM');
}

/**
 * Sinkronisasi transaksi transfer yang belum tercatat di sheet SETORAN agar masuk antrean Pending
 */
function syncTransferToSetoran_() {
  const existingSetoran = readObjects_('SETORAN');
  const existingNotes = existingSetoran.map(r => String(r['Keterangan'] || '')).join(' || ');

  const transferTrx = readObjects_('TRANSAKSI').filter(r =>
    String(r['Status Transaksi'] || '').toLowerCase() !== 'dibatalkan' &&
    String(r['Metode Donasi'] || '').toLowerCase().includes('transfer')
  );

  let added = false;
  transferTrx.forEach(r => {
    const trxId = String(r['ID Transaksi'] || '').trim();
    if (!trxId || existingNotes.indexOf('[Transfer ' + trxId + ']') >= 0) return;

    const tgl = dateKey_(r['Tanggal Donasi']);
    const bulan = tgl ? tgl.slice(0, 7) : Utilities.formatDate(new Date(), 'Asia/Jakarta', 'yyyy-MM');
    const setoranId = nextId_('STR', 'SETORAN', 'ID Setoran');
    const bukti = String(r['Bukti Transfer'] || r['bukti transfer'] || '');

    appendObject_('SETORAN', {
      'ID Setoran': setoranId,
      'Timestamp': r['Timestamp'] || new Date(),
      'ID Amil': String(r['ID Amil'] || ''),
      'Bulan Setoran': "'" + bulan,
      'Nominal': Number(r['Nominal'] || 0),
      'Bank Tujuan': String(r['Pilihan Rekening'] || '-'),
      'Bukti Setoran': bukti,
      'Keterangan': '[Transfer ' + trxId + '] Donasi a.n. ' + String(r['Donasi Atas Nama'] || '-') + ' (' + String(r['Program'] || '-') + ')',
      'Status': 'Pending',
      'Diproses Oleh': '',
      'Waktu Proses': '',
      'Alasan Reject': ''
    });
    added = true;
  });

  if (added) SpreadsheetApp.flush();
}

/**
 * Mengambil ringkasan keuangan + daftar setoran (Manual Tunai & Transfer Otomatis) untuk verifikasi Admin
 */
function getSetoranData(token, filters) {
  const user = auth_(token);
  filters = filters || {};

  // Pastikan seluruh transaksi transfer memiliki antrean verifikasi di sheet SETORAN
  syncTransferToSetoran_();

  const tz = 'Asia/Jakarta';
  const now = new Date();
  const defaultMonth = Utilities.formatDate(now, tz, 'yyyy-MM');
  const defaultFrom = defaultMonth + '-01';
  const defaultTo = Utilities.formatDate(now, tz, 'yyyy-MM-dd');

  const from = String(filters.from || defaultFrom);
  const to = String(filters.to || defaultTo);
  if (from && to && from > to) {
    throw new Error('Tanggal awal tidak boleh melewati tanggal akhir.');
  }

  const filterAmilId = (user.role === 'Admin')
    ? String(filters.amilId || '').trim()
    : user.id;
  const filterStatus = String(filters.status || '').trim();

  const amilMap = {};
  readObjects_('USERS').forEach(u => {
    amilMap[String(u['ID Amil']).trim()] = String(u['Nama'] || '-');
  });

  // 1. Hitung total donasi Tunai & Transfer dari TRANSAKSI pada rentang tanggal terpilih
  const allTrx = readObjects_('TRANSAKSI').filter(r => {
    if (String(r['Status Transaksi'] || '').toLowerCase() === 'dibatalkan') return false;
    if (filterAmilId && String(r['ID Amil']).trim() !== filterAmilId) return false;
    const tgl = dateKey_(r['Tanggal Donasi']);
    if (from && tgl < from) return false;
    if (to && tgl > to) return false;
    return true;
  });

  let totalTunai = 0;
  let totalTransfer = 0;
  allTrx.forEach(r => {
    const metode = String(r['Metode Donasi'] || '').trim().toLowerCase();
    const nom = Number(r['Nominal'] || 0);
    if (metode.includes('transfer')) totalTransfer += nom;
    else totalTunai += nom;
  });

  // 2. Ambil seluruh data dari sheet SETORAN (baik Setoran Tunai maupun Transfer Otomatis)
  const fromMonth = from ? from.slice(0, 7) : '';
  const toMonth = to ? to.slice(0, 7) : '';

  const allSetoran = readObjects_('SETORAN').filter(r => {
    if (filterAmilId && String(r['ID Amil']).trim() !== filterAmilId) return false;
    const bln = monthKey_(r['Bulan Setoran']);
    if (fromMonth && bln < fromMonth) return false;
    if (toMonth && bln > toMonth) return false;
    return true;
  });

  let totalApproved = 0;
  let totalPending = 0;

  let items = allSetoran.map(r => {
    const st = String(r['Status'] || 'Pending').trim();
    const nom = Number(r['Nominal'] || 0);
    const amilId = String(r['ID Amil'] || '').trim();
    const bln = monthKey_(r['Bulan Setoran']);
    const ket = String(r['Keterangan'] || '-');
    const isTransferAuto = ket.startsWith('[Transfer ');

    const ts = r['Timestamp'] instanceof Date
      ? Utilities.formatDate(r['Timestamp'], tz, 'yyyy-MM-dd HH:mm')
      : String(r['Timestamp'] || '').slice(0, 16);
    const wp = r['Waktu Proses'] instanceof Date
      ? Utilities.formatDate(r['Waktu Proses'], tz, 'yyyy-MM-dd HH:mm')
      : String(r['Waktu Proses'] || '');

    if (st.toLowerCase() === 'approved') totalApproved += nom;
    if (st.toLowerCase() === 'pending') totalPending += nom;

    return {
      id: String(r['ID Setoran']),
      jenis: isTransferAuto ? 'Transfer Donatur (Otomatis)' : 'Setoran Tunai',
      tanggal: ts ? ts.slice(0, 10) : bln,
      bulan: bln,
      amilId: amilId,
      amilName: amilMap[amilId] || amilId,
      nominal: nom,
      bankTujuan: String(r['Bank Tujuan'] || '-'),
      buktiUrl: String(r['Bukti Setoran'] || ''),
      keterangan: ket,
      status: st,
      diprosesOleh: String(r['Diproses Oleh'] || '-'),
      waktuProses: wp || '-',
      alasanReject: String(r['Alasan Reject'] || '')
    };
  }).sort((a, b) => String(b.tanggal).localeCompare(String(a.tanggal)) || String(b.id).localeCompare(String(a.id)));

  // Total kewajiban setor = Total Donasi (Tunai + Transfer) dikurangi seluruh setoran Approved
  const totalDonasi = totalTunai + totalTransfer;
  const sisaHarusDisetor = Math.max(0, totalDonasi - totalApproved);

  if (filterStatus) {
    items = items.filter(item => item.status.toLowerCase() === filterStatus.toLowerCase());
  }

  return {
    from: from,
    to: to,
    defaultMonth: defaultMonth,
    summary: {
      totalTunai: totalTunai,
      totalTransfer: totalTransfer,
      totalDonasi: totalDonasi,
      totalApproved: totalApproved,
      totalPending: totalPending,
      sisaHarusDisetor: sisaHarusDisetor
    },
    items: items
  };
}

function uploadSetoranProof(token, dataUrl, fileName) {
  const user = auth_(token);
  if (user.role !== 'Amil') throw new Error('Hanya akun Amil yang dapat mengunggah bukti setoran.');

  const match = String(dataUrl || '').match(/^data:(image\/jpe?g);base64,([A-Za-z0-9+/=]+)$/i);
  if (!match) {
    throw new Error('Format file bukti setoran wajib berupa gambar JPEG (.jpg / .jpeg).');
  }

  const bytes = Utilities.base64Decode(match[2]);
  if (bytes.length > 8 * 1024 * 1024) {
    throw new Error('Ukuran file bukti setoran maksimal 8 MB.');
  }

  let folder;
  try {
    folder = DriveApp.getFolderById(SETORAN_FOLDER_ID);
  } catch (e) {
    throw new Error('Folder Drive bukti setoran tidak dapat diakses. Periksa izin akses folder.');
  }

  const ts = Utilities.formatDate(new Date(), 'Asia/Jakarta', 'yyyyMMdd_HHmmss');
  const cleanUser = user.name.replace(/[^a-zA-Z0-9]/g, '_');
  const cleanOrig = safe_(fileName || 'bukti.jpg').replace(/\.[^.]+$/, '').replace(/[^a-zA-Z0-9_-]/g, '_');
  const finalName = 'Setoran_' + ts + '_' + cleanUser + '_' + cleanOrig + '.jpg';

  const blob = Utilities.newBlob(bytes, 'image/jpeg', finalName);
  const file = folder.createFile(blob);
  try {
    file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  } catch (e) {}

  return file.getUrl();
}

function saveSetoran(token, data) {
  const user = auth_(token);
  if (user.role !== 'Amil') throw new Error('Hanya akun Amil yang dapat menginput setoran donasi.');
  data = data || {};

  const bulan = required_(data.bulan, 'Bulan setoran');
  if (!/^\d{4}-\d{2}$/.test(bulan)) {
    throw new Error('Format bulan setoran harus YYYY-MM.');
  }

  const nominal = Number(data.nominal);
  if (!Number.isFinite(nominal) || nominal <= 0) {
    throw new Error('Nominal setoran harus lebih dari Rp 0.');
  }

  const bankTujuan = required_(data.bankTujuan, 'Bank tujuan');
  const buktiUrl = required_(data.buktiUrl, 'Bukti setoran (JPEG)');
  const keterangan = safe_(data.keterangan);

  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const id = nextId_('STR', 'SETORAN', 'ID Setoran');
    const row = {
      'ID Setoran': id,
      'Timestamp': new Date(),
      'ID Amil': user.id,
      'Bulan Setoran': "'" + bulan,
      'Nominal': nominal,
      'Bank Tujuan': bankTujuan,
      'Bukti Setoran': buktiUrl,
      'Keterangan': keterangan,
      'Status': 'Pending',
      'Diproses Oleh': '',
      'Waktu Proses': '',
      'Alasan Reject': ''
    };
    appendObject_('SETORAN', row);
    log_(user.id, 'Tambah', 'SETORAN', id, 'Input setoran bulan ' + bulan + ' sebesar Rp ' + nominal.toLocaleString('id-ID'));
    return cleanRecord_(row);
  } finally {
    lock.releaseLock();
  }
}

function processSetoran(token, setoranId, decision, reason) {
  const user = auth_(token);
  if (user.role !== 'Admin') throw new Error('Hanya Admin yang dapat melakukan verifikasi setoran.');

  const id = required_(setoranId, 'ID Setoran');
  const action = required_(decision, 'Keputusan verifikasi');
  if (!['Approved', 'Rejected'].includes(action)) {
    throw new Error('Keputusan harus Approved atau Rejected.');
  }

  const rejectReason = safe_(reason);
  if (action === 'Rejected' && !rejectReason) {
    throw new Error('Alasan penolakan (reject) wajib diisi.');
  }

  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const existing = readObjects_('SETORAN').find(r => String(r['ID Setoran']) === id);
    if (!existing) throw new Error('Data setoran tidak ditemukan.');
    if (String(existing['Status']).toLowerCase() !== 'pending') {
      throw new Error('Setoran ini sudah diproses sebelumnya (' + existing['Status'] + ').');
    }

    const rowNum = findRow_('SETORAN', 'ID Setoran', id);
    const map = headerMap_('SETORAN');
    const sh = sheet_('SETORAN');

    sh.getRange(rowNum, map['Status']).setValue(action);
    sh.getRange(rowNum, map['Diproses Oleh']).setValue(user.name + ' (' + user.id + ')');
    sh.getRange(rowNum, map['Waktu Proses']).setValue(new Date());
    sh.getRange(rowNum, map['Alasan Reject']).setValue(action === 'Rejected' ? rejectReason : '');

    log_(user.id, action, 'SETORAN', id, action === 'Rejected' ? ('Ditolak: ' + rejectReason) : 'Setoran disetujui');
    return true;
  } finally {
    lock.releaseLock();
  }
}