/**
 * Transaksi.gs — Manajemen Form Transaksi Donasi, Bukti Transfer & Kuitansi A5 Lanskap
 */

// Folder Google Drive tujuan penyimpanan
const RECEIPT_FOLDER_ID = '1FKetixFc51a0z1iIXRZLlBm9gbydQqND'; // PDF kuitansi
const PROOF_FOLDER_ID   = '1Rui7KScMyp51IX_xN88LQNDbG5i3barZ'; // Foto bukti transfer
const LOGO_FILE_ID      = '1m0PxittrWyAIVEPjG2vvoJS4Yg3FxQHO'; // Logo lembaga

// Warna kuitansi
const RC_NAVY = '#031F66';
const RC_GREY = '#4B5563';
const RC_INK  = '#111827';

function listTransactions(token, filters) {
  const user = auth_(token);
  filters = filters || {};
  const from = String(filters.from || '');
  const to = String(filters.to || '');
  if (from && to && from > to) throw new Error('Tanggal awal tidak boleh melewati tanggal akhir.');

  const q = String(filters.query || '').toLowerCase().trim();
  return readObjects_('TRANSAKSI')
    .filter(r => user.role === 'Admin' || String(r['ID Amil']) === user.id)
    .filter(r => String(r['Status Transaksi'] || '').toLowerCase() !== 'dibatalkan')
    .filter(r => !from || dateKey_(r['Tanggal Donasi']) >= from)
    .filter(r => !to || dateKey_(r['Tanggal Donasi']) <= to)
    .filter(r => !q || [r['ID Transaksi'], r['Donasi Atas Nama'], r['Program'], r['Sub Program'], r['Tagline']].join(' ').toLowerCase().includes(q))
    .slice(-1000).reverse().map(cleanRecord_);
}

function saveTransaction(token, data) {
  const user = auth_(token);
  if (user.role !== 'Amil') throw new Error('Hanya akun Amil yang dapat menginput transaksi donasi.');
  data = data || {};

  const donorId = required_(data.donorId, 'Donatur');
  const donor = readObjects_('DONATUR').find(r =>
    String(r['ID Donatur']) === donorId &&
    String(r['ID Amil']) === user.id
  );
  if (!donor) throw new Error('Donatur tidak ditemukan atau bukan milik akun Anda.');
  if (String(donor['Status'] || 'Aktif').trim().toLowerCase() !== 'aktif') {
    throw new Error('Donatur ini berstatus Nonaktif. Aktifkan terlebih dahulu di menu Donatur.');
  }

  const program = required_(data.program, 'Program');
  const sub = required_(data.subProgram, 'Sub Program');
  const amount = Number(data.nominal);
  if (!Number.isFinite(amount) || amount <= 0) throw new Error('Nominal donasi harus berupa angka lebih dari nol.');

  const metode = safe_(data.metode || 'Tunai');
  const rekening = safe_(data.rekening);
  const bukti = safe_(data.bukti);
  const atasNama = safe_(data.atasNama || donor['Nama Donatur']);

  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const id = nextId_('TRX', 'TRANSAKSI', 'ID Transaksi');
    const today = String(data.tanggal || Utilities.formatDate(new Date(), 'Asia/Jakarta', 'yyyy-MM-dd'));
    const row = {
      'ID Transaksi': id,
      'Timestamp': new Date(),
      'Tanggal Donasi': parseDate_(today),
      'ID Amil': user.id,
      'ID Donatur': donorId,
      'Donasi Atas Nama': atasNama,
      'Program': program,
      'Sub Program': sub,
      'Tagline': safe_(data.tagline),
      'Metode Donasi': metode,
      'Pilihan Rekening': rekening,
      'Nominal': amount,
      'Terbilang': terbilang_(amount) + ' rupiah',
      'Bukti Transfer': bukti,
      'Status Transaksi': 'Berhasil'
    };
    appendObject_('TRANSAKSI', row);
    log_(user.id, 'Tambah', 'TRANSAKSI', id, 'Transaksi berhasil disimpan otomatis');

    // Otomatis buat antrean verifikasi di sheet SETORAN jika metode Transfer
    if (metode.toLowerCase().includes('transfer')) {
      const setoranId = nextId_('STR', 'SETORAN', 'ID Setoran');
      const bulanSetoran = today.slice(0, 7);
      appendObject_('SETORAN', {
        'ID Setoran': setoranId,
        'Timestamp': new Date(),
        'ID Amil': user.id,
        'Bulan Setoran': "'" + bulanSetoran,
        'Nominal': amount,
        'Bank Tujuan': rekening || '-',
        'Bukti Setoran': bukti,
        'Keterangan': '[Transfer ' + id + '] Donasi a.n. ' + atasNama + ' (' + program + ')',
        'Status': 'Pending',
        'Diproses Oleh': '',
        'Waktu Proses': '',
        'Alasan Reject': ''
      });
      log_(user.id, 'Tambah', 'SETORAN', setoranId, 'Otomatis dari transaksi transfer ' + id);
    }

    return cleanRecord_(row);
  } finally {
    lock.releaseLock();
  }
}

function cancelTransaction(token, transactionId, reason) {
  const user = auth_(token);
  if (user.role !== 'Admin') throw new Error('Hanya Admin yang dapat membatalkan transaksi.');
  const id = required_(transactionId, 'ID transaksi');
  const row = readObjects_('TRANSAKSI').find(r => String(r['ID Transaksi']) === id);
  if (!row) throw new Error('Transaksi tidak ditemukan.');

  const rowNum = findRow_('TRANSAKSI', 'ID Transaksi', id);
  const col = headerMap_('TRANSAKSI')['Status Transaksi'];
  sheet_('TRANSAKSI').getRange(rowNum, col).setValue('Dibatalkan');
  log_(user.id, 'Batalkan', 'TRANSAKSI', id, safe_(reason || 'Tidak ada keterangan'));
  return true;
}

/**
 * Mengunggah foto bukti transfer ke folder Drive khusus bukti
 */
function uploadDonationProof(token, dataUrl, fileName) {
  const user = auth_(token);
  if (user.role !== 'Amil') throw new Error('Hanya Amil yang dapat mengunggah bukti transfer.');
  const match = String(dataUrl || '').match(/^data:(image\/(?:jpeg|png|webp|heic));base64,([A-Za-z0-9+/=]+)$/);
  if (!match) throw new Error('Format bukti harus berupa foto JPG, PNG, WEBP, atau HEIC.');

  const bytes = Utilities.base64Decode(match[2]);
  if (bytes.length > 8 * 1024 * 1024) throw new Error('Ukuran foto maksimal 8 MB.');

  let folder;
  try {
    folder = DriveApp.getFolderById(PROOF_FOLDER_ID);
  } catch (e) {
    throw new Error('Folder penyimpanan bukti tidak dapat diakses. Pastikan akun pemilik script punya akses Editor ke folder tersebut.');
  }

  const finalName = 'SIMF_Bukti_' + Utilities.formatDate(new Date(), 'Asia/Jakarta', 'yyyyMMdd_HHmmss') + '_' + safe_(fileName || 'foto');
  const blob = Utilities.newBlob(bytes, match[1], finalName);
  const file = folder.createFile(blob);
  try {
    file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  } catch (e) {}
  return file.getUrl();
}

/* =====================================================================
 * KUITANSI A5 LANSKAP (210 x 148 mm)
 * Dibuat lewat Google Doc sementara -> diekspor ke PDF -> Doc dibuang.
 * ===================================================================== */

/** Mengambil logo dari Google Drive sebagai blob */
function getLogoBlob_() {
  try {
    return DriveApp.getFileById(LOGO_FILE_ID).getBlob();
  } catch (e) {
    Logger.log('Gagal memuat logo kuitansi: ' + e.message);
    return null;
  }
}

/** yyyy-MM-dd -> "26 November 2026" */
function tanggalIndo_(key) {
  const m = String(key || '').match(/^(\d{4})-(\d{2})-(\d{2})/);
  if (!m) return String(key || '-');
  const bln = ['Januari', 'Februari', 'Maret', 'April', 'Mei', 'Juni', 'Juli', 'Agustus', 'September', 'Oktober', 'November', 'Desember'];
  return parseInt(m[3], 10) + ' ' + bln[parseInt(m[2], 10) - 1] + ' ' + m[1];
}

function padCell_(cell, top, bottom, left, right) {
  cell.setPaddingTop(top).setPaddingBottom(bottom).setPaddingLeft(left).setPaddingRight(right);
}

/** Isi sel dengan beberapa baris teks berformat. lines = [{t, size, bold, italic, color, align, after}] */
function fillCell_(cell, lines, defaultAlign) {
  lines.forEach(function (ln, i) {
    const p = i === 0 ? cell.getChild(0).asParagraph() : cell.appendParagraph('');
    p.setText(ln.t || ' ');
    p.setAlignment(ln.align || defaultAlign || DocumentApp.HorizontalAlignment.LEFT);
    p.setSpacingBefore(0);
    p.setSpacingAfter(ln.after || 0);
    p.setLineSpacing(1.1);
    const tx = p.editAsText();
    tx.setFontFamily('Arial');
    tx.setFontSize(ln.size || 10);
    tx.setBold(!!ln.bold);
    tx.setItalic(!!ln.italic);
    tx.setForegroundColor(ln.color || RC_INK);
  });
}

/** Membangun PDF kuitansi A5 lanskap dan mengembalikannya sebagai blob */
function buildReceiptPdf_(t, fileName) {
  const doc = DocumentApp.create('TMP_' + fileName);
  const docId = doc.getId();
  try {
    const body = doc.getBody();
    body.clear();

    // A5 lanskap: 210 x 148 mm = 595.28 x 419.53 pt
    body.setPageWidth(595.28);
    body.setPageHeight(419.53);
    body.setMarginTop(24).setMarginBottom(24).setMarginLeft(28).setMarginRight(28);
    // lebar konten = 595.28 - 56 = ±539 pt

    const L = DocumentApp.HorizontalAlignment.LEFT;
    const C = DocumentApp.HorizontalAlignment.CENTER;

    // ===== HEADER: logo + identitas lembaga =====
    const head = body.appendTable([['', '']]);
    head.setBorderWidth(0);
    head.setColumnWidth(0, 76);
    head.setColumnWidth(1, 463);
    const hLogo = head.getCell(0, 0), hInfo = head.getCell(0, 1);
    padCell_(hLogo, 0, 0, 0, 0);
    padCell_(hInfo, 0, 0, 6, 0);
    hInfo.setVerticalAlignment(DocumentApp.VerticalAlignment.CENTER);
    hLogo.setVerticalAlignment(DocumentApp.VerticalAlignment.CENTER);

    const logo = getLogoBlob_();
    if (logo) {
      const img = hLogo.getChild(0).asParagraph().appendInlineImage(logo);
      img.setWidth(62).setHeight(62);
    }
    fillCell_(hInfo, [
      { t: "Rumah Amil Indonesia", size: 17, bold: true, color: RC_NAVY, after: 2 },
      { t: "Lembaga Pengelola Donasi & Dakwah Al-Qur'an", size: 9, italic: true, color: RC_GREY },
      { t: 'Jl. Elang No.17, Sembung, Ngasem, Colomadu, Karanganyar, Jawa Tengah', size: 9, color: RC_GREY },
      { t: 'Telp/WA: 0813-9173-8180', size: 9, color: RC_GREY }
    ], L);

    body.appendHorizontalRule();

    // ===== JUDUL =====
    const title = body.appendParagraph('KUITANSI DONASI');
    title.setAlignment(C).setSpacingBefore(2).setSpacingAfter(0);
    title.editAsText().setFontFamily('Arial').setFontSize(15).setBold(true).setForegroundColor(RC_NAVY);
    const noTrx = body.appendParagraph('No. ' + t.id);
    noTrx.setAlignment(C).setSpacingBefore(0).setSpacingAfter(8);
    noTrx.editAsText().setFontFamily('Arial').setFontSize(9).setBold(false).setForegroundColor(RC_GREY);

    // ===== RINCIAN =====
    const rows = [
      ['Telah terima dari', ':', t.panggilan + t.atasNama],
      ['Uang sejumlah',     ':', t.terbilang],
      ['Untuk donasi',      ':', t.programLengkap],
      ['Metode pembayaran', ':', t.metode],
      ['Tanggal donasi',    ':', t.tanggalIndo]
    ];
    const info = body.appendTable(rows);
    info.setBorderWidth(0);
    info.setColumnWidth(0, 120);
    info.setColumnWidth(1, 12);
    info.setColumnWidth(2, 407);
    for (let r = 0; r < rows.length; r++) {
      const isWords = (r === 1);
      for (let c = 0; c < 3; c++) {
        const cell = info.getCell(r, c);
        padCell_(cell, 3, 3, c === 0 ? 0 : 2, 0);
        fillCell_(cell, [{
          t: rows[r][c],
          size: 10.5,
          bold: c === 2,
          italic: isWords && c === 2,
          color: c === 2 ? RC_INK : RC_GREY
        }], L);
      }
    }

    // spasi kecil
    const gap = body.appendParagraph(' ');
    gap.setSpacingBefore(0).setSpacingAfter(0);
    gap.editAsText().setFontSize(6);

    // ===== NOMINAL + TANDA TANGAN =====
    const bottom = body.appendTable([['', '', '']]);
    bottom.setBorderWidth(0);
    bottom.setColumnWidth(0, 200);
    bottom.setColumnWidth(1, 60);
    bottom.setColumnWidth(2, 279);
    const bNom = bottom.getCell(0, 0), bSp = bottom.getCell(0, 1), bSig = bottom.getCell(0, 2);
    bNom.setVerticalAlignment(DocumentApp.VerticalAlignment.CENTER);
    bNom.setBackgroundColor(RC_NAVY);
    padCell_(bNom, 10, 10, 8, 8);
    padCell_(bSp, 0, 0, 0, 0);
    padCell_(bSig, 0, 0, 0, 0);

    fillCell_(bNom, [
      { t: 'NOMINAL DONASI', size: 8.5, color: '#C7D5F2', after: 2 },
      { t: 'Rp ' + t.nominal, size: 19, bold: true, color: '#FFFFFF' }
    ], C);

    fillCell_(bSig, [
      { t: 'Klaten, ' + t.tanggalIndo, size: 9.5, color: RC_INK },
      { t: 'Amil / Penerima,', size: 9.5, color: RC_GREY, after: 26 },
      { t: t.namaAmil, size: 10.5, bold: true, color: RC_INK }
    ], C);

    // ===== FOOTER (paragraf terakhir, mencegah halaman kedua) =====
    const foot = body.appendParagraph('Jazakumullahu khairan katsiran. Semoga Allah membalas dengan kebaikan yang berlipat ganda.');
    foot.setAlignment(C).setSpacingBefore(8).setSpacingAfter(0);
    foot.editAsText().setFontFamily('Arial').setFontSize(8.5).setItalic(true).setBold(false).setForegroundColor(RC_GREY);

    // hapus paragraf kosong bawaan di paling atas
    const first = body.getChild(0);
    if (first.getType() === DocumentApp.ElementType.PARAGRAPH &&
        first.asParagraph().getText() === '' && body.getNumChildren() > 1) {
      first.removeFromParent();
    }

    doc.saveAndClose();
    return DriveApp.getFileById(docId).getAs('application/pdf').setName(fileName);
  } finally {
    try { DriveApp.getFileById(docId).setTrashed(true); } catch (e) {}
  }
}

/**
 * Membuat Kuitansi Donasi PDF (A5 lanskap) di Google Drive & menyiapkan data kirim WhatsApp
 */
function generateDonationReceipt(token, transactionId) {
  const user = auth_(token);
  const id = required_(transactionId, 'ID Transaksi');

  // Cari data transaksi
  const trx = readObjects_('TRANSAKSI').find(r =>
    String(r['ID Transaksi']) === id &&
    (user.role === 'Admin' || String(r['ID Amil']) === user.id)
  );
  if (!trx) throw new Error('Data transaksi tidak ditemukan atau akses ditolak.');
  if (String(trx['Status Transaksi']).toLowerCase() === 'dibatalkan') {
    throw new Error('Transaksi yang dibatalkan tidak dapat dicetak kuitansinya.');
  }

  // Ambil data donatur (No WA & Alamat) & nama amil
  const donor = readObjects_('DONATUR').find(r => String(r['ID Donatur']) === String(trx['ID Donatur'])) || {};
  const amil = readObjects_('USERS').find(r => String(r['ID Amil']) === String(trx['ID Amil'])) || {};

  const tglDonasi = dateKey_(trx['Tanggal Donasi']);
  const nominalFormatted = Number(trx['Nominal'] || 0).toLocaleString('id-ID');
  const atasNama = String(trx['Donasi Atas Nama'] || donor['Nama Donatur'] || '-');
  const panggilan = donor['Panggilan'] ? String(donor['Panggilan']) + ' ' : '';
  const programLengkap = [trx['Program'], trx['Sub Program'], trx['Tagline']].filter(Boolean).join(' — ');
  const metode = String(trx['Metode Donasi'] || 'Tunai') + (trx['Pilihan Rekening'] ? ' (' + trx['Pilihan Rekening'] + ')' : '');

  const fileName = 'Kuitansi_' + id + '_' + atasNama.replace(/[^a-zA-Z0-9]/g, '_') + '.pdf';

  // Bangun PDF kuitansi A5 lanskap
  const blob = buildReceiptPdf_({
    id: id,
    tanggalIndo: tanggalIndo_(tglDonasi),
    panggilan: panggilan,
    atasNama: atasNama,
    programLengkap: programLengkap || '-',
    metode: metode,
    namaAmil: amil['Nama'] || user.name,
    nominal: nominalFormatted,
    terbilang: (function (s) { s = String(s || '-'); return s.charAt(0).toUpperCase() + s.slice(1); })(trx['Terbilang'])
  }, fileName);

  // Simpan ke folder Drive khusus kuitansi
  let folder;
  try {
    folder = DriveApp.getFolderById(RECEIPT_FOLDER_ID);
  } catch (e) {
    throw new Error('Folder penyimpanan kuitansi tidak dapat diakses. Pastikan akun pemilik script punya akses Editor ke folder tersebut.');
  }

  // Pindahkan kuitansi lama dengan nama sama ke tong sampah agar tidak menumpuk
  const existing = folder.getFilesByName(fileName);
  while (existing.hasNext()) existing.next().setTrashed(true);

  const file = folder.createFile(blob);
  try {
    file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  } catch (e) {
    Logger.log('Gagal mengatur berbagi file kuitansi: ' + e.message);
  }

  const fileId = file.getId();
  const pdfUrl = 'https://drive.google.com/file/d/' + fileId + '/view?usp=sharing';
  const downloadUrl = 'https://drive.google.com/uc?export=download&id=' + fileId;

  // Siapkan nomor WA (format 628xxx) dan teks pesan WhatsApp
  const waPhone = formatWaPhone_(donor['No WA']);
  const waMessage =
    `Assalamu'alaikum Warahmatullahi Wabarakatuh ${panggilan}${atasNama},\n\n` +
    `Jazakumullahu Khairan Katsiran atas donasi yang telah ditunaikan melalui *Rumah Amil Indonesia*:\n\n` +
    `• *No. Transaksi:* ${id}\n` +
    `• *Tanggal:* ${tglDonasi}\n` +
    `• *Program:* ${programLengkap}\n` +
    `• *Nominal:* Rp ${nominalFormatted}\n\n` +
    `Berikut tautan Kuitansi Donasi (PDF) resmi Anda:\n${pdfUrl}\n\n` +
    `Semoga menjadi amal jariyah dan keberkahan bagi keluarga. Aamiin.`;

  const waUrl = waPhone
    ? `https://wa.me/${waPhone}?text=${encodeURIComponent(waMessage)}`
    : `https://wa.me/?text=${encodeURIComponent(waMessage)}`;

  log_(user.id, 'Cetak Kuitansi', 'TRANSAKSI', id, 'Generate PDF kuitansi untuk ' + atasNama);

  return {
    transactionId: id,
    donorName: atasNama,
    waPhone: waPhone,
    pdfUrl: pdfUrl,
    downloadUrl: downloadUrl,
    waUrl: waUrl
  };
}

function formatWaPhone_(raw) {
  let digits = String(raw || '').replace(/\D/g, '');
  if (!digits) return '';
  if (digits.startsWith('0')) digits = '62' + digits.slice(1);
  else if (digits.startsWith('8')) digits = '62' + digits;
  return digits;
}