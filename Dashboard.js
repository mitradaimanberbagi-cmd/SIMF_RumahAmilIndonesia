/**
 * Dashboard.gs — Bootstrap & Data Statistik Dashboard
 */

function getBootstrap(token) {
  const user = auth_(token);
  const tz = Session.getScriptTimeZone() || 'Asia/Jakarta';
  const now = new Date();
  return {
    user: user,
    programs: activePrograms_(),
    wilayah: activeWilayah_(),
    dashboard: dashboardData_(user),
    today: Utilities.formatDate(now, tz, 'yyyy-MM-dd'),
    monthStart: Utilities.formatDate(now, tz, 'yyyy-MM') + '-01'
  };
}

function getDashboard(token, filters) {
  return dashboardData_(auth_(token), filters || {});
}

function dashboardData_(user, filters) {
  filters = filters || {};
  const tz = 'Asia/Jakarta';
  const now = new Date();
  const today = Utilities.formatDate(now, tz, 'yyyy-MM-dd');
  const firstOfMonth = Utilities.formatDate(now, tz, 'yyyy-MM') + '-01';

  const from = String(filters.from || firstOfMonth);
  const to = String(filters.to || today);
  if (from && to && from > to) throw new Error('Tanggal awal tidak boleh melewati tanggal akhir.');

  const allTrx = readObjects_('TRANSAKSI').filter(r =>
    String(r['Status Transaksi'] || '').toLowerCase() !== 'dibatalkan' &&
    (!from || dateKey_(r['Tanggal Donasi']) >= from) &&
    (!to || dateKey_(r['Tanggal Donasi']) <= to)
  );

  const selected = allTrx.filter(r => user.role === 'Admin' || String(r['ID Amil']) === user.id);

  const allDonors = readObjects_('DONATUR');
  const donorRows = allDonors.filter(r => user.role === 'Admin' || String(r['ID Amil']) === user.id);
  const activeDonors = donorRows.filter(r => String(r['Status'] || 'Aktif').trim().toLowerCase() === 'aktif');

  const amilRows = readObjects_('USERS').filter(r =>
    String(r['Role']).toLowerCase() === 'amil' &&
    String(r['Status']).toLowerCase() === 'aktif'
  );

  const amount = selected.reduce((sum, r) => sum + Number(r['Nominal'] || 0), 0);
  const visitPercent = activeDonors.length > 0
    ? Number(((selected.length / activeDonors.length) * 100).toFixed(1))
    : 0;

  // 1. Summary berdasarkan Sub Program dan Tagline
  const subMap = {};
  selected.forEach(r => {
    const program = String(r['Program'] || '-').trim();
    const subProgram = String(r['Sub Program'] || '-').trim();
    const tagline = String(r['Tagline'] || '-').trim() || '-';
    const key = program + '||' + subProgram + '||' + tagline;
    if (!subMap[key]) {
      subMap[key] = {
        program: program,
        subProgram: subProgram,
        tagline: tagline,
        count: 0,
        nominal: 0
      };
    }
    subMap[key].count += 1;
    subMap[key].nominal += Number(r['Nominal'] || 0);
  });
  const subProgramSummary = Object.values(subMap).sort((a, b) => b.nominal - a.nominal);

  // 2. Etos Kerja Amil berdasarkan kunjungan donatur (jumlah transaksi / donatur aktif)
  const targetAmils = user.role === 'Admin'
    ? amilRows
    : [{ 'ID Amil': user.id, 'Nama': user.name, 'Wilayah': user.wilayah || '-' }];

  const amilPerformance = targetAmils.map(a => {
    const aId = String(a['ID Amil']);
    const aActiveDonors = allDonors.filter(d =>
      String(d['ID Amil']) === aId &&
      String(d['Status'] || 'Aktif').trim().toLowerCase() === 'aktif'
    ).length;
    const aTrx = allTrx.filter(t => String(t['ID Amil']) === aId);
    const aNominal = aTrx.reduce((s, t) => s + Number(t['Nominal'] || 0), 0);
    const aPercent = aActiveDonors > 0
      ? Number(((aTrx.length / aActiveDonors) * 100).toFixed(1))
      : 0;

    let predikat = 'Perlu Peningkatan';
    if (aPercent >= 100) predikat = 'Sangat Baik';
    else if (aPercent >= 75) predikat = 'Baik';
    else if (aPercent >= 50) predikat = 'Cukup';

    return {
      id: aId,
      name: String(a['Nama'] || '-'),
      wilayah: String(a['Wilayah'] || '-'),
      activeDonors: aActiveDonors,
      visitCount: aTrx.length,
      visitPercent: aPercent,
      nominal: aNominal,
      predikat: predikat
    };
  }).sort((a, b) => b.visitPercent - a.visitPercent || b.nominal - a.nominal);

  return {
    totalToday: amount,
    transactionCount: selected.length,
    donorCount: donorRows.length,
    activeDonorCount: activeDonors.length,
    visitPercent: visitPercent,
    amilCount: user.role === 'Admin' ? amilRows.length : 0,
    subProgramSummary: subProgramSummary,
    amilPerformance: amilPerformance,
    from: from,
    to: to
  };
}