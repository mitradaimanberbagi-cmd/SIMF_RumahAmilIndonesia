/**
 * Auth.gs — Autentikasi, Sesi & Routing Web App
 */

function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('SIMF — Sistem Informasi Manajemen Fundraising')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

function login(username, password) {
  username = String(username || '').trim();
  password = String(password || '');
  if (!username || !password) throw new Error('Username dan password wajib diisi.');
  
  const users = readObjects_('USERS');
  const user = users.find(r => String(r['Username']).toLowerCase() === username.toLowerCase());
  if (!user || String(user['Status']).toLowerCase() !== 'aktif') {
    throw new Error('Username atau password tidak valid, atau akun nonaktif.');
  }
  
  const stored = String(user['Password Hash'] || '');
  const parts = stored.split(':');
  if (parts.length !== 2 || hashPassword_(password, parts[0]) !== parts[1]) {
    throw new Error('Username atau password tidak valid.');
  }
  
  const token = Utilities.getUuid() + Utilities.getUuid();
  const session = {
    id: String(user['ID Amil']),
    name: String(user['Nama']),
    role: String(user['Role']),
    username: String(user['Username'])
  };
  CacheService.getScriptCache().put('SIMF_SESSION_' + token, JSON.stringify(session), SIMF.SESSION_TTL_SECONDS);
  return { token: token, user: session };
}

function logout(token) {
  if (token) CacheService.getScriptCache().remove('SIMF_SESSION_' + token);
  return true;
}

function auth_(token) {
  if (!token) throw new Error('Sesi login tidak ditemukan. Silakan login kembali.');
  const raw = CacheService.getScriptCache().get('SIMF_SESSION_' + token);
  if (!raw) throw new Error('Sesi telah berakhir. Silakan login kembali.');
  
  const session = JSON.parse(raw);
  const user = readObjects_('USERS').find(r => String(r['ID Amil']) === session.id && String(r['Status']).toLowerCase() === 'aktif');
  if (!user) throw new Error('Akun tidak aktif atau tidak ditemukan.');
  
  return {
    id: String(user['ID Amil']),
    name: String(user['Nama']),
    role: String(user['Role']),
    username: String(user['Username'])
  };
}

function hashPassword_(password, salt) {
  const bytes = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, salt + String(password), Utilities.Charset.UTF_8);
  return bytes.map(b => ('0' + ((b + 256) % 256).toString(16)).slice(-2)).join('');
}