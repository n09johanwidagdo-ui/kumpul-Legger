/**
 * APLIKASI PENGUMPULAN LEGGER NILAI  (v3: admin + master data lewat Spreadsheet)
 * Backend API untuk frontend di Netlify.
 *
 * Sheet di Spreadsheet (dibuat otomatis saat pertama kali diakses):
 *  - Pengumpulan : data kiriman guru
 *  - Kelas       : Angkatan | Kode Jurusan | Nama Kelas | Aktif (YA/TIDAK)
 *  - Mapel       : Angkatan | Mata Pelajaran | Aktif (YA/TIDAK)
 *  - Jurusan     : Kode | Singkatan | Nama Jurusan
 *  - Pengaturan  : Kunci | Nilai | Keterangan
 *  - Akun        : Username | Password | Nama Lengkap | Hak Akses | Beranda | Upload | Admin | Aktif
 *
 * Akun awal: admin / admin123, guru1 / guru123, tamu / tamu123  (WAJIB diganti).
 */

const S = { data: 'Pengumpulan', kelas: 'Kelas', mapel: 'Mapel', jurusan: 'Jurusan', set: 'Pengaturan', akun: 'Akun' };
const NAMA_FOLDER_ROOT = 'Legger Nilai';
const PW_DEFAULT = ['admin123', 'guru123', 'tamu123'];
const ROLES = ['admin', 'guru', 'pengunjung'];
const TAMU = '__tamu__';
const HEADER = ['Timestamp', 'Nama Guru', 'NIP/NUPTK', 'No. WhatsApp', 'Email',
  'Angkatan', 'Mata Pelajaran', 'Kelas', 'Nama File', 'Link File', 'ID File'];
const HEADERS = {
  Pengumpulan: HEADER,
  Kelas: ['Angkatan', 'Kode Jurusan', 'Nama Kelas', 'Aktif'],
  Mapel: ['Angkatan', 'Mata Pelajaran', 'Aktif'],
  Jurusan: ['Kode', 'Singkatan', 'Nama Jurusan'],
  Pengaturan: ['Kunci', 'Nilai', 'Keterangan'],
  Akun: ['Username', 'Password', 'Nama Lengkap', 'Hak Akses', 'Beranda', 'Upload', 'Admin', 'Aktif']
};

/* ================= API ================= */

function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

function doGet(e) {
  try {
    const a = (e && e.parameter && e.parameter.action) || '';
    if (a === 'info') { const m = master_(); return json_({ app: appInfo_(m), tamu: tamuOk_(m) }); }
    return json_({ ok: true });
  } catch (err) { return json_({ error: err.message }); }
}

function doPost(e) {
  try {
    const b = JSON.parse(e.postData.contents), d = b.data || {}, t = b.token;
    switch (b.action) {
      case 'login': return json_(login_(d));
      case 'logout': CacheService.getScriptCache().remove('tok_' + t); return json_({ ok: true });
      case 'me': { const u = auth_(t); return json_({ user: pub_(u) }); }
      case 'init': auth_(t); return json_(getInit());
      case 'rekap': auth_(t, 'beranda'); return json_(getRekap_(false));
      case 'kirim': auth_(t, 'upload'); return json_(kirimLegger(d));
      case 'ganti_password': return json_(gantiPassword_(auth_(t), d));
      // ---- khusus admin
      case 'admin_data': auth_(t, 'admin'); return json_({ rows: getRekap_(true), links: links_() });
      case 'hapus': auth_(t, 'admin'); return json_(hapus_(d));
      case 'akun_list': auth_(t, 'admin'); return json_({ akun: akunList_() });
      case 'akun_simpan': return json_(akunSimpan_(auth_(t, 'admin'), d));
      case 'akun_hapus': return json_(akunHapus_(auth_(t, 'admin'), d));
      case 'akun_massal': auth_(t, 'admin'); return json_(akunMassal_(d));
      case 'akun_menu_massal': auth_(t, 'admin'); return json_(akunMenuMassal_(d));
      default: return json_({ error: 'Aksi tidak dikenal.' });
    }
  } catch (err) { return json_({ error: err.message }); }
}

/* ================= Spreadsheet & master ================= */

function ss_() {
  const p = PropertiesService.getScriptProperties();
  const id = p.getProperty('SS_ID');
  if (id) return SpreadsheetApp.openById(id);
  const ss = SpreadsheetApp.getActiveSpreadsheet() || SpreadsheetApp.create('DB Pengumpulan Legger Nilai');
  p.setProperty('SS_ID', ss.getId());
  return ss;
}

function sh_(nama) {
  const ss = ss_();
  let s = ss.getSheetByName(nama);
  if (s) return s;
  const all = ss.getSheets();
  s = (all.length === 1 && all[0].getLastRow() === 0) ? all[0].setName(nama) : ss.insertSheet(nama);
  const h = HEADERS[nama];
  s.getRange(1, 1, 1, h.length).setValues([h]).setFontWeight('bold').setBackground('#1a56db').setFontColor('#fff');
  s.setFrozenRows(1);
  const seed = seed_(nama);
  if (seed.length) s.getRange(2, 1, seed.length, seed[0].length).setValues(seed);
  const col = { Kelas: 4, Mapel: 3 }[nama];
  if (col) s.getRange(2, col, 1000, 1).setDataValidation(
    SpreadsheetApp.newDataValidation().requireValueInList(['YA', 'TIDAK'], true).build());
  if (nama === S.akun) {
    s.getRange(2, 5, 999, 4).insertCheckboxes();
    s.getRange(2, 4, 999, 1).setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(ROLES, true).build());
  }
  if (nama !== S.data) s.autoResizeColumns(1, h.length);
  return s;
}

/** Jalankan manual sekali bila ingin semua sheet dibuat sekaligus. */
function setup() { Object.keys(S).forEach(k => sh_(S[k])); }

function seed_(nama) {
  if (nama === S.jurusan) return [
    ['B', 'DPIB', 'Desain Pemodelan dan Informasi Bangunan'], ['E', 'TAV', 'Teknik Audio Video'],
    ['L', 'TOI', 'Teknik Otomasi Industri'], ['M', 'TP', 'Teknik Pemesinan'],
    ['O', 'TKRO', 'Teknik Kendaraan Ringan Otomotif'], ['D', 'DKV', 'Desain Komunikasi Visual']];
  if (nama === S.kelas) {
    const o = [];
    ['X', 'XI', 'XII'].forEach(a => ['B', 'E', 'L', 'M', 'O', 'D'].forEach(j => [1, 2, 3].forEach(r => o.push([a, j, a + ' ' + j + r, 'YA']))));
    return o;
  }
  if (nama === S.mapel) {
    const M = {
      X: ['A. Sejarah', 'A. Seni', 'B. Matematika', 'B. Bahasa Inggris', 'B. Informatika', 'B. Proyek Ilmu Pengetahuan Alam dan Sosial', 'B. Dasar-Dasar Program Keahlian', 'Koding dan Kecerdasan Artifisial', 'Mulok Bahasa Jawa'],
      XI: ['A. Pendidikan Agama dan Budi Pekerti', 'A. Pendidikan Pancasila', 'A. Bahasa Indonesia', 'A. Pendidikan Jasmani, Olahraga, dan Kesehatan', 'A. Sejarah', 'B. Matematika', 'B. Bahasa Inggris', 'Mata Pelajaran Konsentrasi Keahlian', 'Kreativitas, Inovasi, dan Kewirausahaan', 'Mata Pelajaran Pilihan', 'Mulok Bahasa Jawa'],
      XII: ['A. Pendidikan Agama dan Budi Pekerti', 'A. Pendidikan Pancasila', 'A. Bahasa Indonesia', 'B. Matematika', 'B. Bahasa Inggris', 'Mata Pelajaran Konsentrasi Keahlian', 'Kreativitas, Inovasi, dan Kewirausahaan', 'Mata Pelajaran Pilihan', 'Mulok Bahasa Jawa']
    };
    const o = [];
    Object.keys(M).forEach(a => M[a].forEach(m => o.push([a, m, 'YA'])));
    return o;
  }
  if (nama === S.akun) return [
    ['admin', 'admin123', 'Administrator', 'admin', true, true, true, true],
    ['guru1', 'guru123', 'Guru Contoh', 'guru', true, true, false, true],
    ['tamu', 'tamu123', 'Pengunjung', 'pengunjung', true, false, false, true]];
  if (nama === S.set) return [
    ['Nama Aplikasi', 'Pengumpulan Legger Nilai', 'Judul di bagian atas halaman'],
    ['Nama Sekolah', 'SMK ........', 'Tampil di bawah judul'],
    ['Tahun Ajaran', '2026/2027 Semester Ganjil', 'Tampil di bawah judul'],
    ['Maks Ukuran Berkas (MB)', 15, 'Batas ukuran unggahan per berkas'],
    ['Pengunjung Tanpa Login', 'TIDAK', 'YA = tombol "Masuk sebagai pengunjung" muncul di halaman login (hanya menu Beranda)']];
  return [];
}

function rows_(nama) {
  return sh_(nama).getDataRange().getValues().slice(1)
    .filter(r => String(r[0]).trim() !== '').map(r => r.map(c => typeof c === 'string' ? c.trim() : c));
}
const aktif_ = v => ['TIDAK', 'N', 'NO', 'FALSE', '0'].indexOf(String(v).trim().toUpperCase()) < 0;

function master_() {
  const jurusan = rows_(S.jurusan).map(r => ({ kode: String(r[0]), singkat: String(r[1] || r[0]), nama: String(r[2] || '') }));
  const kelas = rows_(S.kelas).filter(r => aktif_(r[3]))
    .map(r => ({ angkatan: String(r[0]), jurusan: String(r[1]), nama: String(r[2]) })).filter(k => k.nama);
  const angkatan = [];
  kelas.forEach(k => { if (angkatan.indexOf(k.angkatan) < 0) angkatan.push(k.angkatan); });
  const mapel = {};
  angkatan.forEach(a => mapel[a] = []);
  rows_(S.mapel).filter(r => aktif_(r[2])).forEach(r => {
    const a = String(r[0]), m = String(r[1]);
    if (mapel[a] && m && mapel[a].indexOf(m) < 0) mapel[a].push(m);
  });
  const set = {};
  rows_(S.set).forEach(r => set[r[0]] = r[1]);
  return { jurusan, kelas, angkatan, mapel, set };
}

function appInfo_(m) {
  return { nama: m.set['Nama Aplikasi'] || 'Pengumpulan Legger Nilai', sekolah: m.set['Nama Sekolah'] || '', tahun: m.set['Tahun Ajaran'] || '' };
}

function getInit() {
  const m = master_();
  return {
    app: appInfo_(m),
    angkatan: m.angkatan, jurusan: m.jurusan, mapel: m.mapel, kelas: m.kelas,
    maksMB: parseFloat(m.set['Maks Ukuran Berkas (MB)']) || 15
  };
}

/* ================= Akun & autentikasi ================= */

const bool_ = v => v === true || ['TRUE', 'YA', 'Y', '1'].indexOf(String(v).trim().toUpperCase()) >= 0;

function akunList_() {
  const v = sh_(S.akun).getDataRange().getValues();
  const out = [];
  for (let i = 1; i < v.length; i++) {
    const r = v[i]; if (String(r[0]).trim() === '') continue;
    let role = String(r[3]).trim().toLowerCase(); if (ROLES.indexOf(role) < 0) role = 'pengunjung';
    out.push({ row: i + 1, username: String(r[0]).trim(), password: String(r[1]), nama: String(r[2]).trim(),
      role: role, beranda: bool_(r[4]), upload: bool_(r[5]), admin: bool_(r[6]), aktif: bool_(r[7]) });
  }
  return out;
}
const cari_ = (list, u) => list.filter(a => a.username.toLowerCase() === String(u).trim().toLowerCase())[0];

function userDari_(a) {
  const adm = a.role === 'admin';
  return { username: a.username, nama: a.nama || a.username, role: a.role,
    menu: { beranda: adm || a.beranda, upload: adm || a.upload, admin: adm } };
}
const pub_ = u => ({ username: u.username, nama: u.nama, role: u.role, menu: u.menu, pwDefault: !!u.pwDefault });

function tamuOk_(m) { return String((m || master_()).set['Pengunjung Tanpa Login'] || '').trim().toUpperCase() === 'YA'; }

function login_(d) {
  const c = CacheService.getScriptCache();
  let user;
  if (d.tamu) {
    if (!tamuOk_()) throw new Error('Akses pengunjung tanpa login tidak diaktifkan.');
    user = { username: TAMU, nama: 'Pengunjung', role: 'pengunjung', menu: { beranda: true, upload: false, admin: false } };
  } else {
    const key = 'gagal_' + String(d.username || '').toLowerCase();
    const gagal = parseInt(c.get(key) || '0', 10);
    if (gagal >= 5) throw new Error('Terlalu banyak percobaan. Coba lagi 10 menit lagi.');
    const a = cari_(akunList_(), d.username || '');
    if (!a || a.password !== String(d.password || '')) { c.put(key, String(gagal + 1), 600); throw new Error('Username atau password salah.'); }
    if (!a.aktif) throw new Error('Akun Anda dinonaktifkan. Hubungi admin.');
    c.remove(key);
    user = userDari_(a); user.pwDefault = PW_DEFAULT.indexOf(a.password) >= 0;
  }
  const token = Utilities.getUuid() + Utilities.getUuid();
  c.put('tok_' + token, user.username, 21600); // 6 jam
  return { ok: true, token: token, user: pub_(user) };
}

/** Memeriksa token & izin menu; hak akses dibaca ulang dari sheet Akun di setiap permintaan. */
function auth_(token, menu) {
  const uname = token ? CacheService.getScriptCache().get('tok_' + token) : null;
  if (!uname) throw new Error('Sesi berakhir. Silakan login ulang.');
  let u;
  if (uname === TAMU) {
    if (!tamuOk_()) throw new Error('Akses pengunjung dinonaktifkan.');
    u = { username: TAMU, nama: 'Pengunjung', role: 'pengunjung', menu: { beranda: true, upload: false, admin: false } };
  } else {
    const a = cari_(akunList_(), uname);
    if (!a || !a.aktif) throw new Error('Akun tidak aktif. Silakan login ulang.');
    u = userDari_(a); u.pwDefault = PW_DEFAULT.indexOf(a.password) >= 0;
  }
  if (menu && !u.menu[menu]) throw new Error('Anda tidak memiliki akses ke menu ini.');
  return u;
}

function gantiPassword_(u, d) {
  if (u.username === TAMU) throw new Error('Akun pengunjung tidak dapat mengganti password.');
  const baru = String(d.baru || '');
  if (baru.length < 6) throw new Error('Password baru minimal 6 karakter.');
  const a = cari_(akunList_(), u.username);
  if (!a || a.password !== String(d.lama || '')) throw new Error('Password lama salah.');
  sh_(S.akun).getRange(a.row, 2).setValue(baru);
  return { ok: true };
}

function nextRow_(sh) {
  const col = sh.getRange(1, 1, sh.getMaxRows(), 1).getValues();
  for (let i = 1; i < col.length; i++) if (String(col[i][0]).trim() === '') return i + 1;
  return col.length + 1;
}

function tulisAkun_(sh, row, arr) {
  if (row > sh.getMaxRows()) sh.insertRowsAfter(sh.getMaxRows(), row - sh.getMaxRows());
  sh.getRange(row, 1, 1, 8).setValues([arr]);
  sh.getRange(row, 5, 1, 4).insertCheckboxes();
  sh.getRange(row, 4).setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(ROLES, true).build());
}

function adminAktif_(list) { return list.filter(a => a.role === 'admin' && a.aktif).length; }

function akunSimpan_(me, d) {
  const lock = LockService.getScriptLock(); lock.waitLock(30000);
  try {
    const sh = sh_(S.akun), list = akunList_();
    const uname = String(d.username || '').trim();
    if (!/^[A-Za-z0-9_.\-]{3,30}$/.test(uname)) throw new Error('Username 3-30 karakter (huruf, angka, titik, strip, garis bawah).');
    if (ROLES.indexOf(d.role) < 0) throw new Error('Hak akses tidak valid.');
    const ada = cari_(list, uname);
    let pw = String(d.password || '');
    if (!ada && pw.length < 6) throw new Error('Password akun baru minimal 6 karakter.');
    if (pw && pw.length < 6) throw new Error('Password minimal 6 karakter.');
    const nama = String(d.nama || '').trim() || uname;
    const aktif = d.aktif !== false;
    if (ada && ada.role === 'admin' && ada.aktif && (d.role !== 'admin' || !aktif) && adminAktif_(list) <= 1)
      throw new Error('Minimal harus ada satu admin aktif.');
    if (ada && ada.username.toLowerCase() === me.username.toLowerCase() && (d.role !== 'admin' || !aktif))
      throw new Error('Anda tidak dapat menurunkan atau menonaktifkan akun Anda sendiri.');
    const arr = [uname, pw || (ada ? ada.password : ''), nama, d.role, !!d.beranda, !!d.upload, d.role === 'admin', aktif];
    tulisAkun_(sh, ada ? ada.row : nextRow_(sh), arr);
    return { ok: true, baru: !ada };
  } finally { lock.releaseLock(); }
}

function akunHapus_(me, d) {
  const lock = LockService.getScriptLock(); lock.waitLock(30000);
  try {
    const list = akunList_(), a = cari_(list, d.username || '');
    if (!a) throw new Error('Akun tidak ditemukan.');
    if (a.username.toLowerCase() === me.username.toLowerCase()) throw new Error('Anda tidak dapat menghapus akun sendiri.');
    if (a.role === 'admin' && a.aktif && adminAktif_(list) <= 1) throw new Error('Minimal harus ada satu admin aktif.');
    sh_(S.akun).deleteRow(a.row);
    return { ok: true };
  } finally { lock.releaseLock(); }
}

/** Tambah banyak guru sekaligus. Baris: "Nama" atau "Nama, username, password" (pisah koma/titik koma/tab). */
function akunMassal_(d) {
  const lock = LockService.getScriptLock(); lock.waitLock(30000);
  try {
    const sh = sh_(S.akun), pakai = {};
    akunList_().forEach(a => pakai[a.username.toLowerCase()] = true);
    const baris = String(d.teks || '').split(/\r?\n/).map(s => s.trim()).filter(Boolean).slice(0, 300);
    const huruf = 'abcdefghjkmnpqrstuvwxyz23456789';
    const acak = () => { let s = ''; for (let i = 0; i < 6; i++) s += huruf.charAt(Math.floor(Math.random() * huruf.length)); return s; };
    const rows = [], hasil = [], lewat = [];
    baris.forEach(l => {
      const p = l.split(/[\t,;]/).map(s => s.trim());
      const nama = p[0]; if (!nama) return;
      let u = (p[1] || '').toLowerCase();
      if (!u) { u = nama.toLowerCase().replace(/[^a-z0-9 ]/g, '').split(' ').filter(Boolean)[0] || 'guru'; }
      if (!/^[a-z0-9_.\-]{3,30}$/.test(u)) { lewat.push(nama + ' (username tidak valid)'); return; }
      if (pakai[u]) {
        if (p[1]) { lewat.push(nama + ' (username sudah dipakai)'); return; }
        let n = 2; while (pakai[u + n]) n++; u = u + n;
      }
      pakai[u] = true;
      const pw = p[2] && p[2].length >= 6 ? p[2] : acak();
      rows.push([u, pw, nama, 'guru', d.beranda !== false, d.upload !== false, false, true]);
      hasil.push({ nama: nama, username: u, password: pw });
    });
    if (rows.length) {
      const start = nextRow_(sh), end = start + rows.length - 1;
      if (end > sh.getMaxRows()) sh.insertRowsAfter(sh.getMaxRows(), end - sh.getMaxRows());
      sh.getRange(start, 1, rows.length, 8).setValues(rows);
      sh.getRange(start, 5, rows.length, 4).insertCheckboxes();
      sh.getRange(start, 4, rows.length, 1).setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(ROLES, true).build());
    }
    return { ok: true, dibuat: hasil, dilewati: lewat };
  } finally { lock.releaseLock(); }
}

/** Atur menu Beranda/Upload untuk semua akun dengan hak akses tertentu (guru/pengunjung). */
function akunMenuMassal_(d) {
  if (['guru', 'pengunjung'].indexOf(d.role) < 0) throw new Error('Hak akses tidak valid.');
  const sh = sh_(S.akun), list = akunList_().filter(a => a.role === d.role);
  list.forEach(a => sh.getRange(a.row, 5, 1, 2).setValues([[!!d.beranda, !!d.upload]]));
  return { ok: true, jumlah: list.length };
}

function links_() {
  return { sheet: ss_().getUrl(), folder: getRoot_().getUrl() };
}

/* ================= Data pengumpulan ================= */

function getRekap_(admin) {
  const sh = sh_(S.data), n = sh.getLastRow() - 1;
  if (n < 1) return [];
  const tz = Session.getScriptTimeZone();
  return sh.getRange(2, 1, n, HEADER.length).getValues().map(r => {
    const o = {
      tgl: r[0] instanceof Date ? Utilities.formatDate(r[0], tz, 'dd/MM/yyyy HH:mm') : String(r[0]),
      guru: r[1], angkatan: r[5], mapel: r[6], kelas: r[7]
    };
    if (admin) { o.nip = r[2]; o.wa = r[3]; o.email = r[4]; o.file = r[8]; o.link = r[9]; }
    return o;
  });
}

function hapus_(d) {
  const lock = LockService.getScriptLock(); lock.waitLock(30000);
  try {
    const sh = sh_(S.data), n = sh.getLastRow() - 1;
    if (n < 1) return { ok: true, terhapus: 0 };
    const v = sh.getRange(2, 1, n, HEADER.length).getValues();
    const ids = []; let del = 0;
    for (let i = v.length - 1; i >= 0; i--) {
      if (v[i][5] === d.angkatan && v[i][6] === d.mapel && v[i][7] === d.kelas) {
        ids.push(v[i][10]); sh.deleteRow(i + 2); v.splice(i, 1); del++;
      }
    }
    ids.forEach(id => {
      if (id && !v.some(r => r[10] === id)) { try { DriveApp.getFileById(id).setTrashed(true); } catch (e) {} }
    });
    return { ok: true, terhapus: del };
  } finally { lock.releaseLock(); }
}

/* ================= Upload ================= */

function getRoot_() {
  const p = PropertiesService.getScriptProperties(), id = p.getProperty('FOLDER_ID');
  if (id) { try { return DriveApp.getFolderById(id); } catch (e) {} }
  const f = DriveApp.createFolder(NAMA_FOLDER_ROOT);
  p.setProperty('FOLDER_ID', f.getId());
  return f;
}
function sub_(parent, nama) { const it = parent.getFoldersByName(nama); return it.hasNext() ? it.next() : parent.createFolder(nama); }
const bersih_ = s => String(s).replace(/[\\/:*?"<>|#%]/g, '').replace(/\s+/g, ' ').trim();

function kirimLegger(f) {
  const m = master_(), maks = parseFloat(m.set['Maks Ukuran Berkas (MB)']) || 15;
  const nama = String(f.nama || '').trim(), nip = String(f.nip || '').trim();
  const wa = String(f.wa || '').trim(), email = String(f.email || '').trim();
  if (nama.length < 3) throw new Error('Nama guru wajib diisi.');
  if (!/^[0-9+\-\s]{8,16}$/.test(wa)) throw new Error('No. WhatsApp tidak valid.');
  if (!/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(email)) throw new Error('Email tidak valid.');
  if (!m.mapel[f.angkatan] || m.mapel[f.angkatan].indexOf(f.mapel) < 0) throw new Error('Mata pelajaran tidak valid atau sudah dinonaktifkan.');
  const sahKelas = m.kelas.filter(k => k.angkatan === f.angkatan).map(k => k.nama);
  const kelas = (f.kelas || []).filter(k => sahKelas.indexOf(k) >= 0);
  if (!kelas.length) throw new Error('Pilih minimal satu kelas yang diampu.');
  if (!f.base64 || !f.fileName) throw new Error('Berkas belum dipilih.');
  if (!/\.(xlsx|xls|ods|csv|pdf)$/i.test(f.fileName)) throw new Error('Format berkas harus xlsx, xls, ods, csv, atau pdf.');
  const bytes = Utilities.base64Decode(f.base64);
  if (bytes.length > maks * 1048576) throw new Error('Ukuran berkas maksimal ' + maks + ' MB.');

  const lock = LockService.getScriptLock(); lock.waitLock(30000);
  try {
    const folder = sub_(sub_(getRoot_(), 'Kelas ' + bersih_(f.angkatan)), bersih_(f.mapel));
    const ext = f.fileName.substring(f.fileName.lastIndexOf('.'));
    const namaFile = bersih_(f.angkatan + ' - ' + f.mapel + ' - ' + nama + ' - ' +
      Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyMMdd-HHmmss')) + ext;
    const file = folder.createFile(Utilities.newBlob(bytes, f.mimeType || 'application/octet-stream', namaFile));
    const link = file.getUrl();

    const sh = sh_(S.data), n = sh.getLastRow() - 1;
    const data = n > 0 ? sh.getRange(2, 1, n, HEADER.length).getValues() : [];
    const now = new Date(); let baru = 0, diperbarui = 0;
    kelas.forEach(k => {
      const baris = [now, nama, nip, wa, email, f.angkatan, f.mapel, k, namaFile, link, file.getId()];
      const idx = data.findIndex(r => r[5] === f.angkatan && r[6] === f.mapel && r[7] === k);
      if (idx >= 0) { sh.getRange(idx + 2, 1, 1, HEADER.length).setValues([baris]); data[idx] = baris; diperbarui++; }
      else { sh.appendRow(baris); baru++; }
    });
    return { ok: true, baru: baru, diperbarui: diperbarui };
  } finally { lock.releaseLock(); }
}
