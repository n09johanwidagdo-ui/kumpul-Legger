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
 *
 * Password admin awal: admin123  (WAJIB diganti lewat menu Admin).
 */

const S = { data: 'Pengumpulan', kelas: 'Kelas', mapel: 'Mapel', jurusan: 'Jurusan', set: 'Pengaturan' };
const NAMA_FOLDER_ROOT = 'Legger Nilai';
const PW_DEFAULT = 'nDalem';
const HEADER = ['Timestamp', 'Nama Guru', 'NIP/NUPTK', 'No. WhatsApp', 'Email',
  'Angkatan', 'Mata Pelajaran', 'Kelas', 'Nama File', 'Link File', 'ID File'];
const HEADERS = {
  Pengumpulan: HEADER,
  Kelas: ['Angkatan', 'Kode Jurusan', 'Nama Kelas', 'Aktif'],
  Mapel: ['Angkatan', 'Mata Pelajaran', 'Aktif'],
  Jurusan: ['Kode', 'Singkatan', 'Nama Jurusan'],
  Pengaturan: ['Kunci', 'Nilai', 'Keterangan']
};

/* ================= API ================= */

function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

function doGet(e) {
  try {
    const a = (e && e.parameter && e.parameter.action) || '';
    if (a === 'init') return json_(getInit());
    if (a === 'rekap') return json_(getRekap_(false));
    return json_({ ok: true });
  } catch (err) { return json_({ error: err.message }); }
}

function doPost(e) {
  try {
    const b = JSON.parse(e.postData.contents), d = b.data || {};
    switch (b.action) {
      case 'kirim': return json_(kirimLegger(d));
      case 'login': return json_(login_(d.password));
      case 'logout': CacheService.getScriptCache().remove('tok_' + b.token); return json_({ ok: true });
      case 'admin_data': cekAdmin_(b.token); return json_({ rows: getRekap_(true), links: links_() });
      case 'hapus': cekAdmin_(b.token); return json_(hapus_(d));
      case 'ganti_password': cekAdmin_(b.token); return json_(gantiPassword_(d.password));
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
  if (nama === S.set) return [
    ['Nama Aplikasi', 'Pengumpulan Legger Nilai', 'Judul di bagian atas halaman'],
    ['Nama Sekolah', 'SMK ........', 'Tampil di bawah judul'],
    ['Tahun Ajaran', '2026/2027 Semester Ganjil', 'Tampil di bawah judul'],
    ['Maks Ukuran Berkas (MB)', 15, 'Batas ukuran unggahan per berkas']];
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

function getInit() {
  const m = master_();
  return {
    app: { nama: m.set['Nama Aplikasi'] || 'Pengumpulan Legger Nilai', sekolah: m.set['Nama Sekolah'] || '', tahun: m.set['Tahun Ajaran'] || '' },
    angkatan: m.angkatan, jurusan: m.jurusan, mapel: m.mapel, kelas: m.kelas,
    maksMB: parseFloat(m.set['Maks Ukuran Berkas (MB)']) || 15
  };
}

/* ================= Admin / autentikasi ================= */

function pw_() { return PropertiesService.getScriptProperties().getProperty('ADMIN_PASSWORD') || PW_DEFAULT; }

function login_(password) {
  const c = CacheService.getScriptCache();
  const gagal = parseInt(c.get('gagal') || '0', 10);
  if (gagal >= 5) throw new Error('Terlalu banyak percobaan. Coba lagi 10 menit lagi.');
  if (String(password || '') !== pw_()) {
    c.put('gagal', String(gagal + 1), 600);
    throw new Error('Password salah.');
  }
  c.remove('gagal');
  const token = Utilities.getUuid() + Utilities.getUuid();
  c.put('tok_' + token, '1', 21600); // 6 jam
  return { ok: true, token: token, passwordDefault: pw_() === PW_DEFAULT };
}

function cekAdmin_(token) {
  if (!token || !CacheService.getScriptCache().get('tok_' + token)) throw new Error('Sesi admin berakhir. Silakan login ulang.');
}

function gantiPassword_(pw) {
  if (!pw || String(pw).length < 6) throw new Error('Password minimal 6 karakter.');
  PropertiesService.getScriptProperties().setProperty('ADMIN_PASSWORD', String(pw));
  return { ok: true };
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
