/**
 * APLIKASI PENGUMPULAN LEGGER NILAI
 * Database: Google Spreadsheet (sheet "Pengumpulan") + berkas di Google Drive.
 * Spreadsheet & folder Drive dibuat otomatis saat pertama kali dijalankan.
 */

const NAMA_APP = 'Pengumpulan Legger Nilai';
const NAMA_SHEET = 'Pengumpulan';
const NAMA_FOLDER_ROOT = 'Legger Nilai';
const MAKS_MB = 15;
const HEADER = ['Timestamp', 'Nama Guru', 'NIP/NUPTK', 'No. WhatsApp', 'Email',
  'Angkatan', 'Mata Pelajaran', 'Kelas', 'Nama File', 'Link File', 'ID File'];

const ANGKATAN = ['X', 'XI', 'XII'];

const JURUSAN = [
  { kode: 'B', singkat: 'DPIB', nama: 'Desain Pemodelan dan Informasi Bangunan' },
  { kode: 'E', singkat: 'TAV',  nama: 'Teknik Audio Video' },
  { kode: 'L', singkat: 'TOI',  nama: 'Teknik Otomasi Industri' },
  { kode: 'M', singkat: 'TP',   nama: 'Teknik Pemesinan' },
  { kode: 'O', singkat: 'TKRO', nama: 'Teknik Kendaraan Ringan Otomotif' },
  { kode: 'D', singkat: 'DKV',  nama: 'Desain Komunikasi Visual' }
];

const ROMBEL = [1, 2, 3];

const MAPEL = {
  'X': [
    'A. Sejarah', 'A. Seni', 'B. Matematika', 'B. Bahasa Inggris', 'B. Informatika',
    'B. Proyek Ilmu Pengetahuan Alam dan Sosial', 'B. Dasar-Dasar Program Keahlian',
    'Koding dan Kecerdasan Artifisial', 'Mulok Bahasa Jawa'
  ],
  'XI': [
    'A. Pendidikan Agama dan Budi Pekerti', 'A. Pendidikan Pancasila', 'A. Bahasa Indonesia',
    'A. Pendidikan Jasmani, Olahraga, dan Kesehatan', 'A. Sejarah', 'B. Matematika',
    'B. Bahasa Inggris', 'Mata Pelajaran Konsentrasi Keahlian',
    'Kreativitas, Inovasi, dan Kewirausahaan', 'Mata Pelajaran Pilihan', 'Mulok Bahasa Jawa'
  ],
  'XII': [
    'A. Pendidikan Agama dan Budi Pekerti', 'A. Pendidikan Pancasila', 'A. Bahasa Indonesia',
    'B. Matematika', 'B. Bahasa Inggris', 'Mata Pelajaran Konsentrasi Keahlian',
    'Kreativitas, Inovasi, dan Kewirausahaan', 'Mata Pelajaran Pilihan', 'Mulok Bahasa Jawa'
  ]
};

/** Daftar 54 kelas: "X B1" ... "XII D3" */
function daftarKelas_() {
  const out = [];
  ANGKATAN.forEach(a => JURUSAN.forEach(j => ROMBEL.forEach(r =>
    out.push({ angkatan: a, jurusan: j.kode, nama: a + ' ' + j.kode + r }))));
  return out;
}

/**
 * API JSON untuk frontend di Netlify.
 * GET  ?action=init | rekap
 * POST {action:'kirim', data:{...}}  (Content-Type text/plain agar tanpa preflight CORS)
 */
function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

function doGet(e) {
  try {
    const a = (e && e.parameter && e.parameter.action) || '';
    if (a === 'init') return json_(getInit());
    if (a === 'rekap') return json_(getRekap());
    return json_({ ok: true, app: NAMA_APP });
  } catch (err) { return json_({ error: err.message }); }
}

function doPost(e) {
  try {
    const body = JSON.parse(e.postData.contents);
    if (body.action === 'kirim') return json_(kirimLegger(body.data));
    return json_({ error: 'Aksi tidak dikenal.' });
  } catch (err) { return json_({ error: err.message }); }
}

/** Data master untuk antarmuka */
function getInit() {
  return { angkatan: ANGKATAN, jurusan: JURUSAN, mapel: MAPEL, kelas: daftarKelas_(), maksMB: MAKS_MB };
}

/* ---------- Penyimpanan ---------- */

function getSheet_() {
  const props = PropertiesService.getScriptProperties();
  let ss;
  const id = props.getProperty('SS_ID');
  if (id) {
    ss = SpreadsheetApp.openById(id);
  } else {
    ss = SpreadsheetApp.getActiveSpreadsheet() || SpreadsheetApp.create('DB ' + NAMA_APP);
    props.setProperty('SS_ID', ss.getId());
  }
  let sh = ss.getSheetByName(NAMA_SHEET);
  if (!sh) {
    sh = ss.getSheets().length === 1 && ss.getSheets()[0].getLastRow() === 0
      ? ss.getSheets()[0].setName(NAMA_SHEET) : ss.insertSheet(NAMA_SHEET);
    sh.getRange(1, 1, 1, HEADER.length).setValues([HEADER])
      .setFontWeight('bold').setBackground('#1a73e8').setFontColor('#fff');
    sh.setFrozenRows(1);
  }
  return sh;
}

function getRootFolder_() {
  const props = PropertiesService.getScriptProperties();
  const id = props.getProperty('FOLDER_ID');
  if (id) { try { return DriveApp.getFolderById(id); } catch (e) { /* dibuat ulang */ } }
  const f = DriveApp.createFolder(NAMA_FOLDER_ROOT);
  props.setProperty('FOLDER_ID', f.getId());
  return f;
}

function subFolder_(parent, nama) {
  const it = parent.getFoldersByName(nama);
  return it.hasNext() ? it.next() : parent.createFolder(nama);
}

function bersih_(s) {
  return String(s).replace(/[\\/:*?"<>|#%]/g, '').replace(/\s+/g, ' ').trim();
}

/* ---------- Rekap (Beranda) ---------- */

function getRekap() {
  const sh = getSheet_();
  const n = sh.getLastRow() - 1;
  if (n < 1) return [];
  const v = sh.getRange(2, 1, n, HEADER.length).getValues();
  const tz = Session.getScriptTimeZone();
  return v.map(r => ({
    tgl: r[0] instanceof Date ? Utilities.formatDate(r[0], tz, 'dd/MM/yyyy HH:mm') : String(r[0]),
    guru: r[1], wa: r[3], angkatan: r[5], mapel: r[6], kelas: r[7], file: r[8], link: r[9]
  }));
}

/* ---------- Upload ---------- */

function kirimLegger(f) {
  // Validasi
  const nama = String(f.nama || '').trim();
  const nip = String(f.nip || '').trim();
  const wa = String(f.wa || '').trim();
  const email = String(f.email || '').trim();
  if (nama.length < 3) throw new Error('Nama guru wajib diisi.');
  if (!/^[0-9+\-\s]{8,16}$/.test(wa)) throw new Error('No. WhatsApp tidak valid.');
  if (!/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(email)) throw new Error('Email tidak valid.');
  if (ANGKATAN.indexOf(f.angkatan) < 0 || (MAPEL[f.angkatan] || []).indexOf(f.mapel) < 0)
    throw new Error('Mata pelajaran tidak valid.');
  const semua = daftarKelas_().filter(k => k.angkatan === f.angkatan).map(k => k.nama);
  const kelas = (f.kelas || []).filter(k => semua.indexOf(k) >= 0);
  if (!kelas.length) throw new Error('Pilih minimal satu kelas yang diampu.');
  if (!f.base64 || !f.fileName) throw new Error('Berkas belum dipilih.');
  if (!/\.(xlsx|xls|ods|csv|pdf)$/i.test(f.fileName)) throw new Error('Format berkas harus xlsx, xls, ods, csv, atau pdf.');

  const bytes = Utilities.base64Decode(f.base64);
  if (bytes.length > MAKS_MB * 1024 * 1024) throw new Error('Ukuran berkas maksimal ' + MAKS_MB + ' MB.');

  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    // Simpan ke Drive: Legger Nilai / Kelas X / Mapel
    const folder = subFolder_(subFolder_(getRootFolder_(), 'Kelas ' + f.angkatan), bersih_(f.mapel));
    const ext = f.fileName.substring(f.fileName.lastIndexOf('.'));
    const namaFile = bersih_(f.angkatan + ' - ' + f.mapel + ' - ' + nama + ' - ' +
      Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyMMdd-HHmmss')) + ext;
    const blob = Utilities.newBlob(bytes, f.mimeType || 'application/octet-stream', namaFile);
    const file = folder.createFile(blob);
    const link = file.getUrl();

    // Simpan ke Spreadsheet (perbarui jika kelas+mapel sudah pernah dikirim)
    const sh = getSheet_();
    const n = sh.getLastRow() - 1;
    const data = n > 0 ? sh.getRange(2, 1, n, HEADER.length).getValues() : [];
    const now = new Date();
    let baru = 0, diperbarui = 0;
    kelas.forEach(k => {
      const baris = [now, nama, nip, wa, email, f.angkatan, f.mapel, k, namaFile, link, file.getId()];
      let idx = -1;
      for (let i = 0; i < data.length; i++) {
        if (data[i][5] === f.angkatan && data[i][6] === f.mapel && data[i][7] === k) { idx = i; break; }
      }
      if (idx >= 0) { sh.getRange(idx + 2, 1, 1, HEADER.length).setValues([baris]); diperbarui++; }
      else { sh.appendRow(baris); baru++; }
    });
    return { ok: true, baru: baru, diperbarui: diperbarui, link: link };
  } finally {
    lock.releaseLock();
  }
}
