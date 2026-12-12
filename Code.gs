/**
 * 25. Koreksi LJK by Ilyas - SMPN 1 GONDANG (versi banyak guru)
 * Powered by Ilyas Auliya Alqarany Spensago @2026
 *
 * Tiap guru masuk dengan nama + PIN. Data tiap guru disimpan terpisah di Spreadsheet:
 *   Guru           : daftar akun (PIN disimpan sebagai hash), tersembunyi
 *   _DB_<id>       : data aplikasi guru, tersembunyi
 *   Rekap <nama>   : rekap nilai guru
 *   Semua Rekap    : gabungan rekap semua guru (untuk kepala sekolah/admin)
 */
const SS_ID = '';        // ID Spreadsheet; kosongkan jika skrip dibuat dari Spreadsheet (Ekstensi > Apps Script)
const KODE_AWAL = '';    // WAJIB diisi (bebas, mis. 'gondang2026') sebelum membuat akun admin pertama
const SEKOLAH = { sekolah: 'SMPN 1 GONDANG', tp: '2026/2027', sem: 'Ganjil', kepsek: 'SUBA’I, S.Pd.', nipK: '196812071997031003' };
const CHUNK = 40000;

function doGet() {
  return HtmlService.createHtmlOutputFromFile('index')
    .setTitle('25. Koreksi LJK by Ilyas')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, viewport-fit=cover')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/* ---------- API untuk aplikasi PWA (POST, teks JSON) ---------- */
function doPost(e) {
  let r;
  try {
    const q = JSON.parse(e.postData.contents);
    if (q.aksi === 'daftar') r = { ok: 1, data: status() };
    else if (q.aksi === 'masuk') r = { ok: 1, data: masuk(q.id, q.pin) };
    else if (q.aksi === 'simpan') r = { ok: 1, data: simpanState(q.token, q.json, q.rows, q.meta) };
    else if (q.aksi === 'muat') r = { ok: 1, data: muatState(q.token) };
    else if (q.aksi === 'siswa_info') r = { ok: 1, data: siswaInfo(q.token) };
    else if (q.aksi === 'siswa_muat') r = { ok: 1, data: siswaMuat(q.token) };
    else if (q.aksi === 'siswa_simpan') r = { ok: 1, data: siswaSimpan(q.token, q.p[0]) };
    else if (q.aksi === 'guru_direktori') r = { ok: 1, data: direktoriGuru(q.token) };
    else if (q.aksi === 'guru_simpan') r = { ok: 1, data: simpanGuru(q.token, q.p[0]) };
    else if (q.aksi === 'guru_hapus') r = { ok: 1, data: hapusGuru(q.token, q.p[0]) };
    else if (q.aksi === 'guru_impor') r = { ok: 1, data: imporGuru(q.token, q.p[0]) };
    else if (q.aksi === 'foto_simpan') r = { ok: 1, data: simpanFoto(q.token, q.p[0], q.p[1], q.p[2]) };
    else if (q.aksi === 'foto_ambil') r = { ok: 1, data: ambilFoto(q.token, q.p[0]) };
    else if (q.aksi === 'foto_hapus') r = { ok: 1, data: hapusFoto(q.token, q.p[0]) };
    else throw new Error('Aksi tidak dikenal.');
  } catch (err) { r = { ok: 0, err: String(err && err.message || err) }; }
  return ContentService.createTextOutput(JSON.stringify(r)).setMimeType(ContentService.MimeType.JSON);
}

/* ---------- util ---------- */
function ss_() {
  const id = SS_ID || PropertiesService.getScriptProperties().getProperty('SS_ID');
  const s = id ? SpreadsheetApp.openById(id) : SpreadsheetApp.getActiveSpreadsheet();
  if (!s) throw new Error('Spreadsheet belum diatur. Isi SS_ID di Code.gs.');
  return s;
}
function sheet_(name) { const s = ss_(); return s.getSheetByName(name) || s.insertSheet(name); }
function san_(v) { return typeof v === 'string' && /^[=+\-@]/.test(v) ? "'" + v : v; }
function hash_(salt, pin) {
  return Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, salt + ':' + pin)
    .map(function (b) { return ('0' + (b & 0xff).toString(16)).slice(-2); }).join('');
}
function cekPin_(pin) { if (!/^\d{6,8}$/.test(String(pin))) throw new Error('PIN harus 6 sampai 8 angka.'); }

/* ---------- akun guru ---------- */
const GHEAD = ['id', 'nama', 'nip', 'salt', 'hash', 'role', 'aktif', 'mapel', 'kelas', 'wali', 'jabatan'];
function guruSheet_() {
  const sh = sheet_('Guru');
  if (sh.getLastRow() < 1) {
    sh.getRange(1, 1, 1, GHEAD.length).setValues([GHEAD]);
    try { sh.hideSheet(); } catch (e) {}
  } else if (String(sh.getRange(1, 11, 1, 1).getValues()[0][0]) !== 'jabatan') {
    sh.getRange(1, 1, 1, GHEAD.length).setValues([GHEAD]);
  }
  return sh;
}
function semua_() {
  const sh = guruSheet_();
  const n = sh.getLastRow() - 1;
  if (n < 1) return [];
  return sh.getRange(2, 1, n, GHEAD.length).getValues().map(function (r, i) {
    return {
      row: i + 2, id: String(r[0]), nama: String(r[1]), nip: String(r[2]), salt: String(r[3]), hash: String(r[4]),
      role: String(r[5]), aktif: String(r[6]) !== 'tidak',
      mapel: String(r[7] || '').split('|').filter(Boolean), kelas: String(r[8] || '').split('|').filter(Boolean),
      wali: String(r[9] || ''), jabatan: String(r[10] || '')
    };
  });
}
function pub_(x) {
  return { id: x.id, nama: x.nama, nip: x.nip, role: x.role, aktif: x.aktif, mapel: x.mapel, kelas: x.kelas, wali: x.wali, jabatan: x.jabatan };
}
function cleanList_(a) {
  return (Array.isArray(a) ? a : []).map(function (v) { return String(v).replace(/\|/g, '').trim(); }).filter(Boolean);
}
function pinAcak_() {
  return String(parseInt(Utilities.getUuid().replace(/-/g, '').slice(0, 8), 16) % 900000 + 100000);
}
function tambah_(nama, nip, pin, role, ex) {
  nama = String(nama || '').trim();
  if (!nama) throw new Error('Nama guru wajib diisi.');
  cekPin_(pin);
  ex = ex || {};
  const sh = guruSheet_(), g = semua_();
  const id = 'g' + (g.reduce(function (m, x) { return Math.max(m, +x.id.slice(1) || 0); }, 0) + 1);
  const salt = Utilities.getUuid();
  sh.getRange(sh.getLastRow() + 1, 1, 1, GHEAD.length).setNumberFormat('@')
    .setValues([[id, nama, String(nip || '').trim(), salt, hash_(salt, String(pin)), role, 'ya',
      cleanList_(ex.mapel).join('|'), cleanList_(ex.kelas).join('|'), String(ex.wali || ''), String(ex.jabatan || '')]]);
  return id;
}
function auth_(token) {
  const id = CacheService.getScriptCache().get('t_' + token);
  const g = id && semua_().filter(function (x) { return x.id === id && x.aktif; })[0];
  if (!g) throw new Error('SESI habis. Masuk lagi.');
  return g;
}
function admin_(token) { const g = auth_(token); if (g.role !== 'admin') throw new Error('Hanya admin yang boleh.'); return g; }

function status() {
  const g = semua_();
  return { setup: g.length === 0, guru: g.filter(function (x) { return x.aktif; }).map(function (x) { return { id: x.id, nama: x.nama }; }) };
}
function daftarAwal(kode, nama, nip, pin) {
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    if (semua_().length) throw new Error('Akun sudah pernah dibuat.');
    if (!KODE_AWAL) throw new Error('Isi KODE_AWAL di Code.gs terlebih dahulu.');
    if (String(kode) !== KODE_AWAL) throw new Error('Kode awal salah.');
    return tambah_(nama, nip, pin, 'admin');
  } finally { lock.releaseLock(); }
}
function masuk(id, pin) {
  const c = CacheService.getScriptCache(), k = 'f_' + id, n = +c.get(k) || 0;
  if (n >= 5) throw new Error('Terlalu banyak percobaan. Coba lagi 30 menit lagi.');
  const g = semua_().filter(function (x) { return x.id === String(id) && x.aktif; })[0];
  if (!g || hash_(g.salt, String(pin)) !== g.hash) { c.put(k, String(n + 1), 1800); throw new Error('Guru atau PIN salah.'); }
  c.remove(k);
  const token = Utilities.getUuid();
  c.put('t_' + token, g.id, 21600);
  return { token: token, id: g.id, nama: g.nama, nip: g.nip, role: g.role, mapel: g.mapel, kelas: g.kelas, wali: g.wali, jabatan: g.jabatan, sek: SEKOLAH };
}
function gantiPin(token, lama, baru) {
  const g = auth_(token);
  if (hash_(g.salt, String(lama)) !== g.hash) throw new Error('PIN lama salah.');
  cekPin_(baru);
  const salt = Utilities.getUuid();
  guruSheet_().getRange(g.row, 4, 1, 2).setNumberFormat('@').setValues([[salt, hash_(salt, String(baru))]]);
  return true;
}
function direktoriGuru(token) { auth_(token); return semua_().map(pub_); }
function daftarGuru(token) { admin_(token); return semua_().map(pub_); }
function simpanGuru(token, o) {
  const a = admin_(token);
  o = o || {};
  const nama = String(o.nama || '').trim();
  if (!nama) throw new Error('Nama guru wajib diisi.');
  const role = ['guru', 'kepsek', 'admin'].indexOf(o.role) >= 0 ? o.role : 'guru';
  const mapel = cleanList_(o.mapel), kelas = cleanList_(o.kelas), wali = String(o.wali || ''), nip = String(o.nip || '').trim(), jab = String(o.jabatan || '');
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const g = semua_(), idc = String(o.id || '');
    if (wali) {
      const w = g.filter(function (x) { return x.aktif && x.wali === wali && x.id !== idc; })[0];
      if (w) throw new Error('Kelas ' + wali + ' sudah memiliki wali kelas: ' + w.nama.replace(/\.$/, '') + '.');
    }
    if (nip) {
      const d = g.filter(function (x) { return x.nip === nip && x.id !== idc; })[0];
      if (d) throw new Error('NIP sudah dipakai oleh ' + d.nama + '.');
    }
    const sh = guruSheet_();
    if (idc) {
      const t = g.filter(function (x) { return x.id === idc; })[0];
      if (!t) throw new Error('Guru tidak ditemukan.');
      if (t.id === a.id && role !== 'admin') throw new Error('Peran akun sendiri tidak bisa diturunkan.');
      if (t.role === 'admin' && role !== 'admin' && g.filter(function (x) { return x.role === 'admin' && x.aktif; }).length <= 1) throw new Error('Harus ada minimal satu admin.');
      sh.getRange(t.row, 2, 1, 2).setNumberFormat('@').setValues([[nama, nip]]);
      sh.getRange(t.row, 6, 1, 1).setValue(role);
      sh.getRange(t.row, 8, 1, 4).setNumberFormat('@').setValues([[mapel.join('|'), kelas.join('|'), wali, jab]]);
      if (o.pin) {
        cekPin_(o.pin);
        const salt = Utilities.getUuid();
        sh.getRange(t.row, 4, 1, 2).setNumberFormat('@').setValues([[salt, hash_(salt, String(o.pin))]]);
      }
      return { id: t.id, pin: '' };
    }
    let pin = String(o.pin || '').trim(), gen = false;
    if (!pin) { pin = pinAcak_(); gen = true; }
    const id = tambah_(nama, nip, pin, role, { mapel: mapel, kelas: kelas, wali: wali, jabatan: jab });
    return { id: id, pin: gen ? pin : '' };
  } finally { lock.releaseLock(); }
}
function hapusGuru(token, id) {
  const a = admin_(token);
  id = String(id || '');
  if (id === a.id) throw new Error('Akun sendiri tidak bisa dihapus.');
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const g = semua_(), t = g.filter(function (x) { return x.id === id; })[0];
    if (!t) throw new Error('Guru tidak ditemukan.');
    if (t.role === 'admin' && g.filter(function (x) { return x.role === 'admin' && x.aktif; }).length <= 1) throw new Error('Tidak bisa menghapus admin terakhir.');
    const sh = guruSheet_(), n = sh.getLastRow() - 1;
    const rows = sh.getRange(2, 1, n, GHEAD.length).getValues().filter(function (r) { return String(r[0]) !== id; });
    sh.clear();
    sh.getRange(1, 1, 1, GHEAD.length).setValues([GHEAD]);
    if (rows.length) sh.getRange(2, 1, rows.length, GHEAD.length).setNumberFormat('@').setValues(rows);
  } finally { lock.releaseLock(); }
  return true;
}
function imporGuru(token, rows) {
  const a = admin_(token);
  if (!Array.isArray(rows)) throw new Error('Data tidak valid.');
  if (rows.length > 300) throw new Error('Terlalu banyak baris (maksimal 300).');
  const lock = LockService.getScriptLock(); lock.waitLock(30000);
  const baru = []; let ubah = 0, lewat = 0;
  try {
    rows.forEach(function (o) {
      const nama = String((o && o.nama) || '').trim();
      if (!nama) { lewat++; return; }
      const nip = String(o.nip || '').trim(), g = semua_();
      let t = nip ? g.filter(function (x) { return x.nip === nip; })[0] : null;
      if (!t) t = g.filter(function (x) { return !nip && x.nama.toLowerCase() === nama.toLowerCase(); })[0];
      let wali = String(o.wali || '');
      if (wali && g.some(function (x) { return x.aktif && x.wali === wali && (!t || x.id !== t.id); })) wali = t ? t.wali : '';
      const mapel = cleanList_(o.mapel), kelas = cleanList_(o.kelas), jab = String(o.jabatan || '');
      const sh = guruSheet_();
      if (t) {
        sh.getRange(t.row, 2, 1, 2).setNumberFormat('@').setValues([[nama, nip || t.nip]]);
        sh.getRange(t.row, 8, 1, 4).setNumberFormat('@').setValues([[mapel.join('|'), kelas.join('|'), wali, jab || t.jabatan]]);
        if (o.role && t.id !== a.id && ['guru', 'kepsek', 'admin'].indexOf(o.role) >= 0 && (t.role !== 'admin' || o.role === 'admin' || g.filter(function (x) { return x.role === 'admin' && x.aktif; }).length > 1)) sh.getRange(t.row, 6, 1, 1).setValue(o.role);
        ubah++;
      } else {
        const pin = pinAcak_();
        tambah_(nama, nip, pin, ['guru', 'kepsek'].indexOf(o.role) >= 0 ? o.role : 'guru', { mapel: mapel, kelas: kelas, wali: wali, jabatan: jab });
        baru.push({ nama: nama, pin: pin });
      }
    });
  } finally { lock.releaseLock(); }
  return { baru: baru, ubah: ubah, lewat: lewat };
}
function tambahGuru(token, nama, nip, pin) { admin_(token); const l = LockService.getScriptLock(); l.waitLock(20000); try { return tambah_(nama, nip, pin, 'guru'); } finally { l.releaseLock(); } }
function resetPin(token, id, pin) {
  admin_(token); cekPin_(pin);
  const g = semua_().filter(function (x) { return x.id === String(id); })[0];
  if (!g) throw new Error('Guru tidak ditemukan.');
  const salt = Utilities.getUuid();
  guruSheet_().getRange(g.row, 4, 1, 2).setNumberFormat('@').setValues([[salt, hash_(salt, String(pin))]]);
  return true;
}
function toggleAktif(token, id) {
  const a = admin_(token);
  if (String(id) === a.id) throw new Error('Akun sendiri tidak bisa dinonaktifkan.');
  const g = semua_().filter(function (x) { return x.id === String(id); })[0];
  if (!g) throw new Error('Guru tidak ditemukan.');
  guruSheet_().getRange(g.row, 7).setNumberFormat('@').setValue(g.aktif ? 'tidak' : 'ya');
  return !g.aktif;
}

/* ---------- data guru ---------- */
function simpanState(token, json, rows, meta) {
  const g = auth_(token);
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    meta = meta || {};
    const nm = 'Rekap ' + g.nama.replace(/[\[\]:*?\/\\]/g, '').slice(0, 40) + ' ' + g.id;
    const r = sheet_(nm); r.clear();
    const head = ['No', 'Nama', 'Kelas', 'Mapel', 'Paket', 'Tanggal', 'PG benar', 'Kompleks benar', 'B/S-R/TR benar', 'Isian', 'Nilai akhir', 'Ket.'];
    const data = (rows || []).map(function (x, i) { return [i + 1].concat(x.map(san_)); });
    r.getRange(1, 1).setValue(String(meta.sekolah || '').toUpperCase()).setFontWeight('bold');
    r.getRange(2, 1).setValue('Rekap Hasil Koreksi LJK - ASAS ' + (meta.sem || '') + ' ' + (meta.tp || '') + ' - ' + g.nama);
    r.getRange(4, 1, 1, head.length).setValues([head]).setFontWeight('bold').setBackground('#0b8fd6').setFontColor('#ffffff');
    if (data.length) r.getRange(5, 1, data.length, head.length).setValues(data);
    const t = 5 + data.length + 2;
    r.getRange(t, 2).setValue('Mengetahui, Kepala Sekolah'); r.getRange(t, 8).setValue('Guru Mata Pelajaran');
    r.getRange(t + 4, 2).setValue(meta.kepsek || ''); r.getRange(t + 4, 8).setValue(meta.guru || g.nama);
    r.getRange(t + 5, 2).setValue('NIP. ' + (meta.nipK || '')); r.getRange(t + 5, 8).setValue('NIP. ' + (meta.nipG || g.nip));
    r.getRange(t + 7, 1).setValue('Powered by Ilyas Auliya Alqarany Spensago @2026');
    r.setFrozenRows(4);

    const m = sheet_('Semua Rekap');
    const H = ['Guru', 'No', 'Nama', 'Kelas', 'Mapel', 'Paket', 'Tanggal', 'PG benar', 'Kompleks benar', 'B/S-R/TR benar', 'Isian', 'Nilai akhir', 'Ket.', 'ID Guru'];
    const lama = m.getLastRow() > 1 ? m.getRange(2, 1, m.getLastRow() - 1, 14).getValues().filter(function (x) { return String(x[13]) !== g.id; }) : [];
    const milik = (rows || []).map(function (x, i) { return [g.nama, i + 1].concat(x.map(san_), [g.id]); });
    const all = lama.concat(milik);
    m.clear();
    m.getRange(1, 1, 1, 14).setValues([H]).setFontWeight('bold').setBackground('#0b8fd6').setFontColor('#ffffff');
    if (all.length) m.getRange(2, 1, all.length, 14).setValues(all);
    m.setFrozenRows(1);

    const db = sheet_('_DB_' + g.id); db.clear();
    const parts = [];
    for (let i = 0; i < json.length; i += CHUNK) parts.push([json.substr(i, CHUNK)]);
    db.getRange(1, 1, parts.length, 1).setNumberFormat('@').setValues(parts);
    try { db.hideSheet(); } catch (e) {}
  } finally { lock.releaseLock(); }
  return true;
}
function muatState(token) {
  const g = auth_(token);
  const db = ss_().getSheetByName('_DB_' + g.id);
  if (!db || db.getLastRow() < 1) return '';
  return db.getRange(1, 1, db.getLastRow(), 1).getValues().map(function (r) { return r[0]; }).join('');
}

/* ---------- foto bukti LJK (Google Drive) ---------- */
function folderFoto_(g) {
  const nmRoot = 'Foto LJK ' + SEKOLAH.sekolah;
  const it = DriveApp.getFoldersByName(nmRoot);
  const root = it.hasNext() ? it.next() : DriveApp.createFolder(nmRoot);
  const nm = g.nama.replace(/[\/\\]/g, '') + ' ' + g.id;
  const sub = root.getFoldersByName(nm);
  return sub.hasNext() ? sub.next() : root.createFolder(nm);
}
function simpanFoto(token, nama, mapel, dataUrl) {
  const g = auth_(token);
  const m = String(dataUrl).match(/^data:image\/jpeg;base64,(.+)$/);
  if (!m) throw new Error('Format foto tidak dikenal.');
  const bytes = Utilities.base64Decode(m[1]);
  if (bytes.length > 3 * 1024 * 1024) throw new Error('Foto terlalu besar.');
  const stamp = Utilities.formatDate(new Date(), 'Asia/Jakarta', 'yyyyMMdd-HHmmss');
  const nmFile = (String(mapel) + ' - ' + String(nama) + ' - ' + stamp + '.jpg').replace(/[\/\\]/g, '-');
  const f = folderFoto_(g).createFile(Utilities.newBlob(bytes, 'image/jpeg', nmFile));
  f.setDescription('guru:' + g.id);
  return f.getId();
}
function ambilFoto(token, id) {
  const g = auth_(token);
  const f = DriveApp.getFileById(id);
  if (f.getDescription() !== 'guru:' + g.id) throw new Error('Foto tidak ditemukan.');
  return 'data:image/jpeg;base64,' + Utilities.base64Encode(f.getBlob().getBytes());
}
function hapusFoto(token, id) {
  const g = auth_(token);
  const f = DriveApp.getFileById(id);
  if (f.getDescription() === 'guru:' + g.id) f.setTrashed(true);
  return true;
}

/* ---------- daftar siswa sekolah (bersama semua guru) ---------- */
function siswaSheet_() {
  const sh = sheet_('Siswa');
  if (sh.getLastRow() < 1) sh.getRange(1, 1, 1, 8).setValues([['id', 'no', 'nis', 'nisn', 'nama', 'jk', 'kelas', 'nopes']]);
  return sh;
}
function siswaSimpan(token, rows) {
  const g = admin_(token);
  if (!Array.isArray(rows)) throw new Error('Data siswa tidak valid.');
  if (rows.length > 5000) throw new Error('Terlalu banyak siswa (maksimal 5000).');
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const sh = siswaSheet_();
    sh.clear();
    sh.getRange(1, 1, 1, 8).setValues([['id', 'no', 'nis', 'nisn', 'nama', 'jk', 'kelas', 'nopes']]).setFontWeight('bold');
    if (rows.length) {
      const data = rows.map(function (r, i) {
        return [i + 1, r.no, r.nis, r.nisn, r.nama, r.jk, r.kelas, r.nopes].map(function (v) { return san_(String(v == null ? '' : v)); });
      });
      sh.getRange(2, 1, data.length, 8).setNumberFormat('@').setValues(data);
    }
    PropertiesService.getScriptProperties().setProperty('SISWA_META', JSON.stringify({ t: Date.now(), oleh: g.nama, n: rows.length }));
  } finally { lock.releaseLock(); }
  return rows.length;
}
function siswaMuat(token) {
  auth_(token);
  const sh = siswaSheet_(), n = sh.getLastRow() - 1;
  if (n < 1) return [];
  return sh.getRange(2, 1, n, 8).getValues().map(function (r) {
    return { no: String(r[1]), nis: String(r[2]), nisn: String(r[3]), nama: String(r[4]), jk: String(r[5]), kelas: String(r[6]), nopes: String(r[7]) };
  }).filter(function (x) { return x.nama; });
}
function siswaInfo(token) {
  auth_(token);
  const m = PropertiesService.getScriptProperties().getProperty('SISWA_META');
  const meta = m ? JSON.parse(m) : { t: 0, oleh: '' };
  const sh = siswaSheet_();
  meta.n = Math.max(0, sh.getLastRow() - 1);
  return meta;
}
