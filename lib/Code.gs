/**
 * ============================================================
 *  E-RAPOR PONDOK — PP Mardhotullah Al Islamy
 *  TAHAP 1 : FONDASI
 *    - Pembuatan sheet otomatis
 *    - Login & peran (Admin, Ustadz, Musyrif, Wali Kelas)
 *    - Pengaturan pondok, istilah, penilaian, cetak (default)
 *    - Tahun ajaran & semester
 *    - Tingkat & kelas (nama bebas, nama Arab, urutan naik/turun)
 *    - Mapel diniyah (berlaku per kelas, urutan naik/turun)
 *    - Pengguna
 *    - Data santri versi singkat
 *  TAHAP 2 : INPUT NILAI
 *    - Penugasan ustadz pengampu (mapel & tahfidz per kelas) dan musyrif per santri
 *    - Nilai diniyah (harian + ujian) dan capaian pembelajaran
 *    - Tahfidz (capaian juz + kelancaran, tajwid, makhraj)
 *    - Akhlak (predikat per aspek) & kehadiran asrama oleh musyrif
 *    - Kehadiran kelas, ekskul, catatan oleh wali kelas
 *    - Import data santri dari Excel (template dibuat di browser)
 *  TAHAP 3 : CETAK RAPOR
 *    - Data rapor per kelas & semester (cover, identitas, nilai) untuk pratinjau,
 *      cetak / simpan PDF dari browser, dan unduh Word
 *  TAHAP 4 : PENYEMPURNAAN
 *    - Identitas lengkap santri & pas foto (wali kelas), kelengkapan data, import Excel identitas
 *    - Kunci semester, salin capaian pembelajaran dari semester lain
 *    - Riwayat kelas per semester, kenaikan kelas, tinggal kelas, kelulusan (alumni)
 *  VERSI 4.2 : Tahfidz semester (target & capaian juz, ujian 3 aspek, nilai akhir),
 *              riwayat hafalan per juz sampai lulus, deskripsi capaian sesuai predikat A–E
 *  Platform : Google Apps Script + Google Sheets (runtime V8)
 * ============================================================
 */

const VERSI = '4.2 – Tahap 4';
const PERAN = ['Admin', 'Ustadz', 'Musyrif', 'Wali Kelas'];
const PASSWORD_AWAL = 'admin123';
const LAMA_SESI = 21600;   // 6 jam (detik)
const CACHE_DETIK = 600;   // data sheet disimpan di cache server 10 menit
const POTONG = 40000;      // panjang potongan cache (batas Google 100 KB per kunci)

/** Memori per eksekusi: sheet yang sudah dibaca tidak dibaca ulang dalam satu permintaan. */
const MEMO = {};
const MEMO_KEPALA = {};

/** Struktur sheet. Kolom dicari berdasarkan nama judul, bukan posisi. */
const SKEMA = {
  Config:      ['Kunci', 'Nilai', 'Keterangan'],
  Users:       ['ID', 'Username', 'Nama', 'Peran', 'PasswordHash', 'Salt', 'Aktif', 'Dibuat'],
  TahunAjaran: ['ID', 'TahunAjaran', 'Semester', 'Aktif', 'Terkunci', 'Dibuat'],
  Tingkat:     ['ID', 'Nama', 'NamaArab', 'Urutan'],
  Kelas:       ['ID', 'TingkatID', 'Nama', 'NamaArab', 'WaliKelasID', 'Urutan'],
  Mapel:       ['ID', 'Nama', 'NamaArab', 'Jenis', 'Kitab', 'KelasIDs', 'Urutan'],
  Santri:      ['ID', 'NIS', 'Nama', 'JK', 'KelasID', 'Status', 'Dibuat', 'MusyrifID',
                'TempatLahir', 'TanggalLahir', 'AnakKe', 'Alamat', 'AsalSekolah', 'TanggalMasuk',
                'NamaAyah', 'PekerjaanAyah', 'NamaIbu', 'PekerjaanIbu', 'AlamatOrtu', 'HPOrtu',
                'NamaWali', 'PekerjaanWali', 'AlamatWali', 'HPWali', 'Foto', 'TahunLulus', 'NaikTA'],
  Penugasan:   ['ID', 'Jenis', 'MapelID', 'KelasID', 'UstadzID'],
  Nilai_Diniyah: ['ID', 'TAID', 'SantriID', 'MapelID', 'Harian', 'Ujian', 'Diubah', 'Oleh'],
  Capaian:       ['ID', 'TAID', 'KelasID', 'MapelID', 'Capaian', 'Diubah', 'Oleh'],
  Nilai_Tahfidz: ['ID', 'TAID', 'SantriID', 'Juz', 'Hafalan', 'Kelancaran', 'Tajwid', 'Makhraj', 'Diubah', 'Oleh', 'Target'],
  Target_Tahfidz: ['ID', 'TAID', 'KelasID', 'Target', 'Diubah', 'Oleh'],
  Hafalan_Juz:   ['ID', 'SantriID', 'Juz', 'Kelancaran', 'Makhraj', 'Tajwid', 'TAID', 'Diubah', 'Oleh'],
  Data_Musyrif:  ['ID', 'TAID', 'SantriID', 'Ibadah', 'Kedisiplinan', 'Kebersihan', 'Adab', 'Ketertiban', 'Sakit', 'Izin', 'Alpa', 'Diubah', 'Oleh'],
  Data_Wali:     ['ID', 'TAID', 'SantriID', 'Sakit', 'Izin', 'Alpa', 'Ekskul', 'Catatan', 'Diubah', 'Oleh'],
  Aset:          ['Kunci', 'Bagian', 'Data'],
  Foto:          ['SantriID', 'Bagian', 'Data'],
  Riwayat_Kelas: ['ID', 'TAID', 'SantriID', 'KelasID']
};

const PREDIKAT_DEFAULT = [
  { huruf: 'A', min: 90, ket: 'Mumtaz',       arab: 'ممتاز' },
  { huruf: 'B', min: 80, ket: 'Jayyid Jiddan', arab: 'جيد جدا' },
  { huruf: 'C', min: 70, ket: 'Jayyid',       arab: 'جيد' },
  { huruf: 'D', min: 0,  ket: 'Naqish',       arab: 'ناقص' }
];

const PREDIKAT_AKHLAK_DEFAULT = [
  { huruf: 'A', ket: 'Sangat Baik', arab: 'ممتاز' },
  { huruf: 'B', ket: 'Baik',        arab: 'جيد جدا' },
  { huruf: 'C', ket: 'Cukup',       arab: 'جيد' },
  { huruf: 'D', ket: 'Kurang',      arab: 'مقبول' }
];

/** Kalimat pembuka deskripsi capaian pembelajaran menurut predikat. */
const PEMBUKA_DEFAULT = {
  A: 'Sangat baik dalam', B: 'Baik dalam', C: 'Cukup dalam', D: 'Perlu bimbingan dalam', E: 'Sangat perlu bimbingan dalam'
};

const CONFIG_DEFAULT = [
  ['namaPondok',         'PP Mardhotullah Al Islamy', 'Nama pondok (Latin)'],
  ['namaPondokArab',     '',                          'Nama pondok (tulisan Arab)'],
  ['yayasan',            '',                          'Nama yayasan penaung'],
  ['alamat',             '',                          'Alamat lengkap pondok'],
  ['kota',               '',                          'Kota/tempat penandatanganan rapor'],
  ['mudir',              '',                          'Nama Mudir/Pengasuh'],
  ['jabatanMudir',       'Mudir',                     'Sebutan jabatan penandatangan'],
  ['logoUrl',            '',                          'Tautan gambar logo (opsional)'],
  ['istilahTingkat',     'Tingkat',                   'Sebutan tingkat (Latin)'],
  ['istilahTingkatArab', 'المرحلة',                   'Sebutan tingkat (Arab)'],
  ['istilahKelas',       'Kelas',                     'Sebutan kelas (Latin)'],
  ['istilahKelasArab',   'الفصل',                     'Sebutan kelas (Arab)'],
  ['kkm',                '70',                        'Kriteria ketuntasan minimal'],
  ['bobotHarian',        '40',                        'Bobot nilai harian (%)'],
  ['bobotUjian',         '60',                        'Bobot nilai ujian (%)'],
  ['predikat',           JSON.stringify(PREDIKAT_DEFAULT), 'Tabel predikat (JSON)'],
  ['predikatAkhlak',     JSON.stringify(PREDIKAT_AKHLAK_DEFAULT), 'Predikat akhlak (JSON)'],
  ['pembukaCapaian',     JSON.stringify(PEMBUKA_DEFAULT), 'Kalimat pembuka capaian per predikat (JSON)'],
  ['fontLatin',          'Times New Roman',           'Font Latin default rapor'],
  ['fontArab',           'Traditional Arabic',        'Font Arab default rapor'],
  ['ukuranKertas',       'A4',                        'A4 / F4 / Letter'],
  ['margin',             '2',                         'Margin kertas (cm)']
];
const KUNCI_CONFIG = CONFIG_DEFAULT.map(function (r) { return r[0]; });

/* ============================================================
 *  PINTU MASUK
 * ============================================================ */

function doGet() {
  siapkan_();
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('E-Rapor Pondok')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function onOpen() {
  SpreadsheetApp.getUi().createMenu('E-Rapor')
    .addItem('Siapkan / perbaiki sheet', 'setup')
    .addItem('Bersihkan cache data', 'bersihkanSemuaCache')
    .addToUi();
}

/** Bila sheet diedit langsung di Spreadsheet, cache sheet itu dibuang agar aplikasi memakai data terbaru. */
function onEdit(e) {
  try { bersihkanCache_(e.range.getSheet().getName()); } catch (err) { /* abaikan */ }
}

function bersihkanSemuaCache() {
  ss_().getSheets().forEach(function (sh) { bersihkanCache_(sh.getName()); });
  CacheService.getScriptCache().remove('siap_' + VERSI);
  try { ss_().toast('Cache dibersihkan.', 'E-Rapor', 4); } catch (e) {}
}

/** Jalankan sekali dari editor (atau menu E-Rapor) untuk membuat semua sheet. */
function setup() {
  CacheService.getScriptCache().remove('siap_' + VERSI);
  siapkan_();
  try {
    ss_().toast('Sheet siap. Login awal: admin / ' + PASSWORD_AWAL, 'E-Rapor', 8);
  } catch (e) { /* dijalankan dari editor tanpa tampilan sheet */ }
}

/** Info yang boleh dilihat sebelum login (judul halaman login). */
function infoAwal() {
  siapkan_();
  const c = configObj_();
  return { namaPondok: c.namaPondok, namaPondokArab: c.namaPondokArab, logoUrl: c.logoUrl, logo: ambilAset_('logo'), versi: VERSI };
}

function login(username, password) {
  try {
    siapkan_();
    const un = String(username || '').trim().toLowerCase();
    const u = baca_('Users').filter(function (x) { return x.Username.toLowerCase() === un; })[0];
    if (!u || u.Aktif !== 'Ya' || hash_(String(password || ''), u.Salt) !== u.PasswordHash) {
      throw galat_('Username atau password salah.');
    }
    const token = Utilities.getUuid();
    CacheService.getScriptCache().put('tok_' + token, JSON.stringify({ id: u.ID }), LAMA_SESI);
    return {
      ok: true,
      data: {
        token: token,
        wajibGanti: hash_(PASSWORD_AWAL, u.Salt) === u.PasswordHash
      }
    };
  } catch (e) {
    return { ok: false, pesan: e.message, kode: e.kode || '' };
  }
}

function logout(token) {
  if (token) CacheService.getScriptCache().remove('tok_' + token);
  return { ok: true };
}

/**
 * Satu pintu untuk semua aksi dari antarmuka.
 * admin: true  -> hanya untuk peran Admin
 * tulis: true  -> dijalankan di dalam kunci (aman bila banyak pengguna menyimpan bersamaan)
 */
const AKSI = {
  muat:          { f: function (d, u) { return state_(u); } },
  segarkan:      { f: function (d, u) { bersihkanSemuaCache(); return state_(u); } },
  gantiPassword: { tulis: true, f: gantiPassword_ },

  simpanConfig:  { admin: true, tulis: true, f: simpanConfig_ },
  simpanLogo:    { admin: true, tulis: true, f: function (d, u) { simpanAset_('logo', d.data); return state_(u); } },
  hapusLogo:     { admin: true, tulis: true, f: function (d, u) { simpanAset_('logo', ''); return state_(u); } },

  simpanTA:      { admin: true, tulis: true, f: simpanTA_ },
  aktifkanTA:    { admin: true, tulis: true, f: aktifkanTA_ },
  hapusTA:       { admin: true, tulis: true, f: hapusTA_ },

  simpanTingkat: { admin: true, tulis: true, f: simpanTingkat_ },
  hapusTingkat:  { admin: true, tulis: true, f: hapusTingkat_ },
  geserTingkat:  { admin: true, tulis: true, f: function (d, u) { geser_('Tingkat', d.ID, d.arah, null); return state_(u); } },

  simpanKelas:   { admin: true, tulis: true, f: simpanKelas_ },
  hapusKelas:    { admin: true, tulis: true, f: hapusKelas_ },
  geserKelas:    { admin: true, tulis: true, f: function (d, u) { geser_('Kelas', d.ID, d.arah, 'TingkatID'); return state_(u); } },

  simpanMapel:   { admin: true, tulis: true, f: simpanMapel_ },
  hapusMapel:    { admin: true, tulis: true, f: hapusMapel_ },
  geserMapel:    { admin: true, tulis: true, f: function (d, u) { geser_('Mapel', d.ID, d.arah, null); return state_(u); } },

  simpanUser:    { admin: true, tulis: true, f: simpanUser_ },
  hapusUser:     { admin: true, tulis: true, f: hapusUser_ },
  resetPassword: { admin: true, tulis: true, f: resetPassword_ },

  simpanSantri:  { admin: true, tulis: true, f: simpanSantri_ },
  hapusSantri:   { admin: true, tulis: true, f: hapusSantri_ },
  imporSantri:   { admin: true, tulis: true, f: imporSantri_ },

  simpanPenugasan: { admin: true, tulis: true, f: simpanPenugasan_ },
  simpanMusyrif:   { admin: true, tulis: true, f: simpanMusyrif_ },

  muatLembar:    { f: muatLembar_ },
  simpanIdentitas: { tulis: true, f: simpanIdentitas_ },
  imporIdentitas:  { tulis: true, f: imporIdentitas_ },
  ambilFoto:     { f: function (d, u) { bolehSantri_(u, cari_('Santri', d.ID)); return { data: ambilFoto_(d.ID) }; } },
  simpanFoto:    { tulis: true, f: simpanFoto_ },
  kunciTA:       { admin: true, tulis: true, f: kunciTA_ },
  salinCapaian:  { admin: true, tulis: true, f: salinCapaian_ },
  kenaikan:      { admin: true, tulis: true, f: kenaikan_ },
  dataRapor:     { f: dataRapor_ },
  simpanLembar:  { tulis: true, f: simpanLembar_ },
  simpanTargetTahfidz: { tulis: true, f: simpanTargetTahfidz_ }
};

function api(token, aksi, data) {
  try {
    const user = sesi_(token);
    const a = AKSI[aksi];
    if (!a) throw galat_('Aksi tidak dikenal: ' + aksi);
    if (a.admin && !punya_(user, 'Admin')) throw galat_('Akses ditolak. Fitur ini khusus Admin.');
    const jalan = function () { return a.f(data || {}, user); };
    return { ok: true, data: a.tulis ? denganKunci_(jalan) : jalan() };
  } catch (e) {
    return { ok: false, pesan: e.message, kode: e.kode || '' };
  }
}

/* ============================================================
 *  PENYIAPAN SHEET
 * ============================================================ */

function siapkan_() {
  // Pemeriksaan struktur cukup sekali per 6 jam
  const cache = CacheService.getScriptCache();
  if (cache.get('siap_' + VERSI)) return;
  const ss = ss_();
  Object.keys(SKEMA).forEach(function (nama) {
    const kolom = SKEMA[nama];
    let sh = ss.getSheetByName(nama);
    if (!sh) {
      sh = ss.insertSheet(nama);
      sh.getRange(1, 1, sh.getMaxRows(), kolom.length).setNumberFormat('@');
      sh.getRange(1, 1, 1, kolom.length).setValues([kolom])
        .setFontWeight('bold').setBackground('#0b1b3a').setFontColor('#ffffff');
      sh.setFrozenRows(1);
    } else {
      // Tambahkan kolom yang belum ada (untuk pembaruan versi berikutnya)
      const ada = sh.getLastColumn() ? kepala_(sh) : [];
      kolom.forEach(function (k) {
        if (ada.indexOf(k) < 0) {
          const c = ada.length + 1;
          sh.getRange(1, c, sh.getMaxRows(), 1).setNumberFormat('@');
          sh.getRange(1, c).setValue(k).setFontWeight('bold').setBackground('#0b1b3a').setFontColor('#ffffff');
          ada.push(k);
        }
      });
      bersihkanCache_(nama);
    }
  });

  // Hapus sheet kosong bawaan
  ['Sheet1', 'Lembar1', 'Lembar 1'].forEach(function (n) {
    const sh = ss.getSheetByName(n);
    if (sh && sh.getLastRow() === 0 && ss.getSheets().length > 1) ss.deleteSheet(sh);
  });

  // Isi config yang belum ada
  const cfg = baca_('Config');
  CONFIG_DEFAULT.forEach(function (r) {
    if (!cfg.some(function (x) { return x.Kunci === r[0]; })) {
      tambah_('Config', { Kunci: r[0], Nilai: r[1], Keterangan: r[2] });
    }
  });

  // Akun admin awal
  if (!baca_('Users').length) {
    const salt = uid_();
    tambah_('Users', {
      ID: uid_(), Username: 'admin', Nama: 'Administrator', Peran: 'Admin',
      PasswordHash: hash_(PASSWORD_AWAL, salt), Salt: salt, Aktif: 'Ya', Dibuat: sekarang_()
    });
  }

  // Tahun ajaran awal sesuai tanggal hari ini
  if (!baca_('TahunAjaran').length) {
    const now = new Date();
    const y = now.getFullYear();
    const ganjil = now.getMonth() >= 6; // Juli–Desember
    const ta = ganjil ? (y + '/' + (y + 1)) : ((y - 1) + '/' + y);
    tambah_('TahunAjaran', {
      ID: uid_(), TahunAjaran: ta, Semester: ganjil ? 'Ganjil' : 'Genap',
      Aktif: 'Ya', Terkunci: 'Tidak', Dibuat: sekarang_()
    });
  }
  cache.put('siap_' + VERSI, '1', LAMA_SESI);
}

/* ============================================================
 *  DATA UNTUK ANTARMUKA
 * ============================================================ */

function state_(u) {
  const admin = punya_(u, 'Admin');
  const urut = function (a, b) { return Number(a.Urutan || 0) - Number(b.Urutan || 0); };

  const tingkat = baca_('Tingkat').sort(urut);
  const posT = {};
  tingkat.forEach(function (t, i) { posT[t.ID] = i; });
  const pos = function (id) { return posT.hasOwnProperty(id) ? posT[id] : 999; };
  const kelas = baca_('Kelas').sort(function (a, b) { return (pos(a.TingkatID) - pos(b.TingkatID)) || urut(a, b); });

  const mapel = baca_('Mapel').sort(urut).map(function (m) {
    m.KelasIDs = m.KelasIDs ? String(m.KelasIDs).split(',').map(function (s) { return s.trim(); }).filter(String) : [];
    return m;
  });

  const users = baca_('Users').map(function (x) {
    return { ID: x.ID, Nama: x.Nama, Username: admin ? x.Username : '', Peran: daftarPeran_(x.Peran), Aktif: x.Aktif };
  });

  const ta = baca_('TahunAjaran').sort(function (a, b) {
    if (a.TahunAjaran !== b.TahunAjaran) return a.TahunAjaran < b.TahunAjaran ? 1 : -1;
    return (b.Semester === 'Genap') - (a.Semester === 'Genap');
  });

  return bersih_({
    versi: VERSI,
    user: { ID: u.ID, Nama: u.Nama, Username: u.Username, Peran: daftarPeran_(u.Peran) },
    config: Object.assign(configObj_(), { logo: ambilAset_('logo') }),
    ta: ta,
    taAktif: ta.filter(function (x) { return x.Aktif === 'Ya'; })[0] || null,
    tingkat: tingkat,
    kelas: kelas,
    mapel: mapel,
    users: users,
    santri: baca_('Santri'),
    penugasan: baca_('Penugasan'),
    progres: ta.length ? progres_(ta.filter(function (x) { return x.Aktif === 'Ya'; })[0]) : {}
  });
}

/* ============================================================
 *  AKUN
 * ============================================================ */

function gantiPassword_(d, u) {
  if (hash_(String(d.lama || ''), u.Salt) !== u.PasswordHash) throw galat_('Password lama salah.');
  const baru = String(d.baru || '');
  if (baru.length < 6) throw galat_('Password baru minimal 6 karakter.');
  if (baru === PASSWORD_AWAL) throw galat_('Gunakan password selain password awal.');
  const r = cari_('Users', u.ID);
  r.Salt = uid_();
  r.PasswordHash = hash_(baru, r.Salt);
  ubah_('Users', r);
  return state_(u);
}

/* ============================================================
 *  PENGATURAN
 * ============================================================ */

function simpanConfig_(d, u) {
  if ('bobotHarian' in d || 'bobotUjian' in d) {
    const bh = Number(d.bobotHarian), bu = Number(d.bobotUjian);
    if (!(bh >= 0 && bu >= 0 && bh + bu === 100)) throw galat_('Bobot harian + ujian harus berjumlah 100.');
  }
  if ('kkm' in d) {
    const k = Number(d.kkm);
    if (String(d.kkm).trim() === '' || !(k >= 0 && k <= 100)) throw galat_('KKM harus angka 0–100.');
  }
  if ('margin' in d) {
    const m = Number(d.margin);
    if (!(m >= 0.5 && m <= 5)) throw galat_('Margin harus antara 0,5 dan 5 cm.');
  }
  if ('predikat' in d) d.predikat = JSON.stringify(cekPredikat_(d.predikat));
  if ('predikatAkhlak' in d) d.predikatAkhlak = JSON.stringify(cekPredikatAkhlak_(d.predikatAkhlak));
  if ('pembukaCapaian' in d) {
    const pb = d.pembukaCapaian, o = {};
    if (!pb || typeof pb !== 'object') throw galat_('Kalimat pembuka capaian tidak valid.');
    Object.keys(pb).forEach(function (h) {
      const t = String(pb[h] || '').trim();
      if (t.length > 100) throw galat_('Kalimat pembuka predikat ' + h + ' maksimal 100 karakter.');
      if (t) o[String(h).trim().toUpperCase()] = t;
    });
    d.pembukaCapaian = JSON.stringify(o);
  }

  const rows = baca_('Config');
  Object.keys(d).forEach(function (k) {
    if (KUNCI_CONFIG.indexOf(k) < 0) return;
    const val = String(d[k] == null ? '' : d[k]).trim();
    const r = rows.filter(function (x) { return x.Kunci === k; })[0];
    if (r) { r.Nilai = val; ubah_('Config', r); }
    else tambah_('Config', { Kunci: k, Nilai: val, Keterangan: '' });
  });
  return state_(u);
}

function cekPredikatAkhlak_(list) {
  if (!Array.isArray(list) || !list.length) throw galat_('Predikat akhlak tidak boleh kosong.');
  const hasil = list.map(function (p) {
    const h = String(p.huruf || '').trim().toUpperCase();
    if (!h) throw galat_('Huruf predikat akhlak wajib diisi.');
    return { huruf: h, ket: String(p.ket || '').trim(), arab: String(p.arab || '').trim() };
  });
  const hs = hasil.map(function (p) { return p.huruf; });
  if (hs.some(function (h, i) { return hs.indexOf(h) !== i; })) throw galat_('Huruf predikat akhlak tidak boleh kembar.');
  return hasil;
}

function cekPredikat_(list) {
  if (!Array.isArray(list) || !list.length) throw galat_('Tabel predikat tidak boleh kosong.');
  const hasil = list.map(function (p) {
    const huruf = String(p.huruf || '').trim();
    const min = Number(p.min);
    if (!huruf) throw galat_('Huruf predikat wajib diisi.');
    if (String(p.min).trim() === '' || !(min >= 0 && min <= 100)) throw galat_('Nilai minimal predikat ' + huruf + ' harus 0–100.');
    return { huruf: huruf, min: min, ket: String(p.ket || '').trim(), arab: String(p.arab || '').trim() };
  }).sort(function (a, b) { return b.min - a.min; });
  const huruf = hasil.map(function (p) { return p.huruf.toUpperCase(); });
  if (huruf.some(function (h, i) { return huruf.indexOf(h) !== i; })) throw galat_('Huruf predikat tidak boleh kembar.');
  const mins = hasil.map(function (p) { return p.min; });
  if (mins.some(function (m, i) { return mins.indexOf(m) !== i; })) throw galat_('Nilai minimal predikat tidak boleh sama.');
  if (hasil[hasil.length - 1].min !== 0) throw galat_('Predikat terendah harus mulai dari 0.');
  return hasil;
}

/* ============================================================
 *  TAHUN AJARAN & SEMESTER
 * ============================================================ */

function simpanTA_(d, u) {
  const t = String(d.TahunAjaran || '').trim();
  const m = t.match(/^(\d{4})\/(\d{4})$/);
  if (!m || Number(m[2]) !== Number(m[1]) + 1) throw galat_('Format tahun ajaran harus seperti 2026/2027.');
  if (['Ganjil', 'Genap'].indexOf(d.Semester) < 0) throw galat_('Pilih semester Ganjil atau Genap.');
  const rows = baca_('TahunAjaran');
  if (rows.some(function (r) { return r.TahunAjaran === t && r.Semester === d.Semester; })) {
    throw galat_('Tahun ajaran ' + t + ' semester ' + d.Semester + ' sudah ada.');
  }
  tambah_('TahunAjaran', {
    ID: uid_(), TahunAjaran: t, Semester: d.Semester,
    Aktif: rows.length ? 'Tidak' : 'Ya', Terkunci: 'Tidak', Dibuat: sekarang_()
  });
  return state_(u);
}

function aktifkanTA_(d, u) {
  const rows = baca_('TahunAjaran');
  if (!rows.some(function (r) { return r.ID === d.ID; })) throw galat_('Data tidak ditemukan.');
  // Rekam susunan kelas semester yang ditinggalkan (bila belum terekam)
  rows.forEach(function (r) { if (r.Aktif === 'Ya' && r.ID !== d.ID) rekamKelas_(r.ID); });
  rows.forEach(function (r) {
    const v = r.ID === d.ID ? 'Ya' : 'Tidak';
    if (r.Aktif !== v) { r.Aktif = v; ubah_('TahunAjaran', r); }
  });
  return state_(u);
}

function hapusTA_(d, u) {
  const r = cari_('TahunAjaran', d.ID);
  if (r.Aktif === 'Ya') throw galat_('Tahun ajaran yang sedang aktif tidak dapat dihapus. Aktifkan yang lain dulu.');
  const pakai = ['Nilai_Diniyah', 'Nilai_Tahfidz', 'Data_Musyrif', 'Data_Wali', 'Hafalan_Juz'].reduce(function (n, sh) { return n + hitungPemakaian_(sh, 'TAID', d.ID); }, 0);
  if (pakai > 0 && !d.paksa) throw galat_('Semester ini sudah memiliki ' + pakai + ' data penilaian. Jika dihapus, rapornya tidak bisa dicetak lagi.', 'KONFIRMASI');
  hapusBanyak_('Riwayat_Kelas', baca_('Riwayat_Kelas').filter(function (x) { return x.TAID === d.ID; }));
  hapus_('TahunAjaran', r._row);
  return state_(u);
}

/* ============================================================
 *  TINGKAT & KELAS
 * ============================================================ */

function simpanTingkat_(d, u) {
  const ist = configObj_().istilahTingkat || 'Tingkat';
  const nama = wajib_(d.Nama, 'Nama ' + ist);
  const rows = baca_('Tingkat');
  if (rows.some(function (r) { return r.ID !== d.ID && r.Nama.toLowerCase() === nama.toLowerCase(); })) {
    throw galat_('Nama ' + ist + ' "' + nama + '" sudah dipakai.');
  }
  if (d.ID) {
    const r = cari_('Tingkat', d.ID, rows);
    r.Nama = nama; r.NamaArab = teks_(d.NamaArab);
    ubah_('Tingkat', r);
  } else {
    tambah_('Tingkat', { ID: uid_(), Nama: nama, NamaArab: teks_(d.NamaArab), Urutan: maxUrut_(rows) + 1 });
  }
  return state_(u);
}

function hapusTingkat_(d, u) {
  const c = configObj_();
  const r = cari_('Tingkat', d.ID);
  const n = baca_('Kelas').filter(function (k) { return k.TingkatID === d.ID; }).length;
  if (n) throw galat_('Masih ada ' + n + ' ' + (c.istilahKelas || 'kelas') + ' di ' + r.Nama + '. Pindahkan atau hapus dulu.');
  hapus_('Tingkat', r._row);
  return state_(u);
}

function simpanKelas_(d, u) {
  const c = configObj_();
  const ist = c.istilahKelas || 'Kelas';
  const nama = wajib_(d.Nama, 'Nama ' + ist);
  const tid = wajib_(d.TingkatID, c.istilahTingkat || 'Tingkat');
  if (!baca_('Tingkat').some(function (t) { return t.ID === tid; })) throw galat_((c.istilahTingkat || 'Tingkat') + ' tidak ditemukan.');
  const wali = teks_(d.WaliKelasID);
  if (wali) {
    const w = baca_('Users').filter(function (x) { return x.ID === wali; })[0];
    if (!w || daftarPeran_(w.Peran).indexOf('Wali Kelas') < 0) throw galat_('Wali kelas harus pengguna yang memiliki peran Wali Kelas.');
  }
  const rows = baca_('Kelas');
  if (rows.some(function (r) { return r.ID !== d.ID && r.Nama.toLowerCase() === nama.toLowerCase(); })) {
    throw galat_('Nama ' + ist + ' "' + nama + '" sudah dipakai.');
  }
  const grup = function (t) { return rows.filter(function (x) { return x.TingkatID === t && x.ID !== d.ID; }); };
  if (d.ID) {
    const r = cari_('Kelas', d.ID, rows);
    if (r.TingkatID !== tid) r.Urutan = maxUrut_(grup(tid)) + 1;
    r.TingkatID = tid; r.Nama = nama; r.NamaArab = teks_(d.NamaArab); r.WaliKelasID = wali;
    ubah_('Kelas', r);
  } else {
    tambah_('Kelas', {
      ID: uid_(), TingkatID: tid, Nama: nama, NamaArab: teks_(d.NamaArab),
      WaliKelasID: wali, Urutan: maxUrut_(grup(tid)) + 1
    });
  }
  return state_(u);
}

function hapusKelas_(d, u) {
  const c = configObj_();
  const r = cari_('Kelas', d.ID);
  const n = baca_('Santri').filter(function (s) { return s.KelasID === d.ID; }).length;
  if (n) throw galat_('Masih ada ' + n + ' santri di ' + (c.istilahKelas || 'kelas') + ' ' + r.Nama + '. Pindahkan santri dulu.');
  // Lepaskan kelas ini dari daftar berlaku mapel
  baca_('Mapel').forEach(function (m) {
    const ids = String(m.KelasIDs || '').split(',').filter(String);
    if (ids.indexOf(d.ID) >= 0) {
      m.KelasIDs = ids.filter(function (x) { return x !== d.ID; }).join(',');
      ubah_('Mapel', m);
    }
  });
  hapus_('Kelas', r._row);
  hapusBanyak_('Penugasan', baca_('Penugasan').filter(function (p) { return p.KelasID === d.ID; }));
  return state_(u);
}

/* ============================================================
 *  MAPEL
 * ============================================================ */

function simpanMapel_(d, u) {
  const nama = wajib_(d.Nama, 'Nama mapel');
  const semuaKelas = baca_('Kelas').map(function (k) { return k.ID; });
  const kelasIDs = (Array.isArray(d.KelasIDs) ? d.KelasIDs : [])
    .map(String).filter(function (id, i, a) { return semuaKelas.indexOf(id) >= 0 && a.indexOf(id) === i; });
  const rows = baca_('Mapel');
  if (rows.some(function (r) { return r.ID !== d.ID && r.Nama.toLowerCase() === nama.toLowerCase(); })) {
    throw galat_('Mapel "' + nama + '" sudah ada.');
  }
  const isi = {
    Nama: nama, NamaArab: teks_(d.NamaArab), Jenis: teks_(d.Jenis),
    Kitab: teks_(d.Kitab), KelasIDs: kelasIDs.join(',')
  };
  if (d.ID) {
    const r = cari_('Mapel', d.ID, rows);
    Object.keys(isi).forEach(function (k) { r[k] = isi[k]; });
    ubah_('Mapel', r);
    // Penugasan di kelas yang tidak lagi dicentang ikut dilepas
    hapusBanyak_('Penugasan', baca_('Penugasan').filter(function (p) {
      return p.MapelID === d.ID && kelasIDs.indexOf(p.KelasID) < 0;
    }));
  } else {
    isi.ID = uid_();
    isi.Urutan = maxUrut_(rows) + 1;
    tambah_('Mapel', isi);
  }
  return state_(u);
}

function hapusMapel_(d, u) {
  const r = cari_('Mapel', d.ID);
  const pakai = hitungPemakaian_('Nilai_Diniyah', 'MapelID', d.ID);
  if (pakai > 0 && !d.paksa) {
    throw galat_('Mapel "' + r.Nama + '" sudah memiliki ' + pakai + ' data nilai. Jika dihapus, nilai tersebut tidak akan tampil di rapor.', 'KONFIRMASI');
  }
  hapus_('Mapel', r._row);
  hapusBanyak_('Penugasan', baca_('Penugasan').filter(function (p) { return p.MapelID === d.ID; }));
  return state_(u);
}

/** Dipakai mulai Tahap 2 (sheet nilai). Aman bila sheet belum ada. */
function hitungPemakaian_(namaSheet, kolom, id) {
  const sh = ss_().getSheetByName(namaSheet);
  if (!sh || sh.getLastRow() < 2) return 0;
  return baca_(namaSheet).filter(function (r) { return r[kolom] === id; }).length;
}

/* ============================================================
 *  PENGGUNA
 * ============================================================ */

function simpanUser_(d, u) {
  const nama = wajib_(d.Nama, 'Nama');
  const username = wajib_(d.Username, 'Username').toLowerCase();
  if (!/^[a-z0-9._]{3,30}$/.test(username)) {
    throw galat_('Username 3–30 karakter, hanya huruf kecil, angka, titik, atau garis bawah (tanpa spasi).');
  }
  const peran = (Array.isArray(d.Peran) ? d.Peran : []).filter(function (p, i, a) { return PERAN.indexOf(p) >= 0 && a.indexOf(p) === i; });
  if (!peran.length) throw galat_('Pilih minimal satu peran.');
  const aktif = d.Aktif === 'Tidak' ? 'Tidak' : 'Ya';
  const rows = baca_('Users');
  if (rows.some(function (r) { return r.ID !== d.ID && r.Username.toLowerCase() === username; })) {
    throw galat_('Username "' + username + '" sudah dipakai.');
  }
  if (d.ID) {
    const r = cari_('Users', d.ID, rows);
    if (r.ID === u.ID && (peran.indexOf('Admin') < 0 || aktif === 'Tidak')) {
      throw galat_('Anda tidak dapat mencabut peran Admin atau menonaktifkan akun Anda sendiri.');
    }
    r.Nama = nama; r.Username = username; r.Peran = peran.join(', '); r.Aktif = aktif;
    ubah_('Users', r);
    if (peran.indexOf('Wali Kelas') < 0) lepasWali_(r.ID);
    if (peran.indexOf('Ustadz') < 0) lepasPenugasan_(r.ID);
    if (peran.indexOf('Musyrif') < 0) lepasMusyrif_(r.ID);
  } else {
    const pw = String(d.Password || '');
    if (pw.length < 6) throw galat_('Password minimal 6 karakter.');
    const salt = uid_();
    tambah_('Users', {
      ID: uid_(), Username: username, Nama: nama, Peran: peran.join(', '),
      PasswordHash: hash_(pw, salt), Salt: salt, Aktif: aktif, Dibuat: sekarang_()
    });
  }
  return state_(u);
}

function hapusUser_(d, u) {
  if (d.ID === u.ID) throw galat_('Anda tidak dapat menghapus akun Anda sendiri.');
  const r = cari_('Users', d.ID);
  lepasWali_(r.ID);
  lepasPenugasan_(r.ID);
  lepasMusyrif_(r.ID);
  hapus_('Users', cari_('Users', d.ID)._row);
  return state_(u);
}

function resetPassword_(d, u) {
  const pw = String(d.Password || '');
  if (pw.length < 6) throw galat_('Password minimal 6 karakter.');
  const r = cari_('Users', d.ID);
  r.Salt = uid_();
  r.PasswordHash = hash_(pw, r.Salt);
  ubah_('Users', r);
  return state_(u);
}

function lepasWali_(userID) {
  baca_('Kelas').forEach(function (k) {
    if (k.WaliKelasID === userID) { k.WaliKelasID = ''; ubah_('Kelas', k); }
  });
}

/* ============================================================
 *  SANTRI (VERSI SINGKAT)
 * ============================================================ */

function simpanSantri_(d, u) {
  const nama = wajib_(d.Nama, 'Nama santri');
  const nis = teks_(d.NIS);
  if (['L', 'P'].indexOf(d.JK) < 0) throw galat_('Pilih jenis kelamin.');
  const kelasID = teks_(d.KelasID);
  if (kelasID && !baca_('Kelas').some(function (k) { return k.ID === kelasID; })) throw galat_('Kelas tidak ditemukan.');
  const status = ['Aktif', 'Alumni', 'Keluar'].indexOf(d.Status) >= 0 ? d.Status : 'Aktif';
  const rows = baca_('Santri');
  const kembar = nis && rows.filter(function (r) { return r.ID !== d.ID && r.NIS === nis; })[0];
  if (kembar) throw galat_('NIS ' + nis + ' sudah dipakai oleh ' + kembar.Nama + '.');
  if (d.ID) {
    const r = cari_('Santri', d.ID, rows);
    r.NIS = nis; r.Nama = nama; r.JK = d.JK; r.KelasID = kelasID; r.Status = status;
    ubah_('Santri', r);
  } else {
    tambah_('Santri', { ID: uid_(), NIS: nis, Nama: nama, JK: d.JK, KelasID: kelasID, Status: status, Dibuat: sekarang_() });
  }
  return state_(u);
}

function hapusSantri_(d, u) {
  const r = cari_('Santri', d.ID);
  const pakai = ['Nilai_Diniyah', 'Nilai_Tahfidz', 'Data_Musyrif', 'Data_Wali', 'Hafalan_Juz'].reduce(function (n, sh) {
    return n + hitungPemakaian_(sh, 'SantriID', d.ID);
  }, 0);
  if (pakai > 0 && !d.paksa) {
    throw galat_('Santri "' + r.Nama + '" sudah memiliki ' + pakai + ' data penilaian. Untuk santri yang keluar, sebaiknya ubah statusnya menjadi "Keluar". Tetap hapus?', 'KONFIRMASI');
  }
  hapus_('Santri', r._row);
  hapusBanyak_('Foto', baca_('Foto').filter(function (x) { return x.SantriID === d.ID; }));
  return state_(u);
}

/* ============================================================
 *  TAHAP 2 — PENUGASAN
 * ============================================================ */

/**
 * Simpan pengampu untuk satu kelas.
 * d = { KelasID, daftar: [{ Jenis: 'Mapel'|'Tahfidz', MapelID, UstadzID }] }
 * UstadzID kosong berarti belum ditetapkan (baris penugasan dihapus).
 */
function simpanPenugasan_(d, u) {
  const kelas = cari_('Kelas', d.KelasID);
  const users = baca_('Users');
  const mapelKelas = baca_('Mapel').filter(function (m) { return String(m.KelasIDs || '').split(',').indexOf(kelas.ID) >= 0; })
    .map(function (m) { return m.ID; });
  const ingin = {};
  (Array.isArray(d.daftar) ? d.daftar : []).forEach(function (x) {
    const jenis = x.Jenis === 'Tahfidz' ? 'Tahfidz' : 'Mapel';
    const mid = jenis === 'Tahfidz' ? '' : teks_(x.MapelID);
    const uid = teks_(x.UstadzID);
    if (jenis === 'Mapel' && mapelKelas.indexOf(mid) < 0) return;
    if (!uid) return;
    const usr = users.filter(function (z) { return z.ID === uid; })[0];
    if (!usr || daftarPeran_(usr.Peran).indexOf('Ustadz') < 0) throw galat_('Pengampu harus pengguna yang memiliki peran Ustadz.');
    ingin[jenis + '|' + mid] = { Jenis: jenis, MapelID: mid, KelasID: kelas.ID, UstadzID: uid };
  });

  const ada = baca_('Penugasan').filter(function (p) { return p.KelasID === kelas.ID; });
  const ubah = [], tambah = [], buang = [];
  ada.forEach(function (p) {
    const k = p.Jenis + '|' + (p.Jenis === 'Tahfidz' ? '' : p.MapelID);
    const w = ingin[k];
    if (!w) buang.push(p);
    else {
      if (p.UstadzID !== w.UstadzID) { p.UstadzID = w.UstadzID; ubah.push(p); }
      delete ingin[k];
    }
  });
  Object.keys(ingin).forEach(function (k) { const w = ingin[k]; w.ID = uid_(); tambah.push(w); });
  tulisBanyak_('Penugasan', ubah, tambah);
  hapusBanyak_('Penugasan', buang);
  return state_(u);
}

/** d = { baris: [{ SantriID, MusyrifID }] } */
function simpanMusyrif_(d, u) {
  const musyrif = baca_('Users').filter(function (x) { return daftarPeran_(x.Peran).indexOf('Musyrif') >= 0; })
    .map(function (x) { return x.ID; });
  const santri = baca_('Santri');
  const peta = {};
  santri.forEach(function (s) { peta[s.ID] = s; });
  const ubah = [];
  (Array.isArray(d.baris) ? d.baris : []).forEach(function (b) {
    const s = peta[b.SantriID];
    if (!s) return;
    const m = teks_(b.MusyrifID);
    if (m && musyrif.indexOf(m) < 0) throw galat_('Musyrif harus pengguna yang memiliki peran Musyrif.');
    if (s.MusyrifID !== m) { s.MusyrifID = m; ubah.push(s); }
  });
  tulisBanyak_('Santri', ubah, []);
  return state_(u);
}

function lepasPenugasan_(userID) {
  hapusBanyak_('Penugasan', baca_('Penugasan').filter(function (p) { return p.UstadzID === userID; }));
}

function lepasMusyrif_(userID) {
  const ubah = baca_('Santri').filter(function (s) { return s.MusyrifID === userID; });
  ubah.forEach(function (s) { s.MusyrifID = ''; });
  tulisBanyak_('Santri', ubah, []);
}

/* ============================================================
 *  TAHAP 2 — LEMBAR INPUT (diniyah, tahfidz, musyrif, wali)
 * ============================================================ */

const LEMBAR = {
  diniyah: { sheet: 'Nilai_Diniyah', kolom: { Harian: 'angka', Ujian: 'angka' } },
  // Tahfidz semester: Target khusus santri (kosong = target kelas), Juz = capaian semester, 3 aspek ujian
  tahfidz: { sheet: 'Nilai_Tahfidz', kolom: { Target: 'juz', Juz: 'juz', Kelancaran: 'angka', Makhraj: 'angka', Tajwid: 'angka' } },
  // Riwayat hafalan per juz: satu baris per santri per juz, berlaku lintas semester (TAID = semester lulus juz)
  hafalan: { sheet: 'Hafalan_Juz', kunci: 'Juz', tanpaTA: true, kolom: { Kelancaran: 'angka', Makhraj: 'angka', Tajwid: 'angka' } },
  musyrif: { sheet: 'Data_Musyrif', kolom: { Ibadah: 'akhlak', Kedisiplinan: 'akhlak', Kebersihan: 'akhlak', Adab: 'akhlak', Ketertiban: 'akhlak', Sakit: 'hari', Izin: 'hari', Alpa: 'hari' } },
  wali:    { sheet: 'Data_Wali', kolom: { Sakit: 'hari', Izin: 'hari', Alpa: 'hari', Ekskul: 'teks', Catatan: 'teks' } }
};

function taAktif_() {
  const t = baca_('TahunAjaran').filter(function (x) { return x.Aktif === 'Ya'; })[0];
  if (!t) throw galat_('Belum ada tahun ajaran aktif. Atur di menu Tahun Ajaran.');
  return t;
}

/**
 * Menentukan santri yang boleh diisi oleh pengguna untuk satu lembar.
 * Melempar galat bila tidak berhak.
 */
function izinLembar_(d, u) {
  const jenis = d.jenis;
  if (!LEMBAR[jenis]) throw galat_('Jenis lembar tidak dikenal.');
  const admin = punya_(u, 'Admin');
  const kelasID = teks_(d.KelasID);
  const aktif = baca_('Santri').filter(function (s) { return s.Status === 'Aktif'; });
  const konteks = { jenis: jenis, KelasID: kelasID, MapelID: '', Juz: '' };
  let kelas = null;
  if (kelasID) kelas = cari_('Kelas', kelasID);
  const tolak = function () { throw galat_('Anda tidak ditugaskan untuk lembar ini.'); };
  let santri;

  if (jenis === 'hafalan') {
    const j = Number(d.Juz);
    if (!(j >= 1 && j <= 30 && Math.floor(j) === j)) throw galat_('Pilih juz 1–30.');
    konteks.Juz = String(j);
  }
  if (jenis === 'diniyah' || jenis === 'tahfidz' || jenis === 'hafalan') {
    if (!kelas) throw galat_('Pilih kelas.');
    const peg = baca_('Penugasan');
    if (jenis === 'diniyah') {
      const m = cari_('Mapel', teks_(d.MapelID));
      if (String(m.KelasIDs || '').split(',').indexOf(kelas.ID) < 0) throw galat_('Mapel ' + m.Nama + ' tidak berlaku di ' + kelas.Nama + '.');
      konteks.MapelID = m.ID;
      if (!admin && !peg.some(function (p) { return p.Jenis === 'Mapel' && p.MapelID === m.ID && p.KelasID === kelas.ID && p.UstadzID === u.ID; })) tolak();
    } else { // tahfidz & riwayat hafalan
      if (!admin && !peg.some(function (p) { return p.Jenis === 'Tahfidz' && p.KelasID === kelas.ID && p.UstadzID === u.ID; })) tolak();
    }
    santri = aktif.filter(function (s) { return s.KelasID === kelas.ID; });
  } else if (jenis === 'wali') {
    if (!kelas) throw galat_('Pilih kelas.');
    if (!admin && kelas.WaliKelasID !== u.ID) tolak();
    santri = aktif.filter(function (s) { return s.KelasID === kelas.ID; });
  } else { // musyrif
    santri = aktif.filter(function (s) {
      if (kelasID && s.KelasID !== kelasID) return false;
      return admin || s.MusyrifID === u.ID;
    });
    if (!admin && !punya_(u, 'Musyrif')) tolak();
  }
  santri.sort(function (a, b) { return a.Nama.localeCompare(b.Nama, 'id'); });
  return { konteks: konteks, santri: santri };
}

function muatLembar_(d, u) {
  const ta = taAktif_();
  const iz = izinLembar_(d, u);
  const def = LEMBAR[iz.konteks.jenis];
  const ids = {};
  iz.santri.forEach(function (s) { ids[s.ID] = true; });
  const nilai = {};
  const namaTA = {};
  baca_('TahunAjaran').forEach(function (t) { namaTA[t.ID] = t.Semester + ' ' + t.TahunAjaran; });
  const semesterJuz = {};
  baca_(def.sheet).forEach(function (r) {
    if ((!def.tanpaTA && r.TAID !== ta.ID) || !ids[r.SantriID]) return;
    if (iz.konteks.jenis === 'diniyah' && r.MapelID !== iz.konteks.MapelID) return;
    if (def.kunci && String(r[def.kunci]) !== String(iz.konteks[def.kunci])) return;
    const o = {};
    Object.keys(def.kolom).forEach(function (k) { o[k] = r[k] || ''; });
    nilai[r.SantriID] = o;
    if (def.tanpaTA) semesterJuz[r.SantriID] = namaTA[r.TAID] || '';
  });
  const tambahan = {};
  if (iz.konteks.jenis === 'tahfidz') tambahan.targetKelas = targetKelas_(ta.ID, iz.konteks.KelasID);
  if (iz.konteks.jenis === 'hafalan') {
    // Jumlah santri yang sudah tercatat per juz & daftar juz tiap santri (seluruh riwayat)
    const perJuz = {}, juzSantri = {};
    baca_('Hafalan_Juz').forEach(function (r) {
      if (!ids[r.SantriID] || !lengkap_(r, ['Kelancaran', 'Makhraj', 'Tajwid'])) return;
      perJuz[r.Juz] = (perJuz[r.Juz] || 0) + 1;
      (juzSantri[r.SantriID] = juzSantri[r.SantriID] || []).push(Number(r.Juz));
    });
    tambahan.perJuz = perJuz;
    tambahan.juzSantri = juzSantri;
    tambahan.semesterJuz = semesterJuz;
  }
  let capaian = '';
  if (iz.konteks.jenis === 'diniyah') {
    const c = baca_('Capaian').filter(function (r) { return r.TAID === ta.ID && r.KelasID === iz.konteks.KelasID && r.MapelID === iz.konteks.MapelID; })[0];
    capaian = c ? c.Capaian : '';
  }
  const ringkasan = iz.konteks.jenis === 'wali' ? ringkasanCapaian_(ta, iz.konteks.KelasID, ids) : null;
  return bersih_(Object.assign(tambahan, {
    ringkasan: ringkasan,
    konteks: iz.konteks,
    ta: { ID: ta.ID, TahunAjaran: ta.TahunAjaran, Semester: ta.Semester, Terkunci: ta.Terkunci === 'Ya' },
    kolom: Object.keys(def.kolom),
    santri: iz.santri.map(function (s) { return { ID: s.ID, NIS: s.NIS, Nama: s.Nama, JK: s.JK, KelasID: s.KelasID }; }),
    nilai: nilai,
    capaian: capaian
  }));
}

/**
 * Nilai tahfidz semester: nilai target = min(capaian ÷ target × 100, 100),
 * nilai ujian = rata-rata Kelancaran/Makhraj/Tajwid, nilai akhir = rata-rata keduanya.
 */
function nilaiTahfidz_(r, targetKelas) {
  const bul = function (x) { return Math.round(x * 100) / 100; };
  const target = r.Target !== '' && r.Target != null ? Number(r.Target) : (targetKelas !== '' && targetKelas != null ? Number(targetKelas) : null);
  const juz = r.Juz !== '' && r.Juz != null ? Number(r.Juz) : null;
  const nt = target > 0 && juz != null ? bul(Math.min(juz / target * 100, 100)) : null;
  const a = [r.Kelancaran, r.Makhraj, r.Tajwid];
  const nu = a.every(function (x) { return x !== '' && x != null; }) ? bul((Number(a[0]) + Number(a[1]) + Number(a[2])) / 3) : null;
  const akhir = nt != null && nu != null ? bul((nt + nu) / 2) : null;
  return { target: target, nilaiTarget: nt, nilaiUjian: nu, akhir: akhir };
}

function lengkap_(r, kolom) { return kolom.every(function (k) { return String(r[k] || '') !== ''; }); }

/** Target hafalan bawaan satu kelas pada satu semester ('' bila belum diatur). */
function targetKelas_(taID, kelasID) {
  const r = baca_('Target_Tahfidz').filter(function (x) { return x.TAID === taID && x.KelasID === kelasID; })[0];
  return r ? r.Target : '';
}

/** Kunci urutan semester: "2026/2027-1" (Ganjil) < "2026/2027-2" (Genap). */
function urutTA_(t) { return String(t.TahunAjaran) + '-' + (t.Semester === 'Genap' ? '2' : '1'); }

/** d = { KelasID, Target } — target hafalan bawaan kelas untuk semester aktif. */
function simpanTargetTahfidz_(d, u) {
  const ta = taAktif_();
  if (ta.Terkunci === 'Ya') throw galat_('Semester ' + ta.TahunAjaran + ' ' + ta.Semester + ' sudah dikunci.');
  const iz = izinLembar_({ jenis: 'tahfidz', KelasID: d.KelasID }, u);
  let t;
  try { t = rapikanIsian_('juz', d.Target); } catch (p) { throw galat_('Target hafalan ' + p + '.'); }
  const r = baca_('Target_Tahfidz').filter(function (x) { return x.TAID === ta.ID && x.KelasID === iz.konteks.KelasID; })[0];
  if (r) { if (r.Target !== t) { r.Target = t; r.Diubah = sekarang_(); r.Oleh = u.Nama; ubah_('Target_Tahfidz', r); } }
  else if (t !== '') tambah_('Target_Tahfidz', { ID: uid_(), TAID: ta.ID, KelasID: iz.konteks.KelasID, Target: t, Diubah: sekarang_(), Oleh: u.Nama });
  return { lembar: muatLembar_({ jenis: 'tahfidz', KelasID: iz.konteks.KelasID }, u), state: state_(u) };
}

/**
 * Ringkasan capaian per santri untuk bahan catatan wali kelas otomatis:
 * nilai akhir tiap mapel diniyah, tahfidz, akhlak, dan kehadiran asrama.
 */
function ringkasanCapaian_(ta, kelasID, ids) {
  const c = configObj_();
  const bh = Number(c.bobotHarian), bu = Number(c.bobotUjian);
  const mapel = baca_('Mapel').filter(function (m) { return String(m.KelasIDs || '').split(',').indexOf(kelasID) >= 0; })
    .sort(function (a, b) { return Number(a.Urutan || 0) - Number(b.Urutan || 0); });
  const namaMapel = {};
  mapel.forEach(function (m) { namaMapel[m.ID] = m.Nama; });
  const hasil = {};
  Object.keys(ids).forEach(function (id) { hasil[id] = { diniyah: [], tahfidz: null, akhlak: null, asrama: null, jumlahMapel: mapel.length }; });
  baca_('Nilai_Diniyah').forEach(function (r) {
    if (r.TAID !== ta.ID || !hasil[r.SantriID] || !namaMapel[r.MapelID] || r.Harian === '' || r.Ujian === '') return;
    const n = Math.round((Number(r.Harian) * bh + Number(r.Ujian) * bu)) / 100;
    hasil[r.SantriID].diniyah.push({ m: namaMapel[r.MapelID], n: n });
  });
  const tk = targetKelas_(ta.ID, kelasID);
  const totalJuz = {};
  baca_('Hafalan_Juz').forEach(function (r) {
    if (hasil[r.SantriID] && lengkap_(r, ['Kelancaran', 'Makhraj', 'Tajwid'])) totalJuz[r.SantriID] = (totalJuz[r.SantriID] || 0) + 1;
  });
  baca_('Nilai_Tahfidz').forEach(function (r) {
    if (r.TAID !== ta.ID || !hasil[r.SantriID]) return;
    const n = nilaiTahfidz_(r, tk);
    hasil[r.SantriID].tahfidz = { juz: r.Juz !== '' && r.Juz != null ? Number(r.Juz) : null, target: n.target, total: totalJuz[r.SantriID] || 0, hafalan: '', rata: n.akhir };
  });
  baca_('Data_Musyrif').forEach(function (r) {
    if (r.TAID !== ta.ID || !hasil[r.SantriID]) return;
    hasil[r.SantriID].akhlak = { Ibadah: r.Ibadah, Kedisiplinan: r.Kedisiplinan, Kebersihan: r.Kebersihan, Adab: r.Adab, Ketertiban: r.Ketertiban };
    hasil[r.SantriID].asrama = { Sakit: r.Sakit, Izin: r.Izin, Alpa: r.Alpa };
  });
  return hasil;
}

/** Memeriksa & merapikan satu isian. Mengembalikan teks rapi atau melempar pesan. */
function rapikanIsian_(tipe, v, akhlak) {
  let s = String(v == null ? '' : v).trim();
  if (s === '') return '';
  if (tipe === 'teks') {
    if (s.length > 1000) throw 'maksimal 1000 karakter';
    return s;
  }
  if (tipe === 'akhlak') {
    s = s.toUpperCase();
    if (akhlak.indexOf(s) < 0) throw 'harus salah satu dari ' + akhlak.join('/');
    return s;
  }
  const n = Number(s.replace(',', '.'));
  if (isNaN(n)) throw 'harus berupa angka';
  if (tipe === 'angka') { if (n < 0 || n > 100) throw 'harus 0–100'; return String(Math.round(n * 100) / 100); }
  if (tipe === 'juz')   { if (n < 0 || n > 30) throw 'harus 0–30'; return String(Math.round(n * 100) / 100); }
  if (tipe === 'hari')  { if (n < 0 || n > 200 || Math.floor(n) !== n) throw 'harus bilangan bulat 0–200'; return String(n); }
  return s;
}

/**
 * d = { jenis, KelasID, MapelID, baris: [{ SantriID, <kolom>: nilai }], capaian? }
 * Hanya kolom yang dikirim yang diubah. Isian kosong yang dikirim = dikosongkan.
 */
function simpanLembar_(d, u) {
  const ta = taAktif_();
  if (ta.Terkunci === 'Ya') throw galat_('Semester ' + ta.TahunAjaran + ' ' + ta.Semester + ' sudah dikunci. Nilai tidak dapat diubah.');
  const iz = izinLembar_(d, u);
  const jenis = iz.konteks.jenis;
  const def = LEMBAR[jenis];
  const akhlak = configObj_().predikatAkhlak.map(function (p) { return String(p.huruf).toUpperCase(); });
  const boleh = {};
  iz.santri.forEach(function (s) { boleh[s.ID] = s; });

  // 1. Periksa semua isian dulu
  const salah = [];
  const bersihBaris = [];
  (Array.isArray(d.baris) ? d.baris : []).forEach(function (b) {
    const s = boleh[b.SantriID];
    if (!s) { salah.push('Santri tidak ada di lembar ini (' + b.SantriID + ')'); return; }
    const o = { SantriID: s.ID };
    Object.keys(def.kolom).forEach(function (k) {
      if (!(k in b)) return;
      try { o[k] = rapikanIsian_(def.kolom[k], b[k], akhlak); }
      catch (pesan) { salah.push(s.Nama + ' – ' + k + ' ' + pesan); }
    });
    bersihBaris.push(o);
  });
  if (salah.length) {
    throw galat_('Ada ' + salah.length + ' isian tidak valid: ' + salah.slice(0, 5).join('; ') + (salah.length > 5 ? '; …' : ''));
  }

  // 2. Gabungkan dengan data yang sudah ada (upsert)
  const ada = {};
  baca_(def.sheet).forEach(function (r) {
    if (!def.tanpaTA && r.TAID !== ta.ID) return;
    if (jenis === 'diniyah' && r.MapelID !== iz.konteks.MapelID) return;
    if (def.kunci && String(r[def.kunci]) !== String(iz.konteks[def.kunci])) return;
    ada[r.SantriID] = r;
  });
  const waktu = sekarang_();
  const ubah = [], tambah = [];
  bersihBaris.forEach(function (o) {
    const r = ada[o.SantriID];
    const kolomDikirim = Object.keys(o).filter(function (k) { return k !== 'SantriID'; });
    if (r) {
      const beda = kolomDikirim.some(function (k) { return (r[k] || '') !== o[k]; });
      if (!beda) return;
      kolomDikirim.forEach(function (k) { r[k] = o[k]; });
      r.Diubah = waktu; r.Oleh = u.Nama;
      // riwayat juz: TAID tetap = semester juz pertama kali dicatat
      ubah.push(r);
    } else {
      if (!kolomDikirim.some(function (k) { return o[k] !== ''; })) return;
      const n = { ID: uid_(), TAID: ta.ID, SantriID: o.SantriID, Diubah: waktu, Oleh: u.Nama };
      if (jenis === 'diniyah') n.MapelID = iz.konteks.MapelID;
      if (def.kunci) n[def.kunci] = iz.konteks[def.kunci];
      Object.keys(def.kolom).forEach(function (k) { n[k] = k in o ? o[k] : ''; });
      tambah.push(n);
    }
  });
  tulisBanyak_(def.sheet, ubah, tambah);

  // 3. Capaian pembelajaran (sekali per mapel per kelas per semester)
  if (jenis === 'diniyah' && 'capaian' in d) {
    const teksCap = String(d.capaian || '').trim();
    if (teksCap.length > 2000) throw galat_('Capaian pembelajaran maksimal 2000 karakter.');
    const c = baca_('Capaian').filter(function (r) { return r.TAID === ta.ID && r.KelasID === iz.konteks.KelasID && r.MapelID === iz.konteks.MapelID; })[0];
    if (c) {
      if (c.Capaian !== teksCap) { c.Capaian = teksCap; c.Diubah = waktu; c.Oleh = u.Nama; ubah_('Capaian', c); }
    } else if (teksCap) {
      tambah_('Capaian', { ID: uid_(), TAID: ta.ID, KelasID: iz.konteks.KelasID, MapelID: iz.konteks.MapelID, Capaian: teksCap, Diubah: waktu, Oleh: u.Nama });
    }
  }

  return { lembar: muatLembar_(d, u), state: state_(u), tersimpan: ubah.length + tambah.length };
}

/**
 * Ringkasan kelengkapan isian semester aktif, dipakai kartu progres di antarmuka.
 * Kunci: diniyah[MapelID|KelasID], tahfidz[KelasID], musyrif[KelasID], wali[KelasID]
 * Nilai: [terisi, jumlahSantri]
 */
function progres_(ta) {
  if (!ta) return {};
  const aktif = baca_('Santri').filter(function (s) { return s.Status === 'Aktif'; });
  const jmlKelas = {}, kelasSantri = {};
  aktif.forEach(function (s) { jmlKelas[s.KelasID] = (jmlKelas[s.KelasID] || 0) + 1; kelasSantri[s.ID] = s.KelasID; });
  const hasil = { diniyah: {}, tahfidz: {}, musyrif: {}, wali: {} };
  const isi = function (r, kolom) { return kolom.every(function (k) { return String(r[k] || '') !== ''; }); };
  const hitung = function (sheet, kolom, kunciFn, wadah) {
    baca_(sheet).forEach(function (r) {
      if (r.TAID !== ta.ID || !(r.SantriID in kelasSantri) || !isi(r, kolom)) return;
      const k = kunciFn(r, kelasSantri[r.SantriID]);
      wadah[k] = (wadah[k] || 0) + 1;
    });
  };
  const din = {}, tah = {}, mus = {}, wal = {};
  hitung('Nilai_Diniyah', ['Harian', 'Ujian'], function (r, k) { return r.MapelID + '|' + k; }, din);
  hitung('Nilai_Tahfidz', ['Juz', 'Kelancaran', 'Tajwid', 'Makhraj'], function (r, k) { return k; }, tah);
  hitung('Data_Musyrif', ['Ibadah', 'Kedisiplinan', 'Kebersihan', 'Adab', 'Ketertiban'], function (r, k) { return k; }, mus);
  hitung('Data_Wali', ['Sakit', 'Izin', 'Alpa'], function (r, k) { return k; }, wal);
  baca_('Kelas').forEach(function (k) {
    const n = jmlKelas[k.ID] || 0;
    hasil.tahfidz[k.ID] = [tah[k.ID] || 0, n];
    hasil.musyrif[k.ID] = [mus[k.ID] || 0, n];
    hasil.wali[k.ID] = [wal[k.ID] || 0, n];
  });
  baca_('Mapel').forEach(function (m) {
    String(m.KelasIDs || '').split(',').filter(String).forEach(function (kid) {
      hasil.diniyah[m.ID + '|' + kid] = [din[m.ID + '|' + kid] || 0, jmlKelas[kid] || 0];
    });
  });
  return hasil;
}

/* ============================================================
 *  TAHAP 2 — IMPORT SANTRI
 * ============================================================ */

/**
 * d = { baris: [{ ID?, NIS, Nama, JK, Kelas (nama), Status }] }
 * Dicocokkan dengan ID (dari template), lalu NIS. Selain itu ditambahkan sebagai santri baru.
 */
function imporSantri_(d, u) {
  const baris = Array.isArray(d.baris) ? d.baris : [];
  if (!baris.length) throw galat_('Tidak ada data untuk diimpor.');
  if (baris.length > 2000) throw galat_('Maksimal 2000 baris sekali impor.');
  const kelasNama = {};
  baca_('Kelas').forEach(function (k) { kelasNama[k.Nama.toLowerCase()] = k.ID; });
  const rows = baca_('Santri');
  const byId = {}, byNis = {};
  rows.forEach(function (r) { byId[r.ID] = r; if (r.NIS) byNis[r.NIS] = r; });

  const salah = [], nisDipakai = {};
  const ubah = [], tambah = [];
  const waktu = sekarang_();
  baris.forEach(function (b, i) {
    const no = 'Baris ' + (b._baris || i + 1);
    const nama = teks_(b.Nama), nis = teks_(b.NIS);
    let jk = teks_(b.JK).toUpperCase();
    if (jk === 'LAKI-LAKI') jk = 'L';
    if (jk === 'PEREMPUAN') jk = 'P';
    const status = teks_(b.Status) || 'Aktif';
    const kNama = teks_(b.Kelas);
    if (!nama) { salah.push(no + ': nama kosong'); return; }
    if (['L', 'P'].indexOf(jk) < 0) { salah.push(no + ' (' + nama + '): JK harus L atau P'); return; }
    if (['Aktif', 'Alumni', 'Keluar'].indexOf(status) < 0) { salah.push(no + ' (' + nama + '): status tidak dikenal'); return; }
    let kid = '';
    if (kNama) {
      kid = kelasNama[kNama.toLowerCase()];
      if (!kid) { salah.push(no + ' (' + nama + '): kelas "' + kNama + '" tidak ada'); return; }
    }
    if (nis) {
      if (nisDipakai[nis]) { salah.push(no + ' (' + nama + '): NIS ' + nis + ' ganda di file'); return; }
      nisDipakai[nis] = true;
    }
    let r = (b.ID && byId[b.ID]) || (nis && byNis[nis]) || null;
    if (nis && byNis[nis] && r && byNis[nis] !== r) { salah.push(no + ' (' + nama + '): NIS ' + nis + ' sudah dipakai ' + byNis[nis].Nama); return; }
    if (r) {
      if (r.NIS === nis && r.Nama === nama && r.JK === jk && r.KelasID === kid && r.Status === status) return;
      r.NIS = nis; r.Nama = nama; r.JK = jk; r.KelasID = kid; r.Status = status;
      if (ubah.indexOf(r) < 0) ubah.push(r);
    } else {
      tambah.push({ ID: uid_(), NIS: nis, Nama: nama, JK: jk, KelasID: kid, Status: status, Dibuat: waktu, MusyrifID: '' });
    }
  });
  if (salah.length) throw galat_('Import dibatalkan, ' + salah.length + ' baris bermasalah: ' + salah.slice(0, 6).join('; ') + (salah.length > 6 ? '; …' : ''));
  tulisBanyak_('Santri', ubah, tambah);
  const st = state_(u);
  st.hasilImpor = { baru: tambah.length, ubah: ubah.length };
  return st;
}

/* ============================================================
 *  TAHAP 3 — DATA RAPOR
 * ============================================================ */

/**
 * d = { KelasID, TAID? }  (TAID kosong = tahun ajaran aktif)
 * Admin boleh semua kelas; Wali Kelas hanya kelasnya sendiri.
 */
function dataRapor_(d, u) {
  const kelas = cari_('Kelas', teks_(d.KelasID));
  if (!punya_(u, 'Admin') && kelas.WaliKelasID !== u.ID) {
    throw galat_('Rapor ' + kelas.Nama + ' hanya dapat dicetak oleh Admin atau wali kelasnya.');
  }
  const semuaTA = baca_('TahunAjaran');
  const ta = d.TAID ? semuaTA.filter(function (t) { return t.ID === d.TAID; })[0] : semuaTA.filter(function (t) { return t.Aktif === 'Ya'; })[0];
  if (!ta) throw galat_('Tahun ajaran tidak ditemukan.');
  const tingkat = baca_('Tingkat').filter(function (t) { return t.ID === kelas.TingkatID; })[0];
  const wali = baca_('Users').filter(function (x) { return x.ID === kelas.WaliKelasID; })[0];
  const mapel = baca_('Mapel')
    .filter(function (m) { return String(m.KelasIDs || '').split(',').indexOf(kelas.ID) >= 0; })
    .sort(function (a, b) { return Number(a.Urutan || 0) - Number(b.Urutan || 0); })
    .map(function (m) { return { ID: m.ID, Nama: m.Nama, NamaArab: m.NamaArab, Jenis: m.Jenis, Kitab: m.Kitab }; });
  const capaian = {};
  baca_('Capaian').forEach(function (r) { if (r.TAID === ta.ID && r.KelasID === kelas.ID) capaian[r.MapelID] = r.Capaian; });

  // Anggota kelas: dari riwayat semester itu bila ada, selain itu susunan saat ini
  const riwayat = baca_('Riwayat_Kelas').filter(function (r) { return r.TAID === ta.ID; });
  const semuaSantri = baca_('Santri');
  let santri;
  if (riwayat.length) {
    const anggota = {};
    riwayat.forEach(function (r) { if (r.KelasID === kelas.ID) anggota[r.SantriID] = true; });
    santri = semuaSantri.filter(function (s) { return anggota[s.ID]; });
  } else {
    santri = semuaSantri.filter(function (s) { return s.KelasID === kelas.ID && s.Status === 'Aktif'; });
  }
  santri.sort(function (a, b) { return a.Nama.localeCompare(b.Nama, 'id'); });
  const foto = {};
  if (d.foto !== false) {
    const ids = {};
    santri.forEach(function (s) { if (s.Foto === 'Ya') ids[s.ID] = true; });
    const potong = {};
    baca_('Foto').forEach(function (r) { if (ids[r.SantriID]) (potong[r.SantriID] = potong[r.SantriID] || []).push(r); });
    Object.keys(potong).forEach(function (id) {
      foto[id] = potong[id].sort(function (a, b) { return Number(a.Bagian) - Number(b.Bagian); }).map(function (r) { return r.Data; }).join('');
    });
  }
  const isi = {};
  santri.forEach(function (s) { isi[s.ID] = { diniyah: {}, tahfidz: {}, musyrif: {}, wali: {} }; });
  const ambil = function (r, kolom) { const o = {}; kolom.forEach(function (k) { o[k] = r[k] || ''; }); return o; };
  baca_('Nilai_Diniyah').forEach(function (r) {
    if (r.TAID === ta.ID && isi[r.SantriID]) isi[r.SantriID].diniyah[r.MapelID] = ambil(r, ['Harian', 'Ujian']);
  });
  [['Nilai_Tahfidz', 'tahfidz'], ['Data_Musyrif', 'musyrif'], ['Data_Wali', 'wali']].forEach(function (x) {
    const kolom = Object.keys(LEMBAR[x[1]].kolom);
    baca_(x[0]).forEach(function (r) {
      if (r.TAID === ta.ID && isi[r.SantriID]) isi[r.SantriID][x[1]] = ambil(r, kolom);
    });
  });

  // Riwayat hafalan per juz sampai semester rapor ini
  const urut = {}, labelTA = {};
  semuaTA.forEach(function (t) { urut[t.ID] = urutTA_(t); labelTA[t.ID] = t.Semester + ' ' + t.TahunAjaran; });
  const batas = urutTA_(ta);
  const hafalanJuz = {};
  baca_('Hafalan_Juz').forEach(function (r) {
    if (!isi[r.SantriID] || !urut[r.TAID] || urut[r.TAID] > batas) return;
    if (!lengkap_(r, ['Kelancaran', 'Makhraj', 'Tajwid'])) return;
    (hafalanJuz[r.SantriID] = hafalanJuz[r.SantriID] || []).push({
      Juz: Number(r.Juz), Kelancaran: r.Kelancaran, Makhraj: r.Makhraj, Tajwid: r.Tajwid, Semester: labelTA[r.TAID], urut: urut[r.TAID]
    });
  });

  return bersih_({
    targetKelas: targetKelas_(ta.ID, kelas.ID),
    kelas: { ID: kelas.ID, Nama: kelas.Nama, NamaArab: kelas.NamaArab },
    tingkat: tingkat ? { Nama: tingkat.Nama, NamaArab: tingkat.NamaArab } : { Nama: '', NamaArab: '' },
    wali: wali ? wali.Nama : '',
    ta: { ID: ta.ID, TahunAjaran: ta.TahunAjaran, Semester: ta.Semester },
    mapel: mapel,
    capaian: capaian,
    santri: santri.map(function (s) {
      const o = {};
      Object.keys(s).forEach(function (k) { if (['MusyrifID', 'Dibuat', 'NaikTA'].indexOf(k) < 0) o[k] = s[k]; });
      o.FotoData = foto[s.ID] || '';
      o.hafalanJuz = (hafalanJuz[s.ID] || []).sort(function (a, b) { return a.urut < b.urut ? -1 : a.urut > b.urut ? 1 : a.Juz - b.Juz; });
      return Object.assign(o, isi[s.ID]);
    })
  });
}

/* ============================================================
 *  TAHAP 4 — IDENTITAS LENGKAP & PAS FOTO
 * ============================================================ */

/** Kolom identitas yang boleh diisi wali kelas, beserta jenis isiannya. */
const IDENTITAS_KOLOM = {
  TempatLahir: 'teks', TanggalLahir: 'tanggal', AnakKe: 'anak', Alamat: 'teks', AsalSekolah: 'teks', TanggalMasuk: 'tanggal',
  NamaAyah: 'teks', PekerjaanAyah: 'teks', NamaIbu: 'teks', PekerjaanIbu: 'teks', AlamatOrtu: 'teks', HPOrtu: 'hp',
  NamaWali: 'teks', PekerjaanWali: 'teks', AlamatWali: 'teks', HPWali: 'hp'
};

/** Admin boleh semua santri; wali kelas hanya santri di kelasnya. */
function bolehSantri_(u, s) {
  if (punya_(u, 'Admin')) return true;
  const k = baca_('Kelas').filter(function (x) { return x.ID === s.KelasID; })[0];
  if (k && k.WaliKelasID === u.ID) return true;
  throw galat_('Data ' + s.Nama + ' hanya dapat diubah oleh Admin atau wali kelasnya.');
}

/** Merapikan tanggal: 2010-03-12, 12/03/2010, 12-03-2010, 12.03.2010 -> 2010-03-12 */
function rapikanTanggal_(v) {
  const s = String(v == null ? '' : v).trim();
  if (!s) return '';
  let y, m, d, x;
  if ((x = s.match(/^(\d{4})-(\d{1,2})-(\d{1,2})/))) { y = +x[1]; m = +x[2]; d = +x[3]; }
  else if ((x = s.match(/^(\d{1,2})[\/\-.](\d{1,2})[\/\-.](\d{4})$/))) { d = +x[1]; m = +x[2]; y = +x[3]; }
  else throw 'format tanggal tidak dikenal (gunakan tgl/bln/tahun)';
  const t = new Date(y, m - 1, d);
  if (t.getFullYear() !== y || t.getMonth() !== m - 1 || t.getDate() !== d || y < 1900 || y > 2100) throw 'tanggal tidak valid';
  return y + '-' + ('0' + m).slice(-2) + '-' + ('0' + d).slice(-2);
}

function rapikanIdentitas_(k, v) {
  const tipe = IDENTITAS_KOLOM[k];
  const s = String(v == null ? '' : v).trim();
  if (!s) return '';
  if (tipe === 'tanggal') return rapikanTanggal_(s);
  if (tipe === 'anak') {
    const n = Number(s);
    if (!(n >= 1 && n <= 30 && Math.floor(n) === n)) throw 'harus bilangan bulat 1–30';
    return String(n);
  }
  if (tipe === 'hp') {
    if (!/^[0-9+\-\s()]{6,20}$/.test(s)) throw 'nomor telepon tidak valid';
    return s;
  }
  if (s.length > 300) throw 'maksimal 300 karakter';
  return s;
}

/** d = { ID, <kolom identitas>... }  Hanya kolom yang dikirim yang diubah. */
function simpanIdentitas_(d, u) {
  const r = cari_('Santri', d.ID);
  bolehSantri_(u, r);
  const salah = [];
  Object.keys(IDENTITAS_KOLOM).forEach(function (k) {
    if (!(k in d)) return;
    try { r[k] = rapikanIdentitas_(k, d[k]); } catch (p) { salah.push(k + ': ' + p); }
  });
  if (salah.length) throw galat_('Isian tidak valid — ' + salah.join('; '));
  ubah_('Santri', r);
  return state_(u);
}

/**
 * d = { baris: [{ ID, <kolom>... }] }  Sel kosong tidak menghapus data lama.
 */
function imporIdentitas_(d, u) {
  const rows = baca_('Santri');
  const byId = {};
  rows.forEach(function (r) { byId[r.ID] = r; });
  const salah = [], ubah = [];
  (Array.isArray(d.baris) ? d.baris : []).forEach(function (b) {
    const r = byId[b.ID];
    if (!r) return;
    try { bolehSantri_(u, r); } catch (e) { salah.push(r.Nama + ': bukan santri kelas Anda'); return; }
    let beda = false;
    Object.keys(IDENTITAS_KOLOM).forEach(function (k) {
      if (!(k in b) || String(b[k]).trim() === '') return;
      try {
        const v = rapikanIdentitas_(k, b[k]);
        if (r[k] !== v) { r[k] = v; beda = true; }
      } catch (p) { salah.push(r.Nama + ' – ' + k + ': ' + p); }
    });
    if (beda) ubah.push(r);
  });
  if (salah.length) throw galat_('Import dibatalkan, ' + salah.length + ' isian bermasalah: ' + salah.slice(0, 6).join('; ') + (salah.length > 6 ? '; …' : ''));
  tulisBanyak_('Santri', ubah, []);
  const st = state_(u);
  st.hasilImpor = { ubah: ubah.length };
  return st;
}

function ambilFoto_(santriID) {
  return baca_('Foto').filter(function (r) { return r.SantriID === santriID; })
    .sort(function (a, b) { return Number(a.Bagian) - Number(b.Bagian); })
    .map(function (r) { return r.Data; }).join('');
}

/** d = { ID, data } — data kosong berarti hapus foto. */
function simpanFoto_(d, u) {
  const r = cari_('Santri', d.ID);
  bolehSantri_(u, r);
  const data = String(d.data || '');
  if (data) {
    if (!/^data:image\/(png|jpeg|webp);base64,[A-Za-z0-9+\/=]+$/.test(data)) throw galat_('Format foto tidak dikenali.');
    if (data.length > 200000) throw galat_('Ukuran foto terlalu besar.');
  }
  hapusBanyak_('Foto', baca_('Foto').filter(function (x) { return x.SantriID === r.ID; }));
  const baru = [];
  for (let i = 0; i * POTONG_ASET < data.length; i++) baru.push({ SantriID: r.ID, Bagian: i, Data: data.substr(i * POTONG_ASET, POTONG_ASET) });
  tulisBanyak_('Foto', [], baru);
  const s2 = cari_('Santri', r.ID);
  s2.Foto = data ? 'Ya' : '';
  ubah_('Santri', s2);
  return state_(u);
}

/* ============================================================
 *  TAHAP 4 — SEMESTER: KUNCI, SALIN CAPAIAN, RIWAYAT KELAS
 * ============================================================ */

/** Merekam susunan kelas santri aktif untuk satu semester (hanya bila belum pernah direkam). */
function rekamKelas_(taID, paksa) {
  const ada = baca_('Riwayat_Kelas').filter(function (r) { return r.TAID === taID; });
  if (ada.length && !paksa) return;
  if (ada.length) hapusBanyak_('Riwayat_Kelas', ada);
  const baru = baca_('Santri').filter(function (s) { return s.Status === 'Aktif' && s.KelasID; })
    .map(function (s) { return { ID: uid_(), TAID: taID, SantriID: s.ID, KelasID: s.KelasID }; });
  tulisBanyak_('Riwayat_Kelas', [], baru);
}

/** d = { ID, kunci: true|false } */
function kunciTA_(d, u) {
  const r = cari_('TahunAjaran', d.ID);
  r.Terkunci = d.kunci ? 'Ya' : 'Tidak';
  ubah_('TahunAjaran', r);
  if (d.kunci && r.Aktif === 'Ya') rekamKelas_(r.ID);
  return state_(u);
}

/** d = { dariTAID } — capaian disalin ke semester aktif, hanya untuk mapel/kelas yang masih kosong. */
function salinCapaian_(d, u) {
  const ta = taAktif_();
  if (ta.Terkunci === 'Ya') throw galat_('Semester aktif sudah dikunci.');
  if (d.dariTAID === ta.ID) throw galat_('Pilih semester sumber yang berbeda dari semester aktif.');
  cari_('TahunAjaran', d.dariTAID);
  const semua = baca_('Capaian');
  const sudah = {};
  semua.forEach(function (r) { if (r.TAID === ta.ID && r.Capaian) sudah[r.KelasID + '|' + r.MapelID] = true; });
  const berlaku = {};
  baca_('Mapel').forEach(function (m) { String(m.KelasIDs || '').split(',').forEach(function (k) { if (k) berlaku[k + '|' + m.ID] = true; }); });
  const waktu = sekarang_();
  const baru = semua.filter(function (r) {
    const k = r.KelasID + '|' + r.MapelID;
    return r.TAID === d.dariTAID && r.Capaian && !sudah[k] && berlaku[k];
  }).map(function (r) { return { ID: uid_(), TAID: ta.ID, KelasID: r.KelasID, MapelID: r.MapelID, Capaian: r.Capaian, Diubah: waktu, Oleh: u.Nama }; });
  // Baris kosong lama untuk pasangan yang sama dibuang agar tidak dobel
  const kosongLama = semua.filter(function (r) {
    return r.TAID === ta.ID && !r.Capaian && baru.some(function (b) { return b.KelasID === r.KelasID && b.MapelID === r.MapelID; });
  });
  hapusBanyak_('Capaian', kosongLama);
  tulisBanyak_('Capaian', [], baru);
  const st = state_(u);
  st.hasilSalin = baru.length;
  return st;
}

/* ============================================================
 *  TAHAP 4 — KENAIKAN KELAS & KELULUSAN
 * ============================================================ */

/**
 * d = { asal: KelasID, tujuan: KelasID | 'ALUMNI', santri: [SantriID] }
 * Santri yang tidak dikirim tetap di kelas asal (tinggal kelas).
 * Susunan kelas semester aktif direkam lebih dulu agar rapor lama tetap benar.
 */
function kenaikan_(d, u) {
  const ta = taAktif_();
  const asal = cari_('Kelas', teks_(d.asal));
  const lulus = d.tujuan === 'ALUMNI';
  let tujuan = null;
  if (!lulus) {
    tujuan = cari_('Kelas', teks_(d.tujuan));
    if (tujuan.ID === asal.ID) throw galat_('Kelas tujuan harus berbeda dengan kelas asal.');
  }
  const ids = Array.isArray(d.santri) ? d.santri : [];
  if (!ids.length) throw galat_('Pilih santri yang naik/lulus.');
  rekamKelas_(ta.ID);
  const ubah = [];
  baca_('Santri').forEach(function (s) {
    if (ids.indexOf(s.ID) < 0) return;
    if (s.KelasID !== asal.ID || s.Status !== 'Aktif') return;
    if (lulus) { s.Status = 'Alumni'; s.TahunLulus = ta.TahunAjaran; s.KelasID = ''; s.MusyrifID = ''; }
    else s.KelasID = tujuan.ID;
    s.NaikTA = ta.ID;
    ubah.push(s);
  });
  if (!ubah.length) throw galat_('Tidak ada santri yang dipindahkan. Muat ulang halaman.');
  tulisBanyak_('Santri', ubah, []);
  const st = state_(u);
  st.hasilKenaikan = { jumlah: ubah.length, tujuan: lulus ? 'Alumni' : tujuan.Nama };
  return st;
}

/* ============================================================
 *  ASET GAMBAR (logo) — disimpan sebagai data URL yang dipotong-potong
 *  karena satu sel Spreadsheet maksimal 50.000 karakter.
 * ============================================================ */

const POTONG_ASET = 40000;

function simpanAset_(kunci, data) {
  data = String(data || '');
  if (data) {
    if (!/^data:image\/(png|jpeg|webp);base64,[A-Za-z0-9+\/=]+$/.test(data)) throw galat_('Format gambar tidak dikenali. Gunakan PNG atau JPG.');
    if (data.length > 400000) throw galat_('Ukuran gambar terlalu besar.');
  }
  hapusBanyak_('Aset', baca_('Aset').filter(function (r) { return r.Kunci === kunci; }));
  const baru = [];
  for (let i = 0; i * POTONG_ASET < data.length; i++) {
    baru.push({ Kunci: kunci, Bagian: i, Data: data.substr(i * POTONG_ASET, POTONG_ASET) });
  }
  tulisBanyak_('Aset', [], baru);
}

function ambilAset_(kunci) {
  return baca_('Aset').filter(function (r) { return r.Kunci === kunci; })
    .sort(function (a, b) { return Number(a.Bagian) - Number(b.Bagian); })
    .map(function (r) { return r.Data; }).join('');
}

/* ============================================================
 *  TULIS BANYAK BARIS SEKALIGUS (hemat panggilan ke Spreadsheet)
 * ============================================================ */

/** ubahList: objek hasil baca_ (punya _row). tambahList: objek baru. */
function tulisBanyak_(nama, ubahList, tambahList) {
  if (!ubahList.length && !tambahList.length) return;
  const sh = sheet_(nama);
  const head = kepala_(sh);
  const keBaris = function (o) { return head.map(function (h) { return o[h] == null ? '' : String(o[h]); }); };
  if (ubahList.length) {
    const urut = ubahList.slice().sort(function (a, b) { return a._row - b._row; });
    let grup = [urut[0]];
    const tulis = function (g) {
      sh.getRange(g[0]._row, 1, g.length, head.length).setNumberFormat('@').setValues(g.map(keBaris));
    };
    for (let i = 1; i < urut.length; i++) {
      if (urut[i]._row === grup[grup.length - 1]._row + 1) grup.push(urut[i]);
      else { tulis(grup); grup = [urut[i]]; }
    }
    tulis(grup);
  }
  if (tambahList.length) {
    const r = sh.getLastRow() + 1;
    sh.getRange(r, 1, tambahList.length, head.length).setNumberFormat('@').setValues(tambahList.map(keBaris));
  }
  bersihkanCache_(nama);
}

/** Hapus beberapa baris (dari bawah ke atas agar nomor baris tidak bergeser). */
function hapusBanyak_(nama, list) {
  if (!list.length) return;
  const sh = sheet_(nama);
  list.map(function (r) { return r._row; }).sort(function (a, b) { return b - a; })
    .forEach(function (row) { sh.deleteRow(row); });
  bersihkanCache_(nama);
}

/* ============================================================
 *  PEMBANTU
 * ============================================================ */

function ss_() { return SpreadsheetApp.getActiveSpreadsheet(); }

function sheet_(nama) {
  const sh = ss_().getSheetByName(nama);
  if (!sh) throw galat_('Sheet "' + nama + '" tidak ditemukan. Jalankan menu E-Rapor > Siapkan sheet.');
  return sh;
}

function kepala_(sh) {
  const n = sh.getName();
  if (!MEMO_KEPALA[n]) {
    MEMO_KEPALA[n] = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0].map(function (h) { return String(h).trim(); });
  }
  return MEMO_KEPALA[n].slice();
}

/**
 * Membaca sheet menjadi daftar objek {_row, Kolom: nilai}.
 * Urutan pencarian: memori eksekusi -> cache server -> Spreadsheet.
 * Selalu mengembalikan salinan baru, jadi aman diubah oleh pemanggil.
 */
function baca_(nama) {
  let teks = MEMO[nama];
  if (teks === undefined) {
    teks = cacheAmbil_('sh_' + nama);
    if (teks === null) {
      teks = JSON.stringify(bacaSheet_(nama));
      cacheSimpan_('sh_' + nama, teks);
    }
    MEMO[nama] = teks;
  }
  return JSON.parse(teks);
}

function bacaSheet_(nama) {
  const sh = sheet_(nama);
  const last = sh.getLastRow(), lc = sh.getLastColumn();
  if (last < 2 || lc < 1) return [];
  const vals = sh.getRange(1, 1, last, lc).getValues();
  const head = vals[0].map(function (h) { return String(h).trim(); });
  const out = [];
  for (let i = 1; i < vals.length; i++) {
    const r = vals[i];
    if (r.every(function (v) { return v === '' || v === null; })) continue;
    const o = { _row: i + 1 };
    head.forEach(function (h, j) { if (h) o[h] = teks_(r[j]); });
    out.push(o);
  }
  return out;
}

function tambah_(nama, obj) {
  const sh = sheet_(nama);
  const head = kepala_(sh);
  const row = sh.getLastRow() + 1;
  sh.getRange(row, 1, 1, head.length).setNumberFormat('@')
    .setValues([head.map(function (h) { return obj[h] == null ? '' : String(obj[h]); })]);
  obj._row = row;
  bersihkanCache_(nama);
  return obj;
}

function ubah_(nama, obj) {
  const sh = sheet_(nama);
  const head = kepala_(sh);
  sh.getRange(obj._row, 1, 1, head.length).setNumberFormat('@')
    .setValues([head.map(function (h) { return obj[h] == null ? '' : String(obj[h]); })]);
  bersihkanCache_(nama);
}

function hapus_(nama, row) {
  sheet_(nama).deleteRow(row);
  bersihkanCache_(nama);
}

/* ---------- Cache server (dipotong-potong agar muat batas 100 KB) ---------- */

function bersihkanCache_(nama) {
  delete MEMO[nama];
  delete MEMO_KEPALA[nama];
  cacheHapus_('sh_' + nama);
}

function cacheSimpan_(kunci, teks) {
  const n = Math.max(1, Math.ceil(teks.length / POTONG));
  if (n > 200) return; // terlalu besar, baca langsung dari sheet saja
  const isi = {};
  for (let i = 0; i < n; i++) isi[kunci + '_' + i] = teks.substr(i * POTONG, POTONG);
  isi[kunci] = String(n);
  try { CacheService.getScriptCache().putAll(isi, CACHE_DETIK); } catch (e) { /* cache penuh: abaikan */ }
}

function cacheAmbil_(kunci) {
  const c = CacheService.getScriptCache();
  const n = Number(c.get(kunci) || 0);
  if (!n) return null;
  const kunciPotong = [];
  for (let i = 0; i < n; i++) kunciPotong.push(kunci + '_' + i);
  const m = c.getAll(kunciPotong);
  let teks = '';
  for (let i = 0; i < n; i++) {
    const v = m[kunciPotong[i]];
    if (v === undefined || v === null) return null;
    teks += v;
  }
  return teks;
}

function cacheHapus_(kunci) {
  const c = CacheService.getScriptCache();
  const n = Number(c.get(kunci) || 0);
  const daftar = [kunci];
  for (let i = 0; i < n; i++) daftar.push(kunci + '_' + i);
  c.removeAll(daftar);
}

function cari_(nama, id, rows) {
  const r = (rows || baca_(nama)).filter(function (x) { return x.ID === id; })[0];
  if (!r) throw galat_('Data tidak ditemukan. Muat ulang halaman.');
  return r;
}

function maxUrut_(rows) {
  return rows.reduce(function (m, r) { return Math.max(m, Number(r.Urutan) || 0); }, 0);
}

/** Tukar urutan dengan tetangga (naik/turun), di dalam grup bila ada. */
function geser_(nama, id, arah, kolomGrup) {
  let rows = baca_(nama);
  const t = cari_(nama, id, rows);
  if (kolomGrup) rows = rows.filter(function (r) { return r[kolomGrup] === t[kolomGrup]; });
  rows.sort(function (a, b) { return Number(a.Urutan || 0) - Number(b.Urutan || 0); });
  const i = rows.indexOf(t);
  const j = arah === 'naik' ? i - 1 : i + 1;
  if (j < 0 || j >= rows.length) return;
  const tmp = rows[i]; rows[i] = rows[j]; rows[j] = tmp;
  rows.forEach(function (r, k) {
    if (Number(r.Urutan) !== k + 1) { r.Urutan = k + 1; ubah_(nama, r); }
  });
}

function configObj_() {
  const o = {};
  CONFIG_DEFAULT.forEach(function (r) { o[r[0]] = r[1]; });
  baca_('Config').forEach(function (r) { o[r.Kunci] = r.Nilai; });
  try { o.predikat = JSON.parse(o.predikat); } catch (e) { o.predikat = PREDIKAT_DEFAULT; }
  if (!Array.isArray(o.predikat) || !o.predikat.length) o.predikat = PREDIKAT_DEFAULT;
  try { o.predikatAkhlak = JSON.parse(o.predikatAkhlak); } catch (e) { o.predikatAkhlak = PREDIKAT_AKHLAK_DEFAULT; }
  try { o.pembukaCapaian = JSON.parse(o.pembukaCapaian); } catch (e) { o.pembukaCapaian = PEMBUKA_DEFAULT; }
  if (!o.pembukaCapaian || typeof o.pembukaCapaian !== 'object') o.pembukaCapaian = PEMBUKA_DEFAULT;
  if (!Array.isArray(o.predikatAkhlak) || !o.predikatAkhlak.length) o.predikatAkhlak = PREDIKAT_AKHLAK_DEFAULT;
  return o;
}

function sesi_(token) {
  if (!token) throw galat_('Sesi berakhir, silakan login kembali.', 'SESI');
  const cache = CacheService.getScriptCache();
  const v = cache.get('tok_' + token);
  if (!v) throw galat_('Sesi berakhir, silakan login kembali.', 'SESI');
  const id = JSON.parse(v).id;
  const u = baca_('Users').filter(function (x) { return x.ID === id; })[0];
  if (!u || u.Aktif !== 'Ya') throw galat_('Akun tidak aktif.', 'SESI');
  cache.put('tok_' + token, v, LAMA_SESI);
  return u;
}

function daftarPeran_(s) {
  return String(s || '').split(',').map(function (p) { return p.trim(); })
    .filter(function (p) { return PERAN.indexOf(p) >= 0; });
}

function punya_(u, peran) { return daftarPeran_(u.Peran).indexOf(peran) >= 0; }

function denganKunci_(fn) {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(20000)) throw galat_('Server sedang sibuk, silakan coba lagi.');
  try { return fn(); } finally { lock.releaseLock(); }
}

function hash_(pw, salt) {
  const b = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, salt + '|' + pw, Utilities.Charset.UTF_8);
  return b.map(function (x) { return ('0' + (x & 0xff).toString(16)).slice(-2); }).join('');
}

function uid_() { return Utilities.getUuid().replace(/-/g, '').slice(0, 10); }

function sekarang_() { return Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm'); }

function teks_(v) {
  if (v instanceof Date) return Utilities.formatDate(v, Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm');
  return v === null || v === undefined ? '' : String(v).trim();
}

function wajib_(v, label) {
  const s = teks_(v);
  if (!s) throw galat_(label + ' wajib diisi.');
  return s;
}

function galat_(pesan, kode) {
  const e = new Error(pesan);
  e.kode = kode || '';
  return e;
}

/** Buang kolom internal (_row) & pastikan aman dikirim ke browser. */
function bersih_(obj) {
  return JSON.parse(JSON.stringify(obj, function (k, v) { return k === '_row' ? undefined : v; }));
}
