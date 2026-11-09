/**
 * Perpustakaan Sekolah — katalog online, sirkulasi pinjam-kembali, denda otomatis, pesan buku, laporan.
 * Google Apps Script + Google Sheets. Dibuat oleh Papicode (papicode.id).
 *
 *   <url web app>             katalog publik + ruang anggota (NIS + PIN)
 *   <url web app>?page=admin  meja sirkulasi petugas (password)
 */

var SH = { cfg: 'Pengaturan', buku: 'Buku', anggota: 'Anggota', pinjam: 'Peminjaman', pesan: 'Pesanan' };
var KOL_BUKU = ['Kode', 'ISBN', 'Judul', 'Penulis', 'Penerbit', 'Tahun', 'Kategori', 'Rak', 'Eksemplar', 'Sinopsis', 'Ditambahkan', 'Aktif'];
var KOL_ANGGOTA = ['NIS', 'Nama', 'Kelas', 'Jenis', 'No HP', 'PIN', 'Aktif'];
var KOL_PINJAM = ['ID', 'Tanggal Pinjam', 'NIS', 'Kode Buku', 'Jatuh Tempo', 'Tanggal Kembali', 'Denda', 'Denda Lunas', 'Diperpanjang', 'Status'];
var KOL_PESAN = ['ID', 'Dibuat', 'NIS', 'Kode Buku', 'Status'];
var TZ = 'Asia/Jakarta';
var HURUF = 'ABCDEFGHJKLMNPQRSTUVWXYZ23456789';

function doGet(e) {
  var p = (e && e.parameter) || {};
  var page = p.page === 'admin' ? 'Admin' : 'Index';
  var t = HtmlService.createTemplateFromFile(page);
  t.urlApp = ScriptApp.getService().getUrl();
  var cfg = bacaPengaturan_();
  return t.evaluate()
    .setTitle((page === 'Admin' ? 'Sirkulasi · ' : 'Katalog · ') + (cfg.nama_perpustakaan || 'Perpustakaan'))
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, viewport-fit=cover')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function include(nama) { return HtmlService.createHtmlOutputFromFile(nama).getContent(); }

// ========================= Setup =========================

function setup() {
  var ss = SpreadsheetApp.getActive();
  var cfg = ss.getSheetByName(SH.cfg) || ss.insertSheet(SH.cfg);
  if (cfg.getLastRow() === 0) {
    var isi = [
      ['Kunci', 'Nilai', 'Keterangan'],
      ['nama_perpustakaan', 'Perpustakaan Cendekia', 'Judul halaman'],
      ['nama_sekolah', 'SMP Negeri 3 Salatiga', 'Nama sekolah / instansi'],
      ['jam_layanan', 'Senin - Jumat, 07.00 - 14.30', 'Teks jam layanan'],
      ['lama_pinjam', '7', 'Lama pinjam (hari)'],
      ['maks_pinjam', '3', 'Buku yang boleh dipinjam bersamaan per anggota'],
      ['denda_per_hari', '500', 'Denda keterlambatan per buku per hari (Rp)'],
      ['denda_maks', '20000', 'Batas denda per buku (Rp)'],
      ['maks_pesan', '2', 'Pesanan buku aktif per anggota'],
      ['password_admin', 'admin123', 'WAJIB DIGANTI. Untuk ?page=admin'],
    ];
    cfg.getRange(1, 1, isi.length, 3).setNumberFormat('@').setValues(isi);
    cfg.getRange('A1:C1').setFontWeight('bold').setBackground('#2b2118').setFontColor('#f3e3c3');
    cfg.setFrozenRows(1);
  }
  [[SH.buku, KOL_BUKU], [SH.anggota, KOL_ANGGOTA], [SH.pinjam, KOL_PINJAM], [SH.pesan, KOL_PESAN]].forEach(function (h) {
    var sh = ss.getSheetByName(h[0]) || ss.insertSheet(h[0]);
    if (sh.getLastRow() === 0) {
      sh.getRange(1, 1, 1, h[1].length).setValues([h[1]]).setFontWeight('bold').setBackground('#2b2118').setFontColor('#f3e3c3');
      sh.setFrozenRows(1);
    }
  });
  ss.getSheetByName(SH.buku).getRange('A:B').setNumberFormat('@');
  ss.getSheetByName(SH.buku).getRange('K:K').setNumberFormat('@');
  ss.getSheetByName(SH.anggota).getRange('A:G').setNumberFormat('@');
  ss.getSheetByName(SH.pinjam).getRange('A:F').setNumberFormat('@');
  ss.getSheetByName(SH.pinjam).getRange('H:J').setNumberFormat('@');
  ss.getSheetByName(SH.pesan).getRange('A:E').setNumberFormat('@');
  rahasia_();
  return 'Setup selesai. Isi Pengaturan, Buku, dan Anggota, lalu Deploy sebagai Web app.';
}

// ========================= Data =========================

function bacaPengaturan_() {
  var sh = SpreadsheetApp.getActive().getSheetByName(SH.cfg), cfg = {};
  if (!sh || sh.getLastRow() < 2) return cfg;
  sh.getRange(2, 1, sh.getLastRow() - 1, 2).getValues().forEach(function (r) { if (r[0]) cfg[String(r[0]).trim()] = teks_(r[1]); });
  return cfg;
}

function teks_(v) {
  if (v instanceof Date) return v.getFullYear() < 1901 ? Utilities.formatDate(v, TZ, 'HH:mm') : Utilities.formatDate(v, TZ, 'yyyy-MM-dd');
  return String(v == null ? '' : v).trim();
}

function aturan_(cfg) {
  return {
    lama: Math.max(1, Number(cfg.lama_pinjam) || 7), maks: Math.max(1, Number(cfg.maks_pinjam) || 3),
    denda: Math.max(0, Number(cfg.denda_per_hari) || 0), dendaMaks: Math.max(0, Number(cfg.denda_maks) || 0), maksPesan: Math.max(0, Number(cfg.maks_pesan) || 2),
  };
}

function bacaBuku_(semua) {
  var sh = SpreadsheetApp.getActive().getSheetByName(SH.buku);
  if (!sh || sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, KOL_BUKU.length).getValues().map(function (r, i) {
    return {
      baris: i + 2, kode: teks_(r[0]).toUpperCase(), isbn: teks_(r[1]), judul: teks_(r[2]), penulis: teks_(r[3]), penerbit: teks_(r[4]), tahun: teks_(r[5]),
      kategori: teks_(r[6]) || 'Umum', rak: teks_(r[7]), eks: Math.max(0, Math.floor(Number(r[8]) || 0)), sinopsis: teks_(r[9]), ditambah: teks_(r[10]), aktif: String(r[11]).toUpperCase() !== 'TIDAK',
    };
  }).filter(function (b) { return b.kode && b.judul && (semua || b.aktif); });
}

function bacaAnggota_() {
  var sh = SpreadsheetApp.getActive().getSheetByName(SH.anggota);
  if (!sh || sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, KOL_ANGGOTA.length).getValues().map(function (r, i) {
    return { baris: i + 2, nis: teks_(r[0]), nama: teks_(r[1]), kelas: teks_(r[2]), jenis: teks_(r[3]) || 'Siswa', hp: teks_(r[4]), pin: teks_(r[5]), aktif: String(r[6]).toUpperCase() !== 'TIDAK' };
  }).filter(function (a) { return a.nis && a.nama; });
}

function bacaPinjam_() {
  var sh = SpreadsheetApp.getActive().getSheetByName(SH.pinjam);
  if (!sh || sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, KOL_PINJAM.length).getValues().map(function (r, i) {
    return {
      baris: i + 2, id: teks_(r[0]), pinjam: teks_(r[1]), nis: teks_(r[2]), kode: teks_(r[3]), tempo: teks_(r[4]), kembali: teks_(r[5]),
      denda: Number(r[6]) || 0, lunas: teks_(r[7]), panjang: Number(r[8]) || 0, status: teks_(r[9]) || 'Dipinjam',
    };
  }).filter(function (p) { return p.id; });
}

function bacaPesan_() {
  var sh = SpreadsheetApp.getActive().getSheetByName(SH.pesan);
  if (!sh || sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, KOL_PESAN.length).getValues().map(function (r, i) {
    return { baris: i + 2, id: teks_(r[0]), dibuat: teks_(r[1]), nis: teks_(r[2]), kode: teks_(r[3]), status: teks_(r[4]) || 'Menunggu' };
  }).filter(function (p) { return p.id; });
}

function hariIni_() { return Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd'); }
function tambahHari_(tgl, n) { return Utilities.formatDate(new Date(new Date(tgl + 'T12:00:00+07:00').getTime() + n * 86400000), TZ, 'yyyy-MM-dd'); }
function selisihHari_(a, b) { return Math.round((new Date(b + 'T12:00:00+07:00') - new Date(a + 'T12:00:00+07:00')) / 86400000); }
function bersih_(v, maks) { return String(v == null ? '' : v).replace(/[\u0000-\u001f<>]/g, '').replace(/\s+/g, ' ').trim().slice(0, maks); }
function acakKode_(n) { var s = ''; for (var i = 0; i < n; i++) s += HURUF.charAt(Math.floor(Math.random() * HURUF.length)); return s; }
function rp_(n) { return 'Rp' + String(Math.round(n)).replace(/\B(?=(\d{3})+(?!\d))/g, '.'); }

/** Denda berjalan: dihitung sampai tanggal kembali, atau sampai hari ini jika belum kembali. */
function dendaPinjam_(p, at) {
  if (p.status === 'Kembali') return p.denda;
  var telat = Math.max(0, selisihHari_(p.tempo, hariIni_()));
  return at.dendaMaks ? Math.min(at.dendaMaks, telat * at.denda) : telat * at.denda;
}

function stok_(bukuList, pinjam, pesan) {
  var dipinjam = {}, antre = {};
  pinjam.forEach(function (p) { if (p.status === 'Dipinjam') dipinjam[p.kode] = (dipinjam[p.kode] || 0) + 1; });
  pesan.forEach(function (p) { if (p.status === 'Menunggu') antre[p.kode] = (antre[p.kode] || 0) + 1; });
  var out = {};
  bukuList.forEach(function (b) { out[b.kode] = { tersedia: Math.max(0, b.eks - (dipinjam[b.kode] || 0)), dipinjam: dipinjam[b.kode] || 0, antre: antre[b.kode] || 0 }; });
  return out;
}

// ========================= Publik =========================

/** Katalog publik: tanpa nama peminjam. */
function getKatalog() {
  var cfg = bacaPengaturan_(), buku = bacaBuku_(), pinjam = bacaPinjam_(), st = stok_(buku, pinjam, bacaPesan_()), at = aturan_(cfg);
  var pop = {}, batas = tambahHari_(hariIni_(), -180);
  pinjam.forEach(function (p) { if (p.pinjam >= batas) pop[p.kode] = (pop[p.kode] || 0) + 1; });
  var kat = {};
  buku.forEach(function (b) { kat[b.kategori] = (kat[b.kategori] || 0) + 1; });
  return {
    nama: cfg.nama_perpustakaan || 'Perpustakaan', sekolah: cfg.nama_sekolah || '', jam: cfg.jam_layanan || '', hariIni: hariIni_(),
    aturan: { lama: at.lama, maks: at.maks, denda: at.denda },
    angka: { judul: buku.length, eksemplar: buku.reduce(function (a, b) { return a + b.eks; }, 0), dipinjam: pinjam.filter(function (p) { return p.status === 'Dipinjam'; }).length, anggota: bacaAnggota_().filter(function (a) { return a.aktif; }).length },
    kategori: Object.keys(kat).sort().map(function (k) { return { nama: k, n: kat[k] }; }),
    buku: buku.map(function (b) {
      return { kode: b.kode, isbn: b.isbn, judul: b.judul, penulis: b.penulis, penerbit: b.penerbit, tahun: b.tahun, kategori: b.kategori, rak: b.rak, eks: b.eks, sinopsis: b.sinopsis, ditambah: b.ditambah, tersedia: st[b.kode].tersedia, antre: st[b.kode].antre, pop: pop[b.kode] || 0 };
    }),
  };
}

function rahasia_() {
  var props = PropertiesService.getScriptProperties(), r = props.getProperty('RAHASIA');
  if (!r) { r = Utilities.getUuid() + Utilities.getUuid(); props.setProperty('RAHASIA', r); }
  return r;
}
function tanda_(isi, extra) { return Utilities.base64EncodeWebSafe(Utilities.computeHmacSha256Signature(isi + '|' + extra, rahasia_())); }
function hashPin_(nis, pin) { return 'h:' + tanda_('pin', nis + ':' + pin); }

/** Masuk anggota dengan NIS + PIN. Token ikut menandatangani hash PIN: ganti PIN = sesi lama batal. */
function masukAnggota(nis, pin) {
  nis = String(nis || '').trim(); pin = String(pin || '').trim();
  var cache = CacheService.getScriptCache(), kc = 'gagal_ang_' + nis.slice(0, 20), n = Number(cache.get(kc) || 0);
  if (n >= 5) throw new Error('Terlalu banyak percobaan. Coba lagi 15 menit lagi.');
  var a = bacaAnggota_().filter(function (x) { return x.nis === nis && x.aktif; })[0];
  if (!a || !a.pin || a.pin !== hashPin_(nis, pin)) { cache.put(kc, String(n + 1), 900); throw new Error('NIS atau PIN salah.'); }
  cache.remove(kc);
  var isi = 'ang.' + nis + '.' + (Date.now() + 4 * 3600000);
  return isi + '.' + tanda_(isi, a.pin);
}

function cekAnggota_(token) {
  var b = String(token || '').split('.');
  if (b.length !== 4 || b[0] !== 'ang') throw new Error('Sesi anggota tidak valid. Silakan masuk lagi.');
  var a = bacaAnggota_().filter(function (x) { return x.nis === b[1] && x.aktif; })[0];
  if (!a || tanda_(b[0] + '.' + b[1] + '.' + b[2], a.pin) !== b[3]) throw new Error('Sesi anggota tidak valid. Silakan masuk lagi.');
  if (Number(b[2]) < Date.now()) throw new Error('Sesi berakhir. Silakan masuk lagi.');
  return a;
}

function getAnggota(token) {
  var a = cekAnggota_(token), at = aturan_(bacaPengaturan_()), hari = hariIni_();
  var nm = {}; bacaBuku_(true).forEach(function (b) { nm[b.kode] = b; });
  var milik = bacaPinjam_().filter(function (p) { return p.nis === a.nis; }).sort(function (x, y) { return x.pinjam < y.pinjam ? 1 : -1; });
  var lihat = function (p) {
    var b = nm[p.kode] || {};
    return { id: p.id, judul: b.judul || p.kode, penulis: b.penulis || '', pinjam: p.pinjam, tempo: p.tempo, kembali: p.kembali, status: p.status, denda: dendaPinjam_(p, at), lunas: p.lunas, panjang: p.panjang, telat: Math.max(0, selisihHari_(p.tempo, p.kembali || hari)) };
  };
  var aktif = milik.filter(function (p) { return p.status === 'Dipinjam'; }).map(lihat);
  return {
    nis: a.nis, nama: a.nama, kelas: a.kelas, jenis: a.jenis, aturan: { lama: at.lama, maks: at.maks, denda: at.denda },
    aktif: aktif, riwayat: milik.filter(function (p) { return p.status === 'Kembali'; }).slice(0, 30).map(lihat),
    dendaBelum: milik.filter(function (p) { return p.status === 'Kembali' && p.denda > 0 && p.lunas !== 'YA'; }).reduce(function (s, p) { return s + p.denda; }, 0) + aktif.reduce(function (s, p) { return s + p.denda; }, 0),
    totalBaca: milik.length,
    pesanan: bacaPesan_().filter(function (p) { return p.nis === a.nis && p.status === 'Menunggu'; }).map(function (p) { return { id: p.id, judul: (nm[p.kode] || {}).judul || p.kode, dibuat: p.dibuat, urutan: urutanPesan_(p) }; }),
  };
}

function urutanPesan_(p) {
  return bacaPesan_().filter(function (x) { return x.kode === p.kode && x.status === 'Menunggu' && (x.dibuat < p.dibuat || (x.dibuat === p.dibuat && x.baris < p.baris)); }).length + 1;
}

/** Anggota memesan buku yang sedang habis. */
function pesanBuku(token, kode) {
  var a = cekAnggota_(token), at = aturan_(bacaPengaturan_());
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var buku = bacaBuku_(), b = buku.filter(function (x) { return x.kode === String(kode || '').toUpperCase(); })[0];
    if (!b) throw new Error('Buku tidak ditemukan.');
    var pinjam = bacaPinjam_(), pesan = bacaPesan_(), st = stok_(buku, pinjam, pesan)[b.kode];
    if (st.tersedia > st.antre) throw new Error('Buku ini masih tersedia di rak ' + (b.rak || '') + '. Langsung pinjam ke petugas.');
    if (pinjam.some(function (p) { return p.nis === a.nis && p.kode === b.kode && p.status === 'Dipinjam'; })) throw new Error('Kamu sedang meminjam buku ini.');
    var mine = pesan.filter(function (p) { return p.nis === a.nis && p.status === 'Menunggu'; });
    if (mine.some(function (p) { return p.kode === b.kode; })) throw new Error('Kamu sudah memesan buku ini.');
    if (mine.length >= at.maksPesan) throw new Error('Maksimal ' + at.maksPesan + ' pesanan aktif.');
    var sh = SpreadsheetApp.getActive().getSheetByName(SH.pesan);
    var row = ['PS-' + acakKode_(5), Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm'), a.nis, b.kode, 'Menunggu'];
    sh.getRange(sh.getLastRow() + 1, 1, 1, KOL_PESAN.length).setNumberFormat('@').setValues([row]);
    SpreadsheetApp.flush();
    return { id: row[0], judul: b.judul, urutan: st.antre + 1 };
  } finally {
    lock.releaseLock();
  }
}

function batalPesan(token, id) {
  var a = cekAnggota_(token), p = bacaPesan_().filter(function (x) { return x.id === id && x.nis === a.nis && x.status === 'Menunggu'; })[0];
  if (!p) throw new Error('Pesanan tidak ditemukan.');
  SpreadsheetApp.getActive().getSheetByName(SH.pesan).getRange(p.baris, 5).setValue('Batal');
  return { id: id };
}

// ========================= Token admin =========================

function masukAdmin(password) {
  var cache = CacheService.getScriptCache(), gagal = Number(cache.get('gagal_admin') || 0);
  if (gagal >= 8) throw new Error('Terlalu banyak percobaan. Tunggu 15 menit.');
  if (String(password || '') !== String(bacaPengaturan_().password_admin || '')) { cache.put('gagal_admin', String(gagal + 1), 900); throw new Error('Password salah.'); }
  cache.remove('gagal_admin');
  var isi = 'admin.' + (Date.now() + 12 * 3600000);
  return isi + '.' + tanda_(isi, bacaPengaturan_().password_admin);
}

/** Password ikut ditandatangani: mengganti password di sheet langsung membatalkan sesi lama. */
function cek_(token) {
  var b = String(token || '').split('.');
  if (b.length !== 3 || b[0] !== 'admin' || tanda_(b[0] + '.' + b[1], bacaPengaturan_().password_admin) !== b[2]) throw new Error('Sesi tidak valid. Silakan masuk lagi.');
  if (Number(b[1]) < Date.now()) throw new Error('Sesi berakhir. Silakan masuk lagi.');
}

// ========================= Sirkulasi =========================

function getSirkulasi(token) {
  cek_(token);
  var cfg = bacaPengaturan_(), at = aturan_(cfg), hari = hariIni_(), buku = bacaBuku_(true), ang = bacaAnggota_(), pinjam = bacaPinjam_(), pesan = bacaPesan_();
  var nb = {}, na = {}; buku.forEach(function (b) { nb[b.kode] = b; }); ang.forEach(function (a) { na[a.nis] = a; });
  var st = stok_(buku, pinjam, pesan);
  var aktif = pinjam.filter(function (p) { return p.status === 'Dipinjam'; });
  var lihat = function (p) {
    var b = nb[p.kode] || {}, a = na[p.nis] || {};
    return { id: p.id, pinjam: p.pinjam, tempo: p.tempo, kode: p.kode, judul: b.judul || p.kode, nis: p.nis, nama: a.nama || p.nis, kelas: a.kelas || '', hp: a.hp || '', denda: dendaPinjam_(p, at), telat: Math.max(0, selisihHari_(p.tempo, hari)), panjang: p.panjang };
  };
  return {
    nama: cfg.nama_perpustakaan || 'Perpustakaan', sekolah: cfg.nama_sekolah || '', hariIni: hari, aturan: at,
    angka: {
      dipinjam: aktif.length, telat: aktif.filter(function (p) { return p.tempo < hari; }).length,
      hariIni: pinjam.filter(function (p) { return p.pinjam === hari; }).length, kembaliHariIni: pinjam.filter(function (p) { return p.kembali === hari; }).length,
      dendaBelum: pinjam.filter(function (p) { return p.status === 'Kembali' && p.denda > 0 && p.lunas !== 'YA'; }).reduce(function (s, p) { return s + p.denda; }, 0),
    },
    aktif: aktif.sort(function (a, b) { return a.tempo < b.tempo ? -1 : 1; }).map(lihat),
    buku: buku.map(function (b) { return { kode: b.kode, judul: b.judul, penulis: b.penulis, rak: b.rak, eks: b.eks, tersedia: st[b.kode].tersedia, antre: st[b.kode].antre, aktif: b.aktif }; }),
    anggota: ang.map(function (a) { return { nis: a.nis, nama: a.nama, kelas: a.kelas, jenis: a.jenis, aktif: a.aktif, punyaPin: !!a.pin }; }),
    pesanan: pesan.filter(function (p) { return p.status === 'Menunggu'; }).map(function (p) {
      return { id: p.id, dibuat: p.dibuat, kode: p.kode, judul: (nb[p.kode] || {}).judul || p.kode, nis: p.nis, nama: (na[p.nis] || {}).nama || p.nis, kelas: (na[p.nis] || {}).kelas || '', hp: (na[p.nis] || {}).hp || '', tersedia: st[p.kode] ? st[p.kode].tersedia : 0, urutan: urutanPesan_(p) };
    }).sort(function (a, b) { return b.tersedia - a.tersedia || (a.dibuat < b.dibuat ? -1 : 1); }),
  };
}

/** Info satu anggota untuk meja sirkulasi: pinjaman aktif, denda, boleh pinjam atau tidak. */
function infoAnggota(token, nis) {
  cek_(token);
  var at = aturan_(bacaPengaturan_()), a = bacaAnggota_().filter(function (x) { return x.nis === String(nis || '').trim(); })[0];
  if (!a) throw new Error('Anggota dengan NIS ' + bersih_(nis, 20) + ' tidak ditemukan.');
  var nb = {}; bacaBuku_(true).forEach(function (b) { nb[b.kode] = b; });
  var milik = bacaPinjam_().filter(function (p) { return p.nis === a.nis; }), hari = hariIni_();
  var aktif = milik.filter(function (p) { return p.status === 'Dipinjam'; });
  var belum = milik.filter(function (p) { return p.status === 'Kembali' && p.denda > 0 && p.lunas !== 'YA'; });
  var blok = !a.aktif ? 'Anggota nonaktif.' : aktif.some(function (p) { return p.tempo < hari; }) ? 'Masih ada buku yang terlambat dikembalikan.' :
    belum.length ? 'Masih ada denda ' + rp_(belum.reduce(function (s, p) { return s + p.denda; }, 0)) + ' yang belum dibayar.' : aktif.length >= at.maks ? 'Sudah meminjam ' + at.maks + ' buku (batas maksimal).' : '';
  return {
    nis: a.nis, nama: a.nama, kelas: a.kelas, jenis: a.jenis, hp: a.hp, aktif: a.aktif, sisaKuota: Math.max(0, at.maks - aktif.length), blok: blok,
    pinjaman: aktif.map(function (p) { return { id: p.id, kode: p.kode, judul: (nb[p.kode] || {}).judul || p.kode, pinjam: p.pinjam, tempo: p.tempo, denda: dendaPinjam_(p, at), telat: Math.max(0, selisihHari_(p.tempo, hari)), panjang: p.panjang }; }),
    dendaBelum: belum.map(function (p) { return { id: p.id, judul: (nb[p.kode] || {}).judul || p.kode, kembali: p.kembali, denda: p.denda }; }),
  };
}

function pinjamBuku(token, nis, kodeList) {
  cek_(token);
  var at = aturan_(bacaPengaturan_());
  var kode = (Array.isArray(kodeList) ? kodeList : [kodeList]).map(function (k) { return String(k || '').trim().toUpperCase(); }).filter(String);
  if (!kode.length) throw new Error('Masukkan kode buku.');
  if (kode.some(function (k, i) { return kode.indexOf(k) !== i; })) throw new Error('Kode buku tidak boleh dobel dalam satu transaksi.');
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var info = infoAnggota(token, nis);
    if (info.blok) throw new Error(info.blok);
    if (kode.length > info.sisaKuota) throw new Error('Sisa kuota pinjam ' + info.nama + ' hanya ' + info.sisaKuota + ' buku.');
    var buku = bacaBuku_(), pinjam = bacaPinjam_(), pesan = bacaPesan_(), st = stok_(buku, pinjam, pesan), hari = hariIni_(), rows = [], hasil = [];
    kode.forEach(function (k) {
      var b = buku.filter(function (x) { return x.kode === k; })[0];
      if (!b) throw new Error('Buku ' + k + ' tidak ditemukan atau nonaktif.');
      if (info.pinjaman.some(function (p) { return p.kode === k; })) throw new Error(info.nama + ' sedang meminjam "' + b.judul + '".');
      if (st[k].tersedia < 1) throw new Error('"' + b.judul + '" sedang dipinjam semua.');
      var antri = pesan.filter(function (p) { return p.kode === k && p.status === 'Menunggu'; }).sort(function (x, y) { return x.dibuat < y.dibuat ? -1 : 1; });
      var milikSendiri = antri.filter(function (p) { return p.nis === info.nis; })[0];
      var didepan = milikSendiri ? antri.indexOf(milikSendiri) : antri.length;
      if (didepan >= st[k].tersedia) throw new Error('"' + b.judul + '" sudah dipesan anggota lain (' + antri.length + ' antrean).');
      if (milikSendiri) SpreadsheetApp.getActive().getSheetByName(SH.pesan).getRange(milikSendiri.baris, 5).setValue('Selesai');
      var id = 'PJ-' + acakKode_(6), tempo = tambahHari_(hari, at.lama);
      rows.push([id, hari, info.nis, k, tempo, '', '', '', '0', 'Dipinjam']);
      hasil.push({ id: id, kode: k, judul: b.judul, tempo: tempo });
      st[k].tersedia--;
    });
    var sh = SpreadsheetApp.getActive().getSheetByName(SH.pinjam);
    sh.getRange(sh.getLastRow() + 1, 1, rows.length, KOL_PINJAM.length).setNumberFormat('@').setValues(rows);
    SpreadsheetApp.flush();
    return { nama: info.nama, buku: hasil };
  } finally {
    lock.releaseLock();
  }
}

function kembalikan(token, id, bayarDenda) {
  cek_(token);
  var at = aturan_(bacaPengaturan_());
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var p = bacaPinjam_().filter(function (x) { return x.id === id; })[0];
    if (!p) throw new Error('Data peminjaman tidak ditemukan.');
    if (p.status !== 'Dipinjam') throw new Error('Buku ini sudah dikembalikan.');
    var denda = dendaPinjam_(p, at), hari = hariIni_();
    SpreadsheetApp.getActive().getSheetByName(SH.pinjam).getRange(p.baris, 6, 1, 5).setValues([[hari, String(denda), denda ? (bayarDenda ? 'YA' : 'BELUM') : '', String(p.panjang), 'Kembali']]);
    SpreadsheetApp.flush();
    var antre = bacaPesan_().filter(function (x) { return x.kode === p.kode && x.status === 'Menunggu'; }).length;
    return { id: id, denda: denda, lunas: !denda || !!bayarDenda, telat: Math.max(0, selisihHari_(p.tempo, hari)), antre: antre };
  } finally {
    lock.releaseLock();
  }
}

function bayarDenda(token, id) {
  cek_(token);
  var p = bacaPinjam_().filter(function (x) { return x.id === id; })[0];
  if (!p || p.status !== 'Kembali' || !(p.denda > 0)) throw new Error('Tidak ada denda untuk data ini.');
  if (p.lunas === 'YA') throw new Error('Denda sudah lunas.');
  SpreadsheetApp.getActive().getSheetByName(SH.pinjam).getRange(p.baris, 8).setValue('YA');
  return { id: id, denda: p.denda };
}

/** Perpanjang sekali, hanya jika belum terlambat dan tidak ada antrean pesanan. */
function perpanjang(token, id) {
  cek_(token);
  var at = aturan_(bacaPengaturan_());
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var p = bacaPinjam_().filter(function (x) { return x.id === id; })[0];
    if (!p || p.status !== 'Dipinjam') throw new Error('Peminjaman aktif tidak ditemukan.');
    if (p.panjang >= 1) throw new Error('Buku ini sudah pernah diperpanjang.');
    if (p.tempo < hariIni_()) throw new Error('Sudah terlambat. Kembalikan dan bayar denda dulu.');
    if (bacaPesan_().some(function (x) { return x.kode === p.kode && x.status === 'Menunggu'; })) throw new Error('Ada anggota lain yang memesan buku ini.');
    var tempo = tambahHari_(p.tempo, at.lama);
    SpreadsheetApp.getActive().getSheetByName(SH.pinjam).getRange(p.baris, 5).setValue(tempo);
    SpreadsheetApp.getActive().getSheetByName(SH.pinjam).getRange(p.baris, 9).setValue('1');
    return { id: id, tempo: tempo };
  } finally {
    lock.releaseLock();
  }
}

/** Petugas mengatur PIN anggota (misal saat anggota lupa PIN). */
function aturPin(token, nis, pin) {
  cek_(token);
  pin = String(pin || '').trim();
  if (!/^\d{4,6}$/.test(pin)) throw new Error('PIN harus 4-6 angka.');
  var a = bacaAnggota_().filter(function (x) { return x.nis === String(nis || '').trim(); })[0];
  if (!a) throw new Error('Anggota tidak ditemukan.');
  SpreadsheetApp.getActive().getSheetByName(SH.anggota).getRange(a.baris, 6).setValue(hashPin_(a.nis, pin));
  return { nis: a.nis, nama: a.nama };
}

function tambahAnggota(token, data) {
  cek_(token);
  data = data || {};
  var nis = String(data.nis || '').replace(/\D/g, ''), nama = bersih_(data.nama, 60), kelas = bersih_(data.kelas, 20), jenis = data.jenis === 'Guru' ? 'Guru' : 'Siswa';
  var hp = String(data.hp || '').replace(/\D/g, '').replace(/^0/, '62'), pin = String(data.pin || '').trim();
  if (!/^\d{3,20}$/.test(nis)) throw new Error('NIS / NIP harus angka.');
  if (nama.length < 3) throw new Error('Isi nama anggota.');
  if (hp && !/^62\d{8,13}$/.test(hp)) throw new Error('Nomor HP tidak valid.');
  if (!/^\d{4,6}$/.test(pin)) throw new Error('PIN harus 4-6 angka.');
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    if (bacaAnggota_().some(function (a) { return a.nis === nis; })) throw new Error('NIS ' + nis + ' sudah terdaftar.');
    var sh = SpreadsheetApp.getActive().getSheetByName(SH.anggota);
    sh.getRange(sh.getLastRow() + 1, 1, 1, KOL_ANGGOTA.length).setNumberFormat('@').setValues([[nis, nama, kelas, jenis, hp, hashPin_(nis, pin), 'YA']]);
    SpreadsheetApp.flush();
    return { nis: nis, nama: nama };
  } finally {
    lock.releaseLock();
  }
}

// ========================= Laporan =========================

function getLaporan(token) {
  cek_(token);
  var at = aturan_(bacaPengaturan_()), hari = hariIni_(), pinjam = bacaPinjam_(), buku = bacaBuku_(true), ang = bacaAnggota_();
  var nb = {}, na = {}; buku.forEach(function (b) { nb[b.kode] = b; }); ang.forEach(function (a) { na[a.nis] = a; });
  var bulan = [], ym = hari.slice(0, 7);
  for (var i = 11; i >= 0; i--) {
    var y = +ym.slice(0, 4), m = +ym.slice(5, 7) - i;
    while (m < 1) { m += 12; y--; }
    var k = y + '-' + ('0' + m).slice(-2);
    bulan.push({ bulan: k, n: pinjam.filter(function (p) { return p.pinjam.slice(0, 7) === k; }).length });
  }
  var hitung = function (kunci) { var o = {}; pinjam.forEach(function (p) { var x = kunci(p); if (x) o[x] = (o[x] || 0) + 1; }); return Object.keys(o).map(function (k) { return { k: k, n: o[k] }; }).sort(function (a, b) { return b.n - a.n; }); };
  var kembali = pinjam.filter(function (p) { return p.status === 'Kembali'; });
  return {
    bulan: bulan,
    populer: hitung(function (p) { return p.kode; }).slice(0, 10).map(function (x) { var b = nb[x.k] || {}; return { judul: b.judul || x.k, penulis: b.penulis || '', n: x.n }; }),
    kelas: hitung(function (p) { return (na[p.nis] || {}).kelas; }).slice(0, 8).map(function (x) { return { kelas: x.k, n: x.n }; }),
    pembaca: hitung(function (p) { return p.nis; }).slice(0, 8).map(function (x) { var a = na[x.k] || {}; return { nama: a.nama || x.k, kelas: a.kelas || '', n: x.n }; }),
    kategori: hitung(function (p) { return (nb[p.kode] || {}).kategori; }).map(function (x) { return { kategori: x.k, n: x.n }; }),
    angka: {
      total: pinjam.length, tepat: kembali.length ? Math.round(kembali.filter(function (p) { return p.kembali <= p.tempo; }).length / kembali.length * 100) : 100,
      dendaMasuk: kembali.filter(function (p) { return p.lunas === 'YA'; }).reduce(function (s, p) { return s + p.denda; }, 0),
      dendaBelum: kembali.filter(function (p) { return p.denda > 0 && p.lunas !== 'YA'; }).reduce(function (s, p) { return s + p.denda; }, 0),
      dendaBerjalan: pinjam.filter(function (p) { return p.status === 'Dipinjam'; }).reduce(function (s, p) { return s + dendaPinjam_(p, at); }, 0),
      tidakPernah: buku.filter(function (b) { return !pinjam.some(function (p) { return p.kode === b.kode; }); }).length,
    },
  };
}

function eksporPinjam(token, dari, sampai) {
  cek_(token);
  var at = aturan_(bacaPengaturan_());
  var sel = function (v) { var s = String(v == null ? '' : v); if (/^[=+\-@]/.test(s)) s = "'" + s; return '"' + s.replace(/"/g, '""') + '"'; };
  var nb = {}, na = {}; bacaBuku_(true).forEach(function (b) { nb[b.kode] = b; }); bacaAnggota_().forEach(function (a) { na[a.nis] = a; });
  var out = [['ID', 'Tanggal Pinjam', 'NIS', 'Nama', 'Kelas', 'Kode Buku', 'Judul', 'Jatuh Tempo', 'Tanggal Kembali', 'Status', 'Denda', 'Denda Lunas'].map(sel).join(';')];
  bacaPinjam_().filter(function (p) { return (!dari || p.pinjam >= dari) && (!sampai || p.pinjam <= sampai); }).forEach(function (p) {
    var a = na[p.nis] || {}, b = nb[p.kode] || {};
    out.push([p.id, p.pinjam, p.nis, a.nama || '', a.kelas || '', p.kode, b.judul || '', p.tempo, p.kembali, p.status, dendaPinjam_(p, at), p.lunas].map(sel).join(';'));
  });
  return out.join('\r\n');
}

// ========================= Data contoh =========================

function buatDataContoh() {
  setup();
  var ss = SpreadsheetApp.getActive(), shB = ss.getSheetByName(SH.buku), shA = ss.getSheetByName(SH.anggota), shP = ss.getSheetByName(SH.pinjam), shQ = ss.getSheetByName(SH.pesan);
  var hari = hariIni_(), s = 3;
  var rnd = function (n) { s = (Math.imul(s, 1103515245) + 12345) >>> 0; return (s >>> 8) % n; };
  var buku = [
    ['Laskar Pelangi', 'Andrea Hirata', 'Bentang Pustaka', 2005, 'Novel', 'A-1', 4, 'Sepuluh anak Belitong dan dua guru yang gigih mempertahankan sekolah kecil mereka.'],
    ['Bumi', 'Tere Liye', 'Gramedia Pustaka Utama', 2014, 'Novel', 'A-1', 3, 'Raib, gadis lima belas tahun, menemukan dunia paralel bersama dua sahabatnya.'],
    ['Negeri 5 Menara', 'Ahmad Fuadi', 'Gramedia Pustaka Utama', 2009, 'Novel', 'A-2', 3, 'Kisah Alif dan sahabatnya di pondok pesantren dengan mantra man jadda wajada.'],
    ['Si Anak Pemberani', 'Tere Liye', 'Republika', 2018, 'Novel', 'A-2', 2, 'Petualangan Eli di sebuah kampung di pedalaman Sumatra.'],
    ['Dilan 1990', 'Pidi Baiq', 'Pastel Books', 2014, 'Novel', 'A-3', 2, 'Kisah cinta remaja SMA di Bandung tahun 1990.'],
    ['Ronggeng Dukuh Paruk', 'Ahmad Tohari', 'Gramedia Pustaka Utama', 1982, 'Sastra', 'B-1', 2, 'Srintil dan dunia ronggeng di sebuah dukuh kecil di Banyumas.'],
    ['Bumi Manusia', 'Pramoedya Ananta Toer', 'Lentera Dipantara', 1980, 'Sastra', 'B-1', 2, 'Minke, pemuda pribumi terpelajar di masa kolonial Hindia Belanda.'],
    ['Aku Ini Binatang Jalang', 'Chairil Anwar', 'Gramedia Pustaka Utama', 1986, 'Sastra', 'B-2', 1, 'Kumpulan puisi lengkap Chairil Anwar.'],
    ['Matematika SMP Kelas VII', 'Tim Kemdikbud', 'Kemdikbud', 2022, 'Pelajaran', 'C-1', 10, 'Buku siswa kurikulum merdeka.'],
    ['IPA Terpadu Kelas VIII', 'Tim Kemdikbud', 'Kemdikbud', 2022, 'Pelajaran', 'C-1', 10, 'Buku siswa kurikulum merdeka.'],
    ['Bahasa Inggris: English for Nusantara', 'Tim Kemdikbud', 'Kemdikbud', 2022, 'Pelajaran', 'C-2', 8, 'Buku siswa kelas VII.'],
    ['Sejarah Indonesia Modern', 'M.C. Ricklefs', 'Serambi', 2008, 'Sejarah', 'D-1', 2, 'Sejarah Indonesia sejak 1200 sampai masa kini.'],
    ['Atlas Indonesia & Dunia', 'Tim Penyusun', 'Erlangga', 2021, 'Referensi', 'E-1', 3, 'Atlas lengkap untuk pelajar.'],
    ['Kamus Besar Bahasa Indonesia', 'Badan Bahasa', 'Balai Pustaka', 2016, 'Referensi', 'E-1', 2, 'Edisi kelima.'],
    ['Filosofi Teras', 'Henry Manampiring', 'Kompas', 2018, 'Pengembangan Diri', 'F-1', 3, 'Filsafat Stoa untuk mental tangguh masa kini.'],
    ['Atomic Habits (Terjemahan)', 'James Clear', 'Gramedia Pustaka Utama', 2019, 'Pengembangan Diri', 'F-1', 2, 'Perubahan kecil yang memberikan hasil luar biasa.'],
    ['Si Juki: Anak Kosan', 'Faza Meonk', 'Bukune', 2016, 'Komik', 'G-1', 2, 'Komik lucu kehidupan Juki di kos-kosan.'],
    ['Petualangan Tintin: Rahasia Kapal Unicorn', 'Hergé', 'Gramedia', 2015, 'Komik', 'G-1', 1, 'Tintin dan Kapten Haddock memburu harta karun.'],
    ['Belajar Coding untuk Remaja', 'Riko Saputra', 'Elex Media', 2021, 'Teknologi', 'H-1', 2, 'Dasar pemrograman dengan Scratch dan Python.'],
    ['Ensiklopedia Sains Anak', 'DK Indonesia', 'Erlangga', 2017, 'Referensi', 'E-2', 2, 'Ratusan fakta sains bergambar.'],
    ['Cantik Itu Luka', 'Eka Kurniawan', 'Gramedia Pustaka Utama', 2002, 'Sastra', 'B-2', 1, 'Saga keluarga di kota fiktif Halimunda.'],
    ['Hujan', 'Tere Liye', 'Gramedia Pustaka Utama', 2016, 'Novel', 'A-3', 2, 'Lail dan Esok di dunia yang berubah setelah bencana besar.'],
  ];
  if (shB.getLastRow() < 2) {
    shB.getRange(2, 1, buku.length, KOL_BUKU.length).setValues(buku.map(function (b, i) {
      return ['B' + ('000' + (i + 1)).slice(-4), '978602' + (3000000 + i * 4111), b[0], b[1], b[2], b[3], b[4], b[5], b[6], b[7], tambahHari_(hari, -400 + i * 17), 'YA'];
    }));
  }
  var nama = ['Alya Putri Ramadhani', 'Bima Satria', 'Citra Ayu Lestari', 'Dafa Pratama', 'Eka Nurhaliza', 'Farel Aditya', 'Gita Maharani', 'Hafidz Ramadhan', 'Intan Permatasari', 'Joko Susilo',
    'Kirana Salsabila', 'Lutfi Hakim', 'Maya Anggraini', 'Naufal Rizky', 'Oktavia Sari', 'Putra Wijaya', 'Qonita Azzahra', 'Raka Mahendra', 'Salsa Nabila', 'Tegar Prasetyo',
    'Umi Kulsum', 'Vino Alvaro', 'Wulan Dari', 'Yusuf Maulana'];
  var kelas = ['7A', '7B', '7C', '8A', '8B', '8C', '9A', '9B'];
  if (shA.getLastRow() < 2) {
    var rowsA = nama.map(function (n, i) { var nis = String(2024001 + i); return [nis, n, kelas[i % kelas.length], 'Siswa', '62813' + (5000000 + i * 3771), hashPin_(nis, '1234'), 'YA']; });
    rowsA.push(['198705122010', 'Dra. Sri Wahyuni', 'Guru B. Indonesia', 'Guru', '6281390001122', hashPin_('198705122010', '1234'), 'YA']);
    rowsA.push(['199001022015', 'Agus Setiawan, S.Pd.', 'Guru Matematika', 'Guru', '6281390003344', hashPin_('199001022015', '1234'), 'YA']);
    shA.getRange(2, 1, rowsA.length, KOL_ANGGOTA.length).setNumberFormat('@').setValues(rowsA);
  }
  var at = aturan_(bacaPengaturan_()), rows = [], dipegang = {}, bobot = [0, 0, 0, 1, 1, 1, 2, 2, 4, 14, 14, 15, 15, 21, 2, 3, 4, 5, 6, 16, 17, 18, 21, 7, 9, 12, 19];
  // Riwayat 11 bulan terakhir, makin dekat makin ramai
  for (var d = -330; d <= 0; d++) {
    var tgl = tambahHari_(hari, d), dow = new Date(tgl + 'T12:00:00+07:00').getDay();
    if (dow === 0 || dow === 6) continue;
    var n = rnd(d > -60 ? 5 : 3) + (d > -60 ? 1 : 0);
    for (var k = 0; k < n; k++) {
      var nis = String(2024001 + rnd(nama.length)), bi = bobot[rnd(bobot.length)], kode = 'B' + ('000' + (bi + 1)).slice(-4);
      var sedang = (dipegang[kode] || []).filter(function (x) { return x.sampai > tgl; });
      if (sedang.length >= buku[bi][6] || sedang.some(function (x) { return x.nis === nis; })) continue;
      var tempo = tambahHari_(tgl, at.lama), lama = rnd(10) === 0 ? at.lama + 1 + rnd(6) : 2 + rnd(at.lama - 1), kembali = tambahHari_(tgl, lama);
      var aktif = kembali > hari || (d > -12 && rnd(3) === 0);
      if (aktif && (rows.filter(function (r) { return r[2] === nis && r[9] === 'Dipinjam'; }).length >= 2)) continue;
      var telat = Math.max(0, selisihHari_(tempo, kembali)), denda = Math.min(at.dendaMaks, telat * at.denda);
      rows.push(['PJ-' + acakKode_(6), tgl, nis, kode, tempo, aktif ? '' : kembali, aktif ? '' : String(denda), aktif || !denda ? '' : (rnd(4) ? 'YA' : 'BELUM'), '0', aktif ? 'Dipinjam' : 'Kembali']);
      (dipegang[kode] = dipegang[kode] || []).push({ nis: nis, sampai: aktif ? '9999' : kembali });
    }
  }
  shP.getRange(shP.getLastRow() + 1, 1, rows.length, KOL_PINJAM.length).setNumberFormat('@').setValues(rows);
  SpreadsheetApp.flush();
  // Pesanan contoh untuk buku yang sedang habis
  var habis = bacaBuku_().filter(function (b) { var st = stok_(bacaBuku_(), bacaPinjam_(), [])[b.kode]; return st.tersedia === 0; }).slice(0, 2);
  habis.forEach(function (b, i) {
    shQ.getRange(shQ.getLastRow() + 1, 1, 1, KOL_PESAN.length).setNumberFormat('@').setValues([['PS-' + acakKode_(5), tambahHari_(hari, -2 + i) + ' 0' + (8 + i) + ':15', String(2024005 + i * 7), b.kode, 'Menunggu']]);
  });
  SpreadsheetApp.flush();
  return buku.length + ' judul buku, ' + (nama.length + 2) + ' anggota, dan ' + rows.length + ' peminjaman contoh dibuat.';
}
