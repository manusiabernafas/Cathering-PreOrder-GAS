/**
 * Katering Pre-Order — landing page menu harian, pesan H-1 dengan kuota porsi, rekap dapur, label & rute antar.
 * Google Apps Script + Google Sheets. Dibuat oleh Papicode (papicode.id).
 *
 *   <url web app>             landing page + menu + keranjang + cek pesanan
 *   <url web app>?page=admin  panel dapur / admin (password)
 */

var SH = { cfg: 'Pengaturan', menu: 'Menu', area: 'Area', order: 'Pesanan' };
var KOL_MENU = ['Tanggal', 'Kode', 'Nama Menu', 'Kategori', 'Harga', 'Kuota', 'Deskripsi', 'Tag', 'Aktif'];
var KOL_AREA = ['Kode', 'Nama Area', 'Ongkir', 'Aktif'];
var KOL_ORDER = ['ID', 'Dibuat', 'Nama', 'No HP', 'Area', 'Alamat', 'Catatan', 'Item', 'Subtotal', 'Ongkir', 'Total', 'Metode', 'Bayar', 'Status'];
var METODE = ['Transfer', 'QRIS', 'COD'];
var TZ = 'Asia/Jakarta';
var HURUF = 'ABCDEFGHJKLMNPQRSTUVWXYZ23456789';

function doGet(e) {
  var p = (e && e.parameter) || {};
  var page = p.page === 'admin' ? 'Admin' : 'Index';
  var t = HtmlService.createTemplateFromFile(page);
  t.urlApp = ScriptApp.getService().getUrl();
  var cfg = bacaPengaturan_();
  return t.evaluate()
    .setTitle((page === 'Admin' ? 'Dapur · ' : '') + (cfg.nama_usaha || 'Katering'))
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
      ['nama_usaha', 'Dapur Bu Ratmi', 'Nama katering'],
      ['tagline', 'Masakan rumahan, dimasak pagi, diantar siang.', 'Kalimat pendek di landing page'],
      ['kota', 'Semarang', 'Kota layanan'],
      ['wa_admin', '6281234567890', 'Nomor WA admin (format 62...)'],
      ['jam_tutup', '20:00', 'Pesanan untuk besok ditutup jam ini (H-1)'],
      ['maks_hari', '7', 'Bisa pesan sampai sekian hari ke depan'],
      ['jam_antar', '10:30 - 12:30', 'Teks jam pengantaran'],
      ['rekening', 'BCA 1234567890 a.n. Ratmi Lestari', 'Tujuan transfer'],
      ['minimal_porsi', '1', 'Minimal porsi per tanggal antar'],
      ['password_admin', 'admin123', 'WAJIB DIGANTI. Untuk ?page=admin'],
    ];
    cfg.getRange(1, 1, isi.length, 3).setNumberFormat('@').setValues(isi);
    cfg.getRange('A1:C1').setFontWeight('bold').setBackground('#1f3a2e').setFontColor('#ffe08a');
    cfg.setFrozenRows(1);
  }
  [[SH.menu, KOL_MENU], [SH.area, KOL_AREA], [SH.order, KOL_ORDER]].forEach(function (h) {
    var sh = ss.getSheetByName(h[0]) || ss.insertSheet(h[0]);
    if (sh.getLastRow() === 0) {
      sh.getRange(1, 1, 1, h[1].length).setValues([h[1]]).setFontWeight('bold').setBackground('#1f3a2e').setFontColor('#ffe08a');
      sh.setFrozenRows(1);
    }
  });
  ss.getSheetByName(SH.menu).getRange('A:D').setNumberFormat('@');
  ss.getSheetByName(SH.menu).getRange('G:I').setNumberFormat('@');
  ss.getSheetByName(SH.area).getRange('A:B').setNumberFormat('@');
  ss.getSheetByName(SH.order).getRange('A:H').setNumberFormat('@');
  ss.getSheetByName(SH.order).getRange('L:N').setNumberFormat('@');
  rahasia_();
  return 'Setup selesai. Isi Pengaturan, Area, dan Menu, lalu Deploy sebagai Web app.';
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

function bacaMenu_(semua) {
  var sh = SpreadsheetApp.getActive().getSheetByName(SH.menu);
  if (!sh || sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, KOL_MENU.length).getValues().map(function (r, i) {
    return { baris: i + 2, tanggal: teks_(r[0]), kode: teks_(r[1]).toUpperCase(), nama: teks_(r[2]), kategori: teks_(r[3]) || 'Menu', harga: Number(r[4]) || 0, kuota: Math.max(0, Math.floor(Number(r[5]) || 0)),
      deskripsi: teks_(r[6]), tag: teks_(r[7]).split(',').map(function (x) { return x.trim(); }).filter(String), aktif: String(r[8]).toUpperCase() !== 'TIDAK' };
  }).filter(function (m) { return m.tanggal && m.kode && m.nama && m.harga > 0 && (semua || m.aktif); });
}

function bacaArea_() {
  var sh = SpreadsheetApp.getActive().getSheetByName(SH.area);
  if (!sh || sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, KOL_AREA.length).getValues().map(function (r) { return { kode: teks_(r[0]).toUpperCase(), nama: teks_(r[1]), ongkir: Number(r[2]) || 0, aktif: String(r[3]).toUpperCase() !== 'TIDAK' }; })
    .filter(function (a) { return a.kode && a.nama && a.aktif; });
}

function bacaOrder_() {
  var sh = SpreadsheetApp.getActive().getSheetByName(SH.order);
  if (!sh || sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, KOL_ORDER.length).getValues().map(function (r, i) {
    var it = []; try { it = JSON.parse(r[7] || '[]'); } catch (e) {}
    return { baris: i + 2, id: teks_(r[0]), dibuat: teks_(r[1]), nama: teks_(r[2]), hp: teks_(r[3]), area: teks_(r[4]), alamat: teks_(r[5]), catatan: teks_(r[6]), item: it,
      subtotal: Number(r[8]) || 0, ongkir: Number(r[9]) || 0, total: Number(r[10]) || 0, metode: teks_(r[11]), bayar: teks_(r[12]) || 'Belum', status: teks_(r[13]) || 'Baru' };
  }).filter(function (o) { return o.id; });
}

function hariIni_() { return Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd'); }
function jamKini_() { return Utilities.formatDate(new Date(), TZ, 'HH:mm'); }
function tambahHari_(tgl, n) { return Utilities.formatDate(new Date(new Date(tgl + 'T12:00:00+07:00').getTime() + n * 86400000), TZ, 'yyyy-MM-dd'); }
function bersih_(v, maks) { return String(v == null ? '' : v).replace(/[\u0000-\u001f<>]/g, '').replace(/\s+/g, ' ').trim().slice(0, maks); }
function acakKode_(n) { var s = ''; for (var i = 0; i < n; i++) s += HURUF.charAt(Math.floor(Math.random() * HURUF.length)); return s; }
function rp_(n) { return 'Rp' + String(Math.round(n)).replace(/\B(?=(\d{3})+(?!\d))/g, '.'); }
function jamTutup_(cfg) { return /^\d{2}:\d{2}$/.test(cfg.jam_tutup || '') ? cfg.jam_tutup : '20:00'; }

/** Tanggal antar terdekat yang masih bisa dipesan: besok (sebelum jam tutup) atau lusa. */
function tanggalBuka_(cfg) { return jamKini_() < jamTutup_(cfg) ? tambahHari_(hariIni_(), 1) : tambahHari_(hariIni_(), 2); }
function bisaPesan_(tgl, cfg) { return tgl >= tanggalBuka_(cfg) && tgl <= tambahHari_(hariIni_(), Math.max(1, Number(cfg.maks_hari) || 7)); }

/** Porsi terpakai per tanggal|kode dari pesanan yang tidak dibatalkan. */
function terpakai_(orders) {
  var o = {};
  orders.forEach(function (x) { if (x.status === 'Dibatalkan') return; x.item.forEach(function (i) { var k = i.tanggal + '|' + i.kode; o[k] = (o[k] || 0) + i.qty; }); });
  return o;
}

// ========================= Publik =========================

function getLanding() {
  var cfg = bacaPengaturan_(), hari = hariIni_(), orders = bacaOrder_(), pakai = terpakai_(orders), buka = tanggalBuka_(cfg), maks = tambahHari_(hari, Math.max(1, Number(cfg.maks_hari) || 7));
  var menu = bacaMenu_().filter(function (m) { return m.tanggal >= hari && m.tanggal <= maks; });
  var tanggal = menu.map(function (m) { return m.tanggal; }).filter(function (t, i, a) { return a.indexOf(t) === i; }).sort();
  var bulan = hari.slice(0, 7), porsiBulan = 0, pelanggan = {};
  orders.forEach(function (o) { if (o.status === 'Dibatalkan') return; pelanggan[o.hp] = 1; o.item.forEach(function (i) { if (i.tanggal.slice(0, 7) === bulan && i.tanggal <= hari) porsiBulan += i.qty; }); });
  var batas = tambahHari_(buka, -1) + 'T' + jamTutup_(cfg) + ':00+07:00';
  return {
    nama: cfg.nama_usaha || 'Katering', tagline: cfg.tagline || '', kota: cfg.kota || '', wa: String(cfg.wa_admin || '').replace(/\D/g, ''), jamAntar: cfg.jam_antar || '', jamTutup: jamTutup_(cfg),
    rekening: cfg.rekening || '', minimal: Math.max(1, Number(cfg.minimal_porsi) || 1), hariIni: hari, tanggalBuka: buka, batasMs: new Date(batas).getTime(), sekarangMs: Date.now(), metode: METODE,
    area: bacaArea_().map(function (a) { return { kode: a.kode, nama: a.nama, ongkir: a.ongkir }; }),
    hari: tanggal.map(function (t) {
      return { tanggal: t, buka: bisaPesan_(t, cfg), menu: menu.filter(function (m) { return m.tanggal === t; }).map(function (m) {
        return { kode: m.kode, nama: m.nama, kategori: m.kategori, harga: m.harga, deskripsi: m.deskripsi, tag: m.tag, kuota: m.kuota, sisa: Math.max(0, m.kuota - (pakai[t + '|' + m.kode] || 0)) };
      }) };
    }),
    angka: { porsiBulan: porsiBulan, pelanggan: Object.keys(pelanggan).length, menu: bacaMenu_().map(function (m) { return m.nama; }).filter(function (n, i, a) { return a.indexOf(n) === i; }).length },
  };
}

function pesan(data) {
  data = data || {};
  if (data.situs) throw new Error('Permintaan ditolak.'); // honeypot
  var cfg = bacaPengaturan_(), area = bacaArea_().filter(function (a) { return a.kode === String(data.area || '').toUpperCase(); })[0];
  var nama = bersih_(data.nama, 60), hp = String(data.hp || '').replace(/\D/g, '').replace(/^0/, '62'), alamat = bersih_(data.alamat, 200), cat = bersih_(data.catatan, 200);
  var metode = METODE.indexOf(data.metode) >= 0 ? data.metode : '';
  if (nama.length < 3) throw new Error('Isi nama pemesan.');
  if (!/^62\d{8,13}$/.test(hp)) throw new Error('Nomor WhatsApp tidak valid.');
  if (!area) throw new Error('Pilih area pengantaran.');
  if (alamat.length < 10) throw new Error('Alamat antar terlalu singkat. Sertakan patokan.');
  if (!metode) throw new Error('Pilih metode pembayaran.');
  var items = Array.isArray(data.items) ? data.items : [];
  if (!items.length) throw new Error('Keranjang masih kosong.');
  if (items.length > 40) throw new Error('Terlalu banyak item dalam satu pesanan.');
  var cache = CacheService.getScriptCache(), kc = 'pesan_' + hp, n = Number(cache.get(kc) || 0);
  if (n >= 6) throw new Error('Terlalu banyak pesanan dari nomor ini. Hubungi admin lewat WhatsApp.');
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var menu = {}, orders = bacaOrder_(), pakai = terpakai_(orders), out = [], gabung = {};
    bacaMenu_().forEach(function (m) { menu[m.tanggal + '|' + m.kode] = m; });
    items.forEach(function (it) {
      var t = String(it.tanggal || ''), k = String(it.kode || '').toUpperCase(), q = Math.floor(Number(it.qty));
      var m = menu[t + '|' + k];
      if (!m) throw new Error('Menu ' + bersih_(k, 10) + ' tidak tersedia di tanggal ' + bersih_(t, 10) + '.');
      if (!bisaPesan_(t, cfg)) throw new Error('Pesanan untuk ' + t + ' sudah ditutup (batas H-1 jam ' + jamTutup_(cfg) + ').');
      if (!(q >= 1 && q <= 50)) throw new Error('Jumlah ' + m.nama + ' harus 1 - 50 porsi.');
      gabung[t + '|' + k] = (gabung[t + '|' + k] || 0) + q;
    });
    Object.keys(gabung).forEach(function (key) {
      var m = menu[key], q = gabung[key], sisa = m.kuota - (pakai[key] || 0);
      if (q > sisa) throw new Error(sisa > 0 ? m.nama + ' (' + m.tanggal + ') tinggal ' + sisa + ' porsi.' : m.nama + ' (' + m.tanggal + ') sudah habis.');
      out.push({ tanggal: m.tanggal, kode: m.kode, nama: m.nama, harga: m.harga, qty: q, subtotal: m.harga * q });
    });
    out.sort(function (a, b) { return a.tanggal === b.tanggal ? (a.kode < b.kode ? -1 : 1) : (a.tanggal < b.tanggal ? -1 : 1); });
    var hariAntar = out.map(function (i) { return i.tanggal; }).filter(function (t, i, a) { return a.indexOf(t) === i; });
    var minimal = Math.max(1, Number(cfg.minimal_porsi) || 1);
    hariAntar.forEach(function (t) { var q = out.filter(function (i) { return i.tanggal === t; }).reduce(function (a, i) { return a + i.qty; }, 0); if (q < minimal) throw new Error('Minimal ' + minimal + ' porsi per tanggal antar.'); });
    var sub = out.reduce(function (a, i) { return a + i.subtotal; }, 0), ongkir = area.ongkir * hariAntar.length, ada = {}, id;
    orders.forEach(function (o) { ada[o.id] = 1; });
    do { id = 'KT-' + acakKode_(5); } while (ada[id]);
    var sh = SpreadsheetApp.getActive().getSheetByName(SH.order);
    sh.getRange(sh.getLastRow() + 1, 1, 1, KOL_ORDER.length).setNumberFormat('@').setValues([[
      id, Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm'), nama, hp, area.kode, alamat, cat, JSON.stringify(out), String(sub), String(ongkir), String(sub + ongkir), metode, 'Belum', 'Baru',
    ]]);
    SpreadsheetApp.flush();
    cache.put(kc, String(n + 1), 3600);
    return { id: id, nama: nama, item: out, subtotal: sub, ongkir: ongkir, total: sub + ongkir, hariAntar: hariAntar.length, metode: metode, area: area.nama,
      rekening: metode === 'Transfer' ? cfg.rekening || '' : '', wa: String(cfg.wa_admin || '').replace(/\D/g, '') };
  } finally {
    lock.releaseLock();
  }
}

/** Cek pesanan: kode + 4 digit terakhir HP. Alamat dan nomor HP tidak dikirim balik. */
function cekPesanan(id, empat) {
  id = String(id || '').trim().toUpperCase(); empat = String(empat || '').replace(/\D/g, '');
  var cache = CacheService.getScriptCache(), kc = 'cek_' + id.slice(0, 20), n = Number(cache.get(kc) || 0);
  if (n >= 6) throw new Error('Terlalu banyak percobaan. Coba lagi 15 menit lagi.');
  var o = bacaOrder_().filter(function (x) { return x.id === id; })[0];
  if (!o || empat.length !== 4 || o.hp.slice(-4) !== empat) { cache.put(kc, String(n + 1), 900); throw new Error('Kode pesanan atau 4 digit HP tidak cocok.'); }
  var a = bacaArea_().filter(function (x) { return x.kode === o.area; })[0];
  return { id: o.id, nama: o.nama.split(' ')[0], dibuat: o.dibuat, item: o.item, subtotal: o.subtotal, ongkir: o.ongkir, total: o.total, metode: o.metode, bayar: o.bayar, status: o.status, area: a ? a.nama : o.area };
}

// ========================= Token admin =========================

function rahasia_() {
  var props = PropertiesService.getScriptProperties(), r = props.getProperty('RAHASIA');
  if (!r) { r = Utilities.getUuid() + Utilities.getUuid(); props.setProperty('RAHASIA', r); }
  return r;
}
function tanda_(isi, extra) { return Utilities.base64EncodeWebSafe(Utilities.computeHmacSha256Signature(isi + '|' + extra, rahasia_())); }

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

// ========================= Dapur / admin =========================

/** Rekap satu tanggal antar: total porsi per menu, daftar antar per area, label per pesanan. */
function getDapur(token, tanggal) {
  cek_(token);
  var cfg = bacaPengaturan_(), hari = hariIni_();
  if (!/^\d{4}-\d{2}-\d{2}$/.test(String(tanggal || ''))) tanggal = jamKini_() < '14:00' ? hari : tambahHari_(hari, 1);
  var area = {}; bacaArea_().forEach(function (a) { area[a.kode] = a; });
  var orders = bacaOrder_().filter(function (o) { return o.status !== 'Dibatalkan' && o.item.some(function (i) { return i.tanggal === tanggal; }); });
  var menu = bacaMenu_(true).filter(function (m) { return m.tanggal === tanggal; }), porsi = {};
  orders.forEach(function (o) { o.item.forEach(function (i) { if (i.tanggal === tanggal) porsi[i.kode] = (porsi[i.kode] || 0) + i.qty; }); });
  var antar = orders.map(function (o) {
    var it = o.item.filter(function (i) { return i.tanggal === tanggal; });
    return { id: o.id, nama: o.nama, hp: o.hp, area: o.area, areaNama: (area[o.area] || {}).nama || o.area, alamat: o.alamat, catatan: o.catatan, item: it, porsi: it.reduce(function (a, i) { return a + i.qty; }, 0), metode: o.metode, bayar: o.bayar, status: o.status, total: o.total };
  }).sort(function (a, b) { return a.area === b.area ? (a.nama < b.nama ? -1 : 1) : (a.area < b.area ? -1 : 1); });
  var tanggalAda = bacaMenu_(true).map(function (m) { return m.tanggal; }).filter(function (t, i, a) { return a.indexOf(t) === i && t >= tambahHari_(hari, -14); }).sort();
  return {
    nama: cfg.nama_usaha || 'Katering', hariIni: hari, tanggal: tanggal, jamAntar: cfg.jam_antar || '', tanggalAda: tanggalAda,
    menu: menu.map(function (m) { return { kode: m.kode, nama: m.nama, kategori: m.kategori, harga: m.harga, kuota: m.kuota, porsi: porsi[m.kode] || 0, aktif: m.aktif }; }),
    totalPorsi: Object.keys(porsi).reduce(function (a, k) { return a + porsi[k]; }, 0), antar: antar,
    perArea: Object.keys(area).map(function (k) { var x = antar.filter(function (a) { return a.area === k; }); return { kode: k, nama: area[k].nama, pesanan: x.length, porsi: x.reduce(function (a, b) { return a + b.porsi; }, 0) }; }).filter(function (a) { return a.pesanan; }),
    belumBayar: antar.filter(function (a) { return a.bayar !== 'Lunas' && a.metode !== 'COD'; }).length,
  };
}

function getPesanan(token, filter) {
  cek_(token);
  filter = filter || {};
  var area = {}; bacaArea_().forEach(function (a) { area[a.kode] = a.nama; });
  var q = String(filter.q || '').toLowerCase();
  return bacaOrder_().filter(function (o) {
    return (!filter.status || o.status === filter.status) && (!filter.bayar || o.bayar === filter.bayar) && (!q || (o.id + ' ' + o.nama + ' ' + o.hp).toLowerCase().indexOf(q) >= 0);
  }).sort(function (a, b) { return a.dibuat < b.dibuat ? 1 : -1; }).slice(0, 80).map(function (o) {
    return { id: o.id, dibuat: o.dibuat, nama: o.nama, hp: o.hp, area: area[o.area] || o.area, alamat: o.alamat, catatan: o.catatan, item: o.item, subtotal: o.subtotal, ongkir: o.ongkir, total: o.total, metode: o.metode, bayar: o.bayar, status: o.status,
      tanggal: o.item.map(function (i) { return i.tanggal; }).filter(function (t, i, a) { return a.indexOf(t) === i; }) };
  });
}

function setPesanan(token, id, aksi) {
  cek_(token);
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var o = bacaOrder_().filter(function (x) { return x.id === id; })[0];
    if (!o) throw new Error('Pesanan tidak ditemukan.');
    if (o.status === 'Dibatalkan') throw new Error('Pesanan ini sudah dibatalkan.');
    var sh = SpreadsheetApp.getActive().getSheetByName(SH.order);
    if (aksi === 'lunas') { if (o.bayar === 'Lunas') throw new Error('Sudah lunas.'); sh.getRange(o.baris, 13, 1, 2).setValues([['Lunas', 'Dikonfirmasi']]); }
    else if (aksi === 'konfirmasi') { if (o.status === 'Dikonfirmasi') throw new Error('Sudah dikonfirmasi.'); sh.getRange(o.baris, 14).setValue('Dikonfirmasi'); }
    else if (aksi === 'batal') {
      if (o.item.every(function (i) { return i.tanggal <= hariIni_(); })) throw new Error('Pesanan yang sudah diantar tidak bisa dibatalkan.');
      sh.getRange(o.baris, 14).setValue('Dibatalkan');
    } else throw new Error('Aksi tidak valid.');
    SpreadsheetApp.flush();
    var b = bacaOrder_().filter(function (x) { return x.id === id; })[0];
    return { id: id, bayar: b.bayar, status: b.status };
  } finally {
    lock.releaseLock();
  }
}

function setKuota(token, tanggal, kode, kuota, aktif) {
  cek_(token);
  var m = bacaMenu_(true).filter(function (x) { return x.tanggal === tanggal && x.kode === kode; })[0];
  if (!m) throw new Error('Menu tidak ditemukan.');
  var k = Math.floor(Number(kuota));
  var dipakai = terpakai_(bacaOrder_())[tanggal + '|' + kode] || 0;
  if (!(k >= 0 && k <= 5000)) throw new Error('Kuota 0 - 5000.');
  if (k < dipakai) throw new Error('Sudah dipesan ' + dipakai + ' porsi, kuota tidak boleh lebih kecil.');
  var sh = SpreadsheetApp.getActive().getSheetByName(SH.menu);
  sh.getRange(m.baris, 6).setValue(k);
  sh.getRange(m.baris, 9).setValue(aktif === false ? 'TIDAK' : 'YA');
  return { kode: kode, kuota: k, aktif: aktif !== false };
}

/** Salin menu satu tanggal ke tanggal lain (memudahkan menyusun menu mingguan). */
function salinMenu(token, dari, ke) {
  cek_(token);
  if (!/^\d{4}-\d{2}-\d{2}$/.test(String(ke)) || ke < hariIni_()) throw new Error('Tanggal tujuan tidak valid.');
  var src = bacaMenu_(true).filter(function (m) { return m.tanggal === dari; });
  if (!src.length) throw new Error('Tidak ada menu di tanggal sumber.');
  if (bacaMenu_(true).some(function (m) { return m.tanggal === ke; })) throw new Error('Tanggal tujuan sudah punya menu.');
  var sh = SpreadsheetApp.getActive().getSheetByName(SH.menu);
  sh.getRange(sh.getLastRow() + 1, 1, src.length, KOL_MENU.length).setNumberFormat('@').setValues(src.map(function (m) { return [ke, m.kode, m.nama, m.kategori, String(m.harga), String(m.kuota), m.deskripsi, m.tag.join(', '), m.aktif ? 'YA' : 'TIDAK']; }));
  return { ke: ke, jumlah: src.length };
}

function getLaporan(token) {
  cek_(token);
  var hari = hariIni_(), dari = tambahHari_(hari, -29), orders = bacaOrder_().filter(function (o) { return o.status !== 'Dibatalkan'; });
  var perHari = [], t = dari, area = {}; bacaArea_().forEach(function (a) { area[a.kode] = a.nama; });
  while (t <= hari) {
    var tt = t, porsi = 0, omzet = 0;
    orders.forEach(function (o) { o.item.forEach(function (i) { if (i.tanggal === tt) { porsi += i.qty; omzet += i.subtotal; } }); });
    perHari.push({ tanggal: t, porsi: porsi, omzet: omzet });
    t = tambahHari_(t, 1);
  }
  var menu = {}, ar = {}, pel = {};
  orders.forEach(function (o) {
    var dlm = o.item.filter(function (i) { return i.tanggal >= dari && i.tanggal <= hari; });
    if (!dlm.length) return;
    dlm.forEach(function (i) { var m = menu[i.nama] || (menu[i.nama] = { nama: i.nama, porsi: 0, omzet: 0 }); m.porsi += i.qty; m.omzet += i.subtotal; });
    var a = ar[o.area] || (ar[o.area] = { nama: area[o.area] || o.area, pesanan: 0 }); a.pesanan++;
    var p = pel[o.hp] || (pel[o.hp] = { nama: o.nama, pesanan: 0, total: 0 }); p.pesanan++; p.total += o.total;
  });
  var semua = bacaOrder_();
  return {
    perHari: perHari,
    angka: {
      omzet: perHari.reduce(function (a, d) { return a + d.omzet; }, 0), porsi: perHari.reduce(function (a, d) { return a + d.porsi; }, 0),
      pesanan: Object.keys(pel).reduce(function (a, k) { return a + pel[k].pesanan; }, 0), pelanggan: Object.keys(pel).length,
      belumBayar: semua.filter(function (o) { return o.status !== 'Dibatalkan' && o.bayar !== 'Lunas'; }).reduce(function (a, o) { return a + o.total; }, 0),
      batal: semua.filter(function (o) { return o.status === 'Dibatalkan'; }).length,
    },
    menu: Object.keys(menu).map(function (k) { return menu[k]; }).sort(function (a, b) { return b.porsi - a.porsi; }).slice(0, 8),
    area: Object.keys(ar).map(function (k) { return ar[k]; }).sort(function (a, b) { return b.pesanan - a.pesanan; }),
    pelanggan: Object.keys(pel).map(function (k) { return pel[k]; }).sort(function (a, b) { return b.total - a.total; }).slice(0, 8),
  };
}

function eksporPesanan(token, tanggal) {
  cek_(token);
  var sel = function (v) { var s = String(v == null ? '' : v); if (/^[=+\-@]/.test(s)) s = "'" + s; return '"' + s.replace(/"/g, '""') + '"'; };
  var area = {}; bacaArea_().forEach(function (a) { area[a.kode] = a.nama; });
  var out = [['ID', 'Dibuat', 'Tanggal Antar', 'Nama', 'No HP', 'Area', 'Alamat', 'Menu', 'Porsi', 'Subtotal Item', 'Metode', 'Bayar', 'Status', 'Catatan'].map(sel).join(';')];
  bacaOrder_().forEach(function (o) {
    o.item.filter(function (i) { return !tanggal || i.tanggal === tanggal; }).forEach(function (i) {
      out.push([o.id, o.dibuat, i.tanggal, o.nama, o.hp, area[o.area] || o.area, o.alamat, i.nama, i.qty, i.subtotal, o.metode, o.bayar, o.status, o.catatan].map(sel).join(';'));
    });
  });
  return out.join('\r\n');
}

// ========================= Data contoh =========================

function buatDataContoh() {
  setup();
  var ss = SpreadsheetApp.getActive(), hari = hariIni_(), s = 13;
  var rnd = function (n) { s = (Math.imul(s, 1103515245) + 12345) >>> 0; return (s >>> 8) % n; };
  var shA = ss.getSheetByName(SH.area), shM = ss.getSheetByName(SH.menu), shO = ss.getSheetByName(SH.order);
  if (shA.getLastRow() < 2) shA.getRange(2, 1, 5, KOL_AREA.length).setValues([
    ['SMG-T', 'Semarang Tengah (Simpang Lima, Pekunden)', 5000, 'YA'], ['SMG-S', 'Semarang Selatan (Peleburan, Lamper)', 5000, 'YA'],
    ['TBL', 'Tembalang & Banyumanik', 8000, 'YA'], ['NGL', 'Ngaliyan & Tugu', 10000, 'YA'], ['GJH', 'Gajahmungkur & Candisari', 6000, 'YA'],
  ]);
  var pool = [
    ['Nasi Ayam Bakar Madu', 'Nasi Kotak', 28000, 'Ayam bakar madu, tumis buncis, sambal terasi, kerupuk', 'Favorit'],
    ['Nasi Rendang Daging', 'Nasi Kotak', 35000, 'Rendang sapi empuk, daun singkong, sambal ijo', 'Pedas, Favorit'],
    ['Nasi Pindang Bandeng', 'Nasi Kotak', 26000, 'Bandeng presto bumbu pindang, sayur asem, tempe goreng', ''],
    ['Nasi Garang Asem', 'Nasi Kotak', 30000, 'Ayam garang asem khas Semarang, telur pindang', 'Khas Semarang'],
    ['Nasi Sapo Tahu Sayur', 'Nasi Kotak', 24000, 'Sapo tahu jamur, brokoli, wortel, nasi merah', 'Vegetarian, Sehat'],
    ['Nasi Iga Penyet', 'Nasi Kotak', 38000, 'Iga sapi penyet, lalapan, sambal bawang', 'Pedas'],
    ['Nasi Ayam Woku', 'Nasi Kotak', 29000, 'Ayam woku kemangi, tumis kangkung, perkedel', 'Pedas'],
    ['Nasi Pecel Komplit', 'Nasi Kotak', 22000, 'Pecel sayur, rempeyek, tempe bacem, telur ceplok', 'Vegetarian'],
    ['Nasi Cumi Hitam', 'Nasi Kotak', 32000, 'Cumi masak hitam, tumis pare, sambal', ''],
    ['Nasi Lele Kremes', 'Nasi Kotak', 23000, 'Lele goreng kremes, lalapan, sambal tomat', ''],
  ];
  var tambahan = [['Es Teh Jeruk', 'Minuman', 6000, 'Teh manis segar dengan perasan jeruk', ''], ['Puding Coklat Vla', 'Dessert', 8000, 'Puding coklat lembut dengan vla vanila', ''], ['Buah Potong', 'Dessert', 10000, 'Semangka, melon, pepaya', 'Sehat']];
  var rowsM = [];
  if (shM.getLastRow() < 2) {
    for (var d = -30; d <= 7; d++) {
      var tgl = tambahHari_(hari, d), dow = new Date(tgl + 'T12:00:00+07:00').getDay();
      if (dow === 0) continue;
      for (var k = 0; k < 3; k++) { var p = pool[((d + 30) * 3 + k) % pool.length]; rowsM.push([tgl, 'M' + (k + 1), p[0], p[1], p[2], 30 + rnd(3) * 10, p[3], p[4], 'YA']); }
      tambahan.forEach(function (x, j) { rowsM.push([tgl, 'X' + (j + 1), x[0], x[1], x[2], 60, x[3], x[4], 'YA']); });
    }
    shM.getRange(2, 1, rowsM.length, KOL_MENU.length).setNumberFormat('@').setValues(rowsM.map(function (r) { return r.map(String); }));
  }
  var menu = bacaMenu_(), area = bacaArea_(), orang = ['Andini Putri', 'Bayu Saputra', 'Citra Lestari', 'Dimas Prakoso', 'Erna Wati', 'Fajar Nugroho', 'Gilang Ramadhan', 'Hesti Wulandari', 'Indra Kusuma', 'Joko Santoso',
    'Kartika Sari', 'Lukman Hakim', 'Maya Anggraini', 'Nanda Pratiwi', 'Oktaviani', 'Putra Mahendra', 'Rina Marlina', 'Sinta Dewi', 'Teguh Wibowo', 'Umi Kalsum', 'Kantor CV Maju Jaya', 'Klinik Sehat Medika'];
  var jalan = ['Jl. Pandanaran No. ', 'Jl. Pemuda No. ', 'Jl. Ngesrep Timur V No. ', 'Jl. Prof. Hamka No. ', 'Jl. Sultan Agung No. ', 'Jl. Banjarsari Raya No. '];
  var rowsO = [], pakai = {};
  for (var d2 = -29; d2 <= 5; d2++) {
    var t2 = tambahHari_(hari, d2), mm = menu.filter(function (m) { return m.tanggal === t2; });
    if (!mm.length) continue;
    var n = d2 > 0 ? 9 - d2 + rnd(3) : 8 + rnd(7);
    for (var j = 0; j < n; j++) {
      var pi = rnd(orang.length), ar = area[pi % area.length], kantor = orang[pi].indexOf('Kantor') === 0 || orang[pi].indexOf('Klinik') === 0;
      var items = [], utama = mm.filter(function (m) { return m.kategori === 'Nasi Kotak'; });
      var m1 = utama[rnd(utama.length)], q1 = kantor ? 8 + rnd(10) : 1 + rnd(2);
      if ((pakai[t2 + m1.kode] || 0) + q1 > m1.kuota) continue;
      pakai[t2 + m1.kode] = (pakai[t2 + m1.kode] || 0) + q1;
      items.push({ tanggal: t2, kode: m1.kode, nama: m1.nama, harga: m1.harga, qty: q1, subtotal: m1.harga * q1 });
      if (rnd(3) === 0) { var x = mm.filter(function (m) { return m.kategori !== 'Nasi Kotak'; })[rnd(3)]; var qx = kantor ? q1 : 1; items.push({ tanggal: t2, kode: x.kode, nama: x.nama, harga: x.harga, qty: qx, subtotal: x.harga * qx }); }
      var sub = items.reduce(function (a, i) { return a + i.subtotal; }, 0), met = METODE[[0, 0, 1, 1, 2][rnd(5)]];
      var lunas = d2 < 0 || (met !== 'COD' && rnd(3) > 0), batal = rnd(30) === 0;
      rowsO.push(['KT-' + acakKode_(5), tambahHari_(t2, -1 - rnd(2)) + ' ' + ('0' + (8 + rnd(11))).slice(-2) + ':' + ('0' + rnd(60)).slice(-2), orang[pi], '62813' + (8100000 + pi * 7919), ar.kode,
        jalan[pi % jalan.length] + (3 + pi * 4) + (kantor ? ', lantai 2 (resepsionis)' : ', pagar hijau'), rnd(5) === 0 ? 'Sambal dipisah ya' : '', JSON.stringify(items), String(sub), String(ar.ongkir), String(sub + ar.ongkir), met,
        lunas ? 'Lunas' : 'Belum', batal ? 'Dibatalkan' : (lunas ? 'Dikonfirmasi' : 'Baru')]);
    }
  }
  if (rowsO.length) shO.getRange(shO.getLastRow() + 1, 1, rowsO.length, KOL_ORDER.length).setNumberFormat('@').setValues(rowsO);
  SpreadsheetApp.flush();
  return area.length + ' area, ' + bacaMenu_().length + ' menu harian, dan ' + rowsO.length + ' pesanan contoh dibuat.';
}
