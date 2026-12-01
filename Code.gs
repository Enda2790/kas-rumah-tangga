/**
 * 💰 KAS RUMAH TANGGA — backend Google Apps Script (API)
 * Database: spreadsheet ini. Tampilan aplikasi ada di GitHub Pages dan memanggil API ini.
 * Akses: login Google, hanya email di tab "Pengguna".
 * Setiap transaksi mencatat: siapa yang pakai/masukin uang (Oleh), siapa yang input, siapa yang terakhir ubah.
 */

const APP_NAME = 'Kas Rumah Tangga';
// ⬇️ Tempel Client ID dari Google Cloud (lihat panduan) di antara tanda kutip
const CLIENT_ID = '177653307540-bm122lkuhhmq7digfhjj6kcsc2rcb4sd.apps.googleusercontent.com';
const SESI_HARI = 180; // login bertahan 180 hari per HP

const SH = { TRX: 'Transaksi', KAT: 'Kategori', TGT: 'Target', USR: 'Pengguna' };
const HEAD = {
  Transaksi: ['ID', 'Tanggal', 'Jenis', 'Kategori', 'Nominal', 'Oleh', 'Keterangan', 'Toko', 'Foto Struk',
    'Diinput Oleh', 'Waktu Input', 'Diubah Oleh', 'Waktu Ubah'],
  Kategori: ['Nama', 'Jenis', 'Emoji'],
  Target: ['ID', 'Nama', 'Emoji', 'Nominal Target', 'Terkumpul', 'Diubah Oleh', 'Waktu Ubah'],
  Pengguna: ['Email', 'Nama Panggilan']
};
const JENIS = ['Pengeluaran', 'Pemasukan'];
const FOLDER_NAME = 'Struk - Kas Rumah Tangga';
const TZ = 'Asia/Jakarta';

/* ============ MENU SPREADSHEET ============ */
function onOpen() {
  SpreadsheetApp.getUi().createMenu('💰 Kas Rumah Tangga')
    .addItem('1. Setup awal', 'setup')
    .addItem('2. (Opsional) Bagikan spreadsheet ke email di tab Pengguna', 'bagikanAkses')
    .addToUi();
}

/* ============ SETUP (jalankan sekali oleh pemilik) ============ */
function setup() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  PropertiesService.getScriptProperties().setProperty('SS_ID', ss.getId());
  ss.setSpreadsheetTimeZone(TZ);

  Object.keys(HEAD).forEach(function (name) {
    let sh = ss.getSheetByName(name);
    if (!sh) sh = ss.insertSheet(name);
    const h = HEAD[name];
    sh.getRange(1, 1, 1, h.length).setValues([h]).setFontWeight('bold').setFontColor('#ffffff').setBackground('#6d28d9');
    sh.setFrozenRows(1);
  });

  const trx = ss.getSheetByName(SH.TRX);
  trx.getRange('B:B').setNumberFormat('dd/mm/yyyy');
  trx.getRange('E:E').setNumberFormat('"Rp"#,##0');
  trx.getRange('K:K').setNumberFormat('dd/mm/yyyy hh:mm');
  trx.getRange('M:M').setNumberFormat('dd/mm/yyyy hh:mm');
  trx.getRange('C2:C').setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(JENIS, true).build());
  const tgt = ss.getSheetByName(SH.TGT);
  tgt.getRange('D:E').setNumberFormat('"Rp"#,##0');
  tgt.getRange('G:G').setNumberFormat('dd/mm/yyyy hh:mm');

  isiJikaKosong_(SH.KAT, [
    ['Makan & Minum', 'Pengeluaran', '🍜'], ['Belanja Dapur', 'Pengeluaran', '🛒'],
    ['Listrik & Air', 'Pengeluaran', '💡'], ['Internet & Pulsa', 'Pengeluaran', '📶'],
    ['Transportasi', 'Pengeluaran', '⛽'], ['Cicilan & Tagihan', 'Pengeluaran', '🧾'],
    ['Kesehatan', 'Pengeluaran', '💊'], ['Pendidikan', 'Pengeluaran', '📚'],
    ['Rumah Tangga', 'Pengeluaran', '🏠'], ['Hiburan', 'Pengeluaran', '🎬'],
    ['Sedekah & Zakat', 'Pengeluaran', '🤲'], ['Lainnya', 'Pengeluaran', '📦'],
    ['Gaji', 'Pemasukan', '💼'], ['Bonus', 'Pemasukan', '🎁'],
    ['Usaha', 'Pemasukan', '🏪'], ['Pemasukan Lain', 'Pemasukan', '💰']
  ]);
  isiJikaKosong_(SH.USR, [[Session.getEffectiveUser().getEmail(), 'Enda'], ['', 'Istri']]);

  ss.getSheets().forEach(function (s) {
    if (!HEAD[s.getName()] && s.getLastRow() === 0 && ss.getSheets().length > 1) ss.deleteSheet(s);
  });
  folder_();
  ss.toast('Setup selesai ✅ Isi email & nama panggilan istri di tab Pengguna (baris 3).', APP_NAME, 8);
}

function isiJikaKosong_(name, rows) {
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(name);
  if (sh.getLastRow() > 1) return;
  sh.getRange(2, 1, rows.length, rows[0].length).setValues(rows);
}

function bagikanAkses() {
  const ss = ss_();
  const owner = Session.getEffectiveUser().getEmail().toLowerCase();
  const hasil = [];
  pengguna_().forEach(function (u) {
    if (u.email === owner) return;
    try { ss.addEditor(u.email); hasil.push('✅ ' + u.email); } catch (e) { hasil.push('❌ ' + u.email + ': ' + e.message); }
  });
  SpreadsheetApp.getUi().alert(hasil.length ? hasil.join('\n') : 'Belum ada email lain di tab Pengguna.');
}

/* ============ API ============ */
function doGet() {
  return json_({ ok: true, app: APP_NAME, info: 'API aktif' });
}

function doPost(e) {
  let out;
  try { out = { ok: true, data: route_(JSON.parse(e.postData.contents)) }; }
  catch (err) { out = { ok: false, error: String(err && err.message || err) }; }
  return json_(out);
}
function json_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }

function route_(req) {
  if (req.fn === 'login') return login_(req.idToken);
  const u = sesi_(req.session);
  const a = req.args || [];
  switch (req.fn) {
    case 'getData': return getData_(u);
    case 'simpanTransaksi': return simpanTransaksi_(u, a[0]);
    case 'simpanKategori': return simpanKategori_(u, a[0]);
    case 'simpanTarget': return simpanTarget_(u, a[0]);
    case 'hapusTarget': return hapusTarget_(u, a[0]);
    case 'gantiNama': return gantiNama_(u, a[0]);
    case 'scanStruk': return scanStruk_(u, a[0], a[1]);
    case 'hapusFoto': return hapusFoto_(u, a[0]);
    case 'logout': PropertiesService.getScriptProperties().deleteProperty('S_' + req.session); return true;
  }
  throw new Error('Perintah tidak dikenal');
}

/* ---- login & sesi ---- */
function login_(idToken) {
  if (!idToken) throw new Error('Token login kosong');
  const res = UrlFetchApp.fetch('https://oauth2.googleapis.com/tokeninfo?id_token=' + encodeURIComponent(idToken), { muteHttpExceptions: true });
  if (res.getResponseCode() !== 200) throw new Error('Login Google tidak valid, coba lagi');
  const info = JSON.parse(res.getContentText());
  if (info.aud !== CLIENT_ID) throw new Error('Client ID di Code.gs belum cocok dengan aplikasi');
  if (String(info.email_verified) !== 'true') throw new Error('Email Google belum terverifikasi');
  const u = userByEmail_(info.email);
  if (!u) throw new Error('AKSES_DITOLAK:' + info.email);
  const props = PropertiesService.getScriptProperties();
  const all = props.getProperties(), now = Date.now();
  Object.keys(all).forEach(function (k) {
    if (k.indexOf('S_') === 0) { try { if (JSON.parse(all[k]).exp < now) props.deleteProperty(k); } catch (e) { props.deleteProperty(k); } }
  });
  const key = Utilities.getUuid().replace(/-/g, '') + Utilities.getUuid().replace(/-/g, '');
  props.setProperty('S_' + key, JSON.stringify({ email: u.email, exp: now + SESI_HARI * 864e5 }));
  return { session: key, data: getData_(u) };
}

function sesi_(key) {
  if (!key) throw new Error('SESI_HABIS');
  const raw = PropertiesService.getScriptProperties().getProperty('S_' + key);
  if (!raw) throw new Error('SESI_HABIS');
  const s = JSON.parse(raw);
  if (s.exp < Date.now()) throw new Error('SESI_HABIS');
  const u = userByEmail_(s.email); // dicek tiap kali: email dihapus dari tab Pengguna = langsung terkunci
  if (!u) throw new Error('AKSES_DITOLAK:' + s.email);
  return u;
}

function userByEmail_(email) {
  email = String(email || '').toLowerCase();
  const u = pengguna_().filter(function (x) { return x.email === email; })[0];
  return u ? { email: u.email, nama: u.nama || u.email.split('@')[0] } : null;
}

/* ============ HELPER ============ */
function ss_() {
  const id = PropertiesService.getScriptProperties().getProperty('SS_ID');
  return id ? SpreadsheetApp.openById(id) : SpreadsheetApp.getActiveSpreadsheet();
}
function sheet_(name) { return ss_().getSheetByName(name); }
function rows_(name) {
  const sh = sheet_(name);
  if (sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, HEAD[name].length).getValues();
}
function pengguna_() {
  return rows_(SH.USR).map(function (r) {
    return { email: String(r[0]).trim().toLowerCase(), nama: String(r[1] || '').trim() };
  }).filter(function (u) { return u.email; });
}
function folder_() {
  const props = PropertiesService.getScriptProperties();
  const id = props.getProperty('FOLDER_ID');
  if (id) { try { return DriveApp.getFolderById(id); } catch (e) { } }
  const f = DriveApp.createFolder(FOLDER_NAME);
  props.setProperty('FOLDER_ID', f.getId());
  return f;
}
function fmtD_(v) { return v instanceof Date ? Utilities.formatDate(v, TZ, 'yyyy-MM-dd') : String(v || ''); }
function fmtW_(v) { return v instanceof Date ? Utilities.formatDate(v, TZ, "yyyy-MM-dd'T'HH:mm") : String(v || ''); }
function parseD_(s) {
  const m = String(s || '').match(/^(\d{4})-(\d{2})-(\d{2})$/);
  if (!m) throw new Error('Tanggal tidak valid');
  return new Date(+m[1], +m[2] - 1, +m[3]);
}
function idFoto_(url) { const m = String(url || '').match(/[-\w]{25,}/); return m ? m[0] : ''; }
function kunci_(fn) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try { return fn(); } finally { lock.releaseLock(); }
}
function cariBaris_(sh, id) {
  if (sh.getLastRow() < 2) return -1;
  const ids = sh.getRange(2, 1, sh.getLastRow() - 1, 1).getValues().map(function (r) { return String(r[0]); });
  const i = ids.indexOf(String(id));
  return i < 0 ? -1 : i + 2;
}

/* ============ DATA ============ */
function getData_(a) {
  return {
    user: { email: a.email, nama: a.nama },
    orang: pengguna_().map(function (u) { return u.nama || u.email.split('@')[0]; }),
    transaksi: rows_(SH.TRX).filter(function (r) { return r[0]; }).map(function (r) {
      return {
        id: String(r[0]), tanggal: fmtD_(r[1]), jenis: String(r[2]), kategori: String(r[3]), nominal: Number(r[4]) || 0,
        oleh: String(r[5]), ket: String(r[6]), toko: String(r[7]), foto: String(r[8]),
        inputOleh: String(r[9]), waktuInput: fmtW_(r[10]), ubahOleh: String(r[11]), waktuUbah: fmtW_(r[12])
      };
    }),
    kategori: rows_(SH.KAT).filter(function (r) { return r[0]; }).map(function (r) {
      return { nama: String(r[0]), jenis: String(r[1]), emoji: String(r[2] || '📦') };
    }),
    target: rows_(SH.TGT).filter(function (r) { return r[0]; }).map(function (r) {
      return { id: String(r[0]), nama: String(r[1]), emoji: String(r[2] || '🎯'), target: Number(r[3]) || 0,
        terkumpul: Number(r[4]) || 0, ubahOleh: String(r[5]), waktuUbah: fmtW_(r[6]) };
    })
  };
}

function simpanTransaksi_(a, t) {
  if (JENIS.indexOf(t.jenis) < 0) throw new Error('Jenis tidak valid');
  const nominal = Math.round(Number(t.nominal));
  if (!(nominal > 0)) throw new Error('Nominal harus lebih dari 0');
  if (!t.kategori) throw new Error('Pilih kategori');
  if (t.id) throw new Error('Catatan yang sudah tersimpan tidak bisa diubah');
  const now = new Date();
  kunci_(function () {
    const sh = sheet_(SH.TRX);
    const row = [t.id || Utilities.getUuid().slice(0, 8), parseD_(t.tanggal), t.jenis, t.kategori, nominal,
      a.nama /* otomatis: yang login */, t.ket || '', t.toko || '', t.foto || '', a.nama, now, '', ''];
    if (t.id) {
      const r = cariBaris_(sh, t.id);
      if (r < 0) throw new Error('Transaksi tidak ditemukan (mungkin sudah dihapus)');
      const lama = sh.getRange(r, 1, 1, HEAD.Transaksi.length).getValues()[0];
      row[5] = lama[5] || a.nama; // orang asli tetap
      row[9] = lama[9] || a.nama; row[10] = lama[10] || now; // pencatat asli tetap
      row[11] = a.nama; row[12] = now;                        // siapa & kapan terakhir diubah
      sh.getRange(r, 1, 1, row.length).setValues([row]);
    } else sh.appendRow(row);
  });
  return getData_(a);
}

function hapusTransaksi_(a, id) {
  kunci_(function () {
    const sh = sheet_(SH.TRX), r = cariBaris_(sh, id);
    if (r < 0) return;
    const fid = idFoto_(sh.getRange(r, 9).getValue());
    if (fid) { try { DriveApp.getFileById(fid).setTrashed(true); } catch (e) { } }
    sh.deleteRow(r);
  });
  return getData_(a);
}

function simpanKategori_(a, list) {
  const rows = (list || []).map(function (x) {
    return [String(x.nama).trim(), x.jenis === 'Pemasukan' ? 'Pemasukan' : 'Pengeluaran', x.emoji || '📦'];
  }).filter(function (r) { return r[0]; });
  kunci_(function () {
    const sh = sheet_(SH.KAT);
    if (sh.getLastRow() > 1) sh.getRange(2, 1, sh.getLastRow() - 1, 3).clearContent();
    if (rows.length) sh.getRange(2, 1, rows.length, 3).setValues(rows);
  });
  return getData_(a);
}

function simpanTarget_(a, t) {
  if (!String(t.nama || '').trim()) throw new Error('Isi nama target');
  if (!(Number(t.target) > 0)) throw new Error('Isi nominal target');
  kunci_(function () {
    const sh = sheet_(SH.TGT);
    const row = [t.id || Utilities.getUuid().slice(0, 8), String(t.nama).trim(), t.emoji || '🎯',
      Math.round(Number(t.target)), Math.round(Number(t.terkumpul) || 0), a.nama, new Date()];
    const r = t.id ? cariBaris_(sh, t.id) : -1;
    if (r > 0) sh.getRange(r, 1, 1, row.length).setValues([row]); else sh.appendRow(row);
  });
  return getData_(a);
}

function hapusTarget_(a, id) {
  kunci_(function () { const sh = sheet_(SH.TGT), r = cariBaris_(sh, id); if (r > 0) sh.deleteRow(r); });
  return getData_(a);
}

/* Ganti nama panggilan sendiri (ikut mengganti nama di catatan lama) */
function gantiNama_(a, nama) {
  nama = String(nama || '').trim();
  if (!nama || nama.length > 20) throw new Error('Nama 1–20 huruf');
  if (pengguna_().some(function (u) { return u.email !== a.email && u.nama.toLowerCase() === nama.toLowerCase(); })) throw new Error('Nama sudah dipakai pengguna lain');
  const lamaNama = a.nama;
  kunci_(function () {
    const us = sheet_(SH.USR), uv = us.getRange(2, 1, us.getLastRow() - 1, 2).getValues();
    uv.forEach(function (r, i) { if (String(r[0]).trim().toLowerCase() === a.email) us.getRange(i + 2, 2).setValue(nama); });
    [[SH.TRX, [6, 10, 12]], [SH.TGT, [6]]].forEach(function (x) {
      const sh = sheet_(x[0]);
      if (sh.getLastRow() < 2) return;
      x[1].forEach(function (col) {
        const rg = sh.getRange(2, col, sh.getLastRow() - 1, 1), v = rg.getValues();
        let ubah = false;
        v.forEach(function (r) { if (String(r[0]) === lamaNama) { r[0] = nama; ubah = true; } });
        if (ubah) rg.setValues(v);
      });
    });
  });
  return getData_({ email: a.email, nama: nama });
}

/* ============ SCAN STRUK ============ */
function scanStruk_(a, b64, mime) {
  const stamp = Utilities.formatDate(new Date(), TZ, 'yyyyMMdd_HHmmss');
  const blob = Utilities.newBlob(Utilities.base64Decode(b64), mime || 'image/jpeg', 'Struk_' + stamp + '_' + a.nama + '.jpg');
  const file = folder_().createFile(blob);
  let text = '';
  try {
    const doc = Drive.Files.create({ name: 'ocr_' + stamp, mimeType: 'application/vnd.google-apps.document' }, blob, { ocrLanguage: 'id' });
    text = DocumentApp.openById(doc.id).getBody().getText();
    DriveApp.getFileById(doc.id).setTrashed(true);
  } catch (e) { console.error(e); }
  const h = parseStruk_(text);
  return { total: h.total, toko: h.toko, tanggal: h.tanggal, foto: file.getUrl(), terbaca: !!text.trim() };
}

function hapusFoto_(a, url) {
  const fid = idFoto_(url);
  if (fid) { try { DriveApp.getFileById(fid).setTrashed(true); } catch (e) { } }
  return true;
}

function parseStruk_(text) {
  const lines = String(text || '').split(/\r?\n/).map(function (s) { return s.trim(); }).filter(String);
  const toNum = function (s) {
    const m = s.replace(/[^\d.,]/g, '');
    if (/[.,]\d{3}$/.test(m) || !/[.,]\d{1,2}$/.test(m)) return parseInt(m.replace(/[.,]/g, ''), 10) || 0;
    return parseInt(m.replace(/[.,]\d{1,2}$/, '').replace(/[.,]/g, ''), 10) || 0;
  };
  const angka = function (line) {
    return (line.match(/\d{1,3}(?:[.,]\d{3})+(?:[.,]\d{1,2})?|\d{3,9}(?:[.,]\d{1,2})?/g) || [])
      .map(toNum).filter(function (n) { return n >= 100 && n < 100000000; });
  };
  const KUNCI = /(grand\s*total|total\s*(belanja|bayar|harga|pembayaran|rp)?|jumlah(\s*(bayar|total|tagihan))?|tagihan|netto|amount\s*due)/i;
  const TOLAK = /(sub\s*-?\s*total|total\s*(item|qty|disc|diskon|hemat|ppn|pajak|potongan)|kembali|change|tunai|cash|debit|kredit|card|voucher|poin|point|saving)/i;

  let total = 0, utama = 0;
  lines.forEach(function (ln, i) {
    if (!KUNCI.test(ln) || TOLAK.test(ln)) return;
    let n = angka(ln);
    if (!n.length && lines[i + 1]) n = angka(lines[i + 1]);
    if (!n.length) return;
    const v = Math.max.apply(null, n);
    if (/grand\s*total|total\s*(belanja|bayar)/i.test(ln)) utama = Math.max(utama, v);
    total = Math.max(total, v);
  });
  total = utama || total;
  if (!total) {
    const semua = [];
    lines.forEach(function (ln) { if (!TOLAK.test(ln) && !/(telp|npwp|no\.|hp|wa)/i.test(ln)) angka(ln).forEach(function (n) { semua.push(n); }); });
    total = semua.length ? Math.max.apply(null, semua) : 0;
  }

  const MEREK = ['Indomaret', 'Alfamart', 'Alfamidi', 'Superindo', 'Hypermart', 'Transmart', 'Lawson', 'FamilyMart',
    'Giant', 'Hero', 'Ranch Market', 'Lotte Mart', 'AEON', 'Yogya', 'Carrefour', 'Foodmart', 'Grand Lucky',
    'Total Buah', 'Farmers Market', 'Hari Hari', 'Circle K', 'Starbucks', 'KFC', "McDonald's", 'Guardian',
    'Watsons', 'Ace Hardware', 'IKEA', 'Informa', 'Matahari', 'Gramedia', 'Tokopedia', 'Shopee'];
  const low = String(text || '').toLowerCase();
  let toko = '';
  for (let i = 0; i < MEREK.length && !toko; i++) {
    const m = MEREK[i].toLowerCase();
    if (low.indexOf(m) >= 0 || low.indexOf(m.replace(/'/g, '')) >= 0) toko = MEREK[i];
  }
  if (!toko) {
    const cand = lines.slice(0, 5).filter(function (l) {
      return (l.match(/[a-z]/gi) || []).length >= 3 && !/(jl\.?|jalan|telp|npwp|no\.|struk|receipt|kasir|tanggal|^pt\.?\s)/i.test(l);
    })[0] || '';
    toko = cand.toLowerCase().replace(/\b\w/g, function (c) { return c.toUpperCase(); }).slice(0, 40);
  }

  let tanggal = '';
  const m = String(text || '').match(/\b(\d{1,2})[\/.\-](\d{1,2})[\/.\-](\d{2,4})\b/);
  if (m) {
    let y = +m[3]; if (y < 100) y += 2000;
    const d = new Date(y, +m[2] - 1, +m[1]);
    if (d.getMonth() === +m[2] - 1 && d <= new Date() && y > 2015) tanggal = Utilities.formatDate(d, TZ, 'yyyy-MM-dd');
  }
  return { total: total, toko: toko, tanggal: tanggal };
}
