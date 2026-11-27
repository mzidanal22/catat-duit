/**
 * Catat Duit — Backend Google Apps Script (Personal Expense Tracker)
 *
 * Arsitektur 2 Fase:
 * - Fase 1 (Bulan pertama): Zero-friction capture — catat nominal + catatan + metode bayar
 *   tanpa perlu memilih kategori. Kolom Kategori dibiarkan kosong.
 * - Fase 2 (Setelah bulan pertama): Kategorisasi berbasis pola belanja nyata,
 *   auto-kategorisasi via kata kunci, budgeting per kategori, dan evaluasi bulanan.
 *
 * Keamanan:
 * - Verifikasi Google ID Token lewat tokeninfo (aud === CLIENT_ID, email_verified === 'true').
 * - Single-owner lock: hanya email pemilik script (atau Script Property OWNER_EMAIL) yang diizinkan.
 * - Sanitasi formula injection (amanSel_) pada semua string sebelum ditulis ke Google Sheets.
 * - Idempotensi kiriman (rid + CacheService) di dalam ScriptLock agar klik ganda/retry tidak dobel.
 */

const VERSI = '2026.11.27-a';
const CLIENT_ID = PropertiesService.getScriptProperties().getProperty('CLIENT_ID')
  || '261058291495-k31m0bmb2b4tt8ggr11ifjbiurcui3c7.apps.googleusercontent.com';

const SH = {
  TRX: 'Transaksi',
  BUDGET: 'Budget',
  EVAL: 'Evaluasi',
};

const HEAD_TRX = ['ID', 'Tanggal', 'Waktu', 'Jenis', 'Nominal', 'Catatan', 'Metode', 'Kategori', 'Sumber Kategori', 'Dibuat', 'Dihapus'];
const HEAD_BUDGET = ['Kategori', 'Batas Bulanan', 'Kata Kunci', 'Aktif', 'Diubah'];
const HEAD_EVAL = ['Bulan', 'Total Keluar', 'Total Masuk', 'Catatan Evaluasi', 'Diubah'];

const METODE_OK = ['QRIS', 'Cash', 'Transfer', 'E-Wallet'];
const NOMINAL_MAKS = 1000000000; // Rp 1 miliar

/** Cegah Google Sheets Formula Injection pada teks bebas sebelum ditulis ke sel. */
function amanSel_(v) {
  if (v === null || v === undefined) return '';
  if (typeof v === 'number' || typeof v === 'boolean' || v instanceof Date) return v;
  const s = String(v);
  return /^[=+\-@\t\r]/.test(s) ? "'" + s : s;
}

/** Validasi tanggal kalender nyata yyyy-mm-dd. */
function tglKalender_(v) {
  const t = String(v || '').trim().slice(0, 10);
  const m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(t);
  if (!m) return '';
  const y = Number(m[1]), mo = Number(m[2]), d = Number(m[3]);
  if (y < 2000 || y > 2100 || mo < 1 || mo > 12 || d < 1 || d > 31) return '';
  const dt = new Date(Date.UTC(y, mo - 1, d));
  if (dt.getUTCFullYear() !== y || dt.getUTCMonth() + 1 !== mo || dt.getUTCDate() !== d) return '';
  return t;
}

function jamWib_() { return Utilities.formatDate(new Date(), 'Asia/Jakarta', 'HH:mm'); }
function hariIniWib_() { return Utilities.formatDate(new Date(), 'Asia/Jakarta', 'yyyy-MM-dd'); }
function tglStr_(v) { return v instanceof Date ? Utilities.formatDate(v, 'Asia/Jakarta', 'yyyy-MM-dd') : String(v || '').trim().slice(0, 10); }
function jamStr_(v) { return v instanceof Date ? Utilities.formatDate(v, 'Asia/Jakarta', 'HH:mm') : String(v || '').trim().slice(0, 5); }
function iso_(v) { return v instanceof Date ? v.toISOString() : String(v || ''); }

function nominalValid_(v) {
  if (v === '' || v == null || typeof v === 'boolean' || Array.isArray(v)) throw new Error('E:nominal_tidak_valid');
  const n = Number(typeof v === 'string' ? v.replace(/[^\d]/g, '') : v);
  if (!isFinite(n) || n !== Math.floor(n) || n < 1 || n > NOMINAL_MAKS) throw new Error('E:nominal_tidak_valid');
  return n;
}

/** Dapatkan Spreadsheet target (bound spreadsheet atau lewat Script Property SPREADSHEET_ID). */
function getSS_() {
  const bound = SpreadsheetApp.getActiveSpreadsheet();
  if (bound) return bound;
  const props = PropertiesService.getScriptProperties();
  const id = props.getProperty('SPREADSHEET_ID');
  if (id) return SpreadsheetApp.openById(id);
  const ss = SpreadsheetApp.create('Catat Duit — Pengeluaran Harian');
  props.setProperty('SPREADSHEET_ID', ss.getId());
  return ss;
}

/** Buat sheet jika belum ada dengan header & format teks/angka rapi. Aman dipanggil berulang. */
function setup() {
  const ss = getSS_();
  const make = (name, head) => {
    let sh = ss.getSheetByName(name);
    if (!sh) sh = ss.insertSheet(name);
    if (sh.getLastRow() === 0) {
      sh.getRange(1, 1, 1, head.length).setValues([head]).setFontWeight('bold');
      sh.setFrozenRows(1);
    }
    return sh;
  };

  const trx = make(SH.TRX, HEAD_TRX);
  trx.getRange('A:D').setNumberFormat('@');
  trx.getRange('E:E').setNumberFormat('#,##0');
  trx.getRange('F:I').setNumberFormat('@');
  trx.getRange('J:J').setNumberFormat('yyyy-mm-dd hh:mm');
  trx.setColumnWidth(6, 260);

  const bud = make(SH.BUDGET, HEAD_BUDGET);
  bud.getRange('A:A').setNumberFormat('@');
  bud.getRange('B:B').setNumberFormat('#,##0');
  bud.getRange('C:D').setNumberFormat('@');
  bud.getRange('E:E').setNumberFormat('yyyy-mm-dd hh:mm');
  bud.setColumnWidth(1, 160);
  bud.setColumnWidth(3, 260);

  const ev = make(SH.EVAL, HEAD_EVAL);
  ev.getRange('A:A').setNumberFormat('@');
  ev.getRange('B:C').setNumberFormat('#,##0');
  ev.getRange('D:D').setNumberFormat('@');
  ev.getRange('E:E').setNumberFormat('yyyy-mm-dd hh:mm');
  ev.setColumnWidth(4, 340);

  // Hapus Sheet1 bawaan bila masih kosong dan bukan satu-satunya sheet
  const s1 = ss.getSheetByName('Sheet1');
  if (s1 && s1.getLastRow() === 0 && ss.getSheets().length > 1) ss.deleteSheet(s1);
  return { ok: true, url: ss.getUrl(), id: ss.getId() };
}

function sheetSiap_(nama) {
  const ss = getSS_();
  let sh = ss.getSheetByName(nama);
  if (!sh || sh.getLastRow() === 0) {
    setup();
    sh = ss.getSheetByName(nama);
  }
  return sh;
}

function ambilKunci_() {
  const lock = LockService.getScriptLock();
  try { lock.waitLock(20000); } catch (e) { throw new Error('E:server_sibuk'); }
  return lock;
}

// ==========================================================
// Pintu masuk HTTP & Auth (Single-owner Google ID Token)
// ==========================================================

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

function doGet() {
  return json_({ ok: true, app: 'Catat Duit', versi: VERSI });
}

function doPost(e) {
  let out;
  try {
    const req = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    const user = verifyOwner_(req.token);
    out = route_(req, user);
  } catch (err) {
    const m = String((err && err.message) || '');
    if (m.indexOf('E:') === 0) out = { ok: false, error: m.slice(2), alasan: err.alasan || '' };
    else { console.error(err); out = { ok: false, error: 'server_error' }; }
  }
  return json_(out);
}

function ownerEmail_() {
  const p = String(PropertiesService.getScriptProperties().getProperty('OWNER_EMAIL') || '').trim().toLowerCase();
  return p || Session.getEffectiveUser().getEmail().toLowerCase();
}

function verifyOwner_(token) {
  if (!token) { const e = new Error('E:token_invalid'); e.alasan = 'kosong'; throw e; }
  const cache = CacheService.getScriptCache();
  const key = 'cd_t_' + Utilities.base64EncodeWebSafe(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, token));
  let user = null;
  const hit = cache.get(key);
  if (hit) user = JSON.parse(hit);
  else {
    const res = UrlFetchApp.fetch('https://oauth2.googleapis.com/tokeninfo?id_token=' + encodeURIComponent(token), { muteHttpExceptions: true });
    if (res.getResponseCode() !== 200) { const e = new Error('E:token_invalid'); e.alasan = 'kedaluwarsa'; throw e; }
    const t = JSON.parse(res.getContentText());
    if (t.aud !== CLIENT_ID) { const e = new Error('E:token_invalid'); e.alasan = 'client_id_beda'; throw e; }
    if (String(t.email_verified) !== 'true') { const e = new Error('E:token_invalid'); e.alasan = 'belum_verifikasi'; throw e; }
    user = { email: String(t.email).toLowerCase(), nama: String(t.name || t.email.split('@')[0]) };
    const exp = Number(t.exp);
    const ttl = isFinite(exp) ? Math.max(1, Math.min(300, exp - Math.floor(Date.now() / 1000))) : 60;
    cache.put(key, JSON.stringify(user), ttl);
  }
  if (user.email !== ownerEmail_()) throw new Error('E:tidak_diizinkan');
  return user;
}

function route_(req, user) {
  switch (String(req.action || '')) {
    case 'me':             return meInfo_(user);
    case 'ringkasan':      return ringkasan_(req);
    case 'tambah':         return tambah_(req);
    case 'edit':           return edit_(req);
    case 'hapus':          return hapus_(req);
    case 'simpanBudget':   return simpanBudget_(req);
    case 'bulkKategori':   return bulkKategori_(req);
    case 'simpanEvaluasi': return simpanEvaluasi_(req);
    default: throw new Error('E:aksi_tidak_dikenal');
  }
}

// ==========================================================
// Pembacaan data
// ==========================================================

function semuaTrx_() {
  const sh = sheetSiap_(SH.TRX);
  const rows = sh.getDataRange().getValues();
  const out = [];
  for (let i = 1; i < rows.length; i++) {
    const r = rows[i];
    if (!r[0] || String(r[10] || '').trim().toLowerCase() === 'ya') continue;
    out.push({
      row: i + 1,
      id: String(r[0]).trim(),
      tanggal: tglStr_(r[1]),
      waktu: jamStr_(r[2]),
      jenis: String(r[3] || 'keluar').trim() === 'masuk' ? 'masuk' : 'keluar',
      nominal: Number(r[4]) || 0,
      catatan: String(r[5] || ''),
      metode: String(r[6] || 'QRIS'),
      kategori: String(r[7] || '').trim(),
      sumberKat: String(r[8] || '').trim(),
      dibuat: iso_(r[9]),
    });
  }
  return out;
}

function semuaBudget_() {
  const sh = sheetSiap_(SH.BUDGET);
  const rows = sh.getDataRange().getValues();
  const out = [];
  for (let i = 1; i < rows.length; i++) {
    const r = rows[i];
    const kat = String(r[0] || '').trim();
    if (!kat || String(r[3] || 'ya').trim().toLowerCase() === 'tidak') continue;
    const kw = String(r[2] || '').split(',').map(x => x.trim().toLowerCase()).filter(Boolean);
    out.push({ kategori: kat, batas: Number(r[1]) || 0, kataKunci: kw, kataKunciTeks: String(r[2] || '').trim() });
  }
  return out;
}

function evaluasiBulan_(bulan) {
  const sh = sheetSiap_(SH.EVAL);
  const rows = sh.getDataRange().getValues();
  for (let i = rows.length - 1; i >= 1; i--) {
    if (String(rows[i][0] || '').trim().slice(0, 7) === bulan) {
      return { bulan: bulan, catatan: String(rows[i][3] || ''), diubah: iso_(rows[i][4]) };
    }
  }
  return null;
}

/** Auto-tebak kategori di Fase 2 memakai kata kunci dari sheet Budget (di Fase 1 Budget kosong -> return ''). */
function tebakKategori_(catatan, budgets) {
  if (!budgets || !budgets.length) return '';
  const teks = String(catatan || '').toLowerCase();
  for (let i = 0; i < budgets.length; i++) {
    const kws = budgets[i].kataKunci || [];
    for (let j = 0; j < kws.length; j++) {
      if (kws[j] && teks.indexOf(kws[j]) >= 0) return budgets[i].kategori;
    }
  }
  return '';
}

function meInfo_(user) {
  const ss = getSS_();
  setup();
  const budgets = semuaBudget_();
  return {
    ok: true,
    me: user,
    versi: VERSI,
    fase: budgets.length > 0 ? 2 : 1,
    spreadsheetUrl: ss.getUrl(),
  };
}

function ringkasan_(req) {
  const hariIni = hariIniWib_();
  const bulan = /^\d{4}-(0[1-9]|1[0-2])$/.test(String(req.bulan || '')) ? String(req.bulan) : hariIni.slice(0, 7);
  const all = semuaTrx_();
  const budgets = semuaBudget_();

  const bulanSet = {};
  bulanSet[hariIni.slice(0, 7)] = true;
  all.forEach(x => { if (x.tanggal) bulanSet[x.tanggal.slice(0, 7)] = true; });
  const bulanList = Object.keys(bulanSet).sort().reverse();

  // Hitung saran catatan yang sering dipakai (60 hari terakhir / semua transaksi terbaru)
  const freq = {};
  all.slice(-150).forEach(x => {
    if (x.jenis !== 'keluar') return;
    const k = x.catatan.trim();
    if (k.length >= 2 && k.length <= 36) freq[k] = (freq[k] || 0) + 1;
  });
  const saranCatatan = Object.keys(freq)
    .sort((a, b) => freq[b] - freq[a] || a.localeCompare(b))
    .slice(0, 8);

  const dlm = all.filter(x => x.tanggal.slice(0, 7) === bulan)
    .sort((a, b) => b.tanggal.localeCompare(a.tanggal) || b.waktu.localeCompare(a.waktu) || b.row - a.row);

  let totalKeluar = 0, totalMasuk = 0, hariIniKeluar = 0, hariIniMasuk = 0, belumKategori = 0;
  const perMetode = {}, perHari = {}, perKat = {};
  const hariAktifSet = {};

  dlm.forEach(x => {
    if (x.jenis === 'masuk') {
      totalMasuk += x.nominal;
      if (x.tanggal === hariIni) hariIniMasuk += x.nominal;
      return;
    }
    totalKeluar += x.nominal;
    if (x.tanggal === hariIni) hariIniKeluar += x.nominal;
    hariAktifSet[x.tanggal] = true;
    perMetode[x.metode] = (perMetode[x.metode] || 0) + x.nominal;
    perHari[x.tanggal] = (perHari[x.tanggal] || 0) + x.nominal;
    const kat = x.kategori || '';
    if (!kat) belumKategori++;
    const labelKat = kat || 'Belum dikategorikan';
    perKat[labelKat] = (perKat[labelKat] || 0) + x.nominal;
  });

  // Hari berjalan di bulan ini untuk rata-rata & proyeksi
  const y = Number(bulan.slice(0, 4)), m = Number(bulan.slice(5, 7));
  const jmlHariBulan = new Date(Date.UTC(y, m, 0)).getUTCDate();
  const hariBerjalan = bulan === hariIni.slice(0, 7) ? Number(hariIni.slice(8, 10)) : jmlHariBulan;
  const hariTercatat = Object.keys(hariAktifSet).length;
  const rataHarian = hariBerjalan > 0 ? Math.round(totalKeluar / hariBerjalan) : 0;
  const proyeksiBulan = bulan === hariIni.slice(0, 7) ? Math.round(rataHarian * jmlHariBulan) : totalKeluar;

  // Perbandingan bulan sebelumnya (MoM)
  const prevDate = new Date(Date.UTC(y, m - 2, 1));
  const prevBulan = prevDate.getUTCFullYear() + '-' + String(prevDate.getUTCMonth() + 1).padStart(2, '0');
  const prevKeluar = all.filter(x => x.jenis === 'keluar' && x.tanggal.slice(0, 7) === prevBulan).reduce((s, x) => s + x.nominal, 0);

  const perHariArr = Object.keys(perHari).sort().map(t => ({ tanggal: t, total: perHari[t] }));
  const perMetodeArr = Object.keys(perMetode).map(k => ({ metode: k, total: perMetode[k] })).sort((a, b) => b.total - a.total);
  const perKatArr = Object.keys(perKat).map(k => ({ kategori: k, total: perKat[k] })).sort((a, b) => b.total - a.total);
  const topKeluar = dlm.filter(x => x.jenis === 'keluar').slice().sort((a, b) => b.nominal - a.nominal).slice(0, 5);

  // Gabungkan budget (Fase 2) dengan realisasi per kategori
  const budgetStatus = budgets.map(b => {
    const pakai = perKat[b.kategori] || 0;
    const persen = b.batas > 0 ? Math.round(pakai / b.batas * 100) : 0;
    return { kategori: b.kategori, batas: b.batas, pakai: pakai, sisa: b.batas - pakai, persen: persen, kataKunciTeks: b.kataKunciTeks };
  });

  return {
    ok: true,
    versi: VERSI,
    fase: budgets.length > 0 ? 2 : 1,
    bulan: bulan,
    hariIni: hariIni,
    bulanList: bulanList,
    totalKeluar: totalKeluar,
    totalMasuk: totalMasuk,
    selisih: totalMasuk - totalKeluar,
    hariIniKeluar: hariIniKeluar,
    hariIniMasuk: hariIniMasuk,
    jumlahTrx: dlm.length,
    hariTercatat: hariTercatat,
    hariBerjalan: hariBerjalan,
    jmlHariBulan: jmlHariBulan,
    rataHarian: rataHarian,
    proyeksiBulan: proyeksiBulan,
    prevBulan: prevBulan,
    prevKeluar: prevKeluar,
    belumKategori: belumKategori,
    perMetode: perMetodeArr,
    perHari: perHariArr,
    perKategori: perKatArr,
    topKeluar: topKeluar.map(x => ({ id: x.id, tanggal: x.tanggal, catatan: x.catatan, nominal: x.nominal, metode: x.metode, kategori: x.kategori })),
    budget: budgetStatus,
    evaluasi: evaluasiBulan_(bulan),
    saranCatatan: saranCatatan,
    spreadsheetUrl: getSS_().getUrl(),
    transaksi: dlm.map(x => ({
      id: x.id, tanggal: x.tanggal, waktu: x.waktu, jenis: x.jenis, nominal: x.nominal,
      catatan: x.catatan, metode: x.metode, kategori: x.kategori, sumberKat: x.sumberKat,
    })),
  };
}

// ==========================================================
// Aksi Tulis (Transaksi, Budget, Bulk Kategori, Evaluasi)
// ==========================================================

function tambah_(req) {
  const cache = CacheService.getScriptCache();
  const rk = req.rid ? 'cd_add_' + String(req.rid).slice(0, 40) : null;
  if (rk && cache.get(rk)) return { ok: true, ulang: true };

  const nominal = nominalValid_(req.nominal);
  const catatan = String(req.catatan || '').trim().slice(0, 140);
  if (catatan.length < 1) throw new Error('E:catatan_kosong');
  const jenis = String(req.jenis || 'keluar') === 'masuk' ? 'masuk' : 'keluar';
  const tanggal = req.tanggal ? tglKalender_(req.tanggal) : hariIniWib_();
  if (!tanggal) throw new Error('E:tanggal_tidak_valid');
  const waktu = /^\d{2}:\d{2}$/.test(String(req.waktu || '')) ? String(req.waktu) : jamWib_();
  const metode = METODE_OK.indexOf(String(req.metode || '')) >= 0 ? String(req.metode) : 'QRIS';
  let kategori = String(req.kategori || '').trim().slice(0, 40);
  let sumberKat = kategori ? 'manual' : '';

  const lock = ambilKunci_();
  try {
    if (rk && cache.get(rk)) return { ok: true, ulang: true };
    if (!kategori && jenis === 'keluar') {
      const tebak = tebakKategori_(catatan, semuaBudget_());
      if (tebak) { kategori = tebak; sumberKat = 'auto'; }
    }
    const sh = sheetSiap_(SH.TRX);
    const id = Utilities.getUuid().replace(/-/g, '').slice(0, 10);
    sh.appendRow([id, tanggal, waktu, jenis, nominal, amanSel_(catatan), metode, amanSel_(kategori), sumberKat, new Date(), '']);
    if (rk) cache.put(rk, '1', 900);
    return { ok: true, id: id, kategori: kategori };
  } finally {
    SpreadsheetApp.flush();
    lock.releaseLock();
  }
}

function edit_(req) {
  const id = String(req.id || '').trim();
  if (!id) throw new Error('E:transaksi_tidak_ada');
  const nominal = nominalValid_(req.nominal);
  const catatan = String(req.catatan || '').trim().slice(0, 140);
  if (catatan.length < 1) throw new Error('E:catatan_kosong');
  const jenis = String(req.jenis || 'keluar') === 'masuk' ? 'masuk' : 'keluar';
  const tanggal = tglKalender_(req.tanggal);
  if (!tanggal) throw new Error('E:tanggal_tidak_valid');
  const metode = METODE_OK.indexOf(String(req.metode || '')) >= 0 ? String(req.metode) : 'QRIS';
  const kategori = String(req.kategori || '').trim().slice(0, 40);

  const lock = ambilKunci_();
  try {
    const sh = sheetSiap_(SH.TRX);
    const rows = sh.getDataRange().getValues();
    const idx = rows.findIndex((r, i) => i > 0 && String(r[0]).trim() === id && String(r[10] || '').trim().toLowerCase() !== 'ya');
    if (idx < 0) throw new Error('E:transaksi_tidak_ada');
    const lamaKat = String(rows[idx][7] || '').trim();
    const sumber = kategori ? (kategori === lamaKat ? String(rows[idx][8] || 'manual') : 'manual') : '';
    const waktu = /^\d{2}:\d{2}$/.test(String(req.waktu || '')) ? String(req.waktu) : jamStr_(rows[idx][2]);
    sh.getRange(idx + 1, 2, 1, 8).setValues([[tanggal, waktu, jenis, nominal, amanSel_(catatan), metode, amanSel_(kategori), sumber]]);
    return { ok: true, id: id };
  } finally {
    SpreadsheetApp.flush();
    lock.releaseLock();
  }
}

function hapus_(req) {
  const id = String(req.id || '').trim();
  if (!id) throw new Error('E:transaksi_tidak_ada');
  const lock = ambilKunci_();
  try {
    const sh = sheetSiap_(SH.TRX);
    const rows = sh.getDataRange().getValues();
    const idx = rows.findIndex((r, i) => i > 0 && String(r[0]).trim() === id);
    if (idx < 0) throw new Error('E:transaksi_tidak_ada');
    sh.getRange(idx + 1, 11).setValue('ya');
    return { ok: true };
  } finally {
    SpreadsheetApp.flush();
    lock.releaseLock();
  }
}

/** Fase 2: simpan daftar kategori, batas budget bulanan, dan kata kunci auto-kategorisasi. */
function simpanBudget_(req) {
  const list = Array.isArray(req.items) ? req.items : [];
  const bersih = [], seen = {};
  list.forEach(x => {
    const kat = String((x && x.kategori) || '').trim().slice(0, 40);
    if (!kat || seen[kat.toLowerCase()]) return;
    seen[kat.toLowerCase()] = true;
    const batas = x.batas === '' || x.batas == null ? 0 : Math.max(0, Math.min(NOMINAL_MAKS, Math.floor(Number(x.batas) || 0)));
    const kw = String((x && x.kataKunci) || '').trim().slice(0, 200);
    bersih.push([amanSel_(kat), batas, amanSel_(kw), 'ya', new Date()]);
  });
  const lock = ambilKunci_();
  try {
    const sh = sheetSiap_(SH.BUDGET);
    if (sh.getLastRow() > 1) sh.getRange(2, 1, sh.getLastRow() - 1, 5).clearContent();
    if (bersih.length) sh.getRange(2, 1, bersih.length, 5).setValues(bersih);
    return { ok: true, jumlah: bersih.length };
  } finally {
    SpreadsheetApp.flush();
    lock.releaseLock();
  }
}

/** Fase 2: tandai kategori banyak transaksi sekaligus (mis. setelah evaluasi bulan pertama). */
function bulkKategori_(req) {
  const items = Array.isArray(req.items) ? req.items : [];
  if (!items.length) return { ok: true, diubah: 0 };
  const map = {};
  items.forEach(x => {
    const id = String((x && x.id) || '').trim(), kat = String((x && x.kategori) || '').trim().slice(0, 40);
    if (id && kat) map[id] = { kat: amanSel_(kat), sumber: String((x && x.sumber) || 'ai').slice(0, 16) };
  });
  const lock = ambilKunci_();
  try {
    const sh = sheetSiap_(SH.TRX);
    const rows = sh.getDataRange().getValues();
    let n = 0;
    for (let i = 1; i < rows.length; i++) {
      const m = map[String(rows[i][0] || '').trim()];
      if (m) {
        sh.getRange(i + 1, 8, 1, 2).setValues([[m.kat, m.sumber]]);
        n++;
      }
    }
    return { ok: true, diubah: n };
  } finally {
    SpreadsheetApp.flush();
    lock.releaseLock();
  }
}

/** Fase 2: simpan catatan evaluasi akhir bulan ke sheet Evaluasi. */
function simpanEvaluasi_(req) {
  const bulan = String(req.bulan || '').trim();
  if (!/^\d{4}-(0[1-9]|1[0-2])$/.test(bulan)) throw new Error('E:tanggal_tidak_valid');
  const catatan = String(req.catatan || '').trim().slice(0, 2000);
  const lock = ambilKunci_();
  try {
    const all = semuaTrx_().filter(x => x.tanggal.slice(0, 7) === bulan);
    const keluar = all.filter(x => x.jenis === 'keluar').reduce((s, x) => s + x.nominal, 0);
    const masuk = all.filter(x => x.jenis === 'masuk').reduce((s, x) => s + x.nominal, 0);
    const sh = sheetSiap_(SH.EVAL);
    const rows = sh.getDataRange().getValues();
    const idx = rows.findIndex((r, i) => i > 0 && String(r[0] || '').trim().slice(0, 7) === bulan);
    const baris = [bulan, keluar, masuk, amanSel_(catatan), new Date()];
    if (idx >= 0) sh.getRange(idx + 1, 1, 1, 5).setValues([baris]);
    else sh.appendRow(baris);
    return { ok: true };
  } finally {
    SpreadsheetApp.flush();
    lock.releaseLock();
  }
}
