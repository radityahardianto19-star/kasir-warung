/**
 * KASIR WARUNG - Backend (Google Apps Script)
 * Frontend ada di GitHub Pages (index.html). File ini hanya menyediakan API JSON ber-PIN.
 * Data otomatis disimpan di Google Sheets bernama "Data Warung" (dibuat otomatis di Drive Anda).
 */
const TZ = 'Asia/Jakarta';
const BATAS_HABIS = 5; // stok kurang dari ini = hampir habis
const PROPS = PropertiesService.getScriptProperties();

/* ---------- API ---------- */
// Hanya fungsi di daftar ini yang boleh dipanggil dari luar.
const API = {
  getInit: function () { return getInit(); },
  saveBarang: function (b) { return saveBarang(b); },
  saveTransaksi: function (cart, metode, bayar) { return saveTransaksi(cart, metode, bayar); },
  getClosing: function (tgl) { return getClosing(tgl); },
  tutupHari: function (tgl) { return tutupHari(tgl); },
  saveNama: function (n) { return saveNama(n); },
  saveQris: function (d) { return saveQris(d); },
  getQris: function () { return getQris(); },
  gantiPin: function (pinBaru) { return setPin_(pinBaru); },
  resetRiwayat: function () { return resetRiwayat(); }
};

function doGet() {
  return json_({ ok: true, data: { app: 'kasir-warung', adaPin: !!PROPS.getProperty('PIN_HASH') } });
}

function doPost(e) {
  try {
    const req = JSON.parse(e.postData.contents);
    const action = String(req.action || '');
    if (action === 'status') {
      return json_({ ok: true, data: { adaPin: !!PROPS.getProperty('PIN_HASH') } });
    }
    if (action === 'setPin') { // hanya boleh jika PIN belum pernah dibuat
      if (PROPS.getProperty('PIN_HASH')) throw new Error('PIN sudah ada');
      return json_({ ok: true, data: setPin_((req.args || [])[0]) });
    }
    cekPin_(req.pin);
    if (!Object.prototype.hasOwnProperty.call(API, action)) throw new Error('Aksi tidak dikenal');
    return json_({ ok: true, data: API[action].apply(null, req.args || []) });
  } catch (err) {
    return json_({ ok: false, error: String(err && err.message ? err.message : err) });
  }
}

function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

/* ---------- PIN ---------- */
function hash_(pin) {
  return Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, 'kasir-warung:' + pin));
}
function setPin_(pin) {
  pin = String(pin || '');
  if (!/^\d{4,8}$/.test(pin)) throw new Error('PIN harus 4 sampai 8 angka');
  PROPS.setProperty('PIN_HASH', hash_(pin));
  return true;
}
function cekPin_(pin) {
  const cache = CacheService.getScriptCache();
  if (Number(cache.get('gagal') || 0) >= 10) throw new Error('Terlalu banyak salah PIN. Coba lagi 10 menit lagi.');
  const h = PROPS.getProperty('PIN_HASH');
  if (!h) throw new Error('PIN belum dibuat');
  if (hash_(String(pin || '')) !== h) {
    cache.put('gagal', String(Number(cache.get('gagal') || 0) + 1), 600);
    throw new Error('PIN salah');
  }
}

/* ---------- Database (Google Sheets) ---------- */
function getDb_() {
  let ss = null;
  const id = PROPS.getProperty('DB_ID');
  if (id) {
    try { ss = SpreadsheetApp.openById(id); } catch (e) { ss = null; }
  }
  if (!ss) {
    ss = SpreadsheetApp.create('Data Warung');
    PROPS.setProperty('DB_ID', ss.getId());
  }
  const defs = {
    'Barang': ['Kode', 'Nama', 'Satuan', 'Stok', 'Modal', 'Harga Jual'],
    'Transaksi': ['ID', 'Waktu', 'Metode', 'Total', 'Bayar', 'Kembali', 'Untung'],
    'Detail': ['ID', 'Waktu', 'Kode', 'Nama', 'Satuan', 'Qty', 'Harga', 'Modal'],
    'Closing': ['Tanggal', 'Jml Transaksi', 'Penjualan', 'Untung', 'Tunai', 'QRIS', 'Ditutup Pada']
  };
  Object.keys(defs).forEach(function (name) {
    let sh = ss.getSheetByName(name);
    if (!sh) {
      sh = ss.insertSheet(name);
      sh.getRange(1, 1, 1, defs[name].length).setValues([defs[name]]).setFontWeight('bold');
      sh.setFrozenRows(1);
      if (name === 'Barang') sh.getRange('A:A').setNumberFormat('@');
      if (name === 'Detail') { sh.getRange('C:C').setNumberFormat('@'); sh.getRange('B:B').setNumberFormat('@'); }
      if (name === 'Transaksi') sh.getRange('B:B').setNumberFormat('@');
      if (name === 'Closing') sh.getRange('A:A').setNumberFormat('@');
    }
  });
  const dflt = ss.getSheetByName('Sheet1');
  if (dflt && ss.getSheets().length > 1) { try { ss.deleteSheet(dflt); } catch (e) {} }
  return ss;
}

function now_() { return Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm:ss'); }
function today_() { return Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd'); }

/* ---------- Data barang ---------- */
function getBarang_() {
  const v = getDb_().getSheetByName('Barang').getDataRange().getValues();
  const out = [];
  for (let i = 1; i < v.length; i++) {
    if (!v[i][1]) continue;
    out.push({
      kode: String(v[i][0]), nama: String(v[i][1]), satuan: String(v[i][2] || 'pcs'),
      stok: Number(v[i][3]) || 0, modal: Number(v[i][4]) || 0, harga: Number(v[i][5]) || 0
    });
  }
  out.sort(function (a, b) { return a.nama.localeCompare(b.nama); });
  return out;
}

function getInit() {
  const ss = getDb_();
  const barang = getBarang_();
  return {
    nama: PROPS.getProperty('NAMA') || 'Warung Pak Harso',
    hariIni: today_(),
    barang: barang,
    rendah: barang.filter(function (b) { return b.stok < BATAS_HABIS; }),
    adaQris: !!PROPS.getProperty('QRIS_ID'),
    sheetUrl: ss.getUrl()
  };
}

function saveBarang(b) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const sh = getDb_().getSheetByName('Barang');
    const data = sh.getDataRange().getValues();
    let kode = String(b.kode || '').trim();
    const nama = String(b.nama || '').trim();
    const satuan = String(b.satuan || 'pcs').trim();
    const tambah = Number(b.tambah) || 0;
    const modal = Number(b.modal) || 0;
    const harga = Number(b.harga) || 0;
    if (!nama) throw new Error('Nama barang belum diisi');
    if (harga <= 0) throw new Error('Harga jual belum diisi');
    let row = -1;
    for (let i = 1; i < data.length; i++) {
      const sama = kode ? String(data[i][0]) === kode
                        : String(data[i][1]).toLowerCase() === nama.toLowerCase();
      if (sama) { row = i; break; }
    }
    if (row >= 0) {
      const stok = (Number(data[row][3]) || 0) + tambah;
      sh.getRange(row + 1, 2, 1, 5).setValues([[nama, satuan, stok, modal, harga]]);
    } else {
      if (!kode) kode = 'B' + Date.now();
      sh.appendRow([kode, nama, satuan, tambah, modal, harga]);
    }
    return getBarang_();
  } finally {
    lock.releaseLock();
  }
}

/* ---------- Transaksi ---------- */
function saveTransaksi(cart, metode, bayar) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    if (!cart || !cart.length) throw new Error('Keranjang kosong');
    const ss = getDb_();
    const shB = ss.getSheetByName('Barang');
    const data = shB.getDataRange().getValues();
    const idx = {};
    for (let i = 1; i < data.length; i++) idx[String(data[i][0])] = i;

    const waktu = now_();
    const id = 'T' + Utilities.formatDate(new Date(), TZ, 'yyMMddHHmmss');
    let total = 0, untung = 0;
    const detail = [];
    cart.forEach(function (c) {
      const i = idx[String(c.kode)];
      if (i === undefined) throw new Error('Barang tidak ditemukan: ' + c.kode);
      const qty = Number(c.qty) || 0;
      if (qty <= 0) throw new Error('Jumlah salah untuk ' + data[i][1]);
      const harga = Number(data[i][5]) || 0;
      const modal = Number(data[i][4]) || 0;
      total += Math.round(qty * harga);
      untung += Math.round(qty * (harga - modal));
      data[i][3] = (Number(data[i][3]) || 0) - qty;
      detail.push([id, waktu, String(data[i][0]), data[i][1], data[i][2], qty, harga, modal]);
    });
    metode = metode === 'QRIS' ? 'QRIS' : 'TUNAI';
    bayar = metode === 'QRIS' ? total : Number(bayar) || 0;
    if (bayar < total) throw new Error('Uang kurang');

    // kurangi stok
    const stokCol = data.slice(1).map(function (r) { return [r[3]]; });
    if (stokCol.length) shB.getRange(2, 4, stokCol.length, 1).setValues(stokCol);

    const shT = ss.getSheetByName('Transaksi');
    shT.appendRow([id, waktu, metode, total, bayar, bayar - total, untung]);
    const shD = ss.getSheetByName('Detail');
    shD.getRange(shD.getLastRow() + 1, 1, detail.length, 8).setValues(detail);

    const barang = getBarang_();
    return { id: id, total: total, kembali: bayar - total, barang: barang,
             rendah: barang.filter(function (b) { return b.stok < BATAS_HABIS; }) };
  } finally {
    lock.releaseLock();
  }
}

/* ---------- Closing ---------- */
function getClosing(tgl) {
  tgl = tgl || today_();
  const ss = getDb_();
  const det = ss.getSheetByName('Detail').getDataRange().getValues();
  const trx = ss.getSheetByName('Transaksi').getDataRange().getValues();
  const map = {};
  for (let i = 1; i < det.length; i++) {
    if (String(det[i][1]).indexOf(tgl) !== 0) continue;
    const key = String(det[i][2]);
    const qty = Number(det[i][5]) || 0, harga = Number(det[i][6]) || 0, modal = Number(det[i][7]) || 0;
    if (!map[key]) map[key] = { nama: det[i][3], satuan: det[i][4], qty: 0, penjualan: 0, untung: 0 };
    map[key].qty += qty;
    map[key].penjualan += Math.round(qty * harga);
    map[key].untung += Math.round(qty * (harga - modal));
  }
  const items = Object.keys(map).map(function (k) { return map[k]; })
    .sort(function (a, b) { return b.penjualan - a.penjualan; });
  let tunai = 0, qris = 0, jml = 0;
  for (let i = 1; i < trx.length; i++) {
    if (String(trx[i][1]).indexOf(tgl) !== 0) continue;
    jml++;
    if (trx[i][2] === 'QRIS') qris += Number(trx[i][3]) || 0; else tunai += Number(trx[i][3]) || 0;
  }
  const penjualan = items.reduce(function (s, x) { return s + x.penjualan; }, 0);
  const untung = items.reduce(function (s, x) { return s + x.untung; }, 0);
  const sudahTutup = ss.getSheetByName('Closing').getDataRange().getValues()
    .some(function (r, i) { return i > 0 && String(r[0]) === tgl; });
  return {
    tgl: tgl, items: items, jml: jml, penjualan: penjualan, untung: untung,
    tunai: tunai, qris: qris, sudahTutup: sudahTutup,
    rendah: getBarang_().filter(function (b) { return b.stok < BATAS_HABIS; })
  };
}

function tutupHari(tgl) {
  const c = getClosing(tgl);
  if (c.sudahTutup) throw new Error('Hari ini sudah ditutup');
  getDb_().getSheetByName('Closing')
    .appendRow([c.tgl, c.jml, c.penjualan, c.untung, c.tunai, c.qris, now_()]);
  return true;
}

/* ---------- Pengaturan ---------- */
function saveNama(nama) {
  PROPS.setProperty('NAMA', String(nama || '').trim() || 'Warung');
  return true;
}

function saveQris(dataUrl) {
  const m = /^data:(image\/[a-z]+);base64,(.+)$/.exec(dataUrl || '');
  if (!m) throw new Error('Gambar tidak valid');
  const blob = Utilities.newBlob(Utilities.base64Decode(m[2]), m[1], 'qris-warung');
  const old = PROPS.getProperty('QRIS_ID');
  if (old) { try { DriveApp.getFileById(old).setTrashed(true); } catch (e) {} }
  const f = DriveApp.createFile(blob);
  PROPS.setProperty('QRIS_ID', f.getId());
  return true;
}

function getQris() {
  const id = PROPS.getProperty('QRIS_ID');
  if (!id) return null;
  try {
    const b = DriveApp.getFileById(id).getBlob();
    return 'data:' + b.getContentType() + ';base64,' + Utilities.base64Encode(b.getBytes());
  } catch (e) { return null; }
}

/* ---------- Reset riwayat penjualan (stok TIDAK diubah) ---------- */
function resetRiwayat() {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const ss = getDb_();
    ['Transaksi', 'Detail', 'Closing'].forEach(function (n) {
      const sh = ss.getSheetByName(n);
      const last = sh.getLastRow();
      if (last > 1) sh.getRange(2, 1, last - 1, sh.getLastColumn()).clearContent();
    });
    return true;
  } finally {
    lock.releaseLock();
  }
}
