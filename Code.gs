/**
 * SISTEM INVENTARIS BARANG - BACKEND (Google Apps Script)
 * Database: Google Sheets. Frontend: file HTML/CSS/JS terpisah (GitHub Pages).
 *
 * Cara pakai singkat:
 * 1. Isi SPREADSHEET_ID di bawah.
 * 2. Jalankan initializeDatabase() sekali dari editor Apps Script.
 * 3. Deploy > New deployment > Web app (Execute as: Me, Who has access: Anyone).
 */

const SPREADSHEET_ID = '1N9yxz8MrwAUQg8npLyQ42d1J5CjIorFqRv_OMkTrYwY';

// Kepemilikan tidak punya sheet sendiri (sesuai struktur database), jadi daftarnya tetap di kode.
const KEPEMILIKAN = ['Milik Sendiri', 'Sewa', 'Pinjaman', 'Hibah'];

const SCHEMA = {
  Barang: ['ID', 'Nama', 'Merek', 'Spesifikasi', 'Satuan', 'Jumlah Stok', 'Kondisi', 'Kepemilikan', 'Unit', 'Lokasi'],
  Satuan: ['ID', 'Nama Satuan'],
  Kondisi: ['ID', 'Nama Kondisi'],
  Lokasi: ['ID', 'Nama Lokasi'],
  Unit: ['ID', 'Nama Unit']
};

// Data awal, hanya diisi jika sheet masih kosong
const DEFAULTS = {
  Satuan: ['Pcs', 'Unit', 'Set', 'Box', 'Pack'],
  Kondisi: ['Baik', 'Rusak'],
  Lokasi: ['Gudang Utama'],
  Unit: ['Umum']
};

// Posisi kolom (index mulai 0) di sheet Barang yang menyimpan nama referensi
const REF_COL = { Satuan: 4, Kondisi: 6, Unit: 8, Lokasi: 9 };
const REF_PREFIX = { Satuan: 'SAT', Kondisi: 'KON', Lokasi: 'LOK', Unit: 'UNT' };

/* ===================== DATABASE ===================== */

function getSpreadsheet() {
  if (!SPREADSHEET_ID || SPREADSHEET_ID.indexOf('GANTI_') === 0) {
    throw new Error('SPREADSHEET_ID belum diisi di Code.gs.');
  }
  return SpreadsheetApp.openById(SPREADSHEET_ID);
}

/** Jalankan sekali secara manual. Aman dijalankan ulang: tidak menghapus data. */
function initializeDatabase() {
  const ss = getSpreadsheet();
  Object.keys(SCHEMA).forEach(function (name) {
    const headers = SCHEMA[name];
    let sh = ss.getSheetByName(name);
    if (!sh) sh = ss.insertSheet(name);

    // Kolom teks diformat sebagai plain text agar isi seperti "=abc" tidak dibaca sebagai rumus
    headers.forEach(function (h, i) {
      if (!(name === 'Barang' && h === 'Jumlah Stok')) sh.getRange(1, i + 1, sh.getMaxRows(), 1).setNumberFormat('@');
    });

    const current = sh.getRange(1, 1, 1, headers.length).getValues()[0];
    if (current.join('|') !== headers.join('|')) {
      sh.getRange(1, 1, 1, headers.length).setValues([headers]); // hanya baris header, data tidak disentuh
    }
    sh.getRange(1, 1, 1, headers.length).setFontWeight('bold').setBackground('#f1eeff');
    sh.setFrozenRows(1);

    if (DEFAULTS[name] && sh.getLastRow() < 2) {
      const ids = [];
      const rows = DEFAULTS[name].map(function (n) {
        const id = generateUniqueId(REF_PREFIX[name], ids);
        ids.push(id);
        return [id, n];
      });
      sh.getRange(2, 1, rows.length, 2).setValues(rows);
    }
  });
  const def = ss.getSheetByName('Sheet1');
  if (def && ss.getSheets().length > 1 && def.getLastRow() === 0) ss.deleteSheet(def);
  return 'Database siap.';
}

function getSheet_(name) {
  const ss = getSpreadsheet();
  let sh = ss.getSheetByName(name);
  if (!sh) { initializeDatabase(); sh = ss.getSheetByName(name); }
  return sh;
}

function readRows_(name) {
  const sh = getSheet_(name);
  const v = sh.getDataRange().getValues();
  return v.slice(1).filter(function (r) { return String(r[0]).trim() !== ''; });
}

function generateUniqueId(prefix, existingIds) {
  const used = {};
  (existingIds || []).forEach(function (i) { used[i] = true; });
  let id;
  do {
    id = prefix + '-' + Utilities.formatDate(new Date(), 'Asia/Jakarta', 'yyMMdd') + '-' +
      Math.random().toString(36).substring(2, 6).toUpperCase();
  } while (used[id]);
  return id;
}

function findRow_(sh, id) {
  const last = sh.getLastRow();
  if (last < 2) return -1;
  const ids = sh.getRange(2, 1, last - 1, 1).getValues().map(function (r) { return String(r[0]); });
  const i = ids.indexOf(String(id));
  return i < 0 ? -1 : i + 2;
}

function withLock_(fn) {
  const lock = LockService.getScriptLock();
  try { lock.waitLock(20000); } catch (e) { throw new Error('Server sibuk, silakan coba lagi.'); }
  try { return fn(); } finally { lock.releaseLock(); }
}

function str_(v) { return v === null || v === undefined ? '' : String(v).trim(); }

/* ===================== BARANG ===================== */

function toBarang_(r) {
  return {
    id: String(r[0]), nama: String(r[1]), merek: String(r[2]), spesifikasi: String(r[3]),
    satuan: String(r[4]), stok: Number(r[5]) || 0, kondisi: String(r[6]),
    kepemilikan: String(r[7]), unit: String(r[8]), lokasi: String(r[9])
  };
}

function getAllBarang() { return readRows_('Barang').map(toBarang_); }

function getBarangById(p) {
  const id = str_(p && p.id);
  const found = getAllBarang().filter(function (b) { return b.id === id; })[0];
  if (!found) throw new Error('Barang tidak ditemukan.');
  return found;
}

function validateBarang_(p) {
  p = p || {};
  const d = {
    nama: str_(p.nama), merek: str_(p.merek), spesifikasi: str_(p.spesifikasi),
    satuan: str_(p.satuan), kondisi: str_(p.kondisi), kepemilikan: str_(p.kepemilikan),
    unit: str_(p.unit), lokasi: str_(p.lokasi)
  };
  if (!d.nama) throw new Error('Nama barang wajib diisi.');
  if (d.nama.length > 150) throw new Error('Nama barang maksimal 150 karakter.');
  if (d.merek.length > 100) throw new Error('Merek maksimal 100 karakter.');
  if (d.spesifikasi.length > 500) throw new Error('Spesifikasi maksimal 500 karakter.');
  const raw = str_(p.stok);
  const stok = Number(raw);
  if (raw === '' || !isFinite(stok) || stok < 0) throw new Error('Jumlah stok harus berupa angka 0 atau lebih.');
  d.stok = stok;
  [['Satuan', 'satuan'], ['Kondisi', 'kondisi'], ['Unit', 'unit'], ['Lokasi', 'lokasi']].forEach(function (x) {
    const names = readRows_(x[0]).map(function (r) { return String(r[1]); });
    if (names.indexOf(d[x[1]]) < 0) throw new Error(x[0] + ' tidak valid. Pilih dari daftar yang tersedia.');
  });
  if (KEPEMILIKAN.indexOf(d.kepemilikan) < 0) throw new Error('Kepemilikan tidak valid.');
  return d;
}

function barangToRow_(id, d) {
  return [id, d.nama, d.merek, d.spesifikasi, d.satuan, d.stok, d.kondisi, d.kepemilikan, d.unit, d.lokasi];
}

function addBarang(p) {
  const d = validateBarang_(p);
  const sh = getSheet_('Barang');
  const ids = readRows_('Barang').map(function (r) { return String(r[0]); });
  const id = generateUniqueId('BRG', ids);
  sh.appendRow(barangToRow_(id, d));
  return toBarang_(barangToRow_(id, d));
}

function updateBarang(p) {
  const id = str_(p && p.id);
  const sh = getSheet_('Barang');
  const row = findRow_(sh, id);
  if (row < 0) throw new Error('Barang tidak ditemukan. Mungkin sudah dihapus.');
  const d = validateBarang_(p);
  sh.getRange(row, 1, 1, 10).setValues([barangToRow_(id, d)]);
  return toBarang_(barangToRow_(id, d));
}

function deleteBarang(p) {
  const id = str_(p && p.id);
  const sh = getSheet_('Barang');
  const row = findRow_(sh, id);
  if (row < 0) throw new Error('Barang tidak ditemukan. Mungkin sudah dihapus.');
  sh.deleteRow(row);
  return { id: id };
}

/* ===================== DATA REFERENSI ===================== */

function getAllRef_(name) {
  return readRows_(name).map(function (r) { return { id: String(r[0]), nama: String(r[1]) }; });
}

function cleanRefName_(p, label) {
  const nama = str_(p && p.nama);
  if (!nama) throw new Error('Nama ' + label + ' wajib diisi.');
  if (nama.length > 80) throw new Error('Nama ' + label + ' maksimal 80 karakter.');
  return nama;
}

function isDuplicateRef_(name, nama, exceptId) {
  return readRows_(name).some(function (r) {
    return String(r[0]) !== exceptId && String(r[1]).toLowerCase() === nama.toLowerCase();
  });
}

function addRef_(name, p) {
  const nama = cleanRefName_(p, name);
  if (isDuplicateRef_(name, nama, '')) throw new Error(name + ' "' + nama + '" sudah ada.');
  const sh = getSheet_(name);
  const id = generateUniqueId(REF_PREFIX[name], readRows_(name).map(function (r) { return String(r[0]); }));
  sh.appendRow([id, nama]);
  return { id: id, nama: nama };
}

function updateRef_(name, p) {
  const id = str_(p && p.id);
  const nama = cleanRefName_(p, name);
  const sh = getSheet_(name);
  const row = findRow_(sh, id);
  if (row < 0) throw new Error(name + ' tidak ditemukan.');
  if (isDuplicateRef_(name, nama, id)) throw new Error(name + ' "' + nama + '" sudah ada.');
  const old = String(sh.getRange(row, 2).getValue());
  sh.getRange(row, 2).setValue(nama);
  // Barang menyimpan nama (bukan ID), jadi nama baru harus ikut diperbarui di sheet Barang
  if (old !== nama) {
    const bs = getSheet_('Barang');
    const last = bs.getLastRow();
    if (last > 1) {
      const rng = bs.getRange(2, REF_COL[name] + 1, last - 1, 1);
      const vals = rng.getValues();
      let changed = false;
      vals.forEach(function (v) { if (String(v[0]) === old) { v[0] = nama; changed = true; } });
      if (changed) rng.setValues(vals);
    }
  }
  return { id: id, nama: nama };
}

function deleteRef_(name, p) {
  const id = str_(p && p.id);
  const sh = getSheet_(name);
  const row = findRow_(sh, id);
  if (row < 0) throw new Error(name + ' tidak ditemukan.');
  const nama = String(sh.getRange(row, 2).getValue());
  const used = readRows_('Barang').filter(function (r) { return String(r[REF_COL[name]]) === nama; }).length;
  if (used > 0) {
    throw new Error(name + ' "' + nama + '" tidak bisa dihapus karena masih digunakan oleh ' + used + ' barang.');
  }
  sh.deleteRow(row);
  return { id: id };
}

function getAllSatuan() { return getAllRef_('Satuan'); }
function addSatuan(p) { return addRef_('Satuan', p); }
function updateSatuan(p) { return updateRef_('Satuan', p); }
function deleteSatuan(p) { return deleteRef_('Satuan', p); }

function getAllKondisi() { return getAllRef_('Kondisi'); }
function addKondisi(p) { return addRef_('Kondisi', p); }
function updateKondisi(p) { return updateRef_('Kondisi', p); }
function deleteKondisi(p) { return deleteRef_('Kondisi', p); }

function getAllLokasi() { return getAllRef_('Lokasi'); }
function addLokasi(p) { return addRef_('Lokasi', p); }
function updateLokasi(p) { return updateRef_('Lokasi', p); }
function deleteLokasi(p) { return deleteRef_('Lokasi', p); }

function getAllUnit() { return getAllRef_('Unit'); }
function addUnit(p) { return addRef_('Unit', p); }
function updateUnit(p) { return updateRef_('Unit', p); }
function deleteUnit(p) { return deleteRef_('Unit', p); }

/** Semua pilihan dropdown dalam satu request. */
function getReferensi() {
  const names = function (list) { return list.map(function (x) { return x.nama; }); };
  return {
    satuan: names(getAllSatuan()), kondisi: names(getAllKondisi()),
    lokasi: names(getAllLokasi()), unit: names(getAllUnit()), kepemilikan: KEPEMILIKAN.slice()
  };
}

/* ===================== DASHBOARD & LAPORAN ===================== */

function groupBy_(rows, key) {
  const map = {};
  rows.forEach(function (b) {
    const k = b[key] || '(kosong)';
    if (!map[k]) map[k] = { nama: k, jenis: 0, stok: 0 };
    map[k].jenis += 1;
    map[k].stok += b.stok;
  });
  return Object.keys(map).map(function (k) { return map[k]; });
}

function sumStok_(rows) { return rows.reduce(function (s, b) { return s + b.stok; }, 0); }

function getDashboardStats() {
  const b = getAllBarang();
  const baik = b.filter(function (x) { return x.kondisi.trim().toLowerCase() === 'baik'; });
  const rusak = b.filter(function (x) { return x.kondisi.toLowerCase().indexOf('rusak') > -1; });
  return {
    totalJenis: b.length,
    totalStok: sumStok_(b),
    totalLokasi: getAllLokasi().length,
    jenisBaik: baik.length, stokBaik: sumStok_(baik),
    jenisRusak: rusak.length, stokRusak: sumStok_(rusak),
    kondisi: groupBy_(b, 'kondisi'),
    lokasi: groupBy_(b, 'lokasi').sort(function (x, y) { return y.stok - x.stok; }),
    terbaru: b.slice(-6).reverse() // data baru selalu ditambahkan di baris paling bawah
  };
}

function getLaporan(p) {
  p = p || {};
  const jenis = ['semua', 'lokasi', 'kondisi', 'kepemilikan', 'unit'].indexOf(p.jenis) > -1 ? p.jenis : 'semua';
  const q = str_(p.q).toLowerCase();
  const toNum = function (v) { return str_(v) === '' ? null : Number(v); };
  const min = toNum(p.stokMin), max = toNum(p.stokMax);
  if ((min !== null && !isFinite(min)) || (max !== null && !isFinite(max))) throw new Error('Rentang stok tidak valid.');
  if (min !== null && max !== null && min > max) throw new Error('Stok minimum tidak boleh lebih besar dari maksimum.');

  let rows = getAllBarang().filter(function (b) {
    return (!p.kondisi || b.kondisi === p.kondisi) && (!p.lokasi || b.lokasi === p.lokasi) &&
      (!p.kepemilikan || b.kepemilikan === p.kepemilikan) && (!p.unit || b.unit === p.unit) &&
      (!q || (b.nama + ' ' + b.merek + ' ' + b.spesifikasi).toLowerCase().indexOf(q) > -1) &&
      (min === null || b.stok >= min) && (max === null || b.stok <= max);
  });
  if (jenis !== 'semua') {
    rows.sort(function (a, b) { return String(a[jenis]).localeCompare(String(b[jenis])) || a.nama.localeCompare(b.nama); });
  }
  return {
    jenis: jenis, rows: rows,
    groups: jenis === 'semua' ? [] : groupBy_(rows, jenis),
    summary: { totalJenis: rows.length, totalStok: sumStok_(rows) }
  };
}

/* ===================== ROUTER API ===================== */

const ACTIONS = {
  getReferensi: { fn: getReferensi },
  getAllBarang: { fn: getAllBarang },
  getBarangById: { fn: getBarangById },
  addBarang: { fn: addBarang, write: true, msg: 'Barang berhasil ditambahkan.' },
  updateBarang: { fn: updateBarang, write: true, msg: 'Barang berhasil diperbarui.' },
  deleteBarang: { fn: deleteBarang, write: true, msg: 'Barang berhasil dihapus.' },
  getAllSatuan: { fn: getAllSatuan }, addSatuan: { fn: addSatuan, write: true, msg: 'Satuan berhasil ditambahkan.' },
  updateSatuan: { fn: updateSatuan, write: true, msg: 'Satuan berhasil diperbarui.' },
  deleteSatuan: { fn: deleteSatuan, write: true, msg: 'Satuan berhasil dihapus.' },
  getAllKondisi: { fn: getAllKondisi }, addKondisi: { fn: addKondisi, write: true, msg: 'Kondisi berhasil ditambahkan.' },
  updateKondisi: { fn: updateKondisi, write: true, msg: 'Kondisi berhasil diperbarui.' },
  deleteKondisi: { fn: deleteKondisi, write: true, msg: 'Kondisi berhasil dihapus.' },
  getAllLokasi: { fn: getAllLokasi }, addLokasi: { fn: addLokasi, write: true, msg: 'Lokasi berhasil ditambahkan.' },
  updateLokasi: { fn: updateLokasi, write: true, msg: 'Lokasi berhasil diperbarui.' },
  deleteLokasi: { fn: deleteLokasi, write: true, msg: 'Lokasi berhasil dihapus.' },
  getAllUnit: { fn: getAllUnit }, addUnit: { fn: addUnit, write: true, msg: 'Unit berhasil ditambahkan.' },
  updateUnit: { fn: updateUnit, write: true, msg: 'Unit berhasil diperbarui.' },
  deleteUnit: { fn: deleteUnit, write: true, msg: 'Unit berhasil dihapus.' },
  getDashboardStats: { fn: getDashboardStats },
  getLaporan: { fn: getLaporan }
};

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

function handle_(action, payload, allowWrite) {
  const def = ACTIONS[action];
  if (!def) return json_({ success: false, message: 'Aksi tidak dikenal.', data: null });
  if (def.write && !allowWrite) return json_({ success: false, message: 'Perubahan data hanya lewat POST.', data: null });
  try {
    const data = def.write ? withLock_(function () { return def.fn(payload || {}); }) : def.fn(payload || {});
    return json_({ success: true, message: def.msg || 'OK', data: data });
  } catch (err) {
    return json_({ success: false, message: err.message || String(err), data: null });
  }
}

/** GET: hanya untuk membaca data (dan cek status API). */
function doGet(e) {
  const p = (e && e.parameter) || {};
  if (!p.action) return json_({ success: true, message: 'API Sistem Inventaris aktif.', data: null });
  let payload = {};
  try { payload = p.payload ? JSON.parse(p.payload) : {}; } catch (err) {
    return json_({ success: false, message: 'Payload tidak valid.', data: null });
  }
  return handle_(p.action, payload, false);
}

/** POST: dipakai frontend. Body berupa teks JSON: {"action": "...", "payload": {...}} */
function doPost(e) {
  let body;
  try { body = JSON.parse(e.postData.contents); } catch (err) {
    return json_({ success: false, message: 'Request tidak valid.', data: null });
  }
  return handle_(String(body.action || ''), body.payload, true);
}
