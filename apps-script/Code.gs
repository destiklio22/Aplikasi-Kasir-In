const TAB = {
  PRODUK: 'Produk',
  TRANSAKSI: 'Transaksi',
  DETAIL_TRANSAKSI: 'Detail_Transaksi',
  LOG_STOK: 'Log_Stok',
  SHIFT: 'Shift',
  KAS_DAN_DANA: 'Kas_Dan_Dana',
  BEBAN_SEWA: 'Beban_Sewa',
  PENGATURAN: 'Pengaturan',
};

const HEADER_TAB = {
  Produk: [
    'kode_barang', 'nama_barang', 'kategori', 'harga_modal',
    'harga_jual', 'stok', 'batas_stok_menipis', 'diperbarui_pada',
  ],
  Transaksi: [
    'id_transaksi', 'id_shift', 'waktu', 'kasir', 'subtotal',
    'diskon', 'total_bayar', 'total_modal', 'laba_kotor',
    'uang_diterima', 'kembalian', 'metode_bayar', 'status',
  ],
  Detail_Transaksi: [
    'id_transaksi', 'kode_barang', 'nama_barang', 'jumlah',
    'harga_modal', 'harga_jual', 'subtotal_baris',
  ],
  Log_Stok: [
    'id_log', 'waktu', 'kasir', 'kode_barang', 'jenis_mutasi',
    'perubahan_stok', 'stok_awal', 'stok_akhir', 'id_referensi', 'catatan',
  ],
  Shift: [
    'id_shift', 'kasir', 'waktu_buka', 'waktu_tutup', 'kas_awal_laci',
    'saldo_awal_dana', 'perkiraan_kas_laci', 'kas_aktual_laci',
    'selisih_kas', 'saldo_akhir_dana', 'status', 'catatan',
  ],
  Kas_Dan_Dana: [
    'id_mutasi', 'id_shift', 'waktu', 'kasir', 'jenis',
    'nominal_utama', 'biaya_admin', 'potongan_provider', 'kanal', 'catatan',
  ],
  Beban_Sewa: [
    'id_beban', 'tanggal', 'kasir', 'kategori',
    'nominal', 'alokasi_bulanan', 'catatan',
  ],
  Pengaturan: ['kunci', 'nilai'],
};

function siapkanDatabase() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  Object.keys(HEADER_TAB).forEach((namaTab) => {
    let sheet = ss.getSheetByName(namaTab);
    if (!sheet) {
      sheet = ss.insertSheet(namaTab);
      sheet.appendRow(HEADER_TAB[namaTab]);
      sheet.setFrozenRows(1);
    }
  });

  const sheetPengaturan = ss.getSheetByName(TAB.PENGATURAN);
  if (sheetPengaturan.getLastRow() === 1) {
    [
      ['nama_toko', 'Aplikasi Kasir Berung Paklekor Jem'],
      ['token_api', 'GANTI_TOKEN_RAHASIA'],
      ['sewa_bulanan', 1500000],
      ['persen_pemilik', 60],
      ['persen_karyawan', 40],
      ['mode_bagi_hasil', 'BAGI_HASIL'],
      ['jumlah_karyawan', 2],
    ].forEach((baris) => sheetPengaturan.appendRow(baris));
  }
  return { ok: true };
}

function responJson(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function ambilPengaturan(ss) {
  const rows = ss.getSheetByName(TAB.PENGATURAN).getDataRange().getValues();
  const map = {};
  for (let i = 1; i < rows.length; i++) {
    if (rows[i][0]) map[String(rows[i][0])] = rows[i][1];
  }
  return map;
}

function doGet(e) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const aksi = String((e && e.parameter && e.parameter.aksi) || 'ping').toLowerCase();
    const token = (e && e.parameter && e.parameter.token) || '';
    const pengaturan = ambilPengaturan(ss);

    if (aksi === 'ping') return responJson({ ok: true, status: 'online' });
    if (String(pengaturan.token_api) !== String(token)) {
      return responJson({ ok: false, error: 'Token API tidak valid.' });
    }

    if (aksi === 'produk') {
      const rows = ss.getSheetByName(TAB.PRODUK).getDataRange().getValues().slice(1);
      return responJson({
        ok: true,
        data: rows.map((r) => ({
          kode_barang: String(r[0]),
          nama_barang: r[1],
          kategori: r[2],
          harga_modal: Number(r[3] || 0),
          harga_jual: Number(r[4] || 0),
          stok: Number(r[5] || 0),
          batas_stok_menipis: Number(r[6] || 5),
          diperbarui_pada: r[7],
        })),
      });
    }

    if (aksi === 'laporan') {
      const periode = String((e.parameter && e.parameter.periode) || 'harian').toLowerCase();
      return responJson({ ok: true, data: hitungLaporan(ss, pengaturan, periode) });
    }

    return responJson({ ok: false, error: 'Aksi GET tidak dikenal.' });
  } catch (err) {
    return responJson({ ok: false, error: err.message });
  }
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(10000);
    const payload = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const pengaturan = ambilPengaturan(ss);

    if (String(pengaturan.token_api) !== String(payload.token || '')) {
      return responJson({ ok: false, error: 'Token API tidak valid.' });
    }

    const aksi = String(payload.aksi || '').toLowerCase();
    const d = payload.data || {};

    if (aksi === 'transaksi') return responJson(prosesTransaksi(ss, d));
    if (aksi === 'simpan_produk') return responJson(simpanProduk(ss, d));
    if (aksi === 'kas_dana') return responJson(prosesKasDanDana(ss, d));
    if (aksi === 'beban') return responJson(prosesBebanSewa(ss, d));
    if (aksi === 'buka_shift') return responJson(prosesBukaShift(ss, d));
    if (aksi === 'tutup_shift') return responJson(prosesTutupShift(ss, d));

    return responJson({ ok: false, error: 'Aksi POST tidak dikenal.' });
  } catch (err) {
    return responJson({ ok: false, error: err.message });
  } finally {
    lock.releaseLock();
  }
}

function prosesTransaksi(ss, d) {
  const sheetTrx = ss.getSheetByName(TAB.TRANSAKSI);
  const existing = sheetTrx.getDataRange().getValues();
  for (let i = 1; i < existing.length; i++) {
    if (String(existing[i][0]) === String(d.id_transaksi)) {
      return { ok: true, duplikat: true };
    }
  }

  const sheetProduk = ss.getSheetByName(TAB.PRODUK);
  const dataProduk = sheetProduk.getDataRange().getValues();
  const petaBaris = {};
  for (let i = 1; i < dataProduk.length; i++) petaBaris[String(dataProduk[i][0])] = i + 1;

  const sheetDetail = ss.getSheetByName(TAB.DETAIL_TRANSAKSI);
  const sheetLog = ss.getSheetByName(TAB.LOG_STOK);
  const waktu = d.waktu || new Date().toISOString();
  let totalModal = 0;

  (d.items || []).forEach((it) => {
    const jumlah = Number(it.jumlah || 0);
    const modal = Number(it.harga_modal || 0);
    const jual = Number(it.harga_jual || 0);
    totalModal += modal * jumlah;

    sheetDetail.appendRow([d.id_transaksi, it.kode_barang, it.nama_barang, jumlah, modal, jual, jual * jumlah]);

    const baris = petaBaris[String(it.kode_barang)];
    if (baris) {
      const stokAwal = Number(sheetProduk.getRange(baris, 6).getValue() || 0);
      const stokAkhir = stokAwal - jumlah;
      sheetProduk.getRange(baris, 6).setValue(stokAkhir);
      sheetProduk.getRange(baris, 8).setValue(waktu);
      sheetLog.appendRow([
        'LOG-' + Date.now() + '-' + Math.floor(Math.random() * 1000),
        waktu, d.kasir || '', it.kode_barang, 'TERJUAL',
        -jumlah, stokAwal, stokAkhir, d.id_transaksi, 'Penjualan kasir',
      ]);
    }
  });

  const totalBayar = Number(d.total_bayar || 0);
  const labaKotor = totalBayar - totalModal;

  sheetTrx.appendRow([
    d.id_transaksi, d.id_shift || '', waktu, d.kasir || '',
    Number(d.subtotal || 0), Number(d.diskon || 0), totalBayar,
    totalModal, labaKotor, Number(d.uang_diterima || 0),
    Number(d.kembalian || 0), d.metode_bayar || 'TUNAI', 'SELESAI',
  ]);
  return { ok: true, id_transaksi: d.id_transaksi };
}

function simpanProduk(ss, d) {
  const sheet = ss.getSheetByName(TAB.PRODUK);
  const rows = sheet.getDataRange().getValues();
  const waktu = new Date().toISOString();

  for (let i = 1; i < rows.length; i++) {
    if (String(rows[i][0]) === String(d.kode_barang)) {
      const baris = i + 1;
      sheet.getRange(baris, 2).setValue(d.nama_barang);
      sheet.getRange(baris, 3).setValue(d.kategori || 'Umum');
      sheet.getRange(baris, 4).setValue(Number(d.harga_modal || 0));
      sheet.getRange(baris, 5).setValue(Number(d.harga_jual || 0));
      sheet.getRange(baris, 6).setValue(Number(d.stok || 0));
      sheet.getRange(baris, 7).setValue(Number(d.batas_stok_menipis || 5));
      sheet.getRange(baris, 8).setValue(waktu);
      return { ok: true, aksi: 'diperbarui' };
    }
  }

  sheet.appendRow([
    d.kode_barang, d.nama_barang, d.kategori || 'Umum',
    Number(d.harga_modal || 0), Number(d.harga_jual || 0),
    Number(d.stok || 0), Number(d.batas_stok_menipis || 5), waktu,
  ]);
  return { ok: true, aksi: 'ditambah' };
}

function prosesKasDanDana(ss, d) {
  const sheet = ss.getSheetByName(TAB.KAS_DAN_DANA);
  const idMutasi = d.id_mutasi || 'KD-' + Date.now();
  sheet.appendRow([
    idMutasi, d.id_shift || '', d.waktu || new Date().toISOString(), d.kasir || '',
    d.jenis || 'TARIK_DANA', Number(d.nominal_utama || 0),
    Number(d.biaya_admin || 0), Number(d.potongan_provider || 0),
    d.kanal || 'DANA', d.catatan || '',
  ]);
  return { ok: true, id_mutasi: idMutasi };
}

function prosesBebanSewa(ss, d) {
  const sheet = ss.getSheetByName(TAB.BEBAN_SEWA);
  const idBeban = d.id_beban || 'EXP-' + Date.now();
  sheet.appendRow([
    idBeban, d.tanggal || new Date().toISOString().slice(0, 10), d.kasir || '',
    d.kategori || 'OPERASIONAL', Number(d.nominal || 0),
    d.alokasi_bulanan ? 'YA' : 'TIDAK', d.catatan || '',
  ]);
  return { ok: true, id_beban: idBeban };
}

function prosesBukaShift(ss, d) {
  ss.getSheetByName(TAB.SHIFT).appendRow([
    d.id_shift, d.kasir || '', d.waktu_buka || new Date().toISOString(), '',
    Number(d.kas_awal_laci || 0), Number(d.saldo_awal_dana || 0),
    0, 0, 0, 0, 'BUKA', d.catatan || '',
  ]);
  return { ok: true, id_shift: d.id_shift };
}

function prosesTutupShift(ss, d) {
  const sheet = ss.getSheetByName(TAB.SHIFT);
  const rows = sheet.getDataRange().getValues();
  for (let i = 1; i < rows.length; i++) {
    if (String(rows[i][0]) === String(d.id_shift)) {
      const baris = i + 1;
      const perkiraan = Number(d.perkiraan_kas_laci || 0);
      const aktual = Number(d.kas_aktual_laci || 0);
      const selisih = aktual - perkiraan;
      sheet.getRange(baris, 4).setValue(d.waktu_tutup || new Date().toISOString());
      sheet.getRange(baris, 7).setValue(perkiraan);
      sheet.getRange(baris, 8).setValue(aktual);
      sheet.getRange(baris, 9).setValue(selisih);
      sheet.getRange(baris, 10).setValue(Number(d.saldo_akhir_dana || 0));
      sheet.getRange(baris, 11).setValue('TUTUP');
      sheet.getRange(baris, 12).setValue(d.catatan || '');
      return { ok: true, selisih_kas: selisih };
    }
  }
  return { ok: false, error: 'ID Shift tidak ditemukan.' };
}

function hitungLaporan(ss, pengaturan, periode) {
  const sekarang = new Date();
  const batasHari = periode === 'bulanan' ? 30 : periode === 'mingguan' ? 7 : 1;
  const mulaiMs = sekarang.getTime() - batasHari * 24 * 60 * 60 * 1000;

  let omzetBarang = 0;
  let labaKotorBarang = 0;
  ss.getSheetByName(TAB.TRANSAKSI).getDataRange().getValues().slice(1).forEach((r) => {
    if (String(r[12]) === 'BATAL') return;
    const t = new Date(r[2]).getTime();
    if (!isNaN(t) && t >= mulaiMs) {
      omzetBarang += Number(r[6] || 0);
      labaKotorBarang += Number(r[8] || 0);
    }
  });

  let labaJasaBersih = 0;
  ss.getSheetByName(TAB.KAS_DAN_DANA).getDataRange().getValues().slice(1).forEach((r) => {
    const t = new Date(r[2]).getTime();
    if (!isNaN(t) && t >= mulaiMs && (r[4] === 'TARIK_DANA' || r[4] === 'SETOR_DANA')) {
      labaJasaBersih += Number(r[6] || 0) - Number(r[7] || 0);
    }
  });

  let bebanTercatat = 0;
  ss.getSheetByName(TAB.BEBAN_SEWA).getDataRange().getValues().slice(1).forEach((r) => {
    const t = new Date(r[1]).getTime();
    if (!isNaN(t) && t >= mulaiMs && String(r[5]).toUpperCase() !== 'YA') {
      bebanTercatat += Number(r[4] || 0);
    }
  });

  const alokasiSewa = (Number(pengaturan.sewa_bulanan || 0) / 30) * batasHari;
  const labaBersih = labaKotorBarang + labaJasaBersih - (bebanTercatat + alokasiSewa);
  const persenPemilik = Number(pengaturan.persen_pemilik || 60);
  const persenKaryawan = Number(pengaturan.persen_karyawan || 40);
  const jumlahKaryawan = Math.max(1, Number(pengaturan.jumlah_karyawan || 2));
  const poolKaryawan = labaBersih * (persenKaryawan / 100);

  return {
    periode,
    omzet_barang: omzetBarang,
    laba_jasa_bersih: labaJasaBersih,
    beban_tercatat: bebanTercatat,
    alokasi_sewa: Math.round(alokasiSewa),
    laba_bersih: Math.round(labaBersih),
    bagi_hasil: {
      mode: pengaturan.mode_bagi_hasil || 'BAGI_HASIL',
      bagian_pemilik: Math.round(labaBersih * (persenPemilik / 100)),
      pool_karyawan: Math.round(poolKaryawan),
      per_karyawan: Math.round(poolKaryawan / jumlahKaryawan),
    },
  };
}
