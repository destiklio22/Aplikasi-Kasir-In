/**
 * Backend Kasir Toko Kelontong 24 Jam (Google Apps Script)
 * Bahasa Indonesia - 9 Tab:
 * Produk, Transaksi, Detail_Transaksi, Log_Stok, Shift,
 * Kas_Dan_Dana, Beban_Sewa, Pengaturan, Arus_Keuangan
 */

const TAB = {
  PRODUK: 'Produk',
  TRANSAKSI: 'Transaksi',
  DETAIL_TRANSAKSI: 'Detail_Transaksi',
  LOG_STOK: 'Log_Stok',
  SHIFT: 'Shift',
  KAS_DAN_DANA: 'Kas_Dan_Dana',
  BEBAN_SEWA: 'Beban_Sewa',
  PENGATURAN: 'Pengaturan',
  ARUS_KEUANGAN: 'Arus_Keuangan',
};

const HEADER_TAB = {
  Produk: [
    'kode_barang', 'nama_barang', 'kategori', 'satuan_dasar',
    'harga_modal', 'harga_jual', 'stok', 'batas_stok_menipis', 'diperbarui_pada',
  ],
  Transaksi: [
    'id_transaksi', 'id_shift', 'waktu', 'kasir', 'subtotal',
    'diskon', 'total_bayar', 'total_modal', 'laba_kotor',
    'uang_diterima', 'kembalian', 'metode_bayar', 'status',
  ],
  Detail_Transaksi: [
    'id_transaksi', 'kode_barang', 'nama_barang', 'satuan_dasar',
    'jumlah', 'harga_modal', 'harga_jual', 'subtotal_baris',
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
  Arus_Keuangan: [
    'id_rekap', 'tanggal_rekap', 'periode', 'id_shift', 'kasir',
    'omzet_barang', 'modal_barang_terjual', 'laba_kotor_barang',
    'omzet_jasa_dana', 'laba_jasa_bersih', 'beban_tercatat',
    'alokasi_sewa', 'total_kebutuhan', 'laba_bersih',
    'bagian_pemilik', 'pool_karyawan', 'per_karyawan', 'catatan',
  ],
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
    const nilaiAwal = [
      ['nama_toko', 'Berung Paklekor Jem'],
      ['alamat_toko', ''],
      ['footer_struk', 'Terima kasih telah berbelanja'],
      ['token_api', 'GANTI_TOKEN_RAHASIA'],
      ['sewa_bulanan', 1500000],
      ['persen_pemilik', 60],
      ['persen_karyawan', 40],
      ['mode_bagi_hasil', 'BAGI_HASIL'],
      ['jumlah_karyawan', 2],
    ];
    nilaiAwal.forEach((baris) => sheetPengaturan.appendRow(baris));
  }

  return { ok: true, pesan: 'Database 9 tab bahasa Indonesia siap digunakan.' };
}

function responJson(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function ambilPengaturan(ss) {
  const sheet = ss.getSheetByName(TAB.PENGATURAN);
  const rows = sheet.getDataRange().getValues();
  const map = {};
  for (let i = 1; i < rows.length; i++) {
    if (rows[i][0]) map[String(rows[i][0]).trim()] = rows[i][1];
  }
  return map;
}

function doGet(e) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const aksi = String((e && e.parameter && e.parameter.aksi) || 'ping').toLowerCase();
    const token = String((e && e.parameter && e.parameter.token) || '').trim();
    const pengaturan = ambilPengaturan(ss);

    if (aksi === 'ping') {
      return responJson({ ok: true, status: 'online', waktu: new Date().toISOString() });
    }
    if (String(pengaturan.token_api || '').trim() !== token) {
      return responJson({ ok: false, error: 'Token API tidak valid.' });
    }

    if (aksi === 'produk') {
      const rows = ss.getSheetByName(TAB.PRODUK).getDataRange().getValues();
      const data = rows.slice(1).map((r) => ({
        kode_barang: String(r[0]),
        nama_barang: r[1],
        kategori: r[2] || 'Umum',
        satuan_dasar: r[3] || 'Satuan',
        harga_modal: Number(r[4] || 0),
        harga_jual: Number(r[5] || 0),
        stok: Number(r[6] || 0),
        batas_stok_menipis: Number(r[7] || 5),
        diperbarui_pada: r[8],
      }));
      return responJson({ ok: true, data });
    }

    if (aksi === 'pengaturan') {
      return responJson({ ok: true, data: pengaturan });
    }

    if (aksi === 'laporan') {
      const periode = String((e && e.parameter && e.parameter.periode) || 'harian').toLowerCase();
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

    if (String(pengaturan.token_api || '').trim() !== String(payload.token || '').trim()) {
      return responJson({ ok: false, error: 'Token API tidak valid.' });
    }

    const aksi = String(payload.aksi || '').toLowerCase();
    const d = payload.data || {};

    if (aksi === 'transaksi') return responJson(prosesTransaksi(ss, d));
    if (aksi === 'kulakan' || aksi === 'koreksi') {
      return responJson(prosesMutasiStok(ss, d, aksi === 'kulakan' ? 'KULAKAN' : 'KOREKSI'));
    }
    if (aksi === 'kas_dana') return responJson(prosesKasDanDana(ss, d));
    if (aksi === 'beban') return responJson(prosesBebanSewa(ss, d));
    if (aksi === 'buka_shift') return responJson(prosesBukaShift(ss, d));
    if (aksi === 'tutup_shift') return responJson(prosesTutupShift(ss, d));
    if (aksi === 'simpan_produk') return responJson(simpanProduk(ss, d));
    if (aksi === 'simpan_pengaturan') return responJson(simpanPengaturan(ss, d));
    if (aksi === 'simpan_arus_keuangan') return responJson(simpanArusKeuangan(ss, pengaturan, d));

    return responJson({ ok: false, error: 'Aksi POST tidak dikenal: ' + aksi });
  } catch (err) {
    return responJson({ ok: false, error: err.message });
  } finally {
    lock.releaseLock();
  }
}

function simpanArusKeuangan(ss, pengaturan, d) {
  let sheet = ss.getSheetByName(TAB.ARUS_KEUANGAN);
  if (!sheet) {
    sheet = ss.insertSheet(TAB.ARUS_KEUANGAN);
    sheet.appendRow(HEADER_TAB.Arus_Keuangan);
    sheet.setFrozenRows(1);
  }

  const periode = String(d.periode || 'harian').toLowerCase();
  const lap = d.laporan || hitungLaporan(ss, pengaturan, periode);
  const bh = lap.bagi_hasil || {};
  const idRekap = d.id_rekap || 'RKP-' + Date.now();
  const tanggalRekap = d.tanggal_rekap || new Date().toISOString();

  sheet.appendRow([
    idRekap, tanggalRekap, periode, d.id_shift || '', d.kasir || '',
    Number(lap.omzet_barang || 0), Number(lap.modal_barang_terjual || 0),
    Number(lap.laba_kotor_barang || 0), Number(lap.omzet_jasa_dana || 0),
    Number(lap.laba_jasa_bersih || 0), Number(lap.beban_tercatat || 0),
    Number(lap.alokasi_sewa || 0), Number(lap.total_kebutuhan || 0),
    Number(lap.laba_bersih || 0), Number(bh.bagian_pemilik || 0),
    Number(bh.pool_karyawan || 0), Number(bh.per_karyawan || 0), d.catatan || '',
  ]);

  return { ok: true, id_rekap: idRekap };
}

function simpanPengaturan(ss, d) {
  const sheet = ss.getSheetByName(TAB.PENGATURAN);
  const rows = sheet.getDataRange().getValues();
  const peta = {};
  for (let i = 1; i < rows.length; i++) {
    if (rows[i][0]) peta[String(rows[i][0]).trim()] = i + 1;
  }

  const entri = [];
  if (d.nama_toko !== undefined) entri.push(['nama_toko', String(d.nama_toko).trim()]);
  if (d.alamat_toko !== undefined) entri.push(['alamat_toko', String(d.alamat_toko).trim()]);
  if (d.footer_struk !== undefined) entri.push(['footer_struk', String(d.footer_struk).trim()]);
  if (d.sewa_bulanan !== undefined) entri.push(['sewa_bulanan', Number(d.sewa_bulanan || 0)]);
  if (d.persen_pemilik !== undefined) entri.push(['persen_pemilik', Number(d.persen_pemilik || 0)]);
  if (d.persen_karyawan !== undefined) entri.push(['persen_karyawan', Number(d.persen_karyawan || 0)]);
  if (d.jumlah_karyawan !== undefined) entri.push(['jumlah_karyawan', Math.max(1, Number(d.jumlah_karyawan || 1))]);
  if (d.mode_bagi_hasil !== undefined) entri.push(['mode_bagi_hasil', String(d.mode_bagi_hasil || 'BAGI_HASIL')]);

  entri.forEach(([kunci, nilai]) => {
    if (peta[kunci]) sheet.getRange(peta[kunci], 2).setValue(nilai);
    else sheet.appendRow([kunci, nilai]);
  });

  return { ok: true, pesan: 'Pengaturan diperbarui.' };
}

function prosesTransaksi(ss, d) {
  const sheetTrx = ss.getSheetByName(TAB.TRANSAKSI);
  const existing = sheetTrx.getDataRange().getValues();
  for (let i = 1; i < existing.length; i++) {
    if (String(existing[i][0]) === String(d.id_transaksi)) {
      return { ok: true, duplikat: true, pesan: 'Transaksi sudah tercatat.' };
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
    const satuan = it.satuan_dasar || 'Satuan';
    totalModal += modal * jumlah;

    sheetDetail.appendRow([d.id_transaksi, it.kode_barang, it.nama_barang, satuan, jumlah, modal, jual, jual * jumlah]);

    const baris = petaBaris[String(it.kode_barang)];
    if (baris) {
      const stokAwal = Number(sheetProduk.getRange(baris, 7).getValue() || 0);
      const stokAkhir = stokAwal - jumlah;
      sheetProduk.getRange(baris, 7).setValue(stokAkhir);
      sheetProduk.getRange(baris, 9).setValue(waktu);

      sheetLog.appendRow([
        'LOG-' + Date.now() + '-' + Math.floor(Math.random() * 1000),
        waktu, d.kasir || '', it.kode_barang, 'TERJUAL',
        -jumlah, stokAwal, stokAkhir, d.id_transaksi, 'Penjualan kasir',
      ]);
    }
  });

  const totalBayar = Number(d.total_bayar || 0);
  const labaKotor = totalBayar - totalModal;
  const status = String(d.metode_bayar || '').toUpperCase() === 'KASBON' ? 'KASBON' : 'SELESAI';

  sheetTrx.appendRow([
    d.id_transaksi, d.id_shift || '', waktu, d.kasir || '',
    Number(d.subtotal || 0), Number(d.diskon || 0), totalBayar,
    totalModal, labaKotor, Number(d.uang_diterima || 0),
    Number(d.kembalian || 0), d.metode_bayar || 'TUNAI', status,
  ]);

  return { ok: true, id_transaksi: d.id_transaksi, laba_kotor: labaKotor };
}

function simpanProduk(ss, d) {
  const sheet = ss.getSheetByName(TAB.PRODUK);
  const rows = sheet.getDataRange().getValues();
  const waktu = new Date().toISOString();
  const kategori = d.kategori || 'Umum';
  const satuan = d.satuan_dasar || 'Satuan';

  for (let i = 1; i < rows.length; i++) {
    if (String(rows[i][0]) === String(d.kode_barang)) {
      const baris = i + 1;
      sheet.getRange(baris, 2).setValue(d.nama_barang);
      sheet.getRange(baris, 3).setValue(kategori);
      sheet.getRange(baris, 4).setValue(satuan);
      sheet.getRange(baris, 5).setValue(Number(d.harga_modal || 0));
      sheet.getRange(baris, 6).setValue(Number(d.harga_jual || 0));
      sheet.getRange(baris, 7).setValue(Number(d.stok || 0));
      sheet.getRange(baris, 8).setValue(Number(d.batas_stok_menipis || 5));
      sheet.getRange(baris, 9).setValue(waktu);
      return { ok: true, aksi: 'diperbarui', kode_barang: d.kode_barang };
    }
  }

  sheet.appendRow([
    d.kode_barang, d.nama_barang, kategori, satuan,
    Number(d.harga_modal || 0), Number(d.harga_jual || 0),
    Number(d.stok || 0), Number(d.batas_stok_menipis || 5), waktu,
  ]);
  return { ok: true, aksi: 'ditambah', kode_barang: d.kode_barang };
}

function prosesMutasiStok(ss, d, jenisMutasi) {
  const sheetProduk = ss.getSheetByName(TAB.PRODUK);
  const rows = sheetProduk.getDataRange().getValues();
  const sheetLog = ss.getSheetByName(TAB.LOG_STOK);
  const waktu = new Date().toISOString();

  for (let i = 1; i < rows.length; i++) {
    if (String(rows[i][0]) === String(d.kode_barang)) {
      const stokAwal = Number(rows[i][6] || 0);
      const perubahan = Number(d.perubahan_stok || 0);
      const stokAkhir = stokAwal + perubahan;
      const baris = i + 1;

      sheetProduk.getRange(baris, 7).setValue(stokAkhir);
      if (d.harga_modal !== undefined && Number(d.harga_modal) > 0) sheetProduk.getRange(baris, 5).setValue(Number(d.harga_modal));
      if (d.harga_jual !== undefined && Number(d.harga_jual) > 0) sheetProduk.getRange(baris, 6).setValue(Number(d.harga_jual));
      sheetProduk.getRange(baris, 9).setValue(waktu);

      sheetLog.appendRow([
        'LOG-' + Date.now(), waktu, d.kasir || '', d.kode_barang,
        jenisMutasi, perubahan, stokAwal, stokAkhir, d.id_referensi || '', d.catatan || '',
      ]);
      return { ok: true, kode_barang: d.kode_barang, stok_akhir: stokAkhir };
    }
  }
  return { ok: false, error: 'Kode barang tidak ditemukan: ' + d.kode_barang };
}

function prosesKasDanDana(ss, d) {
  const sheet = ss.getSheetByName(TAB.KAS_DAN_DANA);
  const waktu = d.waktu || new Date().toISOString();
  const idMutasi = d.id_mutasi || 'KD-' + Date.now();

  sheet.appendRow([
    idMutasi, d.id_shift || '', waktu, d.kasir || '', d.jenis || 'TARIK_DANA',
    Number(d.nominal_utama || 0), Number(d.biaya_admin || 0),
    Number(d.potongan_provider || 0), d.kanal || 'DANA', d.catatan || '',
  ]);
  return { ok: true, id_mutasi: idMutasi };
}

function prosesBebanSewa(ss, d) {
  const sheet = ss.getSheetByName(TAB.BEBAN_SEWA);
  const tanggal = d.tanggal || new Date().toISOString().slice(0, 10);
  const idBeban = d.id_beban || 'EXP-' + Date.now();

  sheet.appendRow([
    idBeban, tanggal, d.kasir || '', d.kategori || 'OPERASIONAL',
    Number(d.nominal || 0), d.alokasi_bulanan ? 'YA' : 'TIDAK', d.catatan || '',
  ]);
  return { ok: true, id_beban: idBeban };
}

function prosesBukaShift(ss, d) {
  const sheet = ss.getSheetByName(TAB.SHIFT);
  const waktuBuka = d.waktu_buka || new Date().toISOString();
  sheet.appendRow([
    d.id_shift, d.kasir || '', waktuBuka, '', Number(d.kas_awal_laci || 0),
    Number(d.saldo_awal_dana || 0), 0, 0, 0, 0, 'BUKA', d.catatan || '',
  ]);
  return { ok: true, id_shift: d.id_shift };
}

function prosesTutupShift(ss, d) {
  const sheet = ss.getSheetByName(TAB.SHIFT);
  const rows = sheet.getDataRange().getValues();
  const waktuTutup = d.waktu_tutup || new Date().toISOString();

  for (let i = 1; i < rows.length; i++) {
    if (String(rows[i][0]) === String(d.id_shift)) {
      const baris = i + 1;
      const perkiraan = Number(d.perkiraan_kas_laci || 0);
      const aktual = Number(d.kas_aktual_laci || 0);
      const selisih = aktual - perkiraan;

      sheet.getRange(baris, 4).setValue(waktuTutup);
      sheet.getRange(baris, 7).setValue(perkiraan);
      sheet.getRange(baris, 8).setValue(aktual);
      sheet.getRange(baris, 9).setValue(selisih);
      sheet.getRange(baris, 10).setValue(Number(d.saldo_akhir_dana || 0));
      sheet.getRange(baris, 11).setValue('TUTUP');
      sheet.getRange(baris, 12).setValue(d.catatan || '');
      return { ok: true, id_shift: d.id_shift, selisih_kas: selisih };
    }
  }
  return { ok: false, error: 'ID Shift tidak ditemukan.' };
}

function hitungLaporan(ss, pengaturan, periode) {
  const sekarang = new Date();
  const batasHari = periode === 'bulanan' ? 30 : periode === 'mingguan' ? 7 : 1;
  const mulaiMs = sekarang.getTime() - batasHari * 24 * 60 * 60 * 1000;

  const trxRows = ss.getSheetByName(TAB.TRANSAKSI).getDataRange().getValues().slice(1);
  let omzetBarang = 0, totalModalBarang = 0, labaKotorBarang = 0;
  const perMetode = { TUNAI: 0, QRIS: 0, TRANSFER: 0, KASBON: 0 };

  trxRows.forEach((r) => {
    if (String(r[12]) === 'BATAL') return;
    const t = new Date(r[2]).getTime();
    if (!isNaN(t) && t >= mulaiMs) {
      const total = Number(r[6] || 0), modal = Number(r[7] || 0), laba = Number(r[8] || 0);
      const metode = String(r[11] || 'TUNAI').toUpperCase();
      omzetBarang += total;
      totalModalBarang += modal;
      labaKotorBarang += laba;
      perMetode[metode] = (perMetode[metode] || 0) + total;
    }
  });

  const kdRows = ss.getSheetByName(TAB.KAS_DAN_DANA).getDataRange().getValues().slice(1);
  let labaJasaBersih = 0, omzetJasaDana = 0;
  kdRows.forEach((r) => {
    const t = new Date(r[2]).getTime();
    if (!isNaN(t) && t >= mulaiMs) {
      const jenis = String(r[4] || '');
      if (jenis === 'TARIK_DANA' || jenis === 'SETOR_DANA' || jenis === 'TOKEN_LISTRIK' || jenis === 'PULSA') {
        omzetJasaDana += Number(r[5] || 0);
        labaJasaBersih += Number(r[6] || 0) - Number(r[7] || 0);
      }
    }
  });

  const expRows = ss.getSheetByName(TAB.BEBAN_SEWA).getDataRange().getValues().slice(1);
  let bebanTercatat = 0;
  expRows.forEach((r) => {
    const t = new Date(r[1]).getTime();
    if (!isNaN(t) && t >= mulaiMs && String(r[5]).toUpperCase() !== 'YA') bebanTercatat += Number(r[4] || 0);
  });

  const sewaBulanan = Number(pengaturan.sewa_bulanan || 0);
  const alokasiSewa = (sewaBulanan / 30) * batasHari;
  const totalKebutuhan = bebanTercatat + alokasiSewa;
  const labaBersih = labaKotorBarang + labaJasaBersih - totalKebutuhan;

  const persenPemilik = Number(pengaturan.persen_pemilik || 60);
  const persenKaryawan = Number(pengaturan.persen_karyawan || 40);
  const jumlahKaryawan = Math.max(1, Number(pengaturan.jumlah_karyawan || 2));
  const bagianPemilik = labaBersih * (persenPemilik / 100);
  const poolKaryawan = labaBersih * (persenKaryawan / 100);

  const prodRows = ss.getSheetByName(TAB.PRODUK).getDataRange().getValues().slice(1);
  const nilaiPersediaan = prodRows.reduce((sum, r) => sum + Number(r[4] || 0) * Number(r[6] || 0), 0);

  return {
    periode,
    omzet_barang: omzetBarang,
    omzet_jasa_dana: omzetJasaDana,
    total_hasil_penjualan: omzetBarang + omzetJasaDana,
    modal_barang_terjual: totalModalBarang,
    per_metode: perMetode,
    laba_kotor_barang: labaKotorBarang,
    laba_jasa_bersih: labaJasaBersih,
    beban_tercatat: bebanTercatat,
    alokasi_sewa: Math.round(alokasiSewa),
    total_kebutuhan: Math.round(totalKebutuhan),
    laba_bersih: Math.round(labaBersih),
    bagi_hasil: {
      mode: pengaturan.mode_bagi_hasil || 'BAGI_HASIL',
      bagian_pemilik: Math.round(bagianPemilik),
      pool_karyawan: Math.round(poolKaryawan),
      per_karyawan: Math.round(poolKaryawan / jumlahKaryawan),
    },
    nilai_persediaan: Math.round(nilaiPersediaan),
  };
}
