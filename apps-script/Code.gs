function simpanPengaturan(ss, d) {
  const sheet = ss.getSheetByName(TAB.PENGATURAN);
  const rows = sheet.getDataRange().getValues();
  const peta = {};
  for (let i = 1; i < rows.length; i++) {
    if (rows[i][0]) peta[String(rows[i][0])] = i + 1;
  }

  const entri = [
    ['sewa_bulanan', Number(d.sewa_bulanan || 0)],
    ['persen_pemilik', Number(d.persen_pemilik || 0)],
    ['persen_karyawan', Number(d.persen_karyawan || 0)],
    ['jumlah_karyawan', Math.max(1, Number(d.jumlah_karyawan || 1))],
    ['mode_bagi_hasil', String(d.mode_bagi_hasil || 'BAGI_HASIL')],
  ];

  entri.forEach(([kunci, nilai]) => {
    if (peta[kunci]) {
      sheet.getRange(peta[kunci], 2).setValue(nilai);
    } else {
      sheet.appendRow([kunci, nilai]);
    }
  });

  return { ok: true };
}
