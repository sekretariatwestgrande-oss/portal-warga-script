function cocokFilterPeriode(tglStr, filterBulan, filterTahun) {
  if (!filterBulan && !filterTahun) return true;
  const bagianTgl = String(tglStr || '').split(' ').at(0).split('/');
  if (bagianTgl.length < 3) return false;
  const bulanData = bagianTgl.at(1).padStart(2, '0');
  const tahunData = bagianTgl.at(2).slice(0, 4);
  if (filterBulan && bulanData !== filterBulan) return false;
  if (filterTahun && tahunData !== filterTahun) return false;
  return true;
}

function exportRekapDashboard(authNik, authPin, jenisData, formatFile, filterObj) {
  const auth = verifikasiAdmin(authNik, authPin);
  if (!auth.valid) return { success: false, message: 'Sesi admin tidak valid! Akses ditolak.' };

  try {
    const cfg = getAppConfig();
    const fBlok = String((filterObj && filterObj.blok) || '').trim();
    const fBulan = String((filterObj && filterObj.bulan) || '').trim();
    const fTahun = String((filterObj && filterObj.tahun) || '').trim();

    const labelFilter = [
      fBlok ? `Blok_${fBlok}` : 'Semua_Blok',
      fBulan ? `Bln_${fBulan}` : '',
      fTahun ? `Thn_${fTahun}` : ''
    ].filter(Boolean).join('_');

    const waktuCetak = Utilities.formatDate(new Date(), "Asia/Jakarta", "yyyyMMdd_HHmm");
    const tglJudul = Utilities.formatDate(new Date(), "Asia/Jakarta", "dd/MM/yyyy HH:mm");
    const tempSS = SpreadsheetApp.create(`Temp_Export_${jenisData}_${waktuCetak}`);
    const tempSheet = tempSS.getSheets().at(0);
    let namaFileOutput = '';

    if (jenisData === 'warga') {
      namaFileOutput = `Rekap_Warga_${labelFilter}_${waktuCetak}.${formatFile}`;
      const ssWarga = SpreadsheetApp.openById(cfg.WARGA_SHEET_ID);
      const rowsKK = bacaTabelByHeader(ssWarga.getSheetByName(SHEET_KK));
      const rowsAnggota = bacaTabelByHeader(ssWarga.getSheetByName(SHEET_ANGGOTA));

      tempSheet.setName('Rekap_KK');
      tempSheet.appendRow([`REKAP DATA KK (${labelFilter.replace(/_/g, ' ')}) - Dicetak: ${tglJudul}`]);
      tempSheet.getRange(1, 1).setFontWeight('bold').setFontSize(12);
      tempSheet.appendRow(['No', 'Blok', 'No. Rumah', 'Nomor KK/KTP', 'Nama KK / Pemilik', 'Status Hunian', 'Jml Anggota', 'No. HP', 'Alamat Sesuai KK']);
      tempSheet.getRange(2, 1, 1, 9).setFontWeight('bold').setBackground('#d1e7dd');

      const kkLolosFilter = new Set();
      let noUrutKK = 0;
      rowsKK.forEach(r => {
        if (fBlok && r['Blok'] !== fBlok) return;
        if (!cocokFilterPeriode(r['Timestamp'], fBulan, fTahun)) return;

        noUrutKK++;
        const noKKClean = r['Nomor_KK'] || '';
        kkLolosFilter.add(noKKClean);
        const alamatStr = r['Alamat_Asal'] ? `${r['Alamat_Asal']} RT ${r['RT_Asal']}/RW ${r['RW_Asal']}, ${r['Kelurahan_Asal']}, ${r['Kecamatan_Asal']}, ${r['KabKota_Asal']}, ${r['Provinsi_Asal']}` : '-';
        tempSheet.appendRow([
          noUrutKK, r['Blok'], "'" + r['No_Rumah'], "'" + noKKClean,
          r['Nama_Kepala_Keluarga'], r['Status_Hunian'], r['Jumlah_Anggota'], "'" + r['No_HP'], alamatStr
        ]);
      });
      if (noUrutKK === 0) tempSheet.appendRow(['-', '-', '-', 'Tidak ada data KK sesuai filter']);
      tempSheet.autoResizeColumns(1, 9);

      const sheetAngTemp = tempSS.insertSheet('Rincian_Anggota');
      sheetAngTemp.appendRow([`DAFTAR ANGGOTA KELUARGA (${labelFilter.replace(/_/g, ' ')}) - Dicetak: ${tglJudul}`]);
      sheetAngTemp.getRange(1, 1).setFontWeight('bold').setFontSize(12);
      sheetAngTemp.appendRow(['No', 'Blok', 'No. Rumah', 'Nomor KK', 'NIK', 'Nama Lengkap', 'Jenis Kelamin', 'Tempat, Tgl Lahir', 'Hubungan', 'Pekerjaan', 'No. HP']);
      sheetAngTemp.getRange(2, 1, 1, 11).setFontWeight('bold').setBackground('#cfe2ff');

      let noUrutAng = 0;
      rowsAnggota.forEach(a => {
        const kkAng = a['Nomor_KK_Utama'] || '';
        if (fBlok && a['Blok'] !== fBlok) return;
        if ((fBulan || fTahun) && !kkLolosFilter.has(kkAng)) return;

        noUrutAng++;
        sheetAngTemp.appendRow([
          noUrutAng, a['Blok'], "'" + a['No_Rumah'], "'" + kkAng,
          "'" + a['NIK'], a['Nama_Lengkap'], a['Jenis_Kelamin'], `${a['Tempat_Lahir']}, ${a['Tanggal_Lahir']}`,
          a['Hubungan'], a['Pekerjaan'], "'" + (a['No_HP_Anggota'] || '-')
        ]);
      });
      if (noUrutAng === 0) sheetAngTemp.appendRow(['-', '-', '-', 'Tidak ada data anggota sesuai filter']);
      sheetAngTemp.autoResizeColumns(1, 11);

    } else if (jenisData === 'ipl') {
      namaFileOutput = `Laporan_IPL_${labelFilter}_${waktuCetak}.${formatFile}`;
      const rowsIpl = bacaTabelByHeader(getOrCreateIplSheet());

      tempSheet.setName('Laporan_IPL');
      tempSheet.appendRow([`REKAP PEMBAYARAN IPL (${labelFilter.replace(/_/g, ' ')}) - Dicetak: ${tglJudul}`]);
      tempSheet.getRange(1, 1).setFontWeight('bold').setFontSize(12);
      tempSheet.appendRow(['No', 'ID Transaksi', 'Blok', 'No. Rumah', 'Nama Pengirim', 'No. WA', 'Tgl Transfer', 'Periode IPL', 'Metode', 'Nominal (Rp)', 'Keterangan', 'Status', 'Verifikator']);
      tempSheet.getRange(2, 1, 1, 13).setFontWeight('bold').setBackground('#d1e7dd');

      let noUrutIpl = 0;
      rowsIpl.forEach(x => {
        if (fBlok && x['Blok'] !== fBlok) return;
        if (!cocokFilterPeriode(x['Tgl_Transfer'], fBulan, fTahun)) return;

        noUrutIpl++;
        tempSheet.appendRow([
          noUrutIpl, x['ID_Transaksi'], x['Blok'], "'" + x['No_Rumah'],
          x['Nama_Pengirim'], "'" + x['No_WA'], x['Tgl_Transfer'], "'" + x['Periode_IPL'],
          x['Metode_Bayar'], Number(x['Nominal_Transfer']) || 0, x['Keterangan'], x['Status_Verifikasi'], x['Verifikator']
        ]);
      });
      if (noUrutIpl === 0) tempSheet.appendRow(['-', '-', 'Tidak ada transaksi IPL sesuai filter']);
      tempSheet.autoResizeColumns(1, 13);
    }

    SpreadsheetApp.flush();

    const ssId = tempSS.getId();
    const exportUrl = formatFile === 'pdf'
      ? `https://google.com{ssId}/export?format=pdf&size=A4&portrait=false&fitw=true&gridlines=true`
      : `https://google.com{ssId}/export?format=xlsx`;

    const response = UrlFetchApp.fetch(exportUrl, {
      headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() }
    });
    const blob = response.getBlob().setName(namaFileOutput);
    const base64Data = Utilities.base64Encode(blob.getBytes());
    const mimeType = formatFile === 'pdf'
      ? 'application/pdf'
      : 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';

    DriveApp.getFileById(ssId).setTrashed(true);

    return { success: true, fileName: namaFileOutput, mimeType: mimeType, base64: base64Data };
  } catch (error) {
    return { success: false, message: 'Gagal mengekspor data: ' + error.toString() };
  }
}
