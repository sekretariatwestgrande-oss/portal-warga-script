function getOrCreateIplSheet() {
  const cfg = getAppConfig();
  const ssIpl = SpreadsheetApp.openById(cfg.IPL_SHEET_ID);
  let sheetIpl = ssIpl.getSheetByName(SHEET_IPL);
  if (!sheetIpl) {
    sheetIpl = ssIpl.insertSheet(SHEET_IPL);
    sheetIpl.appendRow([
      'ID_Transaksi', 'Timestamp', 'NIK_Warga', 'Blok', 'No_Rumah', 'Nama_Pengirim',
      'No_WA', 'Tgl_Transfer', 'Jam_Transfer', 'Periode_IPL', 'Metode_Bayar',
      'Nominal_Transfer', 'Keterangan', 'Link_Bukti', 'Status_Verifikasi', 'Verifikator'
    ]);
    sheetIpl.getRange(1, 1, 1, 16).setFontWeight('bold');
  }
  return sheetIpl;
}

function getNextPeriodeIPL(blok, noRumah) {
  const now = new Date();
  let defaultBulan = String(now.getMonth() + 1).padStart(2, '0');
  let defaultTahun = String(now.getFullYear());
  const cleanBlok = String(blok || '').trim();
  const cleanRumah = String(noRumah || '').trim().padStart(2, '0');
  if (!cleanBlok || !cleanRumah) return { bulan: defaultBulan, tahun: defaultTahun, info: 'Periode bulan berjalan' };

  try {
    const rows = bacaTabelByHeader(getOrCreateIplSheet());
    let maxPeriodeNum = 0;
    rows.forEach(r => {
      const rBlok = r['Blok'] || '';
      const rRumah = String(r['No_Rumah'] || '').padStart(2, '0');
      const rPeriode = r['Periode_IPL'] || '';
      const rStatus = r['Status_Verifikasi'] || '';
      if (rBlok === cleanBlok && rRumah === cleanRumah && rStatus !== 'Ditolak' && /^\d{2}\/\d{4}$/.test(rPeriode)) {
        const parts = rPeriode.split('/');
        const pNum = (Number(parts.at(1)) * 100) + Number(parts.at(0));
        if (pNum > maxPeriodeNum) maxPeriodeNum = pNum;
      }
    });
    if (maxPeriodeNum > 0) {
      let lastThn = Math.floor(maxPeriodeNum / 100);
      let nextBln = (maxPeriodeNum % 100) + 1;
      let nextThn = lastThn;
      if (nextBln > 12) { nextBln = 1; nextThn++; }
      return {
        bulan: String(nextBln).padStart(2, '0'), tahun: String(nextThn),
        info: `Otomatis lanjutan setelah periode ${String(maxPeriodeNum % 100).padStart(2, '0')}/${lastThn}`
      };
    }
  } catch (e) {}
  return { bulan: defaultBulan, tahun: defaultTahun, info: 'Belum ada riwayat sebelumnya (default bulan ini)' };
}

function simpanPembayaranIPL(iplData) {
  try {
    const cleanPIN = String(iplData.pin || '').trim();
    const cleanNominal = Number(String(iplData.nominal || '0').replace(/\D/g, '')) || 0;
    const periodeBulan = String(iplData.periodeBulan || '').trim().padStart(2, '0');
    const periodeTahun = String(iplData.periodeTahun || '').trim();

    if (!/^\d{6}$/.test(cleanPIN)) return { success: false, message: 'PIN Warga wajib 6 digit angka.' };
    if (!/^\d{2}$/.test(periodeBulan) || !/^\d{4}$/.test(periodeTahun)) return { success: false, message: 'Periode Bulan & Tahun wajib dipilih.' };
    if (cleanNominal <= 0) return { success: false, message: 'Nominal transfer wajib diisi lebih dari 0.' };

    const pinRecord = getWargaByNikOrHpFromSecurity(iplData.nik);
    if (!pinRecord.found || pinRecord.pin !== cleanPIN) return { success: false, message: 'NIK / No. HP belum terdaftar atau PIN Keamanan salah!' };
    if (!iplData.fileData || !iplData.fileName) return { success: false, message: 'Bukti transfer wajib diunggah.' };

    const cfg = getAppConfig();
    const sheetIpl = getOrCreateIplSheet();
    const folderIpl = DriveApp.getFolderById(cfg.IPL_FOLDER_ID);
    const now = new Date();
    const timestamp = Utilities.formatDate(now, "Asia/Jakarta", "dd/MM/yyyy HH:mm:ss");
    const idTrx = 'IPL-' + Utilities.formatDate(now, "Asia/Jakarta", "yyyyMMddHHmmss");
    const periodeStr = `${periodeBulan}/${periodeTahun}`;
    const buktiUrl = uploadBase64File(folderIpl, iplData.fileData, iplData.fileName, `IPL_${iplData.blok}-${iplData.noRumah}_${periodeBulan}-${periodeTahun}_${iplData.nama}`);

    simpanBarisByHeader(sheetIpl, -1, {
      ID_Transaksi: idTrx, Timestamp: timestamp, NIK_Warga: "'" + pinRecord.nik,
      Blok: iplData.blok, No_Rumah: "'" + String(iplData.noRumah).trim(), Nama_Pengirim: iplData.nama,
      No_WA: "'" + normalisasiNoHP(iplData.noWa), Tgl_Transfer: "'" + String(iplData.tglTransfer).trim(),
      Jam_Transfer: "'" + String(iplData.jamTransfer).trim(), Periode_IPL: "'" + periodeStr,
      Metode_Bayar: iplData.metode, Nominal_Transfer: cleanNominal, Keterangan: String(iplData.keterangan || '-').trim(),
      Link_Bukti: buktiUrl, Status_Verifikasi: 'Menunggu Verifikasi', Verifikator: '-'
    });
    return { success: true, message: `Konfirmasi IPL periode ${periodeStr} sebesar Rp ${cleanNominal.toLocaleString('id-ID')} berhasil dikirim! (ID: ${idTrx}).` };
  } catch (error) {
    return { success: false, message: 'Gagal menyimpan pembayaran IPL: ' + error.toString() };
  }
}

function getRiwayatIPLWarga(identitasInput, pinInput) {
  const cleanPIN = String(pinInput || '').trim();
  const pinRecord = getWargaByNikOrHpFromSecurity(identitasInput);
  if (!pinRecord.found || pinRecord.pin !== cleanPIN) return { success: false, message: 'NIK / No. HP tidak ditemukan atau PIN salah!' };

  const rows = bacaTabelByHeader(getOrCreateIplSheet()).filter(r => r['NIK_Warga'] === pinRecord.nik);
  const list = rows.reverse().map(r => ({
    idTrx: r['ID_Transaksi'], blok: r['Blok'], noRumah: r['No_Rumah'], nama: r['Nama_Pengirim'],
    tglTransfer: r['Tgl_Transfer'], jamTransfer: r['Jam_Transfer'], periode: r['Periode_IPL'] || '-',
    metode: r['Metode_Bayar'], nominal: r['Nominal_Transfer'] || '0', keterangan: r['Keterangan'] || '-',
    linkBukti: r['Link_Bukti'], status: r['Status_Verifikasi'] || 'Menunggu Verifikasi', verifikator: r['Verifikator'] || '-'
  }));
  return { success: true, namaWarga: pinRecord.nama, list: list };
}

function verifikasiStatusIPL(authNik, authPin, idTrx, statusBaru, periodeKoreksi) {
  const auth = verifikasiAdmin(authNik, authPin);
  if (!auth.valid || !auth.canIpl) return { success: false, message: 'Akses ditolak! Hanya Bendahara atau Super Admin yang dapat memverifikasi IPL.' };
  try {
    const sheetIpl = getOrCreateIplSheet();
    const targetRow = bacaTabelByHeader(sheetIpl).find(r => r['ID_Transaksi'] === String(idTrx).trim());
    if (!targetRow) return { success: false, message: 'ID Transaksi IPL tidak ditemukan.' };

    const waktuVerif = Utilities.formatDate(new Date(), "Asia/Jakarta", "dd/MM/yyyy HH:mm");
    const periodeLama = targetRow['Periode_IPL'] || '';
    let periodeFinal = periodeLama, catatanKoreksi = '';

    if (periodeKoreksi && /^\d{2}\/\d{4}$/.test(String(periodeKoreksi).trim())) {
      const pBaru = String(periodeKoreksi).trim();
      if (pBaru !== periodeLama) {
        periodeFinal = pBaru;
        catatanKoreksi = ` [Periode dikoreksi dari ${periodeLama} -> ${periodeFinal}]`;
      }
    }

    simpanBarisByHeader(sheetIpl, targetRow._rowNum, {
      Periode_IPL: "'" + periodeFinal,
      Status_Verifikasi: statusBaru,
      Verifikator: `${auth.nama} (${auth.role} • ${waktuVerif})${catatanKoreksi}`
    });
    return { success: true, message: `Transaksi ${idTrx} diperbarui menjadi "${statusBaru}" (Periode: ${periodeFinal})!` };
  } catch (error) {
    return { success: false, message: 'Gagal memperbarui status IPL: ' + error.toString() };
  }
}
