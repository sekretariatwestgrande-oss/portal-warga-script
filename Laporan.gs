function getOrCreateLaporanSheet() {
  const cfg = getAppConfig();
  const ssLap = SpreadsheetApp.openById(cfg.LAPORAN_SHEET_ID);
  let sheetLap = ssLap.getSheetByName(SHEET_LAPORAN);
  if (!sheetLap) {
    sheetLap = ssLap.insertSheet(SHEET_LAPORAN);
    sheetLap.appendRow([
      'ID_Laporan', 'Timestamp', 'NIK_Pelapor', 'Blok', 'No_Rumah', 'Nama_Pelapor',
      'Kategori', 'Isi_Laporan', 'Link_Foto', 'Status_Tindak_Lanjut', 'Hasil_Tindak_Lanjut', 'Petugas_Penanggung_Jawab'
    ]);
    sheetLap.getRange(1, 1, 1, 12).setFontWeight('bold');
  }
  return sheetLap;
}

function simpanLaporanWarga(lapData) {
  try {
    const cleanPIN = String(lapData.pin || '').trim();
    const pinRecord = getWargaByNikOrHpFromSecurity(lapData.nik);
    if (!pinRecord.found || pinRecord.pin !== cleanPIN) return { success: false, message: 'NIK / No. HP belum terdaftar atau PIN Keamanan salah!' };

    const ssWarga = getWargaSpreadsheet();
    const foundAng = bacaTabelByHeader(ssWarga.getSheetByName(SHEET_ANGGOTA)).find(a => a['NIK'] === pinRecord.nik);
    let blokPelapor = foundAng ? foundAng['Blok'] : '-';
    let noRumahPelapor = foundAng ? foundAng['No_Rumah'] : '-';
    let namaPelapor = (foundAng && foundAng['Nama_Lengkap']) ? foundAng['Nama_Lengkap'] : (pinRecord.nama || 'Warga');
    const targetKK = (foundAng && foundAng['Nomor_KK_Utama']) ? foundAng['Nomor_KK_Utama'] : pinRecord.noKK;

    if (blokPelapor === '-' && targetKK) {
      const foundKK = bacaTabelByHeader(ssWarga.getSheetByName(SHEET_KK)).find(k => k['Nomor_KK'] === targetKK);
      if (foundKK) { blokPelapor = foundKK['Blok']; noRumahPelapor = foundKK['No_Rumah']; }
    }

    const cfg = getAppConfig();
    const sheetLap = getOrCreateLaporanSheet();
    let fotoUrl = '';
    if (lapData.fileData && lapData.fileName) {
      const folderLap = DriveApp.getFolderById(cfg.LAPORAN_FOLDER_ID);
      fotoUrl = uploadBase64File(folderLap, lapData.fileData, lapData.fileName, `LAP_${lapData.kategori}_${blokPelapor}-${noRumahPelapor}_${namaPelapor}`);
    }

    const now = new Date();
    const timestamp = Utilities.formatDate(now, "Asia/Jakarta", "dd/MM/yyyy HH:mm:ss");
    const idLap = 'LAP-' + Utilities.formatDate(now, "Asia/Jakarta", "yyyyMMddHHmmss");

    simpanBarisByHeader(sheetLap, -1, {
      ID_Laporan: idLap, Timestamp: timestamp, NIK_Pelapor: "'" + pinRecord.nik,
      Blok: blokPelapor, No_Rumah: "'" + noRumahPelapor, Nama_Pelapor: namaPelapor,
      Kategori: lapData.kategori, Isi_Laporan: lapData.isiLaporan, Link_Foto: fotoUrl,
      Status_Tindak_Lanjut: 'Menunggu Tindak Lanjut', Hasil_Tindak_Lanjut: '-', Petugas_Penanggung_Jawab: '-'
    });
    return { success: true, message: `Laporan atas nama ${namaPelapor} (${blokPelapor}-${noRumahPelapor}) berhasil dikirim dengan ID: ${idLap}.` };
  } catch (error) {
    return { success: false, message: 'Gagal mengirim laporan: ' + error.toString() };
  }
}

function getRiwayatLaporanWarga(identitasInput, pinInput) {
  const cleanPIN = String(pinInput || '').trim();
  const pinRecord = getWargaByNikOrHpFromSecurity(identitasInput);
  if (!pinRecord.found || pinRecord.pin !== cleanPIN) return { success: false, message: 'NIK / No. HP tidak ditemukan atau PIN salah!' };

  const rows = bacaTabelByHeader(getOrCreateLaporanSheet()).filter(r => r['NIK_Pelapor'] === pinRecord.nik);
  const list = rows.reverse().map(r => ({
    idLap: r['ID_Laporan'], waktu: r['Timestamp'], blok: r['Blok'], noRumah: r['No_Rumah'],
    kategori: r['Kategori'], isi: r['Isi_Laporan'], linkFoto: r['Link_Foto'],
    status: r['Status_Tindak_Lanjut'] || 'Menunggu Tindak Lanjut',
    hasil: r['Hasil_Tindak_Lanjut'] || '-', petugas: r['Petugas_Penanggung_Jawab'] || '-'
  }));
  return { success: true, namaWarga: pinRecord.nama, list: list };
}

function updateTindakLanjutLaporan(authNik, authPin, idLap, statusBaru, hasilTindakLanjut) {
  const auth = verifikasiAdmin(authNik, authPin);
  if (!auth.valid) return { success: false, message: 'Sesi pengurus tidak valid! Akses ditolak.' };

  try {
    const mapRole = {};
    getMasterLaporanData().forEach(m => { mapRole[m.jenis.toLowerCase()] = m.allowedRoles; });

    const sheetLap = getOrCreateLaporanSheet();
    const targetRow = bacaTabelByHeader(sheetLap).find(r => r['ID_Laporan'] === String(idLap).trim());
    if (!targetRow) return { success: false, message: 'ID Laporan tidak ditemukan.' };

    if (targetRow['Status_Tindak_Lanjut'] === 'Selesai') {
      return { success: false, message: 'Laporan ini sudah berstatus Selesai dan dikunci secara permanen.' };
    }

    const kategori = targetRow['Kategori'] || '';
    const allowedRoles = mapRole[kategori.toLowerCase()] || ['Super Admin'];
    if (!auth.isSuper && !allowedRoles.includes(auth.role)) {
      return { success: false, message: `Akses ditolak! Kategori "${kategori}" hanya ditindaklanjuti oleh: ${allowedRoles.join(', ')}.` };
    }

    const waktuUpdate = Utilities.formatDate(new Date(), "Asia/Jakarta", "dd/MM/yyyy HH:mm");
    simpanBarisByHeader(sheetLap, targetRow._rowNum, {
      Status_Tindak_Lanjut: statusBaru,
      Hasil_Tindak_Lanjut: hasilTindakLanjut || '-',
      Petugas_Penanggung_Jawab: `${auth.nama} (${auth.role} • ${waktuUpdate})`
    });
    return { success: true, message: `Laporan ${idLap} berhasil diperbarui (${statusBaru})!` };
  } catch (error) {
    return { success: false, message: 'Gagal memperbarui tindak lanjut: ' + error.toString() };
  }
}
