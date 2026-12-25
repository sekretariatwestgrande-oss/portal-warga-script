function getOrCreateLaporanSheet(ssTarget) {
  const ss = ssTarget || getLaporanSpreadsheet();
  let sheet = ss.getSheetByName(SHEET_LAPORAN);
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_LAPORAN);
    sheet.appendRow([
      'ID_Laporan', 'Timestamp', 'NIK_Pelapor', 'Nomor_KK', 'Nama_Pelapor',
      'Blok', 'No_Rumah', 'Kategori', 'Isi_Laporan', 'Link_Foto',
      'Status_Laporan', 'Hasil_Tindak_Lanjut', 'Petugas_Penindak'
    ]);
    sheet.getRange(1, 1, 1, 13).setFontWeight('bold');
  }
  return sheet;
}

function simpanLaporanWarga(lapData) {
  try {
    const cleanId = String(lapData.nik || '').trim();
    const cleanPIN = String(lapData.pin || '').trim();
    const pinRecord = getWargaByNikOrHpFromSecurity(cleanId);
    const adminCheck = verifikasiAdmin(cleanId, cleanPIN);

    const isWargaValid = (pinRecord.found && pinRecord.pin === cleanPIN);
    if (!isWargaValid && !adminCheck.valid) {
      return { success: false, message: 'Verifikasi NIK / No. HP & PIN gagal! Pastikan Anda sudah terdaftar.' };
    }

    const nikPelapor = isWargaValid ? pinRecord.nik : adminCheck.nik;
    const noKKPelapor = isWargaValid ? pinRecord.noKK : nikPelapor;
    const namaPelapor = isWargaValid ? pinRecord.nama : adminCheck.nama;
    const blokPelapor = isWargaValid ? pinRecord.blok : 'PENGURUS';
    const rumahPelapor = isWargaValid ? pinRecord.noRumah : '-';

    const ssLap = getLaporanSpreadsheet();
    const sheetLap = getOrCreateLaporanSheet(ssLap);

    const now = new Date();
    const idLap = 'LAP-' + Utilities.formatDate(now, "Asia/Jakarta", "yyyyMMddHHmmss");
    const ts = Utilities.formatDate(now, "Asia/Jakarta", "dd/MM/yyyy HH:mm:ss");

    let fotoUrl = '';
    if (lapData.fileData && lapData.fileName) {
      const folder = DriveApp.getFolderById(getAppConfig().LAPORAN_FOLDER_ID);
      fotoUrl = uploadBase64File(folder, lapData.fileData, lapData.fileName, `${idLap}_${blokPelapor}-${rumahPelapor}`);
    }

    simpanBarisByHeader(sheetLap, -1, {
      ID_Laporan: idLap, Timestamp: ts, NIK_Pelapor: "'" + nikPelapor, Nomor_KK: "'" + noKKPelapor,
      Nama_Pelapor: namaPelapor, Blok: blokPelapor, No_Rumah: rumahPelapor ? "'" + rumahPelapor : '-',
      Kategori: lapData.kategori || 'Umum', Isi_Laporan: lapData.isiLaporan || '',
      Link_Foto: fotoUrl, Status_Laporan: 'Baru', Hasil_Tindak_Lanjut: '-', Petugas_Penindak: '-'
    });

    catatLogPerubahan(nikPelapor, namaPelapor, isWargaValid ? 'Warga' : 'Pengurus', 'Kirim Laporan Warga', idLap, `[${lapData.kategori}] ${lapData.isiLaporan}`);
    return { success: true, message: `Laporan Anda (ID: ${idLap}) berhasil dikirim dan akan segera ditindaklanjuti pengurus!` };
  } catch (error) {
    return { success: false, message: 'Gagal mengirim laporan: ' + error.toString() };
  }
}

function getRiwayatLaporanWarga(identitasInput, pinInput) {
  const cleanPIN = String(pinInput || '').trim();
  const pinRecord = getWargaByNikOrHpFromSecurity(identitasInput);
  const adminCheck = verifikasiAdmin(identitasInput, cleanPIN);
  const isWargaValid = (pinRecord.found && pinRecord.pin === cleanPIN);

  if (!isWargaValid && !adminCheck.valid) {
    return { success: false, message: 'NIK / No. HP tidak terdaftar atau PIN salah!' };
  }

  const nikCari = isWargaValid ? pinRecord.nik : adminCheck.nik;
  const sheetLap = getOrCreateLaporanSheet(getLaporanSpreadsheet());
  const list = bacaTabelByHeader(sheetLap)
    .filter(r => r['NIK_Pelapor'] === nikCari)
    .map(r => ({
      idLap: r['ID_Laporan'] || '', waktu: r['Timestamp'] || '', kategori: r['Kategori'] || '',
      isi: r['Isi_Laporan'] || '', linkFoto: r['Link_Foto'] || '',
      status: r['Status_Laporan'] || 'Baru', hasil: r['Hasil_Tindak_Lanjut'] || '-',
      petugas: r['Petugas_Penindak'] || '-'
    })).reverse();

  return { success: true, list: list };
}

function tindakLanjutLaporan(authNik, authPin, idLap, statusBaru, hasilTindakLanjut) {
  try {
    const auth = verifikasiAdmin(authNik, authPin);
    if (!auth.valid) return { success: false, message: 'Akses ditolak! Verifikasi pengurus gagal.' };

    const sheetLap = getOrCreateLaporanSheet(getLaporanSpreadsheet());
    const targetId = String(idLap || '').trim().toUpperCase();
    const found = bacaTabelByHeader(sheetLap).find(r => String(r['ID_Laporan'] || '').trim().toUpperCase() === targetId);
    if (!found) return { success: false, message: 'ID Laporan "' + targetId + '" tidak ditemukan.' };

    const masterLap = getMasterLaporanData();
    const kat = found['Kategori'] || '';
    const mKat = masterLap.find(m => m.jenis.toLowerCase() === kat.toLowerCase());
    const bidangKat = String(mKat ? mKat.bidangPenanggungJawab : 'ALL').trim().toUpperCase();
    const daftarBidangAdmin = String(auth.bidangLaporan || 'NONE').split(',').map(b => b.trim().toUpperCase()).filter(Boolean);
    const canHandle = auth.isSuper || daftarBidangAdmin.includes('ALL') || bidangKat === 'ALL' || daftarBidangAdmin.includes(bidangKat);

    if (!canHandle) {
      return { success: false, message: `Akses ditolak! Laporan kategori "${kat}" hanya dapat diproses oleh Bidang ${mKat ? mKat.bidangPenanggungJawab : 'terkait'} atau Super Admin.` };
    }

    const ts = Utilities.formatDate(new Date(), "Asia/Jakarta", "dd/MM/yyyy HH:mm:ss");
    const petugasStr = `${auth.nama} (${auth.role} • ${ts})`;
    const rowIndex = found._rowNum || found._rowNumber;

    simpanBarisByHeader(sheetLap, rowIndex, {
      Status_Laporan: statusBaru,
      Hasil_Tindak_Lanjut: hasilTindakLanjut || '-',
      Petugas_Penindak: petugasStr
    });

    catatLogPerubahan(auth.nik, auth.nama, `Pengurus (${auth.role})`, 'Tindak Lanjut Laporan', targetId, `Status: ${statusBaru} • ${hasilTindakLanjut}`);
    return { success: true, message: `Laporan ${targetId} berhasil diperbarui menjadi "${statusBaru}".` };
  } catch (error) {
    return { success: false, message: 'Gagal menindaklanjuti laporan: ' + error.toString() };
  }
}
