function getOrCreatePinjamInvSheet(ssTarget) {
  const ss = ssTarget || getLaporanSpreadsheet();
  let sheet = ss.getSheetByName(SHEET_PINJAM_INV);
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_PINJAM_INV);
    sheet.appendRow([
      'ID_Peminjaman', 'Timestamp', 'NIK_Peminjam', 'Nomor_KK', 'Nama_Peminjam',
      'Blok', 'No_Rumah', 'Nama_Barang', 'Jumlah_Pinjam', 'Tanggal_Mulai',
      'Tanggal_Selesai', 'Keperluan', 'Status_Peminjaman', 'Catatan_Admin', 'Petugas_Verifikator'
    ]);
    sheet.getRange(1, 1, 1, 15).setFontWeight('bold');
  }
  return sheet;
}

function simpanPeminjamanInventaris(pinjamData) {
  try {
    const cleanId = String(pinjamData.nik || '').trim();
    const cleanPIN = String(pinjamData.pin || '').trim();
    const pinRecord = getWargaByNikOrHpFromSecurity(cleanId);
    const adminCheck = verifikasiAdmin(cleanId, cleanPIN);

    const isWargaValid = (pinRecord.found && pinRecord.pin === cleanPIN);
    if (!isWargaValid && !adminCheck.valid) {
      return { success: false, message: 'Verifikasi NIK / No. HP & PIN gagal! Pastikan Anda sudah terdaftar.' };
    }

    const nikPeminjam = isWargaValid ? pinRecord.nik : adminCheck.nik;
    const noKKPeminjam = isWargaValid ? pinRecord.noKK : nikPeminjam;
    const namaPeminjam = isWargaValid ? pinRecord.nama : adminCheck.nama;
    const blokPeminjam = isWargaValid ? pinRecord.blok : 'PENGURUS';
    const rumahPeminjam = isWargaValid ? pinRecord.noRumah : '-';

    const sheetInv = getOrCreatePinjamInvSheet(getLaporanSpreadsheet());
    const now = new Date();
    const idPinjam = 'INV-' + Utilities.formatDate(now, "Asia/Jakarta", "yyyyMMddHHmmss");
    const ts = Utilities.formatDate(now, "Asia/Jakarta", "dd/MM/yyyy HH:mm:ss");

    simpanBarisByHeader(sheetInv, -1, {
      ID_Peminjaman: idPinjam, Timestamp: ts, NIK_Peminjam: "'" + nikPeminjam, Nomor_KK: "'" + noKKPeminjam,
      Nama_Peminjam: namaPeminjam, Blok: blokPeminjam, No_Rumah: rumahPeminjam ? "'" + rumahPeminjam : '-',
      Nama_Barang: pinjamData.barang || '', Jumlah_Pinjam: pinjamData.jumlah || '1',
      Tanggal_Mulai: "'" + (pinjamData.tglMulai || ''), Tanggal_Selesai: "'" + (pinjamData.tglSelesai || ''),
      Keperluan: pinjamData.keperluan || '', Status_Peminjaman: 'Menunggu Persetujuan',
      Catatan_Admin: '-', Petugas_Verifikator: '-'
    });

    catatLogPerubahan(nikPeminjam, namaPeminjam, isWargaValid ? 'Warga' : 'Pengurus', 'Ajukan Pinjam Inventaris', idPinjam, `${pinjamData.barang} (${pinjamData.jumlah} unit)`);
    return { success: true, message: `Pengajuan peminjaman inventaris (ID: ${idPinjam}) berhasil dikirim dan menunggu persetujuan Bidang Sarana!` };
  } catch (error) {
    return { success: false, message: 'Gagal mengajukan peminjaman: ' + error.toString() };
  }
}

function getRiwayatPeminjamanWarga(identitasInput, pinInput) {
  const cleanPIN = String(pinInput || '').trim();
  const pinRecord = getWargaByNikOrHpFromSecurity(identitasInput);
  const adminCheck = verifikasiAdmin(identitasInput, cleanPIN);
  const isWargaValid = (pinRecord.found && pinRecord.pin === cleanPIN);

  if (!isWargaValid && !adminCheck.valid) {
    return { success: false, message: 'NIK / No. HP tidak terdaftar atau PIN salah!' };
  }

  const nikCari = isWargaValid ? pinRecord.nik : adminCheck.nik;
  const sheetInv = getOrCreatePinjamInvSheet(getLaporanSpreadsheet());
  const list = bacaTabelByHeader(sheetInv)
    .filter(r => r['NIK_Peminjam'] === nikCari)
    .map(r => ({
      idPinjam: r['ID_Peminjaman'] || '', waktu: r['Timestamp'] || '',
      barang: r['Nama_Barang'] || '', jumlah: r['Jumlah_Pinjam'] || '1',
      tglMulai: r['Tanggal_Mulai'] || '', tglSelesai: r['Tanggal_Selesai'] || '',
      keperluan: r['Keperluan'] || '', status: r['Status_Peminjaman'] || 'Menunggu Persetujuan',
      catatan: r['Catatan_Admin'] || '-', petugas: r['Petugas_Verifikator'] || '-'
    })).reverse();

  return { success: true, list: list };
}

function verifikasiPeminjamanInventaris(authNik, authPin, idPinjam, statusBaru, catatanAdmin) {
  const auth = verifikasiAdmin(authNik, authPin);
  if (!auth.valid || !auth.canInventaris) {
    return { success: false, message: 'Akses ditolak! Hanya Pengurus Bidang Sarana / Super Admin yang berwenang.' };
  }

  const sheetInv = getOrCreatePinjamInvSheet(getLaporanSpreadsheet());
  const found = bacaTabelByHeader(sheetInv).find(r => r['ID_Peminjaman'] === String(idPinjam).trim());
  if (!found) return { success: false, message: 'ID Peminjaman tidak ditemukan.' };

  const statusLama = found['Status_Peminjaman'] || '';
  if (statusLama === 'Sudah Dikembalikan' || statusLama === 'Ditolak') {
    return { success: false, message: `Status peminjaman sudah terkunci ("${statusLama}").` };
  }

  const ts = Utilities.formatDate(new Date(), "Asia/Jakarta", "dd/MM/yyyy HH:mm:ss");
  const petugasStr = `${auth.nama} (${auth.role} • ${ts})`;
  simpanBarisByHeader(sheetInv, found._rowNum, {
    Status_Peminjaman: statusBaru,
    Catatan_Admin: catatanAdmin || '-',
    Petugas_Verifikator: petugasStr
  });

  catatLogPerubahan(auth.nik, auth.nama, `Pengurus (${auth.role})`, 'Verifikasi Pinjam Inventaris', idPinjam, `Status: ${statusBaru} • ${catatanAdmin}`);
  return { success: true, message: `Peminjaman ${idPinjam} berhasil diperbarui menjadi "${statusBaru}".` };
}
