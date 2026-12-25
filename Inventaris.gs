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

function verifikasiPeminjamanInventaris(idAdm, pinAdm, idPinjam, statusBaru, catatan) {
  try {
    const adminCheck = verifikasiAdmin(idAdm, pinAdm);
    if (!adminCheck.valid) {
      return { success: false, message: 'Verifikasi akun pengurus gagal! Cek NIK/No. HP & PIN Anda.' };
    }

    const perms = adminCheck.permissions || {};
    const roleLow = String(adminCheck.role || '').toLowerCase();
    const bolehInv = Boolean(perms.isSuper || perms.canInventaris || roleLow.includes('super') || roleLow.includes('sarana') || roleLow.includes('inventaris'));
    if (!bolehInv) {
      return { success: false, message: 'Akses ditolak. Khusus Bidang Sarana / Inventaris atau Super Admin.' };
    }

    const sheetInv = getOrCreatePinjamInvSheet(getLaporanSpreadsheet());
    const rows = bacaTabelByHeader(sheetInv);
    const targetId = String(idPinjam || '').trim().toUpperCase();
    const found = rows.find(r => String(r['ID_Peminjaman'] || '').trim().toUpperCase() === targetId);

    if (!found) {
      return { success: false, message: 'ID Peminjaman "' + targetId + '" tidak ditemukan.' };
    }

    const statusLama = String(found['Status_Peminjaman'] || '').trim();
    const namaBarang = String(found['Nama_Barang'] || '').trim();
    const jmlPinjam = Number(found['Jumlah_Pinjam']) || 1;
    const ts = Utilities.formatDate(new Date(), "Asia/Jakarta", "dd/MM/yyyy HH:mm:ss");
    const infoPetugas = `${adminCheck.nama} (${adminCheck.jabatan || adminCheck.role} • ${ts})`;
    const rowIndex = found._rowNum || found._rowNumber;

    simpanBarisByHeader(sheetInv, rowIndex, {
      Status_Peminjaman: statusBaru,
      Catatan_Admin: catatan || '-',
      Petugas_Verifikator: infoPetugas
    });

    // Sinkronisasi stok otomatis di MasterInventaris (Spreadsheet Master)
    const ssMaster = SpreadsheetApp.getActiveSpreadsheet();
    const shMasterInv = ssMaster.getSheetByName('MasterInventaris');
    if (shMasterInv && shMasterInv.getLastRow() >= 2 && namaBarang) {
      const invRows = bacaTabelByHeader(shMasterInv);
      const itemMaster = invRows.find(m => String(m['Nama_Barang'] || m['Barang'] || Object.values(m)[0] || '').trim().toLowerCase() === namaBarang.toLowerCase());
      const masterRowIndex = itemMaster ? (itemMaster._rowNum || itemMaster._rowNumber) : null;
      if (itemMaster && masterRowIndex) {
        let stokLama = Number(itemMaster['Stok'] !== undefined ? itemMaster['Stok'] : itemMaster['Jumlah']) || 0;
        let stokBaru = stokLama;
        if (statusLama === 'Menunggu Persetujuan' && statusBaru === 'Disetujui / Dipinjam') {
          stokBaru = Math.max(0, stokLama - jmlPinjam);
        } else if (statusLama === 'Disetujui / Dipinjam' && statusBaru === 'Sudah Dikembalikan') {
          stokBaru = stokLama + jmlPinjam;
        }
        if (stokBaru !== stokLama) {
          if (itemMaster['Stok'] !== undefined) simpanBarisByHeader(shMasterInv, masterRowIndex, { Stok: stokBaru });
          else if (itemMaster['Jumlah'] !== undefined) simpanBarisByHeader(shMasterInv, masterRowIndex, { Jumlah: stokBaru });
        }
      }
    }

    catatLogPerubahan(adminCheck.nik, adminCheck.nama, `Pengurus (${adminCheck.role})`, 'Verifikasi Pinjam Inventaris', targetId, `${statusBaru} • ${namaBarang} (${jmlPinjam} unit)`);
    return {
      success: true,
      message: `Status peminjaman ${targetId} berhasil diperbarui menjadi "${statusBaru}"!`
    };
  } catch (error) {
    return { success: false, message: 'Gagal memverifikasi peminjaman: ' + error.toString() };
  }
}
