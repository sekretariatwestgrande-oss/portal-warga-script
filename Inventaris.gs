function getOrCreateMasterInventaris() {
  const ssPortal = getPortalSpreadsheet();
  let sheetInv = ssPortal.getSheetByName(SHEET_MASTER_INV);
  if (!sheetInv) {
    sheetInv = ssPortal.insertSheet(SHEET_MASTER_INV);
    sheetInv.appendRow(['Kode_Barang', 'Nama_Barang', 'Stok_Total', 'Keterangan']);
    sheetInv.getRange(1, 1, 1, 4).setFontWeight('bold');
    const def = [
      ['INV-01', 'Tenda Terop (4x6m)', 4, 'Lengkap dengan rangka & terpal'],
      ['INV-02', 'Kursi Lipat Plastik', 50, 'Warna biru/merah'],
      ['INV-03', 'Meja Lipat Panjang', 6, 'Ukuran 120x60cm'],
      ['INV-04', 'Sound System Portable + Mic', 2, 'Lengkap 2 mic wireless & charger']
    ];
    sheetInv.getRange(2, 1, def.length, 4).setValues(def);
  }
  return sheetInv;
}

function getOrCreatePeminjamanSheet() {
  const cfg = getAppConfig();
  const ssLap = SpreadsheetApp.openById(cfg.LAPORAN_SHEET_ID);
  let sheetPinjam = ssLap.getSheetByName(SHEET_PINJAM_INV);
  if (!sheetPinjam) {
    sheetPinjam = ssLap.insertSheet(SHEET_PINJAM_INV);
    sheetPinjam.appendRow([
      'ID_Pinjam', 'Timestamp', 'NIK_Peminjam', 'Blok', 'No_Rumah', 'Nama_Peminjam',
      'Barang_Dipinjam', 'Jumlah', 'Tgl_Mulai', 'Tgl_Selesai', 'Keperluan',
      'Status_Pinjam', 'Petugas_Verifikasi', 'Catatan_Petugas'
    ]);
    sheetPinjam.getRange(1, 1, 1, 14).setFontWeight('bold');
  }
  return sheetPinjam;
}

function getMasterInventarisData() {
  return bacaTabelByHeader(getOrCreateMasterInventaris())
    .filter(r => r['Kode_Barang'] && r['Nama_Barang'])
    .map(r => ({ kode: r['Kode_Barang'], nama: r['Nama_Barang'], stok: Number(r['Stok_Total']) || 0, ket: r['Keterangan'] || '' }));
}

function simpanPeminjamanInventaris(pinjamData) {
  try {
    const cleanPIN = String(pinjamData.pin || '').trim();
    const jumlah = Number(pinjamData.jumlah) || 0;
    if (!/^\d{6}$/.test(cleanPIN)) return { success: false, message: 'PIN Warga wajib 6 digit angka.' };
    if (!pinjamData.barang || jumlah <= 0) return { success: false, message: 'Pilih barang dan jumlah unit valid.' };

    const pinRecord = getWargaByNikOrHpFromSecurity(pinjamData.nik);
    if (!pinRecord.found || pinRecord.pin !== cleanPIN) return { success: false, message: 'NIK / No. HP belum terdaftar atau PIN Keamanan salah!' };

    const ssWarga = getWargaSpreadsheet();
    const foundAng = bacaTabelByHeader(ssWarga.getSheetByName(SHEET_ANGGOTA)).find(a => a['NIK'] === pinRecord.nik);
    let blokWarga = foundAng ? foundAng['Blok'] : '-';
    let noRumahWarga = foundAng ? foundAng['No_Rumah'] : '-';
    let namaWarga = (foundAng && foundAng['Nama_Lengkap']) ? foundAng['Nama_Lengkap'] : (pinRecord.nama || 'Warga');
    const targetKK = (foundAng && foundAng['Nomor_KK_Utama']) ? foundAng['Nomor_KK_Utama'] : pinRecord.noKK;

    if (blokWarga === '-' && targetKK) {
      const foundKK = bacaTabelByHeader(ssWarga.getSheetByName(SHEET_KK)).find(k => k['Nomor_KK'] === targetKK);
      if (foundKK) { blokWarga = foundKK['Blok']; noRumahWarga = foundKK['No_Rumah']; }
    }

    const now = new Date();
    const timestamp = Utilities.formatDate(now, "Asia/Jakarta", "dd/MM/yyyy HH:mm:ss");
    const idPinjam = 'INV-' + Utilities.formatDate(now, "Asia/Jakarta", "yyyyMMddHHmmss");

    simpanBarisByHeader(getOrCreatePeminjamanSheet(), -1, {
      ID_Pinjam: idPinjam, Timestamp: timestamp, NIK_Peminjam: "'" + pinRecord.nik,
      Blok: blokWarga, No_Rumah: "'" + noRumahWarga, Nama_Peminjam: namaWarga,
      Barang_Dipinjam: pinjamData.barang, Jumlah: jumlah,
      Tgl_Mulai: "'" + String(pinjamData.tglMulai).trim(), Tgl_Selesai: "'" + String(pinjamData.tglSelesai).trim(),
      Keperluan: String(pinjamData.keperluan || '-').trim(), Status_Pinjam: 'Menunggu Persetujuan',
      Petugas_Verifikasi: '-', Catatan_Petugas: '-'
    });

    return { success: true, message: `Pengajuan pinjam ${pinjamData.barang} (${jumlah} unit) atas nama ${namaWarga} (${blokWarga}-${noRumahWarga}) berhasil dikirim! (ID: ${idPinjam}).` };
  } catch (error) {
    return { success: false, message: 'Gagal mengajukan peminjaman: ' + error.toString() };
  }
}

function getRiwayatPeminjamanWarga(identitasInput, pinInput) {
  const cleanPIN = String(pinInput || '').trim();
  const pinRecord = getWargaByNikOrHpFromSecurity(identitasInput);
  if (!pinRecord.found || pinRecord.pin !== cleanPIN) return { success: false, message: 'NIK / No. HP tidak ditemukan atau PIN salah!' };

  const rows = bacaTabelByHeader(getOrCreatePeminjamanSheet()).filter(r => r['NIK_Peminjam'] === pinRecord.nik);
  const list = rows.reverse().map(r => ({
    idPinjam: r['ID_Pinjam'], waktu: r['Timestamp'], barang: r['Barang_Dipinjam'],
    jumlah: r['Jumlah'] || '0', tglMulai: r['Tgl_Mulai'], tglSelesai: r['Tgl_Selesai'],
    keperluan: r['Keperluan'] || '-', status: r['Status_Pinjam'] || 'Menunggu Persetujuan',
    petugas: r['Petugas_Verifikasi'] || '-', catatan: r['Catatan_Petugas'] || '-'
  }));
  return { success: true, namaWarga: pinRecord.nama, list: list };
}

function updateStatusPeminjaman(authNik, authPin, idPinjam, statusBaru, catatanPetugas) {
  const auth = verifikasiAdmin(authNik, authPin);
  if (!auth.valid || !auth.canInventaris) return { success: false, message: 'Akses ditolak! Hanya role Inventaris atau Super Admin yang berhak memproses peminjaman.' };

  try {
    const sheetPinjam = getOrCreatePeminjamanSheet();
    const targetRow = bacaTabelByHeader(sheetPinjam).find(r => r['ID_Pinjam'] === String(idPinjam).trim());
    if (!targetRow) return { success: false, message: 'ID Peminjaman tidak ditemukan.' };

    const statusSaatIni = targetRow['Status_Pinjam'] || '';
    if (statusSaatIni === 'Sudah Dikembalikan' || statusSaatIni === 'Ditolak') {
      return { success: false, message: `Peminjaman ini sudah berstatus "${statusSaatIni}" dan terkunci.` };
    }

    const waktuUpdate = Utilities.formatDate(new Date(), "Asia/Jakarta", "dd/MM/yyyy HH:mm");
    simpanBarisByHeader(sheetPinjam, targetRow._rowNum, {
      Status_Pinjam: statusBaru,
      Petugas_Verifikasi: `${auth.nama} (${auth.role} • ${waktuUpdate})`,
      Catatan_Petugas: catatanPetugas || '-'
    });
    return { success: true, message: `Status peminjaman ${idPinjam} diperbarui menjadi: ${statusBaru}` };
  } catch (error) {
    return { success: false, message: 'Gagal memperbarui status peminjaman: ' + error.toString() };
  }
}
