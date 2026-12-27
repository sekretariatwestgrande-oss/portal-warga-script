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

function parseTanggalInv_(tglStr) {
  const m = String(tglStr || '').replace(/^'/, '').trim().match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/);
  if (!m) return null;
  const dd = parseInt(m[1], 10);
  const mm = parseInt(m[2], 10) - 1;
  const yyyy = parseInt(m[3], 10);
  const dt = new Date(yyyy, mm, dd, 0, 0, 0, 0);
  if (dt.getFullYear() !== yyyy || dt.getMonth() !== mm || dt.getDate() !== dd) return null;
  return dt;
}

function hitungSisaStokInventarisPadaTanggal_(namaBarang, tglMulaiObj, tglSelesaiObj, excludeIdPinjam) {
  const ssMaster = getMasterSpreadsheet();
  const shMasterInv = ssMaster.getSheetByName('MasterInventaris');
  if (!shMasterInv || shMasterInv.getLastRow() < 2) {
    return { valid: false, message: 'Data MasterInventaris belum tersedia.' };
  }

  ensureKolomMasterInventaris_(shMasterInv);
  const invRows = bacaTabelByHeader(shMasterInv);
  const itemMaster = invRows.find(m => String(m['Nama_Barang'] || m['Barang'] || '').trim().toLowerCase() === namaBarang.toLowerCase());
  if (!itemMaster) {
    return { valid: false, message: 'Barang "' + namaBarang + '" tidak ditemukan di daftar inventaris.' };
  }

  const sheetInv = getOrCreatePinjamInvSheet(getLaporanSpreadsheet());
  const semuaPinjam = bacaTabelByHeader(sheetInv);

  let totalSedangDipinjamSemuaTanggal = 0;
  let totalBentrokTanggalIni = 0;

  semuaPinjam.forEach(r => {
    const idRow = String(r['ID_Peminjaman'] || '').trim().toUpperCase();
    if (excludeIdPinjam && idRow === excludeIdPinjam.toUpperCase()) return;

    const brgRow = String(r['Nama_Barang'] || '').trim().toLowerCase();
    if (brgRow !== namaBarang.toLowerCase()) return;

    const st = String(r['Status_Peminjaman'] || '').trim();
    const qty = parseInt(String(r['Jumlah_Pinjam'] || '0').replace(/\D/g, ''), 10) || 0;
    if (qty <= 0) return;

    if (st === 'Disetujui / Dipinjam') {
      totalSedangDipinjamSemuaTanggal += qty;
    }

    if (st === 'Menunggu Persetujuan' || st === 'Disetujui / Dipinjam') {
      const mRow = parseTanggalInv_(r['Tanggal_Mulai']);
      const sRow = parseTanggalInv_(r['Tanggal_Selesai']);
      if (mRow && sRow) {
        const isOverlap = (tglMulaiObj.getTime() <= sRow.getTime()) && (tglSelesaiObj.getTime() >= mRow.getTime());
        if (isOverlap) {
          totalBentrokTanggalIni += qty;
        }
      }
    }
  });

  const stokTotalSaatIni = parseInt(String(itemMaster['Stok_Total'] || itemMaster['Stok'] || '0').replace(/\D/g, ''), 10) || 0;
  const stokAwalRaw = String(itemMaster['Stok_Awal'] || '').trim();
  const kapasitasFisikTotal = stokAwalRaw !== ''
    ? (parseInt(stokAwalRaw.replace(/\D/g, ''), 10) || 0)
    : (stokTotalSaatIni + totalSedangDipinjamSemuaTanggal);

  const sisaTersediaTanggalIni = Math.max(0, kapasitasFisikTotal - totalBentrokTanggalIni);

  return {
    valid: true,
    kapasitasTotal: kapasitasFisikTotal,
    terpakaiBentrok: totalBentrokTanggalIni,
    sisaTersedia: sisaTersediaTanggalIni
  };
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

    const namaBarang = String(pinjamData.barang || '').trim();
    const jmlAjuan = parseInt(String(pinjamData.jumlah || '0').replace(/\D/g, ''), 10) || 0;
    if (!namaBarang) return { success: false, message: 'Pilih barang inventaris terlebih dahulu.' };
    if (jmlAjuan <= 0) return { success: false, message: 'Jumlah unit pinjam minimal 1.' };

    const tglMulaiObj = parseTanggalInv_(pinjamData.tglMulai);
    const tglSelesaiObj = parseTanggalInv_(pinjamData.tglSelesai);
    if (!tglMulaiObj || !tglSelesaiObj) {
      return { success: false, message: 'Format Tanggal Mulai dan Tanggal Selesai wajib dd/mm/yyyy yang valid.' };
    }
    if (tglSelesaiObj.getTime() < tglMulaiObj.getTime()) {
      return { success: false, message: 'Tanggal Selesai / Kembali tidak boleh lebih awal dari Tanggal Mulai Pinjam.' };
    }

    const cekStok = hitungSisaStokInventarisPadaTanggal_(namaBarang, tglMulaiObj, tglSelesaiObj, '');
    if (!cekStok.valid) {
      return { success: false, message: cekStok.message };
    }
    if (jmlAjuan > cekStok.sisaTersedia) {
      return {
        success: false,
        message: 'Stok "' + namaBarang + '" tidak mencukupi pada tanggal ' + pinjamData.tglMulai + ' s/d ' + pinjamData.tglSelesai + '!\n' +
                 'Total aset: ' + cekStok.kapasitasTotal + ' unit • Sudah dibooking/dipinjam pada tanggal tersebut: ' + cekStok.terpakaiBentrok + ' unit • Sisa tersedia: ' + cekStok.sisaTersedia + ' unit.'
      };
    }

    const nikPeminjam = isWargaValid ? pinRecord.nik : adminCheck.nik;
    const noKKPeminjam = isWargaValid ? pinRecord.noKK : nikPeminjam;
    const namaPeminjam = isWargaValid ? pinRecord.nama : adminCheck.nama;
    const blokPeminjam = isWargaValid ? pinRecord.blok : 'PENGURUS';
    const rumahPeminjam = isWargaValid ? pinRecord.noRumah : '-';

    const sheetInv = getOrCreatePinjamInvSheet(getLaporanSpreadsheet());
    const now = new Date();
    const idPinjam = buatKodeUnikTransaksi_('INV', now);
    const ts = Utilities.formatDate(now, "Asia/Jakarta", "dd/MM/yyyy HH:mm:ss");

    simpanBarisByHeader(sheetInv, -1, {
      ID_Peminjaman: idPinjam, Timestamp: ts, NIK_Peminjam: "'" + nikPeminjam, Nomor_KK: "'" + noKKPeminjam,
      Nama_Peminjam: namaPeminjam, Blok: blokPeminjam, No_Rumah: rumahPeminjam ? "'" + rumahPeminjam : '-',
      Nama_Barang: namaBarang, Jumlah_Pinjam: jmlAjuan,
      Tanggal_Mulai: "'" + String(pinjamData.tglMulai).trim(), Tanggal_Selesai: "'" + String(pinjamData.tglSelesai).trim(),
      Keperluan: pinjamData.keperluan || '', Status_Peminjaman: 'Menunggu Persetujuan',
      Catatan_Admin: '-', Petugas_Verifikator: '-'
    });

    catatLogPerubahan(nikPeminjam, namaPeminjam, isWargaValid ? 'Warga' : 'Pengurus', 'Ajukan Pinjam Inventaris', idPinjam, namaBarang + ' (' + jmlAjuan + ' unit • ' + pinjamData.tglMulai + ' s/d ' + pinjamData.tglSelesai + ')');
    return { success: true, message: 'Pengajuan peminjaman inventaris (ID: ' + idPinjam + ') berhasil dikirim dan menunggu persetujuan Bidang Sarana!' };
  } catch (error) {
    return { success: false, message: 'Gagal mengajukan peminjaman: ' + error.toString() };
  }
}

function formatNilaiTanggalInv_(val) {
  if (!val) return '';
  if (val instanceof Date && !isNaN(val.getTime())) {
    return Utilities.formatDate(val, "Asia/Jakarta", "dd/MM/yyyy");
  }
  return String(val).replace(/^'/, '').trim();
}

function getRiwayatPeminjamanWarga(identitasInput, pinInput) {
  const cleanIdInput = String(identitasInput || '').replace(/^'/, '').trim();
  const cleanPIN = String(pinInput || '').trim();
  const pinRecord = getWargaByNikOrHpFromSecurity(cleanIdInput);
  const adminCheck = verifikasiAdmin(cleanIdInput, cleanPIN);
  const isWargaValid = Boolean(pinRecord.found && pinRecord.pin === cleanPIN);

  if (!isWargaValid && !adminCheck.valid) {
    return { success: false, message: 'NIK / No. HP tidak terdaftar atau PIN salah!' };
  }

  const setIdentitasSah = new Set();
  if (cleanIdInput) setIdentitasSah.add(cleanIdInput);
  if (isWargaValid) {
    if (pinRecord.nik) setIdentitasSah.add(String(pinRecord.nik).replace(/^'/, '').trim());
    if (pinRecord.noKK) setIdentitasSah.add(String(pinRecord.noKK).replace(/^'/, '').trim());
  }
  if (adminCheck.valid && adminCheck.nik) {
    setIdentitasSah.add(String(adminCheck.nik).replace(/^'/, '').trim());
  }

  const sheetInv = getOrCreatePinjamInvSheet(getLaporanSpreadsheet());
  const list = bacaTabelByHeader(sheetInv)
    .filter(r => {
      const nikRow = String(r['NIK_Peminjam'] || '').replace(/^'/, '').trim();
      return setIdentitasSah.has(nikRow);
    })
    .map(r => {
      const tMulai = formatNilaiTanggalInv_(r['Tanggal_Mulai'] || r['Tgl_Mulai'] || '');
      const tSelesai = formatNilaiTanggalInv_(r['Tanggal_Selesai'] || r['Tgl_Selesai'] || '');
      return {
        idPinjam: r['ID_Peminjaman'] || '',
        waktu: r['Timestamp'] || '',
        barang: r['Nama_Barang'] || '',
        jumlah: r['Jumlah_Pinjam'] || '1',
        tglMulai: tMulai || '-',
        tglSelesai: tSelesai || '-',
        keperluan: r['Keperluan'] || '',
        status: r['Status_Peminjaman'] || 'Menunggu Persetujuan',
        catatan: r['Catatan_Admin'] || '-',
        petugas: r['Petugas_Verifikator'] || '-'
      };
    }).reverse();

  return { success: true, list: list };
}

function batalkanPeminjamanInventarisWarga(identitasInput, pinInput, idPinjam, alasanBatal) {
  try {
    const cleanIdInput = String(identitasInput || '').replace(/^'/, '').trim();
    const cleanPIN = String(pinInput || '').trim();
    const pinRecord = getWargaByNikOrHpFromSecurity(cleanIdInput);
    const adminCheck = verifikasiAdmin(cleanIdInput, cleanPIN);
    const isWargaValid = Boolean(pinRecord.found && pinRecord.pin === cleanPIN);

    if (!isWargaValid && !adminCheck.valid) {
      return { success: false, message: 'Verifikasi NIK / No. HP & PIN gagal!' };
    }

    const setIdentitasSah = new Set();
    if (cleanIdInput) setIdentitasSah.add(cleanIdInput);
    if (isWargaValid) {
      if (pinRecord.nik) setIdentitasSah.add(String(pinRecord.nik).replace(/^'/, '').trim());
      if (pinRecord.noKK) setIdentitasSah.add(String(pinRecord.noKK).replace(/^'/, '').trim());
    }
    if (adminCheck.valid && adminCheck.nik) {
      setIdentitasSah.add(String(adminCheck.nik).replace(/^'/, '').trim());
    }

    const nikPelaku = isWargaValid ? pinRecord.nik : adminCheck.nik;
    const namaPelaku = String(isWargaValid ? pinRecord.nama : adminCheck.nama).trim();

    const sheetInv = getOrCreatePinjamInvSheet(getLaporanSpreadsheet());
    const targetId = String(idPinjam || '').trim().toUpperCase();
    const semuaBaris = bacaTabelByHeader(sheetInv);

    // Cari baris yang cocok dengan ID_Peminjaman SEKALIGUS milik akun yang login
    const found = semuaBaris.find(r => {
      const idCocok = String(r['ID_Peminjaman'] || '').trim().toUpperCase() === targetId;
      if (!idCocok) return false;
      const nikRow = String(r['NIK_Peminjam'] || '').replace(/^'/, '').trim();
      const kkRow = String(r['Nomor_KK'] || '').replace(/^'/, '').trim();
      return setIdentitasSah.has(nikRow) || setIdentitasSah.has(kkRow);
    });

    if (!found) {
      return {
        success: false,
        message: 'Data pengajuan ' + targetId + ' milik akun Anda (' + nikPelaku + ') tidak ditemukan.'
      };
    }

    const statusSaatIni = String(found['Status_Peminjaman'] || '').trim();
    if (statusSaatIni !== 'Menunggu Persetujuan') {
      return {
        success: false,
        message: 'Pengajuan ini sudah berstatus "' + statusSaatIni + '" sehingga tidak dapat dibatalkan sendiri.'
      };
    }

    const ts = Utilities.formatDate(new Date(), "Asia/Jakarta", "dd/MM/yyyy HH:mm:ss");
    const catBatal = 'Dibatalkan peminjam (' + ts + ')' + (alasanBatal ? ': ' + alasanBatal : '');
    const rowIndex = found._rowNum || found._rowNumber;

    simpanBarisByHeader(sheetInv, rowIndex, {
      Status_Peminjaman: 'Dibatalkan Peminjam',
      Catatan_Admin: catBatal
    });

    catatLogPerubahan(nikPelaku, namaPelaku, isWargaValid ? 'Warga' : 'Pengurus', 'Batal Pinjam Inventaris', targetId, found['Nama_Barang'] + ' (' + catBatal + ')');
    return {
      success: true,
      message: 'Pengajuan peminjaman ' + targetId + ' berhasil dibatalkan. Stok barang otomatis tersedia kembali.'
    };
  } catch (error) {
    return { success: false, message: 'Gagal membatalkan peminjaman: ' + error.toString() };
  }
}

function verifikasiPeminjamanInventaris(idAdm, pinAdm, idPinjam, statusBaru, catatan) {
  try {
    const adminCheck = verifikasiAdmin(idAdm, pinAdm);
    if (!adminCheck.valid) {
      return { success: false, message: 'Verifikasi akun pengurus gagal! Cek NIK/No. HP & PIN Anda.' };
    }

    const roleLow = String(adminCheck.role || '').toLowerCase();
    const bolehInv = Boolean(adminCheck.isSuper || adminCheck.canInventaris || roleLow.includes('super') || roleLow.includes('sarana') || roleLow.includes('inventaris'));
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

    if (statusLama === 'Menunggu Persetujuan' && statusBaru === 'Disetujui / Dipinjam') {
      const tglM = parseTanggalInv_(found['Tanggal_Mulai']);
      const tglS = parseTanggalInv_(found['Tanggal_Selesai']);
      if (tglM && tglS) {
        const cekStok = hitungSisaStokInventarisPadaTanggal_(namaBarang, tglM, tglS, targetId);
        if (cekStok.valid && jmlPinjam > cekStok.sisaTersedia) {
          return {
            success: false,
            message: 'Tidak dapat menyetujui! Sisa stok "' + namaBarang + '" pada tanggal ' + found['Tanggal_Mulai'] + ' s/d ' + found['Tanggal_Selesai'] + ' hanya tersedia ' + cekStok.sisaTersedia + ' unit.'
          };
        }
      }
    }

    const ts = Utilities.formatDate(new Date(), "Asia/Jakarta", "dd/MM/yyyy HH:mm:ss");
    const infoPetugas = adminCheck.nama + ' (' + (adminCheck.jabatan || adminCheck.role) + ' • ' + ts + ')';
    const rowIndex = found._rowNum || found._rowNumber;

    simpanBarisByHeader(sheetInv, rowIndex, {
      Status_Peminjaman: statusBaru,
      Catatan_Admin: catatan || '-',
      Petugas_Verifikator: infoPetugas
    });

    // Sinkronisasi Stok_Awal, Stok_Dipinjam, dan Stok_Total di MasterInventaris
    const ssMaster = getMasterSpreadsheet();
    const shMasterInv = ssMaster.getSheetByName('MasterInventaris');
    if (shMasterInv && shMasterInv.getLastRow() >= 2 && namaBarang) {
      ensureKolomMasterInventaris_(shMasterInv);
      const invRows = bacaTabelByHeader(shMasterInv);
      const itemMaster = invRows.find(m => String(m['Nama_Barang'] || m['Barang'] || '').trim().toLowerCase() === namaBarang.toLowerCase());
      const masterRowIndex = itemMaster ? (itemMaster._rowNum || itemMaster._rowNumber) : null;

      if (itemMaster && masterRowIndex) {
        const stokTotalLama = parseInt(String(itemMaster['Stok_Total'] || itemMaster['Stok'] || '0').replace(/\D/g, ''), 10) || 0;
        const stokDipinjamLama = parseInt(String(itemMaster['Stok_Dipinjam'] || '0').replace(/\D/g, ''), 10) || 0;
        const stokAwalRaw = String(itemMaster['Stok_Awal'] || '').trim();
        const stokAwalFix = stokAwalRaw !== ''
          ? (parseInt(stokAwalRaw.replace(/\D/g, ''), 10) || 0)
          : (stokTotalLama + stokDipinjamLama);

        let stokDipinjamBaru = stokDipinjamLama;
        if (statusLama === 'Menunggu Persetujuan' && statusBaru === 'Disetujui / Dipinjam') {
          stokDipinjamBaru = Math.min(stokAwalFix, stokDipinjamLama + jmlPinjam);
        } else if (statusLama === 'Disetujui / Dipinjam' && statusBaru === 'Sudah Dikembalikan') {
          stokDipinjamBaru = Math.max(0, stokDipinjamLama - jmlPinjam);
        }

        const stokTotalBaru = Math.max(0, stokAwalFix - stokDipinjamBaru);
        const updateObj = {
          Stok_Awal: stokAwalFix,
          Stok_Dipinjam: stokDipinjamBaru,
          Stok_Total: stokTotalBaru
        };
        if (itemMaster['Stok'] !== undefined) updateObj['Stok'] = stokTotalBaru;
        simpanBarisByHeader(shMasterInv, masterRowIndex, updateObj);
      }
    }

    catatLogPerubahan(adminCheck.nik, adminCheck.nama, 'Pengurus (' + adminCheck.role + ')', 'Verifikasi Pinjam Inventaris', targetId, statusBaru + ' • ' + namaBarang + ' (' + jmlPinjam + ' unit)');
    return {
      success: true,
      message: 'Status peminjaman ' + targetId + ' berhasil diperbarui menjadi "' + statusBaru + '"!'
    };
  } catch (error) {
    return { success: false, message: 'Gagal memverifikasi peminjaman: ' + error.toString() };
  }
}

function cekKetersediaanStokInventaris(namaBarang, tglMulaiStr, tglSelesaiStr) {
  const cleanBarang = String(namaBarang || '').trim();
  if (!cleanBarang) {
    return { success: false, message: 'Pilih barang inventaris terlebih dahulu.' };
  }

  const tglMulaiObj = parseTanggalInv_(tglMulaiStr);
  const tglSelesaiObj = parseTanggalInv_(tglSelesaiStr);
  if (!tglMulaiObj || !tglSelesaiObj) {
    return { success: false, message: 'Lengkapi tanggal mulai & selesai (dd/mm/yyyy) untuk melihat ketersediaan stok.' };
  }
  if (tglSelesaiObj.getTime() < tglMulaiObj.getTime()) {
    return { success: false, message: 'Tanggal selesai tidak boleh lebih awal dari tanggal mulai.' };
  }

  const hasil = hitungSisaStokInventarisPadaTanggal_(cleanBarang, tglMulaiObj, tglSelesaiObj, '');
  if (!hasil.valid) {
    return { success: false, message: hasil.message };
  }

  return {
    success: true,
    kapasitasTotal: hasil.kapasitasTotal,
    terpakaiBentrok: hasil.terpakaiBentrok,
    sisaTersedia: hasil.sisaTersedia
  };
}
