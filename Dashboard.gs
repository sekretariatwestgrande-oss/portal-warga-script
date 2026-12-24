function getDashboardData(authNik, authPin) {
  const auth = verifikasiAdmin(authNik, authPin);
  if (!auth.valid) return { success: false, message: 'Akses ditolak! NIK / No. HP atau PIN Pengurus salah.' };

  try {
    const ssWarga = getWargaSpreadsheet();
    const listKK = bacaTabelByHeader(ssWarga.getSheetByName(SHEET_KK));
    const listAng = bacaTabelByHeader(ssWarga.getSheetByName(SHEET_ANGGOTA));
    const listPin = bacaTabelByHeader(getOrCreatePinWargaSheet());

    let totalJiwa = 0;
    const wargaList = listKK.map(k => {
      const noRumahPad = normalisasiNoRumah_(k['No_Rumah']);
      const anggotaUnit = listAng.filter(a => a['Nomor_KK_Utama'] === k['Nomor_KK'] && cocokRumah_(a['Blok'], a['No_Rumah'], k['Blok'], noRumahPad));
      const jml = anggotaUnit.length > 0 ? anggotaUnit.length : (parseInt(k['Jumlah_Anggota'] || '0', 10) || 0);
      totalJiwa += jml;

      const pinMatch = listPin.find(p => p['Nomor_KK'] === k['Nomor_KK'] && cocokRumah_(p['Blok'], p['No_Rumah'], k['Blok'], noRumahPad));
      const nikAkun = pinMatch ? pinMatch['NIK'] : (anggotaUnit[0] ? anggotaUnit[0]['NIK'] : k['Nomor_KK']);

      return {
        blok: k['Blok'] || '',
        noRumah: noRumahPad,
        nomorKK: k['Nomor_KK'] || '',
        nikAkun: nikAkun,
        nama: k['Nama_Kepala_Keluarga'] || '',
        hunian: k['Status_Hunian'] || '',
        jumlahAnggota: jml,
        hp: k['No_HP'] || '',
        linkKK: auth.canDokumenWarga ? (k['Link_File_KK'] || '') : ''
      };
    });

    const sheetPendWarga = getOrCreatePendingWargaSheet_(ssWarga);
    const pendingWargaList = bacaTabelByHeader(sheetPendWarga)
      .filter(p => p['Status_Verifikasi'] === 'Menunggu Verifikasi')
      .map(p => ({
        idPengajuan: p['ID_Pengajuan'] || '',
        waktu: p['Timestamp'] || '',
        blok: p['Blok'] || '',
        noRumah: normalisasiNoRumah_(p['No_Rumah']),
        nomorKK: p['Nomor_KK'] || '',
        namaPengaju: p['Nama_Pengaju'] || '',
        ringkasan: p['Ringkasan_Perubahan'] || ''
      })).reverse();

    const ssIpl = getIplSpreadsheet();
    const listIplRaw = bacaTabelByHeader(getOrCreateIplSheet(ssIpl));
    let iplPending = 0;
    const iplList = listIplRaw.map(r => {
      const st = r['Status_Verifikasi'] || 'Menunggu Verifikasi';
      if (st === 'Menunggu Verifikasi') iplPending++;
      return {
        idTrx: r['ID_Transaksi'] || '',
        tglTransfer: r['Tanggal_Transfer'] || '',
        jamTransfer: r['Jam_Transfer'] || '',
        blok: r['Blok'] || '',
        noRumah: normalisasiNoRumah_(r['No_Rumah']),
        nama: r['Nama_Pembayar'] || '',
        periode: r['Periode_IPL'] || '',
        nominal: r['Nominal'] || '0',
        metode: r['Metode_Bayar'] || '',
        linkBukti: r['Link_Bukti'] || '',
        status: st,
        verifikator: r['Verifikator'] || '-',
        rincianSplit: r['Rincian_Split_Pos'] || '-',
        saldoAkhir: r['Saldo_Akhir_Rumah'] || '-'
      };
    }).reverse();

    const masterLap = getMasterLaporanData();
    const ssLap = getLaporanSpreadsheet();
    const listLapRaw = bacaTabelByHeader(getOrCreateLaporanSheet(ssLap));
    let lapBaru = 0;
    const lapList = listLapRaw.map(r => {
      const st = r['Status_Laporan'] || 'Baru';
      if (st === 'Baru') lapBaru++;
      const kat = r['Kategori'] || '';
      const mKat = masterLap.find(m => m.jenis.toLowerCase() === kat.toLowerCase());
      const bidangKat = String(mKat ? mKat.bidangPenanggungJawab : 'ALL').trim().toUpperCase();
      const daftarBidangAdmin = String(auth.bidangLaporan || 'NONE').split(',').map(b => b.trim().toUpperCase()).filter(Boolean);
      const canHandle = auth.isSuper || daftarBidangAdmin.includes('ALL') || bidangKat === 'ALL' || daftarBidangAdmin.includes(bidangKat);

      return {
        idLap: r['ID_Laporan'] || '',
        waktu: r['Timestamp'] || '',
        blok: r['Blok'] || '',
        noRumah: normalisasiNoRumah_(r['No_Rumah']),
        nama: r['Nama_Pelapor'] || '',
        kategori: kat,
        isi: r['Isi_Laporan'] || '',
        linkFoto: r['Link_Foto'] || '',
        status: st,
        hasil: r['Hasil_Tindak_Lanjut'] || '-',
        canHandle: canHandle
      };
    }).reverse();

    const listInvRaw = bacaTabelByHeader(getOrCreatePinjamInvSheet(ssLap));
    let invPending = 0;
    const invList = listInvRaw.map(r => {
      const st = r['Status_Peminjaman'] || 'Menunggu Persetujuan';
      if (st === 'Menunggu Persetujuan') invPending++;
      return {
        idPinjam: r['ID_Peminjaman'] || '',
        waktu: r['Timestamp'] || '',
        blok: r['Blok'] || '',
        noRumah: normalisasiNoRumah_(r['No_Rumah']),
        nama: r['Nama_Peminjam'] || '',
        barang: r['Nama_Barang'] || '',
        jumlah: r['Jumlah_Pinjam'] || '1',
        tglMulai: r['Tanggal_Mulai'] || '',
        tglSelesai: r['Tanggal_Selesai'] || '',
        keperluan: r['Keperluan'] || '',
        status: st,
        catatan: r['Catatan_Admin'] || '-',
        petugas: r['Petugas_Verifikator'] || '-'
      };
    }).reverse();

    let adminList = [];
    if (auth.isSuper) {
      adminList = bacaTabelByHeader(getOrCreateAdminSheet())
        .filter(a => {
          const namaRow = String(a['Nama_Pengurus'] || '').trim().toLowerCase();
          return namaRow !== 'admin utama';
        })
        .map(a => ({
          nik: a['NIK_Admin'] || '',
          noHp: a['No_HP'] || '',
          nama: a['Nama_Pengurus'] || '',
          jabatan: a['Jabatan'] || '',
          role: a['Role'] || ''
        }));
    }

    return {
      success: true,
      adminInfo: `${auth.nama} (${auth.jabatan} • ${auth.role})`,
      permissions: {
        isSuper: auth.isSuper,
        canIpl: auth.canIpl,
        canWarga: auth.canWarga,
        canDokumenWarga: auth.canDokumenWarga,
        canInventaris: auth.canInventaris
      },
      summary: {
        totalKK: listKK.length,
        totalJiwa: totalJiwa,
        iplPending: iplPending,
        lapBaru: lapBaru,
        invPending: invPending
      },
      wargaList: wargaList,
      pendingWargaList: pendingWargaList,
      iplList: iplList,
      lapList: lapList,
      invList: invList,
      adminList: adminList
    };
  } catch (error) {
    return { success: false, message: 'Gagal memuat dashboard: ' + error.toString() };
  }
}

function simpanAdminPaguyuban(authNik, authPin, adminObj) {
  const auth = verifikasiAdmin(authNik, authPin);
  if (!auth.valid || !auth.isSuper) return { success: false, message: 'Hanya Super Admin yang dapat mengelola data pengurus.' };

  const cleanNik = String(adminObj.nik || '').trim();
  const cleanPinInput = String(adminObj.pin || '').trim();
  if (!/^\d{16}$/.test(cleanNik)) return { success: false, message: 'NIK Pengurus wajib 16 digit angka.' };

  const sheetAdm = getOrCreateAdminSheet();
  const foundAdm = bacaTabelByHeader(sheetAdm).find(r => r['NIK_Admin'] === cleanNik);

  if (foundAdm && String(foundAdm['Nama_Pengurus'] || '').trim().toLowerCase() === 'admin utama') {
    return { success: false, message: 'Akun cadangan "Admin Utama" dikunci dari perubahan lewat aplikasi demi keamanan sistem.' };
  }

  const pinWargaExisting = getWargaByNikOrHpFromSecurity(cleanNik);
  let pinFinal = '';
  let infoPinStr = '';

  if (pinWargaExisting.found && /^\d{6}$/.test(pinWargaExisting.pin)) {
    pinFinal = pinWargaExisting.pin;
    infoPinStr = ' (PIN tetap menggunakan PIN aktif warga yang sudah terdaftar)';
  } else if (foundAdm && /^\d{6}$/.test(foundAdm['PIN_Admin']) && !cleanPinInput) {
    pinFinal = foundAdm['PIN_Admin'];
    infoPinStr = ' (PIN pengurus sebelumnya tetap dipertahankan)';
  } else {
    if (!/^\d{6}$/.test(cleanPinInput)) {
      return {
        success: false,
        message: 'NIK ini belum memiliki akun PIN Warga. Harap isi PIN Pengurus baru sebanyak 6 digit angka.'
      };
    }
    pinFinal = cleanPinInput;
    infoPinStr = ' (PIN awal pengurus berhasil dibuat)';
  }

  const ts = Utilities.formatDate(new Date(), "Asia/Jakarta", "dd/MM/yyyy HH:mm:ss");
  const noHpFinal = adminObj.noHp
    ? normalisasiNoHP(adminObj.noHp)
    : (pinWargaExisting.found ? pinWargaExisting.noHp : (foundAdm ? foundAdm['No_HP'] : ''));
  const namaFinal = adminObj.nama || (pinWargaExisting.found ? pinWargaExisting.nama : 'Pengurus');

  simpanBarisByHeader(sheetAdm, foundAdm ? foundAdm._rowNum : -1, {
    NIK_Admin: "'" + cleanNik,
    No_HP: noHpFinal ? "'" + noHpFinal : '',
    Nama_Pengurus: namaFinal,
    Jabatan: adminObj.jabatan || adminObj.role,
    Role: adminObj.role || 'Kependudukan',
    PIN_Admin: "'" + pinFinal,
    Terakhir_Diubah: ts
  });

  catatLogPerubahan(auth.nik, auth.nama, 'Super Admin', 'Kelola Pengurus', cleanNik, `Menyimpan pengurus ${namaFinal} (${adminObj.role})${infoPinStr}`);
  return {
    success: true,
    message: `Data pengurus ${namaFinal} (${adminObj.role}) berhasil disimpan!${infoPinStr}`
  };
}

function hapusAdminPaguyuban(authNik, authPin, targetNik) {
  const auth = verifikasiAdmin(authNik, authPin);
  if (!auth.valid || !auth.isSuper) return { success: false, message: 'Hanya Super Admin yang dapat menghapus pengurus.' };

  const cleanTarget = String(targetNik || '').trim();
  if (cleanTarget === auth.nik) return { success: false, message: 'Anda tidak dapat menghapus akun Anda sendiri saat sedang login.' };

  const sheetAdm = getOrCreateAdminSheet();
  const found = bacaTabelByHeader(sheetAdm).find(r => r['NIK_Admin'] === cleanTarget);
  if (!found) return { success: false, message: 'Data pengurus tidak ditemukan.' };

  if (String(found['Nama_Pengurus'] || '').trim().toLowerCase() === 'admin utama') {
    return { success: false, message: 'Akun cadangan "Admin Utama" dilindungi dan tidak dapat dihapus melalui aplikasi.' };
  }

  const namaDihapus = found['Nama_Pengurus'] || cleanTarget;
  sheetAdm.deleteRow(found._rowNum);
  catatLogPerubahan(auth.nik, auth.nama, 'Super Admin', 'Hapus Pengurus', cleanTarget, `Menghapus hak akses pengurus ${namaDihapus}`);
  return { success: true, message: `Hak akses pengurus ${namaDihapus} berhasil dihapus.` };
}

function exportDataRekap(authNik, authPin, filterObj) {
  const auth = verifikasiAdmin(authNik, authPin);
  if (!auth.valid) return { success: false, message: 'Akses ditolak! Verifikasi admin gagal.' };

  const jenis = filterObj.jenis;
  const fBlok = String(filterObj.blok || '').trim().toUpperCase();
  const fBulan = String(filterObj.bulan || '').trim();
  const fTahun = String(filterObj.tahun || '').trim();

  const matchPeriode = (periodeStr, tsStr) => {
    if (!fBulan && !fTahun) return true;
    const p = String(periodeStr || '');
    if (p.includes('/')) {
      const parts = p.match(/(\d{2})\/(\d{4})/);
      if (parts) {
        if (fBulan && parts[1] !== fBulan) return false;
        if (fTahun && parts[2] !== fTahun) return false;
        return true;
      }
    }
    const tParts = String(tsStr || '').split(' ')[0].split('/');
    if (tParts.length === 3) {
      if (fBulan && tParts[1] !== fBulan) return false;
      if (fTahun && tParts[2] !== fTahun) return false;
      return true;
    }
    return false;
  };

  let headers = [];
  let rowsOut = [];
  let fileName = `Rekap_${jenis}_PatraGrande.csv`;

  if (jenis === 'KAS_AKTUAL') {
    headers = ['Tanggal_Transfer', 'Jam_Transfer', 'ID_Transaksi', 'Blok', 'No_Rumah', 'Nama_Pembayar', 'Periode_IPL_Dibayar', 'Metode_Bayar', 'Nominal_Uang_Masuk', 'Rincian_Split_Pos', 'Saldo_Akhir_Rumah', 'Verifikator'];
    const list = bacaTabelByHeader(getOrCreateIplSheet(getIplSpreadsheet()));
    let totalKasMasuk = 0;
    const totalPerMetode = {};

    list.forEach(r => {
      if (r['Status_Verifikasi'] !== 'Terverifikasi') return;
      if (fBlok && String(r['Blok']).toUpperCase() !== fBlok) return;
      if (!matchPeriode('', r['Tanggal_Transfer'])) return;

      const nom = parseInt(String(r['Nominal'] || '0').replace(/\D/g, ''), 10) || 0;
      const metode = r['Metode_Bayar'] || 'Lainnya';
      totalKasMasuk += nom;
      totalPerMetode[metode] = (totalPerMetode[metode] || 0) + nom;

      rowsOut.push([
        r['Tanggal_Transfer'], r['Jam_Transfer'], r['ID_Transaksi'], r['Blok'],
        normalisasiNoRumah_(r['No_Rumah']), r['Nama_Pembayar'], r['Periode_IPL'],
        metode, nom, r['Rincian_Split_Pos'] || '-', r['Saldo_Akhir_Rumah'] || '-', r['Verifikator']
      ]);
    });

    if (rowsOut.length > 0) {
      rowsOut.push(['', '', '', '', '', '', '', '', '', '', '', '']);
      rowsOut.push(['TOTAL KAS AKTUAL DITERIMA', '', '', '', '', '', '', 'SEMUA METODE', totalKasMasuk, '', '', '']);
      Object.entries(totalPerMetode).forEach(([mtd, subTot]) => {
        rowsOut.push(['Rincian Per Metode', '', '', '', '', '', '', mtd, subTot, '', '', '']);
      });
    }
    fileName = `Laporan_Kas_Aktual_IPL_${fBlok || 'SemuaBlok'}_${fBulan || 'All'}-${fTahun || 'All'}.csv`;
  } else if (jenis === 'IPL') {
    headers = ['ID_Transaksi', 'Timestamp_Input', 'Blok', 'No_Rumah', 'Nama_Pembayar', 'Periode_IPL', 'Jml_Bulan', 'Nominal', 'Metode', 'Status', 'Rincian_Split_Pos', 'Saldo_Akhir_Rumah', 'Verifikator', 'Link_Bukti'];
    const list = bacaTabelByHeader(getOrCreateIplSheet(getIplSpreadsheet()));
    list.forEach(r => {
      if (fBlok && String(r['Blok']).toUpperCase() !== fBlok) return;
      if (!matchPeriode(r['Periode_IPL'], r['Timestamp_Input'])) return;
      rowsOut.push([
        r['ID_Transaksi'], r['Timestamp_Input'], r['Blok'], normalisasiNoRumah_(r['No_Rumah']),
        r['Nama_Pembayar'], r['Periode_IPL'], r['Jumlah_Bulan'] || '1', r['Nominal'], r['Metode_Bayar'],
        r['Status_Verifikasi'], r['Rincian_Split_Pos'] || '-', r['Saldo_Akhir_Rumah'] || '-',
        r['Verifikator'], r['Link_Bukti']
      ]);
    });
    fileName = `Rekap_IPL_${fBlok || 'SemuaBlok'}_${fBulan || 'All'}-${fTahun || 'All'}.csv`;
  } else if (jenis === 'SPLIT_IPL') {
    headers = ['ID_Transaksi', 'Periode_IPL', 'Blok', 'No_Rumah', 'Nama_Pos', 'Nominal_Pos', 'Verifikator', 'Waktu_Verifikasi'];
    const list = bacaTabelByHeader(getOrCreateRincianSplitSheet_(getIplSpreadsheet()));
    list.forEach(r => {
      if (fBlok && String(r['Blok']).toUpperCase() !== fBlok) return;
      if (!matchPeriode(r['Periode_IPL'], r['Waktu_Verifikasi'])) return;
      rowsOut.push([
        r['ID_Transaksi'], r['Periode_IPL'], r['Blok'], normalisasiNoRumah_(r['No_Rumah']),
        r['Nama_Pos'], r['Nominal_Pos'], r['Verifikator'], r['Waktu_Verifikasi']
      ]);
    });
    fileName = `Jurnal_Pos_IPL_${fBlok || 'SemuaBlok'}_${fBulan || 'All'}-${fTahun || 'All'}.csv`;
  } else if (jenis === 'WARGA') {
    const ssWarga = getWargaSpreadsheet();
    const periodeDicari = (fBulan && fTahun) ? `${fBulan}/${fTahun}` : '';
    let pakaiSnapshot = false;

    if (periodeDicari) {
      const sheetSnap = ssWarga.getSheetByName(SHEET_SNAPSHOT_WARGA);
      if (sheetSnap) {
        const snapRows = bacaTabelByHeader(sheetSnap).filter(s => s['Periode_Snapshot'] === periodeDicari);
        if (snapRows.length > 0) {
          pakaiSnapshot = true;
          headers = ['Periode_Data', 'Waktu_Posting', 'Blok', 'No_Rumah', 'Nomor_KK_atau_KTP', 'Nama_Utama', 'Status_Hunian', 'Jml_Anggota', 'No_HP', 'Keterangan', 'Daftar_Anggota'];
          snapRows.forEach(s => {
            if (fBlok && String(s['Blok']).toUpperCase() !== fBlok) return;
            rowsOut.push([
              s['Periode_Snapshot'], s['Waktu_Posting'], s['Blok'], normalisasiNoRumah_(s['No_Rumah']),
              s['Nomor_KK'], s['Nama_Kepala_Keluarga'], s['Status_Hunian'],
              s['Jumlah_Anggota'], s['No_HP'], s['Keterangan'], s['Daftar_Anggota_Ringkas']
            ]);
          });
          fileName = `Rekap_Data_Warga_HISTORIS_${fBlok || 'SemuaBlok'}_${fBulan}-${fTahun}.csv`;
        }
      }
    }

    if (!pakaiSnapshot) {
      headers = ['Timestamp_Update', 'Blok', 'No_Rumah', 'Nomor_KK_atau_KTP', 'Nama_Utama', 'Status_Hunian', 'Jml_Anggota', 'No_HP', 'Keterangan', 'Daftar_Anggota', 'Link_Dokumen'];
      const listKK = bacaTabelByHeader(ssWarga.getSheetByName(SHEET_KK));
      const listAng = bacaTabelByHeader(ssWarga.getSheetByName(SHEET_ANGGOTA));
      listKK.forEach(k => {
        if (fBlok && String(k['Blok']).toUpperCase() !== fBlok) return;
        const noRumahPad = normalisasiNoRumah_(k['No_Rumah']);
        const angStr = listAng
          .filter(a => a['Nomor_KK_Utama'] === k['Nomor_KK'] && cocokRumah_(a['Blok'], a['No_Rumah'], k['Blok'], noRumahPad))
          .map(a => `${a['Nama_Lengkap']} (${a['NIK']} • ${a['Hubungan']})`).join('; ');
        rowsOut.push([
          k['Timestamp'], k['Blok'], noRumahPad, k['Nomor_KK'], k['Nama_Kepala_Keluarga'],
          k['Status_Hunian'], k['Jumlah_Anggota'], k['No_HP'], k['Keterangan'], angStr,
          auth.canDokumenWarga ? (k['Link_File_KK'] || '') : 'Terkunci (Privasi)'
        ]);
      });
      fileName = `Rekap_Data_Warga_TERKINI_${fBlok || 'SemuaBlok'}.csv`;
    }
  } else if (jenis === 'LAPORAN') {
    headers = ['ID_Laporan', 'Waktu', 'Blok', 'No_Rumah', 'Pelapor', 'Kategori', 'Isi_Laporan', 'Status', 'Hasil_Tindak_Lanjut', 'Petugas', 'Link_Foto'];
    const list = bacaTabelByHeader(getOrCreateLaporanSheet(getLaporanSpreadsheet()));
    list.forEach(r => {
      if (fBlok && String(r['Blok']).toUpperCase() !== fBlok) return;
      if (!matchPeriode('', r['Timestamp'])) return;
      rowsOut.push([
        r['ID_Laporan'], r['Timestamp'], r['Blok'], normalisasiNoRumah_(r['No_Rumah']),
        r['Nama_Pelapor'], r['Kategori'], r['Isi_Laporan'], r['Status_Laporan'],
        r['Hasil_Tindak_Lanjut'], r['Petugas_Penindak'], r['Link_Foto']
      ]);
    });
    fileName = `Rekap_Laporan_${fBlok || 'SemuaBlok'}_${fBulan || 'All'}-${fTahun || 'All'}.csv`;
  }

  const escapeCsv = (val) => `"${String(val === null || val === undefined ? '' : val).replace(/"/g, '""')}"`;
  const csvLines = [headers.map(escapeCsv).join(',')];
  rowsOut.forEach(r => csvLines.push(r.map(escapeCsv).join(',')));

  return {
    success: true,
    fileName: fileName,
    totalRows: rowsOut.length,
    csvContent: '\uFEFF' + csvLines.join('\r\n')
  };
}
