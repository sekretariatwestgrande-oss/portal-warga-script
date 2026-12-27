function hitungUmurDetail_(tglLahirStr) {
  const match = String(tglLahirStr || '').trim().match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/);
  if (!match) return null;
  const dd = parseInt(match[1], 10);
  const mm = parseInt(match[2], 10) - 1;
  const yyyy = parseInt(match[3], 10);
  const tglLahir = new Date(yyyy, mm, dd);
  if (isNaN(tglLahir.getTime())) return null;

  const today = new Date();
  let tahun = today.getFullYear() - tglLahir.getFullYear();
  let bulan = today.getMonth() - tglLahir.getMonth();
  if (today.getDate() < tglLahir.getDate()) bulan--;
  if (bulan < 0) {
    tahun--;
    bulan += 12;
  }
  if (tahun < 0) return null;
  return {
    tahun: tahun,
    bulan: bulan,
    label: tahun > 0 ? `${tahun} Tahun ${bulan} Bulan` : `${bulan} Bulan`
  };
}

function getDashboardData(authNik, authPin) {
  const auth = verifikasiAdmin(authNik, authPin);
  if (!auth.valid) return { success: false, message: 'Akses ditolak! NIK / No. HP atau PIN Pengurus salah.' };

  try {
    const ssWarga = getWargaSpreadsheet();
    const listKK = bacaTabelByHeader(ssWarga.getSheetByName(SHEET_KK));
    const listAng = bacaTabelByHeader(ssWarga.getSheetByName(SHEET_ANGGOTA));
    const listPin = bacaTabelByHeader(getOrCreatePinWargaSheet());
    const initCfg = getPortalInitConfig();

    const bolehLihatKKUtuh = Boolean(auth.isSuper || auth.canWarga || auth.canDokumenWarga);

    let totalJiwa = 0;
    let totalPria = 0;
    let totalWanita = 0;
    let totalBalita = 0;
    let totalLansia = 0;
    const rekapAgama = {};
    (initCfg.agamaList || []).forEach(ag => { rekapAgama[ag] = 0; });

    listAng.forEach(a => {
      const jk = String(a['Jenis_Kelamin'] || '').toLowerCase();
      if (jk.includes('laki')) totalPria++;
      else if (jk.includes('perempuan')) totalWanita++;

      const umur = hitungUmurDetail_(a['Tanggal_Lahir']);
      if (umur) {
        if (umur.tahun < 5) totalBalita++;
        if (umur.tahun >= 60) totalLansia++;
      }

      const agRaw = String(a['Agama'] || '').trim();
      if (agRaw) {
        const keyCocok = Object.keys(rekapAgama).find(k => k.toLowerCase() === agRaw.toLowerCase()) || agRaw;
        rekapAgama[keyCocok] = (rekapAgama[keyCocok] || 0) + 1;
      }
    });

    const wargaList = listKK.map(k => {
      const noRumahPad = normalisasiNoRumah_(k['No_Rumah']);
      const anggotaUnit = listAng.filter(a => a['Nomor_KK_Utama'] === k['Nomor_KK'] && cocokRumah_(a['Blok'], a['No_Rumah'], k['Blok'], noRumahPad));
      const jml = anggotaUnit.length > 0 ? anggotaUnit.length : (parseInt(k['Jumlah_Anggota'] || '0', 10) || 0);
      totalJiwa += jml;

      const pinMatch = listPin.find(p => p['Nomor_KK'] === k['Nomor_KK'] && cocokRumah_(p['Blok'], p['No_Rumah'], k['Blok'], noRumahPad));
      const nikAkun = pinMatch ? pinMatch['NIK'] : (anggotaUnit[0] ? anggotaUnit[0]['NIK'] : k['Nomor_KK']);
      const rawNoKK = k['Nomor_KK'] || '';

      let hasBalita = false;
      let hasLansia = false;
      const anggotaDetail = anggotaUnit.map(a => {
        const umurObj = hitungUmurDetail_(a['Tanggal_Lahir']);
        const thn = umurObj ? umurObj.tahun : 0;
        const isBalita = Boolean(umurObj && thn < 5);
        const isLansia = Boolean(umurObj && thn >= 60);
        if (isBalita) hasBalita = true;
        if (isLansia) hasLansia = true;

        return {
          nik: bolehLihatKKUtuh ? (a['NIK'] || '') : sensorNomorIdentitas_(a['NIK'] || ''),
          nama: a['Nama_Lengkap'] || '',
          hubungan: a['Hubungan'] || '',
          pekerjaan: a['Pekerjaan'] || '',
          umur: thn,
          isBalita: isBalita,
          isLansia: isLansia,
          linkKtp: auth.canDokumenWarga ? (a['Link_File_KTP'] || '') : ''
        };
      });

      return {
        blok: k['Blok'] || '',
        noRumah: noRumahPad,
        nomorKK: rawNoKK,
        nomorKKTampil: bolehLihatKKUtuh ? rawNoKK : sensorNomorIdentitas_(rawNoKK),
        nikAkun: nikAkun,
        nama: k['Nama_Kepala_Keluarga'] || '',
        hunian: k['Status_Hunian'] || '',
        jumlahAnggota: jml,
        hp: k['No_HP'] || '',
        hasBalita: hasBalita,
        hasLansia: hasLansia,
        anggota: anggotaDetail,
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
        nomorKK: bolehLihatKKUtuh ? (p['Nomor_KK'] || '') : sensorNomorIdentitas_(p['Nomor_KK'] || ''),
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
    const daftarBidangAdmin = String(auth.bidangLaporan || 'NONE').split(',').map(b => b.trim().toUpperCase()).filter(Boolean);
    let lapBaru = 0;
    const lapList = listLapRaw.map(r => {
      const st = r['Status_Laporan'] || 'Baru';
      if (st === 'Baru') lapBaru++;
      const kat = r['Kategori'] || '';
      const mKat = masterLap.find(m => m.jenis.toLowerCase() === kat.toLowerCase());
      const bidangKat = mKat ? mKat.bidangPenanggungJawab : 'ALL';
      const canHandle = bolehTanganiBidangLaporan_(bidangKat, auth);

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
        .filter(a => String(a['Nama_Pengurus'] || '').trim().toLowerCase() !== 'admin utama')
        .map(a => ({
          rowNum: a._rowNum,
          nik: a['NIK_Admin'] || '',
          noHp: a['No_HP'] || '',
          nama: a['Nama_Pengurus'] || '',
          jabatan: a['Jabatan'] || '',
          role: a['Role'] || '',
          status: a['Status'] || 'AKTIF'
        }));
    }

    return {
      success: true,
      adminInfo: `${auth.nama} (${auth.jabatan} • ${auth.role})`,
      permissions: {
        isSuper: auth.isSuper,
        canIpl: auth.canIpl,
        canBantuIpl: auth.canBantuIpl,
        canWarga: auth.canWarga,
        canBantuWarga: auth.canBantuWarga,
        canDokumenWarga: auth.canDokumenWarga,
        canInventaris: auth.canInventaris,
        canRekapBalita: auth.canRekapBalita,
        canRekapLansia: auth.canRekapLansia
      },
      summary: {
        totalKK: listKK.length,
        totalJiwa: totalJiwa,
        totalPria: totalPria,
        totalWanita: totalWanita,
        totalBalita: totalBalita,
        totalLansia: totalLansia,
        rekapAgama: rekapAgama,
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

function cekStatusWargaUntukCalonAdmin(authNik, authPin, identitasInput) {
  const auth = verifikasiAdmin(authNik, authPin);
  if (!auth.valid || !auth.isSuper) {
    return { success: false, message: 'Akses ditolak!' };
  }

  const cleanDigits = String(identitasInput || '').replace(/\D/g, '').trim();
  if (!cleanDigits) return { success: true, isWarga: false };
  const cleanHp = normalisasiNoHP(cleanDigits);

  // 1. Cek di PinWarga
  const rowsPin = bacaTabelByHeader(getOrCreatePinWargaSheet());
  const foundPin = rowsPin.find(r => {
    const nikR = String(r['NIK'] || '').replace(/\D/g, '');
    const kkR = String(r['Nomor_KK'] || '').replace(/\D/g, '');
    const hpR = normalisasiNoHP(r['No_HP'] || '');
    return (cleanDigits.length === 16 && (nikR === cleanDigits || kkR === cleanDigits)) ||
           (cleanHp.length >= 10 && hpR === cleanHp);
  });

  if (foundPin && /^\d{6}$/.test(String(foundPin['PIN'] || '').trim())) {
    return {
      success: true,
      isWarga: true,
      nik: String(foundPin['NIK'] || foundPin['Nomor_KK'] || '').replace(/\D/g, ''),
      noHp: String(foundPin['No_HP'] || '').replace(/^'/, '').trim(),
      nama: String(foundPin['Nama_Kepala_Keluarga'] || '').trim()
    };
  }

  // 2. Cek di AnggotaKeluarga & DataKK
  try {
    const ssWarga = getWargaSpreadsheet();
    const rowsAng = bacaTabelByHeader(ssWarga.getSheetByName(SHEET_ANGGOTA));
    const foundAng = rowsAng.find(a => {
      const nikA = String(a['NIK'] || '').replace(/\D/g, '');
      const hpA = normalisasiNoHP(a['No_HP'] || '');
      return (cleanDigits.length === 16 && nikA === cleanDigits) ||
             (cleanHp.length >= 10 && hpA === cleanHp);
    });
    if (foundAng) {
      return {
        success: true,
        isWarga: false,
        terdataDiKependudukan: true,
        nik: String(foundAng['NIK'] || '').replace(/\D/g, ''),
        noHp: String(foundAng['No_HP'] || '').replace(/^'/, '').trim(),
        nama: String(foundAng['Nama_Lengkap'] || '').trim()
      };
    }

    const rowsKK = bacaTabelByHeader(ssWarga.getSheetByName(SHEET_KK));
    const foundKK = rowsKK.find(k => {
      const kkK = String(k['Nomor_KK'] || '').replace(/\D/g, '');
      const hpK = normalisasiNoHP(k['No_HP'] || '');
      return (cleanDigits.length === 16 && kkK === cleanDigits) ||
             (cleanHp.length >= 10 && hpK === cleanHp);
    });
    if (foundKK) {
      return {
        success: true,
        isWarga: false,
        terdataDiKependudukan: true,
        nik: String(foundKK['Nomor_KK'] || '').replace(/\D/g, ''),
        noHp: String(foundKK['No_HP'] || '').replace(/^'/, '').trim(),
        nama: String(foundKK['Nama_Kepala_Keluarga'] || '').trim()
      };
    }
  } catch (e) {}

  // 3. Cek di AdminPaguyuban
  const rowsAdm = bacaTabelByHeader(getOrCreateAdminSheet());
  const foundAdm = rowsAdm.find(r => {
    const nikAdm = String(r['NIK_Admin'] || '').replace(/\D/g, '');
    const hpAdm = normalisasiNoHP(r['No_HP'] || '');
    return (cleanDigits.length === 16 && nikAdm === cleanDigits) ||
           (cleanHp.length >= 10 && hpAdm === cleanHp);
  });

  return {
    success: true,
    isWarga: false,
    alreadyAdmin: Boolean(foundAdm),
    nik: foundAdm ? String(foundAdm['NIK_Admin'] || '').replace(/\D/g, '') : '',
    noHp: foundAdm ? String(foundAdm['No_HP'] || '').replace(/^'/, '').trim() : '',
    nama: foundAdm ? String(foundAdm['Nama_Pengurus'] || '').trim() : ''
  };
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

  catatLogPerubahan(auth.nik, auth.nama, 'Super Admin', 'Kelola Pengurus', cleanNik, 'Menyimpan pengurus ' + namaFinal + ' (' + adminObj.role + ')' + infoPinStr);
  return {
    success: true,
    message: 'Data pengurus ' + namaFinal + ' (' + adminObj.role + ') berhasil disimpan!' + infoPinStr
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
  catatLogPerubahan(auth.nik, auth.nama, 'Super Admin', 'Hapus Pengurus', cleanTarget, 'Menghapus hak akses pengurus ' + namaDihapus);
  return { success: true, message: 'Hak akses pengurus ' + namaDihapus + ' berhasil dihapus.' };
}

function exportDataRekap(authNik, authPin, filterObj) {
  const auth = verifikasiAdmin(authNik, authPin);
  if (!auth.valid) return { success: false, message: 'Akses ditolak! Verifikasi admin gagal.' };

  const jenis = filterObj.jenis;
  if ((jenis === 'KAS_AKTUAL' || jenis === 'IPL' || jenis === 'SPLIT_IPL') && !auth.isSuper && !auth.canIpl) {
    return { success: false, message: 'Akses ditolak! Hanya Bendahara / pengurus berakses IPL yang dapat mengunduh rekap keuangan IPL.' };
  }
  if (jenis === 'WARGA' && !auth.isSuper && !auth.canWarga && !auth.canDokumenWarga) {
    return { success: false, message: 'Akses ditolak! Hanya Admin Kependudukan / Super Admin yang dapat mengunduh rekap data warga.' };
  }
  if (jenis === 'WARGA_BALITA' && !auth.canRekapBalita) {
    return { success: false, message: 'Akses ditolak! Anda tidak memiliki hak akses untuk mengunduh rekap data Balita.' };
  }
  if (jenis === 'WARGA_LANSIA' && !auth.canRekapLansia) {
    return { success: false, message: 'Akses ditolak! Anda tidak memiliki hak akses untuk mengunduh rekap data Lansia.' };
  }
  if (jenis === 'INVENTARIS' && !auth.isSuper && !auth.canInventaris) {
    return { success: false, message: 'Akses ditolak! Hanya Pengurus Bidang Sarana / Super Admin yang dapat mengunduh rekap peminjaman inventaris.' };
  }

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
  let fileName = 'Rekap_' + jenis + '_PatraGrande.csv';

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
    fileName = 'Laporan_Kas_Aktual_IPL_' + (fBlok || 'SemuaBlok') + '_' + (fBulan || 'All') + '-' + (fTahun || 'All') + '.csv';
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
    fileName = 'Rekap_IPL_' + (fBlok || 'SemuaBlok') + '_' + (fBulan || 'All') + '-' + (fTahun || 'All') + '.csv';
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
    fileName = 'Jurnal_Pos_IPL_' + (fBlok || 'SemuaBlok') + '_' + (fBulan || 'All') + '-' + (fTahun || 'All') + '.csv';
  } else if (jenis === 'WARGA') {
    const ssWarga = getWargaSpreadsheet();
    const periodeDicari = (fBulan && fTahun) ? (fBulan + '/' + fTahun) : '';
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
          fileName = 'Rekap_Data_Warga_HISTORIS_' + (fBlok || 'SemuaBlok') + '_' + fBulan + '-' + fTahun + '.csv';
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
          .map(a => a['Nama_Lengkap'] + ' (' + a['NIK'] + ' • ' + a['Hubungan'] + (a['Agama'] ? ' • ' + a['Agama'] : '') + ')').join('; ');
        rowsOut.push([
          k['Timestamp'], k['Blok'], noRumahPad, k['Nomor_KK'], k['Nama_Kepala_Keluarga'],
          k['Status_Hunian'], k['Jumlah_Anggota'], k['No_HP'], k['Keterangan'], angStr,
          auth.canDokumenWarga ? (k['Link_File_KK'] || '') : 'Terkunci (Privasi)'
        ]);
      });
      fileName = 'Rekap_Data_Warga_TERKINI_' + (fBlok || 'SemuaBlok') + '.csv';
    }
  } else if (jenis === 'WARGA_BALITA' || jenis === 'WARGA_LANSIA') {
    const isBalita = (jenis === 'WARGA_BALITA');
    const bolehLihatNikUtuh = Boolean(auth.isSuper || auth.canWarga || auth.canDokumenWarga);
    headers = ['Blok', 'No_Rumah', 'NIK', 'Nama_Lengkap', 'Jenis_Kelamin', 'Tempat_Lahir', 'Tanggal_Lahir', 'Usia_Saat_Ini', 'Agama', 'Hubungan', 'Nama_Kepala_Keluarga', 'No_HP_Keluarga'];
    const ssWarga = getWargaSpreadsheet();
    const listKK = bacaTabelByHeader(ssWarga.getSheetByName(SHEET_KK));
    const listAng = bacaTabelByHeader(ssWarga.getSheetByName(SHEET_ANGGOTA));

    listAng.forEach(a => {
      if (fBlok && String(a['Blok']).toUpperCase() !== fBlok) return;
      const umur = hitungUmurDetail_(a['Tanggal_Lahir']);
      if (!umur) return;
      if (isBalita && umur.tahun >= 5) return;
      if (!isBalita && umur.tahun < 60) return;

      const noRumahPad = normalisasiNoRumah_(a['No_Rumah']);
      const kkMatch = listKK.find(k => k['Nomor_KK'] === a['Nomor_KK_Utama'] && cocokRumah_(k['Blok'], k['No_Rumah'], a['Blok'], noRumahPad));
      const rawNik = a['NIK'] || '';

      rowsOut.push([
        a['Blok'], noRumahPad, bolehLihatNikUtuh ? rawNik : sensorNomorIdentitas_(rawNik),
        a['Nama_Lengkap'], a['Jenis_Kelamin'], a['Tempat_Lahir'], a['Tanggal_Lahir'],
        umur.label, a['Agama'] || '-', a['Hubungan'],
        kkMatch ? kkMatch['Nama_Kepala_Keluarga'] : '-',
        a['No_HP'] || (kkMatch ? kkMatch['No_HP'] : '-')
      ]);
    });
    fileName = isBalita
      ? 'Rekap_Warga_Balita_' + (fBlok || 'SemuaBlok') + '.csv'
      : 'Rekap_Warga_Lansia_' + (fBlok || 'SemuaBlok') + '.csv';
  } else if (jenis === 'LAPORAN') {
    headers = ['ID_Laporan', 'Waktu', 'Blok', 'No_Rumah', 'Pelapor', 'Kategori', 'Isi_Laporan', 'Status', 'Hasil_Tindak_Lanjut', 'Petugas', 'Link_Foto'];
    const masterLap = getMasterLaporanData();
    const daftarBidangAdmin = String(auth.bidangLaporan || 'NONE').split(',').map(b => b.trim().toUpperCase()).filter(Boolean);
    const list = bacaTabelByHeader(getOrCreateLaporanSheet(getLaporanSpreadsheet()));
    list.forEach(r => {
      if (fBlok && String(r['Blok']).toUpperCase() !== fBlok) return;
      if (!matchPeriode('', r['Timestamp'])) return;

      const kat = r['Kategori'] || '';
      const mKat = masterLap.find(m => m.jenis.toLowerCase() === kat.toLowerCase());
      const bidangKat = mKat ? mKat.bidangPenanggungJawab : 'ALL';
      const bolehLihatKat = bolehTanganiBidangLaporan_(bidangKat, auth);
      if (!bolehLihatKat) return;

      rowsOut.push([
        r['ID_Laporan'], r['Timestamp'], r['Blok'], normalisasiNoRumah_(r['No_Rumah']),
        r['Nama_Pelapor'], r['Kategori'], r['Isi_Laporan'], r['Status_Laporan'],
        r['Hasil_Tindak_Lanjut'], r['Petugas_Penindak'], r['Link_Foto']
      ]);
    });
    fileName = 'Rekap_Laporan_' + (fBlok || 'SemuaBlok') + '_' + (fBulan || 'All') + '-' + (fTahun || 'All') + '.csv';
  } else if (jenis === 'INVENTARIS') {
    headers = ['ID_Peminjaman', 'Waktu_Pengajuan', 'Blok', 'No_Rumah', 'Nama_Peminjam', 'Nama_Barang', 'Jumlah_Pinjam', 'Tanggal_Mulai', 'Tanggal_Selesai', 'Keperluan', 'Status_Peminjaman', 'Catatan_Admin', 'Petugas_Verifikator'];
    const list = bacaTabelByHeader(getOrCreatePinjamInvSheet(getLaporanSpreadsheet()));
    list.forEach(r => {
      if (fBlok && String(r['Blok']).toUpperCase() !== fBlok) return;
      if (!matchPeriode('', r['Timestamp'])) return;
      rowsOut.push([
        r['ID_Peminjaman'], r['Timestamp'], r['Blok'], normalisasiNoRumah_(r['No_Rumah']),
        r['Nama_Peminjam'], r['Nama_Barang'], r['Jumlah_Pinjam'] || '1',
        r['Tanggal_Mulai'], r['Tanggal_Selesai'], r['Keperluan'],
        r['Status_Peminjaman'], r['Catatan_Admin'] || '-', r['Petugas_Verifikator'] || '-'
      ]);
    });
    fileName = 'Rekap_Peminjaman_Inventaris_' + (fBlok || 'SemuaBlok') + '_' + (fBulan || 'All') + '-' + (fTahun || 'All') + '.csv';
  }

  const escapeCsv = (val) => '"' + String(val === null || val === undefined ? '' : val).replace(/"/g, '""') + '"';
  const csvLines = [headers.map(escapeCsv).join(',')];
  rowsOut.forEach(r => csvLines.push(r.map(escapeCsv).join(',')));

  return {
    success: true,
    fileName: fileName,
    totalRows: rowsOut.length,
    csvContent: '\uFEFF' + csvLines.join('\r\n')
  };
}
