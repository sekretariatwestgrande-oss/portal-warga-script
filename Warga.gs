function ensureKolomAgamaAnggota_(sheetAng) {
  if (!sheetAng || sheetAng.getLastColumn() < 1) return;
  const headers = sheetAng.getRange(1, 1, 1, sheetAng.getLastColumn()).getDisplayValues()[0].map(h => String(h || '').trim());
  if (!headers.includes('Agama')) {
    const nextCol = sheetAng.getLastColumn() + 1;
    sheetAng.getRange(1, nextCol).setValue('Agama').setFontWeight('bold');
  }
}
function getOrCreateWargaSheets_(ssTarget) {
  const ss = ssTarget || getWargaSpreadsheet();
  let sheetKK = ss.getSheetByName(SHEET_KK);
  if (!sheetKK) {
    sheetKK = ss.insertSheet(SHEET_KK);
    sheetKK.appendRow([
      'Timestamp', 'Blok', 'No_Rumah', 'Nomor_KK', 'Nama_Kepala_Keluarga',
      'Status_Hunian', 'Jumlah_Anggota', 'No_HP', 'Keterangan', 'Link_File_KK',
      'Alamat_Asal', 'RT_Asal', 'RW_Asal', 'Kelurahan_Asal', 'Kecamatan_Asal', 'KabKota_Asal', 'Provinsi_Asal'
    ]);
    sheetKK.getRange(1, 1, 1, 17).setFontWeight('bold');
  }
  let sheetAng = ss.getSheetByName(SHEET_ANGGOTA);
  if (!sheetAng) {
    sheetAng = ss.insertSheet(SHEET_ANGGOTA);
    sheetAng.appendRow([
      'Timestamp', 'Nomor_KK_Utama', 'Blok', 'No_Rumah', 'NIK', 'Nomor_KK_Anggota', 'Nama_Lengkap',
      'Hubungan', 'Jenis_Kelamin', 'Agama', 'Pekerjaan', 'Tempat_Lahir', 'Tanggal_Lahir', 'No_HP',
      'Link_File_KTP', 'Link_File_KK_Anggota',
      'Alamat_Asal', 'RT_Asal', 'RW_Asal', 'Kelurahan_Asal', 'Kecamatan_Asal', 'KabKota_Asal', 'Provinsi_Asal'
    ]);
    sheetAng.getRange(1, 1, 1, 23).setFontWeight('bold');
  } else {
    ensureKolomAgamaAnggota_(sheetAng);
  }
  return { ss: ss, sheetKK: sheetKK, sheetAng: sheetAng };
}
function getOrCreatePendingWargaSheet_(ssTarget) {
  const ss = ssTarget || getWargaSpreadsheet();
  let sheet = ss.getSheetByName(SHEET_PENDING_WARGA);
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_PENDING_WARGA);
    sheet.appendRow([
      'ID_Pengajuan', 'Timestamp', 'NIK_Pengaju', 'Nomor_KK', 'Blok', 'No_Rumah',
      'Nama_Pengaju', 'Ringkasan_Perubahan', 'Payload_JSON', 'Status_Verifikasi', 'Catatan_Admin'
    ]);
    sheet.getRange(1, 1, 1, 11).setFontWeight('bold');
  }
  return sheet;
}
function getOrCreateBackupWargaSheets_(ssTarget) {
  const ss = ssTarget || getWargaSpreadsheet();
  let sheetBkpKK = ss.getSheetByName(SHEET_BACKUP_KK);
  if (!sheetBkpKK) {
    sheetBkpKK = ss.insertSheet(SHEET_BACKUP_KK);
    sheetBkpKK.appendRow([
      'Timestamp_Backup', 'ID_Referensi', 'Diubah_Oleh',
      'Timestamp', 'Blok', 'No_Rumah', 'Nomor_KK', 'Nama_Kepala_Keluarga',
      'Status_Hunian', 'Jumlah_Anggota', 'No_HP', 'Keterangan', 'Link_File_KK',
      'Alamat_Asal', 'RT_Asal', 'RW_Asal', 'Kelurahan_Asal', 'Kecamatan_Asal', 'KabKota_Asal', 'Provinsi_Asal'
    ]);
    sheetBkpKK.getRange(1, 1, 1, 20).setFontWeight('bold');
  }
  let sheetBkpAng = ss.getSheetByName(SHEET_BACKUP_ANGGOTA);
  if (!sheetBkpAng) {
    sheetBkpAng = ss.insertSheet(SHEET_BACKUP_ANGGOTA);
    sheetBkpAng.appendRow([
      'Timestamp_Backup', 'ID_Referensi', 'Diubah_Oleh',
      'Timestamp', 'Nomor_KK_Utama', 'Blok', 'No_Rumah', 'NIK', 'Nomor_KK_Anggota', 'Nama_Lengkap',
      'Hubungan', 'Jenis_Kelamin', 'Agama', 'Pekerjaan', 'Tempat_Lahir', 'Tanggal_Lahir', 'No_HP',
      'Link_File_KTP', 'Link_File_KK_Anggota',
      'Alamat_Asal', 'RT_Asal', 'RW_Asal', 'Kelurahan_Asal', 'Kecamatan_Asal', 'KabKota_Asal', 'Provinsi_Asal'
    ]);
    sheetBkpAng.getRange(1, 1, 1, 26).setFontWeight('bold');
  }
  return { sheetBkpKK: sheetBkpKK, sheetBkpAng: sheetBkpAng };
}
function arsipkanDataWargaLama_(ss, sheetKK, sheetAng, blok, noRumahPad, cleanNoKK, idRef, diubahOleh) {
  try {
    const { sheetBkpKK, sheetBkpAng } = getOrCreateBackupWargaSheets_(ss);
    const tsBackup = Utilities.formatDate(new Date(), "Asia/Jakarta", "dd/MM/yyyy HH:mm:ss");
    const rowsKK = bacaTabelByHeader(sheetKK);
    const oldKK = rowsKK.find(k => cocokRumah_(k['Blok'], k['No_Rumah'], blok, noRumahPad) && k['Nomor_KK'] === cleanNoKK);
    if (oldKK) {
      const copyKK = Object.assign({}, oldKK, {
        Timestamp_Backup: tsBackup,
        ID_Referensi: "'" + String(idRef || '-'),
        Diubah_Oleh: diubahOleh || '-',
        No_Rumah: "'" + normalisasiNoRumah_(oldKK['No_Rumah']),
        Nomor_KK: "'" + (oldKK['Nomor_KK'] || ''),
        No_HP: oldKK['No_HP'] ? "'" + oldKK['No_HP'] : '',
        RT_Asal: oldKK['RT_Asal'] ? "'" + oldKK['RT_Asal'] : '',
        RW_Asal: oldKK['RW_Asal'] ? "'" + oldKK['RW_Asal'] : ''
      });
      delete copyKK._rowNum;
      simpanBarisByHeader(sheetBkpKK, -1, copyKK);
    }
    const rowsAng = bacaTabelByHeader(sheetAng);
    const oldAngList = rowsAng.filter(a => a['Nomor_KK_Utama'] === cleanNoKK && cocokRumah_(a['Blok'], a['No_Rumah'], blok, noRumahPad));
    if (oldAngList.length > 0) {
      const bkpAngRows = oldAngList.map(a => {
        const copyAng = Object.assign({}, a, {
          Timestamp_Backup: tsBackup,
          ID_Referensi: "'" + String(idRef || '-'),
          Diubah_Oleh: diubahOleh || '-',
          Nomor_KK_Utama: "'" + (a['Nomor_KK_Utama'] || ''),
          No_Rumah: "'" + normalisasiNoRumah_(a['No_Rumah']),
          NIK: "'" + (a['NIK'] || ''),
          Nomor_KK_Anggota: "'" + (a['Nomor_KK_Anggota'] || ''),
          Tanggal_Lahir: a['Tanggal_Lahir'] ? "'" + a['Tanggal_Lahir'] : '',
          No_HP: a['No_HP'] ? "'" + a['No_HP'] : '',
          RT_Asal: a['RT_Asal'] ? "'" + a['RT_Asal'] : '',
          RW_Asal: a['RW_Asal'] ? "'" + a['RW_Asal'] : ''
        });
        delete copyAng._rowNum;
        return copyAng;
      });
      simpanBanyakBarisByHeader(sheetBkpAng, bkpAngRows);
    }
  } catch (e) {}
}
function isHubunganKeluargaInti_(hubunganStr) {
  const h = String(hubunganStr || '').trim().toLowerCase();
  if (!h) return false;
  return ['kepala keluarga', 'suami', 'istri', 'anak', 'orang tua / mertua', 'orang tua', 'mertua'].includes(h);
}

function cariDataKKByNik(identitasInput, pinInput, nikAdminOverride, targetBlokPilih, targetNoRumahPilih, targetKKPilih) {
  const cleanPIN = String(pinInput || '').trim();
  const cleanAdm = String(nikAdminOverride || '').trim();
  const pinRecord = getWargaByNikOrHpFromSecurity(identitasInput);
  const adminSelf = verifikasiAdmin(identitasInput, cleanPIN);
  const adminOverrideCheck = cleanAdm ? verifikasiAdmin(cleanAdm, cleanPIN) : { valid: false };
  const isWargaAuth = Boolean(pinRecord.found && pinRecord.pin === cleanPIN);
  const isAdminAuth = Boolean(adminSelf.valid || adminOverrideCheck.valid);
  if (!isWargaAuth && !isAdminAuth) {
    return { found: false, message: 'NIK / No. HP tidak terdaftar atau PIN salah! Akses ditolak.' };
  }
  const bolehBantuWarga = Boolean(
    (adminSelf.valid && (adminSelf.canBantuWarga || adminSelf.canWarga)) ||
    (adminOverrideCheck.valid && (adminOverrideCheck.canBantuWarga || adminOverrideCheck.canWarga))
  );
  const nikEfektif = isWargaAuth ? pinRecord.nik : adminSelf.nik;
  const noKKEfektif = isWargaAuth ? pinRecord.noKK : '';
  const tipeWarga = isWargaAuth ? (pinRecord.tipeWarga || 'UTAMA') : 'UTAMA';
  const ssWarga = getWargaSpreadsheet();
  const sheetKK = ssWarga.getSheetByName(SHEET_KK);
  const sheetAng = ssWarga.getSheetByName(SHEET_ANGGOTA);
  const rowsKK = bacaTabelByHeader(sheetKK);
  const rowsAng = bacaTabelByHeader(sheetAng);
  let foundKK = null;
  if (bolehBantuWarga && targetBlokPilih && targetNoRumahPilih && (cleanAdm || !isWargaAuth)) {
    foundKK = rowsKK.find(k =>
      cocokRumah_(k['Blok'], k['No_Rumah'], targetBlokPilih, targetNoRumahPilih) &&
      (!targetKKPilih || k['Nomor_KK'] === targetKKPilih)
    );
    if (!foundKK) {
      return { found: false, message: `Data warga untuk Blok ${targetBlokPilih}-${normalisasiNoRumah_(targetNoRumahPilih)} belum ditemukan di database.` };
    }
  } else {
    const daftarMilik = [];
    const mapKey = new Set();
    const tambahUnit = (k) => {
      if (!k) return;
      const key = `${k['Blok']}-${normalisasiNoRumah_(k['No_Rumah'])}-${k['Nomor_KK']}`;
      if (!mapKey.has(key)) { mapKey.add(key); daftarMilik.push(k); }
    };
    rowsKK.forEach(k => {
      if (k['Nomor_KK'] === nikEfektif || (noKKEfektif && k['Nomor_KK'] === noKKEfektif)) tambahUnit(k);
    });
    rowsAng.forEach(a => {
      if (a['NIK'] === nikEfektif) {
        const kMatch = rowsKK.find(k => k['Nomor_KK'] === a['Nomor_KK_Utama'] && cocokRumah_(k['Blok'], k['No_Rumah'], a['Blok'], a['No_Rumah'])) ||
                       rowsKK.find(k => cocokRumah_(k['Blok'], k['No_Rumah'], a['Blok'], a['No_Rumah']));
        if (kMatch) tambahUnit(kMatch);
      }
    });
    if (targetBlokPilih && targetNoRumahPilih) {
      foundKK = daftarMilik.find(k =>
        cocokRumah_(k['Blok'], k['No_Rumah'], targetBlokPilih, targetNoRumahPilih) &&
        (!targetKKPilih || k['Nomor_KK'] === targetKKPilih)
      );
      if (!foundKK && bolehBantuWarga) {
        foundKK = rowsKK.find(k =>
          cocokRumah_(k['Blok'], k['No_Rumah'], targetBlokPilih, targetNoRumahPilih) &&
          (!targetKKPilih || k['Nomor_KK'] === targetKKPilih)
        );
      }
    } else if (daftarMilik.length === 1) {
      foundKK = daftarMilik[0];
    } else if (daftarMilik.length > 1) {
      return {
        found: false, multipleHouses: true,
        daftarRumah: daftarMilik.map(k => ({
          blok: k['Blok'], noRumah: normalisasiNoRumah_(k['No_Rumah']),
          nomorKK: k['Nomor_KK'], hunian: k['Status_Hunian'], nama: k['Nama_Kepala_Keluarga']
        }))
      };
    }
    if (!foundKK) {
      return { found: false, message: 'Data unit rumah pribadi Anda belum ditemukan di DataKK.' };
    }
  }
  const blok = foundKK['Blok'];
  const noRumah = normalisasiNoRumah_(foundKK['No_Rumah']);
  const noKK = foundKK['Nomor_KK'];
  const semuaAnggotaRumah = rowsAng
    .filter(a => a['Nomor_KK_Utama'] === noKK && cocokRumah_(a['Blok'], a['No_Rumah'], blok, noRumah))
    .map(a => ({
      nik: a['NIK'] || '', kkAnggota: a['Nomor_KK_Anggota'] || noKK,
      nama: a['Nama_Lengkap'] || '', hubungan: a['Hubungan'] || '',
      jk: a['Jenis_Kelamin'] || '', agama: a['Agama'] || '',
      pekerjaan: a['Pekerjaan'] || '',
      tempatLahir: a['Tempat_Lahir'] || '', tglLahir: a['Tanggal_Lahir'] || '',
      hpAnggota: a['No_HP'] || '', linkKtp: a['Link_File_KTP'] || '',
      linkKkAnggota: a['Link_File_KK_Anggota'] || '', asalAlamat: a['Alamat_Asal'] || '',
      asalRT: a['RT_Asal'] || '', asalRW: a['RW_Asal'] || '',
      asalKelurahan: a['Kelurahan_Asal'] || '', asalKecamatan: a['Kecamatan_Asal'] || '',
      asalKabKota: a['KabKota_Asal'] || '', asalProvinsi: a['Provinsi_Asal'] || ''
    }));
  const isPenanggungJawabUtama = (noKK === nikEfektif) || (semuaAnggotaRumah.length > 0 && semuaAnggotaRumah[0].nik === nikEfektif);
  const dataDiriLogin = semuaAnggotaRumah.find(a => a.nik === nikEfektif);
  const isKeluargaInti = bolehBantuWarga || isPenanggungJawabUtama || (dataDiriLogin && isHubunganKeluargaInti_(dataDiriLogin.hubungan));
  const isRestrictedMember = !isKeluargaInti;
  const anggotaTampil = isRestrictedMember
    ? semuaAnggotaRumah.filter(a => a.nik === nikEfektif)
    : semuaAnggotaRumah;
  let pendingUpdate = null;
  const sheetPend = ssWarga.getSheetByName(SHEET_PENDING_WARGA);
  if (sheetPend) {
    const pendFound = bacaTabelByHeader(sheetPend).find(p =>
      cocokRumah_(p['Blok'], p['No_Rumah'], blok, noRumah) &&
      p['Nomor_KK'] === noKK && p['Status_Verifikasi'] === 'Menunggu Verifikasi'
    );
    if (pendFound) {
      pendingUpdate = {
        idPengajuan: pendFound['ID_Pengajuan'],
        waktu: pendFound['Timestamp'],
        ringkasan: pendFound['Ringkasan_Perubahan']
      };
    }
  }
  const canDirectSave = Boolean(
    (adminSelf.valid && adminSelf.canWarga) ||
    (adminOverrideCheck.valid && adminOverrideCheck.canWarga)
  );
  return {
    found: true, tipeWarga: tipeWarga, canDirectSave: canDirectSave,
    isRestrictedMember: isRestrictedMember, pendingUpdate: pendingUpdate,
    header: {
      nomorKK: isRestrictedMember ? '****************' : noKK,
      blok: blok, noRumah: noRumah, nama: foundKK['Nama_Kepala_Keluarga'] || '',
      hunian: foundKK['Status_Hunian'] || '', hp: isRestrictedMember ? '' : (foundKK['No_HP'] || ''),
      keterangan: isRestrictedMember ? '-' : (foundKK['Keterangan'] || ''),
      asalAlamat: isRestrictedMember ? '' : (foundKK['Alamat_Asal'] || ''),
      asalRT: isRestrictedMember ? '' : (foundKK['RT_Asal'] || ''),
      asalRW: isRestrictedMember ? '' : (foundKK['RW_Asal'] || ''),
      asalKelurahan: isRestrictedMember ? '' : (foundKK['Kelurahan_Asal'] || ''),
      asalKecamatan: isRestrictedMember ? '' : (foundKK['Kecamatan_Asal'] || ''),
      asalKabKota: isRestrictedMember ? '' : (foundKK['KabKota_Asal'] || ''),
      asalProvinsi: isRestrictedMember ? '' : (foundKK['Provinsi_Asal'] || '')
    },
    anggota: anggotaTampil
  };
}

function prosesDataWarga(formData) {
  try {
    const cleanPIN = String(formData.pin || '').trim();
    if (!/^\d{6}$/.test(cleanPIN)) return { success: false, message: 'PIN Keamanan wajib 6 digit angka.' };
    let cleanNoKK = String(formData.nomorKK || '').trim();
    const isOwnerOnly = Boolean(formData.isOwnerOnly || isStatusOwnerOnly_(formData.hunian));
    const blok = String(formData.blok || '').trim().toUpperCase();
    const noRumahPad = normalisasiNoRumah_(formData.noRumah);
    if (!blok || !formData.noRumah) return { success: false, message: 'Blok dan Nomor Rumah wajib dipilih.' };
    const { ss, sheetKK, sheetAng } = getOrCreateWargaSheets_();
    const rowsKK = bacaTabelByHeader(sheetKK);
    const existingRumahList = rowsKK.filter(k => cocokRumah_(k['Blok'], k['No_Rumah'], blok, noRumahPad));
    if (formData.isRestrictedMember && existingRumahList.length > 0) {
      const penghuniKK = existingRumahList.find(k => !isStatusOwnerOnly_(k['Status_Hunian'])) || existingRumahList[0];
      cleanNoKK = penghuniKK['Nomor_KK'];
    }
    if (!/^\d{16}$/.test(cleanNoKK)) {
      return { success: false, message: isOwnerOnly ? 'Nomor KTP Pemilik Rumah wajib 16 digit angka.' : 'Nomor KK Utama wajib 16 digit angka.' };
    }
    let targetKKRow = null;
    if (formData.mode === 'baru') {
      const nikPengajuBaru = String(formData.nikAkses || '').trim();
      if (!/^\d{16}$/.test(nikPengajuBaru)) return { success: false, message: 'NIK Pendaftar wajib 16 digit angka.' };
      const pinRecordBaru = getWargaByNikOrHpFromSecurity(nikPengajuBaru);
      const adminHelperBaru = formData.nikAdmin ? verifikasiAdmin(formData.nikAdmin, cleanPIN) : { valid: false };
      if (pinRecordBaru.found && pinRecordBaru.pin !== cleanPIN && !adminHelperBaru.valid) {
        return { success: false, message: 'NIK Anda sudah terdaftar di portal dengan PIN berbeda. Silakan login terlebih dahulu lalu pilih "Pendataan Awal / Tambah Unit Rumah" untuk menambah unit rumah kedua.' };
      }
      const bentrokTipeSama = existingRumahList.find(k => isStatusOwnerOnly_(k['Status_Hunian']) === isOwnerOnly);
      if (bentrokTipeSama) {
        return {
          success: false,
          message: `Unit Blok ${blok}-${noRumahPad} sudah memiliki data ${isOwnerOnly ? 'Pemilik Rumah' : 'Penghuni / KK'} (${bentrokTipeSama['Nama_Kepala_Keluarga']}). Gunakan mode "Update Data Keluarga" jika ingin memperbarui.`
        };
      }
      if (!formData.fileData || !formData.fileName) {
        return { success: false, message: isOwnerOnly ? 'Upload Foto/Scan KTP Pemilik Rumah wajib dilampirkan.' : 'Upload Foto/Scan KK wajib dilampirkan.' };
      }
    } else {
      targetKKRow = existingRumahList.find(k => k['Nomor_KK'] === cleanNoKK) || existingRumahList[0];
      if (!targetKKRow) return { success: false, message: `Data rumah Blok ${blok}-${noRumahPad} tidak ditemukan.` };
    }
    const pinRecord = getWargaByNikOrHpFromSecurity(formData.nikAkses);
    const adminSelf = verifikasiAdmin(formData.nikAkses, cleanPIN);
    const adminHelper = formData.nikAdmin ? verifikasiAdmin(formData.nikAdmin, cleanPIN) : { valid: false };
    const isAdminActor = Boolean(adminSelf.valid || adminHelper.valid);
    const adminInfo = adminHelper.valid ? adminHelper : adminSelf;
    if (formData.mode === 'update') {
      if ((!pinRecord.found || pinRecord.pin !== cleanPIN) && !isAdminActor) {
        return { success: false, message: 'Verifikasi NIK / No. HP & PIN Keamanan gagal!' };
      }
    }
    const nikUtamaAkun = formData.mode === 'baru'
      ? String(formData.nikAkses).trim()
      : (pinRecord.found ? pinRecord.nik : adminSelf.nik);
    const canDirectSave = Boolean(adminInfo.valid && adminInfo.canWarga);
    const parentFolder = DriveApp.getFolderById(getAppConfig().WARGA_FOLDER_ID);
    const folderRumah = getOrCreateSubfolder(parentFolder, `${blok}-${noRumahPad}`);
    const tagTipe = isOwnerOnly ? 'Pemilik' : 'KK';
    let fileUrlUtama = targetKKRow ? (targetKKRow['Link_File_KK'] || '') : '';
    if (formData.fileData && formData.fileName && !formData.isRestrictedMember) {
      fileUrlUtama = uploadBase64File(folderRumah, formData.fileData, formData.fileName, `${tagTipe}_${blok}-${noRumahPad}_${cleanNoKK}`);
    }
    const anggotaList = isOwnerOnly ? [] : (formData.anggotaList || []);
    if (!isOwnerOnly && anggotaList.length === 0) return { success: false, message: 'Minimal 1 anggota keluarga wajib diisi.' };
    for (let i = 0; i < anggotaList.length; i++) {
      const ang = anggotaList[i];
      let ktpUrl = ang.existingKtpUrl || '';
      if (ang.ktpFileData && ang.ktpFileName) {
        ktpUrl = uploadBase64File(folderRumah, ang.ktpFileData, ang.ktpFileName, `KTP_${blok}-${noRumahPad}_${ang.nik}`);
      }
      ang.finalKtpUrl = ktpUrl;
      delete ang.ktpFileData;
      let kkAngUrl = ang.existingKkAnggotaUrl || '';
      if (ang.kkAnggotaFileData && ang.kkAnggotaFileName) {
        kkAngUrl = uploadBase64File(folderRumah, ang.kkAnggotaFileData, ang.kkAnggotaFileName, `KK_Anggota_${blok}-${noRumahPad}_${ang.nik}`);
      }
      ang.finalKkAnggotaUrl = kkAngUrl;
      delete ang.kkAnggotaFileData;
    }

    let anggotaFinalList = anggotaList;
    if (formData.isRestrictedMember && targetKKRow) {
      const eksistingAng = bacaTabelByHeader(sheetAng)
        .filter(a => a['Nomor_KK_Utama'] === cleanNoKK && cocokRumah_(a['Blok'], a['No_Rumah'], blok, noRumahPad))
        .map(a => ({
          nik: a['NIK'] || '', kkAnggota: a['Nomor_KK_Anggota'] || cleanNoKK,
          nama: a['Nama_Lengkap'] || '', hpAnggota: a['No_HP'] || '',
          hubungan: a['Hubungan'] || '', jk: a['Jenis_Kelamin'] || '',
          agama: a['Agama'] || '', pekerjaan: a['Pekerjaan'] || '-',
          tempatLahir: a['Tempat_Lahir'] || '', tglLahir: a['Tanggal_Lahir'] || '',
          finalKtpUrl: a['Link_File_KTP'] || '', finalKkAnggotaUrl: a['Link_File_KK_Anggota'] || '',
          asalAlamat: a['Alamat_Asal'] || '', asalRT: a['RT_Asal'] || '', asalRW: a['RW_Asal'] || '',
          asalKelurahan: a['Kelurahan_Asal'] || '', asalKecamatan: a['Kecamatan_Asal'] || '',
          asalKabKota: a['KabKota_Asal'] || '', asalProvinsi: a['Provinsi_Asal'] || ''
        }));
      const editDiri = anggotaList[0];
      if (editDiri) {
        anggotaFinalList = eksistingAng.map(item => (item.nik === editDiri.nik ? Object.assign({}, item, editDiri, { hubungan: item.hubungan }) : item));
      } else {
        anggotaFinalList = eksistingAng;
      }
      formData.nama = targetKKRow['Nama_Kepala_Keluarga'];
      formData.hunian = targetKKRow['Status_Hunian'];
      formData.hp = targetKKRow['No_HP'];
      formData.keterangan = targetKKRow['Keterangan'];
      formData.asalAlamat = targetKKRow['Alamat_Asal'];
      formData.asalRT = targetKKRow['RT_Asal'];
      formData.asalRW = targetKKRow['RW_Asal'];
      formData.asalKelurahan = targetKKRow['Kelurahan_Asal'];
      formData.asalKecamatan = targetKKRow['Kecamatan_Asal'];
      formData.asalKabKota = targetKKRow['KabKota_Asal'];
      formData.asalProvinsi = targetKKRow['Provinsi_Asal'];
    }
    const payloadSimpan = {
      mode: formData.mode, isOwnerOnly: isOwnerOnly, nikUtamaAkun: nikUtamaAkun,
      pinWarga: formData.pinWargaBaru || cleanPIN, nomorKK: cleanNoKK, blok: blok,
      noRumahPad: noRumahPad, nama: formData.nama, hunian: formData.hunian,
      hp: formData.hp, keterangan: formData.keterangan || '-', fileUrlUtama: fileUrlUtama,
      asalAlamat: isOwnerOnly ? '' : (formData.asalAlamat || ''),
      asalRT: isOwnerOnly ? '' : (formData.asalRT || ''), asalRW: isOwnerOnly ? '' : (formData.asalRW || ''),
      asalKelurahan: isOwnerOnly ? '' : (formData.asalKelurahan || ''),
      asalKecamatan: isOwnerOnly ? '' : (formData.asalKecamatan || ''),
      asalKabKota: isOwnerOnly ? '' : (formData.asalKabKota || ''),
      asalProvinsi: isOwnerOnly ? '' : (formData.asalProvinsi || ''),
      anggotaList: anggotaFinalList
    };
    const namaPelaku = isAdminActor ? `${adminInfo.nama} (${adminInfo.role})` : (formData.isRestrictedMember && anggotaList[0] ? anggotaList[0].nama : formData.nama);
    const tipePelaku = isAdminActor ? 'Pengurus' : 'Warga';
    if (!canDirectSave) {
      const sheetPend = getOrCreatePendingWargaSheet_(ss);
      const pendRows = bacaTabelByHeader(sheetPend);
      const adaPending = pendRows.find(p =>
        cocokRumah_(p['Blok'], p['No_Rumah'], blok, noRumahPad) &&
        p['Nomor_KK'] === cleanNoKK && p['Status_Verifikasi'] === 'Menunggu Verifikasi'
      );
      if (adaPending) {
        return { success: false, message: `Sudah ada pengajuan data untuk Blok ${blok}-${noRumahPad} (${adaPending['ID_Pengajuan']}) yang sedang menunggu verifikasi Admin Kependudukan.` };
      }
      const now = new Date();
      const idAjuan = 'WRG-' + Utilities.formatDate(now, "Asia/Jakarta", "yyyyMMddHHmmss");
      const ts = Utilities.formatDate(now, "Asia/Jakarta", "dd/MM/yyyy HH:mm:ss");
      const ringkasan = formData.isRestrictedMember
        ? `Update Data Diri Penghuni (${namaPelaku})`
        : `${formData.mode === 'baru' ? 'Pendaftaran Baru' : 'Update Data'} (${formData.hunian}) • ${formData.nama} (${isOwnerOnly ? 'Pemilik Non-Domisili' : anggotaFinalList.length + ' anggota'})`;
      simpanBarisByHeader(sheetPend, -1, {
        ID_Pengajuan: idAjuan, Timestamp: ts, NIK_Pengaju: "'" + nikUtamaAkun, Nomor_KK: "'" + cleanNoKK,
        Blok: blok, No_Rumah: "'" + noRumahPad, Nama_Pengaju: namaPelaku,
        Ringkasan_Perubahan: ringkasan, Payload_JSON: JSON.stringify(payloadSimpan),
        Status_Verifikasi: 'Menunggu Verifikasi', Catatan_Admin: '-'
      });
      catatLogPerubahan(nikUtamaAkun, namaPelaku, tipePelaku, formData.mode === 'baru' ? 'Ajukan Warga Baru' : 'Ajukan Update Warga', idAjuan, `Blok ${blok}-${noRumahPad} | ${ringkasan}`);
      return {
        success: true, isPendingVerification: true, idPengajuan: idAjuan, blok: blok, noRumah: noRumahPad, hunian: formData.hunian,
        message: `Pengajuan data warga Blok ${blok}-${noRumahPad} (ID: ${idAjuan}) berhasil dikirim!\nData akan tampil aktif setelah diverifikasi oleh Admin Kependudukan.`
      };
    }
    terapkanPayloadDataWarga_(ss, sheetKK, sheetAng, payloadSimpan, 'LANGSUNG-' + cleanNoKK, namaPelaku);
    catatLogPerubahan(adminInfo.nik, namaPelaku, tipePelaku, formData.mode === 'baru' ? 'Input Warga Baru Langsung' : 'Update Warga Langsung', cleanNoKK, `Blok ${blok}-${noRumahPad} (${formData.hunian})`);
    return {
      success: true, isPendingVerification: false,
      message: `Data ${isOwnerOnly ? 'Pemilik Rumah' : 'Warga & Keluarga'} Blok ${blok}-${noRumahPad} berhasil disimpan langsung!`
    };
  } catch (error) {
    return { success: false, message: 'Terjadi kesalahan saat menyimpan data: ' + error.toString() };
  }
}

function terapkanPayloadDataWarga_(ss, sheetKK, sheetAng, p, idRefOpt, diubahOlehOpt) {
  ensureKolomAgamaAnggota_(sheetAng);
  const timestamp = Utilities.formatDate(new Date(), "Asia/Jakarta", "dd/MM/yyyy HH:mm:ss");
  const blok = p.blok;
  const noRumahPad = normalisasiNoRumah_(p.noRumahPad);
  const cleanNoKK = p.nomorKK;

  arsipkanDataWargaLama_(ss, sheetKK, sheetAng, blok, noRumahPad, cleanNoKK, idRefOpt || 'DIRECT_SAVE', diubahOlehOpt || p.nama || '-');

  const rowsKK = bacaTabelByHeader(sheetKK);
  const targetKKRow = rowsKK.find(k =>
    cocokRumah_(k['Blok'], k['No_Rumah'], blok, noRumahPad) && k['Nomor_KK'] === cleanNoKK
  );

  const angPertama = (Array.isArray(p.anggotaList) && p.anggotaList.length > 0) ? p.anggotaList[0] : null;
  const hpUtamaFinal = p.isOwnerOnly ? p.hp : (angPertama ? angPertama.hpAnggota : p.hp);
  const jmlAnggotaFinal = p.isOwnerOnly ? 0 : (Array.isArray(p.anggotaList) ? p.anggotaList.length : 0);

  simpanBarisByHeader(sheetKK, targetKKRow ? targetKKRow._rowNum : -1, {
    Timestamp: timestamp, Blok: blok, No_Rumah: "'" + noRumahPad, Nomor_KK: "'" + cleanNoKK,
    Nama_Kepala_Keluarga: p.nama, Status_Hunian: p.hunian, Jumlah_Anggota: jmlAnggotaFinal,
    No_HP: hpUtamaFinal ? "'" + normalisasiNoHP(hpUtamaFinal) : '',
    Keterangan: p.keterangan || '-', Link_File_KK: p.fileUrlUtama || '',
    Alamat_Asal: p.asalAlamat || '', RT_Asal: p.asalRT ? "'" + p.asalRT : '', RW_Asal: p.asalRW ? "'" + p.asalRW : '',
    Kelurahan_Asal: p.asalKelurahan || '', Kecamatan_Asal: p.asalKecamatan || '',
    KabKota_Asal: p.asalKabKota || '', Provinsi_Asal: p.asalProvinsi || ''
  });

  const rowsAng = bacaTabelByHeader(sheetAng);
  for (let i = rowsAng.length - 1; i >= 0; i--) {
    const a = rowsAng[i];
    if (a['Nomor_KK_Utama'] === cleanNoKK && cocokRumah_(a['Blok'], a['No_Rumah'], blok, noRumahPad)) {
      sheetAng.deleteRow(a._rowNum);
    }
  }

  if (!p.isOwnerOnly && Array.isArray(p.anggotaList) && p.anggotaList.length > 0) {
    const newAnggotaRows = p.anggotaList.map(ang => ({
      Timestamp: timestamp, Nomor_KK_Utama: "'" + cleanNoKK, Blok: blok, No_Rumah: "'" + noRumahPad,
      NIK: "'" + ang.nik, Nomor_KK_Anggota: "'" + (ang.kkAnggota || cleanNoKK),
      Nama_Lengkap: ang.nama, Hubungan: ang.hubungan, Jenis_Kelamin: ang.jk, Agama: ang.agama || '',
      Pekerjaan: ang.pekerjaan || '-', Tempat_Lahir: ang.tempatLahir || '', Tanggal_Lahir: "'" + (ang.tglLahir || ''),
      No_HP: ang.hpAnggota ? "'" + normalisasiNoHP(ang.hpAnggota) : '',
      Link_File_KTP: ang.finalKtpUrl || '', Link_File_KK_Anggota: ang.finalKkAnggotaUrl || '',
      Alamat_Asal: ang.asalAlamat || '', RT_Asal: ang.asalRT ? "'" + ang.asalRT : '', RW_Asal: ang.asalRW ? "'" + ang.asalRW : '',
      Kelurahan_Asal: ang.asalKelurahan || '', Kecamatan_Asal: ang.asalKecamatan || '',
      KabKota_Asal: ang.asalKabKota || '', Provinsi_Asal: ang.asalProvinsi || ''
    }));
    simpanBanyakBarisByHeader(sheetAng, newAnggotaRows);
  }

  const pjBaruNik = p.isOwnerOnly
    ? (p.nikUtamaAkun || cleanNoKK)
    : (angPertama ? String(angPertama.nik).trim() : (p.nikUtamaAkun || cleanNoKK));
  const pjBaruNama = p.isOwnerOnly ? p.nama : (angPertama ? angPertama.nama : p.nama);

  const sheetPin = getOrCreatePinWargaSheet();
  const rowsPin = bacaTabelByHeader(sheetPin);

  rowsPin.forEach(r => {
    const nikRow = String(r['NIK'] || '').trim();
    const tipeRow = String(r['Tipe_Akun'] || 'UTAMA').trim().toUpperCase();
    if (cocokRumah_(r['Blok'], r['No_Rumah'], blok, noRumahPad) && tipeRow === 'UTAMA' && nikRow !== pjBaruNik) {
      const masihAnggota = (p.anggotaList || []).find(ang => String(ang.nik || '').trim() === nikRow);
      if (masihAnggota) {
        const isKos = String(masihAnggota.hubungan || '').toLowerCase().includes('kos');
        simpanBarisByHeader(sheetPin, r._rowNum, {
          Tipe_Akun: isKos ? 'KOS' : 'ANGGOTA',
          Terakhir_Diubah: timestamp
        });
      } else {
        simpanBarisByHeader(sheetPin, r._rowNum, {
          Blok: '', No_Rumah: '', Tipe_Akun: 'NONAKTIF', Terakhir_Diubah: timestamp
        });
      }
    }
  });

  const pinExistingPjBaru = getWargaByNikOrHpFromSecurity(pjBaruNik);
  const pinToSave = pinExistingPjBaru.found ? pinExistingPjBaru.pin : p.pinWarga;
  simpanAtauUpdatePinWarga(pjBaruNik, cleanNoKK, pjBaruNama, blok, noRumahPad, pinToSave, hpUtamaFinal, 'UTAMA');

  (p.anggotaList || []).forEach(ang => {
    const cleanNikAng = String(ang.nik || '').trim();
    if (!cleanNikAng || cleanNikAng === pjBaruNik) return;
    const isKos = String(ang.hubungan || '').toLowerCase().includes('kos');
    const tipeAng = isKos ? 'KOS' : 'ANGGOTA';
    const foundAngPin = rowsPin.find(r => r['NIK'] === cleanNikAng);
    if (foundAngPin) {
      simpanBarisByHeader(sheetPin, foundAngPin._rowNum, {
        Nomor_KK: "'" + cleanNoKK, Nama_Kepala_Keluarga: ang.nama, Blok: blok,
        No_Rumah: "'" + noRumahPad, No_HP: ang.hpAnggota ? "'" + normalisasiNoHP(ang.hpAnggota) : (foundAngPin['No_HP'] || ''),
        Tipe_Akun: tipeAng, Terakhir_Diubah: timestamp
      });
    }
  });
}

function batalkanPengajuanUpdateWarga(identitasInput, pinInput, idPengajuan) {
  const cleanPIN = String(pinInput || '').trim();
  const pinRecord = getWargaByNikOrHpFromSecurity(identitasInput);
  if (!pinRecord.found || pinRecord.pin !== cleanPIN) {
    return { success: false, message: 'Verifikasi NIK / No. HP & PIN gagal!' };
  }

  const ss = getWargaSpreadsheet();
  const sheetPend = getOrCreatePendingWargaSheet_(ss);
  const found = bacaTabelByHeader(sheetPend).find(p => p['ID_Pengajuan'] === String(idPengajuan).trim());
  if (!found) return { success: false, message: 'ID Pengajuan tidak ditemukan.' };
  if (found['Status_Verifikasi'] !== 'Menunggu Verifikasi') {
    return { success: false, message: `Pengajuan ini sudah berstatus "${found['Status_Verifikasi']}" dan tidak dapat dibatalkan.` };
  }

  const waktuBatal = Utilities.formatDate(new Date(), "Asia/Jakarta", "dd/MM/yyyy HH:mm:ss");
  simpanBarisByHeader(sheetPend, found._rowNum, {
    Status_Verifikasi: 'Dibatalkan Warga',
    Catatan_Admin: `Dibatalkan sendiri oleh warga pada ${waktuBatal}`
  });

  catatLogPerubahan(pinRecord.nik, pinRecord.nama, 'Warga', 'Batal Pengajuan Data', idPengajuan, `Blok ${found['Blok']}-${normalisasiNoRumah_(found['No_Rumah'])}`);
  return { success: true, message: `Pengajuan data (${idPengajuan}) berhasil dibatalkan.` };
}

function verifikasiUpdateDataWarga(authNik, authPin, idPengajuan, statusKeputusan, catatanAdmin) {
  const auth = verifikasiAdmin(authNik, authPin);
  if (!auth.valid || !auth.canWarga) {
    return { success: false, message: 'Akses ditolak! Hanya Admin Kependudukan / Super Admin yang berwenang.' };
  }

  try {
    const { ss, sheetKK, sheetAng } = getOrCreateWargaSheets_();
    const sheetPend = getOrCreatePendingWargaSheet_(ss);
    const found = bacaTabelByHeader(sheetPend).find(p => p['ID_Pengajuan'] === String(idPengajuan).trim());
    if (!found) return { success: false, message: 'ID Pengajuan tidak ditemukan.' };

    if (found['Status_Verifikasi'] !== 'Menunggu Verifikasi') {
      return { success: false, message: `Pengajuan ini sudah berstatus "${found['Status_Verifikasi']}".` };
    }

    const waktuVerif = Utilities.formatDate(new Date(), "Asia/Jakarta", "dd/MM/yyyy HH:mm:ss");
    const infoPetugas = `${statusKeputusan} oleh ${auth.nama} (${waktuVerif})${catatanAdmin ? ': ' + catatanAdmin : ''}`;

    if (statusKeputusan === 'Ditolak') {
      simpanBarisByHeader(sheetPend, found._rowNum, {
        Status_Verifikasi: 'Ditolak', Catatan_Admin: infoPetugas
      });
      catatLogPerubahan(auth.nik, auth.nama, `Pengurus (${auth.role})`, 'Tolak Data Warga', idPengajuan, infoPetugas);
      return { success: true, message: `Pengajuan ${idPengajuan} berhasil ditolak.` };
    }

    const payload = JSON.parse(found['Payload_JSON']);
    terapkanPayloadDataWarga_(ss, sheetKK, sheetAng, payload, idPengajuan, `${auth.nama} (${auth.role})`);

    simpanBarisByHeader(sheetPend, found._rowNum, {
      Status_Verifikasi: 'Disetujui', Catatan_Admin: infoPetugas
    });

    catatLogPerubahan(auth.nik, auth.nama, `Pengurus (${auth.role})`, 'Setujui Data Warga', idPengajuan, `Blok ${payload.blok}-${payload.noRumahPad} (${payload.nama})`);
    return {
      success: true,
      message: `Pengajuan ${idPengajuan} (Blok ${payload.blok}-${payload.noRumahPad}) berhasil disetujui & diterapkan ke Data Kependudukan!`
    };
  } catch (error) {
    return { success: false, message: 'Gagal memverifikasi pengajuan warga: ' + error.toString() };
  }
}
