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

function getOrCreateSnapshotWargaSheet_(ssTarget) {
  const ss = ssTarget || getWargaSpreadsheet();
  let sheet = ss.getSheetByName(SHEET_SNAPSHOT_WARGA);
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_SNAPSHOT_WARGA);
    sheet.appendRow([
      'Periode_Snapshot', 'Waktu_Posting', 'Petugas_Posting', 'Blok', 'No_Rumah',
      'Nomor_KK', 'Nama_Kepala_Keluarga', 'Status_Hunian', 'Jumlah_Anggota',
      'No_HP', 'Keterangan', 'Daftar_Anggota_Ringkas'
    ]);
    sheet.getRange(1, 1, 1, 12).setFontWeight('bold');
  }
  return sheet;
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

  const anggota = rowsAng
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
    found: true, tipeWarga: tipeWarga, canDirectSave: canDirectSave, pendingUpdate: pendingUpdate,
    header: {
      nomorKK: noKK, blok: blok, noRumah: noRumah, nama: foundKK['Nama_Kepala_Keluarga'] || '',
      hunian: foundKK['Status_Hunian'] || '', hp: foundKK['No_HP'] || '',
      keterangan: foundKK['Keterangan'] || '', asalAlamat: foundKK['Alamat_Asal'] || '',
      asalRT: foundKK['RT_Asal'] || '', asalRW: foundKK['RW_Asal'] || '',
      asalKelurahan: foundKK['Kelurahan_Asal'] || '', asalKecamatan: foundKK['Kecamatan_Asal'] || '',
      asalKabKota: foundKK['KabKota_Asal'] || '', asalProvinsi: foundKK['Provinsi_Asal'] || ''
    },
    anggota: anggota
  };
}

function prosesDataWarga(formData) {
  try {
    const cleanPIN = String(formData.pin || '').trim();
    if (!/^\d{6}$/.test(cleanPIN)) return { success: false, message: 'PIN Keamanan wajib 6 digit angka.' };

    const cleanNoKK = String(formData.nomorKK || '').trim();
    const isOwnerOnly = Boolean(formData.isOwnerOnly || isStatusOwnerOnly_(formData.hunian));
    if (!/^\d{16}$/.test(cleanNoKK)) {
      return { success: false, message: isOwnerOnly ? 'Nomor KTP Pemilik Rumah wajib 16 digit angka.' : 'Nomor KK Utama wajib 16 digit angka.' };
    }

    const blok = String(formData.blok || '').trim().toUpperCase();
    const noRumahPad = normalisasiNoRumah_(formData.noRumah);
    if (!blok || !formData.noRumah) return { success: false, message: 'Blok dan Nomor Rumah wajib dipilih.' };

    const { ss, sheetKK, sheetAng } = getOrCreateWargaSheets_();
    const rowsKK = bacaTabelByHeader(sheetKK);

    const existingRumahList = rowsKK.filter(k => cocokRumah_(k['Blok'], k['No_Rumah'], blok, noRumahPad));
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
    if (formData.fileData && formData.fileName) {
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
      anggotaList: anggotaList
    };

    const namaPelaku = isAdminActor ? `${adminInfo.nama} (${adminInfo.role})` : formData.nama;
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
      const ringkasan = `${formData.mode === 'baru' ? 'Pendaftaran Baru' : 'Update Data'} (${formData.hunian}) • ${formData.nama} (${isOwnerOnly ? 'Pemilik Non-Domisili' : anggotaList.length + ' anggota'})`;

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

    terapkanPayloadDataWarga_(ss, sheetKK, sheetAng, payloadSimpan);
    catatLogPerubahan(adminInfo.nik, namaPelaku, tipePelaku, formData.mode === 'baru' ? 'Input Warga Baru Langsung' : 'Update Warga Langsung', cleanNoKK, `Blok ${blok}-${noRumahPad} (${formData.hunian})`);

    return {
      success: true, isPendingVerification: false,
      message: `Data ${isOwnerOnly ? 'Pemilik Rumah' : 'Warga & Keluarga'} Blok ${blok}-${noRumahPad} berhasil disimpan langsung!`
    };
  } catch (error) {
    return { success: false, message: 'Terjadi kesalahan saat menyimpan data: ' + error.toString() };
  }
}

function terapkanPayloadDataWarga_(ss, sheetKK, sheetAng, p) {
  ensureKolomAgamaAnggota_(sheetAng);
  const timestamp = Utilities.formatDate(new Date(), "Asia/Jakarta", "dd/MM/yyyy HH:mm:ss");
  const blok = p.blok;
  const noRumahPad = normalisasiNoRumah_(p.noRumahPad);
  const cleanNoKK = p.nomorKK;

  const rowsKK = bacaTabelByHeader(sheetKK);
  const targetKKRow = rowsKK.find(k =>
    cocokRumah_(k['Blok'], k['No_Rumah'], blok, noRumahPad) && k['Nomor_KK'] === cleanNoKK
  );

  const hpUtamaFinal = p.isOwnerOnly ? p.hp : (p.anggotaList[0] ? p.anggotaList[0].hpAnggota : p.hp);
  const jmlAnggotaFinal = p.isOwnerOnly ? 0 : p.anggotaList.length;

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
    : (p.anggotaList[0] ? String(p.anggotaList[0].nik).trim() : (p.nikUtamaAkun || cleanNoKK));
  const pjBaruNama = p.isOwnerOnly ? p.nama : (p.anggotaList[0] ? p.anggotaList[0].nama : p.nama);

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
    terapkanPayloadDataWarga_(ss, sheetKK, sheetAng, payload);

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

function postingSnapshotWargaBulanan(authNik, authPin, periodeBulanTahun) {
  const auth = verifikasiAdmin(authNik, authPin);
  if (!auth.valid || !auth.canWarga) {
    return { success: false, message: 'Akses ditolak! Hanya Admin Kependudukan / Super Admin yang berwenang.' };
  }

  const cleanPeriode = String(periodeBulanTahun || '').trim();
  if (!/^(0[1-9]|1[0-2])\/\d{4}$/.test(cleanPeriode)) {
    return { success: false, message: 'Format periode wajib MM/YYYY (contoh: 08/2026).' };
  }

  try {
    const { ss, sheetKK, sheetAng } = getOrCreateWargaSheets_();
    const sheetSnap = getOrCreateSnapshotWargaSheet_(ss);

    const existingRows = bacaTabelByHeader(sheetSnap);
    for (let i = existingRows.length - 1; i >= 0; i--) {
      if (existingRows[i]['Periode_Snapshot'] === cleanPeriode) {
        sheetSnap.deleteRow(existingRows[i]._rowNum);
      }
    }

    const listKK = bacaTabelByHeader(sheetKK);
    const listAng = bacaTabelByHeader(sheetAng);
    const waktuPost = Utilities.formatDate(new Date(), "Asia/Jakarta", "dd/MM/yyyy HH:mm:ss");
    const petugasStr = `${auth.nama} (${auth.role})`;

    const snapRows = listKK.map(k => {
      const noRumahPad = normalisasiNoRumah_(k['No_Rumah']);
      const angStr = listAng
        .filter(a => a['Nomor_KK_Utama'] === k['Nomor_KK'] && cocokRumah_(a['Blok'], a['No_Rumah'], k['Blok'], noRumahPad))
        .map(a => `${a['Nama_Lengkap']} (${a['NIK']} • ${a['Hubungan']}${a['Agama'] ? ' • ' + a['Agama'] : ''})`).join('; ');
      return {
        Periode_Snapshot: "'" + cleanPeriode, Waktu_Posting: waktuPost, Petugas_Posting: petugasStr,
        Blok: k['Blok'] || '', No_Rumah: "'" + noRumahPad, Nomor_KK: "'" + (k['Nomor_KK'] || ''),
        Nama_Kepala_Keluarga: k['Nama_Kepala_Keluarga'] || '', Status_Hunian: k['Status_Hunian'] || '',
        Jumlah_Anggota: k['Jumlah_Anggota'] || '0', No_HP: k['No_HP'] ? "'" + k['No_HP'] : '',
        Keterangan: k['Keterangan'] || '-', Daftar_Anggota_Ringkas: angStr || '-'
      };
    });

    if (snapRows.length > 0) simpanBanyakBarisByHeader(sheetSnap, snapRows);
    catatLogPerubahan(auth.nik, auth.nama, `Pengurus (${auth.role})`, 'Posting Snapshot Warga', cleanPeriode, `Mengunci ${snapRows.length} data KK/Rumah periode ${cleanPeriode}`);

    return {
      success: true,
      message: `Data kependudukan periode ${cleanPeriode} (${snapRows.length} unit KK/Rumah) berhasil di-posting & dikunci sebagai arsip historis!`
    };
  } catch (error) {
    return { success: false, message: 'Gagal mem-posting snapshot data warga: ' + error.toString() };
  }
}

function getOrCreatePinWargaSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(SHEET_PIN);
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_PIN);
    sheet.appendRow(['NIK', 'Nomor_KK', 'Nama_Kepala_Keluarga', 'Blok', 'No_Rumah', 'No_HP', 'PIN', 'Tipe_Akun', 'Terakhir_Diubah']);
    sheet.getRange(1, 1, 1, 9).setFontWeight('bold');
  }
  return sheet;
}

function getWargaByNikOrHpFromSecurity(identitasInput) {
  const cleanId = String(identitasInput || '').trim();
  const cleanHp = normalisasiNoHP(cleanId);
  const sheet = getOrCreatePinWargaSheet();
  const rows = bacaTabelByHeader(sheet);

  let found = rows.find(r => r['NIK'] === cleanId || r['Nomor_KK'] === cleanId);
  if (!found && cleanHp.length >= 10) {
    found = rows.find(r => normalisasiNoHP(r['No_HP']) === cleanHp);
  }
  if (found) {
    return {
      found: true, rowNum: found._rowNum, nik: found['NIK'] || found['Nomor_KK'],
      noKK: found['Nomor_KK'] || '', nama: found['Nama_Kepala_Keluarga'] || '',
      blok: found['Blok'] || '', noRumah: normalisasiNoRumah_(found['No_Rumah']),
      noHp: found['No_HP'] || '', pin: found['PIN'] || '',
      tipeWarga: found['Tipe_Akun'] || 'UTAMA'
    };
  }
  return { found: false };
}

function simpanAtauUpdatePinWarga(nik, nomorKK, nama, blok, noRumah, pin, noHp, tipeAkun) {
  const sheet = getOrCreatePinWargaSheet();
  const rows = bacaTabelByHeader(sheet);
  const cleanNik = String(nik || nomorKK).trim();
  const found = rows.find(r => r['NIK'] === cleanNik);
  const ts = Utilities.formatDate(new Date(), "Asia/Jakarta", "dd/MM/yyyy HH:mm:ss");
  simpanBarisByHeader(sheet, found ? found._rowNum : -1, {
    NIK: "'" + cleanNik, Nomor_KK: "'" + String(nomorKK || cleanNik).trim(),
    Nama_Kepala_Keluarga: nama, Blok: blok, No_Rumah: "'" + normalisasiNoRumah_(noRumah),
    No_HP: noHp ? "'" + normalisasiNoHP(noHp) : (found ? found['No_HP'] : ''),
    PIN: "'" + String(pin).trim(), Tipe_Akun: tipeAkun || (found ? found['Tipe_Akun'] : 'UTAMA'),
    Terakhir_Diubah: ts
  });
}

function aktivasiPinAnggotaTerdaftar(nikAnggota, nomorKKUtama, noHpPribadi, pinBaru) {
  const cleanNik = String(nikAnggota || '').trim();
  const cleanKK = String(nomorKKUtama || '').trim();
  const cleanHp = normalisasiNoHP(noHpPribadi);
  const cleanPin = String(pinBaru || '').trim();

  if (!/^\d{16}$/.test(cleanNik)) return { success: false, message: 'NIK Anda wajib 16 digit angka.' };
  if (!/^\d{16}$/.test(cleanKK)) return { success: false, message: 'Nomor KK / KTP Penanggung Jawab wajib 16 digit angka.' };
  if (cleanHp.length < 10 || cleanHp.length > 13) return { success: false, message: 'Nomor HP pribadi wajib 10–13 digit angka.' };
  if (!/^\d{6}$/.test(cleanPin)) return { success: false, message: 'PIN baru wajib 6 digit angka.' };

  const existingPin = getWargaByNikOrHpFromSecurity(cleanNik);
  if (existingPin.found && /^\d{6}$/.test(existingPin.pin)) {
    return { success: false, message: 'NIK Anda sudah memiliki akun & PIN aktif. Silakan langsung masuk melalui Gerbang Login!' };
  }

  const ssWarga = getWargaSpreadsheet();
  const sheetAng = ssWarga.getSheetByName(SHEET_ANGGOTA);
  const rowsAng = bacaTabelByHeader(sheetAng);
  const foundAng = rowsAng.find(a => a['NIK'] === cleanNik && a['Nomor_KK_Utama'] === cleanKK);

  if (!foundAng) {
    return {
      success: false,
      message: 'Data NIK Anda tidak ditemukan di bawah Nomor KK tersebut! Pastikan Kepala Keluarga / Pemilik Rumah sudah mendaftarkan NIK Anda terlebih dahulu.'
    };
  }

  const isKos = String(foundAng['Hubungan'] || '').toLowerCase().includes('kos');
  const tipeAkun = isKos ? 'KOS' : 'ANGGOTA';
  const blok = foundAng['Blok'] || '';
  const noRumahPad = normalisasiNoRumah_(foundAng['No_Rumah']);

  simpanAtauUpdatePinWarga(cleanNik, cleanKK, foundAng['Nama_Lengkap'], blok, noRumahPad, cleanPin, cleanHp, tipeAkun);

  if (!foundAng['No_HP']) {
    simpanBarisByHeader(sheetAng, foundAng._rowNum, { No_HP: "'" + cleanHp });
  }

  catatLogPerubahan(cleanNik, foundAng['Nama_Lengkap'], 'Warga', 'Aktivasi PIN Anggota', cleanNik, `Blok ${blok}-${noRumahPad} (${tipeAkun})`);
  return {
    success: true,
    message: `Aktivasi berhasil untuk ${foundAng['Nama_Lengkap']} (${isKos ? 'Penghuni Kos' : 'Anggota Keluarga'} Blok ${blok}-${noRumahPad})! Silakan masuk menggunakan NIK/No. HP dan PIN baru Anda.`
  };
}

function updateKolomPinDiSheetPin_(sheetPin, rowObj, pinBaruStr, timestampStr) {
  const headers = sheetPin.getRange(1, 1, 1, sheetPin.getLastColumn()).getDisplayValues()[0].map(h => String(h || '').trim());
  const namaKolomPin = headers.find(h => h.toUpperCase() === 'PIN' || h.toUpperCase() === 'PIN_WARGA' || h.toUpperCase() === 'PIN_KEAMANAN') || 'PIN';
  const payloadUpdate = { Terakhir_Diubah: timestampStr };
  payloadUpdate[namaKolomPin] = "'" + pinBaruStr;
  simpanBarisByHeader(sheetPin, rowObj._rowNum, payloadUpdate);
}

function kumpulkanIdentitasTerkaitRumah_(nikUtama, hpUtama) {
  const setId = new Set();
  if (nikUtama) setId.add(String(nikUtama).trim());
  const cleanHp = normalisasiNoHP(hpUtama || '');
  try {
    const ssWarga = getWargaSpreadsheet();
    const rowsKK = bacaTabelByHeader(ssWarga.getSheetByName(SHEET_KK));
    const rowsAng = bacaTabelByHeader(ssWarga.getSheetByName(SHEET_ANGGOTA));

    rowsKK.forEach(k => {
      const cocokNik = (k['Nomor_KK'] === nikUtama);
      const cocokHp = (cleanHp.length >= 10 && normalisasiNoHP(k['No_HP']) === cleanHp);
      if (cocokNik || cocokHp) {
        if (k['Nomor_KK']) setId.add(String(k['Nomor_KK']).trim());
      }
    });

    rowsAng.forEach(a => {
      const cocokNik = (a['NIK'] === nikUtama);
      const cocokHp = (cleanHp.length >= 10 && normalisasiNoHP(a['No_HP']) === cleanHp);
      if (cocokNik || cocokHp) {
        if (a['NIK']) setId.add(String(a['NIK']).trim());
        if (a['Nomor_KK_Utama']) setId.add(String(a['Nomor_KK_Utama']).trim());
      }
    });
  } catch (e) {}
  return setId;
}

function ubahPinWarga(identitasInput, pinLamaInput, pinBaruInput) {
  const cleanId = String(identitasInput || '').trim();
  const cleanLama = String(pinLamaInput || '').trim();
  const cleanBaru = String(pinBaruInput || '').trim();
  if (!/^\d{6}$/.test(cleanBaru)) return { success: false, message: 'PIN Baru wajib 6 digit angka.' };
  if (cleanLama === cleanBaru) return { success: false, message: 'PIN Baru tidak boleh sama dengan PIN Lama.' };

  const pinRecord = getWargaByNikOrHpFromSecurity(cleanId);
  const adminCheck = verifikasiAdmin(cleanId, cleanLama);
  const isWargaValid = Boolean(pinRecord.found && pinRecord.pin === cleanLama);

  if (!isWargaValid && !adminCheck.valid) {
    return { success: false, message: 'NIK / No. HP tidak terdaftar atau PIN Lama salah!' };
  }

  const nikTarget = adminCheck.valid ? adminCheck.nik : pinRecord.nik;
  const namaTarget = adminCheck.valid ? adminCheck.nama : pinRecord.nama;
  const hpTarget = adminCheck.valid ? (adminCheck.noHp || pinRecord.noHp || '') : (pinRecord.noHp || '');
  const cleanHpTarget = normalisasiNoHP(hpTarget);
  const ts = Utilities.formatDate(new Date(), "Asia/Jakarta", "dd/MM/yyyy HH:mm:ss");

  const sheetAdm = getOrCreateAdminSheet();
  const foundAdm = bacaTabelByHeader(sheetAdm).find(a =>
    a['NIK_Admin'] === nikTarget ||
    (cleanHpTarget.length >= 10 && normalisasiNoHP(a['No_HP']) === cleanHpTarget)
  );
  if (foundAdm) {
    simpanBarisByHeader(sheetAdm, foundAdm._rowNum, { PIN_Admin: "'" + cleanBaru, Terakhir_Diubah: ts });
  }

  const setSemuaId = kumpulkanIdentitasTerkaitRumah_(nikTarget, hpTarget);
  if (pinRecord.found) {
    if (pinRecord.nik) setSemuaId.add(pinRecord.nik);
    if (pinRecord.noKK) setSemuaId.add(pinRecord.noKK);
  }

  const sheetPin = getOrCreatePinWargaSheet();
  const rowsPin = bacaTabelByHeader(sheetPin);
  const barisPinCocok = rowsPin.filter(r =>
    setSemuaId.has(String(r['NIK'] || '').trim()) ||
    setSemuaId.has(String(r['Nomor_KK'] || '').trim()) ||
    (cleanHpTarget.length >= 10 && normalisasiNoHP(r['No_HP']) === cleanHpTarget)
  );

  if (barisPinCocok.length > 0) {
    barisPinCocok.forEach(r => updateKolomPinDiSheetPin_(sheetPin, r, cleanBaru, ts));
  } else {
    try {
      const loginInfo = loginPortalUtama(nikTarget, cleanBaru);
      if (loginInfo.success && loginInfo.wargaData && loginInfo.wargaData.daftarRumah && loginInfo.wargaData.daftarRumah.length > 0) {
        const rmh0 = loginInfo.wargaData.daftarRumah[0];
        simpanAtauUpdatePinWarga(nikTarget, rmh0.nomorKK || nikTarget, namaTarget, rmh0.blok || '', rmh0.noRumah || '', cleanBaru, hpTarget, 'UTAMA');
      }
    } catch (e) {}
  }

  catatLogPerubahan(nikTarget, namaTarget, adminCheck.valid ? 'Pengurus' : 'Warga', 'Ubah PIN Mandiri', nikTarget, 'Mengubah PIN keamanan (Sinkron Warga & Pengurus)');
  return { success: true, newPin: cleanBaru, message: `PIN Keamanan untuk ${namaTarget} berhasil diperbarui di akun Warga & Pengurus!` };
}

function resetPinWargaOlehAdmin(authNik, authPin, targetNik, targetHp, targetNoKK, targetNama, newPinInput) {
  const auth = verifikasiAdmin(authNik, authPin);
  if (!auth.valid || !auth.canWarga) return { success: false, message: 'Akses ditolak! Hanya Admin Kependudukan / Super Admin yang berhak.' };
  const cleanNewPin = String(newPinInput || '').trim();
  if (!/^\d{6}$/.test(cleanNewPin)) return { success: false, message: 'PIN baru wajib 6 digit angka.' };

  const cleanTargetNik = String(targetNik || '').trim();
  const cleanTargetKK = String(targetNoKK || '').trim();
  const cleanTargetHp = normalisasiNoHP(targetHp || '');
  const ts = Utilities.formatDate(new Date(), "Asia/Jakarta", "dd/MM/yyyy HH:mm:ss");

  const setSemuaId = kumpulkanIdentitasTerkaitRumah_(cleanTargetNik, targetHp);
  if (cleanTargetKK) setSemuaId.add(cleanTargetKK);

  const sheetPin = getOrCreatePinWargaSheet();
  const rowsPin = bacaTabelByHeader(sheetPin);
  const barisPinCocok = rowsPin.filter(r =>
    setSemuaId.has(String(r['NIK'] || '').trim()) ||
    setSemuaId.has(String(r['Nomor_KK'] || '').trim()) ||
    (cleanTargetHp.length >= 10 && normalisasiNoHP(r['No_HP']) === cleanTargetHp)
  );

  if (barisPinCocok.length > 0) {
    barisPinCocok.forEach(r => updateKolomPinDiSheetPin_(sheetPin, r, cleanNewPin, ts));
  } else {
    simpanAtauUpdatePinWarga(cleanTargetNik, cleanTargetKK || cleanTargetNik, targetNama || 'Warga', '', '', cleanNewPin, cleanTargetHp, 'UTAMA');
  }

  const sheetAdm = getOrCreateAdminSheet();
  const foundAdm = bacaTabelByHeader(sheetAdm).find(a =>
    (cleanTargetNik && a['NIK_Admin'] === cleanTargetNik) ||
    (cleanTargetHp.length >= 10 && normalisasiNoHP(a['No_HP']) === cleanTargetHp)
  );
  if (foundAdm) {
    simpanBarisByHeader(sheetAdm, foundAdm._rowNum, { PIN_Admin: "'" + cleanNewPin, Terakhir_Diubah: ts });
  }

  catatLogPerubahan(auth.nik, auth.nama, `Pengurus (${auth.role})`, 'Reset PIN Warga', cleanTargetNik, `Reset PIN untuk ${targetNama}`);
  return { success: true, message: `PIN untuk ${targetNama} (NIK: ${cleanTargetNik}) berhasil direset oleh pengurus!` };
}
