function getOrCreateBackupSheet(ss, backupName, sourceSheet) {
  let backupSheet = ss.getSheetByName(backupName);
  if (!backupSheet) {
    backupSheet = ss.insertSheet(backupName);
    const lastCol = sourceSheet.getLastColumn();
    if (lastCol > 0) {
      const headers = sourceSheet.getRange(1, 1, 1, lastCol).getValues().at(0);
      backupSheet.appendRow(['Waktu_dan_Pelaku_Perubahan', ...headers]);
      backupSheet.getRange(1, 1, 1, headers.length + 1).setFontWeight('bold');
    }
  }
  return backupSheet;
}

function getWargaByNikOrHpFromSecurity(identitasInput) {
  const idParsed = klasifikasiIdentitasLogin(identitasInput);
  if (!idParsed.valid) return { found: false, rowIndex: -1, nik: '', noHp: '', noKK: '', nama: '', pin: '' };

  const rows = bacaTabelByHeader(getOrCreatePinWargaSheet());
  for (const r of rows) {
    const dbNik = r['NIK'] || '';
    const dbHp = normalisasiNoHP(r['No_HP']);
    const cocok = (idParsed.tipe === 'NIK' && dbNik === idParsed.nilai) || (idParsed.tipe === 'HP' && dbHp === idParsed.nilai);
    if (cocok) {
      let dbPin = r['PIN_Akses'] || '';
      if (/^\d{1,5}$/.test(dbPin)) dbPin = dbPin.padStart(6, '0');
      return { found: true, rowIndex: r._rowNum, nik: dbNik, noHp: dbHp, noKK: r['Nomor_KK'] || '', nama: r['Nama_Warga'] || '', pin: dbPin };
    }
  }
  return { found: false, rowIndex: -1, nik: '', noHp: '', noKK: '', nama: '', pin: '' };
}

function saveWargaSecurityRecord(cleanNik, cleanHp, cleanKK, namaWarga, pinBaru, timestamp) {
  const sheetPin = getOrCreatePinWargaSheet();
  const rows = bacaTabelByHeader(sheetPin);
  const normHp = normalisasiNoHP(cleanHp);

  let foundRow = -1;
  for (const r of rows) {
    if (r['NIK'] === cleanNik) foundRow = r._rowNum;
    else if (normHp && normalisasiNoHP(r['No_HP']) === normHp) {
      throw new Error(`Nomor HP ${normHp} sudah digunakan oleh NIK lain (${r['NIK']}). Gunakan Nomor HP pribadi yang berbeda.`);
    }
  }

  simpanBarisByHeader(sheetPin, foundRow, {
    NIK: "'" + cleanNik, No_HP: normHp ? "'" + normHp : '',
    Nomor_KK: "'" + cleanKK, Nama_Warga: namaWarga, PIN_Akses: "'" + pinBaru, Terakhir_Diubah: timestamp
  });
}

function cariDataKKByNik(identitasInput, pinInput, nikAdminInput) {
  const ss = getWargaSpreadsheet();
  const sheetKK = ss.getSheetByName(SHEET_KK);
  const sheetAnggota = ss.getSheetByName(SHEET_ANGGOTA);
  
  const cleanPIN = String(pinInput || '').trim();
  const adminCheck = nikAdminInput ? verifikasiAdmin(nikAdminInput, cleanPIN) : { valid: false };
  const isAdminAccess = (adminCheck.valid && adminCheck.canWarga);

  if (nikAdminInput && adminCheck.valid && !adminCheck.canWarga) {
    return { found: false, message: `Akses ditolak! Role Anda (${adminCheck.role}) tidak berwenang mengubah data kependudukan.` };
  }

  const pinRecord = getWargaByNikOrHpFromSecurity(identitasInput);
  if (!isAdminAccess) {
    if (!pinRecord.found || pinRecord.pin !== cleanPIN) {
      return { found: false, message: 'NIK / No. HP tidak terdaftar atau PIN salah! Akses ditolak.' };
    }
  }

  const rowsAnggotaAll = bacaTabelByHeader(sheetAnggota);
  const targetNik = pinRecord.nik || String(identitasInput || '').trim();
  let targetKK = pinRecord.noKK;
  if (!targetKK) {
    const foundAng = rowsAnggotaAll.find(a => a['NIK'] === targetNik);
    if (foundAng) targetKK = foundAng['Nomor_KK_Utama'];
  }
  if (!targetKK) return { found: false, message: 'Data keluarga untuk akun tersebut tidak ditemukan.' };

  const foundKK = bacaTabelByHeader(sheetKK).find(k => k['Nomor_KK'] === targetKK);
  if (!foundKK) return { found: false, message: 'Header Kartu Keluarga / Pemilik tidak ditemukan.' };

  const headerResult = {
    nikPemilikAkun: targetNik, nomorKK: targetKK,
    blok: foundKK['Blok'] || '', noRumah: String(foundKK['No_Rumah'] || '').padStart(2, '0'),
    nama: foundKK['Nama_Kepala_Keluarga'] || '', hunian: foundKK['Status_Hunian'] || '',
    ktp: foundKK['Status_KTP'] || '', hp: foundKK['No_HP'] || '',
    keterangan: foundKK['Keterangan'] || '',
    asalAlamat: foundKK['Alamat_Asal'] || '', asalRT: foundKK['RT_Asal'] || '',
    asalRW: foundKK['RW_Asal'] || '', asalKelurahan: foundKK['Kelurahan_Asal'] || '',
    asalKecamatan: foundKK['Kecamatan_Asal'] || '', asalKabKota: foundKK['KabKota_Asal'] || '',
    asalProvinsi: foundKK['Provinsi_Asal'] || ''
  };

  const anggotaList = rowsAnggotaAll
    .filter(a => a['Nomor_KK_Utama'] === targetKK)
    .map(a => ({
      nik: a['NIK'] || '', kkAnggota: a['No_KK_Anggota'] || '',
      nama: a['Nama_Lengkap'] || '', jk: a['Jenis_Kelamin'] || '',
      tempatLahir: a['Tempat_Lahir'] || '', tglLahir: a['Tanggal_Lahir'] || '',
      hubungan: a['Hubungan'] || '', pekerjaan: a['Pekerjaan'] || '',
      hpAnggota: a['No_HP_Anggota'] || '', linkKtp: a['Link_File_KTP'] || '',
      linkKkAnggota: a['Link_KK_Anggota'] || '',
      asalAlamat: a['Alamat_Asal'] || '', asalRT: a['RT_Asal'] || '',
      asalRW: a['RW_Asal'] || '', asalKelurahan: a['Kelurahan_Asal'] || '',
      asalKecamatan: a['Kecamatan_Asal'] || '', asalKabKota: a['KabKota_Asal'] || '',
      asalProvinsi: a['Provinsi_Asal'] || ''
    }));

  return {
    found: true, isAdmin: isAdminAccess, adminInfo: isAdminAccess ? `${adminCheck.nama} - ${adminCheck.role}` : '',
    header: headerResult, anggota: anggotaList
  };
}

function prosesDataWarga(formData) {
  try {
    const ss = getWargaSpreadsheet();
    const sheetKK = ss.getSheetByName(SHEET_KK);
    const sheetAnggota = ss.getSheetByName(SHEET_ANGGOTA);
    
    const cleanKK = String(formData.nomorKK || '').trim();
    const cleanPIN = String(formData.pin || '').trim();
    const timestamp = Utilities.formatDate(new Date(), "Asia/Jakarta", "dd/MM/yyyy HH:mm:ss");
    
    if (!/^\d{16}$/.test(cleanKK)) return { success: false, message: 'Nomor KK / KTP Utama harus 16 digit angka.' };
    if (!/^\d{6}$/.test(cleanPIN)) return { success: false, message: 'PIN harus 6 digit angka.' };

    const adminCheck = formData.nikAdmin ? verifikasiAdmin(formData.nikAdmin, cleanPIN) : { valid: false };
    const isAdminAccess = (adminCheck.valid && adminCheck.canWarga);

    let cleanNikAkses = String(formData.nikAkses || '').trim();
    const pinRecord = getWargaByNikOrHpFromSecurity(cleanNikAkses);

    if (formData.mode === 'baru') {
      if (!/^\d{16}$/.test(cleanNikAkses)) return { success: false, message: 'Pendataan awal wajib mengisi 16 digit NIK.' };
    } else {
      if (!isAdminAccess && (!pinRecord.found || pinRecord.pin !== cleanPIN)) {
        return { success: false, message: 'Verifikasi NIK / No. HP & PIN gagal!' };
      }
      if (pinRecord.found) cleanNikAkses = pinRecord.nik;
    }

    const existingKKObj = bacaTabelByHeader(sheetKK).find(k => k['Nomor_KK'] === cleanKK);
    const rowIndexKK = existingKKObj ? existingKKObj._rowNum : -1;
    const existingFileUrl = existingKKObj ? existingKKObj['Link_File_KK'] : '';

    if (formData.mode === 'update' && rowIndexKK === -1) return { success: false, message: 'Data KK / Pemilik tidak ditemukan.' };
    if (formData.mode === 'baru' && rowIndexKK > 0) return { success: false, message: 'Nomor KK / KTP ini sudah terdaftar! Gunakan mode Update.' };

    const nikPelaku = isAdminAccess ? adminCheck.nik : cleanNikAkses;
    const namaPelaku = isAdminAccess ? adminCheck.nama : (pinRecord.nama || formData.nama);
    const peranPelaku = isAdminAccess ? `Pengurus (${adminCheck.role})` : 'Warga';
    const labelWaktuBackup = `${timestamp} | Oleh: ${nikPelaku} (${namaPelaku})`;

    if (rowIndexKK > 0) {
      const bSheetKK = getOrCreateBackupSheet(ss, BACKUP_KK, sheetKK);
      const rawOldKK = sheetKK.getRange(rowIndexKK, 1, 1, sheetKK.getLastColumn()).getDisplayValues().at(0);
      bSheetKK.appendRow([labelWaktuBackup, ...rawOldKK]);

      const rowsAngLama = bacaTabelByHeader(sheetAnggota).filter(a => a['Nomor_KK_Utama'] === cleanKK);
      if (rowsAngLama.length > 0) {
        const bSheetAng = getOrCreateBackupSheet(ss, BACKUP_ANGGOTA, sheetAnggota);
        const lastColAng = sheetAnggota.getLastColumn();
        const backupRows = rowsAngLama.map(a => [labelWaktuBackup, ...sheetAnggota.getRange(a._rowNum, 1, 1, lastColAng).getDisplayValues().at(0)]);
        bSheetAng.getRange(bSheetAng.getLastRow() + 1, 1, backupRows.length, lastColAng + 1).setValues(backupRows);
      }
    }

    const folder = DriveApp.getFolderById(getAppConfig().WARGA_FOLDER_ID);
    let fileUrl = existingFileUrl;
    if (formData.fileData && formData.fileName) {
      const prefixDoc = formData.isOwnerOnly ? 'KTP_Pemilik' : 'KK';
      fileUrl = uploadBase64File(folder, formData.fileData, formData.fileName, `${prefixDoc}_${formData.blok}-${formData.noRumah}_${cleanKK}_${formData.nama}`);
    }

    const isOwnerOnly = Boolean(formData.isOwnerOnly);
    const jumlahAnggota = isOwnerOnly ? 0 : formData.anggotaList.length;
    const hpKepalaAtauPemilik = isOwnerOnly
      ? normalisasiNoHP(formData.hp)
      : normalisasiNoHP((formData.anggotaList.at(0) && formData.anggotaList.at(0).hpAnggota) || formData.hp);

    simpanBarisByHeader(sheetKK, rowIndexKK, {
      Timestamp: timestamp, Blok: formData.blok, No_Rumah: "'" + String(formData.noRumah).trim(),
      Nomor_KK: "'" + cleanKK, Nama_Kepala_Keluarga: formData.nama, Status_Hunian: formData.hunian,
      Status_KTP: isOwnerOnly ? '-' : 'Sesuai Alamat KK', Jumlah_Anggota: jumlahAnggota,
      No_HP: "'" + hpKepalaAtauPemilik, Link_File_KK: fileUrl, Keterangan: formData.keterangan,
      Alamat_Asal: !isOwnerOnly ? formData.asalAlamat : '',
      RT_Asal: !isOwnerOnly && formData.asalRT ? "'" + String(formData.asalRT).trim() : '',
      RW_Asal: !isOwnerOnly && formData.asalRW ? "'" + String(formData.asalRW).trim() : '',
      Kelurahan_Asal: !isOwnerOnly ? formData.asalKelurahan : '',
      Kecamatan_Asal: !isOwnerOnly ? formData.asalKecamatan : '',
      KabKota_Asal: !isOwnerOnly ? formData.asalKabKota : '',
      Provinsi_Asal: !isOwnerOnly ? formData.asalProvinsi : ''
    });

    if (formData.mode === 'baru' || !isAdminAccess) {
      let hpPemilikAkun = hpKepalaAtauPemilik;
      let namaPemilikAkun = pinRecord.nama || formData.nama;
      if (!isOwnerOnly && formData.anggotaList.length > 0) {
        const matchAng = formData.anggotaList.find(a => String(a.nik).trim() === cleanNikAkses);
        if (matchAng) {
          namaPemilikAkun = matchAng.nama || namaPemilikAkun;
          if (matchAng.hpAnggota) hpPemilikAkun = normalisasiNoHP(matchAng.hpAnggota);
        }
      }
      saveWargaSecurityRecord(cleanNikAkses, hpPemilikAkun, cleanKK, namaPemilikAkun, cleanPIN, timestamp);
    }

    const rowsAngHapus = bacaTabelByHeader(sheetAnggota).filter(a => a['Nomor_KK_Utama'] === cleanKK);
    for (let j = rowsAngHapus.length - 1; j >= 0; j--) {
      sheetAnggota.deleteRow(rowsAngHapus.at(j)._rowNum);
    }

    if (!isOwnerOnly && jumlahAnggota > 0) {
      const listObjAnggota = formData.anggotaList.map(item => {
        let ktpUrl = item.existingKtpUrl || '';
        if (item.ktpFileData && item.ktpFileName) {
          ktpUrl = uploadBase64File(folder, item.ktpFileData, item.ktpFileName, `KTP_${formData.blok}-${formData.noRumah}_${item.nik}_${item.nama}`);
        }
        let kkAngUrl = item.existingKkAnggotaUrl || '';
        if (item.kkAnggotaFileData && item.kkAnggotaFileName) {
          kkAngUrl = uploadBase64File(folder, item.kkAnggotaFileData, item.kkAnggotaFileName, `KK_Anggota_${formData.blok}-${formData.noRumah}_${item.nik}_${item.nama}`);
        }
        const bedaKK = (item.kkAnggota && String(item.kkAnggota).trim() !== cleanKK);
        return {
          Timestamp: timestamp, Nomor_KK_Utama: "'" + cleanKK, Blok: formData.blok,
          No_Rumah: "'" + String(formData.noRumah).trim(), NIK: "'" + String(item.nik).trim(),
          No_KK_Anggota: item.kkAnggota ? "'" + String(item.kkAnggota).trim() : '',
          Nama_Lengkap: item.nama, Jenis_Kelamin: item.jk, Tempat_Lahir: item.tempatLahir,
          Tanggal_Lahir: "'" + String(item.tglLahir).trim(), Hubungan: item.hubungan, Pekerjaan: item.pekerjaan,
          No_HP_Anggota: item.hpAnggota ? "'" + normalisasiNoHP(item.hpAnggota) : '',
          Link_File_KTP: ktpUrl, Link_KK_Anggota: bedaKK ? kkAngUrl : '',
          Alamat_Asal: bedaKK ? (item.asalAlamat || '') : '',
          RT_Asal: bedaKK && item.asalRT ? "'" + String(item.asalRT).trim() : '',
          RW_Asal: bedaKK && item.asalRW ? "'" + String(item.asalRW).trim() : '',
          Kelurahan_Asal: bedaKK ? (item.asalKelurahan || '') : '',
          Kecamatan_Asal: bedaKK ? (item.asalKecamatan || '') : '',
          KabKota_Asal: bedaKK ? (item.asalKabKota || '') : '',
          Provinsi_Asal: bedaKK ? (item.asalProvinsi || '') : ''
        };
      });
      simpanBanyakBarisByHeader(sheetAnggota, listObjAnggota);
    }

    const jenisAksi = (rowIndexKK > 0) ? 'Update Data Warga' : 'Input Data Warga Baru';
    const detailAksi = `Blok ${formData.blok}-${formData.noRumah} (${formData.nama} • ${formData.hunian}) • ${jumlahAnggota} anggota`;
    catatLogPerubahan(nikPelaku, namaPelaku, peranPelaku, jenisAksi, cleanKK, detailAksi);

    return {
      success: true,
      message: rowIndexKK > 0 ? `Data berhasil diperbarui!` : `Data warga berhasil disimpan! Anda dapat masuk menggunakan NIK (${cleanNikAkses}) atau No. HP terdaftar beserta PIN (${cleanPIN}).`
    };
  } catch (error) {
    return { success: false, message: 'Terjadi kesalahan: ' + error.toString() };
  }
}

function ubahPinWarga(identitasInput, pinLama, pinBaru) {
  const cleanOldPin = String(pinLama || '').trim();
  const cleanNewPin = String(pinBaru || '').trim();
  if (!/^\d{6}$/.test(cleanOldPin) || !/^\d{6}$/.test(cleanNewPin)) {
    return { success: false, message: 'PIN Lama dan PIN Baru wajib 6 digit angka.' };
  }
  const pinRecord = getWargaByNikOrHpFromSecurity(identitasInput);
  if (!pinRecord.found) return { success: false, message: 'NIK atau Nomor HP tidak ditemukan di database keamanan.' };

  if (cleanOldPin === pinRecord.pin) {
    const timestamp = Utilities.formatDate(new Date(), "Asia/Jakarta", "dd/MM/yyyy HH:mm:ss");
    saveWargaSecurityRecord(pinRecord.nik, pinRecord.noHp, pinRecord.noKK, pinRecord.nama, cleanNewPin, timestamp);
    catatLogPerubahan(pinRecord.nik, pinRecord.nama, 'Warga', 'Ubah PIN Mandiri', pinRecord.noKK, 'Warga mengubah PIN akses pribadi');
    return { success: true, message: 'PIN Keamanan berhasil diubah! Silakan gunakan NIK / No. HP & PIN baru Anda.' };
  } else {
    return { success: false, message: 'PIN Lama tidak cocok! Jika lupa PIN, hubungi pengurus Kependudukan atau Super Admin.' };
  }
}

function resetPinWargaOlehAdmin(authNik, authPin, targetNik, targetHp, targetKK, namaWarga, pinBaru) {
  const auth = verifikasiAdmin(authNik, authPin);
  if (!auth.valid || !auth.canWarga) return { success: false, message: 'Akses ditolak! Hanya Super Admin atau Kependudukan yang dapat mereset PIN warga.' };
  const cleanTargetNik = String(targetNik || '').trim();
  const cleanTargetKK = String(targetKK || '').trim();
  const cleanNewPin = String(pinBaru || '').trim();
  if (!/^\d{16}$/.test(cleanTargetNik)) return { success: false, message: 'NIK warga harus 16 digit angka.' };
  if (!/^\d{6}$/.test(cleanNewPin)) return { success: false, message: 'PIN baru harus 6 digit angka.' };

  const existing = getWargaByNikOrHpFromSecurity(cleanTargetNik);
  const hpFinal = targetHp ? normalisasiNoHP(targetHp) : existing.noHp;
  const timestamp = Utilities.formatDate(new Date(), "Asia/Jakarta", "dd/MM/yyyy HH:mm:ss");
  saveWargaSecurityRecord(cleanTargetNik, hpFinal, cleanTargetKK, namaWarga || 'Warga Patra Grande', cleanNewPin, timestamp);
  catatLogPerubahan(auth.nik, auth.nama, `Pengurus (${auth.role})`, 'Reset PIN Warga', cleanTargetKK, `Mereset PIN untuk NIK ${cleanTargetNik} (${namaWarga})`);
  return { success: true, message: `PIN untuk NIK ${cleanTargetNik} (${namaWarga}) berhasil diatur menjadi ${cleanNewPin}!` };
}
