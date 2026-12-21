function normalisasiNoRumah_(no) {
  return String(no || '').replace(/^'/, '').trim().padStart(2, '0');
}

function cocokRumah_(rowBlok, rowNoRumah, targetBlok, targetNoRumah) {
  return String(rowBlok || '').trim().toUpperCase() === String(targetBlok || '').trim().toUpperCase() &&
         normalisasiNoRumah_(rowNoRumah) === normalisasiNoRumah_(targetNoRumah);
}

function isStatusOwnerOnly_(statusHunian) {
  const s = String(statusHunian || '').trim().toLowerCase();
  if (!s) return false;
  const listH = getMasterHunianData();
  const found = listH.find(h => h.nama.toLowerCase() === s);
  return found ? Boolean(found.isOwnerOnly) : s.startsWith('pemilik rumah');
}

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

function getOrCreatePendingWargaSheet_(ss) {
  let sheet = ss.getSheetByName(SHEET_PENDING_WARGA);
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_PENDING_WARGA);
    sheet.appendRow([
      'ID_Pengajuan', 'Timestamp', 'NIK_Pengaju', 'Nama_Pengaju', 'Nomor_KK',
      'Blok', 'No_Rumah', 'Ringkasan_Perubahan', 'Payload_JSON',
      'Status_Verifikasi', 'Verifikator', 'Catatan_Admin'
    ]);
    sheet.getRange(1, 1, 1, 12).setFontWeight('bold');
  }
  return sheet;
}

function getWargaByNikOrHpFromSecurity(identitasInput) {
  const idParsed = klasifikasiIdentitasLogin(identitasInput);
  if (!idParsed.valid) return { found: false, rowIndex: -1, nik: '', noHp: '', noKK: '', nama: '', pin: '', blok: '', noRumah: '' };

  const rows = bacaTabelByHeader(getOrCreatePinWargaSheet());
  for (const r of rows) {
    const dbNik = r['NIK'] || '';
    const dbHp = normalisasiNoHP(r['No_HP']);
    const cocok = (idParsed.tipe === 'NIK' && dbNik === idParsed.nilai) || (idParsed.tipe === 'HP' && dbHp === idParsed.nilai);
    if (cocok) {
      let dbPin = r['PIN_Akses'] || '';
      if (/^\d{1,5}$/.test(dbPin)) dbPin = dbPin.padStart(6, '0');
      return {
        found: true, rowIndex: r._rowNum, nik: dbNik, noHp: dbHp,
        noKK: r['Nomor_KK'] || '', nama: r['Nama_Warga'] || '', pin: dbPin,
        blok: r['Blok'] || '', noRumah: r['No_Rumah'] ? normalisasiNoRumah_(r['No_Rumah']) : ''
      };
    }
  }

  if (idParsed.tipe === 'HP') {
    const ssWarga = getWargaSpreadsheet();
    const foundAng = bacaTabelByHeader(ssWarga.getSheetByName(SHEET_ANGGOTA))
      .find(a => normalisasiNoHP(a['No_HP_Anggota']) === idParsed.nilai);
    if (foundAng && foundAng['NIK']) {
      return getWargaByNikOrHpFromSecurity(foundAng['NIK']);
    }
  }

  return { found: false, rowIndex: -1, nik: '', noHp: '', noKK: '', nama: '', pin: '', blok: '', noRumah: '' };
}

function saveWargaSecurityRecord(cleanNik, cleanHp, cleanKK, namaWarga, pinBaru, timestamp, blok, noRumah) {
  const sheetPin = getOrCreatePinWargaSheet();
  const rows = bacaTabelByHeader(sheetPin);
  const normHp = normalisasiNoHP(cleanHp);
  const normRumah = noRumah ? normalisasiNoRumah_(noRumah) : '';

  let foundRow = -1;
  for (const r of rows) {
    if (r['NIK'] === cleanNik) {
      const rBlok = r['Blok'] || '';
      const rRumah = r['No_Rumah'] ? normalisasiNoRumah_(r['No_Rumah']) : '';
      if (!rBlok || !blok || cocokRumah_(rBlok, rRumah, blok, normRumah)) {
        foundRow = r._rowNum;
      }
    } else if (normHp && normalisasiNoHP(r['No_HP']) === normHp) {
      throw new Error(`Nomor HP ${normHp} sudah digunakan oleh NIK lain (${r['NIK']}). Gunakan Nomor HP pribadi yang berbeda.`);
    }
  }

  const dataSimpan = {
    NIK: "'" + cleanNik,
    No_HP: normHp ? "'" + normHp : '',
    Nomor_KK: "'" + cleanKK,
    Nama_Warga: namaWarga,
    PIN_Akses: "'" + pinBaru,
    Terakhir_Diubah: timestamp
  };

  if (blok) dataSimpan.Blok = blok;
  if (normRumah) dataSimpan.No_Rumah = "'" + normRumah;

  simpanBarisByHeader(sheetPin, foundRow, dataSimpan);
}

function cariDataKKByNik(identitasInput, pinInput, nikAdminInput, targetBlokPilih, targetNoRumahPilih) {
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
  const rowsKKAll = bacaTabelByHeader(sheetKK);
  const targetNik = pinRecord.nik || String(identitasInput || '').trim();

  const kandidatRumah = [];
  const tambahKandidat = (kkObj) => {
    if (!kkObj) return;
    const noPad = normalisasiNoRumah_(kkObj['No_Rumah']);
    const isOwner = isStatusOwnerOnly_(kkObj['Status_Hunian']);
    const sudahAda = kandidatRumah.some(
      x => cocokRumah_(x['Blok'], x['No_Rumah'], kkObj['Blok'], noPad) &&
           isStatusOwnerOnly_(x['Status_Hunian']) === isOwner &&
           x['Nomor_KK'] === kkObj['Nomor_KK']
    );
    if (!sudahAda) kandidatRumah.push(kkObj);
  };

  bacaTabelByHeader(getOrCreatePinWargaSheet()).filter(p => p['NIK'] === targetNik).forEach(p => {
    if (p['Blok'] && p['No_Rumah']) {
      const diRumahItu = rowsKKAll.filter(k => cocokRumah_(k['Blok'], k['No_Rumah'], p['Blok'], p['No_Rumah']));
      if (diRumahItu.length === 1) {
        tambahKandidat(diRumahItu[0]);
      } else if (diRumahItu.length > 1) {
        const spesifik = diRumahItu.find(k => k['Nomor_KK'] === p['Nomor_KK'] || k['Nomor_KK'] === targetNik);
        if (spesifik) tambahKandidat(spesifik);
      }
    } else if (p['Nomor_KK']) {
      rowsKKAll.filter(k => k['Nomor_KK'] === p['Nomor_KK']).forEach(k => tambahKandidat(k));
    }
  });

  rowsAnggotaAll.filter(a => a['NIK'] === targetNik).forEach(a => {
    tambahKandidat(rowsKKAll.find(k => k['Nomor_KK'] === a['Nomor_KK_Utama'] && cocokRumah_(k['Blok'], k['No_Rumah'], a['Blok'], a['No_Rumah'])));
  });

  rowsKKAll.filter(k => k['Nomor_KK'] === targetNik).forEach(k => tambahKandidat(k));

  if (kandidatRumah.length === 0) {
    return { found: false, message: 'Data rumah/keluarga untuk akun tersebut tidak ditemukan.' };
  }

  let foundKK = null;
  if (targetBlokPilih && targetNoRumahPilih) {
    foundKK = kandidatRumah.find(k => cocokRumah_(k['Blok'], k['No_Rumah'], targetBlokPilih, targetNoRumahPilih));
  } else if (kandidatRumah.length > 1) {
    return {
      found: false,
      multipleHouses: true,
      daftarRumah: kandidatRumah.map(k => ({
        blok: k['Blok'],
        noRumah: normalisasiNoRumah_(k['No_Rumah']),
        hunian: k['Status_Hunian'] || '',
        nama: k['Nama_Kepala_Keluarga'] || ''
      })),
      message: 'Akun Anda terhubung dengan lebih dari 1 unit rumah. Silakan pilih unit rumah yang ingin dibuka.'
    };
  } else {
    foundKK = kandidatRumah[0];
  }

  if (!foundKK) return { found: false, message: 'Data unit rumah yang dipilih tidak ditemukan.' };

  const targetKK = foundKK['Nomor_KK'];
  const rumahBlok = foundKK['Blok'] || '';
  const rumahNo = normalisasiNoRumah_(foundKK['No_Rumah']);

  const headerResult = {
    nikPemilikAkun: targetNik, nomorKK: targetKK,
    blok: rumahBlok, noRumah: rumahNo,
    nama: foundKK['Nama_Kepala_Keluarga'] || '', hunian: foundKK['Status_Hunian'] || '',
    ktp: foundKK['Status_KTP'] || '', hp: foundKK['No_HP'] || '',
    keterangan: foundKK['Keterangan'] || '',
    asalAlamat: foundKK['Alamat_Asal'] || '', asalRT: foundKK['RT_Asal'] || '',
    asalRW: foundKK['RW_Asal'] || '', asalKelurahan: foundKK['Kelurahan_Asal'] || '',
    asalKecamatan: foundKK['Kecamatan_Asal'] || '', asalKabKota: foundKK['KabKota_Asal'] || '',
    asalProvinsi: foundKK['Provinsi_Asal'] || ''
  };

  const anggotaList = rowsAnggotaAll
    .filter(a => a['Nomor_KK_Utama'] === targetKK && cocokRumah_(a['Blok'], a['No_Rumah'], rumahBlok, rumahNo))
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

  let pendingInfo = null;
  try {
    const sheetPend = ss.getSheetByName(SHEET_PENDING_WARGA);
    if (sheetPend) {
      const pendObj = bacaTabelByHeader(sheetPend).find(
        p => p['NIK_Pengaju'] === targetNik &&
             cocokRumah_(p['Blok'], p['No_Rumah'], rumahBlok, rumahNo) &&
             (p['Status_Verifikasi'] || '') === 'Menunggu Verifikasi'
      );
      if (pendObj) {
        pendingInfo = {
          idPengajuan: pendObj['ID_Pengajuan'],
          waktu: pendObj['Timestamp'],
          ringkasan: pendObj['Ringkasan_Perubahan'] || '-'
        };
      }
    }
  } catch (e) {}

  return {
    found: true, isAdmin: isAdminAccess, adminInfo: isAdminAccess ? `${adminCheck.nama} - ${adminCheck.role}` : '',
    pendingUpdate: pendingInfo,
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
    const targetBlok = String(formData.blok || '').trim();
    const targetNoRumah = normalisasiNoRumah_(formData.noRumah);
    const timestamp = Utilities.formatDate(new Date(), "Asia/Jakarta", "dd/MM/yyyy HH:mm:ss");
    
    if (!/^\d{16}$/.test(cleanKK)) return { success: false, message: 'Nomor KK / KTP Utama harus 16 digit angka.' };
    if (!/^\d{6}$/.test(cleanPIN)) return { success: false, message: 'PIN harus 6 digit angka.' };
    if (!targetBlok || !formData.noRumah) return { success: false, message: 'Blok dan Nomor Rumah wajib dipilih.' };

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

    const rowsKKAll = bacaTabelByHeader(sheetKK);
    const rowsAngAll = bacaTabelByHeader(sheetAnggota);
    const isOwnerOnly = Boolean(formData.isOwnerOnly);
    const semuaDiRumahItu = rowsKKAll.filter(k => cocokRumah_(k['Blok'], k['No_Rumah'], targetBlok, targetNoRumah));

    let existingKKObj = null;
    if (formData.mode === 'update') {
      existingKKObj = semuaDiRumahItu.find(k => k['Nomor_KK'] === cleanKK) ||
                      semuaDiRumahItu.find(k => k['Nomor_KK'] === cleanNikAkses) ||
                      (semuaDiRumahItu.length === 1 ? semuaDiRumahItu[0] : null);
      if (!existingKKObj) {
        return { success: false, message: `Data hunian untuk rumah Blok ${targetBlok}-${targetNoRumah} tidak ditemukan.` };
      }
    } else {
      const bentrokTipeSama = semuaDiRumahItu.find(k => isStatusOwnerOnly_(k['Status_Hunian']) === isOwnerOnly);
      if (bentrokTipeSama) {
        const labelTipe = isOwnerOnly ? 'Pemilik Rumah Non-Domisili' : 'Penghuni / Keluarga Berdomisili';
        return {
          success: false,
          message: `Rumah Blok ${targetBlok}-${targetNoRumah} sudah memiliki data ${labelTipe} atas nama ${bentrokTipeSama['Nama_Kepala_Keluarga']}. Gunakan mode Update jika ingin memperbarui.`
        };
      }
    }

    const rowIndexKK = existingKKObj ? existingKKObj._rowNum : -1;
    const existingFileUrl = existingKKObj ? existingKKObj['Link_File_KK'] : '';
    const oldKK = existingKKObj ? existingKKObj['Nomor_KK'] : cleanKK;

    if (formData.mode === 'update' && !isAdminAccess) {
      const sheetPendCek = getOrCreatePendingWargaSheet_(ss);
      const sudahAdaPending = bacaTabelByHeader(sheetPendCek).find(
        p => p['NIK_Pengaju'] === cleanNikAkses &&
             cocokRumah_(p['Blok'], p['No_Rumah'], targetBlok, targetNoRumah) &&
             (p['Status_Verifikasi'] || '') === 'Menunggu Verifikasi'
      );
      if (sudahAdaPending) {
        return {
          success: false,
          message: `Masih ada pengajuan perubahan (${sudahAdaPending['ID_Pengajuan']}) yang menunggu verifikasi Admin Kependudukan. Batalkan pengajuan tersebut terlebih dahulu jika ingin mengirim perubahan baru.`
        };
      }
    }

    if (!isOwnerOnly && Array.isArray(formData.anggotaList)) {
      for (const ang of formData.anggotaList) {
        const nikAng = String(ang.nik || '').trim();
        if (!nikAng) continue;
        const bentrokRumahLain = rowsAngAll.find(a => a['NIK'] === nikAng && !cocokRumah_(a['Blok'], a['No_Rumah'], targetBlok, targetNoRumah));
        if (bentrokRumahLain) {
          return {
            success: false,
            message: `NIK ${nikAng} (${ang.nama}) sudah tercatat berdomisili di rumah Blok ${bentrokRumahLain['Blok']}-${normalisasiNoRumah_(bentrokRumahLain['No_Rumah'])}. Hapus terlebih dahulu dari data rumah sebelumnya jika pindah.`
          };
        }
      }
    }

    const folder = DriveApp.getFolderById(getAppConfig().WARGA_FOLDER_ID);
    let fileUrl = existingFileUrl;
    if (formData.fileData && formData.fileName) {
      const prefixDoc = isOwnerOnly ? 'KTP_Pemilik' : 'KK';
      fileUrl = uploadBase64File(folder, formData.fileData, formData.fileName, `${prefixDoc}_${targetBlok}-${targetNoRumah}_${cleanKK}_${formData.nama}`);
    }
    formData.uploadedFileUrl = fileUrl;
    formData.oldNomorKK = oldKK;
    delete formData.fileData;

    if (!isOwnerOnly && Array.isArray(formData.anggotaList)) {
      formData.anggotaList = formData.anggotaList.map(item => {
        let ktpUrl = item.existingKtpUrl || '';
        if (item.ktpFileData && item.ktpFileName) {
          ktpUrl = uploadBase64File(folder, item.ktpFileData, item.ktpFileName, `KTP_${targetBlok}-${targetNoRumah}_${item.nik}_${item.nama}`);
        }
        let kkAngUrl = item.existingKkAnggotaUrl || '';
        if (item.kkAnggotaFileData && item.kkAnggotaFileName) {
          kkAngUrl = uploadBase64File(folder, item.kkAnggotaFileData, item.kkAnggotaFileName, `KK_Anggota_${targetBlok}-${targetNoRumah}_${item.nik}_${item.nama}`);
        }
        const cleanItem = Object.assign({}, item);
        cleanItem.existingKtpUrl = ktpUrl;
        cleanItem.existingKkAnggotaUrl = kkAngUrl;
        delete cleanItem.ktpFileData;
        delete cleanItem.kkAnggotaFileData;
        return cleanItem;
      });
    }

    const nikPelaku = isAdminAccess ? adminCheck.nik : cleanNikAkses;
    const namaPelaku = isAdminAccess ? adminCheck.nama : (pinRecord.nama || formData.nama);
    const peranPelaku = isAdminAccess ? `Pengurus (${adminCheck.role})` : 'Warga';

    if (formData.mode === 'update' && !isAdminAccess) {
      const sheetPend = getOrCreatePendingWargaSheet_(ss);
      const idPengajuan = 'UPD-' + Utilities.formatDate(new Date(), "Asia/Jakarta", "yyyyMMddHHmmss");
      const jmlAng = isOwnerOnly ? 0 : formData.anggotaList.length;
      const ringkasan = `${formData.nama} (${formData.hunian}) • ${jmlAng} anggota` + (formData.keterangan ? ` • Ket: ${formData.keterangan}` : '');

      formData.nikAksesFinal = cleanNikAkses;
      formData.isAdminAccessFinal = false;

      simpanBarisByHeader(sheetPend, -1, {
        ID_Pengajuan: idPengajuan,
        Timestamp: timestamp,
        NIK_Pengaju: "'" + cleanNikAkses,
        Nama_Pengaju: namaPelaku,
        Nomor_KK: "'" + cleanKK,
        Blok: targetBlok,
        No_Rumah: "'" + targetNoRumah,
        Ringkasan_Perubahan: ringkasan,
        Payload_JSON: JSON.stringify(formData),
        Status_Verifikasi: 'Menunggu Verifikasi',
        Verifikator: '-',
        Catatan_Admin: '-'
      });

      catatLogPerubahan(cleanNikAkses, namaPelaku, 'Warga', 'Ajukan Update Data Warga', cleanKK, `Menunggu verifikasi admin (${idPengajuan}) • Blok ${targetBlok}-${targetNoRumah}`);

      return {
        success: true,
        isPendingVerification: true,
        message: `Pengajuan perubahan data (ID: ${idPengajuan}) berhasil dikirim! Perubahan pada Blok ${targetBlok}-${targetNoRumah} akan aktif setelah diverifikasi oleh Admin Kependudukan.`
      };
    }

    formData.nikAksesFinal = cleanNikAkses;
    formData.isAdminAccessFinal = isAdminAccess;
    return eksekusiSimpanDataWarga_(ss, formData, nikPelaku, namaPelaku, peranPelaku, timestamp);
  } catch (error) {
    return { success: false, message: 'Terjadi kesalahan: ' + error.toString() };
  }
}

function eksekusiSimpanDataWarga_(ss, formData, nikPelaku, namaPelaku, peranPelaku, timestamp) {
  const sheetKK = ss.getSheetByName(SHEET_KK);
  const sheetAnggota = ss.getSheetByName(SHEET_ANGGOTA);

  const cleanKK = String(formData.nomorKK || '').trim();
  const oldKK = String(formData.oldNomorKK || cleanKK).trim();
  const cleanPIN = String(formData.pin || '').trim();
  const targetBlok = String(formData.blok || '').trim();
  const targetNoRumah = normalisasiNoRumah_(formData.noRumah);
  const isOwnerOnly = Boolean(formData.isOwnerOnly);
  const cleanNikAkses = String(formData.nikAksesFinal || formData.nikAkses || '').trim();
  const isAdminAccess = Boolean(formData.isAdminAccessFinal);

  const rowsKKAll = bacaTabelByHeader(sheetKK);
  const rowsAngAll = bacaTabelByHeader(sheetAnggota);
  const existingKKObj = rowsKKAll.find(k => k['Nomor_KK'] === oldKK && cocokRumah_(k['Blok'], k['No_Rumah'], targetBlok, targetNoRumah)) ||
                        rowsKKAll.find(k => k['Nomor_KK'] === cleanKK && cocokRumah_(k['Blok'], k['No_Rumah'], targetBlok, targetNoRumah));
  const rowIndexKK = existingKKObj ? existingKKObj._rowNum : -1;
  const labelWaktuBackup = `${timestamp} | Oleh: ${nikPelaku} (${namaPelaku})`;

  if (rowIndexKK > 0) {
    const bSheetKK = getOrCreateBackupSheet(ss, BACKUP_KK, sheetKK);
    const rawOldKK = sheetKK.getRange(rowIndexKK, 1, 1, sheetKK.getLastColumn()).getDisplayValues().at(0);
    bSheetKK.appendRow([labelWaktuBackup, ...rawOldKK]);

    const rowsAngLama = rowsAngAll.filter(
      a => (a['Nomor_KK_Utama'] === oldKK || a['Nomor_KK_Utama'] === cleanKK) &&
           cocokRumah_(a['Blok'], a['No_Rumah'], targetBlok, targetNoRumah)
    );
    if (rowsAngLama.length > 0) {
      const bSheetAng = getOrCreateBackupSheet(ss, BACKUP_ANGGOTA, sheetAnggota);
      const lastColAng = sheetAnggota.getLastColumn();
      const backupRows = rowsAngLama.map(a => [labelWaktuBackup, ...sheetAnggota.getRange(a._rowNum, 1, 1, lastColAng).getDisplayValues().at(0)]);
      bSheetAng.getRange(bSheetAng.getLastRow() + 1, 1, backupRows.length, lastColAng + 1).setValues(backupRows);
    }
  }

  const jumlahAnggota = isOwnerOnly ? 0 : (formData.anggotaList ? formData.anggotaList.length : 0);
  const hpKepalaAtauPemilik = isOwnerOnly
    ? normalisasiNoHP(formData.hp)
    : normalisasiNoHP((formData.anggotaList.at(0) && formData.anggotaList.at(0).hpAnggota) || formData.hp);

  simpanBarisByHeader(sheetKK, rowIndexKK, {
    Timestamp: timestamp, Blok: targetBlok, No_Rumah: "'" + targetNoRumah,
    Nomor_KK: "'" + cleanKK, Nama_Kepala_Keluarga: formData.nama, Status_Hunian: formData.hunian,
    Status_KTP: isOwnerOnly ? '-' : 'Sesuai Alamat KK', Jumlah_Anggota: jumlahAnggota,
    No_HP: "'" + hpKepalaAtauPemilik, Link_File_KK: formData.uploadedFileUrl || '', Keterangan: formData.keterangan,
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
    let namaPemilikAkun = formData.nama;
    if (!isOwnerOnly && formData.anggotaList && formData.anggotaList.length > 0) {
      const matchAng = formData.anggotaList.find(a => String(a.nik).trim() === cleanNikAkses);
      if (matchAng) {
        namaPemilikAkun = matchAng.nama || namaPemilikAkun;
        if (matchAng.hpAnggota) hpPemilikAkun = normalisasiNoHP(matchAng.hpAnggota);
      }
    }
    if (cleanNikAkses && cleanPIN) {
      saveWargaSecurityRecord(cleanNikAkses, hpPemilikAkun, cleanKK, namaPemilikAkun, cleanPIN, timestamp, targetBlok, targetNoRumah);
    }
  }

  const rowsAngHapus = bacaTabelByHeader(sheetAnggota).filter(
    a => (a['Nomor_KK_Utama'] === oldKK || a['Nomor_KK_Utama'] === cleanKK) &&
         cocokRumah_(a['Blok'], a['No_Rumah'], targetBlok, targetNoRumah)
  );
  for (let j = rowsAngHapus.length - 1; j >= 0; j--) {
    sheetAnggota.deleteRow(rowsAngHapus.at(j)._rowNum);
  }

  if (!isOwnerOnly && jumlahAnggota > 0) {
    const listObjAnggota = formData.anggotaList.map(item => {
      const bedaKK = (item.kkAnggota && String(item.kkAnggota).trim() !== cleanKK);
      return {
        Timestamp: timestamp, Nomor_KK_Utama: "'" + cleanKK, Blok: targetBlok,
        No_Rumah: "'" + targetNoRumah, NIK: "'" + String(item.nik).trim(),
        No_KK_Anggota: item.kkAnggota ? "'" + String(item.kkAnggota).trim() : '',
        Nama_Lengkap: item.nama, Jenis_Kelamin: item.jk, Tempat_Lahir: item.tempatLahir,
        Tanggal_Lahir: "'" + String(item.tglLahir).trim(), Hubungan: item.hubungan, Pekerjaan: item.pekerjaan,
        No_HP_Anggota: item.hpAnggota ? "'" + normalisasiNoHP(item.hpAnggota) : '',
        Link_File_KTP: item.existingKtpUrl || '', Link_KK_Anggota: bedaKK ? (item.existingKkAnggotaUrl || '') : '',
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
  const detailAksi = `Blok ${targetBlok}-${targetNoRumah} (${formData.nama} • ${formData.hunian}) • ${jumlahAnggota} anggota`;
  catatLogPerubahan(nikPelaku, namaPelaku, peranPelaku, jenisAksi, cleanKK, detailAksi);

  return {
    success: true,
    nik: cleanNikAkses,
    pin: cleanPIN,
    nama: namaPelaku,
    blok: targetBlok,
    noRumah: targetNoRumah,
    message: rowIndexKK > 0 ? `Data warga Blok ${targetBlok}-${targetNoRumah} berhasil diperbarui!` : `Data warga berhasil disimpan! Anda dapat masuk menggunakan NIK (${cleanNikAkses}) atau No. HP terdaftar beserta PIN (${cleanPIN}).`
  };
}

function verifikasiUpdateDataWarga(authNik, authPin, idPengajuan, keputusan, catatanAdmin) {
  const auth = verifikasiAdmin(authNik, authPin);
  if (!auth.valid || !auth.canWarga) {
    return { success: false, message: 'Akses ditolak! Hanya Super Admin atau Kependudukan yang dapat memverifikasi perubahan data warga.' };
  }

  try {
    const ss = getWargaSpreadsheet();
    const sheetPend = getOrCreatePendingWargaSheet_(ss);
    const targetRow = bacaTabelByHeader(sheetPend).find(r => r['ID_Pengajuan'] === String(idPengajuan).trim());
    if (!targetRow) return { success: false, message: 'ID Pengajuan tidak ditemukan.' };
    if (targetRow['Status_Verifikasi'] !== 'Menunggu Verifikasi') {
      return { success: false, message: `Pengajuan ini sudah berstatus "${targetRow['Status_Verifikasi']}".` };
    }

    const waktuVerif = Utilities.formatDate(new Date(), "Asia/Jakarta", "dd/MM/yyyy HH:mm:ss");
    const infoVerifikator = `${auth.nama} (${auth.role} • ${waktuVerif})`;

    if (keputusan === 'Ditolak') {
      simpanBarisByHeader(sheetPend, targetRow._rowNum, {
        Status_Verifikasi: 'Ditolak',
        Verifikator: infoVerifikator,
        Catatan_Admin: catatanAdmin || 'Ditolak oleh Admin Kependudukan'
      });
      catatLogPerubahan(auth.nik, auth.nama, `Pengurus (${auth.role})`, 'Tolak Update Warga', targetRow['Nomor_KK'], `Menolak pengajuan ${idPengajuan}: ${catatanAdmin || '-'}`);
      return { success: true, message: `Pengajuan perubahan data (${idPengajuan}) telah ditolak.` };
    }

    const payload = JSON.parse(targetRow['Payload_JSON']);
    const hasilTerapkan = eksekusiSimpanDataWarga_(
      ss,
      payload,
      auth.nik,
      `${auth.nama} (Verif pengajuan ${targetRow['Nama_Pengaju']})`,
      `Pengurus (${auth.role})`,
      waktuVerif
    );

    if (!hasilTerapkan.success) return hasilTerapkan;

    simpanBarisByHeader(sheetPend, targetRow._rowNum, {
      Status_Verifikasi: 'Disetujui',
      Verifikator: infoVerifikator,
      Catatan_Admin: catatanAdmin || 'Disetujui dan data diperbarui'
    });

    return { success: true, message: `Pengajuan ${idPengajuan} (Blok ${targetRow['Blok']}-${targetRow['No_Rumah']}) berhasil disetujui dan database telah diperbarui!` };
  } catch (error) {
    return { success: false, message: 'Gagal memverifikasi pengajuan: ' + error.toString() };
  }
}

function batalkanPengajuanUpdateWarga(identitasInput, pinInput, idPengajuan) {
  const cleanPIN = String(pinInput || '').trim();
  const pinRecord = getWargaByNikOrHpFromSecurity(identitasInput);
  if (!pinRecord.found || pinRecord.pin !== cleanPIN) {
    return { success: false, message: 'Verifikasi NIK / No. HP atau PIN gagal!' };
  }

  try {
    const ss = getWargaSpreadsheet();
    const sheetPend = getOrCreatePendingWargaSheet_(ss);
    const targetRow = bacaTabelByHeader(sheetPend).find(r => r['ID_Pengajuan'] === String(idPengajuan).trim());
    if (!targetRow) return { success: false, message: 'ID Pengajuan tidak ditemukan.' };
    if (targetRow['Status_Verifikasi'] !== 'Menunggu Verifikasi') {
      return { success: false, message: `Pengajuan ini tidak dapat dibatalkan karena sudah berstatus "${targetRow['Status_Verifikasi']}".` };
    }

    const waktuBatal = Utilities.formatDate(new Date(), "Asia/Jakarta", "dd/MM/yyyy HH:mm:ss");
    simpanBarisByHeader(sheetPend, targetRow._rowNum, {
      Status_Verifikasi: 'Dibatalkan Warga',
      Verifikator: `Dibatalkan mandiri oleh ${pinRecord.nama} (${waktuBatal})`,
      Catatan_Admin: 'Dibatalkan oleh warga sebelum diverifikasi'
    });

    catatLogPerubahan(pinRecord.nik, pinRecord.nama, 'Warga', 'Batalkan Pengajuan Update', targetRow['Nomor_KK'], `Membatalkan pengajuan ${idPengajuan} (Blok ${targetRow['Blok']}-${targetRow['No_Rumah']})`);

    return {
      success: true,
      message: `Pengajuan perubahan (${idPengajuan}) berhasil dibatalkan. Anda sekarang dapat mengubah dan mengirim ulang data warga.`
    };
  } catch (error) {
    return { success: false, message: 'Gagal membatalkan pengajuan: ' + error.toString() };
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
    const sheetPin = getOrCreatePinWargaSheet();
    const rows = bacaTabelByHeader(sheetPin);
    rows.forEach(r => {
      if (r['NIK'] === pinRecord.nik) {
        simpanBarisByHeader(sheetPin, r._rowNum, { PIN_Akses: "'" + cleanNewPin, Terakhir_Diubah: timestamp });
      }
    });
    catatLogPerubahan(pinRecord.nik, pinRecord.nama, 'Warga', 'Ubah PIN Mandiri', pinRecord.noKK, 'Warga mengubah PIN akses pribadi');
    return { success: true, newPin: cleanNewPin, message: 'PIN Keamanan berhasil diubah! Silakan gunakan NIK / No. HP & PIN baru Anda.' };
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
  saveWargaSecurityRecord(cleanTargetNik, hpFinal, cleanTargetKK, namaWarga || 'Warga Patra Grande', cleanNewPin, timestamp, existing.blok, existing.noRumah);
  catatLogPerubahan(auth.nik, auth.nama, `Pengurus (${auth.role})`, 'Reset PIN Warga', cleanTargetKK, `Mereset PIN untuk NIK ${cleanTargetNik} (${namaWarga})`);
  return { success: true, message: `PIN untuk NIK ${cleanTargetNik} (${namaWarga}) berhasil diatur menjadi ${cleanNewPin}!` };
}
