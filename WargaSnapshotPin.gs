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
function cekStatusSnapshotWargaBulanan(authNik, authPin, periodeBulanTahun) {
  const auth = verifikasiAdmin(authNik, authPin);
  if (!auth.valid || !auth.canWarga) return { success: false };
  const cleanPeriode = String(periodeBulanTahun || '').trim();
  const ss = getWargaSpreadsheet();
  const sheetSnap = ss.getSheetByName(SHEET_SNAPSHOT_WARGA);
  if (!sheetSnap) return { success: true, locked: false };
  const matched = bacaTabelByHeader(sheetSnap).filter(r => r['Periode_Snapshot'] === cleanPeriode);
  if (matched.length === 0) return { success: true, locked: false };
  return {
    success: true,
    locked: true,
    count: matched.length,
    waktu: matched[0]['Waktu_Posting'] || '-',
    petugas: matched[0]['Petugas_Posting'] || '-'
  };
}
function eksekusiPostingSnapshotWarga_(ss, sheetKK, sheetAng, cleanPeriode, petugasStr) {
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
  return snapRows.length;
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
    const sudahAda = bacaTabelByHeader(sheetSnap).some(r => r['Periode_Snapshot'] === cleanPeriode);
    if (sudahAda) {
      return {
        success: false,
        message: `Periode ${cleanPeriode} sudah berstatus TERKUNCI (Posted). Klik tombol "🔓 Unposting / Buka Kunci" terlebih dahulu jika ingin merevisi snapshot periode ini.`
      };
    }
    const petugasStr = `${auth.nama} (${auth.role})`;
    const totalUnit = eksekusiPostingSnapshotWarga_(ss, sheetKK, sheetAng, cleanPeriode, petugasStr);
    catatLogPerubahan(auth.nik, auth.nama, `Pengurus (${auth.role})`, 'Posting Snapshot Warga', cleanPeriode, `Mengunci ${totalUnit} data KK/Rumah periode ${cleanPeriode}`);
    return {
      success: true,
      message: `Data kependudukan periode ${cleanPeriode} (${totalUnit} unit KK/Rumah) berhasil di-posting & dikunci sebagai arsip historis!`
    };
  } catch (error) {
    return { success: false, message: 'Gagal mem-posting snapshot data warga: ' + error.toString() };
  }
}

function unpostingSnapshotWargaBulanan(authNik, authPin, periodeBulanTahun, alasanUnpost) {
  const auth = verifikasiAdmin(authNik, authPin);
  if (!auth.valid || !auth.canWarga) {
    return { success: false, message: 'Akses ditolak! Hanya Admin Kependudukan / Super Admin yang berwenang.' };
  }
  const cleanPeriode = String(periodeBulanTahun || '').trim();
  try {
    const ss = getWargaSpreadsheet();
    const sheetSnap = getOrCreateSnapshotWargaSheet_(ss);
    const existingRows = bacaTabelByHeader(sheetSnap);
    let hapusCount = 0;
    for (let i = existingRows.length - 1; i >= 0; i--) {
      if (existingRows[i]['Periode_Snapshot'] === cleanPeriode) {
        sheetSnap.deleteRow(existingRows[i]._rowNum);
        hapusCount++;
      }
    }
    if (hapusCount === 0) {
      return { success: false, message: `Periode ${cleanPeriode} belum pernah di-posting.` };
    }
    catatLogPerubahan(auth.nik, auth.nama, `Pengurus (${auth.role})`, 'Unposting Snapshot Warga', cleanPeriode, `Membuka kunci ${hapusCount} baris arsip ${cleanPeriode}. Alasan: ${alasanUnpost || '-'}`);
    return {
      success: true,
      message: `Kunci arsip kependudukan periode ${cleanPeriode} (${hapusCount} baris) berhasil dibuka (Unposting). Silakan perbaiki data lalu klik Posting Ulang.`
    };
  } catch (error) {
    return { success: false, message: 'Gagal membuka kunci snapshot warga: ' + error.toString() };
  }
}
function exportLaporanWargaBulanan(authNik, authPin, periodeBulanTahun) {
  const auth = verifikasiAdmin(authNik, authPin);
  if (!auth.valid || !auth.canWarga) {
    return { success: false, message: 'Akses ditolak!' };
  }
  const cleanPeriode = String(periodeBulanTahun || '').trim();
  if (!/^(0[1-9]|1[0-2])\/\d{4}$/.test(cleanPeriode)) {
    return { success: false, message: 'Format periode wajib MM/YYYY.' };
  }
  const { ss, sheetKK, sheetAng } = getOrCreateWargaSheets_();
  const sheetSnap = ss.getSheetByName(SHEET_SNAPSHOT_WARGA);
  const snapRows = sheetSnap
    ? bacaTabelByHeader(sheetSnap).filter(r => r['Periode_Snapshot'] === cleanPeriode)
    : [];
  const headers = [
    'Periode', 'Sumber_Data', 'Blok', 'No_Rumah', 'Nomor_KK_KTP',
    'Nama_Kepala_Keluarga_Pemilik', 'Status_Hunian', 'Jumlah_Anggota',
    'No_HP', 'Keterangan', 'Daftar_Anggota_Ringkas'
  ];
  const csvLines = [headers.join(',')];
  let sumberLabel = 'LIVE';
  if (snapRows.length > 0) {
    sumberLabel = 'SNAPSHOT';
    snapRows.forEach(r => {
      csvLines.push([
        `"${cleanPeriode}"`,
        `"SNAPSHOT (${String(r['Waktu_Posting'] || '-').replace(/"/g, '""')})"`,
        `"${r['Blok'] || ''}"`,
        `"${normalisasiNoRumah_(r['No_Rumah'])}"`,
        `"${r['Nomor_KK'] || ''}"`,
        `"${String(r['Nama_Kepala_Keluarga'] || '').replace(/"/g, '""')}"`,
        `"${String(r['Status_Hunian'] || '').replace(/"/g, '""')}"`,
        r['Jumlah_Anggota'] || '0',
        `"${r['No_HP'] || ''}"`,
        `"${String(r['Keterangan'] || '-').replace(/"/g, '""')}"`,
        `"${String(r['Daftar_Anggota_Ringkas'] || '-').replace(/"/g, '""')}"`
      ].join(','));
    });
  } else {
    const listKK = bacaTabelByHeader(sheetKK);
    const listAng = bacaTabelByHeader(sheetAng);
    listKK.forEach(k => {
      const noRumahPad = normalisasiNoRumah_(k['No_Rumah']);
      const angStr = listAng
        .filter(a => a['Nomor_KK_Utama'] === k['Nomor_KK'] && cocokRumah_(a['Blok'], a['No_Rumah'], k['Blok'], noRumahPad))
        .map(a => `${a['Nama_Lengkap']} (${a['NIK']} • ${a['Hubungan']}${a['Agama'] ? ' • ' + a['Agama'] : ''})`).join('; ');
      csvLines.push([
        `"${cleanPeriode}"`,
        `"DATA LIVE"`,
        `"${k['Blok'] || ''}"`,
        `"${noRumahPad}"`,
        `"${k['Nomor_KK'] || ''}"`,
        `"${String(k['Nama_Kepala_Keluarga'] || '').replace(/"/g, '""')}"`,
        `"${String(k['Status_Hunian'] || '').replace(/"/g, '""')}"`,
        k['Jumlah_Anggota'] || '0',
        `"${k['No_HP'] || ''}"`,
        `"${String(k['Keterangan'] || '-').replace(/"/g, '""')}"`,
        `"${String(angStr || '-').replace(/"/g, '""')}"`
      ].join(','));
    });
  }
  catatLogPerubahan(auth.nik, auth.nama, `Pengurus (${auth.role})`, 'Ekspor Data Warga', cleanPeriode, `Ekspor CSV kependudukan periode ${cleanPeriode} (Sumber: ${sumberLabel})`);
  return {
    success: true,
    sumber: sumberLabel,
    fileName: `Data_Kependudukan_PatraGrande_${cleanPeriode.replace('/', '-')}_${sumberLabel}.csv`,
    csvContent: '\uFEFF' + csvLines.join('\n')
  };
}
function autoPostingSnapshotWargaBulananTrigger() {
  const now = new Date();
  let bln = now.getMonth();
  let thn = now.getFullYear();
  if (bln === 0) { bln = 12; thn -= 1; }
  const periodeLalu = String(bln).padStart(2, '0') + '/' + String(thn);
  const { ss, sheetKK, sheetAng } = getOrCreateWargaSheets_();
  const sheetSnap = getOrCreateSnapshotWargaSheet_(ss);
  const sudahAda = bacaTabelByHeader(sheetSnap).some(r => r['Periode_Snapshot'] === periodeLalu);
  if (sudahAda) return;
  const totalUnit = eksekusiPostingSnapshotWarga_(ss, sheetKK, sheetAng, periodeLalu, 'SISTEM OTOMATIS (Trigger Bulanan)');
  catatLogPerubahan('SYSTEM', 'Trigger Otomatis', 'Sistem', 'Auto-Posting Snapshot Warga', periodeLalu, `Mengunci otomatis ${totalUnit} unit KK/Rumah periode ${periodeLalu}`);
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
