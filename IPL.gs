function getOrCreateIplSheet(ssTarget) {
  const ss = ssTarget || getIplSpreadsheet();
  let sheet = ss.getSheetByName(SHEET_IPL);
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_IPL);
    sheet.appendRow([
      'ID_Transaksi', 'Timestamp_Input', 'NIK_Pengaju', 'Nomor_KK', 'Nama_Pembayar',
      'Blok', 'No_Rumah', 'No_WA', 'Tanggal_Transfer', 'Jam_Transfer',
      'Periode_IPL', 'Jumlah_Bulan', 'Metode_Bayar', 'Nominal', 'Keterangan_Warga',
      'Link_Bukti', 'Status_Verifikasi', 'Verifikator', 'Rincian_Split_Pos', 'Saldo_Akhir_Rumah'
    ]);
    sheet.getRange(1, 1, 1, 20).setFontWeight('bold');
  }
  return sheet;
}

function getOrCreateRincianSplitSheet_(ssTarget) {
  const ss = ssTarget || getIplSpreadsheet();
  let sheet = ss.getSheetByName(SHEET_RINCIAN_SPLIT_IPL);
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_RINCIAN_SPLIT_IPL);
    sheet.appendRow([
      'ID_Transaksi', 'Periode_IPL', 'Blok', 'No_Rumah',
      'Nama_Pos', 'Nominal_Pos', 'Verifikator', 'Waktu_Verifikasi'
    ]);
    sheet.getRange(1, 1, 1, 8).setFontWeight('bold');
  }
  return sheet;
}

function getOrCreateSaldoIplSheet_(ssTarget) {
  const ss = ssTarget || getIplSpreadsheet();
  let sheet = ss.getSheetByName(SHEET_SALDO_IPL);
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_SALDO_IPL);
    sheet.appendRow([
      'Blok', 'No_Rumah', 'Saldo_Lebih_Kurang', 'Status_Saldo', 'Terakhir_Diperbarui', 'ID_Transaksi_Terakhir'
    ]);
    sheet.getRange(1, 1, 1, 6).setFontWeight('bold');
  }
  return sheet;
}

function getSaldoRumahIPL_(ssIpl, blok, noRumah) {
  const sheetSaldo = getOrCreateSaldoIplSheet_(ssIpl);
  const rows = bacaTabelByHeader(sheetSaldo);
  const found = rows.find(r => cocokRumah_(r['Blok'], r['No_Rumah'], blok, noRumah));
  return {
    rowNum: found ? found._rowNum : -1,
    saldo: found ? (parseInt(String(found['Saldo_Lebih_Kurang'] || '0').replace(/[^-\d]/g, ''), 10) || 0) : 0
  };
}

function simpanSaldoRumahIPL_(ssIpl, blok, noRumah, saldoBaru, idTrx, timestamp) {
  const sheetSaldo = getOrCreateSaldoIplSheet_(ssIpl);
  const info = getSaldoRumahIPL_(ssIpl, blok, noRumah);
  const noPad = normalisasiNoRumah_(noRumah);
  const statusStr = saldoBaru > 0 ? 'Lebih Bayar' : (saldoBaru < 0 ? 'Kurang Bayar' : 'Lunas');
  simpanBarisByHeader(sheetSaldo, info.rowNum, {
    Blok: String(blok).trim().toUpperCase(),
    No_Rumah: "'" + noPad,
    Saldo_Lebih_Kurang: saldoBaru,
    Status_Saldo: statusStr,
    Terakhir_Diperbarui: timestamp,
    ID_Transaksi_Terakhir: idTrx
  });
}

function cekStatusDomisiliRumah_(blok, noRumah) {
  try {
    const ssWarga = getWargaSpreadsheet();
    const rowsKK = bacaTabelByHeader(ssWarga.getSheetByName(SHEET_KK));
    const diRumah = rowsKK.filter(k => cocokRumah_(k['Blok'], k['No_Rumah'], blok, noRumah));
    if (diRumah.length === 0) return { isDomisili: true, adaPenyewa: false, ketHunian: 'Belum Terdata', namaUtama: '', hpUtama: '', nomorKK: '' };
    const penghuniAktif = diRumah.find(k => !isStatusOwnerOnly_(k['Status_Hunian'])) || diRumah[0];
    const adaPenyewa = diRumah.some(k => String(k['Status_Hunian'] || '').toLowerCase().includes('kontrak') || String(k['Status_Hunian'] || '').toLowerCase().includes('sewa'));
    return {
      isDomisili: diRumah.some(k => !isStatusOwnerOnly_(k['Status_Hunian'])),
      adaPenyewa: adaPenyewa,
      ketHunian: diRumah.map(k => k['Status_Hunian']).join(' + '),
      namaUtama: penghuniAktif['Nama_Kepala_Keluarga'] || '',
      hpUtama: penghuniAktif['No_HP'] || '',
      nomorKK: penghuniAktif['Nomor_KK'] || ''
    };
  } catch (e) {
    return { isDomisili: true, adaPenyewa: false, ketHunian: '-', namaUtama: '', hpUtama: '', nomorKK: '' };
  }
}

function getInfoPenghuniRumahUntukIpl(authNik, authPin, blok, noRumah) {
  const auth = verifikasiAdmin(authNik, authPin);
  if (!auth.valid || !auth.canIpl) return { success: false };
  const info = cekStatusDomisiliRumah_(blok, noRumah);
  return { success: true, nama: info.namaUtama, noHp: info.hpUtama, ketHunian: info.ketHunian };
}

function cekHakAksesIplWarga(identitasInput, pinInput, targetBlok, targetNoRumah) {
  const cleanPin = String(pinInput || '').trim();
  const adminCheck = verifikasiAdmin(identitasInput, cleanPin);
  if (adminCheck.valid && adminCheck.canIpl) return { success: true, bolehBayar: true, message: '' };

  const pinRecord = getWargaByNikOrHpFromSecurity(identitasInput);
  if (!pinRecord.found || pinRecord.pin !== cleanPin) return { success: false, bolehBayar: false, message: 'Verifikasi akun gagal.' };

  const blok = targetBlok || pinRecord.blok;
  const noRumah = targetNoRumah || pinRecord.noRumah;
  if (!blok || !noRumah) return { success: true, bolehBayar: true, message: '' };

  const ssWarga = getWargaSpreadsheet();
  const rowsKK = bacaTabelByHeader(ssWarga.getSheetByName(SHEET_KK));
  const diRumah = rowsKK.filter(k => cocokRumah_(k['Blok'], k['No_Rumah'], blok, noRumah));

  const penyewaObj = diRumah.find(k => !isStatusOwnerOnly_(k['Status_Hunian']));
  const pemilikNonDomObj = diRumah.find(k => isStatusOwnerOnly_(k['Status_Hunian']) && k['Nomor_KK'] === pinRecord.nik);

  if (penyewaObj && pemilikNonDomObj) {
    return {
      success: true, bolehBayar: false,
      message: `Kewajiban pembayaran IPL unit Blok ${blok}-${normalisasiNoRumah_(noRumah)} saat ini ditanggung oleh Penyewa aktif (${penyewaObj['Nama_Kepala_Keluarga']}). Anda tetap dapat memantau seluruh riwayat pembayaran IPL unit rumah ini di bawah.`
    };
  }
  return { success: true, bolehBayar: true, message: '' };
}

function tambahBulanPeriode_(periodeMMYYYY, tambahBulan) {
  const parts = String(periodeMMYYYY || '').split('/');
  if (parts.length !== 2) return periodeMMYYYY;
  let mm = parseInt(parts[0], 10);
  let yyyy = parseInt(parts[1], 10);
  mm += tambahBulan;
  while (mm > 12) { mm -= 12; yyyy += 1; }
  while (mm < 1) { mm += 12; yyyy -= 1; }
  return String(mm).padStart(2, '0') + '/' + String(yyyy);
}

function getNextPeriodeIPL(blok, noRumah) {
  const ssIpl = getIplSpreadsheet();
  const sheetIpl = ssIpl.getSheetByName(SHEET_IPL);
  const now = new Date();
  const defaultBulan = String(now.getMonth() + 1).padStart(2, '0');
  const defaultTahun = String(now.getFullYear());

  const masterPosList = getMasterPosIPLData();
  const infoHunian = (blok && noRumah) ? cekStatusDomisiliRumah_(blok, noRumah) : { isDomisili: true };
  let tarifBulanan = 0;
  masterPosList.forEach(pos => {
    if (pos.periodeBerlaku === 'RUTIN') {
      const okHunian = (pos.hunianScope === 'SEMUA') ||
                       (pos.hunianScope === 'DOMISILI' && infoHunian.isDomisili) ||
                       (pos.hunianScope === 'NON_DOMISILI' && !infoHunian.isDomisili);
      if (okHunian) tarifBulanan += pos.nominalDefault;
    }
  });

  if (!sheetIpl || !blok || !noRumah) {
    return { bulan: defaultBulan, tahun: defaultTahun, saldoRumah: 0, tarifBulanan: tarifBulanan, periodeTerakhir: '', info: 'Belum ada riwayat pembayaran, disarankan periode bulan berjalan.' };
  }

  const namaPosRutinSet = new Set(
    masterPosList.filter(p => p.periodeBerlaku === 'RUTIN').map(p => p.namaPos.toLowerCase())
  );

  const idTrxInsidentilSaja = new Set();
  const sheetSplit = ssIpl.getSheetByName(SHEET_RINCIAN_SPLIT_IPL);
  if (sheetSplit) {
    const splitByTrx = {};
    bacaTabelByHeader(sheetSplit)
      .filter(s => cocokRumah_(s['Blok'], s['No_Rumah'], blok, noRumah))
      .forEach(s => {
        const idT = s['ID_Transaksi'];
        if (!splitByTrx[idT]) splitByTrx[idT] = [];
        splitByTrx[idT].push({
          pos: String(s['Nama_Pos'] || '').toLowerCase(),
          nom: parseInt(String(s['Nominal_Pos'] || '0').replace(/\D/g, ''), 10) || 0
        });
      });

    Object.entries(splitByTrx).forEach(([idT, items]) => {
      const adaPosRutinTerbayar = items.some(it => it.nom > 0 && namaPosRutinSet.has(it.pos));
      if (!adaPosRutinTerbayar && items.length > 0) idTrxInsidentilSaja.add(idT);
    });
  }

  const rows = bacaTabelByHeader(sheetIpl).filter(
    r => cocokRumah_(r['Blok'], r['No_Rumah'], blok, noRumah) &&
         r['Status_Verifikasi'] !== 'Ditolak' &&
         !idTrxInsidentilSaja.has(r['ID_Transaksi']) &&
         !String(r['Rincian_Split_Pos'] || '').includes('[Insidentil Saja]')
  );

  let maxVal = -1;
  let maxPeriodeAkhir = '';
  rows.forEach(r => {
    const pRaw = r['Periode_IPL'] || '';
    const jmlBln = parseInt(r['Jumlah_Bulan'] || '1', 10) || 1;
    const matchAwal = pRaw.match(/(\d{2})\/(\d{4})/);
    if (matchAwal) {
      const awalStr = `${matchAwal[1]}/${matchAwal[2]}`;
      let akhirStr = jmlBln > 1 ? tambahBulanPeriode_(awalStr, jmlBln - 1) : awalStr;
      if (pRaw.includes('(Pelunasan) +')) {
        const allMatches = pRaw.match(/(\d{2})\/(\d{4})/g);
        if (allMatches && allMatches.length >= 2) akhirStr = allMatches[allMatches.length - 1];
      }
      const pAkhir = akhirStr.split('/');
      const val = parseInt(pAkhir[1], 10) * 100 + parseInt(pAkhir[0], 10);
      if (val > maxVal) { maxVal = val; maxPeriodeAkhir = akhirStr; }
    }
  });

  const saldoRumah = getSaldoRumahIPL_(ssIpl, blok, noRumah).saldo;

  if (maxVal === -1) {
    return { bulan: defaultBulan, tahun: defaultTahun, saldoRumah: saldoRumah, tarifBulanan: tarifBulanan, periodeTerakhir: '', info: 'Belum ada riwayat pembayaran IPL rutin, disarankan periode bulan berjalan.' };
  }

  if (saldoRumah < 0) {
    const pKurang = maxPeriodeAkhir.split('/');
    return {
      bulan: pKurang[0],
      tahun: pKurang[1],
      saldoRumah: saldoRumah,
      tarifBulanan: tarifBulanan,
      periodeTerakhir: maxPeriodeAkhir,
      info: `⚠️ Status Saldo Rumah masih Kurang Bayar Rp ${Math.abs(saldoRumah).toLocaleString('id-ID')} pada periode ${maxPeriodeAkhir}. Disarankan melunasi kekurangan bulan ${maxPeriodeAkhir} terlebih dahulu.`
    };
  }

  const nextPeriode = tambahBulanPeriode_(maxPeriodeAkhir, 1);
  const pNext = nextPeriode.split('/');
  const infoLebih = saldoRumah > 0 ? ` (Tersedia saldo Lebih Bayar Rp ${saldoRumah.toLocaleString('id-ID')})` : '';
  return {
    bulan: pNext[0], tahun: pNext[1],
    saldoRumah: saldoRumah, tarifBulanan: tarifBulanan, periodeTerakhir: maxPeriodeAkhir,
    info: `Periode IPL rutin terbayar terakhir s/d ${maxPeriodeAkhir}. Otomatis disarankan bulan berikutnya (${nextPeriode})${infoLebih}.`
  };
}

function simpanPembayaranIPL(iplData) {
  try {
    const cleanId = String(iplData.nik || '').trim();
    const cleanPIN = String(iplData.pin || '').trim();
    const pinRecord = getWargaByNikOrHpFromSecurity(cleanId);
    const adminCheck = verifikasiAdmin(cleanId, cleanPIN);

    const isWargaValid = (pinRecord.found && pinRecord.pin === cleanPIN);
    const isAdminIplValid = (adminCheck.valid && adminCheck.canIpl);

    if (!isWargaValid && !isAdminIplValid) {
      return { success: false, message: 'Verifikasi NIK / No. HP & PIN gagal! Pastikan Anda sudah terdaftar.' };
    }

    const blok = String(iplData.blok || '').trim();
    const noRumah = normalisasiNoRumah_(iplData.noRumah);
    if (!blok || !iplData.noRumah) return { success: false, message: 'Blok dan Nomor Rumah wajib dipilih.' };

    if (!isAdminIplValid) {
      const cekHak = cekHakAksesIplWarga(pinRecord.nik, cleanPIN, blok, noRumah);
      if (!cekHak.bolehBayar) return { success: false, message: cekHak.message };
    }

    const cleanNominal = String(iplData.nominal || '').replace(/\D/g, '');
    if (!cleanNominal || parseInt(cleanNominal, 10) <= 0) return { success: false, message: 'Nominal pembayaran tidak valid.' };
    if (!iplData.fileData || !iplData.fileName) return { success: false, message: 'Bukti transfer IPL wajib diunggah.' };

    const periodeAwal = `${iplData.periodeBulan}/${iplData.periodeTahun}`;
    const jmlBulan = Math.max(1, Math.min(12, parseInt(iplData.jumlahBulan || '1', 10) || 1));
    const periodeLabel = jmlBulan > 1
      ? `${periodeAwal} s/d ${tambahBulanPeriode_(periodeAwal, jmlBulan - 1)} (${jmlBulan} Bln)`
      : periodeAwal;

    const infoRumah = cekStatusDomisiliRumah_(blok, noRumah);
    const nikPengaju = isAdminIplValid ? adminCheck.nik : pinRecord.nik;
    const noKKFinal = infoRumah.nomorKK || (isWargaValid ? pinRecord.noKK : nikPengaju);
    const ketWargaFinal = (iplData.keterangan || '-') + (isAdminIplValid ? ` [Diinput Pengurus: ${adminCheck.nama}]` : '');

    const ssIpl = getIplSpreadsheet();
    const sheetIpl = getOrCreateIplSheet(ssIpl);

    const folder = DriveApp.getFolderById(getAppConfig().IPL_FOLDER_ID);
    const idTrx = 'IPL-' + Utilities.formatDate(new Date(), "Asia/Jakarta", "yyyyMMddHHmmss");
    const fileUrl = uploadBase64File(folder, iplData.fileData, iplData.fileName, `${idTrx}_${blok}-${noRumah}_${periodeAwal.replace('/', '-')}`);
    const timestamp = Utilities.formatDate(new Date(), "Asia/Jakarta", "dd/MM/yyyy HH:mm:ss");

    simpanBarisByHeader(sheetIpl, -1, {
      ID_Transaksi: idTrx, Timestamp_Input: timestamp, NIK_Pengaju: "'" + nikPengaju,
      Nomor_KK: "'" + noKKFinal, Nama_Pembayar: iplData.nama || infoRumah.namaUtama || (isWargaValid ? pinRecord.nama : adminCheck.nama),
      Blok: blok, No_Rumah: "'" + noRumah, No_WA: "'" + normalisasiNoHP(iplData.noWa || infoRumah.hpUtama || ''),
      Tanggal_Transfer: "'" + iplData.tglTransfer, Jam_Transfer: "'" + iplData.jamTransfer,
      Periode_IPL: "'" + periodeLabel, Jumlah_Bulan: jmlBulan, Metode_Bayar: iplData.metode,
      Nominal: cleanNominal, Keterangan_Warga: ketWargaFinal, Link_Bukti: fileUrl,
      Status_Verifikasi: 'Menunggu Verifikasi', Verifikator: '-', Rincian_Split_Pos: '-', Saldo_Akhir_Rumah: '-'
    });

    const namaPelakuLog = isAdminIplValid ? `${adminCheck.nama} (${adminCheck.role})` : pinRecord.nama;
    catatLogIPL(nikPengaju, namaPelakuLog, isAdminIplValid ? 'Pengurus' : 'Warga', 'Kirim Bukti IPL', idTrx, `Blok ${blok}-${noRumah} | Periode ${periodeLabel} | Rp ${cleanNominal}`);
    return { success: true, message: `Bukti pembayaran IPL (ID: ${idTrx}) untuk Blok ${blok}-${noRumah} (${periodeLabel}) berhasil dikirim!` };
  } catch (error) {
    return { success: false, message: 'Gagal menyimpan pembayaran IPL: ' + error.toString() };
  }
}

function getRiwayatIPLWarga(identitasInput, pinInput, targetBlok, targetNoRumah) {
  const cleanPIN = String(pinInput || '').trim();
  const adminCheck = verifikasiAdmin(identitasInput, cleanPIN);
  const isAdminIpl = Boolean(adminCheck.valid && adminCheck.canIpl);

  const pinRecord = getWargaByNikOrHpFromSecurity(identitasInput);
  if (!isAdminIpl && (!pinRecord.found || pinRecord.pin !== cleanPIN)) {
    return { success: false, message: 'NIK / No. HP tidak terdaftar atau PIN salah!' };
  }

  const ssIpl = getIplSpreadsheet();
  const sheetIpl = getOrCreateIplSheet(ssIpl);
  const semuaTrx = bacaTabelByHeader(sheetIpl);

  let filteredTrx = [];
  if (isAdminIpl && targetBlok && targetNoRumah) {
    filteredTrx = semuaTrx.filter(r => cocokRumah_(r['Blok'], r['No_Rumah'], targetBlok, targetNoRumah));
  } else {
    const loginInfo = loginPortalUtama(identitasInput, cleanPIN);
    const daftarRumahAkun = (loginInfo.success && loginInfo.wargaData && loginInfo.wargaData.daftarRumah) ? loginInfo.wargaData.daftarRumah : [];
    const nikCari = pinRecord.found ? pinRecord.nik : adminCheck.nik;
    filteredTrx = semuaTrx.filter(r => {
      if (r['NIK_Pengaju'] === nikCari) return true;
      return daftarRumahAkun.some(rmh => cocokRumah_(r['Blok'], r['No_Rumah'], rmh.blok, rmh.noRumah));
    });
  }

  const list = filteredTrx.map(r => ({
    idTrx: r['ID_Transaksi'] || '', tglTransfer: r['Tanggal_Transfer'] || '',
    blok: r['Blok'] || '', noRumah: normalisasiNoRumah_(r['No_Rumah']),
    namaPembayar: r['Nama_Pembayar'] || '',
    periode: r['Periode_IPL'] || '', nominal: r['Nominal'] || '0', metode: r['Metode_Bayar'] || '',
    keterangan: r['Keterangan_Warga'] || '', linkBukti: r['Link_Bukti'] || '',
    status: r['Status_Verifikasi'] || '', verifikator: r['Verifikator'] || '',
    rincianSplit: r['Rincian_Split_Pos'] || '-', saldoAkhir: r['Saldo_Akhir_Rumah'] || '-'
  })).reverse();

  return { success: true, list: list };
}

function hitungSelisihBulanTunggakan_(periodeAwalStr, tglTransferStr) {
  const pMatch = String(periodeAwalStr || '').match(/(\d{2})\/(\d{4})/);
  if (!pMatch) return 0;
  const bulanTagih = parseInt(pMatch[1], 10);
  const tahunTagih = parseInt(pMatch[2], 10);

  let bulanBayar = new Date().getMonth() + 1;
  let tahunBayar = new Date().getFullYear();
  const tMatch = String(tglTransferStr || '').match(/(\d{2})\/(\d{2})\/(\d{4})/);
  if (tMatch) {
    bulanBayar = parseInt(tMatch[2], 10);
    tahunBayar = parseInt(tMatch[3], 10);
  }
  const selisih = (tahunBayar - tahunTagih) * 12 + (bulanBayar - bulanTagih);
  return Math.max(0, selisih);
}

function getDetailVerifikasiIPL(authNik, authPin, idTrx, periodeAwalOverride) {
  const auth = verifikasiAdmin(authNik, authPin);
  if (!auth.valid || !auth.canIpl) {
    return { success: false, message: 'Akses ditolak! Hanya pengurus berakses IPL / Super Admin yang berwenang.' };
  }

  const ssIpl = getIplSpreadsheet();
  const sheetIpl = getOrCreateIplSheet(ssIpl);
  const trx = bacaTabelByHeader(sheetIpl).find(r => r['ID_Transaksi'] === String(idTrx).trim());
  if (!trx) return { success: false, message: 'ID Transaksi tidak ditemukan.' };

  const blok = trx['Blok'];
  const noRumah = normalisasiNoRumah_(trx['No_Rumah']);
  const nominalTransfer = parseInt(String(trx['Nominal'] || '0').replace(/\D/g, ''), 10) || 0;
  const jmlBulan = Math.max(1, parseInt(trx['Jumlah_Bulan'] || '1', 10) || 1);

  const matchAwal = String(periodeAwalOverride || trx['Periode_IPL'] || '').match(/(\d{2})\/(\d{4})/);
  const periodeAwal = matchAwal ? `${matchAwal[1]}/${matchAwal[2]}` : '';

  const infoSaldoLama = getSaldoRumahIPL_(ssIpl, blok, noRumah);
  const saldoLama = infoSaldoLama.saldo;

  const infoHunian = cekStatusDomisiliRumah_(blok, noRumah);
  const masterPos = getMasterPosIPLData();

  let tarif1Bln = 0;
  masterPos.forEach(pos => {
    if (pos.periodeBerlaku === 'RUTIN') {
      const okHunian = (pos.hunianScope === 'SEMUA') ||
                       (pos.hunianScope === 'DOMISILI' && infoHunian.isDomisili) ||
                       (pos.hunianScope === 'NON_DOMISILI' && !infoHunian.isDomisili);
      if (okHunian) tarif1Bln += pos.nominalDefault;
    }
  });

  let bulanRutinTagih = jmlBulan;
  let bulanMulaiJurnal = periodeAwal;
  let modePelunasanPlus = false;

  if (saldoLama < 0) {
    const sisaSetelahLunas = nominalTransfer + saldoLama;
    if (jmlBulan === 1) {
      if (tarif1Bln > 0 && sisaSetelahLunas >= tarif1Bln) {
        bulanRutinTagih = Math.floor(sisaSetelahLunas / tarif1Bln);
        bulanMulaiJurnal = tambahBulanPeriode_(periodeAwal, 1);
        modePelunasanPlus = true;
      } else {
        bulanRutinTagih = 0;
      }
    } else {
      bulanRutinTagih = Math.max(0, jmlBulan - 1);
      bulanMulaiJurnal = tambahBulanPeriode_(periodeAwal, 1);
      modePelunasanPlus = (bulanRutinTagih > 0);
    }
  }

  const daftarBulanJurnal = [];
  for (let i = 0; i < Math.max(1, bulanRutinTagih); i++) {
    daftarBulanJurnal.push(tambahBulanPeriode_(bulanMulaiJurnal, i));
  }

  const daftarPosHitung = [];
  masterPos.forEach(pos => {
    const scope = pos.hunianScope;
    const berlakuHunian = (scope === 'SEMUA') ||
                          (scope === 'DOMISILI' && infoHunian.isDomisili) ||
                          (scope === 'NON_DOMISILI' && !infoHunian.isDomisili);

    if (pos.periodeBerlaku === 'RUTIN') {
      const nomPerBulan = berlakuHunian ? pos.nominalDefault : 0;
      let ketPos = 'Bebas (Rumah Kosong)';
      if (berlakuHunian) {
        if (bulanRutinTagih === 0) ketPos = `Pelunasan kekurangan ${periodeAwal}`;
        else if (modePelunasanPlus) ketPos = `Rutin lanjutan ${bulanMulaiJurnal} (${bulanRutinTagih} bln)`;
        else ketPos = bulanRutinTagih > 1 ? `Rutin (${bulanRutinTagih} bln)` : 'Rutin';
      }
      daftarPosHitung.push({
        namaPos: pos.namaPos, tipePeriode: 'RUTIN', nominalSaran: nomPerBulan * bulanRutinTagih,
        keteranganPos: ketPos
      });
    } else if (daftarBulanJurnal.includes(pos.periodeBerlaku)) {
      const nomInsidentil = berlakuHunian ? pos.nominalDefault : 0;
      daftarPosHitung.push({
        namaPos: pos.namaPos, tipePeriode: 'INSIDENTIL', nominalSaran: nomInsidentil,
        keteranganPos: `Insidentil (${pos.periodeBerlaku})`
      });
    }
  });

  const cfgDenda = getPortalInitConfig().denda;
  const selisihBulan = hitungSelisihBulanTunggakan_(periodeAwal, trx['Tanggal_Transfer']);
  let saranDenda = 0;
  let infoDenda = 'Tidak ada denda keterlambatan';
  if (cfgDenda.nominal > 0 && selisihBulan > cfgDenda.batasBulan) {
    if (cfgDenda.tipe === 'PER_BULAN') {
      saranDenda = cfgDenda.nominal * selisihBulan;
      infoDenda = `Terlambat ${selisihBulan} bln (> ${cfgDenda.batasBulan} bln) • Tipe PER_BULAN`;
    } else {
      saranDenda = cfgDenda.nominal;
      infoDenda = `Terlambat ${selisihBulan} bln (> ${cfgDenda.batasBulan} bln) • Tipe FIX`;
    }
  }

  return {
    success: true, idTrx: idTrx, blok: blok, noRumah: noRumah,
    namaPembayar: trx['Nama_Pembayar'] || '', keteranganWarga: trx['Keterangan_Warga'] || '-',
    periodeAwal: periodeAwal, jumlahBulan: jmlBulan, nominalTransfer: nominalTransfer,
    saldoSebelumnya: saldoLama, ketHunian: infoHunian.ketHunian,
    modePelunasanPlus: modePelunasanPlus, bulanRutinTagih: bulanRutinTagih, bulanMulaiJurnal: bulanMulaiJurnal,
    daftarPos: daftarPosHitung, saranDenda: saranDenda, infoDenda: infoDenda
  };
}

function verifikasiStatusIPL(authNik, authPin, idTrx, statusBaru, periodeAwalKoreksi, splitPosList, nominalDendaFinal, dendaDiputihkan) {
  const auth = verifikasiAdmin(authNik, authPin);
  if (!auth.valid || !auth.canIpl) {
    return { success: false, message: 'Akses ditolak! Hanya pengurus berakses IPL / Super Admin yang berwenang.' };
  }

  try {
    const ssIpl = getIplSpreadsheet();
    const sheetIpl = getOrCreateIplSheet(ssIpl);
    const found = bacaTabelByHeader(sheetIpl).find(r => r['ID_Transaksi'] === String(idTrx).trim());
    if (!found) return { success: false, message: 'ID Transaksi tidak ditemukan.' };

    const statusSaatIni = found['Status_Verifikasi'] || '';
    if (statusSaatIni === 'Terverifikasi' || statusSaatIni === 'Ditolak') {
      return { success: false, message: `Transaksi ini sudah berstatus "${statusSaatIni}". Gunakan tombol "Batal Verifikasi" terlebih dahulu jika ingin mengubah.` };
    }

    const waktuVerif = Utilities.formatDate(new Date(), "Asia/Jakarta", "dd/MM/yyyy HH:mm:ss");
    const verifikatorInfo = `${auth.nama} (${auth.role} • ${waktuVerif})`;
    const blok = found['Blok'];
    const noRumah = normalisasiNoRumah_(found['No_Rumah']);

    if (statusBaru === 'Ditolak') {
      simpanBarisByHeader(sheetIpl, found._rowNum, {
        Status_Verifikasi: 'Ditolak', Verifikator: verifikatorInfo, Rincian_Split_Pos: 'Ditolak', Saldo_Akhir_Rumah: '-'
      });
      catatLogIPL(auth.nik, auth.nama, `Pengurus (${auth.role})`, 'Tolak IPL', idTrx, `Blok ${blok}-${noRumah} ditolak`);
      return { success: true, message: `Transaksi ${idTrx} berhasil ditolak.` };
    }

    const jmlBulan = Math.max(1, parseInt(found['Jumlah_Bulan'] || '1', 10) || 1);
    const matchAwal = String(periodeAwalKoreksi || found['Periode_IPL'] || '').match(/(\d{2})\/(\d{4})/);
    const periodeAwal = matchAwal ? `${matchAwal[1]}/${matchAwal[2]}` : found['Periode_IPL'];

    const nominalTransfer = parseInt(String(found['Nominal'] || '0').replace(/\D/g, ''), 10) || 0;
    const saldoLama = getSaldoRumahIPL_(ssIpl, blok, noRumah).saldo;

    const masterPosList = getMasterPosIPLData();
    const namaPosRutinSet = new Set(masterPosList.filter(p => p.periodeBerlaku === 'RUTIN').map(p => p.namaPos.toLowerCase()));
    const infoHunian = cekStatusDomisiliRumah_(blok, noRumah);
    let tarif1Bln = 0;
    masterPosList.forEach(pos => {
      if (pos.periodeBerlaku === 'RUTIN') {
        const okH = (pos.hunianScope === 'SEMUA') || (pos.hunianScope === 'DOMISILI' && infoHunian.isDomisili) || (pos.hunianScope === 'NON_DOMISILI' && !infoHunian.isDomisili);
        if (okH) tarif1Bln += pos.nominalDefault;
      }
    });

    const daftarSplit = Array.isArray(splitPosList) ? splitPosList : [];
    let totalAlokasiPos = 0;
    let totalPosRutinOnly = 0;
    let adaPosRutinTerisi = false;
    const ringkasanParts = [];

    daftarSplit.forEach(item => {
      const nom = parseInt(String(item.nominal || '0').replace(/\D/g, ''), 10) || 0;
      if (nom > 0) {
        totalAlokasiPos += nom;
        if (namaPosRutinSet.has(String(item.namaPos || '').toLowerCase())) {
          adaPosRutinTerisi = true;
          totalPosRutinOnly += nom;
        }
        ringkasanParts.push(`${item.namaPos}: ${nom.toLocaleString('id-ID')}`);
      }
    });

    const dendaFix = parseInt(String(nominalDendaFinal || '0').replace(/\D/g, ''), 10) || 0;
    if (dendaFix > 0) {
      totalAlokasiPos += dendaFix;
      ringkasanParts.push(`Denda: ${dendaFix.toLocaleString('id-ID')}`);
    } else if (dendaDiputihkan) {
      ringkasanParts.push('Denda: Diputihkan (0)');
    }

    const daftarPeriodeRutin = [];
    let periodeLabel = jmlBulan > 1
      ? `${periodeAwal} s/d ${tambahBulanPeriode_(periodeAwal, jmlBulan - 1)} (${jmlBulan} Bln)`
      : periodeAwal;

    if (saldoLama < 0 && adaPosRutinTerisi && tarif1Bln > 0) {
      const blnLanjut = Math.max(1, Math.round(totalPosRutinOnly / tarif1Bln));
      const awalLanjut = tambahBulanPeriode_(periodeAwal, 1);
      for (let i = 0; i < blnLanjut; i++) {
        daftarPeriodeRutin.push(tambahBulanPeriode_(awalLanjut, i));
      }
      const akhirLanjut = daftarPeriodeRutin[daftarPeriodeRutin.length - 1];
      periodeLabel = `${periodeAwal} (Pelunasan) + ${akhirLanjut}`;
    } else if (saldoLama >= 0 && adaPosRutinTerisi && tarif1Bln > 0 && jmlBulan === 1 && totalPosRutinOnly >= tarif1Bln * 2) {
      const blnTercover = Math.round(totalPosRutinOnly / tarif1Bln);
      for (let i = 0; i < blnTercover; i++) {
        daftarPeriodeRutin.push(tambahBulanPeriode_(periodeAwal, i));
      }
      const akhirCover = daftarPeriodeRutin[daftarPeriodeRutin.length - 1];
      periodeLabel = `${periodeAwal} s/d ${akhirCover} (${blnTercover} Bln)`;
    } else {
      for (let i = 0; i < jmlBulan; i++) {
        daftarPeriodeRutin.push(tambahBulanPeriode_(periodeAwal, i));
      }
    }

    const petaPosMaster = {};
    masterPosList.forEach(p => { petaPosMaster[p.namaPos.toLowerCase()] = p; });

    const jurnalRows = [];
    const jumlahBulanSplit = Math.max(1, daftarPeriodeRutin.length);

    daftarSplit.forEach(item => {
      const nomTotal = parseInt(String(item.nominal || '0').replace(/\D/g, ''), 10) || 0;
      if (nomTotal <= 0) return;

      const posInfo = petaPosMaster[String(item.namaPos || '').toLowerCase()];
      const isPosRutin = posInfo ? (posInfo.periodeBerlaku === 'RUTIN') : true;

      if (isPosRutin && jumlahBulanSplit > 1) {
        const nomPerBulan = Math.floor(nomTotal / jumlahBulanSplit);
        const sisaPembulatan = nomTotal - (nomPerBulan * jumlahBulanSplit);
        daftarPeriodeRutin.forEach((perBln, idxBln) => {
          const nomBaris = nomPerBulan + (idxBln === 0 ? sisaPembulatan : 0);
          if (nomBaris > 0) {
            jurnalRows.push({
              ID_Transaksi: idTrx, Periode_IPL: "'" + perBln, Blok: blok, No_Rumah: "'" + noRumah,
              Nama_Pos: item.namaPos, Nominal_Pos: nomBaris, Verifikator: auth.nama, Waktu_Verifikasi: waktuVerif
            });
          }
        });
      } else {
        let periodeSatuBaris = daftarPeriodeRutin[0] || periodeAwal;
        if (!isPosRutin && posInfo && posInfo.periodeBerlaku && posInfo.periodeBerlaku !== 'RUTIN') {
          periodeSatuBaris = posInfo.periodeBerlaku;
        }
        jurnalRows.push({
          ID_Transaksi: idTrx, Periode_IPL: "'" + periodeSatuBaris, Blok: blok, No_Rumah: "'" + noRumah,
          Nama_Pos: item.namaPos, Nominal_Pos: nomTotal, Verifikator: auth.nama, Waktu_Verifikasi: waktuVerif
        });
      }
    });

    if (dendaFix > 0) {
      jurnalRows.push({
        ID_Transaksi: idTrx, Periode_IPL: "'" + periodeAwal, Blok: blok, No_Rumah: "'" + noRumah,
        Nama_Pos: 'Denda Keterlambatan', Nominal_Pos: dendaFix, Verifikator: auth.nama, Waktu_Verifikasi: waktuVerif
      });
    }

    const saldoAkhir = (saldoLama + nominalTransfer) - totalAlokasiPos;
    const labelSaldoAkhir = saldoAkhir > 0
      ? `Lebih Bayar Rp ${saldoAkhir.toLocaleString('id-ID')}`
      : (saldoAkhir < 0 ? `Kurang Bayar Rp ${Math.abs(saldoAkhir).toLocaleString('id-ID')}` : 'Lunas (Rp 0)');

    const sheetSplit = getOrCreateRincianSplitSheet_(ssIpl);
    if (jurnalRows.length > 0) simpanBanyakBarisByHeader(sheetSplit, jurnalRows);

    simpanSaldoRumahIPL_(ssIpl, blok, noRumah, saldoAkhir, idTrx, waktuVerif);

    const tagInsidentil = (!adaPosRutinTerisi && totalAlokasiPos > 0 && saldoLama >= 0) ? '[Insidentil Saja] ' : '';
    const ringkasanStr = tagInsidentil + (ringkasanParts.length > 0 ? ringkasanParts.join(' | ') : `Pelunasan Kurang Bayar ${periodeAwal}`);

    simpanBarisByHeader(sheetIpl, found._rowNum, {
      Periode_IPL: "'" + periodeLabel, Status_Verifikasi: 'Terverifikasi', Verifikator: verifikatorInfo,
      Rincian_Split_Pos: ringkasanStr, Saldo_Akhir_Rumah: labelSaldoAkhir
    });

    catatLogIPL(auth.nik, auth.nama, `Pengurus (${auth.role})`, 'Verifikasi IPL & Split Pos', idTrx, `Blok ${blok}-${noRumah} (${periodeLabel}) • ${ringkasanStr} • Saldo: ${labelSaldoAkhir}`);
    return {
      success: true,
      message: `Transaksi ${idTrx} (${periodeLabel}) berhasil diverifikasi (${jurnalRows.length} baris jurnal pos)! Status Saldo Rumah: ${labelSaldoAkhir}.`
    };
  } catch (error) {
    return { success: false, message: 'Gagal memverifikasi IPL: ' + error.toString() };
  }
}

function batalkanVerifikasiIPL(authNik, authPin, idTrx, alasanBatal) {
  const auth = verifikasiAdmin(authNik, authPin);
  if (!auth.valid || !auth.canIpl) {
    return { success: false, message: 'Akses ditolak! Hanya pengurus berakses IPL / Super Admin yang berwenang.' };
  }

  try {
    const ssIpl = getIplSpreadsheet();
    const sheetIpl = getOrCreateIplSheet(ssIpl);
    const found = bacaTabelByHeader(sheetIpl).find(r => r['ID_Transaksi'] === String(idTrx).trim());
    if (!found) return { success: false, message: 'ID Transaksi tidak ditemukan.' };

    const statusLama = found['Status_Verifikasi'] || '';
    if (statusLama === 'Menunggu Verifikasi') {
      return { success: false, message: 'Transaksi ini memang masih berstatus Menunggu Verifikasi.' };
    }

    const waktuBatal = Utilities.formatDate(new Date(), "Asia/Jakarta", "dd/MM/yyyy HH:mm:ss");
    const blok = found['Blok'];
    const noRumah = normalisasiNoRumah_(found['No_Rumah']);

    if (statusLama === 'Terverifikasi') {
      const sheetSplit = getOrCreateRincianSplitSheet_(ssIpl);
      const rowsSplitTrx = bacaTabelByHeader(sheetSplit).filter(r => r['ID_Transaksi'] === idTrx);
      let totalPosDibatalkan = 0;
      for (let i = rowsSplitTrx.length - 1; i >= 0; i--) {
        totalPosDibatalkan += parseInt(String(rowsSplitTrx[i]['Nominal_Pos'] || '0').replace(/\D/g, ''), 10) || 0;
        sheetSplit.deleteRow(rowsSplitTrx[i]._rowNum);
      }

      const nominalTransfer = parseInt(String(found['Nominal'] || '0').replace(/\D/g, ''), 10) || 0;
      const selisihTrxIni = nominalTransfer - totalPosDibatalkan;
      const saldoSekarang = getSaldoRumahIPL_(ssIpl, blok, noRumah).saldo;
      simpanSaldoRumahIPL_(ssIpl, blok, noRumah, saldoSekarang - selisihTrxIni, `BATAL-${idTrx}`, waktuBatal);
    }

    const infoBatal = `Dibatalkan oleh ${auth.nama} (${waktuBatal}): ${alasanBatal || '-'}`;
    simpanBarisByHeader(sheetIpl, found._rowNum, {
      Status_Verifikasi: 'Menunggu Verifikasi', Verifikator: infoBatal, Rincian_Split_Pos: '-', Saldo_Akhir_Rumah: '-'
    });

    catatLogIPL(auth.nik, auth.nama, `Pengurus (${auth.role})`, 'Batal Verifikasi IPL', idTrx, `Blok ${blok}-${noRumah} dikembalikan ke Menunggu Verifikasi. Alasan: ${alasanBatal || '-'}`);
    return {
      success: true,
      message: `Verifikasi untuk transaksi ${idTrx} berhasil dibatalkan! Jurnal split pos & saldo rumah telah dipulihkan.`
    };
  } catch (error) {
    return { success: false, message: 'Gagal membatalkan verifikasi IPL: ' + error.toString() };
  }
}
