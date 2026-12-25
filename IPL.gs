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
  const statusStr = saldoBaru > 0 ? 'Titipan / Lebih Bayar' : (saldoBaru < 0 ? 'Kurang Bayar' : 'Lunas');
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
  if (!auth.valid || (!auth.canBantuIpl && !auth.canIpl)) return { success: false };
  const info = cekStatusDomisiliRumah_(blok, noRumah);
  return { success: true, nama: info.namaUtama, noHp: info.hpUtama, ketHunian: info.ketHunian };
}

function cekHakAksesIplWarga(identitasInput, pinInput, targetBlok, targetNoRumah, jenisBayarOpt) {
  const cleanPin = String(pinInput || '').trim();
  const adminCheck = verifikasiAdmin(identitasInput, cleanPin);
  if (adminCheck.valid && (adminCheck.canBantuIpl || adminCheck.canIpl)) return { success: true, bolehBayar: true, message: '' };

  const pinRecord = getWargaByNikOrHpFromSecurity(identitasInput);
  if (!pinRecord.found || pinRecord.pin !== cleanPin) return { success: false, bolehBayar: false, message: 'Verifikasi akun gagal.' };

  const jns = String(jenisBayarOpt || 'RUTIN').toUpperCase();
  if (jns === 'INSIDENTIL' || jns === 'SUKARELA') {
    return { success: true, bolehBayar: true, message: '' };
  }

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
      message: `Kewajiban Iuran Rutin unit Blok ${blok}-${normalisasiNoRumah_(noRumah)} saat ini ditanggung oleh Penyewa aktif (${penyewaObj['Nama_Kepala_Keluarga']}). Jika Anda ingin membayar Iuran Insidentil atau Iuran Sukarela / Non-Wajib, silakan ubah pilihan "Jenis Pembayaran IPL" di atas.`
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

function deteksiJenisBayarDariKeterangan_(ketWarga, rincianSplit) {
  const k = String(ketWarga || '').toUpperCase();
  const r = String(rincianSplit || '').toUpperCase();
  if (k.includes('[JENIS: SUKARELA]') || r.includes('[SUKARELA')) return 'SUKARELA';
  if (k.includes('[JENIS: INSIDENTIL]') || r.includes('[INSIDENTIL')) return 'INSIDENTIL';
  return 'RUTIN';
}

function hitungTarifBulanTertentu_(masterPosList, isDomisili, periodeMMYYYY) {
  const pInt = parsePeriodeToInt_(periodeMMYYYY, 202601);
  let total = 0;
  masterPosList.forEach(pos => {
    if (pos.periodeBerlaku === 'RUTIN') {
      const okHunian = (pos.hunianScope === 'SEMUA') ||
                       (pos.hunianScope === 'DOMISILI' && isDomisili) ||
                       (pos.hunianScope === 'NON_DOMISILI' && !isDomisili);
      const okPeriode = (pInt >= pos.mulaiInt && pInt <= pos.selesaiInt);
      if (okHunian && okPeriode) total += pos.nominalDefault;
    }
  });
  return total;
}

function getNextPeriodeIPL(blok, noRumah) {
  const ssIpl = getIplSpreadsheet();
  const sheetIpl = ssIpl.getSheetByName(SHEET_IPL);
  const now = new Date();
  const blnNow = now.getMonth() + 1;
  const thnNow = now.getFullYear();
  const defaultBulan = String(blnNow).padStart(2, '0');
  const defaultTahun = String(thnNow);

  const masterPosList = getMasterPosIPLData();
  const infoHunian = (blok && noRumah) ? cekStatusDomisiliRumah_(blok, noRumah) : { isDomisili: true };

  const batasJendelaBln = 2;
  const daftarInsidentil = new Array();
  masterPosList.forEach(pos => {
    const okHunian = (pos.hunianScope === 'SEMUA') ||
                     (pos.hunianScope === 'DOMISILI' && infoHunian.isDomisili) ||
                     (pos.hunianScope === 'NON_DOMISILI' && !infoHunian.isDomisili);
    if (pos.periodeBerlaku && pos.periodeBerlaku !== 'RUTIN' && pos.periodeBerlaku !== 'SUKARELA') {
      const mPer = pos.periodeBerlaku.match(/^(\d{2})\/(\d{4})$/);
      if (mPer) {
        const selisihBln = (parseInt(mPer[2], 10) - thnNow) * 12 + (parseInt(mPer[1], 10) - blnNow);
        if (Math.abs(selisihBln) <= batasJendelaBln) {
          daftarInsidentil.push({
            namaPos: pos.namaPos,
            periode: pos.periodeBerlaku,
            nominal: okHunian ? pos.nominalDefault : 0
          });
        }
      }
    }
  });

  if (!sheetIpl || !blok || !noRumah) {
    const tarifInit = hitungTarifBulanTertentu_(masterPosList, infoHunian.isDomisili, `${defaultBulan}/${defaultTahun}`);
    return {
      bulan: defaultBulan, tahun: defaultTahun, saldoRumah: 0, tarifBulanan: tarifInit,
      isDomisili: infoHunian.isDomisili, daftarInsidentil: daftarInsidentil, periodeTerakhir: '',
      info: 'Belum ada riwayat pembayaran, disarankan periode bulan berjalan.'
    };
  }

  const namaPosRutinSet = new Set(
    masterPosList.filter(p => p.periodeBerlaku === 'RUTIN').map(p => p.namaPos.toLowerCase())
  );

  const idTrxNonRutin = new Set();
  const sheetSplit = ssIpl.getSheetByName(SHEET_RINCIAN_SPLIT_IPL);
  if (sheetSplit) {
    const splitByTrx = {};
    bacaTabelByHeader(sheetSplit)
      .filter(s => cocokRumah_(s['Blok'], s['No_Rumah'], blok, noRumah))
      .forEach(s => {
        const idT = s['ID_Transaksi'];
        if (!splitByTrx[idT]) splitByTrx[idT] = new Array();
        splitByTrx[idT].push({
          pos: String(s['Nama_Pos'] || '').toLowerCase(),
          nom: parseInt(String(s['Nominal_Pos'] || '0').replace(/\D/g, ''), 10) || 0
        });
      });

    Object.entries(splitByTrx).forEach(([idT, items]) => {
      const adaPosRutinTerbayar = items.some(it => it.nom > 0 && namaPosRutinSet.has(it.pos));
      if (!adaPosRutinTerbayar && items.length > 0) idTrxNonRutin.add(idT);
    });
  }

  const rows = bacaTabelByHeader(sheetIpl).filter(r => {
    if (!cocokRumah_(r['Blok'], r['No_Rumah'], blok, noRumah)) return false;
    if (r['Status_Verifikasi'] === 'Ditolak') return false;
    if (idTrxNonRutin.has(r['ID_Transaksi'])) return false;
    return deteksiJenisBayarDariKeterangan_(r['Keterangan_Warga'], r['Rincian_Split_Pos']) === 'RUTIN';
  });

  let maxVal = -1;
  let maxPeriodeAkhir = '';
  rows.forEach(r => {
    const pRaw = r['Periode_IPL'] || '';
    const jmlBln = parseInt(r['Jumlah_Bulan'] || '1', 10) || 1;
    const matchAwal = pRaw.match(/(\d{2})\/(\d{4})/);
    if (matchAwal) {
      const awalStr = `${matchAwal[1]}/${matchAwal[2]}`;
      let akhirStr = jmlBln > 1 ? tambahBulanPeriode_(awalStr, jmlBln - 1) : awalStr;
      if (pRaw.includes('(Pelunasan)') || pRaw.includes('(Cicilan)')) {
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
    const tarifInit = hitungTarifBulanTertentu_(masterPosList, infoHunian.isDomisili, `${defaultBulan}/${defaultTahun}`);
    return {
      bulan: defaultBulan, tahun: defaultTahun, saldoRumah: saldoRumah, tarifBulanan: tarifInit,
      isDomisili: infoHunian.isDomisili, daftarInsidentil: daftarInsidentil, periodeTerakhir: '',
      info: 'Belum ada riwayat pembayaran IPL rutin, disarankan periode bulan berjalan.'
    };
  }

  if (saldoRumah < 0) {
    const pKurang = maxPeriodeAkhir.split('/');
    const tarifKurang = hitungTarifBulanTertentu_(masterPosList, infoHunian.isDomisili, maxPeriodeAkhir);
    return {
      bulan: pKurang[0], tahun: pKurang[1], saldoRumah: saldoRumah, tarifBulanan: tarifKurang,
      isDomisili: infoHunian.isDomisili, daftarInsidentil: daftarInsidentil, periodeTerakhir: maxPeriodeAkhir,
      info: `⚠️ Saldo Rumah masih Kurang Bayar Rp ${Math.abs(saldoRumah).toLocaleString('id-ID')} pada periode ${maxPeriodeAkhir}. Disarankan melunasi kekurangan ${maxPeriodeAkhir} (atau sekaligus bulan berikutnya).`
    };
  }

  const nextPeriode = tambahBulanPeriode_(maxPeriodeAkhir, 1);
  const pNext = nextPeriode.split('/');
  const tarifNext = hitungTarifBulanTertentu_(masterPosList, infoHunian.isDomisili, nextPeriode);
  const infoLebih = saldoRumah > 0 ? ` (Tersedia saldo Titipan / Lebih Bayar Rp ${saldoRumah.toLocaleString('id-ID')} yang otomatis dikompensasikan)` : '';
  return {
    bulan: pNext[0], tahun: pNext[1], saldoRumah: saldoRumah, tarifBulanan: tarifNext,
    isDomisili: infoHunian.isDomisili, daftarInsidentil: daftarInsidentil, periodeTerakhir: maxPeriodeAkhir,
    info: `Periode IPL rutin terbayar terakhir s/d ${maxPeriodeAkhir}. Otomatis disarankan bulan berikutnya (${nextPeriode})${infoLebih}.`
  };
}

function getEstimasiTagihanRapelIPL(blok, noRumah, periodeAwal, jumlahBulan) {
  const masterPosList = getMasterPosIPLData();
  const infoHunian = (blok && noRumah) ? cekStatusDomisiliRumah_(blok, noRumah) : { isDomisili: true };
  const jml = Math.max(1, Math.min(24, parseInt(jumlahBulan || '1', 10) || 1));
  let total = 0;
  let adaPerubahanTarif = false;
  let tarifPertama = -1;

  for (let i = 0; i < jml; i++) {
    const perBln = tambahBulanPeriode_(periodeAwal, i);
    const tBln = hitungTarifBulanTertentu_(masterPosList, infoHunian.isDomisili, perBln);
    if (tarifPertama === -1) tarifPertama = tBln;
    else if (tBln !== tarifPertama) adaPerubahanTarif = true;
    total += tBln;
  }
  return { totalTagihan: total, adaPerubahanTarif: adaPerubahanTarif };
}

function simpanPembayaranIPL(iplData) {
  try {
    const cleanId = String(iplData.nik || '').trim();
    const cleanPIN = String(iplData.pin || '').trim();
    const pinRecord = getWargaByNikOrHpFromSecurity(cleanId);
    const adminCheck = verifikasiAdmin(cleanId, cleanPIN);

    const isWargaValid = (pinRecord.found && pinRecord.pin === cleanPIN);
    const isAdminBantuIpl = (adminCheck.valid && adminCheck.canBantuIpl);

    if (!isWargaValid && !isAdminBantuIpl) {
      return { success: false, message: 'Verifikasi NIK / No. HP & PIN gagal! Pastikan Anda sudah terdaftar.' };
    }

    const blok = String(iplData.blok || '').trim();
    const noRumah = normalisasiNoRumah_(iplData.noRumah);
    if (!blok || !iplData.noRumah) return { success: false, message: 'Blok dan Nomor Rumah wajib dipilih.' };

    const jenisBayar = String(iplData.jenisBayar || 'RUTIN').trim().toUpperCase();

    if (!isAdminBantuIpl) {
      const cekHak = cekHakAksesIplWarga(pinRecord.nik, cleanPIN, blok, noRumah, jenisBayar);
      if (!cekHak.bolehBayar) return { success: false, message: cekHak.message };
    }

    const cleanNominal = String(iplData.nominal || '').replace(/\D/g, '');
    if (!cleanNominal || parseInt(cleanNominal, 10) <= 0) return { success: false, message: 'Nominal pembayaran tidak valid.' };

    const isTunai = String(iplData.metode || '').toLowerCase().includes('tunai');
    const hasFile = Boolean(iplData.fileData && iplData.fileName);
    if (!isTunai && !hasFile) {
      return { success: false, message: 'Bukti transfer IPL wajib diunggah untuk metode non-tunai.' };
    }

    const periodeAwal = `${iplData.periodeBulan}/${iplData.periodeTahun}`;
    const jmlBulan = (jenisBayar === 'RUTIN')
      ? Math.max(1, Math.min(24, parseInt(iplData.jumlahBulan || '1', 10) || 1))
      : 1;

    let periodeLabel = periodeAwal;
    if (jenisBayar === 'RUTIN' && jmlBulan > 1) {
      periodeLabel = `${periodeAwal} s/d ${tambahBulanPeriode_(periodeAwal, jmlBulan - 1)} (${jmlBulan} Bln)`;
    } else if (jenisBayar === 'INSIDENTIL') {
      periodeLabel = `${periodeAwal} (Insidentil)`;
    } else if (jenisBayar === 'SUKARELA') {
      periodeLabel = `${periodeAwal} (Sukarela/Non-Wajib)`;
    }

    const infoRumah = cekStatusDomisiliRumah_(blok, noRumah);
    const nikPengaju = isAdminBantuIpl ? adminCheck.nik : pinRecord.nik;
    const noKKFinal = infoRumah.nomorKK || (isWargaValid ? pinRecord.noKK : nikPengaju);
    const tagJenis = `[JENIS: ${jenisBayar}]`;
    const ketAsli = String(iplData.keterangan || '').trim();
    const ketWargaFinal = `${tagJenis}${ketAsli ? ' ' + ketAsli : ''}${isAdminBantuIpl ? ` [Diinput Pengurus: ${adminCheck.nama}]` : ''}`;

    const ssIpl = getIplSpreadsheet();
    const sheetIpl = getOrCreateIplSheet(ssIpl);

    const idTrx = 'IPL-' + Utilities.formatDate(new Date(), "Asia/Jakarta", "yyyyMMddHHmmss");
    let fileUrl = '-';
    if (hasFile) {
      const folder = DriveApp.getFolderById(getAppConfig().IPL_FOLDER_ID);
      fileUrl = uploadBase64File(folder, iplData.fileData, iplData.fileName, `${idTrx}_${blok}-${noRumah}_${periodeAwal.replace('/', '-')}`);
    }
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

    const namaPelakuLog = isAdminBantuIpl ? `${adminCheck.nama} (${adminCheck.role})` : pinRecord.nama;
    catatLogIPL(nikPengaju, namaPelakuLog, isAdminBantuIpl ? 'Pengurus' : 'Warga', `Kirim Bukti IPL (${jenisBayar})`, idTrx, `Blok ${blok}-${noRumah} | Periode ${periodeLabel} | Rp ${cleanNominal}`);
    return { success: true, message: `Konfirmasi pembayaran ${jenisBayar} (ID: ${idTrx}) untuk Blok ${blok}-${noRumah} (${periodeLabel}) berhasil dikirim!` };
  } catch (error) {
    return { success: false, message: 'Gagal menyimpan pembayaran IPL: ' + error.toString() };
  }
}

function getRiwayatIPLWarga(identitasInput, pinInput, targetBlok, targetNoRumah) {
  const cleanPIN = String(pinInput || '').trim();
  const adminCheck = verifikasiAdmin(identitasInput, cleanPIN);
  const isAdminBantuIpl = Boolean(adminCheck.valid && (adminCheck.canBantuIpl || adminCheck.canIpl));

  const pinRecord = getWargaByNikOrHpFromSecurity(identitasInput);
  if (!isAdminBantuIpl && (!pinRecord.found || pinRecord.pin !== cleanPIN)) {
    return { success: false, message: 'NIK / No. HP tidak terdaftar atau PIN salah!' };
  }

  const ssIpl = getIplSpreadsheet();
  const sheetIpl = getOrCreateIplSheet(ssIpl);
  const semuaTrx = bacaTabelByHeader(sheetIpl);

  let filteredTrx = new Array();
  if (isAdminBantuIpl && targetBlok && targetNoRumah) {
    filteredTrx = semuaTrx.filter(r => cocokRumah_(r['Blok'], r['No_Rumah'], targetBlok, targetNoRumah));
  } else {
    const loginInfo = loginPortalUtama(identitasInput, cleanPIN);
    const daftarRumahAkun = (loginInfo.success && loginInfo.wargaData && loginInfo.wargaData.daftarRumah) ? loginInfo.wargaData.daftarRumah : new Array();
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
  const jmlBulanInput = Math.max(1, parseInt(trx['Jumlah_Bulan'] || '1', 10) || 1);
  const jenisBayar = deteksiJenisBayarDariKeterangan_(trx['Keterangan_Warga'], trx['Rincian_Split_Pos']);

  const matchAwal = String(periodeAwalOverride || trx['Periode_IPL'] || '').match(/(\d{2})\/(\d{4})/);
  const periodeAwal = matchAwal ? `${matchAwal[1]}/${matchAwal[2]}` : '';

  const infoSaldoLama = getSaldoRumahIPL_(ssIpl, blok, noRumah);
  const saldoLama = infoSaldoLama.saldo;

  const infoHunian = cekStatusDomisiliRumah_(blok, noRumah);
  const masterPos = getMasterPosIPLData();

  if (jenisBayar === 'INSIDENTIL' || jenisBayar === 'SUKARELA') {
    const daftarPosNonRutin = new Array();
    const posSudahMasuk = new Set();
    const pIntCek = parsePeriodeToInt_(periodeAwal, 202601);
    let sisaAlokasi = nominalTransfer;

    masterPos.forEach(pos => {
      const okH = (pos.hunianScope === 'SEMUA') ||
                  (pos.hunianScope === 'DOMISILI' && infoHunian.isDomisili) ||
                  (pos.hunianScope === 'NON_DOMISILI' && !infoHunian.isDomisili);
      const okPer = (pIntCek >= pos.mulaiInt && pIntCek <= pos.selesaiInt);
      const namaKey = pos.namaPos.toLowerCase();

      if (jenisBayar === 'INSIDENTIL' && pos.periodeBerlaku === periodeAwal && !posSudahMasuk.has(namaKey)) {
        const nomPos = okH ? pos.nominalDefault : 0;
        daftarPosNonRutin.push({
          namaPos: pos.namaPos, tipePeriode: 'INSIDENTIL', nominalSaran: nomPos,
          keteranganPos: `Insidentil (${pos.periodeBerlaku}) — Tidak mengganggu tunggakan rutin`
        });
        posSudahMasuk.add(namaKey);
        sisaAlokasi -= nomPos;
      } else if (jenisBayar === 'SUKARELA' && pos.periodeBerlaku === 'SUKARELA' && okH && okPer && !posSudahMasuk.has(namaKey)) {
        const nomSug = sisaAlokasi > 0 ? sisaAlokasi : 0;
        daftarPosNonRutin.push({
          namaPos: pos.namaPos, tipePeriode: 'SUKARELA', nominalSaran: nomSug,
          keteranganPos: 'Sukarela / Non-Wajib (Bebas nominal tanpa ubah saldo rutin)'
        });
        posSudahMasuk.add(namaKey);
        sisaAlokasi = 0;
      }
    });

    if (daftarPosNonRutin.length === 0) {
      daftarPosNonRutin.push({
        namaPos: jenisBayar === 'INSIDENTIL' ? `Iuran Insidentil (${periodeAwal})` : 'Iuran Sukarela / Non-Wajib',
        tipePeriode: jenisBayar, nominalSaran: nominalTransfer,
        keteranganPos: `${jenisBayar} — Tidak memengaruhi saldo kewajiban rutin`
      });
    }

    return {
      success: true, idTrx: idTrx, blok: blok, noRumah: noRumah,
      namaPembayar: trx['Nama_Pembayar'] || '', keteranganWarga: trx['Keterangan_Warga'] || '-',
      periodeAwal: periodeAwal, jumlahBulan: 1, nominalTransfer: nominalTransfer,
      saldoSebelumnya: saldoLama, ketHunian: infoHunian.ketHunian, jenisBayar: jenisBayar,
      modePelunasanPlus: false, bulanRutinTagih: 0, bulanMulaiJurnal: periodeAwal,
      daftarPos: daftarPosNonRutin, saranDenda: 0, infoDenda: `Bebas denda (${jenisBayar})`
    };
  }

  const danaBersihRutin = saldoLama + nominalTransfer;
  let bulanMulaiJurnal = periodeAwal;
  let modePelunasanPlus = false;
  let bulanRutinTagih = jmlBulanInput;

  if (saldoLama < 0) {
    if (danaBersihRutin > 0) {
      bulanMulaiJurnal = tambahBulanPeriode_(periodeAwal, 1);
      modePelunasanPlus = true;
      let sisaDana = danaBersihRutin;
      let hitungBln = 0;
      while (hitungBln < 24) {
        const perCek = tambahBulanPeriode_(bulanMulaiJurnal, hitungBln);
        const tarifBlnIni = hitungTarifBulanTertentu_(masterPos, infoHunian.isDomisili, perCek);
        if (tarifBlnIni <= 0 || sisaDana < tarifBlnIni) break;
        sisaDana -= tarifBlnIni;
        hitungBln++;
      }
      bulanRutinTagih = Math.max(Math.max(0, jmlBulanInput - 1), hitungBln);
    } else {
      bulanRutinTagih = 0;
    }
  } else {
    let sisaDana = danaBersihRutin;
    let hitungBln = 0;
    while (hitungBln < 24) {
      const perCek = tambahBulanPeriode_(bulanMulaiJurnal, hitungBln);
      const tarifBlnIni = hitungTarifBulanTertentu_(masterPos, infoHunian.isDomisili, perCek);
      if (tarifBlnIni <= 0 || sisaDana < tarifBlnIni) break;
      sisaDana -= tarifBlnIni;
      hitungBln++;
    }
    bulanRutinTagih = Math.max(jmlBulanInput, hitungBln);
  }

  const daftarBulanJurnal = new Array();
  for (let i = 0; i < Math.max(1, bulanRutinTagih); i++) {
    daftarBulanJurnal.push(tambahBulanPeriode_(bulanMulaiJurnal, i));
  }

  const mapPosRutin = {};
  const daftarPosHitung = new Array();

  masterPos.forEach(pos => {
    const scope = pos.hunianScope;
    const berlakuHunian = (scope === 'SEMUA') ||
                          (scope === 'DOMISILI' && infoHunian.isDomisili) ||
                          (scope === 'NON_DOMISILI' && !infoHunian.isDomisili);

    if (pos.periodeBerlaku === 'RUTIN') {
      if (!mapPosRutin[pos.namaPos]) {
        mapPosRutin[pos.namaPos] = { namaPos: pos.namaPos, totalNominal: 0, berlaku: false };
      }
      if (berlakuHunian && bulanRutinTagih > 0) {
        daftarBulanJurnal.forEach(perBln => {
          const pInt = parsePeriodeToInt_(perBln, 202601);
          if (pInt >= pos.mulaiInt && pInt <= pos.selesaiInt) {
            mapPosRutin[pos.namaPos].totalNominal += pos.nominalDefault;
            mapPosRutin[pos.namaPos].berlaku = true;
          }
        });
      }
    } else if (pos.periodeBerlaku !== 'SUKARELA' && daftarBulanJurnal.includes(pos.periodeBerlaku)) {
      const nomInsidentil = berlakuHunian ? pos.nominalDefault : 0;
      daftarPosHitung.push({
        namaPos: pos.namaPos, tipePeriode: 'INSIDENTIL', nominalSaran: nomInsidentil,
        keteranganPos: `Insidentil (${pos.periodeBerlaku})`
      });
    }
  });

  Object.values(mapPosRutin).forEach(pr => {
    let ketPos = 'Bebas (Rumah Kosong / Di luar periode aktif)';
    if (bulanRutinTagih === 0) ketPos = `Pelunasan kekurangan ${periodeAwal}`;
    else if (pr.berlaku) {
      ketPos = modePelunasanPlus
        ? `Rutin lanjutan ${bulanMulaiJurnal} (${bulanRutinTagih} bln)`
        : (bulanRutinTagih > 1 ? `Rutin (${bulanRutinTagih} bln)` : 'Rutin');
    }
    daftarPosHitung.unshift({
      namaPos: pr.namaPos, tipePeriode: 'RUTIN', nominalSaran: pr.totalNominal, keteranganPos: ketPos
    });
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
    periodeAwal: periodeAwal, jumlahBulan: jmlBulanInput, nominalTransfer: nominalTransfer,
    saldoSebelumnya: saldoLama, ketHunian: infoHunian.ketHunian, jenisBayar: jenisBayar,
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

    const jenisBayar = deteksiJenisBayarDariKeterangan_(found['Keterangan_Warga'], found['Rincian_Split_Pos']);
    const jmlBulanInput = Math.max(1, parseInt(found['Jumlah_Bulan'] || '1', 10) || 1);
    const matchAwal = String(periodeAwalKoreksi || found['Periode_IPL'] || '').match(/(\d{2})\/(\d{4})/);
    const periodeAwal = matchAwal ? `${matchAwal[1]}/${matchAwal[2]}` : found['Periode_IPL'];

    const nominalTransfer = parseInt(String(found['Nominal'] || '0').replace(/\D/g, ''), 10) || 0;
    const saldoLama = getSaldoRumahIPL_(ssIpl, blok, noRumah).saldo;

    const daftarSplit = Array.isArray(splitPosList) ? splitPosList : new Array();
    let totalAlokasiPos = 0;
    const ringkasanParts = new Array();

    daftarSplit.forEach(item => {
      const nom = parseInt(String(item.nominal || '0').replace(/\D/g, ''), 10) || 0;
      if (nom > 0) {
        totalAlokasiPos += nom;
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

    const sheetSplit = getOrCreateRincianSplitSheet_(ssIpl);

    if (jenisBayar === 'INSIDENTIL' || jenisBayar === 'SUKARELA') {
      const jurnalNonRutin = new Array();
      daftarSplit.forEach(item => {
        const nom = parseInt(String(item.nominal || '0').replace(/\D/g, ''), 10) || 0;
        if (nom > 0) {
          jurnalNonRutin.push({
            ID_Transaksi: idTrx, Periode_IPL: "'" + periodeAwal, Blok: blok, No_Rumah: "'" + noRumah,
            Nama_Pos: item.namaPos, Nominal_Pos: nom, Verifikator: auth.nama, Waktu_Verifikasi: waktuVerif
          });
        }
      });
      if (jurnalNonRutin.length > 0) simpanBanyakBarisByHeader(sheetSplit, jurnalNonRutin);

      let saldoAkhirNonRutin = saldoLama;
      if (totalAlokasiPos !== nominalTransfer) {
        saldoAkhirNonRutin = (saldoLama + nominalTransfer) - totalAlokasiPos;
        simpanSaldoRumahIPL_(ssIpl, blok, noRumah, saldoAkhirNonRutin, idTrx, waktuVerif);
      }

      const tagLabel = jenisBayar === 'INSIDENTIL' ? '[Insidentil Saja]' : '[Sukarela / Non-Wajib]';
      const periodeLabelNonRutin = `${periodeAwal} (${jenisBayar === 'INSIDENTIL' ? 'Insidentil' : 'Sukarela'})`;
      const ringkasanNonRutin = `${tagLabel} ${ringkasanParts.join(' | ')}`;
      const infoSaldoAkhir = saldoAkhirNonRutin < 0
        ? `Kurang Bayar Rutin Rp ${Math.abs(saldoAkhirNonRutin).toLocaleString('id-ID')}`
        : (saldoAkhirNonRutin > 0 ? `Titipan / Lebih Bayar Rp ${saldoAkhirNonRutin.toLocaleString('id-ID')}` : 'Lunas (Rp 0)');

      simpanBarisByHeader(sheetIpl, found._rowNum, {
        Periode_IPL: "'" + periodeLabelNonRutin, Status_Verifikasi: 'Terverifikasi', Verifikator: verifikatorInfo,
        Rincian_Split_Pos: ringkasanNonRutin, Saldo_Akhir_Rumah: infoSaldoAkhir
      });

      catatLogIPL(auth.nik, auth.nama, `Pengurus (${auth.role})`, `Verifikasi IPL (${jenisBayar})`, idTrx, `Blok ${blok}-${noRumah} (${periodeLabelNonRutin}) • ${ringkasanNonRutin} • Saldo: ${infoSaldoAkhir}`);
      return {
        success: true,
        message: `Pembayaran ${jenisBayar} ${idTrx} (${periodeAwal}) berhasil diverifikasi! Status Saldo Rumah: ${infoSaldoAkhir}.`
      };
    }

    const masterPosList = getMasterPosIPLData();
    const namaPosRutinSet = new Set(masterPosList.filter(p => p.periodeBerlaku === 'RUTIN').map(p => p.namaPos.toLowerCase()));
    const infoHunian = cekStatusDomisiliRumah_(blok, noRumah);

    let totalPosRutinOnly = 0;
    let adaPosRutinTerisi = false;
    daftarSplit.forEach(item => {
      const nom = parseInt(String(item.nominal || '0').replace(/\D/g, ''), 10) || 0;
      if (nom > 0 && namaPosRutinSet.has(String(item.namaPos || '').toLowerCase())) {
        adaPosRutinTerisi = true;
        totalPosRutinOnly += nom;
      }
    });

    const danaTersedia = saldoLama + nominalTransfer;
    const saldoAkhir = danaTersedia - totalAlokasiPos;
    const mulaiPeriodeRutin = (saldoLama < 0 && adaPosRutinTerisi) ? tambahBulanPeriode_(periodeAwal, 1) : periodeAwal;

    let jumlahBulanRutin = jmlBulanInput;
    if (totalPosRutinOnly > 0) {
      let sisa = totalPosRutinOnly;
      let cnt = 0;
      while (cnt < 24) {
        const perCek = tambahBulanPeriode_(mulaiPeriodeRutin, cnt);
        const tBln = hitungTarifBulanTertentu_(masterPosList, infoHunian.isDomisili, perCek);
        if (tBln <= 0 || sisa < tBln) break;
        sisa -= tBln;
        cnt++;
      }
      jumlahBulanRutin = Math.max(1, cnt);
    }

    const daftarPeriodeRutin = new Array();
    for (let i = 0; i < jumlahBulanRutin; i++) {
      daftarPeriodeRutin.push(tambahBulanPeriode_(mulaiPeriodeRutin, i));
    }

    const akhirPeriodeRutin = daftarPeriodeRutin[daftarPeriodeRutin.length - 1];
    let periodeLabel = periodeAwal;
    if (saldoLama < 0 && adaPosRutinTerisi) {
      periodeLabel = jumlahBulanRutin > 1
        ? `${periodeAwal} (Pelunasan) + ${mulaiPeriodeRutin} s/d ${akhirPeriodeRutin}`
        : `${periodeAwal} (Pelunasan) + ${akhirPeriodeRutin}`;
    } else if (jumlahBulanRutin > 1) {
      periodeLabel = `${periodeAwal} s/d ${akhirPeriodeRutin} (${jumlahBulanRutin} Bln)`;
    }
    if (saldoAkhir < 0 && adaPosRutinTerisi) {
      periodeLabel += ' (Cicilan)';
    }

    const jurnalRows = new Array();
    daftarSplit.forEach(item => {
      const nomTotal = parseInt(String(item.nominal || '0').replace(/\D/g, ''), 10) || 0;
      if (nomTotal <= 0) return;

      const posRules = masterPosList.filter(p => p.namaPos.toLowerCase() === String(item.namaPos || '').toLowerCase());
      const isPosRutin = posRules.length > 0 ? (posRules[0].periodeBerlaku === 'RUTIN') : true;

      if (isPosRutin && jumlahBulanRutin > 1) {
        let sisaAlokasiItem = nomTotal;
        daftarPeriodeRutin.forEach((perBln, idxBln) => {
          const pInt = parsePeriodeToInt_(perBln, 202601);
          const ruleBln = posRules.find(pr => pInt >= pr.mulaiInt && pInt <= pr.selesaiInt);
          const tarifItemBln = ruleBln ? ruleBln.nominalDefault : Math.floor(nomTotal / jumlahBulanRutin);
          const nomBaris = (idxBln === daftarPeriodeRutin.length - 1) ? sisaAlokasiItem : Math.min(sisaAlokasiItem, tarifItemBln);
          sisaAlokasiItem -= nomBaris;
          if (nomBaris > 0) {
            jurnalRows.push({
              ID_Transaksi: idTrx, Periode_IPL: "'" + perBln, Blok: blok, No_Rumah: "'" + noRumah,
              Nama_Pos: item.namaPos, Nominal_Pos: nomBaris, Verifikator: auth.nama, Waktu_Verifikasi: waktuVerif
            });
          }
        });
      } else {
        let periodeSatuBaris = daftarPeriodeRutin[0] || periodeAwal;
        if (!isPosRutin && posRules.length > 0 && posRules[0].periodeBerlaku !== 'RUTIN') {
          periodeSatuBaris = posRules[0].periodeBerlaku;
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

    const labelSaldoAkhir = saldoAkhir > 0
      ? `Titipan / Lebih Bayar Rp ${saldoAkhir.toLocaleString('id-ID')}`
      : (saldoAkhir < 0 ? `Kurang Bayar Rp ${Math.abs(saldoAkhir).toLocaleString('id-ID')} (Wajib dilunasi berikutnya)` : 'Lunas (Rp 0)');

    if (jurnalRows.length > 0) simpanBanyakBarisByHeader(sheetSplit, jurnalRows);
    simpanSaldoRumahIPL_(ssIpl, blok, noRumah, saldoAkhir, idTrx, waktuVerif);

    const ringkasanStr = ringkasanParts.length > 0 ? ringkasanParts.join(' | ') : `Pelunasan Kurang Bayar ${periodeAwal}`;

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
      if (selisihTrxIni !== 0) {
        const saldoSekarang = getSaldoRumahIPL_(ssIpl, blok, noRumah).saldo;
        simpanSaldoRumahIPL_(ssIpl, blok, noRumah, saldoSekarang - selisihTrxIni, `BATAL-${idTrx}`, waktuBatal);
      }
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
