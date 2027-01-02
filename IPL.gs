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
function ensureKolomJenisSplitSheet_(sheetSplit) {
  if (!sheetSplit || sheetSplit.getLastColumn() < 1) return;
  const headers = sheetSplit.getRange(1, 1, 1, sheetSplit.getLastColumn()).getDisplayValues()[0].map(h => String(h || '').trim());
  if (!headers.includes('Jenis_Pembayaran')) {
    sheetSplit.getRange(1, sheetSplit.getLastColumn() + 1).setValue('Jenis_Pembayaran').setFontWeight('bold');
  }
  if (!headers.includes('Keterangan_Jurnal')) {
    sheetSplit.getRange(1, sheetSplit.getLastColumn() + 1).setValue('Keterangan_Jurnal').setFontWeight('bold');
  }
}
function getOrCreateRincianSplitSheet_(ssTarget) {
  const ss = ssTarget || getIplSpreadsheet();
  let sheet = ss.getSheetByName(SHEET_RINCIAN_SPLIT_IPL);
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_RINCIAN_SPLIT_IPL);
    sheet.appendRow([
      'ID_Transaksi', 'Periode_IPL', 'Blok', 'No_Rumah',
      'Nama_Pos', 'Nominal_Pos', 'Verifikator', 'Waktu_Verifikasi',
      'Jenis_Pembayaran', 'Keterangan_Jurnal'
    ]);
    sheet.getRange(1, 1, 1, 10).setFontWeight('bold');
  } else {
    ensureKolomJenisSplitSheet_(sheet);
  }
  return sheet;
}
function ensureKolomPenyesuaianSaldoSheet_(sheetSaldo) {
  if (!sheetSaldo || sheetSaldo.getLastColumn() < 1) return;
  const headers = sheetSaldo.getRange(1, 1, 1, sheetSaldo.getLastColumn()).getDisplayValues()[0].map(h => String(h || '').trim());
  if (!headers.includes('Kurang_Bayar_Tarif')) {
    sheetSaldo.getRange(1, sheetSaldo.getLastColumn() + 1).setValue('Kurang_Bayar_Tarif').setFontWeight('bold');
  }
  if (!headers.includes('Keterangan_Penyesuaian')) {
    sheetSaldo.getRange(1, sheetSaldo.getLastColumn() + 1).setValue('Keterangan_Penyesuaian').setFontWeight('bold');
  }
}
function getOrCreateSaldoIplSheet_(ssTarget) {
  const ss = ssTarget || getIplSpreadsheet();
  let sheet = ss.getSheetByName(SHEET_SALDO_IPL);
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_SALDO_IPL);
    sheet.appendRow([
      'Blok', 'No_Rumah', 'Saldo_Lebih_Kurang', 'Status_Saldo', 'Terakhir_Diperbarui',
      'ID_Transaksi_Terakhir', 'Kurang_Bayar_Tarif', 'Keterangan_Penyesuaian'
    ]);
    sheet.getRange(1, 1, 1, 8).setFontWeight('bold');
  } else {
    ensureKolomPenyesuaianSaldoSheet_(sheet);
  }
  return sheet;
}
function getSaldoRumahIPL_(ssIpl, blok, noRumah) {
  const sheetSaldo = getOrCreateSaldoIplSheet_(ssIpl);
  const rows = bacaTabelByHeader(sheetSaldo);
  const found = rows.find(r => cocokRumah_(r['Blok'], r['No_Rumah'], blok, noRumah));
  const rawVal = found ? (parseInt(String(found['Saldo_Lebih_Kurang'] || '0').replace(/[^-\d]/g, ''), 10) || 0) : 0;
  const rawKurangTarif = found ? (parseInt(String(found['Kurang_Bayar_Tarif'] || '0').replace(/\D/g, ''), 10) || 0) : 0;
  const ketPenyesuaian = found ? String(found['Keterangan_Penyesuaian'] || '').trim() : '';
  return {
    rowNum: found ? found._rowNum : -1,
    saldo: Math.max(0, rawVal),
    kurangBayarTarif: Math.max(0, rawKurangTarif),
    ketPenyesuaian: ketPenyesuaian
  };
}
function simpanSaldoRumahIPL_(ssIpl, blok, noRumah, saldoBaru, idTrx, timestamp, kurangBayarTarifOpt, ketPenyesuaianOpt) {
  const sheetSaldo = getOrCreateSaldoIplSheet_(ssIpl);
  const info = getSaldoRumahIPL_(ssIpl, blok, noRumah);
  const noPad = normalisasiNoRumah_(noRumah);
  const saldoPositif = Math.max(0, Math.round(Number(saldoBaru) || 0));
  const kurangFix = (kurangBayarTarifOpt !== undefined && kurangBayarTarifOpt !== null)
    ? Math.max(0, Math.round(Number(kurangBayarTarifOpt) || 0))
    : info.kurangBayarTarif;
  const ketFix = (ketPenyesuaianOpt !== undefined && ketPenyesuaianOpt !== null)
    ? String(ketPenyesuaianOpt || '').trim()
    : (kurangFix > 0 ? info.ketPenyesuaian : '');
  let statusStr = 'Lunas (Rp 0)';
  if (kurangFix > 0 && saldoPositif > 0) {
    statusStr = `Saldo Titipan Rp ${saldoPositif.toLocaleString('id-ID')} | Kurang Bayar Tarif Rp ${kurangFix.toLocaleString('id-ID')}`;
  } else if (kurangFix > 0) {
    statusStr = `Kurang Bayar Penyesuaian Tarif Rp ${kurangFix.toLocaleString('id-ID')}`;
  } else if (saldoPositif > 0) {
    statusStr = 'Saldo Titipan / Lebih Bayar';
  }
  simpanBarisByHeader(sheetSaldo, info.rowNum, {
    Blok: String(blok).trim().toUpperCase(),
    No_Rumah: "'" + noPad,
    Saldo_Lebih_Kurang: saldoPositif,
    Status_Saldo: statusStr,
    Terakhir_Diperbarui: timestamp,
    ID_Transaksi_Terakhir: idTrx,
    Kurang_Bayar_Tarif: kurangFix,
    Keterangan_Penyesuaian: ketFix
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
  const cleanPin = String(authPin || '').trim();
  const auth = verifikasiAdmin(authNik, cleanPin);
  const pinRec = getWargaByNikOrHpFromSecurity(authNik);
  if ((!auth.valid || (!auth.canBantuIpl && !auth.canIpl)) && (!pinRec.found || pinRec.pin !== cleanPin)) {
    return { success: false };
  }
  const info = cekStatusDomisiliRumah_(blok, noRumah);
  return {
    success: true,
    nama: info.namaUtama,
    noHp: info.hpUtama,
    ketHunian: info.ketHunian,
    isDomisili: info.isDomisili
  };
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

function cekHakAksesIplWarga(identitasInput, pinInput, targetBlok, targetNoRumah, jenisBayarOpt) {
  const cleanPin = String(pinInput || '').trim();
  const adminCheck = verifikasiAdmin(identitasInput, cleanPin);
  if (adminCheck.valid && (adminCheck.canBantuIpl || adminCheck.canIpl)) return { success: true, bolehBayar: true, message: '' };
  const pinRecord = getWargaByNikOrHpFromSecurity(identitasInput);
  if (!pinRecord.found || pinRecord.pin !== cleanPin) return { success: false, bolehBayar: false, message: 'Verifikasi akun gagal.' };
  const jns = String(jenisBayarOpt || 'RUTIN').toUpperCase();
  if (jns === 'INSIDENTIL' || jns === 'SUKARELA' || jns === 'WAJIB') return { success: true, bolehBayar: true, message: '' };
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
      message: `Kewajiban Iuran Rutin unit Blok ${blok}-${normalisasiNoRumah_(noRumah)} saat ini ditanggung oleh Penyewa aktif (${penyewaObj['Nama_Kepala_Keluarga']}). Jika Anda ingin membayar Iuran Wajib Khusus, Insidentil, atau Sukarela, silakan ubah pilihan "Jenis Pembayaran IPL" di atas.`
    };
  }
  return { success: true, bolehBayar: true, message: '' };
}

function deteksiJenisBayarDariKeterangan_(ketWarga, rincianSplit) {
  const k = String(ketWarga || '').toUpperCase();
  const r = String(rincianSplit || '').toUpperCase();
  if (k.includes('[JENIS: SUKARELA]') || r.includes('[SUKARELA')) return 'SUKARELA';
  if (k.includes('[JENIS: INSIDENTIL]') || r.includes('[INSIDENTIL')) return 'INSIDENTIL';
  if (k.includes('[JENIS: WAJIB]') || r.includes('[WAJIB')) return 'WAJIB';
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

function getNextPeriodeIPL(blok, noRumah) {
  const ssIpl = getIplSpreadsheet();
  const sheetIpl = ssIpl.getSheetByName(SHEET_IPL);
  const now = new Date();
  const blnNow = now.getMonth() + 1;
  const thnNow = now.getFullYear();
  const defaultBulan = String(blnNow).padStart(2, '0');
  const defaultTahun = String(thnNow);
  const pNowInt = thnNow * 100 + blnNow;
  const masterPosList = getMasterPosIPLData();
  const infoHunian = (blok && noRumah) ? cekStatusDomisiliRumah_(blok, noRumah) : { isDomisili: true };
  const batasJendelaBln = 2;
  const daftarInsidentil = new Array();
  const daftarWajib = new Array();
  masterPosList.forEach(pos => {
    const okHunian = (pos.hunianScope === 'SEMUA') ||
                     (pos.hunianScope === 'DOMISILI' && infoHunian.isDomisili) ||
                     (pos.hunianScope === 'NON_DOMISILI' && !infoHunian.isDomisili);
    if (pos.periodeBerlaku === 'WAJIB') {
      if (okHunian && pNowInt >= pos.mulaiInt && pNowInt <= pos.selesaiInt) {
        daftarWajib.push({
          namaPos: pos.namaPos,
          periode: '',
          nominal: pos.nominalDefault
        });
      }
    } else if (pos.periodeBerlaku && pos.periodeBerlaku !== 'RUTIN' && pos.periodeBerlaku !== 'SUKARELA') {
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
      bulan: defaultBulan, tahun: defaultTahun, saldoRumah: 0, kurangBayarTarif: 0,
      tarifBulanan: tarifInit, isDomisili: infoHunian.isDomisili,
      daftarInsidentil: daftarInsidentil, daftarWajib: daftarWajib, periodeTerakhir: '',
      info: 'Belum ada riwayat pembayaran, disarankan periode bulan berjalan.'
    };
  }
  const namaPosRutinSet = new Set(
    masterPosList.filter(p => p.periodeBerlaku === 'RUTIN').map(p => p.namaPos.toLowerCase())
  );
  let maxVal = -1;
  let maxPeriodeAkhir = '';
  const sheetSplit = ssIpl.getSheetByName(SHEET_RINCIAN_SPLIT_IPL);
  if (sheetSplit) {
    bacaTabelByHeader(sheetSplit)
      .filter(s => cocokRumah_(s['Blok'], s['No_Rumah'], blok, noRumah))
      .forEach(s => {
        const nom = parseInt(String(s['Nominal_Pos'] || '0').replace(/[^-\d]/g, ''), 10) || 0;
        const jns = deteksiJenisJurnalSplit_(s, masterPosList);
        if (jns === 'RUTIN' && nom > 0) {
          const mPer = normalisasiPeriodeInput_(s['Periode_IPL']).match(/^(\d{2})\/(\d{4})$/);
          if (mPer) {
            const val = parseInt(mPer[2], 10) * 100 + parseInt(mPer[1], 10);
            if (val > maxVal) { maxVal = val; maxPeriodeAkhir = `${mPer[1]}/${mPer[2]}`; }
          }
        }
      });
  }
  const infoSaldo = getSaldoRumahIPL_(ssIpl, blok, noRumah);
  const saldoRumah = infoSaldo.saldo;
  const kurangBayarTarif = infoSaldo.kurangBayarTarif;
  const infoKurangStr = kurangBayarTarif > 0
    ? ` ⚠️ Terdapat Kurang Bayar Penyesuaian Tarif Rp ${kurangBayarTarif.toLocaleString('id-ID')} (${infoSaldo.ketPenyesuaian || 'Kenaikan tarif'}) yang otomatis ditambahkan ke tagihan.`
    : '';
  if (maxVal === -1) {
    const tarifInit = hitungTarifBulanTertentu_(masterPosList, infoHunian.isDomisili, `${defaultBulan}/${defaultTahun}`);
    const infoTitipan = saldoRumah > 0 ? ` (Tersedia Saldo Titipan / Lebih Bayar Rp ${saldoRumah.toLocaleString('id-ID')})` : '';
    return {
      bulan: defaultBulan, tahun: defaultTahun, saldoRumah: saldoRumah, kurangBayarTarif: kurangBayarTarif,
      tarifBulanan: tarifInit, isDomisili: infoHunian.isDomisili,
      daftarInsidentil: daftarInsidentil, daftarWajib: daftarWajib, periodeTerakhir: '',
      info: `Belum ada periode IPL rutin yang lunas penuh${infoTitipan}.${infoKurangStr}`
    };
  }
  const nextPeriode = tambahBulanPeriode_(maxPeriodeAkhir, 1);
  const pNext = nextPeriode.split('/');
  const tarifNext = hitungTarifBulanTertentu_(masterPosList, infoHunian.isDomisili, nextPeriode);
  const infoLebih = saldoRumah > 0 ? ` (Tersedia Saldo Titipan / Lebih Bayar Rp ${saldoRumah.toLocaleString('id-ID')} untuk melunasi periode ${nextPeriode})` : '';
  return {
    bulan: pNext[0], tahun: pNext[1], saldoRumah: saldoRumah, kurangBayarTarif: kurangBayarTarif,
    tarifBulanan: tarifNext, isDomisili: infoHunian.isDomisili,
    daftarInsidentil: daftarInsidentil, daftarWajib: daftarWajib, periodeTerakhir: maxPeriodeAkhir,
    info: `Periode IPL rutin lunas s/d ${maxPeriodeAkhir}. Periode berikutnya yang belum terbayar: ${nextPeriode}${infoLebih}.${infoKurangStr}`
  };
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
    const namaPosKhusus = String(iplData.namaPosKhusus || '').trim();
    let periodeLabel = periodeAwal;
    if (jenisBayar === 'RUTIN' && jmlBulan > 1) {
      periodeLabel = `${periodeAwal} s/d ${tambahBulanPeriode_(periodeAwal, jmlBulan - 1)} (${jmlBulan} Bln)`;
    } else if (jenisBayar === 'INSIDENTIL') {
      periodeLabel = `${periodeAwal} (Insidentil)`;
    } else if (jenisBayar === 'WAJIB') {
      periodeLabel = namaPosKhusus ? `${periodeAwal} (Wajib: ${namaPosKhusus})` : `${periodeAwal} (Wajib Khusus)`;
    } else if (jenisBayar === 'SUKARELA') {
      periodeLabel = `${periodeAwal} (Sukarela/Non-Wajib)`;
    }
    const infoRumah = cekStatusDomisiliRumah_(blok, noRumah);
    const nikPengaju = isAdminBantuIpl ? adminCheck.nik : pinRecord.nik;
    const noKKFinal = infoRumah.nomorKK || (isWargaValid ? pinRecord.noKK : nikPengaju);
    const tagJenis = `[JENIS: ${jenisBayar}]${namaPosKhusus ? ' [POS: ' + namaPosKhusus + ']' : ''}`;
    const ketAsli = String(iplData.keterangan || '').trim();
    const ketWargaFinal = `${tagJenis}${ketAsli ? ' ' + ketAsli : ''}${isAdminBantuIpl ? ` [Diinput Pengurus: ${adminCheck.nama}]` : ''}`;
    const ssIpl = getIplSpreadsheet();
    const sheetIpl = getOrCreateIplSheet(ssIpl);
    const idTrx = buatKodeUnikTransaksi_('IPL');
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
  const blokFilter = String(targetBlok || (!isAdminBantuIpl ? pinRecord.blok : '') || '').trim().toUpperCase();
  const rumahFilter = normalisasiNoRumah_(targetNoRumah || (!isAdminBantuIpl ? pinRecord.noRumah : ''));
  if (!blokFilter || !rumahFilter) return { success: true, list: new Array() };
  if (!isAdminBantuIpl) {
    const loginInfo = loginPortalUtama(identitasInput, cleanPIN);
    const daftarRumahAkun = (loginInfo.success && loginInfo.wargaData && loginInfo.wargaData.daftarRumah)
      ? loginInfo.wargaData.daftarRumah
      : new Array();
    const bolehLihatRumah = daftarRumahAkun.some(rmh => cocokRumah_(rmh.blok, rmh.noRumah, blokFilter, rumahFilter)) ||
                            cocokRumah_(pinRecord.blok, pinRecord.noRumah, blokFilter, rumahFilter);
    if (!bolehLihatRumah) {
      return { success: false, message: `Anda tidak memiliki akses ke riwayat IPL unit Blok ${blokFilter}-${rumahFilter}.` };
    }
  }
  const ssIpl = getIplSpreadsheet();
  const sheetIpl = getOrCreateIplSheet(ssIpl);
  const semuaTrx = bacaTabelByHeader(sheetIpl);
  const filteredTrx = semuaTrx.filter(r => cocokRumah_(r['Blok'], r['No_Rumah'], blokFilter, rumahFilter));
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
