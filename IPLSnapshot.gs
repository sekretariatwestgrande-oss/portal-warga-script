function getOrCreateSnapshotIplSheet_(ssTarget) {
  const ss = ssTarget || getIplSpreadsheet();
  let sheet = ss.getSheetByName(SHEET_SNAPSHOT_IPL);
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_SNAPSHOT_IPL);
    sheet.appendRow([
      'Periode_Snapshot', 'Waktu_Posting', 'Petugas_Posting', 'Blok', 'No_Rumah',
      'Nama_Penghuni_Pemilik', 'Status_Hunian', 'Tagihan_Wajib_Rutin',
      'Terbayar_Rutin', 'Sisa_Tagihan_Rutin', 'Terbayar_Insidentil', 'Terbayar_Sukarela',
      'Saldo_Titipan_Saat_Posting', 'Status_IPL_Rutin'
    ]);
    sheet.getRange(1, 1, 1, 14).setFontWeight('bold');
  }
  return sheet;
}

function deteksiJenisJurnalSplit_(spRow, masterPosList) {
  const jnsKol = String(spRow['Jenis_Pembayaran'] || '').trim().toUpperCase();
  if (jnsKol === 'RUTIN' || jnsKol === 'INSIDENTIL' || jnsKol === 'SUKARELA' || jnsKol === 'WAJIB' || jnsKol === 'DENDA' || jnsKol === 'PENYESUAIAN_TARIF') return jnsKol;
  const namaPos = String(spRow['Nama_Pos'] || '').trim().toLowerCase();
  if (namaPos.includes('penyesuaian tarif')) return 'PENYESUAIAN_TARIF';
  if (namaPos.includes('denda')) return 'DENDA';
  if (namaPos.includes('sukarela') || namaPos.includes('non-wajib')) return 'SUKARELA';
  if (namaPos.includes('insidentil')) return 'INSIDENTIL';
  const foundPos = (masterPosList || []).find(p => p.namaPos.toLowerCase() === namaPos);
  if (foundPos) {
    if (foundPos.periodeBerlaku === 'SUKARELA') return 'SUKARELA';
    if (foundPos.periodeBerlaku === 'WAJIB') return 'WAJIB';
    if (foundPos.periodeBerlaku !== 'RUTIN') return 'INSIDENTIL';
  }
  return 'RUTIN';
}
function kompensasiOtomatisSaldoTitipanUnit_(ssIpl, blok, noRumah, verifikatorNama, waktuProses, ketSumber) {
  const infoSaldo = getSaldoRumahIPL_(ssIpl, blok, noRumah);
  let sisaTitipan = infoSaldo.saldo;
  if (sisaTitipan <= 0) return { bulanTerlunasi: 0, daftarPeriode: [], sisaTitipan: 0 };
  const sheetSplit = getOrCreateRincianSplitSheet_(ssIpl);
  const rowsSplit = bacaTabelByHeader(sheetSplit);
  const masterPosList = getMasterPosIPLData();
  const infoHunian = cekStatusDomisiliRumah_(blok, noRumah);
  let maxVal = -1;
  let maxPeriodeAkhir = '';
  rowsSplit
    .filter(s => cocokRumah_(s['Blok'], s['No_Rumah'], blok, noRumah))
    .forEach(s => {
      const jns = deteksiJenisJurnalSplit_(s, masterPosList);
      if (jns === 'RUTIN') {
        const mPer = normalisasiPeriodeInput_(s['Periode_IPL']).match(/^(\d{2})\/(\d{4})$/);
        if (mPer) {
          const val = parseInt(mPer[2], 10) * 100 + parseInt(mPer[1], 10);
          if (val > maxVal) { maxVal = val; maxPeriodeAkhir = `${mPer[1]}/${mPer[2]}`; }
        }
      }
    });
  if (maxVal === -1) return { bulanTerlunasi: 0, daftarPeriode: [], sisaTitipan: sisaTitipan };
  let periodeCek = tambahBulanPeriode_(maxPeriodeAkhir, 1);
  const jurnalKompensasi = new Array();
  const daftarPeriodeLunas = new Array();
  let guard = 0;
  while (guard < 24) {
    guard++;
    const tarifBln = hitungTarifBulanTertentu_(masterPosList, infoHunian.isDomisili, periodeCek);
    if (tarifBln <= 0 || sisaTitipan < tarifBln) break;
    const pInt = parsePeriodeToInt_(periodeCek, 202601);
    masterPosList.forEach(pos => {
      if (pos.periodeBerlaku !== 'RUTIN') return;
      const okHunian = (pos.hunianScope === 'SEMUA') ||
                       (pos.hunianScope === 'DOMISILI' && infoHunian.isDomisili) ||
                       (pos.hunianScope === 'NON_DOMISILI' && !infoHunian.isDomisili);
      if (okHunian && pInt >= pos.mulaiInt && pInt <= pos.selesaiInt && pos.nominalDefault > 0) {
        jurnalKompensasi.push({
          ID_Transaksi: 'KOMPENSASI-SALDO',
          Periode_IPL: "'" + periodeCek,
          Blok: blok,
          No_Rumah: "'" + normalisasiNoRumah_(noRumah),
          Nama_Pos: pos.namaPos,
          Nominal_Pos: pos.nominalDefault,
          Verifikator: verifikatorNama,
          Waktu_Verifikasi: waktuProses,
          Jenis_Pembayaran: 'RUTIN',
          Keterangan_Jurnal: `Pelunasan otomatis dari Saldo Titipan (${ketSumber})`
        });
      }
    });
    sisaTitipan -= tarifBln;
    daftarPeriodeLunas.push(periodeCek);
    periodeCek = tambahBulanPeriode_(periodeCek, 1);
  }
  if (jurnalKompensasi.length > 0) {
    simpanBanyakBarisByHeader(sheetSplit, jurnalKompensasi);
    simpanSaldoRumahIPL_(
      ssIpl, blok, noRumah, sisaTitipan,
      'KOMPENSASI-SALDO', waktuProses,
      infoSaldo.kurangBayarTarif, infoSaldo.ketPenyesuaian
    );
  }
  return {
    bulanTerlunasi: daftarPeriodeLunas.length,
    daftarPeriode: daftarPeriodeLunas,
    sisaTitipan: sisaTitipan
  };
}

function hitungDataSnapshotIPLBulanan_(cleanPeriode) {
  const ssWarga = getWargaSpreadsheet();
  const rowsKK = bacaTabelByHeader(ssWarga.getSheetByName(SHEET_KK));
  const ssIpl = getIplSpreadsheet();
  const sheetSplit = getOrCreateRincianSplitSheet_(ssIpl);
  const rowsSplit = bacaTabelByHeader(sheetSplit);
  const rowsSaldo = bacaTabelByHeader(getOrCreateSaldoIplSheet_(ssIpl));
  const masterPosList = getMasterPosIPLData();
  const unitMap = new Map();
  rowsKK.forEach(k => {
    const blok = String(k['Blok'] || '').trim().toUpperCase();
    const noRumah = normalisasiNoRumah_(k['No_Rumah']);
    if (!blok || !noRumah) return;
    const key = `${blok}-${noRumah}`;
    const existing = unitMap.get(key);
    if (!existing || !isStatusOwnerOnly_(k['Status_Hunian'])) {
      unitMap.set(key, {
        blok: blok, noRumah: noRumah, nama: k['Nama_Kepala_Keluarga'] || '',
        hunian: k['Status_Hunian'] || '', isDomisili: !isStatusOwnerOnly_(k['Status_Hunian'])
      });
    }
  });
  const sortedUnits = Array.from(unitMap.values()).sort((a, b) => {
    if (a.blok !== b.blok) return a.blok.localeCompare(b.blok);
    return a.noRumah.localeCompare(b.noRumah, undefined, { numeric: true });
  });
  return sortedUnits.map(u => {
    const tagihanRutin = hitungTarifBulanTertentu_(masterPosList, u.isDomisili, cleanPeriode);
    let terbayarRutin = 0, terbayarInsidentil = 0, terbayarSukarela = 0;
    rowsSplit
      .filter(sp => cocokRumah_(sp['Blok'], sp['No_Rumah'], u.blok, u.noRumah) && String(sp['Periode_IPL'] || '').trim() === cleanPeriode)
      .forEach(sp => {
        const nom = parseInt(String(sp['Nominal_Pos'] || '0').replace(/\D/g, ''), 10) || 0;
        const jns = deteksiJenisJurnalSplit_(sp, masterPosList);
        if (jns === 'RUTIN') terbayarRutin += nom;
        else if (jns === 'INSIDENTIL') terbayarInsidentil += nom;
        else if (jns === 'SUKARELA') terbayarSukarela += nom;
      });
    const saldoRow = rowsSaldo.find(s => cocokRumah_(s['Blok'], s['No_Rumah'], u.blok, u.noRumah));
    const saldoTitipan = saldoRow ? Math.max(0, parseInt(String(saldoRow['Saldo_Lebih_Kurang'] || '0').replace(/[^-\d]/g, ''), 10) || 0) : 0;
    const sisaTagihanRutin = Math.max(0, tagihanRutin - terbayarRutin);
    let statusIpl = 'Belum Terbayar';
    if (tagihanRutin === 0) statusIpl = 'Bebas Tagihan Rutin';
    else if (sisaTagihanRutin === 0) statusIpl = 'Lunas';
    return {
      blok: u.blok, noRumah: u.noRumah, nama: u.nama, hunian: u.hunian,
      tagihanRutin: tagihanRutin, terbayarRutin: terbayarRutin, sisaTagihanRutin: sisaTagihanRutin,
      terbayarInsidentil: terbayarInsidentil, terbayarSukarela: terbayarSukarela,
      saldoTitipan: saldoTitipan, statusIpl: statusIpl
    };
  });
}
function cekStatusSnapshotIPLBulanan(authNik, authPin, periodeBulanTahun) {
  const auth = verifikasiAdmin(authNik, authPin);
  if (!auth.valid || (!auth.canIpl && !auth.isSuper)) return { success: false };
  const cleanPeriode = String(periodeBulanTahun || '').trim();
  const ss = getIplSpreadsheet();
  const sheetSnap = ss.getSheetByName(SHEET_SNAPSHOT_IPL);
  if (!sheetSnap) return { success: true, locked: false };
  const matched = bacaTabelByHeader(sheetSnap).filter(r => r['Periode_Snapshot'] === cleanPeriode);
  if (matched.length === 0) return { success: true, locked: false };
  return {
    success: true, locked: true, count: matched.length,
    waktu: matched[0]['Waktu_Posting'] || '-',
    petugas: matched[0]['Petugas_Posting'] || '-'
  };
}
function eksekusiPostingSnapshotIPL_(ss, cleanPeriode, petugasStr) {
  const sheetSnap = getOrCreateSnapshotIplSheet_(ss);
  const existingRows = bacaTabelByHeader(sheetSnap);
  for (let i = existingRows.length - 1; i >= 0; i--) {
    if (existingRows[i]['Periode_Snapshot'] === cleanPeriode) sheetSnap.deleteRow(existingRows[i]._rowNum);
  }
  const dataList = hitungDataSnapshotIPLBulanan_(cleanPeriode);
  const waktuPost = Utilities.formatDate(new Date(), "Asia/Jakarta", "dd/MM/yyyy HH:mm:ss");
  const snapRows = dataList.map(d => ({
    Periode_Snapshot: "'" + cleanPeriode, Waktu_Posting: waktuPost, Petugas_Posting: petugasStr,
    Blok: d.blok, No_Rumah: "'" + d.noRumah, Nama_Penghuni_Pemilik: d.nama, Status_Hunian: d.hunian,
    Tagihan_Wajib_Rutin: d.tagihanRutin, Terbayar_Rutin: d.terbayarRutin, Sisa_Tagihan_Rutin: d.sisaTagihanRutin,
    Terbayar_Insidentil: d.terbayarInsidentil, Terbayar_Sukarela: d.terbayarSukarela,
    Saldo_Titipan_Saat_Posting: d.saldoTitipan, Status_IPL_Rutin: d.statusIpl
  }));
  if (snapRows.length > 0) simpanBanyakBarisByHeader(sheetSnap, snapRows);
  return snapRows.length;
}
function postingSnapshotIPLBulanan(authNik, authPin, periodeBulanTahun) {
  const auth = verifikasiAdmin(authNik, authPin);
  if (!auth.valid || (!auth.canIpl && !auth.isSuper)) return { success: false, message: 'Akses ditolak!' };
  const cleanPeriode = String(periodeBulanTahun || '').trim();
  if (!/^(0[1-9]|1[0-2])\/\d{4}$/.test(cleanPeriode)) return { success: false, message: 'Format periode wajib MM/YYYY.' };
  try {
    const ss = getIplSpreadsheet();
    const sheetSnap = getOrCreateSnapshotIplSheet_(ss);
    if (bacaTabelByHeader(sheetSnap).some(r => r['Periode_Snapshot'] === cleanPeriode)) {
      return { success: false, message: `Periode ${cleanPeriode} sudah TERKUNCI. Klik "🔓 Unposting / Buka Kunci" terlebih dahulu jika ingin merevisi.` };
    }
    const totalUnit = eksekusiPostingSnapshotIPL_(ss, cleanPeriode, `${auth.nama} (${auth.role})`);
    catatLogIPL(auth.nik, auth.nama, `Pengurus (${auth.role})`, 'Posting Snapshot IPL', cleanPeriode, `Tutup buku ${totalUnit} unit rumah periode ${cleanPeriode}`);
    return { success: true, message: `Tutup buku IPL periode ${cleanPeriode} (${totalUnit} unit rumah) berhasil di-posting & dikunci!` };
  } catch (error) {
    return { success: false, message: 'Gagal mem-posting snapshot IPL: ' + error.toString() };
  }
}
function unpostingSnapshotIPLBulanan(authNik, authPin, periodeBulanTahun, alasanUnpost) {
  const auth = verifikasiAdmin(authNik, authPin);
  if (!auth.valid || (!auth.canIpl && !auth.isSuper)) return { success: false, message: 'Akses ditolak!' };
  const cleanPeriode = String(periodeBulanTahun || '').trim();
  try {
    const ss = getIplSpreadsheet();
    const sheetSnap = getOrCreateSnapshotIplSheet_(ss);
    const existingRows = bacaTabelByHeader(sheetSnap);
    let hapusCount = 0;
    for (let i = existingRows.length - 1; i >= 0; i--) {
      if (existingRows[i]['Periode_Snapshot'] === cleanPeriode) { sheetSnap.deleteRow(existingRows[i]._rowNum); hapusCount++; }
    }
    if (hapusCount === 0) return { success: false, message: `Periode ${cleanPeriode} belum pernah di-posting.` };
    catatLogIPL(auth.nik, auth.nama, `Pengurus (${auth.role})`, 'Unposting Snapshot IPL', cleanPeriode, `Buka kunci ${hapusCount} baris ${cleanPeriode}. Alasan: ${alasanUnpost || '-'}`);
    return { success: true, message: `Kunci tutup buku IPL periode ${cleanPeriode} berhasil dibuka (Unposting).` };
  } catch (error) {
    return { success: false, message: 'Gagal membuka kunci snapshot IPL: ' + error.toString() };
  }
}

function exportLaporanIPLBulanan(authNik, authPin, periodeBulanTahun, filterBlokOpt) {
  const auth = verifikasiAdmin(authNik, authPin);
  if (!auth.valid || (!auth.canIpl && !auth.isSuper)) return { success: false, message: 'Akses ditolak!' };
  const cleanPeriode = String(periodeBulanTahun || '').trim();
  const cleanBlok = String(filterBlokOpt || '').trim().toUpperCase();
  if (!/^(0[1-9]|1[0-2])\/\d{4}$/.test(cleanPeriode)) return { success: false, message: 'Format periode wajib MM/YYYY.' };
  const ss = getIplSpreadsheet();
  const sheetSnap = ss.getSheetByName(SHEET_SNAPSHOT_IPL);
  const snapRows = sheetSnap
    ? bacaTabelByHeader(sheetSnap).filter(r => r['Periode_Snapshot'] === cleanPeriode && (!cleanBlok || String(r['Blok'] || '').toUpperCase() === cleanBlok))
    : [];
  const headers = [
    'Periode', 'Sumber_Data', 'Blok', 'No_Rumah', 'Nama_Penghuni_Pemilik', 'Status_Hunian',
    'Tagihan_Wajib_Rutin', 'Terbayar_Rutin', 'Sisa_Tagihan_Rutin', 'Terbayar_Insidentil', 'Terbayar_Sukarela',
    'Saldo_Titipan', 'Status_IPL_Rutin'
  ];
  const csvLines = [headers.join(',')];
  let sumberLabel = 'LIVE';
  if (snapRows.length > 0) {
    sumberLabel = 'SNAPSHOT';
    snapRows.forEach(r => {
      csvLines.push([
        `"${cleanPeriode}"`, `"SNAPSHOT (${String(r['Waktu_Posting'] || '-').replace(/"/g, '""')})"`,
        `"${r['Blok'] || ''}"`, `"${normalisasiNoRumah_(r['No_Rumah'])}"`,
        `"${String(r['Nama_Penghuni_Pemilik'] || '').replace(/"/g, '""')}"`,
        `"${String(r['Status_Hunian'] || '').replace(/"/g, '""')}"`,
        r['Tagihan_Wajib_Rutin'] || r['Tagihan_Wajib_Bulanan'] || '0',
        r['Terbayar_Rutin'] || r['Total_Terbayar_Periode'] || '0',
        r['Sisa_Tagihan_Rutin'] || r['Sisa_Tunggakan_Periode'] || '0',
        r['Terbayar_Insidentil'] || '0', r['Terbayar_Sukarela'] || '0',
        r['Saldo_Titipan_Saat_Posting'] || r['Saldo_Lebih_Kurang_Saat_Posting'] || '0',
        `"${String(r['Status_IPL_Rutin'] || r['Status_IPL_Periode'] || '-').replace(/"/g, '""')}"`
      ].join(','));
    });
  } else {
    const dataLive = hitungDataSnapshotIPLBulanan_(cleanPeriode).filter(d => !cleanBlok || d.blok === cleanBlok);
    dataLive.forEach(row => {
      csvLines.push([
        `"${cleanPeriode}"`, `"DATA LIVE"`, `"${row.blok}"`, `"${row.noRumah}"`,
        `"${String(row.nama || '').replace(/"/g, '""')}"`, `"${String(row.hunian || '').replace(/"/g, '""')}"`,
        row.tagihanRutin, row.terbayarRutin, row.sisaTagihanRutin, row.terbayarInsidentil, row.terbayarSukarela,
        row.saldoTitipan, `"${row.statusIpl}"`
      ].join(','));
    });
  }
  catatLogIPL(auth.nik, auth.nama, `Pengurus (${auth.role})`, 'Ekspor Rekap IPL Bulanan', cleanPeriode, `Ekspor CSV IPL ${cleanPeriode} (${sumberLabel})`);
  return {
    success: true, sumber: sumberLabel,
    fileName: `Rekap_IPL_PatraGrande_${cleanPeriode.replace('/', '-')}_${sumberLabel}.csv`,
    csvContent: '\uFEFF' + csvLines.join('\n')
  };
}

function rekalkulasiTransaksiRapelTerverifikasi(authNik, authPin, periodeMulaiPerubahan) {
  const auth = verifikasiAdmin(authNik, authPin);
  if (!auth.valid || (!auth.canIpl && !auth.isSuper)) {
    return { success: false, message: 'Akses ditolak! Hanya Bendahara IPL / Super Admin yang berhak.' };
  }
  const cleanMulai = normalisasiPeriodeInput_(periodeMulaiPerubahan);
  if (!/^(0[1-9]|1[0-2])\/\d{4}$/.test(cleanMulai)) {
    return { success: false, message: 'Periode mulai perubahan tarif wajib berformat MM/YYYY (contoh: 07/2026).' };
  }
  const mulaiInt = parsePeriodeToInt_(cleanMulai, 202601);
  const ssIpl = getIplSpreadsheet();
  const sheetSplit = getOrCreateRincianSplitSheet_(ssIpl);
  const allSplit = bacaTabelByHeader(sheetSplit);
  const masterPosList = getMasterPosIPLData();
  const unitPeriodePosMap = {};
  allSplit.forEach(sp => {
    const pStr = normalisasiPeriodeInput_(sp['Periode_IPL']);
    const pInt = parsePeriodeToInt_(pStr, 0);
    if (pInt < mulaiInt) return;
    const jnsRow = deteksiJenisJurnalSplit_(sp, masterPosList);
    if (jnsRow !== 'RUTIN' && jnsRow !== 'PENYESUAIAN_TARIF') return;
    const blok = String(sp['Blok'] || '').trim().toUpperCase();
    const noRumah = normalisasiNoRumah_(sp['No_Rumah']);
    if (!blok || !noRumah) return;
    const unitKey = `${blok}-${noRumah}`;
    if (!unitPeriodePosMap[unitKey]) unitPeriodePosMap[unitKey] = { blok: blok, noRumah: noRumah, perMap: {} };
    if (!unitPeriodePosMap[unitKey].perMap[pStr]) {
      unitPeriodePosMap[unitKey].perMap[pStr] = { adaRutin: false, posTerbayar: {} };
    }
    const nom = parseInt(String(sp['Nominal_Pos'] || '0').replace(/[^-\d]/g, ''), 10) || 0;
    const posNameClean = String(sp['Nama_Pos'] || '').replace(/^Penyesuaian Tarif\s*-\s*/i, '').trim();
    if (jnsRow === 'RUTIN' && nom > 0) {
      unitPeriodePosMap[unitKey].perMap[pStr].adaRutin = true;
    }
    if (posNameClean && !posNameClean.toLowerCase().startsWith('pelunasan penyesuaian')) {
      unitPeriodePosMap[unitKey].perMap[pStr].posTerbayar[posNameClean] =
        (unitPeriodePosMap[unitKey].perMap[pStr].posTerbayar[posNameClean] || 0) + nom;
    }
  });
  const unitKeys = Object.keys(unitPeriodePosMap);
  if (unitKeys.length === 0) {
    return { success: true, message: `Tidak ditemukan jurnal IPL rutin terverifikasi untuk periode >= ${cleanMulai}.` };
  }
  const now = new Date();
  const waktuRekal = Utilities.formatDate(now, "Asia/Jakarta", "dd/MM/yyyy HH:mm:ss");
  const periodeProsesRekal = Utilities.formatDate(now, "Asia/Jakarta", "MM/yyyy");
  const idTrxRekal = `REKAL-${cleanMulai.replace('/', '')}`;
  const ketJurnalRekal = `Rekalkulasi Tarif Mulai ${cleanMulai} (Diproses Periode ${periodeProsesRekal} • ${waktuRekal})`;
  const jurnalPenyesuaianRows = new Array();
  let unitNaikCount = 0;
  let unitTurunCount = 0;
  let totalSelisihNaik = 0;
  let totalSelisihTurun = 0;
  let totalBulanKompensasiOtomatis = 0;
  unitKeys.forEach(uKey => {
    const uObj = unitPeriodePosMap[uKey];
    const infoHunian = cekStatusDomisiliRumah_(uObj.blok, uObj.noRumah);
    let selisihNettoUnit = 0;
    const catatanPeriodeList = [];
    Object.keys(uObj.perMap).sort((a, b) => parsePeriodeToInt_(a, 0) - parsePeriodeToInt_(b, 0)).forEach(perStr => {
      const dataPer = uObj.perMap[perStr];
      if (!dataPer.adaRutin) return;
      const pInt = parsePeriodeToInt_(perStr, 202601);
      const tarifSeharusnyaPerPos = {};
      masterPosList.forEach(pos => {
        if (pos.periodeBerlaku !== 'RUTIN') return;
        const okHunian = (pos.hunianScope === 'SEMUA') ||
                         (pos.hunianScope === 'DOMISILI' && infoHunian.isDomisili) ||
                         (pos.hunianScope === 'NON_DOMISILI' && !infoHunian.isDomisili);
        if (okHunian && pInt >= pos.mulaiInt && pInt <= pos.selesaiInt) {
          tarifSeharusnyaPerPos[pos.namaPos] = (tarifSeharusnyaPerPos[pos.namaPos] || 0) + pos.nominalDefault;
        }
      });
      const semuaNamaPos = new Set([...Object.keys(dataPer.posTerbayar), ...Object.keys(tarifSeharusnyaPerPos)]);
      let selisihBulanIni = 0;
      semuaNamaPos.forEach(namaPos => {
        const sudahBayarPos = dataPer.posTerbayar[namaPos] || 0;
        const tarifBaruPos = tarifSeharusnyaPerPos[namaPos] || 0;
        const diffPos = tarifBaruPos - sudahBayarPos;
        if (diffPos !== 0) {
          jurnalPenyesuaianRows.push({
            ID_Transaksi: idTrxRekal,
            Periode_IPL: "'" + perStr,
            Blok: uObj.blok,
            No_Rumah: "'" + uObj.noRumah,
            Nama_Pos: namaPos,
            Nominal_Pos: diffPos,
            Verifikator: auth.nama,
            Waktu_Verifikasi: waktuRekal,
            Jenis_Pembayaran: 'PENYESUAIAN_TARIF',
            Keterangan_Jurnal: ketJurnalRekal
          });
          selisihBulanIni += diffPos;
        }
      });
      if (selisihBulanIni > 0) {
        selisihNettoUnit += selisihBulanIni;
        catatanPeriodeList.push(`${perStr} (+Rp ${selisihBulanIni.toLocaleString('id-ID')})`);
      } else if (selisihBulanIni < 0) {
        selisihNettoUnit += selisihBulanIni;
        catatanPeriodeList.push(`${perStr} (-Rp ${Math.abs(selisihBulanIni).toLocaleString('id-ID')})`);
      }
    });
    const infoSaldo = getSaldoRumahIPL_(ssIpl, uObj.blok, uObj.noRumah);
    let saldoTitipanBaru = infoSaldo.saldo;
    let kurangTarifBaru = infoSaldo.kurangBayarTarif;
    let ketPenyesuaianBaru = infoSaldo.ketPenyesuaian;
    if (selisihNettoUnit > 0) {
      let tambahanKurang = selisihNettoUnit;
      if (saldoTitipanBaru > 0) {
        const potongTitipan = Math.min(saldoTitipanBaru, tambahanKurang);
        saldoTitipanBaru -= potongTitipan;
        tambahanKurang -= potongTitipan;
      }
      kurangTarifBaru += tambahanKurang;
      ketPenyesuaianBaru = `Tarif baru mulai ${cleanMulai}: ${catatanPeriodeList.join(', ')}`;
      simpanSaldoRumahIPL_(
        ssIpl, uObj.blok, uObj.noRumah, saldoTitipanBaru,
        idTrxRekal, waktuRekal,
        kurangTarifBaru, kurangTarifBaru > 0 ? ketPenyesuaianBaru : ''
      );
      unitNaikCount++;
      totalSelisihNaik += selisihNettoUnit;
    } else if (selisihNettoUnit < 0) {
      let kelebihanKembali = Math.abs(selisihNettoUnit);
      if (kurangTarifBaru > 0) {
        const potongKurang = Math.min(kurangTarifBaru, kelebihanKembali);
        kurangTarifBaru -= potongKurang;
        kelebihanKembali -= potongKurang;
      }
      saldoTitipanBaru += kelebihanKembali;
      simpanSaldoRumahIPL_(
        ssIpl, uObj.blok, uObj.noRumah, saldoTitipanBaru,
        idTrxRekal, waktuRekal,
        kurangTarifBaru, kurangTarifBaru > 0 ? ketPenyesuaianBaru : ''
      );
      unitTurunCount++;
      totalSelisihTurun += Math.abs(selisihNettoUnit);
    }
    const hasilKomp = kompensasiOtomatisSaldoTitipanUnit_(ssIpl, uObj.blok, uObj.noRumah, auth.nama, waktuRekal, `Rekalkulasi ${cleanMulai}`);
    totalBulanKompensasiOtomatis += (hasilKomp.bulanTerlunasi || 0);
  });
  if (jurnalPenyesuaianRows.length > 0) {
    simpanBanyakBarisByHeader(sheetSplit, jurnalPenyesuaianRows);
  }
  const ringkasanLog = `Jurnal Penyesuaian: ${jurnalPenyesuaianRows.length} baris | Naik: ${unitNaikCount} unit (Rp ${totalSelisihNaik.toLocaleString('id-ID')}) | Turun: ${unitTurunCount} unit (Rp ${totalSelisihTurun.toLocaleString('id-ID')}) | Kompensasi Periode Baru: ${totalBulanKompensasiOtomatis} bln`;
  catatLogIPL(auth.nik, auth.nama, `Pengurus (${auth.role})`, 'Rekalkulasi Penyesuaian Tarif IPL', cleanMulai, ringkasanLog);
  return {
    success: true,
    message:
      `Rekalkulasi selesai & tercatat di Jurnal Split (${jurnalPenyesuaianRows.length} baris penyesuaian pada periode asal)!\n` +
      `• Kenaikan tarif: ${unitNaikCount} unit (+Rp ${totalSelisihNaik.toLocaleString('id-ID')})\n` +
      `• Penurunan tarif: ${unitTurunCount} unit (-Rp ${totalSelisihTurun.toLocaleString('id-ID')})\n` +
      `• Kompensasi otomatis Saldo Titipan ke periode baru: ${totalBulanKompensasiOtomatis} bulan terlunasi.`
  };
}

function autoPostingSnapshotIPLBulananTrigger() {
  const now = new Date();
  let bln = now.getMonth();
  let thn = now.getFullYear();
  if (bln === 0) { bln = 12; thn -= 1; }
  const periodeLalu = String(bln).padStart(2, '0') + '/' + String(thn);
  const ss = getIplSpreadsheet();
  const sheetSnap = getOrCreateSnapshotIplSheet_(ss);
  if (bacaTabelByHeader(sheetSnap).some(r => r['Periode_Snapshot'] === periodeLalu)) return;
  const totalUnit = eksekusiPostingSnapshotIPL_(ss, periodeLalu, 'SISTEM OTOMATIS (Trigger Bulanan)');
  catatLogIPL('SYSTEM', 'Trigger Otomatis', 'Sistem', 'Auto-Posting Snapshot IPL', periodeLalu, `Tutup buku otomatis ${totalUnit} unit rumah periode ${periodeLalu}`);
}
