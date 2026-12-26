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
  if (jnsKol === 'RUTIN' || jnsKol === 'INSIDENTIL' || jnsKol === 'SUKARELA' || jnsKol === 'DENDA') return jnsKol;
  const namaPos = String(spRow['Nama_Pos'] || '').trim().toLowerCase();
  if (namaPos.includes('denda')) return 'DENDA';
  if (namaPos.includes('sukarela') || namaPos.includes('non-wajib')) return 'SUKARELA';
  if (namaPos.includes('insidentil')) return 'INSIDENTIL';
  const foundPos = (masterPosList || []).find(p => p.namaPos.toLowerCase() === namaPos);
  if (foundPos) {
    if (foundPos.periodeBerlaku === 'SUKARELA') return 'SUKARELA';
    if (foundPos.periodeBerlaku !== 'RUTIN') return 'INSIDENTIL';
  }
  return 'RUTIN';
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
  const cleanMulai = String(periodeMulaiPerubahan || '').trim();
  if (!/^(0[1-9]|1[0-2])\/\d{4}$/.test(cleanMulai)) {
    return { success: false, message: 'Periode mulai perubahan tarif wajib berformat MM/YYYY (contoh: 07/2026).' };
  }
  const mulaiInt = parsePeriodeToInt_(cleanMulai, 202601);
  const ssIpl = getIplSpreadsheet();
  const sheetIpl = getOrCreateIplSheet(ssIpl);
  const sheetSplit = getOrCreateRincianSplitSheet_(ssIpl);
  const allTrx = bacaTabelByHeader(sheetIpl);
  const allSplit = bacaTabelByHeader(sheetSplit);
  const kandidatIds = new Set();
  allSplit.forEach(sp => {
    const pInt = parsePeriodeToInt_(sp['Periode_IPL'], 0);
    if (pInt >= mulaiInt && deteksiJenisJurnalSplit_(sp, []) === 'RUTIN') {
      kandidatIds.add(sp['ID_Transaksi']);
    }
  });
  if (kandidatIds.size === 0) {
    return { success: true, message: `Tidak ditemukan transaksi IPL rutin terverifikasi yang mencakup periode >= ${cleanMulai}.` };
  }
  let hitungUlangCount = 0;
  allTrx.forEach(trx => {
    const idT = trx['ID_Transaksi'];
    if (!kandidatIds.has(idT) || trx['Status_Verifikasi'] !== 'Terverifikasi') return;
    if (deteksiJenisBayarDariKeterangan_(trx['Keterangan_Warga'], trx['Rincian_Split_Pos']) !== 'RUTIN') return;
    const matchAwal = String(trx['Periode_IPL'] || '').match(/(\d{2})\/(\d{4})/);
    if (!matchAwal) return;
    const periodeAwalTrx = `${matchAwal[1]}/${matchAwal[2]}`;
    const batalRes = batalkanVerifikasiIPL(authNik, authPin, idT, `Rekalkulasi otomatis tarif baru mulai ${cleanMulai}`);
    if (!batalRes.success) return;
    const detRes = getDetailVerifikasiIPL(authNik, authPin, idT, periodeAwalTrx);
    if (!detRes.success) return;
    const splitPayload = (detRes.daftarPos || []).map(p => ({ namaPos: p.namaPos, nominal: p.nominalSaran }));
    const verifRes = verifikasiStatusIPL(authNik, authPin, idT, 'Terverifikasi', periodeAwalTrx, splitPayload, detRes.saranDenda || 0, false);
    if (verifRes.success) hitungUlangCount++;
  });
  catatLogIPL(auth.nik, auth.nama, `Pengurus (${auth.role})`, 'Rekalkulasi Massal IPL', cleanMulai, `Menghitung ulang ${hitungUlangCount} transaksi terverifikasi mulai ${cleanMulai}`);
  return {
    success: true,
    message: `Rekalkulasi massal selesai! Sebanyak ${hitungUlangCount} transaksi IPL terverifikasi telah dihitung ulang mengikuti tarif baru mulai ${cleanMulai} (selisih dana dialokasikan ke Saldo Titipan / Lebih Bayar).`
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
