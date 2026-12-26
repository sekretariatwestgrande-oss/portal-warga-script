function getOrCreateSnapshotIplSheet_(ssTarget) {
  const ss = ssTarget || getIplSpreadsheet();
  let sheet = ss.getSheetByName(SHEET_SNAPSHOT_IPL);
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_SNAPSHOT_IPL);
    sheet.appendRow([
      'Periode_Snapshot', 'Waktu_Posting', 'Petugas_Posting', 'Blok', 'No_Rumah',
      'Nama_Penghuni_Pemilik', 'Status_Hunian', 'Tagihan_Wajib_Bulanan',
      'Total_Terbayar_Periode', 'Sisa_Tunggakan_Periode', 'Saldo_Lebih_Kurang_Saat_Posting', 'Status_IPL_Periode'
    ]);
    sheet.getRange(1, 1, 1, 12).setFontWeight('bold');
  }
  return sheet;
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
        blok: blok,
        noRumah: noRumah,
        nama: k['Nama_Kepala_Keluarga'] || '',
        hunian: k['Status_Hunian'] || '',
        isDomisili: !isStatusOwnerOnly_(k['Status_Hunian'])
      });
    }
  });

  const sortedUnits = Array.from(unitMap.values()).sort((a, b) => {
    if (a.blok !== b.blok) return a.blok.localeCompare(b.blok);
    return a.noRumah.localeCompare(b.noRumah, undefined, { numeric: true });
  });

  return sortedUnits.map(u => {
    const tagihanWajib = hitungTarifBulanTertentu_(masterPosList, u.isDomisili, cleanPeriode);
    const terbayar = rowsSplit
      .filter(sp => cocokRumah_(sp['Blok'], sp['No_Rumah'], u.blok, u.noRumah) &&
                    String(sp['Periode_IPL'] || '').trim() === cleanPeriode &&
                    String(sp['Nama_Pos'] || '').toLowerCase() !== 'denda keterlambatan')
      .reduce((acc, sp) => acc + (parseInt(String(sp['Nominal_Pos'] || '0').replace(/\D/g, ''), 10) || 0), 0);
    const saldoRow = rowsSaldo.find(s => cocokRumah_(s['Blok'], s['No_Rumah'], u.blok, u.noRumah));
    const saldoSaatIni = saldoRow ? (parseInt(String(saldoRow['Saldo_Lebih_Kurang'] || '0').replace(/[^-\d]/g, ''), 10) || 0) : 0;
    const tunggakan = Math.max(0, tagihanWajib - terbayar);
    let statusIpl = 'Belum Bayar';
    if (tagihanWajib === 0) statusIpl = 'Bebas Tagihan';
    else if (tunggakan === 0) statusIpl = 'Lunas';
    else if (terbayar > 0) statusIpl = 'Bayar Sebagian';

    return {
      blok: u.blok, noRumah: u.noRumah, nama: u.nama, hunian: u.hunian,
      tagihanWajib: tagihanWajib, terbayar: terbayar, tunggakan: tunggakan,
      saldoSaatIni: saldoSaatIni, statusIpl: statusIpl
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
    if (existingRows[i]['Periode_Snapshot'] === cleanPeriode) {
      sheetSnap.deleteRow(existingRows[i]._rowNum);
    }
  }
  const dataList = hitungDataSnapshotIPLBulanan_(cleanPeriode);
  const waktuPost = Utilities.formatDate(new Date(), "Asia/Jakarta", "dd/MM/yyyy HH:mm:ss");
  const snapRows = dataList.map(d => ({
    Periode_Snapshot: "'" + cleanPeriode, Waktu_Posting: waktuPost, Petugas_Posting: petugasStr,
    Blok: d.blok, No_Rumah: "'" + d.noRumah, Nama_Penghuni_Pemilik: d.nama, Status_Hunian: d.hunian,
    Tagihan_Wajib_Bulanan: d.tagihanWajib, Total_Terbayar_Periode: d.terbayar,
    Sisa_Tunggakan_Periode: d.tunggakan, Saldo_Lebih_Kurang_Saat_Posting: d.saldoSaatIni,
    Status_IPL_Periode: d.statusIpl
  }));
  if (snapRows.length > 0) simpanBanyakBarisByHeader(sheetSnap, snapRows);
  return snapRows.length;
}
function postingSnapshotIPLBulanan(authNik, authPin, periodeBulanTahun) {
  const auth = verifikasiAdmin(authNik, authPin);
  if (!auth.valid || (!auth.canIpl && !auth.isSuper)) {
    return { success: false, message: 'Akses ditolak! Hanya Bendahara IPL / Super Admin yang berwenang.' };
  }
  const cleanPeriode = String(periodeBulanTahun || '').trim();
  if (!/^(0[1-9]|1[0-2])\/\d{4}$/.test(cleanPeriode)) {
    return { success: false, message: 'Format periode wajib MM/YYYY (contoh: 11/2026).' };
  }
  try {
    const ss = getIplSpreadsheet();
    const sheetSnap = getOrCreateSnapshotIplSheet_(ss);
    const sudahAda = bacaTabelByHeader(sheetSnap).some(r => r['Periode_Snapshot'] === cleanPeriode);
    if (sudahAda) {
      return {
        success: false,
        message: `Periode ${cleanPeriode} sudah berstatus TERKUNCI (Posted). Klik tombol "🔓 Unposting / Buka Kunci" terlebih dahulu jika ingin merevisi snapshot IPL periode ini.`
      };
    }
    const petugasStr = `${auth.nama} (${auth.role})`;
    const totalUnit = eksekusiPostingSnapshotIPL_(ss, cleanPeriode, petugasStr);
    catatLogIPL(auth.nik, auth.nama, `Pengurus (${auth.role})`, 'Posting Snapshot IPL', cleanPeriode, `Tutup buku & kunci ${totalUnit} unit rumah periode ${cleanPeriode}`);
    return {
      success: true,
      message: `Tutup buku IPL periode ${cleanPeriode} (${totalUnit} unit rumah) berhasil di-posting & dikunci ke arsip SnapshotIPLBulanan!`
    };
  } catch (error) {
    return { success: false, message: 'Gagal mem-posting snapshot IPL: ' + error.toString() };
  }
}
function unpostingSnapshotIPLBulanan(authNik, authPin, periodeBulanTahun, alasanUnpost) {
  const auth = verifikasiAdmin(authNik, authPin);
  if (!auth.valid || (!auth.canIpl && !auth.isSuper)) {
    return { success: false, message: 'Akses ditolak! Hanya Bendahara IPL / Super Admin yang berwenang.' };
  }
  const cleanPeriode = String(periodeBulanTahun || '').trim();
  try {
    const ss = getIplSpreadsheet();
    const sheetSnap = getOrCreateSnapshotIplSheet_(ss);
    const existingRows = bacaTabelByHeader(sheetSnap);
    let hapusCount = 0;
    for (let i = existingRows.length - 1; i >= 0; i--) {
      if (existingRows[i]['Periode_Snapshot'] === cleanPeriode) {
        sheetSnap.deleteRow(existingRows[i]._rowNum);
        hapusCount++;
      }
    }
    if (hapusCount === 0) return { success: false, message: `Periode ${cleanPeriode} belum pernah di-posting.` };
    catatLogIPL(auth.nik, auth.nama, `Pengurus (${auth.role})`, 'Unposting Snapshot IPL', cleanPeriode, `Membuka kunci tutup buku ${hapusCount} baris ${cleanPeriode}. Alasan: ${alasanUnpost || '-'}`);
    return {
      success: true,
      message: `Kunci tutup buku IPL periode ${cleanPeriode} (${hapusCount} baris) berhasil dibuka (Unposting).`
    };
  } catch (error) {
    return { success: false, message: 'Gagal membuka kunci snapshot IPL: ' + error.toString() };
  }
}
function exportLaporanIPLBulanan(authNik, authPin, periodeBulanTahun, filterBlokOpt) {
  const auth = verifikasiAdmin(authNik, authPin);
  if (!auth.valid || (!auth.canIpl && !auth.isSuper)) {
    return { success: false, message: 'Akses ditolak!' };
  }
  const cleanPeriode = String(periodeBulanTahun || '').trim();
  const cleanBlok = String(filterBlokOpt || '').trim().toUpperCase();
  if (!/^(0[1-9]|1[0-2])\/\d{4}$/.test(cleanPeriode)) {
    return { success: false, message: 'Format periode wajib MM/YYYY.' };
  }
  const ss = getIplSpreadsheet();
  const sheetSnap = ss.getSheetByName(SHEET_SNAPSHOT_IPL);
  const snapRows = sheetSnap
    ? bacaTabelByHeader(sheetSnap).filter(r => r['Periode_Snapshot'] === cleanPeriode && (!cleanBlok || String(r['Blok'] || '').toUpperCase() === cleanBlok))
    : [];
  const headers = [
    'Periode', 'Sumber_Data', 'Blok', 'No_Rumah', 'Nama_Penghuni_Pemilik', 'Status_Hunian',
    'Tagihan_Wajib_Bulanan', 'Total_Terbayar_Periode', 'Sisa_Tunggakan_Periode', 'Saldo_Lebih_Kurang', 'Status_IPL_Periode'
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
        r['Tagihan_Wajib_Bulanan'] || '0', r['Total_Terbayar_Periode'] || '0',
        r['Sisa_Tunggakan_Periode'] || '0', r['Saldo_Lebih_Kurang_Saat_Posting'] || '0',
        `"${String(r['Status_IPL_Periode'] || '-').replace(/"/g, '""')}"`
      ].join(','));
    });
  } else {
    const dataLive = hitungDataSnapshotIPLBulanan_(cleanPeriode).filter(d => !cleanBlok || d.blok === cleanBlok);
    dataLive.forEach(row => {
      csvLines.push([
        `"${cleanPeriode}"`, `"DATA LIVE"`, `"${row.blok}"`, `"${row.noRumah}"`,
        `"${String(row.nama || '').replace(/"/g, '""')}"`, `"${String(row.hunian || '').replace(/"/g, '""')}"`,
        row.tagihanWajib, row.terbayar, row.tunggakan, row.saldoSaatIni, `"${row.statusIpl}"`
      ].join(','));
    });
  }
  catatLogIPL(auth.nik, auth.nama, `Pengurus (${auth.role})`, 'Ekspor Rekap IPL Bulanan', cleanPeriode, `Ekspor CSV IPL periode ${cleanPeriode} (Sumber: ${sumberLabel})`);
  return {
    success: true, sumber: sumberLabel,
    fileName: `Rekap_IPL_PatraGrande_${cleanPeriode.replace('/', '-')}_${sumberLabel}.csv`,
    csvContent: '\uFEFF' + csvLines.join('\n')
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
  const sudahAda = bacaTabelByHeader(sheetSnap).some(r => r['Periode_Snapshot'] === periodeLalu);
  if (sudahAda) return;
  const totalUnit = eksekusiPostingSnapshotIPL_(ss, periodeLalu, 'SISTEM OTOMATIS (Trigger Bulanan)');
  catatLogIPL('SYSTEM', 'Trigger Otomatis', 'Sistem', 'Auto-Posting Snapshot IPL', periodeLalu, `Tutup buku otomatis ${totalUnit} unit rumah periode ${periodeLalu}`);
}
