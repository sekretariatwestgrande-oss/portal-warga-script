function getPortalInitConfig() {
  const ss = getMasterSpreadsheet();
  const sheet = ss.getSheetByName('KonfigurasiPortal');
  const cfg = {
    judulPortal: 'Portal Layanan Paguyuban Patra Grande',
    subJudulPortal: 'Sistem Terpadu Kependudukan Warga Patra Grande',
    tabs: { form: true, ipl: true, lap: true, inv: true, pin: true, dash: true },
    denda: { nominal: 0, batasBulan: 0, tipe: 'FIX' },
    agamaList: ['Islam', 'Kristen', 'Katolik', 'Hindu', 'Buddha', 'Konghucu', 'Lainnya'],
    pekerjaanList: [
      'Belum / Tidak Bekerja', 'Mengurus Rumah Tangga', 'Pelajar / Mahasiswa', 'Pensiunan',
      'Pegawai Negeri Sipil (PNS)', 'TNI / POLRI', 'Karyawan Swasta', 'Karyawan BUMN / BUMD',
      'Wiraswasta / Pengusaha', 'Pedagang', 'Petani / Pekebun', 'Nelayan / Perikanan',
      'Buruh Harian Lepas', 'Guru / Dosen', 'Tenaga Medis', 'Sopir / Transportasi',
      'Tukang / Konstruksi', 'Pekerja Lepas (Freelancer)', 'Lainnya'
    ]
  };
  if (!sheet || sheet.getLastRow() < 2) return cfg;
  const rawVals = sheet.getDataRange().getDisplayValues();
  let adaKeyJudul = false;
  let adaKeySubJudul = false;
  for (let i = 1; i < rawVals.length; i++) {
    const p = String(rawVals[i][0] || '').trim().toUpperCase();
    const v = String(rawVals[i][1] || '').trim();
    const vUpper = v.toUpperCase();
    if (!p) continue;
    if (p === 'JUDUL_PORTAL') {
      adaKeyJudul = true;
      if (v) cfg.judulPortal = v;
    }
    if (p === 'SUBJUDUL_PORTAL') {
      adaKeySubJudul = true;
      if (v) cfg.subJudulPortal = v;
    }
    const isNonaktif = (vUpper === 'NONAKTIF' || vUpper === 'NON AKTIF' || vUpper === 'TIDAK' || vUpper === 'FALSE' || vUpper === '0');
    if (p === 'TAB_WARGA') cfg.tabs.form = !isNonaktif;
    if (p === 'TAB_IPL') cfg.tabs.ipl = !isNonaktif;
    if (p === 'TAB_LAPORAN') cfg.tabs.lap = !isNonaktif;
    if (p === 'TAB_INVENTARIS') cfg.tabs.inv = !isNonaktif;
    if (p === 'TAB_PIN') cfg.tabs.pin = !isNonaktif;
    if (p === 'TAB_DASHBOARD') cfg.tabs.dash = !isNonaktif;
    if (p === 'DENDA_IPL_NOMINAL') cfg.denda.nominal = parseInt(v.replace(/\D/g, ''), 10) || 0;
    if (p === 'DENDA_IPL_BATAS_BULAN') cfg.denda.batasBulan = parseInt(v.replace(/\D/g, ''), 10) || 0;
    if (p === 'DENDA_IPL_TIPE') cfg.denda.tipe = vUpper === 'PER_BULAN' ? 'PER_BULAN' : 'FIX';
    if (p === 'DAFTAR_AGAMA' && v) {
      const arr = v.split(',').map(x => x.trim()).filter(Boolean);
      if (arr.length > 0) cfg.agamaList = arr;
    }
    if (p === 'DAFTAR_PEKERJAAN' && v) {
      const arr = v.split(',').map(x => x.trim()).filter(Boolean);
      if (arr.length > 0) cfg.pekerjaanList = arr;
    }
  }
  if (!adaKeyJudul) {
    sheet.appendRow(['JUDUL_PORTAL', cfg.judulPortal, 'Judul utama header portal']);
  }
  if (!adaKeySubJudul) {
    sheet.appendRow(['SUBJUDUL_PORTAL', cfg.subJudulPortal, 'Sub-judul header portal']);
  }
  return cfg;
}
function getMasterBlokData() {
  const sheet = getMasterSpreadsheet().getSheetByName('MasterBlok');
  if (!sheet) return [];
  return bacaTabelByHeader(sheet).filter(r => r['Blok']).map(r => ({
    blok: String(r['Blok']).trim().toUpperCase(),
    min: parseInt(r['Nomor_Awal'] || r['No_Min'] || '1', 10) || 1,
    max: parseInt(r['Nomor_Akhir'] || r['No_Max'] || '50', 10) || 50
  }));
}
function getMasterHunianData() {
  const sheet = getMasterSpreadsheet().getSheetByName('MasterHunian');
  if (!sheet) return [{ nama: 'Rumah Sendiri', isOwnerOnly: false }, { nama: 'Kontrak / Sewa', isOwnerOnly: false }];
  return bacaTabelByHeader(sheet).filter(r => r['Status_Hunian']).map(r => ({
    nama: r['Status_Hunian'],
    isOwnerOnly: isStatusOwnerOnly_(r['Status_Hunian']) || String(r['Tipe_Form'] || '').toUpperCase() === 'PEMILIK'
  }));
}
function getMasterLaporanData() {
  const sheet = getMasterSpreadsheet().getSheetByName('MasterLaporan');
  if (!sheet) return [];
  return bacaTabelByHeader(sheet).filter(r => r['Jenis_Laporan']).map(r => ({
    jenis: r['Jenis_Laporan'],
    bidangPenanggungJawab: r['Bidang_Penanggung_Jawab'] || 'ALL'
  }));
}
function ensureKolomMasterInventaris_(sheet) {
  if (!sheet) return;
  if (sheet.getLastColumn() === 0) {
    sheet.appendRow(['Kode_Barang', 'Nama_Barang', 'Stok_Awal', 'Stok_Dipinjam', 'Stok_Total', 'Keterangan']);
    sheet.getRange(1, 1, 1, 6).setFontWeight('bold');
    return;
  }
  const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getDisplayValues()[0].map(h => String(h || '').trim());
  const kolomWajib = ['Stok_Awal', 'Stok_Dipinjam', 'Stok_Total'];
  kolomWajib.forEach(kol => {
    if (!headers.includes(kol)) {
      const nextCol = sheet.getLastColumn() + 1;
      sheet.getRange(1, nextCol).setValue(kol).setFontWeight('bold');
    }
  });
}
function getMasterInventarisData() {
  const sheet = getMasterSpreadsheet().getSheetByName('MasterInventaris');
  if (!sheet) return [];
  ensureKolomMasterInventaris_(sheet);
  return bacaTabelByHeader(sheet).filter(r => r['Nama_Barang']).map(r => {
    const stokTotal = parseInt(String(r['Stok_Total'] || '0').replace(/\D/g, ''), 10) || 0;
    const stokDipinjam = parseInt(String(r['Stok_Dipinjam'] || '0').replace(/\D/g, ''), 10) || 0;
    const stokAwalRaw = String(r['Stok_Awal'] || '').trim();
    const stokAwal = stokAwalRaw !== ''
      ? (parseInt(stokAwalRaw.replace(/\D/g, ''), 10) || 0)
      : (stokTotal + stokDipinjam);
    return {
      kode: r['Kode_Barang'] || '',
      nama: r['Nama_Barang'],
      stokAwal: stokAwal,
      stokDipinjam: stokDipinjam,
      stok: stokTotal,
      ket: r['Keterangan'] || 'Tersedia'
    };
  });
}

function normalisasiPeriodeInput_(str) {
  const clean = String(str || '').replace(/^'/, '').trim();
  const mFull = clean.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/);
  if (mFull) return mFull[2].padStart(2, '0') + '/' + mFull[3];
  const mMy = clean.match(/^(\d{1,2})\/(\d{4})$/);
  if (mMy) return mMy[1].padStart(2, '0') + '/' + mMy[2];
  return clean;
}
function formatPeriodeSelesaiTampil_(str) {
  const norm = normalisasiPeriodeInput_(str);
  if (!norm || norm === '12/9999' || norm === '12/2099') return '12/9999';
  return norm;
}
function parsePeriodeToInt_(mmYyyyStr, defaultVal) {
  const norm = normalisasiPeriodeInput_(mmYyyyStr);
  const m = norm.match(/^(\d{1,2})\/(\d{4})$/);
  if (!m) return defaultVal;
  return parseInt(m[2], 10) * 100 + parseInt(m[1], 10);
}
function getSheetMasterPosIPL_() {
  const ss = getMasterSpreadsheet();
  let sheet = ss.getSheetByName('MasterPosIPL');
  if (!sheet) {
    sheet = ss.insertSheet('MasterPosIPL');
    sheet.appendRow([
      'Nama_Pos', 'Nominal_Default', 'Sasaran_Hunian', 'Periode_Berlaku',
      'Status_Aktif', 'Periode_Mulai', 'Periode_Selesai'
    ]);
    sheet.getRange(1, 1, 1, 7).setFontWeight('bold');
  } else {
    const lastCol = sheet.getLastColumn();
    const hdr = sheet.getRange(1, 1, 1, Math.max(1, lastCol)).getValues()[0].map(h => String(h || '').trim());
    if (!hdr.includes('Periode_Mulai')) {
      sheet.getRange(1, lastCol + 1).setValue('Periode_Mulai').setFontWeight('bold');
      sheet.getRange(1, lastCol + 2).setValue('Periode_Selesai').setFontWeight('bold');
    }
  }
  return sheet;
}
function bacaSasaranHunianPos_(rowObj) {
  const raw = rowObj['Sasaran_Hunian'] || rowObj['Sasaran_Rumah'] || rowObj['Status_Hunian'] || rowObj['Hunian_Scope'] || 'SEMUA';
  return String(raw).trim().toUpperCase() || 'SEMUA';
}
function getMasterPosIPLData() {
  const sheet = getSheetMasterPosIPL_();
  const rows = bacaTabelByHeader(sheet);
  return rows
    .filter(r => String(r['Status_Aktif'] || 'YA').trim().toUpperCase() !== 'TIDAK')
    .map(r => {
      const pBerlaku = String(r['Periode_Berlaku'] || 'RUTIN').trim().toUpperCase();
      const pMulaiRaw = normalisasiPeriodeInput_(r['Periode_Mulai']);
      const pSelesaiRaw = normalisasiPeriodeInput_(r['Periode_Selesai']);
      const pMulai = pMulaiRaw || (pBerlaku !== 'RUTIN' && pBerlaku !== 'SUKARELA' ? pBerlaku : '01/2020');
      const pSelesai = pSelesaiRaw || (pBerlaku !== 'RUTIN' && pBerlaku !== 'SUKARELA' ? pBerlaku : '12/9999');
      return {
        rowNum: r._rowNum,
        namaPos: String(r['Nama_Pos'] || '').trim(),
        nominalDefault: parseInt(String(r['Nominal_Default'] || '0').replace(/\D/g, ''), 10) || 0,
        hunianScope: bacaSasaranHunianPos_(r),
        periodeBerlaku: pBerlaku,
        statusAktif: String(r['Status_Aktif'] || 'YA').trim().toUpperCase(),
        periodeMulai: pMulai,
        periodeSelesai: pSelesai,
        mulaiInt: parsePeriodeToInt_(pMulai, 202001),
        selesaiInt: parsePeriodeToInt_(pSelesai, 999912)
      };
    });
}
function getAllMasterPosIPLAdmin(authNik, authPin) {
  const auth = verifikasiAdmin(authNik, authPin);
  if (!auth.valid || (!auth.canIpl && !auth.isSuper)) {
    return { success: false, message: 'Akses ditolak! Khusus pengurus berakses IPL atau Super Admin.' };
  }
  const sheet = getSheetMasterPosIPL_();
  const list = bacaTabelByHeader(sheet).map(r => ({
    rowNum: r._rowNum,
    namaPos: String(r['Nama_Pos'] || '').trim(),
    nominalDefault: parseInt(String(r['Nominal_Default'] || '0').replace(/\D/g, ''), 10) || 0,
    hunianScope: bacaSasaranHunianPos_(r),
    periodeBerlaku: String(r['Periode_Berlaku'] || 'RUTIN').trim().toUpperCase(),
    statusAktif: String(r['Status_Aktif'] || 'YA').trim().toUpperCase(),
    periodeMulai: normalisasiPeriodeInput_(r['Periode_Mulai']) || '01/2020',
    periodeSelesai: formatPeriodeSelesaiTampil_(r['Periode_Selesai'])
  }));
  return { success: true, list: list };
}
function sinkronisasiNamaPosKeJurnalSplit_(namaPosLama, namaPosBaru, mulaiInt, selesaiInt) {
  if (!namaPosLama || !namaPosBaru || namaPosLama === namaPosBaru) return 0;
  const ssIpl = getIplSpreadsheet();
  const sheetSplit = ssIpl.getSheetByName(SHEET_RINCIAN_SPLIT_IPL);
  if (!sheetSplit || sheetSplit.getLastRow() < 2) return 0;
  const data = sheetSplit.getDataRange().getValues();
  const headers = data[0].map(h => String(h || '').trim());
  const idxPeriode = headers.indexOf('Periode_IPL');
  const idxNamaPos = headers.indexOf('Nama_Pos');
  if (idxPeriode === -1 || idxNamaPos === -1) return 0;
  let jumlahDiubah = 0;
  const lamaLow = namaPosLama.toLowerCase();
  for (let i = 1; i < data.length; i++) {
    const posRow = String(data[i][idxNamaPos] || '').trim();
    if (posRow.toLowerCase() !== lamaLow) continue;
    const pRowInt = parsePeriodeToInt_(data[i][idxPeriode], 0);
    if (pRowInt >= mulaiInt && pRowInt <= selesaiInt) {
      data[i][idxNamaPos] = namaPosBaru;
      jumlahDiubah++;
    }
  }
  if (jumlahDiubah > 0) {
    sheetSplit.getRange(2, idxNamaPos + 1, data.length - 1, 1).setValues(
      data.slice(1).map(r => [r[idxNamaPos]])
    );
  }
  return jumlahDiubah;
}

function simpanMasterPosIPLAdmin(authNik, authPin, posObj) {
  const auth = verifikasiAdmin(authNik, authPin);
  if (!auth.valid || (!auth.canIpl && !auth.isSuper)) {
    return { success: false, message: 'Akses ditolak! Khusus pengurus berakses IPL atau Super Admin.' };
  }
  try {
    const sheet = getSheetMasterPosIPL_();
    const namaPos = String(posObj.namaPos || '').trim();
    const nominal = parseInt(String(posObj.nominalDefault || '0').replace(/\D/g, ''), 10) || 0;
    const scope = String(posObj.hunianScope || 'SEMUA').trim().toUpperCase();
    const tipe = String(posObj.periodeBerlaku || 'RUTIN').trim().toUpperCase();
    const statusAktif = String(posObj.statusAktif || 'YA').trim().toUpperCase();
    const rowNum = parseInt(posObj.rowNum || '-1', 10);
    if (!namaPos) return { success: false, message: 'Nama Pos IPL wajib diisi.' };
    let pMulai = normalisasiPeriodeInput_(posObj.periodeMulai);
    let pSelesaiNorm = normalisasiPeriodeInput_(posObj.periodeSelesai);
    let pBerlakuFinal = tipe;
    if (tipe === 'INSIDENTIL') {
      if (!/^\d{2}\/\d{4}$/.test(pMulai)) {
        return { success: false, message: 'Untuk Iuran Insidentil, Periode Target (MM/YYYY) wajib diisi.' };
      }
      pBerlakuFinal = pMulai;
      pSelesaiNorm = pMulai;
    } else if (tipe === 'SUKARELA') {
      pBerlakuFinal = 'SUKARELA';
      pMulai = /^\d{2}\/\d{4}$/.test(pMulai) ? pMulai : '01/2020';
      pSelesaiNorm = /^\d{2}\/\d{4}$/.test(pSelesaiNorm) ? pSelesaiNorm : '12/9999';
    } else if (tipe === 'WAJIB') {
      pBerlakuFinal = 'WAJIB';
      pMulai = /^\d{2}\/\d{4}$/.test(pMulai) ? pMulai : '01/2020';
      pSelesaiNorm = /^\d{2}\/\d{4}$/.test(pSelesaiNorm) ? pSelesaiNorm : '12/9999';
    } else {
      pBerlakuFinal = 'RUTIN';
      if (!/^\d{2}\/\d{4}$/.test(pMulai)) pMulai = '01/2020';
      if (!/^\d{2}\/\d{4}$/.test(pSelesaiNorm) || pSelesaiNorm === '12/2099') pSelesaiNorm = '12/9999';
    }
    let infoSinkronNama = '';
    if (rowNum > 1) {
      const existingRows = bacaTabelByHeader(sheet);
      const rowLama = existingRows.find(r => r._rowNum === rowNum);
      if (rowLama) {
        const namaPosLama = String(rowLama['Nama_Pos'] || '').trim();
        if (namaPosLama && namaPosLama !== namaPos) {
          const mInt = parsePeriodeToInt_(pMulai, 202001);
          const sInt = parsePeriodeToInt_(pSelesaiNorm, 999912);
          const jmlSync = sinkronisasiNamaPosKeJurnalSplit_(namaPosLama, namaPos, mInt, sInt);
          infoSinkronNama = jmlSync > 0
            ? ` (${jmlSync} baris jurnal split pada periode ${pMulai} s/d ${pSelesaiNorm} ikut diperbarui namanya)`
            : ' (Nama pos berhasil diubah)';
        }
      }
    } else if (rowNum === -1 && pBerlakuFinal === 'RUTIN' && pMulai !== '01/2020') {
      const existingRows = bacaTabelByHeader(sheet);
      const sebelumMulai = tambahBulanPeriode_(pMulai, -1);
      existingRows.forEach(er => {
        if (String(er['Nama_Pos'] || '').trim().toLowerCase() === namaPos.toLowerCase() &&
            String(er['Periode_Berlaku'] || '').trim().toUpperCase() === 'RUTIN' &&
            String(er['Status_Aktif'] || 'YA').trim().toUpperCase() === 'YA') {
          const sLama = normalisasiPeriodeInput_(er['Periode_Selesai']) || '12/9999';
          if (parsePeriodeToInt_(sLama, 999912) >= parsePeriodeToInt_(pMulai, 202001)) {
            simpanBarisByHeader(sheet, er._rowNum, { Periode_Selesai: "'" + sebelumMulai });
          }
        }
      });
    }
    simpanBarisByHeader(sheet, rowNum > 0 ? rowNum : -1, {
      Nama_Pos: namaPos, Nominal_Default: nominal, Sasaran_Hunian: scope, Sasaran_Rumah: scope,
      Periode_Berlaku: "'" + pBerlakuFinal, Status_Aktif: statusAktif,
      Periode_Mulai: "'" + pMulai, Periode_Selesai: "'" + pSelesaiNorm
    });
    catatLogIPL(auth.nik, auth.nama, `Pengurus (${auth.role})`, rowNum > 0 ? 'Ubah Master Pos IPL' : 'Tambah Master Pos IPL', namaPos, `${pBerlakuFinal} • Rp ${nominal.toLocaleString('id-ID')} (${pMulai} s/d ${pSelesaiNorm})${infoSinkronNama}`);
    return { success: true, message: `Pos IPL "${namaPos}" berhasil disimpan ke MASTER_SKEMA!${infoSinkronNama}` };
  } catch (e) {
    return { success: false, message: 'Gagal menyimpan Pos IPL: ' + e.toString() };
  }
}

function hapusMasterPosIPLAdmin(authNik, authPin, rowNumTarget, autoPerpanjangSebelumnya) {
  const auth = verifikasiAdmin(authNik, authPin);
  if (!auth.valid || (!auth.canIpl && !auth.isSuper)) {
    return { success: false, message: 'Akses ditolak! Khusus pengurus berakses IPL atau Super Admin.' };
  }
  const rowNum = parseInt(rowNumTarget || '-1', 10);
  if (rowNum <= 1) return { success: false, message: 'Baris Pos IPL tidak valid.' };
  try {
    const sheet = getSheetMasterPosIPL_();
    const allRows = bacaTabelByHeader(sheet);
    const target = allRows.find(r => r._rowNum === rowNum);
    if (!target) return { success: false, message: 'Data Pos IPL tidak ditemukan.' };
    const namaPos = String(target['Nama_Pos'] || '').trim();
    const tipePos = String(target['Periode_Berlaku'] || 'RUTIN').trim().toUpperCase();
    const scopePos = bacaSasaranHunianPos_(target);
    const mulaiTargetInt = parsePeriodeToInt_(target['Periode_Mulai'], 202001);
    const selesaiTargetNorm = normalisasiPeriodeInput_(target['Periode_Selesai']) || '12/9999';
    const selesaiTargetSimpan = (selesaiTargetNorm === '12/9999' || selesaiTargetNorm === '12/2099') ? '31/12/9999' : selesaiTargetNorm;
    let infoPerpanjang = '';
    if (autoPerpanjangSebelumnya && tipePos === 'RUTIN') {
      const kandidatSebelum = allRows
        .filter(r =>
          r._rowNum !== rowNum &&
          String(r['Nama_Pos'] || '').trim().toLowerCase() === namaPos.toLowerCase() &&
          String(r['Periode_Berlaku'] || '').trim().toUpperCase() === 'RUTIN' &&
          bacaSasaranHunianPos_(r) === scopePos &&
          String(r['Status_Aktif'] || 'YA').trim().toUpperCase() === 'YA' &&
          parsePeriodeToInt_(r['Periode_Mulai'], 202001) < mulaiTargetInt
        )
        .sort((a, b) => parsePeriodeToInt_(b['Periode_Mulai'], 202001) - parsePeriodeToInt_(a['Periode_Mulai'], 202001));
      if (kandidatSebelum.length > 0) {
        const prevRow = kandidatSebelum[0];
        simpanBarisByHeader(sheet, prevRow._rowNum, { Periode_Selesai: "'" + selesaiTargetSimpan });
        infoPerpanjang = ` Periode tarif sebelumnya (${normalisasiPeriodeInput_(prevRow['Periode_Mulai'])}) otomatis diperpanjang s/d ${selesaiTargetSimpan}.`;
      }
    }
    sheet.deleteRow(rowNum);
    catatLogIPL(auth.nik, auth.nama, `Pengurus (${auth.role})`, 'Hapus Master Pos IPL', namaPos, `Hapus ${namaPos} (${normalisasiPeriodeInput_(target['Periode_Mulai'])} s/d ${selesaiTargetSimpan}).${infoPerpanjang}`);
    return { success: true, message: `Pos IPL "${namaPos}" berhasil dihapus.${infoPerpanjang}` };
  } catch (e) {
    return { success: false, message: 'Gagal menghapus Pos IPL: ' + e.toString() };
  }
}

function parseKodeHakAkses_(kodeStr) {
  const tokens = String(kodeStr || '')
    .split(',')
    .map(t => t.trim().toUpperCase())
    .filter(Boolean);
  const isSuper = tokens.includes('SUPER_ADMIN') || tokens.includes('SUPER');
  const canIpl = isSuper || tokens.includes('IPL');
  const canBantuIpl = isSuper || canIpl || tokens.includes('BANTU_IPL');
  const canWarga = isSuper || tokens.includes('WARGA') || tokens.includes('KEPENDUDUKAN');
  const canBantuWarga = isSuper || canWarga || tokens.includes('BANTU_WARGA');
  const canDokumenWarga = isSuper || canWarga || tokens.includes('DOKUMEN_WARGA');
  const canInventaris = isSuper || tokens.includes('INVENTARIS') || tokens.includes('SARANA');
  const canRekapBalita = isSuper || canWarga || canDokumenWarga || tokens.includes('REKAP_BALITA') || tokens.includes('SOSIAL_KESEHATAN');
  const canRekapLansia = isSuper || canWarga || canDokumenWarga || tokens.includes('REKAP_LANSIA') || tokens.includes('SOSIAL_KESEHATAN');
  const bidangList = [];
  if (isSuper || tokens.includes('LAP_ALL') || tokens.includes('ALL')) {
    bidangList.push('ALL');
  }
  tokens.forEach(tok => {
    if (tok.startsWith('LAP_') && tok !== 'LAP_ALL') {
      bidangList.push(tok.slice(4));
    }
  });
  return {
    isSuper: isSuper, canIpl: canIpl, canBantuIpl: canBantuIpl,
    canWarga: canWarga, canBantuWarga: canBantuWarga, canDokumenWarga: canDokumenWarga,
    canInventaris: canInventaris, canRekapBalita: canRekapBalita, canRekapLansia: canRekapLansia,
    bidangLaporan: bidangList.length > 0 ? bidangList.join(', ') : 'NONE'
  };
}
function getMasterRoleAdminData() {
  const sheet = getMasterSpreadsheet().getSheetByName('MasterRoleAdmin');
  if (!sheet) {
    return [
      { namaRole: 'Super Admin', isSuper: true, canIpl: true, canBantuIpl: true, canWarga: true, canBantuWarga: true, canDokumenWarga: true, canInventaris: true, canRekapBalita: true, canRekapLansia: true, bidangLaporan: 'ALL' }
    ];
  }
  return bacaTabelByHeader(sheet).filter(r => r['Nama_Role']).map(r => {
    if (Object.prototype.hasOwnProperty.call(r, 'Kode_Hak_Akses')) {
      const parsed = parseKodeHakAkses_(r['Kode_Hak_Akses']);
      return Object.assign({ namaRole: r['Nama_Role'] }, parsed);
    }
    const isSuper = String(r['Super_Admin'] || '').toUpperCase() === 'YA';
    const canWarga = isSuper || String(r['Akses_Warga'] || '').toUpperCase() === 'YA';
    const canDok = isSuper || canWarga || String(r['Akses_Dokumen_Warga'] || '').toUpperCase() === 'YA';
    return {
      namaRole: r['Nama_Role'], isSuper: isSuper,
      canIpl: isSuper || String(r['Akses_IPL'] || '').toUpperCase() === 'YA',
      canBantuIpl: isSuper, canWarga: canWarga, canBantuWarga: isSuper, canDokumenWarga: canDok,
      canInventaris: isSuper || String(r['Akses_Inventaris'] || '').toUpperCase() === 'YA',
      canRekapBalita: canWarga || canDok, canRekapLansia: canWarga || canDok,
      bidangLaporan: r['Bidang_Laporan'] || 'NONE'
    };
  });
}
function getWilayahIndonesia(tingkat, parentId) {
  try {
    const cache = CacheService.getScriptCache();
    const cleanParent = String(parentId || 'ALL').trim();
    const cacheKey = `WIL_DB_${tingkat}_${cleanParent}`;
    const cached = cache.get(cacheKey);
    if (cached) return JSON.parse(cached);
    const idSheetWilayah = getAppConfig().WILAYAH_SHEET_ID || '1rgn9rgfMtfcZm3KnCNslabu4ludWcDKhwp8LSlvQ1Dg';
    if (!idSheetWilayah) return [];
    const ssWil = SpreadsheetApp.openById(idSheetWilayah);
    let namaTab = '';
    if (tingkat === 'provinsi') namaTab = 'Provinsi';
    else if (tingkat === 'kota') namaTab = 'Kota';
    else if (tingkat === 'kecamatan') namaTab = 'Kecamatan';
    else if (tingkat === 'kelurahan') namaTab = 'Kelurahan';
    else return [];
    const sheet = ssWil.getSheetByName(namaTab);
    if (!sheet) return [];
    const data = sheet.getDataRange().getDisplayValues();
    const hasil = [];
    for (let i = 1; i < data.length; i++) {
      const id = String(data[i][0] || '').trim();
      if (!id) continue;
      if (tingkat === 'provinsi') {
        const nama = String(data[i][1] || '').trim();
        if (nama) hasil.push({ id: id, name: nama });
      } else {
        const pId = String(data[i][1] || '').trim();
        const nama = String(data[i][2] || '').trim();
        if (pId === cleanParent && nama) {
          hasil.push({ id: id, name: nama });
        }
      }
    }
    if (hasil.length > 0) cache.put(cacheKey, JSON.stringify(hasil), 21600);
    return hasil;
  } catch (e) {
    Logger.log('Error getWilayahIndonesia: ' + e.message);
    return [];
  }
}
function sinkronisasiMasterWilayahBulanan() {
  const idSheetWilayah = getAppConfig().WILAYAH_SHEET_ID || '1rgn9rgfMtfcZm3KnCNslabu4ludWcDKhwp8LSlvQ1Dg';
  if (!idSheetWilayah) throw new Error("Kunci 'WILAYAH_SHEET_ID' belum diisi di tab Konfigurasi!");
  const ssWil = SpreadsheetApp.openById(idSheetWilayah);
  const baseHost = ['https://', 'raw.', 'githubusercontent', '.com/'].join('');
  const urls = [
    baseHost + 'cahyadsn/wilayah/master/db/wilayah.csv',
    baseHost + 'kodewilayah/permendagri-72-2019/main/dist/base.csv'
  ];
  let csvText = '';
  for (let i = 0; i < urls.length; i++) {
    try {
      const res = UrlFetchApp.fetch(urls[i], { muteHttpExceptions: true });
      if (res.getResponseCode() === 200) {
        const text = res.getContentText();
        if (text && text.length > 10000) { csvText = text; break; }
      }
    } catch (e) {}
  }
  if (!csvText) throw new Error('Gagal mengunduh sumber data wilayah dari semua alamat cadangan.');
  const lines = csvText.split(/\r?\n/);
  const listProv = [['ID', 'Nama']];
  const listKota = [['ID', 'Parent_ID', 'Nama']];
  const listKec = [['ID', 'Parent_ID', 'Nama']];
  const listKel = [['ID', 'Parent_ID', 'Nama']];
  lines.forEach(line => {
    if (!line.trim()) return;
    const commaIdx = line.indexOf(',');
    if (commaIdx === -1) return;
    const kode = line.substring(0, commaIdx).trim().replace(/\./g, '');
    const nama = line.substring(commaIdx + 1).trim().replace(/^"|"$/g, '').toUpperCase();
    if (!kode || !nama) return;
    if (kode.length === 2) listProv.push(["'" + kode, nama]);
    else if (kode.length === 4) listKota.push(["'" + kode, "'" + kode.substring(0, 2), nama]);
    else if (kode.length === 6) listKec.push(["'" + kode, "'" + kode.substring(0, 4), nama]);
    else if (kode.length === 10) listKel.push(["'" + kode, "'" + kode.substring(0, 6), nama]);
  });
  tulisTabWilayah_(ssWil, 'Provinsi', listProv);
  tulisTabWilayah_(ssWil, 'Kota', listKota);
  tulisTabWilayah_(ssWil, 'Kecamatan', listKec);
  tulisTabWilayah_(ssWil, 'Kelurahan', listKel);
  Logger.log(`Selesai! Provinsi: ${listProv.length - 1}, Kota: ${listKota.length - 1}, Kec: ${listKec.length - 1}, Kel: ${listKel.length - 1}`);
}
function tulisTabWilayah_(ss, namaTab, rows) {
  let sheet = ss.getSheetByName(namaTab);
  if (!sheet) sheet = ss.insertSheet(namaTab);
  sheet.clear();
  if (rows.length > 0) {
    sheet.getRange(1, 1, rows.length, rows[0].length).setValues(rows);
    sheet.getRange(1, 1, 1, rows[0].length).setFontWeight('bold').setBackground('#e5e7eb');
  }
}

function getAllMasterInventarisAdmin(authNik, authPin) {
  const auth = verifikasiAdmin(authNik, authPin);
  if (!auth.valid || (!auth.isSuper && !auth.canInventaris)) {
    return { success: false, message: 'Akses ditolak! Khusus Bidang Sarana / Inventaris atau Super Admin.' };
  }
  const ss = getMasterSpreadsheet();
  let sheet = ss.getSheetByName('MasterInventaris');
  if (!sheet) sheet = ss.insertSheet('MasterInventaris');
  ensureKolomMasterInventaris_(sheet);
  const list = bacaTabelByHeader(sheet)
    .filter(r => r['Nama_Barang'])
    .map(r => {
      const stokTotal = parseInt(String(r['Stok_Total'] || '0').replace(/\D/g, ''), 10) || 0;
      const stokDipinjam = parseInt(String(r['Stok_Dipinjam'] || '0').replace(/\D/g, ''), 10) || 0;
      const stokAwalRaw = String(r['Stok_Awal'] || '').trim();
      const stokAwal = stokAwalRaw !== '' ? (parseInt(stokAwalRaw.replace(/\D/g, ''), 10) || 0) : (stokTotal + stokDipinjam);
      return {
        rowNum: r._rowNum,
        kode: String(r['Kode_Barang'] || '').trim(),
        nama: String(r['Nama_Barang'] || '').trim(),
        stokAwal: stokAwal,
        stokDipinjam: stokDipinjam,
        stokTotal: stokTotal,
        ket: String(r['Keterangan'] || 'Tersedia').trim()
      };
    });
  return { success: true, list: list };
}
function generateKodeInventarisBaru_(existingRows) {
  let maxNum = 0;
  (existingRows || []).forEach(r => {
    const k = String(r['Kode_Barang'] || '').trim().toUpperCase();
    const m = k.match(/^INV-(\d+)$/);
    if (m) {
      const n = parseInt(m[1], 10) || 0;
      if (n > maxNum) maxNum = n;
    }
  });
  return 'INV-' + String(maxNum + 1).padStart(3, '0');
}
function simpanMasterInventarisAdmin(authNik, authPin, invObj) {
  const auth = verifikasiAdmin(authNik, authPin);
  if (!auth.valid || (!auth.isSuper && !auth.canInventaris)) {
    return { success: false, message: 'Akses ditolak! Khusus Bidang Sarana / Inventaris atau Super Admin.' };
  }
  try {
    const ss = getMasterSpreadsheet();
    let sheet = ss.getSheetByName('MasterInventaris');
    if (!sheet) sheet = ss.insertSheet('MasterInventaris');
    ensureKolomMasterInventaris_(sheet);
    const rowNum = parseInt(invObj.rowNum || '-1', 10);
    const nama = String(invObj.nama || '').trim();
    const stokAwal = Math.max(0, parseInt(String(invObj.stokAwal || '0').replace(/\D/g, ''), 10) || 0);
    const ket = String(invObj.ket || 'Tersedia').trim() || 'Tersedia';
    if (!nama) return { success: false, message: 'Nama Barang Inventaris wajib diisi.' };
    const existingRows = bacaTabelByHeader(sheet);
    const duplikat = existingRows.find(r =>
      String(r['Nama_Barang'] || '').trim().toLowerCase() === nama.toLowerCase() &&
      r._rowNum !== rowNum
    );
    if (duplikat) {
      return { success: false, message: 'Barang "' + nama + '" sudah terdaftar di MasterInventaris. Gunakan tombol Edit pada baris barang tersebut.' };
    }
    let stokDipinjam = 0;
    let kodeFinal = '';
    if (rowNum > 1) {
      const rowLama = existingRows.find(r => r._rowNum === rowNum);
      if (rowLama) {
        stokDipinjam = parseInt(String(rowLama['Stok_Dipinjam'] || '0').replace(/\D/g, ''), 10) || 0;
        kodeFinal = String(rowLama['Kode_Barang'] || '').trim().toUpperCase();
      }
    }
    if (!kodeFinal) {
      kodeFinal = generateKodeInventarisBaru_(existingRows);
    }
    if (stokAwal < stokDipinjam) {
      return {
        success: false,
        message: 'Stok Awal (' + stokAwal + ') tidak boleh lebih kecil dari jumlah unit yang sedang dipinjam saat ini (' + stokDipinjam + ' unit).'
      };
    }
    const stokTotalBaru = Math.max(0, stokAwal - stokDipinjam);
    simpanBarisByHeader(sheet, rowNum > 1 ? rowNum : -1, {
      Kode_Barang: "'" + kodeFinal, Nama_Barang: nama,
      Stok_Awal: stokAwal, Stok_Dipinjam: stokDipinjam, Stok_Total: stokTotalBaru, Keterangan: ket
    });
    catatLogPerubahan(auth.nik, auth.nama, 'Pengurus (' + auth.role + ')', rowNum > 1 ? 'Ubah Master Inventaris' : 'Tambah Master Inventaris', kodeFinal, nama + ' (Stok Awal: ' + stokAwal + ', Tersedia: ' + stokTotalBaru + ')');
    return {
      success: true,
      message: 'Barang inventaris "' + nama + '" (' + kodeFinal + ') berhasil disimpan! (Total Aset: ' + stokAwal + ', Tersedia: ' + stokTotalBaru + ')'
    };
  } catch (e) {
    return { success: false, message: 'Gagal menyimpan barang inventaris: ' + e.toString() };
  }
}
function hapusMasterInventarisAdmin(authNik, authPin, rowNumTarget) {
  const auth = verifikasiAdmin(authNik, authPin);
  if (!auth.valid || (!auth.isSuper && !auth.canInventaris)) {
    return { success: false, message: 'Akses ditolak! Khusus Bidang Sarana / Inventaris atau Super Admin.' };
  }
  const rowNum = parseInt(rowNumTarget || '-1', 10);
  if (rowNum <= 1) return { success: false, message: 'Baris barang tidak valid.' };
  const ss = getMasterSpreadsheet();
  const sheet = ss.getSheetByName('MasterInventaris');
  if (!sheet) return { success: false, message: 'Tab MasterInventaris tidak ditemukan.' };
  const found = bacaTabelByHeader(sheet).find(r => r._rowNum === rowNum);
  if (!found) return { success: false, message: 'Data barang tidak ditemukan.' };
  const sedangDipinjam = parseInt(String(found['Stok_Dipinjam'] || '0').replace(/\D/g, ''), 10) || 0;
  if (sedangDipinjam > 0) {
    return { success: false, message: 'Barang "' + found['Nama_Barang'] + '" tidak dapat dihapus karena masih ada ' + sedangDipinjam + ' unit yang sedang dipinjam.' };
  }
  const namaDihapus = found['Nama_Barang'] || '-';
  sheet.deleteRow(rowNum);
  catatLogPerubahan(auth.nik, auth.nama, 'Pengurus (' + auth.role + ')', 'Hapus Master Inventaris', namaDihapus, 'Menghapus barang inventaris ' + namaDihapus);
  return { success: true, message: 'Barang inventaris "' + namaDihapus + '" berhasil dihapus.' };
}

function ensureKolomMasterBlok_(sheet) {
  if (!sheet) return;
  if (sheet.getLastColumn() === 0) {
    sheet.appendRow(['Blok', 'Nomor_Awal', 'Nomor_Akhir', 'Keterangan']);
    sheet.getRange(1, 1, 1, 4).setFontWeight('bold');
  }
}
function getAllMasterBlokAdmin(authNik, authPin) {
  const auth = verifikasiAdmin(authNik, authPin);
  if (!auth.valid || (!auth.isSuper && !auth.canWarga)) {
    return { success: false, message: 'Akses ditolak! Khusus Admin Kependudukan atau Super Admin.' };
  }
  const ss = getMasterSpreadsheet();
  let sheet = ss.getSheetByName('MasterBlok');
  if (!sheet) sheet = ss.insertSheet('MasterBlok');
  ensureKolomMasterBlok_(sheet);
  const list = bacaTabelByHeader(sheet)
    .filter(r => r['Blok'])
    .map(r => ({
      rowNum: r._rowNum,
      blok: String(r['Blok'] || '').trim().toUpperCase(),
      min: parseInt(r['Nomor_Awal'] || r['No_Min'] || '1', 10) || 1,
      max: parseInt(r['Nomor_Akhir'] || r['No_Max'] || '1', 10) || 1,
      ket: String(r['Keterangan'] || '').trim()
    }))
    .sort((a, b) => a.blok.localeCompare(b.blok) || (a.min - b.min));
  return { success: true, list: list };
}
function simpanMasterBlokAdmin(authNik, authPin, blokObj) {
  const auth = verifikasiAdmin(authNik, authPin);
  if (!auth.valid || (!auth.isSuper && !auth.canWarga)) {
    return { success: false, message: 'Akses ditolak! Khusus Admin Kependudukan atau Super Admin.' };
  }
  try {
    const ss = getMasterSpreadsheet();
    let sheet = ss.getSheetByName('MasterBlok');
    if (!sheet) sheet = ss.insertSheet('MasterBlok');
    ensureKolomMasterBlok_(sheet);
    const rowNum = parseInt(blokObj.rowNum || '-1', 10);
    const blok = String(blokObj.blok || '').trim().toUpperCase();
    const min = parseInt(String(blokObj.min || '1').replace(/\D/g, ''), 10) || 1;
    const max = parseInt(String(blokObj.max || '1').replace(/\D/g, ''), 10) || 1;
    const ket = String(blokObj.ket || '').trim();
    if (!blok) return { success: false, message: 'Nama / Kode Blok wajib diisi (contoh: A, B1, C2).' };
    if (min < 1 || max < min) {
      return { success: false, message: 'Nomor Maksimal tidak boleh lebih kecil dari Nomor Minimal (minimal 1).' };
    }
    const existingRows = bacaTabelByHeader(sheet);
    const bentrokRentang = existingRows.find(r => {
      if (String(r['Blok'] || '').trim().toUpperCase() !== blok || r._rowNum === rowNum) return false;
      const rMin = parseInt(r['Nomor_Awal'] || r['No_Min'] || '1', 10) || 1;
      const rMax = parseInt(r['Nomor_Akhir'] || r['No_Max'] || '1', 10) || 1;
      return (min <= rMax && max >= rMin);
    });
    if (bentrokRentang) {
      const bMin = String(bentrokRentang['Nomor_Awal'] || bentrokRentang['No_Min'] || '1').padStart(2, '0');
      const bMax = String(bentrokRentang['Nomor_Akhir'] || bentrokRentang['No_Max'] || '1').padStart(2, '0');
      return {
        success: false,
        message: 'Rentang nomor rumah pada Blok "' + blok + '" tumpang tindih dengan rentang yang sudah ada (' + bMin + ' s/d ' + bMax + ').'
      };
    }
    simpanBarisByHeader(sheet, rowNum > 1 ? rowNum : -1, {
      Blok: blok, Nomor_Awal: min, Nomor_Akhir: max, No_Min: min, No_Max: max,
      Keterangan: ket || ('Blok ' + blok + ' (No. ' + String(min).padStart(2, '0') + ' s/d ' + String(max).padStart(2, '0') + ')')
    });
    catatLogPerubahan(auth.nik, auth.nama, 'Pengurus (' + auth.role + ')', rowNum > 1 ? 'Ubah Master Blok' : 'Tambah Master Blok', blok, 'Blok ' + blok + ' (No. ' + min + ' s/d ' + max + ')');
    return {
      success: true,
      message: 'Data Blok "' + blok + '" (No. ' + String(min).padStart(2, '0') + ' s/d ' + String(max).padStart(2, '0') + ') berhasil disimpan!'
    };
  } catch (e) {
    return { success: false, message: 'Gagal menyimpan Master Blok: ' + e.toString() };
  }
}
function hapusMasterBlokAdmin(authNik, authPin, rowNumTarget) {
  const auth = verifikasiAdmin(authNik, authPin);
  if (!auth.valid || (!auth.isSuper && !auth.canWarga)) {
    return { success: false, message: 'Akses ditolak! Khusus Admin Kependudukan atau Super Admin.' };
  }
  const rowNum = parseInt(rowNumTarget || '-1', 10);
  if (rowNum <= 1) return { success: false, message: 'Baris blok tidak valid.' };
  const ss = getMasterSpreadsheet();
  const sheet = ss.getSheetByName('MasterBlok');
  if (!sheet) return { success: false, message: 'Tab MasterBlok tidak ditemukan.' };
  const found = bacaTabelByHeader(sheet).find(r => r._rowNum === rowNum);
  if (!found) return { success: false, message: 'Data blok tidak ditemukan.' };
  const namaBlok = String(found['Blok'] || '').trim().toUpperCase();
  const rMin = parseInt(found['Nomor_Awal'] || found['No_Min'] || '1', 10) || 1;
  const rMax = parseInt(found['Nomor_Akhir'] || found['No_Max'] || '1', 10) || 1;
  const ssWarga = getWargaSpreadsheet();
  const sheetKK = ssWarga.getSheetByName(SHEET_KK);
  if (sheetKK) {
    const wargaDiRentang = bacaTabelByHeader(sheetKK).filter(k => {
      if (String(k['Blok'] || '').trim().toUpperCase() !== namaBlok) return false;
      const noNum = parseInt(String(k['No_Rumah'] || '').replace(/\D/g, ''), 10) || 0;
      return noNum >= rMin && noNum <= rMax;
    });
    if (wargaDiRentang.length > 0) {
      return {
        success: false,
        message: 'Rentang Blok "' + namaBlok + '" (' + rMin + '–' + rMax + ') tidak dapat dihapus karena masih memiliki ' + wargaDiRentang.length + ' unit KK/rumah terdaftar.'
      };
    }
  }
  sheet.deleteRow(rowNum);
  catatLogPerubahan(auth.nik, auth.nama, 'Pengurus (' + auth.role + ')', 'Hapus Master Blok', namaBlok, 'Menghapus Blok ' + namaBlok + ' (' + rMin + '-' + rMax + ')');
  return { success: true, message: 'Rentang Blok "' + namaBlok + '" (' + rMin + '–' + rMax + ') berhasil dihapus dari MasterBlok.' };
}

function getAllMasterLaporanAdmin(authNik, authPin) {
  const auth = verifikasiAdmin(authNik, authPin);
  if (!auth.valid || !auth.isSuper) {
    return { success: false, message: 'Akses ditolak! Hanya Super Admin yang dapat mengelola kategori aduan.' };
  }
  const ss = getMasterSpreadsheet();
  let sheet = ss.getSheetByName('MasterLaporan');
  if (!sheet) {
    sheet = ss.insertSheet('MasterLaporan');
    sheet.appendRow(['Jenis_Laporan', 'Bidang_Penanggung_Jawab']);
    sheet.getRange(1, 1, 1, 2).setFontWeight('bold');
  }
  const list = bacaTabelByHeader(sheet)
    .filter(r => r['Jenis_Laporan'])
    .map(r => ({
      rowNum: r._rowNum,
      jenis: String(r['Jenis_Laporan'] || '').trim(),
      bidang: String(r['Bidang_Penanggung_Jawab'] || 'ALL').trim().toUpperCase()
    }));
  return { success: true, list: list };
}
function simpanMasterLaporanAdmin(authNik, authPin, lapObj) {
  const auth = verifikasiAdmin(authNik, authPin);
  if (!auth.valid || !auth.isSuper) {
    return { success: false, message: 'Akses ditolak! Hanya Super Admin yang dapat mengelola kategori aduan.' };
  }
  try {
    const ss = getMasterSpreadsheet();
    let sheet = ss.getSheetByName('MasterLaporan');
    if (!sheet) {
      sheet = ss.insertSheet('MasterLaporan');
      sheet.appendRow(['Jenis_Laporan', 'Bidang_Penanggung_Jawab']);
      sheet.getRange(1, 1, 1, 2).setFontWeight('bold');
    }
    const rowNum = parseInt(lapObj.rowNum || '-1', 10);
    const jenis = String(lapObj.jenis || '').trim();
    const bidang = String(lapObj.bidang || 'ALL')
      .split(',').map(b => b.trim().toUpperCase()).filter(Boolean).join(', ') || 'ALL';
    if (!jenis) return { success: false, message: 'Nama Kategori Laporan wajib diisi.' };
    const existingRows = bacaTabelByHeader(sheet);
    const duplikat = existingRows.find(r =>
      String(r['Jenis_Laporan'] || '').trim().toLowerCase() === jenis.toLowerCase() &&
      r._rowNum !== rowNum
    );
    if (duplikat) {
      return { success: false, message: 'Kategori "' + jenis + '" sudah ada. Gunakan tombol Edit pada baris terkait.' };
    }
    simpanBarisByHeader(sheet, rowNum > 1 ? rowNum : -1, {
      Jenis_Laporan: jenis, Bidang_Penanggung_Jawab: bidang
    });
    catatLogPerubahan(auth.nik, auth.nama, 'Super Admin', rowNum > 1 ? 'Ubah Kategori Laporan' : 'Tambah Kategori Laporan', jenis, jenis + ' (Bidang: ' + bidang + ')');
    return { success: true, message: 'Kategori aduan "' + jenis + '" (Bidang: ' + bidang + ') berhasil disimpan!' };
  } catch (e) {
    return { success: false, message: 'Gagal menyimpan kategori aduan: ' + e.toString() };
  }
}
function hapusMasterLaporanAdmin(authNik, authPin, rowNumTarget) {
  const auth = verifikasiAdmin(authNik, authPin);
  if (!auth.valid || !auth.isSuper) {
    return { success: false, message: 'Akses ditolak! Hanya Super Admin yang dapat menghapus kategori aduan.' };
  }
  const rowNum = parseInt(rowNumTarget || '-1', 10);
  if (rowNum <= 1) return { success: false, message: 'Baris kategori tidak valid.' };
  const ss = getMasterSpreadsheet();
  const sheet = ss.getSheetByName('MasterLaporan');
  if (!sheet) return { success: false, message: 'Tab MasterLaporan tidak ditemukan.' };
  const found = bacaTabelByHeader(sheet).find(r => r._rowNum === rowNum);
  if (!found) return { success: false, message: 'Data kategori tidak ditemukan.' };
  const namaDihapus = found['Jenis_Laporan'] || '-';
  sheet.deleteRow(rowNum);
  catatLogPerubahan(auth.nik, auth.nama, 'Super Admin', 'Hapus Kategori Laporan', namaDihapus, 'Menghapus kategori ' + namaDihapus);
  return { success: true, message: 'Kategori aduan "' + namaDihapus + '" berhasil dihapus.' };
}
function getPengaturanDendaIPLAdmin(authNik, authPin) {
  const auth = verifikasiAdmin(authNik, authPin);
  if (!auth.valid || (!auth.isSuper && !auth.canIpl)) {
    return { success: false, message: 'Akses ditolak! Khusus Bendahara IPL atau Super Admin.' };
  }
  const cfg = getPortalInitConfig();
  return {
    success: true, nominal: cfg.denda.nominal || 0,
    batasBulan: cfg.denda.batasBulan || 0, tipe: cfg.denda.tipe || 'FIX'
  };
}
function simpanPengaturanDendaIPLAdmin(authNik, authPin, dendaObj) {
  const auth = verifikasiAdmin(authNik, authPin);
  if (!auth.valid || (!auth.isSuper && !auth.canIpl)) {
    return { success: false, message: 'Akses ditolak! Khusus Bendahara IPL atau Super Admin.' };
  }
  try {
    const ss = getMasterSpreadsheet();
    let sheet = ss.getSheetByName('KonfigurasiPortal');
    if (!sheet) {
      sheet = ss.insertSheet('KonfigurasiPortal');
      sheet.appendRow(['Parameter', 'Nilai', 'Keterangan']);
      sheet.getRange(1, 1, 1, 3).setFontWeight('bold');
    }
    const nominal = Math.max(0, parseInt(String(dendaObj.nominal || '0').replace(/\D/g, ''), 10) || 0);
    const batasBulan = Math.max(0, parseInt(String(dendaObj.batasBulan || '0').replace(/\D/g, ''), 10) || 0);
    const tipe = String(dendaObj.tipe || 'FIX').trim().toUpperCase() === 'PER_BULAN' ? 'PER_BULAN' : 'FIX';
    const updateParam = (keyName, val, ket) => {
      const rows = sheet.getDataRange().getDisplayValues();
      let foundRow = -1;
      for (let i = 1; i < rows.length; i++) {
        if (String(rows[i][0] || '').trim().toUpperCase() === keyName) {
          foundRow = i + 1; break;
        }
      }
      if (foundRow > 1) sheet.getRange(foundRow, 2).setValue(val);
      else sheet.appendRow([keyName, val, ket]);
    };
    updateParam('DENDA_IPL_NOMINAL', nominal, 'Besaran denda keterlambatan IPL (Rp)');
    updateParam('DENDA_IPL_BATAS_BULAN', batasBulan, 'Batas toleransi tunggakan bulan sebelum kena denda');
    updateParam('DENDA_IPL_TIPE', tipe, 'Tipe perhitungan denda (FIX atau PER_BULAN)');
    catatLogIPL(auth.nik, auth.nama, 'Pengurus (' + auth.role + ')', 'Ubah Pengaturan Denda IPL', 'DENDA_IPL', 'Nominal: Rp ' + nominal.toLocaleString('id-ID') + ', Limit: ' + batasBulan + ' bln, Tipe: ' + tipe);
    return {
      success: true,
      message: 'Pengaturan Denda IPL berhasil disimpan! (Rp ' + nominal.toLocaleString('id-ID') + ' • Limit toleransi ' + batasBulan + ' bulan • Tipe ' + tipe + ')'
    };
  } catch (e) {
    return { success: false, message: 'Gagal menyimpan pengaturan denda IPL: ' + e.toString() };
  }
}
function bolehTanganiBidangLaporan_(bidangKategoriStr, auth) {
  if (!auth || !auth.valid) return false;
  if (auth.isSuper) return true;
  const daftarBidangKat = String(bidangKategoriStr || 'ALL')
    .split(',').map(b => b.trim().toUpperCase()).filter(Boolean);
  if (daftarBidangKat.length === 0 || daftarBidangKat.includes('ALL')) return true;
  const daftarBidangAdmin = String(auth.bidangLaporan || 'NONE')
    .split(',').map(b => b.trim().toUpperCase()).filter(Boolean);
  if (daftarBidangAdmin.includes('ALL')) return true;
  return daftarBidangKat.some(bKat => daftarBidangAdmin.includes(bKat));
}
function getDaftarBidangLaporanTersedia() {
  const roles = getMasterRoleAdminData();
  const bidangSet = new Set();
  roles.forEach(r => {
    String(r.bidangLaporan || '')
      .split(',').map(b => b.trim().toUpperCase())
      .filter(b => b && b !== 'NONE' && b !== 'ALL')
      .forEach(b => bidangSet.add(b));
  });
  getMasterLaporanData().forEach(m => {
    String(m.bidangPenanggungJawab || '')
      .split(',').map(b => b.trim().toUpperCase())
      .filter(b => b && b !== 'NONE' && b !== 'ALL')
      .forEach(b => bidangSet.add(b));
  });
  return Array.from(bidangSet).sort();
}
