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
    min: parseInt(r['No_Min'] || '1', 10) || 1,
    max: parseInt(r['No_Max'] || '50', 10) || 50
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

function getMasterInventarisData() {
  const sheet = getMasterSpreadsheet().getSheetByName('MasterInventaris');
  if (!sheet) return [];
  return bacaTabelByHeader(sheet).filter(r => r['Nama_Barang']).map(r => ({
    kode: r['Kode_Barang'] || '',
    nama: r['Nama_Barang'],
    stok: parseInt(r['Stok_Total'] || '1', 10) || 1,
    ket: r['Keterangan'] || 'Tersedia'
  }));
}

function parsePeriodeToInt_(mmYyyyStr, defaultVal) {
  const m = String(mmYyyyStr || '').trim().match(/^(\d{1,2})\/(\d{4})$/);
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
      const pMulaiRaw = String(r['Periode_Mulai'] || '').trim();
      const pSelesaiRaw = String(r['Periode_Selesai'] || '').trim();
      const pMulai = pMulaiRaw || (pBerlaku !== 'RUTIN' && pBerlaku !== 'SUKARELA' ? pBerlaku : '01/2020');
      const pSelesai = pSelesaiRaw || (pBerlaku !== 'RUTIN' && pBerlaku !== 'SUKARELA' ? pBerlaku : '12/2099');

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
        selesaiInt: parsePeriodeToInt_(pSelesai, 209912)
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
    periodeMulai: String(r['Periode_Mulai'] || '').trim() || '01/2020',
    periodeSelesai: String(r['Periode_Selesai'] || '').trim() || '12/2099'
  }));
  return { success: true, list: list };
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
    let pMulai = String(posObj.periodeMulai || '').trim();
    let pSelesai = String(posObj.periodeSelesai || '').trim();
    let pBerlakuFinal = tipe;
    if (tipe === 'INSIDENTIL') {
      if (!/^\d{2}\/\d{4}$/.test(pMulai)) {
        return { success: false, message: 'Untuk Iuran Insidentil, Periode Target (MM/YYYY) wajib diisi.' };
      }
      pBerlakuFinal = pMulai;
      pSelesai = pMulai;
    } else if (tipe === 'SUKARELA') {
      pBerlakuFinal = 'SUKARELA';
      pMulai = pMulai || '01/2020';
      pSelesai = pSelesai || '12/2099';
    } else {
      pBerlakuFinal = 'RUTIN';
      if (!/^\d{2}\/\d{4}$/.test(pMulai)) pMulai = '01/2020';
      if (!/^\d{2}\/\d{4}$/.test(pSelesai)) pSelesai = '12/2099';
    }
    if (rowNum === -1 && pBerlakuFinal === 'RUTIN' && pMulai !== '01/2020') {
      const existingRows = bacaTabelByHeader(sheet);
      const sebelumMulai = tambahBulanPeriode_(pMulai, -1);
      existingRows.forEach(er => {
        if (String(er['Nama_Pos'] || '').trim().toLowerCase() === namaPos.toLowerCase() &&
            String(er['Periode_Berlaku'] || '').trim().toUpperCase() === 'RUTIN' &&
            String(er['Status_Aktif'] || 'YA').trim().toUpperCase() === 'YA') {
          const sLama = String(er['Periode_Selesai'] || '12/2099').trim();
          if (parsePeriodeToInt_(sLama, 209912) >= parsePeriodeToInt_(pMulai, 202001)) {
            simpanBarisByHeader(sheet, er._rowNum, { Periode_Selesai: "'" + sebelumMulai });
          }
        }
      });
    }
    simpanBarisByHeader(sheet, rowNum > 0 ? rowNum : -1, {
      Nama_Pos: namaPos,
      Nominal_Default: nominal,
      Sasaran_Hunian: scope,
      Sasaran_Rumah: scope,
      Periode_Berlaku: "'" + pBerlakuFinal,
      Status_Aktif: statusAktif,
      Periode_Mulai: "'" + pMulai,
      Periode_Selesai: "'" + pSelesai
    });
    catatLogIPL(auth.nik, auth.nama, `Pengurus (${auth.role})`, rowNum > 0 ? 'Ubah Master Pos IPL' : 'Tambah Master Pos IPL', namaPos, `${pBerlakuFinal} • Rp ${nominal.toLocaleString('id-ID')} (${pMulai} s/d ${pSelesai})`);
    return { success: true, message: `Pos IPL "${namaPos}" berhasil disimpan ke MASTER_SKEMA!` };
  } catch (e) {
    return { success: false, message: 'Gagal menyimpan Pos IPL: ' + e.toString() };
  }
}
function parseKodeHakAkses_(kodeStr) {
  const tokens = String(kodeStr || '')
    .split(',')
    .map(t => t.trim().toUpperCase())
    .filter(Boolean);
  const isSuper = tokens.includes('SUPER_ADMIN') || tokens.includes('SUPER');
  const canIpl = isSuper || tokens.includes('IPL');
  const canBantuIpl = isSuper || tokens.includes('BANTU_IPL');
  const canWarga = isSuper || tokens.includes('WARGA') || tokens.includes('KEPENDUDUKAN');
  const canBantuWarga = isSuper || tokens.includes('BANTU_WARGA');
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
    isSuper: isSuper,
    canIpl: canIpl,
    canBantuIpl: canBantuIpl,
    canWarga: canWarga,
    canBantuWarga: canBantuWarga,
    canDokumenWarga: canDokumenWarga,
    canInventaris: canInventaris,
    canRekapBalita: canRekapBalita,
    canRekapLansia: canRekapLansia,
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
      namaRole: r['Nama_Role'],
      isSuper: isSuper,
      canIpl: isSuper || String(r['Akses_IPL'] || '').toUpperCase() === 'YA',
      canBantuIpl: isSuper,
      canWarga: canWarga,
      canBantuWarga: isSuper,
      canDokumenWarga: canDok,
      canInventaris: isSuper || String(r['Akses_Inventaris'] || '').toUpperCase() === 'YA',
      canRekapBalita: canWarga || canDok,
      canRekapLansia: canWarga || canDok,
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
    if (hasil.length > 0) {
      cache.put(cacheKey, JSON.stringify(hasil), 21600);
    }
    return hasil;
  } catch (e) {
    Logger.log('Error getWilayahIndonesia: ' + e.message);
    return [];
  }
}
function sinkronisasiMasterWilayahBulanan() {
  const idSheetWilayah = getAppConfig().WILAYAH_SHEET_ID || '1rgn9rgfMtfcZm3KnCNslabu4ludWcDKhwp8LSlvQ1Dg';
  if (!idSheetWilayah) {
    throw new Error("Kunci 'WILAYAH_SHEET_ID' belum diisi di tab Konfigurasi!");
  }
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
        if (text && text.length > 10000) {
          csvText = text;
          break;
        }
      }
    } catch (e) {}
  }
  if (!csvText) {
    throw new Error('Gagal mengunduh sumber data wilayah dari semua alamat cadangan.');
  }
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
    if (kode.length === 2) {
      listProv.push(["'" + kode, nama]);
    } else if (kode.length === 4) {
      listKota.push(["'" + kode, "'" + kode.substring(0, 2), nama]);
    } else if (kode.length === 6) {
      listKec.push(["'" + kode, "'" + kode.substring(0, 4), nama]);
    } else if (kode.length === 10) {
      listKel.push(["'" + kode, "'" + kode.substring(0, 6), nama]);
    }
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
