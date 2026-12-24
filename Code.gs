const SHEET_CONFIG = 'Konfigurasi';
const SHEET_LOG = 'LogAktivitas';
const SHEET_ADMIN = 'AdminPaguyuban';
const SHEET_PIN = 'PinWarga';
const SHEET_KK = 'DataKK';
const SHEET_ANGGOTA = 'AnggotaKeluarga';
const SHEET_PENDING_WARGA = 'PendingDataWarga';
const SHEET_SNAPSHOT_WARGA = 'SnapshotWargaBulanan';
const SHEET_IPL = 'PembayaranIPL';
const SHEET_RINCIAN_SPLIT_IPL = 'RincianSplitIPL';
const SHEET_SALDO_IPL = 'SaldoRumahIPL';
const SHEET_LOG_IPL = 'LogPembayaranIPL';
const SHEET_LAPORAN = 'LaporanWarga';
const SHEET_PINJAM_INV = 'PeminjamanInventaris';

function doGet(e) {
  return HtmlService.createTemplateFromFile('Index')
    .evaluate()
    .setTitle('Portal Warga - Paguyuban Patra Grande')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}

function getAppConfig() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(SHEET_CONFIG);
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_CONFIG);
    sheet.appendRow(['Parameter', 'Nilai', 'Keterangan']);
    sheet.appendRow(['MASTER_SKEMA_ID', '', 'ID Spreadsheet Master Skema']);
    sheet.appendRow(['WARGA_SHEET_ID', '', 'ID Spreadsheet Data Warga & KK']);
    sheet.appendRow(['WARGA_FOLDER_ID', '', 'ID Folder Google Drive Berkas Warga']);
    sheet.appendRow(['IPL_SHEET_ID', '', 'ID Spreadsheet Pembayaran IPL']);
    sheet.appendRow(['IPL_FOLDER_ID', '', 'ID Folder Google Drive Bukti Transfer IPL']);
    sheet.appendRow(['LAPORAN_SHEET_ID', '', 'ID Spreadsheet Laporan & Inventaris']);
    sheet.appendRow(['LAPORAN_FOLDER_ID', '', 'ID Folder Google Drive Foto Laporan']);
    sheet.appendRow(['LOGO_FILE_ID', '', 'ID File Logo Paguyuban di Google Drive']);
    sheet.getRange(1, 1, 1, 3).setFontWeight('bold');
  }
  const data = sheet.getDataRange().getDisplayValues();
  const cfg = {};
  for (let i = 1; i < data.length; i++) {
    const k = String(data[i][0] || '').trim();
    const v = String(data[i][1] || '').trim();
    if (k) cfg[k] = v;
  }
  return cfg;
}

function getMasterSpreadsheet() {
  const id = getAppConfig().MASTER_SKEMA_ID;
  return id ? SpreadsheetApp.openById(id) : SpreadsheetApp.getActiveSpreadsheet();
}

function getWargaSpreadsheet() {
  const id = getAppConfig().WARGA_SHEET_ID;
  return id ? SpreadsheetApp.openById(id) : SpreadsheetApp.getActiveSpreadsheet();
}

function getIplSpreadsheet() {
  const id = getAppConfig().IPL_SHEET_ID;
  return id ? SpreadsheetApp.openById(id) : SpreadsheetApp.getActiveSpreadsheet();
}

function getLaporanSpreadsheet() {
  const id = getAppConfig().LAPORAN_SHEET_ID;
  return id ? SpreadsheetApp.openById(id) : SpreadsheetApp.getActiveSpreadsheet();
}

function getLogoBase64() {
  try {
    const fileId = getAppConfig().LOGO_FILE_ID;
    if (!fileId) return '';
    const file = DriveApp.getFileById(fileId);
    const blob = file.getBlob();
    return 'data:' + blob.getContentType() + ';base64,' + Utilities.base64Encode(blob.getBytes());
  } catch (e) {
    return '';
  }
}

function normalisasiNoHP(hp) {
  let clean = String(hp || '').replace(/\D/g, '').trim();
  if (clean.startsWith('62')) clean = '0' + clean.slice(2);
  else if (clean.startsWith('8') && clean.length >= 9 && clean.length <= 13) clean = '0' + clean;
  return clean;
}

function normalisasiNoRumah_(noRumah) {
  const clean = String(noRumah || '').replace(/^'/, '').trim();
  if (!clean) return '';
  if (/^\d+$/.test(clean)) return clean.padStart(2, '0');
  return clean.toUpperCase();
}

function cocokRumah_(blokA, rumahA, blokB, rumahB) {
  return String(blokA || '').trim().toUpperCase() === String(blokB || '').trim().toUpperCase() &&
         normalisasiNoRumah_(rumahA) === normalisasiNoRumah_(rumahB);
}

function isStatusOwnerOnly_(statusHunian) {
  const s = String(statusHunian || '').toLowerCase().trim();
  if (!s) return false;
  if (s.includes('tidak ditempati') || s.includes('kosong') || s.includes('disewakan') || s.includes('non-domisili') || s.includes('non domisili') || s.includes('tidak tinggal')) {
    return true;
  }
  return s.includes('pemilik rumah') || s === 'pemilik';
}

function bacaTabelByHeader(sheet) {
  if (!sheet || sheet.getLastRow() < 2) return [];
  const vals = sheet.getDataRange().getDisplayValues();
  const headers = vals[0].map(h => String(h || '').trim());
  const out = [];
  for (let i = 1; i < vals.length; i++) {
    const obj = { _rowNum: i + 1 };
    headers.forEach((h, idx) => { if (h) obj[h] = String(vals[i][idx] || '').trim(); });
    out.push(obj);
  }
  return out;
}

function simpanBarisByHeader(sheet, rowNum, dataObj) {
  const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getDisplayValues()[0].map(h => String(h || '').trim());
  if (rowNum && rowNum > 1) {
    const existing = sheet.getRange(rowNum, 1, 1, headers.length).getValues()[0];
    const updated = headers.map((h, idx) => Object.prototype.hasOwnProperty.call(dataObj, h) ? dataObj[h] : existing[idx]);
    sheet.getRange(rowNum, 1, 1, headers.length).setValues([updated]);
  } else {
    const newRow = headers.map(h => Object.prototype.hasOwnProperty.call(dataObj, h) ? dataObj[h] : '');
    sheet.appendRow(newRow);
  }
}

function simpanBanyakBarisByHeader(sheet, listDataObj) {
  if (!listDataObj || listDataObj.length === 0) return;
  const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getDisplayValues()[0].map(h => String(h || '').trim());
  const rows = listDataObj.map(obj => headers.map(h => Object.prototype.hasOwnProperty.call(obj, h) ? obj[h] : ''));
  sheet.getRange(sheet.getLastRow() + 1, 1, rows.length, headers.length).setValues(rows);
}

function getOrCreateSubfolder(parentFolder, folderName) {
  const it = parentFolder.getFoldersByName(folderName);
  return it.hasNext() ? it.next() : parentFolder.createFolder(folderName);
}

function uploadBase64File(folder, base64Data, originalName, prefixName) {
  const splitData = base64Data.split(',');
  const mimeMatch = splitData[0].match(/:(.*?);/);
  const mimeType = mimeMatch ? mimeMatch[1] : 'application/octet-stream';
  const bytes = Utilities.base64Decode(splitData[1]);
  const ext = originalName && originalName.includes('.') ? '.' + originalName.split('.').pop() : '';
  const blob = Utilities.newBlob(bytes, mimeType, prefixName + ext);
  const file = folder.createFile(blob);
  file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  return file.getUrl();
}

function catatLogPerubahan(nikPelaku, namaPelaku, tipePelaku, aksi, targetId, detail) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    let sheet = ss.getSheetByName(SHEET_LOG);
    if (!sheet) {
      sheet = ss.insertSheet(SHEET_LOG);
      sheet.appendRow(['Timestamp', 'NIK_Pelaku', 'Nama_Pelaku', 'Tipe_Pelaku', 'Aksi', 'Target_ID', 'Detail_Perubahan']);
      sheet.getRange(1, 1, 1, 7).setFontWeight('bold');
    }
    const ts = Utilities.formatDate(new Date(), "Asia/Jakarta", "dd/MM/yyyy HH:mm:ss");
    sheet.appendRow([ts, "'" + String(nikPelaku || ''), namaPelaku || '-', tipePelaku || '-', aksi || '-', "'" + String(targetId || ''), detail || '-']);
  } catch (e) {}
}

function catatLogIPL(nikPelaku, namaPelaku, tipePelaku, aksi, idTrx, detail) {
  try {
    const ss = getIplSpreadsheet();
    let sheet = ss.getSheetByName(SHEET_LOG_IPL);
    if (!sheet) {
      sheet = ss.insertSheet(SHEET_LOG_IPL);
      sheet.appendRow(['Timestamp', 'NIK_Pelaku', 'Nama_Pelaku', 'Tipe_Pelaku', 'Aksi', 'ID_Transaksi', 'Detail']);
      sheet.getRange(1, 1, 1, 7).setFontWeight('bold');
    }
    const ts = Utilities.formatDate(new Date(), "Asia/Jakarta", "dd/MM/yyyy HH:mm:ss");
    sheet.appendRow([ts, "'" + String(nikPelaku || ''), namaPelaku || '-', tipePelaku || '-', aksi || '-', "'" + String(idTrx || ''), detail || '-']);
  } catch (e) {}
}

function getPortalInitConfig() {
  const ss = getMasterSpreadsheet();
  const sheet = ss.getSheetByName('KonfigurasiPortal');
  const cfg = {
    tabs: { form: true, ipl: true, lap: true, inv: true, pin: true, dash: true },
    denda: { nominal: 0, batasBulan: 0, tipe: 'FIX' }
  };
  if (!sheet) return cfg;
  bacaTabelByHeader(sheet).forEach(r => {
    const p = String(r['Parameter'] || '').trim().toUpperCase();
    const v = String(r['Nilai'] || '').trim();
    if (p === 'TAB_WARGA') cfg.tabs.form = (v.toUpperCase() !== 'NONAKTIF');
    if (p === 'TAB_IPL') cfg.tabs.ipl = (v.toUpperCase() !== 'NONAKTIF');
    if (p === 'TAB_LAPORAN') cfg.tabs.lap = (v.toUpperCase() !== 'NONAKTIF');
    if (p === 'TAB_INVENTARIS') cfg.tabs.inv = (v.toUpperCase() !== 'NONAKTIF');
    if (p === 'TAB_PIN') cfg.tabs.pin = (v.toUpperCase() !== 'NONAKTIF');
    if (p === 'TAB_DASHBOARD') cfg.tabs.dash = (v.toUpperCase() !== 'NONAKTIF');
    if (p === 'DENDA_IPL_NOMINAL') cfg.denda.nominal = parseInt(v.replace(/\D/g, ''), 10) || 0;
    if (p === 'DENDA_IPL_BATAS_BULAN') cfg.denda.batasBulan = parseInt(v.replace(/\D/g, ''), 10) || 0;
    if (p === 'DENDA_IPL_TIPE') cfg.denda.tipe = v.toUpperCase() === 'PER_BULAN' ? 'PER_BULAN' : 'FIX';
  });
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

function getMasterPosIPLData() {
  const sheet = getMasterSpreadsheet().getSheetByName('MasterPosIPL');
  if (!sheet) return [{ namaPos: 'Iuran Pengelolaan Lingkungan', nominalDefault: 120000, periodeBerlaku: 'RUTIN', hunianScope: 'SEMUA' }];
  return bacaTabelByHeader(sheet).filter(r => r['Nama_Pos']).map(r => ({
    namaPos: r['Nama_Pos'],
    nominalDefault: parseInt(String(r['Nominal_Default'] || '0').replace(/\D/g, ''), 10) || 0,
    periodeBerlaku: String(r['Periode_Berlaku'] || 'RUTIN').trim().toUpperCase(),
    hunianScope: String(r['Hunian_Scope'] || 'SEMUA').trim().toUpperCase()
  }));
}

function parseKodeHakAkses_(kodeStr) {
  const tokens = String(kodeStr || '')
    .split(',')
    .map(t => t.trim().toUpperCase())
    .filter(Boolean);

  const isSuper = tokens.includes('SUPER_ADMIN') || tokens.includes('SUPER');
  const canIpl = isSuper || tokens.includes('IPL');
  const canWarga = isSuper || tokens.includes('WARGA') || tokens.includes('KEPENDUDUKAN');
  const canDokumenWarga = isSuper || canWarga || tokens.includes('DOKUMEN_WARGA');
  const canInventaris = isSuper || tokens.includes('INVENTARIS') || tokens.includes('SARANA');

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
    canWarga: canWarga,
    canDokumenWarga: canDokumenWarga,
    canInventaris: canInventaris,
    bidangLaporan: bidangList.length > 0 ? bidangList.join(', ') : 'NONE'
  };
}

function getMasterRoleAdminData() {
  const sheet = getMasterSpreadsheet().getSheetByName('MasterRoleAdmin');
  if (!sheet) {
    return [
      { namaRole: 'Super Admin', isSuper: true, canIpl: true, canWarga: true, canDokumenWarga: true, canInventaris: true, bidangLaporan: 'ALL' },
      { namaRole: 'Bendahara', isSuper: false, canIpl: true, canWarga: false, canDokumenWarga: false, canInventaris: false, bidangLaporan: 'KEUANGAN' },
      { namaRole: 'Kependudukan', isSuper: false, canIpl: false, canWarga: true, canDokumenWarga: true, canInventaris: false, bidangLaporan: 'KEPENDUDUKAN' },
      { namaRole: 'Sarana', isSuper: false, canIpl: false, canWarga: false, canDokumenWarga: false, canInventaris: true, bidangLaporan: 'SARANA' }
    ];
  }
  return bacaTabelByHeader(sheet).filter(r => r['Nama_Role']).map(r => {
    if (Object.prototype.hasOwnProperty.call(r, 'Kode_Hak_Akses')) {
      const parsed = parseKodeHakAkses_(r['Kode_Hak_Akses']);
      return Object.assign({ namaRole: r['Nama_Role'] }, parsed);
    }
    return {
      namaRole: r['Nama_Role'],
      isSuper: String(r['Super_Admin'] || '').toUpperCase() === 'YA',
      canIpl: String(r['Akses_IPL'] || '').toUpperCase() === 'YA',
      canWarga: String(r['Akses_Warga'] || '').toUpperCase() === 'YA',
      canDokumenWarga: String(r['Akses_Dokumen_Warga'] || '').toUpperCase() === 'YA',
      canInventaris: String(r['Akses_Inventaris'] || '').toUpperCase() === 'YA',
      bidangLaporan: r['Bidang_Laporan'] || 'NONE'
    };
  });
}

function verifikasiAdmin(identitasInput, pinInput) {
  const cleanId = String(identitasInput || '').trim();
  const cleanHp = normalisasiNoHP(cleanId);
  const cleanPin = String(pinInput || '').trim();
  if (!cleanId || !/^\d{6}$/.test(cleanPin)) return { valid: false };

  const sheet = getOrCreateAdminSheet();
  const rows = bacaTabelByHeader(sheet);
  let found = rows.find(r => r['NIK_Admin'] === cleanId);
  if (!found && cleanHp.length >= 10) found = rows.find(r => normalisasiNoHP(r['No_HP']) === cleanHp);
  if (!found || String(found['PIN_Admin']).trim() !== cleanPin) return { valid: false };

  const rawRoleStr = String(found['Role'] || '').trim();
  const roleNames = rawRoleStr.split(',').map(r => r.trim()).filter(Boolean);
  const masterRoles = getMasterRoleAdminData();

  let isSuper = false;
  let canIpl = false;
  let canWarga = false;
  let canDokumenWarga = false;
  let canInventaris = false;
  const bidangSet = new Set();

  roleNames.forEach(rName => {
    const cfg = masterRoles.find(m => m.namaRole.toLowerCase() === rName.toLowerCase());
    if (cfg) {
      if (cfg.isSuper) isSuper = true;
      if (cfg.canIpl) canIpl = true;
      if (cfg.canWarga) canWarga = true;
      if (cfg.canDokumenWarga) canDokumenWarga = true;
      if (cfg.canInventaris) canInventaris = true;
      String(cfg.bidangLaporan || '')
        .split(',')
        .map(b => b.trim().toUpperCase())
        .filter(b => b && b !== 'NONE')
        .forEach(b => bidangSet.add(b));
    }
  });

  if (isSuper) {
    canIpl = true; canWarga = true; canDokumenWarga = true; canInventaris = true;
    bidangSet.add('ALL');
  }

  return {
    valid: true,
    nik: found['NIK_Admin'],
    noHp: found['No_HP'] || '',
    nama: found['Nama_Pengurus'] || 'Pengurus',
    jabatan: found['Jabatan'] || rawRoleStr,
    role: roleNames.join(', '),
    isSuper: isSuper,
    canIpl: canIpl,
    canWarga: canWarga,
    canDokumenWarga: canDokumenWarga,
    canInventaris: canInventaris,
    bidangLaporan: bidangSet.size > 0 ? Array.from(bidangSet).join(', ') : 'NONE'
  };
}

function getWilayahIndonesia(tingkat, parentId) {
  try {
    let url = 'https://emsifa.com';
    if (tingkat === 'kota' && parentId) url = 'https://emsifa.com' + parentId + '.json';
    else if (tingkat === 'kecamatan' && parentId) url = 'https://emsifa.com' + parentId + '.json';
    else if (tingkat === 'kelurahan' && parentId) url = 'https://emsifa.com' + parentId + '.json';
    const resp = UrlFetchApp.fetch(url, { muteHttpExceptions: true });
    if (resp.getResponseCode() === 200) return JSON.parse(resp.getContentText());
  } catch (e) {}
  return [];
}

function getOrCreateAdminSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(SHEET_ADMIN);
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_ADMIN);
    sheet.appendRow(['NIK_Admin', 'No_HP', 'Nama_Pengurus', 'Jabatan', 'Role', 'PIN_Admin', 'Terakhir_Diubah']);
    sheet.getRange(1, 1, 1, 7).setFontWeight('bold');
  }
  return sheet;
}

function loginPortalUtama(identitasInput, pinInput) {
  try {
    const cleanId = String(identitasInput || '').trim();
    const cleanPin = String(pinInput || '').trim();
    if (!cleanId || !/^\d{6}$/.test(cleanPin)) {
      return { success: false, message: 'Masukkan NIK (16 digit) atau No. HP (08...) beserta 6 digit PIN!' };
    }

    const adminCheck = verifikasiAdmin(cleanId, cleanPin);
    const pinRecord = getWargaByNikOrHpFromSecurity(cleanId);
    const isWargaSecurity = (pinRecord.found && pinRecord.pin === cleanPin);

    if (!adminCheck.valid && !isWargaSecurity) {
      return { success: false, message: 'NIK / Nomor HP tidak terdaftar atau PIN Keamanan salah!' };
    }

    const nikUtama = adminCheck.valid ? adminCheck.nik : pinRecord.nik;
    const noHpUtama = adminCheck.valid ? (adminCheck.noHp || pinRecord.noHp) : pinRecord.noHp;
    const namaUtama = adminCheck.valid ? adminCheck.nama : pinRecord.nama;
    const tipeWarga = isWargaSecurity ? (pinRecord.tipeWarga || 'UTAMA') : 'UTAMA';

    let daftarRumah = [];
    try {
      const ssWarga = getWargaSpreadsheet();
      const sheetKK = ssWarga.getSheetByName(SHEET_KK);
      const sheetAng = ssWarga.getSheetByName(SHEET_ANGGOTA);
      const rowsKK = sheetKK ? bacaTabelByHeader(sheetKK) : [];
      const rowsAng = sheetAng ? bacaTabelByHeader(sheetAng) : [];

      const mapRumah = {};
      const tambahKeMap = (kkObj) => {
        if (!kkObj) return;
        const b = String(kkObj['Blok'] || '').trim().toUpperCase();
        const r = normalisasiNoRumah_(kkObj['No_Rumah']);
        const noKK = String(kkObj['Nomor_KK'] || '').trim();
        const key = b + '-' + r + '-' + noKK;
        if (b && r && !mapRumah[key]) {
          mapRumah[key] = {
            blok: b,
            noRumah: r,
            nomorKK: noKK,
            hunian: kkObj['Status_Hunian'] || '',
            nama: kkObj['Nama_Kepala_Keluarga'] || namaUtama,
            statusAjuan: 'Aktif'
          };
        }
      };

      rowsKK.forEach(k => {
        if (k['Nomor_KK'] === nikUtama || (pinRecord.noKK && k['Nomor_KK'] === pinRecord.noKK)) {
          tambahKeMap(k);
        }
      });

      rowsAng.forEach(a => {
        if (a['NIK'] === nikUtama) {
          const kMatch = rowsKK.find(k => k['Nomor_KK'] === a['Nomor_KK_Utama'] && cocokRumah_(k['Blok'], k['No_Rumah'], a['Blok'], a['No_Rumah'])) ||
                         rowsKK.find(k => cocokRumah_(k['Blok'], k['No_Rumah'], a['Blok'], a['No_Rumah']));
          if (kMatch) tambahKeMap(kMatch);
        }
      });

      if (Object.keys(mapRumah).length === 0 && pinRecord.blok && pinRecord.noRumah) {
        const kkFallback = rowsKK.find(k => cocokRumah_(k['Blok'], k['No_Rumah'], pinRecord.blok, pinRecord.noRumah));
        if (kkFallback) tambahKeMap(kkFallback);
      }

      daftarRumah = Object.values(mapRumah);

      const sheetPend = ssWarga.getSheetByName(SHEET_PENDING_WARGA);
      if (sheetPend) {
        bacaTabelByHeader(sheetPend)
          .filter(p => p['NIK_Pengaju'] === nikUtama && p['Status_Verifikasi'] === 'Menunggu Verifikasi')
          .forEach(p => {
            const b = String(p['Blok'] || '').trim().toUpperCase();
            const r = normalisasiNoRumah_(p['No_Rumah']);
            const sudahAda = daftarRumah.some(x => x.blok === b && x.noRumah === r);
            if (!sudahAda && b && r) {
              daftarRumah.push({
                blok: b, noRumah: r, nomorKK: p['Nomor_KK'] || '',
                hunian: 'Pengajuan Baru', nama: p['Nama_Pengaju'] || namaUtama,
                statusAjuan: 'Menunggu Verifikasi'
              });
            }
          });
      }
    } catch (e) {}

    const isWargaFinal = Boolean(isWargaSecurity || daftarRumah.length > 0);

    if (adminCheck.valid && isWargaFinal && (!pinRecord.found || pinRecord.pin !== cleanPin)) {
      try {
        const rmh0 = daftarRumah[0] || {};
        simpanAtauUpdatePinWarga(nikUtama, rmh0.nomorKK || nikUtama, namaUtama, rmh0.blok || '', rmh0.noRumah || '', cleanPin, noHpUtama, tipeWarga);
      } catch (e) {}
    }

    return {
      success: true,
      isWarga: isWargaFinal,
      isAdmin: adminCheck.valid,
      adminData: adminCheck.valid ? adminCheck : null,
      wargaData: {
        nik: nikUtama,
        noHp: noHpUtama,
        nama: namaUtama,
        tipeWarga: tipeWarga,
        daftarRumah: daftarRumah
      }
    };
  } catch (err) {
    return { success: false, message: 'Error loginPortalUtama: ' + err.toString() };
  }
}
