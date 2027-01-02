const SHEET_CONFIG = 'Konfigurasi';
const SHEET_LOG = 'LogAktivitas';
const SHEET_ADMIN = 'AdminPaguyuban';
const SHEET_PIN = 'PinWarga';
const SHEET_KK = 'DataKK';
const SHEET_ANGGOTA = 'AnggotaKeluarga';
const SHEET_PENDING_WARGA = 'PendingDataWarga';
const SHEET_SNAPSHOT_WARGA = 'SnapshotWargaBulanan';
const SHEET_BACKUP_KK = 'Backup_DataKK';
const SHEET_BACKUP_ANGGOTA = 'Backup_AnggotaKeluarga';
const SHEET_IPL = 'PembayaranIPL';
const SHEET_RINCIAN_SPLIT_IPL = 'RincianSplitIPL';
const SHEET_SALDO_IPL = 'SaldoRumahIPL';
const SHEET_SNAPSHOT_IPL = 'SnapshotIPLBulanan';
const SHEET_LOG_IPL = 'LogPembayaranIPL';
const SHEET_LAPORAN = 'LaporanWarga';
const SHEET_PINJAM_INV = 'PeminjamanInventaris';

function doGet(e) {
  return HtmlService.createTemplateFromFile('Index')
    .evaluate()
    .setTitle('Portal Layanan Paguyuban Patra Grande')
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

function buatKodeUnikTransaksi_(prefix, dateObjOpt) {
  const dt = dateObjOpt || new Date();
  const tsPart = Utilities.formatDate(dt, "Asia/Jakarta", "yyyyMMddHHmmss");
  const randPart = String(Math.floor(100 + Math.random() * 900));
  return String(prefix || 'TRX').toUpperCase() + '-' + tsPart + '-' + randPart;
}

function getMasterSpreadsheet() {
  const cfg = getAppConfig();
  const id = cfg.MASTER_KONFIG_ID || cfg.MASTER_SKEMA_ID;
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

function cocokRumah_(b1, r1, b2, r2) {
  const blok1 = String(b1 || '').trim().toUpperCase();
  const blok2 = String(b2 || '').trim().toUpperCase();
  const rmh1 = normalisasiNoRumah_(r1);
  const rmh2 = normalisasiNoRumah_(r2);
  if (!blok1 || !blok2 || !rmh1 || !rmh2) return false;
  return blok1 === blok2 && rmh1 === rmh2;
}

function isStatusOwnerOnly_(statusHunian) {
  const s = String(statusHunian || '').toLowerCase().trim();
  if (!s) return false;
  if (s.includes('tidak ditempati') || s.includes('kosong') || s.includes('disewakan') || s.includes('non-domisili') || s.includes('non domisili') || s.includes('tidak tinggal')) {
    return true;
  }
  return s.includes('pemilik rumah') || s === 'pemilik';
}

function sensorNomorIdentitas_(str) {
  const clean = String(str || '').trim();
  if (clean.length <= 8) return clean;
  return clean.slice(0, 4) + '*'.repeat(clean.length - 8) + clean.slice(-4);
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

  let isSuper = false, canIpl = false, canBantuIpl = false, canWarga = false, canBantuWarga = false;
  let canDokumenWarga = false, canInventaris = false, canRekapBalita = false, canRekapLansia = false;
  const bidangSet = new Set();

  roleNames.forEach(rName => {
    const cfg = masterRoles.find(m => m.namaRole.toLowerCase() === rName.toLowerCase());
    if (cfg) {
      if (cfg.isSuper) isSuper = true;
      if (cfg.canIpl) canIpl = true;
      if (cfg.canBantuIpl) canBantuIpl = true;
      if (cfg.canWarga) canWarga = true;
      if (cfg.canBantuWarga) canBantuWarga = true;
      if (cfg.canDokumenWarga) canDokumenWarga = true;
      if (cfg.canInventaris) canInventaris = true;
      if (cfg.canRekapBalita) canRekapBalita = true;
      if (cfg.canRekapLansia) canRekapLansia = true;
      String(cfg.bidangLaporan || '')
        .split(',')
        .map(b => b.trim().toUpperCase())
        .filter(b => b && b !== 'NONE')
        .forEach(b => bidangSet.add(b));
    }
  });

  if (isSuper) {
    canIpl = true; canBantuIpl = true; canWarga = true; canBantuWarga = true;
    canDokumenWarga = true; canInventaris = true; canRekapBalita = true; canRekapLansia = true;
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
    canBantuIpl: canBantuIpl,
    canWarga: canWarga,
    canBantuWarga: canBantuWarga,
    canDokumenWarga: canDokumenWarga,
    canInventaris: canInventaris,
    canRekapBalita: canRekapBalita,
    canRekapLansia: canRekapLansia,
    bidangLaporan: bidangSet.size > 0 ? Array.from(bidangSet).join(', ') : 'NONE'
  };
}

function loginPortalUtama(identitasInput, pinInput) {
  const cleanId = String(identitasInput || '').trim();
  const cleanPin = String(pinInput || '').trim();
  if (!cleanId || !/^\d{6}$/.test(cleanPin)) {
    return { success: false, message: 'Masukkan NIK / Nomor HP dan 6 digit PIN Keamanan!' };
  }
  const pinRecord = getWargaByNikOrHpFromSecurity(cleanId);
  const adminCheck = verifikasiAdmin(cleanId, cleanPin);
  const isWargaValid = Boolean(pinRecord.found && pinRecord.pin === cleanPin);
  const isAdminValid = Boolean(adminCheck.valid);
  if (!isWargaValid && !isAdminValid) {
    if (pinRecord.found) {
      return { success: false, message: 'PIN Keamanan yang Anda masukkan salah!' };
    }
    return { success: false, message: 'NIK / Nomor HP belum terdaftar! Jika Anda warga baru, klik tombol "Daftar Sebagai Warga Baru".' };
  }
  const nikUtama = isWargaValid ? pinRecord.nik : adminCheck.nik;
  const noHpUtama = isWargaValid ? (pinRecord.noHp || (adminCheck.valid ? adminCheck.noHp : '')) : adminCheck.noHp;
  const namaUtama = isWargaValid ? pinRecord.nama : adminCheck.nama;
  const cleanDigitsLogin = cleanId.replace(/\D/g, '');
  const nikUtamaDigits = String(nikUtama || '').replace(/\D/g, '');
  const pinNoKKDigits = String(pinRecord.noKK || '').replace(/\D/g, '');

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
      const noKK = String(kkObj['Nomor_KK'] || '').replace(/\D/g, '');
      const key = b + '-' + r + '-' + noKK;
      if (b && r && !mapRumah[key]) {
        mapRumah[key] = {
          blok: b, noRumah: r, nomorKK: noKK,
          hunian: kkObj['Status_Hunian'] || '',
          nama: kkObj['Nama_Kepala_Keluarga'] || namaUtama,
          statusAjuan: 'Aktif'
        };
      }
    };

    rowsKK.forEach(k => {
      const kkDigits = String(k['Nomor_KK'] || '').replace(/\D/g, '');
      const cocokNikAtauKK = (nikUtamaDigits.length === 16 && kkDigits === nikUtamaDigits) ||
                             (cleanDigitsLogin.length === 16 && kkDigits === cleanDigitsLogin);
      if (cocokNikAtauKK) tambahKeMap(k);
    });

    rowsAng.forEach(a => {
      const nikAngDigits = String(a['NIK'] || '').replace(/\D/g, '');
      const kkAngUtamaDigits = String(a['Nomor_KK_Utama'] || '').replace(/\D/g, '');
      const cocokAng = (nikUtamaDigits.length === 16 && nikAngDigits === nikUtamaDigits) ||
                       (cleanDigitsLogin.length === 16 && nikAngDigits === cleanDigitsLogin);
      if (cocokAng) {
        const bAng = String(a['Blok'] || '').trim().toUpperCase();
        const rAng = normalisasiNoRumah_(a['No_Rumah']);
        const kMatch = rowsKK.find(k =>
          String(k['Nomor_KK'] || '').replace(/\D/g, '') === kkAngUtamaDigits &&
          (!bAng || !rAng || cocokRumah_(k['Blok'], k['No_Rumah'], bAng, rAng))
        ) || (bAng && rAng ? rowsKK.find(k => cocokRumah_(k['Blok'], k['No_Rumah'], bAng, rAng)) : null);
        if (kMatch) tambahKeMap(kMatch);
      }
    });

    daftarRumah = Object.values(mapRumah);

    const sheetPend = ssWarga.getSheetByName(SHEET_PENDING_WARGA);
    if (sheetPend && nikUtamaDigits.length === 16) {
      bacaTabelByHeader(sheetPend)
        .filter(p => String(p['NIK_Pengaju'] || '').replace(/\D/g, '') === nikUtamaDigits && p['Status_Verifikasi'] === 'Menunggu Verifikasi')
        .forEach(p => {
          const b = String(p['Blok'] || '').trim().toUpperCase();
          const r = normalisasiNoRumah_(p['No_Rumah']);
          const sudahAda = daftarRumah.some(x => x.blok === b && x.noRumah === r);
          if (!sudahAda && b && r) {
            daftarRumah.push({
              blok: b, noRumah: r, nomorKK: String(p['Nomor_KK'] || '').replace(/\D/g, ''),
              hunian: 'Pengajuan Baru', nama: p['Nama_Pengaju'] || namaUtama,
              statusAjuan: 'Menunggu Verifikasi'
            });
          }
        });
    }
  } catch (e) {}

  return {
    success: true,
    isWarga: isWargaValid || daftarRumah.length > 0,
    isAdmin: isAdminValid,
    adminData: isAdminValid ? adminCheck : null,
    wargaData: {
      nik: nikUtama,
      noHp: noHpUtama,
      nama: namaUtama,
      tipeWarga: pinRecord.tipeWarga || 'UTAMA',
      daftarRumah: daftarRumah
    }
  };
}
