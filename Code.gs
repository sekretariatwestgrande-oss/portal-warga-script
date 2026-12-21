const SHEET_CONFIG = 'Konfigurasi';
const SHEET_MASTER_BLOK = 'MasterBlok';
const SHEET_MASTER_HUNIAN = 'MasterHunian';
const SHEET_MASTER_LAPORAN = 'MasterLaporan';
const SHEET_MASTER_INV = 'MasterInventaris';
const SHEET_ADMIN = 'AdminPaguyuban';
const SHEET_PIN_WARGA = 'PinWarga';
const SHEET_LOG = 'LogPerubahan';
const SHEET_KK = 'DataKK';
const SHEET_ANGGOTA = 'AnggotaKeluarga';
const SHEET_PENDING_WARGA = 'Pending_UpdateWarga';
const SHEET_IPL = 'DataIPL';
const SHEET_LAPORAN = 'DataLaporan';
const SHEET_PINJAM_INV = 'DataPeminjaman';
const BACKUP_KK = 'Backup_DataKK';
const BACKUP_ANGGOTA = 'Backup_AnggotaKeluarga';

function getPortalSpreadsheet() {
  return SpreadsheetApp.getActiveSpreadsheet();
}

function bacaTabelByHeader(sheet) {
  const data = sheet.getDataRange().getDisplayValues();
  if (data.length < 2) return new Array();
  const headers = data.at(0).map(h => String(h || '').trim());
  const hasil = new Array();
  for (let i = 1; i < data.length; i++) {
    const row = data.at(i);
    const obj = { _rowNum: i + 1 };
    headers.forEach((h, idx) => {
      if (h) obj[h] = String(row.at(idx) || '').replace(/^'/, '').trim();
    });
    hasil.push(obj);
  }
  return hasil;
}

function simpanBarisByHeader(sheet, rowNum, dataObj) {
  const lastCol = sheet.getLastColumn();
  const headers = sheet.getRange(1, 1, 1, lastCol).getValues().at(0).map(h => String(h || '').trim());
  const existing = rowNum > 0 ? sheet.getRange(rowNum, 1, 1, lastCol).getValues().at(0) : new Array(lastCol).fill('');
  const newRow = headers.map((h, idx) => {
    if (h && Object.prototype.hasOwnProperty.call(dataObj, h)) return dataObj[h];
    return existing.at(idx);
  });
  if (rowNum > 0) sheet.getRange(rowNum, 1, 1, lastCol).setValues([newRow]);
  else sheet.appendRow(newRow);
}

function simpanBanyakBarisByHeader(sheet, listDataObj) {
  if (!listDataObj || listDataObj.length === 0) return;
  const lastCol = sheet.getLastColumn();
  const headers = sheet.getRange(1, 1, 1, lastCol).getValues().at(0).map(h => String(h || '').trim());
  const rows = listDataObj.map(obj => headers.map(h => (h && Object.prototype.hasOwnProperty.call(obj, h)) ? obj[h] : ''));
  sheet.getRange(sheet.getLastRow() + 1, 1, rows.length, lastCol).setValues(rows);
}

function getAppConfig() {
  const ssPortal = getPortalSpreadsheet();
  let sheetCfg = ssPortal.getSheetByName(SHEET_CONFIG);
  if (!sheetCfg) {
    sheetCfg = ssPortal.insertSheet(SHEET_CONFIG);
    sheetCfg.appendRow(['Kunci_Konfigurasi', 'Nilai_ID', 'Keterangan']);
    sheetCfg.getRange(1, 1, 1, 3).setFontWeight('bold');
    sheetCfg.appendRow(['LOGO_FORM_ID', 'ISI_ID_FILE_LOGO_FORM', 'ID File Gambar Logo di Header Form']);
    sheetCfg.appendRow(['ICON_APP_URL', 'ISI_URL_DIRECT_LINK_PNG', 'Direct Link PNG untuk Icon Tab Browser']);
    sheetCfg.appendRow(['WARGA_SHEET_ID', 'ISI_ID_SPREADSHEET_WARGA', 'ID File Spreadsheet DataKK & Anggota']);
    sheetCfg.appendRow(['WARGA_FOLDER_ID', 'ISI_ID_FOLDER_ARSIP_KK_KTP', 'ID Folder Google Drive Scan KK & KTP']);
    sheetCfg.appendRow(['IPL_SHEET_ID', 'ISI_ID_SPREADSHEET_IPL', 'ID File Spreadsheet Pembayaran IPL']);
    sheetCfg.appendRow(['IPL_FOLDER_ID', 'ISI_ID_FOLDER_BUKTI_IPL', 'ID Folder Google Drive Bukti Transfer IPL']);
    sheetCfg.appendRow(['LAPORAN_SHEET_ID', 'ISI_ID_SPREADSHEET_LAPORAN', 'ID File Spreadsheet Laporan & Peminjaman']);
    sheetCfg.appendRow(['LAPORAN_FOLDER_ID', 'ISI_ID_FOLDER_FOTO_LAPORAN', 'ID Folder Google Drive Foto Laporan Warga']);
    sheetCfg.appendRow(['SHOW_TAB_WARGA', 'YA', 'Tampilkan tab Data Warga / KK (YA/TIDAK)']);
    sheetCfg.appendRow(['SHOW_TAB_IPL', 'YA', 'Tampilkan tab Bayar IPL (YA/TIDAK)']);
    sheetCfg.appendRow(['SHOW_TAB_LAPORAN', 'YA', 'Tampilkan tab Laporan Warga (YA/TIDAK)']);
    sheetCfg.appendRow(['SHOW_TAB_INVENTARIS', 'YA', 'Tampilkan tab Pinjam Inventaris (YA/TIDAK)']);
    sheetCfg.appendRow(['SHOW_TAB_UBAH_PIN', 'YA', 'Tampilkan tab Ubah PIN (YA/TIDAK)']);
    sheetCfg.appendRow(['SHOW_TAB_ADMIN', 'YA', 'Tampilkan tab Dashboard Pengurus (YA/TIDAK)']);
  }
  const rows = bacaTabelByHeader(sheetCfg);
  const cfg = {};
  rows.forEach(r => { if (r['Kunci_Konfigurasi']) cfg[r['Kunci_Konfigurasi']] = r['Nilai_ID'] || ''; });
  return cfg;
}

function getPortalInitConfig() {
  const cfg = getAppConfig();
  const isShow = (key, defVal) => {
    const v = String(cfg[key] || '').trim().toUpperCase();
    if (!v) return defVal;
    return v === 'YA' || v === 'TRUE' || v === '1';
  };
  return {
    tabs: {
      form: isShow('SHOW_TAB_WARGA', true),
      ipl: isShow('SHOW_TAB_IPL', true),
      lap: isShow('SHOW_TAB_LAPORAN', true),
      inv: isShow('SHOW_TAB_INVENTARIS', true),
      pin: isShow('SHOW_TAB_UBAH_PIN', true),
      dash: isShow('SHOW_TAB_ADMIN', true)
    }
  };
}

function loginPortalUtama(identitasInput, pinInput) {
  const cleanPIN = String(pinInput || '').trim();
  if (!/^\d{6}$/.test(cleanPIN)) return { success: false, message: 'PIN wajib 6 digit angka.' };

  const adminCheck = verifikasiAdmin(identitasInput, cleanPIN);
  const idParsed = klasifikasiIdentitasLogin(identitasInput);
  if (!idParsed.valid) return { success: false, message: 'Format NIK (16 digit) atau No. HP (08...) tidak valid.' };

  const rowsPin = bacaTabelByHeader(getOrCreatePinWargaSheet());
  const ssWarga = getWargaSpreadsheet();
  const rowsKK = bacaTabelByHeader(ssWarga.getSheetByName(SHEET_KK));
  const rowsAng = bacaTabelByHeader(ssWarga.getSheetByName(SHEET_ANGGOTA));

  // Jika login pakai HP, cari juga NIK terkait dari AnggotaKeluarga / DataKK sebagai cadangan
  const nikDariHpCadangan = new Set();
  if (idParsed.tipe === 'HP') {
    rowsAng.forEach(a => {
      if (normalisasiNoHP(a['No_HP_Anggota']) === idParsed.nilai && a['NIK']) {
        nikDariHpCadangan.add(a['NIK']);
      }
    });
    rowsKK.forEach(k => {
      if (normalisasiNoHP(k['No_HP']) === idParsed.nilai && k['Nomor_KK']) {
        const angKepala = rowsAng.find(a => a['Nomor_KK_Utama'] === k['Nomor_KK']);
        if (angKepala && angKepala['NIK']) nikDariHpCadangan.add(angKepala['NIK']);
        nikDariHpCadangan.add(k['Nomor_KK']);
      }
    });
  }

  const matchedWargaRows = [];
  rowsPin.forEach(r => {
    const dbNik = r['NIK'] || '';
    const dbHp = normalisasiNoHP(r['No_HP']);
    let dbPin = r['PIN_Akses'] || '';
    if (/^\d{1,5}$/.test(dbPin)) dbPin = dbPin.padStart(6, '0');

    const cocok = (idParsed.tipe === 'NIK' && dbNik === idParsed.nilai) ||
                  (idParsed.tipe === 'HP' && (dbHp === idParsed.nilai || nikDariHpCadangan.has(dbNik)));
    if (cocok && dbPin === cleanPIN) {
      matchedWargaRows.push({
        nik: dbNik, noHp: dbHp || (idParsed.tipe === 'HP' ? idParsed.nilai : ''),
        noKK: r['Nomor_KK'] || '', nama: r['Nama_Warga'] || 'Warga',
        blok: r['Blok'] || '', noRumah: r['No_Rumah'] ? String(r['No_Rumah']).padStart(2, '0') : ''
      });
    }
  });

  if (!adminCheck.valid && matchedWargaRows.length === 0) {
    return { success: false, message: 'NIK / No. HP tidak terdaftar atau PIN salah!' };
  }

  const daftarRumah = [];
  let nikUtamaWarga = matchedWargaRows.length > 0 ? matchedWargaRows[0].nik : (adminCheck.nik || '');
  let namaUtamaWarga = matchedWargaRows.length > 0 ? matchedWargaRows[0].nama : (adminCheck.nama || '');
  let hpUtamaWarga = matchedWargaRows.length > 0 ? matchedWargaRows[0].noHp : (adminCheck.noHp || '');

  if (matchedWargaRows.length > 0) {
    const kunciSet = new Set();
    const tambahUnit = (blok, noRmh, noKK, hunian) => {
      if (!blok || !noRmh) return;
      const noPad = String(noRmh).padStart(2, '0');
      const key = `${blok.toUpperCase()}_${noPad}`;
      if (!kunciSet.has(key)) {
        kunciSet.add(key);
        daftarRumah.push({ blok: blok, noRumah: noPad, noKK: noKK || '', hunian: hunian || '' });
      }
    };

    matchedWargaRows.forEach(m => {
      if (m.blok && m.noRumah) {
        const kkInfo = rowsKK.find(k => k['Blok'] === m.blok && String(k['No_Rumah']).padStart(2, '0') === m.noRumah);
        tambahUnit(m.blok, m.noRumah, m.noKK, kkInfo ? kkInfo['Status_Hunian'] : '');
      }
    });

    rowsAng.filter(a => a['NIK'] === nikUtamaWarga).forEach(a => {
      const noPad = String(a['No_Rumah'] || '').padStart(2, '0');
      const kkInfo = rowsKK.find(k => k['Blok'] === a['Blok'] && String(k['No_Rumah']).padStart(2, '0') === noPad);
      tambahUnit(a['Blok'], noPad, a['Nomor_KK_Utama'], kkInfo ? kkInfo['Status_Hunian'] : '');
    });

    rowsKK.filter(k => k['Nomor_KK'] === nikUtamaWarga).forEach(k => {
      tambahUnit(k['Blok'], k['No_Rumah'], k['Nomor_KK'], k['Status_Hunian']);
    });
  }

  return {
    success: true,
    isAdmin: adminCheck.valid,
    adminData: adminCheck.valid ? adminCheck : null,
    isWarga: matchedWargaRows.length > 0,
    wargaData: {
      nik: nikUtamaWarga, noHp: hpUtamaWarga, nama: namaUtamaWarga, pin: cleanPIN, daftarRumah: daftarRumah
    }
  };
}

function doGet() {
  const cfg = getAppConfig();
  const iconUrl = cfg.ICON_APP_URL || '';
  const template = HtmlService.createTemplateFromFile('Index')
    .evaluate().setTitle('PAGUYUBAN PATRA GRANDE - Portal Warga')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
  if (iconUrl && iconUrl.startsWith('http')) template.setFaviconUrl(iconUrl);
  return template;
}

function include(filename) { return HtmlService.createHtmlOutputFromFile(filename).getContent(); }

function getLogoBase64() {
  try {
    const logoId = getAppConfig().LOGO_FORM_ID || '';
    if (!logoId || logoId.startsWith('ISI_ID_')) return '';
    const blob = DriveApp.getFileById(logoId).getBlob();
    return 'data:' + blob.getContentType() + ';base64,' + Utilities.base64Encode(blob.getBytes());
  } catch (e) { return ''; }
}

function getWargaSpreadsheet() { return SpreadsheetApp.openById(getAppConfig().WARGA_SHEET_ID); }

function getMasterBlokData() {
  const ssPortal = getPortalSpreadsheet();
  let sheetBlok = ssPortal.getSheetByName(SHEET_MASTER_BLOK);
  if (!sheetBlok) {
    sheetBlok = ssPortal.insertSheet(SHEET_MASTER_BLOK);
    sheetBlok.appendRow(['Blok', 'No_Min', 'No_Max']);
    sheetBlok.getRange(1, 1, 1, 3).setFontWeight('bold');
    const def = [['M1', 1, 36], ['M3', 1, 36], ['M4', 1, 36], ['M5', 1, 36], ['M6', 1, 36], ['M7', 1, 36], ['GA2', 1, 36], ['L1', 1, 36]];
    sheetBlok.getRange(2, 1, def.length, 3).setValues(def);
  }
  return bacaTabelByHeader(sheetBlok).filter(r => r['Blok']).map(r => ({
    blok: r['Blok'], min: Number(r['No_Min']) || 1, max: Number(r['No_Max']) || 36
  }));
}

function getMasterHunianData() {
  const ssPortal = getPortalSpreadsheet();
  let sheetHunian = ssPortal.getSheetByName(SHEET_MASTER_HUNIAN);
  if (!sheetHunian) {
    sheetHunian = ssPortal.insertSheet(SHEET_MASTER_HUNIAN);
    sheetHunian.appendRow(['Status_Hunian', 'Mode_Pemilik_Non_Domisili']);
    sheetHunian.getRange(1, 1, 1, 2).setFontWeight('bold');
    const def = [
      ['Rumah Sendiri', 'TIDAK'], ['Kontrak / Sewa', 'TIDAK'], ['Kos', 'TIDAK'],
      ['Menumpang / Keluarga', 'TIDAK'], ['Pemilik Rumah (belum ditempati)', 'YA'], ['Pemilik Rumah (disewakan)', 'YA']
    ];
    sheetHunian.getRange(2, 1, def.length, 2).setValues(def);
  }
  return bacaTabelByHeader(sheetHunian).filter(r => r['Status_Hunian']).map(r => {
    const nama = r['Status_Hunian'];
    const flagYa = String(r['Mode_Pemilik_Non_Domisili'] || '').toUpperCase() === 'YA';
    return { nama: nama, isOwnerOnly: (flagYa || nama.toLowerCase().startsWith('pemilik rumah')) };
  });
}

function getMasterLaporanData() {
  const ssPortal = getPortalSpreadsheet();
  let sheetCfgLap = ssPortal.getSheetByName(SHEET_MASTER_LAPORAN);
  if (!sheetCfgLap) {
    sheetCfgLap = ssPortal.insertSheet(SHEET_MASTER_LAPORAN);
    sheetCfgLap.appendRow(['Jenis_Laporan', 'Role_Penanggung_Jawab']);
    sheetCfgLap.getRange(1, 1, 1, 2).setFontWeight('bold');
    const def = [
      ['Keamanan', 'Keamanan, Super Admin'], ['Kebersihan', 'Sarana, Super Admin'],
      ['Sarana & Prasarana', 'Sarana, Super Admin'], ['Penerangan Jalan / Listrik', 'Sarana, Super Admin'], ['Lainnya', 'Sarana, Super Admin']
    ];
    sheetCfgLap.getRange(2, 1, def.length, 2).setValues(def);
  }
  return bacaTabelByHeader(sheetCfgLap).filter(r => r['Jenis_Laporan']).map(r => ({
    jenis: r['Jenis_Laporan'],
    allowedRoles: String(r['Role_Penanggung_Jawab'] || 'Super Admin').split(',').map(x => x.trim()).filter(Boolean)
  }));
}

function normalisasiNoHP(hpRaw) {
  let clean = String(hpRaw || '').replace(/^'/, '').replace(/\D/g, '').trim();
  if (clean.startsWith('62')) clean = '0' + clean.slice(2);
  else if (clean.startsWith('8') && clean.length >= 9 && clean.length <= 13) clean = '0' + clean;
  return clean;
}

function klasifikasiIdentitasLogin(inputRaw) {
  const clean = normalisasiNoHP(inputRaw);
  if (/^\d{16}$/.test(clean)) return { valid: true, tipe: 'NIK', nilai: clean };
  if (/^0\d{9,12}$/.test(clean)) return { valid: true, tipe: 'HP', nilai: clean };
  return { valid: false, tipe: '', nilai: '' };
}

function getOrCreateAdminSheet() {
  const ssPortal = getPortalSpreadsheet();
  let sheetAdmin = ssPortal.getSheetByName(SHEET_ADMIN);
  if (!sheetAdmin) {
    sheetAdmin = ssPortal.insertSheet(SHEET_ADMIN);
    sheetAdmin.appendRow(['NIK_Admin', 'No_HP_Admin', 'Nama_Pengurus', 'Jabatan', 'PIN_Admin', 'Role']);
    sheetAdmin.getRange(1, 1, 1, 6).setFontWeight('bold');
    sheetAdmin.appendRow(["'3525000000000001", "'081200000001", 'Admin Utama', 'Ketua Paguyuban', "'998877", 'Super Admin']);
  }
  return sheetAdmin;
}

function getOrCreatePinWargaSheet() {
  const ssPortal = getPortalSpreadsheet();
  let sheetPin = ssPortal.getSheetByName(SHEET_PIN_WARGA);
  if (!sheetPin) {
    sheetPin = ssPortal.insertSheet(SHEET_PIN_WARGA);
    sheetPin.appendRow(['NIK', 'No_HP', 'Nomor_KK', 'Nama_Warga', 'PIN_Akses', 'Terakhir_Diubah', 'Blok', 'No_Rumah']);
    sheetPin.getRange(1, 1, 1, 8).setFontWeight('bold');
  }
  return sheetPin;
}

function getOrCreateLogSheet() {
  const ssPortal = getPortalSpreadsheet();
  let sheetLog = ssPortal.getSheetByName(SHEET_LOG);
  if (!sheetLog) {
    sheetLog = ssPortal.insertSheet(SHEET_LOG);
    sheetLog.appendRow(['Waktu_Aksi', 'NIK_Pelaku', 'Nama_Pelaku', 'Peran_Pelaku', 'Jenis_Aksi', 'Nomor_KK_Terdampak', 'Keterangan_Detail']);
    sheetLog.getRange(1, 1, 1, 7).setFontWeight('bold');
  }
  return sheetLog;
}

function catatLogPerubahan(nikPelaku, namaPelaku, peranPelaku, jenisAksi, nomorKK, keterangan) {
  try {
    const waktu = Utilities.formatDate(new Date(), "Asia/Jakarta", "dd/MM/yyyy HH:mm:ss");
    simpanBarisByHeader(getOrCreateLogSheet(), -1, {
      Waktu_Aksi: waktu, NIK_Pelaku: "'" + String(nikPelaku || '-').trim(), Nama_Pelaku: namaPelaku || '-',
      Peran_Pelaku: peranPelaku || 'Warga', Jenis_Aksi: jenisAksi,
      Nomor_KK_Terdampak: nomorKK ? "'" + String(nomorKK).trim() : '-', Keterangan_Detail: keterangan || '-'
    });
  } catch (e) {}
}

function verifikasiAdmin(identitasAdmin, pinAdmin) {
  const idParsed = klasifikasiIdentitasLogin(identitasAdmin);
  const cleanPin = String(pinAdmin || '').replace(/^'/, '').trim();
  if (!idParsed.valid || !/^\d{6}$/.test(cleanPin)) return { valid: false };

  const rows = bacaTabelByHeader(getOrCreateAdminSheet());
  for (const r of rows) {
    const dbNik = r['NIK_Admin'] || '';
    const dbHp = normalisasiNoHP(r['No_HP_Admin']);
    let dbPin = r['PIN_Admin'] || '';
    if (/^\d{1,5}$/.test(dbPin)) dbPin = dbPin.padStart(6, '0');
    const dbRole = r['Role'] || 'Kependudukan';

    const cocok = (idParsed.tipe === 'NIK' && dbNik === idParsed.nilai) || (idParsed.tipe === 'HP' && dbHp === idParsed.nilai);
    if (cocok && dbPin === cleanPin) {
      const isSuper = (dbRole === 'Super Admin');
      return {
        valid: true, nik: dbNik, noHp: dbHp, nama: r['Nama_Pengurus'], jabatan: r['Jabatan'], role: dbRole,
        isSuper: isSuper, canIpl: (isSuper || dbRole === 'Bendahara'),
        canWarga: (isSuper || dbRole === 'Kependudukan'), canInventaris: (isSuper || dbRole === 'Inventaris')
      };
    }
  }
  return { valid: false };
}

function uploadBase64File(folder, base64String, originalName, customPrefix) {
  const contentType = base64String.substring(5, base64String.indexOf(';'));
  const decoded = Utilities.base64Decode(base64String.substring(base64String.indexOf(',') + 1));
  const ext = originalName.split('.').pop();
  return folder.createFile(Utilities.newBlob(decoded, contentType, `${customPrefix}.${ext}`)).getUrl();
}

function getDashboardData(identitasAdmin, adminPin) {
  const adminCheck = verifikasiAdmin(identitasAdmin, adminPin);
  if (!adminCheck.valid) return { success: false, message: 'NIK / No. HP Pengurus atau PIN tidak valid!' };

  const mapRoleLap = {};
  getMasterLaporanData().forEach(m => { mapRoleLap[m.jenis.toLowerCase()] = m.allowedRoles; });

  const ssWarga = getWargaSpreadsheet();
  const rowsKK = bacaTabelByHeader(ssWarga.getSheetByName(SHEET_KK));
  const rowsAng = bacaTabelByHeader(ssWarga.getSheetByName(SHEET_ANGGOTA));
  const rowsPin = bacaTabelByHeader(getOrCreatePinWargaSheet());

  const pinMap = {};
  rowsPin.forEach(p => {
    if (p['Nomor_KK']) {
      const kunciRumah = `${p['Nomor_KK']}_${p['Blok'] || ''}_${String(p['No_Rumah'] || '').replace(/^0+/, '')}`;
      pinMap[kunciRumah] = true;
      pinMap[p['Nomor_KK']] = true;
    }
  });

  const listKK = rowsKK.map(k => {
    const kunciRumah = `${k['Nomor_KK']}_${k['Blok'] || ''}_${String(k['No_Rumah'] || '').replace(/^0+/, '')}`;
    return {
      blok: k['Blok'] || '', noRumah: k['No_Rumah'] || '', noKK: k['Nomor_KK'] || '',
      nama: k['Nama_Kepala_Keluarga'] || '', hunian: k['Status_Hunian'] || '',
      ktp: k['Status_KTP'] || '-', jml: k['Jumlah_Anggota'] || '0',
      hp: k['No_HP'] || '', linkKK: k['Link_File_KK'] || '',
      pin: (pinMap[kunciRumah] || pinMap[k['Nomor_KK']]) ? '••••••' : '-'
    };
  });

  const listPendingWarga = [];
  try {
    const sheetPend = ssWarga.getSheetByName(SHEET_PENDING_WARGA);
    if (sheetPend) {
      const rowsPend = bacaTabelByHeader(sheetPend);
      for (let p = rowsPend.length - 1; p >= 0; p--) {
        const r = rowsPend[p];
        if ((r['Status_Verifikasi'] || '') === 'Menunggu Verifikasi') {
          listPendingWarga.push({
            idPengajuan: r['ID_Pengajuan'], waktu: r['Timestamp'],
            nikPengaju: r['NIK_Pengaju'], namaPengaju: r['Nama_Pengaju'],
            noKK: r['Nomor_KK'], blok: r['Blok'], noRumah: r['No_Rumah'],
            ringkasan: r['Ringkasan_Perubahan'] || '-'
          });
        }
      }
    }
  } catch (e) {}

  let laki = 0, perempuan = 0, lansia = 0, anak = 0;
  const now = new Date();
  rowsAng.forEach(a => {
    if (a['Jenis_Kelamin'] === 'Laki-laki') laki++; else perempuan++;
    const rawTgl = a['Tanggal_Lahir'] || '';
    if (rawTgl.includes('/')) {
      const parts = rawTgl.split('/');
      if (parts.length === 3) {
        const tgl = new Date(Number(parts.at(2)), Number(parts.at(1)) - 1, Number(parts.at(0)));
        if (!isNaN(tgl)) {
          const usia = (now - tgl) / (1000 * 60 * 60 * 24 * 365.25);
          if (usia >= 60) lansia++; if (usia < 17) anak++;
        }
      }
    }
  });

  const listIPL = new Array();
  let iplPending = 0, iplValid = 0;
  try {
    const rowsIpl = bacaTabelByHeader(getOrCreateIplSheet());
    for (let m = rowsIpl.length - 1; m >= 0; m--) {
      const r = rowsIpl.at(m);
      const st = r['Status_Verifikasi'] || 'Menunggu Verifikasi';
      if (st === 'Menunggu Verifikasi') iplPending++; else if (st === 'Terverifikasi') iplValid++;
      listIPL.push({
        idTrx: r['ID_Transaksi'], blok: r['Blok'], noRumah: r['No_Rumah'], nama: r['Nama_Pengirim'],
        noWa: r['No_WA'], tglTransfer: r['Tgl_Transfer'], jamTransfer: r['Jam_Transfer'],
        periode: r['Periode_IPL'] || '-', metode: r['Metode_Bayar'], nominal: r['Nominal_Transfer'] || '0',
        keterangan: r['Keterangan'] || '-', linkBukti: r['Link_Bukti'], status: st, verifikator: r['Verifikator'] || '-'
      });
    }
  } catch (e) {}

  const listLaporan = new Array();
  let lapBaru = 0, lapProses = 0, lapSelesai = 0;
  try {
    const rowsLap = bacaTabelByHeader(getOrCreateLaporanSheet());
    for (let n = rowsLap.length - 1; n >= 0; n--) {
      const r = rowsLap.at(n);
      const kat = r['Kategori'] || '';
      const st = r['Status_Tindak_Lanjut'] || 'Menunggu Tindak Lanjut';
      if (st === 'Menunggu Tindak Lanjut') lapBaru++; else if (st === 'Sedang Ditindaklanjuti') lapProses++; else if (st === 'Selesai') lapSelesai++;
      const allowedRoles = mapRoleLap[kat.toLowerCase()] || ['Super Admin'];
      listLaporan.push({
        idLap: r['ID_Laporan'], waktu: r['Timestamp'], blok: r['Blok'], noRumah: r['No_Rumah'],
        nama: r['Nama_Pelapor'], kategori: kat, isi: r['Isi_Laporan'], linkFoto: r['Link_Foto'],
        status: st, hasil: r['Hasil_Tindak_Lanjut'] || '-', petugas: r['Petugas_Penanggung_Jawab'] || '-',
        canAct: (adminCheck.isSuper || allowedRoles.includes(adminCheck.role)), penanggungJawab: allowedRoles.join(', ')
      });
    }
  } catch (e) {}

  const listInventaris = new Array();
  let invPending = 0, invAktif = 0;
  try {
    const rowsInv = bacaTabelByHeader(getOrCreatePeminjamanSheet());
    for (let v = rowsInv.length - 1; v >= 0; v--) {
      const r = rowsInv.at(v);
      const stInv = r['Status_Pinjam'] || 'Menunggu Persetujuan';
      if (stInv === 'Menunggu Persetujuan') invPending++; else if (stInv === 'Disetujui / Dipinjam') invAktif++;
      listInventaris.push({
        idPinjam: r['ID_Pinjam'], waktu: r['Timestamp'], blok: r['Blok'], noRumah: r['No_Rumah'],
        nama: r['Nama_Peminjam'], barang: r['Barang_Dipinjam'], jumlah: r['Jumlah'] || '0',
        tglMulai: r['Tgl_Mulai'], tglSelesai: r['Tgl_Selesai'], keperluan: r['Keperluan'] || '-',
        status: stInv, petugas: r['Petugas_Verifikasi'] || '-', catatan: r['Catatan_Petugas'] || '-'
      });
    }
  } catch (e) {}

  const listAdmin = bacaTabelByHeader(getOrCreateAdminSheet())
    .filter(a => adminCheck.isSuper || a['NIK_Admin'] === adminCheck.nik)
    .map(a => ({
      nik: a['NIK_Admin'], noHp: normalisasiNoHP(a['No_HP_Admin']), nama: a['Nama_Pengurus'],
      jabatan: a['Jabatan'], pin: '••••••', role: a['Role'] || 'Kependudukan'
    }));

  return {
    success: true,
    currentUser: {
      nik: adminCheck.nik, noHp: adminCheck.noHp, nama: adminCheck.nama, jabatan: adminCheck.jabatan, role: adminCheck.role,
      isSuper: adminCheck.isSuper, canIpl: adminCheck.canIpl, canWarga: adminCheck.canWarga, canInventaris: adminCheck.canInventaris
    },
    stats: {
      totalKK: rowsKK.length, totalJiwa: rowsAng.length, laki, perempuan, lansia, anak,
      iplPending, iplValid, lapBaru, lapProses, lapSelesai, invPending, invAktif
    },
    listKK, listPendingWarga, listIPL, listLaporan, listInventaris, listAdmin
  };
}

function simpanDataAdmin(authNik, authPin, targetData) {
  const auth = verifikasiAdmin(authNik, authPin);
  if (!auth.valid) return { success: false, message: 'Sesi admin tidak valid! Akses ditolak.' };
  const cleanTargetNik = String(targetData.nik || '').trim();
  const cleanTargetHp = normalisasiNoHP(targetData.noHp);
  const inputPin = String(targetData.pin || '').trim();
  const cleanNama = String(targetData.nama || '').trim();
  const cleanJabatan = String(targetData.jabatan || '').trim();
  let targetRole = String(targetData.role || 'Kependudukan').trim();

  if (!/^\d{16}$/.test(cleanTargetNik)) return { success: false, message: 'NIK Admin harus 16 digit angka.' };
  if (!/^0\d{9,12}$/.test(cleanTargetHp)) return { success: false, message: 'No. HP Admin harus 10–13 digit angka (awalan 08).' };
  if (!cleanNama || !cleanJabatan) return { success: false, message: 'Nama Pengurus dan Jabatan wajib diisi.' };
  if (!auth.isSuper) {
    if (cleanTargetNik !== auth.nik) return { success: false, message: 'Anda hanya dapat mengubah profil & PIN pribadi.' };
    targetRole = auth.role;
  }

  const sheetAdmin = getOrCreateAdminSheet();
  const rows = bacaTabelByHeader(sheetAdmin);
  let foundRow = -1, superCount = 0, oldRole = '', oldPin = '';
  rows.forEach(r => {
    if (r['Role'] === 'Super Admin') superCount++;
    if (r['NIK_Admin'] === cleanTargetNik) {
      foundRow = r._rowNum; oldRole = r['Role'];
      oldPin = r['PIN_Admin']; if (/^\d{1,5}$/.test(oldPin)) oldPin = oldPin.padStart(6, '0');
    }
  });
  if (!auth.isSuper && foundRow === -1) return { success: false, message: 'Hanya Super Admin yang dapat menambah pengurus.' };
  if (foundRow > 0 && oldRole === 'Super Admin' && targetRole !== 'Super Admin' && superCount <= 1) return { success: false, message: 'Sistem wajib memiliki minimal 1 Super Admin.' };

  let finalPin = (foundRow > 0 && inputPin === '••••••') ? oldPin : inputPin;
  if (!/^\d{6}$/.test(finalPin)) return { success: false, message: 'PIN Admin harus 6 digit angka.' };

  simpanBarisByHeader(sheetAdmin, foundRow, {
    NIK_Admin: "'" + cleanTargetNik, No_HP_Admin: "'" + cleanTargetHp,
    Nama_Pengurus: cleanNama, Jabatan: cleanJabatan, PIN_Admin: "'" + finalPin, Role: targetRole
  });
  return { success: true, message: foundRow > 0 ? `Data pengurus ${cleanNama} diperbarui!` : `Pengurus baru (${cleanNama}) ditambahkan!` };
}

function hapusDataAdmin(authNik, authPin, targetNik) {
  const auth = verifikasiAdmin(authNik, authPin);
  if (!auth.valid || !auth.isSuper) return { success: false, message: 'Hanya Super Admin yang dapat menghapus akun pengurus.' };
  const sheetAdmin = getOrCreateAdminSheet();
  const rows = bacaTabelByHeader(sheetAdmin);
  let targetRow = -1, targetRole = '', superCount = 0;
  rows.forEach(r => {
    if (r['Role'] === 'Super Admin') superCount++;
    if (r['NIK_Admin'] === String(targetNik || '').trim()) { targetRow = r._rowNum; targetRole = r['Role']; }
  });
  if (targetRow === -1) return { success: false, message: 'NIK pengurus tidak ditemukan.' };
  if (targetRole === 'Super Admin' && superCount <= 1) return { success: false, message: 'Sistem wajib menyisakan minimal 1 Super Admin.' };
  sheetAdmin.deleteRow(targetRow);
  return { success: true, message: 'Akses pengurus berhasil dihapus!' };
}
