/**
 * ============================================================================
 * MANAJEMEN DATABASE WILAYAH INDONESIA LOKAL & SINKRONISASI BERKALA
 * ============================================================================
 */

// 1. FUNGSI PEMBACA CEPAT UNTUK DROPDOWN FORM (Menggantikan fungsi lama di Code.gs)
function getWilayahIndonesia(tingkat, parentId) {
  try {
    const cache = CacheService.getScriptCache();
    const cleanParent = String(parentId || 'ALL').trim();
    const cacheKey = `WIL_DB_${tingkat}_${cleanParent}`;
    const cached = cache.get(cacheKey);
    if (cached) return JSON.parse(cached);

    const idSheetWilayah = getAppConfig().WILAYAH_SHEET_ID;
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
      cache.put(cacheKey, JSON.stringify(hasil), 21600); // Simpan cache 6 jam
    }
    return hasil;
  } catch (e) {
    Logger.log('Error getWilayahIndonesia: ' + e.message);
    return [];
  }
}

// 2. FUNGSI UPDATE DATABASE WILAYAH (Bisa dijalankan manual / Trigger sebulan sekali)
function sinkronisasiMasterWilayahBulanan() {
  const idSheetWilayah = getAppConfig().WILAYAH_SHEET_ID;
  if (!idSheetWilayah) {
    throw new Error("Kunci 'WILAYAH_SHEET_ID' belum diisi di tab Konfigurasi!");
  }

  const ssWil = SpreadsheetApp.openById(idSheetWilayah);
  
  // Alamat lengkap file mentah CSV data wilayah Indonesia (beserta cadangan)
  const baseHost = ['https://', 'raw.', 'githubusercontent', '.com/'].join('');
  const urls = [
    baseHost + 'cahyadsn/wilayah/master/db/wilayah.csv',
    baseHost + 'kodewilayah/permendagri-72-2019/main/dist/base.csv'
  ];


  let csvText = '';
  for (let i = 0; i < urls.length; i++) {
    try {
      Logger.log('Mencoba mengunduh dari: ' + urls[i]);
      const res = UrlFetchApp.fetch(urls[i], { muteHttpExceptions: true });
      if (res.getResponseCode() === 200) {
        const text = res.getContentText();
        if (text && text.length > 10000) {
          csvText = text;
          break;
        }
      }
    } catch (e) {
      Logger.log('Gagal pada URL ke-' + (i + 1) + ': ' + e.message);
    }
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
