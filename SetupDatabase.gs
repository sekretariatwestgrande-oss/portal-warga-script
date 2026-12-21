/**
 * ============================================================================
 * MANAJEMEN SKEMA DATABASE DINAMIS (PORTAL WARGA PATRA GRANDE)
 * ============================================================================
 */

// 1. FUNGSI UTAMA: Menerapkan struktur dari Master_Skema_Database ke proyek aktif (Tes/Live)
function sinkronisasiStrukturDatabase() {
  const ssAktif = SpreadsheetApp.getActiveSpreadsheet();
  const mapKonfig = ambilPetaKonfigurasi_(ssAktif);

  const idMasterSkema = ekstrakId_(mapKonfig["MASTER_SKEMA_ID"]);
  if (!idMasterSkema) {
    throw new Error("Kunci 'MASTER_SKEMA_ID' belum ditemukan atau kosong di tab Konfigurasi!");
  }

  const ssSkema = SpreadsheetApp.openById(idMasterSkema);
  const sheetSkema = ssSkema.getSheetByName("Skema");
  if (!sheetSkema) {
    throw new Error("Tab 'Skema' tidak ditemukan di dalam file Master_Skema_Database!");
  }

  const dataSkema = sheetSkema.getDataRange().getValues();
  const petaSkema = {};

  for (let i = 1; i < dataSkema.length; i++) {
    const kunciDb = String(dataSkema[i][0]).trim();
    const namaTab = String(dataSkema[i][1]).trim();
    const urutan = Number(dataSkema[i][2]);
    const namaKolom = String(dataSkema[i][3]).trim();
    const tipeData = String(dataSkema[i][4]).trim().toUpperCase();
    const keterangan = String(dataSkema[i][5]).trim();

    if (!kunciDb || !namaTab || !namaKolom) continue;

    if (!petaSkema[kunciDb]) petaSkema[kunciDb] = {};
    if (!petaSkema[kunciDb][namaTab]) petaSkema[kunciDb][namaTab] = [];

    petaSkema[kunciDb][namaTab].push({
      urutan: urutan || 999,
      nama: namaKolom,
      tipe: tipeData || "TEXT",
      ket: keterangan
    });
  }

  for (const [kunciDb, daftarTab] of Object.entries(petaSkema)) {
    let ssTarget;
    if (kunciDb === "AKTIF") {
      ssTarget = ssAktif;
    } else {
      const idTarget = ekstrakId_(mapKonfig[kunciDb]);
      if (!idTarget) {
        Logger.log("Dilewati: Kunci '" + kunciDb + "' tidak ada di tab Konfigurasi.");
        continue;
      }
      ssTarget = SpreadsheetApp.openById(idTarget);
    }

    for (const [namaTab, daftarKolom] of Object.entries(daftarTab)) {
      daftarKolom.sort((a, b) => a.urutan - b.urutan);

      let sheet = ssTarget.getSheetByName(namaTab);
      if (!sheet) {
        sheet = ssTarget.insertSheet(namaTab);
        Logger.log("[TAB BARU] " + kunciDb + " -> " + namaTab);
      }

      const lastCol = sheet.getLastColumn();
      const headerSaatIni = lastCol > 0
        ? sheet.getRange(1, 1, 1, lastCol).getValues()[0].map(h => String(h).trim())
        : [];

      daftarKolom.forEach((kolom, idx) => {
        let posisiKolom = headerSaatIni.indexOf(kolom.nama) + 1;

        if (posisiKolom === 0) {
          const targetPosisi = idx + 1;
          if (targetPosisi <= sheet.getLastColumn()) {
            sheet.insertColumnBefore(targetPosisi);
            posisiKolom = targetPosisi;
            headerSaatIni.splice(targetPosisi - 1, 0, kolom.nama);
          } else {
            posisiKolom = sheet.getLastColumn() + 1;
            headerSaatIni.push(kolom.nama);
          }

          const cellHeader = sheet.getRange(1, posisiKolom);
          cellHeader.setValue(kolom.nama).setFontWeight("bold").setBackground("#f3f4f6");
          if (kolom.ket) cellHeader.setNote(kolom.ket);
          Logger.log("[KOLOM BARU] " + namaTab + " -> " + kolom.nama + " (Kolom " + posisiKolom + ")");
        } else if (kolom.ket) {
          sheet.getRange(1, posisiKolom).setNote(kolom.ket);
        }

        terapkanFormatTipe_(sheet, posisiKolom, kolom.tipe);
      });
    }
  }

  Logger.log("=== SINKRONISASI STRUKTUR DATABASE SELESAI ===");
}

// 2. FUNGSI PEMBANTU SEKALI PAKAI: Menyedot struktur database saat ini ke Master_Skema_Database
function eksporStrukturSaatIniKeMasterSkema() {
  Logger.log("1. Membaca tab Konfigurasi...");
  const ssAktif = SpreadsheetApp.getActiveSpreadsheet();
  const mapKonfig = ambilPetaKonfigurasi_(ssAktif);

  const daftarKunci = ["MASTER_SKEMA_ID", "WARGA_SHEET_ID", "IPL_SHEET_ID", "LAPORAN_SHEET_ID"];
  const idBersih = {};

  daftarKunci.forEach(kunci => {
    const nilaiAsli = mapKonfig[kunci];
    const id = ekstrakId_(nilaiAsli);
    Logger.log("   - " + kunci + " => " + (id || "KOSONG!"));
    if (!id) throw new Error("Kunci '" + kunci + "' kosong atau belum ada di tab Konfigurasi!");
    idBersih[kunci] = id;
  });

  Logger.log("2. Membuka file Master_Skema_Database...");
  const ssSkema = SpreadsheetApp.openById(idBersih["MASTER_SKEMA_ID"]);
  let sheetSkema = ssSkema.getSheetByName("Skema");
  if (!sheetSkema) sheetSkema = ssSkema.insertSheet("Skema");

  Logger.log("3. Membuka 3 file database eksternal...");
  const sumberDb = [
    { kunci: "AKTIF", ss: ssAktif },
    { kunci: "WARGA_SHEET_ID", ss: SpreadsheetApp.openById(idBersih["WARGA_SHEET_ID"]) },
    { kunci: "IPL_SHEET_ID", ss: SpreadsheetApp.openById(idBersih["IPL_SHEET_ID"]) },
    { kunci: "LAPORAN_SHEET_ID", ss: SpreadsheetApp.openById(idBersih["LAPORAN_SHEET_ID"]) }
  ];

  const hasilBaris = [["Kunci_DB", "Nama_Tab", "Urutan_Kolom", "Nama_Kolom", "Tipe_Data", "Keterangan"]];

  sumberDb.forEach(item => {
    Logger.log("4. Memindai tab di: " + item.kunci + " (" + item.ss.getName() + ")");
    item.ss.getSheets().forEach(sheet => {
      const namaTab = sheet.getName();
      const lastCol = sheet.getLastColumn();
      if (lastCol === 0) return;

      const headers = sheet.getRange(1, 1, 1, lastCol).getValues()[0];
      headers.forEach((header, idx) => {
        const namaKolom = String(header).trim();
        if (!namaKolom) return;
        hasilBaris.push([
          item.kunci,
          namaTab,
          idx + 1,
          namaKolom,
          tebakTipeData_(namaKolom),
          ""
        ]);
      });
    });
  });

  Logger.log("5. Menulis " + (hasilBaris.length - 1) + " baris ke Master_Skema_Database...");
  sheetSkema.clear();
  sheetSkema.getRange(1, 1, hasilBaris.length, 6).setValues(hasilBaris);
  sheetSkema.getRange(1, 1, 1, 6).setFontWeight("bold").setBackground("#e5e7eb");
  Logger.log("=== SELESAI! Silakan cek file Master_Skema_Database ===");
}

// --- Fungsi Internal ---
function ekstrakId_(teks) {
  if (!teks) return "";
  const str = String(teks).trim();
  const match = str.match(/[-\w]{25,}/);
  return match ? match[0] : str;
}

function ambilPetaKonfigurasi_(ssAktif) {
  const sheetKonfig = ssAktif.getSheetByName("Konfigurasi");
  if (!sheetKonfig) throw new Error("Tab 'Konfigurasi' tidak ditemukan!");
  const data = sheetKonfig.getDataRange().getValues();
  const map = {};
  for (let i = 1; i < data.length; i++) {
    const kunci = String(data[i][0]).trim();
    const nilai = String(data[i][1]).trim();
    if (kunci && nilai) map[kunci] = nilai;
  }
  return map;
}

function tebakTipeData_(namaKolom) {
  const k = namaKolom.toUpperCase();
  if (k === "TIMESTAMP" || k === "WAKTU_AKSI" || k === "TERAKHIR_DIUBAH") return "DATETIME";
  if (k.includes("NOMINAL")) return "CURRENCY";
  if (k === "JUMLAH" || k === "STOK_TOTAL" || k === "NO_MIN" || k === "NO_MAX" || k === "JUMLAH_ANGGOTA") return "NUMBER";
  return "TEXT";
}

function terapkanFormatTipe_(sheet, nomorKolom, tipeData) {
  const maxRows = sheet.getMaxRows();
  if (maxRows < 2) return;
  try {
    const range = sheet.getRange(2, nomorKolom, maxRows - 1, 1);
    switch (tipeData) {
      case "TEXT":
        range.setNumberFormat("@");
        break;
      case "NUMBER":
        range.setNumberFormat("#,##0");
        break;
      case "CURRENCY":
        range.setNumberFormat('"Rp" #,##0');
        break;
      case "DATE":
        range.setNumberFormat("dd/mm/yyyy");
        break;
      case "DATETIME":
        range.setNumberFormat("dd/mm/yyyy hh:mm");
        break;
    }
    SpreadsheetApp.flush(); // Paksa terapkan format di sini agar error Typed Column langsung tertangkap
  } catch (e) {
    Logger.log("Info: Format nomor dilewati pada tab '" + sheet.getName() + "' kolom " + nomorKolom);
  }
}
