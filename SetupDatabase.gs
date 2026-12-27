/**
 * ============================================================================
 * MANAJEMEN SKEMA DATABASE DINAMIS (PORTAL WARGA PATRA GRANDE)
 * ============================================================================
 * CATATAN WAJIB:
 * Aktifkan Layanan (Services) -> "Google Sheets API" (identifier: Sheets)
 * pada editor Apps Script agar fungsi ekspor & sinkronisasi dapat membaca,
 * memperluas, dan membuat objek Google Sheets Table beserta aturan Dropdown-nya.
 *
 * STRUKTUR KOLOM TAB 'Skema' (9 Kolom):
 * 1. Kunci_DB      (Kolom A)
 * 2. Nama_Tab      (Kolom B)
 * 3. Nama_Tabel    (Kolom C) -> Nama resmi Google Sheets Table
 * 4. Urutan_Kolom  (Kolom D)
 * 5. Nama_Kolom    (Kolom E)
 * 6. Tipe_Data     (Kolom F) -> TEXT, NUMBER, CURRENCY, DATE, DATETIME, TIME, CHECKBOX, DROPDOWN
 * 7. Opsi_Dropdown (Kolom G) -> Mendukung 2 format:
 *                               1) Daftar manual dipisah koma: Aktif, Nonaktif
 *                               2) Referensi rentang (Range): RANGE:=NamaTab!A2:A50
 * 8. Keterangan    (Kolom H) -> Menjadi Note di header tabel tujuan
 * 9. Waktu_Update  (Kolom I) -> Tipe Tanggal/Waktu (Date)
 */

// ----------------------------------------------------------------------------
// 1. PENGATURAN PENANGANAN KOLOM & TAB USANG (Yang sudah dihapus dari Master Skema)
// Pilihan:
//   "TANDAI" -> (Aman) Memindahkan ke ujung kanan, memberi warna merah, & tanda USANG.
//   "HAPUS"  -> Menghapus kolom / tab usang secara permanen.
// ----------------------------------------------------------------------------
const MODE_KOLOM_TIDAK_ADA = "TANDAI";
const MODE_TAB_TIDAK_ADA   = "TANDAI";

// ----------------------------------------------------------------------------
// 2. PENGATURAN PENGECUALIAN TAB PADA SPREADSHEET 'AKTIF'
// - TAB_SISTEM_AKTIF: Tab utilitas/konfigurasi non-database (selalu dikecualikan).
// - JANGAN_TANDAI_TAB_BARU_DI_AKTIF:
//     true  -> Tab lokal baru di file AKTIF yang belum ada di Master Skema tidak
//              akan ditandai [USANG] atau dihapus saat sinkronisasi.
//     false -> Hanya tab di TAB_SISTEM_AKTIF & Konfigurasi (TAB_KECUALI_AKTIF)
//              yang dikecualikan.
// ----------------------------------------------------------------------------
const TAB_SISTEM_AKTIF = [
  "Konfigurasi"
];
const JANGAN_TANDAI_TAB_BARU_DI_AKTIF = true;

// 1. FUNGSI UTAMA: Menerapkan struktur dari Master_Skema_Database ke proyek aktif (Tes/Live)
function sinkronisasiStrukturDatabase() {
  const ssAktif = SpreadsheetApp.getActiveSpreadsheet();
  const mapKonfig = ambilPetaKonfigurasi_(ssAktif);
  const setTabKecualiAktif = ambilDaftarTabKecualiAktif_(mapKonfig);

  const idMasterSkema = ekstrakId_(mapKonfig["MASTER_TABEL_ID"]);
  if (!idMasterSkema) {
    throw new Error("Kunci 'MASTER_TABEL_ID' belum ditemukan atau kosong di tab Konfigurasi!");
  }

  const ssSkema = SpreadsheetApp.openById(idMasterSkema);
  const sheetSkema = ssSkema.getSheetByName("Skema");
  if (!sheetSkema) {
    throw new Error("Tab 'Skema' tidak ditemukan di dalam file Master_Skema_Database!");
  }

  const dataSkema = sheetSkema.getDataRange().getValues();
  const headerSkema = dataSkema[0].map(h => String(h || "").trim());
  const idx = pemetaanIndeksKolomSkema_(headerSkema);
  const petaSkema = {};

  for (let i = 1; i < dataSkema.length; i++) {
    const kunciDb = String(dataSkema[i][idx.kunciDb] || "").trim();
    const namaTab = String(dataSkema[i][idx.namaTab] || "").trim();
    const namaTabel = idx.namaTabel !== -1 ? String(dataSkema[i][idx.namaTabel] || "").trim() : "";
    const urutan = Number(dataSkema[i][idx.urutan]);
    const namaKolom = String(dataSkema[i][idx.namaKolom] || "").trim();
    const tipeData = String(dataSkema[i][idx.tipeData] || "").trim().toUpperCase();
    const opsiDropdown = idx.opsiDropdown !== -1 ? String(dataSkema[i][idx.opsiDropdown] || "").trim() : "";
    const keterangan = idx.keterangan !== -1 ? String(dataSkema[i][idx.keterangan] || "").trim() : "";

    if (!kunciDb || !namaTab || !namaKolom) continue;

    if (!petaSkema[kunciDb]) petaSkema[kunciDb] = {};
    if (!petaSkema[kunciDb][namaTab]) {
      petaSkema[kunciDb][namaTab] = {
        namaTabel: namaTabel || namaTab,
        kolom: []
      };
    } else if (namaTabel && petaSkema[kunciDb][namaTab].namaTabel === namaTab) {
      petaSkema[kunciDb][namaTab].namaTabel = namaTabel;
    }

    petaSkema[kunciDb][namaTab].kolom.push({
      urutan: urutan || 999,
      nama: namaKolom,
      tipe: tipeData || "TEXT",
      opsiDropdown: opsiDropdown,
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

    const ssTargetId = ssTarget.getId();

    for (const [namaTab, infoTab] of Object.entries(daftarTab)) {
      const daftarKolom = infoTab.kolom;
      const namaTabelTarget = infoTab.namaTabel || namaTab;
      daftarKolom.sort((a, b) => a.urutan - b.urutan);

      let sheet = ssTarget.getSheetByName(namaTab);
      let isTabBaru = false;

      // Pulihkan jika tab sempat ditandai "[USANG] NamaTab"
      if (!sheet) {
        const sheetUsang = ssTarget.getSheetByName("[USANG] " + namaTab);
        if (sheetUsang) {
          sheetUsang.setName(namaTab);
          sheetUsang.setTabColor(null);
          sheet = sheetUsang;
          Logger.log("[TAB DIPULIHKAN] " + kunciDb + " -> " + namaTab);
        }
      }

      if (!sheet) {
        sheet = ssTarget.insertSheet(namaTab);
        isTabBaru = true;
        Logger.log("[TAB BARU] " + kunciDb + " -> " + namaTab);
      } else if (sheet.getTabColor() === "#dc2626") {
        sheet.setTabColor(null);
      }

      const lastCol = sheet.getLastColumn();
      const headerSaatIni = lastCol > 0
        ? sheet.getRange(1, 1, 1, lastCol).getValues()[0].map(h => String(h).trim())
        : [];

      // A. Tambahkan kolom baru atau perbarui kolom yang terdaftar di Skema
      daftarKolom.forEach((kolom, idxCol) => {
        let posisiKolom = headerSaatIni.indexOf(kolom.nama) + 1;

        if (posisiKolom === 0) {
          const targetPosisi = idxCol + 1;
          if (targetPosisi <= sheet.getLastColumn()) {
            sheet.insertColumnBefore(targetPosisi);
            posisiKolom = targetPosisi;
            headerSaatIni.splice(targetPosisi - 1, 0, kolom.nama);
          } else {
            posisiKolom = sheet.getLastColumn() + 1;
            headerSaatIni.push(kolom.nama);
          }

          const cellHeader = sheet.getRange(1, posisiKolom);
          cellHeader.setValue(kolom.nama);
          if (kolom.ket) cellHeader.setNote(kolom.ket);
          Logger.log("[KOLOM BARU] " + namaTab + " -> " + kolom.nama + " (Kolom " + posisiKolom + ")");
        } else {
          const cellHeader = sheet.getRange(1, posisiKolom);
          if (cellHeader.getBackground() === "#fee2e2") {
            cellHeader.setBackground(null).setFontColor(null);
          }
          if (kolom.ket) {
            cellHeader.setNote(kolom.ket);
          } else {
            cellHeader.clearNote();
          }
        }

        terapkanFormatTipe_(ssTarget, sheet, posisiKolom, kolom.tipe, kolom.opsiDropdown);
      });

      // B. Tangani kolom di tab tujuan yang SUDAH TIDAK ADA di Skema
      const setNamaValid = new Set(daftarKolom.map(k => k.nama));
      tanganiKolomTidakAda_(sheet, setNamaValid, MODE_KOLOM_TIDAK_ADA);

      // Pastikan seluruh perubahan sel tersimpan sebelum memanggil Sheets API
      SpreadsheetApp.flush();

      // C. Buat atau perbarui Google Sheets Table sesuai Nama_Tabel, kolom aktif, & aturan Dropdown
      const jumlahKolomAktif = daftarKolom.length;
      kelolaGoogleTableTujuan_(ssTargetId, sheet, namaTabelTarget, daftarKolom, jumlahKolomAktif, isTabBaru);
    }

    // D. Tangani tab/sheet di spreadsheet tujuan yang SUDAH TIDAK ADA di Skema
    const setTabValid = new Set(Object.keys(daftarTab));
    tanganiTabTidakAda_(ssTarget, kunciDb, setTabValid, setTabKecualiAktif, MODE_TAB_TIDAK_ADA);
  }

  Logger.log("=== SINKRONISASI STRUKTUR DATABASE SELESAI ===");
}

// 2. FUNGSI PEMBANTU: Menyedot struktur, nama tabel, tipe, & aturan Dropdown ke Master_Tabel_Database
function eksporStrukturSaatIniKeMasterSkema() {
  Logger.log("1. Membaca tab Konfigurasi...");
  const ssAktif = SpreadsheetApp.getActiveSpreadsheet();
  const mapKonfig = ambilPetaKonfigurasi_(ssAktif);
  const setTabKecualiAktif = ambilDaftarTabKecualiAktif_(mapKonfig);

  const daftarKunci = ["MASTER_TABEL_ID", "MASTER_KONFIG_ID", "WARGA_SHEET_ID", "IPL_SHEET_ID", "LAPORAN_SHEET_ID"];
  const idBersih = {};

  daftarKunci.forEach(kunci => {
    const nilaiAsli = mapKonfig[kunci];
    const id = ekstrakId_(nilaiAsli);
    Logger.log("   - " + kunci + " => " + (id || "KOSONG!"));
    if (!id) throw new Error("Kunci '" + kunci + "' kosong atau belum ada di tab Konfigurasi!");
    idBersih[kunci] = id;
  });

  Logger.log("2. Membuka file Master_Skema_Database...");
  const ssSkema = SpreadsheetApp.openById(idBersih["MASTER_TABEL_ID"]);
  let sheetSkema = ssSkema.getSheetByName("Skema");
  if (!sheetSkema) {
    sheetSkema = ssSkema.insertSheet("Skema");
  }

  // Pastikan struktur tabel Skema sudah 9 kolom (termasuk Nama_Tabel & Opsi_Dropdown)
  pastikanStrukturTabelSkema_(ssSkema.getId(), sheetSkema);

  // Petakan Keterangan & Opsi_Dropdown manual yang sudah ada di tab Skema berdasarkan Kunci_DB||Nama_Tab||Nama_Kolom
  const petaDataManualLama = ambilPetaDataManualSkemaLama_(sheetSkema);

  Logger.log("3. Membuka file database sumber...");
  const sumberDb = [
    { kunci: "AKTIF", ss: ssAktif },
    { kunci: "MASTER_KONFIG_ID", ss: SpreadsheetApp.openById(idBersih["MASTER_KONFIG_ID"]) },
    { kunci: "WARGA_SHEET_ID", ss: SpreadsheetApp.openById(idBersih["WARGA_SHEET_ID"]) },
    { kunci: "IPL_SHEET_ID", ss: SpreadsheetApp.openById(idBersih["IPL_SHEET_ID"]) },
    { kunci: "LAPORAN_SHEET_ID", ss: SpreadsheetApp.openById(idBersih["LAPORAN_SHEET_ID"]) }
  ];

  const waktuUpdate = new Date();
  const dataBaris = [];

  sumberDb.forEach(item => {
    const ssId = item.ss.getId();
    Logger.log("4. Memindai tab, metadata Google Table, & aturan Dropdown di: " + item.kunci + " (" + item.ss.getName() + ")");

    const petaMetaTabel = ambilMetadataGoogleTable_(ssId);

    item.ss.getSheets().forEach(sheet => {
      const namaTab = sheet.getName();

      // Lewati tab usang maupun tab sistem yang dikecualikan pada file AKTIF
      if (namaTab.startsWith("[USANG]")) return;
      if (item.kunci === "AKTIF" && setTabKecualiAktif.has(namaTab)) return;

      const lastCol = sheet.getLastColumn();
      if (lastCol === 0) return;

      const headerRange = sheet.getRange(1, 1, 1, lastCol);
      const headers = headerRange.getValues()[0];
      const notes = headerRange.getNotes()[0];
      const metaTabIni = petaMetaTabel[namaTab] || { namaTabel: namaTab, tipeKolom: {}, opsiDropdown: {} };
      const namaTabelAsli = metaTabIni.namaTabel || namaTab;

      headers.forEach((header, idx) => {
        const namaKolom = String(header).trim();
        if (!namaKolom) return;

        // Lewati kolom yang sebelumnya sudah ditandai usang agar tidak tersedot ulang
        const noteAsal = String(notes[idx] || "").trim();
        if (noteAsal.startsWith("[KOLOM USANG]")) return;

        const kunciUnik = item.kunci + "||" + namaTab + "||" + namaKolom;
        const dataLama = petaDataManualLama[kunciUnik] || { ket: "", opsiDropdown: "" };

        // Ambil tipe kolom asli dari Google Table
        let tipeFinal = metaTabIni.tipeKolom[idx] || metaTabIni.tipeKolom[namaKolom] || deteksiFormatSel_(sheet, idx + 1);

        // Ambil opsi Dropdown (baik daftar manual koma maupun referensi rentang RANGE:=...)
        let opsiDropdownAsal = metaTabIni.opsiDropdown[idx] || metaTabIni.opsiDropdown[namaKolom] || deteksiDropdownSel_(sheet, idx + 1);
        if (opsiDropdownAsal && tipeFinal === "TEXT") {
          tipeFinal = "DROPDOWN";
        }
        const opsiDropdownFinal = opsiDropdownAsal || dataLama.opsiDropdown;

        // Prioritaskan Note pada header asal; jika kosong, gunakan Keterangan manual dari Skema lama
        const keteranganFinal = noteAsal || dataLama.ket;

        dataBaris.push([
          item.kunci,
          namaTab,
          namaTabelAsli,
          idx + 1,
          namaKolom,
          tipeFinal,
          opsiDropdownFinal,
          keteranganFinal,
          waktuUpdate
        ]);
      });
    });
  });

  Logger.log("5. Memperbarui " + dataBaris.length + " baris ke Master_Tabel_Database...");

  const lastRowLama = sheetSkema.getLastRow();
  if (lastRowLama > 1) {
    sheetSkema.getRange(2, 1, lastRowLama - 1, Math.max(sheetSkema.getLastColumn(), 9)).clearContent();
  }

  if (dataBaris.length > 0) {
    sheetSkema.getRange(2, 1, dataBaris.length, 9).setValues(dataBaris);
    try {
      sheetSkema.getRange(2, 9, dataBaris.length, 1).setNumberFormat("dd/mm/yyyy hh:mm:ss");
    } catch (e) {
      Logger.log("Info: Format tanggal/waktu kolom Waktu_Update mengikuti pengaturan kolom Tabel.");
    }
  }

  Logger.log("=== SELESAI! Silakan cek file Master_Tabel_Database ===");
}

// --- Fungsi Internal ---

/**
 * Menggabungkan daftar tab pengecualian di file AKTIF dari konstanta TAB_SISTEM_AKTIF
 * dan kunci opsional 'TAB_KECUALI_AKTIF' di tab Konfigurasi (dipisah koma).
 */
function ambilDaftarTabKecualiAktif_(mapKonfig) {
  const setKecuali = new Set(TAB_SISTEM_AKTIF.map(t => String(t).trim()).filter(Boolean));
  const ekstra = mapKonfig["TAB_KECUALI_AKTIF"];
  if (ekstra) {
    String(ekstra).split(",").forEach(nama => {
      const bersih = nama.trim();
      if (bersih) setKecuali.add(bersih);
    });
  }
  return setKecuali;
}

/**
 * Mendeteksi indeks kolom pada tab Skema secara dinamis
 */
function pemetaanIndeksKolomSkema_(header) {
  return {
    kunciDb: header.indexOf("Kunci_DB") !== -1 ? header.indexOf("Kunci_DB") : 0,
    namaTab: header.indexOf("Nama_Tab") !== -1 ? header.indexOf("Nama_Tab") : 1,
    namaTabel: header.indexOf("Nama_Tabel"),
    urutan: header.indexOf("Urutan_Kolom") !== -1 ? header.indexOf("Urutan_Kolom") : 3,
    namaKolom: header.indexOf("Nama_Kolom") !== -1 ? header.indexOf("Nama_Kolom") : 4,
    tipeData: header.indexOf("Tipe_Data") !== -1 ? header.indexOf("Tipe_Data") : 5,
    opsiDropdown: header.indexOf("Opsi_Dropdown"),
    keterangan: header.indexOf("Keterangan") !== -1 ? header.indexOf("Keterangan") : 7
  };
}

/**
 * Menangani tab/sheet di spreadsheet tujuan yang sudah tidak terdaftar di Skema.
 */
function tanganiTabTidakAda_(ssTarget, kunciDb, setTabValid, setTabKecualiAktif, mode) {
  if (kunciDb === "AKTIF" && JANGAN_TANDAI_TAB_BARU_DI_AKTIF) {
    Logger.log("[INFO AKTIF] Pemeriksaan tab usang dilewati pada file AKTIF (JANGAN_TANDAI_TAB_BARU_DI_AKTIF = true).");
    return;
  }

  const semuaSheet = ssTarget.getSheets();
  const modeBersih = String(mode || "TANDAI").toUpperCase();

  semuaSheet.forEach(sheet => {
    const namaSaatIni = sheet.getName();
    const namaAsliTanpaPrefix = namaSaatIni.startsWith("[USANG] ")
      ? namaSaatIni.replace(/^\[USANG\]\s+/, "")
      : namaSaatIni;

    if (kunciDb === "AKTIF" && setTabKecualiAktif.has(namaAsliTanpaPrefix)) {
      return;
    }

    if (setTabValid.has(namaAsliTanpaPrefix)) {
      return;
    }

    if (modeBersih === "HAPUS") {
      if (ssTarget.getSheets().length > 1) {
        ssTarget.deleteSheet(sheet);
        Logger.log("[TAB DIHAPUS] " + kunciDb + " -> '" + namaSaatIni + "'");
      } else {
        Logger.log("[TAB DILEWATI HAPUS] '" + namaSaatIni + "' adalah satu-satunya tab yang tersisa.");
      }
    } else {
      const namaUsang = namaSaatIni.startsWith("[USANG] ") ? namaSaatIni : "[USANG] " + namaSaatIni;
      if (namaSaatIni !== namaUsang && !ssTarget.getSheetByName(namaUsang)) {
        sheet.setName(namaUsang);
      }
      sheet.setTabColor("#dc2626");

      ssTarget.setActiveSheet(sheet);
      ssTarget.moveActiveSheet(ssTarget.getSheets().length);

      Logger.log("[TAB DITANDAI USANG] " + kunciDb + " -> '" + sheet.getName() + "' (Warna merah & dipindah ke ujung kanan)");
    }
  });
}

/**
 * Menangani kolom di tab tujuan yang sudah tidak ada di daftar Skema.
 */
function tanganiKolomTidakAda_(sheet, setNamaValid, mode) {
  const lastCol = sheet.getLastColumn();
  if (lastCol === 0) return;

  const headers = sheet.getRange(1, 1, 1, lastCol).getValues()[0].map(h => String(h).trim());
  const modeBersih = String(mode || "TANDAI").toUpperCase();

  if (modeBersih === "HAPUS") {
    for (let c = headers.length; c >= 1; c--) {
      const nama = headers[c - 1];
      if (!nama) continue;
      if (!setNamaValid.has(nama)) {
        sheet.deleteColumn(c);
        Logger.log("[KOLOM DIHAPUS] " + sheet.getName() + " -> '" + nama + "' (Kolom " + c + ")");
      }
    }
  } else {
    const daftarUsang = [];
    for (let c = headers.length; c >= 1; c--) {
      const nama = headers[c - 1];
      if (!nama) continue;
      if (!setNamaValid.has(nama)) {
        daftarUsang.push({ posisi: c, nama: nama });
      }
    }

    daftarUsang.forEach(item => {
      const totalKolomSaatIni = sheet.getLastColumn();
      let posisiAkhir = item.posisi;

      if (item.posisi < totalKolomSaatIni) {
        const rangeSumber = sheet.getRange(1, item.posisi, sheet.getMaxRows(), 1);
        sheet.moveColumns(rangeSumber, totalKolomSaatIni + 1);
        posisiAkhir = totalKolomSaatIni;
      }

      const cellHeader = sheet.getRange(1, posisiAkhir);
      cellHeader.setBackground("#fee2e2").setFontColor("#991b1b");

      const noteLama = cellHeader.getNote();
      const prefixPeringatan = "[KOLOM USANG] Kolom ini sudah dihapus dari Master Skema. Hapus kolom secara manual jika datanya sudah tidak diperlukan.";
      if (!noteLama || !noteLama.startsWith("[KOLOM USANG]")) {
        cellHeader.setNote(noteLama ? prefixPeringatan + "\n\nCatatan lama: " + noteLama : prefixPeringatan);
      }

      Logger.log("[KOLOM DITANDAI USANG] " + sheet.getName() + " -> '" + item.nama + "' (Dipindah ke Kolom " + posisiAkhir + ")");
    });
  }
}

/**
 * Memastikan tab 'Skema' memiliki 9 kolom standar termasuk 'Nama_Tabel' dan 'Opsi_Dropdown'.
 */
function pastikanStrukturTabelSkema_(ssSkemaId, sheetSkema) {
  const headerStandar = [
    "Kunci_DB",
    "Nama_Tab",
    "Nama_Tabel",
    "Urutan_Kolom",
    "Nama_Kolom",
    "Tipe_Data",
    "Opsi_Dropdown",
    "Keterangan",
    "Waktu_Update"
  ];

  const lastCol = sheetSkema.getLastColumn();
  if (lastCol === 0) {
    sheetSkema.getRange(1, 1, 1, 9).setValues([headerStandar]).setFontWeight("bold").setBackground("#e5e7eb");
    return;
  }

  let headerSaatIni = sheetSkema.getRange(1, 1, 1, lastCol).getValues()[0].map(h => String(h).trim());
  let adaPerubahanKolom = false;

  if (headerSaatIni.indexOf("Nama_Tabel") === -1 && headerSaatIni[0] === "Kunci_DB" && headerSaatIni[1] === "Nama_Tab") {
    sheetSkema.insertColumnBefore(3);
    sheetSkema.getRange(1, 3).setValue("Nama_Tabel");
    adaPerubahanKolom = true;
    SpreadsheetApp.flush();
    headerSaatIni = sheetSkema.getRange(1, 1, 1, sheetSkema.getLastColumn()).getValues()[0].map(h => String(h).trim());
  }

  const idxTipe = headerSaatIni.indexOf("Tipe_Data");
  if (headerSaatIni.indexOf("Opsi_Dropdown") === -1 && idxTipe !== -1) {
    const posisiBaru = idxTipe + 2;
    sheetSkema.insertColumnBefore(posisiBaru);
    sheetSkema.getRange(1, posisiBaru).setValue("Opsi_Dropdown");
    adaPerubahanKolom = true;
    SpreadsheetApp.flush();
  }

  if (adaPerubahanKolom && typeof Sheets !== "undefined") {
    try {
      const meta = Sheets.Spreadsheets.get(ssSkemaId, {
        fields: "sheets(properties(sheetId),tables(tableId,name,range))"
      });
      const sMeta = (meta.sheets || []).find(s => s.properties.sheetId === sheetSkema.getSheetId());
      if (sMeta && sMeta.tables && sMeta.tables.length > 0) {
        const tbl = sMeta.tables[0];
        const r = tbl.range || {};
        Sheets.Spreadsheets.batchUpdate({
          requests: [{
            updateTable: {
              table: {
                tableId: tbl.tableId,
                name: tbl.name,
                range: {
                  sheetId: sheetSkema.getSheetId(),
                  startRowIndex: r.startRowIndex || 0,
                  endRowIndex: Math.max(r.endRowIndex || 2, sheetSkema.getLastRow(), 2),
                  startColumnIndex: 0,
                  endColumnIndex: Math.max(sheetSkema.getLastColumn(), 9)
                }
              },
              fields: "range"
            }
          }]
        }, ssSkemaId);
      }
    } catch (e) {
      Logger.log("Info migrasi range tabel Skema: " + e.message);
    }
    Logger.log("[MIGRASI TABEL SKEMA] Struktur kolom Skema diperbarui menjadi 9 kolom standar.");
  }
}

/**
 * Mengambil Keterangan & Opsi_Dropdown manual dari tab Skema lama agar tidak hilang saat ekspor ulang.
 */
function ambilPetaDataManualSkemaLama_(sheetSkema) {
  const peta = {};
  const lastRow = sheetSkema.getLastRow();
  const lastCol = sheetSkema.getLastColumn();
  if (lastRow < 2 || lastCol < 6) return peta;

  const header = sheetSkema.getRange(1, 1, 1, lastCol).getValues()[0].map(h => String(h).trim());
  const idx = pemetaanIndeksKolomSkema_(header);
  if (idx.namaKolom === -1) return peta;

  const data = sheetSkema.getRange(2, 1, lastRow - 1, lastCol).getValues();
  for (let i = 0; i < data.length; i++) {
    const kunciDb = String(data[i][idx.kunciDb] || "").trim();
    const namaTab = String(data[i][idx.namaTab] || "").trim();
    const namaKolom = String(data[i][idx.namaKolom] || "").trim();
    const ket = idx.keterangan !== -1 ? String(data[i][idx.keterangan] || "").trim() : "";
    const opsi = idx.opsiDropdown !== -1 ? String(data[i][idx.opsiDropdown] || "").trim() : "";

    if (kunciDb && namaTab && namaKolom && (ket || opsi)) {
      peta[kunciDb + "||" + namaTab + "||" + namaKolom] = {
        ket: ket,
        opsiDropdown: opsi
      };
    }
  }
  return peta;
}

/**
 * Membuat atau memperbarui Google Sheets Table tujuan beserta tipe kolom & aturan Dropdown
 * (mendukung daftar pilihan manual maupun referensi rentang sel/tab lain: "RANGE:=NamaTab!A2:A50").
 */
function kelolaGoogleTableTujuan_(spreadsheetId, sheet, namaTabelDesired, daftarKolom, jumlahKolomAktif, isTabBaru) {
  if (typeof Sheets === "undefined") {
    Logger.log("Info: Google Sheets API belum aktif, pembuatan/perluasan objek Table dilewati pada '" + sheet.getName() + "'.");
    return;
  }

  const namaTab = sheet.getName();
  const sheetId = sheet.getSheetId();
  const totalColSheet = sheet.getLastColumn();
  if (totalColSheet === 0 || jumlahKolomAktif === 0) return;

  const batasKolomTabel = Math.min(jumlahKolomAktif, totalColSheet);
  const headerSaatIni = sheet.getRange(1, 1, 1, batasKolomTabel).getValues()[0].map(h => String(h).trim());
  const petaInfoKolom = {};
  daftarKolom.forEach(k => {
    petaInfoKolom[k.nama] = k;
  });

  const columnProperties = [];
  for (let c = 0; c < batasKolomTabel; c++) {
    const namaCol = headerSaatIni[c] || ("Kolom_" + (c + 1));
    const infoCol = petaInfoKolom[namaCol] || { tipe: "TEXT", opsiDropdown: "" };
    const apiColType = konversiSkemaKeGoogleTableType_(infoCol.tipe);

    const prop = {
      columnIndex: c,
      columnName: namaCol
    };
    if (apiColType) {
      prop.columnType = apiColType;
    }

    // Jika kolom bertipe DROPDOWN dan memiliki daftar pilihan / referensi rentang
    if (apiColType === "DROPDOWN" && infoCol.opsiDropdown) {
      const opsiRaw = infoCol.opsiDropdown.trim();
      if (opsiRaw.toUpperCase().startsWith("RANGE:=")) {
        // Dropdown dari rentang sel/tab lain (ONE_OF_RANGE)
        const formulaRange = "=" + opsiRaw.substring(7).trim();
        prop.dataValidationRule = {
          condition: {
            type: "ONE_OF_RANGE",
            values: [{ userEnteredValue: formulaRange }]
          },
          showCustomUi: true,
          strict: false
        };
      } else {
        // Dropdown dari daftar pilihan manual dipisah koma (ONE_OF_LIST)
        const daftarPilihan = opsiRaw
          .split(",")
          .map(v => v.trim())
          .filter(Boolean)
          .map(v => ({ userEnteredValue: v }));

        if (daftarPilihan.length > 0) {
          prop.dataValidationRule = {
            condition: {
              type: "ONE_OF_LIST",
              values: daftarPilihan
            },
            showCustomUi: true,
            strict: false
          };
        }
      }
    }

    columnProperties.push(prop);
  }

  try {
    const meta = Sheets.Spreadsheets.get(spreadsheetId, {
      fields: "sheets(properties(sheetId,title),tables(tableId,name,range))"
    });

    const sheetMeta = (meta.sheets || []).find(s => s.properties.sheetId === sheetId);
    const tablesDiSheet = (sheetMeta && sheetMeta.tables) ? sheetMeta.tables : [];

    if (sheet.getMaxRows() < 2) {
      sheet.insertRowAfter(1);
    }

    let namaTabelTarget = String(namaTabelDesired || namaTab).trim().replace(/[^a-zA-Z0-9_]/g, "_");
    if (/^[0-9]/.test(namaTabelTarget)) {
      namaTabelTarget = "_" + namaTabelTarget;
    }
    namaTabelTarget = namaTabelTarget.substring(0, 50);

    if (tablesDiSheet.length === 0) {
      const akhirBaris = Math.max(sheet.getLastRow(), 2);

      const reqAdd = [{
        addTable: {
          table: {
            name: namaTabelTarget,
            range: {
              sheetId: sheetId,
              startRowIndex: 0,
              endRowIndex: akhirBaris,
              startColumnIndex: 0,
              endColumnIndex: batasKolomTabel
            },
            columnProperties: columnProperties
          }
        }
      }];

      Sheets.Spreadsheets.batchUpdate({ requests: reqAdd }, spreadsheetId);
      Logger.log("[GOOGLE TABLE DIBUAT] Tab '" + namaTab + "' -> Nama Tabel: '" + namaTabelTarget + "' (" + batasKolomTabel + " kolom)");
    } else {
      const tbl = tablesDiSheet[0];
      const existingRange = tbl.range || {};
      const endRow = Math.max(existingRange.endRowIndex || 2, sheet.getLastRow(), 2);

      const reqUpdate = [{
        updateTable: {
          table: {
            tableId: tbl.tableId,
            name: namaTabelTarget || tbl.name,
            range: {
              sheetId: sheetId,
              startRowIndex: existingRange.startRowIndex || 0,
              endRowIndex: endRow,
              startColumnIndex: 0,
              endColumnIndex: batasKolomTabel
            },
            columnProperties: columnProperties
          },
          fields: "name,range,columnProperties"
        }
      }];

      Sheets.Spreadsheets.batchUpdate({ requests: reqUpdate }, spreadsheetId);
      Logger.log("[GOOGLE TABLE DIPERBARUI] Tab '" + namaTab + "' -> Nama Tabel: '" + namaTabelTarget + "' (" + batasKolomTabel + " kolom)");
    }
  } catch (e) {
    Logger.log("Info kelolaGoogleTableTujuan_ pada '" + namaTab + "': " + e.message);
  }
}

/**
 * Mengambil nama resmi Google Sheets Table, tipe kolom, & aturan opsi Dropdown aslinya melalui Sheets API.
 * Mendukung ekstraksi baik ONE_OF_LIST (daftar pilihan) maupun ONE_OF_RANGE (rentang sel/tab lain).
 */
function ambilMetadataGoogleTable_(spreadsheetId) {
  const hasil = {};
  if (typeof Sheets === "undefined") {
    Logger.log("PERINGATAN: Layanan 'Google Sheets API' (Sheets) belum diaktifkan di Apps Script. Menggunakan deteksi format sel.");
    return hasil;
  }

  try {
    const meta = Sheets.Spreadsheets.get(spreadsheetId, {
      fields: "sheets(properties(title),tables(name,range,columnProperties))"
    });

    if (!meta.sheets) return hasil;

    meta.sheets.forEach(s => {
      const namaTab = s.properties.title;
      if (!s.tables || s.tables.length === 0) return;

      const tblUtama = s.tables[0];
      hasil[namaTab] = {
        namaTabel: tblUtama.name ? String(tblUtama.name).trim() : namaTab,
        tipeKolom: {},
        opsiDropdown: {}
      };

      s.tables.forEach(tbl => {
        const startCol = (tbl.range && tbl.range.startColumnIndex) ? tbl.range.startColumnIndex : 0;
        if (!tbl.columnProperties) return;

        tbl.columnProperties.forEach(colProp => {
          const tipeTerpetakan = konversiTipeGoogleTable_(colProp.columnType);
          const colIdxAbsolut = startCol + (colProp.columnIndex || 0);
          const namaCol = colProp.columnName ? String(colProp.columnName).trim() : "";

          if (tipeTerpetakan) {
            hasil[namaTab].tipeKolom[colIdxAbsolut] = tipeTerpetakan;
            if (namaCol) hasil[namaTab].tipeKolom[namaCol] = tipeTerpetakan;
          }

          // Ekstrak pilihan Dropdown jika tersedia di columnProperties.dataValidationRule
          if (colProp.dataValidationRule && colProp.dataValidationRule.condition) {
            const cond = colProp.dataValidationRule.condition;
            const vals = Array.isArray(cond.values) ? cond.values : [];
            let nilaiDropdown = "";

            if (cond.type === "ONE_OF_RANGE" && vals.length > 0) {
              const refRaw = String(vals[0].userEnteredValue || "").replace(/^=/, "").trim();
              if (refRaw) nilaiDropdown = "RANGE:=" + refRaw;
            } else if (vals.length > 0) {
              nilaiDropdown = vals
                .map(v => v.userEnteredValue || "")
                .filter(Boolean)
                .join(", ");
            }

            if (nilaiDropdown) {
              hasil[namaTab].opsiDropdown[colIdxAbsolut] = nilaiDropdown;
              if (namaCol) hasil[namaTab].opsiDropdown[namaCol] = nilaiDropdown;
            }
          }
        });
      });
    });
  } catch (e) {
    Logger.log("Info gagal membaca metadata Google Table untuk ID " + spreadsheetId + ": " + e.message);
  }

  return hasil;
}

/**
 * Fallback: Membaca aturan Dropdown (VALUE_IN_LIST maupun VALUE_IN_RANGE) dari DataValidation sel baris ke-2
 */
function deteksiDropdownSel_(sheet, nomorKolom) {
  if (sheet.getMaxRows() < 2) return "";
  try {
    const dv = sheet.getRange(2, nomorKolom).getDataValidation();
    if (!dv) return "";
    const criteriaType = dv.getCriteriaType();
    const args = dv.getCriteriaValues();

    if (criteriaType === SpreadsheetApp.DataValidationCriteria.VALUE_IN_LIST) {
      if (Array.isArray(args[0])) {
        return args[0].map(v => String(v).trim()).filter(Boolean).join(", ");
      }
    } else if (criteriaType === SpreadsheetApp.DataValidationCriteria.VALUE_IN_RANGE) {
      const rangeRef = args[0];
      if (rangeRef && typeof rangeRef.getA1Notation === "function") {
        const refSheetName = rangeRef.getSheet().getName();
        const a1 = rangeRef.getA1Notation();
        const namaTabFormat = /[^a-zA-Z0-9_]/.test(refSheetName) ? "'" + refSheetName + "'" : refSheetName;
        return "RANGE:=" + namaTabFormat + "!" + a1;
      }
    }
  } catch (e) {
    // Abaikan jika sel tidak memiliki validasi standar
  }
  return "";
}

/**
 * Memetakan enum columnType dari Google Sheets Table -> standar Tipe_Data Skema
 */
function konversiTipeGoogleTable_(rawType) {
  if (!rawType) return null;
  const t = String(rawType).toUpperCase();
  switch (t) {
    case "DROPDOWN":
      return "DROPDOWN";
    case "TEXT":
    case "SMART_CHIP":
    case "PEOPLE":
    case "FILE":
    case "PLACE":
      return "TEXT";
    case "NUMBER":
    case "PERCENT":
    case "RATING":
      return "NUMBER";
    case "CURRENCY":
      return "CURRENCY";
    case "DATE":
      return "DATE";
    case "DATE_TIME":
    case "DATETIME":
      return "DATETIME";
    case "TIME":
      return "TIME";
    case "CHECKBOX":
    case "BOOLEAN":
      return "CHECKBOX";
    default:
      return t;
  }
}

/**
 * Memetakan standar Tipe_Data Skema -> enum columnType Google Sheets Table API
 */
function konversiSkemaKeGoogleTableType_(tipeSkema) {
  const t = String(tipeSkema || "TEXT").toUpperCase();
  switch (t) {
    case "DROPDOWN":
      return "DROPDOWN";
    case "TEXT":
      return "TEXT";
    case "NUMBER":
      return "NUMBER";
    case "CURRENCY":
      return "CURRENCY";
    case "DATE":
      return "DATE";
    case "DATETIME":
      return "DATE_TIME";
    case "TIME":
      return "TIME";
    case "CHECKBOX":
      return "CHECKBOX";
    default:
      return "TEXT";
  }
}

/**
 * Fallback: Membaca format angka asli pada baris ke-2 sel jika kolom table bertipe 'None'
 */
function deteksiFormatSel_(sheet, nomorKolom) {
  if (sheet.getMaxRows() < 2) return "TEXT";
  const fmt = sheet.getRange(2, nomorKolom).getNumberFormat();
  if (!fmt || fmt === "@" || fmt === "General") return "TEXT";
  if (fmt.includes("Rp") || fmt.includes("$") || fmt.includes("¤")) return "CURRENCY";
  if ((fmt.includes("yy") || fmt.includes("dd")) && (fmt.includes("hh") || fmt.includes("mm:"))) return "DATETIME";
  if (fmt.includes("yy") || fmt.includes("dd")) return "DATE";
  if (fmt.includes("0") || fmt.includes("#")) return "NUMBER";
  return "TEXT";
}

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

function terapkanFormatTipe_(ssTarget, sheet, nomorKolom, tipeData, opsiDropdown) {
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
      case "TIME":
        range.setNumberFormat("hh:mm:ss");
        break;
      case "DROPDOWN":
        if (opsiDropdown) {
          const opsiRaw = opsiDropdown.trim();
          if (opsiRaw.toUpperCase().startsWith("RANGE:=")) {
            const refStr = opsiRaw.substring(7).trim();
            try {
              const refRange = ssTarget.getRange(refStr);
              const ruleRange = SpreadsheetApp.newDataValidation()
                .requireValueInRange(refRange, true)
                .setAllowInvalid(true)
                .build();
              range.setDataValidation(ruleRange);
            } catch (errRange) {
              Logger.log("Peringatan: Rentang dropdown '" + refStr + "' tidak ditemukan di spreadsheet '" + ssTarget.getName() + "'.");
            }
          } else {
            const pilihan = opsiRaw.split(",").map(v => v.trim()).filter(Boolean);
            if (pilihan.length > 0) {
              const ruleList = SpreadsheetApp.newDataValidation()
                .requireValueInList(pilihan, true)
                .setAllowInvalid(true)
                .build();
              range.setDataValidation(ruleList);
            }
          }
        }
        break;
    }
    SpreadsheetApp.flush();
  } catch (e) {
    Logger.log("Info: Format nomor/validasi dilewati pada tab '" + sheet.getName() + "' kolom " + nomorKolom);
  }
}
