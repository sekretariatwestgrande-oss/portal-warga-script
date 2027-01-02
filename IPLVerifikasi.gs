function getDetailVerifikasiIPL(authNik, authPin, idTrx, periodeAwalOverride) {
  const auth = verifikasiAdmin(authNik, authPin);
  if (!auth.valid || !auth.canIpl) {
    return { success: false, message: 'Akses ditolak! Hanya pengurus berakses IPL / Super Admin yang berwenang.' };
  }
  const ssIpl = getIplSpreadsheet();
  const sheetIpl = getOrCreateIplSheet(ssIpl);
  const trx = bacaTabelByHeader(sheetIpl).find(r => r['ID_Transaksi'] === String(idTrx).trim());
  if (!trx) return { success: false, message: 'ID Transaksi tidak ditemukan.' };
  const blok = trx['Blok'];
  const noRumah = normalisasiNoRumah_(trx['No_Rumah']);
  const nominalTransfer = parseInt(String(trx['Nominal'] || '0').replace(/\D/g, ''), 10) || 0;
  const jmlBulanInput = Math.max(1, parseInt(trx['Jumlah_Bulan'] || '1', 10) || 1);
  const jenisBayar = deteksiJenisBayarDariKeterangan_(trx['Keterangan_Warga'], trx['Rincian_Split_Pos']);
  const matchAwal = String(periodeAwalOverride || trx['Periode_IPL'] || '').match(/(\d{2})\/(\d{4})/);
  const periodeAwal = matchAwal ? `${matchAwal[1]}/${matchAwal[2]}` : '';
  const infoSaldoRumah = getSaldoRumahIPL_(ssIpl, blok, noRumah);
  const saldoLama = infoSaldoRumah.saldo;
  const kurangBayarTarif = infoSaldoRumah.kurangBayarTarif;
  const ketPenyesuaian = infoSaldoRumah.ketPenyesuaian;
  const infoHunian = cekStatusDomisiliRumah_(blok, noRumah);
  const masterPos = getMasterPosIPLData();
  if (jenisBayar === 'INSIDENTIL' || jenisBayar === 'SUKARELA' || jenisBayar === 'WAJIB') {
    const daftarPosNonRutin = new Array();
    const posSudahMasuk = new Set();
    const pIntCek = parsePeriodeToInt_(periodeAwal, 202601);
    const mPosTag = String(trx['Keterangan_Warga'] || '').match(/\[POS:\s*([^\]]+)\]/i);
    const posDipilihWarga = mPosTag ? mPosTag[1].trim().toLowerCase() : '';
    let sisaAlokasi = nominalTransfer;
    masterPos.forEach(pos => {
      const okH = (pos.hunianScope === 'SEMUA') ||
                  (pos.hunianScope === 'DOMISILI' && infoHunian.isDomisili) ||
                  (pos.hunianScope === 'NON_DOMISILI' && !infoHunian.isDomisili);
      const okPer = (pIntCek >= pos.mulaiInt && pIntCek <= pos.selesaiInt);
      const namaKey = pos.namaPos.toLowerCase();
      if (jenisBayar === 'INSIDENTIL' && pos.periodeBerlaku === periodeAwal && !posSudahMasuk.has(namaKey)) {
        const nomPos = okH ? pos.nominalDefault : 0;
        daftarPosNonRutin.push({
          namaPos: pos.namaPos, tipePeriode: 'INSIDENTIL', nominalSaran: nomPos,
          keteranganPos: `Insidentil (${pos.periodeBerlaku})`
        });
        posSudahMasuk.add(namaKey);
        sisaAlokasi -= nomPos;
      } else if (jenisBayar === 'WAJIB' && pos.periodeBerlaku === 'WAJIB' && okH && okPer && !posSudahMasuk.has(namaKey)) {
        const cocokPilihan = !posDipilihWarga || namaKey === posDipilihWarga;
        const nomSug = cocokPilihan ? (pos.nominalDefault > 0 ? pos.nominalDefault : sisaAlokasi) : 0;
        daftarPosNonRutin.push({
          namaPos: pos.namaPos, tipePeriode: 'WAJIB', nominalSaran: nomSug,
          keteranganPos: 'Iuran Wajib Khusus'
        });
        posSudahMasuk.add(namaKey);
        if (cocokPilihan) sisaAlokasi = Math.max(0, sisaAlokasi - nomSug);
      } else if (jenisBayar === 'SUKARELA' && pos.periodeBerlaku === 'SUKARELA' && okH && okPer && !posSudahMasuk.has(namaKey)) {
        const nomSug = sisaAlokasi > 0 ? sisaAlokasi : 0;
        daftarPosNonRutin.push({
          namaPos: pos.namaPos, tipePeriode: 'SUKARELA', nominalSaran: nomSug,
          keteranganPos: 'Sukarela / Non-Wajib'
        });
        posSudahMasuk.add(namaKey);
        sisaAlokasi = 0;
      }
    });
    if (daftarPosNonRutin.length === 0) {
      const fallbackNama = posDipilihWarga
        ? (mPosTag[1].trim())
        : (jenisBayar === 'INSIDENTIL' ? `Iuran Insidentil (${periodeAwal})` : (jenisBayar === 'WAJIB' ? 'Iuran Wajib Khusus' : 'Iuran Sukarela / Non-Wajib'));
      daftarPosNonRutin.push({
        namaPos: fallbackNama, tipePeriode: jenisBayar, nominalSaran: nominalTransfer,
        keteranganPos: `${jenisBayar}`
      });
    }
    return {
      success: true, idTrx: idTrx, blok: blok, noRumah: noRumah,
      namaPembayar: trx['Nama_Pembayar'] || '', keteranganWarga: trx['Keterangan_Warga'] || '-',
      periodeAwal: periodeAwal, jumlahBulan: 1, nominalTransfer: nominalTransfer,
      saldoSebelumnya: saldoLama, kurangBayarTarif: 0, ketHunian: infoHunian.ketHunian, jenisBayar: jenisBayar,
      modePelunasanPlus: false, bulanRutinTagih: 0, bulanMulaiJurnal: periodeAwal,
      daftarPos: daftarPosNonRutin, saranDenda: 0, infoDenda: `Bebas denda (${jenisBayar})`
    };
  }
  const danaTersedia = saldoLama + nominalTransfer;
  let sisaDana = danaTersedia;
  let saranBayarPenyesuaian = 0;
  if (kurangBayarTarif > 0 && sisaDana > 0) {
    saranBayarPenyesuaian = Math.min(sisaDana, kurangBayarTarif);
    sisaDana -= saranBayarPenyesuaian;
  }
  let bulanTerlunasi = 0;
  while (bulanTerlunasi < 24) {
    const perCek = tambahBulanPeriode_(periodeAwal, bulanTerlunasi);
    const tarifBlnIni = hitungTarifBulanTertentu_(masterPos, infoHunian.isDomisili, perCek);
    if (tarifBlnIni <= 0 || sisaDana < tarifBlnIni) break;
    sisaDana -= tarifBlnIni;
    bulanTerlunasi++;
  }
  const daftarBulanJurnal = new Array();
  for (let i = 0; i < bulanTerlunasi; i++) {
    daftarBulanJurnal.push(tambahBulanPeriode_(periodeAwal, i));
  }
  const mapPosRutin = {};
  const daftarPosHitung = new Array();
  masterPos.forEach(pos => {
    const scope = pos.hunianScope;
    const berlakuHunian = (scope === 'SEMUA') ||
                          (scope === 'DOMISILI' && infoHunian.isDomisili) ||
                          (scope === 'NON_DOMISILI' && !infoHunian.isDomisili);
    if (pos.periodeBerlaku === 'RUTIN') {
      if (!mapPosRutin[pos.namaPos]) {
        mapPosRutin[pos.namaPos] = { namaPos: pos.namaPos, totalNominal: 0, berlaku: false };
      }
      if (berlakuHunian && bulanTerlunasi > 0) {
        daftarBulanJurnal.forEach(perBln => {
          const pInt = parsePeriodeToInt_(perBln, 202601);
          if (pInt >= pos.mulaiInt && pInt <= pos.selesaiInt) {
            mapPosRutin[pos.namaPos].totalNominal += pos.nominalDefault;
            mapPosRutin[pos.namaPos].berlaku = true;
          }
        });
      }
    } else if (pos.periodeBerlaku !== 'SUKARELA' && daftarBulanJurnal.includes(pos.periodeBerlaku)) {
      const nomInsidentil = berlakuHunian ? pos.nominalDefault : 0;
      daftarPosHitung.push({
        namaPos: pos.namaPos, tipePeriode: 'INSIDENTIL', nominalSaran: nomInsidentil,
        keteranganPos: `Insidentil (${pos.periodeBerlaku})`
      });
    }
  });
  Object.values(mapPosRutin).forEach(pr => {
    let ketPos = bulanTerlunasi === 0
      ? `Dana belum cukup 1 bulan penuh (masuk Saldo Titipan Rp ${sisaDana.toLocaleString('id-ID')})`
      : (pr.berlaku ? (bulanTerlunasi > 1 ? `Rutin (${bulanTerlunasi} bln lunas)` : 'Rutin (1 bln lunas)') : 'Bebas Tagihan');
    daftarPosHitung.unshift({
      namaPos: pr.namaPos, tipePeriode: 'RUTIN', nominalSaran: pr.totalNominal, keteranganPos: ketPos
    });
  });
  if (kurangBayarTarif > 0) {
    daftarPosHitung.unshift({
      namaPos: 'Pelunasan Penyesuaian Tarif',
      tipePeriode: 'PENYESUAIAN_TARIF',
      nominalSaran: saranBayarPenyesuaian,
      keteranganPos: `Tunggakan selisih tarif baru: Rp ${kurangBayarTarif.toLocaleString('id-ID')} (${ketPenyesuaian || 'Kenaikan tarif'})`
    });
  }
  const cfgDenda = getPortalInitConfig().denda;
  const selisihBulan = hitungSelisihBulanTunggakan_(periodeAwal, trx['Tanggal_Transfer']);
  let saranDenda = 0;
  let infoDenda = 'Tidak ada denda keterlambatan';
  if (cfgDenda.nominal > 0 && selisihBulan > cfgDenda.batasBulan) {
    if (cfgDenda.tipe === 'PER_BULAN') {
      saranDenda = cfgDenda.nominal * selisihBulan;
      infoDenda = `Terlambat ${selisihBulan} bln (> ${cfgDenda.batasBulan} bln) • Tipe PER_BULAN`;
    } else {
      saranDenda = cfgDenda.nominal;
      infoDenda = `Terlambat ${selisihBulan} bln (> ${cfgDenda.batasBulan} bln) • Tipe FIX`;
    }
  }
  return {
    success: true, idTrx: idTrx, blok: blok, noRumah: noRumah,
    namaPembayar: trx['Nama_Pembayar'] || '', keteranganWarga: trx['Keterangan_Warga'] || '-',
    periodeAwal: periodeAwal, jumlahBulan: jmlBulanInput, nominalTransfer: nominalTransfer,
    saldoSebelumnya: saldoLama, kurangBayarTarif: kurangBayarTarif, ketPenyesuaian: ketPenyesuaian,
    ketHunian: infoHunian.ketHunian, jenisBayar: jenisBayar,
    modePelunasanPlus: false, bulanRutinTagih: bulanTerlunasi, bulanMulaiJurnal: periodeAwal,
    daftarPos: daftarPosHitung, saranDenda: saranDenda, infoDenda: infoDenda
  };
}

function verifikasiStatusIPL(authNik, authPin, idTrx, statusBaru, periodeAwalKoreksi, splitPosList, nominalDendaFinal, dendaDiputihkan) {
  const auth = verifikasiAdmin(authNik, authPin);
  if (!auth.valid || !auth.canIpl) {
    return { success: false, message: 'Akses ditolak! Hanya pengurus berakses IPL / Super Admin yang berwenang.' };
  }
  try {
    const ssIpl = getIplSpreadsheet();
    const sheetIpl = getOrCreateIplSheet(ssIpl);
    const found = bacaTabelByHeader(sheetIpl).find(r => r['ID_Transaksi'] === String(idTrx).trim());
    if (!found) return { success: false, message: 'ID Transaksi tidak ditemukan.' };
    const statusSaatIni = found['Status_Verifikasi'] || '';
    if (statusSaatIni === 'Terverifikasi' || statusSaatIni === 'Ditolak') {
      return { success: false, message: `Transaksi ini sudah berstatus "${statusSaatIni}". Gunakan tombol "Batal Verifikasi" terlebih dahulu jika ingin mengubah.` };
    }
    const waktuVerif = Utilities.formatDate(new Date(), "Asia/Jakarta", "dd/MM/yyyy HH:mm:ss");
    const verifikatorInfo = `${auth.nama} (${auth.role} • ${waktuVerif})`;
    const blok = found['Blok'];
    const noRumah = normalisasiNoRumah_(found['No_Rumah']);
    if (statusBaru === 'Ditolak') {
      simpanBarisByHeader(sheetIpl, found._rowNum, {
        Status_Verifikasi: 'Ditolak', Verifikator: verifikatorInfo, Rincian_Split_Pos: 'Ditolak', Saldo_Akhir_Rumah: '-'
      });
      catatLogIPL(auth.nik, auth.nama, `Pengurus (${auth.role})`, 'Tolak IPL', idTrx, `Blok ${blok}-${noRumah} ditolak`);
      return { success: true, message: `Transaksi ${idTrx} berhasil ditolak.` };
    }
    const jenisBayar = deteksiJenisBayarDariKeterangan_(found['Keterangan_Warga'], found['Rincian_Split_Pos']);
    const matchAwal = String(periodeAwalKoreksi || found['Periode_IPL'] || '').match(/(\d{2})\/(\d{4})/);
    const periodeAwal = matchAwal ? `${matchAwal[1]}/${matchAwal[2]}` : found['Periode_IPL'];
    const nominalTransfer = parseInt(String(found['Nominal'] || '0').replace(/\D/g, ''), 10) || 0;
    const infoSaldoLama = getSaldoRumahIPL_(ssIpl, blok, noRumah);
    const saldoLama = infoSaldoLama.saldo;
    const kurangTarifLama = infoSaldoLama.kurangBayarTarif;
    const daftarSplit = Array.isArray(splitPosList) ? splitPosList : new Array();
    let totalAlokasiPos = 0;
    let nominalBayarPenyesuaian = 0;
    const ringkasanParts = new Array();
    daftarSplit.forEach(item => {
      const nom = parseInt(String(item.nominal || '0').replace(/\D/g, ''), 10) || 0;
      if (nom > 0) {
        totalAlokasiPos += nom;
        if (String(item.namaPos || '').trim().toLowerCase() === 'pelunasan penyesuaian tarif') {
          nominalBayarPenyesuaian += nom;
        }
        ringkasanParts.push(`${item.namaPos}: ${nom.toLocaleString('id-ID')}`);
      }
    });
    const dendaFix = parseInt(String(nominalDendaFinal || '0').replace(/\D/g, ''), 10) || 0;
    if (dendaFix > 0) {
      totalAlokasiPos += dendaFix;
      ringkasanParts.push(`Denda: ${dendaFix.toLocaleString('id-ID')}`);
    } else if (dendaDiputihkan) {
      ringkasanParts.push('Denda: Diputihkan (0)');
    }
    const danaTersedia = saldoLama + nominalTransfer;
    if (totalAlokasiPos > danaTersedia) {
      return {
        success: false,
        message: `Total alokasi pos (Rp ${totalAlokasiPos.toLocaleString('id-ID')}) melebihi dana tersedia (Rp ${danaTersedia.toLocaleString('id-ID')}). Kurangi jumlah bulan yang dilunasi agar sisanya menjadi Saldo Titipan / Lebih Bayar.`
      };
    }
    const sheetSplit = getOrCreateRincianSplitSheet_(ssIpl);
    if (jenisBayar === 'INSIDENTIL' || jenisBayar === 'SUKARELA' || jenisBayar === 'WAJIB') {
      const jurnalNonRutin = new Array();
      daftarSplit.forEach(item => {
        const nom = parseInt(String(item.nominal || '0').replace(/\D/g, ''), 10) || 0;
        if (nom > 0) {
          jurnalNonRutin.push({
            ID_Transaksi: idTrx, Periode_IPL: "'" + periodeAwal, Blok: blok, No_Rumah: "'" + noRumah,
            Nama_Pos: item.namaPos, Nominal_Pos: nom, Verifikator: auth.nama, Waktu_Verifikasi: waktuVerif,
            Jenis_Pembayaran: jenisBayar
          });
        }
      });
      if (jurnalNonRutin.length > 0) simpanBanyakBarisByHeader(sheetSplit, jurnalNonRutin);
      const saldoAkhirNonRutin = Math.max(0, danaTersedia - totalAlokasiPos);
      if (totalAlokasiPos !== nominalTransfer) {
        simpanSaldoRumahIPL_(ssIpl, blok, noRumah, saldoAkhirNonRutin, idTrx, waktuVerif);
      }
      const tagLabel = jenisBayar === 'INSIDENTIL' ? '[Insidentil]' : (jenisBayar === 'WAJIB' ? '[Wajib]' : '[Sukarela]');
      const labelJenisTxt = jenisBayar === 'INSIDENTIL' ? 'Insidentil' : (jenisBayar === 'WAJIB' ? 'Wajib' : 'Sukarela');
      const periodeLabelNonRutin = `${periodeAwal} (${labelJenisTxt})`;
      const ringkasanNonRutin = `${tagLabel} ${ringkasanParts.join(' | ')}`;
      const infoSaldoAkhir = saldoAkhirNonRutin > 0
        ? `Saldo Titipan / Lebih Bayar Rp ${saldoAkhirNonRutin.toLocaleString('id-ID')}`
        : 'Lunas (Rp 0)';
      simpanBarisByHeader(sheetIpl, found._rowNum, {
        Periode_IPL: "'" + periodeLabelNonRutin, Status_Verifikasi: 'Terverifikasi', Verifikator: verifikatorInfo,
        Rincian_Split_Pos: ringkasanNonRutin, Saldo_Akhir_Rumah: infoSaldoAkhir
      });
      catatLogIPL(auth.nik, auth.nama, `Pengurus (${auth.role})`, `Verifikasi IPL (${jenisBayar})`, idTrx, `Blok ${blok}-${noRumah} (${periodeLabelNonRutin}) • ${ringkasanNonRutin}`);
      return {
        success: true,
        message: `Pembayaran ${jenisBayar} ${idTrx} (${periodeAwal}) berhasil diverifikasi! Status Saldo Rumah: ${infoSaldoAkhir}.`
      };
    }

    const masterPosList = getMasterPosIPLData();
    const namaPosRutinSet = new Set(masterPosList.filter(p => p.periodeBerlaku === 'RUTIN').map(p => p.namaPos.toLowerCase()));
    const infoHunian = cekStatusDomisiliRumah_(blok, noRumah);
    let totalPosRutinOnly = 0;
    daftarSplit.forEach(item => {
      const nom = parseInt(String(item.nominal || '0').replace(/\D/g, ''), 10) || 0;
      const pNameLow = String(item.namaPos || '').trim().toLowerCase();
      if (nom > 0 && pNameLow !== 'pelunasan penyesuaian tarif' && namaPosRutinSet.has(pNameLow)) {
        totalPosRutinOnly += nom;
      }
    });
    const saldoAkhir = Math.max(0, danaTersedia - totalAlokasiPos);
    const sisaKurangTarifBaru = Math.max(0, kurangTarifLama - nominalBayarPenyesuaian);
    let jumlahBulanLunas = 0;
    if (totalPosRutinOnly > 0) {
      let sisa = totalPosRutinOnly;
      while (jumlahBulanLunas < 24) {
        const perCek = tambahBulanPeriode_(periodeAwal, jumlahBulanLunas);
        const tBln = hitungTarifBulanTertentu_(masterPosList, infoHunian.isDomisili, perCek);
        if (tBln <= 0 || sisa < tBln) break;
        sisa -= tBln;
        jumlahBulanLunas++;
      }
    }
    const daftarPeriodeLunas = new Array();
    for (let i = 0; i < jumlahBulanLunas; i++) {
      daftarPeriodeLunas.push(tambahBulanPeriode_(periodeAwal, i));
    }
    let periodeLabel = periodeAwal;
    if (jumlahBulanLunas === 0) {
      periodeLabel = nominalBayarPenyesuaian > 0
        ? `${periodeAwal} (Pelunasan Selisih Tarif)`
        : `${periodeAwal} (Titipan / Belum Cukup 1 Bln)`;
    } else if (jumlahBulanLunas > 1) {
      const akhirLunas = daftarPeriodeLunas[daftarPeriodeLunas.length - 1];
      periodeLabel = `${periodeAwal} s/d ${akhirLunas} (${jumlahBulanLunas} Bln Lunas)`;
    } else {
      periodeLabel = `${periodeAwal} (1 Bln Lunas)`;
    }
    const jurnalRows = new Array();
    if (nominalBayarPenyesuaian > 0) {
      const ketRef = infoSaldoLama.ketPenyesuaian ? `Pelunasan Penyesuaian Tarif (${infoSaldoLama.ketPenyesuaian})` : 'Pelunasan Penyesuaian Tarif';
      jurnalRows.push({
        ID_Transaksi: idTrx, Periode_IPL: "'" + periodeAwal, Blok: blok, No_Rumah: "'" + noRumah,
        Nama_Pos: ketRef, Nominal_Pos: nominalBayarPenyesuaian, Verifikator: auth.nama, Waktu_Verifikasi: waktuVerif,
        Jenis_Pembayaran: 'PENYESUAIAN_TARIF', Keterangan_Jurnal: `Pelunasan selisih kenaikan tarif (${idTrx})`
      });
    }
    daftarSplit.forEach(item => {
      const nomTotal = parseInt(String(item.nominal || '0').replace(/\D/g, ''), 10) || 0;
      const pNameLow = String(item.namaPos || '').trim().toLowerCase();
      if (nomTotal <= 0 || pNameLow === 'pelunasan penyesuaian tarif') return;
      const posRules = masterPosList.filter(p => p.namaPos.toLowerCase() === pNameLow);
      const isPosRutin = posRules.length > 0 ? (posRules[0].periodeBerlaku === 'RUTIN') : true;
      if (isPosRutin && jumlahBulanLunas > 0) {
        let sisaAlokasiItem = nomTotal;
        daftarPeriodeLunas.forEach((perBln, idxBln) => {
          const pInt = parsePeriodeToInt_(perBln, 202601);
          const ruleBln = posRules.find(pr => pInt >= pr.mulaiInt && pInt <= pr.selesaiInt);
          const tarifItemBln = ruleBln ? ruleBln.nominalDefault : Math.floor(nomTotal / jumlahBulanLunas);
          const nomBaris = (idxBln === daftarPeriodeLunas.length - 1) ? sisaAlokasiItem : Math.min(sisaAlokasiItem, tarifItemBln);
          sisaAlokasiItem -= nomBaris;
          if (nomBaris > 0) {
            jurnalRows.push({
              ID_Transaksi: idTrx, Periode_IPL: "'" + perBln, Blok: blok, No_Rumah: "'" + noRumah,
              Nama_Pos: item.namaPos, Nominal_Pos: nomBaris, Verifikator: auth.nama, Waktu_Verifikasi: waktuVerif,
              Jenis_Pembayaran: 'RUTIN', Keterangan_Jurnal: `Pembayaran IPL rutin (${idTrx})`
            });
          }
        });
      } else if (!isPosRutin) {
        const periodeIns = (posRules.length > 0 && posRules[0].periodeBerlaku !== 'RUTIN') ? posRules[0].periodeBerlaku : periodeAwal;
        jurnalRows.push({
          ID_Transaksi: idTrx, Periode_IPL: "'" + periodeIns, Blok: blok, No_Rumah: "'" + noRumah,
          Nama_Pos: item.namaPos, Nominal_Pos: nomTotal, Verifikator: auth.nama, Waktu_Verifikasi: waktuVerif,
          Jenis_Pembayaran: 'INSIDENTIL', Keterangan_Jurnal: `Pembayaran IPL insidentil (${idTrx})`
        });
      }
    });
    if (dendaFix > 0) {
      jurnalRows.push({
        ID_Transaksi: idTrx, Periode_IPL: "'" + periodeAwal, Blok: blok, No_Rumah: "'" + noRumah,
        Nama_Pos: 'Denda Keterlambatan', Nominal_Pos: dendaFix, Verifikator: auth.nama, Waktu_Verifikasi: waktuVerif,
        Jenis_Pembayaran: 'DENDA', Keterangan_Jurnal: `Denda keterlambatan (${idTrx})`
      });
    }
    if (jurnalRows.length > 0) simpanBanyakBarisByHeader(sheetSplit, jurnalRows);
    simpanSaldoRumahIPL_(ssIpl, blok, noRumah, saldoAkhir, idTrx, waktuVerif, sisaKurangTarifBaru, sisaKurangTarifBaru > 0 ? infoSaldoLama.ketPenyesuaian : '');
    const hasilKomp = kompensasiOtomatisSaldoTitipanUnit_(ssIpl, blok, noRumah, auth.nama, waktuVerif, `Verifikasi ${idTrx}`);
    const saldoSetelahKomp = hasilKomp.sisaTitipan;
    const totalBulanLunasFinal = jumlahBulanLunas + (hasilKomp.bulanTerlunasi || 0);
    const bulanBelumTerbayar = tambahBulanPeriode_(periodeAwal, totalBulanLunasFinal);
    const bagianLabelSaldo = new Array();
    if (saldoSetelahKomp > 0) {
      bagianLabelSaldo.push(`Saldo Titipan / Lebih Bayar Rp ${saldoSetelahKomp.toLocaleString('id-ID')} (${bulanBelumTerbayar} Belum Terbayar)`);
    } else {
      const akhirLunasTampil = totalBulanLunasFinal > 0 ? tambahBulanPeriode_(periodeAwal, totalBulanLunasFinal - 1) : periodeAwal;
      bagianLabelSaldo.push(`Lunas s/d ${akhirLunasTampil} (Rp 0)`);
    }
    if (sisaKurangTarifBaru > 0) {
      bagianLabelSaldo.push(`Sisa Kurang Bayar Tarif Rp ${sisaKurangTarifBaru.toLocaleString('id-ID')}`);
    }
    const labelSaldoAkhir = bagianLabelSaldo.join(' | ');
    const ringkasanStr = ringkasanParts.length > 0 ? ringkasanParts.join(' | ') : `Titipan Saldo Rp ${saldoSetelahKomp.toLocaleString('id-ID')}`;
    simpanBarisByHeader(sheetIpl, found._rowNum, {
      Periode_IPL: "'" + periodeLabel, Status_Verifikasi: 'Terverifikasi', Verifikator: verifikatorInfo,
      Rincian_Split_Pos: ringkasanStr, Saldo_Akhir_Rumah: labelSaldoAkhir
    });
    catatLogIPL(auth.nik, auth.nama, `Pengurus (${auth.role})`, 'Verifikasi IPL & Split Pos', idTrx, `Blok ${blok}-${noRumah} (${periodeLabel}) • ${ringkasanStr} • ${labelSaldoAkhir}`);
    return {
      success: true,
      message: `Transaksi ${idTrx} (${periodeLabel}) berhasil diverifikasi (${jurnalRows.length} baris jurnal pos)! ${labelSaldoAkhir}.`
    };
  } catch (error) {
    return { success: false, message: 'Gagal memverifikasi IPL: ' + error.toString() };
  }
}

function batalkanVerifikasiIPL(authNik, authPin, idTrx, alasanBatal) {
  const auth = verifikasiAdmin(authNik, authPin);
  if (!auth.valid || !auth.canIpl) {
    return { success: false, message: 'Akses ditolak! Hanya pengurus berakses IPL / Super Admin yang berwenang.' };
  }
  try {
    const ssIpl = getIplSpreadsheet();
    const sheetIpl = getOrCreateIplSheet(ssIpl);
    const found = bacaTabelByHeader(sheetIpl).find(r => r['ID_Transaksi'] === String(idTrx).trim());
    if (!found) return { success: false, message: 'ID Transaksi tidak ditemukan.' };
    const statusLama = found['Status_Verifikasi'] || '';
    if (statusLama === 'Menunggu Verifikasi') {
      return { success: false, message: 'Transaksi ini memang masih berstatus Menunggu Verifikasi.' };
    }
    const waktuBatal = Utilities.formatDate(new Date(), "Asia/Jakarta", "dd/MM/yyyy HH:mm:ss");
    const blok = found['Blok'];
    const noRumah = normalisasiNoRumah_(found['No_Rumah']);
    if (statusLama === 'Terverifikasi') {
      const sheetSplit = getOrCreateRincianSplitSheet_(ssIpl);
      const rowsSplitTrx = bacaTabelByHeader(sheetSplit).filter(r => r['ID_Transaksi'] === idTrx);
      let totalPosDibatalkan = 0;
      let totalPenyesuaianDibatalkan = 0;
      let ketPenyesuaianDipulihkan = '';
      for (let i = rowsSplitTrx.length - 1; i >= 0; i--) {
        const nomRow = parseInt(String(rowsSplitTrx[i]['Nominal_Pos'] || '0').replace(/\D/g, ''), 10) || 0;
        const jnsRow = String(rowsSplitTrx[i]['Jenis_Pembayaran'] || '').toUpperCase();
        const posName = String(rowsSplitTrx[i]['Nama_Pos'] || '');
        totalPosDibatalkan += nomRow;
        if (jnsRow === 'PENYESUAIAN_TARIF' || posName.toLowerCase().includes('penyesuaian tarif')) {
          totalPenyesuaianDibatalkan += nomRow;
          const mKet = posName.match(/\(([^)]+)\)/);
          if (mKet) ketPenyesuaianDipulihkan = mKet[1];
        }
        sheetSplit.deleteRow(rowsSplitTrx[i]._rowNum);
      }
      const nominalTransfer = parseInt(String(found['Nominal'] || '0').replace(/\D/g, ''), 10) || 0;
      const selisihTrxIni = nominalTransfer - totalPosDibatalkan;
      const infoSaldoSkrg = getSaldoRumahIPL_(ssIpl, blok, noRumah);
      const kurangTarifPulih = infoSaldoSkrg.kurangBayarTarif + totalPenyesuaianDibatalkan;
      const ketPulih = infoSaldoSkrg.ketPenyesuaian || ketPenyesuaianDipulihkan;
      simpanSaldoRumahIPL_(
        ssIpl, blok, noRumah,
        Math.max(0, infoSaldoSkrg.saldo - selisihTrxIni),
        `BATAL-${idTrx}`, waktuBatal,
        kurangTarifPulih, kurangTarifPulih > 0 ? ketPulih : ''
      );
    }
    const infoBatal = `Dibatalkan oleh ${auth.nama} (${waktuBatal}): ${alasanBatal || '-'}`;
    simpanBarisByHeader(sheetIpl, found._rowNum, {
      Status_Verifikasi: 'Menunggu Verifikasi', Verifikator: infoBatal, Rincian_Split_Pos: '-', Saldo_Akhir_Rumah: '-'
    });
    catatLogIPL(auth.nik, auth.nama, `Pengurus (${auth.role})`, 'Batal Verifikasi IPL', idTrx, `Blok ${blok}-${noRumah} dikembalikan ke Menunggu Verifikasi. Alasan: ${alasanBatal || '-'}`);
    return {
      success: true,
      message: `Verifikasi untuk transaksi ${idTrx} berhasil dibatalkan! Jurnal split pos & saldo rumah telah dipulihkan.`
    };
  } catch (error) {
    return { success: false, message: 'Gagal membatalkan verifikasi IPL: ' + error.toString() };
  }
}
