var TELEGRAM_TOKEN = "8543899140:AAF_OFSBRIqZrprclYDyC7AHzItvU8adQdo";

function doGet(e) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheetSiswa = ss.getSheetByName("DATA_SISWA");
    var sheetJadwal = ss.getSheetByName("JADWAL");
    var sheetAbsensi = ss.getSheetByName("ABSENSI");

    if (!e || !e.parameter) {
      return ContentService.createTextOutput(JSON.stringify({ status: "error", message: "Parameter tidak valid" }))
                           .setMimeType(ContentService.MimeType.JSON);
    }

    var action = e.parameter.action;
    var now = new Date();
    var daftarHari = ["Minggu", "Senin", "Selasa", "Rabu", "Kamis", "Jumat", "Sabtu"];
    var hariIni = daftarHari[now.getDay()];
    var timestampStr = Utilities.formatDate(now, "Asia/Jakarta", "yyyy-MM-dd HH:mm:ss");
    var tanggalStr = Utilities.formatDate(now, "Asia/Jakarta", "dd/MM/yyyy");
    var waktuStr = Utilities.formatDate(now, "Asia/Jakarta", "HH:mm:ss");
    var totalMenitSekarang = (now.getHours() * 60) + now.getMinutes();

    // A. ACTION: INPUT MANUAL SAKIT / IZIN
    if (action === "input_manual") {
      var idSiswa = e.parameter.id_siswa ? e.parameter.id_siswa.toString().trim().toUpperCase() : "";
      var statusInput = e.parameter.status ? e.parameter.status.toString().trim().toUpperCase() : "";
      var kelasInput = e.parameter.kelas ? e.parameter.kelas.toString().trim() : "";

      if (!idSiswa || !statusInput) {
        return ContentService.createTextOutput(JSON.stringify({ status: "error", message: "Data tidak lengkap" }))
                             .setMimeType(ContentService.MimeType.JSON);
      }

      var dataSiswaRange = sheetSiswa.getDataRange().getValues();
      var namaSiswa = "Siswa";
      var kelasSiswaDb = kelasInput;
      var chatId = "";

      for (var s = 1; s < dataSiswaRange.length; s++) {
        if (dataSiswaRange[s][0] && dataSiswaRange[s][0].toString().trim().toUpperCase() === idSiswa) {
          namaSiswa = dataSiswaRange[s][1] ? dataSiswaRange[s][1].toString().trim() : "Siswa";
          kelasSiswaDb = dataSiswaRange[s][5] ? dataSiswaRange[s][5].toString().trim() : kelasInput;
          chatId = dataSiswaRange[s][7] ? dataSiswaRange[s][7].toString().trim() : "";
          break;
        }
      }

      var kelasUntukCek = kelasInput || kelasSiswaDb;
      var jadwalManual = cariJadwalAktif(sheetJadwal, hariIni, kelasUntukCek, totalMenitSekarang);
      var mapelManual = jadwalManual ? jadwalManual.mapel : (e.parameter.mapel ? e.parameter.mapel.toString().trim() : "Belum Ada Jadwal");

      if (!sheetAbsensi) {
        sheetAbsensi = ss.insertSheet("ABSENSI");
        sheetAbsensi.appendRow(["NAMA", "KELAS", "ID", "MAPEL", "STATUS", "TIMESTAMP", "TANNGAL", "JAM"]);
      }

      sheetAbsensi.appendRow([namaSiswa, kelasUntukCek, idSiswa, mapelManual, statusInput, timestampStr, tanggalStr, waktuStr]);
      updateAndSortRekapBulanan(ss);

      if (chatId !== "") {
        var pesanTelegram = "PEMBERITAHUAN KETERANGAN ABSENSI LAB\n\n" +
                            "Yth. Orang Tua/Wali dari:\n" +
                            namaSiswa + " (" + kelasUntukCek + ")\n\n" +
                            "Telah dicatat berhalangan hadir:\n" +
                            "Status: " + statusInput + "\n" +
                            "Mapel: " + mapelManual + "\n" +
                            "Tanggal: " + tanggalStr + "\n" +
                            "Pukul: " + waktuStr + " WIB\n\n" +
                            "Pesan otomatis dari Sistem Lab Komputer.";
        sendTelegramMessage(chatId, pesanTelegram);
      }

      return ContentService.createTextOutput(JSON.stringify({
        status: "success",
        message: "Status " + statusInput + " berhasil disimpan untuk " + namaSiswa + " (" + mapelManual + ")"
      })).setMimeType(ContentService.MimeType.JSON);
    }

    // B. ACTION: GET UNABSENT STUDENTS
    if (action === "get_unabsent") {
      var kelasFilter = e.parameter.kelas ? e.parameter.kelas.toString().trim() : "";
      var jadwalUnabsent = cariJadwalAktif(sheetJadwal, hariIni, kelasFilter, totalMenitSekarang);

      if (!jadwalUnabsent) {
        return ContentService.createTextOutput(JSON.stringify({
          status: "success",
          hasSchedule: false,
          unabsent: []
        })).setMimeType(ContentService.MimeType.JSON);
      }

      var mapSudahAbsen = {};
      if (sheetAbsensi && sheetAbsensi.getLastRow() > 1) {
        var dataAbs = sheetAbsensi.getDataRange().getValues();
        for (var a = 1; a < dataAbs.length; a++) {
          var rawTgl = dataAbs[a][6];
          var tglAbsen = "";
          if (rawTgl instanceof Date) {
            tglAbsen = Utilities.formatDate(rawTgl, "Asia/Jakarta", "dd/MM/yyyy");
          } else if (rawTgl) {
            tglAbsen = rawTgl.toString().trim();
          }

          var namaAbs = dataAbs[a][0] ? dataAbs[a][0].toString().trim().toLowerCase() : "";
          var idAbs = dataAbs[a][2] ? dataAbs[a][2].toString().trim().toUpperCase() : "";
          var mapelAbs = dataAbs[a][3] ? dataAbs[a][3].toString().trim().toLowerCase() : "";

          if ((tglAbsen === tanggalStr || tglAbsen.indexOf(tanggalStr) !== -1) &&
              mapelAbs === jadwalUnabsent.mapel.toLowerCase()) {
            if (namaAbs !== "") mapSudahAbsen[namaAbs] = true;
            if (idAbs !== "") mapSudahAbsen[idAbs] = true;
          }
        }
      }

      var unabsentList = [];
      if (sheetSiswa) {
        var dataS = sheetSiswa.getDataRange().getValues();
        for (var i = 1; i < dataS.length; i++) {
          var idS = dataS[i][0] ? dataS[i][0].toString().trim().toUpperCase() : "";
          var namaS = dataS[i][1] ? dataS[i][1].toString().trim() : "";
          var kelasS = dataS[i][5] ? dataS[i][5].toString().trim() : "";

          if (cekKelasCocok(kelasS, kelasFilter) && namaS !== "") {
            if (!mapSudahAbsen[namaS.toLowerCase()] && !mapSudahAbsen[idS]) {
              unabsentList.push({ id: idS, nama: namaS, kelas: kelasS });
            }
          }
        }
      }

      return ContentService.createTextOutput(JSON.stringify({
        status: "success",
        hasSchedule: true,
        mapel: jadwalUnabsent.mapel,
        unabsent: unabsentList
      })).setMimeType(ContentService.MimeType.JSON);
    }

    // C. ACTION: DEFAULT SCAN QR CODE
    var rawData = e.parameter.id ? e.parameter.id.toString().trim() : "";
    var idSiswaScan = rawData.split("|")[0].trim().toUpperCase();

    var dataSiswaRange = sheetSiswa.getDataRange().getValues();
    var namaSiswaScan = "Siswa";
    var kelasSiswaScan = "-";
    var chatIdScan = "";
    var found = false;

    for (var i = 1; i < dataSiswaRange.length; i++) {
      var idDb = dataSiswaRange[i][0] ? dataSiswaRange[i][0].toString().trim().toUpperCase() : "";
      if (idDb === idSiswaScan) {
        namaSiswaScan = dataSiswaRange[i][1] ? dataSiswaRange[i][1].toString().trim() : "Siswa";
        kelasSiswaScan = dataSiswaRange[i][5] ? dataSiswaRange[i][5].toString().trim() : "-";
        chatIdScan = dataSiswaRange[i][7] ? dataSiswaRange[i][7].toString().trim() : "";
        found = true;
        break;
      }
    }

    if (!found) {
      return ContentService.createTextOutput(JSON.stringify({
        status: "not_found",
        nama: idSiswaScan,
        kelas: "Tidak Terdaftar",
        absenStatus: "TIDAK VALID"
      })).setMimeType(ContentService.MimeType.JSON);
    }

    var jadwalAktif = cariJadwalAktif(sheetJadwal, hariIni, kelasSiswaScan, totalMenitSekarang);

    if (!jadwalAktif) {
      return ContentService.createTextOutput(JSON.stringify({
        status: "success",
        nama: namaSiswaScan,
        kelas: kelasSiswaScan,
        absenStatus: "Tidak ada jadwal pembelajaran yang aktif saat ini"
      })).setMimeType(ContentService.MimeType.JSON);
    }

    var mapelAktif = jadwalAktif.mapel;
    var statusAbsen = totalMenitSekarang <= jadwalAktif.menitBatasHadir ? "HADIR" : "TERLAMBAT";

    if (!sheetAbsensi) {
      sheetAbsensi = ss.insertSheet("ABSENSI");
      sheetAbsensi.appendRow(["NAMA", "KELAS", "ID", "MAPEL", "STATUS", "TIMESTAMP", "TANNGAL", "JAM"]);
    }
    sheetAbsensi.appendRow([namaSiswaScan, kelasSiswaScan, idSiswaScan, mapelAktif, statusAbsen, timestampStr, tanggalStr, waktuStr]);

    updateAndSortRekapBulanan(ss);

    if (chatIdScan !== "") {
      var pesan = "PEMBERITAHUAN ABSENSI LAB\n\n" +
                  "Yth. Orang Tua/Wali dari:\n" +
                  namaSiswaScan + " (" + kelasSiswaScan + ")\n\n" +
                  "Telah tercatat melakukan absensi:\n" +
                  "Status: " + statusAbsen + "\n" +
                  "Mata Pelajaran: " + mapelAktif + "\n" +
                  "Tanggal: " + tanggalStr + "\n" +
                  "Pukul: " + waktuStr + " WIB\n\n" +
                  "Pesan otomatis dari Sistem Lab Komputer.";
      sendTelegramMessage(chatIdScan, pesan);
    }

    return ContentService.createTextOutput(JSON.stringify({
      status: "success",
      nama: namaSiswaScan,
      kelas: kelasSiswaScan,
      mapel: mapelAktif,
      absenStatus: statusAbsen
    })).setMimeType(ContentService.MimeType.JSON);

  } catch (err) {
    return ContentService.createTextOutput(JSON.stringify({ status: "error", message: err.toString() }))
                         .setMimeType(ContentService.MimeType.JSON);
  }
}

// Pencocokan jadwal aktif: prioritas rentang aktif saat ini, lalu toleransi maks 30 menit setelah batas alpa
function cariJadwalAktif(sheetJadwal, hariIni, kelasTarget, totalMenitSekarang) {
  if (!sheetJadwal || !kelasTarget) return null;

  var dataJadwal = sheetJadwal.getDataRange().getValues();
  var kandidatSedangBerlangsung = null;
  var kandidatBaruLewat = null;

  for (var j = 1; j < dataJadwal.length; j++) {
    var hariJadwal = dataJadwal[j][1] ? dataJadwal[j][1].toString().trim() : "";
    var kelasJadwal = dataJadwal[j][2] ? dataJadwal[j][2].toString().trim() : "";
    var mapelJadwal = dataJadwal[j][3] ? dataJadwal[j][3].toString().trim() : "Informatika";
    var isAktif = dataJadwal[j][7] ? dataJadwal[j][7].toString().trim().toUpperCase() : "";

    if (isAktif === "YA" &&
        hariJadwal.toLowerCase() === hariIni.toLowerCase() &&
        cekKelasCocok(kelasTarget, kelasJadwal)) {

      var menitMasuk = parseJamKeMenit(dataJadwal[j][4]);
      var menitBatasHadir = parseJamKeMenit(dataJadwal[j][5]);
      var menitBatasAlpa = parseJamKeMenit(dataJadwal[j][6]);

      var itemJadwal = {
        idJadwal: dataJadwal[j][0],
        hari: hariJadwal,
        kelas: kelasJadwal,
        mapel: mapelJadwal,
        menitMasuk: menitMasuk,
        menitBatasHadir: menitBatasHadir,
        menitBatasAlpa: menitBatasAlpa
      };

      // 1. Sedang dalam jam pelajaran aktif (JAM_MASUK s/d BATAS_ALPA)
      if (totalMenitSekarang >= menitMasuk && totalMenitSekarang <= menitBatasAlpa) {
        if (!kandidatSedangBerlangsung) {
          kandidatSedangBerlangsung = itemJadwal;
        }
      }
      // 2. Baru saja selesai (maks 30 menit setelah BATAS_ALPA)
      else if (totalMenitSekarang > menitBatasAlpa && totalMenitSekarang <= (menitBatasAlpa + 30)) {
        if (!kandidatBaruLewat) {
          kandidatBaruLewat = itemJadwal;
        }
      }
    }
  }

  return kandidatSedangBerlangsung || kandidatBaruLewat;
}

function cekKelasCocok(kelasSiswa, kelasJadwal) {
  var siswa = String(kelasSiswa || "").trim().toUpperCase();
  var jadwal = String(kelasJadwal || "").trim().toUpperCase();
  if (!siswa || !jadwal) return false;

  if (siswa === jadwal) return true;

  if (jadwal.indexOf(",") !== -1) {
    var daftar = jadwal.split(",");
    for (var i = 0; i < daftar.length; i++) {
      if (daftar[i].trim() === siswa) return true;
    }
  }

  if (jadwal === "TKJ AXIOO") {
    return siswa.indexOf("AXIOO") !== -1;
  }

  if (jadwal.indexOf("& AXIOO") !== -1 || jadwal.indexOf("TKJ & AXIOO") !== -1) {
    var tingkatJadwal = jadwal.split(" ")[0];
    var tingkatSiswa = siswa.split(" ")[0];
    return tingkatJadwal === tingkatSiswa &&
           (siswa.indexOf("TKJ") !== -1 || siswa.indexOf("AXIOO") !== -1);
  }

  return false;
}

function parseJamKeMenit(valJam) {
  if (!valJam) return 0;
  if (valJam instanceof Date) {
    return (valJam.getHours() * 60) + valJam.getMinutes();
  }
  var str = valJam.toString().trim().replace(".", ":");
  var parts = str.split(":");
  if (parts.length >= 2) {
    var jam = parseInt(parts[0], 10) || 0;
    var menit = parseInt(parts[1], 10) || 0;
    return (jam * 60) + menit;
  }
  return 0;
}

function updateAndSortRekapBulanan(ss) {
  var sheetSiswa = ss.getSheetByName("DATA_SISWA");
  var sheetAbsensi = ss.getSheetByName("ABSENSI");
  var sheetRekap = ss.getSheetByName("REKAP");

  if (!sheetRekap) {
    sheetRekap = ss.insertSheet("REKAP");
    sheetRekap.appendRow(["NAMA", "KELAS", "HADIR_TW", "TERLAMBAT", "IZIN", "SAKIT", "ALPA"]);
  }

  var dataSiswa = sheetSiswa.getDataRange().getValues();
  var mapSiswa = {};

  for (var i = 1; i < dataSiswa.length; i++) {
    var nama = dataSiswa[i][1] ? dataSiswa[i][1].toString().trim() : "";
    var kelas = dataSiswa[i][5] ? dataSiswa[i][5].toString().trim() : "";
    if (nama !== "") {
      var key = nama + "|" + kelas;
      mapSiswa[key] = {
        nama: nama,
        kelas: kelas,
        hadir_tw: 0,
        terlambat: 0,
        izin: 0,
        sakit: 0,
        alpa: 0
      };
    }
  }

  if (sheetAbsensi && sheetAbsensi.getLastRow() > 1) {
    var dataAbsen = sheetAbsensi.getDataRange().getValues();
    for (var j = 1; j < dataAbsen.length; j++) {
      var namaAbsen = dataAbsen[j][0] ? dataAbsen[j][0].toString().trim() : "";
      var kelasAbsen = dataAbsen[j][1] ? dataAbsen[j][1].toString().trim() : "";
      var statusAbsen = dataAbsen[j][4] ? dataAbsen[j][4].toString().trim().toUpperCase() : "";

      var keyAbsen = namaAbsen + "|" + kelasAbsen;
      if (mapSiswa[keyAbsen]) {
        if (statusAbsen === "HADIR") {
          mapSiswa[keyAbsen].hadir_tw += 1;
        } else if (statusAbsen === "TERLAMBAT") {
          mapSiswa[keyAbsen].terlambat += 1;
        } else if (statusAbsen === "IZIN") {
          mapSiswa[keyAbsen].izin += 1;
        } else if (statusAbsen === "SAKIT") {
          mapSiswa[keyAbsen].sakit += 1;
        } else if (statusAbsen === "ALPA" || statusAbsen === "CABUT") {
          mapSiswa[keyAbsen].alpa += 1;
        }
      }
    }
  }

  var rekapArray = [];
  for (var k in mapSiswa) {
    rekapArray.push([
      mapSiswa[k].nama,
      mapSiswa[k].kelas,
      mapSiswa[k].hadir_tw,
      mapSiswa[k].terlambat,
      mapSiswa[k].izin,
      mapSiswa[k].sakit,
      mapSiswa[k].alpa
    ]);
  }

  rekapArray.sort(function(a, b) {
    if (a[1] < b[1]) return -1;
    if (a[1] > b[1]) return 1;
    if (a[0] < b[0]) return -1;
    if (a[0] > b[0]) return 1;
    return 0;
  });

  sheetRekap.clearContents();
  sheetRekap.appendRow(["NAMA", "KELAS", "HADIR_TW", "TERLAMBAT", "IZIN", "SAKIT", "ALPA"]);

  if (rekapArray.length > 0) {
    sheetRekap.getRange(2, 1, rekapArray.length, 7).setValues(rekapArray);
  }
}

function kirimLaporanHarianWaliKelas() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheetWalas = ss.getSheetByName("DATA_WALAS");
  var sheetAbsensi = ss.getSheetByName("ABSENSI");
  var sheetSiswa = ss.getSheetByName("DATA_SISWA");
  var sheetJadwal = ss.getSheetByName("JADWAL");

  if (!sheetWalas || !sheetAbsensi || !sheetSiswa || !sheetJadwal) return;

  var now = new Date();
  var daftarHari = ["Minggu", "Senin", "Selasa", "Rabu", "Kamis", "Jumat", "Sabtu"];
  var hariIni = daftarHari[now.getDay()];
  var tanggalStr = Utilities.formatDate(now, "Asia/Jakarta", "dd/MM/yyyy");

  var dataWalas = sheetWalas.getDataRange().getValues();
  var dataAbsen = sheetAbsensi.getDataRange().getValues();
  var dataSiswa = sheetSiswa.getDataRange().getValues();
  var dataJadwal = sheetJadwal.getDataRange().getValues();

  for (var w = 1; w < dataWalas.length; w++) {
    var kelasTarget = dataWalas[w][0] ? dataWalas[w][0].toString().trim() : "";
    var chatIdWalas = dataWalas[w][2] ? dataWalas[w][2].toString().trim() : "";

    if (kelasTarget === "" || chatIdWalas === "") continue;

    var adaJadwalHariIni = false;
    var mapelHariIni = "-";

    for (var j = 1; j < dataJadwal.length; j++) {
      var hariJadwal = dataJadwal[j][1] ? dataJadwal[j][1].toString().trim() : "";
      var kelasJadwal = dataJadwal[j][2] ? dataJadwal[j][2].toString().trim() : "";
      var isAktif = dataJadwal[j][7] ? dataJadwal[j][7].toString().trim().toUpperCase() : "";

      if (isAktif === "YA" &&
          hariJadwal.toLowerCase() === hariIni.toLowerCase() &&
          cekKelasCocok(kelasTarget, kelasJadwal)) {
        adaJadwalHariIni = true;
        mapelHariIni = dataJadwal[j][3] ? dataJadwal[j][3].toString().trim() : "Pelajaran Lab";
        break;
      }
    }

    if (!adaJadwalHariIni) continue;

    var daftarHadir = [];
    var daftarTerlambat = [];
    var daftarSakitIzin = [];
    var statusSiswaMap = {};

    for (var a = 1; a < dataAbsen.length; a++) {
      var tglAbsen = dataAbsen[a][6] ? dataAbsen[a][6].toString().trim() : "";
      var kelasAbsen = dataAbsen[a][1] ? dataAbsen[a][1].toString().trim() : "";
      var namaAbsen = dataAbsen[a][0] ? dataAbsen[a][0].toString().trim() : "";
      var statusAbsen = dataAbsen[a][4] ? dataAbsen[a][4].toString().trim().toUpperCase() : "";
      var jamAbsen = dataAbsen[a][7] ? dataAbsen[a][7].toString().trim() : "";

      if (tglAbsen === tanggalStr && kelasAbsen.toLowerCase() === kelasTarget.toLowerCase()) {
        statusSiswaMap[namaAbsen.toLowerCase()] = statusAbsen;

        if (statusAbsen === "HADIR") {
          daftarHadir.push(namaAbsen);
        } else if (statusAbsen === "TERLAMBAT") {
          daftarTerlambat.push(namaAbsen + " (" + jamAbsen + ")");
        } else if (statusAbsen === "SAKIT" || statusAbsen === "IZIN") {
          daftarSakitIzin.push(namaAbsen + " (" + statusAbsen + ")");
        }
      }
    }

    var daftarAlpaCabut = [];
    for (var s = 1; s < dataSiswa.length; s++) {
      var namaSiswaDb = dataSiswa[s][1] ? dataSiswa[s][1].toString().trim() : "";
      var kelasSiswaDb = dataSiswa[s][5] ? dataSiswa[s][5].toString().trim() : "";

      if (kelasSiswaDb.toLowerCase() === kelasTarget.toLowerCase() && namaSiswaDb !== "") {
        if (!statusSiswaMap[namaSiswaDb.toLowerCase()]) {
          daftarAlpaCabut.push(namaSiswaDb);
        }
      }
    }

    var textPesan = "LAPORAN KEHADIRAN LAB KOMPUTER\n" +
                    "Kelas: " + kelasTarget + "\n" +
                    "Tanggal: " + tanggalStr + "\n" +
                    "Mata Pelajaran: " + mapelHariIni + "\n\n";

    textPesan += "Hadir Tepat Waktu (" + daftarHadir.length + "):\n";
    textPesan += daftarHadir.length > 0 ? daftarHadir.map(function(n, idx){ return (idx+1) + ". " + n; }).join("\n") : "- Nihil";

    textPesan += "\n\nTerlambat (" + daftarTerlambat.length + "):\n";
    textPesan += daftarTerlambat.length > 0 ? daftarTerlambat.map(function(n, idx){ return (idx+1) + ". " + n; }).join("\n") : "- Nihil";

    textPesan += "\n\nSakit / Izin (" + daftarSakitIzin.length + "):\n";
    textPesan += daftarSakitIzin.length > 0 ? daftarSakitIzin.map(function(n, idx){ return (idx+1) + ". " + n; }).join("\n") : "- Nihil";

    textPesan += "\n\nBelum Absen / Alpa (" + daftarAlpaCabut.length + "):\n";
    textPesan += daftarAlpaCabut.length > 0 ? daftarAlpaCabut.map(function(n, idx){ return (idx+1) + ". " + n; }).join("\n") : "- Nihil";

    textPesan += "\n\nLaporan otomatis dari Sistem Absensi Lab Komputer.";

    sendTelegramMessage(chatIdWalas, textPesan);
  }
}

function sendTelegramMessage(chatId, text) {
  var url = "https://api.telegram.org/bot" + TELEGRAM_TOKEN + "/sendMessage";
  var payload = {
    method: "post",
    payload: {
      chat_id: chatId,
      text: text
    }
  };
  try {
    UrlFetchApp.fetch(url, payload);
  } catch (e) {
    console.error("Gagal kirim Telegram: " + e.toString());
  }
}

function testCekSesiAktif() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheetJadwal = ss.getSheetByName("JADWAL");

  if (!sheetJadwal) {
    Logger.log("Sheet JADWAL tidak ditemukan!");
    return;
  }

  var now = new Date();
  var daftarHari = ["Minggu", "Senin", "Selasa", "Rabu", "Kamis", "Jumat", "Sabtu"];
  var hariIni = daftarHari[now.getDay()];
  var totalMenitSekarang = (now.getHours() * 60) + now.getMinutes();

  var aktif = cariJadwalAktif(sheetJadwal, hariIni, "X APHP", totalMenitSekarang);
  Logger.log("Hari: " + hariIni + " | Menit: " + totalMenitSekarang);
  Logger.log("Jadwal aktif X APHP: " + (aktif ? aktif.mapel + " (" + aktif.idJadwal + ")" : "TIDAK ADA"));
}
