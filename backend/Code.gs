/**
 * ============================================================================
 * RAPIH1900 - Backend Google Apps Script (Versi Mandiri + Auto-Hapus Foto)
 * ============================================================================
 * Cara pasang singkat:
 *   1. Buat 1 Google Spreadsheet baru di akun Gmail khusus RAPIH1900.
 *   2. Menu Ekstensi -> Apps Script, tempel seluruh isi file ini ke Code.gs.
 *   3. Pilih fungsi `setupAwal` di toolbar lalu klik Jalankan (Run) & beri izin.
 *      -> Otomatis membuat semua sheet, data ruangan/tugas awal, folder Drive,
 *         PIN admin awal, dan memasang Trigger harian pembersih foto otomatis!
 *   4. Klik Terapkan (Deploy) -> Deployment baru -> Aplikasi web:
 *      - Jalankan sebagai: Saya (Me)
 *      - Yang memiliki akses: Siapa saja (Anyone)
 *   5. Salin URL Web App (.../exec) lalu tempel ke file config.js di web.
 * ============================================================================
 */

var MAX_TUGAS = 15;
var BATAS_KUNCI_MS = 13000;      // 10 detik di UI + 3 detik toleransi jaringan
var BATAS_HAPUS_FOTO_MS = 15000; // 10 detik di UI + 5 detik toleransi jaringan
var DEFAULT_PIN = 'admin1900';   // segera ubah lewat Panel Admin -> Penyimpanan
var DEFAULT_RETENSI_HARI = 60;   // default hapus foto otomatis setelah 60 hari (2 bulan)
var ROOT_FOLDER_NAME = 'RAPIH1900_FOTO';
var ZONA_WAKTU = 'Asia/Jakarta';

var SHEET_PETUGAS = 'Master_Petugas';
var SHEET_AREA    = 'Master_Area';
var SHEET_TUGAS   = 'Master_Tugas';
var SHEET_PEJABAT = 'Master_Pejabat';
var SHEET_HARIAN  = 'Harian';
var SHEET_LAPORAN = 'Laporan';

// ============================================================================
// 1. SETUP AWAL (Jalankan sekali setelah menempel kode ini)
// ============================================================================

function setupAwal() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var props = PropertiesService.getScriptProperties();

  // 1) Buat seluruh sheet & header jika belum ada
  siapkanSheet_(ss, SHEET_PETUGAS, ['Nama', 'NIK']);
  siapkanSheet_(ss, SHEET_AREA, ['Area', 'Kategori', 'Petugas']);
  var shTugas = siapkanSheet_(ss, SHEET_TUGAS, ['ID', 'Kategori', 'No', 'Pekerjaan', 'Standar']);
  var shPejabat = siapkanSheet_(ss, SHEET_PEJABAT, ['Peran', 'Nama', 'NIP', 'Instansi']);

  var hdrHarian = ['Tanggal', 'Area', 'Libur'];
  for (var i = 1; i <= MAX_TUGAS; i++) hdrHarian.push('T' + i);
  for (var j = 1; j <= MAX_TUGAS; j++) hdrHarian.push('W' + j);
  hdrHarian.push('Paraf_Petugas', 'Catatan', 'Oleh', 'Foto', 'Updated_At');
  siapkanSheet_(ss, SHEET_HARIAN, hdrHarian);

  siapkanSheet_(ss, SHEET_LAPORAN, [
    'ID', 'Waktu', 'Pelapor', 'Lokasi', 'Uraian',
    'Prioritas', 'Status', 'Tindak_Lanjut', 'Foto', 'Selesai_At'
  ]);

  // 2) Isi data awal Master_Tugas (sesuai template.xlsx BPS Prov. Kep. Bangka Belitung) jika masih kosong
  if (shTugas.getLastRow() <= 1) {
    var seedTugas = daftarTugasBawaan_();
    if (seedTugas.length) {
      shTugas.getRange(2, 1, seedTugas.length, 5).setValues(seedTugas);
    }
  }

  // 3) Isi data awal Master_Pejabat jika masih kosong
  if (shPejabat.getLastRow() <= 1) {
    var seedPejabat = [
      ['Tim Pengawas', 'Eddy Zurisman, S.E', 'NIP. 198708012011011008', 'BPS Provinsi Kep. Bangka Belitung'],
      ['Koordinator Tim Umum', 'Setiawan Karyadi S.H', 'NIP. 198404172011011012', 'BPS Provinsi Kep. Bangka Belitung'],
      ['Ketua Tim Kerja Umum', 'Tri Vika Listiyawati, S.Psi., M.Psi', 'NIP. 19860427201102020', 'BPS Provinsi Kep. Bangka Belitung']
    ];
    shPejabat.getRange(2, 1, seedPejabat.length, 4).setValues(seedPejabat);
  }

  // 4) Buat folder Google Drive utama untuk menyimpan foto
  getRootFolder_();

  // 5) Simpan konfigurasi awal di Script Properties (tidak menimpa jika sudah ada)
  if (!props.getProperty('ADMIN_PIN')) props.setProperty('ADMIN_PIN', DEFAULT_PIN);
  if (!props.getProperty('RETENSI_HARI')) props.setProperty('RETENSI_HARI', String(DEFAULT_RETENSI_HARI));

  // 6) Pasang trigger otomatis harian jam 02:00 WIB untuk bersihkanFotoLama
  aktifkanTriggerOtomatis();

  Logger.log('Setup awal RAPIH1900 selesai! PIN Admin awal: ' + props.getProperty('ADMIN_PIN') +
    ' | Retensi foto: ' + props.getProperty('RETENSI_HARI') + ' hari.');
}

function aktifkanTriggerOtomatis() {
  var triggers = ScriptApp.getProjectTriggers();
  for (var i = 0; i < triggers.length; i++) {
    if (triggers[i].getHandlerFunction() === 'bersihkanFotoLama') {
      ScriptApp.deleteTrigger(triggers[i]);
    }
  }
  ScriptApp.newTrigger('bersihkanFotoLama')
    .timeBased()
    .everyDays(1)
    .atHour(2)
    .create();
}

function siapkanSheet_(ss, nama, headers) {
  var sh = ss.getSheetByName(nama);
  if (!sh) sh = ss.insertSheet(nama);
  if (sh.getLastRow() === 0) {
    sh.getRange(1, 1, 1, headers.length).setValues([headers]);
    sh.getRange(1, 1, 1, headers.length).setFontWeight('bold').setBackground('#e8f1fa');
    sh.setFrozenRows(1);
  }
  return sh;
}

// ============================================================================
// 2. ENTRY POINT HTTP (GET & POST)
// ============================================================================

function doGet(e) {
  try {
    var p = (e && e.parameter) || {};
    var action = String(p.action || '');
    if (action === 'master') return jsonOut_(getMaster_());
    if (action === 'bulan') return jsonOut_(getBulan_(String(p.ym || '')));
    if (action === 'laporan') return jsonOut_(getLaporan_());
    return jsonOut_({ ok: false, error: 'Action GET tidak dikenal' });
  } catch (err) {
    return jsonOut_({ ok: false, error: err.message || String(err) });
  }
}

function doPost(e) {
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(20000)) {
    return jsonOut_({ ok: false, error: 'Server sibuk, silakan coba lagi sebentar.' });
  }
  try {
    var raw = (e && e.postData && e.postData.contents) ? e.postData.contents : '{}';
    var body = JSON.parse(raw);
    var action = String(body.action || '');

    // Endpoint publik (PPPK & Pelapor)
    if (action === 'simpan') return jsonOut_(simpanHarian_(body));
    if (action === 'laporanBaru') return jsonOut_(laporanBaru_(body));

    // Endpoint admin (wajib PIN benar)
    if (action === 'adminCek') {
      cekPin_(body.adminPin);
      return jsonOut_({ ok: true });
    }
    cekPin_(body.adminPin);

    if (action === 'petugasSimpan') return jsonOut_(petugasSimpan_(body));
    if (action === 'petugasHapus') return jsonOut_(petugasHapus_(body));
    if (action === 'tugasSimpan') return jsonOut_(tugasSimpan_(body));
    if (action === 'kategoriHapus') return jsonOut_(kategoriHapus_(body));
    if (action === 'laporanStatus') return jsonOut_(laporanStatus_(body));
    if (action === 'laporanHapus') return jsonOut_(laporanHapus_(body));
    if (action === 'pejabatSimpan') return jsonOut_(pejabatSimpan_(body));
    if (action === 'retensiInfo') return jsonOut_(retensiInfo_());
    if (action === 'retensiSimpan') return jsonOut_(retensiSimpan_(body));
    if (action === 'bersihkanFotoSekarang') return jsonOut_({ ok: true, hasil: bersihkanFotoLama() });
    if (action === 'ubahPinAdmin') return jsonOut_(ubahPinAdmin_(body));

    return jsonOut_({ ok: false, error: 'Action POST tidak dikenal' });
  } catch (err) {
    return jsonOut_({ ok: false, error: err.message || String(err) });
  } finally {
    lock.releaseLock();
  }
}

function jsonOut_(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function cekPin_(pin) {
  var benar = PropertiesService.getScriptProperties().getProperty('ADMIN_PIN') || DEFAULT_PIN;
  if (String(pin || '') !== String(benar)) {
    throw new Error('Password salah');
  }
}

// ============================================================================
// 3. DATA MASTER (GET ?action=master)
// ============================================================================

function getMaster_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  return {
    ok: true,
    petugas: bacaObjek_(ss.getSheetByName(SHEET_PETUGAS)).filter(function (x) { return str_(x.Nama); }),
    area: bacaObjek_(ss.getSheetByName(SHEET_AREA)).filter(function (x) { return str_(x.Area); }),
    tugas: bacaObjek_(ss.getSheetByName(SHEET_TUGAS))
      .filter(function (x) { return str_(x.Kategori) && str_(x.Pekerjaan); })
      .map(function (x) { x.No = Number(x.No) || 0; return x; }),
    pejabat: bacaObjek_(ss.getSheetByName(SHEET_PEJABAT))
  };
}

// ============================================================================
// 4. CEKLIS HARIAN (GET ?action=bulan & POST action=simpan)
// ============================================================================

function getBulan_(ym) {
  if (!/^\d{4}-\d{2}$/.test(ym)) throw new Error('Format bulan harus YYYY-MM');
  var sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_HARIAN);
  var rows = [];
  if (!sh || sh.getLastRow() <= 1) return { ok: true, rows: rows };

  var vals = sh.getDataRange().getValues();
  var now = Date.now();

  for (var r = 1; r < vals.length; r++) {
    var row = vals[r];
    var tgl = fmtTanggal_(row[0]);
    if (tgl.indexOf(ym) !== 0) continue;

    var area = str_(row[1]);
    if (!area) continue;

    var tugas = [];
    var umur = [];
    for (var i = 0; i < MAX_TUGAS; i++) {
      var v = str_(row[3 + i]) === 'V' ? 'V' : '';
      var w = Number(row[3 + MAX_TUGAS + i]) || 0;
      tugas.push(v);
      umur.push(v === 'V' ? (w > 0 ? Math.max(0, now - w) : 99999999) : -1);
    }

    var idxBase = 3 + MAX_TUGAS * 2;
    var fotoArr = parseFotoList_(row[idxBase + 3]).map(function (f) { return f.url; });

    rows.push({
      tanggal: tgl,
      area: area,
      libur: toBool_(row[2]),
      tugas: tugas,
      umur: umur,
      parafPetugas: toBool_(row[idxBase]),
      catatan: str_(row[idxBase + 1]),
      oleh: str_(row[idxBase + 2]),
      foto: fotoArr
    });
  }
  return { ok: true, rows: rows };
}

function simpanHarian_(body) {
  var area = str_(body.area);
  var tgl = str_(body.tanggal);
  if (!area || !/^\d{4}-\d{2}-\d{2}$/.test(tgl)) throw new Error('Data area atau tanggal tidak valid');

  var sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_HARIAN);
  var lastRow = sh.getLastRow();
  var rowIdx = -1;
  var existing = null;

  if (lastRow > 1) {
    var keys = sh.getRange(2, 1, lastRow - 1, 2).getValues();
    for (var r = 0; r < keys.length; r++) {
      if (fmtTanggal_(keys[r][0]) === tgl && str_(keys[r][1]) === area) {
        rowIdx = r + 2;
        existing = sh.getRange(rowIdx, 1, 1, 8 + MAX_TUGAS * 2).getValues()[0];
        break;
      }
    }
  }

  var now = Date.now();
  var libur = !!body.libur;
  var inTugas = Array.isArray(body.tugas) ? body.tugas : [];
  var inUmur = Array.isArray(body.umur) ? body.umur : [];
  var idxBase = 3 + MAX_TUGAS * 2;

  var finalTugas = [];
  var finalWaktu = [];
  var ditolak = [];

  for (var i = 0; i < MAX_TUGAS; i++) {
    var oldT = existing ? str_(existing[3 + i]) : '';
    var oldW = existing ? (Number(existing[3 + MAX_TUGAS + i]) || 0) : 0;

    if (libur) {
      finalTugas.push('');
      finalWaktu.push(0);
      continue;
    }

    var reqT = str_(inTugas[i]) === 'V' ? 'V' : '';
    var terkunciLama = oldT === 'V' && (oldW === 0 || (now - oldW) >= BATAS_KUNCI_MS);

    if (terkunciLama && reqT !== 'V') {
      finalTugas.push('V');
      finalWaktu.push(oldW || (now - BATAS_KUNCI_MS));
      ditolak.push(i);
    } else if (reqT === 'V') {
      finalTugas.push('V');
      if (oldT === 'V' && oldW > 0) {
        finalWaktu.push(oldW);
      } else {
        var u = Number(inUmur[i]);
        var offset = (!isNaN(u) && u >= 0) ? Math.min(u, 60000) : 0;
        finalWaktu.push(now - offset);
      }
    } else {
      finalTugas.push('');
      finalWaktu.push(0);
    }
  }

  var fotoList = existing ? parseFotoList_(existing[idxBase + 3]) : [];
  var uploadedUrl = '';

  // Hapus foto (hanya diizinkan dalam jendela 10 detik setelah upload)
  if (body.hapusFotoUrl) {
    var targetUrl = str_(body.hapusFotoUrl);
    var ketemu = -1;
    for (var fi = 0; fi < fotoList.length; fi++) {
      if (fotoList[fi].url === targetUrl) { ketemu = fi; break; }
    }
    if (ketemu >= 0) {
      var item = fotoList[ketemu];
      if (!item.ts || (now - item.ts) > BATAS_HAPUS_FOTO_MS) {
        return { ok: false, error: 'Foto sudah terkunci (lewat 10 detik)' };
      }
      hapusFileDrive_(item.id || ekstrakFileId_(item.url));
      fotoList.splice(ketemu, 1);
    }
  }

  // Unggah foto baru
  if (body.foto && body.foto.base64) {
    var saved = simpanFotoDrive_(body.foto.base64, body.foto.mime, 'Harian', tgl.slice(0, 7),
      tgl + '_' + amanNamaFile_(area));
    fotoList.push({ url: saved.url, id: saved.id, ts: now });
    uploadedUrl = saved.url;
  }

  var adaCentang = !libur && finalTugas.indexOf('V') >= 0;
  var rowData = ["'" + tgl, area, libur];
  for (var k = 0; k < MAX_TUGAS; k++) rowData.push(finalTugas[k]);
  for (var m = 0; m < MAX_TUGAS; m++) rowData.push(finalWaktu[m]);
  rowData.push(
    adaCentang,
    str_(body.catatan),
    str_(body.oleh),
    fotoList.length ? JSON.stringify(fotoList) : '',
    fmtWaktuWib_(new Date(now))
  );

  if (rowIdx > 0) {
    sh.getRange(rowIdx, 1, 1, rowData.length).setValues([rowData]);
  } else {
    sh.appendRow(rowData);
  }

  var res = { ok: true, ditolak: ditolak };
  if (uploadedUrl) res.foto = uploadedUrl;
  return res;
}

// ============================================================================
// 5. LAPOR KERUSAKAN (GET ?action=laporan & POST laporanBaru/Status/Hapus)
// ============================================================================

function getLaporan_() {
  var sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_LAPORAN);
  var rows = [];
  if (!sh || sh.getLastRow() <= 1) return { ok: true, rows: rows };

  var vals = sh.getDataRange().getValues();
  for (var r = vals.length - 1; r >= 1; r--) { // terbaru di atas
    var row = vals[r];
    var id = str_(row[0]);
    if (!id) continue;
    rows.push({
      id: id,
      waktu: fmtWaktuSel_(row[1]),
      pelapor: str_(row[2]),
      lokasi: str_(row[3]),
      uraian: str_(row[4]),
      prioritas: str_(row[5]) || 'Sedang',
      status: str_(row[6]) || 'Baru',
      tindak: str_(row[7]),
      foto: parseFotoList_(row[8]).map(function (f) { return f.url; })
    });
  }
  return { ok: true, rows: rows };
}

function laporanBaru_(body) {
  var pelapor = str_(body.pelapor).slice(0, 60);
  var lokasi = str_(body.lokasi).slice(0, 80);
  var uraian = str_(body.uraian).slice(0, 1000);
  var prio = str_(body.prioritas);
  if (['Ringan', 'Sedang', 'Mendesak'].indexOf(prio) < 0) prio = 'Sedang';

  if (!pelapor) throw new Error('Nama pelapor wajib diisi');
  if (!lokasi) throw new Error('Lokasi wajib diisi');
  if (uraian.length < 5) throw new Error('Uraian kerusakan terlalu singkat');

  var now = new Date();
  var waktu = fmtWaktuWib_(now);
  var ym = waktu.slice(0, 7);
  var id = 'LAP-' + Utilities.formatDate(now, ZONA_WAKTU, 'yyyyMMdd-HHmmss') + '-' +
    Math.floor(100 + Math.random() * 900);

  var inFotos = Array.isArray(body.fotos) ? body.fotos.slice(0, 3) : [];
  var fotoList = [];
  for (var i = 0; i < inFotos.length; i++) {
    if (!inFotos[i] || !inFotos[i].base64) continue;
    var saved = simpanFotoDrive_(inFotos[i].base64, inFotos[i].mime, 'Laporan', ym, id + '_' + (i + 1));
    fotoList.push({ url: saved.url, id: saved.id, ts: now.getTime() });
  }

  var sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_LAPORAN);
  sh.appendRow([
    id,
    "'" + waktu,
    pelapor,
    lokasi,
    uraian,
    prio,
    'Baru',
    '',
    fotoList.length ? JSON.stringify(fotoList) : '',
    ''
  ]);

  return { ok: true, id: id };
}

function laporanStatus_(body) {
  var id = str_(body.id);
  var status = str_(body.status);
  var tindak = str_(body.tindak).slice(0, 500);
  if (['Baru', 'Diproses', 'Selesai'].indexOf(status) < 0) throw new Error('Status tidak valid');

  var sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_LAPORAN);
  var rowIdx = cariBarisKolom1_(sh, id);
  if (rowIdx < 0) throw new Error('Laporan tidak ditemukan');

  sh.getRange(rowIdx, 7).setValue(status);
  sh.getRange(rowIdx, 8).setValue(tindak);
  if (status === 'Selesai') {
    var lama = str_(sh.getRange(rowIdx, 10).getValue());
    if (!lama) sh.getRange(rowIdx, 10).setValue("'" + fmtWaktuWib_(new Date()));
  } else {
    sh.getRange(rowIdx, 10).setValue('');
  }
  return { ok: true };
}

function laporanHapus_(body) {
  var id = str_(body.id);
  var sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_LAPORAN);
  var rowIdx = cariBarisKolom1_(sh, id);
  if (rowIdx < 0) throw new Error('Laporan tidak ditemukan');

  var fotoList = parseFotoList_(sh.getRange(rowIdx, 9).getValue());
  for (var i = 0; i < fotoList.length; i++) {
    hapusFileDrive_(fotoList[i].id || ekstrakFileId_(fotoList[i].url));
  }
  sh.deleteRow(rowIdx);
  return { ok: true };
}

// ============================================================================
// 6. ADMIN: PETUGAS, TUGAS, PEJABAT
// ============================================================================

function petugasSimpan_(body) {
  var nama = str_(body.nama);
  var nik = str_(body.nik);
  var areas = Array.isArray(body.areas) ? body.areas.map(str_).filter(Boolean) : [];
  if (!nama) throw new Error('Nama wajib diisi');

  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var shP = ss.getSheetByName(SHEET_PETUGAS);
  var rowIdx = cariBarisKolom1_(shP, nama);
  if (rowIdx > 0) {
    shP.getRange(rowIdx, 2).setValue(nik ? "'" + nik : '');
  } else {
    shP.appendRow([nama, nik ? "'" + nik : '']);
  }

  // Sinkronisasi penugasan slot di Master_Area
  var shA = ss.getSheetByName(SHEET_AREA);
  var dataA = shA.getLastRow() > 1 ? shA.getRange(2, 1, shA.getLastRow() - 1, 3).getValues() : [];

  // 1) Lepas ruangan yang tidak lagi dicentang untuk petugas ini
  for (var i = 0; i < dataA.length; i++) {
    if (str_(dataA[i][2]) === nama && areas.indexOf(str_(dataA[i][1])) < 0) {
      dataA[i][2] = '';
    }
  }

  // 2) Pasang ruangan yang dicentang (pakai slot kosong atau buat slot baru)
  var tambahBaris = [];
  for (var k = 0; k < areas.length; k++) {
    var kat = areas[k];
    var sudahPunya = false;
    var slotKosong = -1;
    var namaSlotAda = {};

    for (var j = 0; j < dataA.length; j++) {
      if (str_(dataA[j][1]) === kat) {
        namaSlotAda[str_(dataA[j][0]).toUpperCase()] = true;
        if (str_(dataA[j][2]) === nama) sudahPunya = true;
        else if (!str_(dataA[j][2]) && slotKosong < 0) slotKosong = j;
      }
    }
    if (sudahPunya) continue;

    if (slotKosong >= 0) {
      dataA[slotKosong][2] = nama;
    } else {
      var namaBaru = buatNamaSlotBaru_(kat, namaSlotAda);
      var barisBaru = [namaBaru, kat, nama];
      dataA.push(barisBaru);
      tambahBaris.push(barisBaru);
    }
  }

  // Tulis ulang Master_Area
  var existingCount = Math.max(0, shA.getLastRow() - 1);
  if (existingCount > 0) {
    shA.getRange(2, 1, existingCount, 3).setValues(dataA.slice(0, existingCount));
  }
  if (tambahBaris.length > 0) {
    shA.getRange(existingCount + 2, 1, tambahBaris.length, 3).setValues(tambahBaris);
  }

  return { ok: true };
}

function buatNamaSlotBaru_(kat, namaSlotAda) {
  // MOBIL KEPALA di template.xlsx tidak bernomor pada slot pertama
  if (kat.toUpperCase() === 'MOBIL KEPALA' && !namaSlotAda['MOBIL KEPALA']) {
    return 'MOBIL KEPALA';
  }
  var n = 1;
  while (namaSlotAda[(kat + ' ' + n).toUpperCase()]) n++;
  return kat + ' ' + n;
}

function petugasHapus_(body) {
  var nama = str_(body.nama);
  if (!nama) throw new Error('Nama tidak valid');

  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var shP = ss.getSheetByName(SHEET_PETUGAS);
  var rowIdx = cariBarisKolom1_(shP, nama);
  if (rowIdx > 0) shP.deleteRow(rowIdx);

  // Kosongkan slot area miliknya (data harian tetap aman)
  var shA = ss.getSheetByName(SHEET_AREA);
  if (shA.getLastRow() > 1) {
    var rng = shA.getRange(2, 1, shA.getLastRow() - 1, 3);
    var vals = rng.getValues();
    var berubah = false;
    for (var i = 0; i < vals.length; i++) {
      if (str_(vals[i][2]) === nama) { vals[i][2] = ''; berubah = true; }
    }
    if (berubah) rng.setValues(vals);
  }
  return { ok: true };
}

function tugasSimpan_(body) {
  var kat = str_(body.kategori);
  var baru = !!body.baru;
  var list = Array.isArray(body.tugas) ? body.tugas : [];
  if (!kat) throw new Error('Nama ruangan wajib diisi');
  if (!list.length) throw new Error('Minimal 1 pekerjaan');
  if (list.length > MAX_TUGAS) throw new Error('Maksimal ' + MAX_TUGAS + ' pekerjaan');

  var sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_TUGAS);
  var vals = sh.getLastRow() > 1 ? sh.getRange(2, 1, sh.getLastRow() - 1, 5).getValues() : [];

  var sudahAda = vals.some(function (r) { return str_(r[1]).toUpperCase() === kat.toUpperCase(); });
  if (baru && sudahAda) throw new Error('Ruangan "' + kat + '" sudah ada');

  var sisanya = vals.filter(function (r) { return str_(r[1]) !== kat; });
  for (var i = 0; i < list.length; i++) {
    var t = list[i];
    var id = str_(t.ID) || ('T_' + Utilities.getUuid().slice(0, 8));
    sisanya.push([id, kat, i + 1, str_(t.Pekerjaan), str_(t.Standar)]);
  }

  if (sh.getLastRow() > 1) sh.getRange(2, 1, sh.getLastRow() - 1, 5).clearContent();
  if (sisanya.length) sh.getRange(2, 1, sisanya.length, 5).setValues(sisanya);

  return { ok: true };
}

function kategoriHapus_(body) {
  var kat = str_(body.kategori);
  if (!kat) throw new Error('Nama ruangan tidak valid');

  var ss = SpreadsheetApp.getActiveSpreadsheet();
  // 1) Hapus dari Master_Tugas
  var shT = ss.getSheetByName(SHEET_TUGAS);
  if (shT.getLastRow() > 1) {
    var valsT = shT.getRange(2, 1, shT.getLastRow() - 1, 5).getValues();
    var sisaT = valsT.filter(function (r) { return str_(r[1]) !== kat; });
    shT.getRange(2, 1, shT.getLastRow() - 1, 5).clearContent();
    if (sisaT.length) shT.getRange(2, 1, sisaT.length, 5).setValues(sisaT);
  }

  // 2) Lepas & bersihkan slot di Master_Area (data Harian lama tetap tersimpan)
  var shA = ss.getSheetByName(SHEET_AREA);
  if (shA.getLastRow() > 1) {
    var valsA = shA.getRange(2, 1, shA.getLastRow() - 1, 3).getValues();
    var sisaA = valsA.filter(function (r) { return str_(r[1]) !== kat; });
    shA.getRange(2, 1, shA.getLastRow() - 1, 3).clearContent();
    if (sisaA.length) shA.getRange(2, 1, sisaA.length, 3).setValues(sisaA);
  }

  return { ok: true };
}

function pejabatSimpan_(body) {
  var list = Array.isArray(body.pejabat) ? body.pejabat.slice(0, 3) : [];
  var sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_PEJABAT);
  if (sh.getLastRow() > 1) sh.getRange(2, 1, sh.getLastRow() - 1, 4).clearContent();
  var rows = list.map(function (p) {
    var nip = str_(p.NIP);
    return [str_(p.Peran), str_(p.Nama), nip ? "'" + nip : '', str_(p.Instansi)];
  });
  if (rows.length) sh.getRange(2, 1, rows.length, 4).setValues(rows);
  return { ok: true };
}

function ubahPinAdmin_(body) {
  var baru = str_(body.pinBaru);
  if (baru.length < 4) throw new Error('Password baru minimal 4 karakter');
  PropertiesService.getScriptProperties().setProperty('ADMIN_PIN', baru);
  return { ok: true };
}

// ============================================================================
// 7. AUTO-HAPUS FOTO LAMA (Time-Driven Trigger + Kontrol dari Panel Admin)
// ============================================================================

function getRetensiHari_() {
  var v = Number(PropertiesService.getScriptProperties().getProperty('RETENSI_HARI'));
  return (!isNaN(v) && v >= 7 && v <= 365) ? Math.round(v) : DEFAULT_RETENSI_HARI;
}

function retensiInfo_() {
  var retensiHari = getRetensiHari_();
  var batas = new Date();
  batas.setDate(batas.getDate() - retensiHari);
  var batasYmd = Utilities.formatDate(batas, ZONA_WAKTU, 'yyyy-MM-dd');

  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var fotoHarian = 0, fotoHarianLama = 0;
  var shH = ss.getSheetByName(SHEET_HARIAN);
  var idxFotoH = 3 + MAX_TUGAS * 2 + 3;
  if (shH && shH.getLastRow() > 1) {
    var vH = shH.getDataRange().getValues();
    for (var i = 1; i < vH.length; i++) {
      var fl = parseFotoList_(vH[i][idxFotoH]);
      if (!fl.length) continue;
      fotoHarian += fl.length;
      if (fmtTanggal_(vH[i][0]) < batasYmd) fotoHarianLama += fl.length;
    }
  }

  var fotoLaporan = 0, fotoLaporanLama = 0;
  var shL = ss.getSheetByName(SHEET_LAPORAN);
  if (shL && shL.getLastRow() > 1) {
    var vL = shL.getDataRange().getValues();
    for (var j = 1; j < vL.length; j++) {
      var fl2 = parseFotoList_(vL[j][8]);
      if (!fl2.length) continue;
      fotoLaporan += fl2.length;
      var st = str_(vL[j][6]);
      var acuan = (fmtWaktuSel_(vL[j][9]) || fmtWaktuSel_(vL[j][1])).slice(0, 10);
      if (st === 'Selesai' && acuan && acuan < batasYmd) fotoLaporanLama += fl2.length;
    }
  }

  var triggers = ScriptApp.getProjectTriggers();
  var triggerAktif = triggers.some(function (t) { return t.getHandlerFunction() === 'bersihkanFotoLama'; });
  var lastRaw = PropertiesService.getScriptProperties().getProperty('LAST_CLEANUP');
  var terakhir = null;
  try { if (lastRaw) terakhir = JSON.parse(lastRaw); } catch (e) {}

  return {
    ok: true,
    retensiHari: retensiHari,
    triggerAktif: triggerAktif,
    hapusPermanen: hasDriveAdvancedService_(),
    jumlahFotoHarian: fotoHarian,
    jumlahFotoLaporan: fotoLaporan,
    fotoSiapHapus: fotoHarianLama + fotoLaporanLama,
    terakhir: terakhir
  };
}

function retensiSimpan_(body) {
  var hari = Math.round(Number(body.retensiHari));
  if (isNaN(hari) || hari < 7 || hari > 365) {
    throw new Error('Masa simpan harus antara 7 sampai 365 hari');
  }
  PropertiesService.getScriptProperties().setProperty('RETENSI_HARI', String(hari));
  // Pastikan trigger otomatis juga aktif
  var triggers = ScriptApp.getProjectTriggers();
  var ada = triggers.some(function (t) { return t.getHandlerFunction() === 'bersihkanFotoLama'; });
  if (!ada) aktifkanTriggerOtomatis();
  return { ok: true, retensiHari: hari };
}

/**
 * Fungsi yang dijalankan otomatis setiap hari jam 02:00 WIB oleh Time-driven Trigger
 * (juga bisa dipicu manual dari Panel Admin -> Penyimpanan).
 * - Foto Ceklis Harian yang lebih tua dari `RETENSI_HARI` dihapus dari Drive
 *   & dikosongkan kolom fotonya (data ceklis V/X tetap utuh!).
 * - Foto Lapor Kerusakan HANYA dihapus jika status = 'Selesai' dan umurnya > `RETENSI_HARI`
 *   (laporan Baru / Diproses TIDAK dihapus fotonya!).
 */
function bersihkanFotoLama() {
  var mulai = Date.now();
  var BATAS_WAKTU_MS = 240000; // maks 4 menit per eksekusi agar aman dari limit 6 menit Apps Script
  var MAKS_FILE = 120;         // maks 120 file per eksekusi; sisanya otomatis dilanjutkan besok
  var retensiHari = getRetensiHari_();

  var batasDate = new Date();
  batasDate.setDate(batasDate.getDate() - retensiHari);
  var batasYmd = Utilities.formatDate(batasDate, ZONA_WAKTU, 'yyyy-MM-dd');

  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var harianDihapus = 0;
  var laporanDihapus = 0;
  var orphanDihapus = 0;
  var terpotong = false;
  var idAktif = {};

  function masihAman() {
    return (Date.now() - mulai) < BATAS_WAKTU_MS &&
      (harianDihapus + laporanDihapus + orphanDihapus) < MAKS_FILE;
  }

  // A) Sapu foto lama di sheet Harian (data ceklis tetap utuh)
  var shH = ss.getSheetByName(SHEET_HARIAN);
  var idxFotoH = 3 + MAX_TUGAS * 2 + 3;
  if (shH && shH.getLastRow() > 1) {
    var vH = shH.getDataRange().getValues();
    for (var i = 1; i < vH.length; i++) {
      var fl = parseFotoList_(vH[i][idxFotoH]);
      if (!fl.length) continue;

      var tgl = fmtTanggal_(vH[i][0]);
      if (tgl && tgl < batasYmd) {
        if (!masihAman()) { terpotong = true; break; }
        for (var a = 0; a < fl.length; a++) {
          var fid = fl[a].id || ekstrakFileId_(fl[a].url);
          if (fid && hapusFileDrive_(fid)) harianDihapus++;
        }
        shH.getRange(i + 1, idxFotoH + 1).setValue('');
      } else {
        for (var b = 0; b < fl.length; b++) {
          var fidKeep = fl[b].id || ekstrakFileId_(fl[b].url);
          if (fidKeep) idAktif[fidKeep] = true;
        }
      }
    }
  }

  // B) Sapu foto lama di sheet Laporan (KHUSUS status 'Selesai')
  var shL = ss.getSheetByName(SHEET_LAPORAN);
  if (shL && shL.getLastRow() > 1) {
    var vL = shL.getDataRange().getValues();
    for (var j = 1; j < vL.length; j++) {
      var fl2 = parseFotoList_(vL[j][8]);
      if (!fl2.length) continue;

      var st = str_(vL[j][6]);
      var acuan = (fmtWaktuSel_(vL[j][9]) || fmtWaktuSel_(vL[j][1])).slice(0, 10);
      if (st === 'Selesai' && acuan && acuan < batasYmd) {
        if (!masihAman()) { terpotong = true; break; }
        for (var c = 0; c < fl2.length; c++) {
          var fid2 = fl2[c].id || ekstrakFileId_(fl2[c].url);
          if (fid2 && hapusFileDrive_(fid2)) laporanDihapus++;
        }
        shL.getRange(j + 1, 9).setValue('');
      } else {
        for (var d = 0; d < fl2.length; d++) {
          var fidKeep2 = fl2[d].id || ekstrakFileId_(fl2[d].url);
          if (fidKeep2) idAktif[fidKeep2] = true;
        }
      }
    }
  }

  // C) Sapu file yatim (orphan) & subfolder bulan yang sudah kosong di Drive
  if (!terpotong && masihAman()) {
    try {
      var root = getRootFolder_();
      ['Harian', 'Laporan'].forEach(function (subName) {
        var subs = root.getFoldersByName(subName);
        if (!subs.hasNext()) return;
        var parent = subs.next();
        var bulanFolders = parent.getFolders();
        while (bulanFolders.hasNext() && masihAman()) {
          var bf = bulanFolders.next();
          var files = bf.getFiles();
          var adaSisa = false;
          while (files.hasNext()) {
            var f = files.next();
            if (!idAktif[f.getId()] && f.getDateCreated() < batasDate && masihAman()) {
              if (hapusFileDrive_(f.getId())) orphanDihapus++;
            } else {
              adaSisa = true;
            }
          }
          // Jika folder bulan sudah kosong & lebih tua dari batas, rapikan juga
          if (!adaSisa && bf.getName() < batasYmd.slice(0, 7)) {
            bf.setTrashed(true);
          }
        }
      });
    } catch (e) {
      // Abaikan jika pembersihan orphan gagal sebagian
    }
  }

  var ringkas = {
    waktu: fmtWaktuWib_(new Date()),
    retensiHari: retensiHari,
    harianDihapus: harianDihapus,
    laporanDihapus: laporanDihapus,
    orphanDihapus: orphanDihapus,
    terpotong: terpotong
  };
  PropertiesService.getScriptProperties().setProperty('LAST_CLEANUP', JSON.stringify(ringkas));
  return ringkas;
}

// ============================================================================
// 8. HELPER GOOGLE DRIVE & UTILITAS
// ============================================================================

function getRootFolder_() {
  var props = PropertiesService.getScriptProperties();
  var fid = props.getProperty('ROOT_FOLDER_ID');
  if (fid) {
    try {
      var existing = DriveApp.getFolderById(fid);
      if (!existing.isTrashed()) return existing;
    } catch (e) {}
  }
  var it = DriveApp.getFoldersByName(ROOT_FOLDER_NAME);
  var folder = it.hasNext() ? it.next() : DriveApp.createFolder(ROOT_FOLDER_NAME);
  props.setProperty('ROOT_FOLDER_ID', folder.getId());
  return folder;
}

function getSubFolder_(parent, name) {
  var it = parent.getFoldersByName(name);
  return it.hasNext() ? it.next() : parent.createFolder(name);
}

function simpanFotoDrive_(base64, mime, jenis, ym, prefix) {
  var bytes = Utilities.base64Decode(base64);
  var tipe = mime || 'image/jpeg';
  var ext = tipe.indexOf('png') >= 0 ? '.png' : '.jpg';
  var namaFile = prefix + '_' + Date.now() + ext;

  var root = getRootFolder_();
  var folderJenis = getSubFolder_(root, jenis);
  var folderBulan = getSubFolder_(folderJenis, ym || 'lainnya');

  var blob = Utilities.newBlob(bytes, tipe, namaFile);
  var file = folderBulan.createFile(blob);
  file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);

  return {
    id: file.getId(),
    url: 'https://drive.google.com/thumbnail?id=' + file.getId() + '&sz=w600'
  };
}

function hasDriveAdvancedService_() {
  return typeof Drive !== 'undefined' && Drive && Drive.Files &&
    (typeof Drive.Files.remove === 'function' || typeof Drive.Files.delete === 'function');
}

function hapusFileDrive_(fileId) {
  if (!fileId) return false;
  try {
    // Jika Advanced Drive Service diaktifkan, hapus permanen agar kuota langsung lega
    if (typeof Drive !== 'undefined' && Drive && Drive.Files) {
      if (typeof Drive.Files.remove === 'function') { Drive.Files.remove(fileId); return true; }
      if (typeof Drive.Files.delete === 'function') { Drive.Files.delete(fileId); return true; }
    }
    // Standar: masuk Sampah (Google Drive otomatis menghapus permanen isi Sampah setelah 30 hari)
    DriveApp.getFileById(fileId).setTrashed(true);
    return true;
  } catch (e) {
    return false;
  }
}

function ekstrakFileId_(url) {
  var m = String(url || '').match(/(?:id=|\/d\/)([a-zA-Z0-9_-]{20,})/);
  return m ? m[1] : '';
}

function parseFotoList_(val) {
  var s = str_(val);
  if (!s) return [];
  if (s.charAt(0) === '[') {
    try {
      var arr = JSON.parse(s);
      if (Array.isArray(arr)) {
        return arr.map(function (x) {
          if (typeof x === 'string') return { url: x, id: ekstrakFileId_(x), ts: 0 };
          return { url: str_(x.url), id: str_(x.id) || ekstrakFileId_(x.url), ts: Number(x.ts) || 0 };
        }).filter(function (x) { return x.url; });
      }
    } catch (e) {}
  }
  return s.split(/[\n,|]+/).map(str_).filter(Boolean).map(function (u) {
    return { url: u, id: ekstrakFileId_(u), ts: 0 };
  });
}

function bacaObjek_(sh) {
  if (!sh || sh.getLastRow() <= 1) return [];
  var vals = sh.getDataRange().getValues();
  var headers = vals[0].map(str_);
  var out = [];
  for (var r = 1; r < vals.length; r++) {
    var obj = {};
    var adaIsi = false;
    for (var c = 0; c < headers.length; c++) {
      if (!headers[c]) continue;
      var v = vals[r][c];
      if (v instanceof Date) v = fmtTanggal_(v);
      else v = v === null || v === undefined ? '' : String(v).trim();
      if (v !== '') adaIsi = true;
      obj[headers[c]] = v;
    }
    if (adaIsi) out.push(obj);
  }
  return out;
}

function cariBarisKolom1_(sh, kunci) {
  if (!sh || sh.getLastRow() <= 1) return -1;
  var col = sh.getRange(2, 1, sh.getLastRow() - 1, 1).getValues();
  for (var i = 0; i < col.length; i++) {
    if (str_(col[i][0]) === kunci) return i + 2;
  }
  return -1;
}

function str_(v) { return v === null || v === undefined ? '' : String(v).trim(); }
function toBool_(v) { return v === true || String(v).toUpperCase() === 'TRUE'; }
function amanNamaFile_(s) { return String(s || '').replace(/[^a-zA-Z0-9_-]+/g, '_').slice(0, 40); }

function fmtTanggal_(v) {
  if (v instanceof Date) return Utilities.formatDate(v, ZONA_WAKTU, 'yyyy-MM-dd');
  var s = str_(v);
  var m = s.match(/^(\d{4}-\d{2}-\d{2})/);
  return m ? m[1] : s;
}

function fmtWaktuWib_(d) {
  return Utilities.formatDate(d, ZONA_WAKTU, 'yyyy-MM-dd HH:mm');
}

function fmtWaktuSel_(v) {
  if (v instanceof Date) return fmtWaktuWib_(v);
  return str_(v);
}

// ============================================================================
// 9. DATA TUGAS BAWAAN (Sesuai template.xlsx BPS Prov. Kep. Bangka Belitung)
// ============================================================================

function daftarTugasBawaan_() {
  var data = {
    'TOILET': [
      ['Membersihkan Lantai Keramik', 'Bersih, Tidak Kotor, Tidak Basah, Tidak Berbau'],
      ['Membersihkan Dinding Dalam Keramik', 'Bersih, Tidak Kotor'],
      ['Membersihkan Closet Duduk/Jongkok', 'Bersih, Tidak Kotor, Berfungsi, Tidak Berbau'],
      ['Membersihkan Washtafel', 'Bersih, Tidak Kotor, Berfungsi, Tidak Berbau'],
      ['Membersihkan Kran Washtafel', 'Bersih, Tidak Kotor, Tidak Berbau'],
      ['Membersihkan & Mengisi Dispenser Soap', 'Bersih, Tidak Kotor, Berfungsi'],
      ['Membersihkan Cermin', 'Bersih, Tidak Kotor'],
      ['Membersihkan Pintu Toilet', 'Bersih, Tidak Kotor, Berfungsi'],
      ['Membersihkan Jendela Toilet', 'Bersih, Tidak Kotor'],
      ['Membersihkan Kap Lampu', 'Bersih, Tidak Kotor'],
      ['Membersihkan Pot Bunga/Tanaman', 'Bersih, Tidak Kotor'],
      ['Membersihkan Plafond', 'Bersih, Tidak Kotor'],
      ['Membersihkan Sekat', 'Bersih, Tidak Kotor'],
      ['Membersihkan Tempat Sampah', 'Bersih, Tidak Kotor, Tidak Berbau']
    ],
    'PANTRY': [
      ['Menyapu & Mengepel Lantai', 'Bersih, Tidak Kotor, Tidak Basah, Tidak Berbau'],
      ['Membersihkan Dinding Keramik', 'Bersih, Tidak Kotor, Tidak Berbau'],
      ['Membersihkan Washtafel', 'Bersih, Tidak Kotor, Berfungsi, Tidak Berbau'],
      ['Kran Washtafel', 'Bersih, Tidak Kotor, Berfungsi'],
      ['Membersihkan & Merapikan Meja & Kursi Makan', 'Bersih, Tidak Kotor'],
      ['Mencuci & Merapikan Alat Makan', 'Bersih, Tidak Kotor, Tidak Berbau'],
      ['Mencuci & Merapikan Alat Masak', 'Bersih, Tidak Kotor, Tidak Berbau'],
      ['Membersihkan Kompor', 'Bersih, Tidak Kotor, Berfungsi'],
      ['Membersihkan Jendela Pantry', 'Bersih, Tidak Kotor'],
      ['Membersihkan Kap Lampu', 'Bersih, Tidak Kotor'],
      ['Membersihkan Plafond', 'Bersih, Tidak Kotor'],
      ['Membersihkan Sekat', 'Bersih, Tidak Kotor'],
      ['Membersihkan & Merapikan Rak / Lemari Piring dan Gelas', 'Bersih, Tidak Kotor'],
      ['Membersihkan Tempat Sampah', 'Bersih, Tidak Kotor, Tidak Berbau']
    ],
    'RUANG KERJA': [
      ['Menyapu & Mengepel Lantai', 'Bersih, Tidak Kotor, Tidak Basah, Tidak Berbau'],
      ['Membersihkan & Merapikan Meja Kerja', 'Bersih, Tidak Kotor'],
      ['Membersihkan & Merapikan Kursi Kerja', 'Bersih, Tidak Kotor'],
      ['Membersihkan & Merapikan Lemari Kerja', 'Bersih, Tidak Kotor'],
      ['Membersihkan Komputer', 'Bersih, Tidak Kotor'],
      ['Membersihkan Dispenser & Galon', 'Bersih, Tidak Kotor'],
      ['Membersihkan Tempat Sampah', 'Bersih, Tidak Kotor, Tidak Berbau'],
      ['Membersihkan Kap Lampu', 'Bersih, Tidak Kotor'],
      ['Membersihkan Plafond', 'Bersih, Tidak Kotor'],
      ['Membersihkan Sekat', 'Bersih, Tidak Kotor']
    ],
    'RUANG LOBBY': [
      ['Menyapu & Mengepel Lantai', 'Bersih, Tidak Kotor, Tidak Basah, Tidak Berbau'],
      ['Membersihkan & Merapikan Meja', 'Bersih, Tidak Kotor'],
      ['Membersihkan & Merapikan Kursi', 'Bersih, Tidak Kotor'],
      ['Membersihkan Tempat Sampah', 'Bersih, Tidak Kotor, Tidak Berbau'],
      ['Membersihkan Kap Lampu', 'Bersih, Tidak Kotor'],
      ['Membersihkan Plafond', 'Bersih, Tidak Kotor'],
      ['Membersihkan Sekat', 'Bersih, Tidak Kotor'],
      ['Membersihkan Jendela Ruangan Lobby', 'Bersih, Tidak Kotor'],
      ['Membersihkan Pintu Ruangan Lobby', 'Bersih, Tidak Kotor'],
      ['Membersihkan Pot Bunga/Tanaman', 'Bersih, Tidak Kotor']
    ],
    'RUANG RAPAT': [
      ['Menyapu & Mengepel Lantai', 'Bersih, Tidak Kotor, Tidak Basah, Tidak Berbau'],
      ['Membersihkan & Merapikan Meja', 'Bersih, Tidak Kotor'],
      ['Membersihkan & Merapikan Kursi', 'Bersih, Tidak Kotor'],
      ['Membersihkan Infocus & Layar Infocus', 'Bersih, Tidak Kotor, Berfungsi'],
      ['Membersihkan Tempat Sampah', 'Bersih, Tidak Kotor, Tidak Berbau'],
      ['Membersihkan Kap Lampu', 'Bersih, Tidak Kotor'],
      ['Membersihkan Plafond', 'Bersih, Tidak Kotor'],
      ['Membersihkan Sekat', 'Bersih, Tidak Kotor'],
      ['Membersihkan Jendela Ruangan Rapat', 'Bersih, Tidak Kotor'],
      ['Membersihkan Pintu Ruangan Rapat', 'Bersih, Tidak Kotor'],
      ['Membersihkan Pot Bunga/Tanaman', 'Bersih, Tidak Kotor']
    ],
    'HALAMAN KANTOR': [
      ['Membersihkan Halaman Depan', 'Bersih, Tidak Kotor'],
      ['Membersihkan Halaman Belakang', 'Bersih, Tidak Kotor'],
      ['Membersihkan Lantai Teras Depan', 'Bersih, Tidak Kotor, Tidak Basah, Tidak Berbau'],
      ['Membersihkan Kaca Bagian Luar', 'Bersih, Tidak Kotor'],
      ['Membersihkan Keset', 'Bersih, Tidak Kotor'],
      ['Membersihkan Tempat Sampah', 'Bersih, Tidak Kotor, Tidak Berbau'],
      ['Membersihkan Area Pintu Gerbang', 'Bersih, Tidak Kotor'],
      ['Menyiram & Membersihkan Tanaman/Bunga', 'Bersih, Tidak Kotor'],
      ['Menggunting Tanaman/Bunga Yang Kering', 'Bersih, Tidak Kotor'],
      ['Membersihkan Wasthafel', 'Bersih, Tidak Kotor, Berfungsi'],
      ['Membersihkan Kran Wasthafel', 'Bersih, Tidak Kotor, Berfungsi']
    ],
    'MUSHOLA': [
      ['Membersihkan Halaman Depan', 'Bersih, Tidak Kotor'],
      ['Membersihkan Halaman Belakang', 'Bersih, Tidak Kotor'],
      ['Membersihkan Lantai Teras Depan', 'Bersih, Tidak Kotor, Tidak Basah, Tidak Berbau'],
      ['Membersihkan Kaca Bagian Luar', 'Bersih, Tidak Kotor'],
      ['Membersihkan Karpet Musholla', 'Bersih, Tidak Kotor'],
      ['Membersihkan Tempat Sampah', 'Bersih, Tidak Kotor, Tidak Berbau'],
      ['Membersihkan Area Pintu', 'Bersih, Tidak Kotor'],
      ['Membersihkan Tempat Wudhu', 'Bersih, Tidak Kotor, Berfungsi']
    ],
    'MOBIL KEPALA': [
      ['Memastikan mobil dalam keadaan bersih pada pagi hari sebelum digunakan dan sore setelah selesai bertugas', 'Bersih, Tidak Kotor'],
      ['Membersihkan interior mobil', 'Bersih, Tidak Kotor'],
      ['Mengecek kondisi BBM terisi full (tidak kosong)', 'Bersih, Tidak Kotor, Tidak Basah, Tidak Berbau'],
      ['Mengecek tekanan ban', 'Bersih, Tidak Kotor'],
      ['Mengecek jadwal service rutin', 'Bersih, Tidak Kotor']
    ]
  };

  var rows = [];
  var seq = 1;
  Object.keys(data).forEach(function (kat) {
    data[kat].forEach(function (item, idx) {
      var id = 'T' + (seq < 10 ? '0' : '') + (seq++);
      rows.push([id, kat, idx + 1, item[0], item[1]]);
    });
  });
  return rows;
}
